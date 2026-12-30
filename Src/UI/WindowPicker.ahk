;===============================================================================
; WindowPicker.ahk - pick a window by dragging a crosshair onto it (AutoHotkey v2)
;-------------------------------------------------------------------------------
; For the window lists of Preferences (Quick Switch's dialogs, date stamp windows, snippets, clipboard...) and the hotkey
; editor's "Works in": instead of looking up a window's class or program with a tool such as Window Spy, drag the finder tool
; (as in WinSpy++: a sunken box with a crosshair) onto the window. Meanwhile ALTRun's windows turn transparent (HideOwn), the
; window under the mouse is framed in red, and its program, class and title follow the mouse; Esc cancels. On release a small window
; below the finder offers the lines to add (ahk_exe program.exe / ahk_class ClassName / the title), or the program's name alone for a list of
; process names. ALTRun's own windows are skipped. A window with no standard controls (drawn by its program: Qt, Electron,
; Arke...) is marked as such: settings that read or type into controls may not work there. A finder that follows the mouse (onMove:
; Window Info) also frames the control under the mouse in yellow.
;
; Usage:
;   WindowPicker.Add(g, options, onPick, onMove := "", tip := "")   the finder (BoxSize square) at x / y of Gui g (options, e.g. "xm y20");
;                                            onPick(info) after a window was dropped on, onMove(info) while dragging, each time the
;                                            window or control under the mouse changes (Window Info); tip: its description (InfoTip) if
;                                            not WindowPicker.Tip; returns its box
;   WindowPicker.AddTo(button, onPick, tip)  makes a button of the page a finder ("Detect..."): click it, then click the window; or drag from
;                                            it onto the window. Space / Enter: as a click. Esc or a right click cancels
;   WindowPicker.AddHideBox(g, options)      the check box "Hide ALTRun while dragging" (HideOwn)
;   WindowPicker.Info(hwnd, atMouse := false)   {Hwnd, Exe, Path, Pid, Class, Title, Controls, SelfDrawn, X, Y, W, H, Control}
;                                            (Control: the ClassNN of the control under the mouse, with atMouse)
;   WindowPicker.ControlAt(hwnd)             the control of the window under the mouse (0 if none)
;   WindowPicker.Lines(info, format)         the lines a list can take: format "wintitle" or "exe"
;   WindowPicker.ChooseLine(info, format, onChoose, anchor := "")   a small window of Lines below anchor (the finder's box), with the
;                                            self-drawn note; onChoose(line). WindowPicker.CloseChooser() closes it
;===============================================================================

class WindowPicker {
    static _targets := Map(), _drag := "", _frames := Map(), _hooked := false
    ; Like WinSpy++'s "Minimize WinSpy++": while dragging, the window of the crosshair and its owners (Preferences) are made fully
    ; transparent, so a window they cover can be picked too. The check box of the list editor (AddHideBox) sets it, for this session
    static HideOwn := true, BoxSize := 32

    ; The finder tool, like WinSpy++'s: a sunken box with the crosshair in it; while dragging, the box is empty and the mouse is the crosshair
    static Add(g, options, onPick, onMove := "", tip := "") {
        WindowPicker._Listen()
        size := WindowPicker.BoxSize                                        ; (g scales it by DPI)
        box := g.AddText(options " w" size " h" size " +0x100 +E0x200")     ; SS_NOTIFY (clicks are the box's, not its window's), WS_EX_CLIENTEDGE: sunken
        pic := g.AddPicture("xp yp +0x100", "HICON:*" WindowPicker.FinderIcon())
        box.GetPos(&boxX, &boxY), pic.GetPos(, , &iconW, &iconH)           ; an icon control takes the icon's own size (IconSize, by DPI)
        pic.Move(boxX + (size - iconW) // 2, boxY + (size - iconH) // 2)    ; in the box's middle
        target := {Box: box, Pic: pic, OnPick: onPick, OnMove: onMove, Click: false}
        WindowPicker._targets[box.Hwnd] := target, WindowPicker._targets[pic.Hwnd] := target
        tip := (tip != "") ? tip : I18n.T("WindowPicker.Tip")
        InfoTip.Add([box, pic], box, I18n.T("WindowPicker.Title"), tip)
        return box                                                          ; (the next control is placed after the crosshair: give its x and y)
    }

    static AddTo(button, onPick, tip) {
        WindowPicker._Listen()
        SendMessage(0xF7, 1, WindowPicker.FinderIcon(false, 16), button)    ; BM_SETIMAGE, IMAGE_ICON: beside the text
        target := {Box: button, Pic: "", OnPick: onPick, OnMove: "", Click: true}
        WindowPicker._targets[button.Hwnd] := target
        button.OnEvent("Click", (*) => WindowPicker._Cover(WindowPicker._Begin(target)))   ; the keyboard's: the mouse's is taken by _OnDown
        InfoTip.Add([button], button, I18n.T("WindowPicker.Title"), tip)
    }

    static _Listen() {
        for hwnd in [WindowPicker._targets*]                                ; finders of windows closed since
            if !DllCall("IsWindow", "Ptr", hwnd)
                WindowPicker._targets.Delete(hwnd)
        if WindowPicker._hooked
            return
        WindowPicker._hooked := true
        OnMessage(0x201, (wParam, lParam, msg, hwnd) => WindowPicker._OnDown(hwnd))        ; WM_LBUTTONDOWN
        OnMessage(0x200, (wParam, lParam, msg, hwnd) => WindowPicker._OnMove(hwnd))        ; WM_MOUSEMOVE
        OnMessage(0x202, (wParam, lParam, msg, hwnd) => WindowPicker._OnUp(hwnd, true))    ; WM_LBUTTONUP
        OnMessage(0x205, (wParam, lParam, msg, hwnd) => WindowPicker._Covers(hwnd) ? WindowPicker._OnUp(hwnd, false) : "")   ; WM_RBUTTONUP: cancels
        OnMessage(0x215, (wParam, lParam, msg, hwnd) => WindowPicker._OnUp(hwnd, false))   ; WM_CAPTURECHANGED: another window took the mouse
        OnMessage(0x100, (wParam, *) => WindowPicker._OnKey(wParam))                       ; WM_KEYDOWN: Esc cancels
        OnMessage(0x20, (wParam, lParam, msg, hwnd) => WindowPicker._OnCursor(hwnd))       ; WM_SETCURSOR
    }

    ; "Hide ALTRun while dragging" (HideOwn), next to a finder
    static AddHideBox(g, options) {
        check := g.AddCheckBox(options " Checked" WindowPicker.HideOwn, I18n.T("WindowPicker.HideOwn"))
        check.OnEvent("Click", (ctrl, *) => WindowPicker.HideOwn := ctrl.Value)
        return check
    }

    ; The finder's picture, drawn here (antialiased, by GDI+) in the manner of Spy++'s: a ring with a crosshair through it, a gap and a dot
    ; in the middle. cursor: the mouse pointer while dragging, the same at the cursor's size, with a white edge so it shows on dark windows
    ; too, its hot spot the middle. Kept for the DPI (IDC_CROSS, the plain system crosshair, if GDI+ fails)
    static FinderIcon(cursor := false, iconSize := 0) {
        iconSize := iconSize || WindowPicker.IconSize
        key := (cursor ? "cursor " : "icon " iconSize " ") A_ScreenDPI
        if WindowPicker._icons.Has(key)
            return WindowPicker._icons[key]
        if cursor
            canvas := DllCall("GetSystemMetrics", "Int", 13), size := Round(canvas * 0.72)   ; SM_CXCURSOR
        else
            size := canvas := Round(iconSize * A_ScreenDPI / 96)
        width := Max(1, Round(size / 20))                                   ; the lines' width; odd lines on odd pictures, so they fill whole pixels
        if (Mod(canvas, 2) != Mod(width, 2))
            canvas += 1, size += !cursor
        if !(icon := WindowPicker._DrawFinder(canvas, size, width, cursor))
            icon := DllCall("LoadCursor", "Ptr", 0, "Ptr", 32515, "Ptr")     ; IDC_CROSS
        return WindowPicker._icons[key] := icon
    }
    static _icons := Map(), IconSize := 20

    static _DrawFinder(canvas, size, width, cursor) {
        if !ClipboardData.StartGdiplus()
            return 0
        pixels := Buffer(canvas * canvas * 4, 0), bitmap := graphics := 0
        if (DllCall("gdiplus\GdipCreateBitmapFromScan0", "Int", canvas, "Int", canvas, "Int", canvas * 4, "Int", 0x26200A, "Ptr", pixels, "Ptr*", &bitmap) || !bitmap)   ; 32bppARGB, drawn into pixels
            return 0
        DllCall("gdiplus\GdipGetImageGraphicsContext", "Ptr", bitmap, "Ptr*", &graphics)
        DllCall("gdiplus\GdipSetSmoothingMode", "Ptr", graphics, "Int", 4)  ; AntiAlias
        DllCall("gdiplus\GdipSetPixelOffsetMode", "Ptr", graphics, "Int", 4)   ; Half: pixel i is i..i+1, so a line at the middle fills whole pixels
        middle := canvas / 2, ring := size * 0.32, gap := size * 0.13, reach := size / 2
        if cursor
            Draw(0xF0FFFFFF, width + 2, 1)                                  ; the white edge first
        Draw(0xFF1F1F1F, width, 0)
        DllCall("gdiplus\GdipDeleteGraphics", "Ptr", graphics)
        DllCall("gdiplus\GdipDisposeImage", "Ptr", bitmap)
        header := Buffer(40, 0)                                             ; BITMAPINFOHEADER: top-down, 32-bit; the pixels as drawn
        NumPut("UInt", 40, "Int", canvas, "Int", -canvas, "UShort", 1, "UShort", 32, header)   ; (straight alpha, as icons take it)
        bits := 0
        if !(color := DllCall("CreateDIBSection", "Ptr", 0, "Ptr", header, "UInt", 0, "Ptr*", &bits, "Ptr", 0, "UInt", 0, "Ptr"))
            return 0
        DllCall("RtlMoveMemory", "Ptr", bits, "Ptr", pixels, "UPtr", pixels.Size)
        mask := DllCall("CreateBitmap", "Int", canvas, "Int", canvas, "UInt", 1, "UInt", 1, "Ptr", Buffer((canvas + 15) // 16 * 2 * canvas, 0), "Ptr")
        info := Buffer(8 + 3 * A_PtrSize, 0)                                ; ICONINFO: fIcon, xHotspot, yHotspot, hbmMask, hbmColor
        NumPut("Int", !cursor, "UInt", canvas // 2, "UInt", canvas // 2, info)
        NumPut("Ptr", mask, "Ptr", color, info, (A_PtrSize = 8) ? 16 : 12)
        icon := DllCall("CreateIconIndirect", "Ptr", info, "Ptr")
        DllCall("DeleteObject", "Ptr", mask), DllCall("DeleteObject", "Ptr", color)
        return icon

        Draw(argb, penWidth, grow) {                                        ; grow: the edge reaches a pixel past the lines' ends and the dot
            pen := brush := 0
            DllCall("gdiplus\GdipCreatePen1", "UInt", argb, "Float", penWidth, "Int", 2, "Ptr*", &pen)   ; 2 = UnitPixel
            DllCall("gdiplus\GdipDrawEllipse", "Ptr", graphics, "Ptr", pen, "Float", middle - ring, "Float", middle - ring, "Float", 2 * ring, "Float", 2 * ring)
            for line in [[-reach - grow, -gap + grow], [gap - grow, reach + grow]] {   ; the crosshair, out of the ring, with a gap in the middle
                DllCall("gdiplus\GdipDrawLine", "Ptr", graphics, "Ptr", pen, "Float", middle + line[1], "Float", middle, "Float", middle + line[2], "Float", middle)
                DllCall("gdiplus\GdipDrawLine", "Ptr", graphics, "Ptr", pen, "Float", middle, "Float", middle + line[1], "Float", middle, "Float", middle + line[2])
            }
            dot := width / 2 + 0.5 + grow
            DllCall("gdiplus\GdipCreateSolidFill", "UInt", argb, "Ptr*", &brush)
            DllCall("gdiplus\GdipFillEllipse", "Ptr", graphics, "Ptr", brush, "Float", middle - dot, "Float", middle - dot, "Float", 2 * dot, "Float", 2 * dot)
            DllCall("gdiplus\GdipDeleteBrush", "Ptr", brush)
            DllCall("gdiplus\GdipDeletePen", "Ptr", pen)
        }
    }

    static _OnDown(hwnd) {
        if !WindowPicker._targets.Has(hwnd)
            return
        target := WindowPicker._targets[hwnd], WindowPicker._early := false
        DllCall("SetCapture", "Ptr", target.Box.Gui.Hwnd)                   ; every mouse message to the finder's window until released
        drag := WindowPicker._Begin(target)
        if target.Click
            target.Box.Focus()                                              ; as a button does when pressed
        DllCall("SetCursor", "Ptr", WindowPicker.FinderIcon(true))
        WindowPicker._OnMove(drag.Hwnd)
        if WindowPicker._early
            WindowPicker._OnUp(drag.Hwnd, true)
        return 0
    }
    static _early := false                                                  ; a quick click on a busy PC: released while _OnDown still ran, before there was a drag to end

    ; Picking begins: ALTRun's windows out of the way
    static _Begin(target) {
        window := target.Box.Gui.Hwnd
        InfoTip.Dismiss(), hidden := []
        if WindowPicker.HideOwn {                                            ; this window and its owners: transparent, not hidden (the mouse stays captured)
            owner := window
            while owner {
                hidden.Push({Hwnd: owner, Was: WinGetTransparent(owner)})       ; (by the handle: hidden windows count too, whatever the thread's setting)
                WinSetTransparent(0, owner)
                owner := DllCall("GetWindow", "Ptr", owner, "UInt", 4, "Ptr")    ; GW_OWNER
            }
        }
        if target.Pic
            target.Pic.Visible := false                                     ; the crosshair leaves its box
        return WindowPicker._drag := {Hwnd: window, Target: target, Over: -1, Control: -1, Hidden: hidden, Cover: "", Since: 0}
    }

    ; After a click on a button (AddTo): a window over all screens, too faint to see, takes the next click. So that click never reaches the
    ; program under it, programs running as administrator work too (they don't let ALTRun see their clicks), and nothing is left to undo if
    ; ALTRun ends meanwhile. Alt+Tab still works, to bring the window to pick to the front
    static _Cover(drag) {
        cover := Gui("+AlwaysOnTop -Caption +ToolWindow -DPIScale +Owner" drag.Hwnd)
        WinSetTransparent(1, cover.Hwnd)                                    ; (0: clicks would go through)
        cover.OnEvent("Close", (*) => WindowPicker._OnUp(cover.Hwnd, false))   ; Alt+F4
        drag.Cover := cover, drag.Hwnd := cover.Hwnd, drag.Over := -1, drag.Since := A_TickCount
        DllCall("ReleaseCapture")
        cover.Show("x" SysGet(76) " y" SysGet(77) " w" SysGet(78) " h" SysGet(79))   ; SM_XVIRTUALSCREEN...: all screens
        WindowPicker._EscKey("On")
        WindowPicker._OnMove(cover.Hwnd)
    }

    ; Esc while the cover is there but another window has the keyboard (after Alt+Tab); a hotkey of the user's on Esc is left as it is
    static _EscKey(state) {
        static whileCovered := (*) => IsObject(WindowPicker._drag) && IsObject(WindowPicker._drag.Cover)
        HotIf(whileCovered)
        try Hotkey("*Esc", (*) => WindowPicker._OnKey(27), state)
        HotIf()
    }

    ; The mouse is over the button pressed: released there, it was a click
    static _OverButton(target) {
        rect := Buffer(16, 0), point := Buffer(8, 0)
        DllCall("GetWindowRect", "Ptr", target.Box.Hwnd, "Ptr", rect), DllCall("GetCursorPos", "Ptr", point)
        return DllCall("PtInRect", "Ptr", rect, "Int64", NumGet(point, "Int64")) != 0
    }

    static _Covers(hwnd) => IsObject(drag := WindowPicker._drag) && IsObject(drag.Cover) && hwnd = drag.Hwnd

    static _OnCursor(hwnd) {
        if !WindowPicker._Covers(hwnd)
            return
        DllCall("SetCursor", "Ptr", WindowPicker.FinderIcon(true))
        return true
    }

    static _OnMove(hwnd) {
        if !(IsObject(drag := WindowPicker._drag) && hwnd = drag.Hwnd)
            return
        DllCall("SetCursor", "Ptr", WindowPicker.FinderIcon(true))
        over := WindowPicker.WindowAt(), control := over ? WindowPicker.ControlAt(over) : 0
        if (over = drag.Over && control = drag.Control)
            return 0
        if (over != drag.Over) {
            drag.Over := over
            if over
                WindowPicker._ShowFrame(over), ToolTip(drag.Target.Click ? WindowPicker._ShortText(WindowPicker.Info(over), IsObject(drag.Cover)) : WindowPicker.Describe(WindowPicker.Info(over)))
            else
                WindowPicker._ShowFrame(0), ToolTip()
        }
        drag.Control := control
        if drag.Target.OnMove {                                             ; the window or the control under the mouse changed (Window Info follows it)
            WindowPicker._ShowControlFrame(over ? control : 0, over)
            if over
                drag.Target.OnMove.Call(WindowPicker.Info(over, true))
        }
        return 0
    }

    static _OnUp(hwnd, dropped) {
        if !(IsObject(drag := WindowPicker._drag) && hwnd = drag.Hwnd) {
            WindowPicker._early := WindowPicker._early || dropped
            return
        }
        if (dropped && drag.Target.Click && WindowPicker._OverButton(drag.Target)) {
            if !IsObject(drag.Cover)
                return (WindowPicker._Cover(drag), 0)
            if (A_TickCount - drag.Since < DllCall("GetDoubleClickTime", "UInt"))
                return 0                                                    ; the button was double-clicked
        }
        WindowPicker._drag := ""
        if dropped
            DllCall("ReleaseCapture")
        over := dropped ? WindowPicker.WindowAt() : 0                       ; before ALTRun's windows show again
        info := over ? WindowPicker.Info(over, true) : ""                   ; (and the control while the mouse is still on it)
        WindowPicker._ShowFrame(0), WindowPicker._ShowControlFrame(0), ToolTip()
        for each in drag.Hidden
            try WinSetTransparent(each.Was = "" ? "Off" : each.Was, each.Hwnd)
        if drag.Target.Pic
            try drag.Target.Pic.Visible := true
        if IsObject(drag.Cover) {
            WindowPicker._EscKey("Off")
            drag.Cover.Destroy()
            try WinActivate("ahk_id " drag.Target.Box.Gui.Hwnd)
        }
        if over
            SetTimer(() => drag.Target.OnPick.Call(info), -1)               ; after the message is handled (the menu waits for a click)
        return 0
    }

    static _OnKey(key) {
        if (key != 27 || !IsObject(WindowPicker._drag))                     ; VK_ESCAPE while dragging: nothing picked (and the window stays open)
            return
        DllCall("ReleaseCapture")
        if IsObject(drag := WindowPicker._drag)                             ; (WM_CAPTURECHANGED may come later, or not at all without the capture)
            WindowPicker._OnUp(drag.Hwnd, false)
        return 0
    }

    ; The top-level window under the mouse, in the order windows are stacked: not ALTRun's own (also while they are transparent,
    ; see HideOwn), not one the mouse goes through (WS_EX_TRANSPARENT), cloaked (another virtual desktop...) or minimized. 0 for none
    static WindowAt() {
        CoordMode("Mouse", "Screen")
        MouseGetPos(&mx, &my)
        own := DllCall("GetCurrentProcessId")
        for hwnd in WinGetList() {                                          ; visible windows, the top one first
            DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "UInt*", &pid := 0)
            if (pid = own)
                continue
            try {
                if (WinGetExStyle("ahk_id " hwnd) & 0x20) || WinGetMinMax("ahk_id " hwnd) = -1
                    continue
                if (!DllCall("dwmapi\DwmGetWindowAttribute", "Ptr", hwnd, "UInt", 14, "UInt*", &cloaked := 0, "UInt", 4) && cloaked)   ; DWMWA_CLOAKED
                    continue
                WinGetPos(&x, &y, &w, &h, "ahk_id " hwnd)
                if (mx >= x && mx < x + w && my >= y && my < y + h)
                    return hwnd
            }
        }
        return 0
    }

    ; The deepest visible control of window under the mouse (0: none, the window itself)
    static ControlAt(window) {
        DllCall("GetCursorPos", "Int64*", &screen := 0)
        found := 0, parent := window, point := Buffer(8)
        loop 32 {                                                           ; (nested controls: a toolbar in a rebar in a pane...)
            NumPut("Int64", screen, point)
            DllCall("ScreenToClient", "Ptr", parent, "Ptr", point)
            child := DllCall("ChildWindowFromPointEx", "Ptr", parent, "Int64", NumGet(point, "Int64"), "UInt", 0x1 | 0x4, "Ptr")   ; CWP_SKIPINVISIBLE | CWP_SKIPTRANSPARENT
            if (!child || child = parent)
                break
            found := parent := child
        }
        return found
    }

    ; A red frame around the window (0 = hidden)
    static _ShowFrame(hwnd) => WindowPicker._Outline("window", hwnd ? QuickSwitchPanel._FrameRect(hwnd) : "", "E81123", 3)

    ; A yellow frame around the control under the mouse (0 = hidden), inside the window's: only for a finder that follows the mouse
    ; (Window Info, whose Control box shows it), so it is clear which control is read. The part outside its window is left out
    static _ShowControlFrame(control, window := 0) {
        rect := ""
        try {
            if control {
                WinGetPos(&x, &y, &w, &h, "ahk_id " control)
                if window {                                                 ; (a control scrolled partly out of its window)
                    WinGetPos(&wx, &wy, &ww, &wh, "ahk_id " window)
                    right := Min(x + w, wx + ww), bottom := Min(y + h, wy + wh), x := Max(x, wx), y := Max(y, wy)
                    w := right - x, h := bottom - y
                }
                rect := {X: x, Y: y, W: w, H: h}
            }
        }
        WindowPicker._Outline("control", rect, "FFC800", 2)
    }

    ; A frame of four thin windows that let the mouse through (WS_EX_TRANSPARENT), one set per name; rect "" (or empty) hides it.
    ; Shown last = on top: the control's over the window's
    static _Outline(name, rect, color, thickness) {
        if !WindowPicker._frames.Has(name) {
            frame := []
            Loop 4 {
                g := Gui("+AlwaysOnTop -Caption +ToolWindow +E0x20 -DPIScale")
                g.BackColor := color
                frame.Push(g)
            }
            WindowPicker._frames[name] := frame
        }
        frame := WindowPicker._frames[name]
        if !(IsObject(rect) && rect.W > 0 && rect.H > 0) {
            for g in frame
                g.Hide()
            return
        }
        x := rect.X, y := rect.Y, w := rect.W, h := rect.H
        t := Max(1, Min(Win.Scale(thickness), w // 2, h // 2))              ; (a tiny control: not wider than half of it)
        for i, part in [[x, y, w, t], [x, y + h - t, w, t], [x, y, t, h], [x + w - t, y, t, h]]
            frame[i].Show("NA x" part[1] " y" part[2] " w" part[3] " h" part[4])
    }

    static Info(hwnd, atMouse := false) {
        info := {Hwnd: hwnd, Exe: "", Path: "", Pid: 0, Class: "", Title: "", Controls: 0, SelfDrawn: false, X: 0, Y: 0, W: 0, H: 0, Control: ""}
        if DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "UInt*", &pid := 0, "UInt") {
            info.Pid := pid
            try info.Exe := ProcessGetName(pid)
            try info.Path := ProcessGetPath(pid)
        }
        try WinGetPos(&x, &y, &w, &h, hwnd), info.X := x, info.Y := y, info.W := w, info.H := h
        if (atMouse && (control := WindowPicker.ControlAt(hwnd)))
            try info.Control := ControlGetClassNN(control)
        try info.Class := WinGetClass(hwnd)                                 ; (the handle itself, not "ahk_id": also a hidden window)
        try info.Title := WinGetTitle(hwnd)
        try info.Controls := WinGetControls(hwnd).Length
        info.SelfDrawn := info.Controls = 0
        return info
    }

    ; Three lines for the tooltip while dragging
    static Describe(info) {
        text := "ahk_exe " info.Exe "`nahk_class " info.Class
        if (info.Title != "")
            text .= "`n" WindowPicker.Short(info.Title)
        if info.SelfDrawn
            text .= "`n" I18n.T("WindowPicker.SelfDrawn")
        return text
    }

    ; For a button (AddTo), in plain words: the program, the title and, after a click, what to do
    static _ShortText(info, hint) => info.Exe (Trim(info.Title) != "" ? "`n" WindowPicker.Short(Trim(info.Title)) : "") (hint ? "`n" I18n.T("WindowPicker.ClickHint") : "")

    static Short(text, max := 60) => (StrLen(text) > max) ? SubStr(text, 1, max - 1) "…" : text

    ; The lines this window can be listed by: [{Line, Kind}], Kind = "exe" / "class" / "title"
    static Lines(info, format := "wintitle") {
        if (format = "exe")
            return (info.Exe != "") ? [{Line: info.Exe, Kind: "exe"}] : []
        lines := []
        if (info.Exe != "")
            lines.Push({Line: "ahk_exe " info.Exe, Kind: "exe"})
        if (info.Class != "")
            lines.Push({Line: "ahk_class " info.Class, Kind: "class"})
        if (Trim(info.Title) != "")
            lines.Push({Line: Trim(info.Title), Kind: "title"})
        return lines
    }

    ; The lines to choose from, in a small window below the finder (anchor: its box) rather than a menu at the mouse: a menu closed at
    ; the first click beside it, and the choice was lost (12-17). One row per line with its kind, the first (ahk_exe) selected;
    ; Enter / double-click / Add takes it, Esc / Cancel closes. While open, the window of the finder is disabled, as for a dialog.
    ; The program's name alone (format "exe") is taken at once. onChoose(line)
    static _chooser := ""

    static ChooseLine(info, format, onChoose, anchor := "") {
        lines := WindowPicker.Lines(info, format)
        if !lines.Length
            return
        if (format = "exe")
            return onChoose(lines[1].Line)
        WindowPicker.CloseChooser()
        owner := ""
        try owner := anchor.Gui
        g := Gui((IsObject(owner) ? "+Owner" owner.Hwnd " " : "") "-MinimizeBox", I18n.T("WindowPicker.Choose"))
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        width := 460, kindW := 110
        g.AddText("w" width, I18n.T("WindowPicker.Choose.Text"))
        list := g.AddListView("xm y+8 w" width " r" lines.Length " -Hdr -Multi +LV0x20 NoSort", ["Line", "Kind"])   ; LVS_EX_FULLROWSELECT
        for each in lines
            list.Add((A_Index = 1) ? "Select Focus" : "", WindowPicker.Short(each.Line, 80), WindowPicker.KindText(each.Kind))
        list.ModifyCol(1, width - kindW - 8), list.ModifyCol(2, kindW)
        if info.SelfDrawn
            g.AddText("xm y+6 w" width " " Win.GrayText, I18n.T("WindowPicker.SelfDrawn"))
        add := g.AddButton("xm+" (width - 170) " y+12 w80 Default", I18n.T("WindowPicker.Add"))
        cancel := g.AddButton("x+10 yp w80", I18n.T("Prefs.Cancel"))
        WindowPicker._chooser := {Gui: g, Owner: owner, Lines: lines, List: list, OnChoose: onChoose}
        add.OnEvent("Click", (*) => WindowPicker._Choose())
        list.OnEvent("DoubleClick", (*) => WindowPicker._Choose())
        cancel.OnEvent("Click", (*) => WindowPicker.CloseChooser())
        g.OnEvent("Escape", (*) => WindowPicker.CloseChooser())
        g.OnEvent("Close", (*) => WindowPicker.CloseChooser())
        if IsObject(owner)
            owner.Opt("+Disabled")
        g.Show("Hide AutoSize")
        WindowPicker._PlaceBelow(g.Hwnd, anchor)
        g.Show()
        list.Focus()
        return g
    }

    ; The selected row of the choice window is taken (Add / Enter / double-click)
    static _Choose() {
        if !IsObject(state := WindowPicker._chooser)
            return
        if !(row := state.List.GetNext(0) || state.List.GetNext(0, "F"))
            return
        line := state.Lines[row].Line
        WindowPicker.CloseChooser()
        state.OnChoose.Call(line)
    }

    ; Closes the choice window, giving the finder's window back its keyboard
    static CloseChooser() {
        if !IsObject(state := WindowPicker._chooser)
            return
        WindowPicker._chooser := ""
        if IsObject(state.Owner)
            try state.Owner.Opt("-Disabled")
        try state.Gui.Destroy()
        if IsObject(state.Owner)
            try WinActivate("ahk_id " state.Owner.Hwnd)
    }

    ; Moves the hidden window hwnd below anchor (a control), left edges lined up, onto the work area; centered on the screen without one
    static _PlaceBelow(hwnd, anchor) {
        rect := Buffer(16, 0)
        if !(IsObject(anchor) && DllCall("GetWindowRect", "Ptr", anchor.Hwnd, "Ptr", rect))
            return Win.KeepOnScreen(hwnd)
        x := NumGet(rect, 0, "Int"), y := NumGet(rect, 12, "Int") + 6
        DllCall("GetWindowRect", "Ptr", hwnd, "Ptr", rect)
        w := NumGet(rect, 8, "Int") - NumGet(rect, 0, "Int"), h := NumGet(rect, 12, "Int") - NumGet(rect, 4, "Int")
        pos := Win.FitOnScreen(x, y, w, h, Win.WorkAreaAt(x, y))
        DllCall("SetWindowPos", "Ptr", hwnd, "Ptr", 0, "Int", pos.X, "Int", pos.Y, "Int", 0, "Int", 0, "UInt", 0x15)   ; SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE
    }

    static KindText(kind) {
        switch kind {
            case "exe":   return I18n.T("WindowPicker.Kind.exe")
            case "class": return I18n.T("WindowPicker.Kind.class")
        }
        return I18n.T("WindowPicker.Kind.title")
    }

    ; text with line added at the end, on a line of its own; unchanged when it is there already (compared without case)
    static AddLine(text, line) {
        for each in TextTools.SplitLines(text)
            if (Trim(each) = line)
                return text
        text := RTrim(text, " `t`r`n")
        return (text = "") ? line : text "`r`n" line
    }
}
