;===============================================================================
; WindowPicker.ahk - pick a window by dragging a crosshair onto it (AutoHotkey v2)
;-------------------------------------------------------------------------------
; For the window lists of Preferences (Quick Switch's dialogs, date stamp windows, snippets, clipboard...) and the hotkey
; editor's "Works in": instead of looking up a window's class or program with a tool such as Window Spy, drag the finder tool
; (as in WinSpy++: a sunken box with a crosshair) onto the window. Meanwhile ALTRun's windows turn transparent (HideOwn), the
; window under the mouse is framed in red, and its program, class and title follow the mouse; Esc cancels. On release a menu
; offers the lines to add (ahk_exe program.exe / ahk_class ClassName / the title), or the program's name alone for a list of
; process names. ALTRun's own windows are skipped. A window with no standard controls (drawn by its program: Qt, Electron,
; Arke...) is marked as such: settings that read or type into controls may not work there.
;
; Usage:
;   WindowPicker.Add(g, options, onPick)     the finder (BoxSize square) at x / y of Gui g (options, e.g. "xm y20");
;                                            onPick(info) after a window was dropped on; returns its box
;   WindowPicker.AddHideBox(g, options)      the check box "Hide ALTRun while dragging" (HideOwn)
;   WindowPicker.Info(hwnd)                  {Hwnd, Exe, Path, Class, Title, Controls, SelfDrawn}
;   WindowPicker.Lines(info, format)         the lines a list can take: format "wintitle" or "exe"
;   WindowPicker.ChooseLine(info, format, onChoose)   the menu of Lines (and the self-drawn note); onChoose(line)
;===============================================================================

class WindowPicker {
    static _targets := Map(), _drag := "", _frame := "", _hooked := false
    ; Like WinSpy++'s "Minimize WinSpy++": while dragging, the window of the crosshair and its owners (Preferences) are made fully
    ; transparent, so a window they cover can be picked too. The check box of the list editor (AddHideBox) sets it, for this session
    static HideOwn := true, BoxSize := 38

    ; The finder tool, like WinSpy++'s: a sunken box with the crosshair in it; while dragging, the box is empty and the mouse is the crosshair
    static Add(g, options, onPick) {
        for hwnd in [WindowPicker._targets*]                                ; finders of windows closed since
            if !DllCall("IsWindow", "Ptr", hwnd)
                WindowPicker._targets.Delete(hwnd)
        size := WindowPicker.BoxSize                                        ; (g scales it by DPI)
        box := g.AddText(options " w" size " h" size " +0x100 +E0x200")     ; SS_NOTIFY (clicks are the box's, not its window's), WS_EX_CLIENTEDGE: sunken
        pic := g.AddPicture("xp yp +0x100", "HICON:*" WindowPicker._CrossIcon())
        box.GetPos(&boxX, &boxY), pic.GetPos(, , &iconW, &iconH)           ; an icon control takes the icon's own size (the cursor's, 32 at 100%)
        pic.Move(boxX + (size - iconW) // 2, boxY + (size - iconH) // 2)    ; in the box's middle
        target := {Box: box, Pic: pic, OnPick: onPick}
        WindowPicker._targets[box.Hwnd] := target, WindowPicker._targets[pic.Hwnd] := target
        Win.AddTooltip(box.Hwnd, I18n.T("WindowPicker.Tip")), Win.AddTooltip(pic.Hwnd, I18n.T("WindowPicker.Tip"))
        if !WindowPicker._hooked {
            WindowPicker._hooked := true
            OnMessage(0x201, (wParam, lParam, msg, hwnd) => WindowPicker._OnDown(hwnd))        ; WM_LBUTTONDOWN
            OnMessage(0x200, (wParam, lParam, msg, hwnd) => WindowPicker._OnMove(hwnd))        ; WM_MOUSEMOVE
            OnMessage(0x202, (wParam, lParam, msg, hwnd) => WindowPicker._OnUp(hwnd, true))    ; WM_LBUTTONUP
            OnMessage(0x215, (wParam, lParam, msg, hwnd) => WindowPicker._OnUp(hwnd, false))   ; WM_CAPTURECHANGED: another window took the mouse
            OnMessage(0x100, (wParam, *) => WindowPicker._OnKey(wParam))                       ; WM_KEYDOWN: Esc cancels
        }
        return box                                                          ; (the next control is placed after the crosshair: give its x and y)
    }

    ; "Hide ALTRun while dragging" (HideOwn), next to a finder
    static AddHideBox(g, options) {
        check := g.AddCheckBox(options " Checked" WindowPicker.HideOwn, I18n.T("WindowPicker.HideOwn"))
        check.OnEvent("Click", (ctrl, *) => WindowPicker.HideOwn := ctrl.Value)
        return check
    }

    ; The crosshair: the system's cross cursor, shared (not destroyed with the control)
    static _CrossIcon() => DllCall("LoadCursor", "Ptr", 0, "Ptr", 32515, "Ptr")   ; IDC_CROSS

    static _OnDown(hwnd) {
        if !WindowPicker._targets.Has(hwnd)
            return
        target := WindowPicker._targets[hwnd], window := target.Box.Gui.Hwnd
        hidden := []
        if WindowPicker.HideOwn {                                            ; this window and its owners: transparent, not hidden (the mouse stays captured)
            owner := window
            while owner {
                hidden.Push({Hwnd: owner, Was: WinGetTransparent(owner)})       ; (by the handle: hidden windows count too, whatever the thread's setting)
                WinSetTransparent(0, owner)
                owner := DllCall("GetWindow", "Ptr", owner, "UInt", 4, "Ptr")    ; GW_OWNER
            }
        }
        WindowPicker._drag := {Hwnd: window, Target: target, Over: -1, Hidden: hidden}
        target.Pic.Visible := false                                         ; the crosshair leaves its box
        DllCall("SetCapture", "Ptr", window)                                ; every mouse message to the finder's window until released
        DllCall("SetCursor", "Ptr", WindowPicker._CrossIcon())
        WindowPicker._OnMove(window)
        return 0
    }

    static _OnMove(hwnd) {
        if !(IsObject(drag := WindowPicker._drag) && hwnd = drag.Hwnd)
            return
        DllCall("SetCursor", "Ptr", WindowPicker._CrossIcon())
        over := WindowPicker.WindowAt()
        if (over = drag.Over)
            return 0
        drag.Over := over
        if !over
            return (WindowPicker._ShowFrame(0), ToolTip(), 0)
        WindowPicker._ShowFrame(over)
        ToolTip(WindowPicker.Describe(WindowPicker.Info(over)))
        return 0
    }

    static _OnUp(hwnd, dropped) {
        if !(IsObject(drag := WindowPicker._drag) && hwnd = drag.Hwnd)
            return
        WindowPicker._drag := ""
        if dropped
            DllCall("ReleaseCapture")
        over := dropped ? WindowPicker.WindowAt() : 0                       ; before ALTRun's windows show again
        WindowPicker._ShowFrame(0), ToolTip()
        for each in drag.Hidden
            try WinSetTransparent(each.Was = "" ? "Off" : each.Was, each.Hwnd)
        try drag.Target.Pic.Visible := true
        if over
            SetTimer(() => drag.Target.OnPick.Call(WindowPicker.Info(over)), -1)   ; after the message is handled (the menu waits for a click)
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

    ; A red frame around the window (0 = hidden): four thin windows that let the mouse through
    static _ShowFrame(hwnd) {
        if !IsObject(WindowPicker._frame) {
            frame := []
            Loop 4 {
                g := Gui("+AlwaysOnTop -Caption +ToolWindow +E0x20 -DPIScale")   ; WS_EX_TRANSPARENT: clicks go through
                g.BackColor := "E81123"
                frame.Push(g)
            }
            WindowPicker._frame := frame
        }
        frame := WindowPicker._frame
        if !(hwnd && IsObject(rect := QuickSwitchPanel._FrameRect(hwnd))) {
            for g in frame
                g.Hide()
            return
        }
        t := Win.Scale(3), x := rect.X, y := rect.Y, w := rect.W, h := rect.H
        for i, part in [[x, y, w, t], [x, y + h - t, w, t], [x, y, t, h], [x + w - t, y, t, h]]
            frame[i].Show("NA x" part[1] " y" part[2] " w" part[3] " h" part[4])
    }

    static Info(hwnd) {
        info := {Hwnd: hwnd, Exe: "", Path: "", Class: "", Title: "", Controls: 0, SelfDrawn: false}
        if DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "UInt*", &pid := 0, "UInt") {
            try info.Exe := ProcessGetName(pid)
            try info.Path := ProcessGetPath(pid)
        }
        try info.Class := WinGetClass("ahk_id " hwnd)
        try info.Title := WinGetTitle("ahk_id " hwnd)
        try info.Controls := WinGetControls("ahk_id " hwnd).Length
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

    ; The menu of the lines (the program's name alone is taken at once); onChoose(line)
    static ChooseLine(info, format, onChoose) {
        lines := WindowPicker.Lines(info, format)
        if !lines.Length
            return
        if (format = "exe")
            return onChoose(lines[1].Line)
        m := Menu()
        for each in lines
            m.Add(WindowPicker.Short(each.Line) "`t" WindowPicker.KindText(each.Kind), ((line, *) => onChoose(line)).Bind(each.Line))
        if info.SelfDrawn {
            m.Add()
            m.Add(I18n.T("WindowPicker.SelfDrawn"), (*) => 0)
            m.Disable(I18n.T("WindowPicker.SelfDrawn"))
        }
        m.Show()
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
