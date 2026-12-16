;===============================================================================
; WindowPicker.ahk - pick a window by dragging a crosshair onto it (AutoHotkey v2)
;-------------------------------------------------------------------------------
; For the window lists of Preferences (Quick Switch's dialogs, date stamp windows, snippets, clipboard...) and the hotkey
; editor's "Works in": instead of looking up a window's class or program with a tool such as Window Spy, drag the crosshair
; onto the window. While dragging, the window under the mouse is framed in red and its program, class and title follow the
; mouse (dropped on nothing or on an ALTRun window: nothing picked); on release a menu offers the lines to add (ahk_exe program.exe / ahk_class ClassName / the title), or the program's
; name alone for a list of process names. ALTRun's own windows are skipped. A window with no standard controls (drawn by
; its program: Qt, Electron, Arke...) is marked as such in the menu: settings that read or type into controls may not work there.
;
; Usage:
;   WindowPicker.Add(g, options, onPick)     the crosshair at the next position of Gui g (options: AddPicture's, e.g. "x+8 yp");
;                                            onPick(info) after a window was dropped on; returns the control
;   WindowPicker.Info(hwnd)                  {Hwnd, Exe, Path, Class, Title, Controls, SelfDrawn}
;   WindowPicker.Lines(info, format)         the lines a list can take: format "wintitle" or "exe"
;   WindowPicker.ChooseLine(info, format, onChoose)   the menu of Lines (and the self-drawn note); onChoose(line)
;===============================================================================

class WindowPicker {
    static _targets := Map(), _drag := "", _frame := "", _hooked := false

    static Add(g, options, onPick) {
        for hwnd in [WindowPicker._targets*]                                ; crosshairs of windows closed since
            if !DllCall("IsWindow", "Ptr", hwnd)
                WindowPicker._targets.Delete(hwnd)
        pic := g.AddPicture(options " w" Win.Scale(24) " h" Win.Scale(24) " +0x100", "HICON:*" WindowPicker._CrossIcon())   ; SS_NOTIFY
        WindowPicker._targets[pic.Hwnd] := {Pic: pic, OnPick: onPick}
        Win.AddTooltip(pic.Hwnd, I18n.T("WindowPicker.Tip"))
        if !WindowPicker._hooked {
            WindowPicker._hooked := true
            OnMessage(0x201, (wParam, lParam, msg, hwnd) => WindowPicker._OnDown(hwnd))        ; WM_LBUTTONDOWN
            OnMessage(0x200, (wParam, lParam, msg, hwnd) => WindowPicker._OnMove(hwnd))        ; WM_MOUSEMOVE
            OnMessage(0x202, (wParam, lParam, msg, hwnd) => WindowPicker._OnUp(hwnd, true))    ; WM_LBUTTONUP
            OnMessage(0x215, (wParam, lParam, msg, hwnd) => WindowPicker._OnUp(hwnd, false))   ; WM_CAPTURECHANGED: Esc, another window...
        }
        pic.OnEvent("Click", (*) => 0)                                      ; (the drag is handled by the messages above)
        return pic
    }

    ; The crosshair: the system's cross cursor, shared (not destroyed with the control)
    static _CrossIcon() => DllCall("LoadCursor", "Ptr", 0, "Ptr", 32515, "Ptr")   ; IDC_CROSS

    static _OnDown(hwnd) {
        if !WindowPicker._targets.Has(hwnd)
            return
        target := WindowPicker._targets[hwnd]
        WindowPicker._drag := {Hwnd: hwnd, Target: target, Over: 0}
        DllCall("SetCapture", "Ptr", hwnd)
        DllCall("SetCursor", "Ptr", WindowPicker._CrossIcon())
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
        info := WindowPicker.Info(over)
        WindowPicker._ShowFrame(over)
        ToolTip(WindowPicker.Describe(info))
        return 0
    }

    static _OnUp(hwnd, dropped) {
        if !(IsObject(drag := WindowPicker._drag) && hwnd = drag.Hwnd)
            return
        WindowPicker._drag := ""
        if dropped
            DllCall("ReleaseCapture")
        WindowPicker._ShowFrame(0), ToolTip()
        over := dropped ? WindowPicker.WindowAt() : 0
        if over
            SetTimer(() => drag.Target.OnPick.Call(WindowPicker.Info(over)), -1)   ; after the message is handled (the menu waits for a click)
        return 0
    }

    ; The top-level window under the mouse, 0 for none or one of ALTRun's own windows
    static WindowAt() {
        CoordMode("Mouse", "Screen")
        MouseGetPos(, , &under)
        if !under
            return 0
        DllCall("GetWindowThreadProcessId", "Ptr", under, "UInt*", &pid := 0)
        return (pid = DllCall("GetCurrentProcessId")) ? 0 : under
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
