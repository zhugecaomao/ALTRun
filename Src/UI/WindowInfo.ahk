;===============================================================================
; WindowInfo.ahk - Window Info: what a window is, for settings and hotkeys (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The system command "Window Info" (Id WindowInfo), in the manner of WinSpy++ and AutoHotkey's Window Spy: the title, class,
; program, path, process ID, handle, position and size of a window, and the control under the mouse, in boxes that can be
; selected and copied. It opens on the window ALTRun was called over (App.PreviousWindow); the finder tool (WindowPicker)
; picks another one. Control: the control with the keyboard focus, or for a window picked, the one under the mouse. The boxes follow the mouse while dragging (when ALTRun isn't hidden then), and keep the window dropped on.
; Copy All puts every line on the clipboard; Open Folder shows the program in the file manager.
;
; Usage:
;   WindowInfo.Show(hwnd)     opens it (or brings it to the front), showing hwnd if it is a window of another program
;===============================================================================

class WindowInfo {
    static Gui := "", _boxes := Map(), _info := "", _buttons := [], _close := ""
    static Icon := "res:imageres.dll,-81"                                ; (the system command and a window's action: as Properties)
    static Fields := ["Title", "Class", "Program", "Path", "Pid", "Handle", "Position", "Control"]

    static Show(hwnd := 0) {
        if !WindowInfo._Open()
            WindowInfo._Build()
        if (hwnd && DllCall("IsWindow", "Ptr", hwnd) && WindowInfo._Other(hwnd)) {
            info := WindowPicker.Info(hwnd)
            try info.Control := ControlGetClassNN(ControlGetFocus(hwnd))      ; not picked by the mouse: the control with the keyboard focus
            WindowInfo.Fill(info)
        }
        Win.ShowOnScreen(WindowInfo.Gui)
        try WindowInfo._close.Focus()                                       ; (not the check box first in the window)
        return WindowInfo.Gui
    }

    ; The window is open. (Closing destroys it and forgets it: the Hwnd of a destroyed Gui throws "Gui has no window.", which
    ; made every later Show fail, 12-17)
    static _Open() {
        try return IsObject(WindowInfo.Gui) && DllCall("IsWindow", "Ptr", WindowInfo.Gui.Hwnd)
        return false
    }

    static Close() {
        try WindowInfo.Gui.Destroy()
        WindowInfo.Gui := "", WindowInfo._info := ""
    }

    ; A window of another program (ALTRun's own aren't shown: the search window is what ALTRun was called from)
    static _Other(hwnd) {
        DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "UInt*", &pid := 0)
        return pid && pid != DllCall("GetCurrentProcessId")
    }

    static _Build() {
        g := Gui("-MinimizeBox", I18n.T("Sys.WindowInfo"))
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        width := 500, labelW := 96, hideW := 190
        finder := WindowPicker.Add(g, "xm ym", (info) => WindowInfo.Fill(info), (info) => WindowInfo.Fill(info), I18n.T("WindowInfo.Tip"))
        finder.GetPos(&finderX, &finderY, &finderW, &finderH)
        drag := g.AddText("x" (finderX + finderW + 8) " y" finderY " w" (width - finderW - hideW - 24), I18n.T("WindowPicker.Drag"))
        drag.GetPos(, , , &dragH), drag.Move(, finderY + (finderH - dragH) // 2)   ; on the finder's middle
        WindowPicker.AddHideBox(g, "x" (finderX + width - hideW) " y" finderY " w" hideW " h" finderH)
        g.AddText("xm y" (finderY + finderH + 10) " w" width " h1 0x10")
        WindowInfo._boxes := Map()
        for field in WindowInfo.Fields {
            g.AddText("xm y+10 w" labelW, WindowInfo.Label(field))
            box := g.AddEdit("x+8 yp-3 w" (width - labelW - 8) " r1 ReadOnly -Wrap -VScroll", "")
            WindowInfo._boxes[field] := box
        }
        g.AddText("xm y+14 w" width " h1 0x10")
        copy := g.AddButton("xm y+12 w110", I18n.T("WindowInfo.CopyAll"))
        copy.OnEvent("Click", (*) => WindowInfo.CopyAll())
        folder := g.AddButton("x+8 yp w110", I18n.T("WindowInfo.OpenFolder"))
        folder.OnEvent("Click", (*) => WindowInfo.OpenFolder())
        close := g.AddButton("xm+" (width - 80) " yp w80 Default", I18n.T("WindowInfo.Close"))
        close.OnEvent("Click", (*) => WindowInfo.Close())
        WindowInfo._buttons := [copy, folder], WindowInfo._close := close
        for each in WindowInfo._buttons
            each.Enabled := false                                           ; until a window is shown
        g.OnEvent("Escape", (*) => WindowInfo.Close())
        g.OnEvent("Close", (*) => WindowInfo.Close())
        WindowInfo.Gui := g, WindowInfo._info := ""
        return g
    }

    ; The boxes for info (WindowPicker.Info)
    static Fill(info) {
        if !WindowInfo._Open()
            return
        WindowInfo._info := info
        for field, text in WindowInfo.Values(info)
            if (WindowInfo._boxes[field].Value != text)                     ; (unchanged ones keep a selection made in them)
                WindowInfo._boxes[field].Value := text
        WindowInfo._buttons[1].Enabled := true
        WindowInfo._buttons[2].Enabled := info.Path != ""
    }

    ; The name of a field, before its box
    static Label(field) {
        switch field {
            case "Title":    return I18n.T("WindowInfo.Field.Title")
            case "Class":    return I18n.T("WindowInfo.Field.Class")
            case "Program":  return I18n.T("WindowInfo.Field.Program")
            case "Path":     return I18n.T("WindowInfo.Field.Path")
            case "Pid":      return I18n.T("WindowInfo.Field.Pid")
            case "Handle":   return I18n.T("WindowInfo.Field.Handle")
            case "Position": return I18n.T("WindowInfo.Field.Position")
            case "Control":  return I18n.T("WindowInfo.Field.Control")
        }
        return field
    }

    ; field -> the text of its box
    static Values(info) {
        values := Map()
        values["Title"] := info.Title
        values["Class"] := info.Class
        values["Program"] := info.Exe
        values["Path"] := info.Path
        values["Pid"] := info.Pid ? info.Pid : ""
        values["Handle"] := Format("0x{:X}", info.Hwnd)
        values["Position"] := Format("{}, {}   {} × {}", info.X, info.Y, info.W, info.H)
        values["Control"] := (info.Control != "") ? info.Control : info.SelfDrawn ? I18n.T("WindowPicker.SelfDrawn") : ""
        return values
    }

    ; Every field as "Label: text" on a line of its own, and the lines a window list takes (ahk_exe / ahk_class)
    static Text(info) {
        values := WindowInfo.Values(info), text := ""
        for field in WindowInfo.Fields
            text .= WindowInfo.Label(field) ": " values[field] "`r`n"
        for line in WindowPicker.Lines(info)
            if (line.Kind != "title")
                text .= line.Line "`r`n"
        return RTrim(text, "`r`n")
    }

    static CopyAll() {
        if IsObject(WindowInfo._info)
            ActionCatalog.CopyText(WindowInfo.Text(WindowInfo._info))       ; (with the "Copied" notice; a busy clipboard is said)
    }

    static OpenFolder() {
        if (IsObject(WindowInfo._info) && WindowInfo._info.Path != "")
            ActionCatalog.Reveal(WindowInfo._info.Path)
    }
}
