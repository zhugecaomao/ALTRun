;===============================================================================
; FontPicker.ahk - chooses the font of a text on a screenshot (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A menu of common fonts this PC has beside the bar, its last line opens a list of all of them. Not the font dialog of Windows: its
; style and size would do nothing here, and it doesn't close with OK while they are empty.
;   FontPicker.Pick(now)   -> a name, "" when nothing was chosen
;===============================================================================
class FontPicker {
    static Common := ["Segoe UI", "Arial", "Times New Roman", "Consolas", "Comic Sans MS", "Segoe Print", "Microsoft YaHei UI", "DengXian", "SimHei", "SimSun", "KaiTi", "Microsoft JhengHei UI", "Yu Gothic UI"]
    static Usual => FontPicker._Shown(Words.Font)
    static _Shown(font) => ((name := Gdip.FontName(font)) != "") ? name : font

    static Pick(now) {
        now := FontPicker._Shown(now), names := [FontPicker.Usual], listed := now = names[1]
        for each in FontPicker.Common
            if ((name := Gdip.FontName(each)) != "" && name != names[1])
                names.Push(name), listed := listed || name = now
        if !listed
            names.InsertAt(2, now)
        chosen := FontPicker._Menu(names, now)
        return (chosen > names.Length) ? FontPicker._List(now) : chosen ? names[chosen] : ""
    }

    ; -> which of them, one more: another font, 0: none. Not a Menu object: what was chosen would come only after Show returned
    static _Menu(names, now) {
        list := DllCall("CreatePopupMenu", "Ptr"), owner := IsObject(Screenshot.Editor) ? Screenshot.Editor.Gui.Hwnd : Screenshot.Overlay.Hwnd
        for name in names
            DllCall("AppendMenuW", "Ptr", list, "UInt", (name = now) ? 8 : 0, "Ptr", A_Index, "Str", StrReplace(name, "&", "&&"))   ; MF_CHECKED
        DllCall("AppendMenuW", "Ptr", list, "UInt", 0x800, "Ptr", 0, "Ptr", 0), DllCall("AppendMenuW", "Ptr", list, "UInt", 0, "Ptr", names.Length + 1, "Str", Words.Get("Menu.OtherFont"))
        WinGetPos(&x, &y, &w, &h, Screenshot.Bar.Hwnd), WinActivate(owner)  ; a menu of a window behind doesn't close with a click elsewhere
        around := Buffer(20), NumPut("UInt", 20, "Int", x, "Int", y, "Int", x + w, "Int", y + h, around)   ; below the bar or above it, not over it
        for item in Screenshot.Bar.Items
            x += (item.Id = "Font") ? item.X : 0
        chosen := DllCall("TrackPopupMenuEx", "Ptr", list, "UInt", 0x140, "Int", x, "Int", y + h, "Ptr", owner, "Ptr", around)   ; TPM_RETURNCMD | TPM_VERTICAL
        DllCall("DestroyMenu", "Ptr", list)
        return chosen
    }

    ; Every font, with a sample; in the middle of the area
    static _List(now) {
        area := Screenshot.Area, work := Screenshot.MonitorAt(area.X + area.W // 2, area.Y + area.H // 2, true), s := work.Scale, chosen := "", ended := false, points := (size) => "s" Round(size * s * 96 / A_ScreenDPI, 1)
        g := Gui("-MinimizeBox -MaximizeBox +AlwaysOnTop -DPIScale +Owner" Screenshot.Overlay.Hwnd, Words.Get("FontTitle"))
        g.MarginX := g.MarginY := Round(12 * s), g.SetFont(points(9), Words.Font), wide := Round(280 * s), half := (wide - Round(8 * s)) // 2
        list := g.AddListBox("Sort r14 w" wide, Gdip.FontNames()), sample := g.AddText("Center 0x200 w" wide " h" Round(44 * s), "AaBb 123 " Words.Get("Tip.Text"))   ; SS_CENTERIMAGE
        show_ := (*) => sample.SetFont(points(16), list.Text), use := (*) => (chosen := list.Text, ended := true), leave := (*) => (ended := true), others := [Screenshot.Overlay.Hwnd, Screenshot.Bar.Hwnd]
        if IsObject(Screenshot.Editor)
            others.Push(Screenshot.Editor.Gui.Hwnd)
        enable := (on) => (WinSetEnabled(on, others[1]), WinSetEnabled(on, others[2]), (others.Length > 2) && WinSetEnabled(on, others[3]))
        list.OnEvent("Change", show_), list.OnEvent("DoubleClick", use)
        g.AddButton("Default w" half, Words.Get("Ok")).OnEvent("Click", use), g.AddButton("x+" (wide - 2 * half) " yp w" half, Words.Get("Cancel")).OnEvent("Click", leave)
        g.OnEvent("Close", leave), g.OnEvent("Escape", leave)
        try list.Choose(now)
        show_(), g.Show("Hide"), WinGetPos(, , &w, &h, g.Hwnd), pos := Notice.Position(w, h, work, area)
        enable(false), g.Show("x" pos.X " y" pos.Y), list.Focus()
        while !ended                                                        ; destroyed here, not in an event of its own: that would free the function still running
            Sleep(20)
        enable(true), g.Destroy()                                           ; first enabled again, or Windows would bring another program to the front
        return chosen
    }
}
