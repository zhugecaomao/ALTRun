;===============================================================================
; InfoTip.ahk - a hint of the moment in a small window below a control (AutoHotkey v2)
;-------------------------------------------------------------------------------
;   InfoTip.Add(controls, box, "Folder", "This computer: C:\Pictures")   returns the tip, for SetText; no text: not shown
;   InfoTip.AddRows(list, (row) => {Title, Text} or "", () => all of it)   a tip for each row of a ListView, beside its first column
;   InfoTip.Keep(box, title, text, alert := false)   stays until Release (HotkeyBox while it records); another one comes up over it meanwhile
; For what comes and goes: how to record a hotkey or drag the finder tool, a path in full. What a setting does is on the page, in gray
; (PrefsForm.Desc). Comes up while the mouse rests on one of the controls (a label, its box), not for
; the focus: a box keeps that, so the tip would stay over the settings below it. Never takes the focus, clicks go through. A line with a
; tab: two columns. Screen readers get the text as the box's description, the search in Preferences finds it (TextOf).
; Not Windows' own tooltip: that has no title, wraps only at a fixed width and can't be styled while visual styles are on.
;===============================================================================
class InfoTip {
    static WaitMs := 400, NextMs := 100, Width := 340, Tab := 116            ; to the first one, to the next while one is shown (as Windows); at 96 DPI
    static Back := "FFFFFF", TitleColor := "1B1B1B", AlertColor := "C42B1C", TextColor := "505050", Accent := "0078D4", Edge := "C8C8C8"
    static Gui := "", Shown := "", _tips := Map(), _over := 0, _kept := "", _root := 0
    static _rows := Map(), _row := 0                                       ; the lists of AddRows, the row the mouse is over

    static _Listen() {
        static listening := false
        if !listening
            listening := true, OnMessage(0x200, (wParam, lParam, msg, hwnd) => InfoTip._OnMove(hwnd)), OnMessage(0x2A3, (wParam, lParam, msg, hwnd) => InfoTip._OnLeave(hwnd))   ; WM_MOUSEMOVE, WM_MOUSELEAVE
    }
    static AddRows(list, tipOf, words) {                                    ; words: the texts of all rows, for TextOf
        InfoTip._Listen(), InfoTip._Forget(0)
        InfoTip._rows[list.Hwnd] := {List: list, Root: DllCall("GetAncestor", "Ptr", list.Hwnd, "UInt", 2, "Ptr"), Of: tipOf, Words: words}
    }

    static Add(controls, box, title, text) {
        InfoTip._Listen()
        tip := InfoTip._New(box, title, text)
        if (tip.Root != InfoTip._root)
            InfoTip._root := tip.Root, InfoTip._Forget(0)
        for ctrl in controls {
            InfoTip._tips[ctrl.Hwnd] := tip
            if (ctrl.Type = "Text")
                ctrl.Opt("+0x100")                                          ; SS_NOTIFY: gets mouse messages
        }
        if (box.Type = "ComboBox")
            InfoTip._tips[DllCall("GetWindow", "Ptr", box.Hwnd, "UInt", 5, "Ptr")] := tip   ; GW_CHILD: the box the mouse is over
        if (box.Type = "ComboBox" || box.Type = "DDL")
            box.OnCommand(7, (*) => InfoTip.Hide())                         ; CBN_DROPDOWN: not over the list
        InfoTip.Describe(box.Hwnd, StrReplace(text, "`t", ": "))
        return tip
    }
    static _New(box, title, text, alert := false) => {Title: title, Text: text, Box: box.Hwnd, Root: DllCall("GetAncestor", "Ptr", box.Hwnd, "UInt", 2, "Ptr"), Alert: alert}   ; GA_ROOT; Alert: the title in red

    static SetText(tip, text) {                                             ; tip: from Add
        if (tip.Text = text)
            return
        tip.Text := text, InfoTip.Describe(tip.Box, text)
        if (InfoTip.Shown = tip)
            InfoTip.Hide(), InfoTip.Show(tip)
    }
    static TextOf(hwnd) => InfoTip._rows.Has(hwnd) ? InfoTip._rows[hwnd].Words.Call() : InfoTip._tips.Has(hwnd) ? InfoTip._tips[hwnd].Text : ""

    static Clear(root) {                                                    ; the window closes
        if (IsObject(InfoTip.Shown) && InfoTip.Shown.Root = root)
            InfoTip.Hide()
        InfoTip._Forget(root), InfoTip._over := 0
    }
    static _Forget(root) {                                                  ; the tips of this window and of closed ones: a control's handle can be another one's later
        for tips in [InfoTip._tips, InfoTip._rows]
            for hwnd in [tips*]
                if (tips[hwnd].Root = root || !DllCall("IsWindow", "Ptr", hwnd))
                    tips.Delete(hwnd)
    }

    static Keep(box, title, text, alert := false) {
        InfoTip._kept := InfoTip._New(box, title, text, alert), InfoTip.Show(InfoTip._kept)
    }
    static Release() {
        kept := InfoTip._kept, InfoTip._kept := ""
        if (IsObject(kept) && InfoTip.Shown = kept)
            InfoTip.Hide()
    }
    static Dismiss() {                                                      ; a drag starts on the control: gone, and not coming up a moment later
        InfoTip._over := 0, InfoTip.Hide()
    }

    static _OnMove(hwnd) {
        if InfoTip._rows.Has(hwnd)
            return InfoTip._OnRow(hwnd)
        if (hwnd = InfoTip._over || !InfoTip._tips.Has(hwnd))
            return
        InfoTip._over := hwnd, tip := InfoTip._tips[hwnd]
        track := Buffer(24, 0), NumPut("UInt", 24, "UInt", 2, "Ptr", hwnd, track), DllCall("TrackMouseEvent", "Ptr", track)   ; TME_LEAVE
        SetTimer(() => (InfoTip._over = hwnd && !SendMessage(0x157, 0, 0, tip.Box)) ? InfoTip.Show(InfoTip._For(tip)) : 0, -(IsObject(InfoTip.Shown) ? InfoTip.NextMs : InfoTip.WaitMs))   ; CB_GETDROPPEDSTATE
    }
    static _OnRow(hwnd) {
        row := InfoTip.RowAt(hwnd)
        if (hwnd = InfoTip._over && row = InfoTip._row)
            return
        InfoTip._over := hwnd, InfoTip._row := row
        track := Buffer(24, 0), NumPut("UInt", 24, "UInt", 2, "Ptr", hwnd, track), DllCall("TrackMouseEvent", "Ptr", track)   ; TME_LEAVE
        SetTimer(() => (InfoTip._over = hwnd && InfoTip._row = row) ? InfoTip.ShowRow(hwnd, row) : 0, -(IsObject(InfoTip.Shown) ? InfoTip.NextMs : InfoTip.WaitMs))
    }
    static ShowRow(hwnd, row) {
        if !InfoTip._rows.Has(hwnd)
            return
        if (row && IsObject(about := InfoTip._rows[hwnd].Of.Call(row)))
            tip := InfoTip._New(InfoTip._rows[hwnd].List, about.Title, about.Text), tip.Row := row
                , tip.Width := Max(200, SendMessage(0x101D, 1, 0, hwnd) * 96 // A_ScreenDPI - 28), InfoTip.Show(tip)   ; LVM_GETCOLUMNWIDTH: as wide as the second column with its margins, inside the window
        else InfoTip.Hide()
    }
    static RowAt(hwnd) {                                                    ; the row of a list the mouse is over, 0: none
        hit := Buffer(24, 0), DllCall("GetCursorPos", "Ptr", hit), DllCall("ScreenToClient", "Ptr", hwnd, "Ptr", hit)
        return SendMessage(0x1039, 0, hit.Ptr, hwnd) + 1                    ; LVM_SUBITEMHITTEST
    }
    static _For(tip) => (IsObject(InfoTip._kept) && InfoTip._kept.Box = tip.Box) ? InfoTip._kept : tip   ; over the box that records: how to record, not what the setting does
    static _OnLeave(hwnd) {                                                 ; a moment later: from a label to its box it stays
        if (hwnd = InfoTip._over)
            InfoTip._over := 0, SetTimer(() => (InfoTip._over && InfoTip._tips.Has(InfoTip._over) && InfoTip._tips[InfoTip._over] = InfoTip.Shown) ? 0 : IsObject(InfoTip._kept) ? InfoTip.Show(InfoTip._kept) : InfoTip.Hide(), -InfoTip.NextMs - 50)
    }

    static Show(tip) => InfoTip._Whole(() => InfoTip._Build(tip))
    ; Not interrupted: closing the window halfway (Esc, its X) takes the tip's window along, and the next line about it would be an error
    static _Whole(action) {
        wasCritical := Critical("On")
        try action()
        finally Critical(wasCritical)
    }

    static _Build(tip) {
        if (InfoTip.Shown = tip)
            return
        InfoTip.Hide()
        if (tip.Text = "" || !DllCall("IsWindowVisible", "Ptr", tip.Box))   ; also false for a closed window
            return
        width := tip.HasOwnProp("Width") ? tip.Width : InfoTip.Width
        for word in StrSplit(tip.Text, " ")
            if (InStr(word, "\") > 0)                                       ; a path isn't wrapped: as wide as it is
                width := Max(width, Min(Ceil(Win.TextExtent(tip.Box, word) * 96 / A_ScreenDPI) + 4, 600))
        g := Gui("-Caption +ToolWindow +E0x08000020 +Owner" tip.Root, "ALTRun Info"), g.BackColor := InfoTip.Back, g.MarginX := 14, g.MarginY := 11   ; WS_EX_NOACTIVATE | WS_EX_TRANSPARENT
        g.SetFont("s9 bold c" (tip.Alert ? InfoTip.AlertColor : InfoTip.TitleColor), ThemeManager.FontName()), g.AddText("x14 y11 0x80 w" width, tip.Title), g.SetFont("s9 norm c" InfoTip.TextColor)
        for line in StrSplit(tip.Text, "`n") {
            if ((tab := InStr(line, "`t")) > 0)
                g.AddText("x14 y+4 0x80 w" (InfoTip.Tab - 6), SubStr(line, 1, tab - 1)), g.AddText("x" (14 + InfoTip.Tab) " yp 0x80 w" (width - InfoTip.Tab), SubStr(line, tab + 1))
            else
                g.AddText("x14 y+5 0x80 w" width, line)                     ; SS_NOPREFIX: & as it is
        }
        g.Show("Hide AutoSize"), g.GetClientPos(, , &w, &h)
        for line in [[0, 0, w, 1, InfoTip.Edge], [w - 1, 0, 1, h, InfoTip.Edge], [0, h - 1, w, 1, InfoTip.Edge], [0, 0, 4, h, InfoTip.Accent]]
            g.AddText("x" line[1] " y" line[2] " w" line[3] " h" line[4] " Background" line[5])
        at := InfoTip._At(tip, g), Win.SetCorner(g.Hwnd), Win.SetBorderColor(g.Hwnd, InfoTip.Edge), g.Show("NA x" at.X " y" at.Y)
        InfoTip.Gui := g, InfoTip.Shown := tip
    }

    static _At(tip, g) {
        WinGetPos(, , &w, &h, g.Hwnd), WinGetPos(&x, &y, , &boxH, tip.Box)
        if tip.HasOwnProp("Row") {                                          ; below its row, from the second column on: the check boxes and names stay in sight
            rect := Buffer(16, 0), NumPut("Int", 0, "Int", 1, rect), SendMessage(0x1038, tip.Row - 1, rect.Ptr, tip.Box)   ; LVM_GETSUBITEMRECT
            boxH := NumGet(rect, 12, "Int") - NumGet(rect, 4, "Int"), DllCall("ClientToScreen", "Ptr", tip.Box, "Ptr", rect), x := NumGet(rect, 0, "Int"), y := NumGet(rect, 4, "Int")
        }
        info := Buffer(40, 0), NumPut("UInt", 40, info), DllCall("GetMonitorInfoW", "Ptr", DllCall("MonitorFromWindow", "Ptr", tip.Box, "UInt", 2, "Ptr"), "Ptr", info)
        return InfoTip.Place(x, y, boxH, w, h, {Left: NumGet(info, 20, "Int"), Top: NumGet(info, 24, "Int"), Right: NumGet(info, 28, "Int"), Bottom: NumGet(info, 32, "Int")}, Win.Scale(6))
    }
    static Follow() => InfoTip._Whole(() => InfoTip._Move())                 ; the window was moved: below its box again
    static _Move() {
        if !IsObject(InfoTip.Shown)
            return
        at := InfoTip._At(InfoTip.Shown, InfoTip.Gui), WinGetPos(&x, &y, , , InfoTip.Gui.Hwnd)
        if (at.X != x || at.Y != y)
            WinMove(at.X, at.Y, , , InfoTip.Gui.Hwnd)
    }

    ; Pure function: a tip of w x h for a box at x, y, boxH high: below it, above when there is no room there but above. Lined up with the box, also
    ; beyond the window's edge (as Windows' tooltips: moved aside it would seem to be about the box there); only the monitor's edge moves it
    static Place(x, y, boxH, w, h, area, gap) {
        top := y + boxH + gap
        return {X: Max(Min(x, area.Right - w), area.Left), Y: (top + h > area.Bottom && y - h - gap >= area.Top) ? y - h - gap : top}
    }

    static Hide() {
        if IsObject(InfoTip.Gui)
            try InfoTip.Gui.Destroy()                                       ; (already gone with the window it belongs to)
        InfoTip.Gui := "", InfoTip.Shown := ""
    }

    ; The description a screen reader finds at the control (IAccPropServices.SetHwndPropStr); without it the tip is only for the eyes
    static Describe(hwnd, text) {
        static services := ""
        try {
            if (services = "")
                services := ComObject("{B5F8350B-0548-48B1-A6EE-88BD00B4A5E7}", "{6E26E776-04F0-495D-80E4-3330352E3169}")
            property := Buffer(16), DllCall("ole32\CLSIDFromString", "Str", "{4D48DFE4-BD3F-491F-A648-492D6F20C588}", "Ptr", property)   ; PROPID_ACC_DESCRIPTION
            ComCall(7, services, "Ptr", hwnd, "UInt", 0xFFFFFFFC, "UInt", 0, "Ptr", property, "Str", text)   ; OBJID_CLIENT; a GUID by value goes as its address (64-bit)
        } catch as e
            Logger.Debug("InfoTip: no description for screen readers (" e.Message ")")
    }
}
