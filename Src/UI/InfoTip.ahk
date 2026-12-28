;===============================================================================
; InfoTip.ahk - what a setting does, in a small window below it (AutoHotkey v2)
;-------------------------------------------------------------------------------
;   InfoTip.Add(controls, box, "File name", "Type text and these parts:`n{HHmm}`t1630")   returns the tip, for SetText
; For a page without room for a description of each setting. Comes up when the mouse rests on one of the controls (a label, its box), and when
; the box gets the focus with the keyboard; for a box to type in also after a click, and it stays while typing. Never takes the focus, clicks
; go through. A line with a tab: two columns. Screen readers get the text as the box's description, the search in Preferences finds it (TextOf).
; Not Windows' own tooltip: that has no title, wraps only at a fixed width and can't be styled while visual styles are on.
;===============================================================================
class InfoTip {
    static WaitMs := 400, NextMs := 100, Width := 340, Tab := 116            ; to the first one, to the next while one is shown (as Windows); at 96 DPI
    static Back := "FFFFFF", TitleColor := "1B1B1B", TextColor := "505050", Accent := "0078D4", Edge := "C8C8C8"
    static Gui := "", Shown := "", _tips := Map(), _over := 0, _typing := false

    static Add(controls, box, title, text) {
        static listening := false
        if !listening
            listening := true, OnMessage(0x200, (wParam, lParam, msg, hwnd) => InfoTip._OnMove(hwnd)), OnMessage(0x2A3, (wParam, lParam, msg, hwnd) => InfoTip._OnLeave(hwnd))   ; WM_MOUSEMOVE, WM_MOUSELEAVE
        tip := {Title: title, Text: text, Box: box.Hwnd}, typed := box.Type = "Edit" || box.Type = "ComboBox"
        for ctrl in controls {
            InfoTip._tips[ctrl.Hwnd] := tip
            if (ctrl.Type = "Text")
                ctrl.Opt("+0x100")                                          ; SS_NOTIFY: gets mouse messages
        }
        if (box.Type = "ComboBox")
            InfoTip._tips[DllCall("GetWindow", "Ptr", box.Hwnd, "UInt", 5, "Ptr")] := tip   ; GW_CHILD: the box the mouse is over
        if (box.Type = "ComboBox" || box.Type = "DDL")
            box.OnCommand(7, (*) => InfoTip.Hide())                         ; CBN_DROPDOWN: not over the list
        box.OnEvent("Focus", (*) => (typed || !GetKeyState("LButton", "P")) ? InfoTip.Show(tip, typed) : 0)
        box.OnEvent("LoseFocus", (*) => (InfoTip.Shown = tip) ? InfoTip.Hide() : 0)
        InfoTip._Describe(box.Hwnd, StrReplace(text, "`t", ": "))
        return tip
    }
    static SetText(tip, text) {                                             ; tip: from Add
        if (tip.Text = text)
            return
        tip.Text := text, InfoTip._Describe(tip.Box, text)
        if (InfoTip.Shown = tip)
            typing := InfoTip._typing, InfoTip.Hide(), InfoTip.Show(tip, typing)
    }
    static TextOf(hwnd) => InfoTip._tips.Has(hwnd) ? InfoTip._tips[hwnd].Text : ""

    static Clear() {                                                        ; the window closes: its controls' handles can be another window's later
        InfoTip.Hide(), InfoTip._tips := Map(), InfoTip._over := 0
    }

    static _OnMove(hwnd) {
        if (hwnd = InfoTip._over || !InfoTip._tips.Has(hwnd))
            return
        InfoTip._over := hwnd, tip := InfoTip._tips[hwnd]
        track := Buffer(24, 0), NumPut("UInt", 24, "UInt", 2, "Ptr", hwnd, track), DllCall("TrackMouseEvent", "Ptr", track)   ; TME_LEAVE
        SetTimer(() => (InfoTip._over = hwnd && !InfoTip._typing && !SendMessage(0x157, 0, 0, tip.Box)) ? InfoTip.Show(tip) : 0, -(IsObject(InfoTip.Shown) ? InfoTip.NextMs : InfoTip.WaitMs))   ; CB_GETDROPPEDSTATE
    }
    static _OnLeave(hwnd) {                                                 ; a moment later: from a label to its box it stays
        if (hwnd = InfoTip._over)
            InfoTip._over := 0, SetTimer(() => (InfoTip._typing || InfoTip._over && InfoTip._tips.Has(InfoTip._over) && InfoTip._tips[InfoTip._over] = InfoTip.Shown) ? 0 : InfoTip.Hide(), -InfoTip.NextMs - 50)
    }

    static Show(tip, typing := false) {
        if (InfoTip.Shown = tip) {
            InfoTip._typing := typing
            return
        }
        InfoTip.Hide()
        if !DllCall("IsWindowVisible", "Ptr", tip.Box)                      ; also false for a closed window
            return
        owner := DllCall("GetAncestor", "Ptr", tip.Box, "UInt", 2, "Ptr")   ; GA_ROOT
        width := InfoTip.Width
        for word in StrSplit(tip.Text, " ")
            if (InStr(word, "\") > 0)                                       ; a path isn't wrapped: as wide as it is
                width := Max(width, Min(Ceil(Win.TextExtent(tip.Box, word) * 96 / A_ScreenDPI) + 4, 600))
        g := Gui("-Caption +ToolWindow +E0x08000020 +Owner" owner, "ALTRun Info"), g.BackColor := InfoTip.Back, g.MarginX := 14, g.MarginY := 11   ; WS_EX_NOACTIVATE | WS_EX_TRANSPARENT
        g.SetFont("s9 bold c" InfoTip.TitleColor, ThemeManager.FontName()), g.AddText("x14 y11 w" width, tip.Title), g.SetFont("s9 norm c" InfoTip.TextColor)
        for line in StrSplit(tip.Text, "`n") {
            if ((tab := InStr(line, "`t")) > 0)
                g.AddText("x14 y+4 w" (InfoTip.Tab - 6), SubStr(line, 1, tab - 1)), g.AddText("x" (14 + InfoTip.Tab) " yp w" (width - InfoTip.Tab), SubStr(line, tab + 1))
            else
                g.AddText("x14 y+5 w" width, line)
        }
        g.Show("Hide AutoSize"), g.GetClientPos(, , &w, &h)
        for line in [[0, 0, w, 1, InfoTip.Edge], [w - 1, 0, 1, h, InfoTip.Edge], [0, h - 1, w, 1, InfoTip.Edge], [0, 0, 4, h, InfoTip.Accent]]
            g.AddText("x" line[1] " y" line[2] " w" line[3] " h" line[4] " Background" line[5])
        WinGetPos(, , &w, &h, g.Hwnd), WinGetPos(&x, &y, , &boxH, tip.Box), WinGetPos(&ownerX, , &ownerW, , owner)
        info := Buffer(40, 0), NumPut("UInt", 40, info), DllCall("GetMonitorInfoW", "Ptr", DllCall("MonitorFromWindow", "Ptr", tip.Box, "UInt", 2, "Ptr"), "Ptr", info)
        at := InfoTip.Place(x, y, boxH, w, h, ownerX + ownerW - Win.Scale(14), {Left: NumGet(info, 20, "Int"), Right: NumGet(info, 28, "Int"), Bottom: NumGet(info, 32, "Int")}, Win.Scale(6))
        Win.SetCorner(g.Hwnd), Win.SetBorderColor(g.Hwnd, InfoTip.Edge), g.Show("NA x" at.X " y" at.Y)
        InfoTip.Gui := g, InfoTip.Shown := tip, InfoTip._typing := typing
    }

    ; Pure function: a tip of w x h for a box at x, y, boxH high: below it, above when there is no room; not beyond right (the window's edge) nor the monitor
    static Place(x, y, boxH, w, h, right, area, gap) {
        top := y + boxH + gap
        return {X: Max(Min(x, right - w, area.Right - w), area.Left), Y: (top + h > area.Bottom) ? y - h - gap : top}
    }

    static Hide() {
        if IsObject(InfoTip.Gui)
            try InfoTip.Gui.Destroy()                                       ; (already gone with the window it belongs to)
        InfoTip.Gui := "", InfoTip.Shown := "", InfoTip._typing := false
    }

    ; The description a screen reader finds at the control (IAccPropServices.SetHwndPropStr); without it the tip is only for the eyes
    static _Describe(hwnd, text) {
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
