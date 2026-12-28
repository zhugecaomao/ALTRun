;===============================================================================
; InfoTip.ahk - what a setting does, in a small window beside it (AutoHotkey v2)
;-------------------------------------------------------------------------------
;   InfoTip.Add(box, "Border", "A line around the picture, in the color and width of the outline.")
; Comes up when the mouse rests on the box, and while a text box has the focus, so it can be read while typing. Goes when the mouse or the
; focus leaves, with a key it stays. It never takes the focus, clicks go through it. "`t" in the text: two columns (examples).
;===============================================================================
class InfoTip {
    static WaitMs := 400, MaxWidth := 340
    static Light := {Back: "FFFFFF", Title: "1B1B1B", Text: "5A5A5A", Accent: "0078D4", Edge: "D0D0D0"}
    static Dark := {Back: "2B2B2B", Title: "FFFFFF", Text: "C8C8C8", Accent: "4CC2FF", Edge: "454545"}
    static Colors := InfoTip.Light
    static _tips := Map(), _gui := "", _shown := 0, _over := 0, _showTimer := ""

    static Add(ctrl, title, text) {
        static listening := false
        if !listening
            listening := true, OnMessage(0x200, (p*) => InfoTip._OnMove(p*)), OnMessage(0x2A3, (p*) => InfoTip._OnLeave(p*))   ; WM_MOUSEMOVE, WM_MOUSELEAVE
        tip := {Title: title, Text: text, Box: ctrl.Hwnd}, InfoTip._tips[ctrl.Hwnd] := tip
        if (ctrl.Type = "ComboBox" && (inner := DllCall("GetWindow", "Ptr", ctrl.Hwnd, "UInt", 5, "Ptr")))
            InfoTip._tips[inner] := tip
        if (ctrl.Type = "Edit" || ctrl.Type = "ComboBox")
            ctrl.OnEvent("Focus", (*) => InfoTip.Show(tip)), ctrl.OnEvent("LoseFocus", (*) => InfoTip.Hide())
    }

    static _OnMove(wParam, lParam, msg, hwnd) {
        if (hwnd = InfoTip._over || !InfoTip._tips.Has(hwnd))
            return
        InfoTip._over := hwnd, tip := InfoTip._tips[hwnd]
        track := Buffer(24, 0), NumPut("UInt", 24, "UInt", 2, "Ptr", hwnd, track), DllCall("TrackMouseEvent", "Ptr", track)   ; TME_LEAVE
        SetTimer(InfoTip._showTimer := () => (InfoTip._over = hwnd) ? InfoTip.Show(tip) : 0, -InfoTip.WaitMs)
    }
    static _OnLeave(wParam, lParam, msg, hwnd) {
        if (hwnd != InfoTip._over)
            return
        InfoTip._over := 0
        if (InfoTip._shown && InfoTip._shown != ControlGetFocus("A"))
            InfoTip.Hide()
    }

    static Show(tip) {
        if (InfoTip._shown = tip.Box || !DllCall("IsWindowVisible", "Ptr", tip.Box))
            return
        InfoTip.Hide(), c := InfoTip.Colors, width := InfoTip.MaxWidth
        g := InfoTip._gui := Gui("-Caption +ToolWindow +AlwaysOnTop +E0x08000020", "ALTRun Info"), g.BackColor := c.Back   ; NOACTIVATE, TRANSPARENT
        g.MarginX := 14, g.MarginY := 11
        g.SetFont("s9 bold c" c.Title, ThemeManager.FontName()), g.AddText("x14 y11 w" width, tip.Title), g.SetFont("s9 norm c" c.Text)
        for line in StrSplit(tip.Text, "`n") {
            if (tab := InStr(line, "`t"))
                g.AddText("x14 y+4 w112", SubStr(line, 1, tab - 1)), g.AddText("x130 yp w" (width - 116), SubStr(line, tab + 1))
            else
                g.AddText("x14 y+5 w" width, line)
        }
        g.Show("Hide AutoSize"), g.GetPos(, , &w, &h)
        for line in [[0, 0, w, 1, c.Edge], [w - 1, 0, 1, h, c.Edge], [0, h - 1, w, 1, c.Edge], [0, 0, 4, h, c.Accent]]
            g.AddText("x" line[1] " y" line[2] " w" line[3] " h" line[4] " Background" line[5])
        WinGetPos(&x, &y, , &boxH, tip.Box), gap := Win.Scale(6)
        monitor := DllCall("MonitorFromWindow", "Ptr", tip.Box, "UInt", 2, "Ptr"), info := Buffer(40, 0), NumPut("UInt", 40, info), DllCall("GetMonitorInfoW", "Ptr", monitor, "Ptr", info)
        w := Win.Scale(w), h := Win.Scale(h), top := y + boxH + gap
        if (top + h > NumGet(info, 32, "Int"))                              ; no room below: above
            top := y - h - gap
        Win.SetCorner(g.Hwnd), Win.SetBorderColor(g.Hwnd, c.Edge)
        WinGetPos(&rootX, , &rootW, , DllCall("GetAncestor", "Ptr", tip.Box, "UInt", 2, "Ptr"))   ; within the window it belongs to
        g.Show("NA x" Min(x, rootX + rootW - w - Win.Scale(14), NumGet(info, 28, "Int") - w) " y" top), InfoTip._shown := tip.Box
    }

    static Hide() {
        if IsObject(InfoTip._gui)
            InfoTip._gui.Destroy()
        InfoTip._gui := "", InfoTip._shown := 0
    }
}
