;===============================================================================
; Notice.ahk - short notices while taking screenshots (AutoHotkey v2)
;-------------------------------------------------------------------------------
; They look like ALTRun's own (Src\UI\Hud.ahk; the theme's colors and font come with the settings) and are at the same place: low in the middle
; of the monitor the mouse is on, or in the middle of the area they are about. They take no focus, clicks go through. No fading: a notice has to
; be there at once, also when the program is busy right after (reading a text).
;===============================================================================
class Notice {
    static Title := "ALTRun Notice", Gui := "", MaxWidth := 520

    ; ms: how long, 0 = until Hide; area: in the middle of it
    static Show(text, ms := 0, area := "") {
        static hide := () => Notice.Hide()
        SetTimer(hide, 0), before := Notice.Gui
        if !IsObject(at := area)
            MouseGetPos(&x, &y), at := {X: x, Y: y, W: 0, H: 0}
        work := Screenshot.MonitorAt(at.X + at.W // 2, at.Y + at.H // 2, true), s := work.Scale
        g := Notice.Window(11, s), g.MarginX := Round(20 * s), g.MarginY := Round(11 * s), align := InStr(text, "`n") ? "" : "Center"
        label := g.AddText(align " 0x80", text), label.GetPos(, , &w)       ; SS_NOPREFIX: & as it is
        if (w > Notice.MaxWidth * s)                                        ; too wide: again, wrapped (a control can't be deleted)
            label.Visible := false, g.AddText("xm ym 0x80 " align " w" Round(Notice.MaxWidth * s), text)
        g.Show("Hide AutoSize"), g.GetPos(, , &w, &h), pos := Notice.Position(w, h, work, area)
        Notice.Put(g, pos.X, pos.Y), Notice.Gui := g
        if IsObject(before)                                                 ; only now: no moment without one
            before.Destroy()
        if ms
            SetTimer(hide, -ms)
    }
    static Hide() {
        if IsObject(Notice.Gui)
            Notice.Gui.Destroy(), Notice.Gui := ""
    }

    ; Pure function: as Hud.Position without the search window
    static Position(w, h, work, area := "") {
        x := IsObject(area) ? area.X + (area.W - w) // 2 : work.X + (work.W - w) // 2
        y := IsObject(area) ? area.Y + (area.H - h) // 2 : work.Y + Round(work.H * 2 / 3) - h // 2
        return {X: Max(work.X, Min(x, work.X + work.W - w)), Y: Max(work.Y, Min(y, work.Y + work.H - h))}
    }

    ; An empty one, for text of this size on a monitor with this scale
    static Window(size, scale) {
        g := Gui("-Caption +AlwaysOnTop +ToolWindow -DPIScale +E0x08000020", Notice.Title), g.BackColor := Settings.Get("NoticeBack")   ; WS_EX_NOACTIVATE | WS_EX_TRANSPARENT
        g.SetFont("s" Round(size * scale * 96 / A_ScreenDPI, 1) " c" Settings.Get("NoticeText"), Settings.Get("NoticeFont"))
        return g
    }
    static Put(g, x, y) {
        color := Integer("0x" Settings.Get("NoticeEdge")), hwnd := g.Hwnd
        for attribute, value in Map(33, 2, 34, Screenshot.Bgr(color))       ; Windows 11: rounded corners, the border's color
            try DllCall("dwmapi\DwmSetWindowAttribute", "Ptr", hwnd, "UInt", attribute, "UInt*", value, "UInt", 4)
        WinSetTransparent(240, hwnd)
        DllCall("SetWindowPos", "Ptr", hwnd, "Ptr", -1, "Int", x, "Int", y, "Int", 0, "Int", 0, "UInt", 0x51)   ; SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW
        DllCall("RedrawWindow", "Ptr", hwnd, "Ptr", 0, "Ptr", 0, "UInt", 0x181)   ; with its text, now: INVALIDATE | ALLCHILDREN | UPDATENOW
    }
}
