;===============================================================================
; Pin.ahk - a picture kept in front of the other windows (AutoHotkey v2)
;-------------------------------------------------------------------------------
; One process each. Drag: move; wheel: size; Ctrl+wheel: opacity; double-click or Esc: close; Shift+double-click: small and back;
; 1 / 2 turn it, 3 / 4 mirror it; Ctrl+C copies, Ctrl+S saves; right click: menu. "Let clicks through": the mouse goes to what is under
; it, until "unlock" (Pin.TellAll from another run) or closing.
;===============================================================================
class Pin {
    static Title := "ALTRun Pinned Picture", Message := DllCall("RegisterWindowMessageW", "Str", "ALTRun.Pin", "UInt")
    static Gui := "", Shot := "", Zoom := 1.0, Alpha := 255, Small := 0, Through := false

    static Show(shot, x, y) {
        Pin.Shot := shot, g := Pin.Gui := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale +E0x80000", Pin.Title)
        for message, name in Map(0xF, "OnPaint", 0x14, "OnErase", 0x84, "OnHit", 0x20A, "OnWheel", 0xA3, "OnDouble", 0xA5, "OnMenu", 0x100, "OnKey", Pin.Message, "OnTold")
            OnMessage(message, ObjBindMethod(Pin, name))
        Pin.Alpha := Min(Max(Round(Settings.Get("PinOpacity") * 2.55), 50), 255), WinSetTransparent(Pin.Alpha, g)
        edge := Pin.Edge
        DllCall("SetWindowPos", "Ptr", g.Hwnd, "Ptr", -1, "Int", x - edge, "Int", y - edge, "Int", shot.W + 2 * edge, "Int", shot.H + 2 * edge, "UInt", 0x50)   ; where it was taken
        if Settings.Get("PinThrough")
            Pin.LetThrough(true)
    }
    static Edge => Settings.Get("PinBorder") ? 1 : 0

    ;--- the clipboard ------------------------------------------------------
    static FromClipboard() {
        shot := Picture.FromClipboard()
        if !IsObject(shot) {
            content := Trim(Clip.Read(), " `t`r`n")
            if (StrLen(content) < 260 && TextTools.Match(content, "i)\.(png|jpe?g|bmp|gif|tiff?|ico)$") && FileExist(content))
                shot := Picture.FromFile(content)
            if (!IsObject(shot) && content != "")
                shot := Pin.TextCard(content)
        }
        if !IsObject(shot)
            return (Notice.Show(Words.Get("NothingToPin")), SetTimer(() => ExitApp(), -1800))
        MouseGetPos(&x, &y), work := Screenshot.MonitorAt(x, y, true)
        Pin.Show(shot, Max(Min(x, work.X + work.W - shot.W), work.X), Max(Min(y, work.Y + work.H - shot.H), work.Y))
    }

    ; A text as a picture; a color (#RRGGBB) with a square of it
    static TextCard(content) {
        MouseGetPos(&x, &y), s := Screenshot.MonitorAt(x, y).Scale, size := 14 * s, pad := Round(12 * s), swatch := 0
        if TextTools.Match(content, "i)^#?([0-9a-f]{6})$", &m)
            swatch := Round(40 * s)
        lines := ""
        Loop Parse, StrReplace(StrReplace(content, "`r"), "`t", "    "), "`n" {   ; long lines are broken, very long texts cut
            line := A_LoopField
            while (StrLen(line) > 90)
                lines .= SubStr(line, 1, 90) "`n", line := SubStr(line, 91)
            lines .= line "`n"
            if (A_Index = 60) {
                lines .= "..."
                break
            }
        }
        lines := RTrim(lines, "`n"), area := Gdip.Measure(lines, Words.Font, size)
        card := Picture(Ceil(area.W) + 2 * pad + (swatch ? swatch + pad : 0), Max(Ceil(area.H), swatch) + 2 * pad)
        card.Graphics((g) => (Gdip.FillRect(g, Gdip.Brush(0xFFFFFF), -1, -1, card.W + 2, card.H + 2)
            , swatch ? Gdip.FillRect(g, Gdip.Brush(Integer("0x" m[1])), pad, pad, swatch, swatch) : 0
            , Gdip.Text(g, lines, Words.Font, size, Gdip.Brush(0x202020), pad + (swatch ? swatch + pad : 0), swatch ? (card.H - area.H) / 2 : pad)))
        return card
    }

    ;--- to every pin -------------------------------------------------------
    static TellAll(what) {
        SetTitleMatchMode(3), DetectHiddenWindows(true)                     ; also those hidden with "Hide Window"
        for hwnd in WinGetList(Pin.Title)
            PostMessage(Pin.Message, (what = "Close") ? 1 : 2, 0, , hwnd)
    }
    static OnTold(wParam, lParam, msg, hwnd) {
        if !Pin.Is(hwnd)
            return
        SetTimer((wParam = 1) ? () => ExitApp() : () => Pin.LetThrough(wParam = 3, false), -1)   ; 1 close, 2 to be clicked, 3 clicks go through (ScreenshotProvider.SetPins)
        return 0
    }

    static LetThrough(on, hint := true) {
        Pin.Through := on, WinSetExStyle((on ? "+" : "-") "0x20", Pin.Gui)
        if (on && hint)
            Notice.Show(Words.Get("ThroughHint"), 3500)
    }

    ;--- messages -----------------------------------------------------------
    static Is(hwnd) => IsObject(Pin.Gui) && hwnd = Pin.Gui.Hwnd
    static OnErase(wParam, lParam, msg, hwnd) => Pin.Is(hwnd) ? 1 : ""
    static OnHit(wParam, lParam, msg, hwnd) => Pin.Is(hwnd) ? 2 : ""        ; HTCAPTION: Windows moves it
    static OnDouble(wParam, lParam, msg, hwnd) {
        if !Pin.Is(hwnd)
            return
        if !GetKeyState("Shift")
            ExitApp()
        if Pin.Small                                                        ; back to its size
            Pin.ZoomTo(Pin.Small), Pin.Small := 0
        else
            Pin.Small := Pin.Zoom, Pin.ZoomTo(Min(Pin.Zoom, 96 / Max(Pin.Shot.W, Pin.Shot.H)))
        return 0
    }
    static OnKey(wParam, lParam, msg, hwnd) {
        if !Pin.Is(hwnd)
            return
        switch wParam {
            case 27: ExitApp()
            case 0x31, 0x61: Pin.Turn(3)
            case 0x32, 0x62: Pin.Turn(1)
            case 0x33, 0x63: Pin.Turn(0, true)
            case 0x34, 0x64: Pin.Turn(2, true)                              ; upside down: turned half, mirrored
            case 0xBB, 0x6B: Pin.ZoomTo(Pin.Zoom * 1.1)
            case 0xBD, 0x6D: Pin.ZoomTo(Pin.Zoom / 1.1)
            case 0x43: GetKeyState("Ctrl") ? SetTimer(() => Pin.Copy(), -1) : 0
            case 0x53: GetKeyState("Ctrl") ? SetTimer(() => Screenshot.Save(Pin.Shot, Pin.Gui), -1) : 0
            default: return
        }
        return 0
    }

    static OnPaint(wParam, lParam, msg, hwnd) {
        if !Pin.Is(hwnd)
            return
        shot := Pin.Shot, edge := Pin.Edge, ps := Buffer(72, 0), dc := DllCall("BeginPaint", "Ptr", hwnd, "Ptr", ps, "Ptr"), WinGetPos(, , &w, &h, hwnd)
        DllCall("SetStretchBltMode", "Ptr", dc, "Int", (Pin.Zoom < 1) ? 4 : 3), DllCall("SetBrushOrgEx", "Ptr", dc, "Int", 0, "Int", 0, "Ptr", 0)   ; HALFTONE when smaller
        DllCall("StretchBlt", "Ptr", dc, "Int", edge, "Int", edge, "Int", w - 2 * edge, "Int", h - 2 * edge, "Ptr", shot.Dc, "Int", 0, "Int", 0, "Int", shot.W, "Int", shot.H, "UInt", 0xCC0020)
        if edge
            Screenshot.Frame(dc, {X: 1, Y: 1, W: w - 2, H: h - 2}, Screenshot.Bgr(Settings.Get("OutlineColor")), 1)
        DllCall("EndPaint", "Ptr", hwnd, "Ptr", ps)
        return 0
    }

    static OnWheel(wParam, lParam, msg, hwnd) {
        if !Pin.Is(hwnd)
            return
        turns := Screenshot.Turns(wParam)
        if (wParam & 8)                                                     ; MK_CONTROL
            Pin.Alpha := Min(Max(Pin.Alpha + turns * 20, 55), 255), WinSetTransparent(Pin.Alpha, hwnd)
        else
            Pin.ZoomTo(Pin.Zoom * 1.1 ** turns)
        return 0
    }

    ; The point under the mouse stays where it is
    static ZoomTo(zoom) {
        shot := Pin.Shot, edge := 2 * Pin.Edge, zoom := Min(Max(zoom, 24 / Max(shot.W, shot.H)), 8), zoom := (Abs(zoom - 1) < 0.04) ? 1.0 : zoom
        WinGetPos(&x, &y, &w, &h, Pin.Gui.Hwnd), MouseGetPos(&mx, &my), newW := Max(Round(shot.W * zoom), 1) + edge, newH := Max(Round(shot.H * zoom), 1) + edge
        if (mx < x || my < y || mx > x + w || my > y + h)
            mx := x, my := y
        Pin.Zoom := zoom
        DllCall("SetWindowPos", "Ptr", Pin.Gui.Hwnd, "Ptr", 0, "Int", Round(mx - (mx - x) * newW / w), "Int", Round(my - (my - y) * newH / h), "Int", newW, "Int", newH, "UInt", 0x14)
        DllCall("InvalidateRect", "Ptr", Pin.Gui.Hwnd, "Ptr", 0, "Int", 0)
    }
    static Turn(quarters, flip := false) => (Pin.Shot := Pin.Shot.Turned(quarters, flip), Pin.ZoomTo(Pin.Zoom))

    static OnMenu(wParam, lParam, msg, hwnd) {
        if !Pin.Is(hwnd)
            return
        m := Menu(), sub := Menu()
        for level in [100, 80, 60, 40]
            sub.Add(level "%", ((level, *) => (Pin.Alpha := Round(level * 2.55), WinSetTransparent(Pin.Alpha, Pin.Gui))).Bind(level))
        m.Add(Words.Get("Menu.Copy") "`tCtrl+C", (*) => Pin.Copy()), m.Add(Words.Get("Menu.Save") "`tCtrl+S", (*) => Screenshot.Save(Pin.Shot, Pin.Gui))
        m.Add(Words.Get("Menu.Read"), (*) => Pin.Read()), m.Add()
        m.Add(Words.Get("Menu.Original"), (*) => Pin.ZoomTo(1)), m.Add(Words.Get("Menu.Opacity"), sub)
        m.Add(Words.Get("Menu.Left") "`t1", (*) => Pin.Turn(3)), m.Add(Words.Get("Menu.Right") "`t2", (*) => Pin.Turn(1))
        m.Add(Words.Get("Menu.Mirror") "`t3", (*) => Pin.Turn(0, true)), m.Add(Words.Get("Menu.Flip") "`t4", (*) => Pin.Turn(2, true))
        m.Add(Words.Get("Menu.Through"), (*) => Pin.LetThrough(true)), m.Add()
        m.Add(Words.Get("Menu.Close") "`tEsc", (*) => ExitApp()), m.Add(Words.Get("Menu.CloseAll"), (*) => Pin.TellAll("Close"))
        SetTimer(() => m.Show(), -1)
        return 0
    }

    static Copy() {
        if Screenshot.Copy(Pin.Shot, "")
            Notice.Show(Words.Get("Copied", Pin.Shot.W " × " Pin.Shot.H), 1500)
    }
    static Read() {                                                         ; the pin stays: a process of its own reads it
        WinGetPos(&x, &y, &w, &h, Pin.Gui.Hwnd), Pin.Shot.ToClipboard(), Run(Screenshot.Self " readclip")
    }
}
