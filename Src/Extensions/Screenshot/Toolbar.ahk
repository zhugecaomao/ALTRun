;===============================================================================
; Toolbar.ahk - the bar beside the outline or the picture just taken (AutoHotkey v2)
;-------------------------------------------------------------------------------
; One window without the keyboard focus, drawn by itself. A button's id is given to onPress after the click message has ended:
; onPress may close the bar, and a window destroyed in a message or event of its own frees the function still running (broken memory).
;   bar := Toolbar(["Rect", "Arrow", "|", "Save"], owner, onPress, label := "", title)   "|" a line between; title: a bar at work has its own (Screenshot.EndOthers)
;   bar.Place(area, monitor)   below the area's right end, else above, else inside     bar.Hide()   bar.Close()   bar.Refresh()
; While a drawing tool is chosen or a mark selected (Marks.Type) a second row has the widths, colors and opacity (for a shape first whether
; those are for its border or its inside), whether it is dashed, an arrow's heads, the font and look of a text; for mosaic and blur three sizes, for a spotlight its shape and how dark the rest is.
;===============================================================================
class Toolbar {
    static Bars := Map(), Icons := ""
    static Glyphs := Map("Pen", 0xED63, "Marker", 0xE7E6, "Undo", 0xE7A7, "Redo", 0xE7A6, "Scroll", 0xEC8F, "Record", 0xE714, "Pin", 0xE718, "Save", 0xE74E
        , "Cancel", 0xE711, "Copy", 0xE8C8, "Done", 0xE8FB, "More", 0xE790, "Stop", 0xE71A, "Folder", 0xE838)

    __New(ids, owner, onPress, label := "", title := "ALTRun Screenshot Bar") {
        Toolbar._Listen()
        this.Ids := ids, this.OnPress := onPress, this.Label := label, this.Hover := "", this.Shown := false, this.Scale := 0
        this.Gui := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale +E0x08000000" (owner ? " +Owner" owner : ""), title)
        this.Hwnd := this.Gui.Hwnd, Toolbar.Bars[this.Hwnd] := this
    }

    Close() {
        if !this.Hwnd
            return
        Toolbar._Tip(), Toolbar.Bars.Delete(this.Hwnd), this.Hwnd := 0, this.Gui.Destroy()
    }
    Hide() {
        if this.Shown
            Toolbar._Tip(), this.Gui.Hide(), this.Shown := false
    }

    ; The buttons' places for this scale: this.Items [{Id, X, Y, W, H}], this.W, this.H
    _Layout(s) {
        size := Round(30 * s), pad := Round(4 * s), x := pad, items := []
        if (this.Label != "") {
            w := Gdip.Measure(this.Label, Words.Font, 12 * s).W
            items.Push({Id: "", X: x + pad, Y: pad, W: Ceil(w) + pad, H: size}), x += Ceil(w) + 3 * pad
        }
        for id in this.Ids {
            if (id = "|") {
                items.Push({Id: id, X: x + pad // 2, Y: pad, W: 1, H: size}), x += pad + 1
                continue
            }
            items.Push({Id: id, X: x, Y: pad, W: size, H: size}), x += size
        }
        this.W := x + pad, this.H := size + 2 * pad
        if (Marks.Type != "" && this.HasTools()) {
            x := pad, y := this.H, small := Round(24 * s)
            hides := Marks.Hides(Marks.Type), spot := Marks.Type = "Spot"
            if spot {
                for shape in Marks.Shapes
                    items.Push({Id: "Spot" shape, X: x, Y: y, W: small, H: small}), x += small
                items.Push({Id: "|", X: x + pad // 2, Y: y, W: 1, H: small}), x += pad + 1
            }
            for width in (hides ? Marks.Blocks : spot ? Marks.Darks : Marks.Widths)
                items.Push({Id: (hides ? "Block" : spot ? "Dark" : "Width") width, X: x, Y: y, W: small, H: small}), x += small
            if (!hides && !spot) {
                items.Push({Id: "|", X: x + pad // 2, Y: y, W: 1, H: small}), x += pad + 1
                if Marks.CanFill(Marks.Type)
                    for id in ["Border", "Fill", "|", "None" Marks.Target]
                        (id = "|") ? (items.Push({Id: id, X: x + pad // 2, Y: y, W: 1, H: small}), x += pad + 1) : (items.Push({Id: id, X: x, Y: y, W: small, H: small}), x += small)
                for color in Marks.Colors
                    items.Push({Id: "Color" color, X: x, Y: y, W: small, H: small}), x += small
                items.Push({Id: "More", X: x, Y: y, W: small, H: small}), x += small
                items.Push({Id: "|", X: x + pad // 2, Y: y, W: 1, H: small}), x += pad + 1, wide := Round(40 * s)
                items.Push({Id: "Opacity", X: x, Y: y, W: wide, H: small}), x += wide
                if Marks.CanDash(Marks.Type)
                    items.Push({Id: "Dash", X: x, Y: y, W: small, H: small}), x += small
                if (Marks.Type = "Arrow")
                    for head in Marks.Heads
                        items.Push({Id: "Head" head, X: x, Y: y, W: small, H: small}), x += small
                if (Marks.Type = "Text") {
                    items.Push({Id: "Font", X: x, Y: y, W: Round(32 * s), H: small}), x += Round(32 * s)
                    for look in Marks.Looks
                        items.Push({Id: "Look" look, X: x, Y: y, W: small, H: small}), x += small
                }
            }
            this.W := Max(this.W, x + pad), this.H := y + small + pad
        }
        this.Items := items, this.Scale := s
    }
    HasTools() {
        for id in this.Ids
            if (id = "Rect")
                return true
        return false
    }

    Place(area, work) {
        at := this.Where(area, work), this.Area := area, this.Work := work
        DllCall("SetWindowPos", "Ptr", this.Hwnd, "Ptr", -1, "Int", at.X, "Int", at.Y, "Int", at.W, "Int", at.H, "UInt", 0x50)   ; SWP_SHOWWINDOW | SWP_NOACTIVATE
        this.Shown := true, this.Redraw()
    }
    ; Where Place puts it -> {X, Y, W, H}
    Where(area, work) {
        s := work.Scale, gap := Round(10 * s), label := Round(28 * s), this._Layout(s)
        x := Min(Max(area.X + area.W - this.W, work.X), Max(work.X + work.W - this.W, work.X)), y := area.Y + area.H + gap
        if (y + this.H > work.Y + work.H)
            y := (area.Y - this.H - gap - label >= work.Y) ? area.Y - this.H - gap - label : work.Y + work.H - this.H - gap
        return {X: x, Y: y, W: this.W, H: this.H}
    }
    Refresh() {                                                             ; another tool: the second row comes or goes
        if this.Shown
            this.Place(this.Area, this.Work)
    }
    Redraw() => DllCall("InvalidateRect", "Ptr", this.Hwnd, "Ptr", 0, "Int", 0)

    ItemAt(x, y) {
        for item in this.Items
            if (item.Id != "" && item.Id != "|" && x >= item.X && x < item.X + item.W && y >= item.Y && y < item.Y + item.H)
                return item
        return ""
    }

    ;--- messages -----------------------------------------------------------
    static _Listen() {
        static done := false
        if done
            return
        done := true
        for message, name in Map(0xF, "_OnPaint", 0x14, "_OnErase", 0x200, "_OnMove", 0x202, "_OnUp", 0x2A3, "_OnLeave", 0x21, "_OnActivate")
            OnMessage(message, ObjBindMethod(Toolbar, name))
    }
    static _OnErase(wParam, lParam, msg, hwnd) => Toolbar.Bars.Has(hwnd) ? 1 : ""
    static _OnActivate(wParam, lParam, msg, hwnd) => Toolbar.Bars.Has(hwnd) ? 3 : ""   ; MA_NOACTIVATE
    static _OnMove(wParam, lParam, msg, hwnd) {
        if !Toolbar.Bars.Has(hwnd)
            return
        bar := Toolbar.Bars[hwnd], item := bar.ItemAt(lParam << 48 >> 48, lParam << 32 >> 48), id := IsObject(item) ? item.Id : ""
        if (id = bar.Hover)
            return 0
        bar.Hover := id, bar.Redraw()
        track := Buffer(24, 0), NumPut("UInt", 24, "UInt", 2, "Ptr", hwnd, track), DllCall("TrackMouseEvent", "Ptr", track)   ; TME_LEAVE
        Toolbar._Tip(bar, item)
        return 0
    }
    ; What a button does, as Windows shows it: a moment after the mouse came to it, at once while another one's is shown, and gone with a click. Below
    ; the bar or above it, never over its buttons
    static TipMs := 400, _tipShown := false, _tipTimer := ""
    static _Tip(bar := "", item := "") {
        if Toolbar._tipTimer
            SetTimer(Toolbar._tipTimer, 0), Toolbar._tipTimer := ""
        if !IsObject(item)
            return (ToolTip(), Toolbar._tipShown := false)
        SetTimer(Toolbar._tipTimer := () => Toolbar._ShowTip(bar, item), Toolbar._tipShown ? -1 : -Toolbar.TipMs)
    }
    static _ShowTip(bar, item) {
        if !(bar.Hwnd && bar.Shown && bar.Hover = item.Id)
            return
        WinGetPos(&x, &y, , &h, bar.Hwnd), gap := Round(4 * bar.Scale), Toolbar._tipShown := true
        hwnd := ToolTip(Words.Tip(item.Id), x + item.X, y + h + gap), WinGetPos(, , , &tipH, hwnd)
        if (y + h + gap + tipH > bar.Work.Y + bar.Work.H)
            ToolTip(Words.Tip(item.Id), x + item.X, y - gap - tipH)
    }
    static _OnLeave(wParam, lParam, msg, hwnd) {
        if Toolbar.Bars.Has(hwnd)
            Toolbar.Bars[hwnd].Hover := "", Toolbar.Bars[hwnd].Redraw(), Toolbar._Tip()
    }
    static _OnUp(wParam, lParam, msg, hwnd) {
        if !Toolbar.Bars.Has(hwnd)
            return
        bar := Toolbar.Bars[hwnd], Toolbar._Tip()
        if IsObject(item := bar.ItemAt(lParam << 48 >> 48, lParam << 32 >> 48))
            press := bar.OnPress, SetTimer(() => press(item.Id), -1)
        return 0
    }

    static _OnPaint(wParam, lParam, msg, hwnd) {
        if !Toolbar.Bars.Has(hwnd)
            return
        bar := Toolbar.Bars[hwnd], ps := Buffer(72, 0), dc := DllCall("BeginPaint", "Ptr", hwnd, "Ptr", ps, "Ptr")
        p := Picture(bar.W, bar.H), p.Graphics((g) => bar._Draw(g))
        DllCall("BitBlt", "Ptr", dc, "Int", 0, "Int", 0, "Int", bar.W, "Int", bar.H, "Ptr", p.Dc, "Int", 0, "Int", 0, "UInt", 0xCC0020)
        DllCall("EndPaint", "Ptr", hwnd, "Ptr", ps)
        return 0
    }

    _Draw(g) {
        s := this.Scale
        Gdip.FillRect(g, Gdip.Brush(0xFAFAFA), -1, -1, this.W + 2, this.H + 2), Gdip.Rect(g, Gdip.Pen(0xB8B8B8, 1), 0, 0, this.W - 1, this.H - 1)
        for item in this.Items {
            cx := item.X + item.W / 2, cy := item.Y + item.H / 2, id := item.Id
            if (id = "") {
                Gdip.Text(g, this.Label, Words.Font, 12 * s, Gdip.Brush(0x303030), cx, cy, 1)
                continue
            }
            if (id = "|") {
                Gdip.Line(g, Gdip.Pen(0xD0D0D0, 1), item.X, item.Y + 5 * s, item.X, item.Y + item.H - 5 * s)
                continue
            }
            on := id = Marks.Tool || id = Marks.Target || id = "Width" Marks.Style("Width") || id = "Block" Marks.Style("Block") || id = "Color" Marks.ColorNow || id = "None" Marks.Target && Marks.ColorNow = -1
                || id = "Dash" && Marks.Style("Dash") || id = "Head" Marks.Style("Head") || id = "Look" Marks.Style("Look") || id = "Spot" Marks.Style("Shape") || id = "Dark" Marks.Style("Dark") || id = "Opacity" && Marks.Style(Marks.OpacityName) < 100
            if (on || id = this.Hover)
                Gdip.FillRect(g, Gdip.Brush(on ? 0xCCE4F7 : 0xE8E8E8), item.X + 1, item.Y + 1, item.W - 2, item.H - 2)
            off := id = "Undo" && !Marks.Past.Length || id = "Redo" && !Marks.Future.Length
            this._Icon(g, id, cx, cy, s, off ? 0xB0B0B0 : (id = "Cancel") ? 0xC42B1C : (id = "Done") ? 0x107C10 : 0x303030)
        }
    }

    _Icon(g, id, x, y, s, color) {
        pen := Gdip.Pen(color, 1.6 * s), r := 7 * s
        if TextTools.Match(id, "^Width(\d+)$", &m) {
            d := Min(4 + m[1] * 1.3, 15) * s
            return Gdip.FillEllipse(g, Gdip.Brush(0x303030), x - d / 2, y - d / 2, d, d)
        }
        if TextTools.Match(id, "^Block(\d+)$", &m) {                       ; squares: 4, 3 or 2 on a side
            n := (m[1] = 2) ? 4 : (m[1] = 4) ? 3 : 2, side := 2 * r / n
            Loop n * n
                if !Mod(Mod(A_Index - 1, n) + (A_Index - 1) // n, 2)
                    Gdip.FillRect(g, Gdip.Brush(color), x - r + Mod(A_Index - 1, n) * side, y - r + (A_Index - 1) // n * side, side, side)
            return Gdip.Rect(g, Gdip.Pen(color, s), x - r, y - r, 2 * r, 2 * r)
        }
        if TextTools.Match(id, "^Dark(\d+)$", &m) {                        ; the rest as dark as that, a bright middle
            shade := 230 - Integer(m[1]) * 2
            return (Gdip.FillRect(g, Gdip.Brush(shade << 16 | shade << 8 | shade), x - r, y - r, 2 * r, 2 * r), Gdip.FillEllipse(g, Gdip.Brush(0xFFFFFF), x - r * 0.5, y - r * 0.5, r, r))
        }
        if TextTools.Match(id, "^Color(\d+)$", &m) {
            Gdip.FillRect(g, Gdip.Brush(Integer(m[1])), x - r, y - r, 2 * r, 2 * r)
            return Gdip.Rect(g, Gdip.Pen(0x909090, 1), x - r, y - r, 2 * r, 2 * r)
        }
        switch id {
            case "Rect":    return Gdip.Rect(g, pen, x - r, y - r * 0.8, 2 * r, r * 1.6)
            case "Round":   return Gdip.Round(g, pen, 0, x - r, y - r * 0.8, 2 * r, r * 1.6, 4 * s)
            case "Border", "Fill", "NoneBorder", "NoneFill":                ; a ring or what is in one, in the color it has now; none: a red line across
                shown := (id = "Fill") ? Marks.Style("FillColor") : (id = "Border" && Marks.Style("Border")) ? Marks.Style("Color") : -1
                Square(half, rgb, edge := 0x909090) => (Gdip.FillRect(g, Gdip.Brush(rgb), x - half, y - half, 2 * half, 2 * half), Gdip.Rect(g, Gdip.Pen(edge, 1), x - half, y - half, 2 * half, 2 * half))
                Square(r, (shown = -1 || id = "Fill") ? 0xFFFFFF : shown, (id = "Fill") ? color : 0x909090)
                if (id = "Border" || id = "Fill")
                    Square(r - 3 * s, (id = "Border") ? 0xFAFAFA : (shown = -1) ? 0xFFFFFF : shown)
                return (shown = -1) ? Gdip.Line(g, Gdip.Pen(0xE81123, 1.5 * s), x - r + s, y + r - s, x + r - s, y - r + s) : 0
            case "Ellipse": return Gdip.Ellipse(g, pen, x - r, y - r * 0.8, 2 * r, r * 1.6)
            case "Spot":    return (Gdip.Round(g, 0, Gdip.Brush(color), x - r * 1.05, y - r * 0.9, r * 2.1, r * 1.8, 2 * s), Gdip.FillEllipse(g, Gdip.Brush(0xFFFFFF), x - r * 0.65, y - r * 0.5, r * 1.3, r))
            case "SpotRound":   return Gdip.Round(g, pen, 0, x - r, y - r * 0.7, 2 * r, r * 1.4, 2.5 * s)
            case "SpotEllipse": return Gdip.Ellipse(g, pen, x - r, y - r * 0.7, 2 * r, r * 1.4)
            case "Cloud":   return Gdip.Cloud(g, Gdip.Pen(color, 1.5 * s), 0, x - r * 1.1, y - r * 0.9, r * 2.2, r * 1.8, 5 * s, 1.8 * s)
            case "Opacity": return Gdip.Text(g, Marks.Style(Marks.OpacityName) "%", "Segoe UI", 11 * s, Gdip.Brush(color), x, y, 1)
            case "Dash":    return Gdip.Line(g, Gdip.Pen(color, 1.8 * s, , [2.2, 1.6]), x - r, y, x + r, y)
            case "HeadSolid", "HeadHollow", "HeadOpen", "HeadBoth": return this._Arrow(g, SubStr(id, 5), x, y, r, s, color)
            case "Font":    return Gdip.Text(g, "Aa", Marks.FontOf({Font: Marks.Style("Font")}), 14 * s, Gdip.Brush(color), x, y, 1)
            case "LookPlain", "LookOutline", "LookBox", "LookFrame":
                if (id = "LookBox" || id = "LookFrame")
                    Gdip.Round(g, Gdip.Pen(color, 1.2 * s), (id = "LookBox") ? Gdip.Brush(color) : 0, x - r, y - r, 2 * r, 2 * r, 2.5 * s)
                bright := id = "LookBox" || id = "LookOutline"
                return Gdip.Text(g, "A", "Segoe UI", (id = "LookPlain") ? 15 * s : (id = "LookOutline") ? 16 * s : 11 * s, Gdip.Brush(bright ? 0xFFFFFF : color), x, y, 1, true, (id = "LookOutline") ? Gdip.Pen(color, 2.4 * s) : 0)
            case "Line":    return Gdip.Line(g, pen, x - r, y + r, x + r, y - r)
            case "Arrow":   return (Gdip.Line(g, pen, x - r, y + r, x + r, y - r), Gdip.Lines(g, pen, [[x - r * 0.1, y - r], [x + r, y - r], [x + r, y + r * 0.1]]))
            case "Text":    return Gdip.Text(g, "A", "Segoe UI", 18 * s, Gdip.Brush(color), x, y, 1)
            case "Ocr":     return Gdip.Text(g, "OCR", "Segoe UI", 11 * s, Gdip.Brush(color), x, y, 1, true)
            case "Number":  return (Gdip.Ellipse(g, pen, x - r, y - r, 2 * r, 2 * r), Gdip.Text(g, "1", "Segoe UI", 11 * s, Gdip.Brush(color), x, y, 1))
            case "Mosaic":
                Loop 9
                    if Mod(A_Index, 2)
                        Gdip.FillRect(g, Gdip.Brush(color), x - r + Mod(A_Index - 1, 3) * r * 0.67, y - r + ((A_Index - 1) // 3) * r * 0.67, r * 0.67, r * 0.67)
                return Gdip.Rect(g, Gdip.Pen(color, s), x - r, y - r, 2 * r, 2 * r)
            case "Blur":
                Loop 4
                    Gdip.FillEllipse(g, Gdip.Brush(color, 40 + A_Index * 20), x - r * (1.25 - A_Index * 0.22), y - r * (1.25 - A_Index * 0.22), 2 * r * (1.25 - A_Index * 0.22), 2 * r * (1.25 - A_Index * 0.22))
                return
        }
        font := Toolbar.IconFont()
        if (font != "" && Toolbar.Glyphs.Has(id))
            return Gdip.Text(g, Chr(Toolbar.Glyphs[id]), font, 15 * s, Gdip.Brush(color), x, y, 1)
        Gdip.Text(g, SubStr(id, 1, 3), "Segoe UI", 10 * s, Gdip.Brush(color), x, y, 1)
    }

    _Arrow(g, head, x, y, r, s, color) {
        pen := Gdip.Pen(color, 1.4 * s), back := x + r - 6 * s, side := 3.6 * s
        Gdip.Line(g, pen, x - r, y, (head = "Open") ? x + r : back, y)
        points := [[x + r, y], [back, y - side], [back, y + side]]
        if (head = "Hollow")
            return Gdip.Polygon(g, pen, points)
        if (head = "Open")
            return Gdip.Lines(g, pen, [points[2], points[1], points[3]])
        Gdip.FillPolygon(g, Gdip.Brush(color), points)
        if (head = "Both")
            Gdip.FillPolygon(g, Gdip.Brush(color), [[x - r, y], [x - r + 6 * s, y - side], [x - r + 6 * s, y + side]])
    }

    static IconFont() {                                                     ; Windows 11's icons, Windows 10's, "" without either
        if (Toolbar.Icons = "") {
            Gdip.Start(), Toolbar.Icons := " "
            for name in ["Segoe Fluent Icons", "Segoe MDL2 Assets"]
                if !DllCall("gdiplus\GdipCreateFontFamilyFromName", "WStr", name, "Ptr", 0, "Ptr*", &family := 0) {
                    DllCall("gdiplus\GdipDeleteFontFamily", "Ptr", family), Toolbar.Icons := name
                    break
                }
        }
        return Trim(Toolbar.Icons)
    }
}
