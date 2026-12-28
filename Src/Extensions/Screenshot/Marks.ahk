;===============================================================================
; Marks.ahk - what is drawn on a screenshot (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A mark: {Type, X1, Y1, X2, Y2, Color, Width} and for a pen / marker Points, a text Text, a number N. In the coordinates of the
; picture of the whole screen, so the outline can still be moved under them.
;   Rect Round Ellipse Line Arrow   from X1, Y1 to X2, Y2        Pen Marker   Points [[x, y]...]        Fill: the first three are filled
;   Text                      its top left corner          Number       its middle
;   Mosaic Blur               the rectangle made unreadable
; The marks are kept as a list and drawn over the untouched picture into Marks.Layer, so any of them can be changed later.
;===============================================================================
class Marks {
    static List := [], Past := [], Future := [], Layer := "", Source := "", Current := "", Selected := 0
    static Tool := "", Fill := false, Color := 0xE81123, Width := 3, Block := 4, Scale := 1.0, Font := "Microsoft YaHei UI"
    static Tools := ["Rect", "Round", "Ellipse", "Line", "Arrow", "Pen", "Marker", "Text", "Number", "Mosaic", "Blur"]
    static CanFill(type) => type = "Rect" || type = "Round" || type = "Ellipse"
    static Colors := [0xE81123, 0xFF8C00, 0xFFD400, 0x16A34A, 0x0078D7, 0x8E44AD, 0x000000, 0xFFFFFF]
    static Widths := [2, 4, 8], MaxWidth := 40
    static Blocks := [2, 4, 8]                                              ; of Mosaic and Blur, apart from the width: a thin line doesn't make them fine. The first is larger than a character (Hide)
    static Hides(type) => type = "Mosaic" || type = "Blur"
    static NextBlock(size, larger) => larger ? (size = 2 ? 4 : 8) : (size = 8 ? 4 : 2)
    static WidthOf(type) => Marks.Hides(type) ? Marks.Block : Marks.Width

    ; The second row of the bar is about the text being typed or the mark selected (Active), else about the tool: its type, and its color, width...
    static Active => IsObject(Screenshot.Editor) ? Screenshot.Editor.Mark : Marks.Selected ? Marks.List[Marks.Selected] : ""
    static Type => IsObject(Marks.Active) ? Marks.Active.Type : Marks.Tool
    static Style(name) => IsObject(Marks.Active) ? Marks.Active.%(name = "Block") ? "Width" : name% : Marks.%name%

    ; The picture with the marks: the untouched one while there are none
    static Picture => Marks.List.Length ? Marks.Layer : Marks.Source

    static TextSize(width) => Round((10 + width * 3) * Marks.Scale)
    static Stroke(mark) => mark.Width * Marks.Scale

    ;--- the list -----------------------------------------------------------
    static Remember() {                                                     ; before every change, for Undo
        Marks.Past.Push(Marks._Copy()), Marks.Future := []
        if (Marks.Past.Length > 100)
            Marks.Past.RemoveAt(1)
    }
    static _Copy() {
        list := []
        for mark in Marks.List
            list.Push(mark.Clone())
        return list
    }
    static Undo() => Marks._Swap(Marks.Past, Marks.Future)
    static Redo() => Marks._Swap(Marks.Future, Marks.Past)
    static _Swap(from, to) {
        if !from.Length
            return false
        to.Push(Marks._Copy()), Marks.List := from.Pop(), Marks.Selected := 0, Marks.Rebuild()
        return true
    }

    static Add(mark) {
        Marks.Remember(), Marks.List.Push(mark)
        if (Marks.List.Length = 1)
            return Marks.Rebuild()
        Marks.Draw(Marks.Layer, mark)
    }
    static Remove(index) {
        Marks.Remember(), Marks.List.RemoveAt(index), Marks.Selected := 0, Marks.Rebuild()
    }

    ; One thing of the mark selected (Color, Width, Fill); turns of the wheel one after the other are undone together
    static Change(name, value, wheel := false) {
        static turned := "", at := 0
        if (Marks.List[Marks.Selected].%name% = value)
            return
        if !(wheel && IsObject(turned) && Marks.Past.Length && Marks.Past[-1] = turned && at = Marks.Selected)
            Marks.Remember()
        turned := wheel ? Marks.Past[-1] : "", at := Marks.Selected
        Marks.List[Marks.Selected].%name% := value, Marks.Rebuild()
    }

    static Rebuild() {
        if !IsObject(Marks.Layer)
            Marks.Layer := Picture(Marks.Source.W, Marks.Source.H)
        Marks.Layer.Copy(Marks.Source.Dc)
        for mark in Marks.List
            Marks.Draw(Marks.Layer, mark)
    }

    static NextNumber() {
        n := 0
        for mark in Marks.List
            if (mark.Type = "Number")
                n := Max(n, mark.N)
        return n + 1
    }

    ;--- one mark -----------------------------------------------------------
    static New(x, y) {
        mark := {Type: Marks.Tool, X1: x, Y1: y, X2: x, Y2: y, Color: Marks.Color, Width: Marks.WidthOf(Marks.Tool), Fill: Marks.Fill && Marks.CanFill(Marks.Tool)}
        if (mark.Type = "Pen" || mark.Type = "Marker")
            mark.Points := [[x, y]]
        if (mark.Type = "Number")
            mark.N := Marks.NextNumber()
        return mark
    }

    ; The mouse moved while drawing; straight: Shift (a square, a circle, a line at 45 degrees)
    static Stretch(mark, x, y, straight) {
        if mark.HasOwnProp("Points") {
            if straight
                mark.Points := [mark.Points[1], [x, mark.Points[1][2]]]
            else
                mark.Points.Push([x, y])
            return
        }
        if (straight && (mark.Type = "Line" || mark.Type = "Arrow")) {
            dx := x - mark.X1, dy := y - mark.Y1
            if (Abs(dx) > 2.4 * Abs(dy))
                y := mark.Y1
            else if (Abs(dy) > 2.4 * Abs(dx))
                x := mark.X1
            else
                y := mark.Y1 + (dy < 0 ? -1 : 1) * Abs(dx)
        } else if straight {
            side := Max(Abs(x - mark.X1), Abs(y - mark.Y1))
            x := mark.X1 + (x < mark.X1 ? -side : side), y := mark.Y1 + (y < mark.Y1 ? -side : side)
        }
        mark.X2 := x, mark.Y2 := y
    }

    static Move(mark, dx, dy) {
        mark.X1 += dx, mark.Y1 += dy, mark.X2 += dx, mark.Y2 += dy
        if mark.HasOwnProp("Points") {
            moved := []
            for point in mark.Points
                moved.Push([point[1] + dx, point[2] + dy])
            mark.Points := moved
        }
    }

    ; Big enough to keep? (a click with a shape's tool draws nothing)
    static IsThere(mark) {
        switch mark.Type {
            case "Text":   return Trim(mark.Text, " `t`r`n") != ""
            case "Number": return true
            case "Pen", "Marker": return mark.Points.Length > 1
        }
        return Abs(mark.X2 - mark.X1) + Abs(mark.Y2 - mark.Y1) >= 4
    }

    static Box(mark) => {X: Min(mark.X1, mark.X2), Y: Min(mark.Y1, mark.Y2), W: Abs(mark.X2 - mark.X1), H: Abs(mark.Y2 - mark.Y1)}

    ; Everything it covers
    static Bounds(mark) {
        box := Marks.Box(mark), edge := Ceil(Marks.Stroke(mark) / 2) + 2
        switch mark.Type {
            case "Pen", "Marker":
                left := top := 1 << 30, right := bottom := -left, edge *= (mark.Type = "Marker") ? 4 : 1
                for point in mark.Points
                    left := Min(left, point[1]), top := Min(top, point[2]), right := Max(right, point[1]), bottom := Max(bottom, point[2])
                box := {X: left, Y: top, W: right - left, H: bottom - top}
            case "Arrow": edge += Ceil(Marks._HeadLength(mark))
            case "Number":
                r := Ceil(Marks._Radius(mark)), box := {X: mark.X1 - r, Y: mark.Y1 - r, W: 2 * r, H: 2 * r}
            case "Text":
                size := Marks._TextArea(mark), box := {X: mark.X1, Y: mark.Y1, W: Ceil(size.W), H: Ceil(size.H)}
        }
        return {X: box.X - edge, Y: box.Y - edge, W: box.W + 2 * edge, H: box.H + 2 * edge}
    }

    ; The topmost mark at a point (0 = none); an empty shape counts only near its line
    static At(x, y) {
        Loop Marks.List.Length {
            index := Marks.List.Length + 1 - A_Index, mark := Marks.List[index], b := Marks.Bounds(mark)
            if (x < b.X || y < b.Y || x >= b.X + b.W || y >= b.Y + b.H)
                continue
            near := Marks.Stroke(mark) / 2 + 5 * Marks.Scale
            switch mark.Type {
                case "Rect", "Round", "Ellipse":
                    box := Marks.Box(mark)
                    if (!mark.Fill && x > box.X + near && x < box.X + box.W - near && y > box.Y + near && y < box.Y + box.H - near)
                        continue
                case "Line", "Arrow":
                    if (Marks._Distance(x, y, mark.X1, mark.Y1, mark.X2, mark.Y2) > near)
                        continue
                case "Pen", "Marker":
                    hit := false
                    for point in mark.Points
                        if (A_Index > 1 && Marks._Distance(x, y, before[1], before[2], point[1], point[2]) <= near * ((mark.Type = "Marker") ? 3 : 1)) {
                            hit := true
                            break
                        } else
                            before := point
                    if !hit
                        continue
            }
            return index
        }
        return 0
    }
    static _Distance(x, y, x1, y1, x2, y2) {
        length := (x2 - x1) ** 2 + (y2 - y1) ** 2
        t := length ? Min(Max(((x - x1) * (x2 - x1) + (y - y1) * (y2 - y1)) / length, 0), 1) : 0
        return Sqrt((x - x1 - t * (x2 - x1)) ** 2 + (y - y1 - t * (y2 - y1)) ** 2)
    }

    static _HeadLength(mark) => Min(Marks.Stroke(mark) * 3 + 8 * Marks.Scale, Sqrt((mark.X2 - mark.X1) ** 2 + (mark.Y2 - mark.Y1) ** 2))
    static _Radius(mark) => (9 + mark.Width * 1.5) * Marks.Scale
    static _TextArea(mark) => Gdip.Measure(mark.Text, Marks.Font, Marks.TextSize(mark.Width))

    ;--- drawing ------------------------------------------------------------
    static Draw(target, mark) {
        if Marks.Hides(mark.Type)
            return Marks.Hide(target.Dc, target.Dc, mark)
        target.Graphics((g) => Marks.Paint(g, mark))
    }

    static Paint(g, mark) {
        stroke := Marks.Stroke(mark), box := Marks.Box(mark)
        switch mark.Type {
            case "Rect", "Round", "Ellipse":
                pen := Gdip.Pen(mark.Color, stroke), brush := mark.Fill ? Gdip.Brush(mark.Color) : 0
                if (mark.Type = "Round")
                    return Gdip.Round(g, pen, brush, box.X, box.Y, box.W, box.H, (8 + mark.Width * 2) * Marks.Scale)
                if brush
                    (mark.Type = "Rect") ? Gdip.FillRect(g, brush, box.X, box.Y, box.W, box.H) : Gdip.FillEllipse(g, brush, box.X, box.Y, box.W, box.H)
                (mark.Type = "Rect") ? Gdip.Rect(g, pen, box.X, box.Y, box.W, box.H) : Gdip.Ellipse(g, pen, box.X, box.Y, box.W, box.H)
            case "Line":    Gdip.Line(g, Gdip.Pen(mark.Color, stroke), mark.X1, mark.Y1, mark.X2, mark.Y2)
            case "Pen":
                if (mark.Points.Length > 1)
                    Gdip.Lines(g, Gdip.Pen(mark.Color, stroke), mark.Points)
            case "Marker":
                if (mark.Points.Length > 1)
                    Gdip.Lines(g, Gdip.Pen(mark.Color, stroke * 4 + 6 * Marks.Scale, 100), mark.Points)
            case "Arrow":
                head := Marks._HeadLength(mark), length := Sqrt((mark.X2 - mark.X1) ** 2 + (mark.Y2 - mark.Y1) ** 2)
                if (length < 1)
                    return
                ux := (mark.X2 - mark.X1) / length, uy := (mark.Y2 - mark.Y1) / length, wide := head * 0.42
                bx := mark.X2 - ux * head, by := mark.Y2 - uy * head        ; the middle of the head's back
                if (length > head)
                    Gdip.Line(g, Gdip.Pen(mark.Color, stroke), mark.X1, mark.Y1, bx + ux * stroke / 2, by + uy * stroke / 2)
                Gdip.FillPolygon(g, Gdip.Brush(mark.Color), [[mark.X2, mark.Y2], [bx - uy * wide, by + ux * wide], [bx + uy * wide, by - ux * wide]])
            case "Text":
                Gdip.Text(g, mark.Text, Marks.Font, Marks.TextSize(mark.Width), Gdip.Brush(mark.Color), mark.X1, mark.Y1)
            case "Number":
                r := Marks._Radius(mark), Gdip.FillEllipse(g, Gdip.Brush(mark.Color), mark.X1 - r, mark.Y1 - r, 2 * r, 2 * r)
                light := ((mark.Color >> 16 & 255) * 299 + (mark.Color >> 8 & 255) * 587 + (mark.Color & 255) * 114) / 1000 > 160
                Gdip.Text(g, mark.N, "Segoe UI", r * (mark.N > 99 ? 0.9 : 1.2), Gdip.Brush(light ? 0 : 0xFFFFFF), mark.X1, mark.Y1, 1, true)
        }
    }

    ; Mosaic: squares of one color; Blur: made very small and large again, softly. From one DC to another at the same place
    static Hide(to, from, mark) {
        box := Marks.Box(mark), cell := Round((8 + mark.Width * 4) * Marks.Scale)   ; larger than a character: with smaller ones numbers can be worked out again
        if (box.W < 1 || box.H < 1)
            return
        smallW := Max(box.W // cell, 1), smallH := Max(box.H // cell, 1), small := Picture(smallW, smallH)
        DllCall("SetStretchBltMode", "Ptr", small.Dc, "Int", 4), DllCall("SetBrushOrgEx", "Ptr", small.Dc, "Int", 0, "Int", 0, "Ptr", 0)   ; HALFTONE: averages
        DllCall("StretchBlt", "Ptr", small.Dc, "Int", 0, "Int", 0, "Int", smallW, "Int", smallH, "Ptr", from, "Int", box.X, "Int", box.Y, "Int", box.W, "Int", box.H, "UInt", 0xCC0020)
        if (mark.Type = "Mosaic") {
            DllCall("SetStretchBltMode", "Ptr", to, "Int", 3)
            DllCall("StretchBlt", "Ptr", to, "Int", box.X, "Int", box.Y, "Int", box.W, "Int", box.H, "Ptr", small.Dc, "Int", 0, "Int", 0, "Int", smallW, "Int", smallH, "UInt", 0xCC0020)
            return
        }
        soft := Picture(box.W, box.H)
        small._Image((image) => soft.Graphics((g) => (DllCall("gdiplus\GdipSetInterpolationMode", "Ptr", g, "Int", 7), DllCall("gdiplus\GdipSetPixelOffsetMode", "Ptr", g, "Int", 4)
            , Gdip.Start(), DllCall("gdiplus\GdipCreateImageAttributes", "Ptr*", &attributes := 0), DllCall("gdiplus\GdipSetImageAttributesWrapMode", "Ptr", attributes, "Int", 3, "UInt", 0, "Int", 0)
            , DllCall("gdiplus\GdipDrawImageRectRectI", "Ptr", g, "Ptr", image, "Int", 0, "Int", 0, "Int", box.W, "Int", box.H, "Int", 0, "Int", 0, "Int", smallW, "Int", smallH, "Int", 2, "Ptr", attributes, "Ptr", 0, "Ptr", 0)
            , DllCall("gdiplus\GdipDisposeImageAttributes", "Ptr", attributes))))
        DllCall("BitBlt", "Ptr", to, "Int", box.X, "Int", box.Y, "Int", box.W, "Int", box.H, "Ptr", soft.Dc, "Int", 0, "Int", 0, "UInt", 0xCC0020)
    }
}
