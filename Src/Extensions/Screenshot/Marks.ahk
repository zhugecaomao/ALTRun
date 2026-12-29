;===============================================================================
; Marks.ahk - what is drawn on a screenshot (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A mark: {Type, X1, Y1, X2, Y2, Color, Width} and for a pen / marker Points, a text Text, a number N. In the coordinates of the
; picture of the whole screen, so the outline can still be moved under them.
;   Rect Round Ellipse Cloud Line Arrow   from X1, Y1 to X2, Y2   Pen Marker   Points [[x, y]...]
;   Text                      its top left corner          Number       its middle
;   Mosaic Blur               the rectangle made unreadable
;   Spot                      a spotlight: what is in it stays as it is, the rest gets darker. Below every other mark, whatever its place in the list
; and what not every mark has (Marks.Of): Head of an arrow (Marks.Heads), Dash, Opacity in percent, Look of a text (Marks.Looks) and its Font ("": Words.Font).
; The first four have a border and an inside: Color and Opacity are those of the border (Border false: none), FillColor (-1: none) and FillOpacity those of the inside
; The marks are kept as a list and drawn over the untouched picture into Marks.Layer, so any of them can be changed later.
;===============================================================================
class Marks {
    static List := [], Past := [], Future := [], Layer := "", Source := "", Darker := "", Current := "", Selected := 0
    static Tool := "", Border := true, FillColor := -1, FillOpacity := 100, Target := "Border", Color := 0xE81123, Width := 3, Block := 4, Scale := 1.0
    static Head := "Solid", Dash := false, Opacity := 100, Look := "Plain", Font := "", Shape := "Round", Dark := 60
    static Tools := ["Rect", "Round", "Ellipse", "Cloud", "Line", "Arrow", "Pen", "Marker", "Text", "Number", "Mosaic", "Blur", "Spot"]
    static CanFill(type) => type = "Rect" || type = "Round" || type = "Ellipse" || type = "Cloud"
    static CanDash(type) => type = "Rect" || type = "Round" || type = "Ellipse" || type = "Line" || type = "Arrow"
    static Heads := ["Solid", "Hollow", "Open", "Both"]                     ; a full head, an outlined one, two lines, a full one at each end
    static Looks := ["Plain", "Outline", "Box", "Frame"]                    ; the letters alone, with a line around them, on a box of the color, in a frame of it
    static Shapes := ["Round", "Ellipse"], Darks := [40, 60, 80]            ; of a spotlight; how dark the rest is, in percent: one for the whole picture
    static Colors := [0xE81123, 0xFF8C00, 0xFFD400, 0x16A34A, 0x0078D7, 0x8E44AD, 0x000000, 0xFFFFFF]
    static Widths := [2, 4, 8], MaxWidth := 40
    static Blocks := [2, 4, 8]                                              ; of Mosaic and Blur, apart from the width: a thin line doesn't make them fine. The first is larger than a character (Hide)
    static Hides(type) => type = "Mosaic" || type = "Blur"
    static NextBlock(size, larger) => larger ? (size = 2 ? 4 : 8) : (size = 8 ? 4 : 2)
    static NextDark(percent, darker) => Min(Max((darker ? percent // 10 + 1 : Ceil(percent / 10) - 1) * 10, 10), 90)
    static NextOpacity(percent) => percent > 75 ? 75 : percent > 50 ? 50 : percent > 25 ? 25 : 100   ; a click; the wheel goes by tens
    static WidthOf(type) => Marks.Hides(type) ? Marks.Block : (type = "Spot") ? 1 : Marks.Width

    ; The second row of the bar is about the text being typed or the mark selected (Active), else about the tool: its type, and its color, width...
    ; With a tool chosen the mark just drawn is selected too, to move it or change its size; the row stays that of the tool, for what is drawn next
    static Active => IsObject(Screenshot.Editor) ? Screenshot.Editor.Mark : (Marks.Selected && Marks.Tool = "") ? Marks.List[Marks.Selected] : ""
    static Type => IsObject(Marks.Active) ? Marks.Active.Type : Marks.Tool
    ; What the colors and the opacity of the second row are for: with a shape its border or its inside, the one clicked last (Target). The opacity is
    ; that of the other one while there is nothing of it to see
    static Fills => Marks.CanFill(Marks.Type) && Marks.Target = "Fill"
    static ColorNow => Marks.Fills ? Marks.Style("FillColor") : (Marks.CanFill(Marks.Type) && !Marks.Style("Border")) ? -1 : Marks.Style("Color")   ; -1: none
    static OpacityName => (Marks.CanFill(Marks.Type) && (Marks.Fills ? Marks.Style("FillColor") != -1 : !Marks.Style("Border"))) ? "FillOpacity" : "Opacity"
    ; What changes with a color, or -1 for none. A shape always keeps one of the two, or it couldn't be seen: without a border it is filled with
    ; the color that had, without a fill it has its border again
    static Colored(color) {
        if !Marks.CanFill(Marks.Type)
            return {Color: color}
        if Marks.Fills
            return (color = -1) ? {FillColor: -1, Border: true} : {FillColor: color}
        return (color != -1) ? {Color: color, Border: true} : (Marks.Style("FillColor") = -1) ? {Border: false, FillColor: Marks.Style("Color"), FillOpacity: Marks.Style("Opacity")} : {Border: false}
    }
    static Style(name) => (name = "Dark" && Marks.Spots.Length) ? Marks.Spots[1].Dark : IsObject(Marks.Active) ? Marks.Of(Marks.Active, (name = "Block") ? "Width" : name) : Marks.%name%
    static Of(mark, name) {
        static plain := {Border: true, FillColor: -1, FillOpacity: 100, Head: "Solid", Dash: false, Opacity: 100, Look: "Plain", Font: "", Shape: "Round", Dark: 60}
        return mark.HasOwnProp(name) ? mark.%name% : plain.%name%
    }

    ; The picture with the marks: the untouched one while there are none
    static Picture => (Marks.List.Length || Marks.Lit) ? Marks.Layer : Marks.Source
    static Lit => IsObject(Marks.Current) && Marks.Current.Type = "Spot" && Marks.IsThere(Marks.Current)   ; a spotlight is being drawn: it changes the whole picture
    static Spots {
        get {
            spots := []
            for mark in Marks.List
                (mark.Type = "Spot") && spots.Push(mark)
            return spots
        }
    }

    static FontOf(mark) => ((font := Marks.Of(mark, "Font")) != "") ? font : Words.Font
    static Light(color, limit := 160) => ((color >> 16 & 255) * 299 + (color >> 8 & 255) * 587 + (color & 255) * 114) / 1000 > limit
    static Against(color) => Marks.Light(color) ? 0 : 0xFFFFFF             ; black or white, whichever can be read on it
    static TextSize(width) => Round((10 + width * 3) * Marks.Scale)
    static Stroke(mark) => Marks.Of(mark, "Border") ? mark.Width * Marks.Scale : 0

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
        if (Marks.List.Length = 1 || mark.Type = "Spot")
            return Marks.Rebuild()
        Marks.Draw(Marks.Layer, mark)
    }
    static Remove(index) {
        Marks.Remember(), Marks.List.RemoveAt(index), Marks.Selected := 0, Marks.Rebuild()
    }

    ; Something of the mark selected ({Color: ...}, {Width: ...}), or of all spotlights ({Dark: ...}); turns of the wheel one after the other are undone together
    static Change(values, wheel := false) {
        static turned := "", at := ""
        changed := values.HasOwnProp("Dark") ? Marks.Spots : [Marks.List[Marks.Selected]], names := "", new := false
        for name, value in values.OwnProps()
            names .= name " ", new := new || Marks.Of(changed[1], name) != value
        if !new
            return
        if !(wheel && IsObject(turned) && Marks.Past.Length && Marks.Past[-1] = turned && at = names Marks.Selected)
            Marks.Remember()
        turned := wheel ? Marks.Past[-1] : "", at := names Marks.Selected
        for mark in changed
            for name, value in values.OwnProps()
                mark.%name% := value
        Marks.Rebuild()
    }

    static Rebuild() {
        if !IsObject(Marks.Layer)
            Marks.Layer := Picture(Marks.Source.W, Marks.Source.H)
        spots := Marks.Spots
        if Marks.Lit
            spots.Push(Marks.Current)
        if spots.Length
            Marks.Spotlight(Marks.Layer, spots)
        else
            Marks.Layer.Copy(Marks.Source.Dc)
        for mark in Marks.List
            if (mark.Type != "Spot")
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
        mark := {Type: Marks.Tool, X1: x, Y1: y, X2: x, Y2: y, Color: Marks.Color, Width: Marks.WidthOf(Marks.Tool)
            , Head: Marks.Head, Dash: Marks.Dash && Marks.CanDash(Marks.Tool), Opacity: (Marks.Hides(Marks.Tool) || Marks.Tool = "Spot") ? 100 : Marks.Opacity}
        if Marks.CanFill(mark.Type)
            mark.Border := Marks.Border, mark.FillColor := Marks.FillColor, mark.FillOpacity := Marks.FillOpacity
        if (mark.Type = "Spot")
            mark.Shape := Marks.Shape, mark.Dark := Marks.Style("Dark")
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

    ;--- its size ------------------------------------------------------------
    ; The points it is pulled by: the sides and corners of a shape, both ends of a line, one corner of a text or number (its letters grow);
    ; none for a line drawn by hand
    static Handles(mark) {
        switch mark.Type {
            case "Pen", "Marker":  return []
            case "Line", "Arrow":  return [{Id: "Start", X: mark.X1, Y: mark.Y1}, {Id: "End", X: mark.X2, Y: mark.Y2}]
            case "Text", "Number": return (b := Marks.Bounds(mark), [{Id: "SE", X: b.X + b.W, Y: b.Y + b.H}])
        }
        box := Marks.Box(mark), handles := []
        for id in ["NW", "NE", "SW", "SE", "N", "S", "W", "E"]
            if (StrLen(id) = 2 || Marks.HasMiddle((id = "N" || id = "S") ? box.W : box.H))
                handles.Push({Id: id, X: box.X + (InStr(id, "W") ? 0 : InStr(id, "E") ? box.W : box.W // 2), Y: box.Y + (InStr(id, "N") ? 0 : InStr(id, "S") ? box.H : box.H // 2)})
        return handles
    }
    ; A short side has no handle in its middle: there it is taken to move the mark, or the area chosen
    static HasMiddle(side) => side >= 32 * Marks.Scale
    static HandleAt(mark, x, y) {                                           ; the nearest: on a small mark they are close together
        found := "", best := 7 * Marks.Scale + 1
        for handle in Marks.Handles(mark)                                   ; in the middle of a short side less far along it
            if ((away := Max(Abs(x - handle.X), Abs(y - handle.Y))) < best && (StrLen(handle.Id) != 1 || ((handle.Id = "N" || handle.Id = "S") ? Abs(x - handle.X) <= Abs(mark.X2 - mark.X1) // 8 : Abs(y - handle.Y) <= Abs(mark.Y2 - mark.Y1) // 8)))
                found := handle.Id, best := away
        return found
    }

    ; The mark selected: a blue dashed frame close around it (not around a line: its ends show it) and its handles
    static PaintSelected(g, mark) {
        s := Marks.Scale, line := Max(Round(2 * s), 1), handles := Marks.Handles(mark)
        if (mark.Type != "Line" && mark.Type != "Arrow") {
            b := Marks.Bounds(mark), x := b.X + 2 - line / 2, y := b.Y + 2 - line / 2, w := b.W - 4 + line, h := b.H - 4 + line
            DllCall("gdiplus\GdipSetSmoothingMode", "Ptr", g, "Int", 3), DllCall("gdiplus\GdipSetPixelOffsetMode", "Ptr", g, "Int", 4)   ; whole pixels, or the short dashes blur
            Gdip.Rect(g, Gdip.Pen(0xC0DCF5, line), x, y, w, h), Gdip.Rect(g, Gdip.Pen(0x1883DC, line, , [1, 1]), x, y, w, h)
            DllCall("gdiplus\GdipSetSmoothingMode", "Ptr", g, "Int", 4), DllCall("gdiplus\GdipSetPixelOffsetMode", "Ptr", g, "Int", 3)
        }
        Loop handles.Length {                                               ; the corners last: on a small mark they are above the sides
            handle := handles[handles.Length + 1 - A_Index], Marks.PaintHandle(g, handle.X, handle.Y, StrLen(handle.Id) != 1)
        }
    }

    ; What to pull at, of a mark or of the area chosen: cream with a dark edge: large at a corner or an end, smaller on a side
    static PaintHandle(g, x, y, large) {
        s := Marks.Scale, half := Round((large ? 5 : 4) * s), size := 2 * half, x -= half, y -= half
        rect := Buffer(16), NumPut("Float", x, "Float", y, "Float", size, "Float", size, rect), fill := 0
        DllCall("gdiplus\GdipCreateLineBrushFromRect", "Ptr", rect, "UInt", 0xFFFFF8E8, "UInt", 0xFFFFCB55, "Int", 2, "Int", 3, "Ptr*", &fill)   ; from the upper left to the lower right
        Gdip.Round(g, Gdip.Pen(0x202020, Max(Floor(s), 1)), fill, x, y, size, size, 1.5 * s), DllCall("gdiplus\GdipDeleteBrush", "Ptr", fill)
    }

    ; A handle pulled by dx, dy; from: the mark as it was before; straight: Shift, as while drawing
    static Resize(mark, from, id, dx, dy, straight) {
        if (from.Type = "Text" || from.Type = "Number") {                   ; along the diagonal
            size := (from.Type = "Text") ? Marks._TextArea(from) : {W: Marks._Radius(from), H: Marks._Radius(from)}
            times := 1 + (dx * size.W + dy * size.H) / (size.W ** 2 + size.H ** 2)
            width := (from.Type = "Text") ? (Marks.TextSize(from.Width) * times / Marks.Scale - 10) / 3 : (size.W * times / Marks.Scale - 9) / 1.5
            mark.Width := Min(Max(Round(width), 1), Marks.MaxWidth)
            return
        }
        ; drawn again from the point across: X1, Y1 stay, X2, Y2 follow the mouse
        if (id = "Start" || id = "End")
            part := (id = "End") ? {X1: from.X1, Y1: from.Y1, X2: from.X2, Y2: from.Y2} : {X1: from.X2, Y1: from.Y2, X2: from.X1, Y2: from.Y1}
        else {
            box := Marks.Box(from), right := box.X + box.W, bottom := box.Y + box.H, west := InStr(id, "W") > 0, north := InStr(id, "N") > 0
            part := {X1: west ? right : box.X, Y1: north ? bottom : box.Y, X2: west ? box.X : right, Y2: north ? box.Y : bottom}
            if (StrLen(id) = 1)                                             ; a side
                straight := false, dx := (id = "W" || id = "E") ? dx : 0, dy := (id = "N" || id = "S") ? dy : 0
        }
        part.Type := from.Type, Marks.Stretch(part, part.X2 + dx, part.Y2 + dy, straight)
        if !Marks.IsThere(part)                                             ; nothing left of it: stays as it was
            return
        ends := (id = "Start") ? [part.X2, part.Y2, part.X1, part.Y1] : [part.X1, part.Y1, part.X2, part.Y2]
        mark.X1 := ends[1], mark.Y1 := ends[2], mark.X2 := ends[3], mark.Y2 := ends[4]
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
                size := Marks._TextArea(mark), pad := Marks._TextPad(mark), box := {X: mark.X1 - pad.X, Y: mark.Y1 - pad.Y, W: Ceil(size.W) + 2 * pad.X, H: Ceil(size.H) + 2 * pad.Y}
        }
        return {X: box.X - edge, Y: box.Y - edge, W: box.W + 2 * edge, H: box.H + 2 * edge}
    }

    ; The topmost mark at a point (0 = none), a little beside it too; an empty shape counts only near its line. edge: a filled one, a mosaic or blur
    ; too, so that others can be drawn and typed on it
    static At(x, y, edge := false) {
        Loop Marks.List.Length {
            index := Marks.List.Length + 1 - A_Index, mark := Marks.List[index], b := Marks.Bounds(mark), out := 3 * Marks.Scale
            if (x < b.X - out || y < b.Y - out || x >= b.X + b.W + out || y >= b.Y + b.H + out)
                continue
            near := Marks.Stroke(mark) / 2 + 5 * Marks.Scale
            switch mark.Type {
                case "Rect", "Round", "Ellipse", "Cloud", "Spot", "Mosaic", "Blur":
                    box := Marks.Box(mark), near += (mark.Type = "Cloud") ? Marks._Arcs(mark).Out : 0, solid := !edge && (Marks.Hides(mark.Type) || Marks.Of(mark, "FillColor") != -1)
                    frame := Max(box.X - x, x - box.X - box.W, box.Y - y, y - box.Y - box.H), off := frame   ; how far outside, inside less than 0
                    if (mark.Type = "Ellipse" || mark.Type = "Spot" && Marks.Of(mark, "Shape") = "Ellipse")
                        off := Marks._OffEllipse(box, x, y)
                    if ((off > near || off < -near && !solid) && !(index = Marks.Selected && Abs(frame) <= near))   ; selected: by the frame around it too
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
    ; How far a point is outside an ellipse (inside: less than 0), nearly
    static _OffEllipse(box, x, y) {
        a := Max(box.W, 1) / 2, b := Max(box.H, 1) / 2, u := (x - box.X - a) / a, v := (y - box.Y - b) / b, k := Sqrt(u * u + v * v)
        return (k < 0.01) ? -Min(a, b) : (k - 1) * k / Sqrt((u / a) ** 2 + (v / b) ** 2)
    }
    static _Distance(x, y, x1, y1, x2, y2) {
        length := (x2 - x1) ** 2 + (y2 - y1) ** 2
        t := length ? Min(Max(((x - x1) * (x2 - x1) + (y - y1) * (y2 - y1)) / length, 0), 1) : 0
        return Sqrt((x - x1 - t * (x2 - x1)) ** 2 + (y - y1 - t * (y2 - y1)) ** 2)
    }

    static _HeadLength(mark) {
        length := Sqrt((mark.X2 - mark.X1) ** 2 + (mark.Y2 - mark.Y1) ** 2), head := Marks.Of(mark, "Head")
        return Min((Marks.Stroke(mark) * 3 + 8 * Marks.Scale) * (head = "Hollow" ? 1.25 : 1), (head = "Both") ? length / 2 : length)
    }
    ; The arcs of a cloud: about how long, and how far they go out; its box is around them
    static _Arcs(mark) {
        box := Marks.Box(mark), length := Min((14 + mark.Width * 3) * Marks.Scale, Min(box.W, box.H) / 2)
        return {Length: length, Out: length * 0.32}
    }
    static _Brush(mark) => ((color := Marks.Of(mark, "FillColor")) = -1) ? 0 : Gdip.Brush(color)
    static _Pen(mark, plain := false) {                                     ; plain: not dashed; 0 without a border
        if !Marks.Of(mark, "Border")
            return 0
        stroke := Marks.Stroke(mark)
        return Gdip.Pen(mark.Color, stroke, , (!plain && Marks.Of(mark, "Dash")) ? [Max(3, 8 * Marks.Scale / stroke), Max(2, 5 * Marks.Scale / stroke)] : 0)
    }
    static _Radius(mark) => (9 + mark.Width * 1.5) * Marks.Scale
    static _TextArea(mark) => Gdip.Measure(mark.Text, Marks.FontOf(mark), Marks.TextSize(mark.Width))
    ; How far a box or frame goes out around the letters: those stay where they are with another look
    static _TextPad(mark) => (size := Marks.TextSize(mark.Width), look := Marks.Of(mark, "Look"), (look = "Box" || look = "Frame") ? {X: Round(size * 0.35), Y: Round(size * 0.15)} : {X: 0, Y: 0})

    ;--- drawing ------------------------------------------------------------
    static Draw(target, mark) {
        if Marks.Hides(mark.Type)
            return Marks.Hide(target.Dc, target.Dc, mark)
        for part in Marks.Parts(mark)
            (Marks.Of(part, "Opacity") < 100) ? Marks.Fade(target.Dc, part, {X: 0, Y: 0, W: target.W, H: target.H}) : target.Graphics(ObjBindMethod(Marks, "_PaintOn", part))
    }
    ; What is painted one after the other: a shape whose inside has another opacity than its border is two, the inside first; else the mark itself
    static Parts(mark) {
        edged := Marks.Of(mark, "Border"), opacity := Marks.Of(mark, "FillOpacity")
        if (Marks.Of(mark, "FillColor") = -1 || edged && opacity = Marks.Of(mark, "Opacity"))
            return [mark]
        inside := mark.Clone(), inside.Border := false, inside.Opacity := opacity
        if !edged
            return [inside]
        around := mark.Clone(), around.FillColor := -1
        return [inside, around]
    }

    ; A see-through mark: painted in full on a copy of what is below it, and that over it by its opacity. As a whole, so where its own lines
    ; cross (a filled shape and its outline, an arrow and its head) nothing is darker. Only inside the area
    static Fade(dc, mark, area) {
        b := Marks.Bounds(mark), x := Max(b.X, area.X), y := Max(b.Y, area.Y), w := Min(b.X + b.W, area.X + area.W) - x, h := Min(b.Y + b.H, area.Y + area.H) - y
        if (w < 1 || h < 1)
            return
        copy := Picture(w, h).Copy(dc, x, y)
        copy.Graphics((g) => (DllCall("gdiplus\GdipTranslateWorldTransform", "Ptr", g, "Float", -x, "Float", -y, "Int", 0), Marks.Paint(g, mark)))
        DllCall("msimg32\AlphaBlend", "Ptr", dc, "Int", x, "Int", y, "Int", w, "Int", h, "Ptr", copy.Dc, "Int", 0, "Int", 0, "Int", w, "Int", h, "UInt", Round(Marks.Of(mark, "Opacity") * 2.55) << 16)
    }

    static _PaintOn(mark, g) => Marks.Paint(g, mark)                        ; to bind in a loop: a function there can't keep the loop's own variable
    static Paint(g, mark) {
        stroke := Marks.Stroke(mark), box := Marks.Box(mark)
        switch mark.Type {
            case "Rect", "Round", "Ellipse":
                pen := Marks._Pen(mark), brush := Marks._Brush(mark)
                if (mark.Type = "Round")
                    return Gdip.Round(g, pen, brush, box.X, box.Y, box.W, box.H, (8 + mark.Width * 2) * Marks.Scale)
                if brush
                    (mark.Type = "Rect") ? Gdip.FillRect(g, brush, box.X, box.Y, box.W, box.H) : Gdip.FillEllipse(g, brush, box.X, box.Y, box.W, box.H)
                if pen
                    (mark.Type = "Rect") ? Gdip.Rect(g, pen, box.X, box.Y, box.W, box.H) : Gdip.Ellipse(g, pen, box.X, box.Y, box.W, box.H)
            case "Cloud":
                arcs := Marks._Arcs(mark), pen := Marks._Pen(mark), brush := Marks._Brush(mark)
                (arcs.Length < 3) ? Gdip.Round(g, pen, brush, box.X, box.Y, box.W, box.H, 0) : Gdip.Cloud(g, pen, brush, box.X, box.Y, box.W, box.H, arcs.Length, arcs.Out)
            case "Line":    Gdip.Line(g, Marks._Pen(mark), mark.X1, mark.Y1, mark.X2, mark.Y2)
            case "Pen":
                if (mark.Points.Length > 1)
                    Gdip.Lines(g, Gdip.Pen(mark.Color, stroke), mark.Points)
            case "Marker":
                if (mark.Points.Length > 1)
                    Gdip.Lines(g, Gdip.Pen(mark.Color, stroke * 4 + 6 * Marks.Scale, 100), mark.Points)
            case "Arrow":
                head := Marks._HeadLength(mark), length := Sqrt((mark.X2 - mark.X1) ** 2 + (mark.Y2 - mark.Y1) ** 2), kind := Marks.Of(mark, "Head")
                if (length < 1)
                    return
                ux := (mark.X2 - mark.X1) / length, uy := (mark.Y2 - mark.Y1) / length, wide := head * 0.42
                ; so far from the start along the arrow, and so far beside it
                at := (along, beside := 0) => [mark.X1 + ux * along - uy * beside, mark.Y1 + uy * along + ux * beside]
                from := (kind = "Both") ? head - stroke / 2 : 0, to := (kind = "Open") ? length - stroke / 2 : length - head + (kind = "Hollow" ? 0 : stroke / 2)
                if (to > from)
                    a := at(from), b := at(to), Gdip.Line(g, Marks._Pen(mark), a[1], a[2], b[1], b[2])
                tip := length - stroke / 2                                  ; of the lines of a head that isn't full: they end round
                switch kind {
                    case "Hollow": Gdip.Polygon(g, Marks._Pen(mark, true), [at(tip), at(length - head, wide), at(length - head, -wide)])
                    case "Open":   Gdip.Lines(g, Marks._Pen(mark, true), [at(length - head, wide * 1.2), at(tip), at(length - head, -wide * 1.2)])
                    default:       Gdip.FillPolygon(g, Gdip.Brush(mark.Color), [at(length), at(length - head, wide), at(length - head, -wide)])
                }
                if (kind = "Both")
                    Gdip.FillPolygon(g, Gdip.Brush(mark.Color), [at(0), at(head, wide), at(head, -wide)])
            case "Text":
                look := Marks.Of(mark, "Look"), size := Marks.TextSize(mark.Width), against := Marks.Against(mark.Color)
                if (look = "Box" || look = "Frame")
                    b := Marks._TextArea(mark), pad := Marks._TextPad(mark), Gdip.Round(g, Gdip.Pen(mark.Color, (look = "Box") ? 1 : Max(1.5 * Marks.Scale, size * 0.07))
                        , Gdip.Brush((look = "Box") ? mark.Color : against), mark.X1 - pad.X, mark.Y1 - pad.Y, b.W + 2 * pad.X, b.H + 2 * pad.Y, size * 0.22)
                Gdip.Text(g, mark.Text, Marks.FontOf(mark), size, Gdip.Brush((look = "Box") ? against : mark.Color), mark.X1, mark.Y1, , , (look = "Outline") ? Gdip.Pen(against, Max(2 * Marks.Scale, size * 0.16)) : 0)
            case "Number":
                r := Marks._Radius(mark), Gdip.FillEllipse(g, Gdip.Brush(mark.Color), mark.X1 - r, mark.Y1 - r, 2 * r, 2 * r)
                Gdip.Text(g, mark.N, "Segoe UI", r * (mark.N > 99 ? 0.9 : 1.2), Gdip.Brush(Marks.Against(mark.Color)), mark.X1, mark.Y1, 1, true)
        }
    }

    ; The whole picture darker, and what the spotlights show as it was: by filling their shapes with it, so their edges are smooth.
    ; The darker picture is kept: made again for every move of the mouse, a large screen would lag behind
    static Spotlight(target, spots) {
        dark := spots[1].Dark
        if (!IsObject(Marks.Darker) || Marks.Darker.Dark != dark) {
            Marks.Darker := Picture(Marks.Source.W, Marks.Source.H), Marks.Darker.Dark := dark   ; new: black
            DllCall("msimg32\AlphaBlend", "Ptr", Marks.Darker.Dc, "Int", 0, "Int", 0, "Int", target.W, "Int", target.H, "Ptr", Marks.Source.Dc, "Int", 0, "Int", 0, "Int", target.W, "Int", target.H, "UInt", Round((100 - dark) * 2.55) << 16)
        }
        target.Copy(Marks.Darker.Dc)
        for spot in spots {
            box := Marks.Box(spot), ellipse := Marks.Of(spot, "Shape") = "Ellipse"
            if (box.W < 1 || box.H < 1)
                continue
            below := Picture(box.W, box.H).Copy(Marks.Source.Dc, box.X, box.Y)
            below._Image((image) => target.Graphics((g) => Marks._Show(g, image, box, ellipse)))
        }
    }
    static _Show(g, image, box, ellipse) {
        DllCall("gdiplus\GdipCreateTexture", "Ptr", image, "Int", 0, "Ptr*", &brush := 0), DllCall("gdiplus\GdipTranslateTextureTransform", "Ptr", brush, "Float", box.X, "Float", box.Y, "Int", 0)
        DllCall("gdiplus\GdipSetPixelOffsetMode", "Ptr", g, "Int", 4)      ; a pixel begins at its corner: the edges are at whole pixels
        ellipse ? Gdip.FillEllipse(g, brush, box.X, box.Y, box.W, box.H) : Gdip.Round(g, 0, brush, box.X, box.Y, box.W, box.H, 6 * Marks.Scale)
        DllCall("gdiplus\GdipDeleteBrush", "Ptr", brush)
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
