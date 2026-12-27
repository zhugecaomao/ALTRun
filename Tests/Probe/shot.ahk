;===============================================================================
; Screenshot.ahk - screenshots, a process of its own (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Started by ALTRun (Src\Extensions\Screenshot.ahk) for each screenshot: ALTRun.exe /script Screenshot.ahk [mode]. A small script of
; its own, not a part of ALTRun's: it has the picture about 50 ms after the hotkey, and nothing that goes wrong here holds up ALTRun.
; While it covers the screen its hidden window is called ALTRunScreenshot.Capturing: the next run ends such a process first, so if one
; ever hangs, pressing the hotkey again is enough. Pinned pictures and recordings aren't touched.
;
; Modes: (none)   choose an area
;        screen   the monitor the mouse is on        last      the area taken last           delay    after Settings.Delay seconds
;        free     an area of any shape, drawn by hand        scroll record ocr pin save        choose, then that at once
;        clip     pins the picture or text on the clipboard            unpin / unlock        close every pin / let them be clicked again
;
; Settings: the environment variable ALTRUN_SHOT, a "Name=value" a line (defaults: Settings.Defaults); texts: ALTRUN_SHOT_TEXT, the same.
;
; Choosing: drag an area; click the outlined window or control (wheel: the one around it / inside it); Enter the monitor, Ctrl+A every
; monitor, R the last area; F draws any shape by hand; arrow keys move the mouse 1 pixel (Shift 10); C copies the color; Esc / right click cancels.
; Then the outline can be changed and drawn on (AfterChoosing = adjust), or it is copied at once (copy); Ctrl while letting go: the other.
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Warn All, StdOut
#Warn LocalSameAsGlobal, Off
;===============================================================================
; Picture.ahk - pictures in memory: drawing on them, the clipboard, files (AutoHotkey v2)
;-------------------------------------------------------------------------------
;   p := Picture(w, h)                32-bit picture with a memory DC (p.Dc) and its pixels, top row first (p.Bits); p.Free()
;   p.Copy(from, x, y)                filled from a DC
;   p.Graphics(fn)                    fn(graphics) with a smooth GDI+ graphics
;   p.ToClipboard()                   CF_DIB (24 bits: some programs take the fourth byte of 32 for see-through) and PNG; false when busy
;   p.Save(file, quality)             .png, .jpg or .bmp by the file name
;   Picture.FromClipboard() / FromFile(file)    -> a Picture or ""
;   Gdip.Pen / Brush                  objects that are freed with their variable
;===============================================================================
class Picture {
    __New(w, h) {
        this.W := w, this.H := h, this.Dc := Picture._NewDc(w, h, 32, &bits), this.Bits := bits
    }
    __Delete() => this.Free()

    Free() {
        if this.Dc
            Picture._FreeDc(this.Dc), this.Dc := 0
    }

    ; depth 24: as the clipboard wants it, the bottom row first
    static _NewDc(w, h, depth, &bits) {
        info := Buffer(40, 0), NumPut("UInt", 40, "Int", w, "Int", depth = 24 ? h : -h, "UShort", 1, "UShort", depth, info)
        dc := DllCall("CreateCompatibleDC", "Ptr", 0, "Ptr"), bits := 0
        if !(bitmap := DllCall("CreateDIBSection", "Ptr", 0, "Ptr", info, "UInt", 0, "Ptr*", &bits, "Ptr", 0, "UInt", 0, "Ptr"))
            throw MemoryError("no picture of " w " x " h)
        DllCall("SelectObject", "Ptr", dc, "Ptr", bitmap, "Ptr")
        return dc
    }
    static _FreeDc(dc) {
        bitmap := DllCall("GetCurrentObject", "Ptr", dc, "UInt", 7, "Ptr")
        DllCall("DeleteDC", "Ptr", dc), DllCall("DeleteObject", "Ptr", bitmap)
    }

    Copy(from, x := 0, y := 0, toX := 0, toY := 0, w := 0, h := 0) {
        if !DllCall("BitBlt", "Ptr", this.Dc, "Int", toX, "Int", toY, "Int", w ? w : this.W, "Int", h ? h : this.H, "Ptr", from, "Int", x, "Int", y, "UInt", 0x40CC0020)   ; CAPTUREBLT | SRCCOPY
            throw OSError(A_LastError)
        return this
    }

    Pixel(x, y) => (x >= 0 && y >= 0 && x < this.W && y < this.H) ? NumGet(this.Bits, (y * this.W + x) * 4, "UInt") & 0xFFFFFF : 0

    Graphics(fn) {
        Gdip.Start(), g := 0
        DllCall("gdiplus\GdipCreateFromHDC", "Ptr", this.Dc, "Ptr*", &g)
        DllCall("gdiplus\GdipSetSmoothingMode", "Ptr", g, "Int", 4), DllCall("gdiplus\GdipSetTextRenderingHint", "Ptr", g, "Int", 4)
        try fn(g)
        finally
            DllCall("gdiplus\GdipDeleteGraphics", "Ptr", g)
    }

    ; fn(image): the picture as a GDI+ image without transparency
    _Image(fn) {
        Gdip.Start(), image := 0, DllCall("GdiFlush")
        DllCall("gdiplus\GdipCreateBitmapFromScan0", "Int", this.W, "Int", this.H, "Int", this.W * 4, "Int", 0x22009, "Ptr", this.Bits, "Ptr*", &image)
        try return fn(image)
        finally
            DllCall("gdiplus\GdipDisposeImage", "Ptr", image)
    }

    ToClipboard() {
        png := this._Image((image) => Picture._PngMemory(image))
        Loop 20 {                                                           ; another program may hold the clipboard for a moment
            if (opened := DllCall("OpenClipboard", "Ptr", A_ScriptHwnd))
                break
            Sleep(25)
        }
        if !opened
            return false
        DllCall("EmptyClipboard")
        size := ((this.W * 3 + 3) & ~3) * this.H
        memory := DllCall("GlobalAlloc", "UInt", 2, "UPtr", 40 + size, "Ptr"), p := DllCall("GlobalLock", "Ptr", memory, "Ptr")
        NumPut("UInt", 40, "Int", this.W, "Int", this.H, "UShort", 1, "UShort", 24, "UInt", 0, "UInt", size, "Int", 0, "Int", 0, "UInt", 0, "UInt", 0, p)
        dc := Picture._NewDc(this.W, this.H, 24, &bits)
        DllCall("BitBlt", "Ptr", dc, "Int", 0, "Int", 0, "Int", this.W, "Int", this.H, "Ptr", this.Dc, "Int", 0, "Int", 0, "UInt", 0xCC0020), DllCall("GdiFlush")
        DllCall("RtlMoveMemory", "Ptr", p + 40, "Ptr", bits, "UPtr", size), Picture._FreeDc(dc)
        DllCall("GlobalUnlock", "Ptr", memory)
        done := DllCall("SetClipboardData", "UInt", 8, "Ptr", memory, "Ptr") != 0
        if png
            DllCall("SetClipboardData", "UInt", DllCall("RegisterClipboardFormatW", "Str", "PNG", "UInt"), "Ptr", png, "Ptr")
        DllCall("CloseClipboard")
        return done
    }

    static _PngMemory(image) {
        stream := 0, memory := 0
        DllCall("ole32\CreateStreamOnHGlobal", "Ptr", 0, "Int", 0, "Ptr*", &stream)
        if !DllCall("gdiplus\GdipSaveImageToStream", "Ptr", image, "Ptr", stream, "Ptr", Gdip.Encoder("png"), "Ptr", 0)
            DllCall("ole32\GetHGlobalFromStream", "Ptr", stream, "Ptr*", &memory)
        ObjRelease(stream)
        return memory
    }

    Save(file, quality := 90) {
        SplitPath(file, , , &ext), ext := StrLower(ext), params := 0
        if (ext = "jpg" || ext = "jpeg") {
            value := Buffer(4), NumPut("UInt", quality, value), params := Buffer(40, 0)   ; EncoderParameters: one, EncoderQuality, a long
            NumPut("UInt", 1, params), DllCall("ole32\CLSIDFromString", "Str", "{1D5BE4B5-FA4A-452D-9CDD-5DB35105E7EB}", "Ptr", params.Ptr + 8)
            NumPut("UInt", 1, "UInt", 4, "Ptr", value.Ptr, params, 24)
        }
        return this._Image((image) => DllCall("gdiplus\GdipSaveImageToFile", "Ptr", image, "WStr", file, "Ptr", Gdip.Encoder(ext), "Ptr", params) = 0)
    }

    ; An image on the clipboard or in a file, on white where it is see-through; "" when there is none
    static FromClipboard() {
        if !DllCall("IsClipboardFormatAvailable", "UInt", 2) || !DllCall("OpenClipboard", "Ptr", A_ScriptHwnd)
            return ""
        Gdip.Start(), image := 0
        if (bitmap := DllCall("GetClipboardData", "UInt", 2, "Ptr"))        ; CF_BITMAP: Windows makes it from the other formats
            DllCall("gdiplus\GdipCreateBitmapFromHBITMAP", "Ptr", bitmap, "Ptr", 0, "Ptr*", &image)
        DllCall("CloseClipboard")
        return Picture._FromImage(image)
    }
    static FromFile(file) {
        Gdip.Start(), image := 0
        DllCall("gdiplus\GdipCreateBitmapFromFile", "WStr", file, "Ptr*", &image)
        return Picture._FromImage(image)
    }
    static _FromImage(image) {
        if !image
            return ""
        DllCall("gdiplus\GdipGetImageWidth", "Ptr", image, "UInt*", &w := 0), DllCall("gdiplus\GdipGetImageHeight", "Ptr", image, "UInt*", &h := 0)
        p := Picture(w, h), DllCall("PatBlt", "Ptr", p.Dc, "Int", 0, "Int", 0, "Int", w, "Int", h, "UInt", 0xFF0062)   ; WHITENESS
        p.Graphics((g) => DllCall("gdiplus\GdipDrawImageRectI", "Ptr", g, "Ptr", image, "Int", 0, "Int", 0, "Int", w, "Int", h))
        DllCall("gdiplus\GdipDisposeImage", "Ptr", image)
        return p
    }

    ; Turned by quarter turns to the right (1-3), then mirrored left-right (flip) -> a new Picture
    Turned(quarters, flip := false) {
        image := 0, Gdip.Start(), DllCall("GdiFlush")
        DllCall("gdiplus\GdipCreateBitmapFromScan0", "Int", this.W, "Int", this.H, "Int", this.W * 4, "Int", 0x22009, "Ptr", this.Bits, "Ptr*", &image)
        DllCall("gdiplus\GdipImageRotateFlip", "Ptr", image, "Int", Mod(quarters, 4) + (flip ? 4 : 0))
        return Picture._FromImage(image)
    }
}

class Gdip {
    static _token := 0
    static Start() {
        if Gdip._token
            return
        DllCall("LoadLibraryW", "Str", "gdiplus", "Ptr"), input := Buffer(24, 0), NumPut("UInt", 1, input)
        DllCall("gdiplus\GdiplusStartup", "Ptr*", &token := 0, "Ptr", input, "Ptr", 0), Gdip._token := token
    }

    static Encoder(ext) {
        id := Buffer(16)
        DllCall("ole32\CLSIDFromString", "Str", "{557CF40" ((ext = "jpg" || ext = "jpeg") ? 1 : (ext = "bmp") ? 0 : 6) "-1A04-11D3-9A73-0000F81EF32E}", "Ptr", id)
        return id
    }

    static Argb(rgb, alpha := 255) => alpha << 24 | rgb

    class Pen {                                                             ; round ends and corners
        __New(rgb, width, alpha := 255, dash := 0) {
            Gdip.Start(), pen := 0
            DllCall("gdiplus\GdipCreatePen1", "UInt", Gdip.Argb(rgb, alpha), "Float", width, "Int", 2, "Ptr*", &pen), this.Ptr := pen
            DllCall("gdiplus\GdipSetPenLineCap197819", "Ptr", pen, "Int", 2, "Int", 2, "Int", 2), DllCall("gdiplus\GdipSetPenLineJoin", "Ptr", pen, "Int", 2)
            if dash
                DllCall("gdiplus\GdipSetPenDashStyle", "Ptr", pen, "Int", dash)
        }
        __Delete() => DllCall("gdiplus\GdipDeletePen", "Ptr", this)
    }
    class Brush {
        __New(rgb, alpha := 255) {
            Gdip.Start(), brush := 0
            DllCall("gdiplus\GdipCreateSolidFill", "UInt", Gdip.Argb(rgb, alpha), "Ptr*", &brush), this.Ptr := brush
        }
        __Delete() => DllCall("gdiplus\GdipDeleteBrush", "Ptr", this)
    }

    static Line(g, pen, x1, y1, x2, y2) => DllCall("gdiplus\GdipDrawLine", "Ptr", g, "Ptr", pen, "Float", x1, "Float", y1, "Float", x2, "Float", y2)
    static Rect(g, pen, x, y, w, h) => DllCall("gdiplus\GdipDrawRectangle", "Ptr", g, "Ptr", pen, "Float", x, "Float", y, "Float", w, "Float", h)
    static Ellipse(g, pen, x, y, w, h) => DllCall("gdiplus\GdipDrawEllipse", "Ptr", g, "Ptr", pen, "Float", x, "Float", y, "Float", w, "Float", h)
    static FillRect(g, brush, x, y, w, h) => DllCall("gdiplus\GdipFillRectangle", "Ptr", g, "Ptr", brush, "Float", x, "Float", y, "Float", w, "Float", h)
    static FillEllipse(g, brush, x, y, w, h) => DllCall("gdiplus\GdipFillEllipse", "Ptr", g, "Ptr", brush, "Float", x, "Float", y, "Float", w, "Float", h)

    static Round(g, pen, brush, x, y, w, h, radius) {                       ; a rectangle with round corners; brush 0: not filled
        d := 2 * Min(radius, w / 2, h / 2), path := 0
        if (d < 1)
            return Gdip.Rect(g, pen, x, y, w, h)
        DllCall("gdiplus\GdipCreatePath", "Int", 0, "Ptr*", &path)
        for corner in [[x, y, 180], [x + w - d, y, 270], [x + w - d, y + h - d, 0], [x, y + h - d, 90]]
            DllCall("gdiplus\GdipAddPathArc", "Ptr", path, "Float", corner[1], "Float", corner[2], "Float", d, "Float", d, "Float", corner[3], "Float", 90)
        DllCall("gdiplus\GdipClosePathFigure", "Ptr", path)
        if brush
            DllCall("gdiplus\GdipFillPath", "Ptr", g, "Ptr", brush, "Ptr", path)
        DllCall("gdiplus\GdipDrawPath", "Ptr", g, "Ptr", pen, "Ptr", path), DllCall("gdiplus\GdipDeletePath", "Ptr", path)
    }

    static Points(list) {                                                   ; [[x, y]...] -> PointF array
        data := Buffer(8 * list.Length)
        for point in list
            NumPut("Float", point[1], "Float", point[2], data, (A_Index - 1) * 8)
        return data
    }
    static Lines(g, pen, list) => DllCall("gdiplus\GdipDrawLines", "Ptr", g, "Ptr", pen, "Ptr", Gdip.Points(list), "Int", list.Length)
    static FillPolygon(g, brush, list) => DllCall("gdiplus\GdipFillPolygon", "Ptr", g, "Ptr", brush, "Ptr", Gdip.Points(list), "Int", list.Length, "Int", 0)

    static Measure(text, font, size) {                                      ; {W, H} of a text
        area := ""
        static canvas := Picture(1, 1)
        canvas.Graphics((g) => area := Gdip.Text(g, text, font, size, 0, 0, 0))
        return area
    }

    ; Text at x, y (align 0), or centered around x, y (align 1); size in pixels. Returns {W, H}
    static Text(g, text, font, size, brush, x, y, align := 0, bold := false) {
        family := 0, face := 0, format := 0
        if DllCall("gdiplus\GdipCreateFontFamilyFromName", "WStr", font, "Ptr", 0, "Ptr*", &family)
            DllCall("gdiplus\GdipGetGenericFontFamilySansSerif", "Ptr*", &family)
        DllCall("gdiplus\GdipCreateFont", "Ptr", family, "Float", size, "Int", bold ? 1 : 0, "Int", 2, "Ptr*", &face)
        DllCall("gdiplus\GdipStringFormatGetGenericTypographic", "Ptr*", &generic := 0), DllCall("gdiplus\GdipCloneStringFormat", "Ptr", generic, "Ptr*", &format)
        DllCall("gdiplus\GdipSetStringFormatFlags", "Ptr", format, "Int", 0x4000 | 0x800 | 0x1000)   ; no clip, trailing spaces count, no wrap
        layout := Buffer(16, 0), bounds := Buffer(16, 0)
        DllCall("gdiplus\GdipMeasureString", "Ptr", g, "WStr", text, "Int", -1, "Ptr", face, "Ptr", layout, "Ptr", format, "Ptr", bounds, "Ptr", 0, "Ptr", 0)
        w := NumGet(bounds, 8, "Float"), h := NumGet(bounds, 12, "Float")
        if brush {
            NumPut("Float", align ? x - w / 2 : x, "Float", align ? y - h / 2 : y, layout)
            DllCall("gdiplus\GdipDrawString", "Ptr", g, "WStr", text, "Int", -1, "Ptr", face, "Ptr", layout, "Ptr", format, "Ptr", brush)
        }
        DllCall("gdiplus\GdipDeleteStringFormat", "Ptr", format), DllCall("gdiplus\GdipDeleteFont", "Ptr", face), DllCall("gdiplus\GdipDeleteFontFamily", "Ptr", family)
        return {W: w, H: h}
    }
}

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
    static Tool := "", Fill := false, Color := 0xE81123, Width := 3, Scale := 1.0, Font := "Microsoft YaHei UI"
    static Tools := ["Rect", "Round", "Ellipse", "Line", "Arrow", "Pen", "Marker", "Text", "Number", "Mosaic", "Blur"]
    static CanFill(type) => type = "Rect" || type = "Round" || type = "Ellipse"
    static Colors := [0xE81123, 0xFF8C00, 0xFFD400, 0x16A34A, 0x0078D7, 0x8E44AD, 0x000000, 0xFFFFFF]
    static Widths := [2, 4, 8], MaxWidth := 40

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
        mark := {Type: Marks.Tool, X1: x, Y1: y, X2: x, Y2: y, Color: Marks.Color, Width: Marks.Width, Fill: Marks.Fill && Marks.CanFill(Marks.Tool)}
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
        if (mark.Type = "Mosaic" || mark.Type = "Blur")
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
        box := Marks.Box(mark), cell := Max(Round((4 + mark.Width * 1.5) * Marks.Scale), 3)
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

;===============================================================================
; Toolbar.ahk - the bar beside the outline or the picture just taken (AutoHotkey v2)
;-------------------------------------------------------------------------------
; One window without the keyboard focus, drawn by itself. A button's id is given to onPress after the click message has ended:
; onPress may close the bar, and a window destroyed in a message or event of its own frees the function still running (broken memory).
;   bar := Toolbar(["Rect", "Arrow", "|", "Save"], owner, onPress, label := "")       "|" a line between
;   bar.Place(area, monitor)   below the area's right end, else above, else inside     bar.Hide()   bar.Close()   bar.Refresh()
; While a drawing tool is chosen (Marks.Tool) a second row has the widths and colors.
;===============================================================================
class Toolbar {
    static Bars := Map(), Icons := ""
    static Glyphs := Map("Pen", 0xED63, "Marker", 0xE7E6, "Undo", 0xE7A7, "Redo", 0xE7A6, "Scroll", 0xEC8F, "Record", 0xE714, "Pin", 0xE718, "Save", 0xE74E
        , "Cancel", 0xE711, "Copy", 0xE8C8, "Done", 0xE8FB, "More", 0xE790, "Stop", 0xE71A, "Folder", 0xE838)

    __New(ids, owner, onPress, label := "") {
        Toolbar._Listen()
        this.Ids := ids, this.OnPress := onPress, this.Label := label, this.Hover := "", this.Shown := false, this.Scale := 0
        this.Gui := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale +E0x08000000" (owner ? " +Owner" owner : ""), "ALTRun Screenshot Bar")
        this.Hwnd := this.Gui.Hwnd, Toolbar.Bars[this.Hwnd] := this
    }

    Close() {
        if !this.Hwnd
            return
        ToolTip(), Toolbar.Bars.Delete(this.Hwnd), this.Hwnd := 0, this.Gui.Destroy()
    }
    Hide() {
        if this.Shown
            ToolTip(), this.Gui.Hide(), this.Shown := false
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
        if (Marks.Tool != "" && this.HasTools()) {
            x := pad, y := this.H, small := Round(24 * s)
            if Marks.CanFill(Marks.Tool)
                items.Push({Id: "Fill", X: x, Y: y, W: small, H: small}), x += small
            for width in Marks.Widths
                items.Push({Id: "Width" width, X: x, Y: y, W: small, H: small}), x += small
            items.Push({Id: "|", X: x + pad // 2, Y: y, W: 1, H: small}), x += pad + 1
            for color in Marks.Colors
                items.Push({Id: "Color" color, X: x, Y: y, W: small, H: small}), x += small
            items.Push({Id: "More", X: x, Y: y, W: small, H: small}), x += small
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
        s := work.Scale, gap := Round(10 * s), label := Round(28 * s), this.Area := area, this.Work := work
        this._Layout(s)
        x := Min(Max(area.X + area.W - this.W, work.X), Max(work.X + work.W - this.W, work.X)), y := area.Y + area.H + gap
        if (y + this.H > work.Y + work.H)
            y := (area.Y - this.H - gap - label >= work.Y) ? area.Y - this.H - gap - label : work.Y + work.H - this.H - gap
        DllCall("SetWindowPos", "Ptr", this.Hwnd, "Ptr", -1, "Int", x, "Int", y, "Int", this.W, "Int", this.H, "UInt", 0x50)   ; SWP_SHOWWINDOW | SWP_NOACTIVATE
        this.Shown := true, this.Redraw()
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
        ToolTip((id = "") ? "" : Words.Tip(id))
        return 0
    }
    static _OnLeave(wParam, lParam, msg, hwnd) {
        if Toolbar.Bars.Has(hwnd)
            Toolbar.Bars[hwnd].Hover := "", Toolbar.Bars[hwnd].Redraw(), ToolTip()
    }
    static _OnUp(wParam, lParam, msg, hwnd) {
        if !Toolbar.Bars.Has(hwnd)
            return
        bar := Toolbar.Bars[hwnd]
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
            on := id = Marks.Tool || id = "Fill" && Marks.Fill || id = "Width" Marks.Width || id = "Color" Marks.Color
            if (on || id = this.Hover)
                Gdip.FillRect(g, Gdip.Brush(on ? 0xCCE4F7 : 0xE8E8E8), item.X + 1, item.Y + 1, item.W - 2, item.H - 2)
            off := id = "Undo" && !Marks.Past.Length || id = "Redo" && !Marks.Future.Length
            this._Icon(g, id, cx, cy, s, off ? 0xB0B0B0 : (id = "Cancel") ? 0xC42B1C : (id = "Done") ? 0x107C10 : 0x303030)
        }
    }

    _Icon(g, id, x, y, s, color) {
        pen := Gdip.Pen(color, 1.6 * s), r := 7 * s
        if RegExMatch(id, "^Width(\d+)$", &m) {
            d := Min(4 + m[1] * 1.3, 15) * s
            return Gdip.FillEllipse(g, Gdip.Brush(0x303030), x - d / 2, y - d / 2, d, d)
        }
        if RegExMatch(id, "^Color(\d+)$", &m) {
            Gdip.FillRect(g, Gdip.Brush(Integer(m[1])), x - r, y - r, 2 * r, 2 * r)
            return Gdip.Rect(g, Gdip.Pen(0x909090, 1), x - r, y - r, 2 * r, 2 * r)
        }
        switch id {
            case "Rect":    return Gdip.Rect(g, pen, x - r, y - r * 0.8, 2 * r, r * 1.6)
            case "Round":   return Gdip.Round(g, pen, 0, x - r, y - r * 0.8, 2 * r, r * 1.6, 4 * s)
            case "Fill":    return (Gdip.FillRect(g, Gdip.Brush(color), x - r + 2 * s, y - r + 2 * s, 2 * r - 4 * s, 2 * r - 4 * s), Gdip.Rect(g, Gdip.Pen(color, s), x - r, y - r, 2 * r, 2 * r))
            case "Ellipse": return Gdip.Ellipse(g, pen, x - r, y - r * 0.8, 2 * r, r * 1.6)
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
    }
    static Edge => Settings.Get("PinBorder") ? 1 : 0

    ;--- the clipboard ------------------------------------------------------
    static FromClipboard() {
        shot := Picture.FromClipboard()
        if !IsObject(shot) {
            content := Trim(A_Clipboard, " `t`r`n")
            if (StrLen(content) < 260 && content ~= "i)\.(png|jpe?g|bmp|gif|tiff?|ico)$" && FileExist(content))
                shot := Picture.FromFile(content)
            if (!IsObject(shot) && content != "")
                shot := Pin.TextCard(content)
        }
        if !IsObject(shot)
            return (ToolTip(Words.Get("NothingToPin")), SetTimer(() => ExitApp(), -1800))
        MouseGetPos(&x, &y), work := Screenshot.MonitorAt(x, y, true)
        Pin.Show(shot, Max(Min(x, work.X + work.W - shot.W), work.X), Max(Min(y, work.Y + work.H - shot.H), work.Y))
    }

    ; A text as a picture; a color (#RRGGBB) with a square of it
    static TextCard(content) {
        MouseGetPos(&x, &y), s := Screenshot.MonitorAt(x, y).Scale, size := 14 * s, pad := Round(12 * s), swatch := 0
        if RegExMatch(content, "i)^#?([0-9a-f]{6})$", &m)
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
        SetTitleMatchMode(3)
        for hwnd in WinGetList(Pin.Title)
            PostMessage(Pin.Message, (what = "Close") ? 1 : 2, 0, , hwnd)
    }
    static OnTold(wParam, lParam, msg, hwnd) {
        if !Pin.Is(hwnd)
            return
        SetTimer((wParam = 1) ? () => ExitApp() : () => Pin.LetThrough(false), -1)
        return 0
    }

    static LetThrough(on) {
        Pin.Through := on, WinSetExStyle((on ? "+" : "-") "0x20", Pin.Gui)
        if on
            ToolTip(Words.Get("ThroughHint")), SetTimer(() => ToolTip(), -3500)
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
            case 0x43: GetKeyState("Ctrl") ? Pin.Shot.ToClipboard() : 0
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
        up := (wParam << 32 >> 48) > 0
        if (wParam & 8)                                                     ; MK_CONTROL
            Pin.Alpha := Min(Max(Pin.Alpha + (up ? 20 : -20), 55), 255), WinSetTransparent(Pin.Alpha, hwnd)
        else
            Pin.ZoomTo(Pin.Zoom * (up ? 1.1 : 1 / 1.1))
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
        m.Add(Words.Get("Menu.Copy") "`tCtrl+C", (*) => Pin.Shot.ToClipboard()), m.Add(Words.Get("Menu.Save") "`tCtrl+S", (*) => Screenshot.Save(Pin.Shot, Pin.Gui))
        m.Add(Words.Get("Menu.Read"), (*) => Pin.Read()), m.Add()
        m.Add(Words.Get("Menu.Original"), (*) => Pin.ZoomTo(1)), m.Add(Words.Get("Menu.Opacity"), sub)
        m.Add(Words.Get("Menu.Left") "`t1", (*) => Pin.Turn(3)), m.Add(Words.Get("Menu.Right") "`t2", (*) => Pin.Turn(1))
        m.Add(Words.Get("Menu.Mirror") "`t3", (*) => Pin.Turn(0, true)), m.Add(Words.Get("Menu.Flip") "`t4", (*) => Pin.Turn(2, true))
        m.Add(Words.Get("Menu.Through"), (*) => Pin.LetThrough(true)), m.Add()
        m.Add(Words.Get("Menu.Close") "`tEsc", (*) => ExitApp()), m.Add(Words.Get("Menu.CloseAll"), (*) => Pin.TellAll("Close"))
        SetTimer(() => m.Show(), -1)
        return 0
    }

    static Read() {                                                         ; the pin stays: a process of its own reads it
        WinGetPos(&x, &y, &w, &h, Pin.Gui.Hwnd), Pin.Shot.ToClipboard(), SplitPath(A_AhkPath, &exe)
        Run('"' A_AhkPath '"' (exe ~= "i)^AutoHotkey" ? "" : " /script") ' "' A_ScriptFullPath '" readclip')
    }
}

;===============================================================================
; Scroll.ahk - a long picture of something that scrolls (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Turns the wheel over the area, takes it again and again and puts the new rows below. How far it moved is found by the rows
; themselves (a checksum of each): rows seen only a few times vote for the distance. Rows that don't move (a heading or a status bar that
; stays) are left out at the top and kept once at the bottom. Ends when nothing moves any more, at Settings.ScrollMax rows, or with Stop / Esc.
;===============================================================================
class Scroll {
    static Area := "", Strips := [], Height := 0, Stopped := false, Edge := 24, Side := 8   ; columns not compared: at the right (a scroll bar moves otherwise) and at the left (a window's round corner)

    static Begin(area) {
        Scroll.Area := area := Scroll.WithoutFrame(area), Scroll.Border := Border(area), quit := (id) => (Scroll.Stopped := (id = "Cancel") ? "Cancel" : "Stop")
        Hotkey("Esc", (*) => Scroll.Stopped := "Stop", "On")
        Scroll.Bar := Toolbar(["|", "Stop", "Cancel"], 0, quit, Words.Get("Scrolling", 0, "")), Border.NotSeen(Scroll.Bar.Hwnd)
        Scroll.Place(), Sleep(150), Scroll.Run()
        Hotkey("Esc", "Off"), Scroll.Bar.Close(), Scroll.Border.Close()
        if (Scroll.Stopped = "Cancel")
            ExitApp()
        Screenshot.Shot := Scroll.Joined(), Scroll.Strips := []
        if Settings.Get("AutoSave")
            Screenshot.Shot.Save(Settings.NewFile(), Settings.Get("JpegQuality"))
        Screenshot.Finished(Screenshot.Shot.ToClipboard())
    }
    static Place() => Scroll.Bar.Place(Scroll.Area, Screenshot.MonitorAt(Scroll.Area.X + Scroll.Area.W - 1, Scroll.Area.Y + Scroll.Area.H - 1, true))

    ; An area that goes to the edge of its window, less the window's frame: that thin line lets what is behind it through and doesn't scroll
    static WithoutFrame(area) {
        window := Screenshot.WindowAt(area.X + area.W // 2, area.Y + area.H // 2), n := Ceil(Screenshot.MonitorAt(area.X, area.Y).Scale)
        if (!IsObject(window) || area.W < 50 || area.H < 50)
            return area
        left := area.X + (area.X = window.X ? n : 0), right := area.X + area.W, right -= (right = window.X + window.W) ? n : 0
        bottom := area.Y + area.H, bottom -= (bottom = window.Y + window.H) ? n : 0
        return {X: left, Y: area.Y, W: right - left, H: bottom - area.Y}
    }

    static Take() {
        area := Scroll.Area, dc := DllCall("GetDC", "Ptr", 0, "Ptr"), p := Picture(area.W, area.H).Copy(dc, area.X, area.Y)
        DllCall("ReleaseDC", "Ptr", 0, "Ptr", dc), DllCall("GdiFlush"), p.Rows := Scroll.Sums(p)
        return p
    }
    static Sums(p) {
        skip := Min(Round(Scroll.Side * Marks.Scale), p.W // 8), rows := [], rows.Length := p.H
        length := (Max(p.W - Round(Scroll.Edge * Marks.Scale), p.W // 2) - skip) * 4, bits := p.Bits + skip * 4, line := p.W * 4
        Loop p.H
            rows[A_Index] := DllCall("ntdll\RtlComputeCrc32", "UInt", 0, "Ptr", bits + (A_Index - 1) * line, "UInt", length, "UInt")
        return rows
    }
    static Same(a, b) {
        for sum in a.Rows
            if (sum != b.Rows[A_Index])
                return false
        return true
    }

    ; The area once it has stopped moving (smooth scrolling), at most 1.2 s
    static Settled(before) {
        Sleep(60), last := Scroll.Take(), start := A_TickCount, moved := !Scroll.Same(before, last)
        while (A_TickCount - start < 1200) {
            Sleep(moved ? 50 : 80), now := Scroll.Take()
            if (Scroll.Same(last, now) && (moved || A_TickCount - start > 400))
                return now
            moved := moved || !Scroll.Same(before, now), last := now
        }
        return last
    }

    static Run() {
        area := Scroll.Area, last := Scroll.Take(), Scroll.Strips := [{Shot: last, Y: 0, H: last.H}], Scroll.Height := last.H, notches := 1, still := 0
        MouseGetPos(&mouseX, &mouseY)
        while (!Scroll.Stopped && Scroll.Height < Settings.Get("ScrollMax")) {
            MouseMove(area.X + area.W // 2, area.Y + area.H // 2, 0), Click("WheelDown " notches), now := Scroll.Settled(last)
            if !IsObject(move := Scroll.Moved(last.Rows, now.Rows)) {       ; it can't tell: less at a time, then give up
                if (Scroll.Same(last, now) ? ++still >= 2 : notches = 1)
                    break
                if !Scroll.Same(last, now)
                    Click("WheelUp " notches), Scroll.Settled(now), notches := 1
                continue
            }
            still := 0, Scroll.Append(now, move), last := now
            Scroll.Bar.Label := Words.Get("Scrolling", Scroll.Height), Scroll.Place()
            notches := Min(Max(Floor(area.H * 0.55 / (move.By / notches)), 1), 10)
        }
        MouseMove(mouseX, mouseY, 0)
    }

    ; Pure function: rows before and after -> {By: how far it moved up, Bottom: rows at the bottom that stayed}, "" when it didn't or it can't tell
    static Moved(before, after) {
        n := before.Length, top := 0, bottom := 0
        while (top < n && before[top + 1] = after[top + 1])
            top++
        if (top = n)
            return ""
        while (before[n - bottom] = after[n - bottom])
            bottom++
        places := Map(), votes := Map()
        Loop n - top - bottom
            i := top + A_Index, sum := before[i], places.Has(sum) ? places[sum].Push(i) : places[sum] := [i]
        Loop n - top - bottom {
            i := top + A_Index
            if (places.Has(after[i]) && places[after[i]].Length <= 4)
                for place in places[after[i]]
                    if (place > i)
                        votes[place - i] := votes.Get(place - i, 0) + 1
        }
        best := 0, by := 0
        for distance, count in votes
            if (count > best)
                best := count, by := distance
        if !by
            return ""
        rows := n - top - bottom - by, same := 0                            ; the rows both have: nearly all must be the same (a blinking caret, a picture that moves)
        Loop rows
            same += before[top + A_Index + by] = after[top + A_Index]
        return (rows > 0 && same >= rows * 0.8) ? {By: by, Bottom: bottom} : ""
    }

    ; The rows that stayed at the bottom come off, then the new ones and those again
    static Append(shot, move) {
        cut := move.Bottom
        while (cut > 0 && Scroll.Strips.Length) {
            strip := Scroll.Strips[Scroll.Strips.Length], less := Min(cut, strip.H), strip.H -= less, cut -= less, Scroll.Height -= less
            if !strip.H
                Scroll.Strips.Pop()
        }
        rows := move.By + move.Bottom, part := Picture(shot.W, rows).Copy(shot.Dc, 0, shot.H - rows)   ; only what is needed is kept
        Scroll.Strips.Push({Shot: part, Y: 0, H: rows}), Scroll.Height += rows
    }

    static Joined() {
        long := Picture(Scroll.Area.W, Scroll.Height), y := 0
        for strip in Scroll.Strips
            long.Copy(strip.Shot.Dc, 0, strip.Y, 0, y, long.W, strip.H), y += strip.H
        return long
    }
}

; Thin lines around an area that is being scrolled or recorded: four windows, not seen in the pictures
class Border {
    __New(area, color := 0xE81123, n := 2) {
        this.Lines := []
        for line in [[area.X - n, area.Y - n, area.W + 2 * n, n], [area.X - n, area.Y + area.H, area.W + 2 * n, n], [area.X - n, area.Y, n, area.H], [area.X + area.W, area.Y, n, area.H]] {
            g := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale +E0x08000020", "ALTRun Screenshot Border"), g.BackColor := Format("{:06X}", color)
            DllCall("SetWindowPos", "Ptr", g.Hwnd, "Ptr", -1, "Int", line[1], "Int", line[2], "Int", line[3], "Int", line[4], "UInt", 0x50)
            Border.NotSeen(g.Hwnd), this.Lines.Push(g)
        }
    }
    static NotSeen(hwnd) => DllCall("SetWindowDisplayAffinity", "Ptr", hwnd, "UInt", 0x11)   ; WDA_EXCLUDEFROMCAPTURE (Windows 10 2004+)
    Close() {
        for g in this.Lines
            g.Destroy()
        this.Lines := []
    }
}

;===============================================================================
; Record.ahk - an area as a video (MP4, H.264) or a GIF, without sound (AutoHotkey v2)
;-------------------------------------------------------------------------------
; MP4: Media Foundation's sink writer (part of Windows, not of its N editions). GIF: Windows Imaging Component; at most 10 pictures a
; second, a picture like the one before only makes that one longer. The file is written while it records, under a name of its own.
;===============================================================================
class Record {
    static Area := "", Writer := "", File := "", Started := 0, Frames := 0, Shot := "", _tick := ""

    static Begin(area) {
        gif := Settings.Get("RecordFormat") = "gif", fps := Min(Max(Settings.Get("RecordFps"), 1), gif ? 10 : 30)
        area := {X: area.X, Y: area.Y, W: Max(area.W & ~1, 16), H: Max(area.H & ~1, 16)}   ; H.264 wants even sizes
        Record.Area := area, Record.File := Settings.NewFile(gif ? "gif" : "mp4"), Record.Shot := Picture(area.W, area.H)
        try Record.Writer := gif ? GifWriter(Record.File, area.W, area.H) : Mp4Writer(Record.File, area.W, area.H, fps)
        catch as e
            return (MsgBox(Words.Get("CantRecord", e.Message), "ALTRun", 48), ExitApp())
        Record.Border := Border(area), Record.Bar := Toolbar(["|", "Stop", "Cancel"], 0, (id) => Record.End(id = "Stop"), Words.Get("Recording", "0:00")), Border.NotSeen(Record.Bar.Hwnd)
        Record.Bar.Place(area, Screenshot.MonitorAt(area.X + area.W - 1, area.Y + area.H - 1, true))
        Record.Started := A_TickCount, Record.Frames := 0, SetTimer(Record._tick := () => Record.Tick(), 1000 // fps), Record.Tick()
    }

    static Tick() {
        static shown := ""
        if !IsObject(Record.Writer)
            return
        area := Record.Area, dc := DllCall("GetDC", "Ptr", 0, "Ptr"), Record.Shot.Copy(dc, area.X, area.Y), DllCall("ReleaseDC", "Ptr", 0, "Ptr", dc)
        if Settings.Get("RecordCursor")
            Screenshot.DrawCursor(Record.Shot.Dc, area.X, area.Y)
        DllCall("GdiFlush"), at := A_TickCount - Record.Started, Record.Writer.Add(Record.Shot, at), Record.Frames++
        if ((time := Format("{}:{:02}", at // 60000, Mod(at // 1000, 60))) != shown)
            shown := time, Record.Bar.Label := Words.Get("Recording", time), Record.Bar.Refresh()
    }

    static End(keep) {
        SetTimer(Record._tick, 0), writer := Record.Writer, Record.Writer := "", Record.Bar.Close(), Record.Border.Close()
        writer.Close(A_TickCount - Record.Started)
        if !keep
            return (Record._Delete(), ExitApp())
        Record.ToClipboard(Record.File), SplitPath(Record.File, &name), Screenshot.Taken := Record.Area
        Screenshot.Bar := Toolbar(["|", "Folder", "Cancel"], 0, (id) => ((id = "Folder") ? Run('explorer.exe /select,"' Record.File '"') : 0, ExitApp()), Words.Get("Recorded", name))
        Screenshot.PlaceBar(), Screenshot._until := A_TickCount + Settings.Get("BarSeconds") * 1000, SetTimer(Screenshot._watch := () => Screenshot.WatchBar(), 200)
    }
    static _Delete() {
        try FileDelete(Record.File)
    }

    static ToClipboard(path) {                                              ; the file, as Explorer copies it (CF_HDROP)
        size := 20 + (StrLen(path) + 2) * 2, memory := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", size, "Ptr"), p := DllCall("GlobalLock", "Ptr", memory, "Ptr")
        NumPut("UInt", 20, p), NumPut("UInt", 1, p, 16), StrPut(path, p + 20, "UTF-16"), DllCall("GlobalUnlock", "Ptr", memory)
        if DllCall("OpenClipboard", "Ptr", A_ScriptHwnd)
            DllCall("EmptyClipboard"), DllCall("SetClipboardData", "UInt", 15, "Ptr", memory), DllCall("CloseClipboard")
    }
}

Guid(text) {
    id := Buffer(16)
    if DllCall("ole32\CLSIDFromString", "Str", text, "Ptr", id)
        throw ValueError("not a GUID", , text)
    return id
}

class Mp4Writer {
    __New(file, w, h, fps) {
        if !DllCall("LoadLibraryW", "Str", "mfreadwrite", "Ptr") || !DllCall("LoadLibraryW", "Str", "mfplat", "Ptr")
            throw Error("Media Foundation")
        this.Scale := Min(1, 4096 / w, 2304 / h), this.InW := w, this.InH := h, w := Round(w * this.Scale) & ~1, h := Round(h * this.Scale) & ~1   ; the encoder's limits
        this.W := w, this.H := h, this.Small := (this.Scale < 1) ? Picture(w, h) : "", this.Step := 10000000 // fps
        DllCall("mfplat\MFStartup", "UInt", 0x20070, "UInt", 1, "HRESULT")
        DllCall("mfreadwrite\MFCreateSinkWriterFromURL", "WStr", file, "Ptr", 0, "Ptr", 0, "Ptr*", &writer := 0, "HRESULT"), this.Writer := writer
        out := this._Type(w, h, fps, "{34363248-0000-0010-8000-00AA00389B71}"), from := this._Type(w, h, fps, "{00000016-0000-0010-8000-00AA00389B71}")   ; H.264 from RGB32
        ComCall(21, out, "Ptr", Guid("{20332624-FB0D-4D9E-BD0D-CBF6786C102E}"), "UInt", Min(Max(w * h * fps // 8, 800000), 12000000))   ; MF_MT_AVG_BITRATE
        ComCall(21, from, "Ptr", Guid("{644B4E48-1E02-4516-B0EB-C01CA9D49AC6}"), "UInt", w * 4)   ; MF_MT_DEFAULT_STRIDE: the top row first
        ComCall(3, writer, "Ptr", out, "UInt*", &stream := 0), ComCall(4, writer, "UInt", stream, "Ptr", from, "Ptr", 0), ComCall(5, writer), this.Stream := stream
        ObjRelease(out), ObjRelease(from), this.Last := -1
    }
    _Type(w, h, fps, kind) {
        DllCall("mfplat\MFCreateMediaType", "Ptr*", &type := 0, "HRESULT")
        ComCall(24, type, "Ptr", Guid("{48EBA18E-F8C9-4687-BF11-0A74C9F96A8F}"), "Ptr", Guid("{73646976-0000-0010-8000-00AA00389B71}"))   ; major type: video
        ComCall(24, type, "Ptr", Guid("{F7E34C9A-42E8-4714-B74B-CB29D72C35E5}"), "Ptr", Guid(kind))
        ComCall(21, type, "Ptr", Guid("{E2724BB8-E676-4806-B4B2-A8D6EFB44CCD}"), "UInt", 2)   ; progressive
        for id, value in Map("{1652C33D-D6B2-4012-B834-72030849A37D}", w << 32 | h, "{C459A2E8-3D2C-4E44-B132-FEE5156C7BB0}", fps << 32 | 1, "{C6376A1E-8D0A-4027-BE45-6D9A0AD39BB6}", 1 << 32 | 1)
            ComCall(22, type, "Ptr", Guid(id), "Int64", value)              ; size, pictures a second, square pixels
        return type
    }
    Add(shot, ms) {
        if IsObject(this.Small)
            DllCall("SetStretchBltMode", "Ptr", this.Small.Dc, "Int", 4), DllCall("StretchBlt", "Ptr", this.Small.Dc, "Int", 0, "Int", 0, "Int", this.W, "Int", this.H, "Ptr", shot.Dc, "Int", 0, "Int", 0, "Int", shot.W, "Int", shot.H, "UInt", 0xCC0020), DllCall("GdiFlush"), shot := this.Small
        size := this.W * this.H * 4, at := Max(ms * 10000, this.Last + 1)
        DllCall("mfplat\MFCreateMemoryBuffer", "UInt", size, "Ptr*", &memory := 0, "HRESULT")
        ComCall(3, memory, "Ptr*", &p := 0, "Ptr", 0, "Ptr", 0), DllCall("RtlMoveMemory", "Ptr", p, "Ptr", shot.Bits, "UPtr", size), ComCall(4, memory), ComCall(6, memory, "UInt", size)
        DllCall("mfplat\MFCreateSample", "Ptr*", &sample := 0, "HRESULT")
        ComCall(42, sample, "Ptr", memory), ComCall(36, sample, "Int64", at), ComCall(38, sample, "Int64", this.Step), ComCall(6, this.Writer, "UInt", this.Stream, "Ptr", sample)
        ObjRelease(sample), ObjRelease(memory), this.Last := at
    }
    Close(ms) {
        if (this.Last >= 0)
            ComCall(11, this.Writer)
        ObjRelease(this.Writer), DllCall("mfplat\MFShutdown")
    }
}

class GifWriter {
    __New(file, w, h) {
        this.W := w, this.H := h, this.Factory := ComObject("{CACAF262-9370-4615-A13B-9F5539DA4C0A}", "{EC5EC8A9-C395-4314-9C77-54D7A935FF70}")
        ComCall(14, this.Factory, "Ptr*", &stream := 0), ComCall(15, stream, "WStr", file, "UInt", 0x40000000), this.Stream := stream   ; for writing
        ComCall(8, this.Factory, "Ptr", Guid("{1F8A5601-7D4D-4CBD-9C82-1BC8D4EEB9A5}"), "Ptr", 0, "Ptr*", &encoder := 0), this.Encoder := encoder
        ComCall(3, encoder, "Ptr", stream, "Int", 2)
        ComCall(12, encoder, "Ptr*", &meta := 0)
        this._Set(meta, "/appext/application", "NETSCAPE2.0"), this._Set(meta, "/appext/data", Chr(3) Chr(1) Chr(0) Chr(0) Chr(0), 5), ObjRelease(meta)   ; again and again
        this.Held := "", this.HeldAt := 0, this.Sum := ""
    }
    _Set(meta, name, bytes, count := 0) {                                   ; a list of bytes (VT_UI1 | VT_VECTOR), or a number (VT_UI2)
        value := Buffer(24, 0)
        if IsInteger(bytes) && !count
            NumPut("UShort", 18, value), NumPut("UShort", bytes, value, 8)
        else {
            count := count ? count : StrLen(bytes), data := Buffer(count, 0)
            if (count = 5)
                NumPut("UChar", 3, "UChar", 1, data)
            else
                StrPut(bytes, data, count, "CP0")
            NumPut("UShort", 0x1011, value), NumPut("UInt", count, value, 8), NumPut("Ptr", data.Ptr, value, 16)
        }
        ComCall(7, meta, "WStr", name, "Ptr", value)
    }

    ; A picture is written once the next different one comes: only then is it known how long it was there
    Add(shot, ms) {
        sum := DllCall("ntdll\RtlComputeCrc32", "UInt", 0, "Ptr", shot.Bits, "UInt", shot.W * shot.H * 4, "UInt")
        if (sum = this.Sum)
            return
        if IsObject(this.Held)
            this._Write(this.Held, ms - this.HeldAt)
        else
            this.Held := Picture(this.W, this.H)
        this.Held.Copy(shot.Dc), DllCall("GdiFlush"), this.HeldAt := ms, this.Sum := sum
    }
    _Write(shot, ms) {
        ComCall(10, this.Encoder, "Ptr*", &frame := 0, "Ptr*", &options := 0), ComCall(3, frame, "Ptr", options), ComCall(4, frame, "UInt", this.W, "UInt", this.H)
        indexed := Guid("{6FDDC324-4E03-4BFE-B185-3D77768DC904}"), ComCall(6, frame, "Ptr", indexed)
        ComCall(20, this.Factory, "UInt", this.W, "UInt", this.H, "Ptr", Guid("{6FDDC324-4E03-4BFE-B185-3D77768DC90E}"), "UInt", this.W * 4, "UInt", this.W * this.H * 4, "Ptr", shot.Bits, "Ptr*", &source := 0)
        ComCall(9, this.Factory, "Ptr*", &palette := 0), ComCall(5, palette, "Ptr", source, "UInt", 256, "Int", 0)
        ComCall(10, this.Factory, "Ptr*", &converter := 0), ComCall(8, converter, "Ptr", source, "Ptr", Guid("{6FDDC324-4E03-4BFE-B185-3D77768DC904}"), "Int", 0, "Ptr", palette, "Double", 0, "Int", 0)
        ComCall(8, frame, "Ptr", palette), ComCall(13, frame, "Ptr*", &meta := 0), this._Set(meta, "/grctlext/Delay", Min(Max(Round(ms / 10), 2), 65000))
        ComCall(11, frame, "Ptr", converter, "Ptr", 0), ComCall(12, frame)
        for object in [meta, converter, palette, source, options, frame]
            object ? ObjRelease(object) : 0
    }
    Close(ms) {
        if IsObject(this.Held)
            this._Write(this.Held, Max(ms - this.HeldAt, 100)), ComCall(11, this.Encoder)
        ObjRelease(this.Encoder), ObjRelease(this.Stream)
    }
}

;===============================================================================
; Reader.ahk - the text in a picture, onto the clipboard (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Windows' own text recognition (offline; needs a language pack with it), through PowerShell. With OCR.ahk of the script library in the
; Scripts folder (Settings.OcrScript) that is used instead: it can read online too, with the user's key.
;===============================================================================
class Reader {
    static Read(shot, area) {
        base := A_Temp "\altrun-shot-" DllCall("GetCurrentProcessId"), image := base ".png", answer := base ".txt"
        Reader.DeleteAtEnd(image, answer)
        shot.Save(image), x := area.X + area.W // 2, y := area.Y + area.H // 2, ToolTip(Words.Get("Reading"), x, y)
        found := Reader.UsesScript() ? Reader._Script(image, answer) : Reader._Windows(image, answer)
        if (SubStr(found, 1, 7) = "ERROR: ")
            message := Words.Get("ReadFailed", SubStr(found, 8))
        else if (found = "")
            message := Words.Get("NoText")
        else
            A_Clipboard := found, message := Words.Get("TextCopied", StrLen(found)) "`n" (StrLen(found) > 200 ? SubStr(found, 1, 200) "..." : found)
        ToolTip(message, x, y), SetTimer(() => ExitApp(), -3000)
    }
    static UsesScript() => Settings.Get("OcrScript") != "" && FileExist(Settings.Get("OcrScript")) != ""

    ; OCR.ahk copies the text itself and says how it went
    static _Script(image, answer) {
        EnvSet("ALTRUN_OCR_IMAGE", image), A_Clipboard := "", SplitPath(A_AhkPath, &exe)
        try RunWait(A_ComSpec ' /c ""' A_AhkPath '"' (exe ~= "i)^AutoHotkey" ? "" : " /script") ' "' Settings.Get("OcrScript") '" > "' answer '""', , "Hide")
        return A_Clipboard
    }

    static _Windows(image, answer, places := false) {
        static pid := 0
        script := "", Reader._pidOf := () => pid
        for name, value in Map("Image", image, "Out", answer, "Lang", EnvGet("ALTRUN_OCR_LANG"))
            script .= "$" name " = '" StrReplace(value, "'", "''") "'`n"
        try RunWait("powershell.exe -NoProfile -NonInteractive -EncodedCommand " Reader._Base64(script Reader._Engine(places)), , "Hide", &pid)
        pid := 0
        found := ""
        try found := FileRead(answer, "UTF-8")
        return (SubStr(found, 1, 3) = "OK:") ? SubStr(found, 4) : (found = "") ? "ERROR: PowerShell" : found
    }

    ; The picture and what was read don't stay behind when this program ends while Windows is still reading them
    static _pidOf := () => 0
    static DeleteAtEnd(files*) {
        static done := false
        if !done
            done := true, OnExit((*) => ((reading := Reader._pidOf.Call()) ? (ProcessClose(reading), ProcessWaitClose(reading, 1)) : 0, Reader.Delete(files*)))
    }
    static Delete(files*) {
        for path in files
            try FileDelete(path)
    }

    static _Base64(text) {
        size := StrPut(text, "UTF-16")                   ; bytes, with the terminating zero
        data := Buffer(size)
        StrPut(text, data, "UTF-16")
        flags := 0x40000001                              ; CRYPT_STRING_BASE64 | CRYPT_STRING_NOCRLF
        chars := 0
        DllCall("crypt32\CryptBinaryToStringW", "Ptr", data, "UInt", size - 2, "UInt", flags, "Ptr", 0, "UInt*", &chars)
        out := Buffer(chars * 2)
        DllCall("crypt32\CryptBinaryToStringW", "Ptr", data, "UInt", size - 2, "UInt", flags, "Ptr", out, "UInt*", &chars)
        return StrGet(out, "UTF-16")
    }

    static _Engine(places := false) {
        engine := "
(
$ErrorActionPreference = 'Stop'
# .NET error messages follow the OS UI culture (Chinese here). Force English so
# errors written to stdout survive ALTRun's GBK fallback without mojibake.
[System.Threading.Thread]::CurrentThread.CurrentUICulture = 'en-US'
try {
  Add-Type -AssemblyName System.Runtime.WindowsRuntime
  $tick = [char]96
  $asyncName = 'IAsyncOperation' + $tick + '1'
  $asTask = @([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq $asyncName
  })[0]
  function Await($op, [type]$resultType) {
    $m = $asTask.MakeGenericMethod($resultType)
    $t = $m.Invoke($null, @($op))
    $t.Wait(-1) | Out-Null
    $t.Result
  }
  [Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType=WindowsRuntime] | Out-Null
  [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime] | Out-Null
  [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime] | Out-Null
  [Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime] | Out-Null

  $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Image)) ([Windows.Storage.StorageFile])
  $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
  $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
  $soft = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])

  $ocr = $null
  if ($Lang) {
    try {
      $language = [Windows.Globalization.Language]::new($Lang)
      $ocr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($language)
    } catch { }
  }
  if ($null -eq $ocr) {
    $ocr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
  }
  if ($null -eq $ocr) {
    throw 'No OCR language pack is installed for the current user languages.'
  }
  $result = Await ($ocr.RecognizeAsync($soft)) ([Windows.Media.Ocr.OcrResult])
  $text = ($result.Lines | ForEach-Object { $_.Text }) -join [Environment]::NewLine
  $cjk = '[　-〿㐀-䶿一-鿿豈-﫿＀-￯]'
  $text = [regex]::Replace($text, '(?<=' + $cjk + ')\s+(?=' + $cjk + ')', '')
  [System.IO.File]::WriteAllText($Out, 'OK:' + $text, [System.Text.UTF8Encoding]::new($false))
} catch {
  [System.IO.File]::WriteAllText($Out, 'ERROR: ' + $_.Exception.Message, [System.Text.UTF8Encoding]::new($false))
  exit 1
}
)"
        ; a line for each word instead of the text: line number, x, y, w, h, the word, with tabs between
        return !places ? engine : RegExReplace(engine, "s)\$text = \(.*?(?=\s*\[System\.IO\.File\]::WriteAllText\(\$Out, 'OK:')", "$$n = 0; $$tab = [char]9; $$text = (@(foreach ($$line in $$result.Lines) { $$n++; foreach ($$w in $$line.Words) { $$r = $$w.BoundingRect; @($$n, [int]$$r.X, [int]$$r.Y, [int]$$r.Width, [int]$$r.Height, $$w.Text) -join $$tab } }) -join [Environment]::NewLine)")
    }

    ;--- what shouldn't be seen ---------------------------------------------
    ; The places of e-mail addresses and phone numbers in a picture -> [{X, Y, W, H}...]; "" when it could not be read
    static Private(shot) {
        base := A_Temp "\altrun-shot-" DllCall("GetCurrentProcessId"), image := base ".png", answer := base ".txt", Reader.DeleteAtEnd(image, answer), shot.Save(image)
        found := Reader._Windows(image, answer, true), Reader.Delete(image, answer)
        return (SubStr(found, 1, 7) = "ERROR: ") ? "" : Reader.PrivateIn(found)
    }

    ; Pure function: the words of a picture (a line each: line number, x, y, w, h, the word) -> the places
    static PrivateIn(rows) {
        lines := Map(), places := []
        Loop Parse, rows, "`n", "`r" {
            f := StrSplit(A_LoopField, "`t")
            if (f.Length >= 6)
                lines.Has(n := Integer(f[1])) ? lines[n].Push(f) : lines[n] := [f]
        }
        for , words_ in lines {
            text := "", at := []                                            ; the line, and which word each character is from
            for word in words_ {
                index := A_Index
                Loop StrLen(word[6]) + 1
                    at.Push(index)
                text .= word[6] " "
            }
            for pattern in ["i)[\w.+-]+ ?@ ?[\w-]+(?: ?\. ?[\w-]+)+", "(?<![\d.])\+?\(?\d[\d ()-]{6,}\d(?![\d.])"] {
                pos := 1
                while (pos := RegExMatch(text, pattern, &m, pos)) {
                    if (A_Index > 200)
                        break
                    if (InStr(m[0], "@") || Reader.IsPhone(m[0])) {
                        left := top := 1 << 30, right := bottom := 0
                        Loop at[pos + StrLen(RTrim(m[0])) - 1] - at[pos] + 1
                            w := words_[at[pos] + A_Index - 1], left := Min(left, w[2]), top := Min(top, w[3]), right := Max(right, w[2] + w[4]), bottom := Max(bottom, w[3] + w[5])
                        places.Push({X: left, Y: top, W: right - left, H: bottom - top})
                    }
                    pos += Max(m.Len, 1)
                }
            }
            for word in words_ {                                            ; numbers beside each other: each on its own
                x := word[2], y := word[3], known := !Reader.IsPhone(word[6])
                for place in places
                    known := known || x >= place.X && x < place.X + place.W && y >= place.Y - 2 && y < place.Y + place.H
                if !known
                    places.Push({X: Integer(x), Y: Integer(y), W: Integer(word[4]), H: Integer(word[5])})
            }
        }
        return places
    }

    ; A phone number as they are written: +65 9123 4567, 9123 4567, 138 0000 0000, (555) 123-4567, 010-1234 5678; not other numbers side by
    ; side (300 600 900 on a drawing) and not a date (2027-01-15)
    static IsPhone(text) {
        text := Trim(text), digits := StrLen(RegExReplace(text, "\D"))
        return (digits >= 8 && digits <= 15) && (SubStr(text, 1, 1) = "+"
            || text ~= "^([3689]\d{3}[ -]?\d{4}|1[3-9]\d[ -]?\d{4}[ -]?\d{4}|\(?[2-9]\d\d\)?[ -]\d{3}-\d{4}|\(?0\d{1,3}\)?[ -]?\d{3,4}[ -]?\d{4})$")
    }
}


try FileAppend("path " A_ScriptFullPath " | line " A_LineFile " | compiled " (IsSet(A_IsCompiled) ? A_IsCompiled : "-") " | dir " A_ScriptDir "`n", EnvGet("ALTRUN_SHOT_LOG"))
if true
    Screenshot.Main(A_Args.Length ? A_Args[1] : "")

class Settings {
    static Defaults := Map("AfterChoosing", "adjust", "Detect", "window", "Snap", 1, "Middle", "pin", "Magnifier", 1, "Dim", 45, "OutlineColor", 0x0078D7, "OutlineWidth", 2, "Cursor", 0, "Delay", 3
        , "BarSeconds", 5, "HidePrivate", 0, "PasteAfter", 0, "PinAfter", 0, "AutoSave", 0, "CopyFile", 0, "Folder", "", "FileName", "screenshot_{yyyyMMdd}_{HHmmss}", "Format", "png", "JpegQuality", 90
        , "PinOpacity", 100, "PinBorder", 1, "ScrollMax", 20000, "RecordFormat", "mp4", "RecordFps", 15, "RecordCursor", 1, "StateFile", "", "OcrScript", "", "Font", "Segoe UI")
    static _values := ""

    static Get(name) {
        if !IsObject(Settings._values) {
            Settings._values := Settings.Defaults.Clone()
            Loop Parse, EnvGet("ALTRUN_SHOT"), "`n", "`r"
                if ((at := InStr(A_LoopField, "=")) && Settings.Defaults.Has(key := SubStr(A_LoopField, 1, at - 1))) {
                    value := SubStr(A_LoopField, at + 1)
                    Settings._values[key] := (IsInteger(Settings.Defaults[key]) && IsInteger(value)) ? Integer(value) : value
                }
        }
        return Settings._values[name]
    }

    ; What is remembered from one screenshot to the next (tool color and width, the last area)
    static Recall(name, default := "") {
        value := default
        try value := IniRead(Settings.Get("StateFile"), "Screenshot", name, default)
        return value
    }
    static Remember(name, value) {
        if (Settings.Get("StateFile") != "")
            try IniWrite(value, Settings.Get("StateFile"), "Screenshot", name)
    }

    static Folder() {
        dir := RTrim(Settings.Get("Folder"), "\")
        if (dir ~= "^([A-Za-z]:|\\\\)") {                                      ; made when it is first needed; a drive that isn't there: the Pictures folder
            try DirCreate(dir)
            if DirExist(dir)
                return dir
        }
        dir := A_MyDocuments
        try dir := RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders", "My Pictures")
        size := DllCall("ExpandEnvironmentStringsW", "Str", dir, "Ptr", 0, "UInt", 0), full := Buffer(size * 2)
        DllCall("ExpandEnvironmentStringsW", "Str", dir, "Ptr", full, "UInt", size), dir := StrGet(full) "\Screenshots"
        try DirCreate(dir)
        return DirExist(dir) ? dir : A_MyDocuments
    }

    ; A name (Settings.FileName) that isn't taken yet; window: the title of the window that was taken
    static Window := ""
    static NewFile(ext := "", shot := "") {
        ext := (ext = "") ? Settings.Get("Format") : ext, shot := IsObject(shot) ? shot : Screenshot.Shot
        start := Settings.Folder() "\" Settings.NameOf(Settings.Get("FileName"), Settings.Window, IsObject(shot) ? shot.W "x" shot.H : ""), file := start "." ext
        while FileExist(file)
            file := start "_" (A_Index + 1) "." ext
        return file
    }

    ; Pure function: {window}, {size}, {date}, {time}, and dates and times as in {yyyy-MM-dd}; anything else in braces stays as it is. What a file name
    ; can't have becomes "-"; time: YYYYMMDDHH24MISS, "" = now
    static NameOf(pattern, window := "", size := "", time := "") {
        name := "", pos := 1
        while RegExMatch(pattern, "\{([^{}]*)\}", &m, pos) {
            name .= SubStr(pattern, pos, m.Pos - pos), pos := m.Pos + m.Len
            name .= (m[1] = "window") ? SubStr(window, 1, 60) : (m[1] = "size") ? size : (m[1] = "date") ? FormatTime(time, "yyyy-MM-dd") : (m[1] = "time") ? FormatTime(time, "HH-mm-ss") : RegExMatch(m[1], "^[yMdHhmst\W_]*[yMdHhmst][yMdHhmst\W_]*$") ? FormatTime(time, m[1]) : m[0]
        }
        name := Trim(RegExReplace(name SubStr(pattern, pos), '[\\/:*?"<>|\x00-\x1f]+', "-"), " .-_")
        return (name = "") ? "screenshot" : RTrim(SubStr(name, 1, 150), " .")
    }
}

; The texts, in ALTRun's language
class Words {
    static _texts := "", Font := "Microsoft YaHei UI"
    static Get(key, args*) {
        if !IsObject(Words._texts) {
            Words._texts := Map()
            Loop Parse, EnvGet("ALTRUN_SHOT_TEXT"), "`n", "`r"
                if (at := InStr(A_LoopField, "="))
                    Words._texts[SubStr(A_LoopField, 1, at - 1)] := StrReplace(SubStr(A_LoopField, at + 1), "\n", "`n")
        }
        result := Words._texts.Has(key) ? Words._texts[key] : key
        for value in args
            result := StrReplace(result, "{" A_Index "}", value)
        return result
    }
    static Tip(id) => RegExMatch(id, "^(Width|Color)(\d+)$", &m) ? Words.Get("Tip." m[1]) : Words.Get("Tip." id)
}

class Screenshot {
    static CapturingTitle := "ALTRunScreenshot.Capturing", Log := EnvGet("ALTRUN_SHOT_LOG"), DragPx := 4
    static X := 0, Y := 0, W := 0, H := 0, Screen := "", Dim := ""         ; all monitors: their place, the picture, the same darkened
    static Overlay := "", Windows := [], Inner := Map(), Level := 0, Hover := "", Mouse := {X: 0, Y: 0}, Painted := [], Before := 0
    static Free := false, Lasso := [], Start := "", Area := "", Adjusting := false, Grab := "", Then := "", Bar := "", Shot := "", Editor := ""

    static Main(mode) {
        Words.Font := Settings.Get("Font")
        try DllCall("SetThreadDpiAwarenessContext", "Ptr", -4, "Ptr")      ; screen pixels on every monitor, whatever its scale (Windows 10 1703+)
        CoordMode("Mouse", "Screen"), CoordMode("ToolTip", "Screen"), Persistent(), OnError((e, *) => (Screenshot.Fail(e), 1))
        switch mode {
            case "clip":   return Pin.FromClipboard()
            case "readclip":
                MouseGetPos(&x, &y), shot := Picture.FromClipboard()
                return IsObject(shot) ? Reader.Read(shot, {X: x, Y: y, W: 1, H: 1}) : ExitApp()
            case "folder": return (Run(Settings.Folder()), ExitApp())
            case "unpin":  return (Pin.TellAll("Close"), ExitApp())
            case "unlock": return (Pin.TellAll("Unlock"), ExitApp())
        }
        Screenshot.EndOthers(), WinSetTitle(Screenshot.CapturingTitle, A_ScriptHwnd)
        if (mode = "delay")
            Screenshot.Wait(Settings.Get("Delay"))
        Screenshot.Before := DllCall("GetForegroundWindow", "Ptr")
        Screenshot.Capture(), Screenshot.Then := Map("scroll", "Scroll", "record", "Record", "ocr", "Ocr", "pin", "Pin", "save", "Save").Get(mode, "")
        Screenshot.Free := mode = "free"
        if (mode = "screen") {
            MouseGetPos(&x, &y)
            return Screenshot.TakeHidden(Screenshot.MonitorAt(x, y))
        }
        Screenshot.Windows := Screenshot.ListWindows()
        Screenshot.ShowOverlay(), Screenshot.Note("overlay shown")
        if (mode = "last" && IsObject(area := Screenshot.LastArea()))
            Screenshot.Chosen(area)
    }

    ; A run still covering the screen (it may hang: ended, not asked), and the bar of an earlier picture
    static EndOthers() {
        DetectHiddenWindows(true), SetTitleMatchMode(3)
        for title in [Screenshot.CapturingTitle " ahk_class AutoHotkey", "ALTRun Screenshot Bar"]
            for hwnd in WinGetList(title)
                if (hwnd != A_ScriptHwnd)
                    try ProcessClose(pid := WinGetPID(hwnd)), ProcessWaitClose(pid, 1)
        DetectHiddenWindows(false)
    }

    static Fail(e) {
        if IsObject(Screenshot.Overlay)
            try Screenshot.Overlay.Destroy()
        MsgBox(Words.Get("Failed", e.Message " (" RegExReplace(e.File, ".*\\") " " e.Line ")"), "ALTRun", 48)
        ExitApp(1)
    }

    ; For measuring: ms since this process was started, a line in the file ALTRUN_SHOT_LOG
    static Note(what) {
        if (Screenshot.Log = "")
            return
        created := 0, now := 0, a := 0, b := 0, c := 0
        DllCall("GetProcessTimes", "Ptr", -1, "Int64*", &created, "Int64*", &a, "Int64*", &b, "Int64*", &c), DllCall("GetSystemTimeAsFileTime", "Int64*", &now)
        try FileAppend(Round((now - created) / 10000) " ms " what "`n", Screenshot.Log, "UTF-8")
    }

    static Wait(seconds) {
        g := Gui("-Caption +ToolWindow +AlwaysOnTop +Border +E0x08000020"), g.BackColor := "202020", g.SetFont("s26 cWhite", "Segoe UI")
        count := g.AddText("w90 h52 Center", seconds), g.Show("NoActivate y60"), WinSetTransparent(210, g)
        Hotkey("Esc", (*) => ExitApp(), "On")
        Loop seconds
            count.Text := seconds + 1 - A_Index, Sleep(1000)
        Hotkey("Esc", "Off"), g.Destroy()
        try DllCall("dwmapi\DwmFlush")
    }

    ;---------------------------------------------------------------------------
    ; The picture of the screen, the windows on it
    ;---------------------------------------------------------------------------
    static Capture() {
        metric := (n) => DllCall("GetSystemMetrics", "Int", n)
        Screenshot.X := metric(76), Screenshot.Y := metric(77), Screenshot.W := metric(78), Screenshot.H := metric(79)
        try DllCall("dwmapi\DwmFlush")                                      ; ALTRun's search window, just hidden, is gone from the screen
        dc := DllCall("GetDC", "Ptr", 0, "Ptr"), Screenshot.Screen := Picture(Screenshot.W, Screenshot.H).Copy(dc, Screenshot.X, Screenshot.Y)
        DllCall("ReleaseDC", "Ptr", 0, "Ptr", dc), Screenshot.Note("captured")
        if Settings.Get("Cursor")
            Screenshot.DrawCursor(Screenshot.Screen.Dc, Screenshot.X, Screenshot.Y)
        Marks.Source := Screenshot.Screen, Marks.Font := Words.Font
    }

    ; The mouse pointer onto a picture whose top left corner is at left, top on the screen
    static DrawCursor(dc, left, top) {
        info := Buffer(24, 0), NumPut("UInt", 24, info)                     ; CURSORINFO
        if (!DllCall("GetCursorInfo", "Ptr", info) || !(NumGet(info, 4, "UInt") & 1))
            return
        icon := Buffer(32, 0), cursor := NumGet(info, 8, "Ptr")
        if !DllCall("GetIconInfo", "Ptr", cursor, "Ptr", icon)
            return
        DllCall("DrawIconEx", "Ptr", dc, "Int", NumGet(info, 16, "Int") - left - NumGet(icon, 4, "UInt"), "Int", NumGet(info, 20, "Int") - top - NumGet(icon, 8, "UInt")
            , "Ptr", cursor, "Int", 0, "Int", 0, "UInt", 0, "Ptr", 0, "UInt", 3)
        for at in [16, 24]
            if (bitmap := NumGet(icon, at, "Ptr"))
                DllCall("DeleteObject", "Ptr", bitmap)
    }

    ; The windows a click can take, front to back: visible, not minimized, not cloaked (other virtual desktops), not click-through
    static ListWindows() {
        windows := []
        for hwnd in WinGetList() {
            try {
                if (WinGetMinMax(hwnd) = -1 || (WinGetExStyle(hwnd) & 0x20) || WinGetClass(hwnd) ~= "^(Progman|WorkerW)$")
                    continue
                cloaked := 0, DllCall("dwmapi\DwmGetWindowAttribute", "Ptr", hwnd, "UInt", 14, "UInt*", &cloaked, "UInt", 4)
                if (!cloaked && IsObject(area := Screenshot.FrameOf(hwnd)))
                    area.Hwnd := hwnd, windows.Push(area)
            }
        }
        return windows
    }
    static FrameOf(hwnd, inner := false) {                                  ; what is seen of it, without the invisible borders
        rect := Buffer(16)
        if (inner || DllCall("dwmapi\DwmGetWindowAttribute", "Ptr", hwnd, "UInt", 9, "Ptr", rect, "UInt", 16))
            DllCall("GetWindowRect", "Ptr", hwnd, "Ptr", rect)
        return Screenshot.Inside(NumGet(rect, 0, "Int"), NumGet(rect, 4, "Int"), NumGet(rect, 8, "Int"), NumGet(rect, 12, "Int"), 8)
    }

    ; The part of a rectangle (screen coordinates) on the screen -> {X, Y, W, H}, "" when less than this many pixels of it are
    static Inside(left, top, right, bottom, least := 1) {
        left := Max(left, Screenshot.X), top := Max(top, Screenshot.Y), right := Min(right, Screenshot.X + Screenshot.W), bottom := Min(bottom, Screenshot.Y + Screenshot.H)
        return (right - left >= least && bottom - top >= least) ? {X: left, Y: top, W: right - left, H: bottom - top} : ""
    }

    static MonitorAt(x, y, work := false) {
        monitor := DllCall("MonitorFromPoint", "Int64", (y << 32) | (x & 0xFFFFFFFF), "UInt", 2, "Ptr")
        info := Buffer(40, 0), NumPut("UInt", 40, info), DllCall("GetMonitorInfoW", "Ptr", monitor, "Ptr", info)
        at := work ? 20 : 4, dpi := 96
        try DllCall("shcore\GetDpiForMonitor", "Ptr", monitor, "Int", 0, "UInt*", &dpi, "UInt*", &dpiY := 0)
        left := NumGet(info, at, "Int"), top := NumGet(info, at + 4, "Int")
        return {X: left, Y: top, W: NumGet(info, at + 8, "Int") - left, H: NumGet(info, at + 12, "Int") - top, Scale: dpi / 96}
    }

    ; The window or control at a point (Settings.Detect): from the outside in the monitor, the window, with "controls" its controls there
    ; from large to small. Level 0 is the innermost, the wheel goes from there. With "off" nothing: an empty area
    static TargetAt(x, y) {
        if (Settings.Get("Detect") = "off")
            return {X: x, Y: y, W: 0, H: 0}
        there := (a) => x >= a.X && x < a.X + a.W && y >= a.Y && y < a.Y + a.H
        for area in Screenshot.Windows
            if there(area) {
                chain := [Screenshot.MonitorAt(x, y), area]
                for control in Screenshot.InnerOf(area)
                    if (there(control) && control.W * control.H < chain[chain.Length].W * chain[chain.Length].H)
                        chain.Push(control)
                Screenshot.Level := Min(Max(Screenshot.Level, 1 - chain.Length), 0)
                return chain[chain.Length + Screenshot.Level]
            }
        Screenshot.Level := 0
        return Screenshot.MonitorAt(x, y)
    }
    static InnerOf(window) {                                                ; its controls, found once; none without "controls"
        if !Screenshot.Inner.Has(window.Hwnd)
            Screenshot.Inner[window.Hwnd] := (Settings.Get("Detect") = "controls") ? Screenshot.ControlsOf(window) : []
        return Screenshot.Inner[window.Hwnd]
    }
    static ControlsOf(window) {                                             ; the larger ones first
        controls := [], order := ""
        try for hwnd in WinGetControlsHwnd(window.Hwnd)
            if (DllCall("IsWindowVisible", "Ptr", hwnd) && IsObject(area := Screenshot.FrameOf(hwnd, true)))
                controls.Push(area), order .= area.W * area.H "|" controls.Length "`n"
        sorted := []
        Loop Parse, Sort(RTrim(order, "`n"), "N R"), "`n"
            if (A_LoopField != "")
                sorted.Push(controls[StrSplit(A_LoopField, "|")[2]])
        return sorted
    }

    ;--- edges the outline goes to by itself while it is dragged (Settings.Snap; not with Alt held) ---
    ; The edge of a window, a control ("controls") or a monitor near a line of the outline, else the line as it is. at: where it is, before
    ; this pixel; other: where the mouse is along it; across: an x (a vertical line), else a y. An edge hidden by another window doesn't count
    static SnapTo(at, other, across) {
        near := Round(8 * Screenshot.MonitorAt(across ? at : other, across ? other : at).Scale), best := at, gap := near + 1
        top := (from) => Screenshot.WindowAt(across ? from : other, across ? other : from)
        try_(area, seen) {
            low := across ? area.X : area.Y, high := low + (across ? area.W : area.H), start := across ? area.Y : area.X, end := start + (across ? area.H : area.W)
            if (other < start - near || other >= end + near)
                return
            for edge in [low, high]
                if (Abs(edge - at) < gap && (!seen || Screenshot.IsSeen(area, edge = low ? low : high - 1, Min(Max(other, start), end - 1), across)))
                    gap := Abs(edge - at), best := edge
        }
        for area in Screenshot.Windows
            try_(area, true)
        for window in [top(at), top(at - 1)]
            if IsObject(window)
                for control in Screenshot.InnerOf(window)
                    try_(control, false)
        try_(Screenshot.MonitorAt(across ? at : other, across ? other : at), false)
        return best
    }
    static WindowAt(x, y) {
        for area in Screenshot.Windows
            if (x >= area.X && x < area.X + area.W && y >= area.Y && y < area.Y + area.H)
                return area
        return ""
    }
    static IsSeen(window, at, other, across) => IsObject(front := Screenshot.WindowAt(across ? at : other, across ? other : at)) && front.Hwnd = window.Hwnd
    static Snaps => Settings.Get("Snap") && !GetKeyState("Alt")

    ; The area from where the mouse went down to where it is, both pixels in it
    static Drawn(start, x, y) {
        left := Min(start.X, x), right := Max(start.X, x) + 1, top := Min(start.Y, y), bottom := Max(start.Y, y) + 1
        if Screenshot.Snaps {
            fromLeft := start.X <= x, fromTop := start.Y <= y
            l := Screenshot.SnapTo(left, fromLeft ? start.Y : y, true), r := Screenshot.SnapTo(right, fromLeft ? y : start.Y, true)
            t := Screenshot.SnapTo(top, fromTop ? start.X : x, false), b := Screenshot.SnapTo(bottom, fromTop ? x : start.X, false)
            if (r > l)
                left := l, right := r
            if (b > t)
                top := t, bottom := b
        }
        return {X: left, Y: top, W: right - left, H: bottom - top}
    }

    ; The area whose edge or corner is dragged: the edges that move
    static Snapped(area, part, x, y) {
        if (part = "Move" || !Screenshot.Snaps)
            return area
        left := area.X, right := area.X + area.W, top := area.Y, bottom := area.Y + area.H
        if (part ~= "[WE]")
            (Abs(left - x) < Abs(right - x)) ? left := Screenshot.SnapTo(left, y, true) : right := Screenshot.SnapTo(right, y, true)
        if (part ~= "[NS]")
            (Abs(top - y) < Abs(bottom - y)) ? top := Screenshot.SnapTo(top, x, false) : bottom := Screenshot.SnapTo(bottom, x, false)
        return (right > left && bottom > top) ? {X: left, Y: top, W: right - left, H: bottom - top} : area
    }

    static LastArea() {
        parts := StrSplit(Settings.Recall("LastArea"), ",")
        return (parts.Length = 4) ? Screenshot.Inside(parts[1], parts[2], parts[1] + parts[3], parts[2] + parts[4], 1) : ""
    }

    ;---------------------------------------------------------------------------
    ; The overlay
    ;---------------------------------------------------------------------------
    static Keys := ["Esc", "Enter", "Left", "Right", "Up", "Down", "+Left", "+Right", "+Up", "+Down", "^Left", "^Right", "^Up", "^Down", "^+Left", "^+Right", "^+Up", "^+Down"
        , "^c", "^s", "^z", "^y", "^+z", "^a", "Del", "c", "r", "f"]
    static ShowOverlay() {
        Screenshot.Dim := Picture(Screenshot.W, Screenshot.H)               ; new: black
        DllCall("msimg32\AlphaBlend", "Ptr", Screenshot.Dim.Dc, "Int", 0, "Int", 0, "Int", Screenshot.W, "Int", Screenshot.H
            , "Ptr", Screenshot.Screen.Dc, "Int", 0, "Int", 0, "Int", Screenshot.W, "Int", Screenshot.H, "UInt", Round((100 - Settings.Get("Dim")) * 2.55) << 16)
        g := Screenshot.Overlay := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale", "ALTRun Screenshot")
        for message, name in Map(0xF, "OnPaint", 0x14, "OnErase", 0x20, "OnCursor", 0x200, "OnMove", 0x201, "OnDown", 0x202, "OnUp", 0x203, "OnDouble", 0x205, "OnCancel", 0x208, "OnMiddle", 0x100, "OnKeyDown", 0x20A, "OnWheel", 0x112, "OnCommand")
            OnMessage(message, ObjBindMethod(Screenshot, name))
        Screenshot.KeysOn(true)
        MouseGetPos(&x, &y), Screenshot.Mouse := {X: x, Y: y}, Screenshot.Hover := Screenshot.TargetAt(x, y), Marks.Scale := Screenshot.MonitorAt(x, y).Scale
        DllCall("SetWindowPos", "Ptr", g.Hwnd, "Ptr", -1, "Int", Screenshot.X, "Int", Screenshot.Y, "Int", Screenshot.W, "Int", Screenshot.H, "UInt", 0x40)   ; SWP_SHOWWINDOW
        try WinActivate(g.Hwnd)
        DllCall("UpdateWindow", "Ptr", g.Hwnd)
    }
    static IsOverlay(hwnd) => IsObject(Screenshot.Overlay) && hwnd = Screenshot.Overlay.Hwnd

    ; Hotkeys, so they work without the focus too; off while a text is typed
    static KeysOn(on) {
        for key in Screenshot.Keys
            Hotkey(key, Screenshot.OnKey.Bind(Screenshot), on ? "On" : "Off")
    }

    static CloseOverlay() {
        Screenshot.CloseBar(), Screenshot.KeysOn(false)
        overlay := Screenshot.Overlay, Screenshot.Overlay := "", overlay.Destroy()
        WinSetTitle("ALTRunScreenshot", A_ScriptHwnd)
        try WinActivate(Screenshot.Before)                                  ; back to where the user was, to paste there
    }

    static OnKey(key, *) {
        name := LTrim(key, "+^"), shift := InStr(key, "+") > 0, ctrl := InStr(key, "^") > 0
        if (!IsObject(Screenshot.Overlay) || Screenshot.Waiting && key != "Esc")
            return
        if Screenshot.Adjusting {
            switch key {
                case "Esc":   return (Marks.Tool != "") ? Screenshot.Do(Marks.Tool) : ExitApp()   ; first puts the tool away
                case "Enter", "^c": return Screenshot.Do("Done")
                case "^s":    return Screenshot.Do("Save")
                case "^z":    return Screenshot.Do("Undo")
                case "^y", "^+z": return Screenshot.Do("Redo")
                case "Del":   return Marks.Selected ? (Marks.Remove(Marks.Selected), Screenshot.RedrawAll()) : 0
                case "c", "r", "f", "^a": return
            }
            return Screenshot.KeyAdjust(name, shift, ctrl ? 10 : 1)
        }
        step := (shift || ctrl) ? 10 : 1, MouseGetPos(&x, &y)
        switch key {
            case "Esc":   ExitApp()
            case "Enter": Screenshot.Chosen(Screenshot.MonitorAt(x, y))
            case "^a":    Screenshot.Chosen({X: Screenshot.X, Y: Screenshot.Y, W: Screenshot.W, H: Screenshot.H}, false)
            case "r":     IsObject(area := Screenshot.LastArea()) ? Screenshot.Chosen(area) : 0
            case "f":     Screenshot.Free := !Screenshot.Free, ToolTip(Words.Get(Screenshot.Free ? "FreeOn" : "FreeOff")), SetTimer(() => ToolTip(), -1500), Screenshot.RedrawAll()
            case "c":
                A_Clipboard := "#" Format("{:06X}", Screenshot.Screen.Pixel(x - Screenshot.X, y - Screenshot.Y))
                ToolTip(Words.Get("ColorCopied", A_Clipboard)), SetTimer(() => ToolTip(), -1200)
            case "^c", "^s", "^z", "^y", "^+z", "Del": return
            default:
                DllCall("SetCursorPos", "Int", x + ((name = "Left") ? -step : (name = "Right") ? step : 0), "Int", y + ((name = "Up") ? -step : (name = "Down") ? step : 0))
        }
    }

    ; The keys once more, for when their hotkeys don't come (Enter and the arrows need a keyboard hook, which another program can hold up)
    static OnKeyDown(wParam, lParam, msg, hwnd) {
        static names := Map(27, "Esc", 13, "Enter", 37, "Left", 38, "Up", 39, "Right", 40, "Down", 46, "Del", 65, "a", 67, "c", 70, "f", 82, "r", 83, "s", 89, "y", 90, "z")
        if (!Screenshot.IsOverlay(hwnd) || !names.Has(wParam))
            return
        key := (GetKeyState("Ctrl") ? "^" : "") (GetKeyState("Shift") ? "+" : "") names[wParam]
        for known in Screenshot.Keys
            if (known = key) {
                SetTimer(() => Screenshot.OnKey(key), -1)
                return 0
            }
    }

    static OnCommand(wParam, lParam, msg, hwnd) => (Screenshot.IsOverlay(hwnd) && (wParam & 0xFFF0) = 0xF100) ? 0 : ""   ; Alt (no snapping) doesn't open a menu
    static OnErase(wParam, lParam, msg, hwnd) => Screenshot.IsOverlay(hwnd) ? 1 : ""
    static OnCursor(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        static shapes := Map("", 32515, "Move", 32646, "NW", 32642, "SE", 32642, "NE", 32643, "SW", 32643, "N", 32645, "S", 32645, "W", 32644, "E", 32644, "Mark", 32649)   ; IDC_...
        MouseGetPos(&x, &y), part := IsObject(Screenshot.Grab) ? Screenshot.Grab.Part : Screenshot.PartAt(x, y)
        if (part = "Move")
            part := (Marks.Tool != "") ? "" : Marks.At(x - Screenshot.X, y - Screenshot.Y) ? "Mark" : part
        DllCall("SetCursor", "Ptr", DllCall("LoadCursor", "Ptr", 0, "Ptr", shapes[part], "Ptr"))
        return 1
    }

    ; Where the mouse was when a message was sent: when this program is busy (just started, a slow PC) it is somewhere else by now
    static MouseThen(lParam, &x, &y) => (x := Screenshot.X + (lParam << 48 >> 48), y := Screenshot.Y + (lParam << 32 >> 48))

    static OnDown(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        if Screenshot.Waiting
            return 0
        Screenshot.MouseThen(lParam, &x, &y), px := x - Screenshot.X, py := y - Screenshot.Y
        if Screenshot.EndText()                                             ; a click beside the text being typed only ends it
            return 0
        DllCall("SetCapture", "Ptr", hwnd), part := Screenshot.PartAt(x, y)
        if (part = "Move" && Marks.Tool != "") {
            if (Marks.Tool = "Text") {
                DllCall("ReleaseCapture"), SetTimer(() => Screenshot.TypeText({Type: "Text", X1: px, Y1: py, X2: px, Y2: py, Color: Marks.Color, Width: Marks.Width, Fill: false, Text: ""}), -1)
                return 0
            }
            Marks.Current := Marks.New(px, py), Screenshot.Redraw()
            return 0
        }
        if (part = "Move" && (index := Marks.At(px, py))) {                 ; a mark: selected, and moved
            if (Marks.Selected != index)
                Marks.Selected := index, Screenshot.Redraw()
            Screenshot.Grab := {Part: "Mark", X: x, Y: y, Moved: false}
            return 0
        }
        if Marks.Selected
            Marks.Selected := 0, Screenshot.Redraw()
        if (part != "")
            Screenshot.Grab := {Part: part, X: x, Y: y, Area: Screenshot.Area.Clone()}
        else
            Screenshot.Hover := Screenshot.TargetAt(x, y), Screenshot.Start := {X: x, Y: y}, Screenshot.Lasso := (Screenshot.Free && !Screenshot.Adjusting) ? [[px, py]] : Screenshot.Lasso
        return 0
    }

    static OnMove(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        Screenshot.MouseThen(lParam, &x, &y)
        if (x = Screenshot.Mouse.X && y = Screenshot.Mouse.Y)
            return
        dx := x - Screenshot.Mouse.X, dy := y - Screenshot.Mouse.Y, Screenshot.Mouse := {X: x, Y: y}
        if IsObject(Marks.Current)
            Marks.Stretch(Marks.Current, x - Screenshot.X, y - Screenshot.Y, GetKeyState("Shift"))
        else if IsObject(grab := Screenshot.Grab) {
            if (grab.Part = "Mark") {
                if (!grab.Moved && Abs(x - grab.X) + Abs(y - grab.Y) < Screenshot.DragPx)
                    return
                if !grab.Moved
                    Marks.Remember(), grab.Moved := true, dx := x - grab.X, dy := y - grab.Y
                Marks.Move(Marks.List[Marks.Selected], dx, dy), Marks.Rebuild(), Screenshot.RedrawAll()
                return
            }
            Screenshot.ShowBarNow(false)
            Screenshot.Area := Screenshot.Snapped(Screenshot.Changed(grab.Area, grab.Part, x - grab.X, y - grab.Y), grab.Part, x, y)
        } else if IsObject(start := Screenshot.Start) {
            if (IsObject(Screenshot.Area) && !Screenshot.Adjusting || Abs(x - start.X) >= Screenshot.DragPx || Abs(y - start.Y) >= Screenshot.DragPx) {
                Screenshot.Leave()
                if Screenshot.Free {                                        ; the area is what the line goes around
                    Screenshot.Lasso.Push([x - Screenshot.X, y - Screenshot.Y]), a := IsObject(Screenshot.Area) ? Screenshot.Area : {X: start.X, Y: start.Y, W: 1, H: 1}
                    left := Min(a.X, x), top := Min(a.Y, y), Screenshot.Area := {X: left, Y: top, W: Max(a.X + a.W, x + 1) - left, H: Max(a.Y + a.H, y + 1) - top}
                } else
                    Screenshot.Area := Screenshot.Drawn(start, x, y)
            }
        } else if Screenshot.Adjusting
            return
        else
            Screenshot.Hover := Screenshot.TargetAt(x, y)
        Screenshot.Redraw()
    }

    static OnUp(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        Screenshot.OnMove(wParam, lParam, 0x200, hwnd), DllCall("ReleaseCapture")   ; the last move may not have come (a redraw was still running)
        if IsObject(mark := Marks.Current) {
            Marks.Current := ""
            if Marks.IsThere(mark)
                Marks.Add(mark)
            Screenshot.RedrawAll(), Screenshot.RefreshBar()
        } else if IsObject(Screenshot.Grab)
            Screenshot.Grab := "", Screenshot.Redraw(), Screenshot.ShowBarNow(true), Screenshot.RefreshBar(), Screenshot.HideSoon()
        else if IsObject(Screenshot.Start) {
            Screenshot.Start := ""
            if !Screenshot.Adjusting {                                      ; (adjusting: a click outside the outline does nothing)
                area := IsObject(Screenshot.Area) ? Screenshot.Area : Screenshot.Hover
                SetTimer(() => Screenshot.Chosen(area), -1)                 ; not in the message itself: the window may be destroyed there
            }
        }
        return 0
    }

    static OnDouble(wParam, lParam, msg, hwnd) {                            ; the second press of a double-click
        if !Screenshot.IsOverlay(hwnd)
            return
        Screenshot.MouseThen(lParam, &x, &y), index := Marks.At(x - Screenshot.X, y - Screenshot.Y)
        if (Marks.Tool = "" && Screenshot.PartAt(x, y) = "Move") {
            if (index && Marks.List[index].Type = "Text")                   ; a text: typed on
                SetTimer(() => Screenshot.TypeText(Marks.List[index].Clone(), index), -1)
            else if !index
                SetTimer(() => Screenshot.Do("Done"), -1)
            return 0
        }
        return Screenshot.OnDown(wParam, lParam, msg, hwnd)
    }

    ; The middle button (Settings.Middle): pins, saves or reads the area, or the window under the mouse
    static OnMiddle(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        id := Map("pin", "Pin", "save", "Save", "ocr", "Ocr").Get(Settings.Get("Middle"), ""), area := Screenshot.Hover
        if (id = "" || Screenshot.Waiting || IsObject(Marks.Current) || IsObject(Screenshot.Grab) || IsObject(Screenshot.Start))
            return 0
        if Screenshot.Adjusting
            SetTimer(() => Screenshot.Do(id), -1)
        else if area.W
            SetTimer(() => (Screenshot.Then := id, Screenshot.Chosen(area)), -1)
        return 0
    }

    static OnCancel(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        if Screenshot.EndText()
            return 0
        if IsObject(Marks.Current)
            Marks.Current := "", DllCall("ReleaseCapture")
        else if (Marks.Tool != "")                                          ; puts the tool away
            SetTimer(() => Screenshot.Do(Marks.Tool), -1)
        else if (!IsObject(Screenshot.Start) && !Screenshot.Adjusting)
            ExitApp()
        else {
            DllCall("ReleaseCapture"), Screenshot.Grab := "", Screenshot.Leave()
            MouseGetPos(&x, &y), Screenshot.Mouse := {X: x, Y: y}
            Screenshot.Start := "", Screenshot.Area := "", Screenshot.Lasso := [], Screenshot.Hover := Screenshot.TargetAt(x, y)
        }
        Screenshot.RedrawAll()
        return 0
    }

    ; Choosing: the window around it / the control inside it; with a tool: its width
    static OnWheel(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        up := (wParam << 32 >> 48) > 0
        if Screenshot.Adjusting {
            if (Marks.Tool != "")
                Marks.Width := Min(Max(Marks.Width + (up ? 1 : -1), 1), Marks.MaxWidth), Settings.Remember("Width", Marks.Width), Screenshot.RefreshBar()
            return 0
        }
        Screenshot.Level += up ? -1 : 1, Screenshot.Hover := Screenshot.TargetAt(Screenshot.Mouse.X, Screenshot.Mouse.Y), Screenshot.Redraw()
        return 0
    }

    ;---------------------------------------------------------------------------
    ; Changing the outline
    ;---------------------------------------------------------------------------
    ; An area was chosen: its outline can be changed, or it is taken at once
    static Chosen(area, ctrl := GetKeyState("Ctrl")) {
        if (!IsObject(Screenshot.Overlay) || !IsObject(area := Screenshot.Inside(area.X, area.Y, area.X + area.W, area.Y + area.H)))
            return
        if (Screenshot.Then != "")
            return Screenshot.TakeHidden(area, Screenshot.Then)
        if ((Settings.Get("AfterChoosing") = "adjust") = ctrl)       ; Ctrl: the other way (not that of Ctrl+A)
            return Screenshot.TakeHidden(area)
        Marks.Fill := Settings.Recall("Fill", 0) = 1, Marks.Color := Settings.Recall("Color", Marks.Color), Marks.Width := Settings.Recall("Width", Marks.Width)
        Marks.Color := IsInteger(Marks.Color) ? Integer(Marks.Color) : 0xE81123, Marks.Width := IsInteger(Marks.Width) ? Min(Max(Integer(Marks.Width), 1), Marks.MaxWidth) : 3
        Screenshot.Area := area, Screenshot.Adjusting := true, Screenshot.Start := "", Screenshot.RedrawAll(), Screenshot.Note("chosen " area.W " x " area.H)
        Screenshot.Bar := Toolbar([Marks.Tools*], Screenshot.Overlay.Hwnd, (id) => Screenshot.Do(id))
        Screenshot.Bar.Ids.Push("|", "Undo", "Redo", "|", "Scroll", "Record", "Ocr", "Pin", "Save", "|", "Cancel", "Done")
        Screenshot.PlaceBar(), Screenshot.HideSoon()
    }

    ; Back to choosing: a new area is drawn, or a right click
    static Leave() {
        if Screenshot.Adjusting
            Screenshot.Adjusting := false, Screenshot.Wanted := "", Screenshot.CloseBar(), Screenshot.Level := 0, Screenshot.Area := "", Screenshot.Lasso := Screenshot.Free ? [[Screenshot.Start ? Screenshot.Start.X - Screenshot.X : 0, Screenshot.Start ? Screenshot.Start.Y - Screenshot.Y : 0]] : []
    }

    ; What the mouse is over while the outline can be changed: an edge or corner ("NW", "N"...), "Move" inside, "" outside.
    ; With a tool chosen only the eight squares change the outline, so it can be drawn up to the edge
    static PartAt(x, y) {
        if !Screenshot.Adjusting
            return ""
        a := Screenshot.Area, near := Round(8 * Screenshot.MonitorAt(x, y).Scale), inner := Min(near, Min(a.W, a.H) // 4)
        if (x < a.X - near || y < a.Y - near || x > a.X + a.W + near || y > a.Y + a.H + near)
            return ""
        part := (y <= a.Y + inner ? "N" : y >= a.Y + a.H - inner ? "S" : "") (x <= a.X + inner ? "W" : x >= a.X + a.W - inner ? "E" : "")
        if (Marks.Tool != "" && StrLen(part) = 1 && ((part = "N" || part = "S") ? Abs(x - a.X - a.W // 2) : Abs(y - a.Y - a.H // 2)) > near)
            part := (x >= a.X && y >= a.Y && x < a.X + a.W && y < a.Y + a.H) ? "Move" : ""
        else if (part = "")
            part := "Move"
        return part
    }

    ; The area with a part of it moved by dx, dy: never smaller than a pixel, never off the screen; an edge pulled past the other turns it over
    static Changed(area, part, dx, dy) {
        left := area.X, top := area.Y, right := area.X + area.W, bottom := area.Y + area.H
        maxX := Screenshot.X + Screenshot.W, maxY := Screenshot.Y + Screenshot.H
        if (part = "Move")
            return {X: Min(Max(left + dx, Screenshot.X), maxX - area.W), Y: Min(Max(top + dy, Screenshot.Y), maxY - area.H), W: area.W, H: area.H}
        left += InStr(part, "W") ? dx : 0, right += InStr(part, "E") ? dx : 0, top += InStr(part, "N") ? dy : 0, bottom += InStr(part, "S") ? dy : 0
        x := Min(Max(Min(left, right), Screenshot.X), maxX - 1), y := Min(Max(Min(top, bottom), Screenshot.Y), maxY - 1)
        return {X: x, Y: y, W: Max(Min(Max(left, right), maxX) - x, 1), H: Max(Min(Max(top, bottom), maxY) - y, 1)}
    }

    static KeyAdjust(name, resize, step) {                                  ; Shift: the right / bottom edge
        dx := (name = "Left") ? -step : (name = "Right") ? step : 0, dy := (name = "Up") ? -step : (name = "Down") ? step : 0, area := Screenshot.Area
        if Marks.Selected
            Marks.Remember(), Marks.Move(Marks.List[Marks.Selected], dx, dy), Marks.Rebuild(), Screenshot.RedrawAll()
        else if (!resize || area.W + dx >= 1 && area.H + dy >= 1)
            Screenshot.Area := Screenshot.Changed(area, resize ? "SE" : "Move", dx, dy), Screenshot.Redraw(), Screenshot.PlaceBar(), Screenshot.HideSoon()
    }

    ;---------------------------------------------------------------------------
    ; The bar
    ;---------------------------------------------------------------------------
    static PlaceBar() {
        if IsObject(Screenshot.Bar)
            area := Screenshot.Adjusting ? Screenshot.Area : Screenshot.Taken, Screenshot.Bar.Place(area, Screenshot.MonitorAt(area.X + area.W - 1, area.Y + area.H - 1, true))
    }
    static RefreshBar() => IsObject(Screenshot.Bar) ? Screenshot.Bar.Refresh() : 0
    static ShowBarNow(show) {                                               ; out of the way while the outline is dragged
        if IsObject(Screenshot.Bar)
            show ? Screenshot.PlaceBar() : Screenshot.Bar.Hide()
    }
    static CloseBar() {
        if IsObject(Screenshot.Bar)
            Screenshot.Bar.Close(), Screenshot.Bar := ""
    }

    ; A button of the bar, or its key
    static Do(id) {
        if RegExMatch(id, "^(Width|Color)(\d+)$", &m)
            return (Marks.%m[1]% := Integer(m[2]), Settings.Remember(m[1], m[2]), Screenshot.Restyle(), Screenshot.RefreshBar())
        for tool in Marks.Tools
            if (tool = id) {
                Screenshot.EndText(), Marks.Tool := (Marks.Tool = id) ? "" : id, Marks.Selected := 0
                return (Screenshot.RedrawAll(), Screenshot.RefreshBar())
            }
        switch id {
            case "Fill":   Marks.Fill := !Marks.Fill, Settings.Remember("Fill", Marks.Fill ? 1 : 0), Screenshot.Restyle(), Screenshot.RefreshBar()
            case "More":   Screenshot.PickColor()
            case "Undo":   Screenshot.EndText(), Marks.Undo(), Screenshot.RedrawAll(), Screenshot.RefreshBar()
            case "Redo":   Screenshot.EndText(), Marks.Redo(), Screenshot.RedrawAll(), Screenshot.RefreshBar()
            case "Cancel": ExitApp()
            default:
                Screenshot.EndText()
                if Screenshot.MustWait(id)
                    return
                if IsObject(Screenshot.Overlay)
                    Screenshot.Take(Screenshot.Area, id)
                else
                    Screenshot.Act(id)
        }
    }

    ; A new color or width: for the text being typed or the mark selected too
    static Restyle() {
        if IsObject(Screenshot.Editor)
            Screenshot.Editor.Restyle()
        if Marks.Selected
            Marks.Remember(), Marks.List[Marks.Selected].Fill := Marks.Fill && Marks.CanFill(Marks.List[Marks.Selected].Type), Marks.List[Marks.Selected].Color := Marks.Color, Marks.List[Marks.Selected].Width := Marks.Width, Marks.Rebuild(), Screenshot.RedrawAll()
    }

    ;---------------------------------------------------------------------------
    ; E-mail addresses and phone numbers covered by themselves (Settings.HidePrivate). Looking takes about two seconds: it is done while the
    ; outline can be changed, and again for another area; a copy, a file or a pin asked for meanwhile waits for it
    ;---------------------------------------------------------------------------
    static Looking := false, Waiting := false, Wanted := "", Looked := "", Covered := []
    static AreaKey => Screenshot.Area.X "," Screenshot.Area.Y "," Screenshot.Area.W "," Screenshot.Area.H
    static Hides(id := "") => Settings.Get("HidePrivate") && id != "Scroll" && id != "Record"   ; those take the screen as it is then

    static HideSoon() {
        static look := () => Screenshot.HideNow()
        if Screenshot.Hides()
            SetTimer(look, -300)
    }
    static HideNow() {
        if (Screenshot.Looking || !Screenshot.Adjusting || !IsObject(Screenshot.Overlay) || Screenshot.Looked = Screenshot.AreaKey)
            return
        if IsObject(Screenshot.Grab)                                        ; still being dragged
            return Screenshot.HideSoon()
        area := Screenshot.Area, key := Screenshot.AreaKey, found := Screenshot.CoverIn(area)
        if (!Screenshot.Adjusting || !IsObject(Screenshot.Overlay))
            return
        if (key != Screenshot.AreaKey)                                      ; changed meanwhile
            return Screenshot.HideSoon()
        id := Screenshot.Wanted, Screenshot.Wanted := ""
        if (found || id != "" && Screenshot.AskUnhidden())
            Screenshot.Looked := key, (id != "") ? SetTimer(() => Screenshot.Do(id), -1) : 0
    }
    static MustWait(id) {
        if (!Screenshot.Hides(id) || !Screenshot.Adjusting || Screenshot.Looked = Screenshot.AreaKey)
            return false
        Screenshot.Wanted := id, Screenshot.ShowLooking(Screenshot.Area), SetTimer(() => Screenshot.HideNow(), -1)
        return true
    }

    ; Takes the area at once, as it is chosen: looks first
    static TakeHidden(area, action := "") {
        if Screenshot.Hides(action) {
            Screenshot.Waiting := true, Screenshot.Area := area
            if IsObject(Screenshot.Overlay)
                Screenshot.RedrawAll()
            found := Screenshot.CoverIn(area), Screenshot.Waiting := false
            if (!found && !Screenshot.AskUnhidden())
                ExitApp()
        }
        Screenshot.Take(area, action)
    }

    ; Looks and puts mosaics over what is there, except where one was before (the user may have deleted it); false: could not look
    static CoverIn(area) {
        Screenshot.Looking := true, Screenshot.ShowLooking(area), x := area.X - Screenshot.X, y := area.Y - Screenshot.Y
        places := Reader.Private(Picture(area.W, area.H).Copy(Marks.Source.Dc, x, y)), Screenshot.Looking := false, ToolTip()
        if !IsObject(places)
            return false
        fresh := []
        for place in places {
            box := {X: x + place.X - 3, Y: y + place.Y - 3, W: place.W + 6, H: place.H + 6}, known := false
            for old in Screenshot.Covered
                known := known || box.X >= old.X - 4 && box.Y >= old.Y - 4 && box.X + box.W <= old.X + old.W + 4 && box.Y + box.H <= old.Y + old.H + 4
            if !known
                fresh.Push(box), Screenshot.Covered.Push(box)
        }
        if fresh.Length {
            Marks.Remember()
            for box in fresh
                Marks.List.Push({Type: "Mosaic", X1: box.X, Y1: box.Y, X2: box.X + box.W, Y2: box.Y + box.H, Color: 0, Width: Max(Marks.Width, 4), Fill: false})
            Marks.Rebuild(), Screenshot.RedrawAll(), Screenshot.RefreshBar()
        }
        return true
    }
    static ShowLooking(area) => ToolTip(Words.Get("Looking"), area.X + area.W // 2, area.Y + area.H // 2)
    static AskUnhidden() => MsgBox(Words.Get("NotHidden"), "ALTRun", 0x131 (IsObject(Screenshot.Overlay) ? " Owner" Screenshot.Overlay.Hwnd : "")) = "OK"   ; Cancel is chosen first

    static PickColor() {
        static custom := Buffer(64, 0xFF)
        cc := Buffer(72, 0), bgr := (Marks.Color & 255) << 16 | Marks.Color & 0xFF00 | Marks.Color >> 16
        NumPut("UInt", 72, cc), NumPut("Ptr", Screenshot.Overlay.Hwnd, cc, 8), NumPut("UInt", bgr, cc, 24), NumPut("Ptr", custom.Ptr, cc, 32), NumPut("UInt", 0x103, cc, 40)
        Screenshot.KeysOn(false)
        if DllCall("comdlg32\ChooseColorW", "Ptr", cc)
            bgr := NumGet(cc, 24, "UInt"), Screenshot.Do("Color" ((bgr & 255) << 16 | bgr & 0xFF00 | bgr >> 16))
        Screenshot.KeysOn(true)
    }

    ;---------------------------------------------------------------------------
    ; Typing a text
    ;---------------------------------------------------------------------------
    static TypeText(mark, index := 0) {
        if index
            Marks.Remember(), Marks.List.RemoveAt(index), Marks.Selected := 0, Marks.Rebuild(), Screenshot.RedrawAll(), Marks.Color := mark.Color, Marks.Width := mark.Width
        Screenshot.KeysOn(false), Screenshot.Editor := TextEditor(mark)
    }
    ; Ends it, the text becomes a mark; false when none was being typed
    static EndText(keep := true) {
        if !IsObject(editor := Screenshot.Editor)
            return false
        Screenshot.Editor := "", mark := editor.Close()
        if (keep && Marks.IsThere(mark))
            Marks.Add(mark)
        try WinActivate(Screenshot.Overlay.Hwnd)
        Screenshot.KeysOn(true), Screenshot.RedrawAll(), Screenshot.RefreshBar()   ; the bar last: in front of the overlay again
        return true
    }

    ;---------------------------------------------------------------------------
    ; Drawing: only the parts that changed (the darkened picture, the chosen area as it is, its outline and size, the magnifier)
    ;---------------------------------------------------------------------------
    static RedrawAll() => IsObject(Screenshot.Overlay) ? DllCall("InvalidateRect", "Ptr", Screenshot.Overlay.Hwnd, "Ptr", 0, "Int", 0) : 0
    static Redraw() {
        for part in Screenshot.Painted
            Screenshot.Invalidate(part)
        for part in Screenshot.Parts()
            Screenshot.Invalidate(part)
        DllCall("UpdateWindow", "Ptr", Screenshot.Overlay.Hwnd)
    }
    static Invalidate(part) {
        edge := part.HasOwnProp("Edge") ? part.Edge : 3                     ; the outline and its squares are outside the area
        rect := Buffer(16), NumPut("Int", part.X - edge, "Int", part.Y - edge, "Int", part.X + part.W + edge, "Int", part.Y + part.H + edge, rect)
        DllCall("InvalidateRect", "Ptr", Screenshot.Overlay.Hwnd, "Ptr", rect, "Int", 0)
    }

    ; In the overlay's coordinates: the area, its size label, then the mark being drawn, the mark selected, the magnifier
    static Parts() {
        area := IsObject(Screenshot.Area) ? Screenshot.Area : Screenshot.Hover, mouse := Screenshot.Mouse, grab := Screenshot.Grab
        monitor := Screenshot.MonitorAt(mouse.X, mouse.Y), s := monitor.Scale, parts := []
        box := {X: area.X - Screenshot.X, Y: area.Y - Screenshot.Y, W: area.W, H: area.H, Edge: Round(8 * s), Is: "Area"}
        labelW := Round(100 * s), labelH := Round(22 * s)
        if area.W                                                           ; (nothing under the mouse is taken: Settings.Detect = "off")
            parts := [box, {X: box.X, Y: (area.Y - labelH - 6 >= monitor.Y) ? box.Y - labelH - 6 : box.Y + 6, W: labelW, H: labelH, Is: "Size", Caption: area.W " × " area.H, Scale: s}]
        if IsObject(Marks.Current)
            part := Marks.Bounds(Marks.Current), part.Is := "Mark", parts.Push(part)
        if (Marks.Selected && Marks.Selected <= Marks.List.Length)
            part := Marks.Bounds(Marks.List[Marks.Selected]), part.Is := "Selected", parts.Push(part)
        if (Settings.Get("Magnifier") && !IsObject(Marks.Current) && (!Screenshot.Adjusting || IsObject(grab) && grab.Part != "Move" && grab.Part != "Mark")) {
            size := Round(9 * s) * 15, textH := Round(20 * s), gap := Round(20 * s)   ; 15 x 15 pixels, each 9 times as large
            x := (mouse.X + gap + size > monitor.X + monitor.W) ? mouse.X - gap - size : mouse.X + gap
            y := (mouse.Y + gap + size + 2 * textH > monitor.Y + monitor.H) ? mouse.Y - gap - size - 2 * textH : mouse.Y + gap
            parts.Push({X: x - Screenshot.X, Y: y - Screenshot.Y, W: size, H: size + 2 * textH, Is: "Magnifier", Size: size, Scale: s})
        }
        return parts
    }

    static OnPaint(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        ps := Buffer(72, 0), dc := DllCall("BeginPaint", "Ptr", hwnd, "Ptr", ps, "Ptr")
        left := NumGet(ps, 12, "Int"), top := NumGet(ps, 16, "Int"), w := NumGet(ps, 20, "Int") - left, h := NumGet(ps, 24, "Int") - top
        if (w > 0 && h > 0) {
            memory := DllCall("CreateCompatibleDC", "Ptr", dc, "Ptr"), bitmap := DllCall("CreateCompatibleBitmap", "Ptr", dc, "Int", w, "Int", h, "Ptr")
            old := DllCall("SelectObject", "Ptr", memory, "Ptr", bitmap, "Ptr")
            origin := (x, y) => DllCall("SetViewportOrgEx", "Ptr", memory, "Int", x, "Int", y, "Ptr", 0)   ; drawn in the overlay's coordinates
            copy := (from, x, y, w, h) => DllCall("BitBlt", "Ptr", memory, "Int", x, "Int", y, "Int", w, "Int", h, "Ptr", from, "Int", x, "Int", y, "UInt", 0xCC0020)
            origin(-left, -top), copy(Screenshot.Dim.Dc, left, top, w, h), accent := Screenshot.Bgr(Settings.Get("OutlineColor"))
            for part in Screenshot.Painted := Screenshot.Parts()
                switch part.Is {
                    case "Area":
                        area := part                                        ; (a function made in a for loop doesn't see the loop's variable)
                        Screenshot.InLasso(memory, 0, 0, () => copy(Marks.Picture.Dc, area.X, area.Y, area.W, area.H), left, top)
                        if IsObject(mark := Marks.Current)
                            Screenshot.PaintMark(memory, mark, part, left, top)
                        Screenshot.Frame(memory, part, accent, Settings.Get("OutlineWidth"))
                        if Screenshot.Adjusting
                            Screenshot.Squares(memory, part, accent)
                    case "Size":      Screenshot.Label(memory, part, part.Caption)
                    case "Selected":  Screenshot.Dotted(memory, part)
                    case "Magnifier": Screenshot.Magnify(memory, part)
                }
            origin(0, 0), DllCall("BitBlt", "Ptr", dc, "Int", left, "Int", top, "Int", w, "Int", h, "Ptr", memory, "Int", 0, "Int", 0, "UInt", 0xCC0020)
            DllCall("SelectObject", "Ptr", memory, "Ptr", old, "Ptr"), DllCall("DeleteObject", "Ptr", bitmap), DllCall("DeleteDC", "Ptr", memory)
        }
        DllCall("EndPaint", "Ptr", hwnd, "Ptr", ps)
        return 0
    }
    static Bgr(rgb) => (rgb & 255) << 16 | rgb & 0xFF00 | rgb >> 16

    ; fn() drawing only inside the shape drawn by hand (all of it without one); the shape is moved by dx, dy. Clip regions are in the
    ; DC's own pixels: left, top as its viewport is moved
    static InLasso(dc, dx, dy, fn, left := 0, top := 0) {
        points := Screenshot.Lasso
        if (points.Length < 3)
            return fn()
        data := Buffer(points.Length * 8)
        for point in points
            NumPut("Int", point[1] + dx - left, "Int", point[2] + dy - top, data, (A_Index - 1) * 8)
        region := DllCall("CreatePolygonRgn", "Ptr", data, "Int", points.Length, "Int", 2, "Ptr")
        DllCall("SelectClipRgn", "Ptr", dc, "Ptr", region), fn(), DllCall("SelectClipRgn", "Ptr", dc, "Ptr", 0), DllCall("DeleteObject", "Ptr", region)
    }

    ; The mark being drawn, only inside the area
    static PaintMark(dc, mark, area, left, top) {
        DllCall("IntersectClipRect", "Ptr", dc, "Int", area.X, "Int", area.Y, "Int", area.X + area.W, "Int", area.Y + area.H)
        if (mark.Type = "Mosaic" || mark.Type = "Blur")
            Marks.Hide(dc, Marks.Picture.Dc, mark)
        else {
            DllCall("SetViewportOrgEx", "Ptr", dc, "Int", 0, "Int", 0, "Ptr", 0), g := 0, Gdip.Start()
            DllCall("gdiplus\GdipCreateFromHDC", "Ptr", dc, "Ptr*", &g), DllCall("gdiplus\GdipSetSmoothingMode", "Ptr", g, "Int", 4)
            DllCall("gdiplus\GdipTranslateWorldTransform", "Ptr", g, "Float", -left, "Float", -top, "Int", 0)
            Marks.Paint(g, mark), DllCall("gdiplus\GdipDeleteGraphics", "Ptr", g)
            DllCall("SetViewportOrgEx", "Ptr", dc, "Int", -left, "Int", -top, "Ptr", 0)
        }
        DllCall("SelectClipRgn", "Ptr", dc, "Ptr", 0)
    }

    static Dotted(dc, part) {
        rect := Buffer(16), NumPut("Int", part.X, "Int", part.Y, "Int", part.X + part.W, "Int", part.Y + part.H, rect)
        DllCall("SetTextColor", "Ptr", dc, "UInt", 0), DllCall("SetBkColor", "Ptr", dc, "UInt", 0xFFFFFF), DllCall("DrawFocusRect", "Ptr", dc, "Ptr", rect)
    }

    ; The eight squares to change the outline by
    static Squares(dc, part, color) {
        half := Max(part.Edge // 2, 3), white := DllCall("GetStockObject", "Int", 0, "Ptr"), rect := Buffer(16)
        for x in [part.X, part.X + part.W // 2, part.X + part.W]
            for y in [part.Y, part.Y + part.H // 2, part.Y + part.H]
                if (x != part.X + part.W // 2 || y != part.Y + part.H // 2) {
                    NumPut("Int", x - half, "Int", y - half, "Int", x + half, "Int", y + half, rect)
                    DllCall("FillRect", "Ptr", dc, "Ptr", rect, "Ptr", white)
                    Screenshot.Frame(dc, {X: x - half + 1, Y: y - half + 1, W: 2 * half - 2, H: 2 * half - 2}, color, 1)
                }
    }

    ; An outline of n pixels around a part, outside it
    static Frame(dc, part, color, n) {
        brush := DllCall("CreateSolidBrush", "UInt", color, "Ptr"), rect := Buffer(16)
        Loop n {
            NumPut("Int", part.X - A_Index, "Int", part.Y - A_Index, "Int", part.X + part.W + A_Index, "Int", part.Y + part.H + A_Index, rect)
            DllCall("FrameRect", "Ptr", dc, "Ptr", rect, "Ptr", brush)
        }
        DllCall("DeleteObject", "Ptr", brush)
    }

    static Label(dc, part, caption) {
        static fonts := Map()
        height := Round(13 * part.Scale)
        if !fonts.Has(height)
            fonts[height] := DllCall("CreateFontW", "Int", -height, "Int", 0, "Int", 0, "Int", 0, "Int", 400, "UInt", 0, "UInt", 0, "UInt", 0, "UInt", 1, "UInt", 0, "UInt", 0, "UInt", 5, "UInt", 0, "Str", Words.Font, "Ptr")
        rect := Buffer(16), NumPut("Int", part.X, "Int", part.Y, "Int", part.X + part.W, "Int", part.Y + part.H, rect)
        brush := DllCall("CreateSolidBrush", "UInt", 0x202020, "Ptr"), DllCall("FillRect", "Ptr", dc, "Ptr", rect, "Ptr", brush), DllCall("DeleteObject", "Ptr", brush)
        DllCall("SelectObject", "Ptr", dc, "Ptr", fonts[height], "Ptr"), DllCall("SetBkMode", "Ptr", dc, "Int", 1), DllCall("SetTextColor", "Ptr", dc, "UInt", 0xFFFFFF)
        DllCall("DrawTextW", "Ptr", dc, "Str", caption, "Int", -1, "Ptr", rect, "UInt", 0x25)   ; centered both ways, one line
    }

    static Magnify(dc, part) {
        x := Screenshot.Mouse.X - Screenshot.X, y := Screenshot.Mouse.Y - Screenshot.Y, cell := part.Size // 15, line := (part.H - part.Size) // 2
        rect := Buffer(16), NumPut("Int", part.X, "Int", part.Y, "Int", part.X + part.W, "Int", part.Y + part.H, rect)
        DllCall("FillRect", "Ptr", dc, "Ptr", rect, "Ptr", DllCall("GetStockObject", "Int", 4, "Ptr"))   ; black: what is off the screen
        DllCall("SetStretchBltMode", "Ptr", dc, "Int", 3)                   ; COLORONCOLOR: sharp pixels
        DllCall("StretchBlt", "Ptr", dc, "Int", part.X, "Int", part.Y, "Int", part.Size, "Int", part.Size, "Ptr", Screenshot.Screen.Dc, "Int", x - 7, "Int", y - 7, "Int", 15, "Int", 15, "UInt", 0xCC0020)
        Screenshot.Frame(dc, {X: part.X + 7 * cell, Y: part.Y + 7 * cell, W: cell, H: cell}, 0, 1)   ; the pixel under the mouse
        Screenshot.Frame(dc, {X: part.X + 7 * cell - 1, Y: part.Y + 7 * cell - 1, W: cell + 2, H: cell + 2}, 0xFFFFFF, 1)
        for caption in [Screenshot.Mouse.X ", " Screenshot.Mouse.Y "  #" Format("{:06X}", Screenshot.Screen.Pixel(x, y)), Words.Get("MagnifierHint")]
            Screenshot.Label(dc, {X: part.X, Y: part.Y + part.Size + (A_Index - 1) * line, W: part.W, H: line, Scale: part.Scale * (A_Index = 1 ? 1 : 0.85)}, caption)
        Screenshot.Frame(dc, part, 0xFFFFFF, 1)
    }

    ;---------------------------------------------------------------------------
    ; The picture taken
    ;---------------------------------------------------------------------------
    ; action: Done (copied), Save, Pin, Ocr, Scroll, Record; "": copied, then the bar
    static Taken := ""
    static Take(area, action := "") {
        Screenshot.Taken := area, Settings.Remember("LastArea", area.X "," area.Y "," area.W "," area.H)
        shot := Screenshot.Shot := Picture(area.W, area.H), x := area.X - Screenshot.X, y := area.Y - Screenshot.Y
        if (Screenshot.Lasso.Length > 2)                                    ; white around a shape drawn by hand
            DllCall("PatBlt", "Ptr", shot.Dc, "Int", 0, "Int", 0, "Int", area.W, "Int", area.H, "UInt", 0xFF0062)
        Screenshot.InLasso(shot.Dc, -x, -y, () => shot.Copy(Marks.Picture.Dc, x, y)), Screenshot.Lasso := []
        window := Screenshot.WindowAt(area.X + area.W // 2, area.Y + area.H // 2)
        try Settings.Window := WinGetTitle(IsObject(window) ? window.Hwnd : Screenshot.Before)
        if IsObject(Screenshot.Overlay)
            Screenshot.CloseOverlay()
        else
            WinSetTitle("ALTRunScreenshot", A_ScriptHwnd)
        Marks.Source := Marks.Layer := Screenshot.Screen := Screenshot.Dim := "", Marks.Tool := "", Marks.List := []   ; the pictures of the whole screen aren't needed any more
        if (action != "Scroll" && action != "Record" && Settings.Get("AutoSave"))
            Screenshot.Shot.Save(Settings.NewFile(), Settings.Get("JpegQuality"))
        if (action != "")
            return Screenshot.Act(action)
        copied := Screenshot.Shot.ToClipboard()
        if !Screenshot.AfterCopy(copied)
            Screenshot.Finished(copied)
    }

    ; What else a copied picture does (Settings.PasteAfter, PinAfter); true: it is pinned, this program goes on as the pin
    static AfterCopy(copied) {
        if (copied && Settings.Get("PasteAfter"))
            Screenshot.Paste()
        if Settings.Get("PinAfter")
            Pin.Show(Screenshot.Shot, Screenshot.Taken.X, Screenshot.Taken.Y)
        return Settings.Get("PinAfter")
    }
    static Paste() {                                                        ; into the window the user came from; not the desktop or the taskbar
        try {
            if (WinGetClass(Screenshot.Before) ~= "^(Progman|WorkerW|Shell_\w*TrayWnd)$")
                return
            WinActivate(Screenshot.Before)
            if WinWaitActive(Screenshot.Before, , 1)
                KeyWait("Ctrl", "T1"), KeyWait("Shift", "T1"), KeyWait("Alt", "T1"), Send("^v"), Sleep(200)
        }
    }

    ; The bar after the picture was copied (also a long one): goes by itself
    static Finished(copied) {
        shot := Screenshot.Shot, Screenshot.Note("copied " shot.W " x " shot.H), Screenshot.Adjusting := false
        Screenshot.Bar := Toolbar(["|", "Save", "Pin", "Ocr", "|", "Cancel"], 0, (id) => Screenshot.Act(id), Words.Get(copied ? "Copied" : "ClipboardBusy", shot.W " × " shot.H))
        Screenshot.PlaceBar(), Screenshot._until := A_TickCount + Settings.Get("BarSeconds") * 1000
        SetTimer(Screenshot._watch := () => Screenshot.WatchBar(), 200)
    }
    static _until := 0, _watch := ""
    static WatchBar() {
        MouseGetPos(, , &under)
        if (IsObject(Screenshot.Bar) && under = Screenshot.Bar.Hwnd)
            Screenshot._until := A_TickCount + 1500
        else if (A_TickCount > Screenshot._until)
            ExitApp()
    }

    static Act(action) {
        if Screenshot._watch
            SetTimer(Screenshot._watch, 0), Screenshot._watch := ""
        Screenshot.CloseBar(), shot := Screenshot.Shot, area := Screenshot.Taken
        switch action {
            case "Done":
                if !(copied := shot.ToClipboard())
                    MsgBox(Words.Get("ClipboardBusy", ""), "ALTRun", 48)
                Screenshot.Note("copied " shot.W " x " shot.H)
                if !Screenshot.AfterCopy(copied)
                    ExitApp()
            case "Save":   Screenshot.Save(shot), ExitApp()
            case "Pin":    Pin.Show(shot, area.X, area.Y)
            case "Ocr":    Reader.Read(shot, area)
            case "Scroll": Scroll.Begin(area)
            case "Record": Record.Begin(area)
            default:       ExitApp()
        }
    }

    ; Asks for the file; its type by the name
    static Save(shot, owner := 0) {
        if owner
            owner.Opt("+OwnDialogs")
        ext := Settings.Get("Format"), file := FileSelect("S", Settings.NewFile(ext, shot), Words.Get("SaveTitle"), "PNG / JPG / BMP (*.png; *.jpg; *.bmp)")
        if (file = "")
            return false
        if !(file ~= "i)\.(png|jpe?g|bmp)$")
            file .= "." ext
        if (FileExist(file) && MsgBox(Words.Get("Replace", file), Words.Get("SaveTitle"), 0x134) != "Yes")
            return false
        if !shot.Save(file, Settings.Get("JpegQuality"))
            MsgBox(Words.Get("CantWrite", file), Words.Get("SaveTitle"), 48)
        else if Settings.Get("CopyFile")
            Record.ToClipboard(file)
        return true
    }
}

; The box a text is typed in, at its place on the picture. Enter: a new line; Ctrl+Enter or a click beside it: done; Esc: dropped
class TextEditor {
    __New(mark) {
        this.Mark := mark, this.Gui := g := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale +Owner" Screenshot.Overlay.Hwnd, "ALTRun Screenshot Text")
        g.MarginX := 0, g.MarginY := 0, this.Edit := g.AddEdit("x0 y0 w10 h10 -VScroll -Wrap +Multi -E0x200 +0x800000", mark.Text)
        this.Edit.OnEvent("Change", (*) => this.Fit()), this.Restyle()
        HotIf((*) => IsObject(Screenshot.Editor) && WinActive(g.Hwnd))
        Hotkey("^Enter", (*) => SetTimer(() => Screenshot.EndText(), -1), "On"), Hotkey("Esc", (*) => SetTimer(() => Screenshot.EndText(false), -1), "On"), HotIf()
        g.Show("Hide"), this.Fit(), WinActivate(g.Hwnd), this.Edit.Focus()
        SendMessage(0xB1, -1, -1, this.Edit), SendMessage(0xB1, StrLen(mark.Text), StrLen(mark.Text), this.Edit)
    }
    Restyle() {
        this.Mark.Color := Marks.Color, this.Mark.Width := Marks.Width
        size := Marks.TextSize(Marks.Width), light := ((Marks.Color >> 16 & 255) * 299 + (Marks.Color >> 8 & 255) * 587 + (Marks.Color & 255) * 114) / 1000 > 200
        this.Edit.SetFont("s" Format("{:.2f}", size * 72 / A_ScreenDPI) " c" Format("{:06X}", Marks.Color), Marks.Font), this.Edit.Opt("Background" (light ? "404040" : "FFFFFF")), this.Fit()
    }
    Fit() {
        this.Mark.Text := StrReplace(this.Edit.Value, "`r"), size := Marks._TextArea({Text: this.Mark.Text = "" ? "W" : this.Mark.Text "W", Width: this.Mark.Width}), line := Marks.TextSize(this.Mark.Width) * 1.4
        lines := StrSplit(this.Mark.Text, "`n").Length, w := Ceil(Max(size.W, line * 3)) + 8, h := Ceil(Max(line * Max(lines, 1), size.H)) + 6
        this.Edit.Move(0, 0, w, h)
        DllCall("SetWindowPos", "Ptr", this.Gui.Hwnd, "Ptr", -1, "Int", Screenshot.X + this.Mark.X1 - 2, "Int", Screenshot.Y + this.Mark.Y1 - 1, "Int", w, "Int", h, "UInt", 0x50)
    }
    Close() {
        this.Mark.Text := RTrim(StrReplace(this.Edit.Value, "`r"), "`n"), this.Gui.Destroy()
        return this.Mark
    }
}
