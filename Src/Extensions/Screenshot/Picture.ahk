;===============================================================================
; Picture.ahk - pictures in memory: drawing on them, the clipboard, files (AutoHotkey v2)
;-------------------------------------------------------------------------------
;   p := Picture(w, h)                32-bit picture with a memory DC (p.Dc) and its pixels, top row first (p.Bits); p.Free()
;   p.Copy(from, x, y)                filled from a DC
;   p.CopyScreen(x, y)                filled from the screen; an OSError while Windows shows its lock screen or asks for permission (UAC)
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

    CopyScreen(x, y) {
        dc := DllCall("GetDC", "Ptr", 0, "Ptr")
        try return this.Copy(dc, x, y)
        finally DllCall("ReleaseDC", "Ptr", 0, "Ptr", dc)
    }

    Fault := ""                                                             ; why Save failed, for the log
    Size => this.W " x " this.H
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
        if !Clip.Open()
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
        DllCall("CloseClipboard"), Clip.Sequence := DllCall("GetClipboardSequenceNumber", "UInt")
        if !done
            Clip.Tell("the clipboard didn't take the picture (" this.W " x " this.H ")")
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

    ; Made in memory: GDI+ writing a JPG to a full disk says it went well and leaves half of it (Windows CI)
    Save(file, quality := 90) {
        SplitPath(file, , , &ext), ext := StrLower(ext), params := 0
        if (ext = "jpg" || ext = "jpeg") {
            value := Buffer(4), NumPut("UInt", quality, value), params := Buffer(40, 0)   ; EncoderParameters: one, EncoderQuality, a long
            NumPut("UInt", 1, params), DllCall("ole32\CLSIDFromString", "Str", "{1D5BE4B5-FA4A-452D-9CDD-5DB35105E7EB}", "Ptr", params.Ptr + 8)
            NumPut("UInt", 1, "UInt", 4, "Ptr", value.Ptr, params, 24)
        }
        DllCall("ole32\CreateStreamOnHGlobal", "Ptr", 0, "Int", 1, "Ptr*", &stream := 0), code := 0
        status := this._Image((image) => DllCall("gdiplus\GdipSaveImageToStream", "Ptr", image, "Ptr", stream, "Ptr", Gdip.Encoder(ext), "Ptr", params))
        if !status {
            ComCall(5, stream, "Int64", 0, "UInt", 2, "UInt64*", &size := 0)   ; Seek to the end: how long it is
            DllCall("ole32\GetHGlobalFromStream", "Ptr", stream, "Ptr*", &memory := 0)
            code := Picture._Write(file, DllCall("GlobalLock", "Ptr", memory, "Ptr"), size), DllCall("GlobalUnlock", "Ptr", memory)
        }
        ObjRelease(stream)
        this.Fault := status ? "GDI+ " status : code ? "Windows " code : ""
        return this.Fault = ""
    }

    ; 0, or Windows' error. Written beside it first: with the disk full, half a file would take the place of the one that was there
    static _Write(file, data, size) {
        part := file ".part", handle := DllCall("CreateFileW", "Str", part, "UInt", 0x40000000, "UInt", 0, "Ptr", 0, "UInt", 2, "UInt", 0x80, "Ptr", 0, "Ptr")   ; GENERIC_WRITE, CREATE_ALWAYS
        if (handle = -1)
            return A_LastError
        code := DllCall("WriteFile", "Ptr", handle, "Ptr", data, "UInt", size, "UInt*", &done := 0, "Ptr", 0) ? 0 : A_LastError
        if (!code && done != size)
            code := 112                                                     ; ERROR_DISK_FULL
        DllCall("CloseHandle", "Ptr", handle)
        if (!code && !DllCall("MoveFileExW", "Str", part, "Str", file, "UInt", 1)   ; MOVEFILE_REPLACE_EXISTING: not while a program has it open;
            && !DllCall("CopyFileW", "Str", part, "Str", file, "Int", 0))   ; written into it then
            code := A_LastError
        try FileDelete(part)
        return code
    }

    ; An image on the clipboard or in a file, on white where it is see-through; "" when there is none
    static FromClipboard() {
        if !DllCall("IsClipboardFormatAvailable", "UInt", 2) || !Clip.Open()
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
        DllCall("LoadLibraryExW", "Str", "gdiplus", "Ptr", 0, "UInt", 0x800, "Ptr")   ; from Windows' folder only: by name, one in ALTRun's folder would come first
        input := Buffer(24, 0), NumPut("UInt", 1, input)
        DllCall("gdiplus\GdiplusStartup", "Ptr*", &token := 0, "Ptr", input, "Ptr", 0), Gdip._token := token
    }

    static Encoder(ext) {
        id := Buffer(16)
        DllCall("ole32\CLSIDFromString", "Str", "{557CF40" ((ext = "jpg" || ext = "jpeg") ? 1 : (ext = "bmp") ? 0 : 6) "-1A04-11D3-9A73-0000F81EF32E}", "Ptr", id)
        return id
    }

    static Argb(rgb, alpha := 255) => alpha << 24 | rgb

    class Pen {                                                             ; round ends and corners; dash: 0, or [line, gap] in widths of the pen
        __New(rgb, width, alpha := 255, dash := 0) {
            Gdip.Start(), pen := 0
            DllCall("gdiplus\GdipCreatePen1", "UInt", Gdip.Argb(rgb, alpha), "Float", width, "Int", 2, "Ptr*", &pen), this.Ptr := pen
            DllCall("gdiplus\GdipSetPenLineCap197819", "Ptr", pen, "Int", 2, "Int", 2, "Int", dash ? 0 : 2), DllCall("gdiplus\GdipSetPenLineJoin", "Ptr", pen, "Int", 2)
            if dash
                pattern := Buffer(8), NumPut("Float", dash[1], "Float", dash[2], pattern), DllCall("gdiplus\GdipSetPenDashArray", "Ptr", pen, "Ptr", pattern, "Int", 2)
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

    static Round(g, pen, brush, x, y, w, h, radius) {                       ; a rectangle with round corners; brush 0: not filled, pen 0: no line
        d := 2 * Min(radius, w / 2, h / 2), path := 0
        if (d < 1)
            return (brush ? Gdip.FillRect(g, brush, x, y, w, h) : 0, pen ? Gdip.Rect(g, pen, x, y, w, h) : 0)
        DllCall("gdiplus\GdipCreatePath", "Int", 0, "Ptr*", &path)
        for corner in [[x, y, 180], [x + w - d, y, 270], [x + w - d, y + h - d, 0], [x, y + h - d, 90]]
            DllCall("gdiplus\GdipAddPathArc", "Ptr", path, "Float", corner[1], "Float", corner[2], "Float", d, "Float", d, "Float", corner[3], "Float", 90)
        DllCall("gdiplus\GdipClosePathFigure", "Ptr", path)
        if brush
            DllCall("gdiplus\GdipFillPath", "Ptr", g, "Ptr", brush, "Ptr", path)
        if pen
            DllCall("gdiplus\GdipDrawPath", "Ptr", g, "Ptr", pen, "Ptr", path)
        DllCall("gdiplus\GdipDeletePath", "Ptr", path)
    }

    ; Arcs around a rectangle, inside x, y, w, h: each about so long, going out so far; pen and brush as with Round
    static Cloud(g, pen, brush, x, y, w, h, length, out) {
        path := 0, DllCall("gdiplus\GdipCreatePath", "Int", 0, "Ptr*", &path), left := x + out, top := y + out, w -= 2 * out, h -= 2 * out
        for side in [{X: left, Y: top, Dx: 1, Dy: 0, Size: w}, {X: left + w, Y: top, Dx: 0, Dy: 1, Size: h}, {X: left + w, Y: top + h, Dx: -1, Dy: 0, Size: w}, {X: left, Y: top + h, Dx: 0, Dy: -1, Size: h}] {
            turn := A_Index * 90 - 180, count := Max(Round(side.Size / length), 1), part := side.Size / count   ; turn: where this side looks to, 0 is right, 90 down
            radius := (part * part / 4 + out * out) / (2 * out), half := 2 * ATan(2 * out / part) * 57.29577951
            Loop count {
                along := (A_Index - 0.5) * part, cx := side.X + side.Dx * along - side.Dy * (radius - out), cy := side.Y + side.Dy * along + side.Dx * (radius - out)
                DllCall("gdiplus\GdipAddPathArc", "Ptr", path, "Float", cx - radius, "Float", cy - radius, "Float", 2 * radius, "Float", 2 * radius, "Float", turn - half, "Float", 2 * half)
            }
        }
        DllCall("gdiplus\GdipClosePathFigure", "Ptr", path)
        if brush
            DllCall("gdiplus\GdipFillPath", "Ptr", g, "Ptr", brush, "Ptr", path)
        if pen
            DllCall("gdiplus\GdipDrawPath", "Ptr", g, "Ptr", pen, "Ptr", path)
        DllCall("gdiplus\GdipDeletePath", "Ptr", path)
    }

    static Points(list) {                                                   ; [[x, y]...] -> PointF array
        data := Buffer(8 * list.Length)
        for point in list
            NumPut("Float", point[1], "Float", point[2], data, (A_Index - 1) * 8)
        return data
    }
    static Lines(g, pen, list) => DllCall("gdiplus\GdipDrawLines", "Ptr", g, "Ptr", pen, "Ptr", Gdip.Points(list), "Int", list.Length)
    static Polygon(g, pen, list) => DllCall("gdiplus\GdipDrawPolygon", "Ptr", g, "Ptr", pen, "Ptr", Gdip.Points(list), "Int", list.Length)
    static FillPolygon(g, brush, list) => DllCall("gdiplus\GdipFillPolygon", "Ptr", g, "Ptr", brush, "Ptr", Gdip.Points(list), "Int", list.Length, "Int", 0)

    static Measure(text, font, size) {                                      ; {W, H} of a text
        area := ""
        static canvas := Picture(1, 1)
        canvas.Graphics((g) => area := Gdip.Text(g, text, font, size, 0, 0, 0))
        return area
    }

    ; The name of a font as Windows shows it (in its own language); "" when it isn't there or can't be drawn: GDI+ takes no bitmap fonts
    static FontName(name) {
        Gdip.Start(), family := 0
        if (name = "" || DllCall("gdiplus\GdipCreateFontFamilyFromName", "WStr", name, "Ptr", 0, "Ptr*", &family))
            return ""
        name := Gdip._FamilyName(family), DllCall("gdiplus\GdipDeleteFontFamily", "Ptr", family)
        return name
    }
    static FontNames() {                                                    ; every font it can draw with
        Gdip.Start(), names := []
        DllCall("gdiplus\GdipNewInstalledFontCollection", "Ptr*", &fonts := 0), DllCall("gdiplus\GdipGetFontCollectionFamilyCount", "Ptr", fonts, "Int*", &count := 0)
        families := Buffer(8 * Max(count, 1), 0), DllCall("gdiplus\GdipGetFontCollectionFamilyList", "Ptr", fonts, "Int", count, "Ptr", families, "Int*", &count)
        Loop count
            if ((name := Gdip._FamilyName(NumGet(families, (A_Index - 1) * 8, "Ptr"))) != "")
                names.Push(name)
        return names
    }
    static _FamilyName(family) {
        DllCall("gdiplus\GdipIsStyleAvailable", "Ptr", family, "Int", 0, "Int*", &regular := 0)   ; a few have only a bold or italic one
        name := Buffer(64, 0), DllCall("gdiplus\GdipGetFamilyName", "Ptr", family, "Ptr", name, "UShort", DllCall("GetUserDefaultUILanguage", "UShort"))
        return regular ? StrGet(name, "UTF-16") : ""
    }

    ; Text at x, y (align 0), or centered around x, y (align 1); size in pixels; outline: a pen for a line around the letters. Returns {W, H}
    static Text(g, text, font, size, brush, x, y, align := 0, bold := false, outline := 0) {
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
            if outline {
                DllCall("gdiplus\GdipCreatePath", "Int", 1, "Ptr*", &path := 0), DllCall("gdiplus\GdipAddPathString", "Ptr", path, "WStr", text, "Int", -1, "Ptr", family, "Int", bold ? 1 : 0, "Float", size, "Ptr", layout, "Ptr", format)
                DllCall("gdiplus\GdipDrawPath", "Ptr", g, "Ptr", outline, "Ptr", path), DllCall("gdiplus\GdipFillPath", "Ptr", g, "Ptr", brush, "Ptr", path), DllCall("gdiplus\GdipDeletePath", "Ptr", path)
            } else
                DllCall("gdiplus\GdipDrawString", "Ptr", g, "WStr", text, "Int", -1, "Ptr", face, "Ptr", layout, "Ptr", format, "Ptr", brush)
        }
        DllCall("gdiplus\GdipDeleteStringFormat", "Ptr", format), DllCall("gdiplus\GdipDeleteFont", "Ptr", face), DllCall("gdiplus\GdipDeleteFontFamily", "Ptr", family)
        return {W: w, H: h}
    }
}

; Text on the clipboard. A_Clipboard throws when another program keeps the clipboard open for longer than #ClipboardTimeout (a second)
class Clip {
    static WaitMs := 3000, Holder := "", Sequence := 0

    ; OpenClipboard, waiting for a program that keeps it open: WeChat, for one, for more than a second (#730). Holder: that program
    static Open() {
        began := A_TickCount, Clip.Holder := ""
        while !DllCall("OpenClipboard", "Ptr", A_ScriptHwnd) {
            try Clip.Holder := WinGetProcessName(DllCall("GetOpenClipboardWindow", "Ptr"))
            if (A_TickCount - began > Clip.WaitMs)
                return (Clip.Tell("the clipboard is kept open by " (Clip.Holder != "" ? Clip.Holder : "another program") ", not copied"), false)
            Sleep(25)
        }
        if (A_TickCount - began > 500)
            Clip.Tell("waited " (A_TickCount - began) " ms for the clipboard, kept open by " (Clip.Holder != "" ? Clip.Holder : "another program"))
        return true
    }

    ; For ALTRun's log. Never a window's title, a text that was read or a file's name (it can have the title in it).
    ; Step: something that went well, only while the debug log is on. Failed: what went wrong, also when it is off ("Report a Problem" has it);
    ; told before a message box is shown, which may stay there for long
    static Step(what) {
        if !Settings.Get("DebugLog")
            return
        if (Screenshot.Opened != "" && Settings.Get("Asked"))               ; with the first step, not when it opened: ALTRun may take a while to answer
            Clip.Tell(Screenshot.Opened, "-ScreenshotStep"), Screenshot.Opened := ""
        Clip.Tell(what, "-ScreenshotStep")
    }
    static Failed(what, e) {
        try Clip.Tell(Clip.FailedText(what, e))
    }
    static FailedText(what, e) => what ": " TextTools.Replace(Trim(TextTools.WithoutPaths(e.Message), " `t`r`n"), "\s+", " ") " (" Type(e) (e.What != "" ? " in " TextTools.WithoutPaths(e.What) : "") ", " TextTools.Replace(e.File, ".*[\\/]") " " e.Line ")"

    ; A line for ALTRun's log, or with "-ScreenshotProblem" also a notice of it on the screen (log: what the log says then): WM_COPYDATA to its window (App._OnCopyData). Not written to the file here: ALTRun keeps that open
    static Tell(what, kind := "-ScreenshotNote", log := "") {
        if !(altrun := Settings.Get("AltRun"))
            return
        text := kind "`n" what "`n" (log != "" ? log "`n" : ""), data := Buffer(StrPut(text, "UTF-16")), StrPut(text, data, "UTF-16")
        copyData := Buffer(A_PtrSize * 3, 0), NumPut("UPtr", 0x414C5452, copyData), NumPut("UInt", data.Size, copyData, A_PtrSize), NumPut("Ptr", data.Ptr, copyData, A_PtrSize * 2)
        DllCall("SendMessageTimeoutW", "Ptr", altrun, "UInt", 0x4A, "Ptr", A_ScriptHwnd, "Ptr", copyData, "UInt", 2, "UInt", 1000, "Ptr*", 0)
    }

    static Write(text) {
        if !Clip.Open()
            return false
        DllCall("CloseClipboard")
        try A_Clipboard := text
        catch
            return false
        return true
    }
    static Read() {
        try return A_Clipboard
        return ""
    }
}
