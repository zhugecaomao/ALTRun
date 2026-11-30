;===============================================================================
; ClipboardData.ahk - images and files on the clipboard (AutoHotkey v2)
;-------------------------------------------------------------------------------
; AutoHotkey's A_Clipboard only handles text; this adds images (saved as / read back from PNG with GDI+) and file lists (CF_HDROP).
;
; Usage:
;   ClipboardData.HasImage() / HasFiles()
;   size := ClipboardData.SaveImage("C:\x.png", &busy)   -> {Width, Height}, "" when there is no image or it fails; busy = true when
;                                                       another program keeps the clipboard open (worth trying again)
;   ClipboardData.SetImage("C:\x.png")                 puts the PNG on the clipboard (CF_DIB), true on success
;   ClipboardData.ReadText(&ok)                         -> the clipboard's text; "" and ok = false when another program keeps it open
;   ClipboardData.Save(&ok)                             -> ClipboardAll() to put back with Write; ok = false (nothing saved) when it is busy
;   ClipboardData.Write(value)                          text or a saved ClipboardAll onto the clipboard; false when it is busy
;   ClipboardData.Files(&ok)                            -> [paths...] (files copied to the clipboard)
;   ClipboardData.SetFiles(["C:\a.txt", "C:\b"])       puts files on the clipboard (Ctrl+V in Explorer pastes the files)
;   ClipboardData.SetFiles(paths, true)                cut: pasting moves the files
;   ClipboardData.StartGdiplus()                       starts GDI+ (only once)
;   ClipboardData.Borrow(ms)                           ALTRun puts temporary content on the clipboard for ms
;   ClipboardData.Borrowed()                           -> true until then (the clipboard history doesn't record it)
;===============================================================================

class ClipboardData {
    static CF_BITMAP := 2, CF_DIB := 8, CF_HDROP := 15
    static _token := 0
    static BorrowedUntil := 0                                               ; A_TickCount until which the clipboard is borrowed

    static Borrow(milliseconds) => ClipboardData.BorrowedUntil := A_TickCount + milliseconds
    static Borrowed() => A_TickCount < ClipboardData.BorrowedUntil

    static HasImage() => (DllCall("IsClipboardFormatAvailable", "UInt", ClipboardData.CF_DIB) || DllCall("IsClipboardFormatAvailable", "UInt", ClipboardData.CF_BITMAP)) ? true : false
    static HasFiles() => DllCall("IsClipboardFormatAvailable", "UInt", ClipboardData.CF_HDROP) ? true : false

    ; A_Clipboard and ClipboardAll() throw "Can't open clipboard for reading / writing" when another program keeps the clipboard open longer
    ; than AutoHotkey waits for it (1 s): WeChat, for one, while it puts a copied picture there (#730). All of ALTRun reads and writes the
    ; clipboard through these three (ProjectTests.ClipboardAccess), which log that and return instead of throwing
    static ReadText(&ok := false) {
        try {
            text := A_Clipboard, ok := true
            return text
        } catch as e {
            ok := false
            ClipboardData._Busy("read", e)
            return ""
        }
    }

    static Save(&ok := false) {
        try {
            saved := ClipboardAll(), ok := true
            return saved
        } catch as e {
            ok := false
            ClipboardData._Busy("save", e)
            return ""
        }
    }

    static Write(value) {
        try {
            A_Clipboard := value
            return true
        } catch as e {
            ClipboardData._Busy("write", e)
            return false
        }
    }

    static _Busy(what, e) => Logger.Warn("Clipboard: can't " what " it, another program keeps it open (" e.Message ")")

    static Files(&ok := false) {
        files := [], ok := true
        if !ClipboardData.HasFiles()
            return files
        for line in StrSplit(ClipboardData.ReadText(&ok), "`n", "`r")      ; for copied files A_Clipboard has one path per line
            if (line != "")
                files.Push(line)
        return files
    }

    ; Reads CF_DIB first (device-independent bitmap, so images put there by other programs work too), then CF_BITMAP.
    ; The clipboard is open only while the raw data is copied out; converting and saving the PNG happen after it is closed, so other programs don't wait
    static SaveImage(file, &busy := false) {
        busy := false
        if !ClipboardData.HasImage() || !ClipboardData.StartGdiplus()
            return ""
        if !ClipboardData._Open() {
            busy := true
            Logger.Warn("Clipboard: can't read the image, another program keeps the clipboard open")
            return ""
        }
        bitmap := 0, dib := ""
        try {
            dib := ClipboardData._CopyDib()
            if (!dib && (hbm := DllCall("GetClipboardData", "UInt", ClipboardData.CF_BITMAP, "Ptr")))   ; the bitmap belongs to the clipboard: don't delete it
                DllCall("gdiplus\GdipCreateBitmapFromHBITMAP", "Ptr", hbm, "Ptr", 0, "Ptr*", &bitmap)
        } finally {
            DllCall("CloseClipboard")
        }
        if IsObject(dib)
            bitmap := ClipboardData._FromDib(dib)
        if !bitmap
            return ""
        width := 0, height := 0
        DllCall("gdiplus\GdipGetImageWidth", "Ptr", bitmap, "UInt*", &width)
        DllCall("gdiplus\GdipGetImageHeight", "Ptr", bitmap, "UInt*", &height)
        clsid := Buffer(16)
        DllCall("ole32\CLSIDFromString", "Str", "{557CF406-1A04-11D3-9A73-0000F81EF32E}", "Ptr", clsid)   ; PNG encoder
        try FileDelete(file)
        status := DllCall("gdiplus\GdipSaveImageToFile", "Ptr", bitmap, "WStr", file, "Ptr", clsid, "Ptr", 0)
        DllCall("gdiplus\GdipDisposeImage", "Ptr", bitmap)
        return status ? "" : {Width: width, Height: height}
    }

    ; Called with the clipboard open: copies the CF_DIB contents into a Buffer (that memory can't be used after the clipboard closes), "" if there is none
    static _CopyDib() {
        if !(hMem := DllCall("GetClipboardData", "UInt", ClipboardData.CF_DIB, "Ptr"))
            return ""
        size := DllCall("GlobalSize", "Ptr", hMem, "UPtr")
        if (size < 40 || !(source := DllCall("GlobalLock", "Ptr", hMem, "Ptr")))
            return ""
        dib := Buffer(size)
        DllCall("RtlMoveMemory", "Ptr", dib, "Ptr", source, "UPtr", size)
        DllCall("GlobalUnlock", "Ptr", hMem)
        return dib
    }

    ; Where the pixels of CF_DIB contents (BITMAPINFO + pixels) start, 0 when the header doesn't match the data: GDI+ reads as many
    ; pixels as the header says, so a header (from another program) claiming more than the data holds would make it read past the end.
    ; Only uncompressed pixels (BI_RGB, BI_BITFIELDS), as programs put them on the clipboard; a size from width x height x bits that the data has
    static DibPixels(dib) {
        if (dib.Size < 40)
            return 0
        headerSize := NumGet(dib, 0, "UInt"), width := NumGet(dib, 4, "Int"), height := NumGet(dib, 8, "Int")
        bitCount := NumGet(dib, 14, "UShort"), compression := NumGet(dib, 16, "UInt"), colorsUsed := NumGet(dib, 32, "UInt")
        if (headerSize < 40 || headerSize > dib.Size || width <= 0 || height = 0 || !(compression = 0 || compression = 3)
            || !(bitCount = 1 || bitCount = 4 || bitCount = 8 || bitCount = 16 || bitCount = 24 || bitCount = 32))
            return 0
        colors := colorsUsed ? colorsUsed : (bitCount <= 8) ? (1 << bitCount) : 0
        masks := (compression = 3 && headerSize = 40) ? 12 : 0              ; BI_BITFIELDS: three color masks follow the header
        pixels := headerSize + masks + colors * 4
        stride := ((width * bitCount + 31) // 32) * 4                       ; each row padded to 4 bytes
        return (colors <= 65536 && pixels + stride * Abs(height) <= dib.Size) ? pixels : 0   ; (Abs: a negative height is top-down)
    }

    ; CF_DIB contents (BITMAPINFO + pixels) -> a GDI+ bitmap, 0 on failure (or when DibPixels finds the header doesn't match the data)
    static _FromDib(dib) {
        info := dib.Ptr
        copy := 0
        if !(offset := ClipboardData.DibPixels(dib))
            return 0
        try {
            source := 0
            if (!DllCall("gdiplus\GdipCreateBitmapFromGdiDib", "Ptr", info, "Ptr", info + offset, "Ptr*", &source) && source) {
                width := 0, height := 0
                DllCall("gdiplus\GdipGetImageWidth", "Ptr", source, "UInt*", &width)
                DllCall("gdiplus\GdipGetImageHeight", "Ptr", source, "UInt*", &height)
                DllCall("gdiplus\GdipCloneBitmapAreaI", "Int", 0, "Int", 0, "Int", width, "Int", height, "Int", 0x22009, "Ptr", source, "Ptr*", &copy)   ; 32bppRGB
                DllCall("gdiplus\GdipDisposeImage", "Ptr", source)
            }
        }
        return copy
    }

    ; CF_DIB goes in (every program understands it); Windows provides CF_BITMAP and the other formats itself
    static SetImage(file) {
        if !FileExist(file) || !ClipboardData.StartGdiplus()
            return false
        bitmap := 0, hbm := 0
        if DllCall("gdiplus\GdipCreateBitmapFromFile", "WStr", file, "Ptr*", &bitmap) || !bitmap
            return false
        DllCall("gdiplus\GdipCreateHBITMAPFromBitmap", "Ptr", bitmap, "Ptr*", &hbm, "UInt", 0xFFFFFFFF)   ; transparent areas become white
        width := 0, height := 0
        DllCall("gdiplus\GdipGetImageWidth", "Ptr", bitmap, "UInt*", &width)
        DllCall("gdiplus\GdipGetImageHeight", "Ptr", bitmap, "UInt*", &height)
        DllCall("gdiplus\GdipDisposeImage", "Ptr", bitmap)
        if !hbm
            return false
        hMem := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", 40 + width * height * 4, "Ptr")
        if !hMem {
            DllCall("DeleteObject", "Ptr", hbm)
            return false
        }
        info := DllCall("GlobalLock", "Ptr", hMem, "Ptr")
        NumPut("UInt", 40, "Int", width, "Int", height, "UShort", 1, "UShort", 32, info)   ; BITMAPINFOHEADER, bottom-up, 32-bit BI_RGB
        hdc := DllCall("GetDC", "Ptr", 0, "Ptr")
        lines := DllCall("GetDIBits", "Ptr", hdc, "Ptr", hbm, "UInt", 0, "UInt", height, "Ptr", info + 40, "Ptr", info, "UInt", 0)
        DllCall("ReleaseDC", "Ptr", 0, "Ptr", hdc)
        DllCall("GlobalUnlock", "Ptr", hMem)
        DllCall("DeleteObject", "Ptr", hbm)
        if (!lines || !ClipboardData._Open()) {
            DllCall("GlobalFree", "Ptr", hMem)
            return false
        }
        DllCall("EmptyClipboard")
        ok := DllCall("SetClipboardData", "UInt", ClipboardData.CF_DIB, "Ptr", hMem, "Ptr")   ; on success the memory belongs to the clipboard
        DllCall("CloseClipboard")
        if !ok
            DllCall("GlobalFree", "Ptr", hMem)
        return ok ? true : false
    }

    ; DROPFILES structure (20 bytes) + a UTF-16 path list ending in two null characters;
    ; cut = true also sets "Preferred DropEffect" = move, so pasting in Explorer / TC moves the files
    static SetFiles(paths, cut := false) {
        size := 20 + 2
        for filePath in paths
            size += (StrLen(filePath) + 1) * 2
        hMem := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", size, "Ptr")  ; GMEM_MOVEABLE | GMEM_ZEROINIT
        if !hMem
            return false
        pointer := DllCall("GlobalLock", "Ptr", hMem, "Ptr")
        NumPut("UInt", 20, pointer)                                         ; pFiles: where the path list starts
        NumPut("Int", 1, pointer + 16)                                      ; fWide: UTF-16
        offset := 20
        for filePath in paths {
            StrPut(filePath, pointer + offset, "UTF-16")
            offset += (StrLen(filePath) + 1) * 2
        }
        DllCall("GlobalUnlock", "Ptr", hMem)
        if !ClipboardData._Open() {
            DllCall("GlobalFree", "Ptr", hMem)
            return false
        }
        DllCall("EmptyClipboard")
        ok := DllCall("SetClipboardData", "UInt", ClipboardData.CF_HDROP, "Ptr", hMem, "Ptr")
        if ok && (hEffect := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", 4, "Ptr")) {
            NumPut("UInt", cut ? 2 : 5, DllCall("GlobalLock", "Ptr", hEffect, "Ptr"))   ; DROPEFFECT_MOVE / COPY | LINK
            DllCall("GlobalUnlock", "Ptr", hEffect)
            if !DllCall("SetClipboardData", "UInt", ClipboardData.DropEffectFormat(), "Ptr", hEffect, "Ptr")
                DllCall("GlobalFree", "Ptr", hEffect)
        }
        DllCall("CloseClipboard")
        if !ok
            DllCall("GlobalFree", "Ptr", hMem)
        return ok ? true : false
    }

    static DropEffectFormat() {
        static format := DllCall("RegisterClipboardFormat", "Str", "Preferred DropEffect", "UInt")
        return format
    }

    ; true when the files on the clipboard were cut (pasting moves them)
    static IsCut() {
        if !DllCall("IsClipboardFormatAvailable", "UInt", ClipboardData.DropEffectFormat()) || !ClipboardData._Open()
            return false
        effect := 0
        if (hMem := DllCall("GetClipboardData", "UInt", ClipboardData.DropEffectFormat(), "Ptr")) && (pointer := DllCall("GlobalLock", "Ptr", hMem, "Ptr")) {
            effect := NumGet(pointer, "UInt")
            DllCall("GlobalUnlock", "Ptr", hMem)
        }
        DllCall("CloseClipboard")
        return (effect & 2) && !(effect & 1)
    }

    ; another program holds the clipboard: wait a moment and retry
    static _Open() {
        Loop 10 {
            if DllCall("OpenClipboard", "Ptr", A_ScriptHwnd)
                return true
            Sleep(20)
        }
        return false
    }

    ; GDI+ needs starting only once (IconCache uses it for image thumbnails too)
    static StartGdiplus() {
        if ClipboardData._token
            return true
        DllCall("LoadLibrary", "Str", "gdiplus")
        input := Buffer(24, 0)
        NumPut("UInt", 1, input)
        token := 0
        DllCall("gdiplus\GdiplusStartup", "Ptr*", &token, "Ptr", input, "Ptr", 0)
        ClipboardData._token := token
        return token ? true : false
    }
}
