;===============================================================================
; WindowsOcr.ahk - Windows' text recognition, Windows.Media.Ocr (Windows 10 and later), called directly (AutoHotkey v2)
;-------------------------------------------------------------------------------
;   WindowsOcr.Read(picture)   -> [{Text, Words: [{X, Y, W, H, Text}...]}...], a line each; throws when it can't read
; Without PowerShell and without a file: the pixels go from memory to Windows. The numbers in the calls are the places of the methods in
; the interfaces (windows.media.ocr.h, windows.graphics.imaging.h...): 0-5 belong to IInspectable.
; The language: ALTRUN_OCR_LANG (e.g. en-US), else those of the Windows user.
;===============================================================================
class WindowsOcr {
    static MostRows := 4000, TimeoutMs := 30000

    static Read(shot) {
        statics := WindowsOcr._Factory("Windows.Media.Ocr.OcrEngine", "{5BFFA85A-3384-3540-9940-699120D428A8}")
        engine := WindowsOcr._Engine(statics), ComCall(6, statics, "UInt*", &most := 0), lines := [], top := 0   ; MaxImageDimension
        if (shot.W > most)
            throw Error("The picture is wider than " most " pixels.")
        DllCall("GdiFlush")
        while (top < shot.H)                                                ; a long picture in pieces
            rows := WindowsOcr._PieceRows(shot, top, Min(most, WindowsOcr.MostRows)), WindowsOcr._ReadPiece(engine, shot, top, rows, lines), top += rows
        return lines
    }

    static _Engine(statics) {
        engine := 0
        if ((name := EnvGet("ALTRUN_OCR_LANG")) != "") {
            try {
                ComCall(6, WindowsOcr._Factory("Windows.Globalization.Language", "{9B0252AC-0C27-44F8-B792-9793FB66C63E}"), "Ptr", HString(name), "Ptr*", &p := 0), language := ComValue(13, p)
                ComCall(9, statics, "Ptr", language, "Ptr*", &engine)       ; TryCreateFromLanguage
            }
        }
        if !engine
            ComCall(10, statics, "Ptr*", &engine)                           ; TryCreateFromUserProfileLanguages
        if !engine
            throw Error("No OCR language pack is installed for the current user languages.")
        return ComValue(13, engine)
    }

    ; How many rows from top on to read together: at most this many, ending at a row of one color, so no text is cut
    static _PieceRows(shot, top, most) {
        if (shot.H - top <= most)
            return shot.H - top
        line := shot.W * 4
        Loop most // 4 {
            row := shot.Bits + (top + most - A_Index) * line
            if (DllCall("ntdll\RtlCompareMemory", "Ptr", row, "Ptr", row + 4, "UPtr", line - 4, "UPtr") = line - 4)
                return most - A_Index + 1
        }
        return most
    }

    static _ReadPiece(engine, shot, top, rows, lines) {
        size := shot.W * 4 * rows
        ComCall(6, WindowsOcr._Factory("Windows.Storage.Streams.Buffer", "{71AF914D-C10F-484B-BC50-14BC623B3A27}"), "UInt", size, "Ptr*", &p := 0), bytes := ComValue(13, p)
        ComCall(8, bytes, "UInt", size), ComCall(3, ComObjQuery(bytes, "{905A0FEF-BC53-11DF-8C49-001E4FC686DA}"), "Ptr*", &pixels := 0)   ; its length; IBufferByteAccess
        DllCall("RtlMoveMemory", "Ptr", pixels, "Ptr", shot.Bits + top * shot.W * 4, "UPtr", size)
        ; CreateCopyFromBufferWithAlpha: Bgra8, alpha ignored (it is 0 in a picture of the screen)
        ComCall(10, WindowsOcr._Factory("Windows.Graphics.Imaging.SoftwareBitmap", "{DF0385DB-672F-4A9D-806E-C2442F343E86}"), "Ptr", bytes, "Int", 87, "Int", shot.W, "Int", rows, "Int", 2, "Ptr*", &p := 0)
        bitmap := ComValue(13, p), ComCall(6, engine, "Ptr", bitmap, "Ptr*", &p := 0), result := WindowsOcr._Wait(ComValue(13, p))
        ComCall(6, result, "Ptr*", &p := 0), found := ComValue(13, p), ComCall(7, found, "UInt*", &count := 0)
        Loop count {
            ComCall(6, found, "UInt", A_Index - 1, "Ptr*", &p := 0), item := ComValue(13, p), line := {Text: WindowsOcr._Text(item, 7), Words: []}
            ComCall(6, item, "Ptr*", &p := 0), parts := ComValue(13, p), ComCall(7, parts, "UInt*", &many := 0)
            Loop many {
                ComCall(6, parts, "UInt", A_Index - 1, "Ptr*", &p := 0), word := ComValue(13, p), box := Buffer(16), ComCall(6, word, "Ptr", box)
                line.Words.Push({X: Round(NumGet(box, 0, "Float")), Y: top + Round(NumGet(box, 4, "Float")), W: Round(NumGet(box, 8, "Float")), H: Round(NumGet(box, 12, "Float")), Text: WindowsOcr._Text(word, 7)})
            }
            lines.Push(line)
        }
    }

    ; The result of an IAsyncOperation, looked for now and then: the mouse and the keys work meanwhile
    static _Wait(operation) {
        info := ComObjQuery(operation, "{00000036-0000-0000-C000-000000000046}"), started := A_TickCount   ; IAsyncInfo
        loop {
            ComCall(7, info, "Int*", &status := 0)
            if status                                                       ; 1 done, 2 canceled, 3 failed
                break
            if (A_TickCount - started > WindowsOcr.TimeoutMs)
                throw (ComCall(9, info), TimeoutError("Windows didn't answer in " WindowsOcr.TimeoutMs // 1000 " seconds."))
            Sleep(10)
        }
        if (status != 1)
            throw (ComCall(8, info, "Int*", &code := 0), OSError(code))
        ComCall(8, operation, "Ptr*", &p := 0)
        return ComValue(13, p)
    }

    static _Factory(name, interface) {
        if (code := DllCall("combase\RoGetActivationFactory", "Ptr", HString(name), "Ptr", Guid(interface), "Ptr*", &p := 0, "Int"))
            throw OSError(code)
        return ComValue(13, p)
    }
    static _Text(object, method) {
        text := HString(), ComCall(method, object, "Ptr*", &p := 0), text.Ptr := p
        return StrGet(DllCall("combase\WindowsGetStringRawBuffer", "Ptr", p, "UInt*", &length := 0, "Ptr"), length, "UTF-16")
    }
}

class HString {
    Ptr := 0
    __New(text := "") {
        if (text != "")
            DllCall("combase\WindowsCreateString", "WStr", text, "UInt", StrLen(text), "Ptr*", &p := 0, "HRESULT"), this.Ptr := p
    }
    __Delete() => DllCall("combase\WindowsDeleteString", "Ptr", this.Ptr)
}
