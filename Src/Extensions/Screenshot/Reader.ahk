;===============================================================================
; Reader.ahk - the text in a picture, onto the clipboard (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Windows' own text recognition (WindowsOcr; offline, needs a language pack with it). With OCR.ahk of the script library in the Scripts
; folder (Settings.OcrScript) and the user's key for the online recognition set (VOLC_AK, VOLC_SK), that script is used instead.
;===============================================================================
class Reader {
    static Read(shot, area := "") {
        Notice.Show(Words.Get("Reading"), 0, area), began := A_TickCount
        try found := Reader.UsesScript() ? Reader._Script(shot) : Reader.TextOf(WindowsOcr.Read(shot))
        catch as e
            Clip.Failed("the text couldn't be read", e), message := Words.Get("ReadFailed", e.Message)
        else if (found = "")
            message := Words.Get("NoText")
        else
            message := (Clip.Write(found) ? Words.Get("TextCopied", StrLen(found)) : Words.Get("ClipboardBusy", "")) "`n" (StrLen(found) > 200 ? SubStr(found, 1, 200) "..." : found)
        if IsSet(found)
            Clip.Step("text read from " shot.Size ": " StrLen(found) " characters, " (A_TickCount - began) " ms" (Reader.UsesScript() ? ", with OCR.ahk" : ""))
        Notice.Show(message, 0, area), SetTimer(() => ExitApp(), -3000)
    }

    ; Pure function: the lines as one text. Windows puts a space between any two "words", also between Chinese and Japanese characters: those go
    static TextOf(lines) {
        static cjk := "[\x{3000}-\x{303F}\x{3040}-\x{30FF}\x{3400}-\x{4DBF}\x{4E00}-\x{9FFF}\x{F900}-\x{FAFF}\x{FF00}-\x{FFEF}]"
        text := ""
        for line in lines
            text .= (A_Index > 1 ? "`r`n" : "") TextTools.Replace(line.Text, "(?<=" cjk ") +(?=" cjk ")")
        return text
    }

    static UsesScript() => Settings.Get("OcrScript") != "" && FileExist(Settings.Get("OcrScript")) != "" && EnvGet("VOLC_AK") != "" && EnvGet("VOLC_SK") != ""

    ; OCR.ahk reads a file, copies the text itself and says how it went. The files don't stay behind
    static _Script(shot) {
        base := A_Temp "\altrun-shot-" DllCall("GetCurrentProcessId"), image := base ".png", answer := base ".txt"
        OnExit((*) => Reader.Delete(image, answer)), shot.Save(image)
        EnvSet("ALTRUN_OCR_IMAGE", image), Clip.Write(""), SplitPath(A_AhkPath, &exe)
        try RunWait(A_ComSpec ' /c ""' A_AhkPath '"' (TextTools.Match(exe, "i)^AutoHotkey") ? "" : " /script") ' "' Settings.Get("OcrScript") '" > "' answer '""', , "Hide")
        return Clip.Read()
    }
    static Delete(files*) {
        for path in files
            try FileDelete(path)
    }

    ;--- what shouldn't be seen ---------------------------------------------
    ; The places of e-mail addresses and phone numbers in a picture -> [{X, Y, W, H}...]; "" when it could not be read
    static Private(shot) {
        try lines := WindowsOcr.Read(shot)
        catch
            return ""
        rows := ""
        for line in lines {
            index := A_Index
            for word in line.Words
                rows .= index "`t" word.X "`t" word.Y "`t" word.W "`t" word.H "`t" word.Text "`n"
        }
        return Reader.PrivateIn(rows)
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
                while (pos := TextTools.Match(text, pattern, &m, pos)) {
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
        text := Trim(text), digits := StrLen(TextTools.Replace(text, "\D"))
        return (digits >= 8 && digits <= 15) && (SubStr(text, 1, 1) = "+"
            || TextTools.Match(text, "^([3689]\d{3}[ -]?\d{4}|1[3-9]\d[ -]?\d{4}[ -]?\d{4}|\(?[2-9]\d\d\)?[ -]\d{3}-\d{4}|\(?0\d{1,3}\)?[ -]?\d{3,4}[ -]?\d{4})$"))
    }
}
