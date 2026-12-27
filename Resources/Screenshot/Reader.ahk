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
