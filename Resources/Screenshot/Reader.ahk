;===============================================================================
; Reader.ahk - the text in a picture, onto the clipboard (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Windows' own text recognition (offline; needs a language pack with it), through PowerShell. With OCR.ahk of the script library in the
; Scripts folder (Settings.OcrScript) that is used instead: it can read online too, with the user's key.
;===============================================================================
class Reader {
    static Read(shot, area) {
        base := A_Temp "\altrun-shot-" DllCall("GetCurrentProcessId"), image := base ".png", answer := base ".txt"
        OnExit((*) => Reader.Delete(image, answer))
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

    static _Windows(image, answer) {
        script := ""
        for name, value in Map("Image", image, "Out", answer, "Lang", EnvGet("ALTRUN_OCR_LANG"))
            script .= "$" name " = '" StrReplace(value, "'", "''") "'`n"
        try RunWait("powershell.exe -NoProfile -NonInteractive -EncodedCommand " Reader._Base64(script Reader._Engine()), , "Hide")
        found := ""
        try found := FileRead(answer, "UTF-8")
        return (SubStr(found, 1, 3) = "OK:") ? SubStr(found, 4) : (found = "") ? "ERROR: PowerShell" : found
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

    static _Engine() {
        return "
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
    }
}
