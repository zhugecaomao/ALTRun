; @altrun.title          OCR - screenshot to clipboard
; @altrun.keyword        ocr
; @altrun.mode           silent
; @altrun.description    Select a screen area and copy its text to the clipboard: online OCR (Volcengine) with a key, else offline Windows OCR. Reading text offline is built into ALTRun since 2027.01.02: this script is for the online OCR
; @altrun.description_zh 框选屏幕区域, 识别出的文字复制到剪贴板: 有密钥用在线 OCR (火山引擎), 否则用离线的 Windows OCR. ALTRun 2027.01.02 起自带离线识别, 要在线识别时才需要这个脚本
; @altrun.network        visual.volcengineapi.com
; @altrun.requires       Optional: VOLC_AK / VOLC_SK in Preferences → Variables for online OCR (screenshots go to Volcengine); offline: an OCR language pack
; @altrun.requires_zh    可选: 在线 OCR 在 偏好设置 → 环境变量 里设 VOLC_AK / VOLC_SK (截图会上传到火山引擎); 离线需要 OCR 语言包
; @altrun.version        2027.01.02
; @altrun.author         sfcboy
;
; HOW TO USE / 用法
;   Recommended: Preferences > Hotkeys > Add..., action "script:OCR.ahk", e.g. Ctrl+Alt+O.
;   Press the hotkey, drag over the text on screen, release: the text is copied to your clipboard and a notification shows how many characters were found. Press Esc to cancel.
;   The hotkey starts region selection immediately - it does not press Ctrl+C on the current window (safe in CAD, where Ctrl+C is "copy object").
;   Or type "ocr" in ALTRun and press Enter.
;   推荐: 偏好设置 > 热键 > 添加, 动作选 "script:OCR.ahk" (例如 Ctrl+Alt+O). 按热键后直接拖拽框选屏幕上的文字, 松开即复制到剪贴板并通知字符数; Esc 取消. 按热键会直接开始框选, 不会读取当前窗口的选中内容 (在 CAD 里不会触发复制对象命令). 也可以在 ALTRun 里输入 "ocr" 回车.
;
; LANGUAGE / 语言
;   Set ALTRUN_OCR_LANG to force a language tag for the offline engine, e.g. zh-Hans-CN, en-US, ja (empty = Windows user-profile languages; the online engine ignores it).
;   可用 ALTRUN_OCR_LANG 指定离线引擎的识别语言, 留空则用系统语言 (在线引擎忽略此设置).
;   All settings here (VOLC_AK, VOLC_SK, ALTRUN_OCR_ENGINE, ALTRUN_OCR_LANG) are read from the process environment (where ALTRun's Preferences → Variables are), then from HKCU\Environment, so a user variable needs no ALTRun restart.
;   这里的设置都先从进程环境读 (ALTRun 偏好设置 → 环境变量 里的就在这里), 读不到再从注册表 HKCU\Environment 读, 改了用户环境变量不用重启 ALTRun.
; ENGINE / 引擎
;   Default engine is online (Volcengine OCRNormal, visual.volcengineapi.com) for much better accuracy.
;   Setup: add VOLC_AK and VOLC_SK in ALTRun's Preferences → Variables (kept as plain text in ALTRun.json). Windows user variables of these names still work and come first.
;   Use a dedicated IAM sub-user allowed only for OCR calls; do not use the main account's keys. Screenshots are uploaded to Volcengine - do not use this on confidential drawings.
;   No Python / pip / volcengine SDK required: the Volcengine V4 signature and the HTTP call are done in PowerShell (built into Windows).
;   If VOLC_AK / VOLC_SK are unset, or the online call fails (no network, bad key,
;   quota exhausted, no answer within 15 s), it falls back to the offline Windows OCR engine;
;   the notification then says why. Force offline with ALTRUN_OCR_ENGINE=windows.
;   The offline engine is part of Windows 10 and later; it is called directly, without PowerShell and without saving the picture.
;   默认用在线引擎 (火山引擎 OCRNormal, visual.volcengineapi.com), 准确率更高.
;   配置: 在 ALTRun 偏好设置 → 环境变量 里添加 VOLC_AK / VOLC_SK (以明文存在 ALTRun.json 里). 已设成 Windows 用户环境变量的仍然能用, 而且优先.
;   建议用只授权 OCR 的 IAM 子用户, 不要用主账号密钥; 截图会上传到火山引擎, 涉密图纸请勿使用.
;   不需要 Python / pip / volcengine SDK - V4 签名和 HTTP 调用都在 Windows 自带的 PowerShell 里完成.
;   未设置密钥或在线识别失败 (断网/密钥错/额度用尽/15 秒没有响应) 时自动回退到离线 Windows OCR, 通知里会写原因. 设 ALTRUN_OCR_ENGINE=windows 可强制离线.
;   离线引擎是 Windows 10 起自带的, 脚本直接调用它, 不经过 PowerShell, 图片也不存成文件.
; TESTING / 测试
;   ALTRUN_OCR_IMAGE = a PNG file: recognize it instead of selecting a screen area (used by the CI checks).
;   ALTRUN_OCR_IMAGE 设为一个 PNG 文件时识别这个文件, 不框选屏幕 (CI 检查用).
;
#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; run again before the last run ended: no AutoHotkey "already running" prompt
#NoTrayIcon

; ALTRun (and AutoHotkey) are system DPI aware: on a monitor whose scale differs from the primary one, mouse and window
; coordinates are scaled while the screen DC is not, so the blue box and the captured area drift apart. Per-monitor
; aware (Windows 10 1607+) makes all of them physical pixels; it must be set before the overlay windows are created.
try DllCall("SetThreadDpiAwarenessContext", "Ptr", -4, "Ptr")   ; DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2

;-------------------------------------------------------------------------------
; Config
;-------------------------------------------------------------------------------
ak := ReadUserEnv("VOLC_AK")
sk := ReadUserEnv("VOLC_SK")
; Inject into this process so the child PowerShell inherits them (never on its command line, which other programs can read).
if (ak != "")
    EnvSet("VOLC_AK", ak)
if (sk != "")
    EnvSet("VOLC_SK", sk)

engine := ReadUserEnv("ALTRUN_OCR_ENGINE")
if (engine = "")
    engine := "online"                               ; online OCR is far more accurate than Windows OCR
fallbackReason := ""                                ; empty = no fallback; otherwise why offline OCR was used
if (engine = "online" && (ak = "" || sk = "")) {
    engine := "windows"                             ; no credentials -> silently use offline OCR
    fallbackReason := "no API key"
}
lang := ReadUserEnv("ALTRUN_OCR_LANG")

; Temporary files, only for the online engine. Every name includes this process' PID, so two concurrent runs never collide.
; Both are removed on exit (including on error / Esc). The engine is passed with -EncodedCommand, so no .ps1 is written.
pid := DllCall("GetCurrentProcessId")                ; AHK v2 has no built-in PID variable; ask Windows directly
tmpPng := A_Temp "\altrun-ocr-" pid ".png"
tmpTxt := A_Temp "\altrun-ocr-" pid ".txt"
OnExit(CleanupTemp)

image := EnvGet("ALTRUN_OCR_IMAGE")                  ; for tests: recognize this file instead of a screen area
if (image = "") {
    ; No @altrun.selection / argument, so ALTRun never passes a file to this script.
    ; Always start by selecting a screen region.
    if !SelectRegion(&x, &y, &w, &h)                 ; Esc or a too-small selection cancels silently
        ExitApp
    if !(bitmap := CaptureRegion(x, y, w, h))
        Fail("Could not capture the screen")
} else if !FileExist(image) {
    Fail("ALTRUN_OCR_IMAGE not found: " image)
} else if !(bitmap := OpenImage(image)) {
    Fail("ALTRUN_OCR_IMAGE is not a picture: " image)
}

text := Ocr(bitmap, image, lang)

if (text = "") {
    FileAppend("OCR: no text found" (fallbackReason != "" ? " (offline - " fallbackReason ")" : ""), "*", "UTF-8-RAW")
    ExitApp
}

A_Clipboard := text                                  ; the result is ready to paste anywhere
; Keep the notification pure ASCII. ALTRun's ChildProcess decodes stdout as UTF-8
; only when the whole buffer is valid UTF-8; other bytes can force an OEM/GBK
; decode and garble Chinese. The full recognized text is on the clipboard already.
notice := "OCR copied " StrLen(text) " chars - result on clipboard"
if (fallbackReason != "")
    notice .= " (offline - " fallbackReason ")"
FileAppend(notice, "*", "UTF-8-RAW")                 ; silent mode shows the last line as a notification

;-------------------------------------------------------------------------------
; A setting from the process environment, else from HKCU\Environment: Windows does not refresh a running process'
; environment after a user variable is set, so ALTRun (and this script, its child) would not see a new value until restarted.
;-------------------------------------------------------------------------------
ReadUserEnv(name) {
    value := EnvGet(name)
    if (value = "")
        try value := RegRead("HKEY_CURRENT_USER\Environment", name)
    return value
}

;-------------------------------------------------------------------------------
; Remove our own temporary files on every exit path (success, error, Esc).
;-------------------------------------------------------------------------------
CleanupTemp(*) {
    global tmpPng, tmpTxt
    try FileDelete(tmpPng)
    try FileDelete(tmpTxt)
}

;-------------------------------------------------------------------------------
; Select a screen region with a translucent overlay; returns false when cancelled
; -DPIScale keeps the blue box aligned with the captured area at non-100% scaling.
;-------------------------------------------------------------------------------
SelectRegion(&x, &y, &w, &h) {
    ; Virtual-screen bounds, so all monitors are covered
    vx := DllCall("GetSystemMetrics", "Int", 76)     ; SM_XVIRTUALSCREEN
    vy := DllCall("GetSystemMetrics", "Int", 77)     ; SM_YVIRTUALSCREEN
    vw := DllCall("GetSystemMetrics", "Int", 78)     ; SM_CXVIRTUALSCREEN
    vh := DllCall("GetSystemMetrics", "Int", 79)     ; SM_CYVIRTUALSCREEN

    bg := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale", "ALTRun OCR Selection")
    bg.BackColor := "000000"
    bg.Show("x" vx " y" vy " w" vw " h" vh)
    WinSetTransparent(90, bg.Hwnd)

    sel := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale", "ALTRun OCR Region")
    sel.BackColor := "00AAFF"
    sel.Show("x" vx " y" vy " w1 h1 NoActivate")
    WinSetTransparent(70, sel.Hwnd)

    CoordMode("Mouse", "Screen")
    dragging := false
    sx := 0, sy := 0, mx := 0, my := 0
    while true {
        if GetKeyState("Esc", "P") {
            bg.Destroy(), sel.Destroy()
            return false
        }
        MouseGetPos(&mx, &my)
        if GetKeyState("LButton", "P") {
            if !dragging {
                dragging := true, sx := mx, sy := my
            }
            rx := Min(sx, mx), ry := Min(sy, my)
            rw := Abs(mx - sx), rh := Abs(my - sy)
            if (rw > 0 && rh > 0)
                sel.Show("x" rx " y" ry " w" rw " h" rh " NoActivate")
        } else if dragging {
            break
        }
        Sleep(10)
    }
    bg.Destroy(), sel.Destroy()
    ; The desktop is composed asynchronously: without waiting for the next frame the capture can still contain
    ; the dark overlay, which lowers the contrast the OCR engines see
    try DllCall("dwmapi\DwmFlush")
    x := Min(sx, mx), y := Min(sy, my)
    w := Abs(mx - sx), h := Abs(my - sy)
    return (w >= 5 && h >= 5)                        ; ignore accidental clicks
}

;-------------------------------------------------------------------------------
; Pictures are GDI+ bitmaps, kept in memory until the script ends
;-------------------------------------------------------------------------------
StartGdip() {
    static token := 0
    if !token {
        DllCall("LoadLibrary", "Str", "gdiplus")
        input := Buffer(24, 0)
        NumPut("UInt", 1, input)
        DllCall("gdiplus\GdiplusStartup", "Ptr*", &token, "Ptr", input, "Ptr", 0)
    }
}

; A screen rectangle; 0 when it fails
CaptureRegion(x, y, w, h) {
    StartGdip()
    hdcScreen := DllCall("GetDC", "Ptr", 0, "Ptr")
    hdcMem := DllCall("CreateCompatibleDC", "Ptr", hdcScreen, "Ptr")
    hbm := DllCall("CreateCompatibleBitmap", "Ptr", hdcScreen, "Int", w, "Int", h, "Ptr")
    old := DllCall("SelectObject", "Ptr", hdcMem, "Ptr", hbm, "Ptr")
    copied := DllCall("BitBlt", "Ptr", hdcMem, "Int", 0, "Int", 0, "Int", w, "Int", h
        , "Ptr", hdcScreen, "Int", x, "Int", y, "UInt", 0x40CC0020)
    DllCall("SelectObject", "Ptr", hdcMem, "Ptr", old)
    DllCall("DeleteDC", "Ptr", hdcMem)
    DllCall("ReleaseDC", "Ptr", 0, "Ptr", hdcScreen)
    picture := 0
    if copied
        DllCall("gdiplus\GdipCreateBitmapFromHBITMAP", "Ptr", hbm, "Ptr", 0, "Ptr*", &picture)
    DllCall("DeleteObject", "Ptr", hbm)
    return picture
}

OpenImage(file) {
    StartGdip()
    DllCall("gdiplus\GdipCreateBitmapFromFile", "WStr", file, "Ptr*", &picture := 0)
    return picture
}

SavePng(picture, file) {
    clsid := Buffer(16)
    DllCall("ole32\CLSIDFromString", "Str", "{557CF406-1A04-11D3-9A73-0000F81EF32E}", "Ptr", clsid)
    try FileDelete(file)
    return DllCall("gdiplus\GdipSaveImageToFile", "Ptr", picture, "WStr", file, "Ptr", clsid, "Ptr", 0) = 0
}

;-------------------------------------------------------------------------------
; Run OCR and return its text; imagePath: the picture's file, "" when it is only in memory. If the online engine fails
; (network down, bad key, quota exhausted, ...), automatically retry with the offline Windows engine.
; Returns a blank string only when the engine that ran found no text.
;-------------------------------------------------------------------------------
Ocr(picture, imagePath, lang) {
    global engine, fallbackReason
    switch engine {
        case "windows":
            return RunWindowsOcr(picture, lang)
        case "online":
            try
                return RunOnlineOcr(picture, imagePath)
            catch as e
                fallbackReason := "online failed: " Ascii(e.Message)   ; e.g. a wrong key or used-up quota, which the user can fix
            return RunWindowsOcr(picture, lang)
        default:
            Fail("Unknown ALTRUN_OCR_ENGINE: " engine)
    }
}

; Run the online engine. Throws on any failure so Ocr() can catch and fall back.
RunOnlineOcr(picture, imagePath) {
    global tmpPng
    if (imagePath = "" && !SavePng(picture, imagePath := tmpPng))
        throw Error("could not write the picture")
    result := RunEngine(OnlineEngineSource(), Map("Image", imagePath))
    if (result = "")
        throw Error("no answer")
    if SubStr(result, 1, 7) = "ERROR: "
        throw Error(SubStr(result, 8))
    return SubStr(result, 4)                         ; after the "OK:" marker, so an empty result isn't taken for a crash
}

; Run the offline Windows OCR engine. Kept separate so it can be reused as a fallback.
RunWindowsOcr(picture, lang) {
    try
        return WindowsOcr.Text(picture, lang)
    catch as e
        Fail(e.Message)
}

;-------------------------------------------------------------------------------
; Windows' own text recognition, Windows.Media.Ocr, called directly. The numbers in the calls are the places of the
; methods in the interfaces (windows.media.ocr.h, windows.graphics.imaging.h...): 0-5 belong to IInspectable.
; ALTRun's built-in screenshots do the same (Src\Extensions\Screenshot\WindowsOcr.ahk).
;-------------------------------------------------------------------------------
class WindowsOcr {
    static TimeoutMs := 30000

    static Text(picture, lang) {
        static cjk := "[\x{3000}-\x{30FF}\x{3400}-\x{4DBF}\x{4E00}-\x{9FFF}\x{F900}-\x{FAFF}\x{FF00}-\x{FFEF}]"
        statics := WindowsOcr.Factory("Windows.Media.Ocr.OcrEngine", "{5BFFA85A-3384-3540-9940-699120D428A8}")
        engine := WindowsOcr.EngineFor(statics, lang)
        DllCall("gdiplus\GdipGetImageWidth", "Ptr", picture, "UInt*", &w := 0)
        DllCall("gdiplus\GdipGetImageHeight", "Ptr", picture, "UInt*", &h := 0)
        ComCall(6, statics, "UInt*", &most := 0)     ; MaxImageDimension
        if (Max(w, h) > most)
            throw Error("The area is larger than " most " pixels")
        ComCall(6, engine, "Ptr", WindowsOcr.SoftwareBitmap(picture, w, h), "Ptr*", &p := 0)   ; RecognizeAsync
        result := WindowsOcr.Wait(ComValue(13, p))
        ComCall(6, result, "Ptr*", &p := 0), lines := ComValue(13, p)
        ComCall(7, lines, "UInt*", &count := 0)
        text := ""
        Loop count {
            ComCall(6, lines, "UInt", A_Index - 1, "Ptr*", &p := 0), line := ComValue(13, p)
            part := HString()
            ComCall(7, line, "Ptr*", &p := 0), part.Ptr := p
            ; Windows puts a space between any two "words", also between Chinese and Japanese characters: those go
            text .= (A_Index > 1 ? "`r`n" : "") RegExReplace(part.Text, "(?<=" cjk ") +(?=" cjk ")")
        }
        return text
    }

    ; lang when it is set and Windows can read it, else the languages of the Windows user
    static EngineFor(statics, lang) {
        engine := 0
        if (lang != "")
            try {
                ComCall(6, WindowsOcr.Factory("Windows.Globalization.Language", "{9B0252AC-0C27-44F8-B792-9793FB66C63E}")
                    , "Ptr", HString(lang), "Ptr*", &p := 0), language := ComValue(13, p)
                ComCall(9, statics, "Ptr", language, "Ptr*", &engine)   ; TryCreateFromLanguage
            }
        if !engine
            ComCall(10, statics, "Ptr*", &engine)    ; TryCreateFromUserProfileLanguages
        if !engine
            throw Error("No OCR language pack is installed for the current user languages.")
        return ComValue(13, engine)
    }

    ; GDI+ writes the pixels straight into the buffer that Windows reads
    static SoftwareBitmap(picture, w, h) {
        size := w * h * 4
        ComCall(6, WindowsOcr.Factory("Windows.Storage.Streams.Buffer", "{71AF914D-C10F-484B-BC50-14BC623B3A27}")
            , "UInt", size, "Ptr*", &p := 0), bytes := ComValue(13, p)
        ComCall(8, bytes, "UInt", size)              ; its length
        ComCall(3, ComObjQuery(bytes, "{905A0FEF-BC53-11DF-8C49-001E4FC686DA}"), "Ptr*", &pixels := 0)   ; IBufferByteAccess
        data := Buffer(32, 0)                        ; BitmapData
        NumPut("UInt", w, "UInt", h, "Int", w * 4, "Int", 0x26200A, "Ptr", pixels, data)
        if status := DllCall("gdiplus\GdipBitmapLockBits", "Ptr", picture, "Ptr", 0, "UInt", 5, "Int", 0x26200A, "Ptr", data)   ; read, into my buffer; 32bppARGB
            throw Error("Could not read the picture (GDI+ " status ")")
        DllCall("gdiplus\GdipBitmapUnlockBits", "Ptr", picture, "Ptr", data)
        ; CreateCopyFromBufferWithAlpha: Bgra8, alpha ignored (it is 0 in a picture of the screen)
        ComCall(10, WindowsOcr.Factory("Windows.Graphics.Imaging.SoftwareBitmap", "{DF0385DB-672F-4A9D-806E-C2442F343E86}")
            , "Ptr", bytes, "Int", 87, "Int", w, "Int", h, "Int", 2, "Ptr*", &p := 0)
        return ComValue(13, p)
    }

    ; The result of an IAsyncOperation
    static Wait(operation) {
        info := ComObjQuery(operation, "{00000036-0000-0000-C000-000000000046}"), started := A_TickCount   ; IAsyncInfo
        loop {
            ComCall(7, info, "Int*", &status := 0)
            if status                                ; 1 done, 2 canceled, 3 failed
                break
            if (A_TickCount - started > WindowsOcr.TimeoutMs)
                throw Error("Windows OCR did not answer in " WindowsOcr.TimeoutMs // 1000 " seconds")
            Sleep(10)
        }
        if (status != 1)
            throw (ComCall(8, info, "Int*", &code := 0), OSError(code))
        ComCall(8, operation, "Ptr*", &p := 0)
        return ComValue(13, p)
    }

    static Factory(name, interface) {
        iid := Buffer(16)
        DllCall("ole32\CLSIDFromString", "WStr", interface, "Ptr", iid)
        if code := DllCall("combase\RoGetActivationFactory", "Ptr", HString(name), "Ptr", iid, "Ptr*", &p := 0, "Int")
            throw OSError(code)
        return ComValue(13, p)
    }
}

class HString {
    Ptr := 0
    __New(text := "") {
        if (text != "")
            DllCall("combase\WindowsCreateString", "WStr", text, "UInt", StrLen(text), "Ptr*", &p := 0, "HRESULT"), this.Ptr := p
    }
    __Delete() => DllCall("combase\WindowsDeleteString", "Ptr", this.Ptr)
    Text => StrGet(DllCall("combase\WindowsGetStringRawBuffer", "Ptr", this.Ptr, "UInt*", &length := 0, "Ptr"), length, "UTF-16")
}

; Run a PowerShell engine with its parameters as variables in front of it; returns what it wrote to tmpTxt, or "" when
; it wrote nothing. -EncodedCommand (Base64 of UTF-16) carries any path safely and needs no .ps1 file or execution policy;
; the engine is about 4 KB, so the command line stays far below Windows' 32767-character limit.
RunEngine(source, params) {
    global tmpTxt
    try FileDelete(tmpTxt)
    params["Out"] := tmpTxt
    script := ""
    for name, value in params                        ; PowerShell also ends a single-quoted string at curly single quotes
        script .= "$" name " = '" RegExReplace(value, "['\x{2018}\x{2019}\x{201A}\x{201B}]", "$0$0") "'`n"
    RunWait("powershell.exe -NoProfile -NonInteractive -EncodedCommand " Base64Utf16(script source), , "Hide")
    return FileExist(tmpTxt) ? FileRead(tmpTxt, "UTF-8") : ""
}

Base64Utf16(text) {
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

;-------------------------------------------------------------------------------
; The embedded online OCR (Volcengine OCRNormal) engine; $Image and $Out are set in front of it.
; It signs the request with Volcengine's V4 HMAC-SHA256 scheme and calls the API
; directly, so no Python / SDK is needed. Pure PowerShell, pure ASCII source.
;-------------------------------------------------------------------------------
OnlineEngineSource() {
    return "
(
$ErrorActionPreference = 'Stop'
# English .NET error messages avoid mojibake when ALTRun decodes stdout as GBK.
[System.Threading.Thread]::CurrentThread.CurrentUICulture = 'en-US'
$lf = [string][char]10
function Get-Hex([byte[]]$b) { ($b | ForEach-Object { $_.ToString('x2') }) -join '' }
function HmacBytes([byte[]]$key, [string]$data) {
  $h = [System.Security.Cryptography.HMACSHA256]::new()
  $h.Key = $key
  $h.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($data))
}
function Sha256Hex([string]$data) {
  $s = [System.Security.Cryptography.SHA256]::Create()
  Get-Hex $s.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($data))
}
try {
  $ak = $env:VOLC_AK
  $sk = $env:VOLC_SK
  if (-not $ak -or -not $sk) { throw 'VOLC_AK / VOLC_SK not set' }
  $service = 'cv'
  $region = 'cn-north-1'
  $hostName = 'visual.volcengineapi.com'
  $bytes = [System.IO.File]::ReadAllBytes($Image)
  $b64 = [Convert]::ToBase64String($bytes)
  $body = 'image_base64=' + [System.Net.WebUtility]::UrlEncode($b64)
  $bodyHash = Sha256Hex $body
  $utc = (Get-Date).ToUniversalTime()
  $date = $utc.ToString('yyyyMMdd')
  $xdate = $date + 'T' + $utc.ToString('HHmmss') + 'Z'
  $scope = $date + '/' + $region + '/' + $service + '/request'
  $signedHeaders = 'content-type;host;x-content-sha256;x-date'
  $signedStr = 'content-type:application/x-www-form-urlencoded' + $lf +
    'host:' + $hostName + $lf +
    'x-content-sha256:' + $bodyHash + $lf +
    'x-date:' + $xdate + $lf
  $canonical = 'POST' + $lf + '/' + $lf +
    'Action=OCRNormal&Version=2020-08-26' + $lf +
    $signedStr + $lf + $signedHeaders + $lf + $bodyHash
  $hashedCanon = Sha256Hex $canonical
  $signingStr = 'HMAC-SHA256' + $lf + $xdate + $lf + $scope + $lf + $hashedCanon
  $kDate = HmacBytes ([System.Text.Encoding]::UTF8.GetBytes($sk)) $date
  $kRegion = HmacBytes $kDate $region
  $kService = HmacBytes $kRegion $service
  $kSigning = HmacBytes $kService 'request'
  $signature = Get-Hex (HmacBytes $kSigning $signingStr)
  $auth = 'HMAC-SHA256 Credential=' + $ak + '/' + $scope + ', SignedHeaders=' + $signedHeaders + ', Signature=' + $signature
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  $url = 'https://' + $hostName + '/?Action=OCRNormal&Version=2020-08-26'
  # HttpWebRequest instead of Invoke-RestMethod: on HTTP errors the latter
  # hides the response body, while this one exposes ResponseMetadata.Error.
  $req = [Net.HttpWebRequest]::Create($url)
  $req.Method = 'POST'
  $req.ContentType = 'application/x-www-form-urlencoded'
  # 15 s for connecting and for each read / write (ReadWriteTimeout defaults to 300 s): a stalled connection
  # must end well before ALTRun stops the script at 120 s, so there is time left to fall back to offline OCR.
  $req.Timeout = 15000
  $req.ReadWriteTimeout = 15000
  $req.Headers.Add('X-Date', $xdate)
  $req.Headers.Add('X-Content-Sha256', $bodyHash)
  $req.Headers.Add('Authorization', $auth)
  $bodyBytes = [Text.Encoding]::UTF8.GetBytes($body)
  $req.ContentLength = $bodyBytes.Length
  $rs = $req.GetRequestStream()
  $rs.Write($bodyBytes, 0, $bodyBytes.Length)
  $rs.Close()
  $respText = ''
  $status = 0
  try {
    $resp = $req.GetResponse()
    $status = [int]$resp.StatusCode
    $sr = [IO.StreamReader]::new($resp.GetResponseStream())
    $respText = $sr.ReadToEnd()
    $sr.Close()
    $resp.Close()
  } catch [Net.WebException] {
    $er = $_.Exception.Response
    if ($null -eq $er) { throw }
    $status = [int]$er.StatusCode
    $sr = [IO.StreamReader]::new($er.GetResponseStream())
    $respText = $sr.ReadToEnd()
    $sr.Close()
  }
  try { $respObj = $respText | ConvertFrom-Json } catch { $respObj = $null }
  if ($null -eq $respObj) {
    throw ('HTTP ' + $status + ', not a JSON answer')   # e.g. a proxy's or captive portal's HTML page
  }
  $err = $respObj.ResponseMetadata.Error
  if ($null -ne $err) {
    throw ('code=' + $err.Code + ' message=' + $err.Message)
  }
  if ($null -ne $respObj.code -and $respObj.code -ne 10000) {
    throw ('code=' + $respObj.code + ' message=' + $respObj.message)
  }
  $lines = @($respObj.data.line_texts)
  $text = $lines -join $lf
  [System.IO.File]::WriteAllText($Out, 'OK:' + $text, [System.Text.UTF8Encoding]::new($false))
} catch {
  [System.IO.File]::WriteAllText($Out, 'ERROR: ' + $_.Exception.Message, [System.Text.UTF8Encoding]::new($false))
  exit 1
}
)"
}

;-------------------------------------------------------------------------------
; Printable ASCII only, at most 120 characters: see the notification note above (an error text can carry Chinese or line breaks)
Ascii(str) {
    str := RegExReplace(RegExReplace(str, "\s+", " "), "[^\x20-\x7E]", "?")
    return StrLen(str) > 120 ? SubStr(str, 1, 117) "..." : str
}

Fail(message) {
    global fallbackReason
    if (fallbackReason != "")
        message .= " (" fallbackReason ")"          ; e.g. no language pack after the online engine failed: say both
    FileAppend("OCR error: " Ascii(message) "`n", "**", "UTF-8-RAW")   ; first stderr line is shown on failure
    ExitApp(1)
}
