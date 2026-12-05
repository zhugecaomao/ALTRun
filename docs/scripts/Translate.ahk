; @altrun.title          Translate
; @altrun.keyword        fy
; @altrun.mode           filter
; @altrun.description    Live translation: Chinese to English, other languages to Chinese; free with MyMemory, better with your own DeepL API key (set it from the list)
; @altrun.description_zh 边打字边翻译: 中文译成英文, 其他语言译成中文; 用 MyMemory 免费翻译, 设置自己的 DeepL API key 后翻译得更好 (在列表里就能设置)
; @altrun.requires       Nothing for MyMemory (a daily limit per network, higher with MYMEMORY_EMAIL); optional: a DeepL API key (the free plan is enough), set from the list or as DEEPL_AUTH_KEY in Preferences → Variables
; @altrun.requires_zh    用 MyMemory 不需要什么 (每个网络每天有额度, 设置 MYMEMORY_EMAIL 后更多); 可选: DeepL API key (免费版就够), 在列表里设置, 或在 偏好设置 → 环境变量 里设为 DEEPL_AUTH_KEY
; @altrun.network        api.mymemory.translated.net, api-free.deepl.com, api.deepl.com
;
; Live translation: "fy text" shows the translation (Chinese -> English, anything else -> Chinese). Enter copies it, Ctrl+Enter
; pastes it into the window you came from. The text typed after "fy" is sent to the translation service:
;   - DeepL, when you have set your own DeepL API key: type "fy" and press Enter on "Set a DeepL API key", paste the key, and it is
;     checked with DeepL and kept in your user environment variable DEEPL_AUTH_KEY (ALTRun doesn't keep it; delete that variable to
;     stop using DeepL). Or add DEEPL_AUTH_KEY in ALTRun's Preferences → Variables (kept as plain text in ALTRun.json; a user
;     environment variable of the same name comes first). When DeepL's monthly characters are used up, MyMemory translates instead.
;   - MyMemory (translated.net), without a key: free, with a daily limit per network address (shared networks reach it sooner).
;     Your e-mail address in MYMEMORY_EMAIL (Preferences → Variables, or a user environment variable) raises the limit (MyMemory's rule).
#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; run again before the last run ended: no AutoHotkey "already running" prompt
#NoTrayIcon

Chinese := RegExMatch(A_Language, "i)^(0804|0404|0C04|1004|1404)$") > 0
text := A_Args.Length ? Trim(A_Args[1]) : ""
if (EnvGet("ALTRUN_ACTION") = "run" && text = "--set-deepl-key")           ; Enter on the "Set a DeepL API key" row
    SetDeepLKey()
key := UserEnv("DEEPL_AUTH_KEY")
if (text = "")
    Rows(Chinese ? Hint("输入要翻译的文字", "中文译成英文, 其他语言译成中文" (key = "" ? " · 正在用免费的 MyMemory" : " · DeepL"))
        : Hint("Type the text to translate", "Chinese -> English, other languages -> Chinese" (key = "" ? " · with the free MyMemory" : " · DeepL"))
        , key = "" ? KeyRow() : "")
if (key != "")
    DeepL(text, key)
MyMemory(text)

; DeepL with the user's key; when its monthly characters are used up, MyMemory instead
DeepL(text, key) {
    source := LanguageOf(text), target := (source = "zh-CN") ? "EN-US" : "ZH-HANS"
    try {
        request := DeepLRequest(key, "POST", "/v2/translate")
        request.SetRequestHeader("Content-Type", "application/x-www-form-urlencoded")
        request.Send("text=" UrlEncode(text) "&target_lang=" target)
    } catch as e                                    ; offline, proxy, time-out: an error row instead of an error dialog
        Fail("Can't reach DeepL: " Trim(e.Message, " `r`n"))
    switch request.Status {
        case 200:
        case 403: if InAltrun("DEEPL_AUTH_KEY")                         ; no row to set it: ALTRun's value would still come first
                      Rows(Chinese ? Hint("DeepL 不接受 DEEPL_AUTH_KEY 里的 key", "在 ALTRun 偏好设置 → 环境变量 里改正, 或者删掉它改用 MyMemory")
                          : Hint("DeepL didn't accept the key in DEEPL_AUTH_KEY", "Correct it in ALTRun's Preferences → Variables, or delete it there to use MyMemory"))
                  Rows(Chinese ? Hint("DeepL 不接受 DEEPL_AUTH_KEY 里的 key", "重新设置, 或者删掉这个用户环境变量改用 MyMemory")
                      : Hint("DeepL didn't accept the key in DEEPL_AUTH_KEY", "Set it again, or delete that user environment variable to use MyMemory"), KeyRow())
        case 456: MyMemory(text, Chinese ? "DeepL 本月额度已用完 · " : "DeepL's characters for this month are used up · ")
        default:  Fail("DeepL answered " request.Status)
    }
    body := Utf8(request.ResponseBody)
    if !RegExMatch(body, '"text"\s*:\s*"((?:[^"\\]|\\.)*)"', &m)
        Fail("Unexpected answer from DeepL")
    from := RegExMatch(body, '"detected_source_language"\s*:\s*"(\w+)"', &detected) ? detected[1] " → " : ""
    Show(Unescape(m[1]), "DeepL · " from target)
}

; MyMemory's free service (api.mymemory.translated.net/get): it needs the source language, see LanguageOf. Over the daily limit it
; still answers 200, with "MYMEMORY WARNING: ..." as the translation (seen on 2026-11-30): shown as a hint, not as a translation
MyMemory(text, note := "") {
    source := LanguageOf(text), target := (source = "zh-CN") ? "en" : "zh-CN"
    email := UserEnv("MYMEMORY_EMAIL")
    url := "https://api.mymemory.translated.net/get?q=" UrlEncode(text) "&langpair=" UrlEncode(source "|" target)
        . (email != "" ? "&de=" UrlEncode(email) : "")
    try {
        request := ComObject("WinHttp.WinHttpRequest.5.1")
        request.SetTimeouts(2000, 2000, 2000, 4000)      ; under ALTRun's 10 s, so a slow network shows the error below
        request.Open("GET", url, false)
        request.Send()
    } catch as e
        Fail("Can't reach MyMemory: " Trim(e.Message, " `r`n"))
    if (request.Status = 429)                       ; too many requests from this network just now (seen on 2026-11-30)
        Rows(Chinese ? Hint("MyMemory 正忙: 这个网络刚才的请求太多", "稍等一下再输入, 或者设置 DeepL API key")
            : Hint("MyMemory is busy: too many requests from this network just now", "Wait a moment and type again, or set a DeepL API key"), KeyRow())
    if (request.Status != 200)
        Fail("MyMemory answered " request.Status)
    body := Utf8(request.ResponseBody)
    translated := RegExMatch(body, '"translatedText"\s*:\s*"((?:[^"\\]|\\.)*)"', &m) ? Entities(Unescape(m[1])) : ""
    ; Its answer is the best match of its translation memory, which can be a human entry that doesn't fit (2026-11-30: "hello again 1"
    ; -> an unrelated Chinese sentence, match 0.89); its machine translation ("created-by": "MT!") is used instead when it lists one
    pos := 1
    while (pos := RegExMatch(body, "\{[^{}]*\}", &entry, pos)) {
        if (RegExMatch(entry[0], '"created-by"\s*:\s*"MT!"') && RegExMatch(entry[0], '"translation"\s*:\s*"((?:[^"\\]|\\.)*)"', &mt)
            && Trim(mt[1]) != "" && !InStr(mt[1], "MYMEMORY WARNING")) {
            translated := Entities(Unescape(mt[1]))
            break
        }
        pos += StrLen(entry[0])
    }
    details := RegExMatch(body, '"responseDetails"\s*:\s*"((?:[^"\\]|\\.)*)"', &d) ? Unescape(d[1]) : ""
    if (InStr(translated, "MYMEMORY WARNING") || InStr(details, "MYMEMORY WARNING"))
        Rows(Chinese ? Hint("MyMemory 今天的免费额度用完了", "设置 DeepL API key, 或者在用户环境变量 MYMEMORY_EMAIL 里写上邮箱提高额度")
            : Hint("MyMemory's free translations for today are used up", "Set a DeepL API key, or put your e-mail address in MYMEMORY_EMAIL for a higher limit"), KeyRow())
    status := RegExMatch(body, '"responseStatus"\s*:\s*"?(\d+)', &s) ? s[1] : "200"
    if (status != "200" || translated = "")
        Fail("MyMemory: " (details != "" ? details : "no translation"))
    Show(translated, note "MyMemory · " source " → " target)
}

; The text's language for the services that need it: kana -> Japanese (even with kanji), Hangul -> Korean, other Han -> Chinese,
; anything else -> English
LanguageOf(text) {
    if RegExMatch(text, "[\x{3040}-\x{30FF}\x{31F0}-\x{31FF}]")
        return "ja"
    if RegExMatch(text, "[\x{1100}-\x{11FF}\x{3130}-\x{318F}\x{AC00}-\x{D7AF}]")
        return "ko"
    return RegExMatch(text, "[\x{3400}-\x{9FFF}\x{F900}-\x{FAFF}]") ? "zh-CN" : "en"
}

; Asks for the DeepL key, checks it with DeepL and keeps it in the user environment variable DEEPL_AUTH_KEY: what the script reads
; (UserEnv reads the registry, so it works at once, before ALTRun is restarted); the notification says how it went
SetDeepLKey() {
    prompt := Chinese ? "粘贴你的 DeepL API key (deepl.com → 账户 → API Keys; 免费版就够)。`n`n它会先发给 DeepL 检查, 然后保存在用户环境变量 DEEPL_AUTH_KEY 里; ALTRun 不保存它。"
        : "Paste your DeepL API key (deepl.com → Account → API Keys; the free plan is enough).`n`nIt is checked with DeepL, then kept in your user environment variable DEEPL_AUTH_KEY; ALTRun doesn't keep it."
    answer := InputBox(prompt, Chinese ? "翻译 - DeepL API key" : "Translate - DeepL API key", "Password w460 h190 T110")
    key := Trim(answer.Value)
    if (answer.Result != "OK" || key = "")
        ExitApp
    try {
        request := DeepLRequest(key, "GET", "/v2/usage")
        request.Send()
        status := request.Status
    } catch as e
        Fail((Chinese ? "连不上 DeepL, 没有保存: " : "Can't reach DeepL, nothing saved: ") Trim(e.Message, " `r`n"))
    if (status = 403)
        Fail(Chinese ? "DeepL 不接受这个 key, 没有保存" : "DeepL didn't accept this key; nothing saved")
    if (status != 200)
        Fail((Chinese ? "DeepL 回答 " : "DeepL answered ") status (Chinese ? ", 没有保存" : "; nothing saved"))
    RegWrite(key, "REG_SZ", "HKEY_CURRENT_USER\Environment", "DEEPL_AUTH_KEY")
    DllCall("SendMessageTimeoutW", "Ptr", 0xFFFF, "UInt", 0x1A, "Ptr", 0, "Str", "Environment", "UInt", 0x2, "UInt", 1000, "Ptr*", 0)   ; WM_SETTINGCHANGE to all windows: programs started later get it
    FileAppend(Chinese ? "已保存 DeepL key: fy 现在用 DeepL 翻译" : "DeepL key saved: fy translates with DeepL now", "*", "UTF-8-RAW")
    ExitApp
}

DeepLRequest(key, method, path) {                   ; free plan keys end with :fx and have their own host
    request := ComObject("WinHttp.WinHttpRequest.5.1")
    request.SetTimeouts(2000, 2000, 2000, 3500)      ; together under ALTRun's 10 s
    request.Open(method, "https://" ((SubStr(key, -3) = ":fx") ? "api-free.deepl.com" : "api.deepl.com") path, false)
    request.SetRequestHeader("Authorization", "DeepL-Auth-Key " key)
    return request
}

; A user environment variable: from the process environment, else from the registry (Windows doesn't refresh a running process'
; environment after a user variable is set, so ALTRun, and this script started by it, would not see a new value until restarted)
UserEnv(name) {
    value := EnvGet(name)
    if (value = "")
        try value := RegRead("HKEY_CURRENT_USER\Environment", name)
    return value
}

; Whether name is one of ALTRun's own environment variables (Preferences → Variables; ALTRUN_VARS lists the names ALTRun set)
InAltrun(name) => InStr(";" EnvGet("ALTRUN_VARS") ";", ";" name ";") > 0

; The result rows (Hint / KeyRow / ""), as JSON, then end
Rows(rows*) {
    out := ""
    for row in rows
        if IsObject(row)
            out .= (out = "" ? "" : ", ") '{"title": "' Escape(row.Title) '", "subtitle": "' Escape(row.Subtitle) '", "arg": "' Escape(row.Arg)
                . '", "type": "' row.Type '", "valid": ' (row.Valid ? "true" : "false") (row.HasOwnProp("Uid") ? ', "uid": "' row.Uid '"' : "") '}'
    FileAppend('{"items": [' out ']}', "*", "UTF-8-RAW")
    ExitApp
}
Show(translation, subtitle) => Rows({Title: translation, Subtitle: subtitle, Arg: translation, Type: "text", Valid: true})
Hint(title, subtitle) => {Title: title, Subtitle: subtitle, Arg: "", Type: "text", Valid: false}
KeyRow() => Chinese ? {Title: "设置 DeepL API key (可选)", Subtitle: "比免费的 MyMemory 翻译得更好; 回车后粘贴 key", Arg: "--set-deepl-key", Type: "script", Valid: true, Uid: "set-deepl-key"}
    : {Title: "Set a DeepL API key (optional)", Subtitle: "Better translations than the free MyMemory; Enter, then paste the key", Arg: "--set-deepl-key", Type: "script", Valid: true, Uid: "set-deepl-key"}

Fail(message) {                                     ; ALTRun shows the first line of standard error as an error row
    FileAppend(message "`n", "**", "UTF-8-RAW")
    ExitApp(1)
}

UrlEncode(s) {
    size := StrPut(s, "UTF-8"), bytes := Buffer(size), StrPut(s, bytes, "UTF-8"), out := ""
    Loop size - 1 {
        b := NumGet(bytes, A_Index - 1, "UChar")
        out .= (b >= 0x30 && b <= 0x39 || b >= 0x41 && b <= 0x5A || b >= 0x61 && b <= 0x7A || b = 0x2D || b = 0x2E || b = 0x5F || b = 0x7E)
            ? Chr(b) : Format("%{:02X}", b)
    }
    return out
}

Utf8(safeArray) {                                   ; the answer's bytes as UTF-8 text (ResponseText guesses the code page)
    return StrGet(NumGet(ComObjValue(safeArray), 8 + A_PtrSize, "Ptr"), safeArray.MaxIndex() + 1, "UTF-8")
}

Escape(s) {                                         ; text -> inside a JSON string
    s := StrReplace(StrReplace(s, "\", "\\"), '"', '\"')
    s := StrReplace(StrReplace(StrReplace(s, "`r", "\r"), "`n", "\n"), "`t", "\t")
    while RegExMatch(s, "[\x01-\x1F]", &c)            ; other control characters, which JSON doesn't allow as they are
        s := StrReplace(s, c[0], Format("\u{:04X}", Ord(c[0])))
    return s
}

Unescape(s) {                                       ; inside a JSON string -> text
    out := "", i := 1
    while (i <= StrLen(s)) {
        c := SubStr(s, i, 1)
        if (c != "\") {
            out .= c, i += 1
            continue
        }
        n := SubStr(s, i + 1, 1)
        switch n {
            case "n": out .= "`n"
            case "r": out .= "`r"
            case "t": out .= "`t"
            case "b": out .= "`b"
            case "f": out .= "`f"
            case "u": out .= Chr(Integer("0x" SubStr(s, i + 2, 4))), i += 4
            default:  out .= n
        }
        i += 2
    }
    return out
}

Entities(s) {                                       ; MyMemory sometimes answers with HTML entities (&#39; &quot; &amp;)
    while RegExMatch(s, "&#(\d+);", &e)
        s := StrReplace(s, e[0], Chr(e[1]))
    return StrReplace(StrReplace(StrReplace(StrReplace(s, "&quot;", '"'), "&lt;", "<"), "&gt;", ">"), "&amp;", "&")
}
