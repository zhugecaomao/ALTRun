;===============================================================================
; ScreenshotProvider.ahk - screenshots: starting them, their commands (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The screenshots themselves are a small program of their own, Src\Extensions\Screenshot, that is inside ALTRun.exe as a second script (the
; resource SCREENSHOT, see ALTRun.ahk) and run from there in a process of its own (/script): it has the picture about 75 ms after the
; hotkey, without loading all of ALTRun, and nothing that hangs there holds up ALTRun. No file is written for it. From source it is run as a
; file. Start gives it the settings and the texts in ALTRun's language through two environment variables, as lines "Name=value".
; The commands (Screenshot, long screenshot, record, pin the clipboard...) are system commands (SystemProvider.Commands), so each can get a
; hotkey of its own; the keyword (Features.Screenshot.Keyword, "ss") lists them. With the feature off none of them is offered.
;===============================================================================

class ScreenshotProvider {
    static Id := "Screenshot"
    static Script := A_IsCompiled ? "*SCREENSHOT" : A_ScriptDir "\Src\Extensions\Screenshot\Screenshot.ahk"
    static StateFile => AppSettings.DataDir "\ScreenshotState.json"         ; the tool color and width and the area used last: read and written by Screenshot.ahk alone
    static StartFn := (line) => Run(line, A_ScriptDir)                      ; (replaced by tests)
    ; system command -> [mode of Screenshot.ahk, icon]
    static Modes := Map("Screenshot", "", "ScreenshotMonitor", "screen", "ScreenshotLast", "last", "ScreenshotFree", "free", "ScreenshotDelay", "delay", "ScreenshotLong", "scroll", "ScreenshotRecord", "record"
        , "ScreenshotText", "ocr", "ScreenshotPin", "pin", "PinClipboard", "clip", "UnlockPins", "unlock", "ClosePins", "unpin", "ScreenshotFolder", "folder")
    static Order := ["Screenshot", "ScreenshotMonitor", "ScreenshotLast", "ScreenshotFree", "ScreenshotDelay", "ScreenshotLong", "ScreenshotRecord", "ScreenshotText", "ScreenshotPin", "PinClipboard", "UnlockPins", "ClosePins", "ScreenshotFolder"]
    static Icon(id := "") {                                                 ; Resources\Icons
        switch id {
            case "ScreenshotRecord": return IconCache.Own("Record", A_ScriptDir "\Resources\ALTRun.ico")
            case "ScreenshotFolder": return "folder:"
            case "ScreenshotPin", "PinClipboard", "UnlockPins", "ClosePins": return IconCache.Own("Pinned", "res:imageres.dll,-5303")
        }
        return IconCache.Own("Screenshot", A_ScriptDir "\Resources\ALTRun.ico")
    }

    static Init() {
    }

    ; "ss": a hint; "ss rec": only the screenshot commands. Without the keyword SystemProvider finds them
    static Search(query) {
        keyword := AppSettings.Feature("Screenshot")["Keyword"], results := []
        if (keyword = "" || !query.MatchKeyword([keyword], &term))
            return results
        if !query.HasRest
            return [ResultItem.KeywordHint(I18n.T("Shot.Keyword"), keyword, ScreenshotProvider.Icon())]
        for id in ScreenshotProvider.Order {
            command := SystemProvider.Find(id), score := (Trim(term) = "") ? 60 - A_Index : FuzzyMatcher.BestKey(StrLower(term), command["Keys"])
            if (score <= 0)
                continue
            item := SystemProvider.ItemFor(command, score + 40), item.Exclusive := true
            results.Push(item)
        }
        return results
    }

    static IsOn => AppSettings.Feature("Screenshot")["Enabled"] ? true : false

    static Start(id) {
        asked := Round(Logger.Ms())
        if (SubStr(ScreenshotProvider.Script, 1, 1) != "*" && !FileExist(ScreenshotProvider.Script))
            return (Logger.Warn("Screenshot: the program is missing (" id ")"), App.Notify(I18n.T("Shot.Missing", ScreenshotProvider.Script), 5000))
        Logger.Debug("Screenshot: start " id)                               ; here, not by the program itself: nothing may hold up its picture
        mode := ScreenshotProvider.Modes[id]
        EnvSet("ALTRUN_SHOT", ScreenshotProvider.SettingLines() "`nAsked=" asked), EnvSet("ALTRUN_SHOT_TEXT", ScreenshotProvider.TextLines())
        try ScreenshotProvider.StartFn.Call('"' A_AhkPath '"' (A_IsCompiled ? " /script" : "") ' "' ScreenshotProvider.Script '"' (mode != "" ? " " mode : ""))
        catch as e
            Logger.Warn("Screenshot: " id " couldn't start: " TextTools.WithoutPaths(e.Message)), App.Notify(I18n.T("Shot.Failed", e.Message), 5000)
        EnvSet("ALTRUN_SHOT"), EnvSet("ALTRUN_SHOT_TEXT")
    }

    ;--- the pinned pictures on the screen: each a program of its own (Pin.ahk), found by its title and told with its message ---
    static Pins() {
        saved := A_TitleMatchMode, SetTitleMatchMode(3), unseen := DetectHiddenWindows(true)   ; also those hidden with "Hide Window"
        try return WinGetList("ALTRun Pinned Picture ahk_class AutoHotkeyGUI")
        finally SetTitleMatchMode(saved), DetectHiddenWindows(unseen)
    }
    static PinsLetThrough() {                                               ; clicks go through at least one of them
        for hwnd in ScreenshotProvider.Pins()
            try if (WinGetExStyle(hwnd) & 0x20)                             ; WS_EX_TRANSPARENT
                return true
        return false
    }
    static SetPins(through) {
        static message := DllCall("RegisterWindowMessageW", "Str", "ALTRun.Pin", "UInt")
        for hwnd in ScreenshotProvider.Pins()
            try PostMessage(message, through ? 3 : 2, 0, , hwnd)
    }

    ; The settings as Screenshot.ahk reads them (Settings.Defaults there has the same names)
    ;--- where the files go (Features.Screenshot.Folder) ----------------------
    ; The default as Windows writes it, e.g. "%USERPROFILE%\Pictures\Screenshots"; inside OneDrive when that backs up the Pictures folder
    static DefaultFolder() {
        dir := "%USERPROFILE%\Pictures"
        try dir := RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders", "My Pictures")
        return RTrim(dir, "\") "\Screenshots"
    }
    static FolderOf(setting) => Path.Full((setting = "" || Path.MissingEnv(setting) != "") ? ScreenshotProvider.DefaultFolder() : setting)   ; a variable this PC doesn't have: the default

    ; The choices in Preferences, the default first: only what this PC has
    static Places() {
        places := [ScreenshotProvider.DefaultFolder()], oneDrive := EnvGet("OneDrive"), business := EnvGet("OneDriveCommercial")
        if (oneDrive != "")
            places.Push("%OneDrive%\Screenshots", "%OneDrive%\Screenshots-%COMPUTERNAME%")
        if (business != "" && business != oneDrive)                         ; with only a work or school account, %OneDrive% is that one too
            places.Push("%OneDriveCommercial%\Screenshots")
        return places
    }

    static SettingLines() {
        settings := AppSettings.Feature("Screenshot"), lines := ""
        for name in ["AfterChoosing", "Detect", "Snap", "Middle", "Magnifier", "Dim", "OutlineWidth", "Cursor", "Delay", "BarSeconds", "HidePrivate", "PasteAfter", "PinAfter", "AutoSave", "CopyFile", "ShowFile", "FileName", "Format", "JpegQuality"
                   , "PinOpacity", "PinBorder", "PinThrough", "Border", "ScrollMax", "RecordFormat", "RecordFps", "RecordCursor", "RecordSound", "RecordHideBar"]
            lines .= name "=" settings[name] "`n"
        lines .= "OutlineColor=0x" (TextTools.Match(settings["OutlineColor"], "i)^#?([0-9a-f]{6})$", &m) ? m[1] : "0078D7") "`n"
        lines .= "Folder=" ScreenshotProvider.FolderOf(settings["Folder"]) "`n"
        lines .= "RecordKey=" ScreenshotProvider.HotkeyOf("ScreenshotRecord") "`n", ocr := ScriptProvider.Dir "\OCR.ahk"
        for name, color in Map("NoticeBack", "Background", "NoticeText", "Title", "NoticeEdge", "Border")   ; the notices look like ALTRun's (Hud)
            if TextTools.Match(ThemeManager.Get(color), "i)^#?([0-9a-f]{6})$", &m)
                lines .= name "=" m[1] "`n"
        lines .= "NoticeFont=" ThemeManager.FontName() "`n"
        return lines "AltRun=" A_ScriptHwnd "`nDebugLog=" (Logger.Enabled ? 1 : 0) "`nStateFile=" ScreenshotProvider.StateFile "`nOcrScript=" (FileExist(ocr) ? ocr : "") "`nFont=" (I18n.Font != "" ? I18n.Font : "Segoe UI")
    }

    ; The hotkey of a command as it is shown ("Ctrl+Alt+R"), "" without one; not one that works only in some window
    static HotkeyOf(id) {
        for entry in AppSettings.Hotkeys
            if (entry is Map && App.HotkeyActionId(entry) = id && Trim(entry.Get("Key", "")) != "" && Trim(entry.Get("WinTitle", "")) = "")
                return Win.HotkeyLabel(entry["Key"])
        return ""
    }

    static TextLines() {                                                    ; every text "Shot.Xxx" -> "Xxx=..."
        lines := ""
        for key in I18n.Strings
            if (SubStr(key, 1, 5) = "Shot.")
                lines .= SubStr(key, 6) "=" StrReplace(I18n.T(key), "`n", "\n") "`n"
        return lines
    }
}
