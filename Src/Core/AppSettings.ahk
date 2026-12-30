;===============================================================================
; AppSettings.ahk - reads and writes the user settings in Data\ALTRun.json, with their defaults (AutoHotkey v2)
;-------------------------------------------------------------------------------
; ALTRun.json only holds the user's settings and data (custom commands / snippets / web search engines /
; custom hotkeys). It and the data made at run time (application index, learned ranking, clipboard history) are all in
; the Data\ folder, each in a file of its own: deleting an index only makes it rebuild, the settings aren't affected.
; 3.x to v2026.09.26 kept ALTRun.json in the program folder; at start-up it is moved to Data\ (MoveLegacyFile).
;
; File structure (SchemaVersion 8; the groups follow the Preferences pages):
; {
;   "SchemaVersion" : 8,
;   "General"       : { show hotkey / start with Windows / tray icon / language / file manager ... },
;   "Window"        : { hide on focus loss / keep the last search / tips / status bar / placeholder / recent items (Preferences → Search Window) },
;   "Keyboard"      : { Caps Lock / English input / Space and Tab keys / search history (Preferences → Keyboard) },
;   "Appearance"    : { theme / window width / visible rows },
;   "Features"      : { "<feature>": { "Enabled": 1, ...the feature's own settings } },
;   "Extensions"    : { "QuickSwitch": {...}, "AutoDate": {...} },
;   "Hotkeys"       : [ { "Key", "Action", "WinTitle", "SearchText" } ],   custom hotkeys. Action: a built-in command Id (Search, ToggleWindow,
;                     a system command), "custom:<Id>" = the user's custom command with that Id or "script:<file name>" = a script (SearchText, optional: what Search types into the search box)
;   "CustomCommands": [ { "Id", "Title", "Type", "Target", "Arguments", "Keyword", "ContentTypes" } ],   ContentTypes, optional: the content types the command is shown for
;   "ContentTypes"  : [ { "Name", "Kind", "Pattern", "OpenCommand" } ],   the user's content types (Kind Text: regular expression / File: extensions;
;                    OpenCommand, optional, File types: the Id of the custom command Enter opens such files with), see ContentTypes
;   "Snippets"      : [ { "Id", "Name", "Keyword", "Text", "AutoExpand" } ],
;   "SyncTasks"     : [ { "Id", "Name", "Source", "Destination", "Mode", ... } ],    folder sync tasks run with robocopy (see RoboSync)
;   "EnvironmentVariables": [ { "Name", "Value" } ],   ALTRun's own environment variables, set at start-up (see EnvironmentVariables)
;   "DataLocation"  : "D:\\OneDrive\\ALTRun"   optional, only in the file at the default location: use this data folder instead (see ResolveDataDir)
; }
; Id: 8 characters a-z 0-9, unique in its list, fixed for the item's life (renaming or changing its target keeps it). Hotkeys refer to
; commands by it, and the learned ranking / recent items use it (Uid "custom:<Id>", "snippet:<Id>", "sync:<Id>"). EnsureIds fills in missing
; or repeated Ids at every load and before every save, so items added by hand or by an older ALTRun get one too.
;
; Old versions (the 2.x format without SchemaVersion) are upgraded by SchemaMigration; the original file is
; backed up first, see SchemaMigration.ahk.
;
; Usage:
;   AppSettings.Load()                       once at start-up
;   AppSettings.General["Hotkey"]            one value of a section
;   AppSettings.Feature("WebSearch")         a feature's settings (Map)
;   AppSettings.Save()                       writes Data\ALTRun.json
;===============================================================================

class AppSettings {
    static CurrentVersion := 8
    static Portable := Path.IsWritable(A_ScriptDir)                          ; the program folder is writable: data goes in the program folder (portable)
    static UserDir := A_AppData "\ALTRun"                                   ; used when the program folder isn't writable (e.g. installed in Program Files)
    static DataLocation := ""                                                ; "DataLocation" as written (may have %environment variables%); "" = the default folder
    static DataLocationMissing := ""                                         ; an environment variable in it this PC doesn't have: the default folder is used
    static DataDir := AppSettings.ResolveDataDir()
    static File := AppSettings.DataDir "\ALTRun.json"
    static ThemesDir := (AppSettings.Portable ? A_ScriptDir : AppSettings.UserDir) "\Themes"   ; the user's own theme files (see ThemeManager)
    static LegacyFile := A_ScriptDir "\ALTRun.json"      ; the location of old versions; 2.x's ALTRun.ini is in this folder too
    static Data := Map()
    static MigratedFrom := 0          ; the version upgraded from at this start-up (0 = no upgrade)
    static ImportedFrom := ""         ; the old ALTRun.ini imported at this start-up ("" = none)
    static NewerVersion := 0          ; the file's SchemaVersion when a newer ALTRun saved it (0 = no), see Load
    static MovedFrom := ""            ; moved from the program folder to Data\ at this start-up ("" = no)
    static FirstRun := false          ; a new installation: there were no settings at all (no ALTRun.json, no ALTRun.ini imported), see Load

    static General        => AppSettings.Data["General"]
    static Window         => AppSettings.Data["Window"]
    static Keyboard       => AppSettings.Data["Keyboard"]
    static Appearance     => AppSettings.Data["Appearance"]
    static Hotkeys        => AppSettings.Data["Hotkeys"]
    static CustomCommands => AppSettings.Data["CustomCommands"]
    static Snippets       => AppSettings.Data["Snippets"]

    ; The data folder (settings, indexes, learned ranking, clipboard history...):
    ;   1. ALTRun.json at the default location has "DataLocation" (Preferences → Advanced → Change location): use that folder,
    ;      e.g. one in OneDrive so several PCs share the settings (%OneDrive%\ALTRun works; relative paths start from the program folder).
    ;      Only this entry at the default location counts; an ALTRun.json in that folder doesn't redirect again
    ;   2. the program folder is writable: <program folder>\Data (portable, the default)
    ;   3. otherwise: %APPDATA%\ALTRun\Data
    static ResolveDataDir() {
        location := AppSettings.DataLocationIn(AppSettings.DefaultDataDir() "\ALTRun.json", &raw, &missing)
        AppSettings.DataLocation := (location != "" || missing != "") ? raw : ""
        AppSettings.DataLocationMissing := missing
        return (location != "") ? location : AppSettings.DefaultDataDir()
    }

    static DefaultDataDir() => AppSettings.Portable ? A_ScriptDir "\Data" : AppSettings.UserDir "\Data"

    ; The folder given by "DataLocation" in the settings file ("" when missing, empty or the default location). Called at start-up:
    ; it only looks for this entry without parsing the whole file (without a redirect the same file is fully read right after).
    ; raw: the entry as written; missing: an environment variable in it this PC doesn't have (then "": the default folder is used)
    ; programDir: ALTRun's folder (the tests give their own)
    static DataLocationIn(settingsFile, &raw := "", &missing := "", programDir := A_ScriptDir) {
        raw := "", missing := ""
        if !FileExist(settingsFile)
            return ""
        try {
            if !TextTools.Match(SafeFile.ReadText(settingsFile), '"DataLocation"\s*:\s*("(?:[^"\\]|\\.)*")', &m)   ; a busy file is tried again
                return ""
            raw := Trim(JSON.Parse("[" m[1] "]")[1])
            if (raw = "" || (missing := Path.MissingEnv(raw)) != "")
                return ""
            ; Until 2026.12.16.38 the dialog wrote a drive root as "D:", and with ALTRun on that drive the data went to its own folder: still there, still used
            if (TextTools.Match(raw, "^[A-Za-z]:$") && InStr(programDir, raw "\") = 1 && !FileExist(raw "\ALTRun.json") && FileExist(programDir "\ALTRun.json"))
                return programDir
            if ((location := Path.Full(raw)) != AppSettings.DefaultDataDir())
                return location
        }
        return ""
    }

    ; Changes the data folder to folder ("" or the default location = back to the default): written to ALTRun.json at the default location ("DataLocation"); takes effect after reloading
    static SetDataLocation(folder) {
        settingsFile := AppSettings.DefaultDataDir() "\ALTRun.json"
        reset := (folder = "" || Path.Full(folder) = AppSettings.DefaultDataDir())
        data := Map()
        if FileExist(settingsFile)
            data := JSON.Parse(FileRead(settingsFile, "UTF-8"))
        else if reset
            return
        if !reset
            data["DataLocation"] := folder
        else if data.Has("DataLocation")
            data.Delete("DataLocation")
        DirCreate(AppSettings.DefaultDataDir())
        JSON.WriteFile(settingsFile, data)
        if (AppSettings.DataDir = AppSettings.DefaultDataDir()) {           ; the settings at the default location are in use: keep this entry when saving later too
            if !reset
                AppSettings.Data["DataLocation"] := folder
            else if AppSettings.Data.Has("DataLocation")
                AppSettings.Data.Delete("DataLocation")
        }
    }

    ; Kept when resetting to the defaults (Preferences → Advanced): content the user added, not options
    static KeptOnReset := [["CustomCommands"], ["ContentTypes"], ["Snippets"], ["Hotkeys"], ["SyncTasks"], ["EnvironmentVariables"], ["Features", "WebSearch", "Engines"]
        , ["Features", "Recent", "Pinned"], ["Features", "System", "Hidden"], ["DataLocation"]]

    ; current after a reset to the defaults: the defaults + the KeptOnReset parts of current
    static ResetData(current) {
        data := AppSettings.Defaults()
        for keys in AppSettings.KeptOnReset {
            source := current, target := data
            for index, key in keys {
                if !(source is Map && source.Has(key))
                    break
                if (index = keys.Length) {
                    target[key] := source[key]
                    break
                }
                source := source[key]
                if !(target.Has(key) && target[key] is Map)
                    target[key] := Map()
                target := target[key]
            }
        }
        return data
    }

    static Feature(name) {
        return AppSettings.Data["Features"][name]
    }

    static Extension(name) {
        return AppSettings.Data["Extensions"][name]
    }

    static Load() {
        AppSettings.MoveLegacyFile()
        fresh := !FileExist(AppSettings.File)                              ; not when the file is there but can't be read: settings the user had
        data := AppSettings._ReadFile()
        changed := AppSettings.Restored                                     ; restored from the backup: written back as ALTRun.json

        ; The released 2.x (up to v2026.08.12) kept its settings in ALTRun.ini: imported from it while there is no ALTRun.json yet.
        ; ALTRun.ini stays unchanged, so going back to the old version still works
        if (!data.Count && !FileExist(AppSettings.File)) {
            iniFile := SchemaMigration.LegacyIniFile(AppSettings.LegacyFile)
            if FileExist(iniFile) {
                data := SchemaMigration.ReadLegacyIni(iniFile)
                AppSettings.ImportedFrom := iniFile
            }
        }

        if (data.Count) {
            fromVersion := SchemaMigration.DetectVersion(data)
            if (fromVersion < AppSettings.CurrentVersion) {
                SchemaMigration.Backup(AppSettings.File, fromVersion)
                data := SchemaMigration.Upgrade(data, fromVersion)
                AppSettings.MigratedFrom := fromVersion
                changed := true
            } else if (fromVersion > AppSettings.CurrentVersion) {
                ; Saved by a newer ALTRun (another PC sharing the Data folder that was updated first, or after going back to an older
                ; version). The file keeps its version: written back as CurrentVersion, the newer ALTRun would run its upgrades again
                ; over settings that are already upgraded. Entries this version doesn't know stay in the file as they are
                AppSettings.NewerVersion := fromVersion
                Logger.Warn("AppSettings: settings version " fromVersion " is newer than this ALTRun's (" AppSettings.CurrentVersion "), kept")
            }
        } else {
            changed := true                                                 ; first run: write a file with the defaults
        }
        AppSettings.FirstRun := fresh && !data.Count && AppSettings.ImportedFrom = ""
        if (AppSettings.DataLocationMissing != "")
            Logger.Warn("AppSettings: DataLocation " AppSettings.DataLocation " has %" AppSettings.DataLocationMissing "%, which this PC doesn't have; the default data folder is used")

        if (data.Count && AppSettings.MoveGroups(data))                    ; before the defaults fill the new places in
            changed := true
        if (data.Count && AppSettings.RenameContentTypes(data))
            changed := true
        if (data.Count && AppSettings._KeepPrevious(data))
            changed := true
        if AppSettings._MergeDefaults(data, AppSettings.Defaults())
            changed := true
        if AppSettings.FirstRun                                             ; a new installation asks first (App.AskLaunchAtLogin); off until it is answered,
            data["General"]["LaunchAtLogin"] := 0                           ; so a question closed unanswered leaves it off and isn't asked again
        if AppSettings.ClampNumbers(data)
            changed := true
        if AppSettings.EnsureShowHotkey(data)
            changed := true
        if AppSettings.EnsureIds(data)
            changed := true
        if (AppSettings.DataDir != AppSettings.DefaultDataDir() && data.Has("DataLocation"))
            data.Delete("DataLocation")                                     ; this entry has no effect in the folder redirected to: remove it to avoid confusion
        data["SchemaVersion"] := Max(AppSettings.CurrentVersion, AppSettings.NewerVersion)
        AppSettings.Data := data

        if (changed)
            AppSettings.Save()
    }

    ; ALTRun.json.bak: the settings as they were before the last save (a file that read fine, or that ALTRun wrote). When ALTRun.json
    ; can't be read (e.g. hand-edited with a mistake, or damaged), ALTRun offers to start with it instead of the defaults (_ReadFile)
    static BackupFile => AppSettings.File ".bak"
    static ResetBackupFile => AppSettings.DataDir "\ALTRun.reset.backup.json"           ; the settings before "Restore Defaults" (PrefsPages)
    static Restored := false                                                ; this start-up's settings came from ALTRun.json.bak
    static _fileGood := false                                               ; ALTRun.json on disk read fine or was written by ALTRun: worth backing up
    static _askFn := (text) => MsgBox(text, App.Name, "YesNo Icon! 0x40000") = "Yes"   ; replaced in the tests
    static _noticeFn := (text) => MsgBox(text, App.Name, "Icon! 0x40000")
    static _retryFn := (text) => MsgBox(text, App.Name, "RetryCancel Icon! 0x40000") = "Retry"
    static _quitFn := () => ExitApp()

    static Save() {
        try {
            if (AppSettings._fileGood && FileExist(AppSettings.File))
                try FileCopy(AppSettings.File, AppSettings.BackupFile, true)
            AppSettings.EnsureIds(AppSettings.Data)                         ; items added since loading (Preferences, Send to, editing from the results)
            JSON.WriteFile(AppSettings.File, AppSettings.Data)
            AppSettings._fileGood := true
            return true
        } catch as e {
            Logger.Error("AppSettings.Save: " e.Message)
            MsgBox(I18n.T("Settings.SaveError", e.Message), App.Name, "Icon! 0x40000")   ; always on top: there is no window yet at start-up, and hidden behind another window it would look hung
            return false
        }
    }

    ; An old ALTRun.json in the program folder: while there is no Data\ALTRun.json, move it together with the upgrade backups (ALTRun.v*.backup.json)
    ; and the ALTRun.json.bad left by a failed parse. If both exist the one in Data\ is used and the old file is left alone.
    ; If it can't be moved (e.g. the file is in use), keep using the old location this time and try again at the next start-up
    static MoveLegacyFile() {
        legacy := AppSettings.LegacyFile, target := AppSettings.File
        if (legacy = target || !FileExist(legacy) || FileExist(target))
            return
        SplitPath(legacy, , &fromDir)
        SplitPath(target, , &toDir)
        try {
            DirCreate(toDir)
            FileMove(legacy, target)
        } catch as e {
            Logger.Error("AppSettings: cannot move " legacy " to " toDir " - " e.Message)
            AppSettings.File := legacy
            return
        }
        AppSettings.MovedFrom := legacy
        Loop Files, fromDir "\ALTRun.*", "F" {
            if (A_LoopFileName = "ALTRun.json.bad" || A_LoopFileName = "ALTRun.json.bak" || TextTools.Match(A_LoopFileName, "i)^ALTRun\.(v\d+|reset)\.backup\.json$"))
                if !FileExist(toDir "\" A_LoopFileName)
                    try FileMove(A_LoopFileFullPath, toDir "\" A_LoopFileName)
        }
        Logger.Debug("AppSettings: moved " legacy " to " target)
    }

    ; The settings in ALTRun.json (an empty Map when there is no file, or the user chose to start with the defaults).
    ; Two different failures:
    ;   - the file doesn't parse (hand-edited with a mistake, damaged): it is kept as ALTRun.json.bad and ALTRun offers the backup
    ;   - the file can't be read at all (held by a sync tool or antivirus, a cloud file that is offline, no access), or the invalid file
    ;     can't be kept as .bad: nothing is known about its content, so nothing may be written in its place. SafeFile.ReadText has tried
    ;     for a moment already; the user then tries again or quits. Starting with the defaults here would save them over the real
    ;     settings as soon as the file can be written again
    static _ReadFile() {
        loop {
            if !FileExist(AppSettings.File)
                return Map()
            problem := "", invalid := ""
            try text := SafeFile.ReadText(AppSettings.File)
            catch as e
                problem := e.Message
            if (problem = "") {
                try {
                    parsed := JSON.Parse(text)
                    AppSettings._fileGood := true
                    return (parsed is Map) ? parsed : Map()
                } catch as e {
                    invalid := e.Message
                }
                AppSettings._fileGood := false                              ; not to be copied over the backup
                Logger.Error("AppSettings: invalid JSON - " invalid)
                if AppSettings._SetAside(AppSettings.File ".bad")
                    return AppSettings._AfterInvalid(invalid, AppSettings.File ".bad")
                problem := invalid
            }
            AppSettings._fileGood := false
            Logger.Error("AppSettings: cannot use " AppSettings.File " - " problem)
            if !AppSettings._retryFn.Call(I18n.T("Settings.ReadError", AppSettings.File, problem)) {
                AppSettings._quitFn.Call()
                throw Error("The settings file can't be read", -1, problem)  ; only reached when quitting is replaced (tests)
            }
        }
    }

    ; Keeps the file that doesn't parse as badFile before anything is written in its place: renamed, or copied when it can't be renamed
    ; (another program has it open). false when neither worked
    static _SetAside(badFile) {
        try {
            FileMove(AppSettings.File, badFile, true)
            return true
        } catch as moveError {
            try {
                FileCopy(AppSettings.File, badFile, true)
                return true
            } catch as copyError
                Logger.Error("AppSettings: cannot keep the invalid file as " badFile " - " moveError.Message " / " copyError.Message)
        }
        return false
    }

    ; The invalid file is kept as badFile: the backup if there is one and the user wants it, otherwise the defaults
    static _AfterInvalid(problem, badFile) {
        if IsObject(backup := AppSettings._ReadBackup()) {
            when := FormatTime(FileGetTime(AppSettings.BackupFile), "yyyy-MM-dd HH:mm")
            if AppSettings._askFn.Call(I18n.T("Settings.RestoreBackup", problem, badFile, when)) {
                Logger.Debug("AppSettings: restored the settings from " AppSettings.BackupFile)
                AppSettings.Restored := true
                return backup
            }
            return Map()
        }
        AppSettings._noticeFn.Call(I18n.T("Settings.ParseError", problem, badFile))
        return Map()
    }

    ; The backup's settings, "" when there is none or it can't be read either
    static _ReadBackup() {
        try {
            parsed := JSON.Parse(FileRead(AppSettings.BackupFile, "UTF-8"))
            if (parsed is Map && parsed.Count)
                return parsed
        }
        return ""
    }

    ; Adds the keys that defaults has and target lacks (recursively; only Maps are filled in, arrays count as a whole).
    ; Returns whether anything changed. A wrong type (e.g. a Map edited into a string by hand) is replaced by the default too.
    ; New settings that an existing settings file doesn't have yet: keep the old behavior instead of the new install's default (see the four below). Returns whether one was added
    static _KeepPrevious(data) {
        keptDensity := AppSettings._KeepDensity(data)
        keptLargeType := AppSettings._KeepLargeType(data)                  ; not called largeType: that would shadow the LargeType class
        keptClipboard := AppSettings._KeepClipboardStorage(data)
        keptEmptyBox := AppSettings._KeepEmptyBox(data)
        return keptDensity || keptLargeType || keptClipboard || keptEmptyBox
    }

    ; The empty search box got two check boxes in 2026.11.13.13 (Window.ShowPinned / ShowRecent, #514) instead of the number alone and the
    ; "Pinned and recent items" feature switch: an existing file without ShowRecent shows the recent items when RecentCount > 0 (a count
    ; of 0 becomes the default 5, used once the box is checked); the feature switch turned off (Features.Recent.Enabled 0) becomes both
    ; boxes unchecked, and the switch, no longer in Preferences, is turned back on. Returns whether anything changed
    static _KeepEmptyBox(data) {
        if !(data.Has("Window") && data["Window"] is Map)
            data["Window"] := Map()
        window := data["Window"], changed := false
        if !window.Has("ShowRecent") {
            count := (window.Has("RecentCount") && IsNumber(window["RecentCount"])) ? window["RecentCount"] : 0
            window["ShowRecent"] := (count > 0) ? 1 : 0
            if (count <= 0)
                window["RecentCount"] := AppSettings.Defaults()["Window"]["RecentCount"]
            changed := true
        }
        try recent := data["Features"]["Recent"]
        if (IsSet(recent) && recent is Map && recent.Has("Enabled") && !recent["Enabled"]) {
            window["ShowPinned"] := 0, window["ShowRecent"] := 0, recent["Enabled"] := 1
            changed := true
        }
        return changed
    }

    ; An existing settings file without Features.Clipboard.LocalFiles: keep the clipboard history where it was before 2026.11.09
    ; (1 = ClipboardHistory.json in the Data folder) instead of the new install's default 2 (all on this PC). Not for settings imported from
    ; 2.x's ALTRun.ini: it had no clipboard history, so there is nothing to keep
    static _KeepClipboardStorage(data) {
        if (AppSettings.ImportedFrom != "" || !(data.Has("Features") && data["Features"] is Map))
            return false
        features := data["Features"]
        if !(features.Has("Clipboard") && features["Clipboard"] is Map)
            features["Clipboard"] := Map()
        else if features["Clipboard"].Has("LocalFiles")
            return false
        features["Clipboard"]["LocalFiles"] := 1
        return true
    }

    ; An existing settings file without Features.LargeType (before 2026.10.19.15): Large Type was always on, keep it on
    static _KeepLargeType(data) {
        if !(data.Has("Features") && data["Features"] is Map) || data["Features"].Has("LargeType")
            return false
        data["Features"]["LargeType"] := Map("Enabled", 1)
        return true
    }

    ; An existing settings file without Appearance.Density (before 2026.10.19.12): keep the old size instead of the new install's default "Normal".
    ; The old size = Comfortable; with one of the former compact themes (DarkCompact etc.) = Normal (the same size as them). Returns whether it was added
    static _KeepDensity(data) {
        if !(data.Has("Appearance") && data["Appearance"] is Map) || data["Appearance"].Has("Density")
            return false
        appearance := data["Appearance"]
        theme := appearance.Has("Theme") ? appearance["Theme"] : ""
        appearance["Density"] := TextTools.Match(theme, "i)^(Dark|Light|Midnight)Compact$") ? "Normal" : "Comfortable"
        return true
    }

    ; Settings that moved to the group of their Preferences page: [old section path, key, new section]. In version 7, and later
    ; ones listed after them (no new settings version needed: MoveGroups runs at every load)
    static MovedKeys := [
        ["General", "HideOnDeactivate", "Window"], ["General", "KeepLastQuery", "Window"], ["General", "KeepLastQueryMinutes", "Window"]
      , ["General", "ShowTips", "Window"], ["Appearance", "StatusBar", "Window"], ["Appearance", "Placeholder", "Window"]
      , ["Features.Recent", "RecentCount", "Window"]
      , ["General", "CapsLock", "Keyboard"], ["General", "CapsLockNotify", "Keyboard"], ["General", "CapsLockElevated", "Keyboard"]
      , ["General", "SwitchToEnglishInput", "Keyboard"], ["General", "RestoreInput", "Keyboard"], ["General", "SpaceToRun", "Keyboard"]
      , ["General", "TabKey", "Keyboard"], ["General", "HistorySize", "Keyboard"]
      , ["Features.Scripts", "Editor", "General"]                           ; the text editor, for more than scripts (#908)
    ]

    ; Moves those settings to their new group: a value only in the old place is moved there; when both places have one (an older ALTRun
    ; read this file and filled the old place in with its default), the new place wins and the old one is removed. Runs at every load, not
    ; only when upgrading, so going back to an older version and forward again tidies up by itself. Returns whether anything changed
    static MoveGroups(data) {
        changed := false
        for move in AppSettings.MovedKeys {
            from := data
            for name in StrSplit(move[1], ".")
                from := (from is Map && from.Has(name)) ? from[name] : ""
            key := move[2], group := move[3]
            if !(from is Map && from.Has(key))
                continue
            if !(data.Has(group) && data[group] is Map)
                data[group] := Map()
            if !data[group].Has(key)
                data[group][key] := from[key]
            from.Delete(key)
            changed := true
        }
        return changed
    }

    ; "SelectionTypes" -> "ContentTypes", and each custom command's "Selection" -> "ContentTypes" (settings version 8). Like MoveGroups it runs
    ; at every load: an older ALTRun reading this file fills "SelectionTypes" in with its defaults (and the user may edit them there), so
    ; when the new name is there too it wins and the old one is removed. Returns whether anything changed
    static RenameContentTypes(data) {
        changed := AppSettings._RenameKey(data, "SelectionTypes", "ContentTypes")
        if (data.Has("CustomCommands") && data["CustomCommands"] is Array)
            for command in data["CustomCommands"]
                if (command is Map && AppSettings._RenameKey(command, "Selection", "ContentTypes"))
                    changed := true
        return changed
    }

    ; map[oldKey] -> map[newKey] unless newKey is there already; oldKey is removed either way. Returns whether anything changed
    static _RenameKey(map, oldKey, newKey) {
        if !map.Has(oldKey)
            return false
        if !map.Has(newKey)
            map[newKey] := map[oldKey]
        map.Delete(oldKey)
        return true
    }

    ; The lists whose items have an Id (see the file structure above)
    static IdLists := ["CustomCommands", "Snippets", "SyncTasks"]

    static IsId(id) => (id is String) && TextTools.Match(id, "^[a-z0-9]{8}$") > 0

    ; Gives every item of the IdLists a valid Id of its own: a missing or malformed one is made; of two items with the same Id the first
    ; keeps it (a copy usually comes after its original; copying in Preferences drops the Id anyway). Valid Ids are never changed, since
    ; hotkeys refer to them. Returns whether anything changed
    static EnsureIds(data) {
        changed := false
        for name in AppSettings.IdLists {
            if !(data.Has(name) && data[name] is Array)
                continue
            taken := Map(), keep := Map()
            for item in data[name] {
                if !(item is Map)
                    continue
                id := item.Has("Id") ? item["Id"] : ""
                if (id is Integer && AppSettings.IsId(String(id)))         ; "Id": 12345678 written by hand: the same Id as text
                    item["Id"] := id := String(id), changed := true
                if (AppSettings.IsId(id) && !taken.Has(id))
                    taken[id] := true, keep[ObjPtr(item)] := true
            }
            for item in data[name] {
                if !(item is Map) || keep.Has(ObjPtr(item))
                    continue
                item["Id"] := AppSettings.NewId(taken)
                taken[item["Id"]] := true
                changed := true
            }
        }
        return changed
    }

    ; A random Id that isn't in taken (a Map of the Ids in use)
    static NewId(taken := "") {
        static chars := "abcdefghijklmnopqrstuvwxyz0123456789"
        loop {
            id := ""
            Loop 8
                id .= SubStr(chars, Random(1, 36), 1)
            if !(IsObject(taken) && taken.Has(id))
                return id
        }
    }

    ; The item of list (e.g. AppSettings.CustomCommands) with this Id, "" if none
    static ItemById(list, id) {
        if (id != "" && list is Array)
            for item in list
                if (item is Map && item.Has("Id") && item["Id"] == id)
                    return item
        return ""
    }

    ; Number settings and the range each one works in: [section path, key, lowest, highest]. A value outside its range (e.g. hand-edited
    ; into ALTRun.json, or an empty box in Preferences saved as 0) is moved to the nearest end; one that isn't a number gets the default.
    ; The ranges only keep out values that break something (a window narrower than the status bar, a list cut to nothing, a
    ; negative delay), so they are wide: any value a user would choose on purpose stays as it is
    static NumberRanges := [
        ["Window"                 , "KeepLastQueryMinutes", 0, 100000],    ; 0 = no limit
        ["Window"                 , "FrequentCount"       , 0, 100],
        ["Window"                 , "RecentCount"         , 0, 100],
        ["Keyboard"               , "HistorySize"         , 0, 1000],
        ["Keyboard"               , "SwitchToEnglishInput", 0, 2],
        ["Appearance"             , "Width"               , 450, 4000],    ; 450 = PreferencesWindow.MinWindowWidth (room for the status bar)
        ["Appearance"             , "VisibleRows"         , 1, 9],
        ["Appearance.Position"    , "X"                   , 0, 1000],      ; per mille of the screen
        ["Appearance.Position"    , "Y"                   , 0, 1000],
        ["Features.Applications"  , "Depth"               , 0, 10],
        ["Features.Snippets"      , "PasteDelay"          , 0, 10000],
        ["Features.Clipboard"     , "MaxItems"            , 1, 10000],
        ["Features.Clipboard"     , "KeepDays"            , 0, 3650],      ; 0 = never deleted for their age
        ["Features.Clipboard"     , "MaxItemLength"       , 1, 10000000],
        ["Features.Clipboard"     , "LocalFiles"          , 0, 2],
        ["Features.Clipboard"     , "MaxImages"           , 0, 1000],
        ["Features.Calculator"    , "RebarCover"          , 0, 1000],
        ["Features.Calculator"    , "MaxBarSpacing"       , 1, 10000],
        ["Features.Calculator"    , "HistoryCount"        , 1, 50],         ; at most CalculatorProvider.HistoryKeep are kept
        ["Features.FileSearch"    , "MaxResults"          , 1, 1000],
        ["Features.FileSearch"    , "DefaultResultsLimit" , 0, 100],
        ["Features.FileSearch"    , "MinQueryLength"      , 1, 50],
        ["Features.FileSearch"    , "ScopeDepth"          , 1, 32],
        ["Features.FileSearch"    , "MaxEntries"          , 1000, 2000000],
        ["Features.FileSearch"    , "RefreshMinutes"      , 5, 10080],     ; FileIndex uses at least 5 anyway
        ["Features.Sync"          , "KeepLogDays"         , 0, 3650],      ; 0 = kept
        ["Features.Screenshot"    , "Dim"                 , 0, 90],
        ["Features.Screenshot"    , "OutlineWidth"        , 1, 10],
        ["Features.Screenshot"    , "Delay"               , 1, 60],
        ["Features.Screenshot"    , "BarSeconds"          , 1, 60],
        ["Features.Screenshot"    , "JpegQuality"         , 10, 100],
        ["Features.Screenshot"    , "PinOpacity"          , 20, 100],
        ["Features.Screenshot"    , "ScrollMax"           , 1000, 60000],
        ["Features.Screenshot"    , "RecordFps"           , 1, 30],
        ["Extensions.QuickSwitch" , "RecentFolders"       , 0, 100]
    ]

    ; The hotkey that shows ALTRun (General.Hotkey) may be empty only while another way shows it: the second hotkey or double-tap.
    ; With none of the three it becomes Alt+Space again, so ALTRun can always be brought up. Returns whether it changed
    static EnsureShowHotkey(data) {
        if !(data.Has("General") && data["General"] is Map)
            return false
        general := data["General"]
        value(key) => general.Has(key) ? Trim(general[key]) : ""
        if (value("Hotkey") != "" || value("SecondaryHotkey") != "" || value("DoubleTap") != "")
            return false
        general["Hotkey"] := "!Space"
        Logger.Warn("AppSettings: no hotkey and no double-tap shows ALTRun, so General.Hotkey is Alt+Space again")
        return true
    }

    ; Puts the number settings of data in range (see NumberRanges), writing each change to the log. Whole numbers only: "700" and 7.6
    ; become 700 and 8. Sections that are missing or not Maps are skipped (_MergeDefaults fills them in first). Returns whether anything changed
    static ClampNumbers(data) {
        changed := false
        defaults := AppSettings.Defaults()
        for range in AppSettings.NumberRanges {
            section := data, defaultSection := defaults
            for name in StrSplit(range[1], ".") {
                section := (section is Map && section.Has(name)) ? section[name] : ""
                defaultSection := defaultSection[name]
            }
            key := range[2], low := range[3], high := range[4]
            if !(section is Map && section.Has(key))
                continue
            value := section[key]
            fixed := IsNumber(value) ? Max(low, Min(high, Round(value))) : defaultSection[key]
            if (value is Integer && value == fixed)
                continue
            section[key] := fixed
            changed := true
            if !(IsNumber(value) && value = fixed)                         ; "700" -> 700 is not worth a log line
                Logger.Warn("AppSettings: " range[1] "." key " = " (IsObject(value) ? Type(value) : value is String ? '"' value '"' : value) " is outside " low "-" high ", set to " fixed)
        }
        return changed
    }

    ; The settings in data that differ from defaults (Preferences → Advanced → "Changed Settings..." and Report a Problem), in key order
    ; -> [{Path: "General.Hotkey", Kind, Value, Default}...]. Kind "value": a number or text; "list": an array, compared as a whole
    ; (Value / Default = how many items, the items themselves are the user's commands, snippets, API keys...); "extra": a key the
    ; defaults don't have (a typo, or one an older version wrote), Default "". A missing key isn't listed: loading fills it in
    static ChangedSettings(data, defaults := "", prefix := "") {
        if !IsObject(defaults)
            defaults := AppSettings.Defaults()
        list := []
        for key, value in data {
            fullKey := prefix key
            if (fullKey = "SchemaVersion")
                continue
            if !defaults.Has(key) {
                list.Push({Path: fullKey, Kind: "extra", Value: value, Default: ""})
                continue
            }
            standard := defaults[key]
            if (value is Map && standard is Map) {
                if !standard.Count                                          ; a place ALTRun remembers something in (where the sync window was), not settings
                    continue
                for each in AppSettings.ChangedSettings(value, standard, fullKey ".")
                    list.Push(each)
            } else if (value is Array && standard is Array) {
                if (JSON.Stringify(value) !== JSON.Stringify(standard))
                    list.Push({Path: fullKey, Kind: "list", Value: value.Length, Default: standard.Length})
            } else if (value is Number && standard is Number) ? (value != standard)
                    : (IsObject(value) || IsObject(standard) || value !== standard) {     ; text case-sensitively: "!space" isn't "!Space"
                list.Push({Path: fullKey, Kind: "value", Value: value, Default: standard})
            }
        }
        return list
    }

    static _MergeDefaults(target, defaults) {
        changed := false
        for key, defaultValue in defaults {
            if !target.Has(key) {
                target[key] := defaultValue
                changed := true
            } else if (defaultValue is Map) {
                if (target[key] is Map) {
                    if AppSettings._MergeDefaults(target[key], defaultValue)
                        changed := true
                } else {
                    target[key] := defaultValue
                    changed := true
                }
            } else if (defaultValue is Array && !(target[key] is Array)) {
                target[key] := defaultValue
                changed := true
            }
        }
        return changed
    }

    ; Windows where snippets don't expand by default. Remote desktop clients: keys typed in them pass through this PC first, so
    ; this ALTRun would expand them too, and the result reaches the remote PC broken (its Ctrl+V pastes this PC's clipboard,
    ; typed Unicode characters don't get through); the ALTRun on the remote PC expands them instead (#572). Then password managers
    static DefaultExpandExclude := ["ahk_exe mstsc.exe", "ahk_exe ToDesk.exe", "ahk_exe SunloginClient.exe", "ahk_exe AnyDesk.exe"
        , "ahk_exe TeamViewer.exe", "ahk_exe rustdesk.exe", "ahk_exe KeePass.exe", "ahk_exe KeePassXC.exe"]

    ; a new copy on each call: callers may change the result freely
    static Defaults() {
        return Map(
            "SchemaVersion", AppSettings.CurrentVersion,
            "General", Map(
                "Hotkey"              , "!Space",
                "SecondaryHotkey"     , "!r",                               ; Alt+R
                "DoubleTap"           , "",                                ; double-tap Ctrl / Shift shows the search window (as in Listary); LCtrl / RCtrl / LShift / RShift / LAlt = only that key; "" = off
                "DoubleTapNotInGames" , 1,                                  ; double-tap does nothing while a game holds the mouse or runs in exclusive full screen (App.GameReason)
                "SingleTap"           , "",                                 ; one tap of the Win key alone shows the search window: Win / LWin / RWin; "" = off. Only in ALTRun.json (#943), as the Start menu no longer opens on a lone press
                "SelectionHotkey"     , "^!\",                              ; after selecting text / files: open their actions directly (Ctrl+Alt+\)
                "SelectionOpenHotkey" , "",                                 ; one selected file whose content type has an Open (Enter) command: run it; else the actions (#956); "" = off
                "HotkeySides"         , 0,                                  ; hotkeys recorded in Preferences keep the side of Ctrl / Alt / Shift / Win pressed (<!Space = left Alt + Space)
                "Language"            , "auto",                             ; auto or a language code in Resources\Lang (zh-CN / zh-TW / ja), en
                "LaunchAtLogin"       , 1,
                "ShowTrayIcon"        , 1,
                "FileManager"         , "explorer.exe",
                "SwitchToOpenFolder"  , 1,                                  ; File Explorer: a folder open in a window or tab already is shown there, not opened again
                "FolderNewTab"        , 0,                                  ; open folders in a new tab: File Explorer (Windows 11 22H2+, a window already open) / Total Commander (/O /T)
                "Browser"             , "",                                 ; program that opens web pages, parameters can follow; "" = the default browser
                "Editor"              , "",                                 ; text editor for scripts, ALTRun.json and logs, parameters can follow; "" = Windows' program for the type, else Notepad (#908)
                "SendToMenu"          , 1,
                "StartMenuShortcut"   , 1,
                "CheckForUpdates"     , 1,
                "SaveLog"             , 0
            ),
            "Window", Map(                                                  ; Preferences → Search Window
                "HideOnDeactivate"    , 1,
                "SingleClick"         , 0,                                  ; a click on a result runs it, as Enter does (#668); off: a click selects, a double-click runs
                "KeepLastQuery"       , 0,                                  ; restore the last search when shown (text selected)
                "KeepLastQueryMinutes", 5,                                  ; ... only within this many minutes after hiding (0 = no limit)
                "ShowTips"            , 1,                                  ; rotate usage tips in the empty search box
                "StatusBar"           , 1,                                  ; status bar at the bottom of the search window (the mode, the selected result's Enter action and →)
                "MenuIcon"            , 1,                                  ; the ALTRun icon right of the search box that opens the menu (#747); off: the box reaches the right edge
                "Placeholder"         , "",                                 ; gray text in the empty search box, empty = the default ("ALTRun Search")
                "ShowPinned"          , 1,                                  ; the empty search box lists the pinned items (Features.Recent.Pinned) first
                "ShowFrequent"        , 0,                                  ; ... then the most often opened items (#670), at most FrequentCount of them
                "FrequentCount"       , 5,
                "ShowRecent"          , 0,                                  ; ... then the recently opened items (Knowledge.Recent), at most RecentCount of them
                "RecentCount"         , 5                                   ; (an existing file without ShowRecent: see _KeepEmptyBox)
            ),
            "Keyboard", Map(                                                ; Preferences → Keyboard
                "CapsLock"            , "",                                 ; CapsLock: Layout = switch input language, Mode = toggle Chinese / English mode, "" = as usual (see CapsLockSwitch)
                "CapsLockNotify"      , 1,                                  ; show a "Caps Lock: on / off" notice when Caps Lock is toggled
                "CapsLockElevated"    , 0,                                  ; also in administrator windows: a small helper that only handles CapsLock runs as administrator from a scheduled task (see CapsLockHelper)
                "SwitchToEnglishInput", 0,                                  ; switch to English when shown: 1 = English (US) keyboard, 2 = English mode of the current input method
                "RestoreInput"        , 1,                                  ; with SwitchToEnglishInput: switch back to the previous input language after the window hides
                "SpaceToRun"          , 0,                                  ; Space runs the selected result (Shift+Space types a space)
                "SwitchToRunning"     , 0,                                  ; Enter on a program that has a window open switches to it; Shift+Enter starts another (WindowProvider.ProgramWindow)
                "TabKey"              , "Complete",                         ; Tab: "Complete" = complete the name / browse into a folder; "Next" = next result (Shift+Tab previous, Ctrl+Tab completes)
                "HistorySize"         , 30                                  ; searches Ctrl+Up / Down bring back
            ),
            "Appearance", Map(
                "Theme"      , "System",                                    ; a built-in theme (see ThemeManager; System = follow Windows dark / light) or Themes\<name>.json
                "Density"    , "Normal",                                    ; density (any theme): Comfortable (the theme's own size) / Normal / Compact, see ThemeManager.DensityScale
                "Width"      , 700,
                "VisibleRows", 8,
                "Fade"       , 0,                                           ; fade in / out when showing / hiding (see WindowFade)
                "ShowOn"     , "Mouse",                                     ; which screen: Mouse = under the mouse / Primary = primary screen / Active = the active window's
                "RememberPosition", 0,                                      ; remember the position after the window is dragged
                "Position"   , Map("X", 500, "Y", 200)                      ; the remembered position: per mille of the screen (see SearchWindow.Place)
            ),
            "Features", Map(
                "Applications", Map(
                    "Enabled"       , 1,
                    "Folders"       , ["A_Programs", "A_ProgramsCommon", "A_StartMenu", "A_StartMenuCommon", "A_Desktop", "A_DesktopCommon"],
                    "FileTypes"     , ["*.lnk", "*.exe", "*.url", "*.appref-ms"],
                    "Depth"         , 3,
                    "Exclude"       , "i)(uninstall|卸载|readme|help|documentation)",
                    "Hidden"        , [],                                   ; paths of applications deleted from the results (Ctrl+Del)
                    "StoreApps"     , 1,
                    "MatchPinyin"   , 1
                ),
                "CustomCommands", Map("Enabled", 1),
                "Snippets", Map(
                    "Enabled"     , 1,
                    "Keyword"     , "snip",
                    "Hotkey"      , "",                                     ; opens the search window listing all snippets
                    "SearchText"  , 1,                                      ; also search the text (at least 3 characters)
                    "PasteMode"   , "Auto",                                 ; Auto = short single-line text is typed, the rest goes through the clipboard; Clipboard = clipboard + Ctrl+V; Type = typed character by character
                    "PasteDelay"  , 300,
                    "AutoExpand"  , 1,                                      ; typing prefix + keyword in any program expands it
                    "ExpandPrefix", ";",
                    "ExpandExclude", AppSettings.DefaultExpandExclude.Clone(),                ; no expansion in these windows
                    "ExpandExcludeOff", []                                  ; the user's own of those whose check box in Preferences was cleared: kept there, without effect
                ),
                "Clipboard", Map(
                    "Enabled"      , 1,
                    "Keyword"      , "clip",
                    "Hotkey"       , "^!c",                                 ; opens the clipboard history directly
                    "MaxItems"     , 200,
                    "KeepDays"     , 0,                                     ; entries not used for this many days are deleted (not pinned ones); 0 = never
                    "MaxItemLength", 100000,                                ; content longer than this many characters isn't recorded
                    "Persist"      , 1,                                     ; 0 = in memory only, cleared on exit
                    "Images"       , 1,                                     ; record images too (saved as Clipboard\*.png, needs Persist = 1)
                    "LocalFiles"   , 2,                                     ; where it is stored: 0 = all in Data; 1 = images and very long entries only on this PC (%LOCALAPPDATA%\ALTRun); 2 = the history too (see ClipboardProvider.PlaceStorage)
                    "MaxImages"    , 50,
                    "FillThumbnails", 1,                                    ; image thumbnails fill the icon square (cropped); 0 = the whole image, shrunk to fit
                    "MergeDoubleCopy", 0,                                   ; press Ctrl+C twice quickly: append to the previous entry
                    "ShowSnippets" , 0,                                     ; the clipboard history ("clip", its hotkey) also lists matching snippets, after the entries
                    "IgnoreApps"   , ["KeePass.exe", "KeePassXC.exe", "1Password.exe", "Bitwarden.exe"],
                    "IgnoreAppsOff", []                                     ; the user's own of those whose check box in Preferences was cleared: kept there, without effect
                ),
                "Calculator", Map(
                    "Enabled"       , 1,
                    "Decimals"      , 10,                                   ; at most this many decimals in results (0-15; trailing zeros dropped, #1005)
                    "StructuralCalc", 0,                                    ; beam main bars / steel area below the result
                    "RmbUppercase"  , 0,                                    ; the amount in Chinese uppercase (RMB) below each calculation result (#914)
                    "RebarCover"    , 40,                                   ; cover (mm, each side)
                    "MaxBarSpacing" , 300,                                  ; maximum spacing of main bars (mm)
                    "BarSizes"      , [13, 16, 20, 25, 32],                 ; bar diameters listed in the steel area row (mm)
                    "BarPrefix"     , "H",                                  ; bar symbol prefix (H / T / Y / Φ...)
                    "Currency"      , 0,                                    ; currency conversion (100 usd to sgd): exchange rates downloaded daily from frankfurter.dev, off by default
                    "History"       , 0,                                    ; remember calculations whose result was used (Data\CalcHistory.json, #583)
                    "HistoryCount"  , 3                                     ; history rows below a result; "=" alone lists all
                ),
                "WebSearch", Map(
                    "Enabled"  , 1,
                    "Engines"  , AppSettings._DefaultEngines(),
                    "Fallbacks", ["google", "files", "bing"]                ; fallbacks shown when there are no results at all (engine Id or "files")
                ),
                "FileSearch", Map(
                    "Enabled"            , 1,
                    "Keywords"           , ["open", "find", "file"],
                    "FolderKeywords"     , ["folder"],                      ; "folder budget" searches folders only
                    "RecentKeywords"     , ["recent"],                      ; "recent budget" searches the sources below
                    "RecentWindows"      , 1,                               ; recent: Windows' recent items (files and folders)
                    "RecentFileManager"  , 0,                               ; recent: folders left in the file manager (Total Commander, FolderHistory)
                    "TypeFilters"        , [                                ; "doc report" searches only files with these extensions; one "keyword = ext ..." per line
                        "doc = doc docx xls xlsx xlsm csv ppt pptx pdf txt md rtf odt ods",
                        "pic = jpg jpeg png gif bmp tif tiff webp svg ico heic",
                        "video = mp4 mkv avi mov wmv flv webm m4v",
                        "audio = mp3 wav flac aac m4a ogg wma",
                        "zip = zip rar 7z tar gz tgz bz2 xz iso",
                        "exe = exe msi bat cmd ps1 lnk",
                        "cad = dwg dxf dgn dwf rvt ifc skp"
                    ],
                    "SpacePrefix"        , 1,                               ; Space first in the empty search box = search files only, as in Alfred
                    "QuotePrefix"        , 1,                               ; starting with ' searches files directly, as in Alfred
                    "MaxResults"         , 30,
                    "InDefaultResults"   , 0,                               ; also show matching files / folders when typing a name (off by default, so unrelated files from the whole disk don't mix in)
                    "DefaultResultsLimit", 6,
                    "DefaultResultsMatch", "Start",                         ; files in normal results: Start = the name or a word in it starts with the text, Contains = anywhere in the name
                    "MinQueryLength"     , 2,
                    "UseEverything"      , 1,                               ; while Everything runs, query the whole disk over IPC
                    "EverythingFilter"   , "!C:\Windows\ !\AppData\ !\$Recycle.Bin\",
                    "EverythingPath"     , "",                              ; where Everything.exe is; empty = find it (only used for "Search in Everything")
                    "EverythingMatchPath", 0,                               ; file search mode: the words match the full path in Everything (#909)
                    "ScopeFolders"       , ["A_Desktop", "A_MyDocuments", "%UserProfile%\Downloads"],   ; what the built-in index covers when there is no Everything
                    "ScopeDepth"         , 4,
                    "ScopeExclude"       , "i)\\(node_modules|\.git|\.svn|\.hg|__pycache__|\.venv|venv|\.tox|\.cache|\.idea|\.vs|\$RECYCLE\.BIN)(\\|$)",   ; code repositories, virtual environments, IDE caches: often tens of thousands of files that would fill MaxEntries
                    "MaxEntries"         , 30000,
                    "RefreshMinutes"     , 60
                ),
                "Terminal", Map(
                    "Enabled", 1,
                    "Prefix" , ">",
                    "Shell"  , "cmd"                                        ; cmd / powershell / pwsh / wt
                ),
                "Help", Map("Enabled", 1),                                  ; typing ? shows every input syntax and shortcut
                "LargeType", Map("Enabled", 0),                             ; "Large Type" with Ctrl+L / in the actions panel (off for new installs; older settings files keep it on)
                "ContextMenu", Map("Enabled", 0),                           ; "Windows Context Menu" in the actions panel of files and folders
                "Bookmarks", Map(
                    "Enabled"         , 1,
                    "Keyword"         , "bm",                               ; "bm word" searches bookmarks only
                    "InDefaultResults", 1,                                  ; also show matching bookmarks when typing a name (after applications and commands)
                    "BrowserFolders"  , []                                  ; User Data (or profile) folders of portable / other Chromium browsers: bookmarks and history (#492)
                ),
                "BrowserHistory", Map(
                    "Enabled", 1,
                    "Keyword", "h"                                          ; "h word" searches browser history (only with the keyword: history is private)
                ),
                "SearchHistory", Map(
                    "Enabled", 1,
                    "Keyword", "hs"                                         ; "hs words" searches the earlier searches (#840); how many are kept: Keyboard.HistorySize
                ),
                "Screenshot", Map(                                          ; ScreenshotProvider and Src\Extensions\Screenshot
                    "Enabled"      , 1,
                    "Hotkey"       , "PrintScreen",                         ; choose an area; the other commands get hotkeys on the Hotkeys page
                    "Keyword"      , "ss",                                  ; "ss " lists the screenshot commands
                    "AfterChoosing", "adjust",                              ; "adjust": the outline can be changed and drawn on first; "copy": copied at once
                    "Detect"       , "window",                              ; what a click takes: "window", "controls" (also buttons and panes, the wheel goes in and out) or "off"
                    "Snap"         , 0,                                     ; the outline goes to the edges of windows while it is dragged; not with Alt
                    "Middle"       , "pin",                                 ; the middle button: "pin" / "save" / "ocr" / "off"
                    "Magnifier"    , 1,
                    "Dim"          , 45,                                    ; % the screen is darkened while choosing
                    "OutlineColor" , "0078D7",
                    "OutlineWidth" , 2,
                    "Cursor"       , 0,                                     ; the mouse pointer in the picture
                    "Delay"        , 3,                                     ; seconds, for the command "After a Delay"
                    "BarSeconds"   , 5,                                     ; how long the bar stays beside a copied picture
                    "Folder"       , "",                                    ; "" = Pictures\Screenshots; "%OneDrive%\Screenshots", or any folder
                    "FileName"     , "Screenshot_{yyyyMMdd}_{HHmmss}",      ; dates and times, {window}, {size}
                    "Format"       , "png",                                 ; png / jpg / bmp
                    "JpegQuality"  , 90,
                    "HidePrivate"  , 0,                                     ; e-mail addresses and phone numbers are covered by themselves
                    "PasteAfter"   , 0,                                     ; a copied picture is pasted into the window the user came from
                    "PinAfter"     , 0,                                     ; ... and pinned
                    "CopyFile"     , 0,                                     ; a saved file is copied, to paste it as an attachment
                    "AutoSave"     , 0,
                    "ShowFile"     , 0,                                     ; a saved file is shown in its folder, in the file manager
                    "PinOpacity"   , 100,
                    "PinBorder"    , 1,
                    "PinThrough"   , 0,                                     ; clicks go to what is under a pinned picture (until "Let Pinned Pictures Be Clicked Again")
                    "Border"       , 0,                                     ; a border in the picture, as the outline: OutlineColor, OutlineWidth
                    "ScrollMax"    , 20000,                                 ; the longest long screenshot, in pixels
                    "RecordFormat" , "mp4",                                 ; mp4 / gif (at most 10 pictures a second)
                    "RecordFps"    , 30,
                    "RecordCursor" , 1,
                    "RecordSound"  , 1,                                     ; what the speakers play, in an MP4
                    "RecordHideBar", 1                                      ; its bar isn't in the recording where it lies on the area; then not on a remote screen either
                ),
                "Sync", Map(
                    "Enabled"    , 1,                                       ; the sync tasks (SyncTasks) in the search results
                    "Keyword"    , "sync",                                  ; "sync " lists them all, "sync proj" searches only them
                    "AutoPreview", 0,                                       ; opening a task's window (Enter in the search window, Sync... in Preferences) starts its preview
                    "KeepLogDays", 30,                                      ; logs in %TEMP%\ALTRun\SyncLogs older than this are deleted (0 = kept)
                    "Window"     , Map()                                    ; where the sync window was last closed (Left, Top, Right, Bottom, Maximized; see SyncPreview)
                ),
                "Scripts", Map(
                    "Enabled"    , 1,                                       ; scripts in the Scripts\ folder become commands
                    "Keyword"    , "script",                                ; "script backup" searches scripts only, "script " lists them all
                    "Folder"     , "",                                      ; the Scripts folder; "" = Scripts\ next to ALTRun (portable) or in the user data folder (#802)
                    "Subfolders" , 0                                        ; 1: its subfolders too (not Lib, node_modules, venv, . or _ folders; #975)
                ),
                "Recent", Map(
                    "Enabled"    , 1,                                       ; always on (not in Preferences): Window.ShowPinned / ShowRecent decide what shows
                    "Pinned"     , []                                       ; items pinned to the empty search box ("Pin" in the actions panel)
                ),
                "Windows", Map(
                    "Enabled"         , 1,
                    "Keyword"         , "w",                                ; "w title" searches open windows only, "w " lists them all
                    "InDefaultResults", 1,                                  ; also show windows whose title matches well when typing (at most 3)
                    "HideNotice"      , 1                                   ; "Hide Window" says so, and how to show it again; 0: only when it failed (#1071)
                ),
                "Menu", Map(
                    "Enabled", 1,
                    "Keyword", "m"                                          ; "m " lists the menu bar of the program ALTRun was opened from, "m word" filters it
                ),
                "System", Map(
                    "Enabled"       , 1,
                    "ConfirmActions", 1,                                    ; confirm before shutdown / restart / sign out / emptying the Recycle Bin
                    "SettingsPages" , 1,                                    ; search the pages of Windows Settings (display, Bluetooth, WLAN...)
                    "Hidden"        , []                                    ; Ids of system commands deleted from the results (Ctrl+Del)
                )
            ),
            "Extensions", Map(
                "QuickSwitch", Map(
                    "Enabled"          , 1,
                    "Hotkey"           , "^g",                              ; the jump hotkey: folder of the TC / Opus / Explorer window used last
                    "MenuHotkey"       , "^+g",                             ; folder menu: every TC panel, Explorer window and recent folder
                    "Favorites"        , [],                                ; favorite folders, in the folder panel's star menu (right-click a row there to add / remove)
                    "FavoritesNoSubfolders", 0,                             ; 1: the star menu lists the favorites only, not their subfolders (#687)
                    "RecentFolders"    , 10,                                ; how many recent folders the menu lists, 0 = none
                    "PanelSearch"      , "auto",                            ; panel search box: auto = files too in dialogs that open files, folders = folders only, all = folders and files
                    "ShowPanel"        , 1,                                 ; show the folder panel below a dialog as soon as it appears (as in Listary); one click jumps there
                    "AutoSwitch"       , 0,
                    "AutoSwitchOnOpen" , 0,                                 ; a dialog that has just opened jumps too, to the file manager used last (overrides the folder the program remembers)
                    "StandardDialogs"  , 1,                                 ; the standard Open / Save dialogs (ahk_class #32770)
                    "DialogWindows"    , [],                                ; dialogs programs draw themselves, e.g. "ahk_class SunAwtDialog" (Java)
                    "DialogWindowsOff" , [],                                ; those of them whose check box in Preferences was cleared: kept there, Quick Switch doesn't act in them
                    "BrowseDialogs"    , 1,                                 ; also the old "Browse for Folder" dialog (folder tree only, SHBrowseForFolder)
                    "ExtractDialogs"   , 1,                                 ; also the extract windows of WinRAR / 7-Zip: the folder goes into the path box, no Enter (Enter would extract), no automatic jump
                    "WpsDialogs"       , 1,                                 ; also the Open / Save dialogs of WPS Office, which it draws itself (FileDialogs.LooksLikeWpsDialog)
                    "GimpDialogs"      , 1,                                 ; and those of GIMP (FileDialogs.LooksLikeGimpDialog)
                    "PdfxDialogs"      , 1,                                 ; and those of PDF-XChange Editor (PdfxDialog)
                    "BlenderDialogs"   , 1,                                 ; and the file window of Blender (BlenderDialog)
                    "AdminDialogs"     , 0,                                 ; also dialogs of programs running as administrator: the helper with administrator rights jumps them (AdminHelper)
                    "ExcludeWindows"   , ["ahk_class SysListView32", "ahk_exe Explorer.exe"],   ; (TC no longer, 12-17: its lister's Open dialog is a real one; its own dialogs aren't #32770)
                    "AutoSwitchExclude", [],                                ; no automatic jump in these dialogs (the hotkey still works)
                    "AddressBarDialogs", ["ahk_exe WXWork.exe"]             ; standard dialogs that jump through the address bar: WeCom sends a folder put in the file name box (#600); not in Preferences. More programs go into QuickSwitch.AddressBarPrograms
                ),
                "AutoDate", Map(
                    "Enabled"      , 1,
                    "DateFormat"   , "dd.MM.yyyy",
                    "Separator"    , " - ",                                 ; before the date; "" = right after the name (#830)
                    "Hotkey"       , "^d",                                  ; one hotkey: the window decides between renaming and appending
                    "RenameWindows", ["ahk_class CabinetWClass", "ahk_class Progman", "ahk_class WorkerW", "ahk_class #32770", "ahk_class TTOTAL_CMD", "ahk_class TSTDTREEDLG", "ahk_class TCOMBOINPUT"],   ; TC: main window, dialogs, rename box
                    "RenameWindowsOff", [],                                 ; the user's own of those whose check box in Preferences was cleared: kept there, without effect
                    "Arke"         , 1,                                     ; Arke's rename box, through its interface (#938)
                    "AppendWindows", ["ahk_class TCmtEditForm", "ahk_exe notepad.exe", "ahk_exe Notepad4.exe", "ahk_class XLMAIN"],
                    "AppendWindowsOff", []
                ),
                "TypeToSearch", Map(
                    "Enabled", 0                                            ; typing in File Explorer's file list searches that folder, as in Listary; on: Explorer's own type-to-select is lost
                )
            ),
            "Hotkeys", [                                                    ; examples: global, only in one program, only in ALTRun
                Map("Key", "^!#v", "Action", "PastePlain", "WinTitle", ""),                         ; same key as PowerToys "Paste as plain text"
                Map("Key", "^!f", "Action", "Search", "SearchText", "folder {selection}", "WinTitle", ""),   ; Search opens the search window with this text: folders, named like the selected text
                Map("Key", "^!r", "Action", "Search", "SearchText", "recent ", "WinTitle", ""),              ; recent files and folders
                Map("Key", "^!d", "Action", "Search", "SearchText", "doc {selection}", "WinTitle", ""),      ; documents only (the "doc" file type filter)
                Map("Key", "^!t", "Action", "TerminalHere", "WinTitle", "ahk_class CabinetWClass"), ; File Explorer
                Map("Key", "^r", "Action", "RebuildIndex", "WinTitle", "ALTRun")
            ],
            "CustomCommands", AppSettings._DefaultCommands(),
            "ContentTypes", AppSettings._DefaultContentTypes(),             ; the user's content types (see ContentTypes)
            "Snippets", AppSettings._DefaultSnippets(),
            "SyncTasks", [],                                                ; folder sync tasks run with robocopy (see RoboSync)
            "EnvironmentVariables", []                                      ; ALTRun's own %variables% (see EnvironmentVariables, #829)
        )
    }

    ; The default custom commands: one of each type, so new users see what they can do (existing users aren't affected)
    static _DefaultCommands() {
        commands := []
        for row in [
            ; file / program: runs the program or opens the file; Arguments are passed along
            ["Notepad"             , "File"   , "notepad.exe"            , ""                                       , "np", "Text files"],   ; also opens a selected text file
            ["Edit hosts file"     , "File"   , "notepad.exe"            , "C:\Windows\System32\drivers\etc\hosts"  , "hosts"],
            ["Paint"               , "File"   , "mspaint.exe"            , ""                                       , "", "Images"],         ; also opens a selected image
            ; folder: opens in the file manager; built-in variables such as A_Desktop or environment variables such as %UserProfile% work
            ["Desktop"             , "Folder" , "A_Desktop"              , ""                                       , ""],
            ["Downloads"           , "Folder" , "%UserProfile%\Downloads", ""                                       , "dl"],
            ["ALTRun Folder"       , "Folder" , "A_ScriptDir"            , ""                                       , ""],
            ["Documents subfolder" , "Folder" , "%UserProfile%\Documents\{query}", ""                               , "docs"],   ; {query}: "docs <folder name>"
            ; command line: program + arguments
            ["IP Configuration"    , "Command", "cmd.exe"                , "/k ipconfig /all"                       , "ipconfig"],
            ["Ping"                , "Command", "cmd.exe"                , "/k ping {query}"                        , "ping", "IP"],   ; {query}: "ping 10.0.0.1"; also for a selected IP address
            ; URL: a web page, or a system link such as ms-settings:
            ["ALTRun on GitHub"    , "Url"    , "https://github.com/zhugecaomao/ALTRun", ""                     , "altrun"],
            ["Google Maps"         , "Url"    , "https://www.google.com/maps/search/{query}", ""                 , "maps", "Coordinates"],   ; {query}: "maps Changi Airport"; also selected coordinates
            ["Send Email"          , "Url"    , "mailto:{query}"         , ""                                       , "mail", "Email"],      ; a new email to a selected address
            ["Windows Update"      , "Url"    , "ms-settings:windowsupdate", ""                                  , ""]
        ]
        {
            command := Map("Title", row[1], "Type", row[2], "Target", row[3], "Arguments", row[4], "Keyword", row[5])
            if (row.Length >= 6)
                command["ContentTypes"] := row[6]                          ; shown first for a selection of these content types
            commands.Push(command)
        }
        return commands
    }

    ; Typical content types (see ContentTypes): text by a regular expression, files by extension.
    ; New installs get them; "Add Examples" on Preferences → Selection adds the missing ones
    static _DefaultContentTypes() {
        types := []
        for row in [
            ["Email"      , "Text", "^[\w.+-]+@[\w-]+(\.[\w-]+)+$"],                ; the default "Send Email" is for it
            ["IP"         , "Text", "^(\d{1,3}\.){3}\d{1,3}$"],                     ; "Ping"
            ["Coordinates", "Text", "^-?\d{1,2}\.\d+,\s*-?\d{1,3}\.\d+$"],         ; "Google Maps", e.g. 1.3521, 103.8198
            ["Text files" , "File", "txt, log, ini, csv, json, md, xml"],         ; "Notepad"
            ["Images"     , "File", "jpg, jpeg, png, gif, bmp, webp"]               ; "Paint"
        ]
            types.Push(Map("Name", row[1], "Kind", row[2], "Pattern", row[3]))
        return types
    }

    ; The default snippets: dates, the clipboard and a few common email lines (type ;keyword to expand, or search the name in the search window)
    static _DefaultSnippets() {
        snippets := []
        for row in [
            ["Today's date"             , "today", "{date}"],
            ["Date and time"            , "now"  , "{datetime}"],
            ["Paste as plain text"      , "plain", "{clipboard}"],
            ["Email: thank you"         , "thx"  , "Hi {cursor},`r`n`r`nThank you for your email. I will look into it and get back to you shortly.`r`n`r`nBest regards,"],
            ["Email: please find attached", "pfa", "Hi,`r`n`r`nPlease find attached {cursor} for your reference.`r`n`r`nBest regards,"],
            ["Email: meeting request"   , "meet" , "Hi,`r`n`r`nWould you be available for a short meeting on {cursor}? Please let me know a time that suits you.`r`n`r`nThanks,"],
            ["Email signature"          , "sig"  , "Best regards,`r`n`r`nYour Name`r`nJob Title | Company`r`nPhone: +1 234 567 890"],
            ["My address"               , "addr" , "123 Example Street`r`nCity, Country 12345"]
        ]
            snippets.Push(Map("Name", row[1], "Keyword", row[2], "Text", row[3], "AutoExpand", 1))
        return snippets
    }

    static _DefaultEngines() {
        engines := []
        for row in [
            ["google"   , "g"   , "Google"   , "https://www.google.com/search?q={query|clipboard}"],
            ["bing"     , "bing", "Bing"     , "https://www.bing.com/search?q={query|clipboard}"],
            ["baidu"    , "bd"  , "Baidu"    , "https://www.baidu.com/s?wd={query|clipboard}"],
            ["github"   , "gh"  , "GitHub"   , "https://github.com/search?q={query|clipboard}"],
            ["wikipedia", "wiki", "Wikipedia", "https://en.wikipedia.org/wiki/Special:Search?search={query|clipboard}"],
            ["youtube"  , "yt"  , "YouTube"  , "https://www.youtube.com/results?search_query={query|clipboard}"],
            ["taobao"   , "tb"  , "Taobao"   , "https://s.taobao.com/search?q={query|clipboard}"],
            ["jd"       , "jd"  , "JD.com"   , "https://search.jd.com/Search?keyword={query|clipboard}&enc=utf-8"],
            ["translate", "tr"  , "Google Translate", "https://translate.google.com/?sl=auto&tl=zh-CN&text={query|clipboard}"]
        ]
            engines.Push(Map("Id", row[1], "Keyword", row[2], "Title", row[3], "Url", row[4]))
        return engines
    }
}
