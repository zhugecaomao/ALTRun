;===============================================================================
; SystemProvider.ahk - system commands / Windows tools / ALTRun commands / clipboard text tools (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Every command has a fixed Id; the Hotkeys list in ALTRun.json refers to commands by Id, for example:
;   { "Key": "^!t", "Action": "TerminalHere", "WinTitle": "ahk_class CabinetWClass" }
; The available Ids are in the list in Commands(); the function names of old versions (2.x) still work through Aliases.
; More Ids only for hotkeys: "ToggleWindow" (show / hide the search window), "Show" (show it) and "Search" (show it with the hotkey
; entry's "SearchText" in the search box, {selection} replaced by the selected text: { "Key": "^!f", "Action": "Search", "SearchText": "folder {selection}" }).
;
; Shutdown / restart / sign out / hibernate / empty Recycle Bin ask first (Features.System.ConfirmActions).
;
; Usage:
;   SystemProvider.RunCommand("Lock")
;===============================================================================

class SystemProvider {
    static Id := "System"
    static _commands := ""

    static Aliases := Map(
        "Options", "Preferences", "Reindex", "RebuildIndex", "RestartApp", "Reload", "Exit", "Quit",
        "Update", "CheckUpdate", "TurnMonitorOff", "MonitorOff", "MuteVolume", "Mute",
        "IncreaseVolume", "VolumeUp", "DecreaseVolume", "VolumeDown", "ShutdownMachine", "Shutdown",
        "RestartMachine", "Restart", "HibernateMachine", "Hibernate", "OpenTerminalHere", "TerminalHere",
        "ListProcess", "TaskManager", "ListService", "Services", "ClipUpper", "TextUpper",
        "ClipLower", "TextLower", "ClipTitleCase", "TextTitle", "ClipReverse", "TextReverse",
        "ClipSortAsc", "TextSortAsc", "ClipSortDesc", "TextSortDesc", "ClipTrimLines", "TextTrimLines",
        "ClipRemoveBlankLines", "TextRemoveBlank", "ClipDedupeLines", "TextDedupe",
        "ClipToTraditional", "TextToTraditional", "ClipToSimplified", "TextToSimplified", "UrlEncode", "TextUrlEncode",
        "Activate", "Show",
        "ListProcesses", "TaskManager", "ListServices", "Services"                ; removed in 2026.11 (a text dump of tasklist / net start)
    )

    ; Moved to the script library in 2026.12 (T22: hardly ever used, and not about searching and launching): Id -> the item of
    ; MediaScript that does the same. A custom hotkey with one of these Ids (or an old name in Aliases) runs that item when the script
    ; is in the Scripts folder, and otherwise says where the command went; pinned or recent ones are simply no longer listed
    static MovedToScript := Map("MediaPlayPause", "play", "MediaNext", "next", "MediaPrev", "prev", "MediaStop", "stop",
        "Mute", "mute", "VolumeUp", "up", "VolumeDown", "down")
    static MediaScript := "Media Keys.ahk"

    ; The Id a moved command has (an old name too), "" for any other
    static MovedId(id) {
        id := SystemProvider.Aliases.Has(id) ? SystemProvider.Aliases[id] : id
        return SystemProvider.MovedToScript.Has(id) ? id : ""
    }

    ; A custom hotkey's search text with {selection} (any case) replaced by the text selected in the program in front: on one line
    ; (line breaks and runs of spaces as one space), at most 100 characters; nothing selected, or files: left out ("folder ").
    ; The selection is copied only when the text asks for it: with nothing selected, waiting for the copy takes up to 2 s (SelectionActions.WaitMs).
    ; selection: the copied selection ({Text} / {Files} / ""), given by the tests
    static FillSearchText(template, selection?) {
        if !TextTools.Match(template, "i)\{selection\}")
            return template
        if !IsSet(selection)
            selection := SelectionActions.Capture()
        text := (IsObject(selection) && selection.HasOwnProp("Text")) ? Trim(TextTools.Replace(selection.Text, "\s+", " ")) : ""
        if (StrLen(text) > 100)
            text := RTrim(SubStr(text, 1, 100))
        return TextTools.Replace(template, "i)\{selection\}", StrReplace(text, "$", "$$"))
    }

    static Init() {
        SystemProvider.Commands()
    }

    static Search(query) {
        results := []
        needle := StrLower(query.Text)
        hidden := SystemProvider._HiddenIds()
        options := AppSettings.Feature("System")
        settingsPages := !options.Has("SettingsPages") || options["SettingsPages"]
        shots := ScreenshotProvider.IsOn, windows := HiddenWindows.IsOn, checkScore := 0
        for command in SystemProvider.Commands() {
            if (hidden.Has(command["Id"]) || !settingsPages && command.Has("IsSetting") || !shots && command.Has("IsShot") || !windows && command.Has("IsWindow"))
                continue
            score := FuzzyMatcher.BestKey(needle, command["Keys"])
            if (score <= 0)
                continue
            if (command["Id"] = "CheckUpdate")
                checkScore := score
            else if (command["Id"] = "UpdateTest" && checkScore > 0)         ; "update" is for the usual check: the test build only after it
                score := Min(score, checkScore - 0.5)
            results.Push(SystemProvider.ItemFor(command, score))
            if (command["Id"] = "CheckUpdate" && IsObject(update := UpdateChecker.PendingItem())) {
                update.Score := score + 1                                   ; with a new version available, searching "update" puts "Update" before "Check for updates"
                results.Push(update)
            }
            if (command["Id"] = "CheckUpdate" && IsObject(scripts := ScriptUpdates.PendingItem())) {
                scripts.Score := score + 0.5                                ; newer library scripts: after ALTRun's own update
                results.Push(scripts)
            }
        }
        return results
    }

    static ItemFor(command, score) => ResultItem(command["Title"], command["Subtitle"], {
        Icon: command["Icon"], Uid: "system:" command["Id"], Score: score, Source: command,
        OnRun: SystemProvider._Runner(command["Id"]), WaitKeysUp: (command["Id"] = "Quit" || command["Id"] = "Reload"),
        RunAsAdmin: command.Has("RunAsAdmin") ? SystemProvider._AdminRunner(command["Id"]) : "",
        OnReveal: command.Has("Reveal") ? command["Reveal"] : ""
    })
    static Find(id) {
        for command in SystemProvider.Commands()
            if (command["Id"] = id)
                return command
    }

    ;---------------------------------------------------------------------------
    ; Hides commands that aren't needed (Ctrl+Del / right-click "Delete" in the results); hotkeys and other places can still call them by Id
    ;---------------------------------------------------------------------------
    static DeleteItem(item) {
        return SystemProvider.Hide(item.Source["Id"])
    }

    static DeletePrompt(item) {
        return I18n.T("Sys.ConfirmHide", item.Title)
    }

    static Hide(id) {
        if SystemProvider._HiddenIds().Has(id)
            return true
        AppSettings.Feature("System")["Hidden"].Push(id)
        return AppSettings.Save()
    }

    ; The hidden list -> Map (case-insensitive), rebuilt when the list changes (a new array or a different count)
    static _HiddenIds() {
        static cache := "", cacheFor := ""
        hidden := AppSettings.Feature("System")["Hidden"]
        signature := ObjPtr(hidden) ":" hidden.Length
        if (cacheFor != signature) {
            cache := Map()
            cache.CaseSense := "Off"
            for id in hidden
                cache[Trim(id)] := true
            cacheFor := signature
        }
        return cache
    }

    ; Results for the empty search box: when a new version was found in the background, "New version available: ALTRun x" (as in Alfred, no popup),
    ; then newer versions of the script library's scripts (ScriptUpdates)
    static EmptyResults() {
        results := []
        for item in [UpdateChecker.PendingItem(), ScriptUpdates.PendingItem()]
            if IsObject(item)
                results.Push(item)
        return results
    }

    static _Runner(id) {
        return (*) => SystemProvider.RunCommand(id)
    }

    ; A Windows tool as administrator (#158): the command's RunAsAdmin (see tool() in Commands)
    static _AdminRunner(id) {
        return (*) => SystemProvider.RunCommandAsAdmin(id)
    }
    static RunCommandAsAdmin(id) {
        for command in SystemProvider.Commands()
            if (command["Id"] = id && command.Has("RunAsAdmin"))
                return command["RunAsAdmin"].Call()
        Logger.Error("SystemProvider: no administrator run for " id)
    }

    static _PageOpener(pageKey) => () => App.OpenPreferences(pageKey)

    ; Pastes the clipboard without formatting (fonts, colors, tables...) and restores the clipboard afterwards. Can be set to Ctrl+Shift+V in custom hotkeys:
    ; with a hotkey it pastes into the current window; run from the search window it pastes into the window active before showing
    static PastePlainText() {
        text := ClipboardData.ReadText(&ok)
        if !ok
            return App.Notify(I18n.T("Clipboard.Busy"), 3000)
        if (text = "")
            return App.Notify(I18n.T("Sys.PastePlainEmpty"))
        active := WinExist("A")
        ActionCatalog.PasteText(text, !active || (IsObject(SearchWindow.Gui) && active = SearchWindow.Gui.Hwnd))
    }

    ; searchText: only for "Search", typed into the search box (a custom hotkey that opens ALTRun with "folder {selection}", for example)
    static RunCommand(id, searchText := "") {
        if SystemProvider.Aliases.Has(id)
            id := SystemProvider.Aliases[id]
        if SystemProvider.MovedToScript.Has(id)
            return SystemProvider._RunMoved(id)
        if (id = "ToggleWindow")
            return SearchWindow.Toggle()
        if (id = "Search")
            return SearchWindow.Show(SystemProvider.FillSearchText(searchText))
        if (id = "Show")
            return SearchWindow.Show()
        for command in SystemProvider.Commands() {
            if (command["Id"] != id)
                continue
            if (command["Confirm"] && AppSettings.Feature("System")["ConfirmActions"]) {
                if (MsgBox(I18n.T("Sys.ConfirmTitle", command["Title"]), App.Name, "YesNo Icon?") != "Yes")
                    return
            }
            Usage.CountCommand(id)                                          ; per command, also from hotkeys (T22: which commands are used)
            return command["Run"].Call()
        }
        Logger.Error("SystemProvider: unknown command " id)
    }

    ; A moved command: its item in MediaScript, run as Enter on it in the search window would; without the script, where it went
    static _RunMoved(id) {
        ScriptProvider._RefreshIfChanged()                                  ; just added to the Scripts folder: found at once
        script := ScriptProvider.FindByFileName(SystemProvider.MediaScript)      ; also in a subfolder
        if IsObject(script)
            return ScriptFilter.RunItem(script, SystemProvider.MovedToScript[id], "")
        Logger.Warn("SystemProvider: " id " is in the script library now, and " SystemProvider.MediaScript " isn't in the Scripts folder")
        ScriptProvider.NotifyFn.Call(I18n.T("Sys.MovedToScript", id, SystemProvider.MediaTitle()), 5000)
    }

    static MediaTitle() => StrReplace(SystemProvider.MediaScript, ".ahk")

    ; the command table is built once (titles follow the current language)
    static Commands() {
        if IsObject(SystemProvider._commands)
            return SystemProvider._commands
        list := []
        add(id, titleKey, icon, fn, confirm := false, subtitleKey := "Sys.Subtitle", title := "", english := "") {
            title := (title != "") ? title : I18n.T(titleKey)
            english := (english != "") ? english : I18n.Strings[titleKey]
            keys := [FuzzyMatcher.Key(title), FuzzyMatcher.Key(id), (english != title) ? FuzzyMatcher.Key(english) : "", FuzzyMatcher.PinyinKey(title)]
            list.Push(Map("Id", id, "Title", title, "English", english, "Keys", keys,
                "Subtitle", I18n.T(subtitleKey), "Icon", icon, "Run", fn, "Confirm", confirm))
        }
        ; a tool that is a program or console (.exe, .msc) can also run as administrator (#158); not Explorer (a second, elevated
        ; Explorer isn't allowed by default) or Printers (a shell folder through control.exe)
        tool(id, titleKey, target, arguments := "", icon := "") {
            add(id, titleKey, (icon != "") ? icon : target, () => Run(Trim(target " " arguments)), false, "Tool.Subtitle")
            if (TextTools.Match(target, "i)\.(exe|msc)$") && id != "Explorer" && id != "Printers")
                list[list.Length]["RunAsAdmin"] := () => ActionCatalog.RunAsAdmin(target, arguments)
        }
        system32 := A_WinDir "\System32\"
        text(id, titleKey, fn) => add(id, titleKey, ClipboardProvider.Icon, () => SystemProvider.TransformClipboard(fn))

        ; --- ALTRun ---
        add("Preferences" , "Sys.Preferences" , "res:imageres.dll,-114" , () => App.OpenPreferences())
        for pageKey in PreferencesWindow.PageKeys                          ; one entry per settings page that opens it directly ("ALTRun Preferences: Appearance");
            add("Preferences." SubStr(pageKey, 12), "", "res:imageres.dll,-114", SystemProvider._PageOpener(pageKey), false, "Sys.Subtitle"   ; the title is longer than the main entry, so it comes after it in the same tier
              , I18n.T("Sys.PreferencesPage", I18n.T(pageKey)), Format(I18n.Strings["Sys.PreferencesPage"], I18n.Strings[pageKey]))
        add("Reload"      , "Sys.Reload"      , "res:imageres.dll,-5311", () => App.Reload())
        add("RebuildIndex", "Sys.RebuildIndex", "res:imageres.dll,-8"   , () => App.RebuildIndex())
        appIcon := FileExist(App.IconFile) ? App.IconFile : "res:imageres.dll,-81"      ; ALTRun's own commands use the program icon
        add("CheckUpdate" , "Sys.CheckUpdate" , appIcon                 , () => UpdateChecker.Check())
        add("UpdateTest"  , "Sys.UpdateTest"  , appIcon                 , () => UpdateChecker.Check(false, true), false, "Sys.UpdateTestHint")
        add("About"       , "Sys.About"       , appIcon                 , () => App.About())
        add("Log"         , "Sys.Log"         , "res:imageres.dll,-102" , () => App.OpenLog())
        list[list.Length]["Reveal"] := (*) => App.RevealLog()              ; Ctrl+Enter: the folder of the log, with it selected
        add("ReportProblem", "Sys.ReportProblem", appIcon               , () => ProblemReport.Show())
        add("Quit"        , "Sys.Quit"        , "res:imageres.dll,-98"  , () => App.Quit())

        ; --- Screenshots (ScreenshotProvider) ---
        shot(id, titleKey) {
            add(id, titleKey, ScreenshotProvider.Icon(id), () => ScreenshotProvider.Start(id))
            list[list.Length]["IsShot"] := true
        }
        shot("Screenshot"       , "Sys.Shot")
        shot("ScreenshotMonitor", "Sys.ShotMonitor")
        shot("ScreenshotLast"   , "Sys.ShotLast")
        shot("ScreenshotFree"   , "Sys.ShotFree")
        shot("ScreenshotDelay"  , "Sys.ShotDelay")
        shot("ScreenshotLong"   , "Sys.ShotLong")
        shot("ScreenshotRecord" , "Sys.ShotRecord")
        shot("ScreenshotText"   , "Sys.ShotText")
        shot("ScreenshotPin"    , "Sys.ShotPin")
        shot("PinClipboard"     , "Sys.PinClipboard")
        shot("UnlockPins"       , "Sys.UnlockPins")
        shot("ClosePins"        , "Sys.ClosePins")
        shot("ScreenshotFolder" , "Sys.ShotFolder")

        ; --- Window switching (WindowProvider) and hiding windows (HiddenWindows): not listed while window switching is off ---
        window(id, titleKey, icon, fn, subtitleKey) {
            add(id, titleKey, icon, fn, false, subtitleKey)
            list[list.Length]["IsWindow"] := true
        }
        window("SwitchWindow"     , "Sys.SwitchWindow"     , WindowProvider.Icon   , () => WindowProvider.OpenList()     , "Sys.SwitchWindowHint")
        window("HideWindow"       , "Sys.HideWindow"       , HiddenWindows.Icon    , () => HiddenWindows.HideCommand()   , "Sys.HideWindowHint")
        window("HiddenWindows"    , "Sys.HiddenWindows"    , HiddenWindows.ShowIcon, () => HiddenWindows.OpenList()      , "Sys.HiddenWindowsHint")
        window("ShowHiddenWindows", "Sys.ShowHiddenWindows", HiddenWindows.ShowIcon, () => HiddenWindows.ShowAllCommand(), "Sys.ShowHiddenWindowsHint")

        ; --- System ---
        add("Lock"        , "Sys.Lock"        , "res:imageres.dll,-59"  , () => DllCall("LockWorkStation"))
        add("Sleep"       , "Sys.Sleep"       , "res:shell32.dll,-28"   , () => DllCall("PowrProf\SetSuspendState", "Int", 0, "Int", 0, "Int", 0))
        add("Hibernate"   , "Sys.Hibernate"   , "res:shell32.dll,-28"   , () => DllCall("PowrProf\SetSuspendState", "Int", 1, "Int", 0, "Int", 0), true)
        add("Shutdown"    , "Sys.Shutdown"    , "res:shell32.dll,-28"   , () => Shutdown(1 | 8), true)
        add("Restart"     , "Sys.Restart"     , "res:shell32.dll,-28"   , () => Shutdown(2), true)
        add("Logoff"      , "Sys.Logoff"      , "res:shell32.dll,-45"   , () => Shutdown(0), true)
        add("EmptyRecycle", "Sys.EmptyRecycle", "res:shell32.dll,-32"   , () => FileRecycleEmpty(), true)
        add("MonitorOff"  , "Sys.MonitorOff"  , system32 "DisplaySwitch.exe", () => SendMessage(0x112, 0xF170, 2, , "Program Manager"))
        add("ShowIP"      , "Sys.ShowIP"      , "res:imageres.dll,-25"  , () => SystemProvider.ShowIP())
        add("WindowInfo"  , "Sys.WindowInfo"  , WindowInfo.Icon         , () => WindowInfo.Show(App.PreviousWindow))   ; the window ALTRun was called over
        add("PastePlain"  , "Sys.PastePlain"  , ClipboardProvider.Icon, () => SystemProvider.PastePlainText())
        add("ScriptsFolder", "Sys.ScriptsFolder", "res:imageres.dll,-5323", () => ScriptProvider.OpenFolder())
        add("TerminalHere", "Sys.TerminalHere", "res:imageres.dll,-5323", () => TerminalProvider.OpenAtCurrentFolder())
        add("SearchHere"  , "Sys.SearchHere"  , "res:imageres.dll,-8"   , () => SearchWindow.SearchFolderOf(App.PreviousWindow))

        ; --- Clipboard text tools ---
        text("TextUpper"        , "Text.Upper"        , (s) => TextTools.Upper(s))
        text("TextLower"        , "Text.Lower"        , (s) => TextTools.Lower(s))
        text("TextTitle"        , "Text.Title"        , (s) => TextTools.TitleCase(s))
        text("TextSortAsc"      , "Text.SortAsc"      , (s) => TextTools.SortLines(s))
        text("TextSortDesc"     , "Text.SortDesc"     , (s) => TextTools.SortLines(s, true))
        text("TextTrimLines"    , "Text.TrimLines"    , (s) => TextTools.TrimLines(s))
        text("TextRemoveBlank"  , "Text.RemoveBlank"  , (s) => TextTools.RemoveBlankLines(s))
        text("TextDedupe"       , "Text.Dedupe"       , (s) => TextTools.DedupeLines(s))
        text("TextReverse"      , "Text.Reverse"      , (s) => TextTools.Reverse(s))
        text("TextToTraditional", "Text.ToTraditional", (s) => Kanji.ToTraditional(s))
        text("TextToSimplified" , "Text.ToSimplified" , (s) => Kanji.ToSimplified(s))
        text("TextUrlEncode"    , "Text.UrlEncode"    , (s) => Url.Encode(s))

        ; --- Windows tools ---
        tool("TaskManager"       , "Tool.TaskManager"       , system32 "taskmgr.exe")
        tool("ControlPanel"      , "Tool.ControlPanel"      , system32 "control.exe")
        tool("Settings"          , "Tool.Settings"          , "ms-settings:", , "shell:AppsFolder\windows.immersivecontrolpanel_cw5n1h2txyewy!microsoft.windows.immersivecontrolpanel")
        tool("DeviceManager"     , "Tool.DeviceManager"     , system32 "devmgmt.msc")
        tool("Services"          , "Tool.Services"          , system32 "services.msc")
        tool("Registry"          , "Tool.Registry"          , A_WinDir "\regedit.exe")
        tool("EventViewer"       , "Tool.EventViewer"       , system32 "eventvwr.msc")
        tool("DiskManagement"    , "Tool.DiskManagement"    , system32 "diskmgmt.msc")
        tool("ComputerManagement", "Tool.ComputerManagement", system32 "compmgmt.msc")
        tool("TaskScheduler"     , "Tool.TaskScheduler"     , system32 "taskschd.msc")
        ; .cpl files: the Control Panel item's icon (the .cpl file itself has only the generic file-type icon; firewall.cpl has no icons, the others old ones)
        tool("Programs"          , "Tool.Programs"          , system32 "control.exe", "appwiz.cpl", "::{21EC2020-3AEA-1069-A2DD-08002B30309D}\::{7B81BE6A-CE2B-4676-A29E-EB907A5126C5}")
        tool("SystemProperties"  , "Tool.SystemProperties"  , system32 "control.exe", "sysdm.cpl", "::{21EC2020-3AEA-1069-A2DD-08002B30309D}\::{BB06C0E4-D293-4F75-8A90-CB05B6477EEE}")
        tool("Network"           , "Tool.Network"           , system32 "control.exe", "ncpa.cpl", "::{21EC2020-3AEA-1069-A2DD-08002B30309D}\::{7007ACC7-3202-11D1-AAD2-00805FC1270E}")
        tool("Firewall"          , "Tool.Firewall"          , system32 "control.exe", "firewall.cpl", "::{21EC2020-3AEA-1069-A2DD-08002B30309D}\::{4026492F-2F69-46B8-B9BF-5654FC07E423}")
        tool("ResourceMonitor"   , "Tool.ResourceMonitor"   , system32 "perfmon.exe", "/res")
        tool("DiskCleanup"       , "Tool.DiskCleanup"       , system32 "cleanmgr.exe")
        tool("SystemConfig"      , "Tool.SystemConfig"      , system32 "msconfig.exe")
        tool("GroupPolicy"       , "Tool.GroupPolicy"       , system32 "gpedit.msc")
        tool("CommandPrompt"     , "Tool.CommandPrompt"     , system32 "cmd.exe")
        tool("PowerShell"        , "Tool.PowerShell"        , system32 "WindowsPowerShell\v1.0\powershell.exe")
        tool("Explorer"          , "Tool.Explorer"          , A_WinDir "\explorer.exe")
        tool("RecycleBin"        , "Tool.RecycleBin"        , "::{645FF040-5081-101B-9F08-00AA002F954E}")
        tool("ThisPC"            , "Tool.ThisPC"            , "::{20D04FE0-3AEA-1069-A2D8-08002B30309D}")
        tool("Printers"          , "Tool.Printers"          , system32 "control.exe", "printers", "::{21EC2020-3AEA-1069-A2DD-08002B30309D}\::{A8A91A66-3A7D-4424-8D24-04E180695C7A}")
        tool("Notepad"           , "Tool.Notepad"           , system32 "notepad.exe")
        tool("Calculator"        , "Tool.Calculator"        , system32 "calc.exe")
        tool("Paint"             , "Tool.Paint"             , system32 "mspaint.exe")
        tool("WinVer"            , "Tool.WinVer"            , system32 "winver.exe")

        ; --- Windows Settings pages (ms-settings:, on both Windows 10 and 11); can be turned off in Preferences (Features.System.SettingsPages) ---
        setting(id, page) {
            add("Set" id, "Setting." id, "shell:AppsFolder\windows.immersivecontrolpanel_cw5n1h2txyewy!microsoft.windows.immersivecontrolpanel"
                , () => Run("ms-settings:" page), false, "Setting.Subtitle")
            list[list.Length]["IsSetting"] := true
        }
        setting("Display"          , "display")
        setting("NightLight"       , "nightlight")
        setting("Sound"            , "sound")
        setting("Notifications"    , "notifications")
        setting("Focus"            , "quiethours")
        setting("Power"            , "powersleep")
        setting("Battery"          , "batterysaver")
        setting("Storage"          , "storagesense")
        setting("Multitasking"     , "multitasking")
        setting("Clipboard"        , "clipboard")
        setting("About"            , "about")
        setting("Bluetooth"        , "bluetooth")
        setting("Mouse"            , "mousetouchpad")
        setting("Touchpad"         , "devices-touchpad")
        setting("Typing"           , "typing")
        setting("Network"          , "network-status")
        setting("Wifi"             , "network-wifi")
        setting("Vpn"              , "network-vpn")
        setting("Proxy"            , "network-proxy")
        setting("Airplane"         , "network-airplanemode")
        setting("Background"       , "personalization-background")
        setting("Colors"           , "colors")
        setting("LockScreen"       , "lockscreen")
        setting("Themes"           , "themes")
        setting("Taskbar"          , "taskbar")
        setting("Start"            , "personalization-start")
        setting("Fonts"            , "fonts")
        setting("Apps"             , "appsfeatures")
        setting("DefaultApps"      , "defaultapps")
        setting("StartupApps"      , "startupapps")
        setting("OptionalFeatures" , "optionalfeatures")
        setting("Account"          , "yourinfo")
        setting("SignIn"           , "signinoptions")
        setting("DateTime"         , "dateandtime")
        setting("Region"           , "regionformatting")
        setting("Language"         , "regionlanguage")
        setting("Update"           , "windowsupdate")
        setting("Security"         , "windowsdefender")
        setting("Privacy"          , "privacy")
        setting("Recovery"         , "recovery")
        setting("Activation"       , "activation")
        setting("Developers"       , "developers")
        setting("Backup"           , "backup")

        SystemProvider._commands := list
        return list
    }

    ;---------------------------------------------------------------------------
    ; Command implementations
    ;---------------------------------------------------------------------------
    static TransformClipboard(fn) {
        text := ClipboardData.ReadText(&ok)
        if !ok
            return App.Notify(I18n.T("Clipboard.Busy"), 3000)
        if (text = "")
            return App.Notify(I18n.T("Text.Empty"))
        if ActionCatalog.SetClipboard(fn(text))
            App.Notify(I18n.T("Text.Done"))
    }

    static ShowIP() {
        addresses := TextTools.JoinList(SysGetIPAddresses(), "`n")
        if (addresses = "")
            return MsgBox(I18n.T("Sys.NoIP"), App.Name, 48)
        copied := ClipboardData.Write(StrSplit(addresses, "`n")[1])
        MsgBox(addresses, copied ? I18n.T("Sys.IPCopied") : App.Name, 64)   ; the addresses are shown either way
    }
}
