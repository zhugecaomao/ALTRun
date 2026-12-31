;===============================================================================
; ExtensionTests.ahk - Extensions: CapsLock switch, date stamp, snippet expansion, quick switch
;   folders, self-update and selection actions
;-------------------------------------------------------------------------------
; Included by Tests\RunTests.ahk. Every static method whose name doesn't start with "_" is a test;
; TestRunner runs them in name order, and each one must put back the shared state it changes.
;===============================================================================
class ExtensionTests {
    ; CapsLock switches the input language: setting values, choosing the next input language
    static CapsLockSwitch() {
        eq := (n, a, e) => TestRunner.Equal("CapsLockSwitch." n, a, e)
        eq("off by default", AppSettings.Defaults()["Keyboard"]["CapsLock"], "")
        eq("modes", (CapsLockSwitch.IsMode("Layout") ? 1 : 0) (CapsLockSwitch.IsMode("Mode") ? 1 : 0) (CapsLockSwitch.IsMode("") ? 1 : 0) (CapsLockSwitch.IsMode("x") ? 1 : 0), "1100")
        eq("hold time", CapsLockSwitch.HoldMs, 300)
        eq("notification text", CapsLockSwitch.StateText(true) "|" CapsLockSwitch.StateText(false), "Caps Lock On|Caps Lock Off")
        eq("uses the keyboard hook", InStr(CapsLockSwitch.Key, "$") ? 1 : 0, 1)    ; without the hook the Caps Lock toggle can't be stopped, and holding would keep switching
        eq("with any modifier", InStr(CapsLockSwitch.Key, "*") ? 1 : 0, 1)        ; Alt+CapsLock etc. sent extra by remote desktops must be caught too
        registered := [], savedInterval := A_HotkeyInterval
        CapsLockSwitch.Register((key, fn) => registered.Push(key))
        eq("down and up hotkeys", registered.Length = 2 ? registered[1] "|" registered[2] : "", "*$CapsLock|*$CapsLock up")
        eq("no too-many-hotkeys warning", A_HotkeyInterval, 0)
        A_HotkeyInterval := savedInterval

        ; the Caps Lock notice can be turned off (Keyboard.CapsLockNotify)
        eq("notice on by default", AppSettings.Defaults()["Keyboard"]["CapsLockNotify"], 1)
        notices := [], savedNotify := App.GetOwnPropDesc("Notify")
        App.DefineProp("Notify", {Call: (this, text, *) => notices.Push(text)})
        savedNotice := AppSettings.Keyboard.Has("CapsLockNotify") ? AppSettings.Keyboard["CapsLockNotify"] : 1
        AppSettings.Keyboard["CapsLockNotify"] := 1, App.CapsLockNotice(true)
        AppSettings.Keyboard["CapsLockNotify"] := 0, App.CapsLockNotice(false)
        AppSettings.Keyboard["CapsLockNotify"] := savedNotice
        App.DefineProp("Notify", savedNotify)
        eq("notice shown only when on", notices.Length = 1 ? notices[1] : notices.Length, "Caps Lock On")

        ; the helper for administrator windows (AdminHelper, #158)
        eq("helper off by default", AppSettings.Defaults()["Keyboard"]["CapsLockElevated"], 0)
        eq("helper wanted", (AdminHelper.Wanted(Map("CapsLock", "Mode", "CapsLockElevated", 1)) ? 1 : 0)
            . (AdminHelper.Wanted(Map("CapsLock", "", "CapsLockElevated", 1)) ? 1 : 0)
            . (AdminHelper.Wanted(Map("CapsLock", "Layout", "CapsLockElevated", 0)) ? 1 : 0)
            . (AdminHelper.Wanted(Map("CapsLock", "Layout")) ? 1 : 0), "1000")
        settingsFile := A_Temp "\ALTRunHelperTest.json"
        try FileDelete(settingsFile)
        FileAppend('{"Keyboard": {"CapsLock": "Layout", "CapsLockElevated": 1}}', settingsFile, "UTF-8")
        eq("helper reads the mode", AdminHelper.ModeFromSettings(settingsFile), "Layout")
        FileDelete(settingsFile)
        FileAppend('{"General": {"CapsLock": "Mode", "CapsLockElevated": 1}}', settingsFile, "UTF-8")   ; settings version 6, not upgraded yet
        eq("helper reads a version 6 file", AdminHelper.ModeFromSettings(settingsFile), "Mode")
        FileDelete(settingsFile)
        FileAppend('{"General": {"CapsLock": "Mode", "CapsLockElevated": 1}, "Keyboard": {"CapsLock": "Layout", "CapsLockElevated": 0}}', settingsFile, "UTF-8")
        eq("helper: Keyboard wins over left-over General", AdminHelper.ModeFromSettings(settingsFile), "")
        FileDelete(settingsFile)
        FileAppend('{"General": {"CapsLock": "Layout", "CapsLockElevated": 0}}', settingsFile, "UTF-8")
        eq("helper: option off", AdminHelper.ModeFromSettings(settingsFile), "")
        FileDelete(settingsFile)
        eq("helper: no settings file", AdminHelper.ModeFromSettings(settingsFile), "")
        xml := AdminHelper.TaskXml("C:\A & B\ALTRun.exe", "-AdminHelper", "C:\A & B", "PC\me")
        eq("task: highest privileges", InStr(xml, "<RunLevel>HighestAvailable</RunLevel>") ? 1 : 0, 1)
        eq("task: interactive user", InStr(xml, "<UserId>PC\me</UserId><LogonType>InteractiveToken</LogonType>") ? 1 : 0, 1)
        sid := Win.UserSid()
        eq("task: this user by SID, not by name (#1121)", (TextTools.Match(sid, "^S-1-5-21-[\d-]+$") ? 1 : 0) (InStr(AdminHelper.OwnTaskXml(), "<UserId>" sid "</UserId>") ? 1 : 0), "11")
        eq("task: cancelled and failed are told apart", AdminHelper.FailedText(AdminHelper.Cancelled) == I18n.T("Prefs.AdminHelperCancelled")
            && InStr(AdminHelper.FailedText(1), "1)") > 0 ? 1 : 0, 1)
        eq("task: no time limit, runs on battery", (InStr(xml, "<ExecutionTimeLimit>PT0S</ExecutionTimeLimit>") && InStr(xml, "<DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>")) ? 1 : 0, 1)
        eq("task: escaped path", InStr(xml, "<Command>C:\A &amp; B\ALTRun.exe</Command><Arguments>-AdminHelper</Arguments>") ? 1 : 0, 1)
        eq("task: no trigger (started by ALTRun)", InStr(xml, "<Triggers>") ? 1 : 0, 0)
        ; versions up to 2026.11.13 named the task and the argument after Caps Lock: a helper started by the old task still runs (and moves the task)
        eq("helper arguments: new and old", (AdminHelper.IsHelperArg("-AdminHelper") ? 1 : 0) . (AdminHelper.IsHelperArg("-capslockhelper") ? 1 : 0)
            . (AdminHelper.IsHelperArg("-Exit") ? 1 : 0), "110")
        eq("task names: new and old differ", AdminHelper.TaskName != AdminHelper.OldTaskName && AdminHelper.OldTaskName = "ALTRun CapsLock Helper" ? 1 : 0, 1)
        eq("turning off deletes both names", (InStr(AdminHelper.DeleteCommand(), '/tn "ALTRun Admin Helper" /f &') > 0 ? 1 : 0)
            . (InStr(AdminHelper.DeleteCommand(), '/tn "ALTRun CapsLock Helper" /f') > 0 ? 1 : 0), "11")
        full := A_WinDir "\System32\schtasks.exe /delete ", StrReplace(AdminHelper.DeleteCommand(), full, "", true, &fullPaths)
        eq("schtasks by its full path", fullPaths "|" (FileExist(AdminHelper.Schtasks) ? 1 : 0), "2|1")
        eq("task: own command is the helper", InStr(AdminHelper.OwnTaskXml(), "<Arguments>" (A_IsCompiled ? "" : "&quot;")) > 0
            && InStr(AdminHelper.OwnTaskXml(), "-AdminHelper</Arguments>") > 0 ? 1 : 0, 1)
        ; jumps in dialogs of administrator programs (Extensions.QuickSwitch.AdminDialogs) use the same helper and task
        eq("dialogs option off by default", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["AdminDialogs"], 0)
        caps := Map("CapsLock", "Layout", "CapsLockElevated", 1), noCaps := Map("CapsLock", "", "CapsLockElevated", 0)
        dialogsOn := Map("Enabled", 1, "AdminDialogs", 1), quickSwitchOff := Map("Enabled", 0, "AdminDialogs", 1), dialogsOff := Map("Enabled", 1, "AdminDialogs", 0)
        eq("helper wanted: Caps Lock or dialogs", (AdminHelper.Wanted(noCaps, dialogsOn) ? 1 : 0) . (AdminHelper.Wanted(noCaps, quickSwitchOff) ? 1 : 0)
            . (AdminHelper.Wanted(noCaps, dialogsOff) ? 1 : 0) . (AdminHelper.Wanted(caps, dialogsOff) ? 1 : 0), "1001")
        eq("task kept while an option is on", (AdminHelper.TaskWanted(noCaps, quickSwitchOff) ? 1 : 0) . (AdminHelper.TaskWanted(noCaps, dialogsOff) ? 1 : 0)
            . (AdminHelper.TaskWanted(caps, dialogsOff) ? 1 : 0), "101")
        FileAppend('{"Extensions": {"QuickSwitch": {"Enabled": 1, "AdminDialogs": 1}}}', settingsFile, "UTF-8")
        eq("helper reads the dialogs option", AdminHelper.DialogsFromSettings(settingsFile) ? 1 : 0, 1)
        FileDelete(settingsFile)
        FileAppend('{"Extensions": {"QuickSwitch": {"Enabled": 0, "AdminDialogs": 1}}}', settingsFile, "UTF-8")
        eq("helper: dialogs with Quick Switch off", AdminHelper.DialogsFromSettings(settingsFile) ? 1 : 0, 0)
        FileDelete(settingsFile)
        eq("helper: dialogs without a settings file", AdminHelper.DialogsFromSettings(settingsFile) ? 1 : 0, 0)
        eq("helper: no settings file, no Quick Switch options", AdminHelper.QuickSwitchFromSettings(settingsFile).Count, 0)
        ; the helper's hotkeys (Quick Switch's, from the settings file): missing keys from the defaults, as ALTRun loads them
        FileAppend('{"Extensions": {"QuickSwitch": {"Enabled": 1, "AdminDialogs": 1, "Hotkey": "^!g", "ExcludeWindows": "x"}}}', settingsFile, "UTF-8")
        options := AdminHelper.QuickSwitchFromSettings(settingsFile)
        FileDelete(settingsFile)
        eq("helper hotkeys: from the file, the rest from the defaults", options["Hotkey"] "|" options["MenuHotkey"] "|" options["StandardDialogs"] "|" options["BrowseDialogs"], "^!g|^+g|1|1")
        eq("helper hotkeys: a wrong type gets the default", options["ExcludeWindows"] is Array && options["ExcludeWindows"].Length > 0 ? 1 : 0, 1)
        eq("helper hotkeys: the two of Quick Switch", AdminHelper.HotkeyNames.Length = 2 ? AdminHelper.HotkeyNames[1] "|" AdminHelper.HotkeyNames[2] : "", "Hotkey|MenuHotkey")
        ; ALTRun's side: only "this hotkey was pressed", handled as its own hotkey, only with an administrator dialog in front
        calls := []
        savedSync := QuickSwitch.GetOwnPropDesc("SyncFileManagerPath"), savedFocus := QuickSwitch.GetOwnPropDesc("FocusPanel"), savedOptions := QuickSwitch.Options
        QuickSwitch.DefineProp("SyncFileManagerPath", {Call: (*) => calls.Push("jump")})
        QuickSwitch.DefineProp("FocusPanel", {Call: (*) => calls.Push("panel")})
        try {
            QuickSwitch.Options := Map("Enabled", 1, "AdminDialogs", 1)
            yes := () => true, no := () => false
            handled := (AdminHelper.HotkeyPressed("Hotkey", yes, false) ? 1 : 0) . (AdminHelper.HotkeyPressed("MenuHotkey", yes, false) ? 1 : 0)
                . (AdminHelper.HotkeyPressed("Hotkey", no, false) ? 1 : 0) . (AdminHelper.HotkeyPressed("C:\Windows", yes, false) ? 1 : 0)
                . (AdminHelper.HotkeyPressed("Hotkey", yes, true) ? 1 : 0)
            eq("hotkey from the helper: handled", handled, "11000")
            eq("hotkey from the helper: as ALTRun's own", calls.Length = 2 ? calls[1] "|" calls[2] : calls.Length, "jump|panel")
            calls := [], QuickSwitch.Options := Map("Enabled", 1, "AdminDialogs", 0)
            eq("hotkey from the helper: option off", (AdminHelper.HotkeyPressed("Hotkey", yes, false) ? 1 : 0) . calls.Length, "00")
            QuickSwitch.Options := Map("Enabled", 0, "AdminDialogs", 1)
            eq("hotkey from the helper: Quick Switch off", (AdminHelper.HotkeyPressed("Hotkey", yes, false) ? 1 : 0) . calls.Length, "00")
        } finally {
            QuickSwitch.DefineProp("SyncFileManagerPath", savedSync), QuickSwitch.DefineProp("FocusPanel", savedFocus), QuickSwitch.Options := savedOptions
        }
        eq("hotkey from the helper: the message ALTRun takes", AdminHelper.HotkeyArg, "-AdminHelperHotkey")
        ; what the helper accepts: any program with normal rights can send it a jump
        paths := ""
        for folder in ["C:\", "E:\game", "E:\game\", "\\server\share\Docs", "game", "\\server", "C:\a*.txt", 'C:\a"b', "C:\a|b", "C:\a`nb", "C:\a:stream", "::{20D04FE0-3AEA-1069-A2D8-08002B30309D}", "C:\" StrReplace(Format("{:1100}", ""), " ", "a")]
            paths .= AdminHelper.IsFolderPath(folder) ? 1 : 0
        eq("folder paths the helper takes", paths, "1111000000000")
        good := {Front: true, Class: "#32770", Kind: "file", Elevated: true, Exists: true}
        with(change) {
            facts := {Front: good.Front, Class: good.Class, Kind: good.Kind, Elevated: good.Elevated, Exists: good.Exists}
            for name, value in change.OwnProps()
                facts.%name% := value
            return AdminHelper.ReplyText(AdminHelper.CheckJump("E:\game\", facts))
        }
        eq("jump: all checks pass", with({}), "jumping")
        eq("jump: Browse for Folder too", with({Kind: "browse"}), "jumping")
        eq("jump: not the window in front", with({Front: false}), "refused: not in front")
        eq("jump: another window class", with({Class: "Notepad"}), "refused: not a dialog")
        eq("jump: a #32770 that isn't a file dialog", with({Kind: ""}), "refused: not a dialog")
        eq("jump: program not elevated", with({Elevated: false}), "refused: not elevated")
        eq("jump: folder missing", with({Exists: false}), "refused: folder not found")
        eq("jump: not a folder path", AdminHelper.ReplyText(AdminHelper.CheckJump("C:\a*.txt", good)), "refused: not a folder path")
        eq("jump: no answer", AdminHelper.ReplyText(0), "no answer")
        ; -Front (MenuHotkey's panel over an administrator dialog): only a shown window of ALTRun's own process, only over such a dialog
        front := (change) => AdminHelper.ReplyText(AdminHelper.CheckFront({Dialog: change.HasOwnProp("Dialog") ? change.Dialog : true
            , Own: change.HasOwnProp("Own") ? change.Own : true, Visible: change.HasOwnProp("Visible") ? change.Visible : true}), "activating")
        eq("front: all checks pass", front({}), "activating")
        eq("front: no administrator dialog in front", front({Dialog: false}), "refused: not in front")
        eq("front: another program's window", front({Own: false}), "refused: not ALTRun's window")
        eq("front: a hidden window", front({Visible: false}), "refused: hidden")
        codes := Map()
        for name, code in AdminHelper.Refused
            codes[code] := true
        eq("reply codes: each its own, none is 1", codes.Count = AdminHelper.Refused.Count && !codes.Has(1) ? 1 : 0, 1)
        ; with the option off, the hint says where to turn it on, once per dialog
        notes := []
        savedNotify := App.GetOwnPropDesc("Notify"), savedOptions := QuickSwitch.Options
        App.DefineProp("Notify", {Call: (this, text, *) => notes.Push(text)})
        try {
            QuickSwitch.Options := Map("Enabled", 1, "AdminDialogs", 0)
            FileDialogs._hinted := Map()
            first := AdminHelper.Jump("C:\", 0x123456), second := AdminHelper.Jump("C:\", 0x123456)
            eq("option off: hint once, no jump", (first ? 1 : 0) . (second ? 1 : 0) . notes.Length, "001")
            eq("option off: the hint names the option", InStr(notes.Length ? notes[1] : "", I18n.T("Prefs.QSAdmin")) > 0 ? 1 : 0, 1)
        } finally {
            App.DefineProp("Notify", savedNotify), QuickSwitch.Options := savedOptions, FileDialogs._hinted := Map()
        }
        ; the task runs ALTRun with administrator rights: a folder of it that normal programs can change is pointed out before turning it on
        eq("writable folder: found", AdminHelper.WritableFolder((dir) => true, false), A_ScriptDir)
        checked := []
        eq("writable folder: none", AdminHelper.WritableFolder((dir) => (checked.Push(dir), false), false), "")
        eq("writable folder: what is checked", checked.Length, A_IsCompiled ? 1 : 2)          ; the script's folder and AutoHotkey's, or the exe's
        eq("writable folder: not checked as administrator", AdminHelper.WritableFolder((dir) => true, true), "")
        shown := []                                                         ; the Caps Lock notice goes to Notify (in the helper, ALTRun is told instead)
        savedNotify := CapsLockSwitch.Notify, CapsLockSwitch.Notify := (on) => shown.Push(on)
        before := GetKeyState("CapsLock", "T")
        CapsLockSwitch.ToggleCapsLock()
        eq("notify on toggle", shown.Length = 1 && shown[1] = !before ? 1 : 0, 1)
        SetCapsLockState(before ? "On" : "Off"), CapsLockSwitch.Notify := savedNotify

        ; order of presses / releases (a fake clock, timers fired by hand)
        saved := Map()
        for name in ["Clock", "ToggleCapsLock", "Switch", "ShiftDown"]
            saved[name] := CapsLockSwitch.GetOwnPropDesc(name)
        clock := {Now: 0}, calls := {Text: ""}
        CapsLockSwitch.Clock := () => clock.Now
        CapsLockSwitch.DefineProp("ToggleCapsLock", {Call: (*) => calls.Text .= "caps;"})
        CapsLockSwitch.DefineProp("Switch", {Call: (*) => calls.Text .= "switch;"})
        shift := {Down: false}
        CapsLockSwitch.DefineProp("ShiftDown", {Call: (*) => shift.Down})
        at := (ms) => clock.Now := ms
        try {
            CapsLockSwitch._down := false
            at(1000), CapsLockSwitch.Down(), at(1100), CapsLockSwitch.Up()
            eq("tap: switch once", calls.Text, "switch;")
            calls.Text := ""
            at(2000), CapsLockSwitch.Down()
            Loop 20                                                         ; auto-repeat while held, every 30 ms
                at(2000 + A_Index * 30), CapsLockSwitch.Down()
            CapsLockSwitch.Hold()                                           ; timer: held for 0.3 s
            Loop 10
                at(2600 + A_Index * 30), CapsLockSwitch.Down()
            at(3000), CapsLockSwitch.Up()
            eq("hold: caps lock once, never switches", calls.Text, "caps;")
            calls.Text := ""
            at(4000), CapsLockSwitch.Down(), at(4400), CapsLockSwitch.Up()  ; the timer didn't get to run
            eq("late timer: still a hold", calls.Text, "caps;")
            calls.Text := ""
            at(5000), CapsLockSwitch.Down(), at(7000), CapsLockSwitch.Down(), at(7050), CapsLockSwitch.Up()   ; the last release was lost
            eq("lost key-up: new press", calls.Text, "switch;")
            calls.Text := ""
            CapsLockSwitch.Up()
            eq("extra key-up ignored", calls.Text, "")
            at(8000), CapsLockSwitch.Down(), at(8000.4), CapsLockSwitch.Up()  ; sent by Chrome Remote Desktop to align Caps Lock
            eq("remote sync tap ignored", calls.Text, "")
            at(9000), CapsLockSwitch.Down(), at(9040), CapsLockSwitch.Up()
            eq("quick real tap still switches", calls.Text, "switch;")
            calls.Text := ""
            shift.Down := true
            at(10000), CapsLockSwitch.Down(), at(10080), CapsLockSwitch.Up()
            eq("shift+caps lock: caps lock as usual", calls.Text, "caps;")
            calls.Text := ""
            at(11000), CapsLockSwitch.Down(), at(11000.3), CapsLockSwitch.Up()   ; sent by a remote desktop while typing Shift+letter
            eq("remote sync tap with shift ignored", calls.Text, "")
            shift.Down := false
            CapsLockSwitch.Clock := saved["Clock"].Value
            ; Sleep goes by A_TickCount in 15.6 ms steps and may sleep almost a step short: sleeps 100 ms, only requires over 50 ms measured
            first := CapsLockSwitch.Clock.Call(), Sleep(100), second := CapsLockSwitch.Clock.Call()
            TestRunner.True("CapsLockSwitch.precise clock", second - first >= 50 && second - first < 5000)
        } finally {
            SetTimer(CapsLockSwitch._holdTimer, 0)
            CapsLockSwitch._down := false
            for name, desc in saved
                CapsLockSwitch.DefineProp(name, desc)
        }
        eq("next layout", Win.NextLayout([0x4090409, 0x8040804], 0x4090409), 0x8040804)
        eq("wraps around", Win.NextLayout([0x4090409, 0x8040804], 0x8040804), 0x4090409)
        eq("unknown current: first", Win.NextLayout([0x4090409, 0x8040804], 0x4110411), 0x4090409)
        eq("no layouts", Win.NextLayout([], 0x4090409), 0)
    }

    ; Text in the clipboard history: its actions panel has the commands for its content types after Copy / Paste (#653);
    ; text from other providers doesn't get them
    static ClipboardHistoryCommands() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardHistoryCommands." n, a, e)
        hadTypes := AppSettings.Data.Has("ContentTypes"), savedTypes := hadTypes ? AppSettings.Data["ContentTypes"] : ""
        savedCommands := AppSettings.Data["CustomCommands"], custom := AppSettings.Feature("CustomCommands"), savedEnabled := custom["Enabled"]
        scripts := AppSettings.Feature("Scripts"), savedScripts := scripts["Enabled"]
        try {
            custom["Enabled"] := 1, scripts["Enabled"] := 0                  ; no scripts from the test PC's Scripts folder
            AppSettings.Data["ContentTypes"] := [Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d+$")]
            AppSettings.Data["CustomCommands"] := [Map("Id", "po000001", "Title", "Open PO", "Type", "Url", "Target", "https://erp.example.com/po/{query}"
                , "Arguments", "", "Keyword", "", "ContentTypes", "PO")]
            clip(text) {
                item := ClipboardProvider._ToItem(Map("Text", text, "Time", A_Now, "App", "notepad.exe"), "", 100)
                item.Provider := ClipboardProvider.Id
                return item
            }
            rowsOf(item) {
                text := ""
                for row in ResultActions.ListFor(item)
                    text .= row.Title "|"
                return "|" text
            }
            rows := rowsOf(clip("PO12345"))
            commandAt := InStr(rows, "|Open PO|")
            eq("matching text: its command is offered", commandAt > 0, true)
            eq("after Copy and Paste", commandAt > InStr(rows, "|" I18n.T("Action.Copy") "|") && commandAt > InStr(rows, "|" I18n.T("Action.Paste") "|"), true)
            row := ""
            for each in ResultActions.ListFor(clip("PO12345"))
                if (each.Title = "Open PO")
                    row := each
            eq("the command gets the text", IsObject(row) && InStr(row.Arg, "po/PO12345") > 0, true)
            eq("other text: not offered", InStr(rowsOf(clip("hello")), "|Open PO|"), 0)
            eq("text from another provider: not offered", InStr(rowsOf(ResultItem("PO12345", "", {Kind: "text", Arg: "PO12345"})), "|Open PO|"), 0)
        } finally {
            if hadTypes
                AppSettings.Data["ContentTypes"] := savedTypes
            else
                AppSettings.Data.Delete("ContentTypes")
            AppSettings.Data["CustomCommands"] := savedCommands
            custom["Enabled"] := savedEnabled, scripts["Enabled"] := savedScripts
        }
    }

    ; Type to Search: off by default, nothing registered; only Explorer's file list (DirectUIHWND in SHELLDLL_DefView) counts
    static TypeToSearch() {
        eq := (n, a, e) => TestRunner.Equal("TypeToSearch." n, a, e)
        eq("off by default", AppSettings.Defaults()["Extensions"]["TypeToSearch"]["Enabled"], 0)
        TypeToSearch.Init(false)
        eq("off: no keys", TypeToSearch._on, false)
        eq("not a file list: no window", TypeToSearch.IsFileList(0), false)
        eq("not a file list: another window", TypeToSearch.IsFileList(A_ScriptHwnd), false)
        eq("no focus: no window", TypeToSearch.FocusOf(0), 0)
        ; Win.GuiThreadInfo, which FocusOf reads (QuickSwitch, FileDialogs, App's game check and the IME too): this thread's own state
        ; as GetFocus / GetActiveWindow / GetCapture tell it; no window: nothing (thread 0 would be the foreground thread)
        eq("thread info: no window", Win.GuiThreadInfo(0), "")
        g := Gui(, "GuiThreadInfo test"), box := g.AddEdit("w200")
        g.Show("NoActivate")
        try {
            box.Focus()
            info := Win.GuiThreadInfo(g.Hwnd)
            eq("thread info: this thread's", IsObject(info) ? (info.Focus = DllCall("GetFocus", "Ptr")) "|" (info.Active = DllCall("GetActiveWindow", "Ptr"))
                "|" (info.Capture = DllCall("GetCapture", "Ptr")) "|" info.MenuOrMove : "none", "1|1|1|0")
        } finally {
            g.Destroy()
        }
        ; From the classes of the window, the focused control and its parent: only File Explorer's file list (the usual one or a
        ; standard list); other lists keep their own typing
        eq("file list: Explorer's", TypeToSearch.IsFileListOf("CabinetWClass", "DirectUIHWND", "SHELLDLL_DefView"), true)
        eq("file list: Explorer's standard one", TypeToSearch.IsFileListOf("CabinetWClass", "SysListView32", "SHELLDLL_DefView"), true)
        eq("file list: Explorer's address bar", TypeToSearch.IsFileListOf("CabinetWClass", "Edit", "ComboBox"), false)
        eq("file list: a list in a dialog", TypeToSearch.IsFileListOf("#32770", "SysListView32", "#32770"), false)
        eq("file list: a list in a program", TypeToSearch.IsFileListOf("MMCMainFrame", "SysListView32", "AfxFrameOrView140u"), false)
        eq("file list: the desktop", TypeToSearch.IsFileListOf("Progman", "SysListView32", "SHELLDLL_DefView"), false)
        eq("file list: old-style Open dialog", TypeToSearch.IsFileListOf("#32770", "SysListView32", "SHELLDLL_DefView"), false)
        eq("file list: new-style Open dialog", TypeToSearch.IsFileListOf("#32770", "DirectUIHWND", "SHELLDLL_DefView"), false)
        eq("keys: letters and digits", StrLen(TypeToSearch.Keys), 36)
        keys := TypeToSearch.KeyMap()
        eq("key map: letters, Shift+letters, digits, numpad digits", keys.Count, 26 * 2 + 10 * 2)
        eq("key map: a", keys["a"], "a")
        eq("key map: Shift+a", keys["+a"], "A")
        eq("key map: 2", keys["2"], "2")
        eq("key map: numpad 2", keys.Has("Numpad2") ? keys["Numpad2"] : "", "2")
        eq("key map: numpad 0", keys.Has("Numpad0") ? keys["Numpad0"] : "", "0")
        eq("key map: no Shift+digit", keys.Has("+2"), false)
        ; This PC: a drive letter picks that drive, only when the drive is there
        system := SubStr(A_WinDir, 1, 1), missing := ""
        for letter in StrSplit("ZYXWVUTSRQPONMLKJIHGFEDB")
            if (DllCall("GetDriveTypeW", "Str", letter ":\", "UInt") <= 1 && (missing := letter))
                break
        eq("This PC: system drive", TypeToSearch.DriveOf(TypeToSearch.ThisPC, StrLower(system)), StrUpper(system) ":\")
        eq("This PC: Shift+letter", TypeToSearch.DriveOf(TypeToSearch.ThisPC, StrUpper(system)), StrUpper(system) ":\")
        eq("This PC: lower-case CLSID", TypeToSearch.DriveOf(StrLower(TypeToSearch.ThisPC), system), StrUpper(system) ":\")
        if (missing != "")
            eq("This PC: no such drive", TypeToSearch.DriveOf(TypeToSearch.ThisPC, missing), "")
        eq("This PC: digit", TypeToSearch.DriveOf(TypeToSearch.ThisPC, "2"), "")
        eq("library: letter", TypeToSearch.DriveOf("C:\Users\Me\Libraries\Documents.library-ms", system), "")
        eq("Home: letter", TypeToSearch.DriveOf("::{F874310E-B6B7-47DC-BC84-B9E6B38F5903}", system), "")
    }

    ; Type to Search's own panel: one list of rows (the folder's own first, then its subfolders'), where it goes, opening it for real on
    ; a folder
    static TypeToSearchPanel() {
        eq := (n, a, e) => TestRunner.Equal("TypeToSearchPanel." n, a, e)
        P := TypeToSearchPanel
        eq("relative: below", P.RelativeFolder("D:\Projects\2025\Q1", "D:\Projects\"), "2025\Q1")
        eq("relative: the folder itself", P.RelativeFolder("D:\Projects", "D:\Projects\"), "")
        eq("relative: a longer name is not below", P.RelativeFolder("D:\Projects2\a", "D:\Projects\"), "D:\Projects2\a")
        eq("relative: elsewhere", P.RelativeFolder("E:\x", "D:\Projects\"), "E:\x")
        i := {Type: "item"}, rows := [i, i, i]
        eq("next: the first item", P.NextItem(rows, 0, 1), 1)
        eq("next: up from the first stays", P.NextItem(rows, 1, -1), 1)
        eq("next: one down, one up", P.NextItem(rows, 1, 1) "|" P.NextItem(rows, 3, -1), "2|2")
        eq("next: down from the last stays", P.NextItem(rows, 3, 1), 3)
        eq("next: a page down stops at the last", P.NextItem(rows, 1, 7), 3)
        eq("next: a page up stops at the first", P.NextItem(rows, 3, -7), 1)
        eq("next: no items", P.NextItem([{Type: "note"}], 0, 1) "|" P.NextItem([], 0, 1), "0|0")
        eq("next: round from the last to the first", P.NextItem(rows, 3, 1, true), 1)
        eq("next: round from the first to the last", P.NextItem(rows, 1, -1, true), 3)
        eq("next: round, not over a note", P.NextItem([{Type: "note"}, i, i], 3, 1, true), 2)
        eq("next: round only from an item", P.NextItem(rows, 0, -1, true), 1)
        eq("next: inside, as without", P.NextItem(rows, 1, 1, true), 2)
        eq("hint: the keys for the folder's own item", P.HintText({Type: "item", Local: true, Item: {Arg: "C:\a.txt"}}), I18n.T("TypePanel.HintFolder"))
        eq("hint: the path of a subfolder's item", P.HintText({Type: "item", Local: false, Item: {Arg: "C:\Sub\a.txt"}}), "C:\Sub\a.txt")
        eq("hint: nothing chosen", P.HintText(""), I18n.T("TypePanel.HintFolder"))
        eq("width: at least 320", P.PanelWidth(Win.Scale(100)), Win.Scale(320))
        eq("width: at most 420", P.PanelWidth(Win.Scale(1000)), Win.Scale(420))
        area := {Left: 0, Top: 0, Right: 1920, Bottom: 1040}
        place := P.Place({Left: 100, Top: 100, Right: 900, Bottom: 700}, area, 400, 70, 26, 8)
        eq("place: on the list's bottom right, rows above", place.X "," place.Y "|" place.Rows "|" place.Up, "500,422|8|1")
        place := P.Place({Left: 100, Top: 20, Right: 900, Bottom: 200}, area, 400, 70, 26, 8)
        eq("place: no room above: from the list's top, rows below", place.Y "|" place.Rows "|" place.Up, "20|8|0")
        place := P.Place({Left: 100, Top: 20, Right: 900, Bottom: 200}, area, 400, 70, 26, 8, true)
        eq("place: the side kept: fewer rows", place.Y "|" place.Rows, "0|5")
        place := P.Place({Left: 1500, Top: 100, Right: 2000, Bottom: 700}, area, 400, 70, 26, 2)
        eq("place: inside the screen", place.X "|" place.Y, "1520|578")

        dir := A_Temp "\ALTRun-tts-panel-" A_TickCount "\"
        DirCreate(dir "Sub")
        long := Buffer(2048, 0)                                             ; A_Temp may be a short 8.3 path (CI: RUNNER~1), the files listed come with long names, as Explorer's folders
        if DllCall("GetLongPathNameW", "Str", dir, "Ptr", long, "UInt", 1024)
            dir := StrGet(long)
        for name in ["alpha.txt", "beta.txt", "Sub\alpha2.txt"]
            FileAppend("x", dir name)
        try {
            describe := (rows) => ExtensionTests._PanelRows(rows)
            eq("folder: everything for an empty box, folders first", describe(P.FolderRows(dir, "")), "Sub,alpha.txt,beta.txt")
            eq("folder: one letter, this folder only", describe(P.FolderRows(dir, "e")), "beta.txt")
            rows := P.FolderRows(dir, "alpha")
            eq("folder: then the subfolders", describe(rows), "alpha.txt,alpha2.txt")
            eq("folder: a subfolder's item shows its folder, not in view", rows[2].Subtitle "|" rows[2].Local "|" rows[1].Subtitle "|" rows[1].Local, "Sub|0||1")
            eq("folder: the item for Enter", rows[2].Item.Kind "|" rows[2].Item.Arg, "file|" dir "Sub\alpha2.txt")
            eq("folder: no match", describe(P.FolderRows(dir, "zzq")), "note")
            eq("folder: the given items, not read again", describe(P.FolderRows(dir, "", [{Name: "given.txt", Path: dir "given.txt", IsFolder: false}])), "given.txt")
            eq("read: a folder that answers", describe(P.FolderRows(dir, "", P.ReadFolder(dir, (d) => true))), "Sub,alpha.txt,beta.txt")
            eq("read: a network folder that doesn't answer: nothing, not read", P.ReadFolder("\\offline\share\", (d) => false).Length, 0)

            g := Gui("+ToolWindow", "TypeToSearchPanel test")
            lv := g.AddListView("w400 r6", ["Name"])                        ; stands for the file list: its rectangle places the panel
            g.Show("NoActivate")
            try {
                ; the folder is read once when the panel opens, not again on each key (one letter: no subfolder search, which reads it too)
                reads := {N: 0}, listFolder := FileSearchProvider.GetOwnPropDesc("ListFolder"), read := listFolder.Call
                FileSearchProvider.DefineProp("ListFolder", {Call: (this, d) => (reads.N += (d = dir), read(this, d))})
                try {
                    P.OpenFolder(dir, g.Hwnd, lv.Hwnd, "a")
                    for text in ["b", "", "e"]
                        P._box.Value := text, P._Refresh()
                    eq("open: the folder read once, not on each key", reads.N "|" describe(P._rows), "1|beta.txt")
                    P.Close()
                    eq("closed: its items let go", P._entries.Length, 0)
                } finally {
                    FileSearchProvider.DefineProp("ListFolder", listFolder)
                }
                ; opened for real over the list: the box has the key, the first row is chosen; keys typed meanwhile go after it
                P.OpenFolder(dir, g.Hwnd, lv.Hwnd, "al")
                eq("open: shown", P.IsOpen() && DllCall("IsWindowVisible", "Ptr", P._guiHwnd), true)
                eq("open: the key in the box, the first match chosen", P._box.Value "|" P._sel "|" P._rows[P._sel].Title, "al|1|alpha.txt")
                Sleep(100)                                                  ; the panel's activation and focus done
                sel := SendMessage(0xB0, 0, 0, P._box)                      ; EM_GETSEL: start in the low word, end in the high word
                eq("open: the caret after the key, nothing selected (the next key adds to it)", (sel & 0xFFFF) "|" (sel >> 16), "2|2")
                P.Insert("al", "pha")
                eq("open: keys typed while it opened", P._box.Value "|" describe(P._rows), "alpha|alpha.txt,alpha2.txt")
                P._box.Value := "b2"
                P.Insert("b", "eta")
                eq("insert: before what was typed in the box since", P._box.Value, "beta2")
                P._box.Value := "other"
                P.Insert("b", "x")
                eq("insert: at the end when the box changed", P._box.Value, "otherx")
                P._box.Value := "alpha"
                P._Refresh()
                eq("open: the keys in the line above", P._hint.Value, I18n.T("TypePanel.HintFolder"))
                eq("open: & in a path is shown", ControlGetStyle(P._hint.Hwnd) & 0x80, 0x80)   ; SS_NOPREFIX
                P._Move(1)
                eq("open: down", P._rows[P._sel].Title, "alpha2.txt")
                eq("open: a subfolder's item: its path in the line above", P._hint.Value, dir "Sub\alpha2.txt")
                P._Move(1)
                eq("open: down from the last goes round", P._rows[P._sel].Title "|" P._hint.Value, "alpha.txt|" I18n.T("TypePanel.HintFolder"))
                P._Move(-1)
                P._Locate()                                                 ; not an Explorer window: nothing to select, no error
                P.Close()
                eq("closed", P.IsOpen() "|" P._guiHwnd, "0|0")
            } finally {
                P.Close()
                g.Destroy()
            }
        } finally {
            DirDelete(dir, true)
        }
    }

    ; "Sub,alpha.txt": each row of the panel, an item by its name
    static _PanelRows(rows) {
        text := ""
        for row in rows
            text .= (text = "" ? "" : ",") (row.Type = "item" ? row.Title : row.Type)
        return text
    }

    static AutoDate() {
        eq := (n, a, e) => TestRunner.Equal("AutoDate." n, a, e)
        today := "23.09.2026"
        ; Ctrl+D is only taken in a rename box (at other times the key goes to the program unchanged, not sent again)
        eq("edit box", AutoDate.IsEditControl("Edit1"), true)
        eq("TC rename box", AutoDate.IsEditControl("TInEdit1"), true)
        eq("scintilla", AutoDate.IsEditControl("Scintilla1"), true)
        eq("file list", AutoDate.IsEditControl("DirectUIHWND3"), false)
        eq("no focus", AutoDate.IsEditControl(""), false)
        ; Excel: only while a cell is being edited (in the cell, in the formula bar), not in the sheet or with an unknown focus; other programs always
        eq("Excel: only while editing", AutoDate.MayAppend("XLMAIN", "EXCEL61") AutoDate.MayAppend("XLMAIN", "EXCEL<1") AutoDate.MayAppend("XLMAIN", "EXCEL71") AutoDate.MayAppend("XLMAIN", ""), "1100")
        eq("other programs: always", AutoDate.MayAppend("Notepad", "Edit1") AutoDate.MayAppend("TCmtEditForm", ""), "11")
        ; Windows 11's Notepad: the text goes into the box, at the end of the caret's line; selected text stays (an Edit box takes the same messages)
        g := Gui(), box := g.AddEdit("w300 r4", "first`nsecond`n`nlast"), put := (from, to) => (SendMessage(0xB1, from, to, box), PacedBox.AppendToLine(box.Hwnd, " - X"))
        eq("into the box: the caret's line", put(8, 8) "|" StrReplace(box.Value, "`n", "/"), "1|first/second - X//last")
        eq("into the box: a selected line stays", put(0, 5) "|" StrReplace(box.Value, "`n", "/"), "1|first - X/second - X//last")
        eq("into the box: an empty line, the last line", put(23, 23) put(31, 31) "|" StrReplace(box.Value, "`n", "/"), "11|first - X/second - X/ - X/last - X")
        g.Destroy()
        eq("a box that is gone: typed instead", PacedBox.AppendToLine(box, " - X"), false)
        eq("with ext", AutoDate.AddDateToName("Report.docx", today), "Report - 23.09.2026.docx")
        eq("update date", AutoDate.AddDateToName("Report - 01.01.2020.docx", today), "Report - 23.09.2026.docx")
        eq("update dash date", AutoDate.AddDateToName("Report-01.01.2020.docx", today), "Report - 23.09.2026.docx")
        eq("fullwidth first", AutoDate.AddDateToName("（新）報告.docx", today), "（新）報告 - 23.09.2026.docx")   ; RegExMatch alone throws (#653)
        eq("folder", AutoDate.AddDateToName("Project", today), "Project - 23.09.2026")
        eq("folder update", AutoDate.AddDateToName("Project - 01.01.2020", today), "Project - 23.09.2026")
        eq("numeric ext", AutoDate.AddDateToName("Version 1.2", today), "Version 1.2 - 23.09.2026")
        eq("dot space", AutoDate.AddDateToName("1. DWG", today), "1. DWG - 23.09.2026")
        ; the date format changed in the settings: a date in that format at the end is still updated, not added again
        eq("iso update", AutoDate.AddDateToName("Report - 2020-01-01.docx", "2026-09-23", "yyyy-MM-dd"), "Report - 2026-09-23.docx")
        eq("iso folder", AutoDate.AddDateToName("Project - 2020-01-01", "2026-09-23", "yyyy-MM-dd"), "Project - 2026-09-23")
        eq("dotted iso folder", AutoDate.AddDateToName("Project - 2020.01.01", "2026.09.23", "yyyy.MM.dd"), "Project - 2026.09.23")
        eq("compact", AutoDate.AddDateToName("Plan_20200101.pdf", "20260923", "yyyyMMdd"), "Plan_20200101 - 20260923.pdf")
        eq("compact update", AutoDate.AddDateToName("Plan - 20200101.pdf", "20260923", "yyyyMMdd"), "Plan - 20260923.pdf")
        eq("month name", AutoDate.AddDateToName("Memo - 1 Jan 2020", "23 Sep 2026", "d MMM yyyy"), "Memo - 23 Sep 2026")
        eq("other format kept", AutoDate.AddDateToName("Report - 01.01.2020.docx", "2026-09-23", "yyyy-MM-dd"), "Report - 01.01.2020 - 2026-09-23.docx")
        eq("pattern", AutoDate.DatePattern("dd.MM.yyyy"), "\d{2}\.\d{2}\.\d{4}")
        ; Separator (#830): " - " by default; "" puts the date right after the name, and only a real date there is replaced
        eq("default separator", AppSettings.Defaults()["Extensions"]["AutoDate"]["Separator"], " - ")
        eq("none", AutoDate.AddDateToName("snippets.ahk", "20261205", "yyyyMMdd", ""), "snippets20261205.ahk")
        eq("none: update", AutoDate.AddDateToName("snippets20251231.ahk", "20261205", "yyyyMMdd", ""), "snippets20261205.ahk")
        eq("none: update the old style", AutoDate.AddDateToName("snippets - 20251231", "20261205", "yyyyMMdd", ""), "snippets20261205")
        eq("none: not a date (month 00)", AutoDate.AddDateToName("P10010001", "20261205", "yyyyMMdd", ""), "P1001000120261205")
        eq("none: not a date (31 Feb)", AutoDate.AddDateToName("A20260231", "20261205", "yyyyMMdd", ""), "A2026023120261205")
        eq("none: 29 Feb in a leap year", AutoDate.AddDateToName("A20240229", "20261205", "yyyyMMdd", ""), "A20261205")
        eq("none: dotted", AutoDate.AddDateToName("Memo01.09.2026.txt", today, "dd.MM.yyyy", ""), "Memo23.09.2026.txt")
        eq("underscore", AutoDate.AddDateToName("Plan_20200101.pdf", "20260923", "yyyyMMdd", "_"), "Plan_20260923.pdf")
        eq("underscore: old dash style updated", AutoDate.AddDateToName("Plan - 20200101.pdf", "20260923", "yyyyMMdd", "_"), "Plan_20260923.pdf")
        eq("space", AutoDate.AddDateToName("Plan 20200101.pdf", "20260923", "yyyyMMdd", " "), "Plan 20260923.pdf")
        eq("dash", AutoDate.AddDateToName("Plan.pdf", "20260923", "yyyyMMdd", "-"), "Plan-20260923.pdf")
        eq("default: a glued date isn't one", AutoDate.AddDateToName("Plan20200101.pdf", "20260923", "yyyyMMdd", " - "), "Plan20200101 - 20260923.pdf")
        eq("valid: two-digit year, no year", AutoDate.ValidDate("290224", "ddMMyy") " " AutoDate.ValidDate("2902", "ddMM") " " AutoDate.ValidDate("3104", "ddMM"), "1 1 0")
        eq("valid: month name", AutoDate.ValidDate("5Sep2026", "dMMMyyyy"), true)
    }

    ; Paste mode Auto: short single-line text is typed (clipboard untouched); multi-line / Tab / very long / emoji go through the clipboard
    static SnippetPasteMode() {
        eq := (n, a, e) => TestRunner.Equal("SnippetPasteMode." n, a, e)
        types := (text, mode) => ActionCatalog.TypesText(text, mode)
        long := StrReplace(Format("{:" ActionCatalog.AutoTypeMax "}", ""), " ", "x")
        eq("default", AppSettings.Defaults()["Features"]["Snippets"]["PasteMode"], "Auto")
        eq("auto: short line typed", types("Best regards, Bench", "Auto"), true)
        eq("auto: CJK typed", types("你好, 谢谢", "Auto"), true)
        eq("auto: at the limit typed", types(long, "Auto"), true)
        eq("auto: longer pasted", types(long "x", "Auto"), false)
        eq("auto: several lines pasted", types("Dear Sir,`nThanks", "Auto"), false)
        eq("auto: CR pasted", types("a`rb", "Auto"), false)
        eq("auto: tab pasted", types("a`tb", "Auto"), false)
        eq("auto: emoji pasted", types("ok " Chr(0x1F600), "Auto"), false)
        eq("clipboard: never typed", types("hi", "Clipboard"), false)
        eq("type: always typed", types("Dear Sir,`nThanks", "Type"), true)
        ; Windows 11 Notepad's text box gets the keys one by one (#572); other boxes in one batch
        paced := (cls) => PacedBox.Matches(cls)
        eq("paced: Windows 11 Notepad", paced("RichEditD2DPT1") "|" paced("RichEditD2DPT3"), "1|1")
        eq("not paced: classic Notepad, other boxes, none", paced("Edit1") "|" paced("RICHEDIT50W1") "|" paced("Chrome_RenderWidgetHostHWND1") "|" paced(""), "0|0|0|0")
        g := Gui(), box := g.AddEdit("w100")
        g.Show("NA x-3000 y-3000"), box.Focus()
        eq("this edit box isn't paced", PacedBox.Matches(ControlGetClassNN(box)), false)
        g.Destroy()
        eq("unknown mode: clipboard", types("hi", "Other"), false)
        ; the console before Windows 10 doesn't paste with Ctrl+V (#799): text is typed there; Windows Terminal and Windows 10+ keep pasting
        noCtrlV := (cls, ver) => ActionCatalog.LacksCtrlV(cls, ver)
        eq("typed: console on Windows 7, 8, 8.1", noCtrlV("ConsoleWindowClass", "6.1.7601") "|" noCtrlV("ConsoleWindowClass", "6.2.9200") "|" noCtrlV("ConsoleWindowClass", "6.3.9600"), "1|1|1")
        eq("pasted: console on Windows 10, 11", noCtrlV("ConsoleWindowClass", "10.0.19045") "|" noCtrlV("ConsoleWindowClass", "10.0.22631"), "0|0")
        eq("pasted: other windows on Windows 7", noCtrlV("CASCADIA_HOSTING_WINDOW_CLASS", "6.1.7601") "|" noCtrlV("mintty", "6.1.7601") "|" noCtrlV("Notepad", "6.1.7601") "|" noCtrlV("", "6.1.7601"), "0|0|0|0")

        ; really typed into an edit box: the text appears and the clipboard is unchanged
        snippets := AppSettings.Feature("Snippets")
        savedMode := snippets["PasteMode"], savedClip := ClipboardAll(), savedClasses := PacedBox.Classes
        g := Gui("+AlwaysOnTop", "ALTRun paste test")
        box := g.Add("Edit", "w300 h60 Multi")
        g.Show()
        try {
            WinActivate("ahk_id " g.Hwnd)
            if WinWaitActive("ahk_id " g.Hwnd, , 2) {
                ControlFocus(box)
                A_Clipboard := "keep me"
                snippets["PasteMode"] := "Auto"
                eq("auto: pasted", ActionCatalog.PasteText("typed text", false), true)
                Sleep(100)
                eq("auto: text typed", box.Value, "typed text")
                eq("auto: clipboard untouched", A_Clipboard, "keep me")
                ; keep (the clipboard history): pasted with the clipboard even when short, and left there for the next Ctrl+V
                box.Value := ""
                eq("keep: pasted", ActionCatalog.PasteText("kept text", false, true), true)
                Sleep(300)
                eq("keep: text pasted", box.Value, "kept text")
                eq("keep: left on the clipboard", A_Clipboard, "kept text")
                eq("keep: not recorded again", ClipboardData.Borrowed(), true)
                box.Value := ""
                snippets["PasteMode"] := "Type"
                eq("keep type: pasted", ActionCatalog.PasteText("typed and kept", false, true), true)
                Sleep(100)
                eq("keep type: text typed", box.Value, "typed and kept")
                eq("keep type: left on the clipboard", A_Clipboard, "typed and kept")
                ; Windows 11's Notepad: the text goes straight into the box, without keys (this Edit box stands in for it)
                PacedBox.Classes := "^Edit"
                for mode in ["Auto", "Clipboard", "Type"] {
                    snippets["PasteMode"] := mode, box.Value := "", A_Clipboard := "keep me"
                    eq("box, " mode ": at once, clipboard untouched", ActionCatalog.PasteText("Tel. 0123", false) "|" box.Value "|" A_Clipboard, "1|Tel. 0123|keep me")
                }
                box.Value := ""
                eq("box, keep: also on the clipboard", ActionCatalog.PasteText("from the history", false, true) "|" box.Value "|" A_Clipboard, "1|from the history|from the history")
                box.Value := "Hi `;thx", SendMessage(0xB1, 7, 7, box)
                SnippetProvider.Paste("a{tab}b{enter}Dear {cursor}Sir", false, ";thx")
                eq("box: a snippet with keys in place of its abbreviation", StrReplace(box.Value, "`n", "/"), "Hi a`tb/Dear Sir")
                EditPaste("+", box)
                eq("box: the caret at {cursor}", StrReplace(box.Value, "`n", "/"), "Hi a`tb/Dear +Sir")
            } else {
                FileAppend("NOTE SnippetPasteMode: test window not active, typing test skipped`n", "*")
            }
        } finally {
            PacedBox.Classes := savedClasses
            snippets["PasteMode"] := savedMode
            g.Destroy()
            A_Clipboard := savedClip
        }
    }

    ; Text put into a box without keys (Windows 11's Notepad): only when the abbreviation really is before the caret
    static PacedBox() {
        eq := (n, a, e) => TestRunner.Equal("PacedBox." n, a, e)
        g := Gui(), box := g.AddEdit("w300 r5")
        fill := (text, caret) => (box.Value := text, SendMessage(0xB1, caret, caret, box))
        shown := () => StrReplace(box.Value, "`n", "/")
        try {
            fill("first`nsee `;addr here", 16)
            eq("replaced in the middle of a line", PacedBox.Replace(box.Hwnd, ";addr", "1 Example St`nCity") "|" shown(), "1|first/see 1 Example St/City here")
            SendMessage(0xC7, 0, 0, box)                                    ; EM_UNDO
            eq("one step to undo", shown(), "first/see `;addr here")
            fill(";OK", 3)
            eq("upper / lower case", PacedBox.Replace(box.Hwnd, ";ok", "checked") "|" shown(), "1|checked")
            fill("x;o", 3)
            late := () => EditPaste("k", box)
            SetTimer(late, -120)
            eq("the last key comes later: waited for", PacedBox.Replace(box.Hwnd, ";ok", "checked") "|" shown(), "1|xchecked")
            fill("something else", 4)
            eq("not there: nothing changed", PacedBox.Replace(box.Hwnd, ";ok", "checked") "|" shown(), "0|something else")
            fill("one two", 0), SendMessage(0xB1, 4, 7, box)
            eq("inserted in place of the selection", PacedBox.Insert(box.Hwnd, "2") "|" shown(), "1|one 2")
        } finally {
            g.Destroy()
        }
        eq("a box that is gone", PacedBox.Insert(box, "x") "|" PacedBox.Replace(box, ";ok", "x"), "0|0")
    }

    ; The window to paste into can't be brought back (closed meanwhile): nothing is typed or pasted into the window in front, the
    ; content is on the clipboard instead. A dialog open over that window counts as the window
    static PasteWindowGone() {
        eq := (n, a, e) => TestRunner.Equal("PasteWindowGone." n, a, e)
        snippets := AppSettings.Feature("Snippets")
        saved := {Mode: snippets["PasteMode"], Clip: ClipboardAll(), Previous: App.PreviousWindow}
        gone := Gui(), goneHwnd := gone.Hwnd, gone.Destroy()
        front := Gui("+AlwaysOnTop", "ALTRun paste elsewhere test"), box := front.Add("Edit", "w300 r3")
        dialog := Gui("+Owner" front.Hwnd), other := Gui()
        try {
            eq("the window itself, its dialog", App.BelongsTo(front.Hwnd, front.Hwnd) "|" App.BelongsTo(dialog.Hwnd, front.Hwnd), "1|1")
            eq("another window, none", App.BelongsTo(other.Hwnd, front.Hwnd) "|" App.BelongsTo(0, front.Hwnd) "|" App.BelongsTo(front.Hwnd, 0), "0|0|0")
            front.Show(), WinActivate("ahk_id " front.Hwnd)
            if !WinWaitActive("ahk_id " front.Hwnd, , 2)
                FileAppend("NOTE PasteWindowGone: test window not active, only the clipboard is checked`n", "*")
            ControlFocus(box)
            App.PreviousWindow := goneHwnd
            for mode in ["Auto", "Clipboard", "Type"] {
                snippets["PasteMode"] := mode, A_Clipboard := "before"
                eq(mode ": not pasted, copied", ActionCatalog.PasteText("short text") "|" A_Clipboard, "0|short text")
            }
            A_Clipboard := "before"
            SnippetProvider.Paste("one{tab}two{enter}{cursor}three")
            eq("snippet with keys: the whole text copied", A_Clipboard, "one`ttwo`r`nthree")
            eq("history files: copied", ClipboardProvider._PasteWith(() => ClipboardData.SetFiles([A_ScriptDir])) "|" ClipboardData.HasFiles(), "0|1")
            Sleep(200)
            eq("nothing in the window in front", box.Value, "")
            ; the window is there, but disabled by a dialog of its own that isn't in front: keys sent to it would be lost
            App.PreviousWindow := front.Hwnd, A_Clipboard := "before"
            front.Opt("+Disabled")
            eq("disabled window: not pasted, copied", ActionCatalog.PasteText("short text") "|" A_Clipboard, "0|short text")
            front.Opt("-Disabled")
        } finally {
            snippets["PasteMode"] := saved.Mode, App.PreviousWindow := saved.Previous
            for each in [dialog, other, front]
                each.Destroy()
            A_Clipboard := saved.Clip
        }
    }

    static SnippetExpander() {
        eq := (n, a, e) => TestRunner.Equal("SnippetExpander." n, a, e)
        abbr := (snippet, prefix) => TextTools.JoinList(SnippetExpander.Abbreviations(snippet, prefix), ",")
        eq("prefix", abbr(Map("Keyword", "sig", "Text", "x"), ";"), ";sig")
        eq("no keyword", abbr(Map("Keyword", "", "Text", "x"), ";"), "")
        eq("disabled", abbr(Map("Keyword", "sig", "Text", "x", "AutoExpand", 0), ";"), "")
        eq("space", abbr(Map("Keyword", "a b", "Text", "x"), ";"), "")
        eq("no prefix", abbr(Map("Keyword", "sig", "Text", "x"), ""), "sig")
        eq("several keywords", abbr(Map("Keyword", " sig, ㄴ ,，sg ", "Text", "x"), ";"), ";sig,;ㄴ,;sg")
        eq("several: bad one skipped", abbr(Map("Keyword", "a b, ab", "Text", "x"), ";"), ";ab")
        options := AppSettings.Feature("Snippets"), saved := options["ExpandExclude"]
        options["ExpandExclude"] := ["ahk_exe mstsc.exe", "ahk_class KeePass"]
        SnippetExpander.Refresh()
        eq("exclude list", SnippetExpander._exclude.Length "|" SnippetExpander._exclude[2], "2|ahk_class KeePass")
        eq("default exclude", AppSettings.Defaults()["Features"]["Snippets"]["ExpandExclude"].Length > 0, true)
        ; remote desktop clients: the remote PC's ALTRun expands, not this one (#572); each call gives its own copy
        defaultExclude := AppSettings.Defaults()["Features"]["Snippets"]["ExpandExclude"]
        for exe in ["mstsc.exe", "ToDesk.exe", "SunloginClient.exe", "AnyDesk.exe", "TeamViewer.exe", "rustdesk.exe", "KeePass.exe", "KeePassXC.exe"]
            eq("default exclude " exe, TextTools.JoinList(defaultExclude, "|") ~= "i)(^|\|)ahk_exe \Q" exe "\E(\||$)" ? 1 : 0, 1)
        defaultExclude.Push("x")
        eq("default exclude is a copy", AppSettings.Defaults()["Features"]["Snippets"]["ExpandExclude"].Length, AppSettings.DefaultExpandExclude.Length)
        options["ExpandExclude"] := saved
        SnippetExpander.Refresh()
    }

    ; Sync tasks (RoboSync): the robocopy command line of a task, a command line read back (Total Commander import), checks, exit codes.
    ; Made-up paths and names
    static RoboSync() {
        eq := (n, a, e) => TestRunner.Equal("RoboSync." n, a, e)
        eq("empty by default, kept on reset", AppSettings.Defaults()["SyncTasks"].Length "|" AppSettings.ResetData(Map("SyncTasks", [RoboSync.NewTask()]))["SyncTasks"].Length, "0|1")
        now := "20261102093005"
        task := RoboSync.NewTask()
        task["Name"] := "Projects", task["Source"] := "\\fileserver\Projects", task["Destination"] := "D:\Sync\Projects"
        task["ExcludeFiles"] := ["thumbs.db", "~$*.*", "*.bak"], task["ExcludeDirs"] := ["$Recycle.Bin", "Old Versions"]
        task["LogFile"] := "D:\Sync\Logs\Projects_{date}.log"
        eq("new task", RoboSync.Build(task, false, now).Args
            , '\\fileserver\Projects D:\Sync\Projects *.* /MIR /COPY:DAT /DCOPY:DA /R:1 /W:1 /MT:16 /XF thumbs.db ~$*.* *.bak /XD $Recycle.Bin "Old Versions" /UNILOG+:D:\Sync\Logs\Projects_20261102.log /NP')
        eq("program", RoboSync.Build(task).Program, A_WinDir "\System32\robocopy.exe")
        task["Monitor"] := 1, task["MonitorChanges"] := 2, task["MonitorMinutes"] := 10
        eq("monitoring", InStr(RoboSync.Build(task, false, now).Args, "/MT:16 /MON:2 /MOT:10 /XF") > 0, true)
        preview := RoboSync.Build(task, true, now).Args
        eq("preview: /L, no monitoring", InStr(preview, "*.* /L /MIR") > 0 && !InStr(preview, "/MON"), true)
        task["Mode"] := "Copy", task["Threads"] := 0, task["Monitor"] := 0, task["AppendLog"] := 0, task["Extra"] := ""
        task["Source"] := "C:\", task["Destination"] := "%TEMP%\Sync Copy", task["Files"] := '*.docx "My File.*"', task["LogFile"] := ""
        eq("copy, no threads, a root, spaces", RoboSync.Build(task, false, now).Args
            , 'C:\ "' EnvGet("TEMP") '\Sync Copy" *.docx "My File.*" /E /COPY:DAT /DCOPY:DA /R:1 /W:1 /XF thumbs.db ~$*.* *.bak /XD $Recycle.Bin "Old Versions"')
        task["Mode"] := "Update"
        eq("update: new and newer files only", InStr(RoboSync.Build(task, false, now).Args, '*.docx "My File.*" /E /XO /COPY:DAT') > 0, true)
        eq("quoting", RoboSync.Quote("C:\") "|" RoboSync.Quote("C:\My Files\") "|" RoboSync.Quote("") "|" RoboSync.Quote("a b"), 'C:\|"C:\My Files\\"|""|"a b"')
        eq("placeholders", RoboSync.Expand("X_{date}_{time}.log", now), "X_20261102_093005.log")
        tokens := RoboSync.Tokens('"C:\My Files\\" D:\x "a b" /XF "~$*.*"')
        eq("tokens", tokens.Length = 5 ? tokens[1] "|" tokens[2] "|" tokens[3] "|" tokens[5] : tokens.Length, "C:\My Files\|D:\x|a b|~$*.*")

        eq("suggested name, trailing slash", RoboSync.SuggestName("%OneDrive%\Work\Team\") "|" RoboSync.TrimSlash("C:\") "|" RoboSync.TrimSlash("D:\Sync\"), "Team|C:\|D:\Sync")

        ; Checks
        codes(list) {
            text := ""
            for problem in list
                text .= problem.Level ":" problem.Code (problem.Detail != "" ? "=" problem.Detail : "") " "
            return text
        }
        mk(name, source, target, mode := "Mirror", log := "") => Map("Name", name, "Source", source, "Destination", target, "Mode", mode, "LogFile", log)
        eq("fine", codes(RoboSync.Check(mk("A", "\\srv\share\a", "D:\Sync\a"))), "")
        eq("empty", codes(RoboSync.Check(mk("A", "", " "))), "Error:NoSource Error:NoDestination ")
        eq("same", codes(RoboSync.Check(mk("A", "D:\Sync\a\", "d:\sync\A"))), "Error:SamePath ")
        eq("nested", codes(RoboSync.Check(mk("A", "D:\Sync", "D:\Sync\a"))) codes(RoboSync.Check(mk("A", "D:\Sync\a\b", "D:\Sync\a"))), "Error:Nested Error:Nested ")
        eq("not nested by name only", codes(RoboSync.Check(mk("A", "D:\Sync\ab", "D:\Sync\a"))), "")
        eq("mirror into a drive or share root", codes(RoboSync.Check(mk("A", "\\srv\x", "E:\"))) codes(RoboSync.Check(mk("A", "D:\x", "\\nas\backup"))), "Error:MirrorRoot=e: Error:MirrorRoot=\\nas\backup ")
        eq("mirror into the user folder", codes(RoboSync.Check(mk("A", "\\srv\x", "%UserProfile%"))), "Error:MirrorRoot=" StrLower(EnvGet("UserProfile")) " ")
        eq("copy into a root is fine", codes(RoboSync.Check(mk("A", "\\srv\x", "E:\", "Copy"))), "")
        ; /MIR or /PURGE among the other options deletes like a mirror: the same checks, whatever the mode says
        purge := mk("A", "\\srv\x", "E:\", "Copy"), purge["Extra"] := "/NP /mir"
        eq("/MIR in the other options: a mirror", RoboSync.Purges(purge) "|" codes(RoboSync.Check(purge)), "1|Error:MirrorRoot=e: ")
        purge["Extra"] := "/PURGE", purge["Destination"] := "D:\x", purge["Monitor"] := 1
        eq("/PURGE: can't keep in sync either", codes(RoboSync.Check(purge)), "Error:MirrorMonitor ")
        purge["Extra"] := "/NP /XF mirror.txt /MIRROR", purge["Monitor"] := 0
        eq("only the switch itself", RoboSync.Purges(purge) "|" RoboSync.Purges(mk("A", "D:\a", "D:\b", "Copy")) "|" RoboSync.Purges(mk("A", "D:\a", "D:\b")), "0|0|1")
        purge["Extra"] := "/Z /move"
        eq("/MOVE: a warning when saving", codes(RoboSync.Check(purge)) "|" RoboSync.Purges(purge), "Warning:ExtraMoves=/MOVE |0")
        ; Only full paths: a relative one, "\folder" (the current drive's root), "D:folder", a variable this PC doesn't have, a bare server
        eq("not full paths", codes(RoboSync.Check(mk("A", "Sync\src", "%ALTRunNoSuchVariable%\x", "Copy")))
            , "Error:SourceNotAbsolute=sync\src Error:DestinationNotAbsolute=%altrunnosuchvariable%\x ")
        eq("not full paths: root-relative, drive-relative, server only", codes(RoboSync.Check(mk("A", "\\srv", "\Users", "Copy"))) codes(RoboSync.Check(mk("A", "D:folder", "E:\x", "Copy")))
            , "Error:SourceNotAbsolute=\\srv Error:DestinationNotAbsolute=\users Error:SourceNotAbsolute=d:folder ")
        eq("full paths", (RoboSync.IsAbsolute("d:") ? 1 : 0) (RoboSync.IsAbsolute("d:\x") ? 1 : 0) (RoboSync.IsAbsolute("\\srv\share") ? 1 : 0) (RoboSync.IsAbsolute(RoboSync.Normal("%TEMP%\x")) ? 1 : 0), "1111")
        monitored := mk("A", "\\srv\x", "D:\y"), monitored["Monitor"] := 1
        eq("a mirror can't keep in sync", codes(RoboSync.Check(monitored)), "Error:MirrorMonitor ")
        monitored["Mode"] := "Update"
        eq("an update can", codes(RoboSync.Check(monitored)), "")
        threads := mk("A", "\\srv\x", "D:\y"), threads["Threads"] := 200
        eq("threads", codes(RoboSync.Check(threads)), "Error:Threads=200 ")
        a := mk("A", "\\srv\a", "D:\Sync\Tenders", , "D:\Logs\T_{date}.log"), b := mk("B", "\\srv\a\2026", "D:\Sync\Tenders\2026", , "D:\Logs\T_{date}.log"), c := mk("C", "\\srv\c", "D:\Sync\Other")
        eq("overlap and shared log", codes(RoboSync.Check(a, [a, b, c])), "Warning:Overlap=B Warning:SameLog=B ")
        twin := mk(" c ", "\\srv\d", "E:\Other")                           ; written by hand in ALTRun.json: the editor doesn't allow it
        eq("duplicate name (case and spaces ignored)", codes(RoboSync.Check(c, [a, c, twin])) codes(RoboSync.Check(twin, [a, c, twin])), "Error:DuplicateName=c Error:DuplicateName=C ")
        eq("unnamed tasks aren't duplicates", codes(RoboSync.Check(mk("", "\\srv\x", "E:\x"), [mk("", "\\srv\y", "E:\y")])), "")

        ; Before a mirror: the source must be there and not empty
        root := A_Temp "\ALTRun-robosync-test"
        try DirDelete(root, true)
        DirCreate(root "\empty")
        try {
            eq("source missing", RoboSync.CheckSource(mk("A", root "\gone", "D:\x")), "SourceMissing")
            eq("source empty", RoboSync.CheckSource(mk("A", root "\empty", "D:\x")), "SourceEmpty")
            FileAppend("x", root "\empty\a.txt")
            eq("source with files", RoboSync.CheckSource(mk("A", root "\empty", "D:\x")), "")
            purging := mk("Purging", root "\gone", "D:\x", "Copy")
            eq("a copy runs without the source check", SyncJobs._Problem(purging, false), "")
            purging["Extra"] := "/purge"
            eq("/PURGE in the other options: the source is checked", SyncJobs._Problem(purging, false) "|" SyncJobs._Problem(purging, true), "SourceMissing|")
        } finally {
            try DirDelete(root, true)
        }

        ; The command line with the real robocopy (Windows; Wine's is a stub that knows none of these options): spaces, excludes, a preview
        ; changes nothing, a mirror deletes extras
        if (FileExist(RoboSync.Program) && !DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")) {
            DirCreate(root "\My Source\sub"), DirCreate(root "\Old Versions"), DirCreate(root "\Copy Here")
            FileAppend("a", root "\My Source\a.txt"), FileAppend("b", root "\My Source\sub\b.txt"), FileAppend("t", root "\My Source\~$temp.docx")
            DirCreate(root "\My Source\Old Versions"), FileAppend("o", root "\My Source\Old Versions\o.txt")
            FileAppend("x", root "\Copy Here\extra.txt")
            try {
                real := mk("Real", root "\My Source\", root "\Copy Here", "Mirror", root "\sync {date}.log")
                real["ExcludeFiles"] := ["~$*.*"], real["ExcludeDirs"] := ["Old Versions"], real["Threads"] := 0, real["Retries"] := 0, real["Wait"] := 0, real["Extra"] := "/NP"
                run(task, preview) {
                    command := RoboSync.Build(task, preview, now)
                    return RunWait('"' command.Program '" ' command.Args, , "Hide")
                }
                code := run(real, true)
                eq("robocopy preview: changes nothing", (RoboSync.Result(code).Ok ? 1 : 0) (FileExist(root "\Copy Here\a.txt") != "") (FileExist(root "\Copy Here\extra.txt") != ""), "101")
                code := run(real, false)
                done := RoboSync.Result(code), here := root "\Copy Here\"
                eq("robocopy mirror: copied, extras deleted", (done.Ok && done.Copied && done.Extras) "|" (FileExist(here "a.txt") != "") (FileExist(here "sub\b.txt") != "") (FileExist(here "extra.txt") != ""), "1|110")
                eq("robocopy mirror: excludes", (FileExist(here "~$temp.docx") != "") (DirExist(here "Old Versions") != ""), "00")
                eq("robocopy log with the date", FileExist(root "\sync 20261102.log") != "", true)
                eq("robocopy again: nothing to do", run(real, false), 0)
            } finally {
                try DirDelete(root, true)
            }
        }

        ; Exit codes
        result(code) {
            r := RoboSync.Result(code)
            return (r.Ok ? "ok" : "fail") (r.Copied ? " copied" : "") (r.Extras ? " extras" : "") (r.Mismatched ? " mismatched" : "") (r.Failed ? " failed" : "") (r.Fatal ? " fatal" : "")
        }
        eq("exit codes", result(0) "|" result(1) "|" result(3) "|" result(7) "|" result(8) "|" result(9) "|" result(16) "|" result(-1)
            , "ok|ok copied|ok copied extras|ok copied extras mismatched|fail failed|fail copied failed|fail fatal|fail")
    }

    ; Running sync tasks (SyncJobs) and the search results (SyncProvider); robocopy itself only on Windows (Wine's is a stub)
    ; A task opened from Preferences (Folder Sync → Sync...) is a copy of the saved one: it is not a duplicate of itself, so Preview
    ; and Sync Now run (the copy used to be refused as "a duplicate name", and the screenshot of the preview came out empty)
    static SyncTaskCopyNotDuplicate() {
        eq := (n, a, e) => TestRunner.Equal("SyncTaskCopyNotDuplicate." n, a, e)
        saved := AppSettings.Data["SyncTasks"]
        root := A_Temp "\ALTRun-dup-test"
        DirCreate(root "\src"), DirCreate(root "\dst")
        task := (name, dst) => Map("Name", name, "Source", root "\src", "Destination", root "\" dst, "Files", "*.*", "Mode", "Update"
            , "Copy", "DAT", "DirCopy", "DA", "Retries", 1, "Wait", 1, "Threads", 8, "Monitor", 0, "LogFile", "", "Extra", "")
        try {
            projects := task("Projects", "dst"), other := task("Templates", "dst2")
            AppSettings.Data["SyncTasks"] := [projects, other]
            eq("the saved task itself", SyncJobs._Problem(projects, true), "")
            eq("a copy of it (Preferences)", SyncJobs._Problem(ItemEditor.WithDefaults(projects, RoboSync.NewTask()), true), "")
            eq("a copy, to run", SyncJobs._Problem(projects.Clone(), false), "")
            AppSettings.Data["SyncTasks"] := [projects, task("projects", "dst3")]                 ; two saved tasks share the name (any case)
            eq("a real duplicate: the task", SyncJobs._Problem(projects, true), "DuplicateName")
            eq("a real duplicate: a copy", SyncJobs._Problem(projects.Clone(), true), "DuplicateName")
        } finally {
            AppSettings.Data["SyncTasks"] := saved
            try DirDelete(root, true)
        }
    }

    static SyncJobs() {
        eq := (n, a, e) => TestRunner.Equal("SyncJobs." n, a, e)
        ; The summary at the end of a run: English and other languages (rows found by their numbers), the last run of an appended log
        english := "`r`n------------------------------------------------------------------------------`r`n`r`n"
            . "               Total    Copied   Skipped  Mismatch    FAILED    Extras`r`n"
            . "    Dirs :         5         1         4         0         0         2`r`n"
            . "   Files :        40        12        28         0         0         7`r`n"
            . "   Bytes :    1.5 m    20.1 k     1.4 m         0         0     3.2 k`r`n"
            . "   Times :   0:00:01   0:00:00                       0:00:00   0:00:00`r`n"
        s := SyncJobs.Summary(english)
        eq("summary", s.Dirs.Total s.Dirs.Copied s.Dirs.Extras "|" s.Files.Total "|" s.Files.Copied "|" s.Files.Skipped "|" s.Files.Extras, "512|40|12|28|7")
        chinese := "`n                  总数        复制        跳过       不匹配        失败        其他`n"
            . "       目录:         3         0         3         0         0         0`n"
            . "       文件:        10         2         8         0         0         1`n"
            . "       字节:       100        20        80         0         0         5`n"
        s := SyncJobs.Summary(english chinese)
        eq("summary in another language, the last run, integer bytes", s.Dirs.Total "|" s.Files.Copied "|" s.Files.Extras, "3|2|1")
        eq("no summary", SyncJobs.Summary("ERROR 53 (0x00000035) Accessing Source Directory\\srv\x\") "|" SyncJobs.Summary(""), "|")
        eq("file names", SyncJobs.FileName(' A/B: "x" '), "A_B_ _x_")

        ; Old logs in ALTRun's log folder are deleted; recent ones and other files stay
        eq("log folder: in TEMP (its long form), not in Data", SyncJobs.LogDir, ApplicationProvider.LongPath(A_Temp) "\ALTRun\SyncLogs")
        eq("keep logs 30 days by default", AppSettings.Defaults()["Features"]["Sync"]["KeepLogDays"], 30)
        savedLogDir := SyncJobs.LogDir, SyncJobs.LogDir := A_Temp "\ALTRun-synclogs-test"
        try {
            try DirDelete(SyncJobs.LogDir, true)
            DirCreate(SyncJobs.LogDir)
            for name in ["old.log", "new.log", "old.txt"]
                FileAppend("x", SyncJobs.LogDir "\" name)
            FileSetTime(DateAdd(A_Now, -31, "Days"), SyncJobs.LogDir "\old.log")
            FileSetTime(DateAdd(A_Now, -31, "Days"), SyncJobs.LogDir "\old.txt")
            eq("0 days: all kept", SyncJobs.CleanLogs(0), 0)
            eq("older than 30 days deleted", SyncJobs.CleanLogs(30) "|" (FileExist(SyncJobs.LogDir "\old.log") != "") (FileExist(SyncJobs.LogDir "\new.log") != "") (FileExist(SyncJobs.LogDir "\old.txt") != ""), "1|011")
        } finally {
            try DirDelete(SyncJobs.LogDir, true)
            SyncJobs.LogDir := savedLogDir
        }

        ; The search results
        saved := AppSettings.Data["SyncTasks"]
        task := RoboSync.NewTask()
        task["Name"] := "Team Files", task["Source"] := "\\srv\team", task["Destination"] := "D:\Sync\Team"
        other := RoboSync.NewTask()
        other["Name"] := "Archive", other["Source"] := "\\srv\archive", other["Destination"] := "D:\Sync\Archive", other["Mode"] := "Copy"
        titles(list) {
            text := ""
            for item in list
                text .= item.Title (item.Exclusive ? "*" : "") "|"
            return text
        }
        try {
            AppSettings.Data["SyncTasks"] := []
            eq("no tasks: nothing", titles(SyncProvider.Search(SearchQuery("sync "))), "")
            AppSettings.Data["SyncTasks"] := [task, other]
            eq("keyword: all, only them", titles(SyncProvider.Search(SearchQuery("sync "))), "Sync: Team Files*|Sync: Archive*|")
            eq("keyword and name", titles(SyncProvider.Search(SearchQuery("sync arch"))), "Sync: Archive*|")
            eq("by name", titles(SyncProvider.Search(SearchQuery("team"))), "Sync: Team Files|")
            eq("keyword alone: a hint", titles(SyncProvider.Search(SearchQuery("sync"))), "Folder sync tasks|")
            item := SyncProvider.Search(SearchQuery("team"))[1]
            actions := ""
            for action in item.Actions
                actions .= action.Title "|"
            eq("subtitle", item.Subtitle, "Mirror \\srv\team → D:\Sync\Team")
            eq("actions", actions, "Sync Now|Preview (changes nothing)|Open log|Open source folder|Open destination folder|")
            eq("auto preview off by default", AppSettings.Defaults()["Features"]["Sync"]["AutoPreview"], 0)
            try {
                item.OnRun.Call()                                           ; Enter only opens the window: nothing starts
                eq("Enter: the window, ready", SyncPreview.Windows.Has(SyncJobs.Key("Team Files")) ? SyncPreview.Windows[SyncJobs.Key("Team Files")].Phase "|" SyncJobs.IsRunning("Team Files") : "none", "Ready|0")
            } finally {
                SyncPreview.Close(SyncJobs.Key("Team Files"))
            }
            try {                                                           ; Preferences' Sync...: the selected task's window, ready
                PrefsToolPages._SyncOpen({Selected: () => Map("Name", "Archive", "Source", "\\srv\archive", "Destination", "D:\Sync\Archive", "Mode", "Copy")})
                eq("Sync...: the window, ready", SyncPreview.Windows.Has(SyncJobs.Key("Archive")) ? SyncPreview.Windows[SyncJobs.Key("Archive")].Phase "|" SyncJobs.IsRunning("Archive") : "none", "Ready|0")
            } finally {
                SyncPreview.Close(SyncJobs.Key("Archive"))
            }
            SyncJobs.Jobs[SyncJobs.Key("Team Files")] := {Name: "Team Files", Pid: 0, Handle: 0, Preview: false, Monitor: true, Started: "20261102100500", LogFile: "", OnDone: ""}
            item := SyncProvider.Search(SearchQuery("team"))[1]
            eq("running: Enter shows its window, state, then Stop", item.Title "|" item.Subtitle "|" item.Actions[1].Title "|" item.Actions[2].Title, "Sync: Team Files|Monitoring since 10:05 · Mirror \\srv\team → D:\Sync\Team|Show progress|Stop")
            SyncJobs.Jobs.Delete(SyncJobs.Key("Team Files"))
            SyncJobs.Last[SyncJobs.Key("Archive")] := {Code: 1, Ended: "20261102093000", Preview: false}
            eq("last run", SyncProvider.Search(SearchQuery("arch"))[1].Subtitle, "Last run 09:30: OK · Copy \\srv\archive → D:\Sync\Archive")
            SyncJobs.Last[SyncJobs.Key("Archive")] := {Code: 8, Ended: "20261102093000", Preview: false}
            eq("last run failed", SyncJobs.State("Archive"), "Last run 09:30: failed (8)")
            eq("refused before robocopy", SyncJobs._Problem(Map("Name", "x", "Source", "", "Destination", "D:\y", "Mode", "Copy"), false), "NoSource")
            first := Map("Name", "Twin", "Source", "\\srv\a", "Destination", "D:\Sync\A", "Mode", "Copy")
            AppSettings.Data["SyncTasks"] := [first, Map("Name", "twin ", "Source", "\\srv\b", "Destination", "D:\Sync\B", "Mode", "Copy")]
            eq("duplicate name: refused, also a preview", SyncJobs._Problem(first, false) "|" SyncJobs._Problem(first, true), "DuplicateName|DuplicateName")
            eq("duplicate name: the message says what to do", InStr(I18n.T("Sync.Problem.DuplicateName", "Twin"), I18n.T("Prefs.Page.Sync")) > 0, true)
        } finally {
            AppSettings.Data["SyncTasks"] := saved
            SyncJobs.Last.Clear()
        }

        ; With the real robocopy: a preview and its summary, a run with the default log, a monitoring task kept over a restart and stopped
        if (!FileExist(RoboSync.Program) || DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr"))
            return
        root := A_Temp "\ALTRun-syncjobs-test"
        try DirDelete(root, true)
        DirCreate(root "\src\sub"), DirCreate(root "\dst")
        FileAppend("a", root "\src\a.txt"), FileAppend("b", root "\src\sub\b.txt"), FileAppend("x", root "\dst\extra.txt")
        savedDir := AppSettings.DataDir, savedLogDir := SyncJobs.LogDir
        AppSettings.DataDir := root "\data", SyncJobs.LogDir := root "\logs"
        wait(name) {
            started := A_TickCount
            while (SyncJobs.IsRunning(name) && A_TickCount - started < 30000) {
                Sleep(100)
                SyncJobs._Poll()
            }
        }
        try {
            real := RoboSync.NewTask()
            real["Name"] := "Check", real["Source"] := root "\src", real["Destination"] := root "\dst", real["Threads"] := 0, real["Retries"] := 0, real["Wait"] := 0
            done := []
            eq("preview started", SyncJobs.Start(real, true, (job, code) => done.Push([job, code])), "")
            eq("running", SyncJobs.IsRunning("Check") && InStr(SyncJobs.State("Check"), "Checking since") = 1, true)
            eq("one at a time", SyncJobs.Start(real), "Running")
            wait("Check")
            eq("preview ended", done.Length, 1)
            if done.Length {
                s := SyncJobs.Summary(FileRead(done[1][1].LogFile))
                eq("preview: would copy 2, delete 1, nothing changed", RoboSync.Result(done[1][2]).Ok "|" (IsObject(s) ? s.Files.Copied "|" s.Files.Extras : "no summary") "|" (FileExist(root "\dst\a.txt") != ""), "1|2|1|0")
                kinds := ""
                for change in SyncJobs.Changes(FileRead(done[1][1].LogFile))
                    kinds .= change.Kind (change.Folder ? "/" : "") ":" RegExReplace(change.Path, ".*\\(?=[^\\]+\\?$)") " "
                eq("preview: the list from the real log", kinds, "Delete:extra.txt Copy:a.txt Copy/:sub\ Copy:b.txt ")   ; robocopy lists a folder's extra files first
                real["Threads"] := 8                                        ; several threads (the default 16): the log has full paths, no folder lines
                done.Length := 0
                SyncJobs.Start(real, true, (job, code) => done.Push([job, code]))
                wait("Check")
                files := ""
                if done.Length
                    for change in SyncJobs.Changes(FileRead(done[1][1].LogFile))
                        if !change.Folder
                            files .= change.Kind ":" RegExReplace(change.Path, ".*\\") "`n"
                eq("preview with threads: the files", Trim(StrReplace(Sort(files), "`n", " ")), "Copy:a.txt Copy:b.txt Delete:extra.txt")
                real["Threads"] := 0
            }
            ; Names with accented letters and characters outside the ANSI code page (Chinese on an English runner) in the preview list
            DirCreate(root "\uni\src"), DirCreate(root "\uni\dst")
            FileAppend("x", root "\uni\src\Café 测试.txt", "UTF-8")
            uni := RoboSync.NewTask()
            uni["Name"] := "Unicode", uni["Source"] := root "\uni\src", uni["Destination"] := root "\uni\dst", uni["Retries"] := 0, uni["Wait"] := 0
            done.Length := 0
            SyncJobs.Start(uni, true, (job, code) => done.Push([job, code]))
            wait("Unicode")
            names := ""
            if done.Length
                for change in SyncJobs.ReadPreview(done[1][1].LogFile).Changes
                    names .= change.Path "|"
            eq("preview list: accented and Chinese names", InStr(names, "\Café 测试.txt|") ? 1 : names, 1)
            mark := (f) => !FileExist(f) ? "missing" : (b := FileRead(f, "RAW m4")).Size < 4 ? "short" : Format("{:02X}{:02X}{:02X}{:02X}", NumGet(b, 0, "UChar"), NumGet(b, 1, "UChar"), NumGet(b, 2, "UChar"), NumGet(b, 3, "UChar"))
            eq("preview log: UTF-16 mark", done.Length ? SubStr(mark(done[1][1].LogFile), 1, 4) : "no log", "FFFE")
            eq("run started: Unicode names", SyncJobs.Start(uni), "")       ; a run's log is appended to (/UNILOG+), today's file is new
            wait("Unicode")
            uniLog := root "\logs\Unicode_" FormatTime(, "yyyyMMdd") ".log"
            text := FileExist(uniLog) ? SyncJobs.ReadLog(uniLog) : ""
            eq("run log (appended): UTF-16 mark, Chinese names", SubStr(mark(uniLog), 1, 4) "|" (InStr(text, "Café 测试.txt") ? 1 : 0), "FFFE|1")
            eq("run started", SyncJobs.Start(real), "")
            wait("Check")
            logFile := root "\logs\Check_" FormatTime(, "yyyyMMdd") ".log"
            eq("run: copied, extra deleted, default log", (FileExist(root "\dst\sub\b.txt") != "") (FileExist(root "\dst\extra.txt") != "") (FileExist(logFile) != ""), "101")
            eq("last result", RoboSync.Result(SyncJobs.Last[SyncJobs.Key("Check")].Code).Ok, true)
            eq("run log: summary read", IsObject(SyncJobs.Summary(SyncJobs.ReadLog(logFile))), 1)

            real["Monitor"] := 1, real["MonitorChanges"] := 1, real["MonitorMinutes"] := 1
            eq("monitor started", SyncJobs.Start(real), "")
            Sleep(1500), SyncJobs._Poll()
            eq("monitoring keeps running", SyncJobs.IsRunning("Check") && InStr(SyncJobs.State("Check"), "Monitoring since") = 1, true)
            pid := SyncJobs.Jobs[SyncJobs.Key("Check")].Pid
            SyncJobs.Shutdown("restart -Reloaded")                          ; a restart: written down, still running
            eq("restart: kept", ProcessExist(pid) = pid && FileExist(SyncJobs.StateFile) != "", true)
            DllCall("CloseHandle", "Ptr", SyncJobs.Jobs[SyncJobs.Key("Check")].Handle), SyncJobs.Jobs.Clear()
            SyncJobs.Adopt()                                                ; the new ALTRun takes it over
            eq("taken over", SyncJobs.IsRunning("Check") && !FileExist(SyncJobs.StateFile), true)
            SyncJobs.Shutdown("quit")                                       ; quitting stops it
            eq("quit: stopped", !SyncJobs.IsRunning("Check") && !ProcessExist(pid), true)
        } finally {
            SyncJobs.StopAll(), SyncJobs.Last.Clear()
            AppSettings.DataDir := savedDir, SyncJobs.LogDir := savedLogDir
            try DirDelete(root, true)
        }
    }

    ; Stopping several sync tasks (quitting): all are told to end first, then waited for together, StopWaitMs at most in all
    ; (one after another it was up to StopWaitMs each). Real processes stand in for robocopy
    static SyncStopAll() {
        eq := (n, a, e) => TestRunner.Equal("SyncStopAll." n, a, e)
        script := A_Temp "\ALTRun-stop-test.ahk"
        FileOpen(script, "w", "UTF-8").Write("#NoTrayIcon`nSleep(30000)`n")
        pids := [], jobs := []
        savedJobs := SyncJobs.Jobs.Clone(), savedLast := SyncJobs.Last.Clone()
        SyncJobs.Jobs.Clear()
        try {
            Loop 3 {
                Run('"' A_AhkPath '" "' script '"', , , &pid)
                pids.Push(pid)
                handle := DllCall("OpenProcess", "UInt", 0x101000, "Int", 0, "UInt", pid, "Ptr")
                job := {Name: "Stop " A_Index, Pid: pid, Handle: handle, Preview: false, Monitor: false, Started: A_Now, StartTick: A_TickCount, LogFile: "", OnDone: ""}
                jobs.Push(job)
            }
            ; still running (not told to end): the wait gives up after the limit once, not once per task
            waited := SyncJobs.WaitGone(jobs, 300)
            FileAppend("NOTE SyncStopAll: 3 tasks that don't end: waited " waited " ms in all (one after another: up to " 3 * 300 " ms)`n", "*")
            eq("waits once for all", waited >= 280 && waited < 600, true)
            for i, job in jobs
                SyncJobs.Jobs[SyncJobs.Key(job.Name)] := job
            started := A_TickCount
            eq("stops all", SyncJobs.StopAll(), 3)
            elapsed := A_TickCount - started
            gone := 0
            for pid in pids
                gone += !ProcessExist(pid)
            eq("all ended, none left", gone "|" SyncJobs.Jobs.Count, "3|0")
            eq("quick", elapsed < SyncJobs.StopWaitMs, true)
            eq("nothing running: nothing to stop", SyncJobs.StopAll(), 0)
        } finally {
            for pid in pids
                try ProcessClose(pid)
            SyncJobs.Jobs := savedJobs, SyncJobs.Last := savedLast
            try FileDelete(script)
        }
    }

    ; The sync window with the real robocopy (Windows): a preview fills the list while robocopy finds the changes, then shows them;
    ; the run that follows counts the files it copies (default settings: 16 threads) and ends with the result
    static SyncWindowReal() {
        if (!FileExist(RoboSync.Program) || DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr"))
            return
        eq := (n, a, e) => TestRunner.Equal("SyncWindowReal." n, a, e)
        root := A_Temp "\ALTRun-syncwindow-test"
        try DirDelete(root, true)
        DirCreate(root "\src\deep"), DirCreate(root "\dst")
        Loop 3000
            FileAppend("x", root "\src\deep\file" A_Index ".txt")
        handle := FileOpen(root "\src\big.bin", "w"), handle.Length := 50 * 1024 * 1024, handle.Close()
        FileAppend("y", root "\dst\extra.txt")
        savedLogDir := SyncJobs.LogDir, SyncJobs.LogDir := root "\logs"
        key := SyncJobs.Key("Window")
        wait() {
            started := A_TickCount
            while (SyncJobs.Jobs.Has(key) && A_TickCount - started < 60000) {
                Sleep(100)
                SyncJobs._Poll(), SyncPreview._Tick()
            }
        }
        try {
            task := RoboSync.NewTask()
            task["Name"] := "Window", task["Source"] := root "\src", task["Destination"] := root "\dst", task["Mode"] := "Update", task["Retries"] := 0, task["Wait"] := 0
            AppSettings.Feature("Sync")["AutoPreview"] := 1                    ; opening the window (Enter, Sync...) starts the preview
            try SyncPreview.OpenTask(task)
            finally AppSettings.Feature("Sync")["AutoPreview"] := 0
            w := SyncPreview.Windows[key]
            eq("preview: opens at once, checking", w.Phase "|" w.Stop.Enabled "|" w.Sync.Enabled, "Check|1|0")
            wait()
            eq("preview: then what it found", w.Phase "|" w.List.GetCount() "|" w.Sync.Enabled "|" w.Stop.Enabled, "Preview|2000|1|0")   ; 3001 to copy: the first 2000 listed
            eq("preview: totals for the run (MB)", IsObject(w.Totals) ? w.Totals.Files "|" Round(w.Totals.Bytes / 1048576) : "none", "3001|50")
            SyncPreview._Sync(w)
            eq("run: same window, running", w.Phase "|" w.Stop.Enabled "|" w.Sync.Enabled "|" SyncJobs.IsRunning("Window"), "Run|1|0|1")
            wait()
            eq("run: done, every file counted", w.Phase "|" InStr(w.Status.Value, "Finished: 3001 files copied") "|" w.List.GetCount() "|" w.Bar.Value "|" w.Sync.Enabled, "Done|1|2000|1000|1")
            eq("run: copied", FileExist(root "\dst\big.bin") != "" && FileExist(root "\dst\deep\file3000.txt") != "" && FileExist(root "\dst\extra.txt") != "", true)
        } finally {
            SyncJobs.StopAll(), SyncJobs.Last.Clear()
            SyncPreview.Close(key)
            SyncJobs.LogDir := savedLogDir
            try DirDelete(root, true)
        }
    }

    ; The taskbar button's progress: the last state kept for when the button is made again (TaskbarButtonCreated); None forgets it.
    ; Without ITaskbarList3 (Wine) nothing happens
    static TaskbarProgress() {
        eq := (n, a, e) => TestRunner.Equal("TaskbarProgress." n, a, e)
        g := Gui(, "Taskbar progress test")
        try {
            g.Show("w200 h80 NoActivate")
            if !TaskbarProgress.Set(g.Hwnd, "Normal", 500)
                return eq("not there: nothing kept", TaskbarProgress.Last.Has(g.Hwnd), false)
            eq("kept", TaskbarProgress.Last[g.Hwnd][1] "|" TaskbarProgress.Last[g.Hwnd][2], "Normal|500")
            TaskbarProgress._Created(g.Hwnd)                                ; set again when the button is made
            eq("error, paused, moving", TaskbarProgress.Set(g.Hwnd, "Error", 1000) && TaskbarProgress.Set(g.Hwnd, "Paused", 300) && TaskbarProgress.Set(g.Hwnd, "Indeterminate"), true)
            TaskbarProgress.Set(g.Hwnd, "None")
            eq("none: forgotten", TaskbarProgress.Last.Has(g.Hwnd), false)
        } finally {
            TaskbarProgress.Set(g.Hwnd, "None")
            g.Destroy()
        }
    }

    ; Step 3: the preview's list read from a robocopy log, the preview window's rows, the editor's values, the short states
    ; The sync window opens where the last one was closed: saved on closing (in memory here), checked against the monitors,
    ; a step down and right per window already open, maximized again if it was
    static SyncWindowPlacement() {
        eq := (n, a, e) => TestRunner.Equal("SyncWindowPlacement." n, a, e)
        settings := AppSettings.Feature("Sync"), savedWindow := settings["Window"], savedStore := SyncPreview.storePlacementFn
        SyncPreview.storePlacementFn := (saved) => settings["Window"] := saved
        try {
            eq("default", settings["Window"].Count, 0)
            place := (l, t, r, b, m := 0) => Map("Left", l, "Top", t, "Right", r, "Bottom", b, "Maximized", m)
            none := {X: 0, Y: 0}
            eq("nothing saved", SyncPreview.PlacementFor(Map(), 0, 30, 320, 190, none), "")
            eq("not numbers", SyncPreview.PlacementFor(place("a", 0, 900, 600), 0, 30, 320, 190, none), "")
            eq("too small", SyncPreview.PlacementFor(place(100, 100, 200, 150), 0, 30, 320, 190, none), "")
            eq("on no monitor", SyncPreview.PlacementFor(place(-90000, -90000, -89000, -89400), 0, 30, 320, 190, none), "")
            p := SyncPreview.PlacementFor(place(100, 80, 1000, 680), 0, 30, 320, 190, none)
            eq("as saved", p["Left"] "," p["Top"] "," p["Right"] "," p["Bottom"] "," p["Maximized"], "100,80,1000,680,0")
            p := SyncPreview.PlacementFor(place(100, 80, 1000, 680), 2, 30, 320, 190, none)
            eq("two open: two steps", p["Left"] "," p["Top"] "," p["Right"] "," p["Bottom"], "160,140,1060,740")
            p := SyncPreview.PlacementFor(place(100, 80, 1000, 680, 1), 2, 30, 320, 190, none)
            eq("maximized: no step", p["Left"] "," p["Maximized"], "100,1")
            eq("same", SyncPreview.SamePlacement(place(1, 2, 3, 4), place(1, 2, 3, 4)) "|" SyncPreview.SamePlacement(place(1, 2, 3, 4), place(1, 2, 3, 5)) "|" SyncPreview.SamePlacement(Map(), place(1, 2, 3, 4)), "1|0|0")
            buf := Buffer(44, 0)
            NumPut("UInt", 44, "UInt", 2, "UInt", 2, buf), NumPut("Int", 10, "Int", 20, "Int", 810, "Int", 620, buf, 28)   ; minimized, WPF_RESTORETOMAXIMIZED
            p := SyncPreview.PlacementFrom(buf)
            eq("from WINDOWPLACEMENT", p["Left"] "," p["Top"] "," p["Right"] "," p["Bottom"] "," p["Maximized"], "10,20,810,620,1")
            NumPut("UInt", 0, buf, 4), NumPut("UInt", 1, buf, 8)                ; normal
            eq("normal", SyncPreview.PlacementFrom(buf)["Maximized"], 0)

            offset := SyncPreview.WorkspaceOffset()                            ; a real window: closed, then opened again where it was
            task := Map("Name", "Placement Test", "Source", "C:\Placement A", "Destination", "C:\Placement B", "Mode", "Copy")
            key := SyncJobs.Key("Placement Test")
            settings["Window"] := place(Win.Scale(120), Win.Scale(90), Win.Scale(120) + Win.Scale(820), Win.Scale(90) + Win.Scale(520))
            SyncPreview.Open(task, "Ready")
            WinGetPos(&x, &y, &width, &height, "ahk_id " SyncPreview.Windows[key].Gui.Hwnd)
            eq("opened where saved", x "," y "," width "," height, (Win.Scale(120) + offset.X) "," (Win.Scale(90) + offset.Y) "," Win.Scale(820) "," Win.Scale(520))
            WinMove(x + 40, y + 30, , , "ahk_id " SyncPreview.Windows[key].Gui.Hwnd)
            SyncPreview.Close(key)
            eq("saved on closing", settings["Window"]["Left"] "," settings["Window"]["Top"] "," settings["Window"]["Maximized"], (Win.Scale(120) + 40) "," (Win.Scale(90) + 30) ",0")
            other := Map("Name", "Placement Other", "Source", "C:\Placement A", "Destination", "C:\Placement C", "Mode", "Copy")
            SyncPreview.Open(task, "Ready"), SyncPreview.Open(other, "Ready")
            WinGetPos(&x1, &y1, , , "ahk_id " SyncPreview.Windows[key].Gui.Hwnd)
            WinGetPos(&x2, &y2, , , "ahk_id " SyncPreview.Windows[SyncJobs.Key("Placement Other")].Gui.Hwnd)
            eq("second window a step further", (x2 - x1) "," (y2 - y1), Win.Scale(30) "," Win.Scale(30))
            SyncPreview.Close(SyncJobs.Key("Placement Other"))
            SyncPreview.Windows[key].Gui.Maximize()
            SyncPreview.Close(key)
            eq("maximized saved, size kept", settings["Window"]["Maximized"] "," (settings["Window"]["Right"] - settings["Window"]["Left"]), "1," Win.Scale(820))
            SyncPreview.Open(task, "Ready")
            eq("opened maximized", WinGetMinMax("ahk_id " SyncPreview.Windows[key].Gui.Hwnd), 1)
            SyncPreview.Close(key)
            settings["Window"] := place(-90000, -90000, -89000, -89400)        ; on a monitor unplugged since: Windows places it
            SyncPreview.Open(task, "Ready")
            WinGetPos(&x, &y, , , "ahk_id " SyncPreview.Windows[key].Gui.Hwnd)
            eq("off-screen: opened on a monitor", DllCall("MonitorFromWindow", "Ptr", SyncPreview.Windows[key].Gui.Hwnd, "UInt", 0, "Ptr") != 0 && x > -10000, true)
            SyncPreview.Close(key)
            ; quitting ALTRun with windows open: the one in front is saved (no window is closed then)
            eq("on exit, nothing open: nothing saved", SyncPreview.SaveOnExit(), false)
            settings["Window"] := place(Win.Scale(120), Win.Scale(90), Win.Scale(120) + Win.Scale(820), Win.Scale(90) + Win.Scale(520))
            SyncPreview.Open(task, "Ready"), SyncPreview.Open(other, "Ready")
            front := SyncPreview.Windows[SyncJobs.Key("Placement Other")].Gui.Hwnd
            WinActivate("ahk_id " front), WinWaitActive("ahk_id " front, , 2)
            WinGetPos(&x, &y, , , "ahk_id " front)
            WinMove(x + 50, y + 20, , , "ahk_id " front)
            eq("on exit: the window in front saved", SyncPreview.SaveOnExit() "|" settings["Window"]["Left"] "," settings["Window"]["Top"]
                , "1|" (x + 50 - SyncPreview.WorkspaceOffset().X) "," (y + 20 - SyncPreview.WorkspaceOffset().Y))
            eq("on exit: the windows stay open", SyncPreview.Windows.Count, 2)
        } finally {
            for name in ["Placement Test", "Placement Other"]
                SyncPreview.Close(SyncJobs.Key(name))
            settings["Window"] := savedWindow, SyncPreview.storePlacementFn := savedStore
        }
    }

    static SyncPreview() {
        eq := (n, a, e) => TestRunner.Equal("SyncPreview." n, a, e)
        logText := "-------------------------------------------------------------------------------`r`n"
            . "   ROBOCOPY     ::     Robust File Copy for Windows`r`n`r`n"
            . "   Source : C:\src\`r`n     Dest : D:\dst\`r`n`r`n    Files : *.*`r`n`t    `r`n"
            . "  Options : *.* /L /S /E /DCOPY:DA /COPY:DAT /PURGE /MIR /R:0 /W:0`r`n`r`n"
            . "`t                   2`tC:\src\`r`n"
            . "`t    New File  `t`t       1`ta.txt`r`n"
            . "`t    Newer     `t`t    1.5 m`tplan.dwg`r`n"
            . "`t  *EXTRA File `t`t       1`textra.txt`r`n"
            . "`t  New Dir          1`tC:\src\sub\`r`n"
            . "`t    New File  `t`t       1`tb.txt`r`n"
            . "`t*EXTRA Dir        -1`tD:\dst\old\`r`n"
            . "`t  *EXTRA File `t`t       3`told.txt`r`n"
            . "`r`n               Total    Copied   Skipped  Mismatch    FAILED    Extras`r`n"
            . "    Dirs :         3         1         1         0         0         1`r`n"
            . "   Files :         4         3         0         0         0         2`r`n"
        changes := SyncJobs.Changes(logText)
        text := ""
        for change in changes
            text .= change.Kind (change.Folder ? "/" : "") " " change.Path "|"
        eq("changes", text, "Copy C:\src\a.txt|Copy C:\src\plan.dwg|Delete C:\src\extra.txt|Copy/ C:\src\sub\|Copy C:\src\sub\b.txt|Delete/ D:\dst\old\|Delete D:\dst\old\old.txt|")
        eq("labels as robocopy wrote them", changes[2].Label "|" changes[6].Label, "Newer|*EXTRA Dir")
        limited := SyncJobs.Changes(logText, 2)
        eq("limit, total", limited.Length "|" limited.Total, "2|7")
        multi := "`t    New File  `t`t       6`tC:\Demo Sync\Server\Projects\Plan.docx`r`n"     ; /MT: no folder lines, full paths
            . "`t  *EXTRA File `t`t       6`tC:\Demo Sync\OneDrive\Projects\Old Notes.txt`r`n"
        text := ""
        for change in SyncJobs.Changes(multi)
            text .= change.Kind " " change.Path "|"
        eq("changes with /MT", text, "Copy C:\Demo Sync\Server\Projects\Plan.docx|Delete C:\Demo Sync\OneDrive\Projects\Old Notes.txt|")
        eq("no list", SyncJobs.Changes("").Length "|" SyncJobs.Changes("ERROR 53`tAccessing Source Directory \\srv\x\").Length, "0|0")
        ; Logs: UTF-16 ones (/UNILOG) by their mark, older ones (/LOG) as before
        temp := A_Temp "\ALTRun-readlog-test.log"
        try {
            try FileDelete(temp)
            FileAppend("Café 测试", temp, "UTF-16")
            eq("read log: UTF-16", SyncJobs.ReadLog(temp), "Café 测试")
            FileDelete(temp), FileAppend("Files : 1", temp, "CP0")
            eq("read log: older, no mark", SyncJobs.ReadLog(temp), "Files : 1")
            FileDelete(temp), FileAppend("", temp)
            eq("read log: empty", SyncJobs.ReadLog(temp), "")
        } finally {
            try FileDelete(temp)
        }
        rows := SyncPreview.Rows(changes, "C:\src", "D:\dst\")
        eq("rows: deletions first, relative", rows[1][2] " " rows[1][1] "|" rows[2][1] "|" rows[3][1] "|" rows[4][2] " " rows[4][1] "|" rows[7][1], "Delete extra.txt|old\|old\old.txt|Copy (new) a.txt|sub\b.txt")
        eq("rows: folders, why a file is copied", rows[2][2] "|" rows[6][2] "|" rows[5][2], "Delete folder|New folder|Copy (newer)")
        eq("rows: full paths, a delete in the destination", rows[1][4] "|" rows[2][4] "|" rows[4][4] "|" rows[6][4], "D:\dst\extra.txt|D:\dst\old\|C:\src\a.txt|C:\src\sub\")
        eq("rows: a label robocopy wrote in another language", SyncPreview.Action({Kind: "Copy", Folder: false, Label: "Neuer"}), "Copy (Neuer)")

        ; The summary line. With /MT robocopy's Dirs Copied is every folder and there are no New Dir lines (probed on Windows):
        ; folders to create come from the New Dir lines
        summary := SyncJobs.Summary(logText)
        eq("summary: copy and create", SyncPreview.Summary(summary, changes), "Would copy 3 of 4 files (0 B) and create 1 folders.")
        eq("summary: /MT, no folder lines", SyncPreview.Summary(summary, {NewDirs: 0}), "Would copy 3 of 4 files (0 B).")
        same := {Files: {Copied: 0, Total: 538, Extras: 0}, Dirs: {Copied: 91, Total: 91, Extras: 0}, Bytes: ""}
        eq("summary: the same, /MT counting every folder", SyncPreview.Summary(same, {NewDirs: 0}), "Nothing to do: the destination is up to date (538 files, 91 folders).")
        eq("summary: folders only", SyncPreview.Summary(same, {NewDirs: 2}), "Would create 2 folders; there are no files to copy.")
        same.Files.Extras := 1                                              ; robocopy's Extras also counts excluded files only in the destination, which it keeps
        eq("summary: only an excluded file in the destination (kept, not listed)", SyncPreview.Summary(same, {NewDirs: 0, DeleteFiles: 0}) "|" SyncPreview.Kept(same, {DeleteFiles: 0, DeleteDirs: 0})
            , "Nothing to do: the destination is up to date (538 files, 91 folders).|1")
        eq("summary: only deletions", SyncPreview.Summary(same, {NewDirs: 0, DeleteFiles: 1}) "|" SyncPreview.Kept(same, {DeleteFiles: 1, DeleteDirs: 0}), "No files to copy.|0")
        eq("changes: what to delete counted from the lines", changes.DeleteFiles "|" changes.DeleteDirs, "2|1")
        eq("summary: none", SyncPreview.Summary("", {}), I18n.T("Sync.Preview.NoSummary"))

        ; The preview window: the summary, the list, Run and Delete only when asked for; Enter closes it
        result := {Summary: SyncJobs.Summary(logText), Changes: changes, LogFile: ""}
        previewTask := Map("Name", "Projects", "Source", "C:\src", "Destination", "D:\dst", "Mode", "Mirror")
        g := SyncPreview.Show(previewTask, result, {Run: true, Confirm: true})
        try {
            eq("window: rows", SendMessage(0x1004, 0, 0, "SysListView321", g.Hwnd), 7)          ; LVM_GETITEMCOUNT
            eq("window: sync and delete, close focused", (ControlGetHwnd("Sync and Delete", g.Hwnd) ? 1 : 0) (ControlGetFocus(g.Hwnd) = ControlGetHwnd("Close", g.Hwnd) ? 1 : 0), "11")
            g.Move(, , 900, 600)                                            ; resizing keeps the buttons inside
            Sleep(100)                                                      ; the Size event comes as a message
            ControlGetPos(&bx, &by, &bw, &bh, "Close", g.Hwnd)
            WinGetClientPos(, , &cw, &ch, g.Hwnd)
            eq("window: resized, Close at the bottom right", (bx + bw <= cw && by + bh <= ch && by + bh > ch - 40) ? 1 : 0, 1)
        } finally {
            SyncPreview.Close(SyncJobs.Key("Projects"))
        }
        g := SyncPreview.Show(previewTask, result, {Run: false, Confirm: false})
        w := SyncPreview.Windows[SyncJobs.Key("Projects")]
        eq("window: preview from the editor offers no sync (nor stop), preview again", w.Sync.Enabled "|" w.Stop.Enabled "|" w.Preview.Enabled, "0|0|1")
        eq("window: title, path column takes the width", WinGetTitle(g.Hwnd) "|" (SendMessage(0x101D, 0, 0, w.List) > 400), "Projects - Folder Sync|1")
        widest := 0                                                         ; the Action column fits its longest text (in this language) with a little room, no more
        for text in SyncPreview.ActionTexts()
            widest := Max(widest, SendMessage(0x1057, 0, StrPtr(text), w.List))   ; LVM_GETSTRINGWIDTHW
        actionWidth := SendMessage(0x101D, 1, 0, w.List)
        eq("window: Action column fits " widest " px of text, is " actionWidth, (actionWidth >= widest + 12 && actionWidth <= widest + 60) ? 1 : 0, 1)

        ; One window per task: another task's preview leaves a waiting confirmation open, the same task's goes on in the same window
        otherTask := Map("Name", "Photos", "Source", "C:\photos", "Destination", "D:\photos", "Mode", "Update")
        try {
            other := SyncPreview.Show(otherTask, result, {Run: true, Confirm: false})
            eq("windows: two tasks", (WinExist("ahk_id " g.Hwnd) ? 1 : 0) (WinExist("ahk_id " other.Hwnd) ? 1 : 0) "|" SyncPreview.Windows.Count, "11|2")
            first := g.Hwnd
            g := SyncPreview.Show(previewTask, result, {Run: true, Confirm: true})
            eq("windows: the same task goes on in its window", (g.Hwnd = first) "|" SyncPreview.Windows.Count "|" SyncPreview.Windows[SyncJobs.Key("Projects")].Sync.Text, "1|2|Sync and Delete")
        } finally {
            SyncPreview.Close(SyncJobs.Key("Projects")), SyncPreview.Close(SyncJobs.Key("Photos"))
        }
        eq("windows: closed", SyncPreview.Windows.Count, 0)

        ; Only an excluded file in the destination (desktop.ini...): robocopy counts it as an extra but keeps it, so nothing to delete
        keptOnly := {Summary: {Files: {Copied: 0, Total: 538, Extras: 1}, Dirs: {Copied: 91, Total: 91, Extras: 0}, Bytes: ""}, Changes: SyncJobs.Changes(""), LogFile: ""}
        try {
            SyncPreview.Show(previewTask, keptOnly, {Run: true, Confirm: false})
            w := SyncPreview.Windows[SyncJobs.Key("Projects")]
            eq("window: an excluded extra isn't a deletion", w.Sync.Text "|" w.DetailColor "|" InStr(w.Detail.Value, "1 excluded files or folders"), "Sync Now|" Win.GrayText "|1")
        } finally {
            SyncPreview.Close(SyncJobs.Key("Projects"))
        }

        ; Run from an old preview: a mirror is previewed again (the destination may have changed), other modes aren't
        old := 1000000, fresh := old + SyncPreview.StaleMs - 1, late := old + SyncPreview.StaleMs + 1
        eq("stale: mirror", (SyncPreview.IsStale(previewTask, old, fresh) ? 1 : 0) (SyncPreview.IsStale(previewTask, old, late) ? 1 : 0), "01")
        eq("stale: update never", SyncPreview.IsStale(otherTask, old, late) ? 1 : 0, 0)
        purgingTask := otherTask.Clone(), purgingTask["Extra"] := "/MIR"
        eq("stale: /MIR in the other options", SyncPreview.IsStale(purgingTask, old, late) ? 1 : 0, 1)

        ; Sizes as robocopy writes them, and for people
        eq("size: bytes, units of 1024, not a size", SyncProgress.ParseSize(" 966803") "|" SyncProgress.ParseSize("400.0 m") "|" SyncProgress.ParseSize("1.5 g") "|" SyncProgress.ParseSize("12 k") "|" SyncProgress.ParseSize("New File"), "966803|419430400|1610612736|12288|")
        eq("size for people", SyncProgress.FormatSize(512) "|" SyncProgress.FormatSize(990003) "|" SyncProgress.FormatSize(1572864) "|" SyncProgress.FormatSize(41446522470), "512 B|966.8 KB|1.5 MB|38.6 GB")
        eq("changes with sizes", changes[1].Size "|" changes[2].Size "|" changes[4].Size, "1|1572864|")

        ; The log read while robocopy writes it: lines as they are complete, counts, errors
        progress := SyncProgress()
        part := "`t    New File  `t`t  402089`tC:\Demo Sync\Server\Plan.pdf`r`n`t    Newer     `t`t 1.0 m`tC:\Demo Sync\Server\Re"
        eq("progress: only complete lines", progress.Feed(part).Length "|" progress.CopyFiles "|" progress.CopyBytes, "1|1|402089")
        rest := "port.pdf`r`n`t  *EXTRA File `t`t       6`tC:\Demo Sync\OneDrive\Old.txt`r`n`t*EXTRA Dir        -1`tC:\Demo Sync\OneDrive\Old\`r`n"
            . "2026/11/03 10:00:00 ERROR 32 (0x00000020) Copying File C:\Demo Sync\Server\Open.dwg`r`n"
        kept := progress.Feed(rest)
        eq("progress: the rest of a line, deletions, errors", kept.Length "|" kept[1].Path "|" progress.CopyFiles "|" progress.CopyBytes "|" progress.DeleteFiles "|" progress.DeleteDirs "|" progress.Errors
            , "3|C:\Demo Sync\Server\Report.pdf|2|1450665|1|1|1")
        limited := SyncProgress("", 0, 2)
        limited.Feed(part rest, true)
        eq("progress: keeps the first changes, counts them all", limited.Changes.Length "|" limited.Total, "2|4")

        ; From the log file: only this run's part (after start), in UTF-16
        logFile := A_Temp "\ALTRun-progress-test.log"
        try {
            try FileDelete(logFile)
            FileAppend("Older run`r`n`t    New File  `t`t  1`tC:\x\old.txt`r`n", logFile, "UTF-16")
            start := FileGetSize(logFile)
            reader := SyncProgress(logFile, start)
            FileAppend("`t    New File  `t`t  2048`tC:\Demo Sync\Server\Café 测试.txt`r`n", logFile, "UTF-16-RAW")
            got := reader.Read()
            eq("progress from the log: after start only, Unicode", got.Length "|" (got.Length ? got[1].Path : "") "|" reader.CopyBytes, "1|C:\Demo Sync\Server\Café 测试.txt|2048")
            eq("progress from the log: nothing new", reader.Read().Length, 0)
        } finally {
            try FileDelete(logFile)
        }

        ; The summary's Bytes row
        withBytes := logText "   Bytes :  400.00 m  1.5 m         0         0         0     966803`r`n"
        bytes := SyncJobs.Summary(withBytes).Bytes
        eq("summary: bytes", IsObject(bytes) ? bytes.Total "|" bytes.Copied "|" bytes.Extras : "none", "419430400|1572864|966803")
        eq("summary: no bytes row", SyncJobs.Summary(logText).Bytes, "")

        ; The window through a task's phases: checking (Stop, the bar moving), then stopped
        fake := {Name: "Projects", Preview: true, Monitor: false, StartTick: A_TickCount - 65000, LogFile: "", Progress: SyncProgress()}
        wine := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
        try {
            g := SyncPreview.Open(previewTask, "Check", {Run: true, Confirm: true})
            w := SyncPreview.Windows[SyncJobs.Key("Projects")]
            eq("phases: checking", w.Phase "|" w.Stop.Enabled "|" w.Sync.Enabled "|" w.Preview.Enabled "|" w.List.GetCount(), "Check|1|0|0|0")
            barState := () => w.BarState (wine ? "" : SendMessage(0x411, 0, 0, w.Bar))    ; PBM_GETSTATE (Wine's bar has no states)
            eq("phases: stopped (the bar yellow)", SyncPreview.Finish(fake, "Stopped") "|" w.Phase "|" w.Stop.Enabled "|" w.Sync.Enabled "|" w.Status.Value "|" barState()
                , "1|Done|0|1|Stopped after 1:05.|Paused" (wine ? "" : 3))
            eq("phases: a finished window takes no more", SyncPreview.Finish(fake, 0), false)
            SyncPreview.Open(previewTask, "Check", {Run: true, Confirm: true})   ; Preview again after Stop: the bar moves (a paused bar's marquee stands still)
            eq("phases: checking again after stopped (the bar normal)", w.Phase "|" barState(), "Check|Moving" (wine ? "" : 1))
            SyncPreview.Show(previewTask, result, {Run: true, Confirm: false})
            eq("phases: a preview in the same window", (WinExist("ahk_id " g.Hwnd) ? 1 : 0) "|" w.Phase "|" w.Sync.Enabled "|" w.List.GetCount() "|" w.Bar.Visible "|" w.Bar.Value, "1|Preview|1|7|1|0")
            eq("phases: the columns (path, action, size)", w.List.GetText(1, 1) "|" w.List.GetText(1, 2) "|" w.List.GetText(2, 1) "|" w.List.GetText(2, 3), "extra.txt|Delete|old\|")
            SyncPreview.Open(previewTask, "Check", {Run: true, Confirm: true})
            eq("phases: failed (the bar red)", SyncPreview.Finish(fake, 16) "|" w.Phase "|" barState(), "1|Done|Error" (wine ? "" : 2))
            SyncPreview.Close(SyncJobs.Key("Projects"))
            g := SyncPreview.OpenTask(previewTask)                          ; from Preferences: waits for Preview or Sync Now
            w := SyncPreview.Windows[SyncJobs.Key("Projects")]
            eq("phases: ready", w.Phase "|" w.Preview.Enabled "|" w.Sync.Enabled "|" w.Stop.Enabled "|" w.List.GetCount() "|" (w.Status.Value = I18n.T("Sync.Window.Ready")) "|" w.Bar.Value
                , "Ready|1|1|0|0|1|0")
        } finally {
            SyncPreview.Close(SyncJobs.Key("Projects"))
        }
        eq("elapsed", SyncPreview.Elapsed(42000) "|" SyncPreview.Elapsed(725000) "|" SyncPreview.Elapsed(3723000), "0:42|12:05|1:02:03")

        ; The edit window: opens with the task, shows the command, OK returns the task as edited
        owner := Gui()
        seen := {Command: "", Error: "", Until: A_TickCount + 15000, Pages: 0, Height: 0}
        task := RoboSync.NewTask()
        task["Name"] := "Team", task["Source"] := "\\srv\team", task["Destination"] := "D:\Sync\Team"
        SetTimer(PressOk, -200)
        SetTimer(GiveUp, -15000)                                            ; still open then: closed, so the test fails instead of hanging the run
        edited := SyncEditor.Edit(owner, "Sync test", task, "", [])
        SetTimer(GiveUp, 0)
        eq("editor: command shown", (InStr(seen.Command, "robocopy \\srv\team D:\Sync\Team *.* /MIR") = 1) ? 1 : seen.Command seen.Error, 1)
        defaultLog := " /UNILOG+:" RoboSync.Quote(SyncJobs.LogDir "\Team_" FormatTime(, "yyyyMMdd") ".log")
        eq("editor: command with the log it runs with (the default one)", InStr(seen.Command, defaultLog) ? 1 : seen.Command, 1)
        eq("editor: OK returns the task", IsObject(edited) ? edited["Name"] "|" edited["Mode"] "|" edited["Destination"] : "cancelled", "Team|Mirror|D:\Sync\Team")
        eq("editor: two pages", seen.Pages, 2)
        ; 1366x768 at 125%: the taskbar (50 px) leaves 718 px, 574 at 96 DPI; 560 keeps some room (#692: ~850 px before the pages,
        ; 578 on Windows with the first two-page layout; Wine draws it smaller)
        TestRunner.True("editor: fits a 1366x768 screen at 125% (" seen.Height " px at " A_ScreenDPI " DPI)", seen.Height > 0 && seen.Height * 96 / A_ScreenDPI <= 560)
        owner.Destroy()
        ; Looks again until the window is shown: on a slow runner it isn't there yet when a single timer fires, and the run hung for 600 s (CI, 11-23)
        PressOk() {
            DetectHiddenWindows(false)
            hwnd := WinExist("Sync test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist())
            if !(hwnd && DllCall("IsWindowVisible", "Ptr", hwnd))
                return (A_TickCount < seen.Until) ? SetTimer(PressOk, -100) : ""
            try {
                WinGetPos(, , , &h, hwnd), seen.Height := h
                for ctrl in WinGetControlsHwnd(hwnd) {
                    if (WinGetClass(ctrl) = "Edit" && InStr(ControlGetText(ctrl), "robocopy ") = 1)
                        seen.Command := ControlGetText(ctrl)
                    if (WinGetClass(ctrl) = "SysTabControl32")
                        seen.Pages := SendMessage(0x1304, 0, 0, ctrl)       ; TCM_GETITEMCOUNT
                }
                ; WM_COMMAND BN_CLICKED from the button runs its Click event in one message. ControlClick posts a button-down and a
                ; button-up, and on CI the click was once lost right after the window came up (main e09245e: read, but OK never ran)
                ok := ControlGetHwnd("OK", hwnd)
                PostMessage(0x111, DllCall("GetDlgCtrlID", "Ptr", ok, "Int"), ok, hwnd)
            } catch as e {
                seen.Error := e.Message
                try WinClose(hwnd)
            }
        }
        GiveUp() {
            DetectHiddenWindows(true)
            if (hwnd := WinExist("Sync test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist())) {
                seen.Error := "(still open after 15 s)"
                GuiFromHwnd(hwnd).Destroy()
            }
        }

        ; The task as it runs: the default log when it has none, its own log as it is, a preview's own log
        own := RoboSync.NewTask(), own["Name"] := "A/B", own["LogFile"] := "D:\Logs\x.log", own["AppendLog"] := 0
        none := own.Clone(), none["LogFile"] := ""
        eq("as run: default log, appended", SyncJobs.AsRun(none)["LogFile"] "|" SyncJobs.AsRun(none)["AppendLog"], SyncJobs.LogDir "\A_B_{date}.log|1")
        eq("as run: own log kept, task unchanged", SyncJobs.AsRun(own)["LogFile"] "|" SyncJobs.AsRun(own)["AppendLog"] "|" none["LogFile"], "D:\Logs\x.log|0|")
        eq("as run: preview", SyncJobs.AsRun(own, true)["LogFile"] "|" SyncJobs.AsRun(own, true)["AppendLog"], SyncJobs.LogDir "\A_B_preview.log|0")

        ; Retries and File info: Wait and Folder info boxes in one column, after the longer label
        lg := Gui()
        try {
            lg.AddText("xm Section w80", "Retries")
            lg.AddEdit("x+8 ys-3 w70")
            waitLabel := lg.AddText("x+16 ys", "Wait (s)"), waitEdit := lg.AddEdit("x+6 ys-3 w70")
            threadsLabel := lg.AddText("x+16 ys", "Threads"), threadsEdit := lg.AddEdit("x+6 ys-3 w70")
            lg.AddText("xm y+12 Section w80", "File info")
            lg.AddEdit("x+8 ys-3 w70")
            dirLabel := lg.AddText("x+16 ys", "A much longer folder label"), dirEdit := lg.AddEdit("x+6 ys-3 w70")
            SyncEditor.AlignColumns(waitLabel, waitEdit, dirLabel, dirEdit, threadsLabel, threadsEdit)
            waitEdit.GetPos(&wx, , &ww), dirEdit.GetPos(&dx), dirLabel.GetPos(&lx, , &lw), threadsLabel.GetPos(&tx, , &tw), threadsEdit.GetPos(&ex)
            eq("align: one column after the longer label", (wx = dx) "|" (dx = lx + lw + 6), "1|1")
            eq("align: Threads follows Wait", (tx = wx + ww + 16) "|" (ex = tx + tw + 6), "1|1")
        } finally {
            lg.Destroy()
        }

        ; The editor's values -> the task
        task := RoboSync.NewTask()
        task["Name"] := "Old", task["Custom"] := "kept"
        values := Map("Name", "  Team  ", "Source", "\\srv\team\", "Destination", "D:\Sync\Team\", "Files", "", "Mode", 2, "Monitor", 2
            , "MonitorChanges", "3", "MonitorMinutes", "x", "ExcludeFiles", "~$*.*; *.tmp `;; Old File.bak", "ExcludeDirs", "Archive`n$Recycle.Bin"
            , "Retries", "2", "Wait", "", "Threads", "8", "Copy", "dat", "DirCopy", "DA", "LogFile", "", "AppendLog", 1, "Extra", " /NP ")
        edited := SyncEditor.Read(task, values)
        eq("read: text, trailing slashes, files", edited["Name"] "|" edited["Source"] "|" edited["Destination"] "|" edited["Files"], "Team|\\srv\team|D:\Sync\Team|*.*")
        eq("read: mode, monitor, numbers (not a number = default)", edited["Mode"] "|" edited["Monitor"] "|" edited["MonitorChanges"] "|" edited["MonitorMinutes"] "|" edited["Retries"] "|" edited["Wait"] "|" edited["Threads"], "Update|1|3|5|2|1|8")
        eq("read: patterns", RoboSync.JoinPatterns(edited["ExcludeFiles"]) "|" RoboSync.JoinPatterns(edited["ExcludeDirs"]), "~$*.*; *.tmp; Old File.bak|Archive; $Recycle.Bin")
        quoted := RoboSync.SplitPatterns('"~$*.*"; "Old Versions" `; ""`; "')
        eq("read: quotes typed around a pattern taken off", TextTools.JoinList(quoted, "|"), '~$*.*|Old Versions|"')
        quotedTask := RoboSync.NewTask(), quotedTask["Source"] := "C:\src", quotedTask["Destination"] := "D:\dst", quotedTask["ExcludeFiles"] := quoted, quotedTask["ExcludeDirs"] := []
        eq("read: quoted once in the command", InStr(RoboSync.Build(quotedTask).Args, '/XF ~$*.* "Old Versions"') ? 1 : RoboSync.Build(quotedTask).Args, 1)
        eq("read: other keys kept, original unchanged", edited["Custom"] "|" edited["Extra"] "|" task["Name"], "kept|/NP|Old")
        values["Mode"] := 1                                                 ; Mirror: keeping in sync is turned off
        eq("read: a mirror doesn't keep in sync", SyncEditor.Read(task, values)["Monitor"], 0)
        eq("mode names", RoboSync.ModeText("Mirror") "|" RoboSync.ModeText("Update") "|" RoboSync.ModeText("Copy") "|" RoboSync.ModeText("Top") "|" RoboSync.ModeText("x"), "Mirror|Update|Copy all|Top folder only|Copy all")
        eq("problem fields", SyncEditor.FieldOf("Nested") "|" SyncEditor.FieldOf("MirrorRoot") "|" SyncEditor.FieldOf("Threads"), "Source|Destination|Threads")
        eq("problem field pages", SyncEditor.PageOf("Source") "|" SyncEditor.PageOf("Mode") "|" SyncEditor.PageOf("Threads") "|" SyncEditor.PageOf("LogFile"), "1|1|2|2")

        ; The state (search results, the sync window when ready)
        eq("not run yet", SyncJobs.State("Team"), "")
        try {
            SyncJobs.Last[SyncJobs.Key("Team")] := {Code: 1, Ended: "20261102093000", Preview: false}
            eq("last run ok", SyncJobs.State("team"), "Last run 09:30: OK")
            SyncJobs.Last[SyncJobs.Key("Team")] := {Code: 16, Ended: "20261102093000", Preview: false}
            eq("last run failed", SyncJobs.State("Team"), "Last run 09:30: failed (16)")
            SyncJobs.Jobs[SyncJobs.Key("Team")] := {Name: "Team", Pid: 0, Handle: 0, Preview: false, Monitor: true, Started: "20261102100500", LogFile: "", OnDone: ""}
            eq("monitoring", SyncJobs.State("Team"), "Monitoring since 10:05")
        } finally {
            SyncJobs.Jobs.Clear(), SyncJobs.Last.Clear()
        }
    }

    ; The dialogs' folder menu: recent folders (Windows' "Recent items"), menu text
    static FolderMenu() {
        eq := (n, a, e) => TestRunner.Equal("FolderMenu." n, a, e)
        root := A_Temp "\ALTRun-test-recent"
        try DirDelete(root, true)
        DirCreate(root "\Recent"), DirCreate(root "\Projects\Tower"), DirCreate(root "\Docs")
        longPath := Buffer(2048)                                            ; A_Temp may be an 8.3 short path (C:\Users\RUNNER~1), while shortcuts read back long paths
        if DllCall("GetLongPathNameW", "Str", root, "Ptr", longPath, "UInt", 1024)
            root := StrGet(longPath)
        FileAppend("x", root "\Docs\report.pdf")
        FileCreateShortcut(root "\Projects\Tower", root "\Recent\Tower.lnk")
        FileSetTime("20260101000000", root "\Recent\Tower.lnk")
        FileCreateShortcut(root "\Docs\report.pdf", root "\Recent\report.pdf.lnk")    ; a file: its folder is taken
        FileSetTime("20260201000000", root "\Recent\report.pdf.lnk")
        FileCreateShortcut(root "\Docs", root "\Recent\Docs.lnk")                     ; the same folder as the previous one: listed once
        FileSetTime("20260115000000", root "\Recent\Docs.lnk")
        FileCreateShortcut(root "\Gone", root "\Recent\Gone.lnk")                     ; no longer exists
        FileSetTime("20260301000000", root "\Recent\Gone.lnk")
        FileAppend("not a shortcut", root "\Recent\Broken.lnk")                     ; a broken shortcut: skipped without an error
        FileSetTime("20260401000000", root "\Recent\Broken.lnk")
        folders := FileManagers.RecentFolders(10, root "\Recent")
        eq("count", folders.Length, 2)
        eq("newest first", folders.Length ? folders[1] : "", root "\Docs")
        eq("second", folders.Length > 1 ? folders[2] : "", root "\Projects\Tower")
        eq("limit", FileManagers.RecentFolders(1, root "\Recent").Length, 1)
        eq("zero", FileManagers.RecentFolders(0, root "\Recent").Length, 0)
        ; with the folders left in Total Commander (FolderHistory.Items, newest first): merged newest first, each folder once
        left := [{Path: "C:\Left1", Time: "20260210000000", Source: "Total Commander"}, {Path: root "\Docs\", Time: "20260120000000", Source: "Total Commander"}
            , {Path: "D:\Old", Time: "20251201000000", Source: "Total Commander"}]
        listed := ""
        for entry in FileManagers.RecentFolderList(10, left, root "\Recent")
            listed .= entry.Path "|" entry.Source ";"
        eq("with folders left", listed, "C:\Left1|Total Commander;" root "\Docs|;" root "\Projects\Tower|;D:\Old|Total Commander;")
        eq("with folders left: limit", FileManagers.RecentFolderList(2, left, root "\Recent").Length, 2)
        eq("only folders left", FileManagers.RecentFolderList(10, left, root "\Nothing").Length, 3)
        eq("default hotkey", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["MenuHotkey"], "^+g")
        eq("panel on by default", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["ShowPanel"], 1)
        area := {Left: 0, Top: 0, Right: 1920, Bottom: 1040}
        ; The panel: 60 px + 20 px a row (8 rows = 220 px), only the search box 40 px (#440: never over the dialog's buttons)
        panelAt := (x, y, h, wanted := 8, open := false) => (placed := QuickSwitchPanel.PanelLayout(x, y, 800, h, 800, wanted, 60, 20, 40, area, open), placed.X "," placed.Y "," placed.Rows)
        eq("panel below", panelAt(400, 200, 500), "400,700,8")
        eq("panel above", panelAt(100, 600, 400), "100,380,8")
        eq("panel kept on screen", panelAt(1500, 100, 500), "1120,600,8")
        eq("few items: 3 rows fit below", panelAt(100, 100, 800, 3), "100,900,3")
        eq("fewer rows below", panelAt(100, 100, 800), "100,900,4")
        eq("fewer rows above", panelAt(100, 150, 830), "100,10,4")
        eq("only the search box below", panelAt(100, 50, 930), "100,980,0")
        eq("only the search box above", panelAt(100, 50, 960), "100,10,0")
        eq("maximized: the search box at the top", panelAt(0, 0, 1040), "0,0,0")
        eq("maximized, caret in the panel: the list opens down", panelAt(0, 0, 1040, 8, true), "0,0,8")
        eq("search box below, caret in it: the list opens up", panelAt(100, 50, 930, 8, true), "100,820,8")
        ; #693: over the title bar only titleW wide, in its middle (both ends of the title bar stay free); elsewhere as wide as the dialog
        widthAt := (x, w, h, titleW, open := false) => (placed := QuickSwitchPanel.PanelLayout(x, 0, w, h, w, 8, 60, 20, 40, area, open, titleW), placed.X "," placed.Y "," placed.Rows "," placed.W)
        eq("maximized: the search box over the middle of the title bar", widthAt(0, 1920, 1040, 960), "480,0,0,960")
        eq("maximized, caret in the panel: the list as wide", widthAt(0, 1920, 1040, 960, true), "480,0,8,960")
        eq("tall dialog: the search box in the middle", widthAt(100, 800, 1040, 420), "290,0,0,420")
        eq("tall dialog at the right edge: the search box kept on screen", widthAt(1600, 600, 1040, 420), "1500,0,0,420")
        eq("title width never wider than the panel", widthAt(0, 600, 1040, 900), "0,0,0,600")
        eq("search box below: as wide as the dialog", widthAt(100, 800, 1000, 420), "100,1000,0,800")
        eq("rows below: as wide as the dialog", widthAt(100, 800, 500, 420), "100,500,8,800")
        eq("rows fit: the caret changes nothing", panelAt(100, 100, 800, 8, true), "100,900,4")
        ; #567: the dialog's frame in ALTRun's coordinates. Same scale: DWM's frame as it is; ALTRun at 150% and the dialog on a
        ; 100% monitor (Windows gives ALTRun 1.5 times the physical size): the 8 px border and the size scaled by 1.5
        frameOf := (window, physical, frame) => (r := QuickSwitchPanel.LogicalFrame(window, physical, frame), r.X "," r.Y "," r.W "," r.H)
        eq("frame, same scale", frameOf({X: 100, Y: 50, W: 816, H: 608}, {Left: 100, Top: 50, Right: 916, Bottom: 658}
            , {Left: 108, Top: 50, Right: 908, Bottom: 650}), "108,50,800,600")
        eq("frame, dialog on a monitor with a lower scale", frameOf({X: 3600, Y: 150, W: 1800, H: 1200}, {Left: 2400, Top: 100, Right: 3600, Bottom: 900}
            , {Left: 2408, Top: 100, Right: 3592, Bottom: 892}), "3612,150,1776,1188")
        eq("frame, no physical size", frameOf({X: 1, Y: 2, W: 3, H: 4}, {Left: 0, Top: 0, Right: 0, Bottom: 0}, {Left: 0, Top: 0, Right: 9, Bottom: 9}), "1,2,3,4")
        frameGui := Gui("+Resize", "ALTRun frame test")
        frameGui.Show("NA x120 y140 w400 h300")
        try {
            WinGetPos(&fx, &fy, &fw, &fh, "ahk_id " frameGui.Hwnd)
            real := QuickSwitchPanel._FrameRect(frameGui.Hwnd)
            ; one monitor, one scale: inside the window rectangle (the invisible border, if DWM gives one, is left out)
            eq("frame of a real window inside its rectangle", IsObject(real) && real.X >= fx && real.Y >= fy
                && real.X + real.W <= fx + fw && real.Y + real.H <= fy + fh && real.W > 0 && real.H > 0, true)
            physical := Win.PhysicalWindowRect(frameGui.Hwnd)
            if IsObject(physical)                                               ; Windows 10 1607+: the same as WinGetPos at one scale
                eq("physical rectangle at one scale", physical.Left "," physical.Top "," (physical.Right - physical.Left) "," (physical.Bottom - physical.Top)
                    , fx "," fy "," fw "," fh)
        } finally frameGui.Destroy()
        eq("folder name", QuickSwitchPanel.FolderName("D:\Projects\Tower A\"), "Tower A")
        eq("drive name", QuickSwitchPanel.FolderName("D:\"), "D:\")
        ; File dialogs: #32770 needs Explorer's file view; the main window of "System Information" (msinfo32) only has a plain list and doesn't count
        fileDialog := ["DUIViewWndClassName1", "DirectUIHWND1", "SHELLDLL_DefView1", "DirectUIHWND2", "ComboBoxEx321", "ComboBox1", "Edit1", "Button1", "Button2", "ToolbarWindow323"]
        oldDialog := ["ToolbarWindow321", "ComboBox1", "SHELLDLL_DefView1", "SysListView321", "Edit1", "Button1", "Button2"]
        msinfo := ["SysTreeView321", "SysListView321", "Static1", "Edit1", "Button1", "Button2", "Button3", "Button4"]
        eq("file dialog", FileDialogs.LooksLikeFileDialog("#32770", fileDialog), true)
        eq("old-style file dialog", FileDialogs.LooksLikeFileDialog("#32770", oldDialog), true)
        eq("msinfo32 main window", FileDialogs.LooksLikeFileDialog("#32770", msinfo), false)
        eq("other app with a plain list", FileDialogs.LooksLikeFileDialog("TMyOpenDialog", msinfo), true)
        eq("no controls: title", FileDialogs.LooksLikeFileDialog("Qt5QWindowIcon", [], "Open File") " " FileDialogs.LooksLikeFileDialog("Qt5QWindowIcon", [], "Writer"), "1 0")
        ; WPS Office's: no controls, no title (international) or a Chinese one; its message boxes are called "WPS Office", Print and Font are another class
        wps := (winClass, title, ownerClass) => FileDialogs.LooksLikeWpsDialog(winClass, title, ownerClass)
        eq("WPS: Open / Save As", wps("Qt5QWindowIcon", "", "OpusApp") wps("Qt5QWindowIcon", "另存为", "OpusApp") wps("Qt5QWindowIcon", "打开文件", "OpusApp"), "111")
        eq("WPS: other windows", wps("Qt5QWindowIcon", "WPS Office", "OpusApp") wps("Qt5QWindow", "Print", "OpusApp") wps("Qt5QWindow", "", "OpusApp") wps("Qt5QWindowIcon", "", ""), "0000")
        eq("WPS dialogs on by default", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["WpsDialogs"], 1)
        ; GIMP's: every window is the same class, told apart by GIMP's own titles
        gimp := (exe, title, winClass := "gdkWindowToplevel") => FileDialogs.LooksLikeGimpDialog(exe, winClass, title)
        eq("GIMP: open, save, export", gimp("gimp-3.2.exe", "Open Image") gimp("gimp-2.10.exe", "Save Image") gimp("gimp-3.exe", "Export Image") gimp("gimp-3.2.exe", "打开图像") gimp("gimp-3.2.exe", "匯出影像") gimp("gimp-3.2.exe", "画像の保存"), "111111")
        eq("GIMP: other windows", gimp("gimp-3.2.exe", "[Image] (imported)-1.0 (RGB color, 1 layer) 200x120 – GIMP") gimp("gimp-3.2.exe", "Export Image as PNG") gimp("gimp-3.2.exe", "") gimp("gimp-3.2.exe", "Image")
            gimp("inkscape.exe", "Open Image") gimp("gimp-3.2.exe", "Open Image", "#32770"), "000000")
        eq("GIMP dialogs on by default", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["GimpDialogs"], 1)
        ; PDF-XChange Editor's: every window it draws is the same class, told apart by the id UI Automation gives
        eq("PDF-XChange: windows it draws", PdfxDialog.LooksLike("PXCEditor.exe", "UIX:Window") PdfxDialog.LooksLike("PDFXEdit.exe", "UIX:Window") PdfxDialog.LooksLike("PXCEditor.exe", "#32770") PdfxDialog.LooksLike("notepad.exe", "UIX:Window"), "1100")
        eq("PDF-XChange: open, save, others", PdfxDialog.KindOf("OpenFilesDlg@") "," PdfxDialog.KindOf("SaveFileDlg@") "," PdfxDialog.KindOf("DlgAppPrefs@") PdfxDialog.KindOf("std:MsgBox@") PdfxDialog.KindOf(""), "open,save,")
        eq("PDF-XChange: another program's window", PdfxDialog.Is(A_ScriptHwnd) PdfxDialog.Kind(0), "0")
        eq("PDF-XChange: the folder its address bar shows", PdfxDialog.IsNameOf("System32", "C:\Windows\System32\") PdfxDialog.IsNameOf(DialogList.FileInfo("C:\").Name, "C:\")
            PdfxDialog.IsNameOf("Windows", "C:\Windows\System32") PdfxDialog.IsNameOf("", "C:\"), "1100")
        drive := DialogList.FileInfo("C:\").Name, crumbs := ["Home", "This PC", drive, "Windows", "System32"]
        eq("PDF-XChange: up in its address bar", PdfxDialog.PlaceOf("C:\Windows\System32\", crumbs) PdfxDialog.PlaceOf("C:\Windows", crumbs) PdfxDialog.PlaceOf("C:\", crumbs)
            PdfxDialog.PlaceOf("C:\System32", crumbs) PdfxDialog.PlaceOf("C:\Windows\Fonts", crumbs) PdfxDialog.PlaceOf("Z:\Windows", crumbs), "543000")
        eq("PDF-XChange: up in a network folder", PdfxDialog.PlaceOf("\\server\share\", ["Home", "Network", "server", "share", "Plans"]) PdfxDialog.PlaceOf("\\other\share", ["Home", "Network", "server", "share", "Plans"]) PdfxDialog.PlaceOf("C:\Windows", []), "400")
        eq("PDF-XChange dialogs on by default", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["PdfxDialogs"], 1)
        ; Blender's: one window for all of them, told by its title; the others are the same class
        blender := (title, exe := "blender.exe", winClass := "GHOST_WindowClass") => BlenderDialog.LooksLike(exe, winClass, title)
        eq("Blender: its file window", blender("Blender File View") blender("Blender文件视图") blender("Blender 檔案檢視") blender("Blenderファイルビュー"), "1111")
        eq("Blender: other windows", blender("Scene [C:\Docs\Scene.blend] — Blender 5.3.1") blender("Blender Preferences") blender("Preferences") blender("") blender("Blender File")
            blender("Blender File View", "other.exe") blender("Blender File View", , "#32770"), "0000000")
        eq("Blender: a folder, not a file name", BlenderDialog.IsFolder("C:\Docs\") BlenderDialog.IsFolder("\\server\share\") BlenderDialog.IsFolder("//server/share/") BlenderDialog.IsFolder("Scene.blend") BlenderDialog.IsFolder("") BlenderDialog.IsFolder("\Docs"), "111000")
        eq("Blender: another program's window", BlenderDialog.Is(A_ScriptHwnd) BlenderDialog.Is(0), "00")
        ; what Blender copies has no owner window; another program's text isn't taken for it
        kept := ClipboardData.Save(), A_Clipboard := "C:\Other", others := BlenderDialog.CopiedIt()
        DllCall("OpenClipboard", "Ptr", 0), DllCall("EmptyClipboard"), DllCall("CloseClipboard"), eq("Blender: its copies, not another program's", BlenderDialog.CopiedIt() others, "10"), ClipboardData.Write(kept)
        eq("Blender dialogs on by default", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["BlenderDialogs"], 1)
        eq("GTK: Enter only in an open dialog", (FileDialogs.IsGtkOpenTitle("Open Image") != 0) (FileDialogs.IsGtkOpenTitle("作为图层打开图像") != 0) (FileDialogs.IsGtkOpenTitle("Open File") != 0) (FileDialogs.IsGtkOpenTitle("Save Image") != 0) (FileDialogs.IsGtkOpenTitle("导出图像") != 0) (FileDialogs.IsGtkOpenTitle("") != 0), "111000")
        ; "Browse for Folder" (folder tree only): its own kind, never a file dialog (pressing Enter there means OK)
        newStyle := ["Static1", "SHBrowseForFolder ShellNameSpace Control1", "SysTreeView321", "Static2", "Edit1", "Button1", "Button2", "Button3"]
        classic := ["SysTreeView321", "Static1", "Static2", "Static3", "Edit1", "Button1", "Button2", "Button3"]
        eq("browse dialog: new style", FileDialogs.LooksLikeBrowseDialog("#32770", newStyle), true)
        eq("browse dialog: classic tree ID", FileDialogs.LooksLikeBrowseDialog("#32770", classic, 0x3741), true)
        eq("other dialog with a tree", FileDialogs.LooksLikeBrowseDialog("#32770", classic, 0x3F2), false)
        eq("browse dialog: other class", FileDialogs.LooksLikeBrowseDialog("TMyDialog", newStyle), false)
        eq("file dialog is not a browse dialog", FileDialogs.LooksLikeBrowseDialog("#32770", fileDialog), false)
        eq("browse dialog gone: not selected", FileDialogs.SelectInBrowseDialog("C:\Windows", 0x7FFFFFF0), false)   ; logged, no hint without a process
        eq("browse dialog is not a file dialog", FileDialogs.LooksLikeFileDialog("#32770", newStyle) FileDialogs.LooksLikeFileDialog("#32770", classic), "00")
        eq("browse dialogs on by default", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["BrowseDialogs"], 1)
        ; WinRAR / 7-Zip extract windows (#609): told apart by control IDs (trees read on Windows CI); only the destination box takes the folder
        c(hwnd, cls, id, parent) => {Hwnd: hwnd, Class: cls, Id: id, Parent: parent}
        sevenExtract := [c(11, "Static", 3401, 1), c(12, "ComboBox", 100, 1), c(13, "Edit", 1001, 12), c(14, "Button", 101, 1), c(15, "Edit", 130, 1)
            , c(16, "ComboBox", 102, 1), c(17, "ComboBox", 103, 1), c(18, "Edit", 120, 1), c(19, "Button", 1, 1), c(20, "Button", 2, 1)]
        sevenAdd := [c(11, "Static", 130, 1), c(12, "ComboBox", 100, 1), c(13, "Edit", 1001, 12), c(14, "Button", 101, 1), c(15, "ComboBox", 104, 1)
            , c(16, "ComboBox", 102, 1), c(17, "ComboBox", 103, 1), c(19, "Button", 1, 1)]
        sevenCopy := [c(11, "Static", 100, 1), c(12, "ComboBox", 101, 1), c(13, "Edit", 1001, 12), c(14, "Button", 102, 1), c(15, "Static", 103, 1), c(16, "Button", 1, 1)]
        rarExtract := [c(10, "#32770", 0, 1), c(11, "Static", 115, 10), c(12, "ComboBox", 101, 10), c(13, "Edit", 1001, 12), c(14, "SysTreeView32", 104, 10)
            , c(15, "Button", 102, 10), c(16, "Button", 1, 1), c(17, "Button", 2, 1), c(18, "SysTabControl32", 12320, 1)]
        rarMain := [c(11, "ReBarWindow32", 15, 1), c(12, "ComboBoxEx32", 16, 11), c(13, "ComboBox", 16, 12), c(14, "Edit", 16, 13), c(15, "SysListView32", 11, 1)]
        eq("extract: 7-Zip", FileDialogs.ExtractBoxIn("7zG.exe", 1, sevenExtract) " " FileDialogs.ExtractBoxIn("7zFM.exe", 1, sevenExtract), "12 12")
        eq("extract: 7-Zip Add to Archive is not one", FileDialogs.ExtractBoxIn("7zG.exe", 1, sevenAdd), 0)
        eq("extract: 7-Zip File Manager Copy, not in 7zG", FileDialogs.ExtractBoxIn("7zFM.exe", 1, sevenCopy) " " FileDialogs.ExtractBoxIn("7zG.exe", 1, sevenCopy), "12 0")
        eq("extract: WinRAR's General page", FileDialogs.ExtractBoxIn("WinRAR.exe", 1, rarExtract), 12)
        eq("extract: WinRAR's main window is not one", FileDialogs.ExtractBoxIn("WinRAR.exe", 1, rarMain), 0)
        eq("extract: other programs", FileDialogs.ExtractBoxIn("Other.exe", 1, sevenExtract) " " FileDialogs.ExtractBoxIn("7zG.exe", 1, rarExtract), "0 0")
        eq("extract windows are not file or browse dialogs", FileDialogs.LooksLikeFileDialog("#32770", ["Static1", "ComboBox1", "Edit1", "Button1", "SysTreeView321", "SysTabControl321"])
            FileDialogs.LooksLikeBrowseDialog("#32770", ["Static1", "ComboBox1", "Edit1", "SysTreeView321"], 104), "00")
        defaults := AppSettings.Defaults()["Extensions"]["QuickSwitch"]
        excluded := 0
        for window in defaults["ExcludeWindows"]
            excluded += (window = "ahk_exe 7zG.exe")
        eq("extract windows on by default, 7-Zip no longer excluded", defaults["ExtractDialogs"] " " excluded, "1 0")
        ; How the folder goes in: the file name box when there is one; Alt+D (address bar) only in system dialogs;
        ; dialogs that programs draw themselves get the path typed into the focused box, no Alt+D
        eq("jump: file name box", FileDialogs.JumpMethod("#32770", true) " " FileDialogs.JumpMethod("TMyOpenDialog", true), "edit edit")
        eq("jump: system dialog with OK, as messages", FileDialogs.JumpMethod("#32770", true, true) " " FileDialogs.JumpMethod("TMyOpenDialog", true, true), "message edit")
        eq("jump: system dialog without the box", FileDialogs.JumpMethod("#32770", false), "address")
        eq("jump: drawn dialogs", FileDialogs.JumpMethod("Qt5QWindowIcon", false) " " FileDialogs.JumpMethod("SunAwtDialog", false) " " FileDialogs.JumpMethod("gdkWindowToplevel", false), "type type gtk")   ; GTK, whichever program: Enter there could save
        ; Directory Opus: "dopusrt /info <file>,paths" output -> tabs; the jump uses the source tab of the lister
        xml := '<?xml version="1.0"?>`n<results command="paths" result="1">`n'
            . '  <path active_lister="1" active_tab="1" tab_state="2" side="1" lister="0x70e2a" tab="0x50e1a" display_path="C:\Program Files">C:\Program Files</path>`n'
            . '  <path active_lister="1" active_tab="2" tab_state="1" side="2" lister="0x70e2a" tab="0xf0f30">D:\R&amp;D &lt;2026&gt;</path>`n'
            . '  <path active_lister="1" active_tab="0" tab_state="0" side="1" lister="0x70e2a" tab="0x1">E:\Background tab</path>`n'
            . '  <path active_lister="0" active_tab="1" tab_state="1" side="1" lister="0x9a0b4" tab="0x2">F:\Second lister</path>`n</results>'
        tabs := FileManagers.ParseDOpusPaths(xml)
        eq("opus tabs", tabs.Length, 4)
        eq("opus tab fields", tabs[1].Path "|" tabs[1].Lister "|" tabs[1].State "|" tabs[1].ActiveLister, "C:\Program Files|" 0x70e2a "|2|1")
        eq("opus entities", tabs[2].Path, "D:\R&D <2026>")
        eq("opus: active lister's source tab", FileManagers.PickDOpusFolder(tabs), "D:\R&D <2026>")
        eq("opus: a given lister", FileManagers.PickDOpusFolder(tabs, 0x9a0b4), "F:\Second lister")
        eq("opus: unknown lister -> active", FileManagers.PickDOpusFolder(tabs, 0x1234), "D:\R&D <2026>")
        eq("opus: nothing", FileManagers.PickDOpusFolder(FileManagers.ParseDOpusPaths("")), "")
        eq("opus not running: no tabs, no dopusrt", WinExist("ahk_class dopus.lister") ? "skip" : FileManagers.DOpusTabs().Length, WinExist("ahk_class dopus.lister") ? "skip" : 0)
        eq("file manager windows", FileManagers.IsFileManager(0), false)
        eq("transient windows while switching", QuickSwitch.IsTransientWindow("Shell_TrayWnd") QuickSwitch.IsTransientWindow("XamlExplorerHostIslandWindow"), "11")
        eq("not transient", QuickSwitch.IsTransientWindow("TTOTAL_CMD") QuickSwitch.IsTransientWindow("#32770"), "00")
        ; Windows 11's Alt+Tab window is already hidden when its foreground event is handled: still read its class, and pass over it
        passing := Gui()
        eq("class of a hidden window", QuickSwitch.ClassOf(passing.Hwnd), "AutoHotkeyGUI")
        eq("a hidden window in front is passing", QuickSwitch.IsPassingWindow(passing.Hwnd, "AutoHotkeyGUI"), true)
        passing.Show("NA w100 h50")
        eq("a shown window is not", QuickSwitch.IsPassingWindow(passing.Hwnd, "AutoHotkeyGUI"), false)
        gone := passing.Hwnd
        passing.Destroy()
        eq("a window gone is passing", QuickSwitch.ClassOf(gone) "|" QuickSwitch.IsPassingWindow(gone, ""), "|1")
        ; A dialog can be in front before it is shown: it still counts as a possible dialog (polling goes on until it shows)
        savedOptions := QuickSwitch.Options
        QuickSwitch.Options := AppSettings.Extension("QuickSwitch")
        GroupAdd("ALTRunDialogs", "QuickSwitch hidden dialog probe")
        otherWindow := Gui(, "QuickSwitch other window"), otherWindow.Show("w200 h100")
        hiddenDialog := Gui(, "QuickSwitch hidden dialog probe"), hiddenDialog.Show("Hide w200 h100")
        DllCall("SetForegroundWindow", "Ptr", hiddenDialog.Hwnd), Sleep(200)
        DetectHiddenWindows(false)
        if (DllCall("GetForegroundWindow", "Ptr") = hiddenDialog.Hwnd) {
            eq("hidden dialog in front: not seen by default", WinActive("ahk_group ALTRunDialogs") != 0, false)
            eq("hidden dialog in front: may be a dialog", QuickSwitch._MayBeDialog(), true)
            eq("hidden windows setting restored", A_DetectHiddenWindows, false)
        }
        WinActivate("ahk_id " otherWindow.Hwnd), Sleep(200)
        eq("other window in front: not a dialog", QuickSwitch._MayBeDialog(), false)
        ; The log's line about a window that comes to the front: after the first minute only when it has to do with a dialog or a file manager.
        ; A dialog that isn't recognized as a file dialog stays: that is what a report is about
        lines := [], savedLog := [Logger.TraceUntil, QuickSwitch._fromManager, QuickSwitch._loggedForeground, Logger.GetOwnPropDesc("Debug")]
        Logger.DefineProp("Debug", {Call: (self, line) => lines.Push(line)})
        logged(minute, className, isDialog := 0, fromManager := false, hwnd := 0) {
            Logger.TraceUntil := A_TickCount + (minute = "first" ? 60000 : -1), QuickSwitch._fromManager := fromManager, lines.Length := 0
            QuickSwitch._LogForeground(hwnd ? hwnd : otherWindow.Hwnd, className, isDialog)
            return lines.Length && InStr(lines[1], "QuickSwitch: in front 0x") ? 1 : 0
        }
        try {
            eq("log: any window in the first minute", logged("first", "AutoHotkeyGUI"), 1), eq("log: not later", logged("later", "AutoHotkeyGUI"), 0)
            eq("log: a file dialog", logged("later", "AutoHotkeyGUI", 1), 1), eq("log: after a file manager", logged("later", "AutoHotkeyGUI", 0, true), 1)
            eq("log: a dialog that isn't a file dialog", logged("later", "#32770"), 1)
            hiddenDialog.Show("NA"), eq("log: a window of the dialog list", logged("later", "AutoHotkeyGUI", 0, false, hiddenDialog.Hwnd), 1)
            savedKind := FileManagers.GetOwnPropDesc("IsFileManager"), FileManagers.DefineProp("IsFileManager", {Call: (self, hwnd) => hwnd = otherWindow.Hwnd})
            try eq("log: a file manager itself", logged("later", "TTOTAL_CMD"), 1)
            finally FileManagers.DefineProp("IsFileManager", savedKind)
        } finally Logger.TraceUntil := savedLog[1], QuickSwitch._fromManager := savedLog[2], QuickSwitch._loggedForeground := savedLog[3], Logger.DefineProp("Debug", savedLog[4])
        hiddenDialog.Destroy(), otherWindow.Destroy()
        QuickSwitch.Options := savedOptions
        ; Dragging another window than the dialog: nothing to follow
        savedDrag := [QuickSwitch._placeTimer, QuickSwitchPanel._panelFor]
        QuickSwitch._placeTimer := () => 0, QuickSwitchPanel._panelFor := 0x1234
        QuickSwitch._OnEvent(0, 0xA, 0x5678, 0, 0, 0, 0)
        eq("drag: another window", QuickSwitch._dragHook, 0)
        ; The 32-bit arguments are read from their low half: on the stack the high half is left as it was (12-17: idChild never 0)
        places := {Count: 0}
        QuickSwitch._placeTimer := () => places.Count++
        QuickSwitch._OnEvent(0, 0x7FFF00000000800B, 0x1234, 0x7FFF00000000, 0x7FFF00000000, 0, 0), Sleep(30)   ; LOCATIONCHANGE, OBJID_WINDOW
        QuickSwitch._OnEvent(0, 0x800B, 0x1234, 0x7FFFFFFFFFFFFFF7, 0, 0, 0), Sleep(30)   ; OBJID_CURSOR (-9): not the dialog
        eq("event arguments: 32 bits", places.Count, 1)
        QuickSwitch._placeTimer := savedDrag[1], QuickSwitchPanel._panelFor := savedDrag[2]
        ; A burst of window events (a dialog creating its controls) is checked CheckDelayMs after its first event: later ones don't put it off
        savedBurst := [QuickSwitch._checkTimer, QuickSwitch.CheckDelayMs, QuickSwitch._checkDueSince, QuickSwitch._eventAt]
        burst := {Count: 0}
        QuickSwitch._checkTimer := () => (burst.Count++, QuickSwitch._checkDueSince := 0), QuickSwitch.CheckDelayMs := 100, QuickSwitch._checkDueSince := 0
        try {
            ; The log's time starts with an event that leads to a check, not with one of the caret (OBJID_CARET, -8) or a part of a control
            QuickSwitch._eventAt := 0
            QuickSwitch._OnEvent(0, 0x8002, 0x5678, -8, 0, 0, A_TickCount), QuickSwitch._OnEvent(0, 0x8002, 0x5678, 0, 1, 0, A_TickCount)
            eq("event time: not from the caret", QuickSwitch._eventAt, 0)
            QuickSwitch._NoteEvent(A_TickCount - 40), first := QuickSwitch._eventAt, lag := QuickSwitch._eventLag, Sleep(20), QuickSwitch._NoteEvent(A_TickCount)
            eq("event time: the first one", (first > 0) " " (QuickSwitch._eventAt = first) " " (lag >= 40 && lag < 1000), "1 1 1")
            QuickSwitch._OnEvent(0, 0x8002, 0x5678, 0, 0, 0, A_TickCount), Sleep(60)   ; EVENT_OBJECT_SHOW
            QuickSwitch._OnEvent(0, 0x8002, 0x5679, 0, 0, 0, A_TickCount), Sleep(70)
            eq("burst: checked after the first event, not put off", burst.Count, 1)
            Sleep(100)
            eq("burst: checked once", burst.Count, 1)
        } finally {
            SetTimer(QuickSwitch._checkTimer, 0)
            QuickSwitch._checkTimer := savedBurst[1], QuickSwitch.CheckDelayMs := savedBurst[2], QuickSwitch._checkDueSince := savedBurst[3], QuickSwitch._eventAt := savedBurst[4]
        }
        ; An error in the event callback goes into the log (3 times at most), not into an error dialog: the dialog in front would be the
        ; next event (12-17: dozens of dialogs)
        savedFailing := [QuickSwitch._cameToFront, QuickSwitch._eventErrors, Logger.Recent, QuickSwitch._eventAt, QuickSwitch._checkTimer]
        QuickSwitch._cameToFront := "", QuickSwitch._eventErrors := 0, Logger.Recent := [], QuickSwitch._checkTimer := () => 0
        try {
            thrown := false
            try
                Loop 5
                    QuickSwitch._OnEvent(0, 0x3, 0x5678, 0, 0, 0, A_TickCount)   ; EVENT_SYSTEM_FOREGROUND: "".Length fails
            catch
                thrown := true
            warned := 0
            for line in Logger.Recent
                warned += InStr(line, "[WRN] QuickSwitch: window event failed: ") ? 1 : 0
            eq("event error: caught, logged 3 times", thrown " " warned, "0 3")
        } finally {
            QuickSwitch._cameToFront := savedFailing[1], QuickSwitch._eventErrors := savedFailing[2], Logger.Recent := savedFailing[3]
            QuickSwitch._eventAt := savedFailing[4], QuickSwitch._checkTimer := savedFailing[5]
        }
        ; While a file dialog is open, a window in front that no check has seen (its foreground event didn't come) is checked, once;
        ; when the dialog is closed the comparing stops
        savedForeground := [QuickSwitch._checkTimer, QuickSwitch._foregroundTimer, QuickSwitch._openDialog, QuickSwitch._checkedForeground]
        checks := {Count: 0}
        QuickSwitch._checkTimer := () => checks.Count++, QuickSwitch._foregroundTimer := () => 0
        try {
            openDialog := Gui(, "QuickSwitch open dialog"), openDialog.Show("w200 h100 x100 y100")
            WinActivate("ahk_id " openDialog.Hwnd), WinWaitActive("ahk_id " openDialog.Hwnd, , 2)
            QuickSwitch._openDialog := openDialog.Hwnd, QuickSwitch._checkedForeground := DllCall("GetForegroundWindow", "Ptr")
            QuickSwitch._CheckForeground(), Sleep(100)                          ; (the check runs from a timer)
            seen := checks.Count
            QuickSwitch._checkedForeground := 0                                 ; another window came to the front without an event
            QuickSwitch._CheckForeground(), Sleep(100), QuickSwitch._CheckForeground(), Sleep(100)
            unseen := checks.Count - seen
            openDialog.Destroy()
            QuickSwitch._CheckForeground()
            eq("foreground check: nothing when seen, once when unseen, stops when the dialog is closed", seen " " unseen " " QuickSwitch._openDialog, "0 1 0")
        } finally {
            QuickSwitch._checkTimer := savedForeground[1], QuickSwitch._foregroundTimer := savedForeground[2]
            QuickSwitch._openDialog := savedForeground[3], QuickSwitch._checkedForeground := savedForeground[4]
        }
        ; Foreground changes and a possible dialog's controls arrive as events, with no polling (Wine doesn't deliver WinEvents, so only checked on Windows)
        if !DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr") {
            saved := QuickSwitch._checkTimer
            counts := {Check: 0}
            QuickSwitch._checkTimer := () => (counts.Check++, QuickSwitch._checkDueSince := 0)   ; as _Check: the next events set a check again
            first := Gui("+AlwaysOnTop", "QuickSwitch event A"), first.Show("w200 h100 x100 y100")
            second := Gui("+AlwaysOnTop", "QuickSwitch event B"), second.Show("w200 h100 x400 y100")
            hook := QuickSwitch._HookEvent(0x3, 0x3)
            WinActivate("ahk_id " first.Hwnd), Sleep(300)
            WinActivate("ahk_id " second.Hwnd), Sleep(300)
            switched := counts.Check
            QuickSwitch._WatchWindow(first.Hwnd, "candidate")              ; a possible dialog: object events of its UI thread
            hooks := QuickSwitch._threadHooks.Length
            counts.Check := 0
            first.Add("Button", , "Late control"), Sleep(300)               ; a control created after the window came to the front
            shownLater := counts.Check
            QuickSwitch._WatchWindow(first.Hwnd, "dialog")                 ; recognized: only moving / resizing
            hooks .= " " QuickSwitch._threadHooks.Length
            counts.Check := 0
            first.Add("Button", , "Another control"), Sleep(300)
            shownAfter := counts.Check
            QuickSwitch._WatchWindow(first.Hwnd, "settle")                 ; another window just in front: its title only
            hooks .= " " QuickSwitch._threadHooks.Length
            counts.Check := 0
            first.Title := "QuickSwitch event A renamed", Sleep(300)
            renamed := counts.Check
            QuickSwitch._WatchWindow(first.Hwnd, "panel")                  ; the caret in the panel: the dialog's thread, its windows going
            hooks .= " " QuickSwitch._threadHooks.Length
            ; Dragging the dialog: its location changes move the panel along until the drag ends, no timer
            savedDrag := [QuickSwitch._placeTimer, QuickSwitchPanel._panelFor, QuickSwitch._dragTimer]
            places := {Count: 0}
            QuickSwitch._placeTimer := () => places.Count++, QuickSwitch._dragTimer := () => 0, QuickSwitchPanel._panelFor := first.Hwnd
            QuickSwitch._OnEvent(0, 0xA, first.Hwnd, 0, 0, 0, 0)
            dragHooked := QuickSwitch._dragHook != 0
            Loop 5
                WinMove(100 + A_Index * 20, 100, , , "ahk_id " first.Hwnd), Sleep(60)
            followed := places.Count
            QuickSwitch._OnEvent(0, 0xB, first.Hwnd, 0, 0, 0, 0), Sleep(100)
            afterEnd := places.Count
            WinMove(300, 100, , , "ahk_id " first.Hwnd), Sleep(200)
            dragUnhooked := QuickSwitch._dragHook = 0
            QuickSwitch._placeTimer := savedDrag[1], QuickSwitchPanel._panelFor := savedDrag[2], QuickSwitch._dragTimer := savedDrag[3]
            QuickSwitch._UnwatchWindow()
            DllCall("UnhookWinEvent", "Ptr", hook)
            first.Destroy(), second.Destroy()
            QuickSwitch._checkTimer := saved
            TestRunner.True("QuickSwitch.foreground events (" switched ")", hook && switched >= 2)
            eq("thread events hooked: candidate dialog settle panel", hooks, "2 1 1 1")
            TestRunner.True("QuickSwitch.a control shown later is checked (" shownLater ")", shownLater >= 1)
            eq("controls of a recognized dialog aren't watched", shownAfter, 0)
            TestRunner.True("QuickSwitch.settle: a title set later is checked (" renamed ")", renamed >= 1)
            TestRunner.True("QuickSwitch.drag: the panel follows the location changes (" followed ")", dragHooked && followed >= 3)
            eq("drag: unhooked when it ends, placed once more", dragUnhooked " " (afterEnd - followed >= 1) " " (places.Count = afterEnd), "1 1 1")
            ; The whole way: an Open dialog in another process gets the panel, no full checks poll while it is open (only the window in
            ; front is compared, see _CheckForeground), and the panel closes with it
            QuickSwitch.Options := AppSettings.Extension("QuickSwitch")
            GroupAdd("ALTRunDialogs", "ahk_class #32770")
            ; SettleMs (1.5 s) waited for twice below: shorter here, the same phases (3.6 s of the 17 s this test took on CI)
            savedSettle := QuickSwitch.SettleMs, QuickSwitch.SettleMs := 500
            try {
                QuickSwitch._StartWatching()
                helper := A_Temp "\ALTRunTestOpenDialog.ahk"
                try FileDelete(helper)
                FileAppend('#NoTrayIcon`nFileSelect(, A_WinDir, "Open")`n', helper, "UTF-8")
                Run('"' A_AhkPath '" "' helper '"', , , &dialogPid)
                waited := A_TickCount
                dialog := WinWait("Open ahk_class #32770 ahk_pid " dialogPid, , 30)   ; a busy runner has taken more than 10 s to show it
                waited := A_TickCount - waited, inFront := dialog && WinWaitActive("ahk_id " dialog, , 2)
                if (dialog && !inFront) {                                       ; (a new process's window may not get the front): as a user clicks it
                    FileAppend("NOTE QuickSwitch: the Open dialog of another process wasn't in front (in front: " ExtensionTests._WindowText(WinExist("A")) "), activated`n", "*")
                    try WinActivate("ahk_id " dialog)
                }
                panelShown := false
                Loop 50 {
                    if (panelShown := IsObject(QuickSwitchPanel._panel) && DllCall("IsWindowVisible", "Ptr", QuickSwitchPanel._panel.Hwnd))
                        break
                    Sleep(100)
                }
                Sleep(QuickSwitch.SettleMs + 300)
                pollingWhileOpen := QuickSwitch._polling, phaseWhileOpen := QuickSwitch._phase, comparedWhileOpen := QuickSwitch._openDialog = dialog
                if !(dialog && panelShown && comparedWhileOpen)                 ; what tells the causes apart (a failure seen once, #621)
                    FileAppend("NOTE QuickSwitch: Open dialog " ExtensionTests._WindowText(dialog) " found in " waited " ms (helper pid " dialogPid
                        . ", running " (ProcessExist(dialogPid) ? 1 : 0) "), in front at first " (inFront ? 1 : 0)
                        . "; compared " ExtensionTests._WindowText(QuickSwitch._openDialog) "; in front " ExtensionTests._WindowText(WinExist("A"))
                        . "; panel " (IsObject(QuickSwitchPanel._panel) ? Format("0x{:X} visible {}", QuickSwitchPanel._panel.Hwnd, DllCall("IsWindowVisible", "Ptr", QuickSwitchPanel._panel.Hwnd)) : "none") "`n", "*")
                dialogSeen := dialog
                if !dialog                                                      ; shown too late: closed all the same, not left open for the checks after
                    dialog := WinExist("ahk_class #32770 ahk_pid " dialogPid)
                if dialog
                    try WinClose("ahk_id " dialog)
                if ProcessWaitClose(dialogPid, 3)                               ; the PID: still running
                    try ProcessClose(dialogPid)
                Sleep(300)
                panelGone := !IsObject(QuickSwitchPanel._panel)
                Sleep(QuickSwitch.SettleMs + 300)                               ; the window in front afterwards: watched for its title only for SettleMs
                idleAfter := QuickSwitch._polling " " (QuickSwitch._phase = "settle") " " QuickSwitch._openDialog
                DllCall("UnhookWinEvent", "Ptr", QuickSwitch._foregroundHook), QuickSwitch._foregroundHook := 0
                QuickSwitch._UnwatchWindow()
                SetTimer(QuickSwitch._pollTimer, 0), SetTimer(QuickSwitch._checkTimer, 0), QuickSwitch._polling := false
                SetTimer(QuickSwitch._foregroundTimer, 0), QuickSwitch._openDialog := 0
                QuickSwitchPanel.HidePanel()
            } finally
                QuickSwitch.SettleMs := savedSettle
            if !dialogSeen                                                  ; the checks below need the dialog: one failure, not four
                TestRunner.True("QuickSwitch.another process's Open dialog shown within 30 s", false)
            else {
                TestRunner.True("QuickSwitch.panel below another process's Open dialog", panelShown)
                eq("no polling while the dialog is open, only the window in front compared", pollingWhileOpen " " phaseWhileOpen " " comparedWhileOpen, "0 dialog 1")
                eq("afterwards: no polling, not watched for longer than SettleMs, nothing compared", idleAfter, "0 0 0")
                TestRunner.True("QuickSwitch.panel closed with the dialog", panelGone)
            }
        }
        ; A real one: AutoHotkey's DirSelect is SHBrowseForFolder (option 4 = classic style). Detected, the folder is
        ; selected in its tree, and OK returns it
        target := A_WinDir "\System32"
        for options in [0, 4] {
            seen := {Detected: "", Selected: ""}, tries := 0
            probe() {
                if !(dlg := SearchKeys.InSystemDialog()) {
                    if (++tries < 50)
                        SetTimer(probe, -100)
                    return
                }
                seen.Detected := FileDialogs.IsBrowseWindow(dlg)
                seen.Selected := FileDialogs.SelectInBrowseDialog(target "\", dlg)
                Sleep(300)
                PostMessage(0x111, 1, 0, , "ahk_id " dlg)                   ; WM_COMMAND IDOK
                SetTimer(() => WinExist("ahk_id " dlg) && WinClose("ahk_id " dlg), -3000)   ; never left open
            }
            SetTimer(probe, -300)
            picked := DirSelect("C:\", options)
            eq("DirSelect " options ": detected", seen.Detected, true)
            eq("DirSelect " options ": selected", seen.Selected, true)
            eq("DirSelect " options ": OK returns it", StrLower(RTrim(picked, "\")), StrLower(target))
        }
        base := [{Path: "D:\Projects\Tower A", Tag: "TC"}, {Path: "C:\Docs", Tag: "Recent"}]
        filtered := QuickSwitchPanel.FilterFolders(base, "tower", ["D:\Projects\Tower A", "E:\Archive\Tower B"])
        eq("filter count", filtered.Length, 2)
        eq("filter keeps listed first", filtered[1].Tag, "TC")
        eq("filter adds found", filtered[2].Path "|" filtered[2].Tag, "E:\Archive\Tower B|" I18n.T("QuickSwitch.TagSearch"))
        eq("filter words", QuickSwitchPanel.FilterFolders(base, "proj tow", []).Length, 1)
        eq("filter empty", QuickSwitchPanel.FilterFolders(base, "", []).Length, 2)
        hint := QuickSwitchPanel.IndexHint(["D:\Projects", "E:\Archive\Plans"])
        eq("index hint text", hint.Text, I18n.T("QuickSwitch.NoMatchIndex", "Projects, Plans"))
        eq("index hint row", hint.HasOwnProp("Hint") "|" hint.Path "|" hint.Tag, "1||")
        eq("index hint many folders", InStr(QuickSwitchPanel.IndexHint(["C:\a", "C:\b", "C:\c", "C:\d", "C:\e"]).Text, "a, b, c, d, ...") > 0, true)
        eq("index hint no folders", QuickSwitchPanel.IndexHint([]).Text, I18n.T("QuickSwitch.NoMatchIndex", "-"))
        shown := QuickSwitchPanel._panelFolders, dialogWas := QuickSwitchPanel._panelFor, openWas := App.GetOwnPropDesc("OpenPreferences"), asked := ""
        try {
            QuickSwitchPanel._panelFolders := [hint], QuickSwitchPanel._panelFor := 1
            App.DefineProp("OpenPreferences", {Call: (this, page := "", tab := 0) => asked := page})
            QuickSwitchPanel._PanelJump(1)
        } finally
            App.DefineProp("OpenPreferences", openWas), QuickSwitchPanel._panelFolders := shown, QuickSwitchPanel._panelFor := dialogWas
        eq("index hint opens the page with the folders", asked, "Prefs.Page.FileIndex")
        withFile := QuickSwitchPanel.FilterFolders(base, "tower", [{Path: "E:\Tower", IsFolder: true}, {Path: "E:\Tower\plan.dwg", IsFolder: false}])
        eq("file entry", withFile[3].IsFile "|" withFile[3].Tag, "1|" I18n.T("QuickSwitch.TagFile"))
        eq("folder entry", withFile[2].IsFile, false)
        eq("restore file name", FileDialogs.ShouldRestoreName("Report 2026.docx"), true)
        eq("no restore empty", FileDialogs.ShouldRestoreName("  "), false)
        eq("no restore filter", FileDialogs.ShouldRestoreName("*.txt"), false)
        eq("no restore path", FileDialogs.ShouldRestoreName("C:\Docs\a.txt"), false)
        ; TC's path is asked for with WM_COPYDATA (another process imitates TC's reply), without touching the clipboard
        A_Clipboard := "clipboard before"
        Run('"' A_AhkPath '" "' A_ScriptDir '\Fixtures\FakeTotalCmd.ahk"', , , &fakePid)
        fakeHwnd := WinWait("ALTRun Fake Total Commander ahk_pid " fakePid, , 5)
        eq("tc source panel", FileManagers.TotalCmdFolder(fakeHwnd), "C:\Work\Current")
        eq("tc other panel", FileManagers.TotalCmdFolder(fakeHwnd, true), "\\server\share\Other")
        eq("tc active side", FileManagers.TotalCmdAsk(fakeHwnd, "A"), "L")
        eq("tc not a folder", FileManagers.TotalCmdAsk(fakeHwnd, "LP"), "ftp://example.com/pub/")
        eq("tc clipboard untouched", A_Clipboard, "clipboard before")
        ProcessClose(fakePid), ProcessWaitClose(fakePid, 5)
        eq("tc closed", FileManagers.TotalCmdFolder(fakeHwnd), "")
        closed := Gui(), closedHwnd := closed.Hwnd
        closed.Destroy()
        threw := false
        try FileDialogs.SetDialogPath(A_Temp "\", closedHwnd)               ; the dialog has closed: do nothing (don't type into another window)
        catch
            threw := true
        eq("closed dialog ignored", threw, false)
        ; A real Save As in another process: the jump goes in as messages (no keys), also while Alt is held as right after Alt+Tab; the name
        ; Save As suggested is put back, and OK then saves in the folder jumped to (Wine's dialogs differ, so only checked on Windows)
        if !DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr") {
            target := A_Temp "\ALTRun jump test"
            try DirDelete(target, true)
            DirCreate(target)
            target := TestRunner.LongPath(target)
            helper := A_Temp "\ALTRunTestSaveDialog.ahk", result := A_Temp "\ALTRunTestSaveDialog.txt"
            for held in ["Alt", "Ctrl"] {                                   ; Alt: AutoSwitch right after Alt+Tab; Ctrl: the Ctrl+G hotkey
                try FileDelete(helper)
                try FileDelete(result)
                try FileDelete(target "\Report 2026*")
                FileAppend('#NoTrayIcon`nFileAppend(FileSelect("S", A_WinDir "\\Report 2026.txt", "Save probe"), "' result '", "UTF-8")`n', helper, "UTF-8")
                Run('"' A_AhkPath '" "' helper '"', , , &dialogPid)
                dialog := WinWait("Save probe ahk_class #32770 ahk_pid " dialogPid, , 10)
                jumpMethod := dialog ? FileDialogs.DialogJumpMethod(dialog) : "", nameAfter := "no dialog", nameBefore := ""
                if dialog {
                    WinActivate("ahk_id " dialog), WinWaitActive("ahk_id " dialog, , 3), Sleep(300)
                    nameBefore := ControlGetText("Edit1", "ahk_id " dialog)    ; "Report 2026", or with ".txt" when extensions are shown
                    Send("{" held " down}")
                    try FileDialogs.SetDialogPath(target "\", dialog)
                    finally Send("{" held " up}")
                    Sleep(500)
                    shown := WinExist("ahk_id " dialog) ? FileDialogs.DialogFolder(dialog) : "the dialog closed"
                    nameAfter := WinExist("ahk_id " dialog) ? ControlGetText("Edit1", "ahk_id " dialog) : "the dialog closed"
                    DllCall("SendMessageTimeoutW", "Ptr", dialog, "UInt", 0x111, "Ptr", 1, "Ptr", 0, "UInt", 0x2, "UInt", 3000, "Ptr", 0)   ; OK
                }
                if ProcessWaitClose(dialogPid, 5)
                    try ProcessClose(dialogPid)
                saved := ""
                try saved := FileRead(result, "UTF-8")
                eq("message jump: a system Save As", jumpMethod, "message")
                eq("message jump (" held " held): the address bar shows the folder", dialog ? shown : "no dialog", target)
                eq("message jump (" held " held): suggested name put back", nameAfter, nameBefore)
                eq("message jump (" held " held): saved in the folder jumped to", RegExReplace(saved, "\.txt$"), target "\Report 2026")
                try FileDelete(A_WinDir "\Report 2026*")                    ; only if a jump went wrong and saved in the old folder
            }
            ; The address bar jump of AddressBarDialogs (WeCom, #600, takes a folder in the file name box + OK as the item chosen and
            ; sends it): the dialog goes to the folder and stays open, nothing is chosen. A folder picker stands in for a listed dialog; it
            ; can't copy WeCom (measured: with the message jump it goes to the folder too), the reporter checked WeCom by hand
            try FileDelete(helper)
            try FileDelete(result)
            FileAppend('#NoTrayIcon`nFileAppend("[" FileSelect("D", A_WinDir, "ALTRun pick probe") "]", "' result '", "UTF-8")`n', helper, "UTF-8")
            Run('"' A_AhkPath '" "' helper '"', , , &dialogPid)
            dialog := WinWait("ALTRun pick probe ahk_class #32770 ahk_pid " dialogPid, , 10)
            hadAddressBar := QuickSwitch._hasAddressBar
            GroupAdd("ALTRunAddressBarDialogs", "ALTRun pick probe ahk_class #32770"), QuickSwitch._hasAddressBar := true
            jumpMethod := "", open := "no dialog", shown := "", typed := "", last := "", jumpOrder := "", firstTyped := "", filled := "", fileBoxIsBar := ""
            presses := 0, lostEnter := "", focusLeft := ""
            first := target "\One", second := target "\Two"
            DirCreate(first), DirCreate(second)
            try {
                if dialog {
                    jumpMethod := FileDialogs.DialogJumpMethod(dialog)
                    WinActivate("ahk_id " dialog), WinWaitActive("ahk_id " dialog, , 3), Sleep(300)
                    activeBefore := "active"
                    if !WinActive("ahk_id " dialog) {
                        activeBefore := "not active (in front: none)"
                        try activeBefore := "not active (in front: " WinGetClass("A") " of " WinGetProcessName("A") ")"
                    }
                    jumped := FileDialogs.SetDialogPath(target "\", dialog)
                    typed := FileDialogs.LastTyped, filled := FileDialogs.LastFilled
                    try fileBoxIsBar := FileDialogs.IsAddressBar(ControlGetHwnd("Edit1", "ahk_id " dialog))
                    Sleep(800)
                    ; for the CI investigation (twice on Windows CI, 2026-11-30 and 12-01, the dialog still showed C:\Windows here; the later
                    ; jumps went): which box Alt+D left the focus in and got the folder, where the focus is now, and every edit box's text
                    ; (the address bar's shows whether it still holds the folder, i.e. Enter didn't reach it)
                    focusNow := 0
                    try focusNow := ControlGetFocus("ahk_id " dialog)
                    edits := ""
                    try for hwnd in WinGetControlsHwnd("ahk_id " dialog)
                        if (QuickSwitch.ClassOf(hwnd) = "Edit")
                            edits .= " | " FileDialogs.ControlInfo(hwnd) ": [" ControlGetText(hwnd) "]"
                    FileAppend("INFO FolderMenu address bar jump: dialog " activeBefore " before, jump returned [" jumped "], filled ["
                        . FileDialogs.LastFilled "], focus now [" FileDialogs.ControlInfo(focusNow) "], shows ["
                        . (WinExist("ahk_id " dialog) ? FileDialogs.DialogFolder(dialog) : "closed") "] after 800 ms; edit boxes" edits "`n", "*")
                    open := WinExist("ahk_id " dialog) ? "open" : "closed"
                    shown := (open = "open") ? FileDialogs.DialogFolder(dialog) : ""
                    ; a second jump (a timer, like a second click in the panel) is due while the first one waits after Alt+D. Without
                    ; Critical it started there (measured: the timer at +31 ms, the second jump done at +109 ms, the first only at
                    ; +140 ms, the rest of it typed into the file list); now it waits until the first jump is done
                    if (open = "open") {
                        SetTimer(() => (jumpOrder .= "second ", FileDialogs.SetDialogPath(second "\", dialog)), -30)
                        FileDialogs.SetDialogPath(first "\", dialog)
                        jumpOrder .= "first-done "
                        firstTyped := FileDialogs.LastTyped
                        Sleep(1000)
                        last := WinExist("ahk_id " dialog) ? FileDialogs.DialogFolder(dialog) : "the dialog closed"
                        ; the first Enter lost: pressed once more; not when the focus has left the address bar meanwhile
                        pressEnter := FileDialogs.GetOwnPropDesc("_PressEnter")
                        try {
                            FileDialogs.DefineProp("_PressEnter", {Call: (*) => ++presses > 1 && SendInput("{Enter}")})
                            FileDialogs.SetDialogPath(first "\", dialog)
                            lostEnter := presses " presses, " (WinExist("ahk_id " dialog) ? FileDialogs.DialogFolder(dialog) : "the dialog closed")
                            presses := 0
                            FileDialogs.DefineProp("_PressEnter", {Call: (*) => (++presses, ControlFocus("Edit1", "ahk_id " dialog))})
                            FileDialogs.SetDialogPath(second "\", dialog)
                            focusLeft := presses " presses, " (WinExist("ahk_id " dialog) ? FileDialogs.DialogFolder(dialog) : "the dialog closed")
                        } finally
                            FileDialogs.DefineProp("_PressEnter", pressEnter)
                    }
                    if (open = "open")
                        DllCall("SendMessageTimeoutW", "Ptr", dialog, "UInt", 0x111, "Ptr", 2, "Ptr", 0, "UInt", 0x2, "UInt", 3000, "Ptr", 0)   ; Cancel
                }
            } finally
                QuickSwitch._hasAddressBar := hadAddressBar
            if ProcessWaitClose(dialogPid, 5)
                try ProcessClose(dialogPid)
            chosen := ""
            try chosen := FileRead(result, "UTF-8")
            eq("address bar jump: listed dialog", jumpMethod, "address")
            eq("address bar jump: the dialog stays open", open, "open")
            eq("address bar jump: the dialog shows the folder", shown, target)
            eq("address bar jump: the folder is put in, not typed", typed, false)
            eq("address bar jump: into the address bar (waits for Alt+D)", RegExReplace(filled, "^Edit\d+"), " in ComboBox < ComboBoxEx32")
            eq("address bar jump: the file name box isn't the address bar", fileBoxIsBar, false)
            ; (a dialog slow to answer: the second one may go first, and the first one isn't made then, see SecondJumpWins)
            eq("address bar jump: a second jump waits for the first", InStr("|first-done second|second first-done|", "|" Trim(jumpOrder) "|") > 0, true)
            eq("address bar jump: the first one isn't typed either", firstTyped, false)
            eq("address bar jump: the dialog ends in the second folder", last, second)
            eq("address bar jump: an Enter that did nothing is pressed again", lostEnter, "2 presses, " first)
            eq("address bar jump: not once the focus has left the address bar", focusLeft, "1 presses, " first)
            eq("address bar jump: nothing chosen after Cancel", chosen, "[]")
            try DirDelete(target, true)
            try FileDelete(helper)
            try FileDelete(result)
        }
        QuickSwitchPanel._BuildPanel(A_ScriptHwnd)                              ; really build the panel once (a wrong Gui option would throw here)
        TestRunner.True("FolderMenu.panel built", IsObject(QuickSwitchPanel._panel) && IsObject(QuickSwitchPanel._panelList))
        QuickSwitchPanel._ShowFolders([])                                       ; nothing open (no TC / Explorer, no recent folders)
        eq("empty panel: no horizontal scrollbar", ControlGetStyle(QuickSwitchPanel._panelList) & 0x100000, 0)   ; WS_HSCROLL
        eq("empty panel: columns fit", QuickSwitchPanel.ColumnsWidth(QuickSwitchPanel._panelList) <= QuickSwitchPanel.ClientWidth(QuickSwitchPanel._panelList), true)
        QuickSwitchPanel._ShowFolders(base)
        eq("panel rows", QuickSwitchPanel._panelList.GetCount(), 2)
        eq("panel: no horizontal scrollbar", ControlGetStyle(QuickSwitchPanel._panelList) & 0x100000, 0)
        eq("panel name column", QuickSwitchPanel._panelList.GetText(1, 1), "Tower A")
        QuickSwitchPanel._panelSearch.Value := "docs"
        QuickSwitchPanel._panelBase := base
        QuickSwitchPanel._SearchPanel()
        eq("panel search filters", QuickSwitchPanel._panelList.GetText(1, 2), "C:\Docs")
        QuickSwitchPanel._SizeList(0)
        eq("only the search box: list hidden", QuickSwitchPanel._panelList.Visible "|" QuickSwitchPanel._panelLine.Visible, "0|0")
        QuickSwitchPanel._SizeList(3)
        QuickSwitchPanel._panelList.GetPos(, , , &listH)
        eq("three rows: list shown", QuickSwitchPanel._panelList.Visible "|" QuickSwitchPanel._panelLine.Visible "|" listH, "1|1|" QuickSwitchPanel.ListHeight(3))
        built := QuickSwitchPanel._FrameRect(A_ScriptHwnd)
        eq("resize before", QuickSwitchPanel._panelWidth, IsObject(built) ? QuickSwitchPanel._PanelWidthAt(built) : QuickSwitchPanel.PanelWidthFor(600))
        QuickSwitchPanel._ResizePanel(QuickSwitchPanel._PanelWidthAt({X: 0, Y: 0, W: 900, H: 500}))   ; the dialog gets wider: the panel follows
        QuickSwitchPanel._panelList.GetPos(, , &listW)
        eq("resize width", QuickSwitchPanel._panelWidth "|" listW, "900|900")
        area := Win.WorkAreaAt(0, 0), areaW := area.Right - area.Left
        QuickSwitchPanel._ResizePanel(QuickSwitchPanel._PanelWidthAt({X: 0, Y: 0, W: areaW + 500, H: 500}))   ; wider than the screen: as wide as the work area
        eq("resize to the work area", QuickSwitchPanel._panelWidth, areaW)
        eq("key other window", QuickSwitch._OnKeyDown(0x28, 0, 0x100, A_ScriptHwnd), "")
        eq("key down handled", QuickSwitch._OnKeyDown(0x28, 0, 0x100, QuickSwitchPanel._panelSearch.Hwnd), 0)
        eq("ime key passes", QuickSwitch._OnKeyDown(0xE5, 0, 0x100, QuickSwitchPanel._panelSearch.Hwnd), "")   ; the IME is composing: not intercepted
        ; Alt+↓ (WM_SYSKEYDOWN) or F4 in the search box opens the ☆ menu, as for a drop-down list; other Alt keys and ↓ alone don't
        opened := {Count: 0}, savedShow := QuickSwitchFavorites.GetOwnPropDesc("ShowFavoritesMenu")
        QuickSwitchFavorites.DefineProp("ShowFavoritesMenu", {Call: (*) => opened.Count++})
        try {
            search := QuickSwitchPanel._panelSearch.Hwnd
            eq("Alt+Down opens the menu", QuickSwitch._OnKeyDown(0x28, 0, 0x104, search) "|" opened.Count, "0|1")
            eq("F4 opens the menu", QuickSwitch._OnKeyDown(0x73, 0, 0x100, search) "|" opened.Count, "0|2")
            eq("other Alt keys go on (Alt+F4)", QuickSwitch._OnKeyDown(0x73, 0, 0x104, search) "|" opened.Count, "|2")
            eq("Down alone: the next row", QuickSwitch._OnKeyDown(0x28, 0, 0x100, search) "|" opened.Count, "0|2")
            eq("Alt+Down in another window: not ours", QuickSwitch._OnKeyDown(0x28, 0, 0x104, A_ScriptHwnd) "|" opened.Count, "|2")
        } finally
            QuickSwitchFavorites.DefineProp("ShowFavoritesMenu", savedShow)
        searchHwnd := QuickSwitchPanel._searchHwnd, panelHwnd := QuickSwitchPanel._panel.Hwnd
        QuickSwitchPanel.HidePanel()
        eq("panel hidden", QuickSwitchPanel._panel, "")
        eq("controls released", QuickSwitchPanel._panelSearch "|" QuickSwitchPanel._searchHwnd, "|0")
        ; Hidden, the window is kept and shown again for the next dialog, with an empty search box; built anew when the theme,
        ; fonts, language... changed (BuildKey)
        eq("hidden: the window kept, not shown", DllCall("IsWindow", "Ptr", panelHwnd) "|" DllCall("IsWindowVisible", "Ptr", panelHwnd), "1|0")
        QuickSwitchPanel._BuildPanel(A_ScriptHwnd)
        eq("built again: the same window, the search box empty", (QuickSwitchPanel._panel.Hwnd = panelHwnd) "|" QuickSwitchPanel._panelSearch.Value "|" (QuickSwitchPanel._spare = ""), "1||1")
        eq("built again: the same controls", QuickSwitchPanel._searchHwnd, searchHwnd)
        QuickSwitchPanel.HidePanel()
        QuickSwitchPanel._spare.Key := "another theme"
        QuickSwitchPanel._BuildPanel(A_ScriptHwnd)
        eq("built with other colors: a new window, the old one destroyed", (QuickSwitchPanel._panel.Hwnd != panelHwnd) "|" DllCall("IsWindow", "Ptr", panelHwnd), "1|0")
        QuickSwitchPanel.HidePanel()
        ; The folders read for the last panel are listed at once, read again a moment later (_RefreshFolders)
        savedCache := QuickSwitchPanel._folderCache, cached := [{Path: "C:\Cached", Group: "open", Tag: "Explorer"}]
        try {
            QuickSwitchPanel._folderCache := cached
            eq("folders: the last ones at once", QuickSwitchPanel._Folders(0x1234) = cached, true)
            QuickSwitchPanel._RefreshFolders(0x1234)                         ; no panel for that dialog (any more): not read again
            eq("folders: not read for a dialog without the panel", QuickSwitchPanel._folderCache = cached, true)
            eq("folders key", QuickSwitchPanel.FoldersKey(cached) = QuickSwitchPanel.FoldersKey([{Path: "C:\Cached", Group: "open", Tag: "Explorer"}])
                && QuickSwitchPanel.FoldersKey(cached) != QuickSwitchPanel.FoldersKey([{Path: "C:\Other", Group: "open", Tag: "Explorer"}]), true)
            eq("folders key of a list without groups (a refresh timer running into a test's list once threw)", QuickSwitchPanel.FoldersKey(base), "D:\Projects\Tower A||TC`nC:\Docs||Recent`n")
        } finally
            QuickSwitchPanel._folderCache := savedCache
        eq("key after hide", QuickSwitch._OnKeyDown(0x0D, 0, 0x100, searchHwnd), "")   ; after the panel closes: no error, nothing handled
        eq("key no panel", QuickSwitch._OnKeyDown(0x0D, 0, 0x100, 0), "")
        eq("width min", QuickSwitchPanel.PanelWidthFor(300), 420)
        eq("width follows a wide dialog", QuickSwitchPanel.PanelWidthFor(1600), 1600)
        eq("width at most the work area", QuickSwitchPanel.PanelWidthFor(1600, 1200), 1200)
        eq("width min with a work area", QuickSwitchPanel.PanelWidthFor(300, 1200), 420)
        eq("dark color", QuickSwitchPanel.IsDarkColor("1E1E1E"), true)
        eq("light color", QuickSwitchPanel.IsDarkColor("FAFAFA"), false)
        eq("bad color", QuickSwitchPanel.IsDarkColor("abc"), false)
        savedTheme := ThemeManager.Current
        ThemeManager.Current := Map("Background", "202020", "Title", "EEEEEE", "Separator", "333333")
        colors := QuickSwitchPanel.PanelColors()
        eq("theme colors", colors.Background "|" colors.Text "|" colors.Dark, "202020|EEEEEE|1")
        ThemeManager.Current := Map()
        eq("no theme", QuickSwitchPanel.PanelColors().Background, "FFFFFF")
        ThemeManager.Current := savedTheme
        eq("panel search default", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["PanelSearch"], "auto")
        ExtensionTests._PanelSearchScope()
        try DirDelete(root, true)
    }

    ; Favorite folders of the dialog panel: environment variables expanded, compared without case or a trailing backslash, in the star menu
    ; (with one level of subfolders, not in the list) and found first by the panel's search;
    ; adding saves the settings (to a temporary file here), adding twice does nothing, removing finds the entry however it is written
    ; Automatic switching waits until no key is held: also a key a remote desktop tool injects (SendInput, marked as Chrome Remote
    ; Desktop marks it), which AutoHotkey never sees as physically down. Ctrl here: an Alt press and release alone would open the window's menu mode
    static QuickSwitchInputSettled() {
        eq := (n, a, e) => TestRunner.Equal("QuickSwitchInputSettled." n, a, e)
        input := Buffer(40, 0)
        inject := (up) => (NumPut("UInt", 1, input, 0), NumPut("UShort", 0x11, input, 8), NumPut("UInt", up ? 2 : 0, input, 12), NumPut("UPtr", 0x43524430, input, 24)
            , DllCall("SendInput", "UInt", 1, "Ptr", input, "Int", 40, "UInt"))
        guard := Gui(, "Injected Ctrl test"), guard.AddEdit("w100"), guard.Show("NoActivate w150 h50")   ; the key goes to this window
        WinActivate("ahk_id " guard.Hwnd), WinWaitActive("ahk_id " guard.Hwnd, , 2)
        saved := QuickSwitch.InputSettleMs, QuickSwitch.InputSettleMs := 0
        try {
            eq("nothing held: settled", QuickSwitch._InputSettled(guard.Hwnd), true)
            inject(false), Sleep(50)
            eq("injected Ctrl: held", App.IsKeyDown("Ctrl") "|" QuickSwitch._InputSettled(guard.Hwnd), "1|0")
            inject(true), Sleep(50)
            eq("injected Ctrl let go: settled", App.IsKeyDown("Ctrl") "|" QuickSwitch._InputSettled(guard.Hwnd), "0|1")
        } finally {
            inject(true)
            QuickSwitch.InputSettleMs := saved, QuickSwitch._settledSince := 0
            guard.Destroy()
        }
    }

    ; Arke (0.8.0+) through its WM_COPYDATA JSON interface (Lib\Arke.ahk), answered by FakeArke as Arke answers: the folders of
    ; every window (active pane, other pane in split view; only kind "folder"), the jump / terminal / panel entry points, and
    ; "open" for folders in a new tab (General.FolderNewTab with arke.exe as the file manager)
    static ArkeFileManager() {
        eq := (n, a, e) => TestRunner.Equal("Arke." n, a, e)
        cn := Chr(0x9879) Chr(0x76EE)                                       ; non-ASCII: UTF-8 both ways
        state := '{"v":1,"windows":['
            . '{"hwnd":"0x1A2B3C","active":true,"tabs":[{"active":false,"panes":[{"active":true,"location":{"kind":"folder","path":"F:\\Old"},"selection":[]}]},'
            . '{"active":true,"panes":[{"active":true,"location":{"kind":"folder","path":"D:\\Work\\' cn '\\"},"selection":["D:\\Work\\a.txt"]},'
            . '{"active":false,"location":{"kind":"folder","path":"\\\\server\\share"},"selection":[]}]}]},'
            . '{"hwnd":"0x2B3C4D","active":false,"tabs":[{"active":true,"panes":[{"active":false,"location":{"kind":"folder","path":"E:\\"}},'
            . '{"active":true,"location":{"kind":"search","query":"x","path":"C:\\Data"}}]}]},'
            . '{"hwnd":"0x3C","active":false,"future":1,"tabs":[{"active":true,"panes":[{"active":true,"location":{"kind":"remote","url":"sftp://h/x"}},'
            . '{"active":false,"location":{"kind":"home"}}]}]}]}'
        windows := Arke.ParseState(state)
        eq("windows in order", windows.Length "|" windows[1].Hwnd "|" windows[2].Hwnd "|" windows[3].Hwnd, "3|" 0x1A2B3C "|" 0x2B3C4D "|" 0x3C)
        eq("active tab's active pane, trailing \ removed", windows[1].Folder, "D:\Work\" cn)
        eq("other pane: a share", windows[1].Other, "\\server\share")
        eq("search results aren't a folder; a drive keeps its \", windows[2].Folder "|" windows[2].Other, "|E:\")
        eq("remote / home aren't folders", windows[3].Folder "|" windows[3].Other, "|")
        eq("other tabs", windows[1].Tabs.Length "|" windows[1].Tabs[1] "|" windows[2].Tabs.Length, "1|F:\Old|0")
        tab := (active, first, second) => '{"active":' active ',"panes":[{"active":false,"location":{"kind":"folder","path":"' first '"}},{"active":true,"location":' second '}]}'
        many := Arke.ParseState('{"v":1,"windows":[{"hwnd":"0x1","tabs":[' tab("false", "C:\\b", '{"kind":"folder","path":"C:\\a"}') "," tab("true", "C:\\d", '{"kind":"folder","path":"C:\\c"}') ","
            . tab("false", "C:\\e", '{"kind":"home"}') "]}]}")[1], listed := ""
        for folder in many.Tabs
            listed .= folder " "
        eq("tabs: left to right, both panes, the active one first, no pages that aren't folders", many.Folder "|" many.Other "|" listed, "C:\c|C:\d|C:\a C:\b C:\e ")
        eq("no reply / not JSON / an error", Arke.ParseState("").Length "|" Arke.ParseState("{x").Length "|"
            . Arke.ParseState('{"v":1,"error":{"code":"bad_request","message":"m"}}').Length, "0|0|0")
        if WinExist("ahk_class ArkeWindow")                                 ; a real Arke is open on this PC: leave it alone
            return FileAppend("NOTE Arke: window tests skipped, an Arke window is open`n", "*")

        general := AppSettings.General, saved := [general["FileManager"], general["FolderNewTab"]]
        exeDir := A_Temp "\ALTRun Arke test"
        fake := FakeArke(state)
        try {
            eq("window found by its class", WinExist("ahk_class ArkeWindow"), fake.Hwnd)
            eq("is a file manager", FileManagers.IsFileManager(fake.Hwnd), true)
            eq("its folder, asked with state", Arke.Folder() "|" fake.Requests[1], "D:\Work\" cn '|{"v":1,"cmd":"state","selection":false}')
            eq("a given window / other pane", Arke.Folder(0x2B3C4D) "|" Arke.Folder(0x1A2B3C, true), "|\\server\share")
            eq("terminal here", FileManagers.FolderOfWindow(fake.Hwnd), "D:\Work\" cn)
            folders := ""
            for entry in QuickSwitchFavorites.MenuFolders(false)
                if (entry.Group = "open" && InStr(entry.Tag, "Arke") = 1)
                    folders .= entry.Path " (" entry.Tag ") "
            eq("panel: both panes of every window, then the other tabs", folders, "D:\Work\" cn " (Arke) \\server\share (" I18n.T("QuickSwitch.TagArkeOther") ") E:\ (" I18n.T("QuickSwitch.TagArkeOther") ") F:\Old (" I18n.T("QuickSwitch.TagArkeTab") ") ")

            ; An Arke older than 0.9.1 that answers "selection":false with an error: asked again without it, and so from then on
            fake.Requests := [], fake.SelectionReply := '{"v":1,"error":{"code":"bad_request","message":"unknown field selection"}}'
            last := () => fake.Requests.Length ? fake.Requests[fake.Requests.Length] : ""
            eq("error: asked again without selection", Arke.Folder() "|" fake.Requests.Length "|" last(), "D:\Work\" cn '|2|{"v":1,"cmd":"state"}')
            eq("then: without selection only", (Arke.Folder(), fake.Requests.Length "|" last()), '3|{"v":1,"cmd":"state"}')
            Arke._withoutSelection := true, fake.SelectionReply := ""

            fake.Requests := []
            eq("open: accepted", Arke.Open("D:\My Work\" cn, true, 0), true)
            eq("open: the request", fake.Requests[1], '{"v":1,"cmd":"open","path":"D:\\My Work\\' cn '","new_tab":true}')
            eq("open: same tab", (Arke.Open("D:\x"), fake.Requests[2]), '{"v":1,"cmd":"open","path":"D:\\x"}')
            fake.OpenReply := '{"v":1,"error":{"code":"not_found","message":"no such folder"}}'
            eq("open: an error reply", Arke.Open("D:\gone"), false)
            fake.OpenReply := ""
            eq("open: no reply (Arke before 0.8.0)", Arke.Open("D:\x"), false)
            fake.OpenReply := '{"v":1,"ok":true}'
            ; An "ARKE" message from another window while waiting isn't the reply (Arke answers from the window asked)
            fake.Decoy := '{"v":1,"error":{"code":"decoy","message":"m"}}'
            eq("a message from another window: ignored", Arke.Open("D:\x") "|" Arke.Folder(), "1|D:\Work\" cn)
            fake.Decoy := ""

            ; Open Folder / Reveal with arke.exe as the file manager and folders in a new tab: asked through the interface
            DirCreate(exeDir)
            FileAppend("", exeDir "\Arke.exe")
            eq("IsArke by its file name, any case", ActionCatalog.IsArke({Exe: exeDir "\Arke.exe"}) "|" ActionCatalog.IsArke({Exe: "C:\arke\x.exe"}), "1|0")
            general["FileManager"] := exeDir "\Arke.exe", general["FolderNewTab"] := 1
            fake.Requests := []
            ActionCatalog.OpenFolder(A_Temp)
            eq("open folder: a new tab", fake.Requests.Length ? fake.Requests[1] : "", '{"v":1,"cmd":"open","path":"' JSON.Escape(A_Temp) '","new_tab":true}')
            ActionCatalog.Reveal(A_WinDir "\win.ini")
            eq("reveal: the file (Arke selects it)", fake.Requests.Length > 1 ? fake.Requests[2] : "", '{"v":1,"cmd":"open","path":"' JSON.Escape(A_WinDir "\win.ini") '","new_tab":true}')
        } finally {
            fake.Close()
            general["FileManager"] := saved[1], general["FolderNewTab"] := saved[2]
            try DirDelete(exeDir, true)
        }
        eq("closed: no windows", Arke.Windows().Length "|" Arke.Open("D:\x", true), "0|0")
    }

    ; Ctrl+D in Arke's rename box (0.15.0+, #938): Arke draws the box itself, so it is read from "rename" in the state of the window's
    ; active pane and filled in with "rename_text" (not applied: Enter does). FakeArke answers as Arke does
    static ArkeRenameDate() {
        eq := (n, a, e) => TestRunner.Equal("ArkeRenameDate." n, a, e)
        box := (b) => b = "" ? "none" : b.Text "|" b.Extension
        pane := (rename, active := "true") => '{"active":' active ',"location":{"kind":"folder","path":"D:\\Work"}' (rename != "" ? ',"rename":' rename : "") '}'
        window(hwnd, active, panes*) {
            list := ""
            for p in panes
                list .= (list != "" ? "," : "") p
            return '{"hwnd":"' hwnd '","active":' active ',"tabs":[{"active":false,"panes":[' pane('{"text":"Old tab.txt","selection":[0,3]}') ']},{"active":true,"panes":[' list ']}]}'
        }
        state := '{"v":1,"windows":[' window("0x1A", "true", pane(""), pane('{"text":"Other pane.txt","selection":[0,5]}', "false")) ","
            . window("0x2B", "false", pane('{"text":"Report.docx","selection":[0,6]}')) "," window("0x3C", "false", pane('{"text":"Report","selection":[6,6],"extension":".docx"}')) ']}'
        eq("the given window's active pane", box(Arke.ParseRename(state, 0x2B)), "Report.docx|")
        eq("extensions hidden", box(Arke.ParseRename(state, 0x3C)), "Report|.docx")
        eq("not renaming there (the other pane / an inactive tab is)", box(Arke.ParseRename(state, 0x1A)), "none")
        eq("a window not listed: the active one", box(Arke.ParseRename(state, 0x99)), "none")
        eq("older Arke (no rename) / no reply / an error", box(Arke.ParseRename('{"v":1,"windows":[' window("0x2B", "true", pane("")) ']}', 0x2B))
            . " " box(Arke.ParseRename("", 0x2B)) " " box(Arke.ParseRename('{"v":1,"error":{"code":"bad_request","message":"m"}}', 0x2B)), "none none none")
        ; Extensions hidden: the date goes at the end, a dot in the name isn't taken for an extension
        eq("no extension: at the end", AutoDate.AddDateToName("Report.v2", "23.09.2026", "dd.MM.yyyy", " - ", true), "Report.v2 - 23.09.2026")
        eq("no extension: a date updated", AutoDate.AddDateToName("Report - 01.01.2020", "23.09.2026", "dd.MM.yyyy", " - ", true), "Report - 23.09.2026")
        eq("with extension: as before", AutoDate.AddDateToName("Report.v2", "23.09.2026", "dd.MM.yyyy", " - "), "Report - 23.09.2026.v2")
        if WinExist("ahk_class ArkeWindow")                                 ; a real Arke is open on this PC: leave it alone
            return FileAppend("NOTE ArkeRenameDate: window tests skipped, an Arke window is open`n", "*")

        fake := FakeArke()
        last := () => fake.Requests.Length ? fake.Requests[fake.Requests.Length] : ""
        renaming := (rename) => '{"v":1,"windows":[' window(fake.Hwnd, "true", pane(rename)) ']}'
        try {
            fake.State := renaming('{"text":"Report.docx","selection":[0,6]}')
            eq("renaming: asked with state", AutoDate.ArkeRenaming(fake.Hwnd) "|" last(), '1|{"v":1,"cmd":"state","selection":false}')
            AutoDate._OnArkeRename(fake.Hwnd)
            eq("the dated name put in the box", last(), '{"v":1,"cmd":"rename_text","text":"' JSON.Escape(AutoDate.AddDateToName("Report.docx")) '"}')
            fake.State := renaming('{"text":"Report","selection":[6,6],"extension":".docx"}')
            AutoDate._OnArkeRename(fake.Hwnd)
            eq("extensions hidden: without it", last(), '{"v":1,"cmd":"rename_text","text":"' JSON.Escape(AutoDate.AddDateToName("Report", , , , true)) '"}')
            fake.State := renaming(""), fake.Requests := []
            eq("not renaming: the key stays Arke's", AutoDate.ArkeRenaming(fake.Hwnd), false)
            AutoDate._OnArkeRename(fake.Hwnd)
            eq("closed before the key was handled: nothing put", fake.Requests.Length "|" last(), '2|{"v":1,"cmd":"state","selection":false}')
            fake.RenameReply := '{"v":1,"error":{"code":"not_renaming","message":"m"}}'
            eq("not_renaming / no reply: false", Arke.SetRenameText(fake.Hwnd, "x") "|" (fake.RenameReply := "", Arke.SetRenameText(fake.Hwnd, "x")), "0|0")
            fake.RenameReply := '{"v":1,"ok":true}'
            eq("taken", Arke.SetRenameText(fake.Hwnd, "x"), true)
        } finally
            fake.Close()
        eq("closed: not renaming", AutoDate.ArkeRenaming(fake.Hwnd), false)
    }

    ; ZSDesk (#902): the folder of each window is the text of its child window made for Listary (FakeZSDesk stands in): the jump /
    ; terminal / panel entry points; a search or a virtual location gives no folder
    static ZSDeskFileManager() {
        eq := (n, a, e) => TestRunner.Equal("ZSDesk." n, a, e)
        cn := Chr(0x9879) Chr(0x76EE)
        eq("folder path: as given", FileManagers.FolderPath(" D:\Work\" cn "\ ") "|" FileManagers.FolderPath("\\srv\share"), "D:\Work\" cn "|\\srv\share")
        eq("folder path: a drive keeps its \", FileManagers.FolderPath("E:") "|" FileManagers.FolderPath("e:\"), "E:\|e:\")
        eq("folder path: not a path", FileManagers.FolderPath("") "|" FileManagers.FolderPath("::{20D04FE0-3AEA-1069-A2D8-08002B30309D}")
            . "|" FileManagers.FolderPath("shell:Downloads") "|" FileManagers.FolderPath("relative\x"), "|||")
        if WinExist("ahk_class " FileManagers.ZSDeskClass)                  ; a real ZSDesk is open on this PC: leave it alone
            return FileAppend("NOTE ZSDesk: window tests skipped, a ZSDesk window is open`n", "*")
        eq("no window: no folder", FileManagers.ZSDeskFolder(), "")
        fake := FakeZSDesk("D:\Work\" cn "\")
        try {
            eq("window found by its class", WinExist("ahk_class " FileManagers.ZSDeskClass), fake.Hwnd)
            eq("is a file manager", FileManagers.IsFileManager(fake.Hwnd), true)
            eq("its folder", FileManagers.ZSDeskFolder() "|" FileManagers.ZSDeskFolder(fake.Hwnd), "D:\Work\" cn "|D:\Work\" cn)
            eq("terminal here", FileManagers.FolderOfWindow(fake.Hwnd), "D:\Work\" cn)
            folders := ""
            for entry in QuickSwitchFavorites.MenuFolders(false)
                if (entry.Group = "open" && entry.Tag = "ZSDesk")
                    folders .= entry.Path "|"
            eq("panel", folders, "D:\Work\" cn "|")
            fake.Folder := ""
            eq("a search: no folder", FileManagers.FolderOfWindow(fake.Hwnd), "")
            fake.Folder := "\\srv\share\" StrRepeat("a", 300)
            eq("a long path", StrLen(FileManagers.ZSDeskFolder(fake.Hwnd)), 12 + 300)
        } finally
            fake.Close()
        eq("closed", FileManagers.ZSDeskFolder() "|" FileManagers.IsFileManager(fake.Hwnd), "|0")
    }

    ; XYplorer: the folders of both panes, asked for with a one-line script (FakeXYplorer stands in): the jump / terminal / panel entry
    ; points. Its window class is that of every Visual Basic 6 program: another program's window or one of its dialogs isn't taken for it
    static XYplorerFileManager() {
        eq := (n, a, e) => TestRunner.Equal("XYplorer." n, a, e)
        cn := Chr(0x8D44) Chr(0x6599), exeWas := FileManagers.XYplorerExe
        fake := FakeXYplorer("C:\Files A|C:|0"), clipboard := DllCall("GetClipboardSequenceNumber")
        panel() {
            rows := ""
            for entry in QuickSwitchFavorites.MenuFolders(false)
                if (entry.Group = "open" && InStr(entry.Tag, "XYplorer"))
                    rows .= entry.Path " = " entry.Tag "|"
            return rows
        }
        try {
            eq("another VB6 program", FileManagers.IsFileManager(fake.Hwnd) "|" FileManagers.FolderOfWindow(fake.Hwnd) "|" fake.Requests.Length, "0||0")
            FileManagers.XYplorerExe := WinGetProcessName("ahk_id " fake.Hwnd)
            eq("is a file manager", FileManagers.IsFileManager(fake.Hwnd), true)
            eq("its hidden owner isn't", FileManagers.IsFileManager(fake.Owner), false)
            eq("terminal here", FileManagers.FolderOfWindow(fake.Hwnd), "C:\Files A")
            eq("the script sent", fake.Requests[1], "::copydata " A_ScriptHwnd ", get('path', 'a') . '|' . get('path', 'i') . '|' . get('#800');")
            eq("panel, one pane", panel(), "C:\Files A = XYplorer|")
            fake.Reply := "\\srv\share\" cn "|C:|1"
            eq("panel, Dual Pane", panel(), "\\srv\share\" cn " = XYplorer|C:\ = " I18n.T("QuickSwitch.TagXYplorerOther") "|")
            fake.Reply := "This PC|C:\Files A|1"
            eq("This PC: no folder", FileManagers.FolderOfWindow(fake.Hwnd) "|" panel(), "|C:\Files A = " I18n.T("QuickSwitch.TagXYplorerOther") "|")
            fake.Reply := "C:\" StrRepeat("a", 300) "|C:|0"
            eq("a long path", StrLen(FileManagers.FolderOfWindow(fake.Hwnd)), 303)
            fake.Reply := ""
            eq("no answer", FileManagers.FolderOfWindow(fake.Hwnd) "|" panel(), "|")
            eq("clipboard untouched", DllCall("GetClipboardSequenceNumber"), clipboard)
        } finally
            FileManagers.XYplorerExe := exeWas, fake.Close()
        eq("closed", FileManagers.IsFileManager(fake.Hwnd), false)
    }

    ; The panel follows the dialog by a comparison every PollMs too (maximized / restored, Win+arrows: no MOVESIZE events, #693). A placement
    ; that read a stale frame used to stay: the poll placed the panel again only when the dialog's window rect changed (probe 11-29: a moment
    ; after a restore the panel was placed by the maximized frame, then stayed over the title bar). Now compared with the frame it was placed by
    static QuickSwitchPanelPollPlaces() {
        eq := (n, a, e) => TestRunner.Equal("QuickSwitchPanelPollPlaces." n, a, e)
        dialog := Gui(, "QuickSwitch poll test dialog")
        saved := [QuickSwitch.Options, QuickSwitch._placeTimer, QuickSwitch._checkTimer, QuickSwitch._openDialog, QuickSwitch._checkedForeground, QuickSwitchPanel._panelFor]
        try {
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [])
            QuickSwitch._placeTimer := () => 0, QuickSwitch._checkTimer := () => 0
            dialog.Show("x150 y120 w500 h300"), WinWaitActive("ahk_id " dialog.Hwnd, , 3)
            QuickSwitchPanel._BuildPanel(dialog.Hwnd)
            QuickSwitchPanel._PlacePanel(dialog.Hwnd)
            panel := QuickSwitchPanel._panel.Hwnd
            WinGetPos(&x, &y, , , panel)
            QuickSwitch._openDialog := dialog.Hwnd, QuickSwitch._checkedForeground := DllCall("GetForegroundWindow", "Ptr")
            QuickSwitch._CheckForeground()                                    ; the dialog as it is: nothing moves
            WinGetPos(&x1, &y1, , , panel)
            eq("poll, nothing changed: the panel stays", (x1 - x) "," (y1 - y), "0,0")
            ; a placement by a stale frame: the panel elsewhere, by a frame the dialog no longer has; the dialog itself doesn't move
            QuickSwitchPanel._panel.Show("NA x" (x + 200) " y" (y - 100)), QuickSwitchPanel._panelPos := "stale", QuickSwitchPanel._panelFrame := "8,8,1008,704"
            QuickSwitch._CheckForeground()
            WinGetPos(&x2, &y2, , , panel)
            eq("poll after a stale placement: the panel back at the dialog", (x2 - x) "," (y2 - y), "0,0")
        } finally {
            QuickSwitchPanel.HidePanel()
            QuickSwitch.Options := saved[1], QuickSwitch._placeTimer := saved[2], QuickSwitch._checkTimer := saved[3]
            QuickSwitch._openDialog := saved[4], QuickSwitch._checkedForeground := saved[5], QuickSwitchPanel._panelFor := saved[6]
            dialog.Destroy()
        }
    }

    ; Placing calls itself (a new width lists the folders again, and that places the panel); the dialog may have moved by then (maximized or
    ; restored). The outer call used to finish with the layout it read first, over the inner one's: the panel stayed where the dialog was
    static QuickSwitchPanelNestedPlace() {
        eq := (n, a, e) => TestRunner.Equal("QuickSwitchPanelNestedPlace." n, a, e)
        dialog := Gui(, "QuickSwitch nested place dialog")
        saved := [QuickSwitch.Options, QuickSwitch._placeTimer, QuickSwitchPanel.GetOwnPropDesc("_ResizePanel")]
        try {
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [])
            QuickSwitch._placeTimer := () => 0
            dialog.Show("x150 y120 w500 h300"), WinWaitActive("ahk_id " dialog.Hwnd, , 3)
            QuickSwitchPanel._BuildPanel(dialog.Hwnd)
            QuickSwitchPanel._PlacePanel(dialog.Hwnd)
            ; while the panel is resized the dialog moves (and gets wider): as a maximize or restore between reading the frame and placing
            resize := saved[3].Call
            QuickSwitchPanel.DefineProp("_ResizePanel", {Call: (this, width) => (WinMove(400, 200, 700, 350, "ahk_id " dialog.Hwnd), resize(this, width))})
            QuickSwitchPanel._panelWidth := 1                                   ; a new width: _PlacePanel resizes the panel
            QuickSwitchPanel._PlacePanel(dialog.Hwnd)
            QuickSwitchPanel.DefineProp("_ResizePanel", saved[3])
            layout := QuickSwitchPanel._Layout(QuickSwitchPanel._FrameRect(dialog.Hwnd))
            WinGetPos(&px, &py, , , QuickSwitchPanel._panel.Hwnd)
            eq("the panel placed for where the dialog is now", px "," py, layout.X "," layout.Y)
            eq("noted as placed by that frame", QuickSwitchPanel._panelFrame != "" && QuickSwitchPanel._panelPos = layout.X "," layout.Y "," layout.Rows "," layout.W, true)
        } finally {
            QuickSwitchPanel.DefineProp("_ResizePanel", saved[3])
            QuickSwitchPanel.HidePanel()
            QuickSwitch.Options := saved[1], QuickSwitch._placeTimer := saved[2]
            dialog.Destroy()
        }
    }

    ; A real Open dialog whose thread hangs for 6 s, before the jump or during it: ALTRun goes on (a timer here: its longest pause), and
    ; the file name is there once the dialog answers again, if the jump was made
    static DialogHangs() {
        if DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            return
        folder := A_Temp "\ALTRun hang test"
        try DirDelete(folder, true)
        DirCreate(folder)
        folder := TestRunner.LongPath(folder), sample := folder "\Hang sample.txt", helper := A_Temp "\ALTRunTestHang.ahk"
        later := folder "\Later\Later sample.txt"
        DirCreate(folder "\Later"), FileAppend("x", later)
        FileAppend("x", sample)
        FileAppend('#NoTrayIcon`nOnMessage(0x5555, (w, *) => DllCall("Sleep", "UInt", w))`nFileSelect("", A_WinDir, "Hang probe")`n', helper, "UTF-8")
        hidden := A_DetectHiddenWindows
        try {
            for delay in [0, 60, 150, 250, 400, "two"] {                    ; ms after the jump began (0 = before it)
                Run('"' A_AhkPath '" "' helper '"', , , &dialogPid)
                dialog := WinWait("Hang probe ahk_class #32770 ahk_pid " dialogPid, , 10)
                DetectHiddenWindows(true), main := WinExist("ahk_class AutoHotkey ahk_pid " dialogPid), DetectHiddenWindows(hidden)
                WinActivate("ahk_id " dialog), WinWaitActive("ahk_id " dialog, , 3), Sleep(400)
                hang := ((window) => DllCall("PostMessageW", "Ptr", window, "UInt", 0x5555, "Ptr", 6000, "Ptr", 0)).Bind(main)
                if (delay = "two") {                                        ; a second file chosen while the first jump waits: the second counts
                    DllCall("PostMessageW", "Ptr", main, "UInt", 0x5555, "Ptr", 1500, "Ptr", 0), Sleep(100)
                    SetTimer(() => FileDialogs.PickFile(later, dialog), -600)
                    FileDialogs.PickFile(sample, dialog)
                    FileDialogs._WaitAnswer(dialog, 5000), Sleep(1500)
                    box := "?", shown := FileDialogs.DialogFolder(dialog)
                    try box := ControlGetText("Edit1", "ahk_id " dialog)
                    TestRunner.Equal("DialogHangs.two files chosen meanwhile: the second one", shown " | " RegExReplace(box, "\.txt$"), folder "\Later | Later sample")
                    try ProcessClose(dialogPid)
                    ProcessWaitClose(dialogPid, 3)
                    continue
                }
                if delay
                    SetTimer(hang, -delay)
                else
                    hang(), Sleep(100)
                gaps := {Last: A_TickCount, Longest: 0}
                tick := ((p) => (p.Longest := Max(p.Longest, A_TickCount - p.Last), p.Last := A_TickCount)).Bind(gaps)
                SetTimer(tick, 20), started := A_TickCount
                FileDialogs.PickFile(sample, dialog)
                took := A_TickCount - started
                tick(), SetTimer(tick, 0), SetTimer(hang, 0)
                FileDialogs._WaitAnswer(dialog, 8000), Sleep(300)
                box := "?", made := !FileDialogs._gaveUp
                try box := ControlGetText("Edit1", "ahk_id " dialog)
                FileAppend("INFO DialogHangs " delay ": longest pause " gaps.Longest " ms of " took " ms, jump " (made ? "made" : "given up") ", box [" box "]`n", "*")
                TestRunner.True("DialogHangs.hung " (delay ? delay " ms after the start" : "before the jump") ": ALTRun paused for " gaps.Longest " ms", gaps.Longest < 3500)
                TestRunner.True("DialogHangs.hung " delay ": the jump is made once the dialog answers", made)
                if made                                                     ; without the extension when Windows hides them
                    TestRunner.True("DialogHangs.hung " delay ": the name filled in afterwards [" box "]", RegExReplace(box, "\.txt$") = "Hang sample" || box = sample)
                try ProcessClose(dialogPid)
                ProcessWaitClose(dialogPid, 3)
            }
        } finally {
            DetectHiddenWindows(hidden)
            try DirDelete(folder, true)
            try FileDelete(helper)
        }
    }

    ; The file chosen is selected in the dialog's list as well, and OK opens that very file: with extensions shown and hidden, with other files
    ; and folders of the same name; where it can't be told apart nothing is selected and the name in the box does it
    static DialogSelectFile() {
        eq := (n, a, e) => TestRunner.Equal("DialogSelectFile." n, a, e)
        top := A_Temp "\ALTRun select file test"
        try DirDelete(top, true)
        DirCreate(top "\Sample"), DirCreate(top "\Downloads")
        top := TestRunner.LongPath(top)
        for name in ["Sample.txt", "Sample.docx", "Other.txt", "Down.txt", "Downloads\Down.txt"]
            FileAppend("x", top "\" name)
        wasHidden := "", key := "HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced"
        helper := A_Temp "\ALTRunTestSelect.ahk", result := A_Temp "\ALTRunTestSelect.txt"
        shown := DialogList.FileInfo(top "\Other.txt")
        eq("on disk: one of that name", DialogList.LikeIt(top "\Other.txt", shown).Names, 1)
        eq("on disk: one of that type", DialogList.LikeIt(top "\Other.txt", shown).Types, 1)
        eq("not a dialog", DialogList._SelectNow(A_ScriptHwnd, top "\Other.txt"), "not selected: not an Open dialog")
        eq("no path", DialogList._SelectNow(0, ""), "not selected: not an Open dialog")
        if DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            return DirDelete(top, true)
        try {
            wasHidden := RegRead(key, "HideFileExt", 1)
            FileAppend('#NoTrayIcon`nFileAppend(FileSelect("", A_Args[1], "Select probe"), "' result '", "UTF-8")`n', helper, "UTF-8")
            for case_ in [{Name: "hidden extensions, a unique name", Hide: 1, File: "Other.txt", Selected: true}
                , {Name: "hidden extensions, the same name", Hide: 1, File: "Sample.txt", Selected: true}
                , {Name: "large icons, the same name", Hide: 1, File: "Sample.txt", View: 0x7029, Selected: false}   ; no types there
                , {Name: "another name typed meanwhile", Hide: 1, File: "Other.txt", View: 0x702C, Typed: "Sample.docx", Selected: false}
                , {Name: "shown extensions, the same name", Hide: 0, File: "Sample.docx", Selected: true}
                , {Name: "large icons, shown extensions", Hide: 0, File: "Sample.docx", View: 0x7029, Selected: true}
                , {Name: "a folder called Downloads", Hide: 0, File: "Downloads\Down.txt", Selected: true}] {
                chosenFile := top "\" case_.File, typed := case_.HasOwnProp("Typed") ? case_.Typed : "", view := case_.HasOwnProp("View") ? case_.View : 0
                RegWrite(case_.Hide, "REG_DWORD", key, "HideFileExt"), DllCall("shell32\SHChangeNotify", "Int", 0x8000000, "UInt", 0, "Ptr", 0, "Ptr", 0)
                try FileDelete(result)
                Run('"' A_AhkPath '" "' helper '" "' (view ? top : A_WinDir) '"', , , &dialogPid)
                dialog := WinWait("Select probe ahk_class #32770 ahk_pid " dialogPid, , 10)
                WinActivate("ahk_id " dialog), WinWaitActive("ahk_id " dialog, , 3), Sleep(500), box := ControlGetHwnd("Edit1", "ahk_id " dialog)
                if view {                                                   ; the view is chosen first, so the name goes in here
                    DllCall("SendMessageTimeoutW", "Ptr", ControlGetHwnd("SHELLDLL_DefView1", "ahk_id " dialog), "UInt", 0x111, "Ptr", view, "Ptr", 0, "UInt", 2, "UInt", 3000, "Ptr", 0), Sleep(300)
                    FileDialogs._SetBoxText(box, typed != "" ? typed : case_.File), DialogList.Select(chosenFile, dialog)
                } else
                    FileDialogs.PickFile(chosenFile, dialog)
                TestUtil.WaitFor(() => !IsObject(DialogList._child), 8000)
                FileAppend("INFO DialogSelectFile " case_.Name ": " DialogList.LastResult ", box [" ControlGetText(box) "]`n", "*")
                eq(case_.Name ": selected", InStr(DialogList.LastResult, "selected in ") = 1, case_.Selected)
                eq(case_.Name ": the caret stays in the box", ControlGetFocus("ahk_id " dialog), box)
                eq(case_.Name ": the dialog stays in front", WinActive("ahk_id " dialog), dialog)
                DllCall("SendMessageTimeoutW", "Ptr", dialog, "UInt", 0x111, "Ptr", 1, "Ptr", 0, "UInt", 0x2, "UInt", 3000, "Ptr", 0)   ; OK
                ProcessWaitClose(dialogPid, 5), chosen := "still open"
                try chosen := FileRead(result, "UTF-8")
                eq(case_.Name ": OK opens it", chosen, typed != "" ? top "\" typed : chosenFile)
                try ProcessClose(dialogPid)
                ProcessWaitClose(dialogPid, 3)
            }
        } finally {
            if (wasHidden != "")
                RegWrite(wasHidden, "REG_DWORD", key, "HideFileExt"), DllCall("shell32\SHChangeNotify", "Int", 0x8000000, "UInt", 0, "Ptr", 0, "Ptr", 0)
            try DirDelete(top, true)
            try FileDelete(helper)
            try FileDelete(result)
        }
    }

    ; What the panel's search finds below a dialog, and what its gray text says: PanelSearch = auto goes by the dialog
    static _PanelSearchScope() {
        saved := Map("IsOpenDialog", FileDialogs.GetOwnPropDesc("IsOpenDialog"), "IsElevatedDialog", FileDialogs.GetOwnPropDesc("IsElevatedDialog"))
        savedOptions := QuickSwitch.Options, savedFor := QuickSwitchPanel._panelFor, elevated := false
        try {
            FileDialogs.DefineProp("IsOpenDialog", {Call: (this, dialog) => dialog = 1})
            FileDialogs.DefineProp("IsElevatedDialog", {Call: (*) => elevated})
            for mode, expected in Map("auto", "1|0", "folders", "0|0", "all", "1|1") {
                QuickSwitch.Options := Map("PanelSearch", mode), cues := ""
                TestRunner.Equal("PanelSearchScope." mode ": an Open dialog, another one", QuickSwitch._SearchesFiles(1) "|" QuickSwitch._SearchesFiles(2), expected)
                for dialog in [1, 2]
                    QuickSwitchPanel._panelFor := dialog, cues .= (cues = "" ? "" : "|") (Trim(QuickSwitchPanel._CueText()) = I18n.T("QuickSwitch.SearchCue"))
                TestRunner.Equal("PanelSearchScope." mode ": the gray text", cues, expected)
            }
            QuickSwitch.Options := Map("PanelSearch", "auto"), elevated := true
            TestRunner.Equal("PanelSearchScope.auto: a program running as administrator", QuickSwitch._SearchesFiles(1), A_IsAdmin ? true : false)
        } finally {
            for name, desc in saved
                FileDialogs.DefineProp(name, desc)
            QuickSwitch.Options := savedOptions, QuickSwitchPanel._panelFor := savedFor
        }
    }

    ; Enter right after typing, before the list below was searched again: the first result for what is typed, not the row listed before
    ; (the panel jumped to the first recent folder). Pressed again while the search waits for Everything: only one jump
    static PanelEnterAtOnce() {
        eq := (n, a, e) => TestRunner.Equal("PanelEnterAtOnce." n, a, e)
        g := Gui(, "ALTRun panel test"), g.Show("NoActivate w700 h200 x50 y50"), went := [], slow := false
        saved := Map("_Folders", "", "_FindItems", "", "_BackToDialog", "", "_EverythingInUse", ""), savedJump := FileDialogs.GetOwnPropDesc("SetDialogPath"), savedOptions := QuickSwitch.Options
        for name in saved
            saved[name] := QuickSwitchPanel.GetOwnPropDesc(name)
        entry := (folder) => {Path: folder, Group: "open", Tag: ""}
        find(this, term) {
            start := A_TickCount
            while (slow && A_TickCount - start < 200)                       ; as Everything's wait: messages and timers go on
                Sleep(-1)
            return InStr("Budget", term) ? [{Path: "C:\Work\Budget", IsFolder: true}] : []
        }
        type(text) => (went.Length := 0, ControlSetText(text, QuickSwitchPanel._panelSearch.Hwnd))
        try {
            QuickSwitch.Options := AppSettings.Defaults()["Extensions"]["QuickSwitch"]
            FileDialogs.DefineProp("SetDialogPath", {Call: (this, folder, dialog := 0) => went.Push(folder)})
            QuickSwitchPanel.DefineProp("_Folders", {Call: (*) => [entry("C:\Work\Alpha"), entry("C:\Work\Zeta")]})
            QuickSwitchPanel.DefineProp("_FindItems", {Call: find}), QuickSwitchPanel.DefineProp("_BackToDialog", {Call: (*) => 0})
            QuickSwitchPanel.DefineProp("_EverythingInUse", {Call: (*) => true})   ; no hint row, which opens Preferences
            QuickSwitchPanel.HidePanel(), QuickSwitchPanel._BuildPanel(g.Hwnd), Sleep(200)
            QuickSwitchPanel.PanelKey("Down"), QuickSwitchPanel.PanelKey("Enter")
            eq("nothing typed: the row chosen", went.Length "|" went[1], "1|C:\Work\Zeta\")
            type("budget"), QuickSwitchPanel.PanelKey("Enter")
            eq("typed, Enter at once", went.Length "|" went[1], "1|C:\Work\Budget\")
            type("zzz"), QuickSwitchPanel.PanelKey("Enter")
            eq("nothing found: no jump to an old row", went.Length, 0)
            type("budget"), Sleep(400), QuickSwitchPanel.PanelKey("Enter")
            eq("listed already", went.Length "|" went[1], "1|C:\Work\Budget\")
            slow := true, type("budget"), SetTimer(() => QuickSwitchPanel.PanelKey("Enter"), -60), QuickSwitchPanel.PanelKey("Enter"), Sleep(500)
            eq("Enter twice while it searches: one jump", went.Length "|" went[1], "1|C:\Work\Budget\")
            type("budget"), SetTimer(() => ControlSetText("zeta", QuickSwitchPanel._panelSearch.Hwnd), -60), QuickSwitchPanel.PanelKey("Enter"), Sleep(700)
            eq("typed on while it searches: no jump", went.Length, 0)
            eq("and the list is the new text's", QuickSwitchPanel._panelFolders.Length "|" QuickSwitchPanel._panelFolders[1].Path, "1|C:\Work\Zeta")
        } finally {
            QuickSwitchPanel.HidePanel(), QuickSwitchPanel._DestroySpare(), SetTimer(QuickSwitchPanel._searchTimer, 0)
            for name, desc in saved
                QuickSwitchPanel.DefineProp(name, desc)
            FileDialogs.DefineProp("SetDialogPath", savedJump), QuickSwitch.Options := savedOptions
            g.Destroy()
        }
    }

    ; The same in Type to Search: it opened the first file of the folder
    static TypePanelEnterAtOnce() {
        eq := (n, a, e) => TestRunner.Equal("TypePanelEnterAtOnce." n, a, e)
        root := A_Temp "\ALTRun type panel test"
        try DirDelete(root, true)
        DirCreate(root), root := TestRunner.LongPath(root)
        for name in ["Alpha.txt", "Budget.txt", "Zeta.txt"]
            FileAppend("x", root "\" name)
        g := Gui(, "ALTRun type panel test"), g.Show("NoActivate w700 h400 x50 y50"), ran := []
        savedRun := ActionCatalog.GetOwnPropDesc("RunDefault")
        press := (key) => TypeToSearchPanel._OnKeyDown(key, 0, 0x100, TypeToSearchPanel._boxHwnd)
        typed := (text) => (ran.Length := 0, TypeToSearchPanel.OpenFolder(root, g.Hwnd, g.Hwnd, ""), Sleep(100), ControlSetText(text, TypeToSearchPanel._boxHwnd))
        try {
            ActionCatalog.DefineProp("RunDefault", {Call: (this, item) => ran.Push(item.Arg)})
            typed("budget"), press(0x0D)
            eq("typed, Enter at once", ran.Length "|" ran[1], "1|" root "\Budget.txt")
            typed("zzz"), press(0x0D)
            eq("nothing found: nothing runs", ran.Length, 0)
            typed(".txt"), press(0x28), rows := TypeToSearchPanel._rows, press(0x0D)
            eq("typed, down, Enter at once: the second match", rows.Length "|" ran.Length "|" ran[1], "3|1|" rows[2].Item.Arg)
            typed(".txt"), press(0x28), Sleep(200), rows := TypeToSearchPanel._rows, press(0x0D)
            eq("typed, down, Enter later: still the second", ran.Length "|" ran[1], "1|" rows[2].Item.Arg)
        } finally {
            TypeToSearchPanel.Close(), ActionCatalog.DefineProp("RunDefault", savedRun), g.Destroy()
            try DirDelete(root, true)
        }
    }

    ; A second folder chosen while the first jump still waits for the dialog's answer: the dialog ends in the second one, and the first
    ; jump isn't made after it
    static SecondJumpWins() {
        g := Gui(, "ALTRun jump test"), g.Show("NoActivate w200 h50 x0 y0")
        saved := Map("Answers", FileDialogs.GetOwnPropDesc("Answers"), "_Jump", FileDialogs.GetOwnPropDesc("_Jump")), made := [], first := A_Temp "\", second := A_WinDir "\"
        between := "", ticks := rests := ticksIn := 0
        Slow(folder) {
            before := ticks
            Loop rests
                FileDialogs.Rest(20)
            ticksIn := ticks - before, made.Push(folder)
        }
        try {
            FileDialogs.DefineProp("_Jump", {Call: (this, folder, dialog) => made.Push(folder)})
            FileDialogs.DefineProp("Answers", {Call: (*) => ((next := between) != "" ? (between := "", FileDialogs.SetDialogPath(next, g.Hwnd)) : 0, true)})
            FileDialogs.SetDialogPath(first, g.Hwnd)
            TestRunner.Equal("SecondJumpWins.one jump", made.Length "|" made[1], "1|" first)
            made := [], between := second
            FileDialogs.SetDialogPath(first, g.Hwnd)
            TestRunner.Equal("SecondJumpWins.another one meanwhile: only that one", made.Length "|" made[1], "1|" second)
            made := [], FileDialogs.Jump(first, g.Hwnd)
            TestRunner.Equal("SecondJumpWins.asked for by the administrator helper (no number)", made.Length, 1)
            ; one that waits for a busy program: a timer runs meanwhile, and what is asked for then comes after it, only the last
            made := [], ticks := 0, SetTimer(tick := () => ticks++, 10), rests := 60
            FileDialogs.DefineProp("_Jump", {Call: (this, folder, dialog) => Slow(folder)})
            SetTimer(() => (FileDialogs.Jump(A_Temp "\", g.Hwnd), FileDialogs.Jump(second, g.Hwnd)), -900)
            FileDialogs.Jump(first, g.Hwnd), at := made.Length "|" made[1] "|" (ticks > 5), TestUtil.WaitFor(() => made.Length > 1, 3000)
            TestRunner.Equal("SecondJumpWins.a long wait: ALTRun goes on, the last one is made after it", at "|" made.Length "|" made[2], "1|" first "|1|2|" second)
            ; a short one is still not interrupted
            made := [], rests := 5, Sleep(30), ticks := 0, FileDialogs.Jump(first, g.Hwnd), SetTimer(tick, 0)
            TestRunner.Equal("SecondJumpWins.a short wait: nothing in between", at := ticksIn, 0)
        } finally {
            for name, desc in saved
                FileDialogs.DefineProp(name, desc)
            g.Destroy()
        }
    }

    ; A window of another program hangs for 5 s (its thread suspended): ALTRun goes on. Before, one hung Explorer window held it until the
    ; end, whichever window was asked about, and so did restoring a hung minimized window; a hung rename box held it for 5 s
    static HungWindows() {
        if DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            return
        top := A_Temp "\ALTRun hung windows"
        try DirDelete(top, true)
        DirCreate(top "\Hung A"), DirCreate(top "\Hung B")
        top := TestRunner.LongPath(top), holder := top "\hold.ahk", helper := top "\app.ahk"
        FileAppend('#NoTrayIcon`nt := DllCall("OpenThread", "UInt", 2, "Int", 0, "UInt", A_Args[1], "Ptr")`nDllCall("SuspendThread", "Ptr", t)`nSleep(A_Args[2])`nDllCall("ResumeThread", "Ptr", t)`n', holder, "UTF-8")
        FileAppend('#NoTrayIcon`ng := Gui(, "Hung app"), e := g.AddEdit("w300", "Report.txt"), g.Show("x300 y300"), e.Focus()`n', helper, "UTF-8")
        threadOf := (hwnd) => DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt")
        dateOptions := AutoDate.Options, switchOptions := QuickSwitch.Options, a := b := program := appPid := holding := started := took := result := 0
        ; in front with the caret in its box: a window that has just gone on again doesn't always have it there, and the date hotkey does nothing then
        front() {
            WinActivate("ahk_id " program), WinWaitActive("ahk_id " program, , 2)
            try ControlFocus("Edit1", "ahk_id " program)
            ready := TestUtil.WaitFor(() => WinActive("ahk_id " program) && AutoDate.IsEditControl(AutoDate.FocusedControl()), 3000)
            TestRunner.Equal("HungWindows.the box has the caret", ready ? "yes" : "in front " QuickSwitch.ClassOf(WinExist("A")) ", focus [" AutoDate.FocusedControl() "]", "yes")
            Sleep(200)
        }
        try {
            AutoDate.Options := AppSettings.Extension("AutoDate"), QuickSwitch.Options := AppSettings.Extension("QuickSwitch")
            Run('explorer.exe "' top '\Hung A"'), a := WinWait("Hung A ahk_class CabinetWClass", , 30)
            Run('explorer.exe "' top '\Hung B"'), b := WinWait("Hung B ahk_class CabinetWClass", , 30)
            Run('"' A_AhkPath '" "' helper '"', , , &appPid), program := WinWait("Hung app ahk_pid " appPid, , 10)
            TestRunner.True("HungWindows.folder read", TestUtil.WaitFor(() => FileManagers.ExplorerFolder(b) = top "\Hung B" && FileManagers.ExplorerFolder(a) = top "\Hung A", 15000))
            FileAppend("INFO HungWindows threads: window " threadOf(a) ", tab " threadOf(ExplorerTabs.CurrentTab(a)) ", other window " threadOf(b) "`n", "*")
            hang := (hwnd, ms) => (Run('"' A_AhkPath '" "' holder '" ' threadOf(hwnd) " " ms, , , &holding), Sleep(500)
                , TestRunner.True("HungWindows.it does hang", !Win.Answers(hwnd, 100)))
            goesOn := (hwnd) => (ProcessWaitClose(holding, 8), TestRunner.True("HungWindows.it goes on", TestUtil.WaitFor(() => Win.Answers(hwnd), 5000)))
            step := (name, limit, expected, fn) => (started := A_TickCount, result := fn(), took := A_TickCount - started
                , FileAppend("INFO HungWindows " name ": " took " ms`n", "*"), TestRunner.True("HungWindows." name ": " took " ms", took < limit)
                , TestRunner.Equal("HungWindows." name ": result", result, expected))
            ; both done loading, answering at once for a second: on a machine just started the second window was still busy for 0.5 - 0.95 s here,
            ; and the steps waited for it too (1672 and 2031 ms on Windows CI, 12-28)
            busyAt := A_TickCount, answersNow := (hwnd) => Win.Answers(hwnd, 30)
            TestRunner.True("HungWindows.both windows loaded", TestUtil.WaitFor(() => (answersNow(a) && answersNow(b) || (busyAt := A_TickCount, false)) && A_TickCount - busyAt >= 1000, 20000))
            hang(a, 6000)                                                   ; all of it during one hang
            step("folder of the other window", 1500, "", () => FileManagers.ExplorerFolder(b))
            step("folder of the hung window", 500, "", () => FileManagers.ExplorerFolder(a))
            step("the panel's folders", 500, true, () => QuickSwitchFavorites.MenuFolders(false).Length >= 0)
            step("the windows' tabs", 500, 0, () => ExplorerTabs.WindowTabs().Count)
            step("the window list still has them", 500, true, () => (WindowProvider._listTime := -100000, HungWindowIn(WindowProvider.List(), a)))
            step("a new tab isn't tried", 500, false, () => ExplorerTabs.Open(top, , b))
            TestRunner.True("HungWindows.still hung after all of them", !Win.Answers(a, 50))
            goesOn(a)
            TestRunner.Equal("HungWindows.answering again: the folder", FileManagers.ExplorerFolder(a), top "\Hung A")
            WinMinimize("ahk_id " program), Sleep(500), hang(program, 3000)
            step("a minimized window", 1000, "", () => (WindowProvider.Activate(program), ""))
            goesOn(program)
            TestRunner.True("HungWindows.restored once it goes on", TestUtil.WaitFor(() => WinGetMinMax("ahk_id " program) = 0, 3000))
            TestRunner.True("HungWindows.and in front", TestUtil.WaitFor(() => WinActive("ahk_id " program), 3000))
            front(), hang(program, 3000)
            step("a rename box", 1500, "", () => (AutoDate._OnRename(), ""))
            goesOn(program)
            TestRunner.Equal("HungWindows.the box is as it was", ControlGetText("Edit1", "ahk_id " program), "Report.txt")
            front(), AutoDate._OnRename()
            TestRunner.True("HungWindows.answering again: the date is added", TestUtil.WaitFor(() => InStr(ControlGetText("Edit1", "ahk_id " program), AutoDate.Today()) > 0, 2000))
        } finally {
            AutoDate.Options := dateOptions, QuickSwitch.Options := switchOptions, WindowProvider._listTime := -100000
            try ProcessClose(appPid)
            for hwnd in [a, b]
                try WinClose("ahk_id " hwnd)
            Sleep(500)
            try DirDelete(top, true)
        }

        HungWindowIn(list, hwnd) {
            for window in list
                if (window.Hwnd = hwnd)
                    return true
            return false
        }
    }

    ; Real mouse clicks on a list in another process, whose timer keeps it busy 30 of every 100 ms (as ALTRun's while a dialog is open),
    ; each after a click into a box, as after searching (with the caret already in the list none was lost): with Win.KeepClicks each one
    ; arrives. Without it, printed for comparison, about a quarter is lost. Only on Windows CI: it moves the mouse
    static ListClicksReal() {
        eq := (n, a, e) => TestRunner.Equal("ListClicksReal." n, a, e)
        ; what doesn't need the mouse
        g := Gui(, "ALTRun list clicks"), list := g.AddListView("w300 h200 -Multi", ["Name"]), hwnd := list.Hwnd
        Win.KeepClicks(list)
        try {
            Win._ReleaseTaken(hwnd)
            eq("a release without a press: nothing to do", Win._waiting, "")
            Win._listDown[hwnd] := 1, Win._ReleaseTaken(hwnd), SetTimer(Win._releaseTimer, 0)
            DllCall("SetCapture", "Ptr", hwnd), Win._EndWait()
            eq("taken from the list: its capture is released", DllCall("GetCapture", "Ptr") " " Win._waiting.Tries, "0 1")
            DllCall("SetCapture", "Ptr", g.Hwnd), Win._EndWait()
            eq("another window's capture is left alone", DllCall("GetCapture", "Ptr") = g.Hwnd, true)
            DllCall("ReleaseCapture"), Win._listDown[hwnd] := 0, Win._EndWait()
            eq("the click came: over", Win._waiting, "")
            Win._listDown[hwnd] := 1, Win._ReleaseTaken(hwnd), Win._waiting.Tries := Win.ReleaseTries, Win._EndWait()
            eq("not for ever", Win._waiting, "")
        } finally
            SetTimer(Win._releaseTimer, 0), Win._waiting := "", g.Destroy()
        if (EnvGet("GITHUB_ACTIONS") != "true")
            return
        script := A_Temp "\ALTRunTestListClicks.ahk", clicked := A_Temp "\ALTRunTestListClicks.txt"
        CoordMode("Mouse", "Screen"), MouseGetPos(&mouseX, &mouseY)
        try {
            for keep in [0, 1] {
                try FileDelete(script)
                try FileDelete(clicked)
                FileAppend('#NoTrayIcon`n#Warn All, Off`n#Include ' A_ScriptDir '\..\Lib\Logger.ahk`n#Include ' A_ScriptDir '\..\Lib\TextTools.ahk`n#Include ' A_ScriptDir '\..\Lib\Util.ahk`n'
                    . 'g := Gui("+AlwaysOnTop -DPIScale", "ALTRun list clicks"), g.AddEdit("x0 y200 w300 h30")`n'
                    . 'lv := g.AddListView("x0 y0 w300 h200 -Hdr -Multi", ["Name"])`n'
                    . 'Loop 8`n    lv.Add(, "Row " A_Index)`n'
                    . (keep ? 'Win.KeepClicks(lv)`n' : '')
                    . 'lv.OnEvent("Click", (ctrl, row) => FileAppend(row, "' clicked '"))`n'
                    . 'SetTimer(Busy, 100), g.Show("x100 y100 w300 h260")`n'
                    . 'Busy() {`n    start := A_TickCount`n    while (A_TickCount - start < 30)`n        x := A_Index`n}`n', script, "UTF-8")
                Run('"' A_AhkPath '" /ErrorStdOut "' script '"', , , &pid)
                window := WinWait("ALTRun list clicks ahk_pid " pid, , 10)
                WinActivate("ahk_id " window), WinWaitActive("ahk_id " window, , 3), Sleep(300)
                WinGetClientPos(&x, &y, , , "ahk_id " window)
                wanted := "", lost := 0, before := 0, total := keep ? 50 : 20
                Loop total {
                    Click(x + 100, y + 215), Sleep(Random(120, 220))
                    row := Mod(A_Index, 2) ? 1 : 5, wanted .= row
                    MouseMove(x + 40, y + 8 + (row - 1) * 18, 0), Click("Down"), Sleep(Random(10, 80)), Click("Up"), Sleep(160)
                    arrived := FileExist(clicked) ? FileGetSize(clicked) : 0
                    lost += arrived = before, before := arrived
                }
                try ProcessClose(pid)
                ProcessWaitClose(pid, 3)
                FileAppend("INFO ListClicksReal " (keep ? "with" : "without") " KeepClicks: " lost " of " total " clicks not there 160 ms later`n", "*")
                if keep
                    eq("each click arrives", lost, 0), eq("once, on its row", FileExist(clicked) ? FileRead(clicked) : "", wanted)
            }
        } finally {
            MouseMove(mouseX, mouseY, 0)
            try FileDelete(script)
            try FileDelete(clicked)
        }
    }

    ; A file chosen for a real dialog of another process (#1010): an Open dialog goes to its folder and gets its name, still open; OK then gives
    ; that file. In Documents, which the address bar shows by its name, the whole path. A Save As keeps its name, a folder picker gets
    ; none. Wine's dialogs differ, so only on Windows
    static DialogPickFile() {
        eq := (n, a, e) => TestRunner.Equal("DialogPickFile." n, a, e)
        eq("not a dialog", FileDialogs.IsOpenDialog(A_ScriptHwnd), false)
        if DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            return
        folder := A_Temp "\ALTRun pick file test"
        try DirDelete(folder, true)
        DirCreate(folder)
        folder := TestRunner.LongPath(folder)
        sample := folder "\Pick sample 1.txt", inDocuments := A_MyDocuments "\ALTRun pick sample 2.txt"
        helper := A_Temp "\ALTRunTestPickFile.ahk", result := A_Temp "\ALTRunTestPickFile.txt"
        FileAppend("x", sample)
        try FileDelete(inDocuments)
        FileAppend("x", inDocuments)
        try {
            for case_ in [{Name: "open", Options: "", File: sample, Box: "Pick sample 1", Chosen: sample}
                , {Name: "open several", Options: "M", File: sample, Box: "Pick sample 1", Chosen: sample}
                , {Name: "open in Documents", Options: "", File: inDocuments, Box: "", Chosen: inDocuments}
                , {Name: "save", Options: "S", File: sample, Box: "Report 2026", Chosen: ""}
                , {Name: "folder", Options: "D", File: sample, Chosen: ""}] {
                try FileDelete(helper)
                try FileDelete(result)
                FileAppend('#NoTrayIcon`nr := FileSelect("' case_.Options '", A_WinDir' (case_.Options = "S" ? ' "\Report 2026.txt"' : "") ', "Pick probe")`n'
                    . 'FileAppend(IsObject(r) ? (r.Length ? r[1] : "") : r, "' result '", "UTF-8")`n', helper, "UTF-8")
                Run('"' A_AhkPath '" "' helper '"', , , &dialogPid)
                dialog := WinWait("Pick probe ahk_class #32770 ahk_pid " dialogPid, , 10)
                isOpen := "", box := "no dialog", shown := "", chosen := "still open", took := 0
                if dialog {
                    WinActivate("ahk_id " dialog), WinWaitActive("ahk_id " dialog, , 3), Sleep(300)
                    try eq(case_.Name ": the file name box isn't the address bar", FileDialogs.IsAddressBar(ControlGetHwnd("Edit1", "ahk_id " dialog)), false)
                    isOpen := FileDialogs.IsOpenDialog(dialog), took := A_TickCount
                    FileDialogs.PickFile(case_.File, dialog)
                    took := A_TickCount - took
                    TestUtil.WaitFor(() => !IsObject(DialogList._child), 8000)   ; the file selected in the list
                    Sleep(200)
                    box := "the dialog closed"
                    try box := ControlGetText("Edit1", "ahk_id " dialog)
                    shown := FileDialogs.DialogFolder(dialog)
                    if (case_.Chosen != "") {
                        DllCall("SendMessageTimeoutW", "Ptr", dialog, "UInt", 0x111, "Ptr", 1, "Ptr", 0, "UInt", 0x2, "UInt", 3000, "Ptr", 0)   ; OK
                        ProcessWaitClose(dialogPid, 5)
                        try chosen := FileRead(result, "UTF-8")
                    }
                }
                if ProcessExist(dialogPid)
                    try ProcessClose(dialogPid)
                FileAppend("INFO DialogPickFile " case_.Name ": " took " ms, box [" box "], shows [" shown "]`n", "*")
                eq(case_.Name ": told as an Open dialog", isOpen, case_.Chosen != "")
                if (case_.Name = "open in Documents")                       ; the name alone where the address bar shows the path
                    TestRunner.True("DialogPickFile.open in Documents: the file in the box [" box "]", box = inDocuments || RegExReplace(box, "\.txt$") = "ALTRun pick sample 2")
                else if (case_.Options = "D")                               ; Windows puts the folder's own name there
                    TestRunner.True("DialogPickFile.folder: not the file in the box [" box "]", !InStr(box, "Pick sample"))
                else
                    eq(case_.Name ": the file name box", RegExReplace(box, "\.txt$"), case_.Box)   ; without the extension when Windows hides them
                if (case_.Chosen != "")
                    eq(case_.Name ": OK chooses the file", chosen, case_.Chosen)
                else
                    eq(case_.Name ": in the file's folder", shown, folder)
            }
        } finally {
            try FileDelete(inDocuments)
            try DirDelete(folder, true)
            try FileDelete(helper)
            try FileDelete(result)
        }
    }

    ; Another thread can also hide the panel while a jump clears the search and lists the folders again (#1010: "String has no property
    ; named Hwnd"). A file row chosen, the panel hidden at each step of that: no error. Also hidden and shown for another dialog
    ; meanwhile (the same controls, _spare): that dialog's folders stay as they are. An error with the panel still there comes through
    static QuickSwitchPanelHiddenAfterJump() {
        eq := (n, a, e) => TestRunner.Equal("QuickSwitchPanelHiddenAfterJump." n, a, e)
        dialog := Gui(, "QuickSwitch hidden after a jump dialog"), other := Gui(, "QuickSwitch hidden after a jump other dialog")
        steps := ["_Layout", "_SizeList", "RowIcon"], saved := Map()
        for step in steps
            saved[step] := QuickSwitchPanel.GetOwnPropDesc(step)
        savedOptions := QuickSwitch.Options, savedTimer := QuickSwitch._placeTimer, savedPick := FileDialogs.GetOwnPropDesc("PickFile")
        savedFolders := QuickSwitchPanel.GetOwnPropDesc("_Folders")
        folders := [{Path: "C:\First", Group: "open", Tag: "Explorer"}, {Path: "C:\Second", Group: "open", Tag: "Explorer"}]
        otherFolders := [{Path: "C:\Other", Group: "open", Tag: "Explorer"}]
        jumps := {Count: 0}
        ; step called: the panel is hidden after it (or before, for the row icon: while the rows are added)
        breakAt(step, action) {
            original := saved[step].Call, done := false
            QuickSwitchPanel.DefineProp(step, {Call: (this, args*) => (result := original(this, args*), done ? 0 : (done := true, action()), result)})
        }
        choose() {
            err := ""
            try QuickSwitchPanel._PanelJump(1)
            catch as e
                err := e.Message
            for step in steps
                QuickSwitchPanel.DefineProp(step, saved[step])
            return err
        }
        prepare() {
            QuickSwitchPanel._BuildPanel(dialog.Hwnd), QuickSwitchPanel._PlacePanel(dialog.Hwnd)
            QuickSwitchPanel._panelSearch.Value := "sample"
            QuickSwitchPanel._ShowFolders([{Path: "C:\First\sample.txt", Group: "search", IsFile: true, Tag: "file"}])
        }
        try {
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [])
            QuickSwitch._placeTimer := () => 0
            FileDialogs.DefineProp("PickFile", {Call: (*) => jumps.Count++})
            QuickSwitchPanel.DefineProp("_Folders", {Call: (this, hwnd) => hwnd = other.Hwnd ? otherFolders : folders})
            dialog.Show("x150 y120 w500 h300"), other.Show("x200 y160 w500 h300 NA"), WinWaitActive("ahk_id " dialog.Hwnd, , 3)
            prepare()
            err := choose()
            eq("not hidden: the search empty, the folders back", err " | " QuickSwitchPanel._panelSearch.Value " | " QuickSwitchPanel._panelList.GetCount(), " |  | 2")
            for step in steps {
                prepare(), breakAt(step, () => QuickSwitchPanel.HidePanel())
                err := choose()
                eq("hidden in " step ": no error, the panel stays hidden", err " | " (IsObject(QuickSwitchPanel._panel) ? "shown" : "hidden"), " | hidden")
            }
            for step in steps {
                prepare(), breakAt(step, () => QuickSwitchPanel._BuildPanel(other.Hwnd))
                err := choose()
                eq("another dialog's panel in " step ": its folders", err " | " (QuickSwitchPanel._panelFor = other.Hwnd) " " QuickSwitchPanel._panelList.GetCount() " "
                    . QuickSwitchPanel._panelList.GetText(1, 2) " " QuickSwitchPanel._panelFolders.Length, " | 1 1 C:\Other 1")
            }
            prepare(), breakAt("_SizeList", () => QuickSwitchPanel._panel := "")   ; not by HidePanel: a real error
            panel := QuickSwitchPanel._panel, err := choose(), QuickSwitchPanel._panel := panel
            TestRunner.True("QuickSwitchPanelHiddenAfterJump.an error with the panel still there comes through", InStr(err, "Hwnd") > 0)
            eq("each file row jumped", jumps.Count, 8)
        } finally {
            for step in steps
                QuickSwitchPanel.DefineProp(step, saved[step])
            FileDialogs.DefineProp("PickFile", savedPick), QuickSwitchPanel.DefineProp("_Folders", savedFolders)
            QuickSwitchPanel.HidePanel()
            QuickSwitch.Options := savedOptions, QuickSwitch._placeTimer := savedTimer
            dialog.Destroy(), other.Destroy()
        }
    }

    ; Another thread can hide the panel while it is placed (the dialog closed or went to the back, from a timer or a window event): its
    ; controls are gone then. Placing used to go on with them: "String has no method Move" in _ResizePanel (CI 12-14). Hidden while the
    ; layout is read and while the panel is resized; an error of the placing itself, with the panel still there, still comes through
    static QuickSwitchPanelHiddenWhilePlacing() {
        eq := (n, a, e) => TestRunner.Equal("QuickSwitchPanelHiddenWhilePlacing." n, a, e)
        dialog := Gui(, "QuickSwitch hidden while placing dialog")
        saved := [QuickSwitch.Options, QuickSwitch._placeTimer, QuickSwitchPanel.GetOwnPropDesc("_Layout"), QuickSwitchPanel.GetOwnPropDesc("_ResizePanel")]
        layout := saved[3].Call, resize := saved[4].Call
        try {
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [])
            QuickSwitch._placeTimer := () => 0
            dialog.Show("x150 y120 w500 h300"), WinWaitActive("ahk_id " dialog.Hwnd, , 3)
            place := () => (QuickSwitchPanel._panelWidth := 1, QuickSwitchPanel._PlacePanel(dialog.Hwnd))   ; a new width: placing resizes the panel
            result := () => (IsObject(QuickSwitchPanel._panel) ? "shown" : "hidden") " " QuickSwitchPanel._placing
            for step in ["_Layout", "_ResizePanel"] {
                QuickSwitchPanel._BuildPanel(dialog.Hwnd), QuickSwitchPanel._PlacePanel(dialog.Hwnd)
                if (step = "_Layout")                                       ; hidden after the panel was found and before it is resized
                    QuickSwitchPanel.DefineProp("_Layout", {Call: (this, rect) => (r := layout(this, rect), QuickSwitchPanel.HidePanel(), r)})
                else
                    QuickSwitchPanel.DefineProp("_ResizePanel", {Call: (this, width) => (QuickSwitchPanel.HidePanel(), resize(this, width))})
                err := ""
                try place()
                catch as e
                    err := e.Message
                QuickSwitchPanel.DefineProp(step, saved[step = "_Layout" ? 3 : 4])
                eq("hidden during " step ": no error, the panel stays hidden", err " | " result(), " | hidden 0")
            }
            ; the panel still there: an error while placing comes through as before
            QuickSwitchPanel._BuildPanel(dialog.Hwnd), QuickSwitchPanel._PlacePanel(dialog.Hwnd)
            QuickSwitchPanel.DefineProp("_ResizePanel", {Call: (this, width) => (QuickSwitchPanel._panelSearch := "", resize(this, width))})
            err := ""
            try place()
            catch as e
                err := e.Message
            QuickSwitchPanel.DefineProp("_ResizePanel", saved[4])
            eq("an error with the panel still there comes through", (InStr(err, "Move") > 0) " " QuickSwitchPanel._placing, "1 0")
        } finally {
            QuickSwitchPanel.DefineProp("_Layout", saved[3]), QuickSwitchPanel.DefineProp("_ResizePanel", saved[4])
            QuickSwitchPanel.HidePanel()
            QuickSwitch.Options := saved[1], QuickSwitch._placeTimer := saved[2]
            dialog.Destroy()
        }
    }

    ; A check still running holds back the next one (a timer doesn't start again until its last run is over; the first AutoSwitch after
    ; a dialog opens took up to 2.6 s on Windows CI). A switch to Explorer and back meanwhile was seen as the dialog staying in front,
    ; so it didn't jump (QuickSwitchCheck "activate 1", now and then): the windows the foreground events reported count as if checked
    static QuickSwitchMissedForeground() {
        eq := (n, a, e) => TestRunner.Equal("QuickSwitchMissedForeground." n, a, e)
        dialog := Gui(, "QuickSwitch missed foreground dialog"), explorer := 0, atom := 0
        hInst := DllCall("GetModuleHandle", "Ptr", 0, "Ptr"), className := Buffer(64), StrPut("CabinetWClass", className)
        saved := [QuickSwitch.Options, QuickSwitch._checkTimer, QuickSwitch._foreground, QuickSwitch._foregroundAt, QuickSwitch._fromManager, QuickSwitch._checkedForeground, QuickSwitch._loggedForeground, QuickSwitch._settleTimer, QuickSwitch._openDialog]
        try {
            QuickSwitch.Options := Map("AutoSwitch", 1, "RecentFolders", 0, "Favorites", [])
            QuickSwitch._checkTimer := () => 0, QuickSwitch._settleTimer := () => 0    ; the check doesn't run between the events (held back)
            wc := Buffer(80, 0)                                                 ; WNDCLASSEXW: a window of Explorer's class (FileManagers.IsFileManager)
            NumPut("UInt", 80, wc, 0), NumPut("Ptr", DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "user32", "Ptr"), "AStr", "DefWindowProcW", "Ptr"), wc, 8)
            NumPut("Ptr", hInst, wc, 24), NumPut("Ptr", className.Ptr, wc, 64)
            atom := DllCall("RegisterClassExW", "Ptr", wc, "UShort")
            explorer := DllCall("CreateWindowExW", "UInt", 0, "Ptr", className, "Str", "Fake Explorer", "UInt", 0x10CF0000, "Int", 60, "Int", 60, "Int", 300, "Int", 200, "Ptr", 0, "Ptr", 0, "Ptr", hInst, "Ptr", 0, "Ptr")
            eq("a window of Explorer's class", FileManagers.IsFileManager(explorer), true)
            dialog.Show("x120 y120 w300 h200"), WinWaitActive("ahk_id " dialog.Hwnd, , 3)
            QuickSwitch._Check()                                                ; the dialog in front, checked
            QuickSwitch._fromManager := false
            QuickSwitch._OnEvent(0, 3, explorer, 0, 0, 0, 0)                    ; Explorer came to the front...
            QuickSwitch._OnEvent(0, 3, dialog.Hwnd, 0, 0, 0, 0)                 ; ...and the dialog again, before a check ran
            QuickSwitch._Check()
            eq("from Explorer, though no check saw it in front", QuickSwitch._fromManager, true)
            eq("the dialog is the window in front", QuickSwitch._foreground = dialog.Hwnd, true)
            QuickSwitch._fromManager := false                                  ; nothing in between: the dialog stays, no switch
            QuickSwitch._OnEvent(0, 3, dialog.Hwnd, 0, 0, 0, 0)
            QuickSwitch._Check()
            eq("no window in between: no switch", QuickSwitch._fromManager, false)

            ; A new Explorer window is in front before it is shown (AppInn #148): looked at again once it is shown
            checks := 0, QuickSwitch._checkTimer := () => checks++, QuickSwitch._openDialog := dialog.Hwnd
            polled() => (checks := 0, QuickSwitch._CheckForeground(), Sleep(60), checks)
            DllCall("ShowWindow", "Ptr", explorer, "Int", 0)
            DllCall("SetForegroundWindow", "Ptr", explorer)
            eq("hidden, and in front", DllCall("GetForegroundWindow", "Ptr") = explorer && !DllCall("IsWindowVisible", "Ptr", explorer), true)
            QuickSwitch._Check()
            eq("hidden: a passing window", QuickSwitch._foreground = dialog.Hwnd, true)
            eq("still hidden: not checked again", polled(), 0)
            DllCall("ShowWindow", "Ptr", explorer, "Int", 8)                    ; SW_SHOWNA: no foreground event
            eq("shown: checked again", polled(), 1)
            eq("once", polled(), 0)
            QuickSwitch._Check()
            eq("shown: the window in front", QuickSwitch._foreground = explorer, true)
            WinActivate("ahk_id " dialog.Hwnd), WinWaitActive("ahk_id " dialog.Hwnd, , 3)
            QuickSwitch._Check()
            eq("back to the dialog: from Explorer", QuickSwitch._fromManager, true)

            ; A window that may be a dialog, its title not set yet (Blender's): looked at once more after its events are watched, once
            GroupAdd("ALTRunBlenderDialogs", "QuickSwitch missed foreground dialog"), QuickSwitch._UnwatchWindow()
            checked() => (checks := 0, QuickSwitch._Check(), Sleep(QuickSwitch.CheckDelayMs + 60), checks)
            eq("may be a dialog: once more", checked(), 1)
            eq("watched already: not again", checked(), 0)
        } finally {
            QuickSwitch._cameToFront := []
            QuickSwitch._UnwatchWindow()
            QuickSwitch.Options := saved[1], QuickSwitch._checkTimer := saved[2], QuickSwitch._foreground := saved[3], QuickSwitch._foregroundAt := saved[4]
            QuickSwitch._fromManager := saved[5], QuickSwitch._checkedForeground := saved[6], QuickSwitch._loggedForeground := saved[7], QuickSwitch._settleTimer := saved[8]
            QuickSwitch._openDialog := saved[9]
            if explorer
                DllCall("DestroyWindow", "Ptr", explorer)
            if atom
                DllCall("UnregisterClassW", "Ptr", className, "Ptr", hInst)
            dialog.Destroy()
        }
    }

    ; A panel menu (the star, a right-click on the list) puts ALTRun's hidden window in front, as the menu's owner. The check that the
    ; foreground event starts can run while the menu is still open (a timer, during the menu's loop): it closed the panel and forgot the
    ; dialog, so after Esc nothing brought the dialog back and typing went nowhere (QuickSwitchCheck "menu click + esc", now and then)
    static QuickSwitchMenuKeepsDialog() {
        eq := (n, a, e) => TestRunner.Equal("QuickSwitchMenuKeepsDialog." n, a, e)
        dialog := Gui(, "QuickSwitch menu test dialog"), panel := Gui("-Caption +ToolWindow")
        saved := [QuickSwitchPanel._panel, QuickSwitchPanel._panelFor, QuickSwitch._foreground, QuickSwitch._foregroundAt, QuickSwitch._fromManager]
        try {
            dialog.Show("x100 y100 w300 h200"), WinWaitActive("ahk_id " dialog.Hwnd, , 3)
            QuickSwitchPanel._panel := panel, QuickSwitchPanel._panelFor := dialog.Hwnd
            QuickSwitchFavorites._menuFor := dialog.Hwnd                    ; as while ShowMenuBelow / the row menu shows its menu
            DllCall("SetForegroundWindow", "Ptr", A_ScriptHwnd)
            eq("the hidden window in front", DllCall("GetForegroundWindow", "Ptr") = A_ScriptHwnd, true)
            QuickSwitch._Check()
            eq("check while the menu is open: the panel's dialog", QuickSwitchPanel._panelFor, dialog.Hwnd)
            eq("check while the menu is open: the panel", IsObject(QuickSwitchPanel._panel), true)
            ; closed with Esc: the dialog noted before the menu comes back to the front, also when the panel has gone meanwhile
            QuickSwitchFavorites._menuFor := 0, QuickSwitchPanel._panelFor := 0
            QuickSwitchFavorites._DialogAfterMenu(dialog.Hwnd)
            eq("after the menu: the dialog in front", DllCall("GetForegroundWindow", "Ptr") = dialog.Hwnd, true)
        } finally {
            QuickSwitchFavorites._menuFor := 0
            QuickSwitchPanel._panel := saved[1], QuickSwitchPanel._panelFor := saved[2]
            QuickSwitch._foreground := saved[3], QuickSwitch._foregroundAt := saved[4], QuickSwitch._fromManager := saved[5]
            QuickSwitch._UnwatchWindow()
            try panel.Destroy()
            dialog.Destroy()
        }
    }

    static QuickSwitchFavorites() {
        eq := (n, a, e) => TestRunner.Equal("QuickSwitchFavorites." n, a, e)
        savedOptions := QuickSwitch.Options, savedFile := AppSettings.File
        AppSettings.File := A_Temp "\ALTRun-favorites-test.json"
        try {
            eq("default", AppSettings.Defaults()["Extensions"]["QuickSwitch"]["Favorites"].Length, 0)
            QuickSwitch.Options := Map("RecentFolders", 0)
            eq("no setting", QuickSwitchFavorites.Favorites().Length "|" QuickSwitchFavorites.IsFavorite("C:\Docs"), "0|0")
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", ["%TEMP%\ALTRun Fav\", "", "D:"])
            eq("listed", QuickSwitchFavorites.Favorites()[1] "|" QuickSwitchFavorites.Favorites()[3], A_Temp "\ALTRun Fav|D:\")
            eq("is favorite", QuickSwitchFavorites.IsFavorite(StrUpper(A_Temp) "\alt" "run fav\") "|" QuickSwitchFavorites.IsFavorite("D:\"), "1|1")
            eq("not a favorite", QuickSwitchFavorites.IsFavorite("D:\Other") "|" QuickSwitchFavorites.IsFavorite(""), "0|0")
            favoriteRows := 0                                                  ; the favorites are in the star menu, not in the panel's list
            for entry in QuickSwitchFavorites.MenuFolders(false)
                favoriteRows += (entry.Group = "favorite")
            eq("not in the panel list", favoriteRows, 0)
            found := QuickSwitchPanel.SearchBase([{Path: "D:\", Group: "open"}, {Path: "C:\Work", Group: "open"}])   ; the panel's search finds them, first
            eq("searched first, once", found.Length "|" found[1].Path "|" found[1].Group "|" found[1].Tag "|" found[2].Group "|" found[3].Path
                , "3|" A_Temp "\ALTRun Fav|favorite|" I18n.T("QuickSwitch.TagFavorite") "|favorite|C:\Work")
            eq("add twice", QuickSwitchFavorites.AddFavorite(A_Temp "\ALTRun Fav"), false)
            eq("add empty", QuickSwitchFavorites.AddFavorite(""), false)
            eq("add", QuickSwitchFavorites.AddFavorite("E:\Projects\") "|" QuickSwitch.Options["Favorites"][4], "1|E:\Projects")
            eq("saved", FileExist(AppSettings.File) != "", true)
            eq("remove", QuickSwitchFavorites.RemoveFavorite(A_Temp "\ALTRun Fav") "|" QuickSwitch.Options["Favorites"].Length "|" QuickSwitch.Options["Favorites"][1], "1|3|")
            eq("remove missing", QuickSwitchFavorites.RemoveFavorite("X:\None"), false)
            QuickSwitch.Options := Map("RecentFolders", 0)
            eq("add without the setting", QuickSwitchFavorites.AddFavorite("C:\Docs") "|" QuickSwitch.Options["Favorites"].Length, "1|1")
            eq("row icons", QuickSwitchPanel.RowIcon({Path: "C:\A", Group: "favorite"}) QuickSwitchPanel.RowIcon({Path: "C:\A", Group: "open"})
                . QuickSwitchPanel.RowIcon({Path: "C:\A.txt", Group: "search", IsFile: true}), "312")
            menuRoot := A_Temp "\ALTRun Fav Menu"                             ; the star menu: one level of subfolders, hidden ones left out
            try DirDelete(menuRoot, true)
            for name in ["Gamma", "Alpha", "Beta", "Hidden", "Alpha\Deep"]
                DirCreate(menuRoot "\" name)
            FileSetAttrib("+H", menuRoot "\Hidden", "D")
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [menuRoot, "", "\\server\share\Docs"])
            items := QuickSwitchFavorites.FavoritesMenuItems()
            names := ""
            for folder in items[1].Subfolders
                names .= (names = "" ? "" : "|") QuickSwitchPanel.FolderName(folder)
            eq("menu items", items.Length "|" items[1].Name "|" items[2].Path, "2|ALTRun Fav Menu|\\server\share\Docs")
            eq("menu subfolders, sorted by name", names "|" items[1].More "|" items[1].MoreAtLeast, "Alpha|Beta|Gamma|0|0")
            items := QuickSwitchFavorites.FavoritesMenuItems(2)
            eq("menu at most 2", items[1].Subfolders.Length "|" items[1].More, "2|1")
            items := QuickSwitchFavorites.FavoritesMenuItems(1, 2)                      ; reading stops after 2: "1+ more"
            eq("menu reads at most 2", items[1].Subfolders.Length "|" items[1].More "|" items[1].MoreAtLeast, "1|1|1")
            for name in ["Folder 10", "folder 2", "Folder 1"]                    ; as Explorer sorts: numbers by value, case ignored
                DirCreate(menuRoot "\Numbered\" name)
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [menuRoot "\Numbered"])
            names := ""
            for folder in QuickSwitchFavorites.FavoritesMenuItems()[1].Subfolders
                names .= (names = "" ? "" : "|") QuickSwitchPanel.FolderName(folder)
            eq("menu: numbers sorted by value", names, "Folder 1|folder 2|Folder 10")
            ; a favorite with 2000 subfolders: 500 read, the first 30 by name shown, "470+ more"; on NTFS (Windows) the 500 read are the
            ; first by name, created here in reverse order
            many := A_Temp "\ALTRun Fav Many"
            try DirDelete(many, true)
            Loop 2000
                DirCreate(many "\F" Format("{:04}", 2001 - A_Index))
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [many])
            start := Logger.Ms()
            items := QuickSwitchFavorites.FavoritesMenuItems()
            elapsed := Round(Logger.Ms() - start)
            start := Logger.Ms(), all := 0                                      ; for comparison: all 2000 read, as before
            Loop Files many "\*", "D"
                all++
            readAll := Round(Logger.Ms() - start, 1), names500 := ""
            Loop 500
                names500 .= (A_Index = 1 ? "" : "`n") many "\F" Format("{:04}", 501 - A_Index)
            start := Logger.Ms(), Sort(names500, "CLogical"), sortMs := Round(Logger.Ms() - start, 1)
            FileAppend("NOTE QuickSwitchFavorites: menu of a favorite with 2000 subfolders read in " elapsed " ms; reading all " all ": " readAll " ms; sorting 500 names: " sortMs " ms`n", "*")
            sorted := true
            Loop items[1].Subfolders.Length - 1
                sorted := sorted && StrCompare(items[1].Subfolders[A_Index], items[1].Subfolders[A_Index + 1]) < 0
            eq("2000 subfolders: 30 shown, sorted, 470+ more", items[1].Subfolders.Length "|" sorted "|" items[1].More "|" items[1].MoreAtLeast, "30|1|470|1")
            if (EnvGet("GITHUB_ACTIONS") = "true")
                eq("2000 subfolders: the first by name (NTFS)", QuickSwitchPanel.FolderName(items[1].Subfolders[1]) "|" QuickSwitchPanel.FolderName(items[1].Subfolders[30]), "F0001|F0030")
            eq("more text", I18n.T("QuickSwitch.MoreFolders", items[1].More (items[1].MoreAtLeast ? "+" : "")), StrReplace(I18n.T("QuickSwitch.MoreFolders", 0), "0", "470+"))
            try DirDelete(many, true)
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [menuRoot, "", "\\server\share\Docs"])
            items := QuickSwitchFavorites.FavoritesMenuItems()
            eq("menu: network folder not read", items[2].Subfolders.Length "|" items[2].More, "0|0")
            QuickSwitch.Options["FavoritesNoSubfolders"] := 1                  ; #687: the favorites only, no folder read, no submenu
            items := QuickSwitchFavorites.FavoritesMenuItems()
            flatMenu := QuickSwitchFavorites.BuildFavoritesMenu("")
            eq("no subfolders: favorites only, nothing read, no submenu", items.Length "|" items[1].Subfolders.Length "|" items[1].More "|" items[1].MoreAtLeast
                . "|" DllCall("GetSubMenu", "Ptr", flatMenu.Handle, "Int", 0, "Ptr"), "2|0|0|0|0")
            QuickSwitch.Options["FavoritesNoSubfolders"] := 0
            eq("subfolders again", QuickSwitchFavorites.FavoritesMenuItems()[1].Subfolders.Length > 0, true)
            eq("reads subfolders", QuickSwitchFavorites.ReadsSubfolders(A_Temp) "|" QuickSwitchFavorites.ReadsSubfolders("\\server\share") "|" QuickSwitchFavorites.ReadsSubfolders(""), "1|0|0")
            eq("menu label", QuickSwitchFavorites.MenuLabel("R&D"), "R&&D")
            eq("menu item jumps", QuickSwitchPanel.JumpTo.Bind(QuickSwitch, "C:\Docs").Call("Docs", 1, Menu()), "")   ; a menu passes its item name, position and menu
            picked := {Name: ""}                                               ; the drop-down (TrackPopupMenuEx without TPM_RETURNCMD) sends the script's window
            testMenu := Menu()                                                 ; the chosen item's WM_COMMAND: it runs the item, as with Menu.Show
            testMenu.Add("First", (name, *) => picked.Name := name)
            testMenu.Add("Second", (name, *) => picked.Name := name)
            itemId := DllCall("GetMenuItemID", "Ptr", testMenu.Handle, "Int", 1, "UInt")
            DllCall("PostMessage", "Ptr", A_ScriptHwnd, "UInt", 0x0111, "Ptr", itemId, "Ptr", 0)   ; WM_COMMAND
            Sleep(100)
            eq("drop-down runs the item", picked.Name, "Second")
            ; the menu as Windows has it (GetMenuString): a favorite with subfolders is a submenu whose default first item is the
            ; favorite itself, then the subfolders and a disabled "more"; & in a name stays a character; Add (the dialog's folder) and Edit
            DirCreate(menuRoot "\R&D Notes")
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [menuRoot, menuRoot "\R&D Notes"])
            savedMax := QuickSwitchFavorites.MaxSubfolders, QuickSwitchFavorites.MaxSubfolders := 2
            try {
                expected := QuickSwitchFavorites.FavoritesMenuItems()
                built := QuickSwitchFavorites.BuildFavoritesMenu("C:\Some Dialog Folder"), h := built.Handle   ; kept: the menu goes with its object
                text := (hm, pos) => (buf := Buffer(1024, 0), DllCall("GetMenuString", "Ptr", hm, "UInt", pos, "Ptr", buf, "Int", 512, "UInt", 0x400), StrGet(buf))
                count := (hm) => DllCall("GetMenuItemCount", "Ptr", hm, "Int")
                eq("menu: 2 favorites, a line, Add, Edit", count(h), 5)
                eq("menu: a favorite's label, its path on the right", text(h, 0), "ALTRun Fav Menu`t" Path.Compact(menuRoot))
                eq("menu: & stays a character (name and path)", text(h, 1), "R&&D Notes`t" StrReplace(Path.Compact(menuRoot "\R&D Notes"), "&", "&&"))
                eq("menu: no submenu without subfolders", DllCall("GetSubMenu", "Ptr", h, "Int", 1, "Ptr"), 0)
                eq("menu: add the dialog's folder", text(h, 3), I18n.T("QuickSwitch.AddDialogFolder", "Some Dialog Folder") "`tCtrl+D")
                eq("menu: edit", text(h, 4), I18n.T("QuickSwitch.EditFavorites"))
                sub := DllCall("GetSubMenu", "Ptr", h, "Int", 0, "Ptr")
                eq("submenu: the favorite, a line, 2 subfolders, more", count(sub), 5)
                eq("submenu: the favorite first, as the default item", text(sub, 0) "|" DllCall("GetMenuDefaultItem", "Ptr", sub, "UInt", 1, "UInt", 0, "Int"), text(h, 0) "|0")
                eq("submenu: the first subfolders by name", text(sub, 2) "|" text(sub, 3), QuickSwitchPanel.FolderName(expected[1].Subfolders[1]) "|" QuickSwitchPanel.FolderName(expected[1].Subfolders[2]))
                eq("submenu: more, disabled", text(sub, 4) "|" ((DllCall("GetMenuState", "Ptr", sub, "UInt", 4, "UInt", 0x400, "UInt") & 3) != 0)
                    , I18n.T("QuickSwitch.MoreFolders", expected[1].More) "|1")
                ; the ☆ menu runs the chosen item itself (TPM_RETURNCMD, see ShowMenuBelow): every item that does something has its ID's action
                itemId := (hm, pos) => DllCall("GetMenuItemID", "Ptr", hm, "Int", pos, "UInt")
                eq("menu actions: the favorite and 2 subfolders, the other favorite, Add, Edit", built.Actions.Count, 6)
                eq("menu actions: Edit, Add, a subfolder", built.Actions.Has(itemId(h, 4)) "|" built.Actions.Has(itemId(h, 3)) "|" built.Actions.Has(itemId(sub, 3)), "1|1|1")
                eq("menu actions: not the disabled more", built.Actions.Has(itemId(sub, 4)), false)
                built := QuickSwitchFavorites.BuildFavoritesMenu(menuRoot)
                eq("menu: no Add when the dialog's folder is a favorite", count(built.Handle), 4)
                QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [])
                built := QuickSwitchFavorites.BuildFavoritesMenu(""), h := built.Handle
                eq("menu without favorites: a disabled note, a line, Edit", count(h) "|" text(h, 0) "|" text(h, 2), "3|" I18n.T("QuickSwitch.NoFavorites") "|" I18n.T("QuickSwitch.EditFavorites"))
            } finally
                QuickSwitchFavorites.MaxSubfolders := savedMax
            try DirDelete(menuRoot, true)
            QuickSwitch.Options := Map("RecentFolders", 0, "Favorites", [])     ; in the panel: the star button right of the search box
            QuickSwitchPanel._BuildPanel(A_ScriptHwnd)
            eq("panel: star button", IsObject(QuickSwitchPanel._panelStar), true)
            QuickSwitchPanel._panelStar.GetPos(&starX, , &starW)
            QuickSwitchPanel._panelSearch.GetPos(&searchX, , &searchW)
            eq("panel: star right of the search box", searchX + searchW < starX && starX + starW <= QuickSwitchPanel._panelWidth, true)
            ink := QuickSwitchPanel.InkMiddle(QuickSwitchPanel._panelStar)         ; the star's ink: inside its picture
            eq("panel: the star's ink middle inside its picture", ink > 0 && ink < QuickSwitchPanel.StarSize(), true)
            if (NavIcons.FontName() != "") {                                    ; the magnifier left of the search box (only with an icon font)
                QuickSwitchPanel._panelIcon.GetPos(&iconX, , &iconW)
                eq("panel: search icon left of the search box", QuickSwitchPanel._panelIcon.Text "|" (iconX >= 0 && iconX + iconW < searchX), Chr(0xE721) "|1")
                ; on the text's middle (TextMiddle): a few pixels from the box's top, not below the box
                QuickSwitchPanel._panelIcon.GetPos(, &iconY), QuickSwitchPanel._panelSearch.GetPos(, &boxY, , &boxH)
                eq("panel: search icon level with the box", Abs(iconY - boxY) <= boxH // 2, true)
                eq("panel: glyph middles inside their lines", QuickSwitchPanel.GlyphMiddle(QuickSwitchPanel._panelSearch, Ord("H")) > 0 && QuickSwitchPanel.GlyphMiddle(QuickSwitchPanel._panelIcon, 0xE721) > 0, true)
            } else
                eq("panel: no icon font, no search icon", QuickSwitchPanel._panelIcon "|" searchX, "|" Win.Scale(10))
            QuickSwitchFavorites._ToggleFavorite("C:\Fav Test\", true)
            favoriteRows := 0
            for entry in QuickSwitchPanel._panelFolders
                favoriteRows += (entry.Group = "favorite")
            eq("panel: added, not listed", QuickSwitchFavorites.IsFavorite("C:\Fav Test") "|" favoriteRows, "1|0")
            QuickSwitchFavorites._ToggleFavorite("C:\Fav Test", false)
            eq("panel: removed", QuickSwitchFavorites.IsFavorite("C:\Fav Test"), 0)
            QuickSwitchPanel.HidePanel(), Hud.Hide()
            eq("panel: star and icon released", QuickSwitchPanel._panelStar "|" QuickSwitchPanel._panelIcon, "|")
        } finally {
            QuickSwitch.Options := savedOptions, AppSettings.File := savedFile
            try FileDelete(A_Temp "\ALTRun-favorites-test.json")
        }
    }

    ; One-click update: parsing GitHub's Release, SHA256, replacing files (with a fake program in a temporary folder, no download)
    static SelfUpdate() {
        eq := (n, a, e) => TestRunner.Equal("SelfUpdate." n, a, e)
        ok := (n, c) => TestRunner.True("SelfUpdate." n, c)
        ; GitHub's hourly limit (per IP address) gets a message people understand; other errors stay as they are
        reason := (message) => StrSplit(UpdateChecker.FailureText(message), "`n")[1]
        for pair in [["HTTP 403 rate limit exceeded", "Update.RateLimited"], ["HTTP 429 Too Many Requests", "Update.RateLimited"]
                   , ["Network error 12007", "Update.Offline"], ["Timed out after 30 s", "Update.Offline"], ["HTTP 502 Bad Gateway", "Update.ServerError"]
                   , ["HTTP 404 Not Found", "Update.NotFound"], ["SHA256 does not match (expected a, got b).", "Update.Corrupt"]
                   , ["Could not extract the downloaded package (exit code 1).", "Update.BadPackage"], ["Cannot find 'tag_name' in the GitHub response.", "Update.BadResponse"]
                   , ["The release 'test-latest' has no zip.", "Update.NotFound"], ["(5) Access is denied.", "Update.Unknown"]]
            eq("failure " pair[1] ": " pair[2], reason(pair[1]), I18n.T(pair[2]))
        eq("failure keeps the raw error as details", SubStr(UpdateChecker.FailureText("HTTP 404 Not Found"), -StrLen(I18n.T("Update.Detail", "HTTP 404 Not Found"))), I18n.T("Update.Detail", "HTTP 404 Not Found"))
        digest := "3779b0aedbd58a7bf235eab4c0cc52d3b4c9f3188cb98be38319837605cef017"
        response := '{"tag_name": "v2026.10.01", "html_url": "https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.01", "assets": ['
            . '{"name": "notes.txt", "browser_download_url": "https://x/notes.txt", "digest": null},'
            . '{"name": "ALTRun_v2026.10.01.zip", "url": "https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/704518218"'
            . ', "browser_download_url": "https://github.com/zhugecaomao/ALTRun/releases/download/2026.10.01/ALTRun_v2026.10.01.zip", "digest": "sha256:' StrUpper(digest) '"}]}'
        release := UpdateChecker.ParseRelease(response)
        eq("version", release.Version, "2026.10.01")
        eq("page", release.Page, "https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.01")
        eq("zip", release.ZipUrl, "https://github.com/zhugecaomao/ALTRun/releases/download/2026.10.01/ALTRun_v2026.10.01.zip")
        eq("sha256", release.Sha256, digest)
        eq("zip in the API", release.AssetUrl, "https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/704518218")
        eq("CNB mirror: the same tag and zip", release.MirrorUrl, "https://cnb.cool/altrun.ahk/ALTRun/-/releases/download/v2026.10.01/ALTRun_v2026.10.01.zip")
        sources := UpdateChecker.DownloadSources(release)
        eq("download sources: the mirror, the API, then the link", sources.Length "|" sources[1].Url "|" sources[1].Mirror "|" sources[2].Url "|" sources[3].Url
            , "3|" release.MirrorUrl "|1|" release.AssetUrl "|" release.ZipUrl)
        for tag in ["../x", "a b", "a/b", "x..y", "-x"]
            eq("CNB mirror: no address for the tag " tag, UpdateChecker.ParseRelease('{"tag_name": "' tag '", "assets": [{"name": "ALTRun_v2026.10.01.zip"}]}').MirrorUrl, "")
        release := UpdateChecker.ParseRelease('{"tag_name": "2026.10.01", "assets": [{"name": "ALTRun_v2026.10.01.zip", "browser_download_url": "https://x/a.zip", "digest": null}]}')
        eq("no digest", release.Sha256 "|" release.Page, "|" UpdateChecker.ReleasePage)
        ok("no digest -> no install", !UpdateChecker.CanInstall(release))
        ; Only addresses in this repository are opened / downloaded (Run would start anything)
        other := UpdateChecker.ParseRelease('{"tag_name": "2026.10.01", "html_url": "calc.exe", "assets": [{"name": "ALTRun_v2026.10.01.zip"'
            . ', "url": "https://api.github.com/repos/someone/ALTRun/releases/assets/1", "browser_download_url": "https://evil.example/ALTRun_v2026.10.01.zip", "digest": "sha256:' digest '"}]}')
        eq("foreign page ignored", other.Page, UpdateChecker.ReleasePage)
        eq("foreign zip ignored", other.ZipUrl "|" other.AssetUrl, "|")
        for address in ["https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/1/../../x", "https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/"]
            eq("API address that isn't an asset ignored: " address, UpdateChecker.ParseRelease('{"tag_name": "2026.10.01", "assets": [{"name": "ALTRun_v2026.10.01.zip", "url": "' address '"}]}').AssetUrl, "")
        ok("foreign zip -> no install", !UpdateChecker.CanInstall(other))
        eq("in repo", UpdateChecker.InRepo("https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.01"), true)
        eq("other repo", UpdateChecker.InRepo("https://github.com/zhugecaomao/ALTRunX/releases"), false)
        eq("tricks rejected", UpdateChecker.InRepo('https://github.com/zhugecaomao/ALTRun/../../x') || UpdateChecker.InRepo('https://github.com/zhugecaomao/ALTRun/" & calc'), false)
        eq("download folder", UpdateChecker.InRepo("https://github.com/zhugecaomao/ALTRun/releases/tag/x.zip", "releases/download/"), false)
        failed := false
        try UpdateChecker.ParseRelease('{"message": "API rate limit exceeded"}')
        catch
            failed := true
        ok("no tag throws", failed)
        ; The test build (tags/test-latest): the tag isn't a version, the zip's name has it; installed the same way
        test := UpdateChecker.ParseRelease('{"tag_name": "test-latest", "prerelease": true, "html_url": "https://github.com/zhugecaomao/ALTRun/releases/tag/test-latest", "assets": ['
            . '{"name": "ALTRun_v2026.12.02.2.zip", "url": "https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/9"'
            . ', "browser_download_url": "https://github.com/zhugecaomao/ALTRun/releases/download/test-latest/ALTRun_v2026.12.02.2.zip", "digest": "sha256:' digest '"}]}')
        eq("test build: version from the zip", test.Version, "2026.12.02.2")
        eq("test build: page, zip, SHA256", test.Page "|" test.ZipUrl "|" test.Sha256
            , "https://github.com/zhugecaomao/ALTRun/releases/tag/test-latest|https://github.com/zhugecaomao/ALTRun/releases/download/test-latest/ALTRun_v2026.12.02.2.zip|" digest)
        eq("test build: CNB mirror", test.MirrorUrl, "https://cnb.cool/altrun.ahk/ALTRun/-/releases/download/test-latest/ALTRun_v2026.12.02.2.zip")
        ; while a new test build is uploaded the old zip is still there, listed first: the newest is taken
        both := UpdateChecker.ParseRelease('{"tag_name": "test-latest", "assets": [{"name": "ALTRun_v2026.12.16.9.zip", "url": "https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/1"}'
            . ', {"name": "notes.txt"}, {"name": "ALTRun_v2026.12.16.10.zip", "url": "https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/2"}'
            . ', {"name": "ALTRun_v2026.12.16.2.zip", "url": "https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/3"}]}')
        eq("test build: two zips, the newest", both.Version "|" both.AssetUrl "|" both.MirrorUrl, "2026.12.16.10|https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/2|"
            . "https://cnb.cool/altrun.ahk/ALTRun/-/releases/download/test-latest/ALTRun_v2026.12.16.10.zip")
        eq("where it came from", test.Via "|" UpdateChecker.ParseMirror('{"tag": "2026.10.01", "zip": "ALTRun_v2026.10.01.zip"}').Via, "GitHub|CNB")
        eq("test build: newer than its release, older than the next", (UpdateChecker.Compare(test.Version, "2026.12.02") > 0) "|" (UpdateChecker.Compare(test.Version, "2026.12.05") < 0), "1|1")
        message := ""
        try UpdateChecker.ParseRelease('{"tag_name": "test-latest", "assets": [{"name": "notes.txt"}]}')
        catch as e
            message := e.Message
        eq("test build without its zip", message, "The release 'test-latest' has no zip.")
        ; The CNB mirror's release.json (GitHub out of reach): the zip and the page on CNB, nothing taken as an address from the file
        mirror := UpdateChecker.ParseMirror('{"tag": "test-latest", "version": "2026.12.02.2", "zip": "ALTRun_v2026.12.02.2.zip", "sha256": "' StrUpper(digest) '", "page": "calc.exe"}')
        eq("CNB: version, page, zip, SHA256", mirror.Version "|" mirror.Page "|" mirror.ZipUrl "|" mirror.Sha256
            , "2026.12.02.2|https://cnb.cool/altrun.ahk/ALTRun/-/releases/tag/test-latest|https://cnb.cool/altrun.ahk/ALTRun/-/releases/download/test-latest/ALTRun_v2026.12.02.2.zip|" digest)
        sources := UpdateChecker.DownloadSources(mirror)
        eq("CNB: downloaded from CNB only", sources.Length "|" sources[1].Url, "1|" mirror.ZipUrl)
        eq("CNB: no SHA256 -> no install", UpdateChecker.ParseMirror('{"tag": "2026.10.01", "zip": "ALTRun_v2026.10.01.zip", "sha256": "abc"}').Sha256, "")
        for bad in ['{"tag": "../x", "zip": "ALTRun_v2026.10.01.zip"}', '{"tag": "a b", "zip": "ALTRun_v2026.10.01.zip"}', '{"tag": "x..y", "zip": "ALTRun_v2026.10.01.zip"}'
                  , '{"tag": "2026.10.01", "zip": "../ALTRun_v2026.10.01.zip"}', '{"tag": "2026.10.01", "zip": "evil.zip"}', '{"tag": 1, "zip": "ALTRun_v1.zip"}', '[]'] {
            message := ""
            try UpdateChecker.ParseMirror(bad)
            catch as e
                message := e.Message
            eq("CNB: rejected " bad, message, "The CNB mirror's release.json has no zip.")
        }

        root := A_Temp "\ALTRun-selfupdate-test"
        try DirDelete(root, true)
        src := root "\new", dest := root "\app"
        write := (path, text) => (DirCreate(RegExReplace(path, "\\[^\\]+$")), FileAppend(text, path, "UTF-8-RAW"))
        read := (path) => FileExist(path) ? FileRead(path, "UTF-8") : "<missing>"
        write(root "\abc.txt", "abc")
        eq("sha256 file", UpdateChecker.Sha256File(root "\abc.txt"), "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad")
        ok("writable", UpdateChecker.IsWritable(root))
        tar := A_WinDir "\System32\tar.exe"                                ; extraction (tar.exe is built in since Windows 10; skipped when Wine lacks it)
        if FileExist(tar) {
            write(root "\pkg\ALTRun.exe", "exe"), write(root "\pkg\Resources\Lang\zh-CN.json", "{}")
            RunWait('"' tar '" -a -cf "' root '\pkg.zip" -C "' root '\pkg" ALTRun.exe Resources', , "Hide")
            UpdateChecker.Extract(root "\pkg.zip", root "\out")
            eq("extract", read(root "\out\ALTRun.exe") "|" read(root "\out\Resources\Lang\zh-CN.json"), "exe|{}")
        }

        write(src "\ALTRun.exe", "new exe")
        write(src "\Resources\Kanji.txt", "new kanji")
        write(src "\Resources\Themes\Dark.json", "{}")
        write(src "\Resources\SDL.dll", "still shipped")
        write(src "\README.md", "readme")
        write(dest "\ALTRun.exe", "old exe")
        write(dest "\ALTRun.exe.old", "stale")
        write(dest "\Data\ALTRun.json", "settings")
        write(dest "\Data\Knowledge.json", "learned")
        write(dest "\Resources\Kanji.txt", "old kanji")
        write(dest "\Resources\DOSBox.exe", "obsolete")
        write(dest "\Resources\Mine.txt", "user file")
        UpdateChecker.Apply(src, dest, "ALTRun.exe")
        eq("exe replaced", read(dest "\ALTRun.exe"), "new exe")
        eq("old exe kept as .old", read(dest "\ALTRun.exe.old"), "old exe")
        eq("resources updated", read(dest "\Resources\Kanji.txt") "|" read(dest "\Resources\Themes\Dark.json"), "new kanji|{}")
        eq("settings untouched", read(dest "\Data\ALTRun.json") "|" read(dest "\Data\Knowledge.json"), "settings|learned")
        eq("obsolete removed, user file kept", read(dest "\Resources\DOSBox.exe") "|" read(dest "\Resources\Mine.txt"), "<missing>|user file")
        eq("obsolete but still in the package: kept", read(dest "\Resources\SDL.dll"), "still shipped")
        eq("top-level file copied", read(dest "\README.md"), "readme")
        extra := ""
        Loop Files dest "\*", "D"
            if !(A_LoopFileName = "Resources" || A_LoopFileName = "Data")
                extra .= A_LoopFileName " "
        eq("no stray folders", extra, "")

        write(dest "\Launcher.exe", "renamed old")                          ; the user renamed ALTRun.exe
        FileDelete(dest "\ALTRun.exe")
        UpdateChecker.Apply(src, dest, "Launcher.exe")
        eq("renamed exe replaced", read(dest "\Launcher.exe") "|" read(dest "\Launcher.exe.old"), "new exe|renamed old")
        eq("no extra ALTRun.exe", read(dest "\ALTRun.exe"), "<missing>")

        ; the old program still runs (a picture pinned before the last update): it stays, the update goes on under another name
        running := FileOpen(dest "\Launcher.exe.old", "r -rwd")
        write(dest "\Launcher.exe.old2", "stale"), write(dest "\Launcher.exe.old-mine", "user file")
        UpdateChecker.Apply(src, dest, "Launcher.exe")
        eq("old program in use: updated all the same", read(dest "\Launcher.exe") "|" read(dest "\Launcher.exe.old2"), "new exe|new exe")
        eq("old program in use: left", UpdateChecker.DeleteOld(dest "\Launcher.exe") "|" (FileExist(dest "\Launcher.exe.old") != "") "|" read(dest "\Launcher.exe.old2"), "1|1|<missing>")
        running.Close()
        eq("old program ended: deleted", UpdateChecker.DeleteOld(dest "\Launcher.exe") "|" read(dest "\Launcher.exe.old") "|" read(dest "\Launcher.exe.old-mine"), "0|<missing>|user file")
        FileDelete(dest "\Launcher.exe.old-mine")
        ; the same with a program that really runs, through two updates
        FileCopy(A_AhkPath, dest "\Launcher.exe", true), write(root "\wait.ahk", "#NoTrayIcon`nPersistent()")
        Run('"' dest '\Launcher.exe" "' root '\wait.ahk"', , , &runs)
        try {
            UpdateChecker.Apply(src, dest, "Launcher.exe"), left := UpdateChecker.DeleteOld(dest "\Launcher.exe")
            UpdateChecker.Apply(src, dest, "Launcher.exe"), left .= "|" UpdateChecker.DeleteOld(dest "\Launcher.exe")
            eq("a running one: two updates", read(dest "\Launcher.exe") "|" left "|" (ProcessExist(runs) ? "runs" : "ended"), "new exe|1|1|runs")
        } finally ProcessClose(runs), ProcessWaitClose(runs, 5)
        eq("a running one: deleted once it ended", TestUtil.WaitFor(() => !UpdateChecker.DeleteOld(dest "\Launcher.exe")) ? 1 : 0, 1)

        FileDelete(src "\ALTRun.exe")
        failed := false
        try UpdateChecker.Apply(src, dest, "Launcher.exe")
        catch
            failed := true
        ok("package without exe throws", failed)
        eq("package without exe changes nothing", read(dest "\Launcher.exe") "|" read(dest "\Launcher.exe.old"), "new exe|<missing>")

        ; copying fails halfway (the target file is held exclusively by another program): overwritten files are put back, new files and folders deleted, the exe untouched
        try DirDelete(root, true)
        write(src "\ALTRun.exe", "new exe")
        write(src "\README.md", "new readme")
        write(src "\Resources\Kanji.txt", "new kanji")
        write(src "\Resources\New.txt", "new file")
        write(src "\Resources\Fonts\a.ttf", "font")
        write(dest "\ALTRun.exe", "old exe")
        write(dest "\README.md", "old readme")
        write(dest "\Resources\Kanji.txt", "old kanji")
        locked := FileOpen(dest "\Resources\Kanji.txt", "rw -rwd")
        failed := false
        try UpdateChecker.Apply(src, dest, "ALTRun.exe")
        catch
            failed := true
        locked.Close()
        ok("copy failure throws", failed)
        eq("copy failure: files restored", read(dest "\README.md") "|" read(dest "\Resources\Kanji.txt") "|" read(dest "\ALTRun.exe"), "old readme|old kanji|old exe")
        eq("copy failure: new files removed", read(dest "\Resources\New.txt") "|" read(dest "\Resources\Fonts\a.ttf") "|" (InStr(FileExist(dest "\Resources\Fonts"), "D") ? "dir" : "no dir"), "<missing>|<missing>|no dir")
        eq("copy failure: no .old, no backup left", read(dest "\ALTRun.exe.old") "|" (FileExist(src ".backup") ? "backup" : "none"), "<missing>|none")
        try DirDelete(root, true)
    }

    ; Background update checks: once a day, skipped versions, the update notice in the search window (no network: Pending is set directly)
    static UpdateNotice() {
        eq := (n, a, e) => TestRunner.Equal("UpdateNotice." n, a, e)
        ok := (n, c) => TestRunner.True("UpdateNotice." n, c)
        ok("due: never checked", UpdateChecker.IsDue("", "20260928120000"))
        ok("not due: 5 h", !UpdateChecker.IsDue("20260928070000", "20260928120000"))
        ok("due: 6 h", UpdateChecker.IsDue("20260928060000", "20260928120000"))
        ok("startup: due after 1 h", UpdateChecker.IsDue("20260928110000", "20260928120000", UpdateChecker.StartupHours))
        ok("startup: not due within 1 h", !UpdateChecker.IsDue("20260928113000", "20260928120000", UpdateChecker.StartupHours))
        ok("due: clock moved back", UpdateChecker.IsDue("20260929120000", "20260928120000"))
        ok("due: bad value", UpdateChecker.IsDue("garbage", "20260928120000"))
        ok("wanted: newer", UpdateChecker.IsWanted("2026.10.01", "2026.09.28", ""))
        ok("not wanted: same", !UpdateChecker.IsWanted("2026.09.28", "2026.09.28", ""))
        ok("not wanted: skipped", !UpdateChecker.IsWanted("2026.10.01", "2026.09.28", "2026.10.01"))
        ok("wanted: newer than skipped", UpdateChecker.IsWanted("2026.10.02", "2026.09.28", "2026.10.01"))

        ; the state file
        savedFile := UpdateChecker.StateFile
        root := A_Temp "\ALTRun-test-update-state"
        try DirDelete(root, true)
        UpdateChecker.StateFile := root "\Data\Update.json"
        savedProviders := ProviderRegistry.Providers
        ProviderRegistry.Providers := [SystemProvider]
        eq("state: empty", UpdateChecker.LoadState()["LastCheck"] "|" UpdateChecker.LoadState()["Skip"], "|")
        UpdateChecker.SaveState(Map("LastCheck", "20260928120000", "Skip", "2026.10.01"))
        state := UpdateChecker.LoadState()
        eq("state: saved", state["LastCheck"] "|" state["Skip"], "20260928120000|2026.10.01")

        ; no new version: no results in the empty search box
        UpdateChecker.Pending := ""
        eq("no update: empty query", ProviderRegistry.Search("").Length, 0)
        eq("no update: item", UpdateChecker.PendingItem(), "")

        ; a new version: shown in the empty search box and for "update", before "Check for updates"
        release := {Version: "2026.10.02", Page: "https://x/notes", ZipUrl: "https://x/a.zip", Sha256: "ab"}
        UpdateChecker.SetPending(release)
        eq("mode (tests run the source)", release.Mode, "source")
        results := ProviderRegistry.Search("")
        eq("empty query: one item", results.Length, 1)
        eq("empty query: title", results[1].Title, "Update Available: ALTRun 2026.10.02")
        eq("empty query: provider", results[1].Provider, "System")
        ok("source hint", InStr(results[1].Subtitle, "git pull"))
        eq("actions: notes + skip", results[1].Actions.Length, 2)
        titles := ""
        for action in ResultActions.ListFor(results[1])
            titles .= action.Title "|"
        ok("action panel", InStr(titles, "Release Notes|Skip This Version|"))
        results := ProviderRegistry.Search("update")
        ok("search update: first", results.Length >= 2 && results[1].Title = "Update Available: ALTRun 2026.10.02")
        order := ""
        for item in results
            order .= (item.Uid = "system:CheckUpdate" || item.Uid = "system:UpdateTest") ? item.Uid "|" : ""
        eq("search update: the check before the test build", order, "system:CheckUpdate|system:UpdateTest|")
        results := ProviderRegistry.Search("update test")
        eq("search update test: the test build", results.Length ? results[1].Uid : "", "system:UpdateTest")
        ; Description on the right of the actions panel: in full when it fits, otherwise the name first (at most half) and the description gets the rest
        eq("hint fits", ResultRows.HintWidth(600, 120, 300, 12), 300)
        eq("hint shares the row", ResultRows.HintWidth(400, 120, 600, 12), 268)
        eq("long title keeps half", ResultRows.HintWidth(400, 500, 600, 12), 188)
        eq("no room", ResultRows.HintWidth(20, 100, 50, 12), 0)
        for mode, text in Map("install", "Install Update", "page", "Download Page", "scoop", "scoop update altrun", "winget", "winget upgrade")
            release.Mode := mode, ok("subtitle " mode, InStr(UpdateChecker.PendingItem().Subtitle, text))

        ; skip this version: no longer shown, noted in the state file
        UpdateChecker.SkipVersion("2026.10.02")
        eq("skipped: no item", ProviderRegistry.Search("").Length, 0)
        eq("skipped: saved", UpdateChecker.LoadState()["Skip"], "2026.10.02")
        Hud.Hide()
        UpdateChecker.StateFile := savedFile
        ProviderRegistry.Providers := savedProviders
        try DirDelete(root, true)
    }

    ; Newer versions of the script library's scripts (ScriptUpdates): scripts.json, matching by content, the search row, updating with fake downloads
    static ScriptLibraryUpdates() {
        eq := (n, a, e) => TestRunner.Equal("ScriptUpdates." n, a, e)
        ok := (n, c) => TestRunner.True("ScriptUpdates." n, c)
        root := A_Temp "\ALTRun-test-script-updates"
        try DirDelete(root, true)
        DirCreate(root "\Scripts")
        root := TestRunner.LongPath(root)
        sha(text) => (FileAppend(text, root "\hash.tmp", "UTF-8-RAW"), hash := UpdateChecker.Sha256File(root "\hash.tmp"), FileDelete(root "\hash.tmp"), hash)
        oldText := "; @altrun.title    Demo`r`n; @altrun.network  none`r`n; @altrun.version  2026.12.01`r`nMsgBox(1)`r`n"
        newText := "; @altrun.title    Demo`r`n; @altrun.network  api.example.com`r`n; @altrun.version  2026.12.20`r`nMsgBox(2)`r`n"
        oldSha := sha(oldText), newSha := sha(newText)
        raw := "https://raw.githubusercontent.com/zhugecaomao/ALTRun/abc/docs/scripts/Demo.ahk"
        mirror := "https://cnb.cool/altrun.ahk/ALTRun/-/git/raw/main/docs/scripts/Demo.ahk"
        entry(file, version, hash, extra := "") => '{"file": "' file '", "title": "Demo", "version": "' version '", "network": "api.example.com", "sha256": "' hash '"'
            . ', "url": "' raw '", "mirror": "' mirror '", "known": ["' oldSha '", "' hash '"]' extra '}'

        ; scripts.json: entries that aren't right are left out; only this repository's raw files and its CNB mirror are downloaded
        manifest := ScriptUpdates.ParseManifest('{"format": 1, "scripts": [' entry("Demo.ahk", "2026.12.20", newSha)
            . ', ' entry("../evil.ahk", "2026.12.20", newSha) ', ' entry("Sub/x.ahk", "2026.12.20", newSha) ', ' entry("notes.txt", "2026.12.20", newSha)
            . ', ' entry("Bad.ahk", "latest", newSha) ', ' entry("Short.ahk", "2026.12.20", "abc") ', ' entry("Min.ahk", "2026.12.20", newSha, ', "min_altrun": "soon"')
            . ', {"file": "Foreign.ahk", "version": "2026.12.20", "sha256": "' newSha '", "url": "https://example.com/Foreign.ahk", "mirror": "https://cnb.cool/altrun.ahk/ALTRun/-/git/raw/../../x"}]}')
        names := ""
        for name in manifest
            names .= name "|"
        eq("manifest: only the right entries", names, "Demo.ahk|")
        demo := manifest["demo.AHK"]
        eq("manifest: case-insensitive names, addresses in order", demo.Version "|" demo.Urls.Length "|" demo.Urls[1] "|" demo.Urls[2], "2026.12.20|2|" raw "|" mirror)
        eq("manifest: known contents", demo.Known.Has(oldSha) "|" demo.Network, "1|api.example.com")
        for text in ['{"format": 2, "scripts": []}', '{"scripts": []}', '[]']
            try {
                ScriptUpdates.ParseManifest(text)
                ok("manifest: refused " text, false)
            } catch
                ok("manifest: refused " text, true)
        eq("source: raw file of the repository", ScriptUpdates.IsSource(raw) "|" ScriptUpdates.IsSource("https://raw.githubusercontent.com/zhugecaomao/ALTRunX/a.ahk"), "1|0")
        eq("source: tricks refused", ScriptUpdates.IsSource(raw "/../x") || ScriptUpdates.IsSource(raw ' x') || ScriptUpdates.IsSource(""), false)

        ; the content decides, not the version line; the other line endings count as the same content
        FileAppend(oldText, root "\Scripts\Demo.ahk", "UTF-8-RAW")
        hashes := ScriptUpdates.Hashes(root "\Scripts\Demo.ahk")
        eq("hashes: as it is and with LF", hashes.Length "|" (hashes[1] = oldSha) "|" (hashes[2] = sha(StrReplace(oldText, "`r`n", "`n"))), "2|1|1")
        FileAppend(StrReplace(oldText, "`r`n", "`n"), root "\lf.ahk", "UTF-8-RAW")
        eq("classify: old copy saved with LF", ScriptUpdates.Classify(root "\lf.ahk", demo), "old")
        FileAppend(oldText "; my change`r`n", root "\changed.ahk", "UTF-8-RAW")
        eq("classify: changed here", ScriptUpdates.Classify(root "\changed.ahk", demo), "changed")
        FileAppend(newText, root "\new.ahk", "UTF-8-RAW")
        eq("classify: the newest", ScriptUpdates.Classify(root "\new.ahk", demo), "current")
        eq("classify: unreadable", ScriptUpdates.Classify(root "\missing.ahk", demo), "")
        FileAppend("", root "\empty.ahk")
        eq("hashes: empty file", ScriptUpdates.Hashes(root "\empty.ahk")[1], "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855")

        script(file, meta) => {Name: file, Path: root "\" file, Title: "Demo", Meta: meta}
        found(scripts, current := "2026.12.09", skip := "") {
            text := ""
            for item in ScriptUpdates.Find(scripts, manifest, current, skip)
                text .= item.Script.Path "=" (item.Changed ? "changed" : "update") "|"
            return text
        }
        demoScript := script("Scripts\Demo.ahk", Map("version", "2026.12.01", "network", "none"))
        demoScript.Name := "Demo.ahk"
        eq("find: unchanged old copy", found([demoScript]), demoScript.Path "=update|")
        changed := script("changed.ahk", Map()), changed.Name := "Demo.ahk"
        eq("find: changed copy, no version line", found([changed]), changed.Path "=changed|")
        same := script("changed.ahk", Map("version", "2026.12.20")), same.Name := "Demo.ahk"
        eq("find: same version here (changed after the update)", found([same]), "")
        newer := script("changed.ahk", Map("version", "2027.01.01")), newer.Name := "Demo.ahk"
        eq("find: newer here", found([newer]), "")
        current := script("new.ahk", Map()), current.Name := "Demo.ahk"
        eq("find: up to date", found([current]), "")
        moved := script("Scripts\Demo.ahk", Map("version", "2026.12.01")), moved.Name := "Tools\Demo.ahk", moved.FileName := "Demo.ahk"
        eq("find: moved into a subfolder (by file name, #975)", found([moved]), moved.Path "=update|")
        other := script("Scripts\Demo.ahk", Map()), other.Name := "Mine.ahk"
        eq("find: not a library script", found([other]), "")
        skip := Map("Demo.ahk", "2026.12.20")
        eq("find: version skipped", found([demoScript], , skip), "")
        skip["Demo.ahk"] := "2026.12.10"
        eq("find: an older version skipped", found([demoScript], , skip), demoScript.Path "=update|")
        demo.MinAltrun := "2027.01.01"
        eq("find: needs a newer ALTRun", found([demoScript]), "")
        eq("find: this ALTRun is new enough", found([demoScript], "2027.01.01"), demoScript.Path "=update|")
        demo.MinAltrun := ""

        eq("new hosts", PrefsListPages.JoinNames(ScriptUpdates.NewHosts("none", "a.com, b.com")), "a.com, b.com")
        eq("new hosts: only the added", PrefsListPages.JoinNames(ScriptUpdates.NewHosts("A.com", "a.com, b.com")), "b.com")
        eq("new hosts: fewer", ScriptUpdates.NewHosts("a.com, b.com", "none").Length, 0)

        ; the search window row, Preferences → Scripts, skipping (Update.json), updating with fake downloads
        settings := AppSettings.Feature("Scripts")
        saved := {Enabled: settings["Enabled"], Folder: ScriptProvider.Folder, Scripts: ScriptProvider.Scripts, Pending: ScriptUpdates.Pending
            , State: UpdateChecker.StateFile, Ask: ScriptUpdates.AskFn, Notify: ScriptUpdates.NotifyFn, Report: ScriptUpdates.ReportFn
            , Request: HttpGet.NewRequest, Poll: HttpGet.PollMs, Providers: ProviderRegistry.Providers, Update: UpdateChecker.Pending}
        fakes := [], asked := [], notes := [], reports := []
        try {
            settings["Enabled"] := 1, UpdateChecker.Pending := ""
            ScriptProvider.Folder := root "\Scripts", ScriptProvider.Load()
            UpdateChecker.StateFile := root "\Update.json"
            ScriptUpdates.AskFn := (text) => (asked.Push(text), "Yes")
            ScriptUpdates.NotifyFn := (text, ms) => notes.Push(text)
            ScriptUpdates.ReportFn := (text) => reports.Push(text)
            HttpGet.NewRequest := () => (fakes.Push(r := FakeHttpRequest()), r)
            HttpGet.PollMs := 10
            ProviderRegistry.Providers := [SystemProvider, ScriptProvider]
            eq("library script found", IsObject(ScriptUpdates.LibraryScripts()), true)

            ; the check reads scripts.json in the background
            ScriptUpdates.Pending := []
            ok("check: started", ScriptUpdates.CheckInBackground())
            eq("check: scripts.json on the website", fakes.Length ? fakes[1].Url : "", "https://zhugecaomao.github.io/ALTRun/scripts.json")
            fakes[1].status := 200, fakes[1].responseText := '{"format": 1, "scripts": [' entry("Demo.ahk", "2026.12.20", newSha) ']}', fakes[1].readyState := 4
            TestUtil.WaitFor(() => ScriptUpdates.Pending.Length)
            eq("check: found", ScriptUpdates.Pending.Length ? ScriptUpdates.Pending[1].Entry.Version : "", "2026.12.20")

            ; a manual check reads scripts.json too, "update test" as well (ALTRun's own release info is faked here)
            fetchSaved := UpdateChecker.GetOwnPropDesc("FetchAsync"), fetched := []
            UpdateChecker.DefineProp("FetchAsync", {Call: (this, done, fail, isTest := false, fresh := false) => (fetched.Push(isTest ? "test" : "release"), 0)})
            try {
                for isTest in [false, true] {
                    n := fakes.Length, UpdateChecker._checking := false
                    UpdateChecker.Check(false, isTest)
                    eq("check" (isTest ? " test" : "") ": scripts.json too", (fakes.Length = n + 1 ? fakes[n + 1].Url : "") "|" (fetched.Length ? fetched[fetched.Length] : "")
                        , "https://zhugecaomao.github.io/ALTRun/scripts.json|" (isTest ? "test" : "release"))
                    if (fakes.Length = n + 1) {
                        fakes[n + 1].status := 200, fakes[n + 1].responseText := '{"format": 1, "scripts": [' entry("Demo.ahk", "2026.12.20", newSha) ']}', fakes[n + 1].readyState := 4
                        TestUtil.WaitFor(() => !ScriptUpdates._checking)
                    }
                }
            } finally
                UpdateChecker.DefineProp("FetchAsync", fetchSaved), UpdateChecker._checking := false
            eq("check test: found", ScriptUpdates.Pending.Length ? ScriptUpdates.Pending[1].Entry.Version : "", "2026.12.20")

            results := ProviderRegistry.Search("")
            eq("row: in the empty search box", results.Length ? results[1].Title : "", "Script Update Available: Demo")
            ok("row: Enter updates", results.Length && InStr(results[1].Subtitle, ".bak"))
            eq("row: actions", results.Length ? results[1].Actions.Length : 0, 2)
            titles := ""
            for item in ProviderRegistry.Search("update")
                titles .= item.Title "|"
            ok("row: for 'update' too", InStr(titles, "Script Update Available: Demo|"))
            detail := PrefsListPages.ScriptDetail(ScriptProvider.Scripts[1])
            ok("Preferences: version and update", InStr(detail, I18n.T("Prefs.ScriptVersion", "2026.12.01")) && InStr(detail, I18n.T("Prefs.ScriptUpdate", "2026.12.20")))

            ; a changed copy is only said
            ScriptUpdates.Pending[1].Changed := true
            ok("row: changed copy not replaced", InStr(ProviderRegistry.Search("")[1].Subtitle, I18n.T("ScriptUpdate.ItemChanged")) = 1)
            ok("Preferences: changed copy", InStr(PrefsListPages.ScriptDetail(ScriptProvider.Scripts[1]), I18n.T("Prefs.ScriptChanged", "2026.12.20")))
            eq("install: nothing for a changed copy", ScriptUpdates.Install(), false)
            ScriptUpdates.Pending[1].Changed := false

            ; skip these versions: kept in Update.json next to ALTRun's own state
            pending := ScriptUpdates.Pending.Clone()
            UpdateChecker.SaveState(Map("LastCheck", "20261210120000", "Skip", "2026.12.01"))
            ScriptUpdates.Skip()
            state := UpdateChecker.LoadState()
            eq("skip: saved", state["LastCheck"] "|" state["Skip"] "|" (state["SkipScripts"].Has("demo.ahk") ? state["SkipScripts"]["demo.ahk"] : ""), "20261210120000|2026.12.01|2026.12.20")
            eq("skip: row gone", ProviderRegistry.Search("").Length, 0)
            ScriptUpdates.Pending := pending

            ; update: the raw file first; a failure there tries the mirror; checked, the old copy kept as .bak
            bytes(text) {
                size := StrPut(text, "UTF-8") - 1, data := Buffer(size + 1), StrPut(text, data, "UTF-8")
                body := ComObjArray(0x11, size)
                Loop size
                    body[A_Index - 1] := NumGet(data, A_Index - 1, "UChar")
                return body
            }
            n := fakes.Length
            ok("install: started", ScriptUpdates.Install())
            eq("install: asks about the new website first", asked.Length && InStr(asked[1], "api.example.com") > 0, true)
            eq("install: from the raw file", fakes.Length = n + 1 ? fakes[n + 1].Url : "", raw)
            eq("install: once at a time", ScriptUpdates.Install(), false)
            fakes[n + 1].status := 404, fakes[n + 1].statusText := "Not Found", fakes[n + 1].readyState := 4
            TestUtil.WaitFor(() => fakes.Length > n + 1)
            eq("install: then the mirror", fakes.Length > n + 1 ? fakes[n + 2].Url : "", mirror)
            fakes[n + 2].status := 200, fakes[n + 2].responseBody := bytes(newText), fakes[n + 2].readyState := 4
            TestUtil.WaitFor(() => notes.Length || reports.Length)
            eq("install: done", (notes.Length ? notes[1] : "") "|" reports.Length, I18n.T("ScriptUpdate.Done", "Demo 2026.12.20") "|0")
            eq("install: new content", FileRead(root "\Scripts\Demo.ahk", "UTF-8"), newText)
            eq("install: old copy kept", FileRead(root "\Scripts\Demo.ahk.bak", "UTF-8"), oldText)
            eq("install: no download left, row gone", FileExist(root "\Scripts\Demo.ahk.download") "|" ScriptUpdates.Pending.Length "|" ScriptUpdates._installing, "|0|0")
            eq("install: scripts read again", ScriptProvider.Scripts.Length ? ScriptProvider.Scripts[1].Meta["version"] : "", "2026.12.20")

            ; a wrong download isn't used; a copy changed since the check isn't replaced
            FileDelete(root "\Scripts\Demo.ahk"), FileAppend(oldText, root "\Scripts\Demo.ahk", "UTF-8-RAW"), ScriptProvider.Load()
            ScriptUpdates.Pending := ScriptUpdates.Find(ScriptProvider.Scripts, manifest, "2026.12.09")
            ScriptUpdates.Pending[1].Entry.Urls := [raw]
            asked.Length := 0, notes.Length := 0, n := fakes.Length
            ScriptUpdates.Install()
            fakes[n + 1].status := 200, fakes[n + 1].responseBody := bytes("tampered"), fakes[n + 1].readyState := 4
            TestUtil.WaitFor(() => reports.Length)
            ok("wrong checksum: reported", reports.Length && InStr(reports[1], I18n.T("Update.Corrupt")))
            eq("wrong checksum: unchanged", FileRead(root "\Scripts\Demo.ahk", "UTF-8") "|" FileExist(root "\Scripts\Demo.ahk.download"), oldText "|")
            FileAppend(newText, root "\fresh.download", "UTF-8-RAW")
            FileAppend("; edited`r`n", root "\Scripts\Demo.ahk", "UTF-8-RAW")
            try {
                ScriptUpdates.Replace(root "\fresh.download", {Script: ScriptProvider.Scripts[1], Entry: demo})
                ok("changed meanwhile: not replaced", false)
            } catch
                ok("changed meanwhile: not replaced", InStr(FileRead(root "\Scripts\Demo.ahk", "UTF-8"), "; edited"))

            ; nothing to compare: the Scripts extension off, or no library script
            settings["Enabled"] := 0
            eq("off: not checked", ScriptUpdates.LibraryScripts() "|" ScriptUpdates.CheckInBackground(), "|0")
            eq("off: no row", ScriptUpdates.PendingItem(), "")
            settings["Enabled"] := 1
            FileDelete(root "\Scripts\*.*"), FileAppend("; @altrun.title Mine`r`nMsgBox(1)`r`n", root "\Scripts\Mine.ahk", "UTF-8-RAW"), ScriptProvider.Load()
            eq("own scripts only: not checked", ScriptUpdates.LibraryScripts(), "")
        } finally {
            settings["Enabled"] := saved.Enabled, ScriptProvider.Folder := saved.Folder, ScriptProvider.Scripts := saved.Scripts
            ScriptUpdates.Pending := saved.Pending, ScriptUpdates._installing := false, ScriptUpdates._checking := false
            UpdateChecker.StateFile := saved.State, ScriptUpdates.AskFn := saved.Ask, ScriptUpdates.NotifyFn := saved.Notify, ScriptUpdates.ReportFn := saved.Report
            HttpGet.NewRequest := saved.Request, HttpGet.PollMs := saved.Poll, ProviderRegistry.Providers := saved.Providers, UpdateChecker.Pending := saved.Update
            try DirDelete(root, true)
        }
    }

    ; snippet placeholders
    static SnippetPlaceholders() {
        eq := (n, a, e) => TestRunner.Equal("Placeholders." n, a, e)
        ok := (n, c) => TestRunner.True("Placeholders." n, c)
        eq("date format", SnippetProvider.Expand("{date:yyyy}"), FormatTime(, "yyyy"))
        eq("date plus", SnippetProvider.Expand("{date+7:yyyyMMdd}"), FormatTime(DateAdd(A_Now, 7, "Days"), "yyyyMMdd"))
        eq("date minus", SnippetProvider.Expand("x {date-1:yyyyMMdd} y"), "x " FormatTime(DateAdd(A_Now, -1, "Days"), "yyyyMMdd") " y")
        eq("default date", SnippetProvider.Expand("{date}"), FormatTime(, AppSettings.Extension("AutoDate")["DateFormat"]))
        eq("time format", StrLen(SnippetProvider.Expand("{time:HH:mm:ss}")), 8)
        eq("cursor untouched", SnippetProvider.Expand("a{cursor}b"), "a{cursor}b")
        text := "Hi {cursor},`r`n`r`nThanks.`r`n`r`nBest regards,"
        eq("caret back: a line break is one step", SnippetProvider.CaretBack(&text) "|" text, "25|Hi ,`r`n`r`nThanks.`r`n`r`nBest regards,")
        text := "a{cursor}`nb"
        eq("caret back: LF only", SnippetProvider.CaretBack(&text) "|" text, "2|a`nb")
        text := "no cursor"
        eq("caret back: none", SnippetProvider.CaretBack(&text) "|" text, "0|no cursor")
        text := "a{cursor}b{cursor}c"
        eq("caret back: only the first {cursor}", SnippetProvider.CaretBack(&text) "|" text, "2|abc")
        text := "end{cursor}"
        eq("caret back: at the end", SnippetProvider.CaretBack(&text), 0)
        uuids := SnippetProvider.Expand("{uuid} {uuid}")
        ok("uuid format", RegExMatch(uuids, "^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12} [0-9a-f-]{36}$"))
        ok("uuid different", StrSplit(uuids, " ")[1] != StrSplit(uuids, " ")[2])
        saved := ClipboardProvider.Entries
        ClipboardProvider.Entries := [Map("Text", "newest"), Map("Text", "previous"), Map("Text", "older")]
        eq("clipboard:1", SnippetProvider.Expand("[{clipboard:1}] [{clipboard:2}] [{clipboard:9}]"), "[previous] [older] []")
        ClipboardProvider.Entries := saved
        ; {enter} / {tab}: keys pressed between the parts (any case); other braces stay
        parts := SnippetProvider.KeyParts("Microsoft YaHei{Enter}")
        eq("keys: text then Enter", parts.Length "|" parts[1].Text "|" parts[1].Key "|" parts[2].Text "|" parts[2].Key, "2|Microsoft YaHei|Enter||")
        parts := SnippetProvider.KeyParts("{tab}a{TAB}b{x}{enter}c")
        joined := ""
        for part in parts
            joined .= "[" part.Text "/" part.Key "]"
        eq("keys: several, a key first, other braces stay", joined, "[/Tab][a/Tab][b{x}/Enter][c/]")
        eq("keys: none", SnippetProvider.KeyParts("plain`ntext").Length, 1)
        ; Line breaks alone after the last key are dropped (#798); anything else after it, and a text without keys, stays
        parts := SnippetProvider.KeyParts("Microsoft YaHei{enter}`r`n")
        eq("keys: trailing CRLF dropped", parts.Length "|" parts[1].Key "|" parts[2].Text, "2|Enter|")
        eq("keys: trailing line breaks dropped", SnippetProvider.KeyParts("a{tab}`n`n")[2].Text, "")
        eq("keys: text after the key stays", SnippetProvider.KeyParts("a{enter}`nb")[2].Text, "`nb")
        eq("keys: space after the key stays", SnippetProvider.KeyParts("a{enter} `n")[2].Text, " `n")
        eq("keys: line break before a key stays", SnippetProvider.KeyParts("a`n{enter}")[1].Text, "a`n")
        eq("keys: no key, line break stays", SnippetProvider.KeyParts("plain`n")[1].Text, "plain`n")
        parts := SnippetProvider.KeyParts("a{enter}{enter}")
        eq("keys: {enter}{enter} two keys", parts.Length "|" parts[2].Key "|" parts[3].Text, "3|Enter|")
        eq("keys: not expanded by Expand", SnippetProvider.Expand("a{enter}"), "a{enter}")
    }

    ; Snippet import / export: merge rules, header, auto expansion
    static SnippetImport() {
        eq := (n, a, e) => TestRunner.Equal("SnippetImport." n, a, e)
        snippets := [Map("Name", "Mail", "Keyword", "em", "Text", "old", "AutoExpand", 1)
            , Map("Name", "Address", "Keyword", "", "Text", "old address", "AutoExpand", 1)]
        rows := [["名称", "关键字", "正文", "自动展开"]
            , ["Mail (work)", "EM", "new@b.com", ""]                       ; same keyword (case-insensitive): updated
            , ["Address", "", "new address"]                               ; no keyword, same name: updated
            , ["", "sig", "Best regards`nCaomao", "0"]                     ; no name: the keyword is used; 0 = no auto expansion
            , ["", "", "  Line one  `nLine two"]                           ; no name or keyword: the first line of the text
            , ["Spaced", "two words", "x"]                                 ; a keyword with a space (auto expansion can't use it): auto expansion off
            , ["Empty", "e", "   "]]                                       ; no text: skipped
        result := SnippetProvider.ImportRows(rows, snippets, ";")
        eq("counts", result.Added "/" result.Updated "/" result.Skipped, "3/2/1")
        eq("updated by keyword", snippets[1]["Name"] "|" snippets[1]["Text"] "|" snippets[1]["Keyword"], "Mail (work)|new@b.com|EM")
        eq("updated by name", snippets[2]["Text"], "new address")
        eq("name from keyword", snippets[3]["Name"] "|" snippets[3]["AutoExpand"], "sig|0")
        eq("name from text", snippets[4]["Name"], "Line one")
        eq("keyword with a space", snippets[5]["AutoExpand"], 0)
        eq("total", snippets.Length, 5)
        eq("header only on the first row", SnippetProvider.ImportRows([["Mail", "m", "x"], ["Name", "k", "Text"]], [], ";").Added, 2)
        eq("header english", SnippetProvider.IsHeaderRow(["Name", "Keyword", "Text"]), true)
        eq("header japanese", SnippetProvider.IsHeaderRow(["名前", "キーワード", "本文", "自動"]), true)
        eq("not header", SnippetProvider.IsHeaderRow(["Mail", "em", "a@b.com"]), false)
        exported := SnippetProvider.ExportRows(snippets)
        eq("export header", SnippetProvider.IsHeaderRow(exported[1]), true)
        eq("export rows", exported.Length, 6)
        eq("export auto expand", exported[4][4], 0)
        again := []                                                         ; export then import: content unchanged
        SnippetProvider.ImportRows(DelimitedText.Parse(DelimitedText.ToCsv(exported)), again, ";")
        same := again.Length = snippets.Length
        for index, snippet in snippets
            for key in ["Name", "Keyword", "Text", "AutoExpand"]
                same := same && again[index][key] == snippet[key]
        eq("round trip", same, true)
    }

    ; Custom command import / export (#691): merge by name, the type from any language or the target, round trip
    static CommandImport() {
        eq := (n, a, e) => TestRunner.Equal("CommandImport." n, a, e)
        commands := [Map("Id", "cmdaaaa1", "Title", "Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "np", "ContentTypes", ["Text"])]
        rows := [["名称", "类型", "目标", "参数", "关键字"]
            , ["NOTEPAD", "file / program", "C:\Tools\notepad2.exe", "/b", "n2"]   ; same name (case-insensitive): updated, Id and content types kept
            , ["Projects", "文件夹", "D:\Projects\", "", "proj"]              ; a type name in Chinese
            , ["", "", "https://example.com/{query}", "", "ex"]               ; no type, an address: Url; no name: the address
            , ["", "", "C:\Tools\Paint.NET\paint.exe"]                      ; no type: File; no name: the file name without its extension
            , ["", "Folder", "D:\Music\"]                                      ; no name, a folder: its name
            , ["Ping", "Command", "cmd.exe", "/k ping {query}", "ping"]
            , ["Bad", "Strange", "www.example.org"]                            ; unknown type, an address: Url
            , ["Empty", "File", "   "]]                                        ; no target: skipped
        result := CustomCommandProvider.ImportRows(rows, commands)
        eq("counts", result.Added "/" result.Updated "/" result.Skipped, "6/1/1")
        first := commands[1]
        eq("updated", first["Title"] "|" first["Target"] "|" first["Arguments"] "|" first["Keyword"] "|" first["Id"] "|" first["ContentTypes"][1]
            , "NOTEPAD|C:\Tools\notepad2.exe|/b|n2|cmdaaaa1|Text")
        kinds := ""
        for command in commands
            kinds .= command["Type"] ":" command["Title"] "|"
        eq("types and names", kinds, "File:NOTEPAD|Folder:Projects|Url:https://example.com/{query}|File:paint|Folder:Music|Command:Ping|Url:Bad|")
        eq("new: no Id yet", commands[2].Has("Id"), false)                   ; given when saved (AppSettings.EnsureIds)
        eq("header english", CustomCommandProvider.IsHeaderRow(["Name", "Type", "Target"]), true)
        eq("header japanese", CustomCommandProvider.IsHeaderRow(["名前", "種類", "対象", "引数"]), true)
        eq("not header", CustomCommandProvider.IsHeaderRow(["Notepad", "File", "notepad.exe"]), false)
        eq("header only on the first row", CustomCommandProvider.ImportRows([["Notepad", "", "a.exe"], ["Name", "Type", "Target"]], []).Added, 2)
        exported := CustomCommandProvider.ExportRows(commands)
        eq("export header", CustomCommandProvider.IsHeaderRow(exported[1]) "|" exported.Length, "1|8")
        again := []                                                         ; export then import: content unchanged
        CustomCommandProvider.ImportRows(DelimitedText.Parse(DelimitedText.ToCsv(exported)), again)
        same := again.Length = commands.Length
        for index, command in commands
            for key in ["Title", "Type", "Target", "Arguments", "Keyword"]
                same := same && again[index][key] == command[key]
        eq("round trip", same, true)
    }

    ; A custom command's own icon: chosen with the icon button beside the title (no row of its own), a downloaded site icon or a file;
    ; relative paths start from the Data folder; a missing file falls back to the target's icon; the button's menu; import / export
    static CommandIcon() {
        eq := (n, a, e) => TestRunner.Equal("CommandIcon." n, a, e)
        root := A_Temp "\ALTRun-commandicon-test"
        try DirDelete(root, true)
        DirCreate(root "\data\Icons")
        FileAppend("x", root "\data\Icons\github.com.png"), FileAppend("x", root "\own.ico")
        savedDir := AppSettings.DataDir, savedLang := I18n.Lang
        AppSettings.DataDir := root "\data"
        I18n.Init("en")
        try {
            eq("user icon: none", WebSearchProvider.UserIcon("") "|" WebSearchProvider.UserIcon(' "" '), "|")
            eq("user icon: relative image -> thumbnail", WebSearchProvider.UserIcon("Icons\github.com.png"), "thumb:" root "\data\Icons\github.com.png")
            eq("user icon: full path .ico", WebSearchProvider.UserIcon(root "\own.ico"), root "\own.ico")
            eq("user icon: IconCache form as it is", WebSearchProvider.UserIcon("res:imageres.dll,-114"), "res:imageres.dll,-114")
            eq("user icon: missing file", WebSearchProvider.UserIcon("Icons\nope.png"), "")
            github := Map("Title", "ALTRun on GitHub", "Type", "Url", "Target", "https://github.com/zhugecaomao/ALTRun", "Keyword", "")
            eq("default: the browser's icon", CustomCommandProvider.IconOf(github) "|" CustomCommandProvider._ToItem(github, 0).Icon, "url:|url:")
            github["Icon"] := "Icons\github.com.png"
            eq("own icon in the results", CustomCommandProvider._ToItem(github, 0).Icon, "thumb:" root "\data\Icons\github.com.png")
            eq("own icon in the dialog", CustomCommandProvider.IconOf(github), "thumb:" root "\data\Icons\github.com.png")
            github["Icon"] := "Icons\deleted.png"
            eq("own icon gone: the default again", CustomCommandProvider._ToItem(github, 0).Icon, "url:")
            eq("settings link: gear", CustomCommandProvider.IconOf(Map("Type", "Url", "Target", "ms-settings:display")), "res:imageres.dll,-114")
            eq("no target yet: no icon", CustomCommandProvider.IconOf(Map("Type", "File", "Target", " ")), "")
            eq("site: a web page", CustomCommandProvider.IconSite(Map("Type", "Url", "Target", " https://jira.example.com/browse/{query} ")), "https://jira.example.com/browse/{query}")
            eq("site: not a web page", CustomCommandProvider.IconSite(Map("Type", "Url", "Target", "mailto:a@example.com")) "|" CustomCommandProvider.IconSite(Map("Type", "File", "Target", "https://x.example")), "|")
            eq("site: www. without the scheme -> https", CustomCommandProvider.IconSite(Map("Type", "Url", "Target", " www.google.com ")) "|" CustomCommandProvider.IconSite(Map("Type", "Url", "Target", "WWW.example.com/x")), "https://www.google.com|https://WWW.example.com/x")
            eq("site: www. but not a web address type, a bare domain, www. alone", CustomCommandProvider.IconSite(Map("Type", "File", "Target", "www.google.com")) "|" CustomCommandProvider.IconSite(Map("Type", "Url", "Target", "google.com")) "|" CustomCommandProvider.IconSite(Map("Type", "Url", "Target", "www.")), "||")

            fields := CustomCommandProvider.EditorFields()
            eq("the title field has the icon button", fields[1].Key "|" fields[1].Icon.Key, "Title|Icon")
            state := {Spec: fields[1].Icon, Value: ""}
            menuText(entries) {
                text := ""
                for entry in entries
                    text .= (text = "" ? "" : "|") (entry.Label = "" ? "-" : entry.Label (entry.Enabled ? "" : " (off)"))
                return text
            }
            eq("menu: default icon, a web page", menuText(ItemEditor.IconMenu(state, Map("Type", "Url", "Target", "https://github.com/x")))
                , "Default icon (off)|-|Choose Icon File...|Download Site Icon|Use Default Icon (off)")
            state.Value := "Icons\R&D.png"
            eq("menu: own icon, not a web page", menuText(ItemEditor.IconMenu(state, Map("Type", "File", "Target", "notepad.exe")))
                , "Icons\R&&D.png (off)|-|Choose Icon File...|Download Site Icon (off)|Use Default Icon")
            edited := Map("Title", "x", "Icon", "old.ico")
            ItemEditor.PutIcon(edited, state)
            eq("saved: the chosen icon", edited["Icon"], "Icons\R&D.png")
            state.Value := ""
            ItemEditor.PutIcon(edited, state)
            eq("saved: the default icon removes the key", edited.Has("Icon"), false)
            eq("relative to the Data folder", ItemEditor.DataRelative(root "\data\Icons\a.png", root "\data") "|" ItemEditor.DataRelative(root "\data\Icons\a.png", root "\data\"), "Icons\a.png|Icons\a.png")
            eq("outside the Data folder: as it is", ItemEditor.DataRelative(root "\data2\a.png", root "\data") "|" ItemEditor.DataRelative(root "\data", root "\data"), root "\data2\a.png|" root "\data")

            size := IconCache.Size
            hIcon := IconCache.LoadAt(A_WinDir "\System32\cmd.exe", 16)
            eq("16 px icon, not cached, Size unchanged", (hIcon != 0) "|" IconCache.IconWidth(hIcon) "|" IconCache.Size, "1|16|" size)
            if hIcon
                DllCall("DestroyIcon", "Ptr", hIcon)

            commands := [Map("Id", "cmdaaaa1", "Title", "GitHub", "Type", "Url", "Target", "https://github.com", "Icon", "Icons\github.com.png")]
            result := CustomCommandProvider.ImportRows([["GitHub", "Url", "https://github.com/zhugecaomao"]   ; no icon in the row: the icon stays
                , ["Jira", "Url", "https://jira.example.com", "", "j", "Icons\jira.png"]], commands)
            eq("import: counts", result.Added "/" result.Updated, "1/1")
            eq("import: icon kept, icon read", commands[1]["Icon"] "|" commands[2]["Icon"] "|" commands[2]["Keyword"], "Icons\github.com.png|Icons\jira.png|j")
            exported := CustomCommandProvider.ExportRows(commands)
            eq("export: an icon column", exported[1].Length "|" exported[1][6] "|" exported[2][6], "6|Icon|Icons\github.com.png")
            again := []
            CustomCommandProvider.ImportRows(DelimitedText.Parse(DelimitedText.ToCsv(exported)), again)
            eq("round trip", again[1]["Icon"] "|" again[2]["Icon"], "Icons\github.com.png|Icons\jira.png")
            noIcon := []
            CustomCommandProvider.ImportRows([["Notepad", "File", "notepad.exe"]], noIcon)
            eq("import: no icon, no key", noIcon[1].Has("Icon"), false)
        } finally {
            AppSettings.DataDir := savedDir
            I18n.Init(savedLang)
            try DirDelete(root, true)
        }
    }

    ; Web search import / export (#691): merge by name, Ids for new engines, several addresses in one cell, round trip
    static WebSearchImport() {
        eq := (n, a, e) => TestRunner.Equal("WebSearchImport." n, a, e)
        engines := [Map("Id", "google", "Keyword", "g", "Title", "Google", "Url", "https://www.google.com/search?q={query}", "Icon", "")
            , Map("Id", "gh", "Keyword", "gh", "Title", "GitHub", "Url", "https://github.com/search?q={query}", "Icon", "")]
        rows := DelimitedText.Parse('Name,Keyword,URL,Id,Icon`r`n'
            . 'google,gg,https://www.google.com/search?q={query}&hl=en,,`r`n'                 ; same name: keyword and URL updated, Id kept
            . 'Git Hub Code,gh,"https://github.com/search?q={query}&type=code",,`r`n'     ; keyword gh: Id gh is taken -> gh2
            . ',jira,https://jira.example.com/browse/{query},,C:\Icons\jira.ico`r`n'    ; no name: the keyword
            . 'Both,"b, 两","https://a.example/?q={query}`r`nhttps://b.example/?q={query}",,`r`n'   ; two addresses in one cell
            . 'No URL,nu,,,`r`n'                                                       ; skipped
            . 'Mine,my,https://my.example/{query},myid,')
        result := WebSearchProvider.ImportRows(rows, engines)
        eq("counts", result.Added "/" result.Updated "/" result.Skipped, "4/1/1")
        eq("updated", engines[1]["Keyword"] "|" engines[1]["Url"] "|" engines[1]["Id"], "gg|https://www.google.com/search?q={query}&hl=en|google")
        eq("new Ids", engines[3]["Id"] "|" engines[4]["Id"] "|" engines[5]["Id"] "|" engines[6]["Id"], "gh2|jira|b|myid")
        eq("name from keyword, icon", engines[4]["Title"] "|" engines[4]["Icon"], "jira|C:\Icons\jira.ico")
        eq("two addresses", StrSplit(engines[5]["Url"], "`n", "`r").Length, 2)
        eq("an Id from no letters", WebSearchProvider.NewId("两", engines), "web")
        eq("header", WebSearchProvider.IsHeaderRow(["名称", "关键字", "网址"]) "|" WebSearchProvider.IsHeaderRow(["Google", "g", "https://x"]), "1|0")
        exported := WebSearchProvider.ExportRows(engines)
        again := []                                                         ; export then import: content unchanged
        WebSearchProvider.ImportRows(DelimitedText.Parse(DelimitedText.ToCsv(exported)), again)
        same := again.Length = engines.Length
        for index, engine in engines
            for key in ["Id", "Keyword", "Title", "Url", "Icon"]
                same := same && again[index][key] == engine[key]
        eq("round trip", same, true)
    }

    ; Web search edit dialog: no Id field; a new engine's Id is made from the keyword, an engine edited keeps its Id
    static WebSearchFillId() {
        eq := (n, a, e) => TestRunner.Equal("WebSearchFillId." n, a, e)
        hasId := false
        for field in WebSearchProvider.EditorFields()
            hasId := hasId || field.Key = "Id"
        eq("no Id field", hasId, false)
        google := Map("Id", "google", "Keyword", "g", "Title", "Google")
        gh := Map("Id", "gh", "Keyword", "gh", "Title", "GitHub")
        engines := [google, gh]
        added := Map("Id", "", "Keyword", "gh, ㅎ", "Title", "GitHub Code")
        eq("new: from the first keyword, unique", WebSearchProvider.FillId(added, engines), "gh2")
        eq("new: no letters", WebSearchProvider.FillId(Map("Id", " ", "Keyword", "两"), engines), "web")
        eq("new: no Id key", WebSearchProvider.FillId(Map("Keyword", "Wiki"), engines), "wiki")
        edited := Map("Id", "google", "Keyword", "gg", "Title", "Google")       ; keyword changed: the Id stays (Fallbacks use it)
        eq("kept", WebSearchProvider.FillId(edited, engines, google), "google")
        eq("trimmed", WebSearchProvider.FillId(Map("Id", " my-id ", "Keyword", "x"), engines), "my-id")
        cleared := Map("Id", "", "Keyword", "gh", "Title", "GitHub")            ; its own old Id doesn't count as taken
        eq("cleared: made again", WebSearchProvider.FillId(cleared, engines, gh), "gh")
    }

    ; Web search edit dialog: the icon is the icon button beside the title, as for custom commands (no row of its own)
    static WebSearchIconButton() {
        eq := (n, a, e) => TestRunner.Equal("WebSearchIconButton." n, a, e)
        fields := WebSearchProvider.EditorFields()
        keys := ""
        for field in fields
            keys .= (keys = "" ? "" : "|") field.Key
        eq("fields: no Icon row", keys, "Title|Keyword|Url")
        eq("the title field has the icon button", fields[1].Icon.Key, "Icon")
        eq("site: the first address", WebSearchProvider.IconSite(Map("Url", " https://a.example/?q={query}`r`nhttps://b.example/?q={query} ")), "https://a.example/?q={query}")
        eq("site: not a web page", WebSearchProvider.IconSite(Map("Url", "https://")) "|" WebSearchProvider.IconSite(Map("Url", "ftp://x.example")) "|" WebSearchProvider.IconSite(Map()), "||")
        root := A_Temp "\ALTRun-webicon-test"
        try DirDelete(root, true)
        DirCreate(root "\data\Icons")
        FileAppend("x", root "\data\Icons\a.example.png")
        savedDir := AppSettings.DataDir
        AppSettings.DataDir := root "\data"
        try {
            eq("preview: own icon", fields[1].Icon.Preview.Call(Map("Id", "x", "Icon", "Icons\a.example.png")), "thumb:" root "\data\Icons\a.example.png")
            eq("preview: no icon, not built-in: the browser's", fields[1].Icon.Preview.Call(Map("Id", "x", "Icon", "")), "url:")
            state := {Spec: fields[1].Icon, Value: ""}
            labels := ""
            for entry in ItemEditor.IconMenu(state, Map("Url", "https://a.example/?q={query}"))
                labels .= (labels = "" ? "" : "|") entry.Label (entry.HasOwnProp("Enabled") && !entry.Enabled ? " (off)" : "")
            eq("menu", labels, I18n.T("Editor.Icon.IsDefault") " (off)||" I18n.T("Editor.Icon.Choose") "|" I18n.T("Web.IconDownload") "|" I18n.T("Editor.Icon.UseDefault") " (off)")
        } finally {
            AppSettings.DataDir := savedDir
            try DirDelete(root, true)
        }
    }

    ; Web search edit dialog: "Test" beside the URL opens the addresses with the words asked for, as a search would (before saving)
    static WebSearchTestButton() {
        eq := (n, a, e) => TestRunner.Equal("WebSearchTestButton." n, a, e)
        urlField := WebSearchProvider.EditorFields()[3]
        eq("the URL field has the button", urlField.Key "|" urlField.Button[1].Label "|" HasMethod(urlField.Button[1].OnClick), "Url|" I18n.T("Web.Test") "|1")
        engine := Map("Url", "https://a.example/?q={query}`r`n`r`nhttps://b.example/s/{query}")
        eq("words: every address, encoded", WebSearchProvider.TestTarget(engine, " C# & 中 "), "https://a.example/?q=C%23%20%26%20%E4%B8%AD`nhttps://b.example/s/C%23%20%26%20%E4%B8%AD")
        eq("empty, no default: nothing to open", WebSearchProvider.TestTarget(engine, " "), "")
        eq("empty, a default", WebSearchProvider.TestTarget(Map("Url", "https://a.example/?q={query|weather}"), ""), "https://a.example/?q=weather")
        eq("empty, {query|}: opened with nothing", WebSearchProvider.TestTarget(Map("Url", "https://a.example/{query|}"), ""), "https://a.example/")
        eq("no address", WebSearchProvider.TestTarget(Map("Url", ""), "x") "|" WebSearchProvider.TestTarget(Map(), "x"), "|")
        saved := A_Clipboard
        try {
            A_Clipboard := ""
            eq("empty, clipboard default, clipboard empty", WebSearchProvider.TestTarget(Map("Url", "https://a.example/?q={query|clipboard}"), ""), "")
        } finally
            A_Clipboard := saved
    }

    ; Web search edit dialog: "Find URL..." finds the search address a website declares (OpenSearch, else a JSON-LD SearchAction)
    static WebSearchLookup() {
        eq := (n, a, e) => TestRunner.Equal("WebSearchLookup." n, a, e)
        labels := ""
        for button in WebSearchProvider.EditorFields()[3].Button
            labels .= button.Label "|"
        eq("URL buttons", labels, I18n.T("Web.Test") "|" I18n.T("Web.Lookup") "|")
        eq("site of the URL box", WebSearchProvider.SiteOf("https://www.example.com/s?q={query}`nhttps://b.example/") "|" WebSearchProvider.SiteOf("example.org") "|" WebSearchProvider.SiteOf("https://"), "www.example.com|example.org|")
        eq("opensearch: optional dropped, encodings set", WebSearchProvider.OpenSearchUrl("https://a.example/s?q={searchTerms}&p={startPage?}&ie={inputEncoding}&lang={language}")
            , "https://a.example/s?q={query}&ie=UTF-8&lang=*")
        eq("opensearch: in the path", WebSearchProvider.OpenSearchUrl("https://a.example/search/{searchTerms}/{startPage?}"), "https://a.example/search/{query}/")
        eq("opensearch: unknown parameter / no terms / not http", WebSearchProvider.OpenSearchUrl("https://a.example/?q={searchTerms}&x={google:baseURL}") "|"
            . WebSearchProvider.OpenSearchUrl("https://a.example/") "|" WebSearchProvider.OpenSearchUrl("ftp://a.example/{searchTerms}"), "||")
        xml := '<?xml version="1.0"?><OpenSearchDescription xmlns="http://a9.com/-/spec/opensearch/1.1/"><ShortName>Stack &amp; Co</ShortName>'
            . '<Url type="application/x-suggestions+json" template="https://a.example/suggest?q={searchTerms}"/>'
            . '<Url type="text/html" method="post" template="https://a.example/post"/>'
            . '<Url template="https://a.example/search?q={searchTerms}&amp;src=os" type="text/html"/></OpenSearchDescription>'
        found := WebSearchProvider.OpenSearchTemplate(xml)
        eq("opensearch description", found.Url "|" found.Title, "https://a.example/search?q={query}&src=os|Stack & Co")
        eq("opensearch: no html url", WebSearchProvider.OpenSearchTemplate('<Url type="application/rss+xml" template="https://a.example/rss?q={searchTerms}"/>'), "")
        html := '<head><link rel="search" type="application/opensearchdescription+xml" href="/opensearch.xml" title="A">'
            . '<link rel="search" href="/other"><link rel=stylesheet href=/a.css></head>'
        links := WebSearchProvider.SearchLinks(html, "https://www.example.com/home")
        eq("search links", links.Length "|" links[1], "1|https://www.example.com/opensearch.xml")
        ld := '<meta property="og:site_name" content="Example &amp; Co"><script type="application/ld+json">{"@context":"https://schema.org","@type":"WebSite",'
            . '"url":"https:\/\/b.example\/","potentialAction":{"@type":"SearchAction","target":"https:\/\/b.example\/find?k={search_term_string}&x=1",'
            . '"query-input":"required name=search_term_string"}}</script>'
        found := WebSearchProvider.SearchActionTemplate(ld)
        eq("SearchAction", found.Url "|" found.Title, "https://b.example/find?k={query}&x=1|Example & Co")
        eq("SearchAction: none", WebSearchProvider.SearchActionTemplate("<html></html>"), "")
        response(text, finalUrl := "") {
            body := Buffer(StrPut(text, "UTF-8")), StrPut(text, body, "UTF-8")
            return {Status: 200, Body: body, Size: body.Size - 1, Url: finalUrl}
        }
        notFound := {Status: 404, Body: Buffer(0), Size: 0, Url: ""}
        pages := Map("https://www.example.com/", response(html), "https://www.example.com/opensearch.xml", response(xml), "https://b.example/", response(ld))
        asked := []
        fetch := (target) => (asked.Push(target), pages.Has(target) ? pages[target] : notFound)
        found := WebSearchProvider.LookupSearch(" www.example.com ", fetch)
        eq("lookup: opensearch", found.Url "|" asked.Length, "https://a.example/search?q={query}&src=os|2")
        found := WebSearchProvider.LookupSearch("https://b.example/some/page", fetch)
        eq("lookup: SearchAction from the home page", found.Url "|" asked[asked.Length], "https://b.example/find?k={query}&x=1|https://b.example/")
        found := WebSearchProvider.LookupSearch("c.example", fetch)
        eq("lookup: none", found.HasOwnProp("Error") && InStr(found.Error, "https://c.example") > 0, true)
        offline(target) {
            throw Error("offline")
        }
        found := WebSearchProvider.LookupSearch("d.example", offline)
        eq("lookup: offline", found.Error, I18n.T("Web.Lookup.Offline", "https://d.example"))
        eq("lookup: not a site", WebSearchProvider.LookupSearch("https://", fetch).Error, I18n.T("Web.Lookup.BadSite"))

        ; Online only with the dialog still working: _Fetch waits handling messages (a timer runs meanwhile), stops when the dialog
        ; closes or after FetchTimeoutMs; _WhileOpen grays the button, ignores a second click, and gives "" when the dialog was closed
        boom(fetch) {
            throw Error("boom")
        }
        saved := [WebSearchProvider.NewRequest, WebSearchProvider.FetchTimeoutMs, WebSearchProvider.PollMs]
        fake := FakeWinHttp()
        WebSearchProvider.NewRequest := () => fake
        WebSearchProvider.PollMs := 10
        g := Gui(), button := g.AddButton("w80", "Find")
        try {
            ticks := 0
            SetTimer(() => ticks++, -1)
            got := WebSearchProvider._Fetch("https://a.example/")
            eq("fetch: asynchronous, a timer ran while waiting", fake.Async "|" fake.Polls "|" ticks, "1|3|1")
            eq("fetch: the response", got.Status "|" got.Size "|" StrGet(got.Body, got.Size, "UTF-8") "|" got.Url, "200|3|ABC|https://a.example/")
            fake := FakeWinHttp(), fake.Ready := 1000000
            message := ""
            try WebSearchProvider._Fetch("https://a.example/", () => fake.Polls < 3)
            catch as e
                message := e.Message
            eq("fetch: the dialog closed -> stopped", message "|" fake.Aborted "|" fake.Polls, "Cancelled|1|3")
            fake := FakeWinHttp(), fake.Ready := 1000000, WebSearchProvider.FetchTimeoutMs := 50
            message := ""
            try WebSearchProvider._Fetch("https://a.example/")
            catch as e
                message := e.Message
            eq("fetch: time limit", message "|" fake.Aborted, "Timed out|1")
            message := ""
            try WebSearchProvider._Fetch("https://a.example/", () => false)
            catch as e
                message := e.Message
            eq("fetch: the dialog already closed -> not sent", message, "Cancelled")

            WebSearchProvider.FetchTimeoutMs := saved[2]
            during := ""
            result := WebSearchProvider._WhileOpen(g, button, (fetch) => (during := button.Enabled "|" WebSearchProvider._busy "|"
                . (WebSearchProvider._WhileOpen(g, button, (*) => "second") = ""), {Url: "x"}))
            eq("while open: button grayed, busy, a second click ignored", during, "0|1|1")
            eq("while open: the result, button back, not busy", result.Url "|" button.Enabled "|" WebSearchProvider._busy, "x|1|0")
            result := WebSearchProvider._WhileOpen(g, "", boom)                ; no button is fine too
            eq("while open: an error becomes {Error}", result.HasOwnProp("Error") ? result.Error "|" WebSearchProvider._busy : "none", "boom|0")
            result := WebSearchProvider._WhileOpen(g, button, (fetch) => (g.Destroy(), {Url: "y"}))
            eq("while open: the dialog closed -> nothing", result "|" WebSearchProvider._busy, "|0")
        } finally {
            WebSearchProvider.NewRequest := saved[1], WebSearchProvider.FetchTimeoutMs := saved[2], WebSearchProvider.PollMs := saved[3]
            WebSearchProvider._busy := false
            try g.Destroy()
        }
    }

    ; Web Search page: fallback searches as a list with check boxes (FallbackList); the rows, the saved Ids and when to fill it again
    static WebSearchFallbackRows() {
        eq := (n, a, e) => TestRunner.Equal("WebSearchFallbackRows." n, a, e)
        show(rows) {
            text := ""
            for row in rows
                text .= (text = "" ? "" : "|") (row.Checked ? "+" : "-") row.Id "=" row.Label
            return text
        }
        files := I18n.T("Prefs.Fallbacks.Files")
        engines := [Map("Id", "google", "Title", "Google"), Map("Id", "bing", "Title", "Bing"), Map("Id", "gh", "Title", " ")
            , Map("Id", "", "Title", "No Id"), Map("Id", "Google", "Title", "Twice"), "not a map"]
        eq("saved first, in order; the rest unchecked", show(PrefsListPages.FallbackRows(engines, ["files", "BING"]))
            , "+files=" files "|+bing=Bing|-google=Google|-gh=gh")
        eq("gone and repeated Ids dropped", show(PrefsListPages.FallbackRows(engines, ["old", "google", "Google"]))
            , "+google=Google|-bing=Bing|-gh=gh|-files=" files)
        eq("nothing saved", show(PrefsListPages.FallbackRows([], [])), "-files=" files)
        shown := [{Id: "bing", Checked: false}, {Id: "google", Checked: true}, {Id: "files", Checked: true}]
        renamed := [Map("Id", "google", "Title", "Google Search"), Map("Id", "bing", "Title", "Bing"), Map("Id", "ddg", "Title", "DuckDuckGo")]
        rows := PrefsListPages.FallbackRows(renamed, shown)
        eq("engines edited: checks and order stay, new last", show(rows)
            , "-bing=Bing|+google=Google Search|+files=" files "|-ddg=DuckDuckGo")
        ids := ""
        for id in PrefsListPages.FallbackIds(rows)
            ids .= id ","
        eq("saved: the Ids checked, in order", ids, "google,files,")
        eq("signature: same engines", PrefsListPages.FallbackSignature(renamed) == PrefsListPages.FallbackSignature(renamed.Clone()), true)
        renamed[1]["Url"] := "https://other.example/?q={query}"
        before := PrefsListPages.FallbackSignature(renamed)
        renamed[1]["Url"] := "https://changed.example/?q={query}"
        eq("signature: the address doesn't count", PrefsListPages.FallbackSignature(renamed) == before, true)
        renamed[1]["Title"] := "Google"
        eq("signature: a title counts", PrefsListPages.FallbackSignature(renamed) == before, false)
    }

    ; Actions for the selection: the source of the actions panel by content type
    static SelectionItems() {
        eq := (n, a, e) => TestRunner.Equal("Selection." n, a, e)
        ok := (n, c) => TestRunner.True("Selection." n, c)
        titles(item) {
            text := ""
            for action in ResultActions.ListFor(item)
                text .= action.Title "|"
            return text
        }
        item := SelectionActions.ItemFor({Text: "hello world"})
        eq("text kind", item.Kind "|" item.Arg "|" item.Provider, "text|hello world|Selection")
        list := titles(item)
        ok("text: copy first", InStr(list, "Copy to Clipboard|") = 1)
        ok("text: search engines", InStr(list, "Search Google|") && InStr(list, "Search GitHub|"))
        googleKeyword := "(no row)"
        for action in ResultActions.ListFor(item)
            if (action.Title = "Search Google")
                googleKeyword := action.Keyword
        eq("text: an engine's row has its keyword (the panel finds it by it, #541)", googleKeyword, "g")
        ok("text: save as snippet", InStr(list, "Save as Snippet...|"))
        ok("text: replace with uppercase", InStr(list, "Replace with: UPPERCASE|"))
        ok("text: no calculation", !InStr(list, "= "))
        ; text entries in the clipboard history: the → menu has search actions too (images and files don't)
        clipItem := ResultItem("hello", "", {Kind: "text", Arg: "hello world", Provider: ClipboardProvider.Id, Source: Map("Text", "hello world", "Time", A_Now)})
        ok("clipboard history: search engines", InStr(titles(clipItem), "Search Google|"))
        clipItem.Source := Map("Type", "image", "Time", A_Now)
        ok("clipboard history: image has no search", !InStr(titles(clipItem), "Search Google|"))
        list := titles(SelectionActions.ItemFor({Text: "12*(3+4)"}))
        ok("math: result first extra", InStr(list, "= 84|"))
        item := SelectionActions.ItemFor({Text: "  https://github.com/zhugecaomao/ALTRun  "})
        eq("link", item.Kind "|" item.Arg, "url|https://github.com/zhugecaomao/ALTRun")
        item := SelectionActions.ItemFor({Text: A_WinDir})
        eq("path text -> folder", item.Kind "|" item.Arg, "folder|" A_WinDir)
        item := SelectionActions.ItemFor({Files: [A_WinDir "\notepad.exe"]})
        eq("one file", item.Kind "|" item.Title, "file|notepad.exe")
        item := SelectionActions.ItemFor({Files: ["C:\a\one.txt", "C:\b\two.txt"]})
        eq("files", item.Title "|" item.Subtitle, "2 files|one.txt, two.txt")
        ok("files: add all", InStr(titles(item), "Add All to Custom Commands|"))
        eq("transform", SelectionActions.Transforms()[1][2].Call("abc"), "ABC")
    }

    ; Reading the copied selection (#513): text that comes late (Excel) or reads empty at first is still read; nothing copied gives up after WaitMs
    static SelectionReadCopied() {
        eq := (n, a, e) => TestRunner.Equal("SelectionRead." n, a, e)
        ok := (n, c) => TestRunner.True("SelectionRead." n, c)
        textOf(result) => IsObject(result) && result.HasOwnProp("Text") ? result.Text : "(none)"
        savedClip := ClipboardAll(), savedWait := SelectionActions.WaitMs, savedRetry := SelectionActions.RetryMs
        try {
            A_Clipboard := "already there"
            eq("text at once", textOf(SelectionActions.ReadCopied()), "already there")
            ok("formats: text", InStr(SelectionActions.ClipboardFormats(), "13 CF_UNICODETEXT") > 0)

            A_Clipboard := ""
            SetTimer(() => A_Clipboard := "late text", -300)
            start := A_TickCount
            eq("text after 300 ms", textOf(SelectionActions.ReadCopied()), "late text")
            ok("waited for it", A_TickCount - start >= 250)

            A_Clipboard := " `r`n"
            SetTimer(() => A_Clipboard := "filled in", -150)
            eq("empty text read again", textOf(SelectionActions.ReadCopied()), "filled in")

            SelectionActions.WaitMs := 200, SelectionActions.RetryMs := 100
            A_Clipboard := ""
            start := A_TickCount
            eq("nothing copied", SelectionActions.ReadCopied(), "")
            elapsed := A_TickCount - start
            ok("nothing copied: gives up after WaitMs (" elapsed " ms)", elapsed >= 180 && elapsed < 1000)
            eq("formats: none", SelectionActions.ClipboardFormats(), "none")

            A_Clipboard := "  "
            eq("only blanks", SelectionActions.ReadCopied(), "")

            ClipboardData.SetFiles([A_WinDir "\notepad.exe"])
            result := SelectionActions.ReadCopied()
            eq("files", IsObject(result) && result.HasOwnProp("Files") ? result.Files[1] : "(none)", A_WinDir "\notepad.exe")
        } finally {
            SelectionActions.WaitMs := savedWait, SelectionActions.RetryMs := savedRetry
            A_Clipboard := savedClip
        }
    }

    ; The user's content types of a selection and the custom commands shown first for them (#434)
    ; {hwnd} / {pid} in a command shown for a selection (the Ctrl+Alt+\ panel): kept in the row, filled in when it runs with the window
    ; in front before the panel opened (App.PreviousWindow, the window the selection came from), next to the selection itself
    static SelectionWindowArgs() {
        eq := (n, a, e) => TestRunner.Equal("SelectionWindowArgs." n, a, e)
        savedTypes := AppSettings.Data.Has("ContentTypes") ? AppSettings.Data["ContentTypes"] : []
        savedCommands := AppSettings.Data["CustomCommands"]
        AppSettings.Data["ContentTypes"] := []
        AppSettings.Data["CustomCommands"] := [
            Map("Title", "Info", "Type", "Command", "Target", "C:\Tools\info.exe", "Arguments", "{hwnd} {pid} {query}", "Keyword", "", "ContentTypes", "Text"),
            Map("Title", "Send", "Type", "File", "Target", "C:\Tools\send.exe", "Arguments", "--to {hwnd}", "Keyword", "", "ContentTypes", "File")
        ]
        g := Gui("+ToolWindow", "ALTRun selection window test")
        g.Show("x-3000 y-3000 w120 h40 NoActivate")
        hwnd := g.Hwnd, pid := DllCall("GetCurrentProcessId")
        savedPrevious := App.PreviousWindow
        savedOpen := ActionCatalog.GetOwnPropDesc("OpenFile"), opened := ""
        ActionCatalog.DefineProp("OpenFile", {Call: (this, target, arguments := "") => opened := target "|" arguments})
        try {
            info := SelectionActions.ItemFor({Text: "hello"}).LeadActions[1]
            eq("text: placeholders kept in the row", info.WindowArgs "|" info.Arguments, "1|{hwnd} {pid} hello")
            App.PreviousWindow := hwnd
            info.OnRun.Call(info)
            eq("text: filled when run", opened, "C:\Tools\info.exe|" hwnd " " pid " hello")
            fileAction := SelectionActions.ItemFor({Files: ["C:\a\my file.pdf"]}).LeadActions[1]
            eq("file: placeholder kept, selection appended", fileAction.WindowArgs "|" fileAction.Arguments, '1|--to {hwnd} "C:\a\my file.pdf"')
            opened := ""
            fileAction.OnRun.Call(fileAction)
            eq("file: filled when run", opened, 'C:\Tools\send.exe|--to ' hwnd ' "C:\a\my file.pdf"')
            g.Destroy()
            opened := ""
            info.OnRun.Call(info)
            eq("window gone: empty", opened, "C:\Tools\info.exe|  hello")
        } finally {
            ActionCatalog.DefineProp("OpenFile", savedOpen)
            App.PreviousWindow := savedPrevious
            AppSettings.Data["ContentTypes"] := savedTypes
            AppSettings.Data["CustomCommands"] := savedCommands
            try g.Destroy()
        }
    }

    ; A selection without commands of its own: "Add a Command for This Content..." and "Make a Content Type from It..." at the end of
    ; the panel, the guessed type, and the sample line of the type edit dialog
    static SelectionTrailActions() {
        eq := (n, a, e) => TestRunner.Equal("SelectionTrailActions." n, a, e)
        text(term) => {Kind: "text", Types: ["Text"], Term: term, Quoted: SelectionActions.Quote(term), Text: term}
        guessed(info, userTypes := "") {
            guess := SelectionActions.GuessType(info, IsObject(userTypes) ? userTypes : [])
            return IsObject(guess) ? guess["Name"] "|" guess["Kind"] "|" guess["Pattern"] : ""
        }
        eq("digits", guessed(text("12345678")), "|Text|^\d{8}$")
        eq("letters then digits", guessed(text("PO12345678")), "PO|Text|^PO\d+$")
        eq("letters, dash, digits", guessed(text("ABC-123")), "ABC|Text|^ABC-\d+$")
        eq("email", guessed(text("me@example.com")), "|Text|^[\w.+-]+@[\w-]+(\.[\w-]+)+$")
        eq("anything else: escaped", guessed(text("a.b (c)? $5")), "|Text|^a\.b \(c\)\? \$5$")
        eq("several lines: none", guessed(text("one`ntwo")), "")
        long := ""
        Loop 101
            long .= "x"
        eq("too long: none", guessed(text(long)), "")
        eq("url: its host", guessed({Kind: "url", Types: ["Url"], Term: "https://www.GitHub.com/a/b?c=1"}), "github.com|Text|^https?://(www\.)?github\.com(/|$)")
        eq("one file", guessed({Kind: "file", Types: ["File"], Path: "C:\Missing\Plan.PDF"}), "PDF|File|pdf")
        eq("files with one extension", guessed({Kind: "files", Types: ["Files"], Files: ["C:\x\a.pdf", "C:\x\b.PDF"]}), "PDF|File|pdf")
        eq("files with different extensions: none", guessed({Kind: "files", Types: ["Files"], Files: ["C:\x\a.pdf", "C:\x\b.docx"]}), "")
        eq("no extension: none", guessed({Kind: "file", Types: ["File"], Path: "C:\x\README"}), "")
        eq("folder: none", guessed({Kind: "folder", Types: ["Folder"], Path: "C:\x\"}), "")
        eq("name taken: left out", guessed(text("PO12345678"), [{Name: "po", Kind: "Text", Pattern: "x"}]), "|Text|^PO\d+$")
        allMatch := true
        for sample in ["12345678", "PO12345678", "ABC-123", "me@example.com", "a.b (c)? $5", "C++ [draft] {1}|^"]
            allMatch := allMatch && RegExMatch(sample, SelectionActions.GuessType(text(sample), [])["Pattern"]) > 0
        eq("each guess matches its sample", allMatch, true)

        typeItem := Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d+$")
        eq("sample: matches", SelectionActions.SampleText("PO12345678", typeItem), I18n.T("SelType.Sample.Match", "PO12345678"))
        eq("sample: no name yet still tried", SelectionActions.SampleText("PO12345678", Map("Name", "", "Kind", "Text", "Pattern", "^PO\d+$")), I18n.T("SelType.Sample.Match", "PO12345678"))
        eq("sample: doesn't match", SelectionActions.SampleText("XY1", typeItem), I18n.T("SelType.Sample.NoMatch", "XY1"))
        eq("sample: a file type", SelectionActions.SampleText("C:\x\a.pdf", Map("Name", "PDF", "Kind", "File", "Pattern", "pdf")), I18n.T("SelType.Sample.Match", "C:\x\a.pdf"))
        fields := SelectionActions.TypeEditorFields("PO12345678")
        eq("editor: the sample line only from a selection", fields.Length "|" fields[5].Key "|" fields[5].Type "|" SelectionActions.TypeEditorFields().Length, "5|Sample|info|4")
        eq("editor: the sample line follows the fields", fields[5].Text.Call(typeItem), I18n.T("SelType.Sample.Match", "PO12345678"))
        eq("sample of several files: the first", SelectionActions.SampleOf({Kind: "files", Files: ["C:\a.pdf", "C:\b.pdf"]}), "C:\a.pdf")

        savedCommands := AppSettings.Data["CustomCommands"], custom := AppSettings.Feature("CustomCommands"), savedEnabled := custom["Enabled"]
        scripts := AppSettings.Feature("Scripts"), savedScripts := scripts["Enabled"]
        try {
            custom["Enabled"] := 1, scripts["Enabled"] := 0                  ; no scripts from the test PC's Scripts folder
            AppSettings.Data["CustomCommands"] := [Map("Title", "ERP", "Type", "Url", "Target", "https://erp.example.com/{query}", "ContentTypes", "PO")]
            titles(info) {
                list := ""
                for row in SelectionActions.TrailActions(info)
                    list .= row.Title "|"
                return RTrim(list, "|")
            }
            eq("no type of the user's: both", titles(text("XY12")), I18n.T("Selection.AddCommand") "|" I18n.T("Selection.NewType"))
            rows := SelectionActions.TrailActions({Kind: "text", Types: ["Text", "Ticket"], Term: "AB-1"})
            eq("a type without commands: add a command for it", rows.Length "|" rows[1].Subtitle, "1|" I18n.T("Selection.AddCommand.Sub", "Ticket"))
            eq("a type with a command: nothing", titles({Kind: "text", Types: ["Text", "PO"], Term: "PO1"}), "")
            eq("a command left out for shell characters still counts", SelectionActions.HasCommands({Kind: "text", Types: ["Text", "po"], Term: "a&b"}), true)
            eq("built-in type only, no guess: add a command", titles({Kind: "folder", Types: ["Folder"], Path: "C:\x\"}), I18n.T("Selection.AddCommand"))
            custom["Enabled"] := 0
            eq("custom commands off: nothing", titles(text("XY12")), "")
        } finally {
            AppSettings.Data["CustomCommands"] := savedCommands, custom["Enabled"] := savedEnabled, scripts["Enabled"] := savedScripts
        }
        item := ResultItem("x", "", {Kind: "text", Arg: "x"})
        item.TrailActions := [ResultItem("Trail", "")]
        eq("panel: the trail rows come last", ResultActions.ListFor(item)[-1].Title, "Trail")
    }

    ; A File type's OpenCommand (a command Id, like an "Open" of Total Commander's internal associations): Enter on such a file in the
    ; search results runs that command, and the actions panel of files and folders in the search results lists their types' commands,
    ; the open command first (also for a selection, Ctrl+Alt+\); programs and shortcuts are never taken over
    static SelectionOpenCommand() {
        eq := (n, a, e) => TestRunner.Equal("SelectionOpenCommand." n, a, e)
        root := A_Temp "\ALTRun-open-command-test"
        try DirDelete(root, true)
        DirCreate(root "\notes.md")                                         ; a folder named like a file
        for name in ["a.md", "b.txt", "tool.exe", "c.log"]
            FileAppend("", root "\" name)
        savedTypes := AppSettings.Data.Has("ContentTypes") ? AppSettings.Data["ContentTypes"] : []
        savedCommands := AppSettings.Data["CustomCommands"], custom := AppSettings.Feature("CustomCommands"), savedEnabled := custom["Enabled"]
        scripts := AppSettings.Feature("Scripts"), savedScripts := scripts["Enabled"]
        try {
            custom["Enabled"] := 1, scripts["Enabled"] := 0                  ; no scripts from the test PC's Scripts folder
            AppSettings.Data["ContentTypes"] := [
                Map("Name", "Markdown", "Kind", "File", "Pattern", "md, markdown", "OpenCommand", "typora01"),
                Map("Name", "Notes", "Kind", "File", "Pattern", "md txt", "OpenCommand", "code0001"),
                Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d+$", "OpenCommand", "typora01"),   ; a Text type: ignored
                Map("Name", "Logs", "Kind", "File", "Pattern", "log", "OpenCommand", "web00001"),      ; a Url command: not a program
                Map("Name", "Programs", "Kind", "File", "Pattern", "exe", "OpenCommand", "typora01")   ; programs are never taken over
            ]
            AppSettings.Data["CustomCommands"] := [
                Map("Id", "code0001", "Title", "Code", "Type", "File", "Target", "C:\Tools\Code.exe", "Arguments", "--reuse-window", "ContentTypes", "Markdown, Notes"),
                Map("Id", "typora01", "Title", "Typora", "Type", "File", "Target", "A_Temp\Sub\..\Typora\Typora.exe", "Arguments", ""),   ; no Selection: the open command counts anyway; a portable path
                Map("Id", "web00001", "Title", "Web", "Type", "Url", "Target", "https://example.com/?q={query}", "ContentTypes", "Logs"),
                Map("Id", "other001", "Title", "Other", "Type", "File", "Target", "C:\Tools\Other.exe", "Arguments", "", "ContentTypes", "PO"),
                Map("Id", "budget01", "Title", "Budget", "Type", "File", "Target", "C:\Docs\Budget.xlsx", "Arguments", ""),   ; a document: not a program
                Map("Id", "cmd00001", "Title", "Shell", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k")
            ]
            names(rows) {
                text := ""
                for row in rows
                    text .= row.Title "|"
                return text
            }
            types := ContentTypes.UserTypes()
            eq("user types: the open command of File types only", types[1].OpenCommand "|" types[3].OpenCommand, "typora01|")

            md := ContentTypes.Classify({Files: [root "\a.md"]})
            eq("open command: the first type with one, set for it or not", ContentTypes.OpenCommand(md)["Title"], "Typora")
            eq("commands: the open command first", names(SelectionActions.CommandActions(md)), "Typora|Code|")
            eq("commands: the row knows its command", SelectionActions.CommandActions(md)[1].CommandId, "typora01")
            txt := ContentTypes.Classify({Files: [root "\b.txt"]})
            eq("open command: another type", ContentTypes.OpenCommand(txt)["Title"], "Code")
            eq("open command: none for other files", ContentTypes.OpenCommand(ContentTypes.Classify({Files: [A_WinDir "\win.ini"]})), "")
            eq("open command: a command that is gone", ContentTypes.OpenCommand({Kind: "file", Types: ["File", "Notes"], Path: root "\x.txt"}, , []), "")
            eq("open command: not a Url command", ContentTypes.OpenCommand(ContentTypes.Classify({Files: [root "\c.log"]})), "")
            eq("open command: not for programs", ContentTypes.OpenCommand(ContentTypes.Classify({Files: [root "\tool.exe"]})), "")
            eq("open command: not for folders", ContentTypes.OpenCommand({Kind: "folder", Types: ["Folder", "Markdown"], Path: root "\notes.md"}), "")

            item := ResultItem("a.md", root, {Kind: "file", Arg: root "\a.md"})
            action := SelectionActions.OpenActionFor(item)
            eq("Enter: the open command's row, its path tidied", action.Title "|" action.Arg "|" action.Arguments, "Typora|" A_Temp '\Typora\Typora.exe|"' root '\a.md"')
            eq("Enter: the subtitle tidied too", InStr(action.Subtitle, "\..\") "|" InStr(action.Subtitle, A_Temp "\Typora\Typora.exe") , "0|1")
            eq("Enter: other files open as usual", SelectionActions.OpenActionFor(ResultItem("b", "", {Kind: "file", Arg: A_WinDir "\win.ini"})), "")
            eq("Enter: programs open as usual", SelectionActions.OpenActionFor(ResultItem("t", "", {Kind: "file", Arg: root "\tool.exe"})), "")
            eq("Enter: a command with parameters", SelectionActions.OpenActionFor(ResultItem("a", "", {Kind: "file", Arg: root "\a.md", Arguments: "-x"})), "")
            eq("Enter: a result with its own action", SelectionActions.OpenActionFor(ResultItem("a", "", {Kind: "file", Arg: root "\a.md", OnRun: (*) => 0})), "")
            eq("Enter: a selected file", SelectionActions.OpenActionFor(ResultItem("a", "", {Kind: "file", Arg: root "\a.md", Provider: "Selection"})), "")
            eq("Enter: a missing file", SelectionActions.OpenActionFor(ResultItem("a", "", {Kind: "file", Arg: root "\gone.md"})), "")
            eq("Enter: a folder named like a file", SelectionActions.OpenActionFor(ResultItem("n", "", {Kind: "folder", Arg: root "\notes.md"})), "")
            ; the open hotkey (#956): one selected file of a type with an open command runs it; anything else shows the panel
            action := SelectionActions.OpenActionForSelection({Files: [root "\a.md"]})
            eq("open hotkey: the open command's row", IsObject(action) ? action.CommandId "|" action.Arguments : "", 'typora01|"' root '\a.md"')
            action := SelectionActions.OpenActionForSelection({Text: root "\b.txt"})
            eq("open hotkey: selected text that is a file's path", IsObject(action) ? action.CommandId : "", "code0001")
            eq("open hotkey: other files: the panel", SelectionActions.OpenActionForSelection({Files: [A_WinDir "\win.ini"]}), "")
            eq("open hotkey: several files: the panel", SelectionActions.OpenActionForSelection({Files: [root "\a.md", root "\b.txt"]}), "")
            eq("open hotkey: text: the panel", SelectionActions.OpenActionForSelection({Text: "PO123"}), "")
            eq("open hotkey: a program: the panel", SelectionActions.OpenActionForSelection({Files: [root "\tool.exe"]}), "")
            eq("open hotkey: not set by default", AppSettings.Defaults()["General"]["SelectionOpenHotkey"], "")
            custom["Enabled"] := 0
            eq("Enter: custom commands off", SelectionActions.OpenActionFor(item), "")
            custom["Enabled"] := 1
            savedRun := ActionCatalog.GetOwnPropDesc("RunDefault"), savedMany := ActionCatalog.GetOwnPropDesc("OpenMany"), ran := []
            ActionCatalog.DefineProp("RunDefault", {Call: (this, runItem) => ran.Push(runItem.Arg "|" runItem.Arguments)})
            ActionCatalog.DefineProp("OpenMany", {Call: (this, paths) => ran.Push("open " paths[1])})
            try {
                SearchWindow._RunEnter(item)
                SearchWindow._RunEnter(ResultItem("win.ini", "", {Kind: "file", Arg: A_WinDir "\win.ini"}))
                ResultActions.OpenAll([root "\b.txt", root "\tool.exe"])
            } finally {
                ActionCatalog.DefineProp("RunDefault", savedRun)
                ActionCatalog.DefineProp("OpenMany", savedMany)
            }
            eq("Enter in the search window: the command, else as usual", ran.Length "|" ran[1] "|" ran[2], "4|" A_Temp '\Typora\Typora.exe|"' root '\a.md"|' A_WinDir '\win.ini|')
            eq("Open All: each file by its type", ran[3] "|" ran[4], 'C:\Tools\Code.exe|--reuse-window "' root '\b.txt"|open ' root '\tool.exe')

            panel := names(ResultActions.ListFor(item))
            eq("panel: the open command first, then Open, then the other commands", InStr(panel, "Typora|" I18n.T("Action.Open") "|Code|") = 1, true)
            panel := names(ResultActions.ListFor(ResultItem("b.txt", root, {Kind: "file", Arg: root "\b.txt"})))
            eq("panel: Code opens .txt", InStr(panel, "Code|" I18n.T("Action.Open") "|") = 1, true)
            AppSettings.Data["CustomCommands"].InsertAt(1, Map("Id", "same0001", "Title", "Typora", "Type", "File", "Target", "C:\Tools\Copy.exe", "ContentTypes", "Markdown"))
            rows := ResultActions._TypeRows(item)
            eq("panel: the open command found by its Id, not its title", rows.Open "|" rows.Rows[1].CommandId, "1|typora01")
            AppSettings.Data["CustomCommands"].RemoveAt(1)
            AppSettings.Data["ContentTypes"][1].Delete("OpenCommand"), AppSettings.Data["ContentTypes"][2].Delete("OpenCommand")
            panel := names(ResultActions.ListFor(item))
            eq("panel without an open command: Open (Enter) first, then the type's commands", InStr(panel, I18n.T("Action.Open") "|Code|" I18n.T("Action.OpenWith")) = 1, true)
            eq("panel without an open command: Open has Enter", ResultActions.ListFor(item)[1].Subtitle, "Enter")
            eq("Enter without an open command: as usual", SelectionActions.OpenActionFor(item), "")
            AppSettings.Data["ContentTypes"][1]["OpenCommand"] := "typora01"
            AppSettings.Data["CustomCommands"].Push(Map("Id", "folder01", "Title", "Folder tool", "Type", "File", "Target", "C:\Tools\F.exe", "ContentTypes", "Folder"))
            panel := names(ResultActions.ListFor(ResultItem("notes.md", root, {Kind: "folder", Arg: root "\notes.md"})))
            eq("panel: a folder's commands after Open", InStr(panel, I18n.T("Action.Open") "|Folder tool|") = 1, true)
            selected := ResultItem("a.md", root, {Kind: "file", Arg: root "\a.md", Provider: "Selection"})
            selected.LeadActions := [ResultItem("Lead", "")]
            eq("panel of a selection: its own rows only", InStr(names(ResultActions.ListFor(selected)), "Lead|" I18n.T("Action.Open") "|") = 1, true)

            fields := SelectionActions.TypeEditorFields("", "Markdown")
            choice := fields[4], labels := ""
            for each in choice.Choices
                labels .= each[1] ":" each[2] "|"
            eq("editor: Windows, the type's commands, then the other programs (no Url)", choice.Key "|" labels
                , "OpenCommand|:" I18n.T("SelType.OpenCommand.None") "|code0001:Code|typora01:Typora|other001:Other|cmd00001:Shell|folder01:Folder tool|")
            eq("editor: a new type gets every program", SelectionActions.TypeEditorFields().Get(4).Choices.Length, 6)
            eq("program commands", ContentTypes.IsProgramCommand(Map("Id", "a", "Type", "File", "Target", "notepad")) "|"
                . ContentTypes.IsProgramCommand(Map("Id", "a", "Type", "File", "Target", '"C:\My Tools\Run.ahk"')) "|"
                . ContentTypes.IsProgramCommand(Map("Id", "a", "Type", "Folder", "Target", "C:\x")) "|"
                . ContentTypes.IsProgramCommand(Map("Type", "File", "Target", "C:\x.exe")), "1|1|0|0")
            eq("editor: empty is not saved", choice.OmitEmpty, true)
            eq("editor: a Text type warns", choice.Check.Call("typora01", Map("Kind", "Text")) != "", true)
            eq("editor: a File type is fine", choice.Check.Call("typora01", Map("Kind", "File")), "")
            eq("list column: the command's title", SelectionActions.CommandTitle("typora01", AppSettings.Data["CustomCommands"]) "|"
                . SelectionActions.CommandTitle("gone0001", AppSettings.Data["CustomCommands"]) "|" SelectionActions.CommandTitle("", []), "Typora||")
            eq("command editor: how it is run", InStr(CustomCommandProvider.TriggerText(AppSettings.Data["CustomCommands"][2], []), I18n.T("Cmd.Triggers.Open", "Markdown")) > 0, true)
            eq("command editor: not for another command", InStr(CustomCommandProvider.TriggerText(AppSettings.Data["CustomCommands"][1], []), I18n.T("Cmd.Triggers.Open", "Markdown")), 0)
        } finally {
            AppSettings.Data["ContentTypes"] := savedTypes
            AppSettings.Data["CustomCommands"] := savedCommands, custom["Enabled"] := savedEnabled, scripts["Enabled"] := savedScripts
            try DirDelete(root, true)
        }
    }

    static SelectionCommands() {
        eq := (n, a, e) => TestRunner.Equal("SelectionCommands." n, a, e)
        ok := (n, c) => TestRunner.True("SelectionCommands." n, c)
        savedTypes := AppSettings.Data.Has("ContentTypes") ? AppSettings.Data["ContentTypes"] : []
        savedCommands := AppSettings.Data["CustomCommands"]
        AppSettings.Data["ContentTypes"] := [
            Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d{8}$"),
            Map("Name", "Ticket", "Kind", "Text", "Pattern", "i)^[a-z]+-\d+$"),
            Map("Name", "Bad", "Kind", "Text", "Pattern", "(unclosed"),       ; not a valid regular expression: skipped, nothing breaks
            Map("Name", "PDF", "Kind", "File", "Pattern", "pdf, .DOCX"),
            Map("Name", "text", "Kind", "Text", "Pattern", "x"),              ; named like a built-in type: left out
            Map("Name", "Empty", "Kind", "Text", "Pattern", " ")              ; no pattern: left out
        ]
        cmd := (title, type, target, args, selection) => Map("Title", title, "Type", type, "Target", target, "Arguments", args, "Keyword", "", "ContentTypes", selection)
        AppSettings.Data["CustomCommands"] := [
            cmd("ERP", "Url", "https://erp.example.com/o?id={query}", "", "po"),
            cmd("WMS", "Url", "https://wms.example.com/{query}", "", ["PO", "Ticket"]),
            cmd("Foxit", "File", "C:\Tools\Foxit.exe", "", "PDF"),
            cmd("Ping", "Command", "cmd.exe", "/k ping {query}", "Text"),
            cmd("PS", "Command", "powershell.exe", "-NoExit -Command Write-Output {query}", "Text"),
            cmd("Merge", "File", "C:\Tools\merge.exe", "-o out.pdf {query}", "Files"),
            cmd("Folder tool", "File", "C:\Tools\tool.exe", "", "Folder"),
            Map("Title", "Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "np")
        ]
        typesOf(selection) {
            text := ""
            for name in ContentTypes.Classify(selection).Types
                text .= name "|"
            return RTrim(text, "|")
        }
        refusedRows(selection) {
            text := ""
            for action in SelectionActions.ItemFor(selection).LeadActions
                if action.HasOwnProp("Refused")
                    text .= action.Title ": " action.Subtitle "|"
            return RTrim(text, "|")
        }
        leads(selection) {
            text := ""
            for action in SelectionActions.ItemFor(selection).LeadActions
                if !action.HasOwnProp("Refused")                            ; rows saying why a command can't take it: refusedRows
                    text .= action.Title "|"
            return RTrim(text, "|")
        }
        try {
            eq("user types", ContentTypes.UserTypes().Length, 4)
            eq("text + PO (trimmed)", typesOf({Text: " PO12345678`r`n"}), "Text|PO")
            eq("plain text", typesOf({Text: "hello"}), "Text")
            eq("ticket, any case", typesOf({Text: "abc-12"}), "Text|Ticket")
            eq("url", typesOf({Text: "https://example.com/PO12345678"}), "Url")
            eq("one pdf", typesOf({Files: ["C:\a\x.pdf"]}), "File|PDF")
            eq("docx, any case", typesOf({Files: ["C:\a\x.DocX"]}), "File|PDF")
            eq("txt", typesOf({Files: ["C:\a\x.txt"]}), "File")
            eq("folder", typesOf({Files: [A_WinDir]}), "Folder")
            eq("files all pdf", typesOf({Files: ["C:\a\x.pdf", "C:\b\y.docx"]}), "Files|PDF")
            eq("files mixed", typesOf({Files: ["C:\a\x.pdf", "C:\b\y.txt"]}), "Files")

            ; commands for the types, in the order of the command list
            eq("PO commands", leads({Text: "PO12345678"}), "ERP|WMS|Ping|PS")
            item := SelectionActions.ItemFor({Text: "PO12345678"})
            erp := item.LeadActions[1]
            eq("url filled", erp.Kind "|" erp.Arg, "url|https://erp.example.com/o?id=PO12345678")
            eq("title without the term", erp.Title, "ERP")
            ok("runs through OnRun", IsObject(erp.OnRun))
            eq("no keyword", erp.Keyword, "")
            AppSettings.Data["CustomCommands"][1]["Keyword"] := "erp, dd"
            eq("the command's keyword (the panel finds it by it)", SelectionActions.ItemFor({Text: "PO12345678"}).LeadActions[1].Keyword, "erp, dd")
            AppSettings.Data["CustomCommands"][1]["Keyword"] := ""
            list := ResultActions.ListFor(item)
            eq("panel: commands first", list[1].Title "|" list[2].Title "|" list[5].Title, "ERP|WMS|Copy to Clipboard")
            eq("panel: Enter hint moves to the first row", list[5].Subtitle, "")
            eq("plain text: the Text commands", leads({Text: "a b/c"}), "Ping|PS")
            eq("ping filled", SelectionActions.ItemFor({Text: "10.0.0.1"}).LeadActions[1].Arguments, "/k ping 10.0.0.1")
            eq("pdf: appended, quoted", SelectionActions.ItemFor({Files: ["C:\a\my file.pdf"]}).LeadActions[1].Arguments, '"C:\a\my file.pdf"')
            eq("files: each quoted", SelectionActions.ItemFor({Files: ["C:\a\x.pdf", "C:\b\y.pdf"]}).LeadActions[2].Arguments
                , '-o out.pdf "C:\a\x.pdf" "C:\b\y.pdf"')
            eq("files: PDF commands too", leads({Files: ["C:\a\x.pdf", "C:\b\y.pdf"]}), "Foxit|Merge")
            eq("folder", leads({Files: [A_WinDir]}), "Folder tool")
            eq("no types, no commands", leads({Files: ["C:\a\x.txt"]}), "")
            eq("quote a drive root", SelectionActions.Quote("C:\"), '"C:\\"')

            ; selected text can't break out of the command line
            eq("cmd: & refused", leads({Text: "1.1.1.1 & calc"}), "")
            eq("cmd: % refused", leads({Text: "%PATH%"}), "")
            eq("powershell: $() refused, cmd fine", leads({Text: "$(calc)"}), "Ping")
            eq("double quote refused", leads({Text: 'say "hi"'}), "")
            eq("line break refused", leads({Text: "line one`nline two"}), "")
            eq("refused: fullwidth text, line break named (#653)", refusedRows({Text: "，標題！`r`n（第二行）"}), "Ping: " I18n.T("Selection.Refused", I18n.T("Selection.LineBreak"))
                "|PS: " I18n.T("Selection.Refused", I18n.T("Selection.LineBreak")))
            eq("fullwidth first, one line", leads({Text: "（測試）"}), "Ping|PS")
            ; refused: the row stays, saying why; Enter only says so
            eq("refused rows say why", refusedRows({Text: "1.1.1.1 & calc"}), "Ping: " I18n.T("Selection.Refused.Shell", "&", "cmd") "|PS: "
                I18n.T("Selection.Refused.Shell", "&", "PowerShell"))
            eq("refused: line break and quote, each once", refusedRows({Text: 'a "b"`r`nc "d"'}), "Ping: " I18n.T("Selection.Refused", '" ' I18n.T("Selection.LineBreak"))
                "|PS: " I18n.T("Selection.Refused", '" ' I18n.T("Selection.LineBreak")))
            psRow := SelectionActions.ItemFor({Text: "(x)"}).LeadActions[2]
            savedNotify := App.GetOwnPropDesc("Notify"), notices := []
            App.DefineProp("Notify", {Call: (this, message, *) => notices.Push(message)})
            try psRow.OnRun.Call()
            finally App.DefineProp("Notify", savedNotify)
            eq("refused: Enter says why, with PowerShell's way out", notices.Length ? notices[1] : "", I18n.T("Selection.Refused.Shell", "( )", "PowerShell")
                "`n" I18n.T("Selection.Refused.PowerShell"))
            eq("refused row not run as the command", psRow.Kind "|" psRow.Arg, "command|")

            ; #615: PowerShell started directly takes its special characters where the selection is only text to it
            ps := (args, target := "powershell.exe") => cmd("PS", "Command", target, args, "Text")
            action := (command, text) => SelectionActions._CommandAction(command, ContentTypes.Classify({Text: text}))
            psQuoted := ps("-NoProfile -Command `"Get-ChildItem D:\Videos -Filter '*{query}*'`"")
            psFile := ps("-NoProfile -ExecutionPolicy Bypass -File C:\Tools\find.ps1 `"{query}`"")
            for text in ["(測試)", "{測試}", "a; b & c | d $e @f <g> ^h %i% !j"] {
                eq("-Command single-quoted: " text, action(psQuoted, text).Arguments, "-NoProfile -Command `"Get-ChildItem D:\Videos -Filter '*" text "*'`"")
                eq("-File argument: " text, action(psFile, text).Arguments, "-NoProfile -ExecutionPolicy Bypass -File C:\Tools\find.ps1 `"" text "`"")
            }
            eq("-Command: single quotes doubled (all of PowerShell's)", action(psQuoted, "it's ‘a’ ‚b‛").Arguments
                , "-NoProfile -Command `"Get-ChildItem D:\Videos -Filter '*it''s ‘‘a’’ ‚‚b‛‛*'`"")
            eq("-File: quotes kept", action(psFile, "it's").Arguments, "-NoProfile -ExecutionPolicy Bypass -File C:\Tools\find.ps1 `"it's`"")
            eq("still refused: double quote / line break", IsObject(action(psQuoted, 'a "b"')) "|" IsObject(action(psFile, "a`nb")), "0|0")
            eq("appended after -File: text", action(ps("-File C:\Tools\find.ps1"), "(x)").Arguments, '-File C:\Tools\find.ps1 "(x)"')
            eq("appended to -Command: code, refused", IsObject(action(ps("-Command Write-Output"), "(x)")), 0)
            modes := [
                ["-Command Write-Output {query}", ""],                     ; unquoted: code
                ["-Command `"Write-Output \`"{query}\`"`"", ""],          ; double-quoted: $ and ` work there
                ["-Command `"Write-Output '{query}'`"", "quoted"],
                ["-c `"Write-Output '{query}'`"", "quoted"],
                ["`"Write-Output '{query}'`"", "quoted"],                  ; powershell.exe: code without -Command
                ["-NoP -NonI -WindowStyle Hidden -Command `"Write-Output '{query}'`"", "quoted"],
                ["-Command `"Write-Output 'a' {query} 'b'`"", ""],         ; between two strings
                ["-Command `"Write-Output 'it''s {query}'`"", "quoted"],   ; a doubled quote stays inside
                ["-Command `"Write-Output ``'{query}'`"", ""],             ; `' is no quote
                ["-Command `"Write-Output 1 # '{query}'`"", ""],           ; comment
                ["-Command `"Write-Output '{query}' + {query}`"", ""],      ; one of two outside
                ["-Command `"Write-Output '{query}`"", ""],                ; not closed
                ["-Command `"Invoke-Expression 'Write-Output {query}'`"", ""],   ; the string runs as code again
                ["-Command `"iex 'Write-Output {query}'`"", ""],
                ["-Command `"& ([ScriptBlock]::Create('Write-Output {query}'))`"", ""],
                ["-Command `"Start-Process notepad -ArgumentList '{query}'`"", ""],
                ["-Command `"powershell -Command 'Write-Output {query}'`"", ""],
                ["-File C:\Tools\a.ps1 {query} -Name {query}", "file"],
                ["-NoProfile -ExecutionPolicy Bypass -f C:\Tools\a.ps1 {query}", "file"],
                ["-File {query}", ""],                                     ; the script itself
                ["-ExecutionPolicy {query} -File C:\Tools\a.ps1", ""],
                ["-EncodedCommand {query}", ""],
                ["-Co `"Write-Output '{query}'`"", ""]                     ; abbreviation not known: strict
            ]
            for each in modes
                eq("PowerShellMode " each[1], SelectionActions.PowerShellMode(ps(each[1])), each[2])
            eq("pwsh: script without -File", SelectionActions.PowerShellMode(ps("C:\Tools\a.ps1 {query}", "pwsh.exe")), "file")
            eq("powershell.exe: code without -Command", SelectionActions.PowerShellMode(ps("C:\Tools\a.ps1 {query}")), "")
            eq("full path, quoted", SelectionActions.PowerShellMode(ps("-File C:\a.ps1 {query}", '"C:\Program Files\PowerShell\7\pwsh.exe"')), "file")
            eq("not PowerShell itself: strict", SelectionActions.PowerShellMode(ps("-File C:\a.ps1 {query}", "wt.exe")), "")
            eq("cmd in between: strict", IsObject(action(ps("/c powershell -Command `"Write-Output '{query}'`"", "cmd.exe"), "(x)")), 0)
            ; after -File a leading dash makes a parameter name (also – — ―), refused even without other special characters; anywhere else it is text
            dash := (args, text) => SelectionActions.ArgumentProblem(ContentTypes.Classify({Text: text}), ps(args))
            for text in ["-Verbose", "-Out:C:\x.txt", "–x", "—x", "―x"]
                eq("dash after -File: " text, dash("-File C:\Tools\a.ps1 {query}", text).HasOwnProp("Dash"), true)
            eq("dash after -File: the character shown", dash("-File C:\Tools\a.ps1 {query}", "-Force").Chars, "-")
            eq("dash after -File, appended", IsObject(dash("-File C:\Tools\a.ps1", "-x")), true)
            eq("dash after -File: not first", dash("-File C:\Tools\a.ps1 {query}", "a -x"), "")
            eq("dash in -Command quotes: text", dash("-Command `"Write-Output '{query}'`"", "-x"), "")
            refused := SelectionActions.RefusedRow("T", "", dash("-File C:\Tools\a.ps1 {query}", "-x"))
            eq("dash: refused row", refused.Subtitle, I18n.T("Selection.Refused.Dash", "-"))
            eq("cmd named in PowerShell's command line: strict", IsObject(action(ps("-Command `"cmd /c echo '{query}'`""), "(x)")), 0)
            eq("text ending in \ before a command-line quote: strict", IsObject(action(ps("-Command `"Write-Output 'x{query}`"'`""), "a(b)\")), 0)
            eq("several files can't be single-quoted", SelectionActions.SafeArgument(ContentTypes.Classify({Files: ["C:\a (1).pdf", "C:\b.pdf"]}), psQuoted), false)
            safe := (target, args, text) => SelectionActions.SafeArgument(ContentTypes.Classify({Text: text}), cmd("T", "Command", target, args, "Text"))
            comSpec := EnvGet("ComSpec")
            if (comSpec = "")                                               ; Wine has no ComSpec; Windows always does
                EnvSet("ComSpec", A_WinDir "\System32\cmd.exe")
            eq("%ComSpec% target: & refused", safe("%ComSpec%", "/k ping {query}", "1.1.1.1 & calc"), false)
            eq("quoted full path: & refused", safe('"' A_WinDir '\System32\cmd.exe"', "/c {query}", "x & calc"), false)
            eq("wt.exe cmd: & refused", safe("wt.exe", "cmd /k ping {query}", "1.1.1.1 & calc"), false)
            eq("wt.exe cmd/k: & refused", safe("wt.exe", "cmd/k ping {query}", "1.1.1.1 & calc"), false)
            eq("conhost powershell: $() refused", safe("conhost.exe", "powershell -Command Write-Output {query}", "$(calc)"), false)
            eq("%ComSpec% in arguments: & refused", safe("C:\Tools\run.exe", "%ComSpec% /c {query}", "a & calc"), false)
            if (comSpec = "")
                EnvSet("ComSpec")
            eq("batch file in arguments: & refused", safe("C:\Tools\run.exe", "C:\Tools\go.bat {query}", "a & calc"), false)
            eq("ps1 in arguments: $() refused", safe("C:\Tools\run.exe", "-File C:\Tools\go.ps1 {query}", "$(calc)"), false)
            eq("-Command is not cmd", SelectionActions.ShellIn("C:\Tools\run.exe -Command {query}"), "")
            eq("cmd through wt allows plain text", safe("wt.exe", "cmd /k ping {query}", "10.0.0.1"), true)
            eq("not a shell: & allowed", safe("C:\Tools\grep.exe", "-n {query}", "a & b"), true)
            urlCommand := cmd("Q", "Url", "https://q.example.com/?q={query}", "", "Text")
            eq("url: a double quote is encoded", SelectionActions._CommandAction(urlCommand, ContentTypes.Classify({Text: 'say "hi"'})).Arg
                , "https://q.example.com/?q=" Url.Encode('say "hi"'))

            ; custom commands turned off: none
            features := AppSettings.Data["Features"]["CustomCommands"]
            enabled := features["Enabled"], features["Enabled"] := 0
            eq("custom commands off", leads({Text: "PO12345678"}), "")
            features["Enabled"] := enabled
        } finally {
            AppSettings.Data["ContentTypes"] := savedTypes
            AppSettings.Data["CustomCommands"] := savedCommands
        }
        ; the test box and the type editor in Preferences (a list being edited, not the saved settings)
        editing := [Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d{8}$"), Map("Name", "PDF", "Kind", "File", "Pattern", "pdf")]
        joined(list) {
            text := ""
            for each in list
                text .= each "|"
            return RTrim(text, "|")
        }
        eq("sample: text", joined(ContentTypes.SampleTypes(" PO12345678 ", editing)), "Text|PO")
        eq("sample: a path not on the disk", joined(ContentTypes.SampleTypes("Z:\nowhere\plan.pdf", editing)), "File|PDF")
        eq("sample: a folder path", joined(ContentTypes.SampleTypes("Z:\nowhere\", editing)), "Folder")
        eq("sample: url", joined(ContentTypes.SampleTypes("https://example.com", editing)), "Url")
        eq("sample: empty", ContentTypes.SampleTypes("  ", editing).Length, 0)
        eq("pattern: valid", ContentTypes.PatternProblem("Text", "^PO\d{8}$"), "")
        ok("pattern: invalid", InStr(ContentTypes.PatternProblem("Text", "(unclosed"), "Not a valid regular expression") = 1)
        eq("pattern: extensions aren't a regex", ContentTypes.PatternProblem("File", "(pdf"), "")
        fields := SelectionActions.TypeEditorFields()
        eq("editor fields", fields[1].Key "|" fields[2].Key "|" fields[3].Key, "Name|Kind|Pattern")
        ok("editor: built-in name warns", InStr(fields[1].Check.Call("url", Map()), "built-in") > 0)
        eq("editor: own name is fine", fields[1].Check.Call("PO", Map()), "")
        ok("editor: bad regex warns", fields[3].Check.Call("(x", Map("Kind", "Text")) != "")
        commands := [Map("Title", "A", "ContentTypes", "PO"), Map("Title", "B"), Map("Title", "C", "ContentTypes", ["pdf", "po"])]
        eq("command titles", joined(SelectionActions.CommandTitles(["Text", "PO"], commands, [])), "A|C")
        eq("kind text", SelectionActions.KindText("File") "|" SelectionActions.KindText("Text"), "File (extensions)|Text (regex)")
        defaultTypes := AppSettings.Defaults()["ContentTypes"]
        eq("defaults: typical types", PrefsListPages.SelectionTypeKeys(defaultTypes[1])[1] "|" defaultTypes.Length, "Name: Email|5")
        allValid := true
        for each in defaultTypes
            allValid := allValid && ContentTypes.PatternProblem(each["Kind"], each["Pattern"]) = "" && !ContentTypes.IsBuiltInType(each["Name"])
        eq("defaults: valid patterns", allValid, true)
        eq("defaults: types", joined(ContentTypes.SampleTypes("192.168.1.10", defaultTypes)) "/" joined(ContentTypes.SampleTypes("me@example.com", defaultTypes))
            "/" joined(ContentTypes.SampleTypes("1.3521, 103.8198", defaultTypes)) "/" joined(ContentTypes.SampleTypes("C:\a\b.LOG", defaultTypes))
            "/" joined(ContentTypes.SampleTypes("C:\a\b.webp", defaultTypes)), "Text|IP/Text|Email/Text|Coordinates/File|Text files/File|Images")
        ; every example type has an example command that works with it (#434: the examples can be used as they are)
        defaultCommands := AppSettings._DefaultCommands()
        for each in defaultTypes {
            titles := SelectionActions.CommandTitles([each["Name"]], defaultCommands, [])
            eq("defaults: a command for " each["Name"], titles.Length, 1)
        }
        sample(text, files := "") {                                         ; the first row of the panel with the default types and commands
            savedTypes2 := AppSettings.Data["ContentTypes"], savedCommands2 := AppSettings.Data["CustomCommands"]
            AppSettings.Data["ContentTypes"] := defaultTypes, AppSettings.Data["CustomCommands"] := defaultCommands
            try lead := SelectionActions.ItemFor(IsObject(files) ? {Files: files} : {Text: text}).LeadActions
            finally AppSettings.Data["ContentTypes"] := savedTypes2, AppSettings.Data["CustomCommands"] := savedCommands2
            return lead.Length ? lead[1].Title "|" lead[1].Arg "|" lead[1].Arguments : ""
        }
        eq("example: email", sample("me@example.com"), "Send Email|mailto:me@example.com|")
        eq("example: ip", sample("10.0.0.1"), "Ping|cmd.exe|/k ping 10.0.0.1")
        eq("example: coordinates", sample("1.3521, 103.8198"), "Google Maps|https://www.google.com/maps/search/1.3521%2C%20103.8198|")
        eq("example: text file", sample("", ["C:\Logs\app.log"]), 'Notepad|notepad.exe|"C:\Logs\app.log"')
        eq("example: image", sample("", ["C:\Pics\a.png"]), 'Paint|mspaint.exe|"C:\Pics\a.png"')
        ; "Add Examples" on the Selection page brings the example commands along
        mine := [Map("Title", "Ping", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ping -t {query}", "Keyword", "")   ; mine, not set for a type
               , Map("Title", "notepad", "Type", "File", "Target", "C:\Tools\np++.exe", "Arguments", "", "Keyword", "", "ContentTypes", "Code")]   ; mine, already set
        result := SelectionActions.AddExampleCommands(mine, defaultCommands)
        eq("examples: added / linked", result.Added "|" result.Linked, "3|1")
        eq("examples: mine linked, kept", mine[1]["ContentTypes"] "|" mine[1]["Arguments"], "IP|/k ping -t {query}")
        eq("examples: set ones untouched", mine[2]["ContentTypes"], "Code")
        eq("examples: again none", SelectionActions.AddExampleCommands(mine, defaultCommands).Added, 0)
        eq("mailto keeps @", CustomCommandProvider.UrlTerm("mailto:{query}", "a.b@c.com") "|" CustomCommandProvider.UrlTerm("https://x/?q={query}", "a@b"), "a.b@c.com|a%40b")
        eq("kept on reset", AppSettings.ResetData(Map("ContentTypes", [Map("Name", "X", "Kind", "Text", "Pattern", "x")]))["ContentTypes"].Length, 1)
    }

    ; #615 on Windows: PowerShell (5.1, and 7 when installed) really reads a selection with its special characters as text: single-quoted
    ; in -Command (its quotes doubled) and after -File; the parts that would create a file if they ran as code don't (not in Wine)
    static SelectionPowerShell() {
        eq := (n, a, e) => TestRunner.Equal("SelectionPowerShell." n, a, e)
        if DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            return                                                          ; Wine's powershell.exe is a stand-in that runs nothing
        programs := []
        for each in [A_WinDir "\System32\WindowsPowerShell\v1.0\powershell.exe", EnvGet("ProgramFiles") "\PowerShell\7\pwsh.exe"]
            if FileExist(each)
                programs.Push(each)
        if !programs.Length
            return
        root := A_Temp "\ALTRun-selection-ps-test"
        try DirDelete(root, true)
        DirCreate(root)
        root := TestRunner.LongPath(root)
        out := root "\out.txt", marker := root "\ran.txt"
        FileAppend("[IO.File]::WriteAllText('" out "', $args[0])", root "\echo.ps1", "UTF-8")
        payload := "(測試) $(New-Item '" marker "'); (New-Item '" marker "') & {x} @y | it's ‘a’ ‚b‛ %PATH% ^!"
        try {
            for program in programs {
                SplitPath(program, &name)
                commands := Map(
                    "-Command", Map("Title", "Q", "Type", "Command", "Target", program, "ContentTypes", "Text"
                        , "Arguments", "-NoProfile -NonInteractive -Command `"[IO.File]::WriteAllText('" out "', '{query}')`""),
                    "-File", Map("Title", "F", "Type", "Command", "Target", program, "ContentTypes", "Text"
                        , "Arguments", "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"" root "\echo.ps1`" `"{query}`""))
                for way, command in commands {
                    item := SelectionActions._CommandAction(command, ContentTypes.Classify({Text: payload}))
                    if !IsObject(item) {
                        eq(name " " way ": shown", "refused", "shown")
                        continue
                    }
                    try FileDelete(out)
                    got := []
                    ChildProcess.Start('"' program '" ' item.Arguments, (result) => got.Push(result))
                    TestUtil.WaitFor(() => got.Length, 30000)
                    text := FileExist(out) ? FileRead(out, "UTF-8") : "(no output: " (got.Length ? got[1].Stderr : "no result") ")"
                    eq(name " " way ": the text as selected", text, payload)
                    eq(name " " way ": nothing ran as code", FileExist(marker), "")
                }
            }
        } finally {
            try DirDelete(root, true)
        }
    }

    ; A window for a NOTE: handle, class, process and title ("none" for 0)
    static _WindowText(hwnd) {
        if !hwnd
            return "none"
        text := Format("0x{:X}", hwnd)
        try text .= " " WinGetClass("ahk_id " hwnd) " of " WinGetProcessName("ahk_id " hwnd) " '" WinGetTitle("ahk_id " hwnd) "'"
        catch
            text .= " (gone)"
        return text
    }
}
