;===============================================================================
; RunTests.ahk - ALTRun unit tests (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The tests are in Tests\Suites (one class per area); this file loads the code,
; sets up in-memory settings and runs every suite. Run:
;   AutoHotkey64.exe /ErrorStdOut Tests\RunTests.ahk
;   AutoHotkey64.exe /ErrorStdOut Tests\RunTests.ahk -Shard 2/5      (one group of tests: CI runs the groups side by side)
; Results go to standard output; the exit code is the number of failures (0 = all passed).
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Warn All, StdOut

#Include %A_ScriptDir%\..\Lib\SafeFile.ahk
#Include %A_ScriptDir%\..\Lib\JSON.ahk
#Include %A_ScriptDir%\..\Lib\Logger.ahk
#Include %A_ScriptDir%\..\Lib\Util.ahk
#Include %A_ScriptDir%\..\Lib\TextTools.ahk
#Include %A_ScriptDir%\..\Lib\DelimitedText.ahk
#Include %A_ScriptDir%\..\Lib\Kanji.ahk
#Include %A_ScriptDir%\..\Lib\Everything.ahk
#Include %A_ScriptDir%\..\Lib\Arke.ahk
#Include %A_ScriptDir%\..\Lib\Units.ahk
#Include %A_ScriptDir%\..\Lib\RmbAmount.ahk
#Include %A_ScriptDir%\..\Lib\ClipboardData.ahk
#Include %A_ScriptDir%\..\Lib\FileDrag.ahk
#Include %A_ScriptDir%\..\Lib\Dialogs.ahk
#Include %A_ScriptDir%\..\Lib\HttpGet.ahk
#Include %A_ScriptDir%\..\Lib\ChildProcess.ahk
#Include %A_ScriptDir%\..\Lib\FolderWatcher.ahk
#Include %A_ScriptDir%\..\Lib\WinTimer.ahk
#Include %A_ScriptDir%\..\Lib\WindowsRecent.ahk
#Include %A_ScriptDir%\..\Lib\Sqlite.ahk
#Include %A_ScriptDir%\..\Lib\ShellContextMenu.ahk
#Include %A_ScriptDir%\..\Lib\ExplorerTabs.ahk
#Include %A_ScriptDir%\..\Lib\RemoteMemory.ahk
#Include %A_ScriptDir%\..\Lib\StartupApproved.ahk
#Include %A_ScriptDir%\..\Lib\TaskbarProgress.ahk
#Include %A_ScriptDir%\..\Src\Core\App.ahk
#Include %A_ScriptDir%\..\Src\Core\ErrorHandler.ahk
#Include %A_ScriptDir%\..\Src\Core\I18n.ahk
#Include %A_ScriptDir%\..\Src\Core\AppSettings.ahk
#Include %A_ScriptDir%\..\Src\Core\SchemaMigration.ahk
#Include %A_ScriptDir%\..\Src\Core\SettingsMerge.ahk
#Include %A_ScriptDir%\..\Src\Core\EnvironmentVariables.ahk
#Include %A_ScriptDir%\..\Src\Core\SearchQuery.ahk
#Include %A_ScriptDir%\..\Src\Core\ResultItem.ahk
#Include %A_ScriptDir%\..\Src\Core\FuzzyMatcher.ahk
#Include %A_ScriptDir%\..\Src\Core\BackgroundWork.ahk
#Include %A_ScriptDir%\..\Src\Core\SaveRetry.ahk
#Include %A_ScriptDir%\..\Src\Core\Knowledge.ahk
#Include %A_ScriptDir%\..\Src\Core\Usage.ahk
#Include %A_ScriptDir%\..\Src\Core\ActionCatalog.ahk
#Include %A_ScriptDir%\..\Src\Core\PacedBox.ahk
#Include %A_ScriptDir%\..\Src\Core\ProviderRegistry.ahk
#Include %A_ScriptDir%\..\Src\Core\FileIndex.ahk
#Include %A_ScriptDir%\..\Src\UI\ThemeManager.ahk
#Include %A_ScriptDir%\..\Src\UI\ThemePreview.ahk
#Include %A_ScriptDir%\..\Src\UI\NavIcons.ahk
#Include %A_ScriptDir%\..\Src\UI\IconCache.ahk
#Include %A_ScriptDir%\..\Src\UI\SearchSession.ahk
#Include %A_ScriptDir%\..\Src\UI\SearchWindow.ahk
#Include %A_ScriptDir%\..\Src\UI\ResultRows.ahk
#Include %A_ScriptDir%\..\Src\UI\SearchReader.ahk
#Include %A_ScriptDir%\..\Src\UI\SearchStatusBar.ahk
#Include %A_ScriptDir%\..\Src\UI\TypeAhead.ahk
#Include %A_ScriptDir%\..\Src\UI\SearchInputLanguage.ahk
#Include %A_ScriptDir%\..\Src\UI\SearchKeys.ahk
#Include %A_ScriptDir%\..\Src\UI\ResultActions.ahk
#Include %A_ScriptDir%\..\Src\UI\WindowFade.ahk
#Include %A_ScriptDir%\..\Src\UI\LargeType.ahk
#Include %A_ScriptDir%\..\Src\UI\Hud.ahk
#Include %A_ScriptDir%\..\Src\UI\ItemEditor.ahk
#Include %A_ScriptDir%\..\Src\UI\HotkeyEditor.ahk
#Include %A_ScriptDir%\..\Src\UI\WindowPicker.ahk
#Include %A_ScriptDir%\..\Src\UI\WindowLists.ahk
#Include %A_ScriptDir%\..\Src\UI\WindowInfo.ahk
#Include %A_ScriptDir%\..\Src\UI\CommandPicker.ahk
#Include %A_ScriptDir%\..\Src\UI\SyncEditor.ahk
#Include %A_ScriptDir%\..\Src\UI\SyncPreview.ahk
#Include %A_ScriptDir%\..\Src\UI\HotkeyBox.ahk
#Include %A_ScriptDir%\..\Src\UI\PreferencesWindow.ahk
#Include %A_ScriptDir%\..\Src\UI\InfoTip.ahk
#Include %A_ScriptDir%\..\Src\UI\PrefsForm.ahk
#Include %A_ScriptDir%\..\Src\UI\PrefsPages.ahk
#Include %A_ScriptDir%\..\Src\UI\PrefsSearchPages.ahk
#Include %A_ScriptDir%\..\Src\UI\PrefsListPages.ahk
#Include %A_ScriptDir%\..\Src\UI\PrefsToolPages.ahk
#Include %A_ScriptDir%\..\Src\UI\CheckTable.ahk
#Include %A_ScriptDir%\..\Src\UI\ProblemReport.ahk
#Include %A_ScriptDir%\..\Src\Providers\ClipboardProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\ApplicationProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\CustomCommandProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\SnippetProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\SystemProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\CalculatorProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\WebSearchProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\BookmarkProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\BrowserHistoryProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\SearchHistoryProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\FileSearchProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\TerminalProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\WindowProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\MenuProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\RecentProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\ScriptProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\ScriptFilter.ahk
#Include %A_ScriptDir%\..\Src\Providers\HelpProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\SyncProvider.ahk
#Include %A_ScriptDir%\..\Src\Providers\ScreenshotProvider.ahk
#Include %A_ScriptDir%\..\Src\Extensions\SnippetExpander.ahk
#Include %A_ScriptDir%\..\Src\Extensions\QuickSwitch.ahk
#Include %A_ScriptDir%\..\Src\Extensions\QuickSwitchPanel.ahk
#Include %A_ScriptDir%\..\Src\Extensions\QuickSwitchFavorites.ahk
#Include %A_ScriptDir%\..\Src\Extensions\FileDialogs.ahk
#Include %A_ScriptDir%\..\Src\Extensions\PdfxDialog.ahk
#Include %A_ScriptDir%\..\Src\Extensions\BlenderDialog.ahk
#Include %A_ScriptDir%\..\Src\Extensions\DialogList.ahk
#Include %A_ScriptDir%\..\Src\Extensions\FileManagers.ahk
#Include %A_ScriptDir%\..\Src\Extensions\FolderHistory.ahk
#Include %A_ScriptDir%\..\Src\Extensions\HiddenWindows.ahk
#Include %A_ScriptDir%\..\Src\Extensions\AutoDate.ahk
#Include %A_ScriptDir%\..\Src\Extensions\TypeToSearch.ahk
#Include %A_ScriptDir%\..\Src\Extensions\TypeToSearchPanel.ahk
#Include %A_ScriptDir%\..\Src\Extensions\CapsLockSwitch.ahk
#Include %A_ScriptDir%\..\Src\Extensions\AdminHelper.ahk
#Include %A_ScriptDir%\..\Src\Extensions\RoboSync.ahk
#Include %A_ScriptDir%\..\Src\Extensions\SyncProgress.ahk
#Include %A_ScriptDir%\..\Src\Extensions\SyncJobs.ahk
#Include %A_ScriptDir%\..\Src\Extensions\UpdateChecker.ahk
#Include %A_ScriptDir%\..\Src\Extensions\ScriptUpdates.ahk
#Include %A_ScriptDir%\..\Src\Extensions\CurrencyRates.ahk
#Include %A_ScriptDir%\..\Src\Extensions\ContentTypes.ahk
#Include %A_ScriptDir%\..\Src\Extensions\SelectionActions.ahk

#Include %A_ScriptDir%\TestUtil.ahk
#Include %A_ScriptDir%\FakeEverything.ahk
#Include %A_ScriptDir%\FakeArke.ahk
#Include %A_ScriptDir%\FakeZSDesk.ahk
#Include %A_ScriptDir%\FakeXYplorer.ahk
#Include %A_ScriptDir%\Bench\FileIndexBench.ahk
#Include %A_ScriptDir%\Integration\DelayedStartCheck.ahk
#Include %A_ScriptDir%\Integration\AdminDialogCheck.ahk
#Include %A_ScriptDir%\Suites\CoreTests.ahk
#Include %A_ScriptDir%\Suites\EverythingTests.ahk
#Include %A_ScriptDir%\Suites\ProviderTests.ahk
#Include %A_ScriptDir%\Suites\SearchWindowTests.ahk
#Include %A_ScriptDir%\Suites\SearchSessionTests.ahk
#Include %A_ScriptDir%\Suites\PreferencesTests.ahk
#Include %A_ScriptDir%\Suites\ExtensionTests.ahk
#Include %A_ScriptDir%\Suites\PTToolsTests.ahk
#Include %A_ScriptDir%\Suites\DelayedStartTests.ahk
#Include %A_ScriptDir%\Suites\File2AhkTests.ahk
#Include %A_ScriptDir%\Suites\TimerScriptTests.ahk
#Include %A_ScriptDir%\Suites\ColorPickerTests.ahk
#Include "%A_ScriptDir%\..\docs\scripts\PT Tools.ahk"           ; script library scripts: they open their window only when run as a program
#Include %A_ScriptDir%\..\docs\scripts\SPF2M.ahk
#Include "%A_ScriptDir%\..\docs\scripts\Delayed Start.ahk"
#Include %A_ScriptDir%\..\docs\scripts\File2Ahk.ahk
#Include %A_ScriptDir%\..\docs\scripts\Timer.ahk
#Include "%A_ScriptDir%\..\docs\scripts\Color Picker.ahk"
#Include %A_ScriptDir%\Suites\ProjectTests.ahk

OnError((err, mode) => TestRunner.OnUncaught(err, mode))                                             ; on a runtime error, print it and exit instead of hanging on a dialog
Logger.Enabled := false
I18n.LangDir := A_ScriptDir "\..\Resources\Lang"
ThemeManager.BuiltinDir := A_ScriptDir "\..\Resources\Themes"                 ; the built-in themes for every suite (each group of -Shard runs on its own)
I18n.Init("en")
AppSettings.Data := AppSettings.Defaults()                                  ; default settings in memory; no file is read or written
AppSettings.EnsureIds(AppSettings.Data)                                     ; as after loading: the default commands get their Ids (saving would add them otherwise)
AppSettings.Feature("Clipboard")["Persist"] := 0                           ; the clipboard history tests don't write to disk
ActionCatalog.AppVerbs := (target) => ["open"]                             ; Store apps' context menu commands: the Apps folder doesn't answer on a CI runner (no desktop shell)
SyncPreview.storePlacementFn := (saved) => 0                              ; closing a sync window doesn't change the settings
IconCache.DiskDir := ""                                                     ; icons don't use the disk cache (switched on for the IconDiskCache test only)
Pinyin.DataFile := A_ScriptDir "\..\Resources\Pinyin.txt"                   ; the scripts run from Tests\
Pinyin.ReadingsFile := A_ScriptDir "\..\Resources\PinyinReadings.txt"
Kanji.DataFile := A_ScriptDir "\..\Resources\Kanji.txt"

if (A_Args.Length && A_Args[1] = "FileIndexBench")                      ; RunTests.ahk FileIndexBench: time the built-in file index (see the file)
    FileIndexBench.Run(), ExitApp(0)
if (A_Args.Length && A_Args[1] = "DelayedStartCheck")                  ; RunTests.ahk DelayedStartCheck: delayed start with the real Task Scheduler (see the file)
    ExitApp(DelayedStartCheck.Run())
if (A_Args.Length && A_Args[1] = "AdminDialogCheck")                   ; RunTests.ahk AdminDialogCheck: Quick Switch in an administrator dialog through the helper (see the file)
    ExitApp(AdminDialogCheck.Run(A_Args))
App.ScriptFile := RegExReplace(A_ScriptDir, "\\[^\\]+$") "\ALTRun.ahk"   ; not this script: it would run the tests again
TestRunner.Run(A_Args.Length && A_Args[1] = "-Shard" ? (A_Args.Length >= 2 ? A_Args[2] : "?") : "")

class TestRunner {
    static Passed := 0, Failed := 0

    ; 8.3 short path (C:\Users\RUNNER~1\...) -> long path, as Loop Files lists them
    static LongPath(shortPath) {
        buf := Buffer(32767 * 2)
        return DllCall("GetLongPathNameW", "WStr", shortPath, "Ptr", buf, "UInt", 32767, "UInt") ? StrGet(buf) : shortPath
    }

    static Suites := [CoreTests, EverythingTests, ProviderTests, SearchWindowTests, SearchSessionTests, PreferencesTests, ExtensionTests, PTToolsTests, DelayedStartTests, File2AhkTests, TimerScriptTests, ColorPickerTests, ProjectTests]

    ; The groups for -Shard N/5, about the same running time each (the slowest tests are printed as SLOW: when one group gets much
    ; longer, move a suite, or a single slow test with MovedTests). Tests.yml runs one job per group, so the count here and its matrix go together
    ; (12-20: group 2 took 36 ~ 48 s and the others 13 ~ 29 s, so every run waited for it: TimerScriptTests went to group 5 and
    ; PreferencesFit to group 4)
    static Shards := [[ExtensionTests], [PreferencesTests, EverythingTests, SearchSessionTests, PTToolsTests, DelayedStartTests, ColorPickerTests, ProjectTests],
                      [ProviderTests], [CoreTests, SearchWindowTests], [File2AhkTests, TimerScriptTests]]
    ; Single tests that run in another group than their suite: the slowest of ExtensionTests (8.7 / 5.1 / 2.9 / 2.4 s on Windows),
    ; which alone took 44 s as one group, and of PreferencesTests (PreferencesFit, 5.6 s).
    ; PreferencesFastSwitch, PreferencesSpacing and ThemeGallery are short on Windows but took 18 of the 48 s of group 2 in Wine (10.8 / 3.6 / 4.0 s)
    static MovedTests := Map("ExtensionTests.SyncWindowReal", 5, "ExtensionTests.QuickSwitchFavorites", 5,
                             "ExtensionTests.ListClicksReal", 2, "ExtensionTests.DialogHangs", 5, "ExtensionTests.HungWindows", 4, "ExtensionTests.DialogSelectFile", 3, "ExtensionTests.DialogPickFile", 3, "ExtensionTests.SelectionPowerShell", 5, "ExtensionTests.SyncJobs", 5, "PreferencesTests.PreferencesFit", 4,
                             "PreferencesTests.PreferencesFastSwitch", 1, "PreferencesTests.PreferencesSpacing", 5, "PreferencesTests.ThemeGallery", 5)
    static SlowMs := 2000

    ; Runs every test of every suite (or of one group): a test is a static method whose name doesn't start with "_".
    ; Within a suite the tests run in name order (OwnProps lists them that way); the suites run in the order of Suites either way.
    static Run(shard := "") {
        started := A_TickCount
        TestRunner._CheckShards()
        only := 0
        if (shard != "") {
            if !(RegExMatch(shard, "^(\d+)/(\d+)$", &m) && m[2] = TestRunner.Shards.Length && m[1] >= 1 && m[1] <= m[2]) {
                TestRunner.Fail("Shard", "-Shard " shard ": expected N/" TestRunner.Shards.Length)
                FileAppend("`n" TestRunner.Passed " passed, " TestRunner.Failed " failed`n", "*")
                ExitApp(TestRunner.Failed)
            }
            only := Integer(m[1])
        }
        for suite in TestRunner.Suites {
            home := TestRunner._GroupOf(suite)
            for name in suite.OwnProps() {
                if !TestRunner._IsTest(suite, name)
                    continue
                if (only && TestRunner.MovedTests.Get(suite.Prototype.__Class "." name, home) != only)
                    continue
                TestRunner.RunTest(suite, name)
            }
        }
        FileAppend("NOTE tests" (shard != "" ? " of shard " shard : "") " took " Round((A_TickCount - started) / 1000, 1) " s`n", "*")
        FileAppend("`n" TestRunner.Passed " passed, " TestRunner.Failed " failed`n", "*")
        ExitApp(TestRunner.Failed)
    }

    static _IsTest(suite, name) => !(SubStr(name, 1, 1) = "_" || name = "Prototype" || !suite.GetOwnPropDesc(name).HasOwnProp("Call"))

    static _GroupOf(suite) {
        for group in TestRunner.Shards
            if TestRunner._Has(group, suite)
                return A_Index
        return 0
    }

    ; Every suite is in exactly one group, and every moved test exists and goes to another group: a new suite left out, or a moved
    ; test renamed, would never run on CI
    static _CheckShards() {
        for suite in TestRunner.Suites {
            count := 0
            for group in TestRunner.Shards
                count += TestRunner._Has(group, suite)
            if (count != 1)
                TestRunner.Fail("Shards", suite.Prototype.__Class " is in " count " groups of TestRunner.Shards, expected 1")
        }
        for group in TestRunner.Shards
            for suite in group
                if !TestRunner._Has(TestRunner.Suites, suite)
                    TestRunner.Fail("Shards", suite.Prototype.__Class " is in TestRunner.Shards but not in TestRunner.Suites")
        for test, group in TestRunner.MovedTests {
            parts := StrSplit(test, "."), found := false
            for suite in TestRunner.Suites
                if (parts.Length = 2 && suite.Prototype.__Class == parts[1])
                    for name in suite.OwnProps()                                ; the exact name: the run looks it up case-sensitively
                        if (name == parts[2] && TestRunner._IsTest(suite, name))
                            found := (group != TestRunner._GroupOf(suite))
            if !(found && IsInteger(group) && group >= 1 && group <= TestRunner.Shards.Length)
                TestRunner.Fail("Shards", "TestRunner.MovedTests: " test " -> " group " isn't a test moved to another group")
        }
    }

    static _Has(list, suite) {
        for item in list
            if (item = suite)
                return true
        return false
    }

    static RunTest(suite, name) {
        state := TestRunner._State()
        started := A_TickCount
        WinSetTitle("RunTests: " suite.Prototype.__Class "." name, A_ScriptHwnd)   ; printed when the run hangs (Tests\Tools\RunAhk.ps1)
        try {
            suite.%name%()
        } catch as e {
            SplitPath(e.File, &fileName)                                ; file name and call stack, so an occasional failure still shows where
            stack := RegExReplace(Trim(e.Stack, "`r`n"), "\R", " <- ")
            TestRunner.Fail(name, "exception: " e.Message " (" fileName ":" e.Line ") " SubStr(stack, 1, 600))
        }
        if ((ms := A_TickCount - started) >= TestRunner.SlowMs)
            FileAppend("SLOW " Round(ms / 1000, 1) " s " suite.Prototype.__Class "." name "`n", "*")
        if ((after := TestRunner._State()) != state)                    ; each test puts back what it changed, so the order doesn't matter
            TestRunner.Fail(name, "left shared state changed (settings, language, logging or Critical): " TestRunner._Changed(state, after))
        Critical("Off")                                                 ; left on, it would keep the timers of the tests after this one waiting
    }

    ; What a test must leave as it found it: the settings, the UI language, the log switches, Critical (a paint handler called here turns it on)
    static _State() => JSON.Stringify(AppSettings.Data) "`n" I18n.Lang "`n" Logger.Enabled "|" Logger.File "|" Logger.Immediate "|Critical " A_IsCritical

    ; The first difference, short enough to read in the CI annotation
    static _Changed(before, after) {
        loop Min(StrLen(before), StrLen(after))
            if (SubStr(before, A_Index, 1) != SubStr(after, A_Index, 1))
                return "... " SubStr(after, Max(1, A_Index - 40), 80) " ..."
        return "(length " StrLen(before) " -> " StrLen(after) ")"
    }

    static OnUncaught(err, mode) {
        FileAppend("UNCAUGHT " err.Message " (" err.File ":" err.Line ")`n", "*")
        ExitApp(99)
    }

    static Equal(name, actual, expected) {
        if (actual == expected)
            TestRunner.Passed++
        else
            TestRunner.Fail(name, "expected [" expected "] got [" actual "]")
    }

    static True(name, condition) {
        if condition
            TestRunner.Passed++
        else
            TestRunner.Fail(name, "condition is false")
        return condition ? true : false
    }

    static Fail(name, message) {
        TestRunner.Failed++
        FileAppend("FAIL " name ": " message "`n", "*")
    }
}
