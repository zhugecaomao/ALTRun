;===============================================================================
; ALTRun - An effective launcher for Windows, in the spirit of Alfred for macOS
; https://github.com/zhugecaomao/ALTRun
;-------------------------------------------------------------------------------
; This file only lists the modules and starts the app - see Src\Core\App.ahk
; for the startup sequence.
;
; Project layout:
;   Lib\            General-purpose libraries, nothing ALTRun-specific
;   Src\Core\       App startup, settings + migration, search model, ranking, actions
;   Src\UI\         Search window, preferences window, large type, themes, icons
;   Src\Providers\  Search features: clipboard history, applications, custom commands,
;                   snippets, system commands, calculator, web search, file search, terminal
;   Src\Extensions\ Features outside the search window: snippet auto-expansion,
;                   dialog quick switch, Ctrl+D date, update checker
;   Resources\      Data files shipped with ALTRun (Kanji.txt, Pinyin.txt, PinyinReadings.txt, built-in themes, Lang\ translations, Icons\, ALTRun.ico)
;   Themes\         Optional custom themes (<Name>.json)
;   Data\           Generated at runtime: app index, learned ranking, clipboard history
;===============================================================================
;@Ahk2Exe-SetName ALTRun
;@Ahk2Exe-SetDescription ALTRun
;@Ahk2Exe-SetCompanyName zhugecaomao
;@Ahk2Exe-Set Comments, An effective launcher for Windows
;@Ahk2Exe-SetVersion 2027.01.02
;@Ahk2Exe-SetCopyright Copyright (c) 2013-2027 zhugecaomao
;@Ahk2Exe-SetOrigFilename ALTRun.exe
;@Ahk2Exe-SetMainIcon Resources\ALTRun.ico
; Screenshots: a second script in the exe, run in a process of its own (ScreenshotProvider); made by packaging\Join-Includes.ps1 before compiling
;@Ahk2Exe-AddResource *10 build\Screenshot.ahk, SCREENSHOT
; (compiling: see .github/workflows/release.yml; SetVersion must match App.Version, which a test checks)

#Requires AutoHotkey v2.0
#SingleInstance Off                     ; when one is already running, hand over to it (see App.HandOff)
#NoTrayIcon
#Warn All, OutputDebug
; A HotIf hotkey on a key (Type to Search takes every letter and digit) makes the keyboard hook ask the main thread on each press of it,
; in every program; while the main thread is busy, each key typed anywhere waited about 0.5 s (Windows CI, HotIfTimeoutCheck.ahk).
; After 150 ms the key goes on as if the condition were false
#HotIfTimeout 150

; --- Lib ---
#Include Lib\SafeFile.ahk
#Include Lib\JSON.ahk
#Include Lib\Logger.ahk
#Include Lib\Util.ahk
#Include Lib\TextTools.ahk
#Include Lib\DelimitedText.ahk
#Include Lib\Kanji.ahk
#Include Lib\Everything.ahk
#Include Lib\Arke.ahk
#Include Lib\Units.ahk
#Include Lib\RmbAmount.ahk
#Include Lib\ClipboardData.ahk
#Include Lib\FileDrag.ahk
#Include Lib\Dialogs.ahk
#Include Lib\HttpGet.ahk
#Include Lib\ChildProcess.ahk
#Include Lib\FolderWatcher.ahk
#Include Lib\WinTimer.ahk
#Include Lib\WindowsRecent.ahk
#Include Lib\Sqlite.ahk
#Include Lib\ShellContextMenu.ahk
#Include Lib\ExplorerTabs.ahk
#Include Lib\RemoteMemory.ahk
#Include Lib\StartupApproved.ahk
#Include Lib\TaskbarProgress.ahk

; --- Src\Core ---
#Include Src\Core\App.ahk
#Include Src\Core\ErrorHandler.ahk
#Include Src\Core\I18n.ahk
#Include Src\Core\AppSettings.ahk
#Include Src\Core\SchemaMigration.ahk
#Include Src\Core\SettingsMerge.ahk
#Include Src\Core\EnvironmentVariables.ahk
#Include Src\Core\SearchQuery.ahk
#Include Src\Core\ResultItem.ahk
#Include Src\Core\FuzzyMatcher.ahk
#Include Src\Core\BackgroundWork.ahk
#Include Src\Core\SaveRetry.ahk
#Include Src\Core\Knowledge.ahk
#Include Src\Core\Usage.ahk
#Include Src\Core\ActionCatalog.ahk
#Include Src\Core\PacedBox.ahk
#Include Src\Core\ProviderRegistry.ahk
#Include Src\Core\FileIndex.ahk

; --- Src\UI ---
#Include Src\UI\ThemeManager.ahk
#Include Src\UI\ThemePreview.ahk
#Include Src\UI\NavIcons.ahk
#Include Src\UI\IconCache.ahk
#Include Src\UI\SearchSession.ahk
#Include Src\UI\SearchWindow.ahk
#Include Src\UI\ResultRows.ahk
#Include Src\UI\SearchReader.ahk
#Include Src\UI\SearchStatusBar.ahk
#Include Src\UI\TypeAhead.ahk
#Include Src\UI\SearchInputLanguage.ahk
#Include Src\UI\SearchKeys.ahk
#Include Src\UI\ResultActions.ahk
#Include Src\UI\WindowFade.ahk
#Include Src\UI\LargeType.ahk
#Include Src\UI\Hud.ahk
#Include Src\UI\ItemEditor.ahk
#Include Src\UI\HotkeyEditor.ahk
#Include Src\UI\WindowPicker.ahk
#Include Src\UI\WindowLists.ahk
#Include Src\UI\WindowInfo.ahk
#Include Src\UI\CommandPicker.ahk
#Include Src\UI\SyncEditor.ahk
#Include Src\UI\SyncPreview.ahk
#Include Src\UI\HotkeyBox.ahk
#Include Src\UI\PreferencesWindow.ahk
#Include Src\UI\InfoTip.ahk
#Include Src\UI\PrefsForm.ahk
#Include Src\UI\PrefsPages.ahk
#Include Src\UI\PrefsSearchPages.ahk
#Include Src\UI\PrefsListPages.ahk
#Include Src\UI\PrefsToolPages.ahk
#Include Src\UI\CheckTable.ahk
#Include Src\UI\ProblemReport.ahk

; --- Src\Providers ---
#Include Src\Providers\ClipboardProvider.ahk
#Include Src\Providers\ApplicationProvider.ahk
#Include Src\Providers\CustomCommandProvider.ahk
#Include Src\Providers\SnippetProvider.ahk
#Include Src\Providers\SystemProvider.ahk
#Include Src\Providers\CalculatorProvider.ahk
#Include Src\Providers\WebSearchProvider.ahk
#Include Src\Providers\BookmarkProvider.ahk
#Include Src\Providers\BrowserHistoryProvider.ahk
#Include Src\Providers\SearchHistoryProvider.ahk
#Include Src\Providers\FileSearchProvider.ahk
#Include Src\Providers\TerminalProvider.ahk
#Include Src\Providers\WindowProvider.ahk
#Include Src\Providers\MenuProvider.ahk
#Include Src\Providers\RecentProvider.ahk
#Include Src\Providers\ScriptProvider.ahk
#Include Src\Providers\ScriptFilter.ahk
#Include Src\Providers\HelpProvider.ahk
#Include Src\Providers\SyncProvider.ahk
#Include Src\Providers\ScreenshotProvider.ahk

; --- Src\Extensions ---
#Include Src\Extensions\SnippetExpander.ahk
#Include Src\Extensions\QuickSwitch.ahk
#Include Src\Extensions\QuickSwitchPanel.ahk
#Include Src\Extensions\QuickSwitchFavorites.ahk
#Include Src\Extensions\FileDialogs.ahk
#Include Src\Extensions\PdfxDialog.ahk
#Include Src\Extensions\BlenderDialog.ahk
#Include Src\Extensions\DialogList.ahk
#Include Src\Extensions\FileManagers.ahk
#Include Src\Extensions\FolderHistory.ahk
#Include Src\Extensions\HiddenWindows.ahk
#Include Src\Extensions\AutoDate.ahk
#Include Src\Extensions\TypeToSearch.ahk
#Include Src\Extensions\TypeToSearchPanel.ahk
#Include Src\Extensions\CapsLockSwitch.ahk
#Include Src\Extensions\AdminHelper.ahk
#Include Src\Extensions\RoboSync.ahk
#Include Src\Extensions\SyncProgress.ahk
#Include Src\Extensions\SyncJobs.ahk
#Include Src\Extensions\UpdateChecker.ahk
#Include Src\Extensions\ScriptUpdates.ahk
#Include Src\Extensions\CurrencyRates.ahk
#Include Src\Extensions\ContentTypes.ahk
#Include Src\Extensions\SelectionActions.ahk

App.Start()
