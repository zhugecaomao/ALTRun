**English** · [中文](Development-zh)

# Development guide

## Environment
- [AutoHotkey v2](https://www.autohotkey.com/) 2.0 or later. Every workflow (unit tests, integration checks, benchmarks, release builds) uses one pinned version, currently v2.0.33 with Ahk2Exe 1.1.37.02a2, set with their SHA256 in `.github/actions/setup-ahk/action.yml` (change the tag and the hash together); the Tests workflow also runs on Mondays with the newest stable release, so a new AutoHotkey version is tested before it is pinned, and puts a notice on the run when AutoHotkey or Ahk2Exe has a newer release than its pin (Run workflow with "latest" does the same on demand). A new version is pinned only when it has been out for two weeks with no newer fix (sooner only for a fix ALTRun needs, with the reason in the pull request), after checking each changelog entry against what ALTRun uses (with a test for each one it touches), the forum's Bug Reports for that version, and the unit tests on both versions, including the `INFO AutoHotkey ... RegExMatch rejects` line; pinning is a pull request of its own, and at least one test build goes out before the next release (v2.0.32, pinned three days after its release, broke regular expressions on text that starts with `，`; v2.0.33, which fixes that and makes fewer antivirus programs flag the exe, was pinned a day after its release, after these checks, every integration check, Bench on both versions and a VirusTotal scan)
- Any editor; VS Code with the AutoHotkey v2 Language Support extension is recommended

```
AutoHotkey64.exe ALTRun.ahk                                  run
AutoHotkey64.exe /ErrorStdOut /validate ALTRun.ahk           check syntax and warnings only, don't run
AutoHotkey64.exe /ErrorStdOut Tests\RunTests.ahk             unit tests; exit code = number of failures
AutoHotkey64.exe /ErrorStdOut Tests\RunTests.ahk -Shard 2/5  one of the five groups of tests (as CI runs them)
```

## Project structure
```
ALTRun.ahk          Entry point: #Includes every module and calls App.Start()
Lib\                Shared libraries with nothing ALTRun-specific, usable in other projects as is
                    (JSON, SafeFile, Logger, Util: Path/Win/Url..., TextTools, DelimitedText, Kanji, Units, Dialogs,
                    Everything IPC, Arke IPC, HttpGet, ChildProcess, FolderWatcher, WinTimer, WindowsRecent, ShellContextMenu, ExplorerTabs, RemoteMemory, ClipboardData,
                    FileDrag, StartupApproved, TaskbarProgress, Sqlite: read-only queries through Windows' winsqlite3.dll)
Src\Core\           App (startup, single instance, shutdown), ErrorHandler (uncaught errors), I18n (UI text),
                    AppSettings + SchemaMigration + SettingsMerge (settings, version upgrades, two changed copies),
                    SearchQuery / ResultItem (search model), FuzzyMatcher (match scoring),
                    Knowledge (learned ranking), Usage (usage statistics), ActionCatalog (running results: open, copy, paste...),
                    ProviderRegistry, FileIndex, BackgroundWork (when background work may run),
                    SaveRetry (data saved in the background that can't be written: when to try again, when to say so)
Src\UI\             SearchWindow (+ SearchSession, SearchKeys, ResultRows, SearchReader, SearchStatusBar, TypeAhead, SearchInputLanguage,
                    WindowFade), ResultActions (actions panel, edit, delete), PreferencesWindow (+ PrefsPages, PrefsSearchPages, PrefsListPages, PrefsToolPages: the pages by group,
                    PrefsForm: form helpers and layout constants), ItemEditor, HotkeyEditor (the custom hotkey window), CommandPicker (choosing a hotkey's command), HotkeyBox, InfoTip (hints of the moment beside a control), LargeType, Hud (short notices),
                    ThemeManager + ThemePreview, IconCache, NavIcons, SyncEditor + SyncPreview (sync task editor and sync window)
Src\Providers\      Search features, one class per feature
Src\Extensions\     Features outside the search window: SnippetExpander, QuickSwitch (file dialogs; + QuickSwitchPanel, QuickSwitchFavorites,
                    FileDialogs, PdfxDialog, BlenderDialog, FileManagers), AutoDate, CapsLockSwitch,
                    AdminHelper (helper for administrator windows), DialogList (selects a file in an Open dialog's list, in a process of its own), ContentTypes (what a selection or file is), SelectionActions, CurrencyRates, UpdateChecker, ScriptUpdates (newer library scripts),
                    RoboSync + SyncJobs + SyncProgress (folder sync with robocopy), HiddenWindows (windows hidden until they are wanted again)
                    Screenshot\ (screenshots, long pictures, recording, pinned pictures, OCR: a script of its own. In ALTRun.exe it is a second script (resource SCREENSHOT),
                    which ScreenshotProvider runs in a process of its own; not #Included in ALTRun.ahk, so the two share no classes)
Resources\          Data shipped with the program (Kanji.txt, Pinyin.txt, PinyinReadings.txt, Themes\*.json, Lang\*.json, Icons\*.ico)
Tests\RunTests.ahk  Unit test runner: loads the code with in-memory settings and runs every suite
Tests\Suites\       Unit tests, one class per area (Core, Provider, SearchWindow, Preferences, Extension, PTTools, DelayedStart, Project)
Tests\Fixtures\     Test data: an old ALTRun.ini, SPF2M reference data (for the script library's SPF2M.ahk)
Tests\Screenshots\  Automatic screenshots
Tests\Video\        The promo video: recorded on Windows CI and edited (see "Promo video" below)
Tests\Bench\       Benchmark: simulates daily use on Windows and compares two versions (see "Benchmark" below)
Tests\Tools\SPF2M\  Python scripts that generate the SPF2M reference data (run the original SPF2M.EXE in DOSBox; see the README there)
bucket\ packaging\  Scoop / winget manifests (see packaging\README.md)
docs\               Wiki sources (docs\wiki, published after merging) and screenshots (docs\images)
site\               Website template and build script (published to GitHub Pages)
.github\            GitHub Actions (tests, screenshots, release, wiki, website, Gitee / CNB sync), issue / PR templates
```

The providers in `Src\Providers\` (`Id` becomes the `Provider` of their results, and for most it is also their key under `Features` in the settings):

| File | `Id` | Searches | User page |
|---|---|---|---|
| `ApplicationProvider` | `Applications` | Start menu, desktop and Microsoft Store apps | [Usage](Usage) |
| `CustomCommandProvider` | `CustomCommands` | Your custom commands, `{query}` arguments | [Custom-Commands](Custom-Commands) |
| `FileSearchProvider` | `FileSearch` | Files and folders (Everything or `FileIndex`), folder browsing, `recent` | [File-Search](File-Search) |
| `SystemProvider` | `System` | System commands, Windows tools, ALTRun commands, text tools | [System-Commands](System-Commands) |
| `CalculatorProvider` | `Calculator` | Expressions, units, bases, dates, currency, calculation history | [Calculator](Calculator) |
| `WebSearchProvider` | `WebSearch` | Web search keywords and the fallback searches | [Web-Search](Web-Search) |
| `BookmarkProvider` | `Bookmarks` | Browser bookmarks (`bm`) | [Bookmarks](Bookmarks) |
| `BrowserHistoryProvider` | `BrowserHistory` | Browser history (`h`), read with `Lib\Sqlite` | [Bookmarks](Bookmarks) |
| `SearchHistoryProvider` | `SearchHistory` | Earlier searches (`hs`, `Knowledge.History`); a row runs its search again the way it ran last time (`SearchWindow.RerunSearch`, `Knowledge.LastRun`) | [Usage](Usage#search-history) |
| `ClipboardProvider` | `Clipboard` | Clipboard history (`clip`); recording is in the same file | [Clipboard](Clipboard) |
| `SnippetProvider` | `Snippets` | Snippets (`snip`); expansion is `Extensions\SnippetExpander` | [Snippets](Snippets) |
| `WindowProvider` | `Windows` | Open windows (`w`) | [Window-Switching](Window-Switching) |
| `RecentProvider` | `Recent` | Pinned, frequent and recent items in the empty search box | [Recent](Recent) |
| `ScriptProvider` | `Scripts` | Scripts in the `Scripts\` folder as commands | [Scripts](Scripts) |
| `ScriptFilter` | (Scripts) | Live results of `@altrun.mode filter` scripts | [Scripts](Scripts) |
| `SyncProvider` | `Sync` | Folder sync tasks in the results | [Sync-Tasks](Sync-Tasks) |
| `TerminalProvider` | `Terminal` | `>command` in a terminal | [System-Commands](System-Commands) |
| `HelpProvider` | `Help` | The cheat sheet (`?`) and usage tips | [Usage](Usage) |

Layers: `Lib` uses nothing from `Src`; `Src\Core` uses nothing from `UI`, `Providers` or `Extensions` (only `App.ahk`, which starts everything, does). Where Core needs to know something from above, the upper layer sets a callback or calls Core, for example `BackgroundWork.IsBusy` (set by the search window) and `IconCache.Prefetch(ProviderRegistry.IconSpecs())` (called by `App`). The `Layers` test checks this. Above Core, `UI`, `Providers` and `Extensions` call each other directly (a provider opens `ItemEditor`, `SyncJobs` opens the sync window); `App` is the one place that wires everything together at startup and shutdown, so a new module is started in `App.Start()` and, if it holds anything, stopped or saved in `App._OnExit()`.

When it runs, ALTRun creates `Data\` in its folder (the settings file `ALTRun.json`, plus indexes and history that can be deleted) and `Themes\` (custom themes).

## How a search runs
1. The `SearchWindow` input changes → `ProviderRegistry.Search(text)`
2. The text is parsed into a `SearchQuery` (keyword, prefix, remaining text)
3. Each enabled provider's `Search(query)` returns an array of `ResultItem`s
4. `ProviderRegistry` merges the results, adds the learned bonus from `Knowledge`, sorts by score and keeps one result per `Uid`; if there are `Exclusive` results only those are shown; if there are none at all, the providers' fallback items are shown (`Fallbacks(query)`, WebSearch)
5. `SearchWindow` draws every row itself with NM_CUSTOMDRAW; the ListView keeps no selection of its own (no `LVS_SHOWSELALWAYS`, cleared after each mouse action): the selected row is `Session.Selected`, and a row painted without the callback would otherwise show the list's selection as a light gray bar (#744). `SearchReader` is for screen readers: the rows give their text only when a program asks (`LPSTR_TEXTCALLBACK`), and the selected result goes into a hidden text control marked as a live region (`SearchReader.Changed()` whenever the results or `Session.Selected` change on screen)
6. When a result runs, `ActionCatalog` decides how to open it from its `Kind` (the actions panel, F3 and Ctrl+Del go through `ResultActions`), and `Knowledge.Record()` remembers the choice

## Core modules and runtime lifecycle

- `App` owns startup, reload and shutdown. `AppSettings` reads and saves settings; `SchemaMigration` upgrades older settings formats. Preferences edits a copy; saving it goes through `SettingsMerge`, which keeps what was saved elsewhere meanwhile, so code that changes settings outside Preferences only has to change `AppSettings.Data` and save.
- `SearchWindow` receives input; `SearchQuery` parses keywords and prefixes; `ProviderRegistry` calls enabled providers and combines their results.
- `ResultItem` defines the common result model; `FuzzyMatcher` scores matches; `Knowledge` adjusts learned ranking; `ActionCatalog` performs actions such as opening, copying and running.
- `PreferencesWindow` edits a working copy of the settings. Saving reloads the application so controls don't mutate the live settings object directly.
- `HiddenWindows` (Extensions) hides and shows windows for `WindowProvider` and three system commands. It uses `ShowWindowAsync` (`ShowWindow` waits for a program that hangs), hides the visible owned windows along (but not the `PseudoConsoleWindow` of each Windows Terminal tab: the Terminal would minimize itself and be back on the taskbar), and moves the focus itself: Windows leaves it on the hidden window. Look a hidden window up by its handle (`WinGetTitle(hwnd)`): `"ahk_id " hwnd` doesn't find it. Quitting shows all of them, `App.Restart` hands the list over in `HiddenWindows.json`.
- `FileSearchProvider` (`recent report`) and `QuickSwitch` (recent folders) read Windows' Recent items through `Lib\WindowsRecent.ahk`. `recent` also lists the folders left in Total Commander, noted by `FolderHistory` (Extensions): it watches the window in front (`EVENT_SYSTEM_FOREGROUND`) and asks TC's panels through `FileManagers.TotalCmdAsk` on a `WinTimer` only while TC is in front; the tests replace `askFn` / `existsFn`.
- `FileManagers` (Extensions) reads the current folder of Total Commander, Directory Opus, Arke and Explorer. Arke's interface client is `Lib\Arke.ahk`, below Core, because `ActionCatalog.OpenFolder` / `Reveal` (Core) also ask Arke for a new tab, as they use `Lib\ExplorerTabs.ahk` for Explorer; the unit tests answer as Arke with `Tests\FakeArke.ahk` (a small window with Arke's class).
- `ApplicationProvider` and `FileIndex` share `Lib\FolderWatcher.ahk` to watch indexed folders. Index rebuilds run in the background, and the previous index remains usable until the new one is ready. Check that an indexed or watched folder is there with `FolderWatcher.IsThere(folder)`, not `DirExist`: a network folder must answer within `ExplorerTabs.NetworkTimeout` (an offline server would hold the thread about 21 s); the watcher keeps one that doesn't as a stopped watch and reports `"*"` once it is back. A background task wrapped in `Logger.Watch` that runs `Logger.StallMs` or more makes App reinstall the keyboard hook (`Logger.OnStall`).

A typical lifecycle is: start and load settings → initialize providers and windows → receive search input → parse the query and collect results → rank and display them → execute the selected action. Settings changes are saved and then reloaded. Shutdown stops folder watchers and background work and handles pending cache saves.

Background work must respect window and resource lifetimes. Timer callbacks are wrapped with `Logger.Watch(label, fn)` for timing; network requests use asynchronous `HttpGet.Start` rather than blocking the main thread; index caches are normally saved after keyboard and mouse idle, with pending data handled immediately at shutdown.

### Settings and data
- **Where**: `AppSettings.DataDir` is `Data\` next to the program when it runs portable, otherwise under the user's profile; a `DataLocation` entry in the settings file can point elsewhere (`AppSettings.ResolveDataDir`). Everything ALTRun writes goes there: `ALTRun.json`, indexes, history, caches
- **Loading**: `AppSettings.Load()` reads `ALTRun.json`, upgrades an older format through `SchemaMigration` (with a `ALTRun.vN.backup.json` first) and fills in every missing entry from `AppSettings.Defaults()`. A file that doesn't parse is kept as `ALTRun.json.bad` and ALTRun offers `ALTRun.json.bak`; a file that can't be opened (in use, offline) is neither renamed nor overwritten: `SafeFile.ReadText` tries again for a moment, then the user retries or quits (`_ReadFile`). "Couldn't read it" is never "it is empty": read every data file that is written back through `SafeFile.ReadText` and keep the file when reading fails (`ClipboardProvider._Load`). A file saved by a newer ALTRun keeps its `SchemaVersion` and unknown entries (`AppSettings.NewerVersion`)
- **Saving**: `AppSettings.Save()` copies the last good file to `ALTRun.json.bak`, then writes through `SafeFile` (a temporary file of its own, flushed to the disk, then `MoveFileEx` with write-through), so a crash or power cut can't leave a half-written file. Write every data file through `SafeFile` / `JSON.WriteFile`, never `FileAppend` over the real file
- **Preferences** edit a working copy; OK / Apply saves it and reloads ALTRun, so no window changes the live settings directly
- **Exit** (`App._OnExit`): pending index saves, learned ranking, usage, clipboard history, the icon cache and the log are written there. Anything new that keeps data in memory adds its save to that list

### Data and security invariants
Rules every change keeps; where a check enforces one, it is named.
- **Writing data**: every data file read back whole (`ALTRun.json`, the other `.json` files in `Data\`, `FileIndex.bin`) is written with `SafeFile` / `JSON.WriteFile` (`ProjectTests.DataWrites`). The original is replaced only by a complete file: AutoHotkey's `File.Write` / `RawWrite` don't report a full disk, so `SafeFile` compares the size on the disk with the size expected (the third parameter of `SafeFile.Write`) and throws. Temporary files left behind (ALTRun killed while saving) are deleted after start-up (`App._CleanUpTempFiles`); a new data file must be in `PrefsToolPages.DataFilePattern` for that
- **Reading data**: a file that can't be read is never treated as empty and written over (`SafeFile.ReadText`, `AppSettings._ReadFile`, `ClipboardProvider._Load`, `Knowledge.ReadUnread`); what is read is checked before use, keeping only entries the code can use (`Knowledge.ValidPicks`, `Usage.ValidDays`, `ApplicationProvider._LoadCache`), so a file edited by hand or cut short can't fail every search
- **The log**: never what was typed in the search box, only its length (`ProjectTests.NoInputTextInLog`)
- **The clipboard**: code that borrows it (`saved := ClipboardAll()`) puts it back in a `finally` block (`ProjectTests.ClipboardRestore`)
- **Keys sent to the previous window**: only after `App.FocusPreviousWindow()` returned true; otherwise the content is copied instead (`ActionCatalog.CopyInstead`, `ExtensionTests.PasteWindowGone`)
- **Messages from other programs**: WM_COPYDATA is read only within the size the sender gave (`Win.CopyDataText`, `Everything.ParseList`); a command handed over by another instance that changes the program (`-Update`) asks first
- **Command lines**: arguments are quoted with `Win.QuoteArg`; nothing the user typed goes through `cmd.exe` with a double quote in it (`ScriptProvider.ThroughCmd`)
- **`{query}` placeholders**: web search URLs and custom commands share one set of rules (`{query}`, `{query|default}`, `{query|clipboard}`, `{query|}`) in `SearchQuery.HasPlaceholder` / `PlaceholderDefault` / `FillPlaceholder`; don't look for `"{query}"` with `InStr` / `StrReplace`. Custom commands also have the numbered `{query1}` ... `{query9}` (`SearchQuery.NumberedCount` / `SplitTerm`, filled together with `{query}` in one pass by `FillAll`, so typed text that looks like a placeholder stays). Code that reads where `{query}` is in a command line (`SelectionActions.PowerShellMode`) works on `SearchQuery.PlainPlaceholder`. Clipboard text going into a command line (not a URL) gets the selection's checks (`SelectionActions.ArgumentProblem`)
- **Anything run as administrator**: no file it uses is left where programs with normal rights can change it between the check and the use: the update is staged next to the program (`UpdateChecker.TempDir`), the task XML is held open while schtasks reads it (`AdminHelper.RegisterXml`); Windows' own programs are started, and DLLs loaded, by full path (`AdminHelper.Schtasks`). The helper for administrator windows writes no files and checks every request itself, since any program can send it one (`AdminHelper.CheckJump`); the other way round, ALTRun takes the helper's hotkey message only as "this hotkey was pressed" and decides everything else itself (`AdminHelper.HotkeyPressed`); the helper brings only a shown window of ALTRun's own process to the front, over an administrator dialog (`AdminHelper.CheckFront`)
- **The network**: only the requests listed in [SECURITY.md](https://github.com/zhugecaomao/ALTRun/blob/main/SECURITY.md#network-connections); a new one is added there first

### Threads, messages and re-entrancy
AutoHotkey runs one thread at a time, but a hotkey, timer, `OnMessage` handler or GUI event starts a new thread that **interrupts the current one whenever it waits**: `Sleep`, `MsgBox` and other dialogs, `WinWait`, `Download()`, and `DllCall`s or `SendMessage`s that pump messages. Code that waits must expect shared state to have changed when it continues:
- Two calls of the same function can overlap. `SafeFile` gives each write its own temporary file and lets the newest content win; `Everything` keeps one reply slot per query id (a query started while another waits for its reply); `ExplorerTabs.Open` takes only a new tab that no other running Open has taken
- `Critical("On")` keeps a short section from being interrupted (painting the result rows, the icon cache); messages wait meanwhile, so keep it short and repaint afterwards (`SearchWindow`)
- **Shared messages**: several handlers listen to the same message, so a handler returns a value only for its own: `WM_COPYDATA` (0x4A) goes to `App` (command lines from a second ALTRun), `Everything` (query replies), `QuickSwitch` (Total Commander's reply) and `AdminHelper`, each checking `dwData` (their ids must not overlap: a reply taken by the wrong handler is lost; `Everything.ReplyIdBase`, `EverythingTests.ReplyIds`); key messages (`WM_KEYDOWN` / `WM_SYSKEYDOWN`) go to every window's handler, each checking the window
- **Menus**: `Menu.Show` / `TrackPopupMenuEx` make ALTRun's hidden main window the foreground window; when the menu is closed without a choice, give the focus back (`QuickSwitchFavorites._DialogAfterMenu`)
- **The folder of an Explorer window**: since Windows 11 22H2 every tab is an item of `Shell.Application.Windows` with the window's HWND, the first tab first; the first item with that HWND is the first tab, not the one shown (#521). Read the folder through `ExplorerTabs.CurrentItem` (`FileManagers.ExplorerFolder` does); find the tab of a folder with `ExplorerTabs.FindTab`, and show it with `ShowOpen`, which never sends a tab elsewhere
- **Paths on the network**: `FileExist`, `DirExist` and parsing a path (`SHParseDisplayName`) on a server that is offline wait for the network timeout on the calling thread (21 s on CI), freezing ALTRun. Don't touch a network path (`\\server\share`, a mapped drive) on the UI thread without a limit: take it as it is (`Path.ExistsOrRemote`), or check it on a thread of its own for a short time (`ExplorerTabs.FolderWithin`)
- **Key state**: remote desktop tools inject every key, so `GetKeyState(key, "P")` never sees them down; use `App.IsKeyDown(key)` (logical or physical)
- **Clicks on a list**: a ListView whose clicks act at once (`Click`) gets `Win.KeepClicks(list)` before its other events. While the mouse button is down the list waits for its release in a loop of its own; a timer that runs meanwhile can take that message, and the click then came only with the next one
- **Windows of other programs** can hang for seconds. `ControlGetText`, `WinGetText` and `ControlSetText` wait 5 s for each control then, and `ControlFocus` until it is over; ALTRun hangs with them. Read and set controls with `Win.ReadText` / `Win.PutText` (a time limit, then `Win.NoAnswer`; in a file dialog `FileDialogs._Text` / `_SetText`), switch to a window with `Win.BringToFront`, and wait for a dialog while ALTRun goes on with `FileDialogs._WaitAnswer`
- **File Explorer's windows**: list them with `ExplorerTabs.Windows()`, not with `ComObject("Shell.Application").Windows`, which asks each window in turn without a time limit, so one that hangs stops everything. `Windows()` is empty while a window doesn't answer

### Timers and idle CPU
While ALTRun sits idle it should use no CPU. AutoHotkey keeps an internal 10 ms timer running as long as **any** `SetTimer` timer is set, even one due in an hour, so a single long `SetTimer` costs about 330 million CPU cycles a minute (the constant 0.1% in Task Manager of #290). Rules:

- **`WinTimer.Set(fn, ms)`** (`Lib\WinTimer.ahk`, same meaning as `SetTimer`) for every timer that stays set while idle: periodic checks, folder watch polls, hourly checks, delays of a minute or more. It is a Windows timer, so nothing runs until it is due
- **`SetTimer`** only for short-lived work that is set while there is something to do and turned off afterwards: batches of a background scan, delays while typing, fades, a one-shot `-1` to run something after the current event
- **Window state comes from events, not polling**: `SetWinEventHook` (see the Phases in `Src\Extensions\QuickSwitch.ahk`), `OnMessage`, folder changes through `FolderWatcher`
- Checked by `ProjectTests.LongTimers` (a `SetTimer` with a literal period of 2 s or more, or a one-shot of a minute or more, fails; periods held in variables aren't seen) and by the benchmark: the candidate's median idle CPU over the budget in `Tests\Bench\bench_stats.py` is flagged in the run summary

## Adding a search feature
1. Create `XxxProvider.ahk` in `Src\Providers\`:
   ```autohotkey
   class XxxProvider {
       static Id := "Xxx"                  ; also the key under Features in ALTRun.json

       static Init() {                     ; called once at startup (build an index and so on)
       }

       static Search(query) {              ; query: SearchQuery
           results := []
           score := FuzzyMatcher.Score(query.Text, "Some Title")
           if (score > 0)
               results.Push(ResultItem("Some Title", "subtitle", {Kind: "url", Arg: "https://...", Score: score}))
           return results
       }
   }
   ```
2. `#Include` it in `ALTRun.ahk` and call `ProviderRegistry.Register(XxxProvider)` in `App.Start()`
3. Add `"Xxx", Map("Enabled", 1, ...)` under `Features` in `AppSettings.Defaults()`
4. UI text: English in `I18n.ahk`, translations in every language file in `Resources\Lang\` (a test checks that every file has them)
5. Add tests to the matching class in `Tests\Suites\`

Optional:
- `EditItem(item)` / `DeleteItem(item)`: support `F3` editing and `Ctrl+Del` deleting in the results; the result's `Source` must point to the matching entry in the settings. After `EditItem` returns, the search window comes back with the same search (it is meant for a dialog of ALTRun's); a provider whose `EditItem` opens another program instead sets `static EditsElsewhere := true` (like `ScriptProvider`), and the window stays hidden
- `DeletePrompt(item)`: the confirmation text before deleting

### ResultItem fields
| Field | Description |
|---|---|
| Title / Subtitle | The two lines of text |
| Icon | A file path (its icon is used), `folder:`, `url:`, `res:imageres.dll,-5314` |
| Kind | `file` / `folder` / `url` / `text` / empty; decides the default action and the action panel |
| Arg / Arguments | Target and command-line arguments |
| OnRun | A custom run function, takes precedence over Kind |
| RunAsAdmin / OnReveal | For a result with its own OnRun: what `Ctrl+Shift+Enter` (run as administrator) and `Ctrl+Enter` (reveal a file it stands for, e.g. Open ALTRun Log) do; each also adds its row to the action panel |
| Actions | Extra action panel items |
| LeadActions | Action panel items shown before the built-in ones (the custom commands for a selection, see `SelectionActions`) |
| Uid | Unique id for learned ranking and de-duplication |
| Score | Score; higher comes first (match score 0–100 plus each feature's own offset) |
| Valid / AutoComplete | With `Valid = false`, Enter only puts AutoComplete into the input box |
| Exclusive | Keyword mode: only results with this flag are shown |
| Source / Provider | The matching entry in the settings / the Id of the provider that produced the result (filled in by ProviderRegistry) |

## Changing the settings structure
- Only adding new settings: add them to `AppSettings.Defaults()`; entries missing from older files are filled in automatically
- Renaming, moving or restructuring existing entries: `AppSettings.CurrentVersion + 1`, and add a `_FromN(data)` to `SchemaMigration` that converts version N to N+1. A backup `ALTRun.vN.backup.json` is made automatically before upgrading
- Moving a setting to another group: add it to `AppSettings.MovedKeys`. `AppSettings.MoveGroups` runs at every load, not only when upgrading: an older ALTRun reading the file fills the old place in with its default, and the next load of the newer one removes it (the new place wins)
- Renaming a key that an older ALTRun fills in again with its default (as `SelectionTypes` → `ContentTypes` in version 8): do the rename at every load too (`AppSettings.RenameContentTypes`, before the defaults are filled in); when both names are there, the new one wins and the old one is removed
- Custom commands, snippets and sync tasks have an `Id` (`AppSettings.EnsureIds`, at every load and before every save): hotkeys refer to commands by it (`custom:<Id>`), and the learned ranking uses it (`Knowledge.json` has its own `Version`; `Knowledge.ConvertUids`). Never change a valid Id; a copied item drops it (a new one is made when saving)

## Change checklists
A change usually touches more than the line that motivates it. Before you start, find every place that uses what you change (search the whole repository, including `Tests\`, `docs\`, `Resources\Lang\` and `.github\`), and go through the list that fits:

| Change | Also change |
|---|---|
| **A new setting** | Default in `AppSettings.Defaults()` (`SettingsKeys` fails without one); a number setting also gets its working range in `AppSettings.NumberRanges` (out-of-range values are clamped at load and on saving Preferences, and logged); the control on its Preferences page (`PrefsPages` and the other `Prefs*Pages`); UI text in four languages; the wiki page that describes the feature (English and `-zh`); a test |
| **The structure of existing settings** (rename, move, change a format) | See "Changing the settings structure": `CurrentVersion + 1` and a `_FromN` in `SchemaMigration`, with a test from an old file; collected for the next schema version |
| **A UI text** (new, changed or removed) | `I18n.ahk` and the three files in `Resources\Lang\` (`I18nLanguages`, `I18nUnused`); in Preferences, check that Japanese still fits (`PreferencesFit`, `PreferencesSpacing`) |
| **A feature removed** | The functions only it used (`UnusedFunctions` lists those nothing uses; one called by a name put together at run time goes into its `built`), the UI texts (`I18nUnused`), its settings and docs |
| **A theme key** | Default in `ThemeManager.Defaults()` (the website's theme builder picks it up from there); its English and Chinese name in `LABELS` in `site\theme.js` (`ThemeBuilder` fails without one); if it changes how the search window looks, the builder's preview in `theme.js` too; its row under "Available keys" in the Themes page (English and `-zh`) |
| **A Preferences page** | The layout rules: short boxes in two aligned columns, long content up to the right edge; box widths: short boxes in a pair or a group (numbers, keywords) 120, a hotkey box 150 (`K`), a drop-down as wide as its longest option, a lone small number box 70 (`S`); buttons: one below a box lines up with it (`PrefsForm.AlignButton`), one beside a box on its row runs to the right edge (`ButtonToEdge`), a row of short buttons is 120 each from the left (`ShortButtons`), all wider only when their text needs it; a list or long text is a read-only summary with **Edit...** (width `S`) at the right edge (`LinesButton`, `TextButton`; a list of windows can have a **Detect...** button too, the option `Detect`: `WindowLists`, `WindowPicker.AddTo`, and check boxes for its usual lines above it, `WindowLists.Boxes`); pages are being moved to sections one at a time (`PrefsForm.BeginPage(key, labelW, true)` + `Section`, no group labels in the left column; the Clipboard page is the first); a feature with its own page has its on / off check box at the top (`PrefsForm.FeatureToggle`, kept in step with the Features page); the screenshot scene of that page (a new page shifts the `-Preferences N` numbers of the scenes after it); a page that shows what other pages change sets `page.OnShow` in its builder (called each time the page is shown, see Selection); UI changes are confirmed with screenshots before merging. A page with more settings than fit is split into tabs, not into columns (`PrefsForm.Tabs`, the Screenshots page): one setting a row (`Row`, with its unit after the box: "`<label key>.Unit`" in I18n; `Checks` for check boxes, lined up with the boxes), drop-downs alike in width; the search and `-Preferences Screenshot:2` open the tab. What a setting does is always on the page, a gray line below it ("`<label key>.Desc`" in I18n), only where the name and the unit don't say it, at most one line; `InfoTip` is for what comes and goes: how to record a hotkey, the finder tool, a path in full |
| **A dialog** (an edit window opened from Preferences) | Shown with `Win.ShowOnScreen(g)`: in the middle of its owner, without one of the screen the search window is or just was on (`Win.AreaForWindow`), moved onto the work area when it sticks out; at most about 560 px tall at 96 DPI, so it fits 1366×768 at 125% (718 px above the taskbar) (more fields: pages in a `Tab3`, like the sync task editor, #692); keep `g.Hwnd` before showing and wait with `WinWaitClose("ahk_id " hwnd)` (`g.Hwnd` throws once the window is destroyed) |
| **The default items of a list** (custom hotkeys, commands, snippets, web search engines) | Only in `AppSettings.Defaults()`: the list's "Add Examples" button reads them from there. A new list page with defaults passes `examples` to `PrefsForm.List` with a `Keys` function (what makes two items the same, see `PrefsListPages.HotkeyKeys`); test it in `ListExamples`. More than one extra command on a list goes into the "More ▾" menu (`menu`), so the button row keeps room for the filter box (`PreferencesFit`). The right-click menu of the list is made from the same buttons and actions (`PrefsForm.ListMenuEntries`, tested in `ListMenu`): nothing to add for a new list |
| **A new search feature** | See "Adding a search feature" |
| **A feature outside the search window** (extension, background work) | Start it in `App.Start()`, stop it / save its data in `App._OnExit()`; timers that stay set use `WinTimer` (see "Timers and idle CPU"); waits that pump messages follow "Threads, messages and re-entrancy" |
| **Network access** | Only through `HttpGet.Start` (asynchronous); list it in the wiki's Privacy page (English and `-zh`), `SECURITY.md` and the README |
| **Behaviour of Windows or another program** (an API's result, a command's output, the registry, Task Scheduler, window classes) | Probe it on Windows CI first and write the code from what it returned; an integration check where it can be automated (`Tests\Integration\`) |
| **A new test or check script** | If CI runs it, add it to the syntax check list in `tests.yml` (`foreach ($script in ...)`), run it through `Tests\Tools\RunAhk.ps1` with a time limit, and list its files in the workflow's `paths` |
| **Renaming or removing a function, setting or text** | Search every use, including tests, the wiki, the language files and workflows; run `NameCheck.ahk` (a renamed local may now hide a class) |
| **Anything users can see** | README (English and Chinese), the wiki page (English and `-zh`), `CHANGELOG.md` (test build section), version (`App.Version` and `;@Ahk2Exe-SetVersion`) |

## Documentation
The wiki sources are in `docs/wiki/` in the repository and are published to the wiki automatically after merging to `main` (`.github/workflows/wiki.yml`). Change `docs/wiki/` through pull requests; don't edit the wiki on the web.

The documentation is bilingual; when you change one language, change the other one too:
- README: `README.md` (English, shown by default on GitHub) and `README.zh-CN.md` (Chinese), linking to each other at the top
- `CONTRIBUTING.md` and `SECURITY.md`: one file each, English first and then Chinese, with links to both languages at the top. `CONTRIBUTING.md` only covers reporting problems and the pull request essentials; the details are on this page
- Wiki: two files per page, English `Usage.md` (the default, like `README.md`) and Chinese `Usage-zh.md`; each page links to the other language at the top, and links between Chinese pages use the `-zh` page names. The sidebar `_Sidebar.md` has an English and a Chinese group. Help opened from the program (cheat sheet, `F1` in Preferences) follows the UI language: the `-zh` page for a Chinese UI (Simplified or Traditional), the English page otherwise (`HelpProvider.WikiPage`). The `WikiPages` test checks that every page has a Chinese page and that links point to existing pages
- Until 2026.10.20 the English pages were named `en-Usage` and the Chinese ones `Usage`. For older links and older ALTRun versions, `.github/workflows/wiki.yml` published one-line `en-Usage` pages pointing to the new names until three releases after 2026.10.20 were out; they are gone now
- CHANGELOG: test build sections are written in Chinese; a release section is English first and then Chinese, and is also the release notes (see the format under "Release process" below). Put a user's issue at the end of the entry as `(#N)` (several: `(#N, #M)`): after the release, the Release notice workflow comments on those issues
- Links between wiki pages use the page name without `.md` (for example `[Themes](Themes)`; Chinese pages use `[主题](Themes-zh)`). If you're not comfortable with Chinese, change just the English page and say so in the pull request; a maintainer will add the other language

The website (https://zhugecaomao.github.io/ALTRun/) sources are in `site/`: `index.html` is a Chinese / English template, and `build.py` fills in the latest version, download link and size, download count (the releases plus the test builds), theme screenshots and the latest release notes, writing to `_site/`. It also draws the README's Release and Downloads badges (`_site/badges/release.svg`, `downloads.svg`) and writes the numbers behind them to `downloads.json`; when the GitHub API can't be read, it keeps the numbers of the site online; downloads from the CNB mirror aren't counted (neither CNB's API nor its pages give download counts). The test build's downloads would be lost each time its zip is replaced, so `packaging/Update-TestRelease.ps1` first adds them to a hidden line in the `test-latest` release notes, which `build.py` reads. The page also asks the GitHub API for the current count when it opens (`script.js`, the same counting, kept for 10 minutes because the API allows 60 requests an hour per IP without a token); when that fails, or gives less than the page has, the number from the build stays: the daily build often runs hours late. The README's fixed badges (AutoHotkey, Windows, license) are SVG files in `docs/images/badges`, drawn by `python3 site/build.py --badges`. CNB's page doesn't show the README's dark demo (it leaves `<source srcset>` relative to the page) or images from github.io (its Content-Security-Policy), so `.github/workflows/cnb.yml` adds a commit each night that only CNB's main has: that srcset as a CNB address, and the Release and Downloads badges copied into `docs/images/badges`. `theme.html` + `theme.js` is the [theme builder](Themes#online-theme-builder): plain JavaScript that runs only in the browser; `build.py` gives it the keys and defaults of `ThemeManager.Defaults()`, the density factors and the built-in themes in `Resources\Themes` with their names, so it always offers the keys this version reads. `.github/workflows/pages.yml` builds it when related files change on main, after a successful release and once a day, and deploys it with the official GitHub Pages actions (Settings → Pages → Source: "GitHub Actions"). Local preview: `python3 site/build.py && python3 -m http.server -d _site`.

Screenshots of the UI are in `docs/images/screenshots/` and are generated by `Tests\Screenshots\TakeScreenshots.ahk`: it prepares a demo ALTRun in a temporary folder (English UI; the sample settings, custom commands and files are made-up generic content with nothing personal or work-related), then starts it for each scene, types and takes a screenshot. After UI changes, run **Screenshots** in Actions (`.github/workflows/screenshots.yml`); it retakes the screenshots on Windows and commits them back to the current branch: three runners in parallel (the theme scenes at 150%, the other search window scenes at 150%, Preferences and Quick Switch at 100%), and one job that commits what they changed (with `[skip ci]`: the commit only changes images, and checks started by its GITHUB_TOKEN push would wait for approval). To check only a few, fill in "Scenes" when running it (scene names separated by spaces, for example `prefs-general shellmenu`; the 150% and 100% scenes are sorted out by themselves): a couple of minutes instead of about ten. Pushes that change `Tests/Screenshots/` run it automatically too (all scenes, or only those named on a line `Shots: scene1 scene2` in the message of the last commit pushed; `Shots: none` shoots nothing), but not when the change only came in by merging main. When two runs commit to the same branch at once, the later one rebases on the other and pushes again. The animations (APNG) are scenes too: `demo` (the README front page; `demo-dark` the same in the Dark theme, shown in GitHub's dark mode) and `demo-quickswitch`, `demo-clipboard`, `demo-snippets`, `demo-browse`, `demo-calculator` (README, site and Wiki) save one frame per step, and `MakeDemos.ps1` / `MakeDemo.py` put them together on a blurred background. The pictures of the README's Highlights are in `docs/images/highlights/`, all 1200 x 850 on that same background: `MakeHighlights.py` makes them from the screenshots and the animation frames in the same run, and only changes the ones whose screenshot changed. The scenes `highlight-quickswitch` and `highlight-appearance` are only for them (these two windows once more, at 150%). A new picture there: add the scene to `STILLS` in `MakeHighlights.py` (a `demo-...` animation is taken along by itself) and point both READMEs to it. The Wiki shows the plain screenshots, where the text is larger. To run it locally:
```
AutoHotkey64.exe Tests\Screenshots\TakeScreenshots.ahk [output folder] [scene names...]
```

### Promo video
The promo video (Chinese UI, 1920 x 1080, about five and a half minutes) is made by the **Video** workflow (`.github/workflows/video.yml`) from scripts in `Tests\Video\`, so it can be made again after the UI changes. `RecordVideo.ahk` plays each chapter on a Windows runner of its own (nine in parallel): it prepares a demo ALTRun and made-up files (a "滨江大厦" project, nothing personal or work-related), opens the programs a chapter needs, presses the keys like a person and writes what it did to `<chapter>.json` (keys pressed, captions, the areas to zoom to, waits to cut out). `Record.ps1` records the screen with ffmpeg meanwhile. `Edit.py` then puts the clips together: title cards, zooms, captions, key caps, still screens shortened, and the background music ("Funshine" by Kevin MacLeod, public domain from FreePD.com, downloaded from archive.org and checked against its SHA256). The captions, chapter titles and order are tables at the top of `Edit.py`: change them and run the workflow by hand with `raw_run` (the id of an earlier run) to edit its recordings again without recording (about 15 minutes instead of 40). Pushes that change `Tests/Video/` record everything again; `Tests/Video/only.txt` (not on main) names the chapters to record while working on a few. The runner's own windows (its terminal) are never closed or typed into: the script stops a chapter when one of them is active.

## Translating the interface
The English texts live in `Src\Core\I18n.ahk` (`s["Prefs.Page.General"] := "General"`) and define every key; other languages are `Resources\Lang\<code>.json` (UTF-8) with the same keys and translated values. A key missing from a file is looked up in the `_fallback` language first (for example Traditional Chinese falls back to Simplified Chinese), then in English.

| Special key | Purpose |
|---|---|
| `_name` | Name shown in Preferences → General → Language, written in that language (for example `日本語`) |
| `_font` | Interface font (used when the theme's `FontName` is `auto`), for example `Microsoft YaHei UI`, `Yu Gothic UI` |
| `_fallback` | Optional: which language to try first for missing keys |
| `_comment` | A note for translators; the program ignores it |

When translating: keep the same number of `{1}` `{2}` placeholders as the English text (their order may change); `\n` is a line break; keep Preferences descriptions short, Japanese overflows the page width most easily.

**Adding a new interface text**: add the English text to `I18n.ahk` and the same key with its translation to all three JSON files.

**Adding a language** (for example Korean):
1. Copy `zh-CN.json` to `Resources\Lang\ko.json`, set `_name` (`한국어`) and `_font` (`Malgun Gothic`), and translate every entry
2. No code changes: the language appears in Preferences automatically; "Auto" follows the Windows display language, and region codes (for example `zh-HK` → `zh-TW`) are mapped in `I18n.Aliases`
3. Run the tests: `I18nLanguages` checks that every language file has no missing or extra keys, no empty values, matching placeholder counts and a `_font`; `PreferencesFit` / `PreferencesSpacing` check that every page fits and isn't crowded in that language; `I18nUnused` checks the English file has no unused keys
4. The Wiki is Chinese and English only: help opens the Chinese pages for Simplified and Traditional Chinese, the English pages for every other language

## Release process
Versions are dates. `App.Version` in `Src\Core\App.ahk` and `;@Ahk2Exe-SetVersion` in `ALTRun.ahk` must match (the `ReleaseVersion` test checks this); every version heading in `CHANGELOG.md` has a link at the end of the file, and `[未发布]` (Unreleased) compares from the newest version (the `ChangelogLinks` test checks this).

**Test builds** (every PR that changes the program):
1. A four-part version `YYYY.MM.DD.N` (for example `2026.10.20.1`); it must be lower than the next release, or installed test builds won't see that release as an update
2. In `CHANGELOG.md`, add a section `## [YYYY.MM.DD.N]` below `## [未发布]`: first paragraph "测试版。", second "Test build.", then 新增 / 改进 / 修复 (New / Improvements / Fixes, in Chinese); add the compare link `[YYYY.MM.DD.N]: .../compare/<previous>...<this>` at the end and make `[未发布]` compare from this version
3. Merging the PR to main builds the test build by itself (the **Release** workflow runs with `publish = false` when `App.Version` changed); the build is under Artifacts at the bottom of the Actions page (`ALTRun_v<version>`), and also on the pre-release [`test-latest`](https://github.com/zhugecaomao/ALTRun/releases/tag/test-latest), which downloads without signing in to GitHub: give that link to a user asked to try a fix, or tell them to search `update test` in ALTRun, which installs it (`packaging/Update-TestRelease.ps1`; it holds only the newest test build, and as a pre-release it is never the "latest" release that the update check, Scoop, the site and the release notice read). To get a build before merging, run **Release** on the PR branch with `publish = false` (a branch build is not put on `test-latest`)

**Releases** (at most one per day):
1. Open a pull request that sets the three-part version `YYYY.MM.DD`
2. In `CHANGELOG.md`, merge the round's test build sections into one `## [YYYY.MM.DD]` section, English first and then Chinese, with the English a full translation of the Chinese:
   - `### Summary` (one English paragraph) / `### Upgrade` / `### New` / `### Improvements` / `### Fixes`
   - `---`
   - `### 中文说明` (one Chinese paragraph) / `#### 升级` / `#### 新增` / `#### 改进` / `#### 修复`
   - Don't use `##` headings inside the section (the Release workflow takes everything up to the next `##`); remove the test build sections and their compare links; at the end of the file, `[YYYY.MM.DD]: .../releases/tag/YYYY.MM.DD` and `[未发布]: .../compare/YYYY.MM.DD...HEAD`
3. Merging to main runs a check build (`publish = false`) by itself; then run **Release** on main with `publish = true`
4. When that run succeeds, the **Release notice** workflow (`.github/workflows/release-notice.yml`, `packaging/Release-Notice.sh`) comments on each issue the release notes refer to with `(#N)` (also `(#N, #M)` and `(#N, other words)`: the numbers first in the parentheses): only open issues (close one first to leave it out), not pull requests; issues the owner opened (transcribed from forums) too; in Chinese when the issue's title or text has Chinese characters, otherwise in English; once per issue and release (a hidden marker in the comment); the issue stays open. Only that job may write to issues, and it runs after the release, so a failure there doesn't affect the release; the run summary lists each issue. Run it by hand (Actions → Release notice, `dry_run` on by default) for a release whose run failed after publishing, or to retry failed issues. Test builds get no comment

To compile ALTRun yourself, run `packaging\Join-Includes.ps1 Src\Extensions\Screenshot\Screenshot.ahk build\Screenshot.ahk` first: Ahk2Exe puts that file into the exe as a second script (`;@Ahk2Exe-AddResource` in `ALTRun.ahk`).

On Windows the Release workflow: reads the version → downloads AutoHotkey and Ahk2Exe (pinned, SHA256 checked) → runs the unit tests (when publishing; for a test build the Tests workflow tests the same commit) → compiles `ALTRun.exe` → signs it when SignPath is configured → checks the program icon → runs the upgrade test with a 2.x `ALTRun.ini` → runs the single instance test on the compiled program → packages `ALTRun_v<version>.zip` (its `CHANGELOG.md` holds the test builds and the last two releases, `packaging/Shorten-Changelog.ps1`; the other files are checked to be identical to the repository). With `publish = true` it then: takes that CHANGELOG section as the release notes → scans `ALTRun.exe` on VirusTotal (`packaging/Scan-VirusTotal.ps1`, secret `VT_API_KEY`; the very file that is published: an engine reporting it as malicious, or no result in 15 minutes, stops here and nothing is published; after checking the report in the run summary, run again with `allow_detections` for a false positive; `virustotal` scans a test build too; the result and report link are in the run summary; when no engine flags it, `VirusTotal: 0 / <engines>` with the report link goes into the release notes after the English and the Chinese summary, and into that CHANGELOG section with the manifests' commit, `packaging/Add-VirusTotalLine.ps1`) → creates the GitHub release (GitHub provides the SHA256 that one-key updates verify) → puts the same tag and zip on the CNB mirror when the secret `CNB_TOKEN` is set (`packaging/Update-CnbRelease.ps1`, for a test build `test-latest` too; one-key updates download from there first; if it fails, the release stands and the nightly **Sync to CNB** workflow, `.github/workflows/cnb.yml`, puts the latest release and `test-latest` back) → updates the Scoop and winget manifests in `packaging/` and commits them to main → submits the new version to winget-pkgs when `WINGET_TOKEN` is configured (`packaging/Submit-Winget.ps1`: syncs the token owner's fork of winget-pkgs first, then opens the pull request with wingetcreate; if it fails, the **Submit to winget** workflow submits a released version again).

## Benchmark
GitHub → Actions → **Bench** → Run workflow: on a GitHub Windows VM, simulates daily use with real keystrokes and compares
two versions (baseline: the latest release by default; candidate: the selected branch by default). Each version runs two rounds,
alternating (A B B A), with ALTRun restarted for every round:

- Random searches (start of app names, word initials, random letters, file search, custom commands): time to show the window, and from the last key to drawn results
- Running programs / opening files and folders, the action panel (→), the calculator (result + Enter to copy), Quick Switch (folder panel + Ctrl+G),
  opening and saving Preferences, snippet expansion
- ALTRun's CPU time, memory, GDI / USER objects and handles at the end of each round
- Background tasks over 50 ms (`Perf: slow`, in versions that log them) and errors from the ALTRun log
- Slow searches from the ALTRun log: each search over 30 ms with its whole time, and each source (feature) that took 10 ms or more in it (`Perf: search`),
  to see which sources make typing slow

By default each round has 500 searches + 100 of each other operation, split over 4 runners working at the same time (about 17 minutes; `runners` sets how many).
Each runner runs both versions alternating (A B B A, or B A A B on even runners so each version gets the first round as often) with its share of the operations, so the two are always compared on the same machine; before the operations,
each round measures the CPU used while idle for a minute. The results (median / p90 / p99 / max) of all runners are pooled in the run summary, followed by the
candidate / baseline median on each runner: they should agree, and a difference seen on only one runner is not to be trusted. The raw data is an artifact.
The test copies #Include one extra file, `Tests\Bench\BenchProbe.ahk`, which tells the driver (`BenchDriver.ahk`) whether the results for the current input have been drawn;
the released program doesn't contain it. Pushing changes to the benchmark scripts to a branch other than main runs a short smoke test automatically.

**heavy** runs it with a lot of data, as on a PC used for years: 500 more Start menu programs (a "Bench Apps" folder of shortcuts) and a clipboard history
of 1000 entries (up to 2,300 characters, a third with several lines; the same at the start of every round), and the rounds also list the clipboard history
(`clip`) and filter it (`clip <letters>`). The smoke test runs heavy too, so that code is tried whenever the scripts change.
Every Monday at 03:17 UTC the benchmark runs by itself on main (the latest release against main, heavy, 500 / 100 on 4 runners): a baseline over time,
so a slowdown shows without anyone comparing by hand. The summary and the artifact of each run stay under Actions → Bench.

### File index benchmark
GitHub → Actions → **File index benchmark** runs `Tests\RunTests.ahk FileIndexBench` (`Tests\Bench\FileIndexBench.ahk`) on Windows: it creates 64,000 empty files in 400 folders (one in ten with a Chinese name) and times a full rescan as ALTRun does it, writing and reading the cache, spelling the Chinese names for full pinyin, and searches with few and many matches (pinyin too); the numbers are in the run summary. It also runs on pull requests that change the file index, file search or `FuzzyMatcher`, so compare those numbers with the last run on `main`.

### Everything
GitHub → Actions → **Everything** checks ALTRun's Everything IPC (`Lib\Everything.ahk`) against a real Everything on Windows: 1.4 (stable) and 1.5 (beta), each downloaded from voidtools.com with a fixed version and SHA256 (to update, change both in `.github/workflows/everything.yml`). `Tests\Integration\EverythingCheck.ahk` searches a uniquely named test file and folder and checks the paths and the folder flag; with 1.5 it also runs Everything as the named instance "1.5a", as the 1.5 alphas did. Everything indexes only the test folder there (a folder index set with `-config`, no NTFS volumes), so the check doesn't wait for the runner's disks to be indexed. It runs on pull requests that change `Lib\Everything.ahk` or the check; the script also works on your own PC while Everything runs (`EverythingCheck.ahk <folder> <name>`). The unit tests (`Tests\Suites\EverythingTests.ahk`) use `Tests\FakeEverything.ahk` instead: a hidden window with Everything's class that answers like Everything, at once, late, never, or first with a stale reply.

AutoHotkey copies a string held in an object property every time an expression reads it, and `obj.prop .= x` builds a whole new string. With long strings (the file index keeps all names in one) that turns linear work into quadratic: build long strings in a local variable or an array, and keep text that is read in small pieces in a `Buffer` (`StrGet` at an offset).

### Quick Switch
GitHub → Actions → **Quick Switch** checks automatic switching (`Extensions.QuickSwitch.AutoSwitch`) on a real Windows desktop with `Tests\Integration\QuickSwitchCheck.ahk`. It starts a copy of ALTRun with AutoSwitch on, opens Explorer at a folder and an Open dialog at another, then switches from Explorer to the dialog in three ways: activating it (`SetForegroundWindow`), a simulated Alt+Tab and a click on its title bar. Each way is tried 5 times, and each time the dialog must show Explorer's folder within 5 s; ALTRun's Quick Switch log lines are printed for a round that fails. Then it opens the folder panel's ☆ menu (a click on the star, Alt+↓ in the search box) and closes it with Esc: the dialog must be in front again within 2 s; a failure prints every window that was in front after Esc. The dialog is also maximized and restored (Windows sends no move / size events then): within 2 s the panel must be only its search box over the middle of the title bar, then back where it was. In the panel's search box it searches for a file and for a folder and chooses the first result (Enter, and a click for the file): the dialog must go to the file's folder or to the folder and stay open, with the file's name in its file name box, the search box must be empty again, and ALTRun must log no error (#1010). With Explorer tabs (Windows 11 22H2 and later) a second tab at another folder is also opened (Ctrl+T, as a user does) and shown: switching to the dialog and the jump hotkey (Ctrl+G) must both go to that tab's folder, not to the first tab's. With `AutoSwitchOnOpen` on, a new Open dialog that opens while a window of the check (not a file manager) is in front and Explorer is behind it must jump to Explorer's folder as it opens. It runs on pull requests that change Quick Switch (`Src\Extensions\QuickSwitch*.ahk`, `FileDialogs.ahk`, `FileManagers.ahk`, `Lib\ExplorerTabs.ahk`) or the check, on main, and every Monday (a new runner image can change how windows come to the front; **Explorer tabs** runs every Monday too); run it by hand with more rounds to look for occasional failures. The script also works on your own PC (it takes over the keyboard and the screen for a few minutes): `QuickSwitchCheck.ahk <copy of the repository> [rounds] [part]`. The workflow runs its parts (`switch`; `panel`; `7-Zip` and then `WinRAR`) in three jobs side by side; without a part all of them run. The log says how long each kind of round took, so a job that gets much longer than the others can hand some over.


### Hotkeys
GitHub → Actions → **Hotkeys** presses custom hotkeys that run a custom command (`custom:<Id>`) on a real Windows desktop with `Tests\Integration\HotkeyCheck.ahk`. It starts a copy of ALTRun with two commands that write marker files with `cmd.exe` and three hotkeys: one runs the command without `{query}` (its marker must be written), one runs the `{query}` command while text is selected in an edit box of the check (the marker must hold that text, and the clipboard must be what it was before), and one points to a command that doesn't exist (nothing runs, ALTRun's log says so). It also double-taps left Alt (the search window shows; not over a window that holds the mouse like a game) and, after restarting ALTRun with `DoubleTap` = `LCtrl`, left Ctrl: two taps show it, two Ctrl+clicks in a row (picking files one by one) don't. The same ALTRun has `SingleTap` = `LWin`: one tap of left Win shows it and it stays in front (the Start menu didn't open), `Win+R` still opens the Run dialog without showing it, and a held Win (repeating as a held key does) doesn't show it. Each is tried 3 times; a failed round prints ALTRun's log. It runs on pull requests that change `App.ahk`, `CustomCommandProvider.ahk`, `ScriptProvider.ahk`, `ContentTypes.ahk`, `SelectionActions.ahk` or the check, and on main. The script also works on your own PC (it takes over the keyboard for about half a minute): `HotkeyCheck.ahk <copy of the repository> [rounds]`.
### File drag
GitHub → Actions → **Screenshots** (`.github/workflows/screenshot.yml`) checks the built-in screenshots on a real Windows desktop with `Tests\Integration\ScreenshotCheck.ahk`: it opens a window with known colors, takes screenshots of it with the mouse and the keys and compares sizes and pixels on the clipboard. Its eight parts run side by side; the list is at the top of the script. Started by hand it can run at another scale (**Scale of the screen**) or a single part (**Only this part**). Try a new check alone this way before pushing it, and run 150% once before merging. In the script, wait for what should happen (`WaitFor(() => ...)`) instead of a fixed `Sleep`: a runner can be several times slower than usual. (Not to be confused with `screenshots.yml`, which takes the pictures for the README and the wiki.)

GitHub → Actions → **File Drag** drags with the real mouse on a Windows desktop with `Tests\Integration\FileDragCheck.ahk`. It starts a copy of ALTRun with one pinned file and checks two cases: dragging that file (row 1 of the empty search box) onto an Explorer window copies it there, keeps the original (`FileDrag` offers only copy and link, never move) and hides the search window; pressing Esc during the drag copies nothing and keeps the window. The Esc part also runs with script threads busy during the drag (`Tests\Fixtures\FileDragBusy.ahk`): such a thread takes messages from the queue the drag loop reads, so Esc can arrive in ALTRun instead. That is why `FileDrag` holds the script's timers back until the drag ends, and why `SearchKeys` hands such an Esc to `FileDrag.Cancel`, which sends it again as real input. It runs on pull requests that change `Lib\FileDrag.ahk`, `SearchKeys.ahk`, `SearchWindow.ahk` or the check, on main, or by hand.
### First run
GitHub → Actions → **First run** checks the question a new installation asks at its first start (`App.AskLaunchAtLogin`) with `Tests\Integration\FirstRunCheck.ahk`, against the real Startup folder: with no Data folder the question shows, nothing is in the Startup folder while it waits and `ALTRun.json` already has `LaunchAtLogin` 0; No keeps it off; the next start doesn't ask again; Enter (Yes, the default button) writes the start-up shortcut; an `ALTRun.json` from an earlier version or an `ALTRun.ini` upgrade isn't asked. It runs on pull requests that change `App.ahk`, `AppSettings.ahk` or the check, and on main. On your own PC it puts back the Startup / Send to / Start menu `ALTRun.lnk` that were there: `FirstRunCheck.ahk <copy of the repository>`.
### Delayed start
GitHub → Actions → **Delayed start** checks the script library's `Delayed Start.ahk` (and the administrator helper's task) against the real Windows Task Scheduler with `Tests\Integration\DelayedStartCheck.ahk` (run as `Tests\RunTests.ahk DelayedStartCheck`): first as a new standard user, which is what matters (`schtasks /SC ONLOGON` needs an administrator, the COM interface ALTRun uses doesn't), then as the administrator the runner is. It registers tasks through `DelayedStart.Sync`, reads them back, changes and removes them, and turns a startup app made for the check off and on again. It runs on pull requests that change the script or the check, and on main; on your own PC it only touches its own task folder (`\ALTRun\<user name> check`) and deletes it again.

## Quality checks and limitations

- `Tests\RunTests.ahk` covers pure logic such as matching, query parsing, settings migration, ranking, clipboard and indexes; it is not a full manual UI test.
- A test is a static method of a class in `Tests\Suites\` whose name doesn't start with `_` (those are helpers); it runs without being registered anywhere. A test must put back the settings, UI language and logging switches it changes, or it fails, so tests don't depend on their order. Every setting the code reads must have a default in `AppSettings.Defaults()` (checked by `SettingsKeys`).
- The Tests workflow runs the tests in five groups side by side (one job each, `RunTests.ahk -Shard N/5`), next to a job with the other checks. A new suite class goes into `TestRunner.Suites` and into one group of `TestRunner.Shards` (a suite in no group fails the run); a single slow test can run in another group than its suite through `TestRunner.MovedTests` (a name there that isn't a test fails the run). A test that takes 2 s or more prints a `SLOW` line, and each group prints its time: when one group gets much longer than the others, move a suite or a slow test.
- A script library script with code worth testing (`docs\scripts\PT Tools.ahk`, `SPF2M.ahk`, `Delayed Start.ahk`) stays one self-contained file and starts its window only `if (A_LineFile = A_ScriptFullPath)`, so `Tests\RunTests.ahk` can `#Include` it and test its classes (`PTToolsTests`, `DelayedStartTests`). Its class names must not clash with ALTRun's (`PTCalc`, not `Calc`); what it copies from ALTRun is compared with the original by a test.
- Windows CI runs unit tests, syntax checks and the name check (`Tests\Tools\NameCheck.ahk`, see "Avoid name clashes" below), and checks Preferences layout, Wiki page pairs and documentation links.
- CI runs AutoHotkey scripts through `Tests\Tools\RunAhk.ps1`, which gives each one a time limit (unit tests 10 minutes, each syntax check 2 minutes, screenshots 25 minutes). A script stuck on a dialog nobody closes (for example an error shown in a window while a class is set up) is stopped, and the title and text of its windows are printed in the log, so the dialog's message shows what went wrong. The jobs also have `timeout-minutes` as a last resort.
- Screenshot tests check major windows across languages and themes; they do not verify every interaction.
- Performance benchmarks simulate common operations on Windows and compare before / after timings; compare runs in the same environment.
- Wiki automation detects missing pages and broken links, but cannot tell whether explanations are accurate or cover every setting. When settings change, check the code and both language versions item by item.
- Runs of workflows whose file is gone (temporary probes) stay in the Actions sidebar. GitHub → Actions → **Clean up runs** (`.github/workflows/cleanup-runs.yml`) lists the workflows whose file is missing on every branch, with their runs; run it with "delete" on to delete those runs. Run it after removing a temporary workflow and its branch.

### Diagnosing key problems on a user's PC

Some key problems only happen on one PC, with a real keyboard: injected keys on CI don't reproduce them. `Tests\Tools\KeyDiag.ahk` records which keys reach which window there. Run it with AutoHotkey v2, with the same rights as the program in question; it stays in the tray, also while ALTRun exits and restarts.

- It records only while ALTRun or a program in `KeyDiagSettings.Watch` is in front: each key down / up (letters, digits, symbols and typed text show only as `key`), whether it came from the keyboard or was sent by a program, auto-repeat, the windows coming to the front, menus opening, and ALTRun quitting and starting. Window titles are not recorded.
- When the window in question shows (`KeyDiagSettings.Trigger*`), it beeps and saves `KeyDiag-hit-<time>.txt` with the 15 s before it, the keyboard settings and the programs running (names and versions). Files go to `%LOCALAPPDATA%\ALTRun\KeyDiag`; the user sends that one file.
- `Ctrl+F9` runs an automatic test from `KeyDiagSettings.TestWindow`: ALTRun's hotkey, the quit text, Enter (briefly and held with auto-repeat), a check for the window, then ALTRun restarts. `Ctrl+F10` saves a report of the last 60 s.
- The defaults are set for the case it was written for: Total Commander's Synchronize directories window opened a properties dialog after Alt+Space and Enter on Quit, because it took the lone Enter key-up as Alt+Enter: a key-up that arrives while the window is active but its focus isn't restored yet comes as `WM_SYSKEYUP` (fixed in 2026.11.09, for a local keyboard and for remote desktop tools: they inject every key, so it is never "physically" down; check Enter's logical state, not `GetKeyState(..., "P")`). A program sending the keys shows as `sent by a program (0x...)`: `0x43524430` ("CRD0") is Chrome Remote Desktop. For another problem, change the settings at the top.

## Code style
- **Files and classes**: one class per file, file name = class name, PascalCase (`SearchWindow.ahk` → `class SearchWindow`)
- **Folders**: `Lib\` holds general-purpose libraries with nothing ALTRun-specific that could be reused in other projects; ALTRun's own code goes in the matching subfolder of `Src\`
- **Naming**: PascalCase for classes, methods and properties; camelCase for local variables; internal members start with `_` (`_Layout()`, `_cache`)
- **Avoid name clashes**: AutoHotkey names are case-insensitive, so `_tick` and `_Tick()` are the same name
  - A property that holds a function (a timer callback, a callback passed in) gets a suffix, so it can't take a method's name: `_tickTimer`, `_pollTimer`, `onDoneFn`. A class-level `static _tick := ...` next to a method `_Tick()` fails while the class is set up, before ALTRun can catch the error, so ALTRun (and the unit tests) stop on a dialog at startup; `this._tick := ...` fails when the line runs. CI checks both with `Tests\Tools\NameCheck.ahk` (it also looks at methods inherited from another class in the project); run it yourself with `AutoHotkey64.exe /ErrorStdOut Tests\Tools\NameCheck.ahk`
  - Don't give a local variable the name of a class or a built-in function: `pinyin` hides the `Pinyin` class, `path` the `Path` class, `file` AutoHotkey's `File` class and `log` its `Log()` function; use `filePath`, `handle`, `logFile`. `#Warn` reports these
- **Comments**: every file starts with a description of what it's for and how to use it; comments in the code explain "why" and are written in English. `git blame` skips commits listed in `.git-blame-ignore-revs` (such as the one-time translation of the comments) once you run `git config blame.ignoreRevsFile .git-blame-ignore-revs`; GitHub uses it automatically
- **Errors**: in new or changed logic, catch a failure you can expect by its type (`catch OSError as e`, `catch TargetError`, `catch ValueError`) and handle it: log it with what was being done (`Logger.Warn` / `Logger.Error`), tell the user when it is their action, or fall back. Use `try` without `catch` only where skipping on failure is the right behavior (a window that may already be gone, an optional cleanup such as deleting a temporary file), and say why at the end of the line. An error nothing catches reaches `ErrorHandler` (the "unexpected error" notice and the log), which is right for bugs, not for failures that are part of normal use. The existing bare `try` lines aren't changed in bulk: they are reviewed when the code around them changes
- **Settings**: add new settings to `AppSettings.Defaults()`; for changes to the structure of existing settings see "Changing the settings structure" above
- **UI text**: the English original goes in `I18n.ahk`, translations go in every language file in `Resources\Lang\`, see "Translating the interface" above
- **Encoding**: UTF-8; `ALTRun.ahk` stays UTF-8 with BOM + CRLF, every other file UTF-8 + LF

A few AutoHotkey v2 pitfalls:
- A very large `static X := Map(...)` fails with "Declaration too long"; build it inside a method instead
- Strings passed to functions by value are copied whole: passing a big string (a whole file) to a function over and over in a loop makes the time grow with the square of its length; pass it by reference (`&text`), see `Lib\JSON.ahk`; for a regular expression over a long text use `TextTools.MatchLong(&text, ...)`
- Lines starting with `Perf:` in the debug log (`General.SaveLog`) are the timings of startup phases, slow searches and slow background tasks; use `Logger.Ms()` / `Logger.Time(label, start)` to record new ones, and wrap timer callbacks in `Logger.Watch(label, fn)` (logged only over 50 ms)
- Don't download with `Download()` on the main thread (the whole program stops until it finishes); use `HttpGet.Start(url, done, fail)` to download in the background
- To run a program and read what it prints, use `ChildProcess.Start(commandLine, done, options)` (`Lib\ChildProcess.ahk`) instead of `RunWait` or `cmd /c ... > file`: it starts the program itself (no cmd.exe, so `& | > %` in an argument stay text; quote each argument with `Win.QuoteArg`), reads its output on a short timer without waiting, and runs it in a job object, so `ChildProcess.Kill`, its timeout and ALTRun ending stop everything it started. Programs it starts end with it, unless `KeepStarted` (then only the program itself is ended; the Scripts extension's background runs use it). Output that isn't UTF-8 is read as the OEM code page, or the `Codepage` given (0 = ANSI, what AutoHotkey writes by default). A batch file is still read by cmd (Windows starts it through cmd even when started directly), so `& | > "` in its arguments are not safe
- To learn about changes in a folder, use `FolderWatcher` (`Lib\FolderWatcher.ahk`, call `Poll()` on a `WinTimer`, it doesn't wait) instead of rescanning the folder on a timer; when closing it waits for the pending read to finish before releasing the buffer. It watches subfolders, so a folder inside another one in its list (the Start Menu's Programs folder) is left out (`Inside` counts them)
- When a nested function changes an outer variable, pass the result back through an object (`state := {Result: ""}`)
- Give every `Edit` control a row count (`r1 -Multi`), otherwise long text turns it into a multi-line box (a test checks this)
- `RegExMatch` / `RegExReplace` throw (PCRE error -10) when the text starts with half of a surrogate pair standing alone or ends with a first half (an emoji cut in two, which can be in file names, window titles, the clipboard or a `SubStr` of a text), wherever the match starts, and a search that starts on such a half (StartingPos, or right after a match) throws -11 (AutoHotkey v2.0.32 also threw on text starting with U+FC00-U+FFFF such as `，（Ａ` or ending with U+F800-U+FBFF such as `﨑`, a typo fixed in v2.0.33). So outside `TextTools.ahk` always use `TextTools.Match(text, pattern, &m, start)` / `TextTools.Replace(text, pattern, replacement)` on text ALTRun doesn't write itself; they give the same result for patterns that don't need such a half right after `^` or before `$`. The project test `RawRegex` flags a direct call (or `~=`) whose text isn't a string literal. Never run a regex on one character taken out of a text (`Loop Parse`, `SubStr(text, i, 1)`): it can be half an emoji; check `Ord()` ranges or `TextTools.IsLoneSurrogate` first
- `A_Clipboard` and `ClipboardAll()` throw "Can't open clipboard for reading / writing" when another program keeps the clipboard open longer than AutoHotkey waits (1 s): WeChat does while it puts a copied picture there (#730). So outside `Lib\ClipboardData.ahk` read and write the clipboard only with `ClipboardData.ReadText(&ok)` / `Save(&ok)` / `Write(value)` / `Files(&ok)`, which log and return instead (`ok` / the result says whether it worked); a command the user ran puts text there with `ActionCatalog.SetClipboard(text)`, which tells the user when the clipboard is busy. The clipboard history tries a busy copy again (`ClipboardProvider.BusyTries`), copied images too (`SaveImage(file, &busy)`). The project test `ClipboardAccess` flags a direct use
- Treat every `#Warn All` warning as an error

## Submitting a pull request
1. Create a branch from `main`; one pull request does one thing
2. Before submitting, make sure all unit tests pass and `/validate` shows no warnings (see "Environment" above)
3. Include tests with new features or fixes (`Tests\Suites\`)
4. For UI changes, attach screenshots; the screenshots in the README / wiki are generated by the Screenshots workflow (see "Documentation" above) with the English UI and made-up sample data; don't include anything personal or work-related
5. For user-visible changes, update the README (English and Chinese), `CHANGELOG.md` and, where needed, the wiki (the English page and the `-zh` Chinese page)

By submitting code, you agree to release your contribution under the [GPL-3.0](https://github.com/zhugecaomao/ALTRun/blob/main/LICENSE) license.
