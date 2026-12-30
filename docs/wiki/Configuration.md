**English** · [中文](Configuration-zh)

# Settings reference (ALTRun.json)

All settings and user data are saved in `Data\ALTRun.json` in the program folder (UTF-8 text; versions up to 2026.09.26 kept it in the program folder itself, and it's moved into `Data\` the first time you start after upgrading). When the program folder isn't writable (for example under `C:\Program Files`), `%APPDATA%\ALTRun\Data\` is used instead; Preferences → Advanced → Settings and data → Change Location... moves it to another folder (for example in a synced folder, see [sharing settings between PCs](FAQ#using-the-same-settings-on-several-pcs)). Most settings can be changed in the Preferences window (each has a line of gray help text below it): **OK** saves and closes, **Apply** saves and stays on the current page, **Cancel** discards your changes, **Help** (`F1`) opens the documentation for the current page; settings take effect after ALTRun reloads, which happens automatically. You can also edit the file directly (press `F4` in the search window, or Preferences → Advanced → Edit ALTRun.json...), and **ALTRun reloads automatically when you save it**.

**Which settings did I change?** Preferences → Advanced → Troubleshooting → "Changed Settings..." lists the settings in `ALTRun.json` that differ from the defaults, one per line as `setting: default → now` (for example `General.SecondaryHotkey: "!r" → ""`). Lists such as custom commands or snippets show only how many items they have (`CustomCommands: [12] → [18]`); a line starting with `+` is a key this version doesn't use (a typo, or one left by an older version). Changes not yet applied in Preferences aren't included. Useful before "Restore Defaults..." or when you compare two PCs; "Report a Problem..." includes the same list without the text values (see [How do I report a problem?](FAQ#how-do-i-report-a-problem)).

![Changed Settings](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/changed-settings.png)

- Missing entries are filled in with their defaults automatically, so you only need to write what you change
- A number outside the range a setting works in (a window width of 50, say) is moved to the nearest allowed value, and one that isn't a number gets the default; each change is written to the log
- If the file has a syntax error (a missing comma, say), ALTRun tells you where (line and column), keeps the original renamed to `ALTRun.json.bad` and starts with the default settings; fix it and rename it back
- `SchemaVersion` is the version of the settings format; don't change it by hand. When the format is upgraded, ALTRun converts it automatically and makes a backup

## Searching settings
The box above the page list (or `Ctrl+F` anywhere in Preferences) finds a setting by the words it shows. Since 2026.12.16.

![Preferences with "keep" in the search box: the pages without a match are gray in the page list](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-search.png)

- Type a few letters of a setting's label, check box, button, section title or description, in the language Preferences is shown in. Each word typed has to be in the setting's text or in its page's name: `clipboard keep` finds "Keep items" on the Clipboard page.
- Pages without a match turn gray in the list; they stay where they are, so the list doesn't move while you type. If the page shown has no match, the first page with one is shown.
- On the page shown, a bar in the highlight color left of a setting marks each one that matches (a setting whose words match only through the page's name gets no bar).
- In the box: `↓` / `↑` go to the next / previous page with a match (round at the ends); `Enter` puts the focus on the first matching setting of the page shown; `Esc` empties the box (`Esc` in an empty box closes Preferences, as anywhere in the window).
- Not searched: what is typed in boxes or chosen in drop-down lists, and the items of list pages (custom commands, snippets, scripts...).
- The first search after opening Preferences builds every page (pages are otherwise built when first shown), so it can take a moment.

## Preferences pages and documentation

The **Help** button at the bottom of Preferences, or `F1`, opens the documentation for the current page. This table lists every Preferences page and its Wiki entry:

| Preferences page | Documentation |
|---|---|
| General / Advanced | [Settings reference](Configuration) |
| Search Window / Features / Usage | [Search and shortcuts](Usage), [Pinned, frequent and recent items](Recent) (empty search box); items on the Features page: [Browser bookmarks](Bookmarks), [Window switching](Window-Switching), [Menu search](Menu-Search), [System commands and terminal](System-Commands) |
| Web Search | [Web search](Web-Search) |
| Appearance | [Themes](Themes) |
| Applications | [Settings reference: Applications](Configuration#features) |
| File Search / Search Sources | [File search](File-Search) |
| Custom Commands | [Custom commands](Custom-Commands) |
| Snippets | [Snippets](Snippets) |
| Clipboard | [Clipboard history](Clipboard) |
| Calculator | [Calculator](Calculator) |
| Scripts | [Scripts](Scripts) |
| Keyboard / Hotkeys | [Custom hotkeys](Hotkeys) (Caps Lock, switching to English, the Space and Tab keys: see also [Shortcuts](Usage#shortcuts)) |
| Variables | [ALTRun's own environment variables](Custom-Commands#altruns-own-environment-variables) |
| Quick Switch | [Quick Switch](Quick-Switch) |
| Dialog Panel | [Dialog Folder Panel](Quick-Switch-Panel) |
| Date Stamp | [Date Stamp](Date-Stamp) |
| Screenshots | [Screenshots](Screenshots) |

## Working with lists

Lists that use the standard Preferences list editor share the same context menu. Right-click a row, or focus the list and press the Menu key or `Shift+F10`. Right-clicking a row selects it before opening the menu.

- With a row selected: **Edit** (the default command, also available by double-clicking), **Delete**, **Move Up** / **Move Down**, **Add**, then any actions specific to that page.
- With no row selected: **Add** and the page-specific actions remain available; **Edit**, **Delete** and the moves are omitted.
- With several rows selected: only **Delete** (all of them), **Add** and the page's actions work; the others are grayed.

**Deleting several at once** (since 2026.12.16): select several rows with `Ctrl+click` / `Shift+click` (or `Ctrl+A` for all rows shown), then press `Delete` (also with one row), the **Delete** button or **Delete** in the menu. You're asked once, with how many and the first 10 names; on the Custom Commands page the question also names the hotkeys that run them, which are deleted with them. Nothing is saved until OK / Apply, so Cancel brings them back.

| You want to delete | Do this |
|---|---|
| A few rows | `Ctrl+click` each, then `Delete` |
| A range | click the first, `Shift+click` the last, then `Delete` |
| Every row containing a word | type it in the filter box, `Ctrl+A`, `Delete`: only the rows shown are selected |

With several rows selected, **Edit**, **Duplicate...**, Move Up / Move Down (`Alt+↑` / `Alt+↓`) and the actions for one row do nothing; click one row to use them again.

**Changing the order** (since 2026.11.25): select a row and press `Alt+↑` / `Alt+↓`, or use **Move Up** / **Move Down** in the menu (the menu shows the keys). The order is the order in the settings file, and for example the order of your commands in the [actions panel of a selection](Usage#actions-on-selected-content) and of the "Search with" rows. Moving works in every list on this page's editor (custom commands, content types, snippets, web search engines, hotkeys, folder sync), and is saved with OK / Apply like any other change.

| Situation | Move Up / Move Down |
|---|---|
| The first row / the last row | Move Up / Move Down is grayed, the key does nothing |
| Text in the filter box | both are grayed: the row above on screen may not be the item before; clear the filter first |
| No row selected | not in the menu |

The menu provides the same commands as the buttons below the list and its **More** menu (Move Up / Move Down are only in the menu). Page-specific actions vary by list and may include checking entries, importing or other operations.

**Filter box**: lists with a box above them show only the rows that contain every word you type (words separated by spaces, in any column, any order, case-insensitive). A word of Latin letters also matches Chinese text by pinyin, as in the search window (since 2026.12.16): the initials anywhere in it, or the full pinyin.

| Type | Shows a row with |
|---|---|
| `date` | `{date}` in any column |
| `sjc` or `jc` | 时间戳 (initials shi jian chuo; `jc` = 间戳) |
| `shijian` | 时间戳 (full pinyin of 时间) |
| `sjc date` | 时间戳 in one column and `{date}` in another |
| `sic` | not 时间戳: letters only in order (s-i-c) are not enough, so a filter does not keep unrelated rows |

While the box has text, Move Up / Move Down are grayed (see above). Clear the box to see every row again.

## Structure
```jsonc
{
  "SchemaVersion": 8,
  "General":    { ... },          // general
  "Window":     { ... },          // the search window (Preferences → Search Window)
  "Keyboard":   { ... },          // Caps Lock, input method, Space / Tab keys (Preferences → Keyboard)
  "Appearance": { ... },          // appearance
  "Features":   { ... },          // the search features
  "Extensions": { ... },          // extensions
  "Hotkeys":        [ ... ],      // custom hotkeys
  "CustomCommands": [ ... ],      // custom commands
  "ContentTypes":   [ ... ],      // content types, see the Content types page
  "Snippets":       [ ... ],      // snippets
  "SyncTasks":      [ ... ],      // folder sync tasks, see Folder sync
  "EnvironmentVariables": [ ... ], // ALTRun's own environment variables: [{"Name", "Value"}], see Custom commands
  "DataLocation":   "%OneDrive%\\ALTRun"   // optional: use this data folder instead
}
```

`DataLocation` only works in the file at the default location (`Data\ALTRun.json`, or `%APPDATA%\ALTRun\Data\ALTRun.json`): when it's there, ALTRun uses the settings and data in that folder, and the file at the default location only points the way. Normally you set it in Preferences → Advanced → Settings and data → Change Location... rather than by hand; environment variables work (`%COMPUTERNAME%` gives each PC its own folder; a variable a PC doesn't have makes that PC use the default folder), and relative paths start from the program folder. A drive root is written with its backslash (`"D:\\"`). When you later move the data from a drive root to another folder, only ALTRun's own files, its clipboard history and the icons your settings use are copied, not the rest of the drive.

## General
Preferences → General, on two tabs: **Opening and startup** (hotkeys, double-tap, launch at login, updates, tray icon, the "Send to" and Start menus) and **Language and programs** (language, file manager, browser, text editor). `SelectionHotkey` and `SelectionOpenHotkey` are on the "Content Types" page.

![Preferences → General → Opening and startup](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-general.png)

![Preferences → General → Language and programs](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-general-programs.png)

| Key | Default | Description |
|---|---|---|
| Hotkey | `!Space` | The ALTRun hotkey (AutoHotkey syntax: `!` Alt `^` Ctrl `+` Shift `#` Win; Preferences records the keys directly, see [Setting hotkeys](Hotkeys#setting-hotkeys)); empty = none, allowed only while `SecondaryHotkey` or `DoubleTap` is set (with neither it becomes `!Space` again, so ALTRun can always be shown) |
| SecondaryHotkey | `!r` | Second hotkey (Alt+R); empty = none |
| DoubleTap | empty | `Ctrl` / `Shift` = pressing this key twice quickly also opens ALTRun (like Listary): the same key twice, so left Shift then right Shift doesn't count; `LCtrl` / `RCtrl` / `LShift` / `RShift` = only the left or right one; `LAlt` = the left Alt (not the right one: it is AltGr on many keyboards; a lone Alt press also opens the menu bar of some programs, which the second press closes again); empty = off |
| DoubleTapNotInGames | 1 | 1 = double-tapping does nothing while a game is in front: a program in exclusive full screen, or one that hides the pointer and keeps the mouse (confines or captures it), or hides it covering its whole monitor (only when Windows' "Hide pointer while typing" is off: that hides it while you type in any window, so it can't be told apart). The desktop, the taskbar and ALTRun itself never count; hotkeys always work. With the debug log on, each ignored double-tap writes why. It also covers `SingleTap`; in Preferences it is grayed out while neither is used |
| SingleTap | empty | Only in `ALTRun.json`, not in Preferences: `Win` = one tap of the Win key alone (either side) also opens ALTRun; `LWin` / `RWin` = only the left or right one; empty = off. A short press then no longer opens the Start menu (holding the Win key a moment and letting go does, as do `Ctrl+Esc` and a click on Start), and `Win+E` and other Win shortcuts work as before. See [Opening ALTRun with the Win key alone](Hotkeys#opening-altrun-with-the-win-key-alone) |
| HotkeySides | 0 | 1 = hotkeys recorded in Preferences keep the side of `Ctrl` / `Alt` / `Shift` / `Win` you press (`<!Space` = left Alt + Space only), see [Setting hotkeys](Hotkeys#setting-hotkeys); hotkeys already set don't change |
| SelectionHotkey | `^!\` | Press it after selecting text / files / a URL to open their actions directly (Ctrl+Alt+\), see [Actions on selected content](Usage#actions-on-selected-content); empty = off |
| SelectionOpenHotkey | empty | Press it after selecting a file: its content type's Open (Enter) command opens it at once; without one, the actions as above, see [the open hotkey](Content-Types#opening-a-selected-file-with-it-the-open-hotkey); empty = off |
| Language | `auto` | `auto` follows the Windows display language, or a language code: `en` / `zh-CN` (Simplified Chinese) / `zh-TW` (Traditional Chinese) / `ja`; apart from English, each language is a file in `Resources\Lang\` (the old `zh` means `zh-CN`) |
| LaunchAtLogin | 1 | Launch ALTRun at login (a new installation asks at its first start and is off until you answer Yes) |
| ShowTrayIcon | 1 | Show the tray icon; without it, open Preferences with `F2` in the search window or its menu icon |
| FileManager | `explorer.exe` | Program that opens folders, optionally with parameters, for example `C:\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S` (Total Commander: `/O` reuse the open window, `/T` new tab, `/S` active panel) or `C:\Apps\Arke\arke.exe`; what works with each file manager: [File managers](File-Managers); quote a program path with spaces. `{path}` in the parameters places the path: the folder to open; for Reveal in File Manager (`Ctrl+Enter`), in Total Commander the file or folder itself (ALTRun adds `/P`, so Total Commander opens the folder that holds it and selects it), in other file managers the folder that holds it. For example, Total Commander always in the right panel: `TOTALCMD64.exe /O /T /R={path}`. A path with spaces is quoted automatically, unless `{path}` is already inside quotes, so `/R={path}` and `/R="{path}"` both work. Without `{path}`, the path is added after the parameters as before. Environment variables work, e.g. `%OneDrive%\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S`; when the program isn't found, File Explorer opens the folder (noted in the log) |
| SwitchToOpenFolder | `1` | 1 = a folder that is open in a File Explorer window or tab already is shown there instead of being opened again (Preferences → General → "Switch to a folder that is already open"); "Reveal" selects the file in it. Checked before FolderNewTab. Only with File Explorer as FileManager; see [File managers](File-Managers#folders-that-are-already-open) |
| FolderNewTab | `0` | 1 = open folders in a new tab (Preferences → General → "Open folders in a new tab"). File Explorer: a new tab of the Explorer window used last (the one in front before ALTRun was shown, else the frontmost one on the current virtual desktop), with the file selected for "Reveal"; Windows 11 22H2 or later, and a new window as before when no Explorer window is open, a network folder doesn't answer within 0.5 s (a server that is offline), or it doesn't work. Total Commander: `/O /T` are added when the parameters don't have them. Arke (0.8.0 or later, FileManager's file name `arke.exe`): a new tab of the Arke window in front before ALTRun was shown, else the one used last, asked through Arke's interface, with the file selected for "Reveal"; `arke.exe "folder"` as before when no Arke window is open or it doesn't answer (see [File managers](File-Managers#arke)). Other file managers: use their own parameters in FileManager |
| Browser | empty | Program that opens web pages (bookmarks, browser history, web searches, web address commands, links in selected text, help pages), optionally with parameters, for example `"C:\Apps\Vivaldi\vivaldi.exe" --new-window`; quote a path with spaces. Environment variables work. Empty = your default browser; when the program isn't found, the default browser opens the page (noted in the log). Only `http` / `https` addresses use it: other links (`mailto:`, `ms-settings:`...) open in the program Windows has for them. Web page results show this browser's icon |
| Editor | `""` | The text editor (Preferences → General → "Text editor"): edits scripts (`F3`, double-click in Preferences → Scripts) and `ALTRun.json` (`F4`, Preferences → Advanced → "Edit ALTRun.json..."), and opens ALTRun's log, sync task logs and the output of `output` scripts. Parameters allowed, e.g. `"C:\Program Files\Microsoft VS Code\Code.exe" --reuse-window`; quote a path with spaces; environment variables work. Empty, or the program isn't found (noted in the log): editing uses the program Windows has for the type's **Edit** (`.json` usually has none), else Notepad; logs and output open in the default program for the type, else Notepad. Earlier versions kept it as `Features.Scripts.Editor` (Preferences → Scripts → "Edit with"), moved here when loading |
| SendToMenu | 1 | Add to Explorer's "Send to" menu: one file or folder opens the editor of a new custom command, several are added at once, see [Adding commands](Custom-Commands#adding-commands) |
| StartMenuShortcut | 1 | Add to the Start menu |
| CheckForUpdates | 1 | Check GitHub for new versions in the background at startup and every 6 hours after; a new version is shown in the search window, see [One-key updates](Installation#one-key-updates) |
| SaveLog | 0 | Write a debug log (`%Temp%\ALTRun.log`), including how many milliseconds each startup phase and any search over 30 ms took (lines starting with `Perf:`; what you typed is not recorded) |

## Window
Preferences → Search Window. Up to settings version 6 (ALTRun 2026.11.12) these were in `General` (`StatusBar` and `Placeholder` in `Appearance`, `RecentCount` in `Features.Recent`); they are moved when upgrading.

| Key | Default | Description |
|---|---|---|
| HideOnDeactivate | 1 | Hide the search window when it loses focus |
| SingleClick | 0 | 1 = a click on a result runs it, as `Enter` does (Preferences → Search Window → Behavior → "Open a result with a single click"); 0 = a click selects, a double-click runs |
| KeepLastQuery | 0 | Keep the last search (input, file search mode and selected row) when the window opens, with the text selected: `Enter` runs it again; typing or `Backspace` starts a new search (and leaves file search); `Space` starts a new file search. Taken over from `KeepInput` when upgrading from 2.x |
| KeepLastQueryMinutes | 5 | With `KeepLastQuery` on, keep the last search only for this many minutes after it was made; after that the window opens with an empty search box. `0` = no limit |
| ShowTips | 1 | Show a usage tip, a different one each time, as gray text in the empty search box |
| StatusBar | 1 | Status bar at the bottom of the search window (shown when there are results: what `Enter` and `→` do); 0 = off |
| Placeholder | "" | Gray text in the empty search box; empty = the default "ALTRun Search", only spaces = show nothing (not shown while there is a usage tip) |
| ShowPinned | 1 | The empty search box lists the pinned items (`Features.Recent.Pinned`) first |
| ShowFrequent | 0 | ... then the most often opened items (opened at least twice), at most `FrequentCount` of them ([details](Recent#frequently-used-items)) |
| FrequentCount | 5 | How many frequently used items show with `ShowFrequent` on |
| ShowRecent | 0 | ... then the recently opened items, at most `RecentCount` of them. A settings file from before 2026.11.13.13 without this key: on when `RecentCount` was more than 0; `Features.Recent.Enabled` 0 (the old switch on the Features page) turns both off |
| RecentCount | 5 | How many recently opened items show with `ShowRecent` on |

## Keyboard
Preferences → Keyboard (`SwitchToRunning` is on the Search Window page). Up to settings version 6 these were in `General`.

| Key | Default | Description |
|---|---|---|
| CapsLock | empty | Like on a Mac: `Layout` = pressing Caps Lock switches to the next input method (like `Win+Space`), `Mode` = it switches the Chinese / English mode of the input method; holding it for 0.3 s turns caps lock on or off. Empty = Caps Lock works as usual. See [Caps Lock switches the input method](Hotkeys#caps-lock-switches-the-input-method) |
| CapsLockNotify | 1 | Show "Caps Lock On / Off" when caps lock is turned on or off; 0 = no notice |
| CapsLockElevated | 0 | 1 = Caps Lock switching also works in windows running as administrator: a scheduled task runs a small helper with administrator rights (shared with Quick Switch's `AdminDialogs`), while ALTRun itself keeps normal rights. See [Caps Lock switches the input method](Hotkeys#caps-lock-switches-the-input-method) |
| SwitchToEnglishInput | 0 | Switch to English when the search window opens: 0 = off, 1 = English (United States) keyboard (only switches between input methods that are already installed; no keyboard layout is added), 2 = English mode of the current input method (same input method, its Chinese mode turned off) |
| RestoreInput | 1 | With `SwitchToEnglishInput` on, switch back to the previous input method or mode when the window hides (with 1: not needed, and not done, when Windows is set to use a separate input method for each app window; switched back to a Simplified Chinese input method, the window in front is then set to Microsoft Pinyin's default mode, Chinese or English as in Pinyin's settings, however the window hid) |
| SpaceToRun | 0 | After typing, Space runs the selected result and `Shift+Space` types a space |
| SwitchToRunning | 0 | 1 = `Enter` on a program that already has a window open switches to it, `Shift+Enter` starts another (Preferences → Search Window → Behavior → "Enter switches to a program that is already running"; see [Window switching](Window-Switching#switching-to-a-program-that-is-already-running)); 0 = it starts again |
| TabKey | `"Complete"` | What `Tab` does in the search window: `"Complete"` autocompletes (on a folder, browses into it); `"Next"` goes to the next result (`Shift+Tab` the previous one, wrapping around), and `Ctrl+Tab` autocompletes |
| HistorySize | 30 | How many recent searches to remember (`Ctrl+↑` / `Ctrl+↓`, [`hs`](Usage#search-history)) |

## Appearance
Preferences → Appearance, on two tabs: **Theme** (the themes, and the buttons for making, importing and finding custom ones) and **Size and position** (window width, visible results, density, which screen, the remembered position, fading).

![Preferences → Appearance → Size and position](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-appearance-size.png)

| Key | Default | Description |
|---|---|---|
| Theme | `System` | Theme name, see [Themes](Themes); `System` follows the Windows light / dark mode |
| Density | `Normal` | Density for every theme: `Comfortable` (the theme's own size) / `Normal` / `Compact`, see [Themes](Themes#density). Upgrades get `Comfortable` (keeps the previous size) |
| Width | 700 | Search window width (pixels, scaled with the display; at least 450) |
| VisibleRows | 8 | Maximum number of result rows shown (1–9) |
| ShowOn | `Mouse` | Which screen the search window opens on: `Mouse` the one with the mouse pointer / `Primary` the main screen / `Active` the one with the active window. Preferences and the dialogs opened from the search window (e.g. a new custom command) open on the screen the search window is on; Preferences opened from the tray icon, on the one with the mouse pointer; opened with a hotkey while the search window is closed, on the one with the active window |
| Fade | 0 | Fade the search window in and out when showing and hiding (about 120 ms in, up to the theme opacity; about 100 ms out); the window still gets focus at once, so typing is never delayed |
| RememberPosition | 0 | Remember the position after dragging the search window (drag the empty space around the input box) |
| Position | `{"X": 500, "Y": 200}` | The remembered position, in thousandths of the screen's work area: X 0 = far left, 1000 = far right; Y is the window's top edge measured from the top. Default = centered horizontally, 20% from the top |

## Features
Every feature has `Enabled` (1 = on).

Preferences → Features, on three tabs: **Turn on or off** (every feature with a short description; "Large type" and "Windows context menu" belong to the action panel), **Bookmarks and windows** (the keywords of bookmarks, browser history, windows and menu search, "Show in normal search" for bookmarks and windows, other browsers) and **Terminal and system** (terminal prefix and shell, confirming system actions, Windows Settings pages, the notification after hiding a window, hidden commands). The options of a feature that is turned off are grayed out. Applications, File Search, Web Search, Calculator, Clipboard, Snippets, Scripts and Screenshots have a page of their own.

![Preferences → Features → Turn on or off](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-features.png)

![Preferences → Features → Bookmarks and windows](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-features-windows.png)

![Preferences → Features → Terminal and system](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-features-system.png)

### Applications
| Key | Default | Description |
|---|---|---|
| Folders | Start menu (current user / all users), desktop (current user / public) | Indexed folders; [path variables](Custom-Commands#variables-in-paths) work |
| FileTypes | `*.lnk` `*.exe` `*.url` `*.appref-ms` | Indexed file types |
| Depth | 3 | Subfolder depth |
| Exclude | `i)(uninstall\|卸载\|readme\|help\|documentation)` | Names matching this regular expression are left out |
| Hidden | `[]` | Paths of apps removed with `Ctrl+Del` in the search results; delete a line to restore one |
| StoreApps | 1 | Include Microsoft Store apps |
| MatchPinyin | 1 | Match Chinese names by their pinyin initials |

The index updates itself by watching the `Folders`: when a shortcut is added, removed or renamed, it is rebuilt silently in the background a few seconds later (at most once a minute), without a notification, pausing while the search window is open; it is also rebuilt after you change `Folders`, `FileTypes`, `Exclude` or `Depth` in Preferences and click Apply, and when the cache is more than an hour old (fallback). Microsoft Store apps aren't in those folders and are rescanned at most once an hour

### Snippets
| Key | Default | Description |
|---|---|---|
| Keyword | `snip` | Keyword that searches snippets only |
| Hotkey | (none) | Hotkey that opens the search window listing all snippets (Preferences → Snippets → Search and paste) |
| SearchText | 1 | Also search the text (at least 3 characters typed, every word must appear; matches only in the text come last) |
| PasteMode | `Auto` | `Auto` = type single-line text of up to 100 characters, paste the rest via the clipboard; `Clipboard` = clipboard + Ctrl+V; `Type` = type character by character. The console on Windows 7 / 8 / 8.1 always gets typed text ([Paste mode](Snippets#paste-mode)) |
| PasteDelay | 300 | Milliseconds to wait after pasting before restoring the clipboard ("Restore clipboard after"; [when to raise it](Snippets#paste-mode)) |
| AutoExpand | 1 | Typing prefix + keyword in any program expands the snippet |
| ExpandPrefix | `;` | Prefix for snippet expansion |
| ExpandExclude | `["ahk_exe mstsc.exe", "ahk_exe ToDesk.exe", "ahk_exe SunloginClient.exe", "ahk_exe AnyDesk.exe", "ahk_exe TeamViewer.exe", "ahk_exe rustdesk.exe", "ahk_exe KeePass.exe", "ahk_exe KeePassXC.exe"]` | No expansion in these windows (each item: `ahk_exe`, `ahk_class` or part of the title); never in password boxes |
| ExpandExcludeOff | `[]` | Windows you added in Preferences and then unticked: kept there, without effect |

### Clipboard
| Key | Default | Description |
|---|---|---|
| Keyword | `clip` | Keyword |
| Hotkey | `^!c` | Hotkey that opens clipboard history directly |
| MaxItems | 200 | How many items to keep |
| KeepDays | 0 | Delete items not copied or pasted for this many days (0 to 3650), except pinned ones; 0 = never, see [Clipboard history](Clipboard#delete-items-after-some-days) |
| MaxItemLength | 100000 | Content longer than this many characters isn't recorded |
| Persist | 1 | Save to disk (`ClipboardHistory.json`; items over 4,000 characters and images are stored separately in a `Clipboard\` folder; where they go: see `LocalFiles`); 0 = memory only |
| LocalFiles | 2 | Where clipboard history is saved (Preferences → Clipboard → Keeping and saving → "Save in"); this PC = `%LOCALAPPDATA%\ALTRun`, not carried along with a synced or portable Data folder. **2** = everything on this PC only (`ClipboardHistory.json` and the `Clipboard\` folder): clipboard history never leaves this computer. **1** = only images and very long items (the `Clipboard\` folder) stay on this PC: with Data in OneDrive or another synced folder, copying an image doesn't trigger an upload. `ClipboardHistory.json` stays in Data and syncs as usual; images / long items whose files aren't on another PC aren't shown there (the default before 2026.11.09: settings files from then keep it). **0** = everything in the Data folder (for example when you carry it on a USB stick). After a change, the files are moved from the old location at the next start; when both locations have them (say, another PC's history in a synced folder), nothing is overwritten and the new location is used |
| Images | 1 | Also record images (saved as PNG); needs `Persist = 1` |
| MaxImages | 50 | Maximum number of images; the oldest are removed first |
| FillThumbnails | 1 | Image thumbnails (copied images and image files) fill the icon square, cropped to the middle; 0 = the whole image, shrunk to fit |
| MergeDoubleCopy | 0 | 1 = pressing `Ctrl+C` twice quickly appends the copied text to the previous item |
| ShowSnippets | 0 | 1 = clipboard history (`clip`, its hotkey) also lists the matching snippets, after the clipboard items |
| IgnoreApps | KeePass, KeePassXC, 1Password, Bitwarden | Don't record what these programs copy (process names) |
| IgnoreAppsOff | `[]` | Process names you added in Preferences and then unticked: kept there, without effect |

### Calculator
| Key | Default | Description |
|---|---|---|
| Decimals | 10 | At most this many decimals in results (0-15, trailing zeros dropped), see [Calculator](Calculator) |
| StructuralCalc | 0 | Add beam main bar / rebar area results below the result, see [Calculator](Calculator) |
| RmbUppercase | 0 | Add the amount in Chinese uppercase (RMB) below each calculation result, see [Amount in Chinese uppercase](Calculator#amount-in-chinese-uppercase-rmb) |
| RebarCover | 40 | Structural results: rebar cover (mm, each side) |
| MaxBarSpacing | 300 | Structural results: maximum main bar spacing (mm) |
| BarSizes | `[13, 16, 20, 25, 32]` | Structural results: bar diameters (mm) listed in the rebar area line |
| BarPrefix | `H` | Structural results: bar designation prefix (`T`, `Y`, `Φ`...) |
| Currency | 0 | Currency conversion (`100 usd to sgd`); downloads exchange rates from frankfurter.dev once a day, see [Unit and currency conversion](Calculator#unit-and-currency-conversion) |
| History | 0 | Remember calculations whose result is used (`Data\CalcHistory.json`, at most 50), see [Calculation history](Calculator#calculation-history) |
| HistoryCount | 3 | History rows below a result (1-50); `=` alone lists all |

### Bookmarks
| Key | Default | Description |
|---|---|---|
| Keyword | `bm` | Keyword that searches bookmarks only |
| InDefaultResults | 1 | Also show matching bookmarks when you type a name directly (after apps and commands, at most 8) |
| BrowserFolders | `[]` | Other browsers: User Data (or profile) folders of portable or other Chromium-based browsers; bookmarks and browser history include their profiles. Variables work, relative paths start from ALTRun's folder. See [Portable and other browsers](Bookmarks#portable-and-other-browsers) |

Also in Preferences → Features → Bookmarks and windows. Reads the bookmarks of every profile of Chrome, Edge, Brave and Vivaldi; Firefox keeps its bookmarks in an SQLite database and isn't supported yet.

### BrowserHistory
| Key | Default | Description |
|---|---|---|
| Keyword | `h` | Keyword that searches the browser history (`h words`; `h ` lists the most recent pages). History is only searched with the keyword |

Also in Preferences → Features → Bookmarks and windows. See [Browser history](Bookmarks#browser-history).

### SearchHistory
| Key | Default | Description |
|---|---|---|
| Keyword | `hs` | Keyword that searches your earlier searches (`hs words`; `hs ` lists them all). How many are kept: `Keyboard.HistorySize` |

The keyword is in Preferences → Keyboard, on / off in Preferences → Features. See [Search history](Usage#search-history).

### Scripts
| Key | Default | Description |
|---|---|---|
| Keyword | `script` | `script backup` searches only scripts, `script ` lists them all (typing just `script` without the space still shows commands with that word) |
| Folder | `""` | The Scripts folder; empty = the default below. `%variables%` work, a relative path starts from the program folder (Preferences → Scripts → Folder and search → Folder) |
| Subfolders | `0` | 1 = the scripts in its subfolders too, up to three levels down; not `Lib`, `node_modules`, `venv` or folders starting with `.` or `_` (Preferences → Scripts → Folder and search → "Include subfolders"; see [Scripts](Scripts#your-own-scripts)) |

Scripts go in `Scripts\` in the program folder (`%APPDATA%\ALTRun\Scripts\` when the program folder isn't writable); see [Scripts](Scripts) for how to write them.

### Recent (pinned, frequent and recent items)
What the empty search box shows: `Window.ShowPinned`, `Window.ShowFrequent`, `Window.FrequentCount`, `Window.ShowRecent` and `Window.RecentCount`. `Enabled` is no longer in Preferences and stays 1.

| Key | Default | Description |
|---|---|---|
| Pinned | `[]` | Items pinned to the empty search box (pin / unpin them in the action panel, no need to edit by hand) |

Recently opened items are kept in `Data\Knowledge.json`, see [Pinned, frequent and recent items](Recent).

### Windows (window switcher)
| Key | Default | Description |
|---|---|---|
| Keyword | `w` | Keyword that searches open windows only; `w ` alone lists all windows |
| InDefaultResults | 1 | Also show windows whose title matches well when you type directly (after apps and commands, at most 3) |
| HideNotice | 1 | 1 = after [hiding a window](Window-Switching#hiding-windows) a notification says so, and what to type to show it again; 0 = only when it couldn't be hidden |

Also in Preferences → Features → Bookmarks and windows; `HideNotice` is on the tab Terminal and system (**Say when a window was hidden**). Only windows you can see on the taskbar are listed (no tool windows, dialogs, windows on other virtual desktops or ALTRun's own windows).

### WebSearch
| Key | Description |
|---|---|
| Engines | List of search engines, each `{ "Id", "Keyword", "Title", "Url", "Icon" }`; `Keyword` can hold several keywords separated by commas (for example `"g, ㅎ"`). `{query}` in `Url` is replaced by what you typed. `{query\|weather}` gives a default value: the keyword and a space with no search words searches "weather"; with the default `clipboard` (`{query\|clipboard}`), the text on the clipboard is searched, which is how the built-in engines are written (on upgrade, built-in engines whose URL is still the old default switch to it); an empty default (`{query\|}`) opens the URL with nothing in place of `{query}`. Custom commands use the same rules. Several addresses, one per line (`\n` in the file), are all opened by one search (at most 10; web search only). `Icon` (optional): an `.ico`, `.png` or `.exe` file for the result icon, a relative path starts from the Data folder (for example `Icons\jira.png`). Set it with the icon button at the end of the Title row in the edit dialog (Choose Icon File... / **Download Site Icon**, which visits the website in the URL once and saves its icon in `Data\Icons`), see [Web search](Web-Search#adding-and-editing). Empty = the built-in icon (the default engines have their own) or the browser icon |
| Fallbacks | Fallback items shown when nothing matches: engine Ids, or `files` (file search). Default `["google", "files", "bing"]` |

### FileSearch
See [File search](File-Search#settings).

### Terminal
| Key | Default | Description |
|---|---|---|
| Prefix | `>` | Prefix |
| Shell | `cmd` | `cmd` / `powershell` / `pwsh` / `wt` |

### Help (cheat sheet)
| Key | Default | Description |
|---|---|---|
| Enabled | 1 | Typing `?` shows every search syntax and shortcut |

### LargeType
| Key | Default | Description |
|---|---|---|
| Enabled | 0 | `Ctrl+L` and "Show in Large Type" in the action panel. Off on new installations; upgrades from before 2026.10.19.15 keep it on |

### ContextMenu (Windows context menu)
| Key | Default | Description |
|---|---|---|
| Enabled | 0 | "Windows Context Menu" in the action panel of files, folders, applications and custom commands: the menu Explorer shows on right-click, see [Action panel](Usage#action-panel). The items other programs add run inside ALTRun, as they run inside Explorer: a faulty one can make ALTRun hang or close |

### System (system commands)
| Key | Default | Description |
|---|---|---|
| ConfirmActions | 1 | Confirm before shutting down, restarting, signing out, hibernating or emptying the Recycle Bin |
| SettingsPages | 1 | Also search Windows Settings pages (more than 40, such as Display, Bluetooth, Wi-Fi, Default apps and Windows Update, opening the matching `ms-settings:` page) |
| Hidden | `[]` | Ids of built-in commands removed with `Ctrl+Del` in the search results (for example `"Printers"`); delete an entry to restore it |

## Extensions
See [Extensions](Extensions).

| Node | Keys |
|---|---|
| QuickSwitch | See [Quick Switch](Quick-Switch) and [Dialog Folder Panel](Quick-Switch-Panel) |
| AutoDate | See [Date Stamp](Date-Stamp) |
| TypeToSearch | `Enabled` (default 0): see [Type to Search](File-Search#searching-the-current-folder) (typing opens [the Type to Search panel](File-Search#the-type-to-search-panel)) |

## Lists
```jsonc
"Hotkeys": [
  { "Key": "^!#v", "Action": "PastePlain", "WinTitle": "" },
  { "Key": "^!f", "Action": "Search", "SearchText": "folder {selection}", "WinTitle": "" },
  { "Key": "^!t", "Action": "TerminalHere", "WinTitle": "ahk_class CabinetWClass" },
  { "Key": "^r", "Action": "RebuildIndex", "WinTitle": "ALTRun" },
  { "Key": "^!n", "Action": "custom:k3x9a2mq", "WinTitle": "" }
],
"CustomCommands": [
  { "Id": "k3x9a2mq", "Title": "Desktop", "Type": "Folder", "Target": "A_Desktop", "Arguments": "", "Keyword": "" },
  { "Title": "IP Configuration", "Type": "Command", "Target": "cmd.exe", "Arguments": "/k ipconfig /all", "Keyword": "ipconfig" },
  { "Title": "ERP order", "Type": "Url", "Target": "https://erp.example.com/order?id={query}", "Arguments": "", "Keyword": "erp", "ContentTypes": "PO" },
  { "Title": "ALTRun on GitHub", "Type": "Url", "Target": "https://github.com/zhugecaomao/ALTRun", "Arguments": "", "Keyword": "", "Icon": "Icons\\github.com.png" }
],
"ContentTypes": [
  { "Name": "PO", "Kind": "Text", "Pattern": "^PO\\d{8}$" },
  { "Name": "PDF", "Kind": "File", "Pattern": "pdf, docx", "OpenCommand": "k3x9a2mq" }
],
"Snippets": [
  { "Name": "Today's date", "Keyword": "today", "Text": "{date}", "AutoExpand": 1 }
]
```
For the fields, see [Custom commands](Custom-Commands#fields), [Snippets](Snippets) and [Custom hotkeys](Hotkeys).

`{query}` in a custom command's `Target` / `Arguments` follows the same rules as in web search URLs: `{query|default}`, `{query|clipboard}` and `{query|}` give it a default for when nothing is typed after the keyword. See [Commands with an argument](Custom-Commands#commands-with-an-argument-query). Custom commands also take `{query1}` ... `{query9}`, the words of the text (see [Several arguments](Custom-Commands#several-arguments-query1-query2)).

`Icon` (custom commands, optional): the command's own icon, an `.ico` / `.png` / `.exe` etc. file; a relative path starts from the Data folder (`Icons\\github.com.png` in the file is `Data\Icons\github.com.png`). Without it, the target's icon. Set it with the icon button in the edit dialog, see [Custom commands](Custom-Commands#icon).

`Id` (custom commands, snippets, sync tasks): 8 characters `a-z 0-9`, made by ALTRun, unique in its list. It stays the same when the item is renamed or its target changes: a hotkey runs a custom command by it (`"Action": "custom:<Id>"`), and the learned ranking and recent items follow it. Don't change it by hand; leave it out for an item you add by hand (one is made when ALTRun loads the file). A missing or repeated one is replaced.

## The Data folder
Where the data folder is, what each file in it is, whether it can be deleted and how to back it up: see [Data files](Data-Files).
