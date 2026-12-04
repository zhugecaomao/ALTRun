**English** · [中文](File-Search-zh)

# File search

## How to search for files
Normal searches show apps, commands, snippets and so on, but **not** files from all over your disks (so unrelated files such as `NIRMALA.TTF` don't get mixed in). To search for files:

- **Space**: in an empty search box, press `Space` first; the input box shows a gray "Search files...", then type the name. If you've already typed something, move the cursor to the start (`Home`) and press `Space` to search files for it. `Backspace` in an empty input box or at the start goes back to a normal search. Like Alfred's Quick File Search
- **`file report`**, **`open report`**, **`find report`** or **`'report`**: same effect
- **Folders only**: **`folder budget`** (change the keyword in Preferences → File Search → "Folder keywords"); `folder budget` also works in file search mode. With Everything this is the same as Everything's `folder:budget`

- **Recently opened files**: **`recent report`** searches the files and folders you opened recently in any program (Windows' "Recent items"), newest first, on local disks and network shares alike; **`recent `** with nothing after it lists the newest. It reads Windows' Recent folder directly, so it works without Everything and without the built-in index (Everything doesn't list these by default: `\AppData\` is excluded in Preferences → Search Sources → "Filter"). Change the keyword in Preferences → File Search → "Recent keywords"; `recent report` also works in file search mode. Network files are listed without accessing the network, so a slow or disconnected share doesn't hold up the list
- **By type** (like Listary's filters): **`doc report`** searches documents only; there are also `pic` pictures, `video`, `audio`, `zip` archives, `exe` programs and `cad` (dwg / dxf / dgn / rvt / ifc / skp...). `doc report` also works in file search mode. Change the keywords and extensions in Preferences → File Search → "File types" → **Edit...**, one `keyword = ext ext ...` per line (the line shows just the keywords). With Everything this is the same as `ext:doc;docx;...`
- To find files by modification date, write [Everything's syntax](#everything-search-syntax) directly, for example `Space` + `dm:today report` or `dm:thisweek`

A keyword needs a space after it to start a file search: typing just `folder`, `open`, `recent` or `doc` shows commands and apps with that word in their name as usual, plus a hint for the keyword. Apps and commands whose name starts with that word (e.g. Docker for `doc`) stay above the hint, so `Enter` still opens them; otherwise the hint comes first. `Enter`, `Tab` or a double-click on the hint completes the keyword and the space (e.g. `recent `). While a keyword isn't typed in full yet (at least 3 letters, e.g. `fol`, `rec`, `vid`), its hint shows at the end of the list.

Results are sorted by how well the name matches: exact > start of the name > start of a word (for example `2026-Budget`) > contains (for example `NewBudget`); at the same match quality, folders come before files, then by modification time (newest first). With Everything, ALTRun takes Everything's first 300 results and then sorts them, so the best-matching folder isn't missed just because it wasn't modified recently.

Everything's search syntax can be used as is and is passed straight to Everything: for example `Space` + `folder:budget 2024`, `ext:pdf report` or `path:Projects report` (see [Everything search syntax](#everything-search-syntax)).

At most 30 results are shown; when nothing is found you can continue in Everything or Windows Search with one key. When a normal search finds nothing at all, a "Search files" fallback item is offered at the end as well.

To show files in normal searches too, without pressing Space first: in Preferences → File Search, tick "Also show matching files and folders in normal results". They show below apps and commands, at most 6 ("Files in normal results"), once you've typed 2 letters ("Min. letters"). "Match" decides which names count:

- **Start of the name or of a word** (default): `budget` finds `2026-Budget.xlsx`, `udge` doesn't. Short inputs don't pull in long lists of unrelated names
- **Anywhere in the name**: `udge` finds it too, as in file search. Best when the built-in index covers only your own folders (Preferences → Search Sources); with Everything, which searches the whole disk, short inputs can bring in many unrelated files

![Preferences → File Search](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-filesearch.png)

Folders you use often work better as [custom commands](Custom-Commands): custom commands also match their target's folder name, so a normal search finds them.

![File search](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/files.png)

![Search by file type: doc report](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/filetype.png)

`Enter` opens, `Ctrl+Enter` reveals in the file manager, `Alt+Enter` copies the path, `→` shows more actions (Open With, copy / cut the file, copy / move to the current folder in TC, Open Terminal Here, Properties, Move to Recycle Bin...), see the [action panel](Usage#action-panel).

Custom commands set for a file's content type (for example `Markdown` = `md, markdown`) come right after Open in its action panel, and the type's **Open (Enter)** can name a command that opens its files on `Enter`, like Total Commander's internal associations: useful when Windows doesn't know the type, as in a portable setup. See [Content types](Content-Types#opening-a-type-of-file-with-a-program-of-your-choice).

### File types and their extensions

| Keyword | Extensions |
|---|---|
| `doc` | `doc docx xls xlsx xlsm csv ppt pptx pdf txt md rtf odt ods` |
| `pic` | `jpg jpeg png gif bmp tif tiff webp svg ico heic` |
| `video` | `mp4 mkv avi mov wmv flv webm m4v` |
| `audio` | `mp3 wav flac aac m4a ogg wma` |
| `zip` | `zip rar 7z tar gz tgz bz2 xz iso` |
| `exe` | `exe msi bat cmd ps1 lnk` |
| `cad` | `dwg dxf dgn dwf rvt ifc skp` |

These are the defaults; change them as described above. The leading dot is optional, commas or semicolons also separate extensions, and lines without `=` are ignored.

## Continuing in Everything
ALTRun shows a short list for opening things quickly. To filter by size or date, sort, or look through many results, hand the search to Everything's own window:

- **`Ctrl+F`** in the search window: what you typed goes to Everything, whatever result is selected. Works in file search mode and in a normal search
- **"Search '...' in Everything"** in the action panel (`→`, or right-click) of a file or folder found by file search
- The last row of a file search, as before

A keyword becomes Everything syntax, so Everything shows the same kind of results:

| You type | Everything searches |
|---|---|
| `Space` + `tower plan`, `'tower plan`, `find tower plan` | `tower plan` |
| `folder budget` | `folder:budget` |
| `doc report` | `ext:doc;docx;pdf;... report` (the extensions of that file type) |
| `report` (normal search) | `report` |
| nothing | Opens Everything's window |

- Everything is found where it is usually installed (Program Files, `%LocalAppData%\Everything`, next to ALTRun.exe); set **EverythingPath** if yours is elsewhere (see [Settings](#settings)). Everything doesn't need to be running: it starts
- Without Everything, `Ctrl+F` and the action search with Windows Search instead (`folder budget` becomes `kind:folder budget`)
- Quotes are removed from what you typed, as Everything's command line can't take them

## Everything search syntax
When Everything is running, file searches go to it unchanged (over IPC): ALTRun doesn't parse this syntax, and the built-in index doesn't understand it. Type it in file search mode (`Space` first, or a keyword such as `file `). The most useful parts:

| Syntax | Meaning | Example |
|---|---|---|
| space | All terms must match (AND) | `report 2024` |
| `\|` | Either term (OR) | `report \| invoice` |
| `!` | Exclude | `report !draft` |
| `< >` | Group terms | `<report \| invoice> 2024` |
| `" "` | A phrase with spaces or special characters | `"annual report"` |
| `*` `?` | Wildcards; they match the whole name | `*.pdf`, `report??.docx` |
| `file:` / `folder:` | Files / folders only | `folder:budget` |
| `ext:` | Extensions; `;` separates several | `ext:pdf;docx report` |
| `path:` | Match the folder path too | `path:Projects report` |
| `size:` | Size, with `<` `>` or a range `..` | `size:>100mb`, `size:10mb..50mb` |
| `dm:` / `dc:` | Date modified / created | `dm:today`, `dm:thisweek`, `dm:last7days`, `dm:2026-07-01..2026-07-31` |
| `content:` | Text inside files: slow, combine it with other filters | `ext:txt content:invoice` |
| `regex:` | Regular expression | `regex:^report.*\.pdf$` |

Everything's own macros such as `doc:` use Everything's lists; ALTRun's `doc report` uses the extensions above. Everything 1.5 adds many more functions and modifiers (for example `start-with:` / `end-with:`, also written `startwith:` / `endwith:`, image width and height, media length); some don't work in 1.4. Dates too: `dm:last7days` and `dm:thisweek` work in both, the shorter `dm:7days` and `dm:pastweek` only in 1.5. The full references (they describe Everything 1.5): [Search Syntax](https://www.voidtools.com/support/everything/search_syntax/), [Search Functions](https://www.voidtools.com/support/everything/search_functions/), [Search Modifiers](https://www.voidtools.com/support/everything/search_modifiers/).

## Browsing folders
Type a path in the search box to list what's in that folder (folders first); the last part of the path filters the list:

![Browsing folders: type a path, Tab goes in, typing filters, Backspace goes up](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-browse.png)

| Input | Result |
|---|---|
| `C:\` `D:\Projects\` | Everything in that folder |
| `D:\Projects\rep` | Items whose name matches `rep` (the same fuzzy matching as a normal search), then the matches in its subfolders (see below) |
| `~\` | Your user folder (`C:\Users\your-name`) |
| `%OneDrive%\` | Environment variables |
| `\\server\share\` | Network shares |

`Tab` goes into the selected folder and `Backspace` removes one part of the path to go up a level; a folder in any result (custom command, file search...) can be entered with `Tab` too. `Enter` opens, and `→` has all the file actions. Hidden and system files aren't listed. `Insert` marks several files to copy, move or delete them together, see [shortcuts](Usage#shortcuts).

### Searching the current folder
From two letters typed after the path, the folder's own items are followed by the matches in all its subfolders, the best name match first, with their folder on the second line: `D:\Projects\plan` also finds `D:\Projects\2025\Q1\plan.xlsx`. A name matches when it contains every word typed (`old pl` finds `old plan.docx`). Chinese names also match by pinyin initials or full pinyin (`zb` finds `周报.docx`; with Everything, below the folder only when Everything's own pinyin option is on). One letter only filters the folder's own items.

- With Everything running: Everything searches below that folder (as fast as any search).
- Without it: the folder's subfolders are read when you type the second letter and kept for a minute while you type. A very large tree is read for at most 0.3 s (at most 20,000 items), so some deep items may be missing; network folders aren't read (only their own items are listed). Hidden and system folders and what is in them are left out.

**Search Current Folder** (system command `SearchHere`): from File Explorer (or Total Commander, Directory Opus, Arke), open ALTRun and run it, or give it a hotkey: Preferences → Hotkeys → add one with the action `SearchHere` and the window `ahk_class CabinetWClass` (only in Explorer; see [Hotkeys](Hotkeys)). ALTRun opens with that folder's path in the box; type to search in it. It has no hotkey by default.

**Type to Search** (off by default; Preferences → Type to Search): with it on, typing a letter or digit (the numpad's digits too, with NumLock on) in the file list of a File Explorer window opens Type to Search's own small panel over the list with what you typed, and searches that folder, as in Listary (see [the Type to Search panel](#the-type-to-search-panel) below). It only starts in the file list itself: not while renaming, in the address bar or search box, in a menu, or with `Ctrl`, `Alt` or `Win` held. In "This PC", a drive letter opens the panel on that drive (`q` → `Q:\`; what you type next searches in it), since Explorer's own typing matches the drive's name, not its letter; other keys, and a drive that isn't there or isn't ready (a card reader or DVD drive without a disc, a network drive that doesn't answer), go to Explorer. Libraries and other folders without a path are left to Explorer. Explorer's own typing to jump to a name doesn't work while it is on. Keys are not seen in Explorer windows running as administrator unless ALTRun runs as administrator too. With a Chinese input method in Chinese mode, Explorer gets the first key, so switch it to English mode (or type pinyin, which matches as above); in the panel itself the input method is off.

#### The Type to Search panel
Typing in a list (File Explorer's file list, or a standard list with that setting on, see [Searching a list](#searching-a-list)) opens a small panel of its own over the list's bottom right corner, as in Listary, not the search window: the list stays in view, and the search window keeps what it had. The result you choose is selected in the list as you type and move, so the list follows the panel.

![Type to Search in File Explorer: the panel over the file list, this folder's first match selected in the list, a match in a subfolder chosen with its path above](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/typetosearch-explorer.png)

- The search box sits at the list's bottom edge with the results above it; when there is no room above (a list near the top of the screen), it sits at the list's top edge with the results below. Up to 8 rows show; more scroll. The line at the other end shows the keys, or the full path of a match in a subfolder while it is chosen. The panel is as wide as the list, from 320 to 420 pixels (at 100%).
- One list of results. In File Explorer the folder's own items come first (folders first; all of them while the box is empty), then, from two letters, matches anywhere below it with their folder on the right (for example `2025\Q1`); in a standard list its rows, with the other columns on the right. At most 50 of the folder's own items and 50 from below it; **Open in Search Window** has them all. Matching characters are highlighted. Names match as in the search window: initials, pinyin for Chinese names, and below the folder every word typed (see above).
- The chosen result is selected in the window as you type and move: File Explorer selects that item (a match in a subfolder isn't in view, so Explorer keeps its selection); a standard list selects that row. `Esc` leaves it selected.
- The box takes no input method: letters go in as typed even with a Chinese input method in Chinese mode, and Chinese names match by pinyin.

| Key | What it does |
|---|---|
| `↑` `↓` `PgUp` `PgDn` | Choose a result; it is selected in the window as you move. `↑` `↓` go round at the ends, a page stops there |
| `Enter`, or a click | File Explorer: opens it: a file with its program, a folder in that window (if the window was closed meanwhile, in a new one). A standard list: back to the list with the row selected |
| `Esc`, `✕` | Close the panel and go back to the window, the result left selected. Clicking elsewhere closes it too |
| `•••` | **Open in Search Window**: the same search in the search window, with all its actions (`→`, marking with `Insert`...); **Type to Search Settings...** |

**Search Current Folder** opens the search window as usual (at its usual place and size), with the folder or the list in the box.

![Preferences → Type to Search](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-typetosearch.png)

When the search window was started from **File Explorer** ("Search Current Folder", or "Open in Search Window" in the panel), `Enter` shows the result in that window instead of opening it, as Listary does: a file's folder opens in the tab you were in, with the file selected; a folder opens in that tab. The status bar says "Show in Explorer". `Shift+Enter` opens the file, `Ctrl+Enter` opens its folder in a new window or tab, `→` has all the actions. If the window was closed meanwhile, `Enter` opens the result as usual; if Explorer can't go there, the folder opens in a new window with the file selected. From Total Commander, Directory Opus and Arke, `Enter` opens the result as usual for now.

| Example | Result |
|---|---|
| In Explorer at `D:\Projects`, run Search Current Folder, type `plan` | Items in `D:\Projects` matching `plan`, then the ones in its subfolders |
| Select `plan.xlsx` in `D:\Projects\2025\Q1`, press `Enter` | The Explorer tab goes to `D:\Projects\2025\Q1` with `plan.xlsx` selected |
| The same with `Shift+Enter` | `plan.xlsx` opens |
| Type to Search on, type `wx` in Explorer's file list at `D:\Projects` | The panel opens over the list with `wx`: `微信笔记.txt` first and selected in Explorer, matches deeper down after it with their folder |
| The same, `↓` to a folder and `Enter` | That Explorer window goes into the folder; the panel closes |
| The same, `↓` to a file and `Enter` | The file opens with its program |
| Type to Search on, type `q` then `design` in "This PC" | The panel opens on `Q:\` and searches `design` there |
| Run it with "This PC" or a library shown | "No ... folder found": it needs a folder with a path |

### Searching a list

The same command searches a **list** when the keyboard focus is in one: Environment Variables, Services (`services.msc`), the right side of Registry Editor, Event Viewer and most lists of older programs, as Listary does. Click a row of the list (or Tab to it), then press the hotkey you gave `SearchHere` (see above). ALTRun opens with the list's rows only (the empty box shows the first 1000); the status bar says "Searching the list of ...".

- Typing filters the rows by their name (the first column), by initials (`od` → `OneDrive`) and, for Chinese names, by pinyin initials or full pinyin; rows that match only in the other columns (shown under the name) come after those.
- `Enter` brings the window back with that row selected (alone, focused, scrolled into view), the same as clicking it; `→` has Copy and Paste for the row's name. If the list changed meanwhile (a row added, sorted again), the row is found again by its name; if it isn't there any more, a notice says so.
- Up to 5000 rows are read (a notice says when there are more), up to 4 columns of each. The list itself isn't changed or filtered.
- **Type to Search in standard lists** (off by default; Preferences → Type to Search → "Turn on Type to Search in standard lists"): with it on, typing a letter or digit in such a list opens the [Type to Search panel](#the-type-to-search-panel) on its rows with what you typed, no hotkey needed, like Type to Search in File Explorer above; the chosen row is selected in the list as you move, and `Enter` goes back to the list. Keys typed while it opens aren't lost. The list's own typing to jump to a row doesn't work while it is on, so **Don't search in** under it lists the windows whose lists keep their own typing, one per line: `ahk_exe program.exe`, `ahk_class ClassName` or part of the title. Never taken: with `Ctrl`, `Alt` or `Win` held, while a row is being renamed, in a menu, in ALTRun's own windows, and in lists that show a folder (File Explorer's file list, which has its own setting above; the desktop; old-style Open / Save dialogs). A list that can't be read (a program running as administrator) or is empty gets the key back.

  ![Type to Search in a standard list: the panel over the list](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/typetosearch-list.png)
- Only the standard list (its class is `SysListView32`). Lists drawn by other means aren't read: File Explorer's file list (there it searches the folder, as above; where Explorer's file list is a standard list, which is uncommon, it searches the folder too), the Windows 11 Task Manager, and lists of WPF, WinUI or browser-based programs. The command then does what it does without a list. A program running as administrator can't be read unless ALTRun runs as administrator too; a notice says so.

| Example | Result |
|---|---|
| Environment Variables open, click the user variables list, press the hotkey, type `java` | `JAVA_HOME` with its value under it; `Enter` selects it in the list, ready for Edit... |
| In Services, click the list, press the hotkey, type `spool` | `Print Spooler` (its description matches), `Enter` selects it |
| A list with Chinese names, type `hjbl` | `环境变量`... |
| The focus in the address bar or a text box, not the list | Search Current Folder as before (or "No ... folder found") |
| Type to Search in standard lists on, in Environment Variables click the list and type `java` | The panel opens on the list's rows with `java` typed: `JAVA_HOME`, already selected in the list; `Enter` goes back to it |
| The same, with `ahk_exe mmc.exe` in **Don't search in**, type `p` in Services | Services' own typing: the first service starting with P is selected |

## Where results come from
ALTRun picks automatically:

| Situation | What is searched |
|---|---|
| [Everything](https://www.voidtools.com/) is running | Queries **all disks** directly through Everything's IPC interface, instantly; no `Everything64.dll` or `es.exe` needed |
| Everything isn't running | The built-in index: scans Desktop, Documents and Downloads in the background (4 levels deep, at most 30,000 items), cached in `Data\FileIndex.bin`. When files or folders are added, removed or renamed in those folders, it is rescanned in the background a few seconds later (at most once every 5 minutes; edits to file contents and browser downloads in progress don't count). Changing the indexed folders, depth, exclusions or max entries in Preferences also rescans in the background after you click Apply (the old index keeps working until then). There is also a fallback rescan every 60 minutes by default. If Everything is running when ALTRun starts, the built-in index isn't read or scanned until Everything is closed and it's actually needed |

The top of Preferences → Search Sources shows whether Everything is running right now.

Installing Everything and letting it start with Windows (Everything's "Options → General → Start Everything on system startup") is recommended: wider coverage and faster.

## Settings

![Preferences → Search Sources](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-searchsources.png)

Preferences → File Search (how a search starts, file types, number of results) and Search Sources (Everything, built-in index), or `ALTRun.json` → `Features.FileSearch`:

| Setting | Default | Description |
|---|---|---|
| SpacePrefix | 1 | Pressing Space in an empty search box starts file search mode |
| InDefaultResults | 0 | Also show matching files and folders in normal searches |
| DefaultResultsLimit | 6 | Maximum number of files in normal results |
| DefaultResultsMatch | `Start` | Which files show in normal results: `Start` = the name or a word in it starts with what you typed, `Contains` = anywhere in the name |
| MinQueryLength | 2 | Minimum number of letters before files are searched |
| Keywords | `open, find, file` | Keywords that search files only |
| FolderKeywords | `folder` | Keywords that search folders only |
| RecentKeywords | `recent` | Keywords that search recently opened files and folders (Windows' Recent items) |
| TypeFilters | doc / pic / video / audio / zip / exe / cad | File type filters, one `keyword = ext ...` per line |
| QuotePrefix | 1 | Input starting with `'` searches files and folders only |
| MaxResults | 30 | Maximum number of results when searching files only |
| UseEverything | 1 | Use Everything when it's running |
| EverythingFilter | `!C:\Windows\ !\AppData\ !\$Recycle.Bin\` | Conditions added to every Everything search; `!` excludes (Everything search syntax) |
| EverythingPath | empty | Location of Everything.exe, only used for "Search in Everything"; leave empty to find it automatically |
| ScopeFolders | Desktop, Documents, Downloads | Folders the built-in index scans; [path variables](Custom-Commands#variables-in-paths) work |
| ScopeDepth | 4 | Subfolder depth of the built-in index |
| ScopeExclude | `node_modules`, `.git`, `.svn`, `.hg`, `__pycache__`, `.venv`, `venv`, `.tox`, `.cache`, `.idea`, `.vs`, Recycle Bin | Folders the built-in index skips (regular expression, matched against the full path). By default it skips code repositories, Python virtual environments and developer tool caches: they often hold tens of thousands of files that would fill up MaxEntries, and none of them are documents you look for |
| MaxEntries | 30000 | Maximum number of items in the built-in index |
| RefreshMinutes | 60 | Fallback: the built-in index is also rescanned in the background when its cache is older than this (at least 5 minutes; checked at startup and then every minute, rebuilt once the keyboard and mouse have been idle for 30 seconds and the search window is closed). Normally it updates itself by watching the folders; nothing is scanned while Everything is used |

After changing what the built-in index covers, click "Rebuild File Index" in Preferences to apply it right away.

## Troubleshooting
- **Everything is installed but not used**: Everything must be running (its icon is in the notification area). If Everything runs as administrator and ALTRun doesn't, Windows may block the communication between them; run both with the same rights (installing Everything as a service and running it normally is recommended).
- **Files on network drives**: Everything doesn't index network drives by default; add them in Everything's "Options → Indexes → Folders". The built-in index can include network folders in ScopeFolders, but scanning is slower. When the server doesn't answer within half a second (switched off, or you are away from the office network), ALTRun doesn't wait for it: that folder is left out of a scan made meanwhile, checked again every 30 seconds, and scanned again once it answers. Network folders you use often work better as [custom commands](Custom-Commands).
- **Searching Chinese file names by pinyin** (for example `cs` finding "测试.bat" or `zjsm` finding "证件扫描文件.zip"): pinyin initials are supported; files found this way are highlighted too and sorted by how well the initials match (at the same match quality, names that match directly come first)
  - **Without Everything (built-in index)**: works out of the box. The initials are worked out in the background after the index loads (a fraction of a second for 10,000 Chinese file names); for that short moment after startup pinyin isn't matched yet. Only a single word is matched: `zj sm` written apart isn't found
  - **With Everything**: Everything does the finding, so make Everything itself match pinyin first (ALTRun passes your input to Everything as is, so nothing else needs to be set):
    - **Everything 1.5 (beta)**: Tools → Options → Advanced, search for `pinyin` and set it to `true` (initials only). The 1.5 alphas, which run as a named "1.5a" instance, are found too
    - **Everything 1.4**: install the open-source extension [IbEverythingExt](https://github.com/Chaoses-Ib/IbEverythingExt), put it in Everything's folder as its instructions say and restart Everything. It supports initials (`cs`), full pinyin (`ceshi`) and shuangpin
    - With several words (for example `zj sm`), files Everything finds are still highlighted but not sorted by pinyin
  - Only common characters (GB2312 level 1) are recognized and a character with several readings uses one of them; full pinyin is only found by Everything + IbEverythingExt, and ALTRun doesn't sort or highlight by full pinyin
