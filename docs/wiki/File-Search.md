**English** · [中文](File-Search-zh)

# File search

## How to search for files
Normal searches show apps, commands, snippets and so on, but **not** files from all over your disks (so unrelated files such as `NIRMALA.TTF` don't get mixed in). To search for files:

- **Space**: in an empty search box, press `Space` first; the input box shows a gray "Search files...", then type the name. If you've already typed something, move the cursor to the start (`Home`) and press `Space` to search files for it. `Backspace` in an empty input box or at the start goes back to a normal search. Like Alfred's Quick File Search
- **`file report`**, **`open report`**, **`find report`** or **`'report`**: same effect
- **Folders only**: **`folder budget`** (change the keyword in Preferences → File Search → "Folder keywords"); `folder budget` also works in file search mode. With Everything this is the same as Everything's `folder:budget`

- **Recently opened files**: **`recent report`** searches the files and folders you opened recently in any program (Windows' "Recent items"), newest first (how often you opened one doesn't move it up), on local disks and network shares alike; **`recent `** with nothing after it lists the newest. It reads Windows' Recent folder directly, so it works without Everything and without the built-in index (Everything doesn't list these by default: `\AppData\` is excluded in Preferences → Search Sources → "Filter"). Change the keyword in Preferences → File Search → "Recent keywords"; `recent report` also works in file search mode. Network files are listed without accessing the network, so a slow or disconnected share doesn't hold up the list. What `recent` lists can be chosen: Windows' recent items and/or the [folders left in Total Commander](#folders-left-in-the-file-manager)
- **By type** (like Listary's filters): **`doc report`** searches documents only; there are also `pic` pictures, `video`, `audio`, `zip` archives, `exe` programs and `cad` (dwg / dxf / dgn / rvt / ifc / skp...). `doc report` also works in file search mode. Change the keywords and extensions in Preferences → File Search → "File types" → **Edit...**, one `keyword = ext ext ...` per line (the line shows just the keywords). With Everything this is the same as `ext:doc;docx;...`
- To find files by modification date, write [Everything's syntax](#everything-search-syntax) directly, for example `Space` + `dm:today report` or `dm:thisweek`

A keyword needs a space after it to start a file search: typing just `folder`, `open`, `recent` or `doc` shows commands and apps with that word in their name as usual, plus a hint for the keyword. Apps and commands whose name starts with that word (e.g. Docker for `doc`) stay above the hint, so `Enter` still opens them; otherwise the hint comes first. `Enter`, `Tab` or a double-click on the hint completes the keyword and the space (e.g. `recent `). While a keyword isn't typed in full yet (at least 3 letters, e.g. `fol`, `rec`, `vid`), its hint shows at the end of the list.

Results are sorted by how well the name matches: exact > start of the name > start of a word (for example `2026-Budget`) > contains (for example `NewBudget`); at the same match quality, folders come before files, then by modification time (newest first). With Everything, ALTRun takes Everything's first 300 results and then sorts them, so the best-matching folder isn't missed just because it wasn't modified recently.

Everything's search syntax can be used as is and is passed straight to Everything: for example `Space` + `folder:budget 2024`, `ext:pdf report` or `path:Projects report` (see [Everything search syntax](#everything-search-syntax)).

At most 30 results are shown (Preferences → File Search → Results and browsing → "Maximum results", 1 to 1000); when nothing is found you can continue in Everything or Windows Search with one key. When a normal search finds nothing at all, a "Search files" fallback item is offered at the end as well.

To show files in normal searches too, without pressing Space first: in Preferences → File Search → **Results and browsing**, tick "Also show matching files and folders in normal results". They show below apps and commands, at most 6 ("Maximum files"), once you've typed 2 letters ("Minimum letters"). "Match" decides which names count:

- **Start of the name or of a word** (default): `budget` finds `2026-Budget.xlsx`, `udge` doesn't. Short inputs don't pull in long lists of unrelated names
- **Anywhere in the name**: `udge` finds it too, as in file search. Best when the built-in index covers only your own folders (Preferences → Search Sources); with Everything, which searches the whole disk, short inputs can bring in many unrelated files

![Preferences → File Search → Results and browsing](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-filesearch-results.png)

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

These are the defaults; change them as described above. The leading dot is optional, commas or semicolons also separate extensions, and lines without `=` are ignored. When you click OK, lines that won't work are listed: no `=`, no extensions, a keyword used twice (the first line counts) or a keyword that is already a File, Folder or Recent keyword (which comes first).

### Folders left in the file manager
`recent` can also list the folders you left in your file manager, for example when Windows' recent items are turned off, or you work in Total Commander rather than File Explorer and it never adds folders to them.

**Setting it up**:
1. Preferences → General → **File manager**: Total Commander, e.g. `C:\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S` (see [File managers](File-Managers#choosing-the-file-manager))
2. Preferences → File Search → **Starting a search** → **Recent files**: tick **Include folders left in Total Commander** (off by default). Untick **Include Windows recent items** if you want only these folders
3. Click OK. From then on ALTRun notes the folders you leave in Total Commander

The two check boxes below "Recent keywords" are the sources of `recent`, each on its own:

| Check box | Default | What `recent` lists |
|---|---|---|
| Include Windows recent items | on | files and folders opened in any program, from Windows' "Recent items" (as before) |
| Include folders left in Total Commander | off | folders left in Total Commander; grayed out while another file manager is set on the General page |

With none ticked, `recent ` shows "No sources are checked for recent". With both ticked, the two lists are merged, newest first, and a folder in both is listed once.

**What counts as leaving a folder**: while a Total Commander window is in front, ALTRun asks it about once a second which folder each of its two panels shows (TC's `WM_COPYDATA` interface, the same one the [Dialog Folder Panel](Quick-Switch) uses). A panel that now shows another folder left the one before:

| You do in TC | Noted |
|---|---|
| Go into a subfolder, up, or to another folder (address bar, hotlist, history) | the folder you were in |
| Switch to another tab | the folder of the tab you left |
| Close the tab shown (`Ctrl+W`) | its folder |
| Open an FTP connection or an archive | the folder before it |
| Switch to another program, and close TC later while it is behind | the folders both panels showed |

ALTRun asks only when nothing is in progress in TC: not while a text box in it takes typing (renaming in place, quick search, command line), while a dialog or menu is open, during a drag, or while another TC window such as Lister has the focus. A folder you leave meanwhile is noted the next time ALTRun can ask.

`recent ` then lists, for example:

| Title | Subtitle |
|---|---|
| Tower | Left 14:32 in Total Commander · D:\Projects |
| Contracts | Left 2026-12-17 09:05 in Total Commander · \\server\share |

`recent tow` finds Tower by name, `Enter` opens it in the file manager, `Tab` lists what is inside it. The same folders are listed among the recent folders of the [Dialog Folder Panel](Quick-Switch-Panel).

**Limits**:
- Total Commander doesn't tell other programs when a panel changes folder, and its tabs can't be listed from outside, so it is asked while it is in front: a folder you pass through in less than a second may not be noted, and a tab closed without being shown (middle-click on a tab behind) isn't seen
- TC's own **reopen closed tab** and folder history (`Alt+↓`) still work as before; this list is for finding those folders from anywhere by name, and it is kept when TC or ALTRun restarts
- At most 30 folders, newest first, in `Data\FolderHistory.json` (see [Data files](Data-Files)). A local folder deleted since is left out; network folders are listed without accessing the network
- Only Total Commander for now; Directory Opus can't be asked often enough (each question starts its `dopusrt.exe`)
- Nothing is noted while the check box is off, or while ALTRun isn't running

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

- Everything doesn't need to be running: it starts. See [Finding Everything](#finding-everything) for how ALTRun finds its program
- Without Everything, `Ctrl+F` and the action search with Windows Search instead (`folder budget` becomes `kind:folder budget`)
- Quotes are removed from what you typed, as Everything's command line can't take them
- With [Match path](#matching-the-folder-path) on, Everything's window is opened with `-matchpath` (since 2026.12.16), so it matches the full path as ALTRun did and shows the same files. With it off nothing is passed, and the "Match Path" option of Everything's own window applies
- **Everything remembers it**: `-matchpath` ticks Search → Match Path in Everything's own window, as if you had ticked it there, and Everything keeps it for its next searches and after a restart (`match_path=1` in its `Everything.ini`; checked with Everything 1.4 and 1.5). Turning Match path off in ALTRun doesn't untick it in Everything: untick Search → Match Path in Everything's window. ALTRun's own results don't depend on it either way

| In ALTRun | `Ctrl+F` opens Everything with | Everything's Match Path afterwards |
|---|---|---|
| Match path on | `-matchpath -s "..."` | Ticked, and stays ticked |
| Match path off | `-s "..."` | As it was (if it was ticked by an earlier `Ctrl+F`, still ticked) |

- With the 1.5 alpha running as its own instance (`1.5a`), `-instance "1.5a"` is added, so its window opens instead of a second Everything starting

### Finding Everything
For `Ctrl+F` and "Search '...' in Everything", ALTRun needs Everything's program. It takes the first of these (since 2026.12.16; before, only 1 and the folders of 4 were looked at, and a portable Everything gave Windows Search):

| # | Where | Notes |
|---|---|---|
| 1 | Preferences → Search Sources → Everything → **Location** (`EverythingPath`) | The program, or its folder (`Everything.exe` or `Everything64.exe` in it). A path that isn't there is skipped |
| 2 | The Everything running now | Any version and place: a portable one, 1.5 alpha (`Everything64.exe`) |
| 3 | The Everything last seen running | Remembered in `Knowledge.json` in the [Data folder](Data-Files), not in the settings; used when it is still there |
| 4 | The usual folders | `Program Files\Everything`, `Program Files (x86)\Everything`, `%LocalAppData%\Everything`, `Program Files\Everything 1.5a`, next to ALTRun.exe |
| 5 | A shortcut to it in the Start menu or on the desktop | From the [app index](Usage#automatic-app-index-updates) (Start menu and desktop shortcuts) |

When ALTRun runs as administrator, 2-5 only count for a program in `Program Files`, `Windows` or ALTRun's own folder (since 2026.12.16): any program with normal rights could make a window like Everything's or leave a shortcut, and ALTRun would start it as administrator. A portable Everything elsewhere: set **Location**.

Not found: Windows Search instead (see below). While **Location** is empty, the box shows in gray what is found (`Found: D:\Tools\Everything\Everything.exe`) or `Not found: Windows Search is used`.

| Situation | `Ctrl+F` / "Search in Everything" |
|---|---|
| Everything installed normally, not running after a restart | Works: found in 4 (or 5), and started |
| A portable Everything, running | Works (2) |
| The same portable Everything after a restart, not started | Works if ALTRun has seen it running before (3) and it is still in the same place |
| A portable Everything ALTRun has never seen running, or moved (another drive letter) | Windows Search, until it runs once with ALTRun open, or set **Location** |

The lookup is repeated after a few seconds, so a Location you set, or an Everything you start, counts without restarting ALTRun. The remembered path is never written to `ALTRun.json`: a path that changes (a USB drive's letter, an upgrade to `Everything64.exe`) would otherwise stay there and come first.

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
| `case:` | Match case | `case:README` (not `readme`) |
| `ww:` | Whole words only | `ww:plan` finds `tower plan.dwg`, not `planning.docx` |
| `wfn:` | The whole file name | `wfn:code.exe` (not `vscode.exe`) |
| `nopath:` | Names only, even with Match path on | `portable nopath:code` |
| `diacritics:` | Accents count (`é` is not `e`) | `diacritics:café` |

**Search options**: of the options in Everything's Search menu, ALTRun has a setting only for [Match path](#matching-the-folder-path). Match Case, Match Whole Word, Match Diacritics and Enable Regex are written into the search when you need them (`case:`, `ww:`, `diacritics:`, `regex:` above), for one word or, with `< >`, a group: turned on for every search they would get in the way while typing (a half-typed word finds nothing with whole words; `.` and `(` mean something else in a regular expression). What is ticked in Everything's own window doesn't change ALTRun's results: each query ALTRun sends brings its own options. Conditions you want on every search (a size, folders to leave out) go in **Filter** (`EverythingFilter`, see [Settings](#settings)), for example `!\node_modules\ size:>1kb`.

Everything's own macros such as `doc:` use Everything's lists; ALTRun's `doc report` uses the extensions above. Everything 1.5 adds many more functions and modifiers (for example `start-with:` / `end-with:`, also written `startwith:` / `endwith:`, image width and height, media length); some don't work in 1.4. Dates too: `dm:last7days` and `dm:thisweek` work in both, the shorter `dm:7days` and `dm:pastweek` only in 1.5. The full references (they describe Everything 1.5): [Search Syntax](https://www.voidtools.com/support/everything/search_syntax/), [Search Functions](https://www.voidtools.com/support/everything/search_functions/), [Search Modifiers](https://www.voidtools.com/support/everything/search_modifiers/).

### Matching the folder path
By default the words match names only, as in Everything: if they also matched folders, a short word would bring up every file in a folder of that name. To find a file by the folder it is in (Everything only; the built-in index only matches names):

| You type (file search mode) | What it does | Finds `H:\portable\vscode\code.exe`? |
|---|---|---|
| `'portable\ code` | A word with `\` matches the full path, so `portable\` means a folder whose name ends in portable | Yes |
| `'path:portable code` | `path:` applies to the next word only, anywhere in the path (also `H:\portable-old\...`) | Yes |
| `'portable \ code` | A space before `\` makes three words; portable then has to be in the name | No |
| `'portable code` | Names only | No (unless **Match path** is on) |
| `'portable code` with **Match path** on | Every word anywhere in the full path | Yes |

**Match path** (since 2026.12.16): Preferences → Search Sources → Everything → **Match path** (`EverythingMatchPath`), off by default.
- Works in file search mode: `Space` or `'` first, or a keyword (`file `, `folder `, a type keyword such as `doc `)
- Not for the files in normal results (they keep to names starting with what you type) nor for searching inside a browsed folder (everything below a folder matching the word would match)
- Results whose name matches still come first; those found only through their folders follow
- The "Match Path" option in Everything's own window doesn't change ALTRun's results: each query ALTRun sends brings its own options. With Match path on, `Ctrl+F` and "Search in Everything" open Everything's window with `-matchpath`, so it shows the same files; Everything then keeps Match Path ticked in its own window (see [Continuing in Everything](#continuing-in-everything))
- Only to search the name of one word while it is on: `nopath:`, for example `'portable nopath:code`

## Browsing folders
Type a path in the search box to list what's in that folder (folders first); the last part of the path filters the list:

![Browsing folders: type a path, Tab goes in, typing filters, Backspace goes up](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-browse.png)

| Input | Result |
|---|---|
| `C:\` `D:\Projects\` | Everything in that folder |
| `D:\Projects\rep` | Items whose name matches `rep` (the same fuzzy matching as a normal search), then the matches in its subfolders (see below) |
| `C:/Projects/rep` | Forward slashes count as backslashes (a path copied from a page has them), `~/` too |
| `~\` | Your user folder (`C:\Users\your-name`) |
| `%OneDrive%\` | Environment variables |
| `\\server\share\` | Network shares |

`Tab` goes into the selected folder and `Backspace` removes one part of the path to go up a level; a folder in any result (custom command, file search...) can be entered with `Tab` too. `Enter` opens, and `→` has all the file actions. Hidden and system files aren't listed. `Insert` marks several files to copy, move or delete them together, see [shortcuts](Usage#shortcuts).

### Searching the current folder
From two letters typed after the path, the folder's own items are followed by the matches in all its subfolders, the best name match first, with their folder on the second line: `D:\Projects\plan` also finds `D:\Projects\2025\Q1\plan.xlsx`. A name matches when it contains every word typed (`old pl` finds `old plan.docx`). Chinese names also match by pinyin initials or full pinyin (`zb` finds `周报.docx`; with Everything, below the folder only when Everything's own pinyin option is on). One letter only filters the folder's own items.

- With Everything running: Everything searches below that folder (as fast as any search).
- Without it: the folder's subfolders are read when you type the second letter and kept for a minute while you type. A very large tree is read for at most 0.3 s (at most 20,000 items), so some deep items may be missing; network folders aren't read (only their own items are listed). Hidden and system folders and what is in them are left out.

**Search Current Folder** (system command `SearchHere`): from File Explorer (or Total Commander, Directory Opus, XYplorer, Arke, ZSDesk), open ALTRun and run it, or give it a hotkey: Preferences → Hotkeys → add one with the action `SearchHere` and the window `ahk_class CabinetWClass` (only in Explorer; see [Hotkeys](Hotkeys)). ALTRun opens with that folder's path in the box; type to search in it. It has no hotkey by default.

**Type to Search** (off by default; Preferences → File Search → Results and browsing): with it on, typing a letter or digit (the numpad's digits too, with NumLock on) in the file list of a File Explorer window opens Type to Search's own small panel over the list with what you typed, and searches that folder, as in Listary (see [the Type to Search panel](#the-type-to-search-panel) below). It only starts in the file list itself: not while renaming, in the address bar or search box, in a menu, or with `Ctrl`, `Alt` or `Win` held. In "This PC", a drive letter opens the panel on that drive (`q` → `Q:\`; what you type next searches in it), since Explorer's own typing matches the drive's name, not its letter; other keys, and a drive that isn't there or isn't ready (a card reader or DVD drive without a disc, a network drive that doesn't answer), go to Explorer. Libraries and other folders without a path are left to Explorer: Control Panel, Programs and Features and the like aren't folders of files, so no panel opens there and Explorer's own typing jumps to a name as usual; to filter them, use the window's own search box (`Ctrl+F` or `Ctrl+E`), or search for the program in the ALTRun search window. Lists in other programs (not File Explorer) keep their own typing too. In folders with a path, Explorer's own typing to jump to a name doesn't work while it is on. Keys are not seen in Explorer windows running as administrator unless ALTRun runs as administrator too. With a Chinese input method in Chinese mode, Explorer gets the first key, so switch it to English mode (or type pinyin, which matches as above); in the panel itself the input method is off.

#### The Type to Search panel
Typing in File Explorer's file list opens a small panel of its own over the list's bottom right corner, as in Listary, not the search window: the list stays in view, and the search window keeps what it had. The result you choose is selected in the list as you type and move, so the list follows the panel.

![Type to Search in File Explorer: the panel over the file list, this folder's first match selected in the list, a match in a subfolder chosen with its path above](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/typetosearch-explorer.png)

- The search box sits at the list's bottom edge with the results above it; when there is no room above (a list near the top of the screen), it sits at the list's top edge with the results below. Up to 8 rows show; more scroll. The line at the other end shows the keys, or the full path of a match in a subfolder while it is chosen. The panel is as wide as the list, from 320 to 420 pixels (at 100%).
- One list of results: the folder's own items first (folders first; all of them while the box is empty), then, from two letters, matches anywhere below it with their folder on the right (for example `2025\Q1`). At most 50 of the folder's own items and 50 from below it; **Open in Search Window** has them all. Matching characters are highlighted. Names match as in the search window: initials, pinyin for Chinese names, and below the folder every word typed (see above).
- The folder's own items are read once, when the panel opens, and not again while it stays open: typing stays quick on a slow network, but a file added to the folder meanwhile shows the next time the panel opens. A network folder (`\\server\share\...` or a mapped drive) that doesn't answer within half a second shows no matches instead of holding the panel for Windows' network timeout.
- The chosen result is selected in File Explorer as you type and move (a match in a subfolder isn't in view, so Explorer keeps its selection). `Esc` leaves it selected.
- The box takes no input method: letters go in as typed even with a Chinese input method in Chinese mode, and Chinese names match by pinyin.

| Key | What it does |
|---|---|
| `↑` `↓` `PgUp` `PgDn` | Choose a result; it is selected in Explorer as you move. `↑` `↓` go round at the ends, a page stops there |
| `Enter`, or a click | Opens it: a file with its program, a folder in that Explorer window (if the window was closed meanwhile, in a new one) |
| `Esc`, `✕` | Close the panel and go back to Explorer, the result left selected. Clicking elsewhere closes it too |
| `•••` | **Open in Search Window**: the same search in the search window, with all its actions (`→`, marking with `Insert`...); **Type to Search Settings...** |

**Search Current Folder** opens the search window as usual (at its usual place and size), with the folder in the box.

When the search window was started from **File Explorer** ("Search Current Folder", or "Open in Search Window" in the panel), `Enter` shows the result in that window instead of opening it, as Listary does: a file's folder opens in the tab you were in, with the file selected; a folder opens in that tab. The status bar says "Show in Explorer". `Shift+Enter` opens the file, `Ctrl+Enter` shows its folder ([switched to when it is open](File-Managers#folders-that-are-already-open), else a new window or tab), `→` has all the actions. This holds while the search box still starts with that folder (also after going into its subfolders): erase the path to search as usual and `Enter` opens the result as usual. If the window was closed meanwhile, `Enter` opens the result as usual; if Explorer can't go there, the folder opens in a new window with the file selected. From Total Commander, Directory Opus and Arke, `Enter` opens the result as usual for now.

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
| Type to Search on, type `z` in Control Panel → Programs and Features | No panel: Explorer selects the first program starting with `z`. To filter the list, press `Ctrl+F` and type in the window's search box |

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

Preferences → File Search has the switch **Turn on file search** at the top (the same as "File search" on the Features page; with it off the rest is grayed out) and two tabs:

| Tab | What is there |
|---|---|
| **Starting a search** | **In the search box**: `Space` and `'` (apostrophe). **Keywords**: for files, for folders only, and File types (`doc`, `pic`...). **Recent files**: the keyword, and what `recent` lists |
| **Results and browsing** | **Number of results**: how many at most. **Normal search**: also show files there, how their names match, from how many letters and how many at most. **Browsing folders**. **File Explorer**: Type to Search |

![Preferences → File Search → Starting a search](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-filesearch.png)

"Type to Search Settings..." in the menu of the Type to Search panel opens the second tab. Everything and the built-in index are on the page **Search Sources**. The same settings in `ALTRun.json` → `Features.FileSearch`:

| Setting | Default | Description |
|---|---|---|
| SpacePrefix | 1 | Pressing Space in an empty search box starts file search mode |
| InDefaultResults | 0 | Also show matching files and folders in normal searches |
| DefaultResultsLimit | 6 | Maximum number of files in normal results |
| DefaultResultsMatch | `Start` | Which files show in normal results: `Start` = the name or a word in it starts with what you typed, `Contains` = anywhere in the name |
| MinQueryLength | 2 | Minimum number of letters before files are searched |
| Keywords | `open, find, file` | Keywords that search files only |
| FolderKeywords | `folder` | Keywords that search folders only |
| RecentKeywords | `recent` | Keywords that search recently used files and folders, from the sources below |
| RecentWindows | 1 | `recent` lists Windows' recent items (files and folders) |
| RecentFileManager | 0 | `recent` lists [folders left in the file manager](#folders-left-in-the-file-manager) (Total Commander) |
| TypeFilters | doc / pic / video / audio / zip / exe / cad | File type filters, one `keyword = ext ...` per line |
| QuotePrefix | 1 | Input starting with `'` searches files and folders only |
| MaxResults | 30 | Maximum number of results when searching files only |
| UseEverything | 1 | Use Everything when it's running |
| EverythingMatchPath | `0` | `1`: in file search mode the words also match the folders in the path, see [Matching the folder path](#matching-the-folder-path) |
| EverythingFilter | `!C:\Windows\ !\AppData\ !\$Recycle.Bin\` | Conditions added to every Everything search; `!` excludes (Everything search syntax) |
| EverythingPath | empty | Location of Everything's program (or its folder), only used for "Search in Everything" and `Ctrl+F`; leave empty to find it automatically, see [Finding Everything](#finding-everything) |
| ScopeFolders | Desktop, Documents, Downloads | Folders the built-in index scans; [path variables](Custom-Commands#variables-in-paths) work |
| ScopeDepth | 4 | Subfolder depth of the built-in index |
| ScopeExclude | `node_modules`, `.git`, `.svn`, `.hg`, `__pycache__`, `.venv`, `venv`, `.tox`, `.cache`, `.idea`, `.vs`, Recycle Bin | Folders the built-in index skips (regular expression, matched against the full path). By default it skips code repositories, Python virtual environments and developer tool caches: they often hold tens of thousands of files that would fill up MaxEntries, and none of them are documents you look for |
| MaxEntries | 30000 | Maximum number of items in the built-in index |
| RefreshMinutes | 60 | Fallback: the built-in index is also rescanned in the background when its cache is older than this (at least 5 minutes; checked at startup and then every minute, rebuilt once the keyboard and mouse have been idle for 30 seconds and the search window is closed). Normally it updates itself by watching the folders; nothing is scanned while Everything is used |

After changing what the built-in index covers, click "Rebuild File Index" in Preferences to apply it right away.

## Troubleshooting
- **Everything is installed but not used**: Everything must be running (its icon is in the notification area). If Everything runs as administrator and ALTRun doesn't, Windows may block the communication between them; run both with the same rights (installing Everything as a service and running it normally is recommended).
- **Files on network drives**: Everything doesn't index network drives by default; add them in Everything's "Options → Indexes → Folders". The built-in index can include network folders in ScopeFolders, but scanning is slower. When the server doesn't answer within half a second (switched off, or you are away from the office network), ALTRun doesn't wait for it: that folder is left out of a scan made meanwhile, checked again every 30 seconds, and scanned again once it answers. Network folders you use often work better as [custom commands](Custom-Commands).
  - **Large shared folders on a server: use Everything, not the built-in index.** The built-in index reads a network folder one subfolder at a time, each a round trip to the server. In one test, a folder on an office server took about 8 minutes for 90,000 items (some 40 ms per subfolder), and ALTRun was busy all that time: the search window opened and searched a little slower, and once it hung for over a second. Any change in the folder (a colleague saving a file) rescans it in full, at most every 5 minutes. Once scanned, the index loads from its cache in a fraction of a second
  - With Everything: add the server folder in Everything's "Options → Indexes → Folders" and choose how often Everything rescans it there. ALTRun then finds those files through Everything, like files on your own disks
  - With the built-in index: list only the subfolders you need in ScopeFolders (for example `%PROJECTS%\2026` rather than the whole share, with [your own variable](Custom-Commands#altruns-own-environment-variables)) and lower ScopeDepth, so a scan stays small. The [debug log](FAQ#how-do-i-send-a-debug-log) shows how long each scan took: `FileIndex: 90000 entries, scanned in 484.2 s (...)`; a `stopped at MaxEntries` warning means files were left out
- **Searching Chinese file names by pinyin** (for example `cs` finding "测试.bat" or `zjsm` finding "证件扫描文件.zip"): pinyin initials are supported; files found this way are highlighted too and sorted by how well the initials match (at the same match quality, names that match directly come first)
  - **Without Everything (built-in index)**: works out of the box. The initials are worked out in the background after the index loads (a fraction of a second for 10,000 Chinese file names); for that short moment after startup pinyin isn't matched yet. Only a single word is matched: `zj sm` written apart isn't found
  - **With Everything**: Everything does the finding, so make Everything itself match pinyin first (ALTRun passes your input to Everything as is, so nothing else needs to be set):
    - **Everything 1.5 (beta)**: Tools → Options → Advanced, search for `pinyin` and set it to `true` (initials only). The 1.5 alphas, which run as a named "1.5a" instance, are found too
    - **Everything 1.4**: install the open-source extension [IbEverythingExt](https://github.com/Chaoses-Ib/IbEverythingExt), put it in Everything's folder as its instructions say and restart Everything. It supports initials (`cs`), full pinyin (`ceshi`) and shuangpin
    - With several words (for example `zj sm`), files Everything finds are still highlighted but not sorted by pinyin
  - Only common characters (GB2312 level 1) are recognized and a character with several readings uses one of them; full pinyin is only found by Everything + IbEverythingExt, and ALTRun doesn't sort or highlight by full pinyin
