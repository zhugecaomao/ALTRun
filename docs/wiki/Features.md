**English** · [中文](Features-zh)

# Features

Everything ALTRun does, each with a screenshot and a sentence or two; the "More" link leads to the page with the details and settings. In ALTRun, the empty search box shows a [usage tip](Usage#usage-tips) in gray, a different one each time, and typing `?` lists every search syntax and shortcut.

## Search

### Search window
Press `Alt+Space` (or `Alt+R`), type a few letters and press `Enter`. Results appear as you type, with a title and a path for each; the status bar says what `Enter` and `→` will do. [More](Usage#search-window)

![Search window](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/search.png)

### Matching and learned ranking
ALTRun matches consecutive letters, word initials (`vsc` → Visual Studio Code) and pinyin initials (`jsb` → 记事本), and highlights the matched characters. ALTRun remembers which result you pick for what you type and puts it first next time. [More](Usage#how-matching-works)

![Matching and learned ranking](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/pinyin.png)

### Apps
Start menu, desktop and Microsoft Store apps are indexed automatically, and new programs show up within seconds. `Ctrl+Del` hides one you don't want. [More](Usage#automatic-app-index-updates)

### Files and folders
`Space` + a name (or `'name`) searches files: every disk in milliseconds with Everything running, or the built-in index otherwise. `doc report`, `pdf invoice`, `folder name` limit the type; `recent report` searches files you opened recently in any program. `Ctrl+F` carries the search on in Everything's own window, to sort and filter there. [More](File-Search)

![Files and folders](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/files.png)

### Browse folders
Type a path such as `D:\Projects\`: `Tab` goes into a folder, `Backspace` goes up, typing filters. [More](File-Search#browsing-folders)

![Browse folders](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-browse.png)

### Pinned, frequent and recent items
Before you type, the window lists the items you pinned and, if you like, the ones you open most often and the ones you opened recently. [More](Recent)

![Pinned, frequent and recent items](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/empty.png)

### Web search
`g keywords` (Google), `bd keywords` (Baidu) and engines of your own; one keyword can open several sites; a web search is offered when nothing else matches. [More](Web-Search)

![Web search](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/websearch.png)

### Bookmarks and browser history
Bookmarks of Chrome, Edge, Brave and Vivaldi show up in the results (`bm` for bookmarks only); `h keywords` searches the browser history. [More](Bookmarks)

### Window switching
`w` + a title or program name switches to an open window; `w ` lists them all, and so does the command **Switch Window**, which can have a hotkey; each File Explorer tab is a result of its own, and `Enter` shows that tab. `→` on a window: Window Info, copy its `ahk_exe` / `ahk_class` line, hide it, close it. **Hide Window** (also with a hotkey) takes a window off the screen and the taskbar until you pick it from `w ` again. Window lists in Preferences get a finder tool: drag it onto a window to add it. [More](Window-Switching)

![Window switching](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/windows.png)

### Menu search
`m` + part of a command's name searches the menu bar of the program you came from, and `Enter` runs the command there; `m ` lists them all. Each row shows where the command is in the menu and its shortcut (`File  ·  Ctrl+O`). Works with programs that have a standard menu bar (Notepad4, SumatraPDF, 7-Zip, Total Commander...). [More](Menu-Search)

![Menu search](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/menu-search.png)

### Calculator
Type an expression: `12*(3+4)`, `10 km in mi`, `255 in hex`, `today + 30 days`, `100 usd to sgd` (currency conversion is optional). `Enter` copies the result; an optional history keeps your calculations. [More](Calculator)

![Calculator](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-calculator.png)

### System commands and terminal
Lock, sleep, shut down, empty the Recycle Bin, Windows tools and 40+ Settings pages; text conversions; `>ipconfig /all` runs a command in a terminal. [More](System-Commands)

![System commands and terminal](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/system.png)

### Cheat sheet
Type `?` to list every search syntax and shortcut; `? file` filters the list. [More](Usage#search-syntax)

### Handy keys
- `Ctrl+↑` / `Ctrl+↓`: earlier searches back; type the start first and only those that start with it come up (type `b py`, press `Ctrl+↑` for `b python`, change it to `gg python` and press Enter); `hs py on` lists every earlier search with both words ([Search history](Usage#search-history))
- `Alt+Enter`: copy the selected item's path / URL / text; `Ctrl+Enter`: show and select it in the file manager
- `Ctrl+1` to `Ctrl+9`: run row N
- `Insert`: mark several files, then `→` to open, copy or recycle them together
- `F2`: Preferences; `F3`: edit the selected item (see [Edit in place](#edit-in-place) below)

Every shortcut: [More](Usage#shortcuts)

## Acting on results

### Action panel
Select a result and press `→` (or right-click): run as administrator, open the containing folder, copy the path, open a terminal there, properties... `Ctrl+Enter` opens the containing folder directly. [More](Usage#action-panel)

![Action panel](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/actions.png)

### Windows context menu
When turned on, the action panel also opens the Explorer context menu, with the items 7-Zip, Git and other programs add (`Shift+→`). [More](Usage#action-panel)

![Windows context menu](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/shellmenu.png)

### Edit in place
`F3` edits the selected command, snippet or search engine, or turns an app, file or URL into a custom command; `Ctrl+Del` deletes or hides. [More](Usage#editing-and-deleting-in-the-results)

![Edit in place](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/command-editor.png)

### Large type, drag and drop
`Ctrl+L` shows a result in full-screen large type (phone numbers, results); drag a file result out to a chat, an email or a folder. [More](Usage#shortcuts)

## Your commands and text

### Custom commands
Commands for files, folders, programs (with arguments) and web addresses, each with optional keywords; `{query}` takes what you type after the keyword. A path many commands share can be named once as an [environment variable](Custom-Commands#altruns-own-environment-variables) of ALTRun's own (`%PROJECTS%`). [More](Custom-Commands)

![Custom commands](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-commands.png)

### Send to ALTRun
Select files or folders in File Explorer, right-click → Send to → ALTRun, and they become custom commands: with one selected, the edit dialog opens with the name and target filled in, add a keyword and press `Enter`; with several, they're all added at once. A path that starts with one of your [variables](Custom-Commands#writing-paths-with-your-variables) is written with the variable. The menu item is there by default; turn it off in Preferences → General. [More](Custom-Commands#adding-commands)

![Explorer: right-click → Send to → ALTRun](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/sendto.png)

### Content types and actions on a selection
Select text, files or a URL in any program and press `Ctrl+Alt+\`. Describe a kind of content once (an order number, PDF files...) and the commands you set for it come first; the same goes for files in the results and copied text. [More](Content-Types)

![Content types and actions on a selection](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/actions-file-type.png)

### Snippets
Text you use often, with placeholders such as `{date}`, `{clipboard}`, `{cursor}`; type `;keyword` in any program to expand one; import from Excel / CSV. [More](Snippets)

![Snippets](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-snippets.png)

### Clipboard history
`Ctrl+Alt+C` lists copied text, files and images; filter, paste, pin, paste as plain text; formatted text pastes with its formatting; pressing `Ctrl+C` twice quickly can append to the previous entry (off by default); nothing from password managers is recorded. [More](Clipboard)

![Clipboard history](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-clipboard.png)

### Custom hotkeys
Put any system command, custom command or script on a hotkey, optionally only in some programs; or open ALTRun with a search such as `folder {selection}`. [More](Hotkeys)

![Custom hotkeys](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/hotkey-editor.png)

### Caps Lock switches the input method
Like on a Mac: a short press switches the input method or its Chinese / English mode; holding it turns Caps Lock on or off. Also in windows running as administrator, once you tick that option. [More](Hotkeys#caps-lock-switches-the-input-method)

![Caps Lock switches the input method](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-keyboard.png)

## Dialogs and file managers

### Quick Switch
In an Open / Save dialog, `Ctrl+G` jumps to the folder of the file manager you used last: File Explorer, Total Commander, Directory Opus, XYplorer, Arke or ZSDesk. With one option ticked, also in dialogs of programs running as administrator. [More](Quick-Switch)

![Quick Switch](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-quickswitch.png)

### Dialog folder panel
A panel next to the dialog lists every open and recently used folder, with your favorite folders in its star menu; type to search. [More](Quick-Switch-Panel)

![Dialog folder panel](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/quickswitch-favorites.png)

### File managers
Open folders in Total Commander, Directory Opus, XYplorer, Arke or ZSDesk instead of File Explorer, in a new tab if you like. In File Explorer, a folder that is already open is switched to instead of being opened again. [More](File-Managers)

### Type to Search and Search Current Folder
With **Type to Search** on (off by default, Preferences → File Search), typing in File Explorer's file list opens a small panel over the list that searches the folder and its subfolders, and the chosen result is selected in the list as you go, as in Listary; in "This PC" a drive letter goes to that drive. The system command **Search Current Folder** (`SearchHere`), run from File Explorer, Total Commander, Directory Opus or Arke or given a hotkey, searches the current folder in the search window. [More](File-Search#searching-the-current-folder)

![Type to Search: the panel over File Explorer's file list](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/typetosearch-explorer.png)

### Screenshots
Capture an area, a window or a control, draw arrows, boxes, text, numbers and mosaic on it, then copy, save or pin it in front of the other windows. Long screenshots that scroll by themselves, recording as MP4 or GIF and reading the text of a picture too; offline, nothing is uploaded. [More](Screenshots)

### Date stamp
While renaming, `Ctrl+D` adds or updates a date before the extension: `Report.docx` → `Report - 23.09.2026.docx`. [More](Date-Stamp)

![Date stamp](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-datestamp.png)

## Scripts and automation

### Scripts
Put `.ahk`, `.ps1`, `.py` or `.bat` scripts into the `Scripts\` folder and run them from the search window, with an argument, in the background or with their output shown; ready-made ones are in the [script library](https://zhugecaomao.github.io/ALTRun/#scripts). A script's settings and API keys go in Preferences → Variables ([Script settings and API keys](Scripts#script-settings-and-api-keys)). [More](Scripts)

![Scripts](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-scripts.png)

### Live results from a script
A script can list results while you type, like Alfred's Script Filter: projects, servers, Total Commander commands, translations... [More](Scripts#live-results)

![Live results from a script](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/script-filter.png)

### Folder sync
Keep a folder in step with another one using Windows' robocopy; a preview lists what a mirror would delete first, and the sync window shows the progress. [More](Sync-Tasks)

![Folder sync](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/sync-preview.png)

### Delayed start
Start programs such as OneDrive a few minutes after signing in, so the desktop is ready sooner (a script in the library). [More](Delayed-Start)

![Delayed start](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/delayedstart.png)

### PT Tools
For structural engineers: rebar and mesh areas, bars required, SPF2M post-tensioning tendon profiles (two scripts in the library). [More](PT-Tools)

![PT Tools](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/pttools.png)

## Appearance and settings

### Themes and languages
22 built-in themes in three densities, optionally following the Windows light / dark mode, plus themes of your own (make one with the [online theme builder](https://zhugecaomao.github.io/ALTRun/theme.html)); the interface is in English, Simplified Chinese, Traditional Chinese or Japanese. [More](Themes)

![Themes and languages](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-appearance.png)

### Preferences and the settings file
Every setting is in Preferences (`Ctrl+,`), with a line of help under each and `F1` for its page; or edit `ALTRun.json` directly (`F4`), reloaded when you save. [More](Configuration)

![Preferences and the settings file](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-general.png)

### Usage statistics
How many times you used each feature per day; only counts are kept. [More](Usage#usage-statistics)

![Usage statistics](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-usage.png)

### Updates, portable data, privacy
One-key updates that keep your settings; settings and data in the `Data\` folder (next to the program by default); no telemetry. When something goes wrong, Preferences → Advanced → Troubleshooting → "Report a Problem..." (or type `report`) collects what a bug report needs, without your settings or searches ([How do I report a problem?](FAQ#how-do-i-report-a-problem)). [More](Installation#one-key-updates)
