# 更新日志

本项目的主要变化记录在这里, 格式参照 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/)。
版本号使用发布日期 (`YYYY.MM.DD`; 同一天再发布时加上 `.1`、`.2`...), 与 [GitHub Releases](https://github.com/zhugecaomao/ALTRun/releases) 的标签一致。

## [未发布]

### Improvements
- Scoring is quicker: each candidate keeps the letters and digits it has as bits, and a character of the input that the candidate doesn't have rules it out before any matching (`st co` over 2,000 candidates: 9.0 → 2.3 ms). A candidate's key is made once, and about 3 µs slower to make

### 中文说明

#### 改进
- 打分更快: 每个候选结果保存自己含有哪些字母和数字的位, 输入里有一个候选没有的字符就先排除, 不再逐个匹配 (2000 个候选时 `st co` 9.0 → 2.3 ms). 候选的键只建一次, 建的时候多约 3 µs

## [2027.01.02]

### Summary

**Screenshots built in, a search for the menus of any classic program, and files right from the panel below Open dialogs**: `PrintScreen` takes an area, a window or the whole screen; draw on it, then copy, save or pin it in front of the other windows. Long screenshots, recording as MP4 or GIF and reading the text in a picture are there too, all on your PC. Type `m ` to list the menu bar of the program you came from and run a command with `Enter`. The panel below Open dialogs now finds files too, fills in the file name and selects the file in the dialog's list; Quick Switch works in WPS Office, PDF-XChange Editor, GIMP and Blender too, and with the file manager XYplorer; a **Detect...** button adds a program to a window list with one click. Every page of Preferences has a new layout: names on the left, everything else starting at one line, descriptions right below the settings, tabs instead of full pages, and tables with check boxes for the programs a feature works with. Everyday use is quicker and more reliable: `Enter` right after typing no longer runs the result for the text before, a click on a result no longer needs repeating, the panel shows about 40 ms after a dialog opens instead of 235, what you no longer use makes room in the results, and opening a folder that is already open switches to it. When a File Explorer window or a file dialog stops responding, ALTRun goes on. Your data is safer: changes saved while Preferences is open are no longer undone, and a full disk or a file locked by a sync program no longer costs you your settings or what ALTRun has learned. Pasted text no longer ends up in another window when the one you came from is gone, and a password marked by its program to stay out of the clipboard history no longer slips in when the clipboard is busy. Custom commands take several arguments, scripts can be in subfolders, window switching lists each File Explorer tab, `recent` can list the folders you left in Total Commander, the date stamp works in Notepad and Excel, and a window can be hidden and brought back later. The script library has a reminder timer and a color picker.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- 2027.01.01 was available for less than an hour and then withdrawn. This is the same program; only the file properties of `ALTRun.exe` now name the publisher, zhugecaomao. If you have 2027.01.01, update as usual
- `PrintScreen` now opens ALTRun's screenshot. To keep Windows' or another program's, clear Preferences → Screenshots → "Hotkey". If one of your custom commands or hotkeys uses that key, it keeps it
- Your settings stay as they are. Three new defaults only apply to new installations; to use them, change them yourself:
  - Preferences → Dialog Panel → "Search box finds": choose **Automatic** (files too in Open dialogs, only folders in the others)
  - Preferences → Quick Switch → "Never in" → **Advanced...**: delete the line `ahk_exe TOTALCMD64.exe`, so the panel also shows below Total Commander's own Open dialogs
  - Preferences → Date Stamp: check **Notepad** and **Excel, WPS Spreadsheets**, to add the date with `Ctrl+D` there too
- `Enter` on a folder that is already open in File Explorer now switches to that window or tab. To get a new window each time, as before, clear Preferences → General → Language and programs → "Switch to a folder that is already open"
- Calculator results now have up to 10 decimal places instead of 2; Preferences → Calculator → "Decimal places" changes it back
- If you saved **Menu Commands** from the script library, delete `Menu Commands.ahk` from the Scripts folder: it is built in now, as Menu Search
- A script file whose name starts with `_` or `.` is no longer run from ALTRun, nor by its hotkey: rename it if you use one
- Upgrading directly from a version before 2026.10.20: the built-in search engines' URLs are no longer changed for you. To search for the clipboard text when only the keyword is typed, replace `{query}` with `{query|clipboard}`

### New
- **Screenshots** (`PrintScreen`, or `ss ` for all the commands): the screen stops as it is, open menus too. Drag an area (a magnifier shows the exact pixel and its color, `C` copies the color; the outline can be set to go to the edges of windows by itself), click a window, draw any shape by hand (`F`, the magnifier names the key), or take the whole monitor or the last area again; there is one with a delay as well. Then change the outline and draw on it. `Enter` copies it, `Ctrl+S` saves it as PNG, JPG or BMP, `F` or the middle button of the mouse pins it in front of the other windows (the middle button can save it or read its text instead) (#1158). Holding `Ctrl` as you let go of the mouse copies at once, without the step for drawing. Nothing is uploaded. See [Screenshots](https://github.com/zhugecaomao/ALTRun/wiki/Screenshots) in the Wiki
- Drawing on a screenshot: rectangles, ellipses, revision clouds, lines, arrows with four kinds of heads, a pen, a highlighter, text, numbers, mosaic and blur (in three sizes), and a spotlight that darkens everything around what matters (a rectangle or an ellipse, and how dark). The border and the inside of a shape each have their own color and opacity, other marks except mosaic and blur can be see-through too, lines can be dashed, and a text has its font and one of four looks (plain, outline, box, frame). What you choose is remembered. A mark can be moved and its size changed at once, with the tool still chosen: near its border the mouse becomes four arrows. `Ctrl` draws from the border of a mark instead. Click a mark with no tool chosen to change its color and width later; every step can be undone
- Pinned pictures: a screenshot, or the picture, text or color on the clipboard, stays in front of the other windows. Drag it, turn the wheel for its size, `Ctrl`+wheel for its opacity; it can be turned and mirrored, and clicks can go through it to the window below
- Long screenshots of a page or list that scrolls (it scrolls by itself and joins the pictures), recording an area or the whole screen as MP4 (30 pictures a second by default, with the sound the computer plays, also when you plug headphones in or out meanwhile; not the microphone) or GIF (screenshots can be taken meanwhile; the stop button or the same command again ends it, and locking the PC doesn't. With the whole screen the bar is kept out of the video, and a notice says first how to stop; it can be set to stay visible, for working over a remote desktop), and reading the text in an area with Windows' own recognition, offline. Each command can have a hotkey of its own (Preferences → Hotkeys)
- Preferences → Screenshots, in four tabs: the folder (Pictures, OneDrive with or without a folder for each PC, or any other), file names such as `{yyyy-MM-dd} {window}` (with an example as you type), the format, the outline's color and width, and what a click takes. A gray line below a setting says what it does, where its name isn't enough. Off by default: save every screenshot, show a saved one in its folder (in your file manager), copy the saved file, paste a screenshot into the window you came from, also pin it, a border around the picture, and e-mail addresses and phone numbers covered with gray blocks by themselves
- **Menu Search** (`m`): the menu bar of the program you came from, as a list to search. `m ` lists all commands; part of a name filters them (also the menu's name, the shortcut and pinyin initials), and `Enter` runs one in that program as if it was picked in the menu. Each row shows where the command is and its shortcut; checked commands have a ✓, and grayed-out ones are listed but don't run. It works with programs that have a standard menu bar (Notepad4, SumatraPDF, 7-Zip, Total Commander...); ribbons, browsers and programs that draw their own menus have none to read. Preferences → Features turns it off or changes the keyword. See [Menu Search](https://github.com/zhugecaomao/ALTRun/wiki/Menu-Search) in the Wiki
- Dialog panel, choosing a file in an Open dialog: the dialog goes to its folder, the name is filled in and the file is selected in the list, so `Enter` or "Open" takes it. ALTRun never presses "Open" for you. When files can't be told apart by name, none is selected in the list and the name box still works. Save As and folder dialogs only go to the folder, and the name to save under stays. "Search box finds" has a new choice, **Automatic**: files too in Open dialogs, only folders in the others (#1010)
- Quick Switch works in WPS Office, the international and the Chinese version: the dialog panel, `Ctrl+G` and automatic switching in the Open and Save As dialogs of Writer, Spreadsheets and Presentation. On by default: Preferences → Quick Switch → Supported dialogs → "WPS Office"
- Quick Switch works in GIMP's open, save and export dialogs. The folder goes before the file name when saving, and nothing is saved for you. On by default: Preferences → Quick Switch → Supported dialogs → "GIMP"
- Quick Switch works in PDF-XChange Editor's own Open and Save dialogs, the ones it shows with "Use system dialog boxes to open/save files and select folders" unticked. The name of the file you save stays, and nothing is saved for you. On by default: Preferences → Quick Switch → Supported dialogs → "PDF-XChange Editor"
- Quick Switch works in Blender's file window (open, save as, import, export...). The file name stays, and nothing is opened or saved for you. The mouse moves into the window for the jump and back, as Blender's keys only work under the mouse. On by default: Preferences → Quick Switch → Supported dialogs → "Blender"
- [XYplorer](https://www.xyplorer.com/) is supported as a file manager: `Ctrl+G` and automatic switching go to its current folder, the dialog panel lists both of its panes, and "Open Terminal Here", "Search Current Folder" and copying or moving to the current folder work with it. With XYplorer set as "File manager", `Ctrl+Enter` selects the file there. Nothing to set up in XYplorer. See [File managers](https://github.com/zhugecaomao/ALTRun/wiki/File-Managers#xyplorer) in the Wiki
- Custom commands with several arguments: write `{query1}`, `{query2}` ... up to `{query9}` in the target or arguments, then type "keyword word1 word2 ...". The highest number takes the rest of the text, quotes keep a word with spaces together, and `{query2|en}` has a default. Example: `https://translate.google.com/?sl={query1}&tl={query2|en}&text={query3}` with the keyword `tr`: `tr fr de bonjour tout le monde`
- **Detect...** button for window lists: click it, then click the window (or drag from the button onto the window), and the program is in the list, without writing a rule or opening Window Spy. When a window isn't needed or wouldn't work, it says why. In Preferences → Quick Switch (the supported dialogs, "Never in", "No auto jump in"), Date Stamp, Snippets ("Don't expand in"), Clipboard ("Never record from"), and for "Works in" of a hotkey. In the tables of these pages a program you added is a row with a check box: clear it to do without for a while, instead of deleting it. **Advanced...** opens the list to write rules by hand; a finder tool there adds the `ahk_exe`, `ahk_class` or title of the window you drag it onto, ALTRun's own windows turning transparent meanwhile
- Date Stamp (`Ctrl+D`) works in more programs: Windows' Notepad, Notepad++, Excel and WPS Spreadsheets, and the rename box of [Arke](https://github.com/Koimsurai/Arke) 0.15 and later (#938). Preferences → Date Stamp has the programs in two tables (file names, end of the text) with a check box each, which say when or where the date is added; others are added with **Detect...**
  - Excel and WPS Spreadsheets: only while a cell is edited, and the date goes where the caret is. With a cell only selected, `Ctrl+D` still fills down
  - Notepad of Windows 11: `Ctrl+D` is its own "Rewrite" (AI) otherwise, which stays in its menu and toolbar
  - Notepad++ is off by default, as `Ctrl+D` duplicates the line there
- **Window Info** (type `window info`): the title, class, program, path, process ID, handle, position and size of the window you came from, each can be copied. Drag the finder tool to another window to see that one, with the control under the mouse
- Window switching (`w`) lists every File Explorer tab with its folder, and `Enter` goes to that tab. The actions panel (`→`) of a window has new actions: Window Info, copy its `ahk_exe` / `ahk_class` line, title or program path, and show the program in the file manager
- **Switch Window**, a command that opens the list of windows whatever its keyword is, and can have a hotkey of its own (Preferences → Hotkeys; none by default). `Enter` right away goes to the window you used before (#1154)
- Opening a folder that is already open in File Explorer switches to its window and tab instead of opening a second window; `Ctrl+Enter` on a file selects it there. The tab you are using keeps its folder. On by default: Preferences → General → Language and programs → "Switch to a folder that is already open"
- Hide a window and bring it back later: "Hide Window" (a system command, can have a hotkey; also in a window's actions). `w ` lists the hidden ones last, with "(Hidden)" after the title and a mark on the icon, and `Enter` shows one again; "Show All Hidden Windows" shows them all. "Hidden Windows" (or `w hidden`) lists only those. They come back by themselves when ALTRun is closed, or at its next start if it was ended by force. When a window can't be hidden, such as one of a program running as administrator, a message says why. Floating windows that aren't on the taskbar can be hidden too, such as pictures pinned with ALTRun or PixPin; the list adds the time each was hidden and its size, to tell them apart. The message after hiding can be turned off (Preferences → Features → Terminal and system → "Say when a window was hidden") (#1071)
- `recent` can list the folders you left in Total Commander, mixed with Windows' recent items by time (Preferences → File Search → "Include folders left in Total Commander", off by default; the file manager must be Total Commander). The dialog panel's recent folders have them too. Each source can be turned off on its own
- Scripts in subfolders: check Preferences → Scripts → "Include subfolders" (off by default) to use scripts up to three levels down. `Lib`, `node_modules`, `venv` and folders starting with `.` or `_` are skipped. The script list has a Folder column and a filter box (#975)
- Script files whose name starts with `_` or `.` are no longer listed: use it for files your scripts share, or scripts you only double-click (#1035)
- Preferences → Content Types → "Open hotkey" (none by default): opens the selected file directly with the command set for its type, without the action panel (#956)
- Preferences → Search Window → "Enter switches to a program that is already running" (off by default): `Enter` on a program that has a window switches to it, `Shift+Enter` starts another one
- One tap of the `Win` key can open ALTRun: set `"SingleTap": "Win"` (or `LWin` / `RWin`) under General in ALTRun.json. A lone tap then no longer opens the Start menu; holding the key a moment or `Ctrl+Esc` does, and shortcuts with `Win` work as before (#943)
- [Script library](https://zhugecaomao.github.io/ALTRun/#scripts): **Timer** (`timer`) sets reminders: `timer 25m`, `timer 1h30m tea`, `timer 15:30 send the drawings`. A small window with a sound comes up without taking the keyboard; `timer ` lists the reminders running. They go on when ALTRun quits, but not after Windows restarts. No network
- [Script library](https://zhugecaomao.github.io/ALTRun/#scripts): **Color Picker** (`color`) shows a magnifier at the mouse; click to copy the color as HEX. `color #FF8800` converts a color to HEX, RGB, HSL, AutoHotkey and COLORREF. No network
- Clipboard history can delete old items by itself: Preferences → Clipboard → Keeping and saving → "Delete after". Items not copied or pasted for that many days go, with their saved images; pinned items always stay. Off by default (0)

### Improvements
- Preferences: every page has a new layout, with one setting per row and clearer texts, and the full pages are divided into tabs. No setting is gone, and what you set stays. A search in Preferences opens the tab a setting is on
  - The names are on the left; boxes, lists, check boxes, buttons and descriptions start at one line. A setting that depends on another is right below it, and gray while it has no effect
  - General, File Search, Search Window, Appearance and Calculator have two tabs; Features, Snippets, Scripts and Clipboard three
  - Quick Switch: the supported dialogs are in one table with a check box each, which says what a row covers; point at a row for more
  - Clipboard and Snippets: "Never record from" and "Don't expand in" are tables with a check box for each program, the password managers and remote desktops known already among them
  - Calculator: rebar cover, max spacing, bar prefix and bar sizes have a row and a description each
  - Features: every feature has a row that says what it does
  - Scripts: the list shows about 15 rows instead of 5, with **Edit**, **Run** and **More** buttons (before, only a double-click or right-click); "Write your own" explains the comments at the top of a script line by line
  - Snippets: the list shows about 20 rows instead of 6. "Delay (ms)" is called "Restore clipboard after" now, and says when to raise it
  - Appearance: more than three rows of themes at once, and how to make and import your own
  - "Type to Search Settings..." in the panel's menu opens the second tab of File Search
- Clipboard text, Traditional → Simplified: about 290 common characters that were left as they are (後 於 臺 復 複 製 係 隻 鬆 ...) are converted now, so `請於週五前發送` becomes `请于周五前发送`; 著 becomes 着 in 看著 and 隨著 but not in 著名 or 著作, and 乾隆, 乾坤 and 瞭望 stay. Simplified → Traditional has 15 more characters; one with several Traditional forms (后, 制) still needs a look. The added characters come from [OpenCC](https://github.com/BYVoid/OpenCC)
- Learned ranking: what you no longer use makes room. A choice counts half after 60 days, so a new project comes before one you opened 100 times half a year ago after about 7 openings instead of 54. Results you haven't used for long move down a little right after updating, and back up when you use them again; the same typed text still finds what you picked for it
- Screen readers (NVDA, Narrator...) can read the search results: the selected result is read after typing and when moving with the arrow keys. Tested with NVDA, not with Narrator
- The panel below Open / Save dialogs shows sooner: about 40 ms after a new dialog opens instead of 235 ms, and when you go back to a dialog after about 40 ms instead of 70 to 95 (measured on Windows CI). It also goes away sooner with its dialog
- Calculator: results have up to 10 decimal places, without trailing zeros (`1.21222/1.211111` showed `1`, now `1.0009156882`). Preferences → Calculator → "Decimal places" sets 0 to 15, also for units and currencies (#1005)
- The result under the mouse pointer is lit up lightly, so you see what a click opens. The selected result, the one `Enter` runs, isn't changed by the mouse (#1007)
- Window switching: the window in use comes last among the open ones in the `w ` list, so `Enter` goes to the one you used before. It was the first one, and `Enter` did nothing (#1154)
- Preferences → Hotkeys → Other hotkeys also lists the features that have no hotkey yet, as "None", so you see what can have one. Double-click a row to go to the page and tab where it is set (#1153)
- Preferences → Scripts: when you choose the parent folder or a subfolder of the Scripts folder, hotkeys that run scripts keep working, as long as the new folder has the same file (#1157)
- Checking for updates: the message has a heading that says the result at a glance, in the font and language of ALTRun's own windows, so Chinese is sharp on an English Windows too. A version released a moment ago is found more reliably, and `update test` also checks the scripts from the script library
- [Script library](https://zhugecaomao.github.io/ALTRun/#scripts): the **OCR** script copies the text about 0.1 seconds after you choose the area, instead of 0.6 (over 3 seconds the first time): it asks Windows directly, without PowerShell or a temporary picture. Several lines of Chinese text stay separate lines. Online recognition is unchanged
- [Script library](https://zhugecaomao.github.io/ALTRun/#scripts): **Quick Note** opens the notes file when you type `note` and press `Enter` twice, or press the script's hotkey with nothing selected. It creates the file when there is none (#1156)
- The clipboard history is saved once the search window is closed, so saving no longer holds up typing
- Theme files can write colors as `#RRGGBB` too; the `#` stopped the search window from opening before
- Preferences: the list on the left has Screenshots, Folder Sync and Quick Switch in one group
- Preferences → Quick Switch names the common programs that "Windows Open / Save" covers: Microsoft Office, Notepad, Paint, Edge, Chrome, Firefox, AutoCAD, AutoCAD LT, VS Code, Notepad++, LibreOffice. They worked before too; the Wiki has a section on AutoCAD now, and says that `F12` opens the standard dialog in Office
- Recording a hotkey: a small window below the box says what to press, and in red when a key needs `Ctrl`, `Alt` or `Win`. A click on an empty part of the window ends the recording and keeps the old hotkey; before, it went on catching keys
- Windows 11's new Notepad: snippets, the clipboard history and other pasted text go straight into the text, so letters no longer come out wrong or repeated now and then (#572)
- The folder panel of Open / Save dialogs lists all tabs of Arke's windows, the ones shown now first (#1121)
- The helper for administrator windows: its scheduled task names the user by SID, so it can be created also when Windows can't look up the user's name; when it fails, the message says whether the confirmation was cancelled or Windows refused it, with the code, which "Report a Problem" includes too (#1121)
- The `CHANGELOG.md` in the download has only the last two releases and links to the whole file, so the download no longer grows with it
- Dialogs opened in Preferences come up in the middle of its window, not always in the middle of the primary screen. With several screens, Preferences and the dialogs opened from the search window come up on the search window's screen, and Preferences opened from the tray icon on the one with the mouse pointer
- "Command added" and "Content type added" are shown as ALTRun's own short notice instead of a Windows notification
- Preferences → Advanced has one button for reporting, "Report a Problem..."; the link at the top is gone
- "Report a Problem" also has what went wrong with screenshots and recordings, and the debug log their steps: never a window's title, a file's name or the text that was read. The debug log has fewer lines about windows that don't matter
- When the clipboard history or the learned ranking can't be saved (disk full, folder read-only, file kept open by another program), ALTRun keeps trying, and a notification says which one after a minute. Nothing is lost once saving works again. Before, only the debug log had it
- Preferences → Date Stamp: the examples follow the date format and the separator you choose

### Fixes
- ALTRun could hang when pages were switched quickly in Preferences, for example by holding `↓` in the page list: the list was asked to paint while it was painting. The other lists of Preferences and the dialog panel are protected in the same way
- Preferences: changes saved elsewhere while it was open were undone by OK / Apply, such as a snippet, command or web search edited in the results, a favorite folder or a hidden program. Both sides' changes are kept now; for an item changed on both, the one in Preferences counts
- Saving with a full disk reported success but replaced the good file with a cut-off one: `ALTRun.json`, the clipboard history, the learned ranking and the usage counts. The size is checked before the old file is replaced
- The learned ranking, search history and usage counts could be wiped when another program (a sync or antivirus program) held their files while ALTRun started
- ALTRun stopped with a File Explorer window that didn't respond (a network drive that is gone...), or an Open / Save dialog busy with a huge folder or slow disk. It goes on now, and fills in the file name once the dialog answers again (waiting up to 10 seconds). The same goes for switching to a minimized window that doesn't respond, the date hotkey, and jumps in the extract windows of 7-Zip and WinRAR
- `Enter` right after typing could run the result for the text before: in the search window, in the dialog panel and in Type to Search. With scripts that list live results, `timer 10m meeting` could set a reminder without its text (#1016). In the dialog panel and Type to Search, a row chosen with the arrow keys right after typing no longer jumps back to the first one
- A click on a result sometimes did nothing and had to be repeated, most often in the dialog panel
- Pasting a snippet or clipboard item: when the window you came from was gone or didn't respond, the text went into whatever window was in front. It is copied now, with a note to press `Ctrl+V`
- Clipboard history: a password marked "keep out of clipboard history" by its program could still be recorded when the clipboard was busy at that moment
- Quick Switch works in QQ's Send File dialogs; in WeCom and QQ the folder no longer ends up in the file name box now and then, and when the dialog stays where it was, ALTRun presses Enter once more (#1010)
- Everything searches: the 82nd search after each start always found nothing, after waiting half a second
- `recent` wasn't always newest first: folders and files often opened from ALTRun came before newer ones. Now `recent ` goes strictly by time, and `recent word` by how well the name matches, then by time
- Date Stamp with Excel added by hand to "End of the text": pressing the hotkey while no cell was edited replaced the cell with the date. In Windows 11's Notepad the date could come out as a row of the same digit
- One-click updates where only a proxy script gets out to the Internet: the last way to download stopped ALTRun until it was done, with no time limit. It runs in the background now, can be cancelled and ends after 5 minutes
- "Find URL..." and "Download Site Icon" stopped ALTRun for up to 26 seconds when the website was slow. They run in the background now
- Files on a server that is offline: listing the clipboard history and opening the actions panel waited for the network, up to about 20 seconds
- Text copied from a browser lost its line breaks when pasted into a multi-line box, such as a snippet's text, and got blank lines once saved. Blank lines saved earlier must be deleted by hand
- Preferences: a value written in `ALTRun.json` that a drop-down list doesn't have (a date separator `.`) became the list's first one when saved; it is now shown and kept. A theme whose file isn't there for the moment is kept too
- Preferences on a low screen, such as 1920 x 1080 at 150 %: part of the title bar was cut off
- Preferences → Scripts: when script files were added or deleted while the page was open, a row could open or run another script
- Built-in search engines: a URL changed from `{query|clipboard}` to `{query}` was changed back at the next start
- Data folder at the root of a drive (`D:\`): moving it away copied the whole drive, and choosing a root could put the data into ALTRun's own folder
- Built-in file and application index of a whole drive: new files in the root were only found after the next scheduled rebuild
- `Esc` while dragging a file out could close the search window but still copy the file on release
- Deleting a custom command in the results (`Ctrl+Del`) whose hotkey was also one of ALTRun's own, such as the clipboard history's: ALTRun's stopped working too until a restart
- After opening ALTRun with `Alt+Space`, the next double-tap of the left `Alt` sometimes needed one more tap
- Quick Switch: a folder opened in a new Explorer window while the dialog was open: the first switch back to the dialog didn't jump to it, only the second
- Quick Switch: the panel sometimes didn't follow a dialog being dragged; an error in its window watching could open one error window after another; and an error message could show after choosing a search result (#1010)
- Quick Switch: now and then, a dialog that sets its title a moment after it opens got no folder panel and no automatic jump
- The search window hides on losing the focus again, also after one of its menus failed to show
- Temporary files left by an interrupted save (`Knowledge.json.….tmp`) are cleaned up, soon after ALTRun starts and then every hour
- An update failed, and `ALTRun.exe.old` stayed in the program folder, while a script started by an earlier version of ALTRun was still running in the background
- Windows' `schtasks` and `cmd` (for the administrator helper) and PowerShell (for `.ps1` scripts) are started by their full paths
- Leaving a hotkey box right after clicking it sometimes didn't end the recording: keys were still caught and ALTRun's hotkeys stayed off
- Preferences → Web Search: several addresses of one search ran together in the list; there is a ` | ` between them now
- Preferences: the description of the status bar named keys it doesn't show, and the one of "Confirm system actions" left out Hibernate, which asks too
- `&` was missing in short notices, large type, the Folder Sync window, the path in the Type to Search panel and some paths and names in Preferences, for example after copying `R&D`
- Preferences → Hotkeys and Content Types: at 150% display scale the "Add Examples" button was too wide and reached the filter box
- The panel below Open / Save dialogs: when nothing is found, the row "the built-in index covers only..." opened a page without that list of folders. It opens Preferences → Search Sources now

---

### 中文说明

**内置截图, 搜索并执行任何传统程序的菜单, 在打开文件的对话框下面直接选文件**: 按 `PrintScreen` 截取区域、窗口或整个屏幕, 在上面标注, 然后复制、保存或贴在其他窗口前面. 长截图、录屏 (MP4 / GIF) 和识别图片里的文字也有, 都在本机完成. 输入 `m ` 列出刚才那个程序的菜单栏, `Enter` 执行. 打开对话框下面的面板现在也能搜文件, 选中后自动填好文件名, 并在对话框列表里选中它; 对话框跳转也支持 WPS Office, PDF-XChange Editor, GIMP 和 Blender, 还支持文件管理器 XYplorer; 点一下 **检测...** 按钮就能把程序加进窗口列表. 偏好设置每一页都重新排版: 名称在左边, 其他内容从同一条线开始, 说明就在设置下面, 内容多的页分成标签, 功能支持哪些程序列成带勾选框的表. 日常使用更快更准: 输入完马上按回车, 不再执行上一次的结果; 单击结果不再偶尔没反应; 对话框打开后约 40 毫秒就出现面板, 以前约 235 毫秒; 不再用的项目会慢慢让位; 打开已经开着的文件夹会直接切换过去. 资源管理器窗口或文件对话框没有响应时, ALTRun 照常工作. 数据更安全: 偏好设置开着时在别处保存的改动不再被改回去; 磁盘写满, 或同步软件占着文件时, 也不会再丢设置和学到的排名. 粘贴时原来的窗口已经关了, 文字不会再进到别的窗口; 程序标明不要记录的密码, 不会再偶尔被剪贴板历史记下. 自定义命令可以带多个参数, 脚本可以放在子文件夹里, 窗口切换列出资源管理器的每个标签页, `recent` 可以列出 Total Commander 里离开的文件夹, 一键加日期支持记事本和 Excel, 窗口可以先隐藏再找回来. 脚本库新增计时提醒和取色器.

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 2027.01.01 只发布了不到一小时就撤回了. 这一版的程序和它一样, 只是 `ALTRun.exe` 的文件属性里加上了发布者 zhugecaomao. 已经装了 2027.01.01 的, 照常升级就可以
- `PrintScreen` 现在会打开 ALTRun 的截图. 想继续用 Windows 或其他程序的截图, 在 偏好设置 → 截图录屏 清空 "热键". 你的自定义命令或自定义热键已经用了这个键的, 仍归它们用
- 已有的设置保持不变. 有三个新的默认值只对新安装生效, 想用的话自己改一下:
  - 偏好设置 → 对话框面板 → "搜索框搜索" 选 **自动** (打开文件的对话框里也搜文件, 其他对话框只搜文件夹)
  - 偏好设置 → 对话框跳转 → "不生效的窗口" → **高级...**: 删掉 `ahk_exe TOTALCMD64.exe` 这一行, Total Commander 自己的打开对话框下面也会出现面板
  - 偏好设置 → 一键加日期: 勾选 **记事本** 和 **Excel, WPS 表格**, 在这些程序里也能用 `Ctrl+D` 加日期
- 对已经在资源管理器里开着的文件夹按 `Enter`, 现在会切换到那个窗口或标签页. 想和以前一样每次开新窗口: 偏好设置 → 通用 → 语言和程序, 取消勾选 "切换到已经打开的文件夹"
- 计算器结果现在最多保留 10 位小数, 以前是 2 位; 想改回去: 偏好设置 → 计算器 → "小数位数"
- 从脚本库保存过 **Menu Commands** 的, 把脚本文件夹里的 `Menu Commands.ahk` 删掉: 它已经内置, 就是 "菜单搜索"
- 名字以 `_` 或 `.` 开头的脚本不再能从 ALTRun 里运行, 它的热键也不起作用: 有在用的话改一下文件名
- 从 2026.10.20 之前的版本直接升级时, 自带搜索网站的网址不再自动改. 想在只输入关键字时搜剪贴板里的文字, 把 `{query}` 改成 `{query|clipboard}`

#### 新增
- **截图** (`PrintScreen`, 或输入 `ss ` 列出全部命令): 画面会定住, 打开着的菜单也能截到. 拖动选区域 (放大镜显示准确的像素和颜色, 按 `C` 复制颜色; 可以设成吸附到窗口边缘), 单击选窗口, 手画任意形状 (按 `F`, 放大镜下面写着这个键), 截整个屏幕或再截一次上次的区域, 也可以延时. 选好后可以调整边框并标注. `Enter` 复制, `Ctrl+S` 存成 PNG、JPG 或 BMP, `F` 或鼠标中键贴在其他窗口前面 (中键也可以设成保存或识别文字) (#1158). 松开鼠标时按住 `Ctrl` 就马上复制, 不进入标注. 不上传任何内容. 详见 Wiki [截图](https://github.com/zhugecaomao/ALTRun/wiki/Screenshots-zh)
- 截图标注: 方框、椭圆、云线、直线、箭头 (四种样式)、画笔、荧光笔、文字、序号、马赛克和模糊 (有三档大小), 还有聚光灯: 圈出重点 (矩形或椭圆), 其余部分变暗, 暗的程度可以调. 图形的边框和填充各有自己的颜色和不透明度, 除马赛克和模糊外其他标注也能半透明, 线条可以是虚线, 文字可以选字体和四种样式 (只有文字、描边、色块、边框), 选过的都会记住. 标注画完马上可以移动和改大小, 不用放下工具: 鼠标靠近边框变成四向箭头, 拖动就是移动; 按住 `Ctrl` 则从边框上开始画新的. 没有选工具时单击一个标注, 可以再改颜色和粗细. 每一步都能撤销
- 贴图: 截图, 或剪贴板里的图片、文字、颜色, 一直显示在其他窗口前面. 拖动移动, 滚轮改大小, `Ctrl`+滚轮改透明度, 可以旋转、翻转, 也可以让鼠标穿过它操作下面的窗口
- 长截图 (页面或列表自动滚动并拼成一张), 把区域或整个屏幕录成 MP4 (默认每秒 30 帧, 带电脑播放的声音, 中途插拔耳机也接着录, 不录麦克风) 或 GIF (录屏时可以照常截图; 点停止按钮或再运行一次同样的命令就结束, 锁屏不会中断它. 录整个屏幕时, 工具条默认不录进视频, 开始前会提示怎么停止; 通过远程桌面操作时可以设成一直显示), 用 Windows 自带的识别读出区域里的文字, 不联网. 每个命令都可以单独设热键 (偏好设置 → 自定义热键)
- 偏好设置 → 截图录屏, 分四个标签: 保存位置 (图片文件夹, OneDrive, 可以每台电脑一个文件夹, 或其他文件夹), 文件名格式 (例如 `{yyyy-MM-dd} {window}`, 边输入边显示例子), 图片格式, 边框的颜色和粗细, 单击截取什么. 名称说不清的设置, 下面有一行灰字说明. 默认关的有: 每次截图都自动保存, 保存后在文件夹里显示 (用你的文件管理器), 保存后复制文件, 复制后粘贴到原来的窗口, 复制后同时贴图, 图片加边框, 自动用灰色块遮住邮箱和电话
- **菜单搜索** (`m`): 把刚才那个程序的菜单栏变成可搜索的列表. `m ` 列出全部命令, 输入名称的一部分过滤 (菜单名、快捷键、拼音首字母也可以), `Enter` 在那个程序里执行, 和在菜单里点一样. 每行显示命令的位置和快捷键, 打勾的标 ✓, 灰色的列出但不执行. 适用于有标准菜单栏的程序 (Notepad4, SumatraPDF, 7-Zip, Total Commander 等); 功能区、浏览器和自己画菜单的程序读不到. 偏好设置 → 功能 里可以关掉或换关键字. 详见 Wiki [菜单搜索](https://github.com/zhugecaomao/ALTRun/wiki/Menu-Search-zh)
- 对话框面板, 在打开文件的对话框里选文件: 对话框进入它的文件夹, 填好文件名, 并在列表里选中这个文件, 再按 `Enter` 或点 "打开" 就行. ALTRun 不替你按 "打开". 有同名文件分不清时列表里不选, 文件名框照常有用. 另存为和选文件夹的对话框只跳到文件夹, 要保存的文件名不变. "搜索框搜索" 新增 **自动**: 打开文件的对话框里也搜文件, 其他对话框只搜文件夹 (#1010)
- 对话框跳转支持 WPS Office 国际版和国内版: 文字、表格、演示的打开和另存为里, 文件夹面板、`Ctrl+G`、自动跳转都能用. 默认打开: 偏好设置 → 对话框跳转 → 支持的对话框 → "WPS Office"
- 对话框跳转支持 GIMP 的打开、保存、导出对话框. 保存时把文件夹写在文件名前面, 不会替你存盘. 默认打开: 偏好设置 → 对话框跳转 → 支持的对话框 → "GIMP"
- 对话框跳转支持 PDF-XChange Editor 自己画的打开和另存为对话框 (在它的偏好设置里取消了 "Use system dialog boxes to open/save files and select folders" 时用的那种). 要保存的文件名不变, 不会替你存盘. 默认打开: 偏好设置 → 对话框跳转 → 支持的对话框 → "PDF-XChange Editor"
- 对话框跳转支持 Blender 的文件窗口 (打开, 另存为, 导入, 导出等). 文件名不变, 不会替你打开或存盘. 跳转时鼠标会移到窗口里再移回来, 因为 Blender 的快捷键只在鼠标所在的窗口有效. 默认打开: 偏好设置 → 对话框跳转 → 支持的对话框 → "Blender"
- 支持文件管理器 [XYplorer](https://www.xyplorer.com/): `Ctrl+G` 和自动跳转去它当前的文件夹, 对话框面板列出它的两个窗格, "在此处打开终端", "搜索当前文件夹", 复制 / 移动到当前文件夹也能用. "文件管理器" 设成 XYplorer 后, `Ctrl+Enter` 会在里面选中文件. XYplorer 里不用做任何设置. 详见 Wiki [文件管理器](https://github.com/zhugecaomao/ALTRun/wiki/File-Managers-zh#xyplorer)
- 自定义命令可以带多个参数: 目标或参数里写 `{query1}`, `{query2}` ... 最多 `{query9}`, 再输入 "关键字 词1 词2 ...". 最大的编号拿走剩下的文字, 带空格的词用双引号括起来, `{query2|en}` 可以给默认值. 例如 `https://translate.google.com/?sl={query1}&tl={query2|en}&text={query3}`, 关键字 `tr`: `tr fr de bonjour tout le monde`
- 窗口列表的 **检测...** 按钮: 点它再点那个窗口 (或者从按钮拖到窗口上), 程序就加进列表, 不用写规则, 也不用开 Window Spy. 窗口不用加或者加了也没用时, 会说明原因. 用在 偏好设置 → 对话框跳转 (支持的对话框、"不生效的窗口"、"不自动跳转的对话框")、一键加日期、文字片段 ("不展开的窗口")、剪贴板历史 ("不记录的程序"), 以及热键的 "生效范围". 在这些页的表里, 自己加的程序是带勾选框的一行: 暂时不想用就取消勾选, 不用删掉. **高级...** 打开列表自己写规则; 里面有一个查找工具, 拖到窗口上就能添加它的 `ahk_exe`、`ahk_class` 或标题, 拖动时 ALTRun 自己的窗口变透明
- 一键加日期 (`Ctrl+D`) 支持更多程序: Windows 记事本, Notepad++, Excel 和 WPS 表格, 还有 [Arke](https://github.com/Koimsurai/Arke) 0.15 及以上的改名框 (#938). 偏好设置 → 一键加日期 把支持的程序列成两个表 (文件名, 文字末尾), 每行一个勾选框, 写明什么时候起作用或者日期加在哪里; 其它程序用 **检测...** 添加
  - Excel 和 WPS 表格: 只在正在编辑单元格时加日期, 加在光标处. 只是选中单元格时, `Ctrl+D` 仍然是向下填充
  - Windows 11 的记事本: `Ctrl+D` 本来是它的 "重写" (AI), 右键菜单和工具栏里仍然有
  - Notepad++ 默认不勾, 因为它的 `Ctrl+D` 是复制当前行
- **窗口信息** (输入 `窗口信息`): 显示刚才那个窗口的标题、窗口类、程序、路径、进程 ID、句柄、位置和大小, 每一项都能复制. 把查找工具拖到别的窗口上就换成那个窗口, 还显示鼠标下的控件
- 窗口切换 (`w`) 列出资源管理器的每个标签页和它的文件夹, `Enter` 直接切到那个标签页. 窗口的操作面板 (`→`) 多了几项: 窗口信息, 复制 `ahk_exe` / `ahk_class`、标题或程序路径, 在文件管理器中显示程序
- **切换窗口** 命令: 不管关键字是什么, 直接打开窗口列表, 可以单独设热键 (偏好设置 → 自定义热键, 默认没有). 打开后直接按 `Enter`, 就切到上一个用过的窗口 (#1154)
- 打开已经在资源管理器里开着的文件夹时, 直接切换到它的窗口和标签页, 不再开第二个窗口; 对文件按 `Ctrl+Enter` 会在那里选中它. 正在用的标签页不会换成别的文件夹. 默认开启: 偏好设置 → 通用 → 语言和程序 → "切换到已经打开的文件夹"
- 隐藏窗口, 需要时再找回来: "隐藏窗口" (系统命令, 可以设热键; 窗口的操作面板里也有). `w ` 把隐藏的窗口列在最后, 标题后写 "(已隐藏)", 图标带角标, `Enter` 重新显示; "显示所有隐藏的窗口" 一次全部显示. "已隐藏的窗口" (或 `w 隐藏`) 只列隐藏的. 退出 ALTRun 时自动全部显示, 被强行结束的话下次启动时显示. 隐藏不了的窗口 (例如以管理员身份运行的程序) 会提示原因. 不在任务栏上的浮动窗口也能隐藏, 例如 ALTRun 自己的贴图和 PixPin 的贴图; 名单里加上隐藏的时间和窗口大小, 方便区分. 隐藏后的提示可以关掉 (偏好设置 → 功能 → 终端和系统 → "隐藏窗口后提示") (#1071)
- `recent` 可以列出 Total Commander 里离开的文件夹, 和 Windows 最近使用的项目按时间合并 (偏好设置 → 文件搜索 → "包括 Total Commander 里离开的文件夹", 默认关; 文件管理器要设为 Total Commander). 对话框面板的最近文件夹里也有. 两个来源可以分别关掉
- 脚本可以放在子文件夹里: 偏好设置 → 脚本 勾选 "包括子文件夹" (默认不勾), 最多往下三层. `Lib`, `node_modules`, `venv` 和以 `.` 或 `_` 开头的文件夹会跳过. 脚本列表多了 "文件夹" 一列和过滤框 (#975)
- 名字以 `_` 或 `.` 开头的脚本文件不再列出: 几个脚本共用的文件, 或只靠双击运行的脚本可以这样命名 (#1035)
- 偏好设置 → 内容类型 → "直接打开" 热键 (默认不设): 选中文件后按下, 直接用它的类型设定的命令打开, 不弹操作面板 (#956)
- 偏好设置 → 搜索窗口 → "回车切换到已在运行的程序" (默认关): 程序已经有窗口时, `Enter` 切换过去, `Shift+Enter` 再开一个
- 单按 `Win` 键打开 ALTRun: 在 ALTRun.json 的 General 里设 `"SingleTap": "Win"` (或 `LWin` / `RWin`). 之后单按不再打开开始菜单; 按住一会儿再松开, 或按 `Ctrl+Esc` 照样打开, `Win` 组合键不受影响 (#943)
- [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 新增 **Timer** (`timer`): 计时提醒. `timer 25m`, `timer 1h30m 煮饭`, `timer 15:30 交图`. 到时弹出带提示音的小窗口, 不抢键盘; `timer ` 列出正在计时的提醒. ALTRun 退出后继续有效, Windows 重启后就没有了. 不联网
- [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 新增 **Color Picker** (`color`): 取色器. 鼠标旁边出现放大镜, 单击复制 HEX. `color #FF8800` 换算成 HEX、RGB、HSL、AutoHotkey 和 COLORREF. 不联网
- 剪贴板历史可以自动删除旧条目: 偏好设置 → 剪贴板历史 → 保留和保存 → "自动删除" 填天数, 这么多天没有再复制或粘贴过的条目自动删除, 存的图片也一起删; 置顶的一直保留. 默认 0, 不删除

#### 改进
- 偏好设置: 每一页都重新排版, 每个设置占一行, 文字写得更清楚, 内容多的页分成标签. 设置一个没少, 已保存的内容不变. 在偏好设置里搜索时, 会自动打开设置所在的标签
  - 名称在左边, 输入框、下拉框、勾选框、按钮和说明从同一条线开始. 依赖另一个设置的就在它下面, 不起作用时变灰
  - 通用、文件搜索、搜索窗口、外观和计算器各两个标签; 功能、文字片段、脚本和剪贴板历史各三个
  - 对话框跳转: 支持的对话框放在一个表里, 每行一个勾选框, 写明适用范围, 鼠标停在一行上显示更多说明
  - 剪贴板历史和文字片段: "不记录的程序" 和 "不展开的窗口" 也是表, 每个程序一个勾选框, 默认的密码管理器和远程桌面各占一行
  - 计算器: 保护层, 最大间距, 钢筋代号, 钢筋直径各占一行, 各有自己的说明
  - 功能: 每个功能占一行, 写明是做什么的
  - 脚本: 列表从 5 行加高到 15 行左右, 新增 **编辑**, **运行**, **更多** 按钮 (以前只能双击或右键); "自己写脚本" 把脚本开头的注释一行一项讲清楚
  - 文字片段: 列表从 6 行加高到 20 行左右. "等待 (毫秒)" 改名 "还原剪贴板", 写明什么时候要加大
  - 外观: 一次能看到三行多主题, 并写明怎么制作和导入自己的主题
  - 打字即搜面板菜单里的 "打字即搜设置..." 直接打开文件搜索的第二个标签
- 剪贴板文字, 繁体转简体: 以前约 290 个常用字不转 (後 於 臺 復 複 製 係 隻 鬆 等), 现在都转, `請於週五前發送` 变成 `请于周五前发送`; "看著"、"隨著" 里的 著 转成 着, "著名"、"著作" 不变, "乾隆"、"乾坤"、"瞭望" 也保持原样. 简体转繁体补上 15 个字; 一个简体字对应几个繁体字的 (后, 制) 仍要自己看一遍. 补的字来自 [OpenCC](https://github.com/BYVoid/OpenCC)
- 学习排序: 不再用的项目会慢慢让位. 每次选择过 60 天只算一半, 半年没用、以前打开过 100 次的旧项目, 新项目打开 7 次左右就会排到它前面, 以前要 54 次. 更新后很久没用的项目会马上靠后一些, 重新用起来又会靠前; 输入同样的文字, 还是容易找到以前选过的那一项
- 读屏软件 (NVDA、讲述人等) 能读出搜索结果: 打字后和用方向键选择时会读选中的结果. 用 NVDA 测过, 讲述人没有测过
- 打开 / 保存对话框下面的面板出现得更快: 新对话框打开后约 40 毫秒, 以前约 235 毫秒; 切回对话框时也是约 40 毫秒, 以前 70 到 95 毫秒 (Windows CI 实测). 对话框关掉时, 面板也消失得更快
- 计算器: 结果最多保留 10 位小数, 末尾的 0 不显示 (`1.21222/1.211111` 以前显示 `1`, 现在是 `1.0009156882`). 偏好设置 → 计算器 → "小数位数" 可以设 0 到 15, 单位和汇率换算也用它 (#1005)
- 鼠标指针所在的结果浅色高亮, 看得出单击会打开哪一项. 选中项 (按 `Enter` 执行的那项) 不会被鼠标改掉 (#1007)
- 窗口切换: `w ` 列出的窗口里, 正在用的那个排到打开的窗口最后, 直接按 `Enter` 就切到上一个用过的窗口. 以前它在第一个, 按 `Enter` 等于没有切换 (#1154)
- 偏好设置 → 自定义热键 → 其他热键: 还没有设热键的功能也列出来, 显示 "未设置", 看得到还有哪些可以设. 双击一行, 跳到设置它的页面和标签 (#1153)
- 偏好设置 → 脚本: 把脚本文件夹换成它的上一层或子文件夹后, 运行脚本的热键继续有效, 只要新文件夹里有同一个文件 (#1157)
- 检查更新: 提示窗口有了标题, 一眼看到结果, 并用 ALTRun 自己的字体和语言, 英文 Windows 上中文也清晰. 刚发布的版本更容易检测到, `update test` 也会检查脚本库的脚本
- [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 的 **OCR** 脚本: 框选后约 0.1 秒就复制好文字, 以前约 0.6 秒 (第一次运行要 3 秒多): 直接调用 Windows 的识别, 不再启动 PowerShell, 也不存临时图片. 中文的多行文字保留换行. 在线识别不变
- [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 的 **Quick Note** 脚本: 输入 `note` 后按两次 `Enter`, 或没有选中文字时按这个脚本的热键, 打开笔记文件; 还没有时先建一个 (#1156)
- 剪贴板历史等搜索窗口关上后再保存, 不会正好在打字时卡一下
- 主题文件里的颜色也可以写成 `#RRGGBB`; 以前带 `#` 时搜索窗口打不开
- 偏好设置: 左边的列表里, 截图、文件夹同步和对话框跳转放在同一组
- 偏好设置 → 对话框跳转写明 "Windows 打开 / 保存" 管哪些常用的程序: Microsoft Office, 记事本, 画图, Edge, Chrome, Firefox, AutoCAD, AutoCAD LT, VS Code, Notepad++, LibreOffice. 以前也能用, 现在看得到了. Wiki 新增 AutoCAD 一节, 并写明在 Office 里按 `F12` 打开标准对话框
- 录制热键: 框下面的小窗口写明可以按什么, 按的键要加上 `Ctrl`、`Alt` 或 `Win` 时用红字提醒. 点一下窗口的空白处就结束录制, 保留原来的热键; 以前会继续录按键
- Windows 11 新版记事本: 片段, 剪贴板历史和其它粘贴的文字直接放进正文, 不会再偶尔打错或重复 (#572)
- 打开 / 保存对话框的文件夹面板列出 Arke 每个窗口的全部标签页, 正在显示的在前 (#1121)
- 管理员窗口的小助手: 计划任务用 Windows 的用户编号 (SID), 用户名认不出来时也能创建; 没成功时提示写明是取消了确认, 还是 Windows 没建成 (附代码, "报告问题" 里也有) (#1121)
- 下载包里的 `CHANGELOG.md` 只留最近两个正式版, 末尾链接到完整的文件, 下载包不再随着它越来越大
- 偏好设置里打开的编辑窗口出现在偏好设置窗口的中间, 以前总在主屏幕的中间. 有几块屏幕时, 从搜索窗口打开的偏好设置和编辑窗口出现在搜索窗口所在的屏幕上, 从托盘图标打开的偏好设置出现在鼠标所在的屏幕上
- 添加命令或内容类型后, 用 ALTRun 自己的短提示, 不再用 Windows 通知
- 偏好设置 → 高级: 报告问题只留 "报告问题..." 按钮, 去掉顶部的链接
- "报告问题" 里也有截图和录屏出的错, 调试日志里有它们的步骤: 不含窗口标题、文件名和识别出的文字. 调试日志里无关窗口的记录少了很多
- 剪贴板历史或学习排序存不进去时 (磁盘满了, 文件夹只读, 文件被别的程序占用), ALTRun 会继续重试, 过一分钟用通知说明是哪一个; 能存了以后内容都在. 以前只写进调试日志
- 偏好设置 → 一键加日期: 例子跟着你选的日期格式和分隔符变化

#### 修复
- 在偏好设置里快速换页时 (例如在左侧列表按住 `↓`), ALTRun 可能卡死: 列表正在画的时候又被要求重画. 偏好设置里的其他列表和对话框面板也一起防住
- 偏好设置开着时在别处保存的改动, 点 "确定" / "应用" 后会被改回去, 例如在搜索结果里编辑的片段、命令、网页搜索, 收藏的文件夹, 隐藏的程序. 现在两边的改动都保留; 同一条两边都改了时, 用偏好设置里的
- 磁盘写满时保存会报告成功, 实际用只写了一半的文件盖掉了好的: `ALTRun.json`, 剪贴板历史, 学到的排名, 使用统计. 现在先核对大小再替换
- 启动时如果同步或杀毒软件正占着文件, 学到的排名、搜索历史和使用统计可能被清空
- 资源管理器窗口没有响应 (例如网络驱动器断开了), 或打开 / 保存对话框正在读很大的文件夹、很慢的磁盘时, ALTRun 会跟着停住. 现在照常工作, 等对话框恢复后 (最多等 10 秒) 再填文件名. 切换到没有响应的最小化窗口, 按日期热键, 在 7-Zip / WinRAR 的解压窗口里跳转时也一样
- 输入完马上按 `Enter`, 有时执行的是上一次输入的结果: 搜索窗口、对话框面板、打字即搜都有. 用实时显示结果的脚本时, `timer 10m 开会` 建的提醒可能没有内容 (#1016). 在对话框面板和打字即搜里, 输入后马上用方向键选的那一行, 也不再跳回第一行
- 单击结果有时没有反应, 要再点一次, 对话框面板里最常见
- 粘贴文字片段或剪贴板历史时, 如果原来的窗口已经关了或没有响应, 文字会进到当时最前面的窗口. 现在改为复制, 并提示按 `Ctrl+V`
- 剪贴板历史: 程序标明 "不要加入剪贴板历史" 的密码, 如果当时剪贴板正忙, 仍可能被记录
- 对话框跳转支持 QQ 的发送文件对话框; 在企业微信和 QQ 里, 文件夹路径不再偶尔填进文件名框, 对话框没跳过去时会再按一次回车 (#1010)
- 用 Everything 搜索: 每次启动后的第 82 次搜索必定没有结果, 还要等半秒
- `recent` 没有严格按时间排: 经常从 ALTRun 打开的文件夹和文件会排到更新的前面. 现在 `recent ` 严格按时间, `recent 文字` 先看名字匹配程度, 一样时按时间
- 一键加日期: 自己把 Excel 加到 "文字末尾" 的列表里时, 没有编辑单元格就按热键, 日期会覆盖单元格; 在 Windows 11 新版记事本里, 日期可能变成一串相同的数字
- 只有代理脚本能上网时, 一键更新的最后一种下载方式会让 ALTRun 停住, 而且没有时限. 现在在后台下载, 可以取消, 5 分钟后停止
- "查找网址..." 和 "下载网站图标" 遇到很慢的网站时, ALTRun 最长会停住 26 秒. 现在在后台进行
- 服务器离线时, 列出剪贴板历史、打开操作面板会等网络, 最长约 20 秒
- 从浏览器复制的文字粘贴进多行框 (例如片段正文) 时换行不见了, 保存后又多出空行. 以前存下的空行要手动删
- 偏好设置: 在 `ALTRun.json` 里手写的值不在下拉列表里时 (例如日期分隔符 `.`), 保存后会变成列表的第一项; 现在照原样显示和保留. 主题文件暂时不在时, 也保留原来的主题
- 屏幕比较矮时 (例如 1920x1080, 缩放 150%), 偏好设置窗口的标题栏被切掉一截
- 偏好设置 → 脚本: 页面开着时增删脚本文件, 列表里的一行可能打开或运行另一个脚本
- 自带的搜索网站: 把网址里的 `{query|clipboard}` 改成 `{query}` 后, 下次启动又被改回去
- 数据文件夹在磁盘根目录 (`D:\`) 时, 换位置会复制整个盘; 选根目录时, 数据可能写进 ALTRun 自己的文件夹
- 内置索引包含整个磁盘时, 根目录里的新文件要等下次定时重建才能搜到
- 往外拖文件时按 `Esc`, 可能只关了搜索窗口, 松开鼠标文件仍被复制
- 在搜索结果里用 `Ctrl+Del` 删除自定义命令时, 如果它的热键和 ALTRun 自己的 (例如剪贴板历史) 相同, 自己的热键也会失效, 要重启才恢复
- 用 `Alt+Space` 打开 ALTRun 后, 下一次双击左 `Alt` 有时要多按一下
- 对话框跳转: 对话框开着时用资源管理器新开一个文件夹, 第一次切回对话框不会自动跳转, 第二次才会
- 对话框跳转: 拖动对话框时面板有时不跟着移动; 窗口监视出错时可能接连弹出错误窗口; 选中搜索结果后可能弹出错误提示 (#1010)
- 对话框跳转: 对话框刚打开, 标题晚一点才设置时, 偶尔没有文件夹面板, 也没有自动跳转
- 搜索窗口的菜单显示失败后, 窗口仍会在失去焦点时自动隐藏
- 保存被打断时留下的临时文件 (`Knowledge.json.….tmp`) 会自动清理: 启动后不久一次, 之后每小时一次
- 旧版本启动的脚本还在后台运行时, 更新会失败, 程序文件夹里的 `ALTRun.exe.old` 也删不掉
- 启动 Windows 的 `schtasks`、`cmd` (管理员小助手) 和 PowerShell (`.ps1` 脚本) 时使用完整路径
- 点了热键框又马上离开时, 偶尔没有真正结束录制: 按键仍被拦截, ALTRun 的热键也停用
- 偏好设置 → 网页搜索: 一个搜索有多个网址时, 列表里连在一起; 现在用 ` | ` 隔开
- 偏好设置: "显示状态栏" 的说明写了实际不显示的按键; "执行系统命令前确认" 的说明漏了休眠, 休眠前本来就会询问
- 短提示、大字显示、文件夹同步窗口、打字即搜面板的路径, 以及偏好设置里的一些路径和名称, 文字中的 `&` 显示不出来, 例如复制 `R&D` 后的提示
- 偏好设置 → 自定义热键、内容类型: 屏幕缩放 150% 时 "添加示例" 按钮太宽, 碰到右边的筛选框
- 对话框面板: 搜不到结果时, "内置索引只覆盖..." 那一行打开了没有这个文件夹列表的页面. 现在打开 偏好设置 → 搜索来源

## [2026.12.16]

### Summary

**A search box in Preferences, updates for library scripts, and a faster download mirror in mainland China**: type in the new box above the page list (or press `Ctrl+F`) to find any setting by its text, with each match marked on the page. Scripts from the script library can now check for and install their newer versions, never replacing a copy you changed. One-click updates download from a CNB mirror first, which is much faster in mainland China, and fall back to GitHub; when GitHub can't be reached at all, updates are checked on the mirror. Custom commands can have an icon of their own, and the web search editor can test a URL and find a website's search address by itself. Snippets get a hotkey and can be listed in clipboard history, the calculator writes amounts in Chinese uppercase (RMB), Everything searches can match the path, double-tap no longer pops up the search window in games, and ZSDesk is supported as a file manager.

VirusTotal: 0 / 69 ([report](https://www.virustotal.com/gui/file/f8b5aa61a0b65846fb76543d479463bd76c24316c78c787dba5097aca6c99fc5))

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`

### New
- Preferences: a search box above the page list (or press `Ctrl+F`) finds settings by the text shown on them: pages without a match are grayed out and the first page with a match is shown; each matching setting on the page is marked with a bar in the highlight color on its left. In the box `↓` `↑` move between the pages with matches, `Enter` jumps to the matching setting, `Esc` clears it; the gray hint in the box mentions `Ctrl+F`
- Script library updates: with the automatic update check (only when the Scripts folder has a script from the library), ALTRun reads the website's `scripts.json` and compares by file content: an unchanged older copy shows "Script updates available" in the empty search box, and `Enter` downloads it (GitHub, else the CNB mirror), checks its SHA256 and replaces it, keeping the old file as `.bak`; a copy you changed is only mentioned, never replaced; an update that connects to more websites asks first; these versions can be skipped. Preferences → Scripts shows the version and the newer one in the script's details, and the right-click menu has "Update to …"
- Download mirror in mainland China, CNB ([cnb.cool/altrun.ahk/ALTRun](https://cnb.cool/altrun.ahk/ALTRun/-/releases)): every release and test build has the same zip there; one-click updates download from CNB first, and switch to GitHub when it isn't done within 1 minute, fails, or the file doesn't match the SHA256 GitHub gives; the version and the SHA256 come from GitHub, and only when GitHub can't be reached at all (a time-out, an error, its hourly limit) are they read from the mirror (`release.json` next to the zip, not signed), which then serves the download and the release notes too; when neither can be reached, the message says so and lists both errors. README, the Wiki (Installation and upgrade, FAQ, Privacy and network access) and the website's downloads have the CNB link
- Custom commands can have their own icon: the icon button at the right end of the edit window's "Title" row shows the command's icon in results; its menu: Choose Icon File... (`.ico` / `.png` / `.exe` etc.; files in the Data folder are stored as relative paths) / Download Site Icon (URL commands; visits that website once, only when clicked, and saves `Data\Icons\<site>.png`) / Use Default Icon. It takes no new row. In the settings file it is an optional `"Icon"`; when the icon file is gone the default icon shows again. Import / export tables have an optional "Icon" column
- Web search editor: a **Test** button beside the URL opens the URL in the box with a search word (test at first; empty = only the keyword and a space), with the same browser and encoding as a real search, without saving; **Find URL...** below it asks for a website (e.g. stackoverflow.com) and finds its search address from the OpenSearch description or schema.org SearchAction the home page declares, filling in the URL (and the title when empty); when the site declares none it says how to find it by hand. The website is visited only when you click OK
- Snippets can have a hotkey: Preferences → Snippets → "Hotkey" opens the search window listing all snippets (none by default). Clipboard history can list snippets too: Preferences → Clipboard → "Also list matching snippets" (off by default); then `clip`, `clip xxx` and the clipboard hotkey's list show the matching snippets after the clipboard items (pinned items still first); `Enter` pastes the snippet, `F3` / `Ctrl+Del` edit or delete the snippet itself (#889)
- Calculator: amounts in Chinese uppercase (RMB). Type `123.22 大写` (or `大寫`) or `v123.22` (as in the input method's V mode) to see "壹佰贰拾叁元贰角贰分", `Enter` copies it; with "Add amount in Chinese uppercase (RMB)" checked in Preferences → Calculator (off by default), each calculation result has one more row with the amount (rounded to fen). Written the People's Bank of China way: zeros in the middle are written "零" (10001000 → 壹仟万零壹仟元整), an amount without fen ends in "整", and under 1 yuan has no "零元" (0.05 → 伍分); `¥` and thousands separators are allowed, at most 12 integer digits (#914)
- Preferences → Search Sources → Everything → "Match path" (off by default): file search mode words (starting with `Space` / `'` / a keyword such as `file`) also match the folders in the path, as Everything's "Match Path", without writing `\` or `path:`; name matches still come first. File results in normal search and searching while browsing a folder are not affected. "Match Path" checked in Everything's own window doesn't change ALTRun's queries; with this option on, the Everything window opened by `Ctrl+F` / "Search in Everything" also gets `-matchpath`, so its results match ALTRun's (Everything remembers it: its own "Match Path" then stays checked until unchecked in Everything); when the running Everything is a named 1.5 alpha instance (1.5a), `-instance` is added so no second Everything starts (#909)
- Double-tap ignored in games: while the program in front runs in exclusive full screen, or hides the pointer and holds the mouse (as games do while turning the view), double-tapping `Ctrl` / `Shift` / left `Alt` doesn't show the search window, so pressing `Ctrl` twice to crouch doesn't take the keyboard from the game or drop an exclusive full-screen game out of it; hotkeys still work. Preferences → General → "Ignore double-tap in games" (on by default)
- ZSDesk file manager support (#902, 0.3.6 or later): ALTRun reads the folder of the tab shown in each ZSDesk window (from the hidden window ZSDesk provides for Listary; no program is started and the clipboard isn't touched), so `Ctrl+G` quick switch, automatic jumps, the dialog folder panel, Open Terminal Here, Search Current Folder and copying / moving to the current folder all work; with the file manager set to ZSDesk.exe (no arguments), `Ctrl+Enter` opens the folder with `/select,`. With two panes, only the one shown is read
- Preferences lists: select several rows (`Ctrl` / `Shift` + click, `Ctrl+A` selects all rows shown) and delete them at once with the `Delete` key (also for one row), the Delete button or Delete in the right-click menu: one question listing how many and the first 10; on the Custom Commands page it also lists the hotkeys deleted with them. With several rows selected, Edit, Duplicate... and Move Up / Down do nothing (#907)
- Preferences → Advanced → Troubleshooting: **Changed Settings...** lists the settings in ALTRun.json that differ from the defaults (one line each, `setting: default → now`; lists only show how many items, `+` marks a key this version doesn't use). Report a Problem now includes the changed settings too: only their names, with values only for numbers and switches; text values (paths, commands) and list contents are not included
- Preferences → Search Window → Empty search box: "Clear..." beside "Show frequently used items" sets only the open counts back to zero, keeping recent and pinned items; "Clear..." beside "Show recently used items" still clears the frequently used items too (the counts are kept with the recent items), which its question now says
- Preferences → Snippets: "Duplicate..." in the right-click menu opens the edit window with a copy of the snippet, its name followed by an unused number (`Signature (2)`) and the keyword empty (of two snippets with the same keyword only one can auto-expand); it is added when you click OK (#907)
- [Script library](https://zhugecaomao.github.io/ALTRun/#scripts): new **File2Ahk** script (`file2ahk`): turns any file (an icon, a DLL...) into AutoHotkey v2 code, and running `Extract_<name>(path)` writes the file back, to carry files inside a script; type `file2ahk`, or select files and choose it in the action panel (`Ctrl+Alt+\`), or drop files on its window; the result can be saved as .ahk or copied. No network. The idea comes from Robert Eding's File2Ahk (AutoHotkey v1), rewritten. The Base64 is split into strings of 1000 lines (as one string, code made from a file over 1.5 MB made AutoHotkey overflow its stack while loading)

### Improvements
- Search window fonts: result rows use natural ClearType (letters spaced by the font's own widths, no longer squeezed to whole pixels, more even); on Windows 11 Segoe UI Variable (Text for result rows, Display for the search box); the search box uses a lighter weight (Semilight; Light for Chinese fonts). A font named in a theme is used as written
- Built-in themes: in every theme the title, description and matching characters (in normal and selected rows) have a contrast of at least 4.5:1 with the background (the WCAG standard for body text), changing only the lightness in 15 themes; Light's description color `808080` → `737373`; TokyoNight's matching characters use its yellow (told apart from titles with color blindness too); Classic's selected row is a darker blue; SolarizedLight's `Ctrl+N` hint in a selected row has the description's color (it was brighter than the description, contrast 2.74, now 4.5). `Ctrl+N` hints are still faint
- The text editor setting moved to Preferences → General → Programs ("Text editor"; it was "Edit with" on the Scripts page, and a value set there is moved over). It is now used to edit scripts (`F3`, double-click) and ALTRun.json (`F4`, "Edit ALTRun.json..."), and to open the ALTRun log, sync task logs and output scripts' output; ALTRun.json always opened in Notepad before. Without it, as before: editing uses the "Edit" program Windows has registered for the type (else Notepad), logs the type's default program (else Notepad). On the Scripts page, when a text editor is set and Windows' registered "Edit" for the type is another program, the right-click menu has "Edit with <program>" too (#908)
- Preferences list filter boxes match Chinese by pinyin, as the search window does: initials (`sjc` → 时间戳, also a part in the middle) or full pinyin (`shijian`); letters merely appearing in order don't count (#907)
- Preferences → File Search → File types → Edit...: clicking OK lists the lines that won't work (not `keyword = extensions`, no extensions, a keyword used twice, or a keyword that is a File / Folder / Recent keyword), and you can go back or save anyway; such lines just didn't work before, without a word
- Web search: Fallback searches is a checklist instead of a comma-separated box of Ids: all engines (by name) and "Search files", only the checked ones are shown, in the order set with Move Up / Move Down on the right; new engines go last, unchecked, and deleted ones drop out. The edit window has no Id row any more: a new engine gets an Id made from its keyword when you click OK (`gh` → `gh`, `gh2` when taken), an existing engine keeps its own (set one yourself in an import table's Id column or ALTRun.json); and it has the same icon button as custom commands at the right end of the "Title" row, which makes it shorter. Downloaded icons are named after the website (`Data\Icons\<site>.png`) and shared with custom commands; icons downloaded earlier still work. The settings file format is unchanged
- Clipboard history: the format files of formatted text (`Clipboard\*.fmt`) are kept to 100 MB in all, for the newest items; beyond that older items lose their formatting and paste as plain text, while pinned items keep it. The folder had no limit before (up to about 4 MB per item)
- Type to Search in File Explorer: the folder is read once when the panel opens, not again for every letter typed; a network folder (UNC, mapped drive) is first checked within a time limit, and when the server doesn't answer the panel shows no matches instead of waiting for Windows' network timeout. Typing in shared folders over a slow VPN is smoother
- Preferences layout: the box widths follow one rule: short boxes in pairs or groups 120, hotkey boxes 150, a drop-down as wide as its longest option, a lone small number box 70 (File Search, Clipboard, Search Sources, Calculator). Lists and long text are a summary with **Edit...** at the right edge (File Search → File types too). Buttons line up with the boxes above them (Clear History Now, Rebuild File Index); the Advanced page's buttons have one width in three columns from the left. Rebuild Index buttons on the right on the Apps and Search Sources pages; the Search Window page's Edit... / Clear... buttons on the right as on the Calculator page; the Web Search page in two sections; Appearance's "Window width" and "Visible results" on one row, as the hotkeys on the General page; the Calculator's beam values two per row; the data folder note keeps only the sync sentence (environment variables are explained in the Change Location dialog)
- Preferences → Features: a `...` button beside "Shell" to choose the program (as "File manager" on the General page)
- Edit windows: OK / Cancel line up on the right with the boxes; less empty space below the hotkey editor's "Action" description
- The action panel's Copy Path, Copy File, Cut File and the like use ALTRun's own copy / cut icons (they were blank page icons)
- Preferences → Custom Commands: a narrower "Status" column, giving the width to "Target"; More → "Validate Paths" is "Check Paths" again
- Preferences → Folder Sync: the log folder is shown as a full path (no longer a short name like `C:\Users\XXXX~1\...`)
- Debug log: the built-in file index no longer writes a line for every slow part of a scan (hundreds for a network folder), but one line when done: how many items, how long, how many were slow, and the longest. Wiki File Search → FAQ: for large shared folders on a server, use Everything's folder indexing, or only the subfolders needed in the built-in index
- README: Release and Downloads badges made by the website every day (no longer shields.io; the counts include the test builds), the other badges as SVG files in the repository, and the demo animation in the dark theme for GitHub's dark mode

### Fixes
- `Ctrl+F` and "Search in Everything" used Windows Search when Everything was portable or installed elsewhere: now they look in turn at the Location setting (a folder is enough too, and `Everything64.exe` is found), the Everything running now, the Everything last seen running (kept in Knowledge.json, so it works after a restart when it isn't running), the usual install folders (1.5a included) and Start menu / desktop shortcuts; looked up again after a few seconds, without restarting ALTRun. With Location empty, the program found is shown in gray. When ALTRun runs as administrator, only the Location setting and an Everything in Program Files, Windows or ALTRun's own folder are used, so another program can't get itself started with administrator rights (#909)
- Quick Switch: in 7-Zip's extract window, after picking a folder from the destination's drop-down history, `Ctrl+G` (or a click in the folder panel) showed the new folder in the box, but OK extracted to the one picked before; the drop-down's selection is now cleared before the path is filled in
- Quick Switch panel: when the dialog closed or went behind just while the panel was following its position and width (the panel closing with it), an error message sometimes appeared ("String has no method Move" in the log); the panel now stops following once it is closed (#922)
- Searching "Open ALTRun Log" and pressing `Ctrl+Enter` no longer opens the log again, but its folder with the log selected (also a row in the action panel); with no log yet it says to check "Write a debug log" in Preferences → Advanced, instead of doing nothing (#908)
- The "OK" button of the custom command, hotkey, sync task, pinned items and list edit windows follows the interface language (a Chinese interface showed "OK" in English beside a Chinese "Cancel")
- Custom commands with a target like `www.google.com` (no `https://`): "Download Site Icon" in the icon button's menu was grayed out; addresses starting with `www.` now download the icon as `https://` (the target itself is unchanged)
- Preferences → Keyboard: changing the Caps Lock mode no longer makes the text below overlap
- Preferences → Scripts: the script details below the list are always four lines high, so the text below doesn't move when a script with a longer description is selected; hover over it to read what doesn't fit
- Preferences → Features: the Shell box's text no longer shows as selected (blue) when switching to the page

---

### 中文说明

**偏好设置可以搜索, 脚本库的脚本可以更新, 国内下载镜像更快**: 在页面列表上方的新搜索框里打字 (或按 `Ctrl+F`), 按文字找到任何设置, 页面上匹配的设置都有标记. 脚本库的脚本可以检查并安装新版本, 你改过的不会被替换. 一键更新先从 CNB 镜像下载, 在国内快得多, 不行再用 GitHub; 完全连不上 GitHub 时改在镜像上检查更新. 自定义命令可以有自己的图标, 网页搜索的编辑窗口可以测试网址, 还能自己找到网站的搜索网址. 文字片段可以设热键, 也能在剪贴板历史里列出; 计算器能写人民币大写金额; Everything 搜索可以匹配路径; 游戏里双击不再弹出搜索窗口; 支持 ZSDesk 文件管理器.

VirusTotal: 0 / 69 ([报告](https://www.virustotal.com/gui/file/f8b5aa61a0b65846fb76543d479463bd76c24316c78c787dba5097aca6c99fc5))

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`

#### 新增
- 偏好设置: 页面列表上方加了搜索框 (或按 `Ctrl+F`), 按设置上显示的文字查找设置: 没有匹配的页面变灰, 自动显示第一个有匹配的页面; 当前页每个匹配的设置左边显示一条高亮色竖条. 框里 `↓` `↑` 在有匹配的页面间切换, `Enter` 跳到匹配的设置, `Esc` 清空; 框里的灰色提示字写明 `Ctrl+F`
- 脚本库的脚本可以检查更新: 自动检查更新时 (Scripts 文件夹里有脚本库的脚本才查) 读取网站的 `scripts.json`, 按文件内容判断, 没改过的旧版本在空搜索框显示 "脚本有更新", Enter 下载 (GitHub, 失败用 CNB 镜像)、核对 SHA256、原文件保留为 `.bak` 后替换; 你改过的只提示, 不替换; 新版本多连接网站时先询问; 可跳过这些版本. 偏好设置 → 脚本 详情显示版本号和新版本, 右键 "更新到 …"
- 国内下载镜像 CNB ([cnb.cool/altrun.ahk/ALTRun](https://cnb.cool/altrun.ahk/ALTRun/-/releases)): 每次发布的正式版和测试版都放一份同样的 zip; 一键更新先从 CNB 下载, 1 分钟内没下完、出错或文件和 GitHub 给的 SHA256 对不上, 就改从 GitHub 下载; 版本号和 SHA256 从 GitHub 读取, 只有完全连不上 GitHub 时 (超时、出错、次数限制) 才改从镜像读取 (zip 旁边的 `release.json`, 没有签名), 这时下载和更新说明也都用镜像; 两边都连不上时提示里会说明, 并列出两边的错误. README、Wiki (安装与升级、常见问题、隐私与网络访问) 和官网下载处加了 CNB 链接
- 自定义命令可以换图标: 编辑窗口 "名称" 一行最右边的图标按钮显示命令在结果里的图标, 点开菜单: 选择图标文件... (`.ico` / `.png` / `.exe` 等; Data 文件夹里的存相对路径) / 下载网站图标 (网址类型, 只在点它时访问这个网站一次, 存到 `Data\Icons\<网站>.png`) / 使用默认图标. 不占新的一行. 设置文件里是可选的 `"Icon"`, 图标文件不在了就显示回默认图标. 导入 / 导出表格加可选的 "图标" 列
- 网页搜索的编辑窗口: 网址框右边加 **测试** 按钮, 输入搜索词 (第一次是 test; 留空 = 只输入关键字加空格), 不用保存就用框里现在的网址打开, 和真正搜索时同样的浏览器和编码; 下面加 **查找网址...**, 输入网站 (如 stackoverflow.com), 从网站首页声明的 OpenSearch 描述或 schema.org SearchAction 找到搜索网址, 填进网址框 (名称为空时填上网站名称); 网站没声明时提示手动做法. 只在点 OK 时访问那个网站
- 文字片段可以设热键: 偏好设置 → 文字片段 → "热键", 按下打开搜索窗口并列出全部片段 (默认没有). 剪贴板历史可以同时列出片段: 偏好设置 → 剪贴板历史 → "也列出匹配的文字片段" (默认关闭), 打开后 `clip`、`clip xxx` 和剪贴板热键的列表在剪贴板条目后面列出匹配的片段, 置顶的条目仍排最前; Enter 粘贴片段, F3 / Ctrl+Del 编辑、删除片段本身 (#889)
- 计算器: 人民币大写金额. 输入 `123.22 大写` (或 `大寫`) 或 `v123.22` (和输入法的 V 模式一样) 显示 "壹佰贰拾叁元贰角贰分", `Enter` 复制; 偏好设置 → 计算器 勾选 "附带人民币大写金额" (默认不勾) 后, 每个计算结果下面也多一行大写金额 (按分四舍五入). 按人民银行的写法: 中间的 0 写 "零" (10001000 → 壹仟万零壹仟元整), 没有分的以 "整" 结尾, 不足 1 元不写 "零元" (0.05 → 伍分); 可以带 `¥` 和千分位逗号, 整数最多 12 位 (#914)
- 偏好设置 → 搜索来源 → Everything → "匹配路径" (默认不勾): 勾选后文件搜索模式 (`空格` / `'` / `file` 等关键字开头) 的词也匹配路径里的文件夹, 和 Everything 的 "匹配路径" 一样, 不用再写 `\` 或 `path:`; 名称匹配的仍排在前面. 普通搜索里的文件结果和浏览文件夹时的搜索不受影响. Everything 窗口里勾的 "匹配路径" 不影响 ALTRun 的查询; 勾选时 `Ctrl+F` / "在 Everything 中搜索" 打开的 Everything 窗口也带上 `-matchpath`, 结果和 ALTRun 一致 (Everything 会记住, 它窗口里的 "匹配路径" 之后一直勾着, 要在 Everything 里取消); 运行中的是 1.5 alpha 的命名实例 (1.5a) 时带上 `-instance`, 不会另起一个 Everything (#909)
- 双击呼出在游戏里不响应: 前台程序独占全屏, 或者藏起光标并锁住鼠标 (游戏转视角时就是这样) 时, 双击 `Ctrl` / `Shift` / 左 `Alt` 不会弹出搜索窗口, 免得游戏里连按 `Ctrl` 下蹲时抢走键盘, 或把独占全屏的游戏切出去; 热键照常可用. 偏好设置 → 通用 → "游戏中不响应双击" (默认打开)
- 适配 ZSDesk 文件管理器 (#902, 0.3.6 及以上): 读取每个 ZSDesk 窗口当前显示的标签页的文件夹 (它给 Listary 准备的隐藏窗口的文字, 不启动程序、不碰剪贴板), `Ctrl+G` 快速跳转、自动跳转、对话框文件夹面板、在此处打开终端、搜索当前文件夹、复制 / 移动到当前文件夹都能用; 文件管理器设成 ZSDesk.exe (不带参数) 时 `Ctrl+Enter` 用 `/select,` 打开所在文件夹并选中. 双栏只读当前显示的那一栏
- 偏好设置里的列表可以选中多行 (`Ctrl` / `Shift` + 单击, `Ctrl+A` 选中显示的全部行) 一次删除: 按 `Delete` 键 (单选也能用)、删除 按钮或右键菜单的 删除, 只问一次, 列出共几项和前 10 项; 自定义命令页还列出一起删除的热键. 选中多行时 编辑、复制一份...、上移 / 下移 不起作用 (#907)
- 偏好设置 → 高级 → 诊断 加 **改过的设置...**: 列出 ALTRun.json 里和默认值不同的设置 (每行 `设置: 默认值 → 现在的值`, 列表只显示有几项, `+` 是这个版本不用的键). "报告问题" 里也加上改过的设置: 只有设置名, 值只写数字和开关, 文字类的值 (路径、命令) 和列表内容不写
- 偏好设置 → 搜索窗口 → 空搜索框: "显示常用的项目" 旁边加 "清空...", 只把打开次数清零, 最近使用和置顶的项目保留; "显示最近使用的项目" 旁边的 "清空..." 照旧连常用的项目一起清空 (次数记在最近使用的记录里), 确认框写明这一点
- 偏好设置 → 片段 的右键菜单多一项 "复制一份...": 打开编辑对话框, 内容是这个片段的副本, 名称后面加上还没用过的编号 (`Signature (2)`), 关键字留空 (两个片段用同一个关键字时只有一个能自动展开); 按 确定 才加进列表 (#907)
- [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 新增 **File2Ahk** 脚本 (`file2ahk`): 把任意文件 (图标、DLL 等) 转成 AutoHotkey v2 代码, 运行 `Extract_<名字>(路径)` 就还原成文件, 用来把文件带在脚本里; 输入 `file2ahk`, 或选中文件后在动作面板 (`Ctrl+Alt+\`) 里选, 也可以把文件拖到窗口上; 结果可以保存为 .ahk 或复制. 不联网. 思路来自 Robert Eding 的 File2Ahk (AutoHotkey v1), 代码重写. Base64 每 1000 行一段字符串 (一整段时, 1.5 MB 以上的文件生成的代码会让 AutoHotkey 加载时栈溢出)

#### 改进
- 搜索窗口字体: 结果行用自然 ClearType (字距按字体本身的宽度, 不再挤到整像素, 更均匀); Windows 11 上用 Segoe UI Variable (结果行 Text, 搜索框 Display); 搜索框用细一点的字重 (Semilight, 中文字体用 Light). 主题里写了字体名的照写的用
- 内置主题: 所有主题的标题、说明和匹配的字 (普通行和选中行) 与背景的对比度都不低于 4.5:1 (WCAG 正文标准), 15 个主题只调亮度; Light 的说明颜色 `808080` → `737373`; TokyoNight 匹配的字改用它的黄色 (色弱也能和标题分清); Classic 选中行改深一点的蓝色; SolarizedLight 选中行的 `Ctrl+N` 提示改成和说明同色 (原来比说明还亮, 对比度 2.74, 现在 4.5). `Ctrl+N` 提示仍然淡
- 文本编辑器设置移到 偏好设置 → 通用 → 程序 ("Text editor"), 原来在脚本页 ("Edit with"), 已设置的会自动搬过来. 它现在用于编辑脚本 (`F3`, 双击) 和 ALTRun.json (`F4`, "编辑 ALTRun.json..."), 也用于打开 ALTRun 日志, 同步任务日志和 output 脚本的输出; 以前 ALTRun.json 总是用记事本打开. 没有设置时和以前一样: 编辑用 Windows 为该类型登记的 "编辑" 程序 (没有就用记事本), 日志用该类型的默认程序 (没有就用记事本). 脚本页设置了文本编辑器, 而 Windows 为该类型登记的 "编辑" 是另一个程序时, 右键菜单多一项 "用 <程序> 编辑" (#908)
- 偏好设置里列表上方的筛选框也按拼音匹配中文, 和搜索窗口一样: 首字母 (`sjc` → 时间戳, 也可以是中间一段) 或全拼 (`shijian`); 只是字母按顺序出现不算 (#907)
- 偏好设置 → 文件搜索 → 文件类型 → 编辑...: 点确定时列出不起作用的行 (不是 `关键字 = 扩展名`、没有扩展名、关键字重复、关键字和文件 / 文件夹 / 最近关键字相同), 可以选择返回修改或照样保存; 原来这些行不提示, 直接不起作用
- 网页搜索: "兜底搜索" 从手写 Id 的逗号文本框改成勾选列表: 列出所有引擎 (显示名称) 和 "搜索文件", 勾选的才显示, 右边 上移 / 下移 调整顺序; 新加的引擎排在最后不勾选, 删掉的引擎自动去掉. 编辑窗口去掉 Id 一行: 新加的引擎点 OK 时按关键字生成 Id (`gh` → `gh`, 重名时 `gh2`), 已有的引擎保留自己的 Id (想自己定 Id 用导入表格的 Id 列或改 ALTRun.json); 改用和自定义命令一样的图标按钮 ("名称" 一行最右边), 窗口矮了一截. 下载的图标改按网站命名 (`Data\Icons\<网站>.png`), 和自定义命令共用; 以前下载的图标照常使用. 设置文件格式不变
- 剪贴板历史: 带格式文字的格式文件 (`Clipboard\*.fmt`) 总共最多保留 100 MB, 留给最新的条目; 超过时较旧条目的格式去掉, 按纯文本粘贴, 固定的条目保留格式. 以前这个文件夹没有上限 (一条最多约 4 MB)
- 资源管理器里的打字即搜面板: 文件夹只在面板打开时读一次, 之后每打一个字不再重新读; 网络文件夹 (UNC, 映射盘) 先限时检查能不能打开, 服务器没响应时面板显示没有匹配, 不再等 Windows 的网络超时. 慢 VPN 上的共享文件夹打字更顺
- 偏好设置排版: 框的宽度按统一规则: 成对或成组的短框 120, 热键框 150, 下拉框按最长的选项定宽, 单独一个的小数字框 70 (文件搜索、剪贴板历史、搜索来源、计算器); 列表和长文本是摘要加右边的 **编辑...** (文件搜索 → 文件类型 也是); 按钮和上面的框对齐 (立即清空历史、重建文件索引), 高级页的按钮一样宽、三列靠左. 应用程序和搜索来源的 "重建索引" 按钮靠右; 搜索窗口页的 "编辑..." / "清空..." 按钮靠右, 和计算器页一样; 网页搜索页分成两节; 外观页 "窗口宽度" 和 "可见结果" 排在同一行, 和 通用 页的热键一样; 计算器的结构计算参数两两一行; 数据文件夹说明只留同步盘一句 (环境变量的用法在 "更改位置" 对话框里)
- 偏好设置 → 功能: "Shell" 右边加 `...` 按钮选择程序 (和 通用 页的 "文件管理器" 一样)
- 编辑窗口的 "确定" / "取消" 右边和输入框对齐; 热键编辑窗口 "动作" 说明下面的空白缩小
- 操作面板的 "复制路径" "复制文件" "剪切文件" 等用 ALTRun 自带的复制 / 剪切图标 (原来是空白页图标)
- 偏好设置 → 自定义命令: "状态" 列窄一些, 多出来的宽度给 "目标" 列; 更多 → "检查路径有效性" 改回 "检查路径"
- 偏好设置 → 文件夹同步: 显示的日志文件夹用完整路径 (不再是 `C:\Users\XXXX~1\...` 这种短名)
- 调试日志: 内置文件索引扫描时不再每一小段慢了就写一行 (扫网络文件夹时会写几百行), 扫完写一行汇总: 共多少项、用了多久、慢的有几次, 以及最长的一次. Wiki 文件搜索 → 常见问题: 服务器上的大共享文件夹建议用 Everything 的文件夹索引, 或者内置索引只收需要的子文件夹
- README: Release 和 Downloads 徽章改由官网每天生成 (不再依赖 shields.io; 下载次数含测试版), 其他徽章换成仓库里的 SVG; 演示动画跟着 GitHub 的深浅色模式切换

#### 修复
- `Ctrl+F` 和 "在 Everything 中搜索" 找不到便携版或装在别处的 Everything 时改用了 Windows 搜索: 现在依次找 安装位置 设置 (也可以只填文件夹, 也认 `Everything64.exe`)、正在运行的 Everything、上次看到运行的 Everything (记在 Knowledge.json, 重启后它没启动也能用)、常见安装位置 (含 1.5a)、开始菜单 / 桌面的快捷方式; 过几秒重新查找, 不用重启 ALTRun. 安装位置 留空时用灰字显示找到的程序. ALTRun 以管理员身份运行时, 只用 安装位置 设置和装在 Program Files、Windows 或 ALTRun 自己文件夹里的 Everything, 别的程序没法借机以管理员权限启动 (#909)
- Quick Switch: 在 7-Zip 的解压窗口里先从目标路径的下拉历史里选过一个文件夹, 再按 `Ctrl+G` (或在文件夹面板里点) 时, 框里显示的是新文件夹, 点确定却解压到了之前选的那个; 现在填路径前先取消下拉里的选中项
- 快速切换面板: 面板正在跟着对话框调整位置和宽度时, 对话框恰好关闭或切到后面 (面板随之关闭), 偶尔会出现一条错误提示 (日志里是 "String has no method Move"); 现在面板关了就停止调整 (#922)
- 搜索 "打开 ALTRun 日志" 时按 `Ctrl+Enter` 不再又打开一次日志, 而是打开日志所在的文件夹并选中它 (动作面板也有这一行); 还没有日志时提示到 偏好设置 → 高级 勾选 "写入调试日志", 不再什么都不做 (#908)
- 自定义命令、热键、同步任务、置顶项目、多行编辑等对话框的 "OK" 按钮跟随界面语言 (中文界面显示 "确定", 原来固定显示英文 "OK", 旁边的 "取消" 却是中文)
- 自定义命令: 目标写成 `www.google.com` (没有 `https://`) 时, 图标按钮菜单里的 "下载网站图标" 是灰的, 不能点; 现在 `www.` 开头的网址按 `https://` 下载图标 (目标本身不改)
- 偏好设置 → 键盘: 改 Caps Lock 的切换方式时, 下面的文字不再叠在一起
- 偏好设置 → 脚本: 列表下方的脚本详情固定四行高, 选中说明较长的脚本时下面的文字不再移动; 放不下时鼠标停在上面看全文
- 偏好设置 → 功能: 切到这一页时 Shell 框的文字不再显示为选中 (蓝底)

## [2026.12.09]

### Summary

**Type to Search in File Explorer, and clipboard history that keeps formatting**: typing in a File Explorer file list can now search that folder and its subfolders in a small panel over the list, as in Listary, with the chosen file selected in the folder as you type (off by default); the new Search Current Folder command opens the same search in the search window. Text copied from web pages, Word or Outlook pastes from clipboard history with its formatting. ALTRun has environment variables of its own for paths and script keys, earlier searches can be found by any word with `hs`, and a Report a Problem window collects what a bug report needs. Snippets no longer type an extra line break after a final `{enter}`, and the Control Panel tools show their real icons.

VirusTotal: 0 / 69 ([report](https://www.virustotal.com/gui/file/a0256eaff2f79e8d9dcb824fd149e28d71df639d3821307f3cee18eefe917c64))

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`

### New
- Type to Search (as in Listary; Preferences → File Search → "Turn on Type to Search in File Explorer", off by default): typing a letter or digit in a File Explorer file list opens a small panel over the list's bottom right corner instead of jumping to a name. It lists the folder's own items first, then, from two characters, the matches in its subfolders with their folder on the right; the matching characters are highlighted, and Chinese names match by pinyin (the panel's box takes no input method). The chosen row is selected in the folder as you type and move; `↑` `↓` go round at the ends, `PgUp` `PgDn` move a page; `Enter` (or a click) opens a file with its program or goes into a folder in that window; `Esc` goes back with the item selected, and clicking elsewhere closes the panel. "•••" → "Open in Search Window" runs the same search there, with all its actions. In "This PC" a drive letter opens the panel on that drive (`q` → `Q:\`). Not while renaming, in the address bar or search box, with a menu open or with `Ctrl` / `Alt` / `Win` held; folders without a path (libraries...) keep Explorer's own typing. While it is on, Explorer's own jump-to-name typing is not available
- Search Current Folder: while browsing a folder (a path typed in the search box), from two characters the folder's own contents are followed by the matches in all its subfolders (with Everything when it runs; otherwise ALTRun reads the subfolders, at most 0.3 s / 20,000 items, not on network folders). The new system command **Search Current Folder** (`SearchHere`, no hotkey by default) opens the search window on the current folder of File Explorer, Total Commander, Directory Opus or Arke; started from File Explorer, `Enter` shows the result in that window (a folder opens in that tab, a file is selected) and `Shift+Enter` opens it
- Browsing a folder and Search Current Folder match Chinese names by pinyin initials or full pinyin too (`zb` finds 周报.docx)
- Clipboard history keeps formatting: text copied with formatting from web pages, Word, Outlook and the like (bold, links, tables...) pastes formatted again from the history, as right after copying. HTML and RTF are kept as `.fmt` files in `Clipboard\`, only with "Keep history after ALTRun quits" on; a format over 2 MB, a read over 0.1 s, or text over 20,000 characters keeps the text only (Excel renders these formats only when asked, which can take seconds for a large range). Formatted items have "Paste as Plain Text" in `→`
- Preferences → Variables: ALTRun's own environment variables, e.g. `PROJECTS` = `D:\Demo\Projects`, usable as `%PROJECTS%\...` in custom commands (target and arguments), app and file search folders, Quick Switch favorites and sync tasks; programs and scripts started by ALTRun can read them, and Windows' environment variables are not changed. Script settings and API keys (Translate's `DEEPL_AUTH_KEY`, OCR's `VOLC_AK` / `VOLC_SK`, Quick Note's `QUICKNOTE_FILE`) can go here; they are stored in plain text in `ALTRun.json`, so don't share that file. The Translate script's "Set a DeepL API key" now opens this page (a key stored in Windows' user environment variables still works) (#829)
- Custom commands made from a path (Send To, dragged into Preferences, "..." next to the target, `F3` on a file or folder result) have their target written with your variables, e.g. with `LIBRARY` = `%OneDrive%\Documents\Library`, sending `...\OneDrive\Documents\Library\Reports 2026` gives `%LIBRARY%\Reports 2026`. Only the variables on the Variables page count (not Windows' own such as `%OneDrive%`); the longest value wins and only whole folders match (#829)
- Preferences → Custom Commands → More: **Use Variables in Paths** and **Expand Variables in Paths** convert the targets of the commands shown (the filter applies, URLs are skipped), after showing how many and the first few; saved with OK / Apply. Right-clicking a command converts or validates only that command (#829)
- Search history by any word: `hs` plus words lists earlier searches containing all of them (any order and case, pinyin initials too), e.g. `hs py on` finds `b python`; `Enter` does it again the way it ran last time (the same result with the same keys: if `Ctrl+Enter` opened its folder, the folder opens again; the row's subtitle shows it, e.g. "Last: Python (Ctrl+Enter)"), `Tab` puts it back in the box to change, `Ctrl+Del` removes it. The keyword is in Preferences → Keyboard → "History search keyword", the switch in Preferences → Features → "Search history". See the Wiki: [Search history](https://github.com/zhugecaomao/ALTRun/wiki/Usage#search-history) (#840)
- Report a problem: Preferences → Advanced → Troubleshooting → **Report a Problem...** (or search `report`: "Report a Problem with ALTRun") opens a window with system information, the features turned on and the recent warnings and errors (kept in memory even without the debug log, never written to disk); your user folder is written as `%USERPROFILE%`, and settings, search text and the clipboard are not included. Edit it, then Copy, or "Copy and Open GitHub Issue" (version and Windows version filled in)
- Update to the test build: search `update test` ("Update to the ALTRun Test Build") or run `ALTRun.exe -Update test` to install the latest test build like an update, to try a fix before the next release. It installs once when asked, never an older version; installed with Scoop / winget or run from source, it opens the test build's download page
- Scripts: Preferences → Scripts → "Folder" sets the scripts folder (empty = the usual one; `%variables%` work, a relative path starts from the program folder), and "Edit with" the program to edit scripts with (arguments allowed; empty = the editor Windows has registered for the type, else Notepad), used by `F3` and by double-clicking a script in Preferences (#802)
- Scripts: a new header line `@altrun.argument_optional true` makes the argument optional, as `{query|clipboard}` in a custom command: "keyword" + `Enter` completes to "keyword ", `Enter` again runs the script without an argument (the script decides what to use, e.g. the clipboard), and its hotkey runs it with nothing selected. Scripts without this line are unchanged
- Date Stamp: a new "Separator": `name - date` (default), `name-date`, `name_date`, `name date` or `namedate` (e.g. `snippets20261205`); with no separator only a real date at the end of the name is updated, so a project number isn't taken for a date (#830)
- File manager set to Pulse (1.0.62 or later): Show in File Manager (`Ctrl+Enter`) opens the folder with the item selected (`pulse.exe --reveal-item`); with arguments after `pulse.exe` in **File manager**, or for a network path or a drive itself, it opens the folder as before. See the Wiki: [File managers](https://github.com/zhugecaomao/ALTRun/wiki/File-Managers#pulse) (#794)
- [Script library](https://zhugecaomao.github.io/ALTRun/#scripts): new **QR Code** script (`qr`): makes a QR code offline; type `qr text` + `Enter`, or select text and choose QR Code in the action panel (`Ctrl+Alt+\`); `qr ` (with a space) + `Enter` uses the text on the clipboard. The text can be changed in the window, and the image copied or saved as PNG. The encoder is ported from Project Nayuki's QR Code generator library (MIT). Contributed by ZhangSanMo, thanks (#845)

### Improvements
- With Type to Search on, typing in other programs is no longer held up noticeably while ALTRun is busy: each letter or digit typed in any program waited up to about 0.5 s, now about 0.15 s (keys pressed meanwhile still go to that program)
- `Ctrl+↑` / `Ctrl+↓` with text in the search box only go through earlier searches starting with the text before the caret (any case, as in PowerShell and bash): with `b python` searched before, `b py` + `Ctrl+↑` brings it back. An empty box, or the last search left selected, goes through all of them. Earlier searches keep their case: `Ctrl+↑` brings back `tr Hello World`, no longer `tr hello world` (#840)
- Switch to English (English (US) keyboard): when the search window closes and Simplified Chinese comes back, the window in front is always set to Microsoft Pinyin's default mode (its "Default mode" setting, Chinese or English), however the window closed (`Esc`, running a command, clicking another window); it used to happen only when clicking another window, and set the mode from before. Already in the default mode, nothing changes
- Preferences opened again with `F2` / `Ctrl+,` (or the tray menu) while it is open comes to the front on the page it was on, instead of the first page
- Preferences: Apps' and Search Sources' Exclude (regex) and Everything's Filter are a read-only box with **Edit...**, showing the whole text wrapped in a large window, as Folders already were; Apps' File types too, one type per line (commas also work)
- Preferences: Type to Search's settings moved to the File Search page, in its last section "Browsing and searching folders" (the settings themselves are unchanged); the File Search page starts with "Turn on file search", the same switch as File Search on the Features page, and grays out its settings while it is off. "•••" → settings in the Type to Search panel opens this page
- Preferences and the edit windows it opens: the gray description text uses Windows' own gray text color, a little darker than before and clearer in small sizes, and following high contrast themes
- Preferences → Custom Commands → More: "Validate Paths" (was "Check Paths"), and the menu is grouped: validating and the two path conversions / import and export / adding examples
- The debug log records more for rare problems: every switch to English and back (the input method before, the window it was read from, how it was switched back, why not, and the input method of the window in front half a second later), and for each Preferences page switch from the page list, the input at that moment (mouse buttons down, time since the last key and any input, the last key or click the list got and where it came from)

### Fixes
- Snippets: line breaks after the last `{enter}` / `{tab}` are no longer typed. In the "Auto" paste mode they were pasted through the clipboard and landed wherever the key had moved the focus, e.g. in PowerPoint, after Enter in the font size box, the selected text box was replaced with what was on the clipboard before. For two Enter presses write `{enter}{enter}` (#798)
- Custom commands whose target uses a variable (e.g. `%exe_vscode%`): `Alt+Enter` copies the expanded full path, no longer the `%exe_vscode%` text; the Windows context menu, `Tab` into a folder, marking, dragging out, content types and editing use the expanded path too. The settings still keep the `%variable%` form (#829)
- Custom commands: `%environment variables%` in Arguments are expanded, as they were in Target only (#829)
- Windows tools: Programs and Features, System Properties, Network Connections and Windows Defender Firewall show the icon Control Panel shows, no longer the generic `.cpl` file icon
- Windows 7 / 8 / 8.1 consoles (cmd, PowerShell): a snippet over 100 characters or of several lines came out as `^V`. These consoles can't paste with `Ctrl+V`, so text is now always typed there, from clipboard history too (#799)
- Search window: pressing and releasing Alt alone no longer puts it in the keyboard mode of its system menu. With Preferences in front, `Alt+Space` released Alt first could leave the search window there: `F2`, `Enter` and `Esc` did nothing, the caret stopped blinking, the first letter typed was lost and `↓` opened the Restore / Move / Close menu
- Preferences: clicking the page list, then showing the search window with the hotkey, left `F2` (or `Enter`, `Esc`) doing nothing until a click: the list kept the mouse after the click. A page chosen with the mouse is now built once the click has ended; keyboard switching is immediate as before
- Switch to English (English (US) keyboard): closing the search window by clicking another window now and then didn't switch the input method back, leaving every program on the English keyboard (there was no window in front yet at that moment; ALTRun now waits for one); when Microsoft Pinyin did come back it was often in English mode
- Adding or editing a custom command, snippet, search engine, hotkey or selection type from the search window while Preferences was closed: the edit window had no taskbar button (and no Alt+Tab entry); it has its own now. Those opened from Preferences stay under Preferences' button
- An occasional "Gui has no window" error in the log when exiting ALTRun is gone

---

### 中文说明

**资源管理器里打字即搜, 剪贴板历史保留格式**: 在资源管理器的文件列表里打字, 可以在列表上的小面板里搜索这个文件夹和它的子文件夹, 和 Listary 一样, 打字时选中的文件在文件夹里同时选中 (默认关闭); 新的 "搜索当前文件夹" 命令在搜索窗口里做同样的搜索. 从网页, Word, Outlook 复制的文字, 从剪贴板历史粘贴时还带着格式. ALTRun 有了自己的环境变量, 用来写路径和脚本的 key; 用 `hs` 可以按任意一个词找以前的搜索; "报告问题" 窗口收集报告问题需要的信息. 文字片段最后的 `{enter}` 后面不再多输入一个换行, 控制面板的几个工具显示了真正的图标.

VirusTotal: 0 / 69 ([报告](https://www.virustotal.com/gui/file/a0256eaff2f79e8d9dcb824fd149e28d71df639d3821307f3cee18eefe917c64))

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`

#### 新增
- 打字即搜 (像 Listary; 偏好设置 → 文件搜索 → "在资源管理器里启用打字即搜", 默认关闭): 在资源管理器的文件列表里输入字母或数字, 不再跳到名称, 而是在列表右下角打开一个小面板. 先列出这个文件夹自己的, 从两个字起接着列出子文件夹里匹配的 (右边是所在的子文件夹); 匹配的字高亮, 中文名称用拼音匹配 (面板的搜索框不用输入法). 打字和上下移动时, 选中的那一项在文件夹里同时选中; `↑` `↓` 到头后回到另一头, `PgUp` `PgDn` 翻一页; `Enter` (或点一下) 用它的程序打开文件, 文件夹在原窗口里进入; `Esc` 回到原窗口, 这一项保持选中, 点别处关闭面板. "•••" → "在搜索窗口中打开" 在搜索窗口里做同样的搜索 (有全部操作). 在 "此电脑" 里输入盘符字母, 在那个盘上打开面板 (`q` → `Q:\`). 重命名时, 地址栏 / 搜索框里, 菜单打开时, 按着 `Ctrl` / `Alt` / `Win` 时不拦截; 库等没有路径的文件夹照旧用资源管理器自己的打字. 开启后资源管理器自带的输入名称跳转不再可用
- 搜索当前文件夹: 浏览文件夹 (搜索框里输入路径) 时输入两个字以上, 文件夹自己的内容后面接着列出所有子文件夹里匹配的 (Everything 在运行时用它; 没有时 ALTRun 自己读子文件夹, 最多 0.3 秒 / 20000 项, 网络文件夹不读). 新的系统命令 **搜索当前文件夹** (`SearchHere`, 默认没有热键) 用资源管理器, Total Commander, Directory Opus 或 Arke 当前的文件夹打开搜索窗口; 从资源管理器开始时, `Enter` 在原来的窗口里显示结果 (文件夹在那个标签页打开, 文件被选中), `Shift+Enter` 打开
- 浏览文件夹和搜索当前文件夹时, 中文名称也能用拼音首字母或全拼匹配 (`zb` 能找到 `周报.docx`)
- 剪贴板历史保留格式: 从网页, Word, Outlook 等复制的带格式文字 (粗体, 链接, 表格...), 从历史里粘贴时还带着格式, 和刚复制完就粘贴一样. HTML 和 RTF 两种格式存成 `Clipboard\` 里的 `.fmt` 文件, 只在 "退出后保留历史" 打开时保存; 单个格式超过 2 MB, 读取超过 0.1 秒, 或文字超过 20,000 字时只保存文字 (Excel 要别人来要时才现场生成这些格式, 区域大时可能要几秒). 带格式的条目在 `→` 里有 "粘贴为纯文本"
- 偏好设置 → 环境变量: ALTRun 自己的环境变量, 例如 `PROJECTS` = `D:\Demo\Projects`, 在自定义命令 (目标和参数), 应用和文件搜索的文件夹, Quick Switch 收藏, 同步任务里写成 `%PROJECTS%\...`; ALTRun 启动的程序和脚本也能读到, 不改动 Windows 的环境变量. 脚本的设置和 API key (Translate 的 `DEEPL_AUTH_KEY`, OCR 的 `VOLC_AK` / `VOLC_SK`, Quick Note 的 `QUICKNOTE_FILE`) 可以放在这里; 它们以明文存在 `ALTRun.json` 里, 不要把这个文件发给别人. Translate 脚本的 "设置 DeepL API key" 改为打开这一页 (以前存在 Windows 用户环境变量里的 key 仍然能用) (#829)
- 从路径新建自定义命令 (发送到, 拖进偏好设置, 目标旁边的 "...", 在文件或文件夹结果上按 `F3`) 时, 目标自动写成你自己的变量, 例如 `LIBRARY` = `%OneDrive%\Documents\Library` 时, 发送 `...\OneDrive\Documents\Library\Reports 2026` 得到 `%LIBRARY%\Reports 2026`. 只用 环境变量 页里的变量 (不用 `%OneDrive%` 这类 Windows 变量), 值最长的优先, 只按完整的文件夹匹配 (#829)
- 偏好设置 → 自定义命令 → 更多: **路径改用变量** 和 **路径展开为完整路径**, 改列表当前显示的命令 (跟随筛选, 跳过网址), 改之前先显示要改几条和前几条的改法, 点 确定 / 应用 才保存. 在一条命令上右键时只转换或检查这一条 (#829)
- 按任意一个词找搜索历史: 输入 `hs` 加关键词, 列出含有所有关键词的以前的搜索 (不分先后和大小写, 也支持拼音首字母), 例如 `hs py on` 找到 `b python`; `Enter` 和上次一样再运行一次 (上次那一项, 上次的按键: 上次 `Ctrl+Enter` 打开了所在文件夹, 这次也打开所在文件夹; 每一行的副标题显示上次运行的是什么, 例如 "上次: Python (Ctrl+Enter)"), `Tab` 填回搜索框修改, `Ctrl+Del` 删掉一条. 关键字在 偏好设置 → 键盘 → **搜索历史关键字**, 开关在 偏好设置 → 功能 → **搜索历史**. 详见 Wiki [搜索历史](https://github.com/zhugecaomao/ALTRun/wiki/Usage-zh#搜索历史) (#840)
- 报告问题: 偏好设置 → 高级 → 诊断 → **报告问题...** (也可以搜索 `report` 运行 "报告 ALTRun 的问题") 打开一个窗口, 里面有系统信息, 打开了哪些功能, 和最近的警告与错误 (没打开调试日志也记在内存里, 不写到磁盘); 用户文件夹写成 `%USERPROFILE%`, 不含设置文件, 搜索内容和剪贴板. 可以先删改再 "复制", 或 "复制并打开 GitHub 问题页" (填好版本和 Windows 版本)
- 升级到测试版: 搜索 `update test` ("升级到 ALTRun 测试版"), 或运行 `ALTRun.exe -Update test`, 像更新一样安装最新的测试版, 用来在下一个正式版之前试用修复. 只在要求时安装一次, 不会退回旧版本; 用 Scoop / winget 安装的或运行源码时打开测试版的下载页面
- 脚本: 偏好设置 → 脚本 → "文件夹" 指定脚本文件夹 (留空是原来的位置; 可以用 `%变量%`, 相对路径从程序目录算起), "编辑程序" 指定编辑脚本用的程序 (可以带参数; 留空用 Windows 为该类型登记的编辑程序, 没有就用记事本), `F3` 和在偏好设置里双击脚本都用它 (#802)
- 脚本: 新的头部行 `@altrun.argument_optional true` 让参数可以不填, 和自定义命令的 `{query|clipboard}` 一样: 输入 "关键字" 回车补全成 "关键字 ", 再回车不带参数运行 (由脚本决定用什么, 例如剪贴板); 热键运行时没有选中内容也直接运行. 没写这一行的脚本不变
- 一键加日期: 新的 "分隔符", 可以选 `名称 - 日期` (默认), `名称-日期`, `名称_日期`, `名称 日期` 或 `名称日期` (例如 `snippets20261205`); 选 `名称日期` 时, 只有名字末尾是真实日期才会更新, 项目编号之类的数字不会被当成日期 (#830)
- 文件管理器设成 Pulse (1.0.62 起) 时, 在文件管理器中显示 (`Ctrl+Enter`) 打开所在文件夹并选中这一项 (用 `pulse.exe --reveal-item`); **文件管理器** 里 `pulse.exe` 后面带了参数, 或者是网络路径, 盘符本身时, 照旧只打开文件夹. 详见 Wiki [文件管理器](https://github.com/zhugecaomao/ALTRun/wiki/File-Managers-zh#pulse) (#794)
- [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 新增 **QR Code** 脚本 (`qr`): 离线生成二维码, 不联网; 输入 `qr 文字` 回车, 或选中文字后在动作面板 (`Ctrl+Alt+\`) 里选 QR Code; 输入 `qr ` (带空格) 再回车用剪贴板里的文字; 窗口里可以直接修改文字, 复制图片或保存为 PNG. 编码部分移植自 Project Nayuki 的 QR Code generator library (MIT). 感谢 ZhangSanMo 投稿 (#845)

#### 改进
- 开着打字即搜时, ALTRun 一时忙不过来也不会明显拖慢别的程序里的打字: 以前在任何程序里每打一个字母或数字最多要等约 0.5 秒, 现在约 0.15 秒 (这期间按的键照常交给当前程序)
- 搜索框里已经有文字时, `Ctrl+↑` / `Ctrl+↓` 只翻以光标前的文字开头的搜索记录 (不分大小写, 和 PowerShell / bash 的历史搜索一样): 以前搜过 `b python`, 输入 `b py` 按 `Ctrl+↑` 就调出它. 搜索框是空的或上次的搜索整段选中时, 照旧翻所有记录. 搜索记录保留原来的大小写: `Ctrl+↑` 调出的是 `tr Hello World`, 不再变成 `tr hello world` (#840)
- 呼出时切换到英文 (英语 (美国) 键盘): 搜索窗口关闭, 切回简体中文输入法后, 前台窗口一律设成微软拼音的默认模式 (微软拼音设置里的 "默认模式", 中文或英文), 不管是按 `Esc`, 运行命令还是点别的窗口关闭的; 原来只有点别的窗口关闭时才设, 而且设的是呼出前的模式. 已经是默认模式时不动
- 偏好设置已经开着时按 `F2` / `Ctrl+,` (或托盘菜单的 偏好设置), 回到前台并停在原来那一页, 不再跳回第一页
- 偏好设置: 应用和搜索来源页的 Exclude (regex), 以及 Everything 的 Filter, 改成和 Folders 一样的只读框加 **Edit...**, 在大窗口里自动换行显示完整内容; 应用页的 File types 也一样, 每行一个类型 (用逗号分隔也可以)
- 偏好设置: 打字即搜的设置并入 文件搜索 页最下面一节 "浏览和搜索文件夹" (设置项不变); 文件搜索页顶部加 "启用文件搜索", 和 "功能" 页的 "文件搜索" 是同一个开关, 关掉时这一页的设置变灰. 打字即搜面板 "•••" 里的设置打开这一页
- 偏好设置和它打开的编辑窗口: 灰色的说明文字改用 Windows 自己的灰色文字颜色, 比原来深一些, 小字更清楚, 高对比度主题下也跟着系统
- 偏好设置 → 自定义命令 → 更多: "检查路径" 改名为 "检查路径有效性"; 菜单分组为 检查和两个路径转换 / 导入导出 / 添加示例
- 调试日志为少见的问题多记一些: 每次切换到英文和切回 (原来的输入法, 从哪个窗口读的, 切回走的哪条路, 没切回的原因, 半秒后前台窗口实际的输入法), 以及偏好设置从左边列表每次换页时的输入 (按着的鼠标键, 离上次按键和上次任何输入多久, 列表最后收到的按键或点击和它的来源)

#### 修复
- 文字片段: 最后一个 `{enter}` / `{tab}` 后面只有换行时不再输入这些换行. 以前在 "自动" 粘贴方式下它们经剪贴板粘贴, 会落到按键之后的焦点上, 例如 PowerPoint 字体框按了 Enter 后, 选中的文本框被换成剪贴板里原来的内容. 要按两次 Enter 写 `{enter}{enter}` (#798)
- 目标用了变量的自定义命令 (例如 `%exe_vscode%`), 按 `Alt+Enter` 复制的是展开后的完整路径, 不再是 `%exe_vscode%` 原文; Windows 右键菜单, `Tab` 进入文件夹, 标记, 拖出, 内容类型和编辑也都用展开后的路径. 设置里仍保存 `%变量%` 的写法 (#829)
- 自定义命令 "参数" 里的 `%环境变量%` 也会展开, 原来只有 "目标" 里的才展开 (#829)
- Windows 工具里的 **程序和功能**, **系统属性**, **网络连接**, **Windows Defender 防火墙** 显示和控制面板里一样的图标, 不再是通用的 `.cpl` 文件图标
- Windows 7 / 8 / 8.1 的控制台 (cmd, PowerShell) 里, 超过 100 个字符或多行的片段只出来 `^V`: 这些系统的控制台不支持 `Ctrl+V` 粘贴, 现在在这里总是逐字输入, 剪贴板历史也一样 (#799)
- 搜索窗口: 单独按一下 Alt 不再让它进入系统菜单的键盘模式. 原来偏好设置在前面时按 `Alt+Space` 打开搜索窗口, 如果先松开 Alt 再松开 Space, 搜索窗口就进了这个模式: `F2`, `Enter`, `Esc` 没反应, 光标不闪, 打字丢掉第一个字母, 按 `↓` 弹出 "还原 / 移动 / 关闭" 菜单
- 偏好设置: 点了左侧页面列表后, 用热键呼出搜索窗口, 再按 `F2` (或 `Enter`, `Esc`) 没有反应, 要点一下窗口才恢复: 点击后列表一直占着鼠标. 现在用鼠标选的页面等这次点击结束再切换; 用键盘切换照旧立即切换
- 呼出时切换到英文 (英语 (美国) 键盘): 点别的窗口关闭搜索窗口时, 有时没切回原来的输入法, 所有程序停在英文键盘 (那一刻还没有前台窗口, 现在等它出现再切回); 切回微软拼音时又常是英文模式
- 偏好设置没开时, 从搜索窗口添加或编辑自定义命令, 文本片段, 搜索引擎, 热键, 选中文字类型, 编辑窗口不在任务栏上 (Alt+Tab 也看不到): 现在有自己的任务栏按钮; 从偏好设置里打开的照旧归在偏好设置的按钮下
- 退出 ALTRun 时偶尔记一条 "Gui has no window" 错误, 不再出现

## [2026.12.02]

### Summary

**Full pinyin search, and a tidier Preferences window**: Chinese names can be found by full pinyin as well as by initials (`weixin`, `wxin` and `w xin` all find 微信), also word by word, so `zj jia` finds 中交路建. Every Preferences page is now laid out in sections: an option that only matters when another one is on is indented under it and grayed out while it is off, and Calculator, Scripts, Date Stamp, Quick Switch and Clipboard History have their on / off check box at the top of their page. Themes can be edited online with a live preview in the new Theme Builder and imported in one step. Copying an image in WeChat no longer shows an unexpected-error message, an offline network folder no longer freezes ALTRun for about 20 seconds, and saving a large clipboard history is about five times faster.

VirusTotal: 0 / 69 ([report](https://www.virustotal.com/gui/file/9e16717af1b16a767486894b3e655a50a6756c276d05673203ccdae9205f7fb7))

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- The media and volume system commands moved to the Media Keys script (see Removed): hotkeys set for them keep working once the script is in the scripts folder

### New
- Chinese names can be found by full pinyin: type each character's full pinyin or only its first letters, mixed as you like; spaces are ignored and every reading of a character with several counts, e.g. `weixin`, `wxin`, `weix` and `w xin` all find 微信, and `zhangcheng` finds 长城; type ü as `v`. No typo tolerance (`win` finds nothing), and the characters typed must be next to each other in the name. When the words don't join into one run, each word can also match by its initials or by full pinyin anywhere in the name (as `st co` finds Visual Studio Code): `zj jia` finds 中交路建, listed after the results that match as one run. Applies to apps, custom commands, scripts and their results, windows, bookmarks, system commands, the action panel and the built-in file index (files found by Everything are still matched by Everything); the typed characters are highlighted. See the Wiki: [How matching works](https://github.com/zhugecaomao/ALTRun/wiki/Usage#full-pinyin) (#667)
- [Theme Builder](https://zhugecaomao.github.io/ALTRun/theme.html) on the website: start from a built-in theme or your own theme file, change fonts, sizes and colors with a live preview, and download the theme file (#727)
- Preferences → Appearance → Custom theme: **Edit Online...** opens the selected theme in the Theme Builder (a custom theme with its file's content, a built-in one as a starting point); the theme goes after `#` in the address and is not sent to the website's server (#727)
- Preferences → Appearance → Custom theme: **Import Theme...** picks a theme file (e.g. one downloaded from the Theme Builder), asks for a name, copies it into the `Themes` folder and selects it, applied with **OK**. A file that can't be read (a JSON error) is reported with the line at fault and not imported; a theme with the same name asks before it is replaced, and one named like a built-in theme says it will take its place (#727)
- The ALTRun menu icon right of the search box can be hidden: Preferences → Search Window → "Show the menu icon right of the search box" (on by default). Hidden, the search box reaches the right edge; Preferences, Reload and Exit are in the tray menu too, or can be typed in the search box (#747)
- [Script library](https://zhugecaomao.github.io/ALTRun/#scripts): new **Media Keys** script (`media`): lists Play / Pause, Next, Previous, Stop, Mute / Unmute and Volume Up / Down (by 10), run with `Enter`; the volume items show the current volume, and a notice shows the new one

### Improvements
- Preferences: every page is laid out in sections, with labels, check boxes and descriptions starting from the same left edge and without group labels in the left column. An option that only matters when another one is on is indented under it and grayed out while it is off: e.g. Clipboard's Save location / Also record images / Images kept, Calculator's Lines shown and the structural parameters (always editable before), File Search's Match / Minimum length, Snippets' Keyword prefix and excluded windows, Folder Sync's Search keyword, and Keyboard's caps lock notice / "Also in windows running as administrator"
- Preferences: Calculator, Scripts, Date Stamp, Quick Switch and Clipboard History have an on / off check box at the top of their page; for the features on the Features page it is the same setting, and both stay in step. Turned off, the settings below are grayed out (Calculator's "Clear..." and Clipboard's "Clear History Now" still work). On the Features page, a feature's own options gray out while it is off
- Preferences → Clipboard History: while clipboard history is off on the Features page, this page's settings (the hotkey too) have no effect; they are grayed out now, with the reason under the hotkey. "Clear History Now" still works (#751)
- Preferences, smaller changes: the list on Custom Hotkeys has a heading; Content Types has Hotkey and Content Types sections, and the test box's description and result sit under the label; "Clear Usage Statistics" sits under the table, aligned with it; Appearance's "Reset Window Position" sits under "Remember the position after dragging the window" and can only be clicked when a saved position differs from the default; File Search's "File search results" moved above "Also show matching files and folders in normal results"; General drops the descriptions of Launch at login / Add to Start menu / Check for updates (details in the Wiki); Clipboard's save location "Data folder" is now "ALTRun Data folder"
- Clipboard history saves faster: after each copy only the entries that changed are converted again, and the large JSON file gets its full size reserved at once. With 10,000 entries a save takes about 0.2 s instead of about 1 s, with 1,000 about 15 ms instead of 65 ms (the window is held up that much less)
- When a background task holds ALTRun for more than 1 second, the keyboard hook is installed again (as after sleep), so that Windows removing it can't leave hotkeys, snippet expansion and Caps Lock not working
- `F3` on a script in the search window (and `Enter` on a live result script's error row) edits it as a double-click in Preferences → Scripts does: with the editor Windows has registered for the file type ("Edit" in the right-click menu), Notepad only when there is none; it was always Notepad before
- [Script library](https://zhugecaomao.github.io/ALTRun/#scripts): the **Translate** script (`fy`) works without a key: without a DeepL key it uses the free MyMemory (a daily quota per network, raised by putting an email address in the user environment variable `MYMEMORY_EMAIL`), and also when DeepL's monthly quota is used up. To use DeepL, type `fy`, choose "Set a DeepL API key", press Enter and paste the key (checked with DeepL first, then stored in a user environment variable; ALTRun doesn't keep it). Text with kana is taken as Japanese, no longer as Chinese. The idea of working without a key comes from #585 by sfcboy, thanks
- The debug log records a few more things for rare problems: the list's selection and focus when a result is clicked, right-clicked or dragged, how long preparing and dropping a dragged-out file took and the left mouse button's state, and a dialog jump skipped because the dialog isn't in front

### Fixes
- Copying an image in WeChat and similar programs no longer shows "ALTRun ran into an unexpected error" (Can't open clipboard for reading): while the copying program still holds the clipboard, clipboard history reads it again a little later (at most 3 tries, then this copy isn't recorded), for images as for text, and the log says the clipboard was busy instead of blaming the folder. Copy, paste and the clipboard text commands say "Another program is using the clipboard. Try again in a moment." (#730)
- A network folder (`\\server\share` or a mapped network drive) among the app folders or file search folders no longer freezes ALTRun for about 20 seconds while its server is offline (a NAS switched off, away from the office network): at start-up, when watching folders and when rescanning, a network folder gets at most 0.5 s; one that doesn't answer is skipped and tried again every 30 s, and rescanned once it is back
- Search window: after a result row was clicked (e.g. the "New version" row at the top), the row now and then turned into an empty light gray bar (very visible in dark themes). The result list no longer keeps a selection of its own (#744)
- Dialog jump: dialogs that jump through their address bar (WeCom, for one) wait after Alt+D until the focus is really in the address bar (at most 1 s) before filling in the folder; the folder no longer lands in the file name box now and then (which these dialogs take as the item chosen) with the dialog staying where it was
- Preferences: holding ↓ to switch pages quickly could switch away from a page still being built, so its remaining controls (e.g. Scripts' "Scripts found") landed on the next page (e.g. Usage) and were missing from their own. A switch that comes during a build now only notes the newest page, which is built and shown once the current one is done
- Clipboard history: a very long entry (over 4,000 characters, kept in a file of its own) whose writing failed halfway (a full disk, say) no longer leaves a cut-off file that is read back short later; it is written whole at the next save
- Clipboard history: an image another program put on the clipboard whose header claims a larger size than its data (a malformed image) is no longer read as the header says (which could read past the data); that image isn't recorded
- Preferences → Custom Commands / Snippets / Web Search → Export to CSV: when `.csv` is added to a name typed without an extension and a file of that name exists, it asks before replacing it; the export writes the whole new file first, so a failed write leaves the old file as it was
- `F3` on a script in the search window no longer makes the window disappear, reappear and disappear again: the script is edited in the outside editor and the search window stays hidden (as with `Ctrl+E`)
- Preferences → Keyboard: while Caps Lock doesn't switch the input method, the description under "Also in windows running as administrator" takes one line, without an empty line under it; with a switch mode chosen it grows and the settings below move down
- Preferences → Scripts: the description of the selected script under the list is no longer cut off at the third line; a long one grows down (the note below moves with it) up to the buttons at the bottom, and when it still doesn't fit, hovering over it shows the whole text

### Removed
- The media and volume system commands (`MediaPlayPause` `MediaNext` `MediaPrev` `MediaStop` `Mute` `VolumeUp` `VolumeDown`): rarely used and not about searching and launching, they moved to the Media Keys script above. Custom hotkeys set for them keep working once the script is in the scripts folder (the script's same action runs); without it a notice says where the command went, and Preferences → Hotkeys shows them in red. These items are no longer listed among the pinned and recent items
- Preferences → Appearance → **Copy as Custom Theme...**: use **Edit Online...** instead (start from any theme, with a live preview), then **Import Theme...**; for writing a theme file by hand see the Themes page of the Wiki. Theme files made with it still work

---

### 中文说明

**全拼搜索, 更整齐的偏好设置**: 中文名称除了首字母, 也可以用全拼找 (`weixin`, `wxin`, `w xin` 都能找到 微信), 还能按词分开找, `zj jia` 能找到 中交路建. 偏好设置的每一页都改成了分节排版: 只在另一个选项打开时才有用的选项缩进到它下面, 没打开时变灰; 计算器, 脚本, 一键加日期, 对话框快速跳转和剪贴板历史在页顶有了开关. 网站新增主题生成器, 可以在线编辑主题, 实时预览, 一步导入. 在微信里复制图片不再弹出意外错误, 网络文件夹离线时不再让 ALTRun 卡住约 20 秒, 剪贴板历史很多时保存快了约 5 倍.

VirusTotal: 0 / 69 ([报告](https://www.virustotal.com/gui/file/9e16717af1b16a767486894b3e655a50a6756c276d05673203ccdae9205f7fb7))

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 系统命令里的媒体和音量命令移到了 Media Keys 脚本 (见 "移除"): 为它们设的热键, 把脚本放进脚本文件夹后照常可用

#### 新增
- 中文名称可以用全拼找: 每个字打完整拼音或只打前几个字母, 随意混用, 空格忽略, 多音字的每个读音都算, 例如 `weixin`, `wxin`, `weix`, `w xin` 都能找到 微信, `zhangcheng` 也能找到 长城; ü 打 `v`. 不做容错 (`win` 找不到), 打的字要在名称里挨着. 几个词连不成一串时, 每个词也可以按首字母或名称里任意位置的全拼找 (和 `st co` 找到 Visual Studio Code 一样), 例如 `zj jia` 能找到 中交路建, 排在连成一串的结果后面. 范围: 应用, 自定义命令, 脚本和脚本结果, 窗口, 书签, 系统命令, 操作面板和内置文件索引 (Everything 找到的文件仍由 Everything 匹配); 高亮标出打到的字. 详见 Wiki [怎样匹配](https://github.com/zhugecaomao/ALTRun/wiki/Usage-zh#全拼) (#667)
- 网站加 [主题生成器](https://zhugecaomao.github.io/ALTRun/theme.html): 从内置主题或自己的主题文件开始, 改字体, 字号, 尺寸和颜色, 实时预览, 下载主题文件 (#727)
- 偏好设置 → 外观 → 自定义主题 加 **在线编辑...**: 用浏览器打开主题生成器并载入选中的主题 (自定义主题载入它的文件内容, 内置主题作为起点); 主题内容放在网址 `#` 后面, 不发给网站服务器 (#727)
- 偏好设置 → 外观 → 自定义主题 加 **导入主题...**: 选一个主题文件 (例如主题生成器下载的), 起个名字, 复制到 `Themes` 文件夹并在主题列表里选中, 点 **确定** 生效; 读不了的文件 (JSON 有错误) 当场提示出错的行, 不导入; 同名主题先问要不要覆盖, 和内置主题同名时提示会代替它 (#727)
- 搜索框右边的 ALTRun 菜单图标可以不显示: 偏好设置 → 搜索窗口 → "在搜索框右边显示菜单图标" (默认显示); 不显示时搜索框伸到右边, 菜单里的偏好设置, 重新载入, 退出在托盘菜单里也有, 也可以在搜索框里输入命令 (#747)
- [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 新增 **Media Keys** 脚本 (`media`): 列出播放 / 暂停, 下一首, 上一首, 停止, 静音 / 取消静音, 音量加 / 减 (每次 10) 七项, 选中按 `Enter` 执行; 音量的三项显示当前音量, 执行后提示新的音量

#### 改进
- 偏好设置: 所有页面统一成分节排版, 标签, 勾选框和说明从同一条左边开始, 去掉左列的组标签. 只在另一个选项打开时才有用的选项缩进到它下面, 没打开时变灰: 例如 剪贴板 的 保存位置 / 也记录图片 / 保留图片数, 计算器 的 显示行数和结构参数 (原来一直可改), 文件搜索 的 匹配方式 / 最少字数, 文字片段 的 关键字前缀和不展开的窗口, 文件夹同步 的 搜索关键字, 键盘 的 大写锁定提示 / 在管理员窗口里也生效
- 偏好设置: 计算器, 脚本, 一键加日期, 对话框快速跳转 (Quick Switch), 剪贴板历史 的页顶加了开关; 在 功能 页上也有的, 是同一个设置, 两边同步. 关掉时下面的设置变灰 (计算器的 "清空..." 和剪贴板的 "立即清空历史" 仍可用). 功能 页上功能关掉时, 它的选项也变灰
- 偏好设置 → 剪贴板历史: 剪贴板历史在 功能 页关着时, 这一页的设置 (包括热键) 都不起作用, 现在会变灰, 并在热键下面写明原因; "立即清空历史" 仍可使用 (#751)
- 偏好设置的其它调整: 自定义热键 页上面的列表加了标题; 内容类型 页分 热键 / 内容类型 两节, 测试框的说明和结果放到标签下面; "清除使用统计" 放到表格下面, 和表格左边对齐; 外观 的 "恢复默认位置" 放到 "拖动窗口后记住位置" 下面, 只在保存的位置不是默认位置时可以点; 文件搜索 的 "文件搜索结果数" 放到 "普通结果中也显示文件" 上面; 通用 页去掉 开机自动启动 / 添加到开始菜单 / 自动检查更新 的说明 (细节在 Wiki); 剪贴板 "保存位置" 的 "Data 文件夹" 改名为 "ALTRun Data 文件夹"
- 剪贴板历史保存更快: 每次复制后只重新转换有变化的条目, 保存大的 JSON 文件时先一次留够空间; 历史有 10000 条时每次保存从约 1 秒降到约 0.2 秒, 1000 条从约 65 毫秒降到约 15 毫秒 (保存时界面卡住的时间相应变短)
- 后台任务一次占用超过 1 秒后, 重新安装键盘钩子 (和睡眠唤醒后一样), 免得 Windows 移除了钩子导致热键, 片段展开, CapsLock 失效
- 搜索窗口里在脚本上按 `F3` (以及实时结果脚本出错那一行上按 `Enter`) 编辑脚本, 和在 偏好设置 → 脚本 里双击一样: 用 Windows 为这种文件登记的编辑程序 (右键菜单里的 "编辑"), 没有登记时才用记事本; 以前总是用记事本
- [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 的 **Translate** 脚本 (`fy`) 不用 key 也能翻译: 没有 DeepL key 时用免费的 MyMemory (每个网络每天有额度, 在用户环境变量 `MYMEMORY_EMAIL` 里写上邮箱能提高), DeepL 本月额度用完时也自动改用它; 想用 DeepL, 输入 `fy` 选 "设置 DeepL API key" 按回车, 粘贴 key 即可 (先向 DeepL 检查, 再存进用户环境变量, ALTRun 不保存). 有假名的文字按日文处理, 不再当成中文. 不用 key 的想法来自 sfcboy 投稿的 #585, 谢谢
- 调试日志多记几项, 方便查偶发的问题: 鼠标单击 / 右键 / 拖动结果时列表的选中状态和焦点, 拖出文件时准备和拖放各用了多久, 鼠标左键的状态, 以及对话框不在最前面而没有跳转

#### 修复
- 在微信等程序里复制图片时, 不再弹出 "ALTRun 遇到意外错误: Can't open clipboard for reading": 复制的程序还占着剪贴板时, 剪贴板历史过一会儿再读 (最多 3 次, 还读不到就不记录这一次), 图片和文字一样; 日志也写明是剪贴板被占用, 不再说成文件夹写不了. 复制, 粘贴, 转换剪贴板文字等命令遇到剪贴板被占用时, 提示 "剪贴板正被其他程序占用, 请稍后再试" (#730)
- 应用文件夹或文件搜索范围里有网络文件夹 (`\\服务器\共享` 或映射的网络驱动器) 时, 服务器不在线 (NAS 关机, 离开公司网络) 不再让 ALTRun 卡住约 20 秒: 启动, 监视文件夹和重新扫描时, 网络文件夹最多等 0.5 秒, 不回应就先跳过, 每 30 秒再试一次, 回来后自动重新扫描
- 搜索窗口: 用鼠标点过某一行结果 (例如第一行的 "发现新版本" 提示) 后, 这一行偶尔变成一条没有文字的浅灰色空白条 (深色主题下很显眼). 结果列表不再保留自己的选中状态 (#744)
- 对话框跳转: 用地址栏跳转的对话框 (例如企业微信), 按 Alt+D 后等焦点真正进入地址栏再填入文件夹 (最多 1 秒), 不再偶尔把文件夹填进文件名框 (这类对话框会把它当作选中的项目), 对话框停在原文件夹
- 偏好设置: 按住 ↓ 快速切换页面时, 一页还没建完又切到下一页, 前一页剩下的控件 (例如 脚本 页的 "找到的脚本") 跑到了后一页 (例如 使用统计 页) 上, 原来那页反而少了. 现在建页时来的切换只记下最新的页, 当前页建完后再建并显示它
- 剪贴板历史: 很长的条目 (超过 4000 字, 单独存成文件) 写到一半失败时 (例如磁盘满), 不再留下截断的文件, 以后读回来少一截; 这次没写成的下次保存时完整写入
- 剪贴板历史: 别的程序放到剪贴板上的图片, 如果图片头写的尺寸比实际数据大 (格式有问题), 不再照着头去读 (可能读到数据外面), 这张图片不记录
- 偏好设置 → 自定义命令 / 文字片段 / 网页搜索 → 导出到 CSV: 文件名没写扩展名, 自动补上 `.csv` 后和已有文件同名时, 先问是否覆盖; 导出先写完整的新文件再替换, 写失败时原来的文件保持不变
- 在搜索窗口里对脚本按 `F3` 后, 搜索窗口不再消失一下又出现再消失: 脚本在外部编辑器里编辑, 搜索窗口隐藏后不再重新显示 (和 `Ctrl+E` 一样)
- 偏好设置 → 键盘: CapsLock 不切换输入法时, "在管理员窗口里也生效" 下面的说明只有一行, 不再多空一行; 选了切换方式后说明变长, 下面的设置跟着下移
- 偏好设置 → 脚本: 列表下面选中脚本的说明不再截在第 3 行; 说明长时往下长 (下面的注释跟着下移), 最多到底部按钮上方, 还放不下时鼠标停在上面显示全文

#### 移除
- 系统命令里的媒体和音量命令 (`MediaPlayPause` `MediaNext` `MediaPrev` `MediaStop` `Mute` `VolumeUp` `VolumeDown`): 很少用到, 也不属于搜索和启动, 移到上面的 Media Keys 脚本. 为这些命令设的自定义热键, 把脚本放进脚本文件夹后照常可用 (运行脚本里同样的操作); 没有脚本时提示命令去了哪里, 偏好设置 → 热键里显示为红色. 置顶和最近使用里的这几项不再列出
- 偏好设置 → 外观 的 **复制为自定义主题...**: 改用 **在线编辑...** (从任何主题开始改, 有实时预览), 改好后 **导入主题...**; 想手写主题文件见 Wiki 主题页. 用它生成的主题文件照常能用

## [2026.11.30]

### Summary

**Frequently used items, and bulk import / export**: the empty search box can list the items you open most, and custom commands and web searches can be imported from a spreadsheet or a CSV / TSV file and exported, as snippets can. The built-in Windows tools (Command Prompt, PowerShell, Registry Editor, Services...) can run as administrator, the terminal can be any program with arguments (a portable pwsh, say), a single click can open a result, and the right-click menu has Explorer's access keys. Built with AutoHotkey v2.0.33, which fixes its pattern-matching bug with fullwidth text: fewer antivirus false alarms and a smaller ALTRun.exe. The dialogs' folder panel no longer covers the title bar of a maximized dialog, and the folder sync editor fits on a 1366×768 screen.

VirusTotal: 0 / 66 ([report](https://www.virustotal.com/gui/file/cc282c02e0bea9bfa4ebbc6413bf0520a0a2eb4ad160fc1c84775dfbae774adc))

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`

### New
- The empty search box can list "Frequently used items": items opened at least twice, the most opened first, after the pinned ones and before the recent ones, each shown once. Turn it on in Preferences → Search Window → Empty search box → "Show frequently used items"; how many is settable (5 by default). Recent items now keep 50 entries, and the 20 most opened are never pushed out; "Clear..." starts the counts again (#670)
- Custom commands and web searches can be imported and exported in bulk, as snippets can: "More ▾" on their Preferences page → "Import from a table..." (paste cells from Excel, or read a CSV / TSV file) / "Export to CSV...". A row with the name of an existing entry updates it, the others are added. Custom command columns: Name | Type | Target | Arguments | Keyword (an updated command keeps its hotkeys and content types); web search columns: Name | Keyword | URL | Id | Icon (a new engine without an Id gets one from its keyword). "Add Built-ins" on the Web Search page moved into "More ▾" (#691)
- The built-in Windows tools that are programs or management consoles (Command Prompt, PowerShell, Task Manager, Registry Editor, Services, Device Manager, the Control Panel items...) can run as administrator: Ctrl+Shift+Enter, or "Run as Administrator" in the action panel. Not File Explorer, Windows Settings, the Recycle Bin, This PC, Devices and Printers (#158)
- Preferences → Search Window: new option "Open a result with a single click" (off by default): a click on a result runs it, like Enter; dragging a file out still works. With a double-click habit, the second click would land on the window that opened, so a double-click stays the default (#668)
- The search window's right-click menu has Explorer's access keys: Open O, Copy File C, Cut File T, Move to Recycle Bin D (Delete when there is no such item), Properties R; Chinese and Japanese show them as "属性(R)". The keys are fixed (#690)
- Preferences → Dialog Panel: new option "Favorites menu: don't list subfolders" (off by default). On, each favorite in the star menu is one item: a click jumps there, nothing opens when the mouse moves over it, and no folder is read (no wait for a hard disk to spin up) (#687)
- The scripts folder also takes `.ah2` files: AutoHotkey v2 scripts, run like `.ahk` with ALTRun's own AutoHotkey, with `@altrun.xxx` settings and live results (#689)
- Preferences → Custom Commands: right-click a command → "Duplicate...": the edit dialog opens with a copy (a number added to the name, no keyword, no hotkey), saved as a new command (#695)

### Improvements
- Built with AutoHotkey v2.0.33, which fixes bugs ALTRun ran into: its pattern matching failed on text that starts with a fullwidth character (`，（Ａ`) or ends with a compatibility ideograph such as `﨑` (the cause of the "PCRE execution error" worked around in 2026.11.26), and checking for administrator rights locked the Windows service manager for a moment. It also brings fewer antivirus false alarms (the same code built with v2.0.33 is 0 / 68 on VirusTotal, with v2.0.32 1 / 68), and ALTRun.exe is about 8% smaller (2.3 MB → 2.1 MB)
- Preferences → Features → Terminal → Shell: besides picking from the list, enter a program's full path and arguments, e.g. `H:\Portable\pwsh\pwsh.exe -NoProfile`; cmd / powershell / pwsh / wt are recognized by the file name, and the `>` command and "Open Terminal Here" both use it. A portable pwsh that isn't in PATH works now; when the program doesn't start, the message names it and where to change it (#688)
- Arke: reading the current folder no longer makes Arke send the files selected in every pane (needs Arke 0.9.1), so dialog jumps, the folder panel and Open Terminal Here stay fast with thousands of files selected; older Arke versions work as before (#564)
- With that fix, text that starts with a fullwidth character (`，（Ａ`) or ends with a compatibility ideograph such as `﨑` no longer takes ALTRun's detour in pattern matching, and rules that need such a character right at the start or end match now; an emoji cut in half is still handled as before, without an error

### Fixes
- Folder panel of file dialogs: on a maximized (or very tall) dialog, the panel's search box over the title bar no longer covers all of it: half the dialog's width, centered, so the title and the minimize / maximize / close buttons show, and the dialog can be dragged or restored with a double-click (#693)
- Folder panel of file dialogs: after the dialog is maximized, restored or snapped (Win+arrow keys), the panel follows instead of staying behind over the file list (#693)
- Preferences → Folder Sync: the task editor has two tabs, "General" and "Advanced" (Ctrl+PgDn / Ctrl+PgUp), and fits on a 1366×768 screen (at 125% scaling too), so OK / Cancel are no longer off the screen; when a problem found on saving is on the other tab, it switches there (#692)
- ALTRun's dialogs (edit windows, hotkeys, command picker...) that open partly off the screen are moved back into the work area (#692)
- Text with half an emoji or a rare character left on its own (half a surrogate pair, e.g. from cut text or some file names) could make search, highlighting and text tools show "PCRE execution error" (error -11, on every AutoHotkey version): handled as usual now
- Selected or copied text that starts with a dash (`-`, also `–` `—` `―`) is no longer passed to PowerShell scripts run with `-File` (.ps1 files in the scripts folder, and custom commands with `-File ... {query}`): PowerShell takes it as a parameter name, e.g. `-Out:C:\x.txt` would set the script's `-Out` parameter, and `--` doesn't help. The action panel says why and how to change it (use `-Command` with `{query}` in single quotes); text typed after the keyword is passed as is
- Folder panel of file dialogs: after closing the ☆ menu or the right-click menu with Esc (or by clicking elsewhere), now and then the dialog didn't get the focus back, typing did nothing and the panel was gone. While a menu is open the panel and dialog now stay as they are, and closing it returns to the dialog
- Folder panel of file dialogs: when a dialog was maximized and quickly restored, the panel sometimes stayed on the title bar instead of going back below the dialog
- Automatic switching (jumping when you switch from a file manager to a file dialog): switching to Explorer and back quickly right after a dialog opened (while ALTRun's first jump runs, which can take 1 to 2 seconds) sometimes didn't jump; the windows that came to the front meanwhile are noted and checked now
- Preferences: switching pages quickly (holding ↓ or clicking fast) interrupted a page that was still being built, so some of its controls went to another page and "This local variable has not been assigned a value" could show. A page is now finished before the next switch
- [Script library](https://zhugecaomao.github.io/ALTRun/#scripts) scripts run again before the last run ended (two quick hotkey presses) no longer show AutoHotkey's "An older instance of this script is already running" prompt: they all have `#SingleInstance Off`. PT Tools, SPF2M and Delayed Start, run again while open, now bring their window to the front as designed. Download the scripts again to get this
- Scripts that show their output: when the text can't be written to a temporary file (disk full, the temporary folder not writable), a notification says "Can't write the output to a file" and why, instead of AutoHotkey's error dialog
- Arke: while ALTRun waits for Arke's reply, a WM_COPYDATA message in the same format ("ARKE") from another program is no longer taken for the reply; only the Arke window asked is listened to

---

### 中文说明

**常用的项目, 批量导入 / 导出**: 空搜索框可以列出最常打开的项目; 自定义命令和网页搜索可以像文字片段一样从表格或 CSV / TSV 文件导入, 也可以导出. 内置的 Windows 工具 (命令提示符, PowerShell, 注册表编辑器, 服务等) 可以以管理员身份运行, 终端可以是任何程序加参数 (例如便携版 pwsh), 可以单击打开结果, 右键菜单有了和资源管理器一样的单键. 改用 AutoHotkey v2.0.33 编译, 它修好了全角文字的正则错误: 杀毒软件误报更少, ALTRun.exe 更小. 对话框最大化时文件夹面板不再盖住标题栏, 文件夹同步的编辑窗口在 1366×768 的屏幕上能完整显示.

VirusTotal: 0 / 66 ([报告](https://www.virustotal.com/gui/file/cc282c02e0bea9bfa4ebbc6413bf0520a0a2eb4ad160fc1c84775dfbae774adc))

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`

#### 新增
- 空搜索框可以列出 "常用的项目": 打开过至少两次的项目按打开次数排, 排在置顶的后面、最近使用的前面, 重复的只显示一次; 在 偏好设置 → 搜索窗口 → 空搜索框 勾 "显示常用的项目", 条数可设 (默认 5). 最近使用改为保留 50 个, 打开次数最多的 20 个不会被挤掉; "清空..." 也会让次数重新计算 (#670)
- 自定义命令和网页搜索可以批量导入 / 导出, 和文字片段一样: 偏好设置里那一页的 "更多 ▾" → "从表格导入..." (粘贴 Excel 的单元格, 或读取 CSV / TSV 文件) / "导出为 CSV...". 名称相同的会更新, 其它的加在后面; 自定义命令的列是 名称 | 类型 | 目标 | 参数 | 关键字, 已有命令的热键和内容类型保留; 网页搜索的列是 名称 | 关键字 | 网址 | Id | 图标, 新的引擎没有 Id 时按关键字生成. 网页搜索页的 "添加内置项" 移到了 "更多 ▾" 里 (#691)
- 内置的 Windows 工具里是程序或管理控制台的 (命令提示符, PowerShell, 任务管理器, 注册表编辑器, 服务, 设备管理器, 控制面板各项等) 也可以以管理员身份运行: Ctrl+Shift+Enter, 或在操作面板里选 "以管理员身份运行"; 文件资源管理器, Windows 设置, 回收站, 此电脑, 设备和打印机除外 (#158)
- 偏好设置 → 搜索窗口: 新选项 "单击打开结果" (默认关), 打开后单击搜索结果就执行, 和按 Enter 一样; 拖出文件不受影响. 习惯双击的话, 第二下会点到打开的那个窗口上, 所以默认仍是双击 (#668)
- 搜索窗口的右键菜单有了单键, 和资源管理器一样: 打开 O, 复制文件 C, 剪切文件 T, 移到回收站 D (没有这一项时是删除), 属性 R, 菜单里显示成 "属性(R)" 这样. 按键是固定的 (#690)
- 偏好设置 → 对话框面板: 新选项 "收藏菜单不展开子文件夹" (默认关). 打开后星形菜单里每个收藏只有一项, 点一下直接跳过去, 鼠标移上去不会弹出子菜单, 也不读子文件夹 (机械硬盘上点开菜单不用等) (#687)
- 脚本文件夹也认 `.ah2` 文件: 按 AutoHotkey v2 脚本处理, 和 `.ahk` 一样用 ALTRun 自带的 AutoHotkey 运行, 也支持 `@altrun.xxx` 设置和实时结果 (#689)
- 偏好设置 → 自定义命令: 在命令上右键 → "复制一份...", 打开编辑对话框, 内容是这条命令的副本 (名称加编号, 关键字留空, 不带热键), 改好后保存为新命令 (#695)

#### 改进
- 改用 AutoHotkey v2.0.33, 它修好了 ALTRun 遇到的错误: 文字以全角字符 (`，（Ａ`) 开头或以 `﨑` 等兼容汉字结尾时正则匹配出错 (2026.11.26 绕开的 "PCRE execution error" 的根源); 判断是否有管理员权限时会短暂锁住 Windows 的服务管理器. 另外被杀毒软件误报的情况更少 (同一份代码, 用 v2.0.33 编译在 VirusTotal 上 0 / 68, 用 v2.0.32 是 1 / 68), ALTRun.exe 小了约 8% (2.3 MB → 2.1 MB)
- 偏好设置 → 功能 → 终端 → 终端程序: 除了从列表里选, 也可以直接填程序的完整路径和参数, 例如 `H:\Portable\pwsh\pwsh.exe -NoProfile`; 按文件名认 cmd / powershell / pwsh / wt, `>` 命令和 "在此处打开终端" 都用它. 不在 PATH 里的便携版 pwsh 也能用了; 程序启动不了时提示是哪个程序、在哪里改 (#688)
- Arke: 读取当前文件夹时不再让 Arke 返回所有窗格选中的文件 (需要 Arke 0.9.1), 选中几千个文件时对话框跳转、文件夹面板、在此处打开终端也很快; 更早的 Arke 照旧可用 (#564)
- 有了这个修复, 以全角字符 (如 `，（Ａ`) 开头或以 `﨑` 等兼容汉字结尾的文字, 正则匹配不再绕路, 要求开头 / 结尾正好是这类字符的规则也能匹配上; 被切成两半的 emoji 仍按原来的办法处理, 不会报错

#### 修复
- 对话框跳转: 对话框最大化 (或很高) 时, 文件夹面板的搜索框盖在标题栏上, 不再占满整个标题栏: 只占对话框一半宽, 放在中间, 标题栏两端的标题和最小化 / 最大化 / 关闭按钮露出来, 可以拖动对话框、双击标题栏还原 (#693)
- 对话框跳转: 对话框最大化、还原或贴边 (Win+方向键) 后, 文件夹面板会跟过去, 不再留在原处盖住文件列表 (#693)
- 偏好设置 → 文件夹同步: 任务编辑窗口分成 "常规" 和 "高级" 两页 (Ctrl+PgDn / Ctrl+PgUp 切换), 在 1366×768 的屏幕上 (125% 缩放也行) 能完整显示, 确定 / 取消不再被挡在屏幕外; 保存时发现的问题在另一页时, 会切到那一页 (#692)
- ALTRun 的对话框 (编辑窗口, 热键, 选择命令等) 打开时如果超出屏幕, 会移回屏幕上的可用区域 (#692)
- 文字里有孤立的半个 emoji 或罕用字 (代理项只剩一半, 例如来自截断的文字或个别文件名) 时, 搜索、高亮、文字处理等可能弹出 "PCRE execution error" (错误码 -11, AutoHotkey 各版本都会): 现在照常处理
- 选中的内容或剪贴板里的文字以短横线 (`-`, 也包括 `–` `—` `―`) 开头时, 不再传给用 `-File` 运行的 PowerShell 脚本 (脚本文件夹里的 .ps1, 以及写了 `-File ... {query}` 的自定义命令): PowerShell 会把它当成脚本的参数名, 例如 `-Out:C:\x.txt` 会改掉脚本 `-Out` 参数的值, 加 `--` 也没用. 动作面板里显示原因和改法 (改用 `-Command` 并把 `{query}` 放在单引号中); 在关键字后面自己输入的照原样传
- 文件对话框的文件夹面板: 用 Esc (或点别处) 关掉 ☆ 菜单或右键菜单后, 偶尔没有回到对话框, 打字没有反应, 面板也不见了. 现在菜单打开期间面板和对话框保持不变, 关掉菜单后回到对话框
- 文件对话框的文件夹面板: 对话框最大化后很快又还原, 面板偶尔留在标题栏上, 没有回到对话框下面
- 自动切换 (从文件管理器切到文件对话框时跳过去): 对话框刚打开时 (ALTRun 正在做第一次跳转, 这一步有时要 1 到 2 秒) 很快切到 Explorer 再切回来, 偶尔不跳; 现在这段时间里来过前台的窗口都记下来, 检查时补上
- 偏好设置里快速切换页面 (按住 ↓ 或连续点击) 时, 一个页面还没建好就被下一次切换打断, 后半部分的控件会算到另一个页面上, 偶尔报错 "This local variable has not been assigned a value". 现在一个页面建完才处理下一次切换
- [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 的脚本在上一次还没结束时又运行 (例如很快按两次热键), 不再弹出 AutoHotkey 的 "An older instance of this script is already running" 提示: 都加了 `#SingleInstance Off`. PT 工具箱, SPF2M 和延迟启动已经打开时再运行, 现在像原来设计的那样把打开的窗口调到前台. 已经下载的脚本要重新下载才有这个改动
- 显示输出的脚本: 输出写不进临时文件 (磁盘满, 临时文件夹不能写) 时, 不再弹出 AutoHotkey 的错误对话框, 改为通知 "无法把输出写到文件" 和原因
- Arke: 等 Arke 回复时, 别的程序发来同样格式 ("ARKE") 的 WM_COPYDATA 消息不再被当成回复, 只收被问的那个 Arke 窗口发回的

## [2026.11.26]

### Summary

**No more "PCRE execution error" with Chinese, Japanese or fullwidth text**: text that starts with a fullwidth character (`（` `，` `Ａ`) or ends with a character such as `﨑` could show this error in many places, including saving snippets, custom commands and other settings (the save failed), scanning apps, file dialogs and paths. The cause was a bug in AutoHotkey v2.0.32, which ALTRun is written in and which 2026.11.25 was the first release built with; ALTRun now works around it in every place. **App search finds shortcuts placed right in the Start menu** (UniGetUI and other installers put theirs there), not only those in its Programs folder. Also: Open Terminal Here's "no folder" message names all four supported file managers, and two descriptions in Preferences → General are shorter.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- Existing settings keep their list of app folders: to find shortcuts placed right in the Start menu, add the lines `A_StartMenu` and `A_StartMenuCommon` to Preferences → Applications → "Folders", click Apply, then Rebuild Index (new installations have them already) (#673)

### Improvements
- Preferences → General: the descriptions under "File manager" and "Open folders in a new tab" fit in two lines each

### Fixes
- "PCRE execution error" when text starts with fullwidth punctuation or letters (`，` `（` `！` `Ａ` `１`), halfwidth katakana or `�`, or ends with a CJK compatibility ideograph such as `﨑`: a bug in AutoHotkey v2.0.32 (confirmed by its author on the AutoHotkey forum, no fixed version yet) makes its regular expression functions fail when the first or last character is one of these. 2026.11.25 was the first release built with v2.0.32; 2026.11.23 and earlier use v2.0.31 and don't have the problem. It showed up in many places: saving snippets, custom command names and other settings or data with such text (the save failed), scanning apps whose shortcut names start that way, the actions for selected text with several lines, highlighting and searching such titles (apps, clipboard history, snippets), the calculator and unit conversion, file search, adding dates to file names, copying a theme or naming a sync job that way, paths ending with a folder such as `山﨑` (file search exclusions, Explorer / Arke / Recent folders), file dialog titles and process names. 2026.11.25 fixed only the emoji case; now every place handles it, and a test keeps new code from bringing it back (#653, #675)
- App search missed shortcuts placed right in the Start menu (not in its Programs folder), for example UniGetUI's. New installations also index `A_StartMenu` / `A_StartMenuCommon`; a listed folder inside another listed folder is scanned only once, with its own subfolder depth, also when it is written as a short (8.3) path. For existing settings see Upgrade (#673)
- Open Terminal Here when no folder is found: the message named only Explorer and Total Commander; now it names all four supported file managers (Total Commander, Directory Opus, Arke and File Explorer)

---

### 中文说明

**中日文和全角文字不再报 "PCRE execution error"**: 文字以全角字符 (`（` `，` `Ａ`) 开头, 或以 `﨑` 这类字结尾时, 很多地方会弹出这个错误, 包括保存片段、自定义命令和其他设置 (保存会失败)、扫描应用、文件对话框和路径. 原因是 ALTRun 所用的 AutoHotkey v2.0.32 有个 bug, 2026.11.25 是第一个用它构建的版本; 现在 ALTRun 在所有地方都绕开了它. **应用搜索能找到直接放在开始菜单里的快捷方式** (UniGetUI 等安装程序会放在那里), 不再只扫开始菜单的 "程序" 文件夹. 另外: "在终端打开当前文件夹" 找不到文件夹时的提示写全了支持的四个文件管理器, 偏好设置 → 通用里的两段说明更短了.

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 已有设置里的应用文件夹列表不会自动改: 要搜到直接放在开始菜单里的快捷方式, 在 偏好设置 → 应用搜索 → "文件夹" 里加 `A_StartMenu` 和 `A_StartMenuCommon` 两行, 点 "应用", 再点 "重建索引" (新安装已经包含) (#673)

#### 改进
- 偏好设置 → 通用: "文件管理器" 和 "在新标签页打开文件夹" 下面的说明各精简到两行

#### 修复
- 文字以全角标点或字母 (`，` `（` `！` `Ａ` `１`)、半角片假名、`�` 开头, 或以 `﨑` 等兼容汉字结尾时会弹出 "PCRE execution error": AutoHotkey v2.0.32 的 bug (作者已在 AutoHotkey 论坛确认, 还没有修复版) 让它的正则函数在第一个或最后一个字符是这些字符时出错. 2026.11.25 是第一个用 v2.0.32 构建的版本, 2026.11.23 及更早的版本用 v2.0.31, 没有这个问题. 出现的地方很多: 保存含这类文字的片段、自定义命令名和其他设置或数据 (保存失败)、扫描以这类字符开头的快捷方式、选中多行文字后的 "选中内容的操作"、这类标题的高亮和搜索 (应用、剪贴板历史、片段)、计算器和单位换算、文件搜索、在文件名上加日期、复制主题或给同步任务起这样的名字、以 `山﨑` 这类文件夹结尾的路径 (文件搜索排除规则、资源管理器 / Arke / 最近文件夹)、文件对话框标题和进程名. 2026.11.25 只修了 emoji 的情况; 现在所有地方都处理好了, 并加了测试防止新代码再出现 (#653, #675)
- 应用搜索漏掉直接放在开始菜单里 (不在 "程序" 文件夹里) 的快捷方式, 例如 UniGetUI 的. 新安装默认也扫 `A_StartMenu` / `A_StartMenuCommon`; 一个列出的文件夹在另一个列出的文件夹里时只扫一次, 子文件夹深度从它自己算起, 写成短路径 (8.3) 时也一样. 已有设置见 "升级" (#673)
- "在终端打开当前文件夹" 找不到文件夹时, 提示里只写了资源管理器和 Total Commander, 现在写全支持的四个: Total Commander、Directory Opus、Arke 和资源管理器

## [2026.11.25]

### Summary

**Arke file manager support**: Open / Save dialogs jump to the folder of Arke's current pane (`Ctrl+G`, automatic jumps, the folder panel), and folders open in Arke tabs. **Search in Everything** with `Ctrl+F` hands what you typed to Everything's own window for sorting and filtering. **Web searches can open several pages at once**, and **custom commands take a default value** (`{query|127.0.0.1}`) or the clipboard text (`{query|clipboard}`). The calculator can **remember calculations** (off by default) and copy "expression = result". Snippets can press real Enter / Tab keys (`{enter}`, `{tab}`), the clipboard history's text items get the commands of their content type in the → panel, and lists in Preferences can be reordered with `Alt+↑` / `Alt+↓`. Quick Switch fills the target folder of WinRAR and 7-Zip extract windows. Fixes: currency conversion now covers about 160 currencies (TWD and more), searching `clip` no longer shows "PCRE execution error" again and again when the clipboard history has emoji, snippets expand correctly in Windows 11 Notepad, WeCom's Send File dialog no longer adds the folder to the chat, and Scoop installs no longer get two ALTRun entries in the Start menu.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- The settings file is upgraded to version 8 the first time this version starts: the old file is backed up as `Data\ALTRun.v7.backup.json` and a message says so once. `SelectionTypes` in `ALTRun.json` and a custom command's `Selection` are renamed `ContentTypes`, as "Content Types" in the interface; `DelayedStart` and `Extensions.PTTools`, no longer used since Delayed Start and PT Tools became scripts, are removed. Going back to an older version and upgrading again is fine: when both names are there, `ContentTypes` wins and the old one is removed. `@altrun.selection` at the top of a script works as before and can also be written `@altrun.types` (#176)
- The upgrade also removes `ahk_exe 7zG.exe` from Quick Switch's "Never in" windows, so Quick Switch works in 7-Zip's extract window (new installations already had it removed) (#609), and adds ToDesk, Sunlogin, AnyDesk, TeamViewer and RustDesk to the windows snippets don't expand in (only the missing ones; your own entries stay, and an emptied list is left alone)

### New
- **Arke file manager** (0.8.0 or later, through its own interface, not the clipboard): in Open / Save dialogs `Ctrl+G`, automatic jumps and jumps when a dialog opens go to the folder of Arke's current pane; the dialog's folder panel lists the current pane of each Arke window, and the other pane in split view. "Open Terminal Here" and the actions panel's "Copy / Move to ... current folder" know Arke too. With the file manager set to `arke.exe` and "Open folders in a new tab" checked, folders open in a new tab of the Arke window used last, and "Reveal in File Manager" also selects the file. The description in Preferences and the new wiki page "File Managers" say what each file manager supports (#564)
- **Search in Everything**: press `Ctrl+F` in the search window to hand what you typed to Everything's own window, to filter there and sort by size or date; the actions panel (`→`) of a file or folder found by file search has it too. Keywords are turned into Everything's syntax (`folder budget` → `folder:budget`, `doc report` → `ext:doc;docx;... report`); with nothing typed it opens Everything; without Everything it uses Windows Search. See the wiki "File Search → Continue in Everything" (#566)
- **A web search can open several pages at once**: in Preferences → Web Search, write several lines in "URL", one address per line (at most 10); typing the keyword and a search term opens them all. The result shows the first address and how many more (#565)
- **Custom commands take `{query|default}`**, with the same rules as web searches: only the keyword (`ping`) + `Enter` completes to `ping `; the keyword and a space with nothing after it (`ping `) runs with the default, for example `/k ping {query|127.0.0.1}`; with an argument typed, that is used. `{query|clipboard}` uses the text on the clipboard (checked as selected text is for files, folders and command lines: with a line break, a double quote or characters cmd / PowerShell would read as code it doesn't run and says why); `{query|}` runs without an argument too, for example Notepad with `{query|}`: type `np ` to open Notepad at once. Run from a hotkey with nothing selected, a command with a default runs with it instead of opening the search window; the "Status" column no longer says `{query}` gets nothing for commands with a default (#611, #617)
- **Calculation history** (off by default, Preferences → Calculator → "Remember calculations (on Enter)"): when a result is used (`Enter` copies, `Ctrl+Enter` pastes, the actions panel) the calculation is remembered; not while typing, and not unit / base / date conversions or single numbers. Typing a calculation lists the newest few below the result ("Rows shown", 3 by default), `=` alone lists them all (at most 50); on a history row `Enter` copies the result, `Tab` puts the calculation back into the search box, `Ctrl+Del` deletes it; "Clear..." deletes all. Stored in `Data\CalcHistory.json`; calculator results don't go into Recent (thanks to @sfcboy for the idea, #583)
- Calculator: the actions panel (`→`) of a result or history row has "Copy Calculation", copying `12*(3+4) = 84` for notes and reports; only for real calculations with an operator (#583)
- Snippets: new placeholders `{enter}` / `{tab}` press a real Enter / Tab key there (after the text before it is pasted), for example the snippet `Arial{enter}` fills and confirms PowerPoint's font box, or `{tab}` fills several boxes of a form at once. Unlike a line break or tab in the text: a line break doesn't confirm a single-line box (#591)
- Quick Switch supports the extract windows of WinRAR and 7-Zip (WinRAR "Extraction path and options", 7-Zip "Extract", the 7-Zip File Manager's "Copy" / "Move"): `Ctrl+G` or the folder panel only fills the folder into the target path box, without pressing Enter or OK (that would start extracting at once), so you check the other options and click OK yourself; these windows never jump automatically. Preferences → Quick Switch → Works in → "WinRAR / 7-Zip extract windows (fills in the folder only)" (`ExtractDialogs`, on by default) (#609)
- Clipboard history: → on a text item opens the actions panel and lists, after Copy / Paste, the custom commands and scripts set for its content type (as when that text is selected), so text copied earlier needn't be found and selected again; `Enter` on the item still pastes (#653)
- Lists in Preferences (custom commands, content types, snippets, web search, custom hotkeys, folder sync) can be reordered: select a row and press `Alt+↑` / `Alt+↓`, or Move Up / Move Down in the right-click menu (with the shortcut shown); not while the list is filtered (#653)

### Improvements
- Selected text and clipboard history text with line breaks or double quotes can go to `.ahk` / `.ps1` / `.py` scripts too (ALTRun quotes the argument itself by Windows' rules, and it arrives as it is); `.bat` / `.cmd` go through cmd and still don't get it (#653)
- Explorer "Send to → ALTRun" with a shortcut: when the shortcut has arguments, a start-in folder other than the target's folder, or "Run as administrator", the shortcut itself is added, keeping these settings; other shortcuts still add the program they point to (#651)
- Actions panel: the hint next to "Copy File" / "Cut File" names the file manager used last (Arke, Directory Opus, Explorer...), no longer always "Then paste in Total Commander"; with no file manager open it says "Then paste in a folder" (#564)
- Calculator: `3×4`, `8÷2`, `2×(3+4)` give a result without `=` in front (before, only `*` `/` did); selecting such a calculation offers "= result" too. The letter `x` is not a multiplication sign, so `1920x1080` still searches files
- Web search: with `{query|}` (an empty default) the keyword and a space now open the address at once (`{query}` replaced by nothing); before, it still asked for a search term (#611)
- The custom command editor: the note below Arguments mentions `{query|clipboard}` (the text on the clipboard), as in web search; the wiki "Custom Commands" field table says target and arguments can use `{query}` and defaults, with a step-by-step example of a Ping command
- Dialog folder panel: a magnifier icon left of the search box (Windows' icon font, following the theme's colors; clicking it also goes to the search box)

### Fixes
- Currency conversion uses Frankfurter v2 rates and covers about 160 currencies, including the New Taiwan dollar (TWD) (before, only the ECB's 30); currencies can be written with Chinese names such as 新台幣 / 台幣 / 臺幣 / 美金; when rates are downloaded but have no such currency it says "No exchange rate for XXX", no longer that the rates haven't been downloaded yet (#649)
- With emoji in the clipboard history (or other result titles), searching `clip` and the like showed "PCRE execution error" again and again: highlighting the matched characters split the emoji in two. Emoji and CJK Extension B characters now count as one character, and a highlighting error no longer repeats on every repaint; shortened previews no longer cut an emoji in half, and "Reverse Text" keeps emoji whole (#653)
- Snippets in Windows 11 Notepad: pasting gave a lone `v`, and typing turned every character into the last one. The new Notepad reads keys later than they arrive, so a whole string of keys sent at once doesn't line up; in its text box keys are now sent one by one with a short pause (other programs unchanged). Pasting from the clipboard history too (#572)
- Quick Switch in WeCom's Send File dialog: jumping no longer adds the folder to the chat as a file to send; it uses the address bar (`Alt+D`, the path, Enter), with the whole path written at once instead of typed. A second click in the panel while a jump is still going waits until the first is done, so the two paths no longer run together. Other programs with the same problem can be added to `Extensions.QuickSwitch.AddressBarDialogs` in ALTRun.json (#600)
- Installed with Scoop, the Start menu had two ALTRun entries: Scoop's in "Scoop Apps", and ALTRun's own. With Scoop's shortcut there, ALTRun no longer creates its own and removes the one it made before at start (only its own); Preferences → General → "Add to Start menu" is greyed out with the reason, the setting itself kept. Scoop installs never updated themselves (they only point to `scoop update altrun`); the wiki says so now (#575)
- Preferences: switching pages fast (holding ↓ or clicking quickly) sometimes left part of another page's controls on the current page: a switch interrupted by the next one hid only half the page. Now the last switch wins and every other page's controls are hidden
- Preferences: the page list on the left sometimes had both scroll bars at once, hiding the last page (while laying out, the list's content was once 1 px taller than the list, and the scroll bars then never went away)
- Dialog folder panel: "Edit Favorites..." in the ☆ menu didn't open Preferences. The chosen item was handled after the menu closed, when the menu was already freed and the choice lost; now it runs right after the menu closes (the other ☆ menu items too)

---

### 中文说明

**支持 Arke 文件管理器**: 打开 / 保存对话框能跳到 Arke 当前窗格的文件夹 (`Ctrl+G`, 自动跳转, 文件夹面板), 文件夹也能在 Arke 的标签页里打开. **在 Everything 中搜索**: 按 `Ctrl+F` 把输入的内容交给 Everything 自己的窗口, 在那里排序和筛选. **网页搜索可以一次打开几个网页**, **自定义命令可以写默认值** (`{query|127.0.0.1}`) 或用剪贴板里的文字 (`{query|clipboard}`). 计算器能**记住计算** (默认关), 也能复制 "算式 = 结果". 文字片段能真的按 Enter / Tab 键 (`{enter}`, `{tab}`), 剪贴板历史的文字项在 → 面板里列出它的内容类型的命令, 偏好设置的列表可以用 `Alt+↑` / `Alt+↓` 调整顺序. Quick Switch 能给 WinRAR 和 7-Zip 的解压窗口填目标文件夹. 修复: 货币换算支持约 160 种货币 (包括新台币), 剪贴板历史里有 emoji 时搜索 `clip` 不再反复弹出 "PCRE execution error", Windows 11 记事本里文字片段正常展开, 企业微信的发送文件对话框不再把文件夹加到聊天里, 用 Scoop 安装时开始菜单不再有两个 ALTRun.

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 第一次启动这个版本时设置文件升级到版本 8: 原来的文件备份为 `Data\ALTRun.v7.backup.json`, 并提示一次. `ALTRun.json` 里的 `SelectionTypes` 和自定义命令的 `Selection` 改名 `ContentTypes`, 和界面上的 "内容类型" 一致; 延迟启动和 PT 工具箱改成脚本后不再使用的 `DelayedStart` 和 `Extensions.PTTools` 删掉. 退回旧版后再升级回来也没问题: 两个名字都在时以 `ContentTypes` 为准, 旧的删掉. 脚本开头的 `@altrun.selection` 照常可用, 也可以写成 `@altrun.types` (#176)
- 升级时还会: 从 Quick Switch "不生效的窗口" 去掉 `ahk_exe 7zG.exe`, 7-Zip 的解压窗口也能用 Quick Switch 了 (新安装早已去掉) (#609); 文字片段 "不展开的窗口" 补上 ToDesk, 向日葵, AnyDesk, TeamViewer, RustDesk (只补缺的, 自己加的保留, 清空了的列表不动)

#### 新增
- **支持 Arke 文件管理器** (0.8.0 及以上, 通过它的接口读写, 不经过剪贴板): 对话框里 `Ctrl+G`, 自动跳转和对话框打开时跳转都能跳到 Arke 当前窗格的文件夹; 对话框面板列出每个 Arke 窗口的当前窗格, 分屏时还有另一个窗格. "在此处打开终端" 和动作面板的 "复制 / 移动到 ... 当前的文件夹" 也认 Arke. 文件管理器设成 `arke.exe` 并勾选 "在新标签页中打开文件夹" 时, 文件夹在最近用过的 Arke 窗口里开新标签页打开, "在文件管理器中显示" 还会选中文件. 偏好设置的说明和 Wiki 新页面 "文件管理器" 写了各文件管理器支持什么 (#564)
- **在 Everything 中搜索**: 在搜索窗口按 `Ctrl+F`, 把输入的内容交给 Everything 自己的窗口, 在那里筛选, 按大小或日期排序; 文件搜索找到的文件或文件夹, 操作面板 (`→`) 里也有这一项. 关键字换成 Everything 的写法 (`folder 预算` → `folder:预算`, `doc 报告` → `ext:doc;docx;... 报告`); 什么都没输入时打开 Everything; 没装 Everything 时用 Windows 搜索. 见 Wiki "文件搜索 → 在 Everything 里继续找" (#566)
- **网页搜索可以一次打开几个网页**: 在 偏好设置 → 网页搜索 的 "网址" 里写几行, 每行一个网址 (最多 10 个), 输入关键字和搜索词后全部打开; 结果下面显示第一个网址和还有几个 (#565)
- **自定义命令支持 `{query|默认值}`**, 规则和网页搜索一样: 只输入关键字 (`ping`) 按 `Enter` 补全成 `ping `; 关键字加空格后不再输入 (`ping `) 就用默认值运行, 例如 `/k ping {query|127.0.0.1}`; 输入了参数用输入的. `{query|clipboard}` 用剪贴板里的文字 (文件, 文件夹和命令行里和选中的文字一样检查, 有换行, 双引号或 cmd / PowerShell 会当成代码的字符时不运行并说明原因); `{query|}` 不带参数也能运行, 例如记事本 `{query|}` 输入 `np ` 直接打开记事本. 热键运行时没有选中内容, 写了默认值的命令直接用默认值运行, 不再打开搜索窗口; 有默认值的命令 "状态" 列不再显示 `{query}` 收不到 (#611, #617)
- **计算历史** (默认关, 偏好设置 → 计算器 → "记住计算 (按 Enter 时)"): 用到计算结果时 (`Enter` 复制, `Ctrl+Enter` 粘贴, 动作面板) 记下算式, 打字过程中不记, 单位 / 进制 / 日期换算和单个数字不记. 输入算式时结果下面列出最近几条 ("显示条数", 默认 3), 只输入 `=` 列出全部 (最多 50 条); 历史上 `Enter` 复制结果, `Tab` 把算式填回搜索框, `Ctrl+Del` 删除; "清空..." 删除全部. 保存在 `Data\CalcHistory.json`; 计算结果不进 "最近使用" (感谢 @sfcboy 提议, #583)
- 计算器: 结果和计算历史的行在动作面板 (`→`) 里多一行 "复制算式和结果", 复制成 `12*(3+4) = 84`, 方便写笔记和报告; 只有带运算符的算式才有 (#583)
- 文字片段新占位符 `{enter}` / `{tab}`: 在那里真的按一下 Enter / Tab 键 (前面的文字贴好之后), 例如片段 `微软雅黑{enter}` 在 PowerPoint 的字体框里填入并确认, 或者用 `{tab}` 一次填好表单的几个框. 和文字里的换行 / 制表符不同, 换行在单行输入框里不起确认作用 (#591)
- Quick Switch 支持 WinRAR 和 7-Zip 的解压窗口 (WinRAR "解压路径和选项", 7-Zip "解压", 7-Zip 文件管理器的 "复制" / "移动"): `Ctrl+G` 或文件夹面板只把文件夹填进目标路径框, 不按回车, 不点确定 (那样会直接开始解压), 由你检查其它选项后自己点确定; 这些窗口不会自动跳转. 偏好设置 → Quick Switch → 生效的窗口 → "WinRAR / 7-Zip 解压窗口" (`ExtractDialogs`, 默认打开) (#609)
- 剪贴板历史的文字项按 `→` 打开操作面板, 在 复制 / 粘贴 后面列出为它的内容类型设置的自定义命令和脚本 (和选中这段文字时一样), 以前复制过的文字不用再找出来重新选中; 在这一项上按 `Enter` 仍是粘贴 (#653)
- 偏好设置的列表 (自定义命令, 内容类型, 片段, 网页搜索, 自定义热键, 文件夹同步) 可以调整顺序: 选中一行按 `Alt+↑` / `Alt+↓`, 或右键菜单 "上移" / "下移" (菜单里标着快捷键); 筛选时不能移动 (#653)

#### 改进
- 选中内容和剪贴板历史的文字有换行或双引号时, 也能交给 .ahk / .ps1 / .py 脚本 (参数由 ALTRun 自己按 Windows 规则加引号, 原样传过去); .bat / .cmd 要经过 cmd, 仍然不传 (#653)
- 资源管理器 "发送到 → ALTRun" 发送快捷方式时, 快捷方式有参数, 起始位置不是目标所在文件夹, 或设了 "用管理员身份运行", 就添加快捷方式本身, 保留这些设置; 其他快捷方式仍添加它指向的程序 (#651)
- 动作面板: "复制文件" / "剪切文件" 右边的提示显示最近用过的文件管理器 (Arke, Directory Opus, 资源管理器等), 不再总是 "然后在 Total Commander 里粘贴"; 没有打开文件管理器时显示 "然后在文件夹里粘贴" (#564)
- 计算器: `3×4`, `8÷2`, `2×(3+4)` 不用在前面加 `=` 也直接出结果 (以前只有 `*` `/` 可以); 选中这样的算式时 "= 结果" 也能用. 字母 `x` 不当乘号, `1920x1080` 照常搜索文件
- 网页搜索的 `{query|}` (默认值为空) 现在关键字加空格就直接打开网址 (`{query}` 换成空), 以前仍提示输入搜索词 (#611)
- 自定义命令编辑窗口: 参数下面的说明补上 `{query|clipboard}` (用剪贴板里的文字), 和网页搜索的说明一致; Wiki "自定义命令" 的字段表写明目标和参数可以用 `{query}` 和默认值, 并加了一步步建 Ping 命令的示例
- 对话框面板: 搜索框左边加了放大镜图标 (Windows 的图标字体, 跟随主题颜色; 点它也进入搜索框)

#### 修复
- 货币换算改用 Frankfurter v2 汇率, 支持新台币 (TWD) 等约 160 种货币 (之前只有欧洲央行的 30 种); 货币可写 新台幣 / 台幣 / 臺幣 / 美金 等繁简中文名; 汇率已下载但没有某个货币时提示 "没有 XXX 的汇率", 不再说 "还没有下载汇率" (#649)
- 剪贴板历史 (或其它结果的标题) 里有 emoji 时, 输入 `clip` 等搜索会反复弹出 "PCRE execution error": 高亮匹配的字时 emoji 被拆成了两半; 现在 emoji 和扩展 B 区汉字当作一个字处理, 高亮出错时也不再每次重绘都报错; 截断的预览不再把 emoji 切成两半, "反转文字" 保持 emoji 完整 (#653)
- 文字片段在 Windows 11 的记事本里展开出错: 粘贴时只出来一个 `v`, 逐字输入时全变成最后一个字. 新版记事本读取按键比按键到达晚, 一次发出的一整串按键对不上; 现在在它的文本框里一个一个发送, 中间稍停 (其他程序不变). 剪贴板历史粘贴也一样 (#572)
- 企业微信的发送文件对话框: 对话框跳转不再把文件夹当成要发送的文件加到聊天窗口, 改用地址栏跳转 (`Alt+D`, 路径, 回车), 路径一次写进地址栏, 不再逐字输入; 跳转还没完成时又点了面板里的另一个文件夹, 第二次跳转等第一次完成后再进行, 两个路径不会拼在一起. 其它程序有同样问题时可以加到 ALTRun.json 的 `Extensions.QuickSwitch.AddressBarDialogs` (#600)
- 用 Scoop 安装时开始菜单里有两个 ALTRun: Scoop 已经在 "Scoop Apps" 里建了一个, ALTRun 又在开始菜单里建一个. 现在用 Scoop 安装, Scoop 的快捷方式也在时, ALTRun 不再自己建, 以前建的启动时删掉 (只删 ALTRun 自己建的); 偏好设置 → 通用 → "添加到开始菜单" 变灰并说明原因, 设置本身保留. 用 Scoop 安装时 ALTRun 本来就不会自己更新 (只提示 `scoop update altrun`), Wiki 写明了 (#575)
- 偏好设置里快速切换页面 (按住 ↓ 或连续点击) 后, 别的页面的部分控件有时留在当前页面上, 界面叠在一起: 切换时被下一次切换打断, 那一页只隐藏了一半; 现在以最后一次切换为准, 其它页面的控件都会隐藏
- 偏好设置: 左侧页面列表偶尔同时出现横竖两个滚动条, 最后一页被挡住 (排版过程中列表内容一度比列表高 1 px, 滚动条出现后就不再消失)
- 对话框面板: ☆ 菜单的 "编辑收藏..." 没有打开偏好设置. 原因是菜单关闭后才处理选中的项, 那时菜单已经释放, 选中的项就丢了; 现在关菜单后马上执行选中的项 (☆ 菜单的其它项也一样)

## [2026.11.23]

### Summary

**Open a file type with the program you choose** (like Total Commander's internal associations): pick a custom command as a content type's "Open (Enter)", and Enter on such a file in the results opens it with that program, handy for `.md` and other types Windows doesn't know on a portable setup. **Drag files and folders out of the search window** into WeChat, an e-mail, an Explorer folder or the desktop: a copy, the original never moves. A new **script library** on the website has ready-made scripts (translation, OCR, a Total Commander command palette, ending processes, world clock, Unix timestamps, dark mode, quick notes and more): download one into `Scripts\` and use it by its keyword. PT Tools, SPF2M and Delayed Start moved there too, so ALTRun itself stays focused on search and launch. Live-result scripts now see the window that was in front and can run their own items, enough for a command palette of the current program. The file manager takes a `{path}` placeholder (for example Total Commander's right panel), the actions panel filters by pinyin initials and keywords, and selected text with `( ) { } '` now goes to PowerShell commands. Fixes for the folder panel of Open / Save dialogs on monitors with different scaling and a ~20 s hang on offline network folders.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- **PT Tools, SPF2M and Delayed Start are now scripts** in the [script library](https://zhugecaomao.github.io/ALTRun/#scripts): download `PT Tools.ahk`, `SPF2M.ahk` or `Delayed Start.ahk` into the `Scripts\` folder and open it by its keyword (`pttools`, `spf2m`, `delayedstart`). Delayed start tasks already created keep running and the script lists them as they are; ALTRun no longer re-creates them from its list at start (with one settings file on several computers, run the script once on each). PT Tools and SPF2M start with default inputs and window positions; custom hotkeys with the action `PTTools` / `SPF2M` no longer work: change them to run the script. The old `Extensions.PTTools` and `DelayedStart` entries in ALTRun.json are no longer used and do no harm
- The system commands "List running processes" / "List running services" (`ListProcesses` / `ListServices`) are gone: hotkeys, pinned and recent items using them open Task Manager / Services instead; to search running programs and end one, use the Kill Process script (`kill`)
- Background scripts (`@altrun.mode silent` / `output`) are now ended after 2 minutes (before, ALTRun only stopped waiting for them); programs they start keep running

### New
- **Open (Enter) by content type**, like Total Commander's internal associations: add the program as a custom command, then pick it in Preferences → Content Types → **Open (Enter)**. Enter on such a file in the search results opens it with that program, and it comes first in the actions panel; "Open All N Items" on marked files follows the types too. Programs and shortcuts (`.exe`, `.lnk`...) are not affected. → on a file or folder (also pinned, recent and folder browsing) lists the commands and scripts of its content type after "Open", as `Ctrl+Alt+\` does
- **Drag files and folders from the search window** to other programs (WeChat, e-mail, an Explorer folder, the desktop): always a copy, the original is never moved; several files marked with Insert go together. The window hides after the drop; Esc cancels the drag (#587)
- **Script library** (#544): Preferences → Scripts → **Browse Script Library** opens the [script library](https://zhugecaomao.github.io/ALTRun/#scripts) on the website. Download a script into the `Scripts\` folder and it works: Translate, OCR, TC Commands (`tc`), Kill Process (`kill`, running programs with their memory, Enter ends one), World Clock (`tz`, local time and offset of 60 cities), Unix Timestamp (`ts`), Dark Mode (`dark`, switches Windows between light and dark), Quick Note (`note`, adds a line to `Documents\Notes.md`), File Hash, IP Addresses, Who Uses a Port, Environment Variables, and PT Tools / SPF2M / Delayed Start (see Upgrade)
- **Live-result scripts know the window in front and can run their items** (#520): `ALTRUN_HWND` (as `{hwnd}` in custom commands), `ALTRUN_PID` and `ALTRUN_PROCESS` (for example `TOTALCMD64.EXE`) tell a script which window was in front before ALTRun appeared, so it can list different results per program. A result with `"type": "script"` runs the same script again in the background when Enter is pressed, with the result's `arg` (first argument and `ALTRUN_ARG`; `ALTRUN_ACTION` is `run`, and `filter` while listing); its last printed line shows as a notification, a failure shows the reason. The `TC Commands.ahk` script uses both: type `tc ` and a command name (English, the TC interface language or pinyin initials), Enter runs it in Total Commander (internal `cm_` commands and your own `em_` commands)
- **`{path}` in the file manager's parameters** (#610): Preferences → General → File manager, for example Total Commander always in the right panel: `TOTALCMD64.exe /O /T /R={path}`. Opening a folder, `{path}` is that folder; Reveal in File Manager (`Ctrl+Enter`) gives Total Commander the item itself and adds `/P`, so it is selected; other file managers get its folder. Quotes are added when the path has spaces (`/R="{path}"` works too). Without `{path}` the path goes at the end, as before
- Lists in Preferences that can be edited (custom commands, content types, snippets, web search engines, hotkeys, sync jobs) have a right-click menu: Edit (as a double-click) / Delete on a row, then Add and the page's own buttons (Check Paths, Import / Export, Add Examples...); the Menu key and `Shift+F10` open it too

### Improvements
- **A new installation asks at the first start "Start ALTRun automatically when you sign in to Windows?"** (Yes is the default) and only then creates the shortcut in the Startup folder; No, or no answer, leaves it off and it isn't asked again. Existing settings and upgrades from `ALTRun.ini` are not affected and not asked
- **The actions panel** (→, actions on the selection) **filters by pinyin initials and keywords** of search engines, custom commands and scripts too: `bd` → Search 百度; to use `bs`, give Baidu the keyword `bs` (#541)
- **Selected text with `( ) { } ' $ ;` and similar characters goes to PowerShell commands** started directly (`powershell.exe` / `pwsh.exe`) when `{query}` is in single quotes in `-Command` (`'{query}'`; single quotes in the selection are doubled) or is passed to a script with `-File`. A command or script that can't take the selection (a line break, a double quote, or a shell's special characters) stays in the panel and says which characters; Enter shows that, and for PowerShell how to write the command so it can (#615)
- Snippets no longer expand by default in common remote desktop programs (ToDesk, Sunlogin, AnyDesk, TeamViewer, RustDesk, besides Windows Remote Desktop already): the local ALTRun expanded there and the remote computer got a lone `v` or nothing; the ALTRun on the remote computer should expand them. For new installations and restored defaults only; add them yourself in Preferences → Snippets → Don't expand in. For Chrome Remote Desktop in a browser write e.g. "computer name ahk_exe msedge.exe" (see the Snippets wiki page) (#572)
- Background scripts (`silent` / `output`) start directly, not through cmd and redirection: `.ahk`, `.ps1` and `.py` arguments can contain double quotes and `& | >` (the selection can go to them now); `.bat` / `.cmd` still go through cmd and get no double quotes. They get `ALTRUN_HWND` / `ALTRUN_PID` / `ALTRUN_PROCESS`, `ALTRUN_ACTION=run`, `ALTRUN_ARG`, `ALTRUN_KEYWORD` and `ALTRUN_VERSION` like live-result scripts. A failure (exit code not 0, can't start, time-out) shows the first line of the error output or the reason; `.ahk` syntax errors go into the notification, not a message box. Output scripts put the error output after the output, opened as UTF-8 (accented letters from PowerShell or batch files on Western systems are no longer garbled). Commands that read input (`pause`...) no longer hang
- Variables passed to a script (`ALTRUN_QUERY`...) go only into the script's environment; ALTRun's own environment no longer changes for a moment (a program started at the same moment could get the typed text)
- Live-result scripts that ALTRun filters (`@altrun.filter altrun`) read up to 2000 items (200 before); scripts run on every keystroke still read 200
- Preferences → Scripts: selecting a script shows its description below the list (library scripts have English and Chinese ones), what it needs, whether it goes online, and its path; right-click for Edit / Run / Reveal in File Manager / Copy Path; double-click edits with the editor Windows has for that file type (as `F3` in the search window), Notepad only when there is none. The page "Selection" is renamed **Content Types**, with an "Open (Enter)" column
- The script folder no longer gets 4 sample scripts the first time it opens: three of them are in the script library, "Today's date" stays in the wiki as an example. With no scripts yet, the list in Preferences → Scripts says "(no scripts yet: double-click to browse the script library)"; samples already created stay (#544)

### Fixes
- **Open / Save dialogs on two monitors with different scaling** (for example a laptop at 150% and a monitor at 100%): the folder panel below the dialog showed up far away and only 2/3 as wide as the dialog (#567)
- Quick Switch: a network folder whose server is offline, open in a file manager, made ALTRun hang ~20 s when jumping; in dialogs of programs running as administrator the helper hung as long, and Caps Lock and hotkeys didn't respond meanwhile. A network folder that doesn't answer within 0.5 s is now skipped
- Auto switch: when another program brought a dialog to the front (for example switching to it with ALTRun), Windows sometimes sent no "foreground window changed" notice, so the dialog jumped only after 1.5 s or not at all; while a file dialog is open the foreground window is now compared every 0.25 s
- Chinese titles, keywords and other `@altrun.xxx` lines at the top of a script were garbled in UTF-8 files without a BOM (Notepad's default); they are read as UTF-8 now, UTF-8 with a BOM and UTF-16 too, and files that aren't UTF-8 (GBK...) still in the system code page
- `Ctrl+Enter` on a custom command whose target is only a program name registered under App Paths (`chrome.exe`, `winword`...) now opens the program's folder
- Preferences → Scripts: after "Open Scripts Folder" the list is read again with no row selected, but the description and path of the script selected before stayed below; now they are cleared

---

### 中文说明

**按文件类型用指定的程序打开** (类似 Total Commander 的内部关联): 给内容类型选一条自定义命令作为 "打开 (回车)", 在搜索结果里的这类文件上按回车就用它打开, 适合便携环境里 Windows 不认识的 `.md` 等类型。**搜索窗口里的文件和文件夹可以用鼠标拖到别的程序** (微信, 邮件, 资源管理器的文件夹, 桌面), 是复制, 原文件不会被移走。网站上新开了**脚本库**, 有现成的脚本 (翻译, OCR, Total Commander 命令面板, 结束进程, 世界时钟, Unix 时间戳, 深浅色切换, 快速笔记等): 下载到 `Scripts\` 文件夹, 用关键字就能用。PT 工具箱, SPF2M 和延迟启动也移到了脚本库, ALTRun 本身专注于搜索和启动。实时结果脚本现在能知道之前在前台的窗口, 也能运行自己的结果, 一个脚本就能做当前程序的命令面板。文件管理器参数可以用 `{path}` 占位符 (例如 Total Commander 总在右侧面板打开), 操作面板认拼音首字母和关键字, 选中内容里有 `( ) { } '` 时也能传给 PowerShell 命令。另外修复了两个屏幕缩放不同时打开 / 保存对话框的文件夹面板位置不对, 以及网络文件夹离线时卡住约 20 秒。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- **PT 工具箱, SPF2M 和延迟启动改成了脚本**, 在 [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 里: 把 `PT Tools.ahk`, `SPF2M.ahk` 或 `Delayed Start.ahk` 下载到 `Scripts\` 文件夹, 用关键字打开 (`pttools`, `spf2m`, `delayedstart`)。已经建好的延迟启动任务照常运行, 脚本窗口里原样列出; ALTRun 启动后不再按列表补齐任务 (多台电脑共用设置文件时, 在每台电脑上运行一次脚本)。PT 工具箱和 SPF2M 的输入和窗口位置恢复成默认值; 动作是 `PTTools` / `SPF2M` 的自定义热键不再起作用, 要改成运行脚本。ALTRun.json 里旧的 `Extensions.PTTools` 和 `DelayedStart` 不再使用, 留着无害
- 去掉了系统命令 "列出运行中的进程" / "列出运行中的服务" (`ListProcesses` / `ListServices`): 用到它们的自定义热键, 置顶和最近使用改为打开任务管理器 / 服务; 想搜索正在运行的程序并结束它, 用脚本库的 Kill Process (`kill`)
- 后台脚本 (`@altrun.mode silent` / `output`) 运行超过 2 分钟会被结束 (以前只是不再等, 脚本仍在后台运行); 它启动的程序不受影响

#### 新增
- **按内容类型 "打开 (回车)"**, 类似 Total Commander 的内部关联: 先在自定义命令里加程序, 再在 偏好设置 → 内容类型 里给类型选 **打开 (回车)**。在搜索结果里的这类文件上按回车就用它打开, 它也排在操作面板最前面; 标记多个文件后 "全部打开 (N 项)" 也按类型。程序和快捷方式 (`.exe`, `.lnk` 等) 不受影响。在文件或文件夹上 (也包括置顶, 最近使用, 浏览文件夹) 按 →, 它的内容类型的自定义命令和脚本排在 "打开" 后面, 和 `Ctrl+Alt+\` 一样
- **搜索窗口里的文件和文件夹可以用鼠标拖到别的程序** (微信, 邮件, 资源管理器的文件夹, 桌面): 总是复制, 原文件不会被移走; 用 Insert 标记的几个文件一起拖。放下后窗口自动隐藏, 拖动中按 Esc 取消 (#587)
- **脚本库** (#544): 偏好设置 → 脚本 → **浏览脚本库** 打开网站上的 [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts), 下载到 `Scripts\` 文件夹就能用: 翻译 (Translate), OCR, TC Commands (`tc`), Kill Process (`kill`, 列出正在运行的程序和内存, 回车结束), World Clock (`tz`, 60 个城市的当地时间和时差), Unix Timestamp (`ts`), Dark Mode (`dark`, 切换 Windows 深浅色), Quick Note (`note`, 把一行笔记追加到 `文档\Notes.md`), 文件哈希, IP 地址, 端口占用, 环境变量, 以及 PT Tools / SPF2M / Delayed Start (见升级)
- **实时结果脚本能知道前台窗口, 也能运行自己的结果** (#520): 环境变量 `ALTRUN_HWND` (和自定义命令的 `{hwnd}` 一样), `ALTRUN_PID`, `ALTRUN_PROCESS` (程序文件名, 例如 `TOTALCMD64.EXE`) 告诉脚本 ALTRun 弹出前在前台的窗口, 脚本可以按当前程序列出不同的结果。结果是 `"type": "script"` 时, 按回车在后台用结果的 `arg` 再运行这个脚本 (第一个参数和 `ALTRUN_ARG`; `ALTRUN_ACTION` 是 `run`, 列结果时是 `filter`), 打印的最后一行显示成通知, 失败时显示原因。`TC Commands.ahk` 两样都用到: 输入 `tc ` 和命令名 (英文, TC 界面语言或拼音首字母), 回车在 Total Commander 里执行 (内部命令 `cm_` 和自己的命令 `em_`)
- **文件管理器参数里的 `{path}`** (#610): 偏好设置 → 通用 → 文件管理器, 例如 Total Commander 总在右侧面板打开: `TOTALCMD64.exe /O /T /R={path}`。打开文件夹时 `{path}` 是这个文件夹; 在文件管理器中显示 (`Ctrl+Enter`) 时, Total Commander 拿到的是这个文件或文件夹本身, ALTRun 自动加 `/P` 选中它, 其他文件管理器是所在的文件夹。路径有空格时自动加引号 (写成 `/R="{path}"` 也可以)。不写 `{path}` 时和以前一样把路径加在参数后面
- 偏好设置里可以编辑的列表 (自定义命令, 内容类型, 文字片段, 网页搜索引擎, 热键, 同步任务) 都有右键菜单: 在一行上右键是 编辑 (同双击) / 删除, 然后是 添加 和这一页自己的按钮 (检查路径, 导入 / 导出, 添加示例等); 菜单键或 `Shift+F10` 也能打开

#### 改进
- **新安装第一次启动时先问 "开机时自动启动 ALTRun?"** (默认按钮是 "是"), 点 "是" 才在 "启动" 文件夹建快捷方式; 点 "否" 或没回答就算关, 以后不再问。已有的设置和从 `ALTRun.ini` 升级的不受影响, 也不会问
- **操作面板** (→, 选中内容的操作) **输入文字过滤时也认拼音首字母**, 以及搜索引擎, 自定义命令, 脚本的关键字: 例如 `bd` → 用 百度 搜索; 想用 `bs`, 给百度加上关键字 `bs` (#541)
- **选中内容里有 `( ) { } ' $ ;` 等字符时也能传给 PowerShell 命令**: 直接启动的 PowerShell (`powershell.exe` / `pwsh.exe`) 在 `-Command` 里把 `{query}` 放在单引号中 (`'{query}'`, 选中内容里的单引号自动写成两个), 或者用 `-File` 传给脚本时, 这些字符只当文字。因为换行, 双引号或 shell 的特殊字符不能传给某个命令或脚本时, 这一行仍留在面板里, 说明是哪些字符; 按回车只显示这条说明, PowerShell 命令还会说明怎样写才能接收 (#615)
- 文字片段默认不在常见远程桌面程序里自动展开 (ToDesk, 向日葵, AnyDesk, TeamViewer, RustDesk, 原来已有 Windows 远程桌面): 在远程桌面窗口里打字时本机的 ALTRun 也会展开, 传到远程电脑时只剩一个 `v` 或者什么都没有, 应该由远程电脑上的 ALTRun 展开。只对新安装和恢复默认设置生效; 已有的设置在 偏好设置 → 文字片段 → 不展开的窗口 里自己加; 浏览器里的 Chrome 远程桌面用 "远程电脑名 ahk_exe msedge.exe" 这样的写法 (见 Wiki 文字片段) (#572)
- 后台脚本 (`silent` / `output`) 直接启动, 不再经过 cmd 和重定向: `.ahk`, `.ps1`, `.py` 的参数里可以有双引号和 `& | >` (选中内容也能传给它们了); `.bat` / `.cmd` 仍经过 cmd, 双引号照旧不传。它们也拿到 `ALTRUN_HWND` / `ALTRUN_PID` / `ALTRUN_PROCESS`, `ALTRUN_ACTION=run`, `ALTRUN_ARG`, `ALTRUN_KEYWORD`, `ALTRUN_VERSION`, 和实时结果脚本一样。失败时 (退出码不是 0, 启动不了, 超时) 通知显示错误输出的第一行或原因; `.ahk` 的语法错误进通知, 不再弹框。output 脚本的错误输出空一行接在输出后面, 以 UTF-8 打开 (西文系统上 PowerShell / 批处理输出的重音字母等不再乱码)。读输入的命令 (`pause` 等) 不再卡住
- 传给脚本的环境变量 (`ALTRUN_QUERY` 等) 只放进脚本自己的环境, ALTRun 自己的环境变量不再临时改动 (以前同一时刻启动的别的程序可能带上输入的文字)
- 由 ALTRun 过滤的实时结果脚本 (`@altrun.filter altrun`) 最多读 2000 条 (以前 200 条); 边输入边运行的仍是 200 条
- 偏好设置 → 脚本: 选中一个脚本, 列表下面显示它的说明 (脚本库的脚本有中英文说明), 需要什么, 会不会联网和文件路径; 右键菜单有 编辑 / 运行 / 在文件管理器中显示 / 复制路径; 双击编辑改用 Windows 给这种文件登记的编辑程序 (和搜索窗口里按 `F3` 一样), 没有登记的才用记事本。偏好设置页 "选中内容" 改名 **内容类型**, 加了 "打开 (回车)" 一列
- 第一次打开脚本文件夹时不再自动放 4 个示例脚本: 其中 3 个放进了脚本库, "今天的日期" 留在 Wiki 当写法示例。还没有脚本时, 偏好设置 → 脚本 的列表显示 "(还没有脚本: 双击浏览脚本库)"; 已经生成的示例不受影响 (#544)

#### 修复
- **两个屏幕缩放比例不同时** (例如笔记本 150%, 外接显示器 100%), 打开 / 保存对话框下方的文件夹面板跑到很远的地方, 宽度只有对话框的 2/3 (#567)
- 对话框跳转: 文件管理器里开着一个服务器已离线的网络文件夹时, 跳转会让 ALTRun 卡住约 20 秒; 管理员程序的对话框里后台助手也会卡住同样长的时间, 期间 Caps Lock 和热键都不响应。现在网络文件夹 0.5 秒内没有响应就跳过
- 自动跳转: 别的程序把对话框调到前面时 (例如用 ALTRun 切换到窗口), Windows 有时不发 "前台窗口变了" 的通知, 对话框要 1.5 秒后才跳, 偶尔不跳; 现在打开着文件对话框时每 0.25 秒对比一次前台窗口
- 脚本开头的中文标题, 关键字等 (`@altrun.xxx`) 在记事本默认的 UTF-8 (不带 BOM) 文件里显示成乱码: 现在按 UTF-8 读, 带 BOM 的 UTF-8 / UTF-16 也认; 不是 UTF-8 的文件 (例如 GBK) 仍按系统编码读
- 自定义命令的目标只写了程序名, 而程序登记在 App Paths 里 (例如 `chrome.exe`, `winword`) 时, `Ctrl+Enter` 现在打开程序所在的文件夹
- 偏好设置 → 脚本: 点 "打开脚本文件夹" 后列表重新读一遍, 没有选中的行, 下面却还显示刚才选中的脚本的说明和路径; 现在会清空

## [2026.11.16]

### Summary

**Quick Switch now works in dialogs of programs running as administrator**: tick one option, confirm UAC once, and a small helper with administrator rights jumps those Open / Save and Browse for Folder dialogs, with `Ctrl+G` / `Ctrl+Shift+G`, the folder panel and auto switch, while ALTRun itself keeps normal rights. **File Explorer with several tabs** now jumps to the folder of the tab shown, not the first tab. A new option jumps a dialog **as soon as it opens** to the file manager used last (Ctrl+O in Word after browsing a folder). Web pages can open in **a browser of your choice** without making it the default, and **portable browsers'** bookmarks and history are searchable. Clipboard history shows **thumbnails of copied image files** (QQ, WeChat). Double-tapping the left Alt shows ALTRun, and Alt+Space can be freed once double-tap or the second hotkey is set. Fixes for Excel cells as the selection, file search stopping at 50 results, and AltGr characters in the search box.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`

### New
- **Quick Switch in dialogs of programs running as administrator** (AppInn forum): Preferences → Quick Switch → Works in, tick **Dialogs of programs running as administrator** (confirm UAC once). A small helper with administrator rights does the jump (one scheduled task, shared with Caps Lock's "also in administrator windows"); ALTRun itself keeps normal rights. The folder panel, auto switch, Open / Save and Browse for Folder dialogs all work, and so do `Ctrl+G` / `Ctrl+Shift+G`: ALTRun can't get the keys there, so the helper takes them and only tells ALTRun which one was pressed. The helper only takes the standard dialog in front, of a program running as administrator, and a folder that exists; it never clicks Open or Save for you
- **Jump when a dialog opens** (#521): Preferences → Quick Switch, **Also jump when a dialog opens, to the file manager used last** (off by default). An Open / Save dialog that has just opened jumps once to the folder of the Total Commander / Directory Opus / File Explorer window used last, for example Ctrl+O in Word after browsing a folder in Explorer; auto switch alone only jumps when you switch from a file manager to the dialog. It overrides the folder the program remembers, so it is off by default; **No auto jump in** applies to it too
- **Open web pages in a browser of your choice** (#505): Preferences → General → **Browser**, without making it the default browser: bookmarks, browser history, web searches, URL custom commands, links in the selected text and the help pages. Parameters can follow (for example `"C:\Apps\Vivaldi\vivaldi.exe" --new-window`); empty = the default browser. Web results show that browser's icon
- **Bookmarks and history of portable and other Chromium browsers** (#492): Preferences → Features → **Other browsers**, one folder per line (a browser's User Data folder, such as Google Chrome Portable's `Data\profile`, or a single profile folder). Bookmarks (`bm`) and browser history (`h`) include all its profiles; the box shows how many profiles each folder has ("no profile found" means the wrong folder). Environment and `A_` variables work; a relative path starts from ALTRun's folder, so a browser on the same USB drive is found under another drive letter too
- **Double-tap the left Alt** to show the search window (#501): Preferences → General → Double-tap → **Left Alt**. The left one only: the right Alt is AltGr on French, German, Polish and other keyboards. A single Alt press opens the menu bar of some programs (Notepad, Explorer) and the second press closes it, so it may flash; Alt+Space, Alt+Tab and other combinations don't count

### Improvements
- **The ALTRun hotkey (Alt+Space) can be cleared** (#521) once the second hotkey or double-tap (for example double Ctrl, as in Listary) is set: Backspace in the box in Preferences → General. With none of the three, Alt+Space comes back, so ALTRun can always be shown; the tray tip and the "already running" note show the way that works
- **Clipboard history: thumbnails of copied image files** (#509): a single copied image file (QQ, WeChat and other chat programs copy pictures as files in their cache) shows its thumbnail instead of the file type icon; large pictures and formats like WebP use the system thumbnails, so typing doesn't stall. Thumbnails fill the icon square by default, cropped to the middle, so a wide screenshot is no longer a thin line; Preferences → Clipboard History → **Crop thumbnails to fill the icon** off shows the whole picture smaller
- **Pinned and recent items in the empty search box are two choices** (#514): Preferences → Search Window → Empty search box, **Show pinned items** (Edit... moves them up / down or unpins) and **Show recently used items** (Clear... empties the list at once after confirming, pinned ones stay), with **Number of recent items to show** on its own line; either can be on alone. The Features page's "Pinned and recent" switch is gone: if it was off, both are unticked after the upgrade; a recent count above 0 keeps showing them
- Preferences → Clipboard History: grouped into History (keep history after exit, save location), Images (also record images, images to keep, crop thumbnails) and Copy; settings that have no effect are grayed out; Max length shows its unit; **Clear History Now** asks first, saying how many items go (pinned ones stay)
- Quick Switch: without the administrator option, a jump in an Open / Save dialog of a program running as administrator now explains where to turn it on (before, only Browse for Folder dialogs did), once per dialog
- Snippets in the results start their second line with the text that expands them (`;sig, ;signature · Paste snippet · ...`), so typing `snip` lists every trigger (AutoHotkey forum); not shown when auto-expand is off for the snippet
- The scheduled task of the administrator helper is renamed `ALTRun Admin Helper`; an existing `ALTRun CapsLock Helper` is moved over by the helper itself on the first start, without a UAC prompt

### Fixes
- **File Explorer with several tabs in one window** (#521): Ctrl+G and auto switch jumped to the folder of the first tab, not the tab shown; now the tab shown. "Open Terminal at Current Folder" and the actions "Copy / Move to Current Folder in Explorer" too
- **Excel cells as the selection** (#513): `Ctrl+Alt+\` (or a hotkey with `{selection}`) on selected cells said nothing was selected, because Excel puts its text on the clipboard later than other formats; ALTRun now waits for the text (up to 2 s) and tries again when it is empty, and with logging on writes which clipboard formats it found. With nothing selected, the hint comes about 1 s later than before
- **File search only** (a leading space or `'`) showed at most 50 results whatever **File search results** was set to; it follows the setting now (#515)
- **AltGr in the search box** (AutoHotkey forum, French AZERTY): characters typed with AltGr were taken as Ctrl shortcuts (AltGr+3 `#` ran the third row, AltGr+8 `\` typed nothing; AltGr+E `€` in German and French opened the edit window; Polish AltGr+C / N / L copied, moved down, showed large type). Windows sends AltGr as Ctrl+Alt; with both held the search box's Ctrl shortcuts are off and the character is typed
- Pinning or unpinning in the search window while Preferences was open was lost when Preferences was closed with OK; it is kept now

---

### 中文说明

**对话框快速跳转可以用在以管理员身份运行的程序里了**: 勾一个选项、确认一次 UAC, 由一个管理员权限的小助手跳转这些程序的打开 / 保存和浏览文件夹对话框, `Ctrl+G` / `Ctrl+Shift+G`、文件夹面板、自动跳转都能用, ALTRun 本身仍是普通权限。**资源管理器开了多个标签页**时, 现在跳到正在显示的标签页, 不再是第一个。新选项让对话框**一打开**就跳到最近用过的文件管理器 (在资源管理器里看完文件夹, 再到 Word 里按 Ctrl+O)。网页可以用**指定的浏览器**打开, 不用设成默认浏览器; **便携版浏览器**的书签和历史也能搜。剪贴板历史显示**复制的图片文件的缩略图** (QQ、微信)。双击左 Alt 可以呼出; 设了双击呼出或第二个热键后可以空出 Alt+Space。另外修复了 Excel 单元格作为选中内容、文件搜索只显示 50 条、搜索框里 AltGr 打字符的问题。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`

#### 新增
- **对话框快速跳转可以用在以管理员身份运行的程序里** (AppInn 论坛): 偏好设置 → 对话框跳转 → 生效的窗口, 勾选 **以管理员身份运行的程序的对话框** (确认一次 UAC)。由一个管理员权限的小助手跳转 (和 CapsLock 的 "在管理员窗口里也生效" 共用一个计划任务), ALTRun 本身还是普通权限。文件夹面板、自动跳转、打开 / 保存对话框和浏览文件夹对话框都可以, `Ctrl+G` / `Ctrl+Shift+G` 也能用: ALTRun 收不到那里的按键, 由小助手接住, 只告诉 ALTRun 按了哪个快捷键。小助手只接受前台的、管理员程序的标准对话框和存在的文件夹, 不替你点打开或保存
- **对话框打开时也跳转** (#521): 偏好设置 → 对话框跳转, **对话框打开时也跳到最近用过的文件管理器的文件夹** (默认关)。打开 / 另存为对话框刚打开时跳一次, 跳到最近用过的 Total Commander / Directory Opus / 资源管理器窗口的文件夹, 例如在资源管理器里看完文件夹再到 Word 里按 Ctrl+O; 原来的自动跳转只在从文件管理器切换到对话框时才跳。会盖掉程序自己记住的文件夹, 所以默认关; "不自动跳转的对话框" 也适用
- **用指定的浏览器打开网页** (#505): 偏好设置 → 通用 → **浏览器**, 不用把它设为默认浏览器: 书签、浏览器历史记录、网页搜索、网址类的自定义命令、选中文字里的链接、帮助页面。后面可以带参数 (例如 `"C:\Apps\Vivaldi\vivaldi.exe" --new-window`), 留空用默认浏览器; 网页结果显示这个浏览器的图标
- **便携版和其他基于 Chromium 的浏览器的书签和历史记录也能搜** (#492): 偏好设置 → 功能 → **其他浏览器**, 每行一个文件夹 (浏览器的 User Data 文件夹, 例如 Google Chrome Portable 的 `Data\profile`; 或单个用户配置文件夹)。书签 (`bm`) 和浏览器历史 (`h`) 都会包括它的各个配置; 框里显示每个文件夹找到几个配置 ("没找到配置" 说明文件夹不对)。可以用环境变量和 `A_` 变量; 相对路径从 ALTRun 所在的文件夹算起, 浏览器和 ALTRun 在同一个 U 盘上时换了盘符也能找到
- **双击左 Alt 呼出搜索窗口** (#501): 偏好设置 → 通用 → 双击呼出 → **左 Alt**。只有左 Alt: 右 Alt 在法语、德语、波兰语等键盘上是 AltGr, 用来打字符。单独按一下 Alt 会打开部分程序 (记事本、资源管理器) 的菜单栏, 按第二下又关掉, 可能看到闪一下; Alt+Space、Alt+Tab 等组合不算

#### 改进
- **呼出热键 (Alt+Space) 可以清空了** (#521): 设了第二个呼出热键或双击呼出 (例如双击 Ctrl, 和 Listary 一样) 时, 在偏好设置 → 通用的呼出热键框里按 Backspace 即可。三种都没设时仍改回 Alt+Space, 保证总能呼出 ALTRun; 托盘提示和 "已在运行" 提示显示实际能用的呼出方式
- **剪贴板历史: 复制的图片文件显示缩略图** (#509): 复制的单个图片文件 (QQ、微信等聊天软件复制的图片一般是缓存里的文件) 显示缩略图, 不再只显示文件类型图标; 大图片和 WebP 等格式用系统缩略图, 不卡输入。缩略图默认裁出中间部分填满图标方格, 宽截图不再缩成一条细线; 偏好设置 → 剪贴板历史 → **缩略图裁切填满图标** 关掉时缩小显示整张图
- **空搜索框的置顶和最近使用分成两个选项** (#514): 偏好设置 → 搜索窗口 → 空搜索框, **显示置顶的项目** (编辑... 可以上移 / 下移 / 取消置顶) 和 **显示最近使用的项目** (清空... 确认后马上清空, 置顶的不受影响), **最近使用的项目显示数量** 单独一行; 可以只开一个。功能页去掉 "置顶和最近使用" 开关: 原来关掉的升级后两个都不勾; 原来最近使用个数大于 0 的照样显示
- 偏好设置 → 剪贴板历史: 分成 历史 (退出后保留历史、保存位置)、图片 (也记录图片、保存图片数、缩略图裁切填满图标)、复制 三组; 不起作用的设置变灰; "最长字数" 后面写出单位; "立即清空历史" 先确认, 写明要删几条, 置顶的保留
- 对话框跳转: 没开管理员选项时, 在管理员程序的打开 / 保存对话框里跳转也会提示在哪里打开 (以前只有浏览文件夹对话框提示), 每个对话框只提示一次
- 片段在搜索结果里的第二行开头显示展开它要输入的文字 (例如 `;sig, ;signature · 粘贴片段 · ...`), 输入 `snip` 就能看到全部片段的触发词 (AutoHotkey 论坛); 关掉自动展开或单个片段不展开时不显示
- 管理员窗口小助手的计划任务改名为 `ALTRun Admin Helper`: 已有的 `ALTRun CapsLock Helper` 在第一次启动时由小助手自己迁移, 不弹 UAC

#### 修复
- **资源管理器一个窗口开了几个标签页时** (#521), Ctrl+G 和自动跳转跳到第一个标签页的文件夹, 不是正在显示的; 现在跳到正在显示的那个。"在当前文件夹打开终端" 和动作面板的 "复制到 / 移动到 资源管理器 当前的文件夹" 也一样
- **Excel 单元格作为选中内容** (#513): 在 Excel 里选中单元格按 `Ctrl+Alt+\` (或用 `{selection}` 的热键) 报 "没有选中的内容", 因为 Excel 的文字比别的格式晚到剪贴板; 现在等到有文字再读 (最多 2 秒), 读到空的再试几次; 开了调试日志时取不到会记下剪贴板里有哪些格式。真的没有选中时提示比以前晚约 1 秒
- **只搜文件** (空格或 ' 开头) 时最多只显示 50 条, "文件搜索结果数" 设得更大不起作用; 现在按这个设置显示 (#515)
- **搜索框里的 AltGr** (AutoHotkey 论坛, 法语 AZERTY 键盘): 用 AltGr 打的字符被当成 Ctrl 快捷键 (AltGr+3 `#` 运行了第 3 行, AltGr+8 `\` 打不出来; 德语、法语的 AltGr+E `€` 打开了编辑窗口; 波兰语的 AltGr+C / N / L 变成复制、下移、大字显示)。Windows 把 AltGr 当成 Ctrl+Alt, 现在两个同时按着时搜索框的 Ctrl 快捷键不起作用, 字符照常输入
- 偏好设置开着时在搜索窗口里置顶或取消置顶, 之后在偏好设置点确定, 这次置顶的改动会丢; 现在会保留

## [2026.11.13]

### Summary

**Hotkeys can run your custom commands and scripts**: pick the command from a searchable list in the hotkey window, or set a hotkey right from the command's edit window or from its actions panel (`→`); a command that uses `{query}` or a content type gets the selected text or files. **Scripts can show live results while you type** (`@altrun.mode filter`, like Alfred's Script Filter): type the script's keyword and some text, and what the script prints becomes the results, opening files, folders and web addresses or copying text. Scripts can also appear in the actions panel for selected content (`@altrun.selection`). From the selection panel you can **add a command for this kind of content, or create a new content type**, in a couple of clicks. Custom commands now say at once when a placeholder won't work. Learned ranking now stays with a custom command when you rename it or change its target. Preferences groups its pages, the Hotkeys page lists the hotkeys set on other pages, and the data folder can be placed in OneDrive or Dropbox with one folder per computer.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- The settings file is upgraded to version 7 the first time this version starts: the old file is backed up as `ALTRun.v6.backup.json` (and the learned ranking as `Knowledge.v1.backup.json`) and a message says so once. To go back to an older version, see the FAQ: [How do I go back to an older version?](https://github.com/zhugecaomao/ALTRun/wiki/FAQ)

### New
- **Hotkeys that run custom commands and scripts**:
  - In the hotkey window, **Choose...** opens a searchable list of commands (ALTRun's own, custom commands, scripts, system commands): type to filter (name, keyword, pinyin initials), `↑` `↓` and `Enter` to pick. A grey line below tells what the command is, and for a custom command its target and how it gets the selected content
  - A custom command's edit window has a **Triggers** line at the bottom (`Keyword ping · Selection IP · Hotkey Ctrl+Alt+P`) and **Set Hotkey...**: add, change or delete its hotkeys there; they are saved with the command (Cancel drops them too). The actions panel (`→`) of a custom command in the results has **Set Hotkey...** / **Change Hotkey Ctrl+Alt+N...** too
  - A command with `{query}` or a content type, and a script with `@altrun.argument` or `@altrun.selection`, gets the selected content (with the same shell character checks as the actions for selected content); with nothing selected, one with a keyword opens the search window with the keyword filled in. Other commands just run
  - When the hotkeys change, ALTRun restarts so they work at once
- **Live results from scripts** (`@altrun.mode filter`): typing "keyword text" runs the script in the background with the text and shows what it prints (one result per line, Tab-separated, or JSON) as results, which open files, folders and web addresses or copy text. The first run starts at once, later ones when typing pauses for 0.15 seconds; a new run ends the previous one (with everything it started), and a run takes at most 10 seconds; when something goes wrong, one row says why. `.ahk`, `.py` and `.ps1`, started directly, not through cmd. With `@altrun.filter altrun` the script runs only once when you enter its keyword and ALTRun filters what it printed while you type (fuzzy, pinyin initials too): for lists that don't depend on the text and for slow starters such as PowerShell. A new example script "Environment Variables" (keyword `envvar`). See the Wiki: [Scripts](https://github.com/zhugecaomao/ALTRun/wiki/Scripts)
- **Scripts for selected content**: a script with `@altrun.selection Text, PDF` (built-in or your own content types) appears in the actions panel for selected content (`Ctrl+Alt+\`) after the custom commands, with the selection as its argument (one argument per selected file); it isn't offered when the selection isn't safe for the script's command line
- **Add a command or a content type from the selection**: when nothing is set up yet for the selected content's type, the actions panel ends with **Add a Command for This Content...** (the command window opens with the content type filled in) and, when the content matches none of your types, **Make a Content Type from It...**: ALTRun guesses a rule from the selection (numbers, letters and numbers, e-mail, web address by site, other text as it is; files by extension), and the type window shows whether the selection matches while you edit; after OK the command window for the new type opens
- **Placeholders that won't work are pointed out**: Preferences → Custom Commands has a Status column (`{query} empty`, `Use {query}`, `Unknown {date}`), and OK in the command window explains the problem and asks whether to save anyway
- Preferences → Hotkeys lists **Other hotkeys**, read-only: the hotkeys set on other pages (show ALTRun, the second hotkey, actions for selected content, clipboard history, Quick Switch, the dialog panel's search box, Date Stamp) and their page, as the boxes on those pages are now; double-click one to go to its page
- **Data folder location** (Preferences → Advanced → Data → Change Location...): a small window lists the usual places on this computer (`%OneDrive%\ALTRun\Data`, one folder per computer `%OneDrive%\ALTRun\Data-%COMPUTERNAME%`, work or school OneDrive, Dropbox, Documents, the default), or type or browse; it says what the location means (shared / one per computer / one per user) and which folder it is on this computer. Environment variables are saved as written, so computers sharing one OneDrive can each use their own folder

### Improvements
- **Learned ranking stays with a custom command, snippet or sync task when you rename it or change its target** (they now have a fixed `Id`); a script's is kept by its file name, also after moving between the portable and installed versions or changing the data folder
- Preferences: the page list is grouped (General / Search / Commands & Triggers / Window Tools / Automation / Usage, Advanced) with the pages reordered to match; after **Apply** Preferences reopens on the same page by its name
- The hotkey window warns at once when another hotkey already uses the same keys in the same windows (only one of them would work), naming it; before, only **Apply** did
- Preferences → Hotkeys: the Action column shows names (`Run: Notepad`, the system command's name, `Search: folder {selection}`) instead of Ids; hotkeys whose command or script is gone are shown in red
- Deleting a custom command (in Preferences, or `Ctrl+Del` in the results) deletes the hotkeys that run it too, after saying which; with `Ctrl+Del` they stop at once
- Preferences → Scripts: the "Runs as" column shows "Live results" (or in red why a script can't give them), and a new "Type" column shows its content types; Preferences → Selection lists the scripts for each type too
- In `ALTRun.json`, the 15 settings of the Search Window and Keyboard pages move to new `Window` and `Keyboard` groups that match the pages
- Browser history search (`h`): the page list read in is let go 1 minute after the window hides in history search too (common with "Keep last query"), instead of keeping a few MB
- The FAQ explains how to go back to an older version with the backups

### Fixes
- Actions for selected content and hotkeys that take the selection: when the hotkey was pressed by another program (a macro tool, remote desktop), copying the selection sometimes failed and typed a "c" into the program; ALTRun now waits until Ctrl and the other keys are released
- Two custom commands with the same type, target and arguments (different name or keyword) were listed only once; now both are
- An environment variable in the data folder location that doesn't exist on this computer (e.g. no OneDrive) no longer creates a folder named `%OneDrive%` in the program folder; the default location is used and Preferences says why
- When the Caps Lock helper for administrator windows can't start, the message points to Preferences → Keyboard (it named the Hotkeys page)

---

### 中文说明

**热键可以运行自定义命令和脚本**: 在热键窗口里从可搜索的列表选命令, 或者直接在命令编辑窗口、命令的动作面板 (`→`) 里设热键; 用了 `{query}` 或设了内容类型的命令会拿到选中的文字或文件。**脚本可以边输入边显示结果** (`@altrun.mode filter`, 类似 Alfred 的 Script Filter): 输入脚本的关键字和文字, 脚本输出的列表就是搜索结果, 可以打开文件、文件夹、网址或复制文字。脚本也能出现在选中内容的操作面板里 (`@altrun.selection`)。在选中内容的面板里, 点两下就能 **为这种内容添加命令, 或者新建一个内容类型**。自定义命令的占位符用不上时马上提示。自定义命令改名、改目标后, 学到的排序不再丢失。偏好设置的页面分了组, 热键页列出其他页面设置的热键, 数据文件夹可以放在 OneDrive 或 Dropbox 里并且每台电脑一个文件夹。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 第一次启动这个版本时设置文件升级到版本 7: 原来的文件备份为 `ALTRun.v6.backup.json` (学习排序备份为 `Knowledge.v1.backup.json`), 并提示一次。退回旧版本的做法见常见问题: [怎样退回旧版本?](https://github.com/zhugecaomao/ALTRun/wiki/FAQ-zh)

#### 新增
- **热键运行自定义命令和脚本**:
  - 热键窗口里点 **选择...** 打开可搜索的命令列表 (ALTRun 自己的、自定义命令、脚本、系统命令), 输入筛选 (名称、关键字、拼音首字母), `↑` `↓` 和 `Enter` 选定。下面一行灰字说明这是什么命令, 自定义命令还写出目标和怎样拿到选中的内容
  - 自定义命令的编辑窗口最下面有一行 **触发方式** (`关键字 ping · 选中内容 IP · 热键 Ctrl+Alt+P`) 和 **设热键...**: 在这里添加、修改、删除它的热键, 和命令一起保存 (取消就一起不要)。搜索结果里自定义命令的动作面板 (`→`) 也有 **设热键...** / **更改热键 Ctrl+Alt+N...**
  - 带 `{query}` 或设了内容类型的命令, 以及写了 `@altrun.argument` 或 `@altrun.selection` 的脚本, 拿到选中的内容 (和选中内容的操作一样检查 shell 特殊字符); 没有选中时, 有关键字的打开搜索窗口并填好关键字; 其他命令直接运行
  - 热键有变化时 ALTRun 重新启动, 马上生效
- **脚本实时结果** (`@altrun.mode filter`): 输入 "关键字 文字" 时在后台用这段文字运行脚本, 把它输出的列表 (每行一个, Tab 分隔; 或 JSON) 显示成结果, 能打开文件、文件夹、网址或复制文字。第一次马上运行, 之后停下输入 0.15 秒再运行; 新的一次开始时结束上一次 (连同它启动的程序), 每次最多 10 秒; 出错时显示一行原因。支持 `.ahk` `.py` `.ps1`, 直接启动, 不经过 cmd。加上 `@altrun.filter altrun` 时, 进入关键字只运行一次脚本, 之后边输入边由 ALTRun 过滤它的输出 (模糊匹配, 也认拼音首字母): 适合和输入无关的列表, 以及 PowerShell 这种启动慢的脚本。新增示例脚本 "Environment Variables" (关键字 `envvar`)。见 Wiki [脚本](https://github.com/zhugecaomao/ALTRun/wiki/Scripts-zh)
- **脚本处理选中内容**: 脚本开头写 `@altrun.selection Text, PDF` (内置或自己的内容类型), 选中这些类型的内容按 `Ctrl+Alt+\` 时脚本排在自定义命令后面, 选中的内容作为参数传入 (多个文件每个一个参数); 选中的内容对脚本的命令行不安全时不列出
- **从选中的内容添加命令或内容类型**: 选中内容的类型还没有设任何命令时, 操作面板最后有 **为这种内容添加命令...** (打开命令编辑窗口, 内容类型已填好); 不符合你的任何类型时还有 **用它新建内容类型...**: 按选中的内容猜规则 (纯数字、字母加数字、邮箱、网址按网站、其他文字原样; 文件按扩展名), 编辑类型时一行显示选中的内容是否符合; 确定后接着打开这个类型的命令编辑窗口
- **用不上的占位符直接提示**: 偏好设置 → 自定义命令 加了 "状态" 列 (`{query} 收不到`、`改用 {query}`、`不认识 {date}`); 命令编辑窗口点确定时说明原因并问是否仍然保存
- 偏好设置 → 自定义热键 下面列出只读的 **其他热键**: 在其他页面设置的热键 (呼出 ALTRun、第二个呼出热键、选中内容的操作、剪贴板历史、对话框跳转、对话框面板的搜索框、一键加日期) 和它们在哪一页, 按各页热键框现在的内容显示; 双击一行跳到那一页
- **数据文件夹位置** (偏好设置 → 高级 → 数据 → 更改位置...): 小窗口列出这台电脑上常用的位置 (`%OneDrive%\ALTRun\Data`、每台电脑一个文件夹的 `%OneDrive%\ALTRun\Data-%COMPUTERNAME%`、工作或学校 OneDrive、Dropbox、文档、默认位置), 也可以输入或浏览; 下面说明这个位置的意思 (共用 / 每台电脑一个 / 每个用户一个) 和在这台电脑上是哪个文件夹。环境变量按写的样子保存, 共用一个 OneDrive 的几台电脑可以各用各的文件夹

#### 改进
- **自定义命令、文字片段、同步任务改名或改目标后, 学到的排序还在** (它们有了固定的 `Id`); 脚本的按文件名记, 在便携版和安装版之间切换、换数据文件夹后也保留
- 偏好设置左边的页面列表分组 (常规 / 搜索 / 命令和触发 / 窗口工具 / 自动化 / 统计、高级), 页面顺序跟着调整; 点 **应用** 后按页名回到原来那一页
- 热键窗口当场提示重复: 别的热键在同样的窗口里已经用了这组键时 (只有一个会起作用), 写出是哪一个; 以前要到点 **应用** 时才提示
- 偏好设置 → 自定义热键 的 "动作" 列显示名称 (`运行: Notepad`、系统命令的名称、`搜索: folder {selection}`), 不再是 Id; 命令或脚本已经不在的热键显示成红字
- 删除自定义命令时 (偏好设置里, 或搜索结果里 `Ctrl+Del`), 运行它的热键一起删除, 删除前写出是哪些; `Ctrl+Del` 删掉的热键马上停用
- 偏好设置 → 脚本: "运行方式" 列显示 "实时结果" (不能实时显示时用红字写出原因), 新加的 "类型" 列显示脚本的内容类型; 偏好设置 → 选中内容 也列出每个类型的脚本
- `ALTRun.json` 里搜索窗口页和键盘页的 15 个设置挪到新的 `Window` 和 `Keyboard` 两组, 和页面对应
- 浏览器历史搜索 (`h`): 在历史搜索里直接隐藏窗口时 (开着 "保留上次搜索" 时常见), 读入的网页列表 1 分钟后也会释放, 不再一直占着几 MB 内存
- 常见问题里写了怎样用备份退回旧版本

#### 修复
- 选中内容的操作和取选中内容的热键: 热键由别的程序 (宏工具、远程桌面) 模拟按下时, 偶尔复制失败, 还会在原程序里打出一个 "c"; 现在等 Ctrl 等键松开后再复制
- 类型、目标、参数完全一样的两条自定义命令 (名称或关键字不同) 以前只列出一条, 现在都列出
- 数据文件夹位置里的环境变量在这台电脑上不存在时 (例如没装 OneDrive), 不再在程序文件夹里建一个名叫 `%OneDrive%` 的文件夹, 而是用默认位置并在偏好设置里说明
- 管理员窗口里的 CapsLock 小助手启动失败时, 提示指向 偏好设置 → 键盘 (以前写的是自定义热键页)

## [2026.11.12]

### Summary

**Search your browser history**: type `h word` to search the history of Chrome, Edge, Brave and Vivaldi (Chinese titles also by their pinyin initials); it is read only on this computer and never saved or sent anywhere. **Your settings and clipboard history are safer**: when their files are briefly in use by a sync tool or antivirus, they are no longer taken as broken or empty and overwritten. **Folder Sync is safer**: a task with `/MIR` or `/PURGE` in its other options is now previewed and asks before deleting, like a mirror. **Opening folders in a new tab is more reliable**: an offline network folder no longer freezes ALTRun for about 20 seconds, and opening two folders quickly no longer leaves an empty tab; the file dialog panel no longer covers the dialog's buttons. Custom commands can use `{hwnd}` and `{pid}` of the window in front. One-click updates, Store app listing and the administrator task were hardened, and ALTRun no longer runs hidden PowerShell commands of its own.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- The settings file version is unchanged

### New
- **Search browser history** (#448): type `h word` to search the history of Chrome, Edge, Brave and Vivaldi (every profile): pages whose title or URL contains every word, most recently visited first; Chinese titles also match by their pinyin initials. `h ` alone lists the most recently visited pages. `Enter` opens the page in the default browser, `Alt+Enter` copies the URL
  - Searched only after the keyword, so history never mixes into normal results; read only on this computer from the browsers' History database with Windows' own winsqlite3.dll (without locking or changing it, also while the browser is open); ALTRun keeps no copy of the history and sends nothing. The page list is let go 1 minute after leaving history search
  - The keyword and the switch are in Preferences → Features. See the Wiki: [Bookmarks](https://github.com/zhugecaomao/ALTRun/wiki/Bookmarks)
- **`{hwnd}` and `{pid}` in custom commands** (#445): in a custom command's target or arguments they become the handle and process ID (decimal) of the window that was in front before ALTRun was shown, so a script can act on that window (e.g. get the file it has open). Run from the actions panel for selected content (`Ctrl+Alt+\`), pinned or recent items, they are also filled in with the window of that moment; empty when that window has closed. See the Wiki: [Custom Commands](https://github.com/zhugecaomao/ALTRun/wiki/Custom-Commands)

### Improvements
- **Network folders (`\\server\share\`, mapped network drives) no longer freeze ALTRun at every key press while their server is offline**: it waits at most 0.5 seconds and remembers the result for 10 seconds
- The file dialog's folder panel no longer covers the dialog's buttons and file list (#440): when the whole list doesn't fit above or below the dialog it shows fewer rows (at least 3, the rest scroll); when even 3 don't fit (a very tall or maximized dialog) only its search box is shown, below, above or on the dialog's title bar, and the list opens when you click it or press `Ctrl+Shift+G` and closes again when you go back to the dialog
- Preferences opens faster: the page list icons are drawn once (they were drawn twice), and only where the icons are
- Store apps are listed inside ALTRun through Windows (shell:AppsFolder) instead of a hidden PowerShell; the background refresh (at most once an hour) waits until the search window is hidden, a manual index rebuild does it at once
- One-click updates extract with Windows' own tar.exe only, without the PowerShell (Expand-Archive) fallback, so ALTRun runs no hidden PowerShell of its own any more (your .ps1 scripts run as before). When extracting fails, it offers the download page for a manual update as before
- One-click updates verify, extract and copy the download in `Update.tmp` in the program folder (deleted when done or failed) instead of `%TEMP%`: when ALTRun is installed in a protected folder (e.g. Program Files) and runs as administrator, programs with normal rights can't swap the files after they were checked
- The command line `ALTRun.exe -Update` handed to an ALTRun that is already running now asks before updating (as Check for Updates in the tray menu does); when ALTRun isn't running yet it still updates right away
- Caps Lock "also in administrator windows": when it is turned on and ALTRun's folder can be changed without administrator rights, a warning comes first (another program could replace ALTRun and get administrator rights through this highest-privilege scheduled task), suggesting a folder only administrators can change, such as C:\Program Files; you can still turn it on. SECURITY and the Wiki's Hotkeys page say so too
- The Caps Lock scheduled task for administrator windows is created from an XML file with an unpredictable name, locked against changes until schtasks has read it
- Messages from other programs (WM_COPYDATA: the arguments a newly started ALTRun passes on, Everything's results, Total Commander's current folder) are read only within the length the sender gives; malformed Everything results are ignored
- Number settings (window width, visible rows, clipboard history size, file search results and so on) out of their working range are set to the nearest allowed value at start-up and when Preferences is saved, values that aren't numbers go back to the default, and this is logged; so a hand-edited ALTRun.json or a number box left empty in Preferences can't make the window too narrow or clear a list
- Learned ranking keeps the 3000 most recently picked items (and 5000 inputs), so `Knowledge.json` doesn't keep growing and saving doesn't keep getting slower
- Searching snippets no longer expands the placeholders of every matching snippet (`{clipboard}` reads the clipboard history); only the large view (`Ctrl+L`) expands them
- Turning off "Save clipboard history" asks whether to delete the history already saved on disk too
- Temporary files left by a script's "Show output" are deleted after a day
- Opening folders in a new tab (#440): when Explorer's new tab can't be opened (or can't select the file), the first failure of each run is written to `%Temp%\ALTRun.log`, also with the log turned off, with the reason and the Windows version. The new tab relies on an undocumented Explorer command that a Windows update may break; before, only the debug log (off by default) had it, and users only saw folders open in new windows with no way to find out why. Normal cases (no Explorer window, a folder that doesn't exist or can't be reached, Windows 10) aren't logged; a folder that doesn't exist no longer opens an empty tab that is then closed
- Usage statistics count each system command separately (`System:<Id>` in `Data\Usage.json`, also when run from a hotkey), to find out which system commands are used; not shown on the statistics page yet, and the totals are unchanged
- Code: Quick Switch is split into 5 files by function (window watching, folder panel, favorites and the ☆ menu, file dialogs, file managers), no change in function

### Fixes
- **The settings file being briefly unreadable** (a sync tool or antivirus using it, a cloud file offline) is no longer taken as "malformed": it used to be renamed to `.bad`, and when the rename failed, the default settings could later overwrite the original. Now it retries for about 2 seconds and then asks Retry or Exit; the file isn't renamed or overwritten
- A malformed settings file that can't be kept as `.bad` (both rename and copy fail) no longer gets the default settings written over it either; it also asks Retry or Exit
- **The clipboard history being briefly unreadable at start-up** is no longer taken as empty: the next copy used to overwrite the history file with a new list and delete its images and long texts (pinned items too). Now it is left alone and read again before saving, and the old items are added after the new copies; a malformed history file is kept as `ClipboardHistory.json.bad`
- A settings file saved by a newer ALTRun (computers sharing a data folder with different versions, or going back to an older version): the older version no longer sets the settings version back (which made the newer one upgrade again), keeps the settings it doesn't know as they are, and says at start-up that ALTRun on this computer needs updating
- **Folder Sync**: a task with `/MIR` or `/PURGE` in "Other options" deletes extra files in the target like a mirror, but wasn't previewed or confirmed because its mode wasn't "Mirror", and ran even when the source folder was missing or empty. Such tasks are now treated as mirrors: previewed before running and confirmed before deleting; not run when the source is missing or empty; can't mirror to the root of a drive, share, OneDrive folder or user folder; can't sync continuously
- Folder Sync: a task with `/MOV` or `/MOVE` in "Other options" (robocopy deletes the source files after copying) gets a warning once when saved
- Opening folders in a new tab (#440): **a folder on an offline server or NAS no longer freezes ALTRun for about 20 seconds**; a network folder that doesn't answer within 0.5 seconds opens in a new window, and Explorer does the waiting
- Opening folders in a new tab (#440): two folders opened in quick succession (e.g. two folder hotkeys pressed one after the other) each get their own new tab, instead of both using the same tab and leaving an empty one; a wait interrupted by another open for too long is no longer taken as a failure
- Quick Switch: clicking a panel folder in the "Browse for Folder" dialog of a program running as administrator did nothing; now it says ALTRun has to run as administrator too to switch there, and the reason a folder can't be selected is always logged (AppInn forum)
- Quick Switch: when selecting a folder in a "Browse for Folder" dialog times out, the memory the dialog may still read is no longer freed
- When an action that borrows the clipboard (actions for selected content, pasting snippets and text, pasting files and images from the clipboard history) fails half way, the original clipboard content is restored too
- The debug log no longer records the text in the search box (two diagnostic messages used to log its first 30 characters), only its length
- Preferences → Applications / Search Sources: an invalid regular expression in "Exclude (regex)" is reported when saving and its page is opened; a bad pattern written by hand in the settings file is ignored by the scan and logged once, instead of failing again and again. An empty "Exclude" in Applications no longer excludes every Store app
- Web search URLs were encoded wrongly when the search text had emoji and similar characters
- Windows Terminal opened at a drive root such as `C:\` got a wrong path; a folder name or command with `;` was split into two tabs
- A script argument ending in `\` (e.g. `C:\`) or with `\` before `"` reached the script wrongly; a script run through cmd (batch files, or "Show output" / silent runs) with `"` in its arguments isn't run and says why, so the rest can't be taken by cmd as a command
- Learned ranking, usage statistics, the application index cache and sync task state files edited badly by hand or only half written: the bad entries are ignored instead of causing errors when searching or at start-up
- Sync window: after **Stop**, **Preview** left the progress bar standing still. Stop turns the bar paused (yellow), and switching to the moving bar for the preview didn't set it back to normal, so it didn't move; now it does

---

### 中文说明

**搜索浏览器历史记录**: 输入 `h 关键词` 搜索 Chrome、Edge、Brave、Vivaldi 的历史记录 (中文标题也能用拼音首字母), 只在本机读取, 不另存、不上传。**设置和剪贴板历史更不容易丢**: 文件一时被同步工具或杀毒软件占用时, 不再被当成损坏或空的而被覆盖。**文件夹同步更安全**: "其他参数" 里写了 `/MIR` 或 `/PURGE` 的任务也像镜像一样先预览, 删除前询问。**在新标签页中打开文件夹更可靠**: 离线的网络文件夹不再让 ALTRun 卡住约 20 秒, 很快地连续打开两个文件夹不再留下空标签; 对话框文件夹面板不再挡住对话框的按钮。自定义命令可以用 `{hwnd}` 和 `{pid}` 拿到前台窗口。另外一键更新、商店应用列表和管理员计划任务都加强了安全, ALTRun 自己不再在后台运行 PowerShell。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 设置文件的版本没有变

#### 新增
- **搜索浏览器历史记录** (#448): 输入 `h 关键词` 搜索 Chrome、Edge、Brave、Vivaldi (所有用户配置) 的历史记录, 标题或网址里包含每个关键词的网页按最近访问时间排列, 中文标题也能用拼音首字母; 只输入 `h ` 列出最近访问的网页。`Enter` 在默认浏览器打开, `Alt+Enter` 复制网址
  - 只在输入关键字时才搜, 不会混进普通搜索结果; 只在本机读取浏览器的 History 数据库 (用 Windows 自带的 winsqlite3.dll, 不锁定、不修改, 浏览器开着也可以), ALTRun 不另存历史记录、不上传。退出历史搜索 1 分钟后释放读入的网页列表
  - 关键字和开关在偏好设置 → 功能。见 Wiki [浏览器书签](https://github.com/zhugecaomao/ALTRun/wiki/Bookmarks-zh)
- **自定义命令可以用 `{hwnd}` 和 `{pid}`** (#445): 写在自定义命令的目标或参数里, 运行时换成呼出 ALTRun 之前前台窗口的句柄和进程 ID (十进制), 脚本可以拿它对这个窗口做后续操作 (例如取它打开的文件)。从选中内容的动作面板 (`Ctrl+Alt+\`) 运行、置顶或最近使用的条目也是每次运行时才填入当时的窗口; 那个窗口已经关掉时换成空。见 Wiki [自定义命令](https://github.com/zhugecaomao/ALTRun/wiki/Custom-Commands-zh)

#### 改进
- **浏览网络文件夹 (`\\server\share\`、映射的网络驱动器) 时, 服务器离线不再每按一个键就卡住几秒**: 最多等 0.5 秒, 结果记住 10 秒
- 对话框文件夹面板不再挡住对话框的按钮和文件列表 (#440): 对话框上下放不下整个列表时少显示几行 (至少 3 行, 其余滚动); 连 3 行都放不下时 (对话框很高或最大化) 只显示搜索框, 放在对话框下方、上方或标题栏上, 点它或按 `Ctrl+Shift+G` 才打开列表, 回到对话框又收起
- 打开偏好设置更快: 左侧页面列表的图标只画一次 (原来画两次), 而且只处理图标所在的区域
- 商店应用改为在程序内通过系统接口 (shell:AppsFolder) 列出, 不再启动隐藏的 PowerShell; 后台更新 (最多每小时一次) 等搜索窗口隐藏后才做, 手动重建索引时马上做
- 一键更新解压只用 Windows 自带的 tar.exe, 去掉 PowerShell (Expand-Archive) 后备; 这样 ALTRun 自己不会再在后台运行 PowerShell (运行你的 .ps1 脚本不变)。解压失败时和以前一样提示打开下载页手动更新
- 一键更新: 下载的更新包放在程序文件夹里的 `Update.tmp` 里校验、解压和复制 (完成或失败后删除), 不再放在 `%TEMP%`; 程序装在受保护的文件夹 (如 Program Files) 并以管理员身份运行时, 普通权限的程序无法在校验之后替换这些文件
- 命令行 `ALTRun.exe -Update` 交给已经在运行的 ALTRun 时, 先询问再更新 (和托盘菜单里检查更新一样); ALTRun 还没运行时仍然直接更新
- CapsLock "在管理员窗口里也生效": 开启时如果 ALTRun 所在的文件夹不用管理员权限就能修改, 先提醒 (其他程序可以替换 ALTRun, 再通过这个最高权限的计划任务拿到管理员权限), 建议先移到 C:\Program Files 等只有管理员能修改的文件夹; 仍然可以选择开启。SECURITY 和 Wiki 热键页也写明了
- 管理员窗口里 Caps Lock 切换输入法的计划任务: 创建时用的 XML 文件名不可预测, 并在 schtasks 读取完之前锁住不让其他程序修改
- 接收其他程序发来的消息 (WM_COPYDATA: 新启动的 ALTRun 传来的参数、Everything 的搜索结果、Total Commander 的当前文件夹) 时只读取对方给出的长度以内的数据, 格式不对的 Everything 结果直接忽略
- 设置里的数值 (窗口宽度、显示行数、剪贴板历史条数、文件搜索结果数等) 超出可用范围时, 启动和偏好设置保存时改成最接近的允许值, 不是数字的改回默认值, 并写进日志; 避免手动编辑 ALTRun.json 或偏好设置里留空的数字框造成窗口过窄、列表被清空等问题
- 学习排序只保留最近选过的 3000 项 (和 5000 个输入), 用久了 `Knowledge.json` 不会一直变大, 保存也不会越来越慢
- 搜索片段时不再为每个匹配的片段展开占位符 (`{clipboard}` 会读剪贴板历史), 只在 `Ctrl+L` 大字显示时才展开
- 关掉 "保存剪贴板历史" 时, 会问要不要把之前保存在磁盘上的历史也删掉
- 脚本 "显示输出" 留下的临时文件一天后自动删除
- 在新标签页中打开文件夹 (#440): 资源管理器的新标签没能打开 (或者没能选中文件) 时, 每次运行第一次会写进日志 `%Temp%\ALTRun.log`, 日志关着也写, 带原因和 Windows 版本。新标签靠的是资源管理器没有公开的命令, Windows 更新后可能失效; 以前只写调试日志 (默认关), 用户只看到文件夹改成在新窗口打开, 查不出原因。没有资源管理器窗口、文件夹不存在或连不上、Windows 10 等正常情况不写; 文件夹不存在时也不再先开一个空标签再关掉
- 使用统计按每条系统命令分别记次数 (`Data\Usage.json` 里的 `System:<Id>`, 用热键运行的也记), 用来判断哪些系统命令有人用; 统计页面暂不显示, 合计次数不变
- 代码整理: Quick Switch 按功能拆成 5 个文件 (窗口监视、文件夹面板、收藏夹和 ☆ 菜单、文件对话框、文件管理器), 功能不变

#### 修复
- **设置文件一时打不开** (同步工具或杀毒软件正在使用、云端文件离线) 不再被当成 "格式错误": 原来会把它改名为 `.bad`, 改名失败时默认设置之后可能盖掉原来的设置。现在先重试约 2 秒, 仍打不开就问 "重试" 还是 "退出", 文件不改名、不覆盖
- 格式有错误的设置文件留不成 `.bad` 时 (改名和复制都失败), 也不再写入默认设置, 同样问重试还是退出
- **剪贴板历史在启动时一时打不开, 不再被当成空的**: 原来下一次复制就会用新的列表覆盖历史文件, 并删掉其中的图片和长文本 (置顶的条目也丢)。现在先不动它, 保存之前再读一次, 读到后把原来的条目接在这次新复制的后面; 格式有错误的历史文件留成 `ClipboardHistory.json.bad`
- 设置文件由更新版本的 ALTRun 保存时 (几台电脑共用数据文件夹而版本不同, 或者退回旧版本), 旧版本不再把设置版本号改回去 (原来新版本会因此把升级再做一遍), 不认识的设置原样保留; 启动时提示这台电脑上的 ALTRun 需要更新
- **文件夹同步**: "其他参数" 里写了 `/MIR` 或 `/PURGE` 的任务会像镜像一样删除目标里多出来的文件, 原来却因为模式不是 "镜像" 而不预览、不询问, 源文件夹找不到或是空的也照样运行。现在这样的任务按镜像对待: 运行前先预览, 要删除时先询问; 源找不到或为空时不运行; 不能镜像到盘符、共享、OneDrive 文件夹和用户文件夹的根目录; 不能持续同步
- 文件夹同步: "其他参数" 里有 `/MOV` 或 `/MOVE` (robocopy 复制完会删掉源里的文件) 时, 保存任务时提醒一次
- 在新标签页中打开文件夹 (#440): **打开离线服务器或 NAS 上的文件夹时, ALTRun 不再卡住约 20 秒**; 网络文件夹 0.5 秒内没有响应时新开窗口, 由资源管理器去等
- 在新标签页中打开文件夹 (#440): 很快地连续打开两个文件夹 (例如连按两个文件夹的热键) 时, 每个文件夹都进自己的新标签, 不会两次用到同一个标签而留下空标签; 等待被另一次打开打断太久时, 不再误判失败
- Quick Switch: 在以管理员身份运行的程序的 "浏览文件夹" 对话框里点面板文件夹, 以前没有任何反应, 现在提示要以管理员身份运行 ALTRun 才能跳转; 选不中文件夹的原因都写进日志 (AppInn 论坛反馈)
- Quick Switch 选择 "浏览文件夹" 对话框里的文件夹超时时, 不再释放对话框还可能读取的内存
- 借用剪贴板的操作 (选中内容的操作、粘贴片段和文字、粘贴剪贴板历史里的文件和图片) 中途出错时, 原来的剪贴板内容也会恢复
- 调试日志不再写入搜索框里的文字 (两处诊断信息原来会记前 30 个字), 只记长度
- 偏好设置 → 应用搜索 / 搜索来源 的 "排除 (正则)" 填了无效的正则表达式时, 保存时提示并跳到那一页; 手动改设置文件写错时, 扫描忽略它并在日志里记一次, 不再反复报错。另外应用搜索的 "排除" 留空时, 商店应用不会再全部被排除
- 搜索词里有 emoji 等字符时, 网页搜索的网址编码错误
- Windows Terminal 在 `C:\` 这类根目录打开时路径出错; 文件夹名或命令里有 `;` 时被拆成两个标签
- 脚本参数以 `\` 结尾 (如 `C:\`) 或 `\` 后面跟着 `"` 时, 脚本收到的参数不对; 经过 cmd 运行的脚本 (批处理、显示输出或静默运行的) 参数里有 `"` 时不运行并提示, 避免后面的字符被 cmd 当成命令
- 学习排序、使用统计、应用索引缓存和同步任务的状态文件被手动改坏或只写了一半时, 忽略坏的条目, 不再在搜索或启动时报错
- 同步窗口: 点 **停止** 之后再点 **预览**, 进度条不动。停止时进度条变成暂停 (黄色), 再预览切换到来回移动的进度条时没有恢复成正常状态; 现在先恢复正常

## [2026.11.11]

### Summary

**Your own actions for selected content**: define content types such as an order number pattern or PDF files, and the custom commands you set for them come first when you select something and press `Ctrl+Alt+\`, ready to filter by typing; a new Preferences → Selection page has a test box, and typical types come with working commands (an email address → Send Email, an IP address → Ping, coordinates → Google Maps, text files → Notepad, images → Paint). **Folders can open in a new tab** of the File Explorer window you used last (Windows 11) or of Total Commander. **Hotkeys can search the selected text in ALTRun** (`Ctrl+Alt+F` for folders, `Ctrl+Alt+D` for documents), set up in a new hotkey window. A program started from ALTRun that is already running now comes to the front instead of only flashing on the taskbar, and a sync task opened from Preferences can preview and run again.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- The settings file version is unchanged; the new settings are added with their defaults. The selection hotkey (`Ctrl+Alt+\`) moved from Preferences → General to the new Selection page. The new examples (content types, hotkeys, commands) come with new installations; existing settings get them with **Add Examples** on each list page

### New
- **Your own actions for selected content** (#434): select text, files or a URL in any program and press `Ctrl+Alt+\`; the custom commands set for its content types come first in the actions panel (Enter runs the first, typing filters)
  - Preferences → **Selection**: the hotkey and the **content types**: `Text (regex)` types match the selected text with a regular expression (e.g. `^PO\d{8}$`), `File (extensions)` types match selected files (e.g. `pdf, docx`); built-in types `Text`, `Url`, `File`, `Folder`, `Files` need no entry. A **Test** box shows which types a sample text or file has and which commands come first (type it, paste it, drop a file or choose one with `...`); the list shows the commands that use each type
  - In a custom command's edit window, **Selection types** picks the types from a menu; `{query}` becomes the selected text or path (encoded in URLs), and a program without `{query}` gets the selection as its last argument
  - Typical types with working commands: Email → **Send Email** (new default command, `mailto:{query}`), IP → Ping, Coordinates (e.g. `1.3521, 103.8198`) → Google Maps, Text files → Notepad, Images → Paint; **Add Examples** on the Selection page also brings the commands along
  - Selected text can't run something else: a command is left out when the text has a line break or a double quote (except web addresses, which are encoded), or when the command runs `cmd` or PowerShell (also through `%ComSpec%` or another program such as `wt.exe`) and the text has their special characters
- **Open folders in a new tab** (#440, AutoHotkey forum): Preferences → General → File manager → "Open folders in a new tab"
  - File Explorer (Windows 11 22H2 or later): a new tab of the Explorer window you used last; Reveal (`Ctrl+Enter`) selects the file in it. With no Explorer window open, a new window as before
  - Total Commander: `/O /T` are added
- **Search the selected text in ALTRun from a hotkey** (#427): a custom hotkey's action "Search in ALTRun" types its search text into the search box, with `{selection}` replaced by the text selected in the program in front; new installations have `Ctrl+Alt+F` (`folder {selection}`), `Ctrl+Alt+D` (`doc {selection}`) and `Ctrl+Alt+R` (`recent `)
- **A hotkey window of its own** (Preferences → Hotkeys → Add / Edit): hotkey, action, search text (with an **Insert ▾** menu for `{selection}` and the search scopes) and where it works, each with a description, and a line that says what the hotkey will do
- **Add Examples** on the Hotkeys, Custom Commands, Snippets and Web Search pages (on Web Search: Add Built-ins): adds the default items missing from your list, skips the ones you have, and says how many
- The file dialog panel's favorites menu opens from the keyboard: `Alt+↓` or `F4` in the panel's search box

### Improvements
- **One-click updates download faster** through GitHub's API (the release download links took 9–11 seconds or failed during GitHub's incidents in November), falling back to the download link and then the old way; when it falls back to the old way, the progress window says ALTRun may not respond for a moment
- The file dialog panel: when nothing is found and Everything isn't running, a line says which folders the built-in index covers and opens File Search to add more (#424)
- The favorites menu reads at most 500 subfolders of a favorite and lists them by name, as Explorer does, so a huge folder or a sleeping USB disk doesn't keep you waiting
- Preferences: the page list fills its height; the extra list commands (Check Paths, Import / Export, Add Examples) are in a **More ▾** menu, and drop-down buttons show a separator before the arrow
- A URL custom command starting with `mailto:{query}` keeps the `@` of the address
- The same unexpected error repeating (e.g. every second) is logged in full 5 times, then counted once an hour, so the log doesn't keep growing

### Fixes
- **A program that is already running, behind other windows, now comes to the front** when started from ALTRun, instead of only flashing on the taskbar (AutoHotkey forum)
- **Folder Sync**: a task's window opened from Preferences → Folder Sync → Sync... refused to preview or run, saying another task had the same name (since 2026.11.09). Two tasks that really share a name (written by hand in `ALTRun.json`) are refused, as they would share their state, window and log
- Switching to a file dialog over a remote desktop could type the path while Alt / Ctrl / Shift was still held; recording a hotkey now sees modifiers held over a remote desktop too
- Closing the file dialog panel's star or right-click menu with Esc left the focus in ALTRun's hidden window, so typing didn't reach the dialog
- Two writes of the same file at once (e.g. a save while a timer saves) could fail after 2 seconds with "The system cannot find the file specified" and "settings couldn't be saved"
- An Everything search started while another one waited for its reply could get the other one's results
- A sync window's place and size are saved when ALTRun quits, not only when the window is closed

---

### 中文说明

**选中内容的操作可以加入自己的命令**: 定义内容类型 (例如订单号的格式、PDF 文件), 选中内容后按 `Ctrl+Alt+\`, 为这些类型设定的自定义命令排在最前面, 照常可以打字筛选; 偏好设置新增 "选中内容" 页, 有测试框, 还自带常用的类型和能直接用的命令 (邮箱地址 → 发邮件、IP 地址 → Ping、坐标 → Google 地图、文本文件 → 记事本、图片 → 画图)。**文件夹可以在新标签页中打开**: 资源管理器 (Windows 11) 在最近用过的窗口里开新标签, Total Commander 也一样。**热键可以直接在 ALTRun 中搜索选中的文字** (`Ctrl+Alt+F` 搜文件夹、`Ctrl+Alt+D` 搜文档), 热键有了自己的编辑窗口。从 ALTRun 启动一个已经在运行的程序时, 它的窗口会到前台, 不再只是任务栏闪烁; 从偏好设置打开的同步任务又能预览和运行了。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 设置文件的版本没有变, 新的设置项用默认值补上。选中内容的热键 (`Ctrl+Alt+\`) 从 偏好设置 → 通用 移到了新的 "选中内容" 页。新的示例 (内容类型、热键、命令) 随新安装提供, 已有的设置可以在各列表页点 **添加示例** 补上

#### 新增
- **选中内容的操作可以加入自己的命令** (#434): 在任何程序里选中文字、文件或网址, 按 `Ctrl+Alt+\`, 为它的内容类型设定的自定义命令排在操作面板最前面 (回车运行第一个, 打字筛选)
  - 偏好设置 → **选中内容**: 热键和 **内容类型**: `文字 (正则)` 用正则表达式匹配选中的文字 (例如 `^PO\d{8}$`), `文件 (扩展名)` 匹配选中的文件 (例如 `pdf, docx`); 内置类型 `Text`、`Url`、`File`、`Folder`、`Files` 不用添加。**测试** 框显示一段示例文字或一个文件属于哪些类型、哪些命令会排在最前面 (输入、粘贴、拖入文件或点 `...` 选择); 列表里显示每个类型用在哪些命令上
  - 自定义命令的编辑窗口里, **选中内容类型** 用菜单勾选类型; `{query}` 换成选中的文字或路径 (网址里会编码), 没写 `{query}` 的程序把选中的内容作为最后一个参数
  - 常用类型都配了能直接用的命令: Email → **Send Email** (新的默认命令, `mailto:{query}`)、IP → Ping、Coordinates (例如 `1.3521, 103.8198`) → Google Maps、Text files → Notepad、Images → Paint; "选中内容" 页的 **添加示例** 会把命令一起带上
  - 选中的文字不会执行别的命令: 文字里有换行或双引号时不显示这个命令 (网址除外, 会编码); 命令运行 `cmd` 或 PowerShell (也包括写成 `%ComSpec%`、或通过 `wt.exe` 等别的程序启动) 而文字里有它们的特殊字符时也不显示
- **在新标签页中打开文件夹** (#440, AutoHotkey 论坛): 偏好设置 → 通用 → 文件管理器 → "在新标签页中打开文件夹"
  - 资源管理器 (Windows 11 22H2 及以上): 在最近用过的资源管理器窗口里开新标签; "在文件管理器中显示" (`Ctrl+Enter`) 时选中那个文件。没有打开的资源管理器窗口时和以前一样新开窗口
  - Total Commander: 自动加 `/O /T`
- **用热键在 ALTRun 中搜索选中的文字** (#427): 自定义热键的动作 "在 ALTRun 中搜索" 把搜索内容填进搜索框, `{selection}` 换成前台程序里选中的文字; 新安装带 `Ctrl+Alt+F` (`folder {selection}`)、`Ctrl+Alt+D` (`doc {selection}`) 和 `Ctrl+Alt+R` (`recent `)
- **热键有了自己的编辑窗口** (偏好设置 → 自定义热键 → 添加 / 修改): 热键、动作、搜索内容 (**插入 ▾** 菜单可以插入 `{selection}` 和常用的搜索范围)、生效范围, 每组有说明, 最下面一行说明这个热键会做什么
- 自定义热键、自定义命令、文字片段、网页搜索几个列表页可以 **添加示例** (网页搜索页是 "添加内置项"): 补上列表里没有的默认条目, 跳过已有的, 并提示各有几条
- 文件对话框面板的收藏菜单可以用键盘打开: 在面板的搜索框里按 `Alt+↓` 或 `F4`

#### 改进
- **一键更新下载更快**: 改从 GitHub 的 API 下载 (11 月 GitHub 出事故时, Release 的下载链接要 9–11 秒才响应, 有时直接失败), 失败时再用下载链接, 最后才用旧的方式; 用旧方式时进度窗口会说明 ALTRun 可能暂时没有响应
- 文件对话框面板: 搜不到结果又没有运行 Everything 时, 显示一行提示, 说明内置索引覆盖哪些文件夹, 点它打开 "文件搜索" 页添加 (#424)
- 收藏菜单的一个收藏最多读 500 个子文件夹, 按名字排序 (和资源管理器一样), 收藏很大的文件夹或休眠中的移动硬盘时不用久等
- 偏好设置: 左边的页面列表填满整个高度; 列表页的额外命令 (检查路径、导入 / 导出、添加示例) 收进 **更多 ▾** 菜单; 下拉按钮在箭头前显示分隔线
- 网址类型的自定义命令以 `mailto:{query}` 开头时, 地址里的 `@` 不再编码
- 同一个意外错误反复出现时 (例如每秒一次), 日志只完整记录前 5 次, 之后每小时汇总一次, 日志不会一直变大

#### 修复
- **已经在运行、被别的窗口挡住的程序, 从 ALTRun 启动时会到前台**, 不再只是任务栏按钮闪烁 (AutoHotkey 论坛反馈)
- **文件夹同步**: 从 偏好设置 → 文件夹同步 → "同步..." 打开的任务窗口, 点预览或立即同步会提示 "另一个任务和它同名" 而不运行 (2026.11.09 起)。真有两个同名任务时 (在 `ALTRun.json` 里手写的) 仍然拒绝, 因为它们会共用状态、窗口和日志
- 通过远程桌面切换到文件对话框时, 可能在 Alt / Ctrl / Shift 还按着时就开始输入路径; 录制热键时也能认出远程桌面按着的修饰键
- 用 Esc 关掉文件对话框面板的星形菜单或右键菜单后, 焦点留在 ALTRun 的隐藏窗口上, 打字进不了对话框
- 同一个文件同时写两次时 (例如保存时正好碰上计时器也在保存), 可能 2 秒后报错 "The system cannot find the file specified" 并提示设置无法保存
- 等待 Everything 回复时又发起一次搜索, 前一次可能拿到后一次的结果
- 退出 ALTRun 时也保存同步窗口的位置和大小, 不只是关掉窗口时

## [2026.11.09]

### Summary

Folder Sync gets a live sync window: changes show up while robocopy works, with a progress bar, Stop and the result, and the window opens where you left it. The file dialog panel gets favorite folders in a star menu, each with one level of subfolders. The Windows context menu opens straight from a result, and `Ctrl+Shift+Enter` runs a program as administrator. One-click updates download in the background. Settings are written safely to disk with a backup, and unexpected errors are logged instead of showing AutoHotkey's error dialog. Total Commander's Synchronize directories window no longer opens a properties window after ALTRun quits, also over a remote desktop.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- The settings file version is unchanged. From now on the settings as they were before each save are kept as `Data\ALTRun.json.bak`; the backup made by "Restore Defaults" is now `ALTRun.reset.backup.json`. Existing settings keep where the clipboard history is stored (new installations keep it on this PC only)

### New
- **Live sync window** for Folder Sync: Preview and Sync Now open it at once, and it follows the task to the end
  - Checking (a preview): the changes robocopy finds appear as it finds them, with a count and the time; large folders take a while to compare, now you can see it working; Stop ends it
  - Preview: how many files would be copied and their size, which files and folders would be deleted, each with its size (KB / MB / GB)
  - Running: the files appear as robocopy copies them; the bar shows the bytes copied against what the preview found, or a count without a preview; Stop ends it
  - Done: files copied (and their size), deleted, the time; files that couldn't be copied are counted in red
  - The progress also shows on the taskbar button; double-click a row to show the file in Explorer; closing the window doesn't stop the task, and Enter on the task in the search window opens it again
  - The window opens where it was last closed, at the same size, maximized if it was; a second task's window opens a step down and to the right
- **Favorite folders in the file dialog panel**: the star button right of the panel's search box opens them; a favorite with subfolders opens a submenu with one level of them (up to 30; not read on network shares, mapped network drives or CDs, so the menu can't hang); the favorite itself is the first, bold item, so a click always jumps. Add the dialog's folder from the menu, by right-clicking a folder in the panel, or with `Ctrl+D` while the caret is in the panel; edit the list in Preferences → Dialog Panel. The panel's search finds favorites too, listed first
- **Windows context menu straight from a result**: `Shift` + right-click (with the extended items, as in Explorer), `Shift+→` (caret at the end), `Shift+F10` or the menu key. Needs "Windows context menu" on in Preferences → Features
- **`Ctrl+Shift+Enter` runs the selected program, shortcut or script as administrator**, as in Start and Explorer (also Store desktop apps such as Windows Terminal); for other results it does what `Enter` does
- Preferences → Folder Sync → **"Start the preview when a task's window opens"** (off by default)
- Double-tap to show the search window can use one side only: left / right Ctrl, left / right Shift

### Improvements
- **One-click updates download in the background**: hotkeys and the search window keep working; Cancel (or Esc) in the progress window stops it and changes nothing; it gives up after 5 minutes, and tries once more after a network or server error
- **Settings are harder to lose**: settings, clipboard history and the file index are written to the disk before the old file is replaced (a power cut right after saving could leave a zero-filled file); if `ALTRun.json` can't be read, ALTRun offers to start from `ALTRun.json.bak` instead of the defaults
- **Unexpected errors no longer show AutoHotkey's English error dialog**: they are written to `%Temp%\ALTRun.log` (with the file, line and call stack, even with the debug log off) and a short notice says where; the failed action stops and ALTRun keeps running
- **Clipboard history stays on this PC by default** for new installations (`%LOCALAPPDATA%\ALTRun`), so copied text doesn't travel with a portable copy in OneDrive or on a USB stick
- **An item pasted from the clipboard history stays on the clipboard**, so `Ctrl+V` pastes it again, as in Ditto and `Win+V` (#375)
- Search window: an ALTRun icon right of the search box opens the menu (Preferences, help, rebuild index, check for updates, reload, quit); the status bar shows only `Enter` and `→`, the other keys are in the actions panel
- Folder Sync in Preferences only sets tasks up: the buttons are in one row and **Sync...** opens the task's window; Enter on a sync task in the search window opens its window too (Sync Now is under `→`), and a running task's window instead of stopping it
- Quitting with several sync tasks running is faster: all of them are told to stop at once (2 seconds at most in all, instead of up to 2 seconds each)
- The file dialog panel is as wide as the dialog, up to the width of the screen (it used to stop at 1000 pixels)
- Ready for the Microsoft Store: run as the Store package, ALTRun leaves updates to the Store and starts its scheduled tasks with the `altrun` command; the zip, Scoop and winget versions are unchanged

### Fixes
- After quitting or reloading ALTRun with Enter in front of Total Commander's Synchronize directories window, a properties window opened: Enter's key-up reached that window before its focus was back, and Windows hands such a key-up over as a system key (taken as Alt+Enter). ALTRun now waits until Enter is released before it hides, also when the keys come from a remote desktop (Chrome Remote Desktop and others), whose keys never count as physically pressed
- "Copy as path" in the Windows context menu copied nothing
- Double-tapping Ctrl or Shift also showed the search window after the left key and then the right one (e.g. typing capitals with both Shift keys)
- A mirror preview reported deleting files that robocopy keeps (excluded files in the destination) and asked for "Sync and Delete"
- With threads (the default), a preview said it would create folders that already existed
- On some Windows versions a sync task's icon showed as a printer
- Resizing the sync window left traces of text and buttons
- A recent item deleted with `Ctrl+Del` in the empty search box only disappeared after the window was opened again

---

### 中文说明

文件夹同步有了实时的同步窗口: robocopy 运行时变化实时列出, 有进度条、停止按钮和结果, 窗口在上次关掉的地方打开。文件对话框面板可以收藏文件夹, 收藏在星形菜单里, 每个收藏带一层子文件夹。Windows 右键菜单可以直接从结果打开, `Ctrl+Shift+Enter` 以管理员身份运行程序。一键更新改为在后台下载。设置先确实写到磁盘并保留备份, 意外错误写进日志, 不再弹出 AutoHotkey 的报错框。ALTRun 退出后, Total Commander 的 "同步目录" 窗口不再弹出属性窗口, 通过远程桌面操作时也一样。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 设置文件的版本没有变。从这个版本起, 每次保存设置前的版本保留为 `Data\ALTRun.json.bak`; "恢复默认设置" 前的备份改名为 `ALTRun.reset.backup.json`。已有的设置保持剪贴板历史原来的保存位置 (新安装的只存在本机)

#### 新增
- **文件夹同步的实时同步窗口**: 点预览或立即同步时马上打开, 一直跟到任务结束
  - 检查中 (预览): robocopy 找到的变化实时出现在列表里, 显示已找到多少项和用时; 大文件夹比较要花一些时间, 现在能看到它在工作; 可以停止
  - 预览: 会复制多少个文件和总大小、会删除哪些文件和文件夹, 每一项带大小 (KB / MB / GB)
  - 同步中: 复制的文件实时列出; 进度条按已复制的字节数和预览时的总量显示, 没有预览时显示已复制多少; 可以停止
  - 完成: 复制了多少个文件 (和大小)、删除了多少个、用时; 没能复制的文件个数用红字显示
  - 进度也显示在任务栏按钮上; 双击一行在资源管理器里显示这个文件; 关掉窗口不会停止任务, 在搜索窗口里对任务按 Enter 可以重新打开
  - 窗口在上次关掉时的位置打开, 大小一样, 关掉时是最大化的就最大化打开; 同时打开另一个任务的窗口时往右下错开一点
- **文件对话框面板可以收藏文件夹**: 面板搜索框右边的星形按钮打开收藏菜单; 有子文件夹的收藏会展开一层子文件夹 (最多 30 个; 网络共享、映射的网络驱动器和光盘上的不读, 菜单不会卡住); 子菜单第一项 (粗体) 是收藏本身, 点哪一项都会跳过去。可以从菜单里、在面板里右键点文件夹, 或者光标在面板里时按 `Ctrl+D`, 把对话框的文件夹加入收藏; 在 偏好设置 → 对话框面板 里编辑列表。面板的搜索也能找到收藏, 排在最前面
- **Windows 右键菜单可以直接从结果打开**: 按住 `Shift` 右键 (带扩展菜单项, 和资源管理器一样)、`Shift+→` (光标在末尾时)、`Shift+F10` 或菜单键。需要在 偏好设置 → 功能 里打开 "Windows 右键菜单"
- **`Ctrl+Shift+Enter` 以管理员身份运行选中的程序、快捷方式或脚本**, 和开始菜单、资源管理器一样 (Windows Terminal 这类商店里的桌面应用也可以); 其它结果和 `Enter` 一样
- 偏好设置 → 文件夹同步 新增 **"打开任务窗口时自动开始预览"** (默认关)
- 双击呼出可以只用一边的键: 左 / 右 Ctrl、左 / 右 Shift

#### 改进
- **一键更新改为在后台下载**: 下载时热键和搜索窗口照常响应; 进度窗口里点 取消 (或按 Esc) 可以停止, 程序不做任何改动; 最多等 5 分钟, 遇到网络或服务器错误会再试一次
- **设置更不容易丢**: 保存设置、剪贴板历史和文件索引时, 先确实写到磁盘再替换旧文件 (以前刚保存完就断电, 文件可能变成全是 0); `ALTRun.json` 读不出来时, 会问要不要用 `ALTRun.json.bak` 启动, 不再直接换成默认设置
- **意外错误不再弹出 AutoHotkey 的英文报错框**: 写进 `%Temp%\ALTRun.log` (包括文件、行号和调用栈, 调试日志关着也写), 并显示一条简短的提示说明在哪里; 出错的操作停止, ALTRun 继续运行
- **剪贴板历史默认只存在这台电脑上** (新安装的, `%LOCALAPPDATA%\ALTRun`): 便携版放在 OneDrive 或 U 盘里时, 复制过的文字不再跟着走
- **从剪贴板历史粘贴的那一条会留在剪贴板里**, 之后按 `Ctrl+V` 还能再粘贴, 和 Ditto、`Win+V` 一样 (#375)
- 搜索窗口: 搜索框右边的 ALTRun 图标打开菜单 (偏好设置、帮助、重建索引、检查更新、重新载入、退出); 状态栏只显示 `Enter` 和 `→`, 其它快捷键都在操作面板里
- 偏好设置里的文件夹同步只用来设置任务: 按钮合成一行, **同步...** 打开任务的窗口; 在搜索窗口里对同步任务按 Enter 也是打开窗口 (立即同步在 `→` 里), 任务运行中时按 Enter 显示它的窗口, 不再停止任务
- 有几个同步任务在运行时退出更快: 同时通知所有任务停止 (总共最多 2 秒, 以前每个最多 2 秒)
- 文件对话框面板和对话框一样宽, 最宽到屏幕的宽度 (以前最宽 1000 像素)
- 为上架 Microsoft Store 做好准备: 以商店版运行时由 Store 负责更新, 计划任务改用 `altrun` 命令启动; zip、Scoop、winget 版本没有变化

#### 修复
- 在 Total Commander 的 "同步目录" 窗口前按 Enter 退出或重新加载 ALTRun 后, 会弹出属性窗口: Enter 的松开在那个窗口恢复焦点之前送到, Windows 把这样的松开当成系统键送过去 (被当成 Alt+Enter)。现在 ALTRun 等 Enter 松开后才隐藏窗口, 通过远程桌面 (Chrome 远程桌面等) 操作时也一样 (远程桌面发来的按键从来不算物理按下)
- Windows 右键菜单里的 "复制文件地址" 没有复制任何内容
- 双击 Ctrl 或 Shift 呼出时, 先按左边再按右边的键也会呼出 (例如用左右两个 Shift 输入大写字母)
- 镜像预览把 robocopy 会保留的文件 (目标里被排除的文件) 算成要删除, 还要求 "同步并删除"
- 多线程 (默认) 时, 预览说要新建其实已经存在的文件夹
- 在有的 Windows 上, 同步任务的图标显示成打印机
- 拖动改变同步窗口大小时, 文字和按钮留下残影
- 在空搜索框里用 `Ctrl+Del` 删除最近使用的项目后, 要重新打开窗口才消失

## [2026.11.03]

### Summary

Folder Sync: keep folders in step with Windows' robocopy, with a Preferences page, an edit window and a preview that lists what a mirror would delete before anything is deleted; Delayed Start: start programs such as OneDrive a few minutes after signing in, so the desktop is ready sooner; the Windows context menu in the actions panel; hotkeys can tell left and right Alt / Ctrl / Shift / Win apart; ALTRun is now in winget. Idle CPU use dropped by about 94% and the built-in file index uses about 90% less memory; searching with Everything is faster; automatic switching in file dialogs works with Alt+Tab too.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- Installed with Scoop: `scoop update altrun`
- The settings file version is unchanged. The built-in file index cache becomes `Data\FileIndex.bin`: the old `FileIndex.json` is deleted and the index is rebuilt once in the background after the first start (searching works meanwhile). PT Tools: the mesh inputs are reset to their defaults once (the setting was renamed)

### New
- **Folder Sync** (Preferences → Folder Sync): keep a folder in step with another one, e.g. a server share and your OneDrive, with Windows' robocopy
  - Tasks with four modes: Mirror (the destination becomes an exact copy; files the source doesn't have are deleted), Update (copies new and newer files, deletes nothing), Copy all, Top folder only; excludes, retries, threads, which file information to copy, the log file and other robocopy options; the edit window shows the robocopy command as you type, with the log it runs with
  - Run, preview (changes nothing), stop and open the log from Preferences or the search window (type the task's name, or `sync ` for all tasks); the state of each task (running, keeping in sync, last run OK / failed) shows in both
  - Preview window: how many files would be copied and deleted, and each of them, deletions first. Before a mirror deletes anything this window asks, and nothing runs until you click "Run and Delete" (Enter and Esc only close it); when it opens in the background it flashes in the taskbar and a notification says it is waiting; a preview older than 5 minutes is done again
  - Safety: a mirror doesn't run when the source is missing or empty, when source and destination overlap, or into a drive, a share, the OneDrive folder or the user folder; source and destination must be full paths; a mirror can't keep in sync (robocopy's later rounds would delete without these checks)
  - Logs in Unicode (Chinese names read correctly), in `%TEMP%\ALTRun\SyncLogs` (not in Data, which may be in OneDrive), deleted after 30 days
- **Delayed Start** (Preferences → Delayed Start): start programs a while after signing in to Windows, e.g. OneDrive after 5 minutes, so the desktop is usable sooner. Each item is a Task Scheduler task (folder `ALTRun\<user name>`) that Windows starts with your normal rights, even when ALTRun isn't running. "Startup Apps..." lists the programs that start at sign-in (as in Task Manager), fills in the item and turns off the program's own startup the way Task Manager does (nothing is deleted; removing the item asks whether to turn it back on)
- **Windows context menu in the actions panel** (off by default, Preferences → Features): files, folders, apps and custom commands pointing to them, and several marked files in one folder, get Explorer's context menu, including 7-Zip, Git, antivirus and "Send to"; `Shift+Enter` shows the extended items too
- **Hotkeys can tell left and right Ctrl / Alt / Shift / Win apart** (#303, Preferences → General): e.g. `LAlt+Space` works only with the left Alt, leaving the right Alt + Space to another program; the conflict check tells sides apart as well
- **Matching for files in normal search** ([discussion #308](https://github.com/zhugecaomao/ALTRun/discussions/308), Preferences → File Search → "Match"): "Start of name or word" (default) or "Anywhere in the name" (e.g. `udge` finds `2026-Budget.xlsx`)
- **Keep the last search for N minutes** (Preferences → Search Window, default 5): after that the window opens with an empty search box; typing or `Backspace` on the kept search starts a new normal search, also when it was a file search
- **`Backspace` goes up a level** when browsing folders (`C:\Projects\Reports\` → `C:\Projects\`), together with `Tab` to go in
- **Hints for keywords typed halfway**: `scr`, `fol`, `rec`, `sni`, `cli`, `bm` and so on show the keyword at the end of the list; `Enter`, `Tab` or a double-click completes it to `script `, `folder ` etc.
- **ALTRun is in winget**: `winget install zhugecaomao.ALTRun`
- New Wiki page "PT Tools" (inputs, methods, defaults and results); `F1` in PT Tools and SPF2M opens it

### Improvements
- **Idle CPU use is down by about 94%** (#290): waiting timers use Windows timers (they no longer wake AutoHotkey every 10 ms), and the file dialog panel (Quick Switch) follows window events instead of checking every 250 ms. Benchmark against 2026.10.26: about 24 instead of 389 million CPU cycles per idle minute
- **The built-in file index (used without Everything) uses about 90% less memory and is faster** (#290): 30,000 files take about 4.7 MB instead of 35 MB; the cache is a binary `Data\FileIndex.bin` (64,000 files read and written in milliseconds); searches with many matches (12,800: 37 → 4.6 ms) and pinyin initials are faster; less memory while scanning
- **Searching with Everything is faster**: replies are handled as soon as they arrive (each query used to wait at least 16–31 ms), one query fewer when the first isn't cut off, at most 0.5 s instead of 2 s when Everything is busy; Everything 1.5 alpha (the "1.5a" instance) is found; tested against real Everything 1.4 and 1.5 on Windows
- **The file dialog panel** appears as soon as the dialog's file list does, follows the dialog while you drag or resize it, and disappears at once when you switch away
- Window switching lists every window of a program (e.g. three Word documents) instead of one per program
- Preferences → General → "File manager" accepts environment variables (e.g. `%OneDrive%\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S`), and so do paths in custom commands; file managers with "explorer" in their name (Explorer++, XYplorer) are no longer taken for Windows Explorer
- Store desktop apps such as Windows Terminal get "Run as administrator" in the actions panel, as in the Start menu (thanks to @liyangdal, #342)
- "Launch ALTRun at login" shows the real state when the startup was turned off in Task Manager; ticking it again turns it back on there too
- An error in a custom theme file or in `ALTRun.json` says which file and which line (the settings file message is in your language now)
- The actions panel and its menus are narrower: long Total Commander target paths are shortened to the drive and the last folder (`Q:\…\13. Reports`)
- PT Tools: the inputs are dropdowns with common values (spans, spacing, areas, meshes, safety factors) that also take typed values; only the inputs are saved and results are worked out when the window opens; narrower windows, even margins and shorter, sentence case labels in PT Tools and SPF2M
- The debug log records more for troubleshooting (why ALTRun quit, keys held at the time, the foreground window, a few failures that used to be silent; never typed text or window titles); built with AutoHotkey v2.0.31

### Fixes
- Automatic switching in Open / Save dialogs didn't jump when you came from Total Commander with Alt+Tab (clicking the title bar or the taskbar worked); in "Save As" with Alt held, the dialog could save. The path is now only confirmed when the file name box really holds it
- Opening the actions panel for a file on an offline server or network drive waited for the network to time out
- The Windows context menu showed an empty menu when it couldn't be built; it now says the item has no context menu
- After quitting ALTRun with Enter in front of Total Commander's "Synchronize directories" window, a file properties window sometimes opened (ALTRun quit before Enter was released)
- Hotkeys that tell left and right apart didn't bring the search window to the front while the Start menu or Windows search was open
- Pressing the hotkey right after the search window lost focus could hide it again at once
- Closing the search window's menu (right-click or ☰) by clicking another window left the search window open
- The hint row shown for a keyword alone (`script`, `recent`, `folder`, `doc`...) did nothing on `Enter` or a double-click, and `Tab` filled in its title
- After a multi-line snippet with `{cursor}` was expanded, the cursor ended up in the wrong place (one character too far per line break)
- Closing Preferences while the file index was being rebuilt could show "Invalid window handle" (#290)

---

### 中文说明

文件夹同步: 用 Windows 自带的 robocopy 让文件夹保持同步, 有偏好设置页、编辑窗口和预览, 镜像删除任何东西之前先列出要删除的文件; 延迟启动: 登录几分钟后再启动 OneDrive 这类程序, 桌面更快可用; 操作面板里的 Windows 右键菜单; 热键可以区分左右的 Alt / Ctrl / Shift / Win; ALTRun 已收录到 winget。空闲时的 CPU 占用降低约 94%, 内置文件索引的内存减少约 90%; 用 Everything 搜索更快; 文件对话框的自动跳转用 Alt+Tab 切过去也能跳。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 用 Scoop 安装的: `scoop update altrun`
- 设置文件的版本不变。内置文件索引的缓存改为 `Data\FileIndex.bin`: 旧的 `FileIndex.json` 会删除, 第一次启动后在后台重建一次 (期间照常可以搜索)。PT Tools: 网片的输入值恢复一次默认值 (设置项改了名字)

#### 新增
- **文件夹同步** (偏好设置 → 文件夹同步): 用 Windows 自带的 robocopy 让一个文件夹和另一个保持一致, 例如服务器共享和你的 OneDrive
  - 任务有四种模式: 镜像 (目标和源完全一致, 源里没有的文件会被删除)、更新 (复制新的和更新过的文件, 不删除)、全部复制、只复制顶层; 可以设置排除项、重试、线程、复制哪些文件信息、日志文件和其他 robocopy 参数; 编辑窗口随输入显示 robocopy 命令, 包括运行时用的日志
  - 在偏好设置或搜索窗口里运行、预览 (不做任何改动)、停止、打开日志 (输入任务名, 或 `sync ` 列出所有任务); 两处都显示每个任务的状态 (运行中、持续同步中、上次成功 / 失败)
  - 预览窗口: 会复制和删除多少个文件, 以及每一项, 删除的排在前面。镜像删除任何东西之前, 用这个窗口确认, 点 "运行并删除" 才运行 (Enter 和 Esc 只关闭窗口); 在后台打开时在任务栏里闪烁, 并有通知说它在等待确认; 预览超过 5 分钟会重新预览
  - 安全措施: 源找不到或是空的、源和目标重叠、镜像到盘符、共享、OneDrive 文件夹或用户文件夹的根目录时不运行; 源和目标必须是完整路径; 镜像不能持续同步 (robocopy 之后每一轮的删除没有这些检查)
  - 日志用 Unicode (中文文件名显示正常), 放在 `%TEMP%\ALTRun\SyncLogs` (不放 Data, Data 可能在 OneDrive 里), 30 天后自动删除
- **延迟启动** (偏好设置 → 延迟启动): 登录 Windows 一段时间后再启动程序, 例如 5 分钟后启动 OneDrive, 让桌面更快可用。每一项是任务计划程序里的一个任务 (文件夹 `ALTRun\<用户名>`), 由 Windows 用你的普通权限启动, ALTRun 没有运行也会启动。"启动项..." 列出登录时启动的程序 (和任务管理器一样), 选一个就填好这一项, 并像任务管理器那样关掉它自己的启动 (不删除任何东西; 删除这一项时会问要不要恢复)
- **操作面板里的 Windows 右键菜单** (默认关闭, 偏好设置 → 功能): 文件、文件夹、指向文件或文件夹的应用和自定义命令, 以及同一个文件夹里的多个标记文件, 可以打开资源管理器的右键菜单, 包括 7-Zip、Git、杀毒软件和 "发送到"; 用 `Shift+Enter` 还会显示扩展菜单项
- **热键可以区分左右的 Ctrl / Alt / Shift / Win** (#303, 偏好设置 → 通用): 例如 `LAlt+Space` 只有左 Alt 能触发, 右 Alt + 空格留给别的软件; 热键冲突检查也区分左右
- **普通搜索里文件的匹配方式** ([讨论 #308](https://github.com/zhugecaomao/ALTRun/discussions/308), 偏好设置 → 文件搜索 → "匹配方式"): "文件名或词的开头" (默认) 或 "文件名包含" (例如 `udge` 也能找到 `2026-Budget.xlsx`)
- **上一次的搜索保留 N 分钟** (偏好设置 → 搜索窗口, 默认 5): 超过这个时间再呼出窗口, 搜索框是空的; 在保留的搜索上直接输入或按 `Backspace` 开始新的普通搜索, 上一次是文件搜索时也一样
- 浏览文件夹时按 **`Backspace` 返回上一级** (`C:\Projects\Reports\` → `C:\Projects\`), 和 `Tab` 进入配合使用
- **关键字输到一半时的提示**: `scr`、`fol`、`rec`、`sni`、`cli`、`bm` 等在列表最后显示关键字提示, 按 `Enter`、`Tab` 或双击补全成 `script `、`folder ` 等
- **ALTRun 已收录到 winget**: `winget install zhugecaomao.ALTRun`
- Wiki 新页面 "PT 工具箱" (输入、算法、默认值和结果); PT Tools 和 SPF2M 窗口里按 `F1` 打开它

#### 改进
- **空闲时的 CPU 占用降低约 94%** (#290): 一直在等的计时器改用 Windows 计时器 (不再让 AutoHotkey 每 10 ms 醒来一次), 文件对话框面板 (Quick Switch) 改由窗口事件驱动, 不再每 250 ms 检查一次。和 2026.10.26 的性能对比: 空闲时每分钟约 2400 万个 CPU 周期, 以前约 3.89 亿
- **内置文件索引 (没有 Everything 时用) 的内存减少约 90%, 速度更快** (#290): 3 万个文件约 4.7 MB, 以前约 35 MB; 缓存改为二进制的 `Data\FileIndex.bin` (6.4 万个文件读写只要几毫秒); 匹配很多的搜索 (1.28 万个匹配: 37 → 4.6 ms) 和拼音首字母搜索更快; 扫描时占用的内存也更少
- **用 Everything 搜索更快**: 回复一到就处理 (以前每次查询至少等 16–31 ms); 第一次查询没有被截断时少查一次; Everything 忙的时候最多等 0.5 秒, 以前是 2 秒; 能找到 Everything 1.5 alpha ("1.5a" 实例); 在 Windows 上用真实的 Everything 1.4 和 1.5 自动测试
- **文件对话框面板**: 对话框的文件列表一出来就出现, 拖动或调整对话框大小时跟着移动, 切走时马上消失
- 窗口切换列出一个程序的每个窗口 (例如 3 个 Word 文档), 以前每个程序只有一个结果
- 偏好设置 → 通用 → "文件管理器" 可以用环境变量 (例如 `%OneDrive%\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S`), 自定义命令的路径也可以; 名字里带 explorer 的文件管理器 (Explorer++、XYplorer) 不再被当成资源管理器
- Windows Terminal 这类应用商店安装的桌面程序, 在操作面板里有 "以管理员身份运行", 和开始菜单一样 (感谢 @liyangdal, #342)
- "开机自动启动" 在任务管理器里被禁用后, 偏好设置显示真实状态; 重新勾选时也会在任务管理器里启用
- 自定义主题文件或 `ALTRun.json` 格式有错误时, 提示是哪个文件、第几行 (设置文件的提示现在也用你的界面语言)
- 操作面板和它的菜单变窄: Total Commander 的目标路径太长时只显示盘符和最后一级文件夹 (`Q:\…\13. 报告`)
- PT Tools: 输入框改成下拉组合框, 可以从常用值里选 (跨度、间距、面积、网片、安全系数), 也可以自己输入; 只保存输入值, 打开窗口时重新计算结果; PT Tools 和 SPF2M 窗口变窄, 边距一致, 标签更短, 句首大写
- 调试日志多记录一些信息方便排查 (退出的原因、当时按着的键、前台窗口、几处以前没有记录的失败; 不记录输入的文字和窗口标题); 正式构建改用 AutoHotkey v2.0.31

#### 修复
- 从 Total Commander 用 Alt+Tab 切到打开 / 保存对话框时没有自动跳转 (点标题栏、点任务栏正常); 按着 Alt 时 "另存为" 对话框可能直接保存。现在只有文件名框里确实是这个文件夹时才确认
- 文件在离线的服务器或网络盘上时, 打开操作面板要等网络超时
- Windows 右键菜单生成失败时弹出空白菜单; 现在提示这一项没有右键菜单
- 在 Total Commander 的 "同步目录" 窗口前用 Enter 退出 ALTRun 后, 有时会弹出文件属性窗口 (ALTRun 在 Enter 松开之前就退出了)
- 开始菜单或 Windows 搜索开着时, 区分左右的热键不能把搜索窗口带到前面
- 搜索窗口刚失去焦点就按热键, 窗口可能马上又被隐藏
- 点别的窗口关掉搜索窗口的菜单 (右键或 ☰) 后, 搜索窗口不再隐藏
- 只输入关键字 (`script`、`recent`、`folder`、`doc`...) 时的提示行, 按 `Enter` 或双击没有反应, 按 `Tab` 填进去的是提示的标题
- 多行片段里有 `{cursor}` 时, 展开后光标停错位置 (每个换行多退一格)
- 重建文件索引时关闭偏好设置, 可能报错 "Invalid window handle" (#290)

## [2026.10.26]

### Summary

Search recently opened files (`recent`) and scripts only (`script`); pinyin initials now cover every Chinese character, including rare and Traditional ones; Quick Switch supports Directory Opus and the old "Browse for Folder" dialog, all with one hotkey, `Ctrl+G`; `Tab` can select the next result; Preferences has a new Keyboard page, and long lists became a one-line summary with "Edit..."; the status bar shows more actions; fixed typed text sometimes disappearing all at once. The settings file is upgraded to version 6.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- The settings file is upgraded to version 6: the first start of the new version backs up ALTRun.json as `ALTRun.v5.backup.json` and shows a "Settings upgraded" notice once. After upgrading, don't open the same settings file with an older version (it can't read the new list format); to go back to an older version, first rename the backup to ALTRun.json
  - Window lists are stored as arrays instead of one comma-separated line, so window titles with commas work too; the Quick Switch and Date Stamp hotkeys are renamed to `Hotkey`; the unused `ExplorerHotkey`, `AppendHotkey` and the applications' `RefreshMinutes` are removed (#176)
  - The built-in file index exclusions, if still the old default, become the new default (also skipping cache folders such as `.svn`, `.venv`, `.idea`) and the index is rescanned once; exclusions you changed are left alone
  - The removed compact themes (DarkCompact etc.) are rewritten as the matching theme with "Normal" density; nothing changes on screen
- Quick Switch uses a single hotkey, `Ctrl+G` (Total Commander, Directory Opus or Explorer): `Ctrl+E`, which jumped to Explorer, is no longer used and goes back to "focus the search box" in Explorer and file dialogs
- Date Stamp's two hotkeys are merged into one; if you had set a different key for "append to the end", set it in Preferences → Date Stamp → "Hotkey"
- The Wiki is now in English by default: English pages lost the `en-` prefix (e.g. `Usage`), Chinese pages have a `-zh` suffix (e.g. `Usage-zh`); old `en-` links still redirect for now

### New
- **Search recently opened files**: type `recent report` to search the files and folders recently opened in any program (Windows "Recent items"), newest first, local and network alike; `recent ` alone lists the newest. No Everything or built-in index needed; the results are the original files, so open, reveal, copy path and the other actions work on them; network files are not accessed, so a slow or disconnected network doesn't stall the search. Change the keyword in Preferences → File Search → "Recent keywords"; it works in file search mode too (AutoHotkey forum feedback)
- **Script keyword**: `script backup` searches scripts only, `script ` lists all scripts (like `snip` for snippets and `clip` for the clipboard); `script` alone shows a hint "Find scripts by name" below the other results. Change the keyword in Preferences → Scripts → "Search keyword"; the `?` cheat sheet lists it too (suggested on the appinn forum)
- **`Tab` selects the next result** (#238): with Preferences → Keyboard → "Tab key" set to "Select next result", `Tab` / `Shift+Tab` select the next / previous result (wrapping around after the last), and completion moves to `Ctrl+Tab`; completion stays the default. The usage tips and `?` cheat sheet follow the setting
- **Quick Switch supports Directory Opus**: the folder panel lists the current tab of every Opus window (and the other side in dual mode), and `Ctrl+G` and automatic switching jump to Opus folders too. Read with Opus's own `dopusrt /info`, not through the clipboard, and only while Opus is running; the panel shows the other folders first and adds the Opus ones a moment later
- **Quick Switch supports the old "Browse for Folder" dialog** (just a folder tree, still used by many programs to pick a folder): the folder panel attaches below as usual; click a folder (or press `Ctrl+G`) and the tree expands to it and selects it, and you still click OK yourself, as in Listary. Preferences → Quick Switch → Works in → "Browse for Folder dialogs (folder tree only)", on by default
- **New Keyboard page in Preferences**: input method options (Caps Lock, the caps lock notice, also in windows running as administrator, switch to English when shown, switch back after hiding) and search box keys (Space runs the selection, Tab key, search history size) in one place; the Search Window page is no longer crowded, and the Custom Hotkeys page has only the hotkey list, which is taller

### Improvements
- **Long lists in Preferences became a one-line summary with "Edit..."** (#244): File Search → File types; Applications → Folders, Hidden apps; Features → Hidden commands; Search Sources → Folders; Clipboard → Never record from; Snippets → Don't expand in; Quick Switch → Other dialogs, Never in, No auto jump in; Date Stamp → both "Works in" lists. "Edit..." opens a large window (one item per line, long lines not wrapped, a detailed description on top); the space saved on the pages goes to more detailed descriptions
- **The status bar shows more actions**, e.g. for a folder: "Open ↵ | Reveal Ctrl ↵ | Edit F3 | Actions →". `Ctrl+Enter` depends on the result type (reveal / paste / copy) and is hidden when it does the same as `Enter`; `F3` appears only for results that can be edited. The search window is at least 450 pixels wide so the status bar fits; usage tips in the empty search box end with "…" when they don't fit
- Preferences layout: the default option of every dropdown is marked "(default)", and dropdowns widen when an option doesn't fit; the "Tab key" options are renamed "Autocomplete" / "Select next result"; Appearance → "Visible results" is a 1–9 dropdown (typing 25 used to silently become 9); the label column on the Keyboard, Calculator and Quick Switch pages is as wide as on Date Stamp; short boxes are aligned in two columns and long ones (paths, lists, dropdowns with long options) reach the right edge, e.g. the four short boxes on Snippets and Clipboard → "Save in"; the Quick Switch hotkey description is clearer
- Quick Switch: for dialogs added under "Other dialogs" whose file name box can't be read (dialogs drawn by Java, GTK, Qt6 and other programs), it no longer presses `Alt+D` first but types the path into the file name box and presses Enter (in those dialogs `Alt+D` may press some button); system dialogs are unchanged
- The "Recent folders" of the Quick Switch menu and the recent files search share one reader that remembers shortcuts it has read: opening the menu a second time takes about 5 ms instead of about 30 ms
- The usage tips and `?` cheat sheet are easier to follow: the most used first, written as "keyword + name" (e.g. `folder + name`), each saying what it does; a new tip for Quick Switch
- The default custom hotkey examples are three representative ones (new installations only): `Ctrl+Alt+Win+V` pastes as plain text anywhere, `Ctrl+Alt+T` opens a terminal in the current Explorer folder, `Ctrl+R` rebuilds the index in the search window; no default mouse hotkeys, so new installations no longer install a mouse hook
- When checking for or installing an update fails, the message is in plain words (e.g. GitHub limited the number of queries, no network, the download failed verification), with the original error on the last line; when the show hotkey can't be registered, the message is in all four languages and says it may be taken by another program and where to change it
- Privacy and security: update checks only use this repository's download and release page addresses; the debug log no longer records any typed text (only the number of characters); the privacy notes (SECURITY.md) are updated to match
- More details in the debug log for troubleshooting: why the window was hidden, the window being shown again while open, the search box suddenly becoming empty; failures of a few key operations (parsing the settings file, the backup before an upgrade, restoring files after a failed one-click update, saving the index on exit) are logged instead of silently ignored
- Wiki: English by default, Chinese pages with a `-zh` suffix; help (`F1`, `?`) opens the Chinese pages in the Chinese UI and the English pages otherwise; "Custom Commands and Snippets" is split into Custom Commands and Snippets, and the Snippets page explains "Don't expand in"; new window switching and "Send to" screenshots in the README, on the website and in the Wiki
- The README credits include the pypinyin copyright notice
- Code cleanup (no change in features or appearance): the search window and Preferences are each split into several files; core modules no longer call the UI and extensions directly (a test checks the layers); comma-separated lists are handled in one place; code comments are all in English

### Fixes
- Typed text sometimes disappeared all at once while typing in the search box: ALTRun.exe had been started again by another program (or a shortcut), and showing the search window always cleared it. Now showing the window while it is already open only brings it to the front, keeping the text, results and cursor position (appinn forum feedback)
- Pinyin initials cover every Chinese character (#257): only the 3,755 common characters used to have initials, so names with less common, rare or Traditional characters (e.g. 麋, 昊, 鑫, 喆, 記) couldn't be found by pinyin initials. A table shipped with ALTRun now covers more than 27,000 characters, Simplified and Traditional, and the lookup is about 4 times faster
- While ALTRun itself showed a system dialog (e.g. "Choose file" while editing a command), `Enter`, `Esc`, `↑` `↓` and `Tab` didn't work in the search window
- ALTRun read the clipboard right after it changed, making programs such as screenshot tools fail when they opened the clipboard again right after writing it; it now waits about 0.15 s (AutoHotkey forum feedback)
- File search with Everything: typing only Everything syntax (e.g. `d:`, `folder:`) showed the error "Parameter #2 of InStr is invalid" (AutoHotkey forum feedback)
- Programs whose main window is itself a dialog, such as "System Information" (msinfo32), were treated as Open / Save dialogs, triggering Quick Switch and the folder panel (AutoHotkey forum feedback)
- The custom hotkey "Open terminal in the current folder" opened the window from before ALTRun was last shown, not the Explorer folder where the hotkey was pressed
- Preferences → Keyboard: changing "Caps Lock" made the shield icon of "Also in windows running as administrator" disappear
- Dialog Folder Panel: an empty list showed a horizontal scroll bar
- When a notice after an action (e.g. "Copied") was closed or replaced while fading in, the error "Parameter #1 of SetTimer requires an Object" could appear

---

### 中文说明

搜索最近打开的文件 (`recent`)、只搜脚本 (`script`); 拼音首字母认得全部汉字, 包括生僻字和繁体字; 对话框快速跳转支持 Directory Opus 和旧式的 "浏览文件夹" 对话框, 只用一个热键 `Ctrl+G`; `Tab` 可以选下一个结果; 偏好设置新增 "键盘" 页, 长的列表改成 "一行摘要 + 编辑..."; 状态栏显示更多操作; 修复了打字时输入的文字偶尔一下子全没了的问题。设置文件升级到版本 6。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 设置文件升级到版本 6: 第一次启动新版本时把原来的 ALTRun.json 备份成 `ALTRun.v5.backup.json`, 并提示一次 "设置已升级"。升级后不要再用旧版本打开同一个设置文件 (旧版本读不了新的列表格式); 要退回旧版本时, 先把备份文件改回 ALTRun.json
  - 窗口列表从逗号分隔的一行改成数组, 窗口标题里带逗号的也能写了; 对话框快速跳转和一键加日期的热键改名为 `Hotkey`; 删掉不再使用的 `ExplorerHotkey`、`AppendHotkey` 和应用程序的 `RefreshMinutes` (#176)
  - 内置文件索引的排除规则还是旧默认值的, 换成新默认值 (多跳过 `.svn`、`.venv`、`.idea` 等缓存文件夹) 并重新扫描一次; 改过的不动
  - 已经去掉的紧凑主题 (DarkCompact 等) 改写成对应的主题加 "常规" 密度, 外观不变
- 对话框快速跳转只用一个热键 `Ctrl+G` (Total Commander、Directory Opus 或资源管理器): 原来跳到资源管理器的 `Ctrl+E` 不再使用, 还给资源管理器和文件对话框原来的 "定位到搜索框"
- 一键加日期的两个热键合成一个; 以前给 "加到行尾" 设了别的键的, 请在 偏好设置 → 一键加日期 → "热键" 里重新设
- Wiki 改成英文为默认: 英文页面去掉 `en-` 前缀 (例如 `Usage`), 中文页面加上 `-zh` 后缀 (例如 `Usage-zh`); 旧的 `en-` 链接暂时还能跳转

#### 新增
- **搜索最近打开的文件**: 输入 `recent 报告` 搜最近在任何程序里打开过的文件和文件夹 (Windows 的 "最近使用的项目"), 最新的在前, 本地和网络上的都有; 只输入 `recent ` 列出最新的。不需要 Everything, 也不用内置索引; 结果是原文件本身, 打开、定位、复制路径等操作都针对原文件; 网络上的文件不去访问网络, 网络慢或断开时也不会卡住。关键字在 偏好设置 → 文件搜索 → "最近文件关键字" 修改, 文件搜索模式里也可以用 (AutoHotkey 论坛反馈)
- **脚本关键字**: 输入 `script 备份` 只搜脚本, 只输入 `script ` 列出全部脚本 (和片段的 `snip`、剪贴板的 `clip` 一样); 只输入 `script` 时在其它结果下面提示 "按名称查找脚本"。关键字在 偏好设置 → 脚本 → "搜索关键字" 修改, `?` 速查表里也列出 (appinn 论坛建议)
- **`Tab` 选下一个结果** (#238): 偏好设置 → 键盘 → "Tab 键" 选 "选择下一个结果" 后, `Tab` / `Shift+Tab` 选下一个 / 上一个结果 (最后一个之后回到第一个), 自动补全改用 `Ctrl+Tab`; 默认仍是自动补全。使用提示和 `?` 速查表跟着设置显示
- **对话框快速跳转支持 Directory Opus**: 文件夹面板列出每个 Opus 窗口当前的标签页 (双栏时也列出另一侧), `Ctrl+G` 和自动跳转也能跳到 Opus 的文件夹。用 Opus 自带的 `dopusrt /info` 读取, 不经过剪贴板, 只在开着 Opus 时运行; 面板先显示其它文件夹, Opus 的稍后补上
- **对话框快速跳转支持旧式的 "浏览文件夹" 对话框** (只有文件夹树, 很多程序选择目录时还在用): 文件夹面板照常贴在下面, 点一下文件夹 (或按 `Ctrl+G`), 左边的文件夹树就展开并选中它, 确定还是由自己点, 和 Listary 一样。偏好设置 → 对话框快速跳转 → 生效的窗口 → "浏览文件夹对话框", 默认打开
- **偏好设置新增 "键盘" 页**: 输入法 (CapsLock 键、大写锁定的提示、在管理员窗口里也生效、呼出时切换到英文、隐藏后切回原来的输入法) 和搜索框按键 (按空格执行选中项、Tab 键、搜索历史条数) 集中在这里; "搜索窗口" 页不再拥挤, "自定义热键" 页只有热键列表, 列表更高

#### 改进
- **偏好设置里的长列表改成 "一行摘要 + 编辑..."** (#244): 文件搜索 → 文件类型; 应用 → 文件夹、已删除的应用; 功能 → 已删除的命令; 搜索来源 → 文件夹; 剪贴板 → 不记录的程序; 文字片段 → 不展开的窗口; 对话框快速跳转 → 其它对话框、不生效的窗口、不自动跳转的对话框; 一键加日期 → 两个 "生效的窗口"。点 "编辑..." 在单独的大窗口里修改 (每行一项, 长的行不折行, 上面有详细说明); 页面省出的空间用来把说明写得更详细
- **状态栏显示更多操作**, 例如文件夹: "打开 ↵ | 定位 Ctrl ↵ | 编辑 F3 | 操作 →"。`Ctrl+Enter` 按结果类型显示 (定位 / 粘贴 / 复制), 和 `Enter` 一样时不显示; 能编辑的结果才显示 `F3`。搜索窗口最窄改为 450 像素, 保证状态栏放得下; 空搜索框里的使用提示放不下时末尾显示 "…"
- 偏好设置的排版: 所有下拉框的默认选项标上 "(默认)", 选项放不下时下拉框自动加宽; "Tab 键" 的选项改名为 "自动补全" / "选择下一个结果"; 外观 → "显示结果行数" 改成 1 ~ 9 的下拉框 (以前填 25 会悄悄变成 9); 键盘、计算器、对话框快速跳转三页的标签列和一键加日期页一样宽; 短的输入框按两列对齐, 长的 (路径、列表、选项文字长的下拉框) 伸到页面右边, 例如 文字片段 页的四个短框、剪贴板 → "保存位置"; 对话框快速跳转热键的说明写得更清楚
- 对话框快速跳转: 加在 "其它对话框" 里、读不到文件名框的对话框 (Java、GTK、Qt6 等程序自己画的对话框), 跳转时不再先按 `Alt+D`, 直接把路径输入到文件名框再按回车 (在这些对话框里 `Alt+D` 可能按到某个按钮); 系统对话框不受影响
- 对话框跳转菜单里的 "最近的文件夹" 和最近文件搜索共用同一份读取, 读过的快捷方式记住: 第二次打开菜单从约 30 ms 降到约 5 ms
- 使用提示和 `?` 速查表更容易看懂: 最常用的排在前面, 写法统一成 "关键字 + 名称" (例如 `folder + 名称`), 每条写清做什么; 新增一条对话框快速跳转的提示
- 自定义热键的默认示例换成三个有代表性的 (只对新安装生效): `Ctrl+Alt+Win+V` 在任何地方粘贴为纯文本、`Ctrl+Alt+T` 在资源管理器的当前文件夹打开终端、`Ctrl+R` 在搜索窗口里重建索引; 默认没有鼠标热键, 新安装不再装鼠标钩子
- 检查更新、安装更新失败时, 提示改成看得懂的话 (例如 GitHub 限制了查询次数、连不上网络、下载校验不通过), 原始错误放在最后一行; 呼出热键注册不了时的提示改成四种语言, 并说明可能被别的程序占用、去哪里换
- 隐私和安全: 检查更新只使用本仓库的下载地址和发布页面地址; 调试日志不再记录任何输入的文字 (只记字数); 隐私说明 (SECURITY.md) 相应更新
- 调试日志多记几处, 方便查问题: 窗口隐藏的原因、窗口开着时又被呼出、搜索框突然变空; 几处关键操作失败 (设置文件解析失败、升级前的备份、一键更新失败后还原文件、退出时保存索引) 也写进日志, 不再悄悄忽略
- Wiki: 英文为默认, 中文页面加 `-zh` 后缀; 中文界面的帮助 (`F1`、`?`) 打开中文页, 其它语言打开英文页; "自定义命令与片段" 拆成 自定义命令 和 文字片段 两页, 文字片段页补上 "不展开的窗口" 的说明; README、官网和 Wiki 新增窗口切换和 "发送到" 的截图
- README 的致谢补上 pypinyin 的版权声明
- 代码整理 (功能和外观不变): 搜索窗口和偏好设置各拆成几个文件; 核心模块不再直接调用界面和扩展功能 (有测试检查分层); 逗号分隔列表统一处理; 代码注释统一用英文

#### 修复
- 正在搜索框里打字时, 输入的文字有时一下子全没了: 这时 ALTRun.exe 被别的程序 (或快捷方式) 又启动了一次, 而打开搜索窗口时总是清空搜索框。现在窗口已经开着时再次呼出, 只把窗口切到前面, 输入的文字、结果和光标位置都保留 (appinn 论坛反馈)
- 拼音首字母支持全部汉字 (#257): 以前只认 3755 个常用字, 二级字、生僻字和繁体字 (例如 麋、昊、鑫、喆、記) 没有首字母, 名字里有这些字的用拼音首字母搜不到。现在用随程序发布的首字母表 (2 万 7 千多个字, 简体和繁体都有), 查表也比原来快约 4 倍
- ALTRun 自己打开着系统对话框时 (例如编辑命令时点了 "选择文件"), 呼出的搜索窗口里 `Enter`、`Esc`、`↑` `↓`、`Tab` 不起作用
- ALTRun 在剪贴板变化后马上去读, 会让截图工具等写完剪贴板马上又打开它的程序失败; 现在等约 0.15 秒再读 (AutoHotkey 论坛反馈)
- 文件搜索 (用 Everything 时) 只输入 Everything 的语法 (例如 `d:`、`folder:`) 时报错 "Parameter #2 of InStr is invalid" (AutoHotkey 论坛反馈)
- "系统信息" (msinfo32) 等本身是对话框的程序窗口被当成打开 / 保存对话框, 触发对话框快速跳转和文件夹面板 (AutoHotkey 论坛反馈)
- 用自定义热键执行 "在当前文件夹打开终端" 时, 打开的是上次呼出 ALTRun 之前的窗口, 而不是按热键时所在的资源管理器文件夹
- 偏好设置 → 键盘: 改 "CapsLock 键" 时, "在管理员窗口里也生效" 前面的盾牌图标会消失
- 对话框文件夹面板: 列表是空的时候下面多出一条横向滚动条
- 操作后的小提示 (例如 "已复制") 淡入时又被关掉或换成新的提示, 偶尔弹出 "Parameter #1 of SetTimer requires an Object" 的错误

## [2026.10.20]

### Summary

New apps and files show up in search a few seconds after they appear, and background re-indexing no longer competes with your typing; find files by pinyin initials even without Everything; every theme now comes in Comfortable / Normal / Compact density, plus 5 new themes; keywords can have alternatives (e.g. `g, ㅎ`); type `g ` to search the text on the clipboard; import and export snippets from Excel / CSV; open files for editing; the Wiki is reorganized with one page per feature.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- The settings file format has not changed. New options are added at startup, and upgrades keep the way things were:
  - `Appearance.Density`: upgrades keep the previous size, "Comfortable"; new installations default to "Normal" (a little smaller)
  - `Features.LargeType` (Large Type, `Ctrl+L`): stays on after upgrading; off by default for new installations
  - Built-in web search engines whose URL is still the old default switch to `{query|clipboard}` (see "New" below); engines whose URL you changed and engines you added are left alone
- **If you use "Dark Compact", "Light Compact" or "Midnight Compact"**: these three themes are gone, replaced by a density setting that works with every theme. After upgrading they show as "the matching theme + Normal", the same size as before; open Preferences → Appearance, where this is already selected, and click OK to save
- **If you use "Dark Modern" or "Light Modern"**: they are now the same size as the other themes (they used to be a size smaller). To keep them that small: Preferences → Appearance → "Density" → "Compact"
- Preferences → Applications no longer has "Refresh every" (folder watching makes it unnecessary); `Features.Applications.RefreshMinutes` in the settings file is no longer read

### New
- **New apps show up in seconds** (#189): the Applications folders are watched (by default the desktop, public desktop, Start menu and public Start menu, including subfolders); when a shortcut is added, deleted or renamed, the index is rebuilt in the background after 5 quiet seconds (at most once a minute), with no notification. It uses Windows folder change notifications and costs almost nothing while idle; the cache is also rebuilt in the background when it is older than an hour (for apps installed while ALTRun was not running)
- **The built-in file index watches folders too** (#189, used when Everything is not running): when files or folders are added, deleted or renamed in the indexed folders, they are rescanned in the background after 5 quiet seconds (at most once every 5 minutes). Edits to file contents, browser download temp files, Office lock files, and anything deeper than the scan depth or excluded do not count. The refresh interval remains as a fallback
- **Pinyin initials for file names without Everything** (#180): `cs` finds "测试.bat", `zjsm` finds "证件扫描文件.zip"; the matching characters are highlighted, ranked a little below direct name matches. Initials are computed in the background in batches after the index loads (about 0.25 s for 10,000 Chinese file names), so startup is not slowed down
- **Chinese file names that Everything finds by pinyin are ranked by how well they match** (#180; Everything 1.5 beta with the `pinyin` option, or 1.4 with IbEverythingExt), instead of coming after direct matches
- **Density**: Preferences → Appearance → Size → "Density": Comfortable / Normal / Compact, for every theme including custom ones. Comfortable is the theme's own size (row height 54, 32 px icons), Normal matches the old Dark Compact (row height 48, 28 px icons), Compact is one step smaller (row height 42, 24 px icons)
- **5 new themes**: Lavender and Rose (light), Forest and Sunset (dark), High Contrast (white on black with a yellow selection, clearer for low vision or bright light). 22 built-in themes in total
- **Several keywords**: the keyword of a web search, custom command or snippet can list alternatives separated by commas, e.g. `g, ㅎ, google`, and any of them works, so you don't have to switch back to an English layout first. Every keyword of a snippet expands; the hint and completion for a keyword alone use the one you typed. Suggested by an AutoHotkey forum user
- **Type `g ` to search the clipboard**: when the default value in the URL is `clipboard` (`{query|clipboard}`), typing the keyword and a space with nothing after it searches the text on the clipboard; if you go on typing, what you typed is searched. The built-in engines now use it, e.g. `https://www.google.com/search?q={query|clipboard}`
  - The list shows "Search Google for clipboard: '...'"; when the clipboard has no text (copied files, empty) it says so and can't be opened
  - When text and an image are copied together (e.g. Excel cells) the text is searched; content copied from password managers is not read, just like in the clipboard history
- **Web search from the clipboard history**: select a text item and press `→` to search it with each engine
- **Import / export snippets**: Preferences → Snippets → "Import/Export". Paste cells copied from Excel, or read a CSV / TSV file; columns are Name | Keyword | Text | Auto-expand (optional), a header row is skipped, and snippets with the same keyword are updated. Export to CSV (UTF-8 with BOM), edit it in Excel and import it again
- **Edit files**: the action panel of a file has "Edit" when Windows has an editor registered for that file type (like "Edit" in the right-click menu, e.g. open an .ahk script in the editor instead of running it), with the editor's name on the right; `Ctrl+E` in the search window edits the selected file. Suggested by an AutoHotkey forum user
- **Large Type can be turned off**: Preferences → Features → "Large type (Ctrl+L)". When off, `Ctrl+L` does nothing and the action panel and `?` cheat sheet don't list it

### Improvements
- **Background re-indexing no longer competes with typing** (#189):
  - The application index is scanned in the background in small batches (at most about 15 ms each), so hotkeys no longer stall during a rebuild; each folder is listed only once, about 30% faster; scanning pauses while the search window is open and resumes when it closes
  - Writing the cache after a scan (70–120 ms for the application index, about 0.6–0.8 s for a 30,000-entry file index) waits until the keyboard and mouse have been idle for 2 seconds, and happens right away on exit if still pending
  - Microsoft Store apps (PowerShell) are scanned in the background at most once an hour; a manual rebuild still scans them
  - The application and file indexes share one folder watcher: a failed read triggers a background rebuild, broken watches are retried every 30 seconds and a rebuild runs once they recover; folders whose names contain a dot are recognized
- **Changes to what is indexed take effect right away**: after changing the application index (folders, file types, exclusions, subfolder depth) or the built-in file index (folders, depth, exclusions, max entries) in Preferences, Apply rescans in the background; the old index keeps working until the scan finishes
- **Rebuild results**: "Rebuild Index" and "Rebuild File Index" show how many apps / files and folders were found when done; Rebuild File Index runs in the background with the button showing "Rebuilding..."; the result also mentions reaching the entry limit, Everything running (searches then use Everything), or unapplied changes on the page
- New installations of the built-in file index also skip `.svn`, `.hg`, `.venv`, `venv`, `.tox`, `.cache`, `.idea` and `.vs` folders by default (repositories, virtual environments and tool caches easily hold tens of thousands of files, fill up "Max entries" and push real documents out), and refresh every 60 minutes instead of 30; existing settings are unchanged
- **Pinyin initials are faster and easier to discover** (#180):
  - Each character's initial is looked up once and remembered (apps, commands and bookmarks benefit too); when Everything returns many Chinese file names, sorting takes about a quarter of the time; with several words (e.g. `pt 2024`) pinyin is no longer computed for every result
  - The Simplified Chinese usage tips (status bar, `?` cheat sheet) mention that `cs` finds apps and files by pinyin initials
  - Preferences → Search Sources: under the Everything heading, how to make Everything search Chinese file names by pinyin (with a link), and whether Everything is running below the checkbox; the built-in index section says Chinese file names can be found by pinyin initials directly
  - Preferences → Applications: the description of pinyin matching says it only applies to apps (file names always support pinyin); the README feature list and the Wiki file search FAQ mention it too
- All built-in themes are the same size at the same density, so the window no longer changes size when you switch themes
- Preferences → Appearance: theme thumbnails are spaced evenly across the list, four per row with no big gap on the right; long theme names (such as "System (Light / Dark)") are less likely to be cut off
- Web search: typing only a keyword (e.g. `g`) always shows a completion hint, and `Enter` completes it to `g `; engines with a default value (e.g. `{query|8000}`) open with it only after the keyword and a space (they used to open on the keyword alone)
- Searching the selection or a clipboard history item with a search engine uses at most 200 characters (very long text used to produce URLs the sites could not open)
- Tables in Preferences (Custom Commands, Snippets, Web Search, Scripts, Hotkeys, Usage): the last column fills the remaining width, with no horizontal scroll bar and no gap on the right; room is left for the vertical scroll bar when there are more rows than fit
- Preferences → Web Search: "URL ({query} = search term)" in the list and editor is now just "URL"; how to write `{query}`, `{query|default}` and `{query|clipboard}` is explained under the URL field, and the keyword and URL descriptions have examples (e.g. "g hello" searches Google for hello); the default-value example is `weather` instead of `8000` (which was a port number)
- Preferences → Applications: "Subfolder depth" and "Rebuild Index" share a row (like on Search Sources); the descriptions for that row and for "Max entries / Refresh every" on both pages are clearer, with a recommended refresh interval for the built-in file index (60 minutes or more)
- Preferences → File Search: more detailed descriptions for the file and folder keywords; the file types box is 4 lines tall
- Preferences → General → "Selection hotkey": a more concrete description (search text on the web, change case or Simplified / Traditional Chinese, save as a snippet; copy a file's path, open a terminal there, and more) with a "See all actions" link
- Preferences → Date Stamp: the two cases are now "File names (before the extension)" and "End of the text" (formerly "Rename files" / "Comment box"), each with an example: an existing date in a file name becomes today's, at the end of the text the date is simply added
- Examples to type in Preferences descriptions are in quotes, e.g. "doc report" searches only documents, so they stand apart from the description
- The Help button and `F1` in Preferences open the Wiki page for that feature (several pages used to open "Extensions" or "Search and shortcuts"); the links in the `?` cheat sheet point to the matching pages too
- The Wiki is reorganized with one page per feature, matching the Preferences pages: new pages (English and Chinese) for Getting started, Privacy and network access, Data files, Web search, Window switching, Clipboard history, Pinned and recent items, System commands and terminal, Quick Switch, Dialog Folder Panel, Date Stamp, Browser bookmarks, Calculator, Scripts, Custom hotkeys and more; plus how the application index updates itself, which documentation belongs to each Preferences page, the modules in the development guide, translating and the release process; more Preferences screenshots
- When the search box has selected text (e.g. the restored text of "Keep the last search when the window opens"), `→` only clears the selection and moves the cursor to the end, like any text box, instead of opening the action panel: a restored calculation (`1250+500`) can be edited; press `→` again for the action panel
- The log file stays open instead of being opened and closed for every line: showing the window during the first minute after startup is no longer slow (on old PCs antivirus software checks the file each time it is closed); the time taken by each of the two input method switching steps and Everything replies that time out (how long it waited, whether other messages arrived meanwhile) are written to the debug log
- Development: release builds are pinned to AutoHotkey v2.0.30 and Ahk2Exe 1.1.37.02a2, benchmarks to AutoHotkey v2.0.30; unit tests still use the latest stable AutoHotkey to keep checking compatibility

### Fixes
- A broken shortcut on the desktop or in the Start menu made the application scan fail with "This local variable has not been assigned a value (linkTarget)", stopping halfway, after which the application index no longer updated by itself; broken shortcuts are now indexed (without a target) without an error. The recent folders next to dialogs hit the same error with a broken shortcut in Recent Items and now skip it
- With "Keep the last search when the window opens" on and a file search as the last search, showing the window could stall for a second (waiting for Everything). Results that need no waiting now show first, the window appears right away, and the full search runs afterwards and reselects the previous row
- Showing the search window could be delayed by icons being preloaded in the background (2.3 s once on an old PC); icons are no longer read until the window is shown
- "Refresh every" of the built-in file index had no effect while running: the cache age was only checked at startup. It is now checked every minute and rebuilt silently in the background when due (waiting while the search window is open); the minimum interval is 5 minutes
- Closing Preferences while it was still building a page (e.g. ALTRun busy, the tray menu clicked or Esc pressed) showed the error "This value of type "String" has no method named "Add""
- Dialog Folder Panel: the source column on the right (e.g. "Total Commander (other panel)") now fills to the edge, so the selection color covers the whole row without a blank strip and line on the right
- "Open With..." in the action panel had no icon (the icon it used does not exist in Windows); it now uses the generic program icon
- Preferences → Quick Switch: the "Works in" checkbox was touching the "Other dialogs" box below it
- Preferences → Features: the "Keyword" boxes on the Bookmarks and Windows rows were too close together (almost touching in Chinese and Japanese); the two columns of feature checkboxes above also get a little more row spacing in Chinese and Japanese, based on the checkbox height
- Closing or restarting a folder watcher now waits for the pending asynchronous read to finish or be cancelled before freeing its memory, so memory is not released while a read is still using it

---

### 中文说明

新装的软件、新建的文件几秒后就能搜到, 后台重建索引不再和打字抢时间; 没有 Everything 时文件名也能用拼音首字母找; 所有主题都有宽松 / 常规 / 紧凑三种显示密度, 另有 5 个新主题; 关键字可以写几个 (例如 `g, ㅎ`); 输入 `g ` 就搜索剪贴板里的文字; 文字片段可以从 Excel / CSV 批量导入导出; 文件可以直接 "编辑"; Wiki 按功能重新整理成一页一个功能。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 设置文件的格式没有变化。新的选项启动时自动补上, 从旧版本升级的保持原来的样子:
  - `Appearance.Density` (显示密度): 升级的保持原来的大小 "宽松"; 新安装默认 "常规" (小一些)
  - `Features.LargeType` (大字显示 `Ctrl+L`): 升级的保持打开; 新安装默认关
  - 自带的网页搜索引擎, 网址还是原来默认值的, 自动换成 `{query|clipboard}` 的写法 (见下面 "新增"); 改过网址的和自己加的不动
- **用 "紧凑深色"、"紧凑浅色"、"紧凑午夜" 主题的**: 这三个主题去掉了, 改成所有主题都能用的显示密度。升级后自动按 "对应的主题 + 常规" 显示, 大小和以前一样; 打开 偏好设置 → 外观, 已经替你选好, 点 确定 保存即可
- **用 "现代深色"、"现代浅色" 主题的**: 现在和其它主题一样大 (以前小一圈)。喜欢原来那么小的: 偏好设置 → 外观 → "显示密度" 选 "紧凑"
- 偏好设置 → 应用搜索 去掉了 "刷新间隔" (监视文件夹之后不再需要), 设置文件里的 `Features.Applications.RefreshMinutes` 不再读取

#### 新增
- **新装的软件几秒后就能搜到** (#189): 监视应用搜索的文件夹 (默认: 桌面、公共桌面、开始菜单、公共开始菜单, 包括子文件夹), 快捷方式有新增、删除、改名时, 安静 5 秒后在后台重建索引 (两次至少隔 1 分钟), 不弹通知。用的是 Windows 的文件夹变化通知, 平时几乎不占资源; 另外缓存超过 1 小时也在后台重建 (覆盖 ALTRun 没运行时装的软件)
- **内置文件索引也监视文件夹** (#189, 没有 Everything 时用): 索引的文件夹里有文件 / 文件夹新增、删除、改名, 安静 5 秒后在后台重新扫描 (两次至少隔 5 分钟); 修改文件内容、浏览器下载中的临时文件、Office 的锁文件不算, 比扫描深度深的、排除的也不算。刷新间隔留作兜底
- **没有 Everything 时文件名也能用拼音首字母找** (#180): `cs` 找到 "测试.bat", `zjsm` 找到 "证件扫描文件.zip"; 同样高亮对应的字, 比名称直接匹配的排得靠后一点。首字母在载入索引后于后台分批算好 (1 万个中文文件名约 0.25 秒), 不拖慢启动
- **Everything 按拼音找到的中文文件名按匹配程度排序** (#180; Everything 1.5 beta 打开 `pinyin` 选项, 或 1.4 装了 IbEverythingExt): 不再排在直接匹配的文件后面
- **显示密度**: 偏好设置 → 外观 → 大小 → "显示密度": 宽松 / 常规 / 紧凑, 对所有主题 (包括自定义主题) 都有效。宽松是主题本来的大小 (行高 54, 图标 32 px), 常规和以前的紧凑深色一样 (行高 48, 图标 28 px), 紧凑再小一级 (行高 42, 图标 24 px)
- **5 个新主题**: 薰衣草、玫瑰 (浅色), 森林、日落 (深色), 高对比 (黑底白字、黄色选中, 视力不好或强光下更清楚)。内置主题共 22 个
- **关键字可以写几个**: 网页搜索、自定义命令和文字片段的关键字用逗号分隔, 例如 `g, ㅎ, google`, 输入哪个都行; 经常在英文和韩文 / 中文等键盘布局之间切换时不用先切回英文。片段的每个关键字都能自动展开; 只输入关键字时的提示和补全用输入的那个。AutoHotkey 论坛用户的建议
- **输入 `g ` 就搜索剪贴板里的文字**: 网址里的默认值写成 `clipboard` (`{query|clipboard}`) 时, 输入关键字加空格、不再输入就搜索剪贴板里的文字, 继续输入了就搜输入的; 自带的搜索引擎都改成这样写, 例如 `https://www.google.com/search?q={query|clipboard}`
  - 列表里显示 "用 Google 搜索剪贴板: '...'"; 剪贴板里没有文字 (复制的是文件、空的) 时提示并且不能打开
  - 文字和图片一起复制时 (例如 Excel 的单元格) 搜索文字; 密码管理器复制的内容不读, 和剪贴板历史一样
- **剪贴板历史里的文字可以直接网页搜索**: 选中一条按 `→`, 用每个搜索引擎搜索
- **文字片段批量导入 / 导出**: 偏好设置 → 文字片段 → "导入/导出"。可以直接粘贴 Excel 里复制的单元格, 或者读取 CSV / TSV 文件; 列的顺序 名称 | 关键字 | 正文 | 自动展开 (可选), 表头自动跳过, 关键字相同的片段会更新。导出为 CSV (UTF-8 带 BOM), 用 Excel 打开改完再导入
- **编辑文件**: 文件的操作面板里加 "编辑", 这类文件在 Windows 里登记了编辑程序时才出现 (和右键菜单的 "编辑" 一样, 例如 .ahk 脚本用编辑器打开而不是运行), 右边显示编辑程序的名称; 搜索窗口里按 `Ctrl+E` 直接编辑选中的文件。AutoHotkey 论坛用户的建议
- **大字显示可以关掉**: 偏好设置 → 功能 → 启用的功能 → "大字显示 (Ctrl+L)"。关掉时 `Ctrl+L` 不起作用, 操作面板和 `?` 速查表里也没有这一项

#### 改进
- **后台重建索引不再和打字抢时间** (#189):
  - 应用索引改为在后台分批扫描 (每次最多约 15 ms), 重建时不再卡住热键; 每个文件夹只列一次目录, 扫描也快了约三成; 搜索窗口打开时暂停, 关了再继续
  - 扫完后写缓存 (应用索引一次 70–120 ms, 3 万条的文件索引约 0.6–0.8 秒) 改到键盘鼠标空闲 2 秒后再写, 退出时还没写就马上写
  - 应用商店应用 (PowerShell) 在后台最多每小时扫一次, 手动重建时照常扫
  - 应用索引和文件索引共用一套文件夹监视: 读取通知失败时触发后台重建, 每 30 秒尝试恢复失效的监视, 恢复后按 "可能有变化" 重建一次; 名称带扩展名的文件夹也认得出
- **改了索引范围马上生效**: 偏好设置里改了应用索引 (文件夹、文件类型、排除、子文件夹深度) 或内置文件索引 (文件夹、深度、排除、最多条数), 点 "应用" 后自动在后台重新扫描, 扫完前旧索引照常可用
- **重建索引有结果提示**: "重建索引" 和 "重建文件索引" 做完后弹出找到多少个应用 / 文件和文件夹; 重建文件索引在后台进行, 按钮显示 "正在重建..."; 达到最多条数、Everything 正在运行 (这时搜索用的是 Everything)、页面上还有没应用的修改时, 结果里会说明
- 新安装的内置文件索引: 默认还跳过 `.svn`、`.hg`、`.venv`、`venv`、`.tox`、`.cache`、`.idea`、`.vs` 文件夹 (代码仓库、虚拟环境和开发工具的缓存动辄上万个文件, 会占满 "最多条数", 真正的文档反而搜不到), 刷新间隔 30 → 60 分钟; 已有的设置不变
- **拼音首字母更快、更好找** (#180):
  - 每个汉字查过一次就记住 (应用、命令、书签也受益); Everything 返回大量中文文件名时, 排序的时间约为原来的四分之一; 输入多个词时 (例如 `pt 2024`) 不再给每条结果算拼音
  - 简体中文界面的使用提示 (状态栏轮换、`?` 速查表) 加一条: `cs` 按拼音首字母找应用和文件
  - 偏好设置 → 搜索来源: Everything 一节的标题下面是怎样让 Everything 用拼音搜中文文件名 (带链接), Everything 现在有没有在运行写在复选框下面; 内置索引一节写明中文文件名可以直接用拼音首字母搜
  - 偏好设置 → 应用: "中文名称按拼音首字母匹配" 的说明写明只管应用, 文件名的拼音总是可用; README 的功能列表、Wiki 文件搜索的常见问题也写上了
- 所有内置主题在同一档显示密度下一样大, 切换主题时窗口不会忽大忽小
- 偏好设置 → 外观: 主题缩略图的间距按列表宽度均匀分配, 一行 4 个刚好铺满, 右边不再空一大块; 名字长的主题 (例如 "跟随系统 (浅色 / 深色)") 也不容易被截断
- 网页搜索: 只输入关键字 (例如 `g`) 时都是提示补全, `Enter` 补全成 `g `; 写了默认值的引擎 (例如 `{query|8000}`) 在关键字加空格后才用默认值打开 (以前只输入关键字就直接打开)
- 用搜索引擎搜索选中内容或剪贴板历史时, 搜索词最多 200 个字符 (很长的文字以前会生成搜索网站打不开的超长网址)
- 偏好设置里的表格 (自定义命令、文字片段、网页搜索、脚本、自定义热键、使用统计) 最后一列补满剩下的宽度: 不再有横向滚动条, 右边也不留空; 行数多到出现竖滚动条时先让出它的宽度
- 偏好设置 → 网页搜索: 列表和编辑框里的 "网址 ({query} = 搜索词)" 改成 "网址"; `{query}`、`{query|默认值}`、`{query|clipboard}` 的写法放到网址输入框下面的说明里, 关键字和网址的说明都加了例子 (例如 "g hello" 用 Google 搜索 hello); 默认值的例子从 `8000` (其实是端口号) 换成 `天气`
- 偏好设置 → 应用搜索: "子文件夹深度" 和 "重建索引" 放在一行 (和搜索来源页一样); 两页这一行和 "最多条数 / 刷新间隔" 的说明写得更清楚, 内置文件索引的刷新间隔写上推荐值 (60 分钟以上)
- 偏好设置 → 文件搜索: 文件关键字、文件夹关键字的说明更详细; 文件类型的输入框改成 4 行
- 偏好设置 → 通用 → "选中内容的操作": 说明写得更具体 (文字可以网页搜索、转换大小写 / 简繁、存为片段; 文件可以复制路径、在此处打开终端等), 后面加 "查看全部操作" 链接
- 偏好设置 → 一键加日期: 两种场景改名为 "文件名 (加在扩展名前)" 和 "文字末尾" (以前是 "重命名文件" / "备注框"), 说明各带一个例子: 文件名里已有的日期换成今天, 文字末尾直接加上
- 偏好设置的说明里, 要输入的例子都加上引号, 例如 "doc 报告" 只搜文档, 和说明文字分得更清楚
- 偏好设置的 "帮助" 按钮和 `F1` 打开对应功能的 Wiki 页面 (以前好几页都打开 "扩展功能" 或 "搜索与快捷键"); `?` 速查表里各项的链接也改到对应的页面
- Wiki 按功能重新整理成一页一个功能, 和偏好设置的页面对应: 新增 5 分钟上手、隐私与网络访问、数据文件、网页搜索、窗口切换、剪贴板历史、置顶和最近使用、系统命令和终端、对话框快速跳转、对话框文件夹面板、一键加日期、浏览器书签、计算器、脚本扩展、自定义热键等页面 (中英文); 补充应用索引怎样自动更新、设置文件参考里每个偏好设置页面对应的文档、开发指南的模块、翻译和发布流程; 偏好设置的截图更多
- 输入框里有选中的文字时 (例如 "保留上一次的搜索" 恢复的输入是全选的), 按 `→` 和普通输入框一样只取消选择、光标到末尾, 不再直接打开操作面板: 恢复的算式 (`1250+500`) 可以接着改; 再按一次 `→` 才打开操作面板
- 日志文件一直开着, 不再每写一条都打开、关闭一次: 刚启动的一分钟里呼出窗口不再变慢 (旧电脑上杀毒软件每次关闭文件都要检查); 切换输入法的两步各用了多久、Everything 没在限时内回复 (等了多久、期间有没有别的消息) 都会写进调试日志
- 开发: 正式构建固定使用 AutoHotkey v2.0.30 和 Ahk2Exe 1.1.37.02a2, 基准测试固定使用 AutoHotkey v2.0.30; 单元测试仍用最新稳定版, 继续检测兼容性

#### 修复
- 桌面、开始菜单里有损坏的快捷方式时, 扫描应用报错 "This local variable has not been assigned a value (linkTarget)", 这次扫描停在半路, 之后应用索引不再自动更新; 现在损坏的快捷方式照样收进索引, 不报错。对话框旁的最近文件夹遇到损坏的快捷方式时也会报同样的错, 现在跳过它
- 打开了 "呼出窗口时保留上一次的搜索" 时, 如果上次搜的是文件, 呼出窗口可能卡 1 秒 (要等 Everything 回复)。现在先显示不用等的结果, 窗口马上出来, 显示后再完整搜索并选中上次的那一行
- 呼出搜索窗口时被后台预读图标耽误 (一台旧电脑上有一次多等了 2.3 秒): 窗口显示完之前不读图标
- 内置文件索引的 "刷新间隔" 在运行中不生效: 以前只在启动时看缓存是否过期, 现在每分钟检查一次, 到时间就在后台静默重建 (搜索窗口打开时等下一次); 间隔最少 5 分钟
- 偏好设置建页面的中途窗口被关掉时 (例如 ALTRun 正忙、点了托盘菜单或按了 Esc), 弹出 "This value of type "String" has no method named "Add"" 的错误
- 对话框下面的文件夹面板: 最右边的来源列 (例如 "Total Commander (other panel)") 补满到面板右边, 选中行的颜色铺满整行, 右边不再留一条空白和竖线
- 操作面板里的 "打开方式" 没有图标 (用的图标在 Windows 里不存在), 换成通用的程序图标
- 偏好设置 → 对话框快速跳转: "生效的窗口" 的复选框和下面 "其它对话框" 的输入框贴在一起
- 偏好设置 → 功能: 书签和窗口两行的 "关键字" 输入框靠得太近 (中文、日文界面几乎贴在一起); 上面功能开关的两列复选框在中文、日文界面行距也按复选框的高度加一点
- 关闭或重启文件夹监视时, 等异步读取完成或取消完成后再释放内存, 避免读取还在进行时内存被提前释放

## [2026.10.14]

### Summary

Faster: Preferences opens instantly, snippets expand right away, icons appear together with the text, and checking for updates no longer freezes ALTRun; switching the input method with Caps Lock also works in administrator windows, and everything works when ALTRun itself runs as administrator; optional fade in / out for the window and your own placeholder text; reset to defaults and copy system info; fixed Ctrl+D sometimes renaming a file to "d" and result rows that occasionally stayed blank.

### Upgrade
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with Scoop: `scoop update altrun`
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- 2026.09.25 and earlier: exit ALTRun and extract `ALTRun_v2026.10.14.zip` over the old folder; for upgrading from 2.x see [the 2026.09.23 notes](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- **The settings file is upgraded to version 5**: on first start the old settings are backed up as `Data\ALTRun.v4.backup.json` and a "Settings upgraded" notice is shown once. Only things existing users won't find surprising are changed:
  - Snippets still on the old default paste method "Clipboard + Ctrl+V" switch to the new "Automatic" (see "Improvements" below); "Typing the text" is kept
  - Defaults added later are filled in for existing users too (only what is missing; your own entries stay, emptied lists are left alone): the file search keyword `file`; Date Stamp works in Total Commander's dialogs and rename box; Quick Switch doesn't pop up in 7-Zip's extract window and Total Commander's dialogs
  - Cleanup: the "F1 → About" hotkey left by early test builds (F1 is built in now) is removed, and rebar diameters are stored as numbers
  - Visible new defaults only apply to new installations; existing settings are unchanged: the theme follows the system (was Light)
- New options are added at startup: `Appearance.Fade` (default 0, no fading), `Appearance.Placeholder` (default empty, shows "ALTRun Search"), `General.CapsLockNotify` (default 1), `General.CapsLockElevated` (default 0); `General.SwitchToEnglishInput` gains the value 2 (English mode of the current input method), 0 / 1 are unchanged
- The icon cache is stored on this PC in `%LOCALAPPDATA%\ALTRun\IconCache` (not synced with Data); you can delete that folder too when removing ALTRun completely
- When upgrading by extracting the zip, exit the running ALTRun first (tray icon → Exit) and then overwrite the files

### New
- **Caps Lock input switching also works in administrator windows** (#158; Preferences → Hotkeys → "Also in windows running as administrator", off by default): turning it on creates a scheduled task (one UAC confirmation; the option shows the Windows shield), which ALTRun then uses at every start to run a small helper that only handles Caps Lock as administrator (no more UAC prompts); it exits together with ALTRun. ALTRun itself keeps normal rights, so the programs it opens, drag and drop and network drives are not affected
- **Everything works when ALTRun runs as administrator** (#158): Everything file search, Quick Switch reading Total Commander's current folder, and the tray icon after Explorer restarts all work; starting ALTRun again hands over to the running instance; Run as administrator from the right-click menu replaces a running normal instance; the tray tooltip and version show "(Administrator)". The Wiki FAQ explains how to start ALTRun as administrator at logon with a scheduled task (no UAC prompt)
- **Fade in / out for the search window** (#158; Preferences → Appearance → Animation, off by default): fades in over about 120 ms while the window still gets focus right away, so typing is not affected; when hiding, the window disappears immediately and a shadow copy fades out over about 100 ms
- **Custom placeholder text in the empty search box** (#158; Preferences → Search Window → Empty search box → "Placeholder text"): empty shows "ALTRun Search", a single space shows nothing
- **Switch to the English mode of the current input method when shown** (#154; Preferences → Search Window → "Switch to English when shown": Off / English (US) keyboard / English mode of the current input method): no need to add an English keyboard in Windows; your usual input method (e.g. WeChat or Sogou) stays, only its Chinese mode is turned off; with "switch back when hidden" on, the previous Chinese / English mode is restored
- **The Caps Lock on / off notice can be turned off** (#158; Preferences → Hotkeys)
- **Restore defaults** (Preferences → Advanced → Reset): every option goes back to its default, while custom commands, snippets, hotkeys, web searches and pinned items are kept; the old settings are backed up as `ALTRun.json.bak`
- **Copy System Info** and **Open Log** (Preferences → Advanced → Diagnostics): paste the version, Windows version, display scaling, language, input method, theme, Everything status and so on into a bug report (no file paths or search text)

### Improvements
- **Preferences opens faster**: only the page being shown is built, others when first clicked (372 ms → 93 ms on the test machine; old PCs used to take a second or two; saving is twice as fast too)
- **Snippets expand faster**: the new paste method "Automatic" (default) types single-line text of up to 100 characters directly, so it appears right away without touching the clipboard or waiting to restore it (100 ms → 28 ms); multi-line text, tabs, longer text or emoji still go through the clipboard. Preferences → Snippets can switch back to "Clipboard + Ctrl+V"
- **Icons no longer lag behind**: about 2 seconds after startup, icons of frequent items are preloaded in the background; icons are kept in a disk cache on this PC, so after a restart they appear together with the text. They are only read while the search window is hidden, so typing and results are not slowed down; changed program icons are picked up automatically
- **Checking for updates and downloading exchange rates no longer freeze ALTRun**: the whole program used to stop until the download finished (with a slow network or a proxy timing out, hotkeys and the search window could be unresponsive for ten seconds or more); downloads now run in the background
- Pressing the hotkey while the icon cache is being saved shows the window right away (it used to wait for a slow write to finish)
- Defaults for new installations: the theme follows the system (Dark in Windows dark mode), the file search keyword `file` is added, and Quick Switch and Date Stamp know the 7-Zip and Total Commander windows
- Preferences → Advanced is rearranged: the version has its own row, and "Write debug log" moves to the "Diagnostics" section together with Open Log and Copy System Info
- The record editor (custom hotkeys / commands / snippets / search engines): a little more space between the gray descriptions and the inputs and between rows; on Preferences → Search Window the input boxes are aligned on the left
- Debug log: background tasks over 50 ms (`Perf: slow ...`), the time of each step when saving the icon cache, and readings for Ctrl+D and input method switching are recorded, so occasional problems can be traced
- Development: a new benchmark (`Tests/Bench`, "Bench" on GitHub Actions) simulates everyday use with real keystrokes on Windows and compares two versions

### Fixes
- **Ctrl+D sometimes renamed a file to "d"** (after the PC stayed on overnight, woke from sleep or was locked): Ctrl+D now only takes over in the rename box and passes the key through everywhere else
- The keyboard hook is reinstalled after waking from sleep, unlocking, or connecting / disconnecting a monitor, so hotkeys, snippet expansion, double Ctrl and Caps Lock keep working on a PC that is never shut down
- **Result rows occasionally stayed blank while hotkeys and the tray did not respond**: background icon loading no longer interrupts drawing the result rows; the first Chinese (or Japanese, Korean) result after a fresh boot no longer stalls either (the fallback font is loaded in the background after startup)
- With Caps Lock set to "switch Chinese / English mode", some input methods such as WeChat only switched once (#154)
- The text in the search box looked too high (#158)
- The last search result row was cut off at the bottom
- After recording a hotkey in Preferences, the box below was fully selected (typing a character replaced the whole window list); the recording hint did not move with the window
- The same icon was occasionally read twice
- After changing the rebar diameters in Preferences → Calculator, they were saved as text in the settings file

---

### 中文说明

更快: 偏好设置一打开就是、片段马上展开、图标和文字一起出来, 检查更新时不再卡住; CapsLock 切换输入法在管理员窗口里也能用, 以管理员身份运行 ALTRun 时一切照常; 窗口可以淡入淡出, 空搜索框的提示文字可以自定义; 恢复默认设置、复制系统信息; 修好了 Ctrl+D 偶尔把文件名换成 "d" 和结果行偶尔空白卡住的问题。

#### 升级
- 一键升级: 托盘图标 → 检查更新 → 安装更新
- 用 Scoop 安装的: `scoop update altrun`
- 用 winget 安装的: `winget upgrade zhugecaomao.ALTRun`
- 2026.09.25 及更早的版本: 退出 ALTRun, 把 `ALTRun_v2026.10.14.zip` 解压覆盖到原来的文件夹; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- **设置文件升级到版本 5**: 第一次启动时原来的设置备份为 `Data\ALTRun.v4.backup.json`, 并提示一次 "设置已升级"。只改老用户不会觉得意外的地方:
  - 片段的粘贴方式还是旧的默认值 "剪贴板 + Ctrl+V" 的, 改成新的 "自动" (见下面 "改进"); 选了 "逐字输入" 的不变
  - 后来补进默认值的内容老用户也补上 (缺什么补什么, 自己加的保留, 清空了的列表不动): 文件搜索关键字 `file`; 一键加日期认 Total Commander 的对话框和改名输入框; Quick Switch 不在 7-Zip 解压窗口和 Total Commander 的对话框里弹出
  - 清理早期测试版留下的 "F1 → 关于" 热键 (F1 早已内置)、钢筋直径存成数字
  - 看得见的新默认值只对新安装生效, 已有的设置不变: 主题跟随系统 (以前是浅色)
- 新的选项启动时自动补上: `Appearance.Fade` (默认 0, 不淡入淡出)、`Appearance.Placeholder` (默认空, 显示 "ALTRun 搜索")、`General.CapsLockNotify` (默认 1)、`General.CapsLockElevated` (默认 0); `General.SwitchToEnglishInput` 多了一个值 2 (当前输入法的英文模式), 原来的 0 / 1 不变
- 图标缓存存在本机的 `%LOCALAPPDATA%\ALTRun\IconCache` (不跟着 Data 同步); 彻底删除 ALTRun 时这个文件夹也可以删掉
- 手动解压升级时, 请先退出正在运行的 ALTRun (托盘图标 → 退出) 再覆盖文件

#### 新增
- **CapsLock 切换输入法在管理员窗口里也生效** (#158; 偏好设置 → 自定义热键 → "在管理员窗口里也生效", 默认关): 打开时建一个计划任务 (确认一次 UAC, 选项前面有 Windows 的小盾牌), 之后 ALTRun 每次启动都用它以管理员身份运行一个只管 CapsLock 的小助手 (不再弹 UAC), ALTRun 退出时一起退出。ALTRun 本身还是普通权限, 打开的程序、拖放文件、网络驱动器都不受影响
- **以管理员身份运行 ALTRun 时一切照常** (#158): Everything 文件搜索、Quick Switch 读 Total Commander 的当前文件夹、资源管理器重启后的托盘图标都正常; 再启动 ALTRun 时交给正在运行的那个; 右键 → 以管理员身份运行时替换掉正在运行的普通权限的 ALTRun; 托盘提示和版本号后面显示 "(管理员)"。Wiki 的常见问题里写了用计划任务开机以管理员身份运行 (不弹 UAC) 的步骤
- **搜索窗口淡入淡出** (#158; 偏好设置 → 外观 → 动画, 默认关): 淡入约 120 ms, 窗口照样马上获得焦点, 不影响打字; 隐藏时窗口照常马上隐藏, 留一个影子淡出约 100 ms
- **空搜索框里的提示文字可以自定义** (#158; 偏好设置 → 搜索窗口 → 空搜索框 → "提示文字"): 留空是 "ALTRun 搜索", 输入一个空格什么都不显示
- **呼出时切换到当前输入法的英文模式** (#154; 偏好设置 → 搜索窗口 → "呼出时切换到英文": 不切换 / 英语 (美国) 键盘 / 当前输入法的英文模式): 不用在 Windows 里添加英语键盘, 还用原来的输入法 (例如微信、搜狗输入法), 只是关掉它的中文; 打开 "窗口隐藏后切回" 时恢复原来的中 / 英模式
- **大写锁定的开 / 关提示可以关掉** (#158; 偏好设置 → 自定义热键)
- **恢复默认设置** (偏好设置 → 高级 → 重置): 所有选项恢复成默认值, 自定义命令、文字片段、热键、网页搜索和置顶的项目保留; 原来的设置备份为 `ALTRun.json.bak`
- **复制系统信息** 和 **打开日志** (偏好设置 → 高级 → 诊断): 报告问题时贴上版本、Windows 版本、显示缩放、语言、输入法、主题、Everything 状态等 (不含文件路径和搜索的内容)

#### 改进
- **偏好设置打开得更快**: 只建要显示的那一页, 别的页第一次点到时再建 (在测试机上 372 ms → 93 ms, 旧电脑上以前要一两秒; 保存也快了一倍)
- **片段展开更快**: 新的粘贴方式 "自动" (默认): 100 个字符以内的单行文字直接输入, 马上出来, 不动剪贴板, 也不用停下来等着还原剪贴板 (100 ms → 28 ms); 多行、带 Tab、更长或有 emoji 的仍用剪贴板。偏好设置 → 片段里可以改回 "剪贴板 + Ctrl+V"
- **图标不再晚一步出现**: 启动约 2 秒后在后台预读常用项目的图标; 读过的图标存在本机的磁盘缓存里, 重启后图标和文字一起出来。只在搜索窗口隐藏时读, 不影响打字和出结果的速度; 程序更新了图标会自动换上新的
- **检查更新、下载汇率不再让 ALTRun 卡住**: 以前在下载完之前整个程序都停着 (网络慢、代理要等超时时, 热键和搜索窗口可能十几秒没反应), 现在在后台下载
- 保存图标缓存时按热键也马上呼出窗口 (写文件慢时以前要等它写完)
- 新安装时的默认设置: 主题跟随系统 (Windows 深色模式时用深色)、文件搜索关键字多了 `file`、Quick Switch 和一键加日期补上 7-Zip 和 Total Commander 的窗口
- 偏好设置 → 高级 重新整理: 版本号单独一行, "写入调试日志" 挪到 "诊断" 一节, 和打开日志、复制系统信息放在一起
- 编辑一条记录的窗口 (自定义热键 / 命令 / 片段 / 搜索引擎): 灰色说明和输入框隔开一点, 每行之间宽松一些; 偏好设置 → 搜索窗口 几个输入框左边对齐
- 调试日志: 一次超过 50 ms 的后台任务 (`Perf: slow ...`)、保存图标缓存各步的耗时、Ctrl+D 和输入法切换的读数都会记下, 偶尔出问题时看得出原因
- 开发: 新的性能测试 (`Tests/Bench`, GitHub Actions 上的 "Bench") 在 Windows 上用真实按键模拟日常操作, 比较两个版本

#### 修复
- **Ctrl+D 有时把文件名换成 "d"** (电脑一夜不关机、睡眠唤醒或锁屏之后): Ctrl+D 现在只在改名的编辑框里接管, 其它时候按键原样交给程序
- 睡眠唤醒、解锁、接上 / 拔掉显示器之后自动重新装一次键盘钩子, 热键、片段展开、双击 Ctrl、CapsLock 不会因为一直开着不关机而失灵
- **结果行偶尔一直是空白, 同时热键和托盘也没有反应**: 画结果行时不再让后台载入图标的任务插进来; 刚开机后第一次出现中文 (或日文、韩文) 结果时也不再卡住 (启动后先在后台载入后备字体)
- CapsLock 选 "切换中 / 英模式" 时, 在微信输入法等输入法上只能切换一次 (#154)
- 搜索框里的文字看起来偏上 (#158)
- 搜索结果的最后一行下面被切掉一截
- 偏好设置里录完热键后, 下面的编辑框被全选 (接着打一个字整个窗口列表就被换掉); 录热键时的提示不跟着窗口移动
- 同一个图标偶尔读两遍
- 偏好设置 → 计算器 改了钢筋直径后, 设置文件里存成了文字

## [2026.10.12]

按热键后窗口马上出现, 马上打字也不丢字; 搜索窗口底部新增状态栏和 ☰ 菜单; 和 Mac 一样用 CapsLock 切换输入法; 网页搜索有了各自的图标, 还能写默认值; 剪贴板历史可以完全只存在本机; 弹出菜单跟着主题的深浅; 偏好设置重新整理。

The window appears the moment you press the hotkey, and nothing you type right away gets lost; a status bar with a ☰ menu at the bottom of the search window; switch the input method with Caps Lock like on a Mac; web searches get their own icons and can have a default value; clipboard history can stay entirely on this PC; pop-up menus follow the theme's light / dark look; a tidier Preferences window.

### 升级
- **从 2026.10.01 ~ 2026.10.08 升级**: 呼出搜索窗口, 空搜索框下面有一条 "发现新版本: ALTRun 2026.10.12", 按 `Enter` 安装
- **从 2026.09.30.1 ~ 2026.09.30.3 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.10.12", 按 `Enter` 更新
- **从 2026.09.26 ~ 2026.09.30 升级**: 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`, 用 winget 安装的用 `winget upgrade zhugecaomao.ALTRun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.10.12.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化; 新的选项启动时自动补上: `General.CapsLock` (默认空, 不用)、`Appearance.StatusBar` (默认 1, 显示状态栏)。`Features.Clipboard.LocalFiles` 多了一个值 2 (全部只存本机), 原来的 0 / 1 不变
- **状态栏默认打开**: 使用提示从空搜索框挪到了状态栏里。想和以前一样, 在 偏好设置 → 搜索窗口 关掉 "显示状态栏"
- 手动解压升级时, 请先退出正在运行的 ALTRun (托盘图标 → 退出) 再覆盖文件

### 新增
- **搜索窗口底部的状态栏** (和 Listary、Raycast 一样, 默认打开, 偏好设置 → 搜索窗口 → "显示状态栏"): 左边是 ☰ 菜单按钮和使用提示 (每次呼出换一条; 文件搜索时是 "正在搜索文件", 操作面板里是 "Esc 返回"); 右边是选中项按 `Enter` 做什么 (打开 / 复制 / 粘贴 / 运行 / 补全) 和打开操作面板的 `→`, 画成圆角键帽。底色比窗口稍深, 跟着主题变; 只在有结果行时显示, 空搜索框又没有置顶项时只显示搜索框
- **☰ 菜单**: 点状态栏最左边, 弹出偏好设置、快捷键和语法 (`?`)、重建索引、检查更新、重新载入、退出
- **和 Mac 一样用 CapsLock 切换输入法** (偏好设置 → 自定义热键 最上面, 默认不开): 按一下切换到下一个输入法 (和 `Win+Space` 一样), 或者切换中文输入法的中 / 英模式; 按住 0.3 秒才开 / 关大写锁定, 并短暂提示 "大写锁定: 开 / 关"; `Shift+CapsLock` 照常。用 Chrome 远程桌面等远程控制时也能用 (远程软件补发来对齐大写锁定的极短按键不算)
- **网页搜索的默认值**: 网址里写 `{query|默认值}`, 只输入关键字时用默认值, 直接按 `Enter` 打开, 例如 `http://localhost:{query|8000}`
- **网页搜索的图标**: 编辑框里可以选 `.ico`、`.png` 或 `.exe` 作为图标 (相对路径从 Data 文件夹算起); "下载网站图标" 按网址找到网站自己的清晰图标, 存进 `Data\Icons` 并自动填好 (只在点按钮时访问那个网站一次, 不经过第三方服务)。自带的 Google、Bing、Baidu、GitHub、Wikipedia、YouTube、淘宝、京东、Google 翻译都有了各自的图标
- **剪贴板历史可以完全只存在本机**: 偏好设置 → 剪贴板历史 → "保存位置": Data 文件夹 / 图片和长条目只存本机 (默认, 和以前一样) / 全部只存本机 (`ClipboardHistory.json` 也放到 `%LOCALAPPDATA%\ALTRun`, 不跟着同步盘或 U 盘走)。改了之后下次启动时自动把文件搬过去 (两个方向都会搬, 两边都有时不覆盖)
- 偏好设置 → 功能 → 功能选项: 书签和窗口切换的关键字 (`bm`、`w`), 以及普通搜索里是否也显示书签 / 已打开的窗口 (以前只能在 ALTRun.json 里改)

### 改进
- **按热键后窗口出现得更快**: 窗口隐藏后就在后台把下一次的空搜索框准备好, 呼出时直接显示、拿到焦点, 不再先搜索; 也不再有系统的淡入淡出动画, 一按热键马上出现、一按 `Esc` 马上消失
- **弹出菜单跟着主题的深浅**: 托盘图标的右键菜单、☰ 菜单、搜索结果的右键菜单、Quick Switch 的文件夹菜单, 深色主题用 Windows 的深色菜单, 浅色主题用浅色菜单; 主题选 "跟随系统" 时跟着 Windows 切换 (需要 Windows 10 1903 或更新的版本)
- 按住 `→` 移动光标时, 到了末尾不再因为自动重复打开操作面板; 要打开就再按一下 `→`
- 已经输入了文字时, 把光标移到最前面再按空格, 文字保留并改用文件搜索; 文件搜索模式下光标在最前面按 `Backspace` 回到普通搜索, 文字也保留
- 带参数的命令还没输入参数时 (自定义命令的 `{query}`、带关键字和参数的脚本、网页搜索), 说明一行写清楚接着输入什么, 例如 "在 'ping ' 后面输入内容, 再按 Enter"
- 没有打开货币换算时输入 `100 usd to eur`, 提示那一行按 `Enter` 直接打开 偏好设置 → 计算器
- 第一次打开脚本文件夹时建三个示例脚本, 各演示一种写法: `Today.ahk` (后台运行, 显示成通知)、`Port.bat` (`port 8080` 列出占用这个端口的程序)、`IP Addresses.ps1` (后台运行, 用记事本打开输出)
- 日志、脚本的输出、进程 / 服务列表用这种文件的默认程序打开 (例如 `.log` 设成 Notepad4), 没有关联时仍用记事本
- 偏好设置重新整理: 搜索窗口页 "显示使用提示" 放在 "显示状态栏" 下面, 都有说明; 剪贴板历史页左列变窄, 热键和关键字放在同一行; 功能页 "隐藏的命令" 4 行高, 书签和窗口切换各占一行; 成对的设置上下对齐; 脚本页的文件夹路径太长时中间用省略号
- 启动时快捷方式 (开机启动、发送到、开始菜单) 没有变化就不重写: 开机时资源管理器很忙, 每次重写曾经让启动多花了 11 秒
- 程序的标语改为 "轻量的 Windows 启动器" / "A lightweight launcher for Windows"
- 调试日志: 呼出窗口的耗时 (`Perf: show`)、读一个图标超过 200 ms 的耗时、CapsLock 切换前后的输入法都会记下
- 文档: Wiki 补上状态栏、☰ 菜单、CapsLock、网页搜索图标和默认值、剪贴板保存位置; 常见问题加了 "剪贴板历史会不会跟着 Data 文件夹走"; README 首页的动图不再在右下角画按键

### 修复
- 按热键呼出窗口后马上打字, 前几个字会丢失或打进原来的窗口: 现在从按下热键到搜索框拿到焦点之间打的字先记下来, 显示后补进搜索框; 期间按的 `Enter` 在搜完后执行第一项 (`Ctrl` / `Alt` + `Enter` 也一样), `Esc` 关掉窗口
- 打开了 "显示窗口时切换到英文输入法" 时, 搜索窗口里按 CapsLock 切不到中文输入法
- Windows 缩放不是 100% (例如 150%) 时, 打开 / 保存对话框下面的文件夹面板比对话框宽, 下面还多出一片空白
- 偶尔出现窗口有好几行高、结果行却是空白: 换完结果后检查列表行数、窗口高度和自绘有没有运行, 对不上时自动改正; 打开 "写入调试日志" 时记下当时的情况

## [2026.10.08]

文档改为中英双语 (英文 README 和 Wiki); 偏好设置的页面列表加了图标、换页不闪, 高级页重新整理; 再次启动 ALTRun 或用 "发送到" 时交给正在运行的处理, 不再关掉重开; 剪贴板的图片和长条目只存在本机; 搜索里可以直接打开某个设置页; PT Tools 更好用; 关掉显示器后卡住的搜索窗口能自己恢复。

Bilingual documentation (English README and wiki); icons in the Preferences page list, flicker-free page switching and a tidier Advanced page; starting ALTRun again or using "Send to" hands over to the running instance instead of restarting it; clipboard images and long items stay on this PC; open a settings page straight from search; easier-to-use PT Tools; the search window recovers by itself after hanging when a monitor is turned off.

### 升级
- **从 2026.10.01 ~ 2026.10.05 (包括测试版) 升级**: 呼出搜索窗口, 空搜索框下面有一条 "发现新版本: ALTRun 2026.10.08", 按 `Enter` 安装
- **从 2026.09.30.1 ~ 2026.09.30.3 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.10.08", 按 `Enter` 更新
- **从 2026.09.26 ~ 2026.09.30 升级**: 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.10.08.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化; 新的选项 `Features.Clipboard.LocalFiles` 启动时自动补上 (默认 1): 第一次运行时把 `Data\Clipboard` 文件夹 (剪贴板的图片和长条目) 搬到本机的 `%LOCALAPPDATA%\ALTRun\Clipboard`
- 手动解压升级时, 请先退出正在运行的 ALTRun (托盘图标 → 退出) 再覆盖文件

### 改进
- 搜索结果选中行的圆角和 偏好设置 → 外观 里主题缩略图的圆角改为抗锯齿 (GDI+), 边缘平滑, 不再有台阶; 半径为 0 的主题 (例如 Classic) 不变; 缩略图改用 24 位图像 (没有透明通道), 抗锯齿的圆角不会让缩略图背景变透明
- 发布包里的 README、LICENSE、CHANGELOG 和 `Resources\` 里的文件和仓库 / 源码 ZIP 逐字节相同 (以前在 Windows 上打包时换行符被转成了 CRLF, 内容一样但文件对比显示不同)
- 搜索里可以直接打开某个设置页: 每页一条 "ALTRun 偏好设置: 外观" 这样的命令, 输入页名 (例如 `外观`、`hotkeys`) 就能找到, 回车直接打开那一页; 主项 "ALTRun 偏好设置" 仍排在最前面
- PT Tools: 用鼠标点进输入框时全选, 直接输入新数字; 只读的结果框 (面积、根数、计算结果) 不再停留 `Tab` / `Enter` 焦点, 例如 Area Expression 之后直接到 Rebar Diameter; 面积单位写成 mm²; 标签和分组名称更清楚 (Rebar Area、Bars Required、Calculator、Number of Bars、Top / Bottom Mesh、Mesh + Rebar 加上单位); 输入框和结果框都右对齐 (包括钢筋直径下拉框); Safety Factor 复选框也不停留焦点; 各组整体上移, Calculator 和 BRC Area 底边对齐; 字体改为 Segoe UI 10 号; 输入框左右留出边距, 光标不再紧贴数字。SPF2M 窗口的输入框也是点进去全选
- 已经在运行时再启动 ALTRun, 交给正在运行的处理, 不再把它关掉重开: 双击 `ALTRun.exe` 弹出搜索窗口; 开机启动的快捷方式什么都不做; 正在运行的没有回应 (卡住) 时才替换它。"应用" 设置、一键更新之后的重新启动不变
- 偏好设置 → 高级: 链接显示名称 "主页 · GitHub · 更新说明 · 报告问题" (以前显示网址), 版本后面加上版权 "© 2013–2026 zhugecaomao"; "设置文件" 一行去掉 (就是数据文件夹里的 `ALTRun.json`), 数据文件夹的路径太长时中间用省略号, 不再折成两行, 鼠标停在上面显示完整路径
- 偏好设置左边的页面列表每页前面加了图标 (Windows 自带的图标字体: Windows 11 的 Segoe Fluent Icons、Windows 10 的 Segoe MDL2 Assets, 和 Windows 设置同一套线条图标, 不另带文件); 选中和悬停效果和资源管理器一样。按页码打开偏好设置 (例如 `-Preferences 3`) 时窗口已经开着, 也会切到那一页; 切换页面时只重画右边的页面区域 (只换掉上一页和这一页的控件), 页面列表不再闪一下; 连续点 (或右键点) 列表下面的空白处也不会变成没有选中的页; 列表右边不再有一条列分隔线; 选中的页只用高亮表示, 不再有虚线焦点框 (以前第一次打开偏好设置或用 `Tab` 切回列表时会出现)

- 文档中英双语: GitHub 首页的 README 改为英文 (中文版是 `README.zh-CN.md`, 发布包里两个都有); Wiki 每页都有英文版 (`en-` 开头的页面), 侧边栏分 English / 中文 两组, 每页开头可以切换语言; `CONTRIBUTING.md` (贡献指南) 也改为英文, 中文版是 `CONTRIBUTING.zh-CN.md`; `SECURITY.md` 本来就有中英文; 更新日志每个版本的概要后面加了一句英文
- 速查表 (`?`) 和偏好设置的帮助 (`F1`) 按界面语言打开 Wiki: 中文界面打开中文页, 其它语言打开英文页

### 修复
- 偏好设置 → 剪贴板历史 里 "也记录图片" 的说明还写着图片存在 `Data\Clipboard`, 改为 "和长条目放在一起" (默认在本机的 `%LOCALAPPDATA%\ALTRun\Clipboard`)
- 搜索时偶尔弹出错误 "Item has no value" (IconCache): 后台检查文件夹图标 / 加载图标的定时器正好在两行代码之间打断上一轮时, 会删除一个已经被处理掉的项; 现在已经处理掉的直接跳过
- 偏好设置开着时用 资源管理器 → 发送到 → ALTRun 添加命令, 偏好设置会被关掉, 没保存的修改也丢了: 现在偏好设置不关, 切到 "自定义命令" 页, 新命令加进列表 (1 个时打开编辑框), 按 确定 / 应用 保存
- 打开偏好设置时焦点在左边的页面列表, `↑` `↓` 切换页面 (以前焦点落在 "常规" 页的第一个选项, 按方向键会不小心改掉双击呼出的设置); `Tab` 的顺序改为 页面列表 → 页面里的选项 → 底部按钮
- 搜索窗口偶尔弹出错误 "Invalid index" (例如从搜索结果打开 SPF2M 时): 画结果行的过程中被同时进行的新搜索换掉了结果列表, 现在先取出这一行的结果再画
- PT Tools: 改第一组的 Span Width 时, BRC Area 的 Span Width 会跟着变, 但钢筋网面积 (Top / Bottom Mesh Area) 没有重算; 现在钢筋网面积和 "+ Rebar" 一起更新
- 关掉一台显示器后, 呼出搜索窗口卡在显示的过程中 (2 分多钟, 重新打开显示器才恢复), 之后热键和托盘图标都打不开: 现在上一次显示超过 3 秒还没完成时, 再按热键会直接重新显示; 调试日志记下卡了多久、卡在哪一步, 以及显示器数量的变化
- 剪贴板历史里的图片和很长的条目 (`Clipboard` 文件夹) 改为只存在这台电脑上 (`%LOCALAPPDATA%\ALTRun\Clipboard`), 不再放进 Data 文件夹: Data 在 OneDrive 等同步盘里时, 每复制一张图片都要上传。`ClipboardHistory.json` 仍在 Data 里照常同步; 第一次运行时自动把原来的文件夹搬过去; 想和以前一样都放在 Data 里 (例如放在 U 盘随身带), 把 `Features.Clipboard.LocalFiles` 设为 0

## [2026.10.05]

选主题改为看缩略图, 新增 4 个主题和繁體中文界面; 新增切换窗口、浏览文件夹、标记多个文件、带参数的自定义命令、Windows 设置页面、脚本扩展、置顶和最近使用; 数据文件夹可以放到同步盘。

Pick themes from thumbnails, 4 new themes and a Traditional Chinese interface; new window switcher, folder browsing, marking several files, custom commands with an argument, Windows Settings pages, scripts, and pinned / recent items; the data folder can live in a synced folder.

### 升级
- **从 2026.10.01 ~ 2026.10.04 升级**: 呼出搜索窗口, 空搜索框下面有一条 "发现新版本: ALTRun 2026.10.05", 按 `Enter` 安装
- **从 2026.09.30.1 ~ 2026.09.30.3 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.10.05", 按 `Enter` 更新
- **从 2026.09.26 ~ 2026.09.30 升级**: 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.10.05.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化: 新的选项 (`Features.Windows`、`Features.Recent`、`Features.Scripts`、`Features.System.SettingsPages`、`Features.Snippets.ExpandExclude`、`Features.Calculator` 的结构计算参数) 启动时自动补上, 默认打开; 界面语言 `"zh"` 照常可用, 保存时写成 `"zh-CN"`
- 一键更新会带上新的 `Resources\Lang\` 语言文件; 手动解压升级时请把整个压缩包解压覆盖, 否则中文和日文界面会显示英文

### 新增
- 偏好设置 → 外观 的主题改为看缩略图选择 (类似 Alfred / Listary): 每个主题按自己的颜色和圆角画出一个简化的迷你搜索窗口 (背景、选中行、文字和高亮色, 结果行带彩色图标), 自定义主题也有; 列表可以滚动, 也可以用方向键选择
- 4 个新的内置主题: 现代深色 (`DarkModern`) 和现代浅色 (`LightModern`, 都是 VS Code 的默认配色)、`Monokai`、`One Dark`
- 繁體中文界面: 偏好设置 → 常规 → 界面语言 选 "繁體中文" (台湾用语, 字体用微软正黑体); 系统是繁体中文 (台湾、香港、澳门) 时 "自动" 也会选它。翻译在 `Resources\Lang\zh-TW.json`
- **带参数的自定义命令**: 目标或参数里写 `{query}`, 输入 "关键字 文字" 时换成后面的文字 (网址里自动编码), 例如 `jira ABC-123` 打开对应的页面、`ping 10.0.0.1` 运行 ping。新安装的默认命令里有 3 个例子 (`ping 10.0.0.1`、`maps 地名`、`docs 文件夹名`); 已有的设置不变, 可以照着 [说明](https://github.com/zhugecaomao/ALTRun/wiki/Commands-and-Snippets-zh) 自己加
- **搜索 Windows 设置的页面**: 输入 "蓝牙"、"显示"、"默认应用"、"Windows 更新" 等直接打开对应的设置页 (40 多个, 中英文名称都能搜); 偏好设置 → 功能 里可以关掉
- **切换窗口**: 输入窗口标题或程序名, `Enter` 切换到已打开的窗口 (最小化的先还原), `→` 可以关闭窗口; `w 关键词` 只搜窗口, `w ` 列出全部 (和 PowerToys 的 Window Walker 一样)
- **置顶和最近使用**: 呼出搜索窗口还没输入时, 列出置顶的项目 (操作面板里 "置顶到空搜索框") 和最近打开的项目 (默认不列, 在 偏好设置 → 搜索窗口 设个数, 例如 5); `Ctrl+Del` 取消置顶 / 从最近使用里去掉
- **剪贴板置顶**: 剪贴板历史里的条目可以置顶 (操作面板里 "置顶"), 一直排在最前面, 不会被新的挤掉, 清空历史时也保留; 置顶的条目图标右下角有一个图钉 (空搜索框里置顶的项目也是)
- **粘贴为纯文本**: 新的系统命令, 把剪贴板内容去掉格式粘贴; 可以在自定义热键里设成 `Ctrl+Shift+V`
- **浏览文件夹**: 输入 `D:\Projects\`、`~\`、`\\server\share\` 这样的路径, 列出文件夹里的内容并按最后一段过滤; `Tab` 进入文件夹 (任何结果里的文件夹都可以), `Backspace` 回到上一级。只高亮文件名里和最后一段匹配的字 (路径里的词不算); 文件夹不存在 (例如没有 D 盘) 时显示 "找不到这个文件夹"; 中文输入法打出的 `D：、` 也可以。偏好设置 → 文件搜索 和 `?` 速查表里有说明
- **标记多个文件**: `Insert` 标记文件或文件夹 (和 Total Commander 一样), `→` 对所有标记的一起操作: 全部打开、复制 / 剪切、复制路径、复制 / 移动到 TC 当前文件夹、添加到自定义命令、移到回收站
- **计算器: 进制和日期**: `255 in hex`、`0xff to dec`、`0b1010` 进制换算; `today + 30 days`、`2026-12-25 - 2w`、`今天 + 3 个月` 日期加减, `2026-12-25 - today` 相差几天
- **脚本扩展**: 把 `.ahk` / `.ps1` / `.bat` / `.py` 脚本放进 `Scripts\` 文件夹就能搜到并运行 (和 Raycast 的 Script Commands 一样); 开头注释里可以写名称、关键字、参数和运行方式 (正常 / 后台显示最后一行 / 后台用记事本显示输出)。偏好设置 → 脚本 里有说明、找到的脚本列表 (双击编辑) 和 "打开脚本文件夹" 按钮 (第一次会建一个示例); 也可以搜索 "打开脚本文件夹"

### 改进
- 界面语言改为语言文件: 英文编译在程序里, 简体中文、繁體中文、日本語是 `Resources\Lang\` 里的 `zh-CN.json`、`zh-TW.json`、`ja.json`。加一种语言只要放一个文件 (写上 `_name` 名称和 `_font` 字体), 偏好设置的语言列表会自动列出; 没翻译的条目显示英文 (繁体先用简体)。设置里以前的 `"zh"` 照常可用, 保存时写成 `"zh-CN"`
- **数据文件夹可以换位置**: 偏好设置 → 高级 → 数据 → 更改位置, 选同步盘 (OneDrive 等) 里的文件夹, 几台电脑共用一份设置; 现在的设置和数据会复制过去, 原来的文件夹保持不变。位置记在默认位置的 `Data\ALTRun.json` 里 (`"DataLocation"`, 可以写 `%OneDrive%\ALTRun` 这样的环境变量), 程序目录里不多出文件
- 程序放在不能写入的文件夹 (例如 `C:\Program Files`) 时, 设置和数据改为保存在 `%APPDATA%\ALTRun\`, 不再保存失败
- 片段自动展开: 可以设置不展开的窗口 (偏好设置 → 片段, 默认是远程桌面、KeePass、KeePassXC), Windows 的密码输入框里也不展开
- 一键更新改用 Windows 自带的 `tar.exe` 解压, 更快, 也不受 PowerShell 策略限制 (没有时仍用 PowerShell)
- 发布流程支持 SignPath 代码签名 (SignPath Foundation 审核通过后自动给 ALTRun.exe 签名)

### 修复
- 一键加日期: 在设置里换了日期格式 (例如 `yyyy-MM-dd`) 后, 再按 `Ctrl+D` 会更新名字末尾的日期, 不再多加一个
- 文件管理器设为 Directory Opus、XYplorer 等时, "打开所在位置" 打开文件所在的文件夹 (以前加了只有 Total Commander 认识的 `/P` 参数)
- 设置和数据文件按 JSON 标准保存: 不带 BOM, 文字里的控制字符 (例如从终端复制的内容) 写成转义形式, 别的工具也能正常读取; 应用索引、文件索引、汇率和更新状态也改为先写临时文件再替换, 写到一半中断不会损坏
- 官网分享链接时显示预览图
- ALTRun 自己的功能换成同一套风格的图标 (`Resources\Icons\`, Windows 10 和 11 上看起来一样): 剪贴板历史的文字条目、剪贴板文字工具和 "粘贴为纯文本" 用剪贴板图标 (以前是黑白的文件图标); 片段和 "存为片段" 用片段图标; 计算器结果、PT Tools 和 SPF2M 用计算器图标; `?` 速查表用帮助图标; "置顶 / 取消置顶" 操作用和结果上一样的图钉; "关于" 和 "检查更新" 用 ALTRun 的程序图标
- 计算器的结构计算可以设置参数 (以前写死在程序里): 保护层 (默认 40 mm)、最大间距 (默认 300 mm)、钢筋直径 (默认 13 / 16 / 20 / 25 / 32) 和前缀 (默认 H)。新的 偏好设置 → 计算器 页面, 货币换算的开关也移到这里; 一根钢筋的面积改为按 π d² / 4 计算
- 偏好设置 → 搜索窗口: "空搜索框" 单独一节 (使用提示、显示几个最近使用的项目), 搜索历史另起一节; 功能页的 "置顶和最近使用" 英文标签显示正确 (以前 `&` 显示成了下划线)
- 操作后的提示 (例如 "已置顶"、"已复制") 显示在搜索窗口所在的屏幕上; 没有打开搜索窗口时的提示 (片段展开等) 按 "窗口显示在" 的设置选屏幕。以前搜索窗口一隐藏, 提示就跑到鼠标所在的屏幕
- 打字很快时偶尔出现窗口有好几行高、结果却是空白的情况 (前一个字的搜索比后一个字慢, 两次搜索交叉): 过时的搜索结果不再显示, 更新列表时不会被打断, 之后再补画一次
- 启动后呼出搜索窗口时有时卡住 (托盘图标在, 但热键和点击都没反应, CPU 一直占用一个核): 窗口命令之后不再默认等 100 ms (等待期间嵌套处理消息时遇到不断的重画消息会一直等下去); 显示窗口的过程中再按热键不会重入; 写设置等数据文件时被 OneDrive 等同步盘或杀毒软件暂时占用会重试; 启动时的错误提示总在最前面
- 调试日志: 启动完成后每条马上写入 (以前攒够 60 条才写, 程序卡住被强制结束时最后的记录会丢失); 每条一行, 行尾统一 CRLF; 呼出搜索窗口和空搜索框里较慢的部分也记录耗时, 启动后 1 分钟内记下呼出窗口的每一步和加载的图标
- 偏好设置里的 "打开数据文件夹" 用设置的文件管理器 (例如 Total Commander) 打开, 不再总是用资源管理器

## [2026.10.04]

窗口隐藏后自动切回原来的输入法; 偏好设置的 "关于" 加上官网链接。

The previous input method comes back automatically when the window hides; the "About" section of Preferences links to the website.

### 升级
- **从 2026.10.01 ~ 2026.10.03 升级**: 呼出搜索窗口, 空搜索框下面有一条 "发现新版本: ALTRun 2026.10.04", 按 `Enter` 安装
- **从 2026.09.30.1 ~ 2026.09.30.3 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.10.04", 按 `Enter` 更新
- **从 2026.09.26 ~ 2026.09.30 升级**: 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.10.04.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化 (新的 `General.RestoreInput` 启动时自动补上, 默认打开)

### 改进
- "显示窗口时切换到英文输入法" 下面加了子选项 "窗口隐藏后切回原来的输入法" (默认打开): 回到别的程序时还是呼出前的输入法 (例如中文输入法), 不用再手动切换。只在所有程序共用一个输入法时 (Windows 默认) 才切回; 打开了 "允许我为每个应用窗口使用不同的输入法" 时别的程序本来就不受影响 (`General.RestoreInput`)
- 偏好设置 → 高级 的 "关于" 里加上官网链接 (https://zhugecaomao.github.io/ALTRun/); Scoop 和 winget 清单的主页也改为官网

## [2026.10.03]

内置命令可以从搜索结果里删除; 新增紧凑午夜主题; 自定义命令等列表加了筛选框; 匹配高亮的颜色跟着主题走; 修复呼出窗口后第一个字延迟、输入时字距跳动和结果区闪一下。

Built-in commands can be removed from the search results; new Midnight Compact theme; filter boxes for custom commands and other lists; the match highlight color follows the theme; fixed the delay on the first character after opening the window, jumping letter spacing while typing, and a flash in the results.

### 升级
- **从 2026.10.01 ~ 2026.10.02 升级**: 呼出搜索窗口, 空搜索框下面有一条 "发现新版本: ALTRun 2026.10.03", 按 `Enter` 安装
- **从 2026.09.30.1 ~ 2026.09.30.3 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.10.03", 按 `Enter` 更新
- **从 2026.09.26 ~ 2026.09.30 升级**: 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.10.03.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化 (新的 `Features.System.Hidden` 启动时自动补上)

### 新增
- 内置命令 (系统命令、Windows 工具等) 也能在搜索结果里按 `Ctrl+Del` 删除 (右键 → 删除 也可以), 只是不在搜索结果里显示, 热键里照样能用; 删除的命令列在 偏好设置 → 功能 → "已删除的命令", 删掉一行即可恢复
- 新的内置主题 "紧凑午夜" (`MidnightCompact`): 和午夜一样的配色, 字号、行高小一些, 图标 24 px
- 偏好设置里自定义命令、文字片段、网页搜索、自定义热键的列表右下角加了筛选框: 输入名称、路径、关键字里的词, 只显示匹配的项目 (几个词用空格分开, 都要出现)

### 改进
- 匹配高亮更醒目, 颜色跟着主题走: Dark / Dark Compact、Midnight 用更亮更饱和的蓝色, 选中行用青蓝色; Tokyo Night 用青色, Catppuccin 用紫色, Ocean 用霜蓝色 (选中行用黄色), Gruvbox 用橙色; 其它主题的高亮色也稍微加深、加饱和

### 修复
- 内置的 "设备和打印机" 没有图标: 它在控制面板下面, 以前的路径在桌面这一层找不到它。只写 `::{CLSID}` 的自定义命令也一样, 找不到时再到控制面板下面找
- 打开了 "打开窗口时保留上一次的搜索" 时, 呼出窗口偶尔结果区会白一下或闪一下: 窗口隐藏期间的重画请求会被丢掉, 以前是显示出来、拿到焦点、切换输入法之后才重画结果。现在先让窗口在屏幕上不可见, 画好整个窗口再露出来
- 输入时高亮的字和后面的字之间的间隔会跟着变 (例如 `We` → `Wei` 时 "Western" 的字距跳动): 以前每段文字分开量宽度再拼起来, 而且有高亮和没有高亮用两种画法, 都会差 1 像素左右; 现在每个字的位置都按整个标题一次量出来, 有没有高亮都用同一种画法
- 打开了 "打开窗口时保留上一次的搜索" 时, 呼出窗口后马上输入, 第一个字会延迟或丢失: 以前先把上次的搜索重新搜一遍再显示窗口, 这几十毫秒里按的键还在原来的程序里。现在输入框和结果都还是隐藏时的样子, 直接原样显示、拿到焦点并全选文字, 不再重新搜索; 输入新的文字时才搜索 (实测从按热键到能输入, 由约 30 ~ 80 ms 缩短到约 15 ms)

## [2026.10.02]

搜索结果高亮匹配的字; 新增 6 个内置主题; 紧凑主题和高 DPI 下的图标不再有锯齿。

Matched characters are highlighted in the results; 6 new built-in themes; no more jagged icons in compact themes and at high DPI.

### 升级
- **从 2026.10.01 升级**: 呼出搜索窗口, 空搜索框下面有一条 "发现新版本: ALTRun 2026.10.02", 按 `Enter` 安装
- **从 2026.09.30.1 ~ 2026.09.30.3 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.10.02", 按 `Enter` 更新
- **从 2026.09.26 ~ 2026.09.30 升级**: 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.10.02.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化。自己做的主题没写 `Highlight` / `SelectedHighlight` 时从 `Base` 主题继承

### 新增
- 6 个内置主题: Tokyo Night、Dracula、Catppuccin Mocha、Gruvbox 深色、Solarized 浅色 (常见编辑器配色), 以及和紧凑深色对应的紧凑浅色 (`LightCompact`)
- 搜索结果的标题里高亮和输入匹配的字 (类似 Listary): 连续出现的部分、单词首字母 (`vsc` → **V**isual **S**tudio **C**ode)、拼音首字母 (`jsb` → **记事本**) 都会标出。颜色由主题的 `Highlight` / `SelectedHighlight` 决定, 每个内置主题都配好了; 靠关键字、路径、片段正文匹配到的结果标题不变

### 改进
- 图标不是 Windows 自带的尺寸时 (紧凑主题的 28 px、显示缩放 125% / 175% 等) 不再有锯齿: 先取不小于需要尺寸的图标, 再用高质量的平滑缩放缩到实际大小后缓存。以前是取 32 px 的图标交给 Windows 直接压缩, 斜线和圆边会出现锯齿。正好是 16 / 32 / 48 px 时和以前一样

## [2026.10.01]

文字片段也能按正文里的词搜到, 编辑片段的窗口加了说明; 更新提示改用常见软件的写法。

Snippets can be found by words in their text, and the snippet editor explains each field; update notices use the wording common software uses.

### 升级
- **从 2026.09.30.1 ~ 2026.09.30.3 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.10.01", 按 `Enter` 更新
- **从 2026.09.26 ~ 2026.09.30 升级**: 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.10.01.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化 (新增的 `Features.Snippets.SearchText` 自动用默认值)
- 以前为了能搜到而把整句话写成关键字的片段: 现在可以把关键字改短 (例如 `pq`), 名称写成容易想到的几个词, 正文里的词照样能搜到, 也能自动展开

### 新增
- 文字片段也搜索正文: 输入 3 个字符以上时, 正文里包含每个词的片段也会列出, 排在名称、关键字匹配的后面 (不做模糊匹配, 避免命中一大堆)。偏好设置 → 文字片段 → 搜索 "也搜索片段正文" 可以关掉 (`Features.Snippets.SearchText`)
- 编辑文字片段的窗口里, 名称、关键字、正文、自动展开下面都加了灰色说明, 正文下面列出可以用的占位符

### 改进
- 更新提示的文字参照常见软件的写法: 搜索窗口里是 "发现新版本: ALTRun x", 下面一行是 "当前版本 y · Enter 安装更新 · → 更新说明、跳过此版本"; 手动检查的对话框标题改为 "ALTRun 有可用的更新", 按钮是 安装更新 / 更新说明 / 稍后
- 操作面板 (`→`) 右侧的说明按实际宽度显示, 不再只显示一截 (例如 "复制文件" 旁边的 "然后在 TC / 资源管理器里粘贴"、"跳过此版本" 旁边的说明)
- 片段关键字太长 (前缀加关键字超过 40 个字符) 或有空格、又要自动展开时, 保存前提示; 这样的关键字不再注册, 调试日志里不再每次启动都报错
- 浏览器书签改为在后台每 30 秒检查一次有没有变, 不再在打字时重新读取 (以前书签文件变了之后的第一次搜索会慢 20 ~ 30 ms)
- 调试日志里启动耗时最大的一段拆成 搜索窗口 / 托盘和热键 / 片段和扩展 / 快捷方式 四段记录

### 修复
- 操作面板的 "属性" 对网络盘上的文件夹等打不开 (提示 "Failed attempt to launch program or document"): 改用和资源管理器一样的方法打开属性窗口; 应用商店应用没有属性窗口, 不再显示这一项

## [2026.09.30.3]

关掉开机自动启动等设置时不再删掉用户自己建的快捷方式 (#113); 通知和任务管理器里显示的程序名改为 `ALTRun`。

Turning off "Launch at login" and similar settings no longer deletes shortcuts you created yourself (#113); notifications and Task Manager show the program name as `ALTRun`.

### 升级
- **从 2026.09.30.1 / 2026.09.30.2 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.09.30.3", 按 `Enter` 更新
- **从 2026.09.26 ~ 2026.09.30 升级**: 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.30.3.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化。Windows 会缓存程序名, 通知里的新名字可能要重新登录后才显示

### 改进
- Windows 通知顶部、任务管理器、启动应用列表里显示的名称改为 `ALTRun`: 以前 exe 的 "文件说明" 写成了 "ALTRun - An effective launcher for Windows", Windows 把它当成程序名显示 (宣传语移到 exe 的 "备注" 里)

### 修复
- 关掉 "开机自动启动" / "添加到开始菜单" / "添加到发送到菜单" 时, 以前会删掉那个位置上所有叫 `ALTRun.lnk` 的快捷方式, 包括用户自己建的; 现在只删 ALTRun 自己建的 ([#113](https://github.com/zhugecaomao/ALTRun/issues/113))

## [2026.09.30.2]

偏好设置里内容较多的列表加高到 4 行, 竖向滚动条能显示滑块。

Longer lists in Preferences are 4 rows tall, so the vertical scroll bar shows its thumb.

### 升级
- **从 2026.09.30.1 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.09.30.2", 按 `Enter` 更新
- **从 2026.09.26 ~ 2026.09.30 升级**: 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.30.2.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化

### 改进
- 偏好设置里原来只有 2 ~ 3 行的列表 (应用搜索 → 文件夹、隐藏的应用; 对话框跳转 → 其它对话框、不生效的窗口、不自动跳转的对话框; 一键加日期 → 备注框的生效窗口) 改为 4 行: 以前内容多时竖向滚动条只放得下上下两个箭头, 看不到滑块

## [2026.09.30.1]

自动检查更新更及时 (启动时和之后每 6 小时检查), 偏好设置 → 文件搜索 的 "文件类型" 输入框加高。

Update checks are more timely (at startup and every 6 hours after); the "File types" box in Preferences → File Search is taller.

### 升级
- **从 2026.09.26 ~ 2026.09.30 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.09.30.1", 按 `Enter` 更新; 没有看到的话, 托盘图标 → 检查更新 (2026.09.26 ~ 2026.09.28 是弹窗里选 "立即更新")。用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.30.1.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置和数据都保留, 设置文件的格式没有变化。今天第二次发布, 版本号是 `2026.09.30.1` (同一天再发布时在日期后面加 `.1`、`.2`)

### 改进
- **自动检查更新更及时**: 以前每 24 小时才检查一次, 前一天晚上发布的版本, 第二天开机后可能要过大半天才提示。现在启动 1 分钟后, 离上次检查满 1 小时就检查 (改完设置重新载入不会反复检查), 一直开着时每 6 小时检查一次
- 偏好设置 → 文件搜索 → "文件类型" 的输入框加高到 7 行, 默认的几种类型都能看到; 所有多行输入框 (应用程序的文件夹、隐藏的应用、剪贴板忽略的程序等) 加上竖向滚动条, 内容多时能看出来还有更多行
- 偏好设置 → 文件搜索 的说明文字: "文件关键字" (`open 报告`) 搜的是文件和文件夹 (以前写成 "只搜文件"); "文件类型" 下面注明只搜文件夹用上面的 "文件夹关键字"

## [2026.09.30]

打开 / 保存对话框下面自动出现文件夹面板 (和 Listary 的 Quick Switch 一样), 选中内容直接调出操作 (和 Alfred 的 Universal Actions 一样), 剪贴板历史记录文件和图片, 浏览器书签、单位 / 货币换算, 读取设置和索引快了很多。

A folder panel appears below Open / Save dialogs automatically (like Listary's Quick Switch), actions on selected content (like Alfred's Universal Actions), clipboard history records files and images, browser bookmarks, unit / currency conversion, and much faster loading of settings and indexes.

### 升级
- **从 2026.09.29 升级**: 呼出搜索窗口, 空搜索框下面有一条 "更新 ALTRun 到 2026.09.30", 按 `Enter` 更新 (或托盘图标 → 检查更新)
- **从 2026.09.26 ~ 2026.09.28 升级**: 发现新版本时选 "立即更新" (或托盘图标 → 检查更新), ALTRun 会自己下载安装
- 用 Scoop 安装的用 `scoop update altrun`
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.30.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 设置、自定义命令、剪贴板历史和学习记录都保留, 设置文件的格式没有变化 (新的设置自动用默认值)。对话框文件夹面板默认打开, 不需要的话在 偏好设置 → 对话框面板 关掉

### 新增
- **选中内容的操作** (和 Alfred 的 Universal Actions 一样): 在任何程序里选中文字、文件或网址, 按 `Ctrl+Alt+\` (偏好设置 → 通用 可以改), 直接打开它们的操作面板: 文字可以复制、用各个搜索引擎搜索、存为片段、计算, 或者转成大写 / 小写 / 排序 / 简繁等之后替换回原来的程序; 文件可以打开、显示位置、复制路径、添加到自定义命令。取内容时临时借用剪贴板, 之后还原, 不记进剪贴板历史; 终端窗口里用 `Ctrl+Insert` 复制, 不会中断正在运行的程序
- **浏览器书签**: 直接输入书签名称就能找到 (排在应用和命令后面, 最多 8 条), `bm 关键词` 只搜书签, 也按网址的域名匹配。读 Chrome、Edge、Brave、Vivaldi 所有用户配置的书签 (Firefox 暂不支持), 书签有变化时自动重新读取。可以在 偏好设置 → 功能 关闭
- **单位换算**: `10 km in mi`、`100 f to c`、`20 MPa in psi`、`300 kN to kip`、`3 亩 in m2`、`1 GB to MB`... 长度、质量、面积、体积、速度、时间、数据、压强 / 应力、力、能量、功率、温度, 支持中文单位名称
- **货币换算** (默认关闭): `100 usd to sgd`、`100 美元 to 人民币`。在 偏好设置 → 功能 打开后, 每天从 frankfurter.dev 下载一次央行参考汇率 (这是 GitHub 之外唯一会访问的网站)
- **片段占位符**: `{date:yyyy-MM-dd}`、`{time:HH:mm:ss}` 自定格式; `{date+7}`、`{date-1:dd.MM}` 前后几天; `{clipboard:1}` 剪贴板历史里的前一条; `{uuid}`
- **媒体控制**: 系统命令 播放 / 暂停、下一首、上一首、停止播放 (也可以设成自定义热键)
- **剪贴板历史记录文件和图片**: 复制的文件按文件显示 (一个文件时可以打开、显示位置, 多个时显示文件名), `Enter` 粘贴回去还是文件; 截图、网页图片等存成 PNG (`Data\Clipboard\`, 默认最多 50 张, 只在保存历史时记录), 列表里显示缩略图和尺寸, `Enter` 粘贴图片。`clip 图片` 只看图片
- **连续复制合并** (默认关闭): 快速按两次 `Ctrl+C`, 把这次复制的文字接到上一条后面, 剪贴板里也是合并后的文字 (和 Alfred 的 Merging 一样)。在 偏好设置 → 剪贴板历史 打开
- **对话框文件夹面板** (和 Listary 的 Quick Switch 窗口一样): 打开 / 保存对话框一出现, 正下方自动贴一个同宽的面板, 点一个文件夹就跳过去, 不用记热键; 上面的搜索框还能搜索文件夹和文件 (Everything / 内置索引), 选中文件时跳到它所在的文件夹。跳转时文件名框里原来的文件名 (另存为时程序预填的名字) 会保留。列出每个 Total Commander 窗口的两个面板、打开的资源管理器窗口和最近用过的文件夹 (Windows 的 "最近使用的项目"); 面板不抢焦点, 回到对话框时刷新。键盘操作: 在对话框里按 `Ctrl+Shift+G`, 光标跳到面板的搜索框, `↑` `↓` 选择, `Enter` 跳转 (没有打开自动显示时临时显示面板)
- **按文件类型搜索**: `doc 报告`、`pic logo`、`cad 平面图`、`zip`、`video`、`audio`、`exe`; 类型和扩展名可以在 偏好设置 → 文件搜索 → "文件类型" 修改
- **更多文件操作** (操作面板): 打开方式、复制文件 / 剪切文件 (到 TC 或资源管理器里粘贴)、复制 / 移动到 TC (或资源管理器) 当前的文件夹 (Windows 自己的复制, 有进度、重名询问、可以撤销)、移到回收站
- **双击 Ctrl / Shift 呼出** (和 Listary 一样, 默认不用): 偏好设置 → 通用 → "双击呼出"

### 改进
- **对话框文件夹面板**:
  - 颜色跟随 ALTRun 的主题 (深色主题下面板也是深色, 选中行用主题的选中色);
  - 对话框改变宽度时面板跟着变;
  - 搜索框里用中文输入法按 `Enter` 上屏时不再直接跳转;
  - 新设置 "搜索框搜索": 只搜文件夹 (默认) / 文件夹和文件;
  - 面板的设置单独放在 偏好设置 → 对话框面板 这一页; 有了面板之后, 不再修改对话框的标题栏 (以前会在标题后面加上热键提示)。
- **偏好设置的布局**:
  - 成对的设置右边一列对齐 (例如 通用 → "界面语言" 和上面的 "第二个呼出热键" 对齐, 宽度也一样);
  - 外观页的 "主题"、"窗口显示在" 下拉框和下面的按钮一样宽;
  - 对话框跳转页的两个热键框一样宽;
  - 比较拥挤的两页分开: "对话框面板" 单独一页; Everything 的设置从 "文件搜索" 挪到 "文件索引" 页, 这一页改名为 "搜索来源"。
- **文件搜索找不到同名文件夹**: 文件和文件夹一起搜时, 如果同名的文件很多 (例如 `plans` 文件夹里有几百个 `plans_xxx.dwg`), 名字完全相同的文件夹可能排不进结果, 要写 `folder:plans` 才出来。现在用 Everything 时另外单独取一次文件夹, 同名的文件夹排在最前面。
- 对话框跳转和文件夹面板读取 TC 的目录: 以前临时借用剪贴板 (让 TC 把路径复制到剪贴板再读出来), 每次打开对话框 Windows 的剪贴板历史 (`Win+V`) 里都会多出几条路径; 现在直接用 TC 的 `WM_COPYDATA` 接口问 TC 要路径, 不再碰剪贴板 (需要 TC 8.0 以上)
- **读取设置和索引快了很多**: JSON 读取以前随文件大小平方变慢 (AutoHotkey 按值传字符串时会整段复制): 140 KB 的设置文件要 1.1 秒, 6000 条路径的文件索引要 9 秒, 3 万条要几分钟。现在是线性的: 同样的设置文件约 50 ms, 3 万条路径约 0.35 秒。启动、重新载入、剪贴板历史和学习记录的读取都受益
- 启动时 Everything 正在运行的话, 不再读取和扫描内置文件索引 (最多 3 万条, 用不上), 等真的要用时再读
- 图标缓存最多 1500 个, 超过时去掉最久没用的: ALTRun 常常连续运行几周, 图标句柄不再只增不减
- 剪贴板历史里超过 4000 字的条目单独存成 `Data\Clipboard\*.txt`, 每次复制时不用把很长的文字重新写一遍
- 调试日志 (偏好设置 → 通用 → 写入调试日志) 里记录启动各阶段和超过 30 ms 的搜索用了多少毫秒, 方便找出慢在哪里 (不记输入的文字)

### 修复
- 编辑自定义命令时, 类型选 "文件夹" 后点目标旁边的 "浏览", 以前只能选文件, 现在选择文件夹
- 对话框文件夹面板: 程序自己关掉对话框时 (光标还在面板的搜索框里), 面板不再留在屏幕上; 点一项时如果没能切回对话框, 不再把路径打到别的窗口里
- 书签: 浏览器正在写书签文件时读取失败, 以前要等下次书签有变化才重新读, 现在下次搜索时就重新读
- 热键录制框: 关掉偏好设置之后, 以前记着的框没有清理, 窗口句柄被重新使用时在别的控件上点鼠标中键可能被当成录制热键

## [2026.09.29]

热键直接按键录制 (不用再写 `!Space`), 检查更新和 Alfred 一样不再弹窗, 新版本显示在搜索窗口里。

Hotkeys are recorded by pressing the keys (no more writing `!Space`); like Alfred, update checks no longer pop up a window, and new versions appear in the search window.

### 升级
- **从 2026.09.26 ~ 2026.09.28 升级**: 发现新版本时选 "立即更新" (或托盘图标 → 检查更新), ALTRun 会自己下载安装; 用 Scoop 安装的用 `scoop update altrun`。设置、自定义命令和学习记录都保留, 设置文件的格式没有变化
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.29.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 这次仍是旧版本在启动时弹窗提示; 升级之后, 以后的新版本会显示在搜索窗口里 ("更新 ALTRun 到 x", 按 `Enter` 更新)

### 改进
- **热键直接按键录制** (和 Alfred、PowerToys 一样): 偏好设置里的热键框显示 `Alt+Space`、`Ctrl+Alt+C` 这样的写法, 不用再写 AutoHotkey 的 `!Space`。点一下框, 按下想要的组合键就记下来; `Esc` 取消, `Backspace` 清除。录制时 ALTRun 自己的热键暂停, `Alt+Space`、`Win+E` 这类组合也不会触发系统的功能。单独的字母、空格等会影响打字, 要加上 Ctrl / Alt / Win。用于呼出热键、第二个呼出热键、剪贴板历史、对话框跳转、一键加日期和自定义热键
  - 自定义热键: 在框里点鼠标中键或侧键录成鼠标热键; `~` 改成复选框 "保留按键原来的功能"; 列表里显示 "Ctrl+Alt+P"、"鼠标中键"
  - 保存时两个全局热键相同 (例如呼出热键和剪贴板历史都是 `Ctrl+Alt+C`) 会先提示
  - 设置文件里仍然是 AutoHotkey 的写法, 格式不变
  - 通过远程桌面 (Chrome Remote Desktop 等) 控制电脑时也能录制; 录制时关掉偏好设置, ALTRun 的热键照常可用
- **检查更新和 Alfred 一样, 不再弹窗**: 以前每次启动时检查, 有新版本就弹出对话框 (开机自启时很打扰)。现在在后台每天检查一次 (开机 1 分钟后, 之后每小时看一下是否满 24 小时, 一直开着也能及时发现), 有新版本时呼出搜索窗口, 空搜索框下面就有一条 "更新 ALTRun 到 x": `Enter` 立即更新, `→` 查看更新内容或跳过这个版本; 搜索 "更新" / `update` 也能找到。检查时间和跳过的版本记在 `Data\Update.json`。托盘菜单的 "检查更新" 仍然直接弹出结果
- 用 Scoop / winget 安装时, 搜索窗口里的更新提示按 `Enter` 复制升级命令; 运行源码 (`ALTRun.ahk`) 时提示用 `git pull` 更新
- 偏好设置 → 通用: "启动时检查更新" 改名为 "自动检查更新"

## [2026.09.28]

偏好设置补全 (对话框跳转、一键加日期、文件索引各有一页), 更多默认示例, `Alt+R` 第二热键, `F1` 关于; 自定义命令支持 `ms-settings:` 等链接。

Preferences completed (dialog jump, date stamp and file index each have a page), more default examples, `Alt+R` second hotkey, `F1` for About; custom commands support links such as `ms-settings:`.

### 升级
- **从 2026.09.26 / 2026.09.27 升级**: 发现新版本时选 "立即更新" (或托盘图标 → 检查更新), ALTRun 会自己下载安装; 用 Scoop 安装的用 `scoop update altrun`。设置、自定义命令和学习记录都保留, 设置文件的格式没有变化
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.28.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 新的默认示例 (自定义命令、文字片段) 和 `Alt+R` 第二热键只用于新安装; 已有的设置不会改动, 想用 `Alt+R` 可以在 偏好设置 → 通用 → "第二个呼出热键" 里设置

### 新增
- **更多默认示例** (新安装时): 自定义命令每种类型都有示例 (记事本、编辑 hosts 文件、下载文件夹、ping、Google 地图、Windows 更新...); 文字片段有日期时间、粘贴为纯文本、写邮件常用的几段 (感谢、附件、约会议、签名) 和地址
- **偏好设置里能改的设置更多了** (以前只能在 ALTRun.json 里改):
  - 新的 "文件索引" 页: Everything 没有运行时的内置索引 (文件夹、深度、排除、最多条数、刷新间隔)
  - 文件搜索: 最少字数; 剪贴板历史: 最长字数; 文字片段: 粘贴后的等待时间; 功能: 帮助 (?) 的开关
- **对话框跳转** 有了单独的一页: 生效的窗口 ("Windows 标准对话框" 复选框 + 其它对话框, 例如 WPS 的 `ahk_class Qt5QWindowIcon`)、不生效的窗口、不自动跳转的对话框 (新的 `AutoSwitchExclude`)
- **一键加日期** (原 "Ctrl+D 加日期", 热键可以改) 有了单独的一页: 重命名和备注两种场景各自的热键和生效的窗口列表
- 搜索窗口里按 `F1` 打开 "关于 ALTRun" (和 `F2` ~ `F4` 一样是内置的, 帮助速查表 `?` 里也列出了 `F1` 和 `F4`)
- 自定义热键的窗口填 `ALTRun` 表示只在 ALTRun 的搜索窗口里生效
- 自定义命令的类型 "网址" 改名为 "网址 / 链接": 也可以填 `ms-settings:windowsupdate`、`mailto:` 这样的链接, 系统设置链接显示齿轮图标
- 偏好设置的自定义命令列表里, "目标" 一列同时显示参数 (例如 `cmd.exe /k ipconfig /all`)

### 改进
- 第二个呼出热键默认是 `Alt+R` (新安装时; 已有的设置不变)
- 文件管理器的说明里加上 Total Commander 带参数的例子 (`/O /T /S`)
- 系统命令 "关于 ALTRun" 改为打开偏好设置的高级页 (版本、项目主页、检查更新), 不再是一个简单的对话框
- 自定义命令编辑窗口的提示改用通用的例子
- 使用统计里的 "Ctrl+D 加日期" 改名为 "一键加日期", 和偏好设置的页面名称一致
- README 和 Wiki 重新整理: 开头加上 "为什么选择 ALTRun", 补充一键更新、Scoop / winget、三种界面语言的说明; 安全策略写明联网只有检查更新和一键更新 (只访问 GitHub, 下载后核对 SHA256); 常见问题加上 "会联网或收集数据吗"、"怎样升级"

## [2026.09.27]

日语界面、使用统计、ALTRun 自己的程序图标; 偏好设置重新排版, 设置文件移到 `Data\`, 打字更跟手。

Japanese interface, usage statistics, ALTRun's own program icon; Preferences redesigned, the settings file moved to `Data\`, and typing feels more responsive.

### 升级
- **从 2026.09.26 升级**: 发现新版本时选 "立即更新" (或托盘图标 → 检查更新), ALTRun 会自己下载安装; 用 Scoop 安装的用 `scoop update altrun`。第一次启动时设置文件自动从程序目录移到 `Data\ALTRun.json`, 设置、自定义命令和学习记录都保留
- **从 2026.09.25 及更早的版本升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.27.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`; 从 2.x 升级见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)
- 以后要退回旧版本时, 请先把 `Data\ALTRun.json` 移回程序目录

### 新增
- **使用统计** (和 Alfred 的 Usage 一样): 偏好设置 → 使用统计, 显示今天 / 最近 7 天 / 最近 30 天 / 总共的使用次数、最近 30 天每天的柱状图、每个功能的次数和占比。只记录次数, 不记录输入和打开的内容, 保存在 `Data\Usage.json`
- **日语界面** (感谢 [@coolvitto](https://github.com/coolvitto), [#85](https://github.com/zhugecaomao/ALTRun/pull/85)): 偏好设置 → 通用 → 界面语言选 "日本語"; 日文 Windows 上选 "自动" 时直接使用日语, 字体用 Yu Gothic UI
- **新的内置主题 "紧凑深色" (DarkCompact)**: 和深色一样的配色, 字号和行高小一些, 一屏显示更多结果
- **ALTRun 自己的程序图标**: ALTRun.exe、托盘、窗口、开始菜单 / 开机启动 / "发送到" 快捷方式都用新的图标 (`Resources\ALTRun.ico`), 不再是 AutoHotkey 的绿色 H

### 改进
- **偏好设置界面更整齐** (和 Alfred / Listary 一样的两列表单): 左列是右对齐的标签, 同一页的输入框、下拉框、复选框和按钮都从同一条竖线开始, 每页的左列宽度按这一页的标签长短决定 (不再整体偏右); 复选框按组加标签 (启动、系统集成、更新...); 输入框统一为短 / 中 / 长三种宽度, 按钮统一尺寸; 分节标题下加一条细线
- 偏好设置的页面分节排列 (粗体标题 + 细线):
  - 搜索窗口: "窗口"、"输入"、"提示和历史"
  - 外观: "主题"、"大小"、"窗口位置"; 两个主题按钮并排, 窗口宽度和结果行数放在同一行
  - 功能: 下面加 "功能选项" 一节; 终端前缀和终端程序放在同一行
  - 应用搜索: "索引范围"、"搜索结果"
  - 文件搜索: "开始文件搜索"、"搜索结果"、"Everything"、"内置索引", 标签更短, 不再排到页面底边
  - 文字片段: 列表下面加 "选项" 一节; 网页搜索: 列表变矮, "兜底搜索" 的标签精简; 扩展功能: 两个热键放在同一行
  - 高级: 上方是程序图标、版本和项目链接 (和下面的按钮对齐), 下面是 "设置和数据" 和 "重置" 两节
- 偏好设置窗口高一些, 每页更宽松; 自定义命令列表的 "类型" 一列显示中文
- 偏好设置的左列按标签文字的实际宽度加宽 (日语等较长的标签不再换行、不和输入框重叠); 同一行放不下的两个设置自动换到下一行
- **提示信息更好看**: 操作后的提示 (已复制、已清空...) 改为跟随主题颜色和字体的圆角提示框, 固定显示在搜索窗口下方 (窗口已关闭时在屏幕中间偏下), 淡入淡出, 不再是位置不固定的黄色提示框。后台发生的事 (更新完成、导入或升级设置、索引重建完成、通过 "发送到" 添加命令) 改用 Windows 通知, 之后还能在通知中心看到 (隐藏了托盘图标时仍用提示框)
- **打字更跟手**: 启动后在后台预先算好自定义命令和应用的搜索数据 (名称、拼音首字母、目标路径)。以前启动后第一次输入要先算几百毫秒 (几百条命令时明显卡一下), 现在第一个字符和之后一样快
- 普通文件夹用系统的通用文件夹图标, 不再逐个读取 (自定义命令里文件夹很多时更流畅); 有自定义图标的文件夹 (desktop.ini) 和磁盘根目录仍显示自己的图标
- 后台加载图标每次最多占用 10 ms (以前 30 ms), 打字时更不容易被打断; 搜索窗口开着时不写学习记录和使用统计, 等窗口关闭后再保存

### 修复
- 大字显示 (Large Type) 和操作提示遇到很长的文字时报错 ("has no method named Destroy")

### 变更
- **设置文件移到 `Data\` 文件夹**: `ALTRun.json` 从程序目录移到 `Data\ALTRun.json`, 和索引、学习记录、剪贴板历史放在一起, 程序目录里只剩程序文件。升级后第一次启动时自动移动 (连同 `ALTRun.v*.backup.json` 升级备份), 并提示一次; 用 Scoop 安装的也一样, 移到 persist 里的 `Data\`。以后退回旧版本前, 请先把 `Data\ALTRun.json` 移回程序目录
- README 和 Wiki 的截图改为英文界面, 演示数据换成通用的示例内容

## [2026.09.26]

一键更新, SPF2M 束线型直接计算 (不再需要 DOSBox), 可以用 Scoop 安装。

One-key updates, SPF2M tendon profiles calculated directly (no DOSBox needed), installation with Scoop.

### 升级
- **从 2026.09.25 / 2026.09.24 / 2026.09.23 升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.26.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`。设置、自定义命令和学习记录都保留。`Resources\` 里旧的 `DOSBox.exe`、`SDL.dll`、`SDL_net.dll`、`SPF2M.exe`、`Run.bat` 已经不用了, 可以删掉
- **这是最后一次需要手动升级**: 从这个版本开始, 发现新版本时选 "立即更新" 即可, ALTRun 会自己下载安装 (用 Scoop 安装的用 `scoop update altrun`)
- **从 2.x (v2026.08.12 及更早) 升级**: 步骤相同, 第一次运行时自动导入旧的 `ALTRun.ini`, 见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)

### 新增
- **一键更新**: 发现新版本时可以选择 "立即更新", ALTRun 自己下载新版本、核对 SHA256、替换程序文件并重新启动, 设置和数据都保留; 出错时原来的程序保持不变。也可以用命令行 `ALTRun.exe -Update`。从这个版本开始生效 (升级到这个版本还需要手动一次)
- **SPF2M 束线型直接计算**, 不再需要 DOSBox: PT 工具箱的 SPF2M 窗口输入参数后立即显示各支架处的高度, 可以一键复制到 Excel。结果和原来的 SPF2M.EXE 完全一致 (139 组、1100 多个数值逐个比对)。另外可以指定最小曲率半径、反弯点距离和支架间距; SPF2M 会直接退出或什么都不显示的情况, 这里会给出说明
- **用 Scoop 安装**: `scoop bucket add altrun https://github.com/zhugecaomao/ALTRun`, 然后 `scoop install altrun`; 以后 `scoop update altrun` 升级, 设置、数据和自定义主题都保留。winget 清单也已准备好, 等官方仓库收录后可以 `winget install zhugecaomao.ALTRun`
- 用 Scoop / winget 安装时, "检查更新" 发现新版本会给出对应的升级命令

### 改进
- 右键 → 发送到 → ALTRun: 选中 1 个文件 / 文件夹时弹出编辑对话框 (名称、类型、目标已填好, 可以改名称、加关键字, 取消则不添加); 选中多个时全部直接添加, 已经有的命令不重复添加
- 编辑自定义命令的对话框加宽, 长路径和长命令能显示完整; 每个字段 (名称、类型、目标、参数、关键字) 下面加上灰色说明

### 变更
- 不再附带 DOSBox 和原来的 SPF2M.EXE (`DOSBox.exe`、`SDL.dll`、`SDL_net.dll`、`SPF2M.exe`、`Run.bat`), 发布包小约 4MB。升级后 `Resources\` 里这几个旧文件可以删掉
- SPF2M 窗口改名为 "SPF2M Post-Tensioning Tendon Profile Calculator"; 钢绞线类型默认 12S; 管道直径留空时显示默认值 (Slab 25、7S 70、12S 90、19S 100、22S 120、31S 130)
- 搜索记录改用 `Ctrl+↑` / `Ctrl+↓` 前后翻 (和 Alfred 一样), `↑` `↓` 只在结果里移动。以前翻出一条记录、用 `↓` 选到下面的结果后, 按 `↑` 会换成另一条记录, 而不是回到上一行

### 修复
- 同时发送多个文件到 ALTRun 时只添加了第一个

## [2026.09.25]

窗口位置可以自己定, 偏好设置更容易看懂, 以及计算器的几处修正。

Choose where the window appears, easier-to-understand Preferences, and a few calculator fixes.

### 升级
- **从 2026.09.24 或 2026.09.23 升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.25.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`。设置、自定义命令和学习记录都保留, 新增的选项自动使用默认值
- **从 2.x (v2026.08.12 及更早) 升级**: 步骤相同, 第一次运行时自动导入旧的 `ALTRun.ini`, 见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)

### 新增
- 搜索窗口可以拖动 (按住输入框四周的空白处)。偏好设置 → 外观 新增 "拖动窗口后记住位置" (默认关闭; 记住的是在屏幕里的相对位置, 换一块屏幕也适用) 和 "恢复默认位置"
- 偏好设置 → 外观 → "窗口显示在": 鼠标所在的屏幕 (默认, 和以前一样) / 主屏幕 / 当前窗口所在的屏幕
- 偏好设置里每个设置下面都有一行灰色的说明 (和 Alfred 一样)
- 可选的 "呼出窗口时保留上一次的搜索" (偏好设置 → 搜索窗口, 默认关闭, 和 2.x 的 "保留输入" 一样; 从 2.x 升级时沿用原来的设置): 上一次的输入、文件搜索模式和选中的行都保留, 文字全选, `Enter` 再执行一次, 直接输入开始新的搜索

### 变更
- 偏好设置窗口加高; 搜索窗口的选项 (失去焦点时隐藏、保留上一次的搜索、使用提示等) 从 "通用" 移到新的 "搜索窗口" 页

### 修复
- 计算器: 结果最多保留两位小数, 不再显示 `774.39999999999998` 这样的长尾巴 (`113.6+296.6+87.7+143.6+132.9` = `774.4`)
- 计算器: 算式里有相同的一段时结果算错 (`1*2+11*2` 得出 14, 应为 24); 大数溢出 (`100000^4`); 很小的结果算不出来。计算部分重写, PT Tools 的算式计算同样修正
- 失去焦点隐藏窗口后再呼出, 保留的搜索结果不显示 (只剩输入框里的文字)

## [2026.09.24]

输入更流畅、更容易上手, 以及几个常用的新功能。

Smoother typing, easier to get started, and a few useful new features.

### 升级
- **从 2026.09.23 升级**: 托盘图标 → 退出 ALTRun, 把 `ALTRun_v2026.09.24.zip` 里的文件解压到原来的文件夹 (覆盖), 再运行 `ALTRun.exe`。设置、自定义命令和学习记录都保留, 新增的选项自动使用默认值
- **从 2.x (v2026.08.12 及更早) 升级**: 步骤相同, 第一次运行时自动导入旧的 `ALTRun.ini`, 见 [2026.09.23 的说明](https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23)

### 新增
- **只搜文件夹**: 输入 `folder 预算`; 关键字可以在 偏好设置 → 文件搜索 → "文件夹搜索关键字" 修改。按空格进入文件搜索后也可以输入 `folder 预算`
- **使用提示**: 每次呼出窗口, 空搜索框里轮换显示一条使用提示, 开始输入就消失 (偏好设置 → 通用 可以关闭)
- **速查表**: 输入 `?` 列出所有输入语法和快捷键, `? f3` 这样可以过滤, `Enter` 打开 Wiki 对应的页面
- **检查路径**: 偏好设置 → 自定义命令 → "检查路径", 找出目标文件 / 文件夹已经改名或移走的命令, 在 "状态" 列中标出; 网络盘没有连接时显示 "无法访问", 不会误报为找不到
- **按空格执行选中项** (可选, 默认关闭): 偏好设置 → 通用; 和 2.x 的同名选项一样, 从 2.x 升级时沿用原来的设置, `Shift+空格` 输入空格 ([#21](https://github.com/zhugecaomao/ALTRun/issues/21))

### 改进
- **输入更流畅**: 自定义命令很多时 (例如从 2.x 导入的几百条), 输入第一个字母以前要 300~400 毫秒, 现在约 10~20 毫秒; 继续输入时每个字约 1~2 毫秒。常选的命令仍然靠前
- **网络盘图标**: 网络盘 (例如 `Q:\`) 和 `\\server\share` 上的文件 / 文件夹用通用图标, 不再逐个到网络上读取, 打字时不会被网络卡住
- **文件搜索排序**: 按名称匹配程度排序 (名称开头、单词开头优先, 同分时文件夹优先)。用 Everything 时先取前 300 条再排序, 以前只取最近修改的 30 条, 名称最匹配的文件夹可能被漏掉
- **偏好设置按钮** 改为 Windows 常见的 **确定 / 取消 / 应用 / 帮助**: 确定 保存并关闭, 不再重新打开窗口; 应用 保存后在同一页、同一位置重新打开, 没有修改时是灰色的; 有未保存的修改时 取消 / Esc 会先确认; 帮助 (F1) 打开当前页对应的 Wiki
- 只输入 `open` / `find` 等关键字 (后面还没有空格) 时, 不再隐藏其它结果
- 结果行数没变时不再调整窗口大小, 减少闪烁

### 其它
- README 和 Wiki 加上界面截图, 由 `Tests\Screenshots\TakeScreenshots.ahk` 在 GitHub Actions 的 Windows 机器上自动生成
- 每个 PR 自动在 Windows 上运行单元测试和语法检查; Dependabot 检查 GitHub Actions 更新; 安全策略 `SECURITY.md`

## [2026.09.23] - 3.0

3.0 参照 macOS 上的 Alfred 重新设计了搜索窗口和整体架构。

3.0 redesigns the search window and the whole architecture after Alfred for macOS.

### 从旧版本升级
1. 托盘图标 → 退出旧版本的 ALTRun
2. 下载下面的 `ALTRun_v2026.09.23.zip`, 把里面的文件全部解压到原来的 ALTRun 文件夹 (覆盖 `ALTRun.exe`)
3. 运行 `ALTRun.exe`

第一次运行时会自动从旧版本的 `ALTRun.ini` 导入设置、自定义命令和热键, 保存到新的 `ALTRun.json`;
`ALTRun.ini` 保持不变, 想退回旧版本时放回旧的 `ALTRun.exe` 即可。呼出热键、开机启动、"发送到" 菜单都会沿用。
旧版本的内置命令由新的系统命令取代; SPF2M 需要的 `DOSBox.exe` 等文件已经包含在 `Resources\` 里。
新的快捷键和用法见 [README](https://github.com/zhugecaomao/ALTRun#快捷键) 和 [Wiki](https://github.com/zhugecaomao/ALTRun/wiki)。

### 新增
- Alfred 式搜索窗口: 每行显示标题 + 路径 / 说明, 窗口高度随结果伸缩, `Ctrl+1~9` 直接执行
- 学习排序: 记住每次输入选了哪一项, 常用的自动靠前; 搜索框为空时 `↑` 调出最近的搜索
- 操作面板 (`→`) 和右键菜单: 以管理员运行、显示位置、复制路径 / 名称、在此打开终端、属性、大字显示
- 在结果里直接编辑: `F3` 修改自定义命令 / 片段 / 搜索引擎, 应用和文件一键加为自定义命令; `Ctrl+Del` 删除
- 文件和文件夹搜索: 在空的搜索框里按空格进入文件搜索模式 (和 Alfred 一样), 或用 `'` / `open` / `find`; Everything 在运行时通过 IPC 查询全盘, 否则使用内置的后台索引。普通搜索默认不再混入文件 (可在偏好设置里打开)
- 自定义命令也按目标的文件夹名 / 文件名匹配
- 应用: 不需要的应用可以从搜索结果中删除 (隐藏), 在偏好设置里恢复
- 剪贴板历史 (`Ctrl+Alt+C` / `clip`), 自动忽略密码管理器
- 文字片段和自动展开 (在任何程序里输入 `;关键字`)
- 网页搜索关键字和无结果时的兜底搜索; 终端命令 (`>命令`); 大字显示 (`Ctrl+L`)
- 系统命令: 电源、音量、Windows 工具、剪贴板文字转换 (大小写 / 排序 / 去重 / 简繁转换...)
- 图形化的偏好设置窗口, 按分类修改所有设置
- 9 套内置主题 (跟随系统、浅色、深色、经典、午夜、霜白、石墨、海洋、纸张), 支持自定义主题和 "复制为自定义主题"
- 设置自动升级: 从旧版本的 `ALTRun.ini` 导入, 之后按设置文件版本号 (`SchemaVersion`, 当前为 4) 逐版本升级

### 变更
- 代码按模块重新组织: `Lib\` 通用库, `Src\Core|UI|Providers|Extensions` 程序代码, `Resources\` 随程序发布的数据
- `Res\` 改名为 `Resources\`; 启动时自动把旧 `Res\` 里用户自己放的文件移过去
- 设置全部保存在 `ALTRun.json`, 运行时数据 (索引、学习记录、剪贴板历史) 放在 `Data\`

### 移除
- 旧的内置命令列表 (由系统命令取代)、执行历史和使用统计、旧的列表外观选项

### 修复
- 输入时的卡顿 (预先计算匹配数据, 继续输入时只在上次结果里筛选, 图标后台加载)
- 搜索框和编辑窗口里的长文字会变成多行并盖住下面的控件
- 网络驱动器断开时显示结果会卡住

## 更早的版本
见 [GitHub Releases](https://github.com/zhugecaomao/ALTRun/releases)。

[未发布]: https://github.com/zhugecaomao/ALTRun/compare/2027.01.02...HEAD
[2027.01.02]: https://github.com/zhugecaomao/ALTRun/releases/tag/2027.01.02
[2026.12.16]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.12.16
[2026.12.09]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.12.09
[2026.12.02]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.12.02
[2026.11.30]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.30
[2026.11.26]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.26
[2026.11.25]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.25
[2026.11.23]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.23
[2026.11.16]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.16
[2026.11.13]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.13
[2026.11.12]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.12
[2026.11.11]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.11
[2026.11.09]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.09
[2026.11.03]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.11.03
[2026.10.26]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.26
[2026.10.20]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.20
[2026.10.14]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.14
[2026.10.12]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.12
[2026.10.08]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.08
[2026.10.05]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.05
[2026.10.04]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.04
[2026.10.03]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.03
[2026.10.02]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.02
[2026.10.01]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.10.01
[2026.09.30.3]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.30.3
[2026.09.30.2]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.30.2
[2026.09.30.1]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.30.1
[2026.09.30]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.30
[2026.09.29]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.29
[2026.09.28]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.28
[2026.09.27]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.27
[2026.09.26]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.26
[2026.09.25]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.25
[2026.09.24]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.24
[2026.09.23]: https://github.com/zhugecaomao/ALTRun/releases/tag/2026.09.23
