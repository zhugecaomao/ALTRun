**English** · [中文](Usage-zh)

# Search and shortcuts

## Search window
Press `Alt+Space` to open it and start typing. You can change the hotkey in Preferences → General: click the box and press the new keys (to use only the left or right `Alt`, see [Setting hotkeys](Hotkeys#setting-hotkeys)). You can also set a "Second hotkey", or open it like Listary by double-tapping `Ctrl` / `Shift` ("Double-tap", also only the left or right one) or the left `Alt`. Double-tapping does nothing while a game is in front (it runs in exclusive full screen, or hides the pointer and holds the mouse, or hides the pointer covering the whole screen), as games use `Ctrl` to crouch; hotkeys still work there. Untick "Ignore double-tap in games" to turn this off. Each row shows an icon, a title and one line of details (path, arguments or type), with the `Ctrl+number` shortcut on the right. The window hides itself when it loses focus. If ALTRun is already running, double-clicking `ALTRun.exe` again also opens the search window (it doesn't restart).

![Preferences → Search Window](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-window.png)

### Starting in the background
Launching ALTRun normally displays the search window, giving users visible confirmation that the application has started successfully. To run ALTRun in the background and show the search window only when needed, use the `-Startup` command-line argument:

- **Compiled version:** `ALTRun.exe -Startup`
- **Source version:** Add `-Startup` to the shortcut's command-line arguments.

With this argument, ALTRun initializes without displaying the search window. You can still open it using your configured hotkey, such as `Alt+Space`.

Drag the empty space around the input box to move the search window. To have it open where you dragged it next time: Preferences → Appearance → Size and position → "Remember the position after dragging the window" (the position is remembered relative to the screen, so it also works on another monitor; "Reset Window Position" goes back to centered horizontally, 20% from the top). With more than one screen, "Show the window on" can be the screen with the mouse pointer (default), the main screen, or the screen with the active window. Short notices after an action (such as "Copied") appear on the screen with the search window; when the search window isn't open, the same setting picks the screen.

To have the search window remember your last search (like "keep input" in 2.x): Preferences → Search Window → Behavior → "Keep the last search when the window opens". With it on, the last input and results are still there when you open the window, with the text selected: press `Enter` to open it again, start typing (or press `Backspace`) for a new search, or press `Space` for a new file search. Typing over a restored file search starts a normal search. The last search is kept for 5 minutes ("Keep the last search for" under the option; `0` = no limit), so after a break the window opens empty, like Alfred. To edit the last input (for example a calculation), press `→` or `End` to clear the selection and put the cursor at the end (that `→` doesn't open the action panel; press it again to open it).

When the search window is already open but not in front, the hotkey (or the tray's "Show", or starting ALTRun again) brings it to the front as it is: what you typed, the results and the cursor stay.

## Pinned, frequent and recent items
See [Pinned, frequent and recent items](Recent).

## Usage tips
Each time you open the search window, the empty search box shows another usage tip in gray (shortened with "…" when it doesn't fit) (for example "Tip: folder + name  search folders only"), in turn, starting with the most useful ones (file search, the action panel, Quick Switch, F1 ~ F4...). It goes away as soon as you type. Once you know them, turn off "Show a usage tip" in Preferences → Search Window → Empty search box. If you forget how to write something, type `?` to see everything. [Features](Features) lists every feature in a sentence or two.

## Status bar
The line at the bottom of the search window (like Listary and Raycast), shown when there are results: on the left "Searching files" in file search mode; on the right what the keys do with the selected result, drawn as key caps: `Enter` (Open, Copy, Paste, Run...) and `→` for its action panel, for example "Open ↵ | Actions →". The other actions and their keys (`Ctrl+Enter` to reveal a file in its folder or paste text, `F3` to edit...) are listed in the action panel. With no result rows (an empty search box without pinned items) only the search box shows. Turn it off in Preferences → Search Window → Behavior → "Show the status bar" (`Window.StatusBar`).

The ALTRun icon at the right of the search box opens the menu: Preferences, shortcuts and syntax, rebuild index, check for updates, reload, quit. It's there also with the status bar off. To hide it, untick "Show the menu icon right of the search box" in Preferences → Search Window → Behavior (the search box then reaches the right edge); the tray icon's menu has Preferences, Reload and Quit too, and you can type these commands in the search box (for example `Preferences`; `Ctrl+,` opens Preferences from the search window).

## Screen readers
Screen readers such as NVDA and Narrator can read the results; there is nothing to turn on. The keyboard focus stays in the search box, and shortly after you stop typing or move with `↑` `↓`, the selected result is spoken: its title, its description and its place in the list, for example "Notepad, C:\Windows\notepad.exe, 1 / 8". While you type fast or hold an arrow key, only the last one is spoken. The same goes for the [action panel](#action-panel). Each row of the list also has its title and description as its name, for screen readers that go through the window piece by piece. Very long texts (a clipboard entry, for example) are cut after 300 characters. When a search finds nothing, nothing is spoken.

Tested with NVDA; not yet with Narrator or JAWS. If yours doesn't read the results, please [report it](FAQ#how-do-i-report-a-problem).

## Search syntax
| Input | Result |
|---|---|
| Any text | Apps, custom commands, snippets, system commands, Windows tools, Windows Settings pages (for example `bluetooth`, `default apps`) |
| `Space`, then type (press Space in an empty search box) | Files and folders only; the input box shows "Search files..."; `Backspace` in an empty box goes back |
| `12*(3+4)` or `=2^10` | Calculator; `Enter` copies the result |
| `10 km in mi` `100 f to c` `20 mpa in psi` | Unit conversion; with currency conversion turned on also `100 usd to sgd`, see [Calculator](Calculator#unit-and-currency-conversion) |
| `123.22 大写` or `v123.22` | Amount in Chinese uppercase (RMB): 壹佰贰拾叁元贰角贰分, see [Calculator](Calculator#amount-in-chinese-uppercase-rmb) |
| `255 in hex` `0xff to dec` `10 in bin` / `0b1010` | Number bases (hex / bin / oct / dec); a number starting with `0x`, `0b` or `0o` on its own lists decimal, hexadecimal and binary |
| `today + 30 days` `2026-12-25 - 2w` / `2026-12-25 - today` | Date arithmetic (units d w m y), with the day of the week; subtracting two dates gives the number of days between them |
| `bm xxx` | Browser bookmarks only (typing a bookmark name without `bm` finds it too, ranked after apps and commands), see [Browser bookmarks](Bookmarks) |
| `h xxx` / `h ` | Browser history (Chrome, Edge...), most recently visited first; `h ` alone lists the most recent pages. Only with the keyword, see [Browser history](Bookmarks#browser-history) |
| `hs xxx` / `hs ` | Your own earlier searches that contain every word (`hs py on` finds `b python`); `Enter` runs one again, `Tab` puts it in the box to change it. See [Search history](#search-history) |
| `w xxx` / `w ` | Switch to an open window (by title or program name; `w ` alone lists them all; each File Explorer tab is a result of its own); `→`: Window Info, copy its `ahk_exe` / `ahk_class` line, title or path, hide or close it. `w hidden` lists the windows you hid. Windows whose title matches well also show up without `w` (at most 3). See [Window switching](Window-Switching) |
| `m xxx` / `m ` | Run a command from the menu bar of the program you came from (by its name, the menus above it or its shortcut; `m ` alone lists them all). See [Menu search](Menu-Search) |
| `file report` / `open report` / `'report` | Files and folders only, see [File search](File-Search) |
| `doc report` `pic logo` `cad plan` | One kind of file only (documents / pictures / CAD...); the kinds can be changed |
| `folder budget` | Folders only |
| `?` / `? file` | Cheat sheet: every search syntax and shortcut (filtered); `Enter` opens the matching wiki page |
| `g xxx` `bing xxx` `bd xxx` `gh xxx` `wiki xxx` `yt xxx` `tb xxx` `jd xxx` `tr xxx` | Web search: Google / Bing / Baidu / GitHub / Wikipedia / YouTube / Taobao / JD.com / Google Translate; you can add your own, see [Web search](Web-Search) |
| `>command` | Runs it in a terminal, for example `>ipconfig /all`. See [System commands and terminal](System-Commands#terminal) |
| `clip` / `clip xxx` | Clipboard history: text, files and images (all / filtered). See [Clipboard history](Clipboard) |
| `snip` / `snip xxx` | Snippets only |
| `;keyword` (in any program) | Snippet expansion, see [Snippets](Snippets#snippet-expansion) |

When a keyword is followed by a space (for example `clip `, `g xxx`, `'xxx`, `>xxx`), only that feature's results are shown. Web searches, custom commands and snippets can have several keywords separated by commas (for example `g, ㅎ`); any of them works, which helps when you switch keyboard layouts. When nothing matches, fallback items are shown: search Google, search files, search Bing (change them in `Features.WebSearch.Fallbacks`).

![Web search: g autohotkey v2 hotkeys](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/websearch.png)

### How matching works
Case-insensitive, scored in this order:

| Rule | Example |
|---|---|
| Exact match | `notepad` → Notepad |
| Same beginning | `note` → Notepad |
| Beginning of a word | `code` → Visual Studio Code |
| Word initials | `vsc` → Visual Studio Code |
| Pinyin initials (simplified and traditional, uncommon characters too) | `wx` → 微信 (WeChat), `ql` → 琪璐 |
| Full pinyin, see [below](#full-pinyin) | `weixin`, `wxin`, `weix`, `w xin` → 微信 |
| Contains | `pad` → Notepad |
| Several keywords | `st co` → Visual Studio Code |
| Letters in order (at least 3, same first letter) | `ntpd` → Notepad |

![Pinyin initials: jsb → 记事本 (Notepad)](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/pinyin.png)

#### Full pinyin
Besides the initials, a Chinese name can be typed in pinyin, each character with its whole reading or only its first letters, mixed as you like:

| You type | Finds 微信 (WeChat)? | Why |
|---|---|---|
| `weixin` | Yes, as an exact match | both characters in full |
| `wxin` / `weix` / `wexin` | Yes | 微 by `w` / `we`, 信 by `xin` / `x` |
| `w xin`, `wei xin` | Yes | spaces are left out |
| `xin` | Yes, lower (contains) | the run may start at a later character |
| `win`, `w in`, `wiexin` | No | no error tolerance: typos would bring in many unrelated results |

- The characters must be next to each other in the name, in order: `dakaiweixin` finds 打开微信, `dakaixin` doesn't (微 is skipped). Spaces and punctuation in the name don't count as characters (`weixin` also finds 微 信).
- Several words that don't make one run are also tried one by one, as `st co` finds Visual Studio Code: each word by the initials or by full pinyin anywhere in the name, all of them found, ranked lower than a run. `zj jia` finds 中交路建 (`zj` = 中交, `jia` = the start of 交 jiao or 建 jian), `w in` still finds nothing. Not in the built-in file index, where spaces are only left out.
- Every reading of a character with several counts: 长城 is found by `changcheng` and `zhangcheng`. ü is typed `v` as in input methods (`nv` → 女).
- Only letters (two or more) and spaces are taken as pinyin; with a digit or a Chinese character in the input only the other rules apply.
- For each name its text and its initials are tried first, full pinyin only when they don't match; a full pinyin match ranks by the same tiers (the whole name, from its first character, from a later one). Highlighting marks the characters typed.
- Where: applications (with "Match Chinese names by pinyin" on, Preferences → Applications), custom commands, scripts and script results, windows, browser bookmarks, system commands, the actions panel, and the built-in file index (spelled in the background after a scan or start-up; until then files match by initials only). Files found through Everything are matched by Everything.

The characters in a result title that match your input are highlighted (consecutive characters, word initials, several keywords, letters in order, pinyin initials and full pinyin are all marked); the colors come from the theme's `Highlight` / `SelectedHighlight`, see [Themes](Themes). Results matched on something other than the title (a keyword, the path, a snippet's text and so on) have no highlighted title.

Custom commands are also matched on the folder / file name of their target: if the Target is `D:\Demo\Projects\P1001 - Riverside Park`, typing `riverside` finds it.

### Learned ranking
ALTRun remembers "what you typed → which result you finally picked": if you typed `no` and picked Notepad, Notepad comes first the next time you type `no` or `not`; items you use often move up in general. What you no longer use makes room over time: a choice counts half after 60 days, so a finished project you opened 100 times falls behind a new one after a few openings; use it again and it moves back up. Which item you picked for a text you type is remembered without that, so typing the same text still finds it. Press `Ctrl+↑` / `Ctrl+↓` to recall the previous / next search. The learned ranking is saved in `Data\Knowledge.json` and can be reset in Preferences → Advanced.

### Search history
ALTRun keeps the searches you ran with `Enter` (the text in the box, as you typed it), newest first. There are two ways to get one back:

| | Finds | Good for |
|---|---|---|
| `Ctrl+↑` / `Ctrl+↓` in the search box | the searches that **start with** the text before the caret, one at a time (see [Shortcuts](#shortcuts)) | the last few searches, or one whose start you remember |
| `hs` + words | every search that **contains** all the words, in any order, as a list | an older search you remember a word of |

With `hs`:

| Type | Lists |
|---|---|
| `hs ` | every search kept, newest first |
| `hs py on` | `b python`, `gg python tutorial` (both words, anywhere, any case) |
| `hs zw` | `g 中文输入法` (pinyin initials, as elsewhere) |

Each row's subtitle says what `Enter` does: `Last: Python (Ctrl+Enter)` is the result the search ran last time and the keys it ran with (nothing in brackets: plain `Enter`). `Earlier search` means that isn't known: the search last ran in an older version of ALTRun, or its result has no title.

On a row of the list:

| Key | What happens |
|---|---|
| `Enter` | Does the same as last time: the search runs again, as if you typed it, and the result it ran last time runs with the same keys. Ran `Notes.txt` with `Ctrl+Enter` (its folder opened)? Its folder opens again. Not known (see the subtitle): the result you picked most often for exactly that text, otherwise the first one, as `Enter`. It moves to the top of the history |
| `Ctrl+Enter`, `Alt+Enter`, `Shift+Enter`, `Ctrl+Shift+Enter` | The same search and result, with this key instead of the one used last time (reveal, copy, the result's `Shift+Enter`, run as administrator) |
| `Tab` | Puts the search in the box: change it (`b python` → `gg python`) and press `Enter` |
| `Ctrl+Del` | Removes it from the history (asks first) |

Rules:
- How many searches are kept: Preferences → Keyboard → **Search history size** (30 by default, up to 1000; 0 keeps none). The same text in another case is one search, kept as typed the last time
- Only searches run with `Enter` (or a modifier, or the action panel) are kept, not what you only typed. Searches for the history itself (`hs ...`) aren't kept
- What the search runs again is worked out from the results of the moment: a web search or a command with `{query}` runs with that text. When the result it ran last time isn't found any more (a file deleted, a command removed), the result picked most often for the text runs instead, otherwise the first, with plain `Enter` (the keys of last time belonged to the other result)
- A run from the action panel (`→`, then an action) or the right-click menu is remembered as `Enter` on that result: the history runs the result again, not the action
- [Live results of a script](Scripts#live-results) answer a moment later: while the script runs and the result of last time isn't there yet, ALTRun waits for its rows (up to the script's time-out). If the script finishes without that row (it isn't listed today), nothing runs and the rows stay in the window to pick from
- The keyword: Preferences → Keyboard → **History search keyword** (`hs`); turn the feature off in Preferences → Features (**Search history**). `Ctrl+↑` / `Ctrl+↓` work either way
- The history is in `Data\Knowledge.json` (see [Data files](Data-Files)); Preferences → Advanced → reset the learned ranking clears it

## Automatic app index updates

ALTRun watches the application index folders: the current user's and all users' Start menus and desktops, including the public desktop and subfolders. When a shortcut is added, removed or renamed, the index is usually rebuilt silently in the background a few seconds later. Rebuilds are at least one minute apart, and pause while the search window is open.

If software is installed while ALTRun isn't running, a fallback rebuild happens when the cache is more than an hour old. Microsoft Store apps aren't in these folders and are rescanned at most once an hour.

You normally don't need to do anything. If an app still doesn't appear, check **Folders** and the exclusion rules in Preferences → Applications, then click **Rebuild Index**. Settings from before 2026.11.25.2 list only the Start menu's Programs folder (`A_Programs`, `A_ProgramsCommon`): a shortcut placed directly in the Start menu (for example by UniGetUI) is found after adding the lines `A_StartMenu` and `A_StartMenuCommon`; a folder listed inside another is still scanned only once. Changing the indexed folders, file types, exclusions or depth and clicking Apply also starts a background rebuild. The previous index remains available until the new one is ready.

![Preferences → Applications](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-applications.png)

## Shortcuts
| Key | Action |
|---|---|
| `Enter` | Run the selected result (open a file / program / URL, copy a calculation, paste a snippet...) |
| `Ctrl+Enter` | Files / folders: reveal in the file manager; text: paste into the front window |
| `Alt+Enter` | Copy the path / URL / text |
| `Shift+Enter` | The same as `Enter`, except: a program that is already running starts again (with "Enter switches to a program that is already running", see [Window switching](Window-Switching#switching-to-a-program-that-is-already-running)); after "Search Current Folder" the file opens ([File search](File-Search)) |
| `Ctrl+Shift+Enter` | Run the selected program, shortcut or script as administrator (as in Start and Explorer; also Store desktop apps such as Windows Terminal, and the [Windows tools](System-Commands) that are programs, such as Command Prompt, PowerShell and Registry Editor); for other results, the same as `Enter` |
| `Ctrl+1` – `Ctrl+9` | Run the Nth visible row. The Ctrl shortcuts don't fire while AltGr is held (AltGr is Ctrl+Alt to Windows), so AltGr characters such as `#` and `\` on a French keyboard are typed |
| `↑` `↓` / `Ctrl+P` `Ctrl+N` | Select the previous / next row (`Ctrl+P` `Ctrl+N` work like in terminals and Emacs, so your hands stay on the letter keys) |
| `PgUp` `PgDn` | Previous / next page (as many rows as the window shows) |
| `Ctrl+↑` / `Ctrl+↓` | Previous / next search from history (like Alfred); going past the newest restores what you had typed. With text typed in the box, only the searches that start with the text before the caret (any case, like the history search of PowerShell or bash): after searching `b python`, type `b py` and press `Ctrl+↑` to bring it back, change it to `gg python` and press Enter. With an empty box, or the last search kept from before (all selected), it goes through every search. To find a search by any word, use [`hs`](#search-history) |
| `Tab` | Autocomplete; on a folder, go into it (the input becomes `path\`) and browse its contents. With Preferences → Keyboard → "Tab key" set to "Select next result", `Tab` / `Shift+Tab` go to the next / previous result (after the last one, back to the first) and `Ctrl+Tab` autocompletes |
| `Backspace` (browsing a folder: the input ends in `\`, the caret at the end) | Up a level (`C:\Projects\Reports\` → `C:\Projects\`); with a filter typed after the path, it deletes a character as usual |
| `Insert` | Mark / unmark the selected file or folder and move to the next row (like Total Commander); marked rows have a bar on the left. Then press `→` to act on all marked items: open all, copy / cut (paste in TC or Explorer), copy paths, copy / move to the current folder in TC, Windows context menu (when they are in the same folder), add to custom commands, move to the Recycle Bin |
| `Space` (empty search box, or cursor at the start) | Switch to file search, keeping what you typed (typed `seismic` first? press `Home`, then `Space`); `Backspace` in an empty box or at the start goes back to a normal search |
| `Space` (after typing) | With Preferences → Keyboard → "Space runs the selected result" turned on: runs the selected result; `Shift+Space` types a space (for several keywords) |
| `→` (cursor at the end) | Open the action panel; `←` / `Esc` go back. Holding `→` to move the cursor doesn't open it when the cursor reaches the end; press `→` once more |
| `F3` | Edit the selected result, see below |
| `Shift+→` (cursor at the end), `Shift+F10`, Menu key | Open the [Windows context menu](#action-panel) of the selected file or folder (or the marked ones) right away, when it is turned on in Preferences → Features; otherwise these keys work as before |
| `Ctrl+Del` (cursor at the end) | Delete the selected result, see below |
| `Ctrl+C` | Copy the selected result (copies text as usual when text is selected in the input box) |
| `Ctrl+L` | Large type: shows the selected result in huge text in the middle of the screen (phone numbers, codes, calculation results...); any key closes it. Turn it on in Preferences → Features first (off by default on new installations) |
| `Ctrl+E` | Edit the selected file in the editor registered for its type (for example, open an .ahk script in an editor instead of running it) |
| `Ctrl+F` | Search what you typed in Everything's own window, to filter and sort by size or date there; Windows Search when Everything isn't installed. See [File search](File-Search#continuing-in-everything) |
| `Ctrl+Backspace` | Delete the previous word |
| `F2` / `Ctrl+,` | Preferences |
| `F4` | Edit ALTRun.json in the text editor (Preferences → General; Notepad when none is set), reloaded automatically when saved |
| `F1` | About ALTRun: the Advanced page of Preferences (version, check for updates, project page) |
| `Esc` | Close the action panel / hide the window |
| `Ctrl+Alt+C` (global) | Clipboard history |

Mouse: the row under the pointer gets a light highlight once you move the mouse (the selection, which `Enter` runs, stays where it is; nothing lights up while the window opens under a pointer that hasn't moved); click to select, double-click to run (or click to run: Preferences → Search Window → Behavior → "Open a result with a single click"; dragging a file out still works, and a double-click's second click then lands on the window that opened), the wheel moves the selection, right-click opens the action menu (with Explorer's letters: press `O` Open, `C` Copy File / Copy to Clipboard, `T` Cut File, `D` Move to Recycle Bin, or Delete when there is no such item, `R` Properties; the letters are fixed), `Shift`+right-click on a file or folder opens the Windows context menu (when it is turned on, see below). Drag a file or folder result to another program (WeChat, an email, an Explorer folder, the desktop) to copy it there; the original never moves, and the window hides once it's dropped (`Esc` while dragging cancels). Marked files (`Insert`) are dragged together.

## Action panel
Select a result and press `→` (or right-click) to list everything you can do with it; keep typing to filter (pinyin initials work too, e.g. `bd` → 用 百度 搜索, and so do the keywords of search engines, custom commands and scripts):

![Action panel](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/actions.png)

| Result type | Actions |
|---|---|
| Program / file | Open, Run as Administrator (exe / lnk / bat...), Edit (`Ctrl+E`, when the file type has a registered editor; its name is shown on the right), Open With..., Reveal in File Manager, Copy Path, Copy Name, Copy File / Cut File, Copy / Move to Current Folder in TC (or Opus, XYplorer, Arke, ZSDesk, Explorer), Open Terminal Here, Windows Context Menu, Properties, Move to Recycle Bin |
| Folder | Open, Open Terminal Here, Reveal in File Manager, Copy Path, copy / cut the folder, Copy / Move to Current Folder in TC (or Opus, XYplorer, Arke, ZSDesk, Explorer), Windows Context Menu, Properties, Move to Recycle Bin |
| URL | Open, Copy URL |
| Text | Copy to Clipboard, Paste to Front Window |
| All | Edit... / Add to Custom Commands... (`F3`), Delete (`Ctrl+Del`), Show in Large Type (`Ctrl+L`, when turned on) |

File actions (like Listary):
- **Copy File / Cut File**: puts the file itself on the clipboard; press `Ctrl+V` in any file manager (TC, Directory Opus, XYplorer, Arke, File Explorer) or on the desktop to paste it (a cut file is moved when pasted). The hint on the right names the file manager used last, or says "Then paste in a folder" when none is open.
- **Copy / Move to Current Folder in TC**: the target is the folder currently open in the frontmost file manager window (Total Commander, Directory Opus, XYplorer, Arke, ZSDesk or File Explorer; the name in the action says which, see [File managers](File-Managers)); not shown when the file is already in that folder. Uses Windows' own copy, with a progress window, a prompt when names clash, and undo.
- **Move to Recycle Bin**: Windows asks first, and you can restore it from the Recycle Bin.
- **Windows Context Menu** (off by default: turn it on in Preferences → Features): the menu Explorer shows when you right-click the file, with the items other programs add (7-Zip, Git, antivirus, Send to...); applications and custom commands that point to a file or folder have it too (Store apps: Pin to Start, Uninstall...). It opens at the selected row; the search window closes once you choose an item, and `Esc` goes back to the action panel. Choose it with `Shift+Enter` for Explorer's extended items too (as with `Shift`+right-click), for example "Copy as path". Marked files get it too when they are all in the same folder. To open it without the action panel: `Shift`+right-click the result, or press `Shift+→`, `Shift+F10` or the Menu key (`Shift`+right-click and the keys with `Shift` show the extended items too). `Esc` then goes back to the results.

![Windows context menu](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/shellmenu.png)

## Actions on selected content
Like Alfred's Universal Actions: select text, files or a URL in any program and press `Ctrl+Alt+\` (change it in Preferences → Content Types → "Selection hotkey"); ALTRun opens the action panel for that content directly, and you can type to filter:

| Selection | Actions |
|---|---|
| Text | Copy, search with each search engine (Google, Baidu, GitHub, Translate...), Save as Snippet, Show in Large Type; an expression shows its result directly; **Replace with** upper case / lower case / title case / sorted / without blank or duplicate lines / Simplified ↔ Traditional / URL-encoded (converted and pasted back into the original program, replacing the selected text) |
| URL | Open, Copy |
| One file or folder (or selected text that is a path) | Open, Run as Administrator, Reveal in File Manager, Copy Path, Open Terminal Here, Properties, Add to Custom Commands |
| Several files | Copy paths, Add All to Custom Commands |

The selection is read by simulating a copy (`Ctrl+C`); the clipboard is restored right after and the copy isn't recorded in the clipboard history. In console / terminal windows `Ctrl+C` would interrupt the running program, so `Ctrl+Insert` is used there. `Esc` or `←` closes the window.

### Your own actions for a selection
Describe your **content types** once (an order number pattern, PDF files...) and set custom commands or scripts for them: they come first in this panel, in the `→` panel of matching files and of copied text, and a file type can choose the program `Enter` opens it with (also for a selected file, with the [open hotkey](Content-Types#opening-a-selected-file-with-it-the-open-hotkey)). Everything about it, with examples: [Content types and actions on a selection](Content-Types).

## Editing and deleting in the results
| Selected result | `F3` | `Ctrl+Del` |
|---|---|---|
| Custom command / snippet / search engine | Opens the edit window and returns to your search after saving | Deleted after confirmation |
| Clipboard history | Text: save as a snippet; file: add to custom commands | Removed from the history |
| App | Add as a custom command (with a keyword if you like) | Removed from the search results (not uninstalled); restore it in Preferences → Applications → "Hidden apps" |
| Built-in command (system commands, Windows tools and so on) | - | Removed from the search results, still works from hotkeys; restore it in Preferences → Features → "Hidden commands" |
| File / folder / URL | Add as a custom command | - |
| No results | Create a custom command from the text you typed | - |

## Usage statistics
Preferences → Usage (like Alfred's Usage):
- How many times you used ALTRun today, in the last 7 days, the last 30 days and in total, and how often you opened the search window
- Uses per day for the last 30 days (bar chart)
- Count and share for each feature (apps, custom commands, files, web search, calculator, clipboard history, snippets, system commands, terminal commands, snippet expansion, Quick Switch, date stamp)

Only counts are kept, never what you typed or opened; system commands are also counted one by one (also when run with a hotkey; not shown on the page yet). They're saved in `Data\Usage.json` (the last 400 days). The "Clear Usage Statistics" button starts over.

![Preferences → Usage](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-usage.png)
