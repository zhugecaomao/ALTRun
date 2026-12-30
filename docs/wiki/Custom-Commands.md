**English** · [中文](Custom-Commands-zh)

# Custom commands
Add the files, folders, programs or web addresses you use often to ALTRun and open them by name or keyword.

![Custom commands in Preferences](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-commands.png)

## Common examples
| You want to | Type | Target | Arguments | Keyword | Then |
|---|---|---|---|---|---|
| Open a folder | Folder | `D:\Projects` | | `proj` | `proj` `Enter` |
| Run a program with options | Command line | `cmd.exe` | `/k ipconfig /all` | `ip` | `ip` `Enter` |
| Open a web page | Web address / link | `https://mail.example.com` | | `mail` | `mail` `Enter` |
| Open a Windows Settings page | Web address / link | `ms-settings:windowsupdate` | | `wu` | `wu` `Enter` |
| Look up what you type | Web address / link | `https://jira.example.com/browse/{query}` | | `jira` | `jira ABC-123` `Enter` ([commands with an argument](#commands-with-an-argument-query)) |
| Open selected files with a program | File | `C:\Program Files\Typora\Typora.exe` | | | Content types `Markdown`; select `.md` files and press `Ctrl+Alt+\` ([example](Content-Types#example-one-type-of-file-several-programs)) |
| Run it with a hotkey | any | | | | **Set Hotkey...** in the edit dialog ([custom hotkeys](Hotkeys)) |

## Adding commands
- In the search results, select an app / file / folder / URL and press `F3` (or `→` → "Add to Custom Commands...")
- When nothing is found, press `F3` to create one from the text you typed
- In Explorer, right-click → Send to → ALTRun. With **one** file / folder selected, the edit dialog opens with the name, type and target already filled in; adjust the name or add a keyword and press `Enter` (Cancel adds nothing). With **several** selected, they're all added at once (no dialog for each one), and commands that already exist aren't added twice. Sending a file / folder that already has a command opens that command for editing. If Preferences is open, the new commands are added to the list in Preferences → Custom Commands and saved when you press OK / Apply
  - Sending a shortcut (`.lnk`) usually adds the program it points to ([see below](#sending-shortcuts-lnk))
- Preferences → Custom Commands → Add...
- Preferences → Custom Commands → right-click a command → **Duplicate...**: the edit dialog opens with a copy of it, to change into a new command. The copy is named after it with the next free number (`Notepad (2)`; duplicating `Notepad (2)` gives `Notepad (3)`, not `Notepad (2) (2)`), its keyword is left empty (two commands with one keyword would both match it), and it doesn't take the original's hotkeys. OK adds it to the list (saved with OK / Apply in Preferences); Cancel adds nothing and the original stays as it was
- Preferences → Custom Commands → More ▾ → **Add Examples**: adds the default commands you don't have yet (a command with the same title or keyword counts as already there) and tells you how many were added and skipped; saved when you press OK / Apply

![Explorer: right-click → Send to → ALTRun](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/sendto.png)

### Sending shortcuts (.lnk)
Sending a shortcut adds the program it points to, unless the shortcut starts it differently: then the shortcut itself is added, so its settings are kept (since 2026.11.25):

| The shortcut has | The command's target |
|---|---|
| only a target (the working folder empty or the target's own folder) | the program it points to |
| arguments, e.g. `--profile Work` | the shortcut |
| another working folder ("Start in") | the shortcut |
| Properties → Shortcut → Advanced → "Run as administrator" | the shortcut |

### Editing and deleting

Existing commands: find one and press `F3` to edit it or `Ctrl+Del` to delete it, or double-click it in Preferences. Its actions panel (`→`) also has **Set Hotkey...**, or **Change Hotkey Ctrl+Alt+N...** for each hotkey it has: the [hotkey window](Hotkeys) for this command; on OK ALTRun saves it and restarts if the hotkey changed, so it works at once (a second hotkey: **Set Hotkey...** in the edit window). With many commands, type a word from the name, path or keyword into the **Filter** box at the bottom right of the list to show only matching commands (the snippet, web search and custom hotkey lists have one too).

## Importing and exporting
Preferences → Custom Commands → "More ▾" (to move many commands in at once, e.g. from a spreadsheet, or to share them):
- **Import from a table**: paste cells copied from Excel, or click "Open File" to read a CSV / TSV file (UTF-8, or the system's default encoding). Columns: Name | Type | Target | Arguments (optional) | Keyword (optional) | Icon (optional, see [Icon](#icon)). A header row is skipped
- **Type**: `File`, `Folder`, `Command` or `Url` (also the names shown in Preferences, in any interface language, e.g. "Folder" / "文件夹"). Blank or unknown: `Url` when the target is a web address (`https://...`, `www....`), otherwise `File`
- Rows without a target are skipped; a missing name is taken from the target (the file name without its extension, the folder name, or the address)
- A row whose name matches an existing command (ignoring case) updates its type, target, arguments and keyword, and its icon when the row has one; the command keeps its hotkeys and content types (and its icon when the row has none). Other rows are added
- Imported commands are saved when you click OK or Apply in Preferences; Cancel discards them
- **Export to CSV**: the list as it is in Preferences now (including changes not saved yet), with a header row, UTF-8 with BOM, so Excel opens it directly; edit it there and import it again. The type is written as `File` / `Folder` / `Command` / `Url`, so the file imports the same in any interface language. Hotkeys and content types aren't in the table (they stay with the commands in `ALTRun.json`)

| Name | Type | Target | Arguments | Keyword | Icon |
|---|---|---|---|---|---|
| Notepad | File | notepad.exe | | np | |
| Projects | Folder | D:\Projects | | proj | |
| Ping | Command | cmd.exe | /k ping {query} | ping | |
| Jira | Url | https://jira.example.com/browse/{query} | | jira | Icons\jira.example.com.png |

Scripts (`.ahk`, `.ps1`...) don't need importing: copy them into the scripts folder (Preferences → Scripts → Open Scripts Folder) and they show up, see [Scripts](Scripts). To back up everything, copy `ALTRun.json` ([Data files](Data-Files)).

## Checking paths
When a folder is renamed or a file is moved, the commands pointing to it stop working. Preferences → Custom Commands → **More ▾ → Check Paths** checks whether every command's target still exists, shows the result in the "Status" column and selects the first command with a problem; double-click it to fix the path. Right-click a command → **Check Paths** checks only that one (the result is in its Status column):

| Status | Meaning |
|---|---|
| OK | The target exists |
| Not found | The file or folder is gone (renamed, moved or deleted); fix the path or delete the command |
| Offline | The drive or network location can't be reached right now (for example a network drive isn't connected), so it can't be checked; check again once it's connected |
| - | URLs and locations such as `shell:` aren't checked |

For the `Command` type with only a program name (for example `cmd.exe`), the program is looked up in PATH and the programs registered with Windows (App Paths). The results only appear in Preferences; no command is changed or deleted.

The Status column also points out placeholders that won't work, without checking (a path that Check Paths found missing or offline is shown instead). The edit window explains the same when you click OK and asks whether to save anyway:

| Status | Meaning |
|---|---|
| `{query} empty` | The command has `{query}`, but no keyword, content type, hotkey or default, so nothing fills it in (it's replaced by nothing). Give it one of them, or a default such as `{query\|}` (see [Commands with an argument](#commands-with-an-argument-query)) |
| `Use {query}` | `{selection}` is for the search text of hotkeys; in a command, the selected text comes in through `{query}` (from a content type or a hotkey), and `{selection}` stays as written |
| `Unknown {date}` | Commands only replace `{query}`, `{query1}` to `{query9}` ([several arguments](#several-arguments-query1-query2)), `{hwnd}` and `{pid}`; any other `{word}` is passed as written. That's fine when the program expects it (for example `{Enter}` for a script) |

![Placeholder hints in the Status column](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-commands-placeholders.png)

![OK on a command whose {query} gets nothing: why, and Save anyway?](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/command-editor-placeholders.png)

## Fields
Each field in the edit dialog has a line of gray help text below it.

![The edit dialog of the default Ping command: {query} in the arguments, the keyword ping, the content type IP and a hotkey](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/command-editor.png)

| Field | Description |
|---|---|
| Title | The name shown in results and used for searching |
| Icon | Optional: the button at the end of the Title row shows the icon the command has in the results and changes it, see [Icon](#icon). Saved only when you chose one |
| Type | `File` file / program, `Folder` folder, `Command` program + arguments, `Url` web address / link (a web page, or a link such as `ms-settings:windowsupdate` or `mailto:`) |
| Target | Path, program or web address. Can contain `{query}`, the text typed after the keyword (see [Commands with an argument](#commands-with-an-argument-query)), for example `https://jira.example.com/browse/{query}`. Several values: `{query1}`, `{query2}` ... (see [Several arguments](#several-arguments-query1-query2)) |
| Arguments | Command-line arguments passed to the program, for example `/k ipconfig /all`. Can contain `{query}` too, also with a default for when nothing is typed after the keyword: `{query\|127.0.0.1}`, `{query\|clipboard}` (the text on the clipboard) or `{query\|}` (run without it); see [Commands with an argument](#commands-with-an-argument-query) |
| Keyword | Optional. Typing exactly this keyword puts the command first. Several keywords: separate with commas, for example `np, ㅜㅔ` (handy when you switch keyboard layouts: any of them works) |
| Content types (ContentTypes) | Optional. Content types from Preferences → Content Types (for example `IP, Text files`; pick them from the **Types** menu) the command comes first for when you select something and press `Ctrl+Alt+\` (and in the action panel of such files in the search results; a file type's **Open (Enter)** can also name it), see [Content types](Content-Types#opening-a-type-of-file-with-a-program-of-your-choice) |
| Triggers | Not saved: one line saying how the command runs besides finding it by name, for example `Keyword ping · Content types IP · Hotkey Ctrl+Alt+P`. **Set Hotkey...** opens the [hotkey window](Hotkeys) for this command (a new command can have one before it is saved); with hotkeys already set it shows a menu to edit or delete each one or add another. The hotkeys are saved with the command when you click **OK** (Cancel drops them too). In Preferences they are saved on **Apply**; from the search window (`F3`) ALTRun restarts if a hotkey changed, so it works at once |

### Icon
By default a command shows its target's icon: a program's or file's own icon, the folder icon, and for a web address the browser's icon. To give it another one, click the icon button at the end of the **Title** row in the edit dialog. Its menu:

| Menu item | What it does |
|---|---|
| (first line, gray) | The icon chosen now: its file, or "Default icon" |
| **Choose Icon File...** | Pick an `.ico`, `.png`, `.exe`, `.jpg`, `.gif` or `.bmp` file (an `.exe` gives its own icon). A file inside the Data folder is saved as a relative path (for example `Icons\github.com.png`), so it moves with the settings (a USB drive, another PC); others as the full path |
| **Download Site Icon** | Only for the type `Url` with an `http://` / `https://` address, or one starting with `www.` (fetched as `https://www....`). Visits that website once (its home page, then `/apple-touch-icon.png` and `/favicon.ico`), saves the sharpest icon it finds (PNG / ICO / JPG / GIF / BMP, at most 1 MB) as `Data\Icons\<site>.<extension>`, for example `Icons\github.com.png`, and chooses it. Commands of the same site share the file. Nothing is downloaded unless you click it; no third-party icon service is used. When no icon is found a message says so, and you can save one yourself and use Choose Icon File... |
| **Use Default Icon** | Back to the target's icon (grayed when it is already the default) |

The button shows the change at once, and follows the type and target as you edit them. The icon is saved when you click **OK** (`"Icon"` in `ALTRun.json`; no key for the default icon). If the file is deleted later, the command shows its default icon again.

Step by step: a link to a GitHub repository with GitHub's own icon
1. Preferences → Custom Commands → Add... (or `F3` on a result)
2. Title `ALTRun on GitHub`, Type **Web address / link**, Target `https://github.com/zhugecaomao/ALTRun`
3. Click the icon button at the end of the Title row → **Download Site Icon**: the button now shows GitHub's icon (saved as `Data\Icons\github.com.png`)
4. **OK**, then OK / Apply in Preferences

Web searches have the same icon button, see [Web search](Web-Search#adding-and-editing).

Besides the title and keyword, `File` / `Folder` commands also match the target's file name (without the extension) or folder name: with the Target `D:\Demo\Projects\P1001 - Riverside Park` and the title `Tower A, B, C`, typing `riverside` or `1001` finds it too. At the same match quality, a title match ranks first.

Folders open in Preferences → General → File manager (Explorer by default; Total Commander, Directory Opus, XYplorer, Arke, ZSDesk and others work too, see [File managers](File-Managers)); a folder that is already open in File Explorer is [switched to](File-Managers#folders-that-are-already-open), and "Open folders in a new tab" there opens the others in a new tab of an Explorer window already open (Windows 11 22H2 or later), of Total Commander or of Arke.

## Commands with an argument ({query})
One command for many values: `ping 10.0.0.1`, `jira ABC-123`, `maps Changi Airport`. Write `{query}` where the value goes, and optionally a default for when you type only the keyword and a space: `{query|default}`, `{query|clipboard}` or `{query|}`.

### Step by step: a Ping command
1. Preferences → Custom Commands → **Add...** (or type `ping` in the search window and press `F3` when nothing is found)
2. Fill in: Title `Ping`, Type **Command line**, Target `cmd.exe`, Arguments `/k ping {query|127.0.0.1}`, Keyword `ping`
3. Click **OK** (in Preferences also **Apply** / **OK** on the page)
4. Try it in the search window:

| You type | Then | Result |
|---|---|---|
| `ping` | `Enter` | the box becomes `ping ` (with a space) and waits for the address; the line below says what to type |
| `ping 10.0.0.1` | `Enter` | a command prompt runs `ping 10.0.0.1` |
| `ping ` (nothing after the space) | `Enter` | runs `ping 127.0.0.1`, the default |

With `/k ping {query|clipboard}` instead, copy an IP address anywhere, type `ping ` and press `Enter`: it pings the address on the clipboard (the line shows it before you press `Enter`). With a plain `{query}`, `ping ` waits until you type the address.

### The rules
Put `{query}` in the target or arguments and give the command a keyword; typing "keyword text" replaces `{query}` with the text (URL-encoded in web addresses). The rules are the same as for [web search](Web-Search#adding-and-editing) URLs, so a command and a search engine written the same way behave the same:

| Written as | `ping` (only the keyword) | `ping ` (keyword and a space, nothing after it) | `ping 10.0.0.1` |
|---|---|---|---|
| `{query}` | `Enter` completes it to `ping ` | waits for the argument (the line below says what to type) | `10.0.0.1` |
| `{query\|127.0.0.1}` | `Enter` completes it to `ping ` | runs with the default, `127.0.0.1` | `10.0.0.1` |
| `{query\|clipboard}` | `Enter` completes it to `ping ` | runs with the text on the clipboard | `10.0.0.1` |
| `{query\|}` | `Enter` completes it to `ping ` | runs with nothing in place of `{query}` | `10.0.0.1` |

Typing only the keyword never runs the command, so you can still type an argument; the keyword and a space runs the default. Examples:

| Title | Type | Target | Arguments | Keyword | Type this |
|---|---|---|---|---|---|
| Jira | Link | `https://jira.example.com/browse/{query}` | | `jira` | `jira ABC-123` |
| Ping | Command line | `cmd.exe` | `/k ping {query\|127.0.0.1}` | `ping` | `ping 10.0.0.1`; `ping ` pings 127.0.0.1 |
| Project folder | Folder | `D:\Projects\{query\|2026}` | | `pj` | `pj 2026-05`; `pj ` opens `D:\Projects\2026` |
| Google Maps | Link | `https://www.google.com/maps/search/{query\|clipboard}` | | `maps` | `maps Changi Airport`; `maps ` searches the address on the clipboard |
| Notepad | File | `notepad.exe` | `{query\|}` | `np` | `np D:\notes.txt` opens the file; `np ` opens Notepad |

- **The default**: the text between `|` and `}` (it can't contain `}`), used as written; in web addresses it's encoded like typed text. All `{query}` in the target and arguments get the same text; if several defaults are written, the first one counts. `{query}` is not case-sensitive (`{Query|x}` works too)
- **`{query|clipboard}`**: the text on the clipboard, joined into one line and at most 200 characters, read as in [web search](Web-Search#searching-the-clipboard) (not read when files are copied, or when a password manager marks it private). The result line shows the text before you press `Enter`. In a file, folder or command line (not a link) the clipboard text gets the same checks as [selected text](Content-Types#what-a-command-cant-take): a line break or a double quote is refused, and so are the characters cmd or PowerShell would run as code when the command line goes through them; the line then says why and can't be run. Text you type yourself is not checked. If the clipboard has no text, the line says "The clipboard has no text"
- **Found by its name** (not by the keyword): with a keyword, `Enter` completes it to "keyword " as above. Without a keyword, a command with a default runs with it, and a plain `{query}` is replaced by nothing
- **Selected text first**: from [Actions on selected content](Usage#actions-on-selected-content) (content types) or a [hotkey](Hotkeys), `{query}` becomes the selected text or path, whatever default is written; the default is used only when there is nothing to put there. With a hotkey and nothing selected, a command with a default runs with it (see [Hotkeys](Hotkeys))
- **Status column**: a plain `{query}` command without a keyword, content type or hotkey shows `{query} empty`, because nothing fills it in; a command with a default (also `{query|}`) doesn't. "Check Paths" skips paths containing `{query}` in any form

A new installation already has four examples among the default commands: Ping, Google Maps, Send Email (`mailto:{query}`; the address keeps its `@`) and Documents subfolder (`docs folder-name` opens a subfolder of Documents).

### Several arguments ({query1} {query2})
One command, several values: a translation with its two languages, a copy from one folder to another, a mail with an address and a subject. Write `{query1}`, `{query2}` ... (up to `{query9}`) where the words go; typing "keyword word1 word2 ..." puts the words in order. The last number written takes all the rest of the text, so the last value can have spaces.

#### Step by step: a Translate command
1. Preferences → Custom Commands → **Add...**
2. Fill in: Title `Translate`, Type **Web address / link**, Target `https://translate.google.com/?sl={query1}&tl={query2|en}&text={query3}`, Keyword `tr`
3. Click **OK** (in Preferences, also **Apply** / **OK** on the page)
4. Try it in the search window:

| Type | `{query1}` | `{query2\|en}` | `{query3}` | Then `Enter` |
|---|---|---|---|---|
| `tr fr de bonjour tout le monde` | `fr` | `de` | `bonjour tout le monde` | translates French to German |
| `tr fr "" bonjour` | `fr` | `en` (the default) | `bonjour` | translates French to English |
| `tr fr de` | `fr` | `de` | (nothing) | waits: the line below says "Type after 'tr fr de '", and `Enter` completes the box to `tr fr de ` |
| `tr` or `tr ` | | | | `Enter` completes it to `tr `, as for `{query}` |

#### The rules
- **Words**: the text after the keyword is split at spaces. Put a word with spaces in double quotes, for example `"D:\My Files"`; `""` is an empty word, which takes its default. The last number written gets the rest of the text as typed (it loses its quotes only when the whole rest is one quoted piece)
- **Defaults**: `{query2|en}` is used when that word is missing or typed as `""`. A default here is plain text: `{query1|clipboard}` is the word "clipboard" (only `{query|clipboard}` reads the clipboard). When every numbered placeholder has a default and there is no plain `{query}`, the keyword and a space run the command with the defaults, as `{query|default}` does
- **Missing words**: when a numbered placeholder without a default gets no word, the command doesn't run yet: the line says what you typed so far, and `Enter` adds a space for the next word
- **Together with `{query}`**: `{query}` still gets the whole text. With Arguments `/k echo {query1} [{query}]` (only `{query1}`, so it takes the rest too), `ex a b` gives `/k echo a b [a b]`
- **Web addresses**: each word is encoded; right after `mailto:`, `{query1}` keeps the `@` of an address
- **Selected text and hotkeys**: from [Actions on selected content](Usage#actions-on-selected-content) or a [hotkey](Hotkeys) the selection is split the same way (a selected path with spaces counts as several words: use `{query}` for paths). With too few words for the placeholders without a default, the command isn't listed for that selection, and its hotkey shows a notice instead of running. PowerShell: in `-Command` code, only `{query}` in single quotes takes PowerShell's special characters from the selection ([what a command can't take](Content-Types#what-a-command-cant-take)); with `{query1}` there, the selection gets the strict checks
- **Status column and Check Paths**: a command with `{query1}` but no keyword, content type, hotkey or defaults shows `{query} empty`, as a plain `{query}` does; "Check Paths" skips paths containing `{query1}` ... `{query9}`
- **Why not `{1}` `{2}`**: command lines already use those as text, for example PowerShell's `'{0} {1}' -f a, b` or a regular expression's `\d{1}`, and commands written that way keep working. `{query0}`, `{query10}` and other `{word}`s are passed as written

| Title | Type | Target | Arguments | Keyword | Type in ALTRun |
|---|---|---|---|---|---|
| Translate | Link | `https://translate.google.com/?sl={query1}&tl={query2\|en}&text={query3}` | | `tr` | `tr fr de bonjour` |
| Copy folder | Command line | `robocopy.exe` | `"{query1}" "{query2}" /E` | `rcopy` | `rcopy D:\Work "E:\Backup\Work 2026"` |
| Mail with a subject | Link | `mailto:{query1}?subject={query2}` | | `mail` | `mail ann@example.com Monday meeting` |

## The window you came from ({hwnd}, {pid})
`{hwnd}` and `{pid}` in the target or arguments become the handle and the process ID (in decimal) of the window that was in front before you opened ALTRun, so a script can work on that window, for example find the file it has open:

| Name | Type | Target | Arguments |
|---|---|---|---|
| Window info | Command line | `C:\Tools\WindowInfo.ahk` | `{hwnd}` |
| Process details | Command line | `powershell.exe` | `-NoExit -Command Get-Process -Id {pid} \| Format-List *` |

In an AutoHotkey script, `WinGetTitle("ahk_id " A_Args[1])` reads that window. Prefer `{hwnd}` to `{pid}`: one program often has several windows, and the handle is the one you were using. They are filled in each time the command runs, also from the actions panel for selected content (`Ctrl+Alt+\`) and when it's pinned or recently used. If that window has been closed meanwhile (or ALTRun was opened from the tray with no window in front), both become empty. "Check Paths" skips paths containing them.

## Variables in paths
| Write | Meaning |
|---|---|
| `A_Desktop` `A_DesktopCommon` | Desktop / public desktop |
| `A_MyDocuments` | Documents |
| `A_AppData` | `%AppData%` |
| `A_Programs` `A_ProgramsCommon` | Start menu "Programs" (current user / all users) |
| `A_StartMenu` `A_StartMenuCommon` | Start menu |
| `A_Startup` `A_StartupCommon` | Startup folder |
| `A_ProgramFiles` `A_WinDir` `A_Temp` | Program Files / Windows / temporary folder |
| `A_ScriptDir` | The folder ALTRun is in |
| `%Temp%` `%AppData%` `%UserProfile%` `%OneDrive%` | Environment variables: Windows' own, and [ALTRun's own](#altruns-own-environment-variables) such as `%PROJECTS%` |

`A_` variables must come first in the Target, for example `A_Desktop\Projects`. `%environment variables%` work anywhere in the Target and in the Arguments; a name that isn't a variable stays as it is written. Text typed after the keyword (`{query}`) is never expanded. A bare program name (for example `notepad`) is looked up in PATH.

## ALTRun's own environment variables
When many commands share the start of a path (for example `D:\Demo\Projects`), give it a name once in **Preferences → Variables** and write `%PROJECTS%\P1001 - Riverside Park` in the commands. When the folder moves, change the variable, not every command. Windows' own environment variables are not changed: you don't need administrator rights, and other programs don't see them.

![Preferences → Variables: PROJECTS, REPORTS built on it, a portable TOOLS folder, the Quick Note script's file, a DeepL API key for the Translate script, and PATH, which Windows already has](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-variables.png)

| Name | Value | Written in a command | Becomes |
|---|---|---|---|
| `PROJECTS` | `D:\Demo\Projects` | Target `%PROJECTS%\P1001 - Riverside Park` | `D:\Demo\Projects\P1001 - Riverside Park` |
| `exe_vscode` | `C:\Program Files\Microsoft VS Code\Code.exe` | Target `%exe_vscode%`, Arguments `"%PROJECTS%\notes.md"` | VS Code opening `D:\Demo\Projects\notes.md` |
| `TOOLS` | `A_ScriptDir\..\Tools` | Target `%TOOLS%\Everything.exe` | the Tools folder next to ALTRun's folder (handy for a portable ALTRun on a USB drive) |
| `ARCHIVE` | `%OneDrive%\Archive` | Folder `%ARCHIVE%\2026` | the Archive folder in your OneDrive |

Rules:
- **Name**: letters, digits and `_`, not starting with a digit; upper and lower case are the same (`%projects%` works too)
- **Value**: expanded once when ALTRun starts, in list order: it can use Windows' variables (`%OneDrive%`), a variable above it in the list, and start with an `A_` variable (`A_ScriptDir`, `A_Desktop`...)
- **Where they work**: everywhere ALTRun reads `%variables%`: custom commands (Target and Arguments), app folders and file search folders, Quick Switch favorites, sync tasks, the scripts folder. The data folder location can't use them (it is read before the settings)
- **Programs and scripts started by ALTRun** get them as normal environment variables (`%PROJECTS%` in a batch file, `EnvGet("PROJECTS")` in AutoHotkey, `$env:PROJECTS` in PowerShell). Programs that were already running, or are started by another program such as File Explorer, don't
- **Scripts' settings and API keys** can go here too, for example `DEEPL_AUTH_KEY` for the library's Translate script: see [Script settings and API keys](Scripts#script-settings-and-api-keys). Values are kept as plain text in `ALTRun.json`: don't share that file
- **Not used**, with the reason in the Status column: an invalid name, a name already used above in the list (only the first counts), a name Windows already has (for example `PATH` or `OneDrive`: changing it would change it for every program ALTRun starts), an empty value. The Status column also shows what a value expands to when it uses other variables
- Changes take effect when you click **OK** or **Apply** (ALTRun restarts); the app and file indexes are rebuilt, since their folders may use the variables

### Writing paths with your variables
New commands use your variables by themselves. When a command is made from a path (Send To, dragging files into Preferences, the **...** button next to Target, `F3` on a file or folder in the results) and the path starts with a variable's value, the Target is written with that variable: with `LIBRARY` = `%OneDrive%\Documents\Library`, sending `C:\Users\me\OneDrive\Documents\Library\Reports 2026` gives Target `%LIBRARY%\Reports 2026`.
- Only your own variables are used, not Windows' (`%OneDrive%`), and only those whose value is a full path (an API key is never used)
- The variable with the longest value wins; a value matches whole folders only (`D:\Library` doesn't match `D:\Library2`), case-insensitive
- A variable whose value is a file (`exe_vscode` above) is used when the target is that file
- Only the Target; the Arguments are left as they are

For the commands you already have, Preferences → Custom Commands → **More ▾**:
- **Use Variables in Paths**: writes the targets with your variables, also those written with Windows' variables (`%OneDrive%\Documents\Library\x` → `%LIBRARY%\x`)
- **Expand Variables in Paths**: writes the targets in full (`%LIBRARY%\x` → `C:\Users\me\OneDrive\Documents\Library\x`, `A_ScriptDir\Tools` → the folder)

Both change the commands the list shows (type in the filter box first to change only some of them; right-click a command to change only that one), skip URLs, and first ask with how many will change and the first few. Nothing is saved until you click **OK** or **Apply**; **Cancel** leaves the commands as they were. While Preferences is open, the variables as edited on the Variables page are used.

The settings keep `%VARIABLE%` as written, so they still work on another PC with other folders. Where a real path is needed, ALTRun expands it: copying the path (`Alt+Enter`), the Windows context menu, `Tab` into a folder, marked files, dragging a result out, content types and Edit.
