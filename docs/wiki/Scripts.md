**English** · [中文](Scripts-zh)

# Scripts

## Script library

**Ready-made scripts** (translation, a Total Commander command palette, file hashes and more) are in the [script library](https://zhugecaomao.github.io/ALTRun/#scripts) on the website: download one into the `Scripts\` folder and use it. Wrote one others could use? [Contribute it to the library](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/README.md#contributing-a-script--投稿脚本) with a pull request.

## Your own scripts

Put your own scripts into the `Scripts\` folder and you can find and run them by name or keyword in the search window, like Raycast's Script Commands.
- **Where**: beside the program when its folder is writable, otherwise `%APPDATA%\ALTRun\Scripts`; another folder can be set in Preferences → Scripts → Folder and search → **Folder** (for example one you keep in sync elsewhere; empty = the default, shown in gray in the box). Preferences → Scripts → "Open Scripts Folder", or search for "Open Scripts Folder". It starts empty: ready-made scripts are in the [script library](https://zhugecaomao.github.io/ALTRun/#scripts) (Preferences → Scripts → "Browse Script Library")
- **Subfolders**: only the scripts in the folder itself are read, unless **Include subfolders** (Preferences → Scripts → Folder and search) is ticked (off by default; since test build 2026.12.16.26). Then the scripts in its subfolders are found and run like the others, up to three levels down, and run in their own folder. Folders named `Lib` (AutoHotkey's library folder, for `#Include` files), `node_modules` or `venv`, and folders whose name starts with `.` or `_`, are skipped: keep helper files and libraries there and they don't show up as commands
- **Files that aren't commands**: a script file whose name starts with `_` or `.` isn't read, in the folder itself and in its subfolders (since test build 2026.12.16.66). Name files other scripts `#Include` that way, or scripts you only start by double-clicking: `_tray settings.ahk` stays beside your scripts, but isn't in the search results or the list in Preferences. A hotkey set for such a script no longer works; rename the file without the `_` to use it from ALTRun again
- **Kinds**: `.ahk` and `.ah2` (AutoHotkey v2, run with the AutoHotkey inside ALTRun, nothing else to install; for an AutoHotkey v1 script, make a [custom command](Custom-Commands) that opens the file instead: it runs with the program Windows opens `.ahk` files with), `.ps1`, `.bat` / `.cmd`, `.py` (needs Python)
- **Only scripts in the results**: type **`script `** (all of them) or **`script name`**. Typing just `script`, without the space, shows a hint after the names that start with "script"; `Enter` on it completes `script `; while typing, e.g. `scr`, the hint is at the end of the list. Change the keyword in Preferences → Scripts → Folder and search → "Search keyword"
- **On / off**: **Turn on script commands** at the top of Preferences → Scripts (on by default) is the same setting as "Scripts" on the Features page; the two stay in step. While it is off, scripts are not in the search results or in the actions for selected content, and the rest of the page is grayed out (the tabs can still be looked at)

Preferences → Scripts, on three tabs:

| Tab | What is there |
|---|---|
| **Scripts** | The scripts found, with what the selected one is and needs; edit, run, filter; "Open Scripts Folder" and "Browse Script Library" |
| **Folder and search** | The **Folder**, **Include subfolders** and the **Search keyword** |
| **Write your own** | The [settings a script can have](#settings-in-the-script) in the comments at its top, each with a short explanation |

- **The list**: the folder's own scripts first, then each subfolder's, with a **Folder** column when a script is in a subfolder. The **Filter** box below the list shows only the scripts with all its words in a column (the folder too; pinyin initials work for Chinese names). Select a script to see its description (when provided), requirements, declared network access and full path below the list; when it is longer than four lines, rest the mouse on it to see all of it. Double-click a script to edit it in the text editor set in Preferences → General → **Text editor**; when none is set, with the program registered for the file type's **Edit** action, else Notepad.
- **Edit**, **Run** and **More** below the list are about the selected script, and gray until you select one. **Edit** does the same as a double-click. **Run** runs it; one that needs an argument opens the search window with its keyword typed, ready for the text. **More** has the rest of the right-click menu
- **Right-click** a script, or press the Menu key / `Shift+F10`, for **Edit**, **Edit with** *program* (only when a text editor is set and Windows registers another program for the type's **Edit**, for example Notepad++ for `.ahk` while the text editor is VS Code), **Run**, **Update to …** (a [newer version in the script library](#updates-of-library-scripts)), **Reveal in File Manager** and **Copy Path**

![Preferences → Scripts](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-scripts.png)

![Preferences → Scripts → Folder and search](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-scripts-folder.png)

An AutoHotkey script run again before its last run has ended stops at AutoHotkey's "An older instance of this script is already running. Replace it?" prompt, unless it says what to do: put `#SingleInstance Off` under `#Requires` in a script that does one thing and ends, so both runs go ahead. A script with a window: `#SingleInstance Force` closes the open window and opens a new one; to keep it and bring it to the front instead, use `Off` and look for the window yourself, as the library's PT Tools does.

## Settings in the script

Comments at the top of a script can hold these settings (the comment markers `;` `#` `REM` `::` `//` all work; all are optional). Preferences → Scripts → **Write your own** has a short version of this table:

![Preferences → Scripts → Write your own](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-scripts-write.png)

| Setting | Description |
|---|---|
| `@altrun.title name` | The name shown; the file name by default |
| `@altrun.keyword keyword` | An exact match ranks first |
| `@altrun.argument hint` | Needs an argument: type "keyword text" and the text is passed to the script as its first argument; when only the name is found, `Enter` completes it to "keyword " |
| `@altrun.argument_optional true` | With `@altrun.argument`: the argument may be left out, like `{query\|clipboard}` in a [custom command](Custom-Commands#commands-with-an-argument-query). "keyword" + `Enter` completes "keyword "; `Enter` again runs the script without an argument, and the script decides what to use (for example the clipboard). A hotkey with nothing selected runs it the same way. Not for live results (`filter`) |
| `@altrun.mode window` | Default: runs normally (with a window) |
| `@altrun.mode silent` | Runs in the background and shows the last line of its output as a notification when done (nothing printed: "done"); when it fails (ends with an exit code other than 0, can't start, or is stopped after 2 minutes), the first line of its error output or the reason |
| `@altrun.mode output` | Runs in the background and opens all of its output in the text editor (Preferences → General) when done, or, when none is set, with the default program for `.txt` files (usually Notepad); its error output follows after an empty line. The text is written to a file in the temporary folder (`%TEMP%\ALTRun-script-*.txt`; a later background run deletes it once it is a day old); when that fails (disk full, no access to the folder), a notification says "Can't write the output to a file" and why |
| `@altrun.mode filter` | Live results: typing "keyword text" runs the script while you type and shows what it prints as results (see [Live results](#live-results) below). Needs a keyword; `.ahk`, `.py` and `.ps1` only |
| `@altrun.filter altrun` | With `filter`: run the script once when you type the keyword, then let ALTRun filter what it printed while you type (see below) |
| `@altrun.selection Text, PDF` | [Content types](Content-Types) (built-in or your own, separated by commas): the script is offered in the actions panel (`Ctrl+Alt+\`) of such a selection, after the custom commands, and the selection is passed to it as its first argument (several files: one argument each) |
| `@altrun.types Text, PDF` | Another name for `@altrun.selection` (the settings call them `ContentTypes`); with both lines, the types of both count |

The optional script-library metadata in the first 30 lines can provide `@altrun.description`, `@altrun.description_zh`, `@altrun.requires`, `@altrun.requires_zh` and `@altrun.network`. The selected-script details show the description, requirements and declared hosts; set `@altrun.network none` to state that a script does not connect to the network. The `_zh` fields provide Chinese text when available. These fields describe the script; they do not change how it runs. `@altrun.version` (the version, a date) and `@altrun.min_altrun` (the oldest ALTRun it works with) are used for [updates of library scripts](#updates-of-library-scripts); the details show the version.

### Updates of library scripts
Each library script has a version (`@altrun.version`, a date like ALTRun's versions). With the automatic update check (Preferences → General → "Check for updates automatically", "Check for Updates" in the tray menu, and `update test`) ALTRun also reads the library's list of versions on the website (`scripts.json`), but only when the Scripts extension is on and your `Scripts\` folder has a library script (one with an `@altrun.network` line). It compares the **contents** of your copies, not only the version line:

| Your copy | What you see |
|---|---|
| The newest version | Nothing |
| An older version of the library, unchanged | **"Script Update Available: Translate"** in the empty search box (typing `update` finds it too). `Enter` updates it; `→`: **Browse Script Library** or **Skip These Versions** (you'll be told again when there is a newer one) |
| Changed by you (its content isn't any version of the library) | The same row says so, and `Enter` opens the script library to compare: your copy is never replaced |

Several scripts share one row ("Script Updates Available: Translate, OCR"); `Enter` updates the unchanged ones. Preferences → Scripts shows the selected script's version and the newer one below the list, and **More** (or right-click) → **Update to …** updates just that script.

An update downloads the script from this repository on GitHub (raw.githubusercontent.com; the CNB mirror, cnb.cool, when that fails), checks its SHA256 against the list, keeps your old copy next to it as `name.ahk.bak` (an older `.bak` is overwritten) and then replaces it. A copy you changed after the check isn't replaced. When the new version connects to websites your copy didn't (`@altrun.network`), it asks first. An update that needs a newer ALTRun (`@altrun.min_altrun`) isn't offered until you update ALTRun. A copy saved with other line endings (for example by git or an editor) still counts as unchanged. Skipped versions are kept in `Data\Update.json`.

### Examples

Example (`Scripts\Hash.ps1`):
```powershell
# @altrun.title    File hash
# @altrun.keyword  hash
# @altrun.argument file path
# @altrun.mode     output
Get-FileHash -Algorithm SHA256 $args[0] | Format-List
```
Type `hash D:\Downloads\setup.exe` and press `Enter`; the SHA256 opens in your text editor. Pick a keyword that isn't used by a default command (for example `ping` already belongs to the built-in Ping command).

A script that runs in the background and shows the last line it prints as a notification (`Scripts\Today.ahk`; change the mode to `output` to read everything it prints in your text editor):
```autohotkey
; @altrun.title  Today's date
; @altrun.mode   silent
FileAppend(FormatTime(, "dddd, d MMMM yyyy") ", week " SubStr(FormatTime(, "YWeek"), 5), "*")
```

## Script settings and API keys

Some scripts read a setting from an environment variable: an API key, a folder, a file. The easiest place for them is **Preferences → Variables** (see [ALTRun's own environment variables](Custom-Commands#altruns-own-environment-variables)): **Add...**, type the name and the value, **OK**. ALTRun restarts, and every script it starts from then on gets the variable. No Windows settings, no administrator rights.

The library's scripts read these:

| Script | Variable | What it is |
|---|---|---|
| Translate | `DEEPL_AUTH_KEY` | Your DeepL API key (the `fy` list has a row that opens this page, see [the example below](#example-live-translation)) |
| Translate | `MYMEMORY_EMAIL` | Your e-mail address: MyMemory allows more characters a day |
| OCR | `VOLC_AK`, `VOLC_SK` | Volcengine access keys for online OCR (use an IAM sub-user allowed only for OCR) |
| OCR | `ALTRUN_OCR_ENGINE` | `windows`: always the offline Windows OCR |
| OCR | `ALTRUN_OCR_LANG` | The offline OCR's language, for example `zh-Hans-CN`, `en-US`, `ja` |
| Quick Note | `QUICKNOTE_FILE` | The notes file's full path, for example `%OneDrive%\Notes.md` |
| Save Screenshot | `ALTRUN_SHOT_DIR`, `ALTRUN_SHOT_PREFIX` | The folder Save As opens in (with a file name made from the date and time), and the start of that name |

- **Kept as plain text**: the values, API keys included, are saved as they are in `ALTRun.json` in the data folder, so they go wherever that file goes: to OneDrive when the data folder is there, on the USB drive with a portable ALTRun, into backups. Don't send `ALTRun.json` to anyone; to report a problem use **Report a Problem** (Preferences → Advanced), which never includes it. Where you can, use a key that can do only what the script needs (DeepL's free plan, an OCR-only sub-user), so a key that gets out can do little.
- **Already set in Windows?** A Windows user environment variable of the same name (an earlier Translate saved its key there) still works, and it comes first: ALTRun's item shows "In Windows, not used" in the Status column. To keep the settings in one place, delete it in Windows (Windows search: "Edit environment variables for your account") and add it in Preferences → Variables. The library's scripts don't write Windows' environment variables.
- **Your own scripts** read them like any environment variable: `EnvGet("NAME")` in AutoHotkey, `$env:NAME` in PowerShell, `%NAME%` in a batch file, `os.environ["NAME"]` in Python. Don't write a key in the script itself, so the script can be shared.

## Scripts for selected content
With `@altrun.selection`, select something of that type in any program and press `Ctrl+Alt+\`; the script is in the list.

What a script receives (since 2026.11.25; the same for text in the [clipboard history](Clipboard)'s `→` panel):

| Script | Text with line breaks or `"` | Characters a shell treats specially |
|---|---|---|
| `.ahk` / `.py` | passed as it is (ALTRun quotes the argument itself) | passed as text (no shell in between) |
| `.ps1` | passed as it is | passed as text: it is an argument after `-File`, not code. Text starting with a dash (`-Verbose`) is refused: PowerShell would read it as a parameter of the script ([details](Content-Types#what-a-command-cant-take)) |
| `.bat` / `.cmd` | refused: cmd can't take them safely | `& \| < > ^ % !` refused |

A refused script stays in the list with the reason in gray and doesn't run. Windows limits a command line to 32767 characters: for very long text (a whole article), let the script read the clipboard itself (`A_Clipboard` in AutoHotkey, `Get-Clipboard` in PowerShell).

The "Content types" column of Preferences → Scripts shows each script's types.

Example (`Scripts\Hash selected.ps1`): select one or more files in Explorer, press `Ctrl+Alt+\` and pick it; their SHA256 hashes open in the text editor. `File, Files` covers one file and several:
```powershell
# @altrun.title     SHA256 of the selected files
# @altrun.selection File, Files
# @altrun.mode      output
Get-Item -LiteralPath $args | Where-Object { -not $_.PSIsContainer } | Get-FileHash -Algorithm SHA256 | Format-List Path, Hash
```

## A hotkey for a script
In Preferences → Hotkeys, **Choose...** lists the scripts too (stored as `"Action": "script:<file name>"`, for example `script:hash.ps1`; a script in a subfolder with its path from the Scripts folder, for example `script:Tools\OCR.ahk`, so scripts with the same name in two folders are told apart). A script with `@altrun.argument` or `@altrun.selection` gets the selection as its argument, with the same checks; with nothing selected, one with an argument and a keyword opens the search window with the keyword typed (one whose argument is optional runs without it). Renaming the file breaks the hotkey: it is shown in red as `(script not found) script:<file name>` until you choose the script again.

**To type the text yourself instead of taking the selection**: choose "Search in ALTRun" as the action, with the keyword and a space as the text, for example `note ` (the library's Quick Note). The hotkey opens the search window with `note ` typed, ready for the rest. A hotkey for the script itself first presses `Ctrl+C` to get the selection: with nothing selected that takes a moment (up to 2 seconds), and some editors (Notepad++ for one) then copy the whole line the cursor is on.

| Hotkey | With text selected | With nothing selected |
|---|---|---|
| "Search in ALTRun", `note ` | Opens the search window for you to type the note | The same |
| The Quick Note script | Adds the selected text as a note | Opens the notes file |

**Another Scripts folder**: when you change the folder in Preferences → Scripts → Folder and search, **OK** / **Apply** also updates the hotkeys, where the new folder has the very same file:

| Scripts folder before → after | The hotkey before → after |
|---|---|
| `D:\Scripts` → `D:\Scripts\Tools` | `script:Tools\OCR.ahk` → `script:OCR.ahk` |
| `D:\Scripts\Tools` → `D:\Scripts` | `script:OCR.ahk` → `script:Tools\OCR.ahk` (tick **Include subfolders**, or it isn't found) |
| `D:\Scripts` → `E:\Scripts`, a copy of the first with the same subfolders | `script:Tools\OCR.ahk` stays and runs the copy |
| `D:\Scripts` → a folder without that script | Stays, shown in red. It works again when you change the folder back |

- A script in another place that only has the same file name isn't taken: it could do something else. Choose it again in the hotkey
- A hotkey that is red already isn't repaired by itself. Choose its script again; or change the folder back, **Apply**, and change it once more
- This only happens in Preferences, not when you move files in the file manager or edit the settings file

![Choose... filtered by .ps1: only the scripts](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/command-picker-scripts.png)

![The hotkey window for a script: the selected text or file is passed as its argument](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/hotkey-editor-script.png)

## Output, editing and reloading

In `.ahk` scripts, write output with `FileAppend("text", "*")`. Adding, removing or changing scripts takes effect right away without reloading; select a script and press `F3` to edit it, as with a double-click in Preferences → Scripts: with the text editor in Preferences → General → **Text editor** when set (parameters allowed), else the program registered for the file type's **Edit** action, else Notepad.

## Background scripts
Background scripts (`silent` / `output`) are started directly, not through cmd, so `&`, `|`, `>` or quotes in the argument are just text (`.bat` / `.cmd` still run through cmd, so a double quote in their argument is refused). They get the same variables as [results that run the script](#live-results): `ALTRUN_ACTION` (`run`), `ALTRUN_ARG` (the first argument), `ALTRUN_KEYWORD`, `ALTRUN_VERSION` and the window in front before (`ALTRUN_HWND`, `ALTRUN_PID`, `ALTRUN_PROCESS`); scripts that run normally (`window`) don't. A background script may run for at most 2 minutes, then it is stopped (what it started keeps running). Its output is read as UTF-8 when it is; otherwise an `.ahk` script's as the system's ANSI code page (what `FileAppend("text", "*")` writes) and the others' as the console's code page.

## Live results

With `@altrun.mode filter`, a script becomes a search source of its own, like Alfred's Script Filter. Type its keyword and a space: ALTRun runs the script with what you type after it and shows what it prints as results, which open, copy, show the actions panel (`→`) and edit the script (`F3`) like any other result.

![Live results of a script](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/script-filter.png)

```autohotkey
; @altrun.title    Find Project
; @altrun.keyword  proj
; @altrun.mode     filter
query := A_Args[1]
out := ""
Loop Files, "D:\Projects\*" query "*", "D"
    out .= A_LoopFileName "`t" A_LoopFileFullPath "`t" A_LoopFileFullPath "`tfolder`n"
FileAppend(out, "*", "UTF-8-RAW")
```
Type `proj alt`: the folders under `D:\Projects` whose names contain "alt" are listed; `Enter` opens one.

### What the script gets
It gets the text after the keyword as its first argument (`""` when nothing is typed yet) and in the variable `ALTRUN_QUERY` (also `ALTRUN_KEYWORD` and `ALTRUN_VERSION`). In `.ps1` scripts use `$env:ALTRUN_QUERY`. The window that was in front before ALTRun was shown is in `ALTRUN_HWND` (its handle, a decimal number, the same as `{hwnd}` in custom commands), `ALTRUN_PID` and `ALTRUN_PROCESS` (its program's file name, e.g. `TOTALCMD64.EXE`); they aren't set when that window is gone. A script can list commands for that program, e.g. `if (EnvGet("ALTRUN_PROCESS") = "TOTALCMD64.EXE")`. The script is started directly, not through cmd, so `&`, `|`, `>` or quotes in the text are just text.

### What it prints
Either:
- one result per line, separated by tabs: `title⇥subtitle⇥target⇥type⇥icon` (only the title is needed; the target is the title when left out), or
- JSON, the same names as Alfred's Script Filter:
```json
{"items": [
  {"title": "ALTRun", "subtitle": "D:\\Projects\\ALTRun", "arg": "D:\\Projects\\ALTRun", "type": "folder", "uid": "altrun"},
  {"title": "Wiki", "arg": "https://example.com/wiki", "icon": "C:\\Icons\\wiki.ico"}
]}
```

| Field | Meaning |
|---|---|
| `title` | Required |
| `subtitle` | The gray line under the title |
| `arg` | What `Enter` works on; the title when left out |
| `type` | `file`, `folder`, `url` (opened), `text` (copied) or `script` (runs the script again with `arg`, see below). When left out it follows the target: a web address is `url`, `C:\...` or `\\server\...` is `file` (`folder` when it ends with `\`), anything else `text` |
| `icon` | A local `.ico` / `.png` / `.exe` / `.dll` file; web addresses aren't used. When left out, the file's own icon for files and folders |
| `uid` | Lets ALTRun learn which result you choose for what you type, as for other results; without it the script's order is kept |
| `valid` | `false`: the row can't be run (a hint); with `autocomplete`, `Enter` puts "keyword autocomplete" into the search box |
| `autocomplete` | The text after the keyword that `Tab` (or `Enter` on a row that can't run) fills in |
| `match` | With `@altrun.filter altrun`: the text ALTRun matches what you type against, instead of the title |
| `text.largetype` | The text `Ctrl+L` shows large |

Write UTF-8: in `.ahk` scripts `FileAppend(text, "*", "UTF-8-RAW")`; Python and PowerShell already write UTF-8 when run by ALTRun.

### When it runs
It runs as soon as you type the keyword and the space, then each time you stop typing for a moment (0.15 s). A run still going is stopped when a new one starts, when you leave the keyword or close the search window, together with any program it started. While it runs, the last results stay; "Running..." shows only when there is nothing yet after 0.3 s. A run can take up to 10 s. Results are kept until the search window closes, so `Backspace` back to a text you already searched shows them at once.

When you press `Enter` before the results are there, ALTRun waits for the results of what you typed and then runs the first one (since 2026.12.16.52). Typing on, moving the selection or closing the window meanwhile calls it off, and nothing runs when the script fails or finds nothing. A row you moved to with the arrow keys runs at once. With only the keyword and a space typed, `Enter` does nothing until the results are there.

### Results that run the script
For a result with `"type": "script"`, `Enter` closes the search window and runs the same script again in the background, with the result's `arg` as its first argument and in `ALTRUN_ARG` (in `.ps1` scripts `$env:ALTRUN_ARG`). `ALTRUN_ACTION` is then `run` (`filter` while it lists results); the text typed and the window variables are the same. So one script can be a command palette for the program in front: list the commands that fit `ALTRUN_PROCESS`, and run the one chosen on the window `ALTRUN_HWND`:
```autohotkey
; @altrun.keyword np
; @altrun.mode    filter
if (EnvGet("ALTRUN_ACTION") = "run") {                ; Enter on a result: do it
    hwnd := EnvGet("ALTRUN_HWND")
    if (hwnd != "" && A_Args[1] = "upper") {
        WinActivate("ahk_id " hwnd), A_Clipboard := ""
        Send("^c"), ClipWait(1), Send("{Text}" StrUpper(A_Clipboard))
    }
    FileAppend("Done", "*")                          ; the last line printed is shown as a notification
    ExitApp
}
if (EnvGet("ALTRUN_PROCESS") = "notepad.exe")        ; listing: only for Notepad
    FileAppend("Selection to upper case`t`tupper`tscript`n", "*", "UTF-8-RAW")
```
The window closes first, so the program you came from is in front again. What the script starts (an editor, a folder window) keeps running when it ends. After it ends, the last line it printed, if any, is shown as a notification; when it fails (can't start, ends with an exit code other than 0, or is stopped after 2 minutes) the reason is shown. Arrow `→` on such a result: run it, or copy its `arg` (`Alt+Enter`).

### A list ALTRun filters
When the list doesn't depend on what you type (your projects, servers, bookmarks of a tool), add `@altrun.filter altrun`. The script then runs once, with an empty text, when you type the keyword and the space; ALTRun keeps what it printed until the search window closes and filters it as you type, the same way it matches other results (fuzzy, pinyin initials too), on `match` or else the title, best match first. Nothing runs while you type, so this suits slow starters such as PowerShell. Such a list can have up to 2,000 results (other live results: the first 200).

### When something goes wrong
One row says what went wrong (the first line the script wrote to its error output, its exit code, the JSON problem, or the time-out). `Enter` on it edits the script, `Ctrl+L` shows all of the error output. A script that prints nothing shows "No results".

![A live-results script that failed: the error row](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/script-filter-error.png)

### Speed
An `.ahk` or `.py` script starts in a fraction of a second; Windows PowerShell takes noticeably longer to start, so a `.ps1` script feels slower: use `@altrun.filter altrun` when you can. A hotkey for a live results script opens the search window with its keyword and the selected line of text. Live results scripts aren't offered for selected content.

### Example: live translation
Type `fy` and some text: the translation appears as you type (Chinese → English, other languages → Chinese; Japanese is told from Chinese by its kana); `Enter` copies it, `Ctrl+Enter` pastes it into the window you came from. Without any setup it uses the free [MyMemory](https://mymemory.translated.net/doc/spec.php) service, which allows a number of characters per day for each network address (a shared office or school network reaches it sooner; your e-mail address in `MYMEMORY_EMAIL` raises the limit, see [Script settings and API keys](#script-settings-and-api-keys)). For better translations, set your own [DeepL](https://www.deepl.com/pro-api) API key (the free plan, 500,000 characters a month, is enough); when DeepL's characters for the month are used up, MyMemory translates instead. **The text you type after `fy` is sent to MyMemory or DeepL** while you type; ALTRun itself sends nothing. Each pause in typing sends the whole text again, so a sentence typed letter by letter can count several times its length against the limit; the hotkey below sends it once.

1. Download [Translate.ahk](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/Translate.ahk) ([raw file](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/scripts/Translate.ahk): right-click → Save link as) into the `Scripts\` folder (Preferences → Scripts → Open Scripts Folder). It translates with MyMemory right away.
2. Optionally, DeepL: type `fy`, choose **Set a DeepL API key (optional)** and press `Enter`: Preferences → Variables opens. Click **Add...**, enter the name `DEEPL_AUTH_KEY` and your key as the value (on deepl.com: Account → API Keys), and click **OK** (see [Script settings and API keys](#script-settings-and-api-keys)). If DeepL doesn't accept the key, a row says so when you type. To go back to MyMemory, delete the variable there.
3. Optionally give it a hotkey: Preferences → Hotkeys with the action "Search in ALTRun" and the search text `fy {selection}`: select some text in any program and press it to see the translation. The selection is put on one line, and only its first 100 characters are used.

Before you type, the row says which service it uses. When MyMemory's limit for the day is used up, or DeepL doesn't accept the key, a row says so, with the row to set a key below it; no connection shows as an error row. MyMemory answers with the best match of its translation memory: the script uses its machine translation when it lists one, but a short phrase can still get a human entry that doesn't fit; use DeepL when you need reliable translations. To translate into another language, change `target` in the script's `DeepL` and `MyMemory` parts (DeepL's codes, for example `JA`, `DE`, `EN-GB`; MyMemory's, for example `ja`, `de`, `en-GB`).

### Example: Total Commander commands
A command palette for [Total Commander](https://www.ghisler.com): type `tc` and part of a command's name, in English or in the language Total Commander uses (pinyin initials too), and `Enter` runs it in Total Commander. It lists Total Commander's internal commands (`cm_...`, from `TOTALCMD.INC`, named by its language file when there is one, e.g. Chinese) and your own commands (`em_...`, from `usercmd.ini`, by their menu text). It works on the Total Commander window you came from, or else the one used last. Needs ALTRun 2026.11.23 or later.

1. Download [TC Commands.ahk](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/TC%20Commands.ahk) ([raw file](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/scripts/TC%20Commands.ahk): right-click → Save link as) into the `Scripts\` folder (Preferences → Scripts → Open Scripts Folder).
2. In Total Commander, open ALTRun and type `tc ` (with the space): the commands are listed; type to filter, `Enter` to run.
3. Optionally give it a hotkey in Total Commander: Preferences → Hotkeys → Add..., the action "Search in ALTRun", the search text `tc ` (with the space), works in "only in windows matching" `ahk_class TTOTAL_CMD`, and a key such as `Ctrl+Shift+P` (it then does this instead of what the key did in Total Commander, if anything). Use "Search in ALTRun" rather than the script itself as the action: a hotkey for a script first copies the selection, which in Total Commander copies the selected files.

How it works: the script reads `TOTALCMD.INC` in Total Commander's program folder, and `wincmd.ini` (where `COMMANDER_INI`, the registry value `IniFileName` or the program folder says, else `%APPDATA%\GHISLER`) for the language file and the folder of `usercmd.ini`. `Enter` sends a `cm_` command as its number (the message `WM_USER+51`) and an `em_` command by name (`WM_COPYDATA`), as Total Commander's documentation describes. A Total Commander running as administrator doesn't accept them from ALTRun. Commands that need parameters (`CD <directory>` and the like) aren't listed.

### Example: reminders
Type `timer` and a time, and a reminder window comes up then: `timer 25m`, `timer 1h30m Tea` (the text after the time is shown in the window), `timer 15:30 Send the drawings` (at 15:30 today, or tomorrow when that has passed). Durations can be `90s`, `25m`, `1.5h`, `1h30m`, `1h30` or just `25` (minutes), also in Chinese (`25分钟`, `2小时`); up to 7 days. `Enter` starts it.

1. Download [Timer.ahk](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/Timer.ahk) ([raw file](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/scripts/Timer.ahk): right-click → Save link as) into the `Scripts\` folder (Preferences → Scripts → Open Scripts Folder).
2. Type `timer 25m Tea` and press `Enter`; a notification says when it will remind you.
3. `timer ` (with the space) lists the running reminders with the time left; `Enter` on one cancels it.

When it is time, a small window stays on top of the other windows with the text and a sound, without taking the keyboard from the window you are typing in. **OK** closes it; **Remind me in 5 min** brings it back 5 minutes later. A computer that sleeps through the time shows the reminder when it wakes up.

Each reminder waits in a small program of its own, with no tray icon, so it doesn't matter whether ALTRun keeps running. Reminders are lost when Windows restarts or you sign out. The script doesn't connect to the network.

### Example: color picker
Type `color ` (with the space) and press `Enter` on **Pick a color from the screen**: a magnifier follows the mouse and shows the color under it. Click (or press `Enter` / `Space`) to pick it: its HEX (`#FF8800`) is copied and a notification shows it with its RGB. The arrow keys move the mouse 1 pixel; `Esc` or a right click cancels. Your last 10 colors are listed under the picker, each with a swatch: `Enter` copies one, `Tab` shows it in the other formats.

Type a color after `color ` to get it in HEX, RGB, HSL, the three numbers for color dialogs (Office and others), AutoHotkey (`0xRRGGBB`) and Windows COLORREF (`0xBBGGRR`); `Enter` copies one. It understands `#F80`, `#FF8800`, `FF8800`, `0xFF8800`, `rgb(255, 136, 0)`, `255 136 0` and `hsl(32, 100%, 50%)`.

1. Download [Color Picker.ahk](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/Color%20Picker.ahk) ([raw file](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/scripts/Color%20Picker.ahk): right-click → Save link as) into the `Scripts\` folder (Preferences → Scripts → Open Scripts Folder).
2. Type `color ` and press `Enter` to pick, or type `color #FF8800` to convert.

The recent colors are kept in `Color Picker.ini` next to the script. Picking ends by itself after 100 seconds. Over the window of a program running as administrator, the click and keys may not reach the picker unless ALTRun runs as administrator too. The script doesn't connect to the network.
