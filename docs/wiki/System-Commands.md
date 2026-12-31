**English** · [中文](System-Commands-zh)

# System commands and terminal

## System commands
Type the name in the search box (English, Chinese or the Id all work); they can also be used in custom hotkeys.

![System commands: lock](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/system.png)

| Id | Command |
|---|---|
| **ALTRun** | |
| `Preferences` | ALTRun Preferences |
| `Preferences.Appearance` etc. | ALTRun Preferences: Appearance (one per settings page, opening that page directly; type the page name to find it, for example `appearance` or `hotkeys`) |
| `Reload` | Reload ALTRun |
| `RebuildIndex` | Rebuild ALTRun Index |
| `CheckUpdate` | Check for ALTRun Updates |
| `UpdateTest` | Update to the ALTRun Test Build: installs the newest test build to try a fix before the next release (see [One-key updates](Installation#one-key-updates)) |
| `About` | About ALTRun: opens the Advanced page of Preferences (version, project page, check for updates) |
| `Log` | Open ALTRun Log; `Ctrl+Enter` opens the folder it is in, with the log selected. Without a log yet, it says where to turn one on (Preferences → Advanced, "Write a debug log") |
| `Quit` | Quit ALTRun |
| **System** | |
| `Lock` `Sleep` `Hibernate` | Lock Screen / Sleep / Hibernate |
| `Shutdown` `Restart` `Logoff` | Shut Down / Restart / Log Off (confirmed first) |
| `EmptyRecycle` | Empty Recycle Bin (confirmed first) |
| `MonitorOff` | Turn Off Monitor |
| `ShowIP` | Show IP Address |
| `WindowInfo` | Window Info: the title, class, program, path, process ID, handle, position and size of the window in front, and of any window you drag the finder tool onto (with the control under the mouse); Copy All, Open Folder. Handy for the window lists in Preferences and a hotkey's "Works in" |
| `SwitchWindow` | Switch Window: lists the open windows; `Enter` goes to the one you used before (see [Switching with one key](Window-Switching#switching-with-one-key)) |
| `HideWindow` | Hide Window: hides the window in front until you show it again (see [Hiding windows](Window-Switching#hiding-windows)) |
| `HiddenWindows` | Hidden Windows: lists the windows hidden with ALTRun; `Enter` shows one again |
| `ShowHiddenWindows` | Show All Hidden Windows |
| `TerminalHere` | Open a terminal in the current folder of the window in front (File Explorer, Total Commander, Directory Opus, XYplorer, Arke, ZSDesk; see [File managers](File-Managers)) |
| `SearchHere` | Search Current Folder: search in the current folder of the window in front and its subfolders; from Explorer, `Enter` shows the result in that window (see [Searching the current folder](File-Search#searching-the-current-folder)) |
| **Clipboard text** (converted and put back on the clipboard) | |
| `TextUpper` `TextLower` `TextTitle` | UPPERCASE / lowercase / Title Case |
| `TextSortAsc` `TextSortDesc` | Sort lines |
| `TextTrimLines` `TextRemoveBlank` `TextDedupe` | Trim each line / remove blank lines / remove duplicate lines |
| `TextReverse` | Reverse text |
| `TextToTraditional` `TextToSimplified` | Simplified → Traditional / Traditional → Simplified Chinese, character by character. Traditional → Simplified covers the common characters (`請於週五前發送` → `请于周五前发送`). Simplified → Traditional leaves characters with several Traditional forms, such as 后 (後 / 后) and 制 (製 / 制), as they are or uses the usual one: check the result |
| `TextUrlEncode` | URL encode |
| **Windows tools** | |
| | Task Manager, Control Panel, Windows Settings, Device Manager, Services, Registry Editor, Event Viewer, Disk Management, Computer Management, Task Scheduler, Programs and Features, System Properties, Network Connections, Windows Defender Firewall, Resource Monitor, Disk Cleanup, System Configuration, Group Policy Editor, Command Prompt, PowerShell, File Explorer, Recycle Bin, This PC, Devices and Printers, Notepad, Calculator, Paint, About Windows |

Windows tools that are programs or consoles (Command Prompt, PowerShell, Task Manager, Registry Editor, Services, Device Manager, the Control Panel items and so on) can also run as administrator: `Ctrl+Shift+Enter`, or **Run as Administrator** in the action panel (`→`). Not File Explorer, Windows Settings, Recycle Bin, This PC, or Devices and Printers.

The confirmation for shut down, restart and similar commands can be turned off with `Features.System.ConfirmActions = 0`.

`ListProcesses` and `ListServices` (a text list of running processes / services) were removed in 2026.11: custom hotkeys that use them now open Task Manager / Services. For a searchable list of running programs that can also end them, use the Kill Process script (`kill`) from the [script library](https://zhugecaomao.github.io/ALTRun/#scripts).

The media and volume commands (`MediaPlayPause` `MediaNext` `MediaPrev` `MediaStop` `Mute` `VolumeUp` `VolumeDown`) moved to the Media Keys script (`media`) of the [script library](https://zhugecaomao.github.io/ALTRun/#scripts) in 2026.12: type `media` to list the seven actions (play / pause, next and previous track, stop, mute / unmute, volume up / down in steps of 10) and press `Enter` on one. Custom hotkeys made for these commands keep working once the script is in the Scripts folder (each runs the same action of the script); without it, they say where the command went, and Preferences → Hotkeys shows them in red.

## Window Info

Type `window info` over a window to see what it is: its title, class, program, path, process ID, handle, position and size. Drag the finder tool onto another window to show that one instead; while you drag, the window under the mouse is framed in red and the control under the mouse in yellow (the one the Control box shows; a program that draws its own window has no controls, so only the red frame), and the boxes follow the mouse when "Hide ALTRun while dragging" is off. Select a box to copy it, or use **Copy All** (every line, plus the `ahk_exe` and `ahk_class` lines a window list takes). **Open Folder** shows the program in the file manager. It also opens from the `→` actions of a window in [window switching](Window-Switching#switching-and-closing); the finder tool works as in the window lists of Preferences ([finder tool](Window-Switching#adding-a-window-to-a-list-the-finder-tool)).

![Window Info over Notepad](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/window-info.png)

![The finder held over Notepad's text: Notepad framed in red, its text box in yellow](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/window-info-control.png)

## Terminal
Type `>command` to run it in a terminal that stays open, for example `>ipconfig /all` or `>ping 8.8.8.8`. "Open Terminal Here" in the action panel opens a terminal in the file's folder.

The prefix is `>` by default (Preferences → Features → **Terminal prefix**, `Features.Terminal.Prefix`). In the action panel (`→`) of a `>` result, **Run as Administrator** runs the command in an elevated terminal.

### Terminal program
Preferences → Features → **Shell** (`Features.Terminal.Shell`) sets the program for `>command`, "Open Terminal Here" and the system command `TerminalHere` (Open Terminal at Current Folder). Pick one from the list, or type a program with its arguments (`...` picks the program; add the arguments after it):

| Write | `>dir` runs | Open Terminal Here runs (in the folder) |
|---|---|---|
| `cmd` (Command Prompt, the default) | `cmd.exe /k dir` | `cmd.exe` |
| `powershell` (Windows PowerShell) | `powershell.exe -NoExit -Command dir` | `powershell.exe -NoExit` |
| `pwsh` (PowerShell 7) | `pwsh.exe -NoExit -Command dir` | `pwsh.exe -NoExit` |
| `wt` (Windows Terminal) | `wt.exe cmd /k dir` | `wt.exe -d "<folder>"` |
| `H:\Portable\pwsh\pwsh.exe -NoProfile` | `H:\Portable\pwsh\pwsh.exe -NoProfile -NoExit -Command dir` | `H:\Portable\pwsh\pwsh.exe -NoProfile -NoExit` |
| `"C:\Program Files\Git\git-bash.exe"` | `"C:\Program Files\Git\git-bash.exe" dir` | `"C:\Program Files\Git\git-bash.exe"` |

Rules:
- The program's file name says which shell it is: `cmd`, `powershell`, `pwsh` or `wt` (with or without `.exe`, in any folder) get the options in the table, so the window stays open. Your arguments go right after the program, before those options
- With `-NoExit` in your arguments for `powershell` / `pwsh`, it isn't added again
- Any other program gets the command added after your arguments, as it is; "Open Terminal Here" starts it in the folder with your arguments
- A path with spaces can be in quotes or not: without quotes, the program goes up to the first `.exe` (or `.com`, `.bat`, `.cmd`). `%environment variables%` work (`%LocalAppData%\...`)
- A name without a folder (`pwsh`, `wt`) is found through `PATH` and App Paths. A portable program that isn't on `PATH` needs its full path
- Empty means `cmd`. Settings files from before keep working: they hold one of the four names
- When the program can't be started (wrong path, not installed), a message names it and where to change it

To run commands with another program and its own keyword (for example `ps Get-Date` for PowerShell without a profile), add a [custom command](Custom-Commands) with `{query}` in its arguments instead.
