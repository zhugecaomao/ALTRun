**English** · [中文](File-Managers-zh)

# File managers
ALTRun opens folders in the file manager you choose, and reads the folder open in it for [Quick Switch](Quick-Switch), the [Dialog Folder Panel](Quick-Switch-Panel), "Open terminal here" and the action panel. File Explorer, Total Commander, Directory Opus, XYplorer, Arke (0.8.0 or later) and ZSDesk (0.3.6 or later) are supported in full; any other file manager that takes a folder on its command line can open folders.

## Choosing the file manager
Preferences → General → **File manager**: the program, optionally followed by its parameters (setting `General.FileManager`, see [Settings reference](Configuration)). When the program isn't found, File Explorer opens the folder (noted in the log).

| File manager | Write in **File manager** | Notes |
|---|---|---|
| File Explorer | `explorer.exe` (the default) | |
| Total Commander | `C:\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S` | `/O` the window already open, `/T` a new tab, `/S` the active panel; `/R={path}` always the right panel |
| Directory Opus | the path of `dopus.exe`, with its own parameters if you want | the folder is added after the parameters, or where `{path}` is |
| XYplorer | `C:\Apps\XYplorer\XYplorer.exe` | without parameters, so Reveal can select the item (see [XYplorer](#xyplorer)) |
| Arke | `C:\Apps\Arke\arke.exe` | the file name must be `arke.exe` for folders in a new tab (see [Arke](#arke)) |
| ZSDesk | `"C:\Program Files\ZSDesk\ZSDesk.exe"` | without parameters, so Reveal can select the item (see [ZSDesk](#zsdesk)) |
| Pulse | `"C:\Program Files\Pulse\pulse.exe"` | without parameters, so Reveal can select the item (see [Pulse](#pulse)) |
| Others | the program, with its parameters | the folder is added after the parameters, or where `{path}` is |

`{path}` in the parameters places the path (quoted automatically when it has spaces). A program path with spaces needs quotes, for example `"C:\Program Files\Arke\arke.exe"`. Environment variables work: `%LocalAppData%\Programs\Arke\arke.exe`.

**Open folders in a new tab** (below it, `General.FolderNewTab`, off by default) opens folders in a new tab of a window already open instead of a new window.

### Folders that are already open
**Switch to a folder that is already open** (below **File manager**, `General.SwitchToOpenFolder`, on by default) saves you a second window of the same folder. It works with File Explorer; ALTRun can't find out which tabs other file managers have open, so the option is grayed out when one is set.

| You are in `D:\Projects` and press `Enter` on `D:\Reports` in ALTRun | What happens |
|---|---|
| `D:\Reports` is open in another tab of the window | that tab is shown |
| it is open in another window, also a minimized one | that window comes to the front, with the tab shown |
| it is open several times | the frontmost window is used, and in it the tab already shown before the others |
| it isn't open | it opens as before: in a new window, or in a new tab with **Open folders in a new tab** |

`Ctrl+Enter` (Reveal in File Manager) works the same way: when the file's folder is open, ALTRun switches to it and selects the file there.

- ALTRun only switches between tabs. The tab with `D:\Projects` stays where it is, with its folder and selection. (Searching *inside* a folder is different: [Search Current Folder and Type to Search](File-Search#searching-the-current-folder) show a result in the tab you started from.)
- Windows on another virtual desktop and windows hidden with [Hide Window](Window-Switching#hiding-windows) aren't used; the folder is opened again on this desktop
- A folder reached in two ways (`N:\Data` and `\\server\share\Data`, or a link and its target) counts as two folders
- A tab that shows search results isn't taken for the folder that was searched
- When File Explorer doesn't answer or the tab can't be shown, the folder opens as before
- To have the same folder in two windows, press `Ctrl+N` in File Explorer, or untick the option

## What works with each file manager

| | File Explorer | Total Commander | Directory Opus | XYplorer | Arke 0.8.0+ | ZSDesk 0.3.6+ | Others |
|---|---|---|---|---|---|---|---|
| Open a folder (`Enter` on a folder, folder commands) | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ |
| Reveal in File Manager (`Ctrl+Enter`): the folder, with the item selected | ✓ | ✓ (ALTRun adds `/P`) | the folder only | ✓ (`/select=`) | with "new tab": ✓; else the folder only | ✓ (`/select,`) | the folder only ([Pulse](#pulse): ✓) |
| Switch to a folder that is already open | ✓ | - | - | - | - | - | - |
| Open folders in a new tab | ✓ (Windows 11 22H2 or later) | ✓ (`/O /T` added) | its own parameters | always a new tab, or the tab already open | ✓ (asked through its interface) | its own settings | its own parameters |
| `Ctrl+G` in a dialog, auto switch, jump when a dialog opens | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ | - |
| Folders listed in the Dialog Folder Panel | every window | both panels of every window | the source tab and the other side of every window | the active pane and, with Dual Pane on, the other pane of every window | the active pane and the other pane of every window, then its other tabs | the tab shown of every window | - |
| "Open terminal here" (`TerminalHere`) | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ | - |
| "Search Current Folder" (`SearchHere`) | ✓, `Enter` shows the result in that window | ✓, `Enter` opens it | ✓, `Enter` opens it | ✓, `Enter` opens it | ✓, `Enter` opens it | ✓, `Enter` opens it | - |
| [Type to Search](File-Search#searching-the-current-folder): typing in the file list searches that folder (off by default) | ✓ | - | - | - | - | - | - |
| Action panel: Copy / Move to Current Folder in ... | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ | - |
| [Date Stamp](Date-Stamp) `Ctrl+D` while renaming | ✓ | ✓ | add its windows to the list | add its windows to the list | 0.15 or later | add its windows to the list | add its windows to the list |
| [`recent` lists the folders left in it](File-Search#folders-left-in-the-file-manager) (off by default) | - | ✓ (both panels, while it is in front) | - | - | - | - | - |

The reading columns (from `Ctrl+G` down) don't depend on the **File manager** setting: with Explorer as the file manager, `Ctrl+G` still jumps to the folder of a Total Commander, XYplorer, Arke or ZSDesk window when you used it last. ALTRun looks at the windows from front to back and takes the first file manager window, so it is the one you used most recently.

How ALTRun reads the folder, without the clipboard (the paths don't appear in Windows clipboard history):

| File manager | How | Waits at most |
|---|---|---|
| File Explorer | the Shell windows list | - |
| Total Commander | its `WM_COPYDATA` interface (TC 8.0 or later) | 0.5 s |
| Directory Opus | its own `dopusrt.exe /info …,paths` (next to the running `dopus.exe`); a result is reused for 1.5 s | 3 s |
| XYplorer | its `WM_COPYDATA` interface: a one-line script that sends back the folders of both panes (`::copydata`) | 0.5 s |
| Arke | its `WM_COPYDATA` interface (`state`), one request for all its windows; from Arke 0.9.1 without the selected files, so it stays fast with thousands selected | 0.5 s |
| ZSDesk | the text of a hidden window it keeps in each of its windows for Listary (`ZSDesk.Listary.Folder.v1`); no program started | - |

## XYplorer
[XYplorer](https://www.xyplorer.com/) runs scripts that other programs send it; ALTRun uses this to ask for the folders of its two panes. There's nothing to turn on in XYplorer. Checked with XYplorer 27.20; older versions haven't been tried.

1. Preferences → General → **File manager**: `C:\Apps\XYplorer\XYplorer.exe` (where your `XYplorer.exe` is), without parameters. Click **OK**. This is only for opening folders in XYplorer; `Ctrl+G` and the folder panel work without it

| You do | What happens |
|---|---|
| `Enter` on a folder, folder commands | `XYplorer.exe "folder"`: the window already open shows it in a new tab, or switches to the tab that has it |
| `Ctrl+Enter` on a file or folder (Reveal in File Manager) | `XYplorer.exe /select="C:\Data\report.docx"`: XYplorer opens `C:\Data` with `report.docx` selected, whether it was running or not |
| In Word press `Ctrl+O`, then `Ctrl+G` | the dialog jumps to the folder of XYplorer's active pane |
| Look at the folder panel below that dialog | each XYplorer window has a row "XYplorer" (the active pane) and, with Dual Pane on, "XYplorer (other pane)" |
| Add a [custom hotkey](Hotkeys) with the action `TerminalHere` and the window `ahk_exe XYplorer.exe`, then press it in XYplorer | a terminal opens in the folder of the active pane |

- Only the tab shown in each pane is read, not the other tabs
- Search results give the folder that was searched. This PC, the Recycle Bin and other virtual locations are no folder: `Ctrl+G` can't jump there, and the panel has no row for that pane
- Reveal uses `/select=` only when **File manager** has no parameters after `XYplorer.exe` and the item isn't a drive itself (`D:\`); otherwise it opens the folder that holds the item
- **Open folders in a new tab** doesn't change XYplorer: it uses tabs anyway (its own settings decide)
- The program's file name must be `XYplorer.exe`: its windows can't be told from those of other programs any other way
- XYplorer running **as administrator** while ALTRun isn't: Windows doesn't pass the messages up, so ALTRun can't read its folders. Run both with the same rights

## Arke
[Arke](https://github.com/Koimsurai/Arke) 0.8.0 and later has an interface for launchers and scripts; ALTRun uses it, and there's nothing to turn on in Arke. Older versions still open folders (`arke.exe "D:\Folder"`), but ALTRun can't read their current folder.

### Setting it up, step by step
1. Preferences → General → **File manager**: `C:\Apps\Arke\arke.exe` (where your `arke.exe` is)
2. Tick **Open folders in a new tab** if you want ALTRun's folders in a new tab of the Arke window you used last. Click **OK**
3. Try it:

| You do | Result |
|---|---|
| Type a folder's name in ALTRun and press `Enter` | Arke opens it in a new tab of the Arke window used last and comes to the front |
| Select a file in the results and press `Ctrl+Enter` (Reveal in File Manager) | Arke opens the file's folder in a new tab, with the file selected |
| In Word press `Ctrl+O`, then `Ctrl+G` | the dialog jumps to the folder of Arke's active pane |
| Look at the folder panel below that dialog | each Arke window has a row "Arke" (the active pane) and, in split view, "Arke (other pane)"; its other tabs follow as "Arke (other tab)" |
| Add a [custom hotkey](Hotkeys) with the action `TerminalHere` and the window `ahk_class ArkeWindow` (the default `Ctrl+Alt+T` is for Explorer only), then press it in Arke | a terminal opens in Arke's current folder |
| Arke 0.15 or later: rename a file (`F2`) and press `Ctrl+D` | the [date](Date-Stamp) is added to the name in the box; `Enter` renames |

### Which folder counts
- `Ctrl+G`, the automatic jumps and "terminal here" use the **active tab** of the window: its active pane. The panel also lists the other pane in split view and the folders of the other tabs, left to right, after the ones shown now. A folder open in several tabs is listed once
- Several Arke windows: `Ctrl+G` takes the one used last; the panel lists them all, front to back
- Only folders, drives (`D:\`) and network shares (`\\server\share`) count. Home, search results, the Recycle Bin, SFTP / WebDAV locations and pages such as Settings are no folder: `Ctrl+G` can't jump there (it says no file manager window is open), and the panel has no row for that pane
- With **Open folders in a new tab**, ALTRun asks the Arke window that was in front before ALTRun was shown, else the Arke window used last. When no Arke window is open (only its notification area icon), Arke is older than 0.8.0 or doesn't answer, ALTRun runs `arke.exe "folder"` as without the option (in Arke's single window mode that opens a tab too)
- Without **Open folders in a new tab**: `arke.exe "folder"`; Reveal opens the folder that holds the item, without selecting it

### Limits
- Arke running **as administrator** while ALTRun isn't: Windows doesn't pass the messages up, so ALTRun can't read Arke's folders (`Ctrl+G` says no file manager window is open while Arke is in front of the others), and opening falls back to `arke.exe "folder"`. Run both with the same rights
- ALTRun only reads Arke's state and asks it to open a folder; it never changes files through Arke (Arke's interface doesn't allow it either)
- With [logging](Configuration) on, the log shows how long each read took (`Perf: Arke state … ms, … windows`) and why a folder wasn't opened through the interface (`Arke: didn't open …`)

## ZSDesk
[ZSDesk](https://github.com/qiu7824/zsdesk), a tabbed file manager, has in each of its windows (0.3.6 or later) the folder of the tab shown, ready for Listary's Quick Switch; ALTRun reads the same thing, and there's nothing to turn on in ZSDesk (its Listary plugin isn't needed).

1. Preferences → General → **File manager**: `"C:\Program Files\ZSDesk\ZSDesk.exe"` (where your `ZSDesk.exe` is), without parameters. Click **OK**

| You do | What happens |
|---|---|
| `Enter` on a folder, folder commands | `ZSDesk.exe "folder"`; ZSDesk's own settings decide between a tab and a window |
| `Ctrl+Enter` on a file or folder (Reveal in File Manager) | `ZSDesk.exe /select,"C:\Data\report.docx"`: ZSDesk opens `C:\Data` with `report.docx` selected |
| In Word press `Ctrl+O`, then `Ctrl+G` | the dialog jumps to the folder of the ZSDesk tab shown |
| Look at the folder panel below that dialog | each ZSDesk window has a row "ZSDesk" |
| Add a [custom hotkey](Hotkeys) with the action `TerminalHere` and the window `ahk_class ZSDesk.Native.Explorer`, then press it in ZSDesk | a terminal opens in that folder |

- Only the tab shown is read: in ZSDesk's dual-pane layout, one folder per window. A search, This PC and other virtual locations, and a tab still opening give no folder
- Reveal uses `/select,` only when **File manager** has no parameters after `ZSDesk.exe` and the item isn't a drive itself (`D:\`); otherwise it opens the folder that holds the item.
- **Open folders in a new tab** doesn't change ZSDesk: its command line has no switch for it

## Pulse
[Pulse](https://github.com/jimmgreen/pulse) opens folders, and from 1.0.62 Reveal in File Manager selects the item; ALTRun can't read the folder open in it yet (`Ctrl+G`, the Dialog Folder Panel and the other reading rows above), as Pulse has no interface for that.

| You do | What happens |
|---|---|
| `Enter` on a folder, folder commands | `pulse.exe "folder"`; Pulse's own settings decide between a tab, a new window or a window already open |
| `Ctrl+Enter` on a file or folder (Reveal in File Manager) | `pulse.exe --reveal-item "C:\Data\report.docx"`: Pulse opens `C:\Data` with `report.docx` selected, whether it was running or not |

Reveal uses `--reveal-item` only when Pulse takes it; otherwise it opens the folder that holds the item, without selecting it:
- **File manager** has parameters after `pulse.exe` (Pulse accepts nothing else with `--reveal-item`)
- the item is on a network path (`\\server\share\...`) or is a drive itself (`D:\`)
- the item no longer exists
- the program's file name isn't `pulse.exe`

