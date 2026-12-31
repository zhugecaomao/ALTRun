**English** · [中文](Quick-Switch-zh)

# Quick Switch

Quick Switch jumps an Open / Save dialog to a folder you already have open, without browsing through the directory tree again. For the visual folder panel and its settings, see [Dialog Folder Panel](Quick-Switch-Panel).

![Quick Switch: Ctrl+G jumps the dialog to the folder open in Explorer, then the folder panel's search box jumps to another one](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-quickswitch.png)

## Shortcuts

In a standard Open / Save file dialog:

- `Ctrl+G`: jump to the folder open in the file manager you used last: Total Commander, Directory Opus, XYplorer, Arke, ZSDesk or File Explorer. ALTRun looks at the windows from front to back and takes the first of the six, so with several open it is the one you used most recently; the [folder panel](Quick-Switch-Panel) lists all of them
- `Ctrl+Shift+G`: show the folder panel and focus its search box so you can pick a folder or file with the keyboard

The existing file name is preserved when jumping. For example, a name suggested by a Save As dialog is not cleared.

## Automatic switching

Tick **When switching from a file manager to a dialog** in Preferences → Quick Switch → **When a dialog opens** (`AutoSwitch`) to jump automatically when you switch from Total Commander, Directory Opus, XYplorer, Arke, ZSDesk or File Explorer to an Open / Save dialog: the dialog goes to the folder of the window you came from. It works however you switch (taskbar, Alt+Tab, a click on the dialog's title bar). In standard Open / Save dialogs the folder is put into the file name box and the dialog is told to go there with window messages, without simulated keys; a name Save As suggested stays in the box.

Tick **When a dialog opens, to the file manager used last** (`AutoSwitchOnOpen`, off by default) and a dialog that has just opened jumps once too, to the folder of the Total Commander / Directory Opus / XYplorer / Arke / ZSDesk / Explorer window used last (the frontmost one), for example after browsing a folder in Explorer and pressing Ctrl+O in Word. It overrides the folder the program remembers (such as where Save As suggests saving), so it is off by default; **No auto jump in** applies to it too.

**Supported dialogs** is a table: a tick means Quick Switch works there, and the gray text says what the row covers. Rest the mouse on a row for more about it.

| Row | Covers | Setting |
|---|---|---|
| **Windows Open / Save** | The standard dialogs (window class `#32770`) of most programs: Microsoft Office, Notepad, Paint, Edge, Chrome, Firefox, AutoCAD and AutoCAD LT (see below), VS Code, Notepad++, LibreOffice... Only dialogs with an Explorer file list count, so program windows that are dialogs themselves, such as System Information (msinfo32), are left alone | `StandardDialogs` |
| **Windows Browse for Folder** | The older folder picker that only shows a folder tree (see below) | `BrowseDialogs` |
| **WPS Office**, **GIMP**, **PDF-XChange Editor**, **Blender** | The dialogs these programs draw themselves (a section for each below) | `WpsDialogs`, `GimpDialogs`, `PdfxDialogs`, `BlenderDialogs` |
| **WinRAR / 7-Zip** | Their extract windows: only the folder is filled in (see below) | `ExtractDialogs` |
| **Programs running as administrator** | The dialogs of those programs, through a small helper; the shield means that Windows asks for confirmation (see below). The only one that is off by default | `AdminDialogs` |
| Your own, **Added by you** | Dialogs of other programs that draw their own, for example Java programs, added with **Detect...** below the table: ALTRun types the folder into the dialog's file name box and presses Enter, which works in most Qt, GTK and Java file dialogs. Clear the check box to turn one off and keep it for later | `DialogWindows`, `DialogWindowsOff` |

![A row of the table with the mouse on it: the programs that use the Windows Open / Save dialogs](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-quickswitch-row.png)

Programs in **Never in** never switch; **No auto jump in** disables only automatic switching, and the hotkeys still work there. How to add programs: next section.

## Adding a program with Detect

The table of supported dialogs, **Never in** and **No auto jump in** each have a **Detect...** button, so you don't have to know a window's class or program name:

1. Open the window to add. For the table that is the program's Open or Save dialog itself, not its main window.
2. Click **Detect...**. ALTRun's windows turn transparent, the window under the mouse gets a red frame, and its program and title are shown beside the mouse. When the window you want is behind others, bring it to the front with `Alt+Tab`.
3. Click the window: its program is in the list. That click only picks the window, the program doesn't get it. `Esc` or a right click cancels.
4. Click **OK** or **Apply** to keep the change.

Dragging works too: press the button, keep the mouse button down, release it over the window. With the keyboard, `Space` on the button is the same as a click.

| List | What Detect adds | Applies to |
|---|---|---|
| **Supported dialogs** | The window class and the program, for example `ahk_class SunAwtDialog ahk_exe javaw.exe` | That program's dialogs of this kind. When the program makes up its window classes anew each time (WPF, Windows Forms...), only the program is added |
| **Never in**, **No auto jump in** | The program, for example `ahk_exe Teams.exe` | Every window of that program |

When there is nothing to add, a message says why:

- **No need to add this dialog**: one of the built-in rows is for it. The message names it and the row is selected in the table. If Quick Switch doesn't work in the dialog, see whether that row is ticked.
- **This window is in the list already**: with the line it matches.
- **Doesn't look like an Open or Save dialog** (**Supported dialogs** only): Quick Switch can't be used in that window. A dialog is recognized by its file name box, file list and buttons, or, when the program draws them itself, by its title (Open, Save, Select, Import, Export, Browse, or the Chinese words for them).

The page shows only the programs' names, and **(none)** for an empty list. **Advanced...** opens the list itself (for the table, the rows you added), one condition per line, to remove a program or to write a rule by hand (`ahk_exe program.exe`, `ahk_class ClassName`, part of the title, or several together), with the [finder tool](Window-Switching#adding-a-window-to-a-list-the-finder-tool) at the bottom left. Two lines that **Never in** starts with (`ahk_class SysListView32` and `ahk_exe Explorer.exe`) are only shown there: they keep Quick Switch out of File Explorer's own windows.

## Browse for Folder dialogs

Many programs still pick a folder with the older "Browse for Folder" dialog: a folder tree with OK / Cancel and no file list. The folder panel and `Ctrl+G` work there too: the tree expands to the folder and selects it, and you still click OK yourself (pressing Enter in that dialog would mean OK). Untick **Browse for Folder dialogs** under **Supported dialogs** to leave these dialogs alone (`BrowseDialogs`). In programs running as administrator, see below.

## WinRAR and 7-Zip extract windows

The extract windows of WinRAR ("Extraction path and options") and 7-Zip ("Extract", also "Copy" / "Move" in 7-Zip File Manager) count too: `Ctrl+G` or a click in the folder panel puts the folder into the destination box, and nothing more. Enter or OK there would start extracting, so ALTRun presses neither: check the other options and click OK yourself. They never jump by themselves (auto switch leaves them alone, as the program suggests a folder named after the archive). Untick **WinRAR / 7-Zip extract windows** under **Supported dialogs** to leave them alone (`ExtractDialogs`). Not in programs running as administrator.

## AutoCAD and AutoCAD LT

The dialogs of AutoCAD for opening and saving a drawing (`Ctrl+O`, `Ctrl+Shift+S`) are Windows' standard ones, so there is nothing to set up: the folder panel, `Ctrl+G` and automatic switching work there. In Preferences → Quick Switch they belong to **Windows Open / Save**, on by default. Tested with AutoCAD LT 2026.

- To leave only AutoCAD alone, add it to **Never in** with [Detect](#adding-a-program-with-detect); to switch off only the automatic jump, add it to **No auto jump in**.
- AutoCAD asks for the file on the command line instead of showing a dialog: its system variable `FILEDIA` is 0. Type `FILEDIA` and set it to 1.
- AutoCAD running as administrator: see [Programs running as administrator](#programs-running-as-administrator).

## WPS Office

WPS Office draws its own Open and Save As dialogs. The folder panel, `Ctrl+G` and automatic switching work there like in any other dialog, in Writer, Spreadsheets and Presentation, in the international version (wps.com) and the Chinese one (wps.cn): ALTRun puts the caret into the **File Name** box, types the folder and presses Enter, and WPS goes there. The name in the Save As dialog stays.

- ALTRun only types once the caret is in the **File Name** box. When it doesn't get there, nothing is typed and the dialog stays where it is, so a jump never saves or opens a file by mistake.
- Other WPS windows (Print, Font, Find and Replace, messages) are left alone.
- In the Chinese version, when you aren't signed in and Save As shows the page that asks you to sign in to WPS Cloud, WPS doesn't go to a typed folder. Click a place under **本地位置** (local places) first, for example **此电脑**; the file name comes back, and the jump works.
- The panel's search finds folders here, not files.
- Not in WPS running as administrator.

Untick **WPS Office** under **Supported dialogs** to leave them alone (`WpsDialogs`). An older `ahk_class Qt5QWindowIcon` among the rows you added is no longer needed for WPS and can be removed.

## GIMP

GIMP draws its own dialogs too. The folder panel, `Ctrl+G` and automatic switching work in **Open Image**, **Open Image as Layers**, **Save Image**, **Save a Copy of the Image** and **Export Image**:

| Dialog | What a jump does |
|---|---|
| Open | The dialog goes to the folder |
| Save, Export | The folder is put before the file name: `C:\Projects\Image.xcf`. The name stays. The file list below still shows the old folder; click **Save** or **Export** and the file goes into the new one. Another jump replaces the folder (jump first, then change the name: a name typed over the whole box is cut short by it) |

- A jump never presses **Save** or **Export**: in GIMP's dialogs, Enter with a name in the box saves at once.
- Dialogs are recognized by their title, with GIMP in English, Simplified or Traditional Chinese, or Japanese. With GIMP in another language, set GIMP's language to one of these (Edit → Preferences → Interface).
- The panel's search finds folders here, not files. Not in GIMP running as administrator.

Untick **GIMP** under **Supported dialogs** to leave them alone (`GimpDialogs`).

## PDF-XChange Editor

PDF-XChange Editor uses Windows' standard dialogs by default, and those work like in any other program. With **Use system dialog boxes to open/save files and select folders** unticked in PDF-XChange (Preferences → General) it draws its own. The folder panel, `Ctrl+G` and automatic switching work in both kinds:

| Its own dialog | What a jump does |
|---|---|
| Open Files | The dialog goes to the folder |
| Save File As | The dialog goes to the folder, and the file name is put back: `Plan.pdf` stays `Plan.pdf` |

- It usually takes about half a second. PDF-XChange is sometimes busy for 2 to 3 seconds when it lists a folder: wait until the file name is back before you click **Save**. ALTRun's hotkeys and windows work meanwhile; a folder you choose then comes after this jump.
- When the dialog doesn't follow (it doesn't show the folder within 5 seconds), ALTRun stops there and doesn't press anything else. The file name box may be empty then: type the name again.
- The dialogs are recognized by PDF-XChange's own names for their parts, not by their titles, so its language shouldn't matter (tested in English). Its other windows, such as its message boxes and Preferences, are left alone.
- The panel's search finds folders here, not files. Not in PDF-XChange running as administrator.
- Tested with version 11.1.

Untick **PDF-XChange Editor** under **Supported dialogs** to leave its own dialogs alone (`PdfxDialogs`).

## Blender

Blender draws its own file window (**Blender File View**), one for all: **Open**, **Save As**, **Append**, **Link**, **Import**, **Export** and so on. The folder panel, `Ctrl+G` and automatic switching work in it. A jump goes to the folder; the file name at the bottom stays, also one you have just typed.

- For the moment of the jump (usually about 0.1 second, sometimes up to a second) ALTRun moves the mouse into the window and back: Blender's keys only work in the window under the mouse. When you move the mouse meanwhile, it stays where you moved it.
- A jump never saves or opens the file. When Blender doesn't show the folder's box within 4 seconds, for example while it is busy with a large scene, ALTRun stops there. ALTRun's hotkeys and windows work while it waits.
- It has to be a window of its own, which is Blender's default. With **File Browser** set to **Maximized Area** in Blender (Edit → Preferences → Interface) the files are shown in the main window, and ALTRun leaves that alone.
- The window is recognized by its title, with Blender in English, Simplified or Traditional Chinese, or Japanese. With Blender in another language, set its language to one of these, or untick **Interface** below the language (Edit → Preferences → Interface → Translation) so that the interface is in English.
- The panel's search finds folders here, not files. Not in Blender running as administrator.
- Tested with versions 3.6, 4.5 and 5.3.

Untick **Blender** under **Supported dialogs** to leave it alone (`BlenderDialogs`).

## Programs tested

Nothing to set up in these: their Open and Save As dialogs are Windows' standard ones, and `Ctrl+G` was tested in those listed. The name Save As suggests stays.

| Program | Tested |
|---|---|
| Microsoft Office (Word, Excel) | Save As. File → Save As shows a page of Office's own first: press `F12` (`Ctrl+F12` for Open), or click **Browse** there |
| Notepad, Paint | Open, Save As |
| Microsoft Edge 159, Google Chrome 159, Mozilla Firefox 162 | Open File, Save Page As |
| Visual Studio Code 1.151 | Open File, Open Folder, Save As |
| Notepad++ 8.9 | Open, Save As |
| LibreOffice 26.8 | Open, Save As (with "Use LibreOffice dialogs" off, as it is by default) |
| Foxit PDF Reader 2026.2, SumatraPDF 3.6, Krita 5.3 | Open, Save As |
| Inkscape 1.4 | Open, Save As. An older kind of dialog, with a "Look in" list instead of an address bar: with "Search box finds" on Automatic, the folder panel finds only folders there |
| AutoCAD LT 2026 | See [AutoCAD](#autocad-and-autocad-lt) |

Most other programs use the same dialogs and work too.

## WeCom and similar: jumping through the address bar

In standard Open / Save dialogs, ALTRun puts the folder into the file name box and presses OK: a normal dialog that gets OK with a folder in that box goes to the folder. Some programs take that as "this folder is chosen" instead: the send-file dialog of WeCom (`WXWork.exe`) adds the folder to the chat rather than opening it (#600). The send-file dialog of QQ (`QQ.exe`) also needs this jump (#1010).

Dialogs of such programs jump through the address bar: ALTRun presses `Alt+D` to go to the address bar, puts the whole folder path into it at once (it is typed only if that fails) and presses Enter. If the dialog is still where it was a second later, with the path still in the address bar and the cursor there, Enter is pressed once more. Enter in the address bar only goes to the folder, it never chooses it.

One jump at a time: if you click another folder in the panel while a jump is still going on, the second jump waits until the first is done, so the two paths never get mixed up.

- WeCom and QQ do this by default, nothing to set up: WeCom is in the setting `AddressBarDialogs` (`["ahk_exe WXWork.exe"]`), QQ is built in, so it also works with settings saved by an older version.
- It isn't in Preferences. If another program does the same (the dialog closes after a jump and the folder is taken as the chosen item), add a line to `Extensions.QuickSwitch.AddressBarDialogs` in ALTRun.json, for example `"AddressBarDialogs": ["ahk_exe WXWork.exe", "ahk_exe program.exe"]`, and restart ALTRun; please also tell me in [Issues](https://github.com/zhugecaomao/ALTRun/issues) so it can be built in.
- Only for standard dialogs (`ahk_class #32770`); dialogs that programs draw themselves already get the folder typed and Enter.
- The jump uses keys, so the dialog has to be in front: it is when you click the panel or press `Ctrl+G`. Automatic switching waits until keys and mouse buttons are released (for example Alt after Alt+Tab).

## Programs running as administrator

Windows doesn't let programs with normal rights control windows running as administrator, so by default ALTRun can't jump the dialogs of such programs (installers, tools started with "Run as administrator"); a jump there shows a hint once per dialog. Tick **Programs running as administrator** under **Supported dialogs** (`AdminDialogs`) and ALTRun creates a scheduled task (confirm UAC once); from then on every start uses it to run a **small helper with administrator rights** (no more UAC prompts), and the helper exits with ALTRun. The jumps there then work like anywhere else: the hotkeys, the folder panel, auto switch, Open / Save and Browse for Folder dialogs. ALTRun itself keeps normal rights, so programs opened from it, drag and drop and network drives are not affected. The helper is the same one as for [Caps Lock in administrator windows](Hotkeys#caps-lock-switches-the-input-method), one task for both; unticking the last of the two options deletes the task (confirm once more).

The helper only jumps: it takes a request only for the dialog in front, a standard Open / Save or Browse for Folder dialog of a program running as administrator, and a full path to a folder that exists, and it doesn't press Open or Save. Keep ALTRun in a folder only administrators can change (for example `C:\Program Files`) when you use this option: the task runs ALTRun with administrator rights without asking. ALTRun warns when its folder can be changed without administrator rights. The hotkeys (`Ctrl+G`, `Ctrl+Shift+G`) work in these dialogs too: ALTRun gets no keys there, so the helper catches them and only tells ALTRun which hotkey was pressed (ALTRun still decides the folder, and the helper checks the jump as above); in every other window ALTRun handles them itself, so a key never does both.

## Where the folders come from

None of them go through the clipboard, so the paths don't appear in Windows clipboard history (`Win+V`):
- **Total Commander**: asked directly through its `WM_COPYDATA` interface (TC 8.0 or later)
- **Directory Opus**: Opus's own `dopusrt.exe /info …,paths`, which lists the tabs of every Opus window (found next to the running `dopus.exe`, nothing to set up). It runs only while an Opus window is open, when a folder is actually needed (the hotkey, auto switch, or the panel when a dialog opens; the panel shows the other folders first and adds Opus's a moment later), and a result is reused for 1.5 s. With logging on, the log shows how long each read took (`Perf: Directory Opus paths … ms`)
- **XYplorer**: asked directly through its `WM_COPYDATA` interface: the folder of the active pane and, with Dual Pane on, the other pane of each window. Search results give the folder searched; This PC, the Recycle Bin and other virtual locations aren't folders. See [File managers](File-Managers#xyplorer)
- **Arke** (0.8.0 or later): asked directly through its `WM_COPYDATA` interface, one request for all its windows: the active pane of each window's active tab, and the other pane in split view. The folder panel (`Ctrl+Shift+G`) also lists the folders of the window's other tabs, after the ones shown now; `Ctrl+G` and the automatic jumps go to the active tab. Home, search results, the Recycle Bin and remote locations aren't folders. See [File managers](File-Managers#arke)
- **ZSDesk** (0.3.6 or later): the folder of the tab shown in each window, the text of the hidden window ZSDesk keeps there for Listary. Search results and virtual locations aren't folders. See [File managers](File-Managers#zsdesk)
- **File Explorer**: the Shell windows list

What works with each file manager, and how to set one up: [File managers](File-Managers).

A network folder (`\\server\share`, a mapped drive) must answer within 0.5 s, or the dialog isn't jumped there: a server that is offline would otherwise keep ALTRun waiting about 20 s. With logging on, the log says which folder didn't answer.

While a File Explorer window doesn't respond, the panel leaves out File Explorer's folders and dialogs don't jump to them; other file managers and the recent folders work as usual. They are back once the window responds (since 2026.12.16.50).

## Settings

![Preferences → Quick Switch](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-quickswitch.png)

Preferences → Quick Switch controls the hotkeys, eligible windows and automatic switching. The settings are stored under `Extensions.QuickSwitch`:

| Setting | Default / purpose |
|---|---|
| `Enabled` | `1` = enable Quick Switch |
| `Hotkey` | The jump hotkey, default `Ctrl+G`: the folder of the Total Commander / Directory Opus / XYplorer / Arke / ZSDesk / File Explorer window used last (`TotalCmdHotkey` before settings version 6) |
| `AutoSwitch` | Jump automatically when switching from Total Commander, Directory Opus, XYplorer, Arke, ZSDesk or File Explorer to a dialog, default `0` (off) |
| `AutoSwitchOnOpen` | A dialog that has just opened jumps once too, to the folder of the file manager used last, default `0` (off) |
| `StandardDialogs` | `1` = in the standard Open / Save dialogs (`ahk_class #32770`) |
| `DialogWindows` | Other dialogs where Quick Switch works (dialogs programs draw themselves), a list of window conditions, default `[]` |
| `DialogWindowsOff` | Those you added and then unticked: kept in the table, without effect (a list), default `[]` |
| `BrowseDialogs` | `1` = also in "Browse for Folder" dialogs (folder tree only) |
| `ExtractDialogs` | `1` = also in the extract windows of WinRAR / 7-Zip: only the destination box is filled (see above); default `1` |
| `WpsDialogs` | `1` = also in the Open / Save As dialogs of WPS Office (see above); default `1` |
| `GimpDialogs` | `1` = also in the open, save and export dialogs of GIMP (see above); default `1` |
| `PdfxDialogs` | `1` = also in the open and save dialogs PDF-XChange Editor draws itself (see above); default `1` |
| `BlenderDialogs` | `1` = also in Blender's own file window (see above); default `1` |
| `AdminDialogs` | `1` = also in dialogs of programs running as administrator, through a small helper with administrator rights (see above); default `0` |
| `ExcludeWindows` | Windows where Quick Switch is fully disabled, also the [folder panel](Quick-Switch-Panel) (a list), default `["ahk_class SysListView32", "ahk_exe Explorer.exe"]`. Up to test build 2026.12.16.7 it also had `ahk_exe TOTALCMD64.exe`, so the Open / Save dialogs inside Total Commander (such as Open in the lister, F3) had no panel; settings saved by those versions keep that line: remove it from **Never in** to use Quick Switch there. Total Commander's own copy, unpack and similar windows aren't standard dialogs, so they aren't affected |
| `AutoSwitchExclude` | Windows where automatic switching is disabled but manual hotkeys still work (a list), default `[]` |
| `AddressBarDialogs` | Standard dialogs that jump through the address bar (a list), default `["ahk_exe WXWork.exe"]` (WeCom); QQ is built in; not in Preferences, see [WeCom and similar](#wecom-and-similar-jumping-through-the-address-bar) |

Window conditions are `ahk_exe program.exe`, `ahk_class ClassName` or part of the window title, one per list item, for example `"ExcludeWindows": ["ahk_exe KeePass.exe", "ahk_class SysListView32"]`.

The [Dialog Folder Panel](Quick-Switch-Panel) has its own Preferences page and can appear beside Open / Save dialogs.
