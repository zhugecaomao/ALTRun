**English** · [中文](Date-Stamp-zh)

# Date Stamp

One hotkey adds today's date while you rename a file or type a note: `Report.docx` → `Report - 23.09.2026.docx`. Handy for versions of drawings, reports and quotations that are sent out on different days. The default hotkey is `Ctrl+D`; change it in Preferences → Date Stamp.

## Renaming files
Press the hotkey while the file name is being edited (`F2` in File Explorer, `Shift+F6` in Total Commander, on the desktop or in an Open / Save dialog). ALTRun puts ` - date` before the extension (or another [separator](#separator)); a date that is already at the end of the name is replaced by today's, so the name never gets two dates. The cursor ends up after the date, and nothing is renamed until you press `Enter` as usual.

In [Arke](File-Managers#arke) 0.15 or later it works the same in its rename box (`F2`), in every Arke window, while **Arke** is ticked in Preferences → Date Stamp (on by default): Arke draws the box itself, so ALTRun reads and fills it in through Arke's interface. With extensions hidden in Arke, the date goes at the end of the name shown. `Ctrl+Z` takes it back; outside the rename box the hotkey stays Arke's.

| The name before | After `Ctrl+D` (on 23.09.2026) | Why |
|---|---|---|
| `Report.docx` | `Report - 23.09.2026.docx` | Added before the extension |
| `Report - 01.09.2026.docx` | `Report - 23.09.2026.docx` | The old date is updated |
| `Report-01.09.2026.docx` | `Report - 23.09.2026.docx` | Also with no spaces around the `-` |
| `Project files` (a folder) | `Project files - 23.09.2026` | No extension: added at the end |
| `Drawing 1. DWG` | `Drawing 1. DWG - 23.09.2026` | An extension is a dot and 1–4 letters or digits, not all digits, and no space |
| `01.09.2026 Report.docx` | `01.09.2026 Report - 23.09.2026.docx` | Only a date at the end of the name counts |

Only a date written in the current date format is recognized: after changing the format, older dates in the other format are kept and a new one is added.

The hotkey only acts while the focus is in the rename box; in a file list, `Ctrl+D` still does what the program does with it (Delete in File Explorer, for example).

## Appending a date to text
In the windows chosen under **End of the text**, the hotkey goes to the end of the current line and types ` - date` (with the separator you chose): `Checked` becomes `Checked - 23.09.2026`. Useful for Total Commander's file comments (`Ctrl+Z`) or a log in a text editor. By default this is on in Total Commander's comment window, Windows' Notepad, Notepad4, Excel and WPS Spreadsheets; the table [below](#choosing-where-it-works) has all of them.

Some editors use `Ctrl+D` themselves, and a ticked program gives it up for the date stamp:

| Program | Its own `Ctrl+D` | Ticked |
|---|---|---|
| **Notepad** | Windows 11: Rewrite (AI, needs a Microsoft account; still in the right-click menu and on the toolbar). Windows 10: nothing | The date at the end of the line |
| **Notepad++** | Duplicates the line | The date at the end of the line. Not ticked by default |
| **Excel, WPS Spreadsheets** | Fills down | While you edit a cell: the date at the cursor. Otherwise `Ctrl+D` still fills down |

### Excel and WPS Spreadsheets
The date is added only while a cell is being edited: press `F2` (the cursor is then at the end of the cell), double-click the cell or click in the formula bar, or just type, then press the hotkey: `Checked` becomes `Checked - 23.09.2026`. `Enter` keeps it, `Esc` takes it back. The date goes where the cursor is, so after a double-click in the middle of the text, move the cursor to the end first.

With a cell only selected, the hotkey does nothing of ALTRun's: the program fills down as always, and no cell is overwritten.

If the date doesn't appear while you edit a cell, turn on the log (Preferences → Advanced), press the hotkey in the cell and look for `AutoDate: Excel, focus in` in it, then [open an issue](https://github.com/zhugecaomao/ALTRun/issues) with that line and your Excel version.

## Choosing where it works
![Preferences → Date Stamp](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-datestamp.png)

Preferences → Date Stamp has one **Hotkey** for both actions; which one runs depends on the window you are in. The programs are in two tables, one for file names and one for text. Tick those in which you want it; the second column says when it works or where the date goes, and more about a row comes up while the mouse rests on it:

| Section | Row | Windows |
|---|---|---|
| **File names** | **File Explorer, desktop** | `CabinetWClass`, `Progman`, `WorkerW` |
| | **Open / Save dialogs** | `#32770`: all standard dialogs |
| | **Total Commander** | Its main window and its rename and copy dialogs: `TTOTAL_CMD`, `TSTDTREEDLG`, `TCOMBOINPUT` |
| | **Arke** | Version 0.15 or later: its rename box (`F2`), see [Renaming files](#renaming-files) |
| **End of the text** | **Total Commander** | Its window for file comments: `TCmtEditForm` |
| | **Notepad** | Windows' own: `ahk_exe notepad.exe` |
| | **Notepad4** | `ahk_exe Notepad4.exe` |
| | **Notepad++** | `ahk_exe notepad++.exe` |
| | **Excel, WPS Spreadsheets** | `ahk_class XLMAIN` (both programs), only while a cell is being edited |

All but Notepad++ are ticked by default. Settings saved before version 2026.12.16.136 keep their choice: tick Notepad and Excel yourself there. In a program that isn't ticked, the hotkey does what the program itself does with it.

For a program that isn't in a table, click **Detect...** below it, then click the window ([step by step](Quick-Switch#adding-a-program-with-detect)). It is added with its window class and its program, for example `ahk_class AkelPad4 ahk_exe AkelPad.exe`, so other windows of the program aren't affected, and gets a ticked row of its own, **Added by you**. Clear its check box to turn it off for a while: the row stays, and you can tick it again later. A window that one of the rows is for isn't added; a message names the row.

- **File names**: pick the window in which you rename files. Excel doesn't belong here: its cells are under **End of the text**. The date stamp needs a standard text box there; a window the program draws itself has none, so it isn't added, and a message says so.
- **End of the text**: any window you type in. Check first whether the program uses `Ctrl+D` itself: Word opens its Font dialog with it, VS Code selects the next same word.

**Advanced...** opens the windows you added, ticked or not, as text, one window condition per line, to remove one or write it by hand, for example `ahk_exe AkelPad.exe`. A line that belongs to one of the built-in rows ticks that row instead of getting one of its own. The [finder tool](Window-Switching#adding-a-window-to-a-list-the-finder-tool) at its bottom left lets you choose which line to add: program, window class or title.

![The windows you added: the finder tool at the bottom left adds a window](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/lines-editor-picker.png)

**Turn on the date stamp** at the top of the page (on by default) switches the whole feature: while it is off, the hotkey is not registered, so `Ctrl+D` does what it normally does in each program, and the rest of the page is grayed out.

In `ALTRun.json` each table is one list, with the windows of all ticked rows: `RenameWindows` and `AppendWindows` ([Settings](#settings)). In a list edited by hand, a row is ticked when any of its windows is there, and the list stays as it is until you click the check box. Those you added and then unticked are in `RenameWindowsOff` and `AppendWindowsOff`. Arke has a setting of its own, `Arke`.

If a dialog you use needs `Ctrl+D` itself, see the [FAQ](FAQ#a-character-typed-with-altgr-or-ctrld-in-a-dialog-does-something-else).

## Date format
The format is written with [AutoHotkey FormatTime](https://www.autohotkey.com/docs/v2/lib/FormatTime.htm) letters and is also used by the `{date}` placeholder of [snippets](Snippets):

| Format | 23 September 2026 |
|---|---|
| `dd.MM.yyyy` (default) | `23.09.2026` |
| `yyyy-MM-dd` | `2026-09-23` (sorts by date in a file list) |
| `yyyyMMdd` | `20260923` |
| `d MMM yyyy` | `23 Sep 2026` |

The examples beside the buttons of the two tables (`Report.docx → ...` and `Checked → ...`) change as you type the format or choose a separator, before you click Apply, so you can see what the hotkey will write.

Avoid `/` and `:` in the format: they aren't allowed in file names.

## Separator
**Separator** on the page chooses what goes between the name and the date:

| Choice | `Report.docx` becomes | Updating an existing date |
|---|---|---|
| `Name - date` (default) | `Report - 23.09.2026.docx` | after ` - ` or `-` |
| `Name-date` | `Report-23.09.2026.docx` | after ` - ` or `-` |
| `Name_date` | `Report_23.09.2026.docx` | after `_`, ` - ` or `-` |
| `Name date` | `Report 23.09.2026.docx` | after spaces, ` - ` or `-` |
| `Namedate` | `Report23.09.2026.docx` | right after the name, ` - ` or `-`, but only a real date |

With `Namedate`, digits at the end of a name could be a project number instead of a date, so they count as a date only when the month and day exist: with the format `yyyyMMdd`, `snippets20251231` becomes `snippets20261205`, but `P10010001` (month `00`) becomes `P1001000120261205`. A date written after ` - ` or `-` is always updated, so names from the default style change to the new one the next time.

## Settings
Stored under `Extensions.AutoDate`:

| Setting | Default | Purpose |
|---|---|---|
| `Enabled` | `1` | Whether Date Stamp is enabled |
| `Hotkey` | `^d` (`Ctrl+D`) | The hotkey, for both renaming and appending (`RenameHotkey` before settings version 6) |
| `RenameWindows` | see above | Windows where renaming is enabled (a list of window conditions) |
| `RenameWindowsOff` | `[]` | Those you added and then unticked: kept in the table, without effect (a list) |
| `Arke` | `1` | Whether the hotkey works in Arke's rename box |
| `AppendWindows` | see above | Windows where appending a date is enabled (a list of window conditions) |
| `AppendWindowsOff` | `[]` | The same for the second table |
| `DateFormat` | `dd.MM.yyyy` | Date format, also used by the snippet `{date}` placeholder |
| `Separator` | `" - "` | What goes before the date; `""` puts it right after the name (see [Separator](#separator)) |
