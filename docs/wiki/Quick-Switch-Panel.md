**English** · [中文](Quick-Switch-Panel-zh)

# Dialog Folder Panel

The folder panel is the visual way to use Quick Switch. It is enabled by default. When an Open / Save dialog (or a [Browse for Folder](Quick-Switch#browse-for-folder-dialogs) dialog) appears, the panel attaches below it, or above it if there is not enough room. Click a folder to jump there without remembering a shortcut.

![Quick Switch folder panel below an Open dialog](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/quickswitch.png)

## Contents and controls

- Lists the current and opposite panels of each Total Commander window, the current tab (and the other side) of each Directory Opus window, the active pane (and, with Dual Pane on, the other pane) of each [XYplorer](File-Managers#xyplorer) window, the active pane (and, in split view, the other pane) of each [Arke](File-Managers#arke) window, then the folders of its other tabs, the tab shown of each [ZSDesk](File-Managers#zsdesk) window, open File Explorer windows and recently used folders. Your [favorite folders](#favorite-folders) are in the star menu at the top right.
- The search box filters the list first, then searches matching folder and file names with Everything (or ALTRun's built-in file index); folders are listed before files.
- Selecting a file jumps to its containing folder; it does not open or save the file. In an Open dialog the file's name is filled in too, see [Choosing a file](#choosing-a-file).
- Without Everything, the built-in index covers only the folders listed in Preferences → Search Sources → "Folders" (by default the Desktop, Documents and Downloads). When nothing is found, the panel shows a row naming them; press `Enter` (or click it) to open that page and add the folders you search.
- Use `↑` / `↓` to select, `Enter` to jump and `Esc` to return to the original dialog. With a Chinese input method, the first `Enter` may commit the composition; press it again to jump.
- The panel hides when the dialog is not in the foreground and uses the current ALTRun theme. It is as wide as the dialog (at least 420 pixels at 100% scaling, at most the width of the screen), and follows when the dialog is resized.
- The panel never covers the dialog's buttons or file list. When there is not enough room below or above the dialog for the whole list, it shows fewer rows (at least 3; scroll for the rest). When even 3 rows don't fit (a tall or maximized dialog), only the search box is shown, below or above the dialog, or over the middle of its title bar (half its width, at least 420 px at 100%: both ends of the title bar stay free, with the dialog's title and its minimize / maximize / close buttons, so you can still drag the dialog or double-click the title bar to restore it); the panel follows when you maximize, restore or snap the dialog; click it (or press `Ctrl+Shift+G`) to open the list, and it closes again when you go back to the dialog.

![A maximized Open dialog: only the search box, over the middle of the title bar](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/quickswitch-maximized.png)

In a standard Open / Save dialog, `Ctrl+Shift+G` temporarily shows the panel and focuses its search box. This works even when automatic display is disabled.

## Favorite folders

Folders you often save to or open from are in the star menu at the top right of the panel:

![The panel's star menu with a favorite's subfolders](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/quickswitch-favorites.png)

- **Jump**: click the star (or press `Alt+↓` or `F4` in the panel's search box, as for a drop-down list), then a favorite. A favorite with subfolders opens a submenu with its subfolders (one level); the favorite itself is the first, bold item, so a click always jumps. The first 30 subfolders by name are listed, sorted as in Explorer ("2" before "10"); hidden and system folders are left out. At most 500 are read, so a favorite with thousands of subfolders opens at once ("470+ more folders").
- **Search**: the panel's search box also finds favorites, listed first and marked "Favorite".
- **Add**: star menu → **Add Current Folder "…" to Favorites** for the folder the dialog shows now, or right-click a folder in the panel → **Add to Favorites**. A short notice confirms it.
- **Keyboard**: `Ctrl+D` adds the dialog's current folder while the caret is in the panel (click the panel, or press `Ctrl+Shift+G`, first). In the dialog itself `Ctrl+D` is the [date stamp](Date-Stamp) hotkey and adds a date to the file name.
- **Remove**: right-click a favorite in the panel (open in a file manager, or found by the search) → **Remove from Favorites**.
- **Edit the list**: star menu → **Edit Favorites...**, or Preferences → Dialog Panel → "Favorite folders" → **Edit...**, one folder per line; environment variables such as `%USERPROFILE%\Documents` work.

Favorites are listed in the order they were added and are saved in `ALTRun.json`. Subfolders are read when the menu opens, and only on this PC's own drives: for a favorite on a network share, a mapped network drive or a CD, the menu shows the favorite without subfolders, so a disconnected drive can't make the menu hang.

To have no subfolders at all, turn on Preferences → Dialog Panel → **Favorites menu: don't list subfolders** (off by default). Each favorite is then one menu item: a click jumps there, nothing opens when the mouse moves over it, and no folder is read when the menu opens, so a hard disk that has to spin up doesn't hold the click.

## Search scope

Preferences → Dialog Panel → **Search box finds** controls the scope:

- **Automatic** (default, since 2026.12.16.54): depends on the dialog. In a dialog that opens files it finds folders and files, as a file you choose there can be opened right away; in any other dialog only folders. The gray text in the search box says what it finds. Updating doesn't change the settings you have: the old default was "Folders only", so choose "Automatic" yourself after updating from an older version.
- **Folders only**: only matching folders are shown.
- **Folders and files**: search both in every dialog; folders remain grouped first so files with the same name do not push them out.

| Dialog | **Automatic** finds |
|---|---|
| Open, also one for choosing files to send or attach | Folders and files |
| Save As, Select Folder | Folders only |
| The extract windows of 7-Zip / WinRAR | Folders only |
| Old-style dialogs, dialogs a program draws itself, and programs running as administrator | Folders only |

### Choosing a file

When the results have files, choosing one (click, or `↓` and `Enter`) does this:

| Dialog | What happens |
|---|---|
| Open, also one for choosing files to send or attach | Goes to the file's folder and puts its name into the file name box, with the caret there, and selects it in the list. Press `Enter` or click Open to take it |
| Save As | Only goes to the folder. The suggested name stays, so you don't overwrite the chosen file by mistake |
| Select Folder | Only goes to the folder |
| Old-style dialogs (a "Look in" list at the top), dialogs a program draws itself, and programs running as administrator | Only goes to the folder |

- ALTRun never presses Open for you: in a program that sends files, that would send it at once.
- For example: in an Open dialog, type `budget` in the panel, press `↓` to `Budget 2026.xlsx`, `Enter`: the dialog shows the folder with `Budget 2026.xlsx` in the file name box; `Enter` again opens it.
- The file is selected in the list a moment after the name is filled in (about 0.3 s), and scrolled into view (since 2026.12.16.51). ALTRun starts itself once more for that and ends it right after.
- When it can't be told which row is the file, none is selected, and the name in the box works as usual. For example, `Report.docx` and `Report.pdf` with Windows hiding file name extensions, in a view that doesn't show the type (icons, List); use Details to have it selected. The same goes for folders with tens of thousands of files and for files the dialog's file type filter hides.
- In folders the dialog shows by name instead of by path (Documents, Desktop...) the box gets the whole path until the file is selected. It means the same file.
- Release `Enter` after choosing: while it is held (for more than about a second) the name isn't filled in, as the repeated key would confirm the dialog.

Recent folders come from Windows' **Recent items**. For a file that was opened, its containing folder is used. With [Include folders left in Total Commander](File-Search#folders-left-in-the-file-manager) ticked, the folders you left in Total Commander are listed too, merged with Windows' items newest first and tagged "Left in Total Commander": the list isn't empty when Windows' recent items are turned off. The default is 10 recent folders; set it to 0 to hide them.

## Settings

![Preferences → Dialog Panel](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-dialogpanel.png)

Change these in Preferences → Dialog Panel. They are stored under `Extensions.QuickSwitch`:

| Setting | Default / values | Purpose |
|---|---|---|
| `ShowPanel` | `1` | Automatically show the folder panel |
| `PanelSearch` | `auto` / `folders` / `all` | `auto`: folders and files in dialogs that open files, only folders in the others; `folders`: folders only; `all`: folders and files everywhere |
| `Favorites` | `[]` | Favorite folders, in the star menu (see [Favorite folders](#favorite-folders)) |
| `FavoritesNoSubfolders` | `0` | `1`: the star menu lists the favorites only, without their subfolders |
| `RecentFolders` | `10` | Number of recent folders; `0` = none |
| `MenuHotkey` | `Ctrl+Shift+G` | Show the panel and focus its search box |

For the other shortcuts and automatic switching settings, see [Quick Switch](Quick-Switch).
