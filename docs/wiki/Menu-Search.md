**English** · [中文](Menu-Search-zh)

# Menu search

The menu bar of the program you came from, as a list to search: type `m` and part of a command's name, and `Enter` runs it in that program, as if you had picked it in the menu. Each row shows where the command is in the menu and its shortcut, so you learn the shortcut on the way.

![m and a space over Notepad lists its menu bar](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/menu-search.png)

## Finding a command
Open ALTRun from the program's window (your hotkey, with the program in front), then:

| You type | You get |
|---|---|
| `m` | A hint; `Enter` or `Tab` completes `m ` |
| `m ` (`m` and a space) | Every command in the menu bar, in menu order |
| `m save` | `Save`, `Save As...` and other commands with "save" in the name |
| `m recent` | The commands in the `File › Recent` submenu: the menus above a command count too |
| `m ctrl+o` | The command with the shortcut `Ctrl+O` |
| `m bc` | Pinyin initials work too: `保存` (`bc`) in a Chinese menu |

Each row: the command's name, then where it is in the menu and its shortcut, for example `Open` with `File  ·  Ctrl+O` below it.
- A command with a check mark in the menu shows `✓` (`✓ View` below `Word Wrap`)
- A grayed-out command is listed with "not available now" and doesn't run; a grayed-out submenu is left out
- `&` (the underlined letter) and `(&F)` are taken out of the names
- Commands you chose before come first when you type, as elsewhere in ALTRun ([learned ranking](Usage#learned-ranking))

## Running a command
`Enter` (or a double-click) brings the program's window back to the front and runs the command there, as if you had picked it in the menu: a command that opens a dialog opens it in that program.

The command is checked again first: when it was taken out of the menu or grayed out in the meantime, or the window was closed, a notification says so and nothing runs.

## Which programs
It works with programs that have a standard Windows menu bar, such as Notepad4, SumatraPDF, 7-Zip and Total Commander, and many classic programs. The others have no menu ALTRun can read, and a hint row says so:

| Program | What `m ` shows |
|---|---|
| A standard menu bar | Its commands |
| A ribbon (Office, AutoCAD), a browser, a program that draws its own menu bar (Electron, Qt, the new Notepad and Paint in Windows 11) | "… has no menu bar to search" |
| A menu bar whose items Windows keeps no text for | "…'s menu bar has nothing to list" |
| ALTRun opened from the desktop or the taskbar | "Open ALTRun from a program's window, then type m" |

- Total Commander: every item of its menu is drawn by Total Commander itself, and they are listed all the same. With the [TC Commands](Scripts#example-total-commander-commands) script installed, the first row says that `tc` lists all of Total Commander's commands, also those that aren't in its menu; `Enter` on it types `tc `
- A submenu that a program fills only when it is opened (a list of recent files, for example) is empty here
- A program running as administrator doesn't take commands from ALTRun while ALTRun doesn't run as administrator: a notification says so

## A hotkey for it
Preferences → Hotkeys → Add...: the action "Search in ALTRun" with the search text `m ` (with the space), for example on `Ctrl+Shift+M`. Pressing it in a program lists that program's menu right away. See [Custom hotkeys](Hotkeys).

## Settings
Preferences → Features: "Menu search" turns it on or off; on the "Bookmarks and windows" tab, "Menu keyword" sets the keyword.

| Setting | Default | Description |
|---|---|---|
| `Features.Menu.Enabled` | `1` | Turn menu search on or off |
| `Features.Menu.Keyword` | `m` | The keyword that lists the menu (`m `) and searches it (`m word`) |

To use another keyword (for example `mm` when `m` is one of your own keywords), change "Keyword". Menu search never shows up in normal search, only with its keyword, and its commands aren't added to the recent items.

## How it works
ALTRun reads the menu bar of the window that was in front before it was shown (`GetMenu`, `GetMenuItemInfo`, `GetMenuString`), once when you type `m `; it is read again for another window, or after 3 seconds. `Enter` sends that window `WM_COMMAND` with the command's number, as Windows does when the command is picked in the menu. Nothing is sent anywhere else. Until test build 2026.12.16.25 this was the library script Menu Commands; delete `Menu Commands.ahk` from your `Scripts\` folder if you saved it.

## Related pages
- [Window switching](Window-Switching): `w` switches to an open window
- [Scripts](Scripts): TC Commands (`tc`) for all of Total Commander's commands
- [Search and shortcuts](Usage): keywords and how results are ranked
