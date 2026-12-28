**English** · [中文](Window-Switching-zh)

# Window switching

Type a window title or program name and `Enter` switches to that open window (restoring it if it is minimized), like PowerToys Run's Window Walker or Raycast's Switch Windows.

## Finding a window
| You type | You get |
|---|---|
| `w ` (`w` and a space) | Every window, front to back (the one you used last first) |
| `w excel` | Windows of Excel, and windows with "excel" in the title |
| `w quote` | Windows whose title contains "quote", such as `Quote 2026-118.xlsx - Excel` |
| `w bjb` | Pinyin initials of the title work too: a window titled `笔记本` |
| `quote` (no keyword) | Apps and commands first, then at most 3 windows whose title matches well (from 2 characters on) |

A window is matched by its title, its program name (`excel` for `EXCEL.EXE`) and the pinyin initials of its title, the same way as other results ([how matching works](Usage#how-matching-works)). Every window is a result of its own: three documents open in Word are three results, each with its title and "WINWORD.EXE - switch to this window" below it.

## Switching and closing
- `Enter` (or a double-click; a single click with "Open a result with a single click", see [Search and shortcuts](Usage)) switches to the window, restoring it first if it is minimized
- `→` on a window opens its actions:
  - **Window Info**: its title, class, program, path and more (see [System commands](System-Commands#window-info));
  - **Copy ahk_exe …** / **Copy ahk_class …**: the line a window list in Preferences or a hotkey's "Works in" takes;
  - **Copy Title**, **Copy Path** (the program), **Reveal in File Manager** (the program);
  - **Close Window**: closed the normal way, as with its × button, so a program with unsaved changes still asks first
- When the window was closed in the meantime, a notification says "That window has been closed"

![The actions of a window](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/window-actions.png)

![w and a space lists the open windows](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/windows.png)

## File Explorer tabs
Every tab of a File Explorer window is a result of its own, so a folder open in a tab behind another can be found by its name.

| You have | You type | You get |
|---|---|---|
| One Explorer window with the tabs `Downloads`, `Projects` (shown) and `This PC` | `w ` | `Projects`, `Downloads`, `This PC`, in that place of the list: the tab shown first, then the others in the tab bar's order |
| Same | `w down` | `Downloads`, with "File Explorer - C:\Users\you\Downloads" below it |
| Same | `downloads` (no keyword) | Apps and commands first, then the `Downloads` tab among at most 3 windows |

- A tab is matched by its title (the folder's name, as on the tab), the pinyin initials of the title and `explorer`; the line below it is the folder's path, or the tab's title for places that aren't folders on disk (This PC, Home, Control Panel)
- `Enter` shows that tab and switches to its window, restoring the window first if it is minimized. Windows has no command for showing a tab, so ALTRun selects the tab on the tab bar through UI Automation, the interface screen readers use; it works with the window behind others, and takes about 0.2-0.4 s
- Two tabs with the same title (two folders called `Same` in different places) are told apart by their place on the tab bar
- When the tab was closed in the meantime, or can't be selected (a tab bar add-on that changes it), the window is switched to as it is; the [debug log](FAQ#how-do-i-send-a-debug-log) says why
- `→` on a tab: **Copy Path** copies the folder's path (not `explorer.exe`'s); **Close Window** closes the whole window with all its tabs
- Windows 10 and Windows 11 before 22H2 have no tabs: each Explorer window is one result, with its folder's path below it
- The list of tabs is read again with the windows (reused while you keep typing within a second)

## Switching to a program that is already running
With Preferences → Search Window → Behavior → **Enter switches to a program that is already running** (off by default), `Enter` on a program that already has a window open switches to that window instead of starting the program again; `Shift+Enter` starts another one as before. The status bar says "Switch to Window" before you press `Enter`.

| You have | You type | `Enter` | `Shift+Enter` |
|---|---|---|---|
| Notepad4 open | `notepad4` | switches to the Notepad4 window (restored if minimized) | starts another Notepad4 |
| Two Excel windows | `excel` | switches to the one you used last | starts another Excel |
| No Notepad4 window | `notepad4` | starts Notepad4, as usual | starts Notepad4 |

The rules:
- **Which results**: applications, files found and [custom commands](Custom-Commands) that start an `.exe` as it is: the `.exe` itself, a name found on PATH or under App Paths (`notepad`, `chrome`), or a shortcut (`.lnk`) to an `.exe` without arguments. Pinned and recently used items, `Ctrl+1` - `Ctrl+9` and a single click (with "Open a result with a single click") do the same as `Enter`
- **Not switched, started as before**: anything with arguments (a shortcut or command with arguments asks the program to do something, such as open a file), `{query}` commands, documents, folders, web addresses, scripts, Store apps (`shell:AppsFolder\...`), targets with `*RunAs ` and commands run from a [hotkey](Hotkeys)
- **Which window**: one of the [listed windows](#which-windows-are-listed) whose program file is the same `.exe` (the full path, so two copies of a portable program in different folders are told apart); with several, the one in front, which is the one you used last. A program whose windows are all hidden (in the tray) or on another virtual desktop has no listed window, so it starts again: many programs that run only once then bring their own window back
- **Programs running as administrator**: while ALTRun isn't running as administrator, Windows doesn't tell it which program such a window belongs to, so the program starts again, as before
- **`Ctrl+Shift+Enter`** (run as administrator) and the action panel's **Open** always start the program
- When the window closed just before (within a second), the program starts as usual

## Adding a window to a list: the finder tool
Several settings take a list of windows (one condition per line: `ahk_exe program.exe`, `ahk_class ClassName` or part of the title). You don't have to look up a window's program or class with another tool: drag the finder tool (the box with a crosshair, as in WinSpy++) onto the window.

| Where | The finder tool | What it adds |
|---|---|---|
| Preferences → Quick Switch → **Other dialogs**, **Never in**, **No auto jump in** ([Quick Switch](Quick-Switch#automatic-switching)) | Bottom left of the **Edit...** window | The line you choose |
| Preferences → Date Stamp → both **Works in** lists ([Date Stamp](Date-Stamp#choosing-where-it-works)) | Same | The line you choose |
| Preferences → Snippets → Expand while typing → **Don't expand in** ([Snippets](Snippets#dont-expand-in)) | Same | The line you choose |
| Preferences → Clipboard → Opening and recording → **Never record from** ([Clipboard](Clipboard#privacy-and-where-it-is-stored)) | Same | The program name alone (`KeePass.exe`), at once: this list takes program names |
| A hotkey's **Works in** ([Custom hotkeys](Hotkeys)) | Right of the window box | The line you choose replaces the box, and "Only in windows matching" is selected |
| [Window Info](System-Commands#window-info) (`window info`) | Top left | Nothing: it shows the window you drop it on; while you drag, the control under the mouse is framed in yellow too |

Step by step:
1. Press the left mouse button on the finder tool and keep it pressed: the mouse becomes the crosshair.
2. Move over the window you want: it is framed in red, and a tooltip shows its program, class and title. Meanwhile ALTRun's own windows turn transparent, so a window they cover can be picked too; untick **Hide ALTRun while dragging** to keep them visible (until ALTRun quits). `Esc` cancels.
3. Release the mouse: the **Add Window** window opens below the finder tool, with one line per way to name the window. The list editor waits until you close it.
4. `Enter`, a double-click or **Add** adds the selected line at the end of the list (a line already in the list isn't added twice); `Esc` or **Cancel** adds nothing. Click **OK** in the list editor to keep the change.

![Add Window: the lines the window can be added as](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/window-pick-choice.png)

| Line | Kind | Matches |
|---|---|---|
| `ahk_exe notepad.exe` | program (selected first) | Every window of that program; usually the one you want |
| `ahk_class Notepad` | window class | Windows of that kind, from any program using the class (`#32770` is every standard dialog, of every program) |
| `Packing List.txt - Notepad` | title | Windows whose title contains this text (case-sensitive): it changes when the program opens another document, so shorten it to the part that stays, such as `- Notepad` |

- Some windows are skipped and the window under them is taken: ALTRun's own, windows the mouse goes through, minimized windows and windows on another virtual desktop.
- "Draws its own controls (no standard controls)" under the lines: the program draws its window itself (Qt, Electron, Arke...). The window can still go in the list, but features that read or type into a box may not work there; for example the date stamp can't find a file name box to rename.
- Another way to get the lines: `w` + the window's title, `→`, **Copy ahk_exe …** or **Copy ahk_class …** (see [Switching and closing](#switching-and-closing)).

## Which windows are listed
The same windows as on the taskbar:

| Listed | Not listed |
|---|---|
| Visible windows with a title, on the current virtual desktop | Hidden windows, windows without a title, tool windows (floating palettes), dialogs owned by another window, windows on other virtual desktops, suspended Store apps, the desktop, ALTRun's own windows |

The list is read again for each search (reused while you keep typing within a second), so a window opened a moment ago shows up. Windows are never added to the [recent items](Recent) and the learned ranking doesn't apply to them: a window is there only while it is open.

## Settings
Preferences → Features: "Window switching" turns the whole feature on or off; on the "Bookmarks and windows" tab, "Windows keyword" and "Show in normal search" below it map to:

| Setting | Default | Description |
|---|---|---|
| `Features.Windows.Enabled` | `1` | Turn window switching on or off |
| `Features.Windows.Keyword` | `w` | Keyword that searches windows only |
| `Features.Windows.InDefaultResults` | `1` | Also show windows whose title matches well when typing without the keyword |

To keep windows out of your normal results, turn off "Show in normal search" and use `w` when you want one. To use another keyword (for example `ww` when `w` is one of your own keywords), change "Windows keyword".

## Related pages
- [Search and shortcuts](Usage): keywords and how results are ranked
- [Custom hotkeys](Hotkeys): a hotkey with the action "Search in ALTRun" and the search text `w ` lists the windows with one key
