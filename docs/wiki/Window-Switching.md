**English** · [中文](Window-Switching-zh)

# Window switching

Type a window title or program name and `Enter` switches to that open window (restoring it if it is minimized), like PowerToys Run's Window Walker or Raycast's Switch Windows.

## Finding a window
| You type | You get |
|---|---|
| `w ` (`w` and a space) | Every window, the one you used before first, the one you are in last (see [Switching with one key](#switching-with-one-key)) |
| `w excel` | Windows of Excel, and windows with "excel" in the title |
| `w quote` | Windows whose title contains "quote", such as `Quote 2026-118.xlsx - Excel` |
| `w hidden` | Only the windows you [hid with ALTRun](#hiding-windows) |
| `w bjb` | Pinyin initials of the title work too: a window titled `笔记本` |
| `quote` (no keyword) | Apps and commands first, then at most 3 windows whose title matches well (from 2 characters on) |

A window is matched by its title, its program name (`excel` for `EXCEL.EXE`) and the pinyin initials of its title, the same way as other results ([how matching works](Usage#how-matching-works)). Every window is a result of its own: three documents open in Word are three results, each with its title and "WINWORD.EXE - switch to this window" below it.

## Switching and closing
- `Enter` (or a double-click; a single click with "Open a result with a single click", see [Search and shortcuts](Usage)) switches to the window, restoring it first if it is minimized
- `→` on a window opens its actions:
  - **Window Info**: its title, class, program, path and more (see [System commands](System-Commands#window-info));
  - **Copy ahk_exe …** / **Copy ahk_class …**: the line a window list in Preferences or a hotkey's "Works in" takes;
  - **Copy Title**, **Copy Path** (the program), **Reveal in File Manager** (the program);
  - **Hide Window**: takes it off the screen and the taskbar until you want it again (see [Hiding windows](#hiding-windows));
  - **Close Window**: closed the normal way, as with its × button, so a program with unsaved changes still asks first
- When the window was closed in the meantime, a notification says "That window has been closed"

![The actions of a window](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/window-actions.png)

![w and a space lists the open windows](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/windows.png)

## Switching with one key
The system command **Switch Window** (`SwitchWindow`) opens the list of windows. Give it a hotkey to switch without typing `w `:

1. Preferences → Hotkeys → Add
2. Click the hotkey box and press the keys, for example `Ctrl+Alt+W`
3. Action: **Choose...**, type `switch`, pick **Switch Window**, then OK

Then press the hotkey and:

| You press | You get |
|---|---|
| `Enter` | The window you used before this one. The same keys again bring you back |
| `↓`, then `Enter` | One further down the list |
| Part of a title or program name, then `Enter` | That window |

- **The order**: the windows from front to back, then the window you were in when ALTRun opened, then the [hidden ones](#hiding-windows). An Explorer window you were in goes there with all its tabs. With a dialog in front, it is the window the dialog belongs to. Windows that always stay on top are in front of the others, so they come first
- It has no hotkey to start with. `Alt+Tab` isn't a good choice: it would take the place of Windows' own switching, and holding `Alt` while pressing `Tab` again doesn't work here
- A hotkey with the action "Search in ALTRun" and the search text `w ` opens the same list. The command has one advantage: it goes on working when you change the keyword `w`
- The command needs window switching to be on and to have a keyword (Preferences → Features). When it is off, the command isn't among the results, and its hotkey says so

## Hiding windows
A window you want to keep open but not see can be hidden: it leaves the screen, the taskbar and `Alt+Tab`, and its program goes on running. ALTRun remembers it and brings it back.

| You want to | Do this |
|---|---|
| Hide the window you are in | Open ALTRun over it, type `hide window`, `Enter`; or a hotkey (below) |
| Hide another window | `w` + its title, `→`, **Hide Window** |
| Show one again | `w ` lists the hidden windows after the open ones, with "(Hidden)" after the title and a crossed-out eye on the icon; `Enter` shows it and switches to it. `w` + part of its title finds it too |
| See only the hidden ones | `w hidden`, or the command `hidden windows`; `w hidden report` searches among them |
| Show all of them | `show all hidden windows`: each in its old place, without switching to one |

![w and a space: the hidden window is listed last](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/windows-hidden.png)

**With a hotkey**: Preferences → Hotkeys → Add, choose the system command **Hide Window** (`HideWindow`). It hides the window in front, without opening ALTRun; holding the keys down hides only that one. **Hidden Windows** (`HiddenWindows`) and **Show All Hidden Windows** (`ShowHiddenWindows`) can have one too. An example: `Ctrl+Alt+H` hides the window you are in, `Ctrl+Alt+J` lists the hidden ones, `Enter` brings the first one back, which is the one hidden last.

The rules:
- **How it comes back**: in the same place and size, maximized or minimized as it was. Once shown, it is off the hidden list
- **Windows that belong to it**: tool palettes and dialogs of a window are hidden and shown with it. With a dialog or palette in front, **Hide Window** hides the window it belongs to
- **Floating windows that aren't on the taskbar**, such as a [picture pinned with ALTRun](Screenshots#pinned-pictures) or an image pinned with PixPin, can be hidden too: click it, then use the hotkey, or open ALTRun and type `hide window`. (`w` doesn't list them while they are shown.) Each pinned image is a window of its own, so each is hidden by itself, and **Show All Hidden Windows** brings all of them back. Their titles are the same, so the list adds the time each was hidden, and its size below: `PixPin 14:32:05 (Hidden)`, `PixPin.exe - 640 × 360 - switch to this window`. The last one hidden comes first, and `w hidden 14:32` finds those hidden at that time. The time stays the same when ALTRun restarts. A window without a title is listed under its program's name. Windows on the taskbar have titles of their own and are listed without a time
- **After hiding**, the next window gets the keyboard, as after closing one, and a notification says what to type to get the window back. To see one only when a window couldn't be hidden, turn off **Say when a window was hidden** in Preferences → Features → Terminal and system
- **Only windows hidden with ALTRun are listed**. Programs have many hidden windows of their own; showing those could disturb them
- **When you quit ALTRun**, every hidden window is shown again. When ALTRun restarts (saving Preferences, an update), they stay hidden and stay on the list. If ALTRun is ended by force or crashes, they are shown the next time it starts
- **A program that brings its hidden window to the front itself** (you start it again, or open a file with it): the window is shown and leaves the list. Firefox doesn't do that: with its window hidden, a web address you open goes into the hidden window. Show it from the list
- **File Explorer tabs**: hiding a tab hides its whole window with all its tabs. Hidden, it is one entry with the window's own title (`Projects and 2 more tabs - File Explorer`)
- **AutoCAD**: if the taskbar buttons of the drawings stay after hiding (reported for AutoCAD 2020), type `TASKBAR` on the AutoCAD command line and set it to 0: all drawings then share one taskbar button, which goes and comes back with the window. 1, a button for each drawing, is AutoCAD's default
- **Closing a hidden window** (`→`, **Close Window**) shows it first, since its program may ask about unsaved changes
- The hidden list is about one Windows session: after signing out or a restart of the PC there is nothing left to show

| What can't be hidden | You see |
|---|---|
| The desktop, the taskbar, the Start menu, ALTRun's own windows | "There is no window here that can be hidden" |
| Windows of programs running as administrator, while ALTRun isn't | "Can't hide ...: Windows doesn't allow it..." |
| A window whose program isn't responding | "Not hidden: ... isn't responding"; it stays as it is |
| A window that its program shows again within a second | "Not hidden: ... has shown itself again"; it isn't on the hidden list |
| One document of a program that shows its documents inside one window (such as AutoCAD drawings) | The whole program window is hidden, not the single document |

The commands need window switching to be on and to have a keyword (Preferences → Features), as a hidden window couldn't be found again otherwise. When both are set but you turn window switching off later, the hidden windows are shown as ALTRun restarts.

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
- **Which window**: one of the [listed windows](#which-windows-are-listed) whose program file is the same `.exe` (the full path, so two copies of a portable program in different folders are told apart); with several, the one in front, which is the one you used last. A window [hidden with ALTRun](#hiding-windows) is shown again when the program has no other. A program whose windows are all hidden (in the tray) or on another virtual desktop has no listed window, so it starts again: many programs that run only once then bring their own window back
- **Programs running as administrator**: while ALTRun isn't running as administrator, Windows doesn't tell it which program such a window belongs to, so the program starts again, as before
- **`Ctrl+Shift+Enter`** (run as administrator) and the action panel's **Open** always start the program
- When the window closed just before (within a second), the program starts as usual

## Adding a window to a list: the finder tool
Several settings take a list of windows (one condition per line: `ahk_exe program.exe`, `ahk_class ClassName` or part of the title). You don't have to look up a window's program or class with another tool: drag the finder tool (the box with a crosshair, as in WinSpy++) onto the window.

| Where | The finder tool | What it adds |
|---|---|---|
| Preferences → Quick Switch → **Supported dialogs**, **Never in**, **No auto jump in** ([Quick Switch](Quick-Switch#adding-a-program-with-detect)) | The **Detect...** button beside or below the list: click it, then click the window, or drag from it | The program (for **Supported dialogs** its window class too), at once |
| Preferences → Date Stamp → **Detect...** and **Advanced...** below each of the two tables ([Date Stamp](Date-Stamp#choosing-where-it-works)) | Same | The window class and the program, at once |
| Preferences → Snippets → Expand while typing → **Don't expand in** ([Snippets](Snippets#dont-expand-in)) | Same | The program, at once |
| Preferences → Clipboard → Recording → **Never record from** ([Clipboard](Clipboard#privacy-and-where-it-is-stored)) | Same | The program name alone (`KeePass.exe`), at once: this list takes program names |
| All these lists | The box with a crosshair at the bottom left of the **Advanced...** window | The line you choose (**Never record from**: the program name, at once) |
| A hotkey's **Works in** ([Custom hotkeys](Hotkeys)) | The **Detect...** button beside the window box, used the same way | **Add Window** opens (below); the line you choose replaces the box, and "Only in windows matching" is selected |
| [Window Info](System-Commands#window-info) (`window info`) | Top left | Nothing: it shows the window you drop it on; while you drag, the control under the mouse is framed in yellow too |

How to use **Detect...** step by step: [Adding a program with Detect](Quick-Switch#adding-a-program-with-detect); it works the same everywhere, only the window of a hotkey asks which line to use. In the lists, the window class is left out when the program's toolkit makes it up anew each time (WPF, Windows Forms, some MFC and ATL programs), because the line would never match again; then only the program is added.

The box with a crosshair, step by step:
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
The same windows as on the taskbar, and those you hid:

| Listed | Not listed |
|---|---|
| Visible windows with a title, on the current virtual desktop; after them the windows [hidden with ALTRun](#hiding-windows) | Windows a program has hidden itself, windows without a title, tool windows (floating palettes), dialogs owned by another window, windows on other virtual desktops, suspended Store apps, the desktop, ALTRun's own windows |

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
- [System commands](System-Commands): Hide Window, Hidden Windows, Show All Hidden Windows and the others
- [Custom hotkeys](Hotkeys): a hotkey for Switch Window or any other command
