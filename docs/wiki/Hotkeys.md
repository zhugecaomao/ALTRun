**English** · [中文](Hotkeys-zh)

# Custom Hotkeys

Preferences → Hotkeys: give any hotkey one of your [custom commands](Custom-Commands), one of your [scripts](Scripts) or a [system command](System-Commands#system-commands), optionally only inside a certain window, or have it open ALTRun with a search already typed, for example the selected text in one scope. Custom commands and scripts can take the selected text or files.

## Adding a hotkey

**Add...** / **Edit...** open the hotkey window. From top to bottom, each part with a gray line saying what it is for; the line at the bottom says in words what the hotkey will do (for example `Ctrl+Alt+F opens ALTRun and searches "folder <selected text>" in all programs.`). When another hotkey already uses the same keys in the same windows (only one of them will work), the gray line under the hotkey box turns red and says which one; **OK** still saves it:

| Part | In the settings file | Description |
|---|---|---|
| Hotkey | `Key`, e.g. `^!f` | Click the box and press the keys (see [Setting hotkeys](#setting-hotkeys) below); mouse hotkeys: click the middle or a side button in the box. With "Keep the key's original function" ticked, the key still does what it normally does (a leading `~`) |
| Action | `Action` | **Choose...** opens a list to pick from: **Search in ALTRun** (`Search`), **Show / hide ALTRun** (`ToggleWindow`), your [custom commands](Custom-Commands) (`custom:<Id>`), your [scripts](Scripts) (`script:<file name>`) and the system commands (the Id, e.g. `TerminalHere`, is what the file stores). Type to filter it (names, keywords, pinyin initials); `↑` `↓` and `Enter` choose. The gray line below says what the command is and how it gets the selection; it is red when the custom command was deleted or the script is no longer in the Scripts folder |
| Search text | `SearchText`, e.g. `folder {selection}` | Only for Search: the search box starts with this text. `{selection}` is replaced by the text selected in the program you are in (on one line, at most 100 characters); when nothing is selected, or files are, it is left out and only `folder ` is typed. **Insert ▾** adds `{selection}` at the cursor or puts a scope first: `folder` (folders), `file`, `doc` (documents), `pic` (pictures), `recent`, `g` (Google); see [Usage](Usage) for the prefixes. Empty = an empty search box. The list shows it after the action, like `Search: folder {selection}` |
| Works in | `WinTitle` | **All programs** (empty), or **only in windows matching** a window: `ahk_exe WINWORD.EXE`, `ahk_class CabinetWClass` (File Explorer); `ALTRun` = only in ALTRun's search window. To fill it in, click **Detect...**, then click the window (or drag from the button onto it), and choose the program, the window class or the title ([step by step](Window-Switching#adding-a-window-to-a-list-the-finder-tool)) |

![Choose... lists ALTRun's own actions, your custom commands, your scripts and the system commands; type to filter](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/command-picker.png)

![Keys another hotkey already uses: the red line names it](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/hotkey-editor-clash.png)

### The selected text (`{selection}`)

To copy the selected text ALTRun presses `Ctrl+C` in that program: with nothing selected it waits up to 2 s before the window opens (programs such as Excel put the text there late), so only use `{selection}` where you want it. The clipboard is put back afterwards.

### Running a custom command
Choose it with **Choose...** (stored as `"Action": "custom:<Id>"`, the command's `Id` in `ALTRun.json`). A command with `{query}` or content types gets the selection as from [Content types](Content-Types): `{query}` becomes the selected text or path, and a file or command line without `{query}` gets it as its last argument; `{query1}`, `{query2}` ... get its words ([several arguments](Custom-Commands#several-arguments-query1-query2)), and a selection with too few words isn't passed (a notice says so); selected text with a line break, a double quote or characters a command line treats specially is not passed (a notice says why). With nothing selected, a command with a default (`{query|default}`, `{query|}`) runs with the default (`{query|clipboard}`: the text on the clipboard, with the same checks as selected text; see [Commands with an argument](Custom-Commands#commands-with-an-argument-query)), a plain `{query}` command with a keyword opens the search window with the keyword typed, so you type the rest, and one without a keyword says that nothing is selected. Other commands run directly, without copying the selection. The list shows such a hotkey as `Run: <command name>`. Deleting the command (on the Custom Commands page, or `Ctrl+Del` in the results) deletes the hotkeys that run it too; the question before deleting names them. A hotkey whose command is missing anyway (the settings file edited by hand, or synced from another PC) is shown in red as `(deleted command) custom:<Id>`, and says so when pressed.

![The list: red entries run a command that was deleted or a script that isn't in the Scripts folder](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-hotkeys-commands.png)

### Running a script
The same rules apply to a script with `@altrun.argument` or `@altrun.selection` (stored as `"Action": "script:<file name>"`); see [Scripts](Scripts). Renaming the file breaks the hotkey (shown in red as `(script not found) script:<file name>`). When you choose another Scripts folder, the hotkeys [follow their scripts](Scripts#a-hotkey-for-a-script).

![Preferences → Hotkeys → Edit...](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/hotkey-editor.png)

## Example: open the selected file in Notepad with Ctrl+Alt+N
1. Preferences → Custom Commands → Add...: name `Edit in Notepad`, type File, target `notepad.exe`, Arguments empty, **Types** → `Text files` (a type new installs have: `txt, log, ini...`). The content type is what makes the command take the selection; `{query}` in the arguments would do the same. New installs already have a `Notepad` command like this: you can just give it the hotkey
2. Still in the edit dialog, click **Set Hotkey...** and press `Ctrl+Alt+N` in the hotkey box, or later: Preferences → Hotkeys → **Add...** → **Choose...** → `Edit in Notepad`
3. Click OK, then OK / Apply in Preferences
4. Select a text file in Explorer and press `Ctrl+Alt+N`: Notepad opens it. The gray line under Action says what the command gets

![The hotkey window for a custom command: what it runs and what it gets](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/hotkey-editor-command.png)

The same command also comes first when you select such a file and press `Ctrl+Alt+\` ([content types](Content-Types)). A command found in the search results can get a hotkey too: `→` → **Set Hotkey...**.

## Built-in examples

New installs come with six examples:
- `Ctrl+Alt+Win+V` pastes the clipboard as plain text, everywhere (the same key as PowerToys "Paste as plain text")
- `Ctrl+Alt+F`: select a name anywhere (an email, a drawing list...) and press it: ALTRun searches folders with that name (`folder {selection}`); with nothing selected it opens with `folder ` typed
- `Ctrl+Alt+D`: the same for documents (`doc {selection}`)
- `Ctrl+Alt+R`: recent files and folders (`recent `)
- `Ctrl+Alt+T` in File Explorer (`ahk_class CabinetWClass`) opens a terminal in the current folder
- `Ctrl+R` in the ALTRun search window (`ALTRun`) rebuilds the index

Delete or change them as you like; existing settings keep their own list. **Add Examples** below the list adds the ones you don't have (a hotkey with the same key and window counts as already there) and tells you how many were added and skipped; they are saved when you press OK / Apply. To go straight to another scope, add a Search hotkey of your own, for example `pic {selection}` for pictures or `g {selection}` to search Google for the selected text. `F1`–`F4` in the search window are built in, see [Shortcuts](Usage#shortcuts).

## Other hotkeys
**Other hotkeys** below the list shows the hotkeys of ALTRun's own features (the keys during a screenshot: [Screenshots](Screenshots#all-keys)). They are set on the feature's page; double-click a row to go there. The list shows the boxes as they are now (before OK / Apply too).

| Used for | Page | Works in |
|---|---|---|
| Show ALTRun, and its second hotkey | General | Every window |
| Actions on the selection, opening the selected file | Content Types | Every window |
| Clipboard history | Clipboard | Every window |
| All snippets | Snippets | Every window |
| Take a screenshot | Screenshots | Every window |
| Dialog to the file manager's folder, the dialog panel's search box | Quick Switch, Dialog Panel | Dialogs |
| Add the date | Date Stamp | Its windows |

- **None** in the first column: the feature can have a hotkey, but none is set. For example, a new installation has none for all snippets and for opening the selected file. Double-click the row, click the hotkey box on that page and press the keys.
- A feature that is off isn't listed: its hotkey would do nothing. Turn the feature on first.
- Anything else can get a hotkey in the list above: a command, a script, or a search, for example `clip ` for the clipboard history.

![Preferences → Hotkeys](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-hotkeys.png)

## Caps Lock switches the input method
![Preferences → Keyboard](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-keyboard.png)

Like on a Mac: in Preferences → Keyboard → Input method, set **Caps Lock** to one of:
- **Press to switch input method**: switches to the next installed input method, like `Win+Space` (for example English (US) ↔ Microsoft Pinyin)
- **Press to switch Chinese / English mode**: switches the mode of the current input method, like pressing `Shift` in Microsoft Pinyin; handy when only a Chinese input method is installed

Holding Caps Lock for 0.3 s turns caps lock on or off (without waiting for you to let go) and briefly shows "Caps Lock On" / "Caps Lock Off" (untick "Show a notice when caps lock turns on or off" to turn that off); `Shift+Caps Lock` turns caps lock on or off as usual. It's off by default (`General.CapsLock`). Custom hotkeys that use Caps Lock as a modifier (such as `CapsLock & J`) don't mix well with it. It also works over remote control such as Chrome Remote Desktop: the very short extra Caps Lock presses that the remote tool sends to sync the caps lock state are ignored.

### Also in windows running as administrator
Windows doesn't let programs with normal rights control windows running as administrator, so by default Caps Lock doesn't switch there. Tick "Also in windows running as administrator" (`Keyboard.CapsLockElevated`) and ALTRun creates a scheduled task (confirm UAC once); from then on every start uses it to run a **small helper with administrator rights** (no more UAC prompts), and the helper exits with ALTRun. The same helper does [Quick Switch in dialogs of programs running as administrator](Quick-Switch#programs-running-as-administrator) when that option is on: one task for both. ALTRun itself keeps normal rights, so programs opened from it, drag and drop and network drives are not affected. Unticking it deletes the task (confirm once more) unless the Quick Switch option still uses it. After moving the ALTRun folder, turn the option off and on again. If the task can't be created, a message says whether the confirmation was cancelled or Windows refused it, with its code, and the option stays off; Preferences → Advanced → **Report a Problem...** has the details. Keep ALTRun in a folder only administrators can change (for example `C:\Program Files`) when you use this option: the task runs ALTRun with administrator rights without asking, so a program that could replace ALTRun in its folder could use it to get those rights. ALTRun warns when its folder can be changed without administrator rights.

## Setting hotkeys
Every hotkey in Preferences (the ALTRun hotkey, clipboard history, snippets, Quick Switch, date stamp, custom hotkeys) uses the same kind of box, recording the keys directly like Alfred and PowerToys:
- The box shows `Alt+Space`, `Ctrl+Alt+C` and so on. Click the box, "Press a shortcut..." appears with a small window below it that says what to press, and the keys you press are recorded
- `Esc` or a click on an empty part of the window cancels (keeps the old hotkey), `Backspace` / `Delete` clears it (no hotkey). The ALTRun hotkey stays cleared only while the second hotkey or double-tap is set; with neither, saving puts `Alt+Space` back (also with [the Win key alone](#opening-altrun-with-the-win-key-alone) set)
- A single letter, digit, space, Enter and the like would get in the way of typing and need `Ctrl`, `Alt` or `Win`: press one alone, and the small window says so in red ("A needs Ctrl, Alt or Win") and goes on waiting; `F1`–`F24`, `Pause` and similar keys work on their own
- While recording, ALTRun's own hotkeys are paused, and combinations such as `Alt+Space` or `Win+E` don't trigger Windows or other programs
- Left or right: by default `Ctrl`, `Alt`, `Shift` and `Win` work on either side. Tick "Tell left and right Ctrl / Alt / Shift / Win apart" in Preferences → General, and hotkeys recorded from then on keep the side you press: left `Alt` + `Space` shows as `LAlt+Space` and only the left `Alt` triggers it, so another program (for example voice input on `RAlt+Space`) can have the right one. Holding both sides records either side. Hotkeys already set stay as they are until you record them again. A hotkey with a side can't be a Windows system hotkey (those don't tell the sides apart), so it works through ALTRun's keyboard hook: it doesn't work while a window running as administrator is in front (see [FAQ](FAQ#caps-lock-and-other-features-dont-work-in-windows-running-as-administrator)); over the Start menu or Windows Search it works, and they are closed first
- When saving, you're warned if two global hotkeys are the same (for example the ALTRun hotkey and clipboard history both `Ctrl+Alt+C`). `Alt+Space` and `LAlt+Space` count as the same (the left `Alt` would trigger both); `LAlt+Space` and `RAlt+Space` don't. Hotkeys that only work in some windows (Quick Switch, date stamp, custom hotkeys with a window) can repeat

### In the settings file

The settings file still uses AutoHotkey syntax (`!` Alt, `^` Ctrl, `+` Shift, `#` Win, for example `!Space`; `<` / `>` before one of them = only the left / right key, for example `<!Space`), and you can edit it directly; special forms such as `CapsLock & J` are kept as they are until you record the hotkey again in Preferences.

### Opening ALTRun with the Win key alone

This is only in the settings file, at your own risk: add `"SingleTap": "Win"` to the `General` section of `ALTRun.json` (or `"LWin"` / `"RWin"` for only the left or right Win key; `""` turns it off again). Then one short press of the Win key with no other key opens ALTRun, like a press of the ALTRun hotkey:
- A short press no longer opens the Start menu. Hold the Win key a moment (more than about 0.3 s) and let go to open it, or press `Ctrl+Esc` or click Start. `Win+E`, `Win+R`, `Win+V` and the other Win shortcuts work as before
- While a window running as administrator is in front, Windows doesn't pass the key to ALTRun: there the Win key opens the Start menu as usual (see [FAQ](FAQ#caps-lock-and-other-features-dont-work-in-windows-running-as-administrator))
- Like double-tap, it does nothing while a game is in front, unless `DoubleTapNotInGames` is 0
- The ALTRun hotkey and the second hotkey keep working; it isn't in Preferences, because it changes what the Win key does in Windows
