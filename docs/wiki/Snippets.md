**English** · [中文](Snippets-zh)

# Snippets
Save text you use often (signatures, addresses, templates...) as snippets. Search by name, keyword or a word in the text, and `Enter` pastes it into the window you were in before opening ALTRun. Type `snip` to list all snippets, `snip xxx` to search snippets only (while typing, e.g. `sni`, a hint at the end of the list completes `snip `). To open that list with one key, set a hotkey in Preferences → Snippets → Search and paste (none by default). [Clipboard history](Clipboard) can list matching snippets after its items too: Preferences → Clipboard → Opening → "Also list matching snippets".

![Preferences → Snippets](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-snippets.png)

Preferences → Snippets, on three tabs:

| Tab | What is there |
|---|---|
| **Snippets** | The list: add, edit, delete, filter, [import and export](#importing-and-exporting). Double-click a snippet to edit it |
| **Search and paste** | The hotkey and the keyword (`snip`) that list all snippets, "Also search snippet text", and [how a snippet is pasted](#paste-mode) |
| **Expand while typing** | Turns [snippet expansion](#snippet-expansion) on or off, its prefix (`;`), and the windows where [nothing expands](#dont-expand-in) |

## Fields of a snippet

| Field | Description |
|---|---|
| Name | Required. Shown in search results and used for searching. Use words you would type to find it, for example `PT quotation` |
| Keyword | Optional and short, for example `pq`. An exact match ranks first; to auto-expand, type `;pq`. The prefix plus the keyword can be at most 40 characters (39 for the keyword with the default prefix `;`), without spaces; you're told before saving if it's too long. Several keywords: separate with commas (for example `sig, signature`); each one searches and expands |
| Text | Required. What gets pasted; can be several lines and use the placeholders below. Words in the text are searchable too (type at least 3 characters; turn it off in Preferences if you don't want this) |
| AutoExpand | Type `;keyword` in any program and it's replaced by the text right away |

**Copying a snippet** (since 2026.12.16): Preferences → Snippets → right-click a snippet → **Duplicate...** opens the edit dialog with a copy of it, to change into a new snippet, for example the same text in another language.

- **Name**: the original's name with the next free number: `Signature (2)`; copying `Signature (2)` gives `Signature (3)`, not `Signature (2) (2)`; `Report (2026)` is taken as a year and gives `Report (2026) (2)`
- **Text** and **AutoExpand**: copied as they are
- **Keyword**: left empty, since two snippets with one keyword would both be found and only one of them would expand; type a new one

OK adds the copy to the list (saved with OK / Apply in Preferences); Cancel adds nothing and the original stays as it was. Custom commands have the same menu entry, see [Custom Commands](Custom-Commands).

## Placeholders
Replaced when pasting:

| Placeholder | Replaced by |
|---|---|
| `{date}` | Today's date, in the DateFormat of the [date stamp](Date-Stamp) (default `dd.MM.yyyy`) |
| `{time}` | The current time `HH:mm` |
| `{datetime}` | Date + time |
| `{clipboard}` | The text on the clipboard |
| `{date:yyyy-MM-dd}` `{time:HH:mm:ss}` | Your own format (as in [FormatTime](https://www.autohotkey.com/docs/v2/lib/FormatTime.htm), for example `dddd` for the day of the week) |
| `{date+7}` `{date-1:dd.MM}` | A date some days later / earlier, optionally with a format |
| `{clipboard:1}` `{clipboard:2}` | The 1st, 2nd previous text in the clipboard history (like Alfred; `{clipboard}` is the current clipboard; files and images are skipped) |
| `{uuid}` | A randomly generated UUID, different each time |
| `{cursor}` | The cursor ends up here after pasting |
| `{enter}` `{tab}` | Presses the `Enter` / `Tab` key there (see below) |

### Pressing Enter or Tab: `{enter}` `{tab}`
A line break or a tab in the text is a character: in a single-line box it is ignored or pasted as is, and it doesn't confirm anything. `{enter}` and `{tab}` press the key instead, after the text before them has been pasted:

| Snippet text | Typed where | Result |
|---|---|---|
| `Microsoft YaHei{enter}` (keyword `yh`) | PowerPoint's font box: `;yh` | the font name is filled in and confirmed, as if you pressed Enter |
| `John Smith{tab}john@example.com{tab}+65 1234 5678` | the first box of a form | fills three boxes, moving on with Tab |
| `{tab}` at the start | anywhere | Tab first, then the text |

- Any case works (`{Enter}`, `{TAB}`)
- `{cursor}` counts only after the last `{enter}` / `{tab}` (the caret can't move back past a key); earlier ones are dropped
- `{enter}` really presses Enter: in a chat window it sends the message, in a dialog it may press the default button
- Line breaks alone after the last `{enter}` / `{tab}` are ignored: an extra Enter at the end of the text box is easy to miss, and pasting it would land wherever the key moved the focus (in PowerPoint, on the selected text box). To press Enter twice, write `{enter}{enter}`; anything else after the key (`{enter}` then a new line and text) is pasted as usual
- Placeholders that put in text (`{clipboard}`...) never press keys, even when that text contains `{enter}`

## Snippet expansion
Type `;keyword` (for example `;sig`) in any program and what you typed is deleted and replaced by the snippet text, like Alfred's snippets. The `;` prefix keeps normal typing from triggering it by accident; change it in Preferences → Snippets → Expand while typing → "Keyword prefix" (`Features.Snippets.ExpandPrefix`). Untick "Expand snippet keywords typed in any app" there to turn expansion off for all snippets. To stop a single snippet from expanding, untick "Expand automatically when typed" in its edit window (`"AutoExpand": 0`); it can still be searched. Snippets don't expand in ALTRun's own search window, in Windows password boxes, or in the windows listed under [Don't expand in](#dont-expand-in).

To see what expands what, type `snip` in the search window: each snippet's second line starts with what you type to expand it (`;sig, ;signature · Paste snippet · ...`); Preferences → Snippets lists them too.

![Typing snip lists the snippets, each with what expands it](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/snippets.png)

![Snippet expansion: typing ;thx in Notepad expands the email reply, with the caret after "Hi"](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-snippets.png)

## Don't expand in
![Preferences → Snippets → Expand while typing](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-snippets-expand.png)

Preferences → Snippets → Expand while typing → "Don't expand in" (`Features.Snippets.ExpandExclude`): a table of programs. Typing `;keyword` in a ticked one doesn't expand anything. Useful for Remote Desktop, password managers, games, or programs where you really type text starting with `;`.

- In the table from the start, ticked: the remote desktop programs Remote Desktop (`mstsc.exe`), ToDesk, Sunlogin (`SunloginClient.exe`), AnyDesk, TeamViewer and RustDesk, and the password managers KeePass and KeePassXC. Clear a check box to expand snippets in that program
- What you type in a remote desktop program goes to the other PC, so the ALTRun there expands the keyword; if both did, the text would arrive broken
- To add a program, click **Detect...** below the table, then click a window of the program ([step by step](Quick-Switch#adding-a-program-with-detect)). It becomes a row of its own ("Added by you"), and can be turned off without removing it. A program that has a row already isn't added twice: its row is selected instead
- To remove a program you added or write a rule by hand, click **Advanced...**: one window per line, for example `ahk_exe game.exe`, `ahk_class Notepad`
- Each item can be:
  - `ahk_exe program.exe`: every window of that program (Task Manager → Details shows the program name)
  - `ahk_class ClassName`: windows of that class
  - part of the window title (case-sensitive), for example `Remote Desktop Connection`
- In `ALTRun.json`, `ExpandExclude` has the windows of all ticked rows, and `ExpandExcludeOff` those you added and then unticked
- Remote desktops: what you type in a remote desktop window passes through this PC first, so the ALTRun here would expand it too, and the result reaches the remote PC broken (for example only a `v`, or nothing): the ALTRun on the remote PC should expand it. For a remote desktop in the browser (Chrome Remote Desktop), add part of its window title (usually the remote PC's name) together with the browser, for example `OFFICE-PC ahk_exe msedge.exe` (Chrome: `ahk_exe chrome.exe`); other browser windows still expand
- Whatever is listed here, snippets never expand in ALTRun's own search window or in Windows password boxes
- To keep a single snippet from expanding, untick "Expand automatically when typed" in its edit window instead

## Paste mode
![Preferences → Snippets → Search and paste](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-snippets-search.png)

Preferences → Snippets → Search and paste → "Paste by" (`Features.Snippets.PasteMode`):
- `Auto` (default): types single-line text of up to 100 characters (instant, leaves the clipboard alone); text with several lines, tabs, more characters or emoji goes through the clipboard
- `Clipboard`: borrows the clipboard + `Ctrl+V`, then restores the clipboard (the default before 2026.10.14; changed to `Auto` on upgrade)
- `Type`: types the text character by character, for programs that don't accept pasting

**Restore clipboard after** (`Features.Snippets.PasteDelay`, 300 ms): a snippet that goes through the clipboard replaces what you had copied for a moment; after this time your own content is put back. Some programs read the clipboard late (slow PCs, remote desktops, large documents): when your old clipboard content gets pasted instead of the snippet, raise it, for example to 800. It doesn't matter for text that is typed.

In the **console on Windows 7 / 8 / 8.1** (cmd, PowerShell: window class `ConsoleWindowClass`) `Ctrl+V` doesn't paste, it only shows `^V`, so ALTRun always types the text there, whatever the setting, for snippets and the clipboard history alike. Each line break is Enter, so a snippet with several lines runs line by line, and a Tab in the text works as the Tab key (in cmd it completes a file name). From Windows 10 on, and in other terminals (Windows Terminal, mintty, PuTTY), nothing changes.

The clipboard history uses the same setting, but what it pastes stays on the clipboard: with `Auto` and `Clipboard` it always goes through the clipboard (nothing is restored, so there is no wait); with `Type` it is typed and also put on the clipboard.

**When the window can't be brought back** (since 2026.12.16): a snippet or clipboard history item picked in the search window goes into the window you were in before. If ALTRun can't switch back to it (it was closed meanwhile, it doesn't respond, another window came to the front, or a dialog it opened meanwhile blocks it), nothing is typed or pasted, so the text doesn't end up in another window. It is copied instead, and a notice says so: click where you want it and press `Ctrl+V`. A snippet with `{enter}` / `{tab}` is copied as one text, with a line break / tab in their place. A dialog open over that window (Find, Save As...) counts as the window. Automatic expansion isn't affected: it replaces what you just typed in the current window.

**Windows 11 Notepad** reads keys later than they arrive: `Ctrl+V` can come out as a single `v`, and typed text as the last character over and over. In its text box (`RichEditD2DPT`) ALTRun therefore sends no keys (since 2026.12.16.137): it puts the text straight into the box, whatever **Paste by** is set to, for snippets, the clipboard history and other text ALTRun pastes. The clipboard isn't used for it, and one `Ctrl+Z` takes the text out again; after an automatic expansion it brings back the abbreviation. `{enter}` and `{tab}` go in as a line break and a tab. Two cases still use keys, sent one by one with a short pause: a clipboard history entry with formatting (pasted with `Ctrl+V`), and when the text can't be put in directly, for example while the abbreviation is still in the window of an input method; the log then has a line starting with `PacedBox`.

## Importing and exporting
Preferences → Snippets → Snippets → "More ▾":
- **Import from a table**: paste cells copied from Excel, or click "Open File" to read a CSV / TSV file (UTF-8, or the system's default encoding). Columns: Name | Keyword | Text | Expand automatically (optional, `1` / `0`, blank = on). A header row is skipped, rows without text are skipped, and a missing name is taken from the keyword or the first line of the text
- A row whose keyword matches an existing snippet (ignoring case; or whose name matches, when there's no keyword) updates it; other rows are added. If a keyword is too long or has spaces (so it can't expand), auto-expansion is turned off for it
- Imported snippets are saved when you click OK or Apply in Preferences; Cancel discards them
- **Export to CSV**: with a header row, UTF-8 with BOM, so Excel opens it directly; edit it there and import it again
- **Add Examples** (in the same menu): adds the default snippets you don't have yet (a snippet with the same name or keyword counts as already there) and tells you how many were added and skipped; saved when you press OK / Apply
