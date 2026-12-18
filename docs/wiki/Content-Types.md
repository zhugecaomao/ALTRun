**English** · [中文](Content-Types-zh)

# Content types and actions on a selection

A **content type** says what a piece of text or a file is: an order number, an email address, a PDF file... Once you describe a type, the custom commands and scripts you set for it are offered wherever that kind of content shows up, first in the list, so one order number can go to several systems in two keystrokes. Like Alfred's Universal Actions.

## Where content types are used
| Where | What you do | What you get |
|---|---|---|
| Any program | Select text, files or a URL and press `Ctrl+Alt+\` | The [action panel for the selection](Usage#actions-on-selected-content): your commands and scripts for its types first, then the built-in actions |
| Search results | `→` or right-click on a file or folder (also pinned, recent and browsed items) | Your commands and scripts for its types, right after Open ([see below](#files-in-the-search-results)) |
| [Clipboard history](Clipboard#running-your-commands-on-copied-text) | `→` on a text item | Your commands and scripts for its types, after Copy and Paste |
| Search results | `Enter` on a file whose type has **Open (Enter)** | That command opens it ([see below](#opening-a-type-of-file-with-a-program-of-your-choice)) |
| [Scripts](Scripts#scripts-for-selected-content) | `@altrun.selection PO` at the top of a script | The script is offered for that type, after the custom commands |
| [Custom hotkeys](Hotkeys) | "Search in ALTRun" with `po {selection}` | The search window with just the commands for one type ([see below](#a-hotkey-for-one-content-type)) |

It takes two steps: describe the type once, then choose which custom commands are for it (scripts name their types themselves). The commands for a type come first in its action panel, and `Enter` runs the first one.

## Defining your types
Describe your **content types** once in Preferences → Content Types → Content types (Add): a name, the kind and the pattern. `Text (regex)` types are a regular expression, matched against the selected text without leading and trailing spaces and line breaks (for example `^PO\d{8}$`; start it with `i)` to ignore case); `File (extensions)` types are extensions (for example `pdf, docx`). New installs come with typical types, each with a default command set for it: Email → Send Email, IP → Ping, Coordinates (such as `1.3521, 103.8198`) → Google Maps, Text files → Notepad, Images → Paint. **Add Examples** adds the types missing from your list and brings their commands into Custom Commands too (a missing command is added; your command of the same name that isn't set for any type yet gets the type). The **Test** box below the list shows which types a sample has and which commands it would show: type or paste text, or for a file type its path, drop the file on the box or choose it with `...`. The "Used by commands" column shows the commands set for each type.

![Preferences → Content Types: the types, the commands that use them and the Test box](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-selection.png)

**Built-in types** need no definition: `Text` (any text), `Url`, `File`, `Folder`, `Files` (several files or folders).

Some patterns:

| Name | Kind | Pattern | Matches |
|---|---|---|---|
| PO | Text (regex) | `^PO\d{8}$` | `PO12345678` |
| Invoice | Text (regex) | `i)^INV-\d{4,}$` | `INV-2041`, `inv-10233` (`i)` ignores case) |
| Drawing | Text (regex) | `^[A-Z]{2}-\d{3}(-[A-Z])?$` | `ST-101`, `AR-205-B` |
| Office | File (extensions) | `docx, xlsx, pptx` | `Report.docx`, `Budget.xlsx` |
| CAD | File (extensions) | `dwg, dxf` | `Level 3.dwg` |

In `ALTRun.json` (`F4`) the types are kept as:
```jsonc
"ContentTypes": [
  { "Name": "PO",  "Kind": "Text", "Pattern": "^PO\\d{8}$" },
  { "Name": "PDF", "Kind": "File", "Pattern": "pdf, docx", "OpenCommand": "k3x9a2mq" }
]
```

## Setting commands for a type
In a custom command's edit dialog, choose the types it is for in **Content types**: the **Types** button opens a menu of the built-in and your own types; click one to check or uncheck it (or type the names, separated by commas). Saving warns about a name that isn't a type. In `ALTRun.json` it is kept as `"ContentTypes"`:
```jsonc
{ "Title": "ERP order", "Type": "Url", "Target": "https://erp.example.com/order?id={query}", "ContentTypes": "PO" },
{ "Title": "Open in PDF tool", "Type": "File", "Target": "C:\\Tools\\PdfTool.exe", "ContentTypes": "PDF" }
```
`{query}` becomes the selected text or path (encoded in a `Url`); several files become `"a" "b"` (each quoted). A `File` / `Command` without `{query}` gets the selection added as its last argument, in quotes. `{query1}`, `{query2}` ... get the words of the selection; with too few words the command isn't listed ([several arguments](Custom-Commands#several-arguments-query1-query2)).

## Example: one order number, several systems
Say order numbers look like `PO12345678` and you look them up in an ERP and a warehouse system:

| Step | Where | What |
|---|---|---|
| 1 | Preferences → Content Types → Add | Name `PO`, kind `Text (regex)`, pattern `^PO\d{8}$`; type `PO12345678` in **Test** to check it |
| 2 | Preferences → Custom Commands → Add | "ERP order", type Url, `https://erp.example.com/order?id={query}`, Content types `PO` |
| 3 | Preferences → Custom Commands → Add | "WMS order", type Url, `https://wms.example.com/find?po={query}`, Content types `PO` |

Select `PO12345678` and press `Ctrl+Alt+\`: "ERP order" comes first, and typing filters the list as usual. The commands still work as before in the search box (by name or keyword). [Scripts](Scripts) can be offered for content types too (`@altrun.selection PO` at the top of the script): they come after the custom commands, and the selection is passed as their first argument.

## Example: one type of file, several programs
A menu of programs for each type of file, like Total Commander's F4 menu or RunAny's file menus: say you open Markdown files with Typora for reading and with VS Code for editing.

| Step | Where | What |
|---|---|---|
| 1 | Preferences → Content Types → Add | Name `Markdown`, kind `File (extensions)`, pattern `md, markdown`; drop a `.md` file on **Test** to check it |
| 2 | Preferences → Custom Commands → Add | "Typora", type File, target `C:\Program Files\Typora\Typora.exe` (or **...** to pick it), **Types** → `Markdown`. Leave Arguments empty: the file is added as the last argument, in quotes |
| 3 | Preferences → Custom Commands → Add | "VS Code", type File, the path of `Code.exe`, **Types** → `Markdown` |

Now:
- In Explorer, on the desktop or in Total Commander, select one or more `.md` files and press `Ctrl+Alt+\`: Typora and VS Code come first, `Enter` runs Typora, `↓` or typing `code` picks VS Code. Several selected files go to the program in one call (`"a.md" "b.md"`)
- In the search results, `→` or right-click on a `.md` file lists them too
- To open `.md` files with Typora on `Enter` in the search results, also set the type's **Open (Enter)** to `Typora` ([see below](#opening-a-type-of-file-with-a-program-of-your-choice)); the screenshot shows that

![The action panel of a .md file: Typora (the type's Open (Enter)) first, then Open, then VS Code](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/actions-file-type.png)

A script can be on the same menu: `@altrun.selection Markdown` at its top ([Scripts](Scripts#scripts-for-selected-content)). ALTRun doesn't add items to Explorer's own context menu (that takes a shell extension DLL); `Ctrl+Alt+\` works in any program instead.

## Files in the search results
Press `→` or right-click on a file or folder found by a search (or a pinned or recent item, or one in a folder you are browsing) and the commands and scripts for its content types come right after Open, as with `Ctrl+Alt+\`.

## Opening a type of file with a program of your choice
Like Total Commander's internal associations, a File type's **Open (Enter)** names the custom command that opens its files. `Enter` on such a file in the search results runs it, and it comes first in the file's action panel; Open there still uses Windows' association, and Windows' own settings aren't changed. Any custom command that runs a program can be chosen, whether or not it lists the type (in `ALTRun.json`: `"OpenCommand"`, the command's `Id`). Programs and shortcuts (`.exe`, `.lnk`...) always start as usual. This is for portable setups where Windows doesn't know a type, for example `.md` files opened by a portable editor:
1. Preferences → Custom Commands → Add: name `Typora`, type File, target `A_ScriptDir\..\Typora\Typora.exe` (a path next to ALTRun's folder, which still works when the USB drive letter changes)
2. Preferences → Content Types → Add: name `Markdown`, kind `File (extensions)`, pattern `md, markdown`, **Open (Enter)** `Typora`

The types list shows each type's **Open (Enter)**, and the command's edit dialog shows it on its "Triggers" line.

### Opening a selected file with it: the open hotkey
To use **Open (Enter)** on a file selected in any program (Explorer, Total Commander, a dialog...) without the panel, set a hotkey in Preferences → Content Types → **Open hotkey** (none by default; in `ALTRun.json`: `General` → `SelectionOpenHotkey`). Select a file and press it:

| Selected | What the open hotkey does |
|---|---|
| One file whose type has an **Open (Enter)** command (e.g. `notes.md` with the `Markdown` type above) | Runs that command on it at once, as `Enter` on the file in the search results |
| Selected text that is the path of such a file | The same |
| A file whose type has no Open (Enter) command (**Windows association** counts as none: the open hotkey doesn't open the file with it, it shows the panel), a program or shortcut, a folder, several files, or text | Shows the action panel, as the selection hotkey (`Ctrl+Alt+\`) does |
| A file whose path its command can't take (see [What a command can't take](#what-a-command-cant-take)) | Shows the panel, where the command's row says why |
| Nothing selected | Says "Nothing is selected" |

When a file has several of your types with an open command, the first of them in the types list decides, as for `Enter`. Only File types can have an Open (Enter) command, so for selected text the open hotkey always shows the panel. The selection is read the same way as for the selection hotkey (a simulated copy; the clipboard is restored).

![A File type's Open (Enter): Windows association or one of your custom commands](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/selection-type-editor-file.png)

## Starting from a selection
When no command or script is set for the selection's types, the panel ends with **Add a Command for This Content...** (the command edit dialog with "Content types" filled in: your own type when the selection has one, otherwise the built-in one such as `Text` or `File`). When none of your types match, **Make a Content Type from It...** comes too: the type edit dialog with a pattern guessed from the selection (digits `^\d{8}$`; letters then digits `^PO\d+$`; an email address; a link by its site, `^https?://(www\.)?github\.com(/|$)`; other text exactly as it is; files by their extension), and a line saying whether the selection matches while you edit it. After OK the command dialog for the new type opens; cancel it to keep only the type. Type to find them in the panel (for example `content`).

![The panel for PO12345678, which matches none of your types, filtered by "content"](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/selection-new-type.png)

![Make a Content Type from It...: the guessed pattern and whether the selection matches](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/selection-type-editor.png)

## A hotkey for one content type
Give the commands for that type the same keyword with `{query}` (for example `po` for "ERP order" and "WMS order"), then add a hotkey in Preferences → Hotkeys with the action "Search in ALTRun" and the search text `po {selection}`. Select an order number and press it: the search window lists just those commands with the number filled in; Enter runs the first, ↓ picks another. This uses the selected text only (on one line, at most 100 characters; see [Hotkeys](Hotkeys)), and the check for shells below doesn't apply there, as when you type the text yourself; for files, use `Ctrl+Alt+\`, where the commands for the file's type come first.

## What a command can't take
So that selected text can't run something else, a command can't take the text when it has a line break or a double quote (except for `Url` commands, where it is encoded), or when the command runs a shell (`cmd`, a batch file, PowerShell...; also through `%ComSpec%` or another program, such as `wt.exe` with `cmd /k ...` in the arguments) and the text has that shell's special characters (such as `&` `|` `%`, and for PowerShell also `( ) { } ' $ ;`). The command stays in the panel and says which characters are the reason; Enter on it only shows that message. PowerShell started directly (the target is `powershell.exe` or `pwsh.exe`) takes its special characters where the text is only text to it: put `{query}` in single quotes in `-Command`, for example `-Command "Get-ChildItem D:\Videos -Filter '*{query}*'"` (single quotes in the text are doubled automatically; not when the command runs a string as code again, such as with `Invoke-Expression`), or pass it to a script after `-File`, for example `-File D:\Tools\find.ps1 "{query}"`.

One exception after `-File`: text that **starts with a dash** (`-`, also `–` `—` `―`) is refused. PowerShell reads such an argument as a parameter name of the script, even in quotes: `-x` makes a script with `param()` fail, `-Out:C:\x.txt` sets the script's `-Out`, `-Force` turns on its `-Force` switch (`--` before it doesn't help). A dash later in the text (`a -b`) is fine. To pass such text, use `-Command` with `{query}` in single quotes instead. This applies to the selection and to the clipboard (`{query|clipboard}`); what you type yourself after a keyword (`find -Verbose`) is passed as you typed it.

| Text | `-File D:\Tools\find.ps1 "{query}"` | `-Command "D:\Tools\find.ps1 '{query}'"` |
|---|---|---|
| `report (2).pdf` | taken | taken |
| `a -b` | taken | taken |
| `-Verbose` | refused: starts with a dash | taken, as text |

## Settings
| Setting | Where | Default | Description |
|---|---|---|---|
| `SelectionHotkey` (in `General`) | Preferences → Content Types → "Selection hotkey" | `^!\` (`Ctrl+Alt+\`) | Opens the action panel for the selection; empty = off |
| `SelectionOpenHotkey` (in `General`) | Preferences → Content Types → "Open hotkey" | empty | One selected file whose type has an Open (Enter) command: runs it; anything else: the action panel ([details](#opening-a-selected-file-with-it-the-open-hotkey)); empty = off |
| `ContentTypes` | Preferences → Content Types → Content types | Email, IP, Coordinates, Text files, Images | The list of your types: `Name`, `Kind` (`Text` / `File`), `Pattern`, `OpenCommand` |
| `ContentTypes` of a custom command | The command's edit dialog → Content types | empty | The types the command is offered for, separated by commas |

The types and commands are lists like the others in Preferences: select a row and press `Alt+↑` / `Alt+↓` to change the order (see [Working with lists](Configuration#working-with-lists)); the order of the commands is the order in the panel.

## Related pages
- [Search and shortcuts → Actions on selected content](Usage#actions-on-selected-content): the built-in actions for text, URLs and files
- [Custom commands](Custom-Commands): command types, `{query}` and its defaults
- [Scripts](Scripts#scripts-for-selected-content): what a script for a type receives
- [Clipboard history](Clipboard): running your commands on text you copied earlier
