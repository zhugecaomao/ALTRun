**English** · [中文](Tips-zh)

# Tips

Features that are easy to miss, one line each; follow the links for the details. ALTRun also shows them: the empty search box shows a [usage tip](Usage#usage-tips) in gray, a different one each time, and typing `?` lists every syntax and shortcut (`? file` only those about files).

## In the search window

| Do this | To get |
|---|---|
| `Ctrl+↑` / `Ctrl+↓` | Earlier searches back. Type the start first and only the searches that start with it come up: after searching `b python`, type `b py`, press `Ctrl+↑`, change it to `gg python` and press Enter ([Shortcuts](Usage#shortcuts)) |
| `→` (caret at the end) | Every action for the selected item: run as administrator, open the containing folder, copy the path, open a terminal there... type to filter them ([Action panel](Usage#action-panel)) |
| `Alt+Enter` | Copy the selected item's path / URL / text; `Ctrl+Enter` shows and selects it in the file manager |
| `Ctrl+1` to `Ctrl+9` | Run row N without selecting it first |
| `Tab` on a folder | Browse into it; `Backspace` goes up a level ([Browsing folders](File-Search#browsing-folders)) |
| `Space` in an empty box | Search files only (file search mode) ([File search](File-Search)) |
| `Insert` | Mark several files, then `→` to open, copy or recycle them together ([Shortcuts](Usage#shortcuts)) |
| Drag a file result into a chat, an e-mail or a folder | It is copied there; the original stays where it is |
| `F3` | Edit the selected custom command, snippet or search engine and come back to your search ([Editing and deleting in the results](Usage#editing-and-deleting-in-the-results)); `F2` opens Preferences |
| Type `?` | The cheat sheet: every syntax and shortcut |

## Anywhere

| Do this | To get |
|---|---|
| Right-click in File Explorer → Send to → ALTRun | The file or folder becomes a [custom command](Custom-Commands#adding-commands), with its name and target filled in |
| Select text, files or a URL and press `Ctrl+Alt+\` | What you can do with it, the commands and scripts set for that kind of content first ([Content types](Content-Types)) |
| `Ctrl+Alt+C` | [Clipboard history](Clipboard): `→` on an entry pins it, pastes it as plain text or searches the web for it |
| `Ctrl+G` in an Open / Save dialog | The dialog goes to the folder open in File Explorer (or Total Commander, Directory Opus, Arke) ([Quick Switch](Quick-Switch)) |
| `Ctrl+D` (the default hotkey) while renaming a file | Today's date before the extension ([Date stamp](Date-Stamp)) |
| Type in File Explorer's file list | Search that folder; off by default, turn it on in Preferences → File search ([Type to Search](File-Search#searching-the-current-folder)) |

## Your own commands

| Do this | To get |
|---|---|
| `{query\|clipboard}` in a command's parameters | The keyword and a space (e.g. `ping `) plus Enter uses the text on the clipboard ([Commands with an argument](Custom-Commands#commands-with-an-argument-query)) |
| A [variable of your own](Custom-Commands#altruns-own-environment-variables) at the start of paths | On a new PC, or when the OneDrive path changes, change only the variable; existing commands can be rewritten to use it in one go ([Writing paths with your variables](Custom-Commands#writing-paths-with-your-variables)) |
| Scripts from the library | QR codes (`qr`), translation (`fy`), text recognition (`ocr`), world clock (`tz`)... download one into the `Scripts\` folder and it works ([Scripts](Scripts)) |

## Related pages
- [Search and shortcuts](Usage): every syntax and shortcut
- [Getting started](Getting-Started)
- [Features](Features)
