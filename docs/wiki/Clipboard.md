**English** · [中文](Clipboard-zh)

# Clipboard history

## Open and paste
Press `Ctrl+Alt+C` or type `clip` to list the text, files and images you copied (while typing, e.g. `cli`, a hint at the end of the list completes `clip `); `clip keywords` filters, `Enter` pastes into the front window, and `Ctrl+Del` removes an item from the history. The item you paste moves to the top and stays on the clipboard (like Ditto and Windows' `Win+V`), so `Ctrl+V` pastes it again without opening ALTRun. If ALTRun can't switch back to your window, the item is only copied, see [Paste mode](Snippets#paste-mode).

| To do this | Press / type |
|---|---|
| Open the history | `Ctrl+Alt+C` (change it in Preferences → Clipboard → Opening), or type `clip` and a space |
| Find an item | `clip keywords`, e.g. `clip invoice`; `clip image` lists images only |
| Paste into the window you came from | `Enter` |
| Copy without pasting | `→` → Copy |
| Remove an item | `Ctrl+Del` |
| More actions | `→` (or `F3` for the first one in the table below) |

![Clipboard history: Ctrl+Alt+C in Notepad, type to filter, Enter pastes](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-clipboard.png)

## What is recorded
| What was copied | Shown as | `Enter` | `F3` / `→` |
|---|---|---|---|
| Text | The beginning of the text | Pastes the text, formatted if it was copied with formatting (see below) | Save as a snippet / copy, paste, your commands and scripts for its content types (see below), search with each web search engine, large type |
| Files | The file names (separated by commas); one image file (a picture copied in QQ, WeChat and other chat programs is usually a file in their cache) with a thumbnail | Pastes the files (in Explorer that copies them there) | Add to custom commands / for one file: open, reveal in the file manager, copy path and more |
| Image (screenshot, picture from a web page...) | "Image 1920 × 1080" with a thumbnail | Pastes the image | - / open in the image viewer, reveal in the file manager |

One copied file or folder on a network location (`\\server\share\...` or a mapped network drive) is listed without asking the server, so the list and the `→` panel open at once when the server is offline. A name without an extension is taken as a folder there (since 2026.12.16.36).

## Running your commands on copied text
(Since 2026.11.25.) The `→` panel of a text item lists, right after Copy and Paste, the custom commands and scripts set for its [content types](Content-Types), the same rows as when you select that text in a program and press the selection hotkey. So text you copied earlier doesn't have to be found and selected again. `Enter` on the item itself still pastes.

| Copied text | Your settings | In the `→` panel |
|---|---|---|
| `PO12345` | a content type "PO" (`^PO\d+$`) and a command "Open PO" `https://erp.example.com/po/{query}` set for it | "Open PO" opens `https://erp.example.com/po/PO12345` |
| `https://example.com` | a command set for the built-in type Url | that command, with the address |
| any text | nothing set for its types | only the usual rows (no "Add a Command for This Content...": that is in the selection's panel) |
| several lines, or `"` / shell characters a command can't take | a command that would get them in its command line | the row is shown with the reason, as for a selection, and doesn't run |

Images and files in the history don't get these rows.

## Images
- Images are saved as PNG files in the `Clipboard\` folder (by default on this PC in `%LOCALAPPDATA%\ALTRun\Clipboard`, so they aren't uploaded every time when `Data\` is in a synced folder), at most 50 by default (`MaxImages`), and only recorded while "Keep history after ALTRun quits" is on; to stop recording images, turn off "Also record images" in Preferences → Clipboard → Keeping and saving
- Type `clip image` to see only images
- Thumbnails fill the icon square, cropped to the middle, so a wide screenshot doesn't become a thin strip; to see the whole image shrunk instead, turn off "Crop thumbnails to fill the icon" in Preferences → Clipboard → Opening (`FillThumbnails`). To see an image at full size, press `→` and open it in the image viewer

## Formatted text
(Since 2026.12.09.) Text copied from a web page, Word, Outlook and other programs that copy it with formatting (bold, links, tables, fonts...) pastes formatted again, as it would have right after copying. ALTRun keeps two formats with the text, the ones programs paste formatted text from: HTML (`HTML Format`) and RTF (`Rich Text Format`). `→` → "Copy to Clipboard" on the item puts the formatting on the clipboard too.

| You copy | Then paste it from the history into | You get |
|---|---|---|
| A paragraph with a link from a web page | Word, Outlook, a rich text editor | The paragraph with its link and bold text, as when pasting right after copying |
| The same paragraph | Notepad, a code editor, a chat box that takes plain text | Plain text (those programs only read the text) |
| Any formatted text | anywhere, without formatting | `→` → "Paste as Plain Text" on that item: pastes the text only (and leaves the text only on the clipboard) |

Rules and limits:
- Only while "Keep history after ALTRun quits" is on (`Persist = 1`), like images; the formatting is saved as a `.fmt` file in the `Clipboard\` folder, next to the images
- Only text that is recorded: longer than `MaxItemLength` (100,000 characters) isn't, so its formatting isn't read either
- Text over 20,000 characters is kept without its formatting: the formatting isn't even asked for, because a program like Excel only produces it for a large range when asked, and that can take seconds. The text is recorded as usual and pastes as plain text
- A format over 2 MB is left out, and if reading the formatting takes over 0.1 s (some programs only produce it when asked, a huge Excel range for one), none is kept: the item still pastes as plain text. Nothing is shown in either case
- The `.fmt` files are kept up to 100 MB in all, for the newest entries (one is at most about 4 MB). Past that, older entries lose their formatting when you copy something new: they stay in the history and paste as plain text, and their files are deleted. Pinned entries keep their formatting (it counts toward the 100 MB). Since 2026.12.16.
- Only HTML and RTF. Other formats a program may put on the clipboard (Office drawing objects, "Embed Source" / OLE objects that only work while that program runs, its own private formats) are not kept; copied files and images are items of their own (see above)
- Copying the same text again replaces the item, with the new copy's formatting or without any
- On another PC (the history in a synced Data folder with "Save in" set to keep images and long items on this PC only) the `.fmt` files aren't there: those items paste as plain text

## Search, pin, paste as plain text, merge
- **Search the text**: select a text item and press `→` to search it on each site from [Web Search](Web-Search)
- **Snippets in the list** (off by default, Preferences → Clipboard → Opening → "Also list matching snippets"): `clip`, `clip xxx` and the hotkey also list the [snippets](Snippets) that match, after the clipboard items (pinned items still come first). `Enter` pastes the snippet; `F3` / `Ctrl+Del` edit or delete the snippet itself. Handy when the text you need is either something you copied recently or something you saved
- **Pin**: select an item, press `→` and choose "Pin". Pinned items always stay at the top (with a pin at the bottom right of the icon), are never pushed out when the history is full, and are kept by "Clear Clipboard History"; good for addresses, account names and the like
- **Paste as plain text**: an item copied with formatting has "Paste as Plain Text" in its `→` panel (see [Formatted text](#formatted-text)). The system command "Paste as Plain Text" pastes the clipboard content without formatting (fonts, colors, tables...) and restores the clipboard afterwards. It's handiest as `Ctrl+Shift+V` in [custom hotkeys](Hotkeys)
- **Merge copies** (off by default, Preferences → Clipboard → Recording → "Press Ctrl+C twice to append to the previous item"): copy one piece, then select the next and press `Ctrl+C` twice quickly; both become one item (separated by a line break) and the clipboard holds the merged text, ready to paste. Like Alfred's Merging, handy for collecting bits from several places. Note: translators such as DeepL also use "press Ctrl+C twice", so with this on both react

## Privacy and where it is stored
- Content copied from password managers (KeePass, 1Password, Bitwarden...) is never recorded, nor is content marked "don't add to clipboard history"
- The clipboard is read about 0.15 s after a copy and closed right away (images are saved as PNG after it is closed), so screen capture tools and other programs that use the clipboard again right after writing it are not blocked
- **Never record from** (Preferences → Clipboard → Recording) is the table of programs whose copies are never recorded. A ticked program is left out while its window is in front; clear its check box to record it again
  - KeePass, KeePassXC, 1Password and Bitwarden are in it, ticked, from the start
  - To add a program, click **Detect...** below the table, then click a window of the program ([step by step](Quick-Switch#adding-a-program-with-detect)). It becomes a row of its own ("Added by you"), and can be turned off without removing it. A program that has a row already isn't added twice: its row is selected instead
  - **Advanced...** opens the programs you added as text, one program name per line, such as `Vault.exe`: remove one there or type a name
  - In `ALTRun.json`, `IgnoreApps` has the names of all ticked rows, and `IgnoreAppsOff` those you added and then unticked
  - What a program marks as private is never recorded, whether the program is ticked or not
- With `Persist = 0` the history is kept in memory only and is gone when ALTRun quits (no images either); turning it off in Preferences asks whether to delete the history saved so far too; otherwise it's saved on this PC only, in `%LOCALAPPDATA%\ALTRun\ClipboardHistory.json` (very long items, images and formatting separately in `%LOCALAPPDATA%\ALTRun\Clipboard\`), so it doesn't travel with a synced or portable Data folder. Preferences → Clipboard → Keeping and saving → "Save in" can keep the text history in the Data folder instead (`LocalFiles = 1`), or everything (`LocalFiles = 0`)
- Old items can be deleted automatically, see [Delete items after some days](#delete-items-after-some-days)
- Preferences → Clipboard → Keeping and saving → "Clear History Now" clears the history: it first says how many items it deletes, then does it right away, without OK or Apply; pinned items are kept

### Delete items after some days
Off by default: items stay until there are more than "Keep items". To have old ones deleted, set Preferences → Clipboard → Keeping and saving → "Delete after" to a number of days (`Features.Clipboard.KeepDays`, up to 3650); 0 turns it off again.

| "Delete after" | What happens |
|---|---|
| 0 (default) | Nothing is deleted for its age |
| 1 | Items not used for 24 hours are deleted |
| 30 | Items not used for 30 days are deleted |

- The days count from when an item was last copied or pasted from the history: what you still use stays. The time is the one shown under the item
- Texts, files and images alike; the saved images, long texts and formatting are deleted from the disk too. Copied files: only the item goes, never the files themselves
- Pinned items are always kept
- ALTRun checks at startup, whenever something is copied, and once an hour, so an item can stay up to an hour longer than set
- After OK or Apply, what is already older is deleted right away, without asking, and can't be brought back; pin what you want to keep first
- "Keep items" and "Keep images" still apply: whichever limit is reached first
- While "Record the clipboard history" is off nothing is deleted; "Clear History Now" still works

## Settings
Preferences → Clipboard, on three tabs:

| Tab | What is there |
|---|---|
| **Opening** | The hotkey and the keyword (`clip`) that open the history; what its list shows: matching snippets, how thumbnails look |
| **Recording** | The longest text recorded, `Ctrl+C` twice, and the table of the programs never recorded |
| **Keeping and saving** | How many items are kept and for how many days, "Clear History Now"; whether the history is kept after ALTRun quits, where it is saved, images and how many |

![Preferences → Clipboard → Opening](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-clipboard.png)

![Preferences → Clipboard → Recording](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-clipboard-recording.png)

![Preferences → Clipboard → Keeping and saving](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-clipboard-saving.png)

Settings that depend on another one are gray while they don't apply: "Save in" and "Also record images" without "Keep history after ALTRun quits", "Keep images" without "Also record images".

The same settings are in `Features.Clipboard` in `ALTRun.json`; every key with its default is in the [settings reference](Configuration#clipboard).

Clipboard history itself is turned on and off with "Record the clipboard history" at the top of Preferences → Clipboard, the same setting as Preferences → Features → "Clipboard history" (`Enabled`, on by default; ticking either one ticks the other). While it is off nothing is recorded and none of these settings takes effect, the hotkey included: the Clipboard page grays them out (the tabs can still be looked at). "Clear History Now" still works, for a history saved before.

| Setting | Default | What it does |
|---|---|---|
| `Hotkey` | `^!c` (`Ctrl+Alt+C`) | Opens the history directly |
| `Keyword` | `clip` | Keyword that lists the history |
| `MaxItems` | 200 | Items kept; the oldest unpinned ones go first |
| `KeepDays` | 0 | Delete items not copied or pasted for this many days; 0 = never ([more](#delete-items-after-some-days)) |
| `Images` / `MaxImages` | 1 / 50 | Record images, and how many |
| `Persist` / `LocalFiles` | 1 / 2 | Keep the history after quitting, and where (see above) |
| `MergeDoubleCopy` | 0 | `Ctrl+C` twice appends to the previous item |
| `ShowSnippets` | 0 | Also list matching snippets, after the clipboard items |
| `IgnoreApps` | KeePass, KeePassXC, 1Password, Bitwarden | Programs whose copies are never recorded ([more](#privacy-and-where-it-is-stored)) |
| `IgnoreAppsOff` | `[]` | Programs you added and then unticked: kept in the table, without effect (a list) |

## Related pages
- [Snippets](Snippets): text you paste often, with placeholders and `;keyword` expansion; `F3` on a text item saves it as one
- [Content types](Content-Types): the commands offered for copied or selected text
- [Custom hotkeys](Hotkeys): "Paste as Plain Text" and other system commands on a key
- [Data files](Data-Files): where `ClipboardHistory.json` and the `Clipboard\` folder are
