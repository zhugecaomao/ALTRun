**English** · [中文](Recent-zh)

# Pinned, frequent and recent items

Before you type anything, the search window lists your pinned items and, if you turn them on, the items you open most often and the items you opened recently, so the things you use every day are one `↓` and `Enter` away (or `Ctrl+1`–`Ctrl+9`). Like the favorites and recent items of Raycast and Alfred.

![Empty search box: pinned and recent items](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/empty.png)

| Shown | By default | Where it comes from | Kept in |
|---|---|---|---|
| Pinned items (a pin at the bottom right of the icon) | On | Items you pin yourself, in your order | `ALTRun.json` (`Features.Recent.Pinned`): travels with your settings |
| Frequently used items | Off | What you opened from the search window at least twice, most often first | `Data\Knowledge.json`, with the recent items |
| Recently opened items | Off | What you opened from the search window, newest first | `Data\Knowledge.json`: the last 50 are kept |

They are listed in this order, and each item shows once, in the first list it belongs to: a pinned item isn't listed again among the frequent or recent items, and a frequent one isn't listed again among the recent ones.

![Preferences → Search Window → Empty search box](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-window-empty.png)

## Pinned items
- **Pin**: on any result, press `→` to open the action panel and choose **Pin to Empty Search Box** (also on a recent item in the empty search box)
- **Unpin**: select it in the empty search box and press `Ctrl+Del` (it asks first), or `→` → **Unpin**
- **Change the order, unpin several at once**: Preferences → Search Window → Empty search box → "Show pinned items" → **Edit...**: **Move Up** / **Move Down** / **Unpin**, then OK
- Pinned items are your quick favorites in the empty search box; they are not the same as the [Favorite folders](Quick-Switch-Panel) of the dialog panel

![Preferences → Search Window → Edit...: the pinned items](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/pinned-editor.png)

## Frequently used items
- Turn on Preferences → Search Window → Empty search box → "Show frequently used items"; the row below, "Frequent items to show", sets how many (5 by default)
- Counted: each time you open an item from the search window (`Enter`, an action in the action panel, the right-click menu), in a search or in the empty search box. An item counts as frequently used once it has been opened **twice**: opened once may only have been a look
- Order: the most often opened first; with the same count, the one opened more recently first
- When you update to the version with this feature, the items already in the recent list start from how often each was chosen before (the learned ranking); any other item starts counting the first time you open it
- The 20 most often opened items are kept even when you open many other things once; past 50 items, the oldest of the rest are forgotten
- **Remove one**: select it and press `Ctrl+Del` (it also goes from the recent items, and its count starts again)
- **Start counting again**: **Clear...** next to "Show frequently used items" sets every count back to the start, so no item is frequent until it is opened twice again; the recently used items and the pinned items stay
- **Clear...** next to "Show recently used items" clears the frequent items too: they are counted from the recent items (see below)

Example, with 3 frequent and 2 recent items to show:

| Opened (oldest first) | The empty search box shows |
|---|---|
| Report.docx ×5, Notepad ×3, Budget.xlsx ×2, Paint ×1, Calculator ×1 | Report.docx, Notepad, Budget.xlsx (frequent), then Calculator, Paint (recent) |

## Recently opened items
- Turn on Preferences → Search Window → Empty search box → "Show recently used items"; the row below, "Recent items to show", sets how many (5 by default)
- Opening an item again moves it to the top
- **Remove one**: select it and press `Ctrl+Del`
- **Forget all of them**: **Clear...** next to the check box. The frequent items are cleared too, as their counts are kept with the recent items; the pinned items stay. Preferences → Advanced → "Reset Learned Ranking" clears them too

## What can be pinned and remembered
Only results you can open again later:

| Remembered | Not remembered |
|---|---|
| Apps, files, folders, URLs, custom commands, system commands | Clipboard history, calculations, snippets, web searches, windows, terminal commands, the cheat sheet |

Files, folders and URLs are saved with their path; system commands by their Id, so they show in the current interface language. A file that has since been moved or deleted is still listed: remove it with `Ctrl+Del`.

## Gray text in the empty search box
"ALTRun Search" by default; change it in Preferences → Search Window → Empty search box → "Placeholder text" (leave it blank for the default, or type a single space to show nothing). While a usage tip is shown ("Show a usage tip"), the tip takes its place.

## Settings
| Setting | Default | Description |
|---|---|---|
| `Window.ShowPinned` | `1` | List the pinned items in the empty search box |
| `Window.ShowFrequent` | `0` | Then list the frequently used items |
| `Window.FrequentCount` | `5` | How many frequent items to show |
| `Window.ShowRecent` | `0` | Then list the recently opened items |
| `Window.RecentCount` | `5` | How many recent items to show |
| `Window.Placeholder` | `""` | Gray text in the empty search box |
| `Features.Recent.Pinned` | `[]` | The pinned items; change them in the action panel or with **Edit...**, not by hand |

Uncheck all three boxes to show none of them. More: [Settings reference → Window](Configuration#window).
