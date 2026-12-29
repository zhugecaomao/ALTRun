**English** · [中文](Data-Files-zh)

# Data files

## Where the data folder is
| Situation | Location |
|---|---|
| Default (the program folder is writable, portable) | `Data\` in the program folder |
| The program folder isn't writable (for example under `C:\Program Files`) | `%APPDATA%\ALTRun\Data\` |
| You picked another folder in Preferences → Advanced → Data → Change Location | That folder (the `ALTRun.json` in the default location only keeps a `DataLocation` entry pointing there; it can have environment variables, for example `%OneDrive%\ALTRun\Data-%COMPUTERNAME%` for a folder per PC), see [Using the same settings on several PCs](FAQ#using-the-same-settings-on-several-pcs) |

Preferences → Advanced → Data → "Open Data Folder" opens it.

![Preferences → Advanced](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-advanced.png)

## Files in the Data folder
| File | Contents | If you delete it |
|---|---|---|
| `ALTRun.json` | All settings, custom commands, snippets, hotkeys and web searches, see [Settings reference](Configuration) | Settings go back to defaults and your commands and snippets are gone (**this is the file to back up**) |
| `ALTRun.json.bak` | The settings as they were before the last save. When `ALTRun.json` can't be read (a format error, or damaged by a power cut), ALTRun offers to start with this backup instead of the defaults | No effect |
| `ALTRun.reset.backup.json` | Backup taken by Preferences → Advanced → "Restore Defaults" | No effect |
| `ALTRun.v<version>.backup.json` | Backup taken before the settings format was upgraded; `<version>` is the settings version before the upgrade (for example `ALTRun.v5.backup.json` when upgrading from 5 to 6) | No effect; use it to go back to an older version |
| `ALTRun.json.bad` | When the settings file has a format error, the original is kept under this name (and ALTRun offers `ALTRun.json.bak`); fix it and rename it back to `ALTRun.json`. A file that can't be opened at all (another program is using it, or a cloud file is offline) is not renamed: ALTRun tries for a couple of seconds, then asks whether to try again or quit, and changes nothing | No effect |
| `<file>.<number>.<number>.tmp` (e.g. `Knowledge.json.31784.22.tmp`) | A temporary file ALTRun writes before it replaces the real one, normally there for a moment only. One stays behind when ALTRun is killed while saving, or when a sync program or antivirus holds it. The real file isn't damaged. With the data folder in OneDrive they are in `%LOCALAPPDATA%\ALTRun\Temp\` instead (when it is on the same drive), so OneDrive never sees them | Nothing. ALTRun deletes those a day old or more itself, shortly after it starts |
| `AppIndex.json` | App index | Rescanned at startup |
| `FileIndex.bin` | Built-in file index (used without Everything) | Rescanned in the background |
| `Knowledge.json` | Learned ranking, search history, recent items (pinned items are in `ALTRun.json`), where the Everything last seen running is (for [Ctrl+F](File-Search#finding-everything)). When it can't be opened at startup (another program is using it) it is left alone and read again soon, and what was learned meanwhile is added; one with a format error is kept as `Knowledge.json.bad` | Ranking has to be learned again, recent items are cleared, a portable Everything has to run once again |
| `CalcHistory.json` | Calculation history (only with Preferences → Calculator → "Remember calculations" on), at most 50 | History is cleared |
| `Knowledge.v1.backup.json` | `Knowledge.json` before it was converted to the format of settings version 7 (custom commands, snippets and sync tasks by their `Id`) | No effect; use it with `ALTRun.v6.backup.json` to go back to an older version, see [FAQ](FAQ#how-do-i-go-back-to-an-older-version) |
| `Usage.json` | Usage statistics (how often each feature was used each day). Handled like `Knowledge.json` when it can't be opened or is damaged | Statistics start from zero |
| `ScreenshotState.json` | [Screenshots](Screenshots): what was used last: the drawing color, width, mosaic size and fill, and the area. Written by the screenshot program itself; the settings are in `ALTRun.json` | They start from the defaults |
| `FolderHistory.json` | [Folders left in the file manager](File-Search#folders-left-in-the-file-manager), only while that check box is on (at most 30) | `recent` lists none of them until new ones are left |
| `ClipboardHistory.json` | Clipboard history (text; only here when Preferences → Clipboard → Keeping and saving → "Save in" isn't "Everything on this PC only"). When it can't be opened at startup it is left alone and read again before anything is saved; one with a format error is kept as `ClipboardHistory.json.bad` | History is cleared |
| `Clipboard\` | Images, very long items and formatting (`.fmt`) of the clipboard history (only here when "Save in" is "ALTRun Data folder") | Those items no longer show in the history |
| `Currency.json` | Exchange rates for currency conversion (only once it is turned on) | Downloaded again at the next start |
| `Update.json` | Time of the last update check, skipped versions (of ALTRun and of library scripts) | Checked again at the next start |
| `Icons\` | Web search icons saved by "Download Site Icon" | Those engines use the default icon |

When the clipboard history or `Knowledge.json` can't be saved (the disk is full, the folder is read-only, another program keeps the file open), ALTRun tries again every 30 seconds. After a minute a notification says which one it is, once; from then on it is tried every 5 minutes. What is new meanwhile is still there and works, but only in memory: it is lost if ALTRun quits before a save works. Free some space, or check that the folder can be written to, and the next try saves everything.

Apart from `ALTRun.json`, every file is created at runtime and simply rebuilt if deleted.

## Files outside the Data folder
| Location | Contents |
|---|---|
| `%LOCALAPPDATA%\ALTRun\IconCache\` | Icon cache (`Icons-<size>.bin`) so icons show at once after a restart; one per PC, rebuilt automatically if deleted |
| `%LOCALAPPDATA%\ALTRun\ClipboardHistory.json`, `%LOCALAPPDATA%\ALTRun\Clipboard\` | Clipboard history, with its images, very long items and formatting in `Clipboard\` (kept here by default so it doesn't follow a sync folder or USB stick); with "Images and long items on this PC only", only `Clipboard\` is here |
| `%LOCALAPPDATA%\ALTRun\HiddenWindows.json` | The windows [hidden with ALTRun](Window-Switching#hiding-windows), so they can be shown again if ALTRun is ended by force; only there while windows are hidden. Holds window and process numbers, no titles. Don't delete it while windows are hidden |
| `Themes\` in the program folder (`%APPDATA%\ALTRun\Themes\` if it isn't writable) | Your own themes, see [Themes](Themes#custom-themes) |
| `Scripts\` in the program folder (`%APPDATA%\ALTRun\Scripts\` if it isn't writable) | Your own scripts, see [Scripts](Scripts) |
| `%Temp%\ALTRun.log` | Debug log, written only with Preferences → Advanced → "Write a debug log" on; an unexpected error (with where it happened) is written even when it is off |
| `%Temp%\ALTRun\SyncLogs\` | [Folder Sync](Sync-Tasks) logs (`<task>_<date>.log`) of the tasks without a log file of their own; those older than 30 days are deleted when a task runs |

For the startup, Start menu and "Send to" shortcuts, the administrator helper's scheduled task and the [Delayed Start](Delayed-Start) tasks, see [Uninstalling](Installation#uninstalling).

## Backups and moving to another PC
- **One file is enough**: `ALTRun.json` holds every setting, custom command and snippet. To take the learned ranking along too, back up the whole Data folder (the clipboard history is on this PC by default, see above)
- **New PC**: copy the whole program folder (including `Data\`); use [path variables](Custom-Commands#variables-in-paths) in paths so they still work with a different user name
- **Syncing several PCs**: move the data folder into a sync folder, see [Using the same settings on several PCs](FAQ#using-the-same-settings-on-several-pcs). Don't change settings on two PCs with ALTRun open at the same time, or the sync service may create conflict copies
- **Snippets, custom commands or web searches only**: More ▾ → Export to CSV on their page in Preferences saves them as CSV, see [Snippets](Snippets#importing-and-exporting), [Custom commands](Custom-Commands#importing-and-exporting), [Web search](Web-Search#importing-and-exporting)
