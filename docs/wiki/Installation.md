**English** · [中文](Installation-zh)

# Installation and upgrades

## System requirements
- Windows 10 or Windows 11 (64-bit)
- Running from source needs [AutoHotkey v2](https://www.autohotkey.com/) 2.0 or later; the released exe doesn't
- No .NET, Electron or other runtime; the program is about 2.5 MB and uses about 30 MB of memory while running

## Installing
ALTRun is portable: there is nothing to install and nothing is written to the registry.

1. Download the latest version from [Releases](https://github.com/zhugecaomao/ALTRun/releases/latest) and unzip it to any folder (for example `D:\Apps\ALTRun`)
   - In mainland China, the [CNB mirror](https://cnb.cool/altrun.ahk/ALTRun/-/releases) (cnb.cool) has the same files and is usually faster
   - Or clone the repository and double-click `ALTRun.ahk` to run it with AutoHotkey v2
2. The ALTRun icon appears in the notification area; press `Alt+Space` to open the search window
3. The first run builds the app index in the background; after a few seconds your Start menu programs can be found

If Windows SmartScreen says "Windows protected your PC" when you first run it, click **More info** → **Run anyway**; if your antivirus complains, see the [FAQ](FAQ#my-antivirus-flags-it).

Put it in a folder you can write to (for example `D:\Apps\ALTRun`): settings and data are saved in the `Data\` folder next to the program, so you can take the whole folder with you. In a folder that needs admin rights to write to (such as `C:\Program Files`), settings and data are saved in `%APPDATA%\ALTRun\` instead, but one-key updates can't replace the program files and you have to download new versions by hand.

### Installing with winget
ALTRun is in the [official winget repository](https://github.com/microsoft/winget-pkgs) (winget comes with Windows 10 / 11). New versions reach winget after Microsoft's review, usually 1–3 days after the release:

```powershell
winget install zhugecaomao.ALTRun
winget upgrade zhugecaomao.ALTRun     # later upgrades (quit ALTRun first)
```

- The program is in `%LOCALAPPDATA%\Microsoft\WinGet\Packages\zhugecaomao.ALTRun_...`; type `altrun` on the command line to start it
- Upgrading and uninstalling only remove the files that came in the zip; settings and data (`Data\`, `Themes\`) are kept. Only `winget uninstall --purge` deletes them as well, or delete the folder above by hand after uninstalling
- winget itself doesn't create a Start menu shortcut: after you start it once with `altrun`, ALTRun adds itself to the Start menu (Preferences → General → "Add to Start menu")
- Before uninstalling, turn off "Launch ALTRun at login", "Add to Start menu" and "Add to Explorer 'Send to' menu" in Preferences → General, otherwise those shortcuts are left behind, see [Uninstalling](#uninstalling)
- The first time it runs, Windows may say it "couldn't verify the publisher" (the program was downloaded from the internet); choose "Run"

### Installing with Scoop
[Scoop](https://scoop.sh/) is a command-line installer for Windows. The ALTRun repository is itself a Scoop bucket, so new versions are there the day they are released:

```powershell
scoop bucket add altrun https://github.com/zhugecaomao/ALTRun
scoop install altrun
```

- After installing, the Start menu has "Scoop Apps → ALTRun"; the program is in `scoop\apps\altrun\current`
- Only Scoop's shortcut stays in the Start menu: when ALTRun is installed with Scoop and Scoop's shortcut is there, ALTRun doesn't add its own "ALTRun" to the Start menu (for both a normal and a `--global` install), and removes the one it added earlier at startup (only the one ALTRun created; a shortcut of the same name you put there yourself is left alone). Preferences → General → "Add to Start menu" is grayed out then, with a note that Scoop already adds it; the setting itself is kept and works again if you install ALTRun another way later
- Upgrading: quit ALTRun first, then run `scoop update altrun`. Settings and data (`Data\`, including `Data\ALTRun.json`) and `Themes\` are kept
- Uninstalling: `scoop uninstall altrun`; your settings stay in `scoop\persist\altrun` and come back when you reinstall. To delete them too, use `scoop uninstall altrun --purge`
- When installed with Scoop, ALTRun never downloads or replaces its own files (so it can't update behind Scoop's back and make Scoop update it again): a new version found by "Check for Updates" is only shown in the search window, and `Enter` copies `scoop update altrun`; a manual check and the `-Update` command line only tell you, they don't install. Don't unzip over it by hand. If you don't want the notice, turn off "Check for updates automatically" in Preferences → General and just use `scoop update`

## Files in the program folder
| File / folder | What it is | On upgrade |
|---|---|---|
| `ALTRun.ahk` or `ALTRun.exe` | The program | Replaced |
| `Lib\` `Src\` | Program code (source version) | Replaced |
| `Resources\` | Data shipped with the program: Simplified / Traditional table, built-in themes, interface languages, icons | Overwritten |
| `Data\ALTRun.json` | All your settings, custom commands and snippets | Kept (format upgraded automatically) |
| Other files in `Data\` | App index, file index, learned ranking, clipboard history, usage statistics | Kept (rebuilt if deleted) |
| `Themes\` | Your own themes | Kept |
| `Scripts\` | Your own [scripts](Scripts) | Kept |

## Start with Windows, Start menu, "Send to"
In Preferences → General:
- **Launch ALTRun at login**: creates a shortcut in the Startup folder. The first start of a new installation (no settings yet) asks "Start ALTRun automatically when you sign in to Windows?" and nothing is written there before you answer Yes; closed without an answer, it stays off and isn't asked again. An upgrade keeps its setting and isn't asked. It is listed in Task Manager → Startup apps; turned off there, the option shows as off in Preferences, and ticking it again turns it on in Task Manager too
- **Add to Start menu**: lets you open ALTRun from the Start menu
- **Add to Explorer 'Send to' menu**: right-click a file in Explorer → Send to → ALTRun adds it as a custom command (one file opens the edit dialog; several are all added at once)

## Upgrading
- One-click upgrade: tray icon → Check for Updates → Install Update
- Installed with winget: `winget upgrade zhugecaomao.ALTRun`
- Installed with Scoop: `scoop update altrun`

Details below.

### One-key updates
ALTRun checks GitHub for new versions in the background (at startup and then every 6 hours) (Preferences → General → "Check for updates automatically"). Like Alfred, it doesn't pop up a window: once a new version is found, the empty search box shows **"Update Available: ALTRun x"** when you open the search window, with the current version and the keys on the line below (typing `update` finds it too):
- `Enter`: **Install Update**. Downloads the new version in the background (ALTRun keeps responding; **Cancel** or `Esc` in the progress window stops it), checks its SHA256 checksum, replaces the program files and restarts automatically. `Data\` (settings and data) and `Themes\` are not touched
  - Where it downloads from: first the [CNB mirror](https://cnb.cool/altrun.ahk/ALTRun/-/releases) (cnb.cool, faster in mainland China; the same release files, uploaded when a version is released), then GitHub. If the mirror fails in any way (no answer within 1 minute, an error, or a file that doesn't match), it downloads from GitHub instead, so it never takes longer than before by more than that minute. The version number and the SHA256 checksum come from GitHub, so a file from the mirror is installed only when it is byte for byte the one on GitHub
  - When GitHub can't be reached at all (since 2026.12.16; e.g. in mainland China): the check reads the version number and the SHA256 checksum from the CNB mirror instead, the update downloads from the mirror alone, and **Release Notes** opens the mirror's page. If neither can be reached, the message says so
- `→`: **Release Notes** (opens this version's notes on GitHub) or **Skip This Version** (you'll be told again when there is a newer one)

After Windows starts, it waits 1 minute (the network may not be up yet) and checks if the last check was more than 1 hour ago, so a version released the day before is found when you start your PC; after that it looks every hour whether 6 hours have passed since the last check. The time of the last check and skipped versions are kept in `Data\Update.json`, so reloading ALTRun after changing settings doesn't check again and again. When there's no network it only writes a log entry and tries again an hour later. The same check also looks for newer versions of the [script library's scripts](Scripts#updates-of-library-scripts) in your Scripts folder.

To check right away: tray menu → "Check for Updates", or search for "Check for ALTRun Updates" (`CheckUpdate`). A manual check always shows the result: you're up to date, or the "ALTRun Update Available" dialog: Install Update / Release Notes / Later. Right after a release GitHub can still answer with the previous version for about a minute; checking again a minute or two later finds it.

To try a fix or a new feature before the next release (for example when asked to in an issue): search `update test` ("Update to the ALTRun Test Build", `UpdateTest`), or run `ALTRun.exe -Update test`. It installs the newest test build (the pre-release [`test-latest`](https://github.com/zhugecaomao/ALTRun/releases/tag/test-latest)) the same way as an update, after asking. When the test build isn't newer than the version you have, it says so and changes nothing (it never goes back to an older version). Installed with winget / Scoop or running the source, it opens the test build's download page instead. The test build is installed only when you ask for it, and the next release is offered as usual.

If anything goes wrong during an update (network, checksum, write permission), the old program is left as it was and you're offered the download page to update by hand. The command line `ALTRun.exe -Update` checks for and installs an update without asking when ALTRun isn't running yet; when it is already running, it asks first, as a check from the tray menu does.

Pinned pictures, a recording and scripts that wait in the background (such as Timer) are programs of their own: they stay as they are during an update, and the update goes on. They keep running from the old program file, so `ALTRun.exe.old` (or `ALTRun.exe.old2`, `.old3`...) stays in the program folder until they are closed. ALTRun deletes it by itself then, at the next start or within an hour.

One-key updates aren't possible in these cases; the item in the search window tells you what to do instead:
- Installed with winget / Scoop: `Enter` copies the upgrade command (`winget upgrade zhugecaomao.ALTRun` / `scoop update altrun`); quit ALTRun and run it in a terminal
- Running the source `ALTRun.ahk`: update with `git pull`, or press `Enter` to open the download page
- The program is in a folder you can't write to: `Enter` opens the download page

### Updating by hand
Quit ALTRun and close pinned pictures and scripts that still run (Windows doesn't let a running program be replaced). Then copy the new version over the program folder; your settings and data are not affected. If the settings file format has changed, ALTRun upgrades it at startup and backs up the original first.

### Upgrading from 2.x (v2026.08.12 and earlier) to 3.0
1. Tray icon → quit the old version
2. Unzip the new version into your existing ALTRun folder, replacing `ALTRun.exe`
3. Run `ALTRun.exe`

On the first run, the old `ALTRun.ini` is imported automatically (settings, custom commands, hotkeys) and saved as the new `Data\ALTRun.json`. `ALTRun.ini` is left unchanged: to go back to the old version, put the old `ALTRun.exe` back. The Startup, Start menu and "Send to" shortcuts keep pointing to the same `ALTRun.exe`, so nothing needs to be set up again.

- **Kept**: the hotkey, start with Windows and other general settings; user commands (File / Dir / CMD / URL → custom commands, Clip → snippets); index folders, file types and depth; the structural calculation switch; Quick Switch; date stamp (Ctrl+D); conditional hotkeys
- **No longer kept**: the built-in command list (replaced by [system commands](System-Commands#system-commands)), the old index (rebuilt), run history, usage statistics, old list appearance options

The old `Res\` folder has been renamed to `Resources\`; at startup, any files you put in `Res\` yourself are moved over automatically.

## Uninstalling
1. In Preferences → General, turn off "Launch ALTRun at login", "Add to Start menu" and "Add to Explorer 'Send to' menu" (or delete those shortcuts by hand); if you ticked Preferences → Hotkeys → "Also in windows running as administrator", untick it too so its scheduled task is removed
2. If you used [Delayed Start](Delayed-Start) (Preferences → Delayed Start up to 2026.11.16.23, now a script), delete its entries in the script's window: its tasks in Task Scheduler (folder `\ALTRun\<user name>`) are deleted and, for each program whose own start was turned off, you are asked whether to let it start by itself again. Otherwise the tasks stay and keep starting those programs (by hand: delete the `ALTRun` folder in Task Scheduler and turn the programs on again in Task Manager → Startup apps)
3. Tray menu → Quit
4. Delete the program folder
5. To remove everything, also delete `%LOCALAPPDATA%\ALTRun` (clipboard history, icon cache; and `%APPDATA%\ALTRun` if the settings were stored there because the program folder was not writable), `%Temp%\ALTRun.log` (the debug log, only there if you turned it on) and `%Temp%\ALTRun\` (Folder Sync logs). If you moved the data folder (Preferences → Advanced → Data), delete that folder too. Where every file lives: [Data files](Data-Files)
