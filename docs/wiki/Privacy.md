**English** · [中文](Privacy-zh)

# Privacy and network access

ALTRun collects and uploads nothing: no statistics, telemetry or ads. Searches, clipboard history and learned ranking are processed and stored only on your PC.

## When ALTRun goes online
ALTRun itself only goes online to check for updates and install one you choose, to download exchange rates when currency conversion is turned on (off by default), to download the icon of a web search or a web address custom command when you click "Download Site Icon", and to find a website's search address when you click "Find URL..." while editing a web search. When each happens, where to, and how to turn it off: [Security policy → Network connections](https://github.com/zhugecaomao/ALTRun/blob/main/SECURITY.md#network-connections) (the one list, kept with the privacy policy).

| What | Where to | When | Turn it off |
|---|---|---|---|
| Check for updates | api.github.com; cnb.cool (the CNB mirror) only when GitHub can't be reached | 1 minute after start (if the last check is over an hour old), then every 6 hours, or when you check | Preferences → General → "Check for updates automatically" |
| Download an update | cnb.cool (the CNB mirror), api.github.com, github.com | Only after you choose to install one | Don't install from ALTRun |
| Exchange rates | api.frankfurter.dev | Only with currency conversion on (off by default), when the rates are over 12 hours old | Preferences → Calculator → "Currency conversion" |
| The icon of a web search or a custom command | That web search's site, or the custom command's web address | Only when you click "Download Site Icon" | Don't click it |
| A web search's address | The website you type | Only when you click "Find URL..." | Don't click it |

Each is a plain HTTPS request that sends no personal data (like any web request, it shows your IP address to the server).

Apart from that, web searches, bookmarks, web address commands and help links are handed to your browser (the default one, or the one in Preferences → General → Browser); ALTRun itself does not contact those sites. Talking to Everything and Total Commander happens locally (Windows messages), not over the network.

**Scripts** you put in the `Scripts\` folder run with your rights and can go online themselves; scripts in the [script library](https://zhugecaomao.github.io/ALTRun/#scripts) that do say so in `@altrun.network` (shown in Preferences → Scripts when you select one), see [Scripts](Scripts#script-library).

## What is stored on your PC
Everything lives in the Data folder and a few local folders; what each file is, whether it can be deleted and how to back it up is in [Data files](Data-Files). Points related to privacy:
- **Clipboard history**: content that password managers and other programs mark as "do not record" (`ExcludeClipboardContentFromMonitorProcessing`, `CanIncludeInClipboardHistory = 0`) is never recorded, and neither is content copied in the programs listed under Preferences → Clipboard → Opening and recording → "Never record from" (a few password managers by default). To leave no history on disk, set `Features.Clipboard.Persist` to 0: the history stays in memory and is gone when ALTRun quits; or set Preferences → Clipboard → Keeping and saving → "Save in" to keep everything on this PC only, so it doesn't follow a Data folder in a sync folder. "Delete after" on the same tab deletes items you haven't used for some days ([more](Clipboard#delete-items-after-some-days)). See [Clipboard history](Clipboard)
- **Browser history** (`h words`): read from the browsers' own files on this PC only when you type the keyword; ALTRun keeps no copy of it. Turn it off in Preferences → Features → "Browser history". See [Browser history](Bookmarks#browser-history)
- **Folders left in the file manager** (`FolderHistory.json`): only with Preferences → File Search → "Include folders left in Total Commander" ticked (off by default): the paths of the last 30 folders left in Total Commander and when; untick it to stop, delete the file to clear it. See [File search](File-Search#folders-left-in-the-file-manager)
- **Usage statistics** (`Usage.json`): only how many times each feature (and each system command) was used per day; never what you typed or opened
- **Learned ranking** (`Knowledge.json`): "what was typed → which item was picked", used to put frequent picks first; only the 3000 items picked most recently are kept; Preferences → Advanced → "Reset Learned Ranking" clears it
- **Snippet expansion** never triggers in Windows password boxes, and Preferences → Snippets → "[Don't expand in](Snippets#dont-expand-in)" can exclude Remote Desktop, password managers and so on
- **Debug log** is off by default; Preferences → Advanced → "Write a debug log" writes `%Temp%\ALTRun.log` for troubleshooting, with timings of startup and background tasks and error messages (never what you type in the search box). Look it over before attaching it to an issue, see [How do I send a debug log?](FAQ#how-do-i-send-a-debug-log). The last warnings and errors are also kept in memory (never written to disk while the log is off) so that "Report a Problem..." can show them; they are gone when ALTRun quits

## Permissions
ALTRun runs with normal user rights: no administrator rights, no system-wide registry entries, no background service. The one exception: ticking Preferences → Keyboard → "Also in windows running as administrator" or Preferences → Quick Switch → "Dialogs of programs running as administrator" creates a scheduled task that runs a small helper as administrator, which only switches Caps Lock and jumps dialogs to folders (one UAC confirmation when it is created and one when it is removed), see [Caps Lock switches the input method](Hotkeys#caps-lock-switches-the-input-method) and [Quick Switch](Quick-Switch#programs-running-as-administrator).

## Removing everything
See [Uninstalling](Installation#uninstalling).

For more on security (reporting security issues, verifying release files) see the [security policy](https://github.com/zhugecaomao/ALTRun/blob/main/SECURITY.md).
