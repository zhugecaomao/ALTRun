<h1 align="center"><img width="48" alt="ALTRun" src="docs/images/logo.png" /> ALTRun</h1>

<p align="center"><b>English</b> | <a href="README.zh-CN.md">简体中文</a></p>

<p align="center">
  <b>A lightweight, open-source launcher for Windows, modeled on <a href="https://www.alfredapp.com/">Alfred</a> for macOS</b><br>
  Press <code>Alt+Space</code>, type a few letters, press <code>Enter</code>: apps, files, web search, calculations, clipboard and system commands, all from one window
</p>

<p align="center">
  <a href="https://github.com/zhugecaomao/ALTRun/releases/latest"><img alt="Release" src="https://zhugecaomao.github.io/ALTRun/badges/release.svg"></a>
  <a href="https://github.com/zhugecaomao/ALTRun/releases"><img alt="Downloads" src="https://zhugecaomao.github.io/ALTRun/badges/downloads.svg"></a>
  <a href="https://github.com/zhugecaomao/ALTRun/actions/workflows/tests.yml"><img alt="Tests" src="https://github.com/zhugecaomao/ALTRun/actions/workflows/tests.yml/badge.svg?branch=main"></a>
  <a href="https://www.autohotkey.com/"><img alt="AutoHotkey v2" src="docs/images/badges/autohotkey.svg"></a>
  <img alt="Windows" src="docs/images/badges/platform.svg">
  <a href="LICENSE"><img alt="License: GPL-3.0" src="docs/images/badges/license.svg"></a>
</p>

<p align="center">
  <a href="https://zhugecaomao.github.io/ALTRun/">Website</a> ·
  <a href="#why-altrun">Why ALTRun</a> ·
  <a href="#highlights">Highlights</a> ·
  <a href="#getting-started">Getting started</a> ·
  <a href="https://github.com/zhugecaomao/ALTRun/wiki/Home">Documentation (Wiki)</a> ·
  <a href="CHANGELOG.md">Changelog</a>
</p>

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/images/screenshots/demo-dark.png">
    <img src="docs/images/screenshots/demo.png" width="700" alt="ALTRun: type to search, open the action panel, convert units and search files">
  </picture>
</p>


## Why ALTRun
- **Tiny**: about 2.5 MB and about 30 MB of memory while running, one `ALTRun.exe` and a few resource files; no .NET, Electron or other runtime to install.
- **Fast**: results appear as you type; with [Everything](https://www.voidtools.com/) running, file searches cover all disks in milliseconds.
- **Smart**: learns which result you pick for what you type; matches word initials (`vsc` → Visual Studio Code) and pinyin initials (`wx` → 微信).
- **Keyboard-first**: `→` for actions, `F3` to edit in place, `Ctrl+1`–`Ctrl+9` to open a result, `?` for every shortcut.
- **Portable and private**: no installer, registry entries, admin rights or background service; your data stays on your PC, with no telemetry.
- **Always up to date**: a new version shows up in the search window and installs with `Enter`, checked against its SHA256 and keeping your settings; winget and Scoop work too.
- **Free and open source**: GPL-3.0, with more than 10,000 automated tests run on Windows for every change.


## Highlights
<table>
<tr>
<td width="50%" align="center"><b>Search everything</b>: apps, files, custom commands, windows and system commands in one box, as you type (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Usage">more</a>)</td>
<td width="50%" align="center"><b>Action panel</b>: press <code>→</code> to run as administrator, open the containing folder, copy the path, open a terminal there... (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Usage#action-panel">more</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/highlights/search.png" alt="Search window"></td>
<td width="50%"><img src="docs/images/highlights/actions.png" alt="Action panel"></td>
</tr>
<tr>
<td width="50%" align="center"><b>Quick Switch</b>: jump any Open / Save dialog, in AutoCAD, WPS Office, GIMP, PDF-XChange Editor and Blender too, to a folder open in File Explorer, Total Commander, Directory Opus, XYplorer, Arke or ZSDesk (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Quick-Switch">more</a>)</td>
<td width="50%" align="center"><b>Actions on selected content</b>: select text, files or a URL in any program and press <code>Ctrl+Alt+\</code>; the commands you set for that kind of content come first (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Content-Types">more</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/highlights/quickswitch.png" alt="Quick Switch: Ctrl+G and the folder panel jump the dialog to an open folder"></td>
<td width="50%"><img src="docs/images/highlights/actions-file-type.png" alt="Your own commands first for a Markdown file"></td>
</tr>
<tr>
<td width="50%" align="center"><b>Screenshots</b>: <code>PrintScreen</code> takes an area, a window or the whole screen; add arrows, text, a mosaic or a spotlight, then copy, save or pin it in front (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Screenshots">more</a>)</td>
<td width="50%" align="center"><b>Long screenshots and recording</b>: scroll a whole page into one picture, record as MP4 or GIF, or read the text in a picture, all offline (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Screenshots#long-screenshots">more</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/highlights/screenshot-marks.png" alt="A screenshot with a highlight, a mosaic, a frame, a text and an arrow, and its toolbar"></td>
<td width="50%"><img src="docs/images/highlights/screenshot-recording.png" alt="Recording an area: its frame, and the bar with the time and Stop"></td>
</tr>
<tr>
<td width="50%" align="center"><b>Clipboard history</b>: <code>Ctrl+Alt+C</code> brings back copied text (with its formatting), files and images; filter and paste (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Clipboard">more</a>)</td>
<td width="50%" align="center"><b>Snippets</b>: type <code>;thx</code> in any program to expand a reply, a signature or an address (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Snippets">more</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/highlights/clipboard.png" alt="Clipboard history: Ctrl+Alt+C, filter, Enter pastes"></td>
<td width="50%"><img src="docs/images/highlights/snippets.png" alt="Snippets: ;thx expands into an email reply"></td>
</tr>
<tr>
<td width="50%" align="center"><b>File search</b>: <code>Space</code> + a name searches every disk with Everything running, or the built-in index otherwise (<a href="https://github.com/zhugecaomao/ALTRun/wiki/File-Search">more</a>)</td>
<td width="50%" align="center"><b>Search by type</b>: <code>doc report</code> finds only documents; <code>pic</code>, <code>video</code>, <code>zip</code>, <code>exe</code>, <code>cad</code>... and your own types (<a href="https://github.com/zhugecaomao/ALTRun/wiki/File-Search#file-types-and-their-extensions">more</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/highlights/files.png" alt="File search"></td>
<td width="50%"><img src="docs/images/highlights/filetype.png" alt="Search by type: doc report finds only documents"></td>
</tr>
<tr>
<td width="50%" align="center"><b>Browse folders</b>: type a path; <code>Tab</code> goes in, <code>Backspace</code> goes up (<a href="https://github.com/zhugecaomao/ALTRun/wiki/File-Search#browsing-folders">more</a>)</td>
<td width="50%" align="center"><b>Pinyin initials</b>: <code>jsb</code> finds 记事本 (Notepad), and file names work too (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Usage#how-matching-works">more</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/highlights/browse.png" alt="Browse folders: type a path, Tab, filter, Backspace"></td>
<td width="50%"><img src="docs/images/highlights/pinyin.png" alt="Pinyin initials"></td>
</tr>
<tr>
<td width="50%" align="center"><b>Window switching</b>: <code>w</code> + a title or program name switches to an open window (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Window-Switching">more</a>)</td>
<td width="50%" align="center"><b>Menu search</b>: <code>m</code> + part of a command's name runs a menu command of the program you came from, such as Notepad or Total Commander (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Menu-Search">more</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/highlights/windows.png" alt="Window switching"></td>
<td width="50%"><img src="docs/images/highlights/menu-search.png" alt="Menu search: m and part of a command's name runs it in Notepad"></td>
</tr>
<tr>
<td width="50%" align="center"><b>Calculator</b>: <code>12*(3+4)</code>, <code>10 km in mi</code>, <code>255 in hex</code>, <code>today + 30 days</code>, <code>100 usd to sgd</code>, as you type (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Calculator">more</a>)</td>
<td width="50%" align="center"><b>Web search</b>: <code>g keywords</code>, <code>bd keywords</code> or your own engines; one keyword can open several sites (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Web-Search">more</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/highlights/calculator.png" alt="Calculator: arithmetic and unit conversion as you type"></td>
<td width="50%"><img src="docs/images/highlights/websearch.png" alt="Web search"></td>
</tr>
<tr>
<td width="50%" align="center"><b>Scripts</b>: <code>.ahk</code>, <code>.ps1</code> and <code>.py</code> scripts become commands, and can show live results while you type (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Scripts#live-results">more</a>)</td>
<td width="50%" align="center"><b>Themes</b>: 22 built-in themes in three densities, optionally following the Windows light / dark mode; make your own with the <a href="https://zhugecaomao.github.io/ALTRun/theme.html">online theme builder</a> (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Themes">more</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/highlights/script-filter.png" alt="Live results of a script"></td>
<td width="50%"><img src="docs/images/highlights/appearance.png" alt="Themes"></td>
</tr>
</table>

The screenshots are made automatically by [Tests/Screenshots](Tests/Screenshots/TakeScreenshots.ahk) on a Windows runner in GitHub Actions.


## More features
- **Search**: browser bookmarks and history, recent files, pinned, frequent and recent items, system commands and 40+ Windows Settings pages, a terminal (`>ipconfig`), large type
- **Customize**: custom commands with arguments, environment variables for paths, content types, custom hotkeys, Send to ALTRun from Explorer, a [script library](https://zhugecaomao.github.io/ALTRun/#scripts)
- **Tools**: date stamp while renaming (`Ctrl+D`), folder sync with robocopy, delayed start, Caps Lock to switch the input method, PT Tools for structural engineers
- **Interface**: English, Simplified Chinese, Traditional Chinese and Japanese

Every feature, with screenshots: [Features](https://github.com/zhugecaomao/ALTRun/wiki/Features).


## Getting started
1. [Download the latest release](https://github.com/zhugecaomao/ALTRun/releases/latest), unzip it to any folder and run `ALTRun.exe` (no installation or AutoHotkey needed; in mainland China the [CNB mirror](https://cnb.cool/altrun.ahk/ALTRun/-/releases) is usually faster). Or install it with a package manager:
   ```powershell
   winget install zhugecaomao.ALTRun
   # or
   scoop bucket add altrun https://github.com/zhugecaomao/ALTRun
   scoop install altrun
   ```
2. Press `Alt+Space` (or `Alt+R`), type a few letters and press `Enter`.
3. Type `?` for every search syntax and shortcut; press `Ctrl+,` for Preferences.

If Windows SmartScreen blocks it, choose **More info** → **Run anyway**; for antivirus warnings, see the [FAQ](https://github.com/zhugecaomao/ALTRun/wiki/FAQ#my-antivirus-flags-it). Upgrading, running from source with AutoHotkey v2 and uninstalling: [Installation and upgrades](https://github.com/zhugecaomao/ALTRun/wiki/Installation).

| To do this | Type |
|---|---|
| Open a program | `word` → `Enter` |
| Find a file or folder | `Space`, then `report` |
| Calculate | `12*(3+4)`; `Enter` copies the result |
| Search the web | `g keywords` |
| Paste from the clipboard history | `Ctrl+Alt+C` |
| Run a command in a terminal | `>ipconfig /all` |
| See what you can do with a result | `→` or right-click |
| Edit the selected command | `F3` |

Every shortcut: [Search and shortcuts](https://github.com/zhugecaomao/ALTRun/wiki/Usage#shortcuts).


## Documentation
The [Wiki](https://github.com/zhugecaomao/ALTRun/wiki/Home) covers every feature in detail, with examples. Good places to start:
[Features](https://github.com/zhugecaomao/ALTRun/wiki/Features) ·
[Getting started](https://github.com/zhugecaomao/ALTRun/wiki/Getting-Started) ·
[Search and shortcuts](https://github.com/zhugecaomao/ALTRun/wiki/Usage) ·
[Custom commands](https://github.com/zhugecaomao/ALTRun/wiki/Custom-Commands) ·
[Snippets](https://github.com/zhugecaomao/ALTRun/wiki/Snippets) ·
[Quick Switch](https://github.com/zhugecaomao/ALTRun/wiki/Quick-Switch) ·
[Scripts](https://github.com/zhugecaomao/ALTRun/wiki/Scripts) ·
[Settings reference](https://github.com/zhugecaomao/ALTRun/wiki/Configuration) ·
[FAQ](https://github.com/zhugecaomao/ALTRun/wiki/FAQ)


## Feedback and contributing
- [Report a bug](https://github.com/zhugecaomao/ALTRun/issues/new?template=bug_report.yml) (with your Windows version and the steps to reproduce), [suggest a feature](https://github.com/zhugecaomao/ALTRun/issues/new?template=feature_request.yml) or [start a discussion](https://github.com/zhugecaomao/ALTRun/issues/new?template=discussion.yml), in English or Chinese
- QQ group (in Chinese): **48931434** (ALTRun AHK 交流), for usage tips, configurations and AutoHotkey scripts. Please still report problems and ideas on GitHub above, so that they don't get lost and others can find them
- Code: read [CONTRIBUTING.md](CONTRIBUTING.md) first; the [Development guide](https://github.com/zhugecaomao/ALTRun/wiki/Development) covers the project structure, the tests and adding a search feature
- Scripts: contribute one to the [script library](docs/scripts/README.md#contributing-a-script--投稿脚本) with a pull request

If ALTRun is useful to you, a star ⭐ is much appreciated.


## Code signing policy
Free code signing provided by [SignPath.io](https://about.signpath.io/), certificate by [SignPath Foundation](https://signpath.org/).

- Only `ALTRun.exe` built from this repository's source by the [Release workflow](.github/workflows/release.yml) is signed.
- Committers and reviewers: [zhugecaomao](https://github.com/zhugecaomao)
- Approvers: [zhugecaomao](https://github.com/zhugecaomao)
- Privacy policy: [SECURITY.md](SECURITY.md#privacy-policy)


## License and credits
ALTRun is open source under the [GPL-3.0](LICENSE) license © zhugecaomao

Thanks to these projects:
- [ALTRun](https://github.com/etworker/ALTRun) (etworker, Delphi): the name and the original design
- [RunZ](https://github.com/goreliu/runz) (goreliu, AutoHotkey): the idea of writing a launcher in AutoHotkey
- [Alfred](https://www.alfredapp.com/): the interaction model
- [Listary](https://www.listary.com/): its Quick Switch is the model for ALTRun's
- [pypinyin](https://github.com/mozillazg/python-pinyin) (Copyright (c) 2016 mozillazg, 闲耘; [MIT](https://github.com/mozillazg/python-pinyin/blob/master/LICENSE.txt)): pinyin initials of rare and Traditional characters, and every reading of each character for full pinyin (Resources\PinyinReadings.txt)
- [OpenCC](https://github.com/BYVoid/OpenCC) (BYVoid; [Apache License 2.0](https://github.com/BYVoid/OpenCC/blob/master/LICENSE)): part of the Traditional and Simplified character table (Resources\Kanji.txt)
