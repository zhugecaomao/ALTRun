# Security Policy

[English](#security-policy) · [中文](#安全策略)

## Supported versions

| Version | Supported |
|---|---|
| [Latest release](https://github.com/zhugecaomao/ALTRun/releases/latest) | ✅ |
| Older releases | ❌ Please update to the latest release |

Security fixes are released as a new version. ALTRun checks for new versions in the background and installs them with one key press.

## Reporting a vulnerability

Please **do not open a public issue** for security problems. Report them privately through GitHub:
**[Report a vulnerability](https://github.com/zhugecaomao/ALTRun/security/advisories/new)**

Please include, if possible:
- the ALTRun version and Windows version
- steps to reproduce, or a proof of concept
- the impact you expect (for example: another program can make ALTRun run commands, clipboard history can be read by other users)

What to expect: ALTRun is a free project maintained by one person in their spare time, so there are no guaranteed response times. Security reports are handled before other work:
- you will get a reply as soon as possible, usually within a few weeks
- confirmed issues are fixed in the next release, with priority given to serious ones
- **Coordinated disclosure**: please keep the details private until a fixed version is available; a security advisory is then published, and reporters are credited in the advisory and the release notes unless they prefer to stay anonymous

### Scope

In scope:
- the source code in this repository and the release packages on [GitHub Releases](https://github.com/zhugecaomao/ALTRun/releases)
- the update mechanism (update check, download, SHA256 verification, file replacement)
- the Scoop and winget manifests and the project website in this repository

Out of scope:
- attacks that need administrator rights or an already compromised account on the same computer
- third-party software that ALTRun works with, such as Everything, Total Commander or AutoHotkey itself (please report to their authors)
- custom commands, snippets and scripts that a user adds and that behave as written

## Security measures

- **Builds**: every release is built from the public source code by [GitHub Actions](.github/workflows/release.yml); no binaries are built on personal computers. Each change runs more than 12,000 automated checks on Windows, and the repository is scanned by CodeQL.
- **Updates**: one-click updates download only from this repository's GitHub Releases or its CNB mirror (cnb.cool, the same files, uploaded by the Release workflow) over HTTPS (download and release page addresses outside the repository are ignored; the mirror's address is fixed in the program), verify the SHA256 checksum published by GitHub before replacing any file (a file from the mirror that doesn't match is thrown away and GitHub's is downloaded instead), and restore the previous version if any step fails. When GitHub can't be reached at all, the version and the SHA256 come from a small file next to the zip on the CNB mirror (`release.json`, written by the Release workflow and not signed: the mirror is then trusted as GitHub is; its addresses are still fixed in the program). Script library updates download only this repository's files (raw.githubusercontent.com, or its CNB mirror cnb.cool), check the SHA256 in the website's list, keep the old copy as `.bak`, and never replace a script you changed.
- **Code signing**: see the [code signing policy](README.md#code-signing-policy).
- **Least privilege**: ALTRun runs as a normal user. It needs no administrator rights and installs no services or drivers. The one exception is optional: "Also in windows running as administrator" for Caps Lock (Preferences → Keyboard) or "Dialogs of programs running as administrator" (Preferences → Quick Switch) creates a scheduled task with highest privileges that starts ALTRun as a small helper. The helper only switches Caps Lock and jumps a dialog to a folder; since any program can send it a request, it checks each one itself (the dialog in front, a standard Open / Save or Browse for Folder dialog of a program running as administrator, a folder that exists). Keep ALTRun in a folder only administrators can change (for example `C:\Program Files`) before turning it on, otherwise a program with normal rights could replace ALTRun and get administrator rights through that task; ALTRun warns when its folder can be changed.
- **Clipboard**: content marked by password managers and other programs as private (`ExcludeClipboardContentFromMonitorProcessing`, `CanIncludeInClipboardHistory = 0`) is never recorded; content copied from KeePass, KeePassXC, 1Password and Bitwarden is ignored by default.

## Privacy policy

ALTRun runs entirely on your computer. **It collects no personal data and has no telemetry, analytics, crash reporting, advertising or user accounts.** This program will not transfer any information to other networked systems unless specifically requested by the user or the person installing or operating it.

### Network connections

ALTRun itself connects to the internet only in these cases:

| Purpose | Destination | When | How to turn it off |
|---|---|---|---|
| Check for updates (reads the latest release's version number) | api.github.com; cnb.cool (the CNB mirror's `release.json`) only when GitHub can't be reached | 1 minute after startup if the last check is over an hour old, then every 6 hours while running, or when you check manually | Preferences → General → "Check for updates automatically" (`General.CheckForUpdates`) |
| Download an update (the release's zip, checked against GitHub's SHA256, or the mirror's when GitHub can't be reached, before anything is replaced) | cnb.cool (the CNB mirror of the release), then api.github.com, then github.com (GitHub Releases), each when the one before fails | Only after you choose to install an update | Do not install updates from ALTRun |
| Check for newer library scripts (reads the script library's list of versions, `scripts.json`) | zhugecaomao.github.io | With the update check above, only when the Scripts extension is on and its folder has a script from the script library | Preferences → General → "Check for updates automatically", or Preferences → Scripts |
| Download a script update (checked against the SHA256 in that list; the old copy is kept as `.bak`) | raw.githubusercontent.com (this repository), then cnb.cool (its CNB mirror) if that fails | Only after you choose to update a script | Do not update scripts from ALTRun |
| Exchange rates (reference rates of the ECB and other central banks, saved in `Data\Currency.json`) | api.frankfurter.dev | Only when currency conversion is on (off by default): 1.5 minutes after startup and hourly after, when the last download is over 12 hours old | Preferences → Calculator → "Currency conversion" (`Features.Calculator.Currency`) |
| Web search or custom command icon (saved in `Data\Icons`) | The website in that web search's URL, or in the custom command's web address | Only when you click "Download Site Icon" in the icon button's menu while editing a web search or a custom command | Do not click it |
| A web search's address (reads the home page and the OpenSearch description it names) | The website you type after clicking "Find URL..." | Only when you click "Find URL..." beside the URL while editing a web search and press OK | Do not click it |

These are plain HTTPS requests that send no personal data; like any web request they reveal your IP address to the server. Web searches, release notes and links that you open from ALTRun are opened in your web browser and are subject to the privacy policy of those websites. The Everything integration uses local inter-process communication, not the network.

### Data stored on your computer

All data stays on your computer, in the `Data` folder next to `ALTRun.exe` (or `%APPDATA%\ALTRun\Data` when the program folder is not writable, or a folder you choose in Preferences → Advanced); the clipboard history is kept in `%LOCALAPPDATA%\ALTRun` by default. If you choose a folder that is synchronized by a cloud service such as OneDrive, that service's privacy policy applies to the synchronized files.

| Data | File | Notes |
|---|---|---|
| Settings, custom commands, snippets, pinned items | `ALTRun.json` | The previous version is kept as `ALTRun.json.bak` |
| Learned ranking, search history, recent items | `Knowledge.json` | Reset in Preferences → Advanced |
| Usage statistics | `Usage.json` | Counts per feature only; no typed text or opened items |
| Calculation history (off by default) | `CalcHistory.json` | Clear in Preferences → Calculator |
| Clipboard history | `%LOCALAPPDATA%\ALTRun\ClipboardHistory.json`; images and very long entries in `%LOCALAPPDATA%\ALTRun\Clipboard` | Stays on this computer by default even when the `Data` folder is synced or carried on a USB stick; can be kept in the `Data` folder instead (Preferences → Clipboard → Save in), or in memory only; can be cleared at any time |
| Search indexes | `AppIndex.json`, `FileIndex.bin` | Names and paths of applications and files, used for searching |
| Icon cache | `%LOCALAPPDATA%\ALTRun\IconCache` | Result icons and the paths they belong to, so icons show at once after a restart; kept on this computer only, safe to delete |
| Exchange rates, update status | `Currency.json`, `Update.json` | |
| Debug log (off by default) | `%TEMP%\ALTRun.log` | Timings and errors, file paths and program names, to help diagnose problems; never what you type. An unexpected error (one ALTRun didn't handle) is written even when the log is off: its message, the source file and line, and the call stack |

To remove all data, quit ALTRun and delete the `Data` folder and `%LOCALAPPDATA%\ALTRun`. No copies are kept anywhere else.

### Changes to this policy

Changes to this policy are recorded in the [changelog](CHANGELOG.md) and the [history of this file](https://github.com/zhugecaomao/ALTRun/commits/main/SECURITY.md). Questions can be asked in [GitHub Issues](https://github.com/zhugecaomao/ALTRun/issues).

---

# 安全策略

## 支持的版本

| 版本 | 是否支持 |
|---|---|
| [最新版本](https://github.com/zhugecaomao/ALTRun/releases/latest) | ✅ |
| 以前的版本 | ❌ 请更新到最新版本 |

安全修复以新版本发布。ALTRun 会在后台检查新版本, 按一下 `Enter` 即可安装。

## 报告安全问题

发现安全问题时 **请不要公开提交 Issue**, 而是通过 GitHub 私下报告:
**[私下报告漏洞](https://github.com/zhugecaomao/ALTRun/security/advisories/new)**

请尽量附上:
- ALTRun 版本和 Windows 版本
- 复现步骤或概念验证
- 可能的影响 (例如: 其它程序能让 ALTRun 执行命令、剪贴板历史能被其他用户读取)

处理方式: ALTRun 是一个人利用业余时间维护的免费项目, 不承诺固定的处理时限, 但安全问题会优先处理:
- 会尽快回复, 一般在几周之内
- 确认的问题在下一个版本里修复, 严重的优先
- **协调披露**: 请在修复版本发布之前不要公开细节; 修复后发布安全公告, 在公告和 Release 说明里致谢报告者 (不希望署名的除外)

### 范围

包括:
- 本仓库的源码和 [GitHub Releases](https://github.com/zhugecaomao/ALTRun/releases) 上的发布包
- 更新机制 (检查更新、下载、SHA256 校验、替换文件)
- 本仓库里的 Scoop / winget 清单和官网

不包括:
- 需要管理员权限或同一台电脑上已被攻破的账户才能进行的攻击
- ALTRun 配合使用的第三方软件, 例如 Everything、Total Commander、AutoHotkey 本身 (请报告给它们的作者)
- 用户自己添加的自定义命令、片段和脚本按其内容执行

## 安全措施

- **构建**: 每个发布版本都由 [GitHub Actions](.github/workflows/release.yml) 从公开源码编译, 不在个人电脑上构建。每次修改都在 Windows 上运行 12000 余项自动检查, 仓库开启了 CodeQL 扫描。
- **更新**: 一键更新只从本仓库的 GitHub Releases 或它的 CNB 镜像 (cnb.cool, 同样的文件, 由 Release workflow 上传) 通过 HTTPS 下载 (不是本仓库的下载地址和发布页面地址一律不用; 镜像地址写死在程序里), 替换文件前先核对 GitHub 给出的 SHA256 (镜像上的文件对不上就丢掉, 改从 GitHub 下载), 任何一步出错都还原到原来的版本. 完全连不上 GitHub 时, 版本号和 SHA256 改从 CNB 镜像上 zip 旁边的小文件读取 (`release.json`, 由 Release workflow 写入, 没有签名: 这时和信任 GitHub 一样信任镜像; 地址仍然写死在程序里). 脚本库的脚本更新只下载本仓库的文件 (raw.githubusercontent.com 或它的 CNB 镜像 cnb.cool), 核对网站列表里的 SHA256, 原来的文件保留为 `.bak`, 你改过的脚本不会被替换.
- **代码签名**: 见 [代码签名策略](README.md#code-signing-policy)。
- **最小权限**: ALTRun 以普通用户身份运行, 不需要管理员权限, 不安装服务或驱动。唯一的例外是可选的: CapsLock 的 "在管理员窗口里也生效" (偏好设置 → 键盘) 或 "以管理员身份运行的程序的对话框" (偏好设置 → Quick Switch) 会建一个最高权限的计划任务, 用来启动 ALTRun 作为小助手。小助手只做 CapsLock 切换和对话框跳转; 任何程序都能给它发请求, 所以它每次自己检查 (前台的、以管理员身份运行的程序的标准打开 / 保存或浏览文件夹对话框, 文件夹存在)。开启前请把 ALTRun 放在只有管理员能修改的文件夹 (例如 `C:\Program Files`), 否则普通权限的程序可以替换 ALTRun, 通过这个任务拿到管理员权限; 文件夹可以被修改时 ALTRun 会提醒。
- **剪贴板**: 带有 "不要记录" 标记的内容 (`ExcludeClipboardContentFromMonitorProcessing`、`CanIncludeInClipboardHistory = 0`, 密码管理器常用) 从不记录; 默认忽略 KeePass、KeePassXC、1Password、Bitwarden 复制的内容。

## 隐私说明

ALTRun 完全在本机运行, **不收集任何个人数据, 没有遥测、统计、崩溃报告、广告或用户账号。** 除非用户 (或安装、操作本程序的人) 明确要求, 本程序不会向其它网络系统传输任何信息。

### 联网

ALTRun 本身只在以下情况联网:

| 用途 | 地址 | 什么时候 | 怎样关闭 |
|---|---|---|---|
| 检查更新 (读取最新发布的版本号) | api.github.com; 连不上 GitHub 时才用 cnb.cool (CNB 镜像的 `release.json`) | 启动 1 分钟后 (距上次检查满 1 小时)、运行期间每 6 小时, 或手动检查时 | 偏好设置 → 通用 → "自动检查更新" (`General.CheckForUpdates`) |
| 下载更新 (Release 的 zip, 替换前先核对 GitHub 给出的 SHA256, 连不上 GitHub 时用镜像给出的) | cnb.cool (Release 的 CNB 镜像), 然后 api.github.com, 再然后 github.com (GitHub Releases), 前一个失败时才用下一个 | 只在你选择安装更新之后 | 不在 ALTRun 里安装更新 |
| 检查脚本库的新版本 (读取脚本库的版本列表 `scripts.json`) | zhugecaomao.github.io | 和上面的检查更新一起, 只在脚本扩展打开、文件夹里有脚本库的脚本时 | 偏好设置 → 通用 → "自动检查更新", 或 偏好设置 → 脚本 |
| 下载脚本更新 (核对列表里的 SHA256; 原来的文件保留为 `.bak`) | raw.githubusercontent.com (本仓库), 失败时 cnb.cool (它的 CNB 镜像) | 只在你选择更新脚本之后 | 不在 ALTRun 里更新脚本 |
| 汇率 (欧洲央行等公布的参考汇率, 存在 `Data\Currency.json`) | api.frankfurter.dev | 只在打开货币换算时 (默认关闭): 启动 1.5 分钟后和之后每小时, 距上次下载满 12 小时才下载 | 偏好设置 → 计算器 → "货币换算" (`Features.Calculator.Currency`) |
| 网页搜索或自定义命令的图标 (存在 `Data\Icons`) | 这个网页搜索的网址所在的网站, 或自定义命令的网址所在的网站 | 只在编辑网页搜索或自定义命令时, 在图标按钮的菜单里点了 "下载网站图标" | 不点它 |
| 网页搜索的网址 (读取首页和它指向的 OpenSearch 描述文件) | 点 "查找网址..." 后输入的网站 | 只在编辑网页搜索时点了网址旁边的 "查找网址..." 并按 OK | 不点它 |

这些都是普通的 HTTPS 请求, 不发送任何个人数据; 和所有网络请求一样, 服务器能看到你的 IP 地址。从 ALTRun 打开的网页搜索、更新说明和链接都在你的浏览器里打开, 适用对应网站的隐私政策。Everything 联动通过本机的进程间通信, 不经过网络。

### 保存在本机的数据

所有数据都只保存在你的电脑上, 位于 `ALTRun.exe` 旁边的 `Data` 文件夹 (程序目录不能写入时在 `%APPDATA%\ALTRun\Data`, 或者你在 偏好设置 → 高级 里选的文件夹); 剪贴板历史默认在 `%LOCALAPPDATA%\ALTRun`。如果选了 OneDrive 等云同步的文件夹, 同步的文件适用该服务的隐私政策。

| 数据 | 文件 | 说明 |
|---|---|---|
| 设置、自定义命令、片段、置顶的项目 | `ALTRun.json` | 上一个版本保留为 `ALTRun.json.bak` |
| 学习排序、搜索历史、最近使用 | `Knowledge.json` | 可在 偏好设置 → 高级 里重置 |
| 使用统计 | `Usage.json` | 只记录每个功能用了几次, 不记录输入的文字和打开的内容 |
| 计算历史 (默认关) | `CalcHistory.json` | 可在 偏好设置 → 计算器 里清空 |
| 剪贴板历史 | `%LOCALAPPDATA%\ALTRun\ClipboardHistory.json`; 图片和很长的条目在 `%LOCALAPPDATA%\ALTRun\Clipboard` | 默认只存在这台电脑上, Data 文件夹放在同步盘或 U 盘里也不会跟着走; 也可以改成放在 Data 文件夹 (偏好设置 → 剪贴板 → 保存位置), 或者只保存在内存里; 随时可以清空 |
| 搜索索引 | `AppIndex.json`、`FileIndex.bin` | 应用和文件的名称、路径, 用于搜索 |
| 图标缓存 | `%LOCALAPPDATA%\ALTRun\IconCache` | 结果的图标和对应的路径, 重启后图标马上显示; 只存在这台电脑上, 可以随时删除 |
| 汇率、更新状态 | `Currency.json`、`Update.json` | |
| 调试日志 (默认关闭) | `%TEMP%\ALTRun.log` | 耗时、错误信息、文件路径和程序名 (用来排查问题); 不记录输入的文字。意外错误 (ALTRun 没有处理到的错误) 在日志关闭时也会写入: 错误信息、源文件和行号、调用栈 |

要删除全部数据, 退出 ALTRun 后删除 `Data` 文件夹和 `%LOCALAPPDATA%\ALTRun` 即可, 其它地方没有副本。

### 政策变更

本政策的修改记录在 [更新日志](CHANGELOG.md) 和 [本文件的历史](https://github.com/zhugecaomao/ALTRun/commits/main/SECURITY.md) 里。有问题可以在 [GitHub Issues](https://github.com/zhugecaomao/ALTRun/issues) 里提出。
