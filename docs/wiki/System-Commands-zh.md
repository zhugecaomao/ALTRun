[English](System-Commands) · **中文**

# 系统命令和终端

## 系统命令
直接在搜索框里输入名称 (中文、英文或 Id 都可以), 也可以用在自定义热键里。

![系统命令: lock](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/system.png)

| Id | 命令 |
|---|---|
| **ALTRun** | |
| `Preferences` | ALTRun 偏好设置 |
| `Preferences.Appearance` 等 | ALTRun 偏好设置: 外观 (每个设置页一条, 直接打开那一页; 输入页名就能找到, 例如 `外观`、`hotkeys`) |
| `Reload` | 重新载入 ALTRun |
| `RebuildIndex` | 重建 ALTRun 索引 |
| `CheckUpdate` | 检查更新 |
| `UpdateTest` | 升级到 ALTRun 测试版: 安装最新的测试版, 在下一个正式版之前试用修复 (见 [一键更新](Installation-zh#一键更新)) |
| `About` | 关于 ALTRun: 打开偏好设置的高级页 (版本、项目主页、检查更新) |
| `Log` | 打开 ALTRun 日志; `Ctrl+Enter` 打开日志所在的文件夹并选中它. 还没有日志时提示在哪里打开 (偏好设置 → 高级, "写入调试日志") |
| `Quit` | 退出 ALTRun |
| **系统** | |
| `Lock` `Sleep` `Hibernate` | 锁屏 / 睡眠 / 休眠 |
| `Shutdown` `Restart` `Logoff` | 关机 / 重启 / 注销 (执行前确认) |
| `EmptyRecycle` | 清空回收站 (执行前确认) |
| `MonitorOff` | 关闭显示器 |
| `ShowIP` | 显示 IP 地址 |
| `WindowInfo` | 窗口信息: 前台窗口的标题、窗口类、程序、路径、进程 ID、句柄、位置和大小; 把查找工具拖到别的窗口上可以换成那个窗口 (还显示鼠标下的控件); 可以全部复制、打开程序所在文件夹。配置偏好设置里的窗口列表和快捷键的 "Works in" 时用得上 |
| `SwitchWindow` | 切换窗口: 列出打开的窗口, 按 `Enter` 切到上一个用过的 (见 [一个键切换窗口](Window-Switching-zh#一个键切换窗口)) |
| `HideWindow` | 隐藏窗口: 隐藏最前面的窗口, 需要时再显示 (见 [隐藏窗口](Window-Switching-zh#隐藏窗口)) |
| `HiddenWindows` | 已隐藏的窗口: 列出用 ALTRun 隐藏的窗口, 按 `Enter` 重新显示 |
| `ShowHiddenWindows` | 显示所有隐藏的窗口 |
| `TerminalHere` | 在前台窗口当前的文件夹打开终端 (资源管理器、Total Commander、Directory Opus、XYplorer、Arke、ZSDesk; 见 [文件管理器](File-Managers-zh)) |
| `SearchHere` | 搜索当前文件夹: 在前台窗口当前的文件夹和子文件夹里搜索; 从资源管理器开始时 `Enter` 在那个窗口里显示结果 (见 [搜索当前文件夹](File-Search-zh#搜索当前文件夹)) |
| **剪贴板文字** (处理后放回剪贴板) | |
| `TextUpper` `TextLower` `TextTitle` | 大写 / 小写 / 首字母大写 |
| `TextSortAsc` `TextSortDesc` | 按行排序 |
| `TextTrimLines` `TextRemoveBlank` `TextDedupe` | 去掉行首尾空格 / 删除空行 / 删除重复行 |
| `TextReverse` | 反转 |
| `TextToTraditional` `TextToSimplified` | 简体转繁体 / 繁体转简体, 逐字转换. 繁体转简体包括常用字 (`請於週五前發送` → `请于周五前发送`); 简体转繁体时, 一个简体字对应几个繁体字的 (后: 後 / 后, 制: 製 / 制) 不转或用最常见的写法, 转完要看一遍 |
| `TextUrlEncode` | URL 编码 |
| **Windows 工具** | |
| | 任务管理器、控制面板、设置、设备管理器、服务、注册表编辑器、事件查看器、磁盘管理、计算机管理、任务计划程序、程序和功能、系统属性、网络连接、防火墙、资源监视器、磁盘清理、系统配置、组策略、命令提示符、PowerShell、资源管理器、回收站、此电脑、打印机、记事本、计算器、画图、Windows 版本 |

是程序或管理控制台的 Windows 工具 (命令提示符, PowerShell, 任务管理器, 注册表编辑器, 服务, 设备管理器, 控制面板里的各项等) 也可以以管理员身份运行: `Ctrl+Shift+Enter`, 或者在操作面板 (`→`) 里选 **以管理员身份运行**. 文件资源管理器, Windows 设置, 回收站, 此电脑, 设备和打印机不行.

关机、重启等命令的确认可以用 `Features.System.ConfirmActions = 0` 关闭。

`ListProcesses` 和 `ListServices` (把运行中的进程 / 服务列成文本) 从 2026.11 起去掉了: 用到它们的自定义热键改为打开任务管理器 / 服务。想搜索正在运行的程序并结束它, 用 [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 里的 Kill Process 脚本 (`kill`)。

媒体和音量命令 (`MediaPlayPause` `MediaNext` `MediaPrev` `MediaStop` `Mute` `VolumeUp` `VolumeDown`) 从 2026.12 起移到 [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 的 Media Keys 脚本 (`media`): 输入 `media` 列出这七项 (播放 / 暂停、下一首、上一首、停止、静音 / 取消静音、音量加 / 减, 每次 10), 选中一项按 `Enter`。为这些命令设的自定义热键, 把脚本放进脚本文件夹后照常可用 (各自运行脚本里同样的操作); 没有脚本时会提示命令去了哪里, 偏好设置 → 热键里显示为红色。

## 窗口信息

在某个窗口上打开 ALTRun, 输入 `window info` (或 "窗口信息"), 就能看到这个窗口的标题、窗口类、程序、路径、进程 ID、句柄、位置和大小。把查找工具拖到别的窗口上, 就换成那个窗口; 拖动时鼠标下的窗口用红框标出, 鼠标下的控件用黄框标出 (就是 "控件" 一栏显示的那个; 自绘界面的程序没有控件, 只有红框), 没有勾选 "拖动时隐藏 ALTRun" 时各项跟着鼠标变化。选中某一项可以复制, 也可以点 **全部复制** (所有行, 再加上窗口列表要用的 `ahk_exe` 和 `ahk_class` 两行)。**打开所在文件夹** 在文件管理器里显示这个程序。[窗口切换](Window-Switching-zh#切换和关闭) 里窗口的 `→` 动作也能打开它; 查找工具的用法和偏好设置里的窗口列表一样 ([查找工具](Window-Switching-zh#把窗口加入列表-查找工具))。

![记事本的窗口信息](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/window-info.png)

![查找工具停在记事本的文字上: 记事本是红框, 文字框是黄框](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/window-info-control.png)

## 终端
输入 `>命令` 在终端里运行, 窗口保持打开, 例如 `>ipconfig /all`、`>ping 8.8.8.8`。操作面板里的 "在此处打开终端" 在文件所在文件夹打开终端。

前缀默认 `>` (偏好设置 → 功能 → **终端前缀**, `Features.Terminal.Prefix`)。`>` 结果的操作面板 (`→`) 里, **以管理员身份运行** 在管理员终端里运行命令。

### 终端程序
偏好设置 → 功能 → **终端程序** (`Features.Terminal.Shell`) 决定 `>命令`、"在此处打开终端" 和系统命令 `TerminalHere` (在当前文件夹打开终端) 用哪个程序。可以从列表里选, 也可以直接填程序和参数 (`...` 选择程序, 参数填在它后面):

| 写成 | `>dir` 运行 | 在此处打开终端 运行 (在那个文件夹) |
|---|---|---|
| `cmd` (命令提示符, 默认) | `cmd.exe /k dir` | `cmd.exe` |
| `powershell` (Windows PowerShell) | `powershell.exe -NoExit -Command dir` | `powershell.exe -NoExit` |
| `pwsh` (PowerShell 7) | `pwsh.exe -NoExit -Command dir` | `pwsh.exe -NoExit` |
| `wt` (Windows Terminal) | `wt.exe cmd /k dir` | `wt.exe -d "<文件夹>"` |
| `H:\Portable\pwsh\pwsh.exe -NoProfile` | `H:\Portable\pwsh\pwsh.exe -NoProfile -NoExit -Command dir` | `H:\Portable\pwsh\pwsh.exe -NoProfile -NoExit` |
| `"C:\Program Files\Git\git-bash.exe"` | `"C:\Program Files\Git\git-bash.exe" dir` | `"C:\Program Files\Git\git-bash.exe"` |

规则:
- 按程序的文件名认是哪种: `cmd`、`powershell`、`pwsh`、`wt` (带不带 `.exe`、在哪个文件夹都行) 加上表里的选项, 窗口保持打开。自己写的参数紧跟在程序后面, 在这些选项之前
- `powershell` / `pwsh` 的参数里已经有 `-NoExit` 时不再加
- 其它程序: 命令原样加在参数后面; "在此处打开终端" 在那个文件夹用写的参数启动它
- 带空格的路径加不加引号都行: 不加引号时, 程序到第一个 `.exe` (或 `.com`、`.bat`、`.cmd`) 为止。可以用 `%环境变量%` (`%LocalAppData%\...`)
- 只写名字不写文件夹 (`pwsh`、`wt`) 时按 `PATH` 和 App Paths 找; 不在 `PATH` 里的便携版要写完整路径
- 留空等于 `cmd`。以前的设置文件照常用: 里面是这四个名字之一
- 程序启动不了 (路径不对、没安装) 时, 提示里写出是哪个程序、在哪里改

想用另一个程序和自己的关键字运行命令 (例如 `ps Get-Date` 用不带 profile 的 PowerShell), 改为添加一个参数里带 `{query}` 的 [自定义命令](Custom-Commands-zh)。
