[English](File-Managers) · **中文**

# 文件管理器
ALTRun 用你选的文件管理器打开文件夹, 也读它当前打开的文件夹, 给 [对话框快速跳转](Quick-Switch-zh)、[对话框文件夹面板](Quick-Switch-Panel-zh)、"在此处打开终端" 和动作面板用。完整支持资源管理器、Total Commander、Directory Opus、XYplorer、Arke (0.8.0 及以上) 和 ZSDesk (0.3.6 及以上); 其他能在命令行接收文件夹路径的文件管理器可以用来打开文件夹。

## 选择文件管理器
偏好设置 → 通用 → **文件管理器**: 填程序, 后面可以带参数 (设置项 `General.FileManager`, 见 [设置文件参考](Configuration-zh))。找不到这个程序时用资源管理器打开 (日志里有记录)。

| 文件管理器 | **文件管理器** 里填 | 说明 |
|---|---|---|
| 资源管理器 | `explorer.exe` (默认) | |
| Total Commander | `C:\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S` | `/O` 用已打开的窗口, `/T` 新标签页, `/S` 当前面板; `/R={path}` 总是在右面板 |
| Directory Opus | `dopus.exe` 的路径, 需要时加它自己的参数 | 文件夹加在参数后面, 或放在 `{path}` 的位置 |
| XYplorer | `C:\Apps\XYplorer\XYplorer.exe` | 不带参数, 在文件管理器中显示才能选中 (见 [XYplorer](#xyplorer)) |
| Arke | `C:\Apps\Arke\arke.exe` | 要在新标签页打开文件夹, 文件名必须是 `arke.exe` (见 [Arke](#arke)) |
| ZSDesk | `"C:\Program Files\ZSDesk\ZSDesk.exe"` | 不带参数, 在文件管理器中显示才能选中 (见 [ZSDesk](#zsdesk)) |
| Pulse | `"C:\Program Files\Pulse\pulse.exe"` | 不带参数, 在文件管理器中显示才能选中 (见 [Pulse](#pulse)) |
| 其他 | 程序和它的参数 | 文件夹加在参数后面, 或放在 `{path}` 的位置 |

参数里的 `{path}` 指定路径放在哪里 (路径有空格时自动加引号)。程序路径有空格时要加引号, 例如 `"C:\Program Files\Arke\arke.exe"`。可以用环境变量: `%LocalAppData%\Programs\Arke\arke.exe`。

下面的 **在新标签页中打开文件夹** (`General.FolderNewTab`, 默认关) 勾上后, 文件夹在已打开窗口的新标签页里打开, 不开新窗口。

### 已经打开的文件夹
**切换到已经打开的文件夹** (在 **文件管理器** 下面, `General.SwitchToOpenFolder`, 默认开) 避免同一个文件夹开出第二个窗口。只用于资源管理器; 其他文件管理器开了哪些标签页, ALTRun 查不到, 所以设成它们时这个选项是灰色的。

| 你正在 `D:\Projects` 里, 在 ALTRun 里对 `D:\Reports` 按 `Enter` | 结果 |
|---|---|
| `D:\Reports` 在这个窗口的另一个标签页里开着 | 切到那个标签页 |
| 在另一个窗口里开着 (最小化的也算) | 那个窗口来到前面, 显示那个标签页 |
| 开了好几个 | 用最前面的窗口; 同一个窗口里先用正在显示的标签页 |
| 没有开着 | 和以前一样打开: 新窗口, 勾了 **在新标签页中打开文件夹** 时是新标签页 |

`Ctrl+Enter` (在文件管理器中显示) 也一样: 文件所在的文件夹已经开着时, 切换过去并选中这个文件。

- 只切换标签页。`D:\Projects` 的标签页还在原处, 文件夹和选中的文件都不变。(在文件夹 *里面* 搜索不同: ["搜索当前文件夹" 和打字即搜](File-Search-zh#搜索当前文件夹) 在开始搜索的那个标签页里显示结果。)
- 另一个虚拟桌面上的窗口、用 [隐藏窗口](Window-Switching-zh#隐藏窗口) 隐藏的窗口不算; 文件夹在当前桌面上重新打开
- 用两种路径到达的同一个文件夹 (`N:\Data` 和 `\\server\share\Data`, 或者链接和它的目标) 算两个文件夹
- 显示搜索结果的标签页不会当成被搜索的文件夹
- 资源管理器没有响应, 或者切不过去时, 和以前一样打开
- 想在两个窗口里开同一个文件夹: 在资源管理器里按 `Ctrl+N`, 或者取消勾选

## 各文件管理器支持什么

| | 资源管理器 | Total Commander | Directory Opus | XYplorer | Arke 0.8.0+ | ZSDesk 0.3.6+ | 其他 |
|---|---|---|---|---|---|---|---|
| 打开文件夹 (在文件夹上按 `Enter`、文件夹命令) | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ |
| 在文件管理器中显示 (`Ctrl+Enter`): 打开所在文件夹并选中 | ✓ | ✓ (ALTRun 加 `/P`) | 只打开文件夹 | ✓ (`/select=`) | 勾了 "新标签页" 时 ✓; 否则只打开文件夹 | ✓ (`/select,`) | 只打开文件夹 ([Pulse](#pulse): ✓) |
| 切换到已经打开的文件夹 | ✓ | - | - | - | - | - | - |
| 在新标签页中打开文件夹 | ✓ (Windows 11 22H2 及以上) | ✓ (加 `/O /T`) | 用它自己的参数 | 总是新标签页, 已经开着时切换到那个标签页 | ✓ (通过它的接口) | 由它自己的设置决定 | 用它自己的参数 |
| 对话框里按 `Ctrl+G`、自动跳转、对话框打开时跳转 | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ | - |
| 对话框文件夹面板列出的文件夹 | 每个窗口 | 每个窗口的两个面板 | 每个窗口的当前标签页和另一侧 | 每个窗口的当前窗格, 双窗格 (Dual Pane) 时还有另一个窗格 | 每个窗口的当前窗格和另一个窗格, 然后是其它标签页 | 每个窗口显示的标签页 | - |
| "在此处打开终端" (`TerminalHere`) | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ | - |
| "搜索当前文件夹" (`SearchHere`) | ✓, `Enter` 在那个窗口里显示结果 | ✓, `Enter` 打开 | ✓, `Enter` 打开 | ✓, `Enter` 打开 | ✓, `Enter` 打开 | ✓, `Enter` 打开 | - |
| [打字即搜](File-Search-zh#搜索当前文件夹): 在文件列表里直接打字搜索这个文件夹 (默认关闭) | ✓ | - | - | - | - | - | - |
| 动作面板: 复制 / 移动到 ... 当前的文件夹 | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ | - |
| 改名时按 `Ctrl+D` [加日期](Date-Stamp-zh) | ✓ | ✓ | 把它的窗口加进列表 | 把它的窗口加进列表 | 0.15 及以上 | 把它的窗口加进列表 | 把它的窗口加进列表 |
| [`recent` 列出在它里面离开的文件夹](File-Search-zh#文件管理器里离开的文件夹) (默认关) | - | ✓ (两个窗格, 在前台时) | - | - | - | - | - |

从 `Ctrl+G` 往下这几行 (读当前文件夹) 和 **文件管理器** 设置无关: 文件管理器设成资源管理器时, 如果最近用的是 Total Commander、XYplorer、Arke 或 ZSDesk, `Ctrl+G` 照样跳到它的文件夹。ALTRun 按窗口从前到后找到第一个文件管理器窗口, 所以用的是最近用过的那个。

ALTRun 怎么读当前文件夹 (都不经过剪贴板, 路径不会出现在 Windows 剪贴板历史里):

| 文件管理器 | 方式 | 最多等 |
|---|---|---|
| 资源管理器 | Shell 窗口列表 | - |
| Total Commander | 它的 `WM_COPYDATA` 接口 (TC 8.0 及以上) | 0.5 秒 |
| Directory Opus | 它自带的 `dopusrt.exe /info …,paths` (在正在运行的 `dopus.exe` 旁边); 结果 1.5 秒内重复使用 | 3 秒 |
| XYplorer | 它的 `WM_COPYDATA` 接口: 发一行脚本, 让它把两个窗格的文件夹发回来 (`::copydata`) | 0.5 秒 |
| Arke | 它的 `WM_COPYDATA` 接口 (`state`), 一次请求得到所有窗口; Arke 0.9.1 起不带选中的文件, 选中几千个文件时也很快 | 0.5 秒 |
| ZSDesk | 它在每个窗口里给 Listary 准备的隐藏窗口 (`ZSDesk.Listary.Folder.v1`) 的文字; 不启动程序 | - |

## XYplorer
[XYplorer](https://www.xyplorer.com/) 可以运行别的程序发给它的脚本, ALTRun 用这个办法问它两个窗格的文件夹。XYplorer 里不用做任何设置。用 XYplorer 27.20 测过, 更早的版本没有试过。

1. 偏好设置 → 通用 → **文件管理器**: 填 `C:\Apps\XYplorer\XYplorer.exe` (你的 `XYplorer.exe` 所在的位置), 不带参数。点 **确定**。这一步只是为了用 XYplorer 打开文件夹; 不设置, `Ctrl+G` 和文件夹面板也能用

| 你做什么 | 结果 |
|---|---|
| 在文件夹上按 `Enter`、文件夹命令 | `XYplorer.exe "文件夹"`: 在已打开的窗口里用新标签页显示, 已经有这个文件夹的标签页时切换过去 |
| 在文件或文件夹上按 `Ctrl+Enter` (在文件管理器中显示) | `XYplorer.exe /select="C:\Data\report.docx"`: XYplorer 打开 `C:\Data` 并选中 `report.docx`, XYplorer 开着或没开着都可以 |
| 在 Word 里按 `Ctrl+O`, 再按 `Ctrl+G` | 对话框跳到 XYplorer 当前窗格的文件夹 |
| 看这个对话框下面的文件夹面板 | 每个 XYplorer 窗口一行 "XYplorer" (当前窗格), 双窗格 (Dual Pane) 时还有一行 "XYplorer (另一侧)" |
| 加一个 [自定义热键](Hotkeys-zh), 动作 `TerminalHere`, 窗口填 `ahk_exe XYplorer.exe`, 在 XYplorer 里按它 | 在当前窗格的文件夹打开终端 |

- 每个窗格只读正在显示的标签页, 不读其它标签页
- 搜索结果给出的是被搜索的文件夹。此电脑、回收站等虚拟位置不算文件夹: `Ctrl+G` 跳不过去, 面板里也没有这个窗格的一行
- 只在 **文件管理器** 里 `XYplorer.exe` 后面没有参数、而且不是整个磁盘 (`D:\`) 时用 `/select=`; 否则打开它所在的文件夹
- **在新标签页中打开文件夹** 对 XYplorer 不起作用: 它本来就用标签页 (由它自己的设置决定)
- 程序的文件名必须是 `XYplorer.exe`: 没有别的办法把它的窗口和其他程序的窗口分开
- XYplorer **以管理员身份** 运行而 ALTRun 不是时: Windows 不让消息传上去, ALTRun 读不到它的文件夹。让两个用一样的权限运行

## Arke
[Arke](https://github.com/Koimsurai/Arke) 0.8.0 及以上提供给启动器和脚本用的接口, ALTRun 用的就是它, Arke 里不用做任何设置。更早的版本仍然可以打开文件夹 (`arke.exe "D:\Folder"`), 但 ALTRun 读不到它当前的文件夹。

### 一步步设置
1. 偏好设置 → 通用 → **文件管理器**: 填 `C:\Apps\Arke\arke.exe` (你的 `arke.exe` 所在的位置)
2. 想让 ALTRun 打开的文件夹出现在最近用过的 Arke 窗口的新标签页里, 勾选 **在新标签页中打开文件夹**。点 **确定**
3. 试一下:

| 你做什么 | 结果 |
|---|---|
| 在 ALTRun 里输入文件夹名, 按 `Enter` | Arke 在最近用过的窗口里开新标签页显示它, 并切到前台 |
| 在搜索结果里选中一个文件, 按 `Ctrl+Enter` (在文件管理器中显示) | Arke 在新标签页里打开文件所在的文件夹, 选中这个文件 |
| 在 Word 里按 `Ctrl+O`, 再按 `Ctrl+G` | 对话框跳到 Arke 当前窗格的文件夹 |
| 看这个对话框下面的文件夹面板 | 每个 Arke 窗口一行 "Arke" (当前窗格), 分屏时还有一行 "Arke (另一侧)"; 其它标签页排在后面, 写着 "Arke (其它标签页)" |
| 加一个 [自定义热键](Hotkeys-zh), 动作 `TerminalHere`, 窗口填 `ahk_class ArkeWindow` (默认的 `Ctrl+Alt+T` 只用于资源管理器), 在 Arke 里按它 | 在 Arke 当前的文件夹打开终端 |
| Arke 0.15 及以上: 改名 (`F2`) 时按 `Ctrl+D` | 改名框里的名字加上 [日期](Date-Stamp-zh); 按 `Enter` 改名 |

### 哪个文件夹算数
- `Ctrl+G`、自动跳转和 "在这里打开终端" 用窗口的 **当前标签页** 的当前窗格。面板里还列出分屏时的另一个窗格, 以及其它标签页的文件夹 (从左到右, 排在正在显示的后面)。几个标签页打开同一个文件夹时只列一次
- 开着几个 Arke 窗口: `Ctrl+G` 用最近用过的那个; 面板从前到后全部列出
- 只有文件夹、盘符 (`D:\`) 和网络共享 (`\\server\share`) 算数。主页、搜索结果、回收站、SFTP / WebDAV 位置和设置之类的页面不算文件夹: `Ctrl+G` 跳不过去 (提示没有打开的文件管理器窗口), 面板里也没有这个窗格的行
- 勾了 **在新标签页中打开文件夹** 时, ALTRun 先找显示 ALTRun 之前在前台的 Arke 窗口, 没有就用最近用过的 Arke 窗口。没有打开的 Arke 窗口 (只有通知区域图标)、Arke 低于 0.8.0 或者没有回应时, 和没勾一样运行 `arke.exe "文件夹"` (Arke 的单窗口模式下也是开新标签页)
- 没勾 **在新标签页中打开文件夹**: 运行 `arke.exe "文件夹"`; 在文件管理器中显示只打开所在的文件夹, 不选中

### 限制
- Arke **以管理员身份运行**而 ALTRun 不是: Windows 不把消息传给权限更高的程序, ALTRun 读不到 Arke 的文件夹 (Arke 在其他文件管理器窗口前面时, `Ctrl+G` 提示没有打开的文件管理器窗口), 打开文件夹改用 `arke.exe "文件夹"`。两个程序用同样的权限运行即可
- ALTRun 只读 Arke 的状态、请它打开文件夹, 不会通过 Arke 改动文件 (Arke 的接口也不允许)
- 打开 [日志](Configuration-zh) 后, 日志里有每次读取用的时间 (`Perf: Arke state … ms, … windows`), 以及没能通过接口打开文件夹的原因 (`Arke: didn't open …`)

## ZSDesk
多标签文件管理器 [ZSDesk](https://github.com/qiu7824/zsdesk) (0.3.6 及以上) 在每个窗口里都准备好了当前显示的标签页的文件夹, 给 Listary 的快速切换用; ALTRun 读的也是它, ZSDesk 里不用做任何设置 (不需要装它的 Listary 插件)。

1. 偏好设置 → 通用 → **文件管理器**: 填 `"C:\Program Files\ZSDesk\ZSDesk.exe"` (你的 `ZSDesk.exe` 所在的位置), 不带参数。点 **确定**

| 你做什么 | 结果 |
|---|---|
| 在文件夹上按 `Enter`、文件夹命令 | `ZSDesk.exe "文件夹"`; 开标签页还是开窗口由 ZSDesk 自己的设置决定 |
| 在文件或文件夹上按 `Ctrl+Enter` (在文件管理器中显示) | `ZSDesk.exe /select,"C:\Data\report.docx"`: ZSDesk 打开 `C:\Data` 并选中 `report.docx` |
| 在 Word 里按 `Ctrl+O`, 再按 `Ctrl+G` | 对话框跳到 ZSDesk 当前显示的标签页的文件夹 |
| 看这个对话框下面的文件夹面板 | 每个 ZSDesk 窗口一行 "ZSDesk" |
| 加一个 [自定义热键](Hotkeys-zh), 动作 `TerminalHere`, 窗口填 `ahk_class ZSDesk.Native.Explorer`, 在 ZSDesk 里按它 | 在那个文件夹打开终端 |

- 只读当前显示的标签页: ZSDesk 双栏时每个窗口也只读一个文件夹。搜索结果、此电脑等虚拟位置、还没打开完的标签页没有文件夹
- 只在 **文件管理器** 里 `ZSDesk.exe` 后面没有参数、而且不是整个磁盘 (`D:\`) 时用 `/select,`; 否则打开它所在的文件夹
- **在新标签页中打开文件夹** 对 ZSDesk 不起作用: 它的命令行没有这个开关

## Pulse
[Pulse](https://github.com/jimmgreen/pulse) 可以打开文件夹, 1.0.62 起在文件管理器中显示能选中文件; ALTRun 还读不到它当前打开的文件夹 (`Ctrl+G`, 对话框文件夹面板和上表其它读取的几行), 因为 Pulse 还没有这样的接口.

| 操作 | 结果 |
|---|---|
| 在文件夹上按 `Enter`, 文件夹命令 | `pulse.exe "文件夹"`; 在标签页, 新窗口还是已打开的窗口里显示, 由 Pulse 自己的设置决定 |
| 在文件或文件夹上按 `Ctrl+Enter` (在文件管理器中显示) | `pulse.exe --reveal-item "C:\Data\report.docx"`: Pulse 打开 `C:\Data` 并选中 `report.docx`, Pulse 开着或没开着都可以 |

只有 Pulse 接受时才用 `--reveal-item`; 下面几种情况只打开所在的文件夹, 不选中:
- **文件管理器** 里 `pulse.exe` 后面带了参数 (Pulse 不接受 `--reveal-item` 和别的参数一起用)
- 路径是网络路径 (`\\server\share\...`) 或者是盘符本身 (`D:\`)
- 文件已经不存在
- 程序的文件名不是 `pulse.exe`

