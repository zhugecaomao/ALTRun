[English](Configuration) · **中文**

# 设置文件参考 (ALTRun.json)

所有设置和用户数据都保存在程序目录下的 `Data\ALTRun.json` (UTF-8 文本; 2026.09.26 及更早的版本放在程序目录里, 升级后第一次启动时自动移到 `Data\`)。程序目录不能写入时 (例如放在 `C:\Program Files`) 改用 `%APPDATA%\ALTRun\Data\`; 在 偏好设置 → 高级 → 数据 → 更改位置 可以换到别的文件夹 (例如同步盘里的, 见 [多台电脑共用设置](FAQ-zh#在多台电脑上使用同一份设置))。大部分设置可以在偏好设置窗口里修改 (每个设置下面有一行灰色的说明): **确定** 保存并关闭, **应用** 保存并留在当前页, **取消** 放弃修改, **帮助** (`F1`) 打开当前页的说明; 设置在 ALTRun 重新载入后生效, 由程序自动完成。也可以直接编辑这个文件 (搜索窗口里按 `F4`, 或 偏好设置 → 高级 → 编辑 ALTRun.json), **保存后 ALTRun 自动重新载入**。

**我改过哪些设置?** 偏好设置 → 高级 → 诊断 → "改过的设置..." 列出 `ALTRun.json` 里和默认值不同的设置, 每行一项, 写成 `设置: 默认值 → 现在的值` (例如 `General.SecondaryHotkey: "!r" → ""`)。自定义命令、文字片段这类列表只显示有几项 (`CustomCommands: [12] → [18]`); `+` 开头的是这个版本不用的键 (写错的, 或者旧版本留下的)。偏好设置里还没应用的改动不算。"恢复默认设置..." 之前、或者对比两台电脑的设置时有用; "报告问题..." 里也有这份列表, 但不带文字类的值 (见 [怎样报告问题](FAQ-zh#怎样报告问题))。

![改过的设置](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/changed-settings.png)

- 文件里缺少的项目会自动用默认值补上, 所以只需要写要修改的部分
- 数值超出设置可用的范围 (例如窗口宽度 50) 时改成最接近的允许值, 不是数字的改回默认值; 每处改动写进日志
- 文件格式有错误 (例如少了逗号) 时, ALTRun 会提示出错的位置 (第几行第几列), 把原文件改名为 `ALTRun.json.bad` 保留下来, 然后用默认设置启动; 修好后改回原名即可
- `SchemaVersion` 是设置格式的版本号, 不要手动修改; 格式升级时 ALTRun 会自动转换并备份

## 搜索设置
页面列表上方的搜索框 (或者在偏好设置里任何地方按 `Ctrl+F`) 按设置上显示的文字查找设置. 2026.12.16 起.

![偏好设置的搜索框里输入 keep: 页面列表里没有匹配的页面变灰](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-search.png)

- 输入设置的标签、勾选框、按钮、分节标题或说明里的几个字 (偏好设置当前显示的语言). 输入的每个词都要出现在设置的文字里, 或者它所在页面的名称里: `剪贴板 保存` 能找到剪贴板页的 "保存条数".
- 没有匹配的页面在列表里变灰; 页面位置不变, 打字时列表不会跳. 当前页没有匹配时, 自动显示第一个有匹配的页面.
- 当前页上每个匹配的设置左边有一条高亮色竖条 (只靠页面名称匹配上的设置没有竖条).
- 在搜索框里: `↓` / `↑` 到下一个 / 上一个有匹配的页面 (到头后回到另一头); `Enter` 把焦点放到当前页第一个匹配的设置上; `Esc` 清空搜索框 (搜索框空着时按 `Esc` 关闭偏好设置, 和窗口里其他地方一样).
- 不搜索: 输入框里填的内容、下拉框里选的值、列表页里的条目 (自定义命令、文字片段、脚本等).
- 打开偏好设置后的第一次搜索会建好所有页面 (平时页面第一次显示时才建), 可能要稍等一下.

## 偏好设置页面与文档

偏好设置底部的 **帮助** 按钮和 `F1` 会打开当前页面的说明。下面列出每个页面对应的 Wiki 入口, 方便查找具体设置:

| 偏好设置页面 | 文档 |
|---|---|
| 通用 / 高级 | [设置文件参考](Configuration-zh) |
| 搜索窗口 / 功能 / 使用统计 | [搜索与快捷键](Usage-zh)、[置顶、常用和最近使用](Recent-zh) (空搜索框); 功能页里的各项: [浏览器书签](Bookmarks-zh)、[窗口切换](Window-Switching-zh)、[菜单搜索](Menu-Search-zh)、[系统命令和终端](System-Commands-zh) |
| 网页搜索 | [网页搜索](Web-Search-zh) |
| 外观 | [主题](Themes-zh) |
| 应用 | [设置文件参考: 应用索引](Configuration-zh#applications-应用) |
| 文件搜索 / 搜索来源 | [文件搜索](File-Search-zh) |
| 自定义命令 | [自定义命令](Custom-Commands-zh) |
| 文字片段 | [文字片段](Snippets-zh) |
| 剪贴板 | [剪贴板历史](Clipboard-zh) |
| 计算器 | [计算器](Calculator-zh) |
| 脚本扩展 | [脚本扩展](Scripts-zh) |
| 键盘 / 自定义热键 | [自定义热键](Hotkeys-zh) (CapsLock、切换到英文; 空格和 Tab 键另见 [快捷键](Usage-zh#快捷键)) |
| 环境变量 | [ALTRun 自己的环境变量](Custom-Commands-zh#altrun-自己的环境变量) |
| 对话框跳转 | [对话框快速跳转](Quick-Switch-zh) |
| 对话框面板 | [对话框文件夹面板](Quick-Switch-Panel-zh) |
| 一键加日期 | [一键加日期](Date-Stamp-zh) |
| 截图 | [截图](Screenshots-zh) |

## 列表的右键菜单

使用标准偏好设置列表编辑器的页面, 都有统一的右键菜单. 在列表某一行上右键, 或先选中列表再按键盘上的 Menu 键或 `Shift+F10`. 在某一行上右键时, 会先选中这一行再打开菜单.

- **选中一行时**: **编辑** (默认操作, 双击这一行也能编辑)、**删除**、**上移** / **下移**、**添加**, 然后是这一页专有的操作.
- **没有选中行时**: 仍可用 **添加** 和这一页专有的操作; 不显示 **编辑**、**删除** 和上移 / 下移.
- **选中多行时**: 只有 **删除** (删除选中的全部)、**添加** 和这一页的操作可用, 其他变灰.

**一次删除多行** (2026.12.16 起): 用 `Ctrl+单击` / `Shift+单击` 选中多行 (或按 `Ctrl+A` 选中显示的全部行), 再按 `Delete` 键 (只选一行也可以)、**删除** 按钮或菜单里的 **删除**. 只问一次, 显示几项和前 10 项的名称; 在自定义命令页还会列出运行它们的热键, 这些热键一起删除. 按 确定 / 应用 才保存, 按 取消 就都回来.

| 想删除 | 操作 |
|---|---|
| 其中几行 | 逐个 `Ctrl+单击`, 再按 `Delete` |
| 连续的一段 | 单击第一行, `Shift+单击` 最后一行, 再按 `Delete` |
| 含某个词的所有行 | 在筛选框输入这个词, `Ctrl+A`, `Delete`: 只选中显示出来的行 |

选中多行时, **编辑**、**复制一份...**、上移 / 下移 (`Alt+↑` / `Alt+↓`) 和针对单行的操作都不起作用; 单击选中一行就又能用了.

**调整顺序** (2026.11.25 起): 选中一行后按 `Alt+↑` / `Alt+↓`, 或用菜单里的 **上移** / **下移** (菜单上标着快捷键). 顺序就是设置文件里的顺序, 例如 [选中内容的操作面板](Usage-zh#选中内容的操作) 里自己的命令和 "用 ... 搜索" 各行的顺序. 用这种列表的页面都能调整 (自定义命令, 内容类型, 片段, 网页搜索, 自定义热键, 文件夹同步), 和其他修改一样按 确定 / 应用 保存.

| 情况 | 上移 / 下移 |
|---|---|
| 第一行 / 最后一行 | 上移 / 下移 变灰, 按键不起作用 |
| 筛选框里有文字 | 两个都变灰: 屏幕上的上一行不一定是前一项; 先清空筛选 |
| 没有选中行 | 菜单里没有 |

菜单提供的命令与列表下方的按钮及 **更多** 菜单相同 (上移 / 下移 只在菜单里). 不同列表的专有操作可能不同, 例如检查条目、导入或其他操作.

**筛选框**: 带筛选框的列表只显示含有输入的每个词的行 (词之间用空格隔开, 可以在任意一列, 顺序不限, 不分大小写). 由字母组成的词也按拼音匹配中文, 和搜索窗口一样 (2026.12.16 起): 首字母出现在其中任意位置, 或全拼.

| 输入 | 显示的行 |
|---|---|
| `date` | 任意一列含 `{date}` |
| `sjc` 或 `jc` | 时间戳 (首字母 shi jian chuo; `jc` = 间戳) |
| `shijian` | 时间戳 (时间的全拼) |
| `sjc date` | 一列是 时间戳, 另一列含 `{date}` |
| `sic` | 不显示 时间戳: 只是字母按顺序出现 (s-i-c) 不算, 免得筛选留下不相关的行 |

筛选框里有文字时, 上移 / 下移 变灰 (见上). 清空筛选框就显示全部行.

## 结构
```jsonc
{
  "SchemaVersion": 8,
  "General":    { ... },          // 通用
  "Window":     { ... },          // 搜索窗口 (偏好设置 → 搜索窗口)
  "Keyboard":   { ... },          // CapsLock、输入法、空格 / Tab 键 (偏好设置 → 键盘)
  "Appearance": { ... },          // 外观
  "Features":   { ... },          // 各个搜索功能
  "Extensions": { ... },          // 扩展功能
  "Hotkeys":        [ ... ],      // 自定义热键
  "CustomCommands": [ ... ],      // 自定义命令
  "ContentTypes":   [ ... ],      // 内容类型, 见 "内容类型" 页
  "Snippets":       [ ... ],      // 文字片段
  "SyncTasks":      [ ... ],      // 文件夹同步任务, 见 文件夹同步
  "EnvironmentVariables": [ ... ], // ALTRun 自己的环境变量: [{"Name", "Value"}], 见 自定义命令
  "DataLocation":   "%OneDrive%\\ALTRun"   // 可选: 改用这个数据文件夹
}
```

`DataLocation` 只在默认位置 (`Data\ALTRun.json`, 或 `%APPDATA%\ALTRun\Data\ALTRun.json`) 的文件里起作用: 有这一项时, ALTRun 改用那个文件夹里的设置和数据, 默认位置的文件只用来指路。一般在 偏好设置 → 高级 → 数据 → 更改位置 里设置, 不用手动写; 可以用环境变量 (加上 `%COMPUTERNAME%` 每台电脑各用一个文件夹; 某台电脑没有这个变量时, 那台电脑用默认位置), 相对路径从程序目录算起。磁盘根目录要带反斜杠 (`"D:\\"`)。以后从磁盘根目录换到别的文件夹时, 只复制 ALTRun 自己的文件、剪贴板历史和设置里用到的图标, 不复制盘上的其他内容。

## General 通用
偏好设置 → 通用, 分两个标签: **打开和启动** (热键, 双击呼出, 开机自动启动, 检查更新, 托盘图标, "发送到" 菜单和开始菜单) 和 **语言和程序** (界面语言, 文件管理器, 浏览器, 文本编辑器). `SelectionHotkey` 和 `SelectionOpenHotkey` 在 "内容类型" 页.

![偏好设置 → 通用 → 打开和启动](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-general.png)

![偏好设置 → 通用 → 语言和程序](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-general-programs.png)

| 键 | 默认 | 说明 |
|---|---|---|
| Hotkey | `!Space` | 呼出热键 (AutoHotkey 写法, `!` Alt `^` Ctrl `+` Shift `#` Win; 偏好设置里直接按键录制, 见 [设置热键](Hotkeys-zh#设置热键)); 留空 = 不用, 只有设了 `SecondaryHotkey` 或 `DoubleTap` 时才可以 (都没设会改回 `!Space`, 保证总能呼出 ALTRun) |
| SecondaryHotkey | `!r` | 第二个呼出热键 (Alt+R), 留空 = 不用 |
| DoubleTap | 空 | `Ctrl` / `Shift` = 快速按两下这个键也能呼出 (和 Listary 一样): 要同一个键按两下, 先按左 Shift 再按右 Shift 不算; `LCtrl` / `RCtrl` / `LShift` / `RShift` = 只用左边或右边的那个键; `LAlt` = 左 Alt (没有右 Alt: 很多键盘上它是 AltGr; 单独按一下 Alt 会打开部分程序的菜单栏, 按第二下又关掉); 空 = 不用 |
| DoubleTapNotInGames | 1 | 1 = 前台是游戏时双击不呼出: 独占全屏的程序, 或者藏起光标并锁住鼠标 (限制在窗口内或抓住鼠标) 的程序, 或者藏起光标并铺满所在显示器的程序 (只在 Windows 的 "打字时隐藏指针" 关闭时算: 它在任何窗口里打字时也会藏起光标, 分不出来). 桌面, 任务栏和 ALTRun 自己永远不算; 热键照常可用. 打开调试日志时, 每次被忽略的双击都会写明原因. 也管 `SingleTap`; 两个都没设时, 偏好设置里这一项是灰色的 |
| SingleTap | 空 | 只能在 `ALTRun.json` 里设, 偏好设置里没有: `Win` = 单独按一下 Win 键 (左右都可以) 也能呼出; `LWin` / `RWin` = 只用左边或右边的那个; 空 = 不用。设了之后短按 Win 键不再打开开始菜单 (按住 Win 键一会儿再松开会打开, `Ctrl+Esc` 或点开始按钮也照常), `Win+E` 等 Win 组合键照常。见 [单按 Win 键呼出](Hotkeys-zh#单按-win-键呼出) |
| HotkeySides | 0 | 1 = 在偏好设置里录制的热键记住按的是左边还是右边的 `Ctrl` / `Alt` / `Shift` / `Win` (`<!Space` = 只有左 Alt + 空格), 见 [设置热键](Hotkeys-zh#设置热键); 已经设好的热键不变 |
| SelectionHotkey | `^!\` | 选中文字 / 文件 / 网址后按下, 直接打开它们的操作 (Ctrl+Alt+\), 见 [选中内容的操作](Usage-zh#选中内容的操作); 留空 = 不用 |
| SelectionOpenHotkey | 空 | 选中文件后按下: 用它的内容类型的打开 (回车) 命令直接打开; 没有就和上面一样显示操作, 见 [直接打开热键](Content-Types-zh#用它打开选中的文件-直接打开热键); 留空 = 不用 |
| Language | `auto` | `auto` 跟随 Windows 的显示语言, 或语言代码: `en` / `zh-CN` (简体中文) / `zh-TW` (繁體中文) / `ja`; 除了英文, 每种语言是 `Resources\Lang\` 里的一个文件 (以前的 `zh` 等于 `zh-CN`) |
| LaunchAtLogin | 1 | 开机自动启动 (新安装第一次启动时询问, 点 "是" 之前为关) |
| ShowTrayIcon | 1 | 显示托盘图标; 不显示时, 在搜索窗口里按 `F2` 或点菜单图标打开偏好设置 |
| FileManager | `explorer.exe` | 打开文件夹用的程序, 后面可以带参数, 例如 `C:\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S` (Total Commander: `/O` 用已打开的窗口, `/T` 新标签页, `/S` 当前面板) 或 `C:\Apps\Arke\arke.exe`; 各文件管理器支持什么: [文件管理器](File-Managers-zh); 程序路径有空格时加引号。参数里的 `{path}` 指定路径放在哪里: 打开文件夹时是这个文件夹; 在文件管理器中显示 (`Ctrl+Enter`) 时, Total Commander 是那个文件或文件夹本身 (ALTRun 自动加 `/P`, Total Commander 打开所在的文件夹并选中它), 其他文件管理器是所在的文件夹。例如 Total Commander 总在右侧面板打开: `TOTALCMD64.exe /O /T /R={path}`。路径有空格时自动加引号, `{path}` 已经写在引号里时不再加, 所以 `/R={path}` 和 `/R="{path}"` 都可以。不写 `{path}` 时和以前一样把路径加在参数后面。可以用环境变量, 例如 `%OneDrive%\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S`; 找不到这个程序时用资源管理器打开文件夹 (记在日志里) |
| SwitchToOpenFolder | `1` | 1 = 文件夹已经在资源管理器的某个窗口或标签页里打开时, 切换过去, 不再另外打开 (偏好设置 → 通用 → "切换到已经打开的文件夹"); "在文件管理器中显示" 时在那里选中文件。先于 FolderNewTab。只在 FileManager 是资源管理器时有效; 见 [文件管理器](File-Managers-zh#已经打开的文件夹) |
| FolderNewTab | `0` | 1 = 在新标签页中打开文件夹 (偏好设置 → 通用 → "在新标签页中打开文件夹")。资源管理器: 在最近用过的资源管理器窗口 (显示 ALTRun 之前在前台的那个, 没有就用当前虚拟桌面上最前面的那个) 里开新标签页, "在文件管理器中显示" 时选中那个文件; 要 Windows 11 22H2 及以上, 没有打开的资源管理器窗口、网络文件夹 0.5 秒内没有响应 (服务器离线) 或者不成功时, 和以前一样新开窗口。Total Commander: 参数里没有 `/O /T` 时自动加上。Arke (0.8.0 及以上, FileManager 的文件名是 `arke.exe`): 通过 Arke 的接口, 在显示 ALTRun 之前在前台的 Arke 窗口 (没有就用最近用过的那个) 里开新标签页, "在文件管理器中显示" 时选中文件; 没有打开的 Arke 窗口或它没有回应时照旧运行 `arke.exe "文件夹"` (见 [文件管理器](File-Managers-zh#arke))。其他文件管理器: 在 FileManager 里填它自己的参数 |
| Browser | 空 | 打开网页 (书签、浏览器历史记录、网页搜索、网址类的自定义命令、选中文字里的链接、帮助页面) 用的程序, 后面可以带参数, 例如 `"C:\Apps\Vivaldi\vivaldi.exe" --new-window`; 路径有空格时加引号。可以用环境变量。留空 = 默认浏览器; 找不到这个程序时用默认浏览器打开 (记在日志里)。只有 `http` / `https` 网址用它, 其他链接 (`mailto:`、`ms-settings:` 等) 交给 Windows 登记的程序。网页结果显示这个浏览器的图标 |
| Editor | `""` | 文本编辑器 (偏好设置 → 通用 → "文本编辑器"): 编辑脚本 (`F3`, 偏好设置 → 脚本 里双击) 和 `ALTRun.json` (`F4`, 偏好设置 → 高级 → "编辑 ALTRun.json..."), 打开 ALTRun 的日志, 同步任务的日志和 `output` 脚本的输出. 可以带参数, 例如 `"C:\Program Files\Microsoft VS Code\Code.exe" --reuse-window`; 路径有空格要加引号; 可以用环境变量. 空, 或者找不到这个程序 (记在日志里) 时: 编辑用 Windows 为该文件类型登记的 **Edit** 程序 (`.json` 一般没有), 没有就用记事本; 日志和输出用该类型的默认程序打开, 没有就用记事本. 以前的版本放在 `Features.Scripts.Editor` (偏好设置 → 脚本 → "编辑程序"), 载入时自动搬过来 |
| SendToMenu | 1 | 添加到资源管理器的 "发送到" 菜单: 选中一个文件或文件夹时打开新命令的编辑对话框, 选中多个时全部直接添加, 见 [添加](Custom-Commands-zh#添加) |
| StartMenuShortcut | 1 | 添加到开始菜单 |
| CheckForUpdates | 1 | 启动时和之后每 6 小时在后台检查一次 GitHub 上的新版本, 有新版本时显示在搜索窗口里, 见 [一键更新](Installation-zh#一键更新) |
| SaveLog | 0 | 写入调试日志 (`%Temp%\ALTRun.log`), 包括启动各阶段和超过 30 ms 的搜索用了多少毫秒 (`Perf:` 开头, 不记输入的文字) |

## Window 搜索窗口
偏好设置 → 搜索窗口。设置版本 6 (ALTRun 2026.11.12) 及以前在 `General` 里 (`StatusBar` 和 `Placeholder` 在 `Appearance`, `RecentCount` 在 `Features.Recent`), 升级时自动搬过来。

| 键 | 默认 | 说明 |
|---|---|---|
| HideOnDeactivate | 1 | 搜索窗口失去焦点时隐藏 |
| SingleClick | 0 | 1 = 单击结果就执行, 和 `Enter` 一样 (偏好设置 → 搜索窗口 → 行为 → "单击打开结果"); 0 = 单击选择, 双击执行 |
| KeepLastQuery | 0 | 呼出窗口时保留上一次的搜索 (输入、文件搜索模式和选中的行), 文字全选: `Enter` 再执行一次; 直接输入或按 `Backspace` 开始新的搜索 (文件搜索也会退出); 按 `空格` 开始新的文件搜索。从 2.x 升级时沿用 `KeepInput` |
| KeepLastQueryMinutes | 5 | 打开 `KeepLastQuery` 时, 上一次的搜索只保留这么多分钟; 超过以后呼出窗口, 搜索框是空的。`0` = 不限 |
| ShowTips | 1 | 轮换显示使用提示, 用灰色文字显示在空搜索框里 |
| StatusBar | 1 | 搜索窗口底部的状态栏 (有结果时显示: `Enter` 和 `→` 做什么); 0 = 不显示 |
| Placeholder | "" | 空搜索框里的灰色文字; 空 = 默认的 "ALTRun 搜索", 只写空格 = 什么都不显示 (有使用提示时不显示) |
| ShowPinned | 1 | 空搜索框先列出置顶的项目 (`Features.Recent.Pinned`) |
| ShowFrequent | 0 | ... 再列出打开次数最多的项目 (至少打开过两次), 最多 `FrequentCount` 个 ([详细](Recent-zh#常用的项目)) |
| FrequentCount | 5 | 勾了 `ShowFrequent` 时最多显示几个常用的项目 |
| ShowRecent | 0 | ... 再列出最近打开的项目, 最多 `RecentCount` 个。2026.11.13.13 以前的设置文件没有这个键: `RecentCount` 大于 0 时算勾上; `Features.Recent.Enabled` 为 0 (原来功能页的开关) 时两个都不勾 |
| RecentCount | 5 | 勾了 `ShowRecent` 时最多显示几个最近打开的项目 |

## Keyboard 键盘
偏好设置 → 键盘 (`SwitchToRunning` 在 搜索窗口 页)。设置版本 6 及以前在 `General` 里。

| 键 | 默认 | 说明 |
|---|---|---|
| CapsLock | 空 | 和 Mac 一样: `Layout` = 按一下 CapsLock 切换到下一个输入法 (和 `Win+Space` 一样), `Mode` = 切换输入法的中 / 英模式; 按住 0.3 秒才开 / 关大写锁定。空 = CapsLock 照常。见 [CapsLock 切换输入法](Hotkeys-zh#capslock-切换输入法) |
| CapsLockNotify | 1 | 开 / 关大写锁定时显示 "大写锁定: 开 / 关" 的提示; 0 = 不显示 |
| CapsLockElevated | 0 | 1 = CapsLock 切换在管理员权限的窗口里也生效: 用计划任务以管理员身份运行一个小助手 (和 Quick Switch 的 `AdminDialogs` 共用), ALTRun 本身还是普通权限。见 [CapsLock 切换输入法](Hotkeys-zh#capslock-切换输入法) |
| SwitchToEnglishInput | 0 | 显示搜索窗口时切换到英文: 0 = 不切换, 1 = 英语 (美国) 键盘 (只在已经装好的输入法之间切换, 不会添加新的键盘布局), 2 = 当前输入法的英文模式 (输入法不变, 关掉它的中文) |
| RestoreInput | 1 | 打开 `SwitchToEnglishInput` 时, 窗口隐藏后切回原来的输入法或中 / 英模式 (1 时: Windows 设置了每个应用窗口各用各的输入法时不需要, 也不会切换; 切回的是简体中文输入法时, 前台窗口再设成微软拼音设置里的默认模式 (中文或英文), 不管窗口是怎么关闭的) |
| SpaceToRun | 0 | 已输入文字时按空格执行选中项, `Shift+空格` 输入空格 |
| SwitchToRunning | 0 | 1 = 在已经有窗口的程序上按 `Enter` 切换过去, `Shift+Enter` 再开一个 (偏好设置 → 搜索窗口 → 行为 → "回车切换到已在运行的程序"; 见 [窗口切换](Window-Switching-zh#程序已在运行时切换过去)); 0 = 再启动一次 |
| TabKey | `"Complete"` | 搜索窗口里 `Tab` 的作用: `"Complete"` 自动补全 (文件夹: 进入浏览); `"Next"` 选下一个结果 (`Shift+Tab` 上一个, 到头后循环), `Ctrl+Tab` 自动补全 |
| HistorySize | 30 | 记住多少条最近的搜索 (`Ctrl+↑` / `Ctrl+↓`, [`hs`](Usage-zh#搜索历史)) |

## Appearance 外观
偏好设置 → 外观, 分成两个标签: **主题** (主题列表, 以及制作、导入和查找自定义主题的按钮) 和 **大小和位置** (窗口宽度、显示结果行数、显示密度、显示在哪个屏幕、记住位置、淡入淡出)。

![偏好设置 → 外观 → 大小和位置](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-appearance-size.png)

| 键 | 默认 | 说明 |
|---|---|---|
| Theme | `System` | 主题名, 见 [主题](Themes-zh); `System` 跟随 Windows 的深 / 浅色 |
| Density | `Normal` | 显示密度, 对任何主题都有效: `Comfortable` 宽松 (主题本来的大小) / `Normal` 常规 / `Compact` 紧凑, 见 [主题](Themes-zh#显示密度)。从旧版本升级时是 `Comfortable` (保持原来的大小) |
| Width | 700 | 搜索窗口宽度 (像素, 按屏幕缩放; 最小 450) |
| VisibleRows | 8 | 最多显示几行结果 (1~9) |
| ShowOn | `Mouse` | 搜索窗口显示在哪块屏幕: `Mouse` 鼠标所在 / `Primary` 主屏幕 / `Active` 当前窗口所在. 从搜索窗口打开的偏好设置和对话框 (例如新建自定义命令), 显示在搜索窗口所在的屏幕; 从托盘图标打开的偏好设置, 显示在鼠标所在的屏幕; 搜索窗口没有打开时用热键打开的, 显示在当前窗口所在的屏幕 |
| Fade | 0 | 显示和隐藏搜索窗口时淡入淡出 (淡入约 120 ms 到主题的透明度, 淡出约 100 ms); 窗口照样马上获得焦点, 不影响打字 |
| RememberPosition | 0 | 拖动搜索窗口 (按住输入框四周的空白处) 后记住位置 |
| Position | `{"X": 500, "Y": 200}` | 记住的位置, 在屏幕工作区里的千分比: X 0 = 最左, 1000 = 最右; Y 是窗口上沿离顶部的比例。默认 = 水平居中、离顶部 20% |

## Features 搜索功能
每个功能都有 `Enabled` (1 = 开启)。

偏好设置 → 功能, 分三个标签: **打开或关闭** (每个功能一行, 带简短说明; "大字显示" 和 "Windows 右键菜单" 属于操作面板), **书签和窗口** (书签, 浏览器历史记录, 窗口和菜单搜索的关键字, 书签和窗口的 "普通搜索里也显示", 其他浏览器) 和 **终端和系统** (终端前缀和终端程序, 执行系统命令前确认, Windows 设置页面, 隐藏窗口后的提示, 已删除的命令). 功能关闭时, 它的选项变灰. 应用, 文件搜索, 网页搜索, 计算器, 剪贴板历史, 文字片段, 脚本和截图有自己的页面.

![偏好设置 → 功能 → 打开或关闭](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-features.png)

![偏好设置 → 功能 → 书签和窗口](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-features-windows.png)

![偏好设置 → 功能 → 终端和系统](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-features-system.png)

### Applications 应用
| 键 | 默认 | 说明 |
|---|---|---|
| Folders | 开始菜单 (当前用户 / 所有用户)、桌面 (当前用户 / 公共) | 索引的文件夹, 可以用 [路径变量](Custom-Commands-zh#路径里可以用的变量) |
| FileTypes | `*.lnk` `*.exe` `*.url` `*.appref-ms` | 索引的文件类型 |
| Depth | 3 | 子文件夹深度 |
| Exclude | `i)(uninstall\|卸载\|readme\|help\|documentation)` | 名称匹配这个正则的不收录 |
| Hidden | `[]` | 在搜索结果里按 `Ctrl+Del` 删除的应用路径, 删掉一行即可恢复 |
| StoreApps | 1 | 包含应用商店应用 |
| MatchPinyin | 1 | 中文名称按拼音首字母匹配 |

索引靠监视 `Folders` 自动更新: 有快捷方式新增、删除、改名, 几秒后就在后台静默重建 (两次至少隔 1 分钟), 不弹通知, 搜索窗口打开时暂停; 偏好设置里改了 `Folders`、`FileTypes`、`Exclude` 或 `Depth`, 点 "应用" 后也会重建; 另外缓存超过 1 小时也重建 (兜底)。应用商店应用不在这些文件夹里, 最多每小时扫一次

### Snippets 文字片段
| 键 | 默认 | 说明 |
|---|---|---|
| Keyword | `snip` | 只搜索片段的关键字 |
| Hotkey | (无) | 打开搜索窗口并列出全部片段的热键 (偏好设置 → 文字片段 → 搜索和粘贴) |
| SearchText | 1 | 也搜索正文 (至少输入 3 个字符, 每个词都要出现; 只有正文匹配的排在后面) |
| PasteMode | `Auto` | `Auto` = 100 个字符以内的单行文字直接输入, 其它用剪贴板; `Clipboard` = 剪贴板 + Ctrl+V; `Type` = 逐字输入。Windows 7 / 8 / 8.1 的控制台总是逐字输入 ([粘贴方式](Snippets-zh#粘贴方式)) |
| PasteDelay | 300 | 粘贴后等待多少毫秒再还原剪贴板 ("还原剪贴板"; [什么时候要加大](Snippets-zh#粘贴方式)) |
| AutoExpand | 1 | 在任何程序里输入 前缀 + 关键字 自动展开 |
| ExpandPrefix | `;` | 自动展开的前缀 |
| ExpandExclude | `["ahk_exe mstsc.exe", "ahk_exe ToDesk.exe", "ahk_exe SunloginClient.exe", "ahk_exe AnyDesk.exe", "ahk_exe TeamViewer.exe", "ahk_exe rustdesk.exe", "ahk_exe KeePass.exe", "ahk_exe KeePassXC.exe"]` | 这些窗口里不自动展开 (每一项: `ahk_exe`、`ahk_class` 或标题的一部分); 密码输入框里总是不展开 |
| ExpandExcludeOff | `[]` | 在偏好设置里加过, 后来取消勾选的窗口: 留在那里, 不起作用 |

### Clipboard 剪贴板历史
| 键 | 默认 | 说明 |
|---|---|---|
| Keyword | `clip` | 关键字 |
| Hotkey | `^!c` | 直接打开剪贴板历史的热键 |
| MaxItems | 200 | 保存多少条 |
| KeepDays | 0 | 这么多天 (0 到 3650) 没有再复制或粘贴过的条目自动删除, 置顶的除外; 0 = 不删, 见 [剪贴板历史](Clipboard-zh#几天后自动删除) |
| MaxItemLength | 100000 | 超过这么多字的内容不记录 |
| Persist | 1 | 保存到磁盘 (`ClipboardHistory.json`, 超过 4000 字的条目和图片单独存在 `Clipboard\` 文件夹; 存在哪里见 `LocalFiles`); 0 = 只在内存里 |
| LocalFiles | 2 | 剪贴板历史存在哪里 (偏好设置 → 剪贴板历史 → 保留和保存 → "保存位置"); 本机 = `%LOCALAPPDATA%\ALTRun`, 不跟着同步盘或 U 盘里的 Data 文件夹走。**2** = 全部只存本机 (`ClipboardHistory.json` 和 `Clipboard\` 文件夹): 剪贴板历史完全不离开这台电脑。**1** = 只有图片和很长的条目 (`Clipboard\` 文件夹) 只存本机: Data 在 OneDrive 等同步盘里时, 复制图片不会触发上传; `ClipboardHistory.json` 仍在 Data 里照常同步, 另一台电脑上没有对应文件的图片 / 长条目不显示 (2026.11.09 以前的默认值, 那时的设置文件保持不变)。**0** = 都放在 Data 文件夹 (例如放在 U 盘里随身带)。改了之后, 下次启动时自动把文件从原来的位置搬过去; 两边都有时 (例如同步盘里另一台电脑的历史) 不覆盖, 用新位置的 |
| Images | 1 | 也记录图片 (存成 PNG); 需要 `Persist = 1` |
| MaxImages | 50 | 最多保存多少张图片, 超过时先删最早的 |
| FillThumbnails | 1 | 图片缩略图 (复制的图片和图片文件) 填满图标方格, 裁出中间部分; 0 = 缩小显示整张图 |
| MergeDoubleCopy | 0 | 1 = 快速按两次 `Ctrl+C` 时把这次复制的文字接到上一条后面 |
| ShowSnippets | 0 | 1 = 剪贴板历史 (`clip`、它的热键) 也列出匹配的文字片段, 排在剪贴板条目后面 |
| IgnoreApps | KeePass、KeePassXC、1Password、Bitwarden | 不记录这些程序复制的内容 (进程名) |
| IgnoreAppsOff | `[]` | 在偏好设置里加过, 后来取消勾选的进程名: 留在那里, 不起作用 |

### Calculator 计算器
| 键 | 默认 | 说明 |
|---|---|---|
| Decimals | 10 | 计算结果最多保留几位小数 (0-15, 末尾的 0 不显示), 见 [计算器](Calculator-zh) |
| StructuralCalc | 0 | 结果下方附带梁主筋 / 配筋面积计算, 见 [计算器](Calculator-zh) |
| RmbUppercase | 0 | 每个计算结果下方附带人民币大写金额, 见 [人民币大写金额](Calculator-zh#人民币大写金额) |
| RebarCover | 40 | 结构计算: 保护层 (mm, 每边) |
| MaxBarSpacing | 300 | 结构计算: 主筋最大间距 (mm) |
| BarSizes | `[13, 16, 20, 25, 32]` | 结构计算: 配筋面积那一行列出的钢筋直径 (mm) |
| BarPrefix | `H` | 结构计算: 钢筋代号前缀 (`T`、`Y`、`Φ`...) |
| Currency | 0 | 货币换算 (`100 usd to sgd`), 每天从 frankfurter.dev 下载汇率, 见 [单位和货币换算](Calculator-zh#单位和货币换算) |
| History | 0 | 记住用到结果的计算 (`Data\CalcHistory.json`, 最多 50 条), 见 [计算历史](Calculator-zh#计算历史) |
| HistoryCount | 3 | 结果下面显示几条历史 (1-50); 只输入 `=` 列出全部 |

### Bookmarks 浏览器书签
| 键 | 默认 | 说明 |
|---|---|---|
| Keyword | `bm` | 只搜书签的关键字 |
| InDefaultResults | 1 | 直接输入名称时也显示匹配的书签 (排在应用和命令后面, 最多 8 条) |
| BrowserFolders | `[]` | 其他浏览器: 便携版或其他基于 Chromium 的浏览器的 User Data (或用户配置) 文件夹, 书签和浏览器历史记录都包括它们的配置。可以用变量, 相对路径从 ALTRun 所在的文件夹算起。见[便携版和其他浏览器](Bookmarks-zh#便携版和其他浏览器) |

偏好设置 → 功能 → 书签和窗口 里也能改. 读 Chrome、Edge、Brave、Vivaldi 所有用户配置的书签; Firefox 的书签存在 SQLite 数据库里, 暂不支持。

### BrowserHistory 浏览器历史记录
| 键 | 默认 | 说明 |
|---|---|---|
| Keyword | `h` | 搜索浏览器历史记录的关键字 (`h 关键词`; `h ` 列出最近访问的网页), 只在输入关键字时才搜 |

偏好设置 → 功能 → 书签和窗口 里也能改. 见 [浏览器历史记录](Bookmarks-zh#浏览器历史记录)。

### SearchHistory 搜索历史
| 键 | 默认 | 说明 |
|---|---|---|
| Keyword | `hs` | 搜索以前的搜索的关键字 (`hs 关键词`; `hs ` 列出全部). 记住多少条: `Keyboard.HistorySize` |

关键字在 偏好设置 → 键盘, 开关在 偏好设置 → 功能. 见 [搜索历史](Usage-zh#搜索历史).

### Scripts 脚本扩展
| 键 | 默认 | 说明 |
|---|---|---|
| Keyword | `script` | `script 备份` 只搜脚本, `script ` 列出全部脚本 (只输入 `script` 不带空格时, 照常显示名字里有这个词的命令) |
| Folder | `""` | 脚本文件夹; 空 = 下面说的默认位置。可以用 `%环境变量%`, 相对路径从程序目录算起 (偏好设置 → 脚本 → 文件夹和搜索 → 文件夹) |
| Subfolders | `0` | 1 = 子文件夹里的脚本也读, 最多往下三层; 不读 `Lib`, `node_modules`, `venv` 和以 `.` 或 `_` 开头的文件夹 (偏好设置 → 脚本 → 文件夹和搜索 → "包括子文件夹"; 见 [脚本扩展](Scripts-zh#自己的脚本)) |

脚本放在程序目录的 `Scripts\` 里 (程序目录不能写入时在 `%APPDATA%\ALTRun\Scripts\`), 写法见 [脚本扩展](Scripts-zh)。

### Recent 置顶、常用和最近使用
空搜索框显示什么: `Window.ShowPinned`、`Window.ShowFrequent`、`Window.FrequentCount`、`Window.ShowRecent`、`Window.RecentCount`。`Enabled` 不在偏好设置里了, 保持 1。

| 键 | 默认 | 说明 |
|---|---|---|
| Pinned | `[]` | 置顶到空搜索框的项目 (在操作面板里置顶 / 取消, 不用手动改) |

最近打开的项目记在 `Data\Knowledge.json` 里, 见 [置顶、常用和最近使用](Recent-zh)。

### Windows 切换窗口
| 键 | 默认 | 说明 |
|---|---|---|
| Keyword | `w` | 只搜已打开的窗口的关键字; 只输入 `w ` 列出全部窗口 |
| InDefaultResults | 1 | 直接输入时也显示标题匹配得好的窗口 (排在应用和命令后面, 最多 3 个) |
| HideNotice | 1 | 1 = [隐藏窗口](Window-Switching-zh#隐藏窗口) 后提示已隐藏, 以及输入什么可以重新显示; 0 = 只有没有隐藏成功时才提示 |

偏好设置 → 功能 → 书签和窗口 里也能改; `HideNotice` 在 终端和系统 标签 (**隐藏窗口后提示**). 只列出任务栏上能看到的窗口 (不包括工具窗口、对话框、别的虚拟桌面上的窗口和 ALTRun 自己的窗口)。

### WebSearch 网页搜索
| 键 | 说明 |
|---|---|
| Engines | 搜索引擎列表, 每一条 `{ "Id", "Keyword", "Title", "Url", "Icon" }`, `Keyword` 可以写几个, 用逗号分隔 (例如 `"g, ㅎ"`). `Url` 里的 `{query}` 替换为输入的文字. 写成 `{query\|天气}` 时有默认值: 输入关键字加空格, 不输入搜索词就搜索 "天气"; 默认值写成 `clipboard` (`{query\|clipboard}`) 时搜索剪贴板里的文字, 自带的引擎都是这样写的 (从旧版本升级时, 网址还是原来默认值的自带引擎会自动换成这样); 默认值为空 (`{query\|}`) 时直接打开网址, `{query}` 换成空. 自定义命令的规则相同. 写几行网址 (每行一个, 文件里是 `\n`) 时搜索一次全部打开 (最多 10 个; 只有网页搜索可以). `Icon` (可选): 结果的图标, `.ico`, `.png` 或 `.exe` 文件, 相对路径从 Data 文件夹算起 (例如 `Icons\jira.png`). 在编辑窗口里用名称一行最右边的图标按钮设置 (选择图标文件... / **下载网站图标**: 访问网址所在的网站一次, 把它的图标存到 `Data\Icons`), 见 [网页搜索](Web-Search-zh#添加和修改). 留空 = 自带的图标 (默认的几个引擎都有) 或浏览器的图标 |
| Fallbacks | 没有任何结果时显示的兜底项: 引擎的 Id, 或 `files` (文件搜索)。默认 `["google", "files", "bing"]` |

### FileSearch 文件搜索
见 [文件搜索](File-Search-zh#设置)。

### Terminal 终端
| 键 | 默认 | 说明 |
|---|---|---|
| Prefix | `>` | 前缀 |
| Shell | `cmd` | `cmd` / `powershell` / `pwsh` / `wt` |

### Help 速查表
| 键 | 默认 | 说明 |
|---|---|---|
| Enabled | 1 | 输入 `?` 显示所有输入语法和快捷键 |

### LargeType 大字显示
| 键 | 默认 | 说明 |
|---|---|---|
| Enabled | 0 | `Ctrl+L` 和操作面板里的 "大字显示"。新安装默认关; 从 2026.10.19.15 以前的版本升级的保持打开 |

### ContextMenu Windows 右键菜单
| 键 | 默认 | 说明 |
|---|---|---|
| Enabled | 0 | 文件、文件夹、应用和自定义命令的操作面板里的 "Windows 右键菜单": 资源管理器里右键时的那个菜单, 见 [操作面板](Usage-zh#操作面板)。其它软件加的菜单项和在资源管理器里一样, 是在 ALTRun 里运行的: 有问题的菜单项可能让 ALTRun 卡住或退出 |

### System 系统命令
| 键 | 默认 | 说明 |
|---|---|---|
| ConfirmActions | 1 | 关机, 重启, 注销, 休眠, 清空回收站前确认 |
| SettingsPages | 1 | 也搜索 Windows 设置的页面 (显示、蓝牙、WLAN、默认应用、Windows 更新等 40 多个, 打开 `ms-settings:` 对应的页面) |
| Hidden | `[]` | 在搜索结果里按 `Ctrl+Del` 删除的内置命令的 Id (例如 `"Printers"`), 删掉一项即可恢复 |

## Extensions 扩展功能
见 [扩展功能](Extensions-zh)。

| 节点 | 键 |
|---|---|
| QuickSwitch | 见 [对话框快速跳转](Quick-Switch-zh) 和 [对话框文件夹面板](Quick-Switch-Panel-zh) |
| AutoDate | 见 [一键加日期](Date-Stamp-zh) |
| TypeToSearch | `Enabled` (默认 0): 见 [打字即搜](File-Search-zh#搜索当前文件夹) (打字打开 [打字即搜面板](File-Search-zh#打字即搜面板)) |

## 列表
```jsonc
"Hotkeys": [
  { "Key": "^!#v", "Action": "PastePlain", "WinTitle": "" },
  { "Key": "^!f", "Action": "Search", "SearchText": "folder {selection}", "WinTitle": "" },
  { "Key": "^!t", "Action": "TerminalHere", "WinTitle": "ahk_class CabinetWClass" },
  { "Key": "^r", "Action": "RebuildIndex", "WinTitle": "ALTRun" },
  { "Key": "^!n", "Action": "custom:k3x9a2mq", "WinTitle": "" }
],
"CustomCommands": [
  { "Id": "k3x9a2mq", "Title": "Desktop", "Type": "Folder", "Target": "A_Desktop", "Arguments": "", "Keyword": "" },
  { "Title": "IP Configuration", "Type": "Command", "Target": "cmd.exe", "Arguments": "/k ipconfig /all", "Keyword": "ipconfig" },
  { "Title": "ERP order", "Type": "Url", "Target": "https://erp.example.com/order?id={query}", "Arguments": "", "Keyword": "erp", "ContentTypes": "PO" },
  { "Title": "ALTRun on GitHub", "Type": "Url", "Target": "https://github.com/zhugecaomao/ALTRun", "Arguments": "", "Keyword": "", "Icon": "Icons\\github.com.png" }
],
"ContentTypes": [
  { "Name": "PO", "Kind": "Text", "Pattern": "^PO\\d{8}$" },
  { "Name": "PDF", "Kind": "File", "Pattern": "pdf, docx", "OpenCommand": "k3x9a2mq" }
],
"Snippets": [
  { "Name": "Today's date", "Keyword": "today", "Text": "{date}", "AutoExpand": 1 }
]
```
字段说明见 [自定义命令](Custom-Commands-zh#字段)、[文字片段](Snippets-zh) 和 [自定义热键](Hotkeys-zh)。

自定义命令 `Target` / `Arguments` 里的 `{query}` 和网页搜索网址的规则一样: `{query|默认值}`, `{query|clipboard}` 和 `{query|}` 给出关键字后面没有输入时用的默认值. 见 [带参数的命令](Custom-Commands-zh#带参数的命令-query). 自定义命令还可以写 `{query1}` ... `{query9}`, 换成文字里的各个词 (见 [多个参数](Custom-Commands-zh#多个参数-query1-query2)).

`Icon` (自定义命令, 可选): 命令自己的图标, `.ico` / `.png` / `.exe` 等文件; 相对路径从 Data 文件夹算起 (文件里的 `Icons\\github.com.png` 就是 `Data\Icons\github.com.png`)。没有这一项时用目标的图标。在编辑窗口里用图标按钮设置, 见 [自定义命令](Custom-Commands-zh#图标)。

`Id` (自定义命令、文字片段、同步任务): 8 位 `a-z 0-9`, 由 ALTRun 生成, 在同一个列表里不重复。改名或改目标时不变: 热键按它运行自定义命令 (`"Action": "custom:<Id>"`), 学到的排序和最近使用也跟着它。不要手动改; 手动添加的条目不用写 (ALTRun 读取时会补上)。缺少或重复的会换成新的。

## Data 文件夹
数据文件夹在哪里、里面每个文件是什么、能不能删、怎样备份, 见 [数据文件](Data-Files-zh)。
