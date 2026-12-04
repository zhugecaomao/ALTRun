[English](File-Search) · **中文**

# 文件搜索

## 怎样搜索文件
普通搜索只显示应用, 命令, 片段等, **不会**混进全盘的文件 (避免 `NIRMALA.TTF` 这类无关文件). 要搜文件时:

- **空格**: 在空的搜索框里先按 `空格`, 输入框出现灰色的 "搜索文件...", 再输入名称. 已经输入了文字时, 把光标移到最前面 (`Home`) 再按 `空格`, 文字保留并改用文件搜索. 输入框为空或光标在最前面时按 `Backspace` 回到普通搜索. 和 Alfred 的 Quick File Search 一样
- **`file 报告`**, **`open 报告`**, **`find 报告`** 或 **`'报告`**: 效果相同
- **只搜文件夹**: **`folder 预算`** (关键字可以在 偏好设置 → 文件搜索 → "文件夹搜索关键字" 修改); 文件搜索模式里也可以输入 `folder 预算`. 有 Everything 时相当于 Everything 的 `folder:预算`

- **最近打开的文件**: **`recent 报告`** 搜最近在任何程序里打开过的文件和文件夹 (Windows 的 "最近使用的项目"), 最新的在前, 本地和网络上的都有; 只输入 **`recent `** (后面不跟文字) 列出最新的几个. 直接读 Windows 的 "最近使用的项目" 文件夹, 不需要 Everything, 也不用内置索引 (Everything 默认搜不到这些: 偏好设置 → 搜索来源 → "过滤条件" 里排除了 `\AppData\`). 关键字可以在 偏好设置 → 文件搜索 → "最近文件关键字" 修改; 文件搜索模式里也可以输入 `recent 报告`. 网络上的文件不去访问网络, 网络慢或断开时列表也不会卡住
- **按类型搜索** (和 Listary 的筛选一样): **`doc 报告`** 只搜文档, 还有 `pic` 图片, `video` 视频, `audio` 音频, `zip` 压缩包, `exe` 程序, `cad` (dwg / dxf / dgn / rvt / ifc / skp...). 文件搜索模式里也可以输入 `doc 报告`. 关键字和扩展名在 偏好设置 → 文件搜索 → "文件类型" → **编辑...** 里修改, 每行一个 `关键字 = 扩展名 扩展名 ...` (设置页上那一行只显示关键字). 有 Everything 时相当于 `ext:doc;docx;...`
- 按修改日期找可以直接写 [Everything 的语法](#everything-搜索语法), 例如 `空格` + `dm:today 报告`, `dm:thisweek`

关键字后面要有空格才进入文件搜索: 只输入 `folder`, `open`, `recent`, `doc` 时, 名字里带这个词的命令, 应用照常显示, 另有一行这个关键字的提示. 名字以这个词开头的应用和命令 (例如 `doc` 对应的 Docker) 排在提示前面, 按 `Enter` 照样打开它们; 没有的话提示排第一. 在提示上按 `Enter`, `Tab` 或双击, 补全成关键字加空格 (例如 `recent `). 关键字还没输完整时 (至少 3 个字母, 例如 `fol`, `rec`, `vid`), 提示显示在列表最后.

结果按名称的匹配程度排序: 完全相同 > 名称开头 > 单词开头 (例如 `2026-Budget`) > 包含 (例如 `NewBudget`); 同样的匹配程度, 文件夹排在文件前面, 再按修改时间 (新的在前). 用 Everything 时, ALTRun 先取 Everything 的前 300 条结果再排序, 所以名称最匹配的文件夹不会因为不是最近修改的而漏掉.

Everything 的搜索语法可以直接用, 原样交给 Everything: 例如 `空格` + `folder:预算 2024`, `ext:pdf 报告`, `path:Projects 报告` (见 [Everything 搜索语法](#everything-搜索语法)).

最多显示 30 条; 没有结果时可以一键在 Everything 或 Windows 搜索里继续找. 普通搜索一条结果都没有时, 最后也会给出 "搜索文件" 的兜底项.

想不按空格, 普通搜索时也显示文件: 在 偏好设置 → 文件搜索 勾选 "普通搜索时也显示匹配的文件和文件夹". 文件显示在应用和命令下面, 最多 6 条 ("普通结果里的文件数"), 输入 2 个字以后才开始找 ("最少字数"). "匹配方式" 决定哪些文件名算匹配:

- **文件名开头或词的开头** (默认): `budget` 能找到 `2026-Budget.xlsx`, `udge` 找不到. 短输入不会带出一长串无关的文件
- **文件名包含**: `udge` 也能找到, 和文件搜索一样. 适合内置索引只包括自己文件夹的情况 (偏好设置 → 搜索来源); 用 Everything 搜整个硬盘时, 短输入可能带出很多无关文件

![偏好设置 → 文件搜索](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-filesearch.png)

常用的文件夹更适合加为 [自定义命令](Custom-Commands-zh): 自定义命令也按目标的文件夹名匹配, 普通搜索就能找到.

![文件搜索](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/files.png)

![按类型搜索: doc report](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/filetype.png)

`Enter` 打开, `Ctrl+Enter` 在文件管理器中显示, `Alt+Enter` 复制路径, `→` 更多操作 (打开方式, 复制 / 剪切文件, 复制 / 移动到 TC 当前的文件夹, 在此处打开终端, 属性, 移到回收站...), 见 [操作面板](Usage-zh#操作面板).

为文件的内容类型 (例如 `Markdown` = `md, markdown`) 设置的自定义命令排在它的操作面板里 "打开" 的后面, 这个类型的 **打开 (回车)** 还可以指定按 `Enter` 时用哪条命令打开, 类似 Total Commander 的内部关联: Windows 不认识这类文件时 (例如便携环境) 很有用. 见 [内容类型](Content-Types-zh#用自己选的程序打开某类文件).

### 文件类型和扩展名

| 关键字 | 扩展名 |
|---|---|
| `doc` 文档 | `doc docx xls xlsx xlsm csv ppt pptx pdf txt md rtf odt ods` |
| `pic` 图片 | `jpg jpeg png gif bmp tif tiff webp svg ico heic` |
| `video` 视频 | `mp4 mkv avi mov wmv flv webm m4v` |
| `audio` 音频 | `mp3 wav flac aac m4a ogg wma` |
| `zip` 压缩包 | `zip rar 7z tar gz tgz bz2 xz iso` |
| `exe` 程序 | `exe msi bat cmd ps1 lnk` |
| `cad` CAD 文件 | `dwg dxf dgn dwf rvt ifc skp` |

这是默认值, 修改方法见上面. 扩展名前的点可以省略, 也可以用逗号或分号分隔; 没有 `=` 的行不算.

## 在 Everything 里继续找
ALTRun 只显示一个短列表, 用来快速打开. 要按大小或日期筛选, 排序, 或者翻看很多结果时, 把搜索交给 Everything 自己的窗口:

- 在搜索窗口按 **`Ctrl+F`**: 不管选中哪一行, 都把输入的内容交给 Everything. 文件搜索模式和普通搜索都可以用
- 文件搜索找到的文件或文件夹, 操作面板 (`→` 或右键) 里有 **"在 Everything 中搜索 '...'"**
- 文件搜索的最后一行, 和以前一样

关键字会换成 Everything 的语法, Everything 里看到的是同一类结果:

| 输入 | Everything 里搜索 |
|---|---|
| `空格` + `塔楼 平面`, `'塔楼 平面`, `find 塔楼 平面` | `塔楼 平面` |
| `folder 预算` | `folder:预算` |
| `doc 报告` | `ext:doc;docx;pdf;... 报告` (这类文件的扩展名) |
| `报告` (普通搜索) | `报告` |
| 什么都没输入 | 打开 Everything 的窗口 |

- Everything 在常见的安装位置找 (Program Files, `%LocalAppData%\Everything`, ALTRun.exe 旁边); 装在别处时设置 **EverythingPath** (见 [设置](#设置)). Everything 不用先运行, 会自动启动
- 没有 Everything 时, `Ctrl+F` 和面板里的这一项改用 Windows 搜索 (`folder 预算` 换成 `kind:folder 预算`)
- 输入里的引号会去掉, Everything 的命令行不能带引号

## Everything 搜索语法
Everything 运行时, 文件搜索原样交给它 (通过 IPC): ALTRun 不解析这些语法, 内置索引也不支持. 在文件搜索模式里输入 (先按 `空格`, 或用 `file ` 等关键字). 最常用的:

| 语法 | 作用 | 例子 |
|---|---|---|
| 空格 | 都要匹配 (AND) | `报告 2024` |
| `\|` | 任一匹配 (OR) | `报告 \| 发票` |
| `!` | 排除 | `报告 !草稿` |
| `< >` | 分组 | `<报告 \| 发票> 2024` |
| `" "` | 带空格或特殊字符的词组 | `"年度 报告"` |
| `*` `?` | 通配符, 匹配整个文件名 | `*.pdf`, `报告??.docx` |
| `file:` / `folder:` | 只搜文件 / 文件夹 | `folder:预算` |
| `ext:` | 扩展名, 多个用 `;` 分隔 | `ext:pdf;docx 报告` |
| `path:` | 连文件夹路径一起匹配 | `path:Projects 报告` |
| `size:` | 大小, 可用 `<` `>` 或范围 `..` | `size:>100mb`, `size:10mb..50mb` |
| `dm:` / `dc:` | 修改 / 创建日期 | `dm:today`, `dm:thisweek`, `dm:last7days`, `dm:2026-07-01..2026-07-31` |
| `content:` | 文件内容: 慢, 和别的条件一起用 | `ext:txt content:发票` |
| `regex:` | 正则表达式 | `regex:^报告.*\.pdf$` |

Everything 自己的 `doc:` 等宏用的是 Everything 的列表; ALTRun 的 `doc 报告` 用上面的扩展名. Everything 1.5 还有很多函数和修饰符 (例如 `start-with:` / `end-with:`, 也可以写 `startwith:` / `endwith:`, 图片宽高, 媒体时长), 有些在 1.4 里不能用. 日期也一样: `dm:last7days` 和 `dm:thisweek` 两个版本都能用, 更短的 `dm:7days` 和 `dm:pastweek` 只有 1.5 能用. 完整说明 (按 Everything 1.5 写): [Search Syntax](https://www.voidtools.com/support/everything/search_syntax/), [Search Functions](https://www.voidtools.com/support/everything/search_functions/), [Search Modifiers](https://www.voidtools.com/support/everything/search_modifiers/).

## 浏览文件夹
在搜索框里输入路径, 列出这个文件夹里的内容 (文件夹在前), 路径最后一段用来过滤:

![浏览文件夹: 输入路径, Tab 进入, 输入几个字筛选, Backspace 返回上一级](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-browse.png)

| 输入 | 结果 |
|---|---|
| `C:\` `D:\Projects\` | 这个文件夹里的全部内容 |
| `D:\Projects\rep` | 名称和 `rep` 匹配的 (和普通搜索一样的模糊匹配), 后面是子文件夹里匹配的 (见下) |
| `~\` | 用户文件夹 (`C:\Users\你的名字`) |
| `%OneDrive%\` | 环境变量 |
| `\\server\share\` | 网络共享 |

`Tab` 进入选中的文件夹, `Backspace` 删掉一段回到上一级; 任何结果里的文件夹 (自定义命令, 文件搜索...) 也可以按 `Tab` 进入. `Enter` 打开, `→` 有文件的各种操作. 隐藏和系统文件不列出. `Insert` 可以标记多个文件一起复制, 移动或删除, 见 [快捷键](Usage-zh#快捷键).

### 搜索当前文件夹
路径后面输入两个字以上时, 文件夹自己的内容后面接着列出所有子文件夹里匹配的, 名称最匹配的在前, 第二行是它所在的文件夹: `D:\Projects\plan` 也能找到 `D:\Projects\2025\Q1\plan.xlsx`。名称里包含输入的每个词才算匹配 (`old pl` 能找到 `old plan.docx`)。中文名称也能用拼音首字母或全拼匹配 (`zb` 能找到 `周报.docx`; 用 Everything 时, 子文件夹里的要打开 Everything 自己的拼音选项)。只输入一个字时只过滤文件夹自己的内容。

- Everything 在运行: 由 Everything 在这个文件夹下面搜索 (和其他搜索一样快)。
- 没有 Everything: 输入第二个字时读取子文件夹, 接着输入的一分钟内不再重读。很大的文件夹最多读 0.3 秒 (最多 20000 项), 深处的有些可能找不到; 网络文件夹不读子文件夹 (只列它自己的内容)。隐藏和系统文件夹以及里面的内容不列出。

**搜索当前文件夹** (系统命令 `SearchHere`): 在资源管理器 (或 Total Commander、Directory Opus、Arke) 里打开 ALTRun 运行它, 或者给它设一个热键: 偏好设置 → 热键 → 添加, 动作 `SearchHere`, 窗口 `ahk_class CabinetWClass` (只在资源管理器里有效; 见 [热键](Hotkeys-zh))。ALTRun 打开时搜索框里是那个文件夹的路径, 接着输入就是在里面搜索。默认没有热键。

**打字即搜** (默认关闭; 偏好设置 → 打字即搜): 打开后, 在资源管理器窗口的文件列表里输入字母或数字 (包括 NumLock 打开时小键盘的数字), 就会在列表上打开打字即搜自己的小面板, 搜索框里是输入的字, 搜索这个文件夹, 和 Listary 一样 (见下面 [打字即搜面板](#打字即搜面板))。只在文件列表本身有效: 重命名时、地址栏或搜索框里、菜单打开时、按着 `Ctrl`、`Alt` 或 `Win` 时都不会。在 "此电脑" 里输入盘符字母会在那个盘上打开面板 (`q` → `Q:\`, 接着输入的字就在这个盘里搜), 因为资源管理器自己的打字跳转匹配的是盘的名称, 不是盘符; 其他键, 以及不存在或没准备好的盘 (没插卡的读卡器、没放光盘的光驱、没有响应的网络盘) 交给资源管理器。库等其他没有路径的文件夹交给资源管理器。打开后资源管理器自带的输入名称跳转不再可用。以管理员身份运行的资源管理器窗口里收不到按键, 除非 ALTRun 也以管理员身份运行。中文输入法在中文状态下第一个键先给了资源管理器, 请切到英文状态 (或者直接输入拼音, 按上面说的匹配); 面板里的搜索框不用输入法。

#### 打字即搜面板
在列表里打字 (资源管理器的文件列表, 或者打开了对应设置的标准列表, 见 [搜索列表](#搜索列表)) 时, 在列表右下角打开一个单独的小面板, 和 Listary 一样, 不用搜索窗口: 列表不被挡住, 搜索窗口里原来的内容也不变。打字和上下移动时, 面板上选中的结果在列表里也实时选中, 列表跟着面板走。

![资源管理器里打字即搜: 文件列表上的面板, 文件列表里选中了第一个匹配, 面板上选中子文件夹里的结果, 上面显示它的路径](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/typetosearch-explorer.png)

- 搜索框在列表的下边缘, 结果在它上面; 上面放不下时 (列表靠近屏幕顶部), 搜索框在列表的上边缘, 结果在下面。最多显示 8 行, 多了可以滚动。另一头那一行平时是按键提示, 选中子文件夹里的结果时显示它的完整路径。面板和列表一样宽, 320 到 420 像素 (100% 缩放时)。
- 结果是一个列表。资源管理器里先是这个文件夹自己的项目 (文件夹在前; 搜索框空着时全部列出), 从两个字起后面接着下面各层子文件夹里匹配的, 右边是它所在的文件夹 (比如 `2025\Q1`); 标准列表里是它的行, 右边是其他列。这个文件夹自己的最多列 50 个, 子文件夹里的最多 50 个; **在搜索窗口中打开** 有全部结果。匹配的字高亮。名称的匹配和搜索窗口一样: 首字母、中文名称的拼音, 子文件夹里要包含输入的每个词 (见上面)。
- 打字和上下移动时, 选中的结果在原窗口里实时选中: 资源管理器选中这一项 (子文件夹里的结果不在当前视图里, 资源管理器的选中项不变); 标准列表选中这一行。`Esc` 之后它保持选中。
- 搜索框不用输入法: 中文输入法在中文状态下, 输入的字母也直接进去, 中文名称用拼音匹配。

| 按键 | 作用 |
|---|---|
| `↑` `↓` `PgUp` `PgDn` | 选择结果, 原窗口里实时选中它。`↑` `↓` 到头后回到另一头, 翻页停在头尾 |
| `Enter` 或单击 | 资源管理器: 打开它: 文件用它的程序打开, 文件夹在那个窗口里进入 (窗口已经关了时在新窗口打开)。标准列表: 回到列表, 这一行已选中 |
| `Esc`、`✕` | 关闭面板, 回到原窗口, 结果保持选中。点别的地方也会关闭 |
| `•••` | **在搜索窗口中打开**: 在搜索窗口里做同样的搜索, 可以用全部操作 (`→`、`Insert` 标记等); **打字即搜设置...** |

**搜索当前文件夹** 还是照常打开搜索窗口 (平常的位置和大小), 搜索框里是这个文件夹或列表。

![偏好设置 → 打字即搜](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-typetosearch.png)

搜索窗口从 **资源管理器** 开始时 ("搜索当前文件夹", 或者面板里的 "在搜索窗口中打开"), `Enter` 不打开结果, 而是在那个窗口里显示它, 和 Listary 一样: 文件所在的文件夹在原来的标签页里打开并选中这个文件; 文件夹在那个标签页里打开。状态栏显示 "在资源管理器中显示"。`Shift+Enter` 打开文件, `Ctrl+Enter` 在新窗口或新标签页打开所在的文件夹, `→` 有全部操作。窗口已经关了时 `Enter` 照常打开; 资源管理器去不了那里时, 在新窗口打开所在的文件夹并选中文件。从 Total Commander、Directory Opus、Arke 开始时, `Enter` 暂时照常打开。

| 例子 | 结果 |
|---|---|
| 资源管理器在 `D:\Projects`, 运行 "搜索当前文件夹", 输入 `plan` | `D:\Projects` 里匹配 `plan` 的, 后面是子文件夹里的 |
| 选中 `D:\Projects\2025\Q1` 里的 `plan.xlsx`, 按 `Enter` | 资源管理器的标签页转到 `D:\Projects\2025\Q1` 并选中 `plan.xlsx` |
| 同样按 `Shift+Enter` | 打开 `plan.xlsx` |
| 打开 "打字即搜", 在 `D:\Projects` 的文件列表里输入 `wx` | 列表上打开面板, 搜索框是 `wx`: `微信笔记.txt` 排第一, 资源管理器里已选中它; 后面是更深的匹配, 右边是所在的文件夹 |
| 接着用 `↓` 选一个文件夹, 按 `Enter` | 资源管理器在原窗口里进入这个文件夹; 面板关闭 |
| 接着用 `↓` 选一个文件, 按 `Enter` | 用它的程序打开这个文件 |
| 打开 "打字即搜", 在 "此电脑" 里输入 `q` 再输入 `design` | 面板在 `Q:\` 上打开, 在那里搜索 `design` |
| 资源管理器显示 "此电脑" 或库时运行它 | 提示没有找到文件夹: 要有路径的文件夹才行 |

### 搜索列表

键盘焦点在一个**列表**里时, 同一个命令搜索这个列表, 和 Listary 一样: 环境变量、服务 (`services.msc`)、注册表编辑器的右边、事件查看器, 以及大多数老程序的列表。先点一下列表里的一行 (或用 Tab 移到列表上), 再按给 `SearchHere` 设的热键 (见上面)。ALTRun 打开时只有这个列表的行 (搜索框空着时显示前 1000 行), 状态栏显示 "正在搜索 ... 的列表"。

- 输入的字按名称 (第一列)、首字母 (`od` → `OneDrive`) 过滤, 中文名称可以用拼音首字母或全拼; 只在其他列 (显示在名称下面) 匹配的排在后面。
- `Enter` 回到原来的窗口并选中这一行 (只选中这一行、带焦点、滚动到能看到), 和点它一样; `→` 有复制、粘贴这一行的名称。如果这期间列表变了 (加了一行、重新排序), 按名称重新找到这一行; 找不到时提示。
- 最多读 5000 行 (更多时会提示), 每行最多 4 列。列表本身不会被改动或过滤。
- **在标准列表里打字即搜** (默认关闭; 偏好设置 → 打字即搜 → "在标准列表里启用打字即搜"): 打开后, 在这种列表里输入字母或数字, 不用热键就打开 [打字即搜面板](#打字即搜面板) 搜索这个列表的行, 输入的字已经在搜索框里, 和上面资源管理器里的打字即搜一样; 移动时列表里实时选中这一行, `Enter` 回到列表。打开期间输入的字不会丢。开启后列表自带的打字跳到某一行就不能用了, 所以下面有 **不搜索的窗口**: 这些窗口里的列表保留自己的打字跳转, 每行一个: `ahk_exe 程序.exe`、`ahk_class 窗口类名` 或者标题的一部分。一律不拦截的情况: 按着 `Ctrl`、`Alt` 或 `Win` 时、正在重命名某一行时、菜单打开时、ALTRun 自己的窗口、显示文件夹的列表 (资源管理器的文件列表, 它有上面单独的设置; 桌面; 老式打开 / 保存对话框)。读不到的列表 (以管理员身份运行的程序) 或空列表, 按键还给列表。

  ![在标准列表里打字即搜: 列表上的面板](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/typetosearch-list.png)
- 只支持标准列表 (类名 `SysListView32`)。用别的方式画的列表读不到: 资源管理器的文件列表 (那里搜索的是文件夹, 见上面; 资源管理器的文件列表是标准列表时 (不常见), 也照样搜索文件夹)、Windows 11 的任务管理器、WPF、WinUI 或基于浏览器的程序的列表。这时命令照旧做没有列表时的事。以管理员身份运行的程序的列表读不到, 除非 ALTRun 也以管理员身份运行; 会有提示。

| 例子 | 结果 |
|---|---|
| 打开环境变量, 点一下用户变量列表, 按热键, 输入 `java` | `JAVA_HOME`, 下面是它的值; `Enter` 在列表里选中它, 可以直接点 "编辑..." |
| 在服务里点一下列表, 按热键, 输入 `spool` | `Print Spooler` (描述里匹配), `Enter` 选中它 |
| 有中文名称的列表, 输入 `hjbl` | `环境变量`... |
| 焦点在地址栏或文本框里, 不在列表上 | 和以前一样搜索当前文件夹 (或提示没有找到文件夹) |
| 打开 "在标准列表里打字即搜", 在环境变量里点一下列表, 输入 `java` | 面板打开, 只有这个列表的行, 搜索框里是 `java`: `JAVA_HOME`, 列表里已选中它; `Enter` 回到列表 |
| 同上, **不搜索的窗口** 里有 `ahk_exe mmc.exe`, 在服务里输入 `p` | 服务自己的打字跳转: 选中第一个 P 开头的服务 |

## 数据来源
ALTRun 自动选择:

| 情况 | 搜索范围 |
|---|---|
| [Everything](https://www.voidtools.com/) 正在运行 | 通过 Everything 的 IPC 接口直接查询**全盘**, 结果即时; 不需要 `Everything64.dll` 或 `es.exe` |
| Everything 没有运行 | 内置索引: 在后台扫描 桌面, 文档, 下载 (深度 4 层, 最多 30000 项), 缓存在 `Data\FileIndex.bin`. 这些文件夹里有文件 / 文件夹新增, 删除, 改名时, 几秒后在后台重新扫描 (两次至少隔 5 分钟; 修改文件内容, 浏览器下载中的临时文件不算); 在偏好设置里改了索引的文件夹, 深度, 排除或最多条数, 点 "应用" 后也会在后台重新扫描 (扫完前旧索引照常可用); 另外默认每 60 分钟兜底扫描一次. ALTRun 启动时 Everything 正在运行的话, 内置索引不读也不扫描, 等 Everything 关掉, 真的要用时再读 |

偏好设置 → 搜索来源 页面顶部会显示 Everything 当前是否在运行.

推荐安装 Everything 并让它开机启动 (Everything 的 "选项 → 常规 → 开机启动"), 搜索范围和速度都更好.

## 设置

![偏好设置 → 搜索来源](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-searchsources.png)

偏好设置 → 文件搜索 (怎样开始搜索, 文件类型, 结果数量) 和 搜索来源 (Everything, 内置索引), 或 `ALTRun.json` → `Features.FileSearch`:

| 设置 | 默认 | 说明 |
|---|---|---|
| SpacePrefix | 1 | 在空的搜索框里按空格进入文件搜索模式 |
| InDefaultResults | 0 | 普通搜索时也显示匹配的文件和文件夹 |
| DefaultResultsLimit | 6 | 普通结果里最多显示几条文件 |
| DefaultResultsMatch | `Start` | 普通结果里显示哪些文件: `Start` = 文件名或其中某个词以输入的文字开头, `Contains` = 文件名任意位置包含 |
| MinQueryLength | 2 | 至少输入几个字才搜文件 |
| Keywords | `open, find, file` | 只搜文件的关键字 |
| FolderKeywords | `folder` | 只搜文件夹的关键字 |
| RecentKeywords | `recent` | 搜最近打开的文件和文件夹 (Windows 的 "最近使用的项目") 的关键字 |
| TypeFilters | doc / pic / video / audio / zip / exe / cad | 文件类型筛选, 每行 `关键字 = 扩展名 ...` |
| QuotePrefix | 1 | 以 `'` 开头只搜文件和文件夹 |
| MaxResults | 30 | 只搜文件时最多显示几条 |
| UseEverything | 1 | Everything 在运行时用它搜索 |
| EverythingFilter | `!C:\Windows\ !\AppData\ !\$Recycle.Bin\` | 追加在 Everything 搜索后面的条件, `!` 表示排除 (Everything 搜索语法) |
| EverythingPath | 空 | Everything.exe 的位置, 只用于 "在 Everything 中搜索"; 留空自动查找 |
| ScopeFolders | 桌面, 文档, 下载 | 内置索引扫描的文件夹, 可以用 [路径变量](Custom-Commands-zh#路径里可以用的变量) |
| ScopeDepth | 4 | 内置索引的子文件夹深度 |
| ScopeExclude | `node_modules`, `.git`, `.svn`, `.hg`, `__pycache__`, `.venv`, `venv`, `.tox`, `.cache`, `.idea`, `.vs`, 回收站 | 内置索引跳过的文件夹 (正则, 对完整路径). 默认跳过代码仓库, Python 虚拟环境和开发工具的缓存: 里面动辄上万个文件, 会占满 MaxEntries, 也没有要找的文档 |
| MaxEntries | 30000 | 内置索引最多收录多少项 |
| RefreshMinutes | 60 | 兜底: 内置索引的缓存超过这么久也在后台重新扫描 (最少 5 分钟; 启动时检查一次, 之后每分钟检查, 键盘鼠标空闲 30 秒, 搜索窗口没开时才重建). 平时靠监视文件夹自动更新; 用 Everything 时都不扫描 |

改了内置索引的范围后, 可以在偏好设置里点 "重建文件索引" 立即生效.

## 常见问题
- **Everything 装了但不起作用**: Everything 必须正在运行 (托盘里有图标). 如果 Everything 以管理员身份运行而 ALTRun 不是, Windows 可能拦截两者之间的通信, 让两者以相同的权限运行即可 (推荐 Everything 安装为服务, 普通权限运行).
- **网络驱动器上的文件**: Everything 默认不索引网络驱动器, 需要在 Everything 的 "选项 → 索引 → 文件夹" 里添加; 内置索引可以把网络文件夹加到 ScopeFolders, 但扫描会比较慢. 服务器半秒内没有回应 (关机、离开公司网络) 时 ALTRun 不等它: 这期间的扫描先不包括这个文件夹, 每 30 秒再试一次, 回应后自动重新扫描. 常用的网络文件夹更适合加为 [自定义命令](Custom-Commands-zh).
- **用拼音搜中文文件名** (例如输入 `cs` 找到 "测试.bat", `zjsm` 找到 "证件扫描文件.zip"): 支持拼音首字母, 找到的文件同样高亮对应的字, 按首字母的匹配程度排序 (同样的匹配程度, 名称直接匹配的排在前面)
  - **没有 Everything (内置索引)**: 直接就能用. 载入索引后在后台算好首字母 (1 万个中文文件名约零点几秒), 刚启动的这一小会儿里暂时不按拼音找. 只按一个词找: `zj sm` 这样分开写的找不到
  - **用 Everything 时**: 文件是 Everything 找的, 要先让 Everything 支持拼音 (ALTRun 把输入原样交给 Everything, 不用另外设置):
    - **Everything 1.5 (beta)**: 工具 → 选项 → 高级, 搜索 `pinyin`, 设成 `true` (只支持首字母). 以 "1.5a" 命名实例运行的 1.5 alpha 也能找到
    - **Everything 1.4**: 安装开源扩展 [IbEverythingExt](https://github.com/Chaoses-Ib/IbEverythingExt), 按它的说明放进 Everything 的文件夹后重启 Everything. 支持简拼 (`cs`), 全拼 (`ceshi`), 双拼
    - 输入多个词时 (例如 `zj sm`), Everything 找到的文件照样高亮, 但不按拼音排序
  - 只认常用汉字 (GB2312 一级汉字), 多音字只取一个读音; 全拼只有 Everything + IbEverythingExt 能找到, ALTRun 不按全拼排序和高亮
