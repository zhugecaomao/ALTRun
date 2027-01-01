[English](File-Search) · **中文**

# 文件搜索

## 怎样搜索文件
普通搜索只显示应用, 命令, 片段等, **不会**混进全盘的文件 (避免 `NIRMALA.TTF` 这类无关文件). 要搜文件时:

- **空格**: 在空的搜索框里先按 `空格`, 输入框出现灰色的 "搜索文件...", 再输入名称. 已经输入了文字时, 把光标移到最前面 (`Home`) 再按 `空格`, 文字保留并改用文件搜索. 输入框为空或光标在最前面时按 `Backspace` 回到普通搜索. 和 Alfred 的 Quick File Search 一样
- **`file 报告`**, **`open 报告`**, **`find 报告`** 或 **`'报告`**: 效果相同
- **只搜文件夹**: **`folder 预算`** (关键字可以在 偏好设置 → 文件搜索 → "文件夹搜索关键字" 修改); 文件搜索模式里也可以输入 `folder 预算`. 有 Everything 时相当于 Everything 的 `folder:预算`

- **最近打开的文件**: **`recent 报告`** 搜最近在任何程序里打开过的文件和文件夹 (Windows 的 "最近使用的项目"), 最新的在前 (打开过几次不影响顺序), 本地和网络上的都有; 只输入 **`recent `** (后面不跟文字) 列出最新的几个. 直接读 Windows 的 "最近使用的项目" 文件夹, 不需要 Everything, 也不用内置索引 (Everything 默认搜不到这些: 偏好设置 → 搜索来源 → "过滤条件" 里排除了 `\AppData\`). 关键字可以在 偏好设置 → 文件搜索 → "最近文件关键字" 修改; 文件搜索模式里也可以输入 `recent 报告`. 网络上的文件不去访问网络, 网络慢或断开时列表也不会卡住. `recent` 列出什么可以选: Windows 最近使用的项目, 和/或 [Total Commander 里离开的文件夹](#文件管理器里离开的文件夹)
- **按类型搜索** (和 Listary 的筛选一样): **`doc 报告`** 只搜文档, 还有 `pic` 图片, `video` 视频, `audio` 音频, `zip` 压缩包, `exe` 程序, `cad` (dwg / dxf / dgn / rvt / ifc / skp...). 文件搜索模式里也可以输入 `doc 报告`. 关键字和扩展名在 偏好设置 → 文件搜索 → "文件类型" → **编辑...** 里修改, 每行一个 `关键字 = 扩展名 扩展名 ...` (设置页上那一行只显示关键字). 有 Everything 时相当于 `ext:doc;docx;...`
- 按修改日期找可以直接写 [Everything 的语法](#everything-搜索语法), 例如 `空格` + `dm:today 报告`, `dm:thisweek`

关键字后面要有空格才进入文件搜索: 只输入 `folder`, `open`, `recent`, `doc` 时, 名字里带这个词的命令, 应用照常显示, 另有一行这个关键字的提示. 名字以这个词开头的应用和命令 (例如 `doc` 对应的 Docker) 排在提示前面, 按 `Enter` 照样打开它们; 没有的话提示排第一. 在提示上按 `Enter`, `Tab` 或双击, 补全成关键字加空格 (例如 `recent `). 关键字还没输完整时 (至少 3 个字母, 例如 `fol`, `rec`, `vid`), 提示显示在列表最后.

结果按名称的匹配程度排序: 完全相同 > 名称开头 > 单词开头 (例如 `2026-Budget`) > 包含 (例如 `NewBudget`); 同样的匹配程度, 文件夹排在文件前面, 再按修改时间 (新的在前). 用 Everything 时, ALTRun 先取 Everything 的前 300 条结果再排序, 所以名称最匹配的文件夹不会因为不是最近修改的而漏掉.

Everything 的搜索语法可以直接用, 原样交给 Everything: 例如 `空格` + `folder:预算 2024`, `ext:pdf 报告`, `path:Projects 报告` (见 [Everything 搜索语法](#everything-搜索语法)).

最多显示 30 条 (偏好设置 → 文件搜索 → 结果和浏览 → "最多显示几条", 1 到 1000); 没有结果时可以一键在 Everything 或 Windows 搜索里继续找. 普通搜索一条结果都没有时, 最后也会给出 "搜索文件" 的兜底项.

想不按空格, 普通搜索时也显示文件: 在 偏好设置 → 文件搜索 → **结果和浏览** 勾选 "普通搜索时也显示匹配的文件和文件夹". 文件显示在应用和命令下面, 最多 6 条 ("最多显示几个文件"), 输入 2 个字以后才开始找 ("最少字数"). "匹配方式" 决定哪些文件名算匹配:

- **文件名开头或词的开头** (默认): `budget` 能找到 `2026-Budget.xlsx`, `udge` 找不到. 短输入不会带出一长串无关的文件
- **文件名包含**: `udge` 也能找到, 和文件搜索一样. 适合内置索引只包括自己文件夹的情况 (偏好设置 → 搜索来源); 用 Everything 搜整个硬盘时, 短输入可能带出很多无关文件

![偏好设置 → 文件搜索 → 结果和浏览](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-filesearch-results.png)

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

这是默认值, 修改方法见上面. 扩展名前的点可以省略, 也可以用逗号或分号分隔; 没有 `=` 的行不算. 点确定时会列出不起作用的行: 没有 `=`、没有扩展名、关键字重复 (以前面的一行为准), 或者关键字已经是文件、文件夹、最近关键字 (它们优先).

### 文件管理器里离开的文件夹
`recent` 还可以列出你在文件管理器里离开的文件夹, 例如关了 Windows 的 "最近使用的项目", 或者平时用 Total Commander 而不是资源管理器, 文件夹本来就不会记进 "最近使用的项目".

**设置步骤**:
1. 偏好设置 → 通用 → **文件管理器**: 设为 Total Commander, 例如 `C:\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S` (见 [文件管理器](File-Managers-zh#选择文件管理器))
2. 偏好设置 → 文件搜索 → **开始搜索** → **最近的文件**: 勾上 **包括 Total Commander 里离开的文件夹** (默认关). 只想要这些文件夹时, 去掉 **包括 Windows 最近使用的项目**
3. 点确定. 之后 ALTRun 会记下你在 Total Commander 里离开的文件夹

"最近文件关键字" 下面的两个勾选框是 `recent` 的来源, 互不影响:

| 勾选框 | 默认 | `recent` 列出 |
|---|---|---|
| 包括 Windows 最近使用的项目 | 开 | 在任何程序里打开过的文件和文件夹, 来自 Windows 的 "最近使用的项目" (和以前一样) |
| 包括 Total Commander 里离开的文件夹 | 关 | 在 Total Commander 里离开的文件夹; "通用" 页设的是别的文件管理器时灰色 |

一个都不勾时, `recent ` 显示 "recent 没有勾选任何来源". 两个都勾时按时间合并, 最新的在前, 两边都有的文件夹只列一次.

**什么算离开**: Total Commander 窗口在前台时, ALTRun 约每秒问一次它左右两个窗格显示的文件夹 (TC 的 `WM_COPYDATA` 接口, 和 [对话框文件夹面板](Quick-Switch-zh) 用的是同一个). 窗格换成了别的文件夹, 原来那个就算离开:

| 在 TC 里 | 记下 |
|---|---|
| 进子文件夹, 回上一级, 去别的文件夹 (地址栏, 常用文件夹, 历史) | 原来所在的文件夹 |
| 切到另一个标签页 | 离开的那个标签页的文件夹 |
| 关掉显示着的标签页 (`Ctrl+W`) | 它的文件夹 |
| 打开 FTP 连接或压缩包 | 之前的文件夹 |
| 切到别的程序, 之后在后台关掉 TC | 两个窗格当时的文件夹 |

ALTRun 只在 TC 里没有事在进行时问它: TC 的输入框在接收输入 (原地改名, 快速搜索, 命令行), 开着对话框或菜单, 正在拖动, 或者焦点在 Lister 等 TC 自己的其他窗口时都不问. 这期间离开的文件夹, 等下次能问时再记下.

之后输入 `recent ` 会列出, 例如:

| 标题 | 副标题 |
|---|---|
| Tower | 14:32 在 Total Commander 里离开 · D:\Projects |
| Contracts | 2026-12-17 09:05 在 Total Commander 里离开 · \\server\share |

`recent tow` 按名字找到 Tower, `Enter` 用文件管理器打开, `Tab` 列出里面的内容. [对话框文件夹面板](Quick-Switch-Panel-zh) 的最近文件夹里也会列出这些文件夹.

**限制**:
- Total Commander 换文件夹时不通知别的程序, 也没法从外面列出它的所有标签页, 所以只在它处于前台时问: 停留不到 1 秒的文件夹可能记不到, 没显示过就关掉的标签页 (在后台标签页上点中键) 看不到
- TC 自己的 **重新打开关闭的标签页** 和文件夹历史 (`Alt+↓`) 照常可用; 这份列表的用处是在任何地方按名字找到这些文件夹, TC 或 ALTRun 重启后也还在
- 最多 30 个, 最新的在前, 存在 `Data\FolderHistory.json` (见 [数据文件](Data-Files-zh)). 本地已经删掉的文件夹不列出; 网络上的文件夹不去访问网络
- 目前只支持 Total Commander; Directory Opus 没法这样频繁地问 (每问一次要启动它的 `dopusrt.exe`)
- 勾选框关着, 或者 ALTRun 没运行时, 什么都不记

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

- Everything 不用先运行, 会自动启动. ALTRun 怎么找到它的程序见 [找到 Everything](#找到-everything)
- 没有 Everything 时, `Ctrl+F` 和面板里的这一项改用 Windows 搜索 (`folder 预算` 换成 `kind:folder 预算`)
- 输入里的引号会去掉, Everything 的命令行不能带引号
- 勾选了 [匹配路径](#按文件夹路径匹配) 时, 打开 Everything 窗口会带上 `-matchpath` (2026.12.16 起), 它也按完整路径匹配, 和 ALTRun 找到的一样. 不勾时什么都不带, 用 Everything 窗口自己的 "匹配路径" 选项
- **Everything 会记住**: `-matchpath` 会勾上 Everything 窗口里的 搜索 → 匹配路径, 和你自己在那里勾选一样, 之后的搜索和重启后都保持 (存在它的 `Everything.ini` 里, `match_path=1`; Everything 1.4 和 1.5 都试过). 在 ALTRun 里取消勾选不会让 Everything 那边也取消: 要在 Everything 窗口里取消 搜索 → 匹配路径. ALTRun 自己的结果不受它影响

| ALTRun 里 | `Ctrl+F` 打开 Everything 时带 | 之后 Everything 的 "匹配路径" |
|---|---|---|
| 勾选匹配路径 | `-matchpath -s "..."` | 勾上, 并且一直保持 |
| 不勾 | `-s "..."` | 保持原样 (以前的 `Ctrl+F` 勾上的话, 仍然勾着) |

- 运行的是 1.5 alpha 的独立实例 (`1.5a`) 时会加上 `-instance "1.5a"`, 打开的是它的窗口, 不会另起一个 Everything

### 找到 Everything
`Ctrl+F` 和 "在 Everything 中搜索" 要用 Everything 的程序. ALTRun 按下面的顺序找, 用第一个找到的 (2026.12.16 起; 以前只看 1 和 4 里的文件夹, 便携版会改用 Windows 搜索):

| # | 位置 | 说明 |
|---|---|---|
| 1 | 偏好设置 → 搜索来源 → Everything → **安装位置** (`EverythingPath`) | 程序, 或它所在的文件夹 (里面的 `Everything.exe` 或 `Everything64.exe`). 不存在就跳过 |
| 2 | 正在运行的 Everything | 任何版本和位置都行: 便携版, 1.5 alpha (`Everything64.exe`) |
| 3 | 上次看到正在运行的 Everything | 记在 [数据文件夹](Data-Files-zh) 的 `Knowledge.json` 里, 不写进设置; 文件还在才用 |
| 4 | 常见的安装位置 | `Program Files\Everything`, `Program Files (x86)\Everything`, `%LocalAppData%\Everything`, `Program Files\Everything 1.5a`, ALTRun.exe 旁边 |
| 5 | 开始菜单或桌面上指向它的快捷方式 | 来自 [应用索引](Usage-zh#应用索引自动更新) (开始菜单和桌面的快捷方式) |

ALTRun 以管理员身份运行时, 2-5 只认 `Program Files`、`Windows` 或 ALTRun 自己文件夹里的程序 (2026.12.16 起): 任何普通权限的程序都能做一个像 Everything 的窗口或留一个快捷方式, ALTRun 会用管理员权限启动它. 放在别处的便携版 Everything 请设置 **安装位置**.

都没找到时改用 Windows 搜索 (见下). **安装位置** 留空时, 框里用灰字显示找到的程序 (`已找到: D:\Tools\Everything\Everything.exe`) 或 `没找到, 改用 Windows 搜索`.

| 情况 | `Ctrl+F` / "在 Everything 中搜索" |
|---|---|
| 正常安装的 Everything, 重启后没有运行 | 能用: 在 4 (或 5) 找到, 会启动它 |
| 便携版 Everything, 正在运行 | 能用 (2) |
| 同一个便携版, 重启后没有启动 | ALTRun 以前看到它运行过 (3), 而且位置没变, 就能用 |
| ALTRun 从没看到运行过的便携版, 或者换了位置 (U 盘盘符变了) | 改用 Windows 搜索; 在 ALTRun 开着时运行它一次, 或者设置 **安装位置** |

过几秒会重新查找, 所以设置了安装位置或启动了 Everything 以后不用重启 ALTRun. 记下的路径不会写进 `ALTRun.json`: 路径会变 (U 盘盘符, 升级后变成 `Everything64.exe`), 写进设置的话会一直留在那里, 而且排在最前面.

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
| `case:` | 区分大小写 | `case:README` (不找 `readme`) |
| `ww:` | 全字匹配 | `ww:plan` 找到 `tower plan.dwg`, 不找 `planning.docx` |
| `wfn:` | 整个文件名 | `wfn:code.exe` (不找 `vscode.exe`) |
| `nopath:` | 只匹配名称, 勾选了匹配路径也一样 | `portable nopath:code` |
| `diacritics:` | 区分重音符号 (`é` 不等于 `e`) | `diacritics:café` |

**搜索选项**: Everything "搜索" 菜单里的选项, ALTRun 只为 [匹配路径](#按文件夹路径匹配) 做了设置. 区分大小写、全字匹配、区分重音符号和正则表达式在需要时写进搜索里 (上表的 `case:`, `ww:`, `diacritics:`, `regex:`), 作用于一个词, 用 `< >` 可以作用于一组: 每次搜索都打开的话会妨碍输入 (全字匹配时输入一半的词什么都找不到; 正则里 `.` 和 `(` 有别的意思). Everything 自己窗口里勾的选项不影响 ALTRun 的结果: ALTRun 每次查询都带自己的选项. 每次搜索都要加的条件 (大小, 排除的文件夹) 写在 **过滤条件** (`EverythingFilter`, 见 [设置](#设置)) 里, 例如 `!\node_modules\ size:>1kb`.

Everything 自己的 `doc:` 等宏用的是 Everything 的列表; ALTRun 的 `doc 报告` 用上面的扩展名. Everything 1.5 还有很多函数和修饰符 (例如 `start-with:` / `end-with:`, 也可以写 `startwith:` / `endwith:`, 图片宽高, 媒体时长), 有些在 1.4 里不能用. 日期也一样: `dm:last7days` 和 `dm:thisweek` 两个版本都能用, 更短的 `dm:7days` 和 `dm:pastweek` 只有 1.5 能用. 完整说明 (按 Everything 1.5 写): [Search Syntax](https://www.voidtools.com/support/everything/search_syntax/), [Search Functions](https://www.voidtools.com/support/everything/search_functions/), [Search Modifiers](https://www.voidtools.com/support/everything/search_modifiers/).

### 按文件夹路径匹配
默认只匹配名称, 和 Everything 一样: 如果也匹配文件夹, 一个短词会带出这个名字的文件夹里的所有文件. 想按所在的文件夹找文件时 (只对 Everything 有效; 内置索引只按名称匹配):

| 输入 (文件搜索模式) | 作用 | 能找到 `H:\portable\vscode\code.exe` 吗 |
|---|---|---|
| `'portable\ code` | 带 `\` 的词按完整路径匹配, `portable\` 就是名称以 portable 结尾的文件夹 | 能 |
| `'path:portable code` | `path:` 只作用于后面一个词, 路径里任何位置都算 (也会找到 `H:\portable-old\...`) | 能 |
| `'portable \ code` | `\` 前面有空格, 成了三个词, portable 只匹配名称 | 不能 |
| `'portable code` | 只匹配名称 | 不能 (除非勾选了 **匹配路径**) |
| 勾选 **匹配路径** 后的 `'portable code` | 每个词在完整路径里任何位置都算 | 能 |

**匹配路径** (2026.12.16 起): 偏好设置 → 搜索来源 → Everything → **匹配路径** (`EverythingMatchPath`), 默认不勾.
- 用于文件搜索模式: 先输入 `空格` 或 `'`, 或用关键字 (`file `, `folder `, 类型关键字如 `doc `)
- 不用于普通搜索里的文件结果 (仍只找名称以输入开头的) 和浏览文件夹时的搜索 (否则匹配这个词的文件夹下面的所有东西都会匹配)
- 名称匹配的结果仍排在前面, 只靠文件夹匹配的排在后面
- Everything 窗口里的 "匹配路径" 选项不影响 ALTRun 的结果: ALTRun 每次查询都带自己的选项. 勾选匹配路径时, `Ctrl+F` 和 "在 Everything 中搜索" 打开 Everything 窗口会带上 `-matchpath`, 看到的是同样的文件; 之后 Everything 自己窗口里的 "匹配路径" 也一直勾着 (见 [在 Everything 里继续找](#在-everything-里继续找))
- 勾选时只想让某个词匹配名称: 用 `nopath:`, 例如 `'portable nopath:code`

## 浏览文件夹
在搜索框里输入路径, 列出这个文件夹里的内容 (文件夹在前), 路径最后一段用来过滤:

![浏览文件夹: 输入路径, Tab 进入, 输入几个字筛选, Backspace 返回上一级](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-browse.png)

| 输入 | 结果 |
|---|---|
| `C:\` `D:\Projects\` | 这个文件夹里的全部内容 |
| `D:\Projects\rep` | 名称和 `rep` 匹配的 (和普通搜索一样的模糊匹配), 后面是子文件夹里匹配的 (见下) |
| `C:/Projects/rep` | 正斜杠算反斜杠 (网页上抄来的路径一般是正斜杠), `~/` 也一样 |
| `~\` | 用户文件夹 (`C:\Users\你的名字`) |
| `%OneDrive%\` | 环境变量 |
| `\\server\share\` | 网络共享 |

`Tab` 进入选中的文件夹, `Backspace` 删掉一段回到上一级; 任何结果里的文件夹 (自定义命令, 文件搜索...) 也可以按 `Tab` 进入. `Enter` 打开, `→` 有文件的各种操作. 隐藏和系统文件不列出. `Insert` 可以标记多个文件一起复制, 移动或删除, 见 [快捷键](Usage-zh#快捷键).

### 搜索当前文件夹
路径后面输入两个字以上时, 文件夹自己的内容后面接着列出所有子文件夹里匹配的, 名称最匹配的在前, 第二行是它所在的文件夹: `D:\Projects\plan` 也能找到 `D:\Projects\2025\Q1\plan.xlsx`。名称里包含输入的每个词才算匹配 (`old pl` 能找到 `old plan.docx`)。中文名称也能用拼音首字母或全拼匹配 (`zb` 能找到 `周报.docx`; 用 Everything 时, 子文件夹里的要打开 Everything 自己的拼音选项)。只输入一个字时只过滤文件夹自己的内容。

- Everything 在运行: 由 Everything 在这个文件夹下面搜索 (和其他搜索一样快)。
- 没有 Everything: 输入第二个字时读取子文件夹, 接着输入的一分钟内不再重读。很大的文件夹最多读 0.3 秒 (最多 20000 项), 深处的有些可能找不到; 网络文件夹不读子文件夹 (只列它自己的内容)。隐藏和系统文件夹以及里面的内容不列出。

**搜索当前文件夹** (系统命令 `SearchHere`): 在资源管理器 (或 Total Commander、Directory Opus、XYplorer、Arke、ZSDesk) 里打开 ALTRun 运行它, 或者给它设一个热键: 偏好设置 → 热键 → 添加, 动作 `SearchHere`, 窗口 `ahk_class CabinetWClass` (只在资源管理器里有效; 见 [热键](Hotkeys-zh))。ALTRun 打开时搜索框里是那个文件夹的路径, 接着输入就是在里面搜索。默认没有热键。

**打字即搜** (默认关闭; 偏好设置 → 文件搜索 → 结果和浏览): 打开后, 在资源管理器窗口的文件列表里输入字母或数字 (包括 NumLock 打开时小键盘的数字), 就会在列表上打开打字即搜自己的小面板, 搜索框里是输入的字, 搜索这个文件夹, 和 Listary 一样 (见下面 [打字即搜面板](#打字即搜面板))。只在文件列表本身有效: 重命名时、地址栏或搜索框里、菜单打开时、按着 `Ctrl`、`Alt` 或 `Win` 时都不会。在 "此电脑" 里输入盘符字母会在那个盘上打开面板 (`q` → `Q:\`, 接着输入的字就在这个盘里搜), 因为资源管理器自己的打字跳转匹配的是盘的名称, 不是盘符; 其他键, 以及不存在或没准备好的盘 (没插卡的读卡器、没放光盘的光驱、没有响应的网络盘) 交给资源管理器。库等其他没有路径的文件夹交给资源管理器: 控制面板、"程序和功能" 这类窗口里不是文件, 不打开面板, 资源管理器自带的按名称跳转照常; 要筛选, 用窗口自带的搜索框 (`Ctrl+F` 或 `Ctrl+E`), 或者直接在 ALTRun 搜索窗口里搜程序名。其他程序 (不是资源管理器) 的列表也保持它们自己的打字跳转。在有路径的文件夹里, 打开后资源管理器自带的输入名称跳转不再可用。以管理员身份运行的资源管理器窗口里收不到按键, 除非 ALTRun 也以管理员身份运行。中文输入法在中文状态下第一个键先给了资源管理器, 请切到英文状态 (或者直接输入拼音, 按上面说的匹配); 面板里的搜索框不用输入法。

#### 打字即搜面板
在资源管理器的文件列表里打字时, 在列表右下角打开一个单独的小面板, 和 Listary 一样, 不用搜索窗口: 列表不被挡住, 搜索窗口里原来的内容也不变。打字和上下移动时, 面板上选中的结果在列表里也实时选中, 列表跟着面板走。

![资源管理器里打字即搜: 文件列表上的面板, 文件列表里选中了第一个匹配, 面板上选中子文件夹里的结果, 上面显示它的路径](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/typetosearch-explorer.png)

- 搜索框在列表的下边缘, 结果在它上面; 上面放不下时 (列表靠近屏幕顶部), 搜索框在列表的上边缘, 结果在下面。最多显示 8 行, 多了可以滚动。另一头那一行平时是按键提示, 选中子文件夹里的结果时显示它的完整路径。面板和列表一样宽, 320 到 420 像素 (100% 缩放时)。
- 结果是一个列表: 先是这个文件夹自己的项目 (文件夹在前; 搜索框空着时全部列出), 从两个字起后面接着下面各层子文件夹里匹配的, 右边是它所在的文件夹 (比如 `2025\Q1`)。这个文件夹自己的最多列 50 个, 子文件夹里的最多 50 个; **在搜索窗口中打开** 有全部结果。匹配的字高亮。名称的匹配和搜索窗口一样: 首字母、中文名称的拼音, 子文件夹里要包含输入的每个词 (见上面)。
- 这个文件夹自己的项目在面板打开时读一次, 面板开着时不再重读: 慢网络上打字也不卡, 但面板开着时文件夹里新加的文件要下次打开面板才列出. 网络文件夹 (`\\server\share\...` 或映射盘) 半秒内没有响应时显示没有匹配, 不等 Windows 的网络超时.
- 打字和上下移动时, 选中的结果在资源管理器里实时选中 (子文件夹里的结果不在当前视图里, 资源管理器的选中项不变)。`Esc` 之后它保持选中。
- 搜索框不用输入法: 中文输入法在中文状态下, 输入的字母也直接进去, 中文名称用拼音匹配。

| 按键 | 作用 |
|---|---|
| `↑` `↓` `PgUp` `PgDn` | 选择结果, 资源管理器里实时选中它。`↑` `↓` 到头后回到另一头, 翻页停在头尾 |
| `Enter` 或单击 | 打开它: 文件用它的程序打开, 文件夹在那个资源管理器窗口里进入 (窗口已经关了时在新窗口打开) |
| `Esc`、`✕` | 关闭面板, 回到资源管理器, 结果保持选中。点别的地方也会关闭 |
| `•••` | **在搜索窗口中打开**: 在搜索窗口里做同样的搜索, 可以用全部操作 (`→`、`Insert` 标记等); **打字即搜设置...** |

**搜索当前文件夹** 还是照常打开搜索窗口 (平常的位置和大小), 搜索框里是这个文件夹。

搜索窗口从 **资源管理器** 开始时 ("搜索当前文件夹", 或者面板里的 "在搜索窗口中打开"), `Enter` 不打开结果, 而是在那个窗口里显示它, 和 Listary 一样: 文件所在的文件夹在原来的标签页里打开并选中这个文件; 文件夹在那个标签页里打开。状态栏显示 "在资源管理器中显示"。`Shift+Enter` 打开文件, `Ctrl+Enter` 显示所在的文件夹 ([开着的就切换过去](File-Managers-zh#已经打开的文件夹), 没开着就新开窗口或标签页), `→` 有全部操作。只在搜索框还以这个文件夹开头时这样 (进入它的子文件夹也算): 删掉路径改成普通搜索后, `Enter` 照常打开。窗口已经关了时 `Enter` 照常打开; 资源管理器去不了那里时, 在新窗口打开所在的文件夹并选中文件。从 Total Commander、Directory Opus、Arke 开始时, `Enter` 暂时照常打开。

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
| 打开 "打字即搜", 在 控制面板 → 程序和功能 里输入 `z` | 不打开面板: 资源管理器选中第一个以 `z` 开头的程序。要筛选列表, 按 `Ctrl+F` 在窗口的搜索框里输入 |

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

偏好设置 → 文件搜索 最上面是开关 **启用文件搜索** (和 "功能" 页的 "文件搜索" 是同一个; 关掉后下面都变灰), 下面是两个标签:

| 标签 | 里面有什么 |
|---|---|
| **开始搜索** | **在搜索框里**: 按空格和 `'` (英文单引号). **关键字**: 文件的、只搜文件夹的, 文件类型 (`doc`, `pic` 等). **最近的文件**: 关键字, `recent` 列出哪些 |
| **结果和浏览** | **结果数量**: 最多显示几条. **普通搜索**: 也显示文件, 怎样匹配, 从几个字开始, 最多几个. **浏览文件夹**. **资源管理器**: 打字即搜 |

![偏好设置 → 文件搜索 → 开始搜索](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-filesearch.png)

打字即搜面板的菜单里 "打字即搜设置..." 直接打开第二个标签. Everything 和内置索引在 **搜索来源** 页. 同样的设置在 `ALTRun.json` → `Features.FileSearch`:

| 设置 | 默认 | 说明 |
|---|---|---|
| SpacePrefix | 1 | 在空的搜索框里按空格进入文件搜索模式 |
| InDefaultResults | 0 | 普通搜索时也显示匹配的文件和文件夹 |
| DefaultResultsLimit | 6 | 普通结果里最多显示几条文件 |
| DefaultResultsMatch | `Start` | 普通结果里显示哪些文件: `Start` = 文件名或其中某个词以输入的文字开头, `Contains` = 文件名任意位置包含 |
| MinQueryLength | 2 | 至少输入几个字才搜文件 |
| Keywords | `open, find, file` | 只搜文件的关键字 |
| FolderKeywords | `folder` | 只搜文件夹的关键字 |
| RecentKeywords | `recent` | 搜最近用过的文件和文件夹的关键字, 来源见下面三项 |
| RecentWindows | 1 | `recent` 列出 Windows 最近使用的项目 (文件和文件夹) |
| RecentFileManager | 0 | `recent` 列出 [文件管理器里离开的文件夹](#文件管理器里离开的文件夹) (Total Commander) |
| TypeFilters | doc / pic / video / audio / zip / exe / cad | 文件类型筛选, 每行 `关键字 = 扩展名 ...` |
| QuotePrefix | 1 | 以 `'` 开头只搜文件和文件夹 |
| MaxResults | 30 | 只搜文件时最多显示几条 |
| UseEverything | 1 | Everything 在运行时用它搜索 |
| EverythingMatchPath | `0` | `1`: 文件搜索模式下词也匹配路径里的文件夹, 见 [按文件夹路径匹配](#按文件夹路径匹配) |
| EverythingFilter | `!C:\Windows\ !\AppData\ !\$Recycle.Bin\` | 追加在 Everything 搜索后面的条件, `!` 表示排除 (Everything 搜索语法) |
| EverythingPath | 空 | Everything 程序 (或它所在文件夹) 的位置, 只用于 "在 Everything 中搜索" 和 `Ctrl+F`; 留空自动查找, 见 [找到 Everything](#找到-everything) |
| ScopeFolders | 桌面, 文档, 下载 | 内置索引扫描的文件夹, 可以用 [路径变量](Custom-Commands-zh#路径里可以用的变量) |
| ScopeDepth | 4 | 内置索引的子文件夹深度 |
| ScopeExclude | `node_modules`, `.git`, `.svn`, `.hg`, `__pycache__`, `.venv`, `venv`, `.tox`, `.cache`, `.idea`, `.vs`, 回收站 | 内置索引跳过的文件夹 (正则, 对完整路径). 默认跳过代码仓库, Python 虚拟环境和开发工具的缓存: 里面动辄上万个文件, 会占满 MaxEntries, 也没有要找的文档 |
| MaxEntries | 30000 | 内置索引最多收录多少项 |
| RefreshMinutes | 60 | 兜底: 内置索引的缓存超过这么久也在后台重新扫描 (最少 5 分钟; 启动时检查一次, 之后每分钟检查, 键盘鼠标空闲 30 秒, 搜索窗口没开时才重建). 平时靠监视文件夹自动更新; 用 Everything 时都不扫描 |

改了内置索引的范围后, 可以在偏好设置里点 "重建文件索引" 立即生效.

## 常见问题
- **Everything 装了但不起作用**: Everything 必须正在运行 (托盘里有图标). 如果 Everything 以管理员身份运行而 ALTRun 不是, Windows 可能拦截两者之间的通信, 让两者以相同的权限运行即可 (推荐 Everything 安装为服务, 普通权限运行).
- **网络驱动器上的文件**: Everything 默认不索引网络驱动器, 需要在 Everything 的 "选项 → 索引 → 文件夹" 里添加; 内置索引可以把网络文件夹加到 ScopeFolders, 但扫描会比较慢. 服务器半秒内没有回应 (关机、离开公司网络) 时 ALTRun 不等它: 这期间的扫描先不包括这个文件夹, 每 30 秒再试一次, 回应后自动重新扫描. 常用的网络文件夹更适合加为 [自定义命令](Custom-Commands-zh).
  - **服务器上的大共享文件夹: 用 Everything, 不用内置索引.** 内置索引读网络文件夹时一次读一个子文件夹, 每次都要和服务器往返一趟. 一次测试里, 办公室服务器上的一个文件夹扫 90000 项用了约 8 分钟 (每个子文件夹约 40 ms), 这段时间 ALTRun 一直很忙: 打开搜索框和搜索稍慢, 有一次卡住超过 1 秒. 文件夹里有任何改动 (比如同事存了一个文件) 都会整个重新扫描, 最多每 5 分钟一次. 扫完以后从缓存读入只要零点几秒
  - 用 Everything: 在 Everything 的 "选项 → 索引 → 文件夹" 里添加服务器上的文件夹, 并在那里设定多久重新扫描一次. 之后 ALTRun 通过 Everything 就能搜到这些文件, 和本机硬盘上的一样
  - 用内置索引: ScopeFolders 里只写需要的子文件夹 (比如用 [自己的变量](Custom-Commands-zh#altrun-自己的环境变量) 写 `%PROJECTS%\2026`, 而不是整个共享), 并调小 ScopeDepth, 让每次扫描的量小一些. [调试日志](FAQ-zh#怎样提交调试日志) 里能看到每次扫描用了多久: `FileIndex: 90000 entries, scanned in 484.2 s (...)`; 出现 `stopped at MaxEntries` 警告说明有文件没收进索引
- **用拼音搜中文文件名** (例如输入 `cs` 找到 "测试.bat", `zjsm` 找到 "证件扫描文件.zip"): 支持拼音首字母, 找到的文件同样高亮对应的字, 按首字母的匹配程度排序 (同样的匹配程度, 名称直接匹配的排在前面)
  - **没有 Everything (内置索引)**: 直接就能用. 载入索引后在后台算好首字母 (1 万个中文文件名约零点几秒), 刚启动的这一小会儿里暂时不按拼音找. 只按一个词找: `zj sm` 这样分开写的找不到
  - **用 Everything 时**: 文件是 Everything 找的, 要先让 Everything 支持拼音 (ALTRun 把输入原样交给 Everything, 不用另外设置):
    - **Everything 1.5 (beta)**: 工具 → 选项 → 高级, 搜索 `pinyin`, 设成 `true` (只支持首字母). 以 "1.5a" 命名实例运行的 1.5 alpha 也能找到
    - **Everything 1.4**: 安装开源扩展 [IbEverythingExt](https://github.com/Chaoses-Ib/IbEverythingExt), 按它的说明放进 Everything 的文件夹后重启 Everything. 支持简拼 (`cs`), 全拼 (`ceshi`), 双拼
    - 输入多个词时 (例如 `zj sm`), Everything 找到的文件照样高亮, 但不按拼音排序
  - 只认常用汉字 (GB2312 一级汉字), 多音字只取一个读音; 全拼只有 Everything + IbEverythingExt 能找到, ALTRun 不按全拼排序和高亮
