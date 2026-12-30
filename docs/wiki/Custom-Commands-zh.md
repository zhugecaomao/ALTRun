[English](Custom-Commands) · **中文**

# 自定义命令
把常用的文件、文件夹、程序或网址加进 ALTRun, 用名字或关键字打开。

![偏好设置里的自定义命令](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-commands.png)

## 常见例子
| 想做什么 | 类型 | 目标 | 参数 | 关键字 | 然后 |
|---|---|---|---|---|---|
| 打开文件夹 | 文件夹 | `D:\Projects` | | `proj` | `proj` `Enter` |
| 带参数运行程序 | 命令行 | `cmd.exe` | `/k ipconfig /all` | `ip` | `ip` `Enter` |
| 打开网页 | 网址 / 链接 | `https://mail.example.com` | | `mail` | `mail` `Enter` |
| 打开 Windows 设置的某一页 | 网址 / 链接 | `ms-settings:windowsupdate` | | `wu` | `wu` `Enter` |
| 查输入的内容 | 网址 / 链接 | `https://jira.example.com/browse/{query}` | | `jira` | `jira ABC-123` `Enter` ([带参数的命令](#带参数的命令-query)) |
| 用某个程序打开选中的文件 | 文件 | `C:\Program Files\Typora\Typora.exe` | | | 内容类型 `Markdown`; 选中 `.md` 文件按 `Ctrl+Alt+\` ([例子](Content-Types-zh#例子-一种文件-几个程序)) |
| 用热键运行 | 任意 | | | | 编辑窗口里点 **设热键...** ([自定义热键](Hotkeys-zh)) |

## 添加
- 搜索结果里选中应用 / 文件 / 文件夹 / 网址, 按 `F3` (或 `→` → "添加到自定义命令...")
- 没有搜到结果时按 `F3`, 用输入的文字新建一条
- 资源管理器里右键 → 发送到 → ALTRun: 选中 **1 个** 文件 / 文件夹时弹出编辑对话框, 名称、类型、目标已经填好, 改好名称或加上关键字后按 `Enter`; 取消则不添加。选中 **多个** 时全部直接添加 (不会一个个弹对话框), 已经有的命令不重复添加。发送一个已经有的文件 / 文件夹时, 打开已有的那条命令修改。偏好设置开着时, 新命令加进 偏好设置 → 自定义命令 的列表, 按 确定 / 应用 保存
  - 发送快捷方式 (`.lnk`) 时一般添加它指向的程序 ([见下](#发送快捷方式-lnk))
- 偏好设置 → 自定义命令 → 添加
- 偏好设置 → 自定义命令 → 在命令上右键 → **复制一份...**: 打开编辑对话框, 内容是这条命令的副本, 改一改就是一条新命令。副本的名称后面加上还没用过的编号 (`Notepad (2)`; 复制 `Notepad (2)` 得到 `Notepad (3)`, 不是 `Notepad (2) (2)`), 关键字留空 (两条命令用同一个关键字会一起匹配), 也不带原命令的热键。按 确定 加进列表 (在偏好设置里按 确定 / 应用 保存); 取消则不添加, 原命令不变
- 偏好设置 → 自定义命令 → 更多 ▾ → **添加示例**: 补上还没有的默认命令 (标题或关键字相同的算已有), 并提示添加了几个、跳过了几个; 点 "确定" / "应用" 后保存

![资源管理器: 右键 → 发送到 → ALTRun](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/sendto.png)

### 发送快捷方式 (.lnk)
发送快捷方式时添加它指向的程序; 但快捷方式的启动方式和直接运行程序不同时, 添加快捷方式本身, 保留它的设置 (2026.11.25 起):

| 快捷方式里有 | 命令的目标 |
|---|---|
| 只有目标 (起始位置为空或就是目标所在的文件夹) | 它指向的程序 |
| 参数, 例如 `--profile Work` | 快捷方式 |
| 别的起始位置 | 快捷方式 |
| 属性 → 快捷方式 → 高级 → "用管理员身份运行" | 快捷方式 |

### 修改和删除

已有的命令: 搜索到后按 `F3` 修改, `Ctrl+Del` 删除; 或在偏好设置里双击编辑。它的动作面板 (`→`) 里还有 **设热键...**, 已有热键时每个热键一项 **更改热键 Ctrl+Alt+N...**: 打开这个命令的 [热键窗口](Hotkeys-zh); 按 确定 后保存, 热键有变化时 ALTRun 重新启动, 马上生效 (再加一个热键: 在编辑窗口里点 **设热键...**)。命令多的时候, 在列表右下角的 **筛选** 框里输入名称、路径或关键字里的词, 只显示匹配的命令 (文字片段、网页搜索、自定义热键的列表也有)。

## 批量导入 / 导出
偏好设置 → 自定义命令 → "更多 ▾" (一次加很多命令, 例如从表格里整理好的, 或者分享给别人):
- **从表格导入**: 把 Excel 里选中复制的单元格粘贴进来, 或者点 "打开文件" 读取 CSV / TSV 文件 (UTF-8, 或者系统默认编码, 例如中文 Excel 保存的 GBK)。列的顺序: 名称 | 类型 | 目标 | 参数 (可选) | 关键字 (可选) | 图标 (可选, 见 [图标](#图标))。第一行是表头时自动跳过
- **类型**: `File`、`Folder`、`Command`、`Url` (也可以写偏好设置里显示的名称, 任何界面语言都行, 例如 "文件夹" / "Folder")。空白或认不出: 目标是网址 (`https://...`、`www....`) 时算 `Url`, 否则算 `File`
- 没有目标的行跳过; 没有名称时从目标取 (文件名去掉扩展名、文件夹名, 或者网址)
- 名称和已有的命令相同 (不分大小写) 的会更新类型、目标、参数和关键字, 这一行有图标时也更新图标; 原命令的热键和内容类型都保留 (这一行没有图标时图标也保留); 其它的加在后面
- 导入后要在偏好设置里点 "确定" 或 "应用" 才保存; 点 "取消" 就不导入
- **导出为 CSV**: 偏好设置里现在的列表 (包括还没保存的修改), 带表头, UTF-8 带 BOM, 可以直接用 Excel 打开修改后再导入。类型写成 `File` / `Folder` / `Command` / `Url`, 换了界面语言也能原样导入。热键和内容类型不在表格里 (它们跟着命令留在 `ALTRun.json` 里)

| 名称 | 类型 | 目标 | 参数 | 关键字 | 图标 |
|---|---|---|---|---|---|
| 记事本 | File | notepad.exe | | np | |
| 项目 | Folder | D:\Projects | | proj | |
| Ping | Command | cmd.exe | /k ping {query} | ping | |
| Jira | Url | https://jira.example.com/browse/{query} | | jira | Icons\jira.example.com.png |

脚本 (`.ahk`、`.ps1` 等) 不用导入: 复制到脚本文件夹 (偏好设置 → 脚本 → 打开脚本文件夹) 就会出现, 见 [脚本](Scripts-zh)。要备份全部设置, 复制 `ALTRun.json` 就行 ([数据文件](Data-Files-zh))。

## 检查路径
文件夹改名、文件移走后, 指向它的命令就失效了。偏好设置 → 自定义命令 → **更多 ▾ → 检查路径** 会检查每条命令的目标是否还在, 结果显示在 "状态" 列, 并选中第一条有问题的命令, 双击即可修改路径。在命令上右键 → **检查路径** 只检查这一条 (结果显示在它的 "状态" 列):

| 状态 | 含义 |
|---|---|
| 正常 | 目标存在 |
| 找不到 | 文件或文件夹不在了 (改名、移动或删除), 需要修改路径或删除命令 |
| 无法访问 | 所在的驱动器或网络位置现在连不上 (例如网络盘没有连接), 无法判断, 连上后再检查 |
| - | 网址和 `shell:` 等位置不检查 |

`Command` 类型只写程序名 (例如 `cmd.exe`) 时, 在 PATH 和系统登记的程序 (App Paths) 里查找。检查结果只显示在偏好设置里, 不会修改或删除任何命令。

"状态" 列还会直接提示用不上的占位符, 不用先检查 (检查路径发现找不到或无法访问时, 显示路径的结果)。在命令编辑窗口点确定时也会说明原因, 并问是否仍然保存:

| 状态 | 含义 |
|---|---|
| `{query} 收不到` | 命令里有 `{query}`, 但没有关键字, 内容类型, 热键或默认值, 没有东西填进来 (换成空). 加上其中一个, 或者写默认值, 例如 `{query\|}` (见 [带参数的命令](#带参数的命令-query)) |
| `改用 {query}` | `{selection}` 是热键搜索内容里用的; 命令里选中的内容通过 `{query}` 传入 (内容类型或热键), `{selection}` 会原样留下 |
| `不认识 {date}` | 命令只替换 `{query}`, `{query1}` 到 `{query9}` ([多个参数](#多个参数-query1-query2)), `{hwnd}`, `{pid}`, 其他 `{单词}` 原样传给程序. 程序本来就要这样的文字时不用管 (例如给脚本传 `{Enter}`) |

!["状态" 列的占位符提示](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-commands-placeholders.png)

![{query} 收不到的命令点确定: 说明原因, 问是否仍然保存](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/command-editor-placeholders.png)

## 字段
编辑对话框里每个字段下面都有一行灰色的说明。

![默认的 Ping 命令的编辑窗口: 参数里有 {query}, 关键字 ping, 内容类型 IP, 还设了热键](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/command-editor.png)

| 字段 | 说明 |
|---|---|
| 名称 (Title) | 显示的名称, 按它搜索 |
| 图标 (Icon) | 可选: 名称一行最右边的按钮显示这个命令在搜索结果里的图标, 点它可以更换, 见 [图标](#图标)。只有选了图标才保存 |
| 类型 (Type) | `File` 文件 / 程序, `Folder` 文件夹, `Command` 程序 + 参数, `Url` 网址 / 链接 (网页, 或 `ms-settings:windowsupdate`、`mailto:` 这样的链接) |
| 目标 (Target) | 路径、程序或网址。可以写 `{query}`, 换成关键字后面输入的文字 (见 [带参数的命令](#带参数的命令-query)), 例如 `https://jira.example.com/browse/{query}`. 要几个值时写 `{query1}`, `{query2}` ... (见 [多个参数](#多个参数-query1-query2)) |
| 参数 (Arguments) | 运行程序时附带的命令行参数, 例如 `/k ipconfig /all`。也可以写 `{query}`, 还可以给关键字后面不输入时一个默认值: `{query\|127.0.0.1}`、`{query\|clipboard}` (剪贴板里的文字) 或 `{query\|}` (不带参数运行); 见 [带参数的命令](#带参数的命令-query) |
| 关键字 (Keyword) | 可选。输入完全相同的关键字时排在最前面。可以写几个, 用逗号分隔, 例如 `np, ㅜㅔ` (经常切换键盘布局 / 输入法时, 输入哪个都行) |
| 内容类型 (ContentTypes) | 可选. 偏好设置 → 内容类型 里定义的类型 (例如 `IP, Text files`). 选中内容后按 `Ctrl+Alt+\` 时, 这个命令排在最前面的类型 (用 **类型** 菜单勾选; 搜索结果里这类文件的操作面板也一样, 文件类型的 **打开 (回车)** 也可以选它), 见 [内容类型](Content-Types-zh#用自己选的程序打开某类文件) |
| 触发方式 | 不保存: 一行说明除了按名称搜索, 这个命令还能怎样运行, 例如 `关键字 ping · 内容类型 IP · 热键 Ctrl+Alt+P`. **设热键...** 为这个命令打开 [热键窗口](Hotkeys-zh) (新命令保存前也能设); 已经有热键时弹出菜单, 可以修改或删除每一个, 或再加一个. 热键在按 **确定** 时和命令一起保存 (按 取消 也一起不要). 在偏好设置里按 **应用** 时保存; 从搜索窗口 (`F3`) 打开时, 热键有变化 ALTRun 会重新启动, 马上生效 |

### 图标
命令默认显示目标的图标: 程序或文件自己的图标、文件夹图标, 网址是浏览器的图标。想换一个, 在编辑窗口里点 **名称** 一行最右边的图标按钮, 菜单是:

| 菜单项 | 作用 |
|---|---|
| (第一行, 灰色) | 现在选的图标: 它的文件, 或 "默认图标" |
| **选择图标文件...** | 选一个 `.ico`、`.png`、`.exe`、`.jpg`、`.gif` 或 `.bmp` 文件 (`.exe` 用它自己的图标)。Data 文件夹里的文件存成相对路径 (例如 `Icons\github.com.png`), 设置搬到 U 盘或别的电脑也能用; 别处的文件存完整路径 |
| **下载网站图标** | 只有类型是 `Url` 且网址以 `http://` / `https://` 或 `www.` 开头时能点 (`www.` 开头的按 `https://www....` 访问)。访问这个网站一次 (先看首页, 再试 `/apple-touch-icon.png` 和 `/favicon.ico`), 把找到的最清晰的图标 (PNG / ICO / JPG / GIF / BMP, 最大 1 MB) 存成 `Data\Icons\<网站>.<扩展名>`, 例如 `Icons\github.com.png`, 并选上它。同一个网站的命令共用这个文件。不点就不会下载, 也不用第三方图标服务。找不到图标时会提示, 可以自己存一个再用 "选择图标文件..." |
| **使用默认图标** | 换回目标的图标 (已经是默认图标时灰色) |

按钮上的图标马上更新, 修改类型和目标时也跟着变。按 **确定** 时保存 (`ALTRun.json` 里的 `"Icon"`; 默认图标不保存这一项)。以后图标文件被删掉, 命令就显示回默认图标。

一步步: 一个 GitHub 仓库链接, 用 GitHub 自己的图标
1. 偏好设置 → 自定义命令 → 添加... (或者在搜索结果上按 `F3`)
2. 名称 `ALTRun on GitHub`, 类型 **网址 / 链接**, 目标 `https://github.com/zhugecaomao/ALTRun`
3. 点名称一行最右边的图标按钮 → **下载网站图标**: 按钮上变成 GitHub 的图标 (存为 `Data\Icons\github.com.png`)
4. **确定**, 再在偏好设置里按 确定 / 应用

网页搜索也是同一个图标按钮, 见 [网页搜索](Web-Search-zh#添加和修改)。

搜索时除了名称和关键字, `File` / `Folder` 类型还会匹配目标的文件名 (不含扩展名) 或文件夹名: Target 是 `D:\Demo\Projects\P1001 - Riverside Park`, 名称是 `Tower A, B, C`, 输入 `riverside` 或 `1001` 也能找到。同样的匹配程度, 名称匹配排在前面。

文件夹用 偏好设置 → 通用 → 文件管理器 打开 (默认资源管理器, 也可以设为 Total Commander、Directory Opus、XYplorer、Arke、ZSDesk 等, 见 [文件管理器](File-Managers-zh)); 已经在资源管理器里开着的文件夹 [直接切换过去](File-Managers-zh#已经打开的文件夹); 那里勾选 "在新标签页中打开文件夹" 时, 其他文件夹在已打开的资源管理器窗口 (Windows 11 22H2 及以上)、Total Commander 或 Arke 里用新标签页打开。

## 带参数的命令 ({query})
一条命令对应很多值: `ping 10.0.0.1`、`jira ABC-123`、`maps 樟宜机场`。在放值的地方写 `{query}`; 需要的话再给一个默认值, 只输入关键字加空格时用: `{query|默认值}`、`{query|clipboard}` 或 `{query|}`。

### 一步步: 建一个 Ping 命令
1. 偏好设置 → 自定义命令 → **添加...** (或者在搜索窗口输入 `ping`, 找不到结果时按 `F3`)
2. 填写: 名称 `Ping`, 类型 **命令行**, 目标 `cmd.exe`, 参数 `/k ping {query|127.0.0.1}`, 关键字 `ping`
3. 点 **确定** (在偏好设置里还要在页面上点 **应用** / **确定**)
4. 在搜索窗口里试一下:

| 输入 | 再按 | 结果 |
|---|---|---|
| `ping` | `Enter` | 搜索框变成 `ping ` (带空格), 等你输入地址; 下面一行会提示要输入什么 |
| `ping 10.0.0.1` | `Enter` | 命令提示符运行 `ping 10.0.0.1` |
| `ping ` (空格后面不输入) | `Enter` | 用默认值运行 `ping 127.0.0.1` |

参数改成 `/k ping {query|clipboard}` 的话: 在任何地方复制一个 IP 地址, 输入 `ping ` 按 `Enter`, 就 ping 剪贴板里的地址 (按 `Enter` 之前结果行会显示它)。只写 `{query}` 时, `ping ` 会一直等你输入地址。

### 规则
目标或参数里写 `{query}`, 再设一个关键字, 输入 "关键字 文字" 时 `{query}` 换成后面的文字 (网址里自动编码). 规则和 [网页搜索](Web-Search-zh#添加和修改) 的网址一样, 同样写法的命令和搜索引擎用起来也一样:

| 写法 | `ping` (只输入关键字) | `ping ` (关键字加空格, 后面不输入) | `ping 10.0.0.1` |
|---|---|---|---|
| `{query}` | 按 `Enter` 补全成 `ping ` | 等待输入参数 (下面一行说明接着输入什么) | `10.0.0.1` |
| `{query\|127.0.0.1}` | 按 `Enter` 补全成 `ping ` | 用默认值 `127.0.0.1` 运行 | `10.0.0.1` |
| `{query\|clipboard}` | 按 `Enter` 补全成 `ping ` | 用剪贴板里的文字运行 | `10.0.0.1` |
| `{query\|}` | 按 `Enter` 补全成 `ping ` | `{query}` 换成空, 直接运行 | `10.0.0.1` |

只输入关键字时不会运行, 还可以接着输入参数; 关键字加空格才用默认值. 例子:

| 名称 | 类型 | 目标 | 参数 | 关键字 | 输入 |
|---|---|---|---|---|---|
| Jira | 网址 | `https://jira.example.com/browse/{query}` | | `jira` | `jira ABC-123` |
| Ping | 命令行 | `cmd.exe` | `/k ping {query\|127.0.0.1}` | `ping` | `ping 10.0.0.1`; `ping ` 就 ping 127.0.0.1 |
| 项目文件夹 | 文件夹 | `D:\Projects\{query\|2026}` | | `pj` | `pj 2026-05`; `pj ` 打开 `D:\Projects\2026` |
| Google Maps | 网址 | `https://www.google.com/maps/search/{query\|clipboard}` | | `maps` | `maps Changi Airport`; `maps ` 搜索剪贴板里的地址 |
| 记事本 | 文件 | `notepad.exe` | `{query\|}` | `np` | `np D:\notes.txt` 打开这个文件; `np ` 打开记事本 |

- **默认值**: `|` 和 `}` 之间的文字 (不能含 `}`), 原样使用; 网址里和输入的文字一样编码. 目标和参数里所有的 `{query}` 换成同一段文字; 写了几个默认值时用第一个. `{query}` 不分大小写 (`{Query|x}` 也行)
- **`{query|clipboard}`**: 剪贴板里的文字, 合并成一行, 最多 200 个字符, 读法和 [网页搜索](Web-Search-zh#搜索剪贴板) 一样 (复制的是文件, 或者密码管理器标记了不记录时不读). 按 `Enter` 之前结果里会显示这段文字. 文件, 文件夹和命令行 (不是网址) 里, 剪贴板的文字和 [选中的文字](Content-Types-zh#命令不能接收的内容) 一样检查: 有换行或双引号不传; 命令行经过 cmd 或 PowerShell 时, 它们会当成代码运行的字符也不传, 这时结果里说明原因, 不能运行. 自己输入的文字不检查. 剪贴板里没有文字时显示 "剪贴板里没有文字"
- **按名称搜到** (不是用关键字): 有关键字时按 `Enter` 补全成 "关键字 ", 同上. 没有关键字时, 有默认值的命令用默认值运行, 只写 `{query}` 的换成空
- **选中的内容优先**: 从 [选中内容的操作](Usage-zh#选中内容的操作) (内容类型) 或 [热键](Hotkeys-zh) 运行时, `{query}` 换成选中的文字或路径, 不管写没写默认值; 没有内容可填时才用默认值. 用热键运行又没有选中内容时, 有默认值的命令直接用默认值运行 (见 [热键](Hotkeys-zh))
- **"状态" 列**: 只写 `{query}`, 又没有关键字, 内容类型或热键的命令显示 `{query} 收不到`, 因为没有东西填进来; 有默认值的命令 (包括 `{query|}`) 不显示. "检查路径" 不检查带 `{query}` (任何写法) 的路径

新安装时默认命令里已经有 Ping, Google Maps, Send Email (`mailto:{query}`; 地址里的 `@` 不编码) 和 Documents subfolder (`docs 文件夹名` 打开 "文档" 里的子文件夹) 四个例子.

### 多个参数 ({query1} {query2})
一条命令要几个值: 翻译要两种语言, 复制要两个文件夹, 写邮件要地址和主题. 在放值的地方写 `{query1}`, `{query2}` ... (最多 `{query9}`); 输入 "关键字 词1 词2 ..." 时按顺序填进去. 写出的最大编号拿走剩下的全部文字, 所以最后一个值可以带空格.

#### 一步步: 建一个翻译命令
1. 偏好设置 → 自定义命令 → **添加...**
2. 填写: 名称 `Translate`, 类型 **网址 / 链接**, 目标 `https://translate.google.com/?sl={query1}&tl={query2|en}&text={query3}`, 关键字 `tr`
3. 点 **确定** (在偏好设置里还要在页面上点 **应用** / **确定**)
4. 在搜索窗口里试一下:

| 输入 | `{query1}` | `{query2\|en}` | `{query3}` | 再按 `Enter` |
|---|---|---|---|---|
| `tr fr de bonjour tout le monde` | `fr` | `de` | `bonjour tout le monde` | 法语翻译成德语 |
| `tr fr "" bonjour` | `fr` | `en` (默认值) | `bonjour` | 法语翻译成英语 |
| `tr fr de` | `fr` | `de` | (没有) | 等待: 下面一行提示 "在 'tr fr de ' 后面输入内容", 按 `Enter` 补全成 `tr fr de ` |
| `tr` 或 `tr ` | | | | 按 `Enter` 补全成 `tr `, 和 `{query}` 一样 |

#### 规则
- **怎么分词**: 关键字后面的文字按空格分开. 带空格的词用双引号括起来, 例如 `"D:\My Files"`; `""` 是空词, 用它的默认值. 写出的最大编号拿到剩下的文字, 原样不变 (只有剩下的整段是一对引号括起来的时才去掉引号)
- **默认值**: 那个词没输入或输入 `""` 时用 `{query2|en}` 里的默认值. 这里的默认值都是普通文字: `{query1|clipboard}` 就是 "clipboard" 这个词 (只有 `{query|clipboard}` 读剪贴板). 每个编号占位符都有默认值, 又没有只写的 `{query}` 时, 关键字加空格就用默认值运行, 和 `{query|默认值}` 一样
- **词不够**: 没有默认值的编号占位符分不到词时先不运行: 下面一行显示已经输入的内容, 按 `Enter` 补一个空格接着输入下一个词
- **和 `{query}` 一起用**: `{query}` 仍然是整段文字. 参数 `/k echo {query1} [{query}]` (只有 `{query1}`, 它也拿走剩下的文字) 输入 `ex a b` 得到 `/k echo a b [a b]`
- **网址**: 每个词分别编码; 紧跟在 `mailto:` 后面的 `{query1}` 保留地址里的 `@`
- **选中的内容和热键**: 从 [选中内容的操作](Usage-zh#选中内容的操作) 或 [热键](Hotkeys-zh) 运行时, 选中的内容也这样分词 (选中的路径带空格就算几个词: 路径请用 `{query}`). 词数不够没有默认值的占位符用时, 选中内容的面板里不列这条命令, 它的热键只显示提示, 不运行. PowerShell: `-Command` 的代码里只有单引号里的 `{query}` 才能收选中内容里 PowerShell 的特殊字符 ([命令不能接收的内容](Content-Types-zh#命令不能接收的内容)); 那里写 `{query1}` 时按严格的规则检查
- **"状态" 列和检查路径**: 有 `{query1}`, 但没有关键字, 内容类型, 热键或默认值的命令和只写 `{query}` 一样显示 `{query} 收不到`; "检查路径" 不检查带 `{query1}` ... `{query9}` 的路径
- **为什么不用 `{1}` `{2}`**: 命令行里本来就会用到这样的文字, 例如 PowerShell 的 `'{0} {1}' -f a, b`, 正则表达式的 `\d{1}`, 这样写的命令照常运行. `{query0}`, `{query10}` 和其他 `{单词}` 原样传给程序

| 名称 | 类型 | 目标 | 参数 | 关键字 | 输入 |
|---|---|---|---|---|---|
| 翻译 | 网址 | `https://translate.google.com/?sl={query1}&tl={query2\|en}&text={query3}` | | `tr` | `tr fr de bonjour` |
| 复制文件夹 | 命令行 | `robocopy.exe` | `"{query1}" "{query2}" /E` | `rcopy` | `rcopy D:\Work "E:\Backup\Work 2026"` |
| 带主题的邮件 | 网址 | `mailto:{query1}?subject={query2}` | | `mail` | `mail ann@example.com Monday meeting` |

## 呼出 ALTRun 之前的窗口 ({hwnd}, {pid})
目标或参数里的 `{hwnd}` 和 `{pid}` 会换成呼出 ALTRun 之前前台窗口的句柄和进程 ID (十进制), 脚本可以拿它对这个窗口做后续操作, 例如取它打开的文件:

| 名称 | 类型 | 目标 | 参数 |
|---|---|---|---|
| 窗口信息 | 命令行 | `C:\Tools\WindowInfo.ahk` | `{hwnd}` |
| 进程详情 | 命令行 | `powershell.exe` | `-NoExit -Command Get-Process -Id {pid} \| Format-List *` |

AutoHotkey 脚本里用 `WinGetTitle("ahk_id " A_Args[1])` 就能读这个窗口。建议用 `{hwnd}` 而不是 `{pid}`: 同一个程序常有好几个窗口, 句柄才是你刚才在用的那一个。每次运行命令时才填入, 从选中内容的动作面板 (`Ctrl+Alt+\`) 运行、置顶或最近使用的条目也一样。那个窗口已经关掉 (或者从托盘打开 ALTRun, 前台没有窗口) 时两个都换成空。"检查路径" 不检查带它们的路径。

## 路径里可以用的变量
| 写法 | 含义 |
|---|---|
| `A_Desktop` `A_DesktopCommon` | 桌面 / 公共桌面 |
| `A_MyDocuments` | 文档 |
| `A_AppData` | `%AppData%` |
| `A_Programs` `A_ProgramsCommon` | 开始菜单 "程序" (当前用户 / 所有用户) |
| `A_StartMenu` `A_StartMenuCommon` | 开始菜单 |
| `A_Startup` `A_StartupCommon` | 启动文件夹 |
| `A_ProgramFiles` `A_WinDir` `A_Temp` | Program Files / Windows / 临时文件夹 |
| `A_ScriptDir` | ALTRun 所在的文件夹 |
| `%Temp%` `%AppData%` `%UserProfile%` `%OneDrive%` | 环境变量: Windows 自己的, 以及 [ALTRun 自己的](#altrun-自己的环境变量), 例如 `%PROJECTS%` |

`A_` 变量要写在 "目标" 的开头, 例如 `A_Desktop\Projects`. `%环境变量%` 在 "目标" 和 "参数" 的任何位置都可以用; 不是变量的名字照原样保留. 在关键字后面输入的文字 (`{query}`) 不会展开. 只写程序名 (例如 `notepad`) 时会在 PATH 里查找.

## ALTRun 自己的环境变量
很多命令的路径开头都一样时 (例如 `D:\Demo\Projects`), 在 **偏好设置 → 环境变量** 里给它起个名字, 命令里写成 `%PROJECTS%\P1001 - Riverside Park`. 文件夹搬家时只改这个变量, 不用改每条命令. 不会改动 Windows 自己的环境变量: 不需要管理员权限, 别的程序也看不到它们.

![偏好设置 → 环境变量: PROJECTS, 用到它的 REPORTS, 便携的 TOOLS 文件夹, Quick Note 脚本的笔记文件, Translate 脚本的 DeepL API key, 以及 Windows 已有的 PATH](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-variables.png)

| 名称 | 值 | 命令里写 | 得到 |
|---|---|---|---|
| `PROJECTS` | `D:\Demo\Projects` | 目标 `%PROJECTS%\P1001 - Riverside Park` | `D:\Demo\Projects\P1001 - Riverside Park` |
| `exe_vscode` | `C:\Program Files\Microsoft VS Code\Code.exe` | 目标 `%exe_vscode%`, 参数 `"%PROJECTS%\notes.md"` | 用 VS Code 打开 `D:\Demo\Projects\notes.md` |
| `TOOLS` | `A_ScriptDir\..\Tools` | 目标 `%TOOLS%\Everything.exe` | ALTRun 文件夹旁边的 Tools 文件夹 (便携版放在 U 盘上时很方便) |
| `ARCHIVE` | `%OneDrive%\Archive` | 文件夹 `%ARCHIVE%\2026` | OneDrive 里的 Archive 文件夹 |

规则:
- **名称**: 字母, 数字和 `_`, 不能以数字开头; 不分大小写 (写 `%projects%` 也可以)
- **值**: ALTRun 启动时按列表顺序展开一次: 可以用 Windows 的变量 (`%OneDrive%`), 列表里在它上面的变量, 开头也可以是 `A_` 变量 (`A_ScriptDir`, `A_Desktop`…)
- **在哪里能用**: ALTRun 读取 `%变量%` 的地方都能用: 自定义命令 (目标和参数), 应用文件夹和文件搜索的文件夹, Quick Switch 收藏, 同步任务, 脚本文件夹. 数据文件夹的位置不能用 (它在读设置之前就要确定)
- **ALTRun 启动的程序和脚本** 能像普通环境变量一样读到它们 (批处理里 `%PROJECTS%`, AutoHotkey 里 `EnvGet("PROJECTS")`, PowerShell 里 `$env:PROJECTS`). 已经在运行的程序, 或由别的程序 (例如资源管理器) 启动的程序读不到
- **脚本的设置和 API key** 也可以放在这里, 例如脚本库 Translate 脚本的 `DEEPL_AUTH_KEY`: 见 [脚本的设置和 API key](Scripts-zh#脚本的设置和-api-key). 值以明文存在 `ALTRun.json` 里: 不要把这个文件发给别人
- **不生效** 的情况, 状态列会写出原因: 名称无效, 列表里上面已经有同名的 (只有第一个生效), Windows 已经有这个名字 (例如 `PATH`, `OneDrive`: 改了会影响 ALTRun 启动的每个程序), 值为空. 用到其他变量时, 状态列还会显示展开后的值
- 点 **确定** 或 **应用** 后生效 (ALTRun 会重启); 应用和文件索引会重建, 因为它们的文件夹可能用到这些变量

### 路径改用变量
新建命令会自动用上你的变量。从路径新建命令时 (发送到、把文件拖进偏好设置、目标旁边的 **...** 按钮、在搜索结果的文件或文件夹上按 `F3`), 路径开头是某个变量的值, 目标就写成这个变量: 例如 `LIBRARY` = `%OneDrive%\Documents\Library`, 发送 `C:\Users\me\OneDrive\Documents\Library\Reports 2026` 得到目标 `%LIBRARY%\Reports 2026`。
- 只用你自己的变量, 不用 Windows 的变量 (`%OneDrive%`); 而且只用值是完整路径的变量 (API key 之类不会用上)
- 值最长的变量优先; 只按完整的文件夹匹配 (`D:\Library` 不匹配 `D:\Library2`), 不分大小写
- 值是一个文件的变量 (上面的 `exe_vscode`), 目标正好是这个文件时会用上
- 只改目标, 参数保持原样

已有的命令: 偏好设置 → 自定义命令 → **更多 ▾**:
- **路径改用变量**: 目标改写成你的变量, 用 Windows 变量写的也会改 (`%OneDrive%\Documents\Library\x` → `%LIBRARY%\x`)
- **路径展开为完整路径**: 目标改写成完整路径 (`%LIBRARY%\x` → `C:\Users\me\OneDrive\Documents\Library\x`, `A_ScriptDir\Tools` → 实际的文件夹)

两个都只改列表当前显示的命令 (先在筛选框里输入, 就只改其中一部分; 在命令上右键则只改这一条), 跳过网址, 改之前先显示要改几条和前几条的改法。点 **确定** 或 **应用** 后才保存, 点 **取消** 则命令保持原样。偏好设置开着时, 用的是 "环境变量" 页里正在编辑的变量。

设置里保存的是 `%变量%` 的写法, 换一台文件夹不同的电脑也能用。需要真实路径的地方 ALTRun 会展开: 复制路径 (`Alt+Enter`)、Windows 右键菜单、`Tab` 进入文件夹、标记的文件、把结果拖出去、内容类型和编辑。
