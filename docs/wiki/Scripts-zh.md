[English](Scripts) · **中文**

# 脚本扩展

## 脚本库

**现成的脚本** (翻译、Total Commander 命令面板、文件哈希等) 在网站的 [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts): 下载到 `Scripts\` 文件夹就能用。写了别人也用得上的脚本? 欢迎提交 Pull Request [投稿到脚本库](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/README.md#contributing-a-script--投稿脚本)。

## 自己的脚本

把自己的脚本放进 `Scripts\` 文件夹, 就能在搜索窗口里按名称或关键字找到并运行, 和 Raycast 的 Script Commands 一样.
- **在哪里**: 程序目录可写时在程序旁边, 否则在 `%APPDATA%\ALTRun\Scripts`; 也可以在 偏好设置 → 脚本 → 文件夹和搜索 → **文件夹** 指定别的文件夹 (比如你另外同步的文件夹; 空 = 默认位置, 框里灰字显示). 偏好设置 → 脚本 → "打开脚本文件夹", 或者搜索 "打开脚本文件夹". 一开始是空的, 现成的脚本在 [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) (偏好设置 → 脚本 → "浏览脚本库")
- **子文件夹**: 默认只读文件夹本身里的脚本; 勾选 **包括子文件夹** (偏好设置 → 脚本 → 文件夹和搜索; 默认不勾; 测试版 2026.12.16.26 起) 后, 子文件夹里的脚本也能和其他脚本一样找到和运行, 最多往下三层, 运行时的工作目录是脚本自己所在的文件夹. 名为 `Lib` (AutoHotkey 放 `#Include` 库文件的文件夹), `node_modules`, `venv` 的文件夹, 和名字以 `.` 或 `_` 开头的文件夹会跳过: 辅助文件和库放在这些文件夹里就不会出现在命令里
- **不想当成命令的文件**: 名字以 `_` 或 `.` 开头的脚本文件不会读取, 文件夹本身和子文件夹里都一样 (测试版 2026.12.16.66 起). 给其他脚本 `#Include` 的文件, 或者只靠双击运行的脚本可以这样命名: `_托盘设置.ahk` 仍然和你的脚本放在一起, 但不会出现在搜索结果和偏好设置的列表里. 给这样的脚本设过的热键不再起作用; 想在 ALTRun 里用, 把名字前面的 `_` 去掉就行
- **支持的脚本**: `.ahk` 和 `.ah2` (AutoHotkey v2, 用 ALTRun 自带的 AutoHotkey 运行, 不用另外安装; AutoHotkey v1 的脚本请改用打开这个文件的 [自定义命令](Custom-Commands-zh), 这样会用 Windows 打开 `.ahk` 文件的程序运行), `.ps1`, `.bat` / `.cmd`, `.py` (需要装 Python)
- **只看脚本**: 输入 **`script `** (列出全部) 或 **`script 名称`**. 只输入 `script` 不带空格时, 显示一行提示 (名字以 script 开头的排在它前面), 在提示上按 `Enter` 补全成 `script `; 还没输完整时, 例如 `scr`, 提示在列表最后. 关键字在 偏好设置 → 脚本 → 文件夹和搜索 → "搜索关键字" 修改
- **开关**: 偏好设置 → 脚本 页顶的 **启用脚本命令** (默认开) 和 功能 页的 "脚本扩展" 是同一个设置, 两边同步. 关掉时搜索结果和选中内容的操作里都不出现脚本, 页面其余设置变灰 (标签仍然可以切换查看)

偏好设置 → 脚本, 分三个标签:

| 标签 | 里面有什么 |
|---|---|
| **脚本** | 找到的脚本, 以及选中的脚本是做什么的、需要什么; 编辑、运行、筛选; "打开脚本文件夹" 和 "浏览脚本库" |
| **文件夹和搜索** | **文件夹**, **包括子文件夹** 和 **搜索关键字** |
| **自己写脚本** | 脚本开头的注释里可以写的 [设置](#脚本里的设置), 每项一句说明 |

- **列表**: 先列文件夹本身的, 再按子文件夹列, 有脚本在子文件夹里时多一列 **文件夹**. 列表下面的 **筛选** 框只显示某一列含有输入的所有词的脚本 (文件夹也算; 中文名可以用拼音首字母). 选中脚本后, 列表下方显示说明 (如果有), 运行所需条件, 声明的联网情况和完整路径; 超过四行时把鼠标停在上面看全文. 双击脚本用 偏好设置 → 通用 → **文本编辑器** 编辑; 没有设置时用 Windows 为该文件类型登记的 **Edit** 编辑程序, 再没有就用记事本
- 列表下面的 **编辑**, **运行** 和 **更多** 针对选中的脚本, 没有选中时是灰的. **编辑** 和双击一样. **运行** 运行这个脚本; 需要参数的脚本会打开搜索窗口并填好关键字, 接着输入文字就行. **更多** 里是右键菜单的其余命令
- **右键单击** 脚本, 或按键盘菜单键 / `Shift+F10`, 可以选择 **编辑**, **用** *程序* **编辑** (只在设置了文本编辑器, 而 Windows 为该类型登记的 **Edit** 是另一个程序时出现, 例如文本编辑器是 VS Code, `.ahk` 登记的是 Notepad++), **运行**, **更新到 …** ([脚本库里有新版本](#脚本库脚本的更新) 时), **在文件管理器中显示** 和 **复制路径**

![偏好设置 → 脚本](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-scripts.png)

![偏好设置 → 脚本 → 文件夹和搜索](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-scripts-folder.png)

AutoHotkey 脚本上一次还没结束又运行时, 会停在 AutoHotkey 的 "An older instance of this script is already running. Replace it?" 提示上, 除非脚本写明怎么办: 做完一件事就结束的脚本, 在 `#Requires` 下面写 `#SingleInstance Off`, 两次都照常运行. 有窗口的脚本: `#SingleInstance Force` 会关掉已经打开的窗口再开一个新的; 想保留它、把它调到前台, 就用 `Off` 并自己找到那个窗口, 像脚本库里的 PT Tools 那样。

## 脚本里的设置

脚本开头的注释里可以写这些设置 (注释符 `;` `#` `REM` `::` `//` 都行, 都可以不写). 偏好设置 → 脚本 → **自己写脚本** 里有这张表的简短版本:

![偏好设置 → 脚本 → 自己写脚本](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-scripts-write.png)

| 设置 | 说明 |
|---|---|
| `@altrun.title 名称` | 显示的名称, 默认用文件名 |
| `@altrun.keyword 关键字` | 输入完全相同时排在最前面 |
| `@altrun.argument 提示` | 需要参数: 输入 "关键字 文字", 文字作为第一个参数传给脚本; 只搜到名称时 `Enter` 补全成 "关键字 " |
| `@altrun.argument_optional true` | 和 `@altrun.argument` 一起写: 参数可以不填, 和 [自定义命令](Custom-Commands-zh#带参数的命令-query) 的 `{query\|clipboard}` 一样。输入 "关键字" 按 `Enter` 补全成 "关键字 ", 再按 `Enter` 不带参数运行, 由脚本决定用什么 (例如剪贴板)。热键运行时没有选中内容也这样运行。实时结果 (`filter`) 不适用 |
| `@altrun.mode window` | 默认: 正常运行 (有窗口) |
| `@altrun.mode silent` | 在后台运行, 结束后把输出的最后一行显示成通知 (没有输出时显示 "完成"); 失败时 (退出码不是 0、启动不了、2 分钟后被结束) 显示错误输出的第一行或原因 |
| `@altrun.mode output` | 在后台运行, 结束后用文本编辑器 (偏好设置 → 通用) 打开全部输出, 没有设置时用 `.txt` 的默认程序 (一般是记事本); 错误输出空一行接在后面.输出先写到临时文件夹里的文件 (`%TEMP%\ALTRun-script-*.txt`; 满一天后由之后的后台运行删除); 写不进去时 (磁盘满、没有这个文件夹的权限) 显示通知 "无法把输出写到文件" 和原因 |
| `@altrun.mode filter` | 实时结果: 输入 "关键字 文字" 时一边输入一边运行脚本, 把它的输出显示成结果 (见下面的 [实时结果](#实时结果))。需要关键字; 只支持 `.ahk`、`.py`、`.ps1` |
| `@altrun.filter altrun` | 和 `filter` 一起用: 输入关键字时只运行一次脚本, 之后输入时由 ALTRun 过滤它的输出 (见下面) |
| `@altrun.selection Text, PDF` | [内容类型](Content-Types-zh) (内置的或自己的, 用逗号分开): 选中这些类型的内容按 `Ctrl+Alt+\` 时, 操作面板里出现这个脚本 (排在自定义命令后面), 选中的内容作为第一个参数传给它 (多个文件: 每个一个参数) |
| `@altrun.types Text, PDF` | `@altrun.selection` 的另一个写法 (设置里叫 `ContentTypes`); 两行都写时, 两行的类型都算 |

脚本库还可以在文件前 30 行写可选说明信息: `@altrun.description`, `@altrun.description_zh`, `@altrun.requires`, `@altrun.requires_zh` 和 `@altrun.network`. 选中脚本后, 下方详情会显示说明, 运行所需条件和声明的联网主机; `@altrun.network none` 表示脚本不联网. 有中文界面时优先显示 `_zh` 字段. 这些信息用于说明脚本, 不会改变脚本的运行方式. `@altrun.version` (版本号, 日期) 和 `@altrun.min_altrun` (最低需要的 ALTRun 版本) 用于 [脚本库脚本的更新](#脚本库脚本的更新); 详情里显示版本号.

### 脚本库脚本的更新
脚本库的每个脚本都有版本号 (`@altrun.version`, 和 ALTRun 一样是日期)。自动检查更新时 (偏好设置 → 通用 → "自动检查更新", 托盘菜单 "检查更新", 以及 `update test`), ALTRun 也会读取网站上脚本库的版本列表 (`scripts.json`), 但只在脚本扩展打开、`Scripts\` 文件夹里有脚本库的脚本 (有 `@altrun.network` 一行) 时才读。比较的是你的文件**内容**, 不只是版本号那一行:

| 你的文件 | 看到什么 |
|---|---|
| 最新版本 | 什么也不显示 |
| 脚本库的旧版本, 没改过 | 空搜索框下面显示 **"脚本有更新: 翻译"** (输入 `update` 也能找到)。`Enter` 更新; `→`: **浏览脚本库** 或 **跳过这些版本** (有更新的版本时再提醒) |
| 你改过 (内容不是脚本库的任何一个版本) | 同一行会说明, `Enter` 打开脚本库方便对比: 你的文件不会被替换 |

几个脚本合成一行 ("脚本有更新: 翻译, OCR"), `Enter` 更新其中没改过的。偏好设置 → 脚本 里选中脚本后, 列表下面显示它的版本和新版本, **更多** (或右键) → **更新到 …** 只更新这一个。

更新时从本仓库在 GitHub 上的文件下载 (raw.githubusercontent.com; 失败时用 CNB 镜像 cnb.cool), 按列表核对 SHA256, 把你原来的文件保留为旁边的 `名字.ahk.bak` (旧的 `.bak` 会被覆盖), 然后替换. 检查之后你又改过的文件不会被替换. 新版本比你的文件多连接网站时 (`@altrun.network`) 先询问. 需要更新版 ALTRun 的脚本 (`@altrun.min_altrun`) 要等 ALTRun 更新后才提示. 换行符不同 (例如 git 或编辑器另存) 的文件仍算没改过. 跳过的版本记在 `Data\Update.json`.

### 例子

例子 (`Scripts\Hash.ps1`):
```powershell
# @altrun.title    文件哈希
# @altrun.keyword  hash
# @altrun.argument 文件路径
# @altrun.mode     output
Get-FileHash -Algorithm SHA256 $args[0] | Format-List
```
输入 `hash D:\Downloads\setup.exe` 后 `Enter`, SHA256 用文本编辑器显示。关键字不要和默认命令重复 (例如 `ping` 已经是自带的 Ping 命令)。

在后台运行、把最后输出的一行显示成通知的脚本 (`Scripts\Today.ahk`; 模式改成 `output` 就用文本编辑器看全部输出):
```autohotkey
; @altrun.title  今天的日期
; @altrun.mode   silent
FileAppend(FormatTime(, "dddd, d MMMM yyyy") ", week " SubStr(FormatTime(, "YWeek"), 5), "*")
```

## 脚本的设置和 API key

有些脚本从环境变量读设置: API key, 文件夹, 文件. 最简单的是放在 **偏好设置 → 环境变量** (见 [ALTRun 自己的环境变量](Custom-Commands-zh#altrun-自己的环境变量)): **添加...**, 填名称和值, **确定**. ALTRun 重启, 之后它启动的每个脚本都能读到. 不用改 Windows 的设置, 也不需要管理员权限.

脚本库的脚本读这些:

| 脚本 | 变量 | 是什么 |
|---|---|---|
| Translate | `DEEPL_AUTH_KEY` | 你的 DeepL API key (`fy` 的列表里有一行能打开这个页面, 见 [下面的例子](#例子-实时翻译)) |
| Translate | `MYMEMORY_EMAIL` | 你的邮箱地址: MyMemory 每天允许的字数更多 |
| OCR | `VOLC_AK`, `VOLC_SK` | 在线 OCR 用的火山引擎访问密钥 (用只授权 OCR 的 IAM 子用户) |
| OCR | `ALTRUN_OCR_ENGINE` | `windows`: 总是用离线的 Windows OCR |
| OCR | `ALTRUN_OCR_LANG` | 离线 OCR 的语言, 例如 `zh-Hans-CN`, `en-US`, `ja` |
| Quick Note | `QUICKNOTE_FILE` | 笔记文件的完整路径, 例如 `%OneDrive%\Notes.md` |
| Save Screenshot | `ALTRUN_SHOT_DIR`, `ALTRUN_SHOT_PREFIX` | "另存为" 打开的文件夹 (文件名按日期时间自动生成), 和文件名的开头 |

- **以明文保存**: 这些值, 包括 API key, 原样存在数据文件夹的 `ALTRun.json` 里, 这个文件到哪里它们就到哪里: 数据文件夹在 OneDrive 时会同步上去, 便携版会在 U 盘里, 也会进备份. 不要把 `ALTRun.json` 发给别人; 报告问题用 **报告问题** (偏好设置 → 高级), 它不会带上这个文件. 能选的话, 用只能做脚本所需那件事的 key (DeepL 免费版, 只授权 OCR 的子用户), 万一泄露影响也小.
- **Windows 里已经设过?** Windows 用户环境变量里同名的 (以前的 Translate 把 key 存在那里) 仍然能用, 而且优先: ALTRun 的那一项状态列显示 "Windows 已有, 不生效". 想把设置都放在一个地方, 在 Windows 里删掉它 (Windows 搜索 "编辑账户的环境变量"), 再在 偏好设置 → 环境变量 里添加. 脚本库的脚本不会改动 Windows 的环境变量.
- **自己写的脚本** 像读普通环境变量一样读它们: AutoHotkey 里 `EnvGet("NAME")`, PowerShell 里 `$env:NAME`, 批处理里 `%NAME%`, Python 里 `os.environ["NAME"]`. 不要把 key 写在脚本里, 这样脚本可以分享给别人.

## 选中内容用的脚本
写了 `@altrun.selection` 的脚本, 在任何程序里选中这种类型的内容按 `Ctrl+Alt+\`, 列表里就有它。

脚本收到什么 (2026.11.25 起; [剪贴板历史](Clipboard-zh) 里文字项的 `→` 面板也一样):

| 脚本 | 有换行或 `"` 的文字 | shell 的特殊字符 |
|---|---|---|
| `.ahk` / `.py` | 原样传过去 (参数由 ALTRun 自己加引号) | 只是文字 (中间没有 shell) |
| `.ps1` | 原样传过去 | 只是文字: 它是 `-File` 后面的参数, 不当代码执行。以短横线开头的文字 (`-Verbose`) 不传: PowerShell 会当成脚本的参数 ([详细](Content-Types-zh#命令不能接收的内容)) |
| `.bat` / `.cmd` | 不传: cmd 没法安全地接收 | `& \| < > ^ % !` 不传 |

不传时脚本仍在列表里, 灰字说明原因, 按了也不会运行. Windows 的命令行最长 32767 个字符: 很长的文字 (例如整篇文章) 请让脚本自己读剪贴板 (AutoHotkey 用 `A_Clipboard`, PowerShell 用 `Get-Clipboard`).

偏好设置 → 脚本 的 "内容类型" 列写出每个脚本的类型.

例子 (`Scripts\Hash selected.ps1`): 在资源管理器里选中一个或几个文件, 按 `Ctrl+Alt+\` 选它, 用文本编辑器显示它们的 SHA256. `File, Files` 包括一个文件和几个文件:
```powershell
# @altrun.title     选中文件的 SHA256
# @altrun.selection File, Files
# @altrun.mode      output
Get-Item -LiteralPath $args | Where-Object { -not $_.PSIsContainer } | Get-FileHash -Algorithm SHA256 | Format-List Path, Hash
```

## 给脚本设热键
偏好设置 → 自定义热键 里 **选择...** 也列出脚本 (存成 `"Action": "script:<文件名>"`, 例如 `script:hash.ps1`; 子文件夹里的脚本带上从脚本文件夹算起的路径, 例如 `script:Tools\OCR.ahk`, 两个文件夹里的同名脚本也能区分). 写了 `@altrun.argument` 或 `@altrun.selection` 的脚本把选中的内容作为参数, 检查同上; 没有选中时, 有参数又有关键字的脚本打开搜索窗口并填好关键字 (参数可以不填的脚本直接运行). 改了文件名热键就失效: 显示成红字 `(脚本不存在) script:<文件名>`, 重新选一次脚本就好.

**按热键后自己输入, 不用选中的内容**: 动作选 "在 ALTRun 中搜索", 搜索内容写 关键字加一个空格, 例如 `note ` (脚本库的 Quick Note). 按热键就打开搜索窗口, 填好 `note `, 等你输入. 直接指定脚本的热键会先按 `Ctrl+C` 取选中的内容: 没有选中时要等一会儿 (最多 2 秒), 而有的编辑器 (例如 Notepad++) 没有选中时会复制光标所在的整行.

| 热键 | 有选中的文字 | 没有选中 |
|---|---|---|
| "在 ALTRun 中搜索", `note ` | 打开搜索窗口, 等你输入笔记 | 一样 |
| Quick Note 脚本 | 把选中的文字记下来 | 打开笔记文件 |

**换脚本文件夹**: 在 偏好设置 → 脚本 → 文件夹和搜索 换文件夹, 点 **确定** / **应用** 时, 如果新文件夹里有同一个文件, 热键也跟着更新:

| 脚本文件夹 以前 → 现在 | 热键 以前 → 现在 |
|---|---|
| `D:\Scripts` → `D:\Scripts\Tools` | `script:Tools\OCR.ahk` → `script:OCR.ahk` |
| `D:\Scripts\Tools` → `D:\Scripts` | `script:OCR.ahk` → `script:Tools\OCR.ahk` (要勾选 **包括子文件夹**, 否则找不到) |
| `D:\Scripts` → `E:\Scripts`, 后者是前者的副本, 子文件夹相同 | `script:Tools\OCR.ahk` 不变, 运行副本里的脚本 |
| `D:\Scripts` → 没有这个脚本的文件夹 | 不变, 显示红字. 换回原来的文件夹就又能用 |

- 别的位置只是文件名相同的脚本不会拿来用, 因为内容可能不一样. 要用它就在热键里重新选
- 已经显示红字的热键不会自动修好. 重新选一次脚本; 或者先换回原来的文件夹, 点 **应用**, 再换一次
- 只有在偏好设置里换文件夹才会更新; 在文件管理器里移动文件, 或直接改设置文件, 都不会

![选择... 里输入 .ps1: 只列出脚本](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/command-picker-scripts.png)

![运行脚本的热键窗口: 选中的文字或文件作为参数传给它](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/hotkey-editor-script.png)

## 输出、编辑和重新加载

`.ahk` 脚本里用 `FileAppend("文字", "*")` 输出。增删, 修改脚本后马上生效, 不用重新载入; 选中脚本按 `F3` 编辑, 和在 偏好设置 → 脚本 里双击一样: 设了 偏好设置 → 通用 → **文本编辑器** 时用它 (可以带参数), 否则用 Windows 为该文件类型登记的 **Edit** 编辑程序, 没有登记时用记事本.

## 后台脚本
后台脚本 (`silent` / `output`) 直接启动, 不经过 cmd, 所以参数里的 `&`、`|`、`>`、引号都只是文字 (`.bat` / `.cmd` 仍经过 cmd, 参数里有双引号时不运行)。它们和[运行脚本的结果](#实时结果)拿到同样的环境变量: `ALTRUN_ACTION` (`run`)、`ALTRUN_ARG` (第一个参数)、`ALTRUN_KEYWORD`、`ALTRUN_VERSION` 和之前在前面的窗口 (`ALTRUN_HWND`、`ALTRUN_PID`、`ALTRUN_PROCESS`); 正常运行 (`window`) 的脚本没有。后台脚本最多运行 2 分钟, 到时被结束 (它启动的程序照常运行)。输出是 UTF-8 就按 UTF-8 读; 否则 `.ahk` 脚本按系统的 ANSI 代码页读 (`FileAppend("文字", "*")` 写的就是它), 其他脚本按控制台代码页读。

## 实时结果

写了 `@altrun.mode filter` 的脚本自己就是一个搜索来源, 类似 Alfred 的 Script Filter。输入它的关键字和空格: ALTRun 把后面输入的文字交给脚本运行, 把脚本的输出显示成结果, 结果和其他结果一样能打开、复制、`→` 打开操作面板、`F3` 编辑脚本。

![脚本的实时结果](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/script-filter.png)

```autohotkey
; @altrun.title    找项目
; @altrun.keyword  proj
; @altrun.mode     filter
query := A_Args[1]
out := ""
Loop Files, "D:\Projects\*" query "*", "D"
    out .= A_LoopFileName "`t" A_LoopFileFullPath "`t" A_LoopFileFullPath "`tfolder`n"
FileAppend(out, "*", "UTF-8-RAW")
```
输入 `proj alt`: 列出 `D:\Projects` 下名字含 "alt" 的文件夹; `Enter` 打开。

### 脚本收到什么
关键字后面的文字作为第一个参数 (还没输入时是 `""`), 也在环境变量 `ALTRUN_QUERY` 里 (另外有 `ALTRUN_KEYWORD` 和 `ALTRUN_VERSION`)。`.ps1` 脚本用 `$env:ALTRUN_QUERY`。ALTRun 弹出前在前台的窗口在 `ALTRUN_HWND` (窗口句柄, 十进制, 和自定义命令的 `{hwnd}` 一样)、`ALTRUN_PID` 和 `ALTRUN_PROCESS` (程序文件名, 例如 `TOTALCMD64.EXE`) 里; 那个窗口已经不在时不设这三个变量。脚本可以按程序列出不同的命令, 例如 `if (EnvGet("ALTRUN_PROCESS") = "TOTALCMD64.EXE")`。脚本是直接启动的, 不经过 cmd, 所以文字里的 `&`、`|`、`>`、引号都只是文字。

### 脚本输出什么
两种都行:
- 每行一个结果, 用 Tab 分开: `标题⇥副标题⇥目标⇥类型⇥图标` (只有标题必须写; 不写目标就是标题), 或
- JSON, 字段名和 Alfred 的 Script Filter 一样:
```json
{"items": [
  {"title": "ALTRun", "subtitle": "D:\\Projects\\ALTRun", "arg": "D:\\Projects\\ALTRun", "type": "folder", "uid": "altrun"},
  {"title": "Wiki", "arg": "https://example.com/wiki", "icon": "C:\\Icons\\wiki.ico"}
]}
```

| 字段 | 意思 |
|---|---|
| `title` | 必须有 |
| `subtitle` | 标题下面的灰色一行 |
| `arg` | `Enter` 作用的对象; 不写就是标题 |
| `type` | `file`、`folder`、`url` (打开)、`text` (复制) 或 `script` (用 `arg` 再运行这个脚本, 见下面)。不写时看目标的样子: 网址是 `url`, `C:\...` 或 `\\server\...` 是 `file` (以 `\` 结尾是 `folder`), 其他是 `text` |
| `icon` | 本地的 `.ico` / `.png` / `.exe` / `.dll` 文件; 不用网址。不写时文件和文件夹用它自己的图标 |
| `uid` | 让 ALTRun 像对其他结果一样记住你输入什么时选了哪个; 不写就按脚本给的顺序 |
| `valid` | `false`: 这一行不能运行 (提示行); 有 `autocomplete` 时 `Enter` 把 "关键字 autocomplete" 填进搜索框 |
| `autocomplete` | `Tab` (或在不能运行的行上按 `Enter`) 填进关键字后面的文字 |
| `match` | 用 `@altrun.filter altrun` 时: ALTRun 拿它 (而不是标题) 和输入的文字匹配 |
| `text.largetype` | `Ctrl+L` 大字显示的文字 |

输出用 UTF-8: `.ahk` 脚本写 `FileAppend(text, "*", "UTF-8-RAW")`; Python 和 PowerShell 由 ALTRun 运行时已经输出 UTF-8。

### 什么时候运行
输入关键字和空格后马上运行一次, 之后每次停下输入一会儿 (0.15 秒) 再运行。新的一次开始、离开关键字、关掉搜索窗口时, 还在运行的那次会连同它启动的程序一起结束。运行期间保留上一次的结果; 0.3 秒后还什么都没有才显示 "正在运行…"。一次最多 10 秒。结果保留到搜索窗口关闭, 退格回到搜过的文字时马上显示。

结果还没出来就按 `Enter` 时, ALTRun 等当前输入的结果出来, 再运行第一项 (2026.12.16.52 起). 等的时候继续输入、移动选择或关掉窗口, 就不运行了; 脚本出错或没有结果时也不运行. 先用方向键选了一行再按 `Enter`, 则马上运行那一行. 只输入了关键字和空格时, 结果出来之前按 `Enter` 不起作用.

### 运行脚本的结果
`"type": "script"` 的结果: `Enter` 关掉搜索窗口, 在后台再运行这个脚本, 结果的 `arg` 作为第一个参数, 也在 `ALTRUN_ARG` 里 (`.ps1` 用 `$env:ALTRUN_ARG`)。这时 `ALTRUN_ACTION` 是 `run` (列结果时是 `filter`); 输入的文字和窗口变量都一样。所以一个脚本就能做前台程序的命令面板: 按 `ALTRUN_PROCESS` 列出适用的命令, 选中后对 `ALTRUN_HWND` 那个窗口执行:
```autohotkey
; @altrun.keyword np
; @altrun.mode    filter
if (EnvGet("ALTRUN_ACTION") = "run") {                ; 在结果上按了 Enter: 执行
    hwnd := EnvGet("ALTRUN_HWND")
    if (hwnd != "" && A_Args[1] = "upper") {
        WinActivate("ahk_id " hwnd), A_Clipboard := ""
        Send("^c"), ClipWait(1), Send("{Text}" StrUpper(A_Clipboard))
    }
    FileAppend("Done", "*")                          ; 打印的最后一行显示成通知
    ExitApp
}
if (EnvGet("ALTRUN_PROCESS") = "notepad.exe")        ; 列结果: 只在记事本里
    FileAppend("选中的文字转大写`t`tupper`tscript`n", "*", "UTF-8-RAW")
```
搜索窗口先关掉, 所以原来的程序又回到前台。脚本启动的东西 (编辑器、文件夹窗口) 在脚本结束后照常运行。脚本结束后, 有输出就把最后一行显示成通知; 失败时 (启动不了、退出码不是 0、2 分钟后还没结束被停掉) 显示原因。在这种结果上按 `→`: 运行, 或复制它的 `arg` (`Alt+Enter`)。

### 由 ALTRun 过滤的列表
列表和输入的文字无关时 (自己的项目、服务器、某个工具的书签), 加一行 `@altrun.filter altrun`。这样输入关键字和空格时脚本只运行一次 (文字为空), ALTRun 把输出留到搜索窗口关闭, 边输入边过滤, 匹配方式和其他结果一样 (模糊匹配, 也认拼音首字母), 用 `match`, 没有就用标题, 最匹配的排前面。输入时不再运行脚本, 所以适合 PowerShell 这种启动慢的。 这样的列表最多 2000 条结果 (其他实时结果只取前 200 条)。

### 出错时
显示一行原因 (脚本写到错误输出的第一行, 退出码, JSON 的问题或超时). 在这一行上 `Enter` 编辑脚本, `Ctrl+L` 显示全部错误输出. 什么都没输出时显示 "没有结果".

![实时结果的脚本出错: 显示原因的一行](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/script-filter-error.png)

### 速度
`.ahk` 和 `.py` 脚本启动很快; Windows PowerShell 启动明显慢, 所以 `.ps1` 脚本会感觉慢一些: 能用 `@altrun.filter altrun` 就用。给实时结果脚本设的热键会打开搜索窗口, 填好关键字和选中的那一行文字。实时结果脚本不出现在选中内容的操作面板里。

### 例子: 实时翻译
输入 `fy` 和文字, 边打字边显示译文 (中文 → 英文, 其他语言 → 中文; 有假名的按日文处理, 不会当成中文); `Enter` 复制, `Ctrl+Enter` 粘贴到原来的窗口。不用任何设置就能用免费的 [MyMemory](https://mymemory.translated.net/doc/spec.php), 它按网络地址限制每天的字数 (公司, 学校等多人共用的网络更快用完; 在 `MYMEMORY_EMAIL` 里写上邮箱能提高额度, 见 [脚本的设置和 API key](#脚本的设置和-api-key)). 想翻译得更好, 设置你自己的 [DeepL](https://www.deepl.com/pro-api) API key (免费版每月 50 万字符, 够用); DeepL 本月额度用完时, 自动改用 MyMemory。**`fy` 后面输入的文字会在打字时发给 MyMemory 或 DeepL**; ALTRun 自己不发送任何东西。打字时每停顿一下就会把整段文字再发一次, 所以逐个字母打一句话, 计入额度的字数可能是它长度的好几倍; 用下面的热键只发一次。

1. 下载 [Translate.ahk](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/Translate.ahk) ([原始文件](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/scripts/Translate.ahk): 右键 → 链接另存为), 放进 `Scripts\` 文件夹 (偏好设置 → 脚本 → 打开脚本文件夹)。放好就能用 MyMemory 翻译。
2. 可选, 用 DeepL: 输入 `fy`, 选中 **设置 DeepL API key (可选)** 按 `Enter`: 会打开 偏好设置 → 环境变量. 点 **添加...**, 名称填 `DEEPL_AUTH_KEY`, 值填你的 key (在 deepl.com: Account → API Keys), 点 **确定** (见 [脚本的设置和 API key](#脚本的设置和-api-key)). DeepL 不接受这个 key 时, 打字时会有一行提示. 想改回 MyMemory, 在那里删掉这个变量.
3. 可以给它设热键: 偏好设置 → 热键 里加一个, 动作选 "在 ALTRun 中搜索", 搜索内容填 `fy {selection}`: 在任何程序里选中文字, 按热键就能看到译文。选中的文字会合成一行, 最多取前 100 个字。

还没输入时, 那一行会说明用的是哪个服务。MyMemory 当天额度用完、或者 DeepL 不接受 key 时, 显示一行说明, 下面是设置 key 的那一行; 连不上时显示一行错误。MyMemory 返回的是它翻译记忆库里最匹配的一条: 脚本优先用其中的机器翻译, 但短语有时仍会得到不合适的人工记录; 需要可靠的翻译时用 DeepL。要译成别的语言, 改脚本里 `DeepL` 和 `MyMemory` 两部分的 `target` (DeepL 的代码, 例如 `JA`、`DE`、`EN-GB`; MyMemory 的, 例如 `ja`、`de`、`en-GB`)。

### 例子: Total Commander 命令面板
[Total Commander](https://www.ghisler.com) 的命令面板: 输入 `tc` 和命令名的一部分 (英文或 TC 界面用的语言, 也认拼音首字母), `Enter` 就在 TC 里执行。列出 TC 的内部命令 (`cm_...`, 读 `TOTALCMD.INC`, 有语言文件时用译名, 例如中文) 和你自己的命令 (`em_...`, 读 `usercmd.ini`, 用菜单文字)。作用于打开 ALTRun 之前的那个 TC 窗口, 没有就用最近用过的 TC 窗口。需要 ALTRun 2026.11.23 或更新的版本。

1. 下载 [TC Commands.ahk](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/TC%20Commands.ahk) ([原始文件](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/scripts/TC%20Commands.ahk): 右键 → 链接另存为), 放进 `Scripts\` 文件夹 (偏好设置 → 脚本 → 打开脚本文件夹)。
2. 在 TC 里打开 ALTRun, 输入 `tc ` (带空格): 列出命令; 继续输入筛选, `Enter` 执行。
3. 可以在 TC 里给它设热键: 偏好设置 → 热键 → 添加, 动作选 "在 ALTRun 中搜索", 搜索内容填 `tc ` (带空格), 生效范围选 "只在这些窗口里" 填 `ahk_class TTOTAL_CMD`, 键例如 `Ctrl+Shift+P` (之后在 TC 里按它就做这件事, 不再是 TC 原来的功能, 如果有的话)。动作用 "在 ALTRun 中搜索", 不要直接选这个脚本: 脚本的热键会先复制选中的内容, 在 TC 里就是复制选中的文件。

原理: 脚本读 TC 程序文件夹里的 `TOTALCMD.INC`, 再读 `wincmd.ini` (按 `COMMANDER_INI`、注册表的 `IniFileName`、程序文件夹的顺序找, 都没有就用 `%APPDATA%\GHISLER`) 找语言文件和 `usercmd.ini` 所在的文件夹。`Enter` 时按 TC 文档的方法: `cm_` 命令发它的编号 (消息 `WM_USER+51`), `em_` 命令发名字 (`WM_COPYDATA`)。以管理员身份运行的 TC 不接受 ALTRun 发来的命令。需要参数的命令 (`CD <目录>` 等) 不列出。

### 例子: 计时提醒
输入 `timer` 和时间, 到时弹出提醒窗口: `timer 25m`, `timer 1h30m 煮饭` (时间后面的文字显示在提醒窗口里), `timer 15:30 交图` (今天 15:30; 已经过了就是明天 15:30). 时长可以写 `90s`, `25m`, `1.5h`, `1h30m`, `1h30`, 或者只写 `25` (分钟), 也可以写中文 (`25分钟`, `2小时`); 最长 7 天. `Enter` 开始计时.

1. 下载 [Timer.ahk](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/Timer.ahk) ([原始文件](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/scripts/Timer.ahk): 右键 → 链接另存为), 放进 `Scripts\` 文件夹 (偏好设置 → 脚本 → 打开脚本文件夹).
2. 输入 `timer 25m 煮饭`, 按 `Enter`; 通知会说几点提醒.
3. `timer ` (带空格) 列出正在计时的提醒和剩余时间; 在一项上按 `Enter` 取消它.

到时会有一个小窗口显示在其他窗口上面, 带提醒文字和提示音, 但不会抢走你正在打字的窗口的键盘. **知道了** 关闭它; **5 分钟后再提醒** 过 5 分钟再弹出来. 电脑在到时的时候睡眠了, 醒来后马上提醒.

每个提醒在自己的一个小程序里等待, 没有托盘图标, 所以 ALTRun 退出也不影响. Windows 重启或注销后提醒就没有了. 这个脚本不联网.

### 例子: 取色器
输入 `color ` (带空格), 在 **从屏幕取色** 上按 `Enter`: 鼠标旁边出现放大镜, 显示鼠标下的颜色. 单击 (或按 `Enter` / `空格`) 取色: 复制它的 HEX (`#FF8800`), 通知里显示 HEX 和 RGB. 方向键把鼠标移动 1 个像素; `Esc` 或右键取消. 最近取的 10 个颜色列在下面, 带色块图标: `Enter` 复制, `Tab` 显示其他格式.

在 `color ` 后面输入颜色, 换算成 HEX, RGB, HSL, 颜色对话框用的三个数 (Office 等), AutoHotkey (`0xRRGGBB`) 和 Windows COLORREF (`0xBBGGRR`); `Enter` 复制. 能认 `#F80`, `#FF8800`, `FF8800`, `0xFF8800`, `rgb(255, 136, 0)`, `255 136 0` 和 `hsl(32, 100%, 50%)`.

1. 下载 [Color Picker.ahk](https://github.com/zhugecaomao/ALTRun/blob/main/docs/scripts/Color%20Picker.ahk) ([原始文件](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/scripts/Color%20Picker.ahk): 右键 → 链接另存为), 放进 `Scripts\` 文件夹 (偏好设置 → 脚本 → 打开脚本文件夹).
2. 输入 `color ` 按 `Enter` 取色, 或者输入 `color #FF8800` 换算.

最近的颜色保存在脚本旁边的 `Color Picker.ini`. 取色 100 秒后自动结束. 鼠标在以管理员身份运行的程序的窗口上时, 除非 ALTRun 也以管理员身份运行, 点击和按键可能收不到. 这个脚本不联网.
