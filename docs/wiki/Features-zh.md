[English](Features) · **中文**

# 功能一览

ALTRun 的全部功能, 每个配一张截图, 一两句话说明, 细节和设置见 "详情" 链接的页面。在程序里: 空搜索框会用灰色文字轮流显示一条 [使用提示](Usage-zh#使用提示), 输入 `?` 查看全部输入语法和快捷键。

## 搜索

### 搜索窗口
按 `Alt+Space` (或 `Alt+R`), 输入几个字母, 按 `Enter`。输入即出结果, 每条有标题和路径; 状态栏写着 `Enter` 和 `→` 会做什么。[详情](Usage-zh#搜索窗口)

![搜索窗口](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/search.png)

### 匹配和学习排序
匹配连续字母、单词首字母 (`vsc` → Visual Studio Code) 和拼音首字母 (`jsb` → 记事本), 并高亮匹配的部分。ALTRun 记住每次输入后选了哪一项, 下次排在最前。[详情](Usage-zh#怎样匹配)

![匹配和学习排序](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/pinyin.png)

### 应用
自动收录开始菜单、桌面和 Microsoft Store 应用, 新装的程序几秒后就能搜到。不想要的按 `Ctrl+Del` 隐藏。[详情](Usage-zh#应用索引自动更新)

### 文件和文件夹
`空格` + 名称 (或 `'名称`) 搜文件: 开着 Everything 时毫秒级搜遍全盘, 否则用内置索引。`doc report`、`pdf 发票`、`folder 名称` 限定类型; `recent 报告` 搜你在任何程序里最近打开的文件。`Ctrl+F` 把搜索交给 Everything 自己的窗口, 在那里排序和筛选。[详情](File-Search-zh)

![文件和文件夹](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/files.png)

### 浏览文件夹
输入路径, 例如 `D:\Projects\`: `Tab` 进入文件夹, `Backspace` 返回上一级, 打字筛选。[详情](File-Search-zh#浏览文件夹)

![浏览文件夹](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-browse.png)

### 置顶、常用和最近使用
还没输入时, 列出你置顶的项目, 也可以列出打开次数最多的项目和最近打开的项目。[详情](Recent-zh)

![置顶、常用和最近使用](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/empty.png)

### 网页搜索
`g 关键词` (Google)、`bd 关键词` (百度) 和自己加的搜索引擎; 一个关键字可以同时打开几个网站; 没有其他结果时提供网页搜索。[详情](Web-Search-zh)

![网页搜索](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/websearch.png)

### 书签和浏览器历史
Chrome、Edge、Brave、Vivaldi 的书签出现在结果里 (`bm` 只搜书签); `h 关键词` 搜浏览器历史记录。[详情](Bookmarks-zh)

### 窗口切换
`w` + 标题或程序名切换到已经打开的窗口; `w ` 列出全部窗口, 命令 **切换窗口** 也是, 可以给它设热键; 资源管理器的每个标签页各是一个结果, `Enter` 切到那个标签页。在窗口上按 `→`: 窗口信息、复制 `ahk_exe` / `ahk_class` 行、隐藏窗口、关闭窗口。**隐藏窗口** (可以设热键) 把窗口从屏幕和任务栏上拿走, 需要时从 `w ` 里选它再显示。偏好设置里的窗口列表有查找工具: 拖到窗口上就能添加。[详情](Window-Switching-zh)

![窗口切换](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/windows.png)

### 菜单搜索
`m` + 命令名的一部分搜索打开 ALTRun 之前那个程序的菜单栏, `Enter` 在那个程序里执行; `m ` 列出全部命令。每行显示命令在菜单里的位置和快捷键 (`File  ·  Ctrl+O`)。适用于有标准菜单栏的程序 (Notepad4、SumatraPDF、7-Zip、Total Commander...)。[详情](Menu-Search-zh)

![菜单搜索](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/menu-search.png)

### 计算器
直接输入算式: `12*(3+4)`、`10 km in mi`、`255 in hex`、`today + 30 days`、`100 usd to cny` (货币换算可选)。`Enter` 复制结果; 可以打开计算历史。[详情](Calculator-zh)

![计算器](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-calculator.png)

### 系统命令和终端
锁屏、睡眠、关机、清空回收站、Windows 工具和 40 多个设置页面; 文字转换; `>ipconfig /all` 在终端里运行命令。[详情](System-Commands-zh)

![系统命令和终端](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/system.png)

### 速查表
输入 `?` 列出全部输入语法和快捷键; `? 文件` 筛选。[详情](Usage-zh#输入语法)

### 常用按键
- `Ctrl+↑` / `Ctrl+↓`: 调出以前的搜索; 先输入开头再按, 只翻以它开头的 (输入 `b py` 按 `Ctrl+↑` 调出 `b python`, 改成 `gg python` 再回车); `hs py on` 列出含这两个词的所有以前的搜索 ([搜索历史](Usage-zh#搜索历史))
- `Alt+Enter`: 复制选中项的路径 / 网址 / 文字; `Ctrl+Enter`: 在文件管理器里显示并选中它
- `Ctrl+1` ~ `Ctrl+9`: 直接执行第 N 行
- `Insert`: 标记几个文件, 再按 `→` 一起打开、复制、移到回收站
- `F2`: 偏好设置; `F3`: 编辑选中项 (见下面的 [直接编辑](#直接编辑))

全部快捷键见 [详情](Usage-zh#快捷键)

## 对结果的操作

### 操作面板
选中结果按 `→` (或右键): 用管理员身份运行、打开所在文件夹、复制路径、在这里打开终端、属性... `Ctrl+Enter` 直接打开所在文件夹。[详情](Usage-zh#操作面板)

![操作面板](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/actions.png)

### Windows 右键菜单
打开后, 操作面板也能打开资源管理器的右键菜单, 包括 7-Zip、Git 等程序加的项目 (`Shift+→`)。[详情](Usage-zh#操作面板)

![Windows 右键菜单](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/shellmenu.png)

### 直接编辑
`F3` 编辑选中的命令、片段或搜索引擎, 或把应用、文件、网址变成自定义命令; `Ctrl+Del` 删除或隐藏。[详情](Usage-zh#在结果里编辑和删除)

![直接编辑](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/command-editor.png)

### 大字显示、拖放
`Ctrl+L` 全屏大字显示结果 (电话号码、计算结果); 把文件结果拖到聊天窗口、邮件或文件夹里。[详情](Usage-zh#快捷键)

## 自己的命令和文字

### 自定义命令
文件、文件夹、带参数的程序和网址, 可以设关键字; `{query}` 接收关键字后面输入的内容. 很多命令共用的路径可以起个名字, 作为 ALTRun 自己的 [环境变量](Custom-Commands-zh#altrun-自己的环境变量) (`%PROJECTS%`). [详情](Custom-Commands-zh)

![自定义命令](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-commands.png)

### 发送到 ALTRun
在资源管理器里选中文件或文件夹, 右键 → 发送到 → ALTRun, 就加成自定义命令: 选中 1 个时弹出编辑对话框, 名称和目标已经填好, 加个关键字按 `Enter`; 选中多个时全部直接添加。路径开头是你的 [环境变量](Custom-Commands-zh#路径改用变量) 时自动写成变量。这个菜单项默认就有, 在 偏好设置 → 通用 里可以关掉。[详情](Custom-Commands-zh#添加)

![资源管理器: 右键 → 发送到 → ALTRun](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/sendto.png)

### 内容类型和选中内容的操作
在任何程序里选中文字、文件或网址, 按 `Ctrl+Alt+\`。定义一次某类内容 (订单号、PDF 文件...), 为它设的命令就排在最前, 结果里的文件和复制过的文字也一样。[详情](Content-Types-zh)

![内容类型和选中内容的操作](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/actions-file-type.png)

### 文字片段
常用的文字, 带 `{date}`、`{clipboard}`、`{cursor}` 等占位符; 在任何程序里输入 `;关键字` 展开; 可以从 Excel / CSV 导入。[详情](Snippets-zh)

![文字片段](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-snippets.png)

### 剪贴板历史
`Ctrl+Alt+C` 列出复制过的文字、文件和图片; 筛选、粘贴、置顶、纯文本粘贴; 带格式的文字粘贴时保留格式; 快速按两次 `Ctrl+C` 可以接到上一条后面 (默认关闭); 密码管理器复制的内容不记录。[详情](Clipboard-zh)

![剪贴板历史](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-clipboard.png)

### 自定义热键
把系统命令、自定义命令或脚本设到热键上, 可以只在某些程序里生效; 或者用 `folder {selection}` 这样的搜索打开 ALTRun。[详情](Hotkeys-zh)

![自定义热键](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/hotkey-editor.png)

### CapsLock 切换输入法
和 Mac 一样: 短按切换输入法或中 / 英模式, 按住才开关大写。勾选一个选项后, 以管理员身份运行的窗口里也能用。[详情](Hotkeys-zh#capslock-切换输入法)

![CapsLock 切换输入法](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-keyboard.png)

## 对话框和文件管理器

### 对话框快速跳转
在打开 / 保存对话框里按 `Ctrl+G`, 跳到最近用过的文件管理器的文件夹: 资源管理器、Total Commander、Directory Opus、XYplorer、Arke 或 ZSDesk。勾选一个选项后, 以管理员身份运行的程序的对话框里也能跳。[详情](Quick-Switch-zh)

![对话框快速跳转](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-quickswitch.png)

### 对话框文件夹面板
对话框旁边的面板列出所有打开的和最近用过的文件夹, ☆ 菜单里是收藏的文件夹; 可以打字搜索。[详情](Quick-Switch-Panel-zh)

![对话框文件夹面板](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/quickswitch-favorites.png)

### 文件管理器
文件夹可以改在 Total Commander、Directory Opus、XYplorer、Arke 或 ZSDesk 里打开, 也可以开新标签页。用资源管理器时, 已经开着的文件夹直接切换过去, 不再另外打开。[详情](File-Managers-zh)

### 打字即搜和搜索当前文件夹
打开 **打字即搜** 后 (默认关闭, 偏好设置 → 文件搜索), 在资源管理器的文件列表里直接打字, 列表上弹出一个小面板搜索这个文件夹和它的子文件夹, 选中的结果在列表里同时选中, 和 Listary 一样; 在 "此电脑" 里按盘符字母进入那个盘。系统命令 **搜索当前文件夹** (`SearchHere`) 在资源管理器、Total Commander、Directory Opus 或 Arke 里运行, 或者给它设个热键, 用搜索窗口搜当前文件夹。[详情](File-Search-zh#搜索当前文件夹)

![打字即搜: 资源管理器文件列表上的面板](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/typetosearch-explorer.png)

### 截图
截取区域、窗口或控件, 加上箭头、方框、文字、序号和马赛克, 然后复制、保存或贴在屏幕最前面. 还有自动滚动的长截图、录屏 (MP4 / GIF) 和识别图片里的文字; 不联网, 不上传. [详情](Screenshots-zh)

### 一键加日期
重命名时按 `Ctrl+D` 在扩展名前加上或更新日期: `Report.docx` → `Report - 23.09.2026.docx`。[详情](Date-Stamp-zh)

![一键加日期](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-datestamp.png)

## 脚本和自动化

### 脚本
把 `.ahk`、`.ps1`、`.py` 或 `.bat` 脚本放进 `Scripts\` 文件夹, 在搜索窗口里运行, 可以带参数、在后台运行或显示输出; [脚本库](https://zhugecaomao.github.io/ALTRun/#scripts) 里有现成的。脚本的设置和 API key 放在 偏好设置 → 环境变量 ([脚本的设置和 API key](Scripts-zh#脚本的设置和-api-key))。[详情](Scripts-zh)

![脚本](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-scripts.png)

### 脚本实时结果
脚本可以在你打字时列出结果, 和 Alfred 的 Script Filter 一样: 项目、服务器、Total Commander 命令、翻译...[详情](Scripts-zh#实时结果)

![脚本实时结果](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/script-filter.png)

### 文件夹同步
用 Windows 自带的 robocopy 让两个文件夹保持一致; 镜像前先预览会删除什么, 同步窗口显示进度。[详情](Sync-Tasks-zh)

![文件夹同步](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/sync-preview.png)

### 延迟启动
登录几分钟后再启动 OneDrive 等程序, 让桌面更快可用 (脚本库里的脚本)。[详情](Delayed-Start-zh)

![延迟启动](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/delayedstart.png)

### PT 工具箱
给结构工程师: 钢筋和网片面积、所需钢筋根数、SPF2M 预应力束线型 (脚本库里的两个脚本)。[详情](PT-Tools-zh)

![PT 工具箱](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/pttools.png)

## 外观和设置

### 主题和语言
22 套内置主题, 每套三种密度, 可以跟随 Windows 浅色 / 深色模式, 也可以自己做 (用[在线主题生成器](https://zhugecaomao.github.io/ALTRun/theme.html)); 简体中文、繁體中文、English、日本語界面。[详情](Themes-zh)

![主题和语言](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-appearance.png)

### 偏好设置和设置文件
所有设置都在偏好设置里 (`Ctrl+,`), 每项下面有一行说明, `F1` 打开对应的说明页; 也可以直接改 `ALTRun.json` (`F4`), 保存后自动重新加载。[详情](Configuration-zh)

![偏好设置和设置文件](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-general.png)

### 使用统计
每天用了每个功能多少次; 只记次数。[详情](Usage-zh#使用统计)

![使用统计](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-usage.png)

### 更新、便携、隐私
一键更新, 保留设置; 设置和数据在 `Data\` 文件夹 (默认在程序旁边); 不收集遥测数据。遇到问题时, 偏好设置 → 高级 → 诊断 → "报告问题..." (或输入 `report`) 整理好报告需要的内容, 不含设置和搜索内容 ([怎样报告问题](FAQ-zh#怎样报告问题))。[详情](Installation-zh#一键更新)
