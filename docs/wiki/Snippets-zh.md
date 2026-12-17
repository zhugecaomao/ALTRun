[English](Snippets) · **中文**

# 文字片段
常用的文字 (签名、地址、模板...) 存成片段, 搜索名称、关键字或正文里的词, `Enter` 粘贴到呼出 ALTRun 之前的窗口。输入 `snip` 列出全部片段, `snip xxx` 只在片段里搜索 (还没输完整时, 例如 `sni`, 列表最后有一行提示, 按 `Enter` 补全成 `snip `)。想一个键直接打开这个列表, 在 偏好设置 → 文字片段 里设一个热键 (默认没有)。[剪贴板历史](Clipboard-zh) 也可以在条目后面列出匹配的片段: 偏好设置 → 剪贴板历史 → "也列出匹配的文字片段"。

![偏好设置 → 文字片段](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-snippets.png)

| 字段 | 说明 |
|---|---|
| 名称 (Name) | 必填, 显示在搜索结果里, 也用来搜索。写成容易想到的几个词, 例如 `PT quotation` |
| 关键字 (Keyword) | 可选, 短一点, 例如 `pq`。搜索时输入完全相同的关键字排在最前面; 自动展开时输入 `;pq`。可以写几个, 用逗号分隔 (例如 `sig, signature`), 每个都能搜索和自动展开。前缀加关键字最多 40 个字符 (默认前缀 `;` 时关键字最多 39 个), 不能有空格, 太长时保存前会提示 |
| 正文 (Text) | 必填, 粘贴的内容, 可以多行, 可以用下面的占位符。正文里的词也能搜到 (至少输入 3 个字符, 不想搜正文时在偏好设置里关掉) |
| 自动展开 (AutoExpand) | 在任何程序里输入 `;关键字` 时直接替换成正文 |

**复制片段** (2026.12.16 起): 偏好设置 → 片段 → 在片段上右键 → **复制一份...**, 打开编辑对话框, 内容是这个片段的副本, 改一改就是一个新片段, 例如同一段话的另一种语言.

- **名称**: 原来的名称后面加上还没用过的编号: `Signature (2)`; 复制 `Signature (2)` 得到 `Signature (3)`, 不是 `Signature (2) (2)`; `Report (2026)` 当作年份, 得到 `Report (2026) (2)`
- **正文** 和 **自动展开**: 原样复制
- **关键字**: 留空, 因为两个片段用同一个关键字时搜索会都找到, 自动展开却只有一个生效; 请输入新的关键字

按 确定 把副本加进列表 (在偏好设置里按 确定 / 应用 保存); 取消则不添加, 原片段不变. 自定义命令也有这一项, 见 [自定义命令](Custom-Commands-zh).

## 占位符
粘贴时替换:

| 占位符 | 替换为 |
|---|---|
| `{date}` | 今天的日期, 格式同 [一键加日期](Date-Stamp-zh) 的 DateFormat (默认 `dd.MM.yyyy`) |
| `{time}` | 当前时间 `HH:mm` |
| `{datetime}` | 日期 + 时间 |
| `{clipboard}` | 剪贴板里的文字 |
| `{date:yyyy-MM-dd}` `{time:HH:mm:ss}` | 自己指定格式 ([FormatTime](https://www.autohotkey.com/docs/v2/lib/FormatTime.htm) 的写法, 例如 `dddd` 星期几) |
| `{date+7}` `{date-1:dd.MM}` | 往后 / 往前几天的日期, 也可以带格式 |
| `{clipboard:1}` `{clipboard:2}` | 剪贴板历史里往前第 1、2 条文字 (和 Alfred 一样; `{clipboard}` 是现在的剪贴板; 跳过文件和图片) |
| `{uuid}` | 随机生成的 UUID, 每个都不一样 |
| `{cursor}` | 粘贴后光标停在这里 |
| `{enter}` `{tab}` | 在这里按一下 `Enter` / `Tab` 键 (见下面) |

### 按 Enter 或 Tab: `{enter}` `{tab}`
文字里的换行和制表符是字符: 在单行输入框里会被忽略或原样贴进去, 不会起确认作用。`{enter}` 和 `{tab}` 则是真的按一下这个键, 在它前面的文字贴好之后:

| 片段内容 | 在哪里输入 | 结果 |
|---|---|---|
| `微软雅黑{enter}` (关键字 `yh`) | PowerPoint 的字体框: `;yh` | 填入字体名并确认, 和按了 Enter 一样 |
| `张三{tab}zhangsan@example.com{tab}+65 1234 5678` | 表单的第一个框 | 填三个框, 用 Tab 跳到下一个 |
| 开头写 `{tab}` | 任何地方 | 先按 Tab, 再贴文字 |

- 大小写都可以 (`{Enter}`、`{TAB}`)
- `{cursor}` 只在最后一个 `{enter}` / `{tab}` 后面才有效 (光标不能退回到按键之前); 前面的会被去掉
- `{enter}` 是真的按 Enter: 在聊天窗口里会发出消息, 在对话框里可能按下默认按钮
- 最后一个 `{enter}` / `{tab}` 后面只有换行时, 这些换行不会输入: 输入框末尾多按一个回车很难看出来, 而粘贴它会落到按键之后的焦点上 (在 PowerPoint 里就是选中的文本框)。要按两次 Enter 就写 `{enter}{enter}`; 按键后面还有别的文字 (例如 `{enter}` 换行再写一段) 照常粘贴
- 放入文字的占位符 (`{clipboard}` 等) 不会按键, 即使那段文字里有 `{enter}`

## 自动展开
在任何程序里输入 `;关键字` (例如 `;sig`), 输入的文字自动删掉并换成片段正文, 和 Alfred 的 Snippet 一样。前缀 `;` 是为了避免平时打字误触发, 可以在 `Features.Snippets.ExpandPrefix` 修改。单个片段不想自动展开时, 在编辑窗口里取消 "自动展开" (`"AutoExpand": 0`), 仍然可以搜索。在 ALTRun 自己的搜索窗口、Windows 的密码输入框和 [不展开的窗口](#不展开的窗口) 里不会展开。

想看哪个触发词展开哪个片段: 在搜索窗口输入 `snip`, 每个片段的第二行开头就是展开它要输入的文字 (`;sig, ;signature · 粘贴片段 · ...`); 偏好设置 → 片段 里也列着。

![输入 snip 列出全部片段, 每个都写着展开它的触发词](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/snippets.png)

![自动展开: 在记事本里输入 ;thx 展开成回复邮件, 光标停在 "Hi" 后面](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-snippets.png)

## 不展开的窗口
偏好设置 → 文字片段 → "不展开的窗口" (`Features.Snippets.ExpandExclude`): 在这些窗口里输入 `;关键字` 不会展开, 适合远程桌面、密码管理器、游戏, 或者本来就要输入 `;` 开头文字的程序。

- 点 **编辑...**, 每行写一个窗口, 例如 `ahk_exe mstsc.exe`、`ahk_exe KeePass.exe`、`ahk_class Notepad`; 也可以把左下角的查找工具拖到那个窗口上 ([查找工具](Window-Switching-zh#把窗口加入列表-查找工具))
- 每一项可以是:
  - `ahk_exe 程序名.exe`: 这个程序的所有窗口 (程序名在任务管理器 → 详细信息里可以看到)
  - `ahk_class 窗口类名`: 这一类窗口
  - 窗口标题里的一段文字 (区分大小写), 例如 `远程桌面连接`
- 默认: 远程桌面程序 Windows 远程桌面 (`mstsc.exe`)、ToDesk、向日葵 (`SunloginClient.exe`)、AnyDesk、TeamViewer、RustDesk, 和密码管理器 KeePass、KeePassXC
- 远程桌面: 在远程桌面窗口里打的字先经过这台电脑, 这里的 ALTRun 也会展开, 传到远程电脑时结果就不对了 (例如只剩一个 `v`, 或者什么都没有); 应该由远程电脑上的 ALTRun 展开。在浏览器里用的远程桌面 (Chrome 远程桌面): 填窗口标题里的一部分 (一般是远程电脑的名字) 加上浏览器, 例如 `OFFICE-PC ahk_exe msedge.exe` (Chrome 是 `ahk_exe chrome.exe`), 其他浏览器窗口照常展开
- 不管这里怎么设, ALTRun 自己的搜索窗口和 Windows 的密码输入框里都不会展开
- 只想让某一个片段不展开时, 在它的编辑窗口里取消 "自动展开" 即可, 不用加到这里

## 粘贴方式
`Features.Snippets.PasteMode`:
- `Auto` (默认): 100 个字符以内的单行文字直接输入 (马上出来, 不动剪贴板); 多行、带 Tab、更长或有 emoji 的用剪贴板
- `Clipboard`: 临时借用剪贴板 + `Ctrl+V`, 之后还原剪贴板 (2026.10.14 以前的默认值, 升级时改成 `Auto`)
- `Type`: 逐字输入, 适合不接受粘贴的程序

**Windows 7 / 8 / 8.1 的控制台** (cmd, PowerShell: 窗口类 `ConsoleWindowClass`) 不认 `Ctrl+V`, 只显示 `^V`, 所以 ALTRun 在这里总是逐字输入, 不管这个设置是什么, 片段和剪贴板历史都一样。换行就是 Enter, 多行的片段会一行一行执行; 文字里的 Tab 等于按 Tab 键 (在 cmd 里会补全文件名)。Windows 10 起, 以及其他终端 (Windows Terminal, mintty, PuTTY) 不变。

剪贴板历史也用这个设置, 但粘贴的内容会留在剪贴板里: `Auto` 和 `Clipboard` 都通过剪贴板粘贴 (不用还原, 所以没有等待); `Type` 逐字输入后也放进剪贴板。

**Windows 11 的记事本** 读取按键比按键到达晚: 一次发出一整串按键时, `Ctrl+V` 只出来一个 `v`, 逐字输入的文字全变成最后一个字。在它的文本框 (`RichEditD2DPT`) 里 ALTRun 改成一个一个发送, 中间稍停 (逐字输入每个字约 20 毫秒, `Ctrl+V` 约 60 毫秒); 其他地方仍然一次发出, 更快。

## 批量导入 / 导出
偏好设置 → 文字片段 → "更多 ▾":
- **从表格导入**: 把 Excel 里选中复制的单元格粘贴进来, 或者点 "打开文件" 读取 CSV / TSV 文件 (UTF-8, 或者系统默认编码, 例如中文 Excel 保存的 GBK)。列的顺序: 名称 | 关键字 | 正文 | 自动展开 (可选, `1` / `0`, 空白 = 打开)。第一行是表头时自动跳过; 正文是空的行跳过; 没有名称时用关键字或正文的第一行
- 关键字和已有的片段相同 (不分大小写; 没有关键字时名称相同) 的会更新, 其它的加在后面。关键字太长或有空格 (不能自动展开) 时, 这一条的自动展开会关掉
- 导入后要在偏好设置里点 "确定" 或 "应用" 才保存; 点 "取消" 就不导入
- **导出为 CSV**: 包括表头, UTF-8 带 BOM, 可以直接用 Excel 打开修改后再导入
- **添加示例** (同一个菜单里): 补上还没有的默认片段 (名称或关键字相同的算已有), 并提示添加了几个、跳过了几个; 点 "确定" / "应用" 后保存
