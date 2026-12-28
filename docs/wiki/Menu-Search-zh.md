[English](Menu-Search) · **中文**

# 菜单搜索

把打开 ALTRun 之前那个程序的菜单栏变成可搜索的列表: 输入 `m` 和命令名的一部分, `Enter` 就在那个程序里执行, 和在菜单里点一样。每行显示命令在菜单里的位置和快捷键, 用着用着就记住快捷键了。

![在记事本上输入 m 加空格, 列出它的菜单栏](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/menu-search.png)

## 找命令
在程序的窗口里打开 ALTRun (程序在前台时按你的热键), 然后:

| 输入 | 得到 |
|---|---|
| `m` | 一行提示; `Enter` 或 `Tab` 补全成 `m ` |
| `m ` (`m` 加空格) | 菜单栏里的所有命令, 按菜单里的顺序 |
| `m save` | `Save`、`Save As...` 等名字里有 "save" 的命令 |
| `m recent` | `File › Recent` 子菜单里的命令: 命令上面的菜单名也参与匹配 |
| `m ctrl+o` | 快捷键是 `Ctrl+O` 的命令 |
| `m bc` | 拼音首字母也可以: 中文菜单里的 `保存` (`bc`) |

每行: 命令名, 下面是它在菜单里的位置和快捷键, 例如 `Open` 下面是 `File  ·  Ctrl+O`。
- 菜单里打了勾的命令显示 `✓` (`Word Wrap` 下面是 `✓ View`)
- 灰色的命令也列出, 写着 "现在不可用", 不执行; 灰色的子菜单不列出
- 名字里的 `&` (带下划线的字母) 和 `(&F)` 会去掉
- 输入时以前选过的命令排在前面, 和 ALTRun 其他地方一样 ([学习排序](Usage-zh#学习排序))

## 执行命令
`Enter` (或双击) 把程序窗口切回前台, 在那里执行命令, 和在菜单里点一样: 会打开对话框的命令就在那个程序里打开对话框。

执行前会再检查一次: 这期间命令已经从菜单里去掉或变灰, 或者窗口已经关闭, 会提示一下, 不执行。

## 支持哪些程序
有标准 Windows 菜单栏的程序都可以, 例如 Notepad4、SumatraPDF、7-Zip、Total Commander 和很多传统程序。其他程序没有 ALTRun 能读的菜单, 列表里会显示一行提示:

| 程序 | `m ` 显示 |
|---|---|
| 标准菜单栏 | 它的命令 |
| 功能区 (Office、AutoCAD)、浏览器、自己画菜单栏的程序 (Electron、Qt、Windows 11 新的记事本和画图) | "… 没有可以搜索的菜单栏" |
| 菜单栏里的项 Windows 没有存文字 | "… 的菜单栏里没有可以列出的命令" |
| 在桌面或任务栏上打开 ALTRun | "先在程序的窗口里打开 ALTRun, 再输入 m" |

- Total Commander: 它的菜单项都是自己画的, 照样能列出。装了 [TC Commands](Scripts-zh#例子-total-commander-命令面板) 脚本时, 第一行提示 `tc` 能列出 Total Commander 的全部命令, 菜单里没有的也有; 在这一行按 `Enter` 输入 `tc `
- 程序打开时才填内容的子菜单 (例如最近打开的文件列表) 在这里是空的
- 以管理员身份运行的程序, 在 ALTRun 不是管理员时不接受 ALTRun 发的命令: 会提示一下

## 给它设热键
偏好设置 → 热键 → 添加...: 动作选 "在 ALTRun 中搜索", 搜索文字填 `m ` (带空格), 例如设成 `Ctrl+Shift+M`。在程序里按下就直接列出这个程序的菜单。见 [自定义热键](Hotkeys-zh)。

## 设置
偏好设置 → 功能: "菜单搜索" 打开或关闭; "书签和窗口" 标签里的 "菜单关键字" 设置关键字.

| 设置 | 默认 | 说明 |
|---|---|---|
| `Features.Menu.Enabled` | `1` | 打开或关闭菜单搜索 |
| `Features.Menu.Keyword` | `m` | 列出菜单 (`m `) 和搜索菜单 (`m 关键词`) 的关键字 |

想换关键字 (例如 `m` 已经是你自己的关键字, 换成 `mm`), 改 "关键字"。菜单搜索不出现在普通搜索里, 只用关键字; 它的命令也不加进最近使用。

## 原理
ALTRun 读取打开它之前在前台的那个窗口的菜单栏 (`GetMenu`、`GetMenuItemInfo`、`GetMenuString`), 输入 `m ` 时读一次; 换了窗口或过了 3 秒再读。`Enter` 给那个窗口发 `WM_COMMAND` 和命令的编号, 和 Windows 在菜单里点这个命令时一样。不往别处发任何东西。测试版 2026.12.16.25 之前这是脚本库里的 Menu Commands 脚本; 如果保存过, 把 `Scripts\` 文件夹里的 `Menu Commands.ahk` 删掉。

## 相关页面
- [窗口切换](Window-Switching-zh): `w` 切换到已经打开的窗口
- [脚本扩展](Scripts-zh): TC Commands (`tc`) 列出 Total Commander 的全部命令
- [搜索与快捷键](Usage-zh): 关键字和结果怎么排序
