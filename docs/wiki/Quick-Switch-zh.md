[English](Quick-Switch) · **中文**

# 对话框快速跳转 (Quick Switch)

在 Windows 的打开 / 保存对话框里, 快速跳到已经打开的文件夹, 不必重新浏览目录。文件夹面板的使用方式和设置见[对话框文件夹面板](Quick-Switch-Panel-zh)。

![对话框快速跳转: Ctrl+G 让对话框跳到资源管理器打开的文件夹, 再用文件夹面板的搜索框跳到另一个](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-quickswitch.png)

## 快捷键

在标准的打开 / 保存文件对话框里:

- `Ctrl+G`: 跳到最近用过的文件管理器当前的文件夹: Total Commander、Directory Opus、Arke、ZSDesk 或资源管理器。ALTRun 按窗口从前到后找到这五种里的第一个, 所以同时开着几个时用的是最近用过的那个; [文件夹面板](Quick-Switch-Panel-zh) 里列出了所有窗口的文件夹
- `Ctrl+Shift+G`: 打开文件夹面板并把光标放到搜索框, 用键盘选择目标文件夹或文件

跳转时, 文件名框里原来的内容会保留。例如另存为对话框预填的文件名不会被清掉。

## 自动跳转

在偏好设置 → 对话框跳转里打开“自动跳转”后, 从 Total Commander、Directory Opus、Arke、ZSDesk 或资源管理器切换到打开 / 保存对话框时, ALTRun 会自动跳到刚才那个窗口当前的文件夹。怎么切换过去都可以 (任务栏、Alt+Tab、点对话框的标题栏)。标准的打开 / 保存对话框用窗口消息把文件夹填进文件名框并让对话框跳过去, 不模拟按键; 另存为已经填好的文件名会保留。

再勾选 “对话框打开时也跳到最近用过的文件管理器的文件夹” (`AutoSwitchOnOpen`, 默认关), 对话框刚打开时也会跳一次, 跳到最近用过的 (最前面的) Total Commander / Directory Opus / Arke / ZSDesk / 资源管理器窗口的文件夹, 例如在资源管理器里看完文件夹, 再到 Word 里按 Ctrl+O。它会盖掉程序自己记住的文件夹 (例如另存为建议的位置), 所以默认关; “不自动跳转的对话框” 也适用。

在 “对话框” 一节勾选 “标准的打开 / 保存对话框” (`ahk_class #32770`, 默认勾选; 只认有资源管理器文件列表的对话框, "系统信息" (msinfo32) 这类本身是对话框的程序窗口不算); “浏览文件夹对话框” (默认勾选) 是只有文件夹树的旧式选择文件夹对话框 (见下文); 其它程序自己画的对话框写在 “其它对话框” 里 (点 **编辑...**, 每行一个), 例如 WPS 的 `ahk_class Qt5QWindowIcon` (ALTRun 把文件夹路径输入到对话框的文件名框里再按回车, 大多数 Qt、GTK、Java 的文件对话框都能这样跳转)。“不生效的窗口” 里的窗口不跳转 (这几个列表也是点 **编辑...**, 每行一个窗口; 把左下角的查找工具拖到窗口上就能添加, 见 [查找工具](Window-Switching-zh#把窗口加入列表-查找工具)); “不自动跳转的对话框” 只关闭自动跳转, 手动热键仍然可用。

## 浏览文件夹对话框

很多程序选择文件夹时还在用旧式的 "浏览文件夹" 对话框: 只有一棵文件夹树和 确定 / 取消, 没有文件列表。文件夹面板和 `Ctrl+G` 在这里也能用: 文件夹树会展开并选中目标文件夹, 确定还是由你自己点 (在这种对话框里按回车就等于确定)。不想在这种对话框里使用时, 在 “生效的窗口” 里取消 “浏览文件夹对话框” (`BrowseDialogs`)。以管理员身份运行的程序见下一节。

## WinRAR 和 7-Zip 的解压窗口

WinRAR 的 "解压路径和选项" 和 7-Zip 的 "解压" 窗口 (还有 7-Zip 文件管理器的 "复制" / "移动") 也算: 按 `Ctrl+G` 或在文件夹面板里点一下, 文件夹会填进目标路径框, 别的什么都不做。在这里按回车或确定就会开始解压, 所以 ALTRun 都不按: 看好其它选项后自己点确定。这些窗口不会自动跳转 (程序默认给的是以压缩包命名的文件夹, 自动跳转会把它换掉)。不想在这些窗口里使用时, 在 “生效的窗口” 里取消 “WinRAR / 7-Zip 解压窗口” (`ExtractDialogs`)。以管理员身份运行的程序里不支持。

## 企业微信等: 用地址栏跳转

标准的打开 / 保存对话框, ALTRun 是把文件夹填进文件名框再按 "确定" 跳转的: 一般的对话框收到 "确定" 时, 文件名框里是文件夹就进入这个文件夹。有的程序把这一步当成 "选中了这个文件夹": 企业微信 (`WXWork.exe`) 的发送文件对话框会把文件夹直接加到聊天窗口里, 而不是进入它 (#600). QQ (`QQ.exe`) 的发送文件对话框也要用这种跳转 (#1010).

这类程序的对话框改用地址栏跳转: ALTRun 按 `Alt+D` 进入地址栏, 把文件夹路径一次写进去 (不逐字输入; 写不进时才逐字输入), 再按回车。地址栏里的回车只会进入文件夹, 不会选中它。

一次只跳转一个文件夹: 跳转还没完成时又点了面板里的另一个文件夹, 第二次跳转会等第一次完成后再进行, 两个路径不会混在一起。

- 企业微信和 QQ 默认就这样跳转, 不用设置: 企业微信在设置 `AddressBarDialogs` 里 (`["ahk_exe WXWork.exe"]`), QQ 是程序内置的, 旧版本保存的设置也有效.
- 偏好设置里没有这一项。别的程序也有同样问题时 (跳转后对话框关掉, 文件夹被当成选中的项目), 在 ALTRun.json 的 `Extensions.QuickSwitch.AddressBarDialogs` 里加一行, 例如 `"AddressBarDialogs": ["ahk_exe WXWork.exe", "ahk_exe 程序.exe"]`, 然后重启 ALTRun; 也欢迎在 [Issues](https://github.com/zhugecaomao/ALTRun/issues) 告诉我, 我把它内置进程序.
- 只对标准对话框 (`ahk_class #32770`) 有用; 程序自己画的对话框本来就是输入路径再按回车。
- 用按键跳转, 对话框要在最前面: 点面板、按 `Ctrl+G` 时就是这样。自动跳转会等按键和鼠标都松开 (例如 Alt+Tab 松开 Alt) 再跳。

## 以管理员身份运行的程序

Windows 不让普通权限的程序控制以管理员身份运行的窗口, 所以默认 ALTRun 不能在这些程序 (安装程序、用 "以管理员身份运行" 打开的工具) 的对话框里跳转; 在那里跳转时每个对话框提示一次。在 “生效的窗口” 里勾选 “以管理员身份运行的程序的对话框” (`AdminDialogs`) 后, ALTRun 建一个计划任务 (这时确认一次 UAC), 之后每次启动都用它以管理员身份运行一个**小助手** (不再弹 UAC), 退出时一起退出。这样在那里的跳转和别处一样: 快捷键、文件夹面板、自动跳转, 打开 / 保存对话框和浏览文件夹对话框都可以。ALTRun 本身还是普通权限, 从它打开的程序、拖放文件、网络驱动器都不受影响。这个小助手和 [管理员窗口里的 CapsLock 切换](Hotkeys-zh#capslock-切换输入法) 是同一个, 两个选项共用一个计划任务; 两个都取消勾选时删掉计划任务 (再确认一次)。

小助手只做跳转: 只接受前台的、以管理员身份运行的程序的标准打开 / 保存或浏览文件夹对话框, 目标必须是存在的文件夹的完整路径, 也不会替你点打开或保存。用这个选项时请把 ALTRun 放在只有管理员能修改的文件夹 (例如 `C:\Program Files`): 计划任务不经确认就以管理员权限运行 ALTRun。文件夹不用管理员权限就能修改时, ALTRun 会提醒。快捷键 (`Ctrl+G`、`Ctrl+Shift+G`) 在这些对话框里也能用: ALTRun 收不到那里的按键, 由小助手接住, 只告诉 ALTRun 按了哪个快捷键 (跳到哪里仍由 ALTRun 决定, 再交给小助手检查后跳转); 在别的窗口里还是 ALTRun 自己处理, 不会触发两次。

## 文件夹从哪里读取

都不经过剪贴板, 不会把路径写进 Windows 剪贴板历史 (`Win+V`):
- **Total Commander**: 通过其 `WM_COPYDATA` 接口直接读取 (需要 TC 8.0 或更新)
- **Directory Opus**: 用 Opus 自带的 `dopusrt.exe /info …,paths`, 它列出每个 Opus 窗口的标签页 (在正在运行的 `dopus.exe` 旁边找到, 不用设置)。只在开着 Opus 窗口、真正需要文件夹时运行 (按热键、自动跳转, 或对话框出现时的面板; 面板先显示其它文件夹, Opus 的稍后补上), 1.5 秒内的结果直接复用。打开调试日志时会记下每次读取的耗时 (`Perf: Directory Opus paths … ms`)
- **Arke** (0.8.0 及以上): 通过它的 `WM_COPYDATA` 接口直接读取, 一次请求得到所有窗口: 每个窗口当前标签页的当前窗格, 分屏时还有另一个窗格。主页、搜索结果、回收站和远程位置不算文件夹。见 [文件管理器](File-Managers-zh#arke)
- **ZSDesk** (0.3.6 及以上): 每个窗口当前显示的标签页的文件夹, 读的是 ZSDesk 给 Listary 准备的隐藏窗口的文字。搜索结果和虚拟位置不算文件夹。见 [文件管理器](File-Managers-zh#zsdesk)
- **资源管理器**: Shell 窗口列表

各文件管理器支持什么、怎么设置: [文件管理器](File-Managers-zh)。

网络文件夹 (`\\server\share`、映射的网络驱动器) 要在 0.5 秒内有响应, 否则不跳转: 服务器离线时不这样做 ALTRun 会卡住约 20 秒。打开调试日志时会记下是哪个文件夹没有响应。

## 相关设置

![偏好设置 → 对话框跳转](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-quickswitch.png)

在偏好设置 → 对话框跳转中可修改热键、适用窗口和自动跳转行为。对应设置文件为 `Extensions.QuickSwitch`:

| 设置 | 默认值 / 作用 |
|---|---|
| `Enabled` | `1` = 启用 Quick Switch |
| `Hotkey` | 跳转热键, 默认 `Ctrl+G`: 跳到最近用过的 Total Commander / Directory Opus / Arke / ZSDesk / 资源管理器窗口当前的文件夹 (设置版本 6 以前叫 `TotalCmdHotkey`) |
| `AutoSwitch` | 从 Total Commander、Directory Opus、Arke、ZSDesk 或资源管理器切换到对话框时自动跳转, 默认 `0` (关) |
| `AutoSwitchOnOpen` | 对话框刚打开时也跳一次, 跳到最近用过的文件管理器的文件夹, 默认 `0` (关) |
| `StandardDialogs` | `1` = 在标准的打开 / 保存对话框 (`ahk_class #32770`) 里生效 |
| `DialogWindows` | 其它生效的对话框 (程序自己画的对话框), 窗口条件列表, 默认 `[]` |
| `BrowseDialogs` | `1` = 也在只有文件夹树的 "浏览文件夹" 对话框里生效 |
| `ExtractDialogs` | `1` = 也在 WinRAR / 7-Zip 的解压窗口里生效: 只填目标路径框 (见上文); 默认 `1` |
| `AdminDialogs` | `1` = 也在以管理员身份运行的程序的对话框里生效, 由一个管理员权限的小助手跳转 (见上文); 默认 `0` |
| `ExcludeWindows` | 完全排除的窗口, [对话框文件夹面板](Quick-Switch-Panel-zh) 也不出现 (列表), 默认 `["ahk_class SysListView32", "ahk_exe Explorer.exe"]`。测试版 2026.12.16.7 及以前还有 `ahk_exe TOTALCMD64.exe`, Total Commander 里的打开 / 保存对话框 (例如查看器 F3 里的 "打开") 没有面板; 这些版本保存的设置里还留着这一行, 要在 **不生效的窗口** 里删掉才能在那里用。TC 自己的复制、解压等窗口不是标准对话框, 不受影响 |
| `AutoSwitchExclude` | 不自动跳转、但仍可手动操作的窗口 (列表), 默认 `[]` |
| `AddressBarDialogs` | 用地址栏跳转的标准对话框 (列表), 默认 `["ahk_exe WXWork.exe"]` (企业微信); QQ 是内置的; 偏好设置里没有, 见 [企业微信等: 用地址栏跳转](#企业微信等-用地址栏跳转) |

窗口条件写 `ahk_exe 程序.exe`、`ahk_class 窗口类名` 或者标题的一部分, 列表里每项一个, 例如 `"ExcludeWindows": ["ahk_exe KeePass.exe", "ahk_class SysListView32"]`。

[对话框文件夹面板](Quick-Switch-Panel-zh)有独立设置页, 可自动显示在打开 / 保存对话框附近。
