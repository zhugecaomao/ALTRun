[English](Quick-Switch) · **中文**

# 对话框快速跳转 (Quick Switch)

在 Windows 的打开 / 保存对话框里, 快速跳到已经打开的文件夹, 不必重新浏览目录。文件夹面板的使用方式和设置见[对话框文件夹面板](Quick-Switch-Panel-zh)。

![对话框快速跳转: Ctrl+G 让对话框跳到资源管理器打开的文件夹, 再用文件夹面板的搜索框跳到另一个](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/demo-quickswitch.png)

## 快捷键

在标准的打开 / 保存文件对话框里:

- `Ctrl+G`: 跳到最近用过的文件管理器当前的文件夹: Total Commander、Directory Opus、XYplorer、Arke、ZSDesk 或资源管理器。ALTRun 按窗口从前到后找到这六种里的第一个, 所以同时开着几个时用的是最近用过的那个; [文件夹面板](Quick-Switch-Panel-zh) 里列出了所有窗口的文件夹
- `Ctrl+Shift+G`: 打开文件夹面板并把光标放到搜索框, 用键盘选择目标文件夹或文件

跳转时, 文件名框里原来的内容会保留。例如另存为对话框预填的文件名不会被清掉。

## 自动跳转

在偏好设置 → 对话框跳转 → “打开对话框时” 里勾选 “从文件管理器切换到对话框时” (`AutoSwitch`) 后, 从 Total Commander、Directory Opus、XYplorer、Arke、ZSDesk 或资源管理器切换到打开 / 保存对话框时, ALTRun 会自动跳到刚才那个窗口当前的文件夹。怎么切换过去都可以 (任务栏、Alt+Tab、点对话框的标题栏)。标准的打开 / 保存对话框用窗口消息把文件夹填进文件名框并让对话框跳过去, 不模拟按键; 另存为已经填好的文件名会保留。

再勾选 “对话框打开时, 跳到最近用过的文件管理器的文件夹” (`AutoSwitchOnOpen`, 默认关), 对话框刚打开时也会跳一次, 跳到最近用过的 (最前面的) Total Commander / Directory Opus / XYplorer / Arke / ZSDesk / 资源管理器窗口的文件夹, 例如在资源管理器里看完文件夹, 再到 Word 里按 Ctrl+O。它会盖掉程序自己记住的文件夹 (例如另存为建议的位置), 所以默认关; “不自动跳转的对话框” 也适用。

“支持的对话框” 是一张表: 打勾表示在那里可以用, 灰色的字写着这一行管什么。鼠标停在一行上会显示更详细的说明。

| 这一行 | 适用范围 | 设置 |
|---|---|---|
| “Windows 打开 / 保存” | 大多数程序用的标准对话框 (窗口类 `#32770`): Microsoft Office、记事本、画图、Edge、Chrome、Firefox、AutoCAD 和 AutoCAD LT (见下文)、VS Code、Notepad++、LibreOffice 等。只认有资源管理器文件列表的对话框, "系统信息" (msinfo32) 这类本身是对话框的程序窗口不算 | `StandardDialogs` |
| “Windows 浏览文件夹” | 只有文件夹树的旧式选择文件夹对话框 (见下文) | `BrowseDialogs` |
| “WPS Office”、“GIMP”、“PDF-XChange Editor”、“Blender” | 这些程序自己画的对话框 (下文各有一节) | `WpsDialogs`、`GimpDialogs`、`PdfxDialogs`、`BlenderDialogs` |
| “WinRAR / 7-Zip” | 它们的解压窗口, 只填入文件夹 (见下文) | `ExtractDialogs` |
| “以管理员身份运行的程序” | 这些程序的对话框, 由一个小助手跳转; 盾牌表示 Windows 会要求确认 (见下文)。只有这一项默认没有勾选 | `AdminDialogs` |
| 你自己加的 (“自己添加的”) | 其它程序自己画的对话框, 例如 Java 程序的, 用表下面的 **检测...** 添加: ALTRun 把文件夹路径输入到对话框的文件名框里再按回车, 大多数 Qt、GTK、Java 的文件对话框都能这样跳转。暂时不用就取消勾选, 这一行还留着 | `DialogWindows`、`DialogWindowsOff` |

![鼠标停在表的一行上: 哪些程序用 Windows 的打开 / 保存对话框](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-quickswitch-row.png)

“不生效的窗口” 里的程序不跳转; “不自动跳转的对话框” 只关闭自动跳转, 手动热键仍然可用。怎么添加程序见下一节。

## 用检测添加程序

“支持的对话框” 的表、“不生效的窗口”、“不自动跳转的对话框” 都有 **检测...** 按钮, 不用知道窗口类和程序名:

1. 打开要添加的窗口。往表里加时, 要打开的是那个程序的打开或另存为对话框本身, 不是主窗口。
2. 点 **检测...**。ALTRun 的窗口变透明, 鼠标下的窗口加上红框, 鼠标旁边显示它的程序和标题。要找的窗口被别的窗口挡住时, 用 `Alt+Tab` 把它切到前面。
3. 点那个窗口, 它的程序就加进列表了。这一下只是选中窗口, 不会点到那个程序里。按 `Esc` 或点右键取消。
4. 点 **确定** 或 **应用** 保存。

也可以拖动: 在按钮上按住鼠标左键不放, 到窗口上再松开。用键盘时, 在按钮上按 `Space` 和点一下一样。

| 列表 | 检测加进去的 | 对什么有效 |
|---|---|---|
| “支持的对话框” | 窗口类和程序, 例如 `ahk_class SunAwtDialog ahk_exe javaw.exe` | 这个程序的这一类对话框。窗口类名每次临时生成的程序 (WPF、Windows Forms 等) 只加程序 |
| “不生效的窗口”、“不自动跳转的对话框” | 程序, 例如 `ahk_exe Teams.exe` | 这个程序的所有窗口 |

不需要添加时会说明原因:

- **这个对话框不用添加**: 表里已经有一行管它, 提示里写着是哪一行, 表里也会选中它。如果在这个对话框里不起作用, 看看那一行有没有勾上。
- **这个窗口已经在列表里了**: 同时显示是哪一行。
- **不像打开或另存为对话框** (只有 “支持的对话框”): 在这个窗口里用不了对话框跳转。对话框是按文件名框、文件列表和按钮认的; 程序自己画的没有这些控件, 按标题认 (打开、另存、选择、导入、导出, 或者英文的 Open、Save、Select、Import、Export、Browse)。

页面上只显示程序名, 列表是空的就显示 **(无)**。**高级...** 打开列表本身 (表的高级里是你自己加的那些行), 每行一个条件, 在里面删掉程序或者自己写规则 (`ahk_exe 程序.exe`、`ahk_class 窗口类名`、标题的一部分, 也可以几个写在一起), 左下角有 [查找工具](Window-Switching-zh#把窗口加入列表-查找工具)。“不生效的窗口” 默认的两行 (`ahk_class SysListView32` 和 `ahk_exe Explorer.exe`) 只在这里看得到: 它们让对话框跳转不影响资源管理器自己的窗口。

## 浏览文件夹对话框

很多程序选择文件夹时还在用旧式的 "浏览文件夹" 对话框: 只有一棵文件夹树和 确定 / 取消, 没有文件列表。文件夹面板和 `Ctrl+G` 在这里也能用: 文件夹树会展开并选中目标文件夹, 确定还是由你自己点 (在这种对话框里按回车就等于确定)。不想在这种对话框里使用时, 在 “支持的对话框” 一节取消 “浏览文件夹对话框” (`BrowseDialogs`)。以管理员身份运行的程序见下一节。

## WinRAR 和 7-Zip 的解压窗口

WinRAR 的 "解压路径和选项" 和 7-Zip 的 "解压" 窗口 (还有 7-Zip 文件管理器的 "复制" / "移动") 也算: 按 `Ctrl+G` 或在文件夹面板里点一下, 文件夹会填进目标路径框, 别的什么都不做。在这里按回车或确定就会开始解压, 所以 ALTRun 都不按: 看好其它选项后自己点确定。这些窗口不会自动跳转 (程序默认给的是以压缩包命名的文件夹, 自动跳转会把它换掉)。不想在这些窗口里使用时, 在 “支持的对话框” 一节取消 “WinRAR / 7-Zip 解压窗口” (`ExtractDialogs`)。以管理员身份运行的程序里不支持。

## AutoCAD 和 AutoCAD LT

AutoCAD 打开和保存图纸的对话框 (`Ctrl+O`、`Ctrl+Shift+S`) 就是 Windows 的标准对话框, 不用另外设置: 文件夹面板、`Ctrl+G`、自动跳转都能用。在偏好设置 → 对话框跳转里由 “Windows 打开 / 保存” 管 (默认勾选)。在 AutoCAD LT 2026 上试过。

- 只想让 AutoCAD 不跳转: 用 [检测](#用检测添加程序) 把它加到 “不生效的窗口”; 只想关掉自动跳转: 加到 “不自动跳转的对话框”。
- AutoCAD 不弹出对话框, 而是在命令行里问文件名: 它的系统变量 `FILEDIA` 是 0。输入 `FILEDIA`, 设成 1。
- 以管理员身份运行的 AutoCAD: 见 [以管理员身份运行的程序](#以管理员身份运行的程序)。

## WPS Office

WPS Office 的打开和另存为对话框是自己画的。国际版 (wps.com) 和国内版 (wps.cn) 的文字、表格、演示里, 文件夹面板、`Ctrl+G` 和自动跳转都和别的对话框一样用: ALTRun 把光标放进 **文件名** 框, 输入文件夹再按回车, WPS 就进入这个文件夹。另存为里的文件名会保留。

- 光标进了 **文件名** 框, ALTRun 才输入。没进去就什么都不输入, 对话框留在原来的文件夹, 所以跳转不会误存或误打开文件。
- WPS 的其它窗口 (打印、字体、查找和替换、提示) 不受影响。
- 国内版没有登录时, 另存为停在 “登录 WPS 保存至云盘” 这一页, WPS 不会进入输入的文件夹。先在左边 “本地位置” 里点一个位置 (例如 “此电脑”), 文件名会恢复, 再跳转就可以。
- 面板的搜索在这里只找文件夹, 不找文件。
- 以管理员身份运行的 WPS 里不支持。

不想在 WPS 里使用时, 在 “支持的对话框” 一节取消 “WPS Office” (`WpsDialogs`)。以前自己加的 `ahk_class Qt5QWindowIcon` 对 WPS 已经用不着, 可以删掉。

## GIMP

GIMP 的对话框也是自己画的。文件夹面板、`Ctrl+G` 和自动跳转在 **打开图像**、**作为图层打开图像**、**保存图像**、**保存图像的副本**、**导出图像** 里都能用:

| 对话框 | 跳转做什么 |
|---|---|
| 打开 | 对话框进入那个文件夹 |
| 保存、导出 | 文件夹写在文件名前面: `C:\Projects\Image.xcf`。文件名保留。下面的文件列表还显示原来的文件夹, 点 **保存** 或 **导出** 后文件存到新的文件夹里。再跳转一次, 换成新的文件夹 (先跳转再改文件名: 把整个框重新输入以后再跳转, 会截掉开头的几个字) |

- 跳转不会替你按 **保存** 或 **导出**: 在 GIMP 的对话框里, 框里有文件名时按回车就直接存盘。
- 按标题认对话框, GIMP 的界面是英文、简体中文、繁体中文或日文时有效。GIMP 用别的语言时, 把 GIMP 的语言换成其中一种 (编辑 → 首选项 → 界面)。
- 面板的搜索在这里只找文件夹, 不找文件。以管理员身份运行的 GIMP 里不支持。

不想在 GIMP 里使用时, 在 “支持的对话框” 一节取消 “GIMP” (`GimpDialogs`)。

## PDF-XChange Editor

PDF-XChange Editor 默认用 Windows 的标准对话框, 和别的程序一样能跳转。在 PDF-XChange 里取消 **Use system dialog boxes to open/save files and select folders** (Preferences → General) 以后, 它用自己画的对话框。文件夹面板、`Ctrl+G` 和自动跳转在两种对话框里都能用:

| 它自己画的对话框 | 跳转做什么 |
|---|---|
| 打开文件 (Open Files) | 对话框进入那个文件夹 |
| 另存为 (Save File As) | 对话框进入那个文件夹, 再把文件名填回去: `Plan.pdf` 还是 `Plan.pdf` |

- 通常半秒左右完成。PDF-XChange 列出文件夹时偶尔会忙 2 ~ 3 秒: 等文件名回来以后再点 **Save**。
- 对话框没有跟着走 (5 秒内没有显示那个文件夹) 时, ALTRun 就停在那里, 不会再按任何东西。这时文件名框可能是空的, 要重新输入文件名。
- 按 PDF-XChange 给对话框各部分起的内部名字识别, 不看标题, 所以应该和它的界面语言无关 (只在英文界面试过)。它的其它窗口, 例如消息框和偏好设置, 不受影响。
- 面板的搜索在这里只找文件夹, 不找文件。以管理员身份运行的 PDF-XChange 里不支持。
- 用 11.1 版试过。

不想在它自己画的对话框里使用时, 在 “支持的对话框” 一节取消 “PDF-XChange Editor” (`PdfxDialogs`)。

## Blender

Blender 的文件窗口 (**Blender 文件视图**, 英文界面是 **Blender File View**) 是它自己画的, 打开、另存为、追加、关联、导入、导出等都用这一个窗口。文件夹面板、`Ctrl+G` 和自动跳转都能用。跳转后窗口进入那个文件夹, 下面的文件名保留, 刚刚输入的名字也保留。

- 跳转的那一下 (通常 0.1 秒左右, 有时接近 1 秒), ALTRun 会把鼠标移到这个窗口里, 完成后移回原处: Blender 的快捷键只对鼠标所在的窗口有效。这期间你自己动了鼠标, 就停在你移到的地方。
- 跳转不会保存或打开文件。4 秒内 Blender 没有显示文件夹的输入框时 (例如正忙着处理很大的场景), ALTRun 就停在那里。
- 文件窗口要是单独的窗口, Blender 默认就是这样。在 Blender 里把 **File Browser** 设成 **Maximized Area** (Edit → Preferences → Interface) 以后, 文件显示在主窗口里, 这时不支持。
- 按窗口标题识别, 支持 Blender 的英文、简体中文、繁体中文和日文界面。用其它语言时, 把 Blender 的语言改成其中一种, 或者取消语言下面的 **Interface** (Edit → Preferences → Interface → Translation), 让界面用英文。
- 面板的搜索在这里只找文件夹, 不找文件。以管理员身份运行的 Blender 里不支持。
- 用 3.6、4.5 和 5.3 版试过。

不想在里面使用时, 在 “支持的对话框” 一节取消 “Blender” (`BlenderDialogs`)。

## 试过的软件

下面这些不用设置: 它们的打开和另存为就是 Windows 的标准对话框, 表里列出的对话框都试过 `Ctrl+G`。另存为里建议的文件名会保留。

| 软件 | 试过的对话框 |
|---|---|
| Microsoft Office (Word、Excel) | 另存为。文件 → 另存为 先显示 Office 自己的页面: 按 `F12` (打开是 `Ctrl+F12`), 或者在那一页点 **浏览** |
| 记事本、画图 | 打开、另存为 |
| Microsoft Edge 159、Google Chrome 159、Mozilla Firefox 162 | 打开文件、另存网页 |
| Visual Studio Code 1.151 | 打开文件、打开文件夹、另存为 |
| Notepad++ 8.9 | 打开、另存为 |
| LibreOffice 26.8 | 打开、另存为 (没有勾选 “使用 LibreOffice 对话框”, 默认就是这样) |
| Foxit PDF Reader (福昕阅读器) 2026.2、SumatraPDF 3.6、Krita 5.3 | 打开、另存为 |
| Inkscape 1.4 | 打开、另存为。这是老式对话框, 上面是 “查找范围” 下拉框, 没有地址栏: “搜索框搜索” 设为自动时, 面板在这里只搜文件夹 |
| AutoCAD LT 2026 | 见 [AutoCAD](#autocad-和-autocad-lt) |

其它大多数软件用的也是同样的对话框, 一样能用。

## 企业微信等: 用地址栏跳转

标准的打开 / 保存对话框, ALTRun 是把文件夹填进文件名框再按 "确定" 跳转的: 一般的对话框收到 "确定" 时, 文件名框里是文件夹就进入这个文件夹。有的程序把这一步当成 "选中了这个文件夹": 企业微信 (`WXWork.exe`) 的发送文件对话框会把文件夹直接加到聊天窗口里, 而不是进入它 (#600). QQ (`QQ.exe`) 的发送文件对话框也要用这种跳转 (#1010).

这类程序的对话框改用地址栏跳转: ALTRun 按 `Alt+D` 进入地址栏, 把文件夹路径一次写进去 (不逐字输入; 写不进时才逐字输入), 再按回车。如果 1 秒后对话框还在原处, 路径仍在地址栏里, 光标也在那里, 就再按一次回车。地址栏里的回车只会进入文件夹, 不会选中它。

一次只跳转一个文件夹: 跳转还没完成时又点了面板里的另一个文件夹, 第二次跳转会等第一次完成后再进行, 两个路径不会混在一起。

- 企业微信和 QQ 默认就这样跳转, 不用设置: 企业微信在设置 `AddressBarDialogs` 里 (`["ahk_exe WXWork.exe"]`), QQ 是程序内置的, 旧版本保存的设置也有效.
- 偏好设置里没有这一项。别的程序也有同样问题时 (跳转后对话框关掉, 文件夹被当成选中的项目), 在 ALTRun.json 的 `Extensions.QuickSwitch.AddressBarDialogs` 里加一行, 例如 `"AddressBarDialogs": ["ahk_exe WXWork.exe", "ahk_exe 程序.exe"]`, 然后重启 ALTRun; 也欢迎在 [Issues](https://github.com/zhugecaomao/ALTRun/issues) 告诉我, 我把它内置进程序.
- 只对标准对话框 (`ahk_class #32770`) 有用; 程序自己画的对话框本来就是输入路径再按回车。
- 用按键跳转, 对话框要在最前面: 点面板、按 `Ctrl+G` 时就是这样。自动跳转会等按键和鼠标都松开 (例如 Alt+Tab 松开 Alt) 再跳。

## 以管理员身份运行的程序

Windows 不让普通权限的程序控制以管理员身份运行的窗口, 所以默认 ALTRun 不能在这些程序 (安装程序、用 "以管理员身份运行" 打开的工具) 的对话框里跳转; 在那里跳转时每个对话框提示一次。在 “支持的对话框” 里勾选 “以管理员身份运行的程序” (`AdminDialogs`) 后, ALTRun 建一个计划任务 (这时确认一次 UAC), 之后每次启动都用它以管理员身份运行一个**小助手** (不再弹 UAC), 退出时一起退出。这样在那里的跳转和别处一样: 快捷键、文件夹面板、自动跳转, 打开 / 保存对话框和浏览文件夹对话框都可以。ALTRun 本身还是普通权限, 从它打开的程序、拖放文件、网络驱动器都不受影响。这个小助手和 [管理员窗口里的 CapsLock 切换](Hotkeys-zh#capslock-切换输入法) 是同一个, 两个选项共用一个计划任务; 两个都取消勾选时删掉计划任务 (再确认一次)。

小助手只做跳转: 只接受前台的、以管理员身份运行的程序的标准打开 / 保存或浏览文件夹对话框, 目标必须是存在的文件夹的完整路径, 也不会替你点打开或保存。用这个选项时请把 ALTRun 放在只有管理员能修改的文件夹 (例如 `C:\Program Files`): 计划任务不经确认就以管理员权限运行 ALTRun。文件夹不用管理员权限就能修改时, ALTRun 会提醒。快捷键 (`Ctrl+G`、`Ctrl+Shift+G`) 在这些对话框里也能用: ALTRun 收不到那里的按键, 由小助手接住, 只告诉 ALTRun 按了哪个快捷键 (跳到哪里仍由 ALTRun 决定, 再交给小助手检查后跳转); 在别的窗口里还是 ALTRun 自己处理, 不会触发两次。

## 文件夹从哪里读取

都不经过剪贴板, 不会把路径写进 Windows 剪贴板历史 (`Win+V`):
- **Total Commander**: 通过其 `WM_COPYDATA` 接口直接读取 (需要 TC 8.0 或更新)
- **Directory Opus**: 用 Opus 自带的 `dopusrt.exe /info …,paths`, 它列出每个 Opus 窗口的标签页 (在正在运行的 `dopus.exe` 旁边找到, 不用设置)。只在开着 Opus 窗口、真正需要文件夹时运行 (按热键、自动跳转, 或对话框出现时的面板; 面板先显示其它文件夹, Opus 的稍后补上), 1.5 秒内的结果直接复用。打开调试日志时会记下每次读取的耗时 (`Perf: Directory Opus paths … ms`)
- **XYplorer**: 通过它的 `WM_COPYDATA` 接口直接读取: 每个窗口当前窗格的文件夹, 双窗格 (Dual Pane) 时还有另一个窗格。搜索结果给出的是被搜索的文件夹; 此电脑、回收站等虚拟位置不算文件夹。见 [文件管理器](File-Managers-zh#xyplorer)
- **Arke** (0.8.0 及以上): 通过它的 `WM_COPYDATA` 接口直接读取, 一次请求得到所有窗口: 每个窗口当前标签页的当前窗格, 分屏时还有另一个窗格。文件夹面板 (`Ctrl+Shift+G`) 还列出窗口里其它标签页的文件夹, 排在正在显示的后面; `Ctrl+G` 和自动跳转去的是当前标签页。主页、搜索结果、回收站和远程位置不算文件夹。见 [文件管理器](File-Managers-zh#arke)
- **ZSDesk** (0.3.6 及以上): 每个窗口当前显示的标签页的文件夹, 读的是 ZSDesk 给 Listary 准备的隐藏窗口的文字。搜索结果和虚拟位置不算文件夹。见 [文件管理器](File-Managers-zh#zsdesk)
- **资源管理器**: Shell 窗口列表

各文件管理器支持什么、怎么设置: [文件管理器](File-Managers-zh)。

网络文件夹 (`\\server\share`、映射的网络驱动器) 要在 0.5 秒内有响应, 否则不跳转: 服务器离线时不这样做 ALTRun 会卡住约 20 秒。打开调试日志时会记下是哪个文件夹没有响应。

某个资源管理器窗口没有响应时, 面板先不列出资源管理器的文件夹, 也不跳转到它们, 其他文件管理器和最近的文件夹照常; 窗口恢复后就又有了 (2026.12.16.50 起)。

## 相关设置

![偏好设置 → 对话框跳转](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-quickswitch.png)

在偏好设置 → 对话框跳转中可修改热键、适用窗口和自动跳转行为。对应设置文件为 `Extensions.QuickSwitch`:

| 设置 | 默认值 / 作用 |
|---|---|
| `Enabled` | `1` = 启用 Quick Switch |
| `Hotkey` | 跳转热键, 默认 `Ctrl+G`: 跳到最近用过的 Total Commander / Directory Opus / XYplorer / Arke / ZSDesk / 资源管理器窗口当前的文件夹 (设置版本 6 以前叫 `TotalCmdHotkey`) |
| `AutoSwitch` | 从 Total Commander、Directory Opus、XYplorer、Arke、ZSDesk 或资源管理器切换到对话框时自动跳转, 默认 `0` (关) |
| `AutoSwitchOnOpen` | 对话框刚打开时也跳一次, 跳到最近用过的文件管理器的文件夹, 默认 `0` (关) |
| `StandardDialogs` | `1` = 在标准的打开 / 保存对话框 (`ahk_class #32770`) 里生效 |
| `DialogWindows` | 其它生效的对话框 (程序自己画的对话框), 窗口条件列表, 默认 `[]` |
| `DialogWindowsOff` | 自己加过、后来取消勾选的: 留在表里, 不起作用 (列表), 默认 `[]` |
| `BrowseDialogs` | `1` = 也在只有文件夹树的 "浏览文件夹" 对话框里生效 |
| `ExtractDialogs` | `1` = 也在 WinRAR / 7-Zip 的解压窗口里生效: 只填目标路径框 (见上文); 默认 `1` |
| `WpsDialogs` | `1` = 也在 WPS Office 的打开 / 另存为对话框里生效 (见上文); 默认 `1` |
| `GimpDialogs` | `1` = 也在 GIMP 的打开、保存、导出对话框里生效 (见上文); 默认 `1` |
| `PdfxDialogs` | `1` = 也在 PDF-XChange Editor 自己画的打开、另存为对话框里生效 (见上文); 默认 `1` |
| `BlenderDialogs` | `1` = 也在 Blender 自己的文件窗口里生效 (见上文); 默认 `1` |
| `AdminDialogs` | `1` = 也在以管理员身份运行的程序的对话框里生效, 由一个管理员权限的小助手跳转 (见上文); 默认 `0` |
| `ExcludeWindows` | 完全排除的窗口, [对话框文件夹面板](Quick-Switch-Panel-zh) 也不出现 (列表), 默认 `["ahk_class SysListView32", "ahk_exe Explorer.exe"]`。测试版 2026.12.16.7 及以前还有 `ahk_exe TOTALCMD64.exe`, Total Commander 里的打开 / 保存对话框 (例如查看器 F3 里的 "打开") 没有面板; 这些版本保存的设置里还留着这一行, 要在 **不生效的窗口** 里删掉才能在那里用。TC 自己的复制、解压等窗口不是标准对话框, 不受影响 |
| `AutoSwitchExclude` | 不自动跳转、但仍可手动操作的窗口 (列表), 默认 `[]` |
| `AddressBarDialogs` | 用地址栏跳转的标准对话框 (列表), 默认 `["ahk_exe WXWork.exe"]` (企业微信); QQ 是内置的; 偏好设置里没有, 见 [企业微信等: 用地址栏跳转](#企业微信等-用地址栏跳转) |

窗口条件写 `ahk_exe 程序.exe`、`ahk_class 窗口类名` 或者标题的一部分, 列表里每项一个, 例如 `"ExcludeWindows": ["ahk_exe KeePass.exe", "ahk_class SysListView32"]`。

[对话框文件夹面板](Quick-Switch-Panel-zh)有独立设置页, 可自动显示在打开 / 保存对话框附近。
