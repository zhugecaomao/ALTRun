[English](Development) · **中文**

# 开发指南

## 环境
- [AutoHotkey v2](https://www.autohotkey.com/) 2.0 或更新。所有 workflow (单元测试、集成检查、基准测试、发布构建) 使用同一个固定版本, 目前是 v2.0.33 和 Ahk2Exe 1.1.37.02a2, 版本和 SHA256 写在 `.github/actions/setup-ahk/action.yml` (版本和哈希一起改); Tests workflow 每周一还用最新的稳定版跑一次, 所以 AutoHotkey 新版本先经过测试再固定; AutoHotkey 或 Ahk2Exe 有比固定版本更新的版本时, 这次运行会显示一条提示 (手动 Run workflow 勾选 "latest" 也一样). 新版本发布满两周、没有更新的修复版才固定 (只有 ALTRun 需要它修的问题时才提前, 理由写在 PR 里); 固定前逐条对照更新日志里 ALTRun 用到的部分 (碰到的都加测试)、看论坛 Bug Reports 有没有这个版本的报告、两个版本各跑一次单元测试并对比 `INFO AutoHotkey ... RegExMatch rejects` 这一行; 固定单独一个 PR, 之后至少出一个测试版再发正式版 (v2.0.32 发布三天就固定, 结果以 `，` 开头的文字跑正则会出错; v2.0.33 修好了这个问题, 也减少了杀毒软件误报, 发布第二天就固定, 固定前做了上面这些检查, 跑了全部集成检查, 两个版本的 Bench 和 VirusTotal 扫描)
- 任意编辑器; 推荐 VS Code + AutoHotkey v2 Language Support 插件

```
AutoHotkey64.exe ALTRun.ahk                                  运行
AutoHotkey64.exe /ErrorStdOut /validate ALTRun.ahk           只检查语法和警告, 不运行
AutoHotkey64.exe /ErrorStdOut Tests\RunTests.ahk             单元测试, 退出码 = 失败的数量
AutoHotkey64.exe /ErrorStdOut Tests\RunTests.ahk -Shard 2/5  只跑五组测试中的一组 (和 CI 一样)
```

## 项目结构
```
ALTRun.ahk          入口: #Include 所有模块, 调用 App.Start()
Lib\                通用库, 与 ALTRun 无关, 可以直接拿到别的项目用
                    (JSON, SafeFile, Logger, Util: Path/Win/Url..., TextTools, DelimitedText, Kanji, Units, Dialogs,
                    Everything IPC, Arke IPC, HttpGet, ChildProcess, FolderWatcher, WinTimer, WindowsRecent, ShellContextMenu, ExplorerTabs, RemoteMemory, ClipboardData,
                    FileDrag, StartupApproved, TaskbarProgress, Sqlite: 通过 Windows 自带的 winsqlite3.dll 只读查询)
Src\Core\           App (启动、单实例、退出), ErrorHandler (未捕获的错误), I18n (界面文字),
                    AppSettings + SchemaMigration + SettingsMerge (设置, 版本升级, 合并两份改动),
                    SearchQuery / ResultItem (搜索模型), FuzzyMatcher (匹配打分),
                    Knowledge (学习排序), Usage (使用统计), ActionCatalog (执行结果: 打开、复制、粘贴...),
                    ProviderRegistry, FileIndex, BackgroundWork (后台任务什么时候可以运行),
                    SaveRetry (后台保存的数据存不进去: 什么时候再试, 什么时候提示)
Src\UI\             SearchWindow (+ SearchSession、SearchKeys 键盘、ResultRows 结果行绘制、SearchReader 读屏软件、SearchStatusBar 状态栏、TypeAhead、
                    SearchInputLanguage、WindowFade), ResultActions (操作面板、编辑、删除), PreferencesWindow (+ PrefsPages、PrefsSearchPages、PrefsListPages、PrefsToolPages 按分组的各个页面、
                    PrefsForm 表单工具和布局尺寸, CheckTable 带勾选框的设置表), ItemEditor, HotkeyEditor (自定义热键窗口), CommandPicker (选择热键的命令), HotkeyBox, InfoTip (控件旁边的临时提示), LargeType, Hud (简短提示),
                    ThemeManager + ThemePreview, IconCache, NavIcons, SyncEditor + SyncPreview (同步任务编辑和同步窗口)
Src\Providers\      搜索功能, 每个功能一个类
Src\Extensions\     搜索窗口以外的功能: SnippetExpander, QuickSwitch (文件对话框; + QuickSwitchPanel、QuickSwitchFavorites、
                    FileDialogs、PdfxDialog、BlenderDialog、FileManagers), AutoDate, CapsLockSwitch,
                    AdminHelper (helper for administrator windows), DialogList (在打开对话框的列表里选中文件, 用单独的进程), ContentTypes (选中内容或文件是什么类型), SelectionActions, CurrencyRates, UpdateChecker, ScriptUpdates (脚本库脚本的新版本),
                    RoboSync + SyncJobs + SyncProgress (folder sync with robocopy), HiddenWindows (隐藏窗口, 需要时再显示)
                    Screenshot\ (截图、长截图、录屏、贴图、识别文字: 独立的脚本。编译后是 ALTRun.exe 里的第二个脚本 (资源 SCREENSHOT),
                    由 ScreenshotProvider 用单独的进程运行; 不在 ALTRun.ahk 里 #Include, 两边不共用类)
Resources\          随程序发布的数据 (Kanji.txt, Pinyin.txt, PinyinReadings.txt, Themes\*.json, Lang\*.json, Icons\*.ico)
Tests\RunTests.ahk  单元测试的入口: 载入程序代码 (设置只在内存里), 运行所有测试类
Tests\Suites\       单元测试, 每个方面一个类 (Core, Provider, SearchWindow, Preferences, Extension, PTTools, DelayedStart, Project)
Tests\Fixtures\     测试数据: 旧版本的 ALTRun.ini, SPF2M 对照数据 (脚本库的 SPF2M.ahk 用)
Tests\Screenshots\  自动截图
Tests\Video\        宣传视频: 在 Windows CI 上录制和剪辑 (见下面 "宣传视频")
Tests\Bench\       性能测试: 在 Windows 上模拟日常操作, 比较两个版本 (见下面 "性能测试")
Tests\Tools\SPF2M\  生成 SPF2M 对照数据的 Python 脚本 (在 DOSBox 里运行原来的 SPF2M.EXE, 见其中的 README)
bucket\ packaging\  Scoop / winget 清单 (见 packaging\README.md)
docs\               Wiki 源文件 (docs\wiki, 合并后自动发布)、截图 (docs\images)
site\               官网模板和生成脚本 (发布到 GitHub Pages)
.github\            GitHub Actions (测试、截图、发布、Wiki、官网、同步到 Gitee / CNB)、Issue / PR 模板
```

`Src\Providers\` 里的搜索功能 (`Id` 会写进它们结果的 `Provider`, 多数也是设置里 `Features` 下的键):

| 文件 | `Id` | 搜索什么 | 使用说明 |
|---|---|---|---|
| `ApplicationProvider` | `Applications` | 应用: 开始菜单、桌面、Microsoft Store 应用 | [Usage](Usage-zh) |
| `CustomCommandProvider` | `CustomCommands` | 自定义命令, `{query}` 参数 | [Custom-Commands](Custom-Commands-zh) |
| `FileSearchProvider` | `FileSearch` | 文件和文件夹 (Everything 或 `FileIndex`)、浏览文件夹、`recent` | [File-Search](File-Search-zh) |
| `SystemProvider` | `System` | 系统命令、Windows 工具、ALTRun 命令、文字工具 | [System-Commands](System-Commands-zh) |
| `CalculatorProvider` | `Calculator` | 算式、单位、进制、日期、货币、计算历史 | [Calculator](Calculator-zh) |
| `WebSearchProvider` | `WebSearch` | 网页搜索关键字和兜底搜索 | [Web-Search](Web-Search-zh) |
| `BookmarkProvider` | `Bookmarks` | 浏览器书签 (`bm`) | [Bookmarks](Bookmarks-zh) |
| `BrowserHistoryProvider` | `BrowserHistory` | 浏览器历史记录 (`h`), 用 `Lib\Sqlite` 读 | [Bookmarks](Bookmarks-zh) |
| `SearchHistoryProvider` | `SearchHistory` | 以前的搜索 (`hs`, `Knowledge.History`); 在一行上按 Enter 照上次的样子再运行它的搜索 (`SearchWindow.RerunSearch`, `Knowledge.LastRun`) | [Usage](Usage-zh#搜索历史) |
| `ClipboardProvider` | `Clipboard` | 剪贴板历史 (`clip`); 记录也在这个文件 | [Clipboard](Clipboard-zh) |
| `SnippetProvider` | `Snippets` | 文字片段 (`snip`); 展开在 `Extensions\SnippetExpander` | [Snippets](Snippets-zh) |
| `WindowProvider` | `Windows` | 打开的窗口 (`w`) | [Window-Switching](Window-Switching-zh) |
| `RecentProvider` | `Recent` | 空搜索框里的置顶、常用和最近使用 | [Recent](Recent-zh) |
| `ScriptProvider` | `Scripts` | `Scripts\` 文件夹里的脚本作为命令 | [Scripts](Scripts-zh) |
| `ScriptFilter` | (Scripts) | `@altrun.mode filter` 脚本的实时结果 | [Scripts](Scripts-zh) |
| `SyncProvider` | `Sync` | 结果里的文件夹同步任务 | [Sync-Tasks](Sync-Tasks-zh) |
| `TerminalProvider` | `Terminal` | `>命令` 在终端里运行 | [System-Commands](System-Commands-zh) |
| `HelpProvider` | `Help` | 速查表 (`?`) 和使用提示 | [Usage](Usage-zh) |

分层: `Lib` 不用 `Src` 里的任何东西; `Src\Core` 不用 `UI`、`Providers`、`Extensions` (只有负责启动的 `App.ahk` 可以)。Core 需要上层的信息时, 由上层设置回调或调用 Core, 例如 `BackgroundWork.IsBusy` (搜索窗口设置) 和 `IconCache.Prefetch(ProviderRegistry.IconSpecs())` (`App` 调用)。测试 `Layers` 检查这一点。Core 以上的 `UI`、`Providers`、`Extensions` 之间直接互相调用 (Provider 打开 `ItemEditor`, `SyncJobs` 打开同步窗口); 把各部分接起来的只有 `App`, 所以新模块在 `App.Start()` 里启动, 有需要保存或停止的东西就在 `App._OnExit()` 里处理。

运行后程序目录下会生成 `Data\` (设置文件 `ALTRun.json`, 以及可以删除的索引和历史) 和 `Themes\` (自定义主题)。

## 一次搜索的流程
1. `SearchWindow` 输入框变化 → `ProviderRegistry.Search(text)`
2. 文字被解析成 `SearchQuery` (关键字、前缀、剩余文字)
3. 每个启用的 Provider 的 `Search(query)` 返回 `ResultItem` 数组
4. `ProviderRegistry` 合并结果, 加上 `Knowledge` 的学习加分, 按分数排序, 同一个 `Uid` 只保留一条; 有 `Exclusive` 结果时只显示这些; 一条都没有时显示 Provider 的兜底项 (`Fallbacks(query)`, 网页搜索)
5. `SearchWindow` 用 NM_CUSTOMDRAW 自己画每一行; ListView 自己不保留选中 (去掉 `LVS_SHOWSELALWAYS`, 每次鼠标操作后清掉): 选中的是 `Session.Selected`, 否则某一行没走自绘时, 列表自己的选中会显示成一条浅灰色空白条 (#744)。`SearchReader` 给读屏软件用: 有程序来读时列表才给出行文字 (`LPSTR_TEXTCALLBACK`), 选中的结果写进一个隐藏的、标记为实时区域 (live region) 的文字控件 (屏幕上的结果或 `Session.Selected` 变了就调 `SearchReader.Changed()`)
6. 执行时 `ActionCatalog` 按 `Kind` 决定怎么打开 (操作面板、F3、Ctrl+Del 经过 `ResultActions`), `Knowledge.Record()` 记住这次选择

## 核心模块与运行生命周期

- `App` 负责启动、重新载入和退出; `AppSettings` 读取 / 保存设置, `SchemaMigration` 负责旧设置格式升级. 偏好设置改的是一份副本, 保存时由 `SettingsMerge` 合并, 期间在别处保存的改动不会丢; 所以偏好设置以外的代码改设置时, 只要改 `AppSettings.Data` 再保存.
- `SearchWindow` 接收输入; `SearchQuery` 解析关键字和前缀; `ProviderRegistry` 调用已启用的 Provider 并合并结果。
- `ResultItem` 统一结果数据; `FuzzyMatcher` 计算匹配分数; `Knowledge` 调整学习排序; `ActionCatalog` 执行打开、复制、运行等操作。
- `PreferencesWindow` 在设置副本上编辑, 保存后由程序重新载入, 避免控件直接修改运行中的设置对象。
- `HiddenWindows` (Extensions) 给 `WindowProvider` 和三个系统命令隐藏、显示窗口。它用 `ShowWindowAsync` (`ShowWindow` 会等没有响应的程序), 把当时可见的从属窗口一起隐藏 (Windows Terminal 每个标签页的 `PseudoConsoleWindow` 除外: 隐藏它, Terminal 会把自己最小化, 又回到任务栏上), 并且自己切换焦点: Windows 会把焦点留在隐藏的窗口上。不在任务栏上、也没有所属窗口的 (PixPin 的贴图: `IsFloating`) 单独隐藏。查隐藏的窗口要直接用句柄 (`WinGetTitle(hwnd)`): `"ahk_id " hwnd` 找不到它。退出时全部显示, `App.Restart` 通过 `HiddenWindows.json` 把名单交给新的进程。
- `FileSearchProvider` (`recent 报告`) 和 `QuickSwitch` (最近的文件夹) 通过 `Lib\WindowsRecent.ahk` 读 Windows 的 "最近使用的项目"。`recent` 还列出 Total Commander 里离开的文件夹, 由 `FolderHistory` (Extensions) 记录: 它看前台窗口 (`EVENT_SYSTEM_FOREGROUND`), 只在 TC 处于前台时用 `WinTimer` 通过 `FileManagers.TotalCmdAsk` 问它的两个窗格; 测试里替换 `askFn` / `existsFn`。
- `FileManagers` (Extensions) 读 Total Commander、Directory Opus、XYplorer、Arke、ZSDesk 和资源管理器当前的文件夹。Arke 的接口客户端是 `Lib\Arke.ahk`, 放在 Core 下面, 因为 `ActionCatalog.OpenFolder` / `Reveal` (Core) 也要请 Arke 开新标签页, 和资源管理器用 `Lib\ExplorerTabs.ahk` 一样; 单元测试用 `Tests\FakeArke.ahk` (带 Arke 窗口类名的小窗口) 模拟 Arke 回复。
- `ApplicationProvider` 与 `FileIndex` 共用 `Lib\FolderWatcher.ahk` 监视索引目录; 索引重建在后台进行, 新索引完成前继续使用旧索引。检查要索引或监视的文件夹在不在用 `FolderWatcher.IsThere(folder)`, 不用 `DirExist`: 网络文件夹要在 `ExplorerTabs.NetworkTimeout` 内回应 (服务器不在线时会让线程等约 21 秒); 不回应的, 监视器先留作停止的监视, 回来后报 `"*"`。用 `Logger.Watch` 包的后台任务一次运行到 `Logger.StallMs` 以上时, App 重新安装键盘钩子 (`Logger.OnStall`)。

一次典型的生命周期是: 启动并加载设置 → 初始化 Provider 和窗口 → 接收搜索输入 → 解析查询并收集结果 → 排序和显示 → 执行选中项的操作。设置变更会保存后重新载入; 退出时停止文件夹监视和后台任务, 并完成待保存的缓存处理。

后台工作要注意窗口和资源生命周期: 计时器回调通过 `Logger.Watch(label, fn)` 记录耗时; 网络请求使用 `HttpGet.Start` 异步启动, 不要在主线程里同步等待下载; 索引缓存通常在键鼠空闲后保存, 退出时会立即处理待保存数据。

### 设置和数据
- **位置**: 便携运行时 `AppSettings.DataDir` 是程序旁边的 `Data\`, 否则在用户目录下; 设置文件里的 `DataLocation` 可以指到别处 (`AppSettings.ResolveDataDir`)。ALTRun 写的东西都在这里: `ALTRun.json`、索引、历史、缓存
- **读取**: `AppSettings.Load()` 读 `ALTRun.json`, 旧格式经 `SchemaMigration` 升级 (先备份 `ALTRun.vN.backup.json`), 缺少的项从 `AppSettings.Defaults()` 补上。解析不了的文件留成 `ALTRun.json.bad`, ALTRun 提议改用 `ALTRun.json.bak`; 打不开的文件 (被占用、离线) 既不改名也不覆盖: `SafeFile.ReadText` 先重试一会儿, 然后由用户选重试还是退出 (`_ReadFile`)。"没读出来" 不等于 "是空的": 凡是会写回去的数据文件都用 `SafeFile.ReadText` 读, 读失败时保留原文件 (`ClipboardProvider._Load`)。更新版本的 ALTRun 保存的文件保留它的 `SchemaVersion` 和不认识的项 (`AppSettings.NewerVersion`)
- **保存**: `AppSettings.Save()` 先把上一次正常的文件复制成 `ALTRun.json.bak`, 再经 `SafeFile` 写入 (每次写入自己的临时文件, 刷到磁盘, 再用带 write-through 的 `MoveFileEx` 替换), 崩溃或断电不会留下写了一半的文件。所有数据文件都经 `SafeFile` / `JSON.WriteFile` 写, 不要用 `FileAppend` 直接写正式文件
- **偏好设置** 在副本上编辑; 确定 / 应用时保存并重新载入 ALTRun, 没有窗口直接改运行中的设置
- **退出** (`App._OnExit`): 在这里写入后台重建的索引、学习排序、使用统计、剪贴板历史、图标缓存和日志。新加的、在内存里存数据的功能, 把保存加到这里

### 数据和安全的不变量
每次修改都要保持的规则; 有自动检查的写明是哪一个。
- **写数据**: 会整个读回的数据文件 (`ALTRun.json`、`Data\` 里其它 `.json`、`FileIndex.bin`) 都用 `SafeFile` / `JSON.WriteFile` 写 (`ProjectTests.DataWrites`). 只有写完整的文件才会替换原文件: AutoHotkey 的 `File.Write` / `RawWrite` 在磁盘满时不报错, 所以 `SafeFile` 会核对磁盘上的大小和应有的大小 (`SafeFile.Write` 的第三个参数), 不一致就抛错. 残留的临时文件 (保存时 ALTRun 被结束) 启动后会清理 (`App._CleanUpTempFiles`); 新的数据文件要加进 `PrefsToolPages.DataFilePattern` 才会被清理
- **读数据**: 读不出来的文件不当成空的, 也不覆盖 (`SafeFile.ReadText`、`AppSettings._ReadFile`、`ClipboardProvider._Load`、`Knowledge.ReadUnread`); 读到的内容先检查再用, 只保留代码能用的条目 (`Knowledge.ValidPicks`、`Usage.ValidDays`、`ApplicationProvider._LoadCache`), 手动改坏或只写了一半的文件不会让每次搜索都报错
- **日志**: 不写搜索框里输入的文字, 只写长度 (`ProjectTests.NoInputTextInLog`)
- **剪贴板**: 借用剪贴板的代码 (`saved := ClipboardAll()`) 在 `finally` 里还原 (`ProjectTests.ClipboardRestore`)
- **向原来的窗口发按键**: 只在 `App.FocusPreviousWindow()` 返回 true 之后; 否则改为复制 (`ActionCatalog.CopyInstead`, `ExtensionTests.PasteWindowGone`)
- **其他程序发来的消息**: WM_COPYDATA 只在发送方给出的长度内读取 (`Win.CopyDataText`、`Everything.ParseList`); 另一个实例转交过来、会改动程序的命令 (`-Update`) 先询问
- **命令行**: 参数用 `Win.QuoteArg` 加引号; 用户输入的内容带双引号时不经过 `cmd.exe` (`ScriptProvider.ThroughCmd`)
- **`{query}` 占位符**: 网页搜索网址和自定义命令用同一套规则 (`{query}`, `{query|默认值}`, `{query|clipboard}`, `{query|}`), 在 `SearchQuery.HasPlaceholder` / `PlaceholderDefault` / `FillPlaceholder` 里; 不要用 `InStr` / `StrReplace` 找 `"{query}"`. 自定义命令还有编号的 `{query1}` ... `{query9}` (`SearchQuery.NumberedCount` / `SplitTerm`, 由 `FillAll` 和 `{query}` 一次填好, 输入的文字像占位符也不会再被替换). 要看 `{query}` 在命令行里位置的代码 (`SelectionActions.PowerShellMode`) 用 `SearchQuery.PlainPlaceholder` 之后的文字. 剪贴板的文字进命令行 (不是网址) 时和选中的内容一样检查 (`SelectionActions.ArgumentProblem`)
- **以管理员身份运行的东西**: 用到的文件不放在普通权限程序能在检查和使用之间改动的地方: 更新包暂存在程序旁边 (`UpdateChecker.TempDir`), 任务 XML 在 schtasks 读取期间被占住 (`AdminHelper.RegisterXml`); Windows 自带的程序用完整路径启动 (`AdminHelper.Schtasks`), DLL 用完整路径加载。管理员窗口的小助手不写文件, 每个请求都自己检查, 因为任何程序都能给它发请求 (`AdminHelper.CheckJump`); 反过来, ALTRun 收到小助手的热键消息只当作 "按了这个快捷键", 其余都自己判断 (`AdminHelper.HotkeyPressed`); 小助手只把 ALTRun 自己进程的、显示着的窗口切到管理员对话框前面 (`AdminHelper.CheckFront`)
- **网络**: 只有 [SECURITY.md](https://github.com/zhugecaomao/ALTRun/blob/main/SECURITY.md#联网) 里列出的请求; 新增的先写进那里

### 线程、消息和重入
AutoHotkey 同一时间只运行一个线程, 但热键、计时器、`OnMessage` 处理函数和界面事件会开一个新线程, **在当前线程等待时插进来**: `Sleep`、`MsgBox` 等对话框、`WinWait`、`Download()`, 以及会处理消息的 `DllCall` / `SendMessage`。等待过的代码继续时, 要假设共享的状态已经变了:
- 同一个函数可能同时运行两次。`SafeFile` 每次写入用自己的临时文件, 并以最新的内容为准; `Everything` 每个查询 id 一个回复位置 (等回复时可能又开始一个查询); `ExplorerTabs.Open` 只拿没有被其他正在运行的 Open 拿走的新标签
- `Critical("On")` 让一小段代码不被打断 (画结果行、图标缓存); 期间消息会排队, 所以要短, 结束后重绘 (`SearchWindow`)
- **共用的消息**: 同一个消息有几个处理函数, 只在是自己的消息时才返回值: `WM_COPYDATA` (0x4A) 有 `App` (后启动的 ALTRun 传来的命令行)、`Everything` (查询回复)、`QuickSwitch` (Total Commander 的回复) 和 `AdminHelper`, 各自检查 `dwData` (各自的 id 不能重叠, 否则回复被别的处理函数拿走就丢了; `Everything.ReplyIdBase`、`EverythingTests.ReplyIds`); 按键消息 (`WM_KEYDOWN` / `WM_SYSKEYDOWN`) 每个窗口的处理函数都会收到, 各自检查窗口
- **菜单**: `Menu.Show` / `TrackPopupMenuEx` 会把 ALTRun 隐藏的主窗口设成前台; 没选菜单项就关掉时, 要把焦点还回去 (`QuickSwitchFavorites._DialogAfterMenu`)
- **资源管理器窗口的文件夹**: Windows 11 22H2 起, 每个标签页都是 `Shell.Application.Windows` 里的一项, HWND 都是窗口的, 第一个标签页排在最前; 按 HWND 找到的第一项是第一个标签页, 不是正在显示的那个 (#521)。读文件夹用 `ExplorerTabs.CurrentItem` (`FileManagers.ExplorerFolder` 就是这样); 找某个文件夹的标签页用 `ExplorerTabs.FindTab`, 切换过去用 `ShowOpen`, 它不会让标签页换文件夹
- **网络路径**: 服务器离线时, `FileExist`、`DirExist` 和解析路径 (`SHParseDisplayName`) 会在调用的线程里等网络超时 (CI 上 21 秒), ALTRun 卡住。不要在界面线程里不限时地访问网络路径 (`\\server\share`、映射的网络驱动器): 直接当作存在 (`Path.ExistsOrRemote`), 或者在单独的线程里限时检查 (`ExplorerTabs.FolderWithin`)
- **按键状态**: 远程桌面软件注入所有按键, `GetKeyState(key, "P")` 永远看不到它们按下; 用 `App.IsKeyDown(key)` (逻辑或物理按下)
- **列表里的单击**: 单击就执行的 ListView (`Click`) 要在设置其他事件之前调用 `Win.KeepClicks(list)`. 按下鼠标时, 列表在自己的循环里等松开; 这时运行的计时器可能先取走这个消息, 单击就要等到下一次点击才生效
- **别的程序的窗口** 可能好几秒没有响应. 这时 `ControlGetText`、`WinGetText`、`ControlSetText` 对每个控件都等 5 秒, `ControlFocus` 会一直等到恢复, ALTRun 也跟着停住. 读写控件用 `Win.ReadText` / `Win.PutText` (有时限, 超时抛出 `Win.NoAnswer`; 文件对话框里是 `FileDialogs._Text` / `_SetText`), 切换窗口用 `Win.BringToFront`; 要等对话框恢复时用 `FileDialogs._WaitAnswer`, 等的时候 ALTRun 照常工作
- **资源管理器窗口**: 列出它们用 `ExplorerTabs.Windows()`, 不直接用 `ComObject("Shell.Application").Windows`: 后者逐个问每个窗口, 没有时限, 一个窗口没有响应就全停住. 有窗口没有响应时 `Windows()` 是空的

### 计时器和空闲 CPU
ALTRun 空闲时应该不占 CPU。只要设置了**任何一个** `SetTimer` 计时器 (哪怕一小时后才触发), AutoHotkey 内部就一直开着一个 10 毫秒的计时器, 一个长周期的 `SetTimer` 每分钟大约要 3.3 亿个 CPU 周期 (#290 里任务管理器一直显示的 0.1%)。规则:

- **`WinTimer.Set(fn, ms)`** (`Lib\WinTimer.ahk`, 用法和 `SetTimer` 一样) 用于空闲时也一直设着的计时器: 定期检查、文件夹监视的轮询、每小时的检查、一分钟以上的延迟。它是 Windows 计时器, 到时间之前什么都不运行
- **`SetTimer`** 只用于有事要做时才设、做完就关掉的短时间工作: 后台扫描的分批、打字时的延迟、淡入淡出、`-1` 表示当前事件之后再运行
- **窗口状态靠事件, 不靠轮询**: `SetWinEventHook` (见 `Src\Extensions\QuickSwitch.ahk` 的各个阶段)、`OnMessage`、经 `FolderWatcher` 的文件夹变化
- 由 `ProjectTests.LongTimers` 检查 (周期写成字面量 2 秒以上的 `SetTimer`, 或一分钟以上的一次性计时器会失败; 放在变量里的周期看不到), 性能测试也会检查: 候选版本空闲 CPU 的中位数超过 `Tests\Bench\bench_stats.py` 里的上限时, 会在运行摘要里标出

## 新增一个搜索功能
1. 在 `Src\Providers\` 新建 `XxxProvider.ahk`:
   ```autohotkey
   class XxxProvider {
       static Id := "Xxx"                  ; 同时是 ALTRun.json 里 Features 下的键名

       static Init() {                     ; 启动时调用一次 (建立索引等)
       }

       static Search(query) {              ; query: SearchQuery
           results := []
           score := FuzzyMatcher.Score(query.Text, "Some Title")
           if (score > 0)
               results.Push(ResultItem("Some Title", "subtitle", {Kind: "url", Arg: "https://...", Score: score}))
           return results
       }
   }
   ```
2. 在 `ALTRun.ahk` 里 `#Include`, 在 `App.Start()` 里 `ProviderRegistry.Register(XxxProvider)`
3. 在 `AppSettings.Defaults()` 的 `Features` 下加 `"Xxx", Map("Enabled", 1, ...)`
4. 界面文字: 英文加到 `I18n.ahk`, 翻译加到 `Resources\Lang\` 的每个语言文件 (测试会检查每个文件都有)
5. 在 `Tests\Suites\` 里对应的类加测试

可选:
- `EditItem(item)` / `DeleteItem(item)`: 支持在结果里 `F3` 编辑, `Ctrl+Del` 删除; 结果的 `Source` 要指向设置里对应的那一条. `EditItem` 返回后搜索窗口会带着原来的搜索重新出现 (为 ALTRun 自己的对话框设计); `EditItem` 打开的是别的程序时, provider 写 `static EditsElsewhere := true` (像 `ScriptProvider`), 窗口就保持隐藏
- `DeletePrompt(item)`: 删除前的确认文字

### ResultItem 字段
| 字段 | 说明 |
|---|---|
| Title / Subtitle | 两行文字 |
| Icon | 文件路径 (取它的图标)、`folder:`、`url:`、`res:imageres.dll,-5314` |
| Kind | `file` / `folder` / `url` / `text` / 空; 决定默认操作和操作面板 |
| Arg / Arguments | 目标和命令行参数 |
| OnRun | 自定义的执行函数, 优先于 Kind |
| RunAsAdmin / OnReveal | 有自己 OnRun 的结果: `Ctrl+Shift+Enter` (以管理员身份运行) 和 `Ctrl+Enter` (打开它代表的文件所在的文件夹, 例如 "打开 ALTRun 日志") 做什么; 设了就在动作面板加对应的一行 |
| Actions | 额外的操作面板项 |
| LeadActions | 排在内置操作前面的操作面板项 (选中内容的自定义命令, 见 `SelectionActions`) |
| Uid | 学习排序和去重用的唯一标识 |
| Score | 分数, 越大越靠前 (匹配分 0~100, 再加各功能自己的偏移) |
| Valid / AutoComplete | `Valid = false` 时 Enter 只把 AutoComplete 填进输入框 |
| Exclusive | 关键字模式: 只显示有这个标记的结果 |
| Source / Provider | 设置里对应的那一条 / 产生结果的 Provider Id (由 ProviderRegistry 填) |

## 修改设置结构
- 只是加新的设置项: 加到 `AppSettings.Defaults()` 即可, 旧文件缺少的项会自动补上
- 改名、移动或改变已有项的结构: `AppSettings.CurrentVersion + 1`, 在 `SchemaMigration` 里加一个 `_FromN(data)` 把版本 N 转换成 N+1。升级前会自动备份为 `ALTRun.vN.backup.json`
- 把设置项挪到另一组: 加到 `AppSettings.MovedKeys`。`AppSettings.MoveGroups` 每次加载都跑, 不只在升级时: 旧版 ALTRun 读这个文件时会在旧位置补上默认值, 新版下次加载时删掉 (以新位置为准)
- 改名的键旧版 ALTRun 会用默认值再补上时 (例如版本 8 的 `SelectionTypes` → `ContentTypes`): 改名也每次加载都做 (`AppSettings.RenameContentTypes`, 在补默认值之前); 两个名字都在时以新名字为准, 删掉旧的
- 自定义命令、文字片段、同步任务有 `Id` (`AppSettings.EnsureIds`, 每次加载和保存前都跑): 热键按它引用命令 (`custom:<Id>`), 学到的排序也按它记 (`Knowledge.json` 有自己的 `Version`; `Knowledge.ConvertUids`)。有效的 Id 不改; 复制出来的条目去掉 Id (保存时生成新的)

## 修改清单
一处改动往往牵涉不止那一行。动手前先搜出用到要改的东西的所有地方 (整个仓库, 包括 `Tests\`、`docs\`、`Resources\Lang\` 和 `.github\`), 再对照下面相应的一条:

| 改动 | 还要改 |
|---|---|
| **新的设置项** | `AppSettings.Defaults()` 里的默认值 (没有的话 `SettingsKeys` 会失败); 数值设置还要在 `AppSettings.NumberRanges` 里写上可用范围 (超出的值在加载和偏好设置保存时改回范围内, 并写日志); 偏好设置页面上的控件 (`PrefsPages` 等 `Prefs*Pages`); 四种语言的界面文字; 介绍这个功能的 Wiki 页 (英文和 `-zh`); 测试 |
| **已有设置的结构** (改名、移动、改格式) | 见 "修改设置结构": `CurrentVersion + 1` 和 `SchemaMigration` 里的 `_FromN`, 加上从旧文件升级的测试; 攒到下次升级设置版本时一起做 |
| **界面文字** (新加、修改、删除) | `I18n.ahk` 和 `Resources\Lang\` 的三个文件 (`I18nLanguages`、`I18nUnused`); 偏好设置里检查日文是否还放得下 (`PreferencesFit`、`PreferencesSpacing`) |
| **删掉一个功能** | 只有它在用的函数 (`UnusedFunctions` 会列出没人用的; 按拼出来的名字调用的写进它的 `built`)、界面文字 (`I18nUnused`)、设置项和文档 |
| **主题的键** | `ThemeManager.Defaults()` 里的默认值 (网站的主题生成器从这里读到它); `site\theme.js` 的 `LABELS` 里的中英文名称 (没有的话 `ThemeBuilder` 失败); 影响搜索窗口外观的, 也改 `theme.js` 里生成器的预览; 主题页 "可用的键" 表里的一行 (英文和 `-zh`) |
| **偏好设置页面** | 排版规则: 短框两列对齐, 长内容伸到右边; 框的宽度: 成对或成组的短框 (数字、关键字) 120, 热键框 150 (`K`), 下拉框按最长的选项定宽, 单独一个的小数字框 70 (`S`); 按钮: 在框下面的和框对齐 (`PrefsForm.AlignButton`), 和框在同一行的延伸到右边 (`ButtonToEdge`), 一排短按钮从左边起每个 120 (`ShortButtons`), 文字放不下时才加宽; 列表或长文本用只读摘要加右边的 **编辑...** (宽 `S`, `LinesButton`、`TextButton`; 窗口列表还可以带 **检测...** 按钮, 选项 `Detect`: `WindowLists`、`WindowPicker.AddTo`; 常用的几行可以在上面放勾选框: `WindowLists.Boxes`); 页面正在一页一页改成分节 (`PrefsForm.BeginPage(key, labelW, true)` + `Section`, 左列不放组标签; 剪贴板历史页是第一个); 有自己页面的功能, 开关放在这一页顶部 (`PrefsForm.FeatureToggle`, 和 功能 页同步); 这一页的截图场景 (加新页面时, 后面场景的 `-Preferences N` 编号要跟着改); 要显示别的页面改动的页面, 在构建函数里设 `page.OnShow` (每次显示这一页时调用, 见 选中内容 页); 界面改动先用截图确认再合并. 设置太多、一页放不下时分标签页, 不分列 (`PrefsForm.Tabs`, 见截图页): 每行一个设置 (`Row`, 框后面的单位是 I18n 里的 "`<标签的键>.Unit`"; 勾选框用 `Checks`, 和框对齐), 下拉框一样宽; 搜索和 `-Preferences Screenshot:2` 会打开对应的标签. 设置的说明一律写在页面上, 设置下面一行灰字 (I18n 里的 "`<标签的键>.Desc`"), 只在名称和单位说不清时才写, 最多一行; 会越来越长的一串开关 (例如支持的程序) 用带勾选框的表 (`CheckTable`, 见对话框跳转页: 名称, 几个字的灰色说明, 鼠标停在一行上时显示完整说明); 除此以外 `InfoTip` 只用于临时的提示: 怎么录制热键, 查找工具, 完整的路径 |
| **对话框** (从偏好设置打开的编辑窗口) | 用 `Win.ShowOnScreen(g)` 显示: 在所有者窗口中间; 没有所有者时, 在搜索窗口所在 (或刚才所在) 的屏幕中间 (`Win.AreaForWindow`); 超出可用区域时移回; 96 DPI 下高度不超过约 560 px, 这样 1366×768 在 125% 缩放下也放得下 (任务栏以上 718 px) (字段多就像同步任务编辑窗口那样用 `Tab3` 分页, #692); 显示前先保存 `g.Hwnd`, 用 `WinWaitClose("ahk_id " hwnd)` 等待 (窗口销毁后再读 `g.Hwnd` 会抛错) |
| **列表的默认条目** (自定义热键、命令、文字片段、网页搜索引擎) | 只写在 `AppSettings.Defaults()` 里: 列表的 "添加示例" 按钮从那里读。新的列表页要有默认条目时, 给 `PrefsForm.List` 传 `examples` 和 `Keys` 函数 (怎样算同一个条目, 见 `PrefsListPages.HotkeyKeys`), 在 `ListExamples` 里测试。列表的额外命令多于一个时放进 "更多 ▾" 菜单 (`menu`), 按钮行给筛选框留出位置 (`PreferencesFit`)。列表的右键菜单由同样的按钮和命令生成 (`PrefsForm.ListMenuEntries`, 在 `ListMenu` 里测试): 新列表不用另外加 |
| **新的搜索功能** | 见 "新增一个搜索功能" |
| **搜索窗口以外的功能** (扩展、后台工作) | 在 `App.Start()` 里启动, 在 `App._OnExit()` 里停止 / 保存数据; 一直设着的计时器用 `WinTimer` (见 "计时器和空闲 CPU"); 会处理消息的等待按 "线程、消息和重入" 处理 |
| **联网** | 只用 `HttpGet.Start` (异步); 写进 Wiki 的隐私页 (英文和 `-zh`)、`SECURITY.md` 和 README |
| **依赖 Windows 或别的程序的行为** (API 的返回、命令的输出、注册表、任务计划程序、窗口类名) | 先在 Windows CI 上探测, 按实际返回写代码; 能自动化的写成集成检查 (`Tests\Integration\`) |
| **新的测试或检查脚本** | CI 要运行的, 加到 `tests.yml` 的语法检查列表 (`foreach ($script in ...)`), 经 `Tests\Tools\RunAhk.ps1` 有时间上限地运行, 并把相关文件列进 workflow 的 `paths` |
| **改名或删除函数、设置、文字** | 搜出所有用到的地方, 包括测试、Wiki、语言文件和 workflow; 跑 `NameCheck.ahk` (改了名的局部变量可能遮住某个类) |
| **用户能看到的变化** | README (中英文)、Wiki 页 (英文和 `-zh`)、`CHANGELOG.md` (测试版一节)、版本号 (`App.Version` 和 `;@Ahk2Exe-SetVersion`) |

## 文档
Wiki 的源文件在仓库的 `docs/wiki/`, 合并到 `main` 后自动发布到 Wiki (`.github/workflows/wiki.yml`)。请通过 PR 修改 `docs/wiki/`, 不要直接在网页上编辑。

文档是中英双语的, 改一种语言时另一种也要一起改:
- README: `README.md` (英文, GitHub 默认显示) 和 `README.zh-CN.md` (中文), 开头互相链接
- `CONTRIBUTING.md` 和 `SECURITY.md`: 一个文件里英文在前、中文在后, 开头有跳到两种语言的链接。`CONTRIBUTING.md` 只写反馈问题和提交 PR 的要点, 详细内容在这一页
- Wiki: 每页两个文件, 英文 `Usage.md` (默认, 和 `README.md` 一样) 和中文 `Usage-zh.md`; 每页开头链接到另一种语言, 中文页之间的链接写 `-zh` 的页面名。侧边栏 `_Sidebar.md` 分中英两组。程序里的帮助 (速查表、偏好设置的 `F1`) 按界面语言打开: 中文界面 (简体、繁体) 打开 `-zh` 页, 其它语言打开英文页 (`HelpProvider.WikiPage`)。`WikiPages` 测试检查每页都有中文页、链接指向存在的页面
- 2026.10.20 以前英文页叫 `en-Usage`、中文页叫 `Usage`。为了旧链接和旧版本的 ALTRun, `.github/workflows/wiki.yml` 曾发布一行的 `en-Usage` 页面指向新的名字, 2026.10.20 之后发布满三个正式版后已停止, 这些页面已经删除
- CHANGELOG: 测试版各节用中文写; 正式版那一节英文在前、中文在后, 也是 Release 的说明 (格式见下面的 "发布流程"). 用户报的 issue 写在条目末尾 `(#N)` (几个: `(#N, #M)`): 正式版发布后 Release notice 工作流会在这些 issue 下评论
- Wiki 页面之间的链接写页面名, 不带 `.md` (例如 `[主题](Themes-zh)`, 英文页写 `[Themes](Themes)`)。英文不熟悉的话可以只改中文, 在 PR 里说明, 维护者会补上英文

官网 (https://zhugecaomao.github.io/ALTRun/) 的源文件在 `site/`: `index.html` 是中英文模板, `build.py` 填入最新版本号, 下载链接和大小, 下载次数 (正式版加测试版), 主题截图和最新版本的更新内容, 生成到 `_site/`. 它还画出 README 的 Release 和 Downloads 徽章 (`_site/badges/release.svg`, `downloads.svg`), 把背后的数字写进 `downloads.json`; 读不到 GitHub API 时沿用线上网站的数字; CNB 镜像的下载不计入 (CNB 的接口和页面都没有下载次数). 测试版每次换 zip 会丢掉下载次数, 所以 `packaging/Update-TestRelease.ps1` 换之前先把它累加进 `test-latest` 发布说明里一行不显示的注释, `build.py` 读这一行. 网页打开时还会向 GitHub API 要一次现在的下载次数 (`script.js`, 算法相同; 不带 token 每个 IP 每小时只能请求 60 次, 所以结果保留 10 分钟); 请求失败或比页面上的少时保留生成时的数字: 每天一次的生成常常晚几个小时. README 里不会变的徽章 (AutoHotkey, Windows, 许可证) 是 `docs/images/badges` 里的 SVG 文件, 用 `python3 site/build.py --badges` 生成. CNB 的页面显示不了 README 的深色演示图 (`<source srcset>` 原样按页面地址解析) 和 github.io 上的图片 (它的 Content-Security-Policy 不允许), 所以 `.github/workflows/cnb.yml` 每晚加一个只在 CNB main 上的提交: 把这个 srcset 改成 CNB 地址, 把 Release 和 Downloads 徽章复制到 `docs/images/badges`. `theme.html` + `theme.js` 是 [主题生成器](Themes-zh#在线主题生成器): 原生 JavaScript, 只在浏览器里运行; `build.py` 把 `ThemeManager.Defaults()` 的键和默认值, 显示密度的比例, `Resources\Themes` 的内置主题和名称交给它, 所以它总是提供这个版本读的键. `.github/workflows/pages.yml` 在 main 上相关文件变化, Release 成功后和每天一次自动生成, 用 GitHub Pages 的官方 Actions 部署 (Settings → Pages → Source 选 "GitHub Actions"). 本地预览: `python3 site/build.py && python3 -m http.server -d _site`.

界面截图在 `docs/images/screenshots/`, 由 `Tests\Screenshots\TakeScreenshots.ahk` 生成: 它在临时文件夹里准备一份演示用的 ALTRun (英文界面; 示例设置、自定义命令、示例文件都是虚构的通用内容, 不放个人或工作相关的信息), 逐个场景启动、输入、截图。界面改动后, 在 Actions 里运行 **Screenshots** (`.github/workflows/screenshots.yml`), 它在 Windows 上重新截图并提交回当前分支: 三台机器并行 (150% 的主题场景、150% 的其它搜索窗口场景、100% 的偏好设置和对话框跳转), 最后一个任务把它们改动的截图一起提交 (提交信息带 `[skip ci]`: 只改图片; 用 GITHUB_TOKEN 推送触发的检查要人批准才会运行)。只想看几张时, 运行时在 "Scenes" 里填场景名, 用空格分开 (例如 `prefs-general shellmenu`; 150% 和 100% 的场景会自动分开), 几分钟就好, 不用等十分钟左右。修改 `Tests/Screenshots/` 的推送也会自动运行 (全部场景; 推送的最后一个提交的信息里有一行 `Shots: 场景1 场景2` 时只拍这几个, `Shots: none` 不拍), 但只是合并 main 带进来的改动不会。两次运行同时往一个分支提交时, 后一个会先变基到前一个上面再推送。动图 (APNG) 也是场景: `demo` (README 首页; `demo-dark` 是深色主题的同一段, GitHub 深色模式下显示) 和 `demo-quickswitch`、`demo-clipboard`、`demo-snippets`、`demo-browse`、`demo-calculator` (README、网站和 Wiki) 每一步存一帧, 由 `MakeDemos.ps1` / `MakeDemo.py` 合成到模糊的背景上。README "亮点" 里的图在 `docs/images/highlights/`, 都是 1200 x 850, 用同样的背景: `MakeHighlights.py` 在同一次运行里用截图和动图的各帧合成, 只改截图有变化的那几张。场景 `highlight-quickswitch` 和 `highlight-appearance` 只给它们用 (这两个窗口按 150% 再拍一次)。要加一张新图: 在 `MakeHighlights.py` 的 `STILLS` 里加上场景 (`demo-...` 动图会自动做), 再改两个 README 的图片地址。Wiki 用的是原来的截图, 文字更大。本地运行:
```
AutoHotkey64.exe Tests\Screenshots\TakeScreenshots.ahk [输出文件夹] [场景名...]
```

### 宣传视频
宣传视频 (中文界面, 1920 x 1080, 约五分半) 由 **Video** workflow (`.github/workflows/video.yml`) 用 `Tests\Video\` 里的脚本生成, 界面改了可以重新做。`RecordVideo.ahk` 在一台 Windows 机器上演一章 (九章九台并行): 准备一份演示用的 ALTRun 和虚构的文件 ("滨江大厦" 项目, 没有个人或工作相关的内容), 打开这一章要用的程序, 像人一样按键, 把做了什么写进 `<章>.json` (按了哪些键、字幕、要放大的区域、要剪掉的等待)。同时 `Record.ps1` 用 ffmpeg 录屏。然后 `Edit.py` 把片段剪在一起: 标题卡、放大、字幕、按键提示、缩短静止的画面, 再配上背景音乐 (Kevin MacLeod 的 "Funshine", FreePD.com 的公有领域音乐, 从 archive.org 下载并核对 SHA256)。字幕、章节标题和顺序是 `Edit.py` 开头的表: 改了以后手动运行 workflow, 在 `raw_run` 填之前一次运行的编号, 就用那次的录像重新剪, 不用重录 (约 15 分钟, 重录约 40 分钟)。修改 `Tests/Video/` 的推送会全部重录; 只改几章时 `Tests/Video/only.txt` (不要合并到 main) 写要录的章。运行机器自己的窗口 (它的终端) 绝不关闭、不往里输入: 其中一个成了活动窗口时脚本停下这一章。

## 界面翻译
英文原文写在 `Src\Core\I18n.ahk` 里 (`s["Prefs.Page.General"] := "General"`), 是所有键的标准; 其它语言是 `Resources\Lang\<代码>.json` (UTF-8), 键和英文一样, 值是翻译。文件里没有的键先找 `_fallback` 指定的语言 (例如繁体中文缺的找简体中文), 最后用英文。

| 特殊的键 | 作用 |
|---|---|
| `_name` | 偏好设置 → 通用 → 语言 里显示的名称, 用这种语言自己的文字 (例如 `日本語`) |
| `_font` | 界面字体 (主题的 `FontName` 是 `auto` 时用), 例如 `Microsoft YaHei UI`、`Yu Gothic UI` |
| `_fallback` | 可选, 缺的键先找哪种语言 |
| `_comment` | 写给翻译者的说明, 程序不读 |

翻译时: `{1}` `{2}` 这些占位符的个数要和英文一样 (位置可以换); `\n` 是换行; 偏好设置的说明要短, 日文最容易超出页面宽度。

**新加一条界面文字**: 在 `I18n.ahk` 里加英文, 再在三个 JSON 里加同一个键的翻译。

**添加一种语言** (例如韩语):
1. 复制 `zh-CN.json` 为 `Resources\Lang\ko.json`, 改 `_name` (`한국어`) 和 `_font` (`Malgun Gothic`), 逐条翻译
2. 不用改代码: 偏好设置的语言列表自动出现; "自动" 按 Windows 的显示语言选, 地区代码 (例如 `zh-HK` → `zh-TW`) 在 `I18n.Aliases` 里对应
3. 跑测试: `I18nLanguages` 检查每个语言文件不缺键、没有多余的键、不是空的、占位符个数一致、写了 `_font`; `PreferencesFit` / `PreferencesSpacing` 检查每一页在这种语言下放得下、不挤在一起; `I18nUnused` 检查英文里没有不用的键
4. Wiki 只有中英文: 中文界面 (简体、繁体) 的帮助打开中文页, 其它语言打开英文页

## 发布流程
版本号用日期。`Src\Core\App.ahk` 的 `App.Version` 和 `ALTRun.ahk` 的 `;@Ahk2Exe-SetVersion` 要一致 (`ReleaseVersion` 测试检查); `CHANGELOG.md` 每个版本标题在文件末尾都有链接, `[未发布]` 从最新的版本比较 (`ChangelogLinks` 测试检查)。

**测试版** (每个改了程序的 PR):
1. 版本号四段 `YYYY.MM.DD.N` (例如 `2026.10.20.1`); 要比下一个正式版小, 否则装了测试版的检测不到正式版的更新
2. `CHANGELOG.md` 在 `## [未发布]` 下面加一节 `## [YYYY.MM.DD.N]`: 第一段 "测试版。", 第二段 "Test build.", 再写 新增 / 改进 / 修复 (用中文); 文件末尾加比较链接 `[YYYY.MM.DD.N]: .../compare/<上一版>...<这一版>`, `[未发布]` 改成从这一版比较
3. PR 合并到 main 后自动构建测试版 (`App.Version` 变了时, **Release** workflow 以 `publish = false` 运行); 构建好的程序在 Actions 页面底部的 Artifacts (`ALTRun_v<版本>`), 也放在预发行 [`test-latest`](https://github.com/zhugecaomao/ALTRun/releases/tag/test-latest), 不登录 GitHub 也能下载: 请用户试修复时给这个链接, 或请他在 ALTRun 里搜索 `update test` 直接安装 (`packaging/Update-TestRelease.ps1`; 只保留最新的一个测试版; 预发行不是 "latest", 检查更新、Scoop、网站、Release notice 都不会读到它)。合并前就要测试版时 (分支上的测试版不放到 `test-latest`), 在 PR 的分支上运行 **Release**, `publish = false`

**正式版** (每天最多一个):
1. 开一个 PR, 版本号改成三段 `YYYY.MM.DD`
2. `CHANGELOG.md` 把这一轮测试版的各节合并成一节 `## [YYYY.MM.DD]`, 英文在前、中文在后, 英文是中文的完整翻译:
   - `### Summary` (英文摘要一段) / `### Upgrade` / `### New` / `### Improvements` / `### Fixes`
   - `---`
   - `### 中文说明` (中文摘要一段) / `#### 升级` / `#### 新增` / `#### 改进` / `#### 修复`
   - 这一节里不要用 `##` 标题 (Release workflow 取到下一个 `##` 为止); 删掉测试版各节和它们的比较链接; 文件末尾 `[YYYY.MM.DD]: .../releases/tag/YYYY.MM.DD`, `[未发布]: .../compare/YYYY.MM.DD...HEAD`
3. 合并到 main 后会自动跑一次检查构建 (`publish = false`); 再在 main 上运行 **Release**, `publish = true`
4. 这次运行成功后, **Release notice** 工作流 (`.github/workflows/release-notice.yml`, `packaging/Release-Notice.sh`) 在 Release 说明里用 `(#N)` 引用的每个 issue 下评论 (`(#N, #M)`、`(#N, 其他文字)` 也算: 括号里编号在前): 只发给开着的 issue (不想通知就先关掉), 不发给 PR; 仓库所有者开的 issue (从论坛转录的) 也发; issue 标题或正文有汉字就用中文, 否则用英文; 每个 issue 每个版本只发一次 (评论里有隐藏标记); 不关 issue. 只有这个 job 能写 issue, 在 Release 之后单独运行, 失败不影响发布; 运行摘要列出每个 issue 的结果. 发布后 Release 运行失败、或有 issue 评论失败时, 手动运行 (Actions → Release notice, `dry_run` 默认开着, 只列出要发的评论). 测试版不评论

自己编译 ALTRun 时, 先运行 `packaging\Join-Includes.ps1 Src\Extensions\Screenshot\Screenshot.ahk build\Screenshot.ahk`: Ahk2Exe 把这个文件作为第二个脚本放进 exe (`ALTRun.ahk` 里的 `;@Ahk2Exe-AddResource`)。

Release workflow 在 Windows 上依次: 读版本号 → 下载 AutoHotkey 和 Ahk2Exe (固定版本, 核对 SHA256) → 单元测试 (只在发布正式版时; 测试版的同一个提交由 Tests workflow 测试) → 编译 `ALTRun.exe` → 配置了 SignPath 时签名 → 检查程序图标 → 用 2.x 的 `ALTRun.ini` 做升级测试 → 编译后的程序做单实例测试 → 打包 `ALTRun_v<版本>.zip` (里面的 `CHANGELOG.md` 只有测试版和最近两个正式版, `packaging/Shorten-Changelog.ps1`; 其他文件核对和仓库里的完全一样)。`publish = true` 时再: 从 CHANGELOG 取这一节作为 Release 说明 → 用 VirusTotal 扫描 `ALTRun.exe` (`packaging/Scan-VirusTotal.ps1`, secret `VT_API_KEY`; 扫的就是要发布的那个文件: 有引擎报恶意、或 15 分钟没出结果就停在这里, 什么都不发布; 看过运行摘要里的报告确认是误报后重新运行, `allow_detections` 填报毒的引擎名, 出现别的引擎照样停下, `from_run` 填停下的那次运行的编号: `packaging/Get-ScannedPackage.ps1` 取那次编译和扫描过的包, 核对版本、提交和 SHA256, 不重新编译就发布, 因为同一份代码再编译 SHA256 可能不同; 只填 `from_run` 不勾 `publish` 时只核对和扫描; `publish` 加 `hold` 时编译、测试、打包、扫描, 但什么都不发布, 适合先送厂商审核的文件, 之后 `from_run` 填那次运行的编号来发布; `virustotal` 可以在测试版上也扫, 扫加测试签名之前的文件; 结果和报告链接在运行摘要里; 没有引擎报毒时, `VirusTotal: 0 / <引擎数>` 和报告链接写进 Release 说明 (英文和中文摘要后各一行), 也随清单的提交写进 CHANGELOG 的这一节, `packaging/Add-VirusTotalLine.ps1`) → 创建 GitHub Release (一键更新核对的 SHA256 由 GitHub 给出) → 配置了 secret `CNB_TOKEN` 时把同一个标签和 zip 放到 CNB 镜像 (`packaging/Update-CnbRelease.ps1`, 测试版的 `test-latest` 也放; 一键更新先从那里下载; 失败时 Release 照常, 每晚的 **Sync to CNB** 工作流 `.github/workflows/cnb.yml` 会把最新正式版和 `test-latest` 补上; 手动运行时 `version` 填一个版本, 把它在 GitHub 上改过的标题, 说明和预发行标记也搬过去) → 更新 `packaging/` 里的 Scoop 和 winget 清单并提交到 main → 配置了 `WINGET_TOKEN` 时向 winget-pkgs 提交新版本 (`packaging/Submit-Winget.ps1`: 先把 token 所属账号 fork 的 winget-pkgs 同步到最新, 再用 wingetcreate 开 PR; 失败时用 **Submit to winget** 工作流重新提交已发布的版本)。

## 性能测试
GitHub → Actions → **Bench** → Run workflow: 在 GitHub 的 Windows 虚拟机上用真实的按键模拟日常操作, 比较两个版本
(baseline 默认最新正式版, candidate 默认选中的分支)。每个版本两轮, 两个版本轮流 (A B B A), 每轮重新启动 ALTRun:

- 随机搜索 (应用名称开头、单词首字母、随便几个字母、文件搜索、自定义命令): 呼出窗口的时间, 最后一个字到结果画好的时间
- 运行程序 / 打开文件和文件夹、操作面板 (→)、计算器 (结果 + Enter 复制)、Quick Switch (文件夹面板 + Ctrl+G 跳转)、
  打开并保存偏好设置、片段展开
- 每轮结束时 ALTRun 的 CPU 时间、内存、GDI / USER 对象和句柄数
- ALTRun 日志里一次超过 50 ms 的后台任务 (`Perf: slow`, 有这种记录的版本) 和错误
- ALTRun 日志里的慢搜索: 每次超过 30 ms 的搜索的总时间, 以及其中花了 10 ms 以上的每个来源 (功能) (`Perf: search`), 用来看是哪些来源让打字变慢

默认每轮 500 次搜索 + 每种操作 100 次, 分给 4 台 runner 同时跑 (约 17 分钟; 台数用 `runners` 设置)。
每台都轮流跑两个版本 (A B B A, 双数的 runner 是 B A A B, 两个版本排在第一轮的次数一样), 做自己那一份操作, 所以两个版本总是在同一台机器上比较; 每轮开始操作前先测一分钟空闲时的 CPU。
所有 runner 的结果 (中位数 / p90 / p99 / 最慢) 合在一起放在运行摘要里, 后面是每台 runner 上 candidate / baseline 的中位数比值:
各台应该一致, 只在一台上出现的差别不可信。原始数据是 artifact。
测试副本里多 #Include 一个 `Tests\Bench\BenchProbe.ahk`, 驱动程序 (`BenchDriver.ahk`) 通过它知道 "当前输入的结果画好了没有";
发布的程序里没有它。改了测试脚本推到 main 以外的分支时会自动用很少的次数跑一遍。

**heavy** 用大量数据跑, 像用了几年的电脑: 开始菜单多 500 个程序 (快捷方式放在 "Bench Apps" 文件夹), 剪贴板历史 1000 条 (最长约 2300 个字符,
三分之一是多行; 每轮开始时都一样), 每轮还会列出剪贴板历史 (`clip`) 并筛选 (`clip <几个字母>`)。自动跑的冒烟测试也用 heavy, 所以改了脚本这部分代码就会跑到。
每周一 UTC 03:17 在 main 上自动跑一次 (最新正式版对 main, heavy, 500 / 100, 4 台 runner): 作为长期的基线, 变慢了不用手动比较也能看出来。
每次的摘要和 artifact 都在 Actions → Bench 里。

### 文件索引性能测试
GitHub → Actions → **File index benchmark** 在 Windows 上运行 `Tests\RunTests.ahk FileIndexBench` (`Tests\Bench\FileIndexBench.ahk`): 创建 64000 个空文件 (400 个文件夹, 十分之一是中文名), 测量和 ALTRun 一样在后台完整扫描一遍、写入和读取缓存、给中文名准备全拼、匹配少和匹配多的搜索 (也有拼音) 各要多久, 数字在运行摘要里。改到文件索引、文件搜索或 `FuzzyMatcher` 的 PR 也会自动运行, 和 `main` 上最近一次的数字比较。

### Everything
GitHub → Actions → **Everything** 在 Windows 上用真实的 Everything 检查 ALTRun 的 Everything IPC (`Lib\Everything.ahk`): 1.4 (稳定版) 和 1.5 (beta), 都从 voidtools.com 下载固定的版本并校验 SHA256 (更新时在 `.github/workflows/everything.yml` 里两个一起改)。`Tests\Integration\EverythingCheck.ahk` 搜索一个名字唯一的测试文件和文件夹, 检查路径和是否文件夹; 1.5 还会以命名实例 "1.5a" 运行一次, 和 1.5 alpha 一样。那里 Everything 只索引测试文件夹 (用 `-config` 设成文件夹索引, 不索引 NTFS 卷), 检查不用等它把运行机器的磁盘建完索引。改到 `Lib\Everything.ahk` 或这个检查的 PR 会自动运行; 脚本也可以在自己的电脑上 Everything 运行时使用 (`EverythingCheck.ahk <文件夹> <名字>`)。单元测试 (`Tests\Suites\EverythingTests.ahk`) 用的是 `Tests\FakeEverything.ahk`: 一个和 Everything 同类名的隐藏窗口, 像 Everything 一样回复, 可以马上回复、晚一点回复、不回复, 或者先发一个过期的回复。

AutoHotkey 每次在表达式里读取对象属性里的字符串都会复制一份, `obj.prop .= x` 也会重新生成整个字符串。字符串很长时 (文件索引把所有文件名放在一个字符串里), 线性的工作会变成平方级: 长字符串在局部变量或数组里拼接, 需要一小段一小段读取的文字放在 `Buffer` 里 (按偏移用 `StrGet` 读)。

### Quick Switch
GitHub → Actions → **Quick Switch** 用 `Tests\Integration\QuickSwitchCheck.ahk` 在真实的 Windows 桌面上检查自动跳转 (`Extensions.QuickSwitch.AutoSwitch`)。它启动一份打开了自动跳转的 ALTRun, 用资源管理器打开一个文件夹、再打开一个 "打开" 对话框, 然后用三种方式从资源管理器切到对话框: 直接激活 (`SetForegroundWindow`)、模拟 Alt+Tab、点对话框的标题栏。每种方式试 5 次, 每次对话框都要在 5 秒内跳到资源管理器的文件夹; 失败的那一轮会打印 ALTRun 日志里 Quick Switch 的几行。然后打开文件夹面板的 ☆ 菜单 (点星号、在搜索框里按 Alt+↓), 按 Esc 关掉: 对话框要在 2 秒内回到前台; 失败时打印 Esc 之后到过前台的每个窗口。还会把对话框最大化再还原 (这时 Windows 不发移动 / 调整大小的事件): 2 秒内面板要变成只有搜索框、盖在标题栏中间, 还原后回到原处. 还会在面板的搜索框里搜索一个文件和一个文件夹, 选中第一个结果 (按 Enter; 文件还试一次单击): 对话框要跳到文件所在的文件夹或那个文件夹并保持打开, 文件名框里是选中的文件名, 搜索框要重新变空, ALTRun 日志里不能有错误 (#1010). 在有标签页的资源管理器上 (Windows 11 22H2 起) 还会像用户那样按 Ctrl+T 打开并显示第二个标签页 (另一个文件夹): 切到对话框和按跳转热键 (Ctrl+G) 都要跳到这个标签页的文件夹, 不是第一个标签页的。打开 `AutoSwitchOnOpen` 后, 前台是检查自己的窗口 (不是文件管理器)、资源管理器在后面时新打开的打开对话框, 要在打开时就跳到资源管理器的文件夹。修改 Quick Switch (`Src\Extensions\QuickSwitch*.ahk`、`FileDialogs.ahk`、`FileManagers.ahk`、`Lib\ExplorerTabs.ahk`) 或这个检查的 PR 会运行它, main 上也会, 每周一也运行一次 (运行环境的新镜像可能改变窗口到前台的方式; **Explorer tabs** 也是每周一运行); 想找偶尔出现的失败, 可以手动运行并加大次数。脚本也能在自己电脑上运行 (会占用键盘和屏幕几分钟): `QuickSwitchCheck.ahk <仓库的一份副本> [次数] [部分]`. workflow 用三个并行的 job 分别运行各部分 (`switch`; `panel`; `7-Zip` 然后 `WinRAR`); 不写部分就全部运行. 日志里有每种检查用了多久, 某个 job 明显变长时可以挪一些到别的 job.


### 热键
GitHub → Actions → **Hotkeys** 用 `Tests\Integration\HotkeyCheck.ahk` 在真实的 Windows 桌面上按运行自定义命令 (`custom:<Id>`) 的自定义热键。它启动一份 ALTRun 副本, 设两条用 `cmd.exe` 写标记文件的命令和三个热键: 一个运行没有 `{query}` 的命令 (标记文件必须写出来), 一个在检查自己的编辑框里选中文字时运行带 `{query}` 的命令 (标记文件里必须是这段文字, 剪贴板必须还是原来的内容), 一个指向不存在的命令 (什么都不运行, ALTRun 的日志里有说明)。它还会双击左 Alt (搜索窗口出现; 在像游戏那样占住鼠标的窗口上不出现), 再把 `DoubleTap` 设成 `LCtrl` 重启 ALTRun 后双击左 Ctrl: 按两下出现, 连着 Ctrl+点击两次 (逐个选文件) 不出现。这时的 ALTRun 还设了 `SingleTap` = `LWin`: 按一下左 Win 出现, 并且留在前面 (开始菜单没有打开), `Win+R` 照常打开 "运行" 对话框、不出现, 按住 Win (像真按住那样自动重复) 再松开不出现。每个试 3 次; 失败的那次打印 ALTRun 的日志。修改 `App.ahk`、`CustomCommandProvider.ahk`、`ScriptProvider.ahk`、`ContentTypes.ahk`、`SelectionActions.ahk` 或这个检查的 PR 和 main 上会运行。在自己的电脑上也能跑 (会占用键盘半分钟左右): `HotkeyCheck.ahk <仓库副本> [次数]`。
### 拖出文件
GitHub → Actions → **Screenshots** (`.github/workflows/screenshot.yml`) 用 `Tests\Integration\ScreenshotCheck.ahk` 在真实的 Windows 桌面上检查内置截图: 打开一个颜色已知的窗口, 用鼠标和键盘截图, 再比较剪贴板里图片的大小和像素. 八组检查同时运行, 每组的内容写在脚本开头. 手动运行时可以选缩放比例 (**Scale of the screen**), 也可以只跑一组 (**Only this part**). 新写的检查先这样单独跑通再推送; 150% 在合并前跑一次. 脚本里要等 "应该出现的结果" (`WaitFor(() => ...)`), 不要用固定的 `Sleep`: 运行机器有时会比平时慢好几倍. (不要和 `screenshots.yml` 混淆, 那个是给 README 和 Wiki 拍图的.)

GitHub → Actions → **File Drag** 用 `Tests\Integration\FileDragCheck.ahk` 在真实的 Windows 桌面上用鼠标拖出文件。它启动一份置顶了一个文件的 ALTRun 副本, 检查两种情况: 把这个文件 (空搜索框的第 1 行) 拖到资源管理器窗口上, 文件复制过去、原文件还在 (`FileDrag` 只提供复制和链接, 从不移动)、搜索窗口隐藏; 拖动中按 Esc, 什么都不复制, 窗口还在. 按 Esc 的部分还会在拖动时有脚本线程在跑的情况下再测 (`Tests\Fixtures\FileDragBusy.ahk`): 这样的线程会从拖放循环读的队列里取走消息, Esc 可能到了 ALTRun. 所以 `FileDrag` 让脚本的定时器等到拖动结束, `SearchKeys` 把这样的 Esc 交给 `FileDrag.Cancel`, 作为真实按键再发一次. 改了 `Lib\FileDrag.ahk`, `SearchKeys.ahk`, `SearchWindow.ahk` 或这个检查的 PR、main 上, 或手动运行。
### 首次启动
GitHub → Actions → **First run** 用 `Tests\Integration\FirstRunCheck.ahk` 对真实的 "启动" 文件夹检查新安装第一次启动时的询问 (`App.AskLaunchAtLogin`): 没有 Data 文件夹时会问, 等回答时 "启动" 文件夹里没有快捷方式、`ALTRun.json` 里已经是 `LaunchAtLogin` 0; 点 "否" 保持关闭; 下次启动不再问; 按 Enter ("是", 默认按钮) 建开机启动快捷方式; 旧版本的 `ALTRun.json` 和从 `ALTRun.ini` 升级都不问。修改 `App.ahk`、`AppSettings.ahk` 或这个检查的 PR 和 main 上会运行。在自己的电脑上也能跑, 原来的 "启动" / "发送到" / 开始菜单 `ALTRun.lnk` 会放回去: `FirstRunCheck.ahk <仓库副本>`。
### 延迟启动
GitHub → Actions → **Delayed start** 用 `Tests\Integration\DelayedStartCheck.ahk` (以 `Tests\RunTests.ahk DelayedStartCheck` 运行) 对真实的 Windows 任务计划程序检查脚本库的 `Delayed Start.ahk` (和管理员小助手的任务): 先用一个新建的普通用户 (这才是关键: `schtasks /SC ONLOGON` 需要管理员, ALTRun 用的 COM 接口不需要), 再用 runner 本身的管理员。它通过 `DelayedStart.Sync` 注册任务, 读回来, 修改再删除, 并把为检查建的一个开机启动程序关掉再打开。修改这个脚本或这个检查的 PR 和 main 上会运行; 在自己的电脑上也能跑, 它只动自己的任务文件夹 (`\ALTRun\<用户名> check`), 最后会删掉。

## 质量验证与局限

- `Tests\RunTests.ahk`: 覆盖匹配、查询解析、设置迁移、排序、剪贴板和索引等纯逻辑; 不等于完整的手动 UI 测试。
- 测试就是 `Tests\Suites\` 里各个类的静态方法, 名字不以 `_` 开头 (`_` 开头的是辅助函数); 不用另外登记就会运行。测试改了设置、界面语言或日志开关要改回去, 否则算失败, 所以测试之间不依赖先后顺序。程序读到的每个设置都要在 `AppSettings.Defaults()` 里有默认值 (`SettingsKeys` 检查)。
- Tests workflow 把测试分成五组同时运行 (每组一个 job, `RunTests.ahk -Shard N/5`), 旁边另一个 job 做其他检查。新的测试类要加到 `TestRunner.Suites`, 并放进 `TestRunner.Shards` 的某一组 (哪组都不在会报失败); 单个慢测试可以用 `TestRunner.MovedTests` 放到和它的测试类不同的组 (写的名字不是测试会报失败)。耗时 2 s 以上的测试会打印一行 `SLOW`, 每组也打印总时间: 某一组明显比其他组长时, 挪一个测试类或一个慢测试过去。
- 脚本库里有值得测试的代码的脚本 (`docs\scripts\PT Tools.ahk`、`SPF2M.ahk`、`Delayed Start.ahk`) 仍是一个独立文件, 只在 `if (A_LineFile = A_ScriptFullPath)` 时打开窗口, 这样 `Tests\RunTests.ahk` 可以 `#Include` 它、测试里面的类 (`PTToolsTests`、`DelayedStartTests`)。类名不能和 ALTRun 的重名 (用 `PTCalc`, 不用 `Calc`); 从 ALTRun 复制过去的代码由测试和原来的对比。
- Windows CI: 运行单元测试、语法检查和重名检查 (`Tests\Tools\NameCheck.ahk`, 见下面的 "避免重名"), 并检查偏好设置布局、Wiki 页面配对和文档链接。
- CI 通过 `Tests\Tools\RunAhk.ps1` 运行 AutoHotkey 脚本, 每个脚本都有时间上限 (单元测试 10 分钟, 每个语法检查 2 分钟, 截图 25 分钟)。脚本卡在没人关的对话框上时 (例如类初始化时出错, 弹出了错误窗口) 会被停止, 日志里打出它的窗口标题和文字, 从对话框的内容就能看出哪里出错。没有对话框、单元测试自己卡住时, 看日志里的测试名 ("Main window" 一行)、2 秒里用的 CPU 时间 (在忙还是在等) 和脚本线程的调用栈。每个任务另外还有 `timeout-minutes` 兜底。
- 截图测试: 检查主要窗口在不同语言 / 主题下的显示; 不验证所有交互流程。
- 性能基准: 在 Windows 上模拟常见操作比较改动前后的耗时, 应在相同环境下对比。
- Wiki 自动检查只能发现缺页和断链, 不能判断说明是否准确或是否覆盖每个设置项; 修改设置时仍需逐项对照代码和中英文文档。
- 文件已删除的 workflow (临时探测) 的运行记录会留在 Actions 侧栏。GitHub → Actions → **Clean up runs** (`.github/workflows/cleanup-runs.yml`) 列出文件在所有分支上都已不存在的 workflow 和它们的运行记录; 勾选 "delete" 再运行就删除这些记录。删掉临时 workflow 和它的分支后运行一次。

### 在用户电脑上排查按键问题

有些按键问题只在某一台电脑上、用真键盘才出现, CI 上用程序发键复现不了。`Tests\Tools\KeyDiag.ahk` 记录在那台电脑上哪些按键送到了哪个窗口。用 AutoHotkey v2 运行, 权限和出问题的程序一样; 它待在托盘里, ALTRun 退出、重启时也照样记录。

- 只在 ALTRun 或 `KeyDiagSettings.Watch` 里的程序在前面时记录: 每个按键的按下 / 松开 (字母、数字、符号和输入的文字只记成 `key`)、按键来自键盘还是程序、自动重复、到前面的窗口、打开的菜单, 以及 ALTRun 退出和启动。不记录窗口标题。
- 出问题的窗口 (`KeyDiagSettings.Trigger*`) 出现时, 响一声并保存 `KeyDiag-hit-<时间>.txt`: 之前 15 秒的记录、键盘设置和正在运行的程序 (名字和版本)。文件放在 `%LOCALAPPDATA%\ALTRun\KeyDiag`, 用户只要发这一个文件。
- `Ctrl+F9` 从 `KeyDiagSettings.TestWindow` 开始自动测试: 按 ALTRun 的热键、输入退出的文字、按 Enter (短按和按住带自动重复), 检查有没有出现那个窗口, 再重启 ALTRun。`Ctrl+F10` 保存最近 60 秒的报告。
- 默认设置针对写它时的问题: Total Commander 的 "同步目录" 窗口在 Alt+Space、对 "退出" 按 Enter 之后弹出属性窗口, 因为它把单独收到的 Enter 松开当成了 Alt+Enter: 窗口已经激活、焦点还没恢复时收到的按键松开会变成 `WM_SYSKEYUP` (2026.11.09 修复, 本机键盘和远程桌面软件都是: 它们的按键都是程序注入的, 从来不算 "物理按下", 要看 Enter 的逻辑状态, 不能用 `GetKeyState(..., "P")`)。按键由程序发出时显示为 `sent by a program (0x...)`: `0x43524430` ("CRD0") 是 Chrome 远程桌面。排查别的问题时改开头的设置。

## 代码规范
- **文件与类**: 一个文件一个类, 文件名 = 类名, PascalCase (`SearchWindow.ahk` → `class SearchWindow`)
- **文件夹**: `Lib\` 放和 ALTRun 无关、可以拿到别的项目用的通用库; ALTRun 自己的代码放 `Src\` 下对应的子文件夹
- **命名**: 类、方法、属性用 PascalCase; 局部变量用 camelCase; 内部使用的成员以 `_` 开头 (`_Layout()`、`_cache`)
- **避免重名**: AutoHotkey 的名字不区分大小写, `_tick` 和 `_Tick()` 是同一个名字
  - 存函数的属性 (计时器回调、传进来的回调) 加后缀, 就不会和方法重名: `_tickTimer`、`_pollTimer`、`onDoneFn`。类里写 `static _tick := ...`, 旁边又有方法 `_Tick()`, 会在类初始化时出错, 这时 ALTRun 还接不住错误, ALTRun (和单元测试) 启动时就停在一个对话框上; `this._tick := ...` 在运行到这一行时出错。CI 用 `Tests\Tools\NameCheck.ahk` 检查这两种 (也会看项目里从别的类继承来的方法); 自己运行: `AutoHotkey64.exe /ErrorStdOut Tests\Tools\NameCheck.ahk`
  - 局部变量不要和类或内置函数同名: `pinyin` 会遮住 `Pinyin` 类, `path` 遮住 `Path` 类, `file` 遮住 AutoHotkey 的 `File` 类, `log` 遮住它的 `Log()` 函数; 用 `filePath`、`handle`、`logFile`。这种情况 `#Warn` 会报
- **注释**: 每个文件开头说明用途和用法; 代码里的注释说明 "为什么", 一律用英文写。`.git-blame-ignore-revs` 里列出的提交 (例如注释的一次性翻译) 在 `git blame` 里跳过: 本地运行一次 `git config blame.ignoreRevsFile .git-blame-ignore-revs`, GitHub 会自动使用
- **错误处理**: 新写或改到的逻辑里, 能预料的失败按类型捕获 (`catch OSError as e`、`catch TargetError`、`catch ValueError`) 并处理: 记日志并写明当时在做什么 (`Logger.Warn` / `Logger.Error`), 是用户的操作就告诉用户, 或者退回别的做法。只有 "失败就跳过" 本身是正确行为时 (窗口可能已经关了、可有可无的清理比如删临时文件), 才用不带 `catch` 的 `try`, 并在行尾注明原因。没人捕获的错误会到 `ErrorHandler` (弹 "意外错误" 提示并写日志), 这适合程序缺陷, 不适合正常使用中会发生的失败。已有的不带 catch 的 `try` 不批量改, 改到周围代码时再看
- **设置**: 新的设置项加到 `AppSettings.Defaults()`; 改变已有设置的结构见上面的 "修改设置结构"
- **界面文字**: 英文原文写在 `I18n.ahk`, 翻译写在 `Resources\Lang\` 的每个语言文件里, 见上面的 "界面翻译"
- **编码**: UTF-8; `ALTRun.ahk` 保持 UTF-8 BOM + CRLF, 其它文件 UTF-8 + LF

几个 AutoHotkey v2 的坑:
- 很大的 `static X := Map(...)` 会报 "Declaration too long", 改成在方法里构造
- 字符串按值传给函数时会整段复制: 在循环里反复把一个大字符串 (整个文件) 传给函数, 耗时会随长度平方增长, 要按引用传 (`&text`), 见 `Lib\JSON.ahk`; 在长文本上跑正则用 `TextTools.MatchLong(&text, ...)`
- 调试日志 (`General.SaveLog`) 里 `Perf:` 开头的行是启动各阶段、慢搜索和慢的后台任务的耗时; 用 `Logger.Ms()` / `Logger.Time(label, start)` 记录新的, 计时器的回调用 `Logger.Watch(label, fn)` 包一层 (超过 50 ms 才记)
- 不要在主线程里用 `Download()` 下载 (下载完之前整个程序都停着), 用 `HttpGet.Start(url, done, fail)` 在后台下载
- 要运行一个程序并读它的输出, 用 `ChildProcess.Start(commandLine, done, options)` (`Lib\ChildProcess.ahk`), 不用 `RunWait` 或 `cmd /c ... > 文件`: 它直接启动程序 (不经 cmd.exe, 参数里的 `& | > %` 只是文字; 每个参数用 `Win.QuoteArg` 加引号), 用短定时器读输出、不等待, 程序放在作业对象里, 所以 `ChildProcess.Kill`、超时和 ALTRun 退出都会结束它启动的所有程序。它启动的程序会随它结束, 除非用 `KeepStarted` (这时只结束程序本身; 脚本扩展的后台运行用它)。不是 UTF-8 的输出按 OEM 代码页读, 或按给的 `Codepage` (0 = ANSI, AutoHotkey 默认写的就是它)。批处理仍由 cmd 读参数 (直接启动时 Windows 也经过 cmd), 所以参数里的 `& | > "` 不安全
- 要知道文件夹里的变化, 用 `FolderWatcher` (`Lib\FolderWatcher.ahk`, 定时 `Poll()` 不等待), 不要定时扫描整个文件夹; 关闭时它会等异步读取结束再放掉缓冲区. 它连子文件夹一起监视, 所以列表里在另一个文件夹里面的 (开始菜单的 Programs 文件夹) 不再单独监视 (`Inside` 是这样略过的个数)
- 嵌套函数修改外层变量时, 通过对象传回结果 (`state := {Result: ""}`)
- 所有 `Edit` 控件都写明行数 (`r1 -Multi`), 否则长文字会让它自动变成多行 (有测试检查)
- 文字以孤立的半个代理项开头, 或以代理对的前一半结尾时 (被切成两半的 emoji: 文件名, 窗口标题, 剪贴板, `SubStr` 截出来的文字里都可能有), 不管从哪里开始匹配, `RegExMatch` / `RegExReplace` 都会报 PCRE 错误 -10; 从这样的半个字符开始搜索 (StartingPos, 或紧跟在上一个匹配后面) 会报 -11 (AutoHotkey v2.0.32 还会在文字以 U+FC00-U+FFFF 的字符 (`，（Ａ` 等) 开头或以 U+F800-U+FBFF 的字符 (`﨑` 等) 结尾时报错, 是个笔误, v2.0.33 已修). 所以 `TextTools.ahk` 以外, 不是 ALTRun 自己写的文字一律用 `TextTools.Match(text, pattern, &m, start)` / `TextTools.Replace(text, pattern, replacement)`, 只要模式不要求 `^` 之后或 `$` 之前正好是这半个字符, 结果就和原来一样. 项目测试 `RawRegex` 会找出文字不是字符串字面量的直接调用 (包括 `~=`). 不要对从文字里取出的单个字符跑正则 (`Loop Parse`, `SubStr(text, i, 1)`): 它可能是半个 emoji; 先用 `Ord()` 判断范围或 `TextTools.IsLoneSurrogate`
- 其他程序占着剪贴板超过 AutoHotkey 等待的时间 (1 秒) 时, `A_Clipboard` 和 `ClipboardAll()` 会报 "Can't open clipboard for reading / writing": 微信在把复制的图片放上剪贴板时就会这样 (#730). 所以 `Lib\ClipboardData.ahk` 以外, 读写剪贴板只用 `ClipboardData.ReadText(&ok)` / `Save(&ok)` / `Write(value)` / `Files(&ok)`, 它们记日志并返回, 不报错 (`ok` 或返回值说明成没成功); 用户执行的命令往剪贴板放文字用 `ActionCatalog.SetClipboard(text)`, 剪贴板被占用时会提示用户. 剪贴板历史遇到被占用会过一会儿再读 (`ClipboardProvider.BusyTries`), 复制的图片也一样 (`SaveImage(file, &busy)`). 项目测试 `ClipboardAccess` 会找出直接的使用
- `#Warn All` 的警告都当作错误处理

## 提交 Pull Request
1. 从 `main` 新建分支, 一个 PR 只做一件事
2. 提交前确认单元测试全部通过、`/validate` 没有警告 (见上面的 "环境")
3. 新功能或修复请附带测试 (`Tests\Suites\`)
4. 涉及界面的改动请附上截图; README / Wiki 里的截图由 Screenshots workflow 生成 (见上面的 "文档"), 用英文界面和虚构的示例数据, 不要放个人或工作相关的信息
5. 用户可见的变化请更新 README (中英文)、`CHANGELOG.md`, 必要时更新 Wiki (英文页和 `-zh` 中文页)

提交代码即表示你同意以 [GPL-3.0](https://github.com/zhugecaomao/ALTRun/blob/main/LICENSE) 许可发布你的贡献。
