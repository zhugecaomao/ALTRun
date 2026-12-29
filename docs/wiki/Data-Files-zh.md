[English](Data-Files) · **中文**

# 数据文件

## 数据文件夹在哪里
| 情况 | 位置 |
|---|---|
| 默认 (程序目录可以写入, 绿色便携) | 程序目录下的 `Data\` |
| 程序目录不能写入 (例如放在 `C:\Program Files`) | `%APPDATA%\ALTRun\Data\` |
| 在 偏好设置 → 高级 → 数据 → 更改位置 选了别的文件夹 | 选的文件夹 (默认位置的 `ALTRun.json` 里只留一项 `DataLocation` 指路; 可以用环境变量, 例如每台电脑一个文件夹的 `%OneDrive%\ALTRun\Data-%COMPUTERNAME%`), 见 [多台电脑共用设置](FAQ-zh#在多台电脑上使用同一份设置) |

偏好设置 → 高级 → 数据 → "打开数据文件夹" 可以直接打开它。

![偏好设置 → 高级](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-advanced.png)

## Data 文件夹里的文件
| 文件 | 内容 | 删掉会怎样 |
|---|---|---|
| `ALTRun.json` | 所有设置、自定义命令、文字片段、热键、网页搜索, 见 [设置文件参考](Configuration-zh) | 恢复成默认设置, 自定义命令和片段都没了 (**要备份的就是它**) |
| `ALTRun.json.bak` | 上一次保存之前的设置。`ALTRun.json` 读不出来时 (格式错误, 或者断电损坏), ALTRun 会问要不要用这份备份启动, 而不是用默认设置 | 没有影响 |
| `ALTRun.reset.backup.json` | 偏好设置 → 高级 → "恢复默认设置" 之前的备份 | 没有影响 |
| `ALTRun.v<版本>.backup.json` | 设置格式升级之前的备份, `<版本>` 是升级前的设置版本 (例如从 5 升级到 6 时是 `ALTRun.v5.backup.json`) | 没有影响; 想退回旧版本时用它 |
| `ALTRun.json.bad` | 设置文件格式有错误时, 原文件改成这个名字保留下来 (并提示可以用 `ALTRun.json.bak` 恢复), 修好后改回 `ALTRun.json`。文件根本打不开时 (别的程序正在用, 或者云端文件离线) 不改名: ALTRun 先试一两秒, 然后问要重试还是退出, 什么都不改 | 没有影响 |
| `<文件>.<数字>.<数字>.tmp` (例如 `Knowledge.json.31784.22.tmp`) | 保存时先写的临时文件, 写完整后才换掉原文件, 平时只存在一瞬间. 保存时 ALTRun 被强行结束, 或同步软件、杀毒软件正占着它, 才会留下来. 原文件不会损坏. 数据文件夹在 OneDrive 里时改放 `%LOCALAPPDATA%\ALTRun\Temp\` (在同一个盘时), OneDrive 看不到它们 | 没有影响. 超过 1 天的, ALTRun 启动后不久会自己删掉 |
| `AppIndex.json` | 应用索引 | 启动时重新扫描 |
| `FileIndex.bin` | 内置文件索引 (没有 Everything 时用) | 后台重新扫描 |
| `Knowledge.json` | 学习排序、搜索历史、最近使用的项目 (置顶的项目在 `ALTRun.json` 里)、上次看到运行的 Everything 的位置 (用于 [Ctrl+F](File-Search-zh#找到-everything)). 启动时打不开 (别的程序正在用) 就先不动它, 过一会儿再读, 并把这期间学到的加进去; 格式有错误的留成 `Knowledge.json.bad` | 排序要重新学, 最近使用清空, 便携版 Everything 要再运行一次 |
| `CalcHistory.json` | 计算历史 (偏好设置 → 计算器 勾选 "记住计算" 时才有), 最多 50 条 | 历史清空 |
| `Knowledge.v1.backup.json` | 转换成设置版本 7 的格式 (自定义命令、文字片段、同步任务按 `Id` 记) 之前的 `Knowledge.json` | 没有影响; 和 `ALTRun.v6.backup.json` 一起用来退回旧版本, 见 [常见问题](FAQ-zh#怎样退回旧版本) |
| `Usage.json` | 使用统计 (每天每个功能用了几次). 打不开或损坏时和 `Knowledge.json` 一样处理 | 统计从零开始 |
| `ScreenshotState.json` | [截图](Screenshots-zh): 上次用的标注颜色、粗细、马赛克大小、是否填充和截图区域. 由截图程序自己写; 设置在 `ALTRun.json` 里 | 从默认值开始 |
| `FolderHistory.json` | [文件管理器里离开的文件夹](File-Search-zh#文件管理器里离开的文件夹), 只在那个勾选框打开时记 (最多 30 个) | 离开新的文件夹之前 `recent` 里没有它们 |
| `ClipboardHistory.json` | 剪贴板历史 (文字; 只在 偏好设置 → 剪贴板历史 → 保留和保存 → "保存位置" 不是 "全部只存本机" 时在这里)。启动时打不开就先不动它, 保存之前再读一次; 格式有错误的留成 `ClipboardHistory.json.bad` | 历史清空 |
| `Clipboard\` | 剪贴板历史里的图片、很长的条目和格式 (`.fmt`) (只在 "保存位置" 选了 "ALTRun Data 文件夹" 时在这里) | 这些条目在历史里不再显示 |
| `Currency.json` | 货币换算用的汇率 (打开货币换算后才有) | 下次启动重新下载 |
| `Update.json` | 上次检查更新的时间、跳过的版本 (ALTRun 和脚本库的脚本) | 下次启动重新检查 |
| `Icons\` | "下载网站图标" 保存的网页搜索图标 | 那些引擎改用默认图标 |

剪贴板历史或 `Knowledge.json` 存不进去时 (磁盘满了、文件夹只读、别的程序一直占着文件), ALTRun 每 30 秒重试一次. 过了一分钟还不行, 会弹一次通知说明是哪一个; 之后每 5 分钟试一次. 这期间新增的内容都还在, 也照常能用, 但只在内存里: 存好之前退出 ALTRun 就会丢失. 腾出一些空间, 或者检查文件夹能不能写入, 下一次重试就会全部存好.

除了 `ALTRun.json`, 其它文件都是运行时生成的, 删掉只会重新生成。

## Data 文件夹以外的文件
| 位置 | 内容 |
|---|---|
| `%LOCALAPPDATA%\ALTRun\IconCache\` | 图标缓存 (`Icons-<尺寸>.bin`), 重启后图标马上显示; 每台电脑各一份, 删掉自动重建 |
| `%LOCALAPPDATA%\ALTRun\ClipboardHistory.json`、`%LOCALAPPDATA%\ALTRun\Clipboard\` | 剪贴板历史, 图片、很长的条目和格式在 `Clipboard\` 里 (默认存在这里, 不跟着同步盘或 U 盘走); "图片和长条目只存本机" 时只有 `Clipboard\` 在这里 |
| `%LOCALAPPDATA%\ALTRun\HiddenWindows.json` | [用 ALTRun 隐藏的窗口](Window-Switching-zh#隐藏窗口), ALTRun 被强行结束后靠它恢复显示; 有隐藏的窗口时才有这个文件. 只有窗口和进程的编号, 没有标题. 有隐藏的窗口时不要删 |
| 程序目录的 `Themes\` (程序目录不能写入时 `%APPDATA%\ALTRun\Themes\`) | 自己做的主题, 见 [主题](Themes-zh#自定义主题) |
| 程序目录的 `Scripts\` (程序目录不能写入时 `%APPDATA%\ALTRun\Scripts\`) | 自己的脚本, 见 [脚本扩展](Scripts-zh) |
| `%Temp%\ALTRun.log` | 调试日志, 只在 偏好设置 → 高级 → "写入调试日志" 打开时写; 意外错误 (和出错的位置) 在关闭时也会写入 |
| `%Temp%\ALTRun\SyncLogs\` | 没有自己日志文件的 [文件夹同步](Sync-Tasks-zh) 任务的日志 (`<任务>_<日期>.log`); 超过 30 天的在运行任务时删除 |

开机启动、开始菜单、"发送到" 的快捷方式, 管理员小助手的计划任务和 [延迟启动](Delayed-Start-zh) 的任务见 [卸载](Installation-zh#卸载)。

## 备份和换电脑
- **只备份一个文件就够**: `ALTRun.json` 包括所有设置、自定义命令和片段。想连学习排序一起带走, 备份整个 Data 文件夹 (剪贴板历史默认存在本机, 见上面)
- **换电脑**: 把整个程序文件夹 (连同 `Data\`) 复制过去即可; 路径尽量用 [路径变量](Custom-Commands-zh#路径里可以用的变量), 换了用户名也能用
- **多台电脑同步**: 把数据文件夹换到同步盘里, 见 [多台电脑共用设置](FAQ-zh#在多台电脑上使用同一份设置)。不要在两台电脑上同时开着 ALTRun 修改设置, 否则同步盘可能生成冲突副本
- **只导出文字片段、自定义命令或网页搜索**: 偏好设置里它们那一页的 更多 ▾ → 导出为 CSV, 见 [文字片段](Snippets-zh#批量导入--导出)、[自定义命令](Custom-Commands-zh#批量导入--导出)、[网页搜索](Web-Search-zh#批量导入--导出)
