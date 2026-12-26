[English](Web-Search) · **中文**

# 网页搜索

输入 "关键字 搜索词" 用对应的网站搜索, 例如 `g autohotkey hotkeys` 用 Google 搜索, `Enter` 在浏览器里打开 (默认浏览器, 或偏好设置 → 通用 → 浏览器)。

![网页搜索: g autohotkey v2 hotkeys](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/websearch.png)

## 自带的搜索引擎
| 关键字 | 网站 |
|---|---|
| `g` | Google |
| `bing` | Bing |
| `bd` | 百度 |
| `gh` | GitHub |
| `wiki` | 维基百科 (英文) |
| `yt` | YouTube |
| `tb` | 淘宝 |
| `jd` | 京东 |
| `tr` | Google 翻译 (翻成简体中文) |

- 输入关键字后面加了空格 (例如 `g `), 结果里只显示这个网站, 不和应用、文件混在一起
- 只输入关键字 (`g`) 时提示 "在 'g ' 后面输入内容", `Enter` 补全成 `g `; 输入网站名称 (例如 `google`) 也会提示
- 关键字加空格 (`g `) 后不再输入, 就搜索**剪贴板里的文字**: 自带的这几个网站的网址里都写了 `{query|clipboard}`, 列表里显示 "用 Google 搜索剪贴板: '...'", `Enter` 打开; 剪贴板里没有文字 (复制的是文件、空的) 时提示 "剪贴板里没有文字", 不能打开。继续输入了搜索词就搜输入的
- 在任何程序里选中文字后按 `Ctrl+Alt+\`, 操作面板里可以用每个网站搜索选中的文字, 见 [选中内容的操作](Usage-zh#选中内容的操作)

## 添加和修改
偏好设置 → 网页搜索: 列表里双击修改, 或者点 "添加"。更多 ▾ → **添加内置项** 把删掉的内置引擎加回来 (Id 或关键字相同的算已有), 并提示添加了几个、跳过了几个; 点 "确定" / "应用" 后保存。每个引擎有这几项:

![偏好设置 → 网页搜索](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-websearch.png)

| 字段 | 说明 |
|---|---|
| 名称 | 显示在结果里, 例如 "Search Google for ..." |
| 关键字 | 输入这个词再加空格就用这个网站搜索。可以写几个, 用逗号分隔, 例如 `g, ㅎ, google` (经常切换键盘布局 / 输入法时, 输入哪个都行); 提示和补全用输入的那个。在操作面板里 (选中内容的热键、`→`) 输入关键字也能找到这个引擎那一行 (`g` → "用 Google 搜索") |
| 网址 | 搜索结果页的地址, `{query}` 换成输入的搜索词 (自动编码). 写成非空的 `{query\|默认值}` 时, 输入关键字加空格, 不输入搜索词就搜索默认值, 例如 `https://www.bing.com/search?q={query\|天气}` 输入 `bing ` 就搜索 "天气"; 默认值写成 `clipboard` (`https://www.google.com/search?q={query\|clipboard}`) 时搜索剪贴板里的文字. 默认值为空 (`{query\|}`) 时直接打开网址, `{query}` 换成空: `https://www.baidu.com/s?wd={query\|}` 输入 `bd ` 就打开百度. 只输入关键字 (`bing`) 不会用默认值, 按 `Enter` 补全成 `bing `. [自定义命令](Custom-Commands-zh#带参数的命令-query) 的规则相同. 可以写几行, 每行一个网址, 一次打开几个网页: 见 [一次打开几个网页](#一次打开几个网页) |
| 图标 | 可选: 名称一行最右边的按钮显示引擎的图标, 点它可以更换, 和 [自定义命令](Custom-Commands-zh#图标) 是同一个按钮。菜单: **选择图标文件...** (`.ico`、`.png`、`.exe` 等文件; Data 文件夹里的存相对路径)、**下载网站图标** (访问第一个网址的网站一次, 图标存为 `Data\Icons\<网站>.<扩展名>`, 例如 `Icons\www.merriam-webster.com.png`; 同一网站的引擎和命令共用) 和 **使用默认图标**。默认是自带的图标 (上面的几个引擎都有, 按 Id 找) 或浏览器的图标 |

下面的 **查找网址...** 能自动找到网址, 前提是网站自己声明了 (很多网站在首页有 OpenSearch 描述或 schema.org SearchAction): 输入网站 (`stackoverflow.com`; 一开始是网址框里的网站), 点 OK。ALTRun 访问这个网站一次, 把找到的网址填进网址框, 名称为空时填上网站的名称。网站没有声明的话, 在网站上搜索一次, 复制结果页的地址, 把搜索词换成 `{query}`。

网址框右边的 **测试** 按钮不用保存就能检查网址: 输入搜索词 (第一次是 `test`; 留空 = 和只输入关键字加空格一样, 可以试 `{query|...}` 的默认值), 点 OK 就用框里现在的网址打开, 浏览器和编码都和真正搜索时一样。

每个引擎还有一个 Id, 是区分引擎用的短名称, 编辑窗口里不显示: 设置文件和 [兜底搜索](#兜底搜索) 按它找引擎, 自带的引擎按它找自己的图标。新加的引擎点 OK 时按第一个关键字生成 (`gh` → `gh`; 别的引擎已经用了就是 `gh2`; 关键字里没有英文字母或数字 → `web`), 以后改关键字也不变。想自己定, 用 [导入表格](#批量导入--导出) 的 Id 列或改 `ALTRun.json`。

例子:

| 名称 | 关键字 | 网址 |
|---|---|---|
| 必应词典 | `dict` | `https://cn.bing.com/dict/search?q={query}` |
| Amazon | `amz` | `https://www.amazon.com/s?k={query}` |
| 本地开发服务器 | `lh` | `http://localhost:{query\|8000}` (8000 是端口号: `lh ` 打开 8000, `lh 3000` 打开 3000) |

### 一次打开几个网页
在 **网址** 里写几行, 每行一个网址 (在框里按 `Enter` 换行). 搜索一次就按顺序把它们都打开, 例如比价, 或者同时查两本词典:

![一个引擎写两个网址](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/websearch-editor.png)

```text
https://cn.bing.com/dict/search?q={query}
https://www.youdao.com/result?word={query}&lang=en
```

| 输入 | 打开什么 |
|---|---|
| `dict hello` | 两个网页都搜索 "hello", 在浏览器里各开一个标签页 |
| `dict` 再按 `Enter` | 补全成 `dict ` (还不打开) |

![结果: 第一个网址和还有几个](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/websearch-multi.png)

- 最多 10 个网址; 空行跳过
- 每一行都可以用 `{query}` / `{query\|默认值}`. 关键字加空格后什么都不输入时, 默认值用第一个 `{query\|...}` 的; 默认值为空 (`{query\|}`) 时每一行都直接打开, `{query}` 换成空
- 结果下面显示第一个网址和还有几个, 例如 `https://cn.bing.com/dict/search?q=hello  (还有 1 个)`; `Alt+Enter` 复制所有网址, 每行一个
- 网页之间隔 0.25 秒打开, 浏览器还在启动时也不会漏掉. 选中内容或剪贴板历史里的一条按 `→` 用这个引擎搜索, 也都会打开
- 偏好设置的列表里几行用 `|` 隔开显示; **下载网站图标** 用第一个网址的网站

### 搜索剪贴板
- 只在输入了关键字加空格 (`g `) 时才读取剪贴板; 只输入关键字 (`g`) 或引擎名称 (例如 `google`) 的补全提示不读
- 只读文字: 空白合并成一个空格, 最多 200 个字符。文字和图片一起复制时 (例如 Excel 的单元格) 搜索文字; 复制的是文件时不搜索
- 密码管理器 (KeePass、1Password、Bitwarden...) 复制的内容不读, 和剪贴板历史一样; 回车前结果下面显示完整网址, 能看清要发出去的内容
- 网址里写的是 `{query}` 的引擎 (自己加的, 或自带的改过网址的) 没有这个效果, 想要就把 `{query}` 改成 `{query|clipboard}`; 反过来, 不想搜剪贴板就把 `{query|clipboard}` 改成 `{query}`
- 剪贴板历史里选中一条文字按 `→`, 也可以用每个网站搜索这一条

## 批量导入 / 导出
偏好设置 → 网页搜索 → "更多 ▾":
- **从表格导入**: 把 Excel 里选中复制的单元格粘贴进来, 或者点 "打开文件" 读取 CSV / TSV 文件 (UTF-8, 或者系统默认编码, 例如中文 Excel 保存的 GBK)。列的顺序: 名称 | 关键字 | 网址 | Id (可选) | 图标 (可选)。第一行是表头时自动跳过
- 没有关键字或网址的行跳过; 没有名称时用关键字。几个网址 ([一次打开几个网页](#一次打开几个网页)) 写在同一个单元格里, 一行一个 (Excel 里在单元格内按 `Alt+Enter` 换行)
- 名称和已有的引擎相同 (不分大小写) 的会更新关键字和网址, 这一行有 Id 和图标时也更新; 其它的加在后面。新加的引擎没有 Id 时按关键字生成一个 (`gh` → `gh`; 别的引擎已经用了就是 `gh2`), [兜底搜索](#兜底搜索) 用它
- 导入后要在偏好设置里点 "确定" 或 "应用" 才保存; 点 "取消" 就不导入
- **导出为 CSV**: 偏好设置里现在的列表, 带表头, UTF-8 带 BOM, 可以直接用 Excel 打开修改后再导入

| 名称 | 关键字 | 网址 | Id | 图标 |
|---|---|---|---|---|
| Google | g | https://www.google.com/search?q={query\|clipboard} | google | |
| Jira | jira | https://jira.example.com/browse/{query} | | |

## 兜底搜索
没有任何结果时, 列表里显示几个兜底项, 默认是 "用 Google 搜索 '...'"、"搜索文件"、"用 Bing 搜索 '...'"。在 偏好设置 → 网页搜索 → "兜底搜索" 里改: 列表里有所有引擎和 "搜索文件", 勾选要显示的; 选中一项点 上移 / 下移 调整顺序。上面新加的引擎出现在列表最后, 不勾选; 删掉的引擎也从列表里去掉。设置里存的是引擎的 Id (见 [添加和修改](#添加和修改))。

## 设置文件
`Features.WebSearch` → `Engines` (引擎列表, 每一条 `Id` / `Keyword` / `Title` / `Url` / `Icon`) 和 `Fallbacks`, 见 [设置文件参考](Configuration-zh#websearch-网页搜索)。整个功能可以在 偏好设置 → 功能 里关掉。
