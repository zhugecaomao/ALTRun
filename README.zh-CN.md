<h1 align="center"><img width="48" alt="ALTRun" src="docs/images/logo.png" /> ALTRun</h1>

<p align="center"><a href="README.md">English</a> | <b>简体中文</b></p>

<p align="center">
  <b>轻量、开源的 Windows 启动器, 操作方式参照 macOS 上的 <a href="https://www.alfredapp.com/">Alfred</a></b><br>
  按 <code>Alt+Space</code>, 输入几个字母, 按 <code>Enter</code>: 程序、文件、网页、计算、剪贴板、系统命令, 一个窗口完成
</p>

<p align="center">
  <a href="https://github.com/zhugecaomao/ALTRun/releases/latest"><img alt="Release" src="https://zhugecaomao.github.io/ALTRun/badges/release.svg"></a>
  <a href="https://github.com/zhugecaomao/ALTRun/releases"><img alt="Downloads" src="https://zhugecaomao.github.io/ALTRun/badges/downloads.svg"></a>
  <a href="https://github.com/zhugecaomao/ALTRun/actions/workflows/tests.yml"><img alt="Tests" src="https://github.com/zhugecaomao/ALTRun/actions/workflows/tests.yml/badge.svg?branch=main"></a>
  <a href="https://www.autohotkey.com/"><img alt="AutoHotkey v2" src="docs/images/badges/autohotkey.svg"></a>
  <img alt="Windows" src="docs/images/badges/platform.svg">
  <a href="LICENSE"><img alt="License: GPL-3.0" src="docs/images/badges/license.svg"></a>
</p>

<p align="center">
  <a href="https://zhugecaomao.github.io/ALTRun/">官网</a> ·
  <a href="#为什么选择-altrun">为什么选择</a> ·
  <a href="#亮点">亮点</a> ·
  <a href="#快速开始">快速开始</a> ·
  <a href="https://github.com/zhugecaomao/ALTRun/wiki">使用文档 (Wiki)</a> ·
  <a href="CHANGELOG.md">更新日志</a>
</p>

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/images/screenshots/demo-dark.png">
    <img src="docs/images/screenshots/demo.png" width="700" alt="ALTRun: 输入即搜、操作面板、单位换算、文件搜索">
  </picture>
</p>


## 为什么选择 ALTRun
- **小巧**: 约 2.5 MB, 运行时约占用 30 MB 内存, 一个 `ALTRun.exe` 加少量资源文件, 不用安装 .NET、Electron 等运行库。
- **快速**: 输入即出结果; 开着 [Everything](https://www.voidtools.com/) 时毫秒级搜遍全盘文件。
- **越用越懂你**: 记住每次输入后选了哪一项, 常用的排在前面; 支持单词首字母 (`vsc` → Visual Studio Code) 和拼音首字母 (`wx` → 微信)。
- **键盘优先**: `→` 打开操作面板, `F3` 直接编辑, `Ctrl+1`–`Ctrl+9` 直接打开结果, `?` 查看全部快捷键。
- **便携、注重隐私**: 免安装、不写注册表、不需要管理员权限、没有后台服务; 数据留在你的电脑上, 不收集遥测数据。
- **随时更新**: 新版本在搜索窗口里提示, 按 `Enter` 安装, 先校验 SHA256, 设置不变; 也可以用 winget 和 Scoop。
- **免费开源**: GPL-3.0 许可, 每次改动都在 Windows 上自动运行一万多项测试。


## 亮点
<table>
<tr>
<td width="50%" align="center"><b>搜索一切</b>: 程序、文件、自定义命令、窗口、系统命令都在一个搜索框里, 输入即出 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Usage-zh">详情</a>)</td>
<td width="50%" align="center"><b>操作面板</b>: 按 <code>→</code> 用管理员身份运行、打开所在文件夹、复制路径、在这里打开终端... (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Usage-zh#操作面板">详情</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/screenshots/search.png" alt="搜索窗口"></td>
<td width="50%"><img src="docs/images/screenshots/actions.png" alt="操作面板"></td>
</tr>
<tr>
<td width="50%" align="center"><b>对话框快速跳转 (Quick Switch)</b>: 打开 / 保存对话框 (AutoCAD、WPS Office、GIMP、PDF-XChange Editor 也支持) 一键跳到资源管理器、Total Commander、Directory Opus、Arke 或 ZSDesk 里打开的文件夹 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Quick-Switch-zh">详情</a>)</td>
<td width="50%" align="center"><b>选中内容的操作</b>: 在任何程序里选中文字、文件或网址, 按 <code>Ctrl+Alt+\</code>, 为这类内容设的命令排在最前 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Content-Types-zh">详情</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/screenshots/demo-quickswitch.png" alt="对话框快速跳转: Ctrl+G 和文件夹面板把对话框跳到打开的文件夹"></td>
<td width="50%"><img src="docs/images/screenshots/actions-file-type.png" alt="Markdown 文件: 自己的命令排在最前"></td>
</tr>
<tr>
<td width="50%" align="center"><b>截图</b>: 按 <code>PrintScreen</code> 截取区域、窗口或整个屏幕, 加上箭头、文字、马赛克或聚光灯, 然后复制、保存或贴在屏幕最前面 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Screenshots-zh">说明</a>)</td>
<td width="50%" align="center"><b>长截图和录屏</b>: 自动滚动把整页拼成一张图, 录成 MP4 或 GIF, 还能识别图片里的文字, 都不联网 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Screenshots-zh#长截图">说明</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/screenshots/screenshot-marks.png" alt="截图标注: 高亮、马赛克、方框、文字和箭头, 下面是工具条"></td>
<td width="50%"><img src="docs/images/screenshots/screenshot-recording.png" alt="录屏: 红框里是录制的区域, 旁边是时间和停止按钮"></td>
</tr>
<tr>
<td width="50%" align="center"><b>剪贴板历史</b>: <code>Ctrl+Alt+C</code> 找回复制过的文字 (带格式)、文件和图片, 筛选后粘贴 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Clipboard-zh">详情</a>)</td>
<td width="50%" align="center"><b>文字片段</b>: 在任何程序里输入 <code>;thx</code>, 展开成回复、签名或地址 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Snippets-zh">详情</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/screenshots/demo-clipboard.png" alt="剪贴板历史: Ctrl+Alt+C, 筛选, Enter 粘贴"></td>
<td width="50%"><img src="docs/images/screenshots/demo-snippets.png" alt="文字片段: ;thx 展开成一封回复"></td>
</tr>
<tr>
<td width="50%" align="center"><b>文件搜索</b>: <code>空格</code> + 名称; 开着 Everything 时搜遍全盘, 否则用内置索引 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/File-Search-zh">详情</a>)</td>
<td width="50%" align="center"><b>按类型搜索</b>: <code>doc 报告</code> 只搜文档; 还有 <code>pic</code>、<code>video</code>、<code>zip</code>、<code>exe</code>、<code>cad</code>... 类型可以自己加 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/File-Search-zh#文件类型和扩展名">详情</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/screenshots/files.png" alt="文件搜索"></td>
<td width="50%"><img src="docs/images/screenshots/filetype.png" alt="按类型搜索: doc report 只搜文档"></td>
</tr>
<tr>
<td width="50%" align="center"><b>浏览文件夹</b>: 输入路径; <code>Tab</code> 进入, <code>Backspace</code> 返回上一级 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/File-Search-zh#浏览文件夹">详情</a>)</td>
<td width="50%" align="center"><b>拼音首字母</b>: <code>jsb</code> 找到记事本, 文件名也可以 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Usage-zh#怎样匹配">详情</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/screenshots/demo-browse.png" alt="浏览文件夹: 输入路径, Tab, 筛选, Backspace"></td>
<td width="50%"><img src="docs/images/screenshots/pinyin.png" alt="拼音首字母"></td>
</tr>
<tr>
<td width="50%" align="center"><b>窗口切换</b>: <code>w</code> + 标题或程序名, 切换到已经打开的窗口 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Window-Switching-zh">详情</a>)</td>
<td width="50%" align="center"><b>菜单搜索</b>: <code>m</code> + 命令名的一部分, 执行打开 ALTRun 之前那个程序的菜单命令, 比如记事本、Total Commander (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Menu-Search-zh">详情</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/screenshots/windows.png" alt="窗口切换"></td>
<td width="50%"><img src="docs/images/screenshots/menu-search.png" alt="菜单搜索: m 加命令名的一部分, 在记事本里执行"></td>
</tr>
<tr>
<td width="50%" align="center"><b>计算器</b>: <code>12*(3+4)</code>、<code>10 km in mi</code>、<code>255 in hex</code>、<code>today + 30 days</code>、<code>100 usd to cny</code>, 输入即出结果 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Calculator-zh">详情</a>)</td>
<td width="50%" align="center"><b>网页搜索</b>: <code>g 关键词</code>、<code>bd 关键词</code> 或自己加的搜索引擎; 一个关键字可以同时打开几个网站 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Web-Search-zh">详情</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/screenshots/demo-calculator.png" alt="计算器: 输入即出结果, 也能换算单位"></td>
<td width="50%"><img src="docs/images/screenshots/websearch.png" alt="网页搜索"></td>
</tr>
<tr>
<td width="50%" align="center"><b>脚本</b>: <code>.ahk</code>、<code>.ps1</code>、<code>.py</code> 脚本变成命令, 还能在你打字时列出实时结果 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Scripts-zh#实时结果">详情</a>)</td>
<td width="50%" align="center"><b>主题</b>: 22 套内置主题, 每套三种密度, 可以跟随 Windows 浅色 / 深色模式; 也可以用<a href="https://zhugecaomao.github.io/ALTRun/theme.html">在线主题生成器</a>做自己的主题 (<a href="https://github.com/zhugecaomao/ALTRun/wiki/Themes-zh">详情</a>)</td>
</tr>
<tr>
<td width="50%"><img src="docs/images/screenshots/script-filter.png" alt="脚本的实时结果"></td>
<td width="50%"><img src="docs/images/screenshots/prefs-appearance.png" alt="主题"></td>
</tr>
</table>

截图由 [Tests/Screenshots](Tests/Screenshots/TakeScreenshots.ahk) 在 GitHub Actions 的 Windows 机器上自动生成。


## 更多功能
- **搜索**: 浏览器书签和历史记录、最近的文件、置顶、常用和最近使用、系统命令和 40 多个 Windows 设置页面、终端 (`>ipconfig`)、大字显示
- **自定义**: 带参数的自定义命令、路径用的环境变量、内容类型、自定义热键、在资源管理器里 "发送到 ALTRun"、[脚本库](https://zhugecaomao.github.io/ALTRun/#scripts)
- **工具**: 重命名时一键加日期 (`Ctrl+D`)、用 robocopy 同步文件夹、延迟启动、CapsLock 切换输入法、给结构工程师的 PT 工具箱
- **界面**: 简体中文、繁體中文、English、日本語

全部功能和截图: [功能一览](https://github.com/zhugecaomao/ALTRun/wiki/Features-zh)。


## 快速开始
1. [下载最新版本](https://github.com/zhugecaomao/ALTRun/releases/latest), 解压到任意文件夹, 运行 `ALTRun.exe` (不用安装, 也不需要 AutoHotkey; 国内从 [CNB 镜像](https://cnb.cool/altrun.ahk/ALTRun/-/releases) 下载通常更快)。也可以用包管理器安装:
   ```powershell
   winget install zhugecaomao.ALTRun
   # 或者
   scoop bucket add altrun https://github.com/zhugecaomao/ALTRun
   scoop install altrun
   ```
2. 按 `Alt+Space` (或 `Alt+R`), 输入几个字母, 按 `Enter`。
3. 输入 `?` 查看全部搜索语法和快捷键; 按 `Ctrl+,` 打开偏好设置。

如果 Windows SmartScreen 拦截, 点 **更多信息** → **仍要运行**; 杀毒软件误报见 [常见问题](https://github.com/zhugecaomao/ALTRun/wiki/FAQ-zh#杀毒软件报毒)。升级、用 AutoHotkey v2 运行源码、卸载: 见 [安装与升级](https://github.com/zhugecaomao/ALTRun/wiki/Installation-zh)。

| 要做的事 | 输入 |
|---|---|
| 打开程序 | `word` → `Enter` |
| 找文件或文件夹 | `空格`, 然后 `report` |
| 计算 | `12*(3+4)`; `Enter` 复制结果 |
| 搜索网页 | `g 关键词` |
| 从剪贴板历史粘贴 | `Ctrl+Alt+C` |
| 在终端里运行命令 | `>ipconfig /all` |
| 看对结果能做什么 | `→` 或右键 |
| 编辑选中的命令 | `F3` |

全部快捷键: [搜索与快捷键](https://github.com/zhugecaomao/ALTRun/wiki/Usage-zh#快捷键)。


## 文档
[Wiki](https://github.com/zhugecaomao/ALTRun/wiki/Home-zh) 详细介绍每个功能, 附示例。可以从这几页开始:
[功能一览](https://github.com/zhugecaomao/ALTRun/wiki/Features-zh) ·
[5 分钟上手](https://github.com/zhugecaomao/ALTRun/wiki/Getting-Started-zh) ·
[搜索与快捷键](https://github.com/zhugecaomao/ALTRun/wiki/Usage-zh) ·
[自定义命令](https://github.com/zhugecaomao/ALTRun/wiki/Custom-Commands-zh) ·
[文字片段](https://github.com/zhugecaomao/ALTRun/wiki/Snippets-zh) ·
[对话框快速跳转](https://github.com/zhugecaomao/ALTRun/wiki/Quick-Switch-zh) ·
[脚本扩展](https://github.com/zhugecaomao/ALTRun/wiki/Scripts-zh) ·
[设置文件参考](https://github.com/zhugecaomao/ALTRun/wiki/Configuration-zh) ·
[常见问题](https://github.com/zhugecaomao/ALTRun/wiki/FAQ-zh)


## 反馈与参与
- [报告问题](https://github.com/zhugecaomao/ALTRun/issues/new?template=bug_report.yml) (请写上 Windows 版本和重现步骤)、[功能建议](https://github.com/zhugecaomao/ALTRun/issues/new?template=feature_request.yml) 或 [发起讨论](https://github.com/zhugecaomao/ALTRun/issues/new?template=discussion.yml), 中文、英文都可以
- QQ 交流群: **48931434** (ALTRun AHK 交流), 交流使用技巧、配置和 AutoHotkey 脚本。问题和建议仍请提交到上面的 GitHub, 这样不会漏掉, 别人也能搜到
- 代码: 先读 [CONTRIBUTING.md](CONTRIBUTING.md#参与贡献); [开发指南](https://github.com/zhugecaomao/ALTRun/wiki/Development-zh) 介绍项目结构、测试和如何添加搜索功能
- 脚本: 通过 Pull Request 投稿到 [脚本库](docs/scripts/README.md#contributing-a-script--投稿脚本)

如果 ALTRun 对你有帮助, 欢迎点个 Star ⭐


## Code signing policy
Free code signing provided by [SignPath.io](https://about.signpath.io/), certificate by [SignPath Foundation](https://signpath.org/).

- Only `ALTRun.exe` built from this repository's source by the [Release workflow](.github/workflows/release.yml) is signed.
- Committers and reviewers: [zhugecaomao](https://github.com/zhugecaomao)
- Approvers: [zhugecaomao](https://github.com/zhugecaomao)
- Privacy policy: [SECURITY.md](SECURITY.md#privacy-policy) (中文: [隐私说明](SECURITY.md#隐私说明))


## 许可证与致谢
ALTRun 以 [GPL-3.0](LICENSE) 许可开源 © zhugecaomao

感谢这些项目:
- [ALTRun](https://github.com/etworker/ALTRun) (etworker, Delphi): 名字和最初的设计
- [RunZ](https://github.com/goreliu/runz) (goreliu, AutoHotkey): 用 AutoHotkey 写启动器的思路
- [Alfred](https://www.alfredapp.com/): 操作方式
- [Listary](https://www.listary.com/): 对话框快速跳转参考了它的 Quick Switch
- [pypinyin](https://github.com/mozillazg/python-pinyin) (Copyright (c) 2016 mozillazg, 闲耘; [MIT](https://github.com/mozillazg/python-pinyin/blob/master/LICENSE.txt)): 生僻字和繁体字的拼音首字母, 以及全拼用的每个字的全部读音 (Resources\PinyinReadings.txt)
- [OpenCC](https://github.com/BYVoid/OpenCC) (BYVoid; [Apache License 2.0](https://github.com/BYVoid/OpenCC/blob/master/LICENSE)): 简繁对照表 (Resources\Kanji.txt) 里的一部分字
