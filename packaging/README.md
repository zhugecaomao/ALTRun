# Scoop / winget 安装包

| 文件 | 说明 |
|---|---|
| `../bucket/altrun.json` | Scoop 清单。仓库本身就是一个 bucket: `scoop bucket add altrun https://github.com/zhugecaomao/ALTRun` |
| `winget/*.yaml` | winget 清单 (zip 里的便携版 ALTRun.exe)。2026-11 已收录到 [microsoft/winget-pkgs](https://github.com/microsoft/winget-pkgs): `winget install zhugecaomao.ALTRun` |
| `Get-ScannedPackage.ps1` | 取以前一次 "Publish release" 或 "Release package" 运行编译、测试、扫描过的包, 原样发布 (`from_run`, 见下文) |
| `Update-Manifests.ps1` | 把两个清单更新到新版本 (版本号、下载地址、SHA256) |
| `Release-Notice.sh` | 正式版发布后, 在 Release 说明里 `(#N)` 引用的开着的 issue 下评论 (`.github/workflows/release-notice.yml`, 见 Wiki Development 的 "发布流程") |
| `Update-TestRelease.ps1` | 测试版 (main 上 `publish = false` 的 Release 运行) 放到固定的预发行 `test-latest`, 不登录 GitHub 也能下载: 第一次新建, 以后移动标签、换 zip、改说明 (不重建, 免得关注 Releases 的人每次都收到通知); 预发行不是 "latest", 检查更新、Scoop、网站、Release notice 都不会读到它。换掉 zip 会清零它的下载次数, 所以换之前先把下载次数累加进发布说明里一行不显示的注释 (`<!-- altrun-test-downloads: N counted: ... -->`), 网站和 README 的下载数 (`site/build.py`) 加上它 |
| `Submit-Winget.ps1` | 向 winget-pkgs 提交新版本: 先把 token 所属账号 fork 的 winget-pkgs 同步到最新, 再用 wingetcreate 开 PR |

## 发布新版本时
创建 GitHub Release 之前, Release 工作流先把要发布的 `ALTRun.exe` 上传到 VirusTotal 扫描 (`Scan-VirusTotal.ps1`)。有引擎报恶意 (malicious), 或 15 分钟内没有结果, 就停下, 不建 Release、不更新清单; 报告链接和报毒的引擎在运行摘要里。确认是误报后重新运行: `allow_detections` 填报毒的引擎名 (例如 `Microsoft, Gridinsoft`; 出现没写的引擎照样停下), `from_run` 填停下的那次运行的编号 (运行页面网址末尾的数字)。只报 "可疑" (suspicious) 的不拦。测试版勾选 `virustotal` 也会扫, 扫的是加测试签名之前的文件。 没有引擎报恶意时, `Add-VirusTotalLine.ps1` 把 `VirusTotal: 0 / <引擎数>` 和报告链接写进 Release 说明 (英文和中文摘要后各一行), 发布后随清单的提交写进 CHANGELOG 的这一节; 带 `allow_detections` 发布的不写。

**不重新编译就发布 (`from_run`)**: 同一份代码再编译一次, SHA256 可能不同 (Ahk2Exe 在版本信息里留下没清零的字节, 随编译时的路径和环境变量变), 杀毒引擎的结果也就不算数了。填了 `from_run` 时, `Get-ScannedPackage.ps1` 下载那次运行的包, 核对版本、提交 (必须在 main 里)、GitHub 记录的 SHA256, 以及 `ALTRun.exe` 就是那次上传到 VirusTotal 的文件, 再扫描一次, 然后发布; 标签打在那次编译的提交上。只认 main 上的 "Publish release" 和 "Release package" 运行, 测试版的包不行。不勾 `publish` 时只核对和扫描, 什么都不发布 (例如厂商答复误报后看看结果)。GitHub 保留运行的包和日志 90 天。

**先编译, 以后再发布 (`hold`)**: 勾 `publish` 和 `hold` 运行 Release (运行名称 "Release package"): 和发布时一样编译 (不加测试签名)、测试、打包、扫描, 但不建 Release, 也不更新 CNB、清单和 winget; 有引擎报恶意时运行仍算成功, 结果在运行摘要里。可以先把这个 `ALTRun.exe` 送给厂商审核, 之后 `publish` 加 `from_run` (这次运行的编号) 发布同一个文件。

**撤回和恢复正式版**: 撤回时在 Release 页面勾 **Set as a pre-release** (不要删除), 运行 **Sync to CNB** (`version` 填撤回的版本: 改过的标题、说明和预发行标记也搬到 CNB, 那边的页面不能改), 再把 Scoop / winget 清单改回上一版。恢复时运行 Release, 勾 `publish`, `from_run` 填发布它的那次运行: 包和撤回的 zip 完全相同时, 去掉预发行标记、重新设为 Latest, 其余步骤 (CNB、清单、winget) 照常; 已经通知过的 issue 不会再通知。

`VT_API_KEY`: 在 virustotal.com 登录 → 头像 → API key, 复制后在本仓库 Settings → Secrets and variables → Actions 里新建 `VT_API_KEY`。没有设置时发布会停下 (不会悄悄跳过)。免费接口只能非商业使用, 每分钟 4 次 (一次上传 + 每 20 秒查一次); 上传的文件会分享给 VirusTotal 的合作厂商。

Release 工作流 (publish = true) 创建 GitHub Release 之后会自动:
1. 运行 `Update-Manifests.ps1`, 把 Scoop / winget 清单更新到新版本并提交到 main。Scoop 用户 `scoop update altrun` 就能拿到新版本
2. 如果仓库设置了 `WINGET_TOKEN` secret, 运行 `Submit-Winget.ps1`: 先用 GitHub 的 merge-upstream 把你 fork 的 winget-pkgs 同步到最新 (winget-pkgs 每天有几百个提交, fork 放着不管会落后很多, wingetcreate 自己同步不了时会失败, 2026.11.03 就遇到过); fork 的 master 上有自己的提交、合并不了时 (2026.11.03 和 2026.11.09 都遇到过), 把它的 master 直接设成上游的最新提交, 和网页上的 Sync fork → Discard commits 一样 (这个 fork 只用来开 winget 的 PR, 每个 PR 用自己的分支, master 上的东西都不需要)。再用 [wingetcreate](https://github.com/microsoft/winget-create) 提交新版本的 PR (微软自动检查后合并, 一般 1~3 天); 下载安装包失败时 (GitHub 偶尔超时返回 504) 隔 30 / 60 / 120 / 240 秒再试, 最多 4 次。这一步失败不影响发布
3. 提交失败时 (日志里会写原因): 在 Actions 里运行 **Submit to winget** 工作流重新提交 (版本号留空 = 最新的 Release)。如果日志说 fork 同步不了 (自动丢弃 fork 的提交也失败了), 先在 GitHub 上打开你的 winget-pkgs fork → Sync fork → Discard commits, 或者直接删掉这个 fork (下次会重新创建), 再运行

`WINGET_TOKEN`: GitHub → Settings → Developer settings → Personal access tokens → Tokens (classic), 勾选 `public_repo`; 然后在本仓库 Settings → Secrets and variables → Actions 里新建 `WINGET_TOKEN`。没有设置时跳过这一步, winget 用户就收不到新版本, 需要每次手动运行 `wingetcreate update` (见下文)。

## 代码签名 (SignPath)
ALTRun.exe 没有签名时, Windows SmartScreen 会提示 "无法识别的应用 / 未知发布者", 部分杀毒软件也更容易误报。
[SignPath Foundation](https://signpath.org/) 免费为开源项目提供代码签名证书, Release 工作流已经准备好, 设置后自动签名:

1. 在 https://signpath.org/apply 申请 (要求: 开源许可、项目在维护、源码和构建都在 GitHub 上)。申请前在 README 里加上下面的 "代码签名策略" 一节 (已于 2026-10 通过)
2. 通过后会收到两封邮件: 新 OSS 组织的邀请, 以及 CI 用户邮箱的确认。顺序是: 先注册 SignPath 账号 → 用它接受组织邀请 → 再确认 CI 用户邮箱 (没接受邀请之前确认不了)
3. 在 SignPath 里 (https://app.signpath.io):
   - **Projects → Add**: 名称和 slug 都写 `ALTRun` (工作流里的 `project-slug`), Repository URL 写 `https://github.com/zhugecaomao/ALTRun`
   - **Artifact configuration**: 粘贴 [`signpath/artifact-configuration.xml`](signpath/artifact-configuration.xml) 并设为默认。GitHub Actions 上传的产物总是 zip, 所以配置是 "zip 里的 ALTRun.exe"
   - **Trusted build systems**: 给项目关联 `GitHub.com`
   - **Signing policies**: 先建 `test-signing` (测试证书, CI 用户可以提交, 不需要批准); 正式证书导入后再建 `release-signing` (正式证书, 需要批准人在网页上批准)
   - **CI 用户 → API token**: 生成一个 token, CI 用户要是这两个签名策略的 Submitter
   - 组织 ID 在 Organization settings 里
4. 本仓库 Settings → Secrets and variables → Actions:
   - Secrets 新建 `SIGNPATH_API_TOKEN` (上面 CI 用户的 API token)
   - Variables 新建 `SIGNPATH_ORGANIZATION_ID`
5. 之后运行 Release `publish = false`, 编译出的 ALTRun.exe 会先送到 SignPath 用测试证书签名 (自签名证书, Windows 显示为不受信任, 只用来验证流程), 再做升级测试和打包
6. 测试签名成功后告诉 SignPath Foundation, 他们检查设置后订购正式证书并导入组织。建好 `release-signing` 后, Variables 再新建 `SIGNPATH_RELEASE_SIGNING` = `true`: 之后 `publish = true` 用正式证书签名, 需要在 SignPath 网页上批准 (30 分钟内)。在这之前正式发布照常发布未签名的版本

README 的 "代码签名策略 / Code signing policy" 一节和官网下载区 (https://zhugecaomao.github.io/ALTRun/#download) 的说明已经写好 (SignPath Foundation 要求下载页写明使用他们的代码签名), 申请表里的 Download URL 填官网的这个地址。

## 第一次提交到 winget (已完成)
2026-11 已经完成, winget-pkgs 收录了 2026.10.26。下面的步骤留作记录 (在 Windows 上):

```powershell
winget install Microsoft.WingetCreate      # 装好后关闭并重新打开 PowerShell
cd $env:TEMP
Invoke-WebRequest https://github.com/zhugecaomao/ALTRun/archive/refs/heads/main.zip -OutFile ALTRun-main.zip
Expand-Archive ALTRun-main.zip -DestinationPath . -Force
wingetcreate submit .\ALTRun-main\packaging\winget
```
(不需要安装 git: 直接下载仓库的 zip, 只用到里面 `packaging\winget` 的 4 个文件。)

第一次运行会打开浏览器要求登录 GitHub 并授权 wingetcreate; 它会 fork winget-pkgs 并创建 PR。PR 里的自动检查 (清单验证、下载、杀毒扫描、安装测试) 全部通过后, 由微软的维护者合并。

以后的版本: 设置 `WINGET_TOKEN` 让 Release 工作流自动提交; 或者手动运行
  `wingetcreate update zhugecaomao.ALTRun --version <版本> --urls <zip 下载地址> --submit`

## 设置保存在哪里
ALTRun 是便携软件, 设置和数据 (`Data\`, 设置文件是 `Data\ALTRun.json`)、`Themes\` 都在程序目录里。
- **Scoop**: 程序在 `scoop\apps\altrun\current`。`Data` (包括设置) 和 `Themes` 由 Scoop 保存在 `scoop\persist\altrun` (目录联接)。2026.09.26 及更早的版本把 `ALTRun.json` 放在程序目录: 清单在安装时把它从 persist 复制进来、卸载前复制回去 (ALTRun 保存设置时替换整个文件, 不能用硬链接)。persist 的 `Data\` 里已经有 `ALTRun.json` 后就不再复制; 新版本第一次启动时自己把程序目录里的 `ALTRun.json` 移到 `Data\`, 所以同一份清单对新旧版本都适用。升级、卸载后重新安装, 设置都会保留。`scoop update altrun` 之前请先退出 ALTRun
- **winget**: 程序在 `%LOCALAPPDATA%\Microsoft\WinGet\Packages\zhugecaomao.ALTRun_...`。升级只替换 zip 里的文件, 设置保留; 卸载时留下 `Data` (包括设置)、`Themes`, 重新安装后接着使用

两种方式都在 Windows 上测试过: 安装旧版本 → 修改设置 → 升级 → 设置、Data、Themes 都在。
