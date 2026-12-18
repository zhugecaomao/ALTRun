# Puts a test build on the fixed pre-release "test-latest", so a user asked to try a fix can download it without signing in to GitHub
# (the Actions artifacts need a GitHub account). Runs in the Release workflow for a test build on main:
#   pwsh packaging/Update-TestRelease.ps1 -Version 2026.12.02.2 -Zip build/ALTRun_v2026.12.02.2.zip -Notes build/notes.md -Sha <commit>
#
# The release is made once and edited after that: its tag moves to the new commit, the zip is replaced, and the title and notes are
# rewritten. Deleting and creating it again each time would notify everyone watching the repository's releases for every test build.
# A pre-release is never GitHub's "latest" release, and everything that looks for a new version asks for that one (releases/latest
# or gh release view without a tag): the update check in ALTRun, Scoop's checkver, the README links, the site, the release notice
# and winget never see it.
#
# Replacing the zip loses its download count, so before the zip is replaced or deleted, its downloads are added to a line in the release
# notes that GitHub doesn't show (an HTML comment), which site/build.py adds to the website's and the README badge's downloads:
#   <!-- altrun-test-downloads: N counted: <asset id>=<count>,... -->
# N = the downloads of all the zips replaced so far; "counted" = the zips (asset id) whose downloads N already has, and how many. The line
# is written to the release before anything is replaced, so a run that stops halfway loses nothing: a zip still there adds only what it
# got since it was counted, here and in build.py, and a run again (or the next test build) counts nothing twice. Without the line (the
# first run, or someone removed it) N starts at 0; the downloads replaced before this line existed are not known
param(
    [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][string]$Zip,
    [Parameter(Mandatory)][string]$Notes,
    [Parameter(Mandatory)][string]$Sha,
    [string]$Repository = 'zhugecaomao/ALTRun',
    [string]$Tag = 'test-latest'
)
$ErrorActionPreference = 'Stop'
# GitHub's API answers 5xx now and then (12-17: HTTP 502 while deleting the old zip, which was deleted all the same, and the run stopped
# before the new title and notes): a few tries for each call, as Update-CnbRelease.ps1 does. Every call here can be made again (an edit,
# upload --clobber, moving the tag); deleting an asset that is gone already (taken by the try that got the error) counts as done
function Invoke-Gh {
    $ErrorActionPreference = 'Continue'                                 # (gh's error text on stderr is read below, not thrown)
    for ($attempt = 1; ; $attempt++) {
        $text = (gh @args 2>&1 | ForEach-Object { "$_" }) -join "`n"
        $code = $LASTEXITCODE
        if ($text) { Write-Host $text }
        if (-not $code) { return }
        if ($args[0] -eq 'release' -and $args[1] -eq 'delete-asset' -and $text -match '(?i)not found|HTTP 404') {
            Write-Host "$($args[2]) $($args[3]): gone already"
            return
        }
        if ($attempt -ge 3) { throw "gh $($args -join ' ') failed (exit code $code)" }
        Write-Host "gh $($args[0]) $($args[1]) failed (exit code $code), retrying in $($attempt * 10) s"
        Start-Sleep -Seconds ($attempt * 10)
    }
}

# The notes: what this release is (in English and Chinese), first that it is a test build and where the release is (maintainer 12-18: people
# landing on the Releases page should take the release), then the CHANGELOG section of the test build without its first lines "测试版。" /
# "Test build.", which the intro says already. Its "Full Changelog" link ends at the version, which is not a tag for a test build, so it ends
# at the commit instead
$latest = "https://github.com/$Repository/releases/latest"              # always the newest release, never this pre-release
$intro = @(
    "**This is a test build. For everyday use, download the [latest release]($latest).**"
    ''
    "Test build $Version lets you try fixes and new features before the next release, and may have problems the release doesn't. Each new test build replaces it, and ALTRun's update check doesn't offer it. To install it, search ``update test`` in ALTRun, or download the zip below."
    ''
    "**这是测试版. 日常使用请下载 [最新的正式版]($latest).**"
    ''
    "测试版 $Version 用来在下一个正式版之前试用修复和新功能, 可能有正式版没有的问题. 每出一个新的测试版就替换这一个, ALTRun 的检查更新不会提示它. 安装: 在 ALTRun 里搜索 ``update test``, 或下载下面的 zip."
)
$body = @((Get-Content $Notes -Encoding UTF8) -replace "(/compare/[^ ]+\.\.\.)$([regex]::Escape($Version))$", "`${1}$Sha")
$first = 0
while ($first -lt $body.Count -and $body[$first].Trim() -in @('', '测试版。', 'Test build.')) { $first++ }
$body = if ($first -lt $body.Count) { $body[$first..($body.Count - 1)] } else { @() }
$testNotes = Join-Path (Split-Path $Notes) 'test-notes.md'
$intro + '' + $body | Set-Content $testNotes -Encoding UTF8
$title = "Test build $Version"

$markPattern = '<!--\s*altrun-test-downloads:\s*(\d+)(?:\s+counted:\s*([\d=,]*))?\s*-->'   # site/build.py reads the same line (TEST_DOWNLOADS)

$json = gh api "repos/$Repository/releases/tags/$Tag" 2>$null
if ($LASTEXITCODE) {
    $global:LASTEXITCODE = 0
    Write-Host "Creating the pre-release $Tag"
    Invoke-Gh release create $Tag $Zip --repo $Repository --prerelease --latest=false --target $Sha --title $title --notes-file $testNotes
} else {
    $release = $json | Out-String | ConvertFrom-Json
    $oldNotes = [string]$release.body

    # Every zip on the release now is replaced or deleted below: add what each got since it was last counted
    $total, $before = [long]0, @{}
    if ($oldNotes -match $markPattern) {
        $total = [long]$Matches[1]
        foreach ($pair in ([string]$Matches[2] -split ',')) {
            if ($pair -match '^(\d+)=(\d+)$') { $before[$Matches[1]] = [long]$Matches[2] }
        }
    }
    $counted = foreach ($asset in @($release.assets)) {
        $id, $count = [string]$asset.id, [long]$asset.download_count
        $since = if ($before.ContainsKey($id)) { $count - $before[$id] } else { $count }
        $total += [math]::Max($since, [long]0)
        "$id=$count"
    }
    $mark = "<!-- altrun-test-downloads: $total" + $(if ($counted) { " counted: " + (@($counted) -join ',') }) + " -->"
    Write-Host "Test build downloads so far: $total ($mark)"

    # Written before anything is replaced; the visible notes stay those of the test build that is still there
    $markNotes = Join-Path (Split-Path $Notes) 'test-notes-mark.md'
    $kept = if ($oldNotes -match $markPattern) { $oldNotes -replace $markPattern, $mark } else { $oldNotes.TrimEnd() + "`n`n" + $mark }
    Set-Content $markNotes $kept -Encoding UTF8 -NoNewline
    Invoke-Gh release edit $Tag --repo $Repository --notes-file $markNotes

    Write-Host "Moving $Tag to $Sha and replacing the zip"
    Invoke-Gh api -X PATCH "repos/$Repository/git/refs/tags/$Tag" -f "sha=$Sha" -F force=true --silent
    Invoke-Gh release upload $Tag $Zip --repo $Repository --clobber
    $zipName = Split-Path $Zip -Leaf
    foreach ($name in @($release.assets.name)) {
        if ($name -and $name -ne $zipName) { Invoke-Gh release delete-asset $Tag $name --repo $Repository --yes }
    }
    # The new notes with the same line (test-notes.md, without it, goes to the CNB mirror too)
    $githubNotes = Join-Path (Split-Path $Notes) 'test-notes-github.md'
    @(Get-Content $testNotes -Encoding UTF8) + '' + $mark | Set-Content $githubNotes -Encoding UTF8
    Invoke-Gh release edit $Tag --repo $Repository --prerelease --latest=false --title $title --notes-file $githubNotes
}
Write-Host "https://github.com/$Repository/releases/tag/$Tag"
