# Puts a test build on the fixed pre-release "test-latest", so a user asked to try a fix can download it without signing in to GitHub
# (the Actions artifacts need a GitHub account). Runs in the Release workflow for a test build on main:
#   pwsh packaging/Update-TestRelease.ps1 -Version 2026.12.02.2 -Zip build/ALTRun_v2026.12.02.2.zip -Notes build/notes.md -Sha <commit>
#
# The release is made once and edited after that: its tag moves to the new commit, the zip is replaced, and the title and notes are
# rewritten. Deleting and creating it again each time would notify everyone watching the repository's releases for every test build.
# A pre-release is never GitHub's "latest" release, and everything that looks for a new version asks for that one (releases/latest
# or gh release view without a tag): the update check in ALTRun, Scoop's checkver, the README links, the site, the release notice
# and winget never see it.
param(
    [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][string]$Zip,
    [Parameter(Mandatory)][string]$Notes,
    [Parameter(Mandatory)][string]$Sha,
    [string]$Repository = 'zhugecaomao/ALTRun',
    [string]$Tag = 'test-latest'
)
$ErrorActionPreference = 'Stop'
function Invoke-Gh {
    gh @args
    if ($LASTEXITCODE) { throw "gh $($args -join ' ') failed (exit code $LASTEXITCODE)" }
}

# The notes: what this release is (in English and Chinese), then the CHANGELOG section of the test build. Its "Full Changelog" link ends at the
# version, which is not a tag for a test build, so it ends at the commit instead
$intro = @(
    "Test build $Version for trying a fix or a new feature before the next release; it is replaced by each new test build, and the update check doesn't offer it: to install it, search 'update test' in ALTRun."
    ''
    "测试版 $Version, 用来在下一个正式版之前试用修复或新功能; 每次出新的测试版时替换, 检查更新不会提示它; 要安装它, 在 ALTRun 里搜索 'update test'。"
)
$body = (Get-Content $Notes -Encoding UTF8) -replace "(/compare/[^ ]+\.\.\.)$([regex]::Escape($Version))$", "`${1}$Sha"
$testNotes = Join-Path (Split-Path $Notes) 'test-notes.md'
$intro + '' + $body | Set-Content $testNotes -Encoding UTF8
$title = "Test build $Version"

$assets = gh release view $Tag --repo $Repository --json assets --jq '.assets[].name' 2>$null
if ($LASTEXITCODE) {
    $global:LASTEXITCODE = 0
    Write-Host "Creating the pre-release $Tag"
    Invoke-Gh release create $Tag $Zip --repo $Repository --prerelease --latest=false --target $Sha --title $title --notes-file $testNotes
} else {
    Write-Host "Moving $Tag to $Sha and replacing the zip"
    Invoke-Gh api -X PATCH "repos/$Repository/git/refs/tags/$Tag" -f "sha=$Sha" -F force=true --silent
    Invoke-Gh release upload $Tag $Zip --repo $Repository --clobber
    $zipName = Split-Path $Zip -Leaf
    foreach ($name in @($assets)) {
        if ($name -and $name -ne $zipName) { Invoke-Gh release delete-asset $Tag $name --repo $Repository --yes }
    }
    Invoke-Gh release edit $Tag --repo $Repository --prerelease --latest=false --title $title --notes-file $testNotes
}
Write-Host "https://github.com/$Repository/releases/tag/$Tag"
