# Takes the package that an earlier "Publish release" or "Release package" (input hold) run built, tested and scanned, so a release can
# go out without compiling again: compiling can give another SHA256 from the same source (Ahk2Exe leaves uninitialized bytes in the
# version information), and a virus scanner's answer about one file says nothing about the next. Run by .github/workflows/release.yml
# with the input from_run.
#
#   $env:GH_TOKEN = ...; ./packaging/Get-ScannedPackage.ps1 -RunId 53057204099 -Version 2027.01.01 -Repository zhugecaomao/ALTRun
#
# Stops unless: it was such a run of release.yml on main (a test build is signed with the test certificate and its tests ran
# elsewhere); its commit is in main and has this version; the artifact is the one GitHub stored (SHA256); and ALTRun.exe is the
# file that run uploaded to VirusTotal (SHA256 in its log). A version that is out already stops too, except one that was withdrawn
# (marked as a pre-release) with the very same zip: publishing makes it the latest release again.
# Writes build\ALTRun_v<version>.zip and build\ALTRun\, and the step outputs sha (the commit to tag) and withdrawn (true / false).
# GitHub keeps the artifacts and logs of a run for 90 days.
param(
    [Parameter(Mandatory)] [string] $RunId,
    [Parameter(Mandatory)] [string] $Version,
    [Parameter(Mandatory)] [string] $Repository
)
$ErrorActionPreference = "Stop"

$auth = @{ Authorization = "Bearer $env:GH_TOKEN" }                  # not sent on to the storage server that GitHub redirects a download to
function Invoke-Gh { $out = gh api @args; if ($LASTEXITCODE) { throw "gh api $args failed" }; $out }

if ($RunId -notmatch '^\d+$') { throw "from_run is the number of a run (the digits at the end of its address), not '$RunId'" }
$run = Invoke-Gh "repos/$Repository/actions/runs/$RunId" | ConvertFrom-Json
if ($run.path -ne ".github/workflows/release.yml" -or $run.display_title -notin "Publish release", "Release package" -or $run.head_branch -ne "main" -or $run.event -ne "workflow_dispatch") {
    throw "Run $RunId is '$($run.display_title)' ($($run.path), $($run.head_branch)), not a 'Publish release' or 'Release package' run on main"
}
$sha = $run.head_sha
$compare = Invoke-Gh "repos/$Repository/compare/$sha...main" --jq .status
if ($compare -notin "ahead", "identical") { throw "The commit of run $RunId, $sha, isn't in main ($compare)" }
$source = (Invoke-Gh "repos/$Repository/contents/Src/Core/App.ahk?ref=$sha" -H "Accept: application/vnd.github.raw") -join "`n"
if ($source -notmatch "static Version\s*:=\s*`"$([regex]::Escape($Version))`"") { throw "The commit of run $RunId doesn't have version $Version" }

# the artifact, as GitHub stored it
$artifact = (Invoke-Gh "repos/$Repository/actions/runs/$RunId/artifacts" | ConvertFrom-Json).artifacts | Where-Object name -eq "ALTRun_v$Version" |
    Sort-Object created_at | Select-Object -Last 1
if (-not $artifact -or $artifact.expired) { throw "Run $RunId has no package ALTRun_v$Version (any more)" }
New-Item -ItemType Directory build -Force | Out-Null
$download = "build/artifact.zip"
Invoke-WebRequest -Uri $artifact.archive_download_url -Headers $auth -OutFile $download
$actual = "sha256:" + (Get-FileHash $download -Algorithm SHA256).Hash.ToLower()
if ($actual -ne $artifact.digest) { throw "The downloaded artifact is $actual, GitHub has $($artifact.digest)" }
Expand-Archive $download build/artifact
$zip = "build/ALTRun_v$Version.zip"
Copy-Item "build/artifact/ALTRun_v$Version.zip" $zip
Expand-Archive $zip build/ALTRun

# the same file that run scanned
$exe = (Get-FileHash build/ALTRun/ALTRun.exe -Algorithm SHA256).Hash.ToLower()
$job = (Invoke-Gh "repos/$Repository/actions/runs/$RunId/jobs" | ConvertFrom-Json).jobs | Where-Object name -eq "build"
$log = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repository/actions/jobs/$($job.id)/logs" -Headers $auth   # gh api refuses a log's color codes
if ($log -notmatch 'Uploading ALTRun\.exe \(\d+ bytes, SHA256 ([0-9a-f]{64})\) to VirusTotal') { throw "Run $RunId didn't scan its ALTRun.exe on VirusTotal" }
if ($Matches[1] -ne $exe) { throw "ALTRun.exe in the package is $exe, run $RunId scanned $($Matches[1])" }
Write-Host "Run $RunId, commit $sha`: ALTRun.exe $exe, as scanned then"

# is this version out already?
$withdrawn = $false
$release = (Invoke-Gh "repos/$Repository/releases?per_page=100" | ConvertFrom-Json) | Where-Object tag_name -eq $Version
if ($release) {
    $zipSha = "sha256:" + (Get-FileHash $zip -Algorithm SHA256).Hash.ToLower()
    $published = ($release.assets | Where-Object name -eq "ALTRun_v$Version.zip").digest
    if (-not $release.prerelease) { throw "Release $Version already exists - bump App.Version first" }
    if ($published -ne $zipSha) { throw "Release $Version was withdrawn with another zip ($published; the one of run $RunId is $zipSha): use the run that published it" }
    $withdrawn = $true
    Write-Host "Release $Version was withdrawn (a pre-release) and has the same zip: publishing makes it the latest release again"
}
if ($env:GITHUB_OUTPUT) { "sha=$sha", "withdrawn=$($withdrawn.ToString().ToLower())" | Add-Content $env:GITHUB_OUTPUT -Encoding UTF8 }
