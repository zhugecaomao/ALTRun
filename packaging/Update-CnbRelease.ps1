# Puts a release's zip on the CNB mirror (cnb.cool), where people in mainland China download it faster than from GitHub; ALTRun's
# update downloads from there first and checks the SHA256 GitHub gives (Src/Extensions/UpdateChecker.ahk, MirrorUrl). Runs in the
# Release workflow after the GitHub release (or test-latest) is made, and each night in "Sync to CNB" (.github/workflows/cnb.yml),
# which puts back whatever a failed run left out:
#   $env:CNB_TOKEN = ...; pwsh packaging/Update-CnbRelease.ps1 -Tag 2026.12.09 -Zip ALTRun_v2026.12.09.zip -Notes notes.md -Title "ALTRun - v2026.12.09" -Sha <commit> -Latest
#
# CNB_TOKEN: a CNB access token for the repository with repo-code and repo-release set to read-write (Basic auth "cnb:<token>" for
# git, Bearer for the API). The tag is pushed to the commit first (a CNB release needs its tag in the repository); the release is
# made once and edited after that, like test-latest on GitHub. Running it again with the same zip changes nothing but the title and notes.
# Next to the zip goes release.json ({tag, version, zip, sha256}): when GitHub can't be reached, ALTRun reads it instead of GitHub's
# release (releases/latest/download/release.json, or test-latest's; UpdateChecker.ParseMirror). It is not signed: CNB is trusted as GitHub is.
# Ends by downloading the zip and release.json as ALTRun does, without an account, and comparing them.
param(
    [Parameter(Mandatory)][string]$Tag,
    [Parameter(Mandatory)][string]$Zip,
    [Parameter(Mandatory)][string]$Notes,
    [Parameter(Mandatory)][string]$Title,
    [Parameter(Mandatory)][string]$Sha,
    [switch]$Prerelease,
    [switch]$Latest,
    [string]$Repository = $(if ($env:CNB_REPO) { $env:CNB_REPO } else { 'altrun.ahk/ALTRun' })
)
$ErrorActionPreference = 'Stop'
if (-not $env:CNB_TOKEN) { throw "CNB_TOKEN is not set" }
$api = "https://api.cnb.cool/$Repository"
$headers = @{ Authorization = "Bearer $env:CNB_TOKEN"; Accept = 'application/vnd.cnb.api+json' }
$zipName = Split-Path $Zip -Leaf
$zipSha = (Get-FileHash $Zip -Algorithm SHA256).Hash.ToLower()
if ($zipName -notmatch '^ALTRun_v(\d+(\.\d+)*)\.zip$') { throw "$zipName is not named ALTRun_v<version>.zip" }
$info = [ordered]@{ tag = $Tag; version = $Matches[1]; zip = $zipName; sha256 = $zipSha } | ConvertTo-Json -Compress
$infoName = 'release.json'
$infoFile = Join-Path ([IO.Path]::GetTempPath()) "cnb-$infoName"
[IO.File]::WriteAllText($infoFile, $info, [Text.UTF8Encoding]::new($false))
$infoSha = (Get-FileHash $infoFile -Algorithm SHA256).Hash.ToLower()

# Connections to CNB from GitHub's machines may drop now and then: a few tries for each call
function Invoke-Retry([scriptblock]$Action, [string]$What) {
    for ($attempt = 1; ; $attempt++) {
        try { return & $Action } catch {
            $status = $_.Exception.Response.StatusCode.value__
            if ($attempt -ge 3 -or ($status -ge 400 -and $status -lt 500)) { throw "$What failed: $($_.Exception.Message) $($_.ErrorDetails.Message)" }
            Write-Host "$What failed ($($_.Exception.Message)), retrying in $($attempt * 10) s"
            Start-Sleep -Seconds ($attempt * 10)
        }
    }
}
function Invoke-Cnb([string]$Method, [string]$Path, $Body) {
    $params = @{ Method = $Method; Uri = "$api/$Path"; Headers = $headers }
    if ($null -ne $Body) { $params.Body = ($Body | ConvertTo-Json -Compress); $params.ContentType = 'application/json; charset=utf-8' }
    Invoke-Retry { Invoke-RestMethod @params } "$Method /$Path"
}
function Get-CnbRelease {
    try { Invoke-RestMethod -Uri "$api/-/releases/tags/$Tag" -Headers $headers }
    catch { if ($_.Exception.Response.StatusCode.value__ -eq 404) { $null } else { throw } }
}

# 1. the tag on the commit. git sends the token with every request: CNB answers "Repository Not Found" instead of asking for it
#    (a public repository), so git would never send it otherwise. A shallow checkout lacks the history CNB may not have yet
if ((git rev-parse --is-shallow-repository) -eq 'true') { git fetch --quiet --unshallow origin; if ($LASTEXITCODE) { throw "git fetch --unshallow failed" } }
$basic = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("cnb:$env:CNB_TOKEN"))
Write-Host "::add-mask::$basic"
Invoke-Retry {
    git -c "http.https://cnb.cool/.extraHeader=Authorization: Basic $basic" push --force "https://cnb.cool/$Repository.git" "${Sha}:refs/tags/$Tag" 2>&1 | Write-Host
    if ($LASTEXITCODE) { throw "git push exit code $LASTEXITCODE" }
} "Pushing the tag $Tag"

# 2. the release: made once, then edited (an edit can't move the tag; the push above did)
$fields = @{ name = $Title; body = (Get-Content $Notes -Raw -Encoding UTF8); prerelease = [bool]$Prerelease; make_latest = $(if ($Latest) { 'true' } else { 'false' }) }
$release = Get-CnbRelease
if (-not $release) {
    Write-Host "Creating the CNB release $Tag"
    $release = Invoke-Cnb POST '-/releases' ($fields + @{ tag_name = $Tag; target_commitish = $Sha; draft = $false })
} else {
    # what CNB counted so far, before anything is replaced: to see whether download_count is there and ever more than 0
    foreach ($asset in @($release.assets | Where-Object { $_ })) {
        $count = $asset.PSObject.Properties['download_count']
        Write-Host "CNB download_count of $($asset.name): $(if ($count) { ConvertTo-Json $count.Value -Compress } else { 'no such field' })"
    }
    Write-Host "Editing the CNB release $Tag"
    Invoke-Cnb PATCH "-/releases/$($release.id)" $fields | Out-Null
}

# 3. the zip and release.json, unless the same file is there already: ask for an upload address, put the file there, confirm
foreach ($file in @(@{ Path = $Zip; Name = $zipName; Sha = $zipSha }, @{ Path = $infoFile; Name = $infoName; Sha = $infoSha })) {
    $same = @($release.assets | Where-Object { $_.name -eq $file.Name -and $_.hash_value -eq $file.Sha })
    if ($same.Count) { Write-Host "$($file.Name) is already there"; continue }
    $size = (Get-Item $file.Path).Length
    Invoke-Retry {
        $upload = Invoke-RestMethod -Method Post -Uri "$api/-/releases/$($release.id)/asset-upload-url" -Headers $headers -ContentType 'application/json' `
                  -Body (@{ asset_name = $file.Name; size = $size; overwrite = $true } | ConvertTo-Json -Compress)
        Invoke-WebRequest -Method Put -Uri $upload.upload_url -InFile $file.Path -ContentType 'application/octet-stream' | Out-Null
        Invoke-RestMethod -Method Post -Uri $upload.verify_url -Headers $headers | Out-Null
    } "Uploading $($file.Name)" | Out-Null
    Write-Host "Uploaded $($file.Name) ($size bytes)"
}

# 4. other files (the previous test build's zip) go
$release = Get-CnbRelease
foreach ($asset in @($release.assets | Where-Object { $_ -and $_.name -ne $zipName -and $_.name -ne $infoName })) {
    Write-Host "Deleting $($asset.name)"
    Invoke-Cnb DELETE "-/releases/$($release.id)/assets/$($asset.id)" | Out-Null
}

# 5. what ALTRun will get: CNB's SHA256 of the zip, then the zip itself without an account (the API needs one, the download link doesn't)
$asset = @($release.assets | Where-Object { $_.name -eq $zipName })[0]
if (-not $asset -or $asset.hash_value -ne $zipSha) { throw "CNB has no $zipName with SHA256 $zipSha (it has: $($asset.hash_value))" }
$url = "https://cnb.cool/$Repository/-/releases/download/$Tag/$zipName"
$check = Join-Path ([IO.Path]::GetTempPath()) "cnb-$zipName"
Invoke-Retry { Invoke-WebRequest -Uri $url -OutFile $check } "Downloading $url" | Out-Null
$got = (Get-FileHash $check -Algorithm SHA256).Hash.ToLower()
Remove-Item $check
if ($got -ne $zipSha) { throw "The zip downloaded from $url has SHA256 $got, expected $zipSha" }
Write-Host "OK: $url (SHA256 $zipSha)"
# release.json at the address ALTRun reads: releases/latest/... for the latest release, the tag for test-latest
$infoUrl = if ($Latest) { "https://cnb.cool/$Repository/-/releases/latest/download/$infoName" } else { "https://cnb.cool/$Repository/-/releases/download/$Tag/$infoName" }
Invoke-Retry { Invoke-WebRequest -Uri $infoUrl -OutFile $check } "Downloading $infoUrl" | Out-Null   # served as a file: read it as one
$read = Get-Content $check -Raw -Encoding UTF8 | ConvertFrom-Json
Remove-Item $check
if ($read.tag -ne $Tag -or $read.zip -ne $zipName -or $read.sha256 -ne $zipSha) { throw "$infoUrl says $($read | ConvertTo-Json -Compress), expected $info" }
Remove-Item $infoFile
Write-Host "OK: $infoUrl"
