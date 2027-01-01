# Scans a file with VirusTotal (API v3) before it is published: uploads it, waits for the analysis and reports how many engines
# flag it. Run by .github/workflows/release.yml before the GitHub Release is created (publish = true, or virustotal = true).
#
#   ./packaging/Scan-VirusTotal.ps1 -Path build/ALTRun/ALTRun.exe [-AllowEngines "Microsoft, Gridinsoft"]
#
# The API key comes from the environment variable VT_API_KEY (the repository secret of the same name); without it the scan stops
# with an error, it is never skipped quietly. Exit code 0 = no engine reports the file as malicious (suspicious ones are only
# reported); otherwise it throws, so the release isn't created, unless every engine that flags it is named in -AllowEngines (the workflow
# input allow_detections, after checking the report: a false positive). Not finishing within -TimeoutMinutes always throws.
# Writes the result, the engines that flag the file and the report link to the job summary (GITHUB_STEP_SUMMARY), and the step
# outputs malicious, engines and report (GITHUB_OUTPUT): with malicious 0 the workflow adds "VirusTotal: 0 / <engines>" and the
# report link to the release notes and CHANGELOG.md (packaging/Add-VirusTotalLine.ps1); a release with detections gets no line.
# The public API allows 4 requests a minute: one upload, then one check every 20 s. Uploaded files are shared with VirusTotal's
# partners; the free API is for non-commercial use.
param(
    [Parameter(Mandatory)] [string] $Path,
    [string] $AllowEngines = "",
    [int] $TimeoutMinutes = 15,
    [int] $PollSeconds = 20
)
$ErrorActionPreference = "Stop"

if (-not $env:VT_API_KEY) { throw "VT_API_KEY isn't set (repository secret): the file can't be scanned, so it isn't published" }
if (-not (Test-Path $Path)) { throw "$Path doesn't exist" }
$headers = @{ "x-apikey" = $env:VT_API_KEY }
$file = Get-Item $Path
$sha256 = (Get-FileHash $file.FullName -Algorithm SHA256).Hash.ToLower()
$report = "https://www.virustotal.com/gui/file/$sha256"
Write-Host "Uploading $($file.Name) ($($file.Length) bytes, SHA256 $sha256) to VirusTotal"

function Invoke-VT([string] $method, [string] $uri, $form = $null) {
    try {
        if ($form) { return Invoke-RestMethod -Method $method -Uri $uri -Headers $headers -Form $form }
        return Invoke-RestMethod -Method $method -Uri $uri -Headers $headers
    } catch {
        $status = $_.Exception.Response.StatusCode.value__
        throw "VirusTotal $method $uri failed (HTTP $status): $($_.ErrorDetails.Message)"   # 401: wrong key, 429: quota used up
    }
}

$deadline = (Get-Date).AddMinutes($TimeoutMinutes)
while ($true) {
    try { $upload = Invoke-VT Post "https://www.virustotal.com/api/v3/files" @{ file = $file }; break } catch {
        if ("$_" -notmatch "HTTP 409" -or (Get-Date) -ge $deadline) { throw }   # 409: the same file was sent a few minutes ago (from_run)
        Write-Host "$(Get-Date -Format HH:mm:ss) VirusTotal is still busy with the same file, trying again in a minute"
        Start-Sleep -Seconds 60
    }
}
$analysis = $upload.data.id
$deadline = (Get-Date).AddMinutes($TimeoutMinutes)                          # of its own: the wait above took up to 12 minutes
$status = ""
do {
    Start-Sleep -Seconds $PollSeconds
    $result = Invoke-VT Get "https://www.virustotal.com/api/v3/analyses/$analysis"
    $status = $result.data.attributes.status
    Write-Host "$(Get-Date -Format HH:mm:ss) analysis $status"
} while ($status -ne "completed" -and (Get-Date) -lt $deadline)

$summary = @("### VirusTotal: $($file.Name)", "", "SHA256 ``$sha256``, [report]($report)", "")
if ($status -ne "completed") {
    $summary += "The analysis didn't finish in $TimeoutMinutes minutes (last status: $status)."
    $clean = $false
    $line = "VirusTotal: the analysis didn't finish in $TimeoutMinutes minutes"
} else {
    $stats = $result.data.attributes.stats
    $engines = $stats.malicious + $stats.suspicious + $stats.undetected + $stats.harmless
    $flagged = foreach ($engine in $result.data.attributes.results.PSObject.Properties) {
        if ($engine.Value.category -in "malicious", "suspicious") {
            [pscustomobject]@{ Engine = $engine.Name; Category = $engine.Value.category; Result = $engine.Value.result }
        }
    }
    $line = "malicious $($stats.malicious), suspicious $($stats.suspicious), undetected $($stats.undetected), harmless $($stats.harmless) ($engines engines)"
    $summary += "**$line**"
    if ($flagged) {
        $summary += "", "| Engine | Category | Result |", "|---|---|---|"
        $summary += $flagged | Sort-Object Category, Engine | ForEach-Object { "| $($_.Engine) | $($_.Category) | $($_.Result) |" }
    }
    $clean = $stats.malicious -eq 0
    $allowed = @($AllowEngines -split "," | ForEach-Object Trim | Where-Object { $_ })
    $named = @($flagged | Where-Object { $_.Category -eq "malicious" -and $_.Engine -in $allowed }).Count -eq $stats.malicious
}
Write-Host $line
Write-Host "Report: $report"
$flagged | Format-Table -AutoSize | Out-String | Write-Host
if ($env:GITHUB_STEP_SUMMARY) { $summary | Add-Content $env:GITHUB_STEP_SUMMARY -Encoding UTF8 }
if ($env:GITHUB_OUTPUT -and $status -eq "completed") {
    "malicious=$($stats.malicious)", "engines=$engines", "report=$report" | Add-Content $env:GITHUB_OUTPUT -Encoding UTF8
}

if (-not $clean) {
    if ($status -eq "completed" -and $named) {
        Write-Host "::warning::Not clean on VirusTotal, going on anyway: allow_detections names every engine that flags it: $report"
    } else {
        throw "Not clean on VirusTotal ($line), so the release isn't created. Check $report; if it is a false positive, run again with the names of all engines that flag it in allow_detections"
    }
}
