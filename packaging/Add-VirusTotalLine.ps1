# Adds the VirusTotal result of a release that no engine flags to its notes: one line after the English summary paragraph
# ("### Summary") and one after the Chinese one ("### 中文说明"), e.g. "VirusTotal: 0 / 69 ([report](https://www.virustotal.com/gui/file/<sha256>))".
# Run by .github/workflows/release.yml after packaging/Scan-VirusTotal.ps1, on build/notes.md (the release notes) and, when
# publishing, on CHANGELOG.md (only the section of -Version). A release published with allow_detections gets no line.
#
#   ./packaging/Add-VirusTotalLine.ps1 -Path build/notes.md -Engines 69 -Report https://www.virustotal.com/gui/file/<sha256>
#   ./packaging/Add-VirusTotalLine.ps1 -Path CHANGELOG.md -Version 2026.11.30 -Engines 69 -Report ...
#
# Nothing changes when the section already has a "VirusTotal:" line (a run done again). Without either heading the line goes at the
# end, before "**Full Changelog**". Line endings are kept (CR LF in a Windows checkout, LF in the repository).
param(
    [Parameter(Mandatory)] [string] $Path,
    [Parameter(Mandatory)] [int] $Engines,
    [Parameter(Mandatory)] [string] $Report,
    [string] $Version = ""
)
$ErrorActionPreference = "Stop"

$text = [IO.File]::ReadAllText((Resolve-Path $Path))
$newline = if ($text.Contains("`r`n")) { "`r`n" } else { "`n" }
$lines = [Collections.Generic.List[string]]::new([string[]]($text -split "\r?\n"))

$start = 0
$end = $lines.Count
if ($Version) {
    $start = -1
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match "^## \[$([regex]::Escape($Version))\]") { $start = $i + 1; break }
    }
    if ($start -lt 0) { throw "$Path has no section for $Version" }
    for ($i = $start; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match '^## ') { $end = $i; break }
    }
}
for ($i = $start; $i -lt $end; $i++) {
    if ($lines[$i].StartsWith("VirusTotal: ")) { Write-Host "$Path already has the VirusTotal line"; exit 0 }
}

# Where each line goes: after the paragraph that follows the heading (at its first empty line, or the end of the section)
function Get-AfterParagraph([string] $heading) {
    for ($i = $start; $i -lt $end; $i++) {
        if ($lines[$i].Trim() -ne $heading) { continue }
        $j = $i + 1
        while ($j -lt $end -and $lines[$j].Trim() -eq "") { $j++ }
        while ($j -lt $end -and $lines[$j].Trim() -ne "") { $j++ }
        return $j
    }
    return -1
}
$inserts = @()
$english = Get-AfterParagraph "### Summary"
$chinese = Get-AfterParagraph "### 中文说明"
if ($english -ge 0) { $inserts += [pscustomobject]@{ At = $english; Line = "VirusTotal: 0 / $Engines ([report]($Report))" } }
if ($chinese -ge 0) { $inserts += [pscustomobject]@{ At = $chinese; Line = "VirusTotal: 0 / $Engines ([报告]($Report))" } }
if (-not $inserts) {
    $at = $end
    for ($i = $start; $i -lt $end; $i++) {
        if ($lines[$i].StartsWith("**Full Changelog**")) { $at = $i; break }
    }
    $inserts += [pscustomobject]@{ At = $at; Line = "VirusTotal: 0 / $Engines ([report]($Report))" }
}
foreach ($insert in $inserts | Sort-Object At -Descending) {     # from the bottom up, so the earlier positions stay right
    $lines.InsertRange($insert.At, [string[]]@("", $insert.Line))
}
[IO.File]::WriteAllText((Resolve-Path $Path), ($lines -join $newline), [Text.UTF8Encoding]::new($false))
Write-Host "Added to ${Path}: $(($inserts | ForEach-Object Line) -join ' / ')"
