# The package's CHANGELOG.md: the unreleased part, the test builds and the last two releases, with a link to the whole file. Whole, it is
# about a tenth of the download and grows with every version; the program doesn't read it.
#   packaging\Shorten-Changelog.ps1 -Path CHANGELOG.md -Out build\ALTRun\CHANGELOG.md
param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Out, [int]$Releases = 2)
$ErrorActionPreference = "Stop"
$text = [IO.File]::ReadAllText((Resolve-Path $Path).Path)
$eol = if ($text.Contains("`r`n")) { "`r`n" } else { "`n" }
$lines = $text -split "`r?`n"

$links = [Array]::FindIndex($lines, [Predicate[string]]{ param($line) $line -match '^\[[^\]]+\]: https://' })   # "[version]: URL", at the end
$found = 0; $end = -1
for ($i = 0; $i -lt $links; $i++) {
    if ($lines[$i] -match '^## \[\d{4}\.\d{2}\.\d{2}(\.\d+)?\]') {
        $release = $lines[$i] -match '^## \[\d{4}\.\d{2}\.\d{2}\]'                     # three parts: a release; a fourth: a test build
        if ($found -eq $Releases) { $end = $i; break }                                  # the section after the last release kept
        if ($release) { $found++ }
    }
}
if ($links -lt 0 -or $end -lt 0) { throw "$Path has no section after its last $Releases releases, or no links" }

$kept = $lines[0..($end - 1)]
$versions = @($kept | Where-Object { $_ -match '^## \[([^\]]+)\]' } | ForEach-Object { $Matches[1] })
$used = @($lines[$links..($lines.Count - 1)] | Where-Object { $_ -match '^\[([^\]]+)\]: ' -and $versions -contains $Matches[1] })
if ($used.Count -ne $versions.Count) { throw "$($versions.Count) sections but $($used.Count) links" }
$more = "更早的版本 / Older versions: https://github.com/zhugecaomao/ALTRun/blob/main/CHANGELOG.md"
[IO.File]::WriteAllText([IO.Path]::Combine($PWD, $Out), (($kept + $more + "" + $used) -join $eol) + $eol, [Text.UTF8Encoding]::new($false))
"$Out : $($versions.Count) of $(@($lines -match '^## \[').Count) sections, $((Get-Item $Out).Length) of $((Get-Item $Path).Length) bytes"
