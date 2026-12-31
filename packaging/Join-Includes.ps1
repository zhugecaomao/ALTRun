# Writes a script and the files it includes ("#Include Name.ahk" or, in Lib, "#Include %A_LineFile%\..\Name.ahk") as one file: a script inside ALTRun.exe can't include
# files. ALTRun.ahk adds the result to the exe as the resource SCREENSHOT (;@Ahk2Exe-AddResource), so this runs before Ahk2Exe.
# Comments and empty lines are left out, as Ahk2Exe does with ALTRun.ahk itself:
#   packaging\Join-Includes.ps1 Src\Extensions\Screenshot\Screenshot.ahk build\Screenshot.ahk
param([Parameter(Mandatory)][string]$Script, [Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = "Stop"
$included = @{}

function Read-Joined([string]$file) {
    $included[(Split-Path $file -Leaf)] = $true
    foreach ($line in Get-Content $file -Encoding utf8) {
        if ($line -match '^\s*#Include\s+(?:%A_LineFile%\\\.\.\\)?([^\s%]+\.ahk)\s*(?:\s;.*)?$') {
            $next = Join-Path (Split-Path $file) $Matches[1]
            if (-not $included.ContainsKey((Split-Path $next -Leaf))) { Read-Joined (Resolve-Path $next).Path }
        } elseif ($line -match '^\s*#Include') { throw "${file}: can't join '$line'" }
        elseif ($line -match '^\s*(/\*|\([^)]*$)') { throw "${file}: comment blocks and continuation sections aren't handled: '$line'" }
        elseif ($code = $line -replace '(^|\s+);.*$') { if ($code.Trim()) { $code.TrimEnd() } }   # " ;" starts a comment inside quotes too
    }
}

$lines = @(Read-Joined (Resolve-Path $Script).Path)
New-Item -ItemType Directory (Split-Path $Out) -Force | Out-Null
[IO.File]::WriteAllText([IO.Path]::Combine($PWD, $Out), ($lines -join "`n") + "`n", [Text.UTF8Encoding]::new($true))
"$Out : $($included.Count) files, $($lines.Count) lines"
