# RunAhk.ps1 - runs an AutoHotkey script in CI with a time limit (tests.yml, release.yml, RunShots.ps1)
#
# A script that hangs, most often on a dialog nobody can close (an error AutoHotkey shows in a window instead of printing it,
# such as one thrown while a class is set up), would keep the job waiting until GitHub stops it after 6 hours. After
# -TimeoutSeconds this prints the class, title and text of the script's windows (the dialog says what went wrong), the unit test
# that was running (RunTests.ahk puts its name in the title of its main window) and what its thread was doing (the call stack, with
# the debugger of the Windows SDK, on GitHub's runners), stops the script and exits with 124. Otherwise it exits with the
# script's exit code. The script's output goes to -Out / -Err.
#
#   & Tests/Tools/RunAhk.ps1 -Ahk tools/ahk/AutoHotkey64.exe -Arguments '/ErrorStdOut', 'Tests\RunTests.ahk' -Out test.log -Err test.err -TimeoutSeconds 600
#   $code = $LASTEXITCODE
# -NoAnnotation: no error annotation on timeout (tests.yml checks the time limit itself, on purpose)
param(
    [Parameter(Mandatory)][string]$Ahk,
    [Parameter(Mandatory)][string[]]$Arguments,
    [string]$Out = 'ahk.log',
    [string]$Err = 'ahk.err',
    [int]$TimeoutSeconds = 300,
    [switch]$NoAnnotation
)

$proc = Start-Process $Ahk -ArgumentList $Arguments -PassThru -NoNewWindow -RedirectStandardOutput $Out -RedirectStandardError $Err
$null = $proc.Handle                                                    # keep the handle: without it ExitCode can be empty once the process has ended
if ($proc.WaitForExit($TimeoutSeconds * 1000)) {
    $proc.WaitForExit()                                                 # the redirected output is complete after this
    exit $proc.ExitCode
}

Write-Host "$(if ($NoAnnotation) { '' } else { '::error::' })$($Arguments -join ' ') didn't finish in $TimeoutSeconds s. Its windows:"
# A second AutoHotkey reads the windows of the hung one; the script comes from standard input ("*")
$dump = "for w in WinGetList('ahk_pid $($proc.Id)')`n    FileAppend('[' WinGetClass(w) '] ' WinGetTitle(w) '``n' WinGetText(w) '``n', '*')"
$dump | & $Ahk /ErrorStdOut * | ForEach-Object { Write-Host $_ }
"DetectHiddenWindows(true)`nFileAppend('Main window: ' WinGetTitle('ahk_class AutoHotkey ahk_pid $($proc.Id)') '``n', '*')" | & $Ahk /ErrorStdOut * | ForEach-Object { Write-Host $_ }

# Busy or waiting: the CPU time it used in 2 s; then the stack of its main thread (-pv: only looks, nothing is stopped or changed)
$before = $proc.TotalProcessorTime; Start-Sleep 2; $proc.Refresh()
Write-Host "CPU: $([int]($proc.TotalProcessorTime - $before).TotalMilliseconds) ms in the last 2 s"
$cdb = "${env:ProgramFiles(x86)}\Windows Kits\10\Debuggers\x64\cdb.exe"
if (Test-Path $cdb) {
    $stack = Join-Path ([IO.Path]::GetTempPath()) 'hung-stack.txt'
    $debugger = Start-Process $cdb -PassThru -NoNewWindow -RedirectStandardOutput $stack -ArgumentList '-pv', '-p', $proc.Id,
        '-y', "srv*$([IO.Path]::GetTempPath())symbols*https://msdl.microsoft.com/download/symbols", '-c', '"~0kn 60;q"'
    $null = $debugger.Handle
    if (-not $debugger.WaitForExit(60000)) { Stop-Process -Id $debugger.Id -Force -ErrorAction SilentlyContinue; Write-Host 'No whole stack: the debugger took too long' }
    Get-Content $stack | Where-Object { $_ -match '^\s*[0-9a-f]{2} [0-9a-f`]+ ' } | ForEach-Object { Write-Host $_ }
}
Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
exit 124
