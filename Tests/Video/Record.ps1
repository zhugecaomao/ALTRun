# Record.ps1 - records the promo video's chapters on a Windows desktop (video.yml)
#
# Runs RecordVideo.ahk, which plays each chapter on the desktop, and records the screen with ffmpeg (gdigrab) whenever the script asks:
# the script writes ctl\start (the clip's name, a tab, 1 to draw the mouse pointer) and waits for ctl\started; ctl\stop ends the clip
# (q on ffmpeg's standard input, so the file is complete) and ctl\stopped answers. ffmpeg runs from here and not from the script: started
# by AutoHotkey, a console program opens a Windows Terminal window on the runner (the default terminal), which would be in the video.
# Clips go to -OutDir as <name>.mkv (a file that is complete up to where it stops, even if ffmpeg is killed), next to the script's <name>.json.
#
#   pwsh Tests/Video/Record.ps1 -Ahk tools/ahk/AutoHotkey64.exe -Ffmpeg <ffmpeg.exe> -OutDir video-raw [-Chapters 01,02] [-TimeoutMinutes 40]
param(
    [Parameter(Mandatory)][string]$Ahk,
    [Parameter(Mandatory)][string]$Ffmpeg,
    [Parameter(Mandatory)][string]$OutDir,
    [string[]]$Chapters = @(),
    [string]$Wallpaper = '',
    [int]$TimeoutMinutes = 40
)

$OutDir = (New-Item -ItemType Directory $OutDir -Force).FullName
$ctl = Join-Path $env:TEMP 'ALTRunVideo-ctl'
Remove-Item $ctl -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory $ctl -Force | Out-Null
$env:ALTRUN_VIDEO_CTL = $ctl

$arguments = @('/ErrorStdOut', 'Tests\Video\RecordVideo.ahk', $OutDir, $Wallpaper) + $Chapters
$runner = Start-Process $Ahk -ArgumentList $arguments -PassThru -NoNewWindow -RedirectStandardOutput "$OutDir\record.log" -RedirectStandardError "$OutDir\record.err"
$null = $runner.Handle
$deadline = (Get-Date).AddMinutes($TimeoutMinutes)
$lastShown = -1
$ff = $null
$logPos = 0

# The script's log as it grows, so the job log shows how far it got even if the runner is lost
function Show-NewLog {
    try {
        $fs = [IO.File]::Open("$OutDir\record.log", 'Open', 'Read', 'ReadWrite')
        [void]$fs.Seek($script:logPos, 'Begin')
        $reader = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)
        $text = $reader.ReadToEnd()
        $script:logPos = $fs.Position
        $reader.Close()
        if ($text) { Write-Host -NoNewline $text }
    } catch { }
}

function Stop-Clip {
    if (-not $script:ff) { return }
    try { $script:ff.StandardInput.Write('q'); $script:ff.StandardInput.Flush() } catch { }
    if (-not $script:ff.WaitForExit(20000)) { Write-Host "ffmpeg didn't stop, killed"; $script:ff.Kill() }
    $err = $script:ff.StandardError.ReadToEnd()
    if ($err.Trim()) { Write-Host "ffmpeg: $($err.Trim())" }
    $script:ff = $null
}

while (-not $runner.HasExited) {
    if ((Get-Date) -gt $deadline) { Write-Host "::error::RecordVideo.ahk didn't finish in $TimeoutMinutes minutes"; Stop-Clip; $runner.Kill(); break }
    if (Test-Path "$ctl\start") {
        $fields = (Get-Content "$ctl\start" -Raw).Trim() -split "`t"
        Remove-Item "$ctl\start"
        Stop-Clip
        $name = $fields[0]; $mouse = if ($fields.Count -gt 1) { $fields[1] } else { '0' }
        $info = New-Object Diagnostics.ProcessStartInfo $Ffmpeg
        # 30 fps; ultrafast so the encoder keeps up on the runner's 4 cores (the screen changes little, the files stay small)
        $info.Arguments = "-hide_banner -loglevel error -y -f gdigrab -framerate 30 -draw_mouse $mouse -i desktop -c:v libx264 -preset ultrafast -crf 14 -pix_fmt yuv444p `"$OutDir\$name.mkv`""
        $info.UseShellExecute = $false; $info.CreateNoWindow = $true
        $info.RedirectStandardInput = $true; $info.RedirectStandardError = $true
        $script:ff = [Diagnostics.Process]::Start($info)
        # "started" once frames are being written (the file has its header): ffmpeg sometimes took over 1.5 s to start, and the clip
        # began after the script's sync flash
        $wait = [Diagnostics.Stopwatch]::StartNew()
        while ($wait.ElapsedMilliseconds -lt 15000 -and -not ((Test-Path "$OutDir\$name.mkv") -and (Get-Item "$OutDir\$name.mkv").Length -gt 0)) { Start-Sleep -Milliseconds 100 }
        Write-Host "recording $name (mouse $mouse), frames after $($wait.ElapsedMilliseconds) ms"
        Set-Content "$ctl\started" $name
    }
    if (Test-Path "$ctl\stop") {
        Remove-Item "$ctl\stop"
        Stop-Clip
        Write-Host "stopped"
        Set-Content "$ctl\stopped" 'ok'
    }
    if ((Get-Date).Second -ne $lastShown) { $lastShown = (Get-Date).Second; Show-NewLog }
    Start-Sleep -Milliseconds 50
}
Stop-Clip
$runner.WaitForExit()
Show-NewLog
Get-Content "$OutDir\record.err" -ErrorAction SilentlyContinue
exit $runner.ExitCode
