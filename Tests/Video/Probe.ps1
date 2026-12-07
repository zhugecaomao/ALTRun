# Probe.ps1 - what the Windows runner offers for recording the promo video (temporary, removed before merging)
param([Parameter(Mandatory)][string]$Ahk)
$ErrorActionPreference = 'Continue'
$out = New-Item -ItemType Directory video-probe -Force
function Section($name) { Write-Host "`n===== $name" }

Section "System"
Get-CimInstance Win32_OperatingSystem | Select-Object Caption, Version, OSLanguage, MUILanguages | Format-List | Out-String | Write-Host
Write-Host "UI culture: $((Get-UICulture).Name), culture: $((Get-Culture).Name)"
Get-CimInstance Win32_Processor | Select-Object Name, NumberOfLogicalProcessors | Format-List | Out-String | Write-Host
Get-CimInstance Win32_VideoController | Select-Object Name, CurrentHorizontalResolution, CurrentVerticalResolution | Format-List | Out-String | Write-Host

Section "ffmpeg"
$ff = Get-Command ffmpeg -ErrorAction SilentlyContinue
Write-Host "ffmpeg on PATH: $($ff.Source)"
$zip = "$env:RUNNER_TEMP\ffmpeg.zip"
foreach ($url in 'https://github.com/GyanD/codexffmpeg/releases/download/7.1.1/ffmpeg-7.1.1-essentials_build.zip',
                 'https://github.com/GyanD/codexffmpeg/releases/download/7.1/ffmpeg-7.1-essentials_build.zip') {
    try {
        Invoke-WebRequest $url -OutFile $zip -ErrorAction Stop
        Write-Host "downloaded $url"
        Write-Host "SHA256 $((Get-FileHash $zip -Algorithm SHA256).Hash)"
        Expand-Archive $zip "$env:RUNNER_TEMP\ffmpeg" -Force
        $ffmpeg = (Get-ChildItem "$env:RUNNER_TEMP\ffmpeg" -Recurse -Filter ffmpeg.exe | Select-Object -First 1).FullName
        break
    } catch { Write-Host "failed $url : $($_.Exception.Message)" }
}
if (-not $ffmpeg -and $ff) { $ffmpeg = $ff.Source }
Write-Host "using $ffmpeg"
& $ffmpeg -hide_banner -version | Select-Object -First 1 | Write-Host

Section "Display"
pwsh -NoProfile -File Tests/Screenshots/SetDisplay.ps1 -Ahk $Ahk -Scale 150

Section "Windows on the desktop"
$list = "$env:TEMP\probe-windows.ahk"
Set-Content $list @'
#NoTrayIcon
for w in WinGetList()
    if DllCall("IsWindowVisible", "Ptr", w)
        FileAppend("[" WinGetClass(w) "] " WinGetTitle(w) " (" WinGetProcessName(w) ")`n", "*", "UTF-8")
'@ -Encoding utf8
& $Ahk /ErrorStdOut $list | Write-Host

Section "Recording (gdigrab 30 fps, 10 s, a busy Notepad)"
$busy = "$env:TEMP\probe-busy.ahk"
Set-Content $busy @'
#NoTrayIcon
Run("notepad.exe")
WinWaitActive("ahk_class Notepad", , 10)
Loop 60 {
    SendText("ALTRun 推广视频 " A_Index "`n")
    Sleep(150)
}
'@ -Encoding utf8
foreach ($case in @(
    @{ Name = 'gdigrab-ultrafast'; Args = @('-f', 'gdigrab', '-framerate', '30', '-draw_mouse', '0', '-i', 'desktop', '-t', '10', '-c:v', 'libx264', '-preset', 'ultrafast', '-crf', '18', '-pix_fmt', 'yuv420p') },
    @{ Name = 'ddagrab'; Args = @('-f', 'lavfi', '-i', 'ddagrab=framerate=30:draw_mouse=0,hwdownload,format=bgra', '-t', '10', '-c:v', 'libx264', '-preset', 'ultrafast', '-crf', '18', '-pix_fmt', 'yuv420p') })) {
    $p = Start-Process $Ahk -ArgumentList $busy -PassThru
    $file = "$out\$($case.Name).mp4"
    $sw = [Diagnostics.Stopwatch]::StartNew()
    & $ffmpeg -hide_banner -y @($case.Args) $file 2>&1 | Select-Object -Last 6 | ForEach-Object { Write-Host "  $_" }
    Write-Host "$($case.Name): $([int]$sw.ElapsedMilliseconds) ms, $(if (Test-Path $file) { (Get-Item $file).Length } else { 'no file' }) bytes"
    Stop-Process -Id $p.Id -ErrorAction SilentlyContinue
    Get-Process notepad -ErrorAction SilentlyContinue | Stop-Process -Force
    if (Test-Path $file) { & $ffmpeg -hide_banner -loglevel error -i $file -vf "mpdecimate,setpts=N/FRAME_RATE/TB" -f null - 2>&1 | Out-Null
        $frames = & $ffmpeg -hide_banner -i $file -vf mpdecimate -f null - 2>&1 | Select-String 'frame=' | Select-Object -Last 1
        Write-Host "  distinct frames: $frames" }
}

Section "Languages and input methods"
Get-WinUserLanguageList | Format-List | Out-String | Write-Host
Write-Host "ChsIME.exe: $(Test-Path "$env:WINDIR\System32\InputMethod\CHS\ChsIME.exe")"
Get-ChildItem "$env:WINDIR\System32\InputMethod" -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "  InputMethod\$($_.Name)" }
try {
    $langs = Get-WinUserLanguageList
    $langs.Add("zh-Hans-CN")
    Set-WinUserLanguageList $langs -Force -ErrorAction Stop
    Write-Host "after adding zh-Hans-CN:"
    Get-WinUserLanguageList | Format-List | Out-String | Write-Host
} catch { Write-Host "adding zh-Hans-CN failed: $($_.Exception.Message)" }
Set-Content "$env:TEMP\probe-layouts.ahk" @'
#NoTrayIcon
n := DllCall("GetKeyboardLayoutList", "Int", 0, "Ptr", 0)
buf := Buffer(n * A_PtrSize)
DllCall("GetKeyboardLayoutList", "Int", n, "Ptr", buf)
Loop n
    FileAppend(Format("layout {:08X}`n", NumGet(buf, (A_Index - 1) * A_PtrSize, "Ptr") & 0xFFFFFFFF), "*")
'@ -Encoding utf8
& $Ahk /ErrorStdOut "$env:TEMP\probe-layouts.ahk" | Write-Host
Get-WindowsCapability -Online -Name "Language.Basic~~~zh-CN*" -ErrorAction SilentlyContinue | Format-List Name, State | Out-String | Write-Host

Section "Network"
foreach ($url in 'https://api.mymemory.translated.net/get?q=meeting%20at%203%20pm&langpair=en|zh-CN', 'https://api.frankfurter.dev/v2/rates?base=EUR', 'https://zhugecaomao.github.io/ALTRun/') {
    try { $r = Invoke-WebRequest $url -TimeoutSec 20 -ErrorAction Stop; Write-Host "OK $($r.StatusCode) $url : $($r.Content.Substring(0, [Math]::Min(160, $r.Content.Length)))" }
    catch { Write-Host "FAIL $url : $($_.Exception.Message)" }
}
Write-Host "ping 10.0.0.1:"; ping -n 2 10.0.0.1 | Write-Host
Write-Host "ping 1.1.1.1:"; ping -n 2 1.1.1.1 | Write-Host

Section "Programs"
foreach ($name in 'code', '7z', 'msedge', 'chrome', 'firefox', 'typora', 'wt', 'pwsh', 'excel', 'soffice') {
    $c = Get-Command $name -ErrorAction SilentlyContinue
    Write-Host "$name : $($c.Source)"
}
foreach ($path in "$env:ProgramFiles\7-Zip\7zFM.exe", "$env:ProgramFiles\Microsoft VS Code\Code.exe", "$env:LOCALAPPDATA\Programs\Microsoft VS Code\Code.exe",
                  "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
                  "$env:LOCALAPPDATA\Microsoft\WindowsApps\wt.exe", "$env:ProgramFiles\LibreOffice\program\soffice.exe") {
    Write-Host "$(Test-Path $path) $path"
}
Get-AppxPackage *WindowsTerminal* | Select-Object Name, Version | Format-List | Out-String | Write-Host
Write-Host "Default browser (http): $((Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\Shell\Associations\UrlAssociations\http\UserChoice' -ErrorAction SilentlyContinue).ProgId)"

Section "Edge first start"
$edge = "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
if (Test-Path $edge) {
    Start-Process $edge -ArgumentList '--no-first-run', '--no-default-browser-check', 'https://zhugecaomao.github.io/ALTRun/'
    Start-Sleep -Seconds 12
    & $ffmpeg -hide_banner -loglevel error -y -f gdigrab -i desktop -frames:v 1 "$out\edge.png"
    & $Ahk /ErrorStdOut $list | Write-Host
    Get-Process msedge -ErrorAction SilentlyContinue | Stop-Process -Force
}
Section "Notepad + cmd look"
Start-Process notepad.exe; Start-Process cmd.exe -ArgumentList '/k', 'ping -n 3 127.0.0.1'
Start-Sleep -Seconds 5
& $ffmpeg -hide_banner -loglevel error -y -f gdigrab -i desktop -frames:v 1 "$out\desktop.png"
& $Ahk /ErrorStdOut $list | Write-Host
