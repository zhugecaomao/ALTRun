#Requires AutoHotkey v2.0
#NoTrayIcon
CoordMode("Mouse", "Screen"), SetTitleMatchMode(2), out := "C:\ScreenshotCheck", DirCreate(out), app := A_Temp "\TipApp"
try DllCall("SetThreadDpiAwarenessContext", "Ptr", -4, "Ptr")
DirCreate(app "\Data"), FileCopy(A_ScriptDir "\..\..\ALTRun.ahk", app)
for folder in ["Lib", "Src", "Resources"]
    DirCopy(A_ScriptDir "\..\..\" folder, app "\" folder)
Shot(name) => RunWait('powershell -NoProfile -Command "Add-Type -AssemblyName System.Windows.Forms,System.Drawing; $b = New-Object Drawing.Bitmap ' A_ScreenWidth ',' A_ScreenHeight '; [Drawing.Graphics]::FromImage($b).CopyFromScreen(0,0,0,0,$b.Size); $b.Save(\"' out '\' name '.png\")"', , "Hide")
for style in ["light", "dark"] {
    try FileDelete(app "\Data\ALTRun.json")
    FileAppend('{"SchemaVersion": 8, "General": {"Language": "en", "LaunchAtLogin": 0, "CheckForUpdates": 0, "ShowTips": 0, "SendToMenu": 0, "StartMenuShortcut": 0}}', app "\Data\ALTRun.json", "UTF-8-RAW")
    EnvSet("TIPDEMO", style), Run('"' A_AhkPath '" "' app '\ALTRun.ahk" -Preferences Screenshot', app, , &pid), prefs := WinWait("ALTRun Preferences", , 25), Sleep(2500), WinActivate(prefs)
    Over(hwnd) => (WinGetPos(&x, &y, &w, &h, hwnd), MouseMove(x + 40, y + h // 2, 4), Sleep(60), MouseMove(x + 44, y + h // 2 + 1, 2), Sleep(1300))
    Over(ControlGetHwnd("Border (as the outline)", prefs)), Shot(style "-1-border")
    if (style = "light")
        Over(ControlGetHwnd("Include the pointer", prefs)), Shot("native-pointer")
    for hwnd in WinGetControlsHwnd(prefs)
        if (InStr(WinGetClass(hwnd), "Edit") && ControlGetText(hwnd) = "Screenshot_{yyyyMMdd}_{HHmmss}")
            MouseMove(5, 5, 2), Sleep(400), ControlFocus(hwnd), Sleep(900), Shot(style "-2-filename")
    ProcessClose(pid), Sleep(700)
}
ExitApp()
