#Requires AutoHotkey v2.0
#NoTrayIcon
; temporary: drags over a text on the screen, with each version of the script
CoordMode("Mouse", "Screen"), SendMode("Event"), SetMouseDelay(15)
try DllCall("SetThreadDpiAwarenessContext", "Ptr", -4, "Ptr")
OnError((e, *) => (FileAppend("ERROR " e.Message " line " e.Line "`n", "*"), ExitApp(3)))
EnvSet("ALTRUN_OCR_ENGINE", "windows")
g := Gui("-DPIScale +AlwaysOnTop", "Known"), g.BackColor := "White", g.SetFont("s30", "Arial"), g.AddText("x30 y30 w640", "Hello ALTRun 2026"), g.AddText("x30 y110 w640", "Second line")
g.Show("x120 y120 w700 h200"), Sleep(800), WinGetClientPos(&x, &y, &w, &h, g.Hwnd)
for name in ["OCR-old.ahk", "..\docs\scripts\OCR.ahk", "OCR-old.ahk", "..\docs\scripts\OCR.ahk", "OCR-old.ahk", "..\docs\scripts\OCR.ahk"] {
    A_Clipboard := "", Run(A_ComSpec ' /c ""' A_AhkPath '" /ErrorStdOut "' A_ScriptDir "\" name '" > "' A_Temp '\probe.txt" 2>&1"', , "Hide", &pid)
    if !WinWait("ALTRun OCR Region", , 10)
        FileAppend("no overlay`n", "*")
    Sleep(300), MouseMove(x + 5, y + 5, 3), Click("Down"), MouseMove(x + w // 2, y + h // 2, 5), MouseMove(x + w - 8, y + h - 8, 5), Sleep(100), began := A_TickCount, Click("Up")
    gone := !ProcessWaitClose(pid, 12)
    FileAppend(name ": " (A_TickCount - began) " ms after letting go, " (gone ? "" : "still running, ") StrReplace(StrReplace(A_Clipboard, "`r", "\r"), "`n", "\n") " [" Trim(FileRead(A_Temp "\probe.txt"), "`r`n ") "]`n", "*", "UTF-8")
}
left := 0
Loop Files, A_Temp "\altrun-ocr-*"
    left++
FileAppend("temporary files left: " left "`n", "*"), ExitApp()
