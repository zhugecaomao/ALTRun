#Requires AutoHotkey v2.0
; Measures the ways to build the screenshot in. Args: folder of ALTRun.exe
SetTitleMatchMode(3), dir := A_Args[1], exe := dir "\ALTRun.exe", copy := dir "\Embedded.exe", Say(t) => FileAppend("PROBE " t "`n", "*")
FileCopy(exe, copy, true)
Embed(name, bytes) => (h := DllCall("BeginUpdateResourceW", "Str", copy, "Int", 0, "Ptr"), DllCall("UpdateResourceW", "Ptr", h, "Ptr", 10, "Str", name, "UShort", 0x409, "Ptr", bytes, "UInt", bytes.Size), DllCall("EndUpdateResourceW", "Ptr", h, "Int", 0))
FileAppend("#Requires AutoHotkey v2.0`nExitApp()`n", dir "\empty.ahk", "UTF-8"), Say("embed " Embed("SHOT", FileRead(A_ScriptDir "\shot.ahk", "RAW")) " " Embed("EMPTY", FileRead(dir "\empty.ahk", "RAW")) ", exe " FileGetSize(exe) " -> " FileGetSize(copy))
Memory(pid) {                                                               ; private bytes, MB
    h := DllCall("OpenProcess", "UInt", 0x1010, "Int", 0, "UInt", pid, "Ptr"), c := Buffer(80, 0), NumPut("UInt", 80, c)
    DllCall("psapi\GetProcessMemoryInfo", "Ptr", h, "Ptr", c, "UInt", 80), DllCall("CloseHandle", "Ptr", h)
    return Round(NumGet(c, 72, "UPtr") / 1048576, 1) " private, " Round(NumGet(c, 16, "UPtr") / 1048576, 1) " working set"
}
Median(list) => (s := "", [list*].Length, sorted := StrSplit(Sort(Join(list), "N D "), " "), sorted[(sorted.Length + 1) // 2])
Join(list) {
    t := ""
    for v in list
        t .= (A_Index > 1 ? " " : "") v
    return t
}
; the time until a program that ends at once has ended: only the loading differs
for name, line in Map("load: everything in ALTRun.exe", '"' exe '" -SelectInDialog x', "load: an empty script inside the exe", '"' copy '" /script *EMPTY') {
    times := []
    Loop 12 {
        t := A_TickCount, RunWait(line, , , &p), times.Push(A_TickCount - t)
    }
    Say(name ": median " Median(times) " ms (" Join(times) ")")
}
logged := dir "\log.txt", EnvSet("ALTRUN_SHOT_LOG", logged), EnvSet("ALTRUN_SHOT", "Detect=window")
for name, line in Map("shot: files beside the exe", '"' exe '" /script "' dir '\Resources\Screenshot\Screenshot.ahk"', "shot: inside the exe", '"' copy '" /script *SHOT') {
    taken := [], shown := [], ram := 0
    Loop 12 {
        try FileDelete(logged)
        Run(line, , , &pid), ok := WinWait("ALTRun Screenshot ahk_pid " pid, , 10), Sleep(250), ram := Memory(pid), ProcessClose(pid), ProcessWaitClose(pid, 3), text := FileRead(logged)
        RegExMatch(text, "(\d+) ms captured", &a), RegExMatch(text, "(\d+) ms overlay shown", &b), taken.Push(a ? a[1] : 0), shown.Push(b ? b[1] : 0)
    }
    Say(name ": picture taken after median " Median(taken) " ms, chosen from after " Median(shown) " ms; memory while choosing " ram " MB, at " A_ScreenWidth " x " A_ScreenHeight)
}
