;===============================================================================
; RecordLockCheck.ahk - recordings and long pictures while the screen is gone (locked, or UAC asks), and a recording that fails (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Switches to another desktop for a second, as Windows does for UAC and the lock screen: the screen can't be copied then. The recording goes on
; with its last picture. Run by ScreenshotCheck (part "record"); also on its own (the screen is black for two seconds). Argument: the file for
; the results, else they are printed. The exit code is the number that failed.
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#Include ..\..\Src\Extensions\Screenshot\Screenshot.ahk

results := A_Args.Length ? A_Args[1] : "*", failed := 0, shown := DllCall("OpenInputDesktop", "UInt", 0, "Int", 0, "UInt", 0x100, "Ptr"), other := 0   ; DESKTOP_SWITCHDESKTOP
EnvSet("ALTRUN_SHOT", "RecordFormat=gif`nRecordFps=10`nRecordSound=0`nRecordHideBar=0`nFolder=" A_Temp "`nFileName=lockcheck"), Settings.Get("RecordFps"), Persistent()   ; (read now: changed below)
Screenshot.X := 0, Screenshot.Y := 0, Screenshot.W := A_ScreenWidth, Screenshot.H := A_ScreenHeight, area := {X: 100, Y: 100, W: 400, H: 300}
if (results = "fail") {                                                     ; started below: an error nothing catches while it records
    OnError((e, *) => (Screenshot.Fail(e), 1)), OnExit((*) => (Record._Delete(), 0)), SetTimer(() => Record.Begin(area), -10), SetTimer(Broken, -1500)
    return
}
Broken() {
    throw Error("made up")
}
OnError((e, *) => (Report(false, "no error", e.Message " (" e.File " " e.Line ")"), Back(), ExitApp(failed)))
if (A_Args.Length && FileExist(results))
    FileDelete(results)
SetTimer(Run_, -10)

Run_() {
    global other
    other := DllCall("CreateDesktopW", "Str", "ALTRunRecordLockCheck", "Ptr", 0, "Ptr", 0, "UInt", 0, "UInt", 0x10000000, "Ptr", 0, "Ptr")   ; GENERIC_ALL
    for kind in ["mp4", "gif"] {
        Settings._values["RecordFormat"] := kind, Record.Begin(area), Sleep(800), before := Record.Frames, early := Record.Unseen
        away := DllCall("SwitchDesktop", "Ptr", other), Sleep(1000), unseen := Record.Unseen, during := Record.Frames
        if (kind = "gif")
            LongPicture()
        Back(), Sleep(300), unseenAfter := Record.Unseen, returned := Record.Frames, Sleep(700), after := Record.Frames
        Record.Finish("stopped"), Record.Bar.Close(), Record.Border.Close(), data := FileRead(Record.File, "RAW"), Record._Delete()
        info := "frames " before ", " during " while away (" unseen " without the screen), " after " at the end; " data.Size " bytes"
        Report(away && before && !early && unseen >= 3, kind ": the screen was gone", info)
        Report(during > before && after > returned && Record.Unseen = unseenAfter, kind ": recorded all the same, and with the screen again", info)
        Report(kind = "gif" ? NumGet(data, data.Size - 1, "UChar") = 0x3B : Has(data, 0x766F6F6D), kind ": can be played", data.Size " bytes")   ; its end / its index, "moov"
    }
    Run('"' A_AhkPath '" /ErrorStdOut "' A_ScriptFullPath '" fail', , , &pid), message := WinWait("ALTRun ahk_class #32770 ahk_pid " pid, , 15), DetectHiddenWindows(true)
    Report(message && !WinExist(Record.Title " ahk_pid " pid) && !WinExist("ALTRun Screenshot Border ahk_pid " pid), "a recording that fails: only its message is left", message ? WinGetText(message) : "no message")
    message ? PostMessage(0x10, 0, 0, , message) : 0, ProcessWaitClose(pid, 5) ? ProcessClose(pid) : 0   ; WM_CLOSE
    ExitApp(failed)
}
; What happens to the rows it has is in ScrollCheck
LongPicture() {
    refused := false, Scroll.Area := area
    try Scroll.Take()
    catch OSError
        refused := true
    Report(refused, "a long picture: the screen can't be copied", "")
}
Back() => DllCall("SwitchDesktop", "Ptr", shown)
Has(data, number) {
    Loop data.Size - 4
        if (NumGet(data, A_Index - 1, "UInt") = number)
            return true
    return false
}
Report(ok, name, info) {
    global failed
    failed += !ok, FileAppend((ok ? "PASS " : "FAIL ") name "  (" info ")`n", results)
}
