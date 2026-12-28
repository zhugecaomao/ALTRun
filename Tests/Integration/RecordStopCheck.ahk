;===============================================================================
; RecordStopCheck.ahk - a recording (Src\Extensions\Screenshot\Record.ahk) stopped while a frame is being written (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Copying the screen takes 40 ms here, as on a slow PC, and the stop comes in the middle of it: the frame is still written, then the recording
; ends. Run by ScreenshotCheck (part "record"); also on its own. Argument: the file for the results, else they are printed. The exit code is the
; number that failed.
;===============================================================================
#Requires AutoHotkey v2.0
#Include ..\..\Src\Extensions\Screenshot\Screenshot.ahk

results := A_Args.Length ? A_Args[1] : "*", copies := 0, stopAt := 5
if (A_Args.Length && FileExist(results))                                    ; (not "*": that would be every file of the folder)
    FileDelete(results)
Persistent(), CoordMode("Mouse", "Screen"), OnError((e, *) => (Result(false, e.Message " (line " e.Line ")"), 1))
EnvSet("ALTRUN_SHOT", "RecordFormat=gif`nRecordFps=10`nBarSeconds=1`nFolder=" A_Temp)
Screenshot.X := 0, Screenshot.Y := 0, Screenshot.W := A_ScreenWidth, Screenshot.H := A_ScreenHeight

class CountedFrames {                                                       ; instead of a file
    static Last := ""
    Frames := 0, Closed := 0
    __New() => CountedFrames.Last := this
    Add(*) => this.Frames++
    Close(*) => this.Closed++
}
GifWriter.DefineProp("Call", {Call: (*) => CountedFrames()})
Record.DefineProp("ToClipboard", {Call: (*) => 0})
copy := Picture.Prototype.GetOwnPropDesc("Copy").Call, Picture.Prototype.DefineProp("Copy", {Call: SlowCopy})
SlowCopy(this, args*) {
    global copies
    copy(this, args*)
    if (++copies = stopAt)
        SetTimer(Stop, -1)
    DllCall("Sleep", "UInt", 40)
}
Stop() {
    Record.End(true), made := CountedFrames.Last
    Result(made.Frames = stopAt && made.Closed = 1, "copied " copies ", written " made.Frames ", closed " made.Closed)
}
; From a timer, as from its button: Critical in the thread that starts a script would become the default of every thread
SetTimer(() => Record.Begin({X: 100, Y: 100, W: 200, H: 120}), -10), SetTimer(() => Result(false, "not ended after 10 s"), -10000)

Result(ok, info) {
    FileAppend((ok ? "PASS " : "FAIL ") "a recording stopped while a frame is written  (" info ")`n", results), ExitApp(!ok)
}
