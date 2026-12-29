;===============================================================================
; RecordStopCheck.ahk - a recording (Src\Extensions\Screenshot\Record.ahk): when its frames are due, and stopped while one is being written (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Copying the screen takes 40 ms here, as on a slow PC, and the stop comes in the middle of it: the frame is still written, then the recording
; ends. When frames are due is worked out with a timer that comes late, as Windows' do. Run by ScreenshotCheck (part "record"); also on its own. Argument: the file for the results, else they are printed. The exit code is the
; number that failed.
;===============================================================================
#Requires AutoHotkey v2.0
#Include ..\..\Src\Extensions\Screenshot\Screenshot.ahk

results := A_Args.Length ? A_Args[1] : "*", copies := 0, stopAt := 5, failed := 0
if (A_Args.Length && FileExist(results))                                    ; (not "*": that would be every file of the folder)
    FileDelete(results)
Persistent(), CoordMode("Mouse", "Screen"), OnError((e, *) => (Result(false, e.Message " (line " e.Line ")"), 1))
EnvSet("ALTRUN_SHOT", "RecordFormat=gif`nRecordFps=10`nBarSeconds=1`nFolder=" A_Temp)
Screenshot.X := 0, Screenshot.Y := 0, Screenshot.W := A_ScreenWidth, Screenshot.H := A_ScreenHeight

; a timer every 15.6 ms: as many pictures as set, the longest wait one tick more than the step; after a stop of 2 s no burst to catch up
Rate(fps, tick, stopFrom := 0, stopTo := 0) {
    due := 0, last := 0, made := 0, longest := 0, shortest := 1000000, step := 1000 / fps
    Loop Round(10000 / tick) {
        at := (A_Index - 1) * tick
        if (at < due || at > stopFrom && at < stopTo)
            continue
        due := Record.NextDue(due, at, step), made++
        if (made > 1)
            longest := Max(longest, at - last), shortest := Min(shortest, at - last)
        last := at
    }
    return {Made: made, Longest: longest, Shortest: shortest}
}
for fps in [10, 15, 30]
    r := Rate(fps, 15.625), Report(Abs(r.Made - fps * 10) <= 1 && r.Longest < 1000 / fps + 15.7, fps " pictures a second with a timer that comes late", r.Made " in 10 s, longest wait " Round(r.Longest))
r := Rate(30, 15.625, 4000, 6000), Report(Abs(r.Made - 240) <= 3, "after a stop of 2 s: goes on as before, no burst", r.Made " in 8 s")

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
    Record.End(true), made := CountedFrames.Last                             ; (on a slow computer another frame can be due before this runs)
    Result(copies >= stopAt && made.Frames = copies && made.Closed = 1, "copied " copies ", written " made.Frames ", closed " made.Closed)
}
; From a timer, as from its button: Critical in the thread that starts a script would become the default of every thread
SetTimer(() => Record.Begin({X: 100, Y: 100, W: 200, H: 120}), -10), SetTimer(() => Result(false, "not ended after 10 s"), -10000)

Result(ok, info) => (Report(ok, "a recording stopped while a frame is written", info), ExitApp(failed))
Report(ok, name, info) {
    global failed
    failed += !ok, FileAppend((ok ? "PASS " : "FAIL ") name "  (" info ")`n", results)
}
