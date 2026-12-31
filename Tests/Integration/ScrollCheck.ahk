;===============================================================================
; ScrollCheck.ahk - how long pictures are joined (Src\Extensions\Screenshot\Scroll.ahk) when something goes wrong (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The screen and the wheel are replaced: a page of 900 rows seen through 200, with pictures that are wrong and wheels that aren't answered at
; chosen moments. Whatever happens, every row of the page is in the result once, and why it ended is known (for the log). Run by ScreenshotCheck (part "pins"); also on its own.
; Argument: the file for the results, else they are printed (a script started by another one has nothing to print to). The exit code is the
; number that failed.
;===============================================================================
#Requires AutoHotkey v2.0
#Include ..\..\Src\Extensions\Screenshot\Screenshot.ahk

EnvSet("ALTRUN_SHOT", "ScrollMax=20000"), failed := 0, results := A_Args.Length ? A_Args[1] : "*"
if (A_Args.Length && FileExist(results))                                    ; (not "*": that would be every file of the folder)
    FileDelete(results)
for name, plan in Map("nothing wrong", {}, "the first picture is wrong", {Wrong: [1, 2]}, "the first one, and the start of the scrolling", {Wrong: [1, 2, 3, 4]}
    , "one in the middle", {Wrong: [14, 15]}, "a program slow to answer at first", {Deaf: [1, 2]}, "... and later", {Deaf: [4, 5]})
    Try_(name, plan)
; why it ended, told to the log; an error there: its text without paths, in one line
Ended("nothing moved any more"), Ended("as long as it may get", 500), Ended("stopped by the user", , "Stop"), Ended("cancelled", , "Cancel")
every := []
Loop 300
    every.Push(A_Index)
; the screen is gone (locked, or UAC asks) while it scrolls, or while it goes back after a wrong picture: every row up to there
for plan in [{Gone: 6}, {Gone: 12}, {GoneBack: true, Wrong: every}]
    Try_("...", plan, "the screen was gone (locked or UAC)")
Settings._values["ScrollMax"] := 20000, Try_("...", {Wrong: every}, "it couldn't tell how far it moved")
try throw Error("can't open`nC:\My title\a b.png", "Fn")
catch as e
    text := Clip.FailedText("not read", e)
Result("an error for the log", RegExMatch(text, "^not read: can't open \(path\) \(Error in Fn, ScrollCheck\.ahk \d+\)$"), text)
FileAppend("INFO joining: " failed " failed`n", results), ExitApp(failed)

Result(name, ok, info) {
    global failed += !ok
    FileAppend((ok ? "PASS " : "FAIL ") name "  (" info ")`n", results)
}
Ended(why, most := 20000, stop := "") {
    Settings._values["ScrollMax"] := most
    Try_("...", {Stop: stop}, why)
}
Try_(name, plan, why := "") {
    global failed, page := {Top: 0, Rows: 900, H: 200, Takes: 0, Wheels: 0, Gone: plan.HasOwnProp("Gone") ? plan.Gone : 0, GoneBack: plan.HasOwnProp("GoneBack"), Stop: plan.HasOwnProp("Stop") ? plan.Stop : "", Wrong: plan.HasOwnProp("Wrong") ? plan.Wrong : [], Deaf: plan.HasOwnProp("Deaf") ? plan.Deaf : []}
    Scroll.Area := {X: 100, Y: 100, W: 60, H: page.H}, Scroll.Stopped := false, Scroll.Bar := {Label: "", Place: (*) => 0}
    Scroll.DefineProp("Take", {Call: (*) => TakePage()}), Scroll.DefineProp("Wheel", {Call: (this, notches) => Turn(notches)}), Scroll.DefineProp("Place", {Call: (*) => 0})
    Scroll.Run(), long := Scroll.Joined(), wrong := 0
    Loop Min(long.H, page.Rows)
        wrong += long.Pixel(5, A_Index - 1) != RowColor(A_Index)
    if (why != "")
        return Result("why it ended: " why, Scroll.Why = why && (!page.Gone || long.H >= page.H && (page.GoneBack || !wrong)), Scroll.Why ", " long.H " rows, wrong " wrong)
    ok := long.H = page.Rows && !wrong, failed += !ok
    FileAppend((ok ? "PASS " : "FAIL ") "joined: " name "  (" long.H " rows of " page.Rows ", wrong " wrong ", " page.Wheels " wheels)`n", results)
}
RowColor(row) => row * 7919 & 0xFFFFFF
Has(list, value) {
    for each in list
        if (each = value)
            return true
    return false
}
Turn(notches) {
    page.Wheels++
    if (page.GoneBack && notches < 0)
        page.Gone := page.Takes + 1
    if (page.Stop != "" && page.Wheels = 2)
        Scroll.Stopped := page.Stop
    if !Has(page.Deaf, page.Wheels)
        page.Top := Min(Max(page.Top + notches * 30, 0), page.Rows - page.H)
}
TakePage() {
    p := Picture(60, page.H), page.Takes++, covered := Has(page.Wrong, page.Takes)
    if (page.Gone && page.Takes >= page.Gone)
        throw OSError(5)
    Loop page.H {
        color := covered ? 0x808080 + page.Takes : RowColor(page.Top + A_Index), y := A_Index - 1
        Loop 60
            NumPut("UInt", color, p.Bits, (y * 60 + A_Index - 1) * 4)
    }
    p.Rows := Scroll.Sums(p)
    return p
}
