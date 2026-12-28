;===============================================================================
; FileDragCheck.ahk - dragging files out of the search window, and the mouse on its rows, with the real mouse on a Windows desktop (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Run by .github/workflows/file-drag.yml; also works on your own PC (it takes over the mouse and keyboard for about a minute and
; starts its own copy of ALTRun from <appDir> with settings of its own: three pinned files, so the empty search box lists them):
;   drag-out    Alt+Space, drag the pinned file (row 1) onto an Explorer window of another folder: the file is copied there, the
;               original stays (never moved), and the search window hides
;   cancel      the same drag, Esc before letting go: nothing is copied, the search window is still shown
;   click       Alt+Space, click row 1: the result list keeps no selection of its own (no LVS_SHOWSELALWAYS, the row's list state
;               cleared), or a row painted without ALTRun's drawing showed up as a light gray bar (#744)
;   hover       the row under the pointer gets a light background once the mouse moves, and only then (#1007): read from the
;               screen's pixels, so it is what the user sees. The window shown under a pointer that doesn't move lights nothing;
;               a move lights that row and leaves the selection (row 1) as it is; another row takes it over; leaving the list clears it
; Each is tried Rounds times. Prints one line per round (PASS / FAIL) and ALTRun's log on failure; the exit code is the number of
; failed rounds.
;
;   AutoHotkey64.exe FileDragCheck.ahk <appDir> [rounds] [cancel]
;       appDir: a copy of the repository (ALTRun.ahk, Lib, Src, Resources); "cancel": only that one, as the workflow's "busy" job does
;       with script threads that run during the drag (Tests\Fixtures\FileDragBusy.ahk; there a release can still be missed)
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Warn All, StdOut
#Include ..\..\Lib\JSON.ahk

global AppDir := A_Args.Length ? A_Args[1] : A_ScriptDir "\..\.."
global Rounds := A_Args.Length > 1 ? Integer(A_Args[2]) : 3, CancelOnly := A_Args.Length > 2 && A_Args[3] = "cancel"
global Work := "C:\FileDragCheck\work", LogFile := A_Temp "\ALTRun.log"
global SourceDir := Work "\Source", TargetDir := Work "\Target", DragFile := Work "\Source\drag-me.txt"
global Failures := 0, AppPid := 0, Explorer := 0
CoordMode("Mouse", "Screen")
OnError(Crashed)

try {
    Setup()
    Loop CancelOnly ? 0 : Rounds
        DragOut(A_Index)
    Loop Rounds
        DragCancel(A_Index)
    Loop CancelOnly ? 0 : Rounds
        ClickRow(A_Index)
    Loop CancelOnly ? 0 : Rounds
        HoverRows(A_Index)
} catch as setupError {
    Say("FAIL setup: " setupError.Message " (line " setupError.Line ")")
    Failures++
}
TearDown()
Say(Failures ? Failures " round(s) failed" : "all rounds passed")
ExitApp(Failures)

Say(text) => FileAppend(text "`n", "*")

; An error anywhere: one FAIL line and out, never a message box that would hold the runner until its time limit
Crashed(e, *) {
    Say("FAIL error: " e.Message " (line " e.Line ")")
    TearDown()
    ExitApp(Failures + 1)
}

Setup() {
    global AppPid, Explorer
    try DirDelete(Work, true)
    DirCreate(SourceDir), DirCreate(TargetDir)
    FileAppend("drag me", DragFile, "UTF-8")
    pinned := []
    for pinFile in [DragFile, Work "\Source\second.txt", Work "\Source\third.txt"] {     ; row 1 is dragged; three rows for the hover case
        if (pinFile != DragFile)
            FileAppend("row", pinFile, "UTF-8")
        SplitPath(pinFile, &name)
        pinned.Push(Map("Title", name, "Subtitle", pinFile, "Kind", "file", "Arg", pinFile, "Arguments", "", "Icon", pinFile, "Uid", "file:" StrLower(pinFile)))
    }
    settings := Map("SchemaVersion", 7
        , "General", Map("Language", "en", "LaunchAtLogin", 0, "CheckForUpdates", 0, "SaveLog", 1, "SendToMenu", 0, "StartMenuShortcut", 0)
        , "Window", Map("ShowTips", 0, "ShowPinned", 1, "ShowRecent", 0)
        , "Features", Map("Recent", Map("Pinned", pinned)))
    try DirDelete(AppDir "\Data", true)
    DirCreate(AppDir "\Data")
    FileAppend(JSON.Stringify(settings, 4), AppDir "\Data\ALTRun.json", "UTF-8")
    try FileDelete(LogFile)

    Run('explorer.exe "' TargetDir '"')                                     ; the drop target of drag-out: the whole screen, behind the search window
    if !(Explorer := WinWait("Target ahk_class CabinetWClass", , 30))       ; the first Explorer window on a fresh runner takes a while
        throw Error("the Explorer window didn't open")
    WinMove(0, 0, A_ScreenWidth, A_ScreenHeight - 60, Explorer)

    Run('"' A_AhkPath '" "' AppDir '\ALTRun.ahk" -Startup', AppDir, , &AppPid)   ; -Startup: no search window
    DetectHiddenWindows(true)
    SetTitleMatchMode(2)
    window := WinWait("ALTRun.ahk ahk_class AutoHotkey ahk_pid " AppPid, , 30)
    DetectHiddenWindows(false)
    if !window
        throw Error("ALTRun didn't start")
    Started()
    Say("INFO ALTRun pid " AppPid ", screen " A_ScreenWidth "x" A_ScreenHeight ", " Rounds " round(s) each")
}

; Explorer in front, then Alt+Space: the search window with the pinned file in row 1; returns its hwnd (0 if it didn't show)
ShowSearch() {
    WinActivate(Explorer)
    WinWaitActive(Explorer, , 3)
    Sleep(200)
    SendLevel(1), SendEvent("!{Space}"), SendLevel(0)
    if !(win := WinWait(SearchTitle(), , 3))
        return 0
    WinWaitActive(win, , 2)
    WaitUntil(() => ListPainted(win))
    return win
}

; The list has its three rows, row 1 looks selected, and the colors are the same 100 ms later (the window has faded in)
ListPainted(win) {
    colors := () => (rows := RowPoints(win), RowColor(rows[1], 3) " " RowColor(rows[2], 3) " " RowColor(rows[3], 3))   ; few points: each takes about a frame (16 ms)
    if (SendMessage(0x1004, 0, 0, "SysListView321", win) < 3)               ; LVM_GETITEMCOUNT
        return false
    before := colors(), parts := StrSplit(before, " "), Sleep(100)
    return parts[1] != parts[3] && colors() = before
}

; ALTRun writes how long its start-up took once the hotkeys are registered; then a second for what it does right after
Started() {
    if !WaitUntil(() => InStr(LogSince(0), "Perf: startup: total") > 0, 30000)
        throw Error("ALTRun's start-up didn't end in 30 s")
    Sleep(1000)
}

; Whether condition() came true, checked every 20 ms for ms at most
WaitUntil(condition, ms := 3000) {
    start := A_TickCount
    while !condition() {
        if (A_TickCount - start > ms)
            return false
        Sleep(20)
    }
    return true
}

SearchTitle() => "ALTRun ahk_class AutoHotkeyGUI ahk_pid " AppPid

; The screen position of row 1 of the result list -> {X, Y}
RowOne(win) {
    ControlGetPos(&cx, &cy, &cw, &ch, "SysListView321", win)
    WinGetClientPos(&wx, &wy, , , win)
    return {X: wx + cx + cw // 3, Y: wy + cy + Min(ch // 2, 20)}
}

; A point on Explorer's file list below the search window
DropPoint(win) {
    WinGetPos(&x, &y, &w, &h, win)
    return {X: x + w // 2, Y: Min(y + h + 120, A_ScreenHeight - 150)}
}

; From the current position to (x, y) in steps, as a hand would (one jump wouldn't start a drag or pass over the windows)
Glide(x, y, steps := 20) {
    MouseGetPos(&mx, &my)
    Loop steps {
        MouseMove(mx + (x - mx) * A_Index // steps, my + (y - my) * A_Index // steps, 0)
        Sleep(25)
    }
}

DragOut(n) {
    copied := TargetDir "\drag-me.txt"
    try FileDelete(copied)
    offset := LogLength()
    if !(win := ShowSearch())
        return Result("drag-out", n, false, "Alt+Space didn't show the search window in 3 s", offset)
    row := RowOne(win), drop := DropPoint(win)
    MouseMove(row.X, row.Y, 0), Sleep(150)
    Click("Down")
    Glide(row.X + 30, row.Y + 30, 6)                                        ; past the drag threshold: the list's LVN_BEGINDRAG
    if !DragStarted(offset)
        return (Click("Up"), Result("drag-out", n, false, "the drag didn't start in 3 s", offset))
    Glide(drop.X, drop.Y)
    Sleep(300)
    before := Diagnose(drop)                                                ; what is under the drop point, and how fast Explorer answers (CI investigation)
    Click("Up")
    start := A_TickCount
    while (!FileExist(copied) && A_TickCount - start < 5000)
        Sleep(100)
    there := FileExist(copied) != "", kept := FileExist(DragFile) != ""
    Say("INFO drag-out " n ": before the drop " before (there ? "" : "; 5 s after it " Diagnose(drop)) LogLines(offset, "FileDrag: "))
    hidden := WinWaitClose(win, , 3)
    if !hidden
        SendEvent("{Esc}"), WinWaitClose(win, , 2)
    Result("drag-out", n, there && kept && hidden
        , !there ? "the file wasn't copied to the Explorer folder in 5 s" : !kept ? "the original is gone (moved)" : !hidden ? "copied, but the search window didn't hide" : "copied, original kept, window hidden"
        , offset)
}

DragCancel(n) {
    copied := TargetDir "\drag-me.txt"
    try FileDelete(copied)
    offset := LogLength()
    if !(win := ShowSearch())
        return Result("cancel", n, false, "Alt+Space didn't show the search window in 3 s", offset)
    row := RowOne(win), drop := DropPoint(win)
    MouseMove(row.X, row.Y, 0), Sleep(150)
    Click("Down")
    Glide(row.X + 30, row.Y + 30, 6)
    if !DragStarted(offset)
        return (Click("Up"), Result("cancel", n, false, "the drag didn't start in 3 s", offset))
    Glide(drop.X, drop.Y)
    Sleep(200)
    SendEvent("{Esc}")                                                      ; cancels the drag (its loop runs now, so the Esc is the drag's)
    Sleep(300)
    Click("Up")
    Sleep(1500)
    none := !FileExist(copied), shown := WinExist(win) && DllCall("IsWindowVisible", "Ptr", win)
    if shown
        SendEvent("{Esc}"), WinWaitClose(win, , 3)
    Result("cancel", n, none && shown, !none ? "the file was copied although Esc cancelled the drag" : !shown ? "nothing copied, but the search window hid" : "nothing copied, window still shown", offset)
}

ClickRow(n) {
    offset := LogLength()
    if !(win := ShowSearch())
        return Result("click", n, false, "Alt+Space didn't show the search window in 3 s", offset)
    row := RowOne(win)
    MouseMove(row.X, row.Y, 0), Sleep(150)
    Click()                                                                 ; selects the row (single click to run is off)
    list := ControlGetHwnd("SysListView321", win)
    showSel := (ControlGetStyle(list) & 0x8) != 0                           ; LVS_SHOWSELALWAYS
    ; ALTRun clears the list's own selection in its Click event, a thread of its own that may start late on a busy runner (once,
    ; 2026-11-30, the state was still 3 after 500 ms; the next two rounds 0): wait up to 3 s and print how long it took
    start := A_TickCount
    while ((state := SendMessage(0x102C, 0, 0x3, list)) != 0 && A_TickCount - start < 3000)   ; LVM_GETITEMSTATE of row 1: LVIS_FOCUSED | LVIS_SELECTED
        Sleep(50)
    waited := A_TickCount - start
    Say("INFO click " n ": focus in " FocusedClass(win) ", state " state " after " waited " ms" LogLines(offset, "list selection cleared"))
    shown := WinExist(win) && DllCall("IsWindowVisible", "Ptr", win)
    if shown
        SendEvent("{Esc}"), WinWaitClose(win, , 3)
    Result("click", n, shown && !showSel && state = 0, !shown ? "the search window hid after the click"
        : "LVS_SHOWSELALWAYS " (showSel ? "on" : "off") ", list state of row 1 " state " after " waited " ms", offset)
}

; The pointer rests on row 2 while the window shows (put there while it was hidden: a window shown under it gets WM_MOUSEMOVE without
; a move), then moves a few pixels, to row 3 and off the list. Each row's color is the one most of a line of pixels near its top has:
; above the text, so a row's own words don't count. Row 1 is selected, row 3 is the background while nothing lights it
HoverRows(n) {
    offset := LogLength()
    if !(win := ShowSearch())
        return Result("hover", n, false, "Alt+Space didn't show the search window in 3 s", offset)
    rows := RowPoints(win)
    SendEvent("{Esc}"), WinWaitClose(win, , 3)
    MouseMove(rows[2].X, rows[2].Y, 0), Sleep(300)
    if !(win := ShowSearch())
        return Result("hover", n, false, "Alt+Space didn't show the search window the second time", offset)
    rows := RowPoints(win)
    selected := RowColor(rows[1]), background := RowColor(rows[3]), still := RowColor(rows[2])
    MouseMove(rows[2].X + 6, rows[2].Y + 2, 0)                              ; a real move inside row 2
    lit := WaitColor(rows[2], (c) => c != background && c != selected)
    keptSelection := RowColor(rows[1])
    Glide(rows[3].X, rows[3].Y, 5)
    third := WaitColor(rows[3], (c) => c = lit), secondBack := RowColor(rows[2])
    drop := DropPoint(win)
    Glide(drop.X, drop.Y, 8)                                                ; off the list, onto Explorer: WM_MOUSELEAVE
    left := WaitColor(rows[3], (c) => c = background)
    shown := WinExist(win) && DllCall("IsWindowVisible", "Ptr", win)
    if shown
        SendEvent("{Esc}"), WinWaitClose(win, , 3)
    hex := (c) => Format("{:06X}", c)
    detail := "selected " hex(selected) ", background " hex(background) ", row 2 when shown under the pointer " hex(still)
        . ", after a move " hex(lit) ", row 1 then " hex(keptSelection) ", row 3 on it " hex(third) ", row 2 then " hex(secondBack) ", row 3 after leaving " hex(left)
    ok := shown && selected != background && still = background && lit != background && lit != selected && keptSelection = selected
        && third = lit && secondBack = background && left = background
    Result("hover", n, ok, (shown ? "" : "the search window hid; ") detail, offset)
}

; For each of the three rows: a point in the middle of it (where the mouse goes) and the line of pixels sampled (Y of the line, X from / to)
RowPoints(win) {
    ControlGetPos(&cx, &cy, &cw, &ch, "SysListView321", win)
    WinGetClientPos(&wx, &wy, , , win)
    rowH := ch // 3, rows := []
    Loop 3 {
        top := wy + cy + (A_Index - 1) * rowH
        rows.Push({X: wx + cx + cw // 2, Y: top + rowH // 2, LineY: top + 4, FromX: wx + cx + cw // 5, ToX: wx + cx + cw * 4 // 5})
    }
    return rows
}

; The color most of the sampled line has
RowColor(row, points := 21) {
    counts := Map(), best := 0, color := -1
    CoordMode("Pixel", "Screen")
    Loop points {
        c := PixelGetColor(row.FromX + (row.ToX - row.FromX) * (A_Index - 1) // (points - 1), row.LineY) + 0
        counts[c] := (counts.Has(c) ? counts[c] : 0) + 1
        if (counts[c] > best)
            best := counts[c], color := c
    }
    return color
}

; The row's color once ok(color) holds, or after 2 s the color it has then (painting follows the message at once, but a busy runner...)
WaitColor(row, ok) {
    start := A_TickCount
    while (!ok(color := RowColor(row)) && A_TickCount - start < 2000)
        Sleep(50)
    return color
}

Result(name, n, ok, detail, offset := 0) {
    global Failures
    Say((ok ? "PASS " : "FAIL ") name " " n ": " detail)
    if !ok {
        Failures++
        Say("--- ALTRun log ---`n" LogSince(offset) "`n---")
    }
}

LogLength() => FileExist(LogFile) ? FileGetSize(LogFile) : 0

; The drag starts from a timer and first builds its data object: an Esc sent before its loop runs goes to the search window,
; which hides, and the drag still drops on release (cancel 3, PR 726). So wait for ALTRun's "FileDrag: dragging" line, then a
; little for the loop itself (the line is written just before it)
; For the CI investigation: the window under the drop point (class, and its top window's class), whether the left button is down,
; and how long Explorer's window takes to answer WM_NULL (a busy Explorer holds up the drag loop's calls to its drop target)
Diagnose(drop) {
    under := DllCall("WindowFromPoint", "Int64", (drop.Y << 32) | (drop.X & 0xFFFFFFFF), "Ptr")
    top := under ? DllCall("GetAncestor", "Ptr", under, "UInt", 2, "Ptr") : 0      ; GA_ROOT
    start := A_TickCount, reply := 0
    answered := DllCall("SendMessageTimeout", "Ptr", Explorer, "UInt", 0, "Ptr", 0, "Ptr", 0, "UInt", 0x2, "UInt", 3000, "Ptr*", &reply, "Ptr")   ; WM_NULL, SMTO_ABORTIFHUNG
    return "under " (under ? WinGetClass(under) : "none") " in " (top ? WinGetClass(top) : "none") (top = Explorer ? " (Explorer)" : "")
        . ", left button " (GetKeyState("LButton") ? "down" : "up") ", Explorer answers " (answered ? "in " (A_TickCount - start) " ms" : "no (" (A_TickCount - start) " ms)")
}

; The class of the control with the keyboard focus in the search window's thread (Edit = the search box, SysListView32 = the list)
FocusedClass(win) {
    info := Buffer(A_PtrSize = 8 ? 72 : 48, 0)
    NumPut("UInt", info.Size, info)
    if !DllCall("GetGUIThreadInfo", "UInt", DllCall("GetWindowThreadProcessId", "Ptr", win, "Ptr", 0, "UInt"), "Ptr", info)
        return "?"
    focus := NumGet(info, A_PtrSize = 8 ? 16 : 12, "Ptr")                   ; hwndFocus
    return focus ? WinGetClass(focus) : "none"
}

; ALTRun's log lines since offset that contain text, each on a line of its own after " | "
LogLines(offset, text) {
    found := ""
    for line in StrSplit(LogSince(offset), "`n", "`r")
        if InStr(line, text) > 0
            found .= " | " line
    return found
}

DragStarted(offset) {
    start := A_TickCount
    while (A_TickCount - start < 3000) {
        if InStr(LogSince(offset), "FileDrag: dragging") > 0
            return (Sleep(100), true)
        Sleep(50)
    }
    return false
}

LogSince(offset) {
    try {
        f := FileOpen(LogFile, "r", "UTF-8")                                ; shared: ALTRun keeps it open for writing
        f.Seek(offset)
        text := f.Read()
        f.Close()
        return text
    }
    return "(no log)"
}

TearDown() {
    global AppPid
    try WinClose(Explorer)
    if AppPid {
        DetectHiddenWindows(true)
        try WinClose("ahk_class AutoHotkey ahk_pid " AppPid)
        if ProcessWaitClose(AppPid, 10)
            try ProcessClose(AppPid)
        AppPid := 0
    }
}
