;===============================================================================
; QuickSwitchCheck.ahk - automatic switching (Extensions.QuickSwitch.AutoSwitch) on a real Windows desktop (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Run by .github/workflows/quickswitch.yml; also works on your own PC (it takes over the keyboard and the screen for a minute
; and starts its own copy of ALTRun from <appDir> with settings of its own). Opens Explorer at "Folder A" and an Open dialog at
; "Start", then switches from Explorer to the dialog in several ways and checks that the dialog jumps to Folder A:
;   activate      SetForegroundWindow (WinActivate), as a program bringing the dialog to the front
;   alt+tab       a simulated Alt+Tab (SendInput), as the keyboard does it
;   title click   a click on the dialog's title bar, as the mouse does it
; Then a folder opened in a new Explorer window while the dialog is open (AppInn #148: the window is in front before it is shown):
; the first switch back must jump to that folder.
; Then the folder panel's ☆ menu: opened with a click on the star, or with Alt+↓ in the panel's search box, and closed with Esc:
; the dialog must be in front again within 2 s (so typing goes on in the dialog); a failure prints the windows in front before
; and after Esc. Its last item, "Edit favorites", must open Preferences in front.
; Then the dialog is maximized and restored (#693; no MOVESIZE events): within 2 s the panel must be only its search box over the
; middle of the title bar, then back where it was.
; Then a search in the folder panel (#1010; PanelSearch = auto, which finds files as it is an Open dialog; the built-in index over the demo folder): a file, chosen with Enter or a
; click, and a folder, chosen with Enter, also right after typing. The dialog must go to the file's folder / the folder and stay open, with the file's name in its
; file name box (nothing for a folder), the search box must be empty again in a
; panel that is shown, and ALTRun must log no error.
; Then Explorer with a second tab at "Folder B", shown (#521; Windows 11 22H2 and later; opened with Ctrl+T as a user does):
; switching to the dialog must jump to Folder B, not to Folder A of the first tab, and so must the jump hotkey (Ctrl+G, sent at
; send level 1 like a person's keys); the tab is closed again (Ctrl+W) after each round.
; Then AutoSwitchOnOpen: with a window of this check in front (not a file manager) and Explorer behind it at Folder A, a new Open
; dialog must jump to Folder A as it opens (a switch from Explorer isn't involved, so AutoSwitch alone wouldn't jump).
; Then the same search in an Open dialog of a program named QQ.exe (a copy of AutoHotkey; #1010): it must jump through the address bar,
; without the OK command that QQ takes as "this folder is chosen" (QQ itself isn't there).
; Then how long the folder panel takes to appear and go (measured, not checked; a panel that doesn't appear within 3 s fails):
; switching to the dialog from Explorer (AutoSwitch jumps first) and from another window, switching away, and a new dialog
; opening and closing. Each round prints the times and ALTRun's "Perf: ... quick switch" log lines; a summary follows.
; Then the extract windows of 7-Zip and WinRAR (#609; each skipped when not installed, the workflow installs WinRAR): opened after
; Explorer, they must not jump by themselves (as they open, or on a switch from Explorer), and Ctrl+G must put Folder A into the
; destination box and nothing more (the window stays open, nothing is extracted); then, with a history item picked in the box's
; list first, Ctrl+G and OK must extract into Folder A, not the picked folder.
; Each way is tried Rounds times; the dialog is sent back to "Start" in between. Prints one line per round (PASS / FAIL) and
; ALTRun's QuickSwitch log lines on failure; the exit code is the number of failed rounds.
;
;   AutoHotkey64.exe QuickSwitchCheck.ahk <appDir> [rounds] [part]
;     appDir: a copy of the repository (ALTRun.ahk, Lib, Src, Resources)
;     part: one of RoundParts below, each run by a job of its own in the workflow; none = everything, one after the other
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Warn All, StdOut
#Include ..\..\Lib\JSON.ahk
#Include ..\..\Lib\ExplorerTabs.ahk

global AppDir := A_Args.Length ? A_Args[1] : A_ScriptDir "\..\.."
global Rounds := A_Args.Length > 1 ? Integer(A_Args[2]) : 5
global Part := A_Args.Length > 2 ? A_Args[3] : ""
global RoundParts := Map("switch", SwitchRounds, "panel", PanelRounds, "7-Zip", () => ExtractRound("7-Zip"), "WinRAR", () => ExtractRound("WinRAR"))
global Demo := "C:\QuickSwitchCheck\demo", LogFile := A_Temp "\ALTRun.log"
global Failures := 0, AppPid := 0, AppWindow := 0, DialogPid := 0, Explorer := 0, Dialog := 0
global PanelTimes := Map()                                              ; see PanelTimingRound
SetTitleMatchMode(3)
SetKeyDelay(30, 30)

try {
    if (Part != "" && !RoundParts.Has(Part))
        throw Error("no part called " Part)
    Setup()
    for roundPart in (Part != "") ? [Part] : ["switch", "panel", "7-Zip", "WinRAR"]
        Timed(roundPart, RoundParts[roundPart])
} catch as setupError {
    Say("FAIL setup: " setupError.Message " (line " setupError.Line ")")
    Failures++
}
TearDown()
Say(Failures ? Failures " round(s) failed" : "all rounds passed")
ExitApp(Failures)

; How long each kind of round takes: to keep the workflow's jobs about even
Timed(name, fn) {
    start := A_TickCount
    fn()
    Say("INFO " name ": " Round((A_TickCount - start) / 1000) " s")
}

SwitchRounds() {
    for method in ["activate", "alt+tab", "title click"]
        Timed("switch, " method, EachRound(Round_.Bind(method)))
    Timed("switch, new window", EachRound(NewWindowRound))
    if ExplorerTabs.Supported()
        Timed("switch, tab shown", EachRound(TabRound))
    else
        Say("SKIP tab shown: no Explorer tabs on Windows " A_OSVersion)
    Timed("switch, dialog opens", EachRound(OpenRound))
}

PanelRounds() {
    for how in ["click", "alt+down"]
        Timed("panel, menu " how, EachRound(MenuRound.Bind(how)))
    Timed("panel, edit favorites", EachRound(MenuEditRound))
    Timed("panel, maximize", EachRound(MaximizeRound))
    for how in ["enter", "click", "folder", "at once"]
        Timed("panel, search " how, EachRound(SearchRound.Bind(how)))
    Timed("panel, QQ.exe", EachRound(ProgramRound.Bind("QQ.exe")))
    Timed("panel, timing", EachRound(PanelTimingRound))
    PanelTimingSummary()
}

; fn(1) to fn(Rounds)
EachRound(fn) {
    return () => Repeat()
    Repeat() {
        Loop Rounds
            fn(A_Index)
    }
}

Say(text) => FileAppend(text "`n", "*")

Setup() {
    global AppPid, AppWindow, DialogPid, Explorer, Dialog
    try DirDelete(Demo, true)
    DirCreate(Demo "\Folder A"), DirCreate(Demo "\Folder B"), DirCreate(Demo "\Start"), DirCreate(Demo "\Folder A\Sample folder")
    FileAppend("sample", Demo "\Folder A\Panel sample.txt")
    settings := Map("SchemaVersion", 6
        , "General", Map("Language", "en", "LaunchAtLogin", 0, "CheckForUpdates", 0, "ShowTips", 0, "SaveLog", 1, "SendToMenu", 0, "StartMenuShortcut", 0)
        , "Extensions", Map("QuickSwitch", Map("AutoSwitch", 1, "AutoSwitchOnOpen", 1, "PanelSearch", "auto"))
        , "Features", Map("FileSearch", Map("ScopeFolders", [Demo])))
    try DirDelete(AppDir "\Data", true)
    DirCreate(AppDir "\Data")
    FileAppend(JSON.Stringify(settings, 4), AppDir "\Data\ALTRun.json", "UTF-8")
    try FileDelete(LogFile)

    Run('"' A_AhkPath '" "' AppDir '\ALTRun.ahk"', AppDir, , &AppPid)
    DetectHiddenWindows(true)
    SetTitleMatchMode(2)
    AppWindow := WinWait("ALTRun.ahk ahk_class AutoHotkey ahk_pid " AppPid, , 30)
    SetTitleMatchMode(3)
    DetectHiddenWindows(false)
    if !AppWindow
        throw Error("ALTRun didn't start")
    Started()

    Run('explorer.exe "' Demo '\Folder A"')
    SetTitleMatchMode(2)                                                    ; "Folder A" or "Folder A - File Explorer"
    Explorer := WinWait("Folder A ahk_class CabinetWClass", , 30)           ; the first Explorer window on a fresh runner takes a while
    SetTitleMatchMode(3)
    if !Explorer {
        Windows()
        throw Error("Explorer didn't open Folder A")
    }
    helper := A_Temp "\QuickSwitchCheckDialog.ahk"
    try FileDelete(helper)
    FileAppend('#NoTrayIcon`nFileSelect(, "' Demo '\Start", "Open")`n', helper, "UTF-8")
    Run('"' A_AhkPath '" "' helper '"', , , &DialogPid)
    Dialog := WinWait("Open ahk_class #32770 ahk_pid " DialogPid, , 10)
    if !Dialog {
        Windows()
        throw Error("the Open dialog didn't open")
    }
    Say("INFO ALTRun pid " AppPid ", Explorer " Format("0x{:X}", Explorer) ", dialog " Format("0x{:X}", Dialog))
    ; With AutoSwitchOnOpen the new dialog jumps to Folder A by itself. Wait for that jump before the rounds: ALTRun's first look at
    ; Explorer's folder took 0.7 to 1 s on a fresh runner, and a switch made meanwhile (round 1) wasn't seen as one from Explorer
    start := A_TickCount
    while (A_TickCount - start < 10000 && !ShowsFolder("Folder A"))
        Sleep(20)
    if !ShowsFolder("Folder A")
        return Fail("setup", 1, "the new dialog didn't jump to Folder A as it opened (AutoSwitchOnOpen)")
    Say("PASS setup: the new dialog jumped to Folder A as it opened in " (A_TickCount - start) " ms")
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

; hwnd to the front, and until ALTRun has seen it there (the line in its log; Explorer and dialogs always get one): a switch made before
; that isn't seen as one from this window. false: it didn't come to the front
ToFront(hwnd) {
    already := WinActive(hwnd), size := LogLength()
    WinActivate(hwnd)
    if !WinWaitActive(hwnd, , 3)
        return false
    already ? Sleep(400) : SeenInFront(hwnd, size)
    return true
}
SeenInFront(hwnd, logSize) => (WaitUntil(() => InStr(LogSince(logSize), Format("QuickSwitch: in front 0x{:X} ", hwnd)) > 0), Sleep(100))

; One switch from Explorer to the dialog; PASS when the dialog shows Folder A within 5 s
Round_(method, n) {
    global Failures
    if !BackToStart()
        return Fail(method, n, "couldn't send the dialog back to Start")
    if !ToFront(Explorer)
        return Fail(method, n, "Explorer didn't come to the front")
    logSize := LogLength()
    start := A_TickCount
    switch method {
        case "activate":
            WinActivate(Dialog)
        case "alt+tab":
            SendInput("{Alt down}"), Sleep(80), SendInput("{Tab}"), Sleep(80), SendInput("{Alt up}")
        case "title click":
            WinGetPos(&x, &y, &w, , Dialog)
            CoordMode("Mouse", "Screen")
            Click(x + w // 2 - 60, y + 12)
    }
    if !WinWaitActive(Dialog, , 3)
        return Fail(method, n, "the dialog didn't come to the front (in front: " WinGetClass("A") ")", logSize)
    while (A_TickCount - start < 5000 && !ShowsFolder("Folder A"))
        Sleep(20)
    if !ShowsFolder("Folder A")
        return Fail(method, n, "the dialog didn't jump to Folder A", logSize)
    Say("PASS " method " " n ": jumped in " (A_TickCount - start) " ms")
}

; A folder opened in a new Explorer window while the dialog is in front, then the first switch back to the dialog
NewWindowRound(n) {
    name := "new window"
    if !BackToStart()
        return Fail(name, n, "couldn't send the dialog back to Start")
    folder := "New " n, opened := 0, logSize := LogLength()
    DirCreate(Demo "\" folder)
    Run('explorer.exe "' Demo "\" folder '"')
    SetTitleMatchMode("RegEx")                                              ; "New 1" or "New 1 - File Explorer"
    opened := WinWaitActive("^" folder "\b ahk_class CabinetWClass", , 15)
    SetTitleMatchMode(3)
    try {
        if !opened
            return Fail(name, n, "the new Explorer window didn't come to the front (in front: " WinGetClass("A") ")", logSize)
        SeenInFront(opened, logSize)
        start := A_TickCount
        WinActivate(Dialog)
        if !WinWaitActive(Dialog, , 3)
            return Fail(name, n, "the dialog didn't come to the front", logSize)
        while (A_TickCount - start < 5000 && !ShowsFolder(folder))
            Sleep(20)
        if !ShowsFolder(folder)
            return Fail(name, n, "the dialog didn't jump to " folder, logSize)
        Say("PASS " name " " n ": jumped in " (A_TickCount - start) " ms")
    } finally {
        if opened
            WinClose(opened), WinWaitClose(opened, , 3)
    }
}

; Explorer with a second tab at Folder B, shown (#521): switching to the dialog jumps to Folder B, not to Folder A of the first
; tab; then the jump hotkey (Ctrl+G) in the dialog does too. The tab is closed again
TabRound(n) {
    name := "tab shown"
    if !BackToStart()
        return TabFail(name, n, "couldn't send the dialog back to Start")
    folderB := Demo "\Folder B"
    ; As a user does it, with Explorer's own keys (this script makes no COM call into Explorer, which could change what is tested):
    ; Ctrl+T a new tab, Ctrl+L the address bar, the folder, Enter
    WinActivate(Explorer)
    if !WinWaitActive(Explorer, , 3)
        return TabFail(name, n, "Explorer didn't come to the front")
    try {
        before := WinGetTitle(Explorer)
        Send("^t")
        start := A_TickCount, newTab := A_TickCount                                                ; the title counts the tabs: "Home and 1 more tab - File Explorer"
        while (A_TickCount - start < 5000 && !((title := WinGetTitle(Explorer)) != before && RegExMatch(title, "i)\bmore tabs?\b")))
            Sleep(50)
        if (A_TickCount - start >= 5000)
            return TabFail(name, n, "no new tab came (title '" WinGetTitle(Explorer) "')")
        Sleep(500)
        SetTitleMatchMode("RegEx")
        ; The new tab opens This PC (the workflow sets LaunchTo): on a cold Home page, still loading, the focus stays in its content
        ; and Ctrl+L doesn't reach the address bar, not even 14 s later (probe 11-29: 1 copy in 12; 4 of 27 runs failed round 1).
        ; Tries again as a user would; it is Explorer, not ALTRun, so a try only says how it went (INFO, with the focus)
        shown := false
        Loop 3 {
            WinActivate(Explorer)
            WinWaitActive(Explorer, , 3)
            focusBefore := FocusInfo(Explorer)
            Send("^l")
            Sleep(300)
            focusAfter := FocusInfo(Explorer)
            SendText(folderB)
            Send("{Enter}")
            if (shown := WinWait("i)^Folder B\b ahk_id " Explorer, , A_Index = 1 ? 5 : 3))
                break
            Say("INFO " name " " n ": try " A_Index " didn't go to Folder B (title '" WinGetTitle(Explorer) "'; " (A_TickCount - newTab) " ms after Ctrl+T, hung "
                . DllCall("IsHungAppWindow", "Ptr", Explorer) ", in front " WinGetClass("A") (WinActive("A") = Explorer ? " (Explorer)" : "")
                . ", focus before Ctrl+L " focusBefore ", after " focusAfter ")")
            if (A_Index = 1)
                Screenshot("tab-shown-" n)
            Send("{Esc}")
            Sleep(300)
        }
        SetTitleMatchMode(3)
        if !shown
            return TabFail(name, n, "Explorer doesn't show Folder B (title '" WinGetTitle(Explorer) "')")
        if !ToFront(Explorer)
            return TabFail(name, n, "Explorer didn't come to the front")
        logSize := LogLength()
        start := A_TickCount
        WinActivate(Dialog)
        if !WinWaitActive(Dialog, , 3)
            return TabFail(name, n, "the dialog didn't come to the front", logSize)
        while (A_TickCount - start < 5000 && !ShowsFolder("Folder B"))
            Sleep(20)
        if !ShowsFolder("Folder B")                                         ; Ctrl+G is tried all the same
            TabFail(name, n, "the dialog didn't jump to Folder B of the tab shown" (ShowsFolder("Folder A") ? " (it went to Folder A of the first tab)" : ""), logSize)
        else
            Say("PASS " name " " n ": jumped to the tab shown in " (A_TickCount - start) " ms")

        if !BackToStart()                                                   ; Explorer stays the file manager used last
            return TabFail(name " ctrl+g", n, "couldn't send the dialog back to Start")
        logSize := LogLength()
        start := A_TickCount
        SendLevel(1)                                                        ; hook hotkeys ignore other scripts' keys at send level 0
        SendEvent("^g")
        SendLevel(0)
        while (A_TickCount - start < 3000 && !ShowsFolder("Folder B"))
            Sleep(20)
        if !ShowsFolder("Folder B")
            return TabFail(name " ctrl+g", n, "Ctrl+G didn't jump to Folder B of the tab shown" (ShowsFolder("Folder A") ? " (it went to Folder A of the first tab)" : ""), logSize)
        Say("PASS " name " ctrl+g " n ": jumped to the tab shown in " (A_TickCount - start) " ms")
    } finally {
        SetTitleMatchMode(3)
        CloseNewTabs(name, n)
    }
}

; Which window of Explorer's thread has the keyboard focus (GetGUIThreadInfo works across processes): class and its root window's class
FocusInfo(hwnd) {
    info := Buffer(72, 0), NumPut("UInt", 72, info)                       ; GUITHREADINFO (64-bit); hwndFocus at offset 16
    tid := DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt")
    if !DllCall("GetGUIThreadInfo", "UInt", tid, "Ptr", info)
        return "(GetGUIThreadInfo failed " A_LastError ")"
    focus := NumGet(info, 16, "Ptr")
    if !focus
        return "none"
    try return WinGetClass(focus) " in " WinGetClass(DllCall("GetAncestor", "Ptr", focus, "UInt", 2, "Ptr"))   ; GA_ROOT
    catch
        return Format("0x{:X}", focus)
}

; The whole screen as a PNG in %ALTRUN_QS_SHOTS% (the workflow uploads the folder when the check fails); nothing without it
Screenshot(name) {
    if !(dir := EnvGet("ALTRUN_QS_SHOTS"))
        return
    DirCreate(dir)
    ps := "Add-Type -AssemblyName System.Windows.Forms, System.Drawing; $b = [System.Windows.Forms.SystemInformation]::VirtualScreen; "
        . "$bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height; $g = [System.Drawing.Graphics]::FromImage($bmp); "
        . "$g.CopyFromScreen($b.Left, $b.Top, 0, 0, $bmp.Size); $bmp.Save('" dir "\" name ".png')"
    try RunWait('powershell.exe -NoProfile -Command "' ps '"', , "Hide")
}

; Closes the round's new tab whatever it shows, with Ctrl+W as a user does: a tab left at Home would be the folder Explorer shows
; for the rounds after it (#646: "dialog opens" and the extract windows then failed too). The first tab (Folder A) is never closed
CloseNewTabs(name, n) {
    title := ""
    Loop 3 {
        try title := WinGetTitle(Explorer)
        catch
            break
        if (!RegExMatch(title, "i)\bmore tabs?\b") || RegExMatch(title, "i)^Folder A\b"))
            break
        WinActivate(Explorer)
        if !WinWaitActive(Explorer, , 3)
            break
        Send("^w")
        start := A_TickCount
        while (A_TickCount - start < 2000 && WinGetTitle(Explorer) == title)
            Sleep(50)
    }
    try title := WinGetTitle(Explorer)
    if RegExMatch(title, "i)\bmore tabs?\b")
        Say("INFO " name " " n ": a second tab is still open (title '" title "')")
    Sleep(800)
}

; A tab round's failure with what it needs to be told apart: every new line of ALTRun's log (an error isn't a QuickSwitch line),
; the dialog's address, Explorer's title and tabs, and the windows front to back
TabFail(name, n, why, logSize := -1) {
    Fail(name, n, why)
    if (logSize >= 0)
        for line in StrSplit(Trim(LogSince(logSize), "`r`n"), "`n", "`r")
            Say("     log: " line)
    address := ""
    try {
        for ctl in WinGetControls(Dialog)
            if (InStr(ctl, "ToolbarWindow32") = 1 && InStr(ControlGetText(ctl, Dialog), ":"))
                address .= (address = "" ? "" : " | ") ControlGetText(ctl, Dialog)
    }
    Say("     dialog: " address)
    tabs := ""
    for each in ExplorerTabs._Tabs(Explorer)
        tabs .= (tabs = "" ? "" : " | ") ExplorerTabs._Path(Explorer, each.Tab)
    shown := ""
    try shown := ExplorerTabs.CurrentItem(Explorer).Document.Folder.Self.Path
    Say("     Explorer: '" WinGetTitle(Explorer) "', tabs " tabs ", shown " shown)
    answered := DllCall("SendMessageTimeoutW", "Ptr", AppWindow, "UInt", 0, "Ptr", 0, "Ptr", 0, "UInt", 2, "UInt", 2000, "Ptr*", 0, "Ptr")   ; WM_NULL, SMTO_ABORTIFHUNG
    Say("     ALTRun running: " (ProcessExist(AppPid) ? "yes" : "no") ", answers messages: " (answered ? "yes" : "no (busy or hung)")
        . ", hung: " (DllCall("IsHungAppWindow", "Ptr", AppWindow) ? "yes" : "no"))
    lines := StrSplit(Trim(LogSince(0), "`r`n"), "`n", "`r")                ; where ALTRun got to: the end of its log
    Loop Min(25, lines.Length)
        Say("     log end: " lines[lines.Length - Min(25, lines.Length) + A_Index])
    for hwnd in WinGetList()
        try Say("     window: " Describe(hwnd) " | " WinGetTitle(hwnd))
}

; AutoSwitchOnOpen: Explorer at Folder A behind a window of this check (not a file manager), then a new Open dialog opens at
; Start: it jumps to Folder A within 5 s, as it opens. The dialog is closed again
OpenRound(n) {
    static first := "", second := ""
    name := "dialog opens"
    if !IsObject(first)
        first := Gui("", "QuickSwitchCheck first"), second := Gui("", "QuickSwitchCheck second")
    if !ToFront(Explorer)                                                   ; Explorer: the file manager used last
        return Fail(name, n, "Explorer didn't come to the front")
    ; Two windows of this check one after the other: the first comes from Explorer (ALTRun counts a switch from a file manager), the
    ; second from the first (not from a file manager any more), so AutoSwitch alone wouldn't jump the dialog that opens next
    for window in [first, second] {
        window.Show("w300 h100")
        if !WinWaitActive("ahk_id " window.Hwnd, , 3)
            return Fail(name, n, "a window of this check didn't come to the front")
        Sleep(400)
    }
    helper := A_Temp "\QuickSwitchCheckOpen.ahk"
    try FileDelete(helper)
    FileAppend('#NoTrayIcon`nFileSelect(, "' Demo '\Start", "Open on open")`n', helper, "UTF-8")
    logSize := LogLength()
    start := A_TickCount
    Run('"' A_AhkPath '" "' helper '"', , , &pid)
    opened := WinWait("Open on open ahk_class #32770 ahk_pid " pid, , 10)
    try {
        if !opened
            return Fail(name, n, "the dialog didn't open")
        while (A_TickCount - start < 5000 && !ShowsFolder("Folder A", opened))
            Sleep(20)
        if !ShowsFolder("Folder A", opened)
            return Fail(name, n, "the new dialog didn't jump to Folder A" (ShowsFolder("Start", opened) ? " (still at Start)" : ""), logSize)
        if !InStr(LogSince(logSize), "QuickSwitch: a dialog opened")             ; the jump came from AutoSwitchOnOpen, not from AutoSwitch
            return Fail(name, n, "it jumped, but not because the dialog opened (no 'a dialog opened' in ALTRun's log)", logSize)
        Say("PASS " name " " n ": jumped as it opened in " (A_TickCount - start) " ms")
    } finally {
        first.Hide(), second.Hide()
        if opened
            try WinClose(opened)
        if (pid && ProcessWaitClose(pid, 3))
            try ProcessClose(pid)
        Sleep(300)
    }
}

; An extract window (#609) of 7-Zip (7zG x -ad) or WinRAR (Alt+E in its main window), opened with Explorer at Folder A used last:
; no jump by itself (AutoSwitch and AutoSwitchOnOpen are on), Ctrl+G fills Folder A into the destination box (Edit1 in both) without
; extracting. Skipped when the program isn't installed
ExtractRound(program) {
    name := "extract " program
    sevenZip := A_ProgramFiles "\7-Zip", winRar := A_ProgramFiles "\WinRAR\WinRAR.exe"
    if !FileExist(sevenZip "\7z.exe")
        return Say("SKIP " name ": no 7-Zip to make the archive")
    if (program = "WinRAR" && !FileExist(winRar))
        return Say("SKIP " name ": WinRAR isn't installed")
    archive := Demo "\test.zip", target := Demo "\Folder A\"
    if !FileExist(archive) {
        FileAppend("text", Demo "\Start\a.txt")
        RunWait('"' sevenZip '\7z.exe" a "' archive '" "' Demo '\Start\a.txt"', , "Hide")
    }
    if !ToFront(Explorer)                                                   ; Explorer: the file manager used last
        return Fail(name, 1, "Explorer didn't come to the front")
    logSize := LogLength(), pids := []
    try {
        if (program = "7-Zip") {
            Run('"' sevenZip '\7zG.exe" x "' archive '" -o"' Demo '\Start" -ad', Demo, , &pid), pids.Push(pid)
            window := WinWait("ahk_class #32770 ahk_pid " pid, , 10)
        } else {
            Run('"' winRar '" "' archive '"', Demo, , &pid), pids.Push(pid)
            if !(main := WinWait("ahk_class WinRarWindow ahk_pid " pid, , 20))
                return Fail(name, 1, "WinRAR's main window didn't open")
            WinActivate(main)
            if !WinWaitActive(main, , 3)
                return Fail(name, 1, "WinRAR's main window didn't come to the front")
            Sleep(500)
            Send("!e")                                                      ; Extract To
            window := WinWait("ahk_class #32770 ahk_pid " pid, , 10)
        }
        if !window {
            Windows()
            return Fail(name, 1, "the extract window didn't open")
        }
        Sleep(300)
        before := box()
        Say("INFO " name ": " WinGetTitle(window) ", destination [" before "]")
        Sleep(1500)                                                         ; AutoSwitchOnOpen jumps a new dialog within a few hundred ms
        if (box() != before)
            return Fail(name, 1, "the destination changed by itself as the window opened: [" box() "]", logSize)
        ToFront(Explorer)                                                   ; a switch from Explorer: AutoSwitch must leave it alone too
        WinActivate(window)
        if !WinWaitActive(window, , 3)
            return Fail(name, 1, "the extract window didn't come back to the front")
        Sleep(1500)
        if (box() != before)
            return Fail(name, 1, "the destination changed on a switch from Explorer: [" box() "]", logSize)
        Say("PASS " name ": no jump by itself")
        start := A_TickCount
        SendLevel(1)                                                        ; hook hotkeys ignore other scripts' keys at send level 0
        SendEvent("^g")
        SendLevel(0)
        while (A_TickCount - start < 3000 && box() != target)
            Sleep(20)
        if (box() != target)
            return Fail(name " ctrl+g", 1, "the destination box has [" box() "], not [" target "]", logSize)
        filledMs := A_TickCount - start
        Sleep(1000)                                                         ; extracting would close the window or write a.txt
        if !WinExist(window)
            return Fail(name " ctrl+g", 1, "the extract window closed: Ctrl+G must not start extracting", logSize)
        if FileExist(target "a.txt")
            return Fail(name " ctrl+g", 1, "a.txt was extracted into Folder A", logSize)
        Say("PASS " name " ctrl+g: filled the destination in " filledMs " ms, still open, nothing extracted")
        historyPicked()
    } finally {
        for pid in pids
            try ProcessClose(pid)
        Sleep(300)
    }

    box() {                                                                 ; the destination box: Edit1 in both programs
        try return ControlGetText("Edit1", window)
        return ""
    }

    ; A destination picked from the box's history list first: on OK 7-Zip reads the list's selected item before the box's text
    ; (CExtractDialog::OnOK in ExtractDialog.cpp), so after Ctrl+G no item may be left selected, or it extracts to the picked folder.
    ; Clicks OK: the archive is extracted, into Folder A only if the jump wins; what was extracted is deleted again for the rounds after
    historyPicked() {
        hname := name " history picked", picked := Demo "\Start\Picked\"
        combo := DllCall("GetParent", "Ptr", ControlGetHwnd("Edit1", window), "Ptr")
        ControlAddItem(picked, combo)
        ControlChooseIndex(ControlGetItems(combo).Length, combo)            ; as the user choosing it: CB_SETCURSEL + CBN_SELCHANGE
        Sleep(300)
        Say("INFO " hname ": before Ctrl+G box [" box() "], selected item " ControlGetIndex(combo))
        WinActivate(window), WinWaitActive(window, , 3)
        start := A_TickCount
        SendLevel(1)
        SendEvent("^g")
        SendLevel(0)
        while (A_TickCount - start < 3000 && box() != target)
            Sleep(20)
        Say("INFO " hname ": after Ctrl+G box [" box() "], selected item " ControlGetIndex(combo))
        PostMessage(0x0111, 1, 0, , window)                                 ; WM_COMMAND IDOK: extract
        if !WinWaitClose(window, , 15)
            return Fail(hname, 1, "the extract window didn't close after OK", logSize)
        start := A_TickCount                                                ; the window closes before the file is extracted (missed twice on Windows CI, 12-26)
        while ((inTarget := found(target)) = "" && (inPicked := found(picked)) = "" && A_TickCount - start < 5000)
            Sleep(50)
        inPicked := found(picked)
        for extracted in [inTarget, inPicked]
            if (extracted != "") {
                try FileDelete(extracted)
                SplitPath(extracted, , &dir)
                if (dir "\" != target && dir "\" != picked)                 ; a folder 7-Zip made for the archive's name
                    try DirDelete(dir, true)
            }
        try DirDelete(picked, true)
        if (inPicked != "")
            return Fail(hname, 1, "a.txt was extracted into the picked history folder [" inPicked "], not Folder A", logSize)
        if (inTarget = "")
            return Fail(hname, 1, "a.txt wasn't extracted into Folder A", logSize)
        Say("PASS " hname ": extracted into Folder A [" inTarget "]")
    }

    found(folder) {                                                         ; a.txt in folder or a subfolder (7-Zip may add the archive's name), "" if none
        if DirExist(folder)
            loop files folder "a.txt", "R"
                return A_LoopFileFullPath
        return ""
    }
}

; The dialog maximized and restored again (#693): Windows sends no MOVESIZE events then, the panel must still follow within 2 s.
; Maximized there is no room for the list: only the search box, over the middle of the title bar (neither end covered); restored,
; the panel is back where it was
MaximizeRound(n) {
    name := "maximize"
    WinActivate(Dialog)
    if !WinWaitActive(Dialog, , 3)
        return Fail(name, n, "the dialog didn't come to the front")
    before := WaitPanel((p) => true, 3000)
    if !IsObject(before)
        return Fail(name, n, "the folder panel isn't shown")
    logSize := LogLength()
    try {
        WinMaximize(Dialog)
        start := A_TickCount
        WinGetPos(&dx, &dy, &dw, , Dialog)                                 ; with the invisible borders: a little outside the screen
        over := WaitPanel((p) => p.Y <= dy + 20 && p.X >= dx + 100 && p.X + p.W <= dx + dw - 100, 2000)
        if !IsObject(over)
            return Fail(name, n, "maximized (" dx "," dy " " dw " wide), the panel isn't over the middle of the title bar: " PanelText(WaitPanel((p) => true, 0)), logSize)
        Say("PASS " name " " n ": over the middle of the title bar after " (A_TickCount - start) " ms (" PanelText(over) ")")
    } finally WinRestore(Dialog)
    start := A_TickCount
    back := WaitPanel((p) => Abs(p.X - before.X) <= 2 && Abs(p.Y - before.Y) <= 2 && Abs(p.W - before.W) <= 2, 2000)
    if !IsObject(back)
        return Fail(name, n, "restored, the panel isn't back at " PanelText(before) ": " PanelText(WaitPanel((p) => true, 0)), logSize)
    Say("PASS " name " restore " n ": the panel back after " (A_TickCount - start) " ms")
}

; A search in the folder panel and its first row chosen (how: "enter" / "click" = a file, "folder" = a folder with Enter, "at once" = that,
; with Enter right after the last letter: it jumped to the first folder listed before the search), see the top.
; (#1010's error didn't come here before its fix either, 15 rounds on Windows CI: the unit test QuickSwitchPanelHiddenAfterJump has it)
SearchRound(how, n, program := "") {
    name := "panel search " how (program = "" ? "" : " in " program), isFolder := how = "folder" || how = "at once"
    wanted := isFolder ? "Sample folder" : "Panel sample.txt", target := isFolder ? wanted : "Folder A"
    if !BackToStart(program != "")
        return Fail(name, n, "couldn't send the dialog back to Start")
    if !IsObject(WaitPanel((p) => true, 3000))
        return Fail(name, n, "the folder panel isn't shown")
    panel := WinExist("ALTRun Quick Switch ahk_pid " AppPid)
    logSize := LogLength()
    try {
        CoordMode("Mouse", "Screen")
        WinGetClientPos(&px, &py, , , panel)
        ControlGetPos(&ex, &ey, &ew, &eh, "Edit1", panel)
        Click(px + ex + ew // 2, py + ey + eh // 2)
        Sleep(200)
        SendText(wanted)
        start := A_TickCount, rows := ""
        while (how != "at once" && A_TickCount - start < 5000 && !(InStr(rows, wanted) = 1))    ; the first row, the one selected
            Sleep(50), rows := ListViewGetContent(, "SysListView321", panel)
        if (how != "at once" && !(InStr(rows, wanted) = 1))
            return Fail(name, n, "the search didn't list " wanted " first; rows: [" rows "]", logSize)
        if (how = "click") {
            ControlGetPos(&lx, &ly, , , "SysListView321", panel)
            Click(px + lx + 60, py + ly + 10)
        } else
            Send("{Enter}")
    } catch as e
        return Fail(name, n, e.Message " (line " e.Line ")", logSize)
    start := A_TickCount
    while (A_TickCount - start < 5000 && !ShowsFolder(target))
        Sleep(20)
    jumped := ShowsFolder(target), took := A_TickCount - start
    Sleep(1500)                                                             ; the list back as it was, or the error
    logged := LogSince(logSize), text := "?"
    try text := ControlGetText("Edit1", "ALTRun Quick Switch ahk_pid " AppPid)
    if RegExMatch(logged, "Uncaught error[^\r\n]*", &m)
        return Fail(name, n, "ALTRun logged an error: " m[] "`n     jumped: " jumped, logSize)
    if !jumped
        return Fail(name, n, "the dialog didn't go to " target, logSize)
    boxText := "?", expected := isFolder ? "" : wanted
    try boxText := ControlGetText("Edit1", Dialog)
    if (!isFolder && !InStr(logged, "file in the dialog's list: selected in "))
        return Fail(name, n, "the file wasn't selected in the dialog's list", logSize)
    if (boxText != expected && boxText != RegExReplace(expected, "\.txt$"))   ; without the extension when Windows hides them
        return Fail(name, n, "the dialog's file name box has [" boxText "], not [" expected "]", logSize)
    if (program != "" && InStr(logged, "by message") > 0)
        return Fail(name, n, "jumped with the OK command, not through the address bar", logSize)
    if (text != "")
        return Fail(name, n, "no panel with an empty search box afterwards (" (text = "?" ? "no panel" : "[" text "]") ")", logSize)
    hidden := InStr(logged, "Perf: quick switch panel hidden") > 0 ? ", the panel hidden meanwhile" : ""
    Say("PASS " name " " n ": jumped in " took " ms, the search box empty again" hidden)
}

; SearchRound in a new Open dialog of a program with this name
ProgramRound(program, n) {
    global Dialog
    name := "dialog of " program, first := Dialog, pid := 0
    try {
        exe := A_Temp "\" program, helper := A_Temp "\QuickSwitchCheckProgram.ahk"
        FileCopy(A_AhkPath, exe, true)
        try FileDelete(helper)
        FileAppend('#NoTrayIcon`nFileSelect(, "' Demo '\Start", "Open program")`n', helper, "UTF-8")
        logSize := LogLength()
        Run('"' exe '" "' helper '"', , , &pid)
        if !(opened := WinWait("Open program ahk_class #32770 ahk_pid " pid, , 10))
            return Fail(name, n, "the dialog didn't open")
        Dialog := opened
        start := A_TickCount                                                ; AutoSwitchOnOpen: its own jump first
        while (A_TickCount - start < 5000 && !ShowsFolder("Folder A"))
            Sleep(20)
        if !ShowsFolder("Folder A") {
            edits := ""
            for ctl in WinGetControls(Dialog)
                if (InStr(ctl, "Edit") = 1 || InStr(ctl, "ToolbarWindow32") = 1)
                    edits .= " " ctl "[" ControlGetText(ctl, Dialog) "]"
            focus := 0
            try focus := ControlGetClassNN(ControlGetFocus(Dialog))
            Fail(name, n, "the new dialog didn't jump to Folder A as it opened; focus " focus ", in front " Describe(DllCall("GetForegroundWindow", "Ptr")) ", controls" edits, logSize)
            Screenshot("qq-open-" n)
        }
        if (InStr(LogSince(logSize), "by message") > 0)
            return Fail(name, n, "jumped with the OK command as it opened", logSize)
        SearchRound("enter", n, program)
    } catch as e
        Fail(name, n, e.Message " (line " e.Line ")")
    finally {
        Dialog := first
        if pid
            try ProcessClose(pid), ProcessWaitClose(pid, 3)
    }
}

; The shown folder panel's window {X, Y, W, H} once ok(it) is true, within ms; "" when it isn't
WaitPanel(ok, ms) {
    start := A_TickCount
    loop {
        if (panel := WinExist("ALTRun Quick Switch ahk_pid " AppPid)) {
            try {
                WinGetPos(&x, &y, &w, &h, panel)
                if ok(found := {X: x, Y: y, W: w, H: h})
                    return found
            }
        }
        if (A_TickCount - start >= ms)
            return ""
        Sleep(50)
    }
}

PanelText(r) => IsObject(r) ? r.X "," r.Y " " r.W "x" r.H : "no panel"

; How long the panel takes (see the top): ms from the step until the panel is shown (or gone), into PanelTimes
PanelTimingRound(n) {
    static other := ""
    name := "panel timing"
    if !IsObject(other)
        other := Gui("", "QuickSwitchCheck other")
    DllCall("winmm\timeBeginPeriod", "UInt", 1)                             ; Sleep(1) of about 1 ms while waiting, not 15
    SetWinDelay(-1)                                                          ; no 100 ms pause after WinActivate counted in the times
    try {
        logSize := LogLength(), times := []
        WinActivate(Explorer)                                                ; dialog -> Explorer: hidden
        start := Ms()
        if !WinWaitActive(Explorer, , 3)
            return Fail(name, n, "Explorer didn't come to the front")
        if !PanelTime(times, "hide (to Explorer)", start, false)
            return Fail(name, n, "the panel stayed when Explorer came to the front", logSize)
        Sleep(400)
        start := Ms()                                                        ; Explorer -> dialog: AutoSwitch jumps, then the panel
        WinActivate(Dialog)
        if !PanelTime(times, "show (from Explorer)", start, true)
            return Fail(name, n, "no panel after switching from Explorer", logSize)
        Sleep(400)
        start := Ms()
        other.Show("w300 h100")                                              ; dialog -> a window that isn't a file manager
        if !WinWaitActive("ahk_id " other.Hwnd, , 3)
            return Fail(name, n, "a window of this check didn't come to the front")
        if !PanelTime(times, "hide (to another window)", start, false)
            return Fail(name, n, "the panel stayed when another window came to the front", logSize)
        Sleep(400)
        start := Ms()                                                        ; that window -> dialog: no AutoSwitch
        WinActivate(Dialog)
        if !PanelTime(times, "show (from another window)", start, true)
            return Fail(name, n, "no panel after switching from another window", logSize)
        other.Hide()
        Sleep(400)
        helper := A_Temp "\QuickSwitchCheckTiming.ahk"                        ; a new dialog: opened, then closed
        try FileDelete(helper)
        FileAppend('#NoTrayIcon`nFileSelect(, "' Demo '\Start", "Open timing")`n', helper, "UTF-8")
        Run('"' A_AhkPath '" "' helper '"', , , &pid)
        opened := 0, start := Ms()
        while (!opened && Ms() - start < 10000)
            opened := WinExist("Open timing ahk_class #32770 ahk_pid " pid), Sleep(1)
        try {
            if !opened
                return Fail(name, n, "the new dialog didn't open")
            if !PanelTime(times, "show (new dialog)", Ms(), true)
                return Fail(name, n, "no panel for the new dialog", logSize)
            Sleep(400)
            panel := WinExist("ALTRun Quick Switch ahk_pid " AppPid)         ; this dialog's panel: closed, the dialog behind it comes to
            start := Ms(), closeLog := LogLength()                           ; the front and gets a panel of its own
            WinClose(opened)
            ; The panel may go straight to the dialog behind: the same window, kept and shown again (QuickSwitchPanel.HidePanel), never
            ; seen hidden (3 runs failed on it, 12-16 / 12-17). Then a panel shown since the close counts: the closed dialog gets none
            movedOn := () => !WinExist("ahk_id " opened) && RegExMatch(LogSince(closeLog), "Perf: quick switch panel shown ")
            if !PanelTime(times, "hide (dialog closed)", start, false, panel, movedOn)
                return Fail(name, n, "the panel stayed when the dialog was closed", logSize)
        } finally {
            if (pid && ProcessWaitClose(pid, 3))                             ; still running after 3 s (returns its PID)
                try ProcessClose(pid)
        }
        text := ""
        for t in times
            text .= (text = "" ? "" : ", ") t.What " " t.Ms
        Say("INFO " name " " n ": " text " ms")
        for line in StrSplit(Trim(LogSince(logSize), "`r`n"), "`n", "`r")   ; where ALTRun's time went
            if RegExMatch(line, "Perf: (slow )?quick switch")
                Say("     " line)
    } finally {
        other.Hide()
        DllCall("winmm\timeEndPeriod", "UInt", 1)
        SetWinDelay(100)
    }
}

; Waits (3 s at most) for the panel to be shown (shown = true) or gone (that panel window, when given); adds {What, Ms} to times and
; PanelTimes; false when it didn't
PanelTime(times, what, start, shown, panel := 0, done := "") {             ; done: another way the step counts as done
    while ((WinExist(panel ? "ALTRun Quick Switch ahk_id " panel : "ALTRun Quick Switch ahk_pid " AppPid) != 0) != shown && !(done && done())) {
        if (Ms() - start >= 3000)
            return false
        Sleep(1)
    }
    took := Round(Ms() - start)
    times.Push({What: what, Ms: took})
    if !PanelTimes.Has(what)
        PanelTimes[what] := []
    PanelTimes[what].Push(took)
    return true
}

PanelTimingSummary() {
    for what, list in PanelTimes {
        sorted := list.Clone()
        Loop sorted.Length - 1 {                                             ; a few numbers: insertion sort
            i := A_Index + 1, v := sorted[i]
            while (i > 1 && sorted[i - 1] > v)
                sorted[i] := sorted[i - 1], i--
            sorted[i] := v
        }
        Say(Format("INFO panel timing {}: median {} ms, max {} ms ({} rounds)", what, sorted[(sorted.Length + 1) // 2], sorted[sorted.Length], sorted.Length))
    }
}

; High-resolution milliseconds (QueryPerformanceCounter)
Ms() {
    static freq := 0
    if !freq
        DllCall("QueryPerformanceFrequency", "Int64*", &freq)
    DllCall("QueryPerformanceCounter", "Int64*", &now := 0)
    return now * 1000 / freq
}

; The panel's ☆ menu (how: "click" on the star, or "alt+down" in the search box), closed with Esc: the dialog is in front again
MenuRound(how, n) {
    name := "menu " how " + esc"
    popup := OpenStarMenu(name, n, how)
    if !popup
        return
    before := DllCall("GetForegroundWindow", "Ptr")                         ; with the menu open: ALTRun's hidden window, the menu's owner
    logSize := LogLength()
    Send("{Esc}")
    start := A_TickCount
    ; Every window that comes to the front after Esc, with the time, until the dialog does (at most 2 s): when it doesn't,
    ; this shows which window kept the front and whether the dialog came back late or not at all
    front := -1, trace := "", closed := -1
    while (A_TickCount - start < 2000) {
        if (closed < 0 && !WinExist("ahk_id " popup))
            closed := A_TickCount - start
        now := DllCall("GetForegroundWindow", "Ptr")
        if (now != front)
            front := now, trace .= "`n       " (A_TickCount - start) " ms: " Describe(front)
        if (front = Dialog && closed >= 0)
            break
        Sleep(10)
    }
    if (front != Dialog)
        return Fail(name, n, "after Esc the window in front is " Describe(front) ", not the dialog`n     before Esc: " Describe(before)
            . "`n     menu closed: " (closed < 0 ? "no" : "after " closed " ms") "`n     in front after Esc:" trace, logSize)
    Say("PASS " name " " n ": the dialog is in front again after " (A_TickCount - start) " ms")
    Sleep(300)                                                              ; a click on the star right after the menu closed doesn't open it again
}

; The ☆ menu of the dialog's folder panel, opened with a click on the star or with Alt+↓ in the panel's search box: the menu's
; window, or 0 (the round failed)
OpenStarMenu(name, n, how := "click") {
    WinActivate(Dialog)
    if !WinWaitActive(Dialog, , 3)
        return (Fail(name, n, "the dialog didn't come to the front"), 0)
    panel := 0
    start := A_TickCount
    while (!panel && A_TickCount - start < 3000)
        panel := WinExist("ALTRun Quick Switch ahk_pid " AppPid), Sleep(50)
    if !panel
        return (Fail(name, n, "the folder panel isn't shown"), 0)
    star := "", panelW := 0
    WinGetClientPos(&px, &py, &panelW, , panel)
    for ctl in WinGetControls(panel)                                        ; the star: the small Static furthest right (left: the search icon; the full-width one is the line)
        if (InStr(ctl, "Static") = 1) {
            ControlGetPos(&cx, &cy, &cw, &ch, ctl, panel)
            if (cw < panelW // 4 && !(IsObject(star) && star.Left > cx))
                star := {X: px + cx + cw // 2, Y: py + cy + ch // 2, Left: cx}
        }
    if !IsObject(star)
        return (Fail(name, n, "no star button in the panel"), 0)
    CoordMode("Mouse", "Screen")
    if (how = "click")
        Click(star.X, star.Y)
    else {
        ControlGetPos(&ex, &ey, &ew, &eh, "Edit1", panel)                   ; click into the panel's search box, then Alt+↓
        Click(px + ex + ew // 2, py + ey + eh // 2)
        Sleep(200)
        Send("!{Down}")
    }
    popup := WinWait("ahk_class #32768", , 3)
    if !popup
        Fail(name, n, "the menu didn't open")
    return popup
}

; The ☆ menu's last item, "Edit favorites" (chosen with ↑ Enter): Preferences must open, in front. Its WM_COMMAND used to arrive
; after the menu object was freed, so the item did nothing
MenuEditRound(n) {
    name := "menu edit favorites"
    if !OpenStarMenu(name, n)
        return
    Send("{Up}{Enter}")
    prefs := WinWait("ALTRun Preferences ahk_pid " AppPid, , 5)
    if !prefs
        return Fail(name, n, "Preferences didn't open; in front: " Describe(DllCall("GetForegroundWindow", "Ptr")))
    inFront := WinWaitActive(prefs, , 3)
    front := DllCall("GetForegroundWindow", "Ptr")
    WinClose(prefs)                                                         ; nothing was changed: it closes without asking
    if !WinWaitClose(prefs, , 3)
        try WinKill(prefs)
    if !inFront
        return Fail(name, n, "Preferences opened, but the window in front is " Describe(front))
    Say("PASS " name " " n ": Preferences opened in front")
}

; A window for the failure messages: its handle, class, process and whose it is (ALTRun's hidden main window, this check, ...)
Describe(hwnd) {
    if !hwnd
        return "none"
    prev := DetectHiddenWindows(true)
    try {
        pid := WinGetPID(hwnd)
        whose := hwnd = Dialog ? "the dialog" : hwnd = Explorer ? "Explorer" : hwnd = AppWindow ? "ALTRun's hidden main window"
            : pid = AppPid ? "ALTRun" : pid = DialogPid ? "the dialog's script" : pid = ProcessExist() ? "this check" : WinGetProcessName(hwnd)
        text := Format("0x{:X} {} of pid {} ({}{})", hwnd, WinGetClass(hwnd), pid, whose, DllCall("IsWindowVisible", "Ptr", hwnd) ? "" : ", hidden")
    } catch
        text := Format("0x{:X} (gone)", hwnd)
    DetectHiddenWindows(prev)
    return text
}

Fail(method, n, why, logSize := -1) {
    global Failures
    Failures++
    Say("FAIL " method " " n ": " why)
    if (logSize >= 0)                                                       ; every line: what kept ALTRun busy shows too (Perf: slow ...)
        for line in StrSplit(Trim(LogSince(logSize), "`r`n"), "`n", "`r")
            Say("     " line)
}

; Puts the Start folder into the file name box and presses Enter: the dialog goes there. notify: tells the dialog of the new text and sends
; the OK command instead of Enter (as FileDialogs._JumpByMessage); after a jump through the address bar Enter alone left it there (5 of 5)
BackToStart(notify := false) {
    if !ToFront(Dialog)
        return false
    try ControlSetText(Demo "\Start", "Edit1", Dialog)
    catch
        return false
    if notify {
        combo := DllCall("GetDlgItem", "Ptr", DllCall("GetDlgItem", "Ptr", Dialog, "Int", 1148, "Ptr"), "Int", 1148, "Ptr")
        SendMessage(0x111, 5 << 16 | 1148, combo, DllCall("GetParent", "Ptr", combo, "Ptr"))   ; CBN_EDITCHANGE
        PostMessage(0x111, 1, DllCall("GetDlgItem", "Ptr", Dialog, "Int", 1, "Ptr"), Dialog)   ; IDOK
    } else
        ControlSend("{Enter}", "Edit1", Dialog)
    start := A_TickCount
    while (A_TickCount - start < 3000 && !ShowsFolder("Start"))
        Sleep(20)
    return ShowsFolder("Start")
}

; The dialog's address bar (a ToolbarWindow32 "Address: ...") shows the folder
ShowsFolder(name, window := 0) {      ; window: the dialog, the global Dialog when 0 (names don't differ by case alone: AutoHotkey ignores case)
    window := window ? window : Dialog
    try {
        for ctl in WinGetControls(window)
            if (InStr(ctl, "ToolbarWindow32") = 1 && RegExMatch(ControlGetText(ctl, window), "\Q" name "\E$"))
                return true
    }
    return false
}

; The visible top-level windows, to see what is there when something didn't appear
Windows() {
    for hwnd in WinGetList()
        try Say("     window: " WinGetClass(hwnd) " | " WinGetTitle(hwnd) " | " WinGetProcessName(hwnd))
}

LogLength() => FileExist(LogFile) ? FileGetSize(LogFile) : 0

LogSince(size) {
    try {
        f := FileOpen(LogFile, "r", "UTF-8")                                 ; shared: ALTRun keeps it open for writing ("-w" would refuse that)
        f.Pos := size
        text := f.Read()
        f.Close()
        return text
    }
    return ""
}

TearDown() {
    if Failures {                                                           ; what ALTRun did up to the end (a check that took long shows as "Perf: slow")
        lines := StrSplit(Trim(LogSince(0), "`r`n"), "`n", "`r")
        Loop Min(40, lines.Length)
            Say("     final log: " lines[lines.Length - Min(40, lines.Length) + A_Index])
        if (shots := EnvGet("ALTRUN_QS_SHOTS"))                             ; all of it with the screenshots: a round can fail for something before it
            try DirCreate(shots), FileCopy(LogFile, shots "\ALTRun.log", true)
    }
    try WinClose(Dialog)
    if DialogPid && ProcessWaitClose(DialogPid, 3)
        try ProcessClose(DialogPid)
    try WinClose(Explorer)
    if AppPid {
        DetectHiddenWindows(true)
        try WinClose("ahk_class AutoHotkey ahk_pid " AppPid)
        if ProcessWaitClose(AppPid, 10)
            try ProcessClose(AppPid)
    }
}
