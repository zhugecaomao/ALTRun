;===============================================================================
; TypeToSearchListCheck.ahk - Type to Search in standard lists, typed for real on a Windows desktop (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Run by .github/workflows/list-views.yml; also works on your own PC (it types into its own windows for half a minute and starts its
; own copy of ALTRun from <appDir> with settings of its own: Extensions.TypeToSearch.StandardLists on, one window excluded). The lists
; are in another process, as in real use:
;   list       typing "ja" in a list opens the search window on its rows with "ja" in the box (the second key typed while it opens
;              isn't lost); Enter selects JAVA_HOME in that list
;   excluded   in a window of StandardListsExclude the key stays with the list: no search window, the list's own typing selects Zeta
; Each is tried Rounds times. Prints one line per round (PASS / FAIL) and ALTRun's log on failure; the exit code is the number of
; failed rounds.
;
;   AutoHotkey64.exe TypeToSearchListCheck.ahk <appDir> [rounds]       appDir: a copy of the repository (ALTRun.ahk, Lib, Src, Resources)
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Include ..\..\Lib\JSON.ahk

global AppDir := A_Args.Length ? A_Args[1] : A_ScriptDir "\..\.."
global Rounds := A_Args.Length > 1 ? Integer(A_Args[2]) : 3
global Work := "C:\TypeToSearchListCheck\work", LogFile := A_Temp "\ALTRun.log"
global Failures := 0, AppPid := 0, Pids := []
OnError(Crashed)
SendLevel(1)                                                                ; ALTRun's keyboard-hook hotkeys ignore keys sent by AutoHotkey at level 0

try {
    Setup()
    listWin := OpenList("TTS list")
    excludedWin := OpenList("TTS excluded")
    Loop Rounds
        TypeInList(listWin, A_Index)
    Loop Rounds
        TypeInExcluded(excludedWin, A_Index)
} catch as setupError {
    Say("FAIL setup: " setupError.Message " (line " setupError.Line ")")
    Failures++
}
TearDown()
Say(Failures ? Failures " round(s) failed" : "all rounds passed")
ExitApp(Failures)

Say(text) => FileAppend(text "`n", "*", "UTF-8")

; An error anywhere: one FAIL line and out, never a message box that would hold the runner until its time limit
Crashed(e, *) {
    Say("FAIL error: " e.Message " (line " e.Line ")")
    TearDown()
    ExitApp(Failures + 1)
}

Setup() {
    global AppPid
    try DirDelete(Work, true)
    DirCreate(Work)
    settings := Map("SchemaVersion", 8
        , "General", Map("Language", "en", "LaunchAtLogin", 0, "CheckForUpdates", 0, "SaveLog", 1, "SendToMenu", 0, "StartMenuShortcut", 0)
        , "Window", Map("ShowTips", 0)
        , "Extensions", Map("TypeToSearch", Map("Enabled", 0, "StandardLists", 1, "StandardListsExclude", ["TTS excluded"])))
    try DirDelete(AppDir "\Data", true)
    DirCreate(AppDir "\Data")
    FileAppend(JSON.Stringify(settings, 4), AppDir "\Data\ALTRun.json", "UTF-8")
    try FileDelete(LogFile)
    Run('"' A_AhkPath '" "' AppDir '\ALTRun.ahk" -Startup', AppDir, , &AppPid)   ; -Startup: no search window
    DetectHiddenWindows(true)
    SetTitleMatchMode(2)
    window := WinWait("ALTRun.ahk ahk_class AutoHotkey ahk_pid " AppPid, , 30)
    DetectHiddenWindows(false)
    if !window
        throw Error("ALTRun didn't start")
    Sleep(5000)                                                             ; start-up done (hotkeys registered)
    Say("INFO ALTRun pid " AppPid ", " Rounds " round(s) each")
}

; A list in a process of its own (as in real use: ALTRun reads it through memory in that process)
OpenList(title) {
    file := Work "\" StrReplace(title, " ", "_") ".ahk"
    FileAppend('#NoTrayIcon`n#SingleInstance Off`ng := Gui("+AlwaysOnTop", "' title '")`nlv := g.AddListView("w400 r8", ["Name", "Value"])`n'
        . 'for row in [["Path", "C:\Windows"], ["TEMP", "C:\Temp"], ["JAVA_HOME", "C:\Java"], ["OneDrive", "C:\OneDrive"], ["Zeta", "z"]]`n'
        . '    lv.Add(, row*)`ng.OnEvent("Close", (*) => ExitApp())`ng.Show("x100 y100")`nSetTimer(() => ExitApp(), -300000)`n', file, "UTF-8")
    Run('"' A_AhkPath '" "' file '"', Work, , &pid)
    Pids.Push(pid)
    if !(hwnd := WinWait(title " ahk_pid " pid, , 10))
        throw Error(title ": the window didn't open")
    return hwnd
}

; The list in front with its first row selected and the focus in it, the search window hidden
FocusList(hwnd) {
    if (search := SearchWindow())
        WinActivate("ahk_id " search), SendInput("{Esc}"), Sleep(500)
    WinActivate("ahk_id " hwnd)
    WinWaitActive("ahk_id " hwnd, , 3)
    ControlFocus("SysListView321", "ahk_id " hwnd)
    SendInput("{Home}")
    Sleep(300)
}

TypeInList(hwnd, n) {
    FocusList(hwnd)
    SendInput("ja")
    search := 0, start := A_TickCount
    while (A_TickCount - start < 5000 && !(search := SearchWindow()))
        Sleep(100)
    text := ""
    if search {
        Sleep(800)
        try text := ControlGetText("Edit1", "ahk_id " search)
    }
    if (!search || text != "ja")
        return Result("list", n, false, search ? 'box "' text '", expected "ja"' : "no search window in 5 s")
    SendInput("{Enter}")
    Sleep(1000)
    row := Selected(hwnd)
    Result("list", n, row = 2 && WinActive("ahk_id " hwnd), "selected row " row " (JAVA_HOME = 2), list in front " (WinActive("ahk_id " hwnd) ? 1 : 0))
}

TypeInExcluded(hwnd, n) {
    FocusList(hwnd)
    SendInput("z")
    Sleep(1500)
    search := SearchWindow(), row := Selected(hwnd)
    Result("excluded", n, !search && row = 4, "search window " (search ? "shown" : "not shown") ", selected row " row " (Zeta = 4)")
}

; ALTRun's visible window in front (the search window), or 0
SearchWindow() {
    return WinActive("ahk_class AutoHotkeyGUI ahk_pid " AppPid)
}

; The first selected row (0-based) of the window's list, -1 for none: LVM_GETNEXTITEM with LVNI_SELECTED needs no memory in its process
Selected(hwnd) {
    try return SendMessage(0x100C, -1, 2, "SysListView321", "ahk_id " hwnd) << 32 >> 32
    return -2
}

Result(name, n, ok, detail) {
    global Failures
    Say((ok ? "PASS " : "FAIL ") name " " n ": " detail)
    if !ok {
        Failures++
        try Loop Read LogFile
            if RegExMatch(A_LoopReadLine, "TypeToSearch|ListSearch|SearchWindow: (show|hide)")
                Say("    log: " A_LoopReadLine)
    }
}

TearDown() {
    if AppPid
        try ProcessClose(AppPid)
    for pid in Pids
        try ProcessClose(pid)
}
