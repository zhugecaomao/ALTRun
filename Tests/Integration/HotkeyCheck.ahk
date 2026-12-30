;===============================================================================
; HotkeyCheck.ahk - custom hotkeys that run a custom command ("custom:<Id>") or a script ("script:<file name>"), pressed for real on a
; Windows desktop (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Run by .github/workflows/hotkeys.yml; also works on your own PC (it takes over the keyboard for half a minute and starts its own
; copy of ALTRun from <appDir> with settings of its own). The commands write marker files with cmd.exe, so the check only looks at
; what ALTRun is responsible for:
;   plain       Ctrl+Alt+F9 runs a command without {query}: its marker is written
;   selection   Ctrl+Alt+F10 runs a {query} command while text is selected in a window of this script: the marker holds that
;               text, and the clipboard is what it was before (ALTRun copies the selection with Ctrl+C and puts the clipboard back)
;   deleted     Ctrl+Alt+F11 points to a command that doesn't exist: nothing runs, ALTRun's log says so
;   script      Ctrl+Alt+F12 runs a script with "@altrun.selection Text" (in <appDir>\Scripts) while text is selected: the script writes
;               its first argument to its marker, so the marker holds that text, and the clipboard is what it was before
;   alt         double-tap left Alt (DoubleTap = LAlt, #501) over a window with a menu bar: the search window shows; after Esc the
;               window isn't left in menu mode (a lone Alt opens its menu bar, the second tap closes it again)
;   alt-once    one Alt tap doesn't show the search window
;   alt-space   Alt+Space (the main hotkey) shows it, a lone Alt tap right after doesn't toggle it again
;   alt-in-box  a lone Alt pressed on the keyboard (keybd_event) in the search window doesn't start the keyboard mode of its system
;               menu: typing still reaches the box (in that mode F2 / Enter / Esc did nothing and the first letter was lost)
;   enter-live  a script with live results that takes 0.4 s (#1016): with the results for "lv 10m" listed, " Tea" typed and Enter pressed at
;               once runs the row for "10m Tea"; Enter right after "lv " runs nothing. No lone Alt after its Alt+Space, so the first
;               game round, a double-tap, also checks that this Alt+Space isn't taken for an Alt still held
;   snippet-keys typing ;kk in the first box of a form expands the snippet "one{tab}two{enter}": one, Tab to the second box, two, and
;               Enter presses the form's default button (#591)
;   game        double-tap left Alt over a window that hides the pointer and keeps the mouse in it, as a game turning its view does
;               (DoubleTapNotInGames, on by default): the search window doesn't show, ALTRun's log says why. It holds the mouse: after
;               the others that use the menu window
;   ctrl        (ALTRun restarted with DoubleTap = LCtrl) two left Ctrl taps from the keyboard (keybd_event) show the search window
;   ctrl-click  Ctrl+click twice in a row, as when picking files one by one in Explorer, doesn't show it: the clicks are other keys
;   win         (the same ALTRun has SingleTap = LWin, #943) one tap of left Win from the keyboard shows the search window, and it
;               stays in front (the Start menu didn't open and take the focus)
;   win-r       Win+R still opens the Run dialog, and doesn't show the search window
;   win-held    left Win held for 0.8 s, repeating as a held key does, and let go alone doesn't show it (ALTRun opens the Start
;               menu then, with Ctrl+Esc: said in the line, not checked, as a runner may have no Start menu)
; Each is tried Rounds times. Prints one line per round (PASS / FAIL) and ALTRun's log on failure; the exit code is the number of
; failed rounds.
;
;   AutoHotkey64.exe HotkeyCheck.ahk <appDir> [rounds]       appDir: a copy of the repository (ALTRun.ahk, Lib, Src, Resources)
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Warn All, StdOut
#Include ..\..\Lib\JSON.ahk

global AppDir := A_Args.Length ? A_Args[1] : A_ScriptDir "\..\.."
global Rounds := A_Args.Length > 1 ? Integer(A_Args[2]) : 3
global Work := "C:\HotkeyCheck\work", LogFile := A_Temp "\ALTRun.log"
global PlainMarker := Work "\plain.txt", QueryMarker := Work "\query.txt", ScriptMarker := Work "\script.txt", LiveMarker := Work "\live.txt"
global ScriptsDir := AppDir "\Scripts"                                    ; a portable copy (its folder is writable): the Scripts folder is in it
global Failures := 0, AppPid := 0, Source := "", SourceEdit := "", MenuPid := 0, MenuWin := 0
global Form := "", FormA := "", FormB := "", FormSubmitted := 0
global GamePid := 0, GameWin := 0, Settings := ""
OnError(Crashed)

try {
    Setup()
    Loop Rounds
        Plain(A_Index)
    Loop Rounds
        Selection(A_Index)
    Loop Rounds
        Deleted(A_Index)
    Loop Rounds
        ScriptSelection(A_Index)
    Loop Rounds
        DoubleTapAlt(A_Index)
    Loop Rounds
        SingleAlt(A_Index)
    Loop Rounds
        AltSpaceThenAlt(A_Index)
    Loop Rounds
        AltInBox(A_Index)
    Loop Rounds
        EnterLive(A_Index)
    Loop Rounds
        SnippetKeys(A_Index)
    Loop Rounds
        GameTap(A_Index)
    CtrlSetup()
    Loop Rounds
        DoubleTapCtrl(A_Index)
    Loop Rounds
        CtrlClick(A_Index)
    Loop Rounds
        WinTap(A_Index)
    Loop Rounds
        WinR(A_Index)
    Loop Rounds
        WinHeld(A_Index)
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
    global Source, SourceEdit, MenuPid, MenuWin, Form, FormA, FormB, Settings
    try DirDelete(Work, true)
    DirCreate(Work)
    cmd := A_WinDir "\System32\cmd.exe"                                     ; full paths: nothing depends on the working folder
    Settings := Map("SchemaVersion", 7
        , "General", Map("Language", "en", "LaunchAtLogin", 0, "CheckForUpdates", 0, "SaveLog", 1, "SendToMenu", 0, "StartMenuShortcut", 0
            , "DoubleTap", "LAlt")
        , "Window", Map("ShowTips", 0)
        , "CustomCommands", [
            Map("Id", "plain001", "Title", "Write plain marker", "Type", "Command", "Target", cmd, "Arguments", '/c echo plain> "' PlainMarker '"', "Keyword", "")
          , Map("Id", "query001", "Title", "Write query marker", "Type", "Command", "Target", cmd, "Arguments", '/c echo {query}> "' QueryMarker '"', "Keyword", "")]
        , "Hotkeys", [
            Map("Key", "^!F9", "Action", "custom:plain001", "WinTitle", "")
          , Map("Key", "^!F10", "Action", "custom:query001", "WinTitle", "")
          , Map("Key", "^!F11", "Action", "custom:gone0001", "WinTitle", "")
          , Map("Key", "^!F12", "Action", "script:marker.ahk", "WinTitle", "")]
        , "Snippets", [Map("Name", "Keys", "Keyword", "kk", "Text", "one{tab}two{enter}")])
    try DirDelete(ScriptsDir, true)
    DirCreate(ScriptsDir)
    ; #SingleInstance Off: the rounds run it one after another, and when the last run hadn't quite ended yet, AutoHotkey asked
    ; "An older instance of this script is already running. Replace it?" and the new run waited on that dialog (11-16, 11-28:
    ; "script 2: marker not written", a #32770 of AutoHotkey64.exe in front, an AutoHotkey process left at the end)
    FileAppend("; @altrun.title Write script marker`n; @altrun.selection Text`n#SingleInstance Off`n"
        . 'FileAppend((A_Args.Length ? A_Args[1] : "") "``n", "' ScriptMarker '")`n', ScriptsDir "\marker.ahk", "UTF-8")
    FileAppend('; @altrun.keyword lv`n; @altrun.mode filter`n#SingleInstance Off`n#NoTrayIcon`ntext := A_Args.Length ? A_Args[1] : ""`n'
        . 'if (EnvGet("ALTRUN_ACTION") = "run")`n    FileAppend(text "``n", "' LiveMarker '")`nelse`n    Sleep(400), FileAppend("Row [" text "]``t``t" text "|``tscript``n", "*", "UTF-8-RAW")`n'
        , ScriptsDir "\live.ahk", "UTF-8")
    try FileDelete(LogFile)
    StartApp()

    Source := Gui("+AlwaysOnTop", "HotkeyCheck source")                     ; the program with the selection: an edit box of this script
    SourceEdit := Source.AddEdit("w300 r1", "hello123")
    Source.Show()
    Form := Gui("+AlwaysOnTop", "HotkeyCheck form")                         ; two boxes and a default button, for {tab} / {enter} in a snippet
    FormA := Form.AddEdit("w300 r1"), FormB := Form.AddEdit("w300 r1")
    Form.AddButton("Default w80", "OK").OnEvent("Click", FormClicked)
    Form.Show("x0 y300")
    ; a window with a menu bar, in a process of its own (a lone Alt opens the menu bar, like in Notepad: its menu loop would hold this script)
    FileAppend('#NoTrayIcon`ng := Gui("+AlwaysOnTop", "HotkeyCheck menu")`nm := Menu(), m.Add("Item", (*) => 0)`n'
        . 'g.MenuBar := MenuBar(), g.MenuBar.Add("&File", m)`ng.AddEdit("w300 r1")`ng.OnEvent("Close", (*) => ExitApp())`ng.Show()`n'
        , Work "\menu.ahk", "UTF-8")
    Run('"' A_AhkPath '" "' Work '\menu.ahk"', Work, , &MenuPid)
    if !(MenuWin := WinWait("HotkeyCheck menu ahk_pid " MenuPid, , 10))
        throw Error("the menu window didn't open")
    Say("INFO ALTRun pid " AppPid ", " Rounds " round(s) each")
}

; ALTRun from AppDir with Settings (a fresh Data folder)
StartApp() {
    global AppPid
    try DirDelete(AppDir "\Data", true)
    DirCreate(AppDir "\Data")
    FileAppend(JSON.Stringify(Settings, 4), AppDir "\Data\ALTRun.json", "UTF-8")
    Run('"' A_AhkPath '" "' AppDir '\ALTRun.ahk" -Startup', AppDir, , &AppPid)   ; -Startup: no search window
    DetectHiddenWindows(true)
    SetTitleMatchMode(2)
    window := WinWait("ALTRun.ahk ahk_class AutoHotkey ahk_pid " AppPid, , 30)
    DetectHiddenWindows(false)
    if !window
        throw Error("ALTRun didn't start")
    Started()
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

StopApp() {
    global AppPid
    if !AppPid
        return
    DetectHiddenWindows(true)
    try WinClose("ahk_class AutoHotkey ahk_pid " AppPid)
    DetectHiddenWindows(false)
    if ProcessWaitClose(AppPid, 10)                                         ; still there after 10 s
        try ProcessClose(AppPid)
    AppPid := 0
}

; The game let go of the mouse, ALTRun again with DoubleTap = LCtrl (the rounds before use left Alt) and SingleTap = LWin
CtrlSetup() {
    global GamePid
    if GamePid
        try ProcessClose(GamePid)
    GamePid := 0
    DllCall("ClipCursor", "Ptr", 0)
    StopApp()
    Settings["General"]["DoubleTap"] := "LCtrl"
    Settings["General"]["SingleTap"] := "LWin"
    StartApp()
    Say("INFO ALTRun restarted with DoubleTap = LCtrl and SingleTap = LWin, pid " AppPid)
}

DoubleTapCtrl(n) {
    FrontSource()
    KeyCtrl(true), Sleep(60), KeyCtrl(false), Sleep(120)
    KeyCtrl(true), Sleep(60), KeyCtrl(false)
    shown := WinWait(SearchTitle(), , 3)
    if shown {
        SendEvent("{Esc}")
        WinWaitClose(shown, , 3)
    }
    Result("ctrl", n, shown, shown ? "shown" : "not shown in 3 s")
}

; Ctrl down, a left click in the source window, Ctrl up; twice, as fast as a person picks two files
CtrlClick(n) {
    FrontSource()
    WinGetPos(&x, &y, &w, &h, Source.Hwnd)
    DllCall("SetCursorPos", "Int", x + w // 2, "Int", y + h - 20)
    Sleep(100)
    Loop 2 {
        KeyCtrl(true), Sleep(40)
        DllCall("mouse_event", "UInt", 0x2, "Int", 0, "Int", 0, "UInt", 0, "UPtr", 0), Sleep(30)   ; left button down / up
        DllCall("mouse_event", "UInt", 0x4, "Int", 0, "Int", 0, "UInt", 0, "UPtr", 0), Sleep(40)
        KeyCtrl(false)
        if (A_Index = 1)
            Sleep(150)
    }
    shown := WinWait(SearchTitle(), , 1.5)
    if shown {
        SendEvent("{Esc}")
        WinWaitClose(shown, , 3)
    }
    Result("ctrl-click", n, !shown, shown ? "two Ctrl+clicks showed the search window" : "not shown")
}

; Left Ctrl down or up as a keyboard sends it (not marked as AutoHotkey input, like a person's key)
KeyCtrl(down) => DllCall("keybd_event", "UChar", 0xA2, "UChar", 0x1D, "UInt", down ? 0 : 2, "UPtr", 0)
KeyWin(down) => DllCall("keybd_event", "UChar", 0x5B, "UChar", 0x5B, "UInt", (down ? 0 : 2) | 1, "UPtr", 0)   ; left Win (an extended key)
KeyR(down) => DllCall("keybd_event", "UChar", 0x52, "UChar", 0x13, "UInt", down ? 0 : 2, "UPtr", 0)

WinTap(n) {
    FrontSource()
    KeyWin(true), Sleep(60), KeyWin(false)
    shown := WinWait(SearchTitle(), , 3)
    front := ""
    if shown {
        Sleep(800)                                                          ; time for the Start menu to open, if it was going to
        front := WinActive(shown) ? "" : FrontText()
        SendEvent("{Esc}")
        WinWaitClose(shown, , 3)
    }
    LeaveStart()
    Result("win", n, shown && front = "", !shown ? "not shown in 3 s" : front = "" ? "shown, still in front" : "shown, then " front " took the front")
}

WinR(n) {
    FrontSource()
    KeyWin(true), Sleep(60), KeyR(true), Sleep(40), KeyR(false), Sleep(40), KeyWin(false)
    dialog := WinWait("Run ahk_class #32770 ahk_exe explorer.exe", , 3)
    shown := WinWait(SearchTitle(), , 1)
    if dialog
        WinClose(dialog), WinWaitClose(dialog, , 3)
    if shown {
        SendEvent("{Esc}")
        WinWaitClose(shown, , 3)
    }
    LeaveStart()
    Result("win-r", n, dialog && !shown, (dialog ? "Run opened" : "Run didn't open in 3 s") (shown ? ", and the search window showed" : ""))
}

WinHeld(n) {
    FrontSource()
    KeyWin(true)
    Loop 24                                                                 ; the auto-repeat of a held key: Win-down every 33 ms
        Sleep(33), KeyWin(true)
    KeyWin(false)
    shown := WinWait(SearchTitle(), , 1.5)
    start := WinActive("ahk_exe StartMenuExperienceHost.exe") || WinActive("ahk_exe SearchHost.exe")
    if shown {
        SendEvent("{Esc}")
        WinWaitClose(shown, , 3)
    }
    LeaveStart()
    Result("win-held", n, !shown, (shown ? "a held Win showed the search window" : "not shown") (start ? ", the Start menu opened" : ", no Start menu seen"))
}

; The window in front, for a failed round ("class (program) title")
FrontText() {
    try {
        hwnd := WinExist("A")
        return WinGetClass(hwnd) " (" WinGetProcessName(hwnd) ") " WinGetTitle(hwnd)
    }
    return "none"
}

; A failed round mustn't leave the Start menu open for the next: Esc in it closes it
LeaveStart() {
    if WinActive("ahk_exe StartMenuExperienceHost.exe") || WinActive("ahk_exe SearchHost.exe")
        SendEvent("{Esc}"), Sleep(300)
}

Plain(n) {
    try FileDelete(PlainMarker)
    FrontSource()
    SendInput("^!{F9}")
    text := WaitFor(PlainMarker)
    Result("plain", n, InStr(text, "plain") > 0, "marker: " (text = "" ? "not written in 5 s" : Trim(text, "`r`n ")))
}

Selection(n) {
    try FileDelete(QueryMarker)
    A_Clipboard := "clipboard before " n
    SourceEdit.Value := "hello123"                                          ; a failed round may have typed into it
    FrontSource()
    SendMessage(0xB1, 0, -1, SourceEdit)                                    ; EM_SETSEL: all of it selected
    SendInput("^!{F10}")
    text := WaitFor(QueryMarker)
    WaitUntil(() => A_Clipboard == "clipboard before " n)                       ; put back right after the command starts
    clip := A_Clipboard
    Result("selection", n, Trim(text, "`r`n ") == "hello123" && clip == "clipboard before " n
        , "marker: " (text = "" ? "not written in 5 s" : Trim(text, "`r`n ")) ", clipboard: " clip)
}

Deleted(n) {
    try FileDelete(PlainMarker)
    try FileDelete(QueryMarker)
    FrontSource()
    before := LogLength()
    SendInput("^!{F11}")
    found := false, start := A_TickCount
    while (!found && A_TickCount - start < 5000) {
        Sleep(200)
        found := InStr(LogSince(before), "custom:gone0001 no longer exists") > 0
    }
    ran := FileExist(PlainMarker) || FileExist(QueryMarker)
    Result("deleted", n, found && !ran, (found ? "logged" : "no log line in 5 s") (ran ? ", but a command ran" : ", nothing ran"))
}

ScriptSelection(n) {
    try FileDelete(ScriptMarker)
    A_Clipboard := "clipboard before script " n
    SourceEdit.Value := "hello123"
    FrontSource()
    SendMessage(0xB1, 0, -1, SourceEdit)                                    ; EM_SETSEL: all of it selected
    SendInput("^!{F12}")
    text := WaitFor(ScriptMarker)
    late := (text = "") ? ScriptDiagnostics() : ""                         ; occasional (11-16, 11-28): what was going on, before the log
    WaitUntil(() => A_Clipboard == "clipboard before script " n)
    clip := A_Clipboard
    Result("script", n, Trim(text, "`r`n ") == "hello123" && clip == "clipboard before script " n
        , "marker: " (text = "" ? "not written in 5 s" : Trim(text, "`r`n ")) ", clipboard: " clip late)
}

; The script round's marker didn't come (was occasional on Windows CI: AutoHotkey's "already running" prompt, see Setup): the window
; in front, the visible dialogs with their texts, the AutoHotkey processes running marker.ahk, and whether the marker still comes
; within 10 s more (slow) or not (never ran, or stopped). Returns the last of these for the FAIL line
ScriptDiagnostics() {
    front := WinExist("A")
    try Say("     in front: " WinGetClass(front) " of " WinGetProcessName(front) " (pid " WinGetPID(front) ") '" WinGetTitle(front) "'")
    for hwnd in WinGetList("ahk_class #32770") {
        texts := ""
        try for ctl in WinGetControls(hwnd)
            if ((t := Trim(ControlGetText(ctl, hwnd))) != "")
                texts .= " [" ctl ": " StrReplace(t, "`n", " ") "]"
        try Say("     dialog: '" WinGetTitle(hwnd) "' of " WinGetProcessName(hwnd) " (pid " WinGetPID(hwnd) ")" texts)
    }
    try for proc in ComObjGet("winmgmts:").ExecQuery("SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name LIKE 'AutoHotkey%'")
        if InStr(proc.CommandLine, "marker.ahk")
            Say("     running: pid " proc.ProcessId " " proc.CommandLine)
    start := A_TickCount
    while (A_TickCount - start < 10000) {
        Sleep(100)
        text := ""
        try text := FileRead(ScriptMarker)
        if InStr(text, "`n")
            return " (written " (5000 + A_TickCount - start) " ms after the hotkey)"
    }
    return " (not written in 15 s either)"
}

; Double-tap left Alt (hook hotkeys ignore other scripts' keys at SendLevel 0: sent at level 1, like a person's)
DoubleTapAlt(n) {
    FrontMenu()
    TapAlt(), Sleep(120), TapAlt()
    shown := WinWait(SearchTitle(), , 3)
    if shown {
        SendEvent("{Esc}")
        WinWaitClose(shown, , 3)
    }
    WaitUntil(() => WinActive(MenuWin)), Sleep(300)                             ; and time for a menu to open, if it was going to
    inMenu := InMenuMode(MenuWin), back := WinActive(MenuWin)
    Result("alt", n, shown && !inMenu && back, (shown ? "shown" : "not shown in 3 s") (inMenu ? ", the window was left in menu mode" : "")
        . (back ? "" : ", the window didn't get the focus back"))
    LeaveMenu()
}

SingleAlt(n) {
    FrontMenu()
    TapAlt()
    Sleep(900)                                                              ; longer than a double tap may take
    shown := WinExist(SearchTitle())
    if shown {
        SendEvent("{Esc}")
        WinWaitClose(shown, , 3)
    }
    Result("alt-once", n, !shown, shown ? "one tap showed the search window" : "not shown")
    LeaveMenu()
}

AltSpaceThenAlt(n) {
    FrontMenu()
    SendLevel(1), SendEvent("!{Space}"), SendLevel(0)
    shown := WinWait(SearchTitle(), , 3)
    still := false
    if shown {
        Sleep(150), TapAlt(), Sleep(700)
        still := WinExist(SearchTitle())
        SendEvent("{Esc}")
        WinWaitClose(shown, , 3)
    }
    Result("alt-space", n, shown && still, !shown ? "Alt+Space didn't show it in 3 s" : still ? "still shown after a lone Alt" : "a lone Alt after Alt+Space hid it")
    LeaveMenu()
}

AltInBox(n) {
    FrontMenu()
    SendLevel(1), SendEvent("!{Space}"), SendLevel(0)
    if !(shown := WinWaitActive(SearchTitle(), , 3)) {
        Result("alt-in-box", n, false, "Alt+Space didn't show it in 3 s")
        return LeaveMenu()
    }
    Sleep(150)
    DllCall("keybd_event", "UChar", 0xA4, "UChar", 0x38, "UInt", 0, "UPtr", 0), Sleep(80)   ; left Alt down and up, as a keyboard sends it
    DllCall("keybd_event", "UChar", 0xA4, "UChar", 0x38, "UInt", 2, "UPtr", 0), Sleep(400)
    inMenu := InMenuMode(shown)
    box := ControlGetHwnd("Edit1", shown)
    ControlSetText("", box), SendEvent("xy"), WaitUntil(() => ControlGetText(box) == "xy")
    typed := ControlGetText(box)
    if inMenu
        SendEvent("{Esc}"), Sleep(150)
    SendEvent("{Esc}")
    WinWaitClose(shown, , 3)
    Result("alt-in-box", n, !inMenu && typed == "xy", (inMenu ? "in menu mode after a lone Alt" : "not in menu mode") ", typed [" typed "]")
    LeaveMenu()
}

EnterLive(n) {
    try FileDelete(LiveMarker)
    FrontMenu()
    SendLevel(1), SendEvent("!{Space}"), SendLevel(0)
    if !(shown := WinWaitActive(SearchTitle(), , 3)) {
        Result("enter-live", n, false, "Alt+Space didn't show it in 3 s")
        return LeaveMenu()
    }
    ControlSetText("", ControlGetHwnd("Edit1", shown)), Sleep(200)
    SendEvent("lv {Enter}"), Sleep(2000)
    early := FileExist(LiveMarker) ? Trim(FileRead(LiveMarker), "`r`n") : ""
    SendEvent("10m"), Sleep(2000)
    SendEvent(" Tea{Enter}")
    text := Trim(WaitFor(LiveMarker), "`r`n")
    closed := WinWaitClose(shown, , 2)
    if !closed
        SendEvent("{Esc}"), WinWaitClose(shown, , 3)
    Result("enter-live", n, early == "" && text == "10m Tea|" && closed, "after the keyword alone: [" early "], ran [" text "]" (closed ? "" : ", the window stayed"))
    LeaveMenu()
}

; Double-tap over the game window (a process of its own, see StartGame): ignored, with the reason in the log
GameTap(n) {
    if !GameWin
        StartGame()
    WinActivate(GameWin)
    if !WinWaitActive(GameWin, , 3)
        throw Error("the game window didn't come to the front")
    Sleep(100)                                                              ; its timer hides the pointer and confines the mouse
    step := 5, WaitUntil(() => (MouseMove(step := -step, 0, 0, "R"), Sleep(100), !PointerShowing()))   ; a move over it: Windows asks it for the pointer (none)
    before := LogLength()
    TapAlt(), Sleep(120), TapAlt()
    shown := WinWait(SearchTitle(), , 1.5)
    if shown {
        SendEvent("{Esc}")
        WinWaitClose(shown, , 3)
    }
    WaitUntil(() => InStr(LogSince(before), "double-tap ignored") > 0)
    logged := LogSince(before)
    reason := RegExMatch(logged, "double-tap ignored, ([^\r\n]*)", &m) ? m[1] : ""
    Result("game", n, !shown && reason != "", (shown ? "the search window showed" : "not shown") ", "
        . (reason != "" ? "logged: " reason : "no 'double-tap ignored' in the log") ", pointer " (PointerShowing() ? "showing" : "hidden"))
}

; A window that, while in front, hides the pointer over it (ShowCursor) and keeps the mouse inside it (ClipCursor), and lets it go
; when another window comes to the front, as games do
StartGame() {
    global GamePid, GameWin
    FileAppend('#NoTrayIcon`nCoordMode("Mouse", "Screen")`ng := Gui("+AlwaysOnTop -Caption -SysMenu", "HotkeyCheck game")`n'
        . 'g.BackColor := "000000"`ng.Show("x400 y200 w400 h300")`nDllCall("ShowCursor", "Int", 0)`nheld := false`n'
        . 'SetTimer(Hold, 50)`nHold() {`n    global held`n    if WinActive(g) {`n        WinGetPos(&x, &y, &w, &h, g)`n'
        . '        r := Buffer(16), NumPut("Int", x, "Int", y, "Int", x + w, "Int", y + h, r)`n        DllCall("ClipCursor", "Ptr", r), held := true`n'
        . '    } else if held {`n        DllCall("ClipCursor", "Ptr", 0), held := false`n    }`n}`n'
        , Work "\game.ahk", "UTF-8")
    Run('"' A_AhkPath '" "' Work '\game.ahk"', Work, , &GamePid)
    if !(GameWin := WinWait("HotkeyCheck game ahk_pid " GamePid, , 10))
        throw Error("the game window didn't open")
}

PointerShowing() {
    cursor := Buffer(A_PtrSize = 8 ? 24 : 20, 0)
    NumPut("UInt", cursor.Size, cursor)
    return DllCall("GetCursorInfo", "Ptr", cursor) && (NumGet(cursor, 4, "UInt") & 1)
}

; ;kk typed in the first box (at SendLevel 1, like a person: the hotstrings ignore other scripts' keys at level 0)
SnippetKeys(n) {
    global FormSubmitted
    FormA.Value := "", FormB.Value := "", FormSubmitted := 0
    WinActivate(Form.Hwnd)
    if !WinWaitActive(Form.Hwnd, , 3)
        throw Error("the form didn't come to the front")
    FormA.Focus()
    Sleep(200)
    SendLevel(1), SendEvent(";kk"), SendLevel(0)
    start := A_TickCount
    while (!FormSubmitted && A_TickCount - start < 5000)
        Sleep(100)
    Sleep(300)                                                              ; anything typed after Enter would show now
    a := FormA.Value, b := FormB.Value
    Result("snippet-keys", n, a == "one" && b == "two" && FormSubmitted = 1
        , "box 1 [" a "], box 2 [" b "], default button pressed " FormSubmitted "x")
}

FormClicked(*) {
    global FormSubmitted
    FormSubmitted += 1
}

TapAlt() {
    SendLevel(1)
    SendEvent("{LAlt}")
    SendLevel(0)
}

SearchTitle() => "ALTRun ahk_class AutoHotkeyGUI ahk_pid " AppPid

; Whether hwnd's thread is in a menu loop (GetGUIThreadInfo: GUI_INMENUMODE | GUI_SYSTEMMENUMODE | GUI_POPUPMENUMODE)
InMenuMode(hwnd) {
    info := Buffer(A_PtrSize = 8 ? 72 : 48, 0)
    NumPut("UInt", info.Size, info)
    tid := DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt")
    return tid && DllCall("GetGUIThreadInfo", "UInt", tid, "Ptr", info) && (NumGet(info, 4, "UInt") & 0x1C) != 0
}

LeaveMenu() {                                                               ; a failed round mustn't leave the menu open for the next
    if InMenuMode(MenuWin)
        SendEvent("{Esc}{Esc}")
}

FrontMenu() {
    WinActivate(MenuWin)
    if !WinWaitActive(MenuWin, , 3)
        throw Error("the menu window didn't come to the front")
    Sleep(200)
}

FrontSource() {
    WinActivate(Source.Hwnd)
    if !WinWaitActive(Source.Hwnd, , 3)
        throw Error("the source window didn't come to the front")
    SourceEdit.Focus()
    WaitUntil(() => SourceEdit.Focused), Sleep(50)
}

; The marker's text once it is written (cmd may still be writing: read until it has a line), "" after 5 s
WaitFor(file) {
    start := A_TickCount
    while (A_TickCount - start < 5000) {
        Sleep(100)
        text := ""
        try text := FileRead(file)
        if InStr(text, "`n")
            return text
    }
    return ""
}

Result(name, n, ok, detail) {
    global Failures
    Say((ok ? "PASS " : "FAIL ") name " " n ": " detail)
    if !ok {
        Failures++, Sleep(3000)                                             ; a step that held ALTRun up is only logged once it is over
        Say("--- ALTRun log ---`n" LogSince(0) "`n---")
    }
}

LogLength() => FileExist(LogFile) ? FileGetSize(LogFile) : 0

LogSince(offset) {
    try {
        f := FileOpen(LogFile, "r", "UTF-8")                                ; shared: ALTRun keeps it open for writing
        f.Seek(offset)
        text := f.Read()
        f.Close()
        return text
    }
    return ""
}

TearDown() {
    global AppPid
    try Source.Destroy()
    try Form.Destroy()
    if MenuPid
        try ProcessClose(MenuPid)
    if GamePid
        try ProcessClose(GamePid)
    DllCall("ClipCursor", "Ptr", 0)                                         ; the mouse free again even if the game was killed holding it
    StopApp()
    try DirDelete(ScriptsDir, true)
}
