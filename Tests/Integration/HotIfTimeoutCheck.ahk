;===============================================================================
; HotIfTimeoutCheck.ahk - how long typing in another program waits while a script with HotIf hotkeys on the letter keys (as Type to
; Search has) is busy, on a real Windows desktop (AutoHotkey v2)
;-------------------------------------------------------------------------------
; While a key has a hotkey with a HotIf condition, AutoHotkey's keyboard hook asks the script's main thread for the condition on
; every press of that key, in every program, and waits for the answer up to #HotIfTimeout (1000 ms by default). When the main thread
; is busy (a blocking call that doesn't check messages), each key typed anywhere waits that long.
; For each timeout given, a helper script with that #HotIfTimeout line, a HotIf((*) => false) hotkey on "a" and a HotIf((*) => true)
; hotkey on "b" is started; then this script types in an Edit of its own:
;   idle   "aaa" with the helper idle: how long until the box has it
;   busy   "aaa" while the helper's main thread sleeps (kernel Sleep, no messages) for BusyMs
;   after  "b" after the helper is free again: the helper still takes it (the keyboard hook wasn't removed by Windows)
; Prints one INFO line per timeout; with -assert <ms> the busy time must stay under 3 x <ms> + 600 and "after" must work.
; With no arguments: no #HotIfTimeout line (for comparison), then ALTRun.ahk's own #HotIfTimeout, asserted.
;
;   AutoHotkey64.exe HotIfTimeoutCheck.ahk [none 150 [-assert 150]]     none: no #HotIfTimeout line (the default, 1000 ms)
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Warn All, StdOut

global Work := A_Temp "\HotIfTimeoutCheck", BusyMs := 5000, Failures := 0, Assert := 0
timeouts := []
for i, arg in A_Args {
    if (arg = "-assert")
        continue
    if (i > 1 && A_Args[i - 1] = "-assert")
        Assert := Integer(arg)
    else
        timeouts.Push(arg)
}
if !timeouts.Length {
    if !RegExMatch(FileRead(A_ScriptDir "\..\..\ALTRun.ahk", "UTF-8"), "m)^#HotIfTimeout\s+(\d+)", &m) {
        FileAppend("FAIL ALTRun.ahk has no #HotIfTimeout line`n", "*")
        ExitApp(1)
    }
    timeouts := ["none", m[1]], Assert := Integer(m[1])
}
DirCreate(Work)
SendLevel(1)                                                            ; hotkeys ignore keys sent by AutoHotkey at level 0: these must count as typed

checkGui := Gui("+AlwaysOnTop", "HotIfTimeoutCheck")
checkEdit := checkGui.AddEdit("w300 h60")
checkGui.Show()

for t in timeouts
    Measure(t, checkGui, checkEdit)
checkGui.Destroy()
FileAppend((Failures ? "FAIL " Failures " check(s)" : "PASS") "`n", "*")
ExitApp(Failures)

Measure(timeout, box, edit) {
    global Failures
    helper := Work "\helper-" timeout ".ahk"
    for name in ["go", "busy", "free", "b"]
        try FileDelete(Work "\" name)
    try FileDelete(helper)
    FileAppend(HelperText(timeout), helper, "UTF-8")
    Run('"' A_AhkPath '" /ErrorStdOut "' helper '"', , , &pid)
    Sleep(1500)                                                         ; the helper installs its keyboard hook

    idle := TypeA(box, edit)
    FileAppend("", Work "\go")
    if !WaitFile(Work "\busy", 5000) {
        FileAppend("FAIL " timeout ": the helper didn't start its busy part`n", "*")
        Failures++
        ProcessClose(pid)
        return
    }
    busy := TypeA(box, edit)
    WaitFile(Work "\free", BusyMs + 5000)
    Sleep(300)
    edit.Value := ""
    ActivateBox(box, edit)
    SendEvent("b")
    after := WaitFile(Work "\b", 2000)
    Sleep(200)
    leaked := InStr(edit.Value, "b") > 0
    ProcessClose(pid)

    FileAppend("INFO #HotIfTimeout " timeout ": idle " idle " ms, busy " busy " ms (3 keys), after: "
        . (after ? "hotkey still works" : "hotkey didn't fire") (leaked ? ", b reached the box" : "") "`n", "*")
    if (Assert && timeout = String(Assert)) {
        if (busy < 0 || busy > 3 * Assert + 600) {
            FileAppend("FAIL busy typing took " busy " ms, expected under " (3 * Assert + 600) " ms`n", "*")
            Failures++
        }
        if (!after || leaked) {
            FileAppend("FAIL after the busy part the HotIf hotkey didn't take the key`n", "*")
            Failures++
        }
    }
}

; Types "aaa" into the box; ms until the box has all three, -1 when it doesn't within 15 s
TypeA(box, edit) {
    edit.Value := ""
    ActivateBox(box, edit)
    start := A_TickCount
    SendEvent("aaa")
    while (A_TickCount - start < 15000) {
        if (edit.Value = "aaa")
            return A_TickCount - start
        Sleep(10)
    }
    return -1
}

ActivateBox(box, edit) {
    WinActivate("ahk_id " box.Hwnd)
    WinWaitActive("ahk_id " box.Hwnd, , 3)
    edit.Focus()
}

WaitFile(path, ms) {
    start := A_TickCount
    while (A_TickCount - start < ms) {
        if FileExist(path)
            return true
        Sleep(20)
    }
    return false
}

HelperText(timeout) {
    return "#Requires AutoHotkey v2.0`n#SingleInstance Off`n#NoTrayIcon`n"
        . (timeout = "none" ? "" : "#HotIfTimeout " timeout "`n")
        . "Persistent`n"
        . "HotIf((*) => false)`nHotkey('$a', (*) => 0)`n"
        . "HotIf((*) => true)`nHotkey('$b', (*) => FileAppend('', '" Work "\b'))`nHotIf()`n"
        . "SetTimer(Check, 50)`n"
        . "Check() {`n"
        . "    if !FileExist('" Work "\go')`n        return`n"
        . "    FileDelete('" Work "\go')`n"
        . "    FileAppend('', '" Work "\busy')`n"
        . "    DllCall('Sleep', 'UInt', " BusyMs ")`n"
        . "    FileAppend('', '" Work "\free')`n"
        . "}`n"
}
