; Temporary: how often Enter in the address bar does nothing, what the dialog looks like then, and whether a second Enter works
class ProbeAddressBar {
    static Run(minutes, load) {
        top := TestRunner.LongPath(A_Temp) "\ALTRun jump probe", one := top "\One"
        DirCreate(one)
        helper := top "\dialog.ahk"
        FileAppend('#NoTrayIcon`nFileSelect(A_Args[1] = "D" ? "D" : "", A_WinDir, "ALTRun pick probe")`n', helper, "UTF-8")
        busyScript := top "\busy.ahk", busy := []
        FileAppend('#NoTrayIcon`nend := A_TickCount + ' (minutes * 60000 + 20000) '`nwhile (A_TickCount < end)`n    x := Sqrt(A_Index)`n', busyScript, "UTF-8")
        loop load
            Run('"' A_AhkPath '" "' busyScript '"', , , &busyPid), busy.Push(busyPid)
        GroupAdd("ALTRunAddressBarDialogs", "ALTRun pick probe ahk_class #32770"), QuickSwitch._hasAddressBar := true
        tries := Map(), fails := Map(), times := [], ends := A_TickCount + minutes * 60000, turn := 0
        while (A_TickCount < ends) {
            turn++
            kind := Mod(turn, 2) ? "D" : "O", settle := [0, 100, 300][Mod(turn // 2, 3) + 1], key := kind settle
            tries[key] := tries.Get(key, 0) + 1
            Run('"' A_AhkPath '" "' helper '" ' kind, , , &dialogPid)
            dialog := WinWait("ALTRun pick probe ahk_class #32770 ahk_pid " dialogPid, , 10)
            if !dialog {
                FileAppend("NODIALOG round " turn "`n", "*"), ProcessClose(dialogPid)
                continue
            }
            WinActivate("ahk_id " dialog), WinWaitActive("ahk_id " dialog, , 3), Sleep(settle)
            started := A_TickCount
            result := FileDialogs.SetDialogPath(one "\", dialog)
            took := A_TickCount - started
            if (FileDialogs.DialogFolder(dialog) = one) {
                times.Push(took)
                if (took > 600)
                    FileAppend("SLOW " key " round " turn ": " took " ms`n", "*")
            } else {
                fails[key] := fails.Get(key, 0) + 1
                FileAppend("FAILED " key " round " turn " took " took " returned [" result "] typed " FileDialogs.LastTyped " filled [" FileDialogs.LastFilled "] " this.State(dialog) "`n", "*")
                loop 3 {
                    before := FileDialogs.DialogFolder(dialog)
                    if (before = one) {
                        FileAppend("    there now without another Enter`n", "*")
                        break
                    }
                    again := A_TickCount
                    SendInput("{Enter}")
                    while (A_TickCount - again < 1500 && FileDialogs.DialogFolder(dialog) != one)
                        Sleep(20)
                    FileAppend("    Enter " (A_Index + 1) ": after " (A_TickCount - again) " ms " this.State(dialog) "`n", "*")
                    if (FileDialogs.DialogFolder(dialog) = one)
                        break
                }
            }
            try DllCall("SendMessageTimeoutW", "Ptr", dialog, "UInt", 0x111, "Ptr", 2, "Ptr", 0, "UInt", 0x2, "UInt", 3000, "Ptr", 0)
            if ProcessWaitClose(dialogPid, 3)
                try ProcessClose(dialogPid)
        }
        for pid in busy
            try ProcessClose(pid)
        total := 0, bad := 0, text := ""
        for key, n in tries
            total += n, bad += fails.Get(key, 0), text .= " " key ":" fails.Get(key, 0) "/" n
        sorted := ""
        for ms in times
            sorted .= ms "`n"
        list := StrSplit(Sort(RTrim(sorted, "`n"), "N"), "`n")
        FileAppend("RESULT load " load ": " bad " of " total " failed (" text " ); jumps that worked: median " (list.Length ? list[list.Length // 2 + 1] : "-") " ms, longest " (list.Length ? list[list.Length] : "-") " ms`n", "*")
        ExitApp(0)
    }

    static State(dialog) {
        if !WinExist("ahk_id " dialog)
            return "dialog closed"
        focus := 0, text := "", front := "none", list := ""
        try focus := ControlGetFocus("ahk_id " dialog)
        try text := ControlGetText(focus)
        try front := WinActive("ahk_id " dialog) ? "yes" : WinGetClass("A")
        for hwnd in WinGetList("ahk_class Auto-Suggest Dropdown")
            list .= " " hwnd
        return "shows [" FileDialogs.DialogFolder(dialog) "] front " front " focus [" FileDialogs.ControlInfo(focus) "] bar " FileDialogs.IsAddressBar(focus) " text [" text "] suggestions [" Trim(list) "]"
    }
}
