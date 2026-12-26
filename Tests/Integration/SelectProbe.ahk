; Probe: DialogList.Select in views, groups, with same names and in a huge folder (loaded by RunTests.ahk SelectProbe <part>)
class SelectProbe {
    static Run() {
        part := A_Args.Length > 1 ? A_Args[2] : "views", exe := A_Args.Length > 2 ? A_Args[3] : ""
        root := "C:\SelectProbe", cases := []
        for dir in ["small\Sample", "small\Report", "names", "big", "huge"]
            DirCreate(root "\" dir)
        for n in ["Sample.txt", "Sample.docx", "Other.txt", "Report", "a.jpg", "a.jpeg", "b.txt.txt", "b.txt", "报告 2026.txt", "50% [x] #1 & 'q'.txt"]
            try FileAppend("x", root "\small\" n)
        downloads := EnvGet("USERPROFILE") "\Downloads"
        for n in ["Down one.txt", "Down two.txt"]
            try FileAppend("x", downloads "\" n)
        if (part = "big")
            for c in [["big", 3000], ["huge", 30000]]
                Loop c[2]
                    try FileAppend("", root "\" c[1] "\item " Format("{:05}", A_Index) ".txt")
        small := root "\small"
        if (part = "views")
            for hide in [1, 0]
                for v in [0, 0x702A, 0x7029, 0x702B, 0x702C, 0x702D, 0x702E]
                    cases.Push([hide, small, "Other.txt", v, 1], [hide, small, "Sample.txt", v, 2])
        if (part = "names")
            for hide in [1, 0] {
                for dir in [downloads, A_MyDocuments, A_Desktop, EnvGet("USERPROFILE") "\Pictures"] {
                    try FileAppend("x", dir "\Known one.txt")
                    cases.Push([hide, dir, "Known one.txt", 0, 1])
                }
                for dir in [root "\Downloads", root "\Groups"] {
                    try DirCreate(dir), FileAppend("x", dir "\Known one.txt")
                    cases.Push([hide, dir, "Known one.txt", 0, 1])
                }
            }
        if (part = "big")
            cases.Push([1, root "\big", "item 02500.txt", 0, 1], [0, root "\big", "item 02500.txt", 0, 1], [1, root "\huge", "item 25000.txt", 0, 1], [0, root "\huge", "item 00003.txt", 0, 1])
        last := ""
        for c in cases {
            if (c[1] != last) {
                RegWrite(last := c[1], "REG_DWORD", "HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced", "HideFileExt")
                DllCall("shell32\SHChangeNotify", "Int", 0x8000000, "UInt", 0, "Ptr", 0, "Ptr", 0)
            }
            SelectProbe.One(c, exe)
        }
        return 0
    }

    static One(c, exe) {
        result := A_Temp "\sp.txt", helper := A_Temp "\sp.ahk", dir := c[2], file := c[3]
        for f in [result, helper]
            try FileDelete(f)
        FileAppend('#NoTrayIcon`nFileAppend(FileSelect("", A_Args[1], "Probe"), "' result '", "UTF-8")`n', helper, "UTF-8")
        Run('"' A_AhkPath '" "' helper '" "' (c[4] ? dir : A_WinDir) '"', , , &pid)
        if !(d := WinWait("ahk_class #32770 ahk_pid " pid, , 10))
            return FileAppend("no dialog`n", "*")
        WinActivate(d), WinWaitActive(d, , 2), Sleep(900)
        if exe
            DialogList.DefineProp("LineFor", {Call: (this, path, dialog) => '"' exe '" ' DialogList.Arg " " dialog " " Win.QuoteArg(path)})
        DialogList.LastResult := "", started := A_TickCount, gap := {Last: A_TickCount, Max: 0}
        tick := ((g) => (g.Max := Max(g.Max, A_TickCount - g.Last), g.Last := A_TickCount)).Bind(gap), SetTimer(tick, 15)
        if c[4] {                                                           ; the view set first, then the name filled in as PickFile does
            DllCall("SendMessageTimeoutW", "Ptr", ControlGetHwnd("SHELLDLL_DefView1", d), "UInt", 0x111, "Ptr", c[4], "Ptr", 0, "UInt", 2, "UInt", 3000, "Ptr", 0), Sleep(300)
            FileDialogs._SetBoxText(ControlGetHwnd("Edit1", d), file), started := A_TickCount
            DialogList.Select(dir "\" file, d)
        } else
            FileDialogs.PickFile(dir "\" file, d), filled := A_TickCount - started
        while (DialogList.LastResult = "" && A_TickCount - started < 12000)
            Sleep(10)
        took := A_TickCount - started, SetTimer(tick, 0), Sleep(100)
        FileAppend("address [" StrReplace(FileDialogs._AddressText(d), "`n", "|") "]`n", "*", "UTF-8"), front := WinActive(d) ? 1 : 0, box := ControlGetText("Edit1", d), focus := "none"
        try focus := ControlGetClassNN(ControlGetFocus(d))
        if InStr(DialogList.LastResult, "selected in ") && A_Args.Length > 3
            SelectProbe.Shot(d, A_Args[4] "\" (c[4] ? Format("{:X}", c[4]) : "pick") "-" c[1] "-" StrLen(file) ".png")
        DllCall("SendMessageTimeoutW", "Ptr", d, "UInt", 0x111, "Ptr", 1, "Ptr", 0, "UInt", 2, "UInt", 3000, "Ptr", 0), ProcessWaitClose(pid, 3)
        chosen := FileExist(result) ? FileRead(result, "UTF-8") : "nothing"
        FileAppend(Format("CASE {} hide {} view {:X} {}: {} | {} ms{}, ALTRun held {} ms, box [{}], focus {}, active {} -> {}`n", (chosen = dir "\" file) ? "RIGHT" : "WRONG", c[1], c[4], file
            , DialogList.LastResult, took, IsSet(filled) ? " (filled after " filled ")" : "", gap.Max, box, focus, front, chosen), "*", "UTF-8")
        try ProcessClose(pid)
        ProcessWaitClose(pid, 3)
    }

    static Shot(d, file) => 0
}
