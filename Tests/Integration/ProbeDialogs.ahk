; Probe (not kept): which controls tell an Open dialog from a Save As, and what the file name box does with a name or a full path
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
global Demo := "C:\ProbeDialogs"
OnError((e, *) => (FileAppend("PROBE ERROR " e.Message " line " e.Line "`n", "*"), ExitApp(9)))
DirCreate(Demo "\Start"), DirCreate(Demo "\Target")
try FileDelete(Demo "\Target\Sample file.txt")
FileAppend("x", Demo "\Target\Sample file.txt")
legacy(fn, flags) => '#NoTrayIcon`nb := Buffer(152, 0), f := Buffer(2048, 0), d := "' Demo '\Start", t := "Probe"`nNumPut("UInt", 152, b, 0), NumPut("Ptr", f.Ptr, b, 48), NumPut("UInt", 1000, b, 56), NumPut("Ptr", StrPtr(d), b, 80), NumPut("Ptr", StrPtr(t), b, 88), NumPut("UInt", ' flags ', b, 96), NumPut("Ptr", CallbackCreate((*) => 0), b, 120)`nr := DllCall("comdlg32\' fn '", "Ptr", b)`n@' StrReplace("", "") '(r ? StrGet(f, "UTF-16") : "")'
pick(opt, file := "") => '#NoTrayIcon`n@(FileSelect("' opt '", "' Demo '\Start' file '", "Probe"))'
kinds := [["open", pick("")], ["open must exist", pick("3")], ["save", pick("S", "\Report.txt")], ["folder", pick("D")]
    , ["GetOpenFileName", legacy("GetOpenFileNameW", "0x80000")], ["GetSaveFileName", legacy("GetSaveFileNameW", "0x80002")]
    , ["GetOpenFileName hook", legacy("GetOpenFileNameW", "0x80020")], ["GetSaveFileName hook", legacy("GetSaveFileNameW", "0x80022")]]
for k in kinds
    for fill in (k[1] = "open" || k[1] = "GetOpenFileName" || k[1] = "GetOpenFileName hook") ? ["name", "path"] : [""] {
        result := A_Temp "\probe-result.txt", helper := A_Temp "\probe-dialog.ahk"
        try FileDelete(result)
        try FileDelete(helper)
        FileAppend(RegExReplace(k[2], "s)@(\(.*\))$", 'r2 := $1, FileAppend(r2, "' result '", "UTF-8")'), helper, "UTF-8")
        Run('"' A_AhkPath '" /ErrorStdOut "' helper '"', , , &pid)
        d := WinWait("ahk_class #32770 ahk_pid " pid, , 8)
        FileAppend("== " k[1] " " fill (d ? "" : ": NO DIALOG") "`n", "*")
        if d {
            Sleep(800)
            if (fill != "path")
                for c in WinGetControlsHwnd(d) {
                    id := DllCall("GetDlgCtrlID", "Ptr", c, "Int"), cls := WinGetClass(c)
                    if (cls ~= "^(Edit|ComboBox|ComboBoxEx32|DUIViewWndClassName|SHELLDLL_DefView|Button)$" && DllCall("IsWindowVisible", "Ptr", c))
                        FileAppend("   " cls " id " id " in " WinGetClass(DllCall("GetParent", "Ptr", c, "Ptr")) " id " DllCall("GetDlgCtrlID", "Ptr", DllCall("GetParent", "Ptr", c, "Ptr"), "Int") " [" ControlGetText(c) "]`n", "*")
                }
            FileAppend("   GetDlgItem 1148 " DllCall("GetDlgItem", "Ptr", d, "Int", 1148, "Ptr") ", 1152 " DllCall("GetDlgItem", "Ptr", d, "Int", 1152, "Ptr") ", 1137 " DllCall("GetDlgItem", "Ptr", d, "Int", 1137, "Ptr") "`n", "*")
            if (fill != "") {
                if (fill = "name") {                                        ; go there first, as the panel's jump does
                    set(d, Demo "\Target\"), ok(d), start := A_TickCount, trace := ""
                    Loop 40
                        now := ControlGetText("Edit1", d), (A_Index = 1 || now != last) ? trace .= " " (A_TickCount - start) "ms[" now "]" : 0, last := now, Sleep(25)
                    FileAppend("   after the jump the box holds:" trace "`n", "*")
                    set(d, "Sample file.txt")
                } else
                    set(d, Demo "\Target\Sample file.txt")
                Sleep(500), FileAppend("   box before OK [" ControlGetText("Edit1", d) "]`n", "*"), ok(d), ProcessWaitClose(pid, 3)
                FileAppend("   chosen: [" (FileExist(result) ? FileRead(result, "UTF-8") : "nothing, still open " WinExist(d)) "]`n", "*")
            }
        }
        try ProcessClose(pid)
        ProcessWaitClose(pid, 3)
    }
ExitApp(0)
set(d, t) => (e := ControlGetHwnd("Edit1", d), ControlSetText(t, e), p := DllCall("GetParent", "Ptr", e, "Ptr"), SendMessage(0x111, (WinGetClass(p) = "ComboBox" ? 5 : 0x300) << 16 | (DllCall("GetDlgCtrlID", "Ptr", WinGetClass(p) = "ComboBox" ? p : e, "Int") & 0xFFFF), WinGetClass(p) = "ComboBox" ? p : e, WinGetClass(p) = "ComboBox" ? DllCall("GetParent", "Ptr", p, "Ptr") : p))
ok(d) => DllCall("SendMessageTimeoutW", "Ptr", d, "UInt", 0x111, "Ptr", 1, "Ptr", 0, "UInt", 2, "UInt", 3000, "Ptr", 0)
