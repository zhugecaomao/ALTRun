; Temporary: which window doesn't answer in ExtensionTests.HungWindows, and when
class ProbeHung {
    static Log := "", Started := 0
    static Run(minutes) {
        original := ExplorerTabs.GetOwnPropDesc("Answers").Call
        wrapper(this, hwnd, ms := ExplorerTabs.AnswerMs) {
            known := ExplorerTabs._silent.Has(hwnd), began := A_TickCount, result := original(this, hwnd, ms), took := A_TickCount - began
            if (took > 25 || !result)
                ProbeHung.Log .= "    ask +" (began - ProbeHung.Started) " " WinName(hwnd) " limit " ms (known ? " (known silent)" : "") ": " (result ? "answered" : "no answer") " after " took "`n"
            return result
        }
        WinName(hwnd) {
            buf := Buffer(512, 0), DllCall("InternalGetWindowText", "Ptr", hwnd, "Ptr", buf, "Int", 255)
            return "[" StrGet(buf) "] " QuickSwitch.ClassOf(hwnd) " " hwnd " thread " DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt")
        }
        ExplorerTabs.DefineProp("Answers", {Call: wrapper})
        ends := A_TickCount + minutes * 60000, turn := 0, bad := 0
        while (A_TickCount < ends) {
            turn++, ProbeHung.Log := "", ProbeHung.Started := A_TickCount, ExplorerTabs._silent.Clear(), before := TestRunner.Failed
            FileAppend("TURN " turn "`n", "*")
            try ExtensionTests.HungWindows()
            catch as e
                FileAppend("EXCEPTION " e.Message " line " e.Line "`n", "*")
            if (TestRunner.Failed != before)
                bad++
            FileAppend((TestRunner.Failed != before ? "BAD" : "OK") " turn " turn "`n" ProbeHung.Log, "*")
        }
        FileAppend("RESULT " bad " of " turn " turns failed`n", "*")
        ExitApp(0)
    }
}
