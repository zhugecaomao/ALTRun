;===============================================================================
; FakeXYplorer.ahk - a stand-in for an XYplorer window in the tests (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A tiny visible top-level window with the class XYplorer's main window has (ThunderRT6FormDC, owned by a hidden ThunderRT6Main)
; that answers as XYplorer 27.20 does on Windows: to a WM_COPYDATA with dwData = 0x400001 and the script "::copydata <window>, <text>;"
; (UTF-16, no terminating 0) it sends that window a WM_COPYDATA with dwData = 0x400000 and the text, while it handles the message.
; The program's name is that of the tests, so FileManagers.XYplorerExe has to be replaced.
;
; Usage:
;   fake := FakeXYplorer("C:\Files A|C:|0")         ; active pane | other pane | Dual Pane on
;   fake.Requests[1] = "::copydata 1234, get(...);"
;   fake.Close()                                    ; always (try / finally): the classes can be registered only once
;===============================================================================

class FakeXYplorer {
    Reply := "", Requests := [], Hwnd := 0, Owner := 0, _classes := [], _proc := 0

    __New(reply := "") {
        this.Reply := reply, this._proc := CallbackCreate(this._WndProc.Bind(this), "F", 4)
        instance := DllCall("GetModuleHandle", "Ptr", 0, "Ptr")
        for className in ["ThunderRT6Main", FileManagers.XYplorerClass] {
            name := Buffer(StrPut(className, "UTF-16"))
            StrPut(className, name, "UTF-16")
            p := A_PtrSize, wc := Buffer(16 + 8 * p, 0)                     ; WNDCLASSEXW
            NumPut("UInt", wc.Size, wc, 0)
            NumPut("Ptr", this._proc, wc, 8)
            NumPut("Ptr", instance, wc, 16 + p)
            NumPut("Ptr", name.Ptr, wc, 16 + 6 * p)
            if !DllCall("RegisterClassExW", "Ptr", wc, "UShort")
                throw Error("FakeXYplorer: RegisterClassExW failed (" A_LastError ")")
            this._classes.Push(name)
        }
        ; WS_POPUP, WS_EX_NOACTIVATE; the owner is hidden, the window visible (WinGetList lists only those), no taskbar button for either
        this.Owner := this._Create(1, 0x80000000, 0), this.Hwnd := this._Create(2, 0x90000000, this.Owner)
        if !this.Hwnd
            throw Error("FakeXYplorer: CreateWindowExW failed (" A_LastError ")")
    }

    _Create(index, style, owner) => DllCall("CreateWindowExW", "UInt", 0x08000080, "Ptr", this._classes[index].Ptr, "Str", "ALTRun Fake XYplorer"
        , "UInt", style, "Int", 0, "Int", 0, "Int", 1, "Int", 1, "Ptr", owner, "Ptr", 0, "Ptr", DllCall("GetModuleHandle", "Ptr", 0, "Ptr"), "Ptr", 0, "Ptr")

    Close() {
        for hwnd in [this.Hwnd, this.Owner]
            if hwnd
                DllCall("DestroyWindow", "Ptr", hwnd)
        for name in this._classes
            DllCall("UnregisterClassW", "Ptr", name.Ptr, "Ptr", DllCall("GetModuleHandle", "Ptr", 0, "Ptr"))
        if this._proc
            CallbackFree(this._proc)
        this.Hwnd := this.Owner := this._proc := 0, this._classes := []
    }

    _WndProc(hwnd, msg, wParam, lParam) {
        if (msg != 0x4A || hwnd != this.Hwnd || NumGet(lParam, 0, "UPtr") != 0x400001)
            return DllCall("DefWindowProcW", "Ptr", hwnd, "UInt", msg, "UPtr", wParam, "Ptr", lParam, "Ptr")
        script := StrGet(NumGet(lParam, A_PtrSize * 2, "Ptr"), NumGet(lParam, A_PtrSize, "UInt") // 2, "UTF-16")
        this.Requests.Push(script)
        if (this.Reply = "" || !RegExMatch(script, "^::copydata (\d+), .+;$", &m))
            return 1
        data := Buffer(StrLen(this.Reply) * 2), copyData := Buffer(A_PtrSize * 3, 0)
        StrPut(this.Reply, data, StrLen(this.Reply), "UTF-16")
        NumPut("UPtr", 0x400000, copyData, 0)
        NumPut("UInt", data.Size, copyData, A_PtrSize)
        NumPut("Ptr", data.Ptr, copyData, A_PtrSize * 2)
        DllCall("SendMessageW", "Ptr", Integer(m[1]), "UInt", 0x4A, "Ptr", hwnd, "Ptr", copyData.Ptr, "Ptr")
        return 1
    }
}
