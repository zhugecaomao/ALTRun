;===============================================================================
; FakeZSDesk.ahk - a stand-in for a ZSDesk file window in the tests (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A tiny visible top-level window with ZSDesk's class (ZSDesk.Native.Explorer) and, as ZSDesk 0.3.6+ makes it for Listary, a
; hidden child window (ZSDesk.Listary.Folder.v1) whose text is the folder of the tab shown ("" for a search or a virtual
; location). FileManagers.ZSDeskFolder reads that text.
;
; Usage:
;   fake := FakeZSDesk("D:\Work")
;   fake.Folder := ""                               ; the tab shown is no folder
;   fake.Close()                                    ; always (try / finally): the classes can be registered only once
;===============================================================================

class FakeZSDesk {
    Hwnd := 0, Endpoint := 0, _classes := []

    __New(folder := "") {
        instance := DllCall("GetModuleHandle", "Ptr", 0, "Ptr")
        proc := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "user32", "Ptr"), "AStr", "DefWindowProcW", "Ptr")
        for className in [FileManagers.ZSDeskClass, FileManagers.ZSDeskFolderClass] {
            name := Buffer(StrPut(className, "UTF-16") * 2)
            StrPut(className, name, "UTF-16")
            p := A_PtrSize, wc := Buffer(16 + 8 * p, 0)                     ; WNDCLASSEXW
            NumPut("UInt", wc.Size, wc, 0)
            NumPut("Ptr", proc, wc, 8)
            NumPut("Ptr", instance, wc, 16 + p)
            NumPut("Ptr", name.Ptr, wc, 16 + 6 * p)
            if !DllCall("RegisterClassExW", "Ptr", wc, "UShort")
                throw Error("FakeZSDesk: RegisterClassExW failed (" A_LastError ")")
            this._classes.Push(name)
        }
        ; WS_POPUP | WS_VISIBLE (WinExist finds only visible windows); WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE: no taskbar button, no focus
        this.Hwnd := DllCall("CreateWindowExW", "UInt", 0x08000080, "Ptr", this._classes[1].Ptr, "Str", "ALTRun Fake ZSDesk", "UInt", 0x90000000
            , "Int", 0, "Int", 0, "Int", 1, "Int", 1, "Ptr", 0, "Ptr", 0, "Ptr", instance, "Ptr", 0, "Ptr")
        this.Endpoint := this.Hwnd ? DllCall("CreateWindowExW", "UInt", 0x08000000, "Ptr", this._classes[2].Ptr, "Ptr", 0, "UInt", 0x40000000   ; WS_CHILD, hidden
            , "Int", 0, "Int", 0, "Int", 0, "Int", 0, "Ptr", this.Hwnd, "Ptr", 0, "Ptr", instance, "Ptr", 0, "Ptr") : 0
        if !this.Endpoint
            throw Error("FakeZSDesk: CreateWindowExW failed (" A_LastError ")")
        this.Folder := folder
    }

    Folder {
        set => DllCall("SetWindowTextW", "Ptr", this.Endpoint, "Str", value)
    }

    Close() {
        if this.Hwnd
            DllCall("DestroyWindow", "Ptr", this.Hwnd), this.Hwnd := 0, this.Endpoint := 0
        for name in this._classes
            DllCall("UnregisterClassW", "Ptr", name.Ptr, "Ptr", DllCall("GetModuleHandle", "Ptr", 0, "Ptr"))
        this._classes := []
    }
}
