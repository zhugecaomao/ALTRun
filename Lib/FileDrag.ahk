;===============================================================================
; FileDrag.ahk - drag files / folders with the mouse from a window of this program to another program (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The data is the shell's own data object for the items (IShellItemArray → BHID_DataObject), the same one Explorer drags: other
; programs get CF_HDROP, file names and file contents as from Explorer. SHDoDragDrop shows the shell's drag image.
;
; The drop source is ours, not the shell's: a script thread that runs during the drag (a timer, a WinEvent callback) takes messages
; from the queue the drag loop reads, so an Esc could reach the script and never the loop, which then still dropped the file on
; release (Windows CI, 2026-12-22). The program hands such an Esc to FileDrag.Cancel, and the source answers "cancel" from then on.
;
;   effect := FileDrag.Start(hwnd, ["C:\a.txt"])               while the left button is down (from LVN_BEGINDRAG); waits until it's dropped
;   FileDrag.Cancel()                                          Esc arrived in the program: true when a drag was going on (it ends now)
;   effect: FileDrag.Copy / Link (/ Move when allowed), 0 when cancelled, dropped where it can't go, or the paths couldn't be read
;
; Only copy and link are offered by default: dragging a search result somewhere never moves the user's file (Explorer would move it
; within the same drive otherwise)
;===============================================================================

class FileDrag {
    static Copy := 1, Move := 2, Link := 4
    static DRAGDROP_S_DROP := 0x40100, DRAGDROP_S_CANCEL := 0x40101, DRAGDROP_S_USEDEFAULTCURSORS := 0x40102
    static WatchMs := 100
    static _active := false, _cancelled := false

    static Start(hwnd, paths, allowed := FileDrag.Copy | FileDrag.Link) {
        static ole := DllCall("ole32\OleInitialize", "Ptr", 0, "Int")       ; DoDragDrop needs OLE on this thread (S_FALSE when it already was)
        static BHID_DataObject := FileDrag._Guid("{B8C0BD9F-ED24-455C-83E6-D5390C4FE8C4}")
        static IID_IDataObject := FileDrag._Guid("{0000010E-0000-0000-C000-000000000046}")
        if (!IsObject(paths) || !paths.Length)
            return 0
        pidls := Buffer(A_PtrSize * paths.Length, 0), count := 0, items := 0, dataObject := 0, started := A_TickCount
        try {
            for filePath in paths {
                pidl := 0
                hr := DllCall("shell32\SHParseDisplayName", "WStr", filePath, "Ptr", 0, "Ptr*", &pidl, "UInt", 0, "Ptr", 0, "Int")
                if (hr < 0 || !pidl) {
                    Logger.Warn("FileDrag: cannot read " filePath " (0x" Format("{:08X}", hr & 0xFFFFFFFF) ")")
                    return 0
                }
                NumPut("Ptr", pidl, pidls, count++ * A_PtrSize)
            }
            if (DllCall("shell32\SHCreateShellItemArrayFromIDLists", "UInt", count, "Ptr", pidls, "Ptr*", &items, "Int") < 0 || !items)
                return 0
            ComCall(3, items, "Ptr", 0, "Ptr", BHID_DataObject, "Ptr", IID_IDataObject, "Ptr*", &dataObject)   ; IShellItemArray::BindToHandler
            effect := 0
            ; Tests\Integration\FileDragCheck.ahk waits for this line: Esc before the drag loop isn't the drag's. The times and the left button's
            ; state are for a drop that was never seen (once on Windows CI, 2026-11-30: the loop went on for 10 s after the release)
            Logger.Debug("FileDrag: dragging " count " item(s), prepared in " (A_TickCount - started) " ms, left button " (GetKeyState("LButton") ? "down" : "up"))
            loopStart := A_TickCount
            static watchTimer := () => FileDrag._Watch()
            FileDrag._cancelled := false, FileDrag._active := true
            SetTimer(watchTimer, FileDrag.WatchMs)
            try hr := DllCall("shell32\SHDoDragDrop", "Ptr", hwnd, "Ptr", dataObject, "Ptr", FileDrag._Source(), "UInt", allowed, "UInt*", &effect, "Int")
            finally {
                SetTimer(watchTimer, 0)
                FileDrag._active := false
            }
            Logger.Debug("FileDrag: " count " item(s), result 0x" Format("{:X}", hr & 0xFFFFFFFF) ", effect " effect ", after " (A_TickCount - loopStart)
                . " ms, left button " (GetKeyState("LButton") ? "down" : "up"))
            return (hr = FileDrag.DRAGDROP_S_DROP) ? effect : 0
        } catch as e {
            Logger.Warn("FileDrag: " e.Message)
            return 0
        } finally {
            if dataObject
                ObjRelease(dataObject)
            if items
                ObjRelease(items)
            Loop count
                DllCall("ole32\CoTaskMemFree", "Ptr", NumGet(pidls, (A_Index - 1) * A_PtrSize, "Ptr"))
        }
    }

    static Cancel() {
        if !FileDrag._active
            return false
        Logger.Debug("FileDrag: Esc arrived in the program, cancelling")
        FileDrag._cancelled := true
        FileDrag._Wake()
        return true
    }

    ; The button's release can be taken from the loop as Esc can, and it asks the source only when a message comes in: without one the
    ; drag stayed "held" until the mouse moved again. So while the loop still has the mouse and there is something to tell it, wake it
    static _Watch() {
        static ticks := 0
        if (!FileDrag._active || (DllCall("GetKeyState", "Int", 1, "Short") & 0x8000)) {
            if (FileDrag._active && !(DllCall("GetAsyncKeyState", "Int", 1, "Short") & 0x8000))
                Logger.Debug("PROBE watch: GetKeyState down, GetAsyncKeyState up")
            ticks := 0
            return
        }
        capture := DllCall("GetCapture", "Ptr"), name := "", ticks++
        try name := WinGetClass(capture)
        Logger.Debug("PROBE watch: up, tick " ticks ", capture " capture " " name)
        if (ticks = 6 && capture)
            DllCall("PostMessageW", "Ptr", capture, "UInt", 0x202, "Ptr", 0, "Ptr", 0), Logger.Debug("PROBE watch: posted WM_LBUTTONUP")
        else if (ticks = 12)
            DllCall("mouse_event", "UInt", 1, "UInt", 1, "UInt", 0, "UInt", 0, "UPtr", 0), Logger.Debug("PROBE watch: real move")
        else if (ticks = 18)
            DllCall("mouse_event", "UInt", 4, "UInt", 0, "UInt", 0, "UInt", 0, "UPtr", 0), Logger.Debug("PROBE watch: real release")
        else if (ticks > 1 && ticks < 5)
            FileDrag._Wake()
    }

    static _Wake() {
        if !(capture := DllCall("GetCapture", "Ptr"))                       ; the loop has ended (the target may still be busy with the drop)
            return
        point := Buffer(8, 0)
        DllCall("GetCursorPos", "Ptr", point), DllCall("ScreenToClient", "Ptr", capture, "Ptr", point)
        DllCall("PostMessageW", "Ptr", capture, "UInt", 0x200, "Ptr", 0, "Ptr", (NumGet(point, 4, "Int") & 0xFFFF) << 16 | NumGet(point, 0, "Int") & 0xFFFF)   ; WM_MOUSEMOVE
    }

    ; Our IDropSource, one for the life of the program (so AddRef / Release only answer): QueryInterface, AddRef, Release,
    ; QueryContinueDrag, GiveFeedback
    static _Source() {
        static table := Buffer(5 * A_PtrSize), object := Buffer(A_PtrSize, 0)
        if !NumGet(object, "Ptr") {
            for index, method in [CallbackCreate((self, iid, out) => FileDrag._QueryInterface(self, iid, out), "F"), CallbackCreate((*) => 1, "F", 1)
                , CallbackCreate((*) => 1, "F", 1), CallbackCreate((self, escape, keys) => FileDrag._QueryContinue(escape, keys), "F")
                , CallbackCreate((*) => FileDrag.DRAGDROP_S_USEDEFAULTCURSORS, "F", 2)]
                NumPut("Ptr", method, table, (index - 1) * A_PtrSize)
            NumPut("Ptr", table.Ptr, object)
        }
        return object.Ptr
    }

    static _QueryInterface(self, iid, out) {
        first := NumGet(iid, 0, "UInt")                                     ; IUnknown {00000000-...}, IDropSource {00000121-0000-0000-C000-000000000046}
        known := (first = 0 || first = 0x121) && NumGet(iid, 4, "UInt") = 0 && NumGet(iid, 8, "Int64") = 0x46000000000000C0
        NumPut("Ptr", known ? self : 0, out)
        return known ? 0 : 0x80004002                                       ; E_NOINTERFACE
    }

    ; escape, keys: 32-bit values, the upper half of the parameters is not cleared. As in the shell's own source, the other mouse button cancels
    static _QueryContinue(escape, keys) {
        static last := ""
        if (last != (now := (escape & 0xFFFFFFFF) " " (keys & 0xFFFFFFFF)))
            Logger.Debug("PROBE continue: escape, keys " (last := now))
        if ((escape & 0xFFFFFFFF) || FileDrag._cancelled || (keys & 0x2))   ; MK_RBUTTON
            return FileDrag.DRAGDROP_S_CANCEL
        return (keys & 0x1) ? 0 : FileDrag.DRAGDROP_S_DROP                  ; MK_LBUTTON: still held
    }

    static _Guid(text) {
        guid := Buffer(16)
        DllCall("ole32\CLSIDFromString", "WStr", text, "Ptr", guid)
        return guid
    }
}
