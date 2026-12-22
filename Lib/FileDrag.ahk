;===============================================================================
; FileDrag.ahk - drag files / folders with the mouse from a window of this program to another program (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The data is the shell's own data object for the items (IShellItemArray → BHID_DataObject), the same one Explorer drags: other
; programs get CF_HDROP, file names and file contents as from Explorer. SHDoDragDrop makes its own drop source (left button held;
; Esc cancels) and shows the shell's drag image with its hint ("Copy to ...").
;
; A script thread that runs during the drag (a timer, a WinEvent callback) takes messages from the queue the drag loop reads: an Esc
; reached the search window and never the loop, which then still dropped the file, and after a release it missed, the drag went on
; until the next mouse event (Windows CI, 2026-12-22). The loop only looks at real input (posted messages don't reach it), so the
; input it missed is made again.
;
;   effect := FileDrag.Start(hwnd, ["C:\a.txt"])               while the left button is down (from LVN_BEGINDRAG); waits until it's dropped
;   FileDrag.Cancel()                                          Esc arrived in the program: true when a drag was going on (it gets the Esc)
;   effect: FileDrag.Copy / Link (/ Move when allowed), 0 when cancelled, dropped where it can't go, or the paths couldn't be read
;
; Only copy and link are offered by default: dragging a search result somewhere never moves the user's file (Explorer would move it
; within the same drive otherwise)
;===============================================================================

class FileDrag {
    static Copy := 1, Move := 2, Link := 4
    static DRAGDROP_S_DROP := 0x40100
    static WatchMs := 100
    static _active := false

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
            FileDrag._active := true
            SetTimer(watchTimer, FileDrag.WatchMs)
            try hr := DllCall("shell32\SHDoDragDrop", "Ptr", hwnd, "Ptr", dataObject, "Ptr", 0, "UInt", allowed, "UInt*", &effect, "Int")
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
        Logger.Debug("FileDrag: Esc arrived in the program, sent to the drag again")
        DllCall("keybd_event", "UChar", 0x1B, "UChar", 1, "UInt", 0, "UPtr", 0)
        DllCall("keybd_event", "UChar", 0x1B, "UChar", 1, "UInt", 2, "UPtr", 0)   ; KEYEVENTF_KEYUP
        return true
    }

    ; The button is up but the loop still has the mouse: it missed the release. Any mouse input makes it look at the button again; the
    ; pointer doesn't move
    static _Watch() {
        if (!FileDrag._active || (DllCall("GetKeyState", "Int", 1, "Short") & 0x8000) || !DllCall("GetCapture", "Ptr"))   ; VK_LBUTTON: the primary button, also when swapped
            return
        Logger.Debug("FileDrag: the release was missed, waking the drag")
        DllCall("mouse_event", "UInt", 0x1, "UInt", 0, "UInt", 0, "UInt", 0, "UPtr", 0)   ; MOUSEEVENTF_MOVE by 0, 0
    }

    static _Guid(text) {
        guid := Buffer(16)
        DllCall("ole32\CLSIDFromString", "WStr", text, "Ptr", guid)
        return guid
    }
}
