;===============================================================================
; ListViews.ahk - read the rows of another program's list view (SysListView32) and select one in it (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A list view keeps its text in its own process: LVM_GETITEMTEXT and LVM_SETITEMSTATE take a pointer to an LVITEM, which must be
; in that process too. So an LVITEM and a text buffer are made there (VirtualAllocEx), the messages point at them, and the text is
; read back (ReadProcessMemory). LVITEM holds a pointer, so its layout differs between 32-bit and 64-bit programs (pszText at 20
; or 24, cchTextMax at 24 or 32); the target's bitness decides (IsWow64Process). A 32-bit program only sees the low 4 GB, so the
; memory must be there (it is: VirtualAllocEx gives a 32-bit process addresses in its own space). A 32-bit AutoHotkey can't reach
; a 64-bit program's memory; that is reported, not tried.
; Messages are sent with SendMessageTimeout (a program that hangs doesn't hang ALTRun) to the control's handle directly: thousands
; of rows are read, and AutoHotkey's SendMessage looks the window up each time.
; A program running as administrator can't be opened from a normal process (and Windows blocks the messages, UIPI): Error says so.
; Only the standard list view: lists drawn by DirectUI, WPF or WinUI (File Explorer's file list, the Windows 11 Task Manager) have
; no SysListView32 and aren't read (that would need UI Automation).
;
; Usage:
;   ListViews.IsListView(hwnd)                     whether it is a visible SysListView32
;   ListViews.Read(hwnd [, maxRows, maxColumns])   {Rows: [[column 1, column 2, ...]...], Total, Columns, Ms, Error, Denied}
;   ListViews.Select(hwnd, row)                    selects row (1-based) alone, focused and scrolled into view; true when it is
;                                                  the selected one afterwards
;   ListViews.RowText(hwnd, row [, column])        the text of one cell ("" when it can't be read)
;   ListViews.Layout(is64)                         {Text, Max, Size}: where LVITEM keeps pszText and cchTextMax, and its size
;===============================================================================

class ListViews {
    static TextChars := 1024                                                ; longer cell text is cut (a list of names, not documents)
    static Timeout := 2000                                                  ; ms per message before a program counts as not answering

    static IsListView(hwnd) {
        if !(hwnd && DllCall("IsWindow", "Ptr", hwnd) && DllCall("IsWindowVisible", "Ptr", hwnd))
            return false
        buf := Buffer(512, 0)
        return DllCall("GetClassNameW", "Ptr", hwnd, "Ptr", buf, "Int", 256) && StrGet(buf) = "SysListView32"
    }

    static Layout(is64) => is64 ? {Text: 24, Max: 32, Size: 88} : {Text: 20, Max: 24, Size: 60}

    ; All rows (up to maxRows) and up to maxColumns columns of each (the columns of its header; a list without one has a single column)
    static Read(hwnd, maxRows := 5000, maxColumns := 4) {
        result := {Rows: [], Total: 0, Columns: 0, Ms: 0, Error: "", Denied: false}
        started := A_TickCount
        if !ListViews.IsListView(hwnd)
            return (result.Error := "not a list view", result)
        result.Total := ListViews._Send(hwnd, 0x1004, 0, 0)                 ; LVM_GETITEMCOUNT
        header := ListViews._Send(hwnd, 0x101F, 0, 0)                       ; LVM_GETHEADER
        columns := header ? ListViews._Send(header, 0x1200, 0, 0) : 1       ; HDM_GETITEMCOUNT
        result.Columns := columns := Max(1, Min(columns = "" ? 1 : columns, maxColumns))
        if (result.Total = "")
            return (result.Error := "the program didn't answer", result)
        if !IsObject(mem := ListViews._Open(hwnd, result))
            return result
        try {
            Loop Min(result.Total, maxRows) {
                row := [], index := A_Index - 1
                Loop columns
                    row.Push(ListViews._Text(hwnd, mem, index, A_Index - 1))
                result.Rows.Push(row)
            }
        } finally
            mem.Close()
        result.Ms := A_TickCount - started
        return result
    }

    static RowText(hwnd, row, column := 1) {
        info := {Error: "", Denied: false}
        if !(ListViews.IsListView(hwnd) && IsObject(mem := ListViews._Open(hwnd, info)))
            return ""
        try return ListViews._Text(hwnd, mem, row - 1, column - 1)
        finally mem.Close()
    }

    ; Selects row alone: every row's selection is cleared (item -1), then row is selected and focused (LVIS_SELECTED | LVIS_FOCUSED,
    ; the focus rectangle and the anchor for Shift+arrow), and LVM_ENSUREVISIBLE scrolls to it
    static Select(hwnd, row) {
        info := {Error: "", Denied: false}
        if !(ListViews.IsListView(hwnd) && IsObject(mem := ListViews._Open(hwnd, info)))
            return false
        try {
            item := Buffer(mem.Layout.Size, 0)
            NumPut("UInt", 0, item, 12), NumPut("UInt", 0x3, item, 16)       ; state, stateMask: LVIS_FOCUSED | LVIS_SELECTED
            mem.Write(item)
            ListViews._Send(hwnd, 0x102B, -1, mem.Address)                     ; LVM_SETITEMSTATE: none selected
            NumPut("UInt", 0x3, item, 12)
            mem.Write(item)
            ListViews._Send(hwnd, 0x102B, row - 1, mem.Address)
            ListViews._Send(hwnd, 0x1013, row - 1, 0)                       ; LVM_ENSUREVISIBLE, not partly
            ListViews._Send(hwnd, 0x1043, 0, row - 1)                       ; LVM_SETSELECTIONMARK (lParam: the row): Shift+click / Shift+arrow start here
        } finally
            mem.Close()
        return ListViews._Send(hwnd, 0x100C, -1, 0x2) = row - 1             ; LVM_GETNEXTITEM, LVNI_SELECTED: the first selected
    }

    ; LVM_GETITEMTEXTW: the LVITEM says which cell (iSubItem) and where to write (pszText, cchTextMax); it returns the length
    static _Text(hwnd, mem, index, column) {
        static item := Buffer(88, 0)
        layout := mem.Layout
        DllCall("RtlZeroMemory", "Ptr", item, "UPtr", item.Size)
        NumPut("Int", index, item, 4), NumPut("Int", column, item, 8)
        NumPut(mem.Is64 ? "Int64" : "UInt", mem.Address + layout.Size, item, layout.Text)
        NumPut("Int", ListViews.TextChars, item, layout.Max)
        mem.Write(item, layout.Size)
        length := ListViews._Send(hwnd, 0x1073, index, mem.Address)           ; LVM_GETITEMTEXTW
        if !(length > 0)
            return ""
        return mem.ReadText(layout.Size, Min(length, ListViews.TextChars - 1))
    }

    ; Memory for an LVITEM and the text buffer in the list's process; info.Error / Denied say why not
    static _Open(hwnd, info) {
        pid := 0
        DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "UInt*", &pid)
        mem := RemoteMemory(pid, 88 + ListViews.TextChars * 2)
        if (mem.Error != "") {
            info.Error := mem.Error, info.Denied := mem.Denied
            return ""
        }
        mem.Layout := ListViews.Layout(mem.Is64)
        return mem
    }

    ; "" when the program didn't answer in Timeout ms (or the window is gone)
    static _Send(hwnd, msg, wParam, lParam) {
        result := 0
        if !DllCall("SendMessageTimeoutW", "Ptr", hwnd, "UInt", msg, "Ptr", wParam, "Ptr", lParam, "UInt", 0x2, "UInt", ListViews.Timeout, "Ptr*", &result)   ; SMTO_ABORTIFHUNG
            return ""
        return result
    }
}

; Memory in another process (VirtualAllocEx), for messages whose lParam points at a structure: the structure is written there,
; the message sent with Address, and what the program wrote read back. Close (or letting it go) frees it; Keep leaves it allocated
; (a message that timed out may still be read later by the program, from freed memory otherwise)
class RemoteMemory {
    Error := "", Denied := false, Address := 0, Is64 := false, Layout := ""

    __New(pid, size) {
        this._process := 0, this._keep := false, this.Size := size
        if !pid
            return (this.Error := "its process isn't known")
        if !(this._process := DllCall("OpenProcess", "UInt", 0x1038, "Int", false, "UInt", pid, "Ptr")) {   ; VM_OPERATION | VM_READ | VM_WRITE | QUERY_LIMITED_INFORMATION
            err := A_LastError
            this.Error := "cannot open its process, error " err, this.Denied := (err = 5)   ; ERROR_ACCESS_DENIED: it runs as administrator
            return
        }
        wow64 := 0
        DllCall("IsWow64Process", "Ptr", this._process, "Int*", &wow64)
        this.Is64 := A_Is64bitOS && !wow64
        if (this.Is64 && A_PtrSize = 4)
            return (this.Error := "a 32-bit ALTRun can't reach a 64-bit program's memory")
        if !(this.Address := DllCall("VirtualAllocEx", "Ptr", this._process, "Ptr", 0, "UPtr", size, "UInt", 0x3000, "UInt", 0x04, "Ptr"))   ; MEM_COMMIT | MEM_RESERVE, PAGE_READWRITE
            return (this.Error := "cannot reserve memory in its process")
        if (!this.Is64 && this.Address > 0xFFFFFFFF)                           ; a 32-bit program only sees the low 4 GB
            return (this.Error := "the memory is out of reach of a 32-bit program")
    }

    Write(buf, size := buf.Size, offset := 0) => DllCall("WriteProcessMemory", "Ptr", this._process, "Ptr", this.Address + offset, "Ptr", buf, "UPtr", size, "Ptr", 0)

    Read(buf, size := buf.Size, offset := 0) => DllCall("ReadProcessMemory", "Ptr", this._process, "Ptr", this.Address + offset, "Ptr", buf, "UPtr", size, "Ptr", 0)

    ReadText(offset, chars) {
        buf := Buffer(chars * 2 + 2, 0)
        return this.Read(buf, chars * 2, offset) ? StrGet(buf, chars, "UTF-16") : ""
    }

    Keep() => (this._keep := true)

    Close() {
        if (this.Address && !this._keep)
            DllCall("VirtualFreeEx", "Ptr", this._process, "Ptr", this.Address, "UPtr", 0, "UInt", 0x8000)   ; MEM_RELEASE
        if this._process
            DllCall("CloseHandle", "Ptr", this._process)
        this.Address := 0, this._process := 0
    }

    __Delete() {                                                            ; also called on the prototype when the script exits: nothing to free there
        if this.HasOwnProp("_process")
            this.Close()
    }
}
