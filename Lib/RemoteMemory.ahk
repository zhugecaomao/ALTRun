;===============================================================================
; RemoteMemory.ahk - memory in another program's process, for a message that carries a pointer (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Some messages take a pointer in lParam that the receiving program reads in its own process (BFFM_SETSELECTIONW: the "Browse for
; Folder" dialog, FileDialogs.SelectInBrowseDialog). The data is written there (VirtualAllocEx, WriteProcessMemory), the message
; sent with Address, and what the program wrote read back (ReadProcessMemory). The target's bitness is known from IsWow64Process: a
; 32-bit program only sees the low 4 GB (VirtualAllocEx gives it addresses in its own space), and a 32-bit AutoHotkey can't reach a
; 64-bit program's memory, which is reported, not tried. A program running as administrator can't be opened from a normal process
; (Denied; Windows blocks the messages too, UIPI).
;
; Usage:
;   mem := RemoteMemory(pid, size)    Error ("" when it worked), Denied, Address, Is64
;   mem.Write(buf) / mem.Read(buf) / mem.ReadText(offset, chars)
;   mem.Keep()                        leave it allocated (a message that timed out may still be read later)
;   mem.Close()                       free it (also when the object goes)
;===============================================================================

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
