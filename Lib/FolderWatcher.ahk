;===============================================================================
; FolderWatcher.ahk - watches folders (with subfolders) for file changes (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Reads with ReadDirectoryChangesW asynchronously; the caller calls Poll() on a timer (no waiting) to get the full paths changed since
; the last time (files / folders added, deleted, renamed; files modified). "*" when it isn't known which: the buffer overflowed (too many at once),
; a read failed, or a folder couldn't be watched for a while and is back (e.g. deleted and created again; retried every RetryMs).
; Uses almost no resources while idle; Wine doesn't support subfolders (only the first level is reported).
; A network folder (UNC or a mapped drive) must answer within ExplorerTabs.NetworkTimeout before it is opened (ReachableFn): asking an
; offline server waits about 21 s on this thread, at start-up and again at every retry. One that doesn't answer is kept as a stopped
; watch and tried again every RetryMs, so it is watched (and "*" reported) once the server is back. IsThere(folder) is the same check
; for scanning a folder.
;
; Usage:
;   watcher := FolderWatcher(["C:\Users\me\Desktop", "D:\Docs"])   folders that can't be opened are skipped, so are those inside another one
;   FolderWatcher(folders, FolderWatcher.NameChanges)              only additions, deletions and renames, no modifications
;   watcher.Count                                                  how many folders are watched or waited for (watcher.Inside: left out, inside another)
;   for fullPath in watcher.Poll()                                 "C:\Users\me\Desktop\a.lnk" or "*"
;   watcher.Stop()                                                 (also stops when the object is released)
;===============================================================================

class FolderWatcher {
    static RetryMs := 30000
    static ReachableFn := (folder) => ExplorerTabs.Reachable(folder)       ; replaced in tests

    ; The folder is there; a network folder only when it answers within ExplorerTabs.NetworkTimeout (no waiting on an offline server)
    static IsThere(folder) => FolderWatcher.ReachableFn.Call(folder) && DirExist(FolderWatcher._ToOpen(folder)) != ""

    ; Folders are kept without a "\" at the end, but to Windows "D:" is the current folder of drive D: (the working directory when it is on that
    ; drive), not its root: opened that way, changes in the root were missed and those in that folder reported with a wrong path
    static _ToOpen(folder) => SubStr(folder, -1) = ":" ? folder "\" : folder
    static NameChanges := 0x1 | 0x2, AllChanges := 0x1 | 0x2 | 0x10    ; file names, folder names (| modified time)

    __New(folders, filter := FolderWatcher.AllChanges) {
        this.Watches := [], this.Inside := 0
        ; Shortest first, so a folder inside one already watched with its subfolders is left out: the Start Menu and its Programs
        ; folder would report each change twice. Only inside one that could be opened, so it is still watched when its parent isn't
        for folder in FolderWatcher._ByLength(folders) {
            if this._Covers(folder) {
                this.Inside++
                continue
            }
            if !FolderWatcher.ReachableFn.Call(RTrim(folder, "\"))          ; a network folder that doesn't answer: tried again later (Poll)
                this.Watches.Push({Folder: RTrim(folder, "\"), Filter: filter, Handle: 0, Event: 0, Pending: false, Disabled: true
                    , RetryAt: A_TickCount + FolderWatcher.RetryMs})
            else if IsObject(watch := FolderWatcher.Create(folder, filter))
                this.Watches.Push(watch)
        }
    }

    _Covers(folder) {
        folder := RTrim(folder, "\")
        for watch in this.Watches
            if (folder = watch.Folder || InStr(folder, watch.Folder "\") = 1)
                return true
        return false
    }

    static _ByLength(folders) {
        sorted := []
        for folder in folders {
            at := sorted.Length + 1
            while (at > 1 && StrLen(sorted[at - 1]) > StrLen(folder))
                at--
            sorted.InsertAt(at, folder)
        }
        return sorted
    }

    Count => this.Watches.Length

    ; The changes that have arrived (no waiting); each folder starts waiting for the next batch right after it is read
    Poll() {
        changes := []
        for index, watch in this.Watches {
            if watch.Disabled {                                             ; couldn't start waiting again last time: reopen when it is time
                if (A_TickCount < watch.RetryAt)
                    continue
                if IsObject(replacement := FolderWatcher.Create(watch.Folder, watch.Filter)) {
                    FolderWatcher.Close(watch)
                    this.Watches[index] := replacement
                    changes.Push("*")                                       ; changes may have been missed while it was stopped
                } else {
                    watch.RetryAt := A_TickCount + FolderWatcher.RetryMs
                }
                continue
            }
            if (DllCall("WaitForSingleObject", "Ptr", watch.Event, "UInt", 0, "UInt") != 0)
                continue
            watch.Pending := false                                          ; signaled = this read has completed
            bytes := 0
            if !DllCall("GetOverlappedResult", "Ptr", watch.Handle, "Ptr", watch.Overlapped, "UInt*", &bytes, "Int", false)
                changes.Push("*")                                           ; the read failed: changes may have been missed
            else if !bytes                                                  ; the buffer overflowed: unknown which, treat it as "everything changed"
                changes.Push("*")
            offset := 0
            while (bytes && offset < bytes) {                               ; FILE_NOTIFY_INFORMATION list
                next := NumGet(watch.Buffer, offset, "UInt"), length := NumGet(watch.Buffer, offset + 8, "UInt")
                changes.Push(watch.Folder "\" StrGet(watch.Buffer.Ptr + offset + 12, length // 2, "UTF-16"))
                if !next
                    break
                offset += next
            }
            if !FolderWatcher._Read(watch) {
                watch.Disabled := true, watch.RetryAt := A_TickCount + FolderWatcher.RetryMs
                changes.Push("*")
            }
        }
        return changes
    }

    Stop() {
        for watch in this.Watches
            FolderWatcher.Close(watch)
        this.Watches := []
    }

    __Delete() => this.Stop()

    ; Opens a folder and starts waiting for changes; "" if it can't be opened
    static Create(folder, filter := FolderWatcher.AllChanges) {
        static FILE_LIST_DIRECTORY := 0x1, SHARE_ALL := 0x7, OPEN_EXISTING := 3, BACKUP_SEMANTICS := 0x02000000, OVERLAPPED := 0x40000000
        folder := RTrim(folder, "\")
        if (folder = "" || !FolderWatcher.IsThere(folder))
            return ""
        handle := DllCall("CreateFileW", "Str", FolderWatcher._ToOpen(folder), "UInt", FILE_LIST_DIRECTORY, "UInt", SHARE_ALL, "Ptr", 0, "UInt", OPEN_EXISTING
            , "UInt", BACKUP_SEMANTICS | OVERLAPPED, "Ptr", 0, "Ptr")
        if (handle = -1 || !handle)
            return ""
        watch := {Folder: folder, Handle: handle, Event: DllCall("CreateEventW", "Ptr", 0, "Int", true, "Int", false, "Ptr", 0, "Ptr")
            , Overlapped: Buffer(A_PtrSize * 2 + 8 + A_PtrSize, 0), Buffer: Buffer(32768), Filter: filter, Pending: false, Disabled: false, RetryAt: 0}
        if !watch.Event {
            DllCall("CloseHandle", "Ptr", handle)
            return ""
        }
        NumPut("Ptr", watch.Event, watch.Overlapped, A_PtrSize * 2 + 8)    ; OVERLAPPED.hEvent
        if !FolderWatcher._Read(watch) {
            FolderWatcher.Close(watch)
            return ""
        }
        return watch
    }

    ; Cancels a pending read and waits until it has really ended (CancelIoEx only requests it); only then can the OVERLAPPED and buffer be freed
    static Close(watch) {
        if watch.Pending {
            DllCall("CancelIoEx", "Ptr", watch.Handle, "Ptr", watch.Overlapped)
            bytes := 0
            DllCall("GetOverlappedResult", "Ptr", watch.Handle, "Ptr", watch.Overlapped, "UInt*", &bytes, "Int", true)
            watch.Pending := false
        }
        if watch.Handle
            DllCall("CloseHandle", "Ptr", watch.Handle), watch.Handle := 0
        if watch.Event
            DllCall("CloseHandle", "Ptr", watch.Event), watch.Event := 0
    }

    ; Starts (again) waiting asynchronously for the next batch of changes in this folder (with subfolders)
    static _Read(watch) {
        DllCall("ResetEvent", "Ptr", watch.Event)
        watch.Pending := DllCall("ReadDirectoryChangesW", "Ptr", watch.Handle, "Ptr", watch.Buffer, "UInt", watch.Buffer.Size, "Int", true
            , "UInt", watch.Filter, "Ptr", 0, "Ptr", watch.Overlapped, "Ptr", 0) ? true : false
        return watch.Pending
    }
}
