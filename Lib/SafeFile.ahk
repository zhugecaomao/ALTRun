;===============================================================================
; SafeFile.ahk - writing a file so that a crash or power cut halfway can't damage it, and reading one that is busy (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Writes a temporary file in the same folder, flushes it to the disk, then replaces the original (MoveFileEx with
; MOVEFILE_WRITE_THROUGH: the rename is on the disk too before it returns). Without the flush, a power cut or blue screen right
; after saving could leave the new file zero-filled once the old one is gone. Creates the folder if needed; UTF-8 without BOM.
; Sync folders such as OneDrive and antivirus software hold a just-changed file for a moment: on failure retry every 100 ms,
; up to MoveTries times, then throw (the original is kept, the temporary file deleted).
; The original is replaced only by a complete file: AutoHotkey's File object doesn't report a write that failed (a full disk, a quota),
; so the size on the disk is compared with the size it should have. Before that check a full disk left settings cut short, reported as saved
;
; Writes of the same file can overlap: while one waits to retry (Sleep), a timer or hotkey thread may write the file again. So
; each write has a temporary file of its own (<file>.<process id>.<count>.tmp; one shared name let the second write delete the
; first one's, which then failed after 2 s of retries), and a write that finds a later write of the same file already done
; keeps that newer content and drops its own instead of putting older content over it. A temporary file that has gone
; (ERROR_FILE_NOT_FOUND / ERROR_PATH_NOT_FOUND) isn't retried: it can't come back
;
; In a OneDrive folder the temporary file is written in LocalDir on this PC and moved over: OneDrive holds the ones in its folder, which then
; stay behind. Only there, as a file moved keeps the permissions of the folder it was made in: in a folder other users of the PC share they
; couldn't open it any more. Next to the file as elsewhere when that folder is on another drive (a move there isn't one step) or can't be used
;
; A temporary file stays behind when the program is ended before the rename, or when another program still holds it after the last try
; (it can't be deleted then either): CleanUp deletes the old ones
;
; Usage:
;   SafeFile.WriteText("x.txt", text)
;   SafeFile.Write("x.bin", (out) => out.RawWrite(buf, buf.Size), buf.Size)   writer gets the File object (opened as UTF-8 without BOM);
;                                            then how many bytes it writes
;   count := SafeFile.CleanUp(folder, "i)^x\.txt$")   deletes temporary files left behind in folder by writes of the files that match, a day old or more
;   text := SafeFile.ReadText("x.txt")       tries again while the file is busy, then throws; never "" for a file that couldn't be read
;===============================================================================

#Include %A_LineFile%\..\TextTools.ahk                                         ; TextTools.Match, for CleanUp

class SafeFile {
    static MoveTries := 20
    static LocalDir := EnvGet("LOCALAPPDATA") != "" ? EnvGet("LOCALAPPDATA") "\ALTRun\Temp" : ""
    static _count := 0, _saved := Map()                                    ; writes started; file -> number of the last write that replaced it
    static _beside := Map()                                                ; OneDrive folders LocalDir doesn't work for

    static WriteText(file, text) {
        bytes := Buffer(StrPut(text, "UTF-8")), size := bytes.Size - 1      ; without the terminating 0
        StrPut(text, bytes, "UTF-8")
        SafeFile.Write(file, (out) => out.RawWrite(bytes, size), size)
    }

    ; Reads a data file. The same sync folders and antivirus software, or a program writing it, can hold the file for a moment: on failure
    ; it is read again every ReadWaitMs, up to tries times, then the error is thrown (at once when the file isn't there). A caller must
    ; not take a file that couldn't be read for an empty or damaged one: it would write new content over a good file
    static ReadTries := 10, ReadWaitMs := 200
    static readFn := (file, encoding) => FileRead(file, encoding)           ; replaced in the tests

    static ReadText(file, encoding := "UTF-8", tries := SafeFile.ReadTries) {
        Loop tries {
            try return SafeFile.readFn.Call(file, encoding)
            catch OSError as e {
                if (A_Index >= tries || e.Number = 2 || e.Number = 3)       ; ERROR_FILE_NOT_FOUND / ERROR_PATH_NOT_FOUND: waiting doesn't help
                    throw e
            }
            Sleep(SafeFile.ReadWaitMs)
        }
    }

    static flushFn := (handle) => DllCall("FlushFileBuffers", "Ptr", handle) ? 0 : A_LastError   ; 0 or the error's number; replaced in the tests

    static moveFn := (from, target) => DllCall("MoveFileEx", "Str", from, "Str", target, "UInt", 0x9) ? 0 : A_LastError   ; MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH; the same

    ; writer(out) writes the content into out, a File object open for writing (UTF-8 without BOM for text; RawWrite for binary data);
    ; size: how many bytes that is. Throws when fewer (or more) are in the file
    static Write(file, writer, size) {
        SplitPath(file, &name, &dir)
        if (dir != "")
            DirCreate(dir)
        seq := ++SafeFile._count, key := StrLower(file), isLocal := SafeFile._InOneDrive(file) && !SafeFile._beside.Has(StrLower(dir))
        if isLocal
            try DirCreate(SafeFile.LocalDir)
        tmpFile := (isLocal ? SafeFile.LocalDir "\" name : file) "." DllCall("GetCurrentProcessId", "UInt") "." seq ".tmp"
        try out := FileOpen(tmpFile, "w", "UTF-8-RAW")
        catch OSError as e {
            if isLocal
                return SafeFile._WriteBeside(dir, file, writer, size)
            throw e
        }
        try {
            writer(out)
            code := SafeFile.flushFn.Call(out.Handle)                       ; reading Handle writes AutoHotkey's buffer to the file; then Windows' cache to the disk
            if (code && code != 1 && code != 50)                            ; ERROR_INVALID_FUNCTION / ERROR_NOT_SUPPORTED: a drive that can't flush (some network and virtual ones)
                throw OSError(code, -1, tmpFile)
            if ((written := out.Length) != size)                            ; 112 = ERROR_DISK_FULL: its text in Windows' language
                throw Error(OSError(112).Message " (" written " / " size " bytes)", -1, tmpFile)
        } catch as e {
            out.Close()
            try FileDelete(tmpFile)
            throw e
        }
        out.Close()
        Loop SafeFile.MoveTries {
            if (SafeFile._saved.Get(key, 0) > seq) {                       ; a later write of this file is already on the disk
                try FileDelete(tmpFile)
                return
            }
            if !(code := SafeFile.moveFn.Call(tmpFile, file)) {
                SafeFile._saved[key] := seq
                return
            }
            if (isLocal && code = 17) {                                    ; ERROR_NOT_SAME_DEVICE
                try FileDelete(tmpFile)
                return SafeFile._WriteBeside(dir, file, writer, size)
            }
            if (A_Index = SafeFile.MoveTries || code = 2 || code = 3) {
                try FileDelete(tmpFile)
                throw OSError(code, -1, file)
            }
            Sleep(100)
        }
    }

    static _WriteBeside(dir, file, writer, size) => (SafeFile._beside[StrLower(dir)] := true, SafeFile.Write(file, writer, size))

    static _InOneDrive(file) {
        for name in ["OneDrive", "OneDriveConsumer", "OneDriveCommercial"]  ; environment variables OneDrive sets: the last one used, personal, work
            if (SafeFile.LocalDir != "" && (root := RTrim(EnvGet(name), "\")) != "" && InStr(file, root "\") = 1)
                return true
        return false
    }

    ; Deletes the temporary files that writes left behind in folder (not its subfolders) and returns how many. Only of the files whose name
    ; matches filePattern: the folder may hold other programs' files. Only from days ago: a write of another running copy may be going on
    static CleanUp(folder, filePattern, days := 1) {
        count := 0
        Loop Files RTrim(folder, "\") "\*.tmp", "F" {
            if (!TextTools.Match(A_LoopFileName, "i)^(.+)\.\d+\.\d+\.tmp$", &m) || !TextTools.Match(m[1], filePattern)
                || DateDiff(A_Now, A_LoopFileTimeModified, "Hours") < days * 24)
                continue
            try FileDelete(A_LoopFilePath), count++                         ; still held: the next start tries again
        }
        return count
    }
}
