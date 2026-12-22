;===============================================================================
; FileDragBusy.ahk - for the File Drag check: script threads that run while a file is dragged out (AutoHotkey v2)
;-------------------------------------------------------------------------------
; file-drag.yml adds it to its copy of ALTRun.ahk ("busy" job). Each thread checks for messages as any timer or WinEvent callback that
; takes a while does, so some of the drag's own messages (Esc, the button's release) arrive in the script instead of the drag loop:
; without FileDrag's own drop source about one Esc in ten didn't cancel and the file was copied (2026-12-22). Both kinds are needed:
; Windows calls a callback also where AutoHotkey holds back its timers.
;===============================================================================
class FileDragBusy {
    static EveryMs := 100, ForMs := 30

    static __New() {
        SetTimer(() => FileDragBusy.Run(), FileDragBusy.EveryMs)
        DllCall("SetTimer", "Ptr", 0, "Ptr", 0, "UInt", FileDragBusy.EveryMs + 30, "Ptr", CallbackCreate((*) => FileDragBusy.Run(), , 4), "Ptr")
    }

    static Run() {
        start := A_TickCount
        while (FileDrag._active && A_TickCount - start < FileDragBusy.ForMs)
            Sleep(-1)
    }
}
