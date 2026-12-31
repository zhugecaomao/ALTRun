;===============================================================================
; BlenderDialog.ahk - the file window Blender draws itself (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Open, Save As, Import, Export... all use one window without any controls, and UI Automation sees nothing in it. Every window of Blender is the
; same class, so this one is told by its title, as Blender has it in ALTRun's four languages. (With File Browser set to "Maximized Area" in
; Blender's Preferences → Interface the files are shown in the main window: no window of its own, nothing to recognize.)
; The jump is Blender's own Ctrl+L: it edits the folder's box, the folder is pasted, Enter goes there; the file name stays as it is.
; What Blender does (3.6, 4.2, 4.5 and 5.3 on Windows CI, 2026-12), and so what the code has to do:
;   - its keys belong to what is under the mouse: with the mouse outside the window Ctrl+L does nothing, and telling the window that the mouse
;     moved (WM_MOUSEMOVE) isn't enough. So the mouse goes there for the moment, and back
;   - no way to see which box is being edited but Ctrl+C: it copies the box's text, and nothing when none is. Nothing is pasted before it copied
;     a folder, and Enter, which would save or open the file with no box being edited, only follows when the box holds the folder
;   - its copies have no owner window, those of other programs do (CopiedIt)
;   - while the file name is being edited Ctrl+L does nothing: Enter first, which only takes the name
;   - a window that opens is in front a few ms before it has its title and its place: see "candidate" in QuickSwitch and CoveredMs here
;
; Usage:
;   BlenderDialog.Is(hwnd)               Blender's file window, and the check box in Preferences is ticked
;   BlenderDialog.Jump(folder, dialog)   false when it didn't get there
;===============================================================================

class BlenderDialog {
    static WindowClass := "GHOST_WindowClass"
    static Titles := "Blender File View|Blender文件视图|Blender 檔案檢視|Blenderファイルビュー"
    static WaitMs := 4000                                                   ; for it to edit the folder's box; it may be busy with a scene
    static BorrowMs := 10000                                                ; longer than a jump can take

    static Is(hwnd) {
        if !QuickSwitch._Matches("ahk_group ALTRunBlenderDialogs", hwnd)
            return false
        try return BlenderDialog.IsTitle(WinGetTitle("ahk_id " hwnd))
        return false
    }

    static LooksLike(exe, winClass, title) => exe = "blender.exe" && winClass = BlenderDialog.WindowClass && BlenderDialog.IsTitle(title)

    static IsTitle(title) => title != "" && InStr("|" BlenderDialog.Titles "|", "|" title "|", true) > 0

    static Jump(folder, dialog) {
        FileDialogs.LastTyped := true
        ClipboardData.Borrow(BlenderDialog.BorrowMs), saved := ClipboardData.Save(&ok)
        if !ok                                                              ; (logged)
            return false
        mouse := 0
        try {
            mouse := BlenderDialog._MouseInto(dialog)
            BlenderDialog._Jump(folder, dialog)
            return true
        } catch as e
            return (Logger.Warn("QuickSwitch: no jump in the Blender window - " e.Message), false)
        finally {
            if mouse
                BlenderDialog._MouseBack(mouse)
            ClipboardData.Write(saved), ClipboardData.Borrow(500)
        }
    }

    static _Jump(folder, dialog) {
        started := A_TickCount, asked := 0, pasted := 0
        loop {
            BlenderDialog._MustBeInFront(dialog), asked++
            shown := BlenderDialog._Copied("^l", 800)
            if BlenderDialog.IsFolder(shown)
                break
            if (A_TickCount - started > BlenderDialog.WaitMs)
                throw Error("it doesn't edit the folder's box")
            if (shown != "")
                BlenderDialog._MustBeInFront(dialog), SendInput("{Enter}")  ; another box was being edited
        }
        loop {                                                              ; again when a copy asked for above came late, over the folder
            BlenderDialog._MustBeInFront(dialog), pasted++
            if !ClipboardData.Write(folder)
                throw Error("the clipboard is busy")
            if (BlenderDialog._Copied("^a^v", 2000) = folder)
                break
            if (A_TickCount - started > BlenderDialog.WaitMs) {
                if WinActive("ahk_id " dialog)
                    SendInput("{Esc}")                                      ; the box is still being edited: as it was
                throw Error("the folder's box didn't take the folder")
            }
        }
        BlenderDialog._MustBeInFront(dialog)
        SendInput("{Enter}")
        if Logger.Enabled
            Logger.Debug("QuickSwitch: Blender's folder box took [" folder "] after " (A_TickCount - started) " ms (asked for " asked ", pasted " pasted " times)")
    }

    static _MustBeInFront(dialog) {
        if !WinActive("ahk_id " dialog)
            throw Error("it isn't in front any more")
    }

    ; Sends the keys, then copies: the text of the box being edited, "" when none is (or not within ms). The clipboard's number tells
    ; that something was copied. Emptying it first instead would take away what Blender has yet to paste: it reads the keys later
    static _Copied(keys, ms) {
        before := DllCall("GetClipboardSequenceNumber", "UInt"), SendInput(keys "^a^c"), started := A_TickCount
        loop {
            now := DllCall("GetClipboardSequenceNumber", "UInt")
            if (now != before && DllCall("IsClipboardFormatAvailable", "UInt", 13) && BlenderDialog.CopiedIt()) {   ; CF_UNICODETEXT
                text := ClipboardData.ReadText()
                if (DllCall("GetClipboardSequenceNumber", "UInt") = now)    ; else another program came in between
                    return text
            }
            if (A_TickCount - started > ms)
                return ""
            FileDialogs.Rest(10)
        }
    }

    ; What is on the clipboard now can be from Blender: it puts it there without a window, most other programs with one of theirs. Text of
    ; another program taken for Blender's was followed by an Enter with no box being edited, which saves over the file or opens it
    static CopiedIt() {
        if !(owner := DllCall("GetClipboardOwner", "Ptr"))
            return true
        try return WinGetProcessName("ahk_id " owner) = "blender.exe"
        return false
    }

    ; "C:\...", "\\server\..." (Blender may write "/"); a file name is none
    static IsFolder(text) => TextTools.Match(text, "^([A-Za-z]:|[\\/]{2})") > 0

    ; The mouse into the window, unless it is there: {From, At: a point}, 0 when it stays. Either way it moves by a pixel, as Blender only
    ; knows where it is once it moved. A window that has just opened may not be in its place yet: waited for (CoveredMs)
    static CoveredMs := 1000
    static _MouseInto(dialog) {
        point := BlenderDialog._Mouse(), started := A_TickCount
        loop {
            if BlenderDialog._Shows(dialog, point.X, point.Y)
                return (BlenderDialog._MoveTo(point), 0)
            WinGetClientPos(&x, &y, &w, &h, "ahk_id " dialog)
            for down in [45, 25, 65, 10, 85]                                ; percent; ALTRun's folder panel or another window may cover a part
                if BlenderDialog._Shows(dialog, px := x + w * 60 // 100, py := y + h * down // 100) {
                    BlenderDialog._MoveTo({X: px, Y: py})
                    return {From: point, At: {X: px, Y: py}}
                }
            if (A_TickCount - started > BlenderDialog.CoveredMs)
                throw Error("it is covered by other windows")
            Sleep(20)
        }
    }

    ; As a move of the mouse itself, so it comes before the keys sent next
    static _MoveTo(point) {
        DllCall("SetCursorPos", "Int", point.X - 1, "Int", point.Y)
        MouseMove(1, 0, 0, "R")
    }

    ; Not when it was moved by hand meanwhile
    static _MouseBack(mouse) {
        now := BlenderDialog._Mouse()
        if (Abs(now.X - mouse.At.X) <= 2 && Abs(now.Y - mouse.At.Y) <= 2)
            DllCall("SetCursorPos", "Int", mouse.From.X, "Int", mouse.From.Y)
    }

    static _Mouse() => (DllCall("GetCursorPos", "Ptr", point := Buffer(8, 0)), {X: NumGet(point, 0, "Int"), Y: NumGet(point, 4, "Int")})

    ; This point is in the window's inside (not its title bar) and no other window covers it
    static _Shows(dialog, x, y) {
        WinGetClientPos(&left, &top, &w, &h, "ahk_id " dialog)
        if (x < left || y < top || x >= left + w || y >= top + h)
            return false
        at := DllCall("WindowFromPoint", "Int64", (y << 32) | (x & 0xFFFFFFFF), "Ptr")
        return at && DllCall("GetAncestor", "Ptr", at, "UInt", 2, "Ptr") = dialog   ; GA_ROOT
    }
}
