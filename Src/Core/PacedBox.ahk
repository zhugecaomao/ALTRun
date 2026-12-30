;===============================================================================
; PacedBox.ahk - text put straight into the text box of Windows 11's Notepad (AutoHotkey v2)
;-------------------------------------------------------------------------------
; That box (RichEditD2DPT) reads keys later than they arrive: Ctrl is already up when it handles the V of Ctrl+V, and typed characters
; come out as the last one of them (#572). Sending them one by one with a pause makes it rare, not impossible (on Windows CI
; "eel. 0123-456789" for "Tel. 0123-456789"), so the box is told what to insert instead, as one step for Ctrl+Z.
; Messages overtake keys that are still on their way: what depends on keys just pressed checks the caret or the text before it first.
;
; Usage:
;   box := PacedBox.Focused()                          0 when the focus isn't in such a box
;   PacedBox.Insert(box, text, caretBack)              in place of the selection; caretBack: characters the caret goes back afterwards
;   PacedBox.Replace(box, typed, text, caretBack)      in place of what was just typed (a snippet's abbreviation)
;   PacedBox.AppendToLine(box, text)                   at the end of the caret's line
; false: nothing was changed (the reason is in the log); the caller sends keys, one by one
;===============================================================================

class PacedBox {
    static Classes := "^RichEditD2DPT"

    static Matches(classNN) => classNN != "" && TextTools.Match(classNN, PacedBox.Classes) > 0

    static Focused() {
        try {
            box := ControlGetFocus("A")
            return PacedBox.Matches(ControlGetClassNN(box)) ? box : 0
        }
        return 0
    }

    static Insert(box, text, caretBack := 0) {
        try {
            EditPaste(PacedBox._Lines(text), box)
        } catch as e
            return PacedBox._Failed(e)
        if (caretBack > 0)
            try PacedBox._Selection(box, &from, &to), PacedBox._Select(box, to - caretBack, to - caretBack)
        return true
    }

    static Replace(box, typed, text, caretBack := 0) {
        length := StrLen(typed)
        try {
            loop 25 {
                PacedBox._Selection(box, &from, &to)
                if (from = to && PacedBox._Before(box, to, length) = typed) {
                    PacedBox._Select(box, to - length, to)
                    if PacedBox.Insert(box, text, caretBack)
                        return true
                    PacedBox._Select(box, to, to)
                    return false
                }
                Sleep(20)
            }
            throw Error("the abbreviation isn't before the caret")
        } catch as e
            return PacedBox._Failed(e)
    }

    static AppendToLine(box, text) {
        static EM_LINEINDEX := 0xBB, EM_LINELENGTH := 0xC1
        try {
            loop 10 {
                start := PacedBox._Ask(box, EM_LINEINDEX, -1), lineEnd := start + PacedBox._Ask(box, EM_LINELENGTH, start)
                PacedBox._Select(box, lineEnd, lineEnd)
                Sleep(30)                                                   ; a key that selects may still be on its way: the text would replace the selection
                PacedBox._Selection(box, &from, &to)
                if (from = lineEnd && to = lineEnd && start + PacedBox._Ask(box, EM_LINELENGTH, start) = lineEnd)
                    return PacedBox.Insert(box, text)
            }
            throw Error("the caret keeps moving")
        } catch as e
            return PacedBox._Failed(e)
    }

    ; The characters before position in its line (at most count)
    static _Before(box, position, count) {
        static EM_LINEINDEX := 0xBB
        before := SubStr(EditGetLine(EditGetCurrentLine(box), box), 1, position - PacedBox._Ask(box, EM_LINEINDEX, -1))
        return SubStr(before, -count)
    }

    static _Selection(box, &from, &to) {
        static EM_GETSEL := 0xB0                                            ; the return value has only 16 bits for each
        start := Buffer(4, 0), end := Buffer(4, 0)
        PacedBox._Ask(box, EM_GETSEL, start.Ptr, end.Ptr)
        from := NumGet(start, "UInt"), to := NumGet(end, "UInt")
    }

    static _Select(box, from, to) => PacedBox._Ask(box, 0xB1, from, to)     ; EM_SETSEL
    static _Ask(box, msg, wParam, lParam := 0) => SendMessage(msg, wParam, lParam, box, , , , , 1000)
    static _Lines(text) => StrReplace(StrReplace(StrReplace(text, "`r`n", "`n"), "`r", "`n"), "`n", "`r`n")

    static _Failed(e) {
        Logger.Debug("PacedBox: keys are sent instead - " e.Message)
        return false
    }
}
