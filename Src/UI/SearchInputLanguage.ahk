;===============================================================================
; SearchInputLanguage.ahk - switches the search box to English input while it is shown, and back afterwards (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Keyboard.SwitchToEnglishInput: 1 = the English (US) keyboard, 2 = the English mode of the current input method;
; General.RestoreInput switches back when the window hides.
; Hidden by a click elsewhere (the focus lost), the window in front is asked to switch back: once there is one (see AskEveryMs).
; However the window hid, a switch back to Simplified Chinese then sets the window in front to Microsoft Pinyin's default mode (see ModeEveryMs).
; Each switch and switch back is logged (input language: ...): with all programs sharing one input language (the Windows default),
; a switch back that doesn't happen leaves every program in English, so the log shows which step decided what.
;
; Usage (SearchWindow):
;   SearchInputLanguage.SwitchOnShow(wasVisible)   after the search box got focus
;   SearchInputLanguage.Restore()                  when the window hides
;===============================================================================

class SearchInputLanguage {
    static _layoutBefore := 0                                               ; input language of the foreground window before showing (switched back after hiding when SwitchToEnglishInput = 1)
    static _imeBefore := ""                                                 ; {Open, Conv} of the IME when shown (restored after hiding when SwitchToEnglishInput = 2)
    static _restoredAt := 0                                                 ; A_TickCount of the last switch back (logged on the next showing: one soon after may read a layout not yet switched back)
    ; Hidden because the focus went elsewhere: the window coming to the front is asked to switch back, but for a moment after the click
    ; there is none (GetForegroundWindow 0; Windows CI 12-03: "no window in front, nothing done", every program left in English). So the
    ; layout waits here and is asked for every AskEveryMs until a window is in front, at most AskForMs
    static AskEveryMs := 50, AskForMs := 1000
    static _pending := 0, _pendingSince := 0, _askTimer := ""
    static Foreground := () => DllCall("GetForegroundWindow", "Ptr")      ; replaced in tests
    static Ask := (hwnd, layout) => PostMessage(0x50, 0, layout, , "ahk_id " hwnd)   ; WM_INPUTLANGCHANGEREQUEST; replaced in tests
    ; A window switched back that way gets Microsoft Pinyin in English mode (Windows CI 12-03: 4 of 4 rounds), while one switched back
    ; here before hiding keeps its own mode. So that every way of hiding ends the same (the maintainer's choice, 12-03), after any switch
    ; back to Simplified Chinese the window in front is set to Pinyin's default mode once it has the input method (checked every
    ; ModeEveryMs, at most AskForMs; ModeSettleMs after it is seen there; CI: 10 of 10 rounds). Left alone when already in that mode
    static ModeEveryMs := 50, ModeSettleMs := 100
    static _modeWatch := "", _modeTimer := ""
    ; Pinyin's "Default mode" setting (0 or missing = Chinese, 1 = English); new windows follow it as soon as it changes (Windows CI 12-03)
    static ReadDefaultMode := () => RegRead("HKCU\Software\Microsoft\InputMethod\Settings\CHS", "Default Mode", 0)   ; replaced in tests

    ; Called by SearchWindow._Show once the search box has focus; the steps are logged like the other steps of showing
    static SwitchOnShow(wasVisible) {
        switch AppSettings.Keyboard["SwitchToEnglishInput"] {
            case 1:                                                         ; switch to the English (US) keyboard
                SearchWindow._Step("input language: read")                  ; logged in two steps: right after boot this once took 17 s; see which step
                step := Logger.Ms()
                kept := wasVisible && SearchInputLanguage._layoutBefore
                SearchInputLanguage._StopModeWatch()
                if (pending := SearchInputLanguage.TakePending())             ; shown again before the last switch back was done: that one is still the one before
                    SearchInputLanguage._layoutBefore := pending, kept := true
                else if !kept                                               ; switch back to the previous input language on hide
                    SearchInputLanguage._layoutBefore := App.PreviousWindow ? Win.KeyboardLayout(App.PreviousWindow) : 0
                SearchWindow._LogSlowStep("input language: read", step)
                SearchWindow._Step("input language: switch")
                step := Logger.Ms()
                Win.SwitchToEnglishIME()
                SearchWindow._LogSlowStep("input language: switch", step)
                if Logger.Enabled
                    Logger.Debug("input language: before " SearchInputLanguage._Hkl(SearchInputLanguage._layoutBefore)
                        . (kept ? (pending ? " (not yet switched back after the last showing)" : " (kept from this showing)") : " (read from " SearchInputLanguage._Describe(App.PreviousWindow) ")")
                        . ", now " SearchInputLanguage._Hkl(Win.KeyboardLayout()) ", per-window input method " (Win.PerWindowInputMethod() ? 1 : 0)
                        . (SearchInputLanguage._restoredAt ? ", " (A_TickCount - SearchInputLanguage._restoredAt) " ms since the last switch back" : ""))
            case 2:                                                         ; keep the input method, switch it to English mode
                SearchWindow._Step("input mode")
                step := Logger.Ms()
                SearchInputLanguage._SwitchModeToEnglish(wasVisible)
                SearchWindow._LogSlowStep("input mode", step)
        }
    }

    ; Switches the search box's IME to English mode (setting the open status and conversion mode like the CapsLock Chinese / English toggle), keeping the old state to restore on hide.
    ; No extra English (US) keyboard needed: the input method stays the same, only in English (suggested in #154, 2026-10)
    static _SwitchModeToEnglish(wasVisible) {
        if !(imeWnd := DllCall("imm32\ImmGetDefaultIMEWnd", "Ptr", SearchWindow.Input.Hwnd, "Ptr"))
            return
        before := Win.ImeState(imeWnd)
        if (!wasVisible || !IsObject(SearchInputLanguage._imeBefore))
            SearchInputLanguage._imeBefore := before
        target := Win.ImeEnglish(before.Conv)
        Win.SetImeState(imeWnd, target.Open, target.Conv)
        if Logger.Enabled {
            after := Win.ImeState(imeWnd)
            Logger.Debug(Format("IME to English: open {} conv 0x{:X} -> now open {} conv 0x{:X}", before.Open, before.Conv, after.Open, after.Conv))
        }
    }

    ; Showing switched to an English input language: switch back on hide. Only needed when all programs share one input language (the Windows default);
    ; with "use a different input method for each app window" only ALTRun itself switched and other programs are unaffected
    static Restore() {
        SearchInputLanguage._RestoreMode()
        layout := SearchInputLanguage._layoutBefore, SearchInputLanguage._layoutBefore := 0
        if (AppSettings.Keyboard["SwitchToEnglishInput"] != 1)
            return
        skip := !layout ? "no input language read when shown" : !AppSettings.Keyboard["RestoreInput"] ? "switching back is off"
            : Win.PerWindowInputMethod() ? "each window has its own input method" : layout = Win.KeyboardLayout() ? "already " SearchInputLanguage._Hkl(layout) : ""
        if (skip != "") {
            Logger.Debug("input language: not switched back (" skip ")")
            return
        }
        SearchInputLanguage._restoredAt := A_TickCount
        if SearchWindow.IsActive() {                                        ; still in the foreground: switch back ourselves, which applies to all programs
            try DllCall("ActivateKeyboardLayout", "Ptr", layout, "UInt", 0)
            SearchInputLanguage._WatchMode(layout)
            SearchInputLanguage._Switched(layout, "switched here")
        } else {                                                            ; focus already lost: ask the window in front to switch (once there is one)
            SearchInputLanguage._pending := layout, SearchInputLanguage._pendingSince := A_TickCount
            SearchInputLanguage.AskFront()
        }
    }

    ; The waiting layout, for the window in front; asked again later while there is none (see AskEveryMs). Returns what it did
    static AskFront() {
        if !(layout := SearchInputLanguage._pending)
            return "nothing waiting"
        waited := A_TickCount - SearchInputLanguage._pendingSince
        hwnd := (SearchInputLanguage.Foreground)()
        if (hwnd && IsObject(SearchWindow.Gui) && hwnd = SearchWindow.Gui.Hwnd)
            return "shown again"                                             ; SwitchOnShow takes the waiting layout (TakePending)
        if !hwnd {
            if (waited < SearchInputLanguage.AskForMs) {
                if (SearchInputLanguage._askTimer = "")
                    SearchInputLanguage._askTimer := () => SearchInputLanguage.AskFront()
                SetTimer(SearchInputLanguage._askTimer, -SearchInputLanguage.AskEveryMs)
                return "waiting"
            }
            SearchInputLanguage._pending := 0
            SearchInputLanguage._Switched(layout, "no window in front for " waited " ms, nothing done")
            return "gave up"
        }
        SearchInputLanguage._pending := 0
        try (SearchInputLanguage.Ask)(hwnd, layout)
        SearchInputLanguage._WatchMode(layout)
        SearchInputLanguage._Switched(layout, "asked " SearchInputLanguage._Describe(hwnd) (waited >= SearchInputLanguage.AskEveryMs ? " (in front after " waited " ms)" : ""))
        return "asked"
    }

    ; The {Open, Conv} to set for Pinyin's default mode (defaultMode: 1 = English, else Chinese), or "" when the IME is in it already
    static DefaultModeTarget(defaultMode, state) {
        if (defaultMode = 1)
            return (state.Open && (state.Conv & 1)) ? Win.ImeEnglish(state.Conv) : ""
        return (state.Open && (state.Conv & 1)) ? "" : {Open: 1, Conv: state.Conv | 1}
    }

    ; What the check of the window in front does now: "wait" until it has the layout and ModeSettleMs more, then "set"; "give up"
    ; after AskForMs. seenAt: when it was first seen with the layout (0 = not yet)
    static ModeStep(hasLayout, seenAt, since, now) {
        if (seenAt && now - seenAt >= SearchInputLanguage.ModeSettleMs)
            return "set"
        if (!hasLayout && now - since >= SearchInputLanguage.AskForMs)
            return "give up"
        return "wait"
    }

    ; Only for Simplified Chinese (the setting is Microsoft Pinyin's); the window in front is followed, as after Esc the search window
    ; is still in front when switching back
    static _WatchMode(layout) {
        if ((layout & 0xFFFF) != 0x0804)
            return
        SearchInputLanguage._modeWatch := {Hwnd: 0, Layout: layout, Since: A_TickCount, SeenAt: 0}
        if (SearchInputLanguage._modeTimer = "")
            SearchInputLanguage._modeTimer := () => SearchInputLanguage._CheckMode()
        SetTimer(SearchInputLanguage._modeTimer, SearchInputLanguage.ModeEveryMs)
    }

    static _StopModeWatch() {
        SearchInputLanguage._modeWatch := ""
        if (SearchInputLanguage._modeTimer != "")
            SetTimer(SearchInputLanguage._modeTimer, 0)
    }

    static _CheckMode() {
        if !IsObject(w := SearchInputLanguage._modeWatch)
            return SearchInputLanguage._StopModeWatch()
        hwnd := (SearchInputLanguage.Foreground)()
        if (hwnd && IsObject(SearchWindow.Gui) && hwnd = SearchWindow.Gui.Hwnd)
            hwnd := 0                                                       ; not hidden yet
        if (hwnd != w.Hwnd)                                                 ; another window in front: wait the moment again there
            w.Hwnd := hwnd, w.SeenAt := 0
        hasLayout := hwnd && Win.KeyboardLayout(hwnd) = w.Layout
        if (hasLayout && !w.SeenAt)
            w.SeenAt := A_TickCount
        switch SearchInputLanguage.ModeStep(hasLayout, w.SeenAt, w.Since, A_TickCount) {
            case "wait":
                return
            case "give up":
                SearchInputLanguage._StopModeWatch()
                return Logger.Debug("input language: default mode not set, " SearchInputLanguage._Describe(w.Hwnd) " didn't get " SearchInputLanguage._Hkl(w.Layout) " in " SearchInputLanguage.AskForMs " ms")
        }
        SearchInputLanguage._StopModeWatch()
        defaultMode := 0
        try defaultMode := (SearchInputLanguage.ReadDefaultMode)()
        modeName := defaultMode = 1 ? "English" : "Chinese"
        imeWnd := Win.ImeWindow(w.Hwnd)
        before := Win.ImeState(imeWnd)
        if !IsObject(target := SearchInputLanguage.DefaultModeTarget(defaultMode, before))
            return Logger.Debug("input language: " SearchInputLanguage._Describe(w.Hwnd) " is in the default mode (" modeName ") already")
        Win.SetImeState(imeWnd, target.Open, target.Conv)
        if Logger.Enabled {
            after := Win.ImeState(imeWnd)
            Logger.Debug(Format("input language: default mode ({}) set in {}: open {} conv 0x{:X} -> open {} conv 0x{:X} ({} ms after switching back)"
                , modeName, SearchInputLanguage._Describe(w.Hwnd), before.Open, before.Conv, after.Open, after.Conv, A_TickCount - w.Since))
        }
    }

    ; The layout waiting to be switched back to (0 if none), no longer waiting: the search window shows again
    static TakePending() {
        layout := SearchInputLanguage._pending, SearchInputLanguage._pending := 0
        return layout
    }

    static _Switched(layout, how) {
        if Logger.Enabled {
            Logger.Debug("input language: switch back to " SearchInputLanguage._Hkl(layout) ": " how ", now " SearchInputLanguage._Hkl(Win.KeyboardLayout()))
            SetTimer(() => SearchInputLanguage._LogAfter(layout), -500)       ; the window in front half a second later: did it get there?
        }
    }

    static _LogAfter(layout) {
        hwnd := WinExist("A"), now := hwnd ? Win.KeyboardLayout(hwnd) : 0
        Logger.Debug("input language: 500 ms after switching back, " SearchInputLanguage._Describe(hwnd) " has " SearchInputLanguage._Hkl(now)
            . (now = layout ? " (ok)" : " (expected " SearchInputLanguage._Hkl(layout) ")"))
    }

    static _Hkl(hkl) => Format("0x{:08X}", hkl & 0xFFFFFFFF)

    static _Describe(hwnd) {
        if !hwnd
            return "no window"
        try return WinGetProcessName("ahk_id " hwnd) " " WinGetClass("ahk_id " hwnd)
        return Format("window 0x{:X}", hwnd)
    }

    ; Showing switched the IME to English mode: restore the old open status and conversion mode on hide. Most Chinese IMEs share one Chinese / English state across programs,
    ; so without restoring, other programs would be in English too. If focus is already lost, set it on the foreground window (like switching the input language back above)
    static _RestoreMode() {
        before := SearchInputLanguage._imeBefore, SearchInputLanguage._imeBefore := ""
        if (!IsObject(before) || AppSettings.Keyboard["SwitchToEnglishInput"] != 2 || !AppSettings.Keyboard["RestoreInput"])
            return
        if !(hwnd := WinExist("A")) || !(imeWnd := Win.ImeWindow(hwnd))
            return
        Win.SetImeState(imeWnd, before.Open, before.Conv)
        if Logger.Enabled {
            after := Win.ImeState(imeWnd)
            Logger.Debug(Format("IME restore: open {} conv 0x{:X}{} -> now open {} conv 0x{:X}", before.Open, before.Conv
                , SearchWindow.IsActive() ? "" : " (other window)", after.Open, after.Conv))
        }
    }
}
