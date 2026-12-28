;===============================================================================
; SaveRetry.ahk - data saved in the background that can't be written (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A sync folder or antivirus software keeps a file open for some seconds: tried again soon, nothing is shown. When it still fails after a
; minute (disk full, folder read-only), one notification says so: until then what is new is only in memory and lost when ALTRun quits.
;
; Usage:
;   if (ms := SaveRetry.After("Clipboard.HistoryName", saved))      the I18n key of what is saved, and whether that worked
;       SetTimer(saveTimer, -ms)
;===============================================================================

class SaveRetry {
    static SoonMs := 30000, LaterMs := 300000, TellAfterMs := 60000
    static Tell := (text) => App.Toast(text, 10000)
    static _failing := Map()                                                ; key -> {Since: the first failure (ms), Told}

    ; -> ms until the next try, 0 when it was saved
    static After(key, saved, now := A_TickCount) {
        if saved {
            if SaveRetry._failing.Has(key)
                Logger.Debug("SaveRetry: saved again (" key ")"), SaveRetry._failing.Delete(key)
            return 0
        }
        if !SaveRetry._failing.Has(key)
            SaveRetry._failing[key] := {Since: now, Told: false}
        failing := SaveRetry._failing[key]
        if (!failing.Told && now - failing.Since >= SaveRetry.TellAfterMs)
            failing.Told := true, SaveRetry.Tell.Call(I18n.T("Save.Failing", I18n.T(key)))
        return failing.Told ? SaveRetry.LaterMs : SaveRetry.SoonMs
    }
}
