;===============================================================================
; AutoDate.ahk - Ctrl+D adds a date (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Two cases:
;   1. renaming (windows in RenameWindows, e.g. Explorer / Total Commander): adds separator + date before the
;      file name's extension; an existing date is updated to today. Arke (0.15.0+) draws its own rename box: it is read and
;      filled in through Arke's interface (Lib\Arke.ahk), in any Arke window, whatever RenameWindows says (#938).
;   2. text comments (windows in AppendWindows, e.g. TC's file comment box): adds separator + date at the end of the text.
;      Excel and WPS Spreadsheets: only while a cell is being edited, at the cursor; at other times the key stays theirs (Ctrl+D fills down).
; Date format: see DateFormat (default dd.MM.yyyy). Separator: default " - ", "" puts the date right after the name (#830).
;
; Settings (ALTRun.json -> Extensions.AutoDate):
;   Enabled / DateFormat / Separator / Hotkey (one hotkey for both) / RenameWindows / Arke / AppendWindows (arrays of window conditions)
;
; Usage:
;   AutoDate.Init(AppSettings.Extension("AutoDate"))    at start-up
;   AutoDate.AddDateToName("Report.docx")               -> "Report - 23.09.2026.docx"
;===============================================================================

class AutoDate {
    static Options := Map()

    static Init(options) {
        AutoDate.Options := options
        if !options["Enabled"]
            return
        for window in options["RenameWindows"]
            GroupAdd("ALTRunRenameWindows", window)
        for window in options["AppendWindows"]
            GroupAdd("ALTRunAppendWindows", window)
        ; Renaming: the hotkey is only taken while the focus is in the rename box; at other times (e.g. Ctrl+D = delete in Explorer's file list)
        ; the key goes to the program unchanged, with no need to send it again. It used to take the key and send it on: if Ctrl was already up when sending but ALTRun
        ; still thought it was down (possible after a night of sleep / lock), only a "d" was sent, replacing the selected file name with "d"
        try {
            HotIf((*) => WinActive("ahk_group ALTRunRenameWindows") && AutoDate.IsEditControl(AutoDate.FocusedControl()))
            Hotkey(options["Hotkey"], (*) => AutoDate._OnRename())
            HotIf((*) => WinActive("ahk_group ALTRunAppendWindows") && AutoDate.MayAppend(QuickSwitch.ClassOf(WinExist("A")), AutoDate.FocusedControl()))   ; the same hotkey: the window decides
            Hotkey(options["Hotkey"], (*) => AutoDate._OnAppend())
            ; Arke: only while its rename box is open (asked when the key is pressed); in the file list the key stays Arke's
            if options["Arke"] {
                HotIf((*) => WinActive("ahk_class ArkeWindow") && AutoDate.ArkeRenaming(WinExist("A")))
                Hotkey(options["Hotkey"], (*) => AutoDate._OnArkeRename(WinExist("A")))
            }
        } catch as e {
            Logger.Error("AutoDate: cannot register hotkeys - " e.Message)
        }
        HotIf()
    }

    ; ClassNN of the focused control in the current window, "" if it can't be read
    static FocusedControl() {
        try return ControlGetClassNN(ControlGetFocus("A"))
        return ""
    }

    ; edit boxes for renaming / typing (Edit in Explorer and dialogs, TC's rename box TInEdit, Scintilla)
    static IsEditControl(classNN) => (classNN != "" && (InStr(classNN, "Edit") || InStr(classNN, "Scintilla"))) ? true : false

    static Today() {
        return FormatTime(, AutoDate.Format())
    }

    static Separator() {
        return (AutoDate.Options is Map && AutoDate.Options.Has("Separator")) ? AutoDate.Options["Separator"] "" : " - "
    }

    static Format() {
        return (AutoDate.Options is Map && AutoDate.Options.Has("DateFormat") && AutoDate.Options["DateFormat"] != "")
            ? AutoDate.Options["DateFormat"] : "dd.MM.yyyy"
    }

    ; Date format -> a regex matching dates in that format ("dd.MM.yyyy" -> "\d{2}\.\d{2}\.\d{4}"), to find a date already at the end of the name.
    ; capture: the first year / month / day get named groups Y, M, D (for ValidDate)
    static DatePattern(format, capture := false) {
        static tokens := [["yyyy", "\d{4}"], ["dddd", "\p{L}+"], ["MMMM", "\p{L}+"], ["ddd", "\p{L}+"], ["MMM", "\p{L}+"]
            , ["yy", "\d{2}"], ["MM", "\d{2}"], ["dd", "\d{2}"], ["M", "\d{1,2}"], ["d", "\d{1,2}"], ["y", "\d{1,2}"]]
        pattern := "", i := 1, named := Map()
        while (i <= StrLen(format)) {
            for token in tokens {
                if (SubStr(format, i, StrLen(token[1])) == token[1]) {
                    group := (token[2] = "\p{L}+") ? "" : SubStr(token[1], 1, 1) = "y" ? "Y" : SubStr(token[1], 1, 1) = "M" ? "M" : "D"
                    if (capture && group != "" && !named.Has(group))
                        pattern .= "(?<" group ">" token[2] ")", named[group] := true
                    else
                        pattern .= token[2]
                    i += StrLen(token[1])
                    continue 2
                }
            }
            ch := SubStr(format, i, 1), i += 1
            pattern .= InStr("\.*?+[](){}|^$", ch) ? "\" ch : ch
        }
        return pattern
    }

    ; Only fires in a rename box (see the HotIf in Init). If the focus has left the box after firing, do nothing and don't send the key on
    static _OnRename() {
        focused := AutoDate.FocusedControl()
        if !AutoDate.IsEditControl(focused) {
            Logger.Debug("AutoDate: focus left the edit box (" focused "), nothing done")
            return
        }
        Usage.Count("AutoDate")
        try oldName := Win.ReadText(box := ControlGetHwnd(focused, "A"), 1000)
        catch as e {
            Logger.Debug("AutoDate: nothing done - " e.Message)
            return
        }
        newName := AutoDate.AddDateToName(oldName)
        Logger.Debug("AutoDate: " focused " in " WinGetClass("A") ", " StrLen(oldName) " -> " StrLen(newName) " characters")
        try {
            ControlFocus(box)
            Win.PutText(box, newName, 1000)
            SendInput("{Blind}{End}")
        } catch as e
            Logger.Debug("AutoDate: the date wasn't filled in - " e.Message)
    }

    ; Whether Arke window hwnd has a rename box open (an Arke older than 0.15.0 never has: the key stays Arke's)
    static ArkeRenaming(hwnd) => Arke.RenameBox(hwnd) != ""

    ; Arke's rename box, read again (the hotkey may have waited) and filled in with the dated name; Enter still applies it
    static _OnArkeRename(hwnd := WinExist("A")) {
        if !(box := Arke.RenameBox(hwnd, 500)) {
            Logger.Debug("AutoDate: Arke's rename box closed, nothing done")
            return
        }
        Usage.Count("AutoDate")
        newText := AutoDate.AddDateToName(box.Text, , , , box.Extension != "")
        Logger.Debug("AutoDate: Arke rename box, " StrLen(box.Text) " -> " StrLen(newText) " characters")
        Arke.SetRenameText(hwnd, newText)
    }

    ; Whether the hotkey may type into the window in front. Excel's main window, and WPS Spreadsheets', which has the same classes (12.2, on
    ; Windows CI): only in the box for editing a cell (EXCEL6) or the formula bar (EXCEL<); in the sheet (EXCEL7) typing would replace the
    ; selected cell. The log has the box's class, as Excel itself isn't on CI
    static MayAppend(winClass, focused) {
        if (winClass != "XLMAIN")
            return true
        editing := AutoDate.IsCellEdit(focused)
        Logger.Debug("AutoDate: Excel, focus in " focused (editing ? "" : ": no cell is being edited, the key is Excel's"))
        return editing
    }
    static IsCellEdit(classNN) => (SubStr(classNN, 1, 6) = "EXCEL6" || SubStr(classNN, 1, 6) = "EXCEL<")

    static _OnAppend() {
        Usage.Count("AutoDate")
        text := AutoDate.Separator() AutoDate.Today(), focused := AutoDate.FocusedControl()
        if AutoDate.IsCellEdit(focused) {                 ; no End: in a cell being typed into it leaves the cell, and the date would replace the next one (WPS)
            Win.WaitModifiersUp()
            return SendInput("{Text}" text)
        }
        if (ActionCatalog.IsPacedClass(focused) && AutoDate._AppendToLine(focused, text))
            return
        SendInput("{End}")
        Sleep(10)
        SendInput("{Blind}{Text}" text)
    }

    ; Windows 11's Notepad: keys sent to it can come out as the last one of them (#572), even one by one with a pause (" 222222222026" in
    ; 1 of 6 on Windows CI), so its box is told what to do: the caret to the end of its line, then the text there, one step for Ctrl+Z.
    ; Keys pressed just before can still be on their way, and one that selects would have the date replace the selection: the text only goes
    ; in when the caret stayed where it was put
    static _AppendToLine(classNN, text) {
        static EM_GETSEL := 0xB0, EM_SETSEL := 0xB1, EM_LINEINDEX := 0xBB, EM_LINELENGTH := 0xC1
        try {
            box := ControlGetHwnd(classNN, "A"), ask := (msg, wParam, lParam := 0) => SendMessage(msg, wParam, lParam, box, , , , , 1000)
            loop 10 {
                start := ask(EM_LINEINDEX, -1), lineEnd := start + ask(EM_LINELENGTH, start)
                ask(EM_SETSEL, lineEnd, lineEnd)
                Sleep(30)
                from := Buffer(4, 0), to := Buffer(4, 0), ask(EM_GETSEL, from.Ptr, to.Ptr)
                if (NumGet(from, "UInt") = lineEnd && NumGet(to, "UInt") = lineEnd && start + ask(EM_LINELENGTH, start) = lineEnd) {
                    EditPaste(text, box)
                    return true
                }
            }
            throw Error("the caret keeps moving")
        } catch as e
            Logger.Debug("AutoDate: the date is typed instead - " e.Message)
        return false
    }

    ; Pure function, easy to test: a file name (with or without extension) -> the name with the date added / updated
    ; format: the date format (default: DateFormat from the settings); a date in this format at the end of the name is replaced by today
    ; separator: what goes before the date (default: Separator from the settings)
    ; noExtension: the name comes without its extension (Arke's rename box while extensions are hidden): the date goes at the end
    static AddDateToName(fileName, today := "", format := "", separator := unset, noExtension := false) {
        today := (today != "") ? today : AutoDate.Today()
        format := (format != "") ? format : AutoDate.Format()
        separator := IsSet(separator) ? separator : AutoDate.Separator()
        if noExtension
            return AutoDate.WithoutDate(fileName, format, separator) separator today
        ; only "dot + 1~4 letters or digits" that aren't all digits count as an extension ("1. DWG" doesn't)
        if TextTools.Match(fileName, "^(.*)\.([A-Za-z0-9]{1,4})$", &m) && !TextTools.Match(m[2], "^\d+$")
            return AutoDate.WithoutDate(m[1], format, separator) separator today "." m[2]
        return AutoDate.WithoutDate(fileName, format, separator) separator today
    }

    ; The name without a date in format at its end, with what stands before that date: " - " / "-" (as always), or the separator.
    ; With no separator the date can follow the name directly, so it must be a real date: "P10010001" isn't 1001-00-01 (#830)
    static WithoutDate(name, format, separator) {
        datePattern := AutoDate.DatePattern(format)
        before := ["\s?-\s?"]
        if (Trim(separator) != "" && Trim(separator) != "-")
            before.Push("\s*\Q" Trim(separator) "\E\s*")
        else if (separator != "" && Trim(separator) = "")
            before.Push("\s+")
        if TextTools.Match(name, "^(.*?)(?:" TextTools.JoinList(before, "|") ")" datePattern "$", &m)
            return m[1]
        if (separator = "" && TextTools.Match(name, "^(.*?)(" datePattern ")$", &m) && AutoDate.ValidDate(m[2], format))
            return m[1]
        return name
    }

    ; Whether text (a whole date in format) is a real date: the month 1-12 and the day in that month. Parts the format
    ; doesn't have (or month names) aren't checked; two-digit years are taken as 20yy
    static ValidDate(text, dateFormat) {                                    ; not "format": that would hide Format()
        if !TextTools.Match(text, "^" AutoDate.DatePattern(dateFormat, true) "$", &m)
            return false
        part(name, default) {
            try value := m[name]
            catch
                return default
            return (value != "") ? Integer(value) : default
        }
        year := part("Y", 2000), month := part("M", 1), day := part("D", 1)
        year := (year < 100) ? 2000 + year : year
        return IsTime(Format("{:04}{:02}{:02}", year, month, day)) ? true : false
    }
}
