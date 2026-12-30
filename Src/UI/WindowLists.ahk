;===============================================================================
; WindowLists.ahk - lists of windows in Preferences: how the page shows them, what "Detect..." adds (AutoHotkey v2)
;-------------------------------------------------------------------------------
; For PrefsForm.LinesButton (its options Summary and Detect). info: WindowPicker.Info. A list is an array of window conditions (ahk_exe
; program.exe, ahk_class ClassName, part of the title); AddName: of process names. The Add... functions return {Line} to add or {Note},
; the reason why nothing is added
;===============================================================================

class WindowLists {
    ; The lines of the default settings that name a window class, in the words of the page ("": not shown, only in "Advanced...": they keep
    ; Quick Switch out of Explorer's own windows)
    static Known := WindowLists._Known("ahk_class CabinetWClass", "Prefs.List.Explorer", "ahk_class Progman", "Prefs.List.Desktop", "ahk_class WorkerW", "Prefs.List.Desktop", "ahk_class #32770", "Prefs.List.Dialogs"
        , "ahk_class TTOTAL_CMD", "Prefs.List.TC", "ahk_class TSTDTREEDLG", "Prefs.List.TC", "ahk_class TCOMBOINPUT", "Prefs.List.TC", "ahk_class TCmtEditForm", "Prefs.List.TCComment"
        , "ahk_class SysListView32", "", "ahk_exe Explorer.exe", "")
    static _Known(items*) => (known := Map(), known.CaseSense := false, known.Set(items*), known)

    ; What the page shows: programs by name, the known lines above in words, each once; other lines as they are
    static Names(lines) {
        shown := [], seen := Map(), seen.CaseSense := false
        for line in lines
            if ((name := WindowLists.Name(line)) != "" && !seen.Has(name))
                seen[name] := true, shown.Push(name)
        return shown.Length ? TextTools.JoinList(shown) : I18n.T("Prefs.List.None")
    }

    static Name(line) {
        if WindowLists.Known.Has(line := Trim(line))
            return (key := WindowLists.Known[line]) = "" ? "" : I18n.T(key)
        return TextTools.Match(line, "i)\bahk_exe\s+(\S.*)$", &found) ? found[1] : line
    }

    ; The program, for lists that are about whole programs
    static AddProgram(info, lines) => (note := WindowLists.Listed(info, lines)) ? {Note: note} : {Line: (info.Exe != "") ? "ahk_exe " info.Exe : "ahk_class " info.Class}

    ; This kind of window of the program
    static AddKind(info, lines) => (note := WindowLists.Listed(info, lines)) ? {Note: note} : {Line: WindowLists.KindLine(info)}

    ; A list of process names
    static AddName(info, lines) {
        for line in lines
            if (Trim(line) = info.Exe)
                return {Note: I18n.T("Prefs.List.Listed", info.Exe)}
        return {Line: info.Exe}
    }

    ; "ahk_class X ahk_exe Y"; only the program when its toolkit makes up the class name, so it isn't the same the next time
    static KindLine(info) {
        if (info.Exe = "")
            return "ahk_class " info.Class
        return (WindowLists.ChangingClass(info.Class) ? "" : "ahk_class " info.Class " ") "ahk_exe " info.Exe
    }

    ; WPF: HwndWrapper[App.exe;;a new GUID], Windows Forms: WindowsForms10.Window.8.app.0.2bf8098_r6_ad1, MFC / ATL: Afx: / ATL: and addresses
    static ChangingClass(winClass) => TextTools.Match(winClass, "^(HwndWrapper\[|WindowsForms\d+\.|Afx:|ATL:)") > 0

    ; The note that a line of the list matches the window already ("": none does)
    static Listed(info, lines) {
        for line in lines
            if (Trim(line) != "" && QuickSwitch._Matches(line, info.Hwnd))
                return I18n.T("Prefs.List.Listed", ((name := WindowLists.Name(line)) = "" || InStr(line, name)) ? line : name " (" line ")")
        return ""
    }
}
