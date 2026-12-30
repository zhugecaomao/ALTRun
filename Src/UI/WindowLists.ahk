;===============================================================================
; WindowLists.ahk - lists of windows in Preferences: how the page shows them, what "Detect..." adds (AutoHotkey v2)
;-------------------------------------------------------------------------------
; For PrefsForm.LinesButton (its options Summary and Detect). info: WindowPicker.Info. A list is an array of window conditions (ahk_exe
; program.exe, ahk_class ClassName, part of the title); AddName: of process names. The Add... functions return {Line} to add or {Note},
; the reason why nothing is added
;===============================================================================

class WindowLists {
    ; Lines of the default settings that the page leaves out, only in "Advanced...": they keep Quick Switch out of Explorer's own windows
    static Hidden := ["ahk_class SysListView32", "ahk_exe Explorer.exe"]

    ; What the page shows: programs by name, each once; other lines as they are
    static Names(lines) {
        shown := [], seen := Map(), seen.CaseSense := false
        for line in lines
            if ((name := WindowLists.Name(line)) != "" && !seen.Has(name))
                seen[name] := true, shown.Push(name)
        return shown.Length ? TextTools.JoinList(shown) : I18n.T("Prefs.List.None")
    }

    static Name(line) {
        if WindowLists._Has(WindowLists.Hidden, line := Trim(line))
            return ""
        return TextTools.Match(line, "i)\bahk_exe\s+(\S.*)$", &found) ? found[1] : line
    }

    ; Check boxes for the usual lines of the list at path, above its LinesButton, which then only has the other lines. boxes: [labelKey, line...].
    ; Not settings of their own: ticked = its lines are in the list. A list edited by hand can have some of the lines of a box: ticked, and
    ; kept that way until the box is clicked. Returns Others (the lines without a box), Take (lines -> the others, ticking the boxes of the
    ; rest), All (the others -> the whole list) and Covers (WindowPicker.Info -> the label of the box for that window, "" = none)
    static Boxes(path, boxes*) {
        groups := [], value := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        for each in boxes {
            ctrl := PrefsForm.Add("Checkbox", "x" PrefsForm.LabelX() " w" (PrefsForm.ContentX + PrefsForm.ContentW - PrefsForm.LabelX()), I18n.T(each[1]))
            PrefsForm.Below(6, ctrl)
            group := {Key: each[1], Lines: each.Clone(), Some: [], Box: ctrl}, group.Lines.RemoveAt(1)
            ctrl.OnEvent("Click", ((group, *) => group.Some := []).Bind(group))
            groups.Push(group)
        }
        return {Others: Take((value is Array) ? value : []), Take: Take, All: All, Covers: Covers}

        Take(lines) {
            others := []
            for line in lines {
                owner := ""
                for group in groups
                    if WindowLists._Has(group.Lines, Trim(line))
                        owner := group
                if !owner
                    others.Push(line)
                else if (!owner.Box.Value || (owner.Some.Length && !WindowLists._Has(owner.Some, Trim(line)))) {
                    if !owner.Box.Value
                        owner.Some := [], owner.Box.Value := 1
                    owner.Some.Push(Trim(line)), PreferencesWindow.MarkDirty()
                }
            }
            return others
        }
        All(others) {
            lines := []
            for group in groups
                if group.Box.Value
                    lines.Push((group.Some.Length ? group.Some : group.Lines)*)
            lines.Push(others*)
            return lines
        }
        Covers(info) {
            for group in groups
                for line in group.Lines
                    if QuickSwitch._Matches(line, info.Hwnd)
                        return group.Key
            return ""
        }
    }

    static _Has(lines, wanted) {                                           ; in any case, as Windows compares class and program names
        for line in lines
            if (line = wanted)
                return true
        return false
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
                return I18n.T("Prefs.List.Listed", line)
        return ""
    }
}
