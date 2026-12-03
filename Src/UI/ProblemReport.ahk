;===============================================================================
; ProblemReport.ahk - "Report a Problem...": what a problem report needs, in one window to check and copy (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Opened from Preferences → Advanced → Troubleshooting and by the system command "Report a Problem". The text is the system info
; (App.SystemInfo), the features turned on, whether the debug log is on, and the last warnings and errors (Logger.Recent: kept in
; memory even while the log is off, so they are there the first time a problem happens; before, a report needed "turn the log on and
; do it again", #154 #751 #793). Never ALTRun.json, search text or clipboard contents; the user folder in paths becomes %USERPROFILE%.
; The text can be edited before it is copied (it may hold folder and file names). "Copy and Open GitHub" copies it and opens the bug
; report form with the version and Windows filled in (the text itself goes on the clipboard: a long URL would be cut off).
;
; Usage:
;   ProblemReport.Show([owner])
;===============================================================================

class ProblemReport {
    static _gui := ""

    ; The report: system info, features, log state, recent warnings and errors (the newest last), the user folder hidden
    static Text(recent := Logger.Recent) {
        text := App.SystemInfo()
        text .= "Features on: " ProblemReport.FeaturesOn(AppSettings.Data) "`n"
        text .= "Debug log: " (AppSettings.General["SaveLog"] ? "on" : "off") "`n`n"
        text .= "Recent warnings and errors (" recent.Length "):`n"
        for line in recent
            text .= line "`n"
        if !recent.Length
            text .= "(none)`n"
        return ProblemReport.HideUserFolder(text, EnvGet("USERPROFILE"))
    }

    ; The ids of the features and extensions turned on ("Clipboard, FileSearch, TypeToSearch"); names only, no settings
    static FeaturesOn(data) {
        names := ""
        for group in ["Features", "Extensions"] {
            if !(data.Has(group) && data[group] is Map)
                continue
            for name, options in data[group]
                if (options is Map && options.Has("Enabled") && options["Enabled"])
                    names .= (names = "" ? "" : ", ") name
        }
        return names = "" ? "(none)" : names
    }

    ; C:\Users\Alex\... -> %USERPROFILE%\... (any letter case): the user name stays out of the report
    static HideUserFolder(text, profile) {
        profile := RTrim(profile, "\")
        if (StrLen(profile) < 4)                                            ; not set (or a bare drive): nothing to hide
            return text
        return StrReplace(text, profile, "%USERPROFILE%", false)
    }

    ; "Windows 11 24H2 (10.0.26100.2894)" for the bug report form, from Windows' version, update number and DisplayVersion
    static WindowsName(version, ubr := "", displayVersion := "") {
        parts := StrSplit(version, ".")
        build := (parts.Length >= 3 && IsInteger(parts[3])) ? Integer(parts[3]) : 0
        major := parts[1] (parts.Length >= 2 ? "." parts[2] : "")
        name := (major = "10.0") ? (build >= 22000 ? "Windows 11" : "Windows 10") : (major = "6.3") ? "Windows 8.1" : (major = "6.2") ? "Windows 8"
            : (major = "6.1") ? "Windows 7" : "Windows"
        return name (displayVersion != "" ? " " displayVersion : "") " (" version (ubr != "" ? "." ubr : "") ")"
    }

    static ThisWindows() {
        ubr := "", displayVersion := ""
        try ubr := RegRead("HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion", "UBR")
        try displayVersion := RegRead("HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion", "DisplayVersion")
        return ProblemReport.WindowsName(A_OSVersion, ubr, displayVersion)
    }

    ; The bug report form (.github/ISSUE_TEMPLATE/bug_report.yml) with its "version" and "windows" fields filled in
    static IssueUrl(version, windows) {
        return App.RepoUrl "/issues/new?template=bug_report.yml&version=" Url.Encode(version) "&windows=" Url.Encode(windows)
    }

    static Show(owner := "") {
        if IsObject(ProblemReport._gui) {
            try return WinActivate("ahk_id " ProblemReport._gui.Hwnd)
            ProblemReport._gui := ""
        }
        w := 560
        g := Gui((IsObject(owner) ? "+Owner" owner.Hwnd " " : "") "-MinimizeBox", I18n.T("Report.Title"))
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        g.AddText("xm w" w, I18n.T("Report.Note"))
        g.SetFont("s9", "Consolas")
        box := g.AddEdit("xm y+8 w" w " r18 -Wrap +HScroll", StrReplace(ProblemReport.Text(), "`n", "`r`n"))
        g.SetFont("s9", ThemeManager.FontName())
        copy := g.AddButton("xm y+12 w120", I18n.T("Report.Copy"))
        github := g.AddButton("x+10 yp w200 Default", I18n.T("Report.OpenIssue"))
        close := g.AddButton("x" (14 + w - 90) " yp w90", I18n.T("Report.Close"))
        copy.OnEvent("Click", (*) => ProblemReport._Copy(box))
        github.OnEvent("Click", (*) => (ProblemReport._Copy(box), ActionCatalog.OpenUrl(ProblemReport.IssueUrl(App.Version, ProblemReport.ThisWindows()))))
        done := (*) => (ProblemReport._gui := "", g.Destroy())
        close.OnEvent("Click", done)
        g.OnEvent("Close", done)
        g.OnEvent("Escape", done)
        ProblemReport._gui := g
        Win.ShowOnScreen(g)
        SendMessage(0xB1, 0, 0, box.Hwnd)                                   ; EM_SETSEL: nothing selected (the Edit selects all on focus)
        github.Focus()
    }

    static _Copy(box) {
        if ActionCatalog.SetClipboard(StrReplace(box.Value, "`r`n", "`n"))
            App.Notify(I18n.T("Report.Copied"))
    }
}
