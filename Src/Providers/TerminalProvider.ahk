;===============================================================================
; TerminalProvider.ahk - runs commands in a terminal (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Typing ">ipconfig /all" (prefix in Features.Terminal.Prefix) runs the command in a terminal
; whose window stays open. Features.Terminal.Shell is cmd / powershell / pwsh / wt (Windows Terminal),
; or a program with arguments, e.g. "H:\Portable\pwsh\pwsh.exe -NoProfile" (#688): the file name says
; which of the four it is; any other program gets the command appended to its arguments.
;
; Usage (from other modules):
;   TerminalProvider.OpenAt(folder)          opens a terminal in the folder
;   TerminalProvider.RunCommand(command)
;===============================================================================

class TerminalProvider {
    static Id := "Terminal"

    static Init() {
    }

    static Search(query) {
        options := AppSettings.Feature("Terminal")
        if !query.MatchPrefix(options["Prefix"], &command)
            return []
        icon := "res:imageres.dll,-5323"
        if (command = "")
            return [ResultItem(I18n.T("Terminal.Empty"), options["Prefix"] " ...", {Icon: icon, Valid: false, Score: 150, Exclusive: true})]
        return [ResultItem(I18n.T("Terminal.Run", command), options["Shell"], {
            Icon: icon, Score: 150, Uid: "terminal:" StrLower(command), Arg: command, Exclusive: true,
            OnRun: (*) => TerminalProvider.RunCommand(command),
            Actions: [ResultItem(I18n.T("Action.RunAsAdmin"), "", {Icon: "res:imageres.dll,-78", OnRun: (*) => TerminalProvider.RunCommand(command, true)})]
        })]
    }

    static RunCommand(command, asAdmin := false) {
        shell := TerminalProvider.Parse(AppSettings.Feature("Terminal")["Shell"])
        TerminalProvider._Start(shell, TerminalProvider.CommandLine(shell, command), A_MyDocuments, asAdmin)
    }

    static OpenAt(folder) {
        if (folder = "" || !DirExist(folder))
            folder := A_MyDocuments
        shell := TerminalProvider.Parse(AppSettings.Feature("Terminal")["Shell"])
        TerminalProvider._Start(shell, TerminalProvider.OpenLine(shell, folder), folder)
    }

    ; The folder open in Explorer / Total Commander / Directory Opus / XYplorer / Arke / ZSDesk (the window active before ALTRun was shown)
    static OpenAtCurrentFolder() {
        folder := FileManagers.FolderOfWindow(App.PreviousWindow)
        if (folder = "")
            return MsgBox(I18n.T("Sys.NoFolder"), App.Name, 48)
        TerminalProvider.OpenAt(folder)
    }

    ; The Shell setting -> {Program, Args, Kind}: Program quoted when it has a space, Kind = cmd / powershell / pwsh / wt / other.
    ; The program is in quotes, or runs up to the first .exe / .com / .bat / .cmd (an unquoted path with spaces,
    ; "C:\Program Files\PowerShell\7\pwsh.exe -NoProfile"), or up to the first space
    static Parse(setting) {
        setting := Trim(setting)
        if (setting = "")
            setting := "cmd"
        if TextTools.Match(setting, '^"([^"]*)"\s*(.*)$', &m)
            program := m[1], args := m[2]
        else if TextTools.Match(setting, 'i)^(.+?\.(?:exe|com|bat|cmd))(?:\s+(.*))?$', &m)
            program := m[1], args := m[2]
        else if TextTools.Match(setting, '^(\S+)\s*(.*)$', &m)
            program := m[1], args := m[2]
        program := Path.ExpandEnv(program)
        SplitPath(program, , , &ext, &kind)
        kind := StrLower(kind)
        if !(kind = "cmd" || kind = "powershell" || kind = "pwsh" || kind = "wt") || !(ext = "" || ext = "exe")
            kind := "other"
        if (program = kind)                                                 ; a bare name: as before (cmd = %ComSpec%, the others through PATH / App Paths)
            program := (kind = "cmd") ? A_ComSpec : kind ".exe"
        return {Program: InStr(program, " ") ? '"' program '"' : program, Args: Trim(args), Kind: kind}
    }

    ; The command line that runs command in a window that stays open; the user's arguments come right after the program
    static CommandLine(shell, command) {
        switch shell.Kind {
            case "powershell", "pwsh": return TerminalProvider._Join(shell.Program, shell.Args, TerminalProvider._NoExit(shell), "-Command", command)
            case "wt"                : return TerminalProvider._Join(shell.Program, shell.Args, "cmd /k", TerminalProvider.WtText(command))
            case "cmd"               : return TerminalProvider._Join(shell.Program, shell.Args, "/k", command)
        }
        return TerminalProvider._Join(shell.Program, shell.Args, command)
    }

    ; The command line that opens the terminal (started in folder)
    static OpenLine(shell, folder) {
        switch shell.Kind {
            case "powershell", "pwsh": return TerminalProvider._Join(shell.Program, shell.Args, TerminalProvider._NoExit(shell))
            case "wt"                : return TerminalProvider._Join(shell.Program, shell.Args, "-d", TerminalProvider.WtText(Win.QuoteArg(folder)))
        }
        return TerminalProvider._Join(shell.Program, shell.Args)
    }

    ; Windows Terminal reads ; as "and then open another tab", even in a quoted path: \; keeps it in the text
    static WtText(text) => StrReplace(text, ";", "\;")

    ; -NoExit unless the user's arguments already have it
    static _NoExit(shell) => TextTools.Match(shell.Args, "i)(^|\s)-NoExit(\s|$)") ? "" : "-NoExit"

    static _Join(parts*) {
        line := ""
        for part in parts
            if (part != "")
                line .= (line = "" ? "" : " ") part
        return line
    }

    ; A program that doesn't start (a wrong path, pwsh not in PATH) says which program and where to set it, from every entry point
    ; (search results, the actions panel, a hotkey); cancelling the UAC prompt (ERROR_CANCELLED) is not an error
    static _Start(shell, commandLine, folder, asAdmin := false) {
        try {
            Run((asAdmin ? "*RunAs " : "") commandLine, folder)
        } catch as e {
            if !(e is OSError && e.Number = 1223)
                MsgBox(I18n.T("Terminal.Failed", Trim(shell.Program, '"')) "`n`n" e.Message, App.Name, 48)
        }
    }
}
