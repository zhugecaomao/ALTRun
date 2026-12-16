;===============================================================================
; ResultActions.ahk - what the search window offers for a result: the actions panel, F3 edit, Ctrl+Del delete
;   (AutoHotkey v2)
;-------------------------------------------------------------------------------
;   →            the actions panel: every action available for the result (ListFor)
;   F3           edit the result (EditItem): custom commands / snippets / search engines are changed directly;
;                applications / files / folders / URLs get a new custom command (filled in)
;   Ctrl+Del     delete the result (DeleteItem): custom commands / snippets / search engines / clipboard history;
;                applications are hidden from the results
; The panel of a file or folder also has (as in Listary): copy / cut the file (to paste in TC or Explorer),
; Open with, copy / move to the folder open in TC (or Explorer), move to the Recycle Bin.
; The operations themselves are in ActionCatalog (Src\Core\ActionCatalog.ahk).
;
; Usage:
;   ResultActions.ListFor(item)           -> [ResultItem...] the actions panel
;   ResultActions.ListForMany(paths)      -> [ResultItem...] for several marked files
; Files and folders also get the Windows context menu (Lib\ShellContextMenu.ahk, SearchWindow.ShellMenu).
;   ResultActions.CanEdit(item) / EditItem(item) / CanDelete(item) / DeleteItem(item) / DeletePrompt(item)
;===============================================================================

class ResultActions {
    ; The commands and scripts for a search result's content types (ContentTypes.ForResult) -> {Rows, Open}: Open = the first row
    ; is its file type's open command (found by the command's Id)
    static _TypeRows(item) {
        result := {Rows: [], Open: false}
        if !IsObject(info := ContentTypes.ForResult(item))
            return result
        result.Rows := SelectionActions.CommandActions(info)
        result.Open := result.Rows.Length && IsObject(command := ContentTypes.OpenCommand(info))
            && result.Rows[1].HasOwnProp("CommandId") && result.Rows[1].CommandId = command["Id"]
        return result
    }

    ; Open All for marked items: each file whose content type has an open command runs it, the others open as usual
    static OpenAll(paths) {
        for markedPath in paths {
            action := SelectionActions.OpenActionFor(ResultItem("", "", {Kind: InStr(FileExist(markedPath), "D") ? "folder" : "file", Arg: markedPath}))
            if IsObject(action)
                action.OnRun.Call(action)
            else
                ActionCatalog.OpenMany([markedPath])
        }
    }

    ; The actions panel: the user's commands for a selection (LeadActions) first, then the default action, the general actions for this kind of result, and the result's own actions
    static ListFor(item) {
        list := []
        add(titleKey, icon, fn, hint := "") => list.Push(ResultItem(I18n.T(titleKey), hint, {Icon: icon, OnRun: fn}))
        target := item.FullPath()                                           ; files and folders: %variables% expanded (#829)
        enter := "Enter"
        for lead in item.LeadActions {                                      ; the user's commands for a selection come first: Enter runs the first
            list.Push(lead)
            enter := ""
        }
        if (item.RunTitle != "" && IsObject(item.OnRun)) {                   ; the result's own default action (e.g. images in the clipboard history: paste)
            list.Push(ResultItem(item.RunTitle, "Enter", {Icon: item.Icon, OnRun: (*) => item.OnRun.Call(item)}))
            enter := ""
        }

        ; files and folders in the search results: the commands and scripts for their content types, as for a selection (Ctrl+Alt+\);
        ; a file type's open command (OpenCommand) comes first and has Enter, as Enter on the result runs it
        typed := item.LeadActions.Length ? {Rows: [], Open: false} : ResultActions._TypeRows(item)
        typeRows := typed.Rows, typeOpen := typed.Open
        switch item.Kind {
            case "file":
                if typeOpen {
                    list.Push(typeRows[1])
                    enter := ""
                }
                add("Action.Open", target, (*) => (filled := ActionCatalog.ForWindow(item), ActionCatalog.OpenFile(filled.Arg, filled.Arguments)), enter)
                for row in typeRows
                    if !(typeOpen && A_Index = 1)
                        list.Push(row)
                if ActionCatalog.CanRunAsAdmin(target)
                    add("Action.RunAsAdmin", "res:imageres.dll,-78", (*) => (filled := ActionCatalog.ForWindow(item), ActionCatalog.RunAsAdmin(filled.Arg, filled.Arguments)), "Ctrl+Shift+Enter")
                if IsObject(editor := ActionCatalog.EditorFor(target))      ; the file type has an "Edit" verb (e.g. .ahk opens in an editor)
                    list.Push(ResultItem(I18n.T("Action.EditFile"), editor.Name (editor.Name != "" ? "  " : "") "Ctrl+E"
                        , {Icon: editor.Icon, OnRun: (*) => ActionCatalog.EditFile(target)}))
                if Path.ExistsOrRemote(target)
                    add("Action.OpenWith", "res:shell32.dll,-3", (*) => ActionCatalog.OpenWith(target))   ; the generic program icon
                add("Action.Reveal", "folder:", (*) => ActionCatalog.Reveal(target), "Ctrl+Enter")
                add("Action.CopyPath", ResultActions.CopyIcon, (*) => ActionCatalog.CopyText(target), "Alt+Enter")
                add("Action.CopyName", ResultActions.CopyIcon, (*) => ActionCatalog.CopyText(Path.Leaf(target)))
                ResultActions._FileActions(list, target)
                add("Action.OpenTerminal", "res:imageres.dll,-5323", (*) => TerminalProvider.OpenAt(ActionCatalog.ParentDir(target)))
                ResultActions._ShellMenuAction(list, [target])
                if !ActionCatalog.IsShellItem(target)                       ; Store apps (shell:AppsFolder\...) have no properties window
                    add("Action.Properties", "res:imageres.dll,-81", (*) => ActionCatalog.ShowProperties(target))
                if Path.ExistsOrRemote(target)
                    add("Action.Recycle", "res:shell32.dll,-32", (*) => ActionCatalog.Recycle(target))
            case "folder":
                add("Action.Open", target, (*) => ActionCatalog.OpenFolder(target), enter)
                for row in typeRows
                    list.Push(row)
                add("Action.OpenTerminal", "res:imageres.dll,-5323", (*) => TerminalProvider.OpenAt(target))
                add("Action.Reveal", "folder:", (*) => ActionCatalog.Reveal(target), "Ctrl+Enter")
                add("Action.CopyPath", ResultActions.CopyIcon, (*) => ActionCatalog.CopyText(target), "Alt+Enter")
                ResultActions._FileActions(list, target)
                ResultActions._ShellMenuAction(list, [target])
                add("Action.Properties", "res:imageres.dll,-81", (*) => ActionCatalog.ShowProperties(target))
                if (Path.ExistsOrRemote(target) && !TextTools.Match(RTrim(target, "\"), "^[A-Za-z]:$"))       ; drive roots can't be deleted
                    add("Action.Recycle", "res:shell32.dll,-32", (*) => ActionCatalog.Recycle(target))
            case "url":
                add("Action.Open", "url:", (*) => ActionCatalog.OpenUrl(target), enter)
                add("Action.CopyUrl", ResultActions.CopyIcon, (*) => ActionCatalog.CopyText(target), "Alt+Enter")
            case "text":
                add("Action.Copy", ResultActions.CopyIcon, ResultActions._CopyFn(item, target), enter)
                add("Action.Paste", "res:imageres.dll,-5314", ResultActions._PasteFn(item, target), "Ctrl+Enter")
            case "script":                                                  ; a filter script's item: Enter runs the script with it (RunTitle)
                add("Action.Copy", ResultActions.CopyIcon, (*) => ActionCatalog.CopyText(target), "Alt+Enter")
            default:
                if (item.RunTitle = "")                                     ; (with one, the first row above runs it already)
                    add("Action.Run", item.Icon, (*) => ActionCatalog.RunDefault(item), enter)
                if IsObject(item.RunAsAdmin)                                ; the Windows tools (#158)
                    add("Action.RunAsAdmin", "res:imageres.dll,-78", (*) => item.RunAsAdmin.Call(item), "Ctrl+Shift+Enter")
                if IsObject(item.OnReveal)                                  ; a command that stands for a file (Open ALTRun Log)
                    add("Action.Reveal", "folder:", (*) => item.OnReveal.Call(item), "Ctrl+Enter")
        }

        ; text in the clipboard history: after Copy / Paste, the commands and scripts for its content types, as for selected text
        ; (#653: no need to select it again in a program). Built only when the panel opens; Enter still pastes
        if (item.Provider = ClipboardProvider.Id && item.Source is Map && ClipboardProvider.TypeOf(item.Source) = "text")
            for extra in SelectionActions.CommandActions(ContentTypes.Classify({Text: item.Arg}))
                list.Push(extra)

        for extra in item.Actions
            list.Push(extra)
        if (item.Provider = WindowProvider.Id && IsObject(item.Source))   ; an open window: Window Info, copy its lines, close it (built only now)
            for extra in WindowProvider.Actions(item)
                list.Push(extra)

        if (item.Provider = ClipboardProvider.Id && item.Source is Map && ClipboardProvider.TypeOf(item.Source) = "text")   ; text in the clipboard history: search with each web search engine (built only when → opens the menu)
            for extra in SelectionActions.SearchActions(item.Arg)
                list.Push(extra)

        if ResultActions._ProviderCan(item, "EditItem")
            add("Action.Edit", "res:imageres.dll,-5306", (*) => SearchWindow.EditItem(item), "F3")
        if (item.Provider = CustomCommandProvider.Id && item.Source is Map)  ; a custom command: "Set Hotkey..." or "Change Hotkey Ctrl+Alt+N..." for each of its hotkeys
            for action in CustomCommandProvider.HotkeyActions(item.Source)
                list.Push(ResultItem(action.Title, "", {Icon: "res:imageres.dll,-5306", OnRun: ((entry, *) => SearchWindow.SetHotkey(item, entry)).Bind(action.Entry)}))
        else if ResultActions.CanEdit(item)
            add("Action.AddCommand", "res:imageres.dll,-2", (*) => SearchWindow.EditItem(item), "F3")
        if ResultActions.CanDelete(item)
            add("Action.Delete", "res:shell32.dll,-240", (*) => SearchWindow.DeleteItem(item), "Ctrl+Del")
        if (item.Provider = RecentProvider.Id && item.HasOwnProp("Pinned") && item.Pinned)
            add("Action.Unpin", IconCache.Own("Pinned", "res:imageres.dll,-5303"), (*) => RecentProvider.Unpin(item.Uid))
        else if (RecentProvider.CanPin(item) && !RecentProvider.IsPinned(item))
            add("Action.Pin", IconCache.Own("Pinned", "res:imageres.dll,-5303"), (*) => RecentProvider.Pin(item))
        if LargeType.Enabled()
            add("Action.LargeType", "res:imageres.dll,-183", (*) => LargeType.Show(item.DisplayText()), "Ctrl+L")
        for extra in item.TrailActions                                      ; last: a selection without commands of its own (SelectionActions.TrailActions)
            list.Push(extra)
        return list
    }

    ; Several marked files / folders (marked with Insert in the search window) together
    static ListForMany(paths) {
        list := []
        add(title, icon, fn, hint := "") => list.Push(ResultItem(title, hint, {Icon: icon, OnRun: fn}))
        count := paths.Length
        manager := FileManagers.FileManagerFolder()
        hint := ResultActions._PasteHint(manager)
        add(I18n.T("Action.OpenAll", count), "res:imageres.dll,-5302", (*) => ResultActions.OpenAll(paths), "Enter")
        add(I18n.T("Action.CopyFiles", count), ResultActions.CopyIcon, (*) => ActionCatalog.CopyFiles(paths), hint)
        add(I18n.T("Action.CutFiles", count), ResultActions.CutIcon, (*) => ActionCatalog.CopyFiles(paths, true), hint)
        joined := TextTools.Join(paths)
        add(I18n.T("Action.CopyPaths", count), ResultActions.CopyIcon, (*) => ActionCatalog.CopyText(joined))
        destination := IsObject(manager) ? manager.Path : ""
        if (destination != "" && Path.ExistsOrRemote(destination)) {      ; no wait when the folder is on an offline server
            add(I18n.T("Action.CopyTo", manager.Tag), "folder:", (*) => ActionCatalog.CopyMany(paths, destination), Path.Compact(destination))
            add(I18n.T("Action.MoveTo", manager.Tag), "folder:", (*) => ActionCatalog.CopyMany(paths, destination, true), Path.Compact(destination))
        }
        ResultActions._ShellMenuAction(list, paths)
        add(I18n.T("Action.AddAllCommands"), "res:imageres.dll,-2", (*) => CustomCommandProvider.AddFromPaths(paths))
        add(I18n.T("Action.RecycleAll", count), "res:shell32.dll,-32", (*) => ActionCatalog.RecycleMany(paths))
        return list
    }

    ; The Windows (Explorer) context menu of the file(s), with the items other programs add (7-Zip, Git...); several only when in one folder.
    ; Shown over the search window at the selected row (KeepWindow); Shift+Enter shows Explorer's extended items too
    ; Off by default (Preferences → Features). Targets are resolved first (custom commands may say %ProgramFiles%\..., A_ScriptDir\...)
    ; The hint shows the shortcut that opens it without the panel (SearchWindow.OpenShellMenu). Its own icon (a small pop-up menu), like the
    ; other actions, not the file's: easier to find in the panel
    static ShellMenuIcon := "res:shell32.dll,-16788"
    static _ShellMenuAction(list, paths) {
        if IsObject(resolved := ResultActions.ShellMenuPaths(paths))
            list.Push(ResultItem(I18n.T("Action.ShellMenu"), "Shift+→", {Icon: ResultActions.ShellMenuIcon, KeepWindow: true, OnRun: (source) => SearchWindow.ShellMenu(source, resolved)}))
    }

    ; The paths resolved for the Windows context menu, or "" when it is off (Preferences → Features) or can't be shown for them
    static ShellMenuPaths(paths) {
        try enabled := AppSettings.Feature("ContextMenu")["Enabled"]
        if !(IsSet(enabled) && enabled && paths.Length)
            return ""
        resolved := []
        for target in paths
            resolved.Push(ActionCatalog.IsShellItem(target) ? target : Path.Resolve(target))
        return ShellContextMenu.CanShow(resolved) ? resolved : ""
    }

    ; The files / folders the Windows context menu is for: the marked ones, else the result when it is a file or folder; [] otherwise
    static ShellMenuTargets(item, markedPaths) {
        if markedPaths.Length
            return markedPaths
        return (IsObject(item) && item.Valid && (item.Kind = "file" || item.Kind = "folder")) ? [item.FullPath()] : []
    }

    ;---------------------------------------------------------------------------
    ; Edit / delete (handed to the EditItem / DeleteItem of the result's provider)
    ;---------------------------------------------------------------------------
    static CanEdit(item) {
        if ResultActions._ProviderHas(item, "EditItem")                     ; the result's provider decides (images in the clipboard history can't be edited)
            return ResultActions._ProviderCan(item, "EditItem")
        return item.Valid && item.Arg != "" && TextTools.Match(item.Kind, "^(file|folder|url)$")
    }

    static CanDelete(item) {
        return ResultActions._ProviderCan(item, "DeleteItem")
    }

    ; The result's provider edits it in another program (scripts: the registered editor) instead of a dialog of ALTRun's, which
    ; returns at once: the search window must not come back after it (it would show and then hide as the editor takes the focus)
    static EditsElsewhere(item) {
        if (item.Provider = "")
            return false
        provider := ProviderRegistry.ById(item.Provider)
        return IsObject(provider) && HasProp(provider, "EditsElsewhere") && provider.EditsElsewhere
    }

    ; true = the change was saved
    static EditItem(item) {
        if ResultActions._ProviderCan(item, "EditItem")
            return ProviderRegistry.ById(item.Provider).EditItem(item)
        if ResultActions.CanEdit(item)
            return ResultActions.AddAsCommand(item)
        return false
    }

    static DeleteItem(item) {
        if !ResultActions.CanDelete(item)
            return false
        return ProviderRegistry.ById(item.Provider).DeleteItem(item)
    }

    ; The confirmation text before deleting; a provider can explain what deleting really does with DeletePrompt(item)
    static DeletePrompt(item) {
        provider := ProviderRegistry.ById(item.Provider)
        if (IsObject(provider) && HasMethod(provider, "DeletePrompt"))
            return provider.DeletePrompt(item)
        return I18n.T("Search.ConfirmDelete", item.Title)
    }

    ; Application / file / folder / URL -> opens the edit dialog for a new custom command (a keyword etc. can be added)
    static AddAsCommand(item) {
        commandType := (item.Kind = "folder") ? "Folder" : (item.Kind = "url") ? "Url" : "File"
        target := (commandType = "Url") ? item.Arg : EnvironmentVariables.Collapse(item.Arg, CustomCommandProvider.PathVariables())   ; with the user's variables, as from Send To
        return CustomCommandProvider.Edit("", Map("Title", item.Title, "Type", commandType, "Target", target, "Arguments", item.Arguments))
    }

    ; "Copy" of a text result; a clipboard history entry is copied with its formatting (moves to the top, see ClipboardProvider.CopyEntry)
    static _CopyFn(item, target) {
        if (item.Provider = ClipboardProvider.Id && item.Source is Map)
            return (*) => ClipboardProvider.CopyEntry(item.Source)
        return (*) => ActionCatalog.CopyText(target)
    }

    ; "Paste" of a text result; a clipboard history entry pastes like Enter (moves to the top, stays on the clipboard)
    static _PasteFn(item, target) {
        if (item.Provider = ClipboardProvider.Id && item.Source is Map)
            return (*) => ClipboardProvider.PasteEntry(item.Source)
        return (*) => ActionCatalog.PasteText(target)
    }

    ; Only results that carry a Source (their entry in the settings) and whose provider implements method can be edited / deleted
    ; A provider can also let only some results be edited / deleted with CanEditItem(item) / CanDeleteItem(item)
    static _ProviderCan(item, method) {
        if !ResultActions._ProviderHas(item, method)
            return false
        provider := ProviderRegistry.ById(item.Provider)
        return HasMethod(provider, "Can" method) ? (provider.%"Can" method%(item) ? true : false) : true
    }

    static _ProviderHas(item, method) {
        if (item.Provider = "" || !IsObject(item.Source))
            return false
        provider := ProviderRegistry.ById(item.Provider)
        return IsObject(provider) && HasMethod(provider, method)
    }

    ; Copy / cut the file, copy / move to the file manager's current folder (only for real local or network paths). Paths on the
    ; network aren't checked (the panel would wait for an offline server's timeout); copying reports a missing one
    static _FileActions(list, target) {
        if (!TextTools.Match(target, "^([A-Za-z]:\\|\\\\)") || !Path.ExistsOrRemote(target))
            return
        manager := FileManagers.FileManagerFolder()
        hint := ResultActions._PasteHint(manager)
        list.Push(ResultItem(I18n.T("Action.CopyFile"), hint, {Icon: ResultActions.CopyIcon, OnRun: (*) => ActionCatalog.CopyFiles([target])}))
        list.Push(ResultItem(I18n.T("Action.CutFile"), hint, {Icon: ResultActions.CutIcon, OnRun: (*) => ActionCatalog.CopyFiles([target], true)}))
        destination := IsObject(manager) ? manager.Path : ""
        if (destination = "" || !Path.ExistsOrRemote(destination))
            return
        parent := RTrim(ActionCatalog.ParentDir(RTrim(target, "\")), "\")
        inside := (InStr(RTrim(destination, "\") "\", RTrim(target, "\") "\") = 1)   ; a folder can't be copied into itself
        if (StrLower(RTrim(destination, "\")) = StrLower(parent) || inside)
            return
        shown := Path.Compact(destination)                                  ; the hint column (and the right-click menu) stays narrow with long paths
        list.Push(ResultItem(I18n.T("Action.CopyTo", manager.Tag), shown, {Icon: "folder:", OnRun: (*) => ActionCatalog.CopyTo(target, destination)}))
        list.Push(ResultItem(I18n.T("Action.MoveTo", manager.Tag), shown, {Icon: "folder:", OnRun: (*) => ActionCatalog.CopyTo(target, destination, true)}))
    }

    ; The right-click menu's access keys, the letters Explorer uses (#690); fixed, not settable. A letter goes to the first item that
    ; has it, so a file's "Move to Recycle Bin" takes D before "Delete" (the entry). Explorer has Rename (M); ALTRun has no rename
    ; ALTRun's own copy / cut icons (Resources\Icons; imageres.dll has none that is the same on every Windows version)
    static CopyIcon => IconCache.Own("Copy", "res:imageres.dll,-5314")
    static CutIcon => IconCache.Own("Cut", "res:imageres.dll,-5314")

    static AccessKeys := [["Action.Open", "O"], ["Action.CopyFile", "C"], ["Action.Copy", "C"], ["Action.CutFile", "T"]
        , ["Action.Recycle", "D"], ["Action.Delete", "D"], ["Action.Properties", "R"]]

    ; The menu labels for actions: & doubled (shown as is), the access key marked, then the hint after a tab
    static MenuLabels(actions) {
        letters := Map(), used := Map(), labels := []
        for pair in ResultActions.AccessKeys
            if !letters.Has(title := I18n.T(pair[1]))
                letters[title] := pair[2]
        for action in actions {
            label := StrReplace(action.Title, "&", "&&")
            if (letters.Has(action.Title) && !used.Has(letter := letters[action.Title]))
                used[letter] := true, label := ResultActions.WithAccessKey(label, letter)
            labels.Push(label (action.Subtitle != "" ? "`t" action.Subtitle : ""))
        }
        return labels
    }

    ; "P&roperties" when the title has the letter (any case), else "属性(&R)" as Windows writes it for Chinese and Japanese
    static WithAccessKey(label, letter) {
        if (at := InStr(label, letter)) > 0
            return SubStr(label, 1, at - 1) "&" SubStr(label, at)
        return label (Ord(SubStr(label, -1)) < 128 ? " " : "") "(&" letter ")"
    }

    ; Copy / Cut File puts the files on the clipboard, so any file manager can paste them: name the one used last, if any
    static _PasteHint(manager) => IsObject(manager) ? I18n.T("Action.CopyFile.Hint", manager.Tag) : I18n.T("Action.CopyFile.HintFolder")
}
