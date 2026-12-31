;===============================================================================
; PrefsListPages.ahk - Preferences pages that are lists: Custom Commands, Content Types, Snippets, Web Search, Scripts, Hotkeys (AutoHotkey v2)
;-------------------------------------------------------------------------------
; With what the lists share: what makes two items the same (CommandKeys ...; "Add Examples"), import / export (CSV).
; See PrefsPages.ahk for how the pages are split and built.
;===============================================================================

class PrefsListPages {
    static BuildCommands() {
        PrefsForm.BeginPage("Prefs.Page.Commands")
        list := PrefsForm.List("CustomCommands", 540
            , [["Prefs.Col.Title", "Title", 140], ["Prefs.Col.Type", "Type", 70], ["Prefs.Col.Target", "Target", 175], ["Prefs.Col.Keyword", "Keyword", 70], ["Prefs.Col.Status", "Status", 70]]   ; Status takes the rest (about 100 px): just fits "Unknown {date}"
            , (owner, title, item, original) => PrefsListPages.EditCommand(owner, title, item), () => CustomCommandProvider.NewCommand()   ; the edit dialog with "Set Hotkey..." (the Hotkeys list being edited)
            , (item, roots) => CustomCommandProvider.CheckTarget(item, roots), "", true
            , {Label: "Prefs.AddExamples", Keys: (item) => PrefsListPages.CommandKeys(item)}
            , PrefsListPages._CommandsMenu(PrefsListPages._TableMenu({Title: "Cmd.Import.Title", Columns: "Cmd.Import.Columns", None: "Cmd.Import.None"   ; More ▾: Check Paths and the conversions, Import / Export (#691)
                , Skipped: "Cmd.Import.Skipped", Done: "Cmd.Export.Done", FileName: "Custom Commands.csv"
                , Import: (rows, items) => CustomCommandProvider.ImportRows(rows, items), Export: (items) => CustomCommandProvider.ExportRows(items)}))
            , {DeletePrompt: (item) => CustomCommandProvider.DeleteQuestion(item, PrefsListPages._WorkingHotkeys())   ; the hotkeys that run it go too
             , AfterDelete: (item) => CustomCommandProvider.RemoveHotkeys(item, PrefsListPages._WorkingHotkeys())   ; (the Hotkeys page redraws when shown)
             , DeleteNote: (items) => CustomCommandProvider.DeleteManyNote(items, PrefsListPages._WorkingHotkeys())   ; several at once
             , Hint: (item) => CustomCommandProvider.PlaceholderStatus(item, PrefsListPages._WorkingHotkeys())   ; e.g. "{query} empty"
             , Duplicate: (item, items) => PrefsListPages.DuplicateCommand(item, items)})
        PrefsForm._current.OnShow := () => list.Redraw.Call()               ; a hotkey set on the Hotkeys page meanwhile can give a {query} command its text
        PrefsForm.Note("Prefs.CommandsNote")
    }

    ; ALTRun's own environment variables (#829): set at start-up (EnvironmentVariables.Apply); the Status column says why one isn't
    ; set, or what it expands to
    static BuildVariables() {
        PrefsForm.BeginPage("Prefs.Page.Variables")
        working := () => PreferencesWindow.GetPath(PreferencesWindow.Working, "EnvironmentVariables")
        PrefsForm.List("EnvironmentVariables", 510
            , [["Prefs.Col.Name", "Name", 150], ["Prefs.Col.Value", "Value", 250], ["Prefs.Col.Status", "Status", 140]]
            , (owner, title, item, original) => PrefsListPages.EditVariable(owner, title, item, original, working())
            , () => Map("Name", "", "Value", ""), "", "", true, "", ""
            , {Hint: (item) => EnvironmentVariables.StatusText(item, working())})
        PrefsForm.Note("Prefs.VariablesNote")
    }

    ; The edit dialog of a variable: the name is checked against the others in the list (original = the one edited, "" when new)
    static EditVariable(owner, title, item, original, items) {
        name := ItemEditor.Field("Name", "Prefs.Col.Name", "text", true, "", I18n.T("EnvVar.Hint.Name"))
        name.Check := (value, edited) => EnvironmentVariables.Problem(edited, items, original)
        return ItemEditor.Edit(owner, title, [name, ItemEditor.Field("Value", "Prefs.Col.Value", "text", true, "", I18n.T("EnvVar.Hint.Value"))], item)
    }

    ; Duplicate on the Commands page (#695): a copy of the command named "<title> (2)" (see _CopyName), without its Id (it gets one of
    ; its own: the hotkeys and content types that use the original keep using it) and without its keyword (two commands with one keyword
    ; would both match it)
    static DuplicateCommand(command, commands) {
        copy := PreferencesWindow.DeepCopy(command)
        if copy.Has("Id")
            copy.Delete("Id")
        copy["Keyword"] := ""
        return PrefsListPages._CopyName(copy, commands, "Title")
    }

    ; Duplicate on the Snippets page (#907): a copy named "<name> (2)", without its keyword (auto-expansion would have two snippets for
    ; one abbreviation, and only the last in the list would expand)
    static DuplicateSnippet(snippet, snippets) {
        copy := PreferencesWindow.DeepCopy(snippet)
        copy["Keyword"] := ""
        return PrefsListPages._CopyName(copy, snippets, "Name")
    }

    ; The copy's name gets the first number no other item has: "A" -> "A (2)", and "A (2)" gives "A (3)", not "A (2) (2)"; an empty
    ; name stays empty
    static _CopyName(copy, items, field) {
        name := copy.Has(field) ? Trim(copy[field]) : ""
        if (name = "")
            return copy
        stem := TextTools.Replace(name, "\s\(\d{1,3}\)$")              ; not a year: "Report (2026)" stays
        taken := Map()
        taken.CaseSense := false
        for each in items
            if (each is Map && each.Has(field))
                taken[Trim(each[field])] := true
        n := 2
        while taken.Has(stem " (" n ")")
            n++
        copy[field] := stem " (" n ")"
        return copy
    }

    ; A command's edit dialog in Preferences: hotkeys set there go to the Hotkeys list being edited (saved on Apply, as other changes)
    static EditCommand(owner, title, item) {
        if !(PrefsListPages._WorkingHotkeys() is Array)
            PreferencesWindow.SetPath(PreferencesWindow.Working, "Hotkeys", [])
        commands := PreferencesWindow.GetPath(PreferencesWindow.Working, "CustomCommands")
        result := CustomCommandProvider.EditDialog(owner, title, item, {Commands: (commands is Array) ? commands : [], Hotkeys: PrefsListPages._WorkingHotkeys()
            , Value: (path) => PreferencesWindow.BoundValue(path)})
        if !IsObject(result)
            return ""
        if result.HotkeysChanged                                            ; the list already changed: Apply is needed even when the command didn't
            PreferencesWindow.MarkDirty()
        return result.Command
    }

    ; Actions on selected content: the hotkey, the user's content types (a list), and a test box that shows the types and commands of a sample.
    ; In sections, with the label column as narrow as on General, so the hotkey box is in the same place there and here
    static BuildSelection() {
        PrefsForm.BeginPage("Prefs.Page.Selection", 120, true)
        PrefsForm.Section("Prefs.Section.SelectionHotkey")
        PrefsForm.Row("General.SelectionHotkey", "Prefs.SelectionHotkey", "K", "hotkey")
        PrefsForm.Row("General.SelectionOpenHotkey", "Prefs.SelectionOpenHotkey", "K", "hotkey")
        PrefsForm.Section("Prefs.Section.ContentTypes")                     ; its description: how to use it, in three steps
        commands := () => PreferencesWindow.GetPath(PreferencesWindow.Working, "CustomCommands")
        commandList() => (commands() is Array) ? commands() : []
        usedBy(name) {                                                      ; the commands (being edited too) that list this type
            text := ""
            for title in SelectionActions.CommandTitles([name], commandList())
                text .= (text = "" ? "" : ", ") title
            return text
        }
        list := PrefsForm.List("ContentTypes", 190
            , [["Prefs.Col.Name", "Name", 95], ["Prefs.Col.Kind", "Kind", 105, (kind) => SelectionActions.KindText(kind)]
             , ["Prefs.Col.Pattern", "Pattern", 125], ["SelType.OpenCommand", "OpenCommand", 100, (id) => SelectionActions.CommandTitle(id, commandList())]
             , ["Prefs.Col.UsedBy", "Name", 135, usedBy]]
            , (owner, title, item, *) => ItemEditor.Edit(owner, title, SelectionActions.TypeEditorFields("", item.Has("Name") ? item["Name"] : ""), item)
            , () => SelectionActions.NewType(), "", "", true
            , {Label: "Prefs.AddExamples", Keys: (item) => PrefsListPages.SelectionTypeKeys(item), After: () => PrefsListPages._AddSelectionExampleCommands()})
        PrefsForm.Note("Prefs.SelectionTypesNote")
        ; the test box: not a setting (no "Apply"), so its controls are added here rather than through PrefsForm.Add.
        ; A file path can be typed, dropped on the box or chosen with "..."
        PrefsForm.Label("Prefs.SelectionTest")
        window := PreferencesWindow.Gui
        sample := window.Add("Edit", "x" PrefsForm.InputX() " y" PrefsForm._y " w" PrefsForm.Width("L", true) " r1 Hidden")
        Win.SetCueBanner(sample.Hwnd, I18n.T("Prefs.SelectionTest.Cue"))
        browse := window.Add("Button", "x+4 yp-1 w30 h" (PrefsForm.ButtonH - 2) " Hidden", "...")
        PrefsForm._current.Controls.Push(sample, browse)
        PrefsForm.Below(4, sample, browse)
        PrefsForm.Desc("Prefs.SelectionTest", PrefsForm.InputX())           ; how to use the test box
        PrefsForm._y -= 6
        result := window.Add("Text", "x" PrefsForm.InputX() " y" PrefsForm._y " w" PrefsForm.InputW() " r2 0x80 Hidden")   ; SS_NOPREFIX: & as it is
        PrefsForm._current.Controls.Push(result)
        PrefsForm.Below(4, result)
        update(*) {
            types := ContentTypes.SampleTypes(sample.Value, list.Items)
            result.Value := types.Length ? PrefsListPages.SelectionTestText(types, commandList()) : ""
        }
        choose(*) {
            window.Opt("+OwnDialogs")                                       ; the file dialog belongs to Preferences: it stays in front and Preferences waits for it
            if ((chosen := FileSelect(1, , I18n.T("Prefs.SelectionTest"))) != "")   ; 1: the file must exist
                sample.Value := chosen, update()
        }
        dropped(guiObj, ctrl, files, *) {
            if (IsObject(ctrl) && ctrl.Hwnd = sample.Hwnd && files.Length)
                sample.Value := files[1], update()
        }
        sample.OnEvent("Change", update)
        browse.OnEvent("Click", choose)
        window.OnEvent("DropFiles", dropped)
        PrefsForm._current.OnShow := () => (list.Reload.Call(), update())   ; commands may have changed on their own page meanwhile
        PrefsListPages._selection := {List: list, Sample: sample, Result: result, Browse: browse}
    }

    ; The test result: the types (saying when none of the user's own matched) and the commands that would come first
    static SelectionTestText(types, commands) {
        names := ""
        for name in types
            names .= (names = "" ? "" : ", ") name
        if (types.Length = 1)
            names .= " " I18n.T("Prefs.SelectionTest.NoOwnType")
        titles := ""
        for title in SelectionActions.CommandTitles(types, commands)
            titles .= (titles = "" ? "" : ", ") title
        return I18n.T("Prefs.SelectionTest.Types", names) "`n" I18n.T("Prefs.SelectionTest.Commands", (titles = "") ? I18n.T("Prefs.SelectionTest.None") : titles)
    }

    ; "Add Examples" on the Selection page also brings the example commands for the example types into Custom Commands (being edited):
    ; adds the missing ones, and sets the type on a command of the same name that isn't set for any type yet. Returns the line for the message
    static _AddSelectionExampleCommands() {
        commands := PreferencesWindow.GetPath(PreferencesWindow.Working, "CustomCommands")
        if !(commands is Array)
            return ""
        result := SelectionActions.AddExampleCommands(commands, AppSettings._DefaultCommands())
        if !(result.Added || result.Linked)
            return ""
        PreferencesWindow.MarkDirty(true)
        if PreferencesWindow._lists.Has("CustomCommands")                  ; the Commands page is built: show them there too
            PreferencesWindow._lists["CustomCommands"].Reload.Call()
        return I18n.T("Prefs.SelectionExampleCommands", result.Added, result.Linked)
    }

    ; content types: the name ("Add Examples" skips a default whose name is already in the list)
    static SelectionTypeKeys(item) => [PrefsListPages._Field(item, "Name") = "" ? "" : "Name: " PrefsListPages._Field(item, "Name")]
    static _selection := ""

    static BuildSnippets() {
        PrefsForm.BeginPage("Prefs.Page.Snippets", 146, true), page := PrefsForm._current   ; "Restore clipboard after" fits
        boxW := 190                                                         ; one width for the boxes of Search and paste, as on Appearance (maintainer 12-28)
        List() {
            PrefsForm.Desc("Prefs.Section.Snippets", PrefsForm.ContentX)
            PrefsForm.List("Snippets", PrefsForm.ButtonY - 20 - PrefsForm._y    ; down to the bottom of the tab, however many lines the description takes
                , [["Prefs.Col.Name", "Name", 150], ["Prefs.Col.Keyword", "Keyword", 90], ["Prefs.Col.Text", "Text", 300]]
                , SnippetProvider.EditorFields(), () => SnippetProvider.NewSnippet(), "", "", true
                , {Label: "Prefs.AddExamples", Keys: (item) => PrefsListPages.SnippetKeys(item)}
                , PrefsListPages._TableMenu({Title: "Snippet.Import.Title", Columns: "Snippet.Import.Columns", None: "Snippet.Import.None"   ; More ▾: Import / Export, then Add Examples
                    , Skipped: "Snippet.Import.Skipped", Done: "Snippet.Export.Done", FileName: "Snippets.csv", Export: (items) => SnippetProvider.ExportRows(items)
                    , Import: (rows, items) => SnippetProvider.ImportRows(rows, items, PreferencesWindow.GetPath(PreferencesWindow.Working, "Features.Snippets.ExpandPrefix"))})
                , {Duplicate: (item, items) => PrefsListPages.DuplicateSnippet(item, items)})
        }
        SearchAndPaste() {
            PrefsForm.Section("Prefs.Section.SnippetSearch")
            PrefsForm.Row("Features.Snippets.Hotkey", "Prefs.SnippetHotkey", boxW, "hotkey")   ; lists all snippets (#889)
            PrefsForm.Row("Features.Snippets.Keyword", "Prefs.SnippetKeyword", boxW)
            PrefsForm.TitledCheck("Features.Snippets.SearchText", "Prefs.Col.Text", "Prefs.SnippetSearchText")
            PrefsForm.Section("Prefs.Section.SnippetPaste")
            PrefsForm.Row("Features.Snippets.PasteMode", "Prefs.PasteMode", boxW, "choice", ["Auto", "Clipboard", "Type"]
                , [I18n.T("Prefs.PasteMode.Auto"), I18n.T("Prefs.PasteMode.Clipboard"), I18n.T("Prefs.PasteMode.Type")])
            PrefsForm.Row("Features.Snippets.PasteDelay", "Prefs.PasteDelay", boxW, "number")
        }
        Expanding() {                                                       ; the rows that only matter while it is on: grayed out with it
            PrefsForm.Section("Prefs.Section.SnippetExpand")
            expand := PrefsForm.TitledCheck("Features.Snippets.AutoExpand", "Prefs.SnippetExpansion", "Prefs.SnippetAutoExpand")
            from := page.Controls.Length
            PrefsForm.Row("Features.Snippets.ExpandPrefix", "Prefs.ExpandPrefix", 120)
            PrefsForm.Section("Prefs.Section.SnippetNever")
            table := PrefsListPages._ExpandTable("Features.Snippets.ExpandExclude")
            rows := []
            Loop page.Controls.Length - from
                rows.Push(page.Controls[from + A_Index])
            update := (*) => PrefsForm._EnableAll(rows, expand.Value = 1)
            update()
            expand.OnEvent("Click", update)
            PrefsListPages._snippetsPage := {Expand: expand, Update: update, Table: table}
        }
        PrefsForm.Tabs(["Prefs.Section.Snippets", List], ["Prefs.Snippets.Tab.Search", SearchAndPaste], ["Prefs.Section.SnippetExpand", Expanding])
    }

    static _snippetsPage := ""

    ; The programs snippets don't expand in: those of the default settings (AppSettings.DefaultExpandExclude), then the user's own
    static _ExpandTable(path) {
        rows := []
        for each in [["mstsc", I18n.T("Prefs.ExpandMstsc")], ["ToDesk", "ToDesk"], ["SunloginClient", I18n.T("Prefs.ExpandSunlogin")], ["AnyDesk", "AnyDesk"], ["TeamViewer", "TeamViewer"], ["rustdesk", "RustDesk"]]
            rows.Push([["ahk_exe " each[1] ".exe"], {Name: each[2], About: "Prefs.ExpandRemote", Desc: "Prefs.ExpandRemote.Desc"}])
        for name in ["KeePass", "KeePassXC"]
            rows.Push([["ahk_exe " name ".exe"], {Name: name, About: "Prefs.ClipPassword", Desc: "Prefs.ExpandPasswordTip"}])
        table := CheckTable(rows, {Headers: ["Prefs.DateCol.Programs", "Prefs.Col.Kind"], Rows: 10, Tall: true
            , Added: {Path: path, Off: path "Off", About: "Prefs.QSAdded", Desc: "Prefs.ExpandAddedTip"}})
        table.Buttons("Prefs.ExpandExclude", (info, lines) => (row := table.Covers(info)) ? WindowLists.Covered(row) : WindowLists.AddProgram(info, lines))
        return table
    }

    ; "Add Examples" / "Add Built-ins": the texts that identify an item, so that a default already in the list is skipped (PrefsForm.AddMissing).
    ; Keywords may hold several, separated by commas: sharing any one of them counts. "" = nothing to compare
    static CommandKeys(item) => PrefsListPages._Keys(item, "Title")             ; custom commands: the title or a keyword
    static SnippetKeys(item) => PrefsListPages._Keys(item, "Name")              ; snippets: the name or a keyword
    static EngineKeys(item) => PrefsListPages._Keys(item, "Id")                 ; search engines: the built-in Id or a keyword

    ; custom hotkeys: the key and the window it works in, together; the key as HotkeyBox writes it (Ctrl+Alt+F typed as !^f is ^!f)
    static HotkeyKeys(item) {
        key := TextTools.Replace(PrefsListPages._Field(item, "Key"), "^[~*$]+")      ; hotkey options that don't change the key
        if (key = "")
            return [""]
        if TextTools.Match(key, "^((?:[<>]?[\^!+#])*)(.+)$", &m)
            key := HotkeyBox.Compose(m[1], m[2])
        return [key "|" PrefsListPages._Field(item, "WinTitle")]
    }

    static _Keys(item, nameKey) {
        name := PrefsListPages._Field(item, nameKey)
        keys := [name = "" ? "" : nameKey ": " name]
        for keyword in SearchQuery.Keywords(PrefsListPages._Field(item, "Keyword"))
            keys.Push("Keyword: " keyword)
        return keys
    }

    static _Field(item, key) => (item is Map && item.Has(key)) ? Trim(item[key] "") : ""

    ; Custom Commands → More: after Check Paths, the two path conversions, then table (Import / Export). Right-click on a row: the
    ; conversions for that command only (Row)
    static _CommandsMenu(table) {
        actions := [{Label: I18n.T("Prefs.UseVariables"), Click: (list, *) => PrefsListPages.ConvertPaths(list, true), Row: (list, item) => PrefsListPages.ConvertPaths(list, true, item)}
                  , {Label: I18n.T("Prefs.ExpandVariables"), Click: (list, *) => PrefsListPages.ConvertPaths(list, false), Row: (list, item) => PrefsListPages.ConvertPaths(list, false, item)}, "-"]
        actions.Push(table*)
        return actions
    }

    ; "Use Variables in Paths" (toVariables) / "Expand Variables in Paths": the targets of the commands shown (the filter applies;
    ; not URLs, CustomCommandProvider.ConvertedTarget), or of only (the right-clicked command), after asking with the first few. Like
    ; any change in Preferences, saved on OK / Apply and dropped on Cancel
    static ConvertPaths(list, toVariables, only := "") {
        vars := toVariables ? CustomCommandProvider.PathVariables() : ""
        changes := []
        for command in (IsObject(only) ? [only] : list.Shown.Call())
            if ((target := CustomCommandProvider.ConvertedTarget(command, toVariables, vars)) != "")
                changes.Push({Command: command, Target: target})
        title := I18n.T(toVariables ? "Prefs.UseVariables" : "Prefs.ExpandVariables"), owner := " Owner" PreferencesWindow.Gui.Hwnd
        if !changes.Length {
            MsgBox(PrefsListPages.NoConversionText(toVariables, vars, only), title, "Iconi" owner)
            return
        }
        if (MsgBox(PrefsListPages.ConvertPrompt(changes), title, "OKCancel Icon?" owner) != "OK")
            return
        changed := []
        for change in changes
            change.Command["Target"] := change.Target, changed.Push(change.Command)
        list.Changed.Call(changed)
    }

    ; Why nothing was converted: no variables at all, else for one command (only) why its target stays, else for the list
    static NoConversionText(toVariables, vars, only := "") {
        if (toVariables && !vars.Length)
            return I18n.T("Prefs.PathsNoVariables")
        if !IsObject(only)
            return I18n.T(toVariables ? "Prefs.PathsNone.Use" : "Prefs.PathsNone.Expand")
        title := only.Has("Title") ? only["Title"] : ""
        if (only.Has("Type") && only["Type"] = "Url")
            return I18n.T("Prefs.PathNone.Url", title)
        return I18n.T(toVariables ? "Prefs.PathNone.Use" : "Prefs.PathNone.Expand", title)
    }

    ; The question before converting: how many, the first ones (title, old target -> new), then that OK / Apply saves them
    static ConvertPrompt(changes, listed := 5) {
        text := I18n.T("Prefs.PathsConfirm", changes.Length)
        for change in changes {
            if (A_Index > listed) {
                text .= "`n`n" I18n.T("Prefs.PathsMore", changes.Length - listed)
                break
            }
            command := change.Command
            text .= "`n`n" (command.Has("Title") ? command["Title"] : "") ":`n    " command["Target"] "`n→ " change.Target
        }
        return text "`n`n" I18n.T("Prefs.PathsSaved")
    }

    ; "Import from a table..." / "Export to CSV..." in the More menu of a list (snippets, custom commands, web searches). kind: the list's own
    ; texts (Title, Columns, None, Skipped, Done: I18n keys), FileName (suggested when exporting), Import: (rows, items) => {Added, Updated,
    ; Skipped} merging the rows into the list's items in place, Export: (items) => rows (the first one the header)
    static _TableMenu(kind) => [{Label: I18n.T("Table.Import"), Click: (list, *) => PrefsListPages._ImportTable(list, kind)}
                              , {Label: I18n.T("Table.Export"), Click: (list, *) => PrefsListPages._ExportTable(list, kind)}]

    ; Import from a table: paste what was copied from Excel, or read a CSV / TSV file; merged into the list (closing Preferences with Cancel doesn't save it)
    static _ImportTable(list, kind) {
        owner := PreferencesWindow.Gui, title := I18n.T(kind.Title), state := {Message: ""}
        g := Gui("+Owner" owner.Hwnd " -MinimizeBox", title)
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        g.AddText("xm w560", I18n.T("Table.Import.Help"))
        g.SetFont("s8")
        g.AddText("xm y+4 w560 " Win.GrayText, I18n.T(kind.Columns))
        g.SetFont("s9")
        box := g.AddEdit("xm y+8 w560 r12 +Multi +WantTab")
        Win.FixLineBreaks(box)                                              ; a table copied from a web page: one row per line
        g.AddButton("xm y+12 w100", I18n.T("Table.Import.File")).OnEvent("Click", ChooseFile)
        g.AddButton("x" (14 + 560 - 170) " yp w80 Default", I18n.T("Table.Import.Ok")).OnEvent("Click", DoImport)
        g.AddButton("x+10 yp w80", I18n.T("Prefs.Cancel")).OnEvent("Click", (*) => g.Destroy())
        g.OnEvent("Escape", (*) => g.Destroy())
        g.OnEvent("Close", (*) => g.Destroy())
        hwnd := g.Hwnd                                                      ; g.Hwnd throws once the window is destroyed
        owner.Opt("+Disabled")
        Win.ShowOnScreen(g)
        WinWaitClose("ahk_id " hwnd)
        owner.Opt("-Disabled")
        try WinActivate("ahk_id " owner.Hwnd)
        if (state.Message != "")
            MsgBox(state.Message, title, "Iconi Owner" owner.Hwnd)
        return

        ChooseFile(*) {
            g.Opt("+OwnDialogs")
            selected := FileSelect(1, , title, I18n.T("Table.Import.Filter"))
            if (selected = "")
                return
            try box.Value := DelimitedText.ReadFile(selected)
            catch as e
                MsgBox(e.Message, title, "Icon! Owner" g.Hwnd)
        }
        DoImport(*) {
            result := kind.Import.Call(DelimitedText.Parse(box.Value), list.Items)
            if !(result.Added || result.Updated) {
                MsgBox(I18n.T(kind.None), title, "Icon! Owner" g.Hwnd)
                return
            }
            PreferencesWindow.MarkDirty(true)
            list.Reload.Call()
            state.Message := I18n.T("Table.Import.Done", result.Added, result.Updated)
                . (result.Skipped ? "`n" I18n.T(kind.Skipped, result.Skipped) : "")
            g.Destroy()
        }
    }

    ; Export as CSV (UTF-8 with BOM, so Excel opens it without garbled text): the list in Preferences now, including unsaved changes
    static _ExportTable(list, kind) {
        owner := PreferencesWindow.Gui, title := I18n.T("Table.Export")
        owner.Opt("+OwnDialogs")
        target := FileSelect("S16", kind.FileName, title, I18n.T("Table.Export.Filter"))
        if (target = "")
            return
        if !TextTools.Match(target, "i)\.(csv|txt)$") {
            target .= ".csv"                                                ; the dialog asked about replacing the name without it, not this one
            if (FileExist(target) && MsgBox(I18n.T("Table.Export.Exists", target), title, "YesNo Icon? Default2 Owner" owner.Hwnd) != "Yes")
                return
        }
        rows := kind.Export.Call(list.Items)
        try PrefsListPages.WriteCsv(target, rows)
        catch as e {
            MsgBox(e.Message, title, "Icon! Owner" owner.Hwnd)
            return
        }
        MsgBox(I18n.T(kind.Done, rows.Length - 1, target), title, "Iconi Owner" owner.Hwnd)
    }

    ; rows -> a CSV file, UTF-8 with a BOM (Excel reads it without garbled text); written whole before an old file is replaced (SafeFile),
    ; so a write that fails halfway leaves the old one as it was
    static WriteCsv(target, rows) => SafeFile.WriteText(target, Chr(0xFEFF) DelimitedText.ToCsv(rows))

    ; Pure function: an engine's addresses (one per line) in the list's one line
    static UrlCell(url) => TextTools.Replace(Trim(url, " `t`r`n"), "\s*[\r\n]\s*", "  |  ")

    static BuildWebSearch() {
        PrefsForm.BeginPage("Prefs.Page.WebSearch", 130, true)              ; in sections like Snippets: the list, then its options with the label at the left edge
        fallbacks := {Update: ""}                                           ; the fallback list below: follows the engines as they are edited
        PrefsForm.Section("Prefs.Section.WebSearch")
        PrefsForm.List("Features.WebSearch.Engines", 290                    ; 30 px less for the section title
            , [["Prefs.Col.Keyword", "Keyword", 70], ["Prefs.Col.Title", "Title", 130], ["Prefs.Col.Url", "Url", 340, (value) => PrefsListPages.UrlCell(value)]]
            , (owner, title, item, original := "") => WebSearchProvider.Edit(owner, title, item, PreferencesWindow.GetPath(PreferencesWindow.Working, "Features.WebSearch.Engines"), original)
            , () => WebSearchProvider.NewEngine(), "", "", true
            , {Label: "Prefs.AddBuiltins", Keys: (item) => PrefsListPages.EngineKeys(item)}
            , PrefsListPages._TableMenu({Title: "Web.Import.Title", Columns: "Web.Import.Columns", None: "Web.Import.None"   ; More ▾: Import / Export (#691)
                , Skipped: "Web.Import.Skipped", Done: "Web.Export.Done", FileName: "Web Searches.csv"
                , Import: (rows, items) => WebSearchProvider.ImportRows(rows, items), Export: (items) => WebSearchProvider.ExportRows(items)})
            , {Changed: () => IsObject(fallbacks.Update) && fallbacks.Update.Call()})
        PrefsForm.Section("Prefs.Section.Options")
        fallbacks.Update := PrefsListPages.FallbackList("Features.WebSearch.Engines", "Features.WebSearch.Fallbacks")
    }

    ; Fallback searches (path: engine Ids or "files", in order) as a list of every engine and "Search files" with check boxes and
    ; Move Up / Move Down, so nobody needs to know the Ids: saved as the Ids checked, in the list's order. Returns the function
    ; that updates it after the engines above changed (added, deleted, renamed): checks and order stay, new engines come last
    static FallbackList(enginesPath, path) {
        engines := () => PreferencesWindow.GetPath(PreferencesWindow.Working, enginesPath)
        label := PrefsForm.Label("Prefs.Fallbacks")
        x := PrefsForm.InputX(), buttonW := 100, listW := PrefsForm.InputW() - buttonW - 8
        list := PrefsForm.Add("ListView", "x" x " w" listW " r5 Checked -Hdr NoSort -Multi", [I18n.T("Prefs.Col.Title")])
        top := PrefsForm._y
        up := PrefsForm.Add("Button", "x" (x + listW + 8) " w" buttonW " h" PrefsForm.ButtonH, I18n.T("Prefs.MoveUp"))
        PrefsForm._y := top + PrefsForm.ButtonH + 6
        down := PrefsForm.Add("Button", "x" (x + listW + 8) " w" buttonW " h" PrefsForm.ButtonH, I18n.T("Prefs.MoveDown"))
        PrefsForm._y := top
        state := {Rows: [], Signature: PrefsListPages.FallbackSignature(engines()), Filling: false}
        saved := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        Fill(PrefsListPages.FallbackRows(engines(), (saved is Array) ? saved : []))
        list.OnEvent("ItemCheck", (*) => state.Filling || PreferencesWindow.MarkDirty())
        up.OnEvent("Click", (*) => Move(-1))
        down.OnEvent("Click", (*) => Move(1))
        PrefsForm.Bind(path, () => PrefsListPages.FallbackIds(Current()))
        PrefsForm.BelowInput("Prefs.Fallbacks", label, list, up, down)
        return Update

        Fill(rows, select := 0) {                                           ; filling checks rows: not a change by the user
            state.Filling := true, state.Rows := rows
            list.Opt("-Redraw")
            list.Delete()
            for row in rows
                list.Add(row.Checked ? "Check" : "", row.Label)
            if select
                list.Modify(select, "Select Focus Vis")
            list.Opt("+Redraw")
            PrefsForm.FitColumns(list)                                      ; one column, the width of the list (less a scroll bar when needed)
            state.Filling := false
        }
        Current() {                                                         ; the rows with their check boxes as they are now
            checked := Map(), row := 0
            while (row := list.GetNext(row, "C"))
                checked[row] := true
            rows := []
            for index, each in state.Rows
                rows.Push({Id: each.Id, Label: each.Label, Checked: checked.Has(index)})
            return rows
        }
        Update() {                                                          ; only when an Id or a title changed (filtering the engines calls it too)
            if ((signature := PrefsListPages.FallbackSignature(engines())) == state.Signature)
                return
            state.Signature := signature
            Fill(PrefsListPages.FallbackRows(engines(), Current()))
        }
        Move(delta) {
            rows := Current()
            if (!(row := list.GetNext()) || !(target := PrefsForm.MoveIndex(rows, row, delta)))
                return
            Fill(rows, target)
            list.Focus()
            PreferencesWindow.MarkDirty(true)
        }
    }

    ; Pure function: the rows of the fallback list, [{Id, Label, Checked}]: first the ones in previous, in its order (previous: the saved
    ; Ids, all checked, or the rows shown before [{Id, Checked}]), then the other engines unchecked in the list's order, then "Search files".
    ; Ids compare case-insensitively (as Fallbacks finds engines); an Id no engine has any more is dropped; engines without an Id aren't listed
    static FallbackRows(engines, previous) {
        known := Map(), order := []
        for engine in engines {
            if !(engine is Map) || !engine.Has("Id") || (id := Trim(engine["Id"])) = "" || known.Has(key := StrLower(id)) || key = "files"
                continue
            title := engine.Has("Title") ? Trim(engine["Title"]) : ""
            known[key] := {Id: id, Label: (title != "") ? title : id}, order.Push(key)
        }
        known["files"] := {Id: "files", Label: I18n.T("Prefs.Fallbacks.Files")}, order.Push("files")
        rows := [], used := Map()
        for entry in previous {
            key := StrLower(Trim(IsObject(entry) ? entry.Id : String(entry)))
            if (!known.Has(key) || used.Has(key))
                continue
            rows.Push({Id: known[key].Id, Label: known[key].Label, Checked: IsObject(entry) ? entry.Checked : true}), used[key] := true
        }
        for key in order
            if !used.Has(key)
                rows.Push({Id: known[key].Id, Label: known[key].Label, Checked: false})
        return rows
    }

    ; The Fallbacks setting from the rows: the Ids checked, in order
    static FallbackIds(rows) {
        ids := []
        for row in rows
            if row.Checked
                ids.Push(row.Id)
        return ids
    }

    ; What the fallback list shows of the engines (Ids and titles): it is filled again only when this changes
    static FallbackSignature(engines) {
        text := ""
        for engine in engines
            if (engine is Map)
                text .= (engine.Has("Id") ? engine["Id"] : "") "`t" (engine.Has("Title") ? engine["Title"] : "") "`n"
        return text
    }

    ; Scripts extension in sections: the Scripts folder (Features.Scripts.Folder), its subfolders (Subfolders, right of the folder's buttons,
    ; #975) and the keyword (#802; the editor is the text editor on the General page since #908), the scripts found (double-click edits,
    ; EditScript; a filter box on the section's title row; the Folder column only when a script is in a subfolder). The check box at the top
    ; is the one on the Features page too (FeatureToggle); with it off the rest is grayed out
    static BuildScripts() {
        PrefsForm.BeginPage("Prefs.Page.Scripts", 146, true), page := PrefsForm._current
        grayOut := ""
        toggle := PrefsForm.FeatureToggle("Scripts", "Prefs.Toggle.Scripts", () => grayOut.Call())   ; also after a click on the Features page
        after := page.Controls.Length, PrefsForm._y += 2
        List() {
            PrefsForm.Desc("Prefs.Section.ScriptList", PrefsForm.ContentX)
            PrefsForm.ShortButtons(120                                      ; the script library: the website's list of ready-made scripts
                , ["Prefs.ScriptsFolder", (*) => (ScriptProvider.OpenFolder(), PrefsListPages._FillScripts())]
                , ["Prefs.ScriptLibrary", (*) => ActionCatalog.OpenUrl(App.Website "#scripts")])
            PrefsForm._y += 4, top := PrefsForm._y, buttonsY := PrefsForm.ButtonY - 54   ; the buttons where the other lists have them (PrefsForm.List)
            listView := PrefsForm.Add("ListView", "w" PrefsForm.ContentW " h126 -Multi NoSort Grid ReadOnly"
                , [I18n.T("Prefs.Col.Name"), I18n.T("Prefs.Col.Keyword"), I18n.T("Prefs.Col.Argument"), I18n.T("Prefs.Col.Selection"), I18n.T("Prefs.Col.Mode"), I18n.T("Prefs.Col.Folder"), I18n.T("Prefs.Col.File")])
            for index, width in [105, 60, 80, 80, 130, 0, 80]   ; the Folder column only with a script in a subfolder (_FillScripts); the last one (File) fills the rest
                listView.ModifyCol(index, width)
            listView.OnEvent("DoubleClick", (ctrl, row) => IsObject(script := PrefsListPages._ScriptAt(row)) ? ScriptProvider.EditScript(script)
                : (row && !ScriptProvider.Scripts.Length) ? ActionCatalog.OpenUrl(App.Website "#scripts") : "")   ; the "no scripts yet" row: the script library
            listView.OnEvent("ItemSelect", (ctrl, row, selected) => PrefsListPages._ShowScriptDetail(selected ? row : 0))
            listView.OnEvent("ContextMenu", (ctrl, row, isRightClick, x, y) => PrefsListPages._ScriptMenu(row, x, y))
            listView.OnNotify(-12, (ctrl, lParam) => PrefsListPages._ScriptRowDraw(lParam))   ; NM_CUSTOMDRAW: a filter script that can't run is red
            PreferencesWindow.Gui.SetFont("s8")
            detail := PrefsForm.Add("Text", "x" PrefsForm.ContentX " w" PrefsForm.ContentW " r4 " Win.GrayText " 0x180")   ; a fixed height, four lines: the list doesn't move with the text;
                                                                            ; SS_NOPREFIX: & shows as it is; SS_NOTIFY: gets the mouse, for the whole text of one cut off
            PreferencesWindow.Gui.SetFont("s9")
            detail.GetPos(, , , &detailH), detail.Move(, buttonsY - 8 - detailH), listView.Move(, , , buttonsY - 8 - detailH - 6 - top)   ; the list takes what is left
            PrefsForm._y := buttonsY, buttons := []
            for each in [["Action.EditFile", ScriptProvider.EditScript.Bind(ScriptProvider)], ["Action.Run", (script) => PrefsListPages._RunScript(script)]]
                buttons.Push(button := PrefsForm.Add("Button", (A_Index = 1 ? "" : "x+8 yp ") "w80", I18n.T(each[1])))
                , button.OnEvent("Click", ((run, *) => IsObject(script := PrefsListPages._ScriptAt(listView.GetNext())) ? run(script) : "").Bind(each[2]))
            buttons.Push(more := PrefsForm.Add("Button", "x+8 yp w80", I18n.T("Prefs.More")))
            PrefsForm.MenuButton(more, () => IsObject(script := PrefsListPages._ScriptAt(listView.GetNext())) ? PrefsListPages.ScriptActions(script, false) : [], "")
            filterBox := PreferencesWindow.Gui.Add("Edit", "x" (PrefsForm.ContentX + PrefsForm.ContentW - 160) " yp+1 w160 r1 -Multi Hidden")   ; not Add: filtering doesn't change the settings
            page.Controls.Push(filterBox)
            Win.SetCueBanner(filterBox.Hwnd, I18n.T("Prefs.Filter"))
            filterBox.OnEvent("Change", (*) => PrefsListPages._FillScripts(false))
            PrefsListPages._scriptList := listView, PrefsListPages._scriptDetail := detail, PrefsListPages._scriptFilter := filterBox, PrefsListPages._scriptButtons := buttons
            PrefsListPages._scriptTip := InfoTip.Add([detail], detail, "", "")   ; the whole text when it is cut off (_ShowScriptDetail)
            PrefsListPages._FillScripts()
        }
        FolderAndSearch() {
            PrefsForm.Section("Prefs.Section.ScriptFolder")
            folder := PrefsForm.Row("Features.Scripts.Folder", "Prefs.Group.ScriptsFolder", "L", "folder").Box
            Win.SetCueBanner(folder.Hwnd, ScriptProvider.DefaultDir)        ; empty = this folder (#802)
            PrefsForm.TitledCheck("Features.Scripts.Subfolders", "Prefs.ScriptSubfolders.Name", "Prefs.ScriptSubfolders")
            PrefsForm.Section("Prefs.Section.ScriptSearch")
            PrefsForm.Row("Features.Scripts.Keyword", "Prefs.ScriptKeyword", 190)   ; as wide as on the other pages (maintainer 12-28)
        }
        WriteYourOwn() {
            PrefsForm.Section("Prefs.Section.ScriptComments")
            for key in ["Prefs.ScriptTag.Title", "Prefs.ScriptTag.Keyword", "Prefs.ScriptTag.Argument", "Prefs.ScriptTag.Selection", "Prefs.ScriptTag.Mode"
                , "Prefs.ScriptTag.Window", "Prefs.ScriptTag.Silent", "Prefs.ScriptTag.Output", "Prefs.ScriptTag.Filter"] {
                top := PrefsForm._y, step := A_Index > 5 ? 16 : 0           ; what @altrun.mode can be: one step in
                PrefsForm.Add("Text", "x" (PrefsForm.ContentX + step) " w" (200 - step) " r1 0x80", I18n.T(key)).SetFont("s9", "Consolas")
                PrefsForm._y := top + 1, PrefsForm.Desc(key, PrefsForm.ContentX + 205), PrefsForm._y -= 3   ; the smaller text on the same baseline
            }
            PrefsForm._y += 12                                              ; LinkDesc starts 6 higher
            PrefsForm.LinkDesc(I18n.T("Prefs.ScriptDetails", HelpProvider.WikiPage("Scripts") (SubStr(I18n.Lang, 1, 2) = "zh" ? "#脚本里的设置" : "#settings-in-the-script")), PrefsForm.ContentX)
        }
        tab := PrefsForm.Tabs(["Prefs.Section.ScriptList", List], ["Prefs.Script.Tab.Folder", FolderAndSearch], ["Prefs.Script.Tab.Write", WriteYourOwn])
        grayOut := PrefsForm.EnableWith(toggle, page.Controls, after + 1, [tab], () => PrefsListPages._EnableScriptButtons())   ; the tabs can still be looked at while it is off
    }
    static _scriptList := "", _scriptDetail := "", _scriptTip := "", _scriptFilter := "", _scriptButtons := [], _scriptRows := []   ; _scriptRows: each row's script (ScriptProvider.Scripts can be read again while the list is shown)

    static _ScriptAt(row) => (row && row <= PrefsListPages._scriptRows.Length) ? PrefsListPages._scriptRows[row] : ""

    ; Below the list: what the selected script is (the script library's @altrun.description, in Chinese for a Chinese UI), what it
    ; needs and where it connects, its version and a newer one in the script library (ScriptUpdates), then its path; nothing selected: empty
    static ScriptDetail(script) {
        meta := script.HasOwnProp("Meta") ? script.Meta : Map()
        zh := SubStr(I18n.Lang, 1, 2) = "zh"
        get(key) => (zh && meta.Has(key "_zh") && meta[key "_zh"] != "") ? meta[key "_zh"] : meta.Has(key) ? meta[key] : ""
        facts := []
        if ((needs := get("requires")) != "")
            facts.Push(I18n.T("Prefs.ScriptNeeds", needs))
        if meta.Has("network")
            facts.Push((Trim(meta["network"]) = "none") ? I18n.T("Prefs.ScriptNoNetwork") : I18n.T("Prefs.ScriptNetwork", Trim(meta["network"])))
        if (meta.Has("version") && Trim(meta["version"]) != "")
            facts.Push(I18n.T("Prefs.ScriptVersion", Trim(meta["version"])))
        if IsObject(update := ScriptUpdates.PendingFor(script))
            facts.Push(I18n.T(update.Changed ? "Prefs.ScriptChanged" : "Prefs.ScriptUpdate", update.Entry.Version))
        facts.Push(script.Path)
        line := ""
        for fact in facts
            line .= (line = "" ? "" : " · ") fact
        description := get("description")
        return (description != "") ? description "`n" line : line
    }

    ; A text longer than the note's four lines is cut off there and shown whole beside it (InfoTip)
    static _ShowScriptDetail(row) {
        if !IsObject(detail := PrefsListPages._scriptDetail)
            return
        text := IsObject(script := PrefsListPages._ScriptAt(row)) ? PrefsListPages.ScriptDetail(script) : ""
        detail.Text := text
        tip := PrefsListPages._scriptTip, tip.Title := IsObject(script) ? script.Title : ""
        InfoTip.SetText(tip, PrefsForm.TextFits(detail, text) ? "" : text)
        PrefsListPages._EnableScriptButtons(IsObject(script))
    }

    ; Edit, Run and More are about the selected script: gray without one
    static _EnableScriptButtons(on := PrefsListPages._scriptList.GetNext() && PrefsListPages._scriptRows.Length) {
        for button in PrefsListPages._scriptButtons
            button.Enabled := on ? true : false
    }

    ; What can be done with a script: Edit (the default, as double-click: the text editor), Edit with Windows' program for the type when
    ; that is another one (ActionCatalog.OtherEditorFor), Run, Update to a newer library version (an unchanged copy, ScriptUpdates),
    ; Reveal in File Manager, Copy Path. all: false = without those that have a button of their own (More)
    static ScriptActions(script, all := true) {
        actions := []
        if all
            actions.Push({Label: I18n.T("Action.EditFile"), Click: (*) => ScriptProvider.EditScript(script)})
        if IsObject(other := ActionCatalog.OtherEditorFor(script.Path))
            actions.Push({Label: I18n.T("Action.EditWith", StrReplace(other.Name, "&", "&&")), Click: (*) => ActionCatalog.EditFile(script.Path)})
        if all
            actions.Push({Label: I18n.T("Action.Run"), Click: (*) => PrefsListPages._RunScript(script)})
        if (IsObject(update := ScriptUpdates.PendingFor(script)) && !update.Changed)
            actions.Push({Label: I18n.T("ScriptUpdate.Action", update.Entry.Version), Click: (*) => ScriptUpdates.Install([update])})
        if actions.Length
            actions.Push("-")
        actions.Push({Label: I18n.T("Action.Reveal"), Click: (*) => ActionCatalog.Reveal(script.Path)}, {Label: I18n.T("Action.CopyPath"), Click: (*) => ActionCatalog.SetClipboard(script.Path)})
        return actions
    }

    ; One that takes text after its keyword opens the search window with the keyword typed, as from the search box
    static _RunScript(script) => (script.Argument != "" && script.Keyword != "" && script.Mode != "filter") ? SearchWindow.Show(script.Keyword " ") : ScriptProvider.Run(script)

    ; Right-click on a script (also the Menu key / Shift+F10)
    static _ScriptMenu(row, x, y) {
        if !IsObject(script := PrefsListPages._ScriptAt(row))
            return
        PrefsListPages._scriptList.Modify(row, "Select Focus")
        popup := Menu()
        for each in PrefsListPages.ScriptActions(script)
            IsObject(each) ? popup.Add(each.Label, each.Click) : popup.Add()
        popup.Default := I18n.T("Action.EditFile")
        popup.Show(x, y)
    }

    static JoinNames(names) {                                               ; ["Text", "PDF"] -> "Text, PDF"
        text := ""
        for name in names
            text .= (text = "" ? "" : ", ") name
        return text
    }

    ; reload: read the folder again (not when only the filter changed)
    static _FillScripts(reload := true) {
        static modes := Map("window", "Script.Mode.Window", "silent", "Script.Mode.Silent", "output", "Script.Mode.Output", "filter", "Script.Mode.Filter")
        listView := PrefsListPages._scriptList
        if !IsObject(listView)
            return
        if reload
            ScriptProvider.Load()
        filter := ""
        try filter := PrefsListPages._scriptFilter.Value                    ; none (a list of the tests) or of a closed window: no filter
        listView.Opt("-Redraw")
        listView.Delete()
        rows := PrefsListPages._scriptRows := [], inSubfolder := false
        for script in ScriptProvider.Scripts {
            problem := ScriptFilter.Problem(script)                         ; a filter script without a keyword, or of a type that can't give live results
            cells := [script.Title, script.Keyword, script.Argument, PrefsListPages.JoinNames(script.Selection)
                , (problem = "NeedsKeyword") ? I18n.T("Script.Mode.NeedsKeyword") : (problem != "") ? I18n.T("Script.Mode.NotForType", script.Ext) : I18n.T(modes[script.Mode])
                , script.Subfolder, script.FileName]
            inSubfolder := inSubfolder || script.Subfolder != ""
            if !PrefsForm.FilterMatch(filter, cells)
                continue
            listView.Add(, cells*)
            rows.Push(script)
        }
        if !ScriptProvider.Scripts.Length
            listView.Add(, I18n.T("Prefs.NoScripts"))
        listView.ModifyCol(6, inSubfolder ? 70 : 0)
        listView.Opt("+Redraw")
        PrefsForm.FitColumns(listView)
        PrefsListPages._ShowScriptDetail(0)                                     ; the rows were refilled, none is selected: no details of the old one
    }

    ; The Scripts list: rows of filter scripts with a problem (ScriptFilter.Problem) in the red of a broken hotkey
    static _ScriptRowDraw(lParam) {
        static CDDS_PREPAINT := 0x1, CDDS_ITEMPREPAINT := 0x10001, CDRF_NEWFONT := 0x2, CDRF_NOTIFYITEMDRAW := 0x20
        Critical(1000)                                                      ; as in ResultRows.OnCustomDraw
        stage := NumGet(lParam, A_PtrSize * 3, "UInt")
        if (stage = CDDS_PREPAINT)
            return CDRF_NOTIFYITEMDRAW
        row := NumGet(lParam, (A_PtrSize = 8) ? 56 : 36, "UPtr") + 1        ; NMCUSTOMDRAW.dwItemSpec: the 0-based row
        if (stage != CDDS_ITEMPREPAINT || !IsObject(script := PrefsListPages._ScriptAt(row)) || ScriptFilter.Problem(script) = "")
            return 0
        NumPut("UInt", Win.ColorToBgr(SubStr(HotkeyEditor.MissingColor, 2)), lParam, (A_PtrSize = 8) ? 80 : 48)   ; NMLVCUSTOMDRAW.clrText
        return CDRF_NEWFONT
    }

    static BuildHotkeys() {
        PrefsForm.BeginPage("Prefs.Page.Hotkeys", 100, true)                   ; in sections: the lists start at the page's left edge (Caps Lock is on the Keyboard page)
        PrefsForm.Section("Prefs.Section.CustomHotkeys")
        list := PrefsForm.List("Hotkeys", 243                               ; as high as leaves Other hotkeys room for all ten rows
            , [["Prefs.Col.Key", "Key", 150], ["Prefs.Col.Action", "Action", 200], ["Prefs.Col.WinTitle", "WinTitle", 190]]
            , (owner, title, item, original) => HotkeyEditor.Edit(owner, item, original, PreferencesWindow.GetPath(PreferencesWindow.Working, "CustomCommands")
                , PreferencesWindow.AllHotkeys(PreferencesWindow.Working, (path) => PreferencesWindow.BoundValue(path)))   ; its own window: groups with descriptions, a summary line; the commands and hotkeys being edited (one just added can be chosen; a clash shows at once)
            , () => Map("Key", "", "Action", "Search", "SearchText", "", "WinTitle", ""), "", "", true
            , {Label: "Prefs.AddExamples", Keys: (item) => PrefsListPages.HotkeyKeys(item)}, ""
            , {RowColor: (item) => PrefsListPages.HotkeyRowColor(item)})
        PrefsForm.Note("Prefs.HotkeysNote")
        ; Other hotkeys: read-only, the hotkeys set on other pages (as their boxes are now), also those with none: here is where one looks for what
        ; can have a hotkey (#1153). Double-click goes to that page
        PrefsForm.Section("Prefs.OtherHotkeys")
        others := PrefsForm.Add("ListView", "w" PrefsForm.ContentW " h" (PrefsForm.ButtonY - 12 - PrefsForm._y) " -Multi NoSort ReadOnly Grid"
            , [I18n.T("Prefs.Col.Key"), I18n.T("Prefs.Col.UsedFor"), I18n.T("Prefs.Col.Page")])
        PrefsForm.EndWithPageList(others)
        for index, width in [150, 200, 190]
            others.ModifyCol(index, width)
        others.OnEvent("DoubleClick", (ctrl, row) => PrefsListPages.GoToOtherHotkey(row))
        PrefsListPages._others := {View: others, Items: []}
        PrefsListPages.FillOtherHotkeys()
        PrefsForm._current.OnShow := () => (list.Redraw.Call(), PrefsListPages.FillOtherHotkeys())   ; command names and the other pages' hotkeys may have changed meanwhile
    }

    static _others := ""                                                    ; the Hotkeys page's "Other hotkeys" list: {View, Items (PreferencesWindow.OtherHotkeys)}

    ; Lists the hotkeys set on other pages, as Preferences shows them now (changed boxes not applied yet)
    static FillOtherHotkeys() {
        ui := PrefsListPages._others
        ui.Items := PreferencesWindow.OtherHotkeys(PreferencesWindow.Working, (path) => PreferencesWindow.BoundValue(path))
        ui.View.Opt("-Redraw")
        ui.View.Delete()
        for each in ui.Items
            ui.View.Add("", (each.Key != "") ? HotkeyBox.Label(each.Key) : I18n.T("Hotkey.None"), each.Purpose, I18n.T(each.Page))
        ui.View.Opt("+Redraw")
        PrefsForm.FitColumns(ui.View)                                       ; the last column fills the width (with or without a scroll bar)
    }

    ; Double-click in "Other hotkeys": shows the page and tab the hotkey is set on (the focus goes to the page list; a hotkey box would start recording)
    static GoToOtherHotkey(row) {
        if !(IsObject(PrefsListPages._others) && row >= 1 && row <= PrefsListPages._others.Items.Length)
            return
        item := PrefsListPages._others.Items[row]
        PreferencesWindow.ShowSetting(item.Page, item.Path)
        try PreferencesWindow.PageList.Focus()
    }

    ; A hotkey whose custom command was deleted (or whose script isn't there) is red (the color of the edit window's line, as a COLORREF); others normal
    static HotkeyRowColor(item) {
        if !HotkeyEditor.IsMissing(item, PreferencesWindow.GetPath(PreferencesWindow.Working, "CustomCommands"))
            return ""
        return Win.ColorToBgr(SubStr(HotkeyEditor.MissingColor, 2))
    }

    static _WorkingHotkeys() => PreferencesWindow.GetPath(PreferencesWindow.Working, "Hotkeys")
}
