;===============================================================================
; CustomCommandProvider.ahk - the user's custom commands (AutoHotkey v2)
;-------------------------------------------------------------------------------
; ALTRun.json -> CustomCommands, each entry:
;   { "Title": "display name", "Type": "File|Folder|Command|Url",
;     "Target": "path / program / URL", "Arguments": "command-line arguments", "Keyword": "optional keyword", "Icon": "optional icon" }
; Icon (optional, saved only when set): an .ico / .png / .exe etc. file chosen with the button beside the title in the edit dialog, or a site
;   icon it downloaded to Data\Icons (a relative path starts from the Data folder, see WebSearchProvider.UserIcon); without it, the
;   target's own icon (a URL: the browser's)
; Target can start with a built-in variable such as A_Desktop / A_ScriptDir; Target and Arguments can use environment variables such as
; %AppData%, including ALTRun's own (Preferences → Variables, see EnvironmentVariables).
; An exactly matching Keyword comes first; several can be given, separated by commas ("np, ㅜㅔ"), and any of them works.
; Target / Arguments can contain {query}: typing "keyword text" replaces it with the text (encoded in URLs), e.g.
;   { "Title": "Jira", "Type": "Url", "Target": "https://jira.example.com/browse/{query}", "Keyword": "jira" }
;   typing "jira ABC-123" opens .../browse/ABC-123; when the command is found but no text typed yet, Enter completes to "jira "
; {query|default}: "keyword " with nothing after it runs with the default ({query|clipboard}: the text on the clipboard, checked like
;   a selection), {query|} runs with nothing in its place; the same rules as web searches (SearchQuery.PlaceholderDefault)
; {query1} ... {query9}: the words of the text ("tr en zh hello world": {query1} "en", {query2} "zh", the highest written takes the
;   rest, {query3} "hello world"; "a b" in quotes is one word), {query2|zh} a word's default; see SearchQuery.SplitTerm
; {hwnd} / {pid} become the handle / process id of the window in front before ALTRun was shown, when the command runs
;   (e.g. Arguments "C:\Tools\WindowInfo.ahk {hwnd}"; see ActionCatalog.ForWindow)
; Searched: name, keyword, pinyin initials of the name; for File / Folder also the target's file name
; (without extension) or folder name, e.g. Target "D:\Projects\2026 - Annual Report" is found by "annual" too.
; At the same match level, name matches come before file / folder name matches.
;
; Usage:
;   CustomCommandProvider.AddFromPaths(paths)            "Send to" menu: one opens the edit dialog, several are added directly
;   CustomCommandProvider.SendToTarget(path)             what "Send to" adds for a path (a shortcut: its target or the shortcut itself)
;   CustomCommandProvider.Edit(command [, prefill])      opens the edit dialog; command = "" creates a new one
;   CustomCommandProvider.EditDialog(owner, title, item, settings)   the edit dialog with its "Triggers" line and "Set Hotkey..."
;       (Preferences and Edit use it; the hotkeys set there are saved with the command on OK)
;   CustomCommandProvider.HotkeyActions(command) / SetHotkey(command, entry)   the actions panel's "Set Hotkey..." / "Change Hotkey ..."
;   CustomCommandProvider.RunFromHotkey(id)              a custom hotkey with Action "custom:<Id>" (see App._HotkeyAction)
;   F3 / right-click "Edit" in the results calls EditItem(), Ctrl+Del calls DeleteItem()
;===============================================================================

class CustomCommandProvider {
    static Id := "CustomCommands"
    static _lastNeedle := "", _lastMatches := [], _lastList := ""

    static Init() {
    }

    ; All commands are scored first, and results are only made for the top MaxResults (with many commands one letter can
    ; match hundreds, and making a result for each would make typing lag). The learned bonus counts when taking the top ones, so often chosen commands aren't pushed out.
    ; When typing on (the new input starts with the previous one, at least 3 letters) only the previous matches are searched,
    ; as in ApplicationProvider; after commands are added, changed or deleted, all commands are searched again
    static Search(query) {
        needle := StrLower(query.Text)
        commands := AppSettings.CustomCommands
        list := ObjPtr(commands) "|" commands.Length
        candidates := commands
        if (list = CustomCommandProvider._lastList && StrLen(CustomCommandProvider._lastNeedle) >= 3
            && InStr(needle, CustomCommandProvider._lastNeedle) = 1) {
            candidates := Map()
            for index in CustomCommandProvider._lastMatches
                candidates[index] := commands[index]
        }
        scores := Map(), ranks := Map(), matches := [], withQuery := []
        for index, command in candidates {
            if !(command is Map) || !command.Has("Title") || !command.Has("Target")
                continue
            keyword := command.Has("Keyword") ? command["Keyword"] : ""
            exact := (keyword != "") && query.MatchKeyword(SearchQuery.Keywords(keyword), &rest, &typed)
            if (exact && query.HasRest && CustomCommandProvider.TakesQuery(command)) {
                item := CustomCommandProvider._ToItem(command, 150, rest, typed, true)   ; "jira ABC-123": only commands that take arguments; "jira ": the default
                item.Exclusive := true
                withQuery.Push(item)
                continue
            }
            commandType := command.Has("Type") ? command["Type"] : "File"
            score := FuzzyMatcher.BestKey(needle, CustomCommandProvider._KeysFor(command["Title"], keyword))
            targetScore := FuzzyMatcher.BestKey(needle, CustomCommandProvider._TargetKeysFor(commandType, command["Target"]))
            if (targetScore > 0)
                score := Max(score, targetScore - 5)                        ; the name first
            if exact
                score := Max(score, 100)
            if (score <= 0)
                continue
            scores[index] := score + 15                                     ; the user's own commands rank above indexed applications
            ranks[index] := scores[index] + Knowledge.Boost(query.Text, CustomCommandProvider._Uid(command))
            matches.Push(index)
        }
        CustomCommandProvider._lastNeedle := needle, CustomCommandProvider._lastMatches := matches, CustomCommandProvider._lastList := list
        if withQuery.Length {
            CustomCommandProvider._lastNeedle := ""                          ; the arguments differ every time: don't narrow down with the previous matches
            return withQuery
        }
        results := []
        for index in FuzzyMatcher.TopIndexes(ranks, ProviderRegistry.MaxResults)
            results.Push(CustomCommandProvider._ToItem(commands[index], scores[index]))
        return results
    }

    ; While idle after start-up, compute each command's search keys (name / keyword / pinyin / target name) and target path in advance,
    ; so the first input doesn't wait (hundreds of commands take hundreds of milliseconds the first time). WarmBatch at a time, so input can be handled in between
    static WarmBatch := 40
    static Warm(start := 1) {
        commands := AppSettings.CustomCommands
        last := Min(commands.Length, start + CustomCommandProvider.WarmBatch - 1)
        Loop Max(0, last - start + 1) {
            command := commands[start + A_Index - 1]
            if !(command is Map) || !command.Has("Title") || !command.Has("Target")
                continue
            commandType := command.Has("Type") ? command["Type"] : "File"
            CustomCommandProvider._KeysFor(command["Title"], command.Has("Keyword") ? command["Keyword"] : "")
            CustomCommandProvider._TargetKeysFor(commandType, command["Target"])
            if (commandType = "Folder")
                IconCache.FolderIcon(CustomCommandProvider._Resolve(command["Target"]), true)
        }
        if (last < commands.Length)
            SetTimer(() => CustomCommandProvider.Warm(last + 1), -10)
    }

    ; after commands changed, the next search looks at all commands
    static _ResetNarrowing() {
        CustomCommandProvider._lastNeedle := ""
    }

    ; For the icon prefetch after start-up (see ProviderRegistry.IconSpecs)
    static IconItems() {
        items := []
        for command in AppSettings.CustomCommands {
            try {
                item := CustomCommandProvider._ToItem(command, 0)
                items.Push({Icon: item.Icon, Uid: item.Uid})
            }
        }
        return items
    }

    ; "custom:<Id>": the learned ranking and recent items stay with the command when its name or target changes (a command
    ; without an Id yet, added since loading, gets one when saving: until then the Uid of versions before 7)
    static _Uid(command) {
        if (command.Has("Id") && command["Id"] != "")
            return "custom:" command["Id"]
        return Knowledge.LegacyUid("custom", command)
    }

    ; The command with this Id ("custom:<Id>" in a hotkey), "" if it no longer exists
    static FindById(id) => AppSettings.ItemById(AppSettings.CustomCommands, id)

    ; Search keys of the name / each keyword / pinyin initials, cached by "name|keyword" (a changed command gets new keys naturally)
    static _KeysFor(title, keyword) {
        static cache := Map()
        cacheKey := title "|" keyword
        if !cache.Has(cacheKey) {
            keys := [FuzzyMatcher.Key(title), FuzzyMatcher.PinyinKey(title)]
            for each in SearchQuery.Keywords(keyword)
                keys.Push(FuzzyMatcher.Key(each))
            cache[cacheKey] := keys
        }
        return cache[cacheKey]
    }

    ; The target's file name (without extension) or folder name of File / Folder and its pinyin initials, cached by "type|target"
    static _TargetKeysFor(commandType, target) {
        static cache := Map()
        cacheKey := commandType "|" target
        if !cache.Has(cacheKey)
            cache[cacheKey] := CustomCommandProvider._TargetKeys(commandType, target)
        return cache[cacheKey]
    }

    static _TargetKeys(commandType, target) {
        if !(commandType = "Folder" || commandType = "File")
            return []
        SplitPath(RTrim(CustomCommandProvider._Resolve(target), "\/"), &fileName, , , &nameNoExt)
        name := (commandType = "File") ? nameNoExt : fileName
        if (name = "" || InStr(name, ":"))                                  ; a drive root "Q:" isn't a name
            return []
        return [FuzzyMatcher.Key(name), FuzzyMatcher.PinyinKey(name)]
    }

    ; The text for {query} in a URL: encoded; right after "mailto:" an address keeps its @ (mail programs don't all decode %40 there)
    static UrlTerm(target, term) {
        encoded := Url.Encode(term)
        return TextTools.Match(target, "i)^mailto:\{query[1-9]?[|}]") ? StrReplace(encoded, "%40", "@") : encoded
    }

    ; Target / Arguments contain {query} / {query|...} / {queryN}
    static TakesQuery(command) {
        text := CustomCommandProvider._PlaceholderText(command)
        return SearchQuery.HasPlaceholder(text) || SearchQuery.HasNumbered(text)
    }

    ; true when the command runs with nothing typed: Target / Arguments have {query|...}, its default put into value (the target's
    ; first), or only {queryN} that all have a default (value "")
    static QueryDefault(command, &value := "") {
        if (SearchQuery.PlaceholderDefault(command["Target"], &value)
            || (command.Has("Arguments") && SearchQuery.PlaceholderDefault(command["Arguments"], &value)))
            return true
        value := "", text := CustomCommandProvider._PlaceholderText(command)
        return SearchQuery.HasNumbered(text) && !SearchQuery.HasPlaceholder(text) && !TextTools.Match(text, "i)\{query[1-9]\}")
    }

    static _PlaceholderText(command) => command["Target"] " " (command.Has("Arguments") ? command["Arguments"] : "")

    ; term: the typed argument, replacing {query} (encoded in URLs); its words replace {query1} ... A {query} command without an
    ; argument: with a keyword Enter completes "keyword " (useDefault: "keyword " typed, or a hotkey with nothing selected: the
    ; {query|default} instead), without a keyword the default, or empty when there is none. Too few words for the {queryN} without a
    ; default: Enter completes "keyword words " to type the next one
    ; keyword: the keyword that was typed (completion keeps it when there are several), the first if none
    static _ToItem(command, score, term := "", keyword := "", useDefault := false) {
        target := command["Target"]
        commandType := command.Has("Type") ? command["Type"] : "File"
        arguments := command.Has("Arguments") ? command["Arguments"] : ""
        if (commandType != "Url")                                           ; %variables% as in the target (#829), before {query}: typed text isn't expanded
            arguments := Path.ExpandEnv(arguments)
        if (keyword = "") {
            keywords := SearchQuery.Keywords(command.Has("Keyword") ? command["Keyword"] : "")
            keyword := keywords.Length ? keywords[1] : ""
        }
        title := command["Title"], extra := {}, notRunnable := "", waitFor := keyword
        if CustomCommandProvider.TakesQuery(command) {
            if (term = "" && (useDefault || keyword = "") && CustomCommandProvider.QueryDefault(command, &defaultText)) {
                extra := {AutoComplete: (keyword != "") ? keyword " " : ""}
                if SearchQuery.IsClipboardDefault(defaultText) {
                    term := CustomCommandProvider._ClipboardTerm(command, &problem)
                    if (term != "")
                        title .= ": " WebSearchProvider.Preview(term)
                    else
                        notRunnable := (problem != "") ? problem : I18n.T("Web.ClipboardEmpty"), extra.Valid := false
                } else if (defaultText != "")
                    title .= ": " (term := defaultText)
            } else if (term = "" && keyword != "")
                extra := {Valid: false, AutoComplete: keyword " "}
            else if (term != "")
                title .= ": " term, extra := {AutoComplete: keyword " " term}
            parts := SearchQuery.SplitTerm(term, SearchQuery.NumberedCount(target " " arguments))   ; the highest {queryN} of both takes the rest
            encode := (commandType = "Url") ? CustomCommandProvider.UrlTerm.Bind(CustomCommandProvider, target) : ""
            target := SearchQuery.FillAll(target, term, parts, encode, &missingInTarget)
            arguments := SearchQuery.FillAll(arguments, term, parts, "", &missingInArguments)
            if ((missingInTarget || missingInArguments) && term != "" && notRunnable = "") {   ; nothing typed: as for {query} above
                waitFor := Trim(keyword " " term)
                extra := {Valid: false, AutoComplete: (keyword != "") ? waitFor " " : ""}
            }
        }
        switch commandType, false {
            case "Folder": kind := "folder"
            case "Url"   : kind := "url"
            default      : kind := "file"
        }
        if ((icon := WebSearchProvider.UserIcon(command.Has("Icon") ? command["Icon"] : "")) = "")
            icon := CustomCommandProvider._TypeIcon(commandType, target)
        displayTarget := (kind = "url") ? target : CustomCommandProvider._Resolve(target)
        subtitle := Trim(displayTarget " " arguments)
        if (notRunnable != "")                                              ; {query|clipboard}: why the clipboard can't be used now
            subtitle := notRunnable
        else if (extra.HasOwnProp("Valid") && !extra.Valid)                 ; waiting for an argument: say what to type next
            subtitle := I18n.T("Search.TypeAfter", waitFor) " · " subtitle
        item := ResultItem(title, subtitle, {
            Kind: kind, Arg: target, Arguments: arguments, Icon: icon, Score: score, Source: command,
            Uid: CustomCommandProvider._Uid(command), WindowArgs: ActionCatalog.UsesWindow(target, arguments)
        })
        for name, value in extra.OwnProps()
            item.%name% := value
        return item
    }

    ; {query|clipboard}: the text on the clipboard as web searches read it (one line, at most WebSearchProvider.MaxTermChars). Not
    ; seen before it runs, so outside URLs it passes the selection's checks (SelectionActions.ArgumentProblem): "" and problem set
    ; (the refusal text) when it can't go into the command line, or "" and problem "" when the clipboard has no text
    static _ClipboardTerm(command, &problem) {
        problem := ""
        if ((text := WebSearchProvider.ClipboardText()) = "")
            return ""
        if ((command.Has("Type") ? command["Type"] : "File") = "Url")
            return text
        info := {Kind: "text", Types: [], Term: text, Quoted: SelectionActions.Quote(text)}
        if IsObject(refused := SelectionActions.ArgumentProblem(info, command)) {
            problem := refused.HasOwnProp("Dash") ? I18n.T("Cmd.Clipboard.Refused.Dash", refused.Chars)
                : (refused.Shell = "") ? I18n.T("Cmd.Clipboard.Refused", refused.Chars) : I18n.T("Cmd.Clipboard.Refused.Shell", refused.Chars, refused.Shell)
            return ""
        }
        if (SelectionActions.PowerShellMode(command) = "quoted")
            text := TextTools.Replace(text, "['‘’‚‛]", "$0$0")                  ; inside PowerShell's single quotes: a quote doubled is one quote
        return text
    }

    ; The icon a command shows without an Icon of its own: its target's (a URL: the browser's)
    static _TypeIcon(commandType, target) {
        switch commandType, false {
            case "Folder": return CustomCommandProvider._FolderIcon(CustomCommandProvider._Resolve(target))
            case "Url"   : return TextTools.Match(target, "i)^ms-settings:") ? "res:imageres.dll,-114" : "url:"   ; system settings links use the gear icon
            default      : return CustomCommandProvider._Resolve(target)
        }
    }

    ; The icon a command shows in the results, for the icon button of the edit dialog (command: the fields as edited): its Icon,
    ; else its target's ({query} left empty, nothing read from the clipboard)
    static IconOf(command) {
        if ((icon := WebSearchProvider.UserIcon(command.Has("Icon") ? command["Icon"] : "")) != "")
            return icon
        target := Trim(command.Has("Target") ? command["Target"] : "")
        if (target = "")
            return ""
        return CustomCommandProvider._TypeIcon(command.Has("Type") ? command["Type"] : "File", SearchQuery.FillAll(target, "", []))
    }

    ; "Download Site Icon" of the icon button: the command's address when it is a web page (http / https), else "". An address written
    ; without the scheme ("www.google.com", which import also takes as a web address, see ImportType) is fetched over https
    static IconSite(command) {
        target := Trim(command.Has("Target") ? command["Target"] : "")
        if ((command.Has("Type") ? command["Type"] : "File") != "Url")
            return ""
        if TextTools.Match(target, "i)^www\.[^/?#{}]")
            target := "https://" target
        return TextTools.Match(target, "i)^https?://[^/?#{}]") ? target : ""
    }

    ; folders on network locations use the generic folder icon directly (no network access, and a dot in the name doesn't make it a file)
    static _FolderIcon(folder) {
        return IconCache.FolderIcon(folder)
    }

    ; Path.Resolve needs the disk and PATH for targets given only as a program name ("cmd.exe"): cache the result
    static _Resolve(target) {
        static cache := Map()
        if !cache.Has(target)
            cache[target] := Path.Resolve(target)
        return cache[target]
    }

    static EditorFields() {
        types := [["File", I18n.T("Prefs.Type.File")], ["Folder", I18n.T("Prefs.Type.Folder")]
                , ["Command", I18n.T("Prefs.Type.Command")], ["Url", I18n.T("Prefs.Type.Url")]]
        hint := (name) => I18n.T("Cmd.Field." name)                        ; the gray description below each field
        target := ItemEditor.Field("Target", "Prefs.Col.Target", "file", true, "", hint("Target"))
        target.FolderWhen := ["Type", "Folder"]                             ; with the type set to "Folder", the browse button chooses a folder
        target.Collapse := (path) => EnvironmentVariables.Collapse(path, CustomCommandProvider.PathVariables())   ; a chosen path with the user's variables
        title := ItemEditor.Field("Title", "Prefs.Col.Title", "text", true, "", hint("Title"))
        title.Icon := {Key: "Icon", Preview: (edited) => CustomCommandProvider.IconOf(edited)   ; the icon button beside the title (no row of its own: the dialog is at its height limit)
            , Site: (edited) => CustomCommandProvider.IconSite(edited)
            , Download: (address, g, button := "") => WebSearchProvider.DownloadWithUi(address, "", g, button)}  ; named after the site (Icons\github.com.png): commands of one site share it
        return [title
              , ItemEditor.Field("Type", "Prefs.Col.Type", "choice", false, types, hint("Type"))
              , target
              , ItemEditor.Field("Arguments", "Prefs.Col.Arguments", "text", false, "", hint("Arguments"))
              , ItemEditor.Field("Keyword", "Prefs.Col.Keyword", "text", false, "", hint("Keyword"))
              , CustomCommandProvider._SelectionField(hint("Selection"))]
    }

    ; "Content types" (ContentTypes): the content types the command comes first for (Ctrl+Alt+\), picked from a menu; saved only when set
    static _SelectionField(hintText) {
        field := ItemEditor.Field("ContentTypes", "Prefs.Col.Selection", "tags", false, () => SelectionActions.TypeNamesForEditor(), hintText)
        field.ButtonLabel := I18n.T("Cmd.Field.Selection.Button")
        field.OmitEmpty := true
        field.Check := (value, *) => SelectionActions.UnknownTypesWarning(value)
        return field
    }

    ; Checks whether a command's target still exists (renamed folders and moved files break commands); returns:
    ;   "OK"          exists
    ;   "Missing"     not found
    ;   "Unavailable" its drive or network location can't be reached now (e.g. a network drive not connected), so it can't be told
    ;   "Skipped"     targets that aren't files (URLs, shell: etc.) aren't checked
    ; roots: a Map shared by one check run that remembers whether each drive / network share is reachable, so a disconnected network drive is waited for once
    static CheckTarget(command, roots := "") {
        commandType := command.Has("Type") ? command["Type"] : "File"
        if (commandType = "Url")
            return "Skipped"
        raw := Trim(command.Has("Target") ? command["Target"] : "", "`" `t")
        if (raw = "")
            return "Missing"
        if (SearchQuery.HasPlaceholder(raw) || SearchQuery.HasNumbered(raw) || ActionCatalog.UsesWindow(raw))   ; the path contains an argument, known only once typed or run
            return "Skipped"
        target := Path.Resolve(raw)
        if TextTools.Match(target, "i)^([a-z][a-z0-9+.-]+:|::\{)")               ; shell:, ms-settings:, http: etc. (not "C:")
            return "Skipped"
        if !InStr(target, "\")                                              ; a bare file name not in PATH
            return CustomCommandProvider._InAppPaths(target) ? "OK" : "Missing"
        SplitPath(target, , , , , &drive)
        if (drive != "") {
            if !IsObject(roots)
                roots := Map()
            if !roots.Has(drive)
                roots[drive] := DirExist(drive "\") != ""
            if !roots[drive]
                return "Unavailable"
        }
        found := (commandType = "Folder") ? DirExist(target) : FileExist(target)
        return (found != "") ? "OK" : "Missing"
    }

    ; Placeholders in the target / arguments that won't work (a read-only check: the Commands page's Status column and the edit
    ; dialog's question on OK), in this order:
    ;   {Kind: "Selection"}        {selection} is written: a command gets the selected text through {query}
    ;   {Kind: "Query"}            {query} gets no text: no keyword, no content type and no hotkey runs the command ({query|...} has a default)
    ;   {Kind: "Unknown", Name}    any other {word}, which stays as written; only {query} ({query|...}) {query1}-{query9} {hwnd} {pid} are
    ;                              replaced (any case).
    ;                              GUIDs ("shell:::{20D04FE0-...}") have hyphens, so they aren't taken for placeholders
    ; hotkeys: the custom hotkeys (the ones with Action "custom:<the command's Id>" count). Returns [] when all is well
    static PlaceholderProblems(command, hotkeys) {
        problems := [], unknown := [], seen := Map(), selection := false
        seen.CaseSense := false
        text := (command.Has("Target") ? command["Target"] : "") " " (command.Has("Arguments") ? command["Arguments"] : "")
        pos := 1
        while (pos := TextTools.Match(text, "\{([A-Za-z_]\w*)\}", &m, pos)) {
            pos += m.Len
            name := m[1]
            if seen.Has(name)
                continue
            seen[name] := true
            if (name = "selection")
                selection := true
            else if !(name = "query" || name = "hwnd" || name = "pid" || TextTools.Match(name, "i)^query[1-9]$"))
                unknown.Push({Kind: "Unknown", Name: m[0]})
        }
        if selection
            problems.Push({Kind: "Selection"})
        if (CustomCommandProvider.TakesQuery(command) && !CustomCommandProvider.QueryDefault(command) && !CustomCommandProvider._CanTakeQuery(command, hotkeys))
            problems.Push({Kind: "Query"})
        for each in unknown
            problems.Push(each)
        return problems
    }

    ; A keyword ("ping 10.0.0.1"), content types (the selection panel) or a hotkey (the selection) fills in {query}
    static _CanTakeQuery(command, hotkeys) {
        if (SearchQuery.Keywords(command.Has("Keyword") ? command["Keyword"] : "").Length || ContentTypes.CommandTypes(command).Length)
            return true
        for entry in CustomCommandProvider.HotkeysFor(command, hotkeys)
            if (entry.Has("Key") && LTrim(entry["Key"], "~") != "")
                return true
        return false
    }

    ; The edit dialog's question on OK: each problem of PlaceholderProblems explained ("" = none); the unknown ones together
    static PlaceholderWarning(command, hotkeys) {
        lines := [], unknown := ""
        for each in CustomCommandProvider.PlaceholderProblems(command, hotkeys) {
            if (each.Kind = "Unknown")
                unknown .= (unknown = "" ? "" : ", ") each.Name
            else
                lines.Push(I18n.T((each.Kind = "Selection") ? "Cmd.Placeholder.Selection" : "Cmd.Placeholder.Query"))   ; keys written out (I18nUnused)
        }
        if (unknown != "")
            lines.Push(I18n.T("Cmd.Placeholder.Unknown", unknown))
        text := ""
        for line in lines
            text .= (text = "" ? "" : "`n`n") line
        return text
    }

    ; The Status column's short text for the first problem of PlaceholderProblems ("" = none)
    static PlaceholderStatus(command, hotkeys) {
        problems := CustomCommandProvider.PlaceholderProblems(command, hotkeys)
        if !problems.Length
            return ""
        switch problems[1].Kind {
            case "Selection": return I18n.T("Prefs.Status.UseQuery")
            case "Query"    : return I18n.T("Prefs.Status.QueryEmpty")
            default         : return I18n.T("Prefs.Status.Unknown", problems[1].Name)
        }
    }

    ; programs registered under "App Paths" (winword, chrome...), which Run can open directly too
    static _InAppPaths(name) => Path.AppPath(name) != ""

    static NewCommand() {
        return Map("Title", "", "Type", "File", "Target", "", "Arguments", "", "Keyword", "")   ; the Id is given when the edit dialog opens (EditDialog) or when saving (AppSettings.EnsureIds)
    }

    ;---------------------------------------------------------------------------
    ; Import / export (Preferences → Custom Commands → More, #691): table columns Name | Type | Target | Arguments (optional) | Keyword (optional) | Icon (optional)
    ;---------------------------------------------------------------------------
    ; Pure function: merges rows (the result of DelimitedText.Parse) into commands (in place). A row with the name of a command
    ; (case-insensitive) updates its type, target, arguments and keyword, and its icon when the row has one; its Id stays, so the hotkeys and content types that run it
    ; keep working. Other rows are appended (they get an Id when saved). A header first row is skipped; rows without a target are skipped.
    ; Without a name: the target's file / folder name. Type: File / Folder / Command / Url or its name in any interface language;
    ; blank or unknown: Url for an address (https://, www.), else File. Returns {Added, Updated, Skipped}
    static ImportRows(rows, commands) {
        result := {Added: 0, Updated: 0, Skipped: 0}
        for index, row in rows {
            if (index = 1 && CustomCommandProvider.IsHeaderRow(row))
                continue
            cell := DelimitedText.Cells(row, 6)
            name := cell[1], target := cell[3]
            if (target = "") {
                result.Skipped++
                continue
            }
            kind := CustomCommandProvider.ImportType(cell[2], target)
            if (name = "") {
                SplitPath(RTrim(target, "\/"), &fileName, , , &bareName)
                name := (kind = "Url" || bareName = "") ? SubStr(target, 1, 40) : (kind = "Folder" ? fileName : bareName)
            }
            fields := Map("Title", name, "Type", kind, "Target", target, "Arguments", cell[4], "Keyword", cell[5])
            if (cell[6] != "")                                              ; no icon in the row: an icon the command has stays
                fields["Icon"] := cell[6]
            existing := ""
            for command in commands
                if (command is Map && command.Has("Title") && Trim(command["Title"]) = name) {
                    existing := command
                    break
                }
            if IsObject(existing) {
                for key, value in fields
                    existing[key] := value
                result.Updated++
            } else {
                commands.Push(fields)
                result.Added++
            }
        }
        return result
    }

    static ImportType(text, target) {
        static Names := Map("file", "File", "program", "File", "file / program", "File", "文件 / 程序", "File", "檔案 / 程式", "File", "ファイル / プログラム", "File"
            , "文件", "File", "程序", "File", "檔案", "File", "程式", "File", "ファイル", "File", "プログラム", "File"
            , "folder", "Folder", "文件夹", "Folder", "資料夾", "Folder", "フォルダー", "Folder"
            , "command", "Command", "command line", "Command", "命令行", "Command", "指令列", "Command", "コマンドライン", "Command"
            , "url", "Url", "link", "Url", "web address / link", "Url", "网址 / 链接", "Url", "網址 / 連結", "Url", "web アドレス / リンク", "Url"
            , "网址", "Url", "網址", "Url", "链接", "Url", "連結", "Url", "リンク", "Url")
        key := StrLower(Trim(text))
        if Names.Has(key)
            return Names[key]
        return TextTools.Match(target, "i)^([a-z][a-z0-9+.-]*://|www\.)") ? "Url" : "File"
    }

    ; The exported table: the header (column names in the current interface language), then the commands; Type as saved
    ; (File / Folder / Command / Url), so the file imports the same in any language
    static ExportRows(commands) {
        rows := [[I18n.T("Prefs.Col.Title"), I18n.T("Prefs.Col.Type"), I18n.T("Prefs.Col.Target"), I18n.T("Prefs.Col.Arguments"), I18n.T("Prefs.Col.Keyword"), I18n.T("Prefs.Col.Icon")]]
        field := (command, key, fallback := "") => command.Has(key) ? command[key] : fallback
        for command in commands
            if (command is Map)
                rows.Push([field(command, "Title"), field(command, "Type", "File"), field(command, "Target"), field(command, "Arguments"), field(command, "Keyword"), field(command, "Icon")])
        return rows
    }

    ; a first column "Name" and a third column "Target" (in any interface language) make it a header
    static IsHeaderRow(row) => DelimitedText.IsHeader(row, Map(1, "|name|title|名称|名稱|名前|标题|標題|" StrLower(I18n.T("Prefs.Col.Title")) "|"
        , 3, "|target|path|目标|目標|対象|路径|路徑|パス|" StrLower(I18n.T("Prefs.Col.Target")) "|"))

    ; command: an entry of AppSettings.CustomCommands (changed in place), or "" for a new one (prefill = the prefilled fields).
    ; Hotkeys set in the dialog are saved with it; when they changed, ALTRun restarts so they work (only the command changed: no restart)
    static Edit(command := "", prefill := "") {
        isNew := !IsObject(command)
        base := isNew ? CustomCommandProvider.NewCommand() : ItemEditor.WithDefaults(command, CustomCommandProvider.NewCommand())
        if IsObject(prefill)
            for key, value in prefill
                base[key] := value
        if !(AppSettings.Data.Has("Hotkeys") && AppSettings.Hotkeys is Array)
            AppSettings.Data["Hotkeys"] := []
        result := CustomCommandProvider.EditDialog(ItemEditor.Owner(), I18n.T("Prefs.Page.Commands"), base
            , {Commands: AppSettings.CustomCommands, Hotkeys: AppSettings.Hotkeys, Value: (path) => PreferencesWindow.GetPath(AppSettings.Data, path)})
        if !IsObject(result)
            return false
        if isNew
            AppSettings.CustomCommands.Push(result.Command)
        else
            for key, value in result.Command
                command[key] := value
        CustomCommandProvider._ResetNarrowing()
        if !AppSettings.Save()
            return false
        if result.HotkeysChanged                                            ; hotkeys are registered at start-up (as after Apply in Preferences)
            App.Restart("-Reloaded")
        return true
    }

    ; The edit dialog with a read-only "Triggers" line (keyword, content types, hotkeys) and "Set Hotkey...": with no hotkey it opens the
    ; hotkey edit window for a new one, otherwise a menu (edit / delete each, add another). The command gets its Id when the dialog opens,
    ; so a new one can have a hotkey before it is saved; the hotkeys are changed in a draft, written to settings.Hotkeys only on OK.
    ; settings: {Commands, Hotkeys, Value(path)}: the commands and hotkeys being edited (Preferences: Working; otherwise AppSettings),
    ; Value reads the other hotkey settings for the clash check.
    ; Returns {Command: the edited Map, HotkeysChanged}, "" when cancelled
    static EditDialog(owner, title, item, settings) {
        item := item.Clone()
        if !(item.Has("Id") && AppSettings.IsId(item["Id"])) {
            taken := Map()
            for each in settings.Commands
                if (each is Map && each.Has("Id"))
                    taken[each["Id"] ""] := true
            item["Id"] := AppSettings.NewId(taken)
        }
        id := item["Id"], action := "custom:" id
        draft := []                                                         ; {Entry: the hotkey as edited, Original: its Map in settings.Hotkeys ("" = new)}
        for entry in CustomCommandProvider.HotkeysFor(item, settings.Hotkeys)
            draft.Push({Entry: entry.Clone(), Original: entry})

        fields := CustomCommandProvider.EditorFields()
        fields[3].Check := (value, edited) => CustomCommandProvider.PlaceholderWarning(edited, Entries())   ; Target: placeholders that won't work, with the hotkeys as edited
        triggers := ItemEditor.Field("Triggers", "Prefs.Col.Triggers", "info", false, "", I18n.T("Cmd.Field.Triggers"))
        triggers.Text := (edited) => CustomCommandProvider.TriggerText(edited, Entries())
        triggers.Button := {Label: I18n.T("Cmd.SetHotkey"), OnClick: SetHotkey}
        fields.Push(triggers)
        edited := ItemEditor.Edit(owner, title, fields, item)
        if !IsObject(edited)
            return ""
        return {Command: edited, HotkeysChanged: CustomCommandProvider.MergeHotkeys(settings.Hotkeys, action, draft)}

        Entries() {
            list := []
            for each in draft
                list.Push(each.Entry)
            return list
        }
        SetHotkey(edited, g, button, refresh) {
            if !draft.Length
                return EditHotkey(edited, g, 0)
            m := Menu()                                                     ; an item runs after the menu closes: it updates the line itself
            for index, each in draft
                m.Add(I18n.T("Cmd.Hotkey.Edit", HotkeyBox.Label(LTrim(each.Entry["Key"], "~"))), ((index, *) => (EditHotkey(edited, g, index), refresh())).Bind(index))
            m.Add(I18n.T("Cmd.Hotkey.Add"), (*) => (EditHotkey(edited, g, 0), refresh()))
            m.Add()
            for index, each in draft
                m.Add(I18n.T("Cmd.Hotkey.Delete", HotkeyBox.Label(LTrim(each.Entry["Key"], "~"))), ((index, *) => (draft.RemoveAt(index), refresh())).Bind(index))
            ControlGetPos(&x, &y, , &h, button), WinGetClientPos(&left, &top, , , g)   ; pixels, whatever the scaling
            CoordMode("Menu", "Screen")
            m.Show(left + x, top + y + h)                                   ; below the button
        }
        EditHotkey(edited, g, index) {                                      ; index 0 = a new hotkey
            entry := index ? draft[index].Entry : Map("Key", "", "Action", action, "SearchText", "", "WinTitle", "")
            commands := [edited]                                            ; the command as the dialog shows it now (its name in the hotkey window)
            for each in settings.Commands
                if !(each is Map && each.Has("Id") && each["Id"] == id)
                    commands.Push(each)
            hotkeys := []                                                   ; the others as they will be: this command's from the draft
            for each in settings.Hotkeys
                if !(each is Map && each.Has("Action") && each["Action"] == action)
                    hotkeys.Push(each)
            for each in draft
                hotkeys.Push(each.Entry)
            inUse := PreferencesWindow.AllHotkeys(Map("CustomCommands", commands, "Hotkeys", hotkeys), settings.Value)
            result := HotkeyEditor.Edit(g, entry, index ? entry : "", commands, inUse, true)
            if !IsObject(result)
                return
            if index
                draft[index].Entry := result
            else
                draft.Push({Entry: result, Original: ""})
        }
    }

    ; The actions panel's hotkey items of a command -> [{Title, Entry}]: "Set Hotkey..." (Entry "") without one, otherwise
    ; "Change Hotkey Ctrl+Alt+N..." for each (another one is added in the edit window, F3)
    static HotkeyActions(command, hotkeys := "") {
        actions := []
        for entry in CustomCommandProvider.HotkeysFor(command, (hotkeys is Array) ? hotkeys : CustomCommandProvider._SavedHotkeys())
            if (entry.Has("Key") && LTrim(entry["Key"], "~") != "")
                actions.Push({Title: I18n.T("Action.ChangeHotkey", HotkeyBox.Label(LTrim(entry["Key"], "~"))), Entry: entry})
        if !actions.Length
            actions.Push({Title: I18n.T("Action.SetHotkey"), Entry: ""})
        return actions
    }

    static _SavedHotkeys() => (AppSettings.Data.Has("Hotkeys") && AppSettings.Hotkeys is Array) ? AppSettings.Hotkeys : []

    ; The hotkey window for a saved command (entry: one of its hotkeys, "" = a new one); on OK saved, and ALTRun restarts when it
    ; changed, so the hotkey works (as Edit does)
    static SetHotkey(command, entry := "") {
        if !(AppSettings.Data.Has("Hotkeys") && AppSettings.Hotkeys is Array)
            AppSettings.Data["Hotkeys"] := []
        if !(command.Has("Id") && AppSettings.IsId(command["Id"]))       ; saved commands have one (EnsureIds at loading)
            AppSettings.EnsureIds(AppSettings.Data)
        action := "custom:" command["Id"]
        item := IsObject(entry) ? entry : Map("Key", "", "Action", action, "SearchText", "", "WinTitle", "")
        result := HotkeyEditor.Edit(ItemEditor.Owner(), item, entry, AppSettings.CustomCommands, "", true)
        if !IsObject(result)
            return false
        draft := []                                                         ; the command's hotkeys with this one changed or added
        for each in CustomCommandProvider.HotkeysFor(command, AppSettings.Hotkeys)
            draft.Push({Entry: (IsObject(entry) && ObjPtr(each) = ObjPtr(entry)) ? result : each.Clone(), Original: each})
        if !IsObject(entry)
            draft.Push({Entry: result, Original: ""})
        changed := CustomCommandProvider.MergeHotkeys(AppSettings.Hotkeys, action, draft)
        if !changed
            return true
        if !AppSettings.Save()
            return false
        App.Restart("-Reloaded")                                            ; hotkeys are registered at start-up
        return true
    }

    ; The "Triggers" line: "Keyword ping · Selection IP · Hotkey Ctrl+Alt+P"; "Only found by name in the search" without any
    static TriggerText(command, hotkeys) {
        parts := []
        keywords := ""
        for each in SearchQuery.Keywords(command.Has("Keyword") ? command["Keyword"] : "")
            keywords .= (keywords = "" ? "" : ", ") each
        if (keywords != "")
            parts.Push(I18n.T("Cmd.Triggers.Keyword", keywords))
        types := ItemEditor.TagsText(command.Has("ContentTypes") ? command["ContentTypes"] : "")
        if (types != "")
            parts.Push(I18n.T("Cmd.Triggers.Selection", types))
        opens := ""                                                         ; the File types whose "Open (Enter)" is this command (being edited in Preferences)
        if (command.Has("Id") && command["Id"] != "")
            for userType in ContentTypes.UserTypes(SelectionActions._EditingTypes())
                if (userType.OpenCommand = command["Id"])
                    opens .= (opens = "" ? "" : ", ") userType.Name
        if (opens != "")
            parts.Push(I18n.T("Cmd.Triggers.Open", opens))
        keys := ""
        for entry in hotkeys
            if (entry is Map && entry.Has("Key") && LTrim(entry["Key"], "~") != "")
                keys .= (keys = "" ? "" : ", ") HotkeyBox.Label(LTrim(entry["Key"], "~"))
        if (keys != "")
            parts.Push(I18n.T("Cmd.Triggers.Hotkey", keys))
        if !parts.Length
            return I18n.T("Cmd.Triggers.None")
        text := ""
        for part in parts
            text .= (text = "" ? "" : " · ") part
        return text
    }

    ; Writes the hotkeys of the edit dialog's draft ({Entry, Original}...) to hotkeys (in place: the list Preferences shows): the ones
    ; edited change in place, the ones deleted go, new ones are added at the end. Returns whether the hotkeys running action changed
    static MergeHotkeys(hotkeys, action, draft) {
        before := "", after := "", kept := Map()
        for each in draft
            if IsObject(each.Original)
                kept[ObjPtr(each.Original)] := true
        index := hotkeys.Length
        while (index >= 1) {
            entry := hotkeys[index]
            if (entry is Map && entry.Has("Action") && entry["Action"] == action) {
                before := JSON.Stringify(entry) "|" before
                if !kept.Has(ObjPtr(entry))
                    hotkeys.RemoveAt(index)
            }
            index--
        }
        for each in draft {
            if IsObject(each.Original) {
                each.Original.Clear()
                for key, value in each.Entry
                    each.Original[key] := value
            } else
                hotkeys.Push(each.Entry)
        }
        for entry in hotkeys
            if (entry is Map && entry.Has("Action") && entry["Action"] == action)
                after .= JSON.Stringify(entry) "|"
        return before != after
    }

    ; A custom hotkey whose Action is "custom:<Id>". A command that takes something (it has {query}, or content types) gets the
    ; selection as from the selection panel (SelectionActions._CommandAction): {query} becomes the selected text or path; a File /
    ; Command without {query} gets it as its last argument. The panel's checks keep selected text out of a shell; the content types
    ; aren't checked (the hotkey was set for this command on purpose). Nothing selected: a {query|default} command runs with the default
    ; ({query|clipboard}: the clipboard, checked as a selection), a {query} command with a keyword opens the search window with
    ; "keyword " to type the rest, one without a keyword says so, one with only content types runs as it is.
    ; Any other command runs directly, without copying the selection (the clipboard isn't touched).
    ; capture: replaces SelectionActions.Capture in the tests
    static RunFromHotkey(id, capture := "") {
        command := CustomCommandProvider.FindById(id)
        if !IsObject(command) {
            Logger.Warn("CustomCommandProvider: the hotkey's command custom:" id " no longer exists")
            return App.Notify(I18n.T("Hotkey.CommandMissing"), 3000)
        }
        takesQuery := CustomCommandProvider.TakesQuery(command), item := ""
        if (takesQuery || ContentTypes.CommandTypes(command).Length) {
            selection := IsObject(capture) ? capture.Call() : SelectionActions.Capture()
            if IsObject(selection) {
                info := ContentTypes.Classify(selection)
                item := SelectionActions._CommandAction(command, info)
                if !IsObject(item)
                    return App.Notify(I18n.T(CustomCommandProvider._ToItem(command, 0, info.Term).Valid ? "Hotkey.SelectionRefused" : "Hotkey.SelectionFewWords", command["Title"]), 3000)
            } else if (takesQuery && CustomCommandProvider.QueryDefault(command)) {
                item := CustomCommandProvider._ToItem(command, 0, "", "", true)
                if !item.Valid                                              ; {query|clipboard}: no text, or text it can't take
                    return App.Notify(item.Subtitle, 3000)
            } else if takesQuery {
                keywords := SearchQuery.Keywords(command.Has("Keyword") ? command["Keyword"] : "")
                return keywords.Length ? SearchWindow.Show(keywords[1] " ") : App.Notify(I18n.T("Selection.None"), 2000)
            }
        }
        if !IsObject(item)
            item := CustomCommandProvider._ToItem(command, 0)
        Usage.Count(CustomCommandProvider.Id)
        DllCall("AllowSetForegroundWindow", "UInt", 0xFFFFFFFF)            ; ASFW_ANY: the program started may come to the front
        ActionCatalog.RunDefault(item)
    }

    static EditItem(item) {
        return CustomCommandProvider.Edit(item.Source)
    }

    ; Ctrl+Del in the results: the hotkeys that run the command are deleted with it (the question says so) and stop at once
    static DeleteItem(item) {
        for index, command in AppSettings.CustomCommands {
            if (ObjPtr(command) = ObjPtr(item.Source)) {
                AppSettings.CustomCommands.RemoveAt(index)
                for entry in CustomCommandProvider.RemoveHotkeys(command, AppSettings.Hotkeys)
                    App.UnregisterHotkey(entry)
                CustomCommandProvider._ResetNarrowing()
                return AppSettings.Save()
            }
        }
        return false
    }

    static DeletePrompt(item) {
        return CustomCommandProvider.DeleteQuestion(item.Source, AppSettings.Hotkeys) || I18n.T("Search.ConfirmDelete", item.Title)
    }

    ; The custom hotkeys (entries of hotkeys) whose Action runs this command
    static HotkeysFor(command, hotkeys) {
        found := []
        if !(command is Map && command.Has("Id") && command["Id"] != "" && hotkeys is Array)
            return found
        for entry in hotkeys
            if (entry is Map && entry.Has("Action") && entry["Action"] == "custom:" command["Id"])
                found.Push(entry)
        return found
    }

    ; "Delete 'Notepad'? Hotkeys that run it are deleted too: Ctrl+Alt+N", "" when no hotkey runs it (the usual question then)
    static DeleteQuestion(command, hotkeys) {
        keys := ""
        for entry in CustomCommandProvider.HotkeysFor(command, hotkeys)
            keys .= (keys = "" ? "" : ", ") HotkeyBox.Label(entry.Has("Key") ? entry["Key"] : "")
        return (keys = "") ? "" : I18n.T("Custom.ConfirmDeleteHotkeys", command["Title"], keys)
    }

    ; Several commands deleted at once in Preferences (#907): the line naming the hotkeys that run any of them, "" when none
    static DeleteManyNote(commands, hotkeys) {
        keys := ""
        for command in commands
            for entry in CustomCommandProvider.HotkeysFor(command, hotkeys)
                keys .= (keys = "" ? "" : ", ") HotkeyBox.Label(entry.Has("Key") ? entry["Key"] : "")
        return (keys = "") ? "" : I18n.T("Custom.ConfirmDeleteHotkeysMany", keys)
    }

    ; Removes the hotkeys that run this command from hotkeys (in place: the list Preferences shows) and returns them
    static RemoveHotkeys(command, hotkeys) {
        removed := CustomCommandProvider.HotkeysFor(command, hotkeys)
        for entry in removed
            for index, existing in hotkeys
                if (ObjPtr(existing) = ObjPtr(entry)) {
                    hotkeys.RemoveAt(index)
                    break
                }
        return removed
    }

    ; Explorer's "Send to → ALTRun" (all selected paths come in at once):
    ;   one: opens the edit dialog with name / type / target filled in, added only on OK; if the command already exists it opens that for editing
    ;   several: all added directly (a dialog each would be too many), existing ones skipped
    static AddFromPaths(paths) {
        if !paths.Length
            return
        if IsObject(PreferencesWindow.Gui)                                  ; Preferences is open: add to its Commands page, so the next save doesn't overwrite them
            return PreferencesWindow.AddCommands(paths)
        if (paths.Length = 1) {
            existing := CustomCommandProvider.FindByTarget(paths[1])
            if IsObject(existing) {
                App.Notify(I18n.T("Custom.Exists", existing["Title"]), 2500)
                CustomCommandProvider.Edit(existing)
            } else if CustomCommandProvider.Edit("", CustomCommandProvider.FromPath(paths[1])) {
                App.Notify(I18n.T("Custom.Added", AppSettings.CustomCommands[-1]["Title"]), 2500)
            }
            return
        }
        added := 0, skipped := 0
        for target in paths {
            if IsObject(CustomCommandProvider.FindByTarget(target)) {
                skipped += 1
                continue
            }
            AppSettings.CustomCommands.Push(CustomCommandProvider.FromPath(target))
            added += 1
        }
        if added {
            CustomCommandProvider._ResetNarrowing()
            AppSettings.Save()
        }
        App.Notify(I18n.T("Custom.AddedMany", added) (skipped ? " " I18n.T("Custom.SkippedExisting", skipped) : ""), 3000)
    }

    ; What "Send to" adds for a path: a shortcut becomes its target, unless the target alone would start differently (#651):
    ; the shortcut has arguments, a working folder other than the target's own folder, or "Run as administrator"
    static SendToTarget(target) {
        if (SubStr(target, -4) != ".lnk")
            return target
        try FileGetShortcut(target, &linkTarget, &linkDir, &linkArgs)
        catch
            return target
        if (linkTarget = "" || linkArgs != "" || CustomCommandProvider.ShortcutRunsAsAdmin(target))
            return target
        SplitPath(linkTarget, , &targetDir)
        if (linkDir != "" && RTrim(Path.Resolve(linkDir), "\") != RTrim(targetDir, "\"))
            return target
        return linkTarget
    }

    ; "Run as administrator" (Properties → Advanced) isn't returned by FileGetShortcut: it is the RunAsUser bit (0x2000) of the
    ; LinkFlags at byte 0x14 of the .lnk file (MS-SHLLINK)
    static ShortcutRunsAsAdmin(lnk) {
        try {
            handle := FileOpen(lnk, "r")
            handle.Seek(0x14)
            flags := handle.ReadUInt()
            handle.Close()
            return (flags & 0x2000) ? true : false
        }
        return false
    }

    ; File / folder path -> a new command (name = file name without extension, or folder name). The target is written with the
    ; user's variables when one covers it ("%LIBRARY%\Reports 2026"; EnvironmentVariables.Collapse). vars: PathVariables() by default
    static FromPath(target, vars := "") {
        target := RTrim(target, "\/")
        if TextTools.Match(target, "^[A-Za-z]:$")                                ; a whole drive "D:"
            target .= "\"
        isFolder := DirExist(target) != ""
        SplitPath(RTrim(target, "\"), &fileName, , , &nameNoExt)
        title := isFolder ? fileName : nameNoExt
        if (title = "")
            title := target
        target := EnvironmentVariables.Collapse(target, IsObject(vars) ? vars : CustomCommandProvider.PathVariables())
        return Map("Title", title, "Type", isFolder ? "Folder" : "File", "Target", target, "Arguments", "", "Keyword", "")
    }

    ; The user's variables new targets are written with: as edited in Preferences while it is open (saving restarts ALTRun, which
    ; sets them), else those set now (EnvironmentVariables.InEffect). Windows' own variables (%OneDrive%) are never used
    static PathVariables() {
        if !IsObject(PreferencesWindow.Gui)
            return EnvironmentVariables.InEffect()
        vars := []
        for entry in EnvironmentVariables.Resolve(PreferencesWindow.GetPath(PreferencesWindow.Working, "EnvironmentVariables"))
            if (entry.Reason = "")
                vars.Push({Name: entry.Name, Value: entry.Value})
        return vars
    }

    ; Preferences → Custom Commands → More: a command's target written with the user's variables ("Use Variables in Paths",
    ; toVariables true: what it has expanded first, so %OneDrive%\Library\x becomes %LIBRARY%\x) or in full ("Expand Variables in
    ; Paths": %variables% and a leading A_ScriptDir...). "" when it stays the same, and for URLs. A leading *RunAs is kept
    static ConvertedTarget(command, toVariables, vars := "") {
        if !(command is Map) || !command.Has("Target") || (command.Has("Type") && command["Type"] = "Url")
            return ""
        target := Trim(command["Target"] ""), elevated := ""
        if (InStr(target, "*RunAs ") = 1)
            elevated := "*RunAs ", target := SubStr(target, 8)
        full := EnvironmentVariables.Expand(target)
        if !toVariables
            return (full != target) ? elevated full : ""
        collapsed := EnvironmentVariables.Collapse(full, IsObject(vars) ? vars : CustomCommandProvider.PathVariables())
        return (collapsed != target && collapsed != full) ? elevated collapsed : ""
    }

    ; The command whose target is the same file / folder (comparing paths with variables expanded, case-insensitive), "" if none; commands: the list to search (the one being edited in Preferences)
    static FindByTarget(target, commands := AppSettings.CustomCommands) {
        wanted := StrLower(RTrim(Path.Resolve(target), "\/"))
        for command in commands {
            if !(command is Map) || !command.Has("Target")
                continue
            if (command.Has("Type") && command["Type"] = "Url")
                continue
            if (StrLower(RTrim(CustomCommandProvider._Resolve(command["Target"]), "\/")) = wanted)
                return command
        }
        return ""
    }
}
