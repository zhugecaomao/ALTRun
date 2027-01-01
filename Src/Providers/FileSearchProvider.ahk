;===============================================================================
; FileSearchProvider.ahk - File / folder search (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Ways to use it (as in Alfred):
;   1. Default results (InDefaultResults, off by default): type a name, and matching files and folders show
;      below apps and commands (at most DefaultResultsLimit, from MinQueryLength characters); DefaultResultsMatch: Start = only
;      names that start with the text, or have a word that does; Contains = anywhere in the name (e.g. when only your own folders are indexed)
;   2. Files only:      press Space in the empty search box first (SpacePrefix, see SearchWindow), then type report
;                       (with report already typed, move the cursor to the start and press Space),
;                       or  'report  /  open report  /  find report  /  file report
;   3. Folders only:    folder budget (FolderKeywords); "folder budget" also works in file search mode
;   4. One file type:   doc report / pic logo / cad plan ... (TypeFilters: "keyword = ext ext ..."),
;                       like Listary's file type filters; "doc report" also works in file search mode
;   4b. Recent files:   recent report (RecentKeywords): files and folders opened recently in any program (Windows "Recent
;                       items", RecentWindows) and folders left in Total Commander (RecentFileManager, FolderHistory), newest
;                       first, without Everything or the index; "recent " alone lists the newest
;   5. Browse a folder: type a path such as C:\  D:\Projects\rep  \\server\share\  ~\  %OneDrive%\ to list
;                       that folder (the last part filters), folders first; Tab opens the selected folder, Backspace goes up
;                       (like folder browsing in PowerToys Run / Flow Launcher). Hidden and system files are not listed.
;                       From DeepMinChars letters typed, the matches in its subfolders follow (DeepMatches); the system command
;                       "Search Current Folder" starts here with the folder of the file manager in front (SearchWindow.SearchFolderOf)
; Ctrl+F, or "Search in Everything" in a file result's actions panel: what is typed goes to Everything's own window (sorting,
;   filters by size / date...), with a keyword's folder: / ext: scope; Windows Search when Everything isn't found (#566)
; Results are sorted by how well the name matches (exact > start of the name > start of a word > contains), folders
; first on ties, then by modification time. Everything syntax (folder:, ext:, path:...) is passed to Everything as is.
;
; Sources (chosen automatically):
;   - Everything running: queried directly over IPC (Lib\Everything.ahk), the whole disk, no extra files needed
;   - Otherwise: the built-in index (Src\Core\FileIndex.ahk), covering only the ScopeFolders
;
; Settings (ALTRun.json -> Features.FileSearch):
;   Keywords / FolderKeywords / RecentKeywords / RecentWindows / RecentFileManager / TypeFilters / SpacePrefix / QuotePrefix / MaxResults / InDefaultResults / DefaultResultsLimit / DefaultResultsMatch /
;   MinQueryLength / UseEverything / EverythingFilter / EverythingPath /
;   ScopeFolders / ScopeDepth / ScopeExclude / MaxEntries / RefreshMinutes
;===============================================================================

class FileSearchProvider {
    static Id := "FileSearch"

    static Init() {
        FileIndex.Start()
    }

    static Search(query) {
        options := AppSettings.Feature("FileSearch")
        term := "", typed := ""
        if IsObject(browse := FileSearchProvider.BrowsePath(query.Raw))
            return FileSearchProvider.BrowseResults(browse)
        if (options["QuotePrefix"] && query.MatchPrefix("'", &term))
            return FileSearchProvider._KeywordResults(term, options, false, true)
        ; open / find / file / folder: only after a space do just file results show; typing only "folder" still shows commands with folder in their name
        if query.MatchKeyword(options["Keywords"], &term, &typed)
            return FileSearchProvider._KeywordResults(term, options, false, query.HasRest, typed)
        if query.MatchKeyword(options["FolderKeywords"], &term, &typed)
            return FileSearchProvider._KeywordResults(term, options, true, query.HasRest, typed)
        if query.MatchKeyword(options["RecentKeywords"], &term, &typed)
            return FileSearchProvider.RecentResults(term, options, query.HasRest, typed)
        if IsObject(filter := FileSearchProvider.MatchType(query, &term))
            return FileSearchProvider._KeywordResults(term, options, filter, query.HasRest, filter.Keyword)
        results := FileSearchProvider._PrefixHints(query, options)
        if (options["InDefaultResults"] && StrLen(query.Text) >= options["MinQueryLength"] && !Calc.Looks(query.Text))
            results.Push(FileSearchProvider._DefaultResults(query.Text, options)*)
        return results
    }

    ; "fol" / "rec" / "vid": a keyword not typed in full yet gets its hint at the end of the list (Enter / Tab complete "folder " ...)
    static _PrefixHints(query, options) {
        hints := [], keyword := ""
        if query.StartsKeyword(options["Keywords"], &keyword)
            hints.Push(FileSearchProvider._KeywordResults("", options, false, false, keyword)*)
        if query.StartsKeyword(options["FolderKeywords"], &keyword)
            hints.Push(FileSearchProvider._KeywordResults("", options, true, false, keyword)*)
        if query.StartsKeyword(options["RecentKeywords"], &keyword)
            hints.Push(FileSearchProvider.RecentResults("", options, false, keyword)*)
        for filter in FileSearchProvider.TypeFilters()
            if query.StartsKeyword([filter.Keyword], &keyword) {
                hints.Push(FileSearchProvider._KeywordResults("", options, filter, false, keyword)*)
                break
            }
        for hint in hints
            hint.Score := ResultItem.KeywordPrefixHintScore
        return hints
    }

    ; ProviderRegistry.SearchOnly: the search window's file search mode (starting with Space): files only, nothing for empty text; "folder budget" searches folders only, "doc report" documents only
    static SearchOnly(term) {
        term := Trim(term)
        if (term = "")
            return []
        if IsObject(browse := FileSearchProvider.BrowsePath(term))
            return FileSearchProvider.BrowseResults(browse)
        options := AppSettings.Feature("FileSearch")
        query := SearchQuery(term), rest := ""
        if (query.HasRest && query.MatchKeyword(options["FolderKeywords"], &rest) && rest != "")
            return FileSearchProvider._KeywordResults(rest, options, true, true)
        if (query.HasRest && query.MatchKeyword(options["RecentKeywords"], &rest))
            return FileSearchProvider.RecentResults(rest, options, true)
        if (query.HasRest && IsObject(filter := FileSearchProvider.MatchType(query, &rest)) && rest != "")
            return FileSearchProvider._KeywordResults(rest, options, filter, true)
        return FileSearchProvider._KeywordResults(term, options, false, true)
    }

    ; When the input is a folder path returns {Dir: "C:\Projects\", Filter: "rep"}, otherwise ""; {Dir, Filter, Missing: true} when the folder doesn't exist
    ;   C:\ / C:\Projects\rep / \\server\share\ / ~\ (user folder) / %OneDrive%\ (environment variable)
    ;   A path copied from a page or a book has forward slashes instead: they count as backslashes (C:/Projects/rep, ~/)
    ;   "D：、" typed with a Chinese IME (full-width colon, ideographic comma) counts as "D:\" too
    static BrowsePath(text) {
        text := LTrim(StrReplace(text, "/", "\"))                           ; C:/Projects, ~/ ... are C:\Projects, ~\ ... (no file name has a /)
        if TextTools.Match(text, "^[A-Za-z][:：][\\、]")
            text := SubStr(text, 1, 1) ":\" StrReplace(SubStr(text, 4), "、", "\")
        if (text = "~")
            text := EnvGet("UserProfile") "\"
        else if TextTools.Match(text, "^~\\")
            text := EnvGet("UserProfile") SubStr(text, 2)
        else if TextTools.Match(text, "^%[^%\\]+%\\") {
            size := DllCall("ExpandEnvironmentStringsW", "WStr", text, "Ptr", 0, "UInt", 0, "UInt")
            buf := Buffer(size * 2)
            DllCall("ExpandEnvironmentStringsW", "WStr", text, "Ptr", buf, "UInt", size, "UInt")
            text := StrGet(buf)
        }
        if !TextTools.Match(text, "^([A-Za-z]:\\|\\\\[^\\]+\\[^\\]+\\)")
            return ""
        pos := InStr(text, "\", , -1)
        dir := SubStr(text, 1, pos), filter := SubStr(text, pos + 1)
        if !FileSearchProvider.FolderThere(dir)
            return {Dir: dir, Filter: filter, Missing: true}
        return {Dir: dir, Filter: filter}
    }

    ; Whether the folder being browsed is there. A local one is simply asked; a network one (UNC, mapped drive) is asked on a thread
    ; of its own for at most ExplorerTabs.NetworkTimeout ms, and the answer kept for NetworkCacheMs: BrowsePath runs on every key, and
    ; DirExist on an offline server waits for Windows' network timeout (seconds) each time
    static NetworkCacheMs := 10000
    static FolderThere(dir, isNetwork := (d) => ExplorerTabs.IsNetwork(d), ask := (d) => ExplorerTabs.FolderWithin(d, ExplorerTabs.NetworkTimeout)) {
        static answers := Map()
        if !isNetwork(dir)
            return DirExist(dir) != ""
        key := StrLower(dir)
        if (answers.Has(key) && A_TickCount - answers[key].Time < FileSearchProvider.NetworkCacheMs)
            return answers[key].There
        if (answers.Count > 50)
            answers := Map()
        answers[key] := {Time: A_TickCount, There: ask(dir) ? true : false}
        return answers[key].There
    }

    ; The folder's contents (folders first), filtered by the last part; Tab on a folder completes to "path\" to go one level down
    static BrowseResults(browse) {
        if browse.HasOwnProp("Missing")                                     ; e.g. no drive D: show a hint rather than nothing
            return [ResultItem(I18n.T("Files.FolderNotFound"), browse.Dir, {Icon: "folder:", Valid: false, Score: 150, Exclusive: true})]
        entries := FileSearchProvider.ListFolder(browse.Dir)
        needle := StrLower(browse.Filter), scores := Map()
        for index, entry in entries {
            score := (needle = "") ? 100 : FuzzyMatcher.Score(needle, entry.Name) || FileSearchProvider.PinyinScore(needle, entry)
            if (score > 0)
                scores[index] := score + (entry.IsFolder ? 0.5 : 0) - index * 0.00001
        }
        results := []
        for index in FuzzyMatcher.TopIndexes(scores, ProviderRegistry.MaxResults) {
            entry := entries[index]
            results.Push(FileSearchProvider._BrowseItem(entry, browse.Dir, 150 + scores[index] / 1000))
        }
        if (StrLen(Trim(browse.Filter)) >= FileSearchProvider.DeepMinChars && results.Length < ProviderRegistry.MaxResults)
            for found in FileSearchProvider.DeepMatches(browse.Dir, browse.Filter, ProviderRegistry.MaxResults - results.Length) {
                SplitPath(found.Path, &name, &parent)
                results.Push(FileSearchProvider._BrowseItem({Name: name, Path: found.Path, IsFolder: found.IsFolder}, parent, 149 + found.Score / 1000))
            }
        if !results.Length
            results.Push(ResultItem(I18n.T("Files.EmptyFolder"), browse.Dir, {Icon: "folder:", Valid: false, Score: 150, Exclusive: true}))
        return results
    }

    ; A Chinese name matched by pinyin: its initials or full pinyin ("wx" / "weixin" -> 微信, FuzzyMatcher.PinyinKey), 5 below a direct
    ; match of the same tier as in the file index; 0 when the name has no Chinese or doesn't match. The key is made once per entry
    ; (entries are kept while typing), and only for names with Chinese
    static PinyinScore(needle, entry) {
        if !entry.HasOwnProp("PinyinKey")
            entry.PinyinKey := TextTools.Match(entry.Name, "[^\x{00}-\x{ff}]") ? FuzzyMatcher.PinyinKey(entry.Name) : ""
        if !IsObject(entry.PinyinKey)
            return 0
        return (score := FuzzyMatcher.ScoreKey(needle, entry.PinyinKey)) ? Max(score - 5, 1) : 0
    }

    ; A row of a browsed folder; score: its own files and folders 150.x, the matches deeper down 149.x (below all of them)
    static _BrowseItem(entry, dir, score) {
        return ResultItem(entry.Name, dir, {
            Kind: entry.IsFolder ? "folder" : "file", Arg: entry.Path, Icon: entry.IsFolder ? "folder:" : entry.Path,
            Uid: "file:" StrLower(entry.Path), Score: score, Exclusive: true,
            AutoComplete: entry.IsFolder ? entry.Path "\" : ""
        })
    }

    ;---------------------------------------------------------------------------
    ; Matches in the subfolders of a browsed folder (Listary's search in the current folder): with Everything, its index under that
    ; path; without it, the folder's tree read once (DeepList) and kept for DeepCacheMs while typing. Names containing every word typed
    ; (as in the built-in index), or Chinese names matching by pinyin (PinyinScore), the best first; the folder's own entries are left
    ; out (listed above them). Everything finds pinyin only with its own pinyin option, as in file search
    ;---------------------------------------------------------------------------
    static DeepMinChars := 2                                                ; one letter would match nearly everything in a big tree
    static DeepMaxEntries := 20000, DeepBudgetMs := 300, DeepCacheMs := 60000

    static DeepMatches(dir, filter, limit) {
        options := AppSettings.Feature("FileSearch")
        needle := StrLower(Trim(filter))
        if (options["UseEverything"] && Everything.IsRunning()) {
            ; a term with a backslash is matched against the full path in Everything, so the quoted folder keeps it to that tree
            search := '"' dir '" ' FileSearchProvider._EverythingTerm(filter) " " options["EverythingFilter"]
            found := []
            for item in Everything.Query(Trim(search), FileSearchProvider.EverythingFetch, Everything.SORT_DATE_MODIFIED_DESC, FileSearchProvider.EverythingTimeoutMs) {
                SplitPath(item.Path, &name, &parent)
                if (InStr(item.Path, dir) = 1 && !ExplorerTabs.SameFolder(parent, dir))
                    found.Push({Path: item.Path, IsFolder: item.IsFolder, Score: FileSearchProvider.NameScore(needle, name)})
            }
            if (Everything.LastProblem != "")
                Logger.Warn("FileSearch: Everything " Everything.LastProblem)
            return FileSearchProvider._Best(found, limit)
        }
        if ExplorerTabs.IsNetwork(dir)                                      ; reading a tree on a server could hold the window for seconds
            return []
        words := StrSplit(needle, " ", " ")
        found := []
        for entry in FileSearchProvider.DeepList(dir) {
            matched := true
            for word in words
                if !(InStr(entry.Lower, word, true) > 0) {
                    matched := false
                    break
                }
            if matched
                found.Push({Path: entry.Path, IsFolder: entry.IsFolder, Score: FileIndex.ScoreName(needle, entry.Lower) || 50})
            else if (score := FileSearchProvider.PinyinScore(needle, entry))
                found.Push({Path: entry.Path, IsFolder: entry.IsFolder, Score: score})
        }
        return FileSearchProvider._Best(found, limit)
    }

    ; Everything below dir, not dir's own entries: [{Name, Path, Lower (the name in lower case), IsFolder}], breadth first, hidden and system files and
    ; folders (with what is in them) left out like ListFolder; at most DeepMaxEntries, or what DeepBudgetMs allows (a huge tree
    ; doesn't hold the window; logged). Kept for DeepCacheMs, so typing on doesn't read it again
    static DeepList(dir) {
        static cache := Map()
        key := StrLower(dir)
        if (cache.Has(key) && A_TickCount - cache[key].Time < FileSearchProvider.DeepCacheMs)
            return cache[key].Entries
        entries := [], pending := [], started := A_TickCount, cut := ""
        for entry in FileSearchProvider.ListFolder(dir)
            if entry.IsFolder
                pending.Push(entry.Path "\")
        next := 1
        while (next <= pending.Length && cut = "") {
            folder := pending[next++]
            try {
                Loop Files, folder "*", "FD" {
                    if InStr(A_LoopFileAttrib, "H") || InStr(A_LoopFileAttrib, "S")
                        continue
                    isFolder := InStr(A_LoopFileAttrib, "D") ? true : false
                    entries.Push({Name: A_LoopFileName, Path: A_LoopFileFullPath, Lower: StrLower(A_LoopFileName), IsFolder: isFolder})
                    if isFolder
                        pending.Push(A_LoopFileFullPath "\")
                    if (entries.Length >= FileSearchProvider.DeepMaxEntries) {
                        cut := FileSearchProvider.DeepMaxEntries " entries"
                        break
                    }
                }
            }
            if (cut = "" && A_TickCount - started > FileSearchProvider.DeepBudgetMs)
                cut := FileSearchProvider.DeepBudgetMs " ms"
        }
        if (cut != "")
            Logger.Debug("FileSearch: subfolders of " dir " read up to " cut " (" entries.Length " entries, " (pending.Length - next + 1) " folders not read)")
        if (cache.Count > 3)
            cache := Map()
        cache[key] := {Time: A_TickCount, Entries: entries}
        return entries
    }

    ; The folder's contents [{Name, Path, IsFolder}], folders first; reused when the same folder is browsed again within 3 s (filtering while typing)
    static ListFolder(dir) {
        static cache := Map()
        key := StrLower(dir)
        if (cache.Has(key) && A_TickCount - cache[key].Time < 3000)
            return cache[key].Entries
        folders := [], files := []
        try {
            Loop Files, dir "*", "FD" {
                if InStr(A_LoopFileAttrib, "H") || InStr(A_LoopFileAttrib, "S")
                    continue
                entry := {Name: A_LoopFileName, Path: A_LoopFileFullPath, IsFolder: InStr(A_LoopFileAttrib, "D") ? true : false}
                (entry.IsFolder ? folders : files).Push(entry)
                if (folders.Length + files.Length >= 5000)                  ; very large folders list only the first 5000 entries
                    break
            }
        }
        for entry in files
            folders.Push(entry)
        if (cache.Count > 20)
            cache := Map()
        cache[key] := {Time: A_TickCount, Entries: folders}
        return folders
    }

    ; File type filter: when the first word is a keyword in TypeFilters returns {Keyword, Extensions: Map, Everything: "ext:a;b"}
    static MatchType(query, &term) {
        term := ""
        for filter in FileSearchProvider.TypeFilters()
            if query.MatchKeyword([filter.Keyword], &term)
                return filter
        return ""
    }

    ; TypeFilters ("doc = doc docx pdf ...", one per line) parsed into a list; not parsed again while the setting is unchanged
    static TypeFilters() {
        static source := "", parsed := []
        options := AppSettings.Feature("FileSearch")
        lines := options.Has("TypeFilters") ? options["TypeFilters"] : []
        key := ""
        for line in lines
            key .= line "`n"
        if (key == source)
            return parsed
        source := key, parsed := []
        for line in lines
            if IsObject(filter := FileSearchProvider.ParseTypeFilter(line))
                parsed.Push(filter)
        return parsed
    }

    ; "doc = doc docx .pdf, xls" -> {Keyword: "doc", Extensions: Map, Everything: "ext:doc;docx;pdf;xls"}; "" if it is malformed
    static ParseTypeFilter(line) {
        if !TextTools.Match(line, "^\s*([^=\s]+)\s*=\s*(.+)$", &m)
            return ""
        extensions := Map(), list := ""
        for ext in StrSplit(TextTools.Replace(m[2], "[\s,;]+", " "), " ") {
            ext := StrLower(LTrim(Trim(ext), "*."))
            if (ext = "" || extensions.Has(ext))
                continue
            extensions[ext] := true, list .= (list = "" ? "" : ";") ext
        }
        return extensions.Count ? {Keyword: StrLower(m[1]), Extensions: extensions, Everything: "ext:" list} : ""
    }

    ; 'xxx / open xxx / folder xxx / doc xxx: show only file (or folder, or one kind of file) results
    ; scope: false = files and folders, true = folders only, or an entry of TypeFilters
    ; exclusive: the space after the keyword is typed: show only these results
    ; typed: the keyword typed; the hint for the keyword alone completes to it and a space (Enter / Tab / click)
    static _KeywordResults(term, options, scope, exclusive, typed := "") {
        if (term = "") {
            if IsObject(scope)
                title := I18n.T("Files.TypeKeyword", StrReplace(SubStr(scope.Everything, 5), ";", " ")), subtitle := scope.Keyword " ..."
            else {
                keywords := options[scope ? "FolderKeywords" : "Keywords"]
                keyword := keywords.Length ? keywords[1] : ""
                title := I18n.T(scope ? "Folders.Keyword" : "Files.Keyword")
                subtitle := scope ? keyword " ..." : "'..." (keyword != "" ? " / " keyword " ..." : "")
            }
            hint := ResultItem.KeywordHint(title, typed, "folder:", false, subtitle)   ; before the space is typed, names starting with the word still come first
            if exclusive                                                    ; "folder " / "'": only this row, nothing to complete
                hint.Score := 150, hint.AutoComplete := ""
            hint.Exclusive := exclusive
            return [hint]
        }
        results := []
        for found in FileSearchProvider.Query(term, options["MaxResults"], false, scope, options["EverythingMatchPath"]) {
            item := FileSearchProvider._ToItem(found, 150 - A_Index * 0.01)
            item.Exclusive := exclusive
            item.Actions.Push(FileSearchProvider.FullSearchAction(term, scope))
            results.Push(item)
        }
        fallback := FileSearchProvider.FallbackItem(term, scope)
        fallback.Score := results.Length ? 0 : 150
        fallback.Exclusive := exclusive
        results.Push(fallback)
        return results
    }

    ;---------------------------------------------------------------------------
    ; Recent files: Windows "Recent items", read by Lib\WindowsRecent.ahk (RecentWindows), and the folders left in the file
    ; manager, noted by FolderHistory (RecentFileManager); each source has its check box under the keyword
    ;---------------------------------------------------------------------------
    ; "recent report": the recent files and folders whose names match, newest first on ties; "recent " alone lists the
    ; newest; "recent" without the space is only a hint (ResultItem.KeywordHintScore). Only the newest RecentScan shortcuts.
    ; How often one was opened doesn't move it (Ordered; 12-18: a folder often opened from ALTRun came second, left hours before)
    static RecentScan := 300
    static RecentResults(term, options, exclusive, typed := "") {
        keywords := options["RecentKeywords"], keyword := keywords.Length ? keywords[1] : ""
        if !exclusive
            return [ResultItem.KeywordHint(I18n.T("Files.RecentKeyword"), typed, "folder:", false, keyword " ...")]
        if !(options["RecentWindows"] || options["RecentFileManager"])
            return [ResultItem(I18n.T("Files.RecentOff"), keyword " " term, {Icon: "folder:", Valid: false, Score: 150, Exclusive: true})]
        items := FileSearchProvider.RecentItems(options["RecentWindows"] ? WindowsRecent.Items(FileSearchProvider.RecentScan) : []
            , options["RecentFileManager"] ? FolderHistory.Items() : [])
        needle := StrLower(Trim(term)), scores := Map()
        for index, item in items {
            score := (needle = "") ? 100 : FuzzyMatcher.Score(needle, item.Name)
            if (score > 0)
                scores[index] := score - index * 0.001                      ; the newer one first on ties
        }
        results := []
        for index in FuzzyMatcher.TopIndexes(scores, options["MaxResults"]) {
            item := items[index]
            SplitPath(item.Path, , &dir)
            if (item.HasOwnProp("Source") && item.Source != "")             ; a folder left in the file manager: when, and where
                dir := I18n.T("Files.RecentLeft", FileSearchProvider.RecentTime(item.Time), item.Source) " · " dir
            results.Push(ResultItem(item.Name, dir, {
                Kind: item.IsFolder ? "folder" : "file", Arg: item.Path, Icon: item.IsFolder ? "folder:" : item.Path,
                Uid: "file:" StrLower(item.Path), Score: 150 + scores[index] / 1000, Exclusive: true, Ordered: true,
                AutoComplete: item.IsFolder ? RTrim(item.Path, "\") "\" : ""
            }))
        }
        if !results.Length
            results.Push(ResultItem(I18n.T("Files.RecentNone"), keyword " " term, {Icon: "folder:", Valid: false, Score: 150, Exclusive: true}))
        return results
    }

    ; Windows' recent items and the folders left in the file manager, both newest first -> one list newest first, each path once
    ; (a folder in both keeps the newer time and where it was left)
    static RecentItems(windowsItems, leftItems) {
        items := [], seen := Map(), i := 1, j := 1
        while (i <= windowsItems.Length || j <= leftItems.Length) {
            if (j > leftItems.Length || (i <= windowsItems.Length && StrCompare(windowsItems[i].Time, leftItems[j].Time) > 0))
                item := windowsItems[i++]
            else
                item := leftItems[j++]
            key := StrLower(item.Path)
            if !seen.Has(key) {
                seen[key] := items.Length + 1, items.Push(item)
                continue
            }
            if (item.HasOwnProp("Source") && !items[seen[key]].HasOwnProp("Source"))   ; the older one of the two: keeps the newer time
                items[seen[key]] := {Path: items[seen[key]].Path, Name: items[seen[key]].Name, IsFolder: true, Time: items[seen[key]].Time, Source: item.Source}
        }
        return items
    }

    ; "14:32" today, "2026-12-17 14:32" before
    static RecentTime(stamp) {
        if (SubStr(stamp, 1, 8) = FormatTime(, "yyyyMMdd"))
            return FormatTime(stamp, "HH:mm")
        return FormatTime(stamp, "yyyy-MM-dd HH:mm")
    }

    ; default results: scores lowered (at most about 40), after applications / commands
    static _DefaultResults(text, options) {
        results := []
        for found in FileSearchProvider.Query(text, options["DefaultResultsLimit"], options["DefaultResultsMatch"] != "Contains") {
            item := FileSearchProvider._ToItem(found, 5 + (found.Score + (found.IsFolder ? 1 : 0)) * 0.35)
            item.Actions.Push(FileSearchProvider.FullSearchAction(text))
            results.Push(item)
        }
        return results
    }

    ; Returns [{Path, IsFolder, Score}], sorted by how well they match
    ; preferPrefix: default results keep only name-start / word-start matches, avoiding piles of files that merely "contain" the text
    ; scope:        true = folders only (folder budget); an entry of TypeFilters = only files with those extensions (doc report)
    ; matchPath:    with Everything, the words match the full path (EverythingMatchPath, #909: only file search mode, not the default
    ;               results, which keep to the name with startwith:, nor browsing a folder, where everything below a matching folder would match)
    ; Everything returns results by modification time; taking only the first limit, the folder with the best name match but not
    ; modified recently (e.g. when a short word matches lots of files) would not get in, so fetch more (EverythingFetch) and pick by name match
    static Query(term, limit, preferPrefix, scope := false, matchPath := false) {
        options := AppSettings.Feature("FileSearch")
        needle := StrLower(Trim(term))
        filter := IsObject(scope) ? scope : "", foldersOnly := !IsObject(scope) && scope
        if (options["UseEverything"] && Everything.IsRunning()) {
            found := []
            search := (preferPrefix ? "startwith:" : "") FileSearchProvider._ScopePrefix(scope) FileSearchProvider._EverythingTerm(term) " " options["EverythingFilter"]
            fetch := preferPrefix ? limit * 4 : Max(limit, FileSearchProvider.EverythingFetch)
            flags := (matchPath && !preferPrefix) ? Everything.MATCHPATH : 0   ; ranked by the name all the same: name matches first, path-only ones (50) after
            scoreNeedle := FileSearchProvider.ScoreNeedle(needle)
            seen := Map()
            for item in Everything.Query(Trim(search), fetch, Everything.SORT_DATE_MODIFIED_DESC, FileSearchProvider.EverythingTimeoutMs, flags) {
                SplitPath(item.Path, &name)
                found.Push({Path: item.Path, IsFolder: item.IsFolder, Score: FileSearchProvider.NameScore(scoreNeedle, name)})
                seen[StrLower(item.Path)] := true
            }
            answered := (Everything.LastProblem = ""), complete := answered && found.Length < fetch
            if !answered
                Logger.Warn("FileSearch: Everything " Everything.LastProblem)
            ; When files and folders are searched together and many files share the name (e.g. a "plans" folder holding hundreds of
            ; plans_xxx.dwg), the first fetch results by modification time may all be files and the folder of that exact name is left out: fetch folders separately.
            ; Only then: with fewer results than asked for, every match is there already, folders included (it is the same search); and
            ; when Everything didn't answer (busy), not a second wait. Each query takes Everything 16-22 ms (1.4 / 1.5 on a CI runner)
            if (answered && !complete && !IsObject(scope) && !scope && !TextTools.Match(term, "i)(^|\s)(folder|file|files|ext):")) {   ; not when folder: / ext: etc. is already given
                folderSearch := (preferPrefix ? "startwith:" : "") "folder:" FileSearchProvider._EverythingTerm(term) " " options["EverythingFilter"]
                for item in Everything.Query(Trim(folderSearch), 50, Everything.SORT_DATE_MODIFIED_DESC, FileSearchProvider.EverythingTimeoutMs, flags) {
                    if seen.Has(StrLower(item.Path))
                        continue
                    SplitPath(item.Path, &name)
                    found.Push({Path: item.Path, IsFolder: true, Score: FileSearchProvider.NameScore(scoreNeedle, name)})
                }
            }
            return FileSearchProvider._Best(found, limit)
        }
        found := FileIndex.Search(needle, preferPrefix ? limit * 4 : limit, foldersOnly, IsObject(filter) ? filter.Extensions : "")
        if preferPrefix {
            kept := []
            for item in found
                if (item.Score >= 70)                                  ; start of the name (90) or of a word (80, a little below 80 for long names)
                    kept.Push(item)
            found := kept
        }
        return FileSearchProvider._Best(found, limit)
    }

    static EverythingFetch := 300
    ; How long a search waits for Everything (a query normally takes 16-22 ms). A busy Everything (building its index) or a very slow
    ; search (regex / path: over millions of files) gets this long, then the results show without its files (logged). 1 s before,
    ; twice per keystroke; regex searches can take a few hundred milliseconds, so not shorter
    static EverythingTimeoutMs := 500

    ; Results from Everything are scored again by file name (for sorting). With pinyin in Everything (the pinyin option of 1.5, IbEverythingExt for 1.4),
    ; "测试.bat" found by "cs" has no "cs" in its name: score it again by pinyin initials, 5 points below a direct match of the same tier.
    ; 50 when the name doesn't match at all (path matches, full pinyin, several words etc.). With several words ("pt 2024") ScoreName can't match anyway, so pinyin isn't tried (wasted work)
    static NameScore(needle, name) {
        if (needle = "")                                                    ; only Everything syntax typed (e.g. "d:", "folder:"): keep Everything's order
            return 50
        if (score := FileIndex.ScoreName(needle, StrLower(name)))
            return score
        if (FileIndex.UsePinyin(needle) && (initials := FileIndex.InitialsOf(name)) != "" && (score := FileIndex.PinyinScore(needle, initials)))
            return score
        return 50
    }

    ; Prefix for an Everything search: "folder:" or "ext:doc;docx " (the search text follows)
    static _ScopePrefix(scope) {
        return IsObject(scope) ? scope.Everything " " : scope ? "folder:" : ""
    }

    ; Text used to score results: Everything syntax prefixes removed ("folder:budget" -> "budget", "ext:pdf report" -> "pdf report")
    static ScoreNeedle(needle) {
        return Trim(TextTools.Replace(needle, "(^|\s)[a-z]+:", "$1"))
    }

    ; input with several words goes to Everything as it is (Everything splits at spaces itself); quotes are removed to avoid syntax errors
    static _EverythingTerm(term) {
        return StrReplace(Trim(term), '"')
    }

    static _Best(found, limit) {
        scores := Map()
        for index, item in found
            scores[index] := item.Score + (item.IsFolder ? 1 : 0)            ; folders first on ties
        best := []
        for index in FuzzyMatcher.TopIndexes(scores, limit)
            best.Push(found[index])
        return best
    }

    static _ToItem(found, score) {
        SplitPath(found.Path, &name, &parentDir)
        return ResultItem(name, parentDir, {
            Kind: found.IsFolder ? "folder" : "file", Arg: found.Path, Icon: found.IsFolder ? "folder:" : found.Path,
            Uid: "file:" StrLower(found.Path), Score: score
        })
    }

    ; No results: search in Everything (if installed) or with Windows Search
    static FallbackItem(term, scope := false) {
        exe := FileSearchProvider._EverythingExe()
        if (exe != "") {
            search := FileSearchProvider._ScopePrefix(scope) StrReplace(term, '"')
            return ResultItem(I18n.T("Files.OpenEverything", search), exe, {
                Icon: exe, OnRun: (*) => FileSearchProvider.OpenEverything(exe, search)
            })
        }
        search := (IsObject(scope) ? "" : scope ? "kind:folder " : "") term
        return ResultItem(I18n.T("Files.WindowsSearch", search), "search-ms:", {
            Icon: "res:imageres.dll,-8", OnRun: (*) => Run("search-ms:query=" Url.Encode(search))
        })
    }

    ; Everything's search window with search (-s: a new window, or the one already open, gets the text); just the window when search is ""
    static OpenEverything(exe, search) => Run(FileSearchProvider.EverythingCommandLine(exe, search, AppSettings.Feature("FileSearch")["EverythingMatchPath"], Everything.Instance()))

    ; With Match path on (#909), the window searches the full path too (-matchpath), so it finds what ALTRun found; off, nothing is
    ; passed and Everything's own option stays as it is. -matchpath ticks Match Path in Everything's window as if ticked there, and
    ; Everything saves it (match_path=1, seen with 1.4 and 1.5 on CI): turning ALTRun's option off doesn't untick it (Wiki).
    ; instance: the named instance running ("1.5a"), so its window opens instead of a second Everything starting
    static EverythingCommandLine(exe, search, matchPath, instance := "") {
        line := '"' exe '"' (instance != "" ? ' -instance "' instance '"' : "")
        if (search = "")
            return line
        return line (matchPath ? " -matchpath" : "") ' -s "' search '"'
    }

    ; "Search in Everything" (Windows Search without Everything) for the actions panel of a file result: the same as the fallback row,
    ; with the shortcut as its second line
    static FullSearchAction(term, scope := false) {
        action := FileSearchProvider.FallbackItem(term, scope)
        action.Subtitle := "Ctrl+F"
        return action
    }

    ; Ctrl+F in the search window (#566): text as typed, a file / folder keyword or type filter becoming its Everything scope
    ; ("folder budget" -> folder:budget, "doc report" -> ext:doc;docx... report); "" = just open Everything (Windows Search: nothing)
    static FullSearchFor(text) {
        term := FileSearchProvider.TypedScope(text, &scope)
        if (term = "" && !IsObject(scope) && !scope) {
            if ((exe := FileSearchProvider._EverythingExe()) != "")
                FileSearchProvider.OpenEverything(exe, "")
            return
        }
        item := FileSearchProvider.FallbackItem(term, scope)
        item.OnRun.Call(item)
    }

    ; The search words in text and their scope (false = files and folders, true = folders, an entry of TypeFilters), as Search reads
    ; the keywords ('report, file report, folder budget, doc report, recent report); otherwise the whole text
    static TypedScope(text, &scope) {
        options := AppSettings.Feature("FileSearch")
        query := SearchQuery(Trim(text)), term := "", scope := false
        if (options["QuotePrefix"] && query.MatchPrefix("'", &term))
            return term
        if query.HasRest {
            if (query.MatchKeyword(options["Keywords"], &term) || query.MatchKeyword(options["RecentKeywords"], &term))
                return term
            if query.MatchKeyword(options["FolderKeywords"], &term) {
                scope := true
                return term
            }
            if IsObject(filter := FileSearchProvider.MatchType(query, &term)) {
                scope := filter
                return term
            }
        }
        return Trim(text)
    }

    ; Everything's program for "Search in Everything" and Ctrl+F, "" = not found (Windows Search instead). Looked up again after
    ; a few seconds, not once for good: a path set in Preferences, or an Everything started or moved meanwhile, counts without
    ; restarting ALTRun (the row is built for each default file result, so not on every call). The one found running is
    ; remembered in Knowledge.json, for after a restart when it doesn't start with Windows (#909)
    static _EverythingExe() {
        static found := "", checked := 0
        if (checked && A_TickCount - checked < 3000)
            return found
        result := FileSearchProvider.FindEverythingExe(AppSettings.Feature("FileSearch")["EverythingPath"])
        if (result.Source = "running")
            Knowledge.RememberEverything(result.Path)
        found := result.Path, checked := A_TickCount
        return found
    }

    ; The first of (#909): 1. configured (EverythingPath: the program, or a folder with Everything.exe / Everything64.exe); 2. the
    ; Everything running now; 3. the one last seen running (Knowledge.EverythingExe), if still there; 4. the usual folders (1.4, 1.5,
    ; the 1.5 alphas' "Everything 1.5a", next to ALTRun); 5. a Start menu / desktop shortcut to it (the application index).
    ; -> {Path, Source: setting / running / remembered / folder / shortcut, or ""}. sources: {Running, Remembered, Folders, Apps,
    ; Admin, Protected} in place of the real ones (tests).
    ; Running as administrator, only the setting and programs in a protected folder count (ProtectedFolders): any program with
    ; normal rights can make a window like Everything's, leave a shortcut in the Start menu or a copy in LocalAppData, and ALTRun
    ; would start it with administrator rights on Ctrl+F (health check 12-16 S1)
    static FindEverythingExe(configured, sources := "") {
        static Names := ["Everything.exe", "Everything64.exe"]
        has(name) => IsObject(sources) && sources.HasOwnProp(name)
        admin := has("Admin") ? sources.Admin : A_IsAdmin
        protected := has("Protected") ? sources.Protected : FileSearchProvider.ProtectedFolders()
        isFile(exe) => exe != "" && FileExist(exe) && !InStr(FileExist(exe), "D")
        trusted(exe) => isFile(exe) && (!admin || FileSearchProvider.InFolders(exe, protected))
        configured := Path.Resolve(configured)
        if (configured != "")
            for exe in (DirExist(configured) ? [RTrim(configured, "\") "\" Names[1], RTrim(configured, "\") "\" Names[2]] : [configured])
                if isFile(exe)
                    return {Path: exe, Source: "setting"}
        if trusted(running := has("Running") ? sources.Running : Everything.ExePath())
            return {Path: running, Source: "running"}
        if trusted(remembered := has("Remembered") ? sources.Remembered : Knowledge.EverythingExe)
            return {Path: remembered, Source: "remembered"}
        folders := has("Folders") ? sources.Folders : [A_ScriptDir, A_ProgramFiles "\Everything", EnvGet("ProgramFiles(x86)") "\Everything"
            , EnvGet("LocalAppData") "\Everything", A_ProgramFiles "\Everything 1.5a"]
        for folder in folders
            for name in Names
                if trusted(folder "\" name)
                    return {Path: folder "\" name, Source: "folder"}
        for entry in (has("Apps") ? sources.Apps : ApplicationProvider.Apps) {
            if !(entry is Map && entry.Has("Target"))
                continue
            exe := TextTools.Match(entry["Target"], "i)\.lnk$") && entry.Has("Detail") ? entry["Detail"] : entry["Target"]   ; a shortcut: its target (and arguments)
            if (TextTools.Match(exe, "i)^(.*\\Everything(?:64)?\.exe)(?:\s|$)", &m) && trusted(m[1]))
                return {Path: m[1], Source: "shortcut"}
        }
        return {Path: "", Source: ""}
    }

    ; Folders only administrators can change, where a program found by looking around is safe to start as administrator:
    ; Program Files (both), Windows, and ALTRun's own folder (as trusted as ALTRun itself)
    static ProtectedFolders() {
        folders := []
        for folder in [A_ProgramFiles, EnvGet("ProgramFiles(x86)"), EnvGet("ProgramW6432"), A_WinDir, A_ScriptDir]
            if (folder != "")
                folders.Push(folder)
        return folders
    }

    ; path is in one of folders (or below): a full path without "..", compared without case
    static InFolders(path, folders) {
        if (InStr(path, "..") || !TextTools.Match(path, "i)^([a-z]:\\|\\\\)"))
            return false
        for folder in folders
            if (folder != "" && InStr(path, RTrim(folder, "\") "\") = 1)
                return true
        return false
    }
}
