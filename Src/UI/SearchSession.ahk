;===============================================================================
; SearchSession.ahk - the state of the search window, apart from the window itself (AutoHotkey v2)
;-------------------------------------------------------------------------------
; What is searched and shown: the mode, the results and the selection, the actions panel, marked files, history browsing and the
; search kept from the last showing. SearchWindow draws it and turns keys and clicks into changes of it; nothing here touches a
; window, so it can be tested without one.
;
; Searches are requests (SearchRequest): the session numbers them, and results are shown only for the newest one, so a search
; finishing after a newer one started (later: in the background) is dropped.
;
; Usage:
;   session := SearchWindow.Session
;   session.Mode / Results / Selected / Offset ...
;===============================================================================

class SearchSession {
    ; Results
    Mode          := "results"   ; "results" = search results; "actions" = the actions panel
    FileMode      := false       ; file search mode: files only (Space in the empty search box enters it)
    Origin        := 0           ; "Search Current Folder": the file manager window it started from; Enter shows a file / folder there
    OriginFolder  := ""          ; ... and its folder (with "\" at the end): only while the box still starts with it (OriginFor)
    Results       := []          ; the ResultItems shown (all of them; the list shows VisibleRows from Offset)
    ResultsText   := ""          ; what was typed for them
    Selected      := 0           ; the selected result, 1-based in Results (0 = none)
    Chosen        := false       ; the selection was moved since these results came (arrow keys...): Enter runs that row even while newer results are on their way
    Offset        := 0           ; the first result shown in the list is Results[Offset + 1]
    HighlightText := ""          ; characters in result titles matching it are highlighted (when browsing a folder only the filter part)
    SearchGen     := 0           ; counts the searches: a search finding a newer one started meanwhile drops its results
    Request       := ""          ; the newest search (SearchRequest); only its results are shown

    ; Actions panel
    ActionSource  := ""          ; the result the panel was opened for
    SavedQuery    := ""          ; the search box text before the panel opened (put back when it closes)
    AllActions    := []          ; every action of the panel (typing filters them)
    ActionsOnly   := false       ; the panel was opened directly (actions for the selection): Esc / ← close the window

    ; Marked files / folders (Insert): lower-case path -> path; cleared each time the window is shown
    Marked        := Map()

    ; History browsing (Ctrl+↑ / Ctrl+↓)
    HistoryIndex  := 0           ; which entry of Knowledge.History is shown (1 = most recent), 0 = not browsing
    HistoryDraft  := ""          ; the text in the box before browsing; Ctrl+↓ past the newest entry brings it back
    HistoryPrefix := ""          ; only entries starting with this (the text before the caret when browsing started; any case)

    ; Keeping the last search (KeepLastQuery)
    Last              := ""      ; the search at the last hide: {Text, FileMode, Selected, Time}
    RestoredSelection := false   ; the restored search is still all selected: typing over it starts a new, normal search

    ;---------------------------------------------------------------------------
    ; Showing and hiding
    ;---------------------------------------------------------------------------
    ; A new showing: search results, no marks or history browsing; restore = the last search comes back (its file search mode too,
    ; selected until the caret moves)
    StartShowing(restore) {
        this.Mode := "results", this.ActionsOnly := false, this.Marked := Map(), this.HistoryIndex := 0, this.Origin := 0, this.OriginFolder := ""
        this.FileMode := restore ? this.Last.FileMode : false
        this.RestoredSelection := restore
    }

    ; The window Enter shows a file / folder in: Origin while the box still starts with its folder (browsing into subfolders too);
    ; once the path is erased for a normal search, Enter opens as usual instead of going back to that window
    OriginFor(text) => (this.Origin && this.OriginFolder != "" && InStr(text, this.OriginFolder) = 1) ? this.Origin : 0

    ; At hiding: the search to bring back next time (KeepLastQuery). text = the search box text; in the actions panel the
    ; search it was opened from (its first row then)
    Remember(text, now := A_TickCount) {
        actions := (this.Mode = "actions")
        this.Last := {Text: actions ? this.SavedQuery : text, FileMode: this.FileMode, Selected: actions ? 1 : Max(1, this.Selected), Time: now}
    }

    ; Whether the last search comes back (KeepLastQuery): only within KeepLastQueryMinutes after hiding (0 = no limit), like Alfred's
    ; "show latest query if within N minutes"; after that the window opens with an empty search box
    KeepsLast(options, now := A_TickCount) {
        last := this.Last
        if !(options["KeepLastQuery"] && IsObject(last) && last.Text != "")
            return false
        minutes := options["KeepLastQueryMinutes"]
        return !IsNumber(minutes) || minutes <= 0 || now - last.Time <= minutes * 60000
    }

    ; The restored last search is still all selected and was typed over: a new, normal search (file search mode ends too), like
    ; Alfred, where the file search prefix is part of the text. Returns true when file search mode ended (the window updates its cue)
    LeaveRestored() {
        if !this.RestoredSelection
            return false
        this.RestoredSelection := false
        if !this.FileMode
            return false
        this.FileMode := false
        return true
    }

    ;---------------------------------------------------------------------------
    ; Searches
    ;---------------------------------------------------------------------------
    ; A new search for text: numbered after the ones before it, which no longer count. In search results the highlight follows
    ; the text (browsing a folder: only the filter part, not the words in the path); the actions panel keeps it.
    ; quick: only the features that don't make you wait (no file search; see SearchRequest)
    StartSearch(text, quick := false) {
        if (this.Mode = "results") {
            browse := FileSearchProvider.BrowsePath(text)
            this.HighlightText := IsObject(browse) ? browse.Filter : text
        }
        return this.Request := SearchRequest(++this.SearchGen, text, this.FileMode, quick)
    }

    ; Whether request is still the newest search (its results are shown)
    IsCurrent(request) => IsObject(request) && request.Gen = this.SearchGen

    ;---------------------------------------------------------------------------
    ; Results and selection
    ;---------------------------------------------------------------------------
    SetResults(results) {
        this.ResultsText := IsObject(this.Request) ? this.Request.Text : ""
        this.Results := results, this.Selected := results.Length ? 1 : 0, this.Offset := 0, this.Chosen := false
    }

    SelectedItem() {
        return (this.Selected >= 1 && this.Selected <= this.Results.Length) ? this.Results[this.Selected] : ""
    }

    ; Moves the selection by step, scrolling so it stays among the visibleRows shown; wrap: past the last result back to the
    ; first and the other way round (Tab cycling). Returns false when there are no results
    MoveSelection(step, visibleRows, wrap := false) {
        count := this.Results.Length
        if !count
            return false
        if (wrap && (this.Selected + step > count || this.Selected + step < 1))
            this.Selected := (step > 0) ? 1 : count
        else
            this.Selected := Max(1, Min(count, this.Selected + step))
        if (this.Selected <= this.Offset)
            this.Offset := this.Selected - 1
        else if (this.Selected > this.Offset + visibleRows)
            this.Offset := this.Selected - visibleRows
        return true
    }

    ;---------------------------------------------------------------------------
    ; Actions panel
    ;---------------------------------------------------------------------------
    ; Opens the panel for source with these actions; query = the search box text, put back when it closes
    OpenActions(source, actions, query) {
        this.SavedQuery := query, this.ActionSource := source, this.AllActions := actions, this.Mode := "actions"
    }

    ; Back to the results; returns the search text to put back
    CloseActions() {
        this.Mode := "results"
        return this.SavedQuery
    }

    ; The panel's actions matching what is typed (all of them for an empty box): by the title, its pinyin initials as in the results
    ; (bd -> 用 百度 搜索), or the keyword of what the row runs (a search engine's "bd", a command's or a script's keyword).
    ; The keyword is matched like a title, so it is found while still being typed
    FilterActions(text) {
        needle := StrLower(Trim(text))
        if (needle = "")
            return this.AllActions
        filtered := []
        for action in this.AllActions
            if (FuzzyMatcher.BestKey(needle, SearchSession.ActionKeys(action.Title, action.HasOwnProp("Keyword") ? action.Keyword : "")) > 0)
                filtered.Push(action)
        return filtered
    }

    ; Search keys of an action: its title, with Chinese in it its pinyin initials, and each of its keywords (comma-separated, as in
    ; the settings); cached by title and keyword (the same rows come up for every panel)
    static ActionKeys(title, keyword := "") {
        static cache := Map()
        cacheKey := title "|" keyword
        if !cache.Has(cacheKey) {
            if (cache.Count > 500)
                cache := Map()
            keys := [FuzzyMatcher.Key(title), FuzzyMatcher.PinyinKey(title)]
            for each in SearchQuery.Keywords(keyword)
                keys.Push(FuzzyMatcher.Key(each))
            cache[cacheKey] := keys
        }
        return cache[cacheKey]
    }

    ;---------------------------------------------------------------------------
    ; Marked files and folders (Insert)
    ;---------------------------------------------------------------------------
    static CanMark(item) => IsObject(item) && (item.Kind = "file" || item.Kind = "folder") && item.Arg != ""

    ; Marks / unmarks item; false when it can't be marked (not a file or folder)
    ToggleMark(item) {
        if !SearchSession.CanMark(item)
            return false
        full := item.FullPath()                                             ; %variables% expanded: the same file however it was found (#829)
        key := StrLower(full)
        if this.Marked.Has(key)
            this.Marked.Delete(key)
        else
            this.Marked[key] := full
        return true
    }

    IsMarked(item) => this.Marked.Count && SearchSession.CanMark(item) && this.Marked.Has(StrLower(item.FullPath()))

    MarkedPaths() {
        paths := []
        for key, markedPath in this.Marked
            paths.Push(markedPath)
        return paths
    }

    ;---------------------------------------------------------------------------
    ; History browsing (Ctrl+↑ older / Ctrl+↓ newer)
    ;---------------------------------------------------------------------------
    ; The entry step away from the one shown, skipping entries equal to current (so each press changes something); going past
    ; the newest entry brings back the text typed before browsing. Returns {Text, Index}, or "" at the oldest / newest end.
    ; prefix (taken when browsing starts): only entries that start with it, as a shell's history search on the text before the
    ; cursor ("b py" + Ctrl+↑ finds "b python" without going through every newer search; #840). "" = every entry.
    ; The caller puts the text in the box, then sets HistoryIndex := Index (editing the box resets it)
    HistoryStep(step, history, current, prefix := "") {
        index := this.HistoryIndex
        if (index = 0)
            this.HistoryDraft := current, this.HistoryPrefix := prefix
        Loop {
            index += step
            if (index < 0 || index > history.Length)
                return ""
            text := index ? history[index] : this.HistoryDraft
            if (index = 0 || text != current && SubStr(text, 1, StrLen(this.HistoryPrefix)) = this.HistoryPrefix)
                return {Text: text, Index: index}
        }
    }
}

;===============================================================================
; SearchRequest - one search: its number, text and kind (made by SearchSession.StartSearch)
;===============================================================================
class SearchRequest {
    __New(gen, text, fileMode, quick := false) {
        this.Gen := gen, this.Text := text, this.FileMode := fileMode, this.Quick := quick
    }

    ; The results: in file search mode files only; quick = without file search (Everything may wait up to its timeout), nothing
    ; in file search mode
    Run() {
        if this.Quick
            return this.FileMode ? [] : ProviderRegistry.Search(this.Text, FileSearchProvider)
        return this.FileMode ? ProviderRegistry.SearchOnly(FileSearchProvider, this.Text) : ProviderRegistry.Search(this.Text)
    }
}
