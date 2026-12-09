;===============================================================================
; SearchHistoryProvider.ahk - search the search history (AutoHotkey v2)
;-------------------------------------------------------------------------------
; "hs words" lists the earlier searches (Knowledge.History, the text that was run with Enter, newest first) that contain every
; word, in any order and any case (Chinese also by pinyin initials): "hs py on" finds "b python". "hs " alone lists them all (#840).
; Only with the keyword, so the history never mixes into normal results. Ctrl+↑ / Ctrl+↓ (SearchWindow.RecallHistory) step
; through the same history by the start of the text instead.
;   Enter      runs that search again (SearchWindow.RerunSearch): as if it was typed, on the result it ran last time and the
;              way it ran then (Ctrl+Enter opened its folder: again; Knowledge.LastRun, shown as the subtitle), else the result
;              chosen most often for it; recorded as that search, not as "hs ...". Ctrl+Enter etc. on the row go instead
;   Tab        puts it in the search box to change it first (AutoComplete)
;   Ctrl+Del   removes it from the history
; How many searches are kept: Keyboard.HistorySize (0 = none). A search for the history itself ("hs ...") isn't recorded (Knowledge.AddHistory).
;
; Settings (ALTRun.json -> Features.SearchHistory): Enabled / Keyword
;===============================================================================

class SearchHistoryProvider {
    static Id := "SearchHistory"
    static Icon := "res:shell32.dll,-23"
    static _initialsOf := Map()                                               ; Chinese entry -> its pinyin initials (worked out once)

    static Init() {
    }

    static Search(query) {
        if !query.MatchKeyword([AppSettings.Feature("SearchHistory")["Keyword"]], &rest, &keyword)
            return []
        if !query.HasRest                                                   ; "hs" alone: the keyword's hint, Enter completes "hs "
            return [ResultItem.KeywordHint(I18n.T("SearchHistory.Keyword"), keyword, SearchHistoryProvider.Icon)]
        results := []
        for text in SearchHistoryProvider.Matches(rest, ProviderRegistry.MaxResults)
            results.Push(SearchHistoryProvider._Item(text, SearchHistoryProvider.Subtitle(Knowledge.LastRun(text))))
        if !results.Length {                                                ; say so, instead of the normal results or "Search Google for hs ..."
            why := Knowledge.History.Length ? "SearchHistory.NoMatch" : AppSettings.Keyboard["HistorySize"] ? "SearchHistory.Empty" : "SearchHistory.Off"
            results.Push(ResultItem(I18n.T(why), "", {Icon: SearchHistoryProvider.Icon, Valid: false, Exclusive: true}))
        }
        return results
    }

    ; Enter goes to Rerun (SearchWindow._Execute); OnRun is the action panel's Run row, after the panel closed the window.
    ; Source: Ctrl+Del deletes it. The same score for all: they stay newest first
    static _Item(text, subtitle) {
        return ResultItem(text, subtitle, {Icon: SearchHistoryProvider.Icon, Rerun: text, AutoComplete: text, LargeText: text
            , OnRun: (*) => SearchWindow.RerunSearch(text), Source: {Text: text}, Score: 50, Exclusive: true
            , Actions: [ResultItem(I18n.T("SearchHistory.CopyText"), "", {Icon: "res:imageres.dll,-5314", OnRun: (*) => ActionCatalog.CopyText(text)})]})
    }

    ; What Enter does: the result it ran last time and the keys it ran with ("Last: Reports (Ctrl+Enter)"), or the plain line
    ; when that isn't known (run before this was kept, or a result without a title)
    static Subtitle(run) {
        if !(IsObject(run) && run["Title"] != "")
            return I18n.T("SearchHistory.Subtitle")
        return I18n.T("SearchHistory.LastRun", run["Title"], SearchHistoryProvider.Keys.Has(run["How"]) ? " (" SearchHistoryProvider.Keys[run["How"]] ")" : "")
    }
    static Keys := Map("ctrl", "Ctrl+Enter", "alt", "Alt+Enter", "shift", "Shift+Enter", "admin", "Ctrl+Shift+Enter")

    ; The searches that contain every word of term (newest first, at most limit); term "" = the newest
    static Matches(term, limit) {
        words := []
        for word in StrSplit(Trim(term), " ")
            if (word != "")
                words.Push(word)
        found := []
        for text in Knowledge.History {
            if Knowledge.IsHistorySearch(text)                              ; "hs ..." kept by an older version: not a search to run again
                continue
            matched := true
            for word in words {
                if InStr(text, word)                                        ; any case
                    continue
                if (TextTools.Match(text, "[\x{2E80}-\x{9FFF}]") > 0 && InStr(SearchHistoryProvider._Initials(text), word))   ; "zw" finds "中文"
                    continue
                matched := false
                break
            }
            if matched {
                found.Push(text)
                if (found.Length >= limit)
                    break
            }
        }
        return found
    }

    ; Ctrl+Del (the search window asks first)
    static DeleteItem(item) => Knowledge.RemoveHistory(item.Source.Text)

    static DeletePrompt(item) => I18n.T("SearchHistory.ConfirmDelete", item.Title)

    static _Initials(text) {
        if !SearchHistoryProvider._initialsOf.Has(text)
            SearchHistoryProvider._initialsOf[text] := StrLower(StrReplace(Pinyin.Initials(text), " "))
        return SearchHistoryProvider._initialsOf[text]
    }
}
