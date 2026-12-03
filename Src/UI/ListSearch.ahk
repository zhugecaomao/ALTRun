;===============================================================================
; ListSearch.ahk - search the list in front: the rows of a standard list view, filtered in the search window (AutoHotkey v2)
;-------------------------------------------------------------------------------
; As in Listary for lists like Environment Variables, Services or the right side of Registry Editor: "Search Current Folder"
; (the system command SearchHere, usually given a hotkey) with the focus in a standard list view (SysListView32) reads its rows
; (Lib\ListViews.ahk) and opens the search window on them alone. Typing filters them by name (the first column) and by the other
; columns, Chinese by pinyin as everywhere; Enter selects the row in that list (alone, focused, scrolled into view) and brings its
; window back. The list itself isn't changed or filtered. Typing in the list searches its rows in Type to Search's own panel when Type
; to Search is on for standard lists (TypeToSearch, TypeToSearchPanel, off by default), with the same Open / Results / SelectIn.
; Lists other than the standard one (File Explorer's, WPF, WinUI) have no SysListView32: SearchHere does what it did before there.
;
; Usage (SearchWindow):
;   ListSearch.Open(list, window, quiet)   reads the list: {Hwnd, Window, Program, Rows, Total} or "" (a notice said why, unless quiet)
;   ListSearch.Results(list, text)         the rows matching text as ResultItems (all of them for ""), the best first; .Row: its row in the list
;   ListSearch.SelectIn(list, row)         selects row in the list and brings its window back (Enter)
;===============================================================================

class ListSearch {
    static MaxRows := 5000                                                  ; a longer list is read up to here (a notice says so)
    static MaxShown := 1000                                                 ; rows shown for the empty box / a short filter

    static Open(listHwnd, window, quiet := false) {
        data := ListViews.Read(listHwnd, ListSearch.MaxRows)
        program := ""
        try program := WinGetProcessName("ahk_id " window)
        Logger.Debug("ListSearch: " data.Rows.Length " of " data.Total " rows, " data.Columns " column(s) of " program " in " data.Ms " ms" (data.Error != "" ? " - " data.Error : ""))
        if (data.Error != "") {
            if !quiet
                App.Notify(I18n.T(data.Denied ? "List.Elevated" : "List.CantRead", program), 4000)
            return ""
        }
        if !data.Rows.Length {
            if !quiet
                App.Notify(I18n.T("List.Empty"), 2000)
            return ""
        }
        if (data.Total > data.Rows.Length)
            App.Notify(I18n.T("List.Partly", data.Rows.Length, data.Total), 3000)
        rows := []
        for cells in data.Rows {
            title := cells[1], rest := ""
            Loop cells.Length - 1
                if ((cell := Trim(cells[A_Index + 1])) != "")
                    rest .= (rest = "" ? "" : "  ·  ") cell
            rows.Push({Index: A_Index, Title: title, Subtitle: rest, Key: FuzzyMatcher.Key(title)
                , Pinyin: TextTools.Match(title, "[^\x{00}-\x{ff}]") ? FuzzyMatcher.PinyinKey(title) : "", RestKey: rest = "" ? "" : FuzzyMatcher.Key(rest)})
        }
        return {Hwnd: listHwnd, Window: window, Program: program, Rows: rows, Total: data.Total}
    }

    ; A title match (or its pinyin) counts in full, one only in the other columns 20 less; equal scores keep the list's order
    static Results(list, text) {
        needle := StrLower(Trim(text)), scored := []
        for row in list.Rows {
            if (needle = "")
                score := 100
            else {
                score := FuzzyMatcher.BestKey(needle, [row.Key, row.Pinyin])
                if (!score && IsObject(row.RestKey) && (rest := FuzzyMatcher.ScoreKey(needle, row.RestKey)))
                    score := Max(rest - 20, 1)
            }
            if score
                scored.Push({Row: row, Score: score - row.Index / 100000})
            if (needle = "" && scored.Length >= ListSearch.MaxShown)
                break
        }
        if (needle != "")
            scored := ListSearch._Sorted(scored)
        results := []
        for entry in scored {
            if (A_Index > ListSearch.MaxShown)
                break
            results.Push(ListSearch._Item(list, entry.Row, entry.Score))
        }
        return results
    }

    static _Item(list, row, score) {
        rowIndex := row.Index
        return ResultItem(row.Title = "" ? "(" rowIndex ")" : row.Title, row.Subtitle, {
            Kind: "text", Arg: row.Title, Icon: ListSearch._Icon(list), Score: score, Exclusive: true, Row: rowIndex,
            RunTitle: I18n.T("Status.SelectInList"), OnRun: (*) => ListSearch.SelectIn(list, rowIndex)
        })
    }

    static _Icon(list) {
        try return WinGetProcessPath("ahk_id " list.Window)
        return ""
    }

    ; Stable: equal scores keep their order (insertion sort on a few hundred matches at most is fast enough; MaxShown bounds the rest)
    static _Sorted(entries) {
        sorted := []
        for entry in entries {
            i := sorted.Length
            while (i >= 1 && sorted[i].Score < entry.Score)
                i -= 1
            sorted.InsertAt(i + 1, entry)
        }
        return sorted
    }

    ; Enter: the window comes back and the row is selected in it. The list may have changed since it was read (a row added or
    ; sorted again): the row is found again by its text, else the window comes back with a notice
    static SelectIn(list, row) {
        if !(WinExist("ahk_id " list.Window) && ListViews.IsListView(list.Hwnd))
            return App.Notify(I18n.T("List.Gone"), 2500)
        title := list.Rows[row].Title
        if (ListViews.RowText(list.Hwnd, row) != title)
            row := ListSearch._FindAgain(list.Hwnd, title)
        try WinActivate("ahk_id " list.Window)
        if !row
            return App.Notify(I18n.T("List.Changed"), 2500)
        selected := ListViews.Select(list.Hwnd, row)
        try ControlFocus(list.Hwnd)
        if !selected
            Logger.Warn("ListSearch: row " row " of " list.Program " was not selected")
    }

    static _FindAgain(listHwnd, title) {
        for cells in ListViews.Read(listHwnd, ListSearch.MaxRows, 1).Rows
            if (cells[1] == title)
                return A_Index
        return 0
    }
}
