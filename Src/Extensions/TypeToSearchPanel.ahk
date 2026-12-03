;===============================================================================
; TypeToSearchPanel.ahk - Type to Search's own small panel at the list typed in (AutoHotkey v2)
;-------------------------------------------------------------------------------
; As in Listary 6: typing in File Explorer's file list or a standard list (TypeToSearch) opens this panel over the list's bottom right
; corner, not the search window: the search box with the key typed, the matches in groups with a count ("This folder" and
; "Subfolders" for a folder, "List" for a list's rows), the matching characters highlighted. It never touches the search window or
; the Quick Switch panel; SearchHere ("Search Current Folder") still opens the search window.
;   Enter          folder: shows the result in that Explorer window (a folder: goes there; a file: its folder with the file
;                  selected); list: selects the row in the list
;   Shift+Enter    opens the file or folder (a list: as Enter)
;   ↑ ↓ PgUp PgDn  choose (the group rows are skipped); a click runs the row as Enter
;   Esc            closes and goes back to the list; leaving the panel closes it too
;   •••            "Open in Search Window" (the same search there, with all its actions) and the settings
; The box is near the list's bottom edge with the rows above it ("up"), or, without room above, at the top with the rows below; that
; side is chosen once when the panel opens, so the box stays where it is while the rows change. The box takes no input method (its
; context is removed, as Listary switches to English): letters come straight in, and Chinese names match by pinyin.
;
; Usage (TypeToSearch):
;   TypeToSearchPanel.OpenFolder(folder, window, anchor, typed)   anchor: the file list control (its rectangle places the panel)
;   TypeToSearchPanel.OpenList(listHwnd, window, typed)           false when the list can't be read or is empty (the key goes back)
;   TypeToSearchPanel.Insert(prefix, text)                        keys typed while it opened, right after prefix
;===============================================================================

class TypeToSearchPanel {
    static Title := "ALTRun Type to Search"
    static MaxPerGroup := 50, VisibleRows := 8, SearchDelay := 40

    static _gui := "", _box := "", _list := "", _hint := "", _close := "", _more := "", _line := ""
    static _guiHwnd := 0, _boxHwnd := 0, _listHwnd := 0
    static _source := "", _rows := [], _sel := 0, _up := "", _anchorRect := "", _width := 0
    static _rowH := 26, _boxH := 24, _frameH := 2, _fonts := "", _iconRetries := 0
    static _hooked := false, _searchTimer := "", _repaintTimer := "", _closeTimer := ""

    static OpenFolder(folder, window, anchor, typed) {
        TypeToSearchPanel._Open({Folder: RTrim(folder, "\") "\", Window: window, Anchor: anchor}, typed)
    }

    static OpenList(listHwnd, window, typed) {
        if !IsObject(list := ListSearch.Open(listHwnd, window, true))
            return false
        TypeToSearchPanel._Open({List: list, Window: window, Anchor: listHwnd}, typed)
        return true
    }

    static IsOpen() => IsObject(TypeToSearchPanel._gui)

    ; Keys typed while the panel was opening (collected by TypeToSearch) go right after prefix, before what was typed in the box since
    static Insert(prefix, text) {
        if !(TypeToSearchPanel.IsOpen() && text != "")
            return
        value := TypeToSearchPanel._box.Value
        TypeToSearchPanel._SetText(SubStr(value, 1, StrLen(prefix)) = prefix ? prefix text SubStr(value, StrLen(prefix) + 1) : value text)
        TypeToSearchPanel._Refresh()
    }

    static _Open(source, typed) {
        TypeToSearchPanel.Close()
        start := Logger.Ms()
        rect := TypeToSearchPanel._Rect(source.Anchor)
        if !IsObject(rect)
            rect := TypeToSearchPanel._Rect(source.Window)
        if !IsObject(rect)
            return
        TypeToSearchPanel._source := source, TypeToSearchPanel._anchorRect := rect, TypeToSearchPanel._up := ""
        TypeToSearchPanel._width := TypeToSearchPanel.PanelWidth(rect.Right - rect.Left)
        TypeToSearchPanel._Build(source.HasOwnProp("List"))
        TypeToSearchPanel._SetText(typed)
        TypeToSearchPanel._Refresh(true)
        Logger.Debug("TypeToSearchPanel: opened on " (source.HasOwnProp("List") ? "a list of " source.List.Program : source.Folder) " in " (Logger.Ms() - start) " ms")
    }

    ; -DPIScale: placed by the list's rectangle in real pixels; sizes are converted with Win.Scale
    static _Build(isList) {
        get(key, fallback) => ((value := ThemeManager.Get(key)) != "") ? value : fallback
        background := get("Background", "FFFFFF"), subtitle := get("Subtitle", "808080")
        fontName := "Segoe UI"
        try fontName := ThemeManager.FontName()
        if (!ResultRows.Gdi.Has("TitleColor") && ThemeManager.Get("TitleFontSize") != "")   ; the colors DrawTitle uses (made when the search window is created)
            ResultRows.CreateGdi()
        w := TypeToSearchPanel._width, pad := Win.Scale(10)
        g := Gui("-Caption +ToolWindow +AlwaysOnTop +Border -DPIScale", TypeToSearchPanel.Title)
        g.MarginX := 0, g.MarginY := 0, g.BackColor := background
        g.SetFont("s12 c" get("InputText", "1F1F1F"), fontName)
        box := g.AddEdit("x" pad " y0 w" (w - pad - Win.Scale(40)) " r1 -Multi -E0x200 Background" background)   ; the first Edit (Edit1): the integration check reads it
        box.GetPos(, , , &boxH)
        box.OnEvent("Change", (*) => SetTimer(TypeToSearchPanel._searchTimer, -TypeToSearchPanel.SearchDelay))
        try DllCall("imm32\ImmAssociateContext", "Ptr", box.Hwnd, "Ptr", 0, "Ptr")   ; no input method in the box: letters come in as typed
        g.SetFont("s10 c" subtitle, fontName)
        more := g.AddText("x" (w - Win.Scale(36)) " y0 w" Win.Scale(30) " h" boxH " Center 0x200", "•••")   ; 0x200 SS_CENTERIMAGE: centered vertically
        more.OnEvent("Click", (*) => TypeToSearchPanel._ShowMenu())
        Win.AddTooltip(more.Hwnd, I18n.T("TypePanel.More"))
        g.SetFont("s9 c" subtitle, fontName)
        hintH := Win.Scale(24)
        hint := g.AddText("x" pad " y0 w" (w - pad - hintH) " h" hintH " 0x200", I18n.T(isList ? "TypePanel.HintList" : "TypePanel.HintFolder"))
        close := g.AddText("x" (w - hintH) " y0 w" hintH " h" hintH " Center 0x200", "✕")
        close.OnEvent("Click", (*) => TypeToSearchPanel.Close(true))
        line := g.AddText("x0 y0 w" w " h1 Background" get("Separator", "E4E4E4"))
        ; -0x8: no LVS_SHOWSELALWAYS, the rows are drawn here and the selection is _sel (as in the search window, #744); LV0x10000 double buffering
        list := g.AddListView("x0 y0 w" w " h20 -Hdr -Multi -E0x200 -TabStop -0x8 +LV0x10000 Background" background, [""])
        list.ModifyCol(1, w - Win.Scale(20))
        rowImages := DllCall("comctl32\ImageList_Create", "Int", 1, "Int", Win.Scale(26), "UInt", 0x21, "Int", 1, "Int", 1, "Ptr")
        list.SetImageList(rowImages, 1)                                     ; an empty small image list only to set the row height
        list.OnNotify(-12, (ctrl, lParam) => TypeToSearchPanel._OnCustomDraw(lParam))   ; NM_CUSTOMDRAW
        list.OnEvent("Click", (ctrl, row) => TypeToSearchPanel._OnClick(row))
        if ThemeManager.IsDarkColor(background)
            try DllCall("uxtheme\SetWindowTheme", "Ptr", list.Hwnd, "Str", "DarkMode_Explorer", "Ptr", 0)   ; dark scroll bar
        TypeToSearchPanel._rowH := Win.ListRowHeight(list, Win.Scale(26))
        TypeToSearchPanel._boxH := boxH
        TypeToSearchPanel._fonts := {Title: TypeToSearchPanel._Font(fontName, 10), Small: TypeToSearchPanel._Font(fontName, 9)
            , Border: Win.ColorToBgr(get("Border", "C8C8C8"))}
        TypeToSearchPanel._gui := g, TypeToSearchPanel._box := box, TypeToSearchPanel._list := list, TypeToSearchPanel._hint := hint
        TypeToSearchPanel._close := close, TypeToSearchPanel._more := more, TypeToSearchPanel._line := line
        TypeToSearchPanel._guiHwnd := g.Hwnd, TypeToSearchPanel._boxHwnd := box.Hwnd, TypeToSearchPanel._listHwnd := list.Hwnd
        if !TypeToSearchPanel._hooked {
            TypeToSearchPanel._hooked := true
            TypeToSearchPanel._searchTimer := () => TypeToSearchPanel._Refresh()
            TypeToSearchPanel._repaintTimer := () => (TypeToSearchPanel._iconRetries++, TypeToSearchPanel._Repaint())
            TypeToSearchPanel._closeTimer := () => TypeToSearchPanel._CloseIfInactive()
            OnMessage(0x100, (p*) => TypeToSearchPanel._OnKeyDown(p*))      ; WM_KEYDOWN: ↑ ↓ PgUp PgDn Enter Esc
            OnMessage(0x6, (p*) => TypeToSearchPanel._OnActivate(p*))       ; WM_ACTIVATE: leaving the panel closes it
        }
        g.Show("NA Hide w" w " h100")
        g.GetPos(, , , &outerH), g.GetClientPos(, , , &clientH)
        TypeToSearchPanel._frameH := outerH - clientH
        Win.SetCorner(g.Hwnd)
        Win.SetBorderColor(g.Hwnd, get("Border", "C8C8C8"))
    }

    static _Font(name, points) {
        return DllCall("CreateFontW", "Int", -Round(points * A_ScreenDPI / 72), "Int", 0, "Int", 0, "Int", 0, "Int", 400
            , "UInt", 0, "UInt", 0, "UInt", 0, "UInt", 1, "UInt", 0, "UInt", 0, "UInt", 5, "UInt", 0, "WStr", name, "Ptr")   ; DEFAULT_CHARSET, CLEARTYPE_QUALITY
    }

    ; back: bring the list's window back (Esc, ✕); otherwise Windows activates the window that was below
    static Close(back := false) {
        if !IsObject(TypeToSearchPanel._gui)
            return
        SetTimer(TypeToSearchPanel._searchTimer, 0), SetTimer(TypeToSearchPanel._repaintTimer, 0)
        window := TypeToSearchPanel._source.Window, g := TypeToSearchPanel._gui
        TypeToSearchPanel._gui := "", TypeToSearchPanel._box := "", TypeToSearchPanel._list := "", TypeToSearchPanel._hint := ""
        TypeToSearchPanel._close := "", TypeToSearchPanel._more := "", TypeToSearchPanel._line := ""
        TypeToSearchPanel._guiHwnd := 0, TypeToSearchPanel._boxHwnd := 0, TypeToSearchPanel._listHwnd := 0, TypeToSearchPanel._rows := [], TypeToSearchPanel._sel := 0
        try g.Destroy()
        if IsObject(fonts := TypeToSearchPanel._fonts) {
            DllCall("DeleteObject", "Ptr", fonts.Title), DllCall("DeleteObject", "Ptr", fonts.Small)
            TypeToSearchPanel._fonts := ""
        }
        if back
            try WinActivate("ahk_id " window)
    }

    static _SetText(text) {
        box := TypeToSearchPanel._box
        box.Value := text
        SendMessage(0xB1, StrLen(text), StrLen(text), box)                  ; EM_SETSEL: the caret after the text
    }

    ;---------------------------------------------------------------------------
    ; Rows: [{Type: "header", Text, Count} | {Type: "item", Title, Subtitle, Icon, Item, Needle} | {Type: "note", Text}]
    ;---------------------------------------------------------------------------
    static _Refresh(first := false) {
        if !TypeToSearchPanel.IsOpen()
            return
        source := TypeToSearchPanel._source, text := TypeToSearchPanel._box.Value
        rows := source.HasOwnProp("List") ? TypeToSearchPanel.ListRows(source.List, text) : TypeToSearchPanel.FolderRows(source.Folder, text)
        TypeToSearchPanel._rows := rows, TypeToSearchPanel._sel := TypeToSearchPanel.NextItem(rows, 0, 1), TypeToSearchPanel._iconRetries := 0
        list := TypeToSearchPanel._list
        list.Opt("-Redraw")
        list.Delete()
        Loop rows.Length
            list.Add()
        list.Opt("+Redraw")
        TypeToSearchPanel._Place(first)
        if TypeToSearchPanel._sel
            SendMessage(0x1013, 0, false, list)                             ; LVM_ENSUREVISIBLE: back to the top (the first group's name)
    }

    ; The folder's own items matching text (all for ""), then from DeepMinChars letters the matches in its subfolders, each at most
    ; MaxPerGroup with the group's count; folders first on ties, Chinese names by pinyin as in the search window's folder browsing
    static FolderRows(dir, text) {
        rows := [], needle := StrLower(Trim(text)), limit := TypeToSearchPanel.MaxPerGroup
        entries := FileSearchProvider.ListFolder(dir), scores := Map()
        for index, entry in entries {
            score := (needle = "") ? 100 : FuzzyMatcher.Score(needle, entry.Name) || FileSearchProvider.PinyinScore(needle, entry)
            if (score > 0)
                scores[index] := score + (entry.IsFolder ? 0.5 : 0) - index * 0.00001
        }
        if scores.Count {
            rows.Push({Type: "header", Text: I18n.T("TypePanel.ThisFolder"), Count: TypeToSearchPanel.CountText(scores.Count)})
            for index in FuzzyMatcher.TopIndexes(scores, limit)
                rows.Push(TypeToSearchPanel._FileRow(entries[index], dir, needle))
        }
        if (StrLen(needle) >= FileSearchProvider.DeepMinChars) {
            deep := FileSearchProvider.DeepMatches(dir, text, limit + 1)
            if deep.Length {
                rows.Push({Type: "header", Text: I18n.T("TypePanel.Subfolders"), Count: TypeToSearchPanel.CountText(Min(deep.Length, limit), deep.Length > limit)})
                for found in deep {
                    if (A_Index > limit)
                        break
                    SplitPath(found.Path, &name)
                    rows.Push(TypeToSearchPanel._FileRow({Name: name, Path: found.Path, IsFolder: found.IsFolder}, dir, needle))
                }
            }
        }
        if !rows.Length
            rows.Push({Type: "note", Text: I18n.T("TypePanel.NoMatch")})
        return rows
    }

    ; A file or folder: its folder below dir on the right ("2025\Q1"; nothing for dir's own items)
    static _FileRow(entry, dir, needle) {
        SplitPath(entry.Path, , &parent)
        item := ResultItem(entry.Name, parent, {Kind: entry.IsFolder ? "folder" : "file", Arg: entry.Path, Icon: entry.IsFolder ? "folder:" : entry.Path})
        return {Type: "item", Title: entry.Name, Subtitle: TypeToSearchPanel.RelativeFolder(parent, dir), Icon: item.Icon, Item: item, Needle: needle}
    }

    ; The list's rows matching text (ListSearch: by name, initials, pinyin, then the other columns), shown with those columns on the right
    static ListRows(list, text) {
        results := ListSearch.Results(list, text)
        if !results.Length
            return [{Type: "note", Text: I18n.T("TypePanel.NoMatch")}]
        rows := [{Type: "header", Text: I18n.T("TypePanel.List"), Count: TypeToSearchPanel.CountText(results.Length, results.Length >= ListSearch.MaxShown)}]
        for item in results
            rows.Push({Type: "item", Title: item.Title, Subtitle: item.Subtitle, Icon: "", Item: item, Needle: text})
        return rows
    }

    static CountText(count, more := false) => count (more ? "+" : "")

    ; "D:\Projects\2025\Q1" below "D:\Projects\" -> "2025\Q1"; dir itself -> ""; elsewhere -> the full path
    static RelativeFolder(parent, dir) {
        dir := RTrim(dir, "\")
        if (parent = dir)
            return ""
        return (InStr(parent, dir "\") = 1) ? SubStr(parent, StrLen(dir) + 2) : parent
    }

    ; The item row step rows away from row from (1-based; 0 = before the first), skipping group names and notes: the nearest in that
    ; direction, else the nearest the other way; from when there is none (and 0 for no items at all)
    static NextItem(rows, from, step) {
        if !rows.Length
            return 0
        dir := (step > 0) ? 1 : -1, target := Max(1, Min(rows.Length, from + step))
        i := target
        while (i >= 1 && i <= rows.Length) {
            if (rows[i].Type = "item")
                return i
            i += dir
        }
        i := target - dir
        while (i >= 1 && i <= rows.Length) {
            if (rows[i].Type = "item")
                return i
            i -= dir
        }
        return (from >= 1 && from <= rows.Length && rows[from].Type = "item") ? from : 0
    }

    ;---------------------------------------------------------------------------
    ; Size and place
    ;---------------------------------------------------------------------------
    ; As wide as the list, at least 320 and at most 420 (at 96 DPI)
    static PanelWidth(listW) => Max(Win.Scale(320), Min(listW, Win.Scale(420)))

    ; Where the panel goes for the list at list {Left, Top, Right, Bottom} in area, w wide, with up to wanted rows: {X, Y, Rows, Up}.
    ; Its height with n rows is chromeH + n * rowH. Right-aligned to the list; "up": its bottom on the list's bottom edge, the rows above
    ; the box; else (less room above than below) its top on the list's top edge, the rows below. up: the side chosen before ("" = choose)
    static Place(list, area, w, chromeH, rowH, wanted, up := "") {
        x := Max(area.Left, Min(list.Right - w, area.Right - w))
        bottom := Min(list.Bottom, area.Bottom), top := Max(list.Top, area.Top)
        above := bottom - area.Top, below := area.Bottom - top
        if (up = "")
            up := (chromeH + wanted * rowH <= above) || (above >= below)
        rows := Max(1, Min(wanted, ((up ? above : below) - chromeH) // rowH))
        height := chromeH + rows * rowH
        return {X: x, Y: up ? bottom - height : top, Rows: rows, Up: up}
    }

    static _Place(activate := false) {
        w := TypeToSearchPanel._width, pad := Win.Scale(10), hintH := Win.Scale(24), boxH := TypeToSearchPanel._boxH, rowH := TypeToSearchPanel._rowH
        barH := boxH + Win.Scale(16)
        rect := TypeToSearchPanel._anchorRect
        area := Win.WorkAreaAt((rect.Left + rect.Right) // 2, (rect.Top + rect.Bottom) // 2)
        chromeH := TypeToSearchPanel._frameH + hintH + 1 + barH
        place := TypeToSearchPanel.Place(rect, area, w, chromeH, rowH, Min(TypeToSearchPanel._rows.Length, TypeToSearchPanel.VisibleRows), TypeToSearchPanel._up)
        TypeToSearchPanel._up := place.Up
        listH := place.Rows * rowH
        ; up: the hint, the rows, a line, the box (at the list's bottom edge); down: the box, a line, the rows, the hint
        hintY := place.Up ? 0 : barH + 1 + listH
        listY := place.Up ? hintH : barH + 1
        lineY := place.Up ? hintH + listH : barH
        barY := place.Up ? hintH + listH + 1 : 0
        TypeToSearchPanel._hint.Move(, hintY), TypeToSearchPanel._close.Move(, hintY)
        TypeToSearchPanel._list.Move(, listY, , listH)
        TypeToSearchPanel._list.ModifyCol(1, w - (TypeToSearchPanel._rows.Length > place.Rows ? Win.Scale(20) : 0))
        TypeToSearchPanel._line.Move(, lineY)
        TypeToSearchPanel._box.Move(, barY + (barH - boxH) // 2), TypeToSearchPanel._more.Move(, barY + (barH - boxH) // 2)
        TypeToSearchPanel._gui.Show((activate ? "" : "NA ") "x" place.X " y" place.Y " w" w " h" (chromeH - TypeToSearchPanel._frameH + listH))
        if activate
            TypeToSearchPanel._box.Focus()
    }

    static _Rect(hwnd) {
        rect := Buffer(16, 0)
        return (hwnd && DllCall("IsWindowVisible", "Ptr", hwnd) && DllCall("GetWindowRect", "Ptr", hwnd, "Ptr", rect))
            ? {Left: NumGet(rect, 0, "Int"), Top: NumGet(rect, 4, "Int"), Right: NumGet(rect, 8, "Int"), Bottom: NumGet(rect, 12, "Int")} : ""
    }

    ;---------------------------------------------------------------------------
    ; Keys, clicks, the menu
    ;---------------------------------------------------------------------------
    static _OnKeyDown(wParam, lParam, msg, hwnd) {
        if !(hwnd && (hwnd = TypeToSearchPanel._boxHwnd || hwnd = TypeToSearchPanel._listHwnd))
            return
        page := TypeToSearchPanel.VisibleRows - 1
        switch wParam {
            case 0x26: TypeToSearchPanel._Move(-1)                          ; ↑
            case 0x28: TypeToSearchPanel._Move(1)                           ; ↓
            case 0x21: TypeToSearchPanel._Move(-page)                       ; PgUp
            case 0x22: TypeToSearchPanel._Move(page)                        ; PgDn
            case 0x0D: TypeToSearchPanel._Run(GetKeyState("Shift"))
            case 0x1B: TypeToSearchPanel.Close(true)
            default:   return
        }
        return 0
    }

    static _Move(step) {
        rows := TypeToSearchPanel._rows
        if !(sel := TypeToSearchPanel.NextItem(rows, TypeToSearchPanel._sel, step))
            return
        TypeToSearchPanel._sel := sel
        if (sel > 1 && rows[sel - 1].Type = "header")                       ; the group's name stays in view above its first row
            SendMessage(0x1013, sel - 2, false, TypeToSearchPanel._list)    ; LVM_ENSUREVISIBLE
        SendMessage(0x1013, sel - 1, false, TypeToSearchPanel._list)
        TypeToSearchPanel._Repaint()
    }

    static _OnClick(row) {
        if (row >= 1 && row <= TypeToSearchPanel._rows.Length && TypeToSearchPanel._rows[row].Type = "item") {
            TypeToSearchPanel._sel := row
            TypeToSearchPanel._Run(GetKeyState("Shift"))
        }
    }

    ; Enter: a list's row is selected in its list; a file or folder is shown in the Explorer window (opened when that window is gone).
    ; open (Shift+Enter): opened. The panel closes first: running brings another window to the front anyway
    static _Run(open := false) {
        rows := TypeToSearchPanel._rows, sel := TypeToSearchPanel._sel
        if !(sel >= 1 && sel <= rows.Length && rows[sel].Type = "item")
            return
        item := rows[sel].Item, source := TypeToSearchPanel._source
        TypeToSearchPanel.Close(!open && !source.HasOwnProp("List"))
        try {
            if source.HasOwnProp("List")
                return item.OnRun.Call(item)
            if (open || !ActionCatalog.ShowInWindow(item, source.Window))
                ActionCatalog.RunDefault(item)
        } catch as e {
            Logger.Error("TypeToSearchPanel: " e.Message)
        }
    }

    static _ShowMenu() {
        m := Menu()
        m.Add(I18n.T("TypePanel.OpenInSearch"), (*) => TypeToSearchPanel._OpenInSearchWindow())
        m.Add()
        m.Add(I18n.T("TypePanel.Settings"), (*) => (TypeToSearchPanel.Close(), App.OpenPreferences("Prefs.Page.TypeToSearch")))
        TypeToSearchPanel._more.GetPos(&x, &y, &w, &h)
        m.Show(x, y + h)
    }

    ; The same search in the search window, with its actions (→), marking and all
    static _OpenInSearchWindow() {
        source := TypeToSearchPanel._source, text := TypeToSearchPanel._box.Value
        TypeToSearchPanel.Close()
        if source.HasOwnProp("List")
            return SearchWindow.SearchList(source.Anchor, source.Window, text)
        SearchWindow.SearchFolder(source.Folder, source.Window, text, source.Anchor)
    }

    static _OnActivate(wParam, lParam, msg, hwnd) {
        if (hwnd && hwnd = TypeToSearchPanel._guiHwnd && (wParam & 0xFFFF) = 0)
            SetTimer(TypeToSearchPanel._closeTimer, -50)                    ; not in the message itself: the window is being deactivated
    }

    static _CloseIfInactive() {
        if (TypeToSearchPanel._guiHwnd && !WinActive("ahk_id " TypeToSearchPanel._guiHwnd))
            TypeToSearchPanel.Close()
    }

    ;---------------------------------------------------------------------------
    ; Painting (NM_CUSTOMDRAW): every row drawn here. Critical as in ResultRows.OnCustomDraw (a timer in the middle of painting)
    ;---------------------------------------------------------------------------
    static _OnCustomDraw(lParam) {
        Critical("On")
        stage := NumGet(lParam, A_PtrSize * 3, "UInt")
        if (stage = 0x1)                                                    ; CDDS_PREPAINT
            return 0x20                                                     ; CDRF_NOTIFYITEMDRAW
        if (stage != 0x10001)                                               ; CDDS_ITEMPREPAINT
            return 0
        hdc := NumGet(lParam, A_PtrSize = 8 ? 32 : 16, "Ptr")
        index := NumGet(lParam, A_PtrSize = 8 ? 56 : 36, "UPtr") + 1
        rows := TypeToSearchPanel._rows
        if (index <= rows.Length && IsObject(TypeToSearchPanel._fonts) && ResultRows.Gdi.Has("TitleColor")) {
            rect := Buffer(16, 0)                                           ; left = LVIR_BOUNDS (0)
            SendMessage(0x100E, index - 1, rect.Ptr, TypeToSearchPanel._listHwnd)   ; LVM_GETITEMRECT
            TypeToSearchPanel._PaintRow(hdc, rect, rows[index], index = TypeToSearchPanel._sel)
        }
        return 0x4                                                          ; CDRF_SKIPDEFAULT
    }

    static _PaintRow(hdc, rect, row, selected) {
        static DT_CENTER := 0x1, DT_RIGHT := 0x2, DT_VCENTER := 0x4, DT_SINGLELINE := 0x20, DT_NOPREFIX := 0x800, DT_PATH_ELLIPSIS := 0x4000, DT_END_ELLIPSIS := 0x8000
        gdi := ResultRows.Gdi, fonts := TypeToSearchPanel._fonts
        left := NumGet(rect, 0, "Int"), top := NumGet(rect, 4, "Int"), right := NumGet(rect, 8, "Int"), bottom := NumGet(rect, 12, "Int")
        pad := Win.Scale(10), line := DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX
        selected := selected && row.Type = "item"
        DllCall("FillRect", "Ptr", hdc, "Ptr", rect, "Ptr", gdi["Background"])
        if selected {
            if (SearchWindow.SelectedRadius > 0)
                Win.FillRoundRect(hdc, left + Win.Scale(4), top + 1, right - Win.Scale(4) + 1, bottom, SearchWindow.SelectedRadius, gdi["SelectedBgr"])
            else
                DllCall("FillRect", "Ptr", hdc, "Ptr", rect, "Ptr", gdi["Selected"])
        }
        DllCall("SetBkMode", "Ptr", hdc, "Int", 1)                          ; TRANSPARENT
        oldFont := DllCall("SelectObject", "Ptr", hdc, "Ptr", fonts.Small, "Ptr")
        DllCall("SetTextColor", "Ptr", hdc, "UInt", selected ? gdi["SelectedSubtitleColor"] : gdi["SubtitleColor"])
        if (row.Type = "header") {                                          ; the group's name in gray, its count in a rounded box on the right
            badgeW := ResultRows.TextWidth(hdc, row.Count) + Win.Scale(10), badgeH := Min(bottom - top - Win.Scale(8), Win.Scale(18))
            badgeX := right - pad - badgeW, badgeY := top + (bottom - top - badgeH) // 2
            pen := DllCall("CreatePen", "Int", 0, "Int", 1, "UInt", fonts.Border, "Ptr")
            oldPen := DllCall("SelectObject", "Ptr", hdc, "Ptr", pen, "Ptr")
            oldBrush := DllCall("SelectObject", "Ptr", hdc, "Ptr", DllCall("GetStockObject", "Int", 5, "Ptr"), "Ptr")   ; NULL_BRUSH
            DllCall("RoundRect", "Ptr", hdc, "Int", badgeX, "Int", badgeY, "Int", badgeX + badgeW, "Int", badgeY + badgeH, "Int", Win.Scale(6), "Int", Win.Scale(6))
            DllCall("SelectObject", "Ptr", hdc, "Ptr", oldBrush), DllCall("SelectObject", "Ptr", hdc, "Ptr", oldPen), DllCall("DeleteObject", "Ptr", pen)
            ResultRows.DrawText(hdc, row.Count, badgeX, badgeY, badgeX + badgeW, badgeY + badgeH, line | DT_CENTER)
            ResultRows.DrawText(hdc, row.Text, left + pad, top, badgeX - pad, bottom, line | DT_END_ELLIPSIS)
        } else if (row.Type = "note") {
            ResultRows.DrawText(hdc, row.Text, left + pad, top, right - pad, bottom, line | DT_END_ELLIPSIS)
        } else {
            iconSize := Win.Scale(16), x := left + pad + Win.Scale(4)
            if (row.Icon != "") {
                if (hIcon := IconCache.Get(row.Icon))
                    DllCall("DrawIconEx", "Ptr", hdc, "Int", x, "Int", top + (bottom - top - iconSize) // 2, "Ptr", hIcon, "Int", iconSize, "Int", iconSize, "UInt", 0, "Ptr", 0, "UInt", 3)
                else if (TypeToSearchPanel._iconRetries < 20)               ; loading in the background (IconCache repaints only the search window)
                    SetTimer(TypeToSearchPanel._repaintTimer, -150)
            }
            x += iconSize + Win.Scale(8), textRight := right - pad
            if (row.Subtitle != "") {                                       ; the folder below the searched one, or the list's other columns, on the right
                subW := Min(ResultRows.TextWidth(hdc, row.Subtitle), (textRight - x) * 45 // 100)
                ResultRows.DrawText(hdc, row.Subtitle, textRight - subW, top, textRight, bottom
                    , line | DT_RIGHT | (row.Item.Kind = "text" ? DT_END_ELLIPSIS : DT_PATH_ELLIPSIS))
                textRight -= subW + Win.Scale(12)
            }
            if !row.HasOwnProp("Ranges") {                                  ; once per row: a list can have 1000
                row.Ranges := []
                try row.Ranges := FuzzyMatcher.MatchRanges(row.Needle, row.Title)
            }
            DllCall("SelectObject", "Ptr", hdc, "Ptr", fonts.Title)
            ResultRows.DrawTitle(hdc, row.Title, row.Ranges, x, top, textRight, bottom, line, selected)
        }
        DllCall("SelectObject", "Ptr", hdc, "Ptr", oldFont)
    }

    static _Repaint() {
        if TypeToSearchPanel._listHwnd
            DllCall("InvalidateRect", "Ptr", TypeToSearchPanel._listHwnd, "Ptr", 0, "Int", false)
    }
}
