;===============================================================================
; QuickSwitchPanel.ahk - Quick Switch's folder panel below open / save dialogs (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The search box + folder list attached below a file dialog: building, drawing (NM_CUSTOMDRAW, ALTRun's theme colors),
; placing it next to the dialog, searching (the list first, then Everything / the built-in index) and its keys.
; Part of QuickSwitch (Src\Extensions\QuickSwitch.ahk), which shows and hides it as dialogs come and go.
;
; Usage:
;   QuickSwitchPanel._UpdatePanel(dialog) / HidePanel()     from QuickSwitch's window watching
;   QuickSwitchPanel.JumpTo(folder)                          jump the dialog the panel belongs to
;===============================================================================

class QuickSwitchPanel {
    static _panel := "", _panelFor := 0, _panelFolders := [], _panelPos := ""
    static _panelFrame := ""                                                ; the dialog's frame the panel was last placed by ("x,y,w,h"; see QuickSwitch._CheckForeground)

    ;---------------------------------------------------------------------------
    ; The folder panel (like Listary's Quick Switch window): attached below the dialog, as wide as it;
    ; the search box on top (filters the list first, then finds folders and files with Everything / the built-in index), the list below.
    ; Clicking an item or Enter in the search box jumps there (files: see PickFile); Esc goes back to the dialog
    ;---------------------------------------------------------------------------
    static _UpdatePanel(dialog) {
        if !dialog
            return QuickSwitchPanel.HidePanel()
        if (dialog != QuickSwitchPanel._panelFor) {                              ; a new dialog, or back from another window: list the folders again
            if !QuickSwitch._PanelEnabled()
                return QuickSwitchPanel.HidePanel()
            QuickSwitchPanel._BuildPanel(dialog)
        }
        QuickSwitchPanel._PlacePanel(dialog)
    }

    static _panelGen := 0                                                   ; counts the panels hidden: a placing that sees it change stops (see _PlacePanel)
    ; Hidden, not destroyed: the window and its controls are kept (_spare) and shown again for the next dialog, without building them
    ; again (50 ~ 140 ms on Windows CI, each time a dialog came to the front). Built anew when what they were built with changed (BuildKey)
    static _spare := ""
    static HidePanel() {
        QuickSwitchPanel._panelGen++
        if IsObject(panel := QuickSwitchPanel._panel) {
            QuickSwitchPanel._DestroySpare()
            try {
                if !(IsObject(QuickSwitchPanel._panelSearch) && IsObject(QuickSwitchPanel._panelList))   ; not a whole panel: not kept
                    throw Error("no controls")
                panel.Hide()
                QuickSwitchPanel._spare := {Gui: panel, List: QuickSwitchPanel._panelList, Search: QuickSwitchPanel._panelSearch, Line: QuickSwitchPanel._panelLine
                    , Star: QuickSwitchPanel._panelStar, Icon: QuickSwitchPanel._panelIcon, Colors: QuickSwitchPanel._panelColors, Width: QuickSwitchPanel._panelWidth
                    , ListY: QuickSwitchPanel._listY, FrameH: QuickSwitchPanel._frameH, BarH: QuickSwitchPanel._barHeight, RowTop: QuickSwitchPanel._rowTop
                    , RowH: QuickSwitchPanel._rowHeight, Key: QuickSwitchPanel._panelKey}
            } catch
                try panel.Destroy()
        }
        QuickSwitchPanel._panel := "", QuickSwitchPanel._panelFor := 0, QuickSwitchPanel._panelPos := "", QuickSwitchPanel._panelRows := -1, QuickSwitchPanel._panelFrame := ""
        QuickSwitchPanel._panelSearch := "", QuickSwitchPanel._panelList := "", QuickSwitchPanel._panelLine := "", QuickSwitchPanel._panelStar := "", QuickSwitchPanel._panelIcon := ""   ; kept in _spare only: a late timer or event finds no panel
        QuickSwitchPanel._searchHwnd := 0, QuickSwitchPanel._listHwnd := 0
    }

    static _DestroySpare() {
        if IsObject(spare := QuickSwitchPanel._spare)
            try spare.Gui.Destroy()
        QuickSwitchPanel._spare := ""
    }

    ; What the panel's window was built with: a kept one is used again only while this is the same (theme, fonts, language, DPI)
    static _panelKey := ""
    static BuildKey() {
        key := A_ScreenDPI "|" QuickSwitchPanel._FontName() "|" NavIcons.FontName() "|" I18n.T("QuickSwitch.FavoritesButton")
        for name, value in QuickSwitchPanel.PanelColors().OwnProps()
            key .= "|" name "=" value
        return key
    }

    ; The search box's gray cue text: what it searches, and the hotkey that puts the caret there
    static _CueText() {
        hint := (QuickSwitch.Options.Has("MenuHotkey") && QuickSwitch.Options["MenuHotkey"] != "") ? "  (" Win.HotkeyLabel(QuickSwitch.Options["MenuHotkey"]) ")" : ""
        return " " I18n.T(QuickSwitch._SearchesFiles(QuickSwitchPanel._panelFor) ? "QuickSwitch.SearchCue" : "QuickSwitch.SearchCueFolders") hint
    }

    static _SetCue(search) => DllCall("SendMessage", "Ptr", search.Hwnd, "UInt", 0x1501, "Ptr", 1, "WStr", QuickSwitchPanel._CueText())   ; EM_SETCUEBANNER

    static PanelRows := 8

    static _BuildPanel(dialog) {
        QuickSwitchPanel.HidePanel()
        QuickSwitchPanel._panelFor := dialog
        QuickSwitchPanel._panelBase := QuickSwitchPanel._Folders(dialog), QuickSwitchPanel._listedFor := ""
        rect := QuickSwitchPanel._FrameRect(dialog)
        width := IsObject(rect) ? QuickSwitchPanel._PanelWidthAt(rect) : QuickSwitchPanel.PanelWidthFor(600)
        key := QuickSwitchPanel.BuildKey()
        if (IsObject(spare := QuickSwitchPanel._spare) && spare.Key = key && IsObject(spare.Search) && DllCall("IsWindow", "Ptr", spare.Gui.Hwnd)) {   ; the window kept from before
            QuickSwitchPanel._spare := ""
            QuickSwitchPanel._panel := spare.Gui, QuickSwitchPanel._panelList := spare.List, QuickSwitchPanel._panelSearch := spare.Search, QuickSwitchPanel._panelLine := spare.Line
            QuickSwitchPanel._panelStar := spare.Star, QuickSwitchPanel._panelIcon := spare.Icon, QuickSwitchPanel._panelColors := spare.Colors, QuickSwitchPanel._panelWidth := spare.Width
            QuickSwitchPanel._listY := spare.ListY, QuickSwitchPanel._frameH := spare.FrameH, QuickSwitchPanel._barHeight := spare.BarH
            QuickSwitchPanel._rowTop := spare.RowTop, QuickSwitchPanel._rowHeight := spare.RowH, QuickSwitchPanel._panelKey := key
            QuickSwitchPanel._searchHwnd := spare.Search.Hwnd, QuickSwitchPanel._listHwnd := spare.List.Hwnd
            if (spare.Search.Value != "")                                   ; typed for the last dialog: an empty box for this one
                spare.Search.Value := ""
            QuickSwitchPanel._SetCue(spare.Search)
            QuickSwitchPanel._SizeControls(width)
            QuickSwitchPanel._FinishPanel()
            return
        }
        QuickSwitchPanel._DestroySpare()
        colors := QuickSwitchPanel.PanelColors()                                 ; follows ALTRun's theme (light / dark...)
        ; -DPIScale: the panel is as wide as the dialog, in the dialog's real pixels; the row height is measured in pixels too. Letting AHK scale by DPI again
        ; would make the panel half again as wide as the dialog at 150%, with an empty area below. Fixed margins are converted with Win.Scale
        panel := Gui("-Caption +ToolWindow +AlwaysOnTop +Border -DPIScale", "ALTRun Quick Switch")
        panel.MarginX := 0, panel.MarginY := 0, panel.BackColor := colors.Background
        panel.SetFont("s10 c" colors.Text, QuickSwitchPanel._FontName())
        search := panel.AddEdit("x" QuickSwitchPanel.SearchX() " y" Win.Scale(8) " w" QuickSwitchPanel.SearchWidth(width) " r1 -Multi -E0x200 Background" colors.Background)
        search.GetPos(, &searchY, , &searchH)
        icon := ""
        if (NavIcons.FontName() != "") {                                    ; the magnifier left of the box, in the icon font (as Preferences' page list): follows the theme's colors
            panel.SetFont("s10 c" colors.Subtitle, NavIcons.FontName())
            icon := panel.AddText("x" Win.Scale(10) " y" searchY " w" QuickSwitchPanel.IconSize() " h" searchH " Center Background" colors.Background, Chr(0xE721))
            icon.Move(, Round(QuickSwitchPanel.TextMiddle(search) - QuickSwitchPanel.GlyphMiddle(icon, 0xE721)))
            icon.OnEvent("Click", (*) => search.Focus())
            panel.SetFont("s10 c" colors.Text, QuickSwitchPanel._FontName())
        }
        star := panel.AddPicture("x" QuickSwitchPanel.StarX(width) " y" (searchY + (searchH - QuickSwitchPanel.StarSize()) // 2) " w" QuickSwitchPanel.StarSize() " h" QuickSwitchPanel.StarSize() " Icon44", "shell32.dll")
        star.OnEvent("Click", (*) => QuickSwitchFavorites.ShowFavoritesMenu())       ; the favorite folders (like the favorites button of Listary's Quick Switch window)
        star.Move(, Round(QuickSwitchPanel.TextMiddle(search) - QuickSwitchPanel.InkMiddle(star)))   ; the star's ink sits low in its icon
        Win.AddTooltip(star.Hwnd, I18n.T("QuickSwitch.FavoritesButton") "  (Alt+↓, F4)")
        QuickSwitchPanel._SetCue(search)
        search.OnEvent("Change", (*) => SetTimer(QuickSwitchPanel._searchTimer, -QuickSwitchPanel.SearchDelay))
        QuickSwitchPanel._barHeight := searchY + searchH + searchY               ; the panel shown as only its search box (see PanelLayout), client height
        line := panel.AddText("x0 y+" Win.Scale(6) " w" width " h1 Background" colors.Separator)   ; separator between the search box and the list
        panel.SetFont("s9 c" colors.Text)
        list := panel.AddListView("x0 y+" Win.Scale(2) " w" width " h100 -Hdr -Multi -E0x200 +LV0x10400 Background" colors.Background, ["Name", "Folder", "From"])   ; 0x400 = the full path on hover when it is too long
        icons := IL_Create(3)
        IL_Add(icons, "shell32.dll", 4)                                     ; 1 = folder
        IL_Add(icons, "shell32.dll", 1)                                     ; 2 = file
        IL_Add(icons, "shell32.dll", 44)                                    ; 3 = favorite folder (the star)
        list.SetImageList(icons)
        Win.KeepClicks(list)
        list.OnEvent("Click", (ctrl, row) => QuickSwitchPanel._PanelJump(row))
        list.OnEvent("ContextMenu", (ctrl, row, *) => QuickSwitchFavorites._ShowRowMenu(row))
        list.OnNotify(-12, (ctrl, lParam) => QuickSwitchPanel._OnCustomDraw(lParam))   ; NM_CUSTOMDRAW: the selected row and gray text in the theme's colors
        list.Add("Icon1", "X")                                              ; the row height can only be measured with one row in (LVM_APPROXIMATEVIEWRECT)
        QuickSwitchPanel._rowTop := SendMessage(0x1040, 1, 0, list) >> 16
        QuickSwitchPanel._rowHeight := (SendMessage(0x1040, 2, 0, list) >> 16) - QuickSwitchPanel._rowTop
        list.Delete()
        list.GetPos(, &listY)
        panel.Show("NA Hide w" width " h100")                               ; the border around the client area: the panel's height for a number of rows
        panel.GetPos(, , , &outerH), panel.GetClientPos(, , , &clientH)
        QuickSwitchPanel._listY := listY, QuickSwitchPanel._frameH := outerH - clientH, QuickSwitchPanel._panelRows := -1
        QuickSwitchPanel._panel := panel, QuickSwitchPanel._panelList := list, QuickSwitchPanel._panelSearch := search, QuickSwitchPanel._panelWidth := width
        QuickSwitchPanel._panelLine := line, QuickSwitchPanel._panelColors := colors, QuickSwitchPanel._panelStar := star, QuickSwitchPanel._panelIcon := icon
        QuickSwitchPanel._searchHwnd := search.Hwnd, QuickSwitchPanel._listHwnd := list.Hwnd, QuickSwitchPanel._panelKey := key
        if colors.Dark
            try DllCall("uxtheme\SetWindowTheme", "Ptr", list.Hwnd, "Str", "DarkMode_Explorer", "Ptr", 0)   ; dark theme: dark scroll bars and selected row too
        try DllCall("dwmapi\DwmSetWindowAttribute", "Ptr", panel.Hwnd, "UInt", 33, "Int*", 3, "UInt", 4)   ; Win11: small rounded corners
        QuickSwitchPanel._FinishPanel()
    }

    static _FinishPanel() {
        QuickSwitchPanel._ShowFolders(QuickSwitchPanel._panelBase)
        if (QuickSwitch._placeTimer != "")
            SetTimer(QuickSwitch._placeTimer, -500)                         ; once more: some dialogs move or resize themselves right after they are shown
    }

    ; The folders to list (MenuFolders): those read for the last panel at once, then read again once the panel is shown (_RefreshFolders).
    ; Reading them (Explorer, TC, Arke, ZSDesk, the recent items) took 10 ~ 40 ms on Windows CI, more with many windows; Opus only then
    ; (it runs dopusrt). The first time they are read here, without Opus
    static _folderCache := "", _foldersMs := 0                              ; _foldersMs: the reading here (debug log, see QuickSwitch._Check)
    static _Folders(dialog) {
        start := Logger.Ms(), cached := IsObject(QuickSwitchPanel._folderCache)
        if !cached
            QuickSwitchPanel._folderCache := QuickSwitchFavorites.MenuFolders(false)
        QuickSwitchPanel._foldersMs := Logger.Ms() - start
        if (cached || WinExist("ahk_class dopus.lister"))
            SetTimer(QuickSwitchPanel._RefreshFolders.Bind(QuickSwitchPanel, dialog), -1)
        return QuickSwitchPanel._folderCache
    }

    ; The folders read again for the panel shown for dialog; the list changes only if they did, and not while searching
    static _RefreshFolders(dialog) {
        if (QuickSwitchPanel._panelFor != dialog || !IsObject(QuickSwitchPanel._panelList))
            return
        folders := QuickSwitchPanel._folderCache := QuickSwitchFavorites.MenuFolders(WinExist("ahk_class dopus.lister") != 0)
        if (QuickSwitchPanel._panelFor != dialog || !IsObject(QuickSwitchPanel._panelSearch))   ; hidden while reading
            return
        same := QuickSwitchPanel.FoldersKey(folders) = QuickSwitchPanel.FoldersKey(QuickSwitchPanel._panelBase)
        QuickSwitchPanel._panelBase := folders
        if (!same && QuickSwitchPanel._panelSearch.Value = "")
            QuickSwitchPanel._ShowFolders(folders)
    }

    static FoldersKey(folders) {
        key := ""
        for entry in folders
            key .= entry.Path "|" (entry.HasOwnProp("Group") ? entry.Group : "") "|" (entry.HasOwnProp("Tag") ? entry.Tag : "") "`n"   ; (as RowIcon: lists made elsewhere may lack them)
        return key
    }

    static _searchHwnd := 0, _listHwnd := 0, _panelColors := "", _panelBase := [], _panelList := "", _panelSearch := "", _panelLine := "", _panelStar := "", _panelIcon := "", _panelWidth := 600, _rowTop := 20, _rowHeight := 18
    static _listY := 40, _frameH := 2, _barHeight := 40, _panelRows := -1

    ; The search icon, the search box and the ☆ button right of it (real pixels): the box starts a gap after the icon (no icon font, e.g.
    ; Wine: no icon, the box at the margin) and ends a gap before the button, the button keeps the box's right margin
    static StarSize() => Win.Scale(20)
    static IconSize() => Win.Scale(16)
    static StarX(width) => width - Win.Scale(10) - QuickSwitchPanel.StarSize()
    static SearchX() => Win.Scale(10) + (NavIcons.FontName() != "" ? QuickSwitchPanel.IconSize() + Win.Scale(6) : 0)
    static SearchWidth(width) => QuickSwitchPanel.StarX(width) - Win.Scale(8) - QuickSwitchPanel.SearchX()

    ; The magnifier and the star are placed by their ink, on the middle of the search text's capitals (panel pixels). Centered in the
    ; box instead, both sat 2-3 px below the text (Windows CI screenshot): the edit draws its text at the top of its formatting rect,
    ; the icon font places its glyph differently in the line than Segoe UI, and shell32's star sits low in its icon
    static TextMiddle(search) {
        search.GetPos(, &editY)
        rect := Buffer(16, 0), SendMessage(0xB2, 0, rect.Ptr, search)          ; EM_GETRECT: where the edit draws its text
        return editY + NumGet(rect, 4, "Int") + QuickSwitchPanel.GlyphMiddle(search, Ord("H"))
    }

    ; The middle of a picture control's icon's ink below its top (the rows with alpha), half its height for an icon without alpha
    static InkMiddle(pic) {
        pic.GetPos(, , , &h)
        info := Buffer(8 + A_PtrSize * 3, 0)                                 ; ICONINFO
        if !DllCall("GetIconInfo", "Ptr", SendMessage(0x173, 1, 0, pic), "Ptr", info)   ; STM_GETIMAGE, IMAGE_ICON
            return h / 2
        mask := NumGet(info, A_PtrSize = 8 ? 16 : 12, "Ptr"), color := NumGet(info, A_PtrSize = 8 ? 24 : 16, "Ptr")
        bm := Buffer(A_PtrSize = 8 ? 32 : 24, 0), DllCall("GetObject", "Ptr", color, "Int", bm.Size, "Ptr", bm)
        w := NumGet(bm, 4, "Int"), rows := NumGet(bm, 8, "Int")
        bmi := Buffer(40, 0), NumPut("UInt", 40, "Int", w, "Int", -rows, "UShort", 1, "UShort", 32, bmi)   ; BITMAPINFOHEADER, top-down 32 bpp
        bits := Buffer(w * rows * 4, 0), hdc := DllCall("GetDC", "Ptr", 0, "Ptr")
        DllCall("GetDIBits", "Ptr", hdc, "Ptr", color, "UInt", 0, "UInt", rows, "Ptr", bits, "Ptr", bmi, "UInt", 0)
        DllCall("ReleaseDC", "Ptr", 0, "Ptr", hdc), DllCall("DeleteObject", "Ptr", mask), DllCall("DeleteObject", "Ptr", color)
        top := -1, bottom := -1
        Loop rows {
            y := A_Index - 1
            Loop w
                if NumGet(bits, (y * w + A_Index - 1) * 4 + 3, "UChar") {
                    top := (top < 0) ? y : top, bottom := y
                    break
                }
        }
        return (top < 0) ? h / 2 : (top + bottom + 1) / 2 * h / rows
    }

    ; The middle of a character's ink below the top of the line, in the control's font (pixels): ascent - the ink's top above the
    ; baseline + half its height (GetGlyphOutline's metrics). Half the line height if Windows can't tell
    static GlyphMiddle(ctrl, char) {
        hdc := DllCall("GetDC", "Ptr", ctrl.Hwnd, "Ptr")
        old := DllCall("SelectObject", "Ptr", hdc, "Ptr", SendMessage(0x31, 0, 0, ctrl), "Ptr")   ; WM_GETFONT
        tm := Buffer(60, 0), DllCall("GetTextMetricsW", "Ptr", hdc, "Ptr", tm)
        gm := Buffer(20, 0), mat := Buffer(16, 0)
        NumPut("UShort", 0, "Short", 1, "UShort", 0, "Short", 0, "UShort", 0, "Short", 0, "UShort", 0, "Short", 1, mat)   ; MAT2: the identity
        found := DllCall("GetGlyphOutlineW", "Ptr", hdc, "UInt", char, "UInt", 0, "Ptr", gm, "UInt", 0, "Ptr", 0, "Ptr", mat, "UInt") != 0xFFFFFFFF   ; GGO_METRICS
        DllCall("SelectObject", "Ptr", hdc, "Ptr", old), DllCall("ReleaseDC", "Ptr", ctrl.Hwnd, "Ptr", hdc)
        return found ? NumGet(tm, 4, "Int") - NumGet(gm, 12, "Int") + NumGet(gm, 4, "UInt") / 2 : NumGet(tm, 0, "Int") / 2   ; tmAscent, gmptGlyphOrigin.y, gmBlackBoxY / tmHeight
    }

    ; Panel width = dialog width, at least 420 (converted by DPI) and at most maxWidth (the work area of the dialog's monitor); all real pixels
    static PanelWidthFor(dialogWidth, maxWidth := 0) => Max(Win.Scale(420), maxWidth > 0 ? Min(dialogWidth, maxWidth) : dialogWidth)

    static _PanelWidthAt(rect) {
        area := Win.WorkAreaAt(rect.X + rect.W // 2, rect.Y + rect.H // 2)
        return QuickSwitchPanel.PanelWidthFor(rect.W, area.Right - area.Left)
    }

    ; The panel's colors: background / text / separator colors of ALTRun's current theme; light while no theme is loaded yet
    static PanelColors() {
        get(key, fallback) => ((value := ThemeManager.Get(key)) != "") ? value : fallback
        background := get("Background", "FFFFFF")
        return {Background: background, Text: get("Title", "1F1F1F"), Subtitle: get("Subtitle", "737373"), Separator: get("Separator", "E4E4E4")
              , Selected: get("SelectedBackground", "DDE7F6"), SelectedText: get("SelectedTitle", "000000"), SelectedSubtitle: get("SelectedSubtitle", "4A5568")
              , Dark: QuickSwitchPanel.IsDarkColor(background)}
    }

    ; "RRGGBB" -> a Windows COLORREF (0x00BBGGRR)
    static ColorRef(hex) {
        value := Integer("0x" hex)
        return ((value & 0xFF) << 16) | (value & 0xFF00) | ((value >> 16) & 0xFF)
    }

    ; Each cell sets its own colors: the selected row in the theme's selection color, paths and sources in gray (NMLVCUSTOMDRAW)
    static _OnCustomDraw(lParam) {
        static CDDS_PREPAINT := 0x1, CDDS_ITEMPREPAINT := 0x10001, CDDS_SUBITEMPREPAINT := 0x30001
        static CDRF_NEWFONT := 0x2, CDRF_NOTIFYITEMDRAW := 0x20, CDRF_NOTIFYSUBITEMDRAW := 0x20
        x64 := (A_PtrSize = 8)
        stage := NumGet(lParam, A_PtrSize * 3, "UInt")
        if (stage = CDDS_PREPAINT)
            return CDRF_NOTIFYITEMDRAW
        if (stage = CDDS_ITEMPREPAINT)
            return CDRF_NOTIFYSUBITEMDRAW
        if (stage != CDDS_SUBITEMPREPAINT)
            return 0
        colors := QuickSwitchPanel._panelColors
        row := NumGet(lParam, x64 ? 56 : 36, "UPtr")
        column := NumGet(lParam, x64 ? 88 : 56, "Int")
        selected := SendMessage(0x102C, row, 0x2, QuickSwitchPanel._panelList) & 0x2   ; LVM_GETITEMSTATE / LVIS_SELECTED
        stateOffset := x64 ? 64 : 40
        NumPut("UInt", NumGet(lParam, stateOffset, "UInt") & ~0x11, lParam, stateOffset)   ; remove CDIS_SELECTED / CDIS_FOCUS so the system's blue highlight isn't drawn
        text := selected ? (column ? colors.SelectedSubtitle : colors.SelectedText) : (column ? colors.Subtitle : colors.Text)
        NumPut("UInt", QuickSwitchPanel.ColorRef(text), lParam, x64 ? 80 : 48)
        NumPut("UInt", QuickSwitchPanel.ColorRef(selected ? colors.Selected : colors.Background), lParam, x64 ? 84 : 52)
        return CDRF_NEWFONT
    }

    static IsDarkColor(hex) => ThemeManager.IsDarkColor(hex)

    static _FontName() {
        try return ThemeManager.FontName()
        return "Segoe UI"
    }

    ; the dialog's width changed, or the panel goes onto / leaves its title bar: the panel follows
    static _ResizePanel(width) {
        if (width = QuickSwitchPanel._panelWidth)
            return
        QuickSwitchPanel._SizeControls(width)
        QuickSwitchPanel._ShowFolders(QuickSwitchPanel._panelFolders)                ; Recomputes the column widths and adjusts the panel's size and position
    }

    static _SizeControls(width) {
        if (width = QuickSwitchPanel._panelWidth)
            return
        QuickSwitchPanel._panelWidth := width
        QuickSwitchPanel._panelSearch.Move(, , QuickSwitchPanel.SearchWidth(width))
        QuickSwitchPanel._panelStar.Move(QuickSwitchPanel.StarX(width))
        QuickSwitchPanel._panelLine.Move(, , width)
        QuickSwitchPanel._panelList.Move(, , width)
    }
    static _searchTimer := () => QuickSwitchPanel._CatchUp(), SearchDelay := 150

    static ColumnsWidth(list) {
        total := 0
        loop 3
            total += SendMessage(0x101D, A_Index - 1, 0, list)            ; LVM_GETCOLUMNWIDTH
        return total
    }

    static ClientWidth(list) {
        rect := Buffer(16)
        DllCall("GetClientRect", "Ptr", list.Hwnd, "Ptr", rect)
        return NumGet(rect, 8, "Int")
    }

    ; Runs work on the panel's controls. Another thread can hide the panel meanwhile (see _PlacePanel): an error then is that and nothing
    ; else, not passed on (#1010: hidden while the folders were listed again after a jump; what hid it there isn't known)
    static _UntilHidden(work) {
        gen := QuickSwitchPanel._panelGen
        try work()
        catch as e {
            if (gen = QuickSwitchPanel._panelGen)                           ; still the same panel: a real error
                throw e
        }
    }

    ; List: folder name | full path | source (TC / Explorer / recent / search)
    static _ShowFolders(folders) => QuickSwitchPanel._UntilHidden(() => QuickSwitchPanel._ListFolders(folders))

    static _ListFolders(folders) {
        list := QuickSwitchPanel._panelList, gen := QuickSwitchPanel._panelGen
        if !IsObject(list)
            return
        QuickSwitchPanel._panelFolders := folders
        list.Opt("-Redraw")
        list.Delete()
        for entry in folders {
            row := entry.HasOwnProp("Hint") ? ["Icon1", "", entry.Text, ""]  ; the hint row: its text in the wide column
                : ["Icon" QuickSwitchPanel.RowIcon(entry), QuickSwitchPanel.FolderName(entry.Path), entry.Path, entry.Tag]
            if (gen != QuickSwitchPanel._panelGen)                          ; the same list may already show another dialog's folders (_spare)
                return
            list.Add(row*)
        }
        if folders.Length
            list.Modify(1, "Select Focus")
        list.Opt("+Redraw")
        layout := QuickSwitchPanel._Layout(QuickSwitchPanel._FrameRect(QuickSwitchPanel._panelFor))
        if (gen != QuickSwitchPanel._panelGen)
            return
        QuickSwitchPanel._SizeList(layout ? layout.Rows : QuickSwitchPanel.WantedRows(folders.Length))
        if (gen != QuickSwitchPanel._panelGen)
            return
        if DllCall("IsWindowVisible", "Ptr", QuickSwitchPanel._panel.Hwnd) {     ; The search results changed: adjust the size and position again
            QuickSwitchPanel._panelPos := ""
            QuickSwitchPanel._PlacePanel(QuickSwitchPanel._panelFor)
        }
    }

    ; The list's height for this many rows (0 = the panel shows only its search box), and the column widths that go with it
    static _SizeList(rows) {
        list := QuickSwitchPanel._panelList, folders := QuickSwitchPanel._panelFolders
        QuickSwitchPanel._panelRows := rows, QuickSwitchPanel._panelPos := ""
        list.Visible := QuickSwitchPanel._panelLine.Visible := rows > 0
        if !rows
            return
        list.ModifyCol(3, "Auto"), list.ModifyCol(1, "Auto")
        nameW := Max(Min(SendMessage(0x101D, 0, 0, list), QuickSwitchPanel._panelWidth // 3), Win.Scale(120))   ; LVM_GETCOLUMNWIDTH
        list.ModifyCol(1, nameW)
        list.ModifyCol(2, QuickSwitchPanel._panelWidth - nameW - SendMessage(0x101D, 2, 0, list) - Win.Scale(folders.Length > rows ? 22 : 4))
        list.Move(, , , QuickSwitchPanel.ListHeight(rows))
        list.ModifyCol(3, "AutoHdr")                                        ; the last column fills to the right so the selected row's color spans the row; computed after the height is set (with a scroll bar where needed), so no horizontal scroll bar appears
        ; The last column is never narrower than its (hidden) header text: with no rows, or only short tags, it can stick out
        ; past the right edge and bring up a horizontal scrollbar. Take the difference off the path column
        if (over := QuickSwitchPanel.ColumnsWidth(list) - QuickSwitchPanel.ClientWidth(list)) > 0
            list.ModifyCol(2, Max(0, SendMessage(0x101D, 1, 0, list) - over))
        if (row := list.GetNext(0, "F"))
            list.Modify(row, "Vis")                                         ; fewer rows: the selected one stays in view
    }

    static ListHeight(rows) => QuickSwitchPanel._rowTop + (rows - 1) * QuickSwitchPanel._rowHeight + Win.Scale(4)

    ; The height follows the content: 3 ~ PanelRows rows
    static WantedRows(count) => Max(QuickSwitchPanel.MinRows, Min(count, QuickSwitchPanel.PanelRows))
    static MinRows := 3

    ; The row's icon in the panel's image list: 1 folder, 2 file, 3 favorite folder (a star, so favorites stand out)
    static RowIcon(entry) => (entry.HasOwnProp("IsFile") && entry.IsFile) ? 2 : (entry.HasOwnProp("Group") && entry.Group = "favorite") ? 3 : 1

    ; "D:\Projects\Tower" -> "Tower"; drive roots show as "D:\"
    static FolderName(folder) {
        trimmed := RTrim(folder, "\")
        if TextTools.Match(trimmed, "^[A-Za-z]:$")
            return trimmed "\"
        SplitPath(trimmed, &name)
        return (name != "") ? name : folder
    }

    ; The text in the search box: filter the list and the favorite folders first (paths containing every word), then add the folders and files
    ; found (Everything or the built-in index, at most 30). The favorites aren't in the list itself (they are in the ☆ menu), only in searches
    static _SearchPanel() {
        if !IsObject(QuickSwitchPanel._panelSearch)
            return
        text := QuickSwitchPanel._panelSearch.Value, term := Trim(text)
        if (term = "") {
            QuickSwitchPanel._listedFor := text
            return QuickSwitchPanel._ShowFolders(QuickSwitchPanel._panelBase)
        }
        found := QuickSwitchPanel.FilterFolders(QuickSwitchPanel.SearchBase(QuickSwitchPanel._panelBase), term, QuickSwitchPanel._FindItems(term))
        if (!found.Length && !QuickSwitchPanel._EverythingInUse())
            found.Push(QuickSwitchPanel.IndexHint(AppSettings.Feature("FileSearch")["ScopeFolders"]))
        if !(IsObject(QuickSwitchPanel._panelSearch) && QuickSwitchPanel._panelSearch.Value == text)
            return                                                          ; typed on, or hidden, while Everything was asked
        QuickSwitchPanel._listedFor := text
        QuickSwitchPanel._ShowFolders(found)
    }

    ; Searches for the text typed, unless the list is that text's already (a row chosen in it stays chosen): SearchDelay after the last key, and
    ; before a key that uses the list (Enter, ↑ ↓), as Enter right after typing jumped to the first folder listed before. Returns whether the
    ; list can be used: false when the text changed again or the panel was hidden meanwhile, or when the key came (a held Enter
    ; repeats) while the one before is still searching
    static _listedFor := "", _catchingUp := false
    static _CatchUp() {
        if (QuickSwitchPanel._catchingUp || !IsObject(QuickSwitchPanel._panelSearch))
            return false
        text := QuickSwitchPanel._panelSearch.Value
        if (text == QuickSwitchPanel._listedFor)
            return true
        QuickSwitchPanel._catchingUp := true
        try QuickSwitchPanel._SearchPanel()
        finally QuickSwitchPanel._catchingUp := false
        if !IsObject(QuickSwitchPanel._panelSearch)
            return false
        if (QuickSwitchPanel._panelSearch.Value == text)
            return true
        SetTimer(QuickSwitchPanel._searchTimer, -QuickSwitchPanel.SearchDelay)   ; typed on: its own timer may have come while this one searched
        return false
    }

    static _EverythingInUse() => AppSettings.Feature("FileSearch")["UseEverything"] && Everything.IsRunning()

    ; The row shown when a search finds nothing and Everything isn't used: the built-in index covers only the ScopeFolders, so the
    ; folder looked for may simply be outside it. Choosing the row (click or Enter) opens Preferences -> File Search to add folders
    static IndexHint(scopeFolders) {
        names := "", count := 0
        for folder in scopeFolders {
            if ((resolved := RTrim(Path.Resolve(folder), "\")) = "")
                continue
            if (++count <= 4)
                names .= (names = "" ? "" : ", ") QuickSwitchPanel.FolderName(resolved)
        }
        if (count > 4)
            names .= ", ..."
        return {Path: "", Hint: true, Group: "hint", Tag: "", Text: I18n.T("QuickSwitch.NoMatchIndex", names = "" ? "-" : names)}
    }

    ; What a search filters: the favorite folders first, then the panel's folders that aren't favorites
    static SearchBase(base) {
        result := QuickSwitchFavorites.FavoriteEntries(), seen := Map()
        for entry in result
            seen[StrLower(RTrim(entry.Path, "\"))] := true
        for entry in base
            if !seen.Has(StrLower(RTrim(entry.Path, "\")))
                result.Push(entry)
        return result
    }

    ; [{Path, IsFolder}], folders first. Folders are searched separately (searched together with files, a folder with exactly the name might not make it in for not being recently modified);
    ; files only where QuickSwitch._SearchesFiles says so
    static _FindItems(term) {
        found := [], seen := Map()
        try {
            for item in FileSearchProvider.Query(term, 15, false, true)
                found.Push({Path: item.Path, IsFolder: true}), seen[StrLower(item.Path)] := true
            if !QuickSwitch._SearchesFiles(QuickSwitchPanel._panelFor)
                return found
            for item in FileSearchProvider.Query(term, 30, false)
                if (!item.IsFolder && !seen.Has(StrLower(item.Path)))
                    found.Push({Path: item.Path, IsFolder: false})
        }
        return found
    }

    ; Filters base (case-insensitive, every word must appear in the path), then appends the items of extra that aren't duplicates:
    ; each item of extra is a path (folder) or {Path, IsFolder}; folders get the source "search", files "file"
    static FilterFolders(base, term, extra) {
        result := [], seen := Map(), words := StrSplit(Trim(term), " ")
        for entry in base {
            matched := true
            for word in words
                if (word != "" && !InStr(entry.Path, word))
                    matched := false
            if matched {
                result.Push(entry)
                seen[StrLower(RTrim(entry.Path, "\"))] := true
            }
        }
        for item in extra {
            itemPath := IsObject(item) ? item.Path : item
            isFile := IsObject(item) && !item.IsFolder
            if seen.Has(StrLower(RTrim(itemPath, "\")))
                continue
            seen[StrLower(RTrim(itemPath, "\"))] := true
            result.Push({Path: itemPath, Group: "search", IsFile: isFile, Tag: I18n.T(isFile ? "QuickSwitch.TagFile" : "QuickSwitch.TagSearch")})
        }
        return result
    }

    static _PanelJump(row) {
        if (row < 1 || row > QuickSwitchPanel._panelFolders.Length || !QuickSwitchPanel._panelFor)
            return
        entry := QuickSwitchPanel._panelFolders[row]
        if entry.HasOwnProp("Hint")
            return App.OpenPreferences("Prefs.Page.FileSearch")
        if (entry.HasOwnProp("IsFile") && entry.IsFile) {
            dialog := QuickSwitchPanel._panelFor
            QuickSwitchPanel._BackToDialog()
            FileDialogs.PickFile(entry.Path, dialog)
            QuickSwitchPanel._ClearSearch()
        } else
            QuickSwitchPanel.JumpTo(entry.Path)
    }

    ; The dialog jumps to folder (a row of the panel, an item of the ☆ menu: * takes the menu's item name, position and menu)
    static JumpTo(folder, *) {
        if !(dialog := QuickSwitchPanel._panelFor)
            return
        QuickSwitchPanel._BackToDialog()
        FileDialogs.SetDialogPath(RTrim(folder, "\") "\", dialog)
        QuickSwitchPanel._ClearSearch()
    }

    ; After jumping, the search is cleared so the list is back as it was
    static _ClearSearch() => QuickSwitchPanel._UntilHidden(() => QuickSwitchPanel._EmptySearch())

    static _EmptySearch() {
        if (IsObject(QuickSwitchPanel._panelSearch) && QuickSwitchPanel._panelSearch.Value != "") {
            QuickSwitchPanel._panelSearch.Value := "", QuickSwitchPanel._listedFor := ""
            QuickSwitchPanel._ShowFolders(QuickSwitchPanel._panelBase)
        }
    }

    static _BackToDialog(dialog := QuickSwitchPanel._panelFor) {
        if (!dialog || WinActive("ahk_id " dialog))
            return
        try {
            WinActivate("ahk_id " dialog)
            WinWaitActive("ahk_id " dialog, , 1)
        }
    }

    ; Keys in the search box: ↑ ↓ choose, Enter jumps, Esc goes back to the dialog
    static PanelKey(key) {
        list := QuickSwitchPanel._panelList
        if (!IsObject(list) || key != "Escape" && !QuickSwitchPanel._CatchUp())
            return
        count := list.GetCount(), row := list.GetNext()
        switch key {
            case "Up", "Down":
                if !count
                    return
                row := (key = "Down") ? Min(row + 1, count) : Max(row - 1, 1)
                list.Modify(0, "-Select"), list.Modify(row, "Select Focus Vis")
            case "Enter":
                QuickSwitchPanel._PanelJump(row ? row : 1)
            case "Escape":
                QuickSwitchPanel._BackToDialog()
        }
    }

    ; Placing can call itself (a new width or row count lists the folders again, and _ShowFolders places the panel), and another thread can
    ; place it meanwhile; by then the dialog may be maximized or restored. Such a call only asks the running one to place once more, by the
    ; frame as it is then: the outer call used to finish with the layout it had read before, over the inner one's (probe 11-29: a dialog
    ; maximized for a moment between two polls, the panel left over the title bar of the restored dialog).
    ; Another thread can also hide the panel meanwhile (the dialog closed or went to the back): its controls are gone, and the placing
    ; stops. An error then, from a control already destroyed or no longer there, is that and nothing else: not passed on (CI 12-14:
    ; "String has no method Move" in _ResizePanel). Any other error still is
    static _placing := false, _placeAgain := false
    static _PlacePanel(dialog) {
        if QuickSwitchPanel._placing
            return QuickSwitchPanel._placeAgain := true
        QuickSwitchPanel._placing := true, gen := QuickSwitchPanel._panelGen
        try {
            Loop 3 {                                                        ; at most: a pass that resizes asks for one more, which then doesn't
                QuickSwitchPanel._placeAgain := false
                QuickSwitchPanel._PlaceOnce(dialog)
                if (!QuickSwitchPanel._placeAgain || gen != QuickSwitchPanel._panelGen)
                    break
            }
        } catch as e {
            if (gen = QuickSwitchPanel._panelGen)                           ; still the same panel: a real error
                throw e
        } finally QuickSwitchPanel._placing := false
    }

    static _PlaceOnce(dialog) {
        if !IsObject(QuickSwitchPanel._panel)
            return
        rect := QuickSwitchPanel._FrameRect(dialog)
        if !IsObject(rect)
            return QuickSwitchPanel.HidePanel()
        QuickSwitchPanel._panelFrame := rect.X "," rect.Y "," rect.W "," rect.H
        layout := QuickSwitchPanel._Layout(rect)
        if (layout.W != QuickSwitchPanel._panelWidth)                            ; (its placing waits for this one, see above)
            QuickSwitchPanel._ResizePanel(layout.W)
        if (layout.Rows != QuickSwitchPanel._panelRows)                          ; more or less room (the dialog moved), or the caret came into / left the panel
            QuickSwitchPanel._SizeList(layout.Rows)
        key := layout.X "," layout.Y "," layout.Rows "," layout.W
        if (key != QuickSwitchPanel._panelPos) {                                 ; reposition only when the dialog moved
            height := layout.Rows ? QuickSwitchPanel._listY + QuickSwitchPanel.ListHeight(layout.Rows) : QuickSwitchPanel._barHeight
            QuickSwitchPanel._panel.Show("NA x" layout.X " y" layout.Y " w" layout.W " h" height)   ; client size
            QuickSwitchPanel._panelPos := key
        }
    }

    ; Where the panel goes for the dialog at rect, with how many rows and how wide ("" without a dialog); the caret in the panel opens its list
    static _Layout(rect) {
        if !(IsObject(rect) && IsObject(QuickSwitchPanel._panel))
            return ""
        area := Win.WorkAreaAt(rect.X + rect.W // 2, rect.Y + rect.H // 2)
        panelW := QuickSwitchPanel.PanelWidthFor(rect.W, area.Right - area.Left)
        rowsH := QuickSwitchPanel._frameH + QuickSwitchPanel._listY + QuickSwitchPanel.ListHeight(0)   ; the panel's height with 0 rows; each row adds _rowHeight
        open := DllCall("GetForegroundWindow", "Ptr") = QuickSwitchPanel._panel.Hwnd
        return QuickSwitchPanel.PanelLayout(rect.X, rect.Y, rect.W, rect.H, panelW, QuickSwitchPanel.WantedRows(QuickSwitchPanel._panelFolders.Length)
            , rowsH, QuickSwitchPanel._rowHeight, QuickSwitchPanel._frameH + QuickSwitchPanel._barHeight, area, open, QuickSwitchPanel.PanelWidthFor(rect.W // 2, panelW))
    }

    ; The window's visible frame (Win10/11 windows have an invisible resize border around them, which WinGetPos includes),
    ; in ALTRun's own coordinates. ALTRun is system DPI aware: on a monitor with another scale (a laptop at 150% and a monitor
    ; at 100%) Windows scales the coordinates it gets, but DWMWA_EXTENDED_FRAME_BOUNDS is always in physical pixels, so the
    ; frame is converted with the window's physical rectangle (#567: the panel was 2/3 of the dialog's width and far from it)
    static _FrameRect(hwnd) {
        try WinGetPos(&x, &y, &w, &h, "ahk_id " hwnd)
        catch
            return ""
        window := {X: x, Y: y, W: w, H: h}
        rect := Buffer(16, 0)
        if DllCall("dwmapi\DwmGetWindowAttribute", "Ptr", hwnd, "UInt", 9, "Ptr", rect, "UInt", 16)   ; DWMWA_EXTENDED_FRAME_BOUNDS; not 0 = failed
            return window
        frame := {Left: NumGet(rect, 0, "Int"), Top: NumGet(rect, 4, "Int"), Right: NumGet(rect, 8, "Int"), Bottom: NumGet(rect, 12, "Int")}
        if (frame.Right <= frame.Left)
            return window
        physical := Win.PhysicalWindowRect(hwnd)
        if !IsObject(physical)                                                  ; before Windows 10 1607: as before, the frame as it is
            return {X: frame.Left, Y: frame.Top, W: frame.Right - frame.Left, H: frame.Bottom - frame.Top}
        return QuickSwitchPanel.LogicalFrame(window, physical, frame)
    }

    ; The physical frame {Left, Top, Right, Bottom} in the coordinates of window {X, Y, W, H}, whose physical rectangle is physical
    ; {Left, Top, Right, Bottom}: the same offsets and sizes, scaled from physical to ALTRun's pixels. The same scale: frame as it is
    static LogicalFrame(window, physical, frame) {
        physicalW := physical.Right - physical.Left, physicalH := physical.Bottom - physical.Top
        if (physicalW <= 0 || physicalH <= 0)
            return window
        scaleX := window.W / physicalW, scaleY := window.H / physicalH
        return {X: window.X + Round((frame.Left - physical.Left) * scaleX), Y: window.Y + Round((frame.Top - physical.Top) * scaleY)
              , W: Round((frame.Right - frame.Left) * scaleX), H: Round((frame.Bottom - frame.Top) * scaleY)}
    }

    ; Panel position, rows and width {X, Y, Rows, W} (as in Listary), never over the dialog's buttons and file list (#440): right below the dialog,
    ; left-aligned, else above it, with all wanted rows; else on the side with more room, with the rows that fit there (at least MinRows,
    ; the list scrolls); else (a tall or maximized dialog) only the search box (Rows 0): below or above the dialog, or inside it over the
    ; middle of its title bar, titleW wide (0 = panelW). open = the caret is in the panel: then it opens its list with all rows from there, over the
    ; dialog where needed. The panel's height with n rows is rowsH + n * rowH, with none barH; all in real pixels
    static PanelLayout(x, y, w, h, panelW, wanted, rowsH, rowH, barH, area, open := false, titleW := 0) {
        left := Max(area.Left, Min(x, area.Right - panelW))
        below := area.Bottom - (y + h), above := y - area.Top
        fullH := rowsH + wanted * rowH
        if (fullH <= below)
            return {X: left, Y: y + h, Rows: wanted, W: panelW}
        if (fullH <= above)
            return {X: left, Y: y - fullH, Rows: wanted, W: panelW}
        fitBelow := (below - rowsH) // rowH, fitAbove := (above - rowsH) // rowH
        if (fitBelow >= QuickSwitchPanel.MinRows && fitBelow >= fitAbove)
            return {X: left, Y: y + h, Rows: fitBelow, W: panelW}
        if (fitAbove >= QuickSwitchPanel.MinRows)
            return {X: left, Y: y - (rowsH + fitAbove * rowH), Rows: fitAbove, W: panelW}
        width := panelW
        if (barH <= below)
            barY := y + h
        else if (barH <= above)
            barY := y - barH
        else {
            ; over the title bar: as wide as a maximized dialog it hid all of it, the buttons and the place to drag the dialog or
            ; double-click it back to its size (#693), so only its middle: the title and the minimize / maximize / close buttons at
            ; its ends stay free, and at the left end it would cover the Back / Up buttons below the title bar too. The open list keeps
            ; this width (a width that changes on focus would jump)
            barY := Max(area.Top, y)
            width := titleW ? Min(panelW, titleW) : panelW
            left := Max(area.Left, Min(x + (w - width) // 2, area.Right - width))
        }
        if !open
            return {X: left, Y: barY, Rows: 0, W: width}
        return {X: left, Y: Max(area.Top, Min(barY, area.Bottom - fullH)), Rows: wanted, W: width}
    }
}
