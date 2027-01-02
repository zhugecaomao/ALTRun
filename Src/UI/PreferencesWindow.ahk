;===============================================================================
; PreferencesWindow.ahk - the Preferences window (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Like Alfred's Preferences: categories on the left, the category's settings on the right.
; All changes go to a copy of the settings (Working) first; the buttons work like in any Windows settings window:
;   OK       writes ALTRun.json, closes the window, and ALTRun reloads in the background (closes directly without changes)
;   Cancel   discards the changes (confirms first if there are any); Esc and the close button do the same
;   Apply    writes and reloads, and Preferences reopens on the same page at the same position; grayed out without changes
;   Help     (F1) opens the Wiki page for the current page
; The box above the page list (Ctrl+F) searches the settings' labels and descriptions, see Search below.
; Settings saved elsewhere while the window is open stay: OK / Apply put both together (SettingsMerge).
; Settings take effect after reloading (hotkeys, theme, indexes...), so the window flashes on "Apply".
;
; The pages are built in PrefsPages, PrefsSearchPages, PrefsListPages and PrefsToolPages (one BuildXxx per page, the first time it is shown) with the form helpers in
; PrefsForm, which also holds the layout constants. Each setting takes one line there, e.g.
;   PrefsForm.Check("General.LaunchAtLogin", "Prefs.LaunchAtLogin")
; Paths are keys in ALTRun.json joined with "."; like Alfred, a setting has a gray description below it when I18n
; has "<label key>.Desc".
;
; Usage:
;   PreferencesWindow.Show([page, x, y, area])
;   PreferencesWindow.AddCommands(paths)   "Send to" while Preferences is open: added to the Commands page
;===============================================================================

class PreferencesWindow {
    static Gui := "", Working := "", Pages := [], Binds := [], PageList := ""
    static _gapLines := []                                                  ; the y of the line in each gap of the page list (client pixels)
    static _lists := Map()                                                  ; setting path of a list page (e.g. "CustomCommands") -> the method that adds / edits items
    ; the order of the pages; search entries like "ALTRun Preferences: Appearance" come from it without opening the window.
    ; Commands and tests open a page by its key (or by its name, the key without "Prefs.Page.", on the command line), never by its number
    static PageKeys := ["Prefs.Page.General", "Prefs.Page.Window", "Prefs.Page.Keyboard", "Prefs.Page.Appearance", "Prefs.Page.Features"
        , "Prefs.Page.Applications", "Prefs.Page.FileSearch", "Prefs.Page.FileIndex", "Prefs.Page.WebSearch", "Prefs.Page.Calculator", "Prefs.Page.Clipboard", "Prefs.Page.Snippets"
        , "Prefs.Page.Commands", "Prefs.Page.Scripts", "Prefs.Page.Selection", "Prefs.Page.Hotkeys", "Prefs.Page.Variables"
        , "Prefs.Page.QuickSwitch", "Prefs.Page.QSPanel", "Prefs.Page.DateStamp", "Prefs.Page.Screenshot", "Prefs.Page.Sync"
        , "Prefs.Page.Usage", "Prefs.Page.Advanced"]
    ; the first page of each group after the first (basics / search / commands and triggers / tools / usage and advanced):
    ; the page list has a gap with a line above each of them
    static GroupStarts := ["Prefs.Page.Applications", "Prefs.Page.Commands", "Prefs.Page.QuickSwitch", "Prefs.Page.Usage"]
    static _page := 0
    static _building := false                                               ; a page is being built (see SelectPage)
    static _dirty := false, _ready := false, ApplyButton := ""
    static _opened := ""                                                    ; the settings as they were when Preferences opened (see Save)
    static MinWindowWidth := 450                                            ; the search window: room for the status bar's four parts
    static _positionReset := false
    static _tileOver := 0                                                  ; the most the page list's content was taller than the list while laying out its tiles (tests)
    ; pageIndex: the page's key (e.g. "Prefs.Page.Advanced"), or its number
    ; pageIndex: number or page key; "" = the first page, or the page shown when Preferences is already open (F2, the tray menu)
    ; area: the work area to open on (the tray menu); "" = Win.AreaForWindow
    static Show(pageIndex := "", x := "", y := "", area := "") {
        if IsObject(PreferencesWindow.Gui) {
            index := pageIndex = "" ? 0 : IsInteger(pageIndex) ? pageIndex : PreferencesWindow._PageIndex(pageIndex)
            if (index >= 1 && index <= PreferencesWindow.Pages.Length)
                PreferencesWindow._SelectRow(index)
            WinActivate("ahk_id " PreferencesWindow.Gui.Hwnd)
            return
        }
        SearchWindow.Hide()
        if !IsObject(area)
            area := Win.AreaForWindow()                                     ; asked now: building the page may take a while on a slow PC
        PreferencesWindow.Working := PreferencesWindow.DeepCopy(AppSettings.Data), PreferencesWindow._opened := PreferencesWindow.DeepCopy(AppSettings.Data)
        PreferencesWindow.ShowActualStartup(PreferencesWindow.Working)
        HotkeyBox.Sides := PreferencesWindow.GetPath(PreferencesWindow.Working, "General.HotkeySides") ? true : false
        PreferencesWindow.Binds := [], PrefsForm.Wider := Map(), PrefsForm.Links := Map(), PreferencesWindow._lists := Map(), PreferencesWindow._helpButton := ""
        PrefsForm.ForgetMoveKeys()
        PreferencesWindow._dirty := false, PreferencesWindow._ready := false, PreferencesWindow._positionReset := false, PreferencesWindow._page := 0, PreferencesWindow._building := false
        ; Pages are built when needed (_BuildPage): opening builds only the page shown, the others when first clicked. Opening used to build all 19 pages,
        ; over 300 ms each time (a second or two on old PCs), and most pages are never looked at
        PreferencesWindow.Pages := []
        for index, key in PreferencesWindow.PageKeys
            PreferencesWindow.Pages.Push({Key: key, Name: I18n.T(key), Wiki: PreferencesWindow.WikiPage(key), Controls: [], Built: false
                , Builder: PreferencesWindow.PageBuilders[key]})

        g := Gui("-MinimizeBox", I18n.T("Prefs.Title"))
        g.SetFont("s9", ThemeManager.FontName())
        g.OnEvent("Close", (*) => PreferencesWindow.Cancel())                ; true = don't close (chose to keep editing)
        g.OnEvent("Escape", (*) => PreferencesWindow.Cancel())
        PreferencesWindow.Gui := g

        ; The search box and the page list on the left are built first: the Tab order is box -> list -> the page's controls -> bottom buttons (pages built later have their controls moved before the bottom buttons, see _BuildPage)
        ; A ListView rather than a ListBox: an icon before each page (drawn with the system icon font, see NavIcons); 0x20 full-row select, 0x10000 double buffering
        box := g.AddEdit("x12 y12 w160 r1 -Multi")                          ; not PrefsForm.Add: searching doesn't change the settings
        Win.SetCueBanner(box.Hwnd, I18n.T("Prefs.Search"))
        box.OnEvent("Change", (*) => PreferencesWindow._Search())
        box.GetPos(, , , &boxH)
        PreferencesWindow._searchBox := box, PreferencesWindow._matches := "", PreferencesWindow._searchTexts := "", PreferencesWindow._marks := [], PreferencesWindow._typed := ""
        listY := 12 + boxH + 6, listH := PrefsForm.ButtonY - 12 - listY     ; the list ends where it did without the box
        pageList := g.AddListView("x12 y" listY " w160 h" listH " -Hdr -Multi LV0x10020", [""])
        PreferencesWindow._pageListHwnd := pageList.Hwnd                    ; before the first page is built: PrefsForm.EndWithPageList
        if !IsInteger(pageIndex)
            pageIndex := PreferencesWindow._PageIndex(pageIndex)
        pageIndex := Max(1, Min(pageIndex, PreferencesWindow.Pages.Length))
        PreferencesWindow._BuildPage(pageIndex)
        if !IsObject(PreferencesWindow.Gui)                                 ; the window was closed while a page was being built (see _BuildPage)
            return

        names := []
        for page in PreferencesWindow.Pages
            names.Push(page.Name)
        ; The pages are in groups with a gap and a line between them (GroupStarts). The rows of a report ListView can't have gaps, so the
        ; list shows tiles one row high and as wide as the list, each put at its place: hover, selection and ↑ ↓ Home End work as in a list.
        ; Where tile view isn't available (Wine) it stays a plain list without gaps
        if IsObject(tiles := PreferencesWindow._TileView(pageList)) {
            for index, name in names
                pageList.Add("Icon" index, name)
            ; The list's content (LVM_GETVIEWRECT) ends a few pixels below the last tile (4 on Windows 11). Once the content is taller than the list,
            ; both scroll bars appear and stay even after the tiles fit again (each takes room the other then needs), so no layout may be too tall:
            ; lay out with room to spare, measure that margin, then lay out once in the height it leaves (PageLayout never goes past the height it gets)
            spare := Round(8 * A_ScreenDPI / 96), view := Buffer(16, 0)
            PreferencesWindow._tileOver := 0
            layout := PreferencesWindow._PlaceTiles(pageList, tiles, tiles.Height - spare)
            if SendMessage(0x1022, 0, view, pageList) {                    ; LVM_GETVIEWRECT
                PreferencesWindow._tileOver := Max(0, NumGet(view, 12, "Int") - tiles.Height)
                if ((margin := NumGet(view, 12, "Int") - layout.Bottom) != spare && margin >= 0) {
                    layout := PreferencesWindow._PlaceTiles(pageList, tiles, tiles.Height - margin)
                    if SendMessage(0x1022, 0, view, pageList)
                        PreferencesWindow._tileOver := Max(PreferencesWindow._tileOver, NumGet(view, 12, "Int") - tiles.Height)
                }
            }
            if (NavIcons.FontName() != "")
                pageList.SetImageList(NavIcons.ImageList(PreferencesWindow.PageKeys, Round(layout.RowH * 96 / A_ScreenDPI) - 2), 0)   ; tiles use the normal image list
            PreferencesWindow._gapLines := layout.Lines
        } else {
            ; The image list's height is the row height (a roomier sidebar). The rows are measured with an empty image list first, then the
            ; icons are drawn once at the height that makes the rows fill the list, leaving only a few pixels below the last one
            cellH := PreferencesWindow.PageRowHeight(listH)
            sizer := (NavIcons.FontName() != "") ? NavIcons.EmptyList(cellH) : 0
            if sizer
                pageList.SetImageList(sizer, 1)
            for index, name in names
                pageList.Add("Icon" index, name)
            if sizer {
                old := pageList.SetImageList(NavIcons.ImageList(PreferencesWindow.PageKeys, cellH + PreferencesWindow._SpareRowHeight(pageList)), 1)
                if old
                    DllCall("comctl32\ImageList_Destroy", "Ptr", old)
            }
            pageList.ModifyCol(1, "AutoHdr")                                ; the only column fills the list width (a column narrower than the list would add a column separator on the right)
            PreferencesWindow._gapLines := []
        }
        DllCall("uxtheme\SetWindowTheme", "Ptr", pageList.Hwnd, "Str", "Explorer", "Ptr", 0)   ; the same hover / selection look as Explorer
        pageList.OnNotify(-101, (ctrl, lParam) => PreferencesWindow._OnPageRow(lParam))   ; LVN_ITEMCHANGED (the ItemSelect event sometimes doesn't arrive)
        pageList.OnNotify(-12, (ctrl, lParam) => PreferencesWindow._OnPageListDraw(lParam))   ; NM_CUSTOMDRAW: no dotted focus rectangle; the lines between the groups
        for code in [-2, -3, -5, -6]                                        ; NM_CLICK / NM_DBLCLK / NM_RCLICK / NM_RDBLCLK (a fast second click counts as a double-click)
            pageList.OnNotify(code, (ctrl, lParam) => PreferencesWindow._OnPageClick(lParam))
        for code in [-109, -111]                                            ; LVN_BEGINDRAG / LVN_BEGINRDRAG: the click turned into a drag
            pageList.OnNotify(code, (*) => PreferencesWindow.BuildPending())
        PreferencesWindow.PageList := pageList
        PreferencesWindow._lastInput := ""
        if !PreferencesWindow._watchingInput {                             ; once: the callback checks the window itself (first in line, so it sees every key; returns nothing, so the others still run)
            PreferencesWindow._watchingInput := true
            for msg in [0x100, 0x104, 0x201]                                ; WM_KEYDOWN, WM_SYSKEYDOWN, WM_LBUTTONDOWN
                OnMessage(msg, (wParam, lParam, msg, hwnd) => PreferencesWindow._NoteInput(wParam, lParam, msg, hwnd), -1)
            OnMessage(0x100, (wParam, lParam, msg, hwnd) => PreferencesWindow._OnSearchKey(wParam, hwnd))   ; Enter ↓ ↑ Esc in the search box
        }

        height := PrefsForm.ButtonY + 41
        lift := PreferencesWindow.TooHigh(PreferencesWindow.OuterHeight(g.Hwnd, height), area) ? 6 : 0   ; as far as the pages leave room (PreferencesFit): the whole button is above the taskbar
        buttonY := " y" (PrefsForm.ButtonY - lift)
        help := g.AddButton("x12" buttonY " w85", I18n.T("Prefs.Help"))
        help.OnEvent("Click", (*) => PreferencesWindow.Help())
        PreferencesWindow._helpButton := help
        g.AddButton("x475" buttonY " w85 Default", I18n.T("Prefs.OK")).OnEvent("Click", (*) => PreferencesWindow.OK())
        g.AddButton("x570" buttonY " w85", I18n.T("Prefs.Cancel")).OnEvent("Click", (*) => PreferencesWindow.Cancel())
        apply := g.AddButton("x665" buttonY " w85 Disabled", I18n.T("Prefs.Apply"))
        apply.OnEvent("Click", (*) => PreferencesWindow.Apply())
        PreferencesWindow.ApplyButton := apply
        HotIfWinActive("ahk_id " g.Hwnd)
        Hotkey("F1", (*) => PreferencesWindow.Help())
        Hotkey("^f", (*) => PreferencesWindow.FocusSearch())
        HotIfWinActive()

        PreferencesWindow._SelectRow(pageIndex)
        size := "w765 h" (height - lift)
        if (IsInteger(x) && IsInteger(y))
            g.Show("x" x " y" y " " size)
        else                                                                ; AutoHotkey would center it on the primary monitor
            g.Show("Hide " size), Win.CenterOnOwner(g.Hwnd, area), Win.KeepOnScreen(g.Hwnd), g.Show()
        pageList.Focus()                                                    ; focus in the page list: ↑ ↓ switch pages, so the first page's settings can't be changed by accident
        ; values the program fills in when opening don't count as changes; start recording once the controls' notifications are handled
        SetTimer(() => (PreferencesWindow._ready := true), -300)
    }

    ; On a low screen (1920 x 1080 at 150 %) the window is a little higher than the work area. It starts at the top then, so the title bar can be
    ; seen (Win.KeepOnScreen): only the empty strip below the buttons, a little higher, goes behind the taskbar
    static TooHigh(height, work := "") {
        if !IsObject(work)
            work := Win.WorkArea(MonitorGetPrimary())
        return height > work.Bottom - work.Top
    }
    ; The height in pixels, with title bar and frame, of a window whose content is this high (in the units of Gui.Show)
    static OuterHeight(hwnd, height) {
        rect := Buffer(16, 0), NumPut("Int", Round(height * A_ScreenDPI / 96), rect, 12)
        DllCall("AdjustWindowRectEx", "Ptr", rect, "UInt", WinGetStyle(hwnd), "Int", 0, "UInt", WinGetExStyle(hwnd))
        return NumGet(rect, 12, "Int") - NumGet(rect, 4, "Int")
    }

    static _SelectRow(index) {
        PreferencesWindow.SelectPage(index)
        if IsObject(PreferencesWindow.Gui)
            PreferencesWindow.PageList.Modify(index, "Select Focus Vis")
    }

    ; A row was selected: show that page
    static _OnPageRow(lParam) {
        row := NumGet(lParam, 3 * A_PtrSize, "Int") + 1                     ; NMLISTVIEW: iItem (0-based), uNewState, uOldState
        newState := NumGet(lParam, 3 * A_PtrSize + 8, "UInt"), oldState := NumGet(lParam, 3 * A_PtrSize + 12, "UInt")
        if !((newState ^ oldState) & 0x2)                                   ; LVIS_SELECTED didn't change (e.g. only the focus changed)
            return
        if ((newState & 0x2) && row != PreferencesWindow._page) {
            if Logger.Enabled
                Logger.Debug("PreferencesWindow: page " PreferencesWindow._page " -> " row " by the list " PreferencesWindow.InputInfo())
            if PreferencesWindow.ButtonsDown.Call() {                       ; a click: the page is built once the list is done with it (_pending)
                PreferencesWindow._pending := row
                SetTimer(PreferencesWindow._pendingTimer, -300)
                return
            }
            PreferencesWindow.SelectPage(row)
        }
    }

    ; A click selects its row while the button is still down, inside the list's own "is this a drag?" loop. Building the page
    ; there let AutoHotkey handle the waiting messages, the mouse-up among them, so the loop never saw it and kept the mouse
    ; capture until the mouse moved; whatever ran meanwhile ran inside that loop, where OnMessage sees no keys: the hotkey showed
    ; the search window, but F2 / Enter / Esc did nothing there until a click (12-07, reproduced on Windows CI: 4 of 5 clicks).
    ; So a page chosen by the mouse is built after the click: on NM_CLICK / NM_RCLICK (sent once the loop has ended),
    ; LVN_BEGINDRAG, or this timer once no button is down (a click that never reports back). Keys and calls switch at once
    static ButtonsDown := () => GetKeyState("LButton") || GetKeyState("RButton")   ; replaced in tests
    static _pending := 0, _pendingTimer := () => PreferencesWindow.BuildPending(true)
    static BuildPending(byTimer := false) {
        row := PreferencesWindow._pending
        if !(row && IsObject(PreferencesWindow.Gui))
            return
        if (byTimer && PreferencesWindow.ButtonsDown.Call())                 ; still held: look again
            return SetTimer(PreferencesWindow._pendingTimer, -300)
        PreferencesWindow._pending := 0
        SetTimer(PreferencesWindow._pendingTimer, 0)
        if (DllCall("GetCapture", "Ptr") = PreferencesWindow._pageListHwnd) {   ; shouldn't happen any more; logged to see if it does
            Logger.Warn("PreferencesWindow: the page list still had the mouse capture after the click, released")
            DllCall("ReleaseCapture")
        }
        if (row != PreferencesWindow._page)
            PreferencesWindow.SelectPage(row)
    }

    ; The input around a page switch, for the log: pages were reported to switch now and then while the mouse only moved over the list.
    ; Mouse buttons down now (a click selects on button down), how long since a key on the physical keyboard (A_TimeIdleKeyboard
    ; leaves out injected keys once the keyboard hook is on) and since any input, the last key, the row under the cursor (LVM_HITTEST),
    ; the focused control and whether Preferences is the active window; then the last key or click the page list got (LastInputText)
    static InputInfo() {
        buttons := ""
        for key in ["LButton", "RButton", "MButton", "XButton1", "XButton2"]
            if GetKeyState(key)
                buttons .= " " key
        cursorRow := 0
        if IsObject(PreferencesWindow.PageList) {
            point := Buffer(8, 0), hit := Buffer(24, 0)                     ; LVHITTESTINFO: pt, flags, iItem, iSubItem, iGroup
            DllCall("GetCursorPos", "Ptr", point)
            DllCall("ScreenToClient", "Ptr", PreferencesWindow.PageList.Hwnd, "Ptr", point)
            NumPut("Int", NumGet(point, 0, "Int"), "Int", NumGet(point, 4, "Int"), hit)
            index := SendMessage(0x1012, 0, hit, PreferencesWindow.PageList)   ; LVM_HITTEST: the row's index, -1 = none
            cursorRow := (index >= 0 && index < PreferencesWindow.PageKeys.Length) ? index + 1 : 0
        }
        focus := DllCall("GetFocus", "Ptr"), name := Buffer(512, 0)
        focusName := !focus ? "none" : (IsObject(PreferencesWindow.PageList) && focus = PreferencesWindow.PageList.Hwnd) ? "page list"
            : DllCall("GetClassNameW", "Ptr", focus, "Ptr", name, "Int", 256) ? StrGet(name) : "?"
        active := IsObject(PreferencesWindow.Gui) && WinActive("ahk_id " PreferencesWindow.Gui.Hwnd) ? 1 : 0
        return "(buttons:" (buttons = "" ? " none" : buttons) ", idle keyboard " A_TimeIdleKeyboard " ms, idle any " A_TimeIdle " ms"
            . ", prior key " A_PriorKey ", cursor row " cursorRow ", focus " focusName ", active " active ", " PreferencesWindow.LastInputText() ")"
    }

    ; The last key (WM_KEYDOWN / WM_SYSKEYDOWN) or left click the page list got, for the page-switch log: pages switched by ↓ ↑ while
    ; no key was pressed (12-06, over Chrome Remote Desktop). Where it came from (GetCurrentInputMessageSource, Windows 8 and later:
    ; keyboard / mouse / touchpad..., hardware / injected / system) and the message's extra info, which some programs that send keys set
    ; _pageListHwnd: the callback sees every key of ALTRun's windows, also after Preferences closed (a destroyed control throws on .Hwnd)
    static _lastInput := "", _watchingInput := false, _pageListHwnd := 0
    static _NoteInput(wParam, lParam, msg, hwnd) {
        if !(PreferencesWindow._pageListHwnd && hwnd = PreferencesWindow._pageListHwnd && Logger.Enabled)
            return
        source := Buffer(8, 0)
        try DllCall("GetCurrentInputMessageSource", "Ptr", source)
        PreferencesWindow._lastInput := {Msg: msg, Vk: wParam, LParam: lParam, Tick: A_TickCount
            , Device: NumGet(source, 0, "UInt"), Origin: NumGet(source, 4, "UInt"), Extra: DllCall("GetMessageExtraInfo", "Ptr")}
    }

    ; e.g. "last input Down (scan 0x50, extended, repeat 1) 16 ms ago from keyboard, injected, extra 0x0"; "last input none" when there was none in the last 5 s
    static LastInputText(now := A_TickCount) {
        input := PreferencesWindow._lastInput
        if (!IsObject(input) || now - input.Tick > 5000)
            return "last input none"
        devices := Map(0, "?", 1, "keyboard", 2, "mouse", 4, "touch", 8, "pen", 16, "touchpad")
        origins := Map(0, "?", 1, "hardware", 2, "injected", 4, "system")
        if (input.Msg = 0x201)
            what := "left click"
        else
            what := ((name := GetKeyName(Format("vk{:X}", input.Vk))) != "" ? name : Format("vk{:X}", input.Vk))
                . Format(" (scan 0x{:X}{}, repeat {})", (input.LParam >> 16) & 0xFF, (input.LParam & 0x1000000) ? ", extended" : "", input.LParam & 0xFFFF)
        return "last input " what " " (now - input.Tick) " ms ago from " (devices.Has(input.Device) ? devices[input.Device] : input.Device)
            . ", " (origins.Has(input.Origin) ? origins[input.Origin] : input.Origin) ", extra " Format("0x{:X}", input.Extra)
    }

    ; Switches the (still empty) page list to tiles -> {Width, Height} (its client size, measured while empty: no scroll bar); "" when tile view isn't available
    static _TileView(pageList) {
        client := Buffer(16, 0)
        DllCall("GetClientRect", "Ptr", pageList.Hwnd, "Ptr", client)
        if (SendMessage(0x108E, 4, 0, pageList) != 1)                       ; LVM_SETVIEW LV_VIEW_TILE (-1: not available)
            return ""
        return {Width: NumGet(client, 8, "Int"), Height: NumGet(client, 12, "Int")}
    }

    ; Lays out the tiles in height pixels: one row high and as wide as the list, each at its place (gaps before the group starts) -> PageLayout(...)
    static _PlaceTiles(pageList, tiles, height) {
        starts := []
        for key in PreferencesWindow.GroupStarts
            starts.Push(PreferencesWindow._PageIndex(key))
        layout := PreferencesWindow.PageLayout(height, PreferencesWindow.PageKeys.Length, starts, A_ScreenDPI / 96)
        info := Buffer(40, 0)                                               ; LVTILEVIEWINFO: LVTVIM_TILESIZE | LVTVIM_COLUMNS, LVTVIF_FIXEDSIZE, no second line
        NumPut("UInt", 40, "UInt", 0x3, "UInt", 0x3, "Int", tiles.Width, "Int", layout.RowH, "Int", 0, info)
        SendMessage(0x10A2, 0, info, pageList)                              ; LVM_SETTILEVIEWINFO
        for top in layout.Tops {
            point := Buffer(8, 0)
            NumPut("Int", 0, "Int", top, point)
            SendMessage(0x1031, A_Index - 1, point, pageList)               ; LVM_SETITEMPOSITION32
        }
        return layout
    }

    ; Where the rows of the page list go (pixels): rows as high as fit (at most 28 at 96 DPI) with a gap of 9 to 12 before each group start
    ; (row numbers in starts), the rest of the height below the last row. -> {RowH, Gap, Tops (each row's top), Lines (the y of each gap's line), Bottom (the last row's bottom, at most clientH)}
    static PageLayout(clientH, rows, starts, scale := 1) {
        gap := Round(9 * scale)
        rowH := Min(Round(28 * scale), (clientH - starts.Length * gap) // rows)
        if starts.Length
            gap := Min(Round(12 * scale), Max(gap, (clientH - rows * rowH) // starts.Length))
        tops := [], lines := [], y := 0
        Loop rows {
            row := A_Index                                                  ; (A_Index inside the for loop below is the for loop's)
            for start in starts
                if (start = row)
                    lines.Push(y + gap // 2), y += gap
            tops.Push(y), y += rowH
        }
        return {RowH: rowH, Gap: gap, Tops: tops, Lines: lines, Bottom: y}
    }

    ; The selected row is shown by its highlight only, without a dotted focus rectangle (like the navigation in Windows Settings). Windows decides whether to show focus rectangles
    ; by "whether the keyboard was used recently", so the first time Preferences opens the dots sometimes show and sometimes don't; CDIS_FOCUS is removed before each row is drawn
    ; The icon cell height of the plain page list (without tile view) to start with: 26 (a roomy sidebar), less when all pages wouldn't fit without scrolling
    ; (a row is about the cell plus 2; listH: the list's height with a 2 px border). _SpareRowHeight then measures the real rows (with NavIcons.EmptyList)
    static PageRowHeight(listH) => Min(26, (listH - 4) // PreferencesWindow.PageKeys.Length - 2)

    ; How much taller (at 96 DPI) each row of the page list can be so that all rows still fit: the list's client height divided by the rows,
    ; minus the real row height (LVM_GETITEMRECT; Windows adds 1 or 2 pixels to the icon cell depending on the version and theme)
    static _SpareRowHeight(pageList) {
        rect := Buffer(16, 0)
        NumPut("Int", 0, rect, 0)                                           ; LVIR_BOUNDS
        if !SendMessage(0x100E, 0, rect, pageList)                          ; LVM_GETITEMRECT, row 0
            return 0
        rowH := NumGet(rect, 12, "Int") - NumGet(rect, 4, "Int")
        client := Buffer(16, 0)
        DllCall("GetClientRect", "Ptr", pageList.Hwnd, "Ptr", client)
        target := NumGet(client, 12, "Int") // pageList.GetCount()
        return (rowH > 0 && target > rowH) ? (target - rowH) * 96 // A_ScreenDPI : 0
    }

    ; No focus rectangle on the rows (see above); after painting, a line in each gap between the groups: a light gray between the
    ; window color and gray text (so it follows high contrast themes), inset like the rows' highlight. Critical as in ResultRows.OnCustomDraw:
    ; a page switch in the middle of painting never ended (the list was asked to paint again and again, and ALTRun hung)
    static _OnPageListDraw(lParam) {
        Critical(1000)
        stage := NumGet(lParam, 3 * A_PtrSize, "UInt")                      ; NMCUSTOMDRAW.dwDrawStage
        if (stage = 0x1)                                                    ; CDDS_PREPAINT
            return 0x30                                                     ; CDRF_NOTIFYITEMDRAW | CDRF_NOTIFYPOSTPAINT
        if (stage = 0x10001) {                                              ; CDDS_ITEMPREPAINT
            offset := 6 * A_PtrSize + 16                                    ; NMCUSTOMDRAW.uItemState
            NumPut("UInt", NumGet(lParam, offset, "UInt") & ~0x10, lParam, offset)   ; CDIS_FOCUS
            matches := PreferencesWindow._matches                           ; searching: the pages without a match in gray
            if (IsObject(matches) && !matches.Has(NumGet(lParam, 5 * A_PtrSize + 16, "UPtr") + 1)) {   ; NMCUSTOMDRAW.dwItemSpec: the row (0-based)
                NumPut("UInt", DllCall("GetSysColor", "Int", 17, "UInt"), lParam, 8 * A_PtrSize + 16)   ; NMLVCUSTOMDRAW.clrText = COLOR_GRAYTEXT
                return 0x2                                                  ; CDRF_NEWFONT: draw with that color
            }
        } else if (stage = 0x2 && PreferencesWindow._gapLines.Length) {     ; CDDS_POSTPAINT
            hdc := NumGet(lParam, 4 * A_PtrSize, "Ptr")
            client := Buffer(16, 0)
            DllCall("GetClientRect", "Ptr", NumGet(lParam, 0, "Ptr"), "Ptr", client)
            window := DllCall("GetSysColor", "Int", 5, "UInt"), gray := DllCall("GetSysColor", "Int", 17, "UInt")   ; COLOR_WINDOW, COLOR_GRAYTEXT
            color := 0
            Loop 3
                shift := (A_Index - 1) * 8, color |= ((((window >> shift) & 0xFF) * 3 + ((gray >> shift) & 0xFF)) // 4) << shift
            pen := DllCall("CreatePen", "Int", 0, "Int", 1, "UInt", color, "Ptr")
            old := DllCall("SelectObject", "Ptr", hdc, "Ptr", pen, "Ptr")
            inset := Round(6 * A_ScreenDPI / 96)
            for y in PreferencesWindow._gapLines {
                DllCall("MoveToEx", "Ptr", hdc, "Int", inset, "Int", y, "Ptr", 0)
                DllCall("LineTo", "Ptr", hdc, "Int", NumGet(client, 8, "Int") - inset, "Int", y)
            }
            DllCall("SelectObject", "Ptr", hdc, "Ptr", old)
            DllCall("DeleteObject", "Ptr", pen)
        }
        return 0                                                            ; CDRF_DODEFAULT
    }

    ; A click on the blank area below the list (not on a row) makes ListView deselect: select the current page again after the mouse is released.
    ; Not right at deselecting: clicking another row also deselects the previous row first, and that row would flash
    static _OnPageClick(lParam) {
        PreferencesWindow.BuildPending()
        if (NumGet(lParam, 3 * A_PtrSize, "Int") < 0 && !PreferencesWindow.PageList.GetNext())   ; NMITEMACTIVATE.iItem = -1
            PreferencesWindow.PageList.Modify(PreferencesWindow._page, "Select Focus")
    }

    ; a page key -> its number in the list (1 when there is no such page)
    static _PageIndex(nameKey) {
        for index, key in PreferencesWindow.PageKeys
            if (key = nameKey)
                return index
        return 1
    }

    ; A control was changed by the user: "Apply" becomes available and Cancel asks first; force: counts even right after opening (commands added by "Send to")
    static MarkDirty(force := false) {
        if ((!PreferencesWindow._ready && !force) || PreferencesWindow._dirty)
            return
        PreferencesWindow._dirty := true
        try PreferencesWindow.ApplyButton.Enabled := true
    }

    ; Switching pages only hides the old page's controls, shows the new one's and repaints just the page area on the right:
    ; the bottom buttons aren't repainted, and the page list draws itself off-screen first, so switching doesn't flicker (no WM_SETREDRAW on the whole window: a top-level window that stops redrawing leaves its child controls unpainted)
    ; Switching fast (holding ↓, quick clicks) starts a switch while another is still building or showing its page. The newest switch wins (_page),
    ; and showing is Critical and checks every control: a switch interrupted halfway used to leave part of a page on screen under the next one.
    ; A switch that arrives while a page is being built only notes the page: Critical (_BuildPage) didn't keep every switch out on Windows
    ; (holding ↓, Scripts found and Snippets' boxes ended up on the Usage page; which message got through is not known), and building the next
    ; page there put the rest of the first page into it (PrefsForm keeps the page being built in static fields). The build that is running
    ; builds and shows the newest page when it is done
    static SelectPage(pageIndex) {
        PreferencesWindow._page := pageIndex, PreferencesWindow._pending := 0   ; a page chosen another way replaces one waiting for its click to end
        if PreferencesWindow._building
            return
        InfoTip.Hide()
        cover := ""
        try cover := PreferencesWindow._CoverPage()
        catch as e
            Logger.Debug("PreferencesWindow: page cover unavailable: " e.Message)
        try PreferencesWindow._SelectPage()
        finally {
            if IsObject(cover) {
                ; Flush the finished page before taking the old image away.
                try DllCall("dwmapi\DwmFlush")
                try cover.Destroy()
            }
        }
    }

    static _SelectPage() {
        Loop {
            building := PreferencesWindow._page
            PreferencesWindow._BuildPage(building)
            if !IsObject(PreferencesWindow.Gui)
                return
            if PreferencesWindow.Pages[PreferencesWindow._page].Built       ; no newer switch while building, or one to a page already built
                break
        }
        InfoTip.Hide()                                                      ; of a setting on the page before
        PreferencesWindow._ShowMatchTab()
        wasCritical := A_IsCritical
        Critical
        pageIndex := PreferencesWindow._page                                ; a newer switch that ran while this page was being built
        shown := PreferencesWindow.Pages[pageIndex]
        if (shown.HasOwnProp("OnShow") && IsObject(shown.OnShow))           ; a page that shows what other pages changed (Selection: the commands of each type)
            shown.OnShow.Call()
        ; Hide the old page first. For a Tab3 page, prepare the controls while the tab is still hidden:
        ; AutoHotkey records their requested visibility without showing them, then shows the tab's dialog
        ; and its active controls together. Showing the tab first exposes an empty dialog before its controls.
        for index, page in PreferencesWindow.Pages {
            if (index = pageIndex)
                continue
            for ctrl in page.Controls
                if ctrl.Visible
                    ctrl.Visible := false
        }
        tab := shown.HasOwnProp("Tab") ? shown.Tab : ""
        for ctrl in shown.Controls {
            if (IsObject(tab) && ctrl.Hwnd = tab.Hwnd)
                continue
            if !ctrl.Visible
                ctrl.Visible := true
        }
        if (IsObject(tab) && !tab.Visible)
            tab.Visible := true
        for ctrl in shown.Controls                                          ; Shell (Features) was shown with its text highlighted, as if selected
            PrefsForm.Unselect(ctrl)
        ; check boxes and descriptions have a transparent background: repainting without erasing would draw the text twice, making it bold
        PreferencesWindow._ShowMarks(false)                                 ; searching: a bar beside each matching setting of this page (repainted just below)
        ; Complete the native children's painting before SelectPage removes the old image.
        DllCall("RedrawWindow", "Ptr", PreferencesWindow.Gui.Hwnd, "Ptr", PreferencesWindow._PageArea(), "Ptr", 0, "UInt", 0x185)   ; RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW
        ; Showing or hiding a page's tabs makes AutoHotkey switch the window's drawing off and on (WM_SETREDRAW), which drops what the list still had to
        ; draw: switching with ↑ ↓ (inside the list's own notification) left the highlight on the old row, or on two
        DllCall("InvalidateRect", "Ptr", PreferencesWindow._pageListHwnd, "Ptr", 0, "Int", 1)
        Critical(wasCritical)
    }

    ; Temporarily hold the visible page on screen while the native controls are changed. AHK Tab3 toggles WM_SETREDRAW itself,
    ; so don't freeze the parent GUI or apply WS_EX_COMPOSITED to it. The owned, click-through window only covers the page area.
    ; Like WindowFade's shadow, the bitmap is held in memory and the layer is populated before it is shown. Never capture an inactive window.
    static _CoverPage() {
        hwnd := PreferencesWindow.OpenHwnd()
        if (!hwnd || !WinActive("ahk_id " hwnd) || !DllCall("IsWindowVisible", "Ptr", hwnd) || DllCall("IsIconic", "Ptr", hwnd))
            return ""
        area := PreferencesWindow._PageArea(), x := NumGet(area, 0, "Int"), y := NumGet(area, 4, "Int")
        w := NumGet(area, 8, "Int") - x, h := NumGet(area, 12, "Int") - y
        if (w <= 0 || h <= 0)
            return ""
        pos := Buffer(8), NumPut("Int", x, "Int", y, pos)
        if !DllCall("ClientToScreen", "Ptr", hwnd, "Ptr", pos)
            return ""
        dc := 0, mem := 0, bitmap := 0, old := 0, cover := "", shown := false
        try {
            dc := DllCall("GetDC", "Ptr", hwnd, "Ptr")
            if !dc
                return ""
            mem := DllCall("CreateCompatibleDC", "Ptr", dc, "Ptr")
            bitmap := DllCall("CreateCompatibleBitmap", "Ptr", dc, "Int", w, "Int", h, "Ptr")
            if (!mem || !bitmap)
                return ""
            old := DllCall("SelectObject", "Ptr", mem, "Ptr", bitmap, "Ptr")
            if (!old || old = -1)
                return ""
            if !DllCall("BitBlt", "Ptr", mem, "Int", 0, "Int", 0, "Int", w, "Int", h, "Ptr", dc, "Int", x, "Int", y, "UInt", 0xCC0020)
                return ""
            ; No activation, layered, transparent to mouse input; ownership keeps it with Preferences, not on top of other apps.
            cover := Gui("-Caption +ToolWindow -DPIScale +Owner" hwnd " +E0x08080020")
            size := Buffer(8), NumPut("Int", w, "Int", h, size)
            if !DllCall("UpdateLayeredWindow", "Ptr", cover.Hwnd, "Ptr", 0, "Ptr", pos, "Ptr", size, "Ptr", mem, "Int64*", 0
                , "UInt", 0, "UInt*", 255 << 16, "UInt", 2)                 ; opaque BLENDFUNCTION, ULW_ALPHA
                return ""
            if !DllCall("SetWindowPos", "Ptr", cover.Hwnd, "Ptr", 0, "Int", 0, "Int", 0, "Int", 0, "Int", 0, "UInt", 0x53)  ; SWP_NOSIZE | NOMOVE | NOACTIVATE | SHOWWINDOW
                return ""
            shown := true
            try DllCall("dwmapi\DwmFlush")                                  ; make the old image visible before touching the children
            return cover
        } finally {
            if (old && old != -1)
                DllCall("SelectObject", "Ptr", mem, "Ptr", old)
            if bitmap
                DllCall("DeleteObject", "Ptr", bitmap)
            if mem
                DllCall("DeleteDC", "Ptr", mem)
            if dc
                DllCall("ReleaseDC", "Ptr", hwnd, "Ptr", dc)
            if (!shown && IsObject(cover))
                try cover.Destroy()
        }
    }

    ; The RECT of the page area (in the window's client area, right of the page list, above the bottom buttons)
    static _PageArea() {
        list := Buffer(16), client := Buffer(16), area := Buffer(16)
        DllCall("GetWindowRect", "Ptr", PreferencesWindow.PageList.Hwnd, "Ptr", list)
        DllCall("MapWindowPoints", "Ptr", 0, "Ptr", PreferencesWindow.Gui.Hwnd, "Ptr", list, "UInt", 2)   ; screen coordinates -> client coordinates
        DllCall("GetClientRect", "Ptr", PreferencesWindow.Gui.Hwnd, "Ptr", client)
        NumPut("Int", NumGet(list, 8, "Int"), "Int", 0, "Int", NumGet(client, 8, "Int"), "Int", NumGet(list, 12, "Int"), area)
        return area
    }

    ; The window's handle while Preferences is open, else 0. For results that arrive later (a file index rebuild runs in the background):
    ; Gui is still set for a moment after the window is destroyed (Close), and a timer can run in between; a dialog owned by the
    ; destroyed window failed with "Invalid window handle" (#290)
    static OpenHwnd() {
        try {
            if (IsObject(PreferencesWindow.Gui) && DllCall("IsWindow", "Ptr", hwnd := PreferencesWindow.Gui.Hwnd))
                return hwnd
        }
        return 0
    }

    static Close() {
        InfoTip.Clear(PreferencesWindow.OpenHwnd()), HotkeyBox.CancelActive()   ; closing the window while a hotkey is being recorded: end the recording first and restore ALTRun's hotkeys
        if IsObject(PreferencesWindow.Gui)
            PreferencesWindow.Gui.Destroy()
        PreferencesWindow.Gui := "", PreferencesWindow._lists := Map(), PreferencesWindow.PageList := "", PreferencesWindow._pageListHwnd := 0, PreferencesWindow._pending := 0
        PreferencesWindow._searchBox := "", PreferencesWindow._matches := "", PreferencesWindow._searchTexts := "", PreferencesWindow._marks := [], PreferencesWindow._typed := ""
        PrefsForm.ForgetMoveKeys()
    }

    ;---------------------------------------------------------------------------
    ; Search: the box above the page list (Ctrl+F). Pages are built when first shown, so the first search builds all of them (their
    ; labels, check boxes, buttons, section titles and descriptions are only known then) and keeps their text until the window closes.
    ; The pages without a match turn gray in the list (they stay where they are, so the list doesn't jump while typing); when the page
    ; shown has none, the first page with one is shown. In the box ↓ ↑ go to the next / previous page with a match, Enter goes into the
    ; page to the first matching setting, Esc empties the box (in an empty box it closes Preferences, as anywhere in the window).
    ; A setting matches when each word typed is in its text or in its page's name ("clipboard max"). Values in the boxes and the items
    ; of the list pages (commands, snippets...) aren't searched; the rows of a CheckTable are. On the page shown, a bar in the highlight color left of each matching
    ; setting shows where it is (standard labels and check boxes can't color only the letters that match)
    ;---------------------------------------------------------------------------
    static _searchBox := "", _matches := "", _searchTexts := ""             ; _matches: Map(page number -> its first matching control, or "" for its name only); "" while the box is empty
    static _marks := [], _typed := ""                                       ; the bars (Text controls, not in any page's Controls), what the matches are for

    static FocusSearch() {
        if !IsObject(box := PreferencesWindow._searchBox)
            return
        box.Focus()
        SendMessage(0xB1, 0, -1, box)                                       ; EM_SETSEL: all, so typing replaces it
    }

    static _Search() {
        if !(IsObject(PreferencesWindow.Gui) && IsObject(PreferencesWindow._searchBox))
            return
        text := Trim(PreferencesWindow._searchBox.Value)
        PreferencesWindow._typed := text
        if (text = "") {
            PreferencesWindow._matches := ""
            PreferencesWindow._ShowMarks()
        } else {
            if !IsObject(PreferencesWindow._searchTexts) {
                start := Logger.Ms()
                PreferencesWindow.BuildAll()
                if !IsObject(PreferencesWindow.Gui)                         ; closed while building (see _BuildPage)
                    return
                PreferencesWindow._searchTexts := PreferencesWindow.SearchTexts(PreferencesWindow.Pages)
                Logger.Debug("Perf: Preferences search: " PreferencesWindow.Pages.Length " pages built in " Round(Logger.Ms() - start) " ms")
            }
            PreferencesWindow._matches := PreferencesWindow.PageMatches(PreferencesWindow._searchTexts, text)
            if (PreferencesWindow._matches.Count && !PreferencesWindow._matches.Has(PreferencesWindow._page))
                PreferencesWindow._SelectRow(PreferencesWindow.NextMatch(PreferencesWindow._matches, 0, 1))   ; (shows its bars)
            else
                PreferencesWindow._ShowMatchTab(), PreferencesWindow._ShowMarks()
        }
        DllCall("InvalidateRect", "Ptr", PreferencesWindow._pageListHwnd, "Ptr", 0, "Int", 1)
    }

    ; Each page's name and the text of its controls, in lower case: [{Page: number, Ctrl: the control or "" for the name, Name, Text}]
    static SearchTexts(pages) {
        texts := []
        for index, page in pages {
            name := StrLower(page.Name)
            texts.Push({Page: index, Ctrl: "", Name: name, Text: ""})
            for ctrl in page.Controls
                if (ctrl.Type = "ListView" && (words := InfoTip.TextOf(ctrl.Hwnd)) != "")   ; a table of settings (CheckTable)
                    texts.Push({Page: index, Ctrl: ctrl, Name: name, Text: StrLower(words)})
                else if (PreferencesWindow.Searchable(ctrl.Type) && (text := PreferencesWindow.SearchText(ctrl.Text)) != "")
                    texts.Push({Page: index, Ctrl: ctrl, Name: name, Text: StrLower(text " " InfoTip.TextOf(ctrl.Hwnd))})
        }
        return texts
    }

    ; Controls whose text is what they show (not a value typed or chosen: boxes, lists, drop-down lists)
    static Searchable(type) => TextTools.Match(type, "i)^(Text|CheckBox|Radio|Button|GroupBox|Link)$") > 0

    ; The words a control shows: a link's <a> tags and the & of access keys left out (&& is a real &)
    static SearchText(text) {
        text := TextTools.Replace(text, "<[^>]*>")
        return Trim(StrReplace(StrReplace(StrReplace(text, "&&", "`n"), "&"), "`n", "&"))
    }

    ; texts (SearchTexts) matching what was typed -> Map(page number -> its first matching control, or "" when only its name matches)
    static PageMatches(texts, typed) {
        words := []
        for word in StrSplit(StrLower(Trim(typed)), " ")
            if (word != "")
                words.Push(word)
        matches := Map()
        if !words.Length
            return matches
        for entry in texts {
            if (matches.Has(entry.Page) && IsObject(matches[entry.Page]))
                continue
            matched := true
            for word in words
                if !(InStr(entry.Text, word) > 0 || InStr(entry.Name, word) > 0) {
                    matched := false
                    break
                }
            if matched
                matches[entry.Page] := entry.Ctrl
        }
        return matches
    }

    ; The controls of page that match what was typed (SearchTexts' order): as PageMatches, but each needs at least one word in its own
    ; text (a word that is only in the page's name would mark every setting of that page)
    static MatchedControls(texts, page, typed) {
        words := []
        for word in StrSplit(StrLower(Trim(typed)), " ")
            if (word != "")
                words.Push(word)
        found := []
        if !words.Length
            return found
        for entry in texts {
            if (entry.Page != page || !IsObject(entry.Ctrl))
                continue
            matched := true, own := false
            for word in words {
                inText := InStr(entry.Text, word) > 0
                if !(inText || InStr(entry.Name, word) > 0) {
                    matched := false
                    break
                }
                own := own || inText
            }
            if (matched && own)
                found.Push(entry.Ctrl)
        }
        return found
    }

    ;--- a page with tabs (PrefsForm.Tabs) ---
    static TabOf(page, ctrl) => (page.HasOwnProp("Tab") && IsObject(ctrl)) ? page.TabOf.Get(ctrl.Hwnd, 0) : 0   ; the tab a control is on, 0: on none, always shown
    static OnShownTab(page, ctrl) => (tab := PreferencesWindow.TabOf(page, ctrl)) = 0 || tab = page.Tab.Value
    static OnTab() {                                                        ; another tab was chosen
        if HotkeyBox.Boxes.Has(DllCall("GetFocus", "Ptr"))                  ; Ctrl+Page Up / Down: the focus goes to the first box of the tab, and a hotkey box would record
            PreferencesWindow.Pages[PreferencesWindow._page].Tab.Focus(), HotkeyBox.CancelActive()
        InfoTip.Hide()
        if IsObject(PreferencesWindow._matches)
            PreferencesWindow._ShowMarks()
    }
    static ShowTab(number) {
        if !IsObject(PreferencesWindow.Gui)
            return
        page := PreferencesWindow.Pages[PreferencesWindow._page]
        if (page.HasOwnProp("Tab") && number >= 1 && number <= page.TabCount)
            page.Tab.Choose(number), PreferencesWindow.OnTab()
    }
    ; Shows the page a setting is on, and its tab when the page has tabs (it may show another one, as it was left)
    static ShowSetting(pageKey, path) {
        PreferencesWindow._SelectRow(PreferencesWindow._PageIndex(pageKey))
        for bind in PreferencesWindow.Binds
            if (bind.Path = path)
                return PreferencesWindow.ShowTab(bind.Tab)
    }
    ; The settings of the page shown that match, "" / none while not searching
    static _Found() => (IsObject(PreferencesWindow._matches) && IsObject(PreferencesWindow._searchTexts) && PreferencesWindow._page)
        ? PreferencesWindow.MatchedControls(PreferencesWindow._searchTexts, PreferencesWindow._page, PreferencesWindow._typed) : []
    ; Searching: the tab of the first matching setting, unless one can be seen already
    static _ShowMatchTab() {
        page := PreferencesWindow.Pages[PreferencesWindow._page], found := PreferencesWindow._Found()
        for ctrl in found
            if PreferencesWindow.OnShownTab(page, ctrl)
                return
        if found.Length
            page.Tab.Choose(PreferencesWindow.TabOf(page, found[1]))
    }

    ; The bars beside the matching settings of the page (and tab) shown: as many as needed (made once, kept hidden), each as high as its control,
    ; in the margin between the page list and the page (left of ContentX)
    static _ShowMarks(repaint := true) {
        if !IsObject(PreferencesWindow.Gui)
            return
        found := []
        for ctrl in PreferencesWindow._Found()
            if PreferencesWindow.OnShownTab(PreferencesWindow.Pages[PreferencesWindow._page], ctrl)
                found.Push(ctrl)
        bgr := DllCall("GetSysColor", "Int", 13, "UInt")                    ; COLOR_HIGHLIGHT
        color := Format("{:02X}{:02X}{:02X}", bgr & 0xFF, (bgr >> 8) & 0xFF, (bgr >> 16) & 0xFF)
        while (PreferencesWindow._marks.Length < found.Length)
            PreferencesWindow._marks.Push(PreferencesWindow.Gui.Add("Text", "x" (PrefsForm.ContentX - 9) " y0 w3 h10 Hidden Background" color))
        for index, mark in PreferencesWindow._marks {
            if (index <= found.Length) {
                found[index].GetPos(, &y, , &h)
                mark.Move(, y, , h)
                mark.Visible := true
            } else if mark.Visible {
                mark.Visible := false
            }
        }
        if (repaint && PreferencesWindow._pageListHwnd)
            DllCall("RedrawWindow", "Ptr", PreferencesWindow.Gui.Hwnd, "Ptr", PreferencesWindow._PageArea(), "Ptr", 0, "UInt", 0x185)
    }

    ; The next page with a match after page from (step 1) or before it (step -1), going round at the ends; 0 when there is none
    static NextMatch(matches, from, step) {
        pages := []
        for page in matches                                                 ; a Map lists number keys in order
            pages.Push(page)
        if !pages.Length
            return 0
        Loop pages.Length {
            page := pages[step > 0 ? A_Index : pages.Length - A_Index + 1]
            if (step > 0 ? page > from : page < from)
                return page
        }
        return pages[step > 0 ? 1 : pages.Length]
    }

    ; The control to put the focus on for a match on the page: the control itself when it takes the focus (check box, button), else the
    ; one nearest to it up or down (a label's box on its row, the setting above a description, the first setting below a section title);
    ; for a match in the page's name only, the page's first one. -> "" when the page has none
    static FocusTarget(controls, target) {
        best := "", bestDistance := ""
        if IsObject(target) {
            target.GetPos(, &targetY, , &targetH)
            middle := targetY + targetH / 2
        }
        for ctrl in controls {
            if (!ctrl.Enabled || TextTools.Match(ctrl.Type, "i)^(Text|GroupBox|Pic|Picture|Progress|UpDown)$") > 0)
                continue
            if !IsObject(target)
                return ctrl
            if (ctrl = target)
                return ctrl
            ctrl.GetPos(, &y, , &h)
            distance := Abs(y + h / 2 - middle)
            if (bestDistance = "" || distance < bestDistance)
                best := ctrl, bestDistance := distance
        }
        return best
    }

    static _GoToMatch() {
        matches := PreferencesWindow._matches, page := PreferencesWindow._page
        if !(IsObject(matches) && matches.Has(page))
            return
        shown := PreferencesWindow.Pages[page], target := matches[page], controls := []
        if shown.HasOwnProp("Tab") {                                        ; the first match on the tab shown; back to one with a match when the user went to another
            PreferencesWindow._ShowMatchTab(), PreferencesWindow._ShowMarks()
            for ctrl in PreferencesWindow._Found()
                if (PreferencesWindow.OnShownTab(shown, ctrl) && target := ctrl)
                    break
        }
        for ctrl in shown.Controls
            if (PreferencesWindow.TabOf(shown, ctrl) = PreferencesWindow.TabOf(shown, target))
                controls.Push(ctrl)
        if IsObject(ctrl := PreferencesWindow.FocusTarget(controls, target))
            ctrl.Focus()
    }

    ; Keys in the search box: Enter goes to the match (not the OK button), ↓ ↑ to the next / previous page with one, Esc empties the box
    static _OnSearchKey(vk, hwnd) {
        if !(IsObject(box := PreferencesWindow._searchBox) && hwnd = box.Hwnd)
            return
        switch vk {
            case 0x0D:                                                      ; VK_RETURN
                PreferencesWindow._GoToMatch()
                return 0
            case 0x28, 0x26:                                                ; VK_DOWN, VK_UP
                if !IsObject(PreferencesWindow._matches)
                    return
                if (next := PreferencesWindow.NextMatch(PreferencesWindow._matches, PreferencesWindow._page, vk = 0x28 ? 1 : -1))
                    PreferencesWindow._SelectRow(next)
                return 0
            case 0x1B:                                                      ; VK_ESCAPE
                if (box.Value = "")
                    return
                box.Value := ""
                PreferencesWindow._Search()                                 ; (at once, whether or not Change comes for a change made here)
                return 0
        }
    }

    ; "Send to" while Preferences is open: switch to the Commands page and add the files / folders to the list; they are saved by OK / Apply
    ; (writing to the settings file directly would be overwritten by the next save). As without Preferences open: one opens the edit dialog
    ; (editing the existing command if there is one), several are added directly, skipping existing ones
    static AddCommands(paths) {
        PreferencesWindow.Show("Prefs.Page.Commands")
        list := PreferencesWindow._lists["CustomCommands"]
        if (paths.Length = 1) {
            existing := CustomCommandProvider.FindByTarget(paths[1], list.Items)
            if IsObject(existing) {
                App.Notify(I18n.T("Custom.Exists", existing["Title"]), 2500)
                list.Edit.Call(existing)
            } else {
                list.Insert.Call(CustomCommandProvider.FromPath(paths[1]))
            }
            return
        }
        added := 0, skipped := 0
        for target in paths {
            if IsObject(CustomCommandProvider.FindByTarget(target, list.Items)) {
                skipped += 1
                continue
            }
            list.Append.Call(CustomCommandProvider.FromPath(target))
            added += 1
        }
        App.Notify(I18n.T("Custom.AddedMany", added) (skipped ? " " I18n.T("Custom.SkippedExisting", skipped) : ""), 3000)
    }

    static OK() {
        if PreferencesWindow._dirty
            PreferencesWindow.Save(false)
        else
            PreferencesWindow.Close()
    }

    static Apply() {
        if PreferencesWindow._dirty
            PreferencesWindow.Save(true)
    }

    ; true = not closed (there were changes and the user chose to keep editing)
    static Cancel() {
        if (PreferencesWindow._dirty && MsgBox(I18n.T("Prefs.DiscardChanges"), I18n.T("Prefs.Title"), "YesNo Icon? Default2 Owner" PreferencesWindow.Gui.Hwnd) != "Yes")
            return true
        PreferencesWindow.Close()
        return false
    }

    static Help() {
        page := PreferencesWindow.Pages[Max(1, PreferencesWindow._page)]
        ActionCatalog.OpenUrl(HelpProvider.WikiPage(page.Wiki))
    }

    ; the Wiki page for each page (Help button / F1)
    static WikiPage(nameKey) {
        static pages := Map("Prefs.Page.General", "Configuration", "Prefs.Page.Window", "Usage", "Prefs.Page.Keyboard", "Hotkeys", "Prefs.Page.Appearance", "Themes"
                          , "Prefs.Page.Features", "Usage", "Prefs.Page.Applications", "Configuration", "Prefs.Page.FileSearch", "File-Search"
                          , "Prefs.Page.FileIndex", "File-Search", "Prefs.Page.Commands", "Custom-Commands", "Prefs.Page.Variables", "Custom-Commands", "Prefs.Page.Selection", "Usage", "Prefs.Page.Snippets", "Snippets"
                          , "Prefs.Page.Clipboard", "Clipboard", "Prefs.Page.WebSearch", "Web-Search", "Prefs.Page.Calculator", "Calculator"
                          , "Prefs.Page.Scripts", "Scripts", "Prefs.Page.Hotkeys", "Hotkeys", "Prefs.Page.Sync", "Sync-Tasks", "Prefs.Page.QuickSwitch", "Quick-Switch"
                          , "Prefs.Page.QSPanel", "Quick-Switch-Panel", "Prefs.Page.DateStamp", "Date-Stamp", "Prefs.Page.Screenshot", "Screenshots", "Prefs.Page.Usage", "Usage")
        return pages.Has(nameKey) ? pages[nameKey] : "Configuration"
    }

    ; own: a handle for a Picture control, which destroys it with the window; otherwise one handle for drawing, kept
    static ShieldIcon(size, own := false) {
        static drawn := Map()
        if (!own && drawn.Has(size))
            return drawn[size]
        hIcon := 0
        DllCall("user32\PrivateExtractIconsW", "WStr", "imageres.dll", "Int", -78, "Int", size, "Int", size, "Ptr*", &hIcon, "Ptr", 0, "UInt", 1, "UInt", 0)
        if !hIcon
            hIcon := DllCall("LoadImageW", "Ptr", 0, "Ptr", 32518, "UInt", 1, "Int", size, "Int", size, "UInt", 0x8000, "Ptr")   ; IDI_SHIELD, IMAGE_ICON, LR_SHARED
        if !own
            drawn[size] := hIcon
        return hIcon
    }

    ; UAC shield right after the checkbox text: changing the option asks for UAC (imageres.dll icon 78, as for "Run as
    ; administrator" in the actions panel; IDI_SHIELD when missing). A checkbox can't hold an icon (BCM_SETSHIELD is for
    ; buttons only), so it is a picture beside it, not on top: one over the checkbox was painted over when it was enabled / disabled
    static _ShieldAfter(check) {
        if !(hIcon := PreferencesWindow.ShieldIcon(Win.Scale(16), true))
            return
        check.GetPos(&x, &y, , &h)
        textW := Ceil(Win.TextExtent(check.Hwnd, check.Text) * 96 / A_ScreenDPI)
        check.Move(, , 18 + textW + 2)                                      ; box and gap + text: the checkbox ends where its text does
        saved := PrefsForm._y
        PrefsForm._y := y + (h - 16) // 2
        try PrefsForm.Add("Picture", "x" (x + 18 + textW + 6) " w16 h16", "HICON:" hIcon)
        PrefsForm._y := saved
    }

    ; The helper for administrator windows (AdminHelper) has one scheduled task for both its options: Keyboard → "also in administrator windows"
    ; and Quick Switch → "programs running as administrator". Turning the first of them on creates it, turning the last one off deletes it (one
    ; UAC prompt each). If creating fails or UAC is canceled, say which and turn the options just turned on off again; when ALTRun's folder can be
    ; changed without administrator rights, say what that means and turn them on only if the user still wants it.
    ; false = don't save (the user chose to go back and change it)
    static _ApplyAdminHelper(working) {
        keyboard := working["Keyboard"], jumps := working["Extensions"]["QuickSwitch"]
        if (keyboard.Has("CapsLockElevated") && keyboard["CapsLockElevated"] && !CapsLockSwitch.IsMode(keyboard["CapsLock"]))
            keyboard["CapsLockElevated"] := 0                               ; the option has no effect while CapsLock works as usual
        was := AdminHelper.TaskWanted(AppSettings.Keyboard, AppSettings.Extension("QuickSwitch"))
        now := AdminHelper.TaskWanted(keyboard, jumps)
        if (now && !was && (folder := AdminHelper.WritableFolder()) != ""
            && MsgBox(I18n.T("Prefs.CapsLockElevatedWritable", folder), I18n.T("Prefs.Title"), "YesNo Icon! Default2 Owner" PreferencesWindow.Gui.Hwnd) != "Yes")
            keyboard["CapsLockElevated"] := jumps["AdminDialogs"] := 0, now := false   ; the other settings are saved; the options stay off
        if (now && !was && (code := AdminHelper.Install()) != 0) {
            MsgBox(AdminHelper.FailedText(code), I18n.T("Prefs.Title"), "Icon! Owner" PreferencesWindow.Gui.Hwnd)
            keyboard["CapsLockElevated"] := jumps["AdminDialogs"] := 0
        } else if (was && !now) {
            AdminHelper.Uninstall()
        }
        return true
    }

    ; "Launch ALTRun at login" as it really is: off when it was turned off in Task Manager → Startup apps (saving then keeps it off)
    static ShowActualStartup(working, offInTaskManager := "") {
        general := working["General"]
        if (offInTaskManager = "")
            offInTaskManager := general["LaunchAtLogin"] && App.LaunchOffInTaskManager()
        if offInTaskManager
            general["LaunchAtLogin"] := 0
    }

    ; Command line "-Preferences page [x y]" (reopening after Apply) -> {Page (a page key, or 1), Tab, X, Y}. page is the page's name, the key
    ; without "Prefs.Page." (e.g. "Hotkeys", "QSPanel"; any case), "Screenshot:2" for its second tab; a number still works (in the current order)
    static ParseArgs(args) {
        value(i) => (args.Length >= i && IsInteger(args[i])) ? Integer(args[i]) : ""
        page := 1, tab := 1
        if (args.Length >= 2) {
            args := args.Clone()
            if TextTools.Match(args[2], "^(.+):(\d)$", &m)
                args[2] := m[1], tab := Integer(m[2])
            if IsInteger(args[2])
                page := (args[2] >= 1 && args[2] <= PreferencesWindow.PageKeys.Length) ? PreferencesWindow.PageKeys[Integer(args[2])] : 1
            else
                for key in PreferencesWindow.PageKeys
                    if (PreferencesWindow.PageName(key) = args[2])
                        page := key
        }
        return {Page: page, Tab: tab, X: value(3), Y: value(4)}
    }

    ; A page's name on the command line: its key without "Prefs.Page." ("Prefs.Page.Hotkeys" -> "Hotkeys")
    static PageName(key) => TextTools.Replace(key, "^Prefs\.Page\.")

    ; The regular expression boxes (Exclude on Applications and Search Sources): the first one that isn't valid -> {Page (index in PageKeys),
    ; Label, Error}; "" when they all are
    static BadPattern(working) {
        for field in [["Applications", "Exclude", "Prefs.AppExclude", "Prefs.Page.Applications"], ["FileSearch", "ScopeExclude", "Prefs.ScopeExclude", "Prefs.Page.FileIndex"]]
            if ((problem := TextTools.RegexError(working["Features"][field[1]][field[2]])) != "")
                for index, key in PreferencesWindow.PageKeys
                    if (key = field[4])
                        return {Page: index, Label: I18n.T(field[3]), Error: problem}
        return ""
    }

    ; reopen: Apply = reload and reopen on the same page at the same position; OK = only reload in the background
    static Save(reopen := true) {
        for bind in PreferencesWindow.Binds
            PreferencesWindow.SetPath(PreferencesWindow.Working, bind.Path, bind.Read.Call())
        ; with what was saved elsewhere since Preferences opened. A copy: when nothing is saved in the end, Working stays what the pages show
        settings := SettingsMerge.Merge(PreferencesWindow._opened, PreferencesWindow.DeepCopy(PreferencesWindow.Working), PreferencesWindow.DeepCopy(AppSettings.Data))
        general := settings["General"]
        appearance := settings["Appearance"]
        AppSettings.ClampNumbers(settings)                                  ; e.g. an empty number box (0) or a width narrower than the status bar
        AppSettings.EnsureShowHotkey(settings)                              ; empty only with the second hotkey or double-tap set
        if IsObject(bad := PreferencesWindow.BadPattern(settings)) {                      ; nothing is saved: a bad pattern would only be ignored later
            PreferencesWindow._SelectRow(bad.Page)
            MsgBox(I18n.T("Prefs.BadPattern", bad.Label, I18n.T(PreferencesWindow.PageKeys[bad.Page]), bad.Error), I18n.T("Prefs.Title"), "Icon! Owner" PreferencesWindow.Gui.Hwnd)
            return
        }
        clash := PreferencesWindow.DuplicateHotkey(PreferencesWindow._GlobalHotkeys(settings))
        if (IsObject(clash) && MsgBox(I18n.T("Prefs.HotkeyClash", HotkeyBox.Label(clash.Key), clash.First, clash.Second)
                , I18n.T("Prefs.Title"), "YesNo Icon! Default2 Owner" PreferencesWindow.Gui.Hwnd) != "Yes")
            return
        ; as a whole: the search window's place now (it may have been dragged since), or the default after "Reset"
        appearance["Position"] := PreferencesWindow.DeepCopy((PreferencesWindow._positionReset ? PreferencesWindow.Working["Appearance"] : AppSettings.Appearance)["Position"])

        if !PreferencesWindow._ApplyAdminHelper(settings)
            return
        if (moved := ScriptProvider.FollowFolder(settings, AppSettings.Feature("Scripts")["Folder"], settings["Features"]["Scripts"]["Folder"]))
            Logger.Debug("PreferencesWindow: another Scripts folder, " moved " script hotkeys follow their files")
        stale := PreferencesWindow.StaleIndexes(AppSettings.Data, settings)
        persistBefore := AppSettings.Feature("Clipboard")["Persist"]
        before := AppSettings.Data, AppSettings.Data := settings
        if !AppSettings.Save()
            return AppSettings.Data := before
        for page in PreferencesWindow.Pages                                 ; a page whose change is for something running now
            if (page.HasOwnProp("OnSaved") && IsObject(page.OnSaved))
                page.OnSaved.Call()
        ; saving the clipboard history was turned off: the history saved so far stays on disk unless the user wants it gone (pinned entries too)
        if (persistBefore && !AppSettings.Feature("Clipboard")["Persist"] && (FileExist(ClipboardProvider.File) || DirExist(ClipboardProvider.Folder))
            && MsgBox(I18n.T("Prefs.ClipPersistDelete"), I18n.T("Prefs.Title"), "YesNo Icon? Default2 Owner" PreferencesWindow.Gui.Hwnd) = "Yes")
            ClipboardProvider.DeleteSaved()
        if general["LaunchAtLogin"]                                         ; ticked: on in Task Manager → Startup apps too
            App.TurnOnInTaskManager()
        if stale.Apps                                                       ; the index scope changed: rescan in the background after restarting (the old index is used until then)
            ApplicationProvider.ExpireCache()
        if stale.Files
            FileIndex.ExpireCache()
        shown := PreferencesWindow.Pages[Max(1, PreferencesWindow._page)], page := PreferencesWindow.PageName(shown.Key) (shown.HasOwnProp("Tab") ? ":" shown.Tab.Value : "")
        WinGetPos(&x, &y, , , PreferencesWindow.Gui.Hwnd)
        PreferencesWindow.Close()
        App.Restart(reopen ? "-Preferences " page " " x " " y : "-Reloaded")
    }

    ;---------------------------------------------------------------------------
    ; Pages
    ;---------------------------------------------------------------------------
    ; how each page is built (a BuildXxx of PrefsPages / PrefsSearchPages / PrefsListPages / PrefsToolPages), by page key
    static PageBuilders := Map("Prefs.Page.General", () => PrefsPages.BuildGeneral(), "Prefs.Page.Window", () => PrefsPages.BuildWindow(), "Prefs.Page.Keyboard", () => PrefsPages.BuildKeyboard()
        , "Prefs.Page.Appearance", () => PrefsPages.BuildAppearance(), "Prefs.Page.Features", () => PrefsPages.BuildFeatures(), "Prefs.Page.Applications", () => PrefsSearchPages.BuildApplications()
        , "Prefs.Page.FileSearch", () => PrefsSearchPages.BuildFileSearch(), "Prefs.Page.FileIndex", () => PrefsSearchPages.BuildFileIndex(), "Prefs.Page.WebSearch", () => PrefsListPages.BuildWebSearch()
        , "Prefs.Page.Calculator", () => PrefsSearchPages.BuildCalculator(), "Prefs.Page.Clipboard", () => PrefsSearchPages.BuildClipboard(), "Prefs.Page.Snippets", () => PrefsListPages.BuildSnippets()
        , "Prefs.Page.Commands", () => PrefsListPages.BuildCommands(), "Prefs.Page.Scripts", () => PrefsListPages.BuildScripts(), "Prefs.Page.Selection", () => PrefsListPages.BuildSelection(), "Prefs.Page.Hotkeys", () => PrefsListPages.BuildHotkeys()
        , "Prefs.Page.Variables", () => PrefsListPages.BuildVariables()
        , "Prefs.Page.QuickSwitch", () => PrefsToolPages.BuildQuickSwitch(), "Prefs.Page.QSPanel", () => PrefsToolPages.BuildQuickSwitchPanel(), "Prefs.Page.DateStamp", () => PrefsToolPages.BuildDateStamp(), "Prefs.Page.Screenshot", () => PrefsToolPages.BuildScreenshot()
        , "Prefs.Page.Sync", () => PrefsToolPages.BuildSync(), "Prefs.Page.Usage", () => PrefsToolPages.BuildUsage(), "Prefs.Page.Advanced", () => PrefsToolPages.BuildAdvanced())
    static _helpButton := ""
    ; Builds every page (for the tests that check each page's layout)
    static BuildAll() {
        Loop PreferencesWindow.Pages.Length
            PreferencesWindow._BuildPage(A_Index)
    }

    ; Builds a page (does nothing if already built). Each page has a fixed left column width (set for the Chinese / English labels); when another language's labels are longer and don't fit,
    ; the left column is widened to the actual text width and the page built again (the controls from the first build are hidden and unused; the width is remembered so later openings build once).
    ; Building is Critical: PrefsForm keeps the page being built in static fields (_current, _y, Wider ...), and a page switch that interrupted a build (holding ↓)
    ; started the next page there, so the rest of the first page went into the second page's control list. The other threads (switches, Esc / close button) run after it.
    ; A builder can still close the window (or Sleep(-1) below lets a close through): then Gui is "", add no more controls and return false
    static _BuildPage(index) {
        wasCritical := A_IsCritical, wasBuilding := PreferencesWindow._building
        Critical
        try {
            if !IsObject(PreferencesWindow.Gui)
                return false
            page := PreferencesWindow.Pages[index]
            if page.Built
                return false
            wasReady := PreferencesWindow._ready
            PreferencesWindow._ready := false                               ; values the program fills in don't count as changes (as right after opening)
            PreferencesWindow._building := true
            Loop 2 {
                PrefsForm.Wider := Map(), binds := PreferencesWindow.Binds.Length
                try page.Builder.Call()
                catch as e {
                    if IsObject(PreferencesWindow.Gui)
                        throw e
                    Logger.Debug("PreferencesWindow: closed while building " page.Key)
                    return false
                }
                if (!PrefsForm.Wider.Has(page.Key) || A_Index = 2)
                    break
                PrefsForm.LabelWidths[I18n.Lang " " page.Key] := PrefsForm.Wider[page.Key]
                for ctrl in page.Controls
                    ctrl.Visible := false, ctrl.Enabled := false
                if (PreferencesWindow.Binds.Length > binds)
                    PreferencesWindow.Binds.RemoveAt(binds + 1, PreferencesWindow.Binds.Length - binds)
            }
        } finally {
            PreferencesWindow._building := wasBuilding
            Critical(wasCritical)
        }
        if !IsObject(PreferencesWindow.Gui)
            return false
        if IsObject(PreferencesWindow._helpButton)                          ; the window is already built: new controls move before the bottom buttons (Tab order)
            PreferencesWindow._BeforeButtons(page.Controls)
        if wasReady {                                                       ; handle the notifications the controls sent while building (Change events) first, then start recording changes
            Sleep(-1)
            PreferencesWindow._ready := true
        }
        if !IsObject(PreferencesWindow.Gui)                                 ; the window was closed during Sleep
            return false
        return true
    }

    ; Puts the controls in order before the "Help" button (Tab follows the controls' Z order: list -> page -> bottom buttons)
    static _BeforeButtons(controls) {
        after := DllCall("GetWindow", "Ptr", PreferencesWindow._helpButton.Hwnd, "UInt", 3, "Ptr")   ; GW_HWNDPREV
        for ctrl in controls {
            DllCall("SetWindowPos", "Ptr", ctrl.Hwnd, "Ptr", after, "Int", 0, "Int", 0, "Int", 0, "Int", 0, "UInt", 0x13)   ; NOSIZE | NOMOVE | NOACTIVATE
            after := ctrl.Hwnd
        }
    }

    ;---------------------------------------------------------------------------
    ; Data helpers (pure functions, with unit tests)
    ;---------------------------------------------------------------------------
    ; Every hotkey -> [{Key, Label, WinTitle, Entry}...]: the hotkeys set on other pages that work in every window (OtherHotkeys: the show hotkey,
    ; the second show hotkey, the selection hotkey, clipboard history and snippets when on), and each custom hotkey (Entry = its Map, named as in the Hotkeys
    ; list; WinTitle = the windows it works in, "" = all). Quick switch and date stamp only work in particular windows (two Ctrl+D are fine), so they aren't included.
    ; value(path): reads a setting; Preferences passes one reading its boxes (BoundValue), which may not be applied yet
    static AllHotkeys(data, value := "") {
        if !HasMethod(value)
            value := (path) => PreferencesWindow.GetPath(data, path)
        list := []
        add(key, label, winTitle := "", entry := "") => (Trim(key) != "") ? list.Push({Key: key, Label: label, WinTitle: winTitle, Entry: entry}) : ""
        for each in PreferencesWindow.OtherHotkeys(data, value)
            if each.Global
                add(each.Key, each.Name)
        commands := (data.Has("CustomCommands") && data["CustomCommands"] is Array) ? data["CustomCommands"] : []
        if (data.Has("Hotkeys") && data["Hotkeys"] is Array)
            for entry in data["Hotkeys"]
                if (entry is Map && entry.Has("Key"))
                    add(entry["Key"], I18n.T("Prefs.Page.Hotkeys") " (" HotkeyEditor.ListText(entry, commands) ")", entry.Has("WinTitle") ? Trim(entry["WinTitle"]) : "", entry)
        return list
    }

    ; The hotkeys set on other pages, of the features that are on -> [{Key ("" = none set), Path, Name, Purpose, Page, Global}...]
    ; Name: as a clash names it; Purpose: what it does (the Hotkeys page lists them under "Other hotkeys"); Page: the key of the page it is set on;
    ; Global: works in every window (quick switch and date stamp only in dialogs / file managers). value(path) as in AllHotkeys
    static OtherHotkeys(data, value := "") {
        if !HasMethod(value)
            value := (path) => PreferencesWindow.GetPath(data, path)
        list := []
        add(path, name, purpose, page, everywhere := true) => list.Push({Key: Trim(value(path)), Path: path, Name: name, Purpose: I18n.T(purpose), Page: page, Global: everywhere})
        add("General.Hotkey", I18n.T("Prefs.Hotkey"), "Prefs.Other.Show", "Prefs.Page.General")
        add("General.SecondaryHotkey", I18n.T("Prefs.SecondaryHotkey"), "Prefs.Other.Show2", "Prefs.Page.General")
        add("General.SelectionHotkey", I18n.T("Prefs.SelectionHotkey"), "Prefs.Other.Selection", "Prefs.Page.Selection")
        add("General.SelectionOpenHotkey", I18n.T("Prefs.SelectionOpenHotkey"), "Prefs.Other.SelectionOpen", "Prefs.Page.Selection")
        if value("Features.Clipboard.Enabled")
            add("Features.Clipboard.Hotkey", I18n.T("Prefs.Page.Clipboard"), "Prefs.Other.Clipboard", "Prefs.Page.Clipboard")
        if value("Features.Snippets.Enabled")
            add("Features.Snippets.Hotkey", I18n.T("Prefs.Page.Snippets"), "Prefs.Other.Snippets", "Prefs.Page.Snippets")
        if value("Features.Screenshot.Enabled")
            add("Features.Screenshot.Hotkey", I18n.T("Prefs.Page.Screenshot"), "Prefs.Other.Screenshot", "Prefs.Page.Screenshot")
        if value("Extensions.QuickSwitch.Enabled") {
            add("Extensions.QuickSwitch.Hotkey", I18n.T("Prefs.Page.QuickSwitch"), "Prefs.Other.QuickSwitch", "Prefs.Page.QuickSwitch", false)
            add("Extensions.QuickSwitch.MenuHotkey", I18n.T("Prefs.Page.QSPanel"), "Prefs.Other.QSMenu", "Prefs.Page.QSPanel", false)
        }
        if value("Extensions.AutoDate.Enabled")
            add("Extensions.AutoDate.Hotkey", I18n.T("Prefs.Page.DateStamp"), "Prefs.Other.DateStamp", "Prefs.Page.DateStamp", false)
        return list
    }

    ; Global hotkeys (not tied to a window) -> [{Key, Label, WinTitle, Entry}...] (see AllHotkeys)
    static _GlobalHotkeys(data) {
        list := []
        for each in PreferencesWindow.AllHotkeys(data)
            if (each.WinTitle = "")
                list.Push(each)
        return list
    }

    ; A setting as Preferences shows it now: the box bound to it (changed but not applied yet), otherwise Working
    static BoundValue(path) {
        for bind in PreferencesWindow.Binds
            if (bind.Path = path)
                return bind.Read.Call()
        return PreferencesWindow.GetPath(PreferencesWindow.Working, path)
    }

    ; The first duplicate hotkey -> {Key, First, Second} (the names of both); "" without duplicates. ~ * $ don't change whether it is the same key.
    ; Two hotkeys clash when one key press triggers both: Alt+Space clashes with LAlt+Space (either side includes the left one), LAlt+Space
    ; and RAlt+Space don't
    static DuplicateHotkey(list) {
        seen := []
        for entry in list {
            parts := PreferencesWindow.HotkeyParts(entry.Key)
            for before in seen
                if PreferencesWindow.SameKeyPress(before.Parts, parts)
                    return {Key: entry.Key, First: before.Label, Second: entry.Label}
            seen.Push({Parts: parts, Label: entry.Label})
        }
        return ""
    }

    ; "~<!^C" -> {Key: "c", Mods: Map("^", "", "!", "<")}: the key in lower case and each modifier with its side ("<" left, ">" right, "" either)
    static HotkeyParts(hk) {
        hk := StrLower(TextTools.Replace(Trim(hk), "^[~*$]+")), mods := Map(), side := "", i := 1
        while (i < StrLen(hk) && InStr("<>^!+#", c := SubStr(hk, i, 1))) {
            if InStr("<>", c)
                side := c
            else
                mods[c] := side, side := ""
            i++
        }
        return {Key: SubStr(hk, i), Mods: mods}
    }

    ; Whether two HotkeyParts are one key press (a modifier without a side matches either side)
    static SameKeyPress(a, b) {
        if (a.Key != b.Key || a.Mods.Count != b.Mods.Count)
            return false
        for m, side in a.Mods
            if !(b.Mods.Has(m) && (side = "" || b.Mods[m] = "" || side = b.Mods[m]))
                return false
        return true
    }

    ; Pure function: whether the scan scope of the application index / file index changed between before and after saving -> {Apps, Files}
    static StaleIndexes(before, after) {
        changed(group, keys) {
            for key in keys
                if (JSON.Stringify(PreferencesWindow.GetPath(before, group "." key)) != JSON.Stringify(PreferencesWindow.GetPath(after, group "." key)))
                    return true
            return false
        }
        variables := JSON.Stringify(PreferencesWindow.GetPath(before, "EnvironmentVariables")) != JSON.Stringify(PreferencesWindow.GetPath(after, "EnvironmentVariables"))   ; folders can use them (#829)
        return {Apps: variables || changed("Features.Applications", ["Folders", "FileTypes", "Exclude", "Depth"])
              , Files: variables || changed("Features.FileSearch", ["ScopeFolders", "ScopeDepth", "ScopeExclude", "MaxEntries"])}
    }

    static DeepCopy(value) {
        return JSON.Parse(JSON.Stringify(value))
    }

    static GetPath(data, path) {
        node := data
        for key in StrSplit(path, ".") {
            if !(node is Map) || !node.Has(key)
                return ""
            node := node[key]
        }
        return node
    }

    static SetPath(data, path, value) {
        keys := StrSplit(path, ".")
        node := data
        Loop keys.Length - 1 {
            key := keys[A_Index]
            if !(node.Has(key) && node[key] is Map)
                node[key] := Map()
            node := node[key]
        }
        node[keys[keys.Length]] := value
    }
}
