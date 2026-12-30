;===============================================================================
; PrefsPages.ahk - the pages of the Preferences window: the first group (General, Search Window, Keyboard, Appearance, Features) (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The pages are in four classes, one file each, by the groups of the page list:
;   PrefsPages        General, Search Window, Keyboard, Appearance, Features; RowButton / OpenFolder, used by the other pages too
;   PrefsSearchPages  Applications, File Search, Search Sources, Calculator, Clipboard
;   PrefsListPages    Custom Commands, Content Types, Snippets, Web Search, Scripts, Hotkeys (the lists: keys, import / export)
;   PrefsToolPages    Quick Switch, Dialog Panel, Type to Search, Date Stamp, Folder Sync, Usage, Advanced (data folder)
; One BuildXxx method per page (PreferencesWindow.PageBuilders: page key -> builder; the order of the list is PreferencesWindow.PageKeys), built with the helpers in PrefsForm,
; plus the actions of their buttons (import / export snippets, change the data folder, usage statistics...).
; PreferencesWindow builds a page the first time it is shown (see PreferencesWindow._BuildPage).
;===============================================================================

class PrefsPages {
    ; On two tabs: how ALTRun is opened, starts and adds itself to Windows / its language and the programs it opens things with. Names on the
    ; left, every box, check box and description at one line; what depends on a box is right below it, grayed out while it doesn't apply
    static BuildGeneral() {
        PrefsForm.BeginPage("Prefs.Page.General", 130, true)
        Opening() {
            PrefsForm.Section("Prefs.Section.Opening")
            PrefsForm.Row("General.Hotkey", "Prefs.Hotkey", 190, "hotkey")
            PrefsForm.Row("General.SecondaryHotkey", "Prefs.SecondaryHotkey", 190, "hotkey")
            sides := PrefsForm.TitledCheck("General.HotkeySides", "Prefs.General.Sides", "Prefs.HotkeySides")   ; how the hotkey boxes record, on every page: takes effect at once
            sides.OnEvent("Click", (ctrl, *) => HotkeyBox.Sides := ctrl.Value = 1)
            keys := ["", "Ctrl", "Shift", "LCtrl", "RCtrl", "LShift", "RShift", "LAlt"], labels := [I18n.T("Prefs.DoubleTap.None"), I18n.T("Prefs.DoubleTap.Ctrl"), I18n.T("Prefs.DoubleTap.Shift")
                , I18n.T("Prefs.DoubleTap.LCtrl"), I18n.T("Prefs.DoubleTap.RCtrl"), I18n.T("Prefs.DoubleTap.LShift"), I18n.T("Prefs.DoubleTap.RShift"), I18n.T("Prefs.DoubleTap.LAlt")]
            doubleTap := PrefsForm.Row("General.DoubleTap", "Prefs.DoubleTap", 190, "choice", keys, labels).Box
            notInGames := PrefsForm.Checks(["General.DoubleTapNotInGames", "Prefs.DoubleTapNotInGames"])[1]
            singleTap := PreferencesWindow.GetPath(PreferencesWindow.Working, "General.SingleTap") != ""   ; only in ALTRun.json: ignored in games by the same setting
            update := (*) => notInGames.Enabled := singleTap || doubleTap.Value > 1
            update(), doubleTap.OnEvent("Change", update)
            PrefsForm.Section("Prefs.Section.Startup")
            PrefsForm.TitledCheck("General.LaunchAtLogin", "Prefs.General.Startup", "Prefs.LaunchAtLogin"), PrefsForm._y += 4   ; no description: more room before the next row
            PrefsForm.TitledCheck("General.CheckForUpdates", "Prefs.General.Updates", "Prefs.CheckUpdates")
            PrefsForm.TitledCheck("General.ShowTrayIcon", "Prefs.General.Tray", "Prefs.ShowTrayIcon")
            PrefsForm.TitledCheck("General.SendToMenu", "Prefs.General.Menus", "Prefs.SendToMenu")
            scoop := App.ScoopShortcut() != ""                              ; Scoop's shortcut is used instead: the setting is kept for other installs
            startMenu := PrefsForm.Check("General.StartMenuShortcut", "Prefs.StartMenu", PrefsForm.InputX(), scoop ? I18n.T("Prefs.StartMenu.Scoop") : "")
            startMenu.Enabled := !scoop
        }
        Programs() {
            PrefsForm.Section("Prefs.Section.Language")
            PrefsForm.Row("General.Language", "Prefs.Language", 190, "choice", PrefsPages._LanguageValues(), PrefsPages._LanguageLabels())
            PrefsForm.Section("Prefs.Section.Programs")
            manager := PrefsForm.Row("General.FileManager", "Prefs.FileManager", "L", "file").Box
            switchToOpen := PrefsForm.Checks(["General.SwitchToOpenFolder", "Prefs.SwitchToOpenFolder"], ["General.FolderNewTab", "Prefs.FolderNewTab"])[1]
            onlyExplorer := (*) => switchToOpen.Enabled := ActionCatalog.IsExplorerSetting(manager.Value)   ; other file managers don't list their tabs
            onlyExplorer(), manager.OnEvent("Change", onlyExplorer)
            browser := PrefsForm.Row("General.Browser", "Prefs.Browser", "L", "file").Box
            Win.SetCueBanner(browser.Hwnd, I18n.T("Prefs.Browser.Empty"))      ; empty = the default browser (the parameters are explained in the wiki)
            editor := PrefsForm.Row("General.Editor", "Prefs.TextEditor", "L", "file").Box   ; scripts, ALTRun.json and logs (#908)
            Win.SetCueBanner(editor.Hwnd, I18n.T("Prefs.TextEditor.Empty"))    ; empty = Windows' program for the type, else Notepad (ActionCatalog.EditText)
        }
        PrefsForm.Tabs(["Prefs.General.Tab.Opening", Opening], ["Prefs.General.Tab.Programs", Programs])
    }

    ; Search window (the Window group of the settings), on two tabs: how it behaves and what it shows / the empty search box. One setting per
    ; row, names on the left, every box, check box and description at one line; what depends on a check box is below it, grayed out with it
    static BuildWindow() {
        PrefsForm.BeginPage("Prefs.Page.Window", 162, true)
        Behavior() {
            PrefsForm.Section("Prefs.Group.Window")
            PrefsForm.TitledCheck("Window.HideOnDeactivate", "Prefs.Window.Hiding", "Prefs.HideOnDeactivate")
            keepLast := PrefsForm.TitledCheck("Window.KeepLastQuery", "Prefs.Window.LastSearch", "Prefs.KeepLastQuery")
            keepFor := PrefsForm.Row("Window.KeepLastQueryMinutes", "Prefs.KeepLastQueryMinutes", PrefsPages.NumberW, "number").All
            update := (*) => PrefsForm._EnableAll(keepFor, keepLast.Value)
            update(), keepLast.OnEvent("Click", update)
            PrefsForm.Section("Prefs.Section.WindowResults")
            PrefsForm.TitledCheck("Window.SingleClick", "Prefs.Window.Mouse", "Prefs.SingleClick")
            PrefsForm.TitledCheck("Keyboard.SwitchToRunning", "Prefs.Window.EnterKey", "Prefs.SwitchToRunning")
            PrefsForm.Section("Prefs.Section.WindowShows")
            PrefsForm.TitledCheck("Window.MenuIcon", "Prefs.Window.Menu", "Prefs.MenuIcon")
            PrefsForm.TitledCheck("Window.StatusBar", "Prefs.Window.Bar", "Prefs.StatusBar")
        }
        EmptyBox() {
            PrefsForm.Section("Prefs.Section.EmptyText")
            placeholder := PrefsForm.Row("Window.Placeholder", "Prefs.Placeholder", 190).Box
            Win.SetCueBanner(placeholder.Hwnd, I18n.T("Search.Placeholder"))   ; empty shows the default text in gray
            PrefsForm.TitledCheck("Window.ShowTips", "Prefs.Window.Usage", "Prefs.ShowTips")   ; takes the placeholder's place
            PrefsForm.Section("Prefs.Section.EmptyItems")                   ; (#514, #670) in the order they are listed
            PrefsPages._ListedCheck("Window.ShowPinned", "Prefs.Window.Pinned", "Prefs.ShowPinned", "Prefs.EditList", (*) => PrefsPages.EditPinned())
            PrefsPages._ListedCheck("Window.ShowFrequent", "Prefs.Window.Frequent", "Prefs.ShowFrequent", "Prefs.ClearFrequent", (*) => PrefsPages.ClearFrequent()
                , "Window.FrequentCount", "Prefs.FrequentCount")
            PrefsPages._ListedCheck("Window.ShowRecent", "Prefs.Window.Recent", "Prefs.ShowRecent", "Prefs.ClearRecent", (*) => PrefsPages.ClearRecent()
                , "Window.RecentCount", "Prefs.RecentCount")
        }
        PrefsForm.Tabs(["Prefs.Window.Tab.Behavior", Behavior], ["Prefs.Section.EmptyBox", EmptyBox])
    }
    static NumberW := 60                                                    ; number boxes on a page of rows, as on Screenshots and File Search

    ; One kind of item the empty search box lists: its name, its check box with a button at the right edge (Edit... / Clear...), and optionally how many
    ; to show, a row that only matters while the box is checked
    static _ListedCheck(showPath, titleKey, showKey, buttonKey, fn, countPath := "", countKey := "") {
        x := PrefsForm.InputX(), buttonX := PrefsForm.ContentX + PrefsForm.ContentW - PrefsForm.WidthS
        PrefsForm.Label(titleKey, 1), check := PrefsForm.Check(showPath, showKey, x, , , buttonX - 8 - x)   ; it and its description end before the button
        button := PrefsPages.RowButton(check, buttonX, buttonKey, fn), button.GetPos(, &y, , &h)
        PrefsForm._y := Max(PrefsForm._y, y + h + 6)                        ; the button is taller than its check box
        if (countPath = "")
            return
        row := PrefsForm.Row(countPath, countKey, PrefsPages.NumberW, "number")
        fallback := PreferencesWindow.GetPath(AppSettings.Defaults(), countPath)
        update := (*) => PrefsForm._EnableAll(row.All, check.Value = 1)
        update()
        check.OnEvent("Click", (*) => ((check.Value && !(IsInteger(row.Box.Value) && row.Box.Value > 0))
            ? (row.Box.Value := fallback) : 0, update()))                   ; checked with no number: the default
    }

    ; A small button at the right end of a check box's row (Edit... / Clear...)
    static RowButton(check, buttonX, labelKey, fn) {
        check.GetPos(, &checkY, , &checkH)
        h := PrefsForm.ButtonH - 2
        saved := PrefsForm._y, PrefsForm._y := checkY + (checkH - h) // 2
        button := PrefsForm.Add("Button", "x" buttonX " w" PrefsForm.WidthS " h" h, I18n.T(labelKey))
        button.OnEvent("Click", fn)
        PrefsForm._y := saved
        return button
    }

    ; Edit... next to "Show pinned items": the pinned items in a list to reorder or unpin. Changes Preferences' copy only (OK / Apply saves it)
    static EditPinned() {
        pinned := PreferencesWindow.GetPath(PreferencesWindow.Working, "Features.Recent.Pinned")
        if !(pinned is Array)
            return
        edited := PrefsPages.PinnedEditor(PreferencesWindow.Gui, pinned)
        if !(edited is Array)
            return
        same := edited.Length = pinned.Length
        for index, entry in edited
            same := same && entry == pinned[index]
        if same
            return
        PreferencesWindow.SetPath(PreferencesWindow.Working, "Features.Recent.Pinned", edited)
        PreferencesWindow.MarkDirty()
    }

    ; The window of Edit...: Move Up / Move Down / Unpin, OK / Cancel. Returns the new list, "" when cancelled
    static PinnedEditor(owner, pinned) {
        state := {Result: "", Items: pinned.Clone()}
        g := Gui("+Owner" owner.Hwnd " -MinimizeBox", I18n.T("Prefs.PinnedEditor"))
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        listW := 470, buttonW := 100
        g.AddText("w" (listW + 10 + buttonW), I18n.T("Prefs.PinnedEditor.Help"))
        list := g.AddListView("xm y+10 w" listW " r12 -Multi NoSortHdr", [I18n.T("Prefs.Col.Title"), I18n.T("Prefs.Col.Target")])
        up := g.AddButton("x+10 yp w" buttonW, I18n.T("Prefs.MoveUp"))
        down := g.AddButton("xp y+6 w" buttonW, I18n.T("Prefs.MoveDown"))
        unpin := g.AddButton("xp y+6 w" buttonW, I18n.T("Action.Unpin"))
        list.GetPos(, &listY, , &listH)
        g.AddButton("xm+" (listW + 10 + buttonW - 170) " y" (listY + listH + 14) " w80 Default", I18n.T("Prefs.OK")).OnEvent("Click", OnOk)
        g.AddButton("x+10 yp w80", I18n.T("Prefs.Cancel")).OnEvent("Click", (*) => g.Destroy())
        up.OnEvent("Click", (*) => Move(-1))
        down.OnEvent("Click", (*) => Move(1))
        unpin.OnEvent("Click", (*) => Remove())
        list.OnEvent("ItemSelect", (*) => Update())
        g.OnEvent("Escape", (*) => g.Destroy())
        g.OnEvent("Close", (*) => g.Destroy())
        Fill(1)
        hwnd := g.Hwnd                                                      ; g.Hwnd throws once the window is destroyed
        owner.Opt("+Disabled")
        Win.ShowOnScreen(g)
        WinWaitClose("ahk_id " hwnd)
        owner.Opt("-Disabled")
        try WinActivate("ahk_id " owner.Hwnd)
        return state.Result

        Fill(selected) {
            list.Delete()
            for entry in state.Items
                list.Add(, PrefsPages.PinnedText(entry)*)
            if (selected >= 1 && selected <= state.Items.Length)
                list.Modify(selected, "Select Focus Vis")
            list.ModifyCol(1, 190), list.ModifyCol(2, listW - 190 - 25)
            Update()
        }
        Update() {
            row := list.GetNext()
            up.Enabled := row > 1, down.Enabled := row && row < state.Items.Length, unpin.Enabled := row > 0
        }
        Move(step) {
            row := list.GetNext(), target := row + step
            if (!row || target < 1 || target > state.Items.Length)
                return
            entry := state.Items.RemoveAt(row)
            state.Items.InsertAt(target, entry)
            Fill(target)
        }
        Remove() {
            if !(row := list.GetNext())
                return
            state.Items.RemoveAt(row)
            Fill(Min(row, state.Items.Length))
        }
        OnOk(*) {
            state.Result := state.Items
            g.Destroy()
        }
    }

    ; A pinned entry as the editor's two columns: its title, and what it opens (a system command: its Id)
    static PinnedText(entry) {
        if !(entry is Map)
            return ["?", ""]
        title := entry.Has("Title") ? entry["Title"] : ""
        target := entry.Has("System") ? "system:" entry["System"] : entry.Has("Arg") ? entry["Arg"] : ""
        return [title, target]
    }

    ; Clear... next to the recently used items: asks first, with how many; done at once (like the clipboard history), pinned items stay
    ; The frequent items only: their counts start again, the recently used items stay
    static ClearFrequent() {
        count := RecentProvider.ByCount(Knowledge.Recent).Length
        owner := " Owner" PreferencesWindow.Gui.Hwnd
        if !count
            return MsgBox(I18n.T("Prefs.ClearFrequent.Nothing"), App.Name, "Iconi" owner)
        if (MsgBox(I18n.T("Prefs.ClearFrequent.Confirm", count), App.Name, "YesNo Icon? Default2" owner) = "Yes")
            RecentProvider.ClearFrequent()
    }

    static ClearRecent() {
        count := Knowledge.Recent.Length
        owner := " Owner" PreferencesWindow.Gui.Hwnd
        if !count
            return MsgBox(I18n.T("Prefs.ClearRecent.Nothing"), App.Name, "Iconi" owner)
        if (MsgBox(I18n.T("Prefs.ClearRecent.Confirm", count), App.Name, "YesNo Icon? Default2" owner) = "Yes")
            RecentProvider.ClearRecent()
    }

    ; Keyboard: input method switching (Caps Lock, English when shown) and the keys in the search box. Labels on the left, every control and
    ; description starting on one line; the check boxes that depend on a drop-down are right below it, grayed out while they don't apply
    static BuildKeyboard() {
        PrefsForm.BeginPage("Prefs.Page.Keyboard", 150, true)
        choice := (setting, labelKey, values, texts*) => PrefsForm.Row("Keyboard." setting, labelKey, "M", "choice", values, PrefsToolPages._Texts("", texts)).Box
        PrefsForm.Section("Prefs.Group.InputMethod")
        capsLock := choice("CapsLock", "Prefs.CapsLock", ["", "Layout", "Mode"], "Prefs.CapsLock.Off", "Prefs.CapsLock.Layout", "Prefs.CapsLock.Mode")   ; Caps Lock switches the input method (CapsLockSwitch)
        checks := PrefsForm.Checks(["Keyboard.CapsLockNotify", "Prefs.CapsLockNotify"], ["Keyboard.CapsLockElevated", "Prefs.CapsLockElevated"])   ; hint when Caps Lock turns on / off; also in administrator windows (AdminHelper)
        PreferencesWindow._ShieldAfter(checks[2])                           ; turning it on / off asks for UAC
        update := (*) => PrefsForm._EnableAll(checks, capsLock.Value > 1)   ; only grayed out: moving rows while the page is shown leaves their old text behind
        update(), capsLock.OnEvent("Change", update)
        english := choice("SwitchToEnglishInput", "Prefs.EnglishInput", [0, 1, 2], "Prefs.EnglishInput.Off", "Prefs.EnglishInput.Keyboard", "Prefs.EnglishInput.Mode")   ; switch to English when shown
        restore := PrefsForm.Checks(["Keyboard.RestoreInput", "Prefs.RestoreInput"])[1]
        restore.Enabled := english.Value > 1
        english.OnEvent("Change", (*) => restore.Enabled := english.Value > 1)
        PrefsForm.Section("Prefs.Group.SearchKeys")
        PrefsForm.TitledCheck("Keyboard.SpaceToRun", "Prefs.SpaceKey", "Prefs.SpaceToRun")
        tab := choice("TabKey", "Prefs.TabKey", ["Complete", "Next"], "Prefs.TabKey.Complete", "Prefs.TabKey.Next")
        PrefsForm.Row("Keyboard.HistorySize", "Prefs.HistorySize", 120, "number")   ; the two: 120 (maintainer 12-16)            ; Ctrl+↑ / ↓ recall earlier searches
        PrefsForm.Row("Features.SearchHistory.Keyword", "Prefs.SearchHistoryKeyword", 120)   ; "hs words" searches them (#840); on / off on the Features page
        PrefsForm.SameWidth(capsLock, english, tab)
    }

    static BuildAppearance() {
        PrefsForm.BeginPage("Prefs.Page.Appearance", 134, true)                 ; "Show the window on" fits
        appearance := PreferencesWindow.Working["Appearance"]
        if ((base := ThemeManager.LegacyCompact(appearance["Theme"])) != "") {  ; a former compact theme: select the matching theme, density at least Normal (takes effect after saving)
            appearance["Theme"] := base
            if (appearance["Density"] = "Comfortable")
                appearance["Density"] := "Normal"
        }
        Themes() {
            PrefsForm.Section("Prefs.Section.Theme")
            themeNames := ThemeManager.Names()
            gallery := PrefsPages._ThemeGallery("Appearance.Theme", themeNames, 372)   ; three and a half rows of thumbnails (shows it can scroll)
            PrefsForm.Section("Prefs.Section.CustomThemes")                 ; the website's theme builder first: making a theme starts there
            PrefsForm.Buttons(["Prefs.EditThemeOnline", (*) => PrefsPages._EditThemeOnline(gallery, themeNames)]
                , ["Prefs.ImportTheme", (*) => PrefsPages._ImportTheme(gallery, themeNames)]
                , ["Prefs.OpenThemes", (*) => PrefsPages.OpenFolder(ThemeManager.UserDir)])
        }
        SizeAndPosition() {
            boxW := 190                                                     ; the boxes of Size and the button below: one width (maintainer 12-28); Show the window on is longer
            PrefsForm.Section("Prefs.Section.Size")
            PrefsForm.Row("Appearance.Width", "Prefs.Width", boxW, "number")
            PrefsForm.Row("Appearance.VisibleRows", "Prefs.VisibleRows", boxW, "choice", [1, 2, 3, 4, 5, 6, 7, 8, 9], ["1", "2", "3", "4", "5", "6", "7", "8", "9"])   ; a list: nothing out of range to type
            PrefsForm.Row("Appearance.Density", "Prefs.Density", boxW, "choice", ThemeManager.Densities   ; any theme can be scaled (ThemeManager.Scaled)
                , [I18n.T("Prefs.Density.Comfortable"), I18n.T("Prefs.Density.Normal"), I18n.T("Prefs.Density.Compact")])
            PrefsForm.Section("Prefs.WindowPosition")
            PrefsForm.Row("Appearance.ShowOn", "Prefs.ShowOn", boxW, "choice", ["Mouse", "Primary", "Active"]
                , [I18n.T("Prefs.ShowOn.Mouse"), I18n.T("Prefs.ShowOn.Primary"), I18n.T("Prefs.ShowOn.Active")])
            remember := PrefsForm.TitledCheck("Appearance.RememberPosition", "Prefs.Appearance.Dragged", "Prefs.RememberPosition")
            ; the saved position is only used while it is remembered: the button belongs to that check box (right below it),
            ; and can be clicked only when there is a saved position to reset
            reset := PrefsForm.Button("Prefs.ResetPosition", (button, *) => PrefsPages._ResetPosition(button))
            PrefsForm.AlignButton(reset, PrefsForm.InputX(), boxW)
            update := (*) => reset.Enabled := remember.Value && !PrefsPages.DefaultPosition(PreferencesWindow.Working["Appearance"]["Position"])
            update()
            remember.OnEvent("Click", update)
            PrefsPages._appearance := {Remember: remember, Reset: reset, Update: update}
            PrefsForm.Section("Prefs.Section.Animation")
            PrefsForm.TitledCheck("Appearance.Fade", "Prefs.Appearance.Fading", "Prefs.Fade")
        }
        PrefsForm.Tabs(["Prefs.Appearance.Tab.Theme", Themes], ["Prefs.Appearance.Tab.Size", SizeAndPosition])
    }

    ; the remembered position goes back to the default (takes effect when saved)
    static _appearance := ""

    ; The window's saved position (per mille of the screen) is the default one: nothing to reset
    static DefaultPosition(position) {
        default := AppSettings.Defaults()["Appearance"]["Position"]
        return !(position is Map) || (position.Get("X", "") = default["X"] && position.Get("Y", "") = default["Y"])
    }

    static _ResetPosition(button) {
        PreferencesWindow.Working["Appearance"]["Position"] := AppSettings.Defaults()["Appearance"]["Position"]
        PreferencesWindow._positionReset := true
        PreferencesWindow.MarkDirty()
        button.Enabled := false
    }

    ; Options for the UI language: Auto + the languages in Resources\Lang (each shown in its own language)
    static _LanguageValues() {
        values := ["auto"]
        for language in I18n.Languages()
            values.Push(language[1])
        return values
    }

    static _LanguageLabels() {
        labels := [I18n.T("Prefs.Language.auto")]
        for language in I18n.Languages()
            labels.Push(language[2])
        return labels
    }

    ; built-in themes show their translated names, user themes their file names
    static _ThemeLabel(themeName) {
        label := I18n.T("Theme." themeName)
        return (label = "Theme." themeName) ? themeName : label
    }

    ; Theme list: a thumbnail per theme (ThemePreview, a mini search window in the theme's colors), picked by clicking like in Alfred / Listary.
    ; A ListView in large-icon view: its own scroll bar and arrow-key selection, room for any number of themes. Returns the ListView (row = index in themes)
    static _ThemeGallery(path, themes, height) {
        thumbW := Win.Scale(112), thumbH := Win.Scale(76)
        list := PrefsForm.Add("ListView", "x" PrefsForm.ContentX " w" PrefsForm.ContentW " h" height
            . " Icon -Multi -Hdr", ["Theme"])
        DllCall("uxtheme\SetWindowTheme", "Ptr", list.Hwnd, "WStr", "Explorer", "Ptr", 0)   ; the selected item gets a light frame instead of tinting the thumbnail blue
        list.SetImageList(ThemePreview.ImageList(themes, thumbW, thumbH), 0)   ; 0 = large icons
        SendMessage(0x1035, 0, PrefsPages.GalleryColumnWidth(list, thumbW) | ((thumbH + Win.Scale(30)) << 16), list.Hwnd)          ; LVM_SETICONSPACING
        current := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        selected := 0                                                       ; none: its file isn't there now (e.g. not synced yet), the setting stays
        for index, themeName in themes {
            list.Add("Icon" index, PrefsPages._ThemeLabel(themeName))
            if (themeName = current)
                selected := index
        }
        if selected
            list.Modify(selected, "Select Focus Vis")
        list.OnNotify(-101, (ctrl, lParam) => PrefsPages._OnGalleryChange(lParam))          ; LVN_ITEMCHANGED (selection by the program counts too)
        PrefsForm.Bind(path, () => (row := list.GetNext()) ? themes[row] : current)
        PrefsForm.Below(8, list)
        return list
    }

    ; Width of each cell of the theme list: exactly GalleryColumns thumbnails per row, spread evenly (no big gap on the right), with 2 pixels to spare so the last doesn't wrap.
    ; more than two rows of themes have a vertical scroll bar: subtract it first
    static GalleryColumns := 4

    static GalleryColumnWidth(list, thumbW) {
        rect := Buffer(16, 0)
        DllCall("GetClientRect", "Ptr", list.Hwnd, "Ptr", rect)
        width := NumGet(rect, 8, "Int") - (DllCall("GetWindowLong", "Ptr", list.Hwnd, "Int", -16, "Int") & 0x200000 ? 0 : SysGet(2))   ; subtract SM_CXVSCROLL while WS_VSCROLL hasn't appeared yet
        return Max(thumbW + Win.Scale(8), (width - 2) // PrefsPages.GalleryColumns)
    }

    ; another theme was selected in the theme list: "Apply" becomes available
    static _OnGalleryChange(lParam) {
        static LVIS_SELECTED := 0x2
        offset := A_PtrSize * 3 + 4                                         ; NMLISTVIEW: hdr, iItem, iSubItem, uNewState
        newState := NumGet(lParam, offset + 4, "UInt"), oldState := NumGet(lParam, offset + 8, "UInt")
        if ((newState & LVIS_SELECTED) && !(oldState & LVIS_SELECTED))
            PreferencesWindow.MarkDirty()
    }

    ; Opens the website's theme builder with the selected theme: theme.html#theme=<JSON>&name=<name>. The part after # stays in the browser
    ; (it isn't sent to the server). A user theme goes as its file (compact, keys it doesn't know kept); a built-in one as {"Base": name}
    static _EditThemeOnline(gallery, themes) {
        themeName := themes[gallery.GetNext() || 1]
        if (themeName = "System")
            themeName := ThemeManager.SystemUsesDark() ? "Dark" : "Light"
        ActionCatalog.OpenUrl(App.Website "theme.html#" PrefsPages.ThemeAddress(themeName))
    }

    ; "theme=<JSON>&name=<name>" for the builder, both percent-encoded. A file that can't be read as JSON goes as it is (the builder says what's wrong)
    static ThemeAddress(themeName) {
        if FileExist(themeFile := ThemeManager.UserDir "\" themeName ".json") {   ; a user theme (also one named like a built-in one, which replaces it)
            text := FileRead(themeFile, "UTF-8")
            try text := TextTools.Replace(JSON.Stringify(JSON.Parse(text)), "\R\s*")   ; on one line: a shorter address (line breaks in strings are escaped)
            return "theme=" Url.Encode(text) "&name=" Url.Encode(themeName)
        }
        return "theme=" Url.Encode('{"Base":"' themeName '"}') "&name=" Url.Encode(themeName " Custom")
    }

    ; Copies a theme file the user picks (e.g. one made with the website's theme builder) to Themes\<name>.json and selects it in the list.
    ; It is read first, so a file ALTRun can't use is refused here instead of falling back to Light after the restart
    static _ImportTheme(gallery, themes) {
        PreferencesWindow.Gui.Opt("+OwnDialogs")
        source := FileSelect(3, , I18n.T("Prefs.ImportTheme"), I18n.T("Prefs.ThemeFileFilter") " (*.json)")
        if (source = "")
            return
        SplitPath(source, &fileName, , , &themeName)
        if ((problem := PrefsPages.ThemeFileProblem(source)) != "")
            return MsgBox(I18n.T("Prefs.ThemeInvalid", fileName, problem), App.Name, 48)
        Loop {                                                              ; the name: e.g. "MyTheme (1)" after a second download can be fixed here
            answer := InputBox(I18n.T("Prefs.ThemeNamePrompt"), I18n.T("Prefs.ImportTheme"), "w340 h130", themeName)
            themeName := Trim(TextTools.Replace(answer.Value, '[\\/:*?"<>|]'))
            if (answer.Result != "OK" || themeName = "")
                return
        } until (themeName != "System")                                     ; System = follow Windows, not a theme file: ask again
        themeFile := ThemeManager.UserDir "\" themeName ".json"
        if FileExist(themeFile) {
            if (MsgBox(I18n.T("Prefs.ThemeExists", themeName), App.Name, "YesNo Icon! Default2") != "Yes")
                return
        } else if (ThemeManager.IsBuiltin(themeName) && MsgBox(I18n.T("Prefs.ThemeReplacesBuiltin", themeName), App.Name, "YesNo Icon! Default2") != "Yes")
            return
        try {
            DirCreate(ThemeManager.UserDir)
            if (source != themeFile)
                FileCopy(source, themeFile, true)
        } catch as e {
            return MsgBox(e.Message, App.Name, 48)
        }
        PrefsPages._ShowTheme(gallery, themes, themeName)
        PreferencesWindow.MarkDirty()                                       ; also when it replaced the theme in use (already selected): OK / Apply restarts with it
    }

    ; Why a file can't be used as a theme ("" = it can): read as ThemeManager.Resolve reads it
    static ThemeFileProblem(themeFile) {
        try {
            data := JSON.Parse(FileRead(themeFile, "UTF-8"))
        } catch as e {
            return e.Message
        }
        return (data is Map) ? "" : "JSON: not an object"
    }

    ; A theme file was just imported: a new thumbnail (added to the list, or replacing the old one's picture) and selected
    static _ShowTheme(gallery, themes, themeName) {
        index := 0
        for existing, value in themes
            if (value = themeName)
                index := existing
        imageList := SendMessage(0x1002, 0, 0, gallery.Hwnd)               ; LVM_GETIMAGELIST (LVSIL_NORMAL)
        DllCall("comctl32\ImageList_GetIconSize", "Ptr", imageList, "Int*", &thumbW := 0, "Int*", &thumbH := 0)
        icon := "Icon" (ThemePreview.AddTo(imageList, themeName, thumbW, thumbH) + 1)
        if index {
            gallery.Modify(index, icon)
        } else {
            themes.Push(themeName)
            gallery.Add(icon, PrefsPages._ThemeLabel(themeName))
            index := themes.Length
        }
        gallery.Modify(0, "-Select")
        gallery.Modify(index, "Select Focus Vis")
    }

    static BuildFeatures() {
        PrefsForm.BeginPage("Prefs.Page.Features", 130, true), page := PrefsForm._current
        checks := Map(), groups := [], update := ""                         ; checks: feature -> its check box; groups: the options that gray out with it (Decisions 12-01)
        options(feature, build) {                                           ; the controls build adds: enabled while the feature is on
            from := page.Controls.Length, build(), added := []
            Loop page.Controls.Length - from
                added.Push(page.Controls[from + A_Index])
            groups.Push({Controls: added, When: IsObject(feature) ? feature : () => checks[feature].Value})
        }
        Switches() {
            lists := [["Prefs.Section.FeatureFind", ["Applications", "CustomCommands", "FileSearch", "Bookmarks", "BrowserHistory", "SearchHistory", "Windows", "Menu"]]
                , ["Prefs.Section.FeatureTools", ["Clipboard", "Snippets", "Calculator", "WebSearch", "Scripts", "Terminal", "System", "Screenshot", "Help"]]
                , ["Prefs.Section.FeatureActions", ["LargeType", "ContextMenu"]]]   ; not search features: extras of the action panel
            names := 0
            for each in lists
                for feature in each[2]
                    names := Max(names, Ceil(Win.TextExtent(page.Tab.Hwnd, I18n.T("Prefs.Feature." feature)) * 96 / A_ScreenDPI))
            descX := PrefsForm.LabelX() + PrefsForm.CheckIndent + names + 16   ; the descriptions in one column, right of the longest name
            for each in lists {
                PrefsForm.Section(each[1])
                for feature in each[2] {
                    setting := "Features." feature ".Enabled", check := PrefsForm.CheckRow(setting, "Prefs.Feature." feature, descX)
                    PrefsForm.LinkCheck(setting, check, () => update.Call())   ; a feature's own page may have the same check box at its top (FeatureToggle)
                    checks[feature] := check
                }
            }
        }
        Keyword(feature, labelKey) => PrefsForm.Row("Features." feature ".Keyword", labelKey, PrefsPages.NumberW)
        InNormal(feature, desc) => InfoTip.Describe(PrefsForm.Check("Features." feature ".InDefaultResults", "Prefs.ShowInNormal", PrefsForm.InputX(), desc).Hwnd, desc)
        ; bookmarks and windows: also in normal search; browser history (private) and menu search: only with their keyword
        BrowserAndWindows() {
            PrefsForm.Section("Prefs.Section.Browser")
            options("Bookmarks", () => (Keyword("Bookmarks", "Prefs.BookmarksKeyword"), InNormal("Bookmarks", I18n.T("Prefs.ShowInNormal.Bookmarks"))))
            options("BrowserHistory", () => Keyword("BrowserHistory", "Prefs.HistoryKeyword"))
            options(() => checks["Bookmarks"].Value || checks["BrowserHistory"].Value   ; the other browsers' folders: read for bookmarks and history
                , () => PrefsForm.LinesButton("Features.Bookmarks.BrowserFolders", "Prefs.BrowserFolders", {Summary: (lines) => PrefsPages.BrowserFolderSummary(lines)}))
            PrefsForm.Section("Prefs.Section.WindowsMenus")
            options("Windows", () => (Keyword("Windows", "Prefs.WindowsKeyword"), InNormal("Windows", I18n.T("Prefs.ShowInNormal.Windows"))))
            options("Menu", () => Keyword("Menu", "Prefs.MenuKeyword"))
        }
        Shell() {                                                           ; one of the list, or a program path with parameters: "..." picks the program
            PrefsForm.Row("Features.Terminal.Prefix", "Prefs.TerminalPrefix", PrefsPages.NumberW)
            box := PrefsForm.Row("Features.Terminal.Shell", "Prefs.TerminalShell", PrefsForm.InputW() - 34, "combo", ["cmd", "powershell", "pwsh", "wt"]
                , ["Command Prompt (cmd)", "Windows PowerShell", "PowerShell 7 (pwsh)", "Windows Terminal (wt)"]).Box
            box.GetPos(&x, &y, &w)
            PrefsForm.Add("Button", "x" (x + w + 4) " y" (y - 1) " w30", I18n.T("Prefs.Browse")).OnEvent("Click", (*) => PrefsPages.BrowseShell(box))
        }
        TerminalAndSystem() {
            PrefsForm.Section("Prefs.Section.Terminal")
            options("Terminal", Shell)
            PrefsForm.Section("Prefs.Section.System")
            options("System", () => (PrefsForm.TitledCheck("Features.System.ConfirmActions", "Prefs.System.Confirm", "Prefs.ConfirmActions"), PrefsForm.TitledCheck("Features.System.SettingsPages", "Prefs.System.Also", "Prefs.SettingsPages")))
            options("Windows", () => PrefsForm.TitledCheck("Features.Windows.HideNotice", "Sys.HideWindow", "Prefs.HideNotice"))   ; the command Hide Window is part of window switching
            options("System", () => PrefsForm.LinesButton("Features.System.Hidden", "Prefs.SysHidden"))
        }
        PrefsForm.Tabs(["Prefs.Features.Tab.Switches", Switches], ["Prefs.Features.Tab.Windows", BrowserAndWindows], ["Prefs.Features.Tab.System", TerminalAndSystem])
        update := () => PrefsPages._GrayFeatureOptions(groups)
        update()
        PrefsPages._features := {Checks: checks, Update: update}
    }

    static _features := ""

    static _GrayFeatureOptions(groups) {
        for group in groups
            PrefsForm._EnableAll(group.Controls, group.When.Call())
    }

    ; Other browsers on the Features page: each folder with the number of profiles found in it on this computer
    static BrowserFolderSummary(lines) {
        parts := []
        for line in lines {
            if (IsObject(line) || Trim(line) = "")
                continue
            count := BookmarkProvider.ProfileCount(Path.Full(line))
            parts.Push(line " (" (count ? I18n.T("Prefs.BrowserFolders.Profiles", count) : I18n.T("Prefs.BrowserFolders.NotFound")) ")")
        }
        return TextTools.JoinList(parts)
    }

    ; "..." beside Shell (Features): picks a program, starting in the folder of the one in the box; the box gets its path, in quotes when
    ; it has a space (TerminalProvider.Parse), without arguments: they are typed after it
    static BrowseShell(box) {
        program := Trim(TerminalProvider.Parse(box.Text).Program, '"')
        PreferencesWindow.Gui.Opt("+OwnDialogs")
        selected := FileSelect(3, FileExist(program) ? program : "", I18n.T("Prefs.TerminalShell"), I18n.T("Prefs.ProgramFilter"))
        if (selected = "")
            return
        box.Text := PrefsPages.ShellText(selected)
        PrefsForm.Unselect(box)
        PreferencesWindow.MarkDirty()
    }

    static ShellText(program) => InStr(program, " ") ? '"' program '"' : program

    static OpenFolder(folder) {
        DirCreate(folder)
        ActionCatalog.OpenFolder(folder)                                    ; the file manager in the settings (e.g. Total Commander)
    }
}
