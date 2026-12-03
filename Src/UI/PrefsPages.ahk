;===============================================================================
; PrefsPages.ahk - the pages of the Preferences window (AutoHotkey v2)
;-------------------------------------------------------------------------------
; One BuildXxx method per page (PreferencesWindow.PageBuilders: page key -> method; the order of the list is PreferencesWindow.PageKeys), built with the helpers in PrefsForm,
; plus the actions of their buttons (import / export snippets, change the data folder, usage statistics...).
; PreferencesWindow builds a page the first time it is shown (see PreferencesWindow._BuildPage).
;===============================================================================

class PrefsPages {
    static BuildGeneral() {
        PrefsForm.BeginPage("Prefs.Page.General", 120, true)
        PrefsForm.Section("Prefs.Section.Opening")
        PrefsForm.Pair(["General.Hotkey", "Prefs.Hotkey", "K", "hotkey"], ["General.SecondaryHotkey", "Prefs.SecondaryHotkey", "K", "hotkey"])
        sides := PrefsForm.Check("General.HotkeySides", "Prefs.HotkeySides")    ; how the hotkey boxes record, on every page: takes effect at once
        sides.OnEvent("Click", (ctrl, *) => HotkeyBox.Sides := ctrl.Value = 1)
        PrefsForm.Pair(["General.DoubleTap", "Prefs.DoubleTap", "K", "choice", ["", "Ctrl", "Shift", "LCtrl", "RCtrl", "LShift", "RShift", "LAlt"], [I18n.T("Prefs.DoubleTap.None"), I18n.T("Prefs.DoubleTap.Ctrl"), I18n.T("Prefs.DoubleTap.Shift")
                , I18n.T("Prefs.DoubleTap.LCtrl"), I18n.T("Prefs.DoubleTap.RCtrl"), I18n.T("Prefs.DoubleTap.LShift"), I18n.T("Prefs.DoubleTap.RShift"), I18n.T("Prefs.DoubleTap.LAlt")]]
            , ["General.Language", "Prefs.Language", "K", "choice", PrefsPages._LanguageValues(), PrefsPages._LanguageLabels()])
        PrefsForm.Section("Prefs.Section.Startup")
        for row in [["LaunchAtLogin", "Prefs.LaunchAtLogin"], ["ShowTrayIcon", "Prefs.ShowTrayIcon"], ["SendToMenu", "Prefs.SendToMenu"]
                   , ["StartMenuShortcut", "Prefs.StartMenu"], ["CheckForUpdates", "Prefs.CheckUpdates"]] {  ; writing the debug log is under Advanced → Diagnostics
            scoop := (row[1] = "StartMenuShortcut" && App.ScoopShortcut() != "")   ; Scoop's shortcut is used instead (App.ScoopShortcut): the setting is kept for other installs
            ctrl := PrefsForm.Check("General." row[1], row[2], , scoop ? I18n.T("Prefs.StartMenu.Scoop") : "")
            if scoop
                ctrl.Enabled := false
        }
        PrefsForm.Section("Prefs.Section.Programs")
        PrefsForm.Field("General.FileManager", "Prefs.FileManager", "L", "file")
        PrefsForm.Check("General.FolderNewTab", "Prefs.FolderNewTab")
        browser := PrefsForm.Field("General.Browser", "Prefs.Browser", "L", "file")
        Win.SetCueBanner(browser.Hwnd, I18n.T("Prefs.Browser.Empty"))          ; empty = the default browser (the parameters are explained in the wiki)
    }

    ; Search window behavior (the Window group of the settings)
    static BuildWindow() {
        PrefsForm.BeginPage("Prefs.Page.Window", 16)                         ; arranged in sections, each section's content indented a little
        PrefsForm.Section("Prefs.Group.Window")
        PrefsForm.Check("Window.HideOnDeactivate", "Prefs.HideOnDeactivate")
        PrefsForm.Check("Window.SingleClick", "Prefs.SingleClick")
        keepLast := PrefsForm.Check("Window.KeepLastQuery", "Prefs.KeepLastQuery")
        keepFor := PrefsForm.InlineField("Window.KeepLastQueryMinutes", "Prefs.KeepLastQueryMinutes", "S", "number", true)
        keepFor.Enabled := keepLast.Value                                   ; only matters while the last search is kept
        keepLast.OnEvent("Click", (*) => keepFor.Enabled := keepLast.Value)
        PrefsForm.Check("Window.MenuIcon", "Prefs.MenuIcon")
        PrefsForm.Check("Window.StatusBar", "Prefs.StatusBar")                ; the usage tips are in the status bar (in the empty search box when the status bar is off): kept together
        PrefsForm.Check("Window.ShowTips", "Prefs.ShowTips")
        PrefsForm.Section("Prefs.Section.EmptyBox")
        placeholder := PrefsForm.InlineField("Window.Placeholder", "Prefs.Placeholder", "M")
        Win.SetCueBanner(placeholder.Hwnd, I18n.T("Search.Placeholder"))  ; empty shows the default text in gray
        ; what the empty search box lists (#514, #670): [x] pinned items [Edit...] / [x] frequently used items / Number of frequent items to show [N] /
        ; [x] recently used items [Clear...] / Number of recent items to show [N]; the buttons and the number boxes start at the left edge of the input boxes above
        x := PrefsForm.InputX()
        pinned := PrefsForm.Check("Window.ShowPinned", "Prefs.ShowPinned", x)
        editButton := PrefsPages._RowButton(pinned, x, "Prefs.EditList", (*) => PrefsPages.EditPinned())
        pinned.GetPos(, &pinnedY), editButton.GetPos(, , , &buttonH)
        PrefsForm._y := Max(PrefsForm._y, pinnedY + buttonH + 4)            ; Edit... is taller than its check box
        frequent := PrefsPages._CountedCheck(x, "Window.ShowFrequent", "Prefs.ShowFrequent", "Window.FrequentCount", "Prefs.FrequentCount")
        recent := PrefsPages._CountedCheck(x, "Window.ShowRecent", "Prefs.ShowRecent", "Window.RecentCount", "Prefs.RecentCount"
            , "Prefs.ClearRecent", (*) => PrefsPages.ClearRecent())
        PrefsForm.AlignLeft(keepFor, placeholder, frequent.Count, recent.Count)   ; the input boxes on this page share one left edge
        recent.Count.GetPos(&left)
        editButton.Move(left), recent.Button.Move(left)                    ; Edit... / Clear... in the same column
        pinned.Move(, , left - 8 - x)                                       ; the check box ends before its button
        PrefsForm._y -= 5                                                   ; the description right below the number row, like other descriptions
        PrefsForm.Desc("Prefs.ShowRecent", x + PrefsForm.CheckIndent)
    }

    ; A check box with a number below it that only matters while the box is checked ("Number of recent items to show", indented as a
    ; sub-option), and optionally a button at the right end of the check box's row (Clear...)
    static _CountedCheck(x, showPath, showKey, countPath, countKey, buttonKey := "", fn := "") {
        check := PrefsForm.Add("Checkbox", "x" x, I18n.T(showKey))
        check.Value := PreferencesWindow.GetPath(PreferencesWindow.Working, showPath) ? 1 : 0
        PrefsForm.Bind(showPath, () => check.Value)
        button := ""
        if (buttonKey != "")
            button := PrefsPages._RowButton(check, x, buttonKey, fn), PrefsForm.Below(6, check, button)
        else
            PrefsForm.Below(6, check)
        count := PrefsForm.InlineField(countPath, countKey, "S", "number", true)
        fallback := PreferencesWindow.GetPath(AppSettings.Defaults(), countPath)
        update := (*) => (count.Enabled := check.Value = 1)
        update()
        check.OnEvent("Click", (*) => ((check.Value && !(IsInteger(count.Value) && count.Value > 0))
            ? (count.Value := fallback) : 0, update()))                     ; checked with no number: the default
        return {Check: check, Count: count, Button: button}
    }

    ; A small button at the right end of a check box's row (Edit... / Clear...)
    static _RowButton(check, buttonX, labelKey, fn) {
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
        pinned.Length := 0                                                  ; the same array: a pin made meanwhile goes to it too (RecentProvider._PinnedLists)
        pinned.Push(edited*)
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
        g.AddButton("xm+" (listW + 10 + buttonW - 170) " y" (listY + listH + 14) " w80 Default", "OK").OnEvent("Click", OnOk)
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
    static ClearRecent() {
        count := Knowledge.Recent.Length
        owner := " Owner" PreferencesWindow.Gui.Hwnd
        if !count
            return MsgBox(I18n.T("Prefs.ClearRecent.Nothing"), App.Name, "Iconi" owner)
        if (MsgBox(I18n.T("Prefs.ClearRecent.Confirm", count), App.Name, "YesNo Icon? Default2" owner) = "Yes")
            RecentProvider.ClearRecent()
    }

    ; Clear... next to "Remember calculations": asks first, with how many; done at once (like the recently used items)
    static ClearCalcHistory() {
        count := CalculatorProvider.History().Length
        owner := " Owner" PreferencesWindow.Gui.Hwnd
        if !count
            return MsgBox(I18n.T("Prefs.ClearCalcHistory.Nothing"), App.Name, "Iconi" owner)
        if (MsgBox(I18n.T("Prefs.ClearCalcHistory.Confirm", count), App.Name, "YesNo Icon? Default2" owner) = "Yes")
            CalculatorProvider.ClearHistory()
    }

    ; Keyboard: input method switching (Caps Lock, English when shown) and the keys in the search box.
    ; A two-column form like the General page: labels right-aligned on the left, every control starting on one line
    static BuildKeyboard() {
        PrefsForm.BeginPage("Prefs.Page.Keyboard", 150, true)                ; in sections: labels, check boxes and descriptions at one left edge (as on Clipboard), dependent rows one step in
        PrefsForm.Section("Prefs.Group.InputMethod")
        capsLabels := [I18n.T("Prefs.CapsLock.Off"), I18n.T("Prefs.CapsLock.Layout"), I18n.T("Prefs.CapsLock.Mode")]
        capsLock := PrefsForm.Choice("Keyboard.CapsLock", "Prefs.CapsLock", ["", "Layout", "Mode"], capsLabels)            ; Caps Lock switches the input method (CapsLockSwitch)
        PrefsForm.Sub(1)                                                    ; only while Caps Lock switches the input method: one step in from the row they depend on
        notice := PrefsForm.Check("Keyboard.CapsLockNotify", "Prefs.CapsLockNotify")            ; hint when Caps Lock turns on / off
        elevatedText := (on) => I18n.T(on ? "Prefs.CapsLockElevated.Desc" : "Prefs.CapsLockElevated.NeedsMode")   ; when grayed out, say why
        elevated := PrefsForm.Check("Keyboard.CapsLockElevated", "Prefs.CapsLockElevated", 0, elevatedText(capsLock.Value > 1))   ; also in administrator windows (AdminHelper)
        PrefsForm.Sub(0)
        page := PrefsForm._current
        elevatedDesc := page.Controls[page.Controls.Length]                 ; the description just added, as tall as its text
        PreferencesWindow._ShieldAfter(elevated)                            ; turning it on / off asks for UAC
        update := (*) => (notice.Enabled := elevated.Enabled := capsLock.Value > 1
            , PrefsForm.SetDesc(page, elevatedDesc, elevatedText(elevated.Enabled)))
        update()
        capsLock.OnEvent("Change", update)
        englishLabels := [I18n.T("Prefs.EnglishInput.Off"), I18n.T("Prefs.EnglishInput.Keyboard"), I18n.T("Prefs.EnglishInput.Mode")]
        english := PrefsForm.Choice("Keyboard.SwitchToEnglishInput", "Prefs.EnglishInput", [0, 1, 2], englishLabels)            ; switch to English when shown
        PrefsForm.Sub(1)                                                    ; only while switching to English by mode
        restore := PrefsForm.Check("Keyboard.RestoreInput", "Prefs.RestoreInput")
        PrefsForm.Sub(0)
        restore.Enabled := english.Value > 1
        english.OnEvent("Change", (*) => restore.Enabled := english.Value > 1)
        PrefsForm.Section("Prefs.Group.SearchKeys")
        PrefsForm.Check("Keyboard.SpaceToRun", "Prefs.SpaceToRun")
        tabLabels := [I18n.T("Prefs.TabKey.Complete"), I18n.T("Prefs.TabKey.Next")]
        tab := PrefsForm.Choice("Keyboard.TabKey", "Prefs.TabKey", ["Complete", "Next"], tabLabels)
        PrefsForm.Field("Keyboard.HistorySize", "Prefs.HistorySize", "S", "number")            ; Ctrl+↑ / ↓ recall earlier searches
        PrefsForm.SameWidth(capsLock, english, tab)
    }

    static BuildAppearance() {
        PrefsForm.BeginPage("Prefs.Page.Appearance", 134, true)              ; in sections: labels and check boxes at one left edge; 134 + the indent: the controls start where
                                                                            ; they did, so the three theme buttons keep their width
        appearance := PreferencesWindow.Working["Appearance"]
        if ((base := ThemeManager.LegacyCompact(appearance["Theme"])) != "") {  ; a former compact theme: select the matching theme, density at least Normal (takes effect after saving)
            appearance["Theme"] := base
            if (appearance["Density"] = "Comfortable")
                appearance["Density"] := "Normal"
        }
        PrefsForm.Section("Prefs.Section.Theme")
        themes := ThemeManager.Names()
        gallery := PrefsPages._ThemeGallery("Appearance.Theme", themes, 164)          ; one and a half rows of thumbnails (shows it can scroll), leaving room for "Compact" below
        PrefsForm.Buttons("Prefs.Group.CustomThemes"                        ; the website's theme builder first: making a theme starts there
            , ["Prefs.EditThemeOnline", (*) => PrefsPages._EditThemeOnline(gallery, themes)]
            , ["Prefs.ImportTheme", (*) => PrefsPages._ImportTheme(gallery, themes)]
            , ["Prefs.OpenThemes", (*) => PrefsPages._OpenFolder(ThemeManager.UserDir)])
        PrefsForm.Section("Prefs.Section.Size")
        PrefsForm.Pair(["Appearance.Width", "Prefs.Width", "S", "number"]
            , ["Appearance.VisibleRows", "Prefs.VisibleRows", "S", "choice", [1, 2, 3, 4, 5, 6, 7, 8, 9], ["1", "2", "3", "4", "5", "6", "7", "8", "9"]])   ; a list: nothing out of range to type
        for ctrl in PrefsForm._current.Controls                              ; the drop-down Pair just added
            if (ctrl.Type = "DDL")
                visible := ctrl
        density := PrefsForm.Choice("Appearance.Density", "Prefs.Density", ThemeManager.Densities            ; any theme can be scaled (ThemeManager.Scaled)
            , [I18n.T("Prefs.Density.Comfortable"), I18n.T("Prefs.Density.Normal"), I18n.T("Prefs.Density.Compact")])
        PrefsForm.Check("Appearance.Fade", "Prefs.Fade")
        PrefsForm.Section("Prefs.WindowPosition")
        showOn := PrefsForm.Choice("Appearance.ShowOn", "Prefs.ShowOn", ["Mouse", "Primary", "Active"]
            , [I18n.T("Prefs.ShowOn.Mouse"), I18n.T("Prefs.ShowOn.Primary"), I18n.T("Prefs.ShowOn.Active")])
        remember := PrefsForm.Check("Appearance.RememberPosition", "Prefs.RememberPosition")
        ; the saved position is only used while it is remembered: the button belongs to that check box (below it, at its text),
        ; and can be clicked only when there is a saved position to reset
        reset := PrefsForm.Button("Prefs.ResetPosition", (button, *) => PrefsPages._ResetPosition(button), , PrefsForm.LabelX() + PrefsForm.CheckIndent)
        update := (*) => reset.Enabled := remember.Value && !PrefsPages.DefaultPosition(PreferencesWindow.Working["Appearance"]["Position"])
        update()
        remember.OnEvent("Click", update)
        PrefsPages._appearance := {Remember: remember, Reset: reset, Update: update}
        PrefsForm.SameWidth(density, showOn)                                ; one column: the two drop-downs
        ; "Visible results" a little wider than its longest option, and that column ends on the same line as it
        visible.GetPos(&vx, , &vw), density.GetPos(&dx, , &dw)
        right := Min(Max(vx + vw + 16, dx + dw), PrefsForm.ContentX + PrefsForm.ContentW)
        visible.Move(, , right - vx)
        for ctrl in [density, showOn]
            ctrl.Move(, , right - dx)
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
        selected := 1
        for index, themeName in themes {
            list.Add("Icon" index, PrefsPages._ThemeLabel(themeName))
            if (themeName = current)
                selected := index
        }
        list.Modify(selected, "Select Focus Vis")
        list.OnNotify(-101, (ctrl, lParam) => PrefsPages._OnGalleryChange(lParam))          ; LVN_ITEMCHANGED (selection by the program counts too)
        PrefsForm.Bind(path, () => themes[list.GetNext() || selected])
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
        PrefsForm.BeginPage("Prefs.Page.Features", 130, true), page := PrefsForm._current   ; in sections: no group labels; 130: room for "Browser bookmarks"
        PrefsForm.Section("Prefs.EnabledFeatures")
        checks := Map(), update := ""                                       ; feature -> its check box; update: below, grays out the options of features turned off
        features := ["Applications", "CustomCommands", "Snippets", "Clipboard", "Calculator", "WebSearch", "Bookmarks", "BrowserHistory", "Windows", "FileSearch", "Scripts", "Terminal", "System", "Help"]
        x0 := PrefsForm.LabelX(), columnW := (PrefsForm.ContentX + PrefsForm.ContentW - x0) // 2   ; two columns across the page: the English names are long, three would wrap
        startY := PrefsForm._y, right := PrefsForm.ContentX + PrefsForm.ContentW
        rowH := 20                                                          ; row spacing: at least 4 more than a check box (Chinese and Japanese check boxes are taller)
        for index, feature in features {
            column := Mod(index - 1, 2), row := (index - 1) // 2
            PrefsForm._y := startY + row * rowH
            check := PrefsForm.Check("Features." feature ".Enabled", "Prefs.Feature." feature, x0 + column * columnW, , "", column ? right - x0 - columnW : columnW)
            PrefsForm.LinkCheck("Features." feature ".Enabled", check, () => update.Call())   ; a feature's own page may have the same check box at its top (FeatureToggle)
            checks[feature] := check
            if (index = 1) {
                check.GetPos(, , , &checkH)
                rowH := Max(rowH, checkH + 4)
                ; the right column (and the keywords below, in line with it) starts after "Show in normal search" in the control column,
                ; measured in this check box's font: on Windows it wrapped at half the page
                need := Ceil(Win.TextExtent(check.Hwnd, I18n.T("Prefs.ShowInNormal")) * 96 / A_ScreenDPI) + PrefsForm.CheckIndent + 6
                columnW := Max(columnW, PrefsForm.InputX() + need + 8 - x0)
                check.Move(, , columnW)
            }
        }
        ; then, in the same two columns, the action panel's extras (not search features): Large Type, the Windows context menu,
        ; and Windows Settings pages (part of the system commands)
        extras := [["Features.LargeType.Enabled", "Prefs.Feature.LargeType"], ["Features.ContextMenu.Enabled", "Prefs.Feature.ContextMenu"]
                 , ["Features.System.SettingsPages", "Prefs.SettingsPages"]]
        for extra in extras {
            index := features.Length + A_Index
            PrefsForm._y := startY + ((index - 1) // 2) * rowH
            PrefsForm.Check(extra[1], extra[2], x0 + Mod(index - 1, 2) * columnW, , "", Mod(index - 1, 2) ? right - x0 - columnW : columnW)
        }
        PrefsForm._y := startY + Ceil((features.Length + extras.Length) / 2) * rowH
        PrefsForm.Section("Prefs.Section.FeatureOptions")
        ; each feature's options gray out while it is off (Decisions 12-01): not indented, the check box is in the other section
        groups := [], from := page.Controls.Length
        added(when) {                                                       ; the controls added since the last group -> a group enabled while when() is true
            group := []
            Loop page.Controls.Length - from
                group.Push(page.Controls[from + A_Index])
            groups.Push({Controls: group, When: when}), from := page.Controls.Length
        }
        PrefsForm.Check("Features.System.ConfirmActions", "Prefs.ConfirmActions")
        PrefsForm.LinesButton("Features.System.Hidden", "Prefs.SysHidden")
        added(() => checks["System"].Value)
        PrefsForm._y += 4                                                   ; a little less than Gap: this page is full
        terminal := PrefsForm.Pair(["Features.Terminal.Prefix", "Prefs.TerminalPrefix", "S"]
            , ["Features.Terminal.Shell", "Prefs.TerminalShell", "M", "combo", ["cmd", "powershell", "pwsh", "wt"], ["Command Prompt (cmd)", "Windows PowerShell", "PowerShell 7 (pwsh)", "Windows Terminal (wt)"]])
        terminal.Second.GetPos(&shellX)                                     ; or a program path with arguments: up to the right edge
        terminal.Second.Move(, , PrefsForm.ContentX + PrefsForm.ContentW - shellX)
        added(() => checks["Terminal"].Value)
        ; bookmarks and windows: also in normal search + a keyword that searches only them; browser history: only with its keyword (private)
        for row in [["Bookmarks", "Prefs.Feature.Bookmarks"], ["Windows", "Prefs.Feature.Windows"], ["BrowserHistory", "Prefs.Feature.BrowserHistory"]] {
            rowY := PrefsForm._y
            sideX := x0 + columnW                                           ; the keyword: aligned with the right column of the features above
            if (row[1] = "BrowserHistory") {
                PrefsForm.Label(row[2])
                PrefsForm._y += 3
                PrefsForm.Add("Text", "x" PrefsForm.InputX() " w" (sideX - 8 - PrefsForm.InputX()), I18n.T("Prefs.KeywordOnly"))
                PrefsForm._y -= 3
            } else {                                                        ; a table row: the feature's name, then its check box and keyword
                PrefsForm.Label(row[2], 1)
                PrefsForm.Check("Features." row[1] ".InDefaultResults", "Prefs.ShowInNormal", PrefsForm.InputX(), , , sideX - 8 - PrefsForm.InputX())
            }
            field := PrefsForm.SideField(rowY, sideX, "Features." row[1] ".Keyword", "Prefs.FeatureKeyword")
            field.GetPos(, &fieldY, , &fieldH)
            PrefsForm._y := Max(rowY + 25, fieldY + fieldH + 8)             ; keyword boxes on two rows at least 5 apart (Chinese / Japanese input boxes are taller)
            added(((feature) => () => checks[feature].Value)(row[1]))       ; this row's feature (not the loop variable, which moves on)
        }
        PrefsForm._y -= 3
        PrefsForm.Desc("Prefs.FeatureKeyword", PrefsForm.LabelX())        ; below the rows' names, as other descriptions on a page in sections
        from := page.Controls.Length                                        ; the description is for all three rows: never grayed out
        PrefsForm.LinesButton("Features.Bookmarks.BrowserFolders", "Prefs.BrowserFolders", {Summary: (lines) => PrefsPages.BrowserFolderSummary(lines)})   ; no description: this page is full (it is in the Edit... window)
        added(() => checks["Bookmarks"].Value || checks["BrowserHistory"].Value)   ; the other browsers' folders: read for bookmarks and history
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

    static BuildApplications() {
        PrefsForm.BeginPage("Prefs.Page.Applications", 130, true)          ; in sections: labels, check boxes and descriptions at one left edge
        PrefsForm.Section("Prefs.Section.AppIndex")
        PrefsForm.LinesButton("Features.Applications.Folders", "Prefs.AppFolders")
        PrefsForm.Csv("Features.Applications.FileTypes", "Prefs.AppFileTypes", "L")
        PrefsForm.Field("Features.Applications.Exclude", "Prefs.AppExclude", "L")
        PrefsForm.FieldButton("Features.Applications.Depth", "Prefs.AppDepth", "Prefs.RebuildIndex", (button, *) => PrefsPages._RebuildApps(button))                   ; no refresh interval: the folders are watched and updated on changes
        PrefsForm.Section("Prefs.Section.AppResults")
        PrefsForm.LinesButton("Features.Applications.Hidden", "Prefs.AppHidden", {Summary: (lines) => PrefsPages.NameSummary(lines)})
        PrefsForm.Check("Features.Applications.StoreApps", "Prefs.StoreApps")
        PrefsForm.Check("Features.Applications.MatchPinyin", "Prefs.MatchPinyin")
    }

    static BuildFileSearch() {
        PrefsForm.BeginPage("Prefs.Page.FileSearch", 130, true)            ; in sections: labels, check boxes and descriptions at one left edge
        PrefsForm.Section("Prefs.Section.FileStart")
        PrefsForm.Check("Features.FileSearch.SpacePrefix", "Prefs.SpacePrefix")
        PrefsForm.Check("Features.FileSearch.QuotePrefix", "Prefs.QuotePrefix")
        PrefsForm.Pair(["Features.FileSearch.Keywords", "Prefs.FileKeywords", "M", "csv"], ["Features.FileSearch.FolderKeywords", "Prefs.FolderKeywords", "S", "csv"])
        PrefsForm.Csv("Features.FileSearch.RecentKeywords", "Prefs.RecentKeywords", "M")
        PrefsForm.LinesButton("Features.FileSearch.TypeFilters", "Prefs.TypeFilters", {Summary: (lines) => PrefsPages.TypeFilterSummary(lines), AlignPairs: true})
        PrefsForm.Section("Prefs.Section.FileResults")
        PrefsForm.Field("Features.FileSearch.MaxResults", "Prefs.FileMaxResults", "S", "number")
        inNormal := PrefsForm.Check("Features.FileSearch.InDefaultResults", "Prefs.FileInDefault")
        ; only used with files in normal results: one step in (Decisions 12-01); how they match, then from how many letters and how many
        ; (that row aligned with the keyword boxes above)
        PrefsForm.Sub(1)
        match := PrefsForm.Choice("Features.FileSearch.DefaultResultsMatch", "Prefs.FileDefaultMatch", ["Start", "Contains"]
            , [I18n.T("Prefs.FileDefaultMatch.Start"), I18n.T("Prefs.FileDefaultMatch.Contains")])
        counts := PrefsForm.Pair(["Features.FileSearch.MinQueryLength", "Prefs.FileMinLength", "S", "number"], ["Features.FileSearch.DefaultResultsLimit", "Prefs.FileDefaultLimit", "S", "number"])
        PrefsForm.Sub(0)
        update := (*) => (match.Enabled := counts.First.Enabled := counts.Second.Enabled := inNormal.Value = 1)
        update()
        inNormal.OnEvent("Click", update)
        PrefsForm.Section("Prefs.Section.Browse")                           ; browsing folders is always available: one line and a link to the Wiki section
        browseHelp := HelpProvider.WikiPage("File-Search") (SubStr(I18n.Lang, 1, 2) = "zh" ? "#浏览文件夹" : "#browsing-folders")
        PrefsForm.LinkDesc(I18n.T("Prefs.BrowseFolders", browseHelp), PrefsForm.ContentX)
    }

    ; Search sources: Everything (searches the whole disk while it runs) and the built-in file index when Everything isn't running
    static BuildFileIndex() {
        PrefsForm.BeginPage("Prefs.Page.FileIndex", 130, true)
        PrefsForm.Section("Prefs.Section.Everything")
        pinyinHelp := HelpProvider.WikiPage("File-Search") (SubStr(I18n.Lang, 1, 2) = "zh" ? "#常见问题" : "#troubleshooting")
        PrefsForm.LinkDesc(I18n.T("Prefs.EverythingPinyin", pinyinHelp), PrefsForm.ContentX)                    ; the section's description: how to make Everything support pinyin (to compare with the pinyin note in the built-in index section)
        PrefsForm.Check("Features.FileSearch.UseEverything", "Prefs.UseEverything", , I18n.T(Everything.IsRunning() ? "Prefs.Running" : "Prefs.NotRunning"))            ; whether it is running now
        PrefsForm.Field("Features.FileSearch.EverythingFilter", "Prefs.EverythingFilter", "L")
        PrefsForm.Field("Features.FileSearch.EverythingPath", "Prefs.EverythingPath", "L", "folder")
        PrefsForm.Section("Prefs.Section.BuiltinIndex")
        PrefsForm.LinesButton("Features.FileSearch.ScopeFolders", "Prefs.ScopeFolders")
        PrefsForm.FieldButton("Features.FileSearch.ScopeDepth", "Prefs.ScopeDepth", "Prefs.RebuildFileIndex", (button, *) => PrefsPages._RebuildFiles(button))
        PrefsForm.Field("Features.FileSearch.ScopeExclude", "Prefs.ScopeExclude", "L")
        PrefsForm.Pair(["Features.FileSearch.MaxEntries", "Prefs.MaxEntries", "S", "number"], ["Features.FileSearch.RefreshMinutes", "Prefs.RefreshMinutes", "S", "number"])
    }

    static BuildCommands() {
        PrefsForm.BeginPage("Prefs.Page.Commands")
        list := PrefsForm.List("CustomCommands", 540
            , [["Prefs.Col.Title", "Title", 140], ["Prefs.Col.Type", "Type", 70], ["Prefs.Col.Target", "Target", 150], ["Prefs.Col.Keyword", "Keyword", 70], ["Prefs.Col.Status", "Status", 70]]   ; Status takes the rest (about 125 px): "Unknown {date}"
            , (owner, title, item, original) => PrefsPages.EditCommand(owner, title, item), () => CustomCommandProvider.NewCommand()   ; the edit dialog with "Set Hotkey..." (the Hotkeys list being edited)
            , (item, roots) => CustomCommandProvider.CheckTarget(item, roots), "", true
            , {Label: "Prefs.AddExamples", Keys: (item) => PrefsPages.CommandKeys(item)}
            , PrefsPages._TableMenu({Title: "Cmd.Import.Title", Columns: "Cmd.Import.Columns", None: "Cmd.Import.None"   ; More ▾: Import / Export (#691)
                , Skipped: "Cmd.Import.Skipped", Done: "Cmd.Export.Done", FileName: "Custom Commands.csv"
                , Import: (rows, items) => CustomCommandProvider.ImportRows(rows, items), Export: (items) => CustomCommandProvider.ExportRows(items)})
            , {DeletePrompt: (item) => CustomCommandProvider.DeleteQuestion(item, PrefsPages._WorkingHotkeys())   ; the hotkeys that run it go too
             , AfterDelete: (item) => CustomCommandProvider.RemoveHotkeys(item, PrefsPages._WorkingHotkeys())   ; (the Hotkeys page redraws when shown)
             , Hint: (item) => CustomCommandProvider.PlaceholderStatus(item, PrefsPages._WorkingHotkeys())   ; e.g. "{query} empty"
             , Duplicate: (item, items) => PrefsPages.DuplicateCommand(item, items)})
        PrefsForm._current.OnShow := () => list.Redraw.Call()               ; a hotkey set on the Hotkeys page meanwhile can give a {query} command its text
        PrefsForm.Note("Prefs.CommandsNote")
    }

    ; Duplicate on the Commands page (#695): a copy of the command named "<title> (2)" (the first number no other command has; "A (2)"
    ; gives "A (3)", not "A (2) (2)"), without its Id (it gets one of its own: the hotkeys and content types that use the original keep
    ; using it) and without its keyword (two commands with one keyword would both match it)
    static DuplicateCommand(command, commands) {
        copy := PreferencesWindow.DeepCopy(command)
        if copy.Has("Id")
            copy.Delete("Id")
        copy["Keyword"] := ""
        title := copy.Has("Title") ? Trim(copy["Title"]) : ""
        if (title = "")
            return copy
        stem := TextTools.Replace(title, "\s\(\d{1,3}\)$")            ; not a year: "Report (2026)" stays
        taken := Map()
        taken.CaseSense := false
        for each in commands
            if (each is Map && each.Has("Title"))
                taken[Trim(each["Title"])] := true
        n := 2
        while taken.Has(stem " (" n ")")
            n++
        copy["Title"] := stem " (" n ")"
        return copy
    }

    ; A command's edit dialog in Preferences: hotkeys set there go to the Hotkeys list being edited (saved on Apply, as other changes)
    static EditCommand(owner, title, item) {
        if !(PrefsPages._WorkingHotkeys() is Array)
            PreferencesWindow.SetPath(PreferencesWindow.Working, "Hotkeys", [])
        commands := PreferencesWindow.GetPath(PreferencesWindow.Working, "CustomCommands")
        result := CustomCommandProvider.EditDialog(owner, title, item, {Commands: (commands is Array) ? commands : [], Hotkeys: PrefsPages._WorkingHotkeys()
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
        PrefsForm.Field("General.SelectionHotkey", "Prefs.SelectionHotkey", "K", "hotkey")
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
            , {Label: "Prefs.AddExamples", Keys: (item) => PrefsPages.SelectionTypeKeys(item), After: () => PrefsPages._AddSelectionExampleCommands()})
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
        PrefsForm.Desc("Prefs.SelectionTest", PrefsForm.LabelX())          ; how to use the test box: below the label, as other descriptions on a page in sections
        PrefsForm._y -= 6
        result := window.Add("Text", "x" PrefsForm.LabelX() " y" PrefsForm._y " w" (PrefsForm.ContentX + PrefsForm.ContentW - PrefsForm.LabelX()) " r2 Hidden")
        PrefsForm._current.Controls.Push(result)
        PrefsForm.Below(4, result)
        update(*) {
            types := ContentTypes.SampleTypes(sample.Value, list.Items)
            result.Value := types.Length ? PrefsPages.SelectionTestText(types, commandList()) : ""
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
        PrefsPages._selection := {List: list, Sample: sample, Result: result, Browse: browse}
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
    static SelectionTypeKeys(item) => [PrefsPages._Field(item, "Name") = "" ? "" : "Name: " PrefsPages._Field(item, "Name")]
    static _selection := ""

    static BuildSnippets() {
        PrefsForm.BeginPage("Prefs.Page.Snippets", 150, true), page := PrefsForm._current   ; in sections: labels, check boxes and descriptions at one left edge
        PrefsForm.Section("Prefs.Section.Snippets")
        PrefsForm.List("Snippets", 190                                      ; 30 px less for the section title
            , [["Prefs.Col.Name", "Name", 150], ["Prefs.Col.Keyword", "Keyword", 90], ["Prefs.Col.Text", "Text", 300]]
            , SnippetProvider.EditorFields(), () => SnippetProvider.NewSnippet(), "", "", true
            , {Label: "Prefs.AddExamples", Keys: (item) => PrefsPages.SnippetKeys(item)}
            , PrefsPages._TableMenu({Title: "Snippet.Import.Title", Columns: "Snippet.Import.Columns", None: "Snippet.Import.None"   ; More ▾: Import / Export, then Add Examples
                , Skipped: "Snippet.Import.Skipped", Done: "Snippet.Export.Done", FileName: "Snippets.csv", Export: (items) => SnippetProvider.ExportRows(items)
                , Import: (rows, items) => SnippetProvider.ImportRows(rows, items, PreferencesWindow.GetPath(PreferencesWindow.Working, "Features.Snippets.ExpandPrefix"))}))
        PrefsForm.Section("Prefs.Section.Options")
        ; searching and pasting (also for snippets run from the search window), then auto-expansion with the rows that only matter
        ; while it is on, one step in and grayed out with it (Decisions 12-01)
        PrefsForm.Check("Features.Snippets.SearchText", "Prefs.SnippetSearchText")
        PrefsForm.Field("Features.Snippets.Keyword", "Prefs.SnippetKeyword", "K")
        PrefsForm.Pair(["Features.Snippets.PasteMode", "Prefs.PasteMode", "K", "choice", ["Auto", "Clipboard", "Type"], [I18n.T("Prefs.PasteMode.Auto"), I18n.T("Prefs.PasteMode.Clipboard"), I18n.T("Prefs.PasteMode.Type")]]
            , ["Features.Snippets.PasteDelay", "Prefs.PasteDelay", "K", "number"])
        expand := PrefsForm.Check("Features.Snippets.AutoExpand", "Prefs.SnippetAutoExpand")
        PrefsForm.Sub(1), from := page.Controls.Length
        PrefsForm.Field("Features.Snippets.ExpandPrefix", "Prefs.ExpandPrefix", "K")
        PrefsForm.LinesButton("Features.Snippets.ExpandExclude", "Prefs.ExpandExclude")
        PrefsForm.Sub(0)
        expanding := []
        Loop page.Controls.Length - from
            expanding.Push(page.Controls[from + A_Index])
        update := (*) => PrefsForm._EnableAll(expanding, expand.Value = 1)
        update()
        expand.OnEvent("Click", update)
        PrefsPages._snippetsPage := {Expand: expand, Update: update}
    }

    static _snippetsPage := ""

    ; "Add Examples" / "Add Built-ins": the texts that identify an item, so that a default already in the list is skipped (PrefsForm.AddMissing).
    ; Keywords may hold several, separated by commas: sharing any one of them counts. "" = nothing to compare
    static CommandKeys(item) => PrefsPages._Keys(item, "Title")             ; custom commands: the title or a keyword
    static SnippetKeys(item) => PrefsPages._Keys(item, "Name")              ; snippets: the name or a keyword
    static EngineKeys(item) => PrefsPages._Keys(item, "Id")                 ; search engines: the built-in Id or a keyword

    ; custom hotkeys: the key and the window it works in, together; the key as HotkeyBox writes it (Ctrl+Alt+F typed as !^f is ^!f)
    static HotkeyKeys(item) {
        key := TextTools.Replace(PrefsPages._Field(item, "Key"), "^[~*$]+")      ; hotkey options that don't change the key
        if (key = "")
            return [""]
        if TextTools.Match(key, "^((?:[<>]?[\^!+#])*)(.+)$", &m)
            key := HotkeyBox.Compose(m[1], m[2])
        return [key "|" PrefsPages._Field(item, "WinTitle")]
    }

    static _Keys(item, nameKey) {
        name := PrefsPages._Field(item, nameKey)
        keys := [name = "" ? "" : nameKey ": " name]
        for keyword in SearchQuery.Keywords(PrefsPages._Field(item, "Keyword"))
            keys.Push("Keyword: " keyword)
        return keys
    }

    static _Field(item, key) => (item is Map && item.Has(key)) ? Trim(item[key] "") : ""

    ; "Import from a table..." / "Export to CSV..." in the More menu of a list (snippets, custom commands, web searches). kind: the list's own
    ; texts (Title, Columns, None, Skipped, Done: I18n keys), FileName (suggested when exporting), Import: (rows, items) => {Added, Updated,
    ; Skipped} merging the rows into the list's items in place, Export: (items) => rows (the first one the header)
    static _TableMenu(kind) => [{Label: I18n.T("Table.Import"), Click: (list, *) => PrefsPages._ImportTable(list, kind)}
                              , {Label: I18n.T("Table.Export"), Click: (list, *) => PrefsPages._ExportTable(list, kind)}]

    ; Import from a table: paste what was copied from Excel, or read a CSV / TSV file; merged into the list (closing Preferences with Cancel doesn't save it)
    static _ImportTable(list, kind) {
        owner := PreferencesWindow.Gui, title := I18n.T(kind.Title), state := {Message: ""}
        g := Gui("+Owner" owner.Hwnd " -MinimizeBox", title)
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        g.AddText("xm w560", I18n.T("Table.Import.Help"))
        g.SetFont("s8")
        g.AddText("xm y+4 w560 cGray", I18n.T(kind.Columns))
        g.SetFont("s9")
        box := g.AddEdit("xm y+8 w560 r12 +Multi +WantTab")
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
        try PrefsPages.WriteCsv(target, rows)
        catch as e {
            MsgBox(e.Message, title, "Icon! Owner" owner.Hwnd)
            return
        }
        MsgBox(I18n.T(kind.Done, rows.Length - 1, target), title, "Iconi Owner" owner.Hwnd)
    }

    ; rows -> a CSV file, UTF-8 with a BOM (Excel reads it without garbled text); written whole before an old file is replaced (SafeFile),
    ; so a write that fails halfway leaves the old one as it was
    static WriteCsv(target, rows) => SafeFile.WriteText(target, Chr(0xFEFF) DelimitedText.ToCsv(rows))

    ; Clipboard, in sections: Clipboard history (on / off, how to open it, how much) / Saving (images too: only recorded while the history is saved) /
    ; Recording; settings that don't apply are grayed out.
    ; With clipboard history off (the check box at the top, the same one as on the Features page) none of them applies, the hotkey isn't
    ; even registered (#751): all are grayed out. "Clear History Now" stays: what was saved is still on the disk.
    ; The hotkey box and the number boxes below it share one width, and the boxes of the right-hand column line up
    static BuildClipboard() {
        PrefsForm.BeginPage("Prefs.Page.Clipboard", 130, true), page := PrefsForm._current   ; 130: room for "Keep images" two steps in (a dependent row of a dependent row)
        boxW := 130, rightW := PrefsForm.WidthS + 10                      ; the hotkey and number boxes; the right-hand boxes (Keyword, Max length)
        PrefsForm.Section("Prefs.Section.ClipHistory")
        PrefsForm.FeatureToggle("Clipboard", "Prefs.Toggle.Clipboard", () => PrefsPages.ShowClipboardOn())
        before := page.Controls.Length                                      ; the check box stays enabled
        opening := PrefsForm.Pair(["Features.Clipboard.Hotkey", "Prefs.ClipHotkey", boxW, "hotkey"], ["Features.Clipboard.Keyword", "Prefs.ClipKeyword", rightW])
        sizes := PrefsForm.Pair(["Features.Clipboard.MaxItems", "Prefs.ClipMaxItems", boxW, "number"], ["Features.Clipboard.MaxItemLength", "Prefs.ClipMaxLength", rightW, "number"])
        PrefsForm.AlignPairRows(opening, sizes)                              ; "Max length" is wider than "Keyword"
        PrefsForm.Unit(sizes.Second, "Prefs.ClipMaxLength.Unit")
        PrefsForm.Section("Prefs.Section.ClipSaving")
        persist := PrefsForm.Check("Features.Clipboard.Persist", "Prefs.ClipPersist")
        PrefsForm.Sub(1)                                                    ; where and images: only while the history is kept after quitting
        sizes.Second.GetPos(&maxX, , &maxW)                                 ; Save in ends where the Max length box ends (wider only if an option needs it)
        storage := PrefsForm.Choice("Features.Clipboard.LocalFiles", "Prefs.ClipStorage", [0, 1, 2]            ; where it is stored (ClipboardProvider.PlaceStorage)
            , [I18n.T("Prefs.ClipStorage.Data"), I18n.T("Prefs.ClipStorage.Files"), I18n.T("Prefs.ClipStorage.All")], maxX + maxW - PrefsForm.InputX())
        images := PrefsForm.Check("Features.Clipboard.Images", "Prefs.ClipImages")
        PrefsForm.Sub(2)
        maxImages := PrefsForm.Field("Features.Clipboard.MaxImages", "Prefs.ClipMaxImages", boxW, "number")
        PrefsForm.Sub(0)                                                    ; how image thumbnails look: also for images already in the history
        PrefsForm.Check("Features.Clipboard.FillThumbnails", "Prefs.ClipFillThumbs")
        PrefsForm.Section("Prefs.Section.ClipRecording")
        PrefsForm.Check("Features.Clipboard.MergeDoubleCopy", "Prefs.ClipMerge")
        PrefsForm.LinesButton("Features.Clipboard.IgnoreApps", "Prefs.ClipIgnoreApps")
        keep := Map()
        Loop before
            keep[page.Controls[A_Index].Hwnd] := true
        clearFrom := page.Controls.Length
        PrefsForm.Button("Prefs.ClipClear", (*) => PrefsPages.ClearClipboard())
        Loop page.Controls.Length - clearFrom                               ; the Clear button (and a description, if it gets one)
            keep[page.Controls[clearFrom + A_Index].Hwnd] := true
        ; images are only recorded while the history is kept after quitting (Prefs.ClipImages.Desc)
        update := (*) => (storage.Enabled := images.Enabled := persist.Value = 1
            , maxImages.Enabled := persist.Value = 1 && images.Value = 1)
        persist.OnEvent("Click", update)
        images.OnEvent("Click", update)
        grayed := []
        for ctrl in page.Controls
            if !keep.Has(ctrl.Hwnd)
                grayed.Push(ctrl)
        PrefsPages._clipboardPage := {Grayed: grayed, Update: update}
        PrefsPages.ShowClipboardOn()
    }

    static _clipboardPage := ""

    ; Grays out the Clipboard page when clipboard history is off (see BuildClipboard); returns whether it is on
    static ShowClipboardOn() {
        ui := PrefsPages._clipboardPage
        on := PreferencesWindow.BoundValue("Features.Clipboard.Enabled") ? true : false
        for ctrl in ui.Grayed
            ctrl.Enabled := on
        if on
            ui.Update.Call()
        return on
    }

    static ClearClipboard() {
        counts := ClipboardProvider.Counts()
        owner := " Owner" PreferencesWindow.Gui.Hwnd
        if (counts.Total = counts.Pinned) {
            MsgBox(I18n.T("Prefs.ClipClear.Nothing", counts.Pinned), App.Name, "Iconi" owner)
            return
        }
        if (MsgBox(I18n.T("Prefs.ClipClear.Confirm", counts.Total - counts.Pinned, counts.Pinned), App.Name, "YesNo Icon? Default2" owner) = "Yes")
            ClipboardProvider.Clear()
    }

    static BuildWebSearch() {
        PrefsForm.BeginPage("Prefs.Page.WebSearch", 130)
        PrefsForm.List("Features.WebSearch.Engines", 320
            , [["Prefs.Col.Keyword", "Keyword", 70], ["Prefs.Col.Title", "Title", 130], ["Prefs.Col.Url", "Url", 340, (value) => TextTools.Replace(Trim(value, " `t`r`n"), "\s*\R\s*", "  |  ")]]
            , WebSearchProvider.EditorFields(), () => WebSearchProvider.NewEngine(), "", "", true
            , {Label: "Prefs.AddBuiltins", Keys: (item) => PrefsPages.EngineKeys(item)}
            , PrefsPages._TableMenu({Title: "Web.Import.Title", Columns: "Web.Import.Columns", None: "Web.Import.None"   ; More ▾: Import / Export (#691)
                , Skipped: "Web.Import.Skipped", Done: "Web.Export.Done", FileName: "Web Searches.csv"
                , Import: (rows, items) => WebSearchProvider.ImportRows(rows, items), Export: (items) => WebSearchProvider.ExportRows(items)}))
        PrefsForm.Csv("Features.WebSearch.Fallbacks", "Prefs.Fallbacks", "L")
    }

    ; Calculator in sections: currency conversion, the history, structural calculation (beam main bars / steel area) and its parameters.
    ; The check box at the top is the one on the Features page too (FeatureToggle); with it off the rest is grayed out, except
    ; Clear... (the history is still saved)
    static BuildCalculator() {
        base := "Features.Calculator."
        PrefsForm.BeginPage("Prefs.Page.Calculator", 150, true), page := PrefsForm._current
        PrefsForm.Section("Prefs.Section.Calculator")
        grayOut := ""
        toggle := PrefsForm.FeatureToggle("Calculator", "Prefs.Toggle.Calculator", () => grayOut.Call())   ; also after a click on the Features page
        after := page.Controls.Length
        PrefsForm.Check(base "Currency", "Prefs.Currency")
        ; the calculation history (#583): [x] Remember calculations [Clear...] / Rows below a result [N]; Clear... at the right end of the row
        PrefsForm.Section("Prefs.Section.CalcHistory")
        x := PrefsForm.LabelX(), clearX := PrefsForm.ContentX + PrefsForm.ContentW - PrefsForm.WidthS
        remember := PrefsForm.Add("Checkbox", "x" x " w" (clearX - 8 - x), I18n.T("Prefs.CalcHistory"))
        remember.Value := PreferencesWindow.GetPath(PreferencesWindow.Working, base "History") ? 1 : 0
        PrefsForm.Bind(base "History", () => remember.Value)
        clear := PrefsPages._RowButton(remember, clearX, "Prefs.ClearRecent", (*) => PrefsPages.ClearCalcHistory())
        PrefsForm.Below(6, remember, clear)
        PrefsForm.Sub(1)                                                    ; the number only matters while the box is checked: a dependent row
        count := PrefsForm.Field(base "HistoryCount", "Prefs.CalcHistoryCount", "S", "number")
        PrefsForm.Sub(0)
        update := ""
        remember.OnEvent("Click", (*) => ((remember.Value && !(IsInteger(count.Value) && count.Value > 0))
            ? (count.Value := AppSettings.Defaults()["Features"]["Calculator"]["HistoryCount"]) : 0, update()))   ; checked with no number: the default
        PrefsForm.Section("Prefs.Section.Structural")
        structural := PrefsForm.Check(base "StructuralCalc", "Prefs.StructuralCalc")
        PrefsForm.Sub(1)                                                    ; the beam values are only used for the structural results
        first := page.Controls.Length + 1
        PrefsForm.Field(base "RebarCover", "Prefs.RebarCover", "S", "number")               ; one row per item: labels and input boxes each aligned
        PrefsForm.Field(base "MaxBarSpacing", "Prefs.MaxBarSpacing", "S", "number")
        PrefsForm.Csv(base "BarSizes", "Prefs.BarSizes", "M", true)
        PrefsForm.Field(base "BarPrefix", "Prefs.BarPrefix", "S")
        PrefsForm.Sub(0)
        beam := []
        Loop page.Controls.Length - first + 1
            beam.Push(page.Controls[first + A_Index - 1])
        update := (*) => (count.Enabled := remember.Value = 1, PrefsForm._EnableAll(beam, structural.Value = 1))
        structural.OnEvent("Click", update)
        grayOut := PrefsForm.EnableWith(toggle, page.Controls, after + 1, [clear], update)
    }

    ; Scripts extension in sections: the Scripts folder (Features.Scripts.Folder), the keyword and the editor (#802), the scripts found (double-click edits, EditScript). The check box at the top is
    ; the one on the Features page too (FeatureToggle); with it off the rest is grayed out
    static BuildScripts() {
        PrefsForm.BeginPage("Prefs.Page.Scripts", 120, true), page := PrefsForm._current
        PrefsForm.Section("Prefs.Section.Scripts")
        grayOut := ""
        toggle := PrefsForm.FeatureToggle("Scripts", "Prefs.Toggle.Scripts", () => grayOut.Call())   ; also after a click on the Features page
        after := page.Controls.Length
        folder := PrefsForm.Field("Features.Scripts.Folder", "Prefs.Group.ScriptsFolder", "L", "folder")
        Win.SetCueBanner(folder.Hwnd, ScriptProvider.DefaultDir)            ; empty = this folder (#802)
        PrefsForm._y += 4
        PrefsForm.Buttons(""                                                ; the script library: the website's list of ready-made scripts
            , ["Prefs.ScriptsFolder", (*) => (ScriptProvider.OpenFolder(), PrefsPages._FillScripts())]
            , ["Prefs.ScriptLibrary", (*) => ActionCatalog.OpenUrl(App.Website "#scripts")])
        PrefsForm.Field("Features.Scripts.Keyword", "Prefs.ScriptKeyword", "S")
        editor := PrefsForm.Field("Features.Scripts.Editor", "Prefs.ScriptEditor", "L", "file")
        Win.SetCueBanner(editor.Hwnd, I18n.T("Prefs.ScriptEditor.Empty"))   ; empty = Windows' "Edit" for the type, else Notepad (#802)
        PrefsForm.Section("Prefs.Section.ScriptList")
        listView := PrefsForm.Add("ListView", "w" PrefsForm.ContentW " h170 -Multi NoSort Grid ReadOnly"
            , [I18n.T("Prefs.Col.Name"), I18n.T("Prefs.Col.Keyword"), I18n.T("Prefs.Col.Argument"), I18n.T("Prefs.Col.Selection"), I18n.T("Prefs.Col.Mode"), I18n.T("Prefs.Col.File")])
        for index, width in [105, 60, 80, 80, 130, 80]   ; the last one (File) fills the rest
            listView.ModifyCol(index, width)
        listView.OnEvent("DoubleClick", (ctrl, row) => (row && row <= ScriptProvider.Scripts.Length) ? ScriptProvider.EditScript(ScriptProvider.Scripts[row])
            : (row && !ScriptProvider.Scripts.Length) ? ActionCatalog.OpenUrl(App.Website "#scripts") : "")   ; the "no scripts yet" row: the script library
        listView.OnEvent("ItemSelect", (ctrl, row, selected) => PrefsPages._ShowScriptDetail(selected ? row : 0))
        listView.OnEvent("ContextMenu", (ctrl, row, isRightClick, x, y) => PrefsPages._ScriptMenu(row, x, y))
        listView.OnNotify(-12, (ctrl, lParam) => PrefsPages._ScriptRowDraw(lParam))   ; NM_CUSTOMDRAW: a filter script that can't run is red
        PrefsPages._scriptList := listView, PrefsPages._scriptDetail := ""   ; created below: not the control of a window closed before
        PrefsPages._FillScripts()
        PrefsForm.Below(6, listView)
        PrefsPages._scriptDetail := PrefsForm.Add("Text", "x" PrefsForm.ContentX " w" PrefsForm.ContentW " r3 cGray 0x180")   ; at least three lines, taller for a longer text (_ShowScriptDetail);
                                                                            ; SS_NOPREFIX: & shows as it is; SS_NOTIFY: the tooltip of a text cut off gets the mouse
        PrefsPages._scriptDetail.GetPos(, , , &minH)
        PrefsPages._scriptPage := page, PrefsPages._scriptDetailMinH := minH
        PrefsPages._scriptTip := Win.AddTooltip(PrefsPages._scriptDetail.Hwnd, "")   ; the whole text when it is cut off (empty: no tooltip)
        PrefsForm.Below(6, PrefsPages._scriptDetail)
        PrefsForm.Note("Prefs.ScriptsNote")
        grayOut := PrefsForm.EnableWith(toggle, page.Controls, after + 1)
    }

    static _scriptList := "", _scriptDetail := "", _scriptPage := "", _scriptDetailMinH := 0, _scriptTip := 0

    ; Below the list: what the selected script is (the script library's @altrun.description, in Chinese for a Chinese UI), what it
    ; needs and where it connects, then its path; nothing selected: empty
    static ScriptDetail(script) {
        meta := script.HasOwnProp("Meta") ? script.Meta : Map()
        zh := SubStr(I18n.Lang, 1, 2) = "zh"
        get(key) => (zh && meta.Has(key "_zh") && meta[key "_zh"] != "") ? meta[key "_zh"] : meta.Has(key) ? meta[key] : ""
        facts := []
        if ((needs := get("requires")) != "")
            facts.Push(I18n.T("Prefs.ScriptNeeds", needs))
        if meta.Has("network")
            facts.Push((Trim(meta["network"]) = "none") ? I18n.T("Prefs.ScriptNoNetwork") : I18n.T("Prefs.ScriptNetwork", Trim(meta["network"])))
        facts.Push(script.Path)
        line := ""
        for fact in facts
            line .= (line = "" ? "" : " · ") fact
        description := get("description")
        return (description != "") ? description "`n" line : line
    }

    ; The note below moves down for a long text, as far as the bottom buttons allow; a text still cut off is shown whole in a tooltip
    static _ShowScriptDetail(row) {
        if !IsObject(detail := PrefsPages._scriptDetail)
            return
        text := (row && row <= ScriptProvider.Scripts.Length) ? PrefsPages.ScriptDetail(ScriptProvider.Scripts[row]) : ""
        fits := PrefsForm.SetDesc(PrefsPages._scriptPage, detail, text, PrefsPages._scriptDetailMinH, PrefsForm.ButtonY - 10)
        Win.SetTooltipText(PrefsPages._scriptTip, detail.Hwnd, fits ? "" : text)
    }

    ; Right-click on a script (also the Menu key / Shift+F10): Edit (the default, as double-click), Run, Reveal in File Manager, Copy Path.
    ; Run: one that takes text after its keyword opens the search window with the keyword typed, as from the search box
    static _ScriptMenu(row, x, y) {
        if !(row && row <= ScriptProvider.Scripts.Length)
            return
        script := ScriptProvider.Scripts[row]
        PrefsPages._scriptList.Modify(row, "Select Focus")
        popup := Menu()
        popup.Add(I18n.T("Action.EditFile"), (*) => ScriptProvider.EditScript(script))
        popup.Default := I18n.T("Action.EditFile")
        popup.Add(I18n.T("Action.Run"), (*) => (script.Argument != "" && script.Keyword != "" && script.Mode != "filter")
            ? SearchWindow.Show(script.Keyword " ") : ScriptProvider.Run(script))
        popup.Add()
        popup.Add(I18n.T("Action.Reveal"), (*) => ActionCatalog.Reveal(script.Path))
        popup.Add(I18n.T("Action.CopyPath"), (*) => ActionCatalog.SetClipboard(script.Path))
        popup.Show(x, y)
    }

    static JoinNames(names) {                                               ; ["Text", "PDF"] -> "Text, PDF"
        text := ""
        for name in names
            text .= (text = "" ? "" : ", ") name
        return text
    }

    static _FillScripts() {
        static modes := Map("window", "Script.Mode.Window", "silent", "Script.Mode.Silent", "output", "Script.Mode.Output", "filter", "Script.Mode.Filter")
        listView := PrefsPages._scriptList
        if !IsObject(listView)
            return
        ScriptProvider.Load()
        listView.Delete()
        for script in ScriptProvider.Scripts {
            problem := ScriptFilter.Problem(script)                         ; a filter script without a keyword, or of a type that can't give live results
            listView.Add(, script.Title, script.Keyword, script.Argument, PrefsPages.JoinNames(script.Selection)
                , (problem = "NeedsKeyword") ? I18n.T("Script.Mode.NeedsKeyword") : (problem != "") ? I18n.T("Script.Mode.NotForType", script.Ext) : I18n.T(modes[script.Mode]), script.Name)
        }
        if !ScriptProvider.Scripts.Length
            listView.Add(, I18n.T("Prefs.NoScripts"))
        PrefsForm.FitColumns(listView)
        PrefsPages._ShowScriptDetail(0)                                     ; the rows were refilled, none is selected: no details of the old one
    }

    ; The Scripts list: rows of filter scripts with a problem (ScriptFilter.Problem) in the red of a broken hotkey
    static _ScriptRowDraw(lParam) {
        static CDDS_PREPAINT := 0x1, CDDS_ITEMPREPAINT := 0x10001, CDRF_NEWFONT := 0x2, CDRF_NOTIFYITEMDRAW := 0x20
        stage := NumGet(lParam, A_PtrSize * 3, "UInt")
        if (stage = CDDS_PREPAINT)
            return CDRF_NOTIFYITEMDRAW
        row := NumGet(lParam, (A_PtrSize = 8) ? 56 : 36, "UPtr") + 1        ; NMCUSTOMDRAW.dwItemSpec: the 0-based row
        if (stage != CDDS_ITEMPREPAINT || row > ScriptProvider.Scripts.Length || ScriptFilter.Problem(ScriptProvider.Scripts[row]) = "")
            return 0
        rgb := Integer("0x" SubStr(HotkeyEditor.MissingColor, 2))
        NumPut("UInt", ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | ((rgb >> 16) & 0xFF), lParam, (A_PtrSize = 8) ? 80 : 48)   ; NMLVCUSTOMDRAW.clrText
        return CDRF_NEWFONT
    }

    static BuildHotkeys() {
        PrefsForm.BeginPage("Prefs.Page.Hotkeys", 100, true)                   ; in sections: the lists start at the page's left edge (Caps Lock is on the Keyboard page)
        PrefsForm.Section("Prefs.Section.CustomHotkeys")
        list := PrefsForm.List("Hotkeys", 300                               ; 30 px less for the section title: Other hotkeys keeps room for all seven rows
            , [["Prefs.Col.Key", "Key", 150], ["Prefs.Col.Action", "Action", 200], ["Prefs.Col.WinTitle", "WinTitle", 190]]
            , (owner, title, item, original) => HotkeyEditor.Edit(owner, item, original, PreferencesWindow.GetPath(PreferencesWindow.Working, "CustomCommands")
                , PreferencesWindow.AllHotkeys(PreferencesWindow.Working, (path) => PreferencesWindow.BoundValue(path)))   ; its own window: groups with descriptions, a summary line; the commands and hotkeys being edited (one just added can be chosen; a clash shows at once)
            , () => Map("Key", "", "Action", "Search", "SearchText", "", "WinTitle", ""), "", "", true
            , {Label: "Prefs.AddExamples", Keys: (item) => PrefsPages.HotkeyKeys(item)}, ""
            , {RowColor: (item) => PrefsPages.HotkeyRowColor(item)})
        PrefsForm.Note("Prefs.HotkeysNote")
        ; Other hotkeys: read-only, the hotkeys set on other pages (as their boxes are now); double-click goes to that page
        PrefsForm.Section("Prefs.OtherHotkeys")
        others := PrefsForm.Add("ListView", "w" PrefsForm.ContentW " h" (PrefsForm.ButtonY - 10 - PrefsForm._y) " -Multi NoSort ReadOnly Grid"
            , [I18n.T("Prefs.Col.Key"), I18n.T("Prefs.Col.UsedFor"), I18n.T("Prefs.Col.Page")])
        for index, width in [150, 200, 190]
            others.ModifyCol(index, width)
        others.OnEvent("DoubleClick", (ctrl, row) => PrefsPages.GoToOtherHotkey(row))
        PrefsPages._others := {View: others, Items: []}
        PrefsPages.FillOtherHotkeys()
        PrefsForm._current.OnShow := () => (list.Redraw.Call(), PrefsPages.FillOtherHotkeys())   ; command names and the other pages' hotkeys may have changed meanwhile
    }

    static _others := ""                                                    ; the Hotkeys page's "Other hotkeys" list: {View, Items (PreferencesWindow.OtherHotkeys)}

    ; Lists the hotkeys set on other pages, as Preferences shows them now (changed boxes not applied yet)
    static FillOtherHotkeys() {
        ui := PrefsPages._others
        ui.Items := PreferencesWindow.OtherHotkeys(PreferencesWindow.Working, (path) => PreferencesWindow.BoundValue(path))
        ui.View.Opt("-Redraw")
        ui.View.Delete()
        for each in ui.Items
            ui.View.Add("", HotkeyBox.Label(each.Key), each.Purpose, I18n.T(each.Page))
        ui.View.Opt("+Redraw")
        PrefsForm.FitColumns(ui.View)                                       ; the last column fills the width (with or without a scroll bar)
    }

    ; Double-click in "Other hotkeys": shows the page the hotkey is set on (the focus goes to the page list; a hotkey box would start recording)
    static GoToOtherHotkey(row) {
        if !(IsObject(PrefsPages._others) && row >= 1 && row <= PrefsPages._others.Items.Length)
            return
        PreferencesWindow._SelectRow(PreferencesWindow._PageIndex(PrefsPages._others.Items[row].Page))
        try PreferencesWindow.PageList.Focus()
    }

    ; A hotkey whose custom command was deleted (or whose script isn't there) is red (the color of the edit window's line, as a COLORREF); others normal
    static HotkeyRowColor(item) {
        if !HotkeyEditor.IsMissing(item, PreferencesWindow.GetPath(PreferencesWindow.Working, "CustomCommands"))
            return ""
        rgb := Integer("0x" SubStr(HotkeyEditor.MissingColor, 2))
        return ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | ((rgb >> 16) & 0xFF)
    }

    static _WorkingHotkeys() => PreferencesWindow.GetPath(PreferencesWindow.Working, "Hotkeys")

    ; Quick switch for dialogs (Listary's Quick Switch), in sections; with it off (the check box at the top) the rest is grayed out
    static BuildQuickSwitch() {
        base := "Extensions.QuickSwitch."
        PrefsForm.BeginPage("Prefs.Page.QuickSwitch", 140, true), page := PrefsForm._current
        PrefsForm.Section("Prefs.QuickSwitch")
        toggle := PrefsForm.Check(base "Enabled", "Prefs.Toggle.QuickSwitch")
        after := page.Controls.Length
        PrefsForm.Field(base "Hotkey", "Prefs.QSHotkey", "K", "hotkey")            ; one hotkey for TC / Opus / Explorer: the one used last

        PrefsForm.Section("Prefs.Section.QSDialogs")
        PrefsForm.Check(base "StandardDialogs", "Prefs.QSStandard")       ; ahk_class #32770
        PrefsForm.Check(base "BrowseDialogs", "Prefs.QSBrowse")            ; "Browse for Folder": folder tree only (FileDialogs.LooksLikeBrowseDialog)
        PrefsForm.Check(base "ExtractDialogs", "Prefs.QSExtract")          ; WinRAR / 7-Zip extract windows: the path box only, no Enter (FileDialogs.ExtractPathBox)
        PreferencesWindow._ShieldAfter(PrefsForm.Check(base "AdminDialogs", "Prefs.QSAdmin"))   ; programs running as administrator (AdminHelper); turning it on / off may ask for UAC
        PrefsForm.LinesButton(base "DialogWindows", "Prefs.QSOtherDialogs")
        PrefsForm.LinesButton(base "ExcludeWindows", "Prefs.QSExclude")

        PrefsForm.Section("Prefs.Section.QSAuto")
        PrefsForm.Check(base "AutoSwitch", "Prefs.QSAuto")
        PrefsForm.Check(base "AutoSwitchOnOpen", "Prefs.QSAutoOpen")        ; once per dialog, when it opens
        PrefsForm.LinesButton(base "AutoSwitchExclude", "Prefs.QSAutoExclude")
        PrefsForm.EnableWith(toggle, page.Controls, after + 1)
    }

    ; The dialog panel (part of QuickSwitch): the folder list and search box below open / save dialogs, and the folder menu for the keyboard.
    ; In sections like Quick Switch; no on / off check box at the top: ShowPanel only stops the panel showing by itself, the hotkey still
    ; opens it with all the settings below
    static BuildQuickSwitchPanel() {
        base := "Extensions.QuickSwitch."
        PrefsForm.BeginPage("Prefs.Page.QSPanel", 140, true)
        PrefsForm.Section("Prefs.QSPanelSection")
        PrefsForm.Check(base "ShowPanel", "Prefs.QSPanel")
        PrefsForm.Choice(base "PanelSearch", "Prefs.QSPanelSearch", ["folders", "all"], [I18n.T("Prefs.QSPanelSearch.Folders"), I18n.T("Prefs.QSPanelSearch.All")], "K")
        PrefsForm.Field(base "RecentFolders", "Prefs.QSRecent", "S", "number")
        PrefsForm.LinesButton(base "Favorites", "Prefs.QSFavorites")      ; long paths: the box reaches the right edge
        PrefsForm.Check(base "FavoritesNoSubfolders", "Prefs.QSFavoritesFlat")   ; #687
        PrefsForm.Section("Prefs.QSMenuSection")
        PrefsForm.Field(base "MenuHotkey", "Prefs.QSMenu", "K", "hotkey")
    }

    ; Date stamp (AutoDate): hotkeys and target windows for renaming files and for comment boxes, in sections; with it off (the check box
    ; at the top) the rest is grayed out
    ; Type to Search (TypeToSearch): typing in File Explorer's file list searches that folder, in a standard list its rows. A switch
    ; for each (the lists' with the windows to leave alone, one step in and grayed out with it); what they do and their limits below,
    ; so nobody turns them on without knowing that the list's own typing goes
    static BuildTypeToSearch() {
        PrefsForm.BeginPage("Prefs.Page.TypeToSearch", 140, true), page := PrefsForm._current
        PrefsForm.Section("Prefs.TypeToSearch")
        PrefsForm.Check("Extensions.TypeToSearch.Enabled", "Prefs.Toggle.TypeToSearch")
        lists := PrefsForm.Check("Extensions.TypeToSearch.StandardLists", "Prefs.Toggle.TypeToSearchLists")
        PrefsForm.Sub(1), from := page.Controls.Length
        PrefsForm.LinesButton("Extensions.TypeToSearch.StandardListsExclude", "Prefs.TypeToSearchListsExclude")
        PrefsForm.Sub(0)
        listOnly := []
        Loop page.Controls.Length - from
            listOnly.Push(page.Controls[from + A_Index])
        update := (*) => PrefsForm._EnableAll(listOnly, lists.Value = 1)
        update()
        lists.OnEvent("Click", update)
        PrefsForm.Check("Extensions.TypeToSearch.NearList", "Prefs.Toggle.TypeToSearchNearList")
        PrefsForm.Section("Prefs.Section.TypeToSearchNotes")
        help := HelpProvider.WikiPage("File-Search") (SubStr(I18n.Lang, 1, 2) = "zh" ? "#搜索当前文件夹" : "#searching-the-current-folder")
        PrefsForm.LinkDesc(I18n.T("Prefs.TypeToSearchNotes", help), PrefsForm.ContentX)
    }

    static BuildDateStamp() {
        base := "Extensions.AutoDate."
        PrefsForm.BeginPage("Prefs.Page.DateStamp", 140, true), page := PrefsForm._current
        PrefsForm.Section("Prefs.AutoDate")
        toggle := PrefsForm.Check(base "Enabled", "Prefs.Toggle.AutoDate")
        after := page.Controls.Length
        PrefsForm.Field(base "Hotkey", "Prefs.RenameHotkey", "K", "hotkey")            ; one hotkey: the window decides between the two below
        PrefsForm.Field(base "DateFormat", "Prefs.DateFormat", "K")            ; as wide as the hotkey box above
        PrefsForm.Section("Prefs.Section.DateRename")
        PrefsForm.LinesButton(base "RenameWindows", "Prefs.RenameWindows")
        PrefsForm.Section("Prefs.Section.DateAppend")
        PrefsForm.LinesButton(base "AppendWindows", "Prefs.AppendWindows")
        PrefsForm.EnableWith(toggle, page.Controls, after + 1)
    }

    ; Folder sync tasks: the list with its buttons (Duplicate, and Sync... for the task's window: previewing, running and stopping are
    ; there, this page only sets tasks up), then the options. The window uses the task as it is in the list, before Apply or OK
    static BuildSync() {
        PrefsForm.BeginPage("Prefs.Page.Sync", 150, true), page := PrefsForm._current   ; in sections: labels, check boxes and descriptions at one left edge
        PrefsForm.Section("Prefs.Section.SyncTasks")
        list := PrefsForm.List("SyncTasks", 220                             ; 50 px less: the section title, and Search keyword on its own row below (Chinese fits on Windows)
            , [["Prefs.Col.Name", "Name", 120], ["Sync.Col.Mode", "Mode", 80, (v) => RoboSync.ModeText(v)], ["Sync.Col.Source", "Source", 180]
             , ["Sync.Col.Destination", "Destination", 180]]
            , (owner, title, item, original) => SyncEditor.Edit(owner, I18n.T("Sync.Editor.Title"), item, original, PreferencesWindow.Working["SyncTasks"])
            , () => RoboSync.NewTask(), ""
            , [{Label: I18n.T("Sync.Duplicate"), Width: 80, Gap: 8, Click: (list, *) => PrefsPages._SyncDuplicate(list)}   ; five buttons alike: Add / Edit / Delete / Duplicate / Sync...
             , {Label: I18n.T("Sync.Button.Open"), Width: 80, Gap: 8, Click: (list, *) => PrefsPages._SyncOpen(list)}], false)   ; a short list: its buttons use the row, no filter box
        PrefsForm.Note("Sync.PageNote")

        PrefsForm.Section("Prefs.Section.SyncOptions")
        inSearch := PrefsForm.Check("Features.Sync.Enabled", "Sync.Prefs.Enabled")
        PrefsForm.Sub(1)                                                    ; the keyword only matters while the tasks are in the search results (Decisions 12-01)
        keyword := PrefsForm.Field("Features.Sync.Keyword", "Sync.Prefs.Keyword", "S")
        PrefsForm.Sub(0)
        keywordLabel := page.Controls[page.Controls.Length - 1]             ; the label added just before the box
        update := (*) => (keywordLabel.Enabled := keyword.Enabled := inSearch.Value = 1)
        update()
        inSearch.OnEvent("Click", update)
        PrefsPages._syncPage := {InSearch: inSearch, Keyword: keyword, Update: update}
        PrefsForm.Check("Features.Sync.AutoPreview", "Sync.Prefs.AutoPreview")
        PrefsForm.Field("Features.Sync.KeepLogDays", "Sync.Prefs.KeepLogDays", "S", "number")
        folder := PrefsForm.Info("Sync.Prefs.LogFolder", SyncJobs.LogDir, " r1 cGray 0x8100")
        Win.AddTooltip(folder.Hwnd, SyncJobs.LogDir)
        PrefsForm._y += 4
        PrefsForm.Button("Sync.Prefs.OpenLogFolder", (*) => (DirCreate(SyncJobs.LogDir), Run('explorer.exe "' SyncJobs.LogDir '"')))
        PrefsForm.Desc("", PrefsForm.InputX(), I18n.T("Sync.Prefs.LogNote"))
    }

    static _syncPage := ""

    ; Duplicate: a copy of the selected task in the edit dialog, named "<name> (2)"
    static _SyncDuplicate(list) {
        if !IsObject(task := list.Selected.Call())
            return
        copy := PreferencesWindow.DeepCopy(task)
        if copy.Has("Id")                                                   ; a new task: it gets an Id of its own when saving (hotkeys keep pointing at the original)
            copy.Delete("Id")
        names := Map()
        for item in list.Items
            names[SyncJobs.Key(RoboSync._Get(item, "Name"))] := true
        n := 2
        while names.Has(SyncJobs.Key(task["Name"] " (" n ")"))
            n++
        copy["Name"] := task["Name"] " (" n ")"
        list.Insert.Call(copy)
    }

    ; Sync...: the selected task's window, which only opens (Preview or Sync Now starts it); a running task's shows its progress
    static _SyncOpen(list) {
        if !IsObject(task := list.Selected.Call())
            return MsgBox(I18n.T("Sync.SelectFirst"), I18n.T("Prefs.Page.Sync"), "Iconi Owner" PreferencesWindow.Gui.Hwnd)
        return SyncPreview.OpenTask(ItemEditor.WithDefaults(task, RoboSync.NewTask()))   ; a task written by hand may leave keys out
    }

    ; "About" at the top (icon, name, version, home page, check for updates), the settings and data file locations and actions below
    static BuildAdvanced() {
        PrefsForm.BeginPage("Prefs.Page.Advanced", 94, true)               ; in sections; 94 + the indent: the control column (the about text, the buttons) stays where it was
        textX := PrefsForm.InputX(), textW := PrefsForm.InputW(), top := PrefsForm._y + 6
        PrefsForm._y := top                                                 ; the icon in the left column; text and buttons aligned with the control column below
        if FileExist(App.IconFile)                                         ; without the icon file (e.g. only the exe was copied) use the icon in the exe
            PrefsForm.Add("Picture", "x" (textX - 64 - 18) " w64 h64", App.IconFile)
        else if A_IsCompiled
            PrefsForm.Add("Picture", "x" (textX - 64 - 18) " w64 h64 Icon1", A_ScriptFullPath)
        PreferencesWindow.Gui.SetFont("s15 bold")
        PrefsForm.Add("Text", "x" textX " w" textW, App.Name)
        PreferencesWindow.Gui.SetFont("s9 norm")
        ; tagline, version (what a problem report asks for, on its own line), copyright and license: the same font size, the last two gray, a little more line spacing
        PrefsForm._y := top + 33
        PrefsForm.Add("Text", "x" textX " w" textW, I18n.T("App.Tagline"))
        PrefsForm._y := top + 56
        PrefsForm.Add("Text", "x" textX " w" textW " cGray", I18n.T("Prefs.Version", App.Version) App.AdminSuffix())
        PrefsForm._y := top + 78
        PrefsForm.Add("Text", "x" textX " w" textW " cGray", "© 2013–" SubStr(App.Version, 1, 4) " zhugecaomao   ·   GPL-3.0")            ; the version starts with the release year
        PrefsForm._y := top + 105
        links := ""
        for link in [[App.Website, I18n.T("Prefs.Homepage")], [App.RepoUrl, "GitHub"], [App.RepoUrl "/releases", I18n.T("Update.ReleaseNotes")]
                   , [App.RepoUrl "/issues/new/choose", I18n.T("Prefs.ReportIssue")]]
            links .= (links = "" ? "" : "   ·   ") '<a href="' link[1] '">' link[2] '</a>'
        PrefsForm.Add("Link", "x" textX " w" textW, links)
        PrefsForm._y := top + 134
        PrefsForm.Add("Button", "x" textX " w" PrefsForm.ButtonW " h" PrefsForm.ButtonH, I18n.T("Tray.CheckUpdate"))
            .OnEvent("Click", (*) => UpdateChecker.Check())
        PrefsForm._y := top + 134 + PrefsForm.ButtonH + 22

        PrefsForm.Section("Prefs.Section.Data")
        ; The settings file is ALTRun.json in the data folder, so no extra line; an ellipsis in the middle when the path is too long (SS_PATHELLIPSIS), the full path on hover
        ; With environment variables ("%OneDrive%\ALTRun\Data-%COMPUTERNAME%"): as written, and the folder on this PC below it
        shown := (AppSettings.DataLocation != "") ? AppSettings.DataLocation : AppSettings.DataDir
        folder := PrefsForm.Info("Prefs.Group.DataFolder", shown, " r1 cGray 0x8100")
        Win.AddTooltip(folder.Hwnd, AppSettings.DataDir)
        if (AppSettings.DataLocationMissing != "" || shown != AppSettings.DataDir) {
            PrefsForm._y -= 2
            here := PrefsForm.Add("Text", "x" PrefsForm.InputX() " w" PrefsForm.InputW() " r1 0x8100"
                . (AppSettings.DataLocationMissing != "" ? " cC42B1C" : " cGray")
                , (AppSettings.DataLocationMissing != "") ? I18n.T("Prefs.DataFolderMissingNow", "%" AppSettings.DataLocationMissing "%", AppSettings.DataDir)
                : I18n.T("Prefs.DataFolderHere", AppSettings.DataDir))
            Win.AddTooltip(here.Hwnd, AppSettings.DataDir)
            PrefsForm.Below(6, here)
        }
        PrefsForm._y += 4
        PrefsForm.Buttons(""
            , ["Prefs.EditJson", (*) => (PreferencesWindow.Cancel() || App.EditSettingsFile())]
            , ["Prefs.OpenDataFolder", (*) => PrefsPages._OpenFolder(AppSettings.DataDir)]
            , ["Prefs.ChangeDataFolder", (*) => PrefsPages._ChangeDataFolder()])
        PrefsForm._y -= 2                                                   ; below the description of the buttons, a little apart from it
        PrefsForm.Desc("", PrefsForm.InputX(), I18n.T("Prefs.DataFolderNote"))

        ; What a problem report needs: the debug log (moved here from the General page, next to opening the log) and system info
        PrefsForm.Section("Prefs.Group.Diagnostics")
        PrefsForm.Check("General.SaveLog", "Prefs.SaveLog")
        PrefsForm._y += 4
        PrefsForm.Buttons(""
            , ["Prefs.OpenLog", (*) => PrefsPages._OpenLog()]
            , ["Prefs.CopySystemInfo", (*) => (ActionCatalog.SetClipboard(App.SystemInfo()) && App.Notify(I18n.T("Prefs.SystemInfoCopied")))])

        PrefsForm.Section("Prefs.Section.Reset")
        PrefsForm.Buttons(""
            , ["Prefs.ResetLearning", (*) => PrefsPages._ResetLearning()]
            , ["Prefs.RestoreDefaults", (*) => PrefsPages._RestoreDefaults()])
    }

    ; while there is no log yet ("Write debug log" off, or just switched on and not applied), say how to get one
    static _OpenLog() {
        Logger.Flush()
        if !FileExist(Logger.File)
            return MsgBox(I18n.T("Prefs.NoLog"), App.Name, "Iconi Owner" PreferencesWindow.Gui.Hwnd)
        App.OpenLog()
    }

    ; Reset to defaults: after confirming, back up ALTRun.json (as ALTRun.reset.backup.json, which later saves don't touch, unlike ALTRun.json.bak),
    ; keep what the user added (see AppSettings.KeptOnReset), replace the rest with the defaults and reload.
    ; changes not yet applied in Preferences are dropped
    static _RestoreDefaults() {
        if (MsgBox(I18n.T("Prefs.RestoreDefaultsConfirm"), App.Name, "YesNo Icon! Default2 Owner" PreferencesWindow.Gui.Hwnd) != "Yes")
            return
        backup := AppSettings.ResetBackupFile
        try FileCopy(AppSettings.File, backup, true)
        catch as e
            return MsgBox(I18n.T("Settings.SaveError", e.Message), App.Name, "Icon! Owner" PreferencesWindow.Gui.Hwnd)
        AppSettings.Data := AppSettings.ResetData(AppSettings.Data)
        if !AppSettings.Save()
            return
        Logger.Debug("Preferences: settings restored to defaults, old file kept as " backup)
        App.Reload()
    }

    ; Usage statistics (like Alfred's Usage): totals, a bar chart per day for the last 30 days, the count per feature
    static _usage := ""

    static BuildUsage() {
        PrefsForm.BeginPage("Prefs.Page.Usage", , true)                     ; in sections: no left column; the chart, the table and the button share the page's left edge
        PrefsForm.Section("Usage.Title")
        w := PrefsForm.ContentW, x := PrefsForm.ContentX
        totals := PrefsForm.Add("Text", "w" w)
        PrefsForm.Below(4, totals)
        since := PrefsForm.Add("Text", "w" w " cGray")
        PrefsForm.Below(12, since)
        top := PrefsForm._y, barW := 14, step := 18, chartH := 100
        bars := []
        Loop 30 {
            PrefsForm._y := top
            bars.Push(PrefsForm.Add("Progress", "x" (x + (A_Index - 1) * step) " w" barW " h" chartH " Vertical c3B82F6 BackgroundE6EBF2"))
        }
        PrefsForm._y := top + chartH + 4
        PreferencesWindow.Gui.SetFont("s8")
        first := PrefsForm.Add("Text", "x" x " w100 cGray")
        chart := PrefsForm.Add("Text", "x" (x + 100) " w" (30 * step - barW - 200 + 10) " Center cGray")
        PrefsForm.Add("Text", "x" (x + 30 * step - barW - 90) " w" (90 + barW - 4) " Right cGray", I18n.T("Usage.Today"))
        PreferencesWindow.Gui.SetFont("s9")
        PrefsForm._y += 22
        headers := []
        for key in ["Feature", "Today", "Week", "Month", "All", "Share"]
            headers.Push(I18n.T("Usage.Col." key))
        list := PrefsForm.Add("ListView", "w" w " h272 -Multi NoSort Grid ReadOnly", headers)
        for index, width in [178, 66, 66, 66, 80, 80]
            list.ModifyCol(index, width (index > 1 ? " Right" : ""))
        PrefsForm.Below(8, list)
        clear := PrefsForm.Add("Button", "x" x " w" PrefsForm.ButtonW " h" PrefsForm.ButtonH, I18n.T("Usage.Clear"))   ; below the table, at its left edge
        clear.OnEvent("Click", (*) => PrefsPages._ClearUsage())
        PrefsForm.Below(6, clear)
        PrefsPages._usage := {Totals: totals, Since: since, Bars: bars, First: first, Chart: chart, List: list}
        PrefsPages._RefreshUsage()
    }

    static _RefreshUsage() {
        ui := PrefsPages._usage
        num := (n) => Calc.Thousands(n)
        periods := [Usage.Summary(1), Usage.Summary(7), Usage.Summary(30), Usage.Summary(0)]
        ui.Totals.Value := I18n.T("Usage.Totals", num(Usage.Total(periods[1])), num(Usage.Total(periods[2])), num(Usage.Total(periods[3])), num(Usage.Total(periods[4])))
        all := periods[4]
        ui.Since.Value := I18n.T("Usage.Since", (Usage.Since != "") ? Usage.Since : FormatTime(, "yyyy-MM-dd"), num(all.Has("Show") ? all["Show"] : 0))
        daily := Usage.Daily(30)
        most := 0
        for day in daily
            most := Max(most, day[2])
        for index, bar in ui.Bars {
            bar.Opt("Range0-" Max(most, 1))
            bar.Value := daily[index][2]
        }
        ui.First.Value := SubStr(daily[1][1], 6)
        ui.Chart.Value := I18n.T("Usage.Chart", num(most))

        ; most used first (ties in the order of Usage.Features), "show search window" last
        rows := []
        for order, feature in Usage.Features
            rows.Push({Id: feature, Order: order, All: all.Has(feature) ? all[feature] : 0})
        Loop rows.Length - 1 {
            Loop rows.Length - A_Index {
                a := rows[A_Index], b := rows[A_Index + 1]
                if (b.All > a.All || (b.All = a.All && b.Order < a.Order))
                    rows[A_Index] := b, rows[A_Index + 1] := a
            }
        }
        rows.Push({Id: "Show", Order: 0, All: all.Has("Show") ? all["Show"] : 0})
        total := Usage.Total(all)
        list := ui.List
        list.Delete()
        for row in rows {
            counts := []
            for period in periods
                counts.Push(num(period.Has(row.Id) ? period[row.Id] : 0))
            share := (row.Id = "Show") ? "-" : (total ? Format("{:.1f}%", row.All * 100 / total) : "0%")
            list.Add("", I18n.T("Usage.F." row.Id), counts[1], counts[2], counts[3], counts[4], share)
        }
        PrefsForm.FitColumns(list)
    }

    static _ClearUsage() {
        if (MsgBox(I18n.T("Usage.ClearConfirm"), App.Name, "YesNo Icon? Default2 Owner" PreferencesWindow.Gui.Hwnd) != "Yes")
            return
        Usage.Clear()
        PrefsPages._RefreshUsage()
    }

    static _ResetLearning() {
        Knowledge.Picks := Map(), Knowledge.QueryPicks := Map(), Knowledge.History := [], Knowledge.Recent := []
        Knowledge.Save()
        MsgBox(I18n.T("Prefs.ResetDone"), App.Name, 64)
    }

    ; "Change Location...": a small dialog with an editable list of typical places (environment variables allowed, so the same
    ; entry works on every PC: %OneDrive%\ALTRun\Data-%COMPUTERNAME% gives each PC its own folder), Browse..., what the choice
    ; means and where it is on this PC. A variable this PC doesn't have can't be accepted (it would become a folder named "%OneDrive%")
    static _ChangeDataFolder() {
        owner := PreferencesWindow.Gui, title := I18n.T("Prefs.DataFolderTitle"), state := {Text: ""}, w := 500
        current := (AppSettings.DataLocation != "") ? AppSettings.DataLocation : PrefsPages.DefaultDataFolderText()
        g := Gui("+Owner" owner.Hwnd " -MinimizeBox", title)
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        g.AddText("xm w" w, I18n.T("Prefs.DataFolderLabel"))
        box := g.AddComboBox("xm y+6 w" (w - 90), PrefsPages.DataFolderPresets())
        box.Text := current
        browseButton := g.AddButton("x+10 yp-1 w80", I18n.T("Prefs.DataFolderBrowse"))
        meaning := g.AddText("xm y+10 w" w " cGray", "")
        here := g.AddText("xm y+4 w" w " r1 0x8100", "")                  ; SS_PATHELLIPSIS: a long path keeps its end
        g.SetFont("s8")
        g.AddText("xm y+10 w" w " cGray", I18n.T("Prefs.DataFolderVars"))
        g.SetFont("s9")
        ok := g.AddButton("x" (14 + w - 170) " y+14 w80 Default", I18n.T("Prefs.OK"))
        g.AddButton("x+10 yp w80", I18n.T("Prefs.Cancel")).OnEvent("Click", (*) => g.Destroy())
        box.OnEvent("Change", (*) => SetTimer(Update, -1))                ; picked from the list: the edit text changes after this event
        browseButton.OnEvent("Click", Browse)
        ok.OnEvent("Click", Accept)
        g.OnEvent("Escape", (*) => g.Destroy())
        g.OnEvent("Close", (*) => g.Destroy())
        Update()
        hwnd := g.Hwnd                                                      ; g.Hwnd throws once the window is destroyed
        owner.Opt("+Disabled")
        Win.ShowOnScreen(g)
        WinWaitClose("ahk_id " hwnd)
        owner.Opt("-Disabled")
        try WinActivate("ahk_id " owner.Hwnd)
        if (state.Text != "")
            PrefsPages._UseDataFolder(state.Text)
        return

        Update() {
            try {                                                           ; the timer can come after the dialog was closed
                if !WinExist("ahk_id " g.Hwnd)
                    return
            } catch
                return
            text := Trim(box.Text)
            if (text = "" || (missing := Path.MissingEnv(text)) != "") {
                meaning.Value := ""
                here.SetFont("cC42B1C")
                here.Value := (text = "") ? "" : I18n.T("Prefs.DataFolderMissing", "%" missing "%")
                ok.Enabled := false
                return
            }
            switch PrefsPages.DataFolderKind(text) {                        ; the keys written out, for I18nUnused
                case "Default":  meaning.Value := I18n.T("Prefs.DataFolderKind.Default")
                case "Computer": meaning.Value := I18n.T("Prefs.DataFolderKind.Computer")
                case "User":     meaning.Value := I18n.T("Prefs.DataFolderKind.User")
                default:         meaning.Value := I18n.T("Prefs.DataFolderKind.Shared")
            }
            here.SetFont("cDefault")
            here.Value := I18n.T("Prefs.DataFolderHere", Path.Full(text))
            ok.Enabled := true
        }
        Browse(*) {
            g.Opt("+OwnDialogs")
            start := Path.MissingEnv(box.Text) = "" && Trim(box.Text) != "" ? Path.Full(box.Text) : AppSettings.DataDir
            folder := DirSelect("*" start, 3, I18n.T("Prefs.DataFolderPrompt"))
            if (folder = "")
                return
            box.Text := RTrim(folder, "\")
            Update()
        }
        Accept(*) {
            text := Trim(box.Text)
            if (text = "" || Path.MissingEnv(text) != "")
                return
            state.Text := text
            g.Destroy()
        }
    }

    ; The places offered in the data folder dialog: only those whose environment variable / folder exists on this PC; the default folder last
    static DataFolderPresets() {
        list := []
        oneDrive := EnvGet("OneDrive"), business := EnvGet("OneDriveCommercial"), profile := EnvGet("USERPROFILE")
        if (oneDrive != "")
            list.Push("%OneDrive%\ALTRun\Data", "%OneDrive%\ALTRun\Data-%COMPUTERNAME%")
        if (business != "" && business != oneDrive)                       ; with only a work or school account, %OneDrive% is that one too
            list.Push("%OneDriveCommercial%\ALTRun\Data")
        if (profile != "" && DirExist(profile "\Dropbox"))                ; Dropbox has no environment variable; this is its usual folder
            list.Push("%USERPROFILE%\Dropbox\ALTRun\Data", "%USERPROFILE%\Dropbox\ALTRun\Data-%COMPUTERNAME%")
        if (profile != "" && A_MyDocuments = profile "\Documents")       ; not when Documents was moved (into OneDrive, by the company...)
            list.Push("%USERPROFILE%\Documents\ALTRun")
        list.Push(PrefsPages.DefaultDataFolderText())
        return list
    }

    ; The default data folder as it is written in the dialog (portable: relative to the program folder)
    static DefaultDataFolderText() => AppSettings.Portable ? "Data" : "%APPDATA%\ALTRun\Data"

    ; What a data folder means, for the gray line in the dialog: Default / Computer (one per PC) / User (one per Windows user) / Shared
    static DataFolderKind(text) {
        if (Path.Full(text) = AppSettings.DefaultDataDir())
            return "Default"
        if InStr(text, "%COMPUTERNAME%")
            return "Computer"
        if InStr(text, "%USERNAME%")
            return "User"
        return "Shared"
    }

    ; Switch to the data folder text (as written, may have environment variables): copy the current settings and data there (if ALTRun settings
    ; are already there, they can be used directly); text goes into ALTRun.json at the default location ("DataLocation") and ALTRun reloads.
    ; The old folder is left alone, like a backup. The same folder written another way (an environment variable instead of the full path) is only saved
    static _UseDataFolder(text) {
        current := AppSettings.DataDir, folder := Path.Full(text)
        owner := " Owner" PreferencesWindow.Gui.Hwnd
        if (folder = current) {
            try AppSettings.SetDataLocation(text), AppSettings.DataLocation := (folder = AppSettings.DefaultDataDir()) ? "" : text
            return
        }
        if (InStr(folder "\", current "\") = 1 || InStr(current "\", folder "\") = 1)
            return MsgBox(I18n.T("Prefs.DataFolderNested"), App.Name, "Icon!" owner)
        useExisting := false
        if FileExist(folder "\ALTRun.json") {
            answer := MsgBox(I18n.T("Prefs.DataFolderExisting", folder), App.Name, "YesNoCancel Icon?" owner)
            if (answer = "Cancel")
                return
            useExisting := (answer = "Yes")
        } else if (MsgBox(I18n.T("Prefs.DataFolderCopy", folder), App.Name, "OKCancel Icon?" owner) != "OK") {
            return
        }
        if PreferencesWindow.Cancel()                                       ; with unsaved changes, ask whether to discard them first
            return
        try {
            if !useExisting {
                AppSettings.Save(), Knowledge.Save(), Usage.Save(), ClipboardProvider.Save()
                DirCopy(current, folder, true)
            }
            AppSettings.SetDataLocation(text)
        } catch as e {
            return MsgBox(I18n.T("Prefs.DataFolderFailed", folder, e.Message), App.Name, "Icon!")
        }
        App.Reload()
    }

    static _OpenFolder(folder) {
        DirCreate(folder)
        ActionCatalog.OpenFolder(folder)                                    ; the file manager in the settings (e.g. Total Commander)
    }

    ; File types: just the keywords ("doc, pic, video, ...")
    static TypeFilterSummary(lines) {
        keywords := []
        for line in lines
            if IsObject(filter := FileSearchProvider.ParseTypeFilter(line))
                keywords.Push(filter.Keyword)
        return TextTools.JoinList(keywords)
    }

    ; Hidden apps: the app names (Disk Cleanup, NVIDIACorp.NVIDIAControlPanel), not the long paths
    static NameSummary(lines) {
        names := []
        for line in lines {
            SplitPath(line, &name)
            if InStr(name, "!")                                             ; shell:AppsFolder\<family>!<app>
                name := SubStr(name, InStr(name, "!", , -1) + 1)
            names.Push(TextTools.Replace(name, "i)\.lnk$"))
        }
        return TextTools.JoinList(names)
    }

    ; "Rebuild index": rebuild now (in one go), show the result, OK closes it
    static _RebuildApps(button) {
        button.Enabled := false
        count := ApplicationProvider.Rebuild()
        button.Enabled := true
        PrefsPages._RebuildResult(I18n.T("Prefs.RebuildIndex.Done", count), I18n.T("Prefs.RebuildIndex"))
    }

    ; "Rebuild file index": scans in the background in batches, the button shows "Rebuilding...", the result is shown when done
    static _RebuildFiles(button) {
        label := button.Text
        button.Text := I18n.T("Prefs.Rebuilding"), button.Enabled := false
        FileIndex.Rebuild(Done)

        Done(count) {
            try button.Text := label, button.Enabled := true                ; Preferences may have closed already
            options := AppSettings.Feature("FileSearch")
            message := I18n.T("Prefs.RebuildFileIndex.Done", count)
            if (count >= options["MaxEntries"])
                message .= "`n`n" I18n.T("Prefs.RebuildFileIndex.Limit", options["MaxEntries"])
            if (options["UseEverything"] && Everything.IsRunning())
                message .= "`n`n" I18n.T("Prefs.RebuildFileIndex.Everything")
            PrefsPages._RebuildResult(message, label)
        }
    }

    ; The rebuild result: a dialog while Preferences is open (OK closes it); a notification if it has closed
    static _RebuildResult(message, title) {
        if !(owner := PreferencesWindow.OpenHwnd())
            return App.Toast(message)
        if PreferencesWindow._dirty                                         ; the rebuild uses the saved settings
            message .= "`n`n" I18n.T("Prefs.RebuildUnsaved")
        MsgBox(message, title, "Iconi Owner" owner)
    }
}
