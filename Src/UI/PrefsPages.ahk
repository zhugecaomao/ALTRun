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
    static BuildGeneral() {
        PrefsForm.BeginPage("Prefs.Page.General", 120, true)
        PrefsForm.Section("Prefs.Section.Opening")
        PrefsForm.Pair(["General.Hotkey", "Prefs.Hotkey", "K", "hotkey"], ["General.SecondaryHotkey", "Prefs.SecondaryHotkey", "K", "hotkey"])
        sides := PrefsForm.Check("General.HotkeySides", "Prefs.HotkeySides")    ; how the hotkey boxes record, on every page: takes effect at once
        sides.OnEvent("Click", (ctrl, *) => HotkeyBox.Sides := ctrl.Value = 1)
        PrefsForm.Pair(["General.DoubleTap", "Prefs.DoubleTap", "K", "choice", ["", "Ctrl", "Shift", "LCtrl", "RCtrl", "LShift", "RShift", "LAlt"], [I18n.T("Prefs.DoubleTap.None"), I18n.T("Prefs.DoubleTap.Ctrl"), I18n.T("Prefs.DoubleTap.Shift")
                , I18n.T("Prefs.DoubleTap.LCtrl"), I18n.T("Prefs.DoubleTap.RCtrl"), I18n.T("Prefs.DoubleTap.LShift"), I18n.T("Prefs.DoubleTap.RShift"), I18n.T("Prefs.DoubleTap.LAlt")]]
            , ["General.Language", "Prefs.Language", "K", "choice", PrefsPages._LanguageValues(), PrefsPages._LanguageLabels()])
        PrefsForm.Check("General.DoubleTapNotInGames", "Prefs.DoubleTapNotInGames")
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
        editor := PrefsForm.Field("General.Editor", "Prefs.TextEditor", "L", "file")   ; scripts, ALTRun.json and logs (#908; on the Scripts page before)
        Win.SetCueBanner(editor.Hwnd, I18n.T("Prefs.TextEditor.Empty"))        ; empty = Windows' program for the type, else Notepad (ActionCatalog.EditText)
    }

    ; Search window behavior (the Window group of the settings)
    static BuildWindow() {
        PrefsForm.BeginPage("Prefs.Page.Window", 16)                         ; arranged in sections, each section's content indented a little
        PrefsForm.Section("Prefs.Group.Window")
        PrefsForm.Check("Window.HideOnDeactivate", "Prefs.HideOnDeactivate")
        PrefsForm.Check("Window.SingleClick", "Prefs.SingleClick")
        keepLast := PrefsForm.Check("Window.KeepLastQuery", "Prefs.KeepLastQuery")
        keepFor := PrefsForm.InlineField("Window.KeepLastQueryMinutes", "Prefs.KeepLastQueryMinutes", 120, "number", true)   ; the number boxes: 120 (maintainer 12-16)
        keepFor.Enabled := keepLast.Value                                   ; only matters while the last search is kept
        keepLast.OnEvent("Click", (*) => keepFor.Enabled := keepLast.Value)
        PrefsForm.Check("Window.MenuIcon", "Prefs.MenuIcon")
        PrefsForm.Check("Window.StatusBar", "Prefs.StatusBar")                ; the usage tips are in the status bar (in the empty search box when the status bar is off): kept together
        PrefsForm.Check("Window.ShowTips", "Prefs.ShowTips")
        PrefsForm.Section("Prefs.Section.EmptyBox")
        placeholder := PrefsForm.InlineField("Window.Placeholder", "Prefs.Placeholder", "M")
        Win.SetCueBanner(placeholder.Hwnd, I18n.T("Search.Placeholder"))  ; empty shows the default text in gray
        ; what the empty search box lists (#514, #670): [x] pinned items [Edit...] / [x] frequently used items / Number of frequent items to show [N] /
        ; [x] recently used items [Clear...] / Number of recent items to show [N]; the number boxes start at the left edge of the input boxes above,
        ; the buttons end at the right edge of the content (as Clear... of the calculator history)
        x := PrefsForm.InputX(), buttonX := PrefsForm.ContentX + PrefsForm.ContentW - PrefsForm.WidthS
        pinned := PrefsForm.Check("Window.ShowPinned", "Prefs.ShowPinned", x)
        editButton := PrefsPages.RowButton(pinned, buttonX, "Prefs.EditList", (*) => PrefsPages.EditPinned())
        pinned.GetPos(, &pinnedY), editButton.GetPos(, , , &buttonH)
        PrefsForm._y := Max(PrefsForm._y, pinnedY + buttonH + 4)            ; Edit... is taller than its check box
        frequent := PrefsPages._CountedCheck(x, "Window.ShowFrequent", "Prefs.ShowFrequent", "Window.FrequentCount", "Prefs.FrequentCount"
            , "Prefs.ClearFrequent", (*) => PrefsPages.ClearFrequent())
        recent := PrefsPages._CountedCheck(x, "Window.ShowRecent", "Prefs.ShowRecent", "Window.RecentCount", "Prefs.RecentCount"
            , "Prefs.ClearRecent", (*) => PrefsPages.ClearRecent())
        PrefsForm.AlignLeft(keepFor, placeholder, frequent.Count, recent.Count)   ; the input boxes on this page share one left edge
        frequent.Button.Move(buttonX), recent.Button.Move(buttonX)          ; Edit... / Clear... / Clear... in the same column
        for check in [pinned, frequent.Check, recent.Check]
            check.Move(, , buttonX - 8 - x)                                 ; the check boxes end before their buttons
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
            button := PrefsPages.RowButton(check, x, buttonKey, fn), PrefsForm.Below(6, check, button)
        else
            PrefsForm.Below(6, check)
        count := PrefsForm.InlineField(countPath, countKey, 120, "number", true)
        fallback := PreferencesWindow.GetPath(AppSettings.Defaults(), countPath)
        update := (*) => (count.Enabled := check.Value = 1)
        update()
        check.OnEvent("Click", (*) => ((check.Value && !(IsInteger(count.Value) && count.Value > 0))
            ? (count.Value := fallback) : 0, update()))                     ; checked with no number: the default
        return {Check: check, Count: count, Button: button}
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

    ; Keyboard: input method switching (Caps Lock, English when shown) and the keys in the search box.
    ; A two-column form like the General page: labels right-aligned on the left, every control starting on one line
    static BuildKeyboard() {
        PrefsForm.BeginPage("Prefs.Page.Keyboard", 150, true)                ; in sections: labels, check boxes and descriptions at one left edge (as on Clipboard), dependent rows one step in
        PrefsForm.Section("Prefs.Group.InputMethod")
        capsLabels := [I18n.T("Prefs.CapsLock.Off"), I18n.T("Prefs.CapsLock.Layout"), I18n.T("Prefs.CapsLock.Mode")]
        capsLock := PrefsForm.Choice("Keyboard.CapsLock", "Prefs.CapsLock", ["", "Layout", "Mode"], capsLabels)            ; Caps Lock switches the input method (CapsLockSwitch)
        PrefsForm.Sub(1)                                                    ; only while Caps Lock switches the input method: one step in from the row they depend on
        notice := PrefsForm.Check("Keyboard.CapsLockNotify", "Prefs.CapsLockNotify")            ; hint when Caps Lock turns on / off
        elevated := PrefsForm.Check("Keyboard.CapsLockElevated", "Prefs.CapsLockElevated")   ; also in administrator windows (AdminHelper)
        PrefsForm.Sub(0)
        PreferencesWindow._ShieldAfter(elevated)                            ; turning it on / off asks for UAC
        update := (*) => (notice.Enabled := elevated.Enabled := capsLock.Value > 1)   ; only grayed out: moving rows while the page is shown leaves their old text behind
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
        PrefsForm.Check("Keyboard.SwitchToRunning", "Prefs.SwitchToRunning")   ; Enter on a program already running (the Search Window page is full)
        tabLabels := [I18n.T("Prefs.TabKey.Complete"), I18n.T("Prefs.TabKey.Next")]
        tab := PrefsForm.Choice("Keyboard.TabKey", "Prefs.TabKey", ["Complete", "Next"], tabLabels)
        PrefsForm.Field("Keyboard.HistorySize", "Prefs.HistorySize", 120, "number")   ; the two: 120 (maintainer 12-16)            ; Ctrl+↑ / ↓ recall earlier searches
        PrefsForm.Field("Features.SearchHistory.Keyword", "Prefs.SearchHistoryKeyword", 120)   ; "hs words" searches them (#840); on / off on the Features page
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
            , ["Prefs.OpenThemes", (*) => PrefsPages.OpenFolder(ThemeManager.UserDir)])
        PrefsForm.Section("Prefs.Section.Size")
        ; two boxes alike, as the hotkeys on the General page (shortened alike when the right one wouldn't fit), and Density below as wide
        ; as the left one: one column
        size := PrefsForm.Pair(["Appearance.Width", "Prefs.Width", "K", "number"]
            , ["Appearance.VisibleRows", "Prefs.VisibleRows", "K", "choice", [1, 2, 3, 4, 5, 6, 7, 8, 9], ["1", "2", "3", "4", "5", "6", "7", "8", "9"]])   ; a list: nothing out of range to type
        size.First.GetPos(, , &boxW)
        PrefsForm.Choice("Appearance.Density", "Prefs.Density", ThemeManager.Densities            ; any theme can be scaled (ThemeManager.Scaled)
            , [I18n.T("Prefs.Density.Comfortable"), I18n.T("Prefs.Density.Normal"), I18n.T("Prefs.Density.Compact")], boxW)
        PrefsForm.Check("Appearance.Fade", "Prefs.Fade")
        PrefsForm.Section("Prefs.WindowPosition")
        PrefsForm.Choice("Appearance.ShowOn", "Prefs.ShowOn", ["Mouse", "Primary", "Active"]
            , [I18n.T("Prefs.ShowOn.Mouse"), I18n.T("Prefs.ShowOn.Primary"), I18n.T("Prefs.ShowOn.Active")])
        remember := PrefsForm.Check("Appearance.RememberPosition", "Prefs.RememberPosition")
        ; the saved position is only used while it is remembered: the button belongs to that check box (below it, at its text),
        ; and can be clicked only when there is a saved position to reset
        reset := PrefsForm.Button("Prefs.ResetPosition", (button, *) => PrefsPages._ResetPosition(button), , PrefsForm.LabelX() + PrefsForm.CheckIndent)
        update := (*) => reset.Enabled := remember.Value && !PrefsPages.DefaultPosition(PreferencesWindow.Working["Appearance"]["Position"])
        update()
        remember.OnEvent("Click", update)
        PrefsPages._appearance := {Remember: remember, Reset: reset, Update: update}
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
        PrefsForm.BeginPage("Prefs.Page.Features", 130, true), page := PrefsForm._current   ; in sections: no group labels; 130: room for "Browser bookmarks"
        PrefsForm.Section("Prefs.EnabledFeatures")
        checks := Map(), update := ""                                       ; feature -> its check box; update: below, grays out the options of features turned off
        features := ["Applications", "CustomCommands", "Snippets", "Clipboard", "Calculator", "WebSearch", "Bookmarks", "BrowserHistory", "SearchHistory", "Windows", "Menu", "FileSearch", "Scripts", "Terminal", "System", "Help"]
        columns := 3                                                        ; three columns across the page (maintainer 12-18: the page was full with two)
        x0 := PrefsForm.LabelX(), columnW := (PrefsForm.ContentX + PrefsForm.ContentW - x0) // columns
        startY := PrefsForm._y, right := PrefsForm.ContentX + PrefsForm.ContentW
        rowH := 20                                                          ; row spacing: at least 4 more than a check box (Chinese and Japanese check boxes are taller)
        for index, feature in features {
            column := Mod(index - 1, columns), row := (index - 1) // columns
            PrefsForm._y := startY + row * rowH
            check := PrefsForm.Check("Features." feature ".Enabled", "Prefs.Feature." feature, x0 + column * columnW, , "", (column = columns - 1) ? right - x0 - column * columnW : columnW)
            PrefsForm.LinkCheck("Features." feature ".Enabled", check, () => update.Call())   ; a feature's own page may have the same check box at its top (FeatureToggle)
            checks[feature] := check
            if (index = 1) {
                check.GetPos(, , , &checkH)
                rowH := Max(rowH, checkH + 4)
                ; the last column (and the keyword boxes below, in line with it) starts after "Show in normal search" in the control
                ; column and the "Keyword" label before the box, measured in this check box's font: on Windows it wrapped at half the page
                need := Ceil(Win.TextExtent(check.Hwnd, I18n.T("Prefs.ShowInNormal")) * 96 / A_ScreenDPI) + PrefsForm.CheckIndent + 6
                keywordW := Ceil(Win.TextExtent(check.Hwnd, I18n.T("Prefs.FeatureKeyword")) * 96 / A_ScreenDPI)
                columnW := Max(columnW, Ceil((PrefsForm.InputX() + need + 8 + keywordW + 8 - x0) / (columns - 1)))
                check.Move(, , columnW)
            }
        }
        ; then, in the same columns, the action panel's extras (not search features): Large Type, the Windows context menu,
        ; and Windows Settings pages (part of the system commands)
        extras := [["Features.LargeType.Enabled", "Prefs.Feature.LargeType"], ["Features.ContextMenu.Enabled", "Prefs.Feature.ContextMenu"]
                 , ["Features.System.SettingsPages", "Prefs.SettingsPages"]]
        for extra in extras {
            index := features.Length + A_Index
            column := Mod(index - 1, columns)
            PrefsForm._y := startY + ((index - 1) // columns) * rowH
            PrefsForm.Check(extra[1], extra[2], x0 + column * columnW, , "", (column = columns - 1) ? right - x0 - column * columnW : columnW)
        }
        PrefsForm._y := startY + Ceil((features.Length + extras.Length) / columns) * rowH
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
        ; or a program path with arguments: up to "..." at the right edge, which picks the program (as File manager on the General page)
        terminal.Second.GetPos(&shellX, &shellY)
        browseX := PrefsForm.ContentX + PrefsForm.ContentW - 30
        terminal.Second.Move(, , browseX - 4 - shellX)
        browse := PrefsForm.Add("Button", "x" browseX " y" (shellY - 1) " w30", I18n.T("Prefs.Browse"))
        browse.OnEvent("Click", (*) => PrefsPages.BrowseShell(terminal.Second))
        added(() => checks["Terminal"].Value)
        ; bookmarks and windows: also in normal search + a keyword that searches only them; browser history (private) and menu search:
        ; only with their keyword
        for row in [["Bookmarks", "Prefs.Feature.Bookmarks"], ["Windows", "Prefs.Feature.Windows"], ["BrowserHistory", "Prefs.Feature.BrowserHistory"], ["Menu", "Prefs.Feature.Menu"]] {
            rowY := PrefsForm._y
            sideX := x0 + (columns - 1) * columnW                           ; the keyword box: in line with the last column of the features above (maintainer 12-18)
            beforeX := sideX - 8 - keywordW - 8                             ; what is left of the "Keyword" label
            if (row[1] = "BrowserHistory" || row[1] = "Menu") {
                PrefsForm.Label(row[2])
                PrefsForm._y += 3
                left := PrefsForm.Add("Text", "x" PrefsForm.InputX() " w" (beforeX - PrefsForm.InputX()), I18n.T("Prefs.KeywordOnly"))
                PrefsForm._y -= 3
            } else {                                                        ; a table row: the feature's name, then its check box and keyword
                PrefsForm.Label(row[2], 1)
                left := PrefsForm.Check("Features." row[1] ".InDefaultResults", "Prefs.ShowInNormal", PrefsForm.InputX(), , , beforeX - PrefsForm.InputX())
            }
            boxW := PrefsForm.InputX() + PrefsForm.InputW() - PrefsForm.WidthS - 8 - sideX   ; up to the right edge of Hidden commands' box (maintainer 12-18)
            field := PrefsForm.SideField(rowY, sideX, "Features." row[1] ".Keyword", "Prefs.FeatureKeyword", boxW, &labelX)
            left.GetPos(&leftX), left.Move(, , labelX - 8 - leftX)          ; up to the label, as measured
            field.GetPos(, &fieldY, , &fieldH)
            PrefsForm._y := Max(rowY + 25, fieldY + fieldH + 8)             ; keyword boxes on two rows at least 5 apart (Chinese / Japanese input boxes are taller)
            added(((feature) => () => checks[feature].Value)(row[1]))       ; this row's feature (not the loop variable, which moves on)
        }
        PrefsForm._y -= 3
        PrefsForm.Desc("Prefs.FeatureKeyword", PrefsForm.LabelX())        ; below the rows' names, as other descriptions on a page in sections
        from := page.Controls.Length                                        ; the description is for all the rows: never grayed out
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
