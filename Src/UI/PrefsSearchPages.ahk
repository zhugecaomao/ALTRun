;===============================================================================
; PrefsSearchPages.ahk - Preferences pages of the search sources: Applications, File Search, Search Sources, Calculator, Clipboard (AutoHotkey v2)
;-------------------------------------------------------------------------------
; See PrefsPages.ahk for how the pages are split and built.
;===============================================================================

class PrefsSearchPages {
    ; Clear... next to "Remember calculations": asks first, with how many; done at once (like the recently used items)
    static ClearCalcHistory() {
        count := CalculatorProvider.History().Length
        owner := " Owner" PreferencesWindow.Gui.Hwnd
        if !count
            return MsgBox(I18n.T("Prefs.ClearCalcHistory.Nothing"), App.Name, "Iconi" owner)
        if (MsgBox(I18n.T("Prefs.ClearCalcHistory.Confirm", count), App.Name, "YesNo Icon? Default2" owner) = "Yes")
            CalculatorProvider.ClearHistory()
    }

    ; File types from the Edit... window, one per line; a line with several separated by commas (as the box used to take them) is split too
    static FileTypes(lines) => TextTools.SplitList(TextTools.JoinList(lines))

    static BuildApplications() {
        PrefsForm.BeginPage("Prefs.Page.Applications", 130, true)          ; in sections: labels, check boxes and descriptions at one left edge
        PrefsForm.Section("Prefs.Section.AppIndex")
        PrefsForm.LinesButton("Features.Applications.Folders", "Prefs.AppFolders")
        PrefsForm.LinesButton("Features.Applications.FileTypes", "Prefs.AppFileTypes", {Parse: PrefsSearchPages.FileTypes})
        PrefsForm.TextButton("Features.Applications.Exclude", "Prefs.AppExclude")
        depth := PrefsForm.FieldButton("Features.Applications.Depth", "Prefs.AppDepth", "Prefs.RebuildIndex", (button, *) => PrefsSearchPages._RebuildApps(button), 120, &rebuild)   ; no refresh interval: the folders are watched and updated on changes
        PrefsForm.ButtonToEdge(rebuild, PrefsForm.PairSecondX(120, "Prefs.RefreshMinutes", depth.Hwnd))   ; as on Search Sources (maintainer 12-16)
        PrefsForm.Section("Prefs.Section.AppResults")
        PrefsForm.LinesButton("Features.Applications.Hidden", "Prefs.AppHidden", {Summary: (lines) => PrefsSearchPages.NameSummary(lines)})
        PrefsForm.Check("Features.Applications.StoreApps", "Prefs.StoreApps")
        PrefsForm.Check("Features.Applications.MatchPinyin", "Prefs.MatchPinyin")
    }

    ; On two tabs, as it is too much for one page: how a file search starts / what it shows, and folders (browsing, Type to Search)
    static BuildFileSearch() {
        PrefsForm.BeginPage("Prefs.Page.FileSearch", 130, true), page := PrefsForm._current   ; in sections: labels, check boxes and descriptions at one left edge
        grayOut := keywords := update := recentSources := ""
        toggle := PrefsForm.FeatureToggle("FileSearch", "Prefs.Toggle.FileSearch", () => grayOut.Call())   ; the Features page's File search: also after a click there
        after := page.Controls.Length, PrefsForm._y += 2
        ; short boxes 120 (Decisions 12-16, as the Calculator's beam values): keywords, numbers, both columns; the Match drop-down 195,
        ; its longest option in any language ("Start of name or word (default)" needs 193 on Windows)
        boxW := 120, rightW := 120
        Start() {
            PrefsForm.Section("Prefs.Section.FileStart")
            PrefsForm.Check("Features.FileSearch.SpacePrefix", "Prefs.SpacePrefix")
            PrefsForm.Check("Features.FileSearch.QuotePrefix", "Prefs.QuotePrefix")
            PrefsForm.Section("Prefs.Section.FileKeywords")
            keywords := PrefsForm.Pair(["Features.FileSearch.Keywords", "Prefs.FileKeywords", boxW, "csv"], ["Features.FileSearch.FolderKeywords", "Prefs.FolderKeywords", rightW, "csv"])
            PrefsForm.Csv("Features.FileSearch.RecentKeywords", "Prefs.RecentKeywords", boxW)
            ; what "recent" lists, each source on its own (maintainer 12-18): two check boxes side by side, one step in. The file manager
            ; only when General → File manager is Total Commander (FolderHistory), checked again when the page is shown
            PrefsForm.Sub(1)
            sourceX := PrefsForm.LabelX(), sourceW := (PrefsForm.ContentX + PrefsForm.ContentW - sourceX) // 2, rowY := PrefsForm._y
            PrefsForm.Check("Features.FileSearch.RecentWindows", "Prefs.RecentWindows", sourceX, , , sourceW - 8)
            PrefsForm._y := rowY
            recentManager := PrefsForm.Check("Features.FileSearch.RecentFileManager", "Prefs.RecentFileManager", sourceX + sourceW, , , sourceW)
            PrefsForm.Sub(0)
            recentSources := () => (recentManager.Enabled := FolderHistory.IsTotalCmdSetting(PreferencesWindow.BoundValue("General.FileManager")))
            PrefsForm.LinesButton("Features.FileSearch.TypeFilters", "Prefs.TypeFilters", {Summary: (lines) => PrefsSearchPages.TypeFilterSummary(lines)
                , Check: (lines) => PrefsSearchPages.TypeFilterProblems(lines, PrefsSearchPages._FileKeywordsNow())})
        }
        Results() {
            PrefsForm.Section("Prefs.Section.FileResults")
            PrefsForm.Field("Features.FileSearch.MaxResults", "Prefs.FileMaxResults", boxW, "number")
            inNormal := PrefsForm.Check("Features.FileSearch.InDefaultResults", "Prefs.FileInDefault")
            ; only used with files in normal results: one step in (Decisions 12-01); how they match, then from how many letters and how many
            ; (that row aligned with the keyword boxes of the other tab, so nothing jumps from one to the other)
            PrefsForm.Sub(1)
            match := PrefsForm.Choice("Features.FileSearch.DefaultResultsMatch", "Prefs.FileDefaultMatch", ["Start", "Contains"]
                , [I18n.T("Prefs.FileDefaultMatch.Start"), I18n.T("Prefs.FileDefaultMatch.Contains")], 195)
            counts := PrefsForm.Pair(["Features.FileSearch.MinQueryLength", "Prefs.FileMinLength", boxW, "number"], ["Features.FileSearch.DefaultResultsLimit", "Prefs.FileDefaultLimit", rightW, "number"])
            PrefsForm.Sub(0)
            PrefsForm.AlignPairRows(keywords, counts)                       ; the right column lined up ("Files in normal results" is one step in and longer)
            update := (*) => (match.Enabled := counts.First.Enabled := counts.Second.Enabled := inNormal.Value = 1)
            update()
            inNormal.OnEvent("Click", update)
            ; Two related features, each with its own description (maintainer 12-04): browsing folders (no switch of its own: it comes with
            ; file search), the section's description with the link to the Wiki section (Type to Search and its limits are there too); then
            ; Type to Search (TypeToSearch, an extension that needs file search), its switch with what it does below it
            PrefsForm.Section("Prefs.Section.Browse")
            browseHelp := HelpProvider.WikiPage("File-Search") (SubStr(I18n.Lang, 1, 2) = "zh" ? "#浏览文件夹" : "#browsing-folders")
            PrefsForm.LinkDesc(I18n.T("Prefs.BrowseFolders", browseHelp), PrefsForm.ContentX)
            PrefsForm.Check("Extensions.TypeToSearch.Enabled", "Prefs.Toggle.TypeToSearch")
        }
        tab := PrefsForm.Tabs(["Prefs.File.Tab.Start", Start], ["Prefs.File.Tab.Results", Results])
        grayOut := PrefsForm.EnableWith(toggle, page.Controls, after + 1, [tab], () => (update(), recentSources()))   ; with file search off nothing below applies; the tabs can still be looked at
        page.OnShow := () => (toggle.Value ? recentSources() : 0)          ; the file manager may have changed on the General page
    }
    static ResultsTab := 2                                                  ; Type to Search is there: its panel's menu opens this tab

    ; Search sources: Everything (searches the whole disk while it runs) and the built-in file index when Everything isn't running
    static BuildFileIndex() {
        PrefsForm.BeginPage("Prefs.Page.FileIndex", 130, true)
        PrefsForm.Section("Prefs.Section.Everything")
        pinyinHelp := HelpProvider.WikiPage("File-Search") (SubStr(I18n.Lang, 1, 2) = "zh" ? "#常见问题" : "#troubleshooting")
        PrefsForm.LinkDesc(I18n.T("Prefs.EverythingPinyin", pinyinHelp), PrefsForm.ContentX)                    ; the section's description: how to make Everything support pinyin (to compare with the pinyin note in the built-in index section)
        PrefsForm.Check("Features.FileSearch.UseEverything", "Prefs.UseEverything", , I18n.T(Everything.IsRunning() ? "Prefs.Running" : "Prefs.NotRunning"))            ; whether it is running now
        PrefsForm.Check("Features.FileSearch.EverythingMatchPath", "Prefs.EverythingMatchPath", , I18n.T("Prefs.EverythingMatchPath.Desc"))   ; #909
        PrefsForm.TextButton("Features.FileSearch.EverythingFilter", "Prefs.EverythingFilter")
        location := PrefsForm.Field("Features.FileSearch.EverythingPath", "Prefs.EverythingPath", "L", "folder")
        found := FileSearchProvider.FindEverythingExe("")                  ; shown while the box is empty: what is used without a path (#909)
        Win.SetCueBanner(location.Hwnd, (found.Path != "") ? I18n.T("Prefs.EverythingPath.Found", found.Path) : I18n.T("Prefs.EverythingPath.None"))
        PrefsForm.Section("Prefs.Section.BuiltinIndex")
        PrefsForm.LinesButton("Features.FileSearch.ScopeFolders", "Prefs.ScopeFolders")
        PrefsForm.FieldButton("Features.FileSearch.ScopeDepth", "Prefs.ScopeDepth", "Prefs.RebuildFileIndex", (button, *) => PrefsSearchPages._RebuildFiles(button), 120, &rebuild)
        PrefsForm.TextButton("Features.FileSearch.ScopeExclude", "Prefs.ScopeExclude")
        counts := PrefsForm.Pair(["Features.FileSearch.MaxEntries", "Prefs.MaxEntries", 120, "number"], ["Features.FileSearch.RefreshMinutes", "Prefs.RefreshMinutes", 120, "number"])   ; with Depth above: 120 (Decisions 12-16)
        counts.Second.GetPos(&refreshX, , &refreshW)
        PrefsForm.ButtonToEdge(rebuild, refreshX)                           ; Rebuild File Index from the Refresh box to the right edge (maintainer 12-16)
    }

    ; Clipboard, in sections: Clipboard history (on / off, how to open it, how much) / Saving (images too: only recorded while the history is saved) /
    ; Recording; settings that don't apply are grayed out.
    ; With clipboard history off (the check box at the top, the same one as on the Features page) none of them applies, the hotkey isn't
    ; even registered (#751): all are grayed out. "Clear History Now" stays: what was saved is still on the disk.
    ; The hotkey box and the number boxes below it share one width, 120 as the right-hand boxes (Decisions 12-16), and the boxes of the
    ; right-hand column line up
    static BuildClipboard() {
        PrefsForm.BeginPage("Prefs.Page.Clipboard", 130, true), page := PrefsForm._current   ; 130: room for "Keep images" two steps in (a dependent row of a dependent row)
        boxW := 120, rightW := 120                                          ; the hotkey and number boxes; the right-hand boxes (Keyword, Max length)
        PrefsForm.Section("Prefs.Section.ClipHistory")
        PrefsForm.FeatureToggle("Clipboard", "Prefs.Toggle.Clipboard", () => PrefsSearchPages.ShowClipboardOn())
        before := page.Controls.Length                                      ; the check box stays enabled
        opening := PrefsForm.Pair(["Features.Clipboard.Hotkey", "Prefs.ClipHotkey", boxW, "hotkey"], ["Features.Clipboard.Keyword", "Prefs.ClipKeyword", rightW])
        sizes := PrefsForm.Pair(["Features.Clipboard.MaxItems", "Prefs.ClipMaxItems", boxW, "number"], ["Features.Clipboard.MaxItemLength", "Prefs.ClipMaxLength", rightW, "number"])
        PrefsForm.AlignPairRows(opening, sizes)                              ; "Max length" is wider than "Keyword"
        PrefsForm.Unit(sizes.Second, "Prefs.ClipMaxLength.Unit")
        PrefsForm.Check("Features.Clipboard.ShowSnippets", "Prefs.ClipSnippets")   ; snippets after the entries (#889)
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
        PrefsForm.LinesButton("Features.Clipboard.IgnoreApps", "Prefs.ClipIgnoreApps", {Pick: "exe"})
        keep := Map()
        Loop before
            keep[page.Controls[A_Index].Hwnd] := true
        clearFrom := page.Controls.Length
        clear := PrefsForm.Button("Prefs.ClipClear", (*) => PrefsSearchPages.ClearClipboard())
        maxImages.GetPos(&imagesX, , &imagesW)
        PrefsForm.AlignButton(clear, imagesX, imagesW)                      ; under the Keep images box (maintainer 12-16)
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
        PrefsSearchPages._clipboardPage := {Grayed: grayed, Update: update}
        PrefsSearchPages.ShowClipboardOn()
    }

    static _clipboardPage := ""

    ; Grays out the Clipboard page when clipboard history is off (see BuildClipboard); returns whether it is on
    static ShowClipboardOn() {
        ui := PrefsSearchPages._clipboardPage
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

    ; Calculator in sections: currency conversion and the amount in Chinese uppercase, the history, structural calculation (beam
    ; main bars / steel area) and its parameters. The check box at the top is the one on the Features page too (FeatureToggle);
    ; with it off the rest is grayed out, except Clear... (the history is still saved)
    static BuildCalculator() {
        base := "Features.Calculator."
        PrefsForm.BeginPage("Prefs.Page.Calculator", 150, true), page := PrefsForm._current
        PrefsForm.Section("Prefs.Section.Calculator")
        grayOut := ""
        toggle := PrefsForm.FeatureToggle("Calculator", "Prefs.Toggle.Calculator", () => grayOut.Call())   ; also after a click on the Features page
        after := page.Controls.Length
        PrefsForm.Field(base "Decimals", "Prefs.CalcDecimals", 120, "number")   ; 120 as the other number boxes on this page
        PrefsForm.Check(base "Currency", "Prefs.Currency")
        PrefsForm.Check(base "RmbUppercase", "Prefs.RmbUppercase")
        ; the calculation history (#583): [x] Remember calculations [Clear...] / Rows below a result [N]; Clear... at the right end of the row
        PrefsForm.Section("Prefs.Section.CalcHistory")
        x := PrefsForm.LabelX(), clearX := PrefsForm.ContentX + PrefsForm.ContentW - PrefsForm.WidthS
        remember := PrefsForm.Add("Checkbox", "x" x " w" (clearX - 8 - x), I18n.T("Prefs.CalcHistory"))
        remember.Value := PreferencesWindow.GetPath(PreferencesWindow.Working, base "History") ? 1 : 0
        PrefsForm.Bind(base "History", () => remember.Value)
        clear := PrefsPages.RowButton(remember, clearX, "Prefs.ClearRecent", (*) => PrefsSearchPages.ClearCalcHistory())
        PrefsForm.Below(6, remember, clear)
        PrefsForm.Sub(1)                                                    ; the number only matters while the box is checked: a dependent row
        count := PrefsForm.Field(base "HistoryCount", "Prefs.CalcHistoryCount", 120, "number")   ; 120 as the beam values below (Decisions 12-16)
        PrefsForm.Sub(0)
        update := ""
        remember.OnEvent("Click", (*) => ((remember.Value && !(IsInteger(count.Value) && count.Value > 0))
            ? (count.Value := AppSettings.Defaults()["Features"]["Calculator"]["HistoryCount"]) : 0, update()))   ; checked with no number: the default
        PrefsForm.Section("Prefs.Section.Structural")
        structural := PrefsForm.Check(base "StructuralCalc", "Prefs.StructuralCalc")
        PrefsForm.Sub(1)                                                    ; the beam values are only used for the structural results
        first := page.Controls.Length + 1
        ; two per row, as the hotkeys on the General page: cover / max spacing, prefix / sizes (the prefix first, as bars are written:
        ; H16); four boxes 120 wide, narrower than a hotkey box (Pair narrows both columns alike when the right one wouldn't fit, and
        ; the second row takes the first row's widths and right column); one description for each row (Pair shows the left one's)
        beamRow := PrefsForm.Pair([base "RebarCover", "Prefs.RebarCover", 120, "number"], [base "MaxBarSpacing", "Prefs.MaxBarSpacing", 120, "number"])
        barRow := PrefsForm.Pair([base "BarPrefix", "Prefs.BarPrefix", 120], [base "BarSizes", "Prefs.BarSizes", 120, "numbers"])
        PrefsForm.AlignPairRows(beamRow, barRow)                            ; in case the second row's right label is the wider one
        PrefsForm.Sub(0)
        beam := []
        Loop page.Controls.Length - first + 1
            beam.Push(page.Controls[first + A_Index - 1])
        update := (*) => (count.Enabled := remember.Value = 1, PrefsForm._EnableAll(beam, structural.Value = 1))
        structural.OnEvent("Click", update)
        grayOut := PrefsForm.EnableWith(toggle, page.Controls, after + 1, [clear], update)
    }

    ; File types: just the keywords ("doc, pic, video, ...")
    static TypeFilterSummary(lines) {
        keywords := []
        for line in lines
            if IsObject(filter := FileSearchProvider.ParseTypeFilter(line))
                keywords.Push(filter.Keyword)
        return TextTools.JoinList(keywords)
    }

    ; File types that won't work, one line each for the warning on OK (lines as the Edit... window gives them, without blank lines):
    ; not "keyword = extensions" (one word before "="), no extensions, a keyword an earlier line has (the first line is used), or a
    ; File / Folder / Recent keyword (taken; those come first, FileSearchProvider.Search)
    static TypeFilterProblems(lines, taken) {
        problems := [], seen := Map()
        short := (line) => (StrLen(line) > 40) ? SubStr(line, 1, 39) "…" : line
        for line in lines {
            if !TextTools.Match(line, "^\s*([^=\s]+)\s*=", &m) {
                problems.Push(I18n.T("Prefs.TypeFilters.NotRule", short(line)))
                continue
            }
            if !IsObject(filter := FileSearchProvider.ParseTypeFilter(line)) {
                problems.Push(I18n.T("Prefs.TypeFilters.NoExtensions", short(line)))
                continue
            }
            if seen.Has(filter.Keyword)
                problems.Push(I18n.T("Prefs.TypeFilters.Twice", short(line), filter.Keyword))
            else {
                seen[filter.Keyword] := true
                for each in taken
                    if (StrLower(Trim(each)) = filter.Keyword) {
                        problems.Push(I18n.T("Prefs.TypeFilters.Taken", short(line), filter.Keyword))
                        break
                    }
            }
        }
        return problems
    }

    ; The File, Folder and Recent keywords as their boxes are now (changes not applied yet included)
    static _FileKeywordsNow() {
        taken := []
        for setting in ["Keywords", "FolderKeywords", "RecentKeywords"] {
            value := PreferencesWindow.BoundValue("Features.FileSearch." setting)
            for each in (value is Array) ? value : TextTools.SplitList(value)
                taken.Push(each)
        }
        return taken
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
        PrefsSearchPages._RebuildResult(I18n.T("Prefs.RebuildIndex.Done", count), I18n.T("Prefs.RebuildIndex"))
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
            PrefsSearchPages._RebuildResult(message, label)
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
