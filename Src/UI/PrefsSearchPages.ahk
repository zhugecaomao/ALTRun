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
        base := "Features.FileSearch.", grayOut := update := recentSources := "", small := 60
        toggle := PrefsForm.FeatureToggle("FileSearch", "Prefs.Toggle.FileSearch", () => grayOut.Call())   ; the Features page's File search: also after a click there
        after := page.Controls.Length, PrefsForm._y += 2
        matches := [I18n.T("Prefs.FileDefaultMatch.Start"), I18n.T("Prefs.FileDefaultMatch.Contains")]
        wide := Max(190, PrefsForm.OptionsWidth(toggle.Hwnd, matches))      ; one setting per row, two box widths, as on the Screenshots page: this one / numbers
        Start() {
            PrefsForm.Section("Prefs.Section.FileStart")
            PrefsForm.Check(base "SpacePrefix", "Prefs.SpacePrefix")
            PrefsForm.Check(base "QuotePrefix", "Prefs.QuotePrefix")
            PrefsForm.Section("Prefs.Section.FileKeywords")
            PrefsForm.Row(base "Keywords", "Prefs.FileKeywords", wide, "csv")
            PrefsForm.Row(base "FolderKeywords", "Prefs.FolderKeywords", wide, "csv")
            PrefsForm.LinesButton(base "TypeFilters", "Prefs.TypeFilters", {Summary: (lines) => PrefsSearchPages.TypeFilterSummary(lines)
                , Check: (lines) => PrefsSearchPages.TypeFilterProblems(lines, PrefsSearchPages._FileKeywordsNow()), DescBelowBox: true})
            ; the keyword, then what it lists: each source on its own (maintainer 12-18). The file manager only when General → File manager
            ; is Total Commander (FolderHistory), checked again when the page is shown
            PrefsForm.Section("Prefs.Section.FileRecent")
            PrefsForm.Row(base "RecentKeywords", "Prefs.RecentKeywords", wide, "csv")
            PrefsForm.Check(base "RecentWindows", "Prefs.RecentWindows")
            recentManager := PrefsForm.Check(base "RecentFileManager", "Prefs.RecentFileManager")
            recentSources := () => (recentManager.Enabled := FolderHistory.IsTotalCmdSetting(PreferencesWindow.BoundValue("General.FileManager")))
        }
        Results() {
            PrefsForm.Section("Prefs.Section.FileResults")
            PrefsForm.Row(base "MaxResults", "Prefs.FileMaxResults", small, "number")
            PrefsForm.Section("Prefs.Section.FileNormal")
            inNormal := PrefsForm.Check(base "InDefaultResults", "Prefs.FileInDefault")
            PrefsForm.Sub(1)                                                ; only used with files in normal results: one step in (Decisions 12-01)
            dependent := PrefsForm.Row(base "DefaultResultsMatch", "Prefs.FileDefaultMatch", wide, "choice", ["Start", "Contains"], matches).All
            dependent.Push(PrefsForm.Row(base "MinQueryLength", "Prefs.FileMinLength", small, "number").All*)
            dependent.Push(PrefsForm.Row(base "DefaultResultsLimit", "Prefs.FileDefaultLimit", small, "number").All*)
            PrefsForm.Sub(0)
            update := (*) => PrefsForm._EnableAll(dependent, inNormal.Value = 1)
            update(), inNormal.OnEvent("Click", update)
            ; browsing folders has no switch of its own (it comes with file search): the section's description says how, with a link to the Wiki
            PrefsForm.Section("Prefs.Section.Browse")
            browseHelp := HelpProvider.WikiPage("File-Search") (SubStr(I18n.Lang, 1, 2) = "zh" ? "#浏览文件夹" : "#browsing-folders")
            PrefsForm.LinkDesc(I18n.T("Prefs.BrowseFolders", browseHelp), PrefsForm.ContentX)
            PrefsForm.Section("Prefs.Section.FileExplorer")                 ; TypeToSearch, an extension that needs file search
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

    ; Clipboard, on two tabs: opening the history, its list, what is recorded / how much is kept, saving it (images too: only recorded while
    ; the history is saved). With clipboard history off (the check box at the top, the same one as on the Features page) none of the settings
    ; applies, the hotkey isn't even registered (#751): all are grayed out. "Clear History Now" stays: what was saved is still on the disk
    static BuildClipboard() {
        PrefsForm.BeginPage("Prefs.Page.Clipboard", 146, true), page := PrefsForm._current
        base := "Features.Clipboard.", boxW := 190, grayOut := update := "", kept := []   ; the short boxes and the button of Keeping and saving, as on Appearance (maintainer 12-28); 120 on the other tabs (12-30)
        toggle := PrefsForm.FeatureToggle("Clipboard", "Prefs.Toggle.Clipboard", () => grayOut.Call())
        after := page.Controls.Length, PrefsForm._y += 2
        since(from) {                                                       ; the controls added after from
            rows := []
            Loop page.Controls.Length - from
                rows.Push(page.Controls[from + A_Index])
            return rows
        }
        check(title, setting, labelKey) {                                   ; one check box, with its title in the column of the labels
            PrefsForm.Label(title, 1)
            return PrefsForm.Checks([base setting, labelKey])[1]
        }
        Opening() {
            PrefsForm.Section("Prefs.Section.ClipOpen")
            PrefsForm.Row(base "Hotkey", "Prefs.ClipHotkey", 120, "hotkey")
            PrefsForm.Row(base "Keyword", "Prefs.ClipKeyword", 120)
            PrefsForm.Section("Prefs.Section.ClipList")
            check("Prefs.Page.Snippets", "ShowSnippets", "Prefs.ClipSnippets")   ; snippets after the entries (#889)
            check("Prefs.ClipThumbs", "FillThumbnails", "Prefs.ClipFillThumbs")   ; also for images already in the history
        }
        Recording() {
            PrefsForm.Section("Prefs.Section.ClipRecording")
            PrefsForm.Row(base "MaxItemLength", "Prefs.ClipMaxLength", 120, "number")
            check("Prefs.ClipTwice", "MergeDoubleCopy", "Prefs.ClipMerge")
            PrefsForm.Section("Prefs.Section.ClipNever")
            PrefsSearchPages.ClipPrograms := PrefsSearchPages._ClipTable(base "IgnoreApps")
        }
        KeepingAndSaving() {
            PrefsForm.Section("Prefs.Section.ClipKeep")
            PrefsForm.Row(base "MaxItems", "Prefs.ClipMaxItems", boxW, "number")
            PrefsForm.Row(base "KeepDays", "Prefs.ClipKeepDays", boxW, "number")
            before := page.Controls.Length
            PrefsForm.AlignButton(PrefsForm.Button("Prefs.ClipClear", (*) => PrefsSearchPages.ClearClipboard()), PrefsForm.InputX(), boxW)
            kept := since(before)                                           ; also with the history off: for one saved before
            PrefsForm.Section("Prefs.Section.ClipSaving")
            persist := check("Prefs.ClipHistory", "Persist", "Prefs.ClipPersist")
            before := page.Controls.Length                                  ; where and images: only while the history is kept after quitting (Prefs.ClipImages.Desc)
            PrefsForm.Row(base "LocalFiles", "Prefs.ClipStorage", "L", "choice", [0, 1, 2]   ; where it is stored (ClipboardProvider.PlaceStorage)
                , [I18n.T("Prefs.ClipStorage.Data"), I18n.T("Prefs.ClipStorage.Files"), I18n.T("Prefs.ClipStorage.All")])
            images := check("Prefs.ClipPictures", "Images", "Prefs.ClipImages"), beforeCount := page.Controls.Length
            PrefsForm.Row(base "MaxImages", "Prefs.ClipMaxImages", boxW, "number")
            saving := since(before), counts := since(beforeCount)
            update := (*) => (PrefsForm._EnableAll(saving, persist.Value = 1), PrefsForm._EnableAll(counts, persist.Value = 1 && images.Value = 1))
            update(), persist.OnEvent("Click", update), images.OnEvent("Click", update)
        }
        tab := PrefsForm.Tabs(["Prefs.Clip.Tab.Open", Opening], ["Prefs.Clip.Tab.Record", Recording], ["Prefs.Clip.Tab.Keep", KeepingAndSaving])
        grayOut := PrefsForm.EnableWith(toggle, page.Controls, after + 1, [tab, kept*], () => update())   ; the tabs can still be looked at while it is off
    }

    static ClipPrograms := ""                                               ; the table, for the tests
    ; The programs nothing is recorded from: the password managers of the default settings, then the user's own
    static _ClipTable(path) {
        rows := []
        for name in ["KeePass", "KeePassXC", "1Password", "Bitwarden"]
            rows.Push([[name ".exe"], {Name: name, About: "Prefs.ClipPassword", Desc: "Prefs.ClipPassword.Desc"}])
        table := CheckTable(rows, {Headers: ["Prefs.DateCol.Programs", "Prefs.Col.Kind"], Rows: 8, Tall: true
            , Added: {Path: path, Off: path "Off", About: "Prefs.QSAdded", Desc: "Prefs.ClipAddedTip", Names: true}})
        table.Buttons("Prefs.ClipIgnoreApps", (info, lines) => PrefsSearchPages.DetectClip(info, lines, table.Covers(info)))
        return table
    }
    ; covers: the name of the row that is for the program already ("" = none)
    static DetectClip(info, lines, covers) => covers ? {Note: I18n.T("Prefs.DateDetect.Covered", covers), Row: covers} : WindowLists.AddName(info, lines)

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
        ; two per row: cover / max spacing, prefix / sizes (the prefix first, as bars are written:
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
