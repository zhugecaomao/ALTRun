;===============================================================================
; PrefsToolPages.ahk - Preferences pages of the tools and the program: Quick Switch, Dialog Panel, Date Stamp, Folder Sync, Usage, Advanced (AutoHotkey v2)
;-------------------------------------------------------------------------------
; With the data folder dialog (Advanced → Change Location...).
; See PrefsPages.ahk for how the pages are split and built.
;===============================================================================

class PrefsToolPages {
    ; Quick switch for dialogs (Listary's Quick Switch), in sections; with it off (the check box at the top) the rest is grayed out
    static BuildQuickSwitch() {
        base := "Extensions.QuickSwitch.", programs := (lines) => WindowLists.Names(lines)
        PrefsForm.BeginPage("Prefs.Page.QuickSwitch", 140, true), page := PrefsForm._current
        PrefsForm.Section("Prefs.QuickSwitch")
        PrefsForm.Label("Prefs.QSOn", 1), toggle := PrefsForm.Checks([base "Enabled", "Prefs.Toggle.QuickSwitch"])[1], InfoTip.Describe(toggle.Hwnd, I18n.T("Prefs.QuickSwitch"))
        after := page.Controls.Length
        PrefsForm.Row(base "Hotkey", "Prefs.QSHotkey", "K", "hotkey")             ; one hotkey for TC / Opus / Explorer: the one used last

        PrefsForm.Section("Prefs.Section.QSDialogs")
        PrefsToolPages._DialogTable(base)
        PrefsForm.LinesButton(base "ExcludeWindows", "Prefs.QSExclude", {Pick: "wintitle", Summary: programs, Tip: true, Detect: (info, lines) => WindowLists.AddProgram(info, lines)})

        PrefsForm.Section("Prefs.Section.QSAuto")
        PrefsForm.Label("Prefs.QSAutoJump", 1), PrefsForm.Checks([base "AutoSwitch", "Prefs.QSAuto"], [base "AutoSwitchOnOpen", "Prefs.QSAutoOpen"])   ; the second: once per dialog, when it opens
        PrefsForm.LinesButton(base "AutoSwitchExclude", "Prefs.QSAutoExclude", {Pick: "wintitle", Summary: programs, DescBelowBox: true, Detect: (info, lines) => WindowLists.AddProgram(info, lines)})
        PrefsForm.EnableWith(toggle, page.Controls, after + 1)
    }

    static Dialogs := ""                                                    ; the table, for the tests
    ; The dialogs Quick Switch works in, one row each, then the user's own; "Detect..." and "Advanced..." below add to those
    static _DialogTable(base) {
        rows := []
        for each in [["StandardDialogs", "Prefs.QSStandard"], ["BrowseDialogs", "Prefs.QSBrowse"], ["WpsDialogs", "Prefs.QSWps"], ["GimpDialogs", "Prefs.QSGimp"]
            , ["PdfxDialogs", "Prefs.QSPdfx"], ["BlenderDialogs", "Prefs.QSBlender"], ["ExtractDialogs", "Prefs.QSExtract"], ["AdminDialogs", "Prefs.QSAdmin"]]
            rows.Push([base each[1], each[2]])
        table := PrefsToolPages.Dialogs := CheckTable(rows, {Headers: ["Prefs.QSCol.Dialogs", "Prefs.QSCol.Covers"], Rows: 9, Shield: base "AdminDialogs"   ; its row asks for UAC (AdminHelper)
            , Added: {Path: base "DialogWindows", Off: base "DialogWindowsOff", About: "Prefs.QSAdded", Desc: "Prefs.QSAdded.Desc"}})
        width := PrefsForm.WidthD, left := PrefsForm.LabelX()
        detect := PrefsForm.Add("Button", "x" left " w" width " h" PrefsForm.ButtonH, "  " I18n.T("WindowPicker.Detect"))
        WindowPicker.AddTo(detect, Detected, I18n.T("WindowPicker.Detect.Tip"))
        PrefsForm.Add("Button", "x" (left + width + 8) " w" width " h" PrefsForm.ButtonH, I18n.T("Prefs.AdvancedList")).OnEvent("Click", Advanced)
        top := PrefsForm._y, note := PrefsForm.Desc("Prefs.QSOtherDialogs", left + 2 * width + 20)
        note.GetPos(, , , &noteH), note.Move(, top + (PrefsForm.ButtonH - noteH) // 2)
        PrefsForm._y := top, PrefsForm.Below(8, detect)
        return table

        Detected(info) {
            result := PrefsToolPages.DetectDialog(info, table.Lines())
            if result.HasOwnProp("Row")
                table.Select(result.Row)
            if result.HasOwnProp("Note")
                return MsgBox(result.Note, I18n.T("Prefs.QSOtherDialogs"), "Iconi Owner" PreferencesWindow.Gui.Hwnd)
            table.Add(result.Line)
        }
        Advanced(*) {
            state := {Lines: table.Lines()}, before := state.Lines
            PrefsForm.EditLines("Prefs.QSOtherDialogs", state, {Value: ""}, (lines) => "", , , "wintitle")
            if (state.Lines != before)
                table.Edited(state.Lines)
        }
    }

    ; "Detect..." of "Other dialogs". Not added: a dialog one of the rows is for ({Row}: its name), one listed already, a window Quick Switch wouldn't
    ; take for an Open / Save dialog anyway
    static DetectDialog(info, lines) {
        if (key := FileDialogs.CheckBoxFor(info))
            return {Note: I18n.T("Prefs.QSDetect.Covered", I18n.T(key)), Row: I18n.T(key)}
        if (note := WindowLists.Listed(info, lines))
            return {Note: note}
        if !FileDialogs.CanBeAdded(info)
            return {Note: I18n.T("Prefs.QSDetect.NotDialog", info.Exe)}
        return {Line: WindowLists.KindLine(info)}
    }

    ; "Detect..." of the date stamp's lists. boxes: WindowLists.Boxes, windows with a check box aren't added. The kind of window, not only the
    ; program: Total Commander's rename box and its comment window belong to different lists. For file names, not a window without a box the
    ; date stamp can read and write; Arke has its own way (AutoDate.ArkeRenaming)
    static DetectDate(info, lines, boxes, rename) {
        if (key := (rename && info.Class = "ArkeWindow") ? "Prefs.DateArke" : boxes.Covers.Call(info))
            return {Note: I18n.T("Prefs.DateDetect.Covered", I18n.T(key))}
        if (rename && info.SelfDrawn && !WindowLists.Listed(info, lines))
            return {Note: I18n.T("Prefs.DateDetect.SelfDrawn", info.Exe)}
        return WindowLists.AddKind(info, lines)
    }

    ; The dialog panel (part of QuickSwitch): the folder list and search box below open / save dialogs, and the folder menu for the keyboard.
    ; In sections like Quick Switch; no on / off check box at the top: ShowPanel only stops the panel showing by itself, the hotkey still
    ; opens it with all the settings below
    static BuildQuickSwitchPanel() {
        base := "Extensions.QuickSwitch."
        PrefsForm.BeginPage("Prefs.Page.QSPanel", 140, true)
        PrefsForm.Section("Prefs.QSPanelSection")
        PrefsForm.Check(base "ShowPanel", "Prefs.QSPanel")
        PrefsForm.Choice(base "PanelSearch", "Prefs.QSPanelSearch", ["auto", "folders", "all"]
            , [I18n.T("Prefs.QSPanelSearch.Auto"), I18n.T("Prefs.QSPanelSearch.Folders"), I18n.T("Prefs.QSPanelSearch.All")], "K")
        PrefsForm.Field(base "RecentFolders", "Prefs.QSRecent", "S", "number")
        PrefsForm.LinesButton(base "Favorites", "Prefs.QSFavorites")      ; long paths: the box reaches the right edge
        PrefsForm.Check(base "FavoritesNoSubfolders", "Prefs.QSFavoritesFlat")   ; #687
        PrefsForm.Section("Prefs.QSMenuSection")
        PrefsForm.Field(base "MenuHotkey", "Prefs.QSMenu", "K", "hotkey")
    }

    ; Date stamp (AutoDate): hotkeys and target windows for renaming files and for comment boxes, in sections; with it off (the check box
    ; at the top) the rest is grayed out
    ; Screenshots, on three tabs in the order they are used: taking one / copying and saving it / pinned pictures, recordings and long screenshots.
    ; One setting a row, all boxes at one line and the drop-downs alike in width; what each one does comes up beside it (Tip)
    static BuildScreenshot() {
        base := "Features.Screenshot.", key := "Prefs.Shot.", t := (names*) => PrefsToolPages._Texts(key, names), depends := "", grayOut := "", wide := 190, small := 60
        PrefsForm.BeginPage("Prefs.Page.Screenshot", 130, true), page := PrefsForm._current
        toggle := PrefsForm.FeatureToggle("Screenshot", "Prefs.Toggle.Screenshot", () => grayOut.Call()), toggle.Move(PrefsForm.ContentX)
        first := page.Controls.Length, PrefsForm._y += 2
        selects := t("Detect.Window", "Detect.Controls", "Off"), middle := t("Middle.Pin", "Middle.Save", "Middle.Ocr", "Off"), next := t("After.Adjust", "After.Copy"), kinds := t("Record.Mp4", "Record.Gif")
        for options in [selects, middle, next, kinds]
            wide := Max(wide, PrefsForm.OptionsWidth(toggle.Hwnd, options))
        row := (name, size, more*) => PrefsForm.Row(base name, key PrefsToolPages._ShotTitle(name), size, more*)
        check := (names*) => PrefsForm.Checks(PrefsToolPages._ShotChecks(base, key, names)*)
        Capture() {
            gap := PrefsForm.SectionGap, PrefsForm.SectionGap -= 2           ; the fullest tab: the taller lines of Chinese fit too
            PrefsForm.Section("Prefs.Section.ShotStart")
            row("Hotkey", wide, "hotkey"), row("Keyword", wide), row("Delay", small, "number")
            PrefsForm.Section("Prefs.Section.ShotChoose")
            row("Detect", wide, "choice", ["window", "controls", "off"], selects), row("Middle", wide, "choice", ["pin", "save", "ocr", "off"], middle)
            row("AfterChoosing", wide, "choice", ["adjust", "copy"], next), check("Snap", "Magnifier")
            PrefsForm.Section("Prefs.Section.ShotOutline")
            row("OutlineColor", wide, "choice", ["0078D7", "E81123", "16A34A", "FF8C00", "8E44AD", "000000"], t("Blue", "Red", "Green", "Orange", "Purple", "Black"))
            row("OutlineWidth", small, "number"), row("Dim", small, "number")
            PrefsForm.SectionGap := gap
        }
        Save() {
            PrefsForm.Section("Prefs.Section.ShotFile")
            PrefsForm.PlaceRow(base "Folder", key "Where", ScreenshotProvider.Places())
            name := row("FileName", PrefsForm.InputW()).Box, PrefsForm._y -= 8, example := PrefsToolPages._ExampleLine()
            kindBox := row("Format", wide, "choice", ["png", "jpg", "bmp"], ["PNG", "JPG", "BMP"]).Box, quality := row("JpegQuality", small, "number").All
            kind := () => PreferencesWindow.BoundValue(base "Format")
            show := (*) => example.Value := I18n.T(key "Example", TextTools.FileName(name.Value, "Notepad", "800x600", "20270115163005") "." kind())   ; (the parts as in the name's description)
            depends := (*) => PrefsForm._EnableAll(quality, kind() = "jpg")
            name.OnEvent("Change", show), kindBox.OnEvent("Change", (*) => (show(), depends())), show()   ; (one handler: a value returned by the first would skip a second)
            check("AutoSave")
            PrefsForm.Section("Prefs.Section.ShotPicture")
            check("Cursor", "Border", "HidePrivate")
        }
        After() {
            PrefsForm.Section(key "AfterCopy"), check("PasteAfter", "PinAfter")
            PrefsForm.Section(key "AfterSave"), check("CopyFile", "ShowFile")
            PrefsForm.Section("Prefs.Section.ShotBar"), row("BarSeconds", small, "number")
        }
        More() {
            PrefsForm.Section("Prefs.Section.ShotPins")
            row("PinOpacity", small, "number"), PrefsToolPages._PinSwitch(page, check("PinBorder", "PinThrough")[2], base "PinThrough")
            PrefsForm.Section("Prefs.Section.ShotRecord")
            kindBox := row("RecordFormat", wide, "choice", ["mp4", "gif"], kinds).Box, row("RecordFps", small, "number")
            sound := check("RecordCursor", "RecordSound", "RecordHideBar")[2], others := depends
            depends := (*) => (others(), sound.Enabled := PreferencesWindow.BoundValue(base "RecordFormat") = "mp4")   ; a GIF has none
            kindBox.OnEvent("Change", (*) => depends())
            PrefsForm.Section("Prefs.Section.ShotLong")
            row("ScrollMax", small, "number")
        }
        tab := PrefsForm.Tabs(["Prefs.Shot.Tab.Capture", Capture], ["Prefs.Shot.Tab.Save", Save], ["Prefs.Shot.Tab.After", After], ["Prefs.Shot.Tab.More", More])
        grayOut := PrefsForm.EnableWith(toggle, page.Controls, first + 1, [tab], depends)   ; the tabs can still be looked at while it is off
    }

    ; The texts of a setting are named by what it says, not all as in ALTRun.json: "Prefs.Shot.After" for AfterChoosing
    static _ShotTitle(name) {
        static others := Map("AfterChoosing", "After", "OutlineColor", "Color", "OutlineWidth", "Width", "JpegQuality", "Quality", "BarSeconds", "Bar", "RecordFormat", "Record", "RecordFps", "Fps")
        return others.Get(name, name)
    }
    static _ShotChecks(base, key, names) {
        checks := []
        for name in names
            checks.Push([base name, key name])
        return checks
    }

    ; One gray line below a box that shows what it makes: cut off with "..." when it is too long
    static _ExampleLine() {
        PreferencesWindow.Gui.SetFont("s8")
        line := PrefsForm.Add("Text", "x" PrefsForm.InputX() " w" PrefsForm.InputW() " r1 0x4080 " Win.GrayText)   ; SS_ENDELLIPSIS | SS_NOPREFIX
        PreferencesWindow.Gui.SetFont("s9"), PrefsForm.Below(10, line)
        return line
    }

    ; "Clicks go through pins" is also a switch for the pictures pinned now: ticked while one lets clicks through (its own menu can do that,
    ; and then it can't be clicked to undo it), and a change is for all of them, at once. Left alone, the setting stays as it was saved
    static _PinSwitch(page, box, setting) {
        saved := box.Value
        if ScreenshotProvider.PinsLetThrough()
            box.Value := 1
        shown := box.Value
        PrefsForm.Bind(setting, () => (box.Value = shown) ? saved : box.Value)
        page.OnSaved := () => (box.Value != shown) ? ScreenshotProvider.SetPins(box.Value) : 0
    }

    static _Texts(prefix, names) {
        texts := []
        for name in names
            texts.Push(I18n.T(prefix name))
        return texts
    }

    static BuildDateStamp() {
        base := "Extensions.AutoDate.", names := (lines) => WindowLists.Names(lines)
        PrefsForm.BeginPage("Prefs.Page.DateStamp", 140, true), page := PrefsForm._current
        PrefsForm.Section("Prefs.AutoDate")
        toggle := PrefsForm.Check(base "Enabled", "Prefs.Toggle.AutoDate")
        after := page.Controls.Length
        PrefsForm.Field(base "Hotkey", "Prefs.RenameHotkey", "K", "hotkey")            ; one hotkey: the window decides between the two below
        formatBox := PrefsForm.Field(base "DateFormat", "Prefs.DateFormat", "K")  ; as wide as the hotkey box above
        separatorBox := PrefsForm.Choice(base "Separator", "Prefs.DateSeparator", [" - ", "-", "_", " ", ""]   ; a list, not a text box: spaces in a box can't be seen (#830)
            , [I18n.T("Prefs.DateSep.Spaced"), I18n.T("Prefs.DateSep.Dash"), I18n.T("Prefs.DateSep.Underscore"), I18n.T("Prefs.DateSep.Space"), I18n.T("Prefs.DateSep.None")], "K")
        PrefsForm.Section("Prefs.Section.DateRename")
        PrefsForm.Examples["Prefs.RenameWindows"] := () => PrefsToolPages._DateExample(true)
        PrefsForm.Examples["Prefs.AppendWindows"] := () => PrefsToolPages._DateExample(false)
        files := WindowLists.Boxes(base "RenameWindows", ["Prefs.DateExplorer", "ahk_class CabinetWClass", "ahk_class Progman", "ahk_class WorkerW"]
            , ["Prefs.DateDialogs", "ahk_class #32770"], ["Prefs.DateTC", "ahk_class TTOTAL_CMD", "ahk_class TSTDTREEDLG", "ahk_class TCOMBOINPUT"])   ; its main window, dialogs, rename box
        PrefsForm.Check(base "Arke", "Prefs.DateArke")
        rename := PrefsForm.LinesButton(base "RenameWindows", "Prefs.RenameWindows", {Pick: "wintitle", Summary: names, Boxes: files
            , Detect: (info, lines) => PrefsToolPages.DetectDate(info, lines, files, true)})
        PrefsForm.Section("Prefs.Section.DateAppend")
        texts := WindowLists.Boxes(base "AppendWindows", ["Prefs.DateTCComments", "ahk_class TCmtEditForm"], ["Prefs.DateNotepad", "ahk_exe notepad.exe"]
            , ["Prefs.DateNotepad4", "ahk_exe Notepad4.exe"], ["Prefs.DateNotepadPP", "ahk_exe notepad++.exe"], ["Prefs.DateExcel", "ahk_class XLMAIN"])
        append := PrefsForm.LinesButton(base "AppendWindows", "Prefs.AppendWindows", {Pick: "wintitle", Summary: names, Boxes: texts
            , Detect: (info, lines) => PrefsToolPages.DetectDate(info, lines, texts, false)})
        PrefsForm.EnableWith(toggle, page.Controls, after + 1)
        Show(*) {                                                           ; the examples as the two boxes are now
            for key, desc in Map("Prefs.RenameWindows", rename, "Prefs.AppendWindows", append)
                desc.Value := I18n.T(key ".Desc", PrefsForm.Examples[key].Call())
        }
        for desc in [rename, append]
            desc.Opt("+0x80")                                               ; SS_NOPREFIX: a format can have an &
        formatBox.OnEvent("Change", Show), separatorBox.OnEvent("Change", Show)
    }

    ; What the date stamp makes with the format and separator in the boxes: a file's new name, or what is added at the end of a line. Always
    ; the same day: one with two digits, so the day and the month can't be mixed up
    static _DateExample(rename) {
        value := (name) => PreferencesWindow.BoundValue("Extensions.AutoDate." name) ""
        dateFormat := (value("DateFormat") != "") ? value("DateFormat") : "dd.MM.yyyy", day := FormatTime("20261016", dateFormat)
        return rename ? AutoDate.AddDateToName("Report.docx", day, dateFormat, value("Separator")) : value("Separator") day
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
            , [{Label: I18n.T("Sync.Duplicate"), Width: 80, Gap: 8, Click: (list, *) => PrefsToolPages._SyncDuplicate(list)}   ; five buttons alike: Add / Edit / Delete / Duplicate / Sync...
             , {Label: I18n.T("Sync.Button.Open"), Width: 80, Gap: 8, Click: (list, *) => PrefsToolPages._SyncOpen(list)}], false)   ; a short list: its buttons use the row, no filter box
        PrefsForm.Note("Sync.PageNote")

        PrefsForm.Section("Prefs.Section.SyncOptions")
        inSearch := PrefsForm.Check("Features.Sync.Enabled", "Sync.Prefs.Enabled")
        PrefsForm.Sub(1)                                                    ; the keyword only matters while the tasks are in the search results (Decisions 12-01)
        keyword := PrefsForm.Field("Features.Sync.Keyword", "Sync.Prefs.Keyword", 120)   ; 120 as the other keyword and number boxes (maintainer 12-16)
        PrefsForm.Sub(0)
        keywordLabel := page.Controls[page.Controls.Length - 1]             ; the label added just before the box
        update := (*) => (keywordLabel.Enabled := keyword.Enabled := inSearch.Value = 1)
        update()
        inSearch.OnEvent("Click", update)
        PrefsToolPages._syncPage := {InSearch: inSearch, Keyword: keyword, Update: update}
        PrefsForm.Check("Features.Sync.AutoPreview", "Sync.Prefs.AutoPreview")
        keepDays := PrefsForm.Field("Features.Sync.KeepLogDays", "Sync.Prefs.KeepLogDays", 120, "number")
        PrefsForm.Info("Sync.Prefs.LogFolder", SyncJobs.LogDir, " r1 " Win.GrayText " 0x8180", , SyncJobs.LogDir)
        PrefsForm._y += 4
        openLogs := PrefsForm.Button("Sync.Prefs.OpenLogFolder", (*) => (DirCreate(SyncJobs.LogDir), Run('explorer.exe "' SyncJobs.LogDir '"')))
        keepDays.GetPos(&daysX, , &daysW)
        PrefsForm.AlignButton(openLogs, daysX, daysW)                       ; lined up with the Keep logs box (maintainer 12-16)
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

    ; "About" at the top (icon, name, version, home page, check for updates), the settings and data file locations and actions below.
    ; Every button on the page in one grid of three columns from the left (Decisions 12-16): Check for Updates one column wide,
    ; Reset's two buttons in the first two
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
        PrefsForm.Add("Text", "x" textX " w" textW " " Win.GrayText, I18n.T("Prefs.Version", App.Version) App.AdminSuffix())
        PrefsForm._y := top + 78
        PrefsForm.Add("Text", "x" textX " w" textW " " Win.GrayText, "© 2013–" SubStr(App.Version, 1, 4) " zhugecaomao   ·   GPL-3.0")            ; the version starts with the release year
        PrefsForm._y := top + 105
        links := ""
        for link in [[App.Website, I18n.T("Prefs.Homepage")], [App.RepoUrl, "GitHub"], [App.RepoUrl "/releases", I18n.T("Update.ReleaseNotes")]]
            links .= (links = "" ? "" : "   ·   ") '<a href="' link[1] '">' link[2] '</a>'
        PrefsForm.Add("Link", "x" textX " w" textW, links)
        PrefsForm._y := top + 134
        PrefsForm.Add("Button", "x" textX " w" PrefsForm.ColumnW(3) " h" PrefsForm.ButtonH, I18n.T("Tray.CheckUpdate"))
            .OnEvent("Click", (*) => UpdateChecker.Check())
        PrefsForm._y := top + 134 + PrefsForm.ButtonH + 9                  ; the section title's own space above it: 22 in all, as between other sections

        PrefsForm.Section("Prefs.Section.Data")
        ; The settings file is ALTRun.json in the data folder, so no extra line; an ellipsis in the middle when the path is too long (SS_PATHELLIPSIS, SS_NOPREFIX: & as it is), the full path on hover
        ; With environment variables ("%OneDrive%\ALTRun\Data-%COMPUTERNAME%"): as written, and the folder on this PC below it
        dataDir := Path.WithRoot(AppSettings.DataDir), shown := (AppSettings.DataLocation != "") ? AppSettings.DataLocation : dataDir
        PrefsForm.Info("Prefs.Group.DataFolder", shown, " r1 " Win.GrayText " 0x8180", , dataDir)
        if (AppSettings.DataLocationMissing != "" || shown != dataDir) {
            PrefsForm._y -= 2
            here := PrefsForm.Add("Text", "x" PrefsForm.InputX() " w" PrefsForm.InputW() " r1 0x8180"
                . (AppSettings.DataLocationMissing != "" ? " cC42B1C" : " " Win.GrayText)
                , (AppSettings.DataLocationMissing != "") ? I18n.T("Prefs.DataFolderMissingNow", "%" AppSettings.DataLocationMissing "%", dataDir)
                : I18n.T("Prefs.DataFolderHere", dataDir))
            InfoTip.Add([here], here, I18n.T("Prefs.Group.DataFolder"), dataDir)
            PrefsForm.Below(6, here)
        }
        PrefsForm._y += 4
        PrefsForm.ColumnButtons(3
            , ["Prefs.EditJson", (*) => (PreferencesWindow.Cancel() || App.EditSettingsFile())]
            , ["Prefs.OpenDataFolder", (*) => PrefsPages.OpenFolder(AppSettings.DataDir)]
            , ["Prefs.ChangeDataFolder", (*) => PrefsToolPages._ChangeDataFolder()])
        PrefsForm._y -= 2                                                   ; below the description of the buttons, a little apart from it
        PrefsForm.Desc("", PrefsForm.InputX(), I18n.T("Prefs.DataFolderNote"))

        ; What a problem report needs: the debug log (moved here from the General page, next to opening the log), Report a Problem and
        ; the settings changed from the defaults
        PrefsForm.Section("Prefs.Group.Diagnostics")
        PrefsForm.Check("General.SaveLog", "Prefs.SaveLog")
        PrefsForm._y += 4
        PrefsForm.ColumnButtons(3
            , ["Prefs.OpenLog", (*) => PrefsToolPages._OpenLog()]
            , ["Prefs.ReportProblem", (*) => ProblemReport.Show(PreferencesWindow.Gui)]
            , ["Prefs.ChangedSettings", (*) => ProblemReport.ShowChanged(PreferencesWindow.Gui)])

        PrefsForm.Section("Prefs.Section.Reset")
        PrefsForm.ColumnButtons(3
            , ["Prefs.ResetLearning", (*) => PrefsToolPages._ResetLearning()]
            , ["Prefs.RestoreDefaults", (*) => PrefsToolPages._RestoreDefaults()])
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
        since := PrefsForm.Add("Text", "w" w " " Win.GrayText)
        PrefsForm.Below(12, since)
        top := PrefsForm._y, barW := 14, step := 18, chartH := 100
        bars := []
        Loop 30 {
            PrefsForm._y := top
            bars.Push(PrefsForm.Add("Progress", "x" (x + (A_Index - 1) * step) " w" barW " h" chartH " Vertical c3B82F6 BackgroundE6EBF2"))
        }
        PrefsForm._y := top + chartH + 4
        PreferencesWindow.Gui.SetFont("s8")
        first := PrefsForm.Add("Text", "x" x " w100 " Win.GrayText)
        chart := PrefsForm.Add("Text", "x" (x + 100) " w" (30 * step - barW - 200 + 10) " Center " Win.GrayText)
        PrefsForm.Add("Text", "x" (x + 30 * step - barW - 90) " w" (90 + barW - 4) " Right " Win.GrayText, I18n.T("Usage.Today"))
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
        clear.OnEvent("Click", (*) => PrefsToolPages._ClearUsage())
        PrefsForm.Below(6, clear)
        PrefsToolPages._usage := {Totals: totals, Since: since, Bars: bars, First: first, Chart: chart, List: list}
        PrefsToolPages._RefreshUsage()
    }

    static _RefreshUsage() {
        ui := PrefsToolPages._usage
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
        PrefsToolPages._RefreshUsage()
    }

    static _ResetLearning() {
        Knowledge.Reset()
        MsgBox(I18n.T("Prefs.ResetDone"), App.Name, "Iconi Owner" PreferencesWindow.Gui.Hwnd)
    }

    ; "Change Location...": a small dialog with an editable list of typical places (environment variables allowed, so the same
    ; entry works on every PC: %OneDrive%\ALTRun\Data-%COMPUTERNAME% gives each PC its own folder), Browse..., what the choice
    ; means and where it is on this PC. A variable this PC doesn't have can't be accepted (it would become a folder named "%OneDrive%")
    static _ChangeDataFolder() {
        owner := PreferencesWindow.Gui, title := I18n.T("Prefs.DataFolderTitle"), state := {Text: ""}, w := 500
        current := (AppSettings.DataLocation != "") ? AppSettings.DataLocation : PrefsToolPages.DefaultDataFolderText()
        g := Gui("+Owner" owner.Hwnd " -MinimizeBox", title)
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        g.AddText("xm w" w, I18n.T("Prefs.DataFolderLabel"))
        box := g.AddComboBox("xm y+6 w" (w - 90), PrefsToolPages.DataFolderPresets())
        box.Text := current
        browseButton := g.AddButton("x+10 yp-1 w80", I18n.T("Prefs.DataFolderBrowse"))
        meaning := g.AddText("xm y+10 w" w " " Win.GrayText, "")
        here := g.AddText("xm y+4 w" w " r1 0x8180", "")                  ; SS_PATHELLIPSIS: a long path keeps its end; SS_NOPREFIX: & as it is
        g.SetFont("s8")
        g.AddText("xm y+10 w" w " " Win.GrayText, I18n.T("Prefs.DataFolderVars"))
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
            PrefsToolPages._UseDataFolder(state.Text)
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
            switch PrefsToolPages.DataFolderKind(text) {                        ; the keys written out, for I18nUnused
                case "Default":  meaning.Value := I18n.T("Prefs.DataFolderKind.Default")
                case "Computer": meaning.Value := I18n.T("Prefs.DataFolderKind.Computer")
                case "User":     meaning.Value := I18n.T("Prefs.DataFolderKind.User")
                default:         meaning.Value := I18n.T("Prefs.DataFolderKind.Shared")
            }
            here.SetFont("cDefault")
            here.Value := I18n.T("Prefs.DataFolderHere", Path.WithRoot(Path.Full(text)))
            ok.Enabled := true
        }
        Browse(*) {
            g.Opt("+OwnDialogs")
            start := Path.MissingEnv(box.Text) = "" && Trim(box.Text) != "" ? Path.Full(box.Text) : AppSettings.DataDir
            folder := DirSelect("*" Path.WithRoot(start), 3, I18n.T("Prefs.DataFolderPrompt"))
            if (folder = "")
                return
            box.Text := Path.WithRoot(RTrim(folder, "\"))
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
        list.Push(PrefsToolPages.DefaultDataFolderText())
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

    ; The files ALTRun writes to the data folder, their backups (.bak, .bad, .v7.backup.json...) too. DataLocationRoot in the tests compares it
    ; with the source
    static DataFilePattern := "i)^(ALTRun|AppIndex|CalcHistory|ClipboardHistory|Currency|FileIndex|FolderHistory|HiddenWindows|Knowledge|ScreenshotState|SyncRunning|Update|Usage)"
        . "(\.(v\d+|reset)\.backup)?\.(json|bin)(\.bak|\.bad)?$"

    ; The data folder copied to another place: all of it, but from a drive root only what is ALTRun's, not the whole drive
    static _CopyData(from, to, settings := AppSettings.Data) {
        if !TextTools.Match(from, "^[A-Za-z]:\\?$")
            return DirCopy(from, Path.WithRoot(to), true)
        from := RTrim(from, "\"), to := RTrim(to, "\")
        DirCreate(Path.WithRoot(to))
        Loop Files from "\*", "F"
            if TextTools.Match(A_LoopFileName, PrefsToolPages.DataFilePattern)
                FileCopy(A_LoopFileFullPath, to "\" A_LoopFileName, true)
        if DirExist(from "\Clipboard")
            DirCopy(from "\Clipboard", to "\Clipboard", true)
        for icon in PrefsToolPages._RelativeIcons(settings) {
            if (!FileExist(from "\" icon) || DirExist(from "\" icon))
                continue
            SplitPath(to "\" icon, , &folder)
            DirCreate(folder)
            FileCopy(from "\" icon, to "\" icon, true)
        }
    }

    ; The icons in the settings given relative to the data folder ("Icons\github.com.png"), those of commands and web searches alike
    static _RelativeIcons(node, icons := []) {
        for key, value in node {
            if IsObject(value)
                PrefsToolPages._RelativeIcons(value, icons)
            else if (key = "Icon" && (value := Trim(value, " `t`"")) != "" && !InStr(value, ":") && SubStr(value, 1, 1) != "\" && !InStr(value, "..") && !InStr(value, "%"))
                icons.Push(value)
        }
        return icons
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
            answer := MsgBox(I18n.T("Prefs.DataFolderExisting", Path.WithRoot(folder)), App.Name, "YesNoCancel Icon?" owner)
            if (answer = "Cancel")
                return
            useExisting := (answer = "Yes")
        } else if (MsgBox(I18n.T("Prefs.DataFolderCopy", Path.WithRoot(folder)), App.Name, "OKCancel Icon?" owner) != "OK") {
            return
        }
        if PreferencesWindow.Cancel()                                       ; with unsaved changes, ask whether to discard them first
            return
        try {
            if !useExisting {
                AppSettings.Save(), Knowledge.Save(), Usage.Save(), ClipboardProvider.Save(), FolderHistory.Save()
                PrefsToolPages._CopyData(current, folder)
            }
            AppSettings.SetDataLocation(text)
        } catch as e {
            return MsgBox(I18n.T("Prefs.DataFolderFailed", Path.WithRoot(folder), e.Message), App.Name, "Icon!")
        }
        App.Reload()
    }
}
