;===============================================================================
; SearchWindowTests.ahk - The search window: keys, actions, result list drawing, icons, themes,
;   status bar, showing / hiding and the small windows around it (Large Type, HUD)
;-------------------------------------------------------------------------------
; Included by Tests\RunTests.ahk. Every static method whose name doesn't start with "_" is a test;
; TestRunner runs them in name order, and each one must put back the shared state it changes.
;===============================================================================
class SearchWindowTests {
    ; File actions: copy / cut the file, Open with, move to the Recycle Bin
    ; When the file type has an "Edit" verb the actions panel has "Edit" (with the editor's name on the right) and Ctrl+E works; unregistered types don't
    ; Enter with modifiers: Ctrl+Shift+Enter runs as administrator, Ctrl+Enter / Alt+Enter their own actions, Shift+Enter as Enter
    ; (except after "Search Current Folder": Enter shows the result in that window, Shift+Enter opens it)
    static EnterModifiers() {
        eq := (n, a, e) => TestRunner.Equal("EnterModifiers." n, a, e)
        for combo, expected in Map("000", "", "100", "ctrl", "010", "shift", "001", "alt", "110", "admin", "111", "admin", "101", "ctrl", "011", "alt")
            eq((SubStr(combo, 1, 1) ? "Ctrl+" : "") (SubStr(combo, 2, 1) ? "Shift+" : "") (SubStr(combo, 3, 1) ? "Alt+" : "") "Enter"
                , SearchKeys.EnterModifier(SubStr(combo, 1, 1) = "1", SubStr(combo, 2, 1) = "1", SubStr(combo, 3, 1) = "1"), expected)
    }

    ; Ctrl+Enter on a command that stands for a file (Open ALTRun Log): its OnReveal, also as a row of the actions panel;
    ; a command without one runs as with Enter. No log yet: the notice names the check box and the page that turn it on
    static CommandReveal() {
        eq := (n, a, e) => TestRunner.Equal("CommandReveal." n, a, e)
        logItem := ""
        for item in SystemProvider.Search(SearchQuery("open altrun log"))
            if (item.Uid = "system:Log")
                logItem := item
        if !TestRunner.True("CommandReveal.log found", IsObject(logItem))
            return
        eq("log can reveal", IsObject(logItem.OnReveal), true)
        calls := []
        item := ResultItem("a", "", {OnRun: (*) => calls.Push("run"), OnReveal: (*) => calls.Push("reveal")})
        ActionCatalog.RunModifier(item, "ctrl")
        plain := ResultItem("b", "", {OnRun: (*) => calls.Push("run")})
        ActionCatalog.RunModifier(plain, "ctrl")
        eq("ctrl: reveal, then run without OnReveal", calls.Length "|" calls[1] "|" calls[2], "2|reveal|run")
        rows(result) {
            text := ""
            for action in ResultActions.ListFor(result)
                text .= action.Title "=" action.Subtitle "|"
            return text
        }
        eq("panel row", InStr(rows(item), I18n.T("Action.Reveal") "=Ctrl+Enter|") > 0, true)
        eq("no panel row without OnReveal", InStr(rows(plain), I18n.T("Action.Reveal")), 0)
        eq("no log notice names the check box", InStr(App.NoLogText(), I18n.T("Prefs.SaveLog")) > 0, true)
    }

    ; What dragging a result out takes: a local / network file or folder path; all marked ones when it is marked; nothing for
    ; URLs, text, Store apps (shell:) or custom commands with {hwnd} / {pid}
    static DragPaths() {
        eq := (n, a, e) => TestRunner.Equal("DragPaths." n, a, e)
        saved := SearchWindow.Session
        try {
            SearchWindow.Session := s := SearchSession()
            fileItem := ResultItem("a.txt", "", {Kind: "file", Arg: "C:\Work\a.txt"})
            folder := ResultItem("Work", "", {Kind: "folder", Arg: "C:\Work"})
            unc := ResultItem("b.txt", "", {Kind: "file", Arg: "\\server\share\b.txt"})
            eq("file", TextTools.JoinList(SearchWindow.DragPaths(fileItem), ";"), "C:\Work\a.txt")
            eq("network", TextTools.JoinList(SearchWindow.DragPaths(unc), ";"), "\\server\share\b.txt")
            eq("url", SearchWindow.DragPaths(ResultItem("Site", "", {Kind: "url", Arg: "https://example.com"})).Length, 0)
            eq("text", SearchWindow.DragPaths(ResultItem("Hi", "", {Kind: "text", Arg: "Hi"})).Length, 0)
            eq("store app", SearchWindow.DragPaths(ResultItem("App", "", {Kind: "file", Arg: "shell:AppsFolder\Some.App"})).Length, 0)
            eq("window placeholders", SearchWindow.DragPaths(ResultItem("Cmd", "", {Kind: "file", Arg: "C:\Tools\x.exe", WindowArgs: true})).Length, 0)
            s.ToggleMark(fileItem), s.ToggleMark(folder)
            eq("marked: all marked", TextTools.JoinList(SearchWindow.DragPaths(fileItem), ";"), "C:\Work;C:\Work\a.txt")
            eq("not marked: its own", TextTools.JoinList(SearchWindow.DragPaths(unc), ";"), "\\server\share\b.txt")
        } finally
            SearchWindow.Session := saved
    }

    ; Esc that arrives in the search window while a result is dragged out: the window stays, and the drag gets one Esc for it (sent by a
    ; timer; not a real key here). Without a drag it hides the window
    static EscDuringDrag() {
        eq := (n, a, e) => TestRunner.Equal("EscDuringDrag." n, a, e)
        saved := {Own: SearchKeys.GetOwnPropDesc("IsOwnWindow"), Hide: SearchWindow.GetOwnPropDesc("Hide"), Send: FileDrag.GetOwnPropDesc("_SendEscape")
            , Mode: SearchWindow.Session.Mode}
        hidden := 0, sent := 0
        SearchKeys.DefineProp("IsOwnWindow", {Call: (*) => true})
        SearchWindow.DefineProp("Hide", {Call: (*) => hidden++})
        FileDrag.DefineProp("_SendEscape", {Call: (*) => sent++})
        SearchWindow.Session.Mode := "results"
        try {
            FileDrag._active := true
            FileDrag._Watch()
            eq("no Esc: nothing sent", sent, 0)
            eq("the window stays", SearchKeys.OnKeyDown(0x1B, 0, 0x100, 0) "|" hidden "|" sent, "0|0|0")
            FileDrag._Watch(), FileDrag._Watch()
            eq("sent once", sent, 1)
            SearchKeys.OnKeyDown(0x1B, 0, 0x100, 0), FileDrag._Watch()
            eq("taken again: sent again", sent "|" hidden, "2|0")
            FileDrag._active := false
            eq("no drag: hides", SearchKeys.OnKeyDown(0x1B, 0, 0x100, 0) "|" hidden, "0|1")
            FileDrag._Watch()
            eq("no drag: nothing sent", sent, 2)
        } finally {
            FileDrag._active := false, FileDrag._escape := false
            SearchKeys.DefineProp("IsOwnWindow", saved.Own), SearchWindow.DefineProp("Hide", saved.Hide), FileDrag.DefineProp("_SendEscape", saved.Send)
            SearchWindow.Session.Mode := saved.Mode
        }
    }

    static EditAction() {
        eq := (n, a, e) => TestRunner.Equal("EditAction." n, a, e)
        root := A_Temp "\ALTRun-test-edit"
        try DirDelete(root, true)
        DirCreate(root)
        FileAppend("x", root "\script.altruntest")
        FileAppend("x", root "\plain.altrunnone")
        classes := "HKCU\Software\Classes"
        try {
            RegWrite("ALTRunTest.File", "REG_SZ", classes "\.altruntest")
            RegWrite('"' A_WinDir '\notepad.exe" "%1"', "REG_SZ", classes "\ALTRunTest.File\shell\edit\command")
            ; Wine's AssocQueryStringW finds no type at all (not even .txt), so the registered case is only checked on Windows
            onWine := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            if !onWine {
                editor := ActionCatalog.EditorFor(root "\script.altruntest")
                eq("registered", IsObject(editor), true)
                eq("editor icon", IsObject(editor) ? editor.Icon : "", A_WinDir "\notepad.exe")
            }
            eq("not registered", ActionCatalog.EditorFor(root "\plain.altrunnone"), "")
            eq("folder", ActionCatalog.EditorFor(root), "")
            eq("missing file", ActionCatalog.EditorFor(root "\gone.altruntest"), "")
            eq("unknown type", ActionCatalog.AssocString(1, ".altrunnone", "edit"), "")
            titles(path) {
                list := "|"
                for action in ResultActions.ListFor(FileSearchProvider._ToItem({Path: path, IsFolder: false}, 10))
                    list .= action.Title "|"
                return list
            }
            if !onWine
                eq("action shown", InStr(titles(root "\script.altruntest"), "|" I18n.T("Action.EditFile") "|") ? 1 : 0, 1)
            eq("action hidden", InStr(titles(root "\plain.altrunnone"), "|" I18n.T("Action.EditFile") "|") ? 1 : 0, 0)
            openWith := ""
            for action in ResultActions.ListFor(FileSearchProvider._ToItem({Path: root "\plain.altrunnone", IsFolder: false}, 10))
                if (action.Title = I18n.T("Action.OpenWith"))
                    openWith := action.Icon
            eq("open with icon", openWith, "res:shell32.dll,-3")
            if !onWine                                                      ; the former shell32.dll,-16702 doesn't exist on Windows, leaving the menu without an icon
                eq("open with icon loads", IconCache.GetNow(openWith) != 0, true)
        } finally {
            try RegDeleteKey(classes "\ALTRunTest.File")
            try RegDeleteKey(classes "\.altruntest")
            try DirDelete(root, true)
        }
    }

    static FileActions() {
        eq := (n, a, e) => TestRunner.Equal("FileActions." n, a, e)
        root := A_Temp "\ALTRun-test-fileactions"
        try DirDelete(root, true)
        DirCreate(root)
        FileAppend("x", root "\plan.dwg")
        item := FileSearchProvider._ToItem({Path: root "\plan.dwg", IsFolder: false}, 10)
        titles := "|"
        for action in ResultActions.ListFor(item)
            titles .= action.Title "|"
        for key in ["Action.OpenWith", "Action.CopyFile", "Action.CutFile", "Action.Recycle"]
            eq("has " key, InStr(titles, "|" I18n.T(key) "|") ? 1 : 0, 1)
        missing := FileSearchProvider._ToItem({Path: root "\gone.dwg", IsFolder: false}, 10)
        titles := "|"
        for action in ResultActions.ListFor(missing)
            titles .= action.Title "|"
        eq("missing file: no copy", InStr(titles, "|" I18n.T("Action.CopyFile") "|") ? 1 : 0, 0)
        drive := FileSearchProvider._ToItem({Path: "C:\", IsFolder: true}, 10)
        titles := "|"
        for action in ResultActions.ListFor(drive)
            titles .= action.Title "|"
        eq("drive: no recycle", InStr(titles, "|" I18n.T("Action.Recycle") "|") ? 1 : 0, 0)
        eq("paste hint names the file manager", ResultActions._PasteHint({Path: root, Tag: "Arke", Hwnd: 0}), I18n.T("Action.CopyFile.Hint", "Arke"))
        eq("paste hint without a file manager", ResultActions._PasteHint(""), I18n.T("Action.CopyFile.HintFolder"))
        ClipboardData.Borrow(3000)
        TestRunner.True("FileActions.copy file", ActionCatalog.CopyFiles([root "\plan.dwg"]))
        eq("copied path", ClipboardData.Files().Length ? ClipboardData.Files()[1] : "", root "\plan.dwg")
        eq("copy is not cut", ClipboardData.IsCut(), false)
        ActionCatalog.CopyFiles([root "\plan.dwg"], true)
        eq("cut", ClipboardData.IsCut(), true)
        A_Clipboard := ""
        try DirDelete(root, true)
    }

    static EditActions() {
        eq := (n, a, e) => TestRunner.Equal("EditActions." n, a, e)
        saved := ProviderRegistry.Providers
        ProviderRegistry.Providers := [CustomCommandProvider, FileSearchProvider, ClipboardProvider]
        command := Map("Title", "Notes", "Type", "File", "Target", "C:\notes.txt", "Arguments", "", "Keyword", "")
        custom := CustomCommandProvider._ToItem(command, 50), custom.Provider := "CustomCommands"
        eq("custom edit", ResultActions.CanEdit(custom), true)
        eq("custom delete", ResultActions.CanDelete(custom), true)
        found := FileSearchProvider._ToItem({Path: "C:\Docs\a.pdf", IsFolder: false}, 10), found.Provider := "FileSearch"
        eq("file edit (add command)", ResultActions.CanEdit(found), true)
        eq("file delete", ResultActions.CanDelete(found), false)
        system := ResultItem("Lock", "", {OnRun: (*) => 0}), system.Provider := "System"
        eq("system edit", ResultActions.CanEdit(system), false)
        titles := ""
        for action in ResultActions.ListFor(custom)
            titles .= action.Title "|"
        TestRunner.True("EditActions.list has edit", InStr(titles, I18n.T("Action.Edit")) && InStr(titles, I18n.T("Action.Delete")))
        eq("custom command: set a hotkey (it has none)", InStr(titles, I18n.T("Action.SetHotkey")) > 0, true)
        titles := ""
        for action in ResultActions.ListFor(found)
            titles .= action.Title "|"
        eq("file: no hotkey item", InStr(titles, I18n.T("Action.SetHotkey")), 0)
        ProviderRegistry.Providers := saved

        ; the hotkey items: "Set Hotkey..." without one, otherwise "Change Hotkey ..." for each (empty keys left out), another command's not
        savedLang := I18n.Lang
        I18n.Init("en")
        command["Id"] := "nt5k8m2q"
        hotkeys := [Map("Key", "^!n", "Action", "custom:nt5k8m2q", "WinTitle", ""), Map("Key", "!q", "Action", "custom:other001", "WinTitle", "")
            , Map("Key", "~#n", "Action", "custom:nt5k8m2q", "WinTitle", "ahk_exe x.exe"), Map("Key", "", "Action", "custom:nt5k8m2q", "WinTitle", "")]
        text(actions) {
            out := ""
            for action in actions
                out .= action.Title (IsObject(action.Entry) ? "=" action.Entry["Key"] : "") "|"
            return out
        }
        eq("change each", text(CustomCommandProvider.HotkeyActions(command, hotkeys)), "Change Hotkey Ctrl+Alt+N...=^!n|Change Hotkey Win+N...=~#n|")
        eq("none: set", text(CustomCommandProvider.HotkeyActions(command, [hotkeys[2]])), "Set Hotkey...|")
        eq("no Id yet: set", text(CustomCommandProvider.HotkeyActions(Map("Title", "x"), hotkeys)), "Set Hotkey...|")
        I18n.Init(savedLang)
    }

    ; Matching characters highlighted in result titles
    static MatchHighlight() {
        eq := (n, a, e) => TestRunner.Equal("Highlight." n, a, e)
        str(ranges) {
            out := ""
            for range in ranges
                out .= range[1] "+" range[2] " "
            return RTrim(out)
        }
        eq("substring", str(FuzzyMatcher.MatchRanges("stud", "Visual Studio Code")), "8+4")
        eq("prefix", str(FuzzyMatcher.MatchRanges("VIS", "Visual Studio Code")), "1+3")
        eq("word start preferred", str(FuzzyMatcher.MatchRanges("note", "Denote Notepad")), "8+4")
        eq("initials", str(FuzzyMatcher.MatchRanges("vsc", "Visual Studio Code")), "1+1 8+1 15+1")
        eq("camel initials", str(FuzzyMatcher.MatchRanges("ah", "AutoHotkey")), "1+1 5+1")
        eq("tokens", str(FuzzyMatcher.MatchRanges("code vis", "Visual Studio Code")), "1+3 15+4")
        eq("keyword prefix", str(FuzzyMatcher.MatchRanges("snip quote", "Quote reply")), "1+5")
        eq("subsequence", str(FuzzyMatcher.MatchRanges("ntpd", "Notepad")), "1+1 3+1 5+1 7+1")
        eq("adjacent merged", str(FuzzyMatcher.MatchRanges("vis ual", "Visual")), "1+6")
        eq("pinyin", str(FuzzyMatcher.MatchRanges("jsb", "记事本")), "1+3")
        eq("pinyin partial", str(FuzzyMatcher.MatchRanges("sb", "记事本 Notepad")), "2+2")
        eq("pinyin merged", str(FuzzyMatcher._MergeRanges([[2, 1], [1, 1], [3, 1]])), "1+3")
        eq("no match", str(FuzzyMatcher.MatchRanges("xyz", "Notepad")), "")
        eq("empty needle", str(FuzzyMatcher.MatchRanges("  ", "Notepad")), "")
        eq("word starts", str(FuzzyMatcher._MergeRanges([[1, 1]])), "1+1")
        starts := ""
        for start in FuzzyMatcher.WordStarts("my_file-Name AutoHotkey 记事本")
            starts .= start " "
        eq("word start list", RTrim(starts), "1 4 9 14 18 25")
        emoji := Chr(0x1F600), extB := Chr(0x20000), half := Chr(0xD83D)      ; two UTF-16 units each; half: one of them alone (#653)
        starts := ""
        for start in FuzzyMatcher.WordStarts("clip " emoji " test " extB "x")
            starts .= start " "
        eq("word starts emoji", RTrim(starts), "1 9 14")
        eq("emoji substring", str(FuzzyMatcher.MatchRanges("test", "clip " emoji " test")), "9+4")
        eq("emoji initials", str(FuzzyMatcher.MatchRanges("ct", "clip " emoji " test")), "1+1 9+1")
        eq("lone surrogate", str(FuzzyMatcher.MatchRanges("ab", "ab" half)), "1+2")
        starts := ""                                                        ; fullwidth first / CJK compatibility last: RegExMatch alone throws (#653)
        for start in FuzzyMatcher.WordStarts("（測試）Ａbc")
            starts .= start " "
        eq("word starts fullwidth", RTrim(starts), "2 5")
        eq("fullwidth title", str(FuzzyMatcher.MatchRanges("bc", "（測試）Ａbc")), "6+2")
        eq("fullwidth needle", str(FuzzyMatcher.MatchRanges("（測", "（測試）")), "1+2")
        eq("fullwidth comma title", str(FuzzyMatcher.MatchRanges("首銷", "售價公布，首銷")), "6+2")
        eq("compat last", str(FuzzyMatcher.MatchRanges("ab", "ab " Chr(0xFA11))), "1+2")
        TestRunner.True("FuzzyMatcher.fullwidth score", FuzzyMatcher.Score("ab", "（ab）") > 0 && FuzzyMatcher.Key("，x").Words = " ，x")
        segs(text, ranges) {
            out := ""
            for segment in FuzzyMatcher.Segments(text, ranges)
                out .= (segment[2] ? "[" segment[1] "]" : segment[1])
            return out
        }
        eq("segments", segs("Visual Studio Code", [[1, 1], [8, 1], [15, 1]]), "[V]isual [S]tudio [C]ode")
        eq("segments whole", segs("Code", [[1, 4]]), "[Code]")
        eq("segments clipped", segs("Visual St…", [[8, 6]]), "Visual [St…]")
        eq("segments beyond", segs("Visual", [[8, 2]]), "Visual")
        item := ResultItem("Visual Studio Code")
        savedText := SearchWindow.Session.HighlightText
        SearchWindow.Session.HighlightText := "vsc"
        eq("item ranges", str(ResultRows.HighlightRanges(item)), "1+1 8+1 15+1")
        SearchWindow.Session.HighlightText := "code"
        eq("item ranges updated", str(ResultRows.HighlightRanges(item)), "15+4")
        SearchWindow.Session.HighlightText := ""
        eq("no query", str(ResultRows.HighlightRanges(item)), "")
        SearchWindow.Session.HighlightText := "note"
        eq("item emoji", str(ResultRows.HighlightRanges(ResultItem(emoji " Note " emoji))), "4+4")
        broken := ResultItem("zz" half)                                     ; a cut-off emoji: no highlight, and no error on repaint either
        SearchWindow.Session.HighlightText := "xy"
        eq("item lone surrogate", str(ResultRows.HighlightRanges(broken)), "")
        eq("item lone surrogate repaint", str(ResultRows.HighlightRanges(broken)), "")
        SearchWindow.Session.HighlightText := savedText
    }

    ; Highlighted and other characters are drawn in segments; character positions must not move with the highlight boundary (jitter while typing)
    static HighlightSpacing() {
        title := "Western Wave Station", width := 320, height := 40
        hdc0 := DllCall("GetDC", "Ptr", 0, "Ptr")
        hdc := DllCall("CreateCompatibleDC", "Ptr", hdc0, "Ptr")
        hbm := DllCall("CreateCompatibleBitmap", "Ptr", hdc0, "Int", width, "Int", height, "Ptr")
        DllCall("ReleaseDC", "Ptr", 0, "Ptr", hdc0)
        oldBitmap := DllCall("SelectObject", "Ptr", hdc, "Ptr", hbm, "Ptr")
        font := ResultRows._CreateFont("Segoe UI", 13, 400)
        oldFont := DllCall("SelectObject", "Ptr", hdc, "Ptr", font, "Ptr")
        DllCall("SetBkMode", "Ptr", hdc, "Int", 1)
        gdi := ResultRows.Gdi, saved := Map()
        for key in ["TitleColor", "HighlightColor", "SelectedTitleColor", "SelectedHighlightColor"]
            saved[key] := gdi.Has(key) ? gdi[key] : ""
        gdi["TitleColor"] := 0, gdi["HighlightColor"] := 0, gdi["SelectedTitleColor"] := 0, gdi["SelectedHighlightColor"] := 0   ; one color: compare positions only
        ink(query) {                                                        ; whether each column has ink (ignoring color)
            rect := Buffer(16), NumPut("Int", 0, "Int", 0, "Int", width, "Int", height, rect)
            DllCall("FillRect", "Ptr", hdc, "Ptr", rect, "Ptr", DllCall("GetStockObject", "Int", 0, "Ptr"))
            ranges := (query = "") ? [] : FuzzyMatcher.MatchRanges(query, title)
            ResultRows.DrawTitle(hdc, title, ranges, 4, 0, width - 4, height, 0x24 | 0x800, false)
            header := Buffer(40, 0), NumPut("UInt", 40, "Int", width, "Int", -height, "UShort", 1, "UShort", 32, header)
            pixels := Buffer(width * height * 4)
            DllCall("GetDIBits", "Ptr", hdc, "Ptr", hbm, "UInt", 0, "UInt", height, "Ptr", pixels, "Ptr", header, "UInt", 0)
            columns := ""
            Loop width {
                x := A_Index - 1, dark := false
                Loop height {
                    color := NumGet(pixels, ((A_Index - 1) * width + x) * 4, "UInt")
                    if (Min(color & 0xFF, color >> 8 & 0xFF, color >> 16 & 0xFF) < 64) {   ; only stroke centers (antialiased edges overlap where parts meet)
                        dark := true
                        break
                    }
                }
                columns .= dark ? "1" : "0"
            }
            return columns
        }
        plainHighlight := ink("western wave station")                       ; the whole title highlighted: compare with the segmented drawing
        for query in ["", "w", "we", "wes", "west", "wave", "ws", "zzz"]                ; "" / "ws" / "zzz": no highlighted characters
            TestRunner.Equal("HighlightSpacing." query, ink(query), plainHighlight)
        for key, value in saved                                             ; the keys it added go again: with only these colors, TypeToSearchPanel._Build
            if (value != "")                                                ; would skip CreateGdi and paint without its brushes (the full run in Release)
                gdi[key] := value
            else
                gdi.Delete(key)
        DllCall("SelectObject", "Ptr", hdc, "Ptr", oldFont)
        DllCall("SelectObject", "Ptr", hdc, "Ptr", oldBitmap)
        DllCall("DeleteObject", "Ptr", font)
        DllCall("DeleteObject", "Ptr", hbm)
        DllCall("DeleteDC", "Ptr", hdc)
    }

    ; icons that aren't a system size (28 px for the compact density etc.) are scaled smoothly to the exact size
    ; Every built-in command has an icon (Wine lacks Control Panel and other shell items, so only checked on Windows)
    static BuiltinIcons() {
        cplFiles := ""                                                      ; a .cpl file's own icon is the generic file-type one: Control Panel tools use the item's icon
        for command in SystemProvider.Commands()
            if TextTools.Match(command["Icon"], "i)\.cpl$")
                cplFiles .= command["Id"] " "
        TestRunner.Equal("BuiltinIcons.no .cpl file icons", Trim(cplFiles), "")
        if DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            return
        missing := ""
        for command in SystemProvider.Commands() {
            hIcon := IconCache._Load(command["Icon"])
            if hIcon
                DllCall("DestroyIcon", "Ptr", hIcon)
            else
                missing .= command["Id"] " "
        }
        TestRunner.Equal("BuiltinIcons.missing", Trim(missing), "")
        hIcon := IconCache._Load("::{A8A91A66-3A7D-4424-8D24-04E180695C7A}")      ; a Control Panel item given only as a CLSID
        TestRunner.True("BuiltinIcons.control panel item", hIcon)
        if hIcon
            DllCall("DestroyIcon", "Ptr", hIcon)
    }

    ; ALTRun's own icons in Resources\Icons: all present, each size reads at exactly that size; system icons when a file is missing
    static OwnIcons() {
        eq := (n, a, e) => TestRunner.Equal("OwnIcons." n, a, e)
        saved := IconCache.Size
        for name in ["Clipboard", "Snippet", "Help", "Calculator", "Pinned", "Hidden", "HideWindow", "ShowWindow", "SwitchWindow"] {
            iconFile := A_ScriptDir "\..\Resources\Icons\" name ".ico"
            if !TestRunner.True("OwnIcons." name " exists", FileExist(iconFile))
                continue
            for size in [16, 32, 40, 64] {
                IconCache.Size := size
                hIcon := IconCache._Load(iconFile)
                eq(name " at " size, IconCache.IconWidth(hIcon), size)
                if hIcon
                    DllCall("DestroyIcon", "Ptr", hIcon)
            }
        }
        IconCache.Size := saved
        eq("fallback", IconCache.Own("NoSuchIcon", "res:shell32.dll,-24"), "res:shell32.dll,-24")
    }

    ; Rounded rectangles of the selected row and theme thumbnails: solid inside and along straight edges, nothing outside the corners; antialiased corner edges (Wine's GDI+ doesn't antialias, so that part is skipped)
    static RoundedFill() {
        eq := (n, a, e) => TestRunner.Equal("RoundedFill." n, a, e)
        screen := DllCall("GetDC", "Ptr", 0, "Ptr")
        dc := DllCall("CreateCompatibleDC", "Ptr", screen, "Ptr"), hbm := DllCall("CreateCompatibleBitmap", "Ptr", screen, "Int", 40, "Int", 24, "Ptr")
        DllCall("ReleaseDC", "Ptr", 0, "Ptr", screen)
        old := DllCall("SelectObject", "Ptr", dc, "Ptr", hbm, "Ptr")
        rect := Buffer(16), NumPut("Int", 0, "Int", 0, "Int", 40, "Int", 24, rect)
        white := DllCall("GetStockObject", "Int", 0, "Ptr")                   ; WHITE_BRUSH
        DllCall("FillRect", "Ptr", dc, "Ptr", rect, "Ptr", white)
        Win.FillRoundRect(dc, 0, 0, 40, 24, 8, 0x000000)
        px := (x, y) => DllCall("GetPixel", "Ptr", dc, "Int", x, "Int", y, "UInt") & 0xFFFFFF
        eq("center", px(20, 12), 0)
        eq("top edge", px(20, 0), 0)
        eq("right edge", px(39, 12), 0)
        eq("bottom edge", px(20, 23), 0)
        eq("outside corner", px(0, 0), 0xFFFFFF)
        eq("outside right of last column", px(39, 0), 0xFFFFFF)
        if !DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr") {
            blended := 0
            Loop 8 {
                c := px(A_Index - 1, 8 - A_Index) & 0xFF
                blended += (c > 0 && c < 0xFF)
            }
            TestRunner.True("RoundedFill.anti-aliased corner", blended > 0)
        }
        DllCall("FillRect", "Ptr", dc, "Ptr", rect, "Ptr", white)
        Win.FillRoundRect(dc, 0, 0, 40, 24, 0, 0x000000)                       ; radius 0: a square rectangle
        eq("square corner", px(0, 0), 0)
        DllCall("SelectObject", "Ptr", dc, "Ptr", old)
        DllCall("DeleteObject", "Ptr", hbm), DllCall("DeleteDC", "Ptr", dc)
    }

    static IconScaling() {
        eq := (n, a, e) => TestRunner.Equal("IconScaling." n, a, e)
        eq("source 16", IconCache.SourceSize(16), 16)
        eq("source 20", IconCache.SourceSize(20), 24)
        eq("source 28", IconCache.SourceSize(28), 32)
        eq("source 32", IconCache.SourceSize(32), 32)
        eq("source 40", IconCache.SourceSize(40), 48)
        eq("source 56", IconCache.SourceSize(56), 256)
        saved := IconCache.Size
        for size in [28, 32, 40] {
            IconCache.Size := size
            for spec in ["folder:", "ext:.txt", "res:shell32.dll,-4"] {
                hIcon := IconCache._Load(spec)
                eq(spec " at " size, IconCache.IconWidth(hIcon), size)
                if hIcon
                    DllCall("DestroyIcon", "Ptr", hIcon)
            }
        }
        IconCache.Size := 28                                                ; old-style icons without an alpha channel (transparent by mask)
        hIcon := IconCache.FitSize(DllCall("CopyIcon", "Ptr", DllCall("LoadIcon", "Ptr", 0, "Ptr", 32512, "Ptr"), "Ptr"))
        eq("legacy icon", IconCache.IconWidth(hIcon), 28)
        DllCall("DestroyIcon", "Ptr", hIcon)
        eq("no icon", IconCache.FitSize(0), 0)
        IconCache.Size := saved
        ; slow icon reads go into the debug log (with the threshold at 0 every one counts as slow)
        savedLog := [Logger.Enabled, Logger.File, Logger.Immediate, IconCache.SlowLoadMs]
        Logger.Enabled := true, Logger.Immediate := true, Logger.File := A_Temp "\ALTRunIconLogTest.log"
        try FileDelete(Logger.File)
        IconCache.SlowLoadMs := 0
        IconCache.Get("ext:.altrunslowtest"), IconCache._LoadQueued()
        IconCache.SlowLoadMs := 100000
        IconCache.Get("ext:.altrunfasttest"), IconCache._LoadQueued()
        logText := FileExist(Logger.File) ? FileRead(Logger.File, "UTF-8") : ""
        TestRunner.True("IconScaling.slow icon logged", RegExMatch(logText, "Perf: icon \d+ ms: ext:\.altrunslowtest") > 0)
        TestRunner.True("IconScaling.fast icon not logged", !InStr(logText, "altrunfasttest"))
        try FileDelete(Logger.File)
        Logger.Enabled := savedLog[1], Logger.File := savedLog[2], Logger.Immediate := savedLog[3], IconCache.SlowLoadMs := savedLog[4]
    }

    ; Theme thumbnails: every theme can be drawn, the background and selected row use the theme's own colors; clicking a thumbnail on the Appearance page chooses the theme
    ; Popup menus follow the theme's darkness: dark is decided by the background color; only set from Windows 10 1903 (18362)
    static MenuMode() {
        eq := (n, a, e) => TestRunner.Equal("MenuMode." n, a, e)
        saved := [ThemeManager.Name, ThemeManager.Current, ThemeManager.Resolved, ThemeManager.MenuMode]
        try {
            for themeName, dark in Map("Light", false, "Paper", false, "SolarizedLight", false, "Dark", true, "Midnight", true, "TokyoNight", true) {
                ThemeManager.Load(themeName)
                eq(themeName, ThemeManager.IsDark(), dark)
            }
            eq("win11", ThemeManager.SupportsMenuMode("10.0.22631"), true)
            eq("win10 1903", ThemeManager.SupportsMenuMode("10.0.18362"), true)
            eq("win10 1809", ThemeManager.SupportsMenuMode("10.0.17763"), false)
            eq("win7", ThemeManager.SupportsMenuMode("6.1.7601"), false)
            ThemeManager.MenuMode := 2
            eq("same mode: nothing to do", ThemeManager.ApplyMenuMode(true), false)
        } finally {
            ThemeManager.Name := saved[1], ThemeManager.Current := saved[2], ThemeManager.Resolved := saved[3], ThemeManager.MenuMode := saved[4]
        }
    }

    ; A custom theme file with a JSON error: Light is used, ReadError names the file and line (also for a broken "Base"), and the notice says so
    static ThemeReadError() {
        eq := (n, a, e) => TestRunner.Equal("ThemeReadError." n, a, e)
        saved := [ThemeManager.BuiltinDir, ThemeManager.UserDir, ThemeManager.Name, ThemeManager.Current, ThemeManager.Resolved, ThemeManager.MenuMode]
        ThemeManager.BuiltinDir := A_ScriptDir "\..\Resources\Themes"
        ThemeManager.UserDir := A_Temp "\ALTRunThemeErrorTest"
        try DirDelete(ThemeManager.UserDir, true)
        DirCreate(ThemeManager.UserDir)
        try {
            FileAppend('{`n  "Base": "Dark",`n  "Title": "FF0000"`n  "Opacity": 240`n}', ThemeManager.UserDir "\Broken.json", "UTF-8")
            FileAppend('{ "Base": "Broken", "SelectedRadius": 12 }', ThemeManager.UserDir "\OnBroken.json", "UTF-8")
            ThemeManager.Load("Broken")
            eq("light instead", ThemeManager.Resolved, "Light")
            eq("file", ThemeManager.ReadError["File"], ThemeManager.UserDir "\Broken.json")
            eq("line", ThemeManager.ReadError["Line"], 4)
            eq("notice", App.ThemeErrorText(ThemeManager.ReadError), I18n.T("Theme.ReadErrorLine", "Broken.json", 4, I18n.T("Theme.Light")))
            eq("notice without a line", App.ThemeErrorText(Map("File", "C:\x\Mine.json", "Line", 0)), I18n.T("Theme.ReadError", "Mine.json", I18n.T("Theme.Light")))
            ThemeManager.Load("OnBroken")
            eq("broken base: still its own keys", ThemeManager.Resolved "|" ThemeManager.Current["SelectedRadius"], "OnBroken|12")
            eq("broken base named", ThemeManager.ReadError["File"], ThemeManager.UserDir "\Broken.json")
            ThemeManager.Load("Dark")
            eq("cleared on the next load", ThemeManager.ReadError, "")
        } finally {
            try DirDelete(ThemeManager.UserDir, true)
            ThemeManager.BuiltinDir := saved[1], ThemeManager.UserDir := saved[2]
            ThemeManager.Load(saved[3])
            ThemeManager.Current := saved[4], ThemeManager.Resolved := saved[5], ThemeManager.MenuMode := saved[6]
        }
    }

    static Themes() {
        eq := (n, a, e) => TestRunner.Equal("Themes." n, a, e)
        ThemeManager.BuiltinDir := A_ScriptDir "\..\Resources\Themes"
        ThemeManager.UserDir := A_Temp "\ALTRunThemeTest"
        try DirDelete(ThemeManager.UserDir, true)
        fullKeys := ThemeManager.Defaults()
        for themeName in ThemeManager.Names() {
            if (themeName = "System")
                continue
            ThemeManager.Load(themeName)
            eq(themeName " loaded", ThemeManager.Resolved, themeName)
            missing := ""
            for key in fullKeys
                if (ThemeManager.Get(key) = "")
                    missing .= key " "
            eq(themeName " complete", missing, "")
            for key in ["Background", "Title", "SelectedBackground", "SelectedTitle"]
                TestRunner.True("Themes." themeName "." key " is RRGGBB", RegExMatch(ThemeManager.Get(key), "^[0-9A-Fa-f]{6}$"))
            low := ""                                                       ; text readable: WCAG 4.5:1 (the search box's large text 3:1)
            for pair in [["Title", "Background", 4.5], ["Subtitle", "Background", 4.5], ["Highlight", "Background", 4.5], ["InputText", "Background", 3]
                       , ["SelectedTitle", "SelectedBackground", 4.5], ["SelectedSubtitle", "SelectedBackground", 4.5], ["SelectedHighlight", "SelectedBackground", 4.5]] {
                ratio := ThemeManager.Contrast(ThemeManager.Get(pair[1]), ThemeManager.Get(pair[2]))
                if (ratio < pair[3])
                    low .= pair[1] " " Round(ratio, 2) " "
            }
            eq(themeName " contrast", low, "")
        }
        eq("contrast: black on white, gray, same", Round(ThemeManager.Contrast("000000", "FFFFFF"), 2) "|" Round(ThemeManager.Contrast("#767676", "FFFFFF"), 2) "|" Round(ThemeManager.Contrast("808080", "808080"), 2), "21.00|4.54|1.00")
        eq("builtin count", ThemeManager.Names().Length, 23)
        TestRunner.True("Themes.Ocean is builtin", ThemeManager.IsBuiltin("Ocean"))

        ; User themes: one with a built-in name overrides it ("Base" naming itself = changing the built-in one), and Base chains
        DirCreate(ThemeManager.UserDir)
        FileAppend('{ "Base": "Ocean", "SelectedRadius": 12 }', ThemeManager.UserDir "\Mine.json", "UTF-8")
        FileAppend('{ "Base": "Dark", "Title": "FF0000" }', ThemeManager.UserDir "\Dark.json", "UTF-8")
        ThemeManager.Load("Mine")
        eq("user base color", ThemeManager.Get("Background"), "2E3440")
        eq("user override", ThemeManager.Get("SelectedRadius"), 12)
        TestRunner.True("Themes.user listed", ThemeManager.Names().Length = 24 && !ThemeManager.IsBuiltin("Mine"))
        ThemeManager.Load("Dark")
        eq("user overrides builtin", ThemeManager.Get("Title"), "FF0000")
        eq("user override keeps builtin", ThemeManager.Get("Background"), "1E1F22")
        FileAppend('{"Background": "#101820", "Title": "#F0F0F0", "FontName": "#1 Font"}', ThemeManager.UserDir "\Hash.json", "UTF-8")   ; colors written as on the web
        hash := ThemeManager.Resolve("Hash")
        eq("colors with #", hash["Background"] "|" hash["Title"] "|" hash["FontName"], "101820|F0F0F0|#1 Font")
        DirDelete(ThemeManager.UserDir, true)

        ThemeManager.Load("System")
        TestRunner.True("Themes.System resolves", ThemeManager.Resolved = "Light" || ThemeManager.Resolved = "Dark")
        ThemeManager.Load("No Such Theme")
        eq("missing falls back", ThemeManager.Resolved, "Light")
        ThemeManager.Load("Light")
    }

    ; Density (Appearance.Density): any theme's sizes scale proportionally, colors unchanged; the former DarkCompact etc. count as Dark + Normal
    static Densities() {
        eq := (n, a, e) => TestRunner.Equal("Densities." n, a, e)
        ThemeManager.BuiltinDir := A_ScriptDir "\..\Resources\Themes"
        ThemeManager.UserDir := A_Temp "\ALTRunDensityTest"
        try DirDelete(ThemeManager.UserDir, true)
        sizes := () => ThemeManager.Get("InputFontSize") "/" ThemeManager.Get("TitleFontSize") "/" ThemeManager.Get("SubtitleFontSize") "/"
            . ThemeManager.Get("ShortcutFontSize") "/" ThemeManager.Get("Padding") "/" ThemeManager.Get("RowHeight") "/" ThemeManager.Get("IconSize")
        ThemeManager.Load("Dark", "Comfortable")
        eq("comfortable = theme size", sizes() "|" ThemeManager.Density, "20/13/9.5/9/14/54/32|Comfortable")
        ThemeManager.Load("Dark", "Normal")
        eq("normal = old Dark Compact", sizes(), "17/11.5/9/8.5/12/48/28")
        eq("colors kept", ThemeManager.Get("Background") "|" ThemeManager.Resolved "|" ThemeManager.Density, "1E1F22|Dark|Normal")
        ThemeManager.Load("Dark", "Compact")
        eq("compact", sizes(), "15/10.5/8.5/8/10/42/24")
        ThemeManager.Load("Dark")
        eq("default comfortable", ThemeManager.Get("RowHeight") "|" ThemeManager.Density, "54|Comfortable")
        ThemeManager.Load("Dark", "Huge")
        eq("unknown = comfortable", ThemeManager.Get("RowHeight") "|" ThemeManager.Density, "54|Comfortable")
        eq("scales theme sizes", ThemeManager.Scaled(Map("RowHeight", 60, "IconSize", 40), "Normal")["RowHeight"] "|" ThemeManager.Scaled(Map("RowHeight", 60, "IconSize", 40), "Normal")["IconSize"], "53|36")   ; a custom theme's own sizes scale down proportionally too
        ; built-in themes only differ in color, all sizes as in Light: switching themes at one density doesn't make the window jump in size
        differ := ""
        for themeName in ThemeManager.Names() {
            if (themeName = "System")
                continue
            ThemeManager.Load(themeName, "Normal")
            if (sizes() != "17/11.5/9/8.5/12/48/28")
                differ .= themeName " " sizes() "; "
        }
        eq("builtin themes same size", differ, "")
        ThemeManager.Load("System", "Compact")
        eq("system compact", ThemeManager.Get("RowHeight"), 42)
        for oldName, base in Map("DarkCompact", "Dark", "LightCompact", "Light", "MidnightCompact", "Midnight") {
            ThemeManager.Load(oldName)
            eq("old " oldName, ThemeManager.Name "|" ThemeManager.Resolved "|" ThemeManager.Density "|" ThemeManager.Get("RowHeight"), base "|" base "|Normal|48")
            eq("old " oldName " not listed", ThemeManager._Contains(ThemeManager.Names(), oldName), false)
        }
        ThemeManager.Load("DarkCompact", "Normal")                          ; never scaled twice
        eq("old name + normal once", ThemeManager.Get("RowHeight"), 48)
        ThemeManager.Load("DarkCompact", "Compact")
        eq("old name + compact", ThemeManager.Get("RowHeight"), 42)

        ; a user theme whose "Base" still names a former compact theme: Dark's colors and Normal's sizes as usual; the user's own theme of that name wins
        DirCreate(ThemeManager.UserDir)
        FileAppend('{ "Base": "DarkCompact", "Title": "FF0000" }', ThemeManager.UserDir "\Mine.json", "UTF-8")
        ThemeManager.Load("Mine")
        eq("user base old name", ThemeManager.Get("Background") "|" ThemeManager.Get("Title") "|" ThemeManager.Get("RowHeight"), "1E1F22|FF0000|48")
        FileAppend('{ "Base": "Dark", "RowHeight": 40 }', ThemeManager.UserDir "\MidnightCompact.json", "UTF-8")
        eq("user file wins", ThemeManager.LegacyCompact("MidnightCompact"), "")
        ThemeManager.Load("MidnightCompact")
        eq("user file loaded", ThemeManager.Resolved "|" ThemeManager.Get("RowHeight") "|" ThemeManager.Density, "MidnightCompact|40|Comfortable")
        DirDelete(ThemeManager.UserDir, true)
        ThemeManager.Load("Light")

        ; new installs default to Normal; an existing settings file without the entry keeps the old size (Comfortable), Normal with a former compact theme
        eq("new install default", AppSettings.Defaults()["Appearance"]["Density"], "Normal")
        keep := (theme) => (data := Map("Appearance", Map("Theme", theme)), AppSettings._KeepDensity(data), data["Appearance"]["Density"])
        eq("existing file keeps size", keep("Dark"), "Comfortable")
        eq("existing old compact theme", keep("darkcompact"), "Normal")
        set := Map("Appearance", Map("Theme", "Dark", "Density", "Compact"))
        eq("already set", AppSettings._KeepDensity(set) "|" set["Appearance"]["Density"], "0|Compact")
    }

    ; Large Type can be turned off in Preferences → Features: off for new installs, on for older settings files; when off neither the actions panel nor the cheat sheet lists it
    ; Alt alone in the search window doesn't start the keyboard mode of its system menu (SC_KEYMENU), other system commands go on
    ; as usual; once the window is destroyed (exiting) the message handlers don't read its Hwnd ("Gui has no window")
    static KeyboardMenu() {
        eq := (n, a, e) => TestRunner.Equal("KeyboardMenu." n, a, e)
        savedGui := SearchWindow.Gui
        g := Gui()
        SearchWindow.Gui := g
        try {
            hwnd := g.Hwnd
            eq("Alt alone", SearchWindow._OnSysCommand(0xF100, 0, 0x112, hwnd), 0)
            eq("Alt+letter", SearchWindow._OnSysCommand(0xF100, Ord("f"), 0x112, hwnd), 0)
            eq("Alt+F4 still closes", SearchWindow._OnSysCommand(0xF060, 0, 0x112, hwnd), "")
            eq("Move still works", SearchWindow._OnSysCommand(0xF012, 0, 0x112, hwnd), "")
            eq("another window", SearchWindow._OnSysCommand(0xF100, 0, 0x112, A_ScriptHwnd), "")
            g.Destroy()
            eq("destroyed: not the window", SearchWindow.IsWindow(hwnd), false)
            eq("destroyed: activate", SearchWindow._OnActivate(0, 0, 0x6, hwnd), "")
            eq("destroyed: keyboard menu", SearchWindow._OnSysCommand(0xF100, 0, 0x112, hwnd), "")
            eq("destroyed: keys", SearchKeys.IsOwnWindow(hwnd), false)
        } finally {
            SearchWindow.Gui := savedGui
            try g.Destroy()
        }
    }

    static LargeTypeSwitch() {
        eq := (n, a, e) => TestRunner.Equal("LargeTypeSwitch." n, a, e)
        eq("new install off", AppSettings.Defaults()["Features"]["LargeType"]["Enabled"], 0)
        old := Map("Features", Map("Help", Map("Enabled", 1)))
        eq("existing file keeps it on", AppSettings._KeepPrevious(old) "|" old["Features"]["LargeType"]["Enabled"], "1|1")
        set := Map("Features", Map("LargeType", Map("Enabled", 0)))
        eq("already set", AppSettings._KeepLargeType(set) "|" set["Features"]["LargeType"]["Enabled"], "0|0")
        options := AppSettings.Feature("LargeType"), saved := options["Enabled"]
        hasAction() {
            for action in ResultActions.ListFor(ResultItem("42", "", {Kind: "text", Arg: "42"}))
                if (action.Title = I18n.T("Action.LargeType"))
                    return 1
            return 0
        }
        helpHas() {
            for entry in HelpProvider.Items()
                if (entry.Id = "LargeType")
                    return 1
            return 0
        }
        options["Enabled"] := 0
        eq("off: no action, no help", hasAction() "|" helpHas() "|" LargeType.Enabled(), "0|0|0")
        options["Enabled"] := 1
        eq("on: action and help", hasAction() "|" helpHas() "|" LargeType.Enabled(), "1|1|1")
        options["Enabled"] := saved
    }

    static ListFilter() {
        eq := (n, a, e) => TestRunner.Equal("ListFilter." n, a, e)
        cells := ["Devices and Printers", "File", "C:\Windows\System32\control.exe printers", "dp"]
        eq("empty", PrefsForm.FilterMatch("", cells), true)
        eq("spaces only", PrefsForm.FilterMatch("   ", cells), true)
        eq("title", PrefsForm.FilterMatch("printer", cells), true)
        eq("case-insensitive", PrefsForm.FilterMatch("CONTROL", cells), true)
        eq("all words, any column", PrefsForm.FilterMatch("devices  system32", cells), true)
        eq("missing word", PrefsForm.FilterMatch("devices notepad", cells), false)
        eq("not across columns", PrefsForm.FilterMatch("printersfile", cells), false)
        ; #907: Chinese text by pinyin, as in the search window
        zh := ["时间戳", "Text", "{date}", "sjc"]
        eq("pinyin initials", PrefsForm.FilterMatch("sjc", ["时间戳", "Text"]), true)
        eq("pinyin initials inside", PrefsForm.FilterMatch("jc", ["时间戳"]), true)
        eq("full pinyin", PrefsForm.FilterMatch("shijian", ["时间戳"]), true)
        eq("full pinyin, case-insensitive", PrefsForm.FilterMatch("ShiJian", ["时间戳"]), true)
        eq("pinyin and text", PrefsForm.FilterMatch("sjc date", zh), true)
        eq("Chinese characters as typed", PrefsForm.FilterMatch("时间", zh), true)
        eq("pinyin that doesn't match", PrefsForm.FilterMatch("wx", ["时间戳", "Text"]), false)
        eq("letters in order are not enough", PrefsForm.FilterMatch("sic", ["时间戳"]), false)
        eq("no pinyin for Latin text", PrefsForm.FilterMatch("dp", ["Devices and Printers"]), false)

        ; Custom commands page: typing in the filter box shows only matching rows; filtering isn't a settings change
        saved := AppSettings.Data["CustomCommands"]
        AppSettings.Data["CustomCommands"] := [
            Map("Title", "Devices and Printers", "Type", "Command", "Target", "control", "Arguments", "printers", "Keyword", ""),
            Map("Title", "Notepad", "Type", "File", "Target", "C:\Windows\notepad.exe", "Arguments", "", "Keyword", "np"),
            Map("Title", "Printer queue", "Type", "Command", "Target", "control", "Arguments", "printers", "Keyword", "")]
        PreferencesWindow.Show(1, -3000, -3000)
        PreferencesWindow.BuildAll()                                         ; pages are built when needed: build them all before checking each page
        page := PreferencesWindow.Pages[PreferencesWindow._PageIndex("Prefs.Page.Commands")]
        listView := "", filterBox := ""
        for ctrl in page.Controls {
            if (ctrl.Type = "ListView")
                listView := ctrl
            else if (ctrl.Type = "Edit")
                filterBox := ctrl
        }
        eq("all rows", listView.GetCount(), 3)
        ControlSetText("print", filterBox)
        Sleep(50)
        eq("filtered rows", listView.GetCount(), 2)
        eq("filtered second row", listView.GetText(2, 1), "Printer queue")
        ControlSetText("NP", filterBox)
        Sleep(50)
        eq("keyword column", listView.GetCount() "|" listView.GetText(1, 1), "1|Notepad")
        eq("not dirty", PreferencesWindow._dirty ? 1 : 0, 0)
        ControlSetText("", filterBox)
        Sleep(50)
        eq("cleared", listView.GetCount(), 3)
        PreferencesWindow.Close()
        AppSettings.Data["CustomCommands"] := saved
    }

    ; Browsing folders by typing a path: folders first, the last part filters, hidden files aren't listed, Tab goes one level down; Insert marks several to act on together
    static FolderBrowse() {
        eq := (n, a, e) => TestRunner.Equal("FolderBrowse." n, a, e)
        root := A_Temp "\ALTRun-browse-test"
        try DirDelete(root, true)
        DirCreate(root "\Reports"), DirCreate(root "\Archive")
        root := TestRunner.LongPath(root)                                   ; %Temp% may be an 8.3 short path (C:\Users\RUNNER~1), while files are listed with long paths
        FileAppend("x", root "\readme.txt"), FileAppend("x", root "\report 2026.docx"), FileAppend("x", root "\secret.txt")
        FileSetAttrib("+H", root "\secret.txt")
        browse := FileSearchProvider.BrowsePath(root "\rep")
        eq("parse", IsObject(browse) ? browse.Dir "|" browse.Filter : "", root "\|rep")
        eq("not a path", FileSearchProvider.BrowsePath("report"), "")
        eq("drive only", FileSearchProvider.BrowsePath("C:"), "")
        missing := FileSearchProvider.BrowsePath(root "\Nope\x")
        eq("missing folder", IsObject(missing) && missing.HasOwnProp("Missing") ? missing.Dir : "", root "\Nope\")
        eq("missing folder: hint", titles(root "\Nope\x"), I18n.T("Files.FolderNotFound"))
        wide := FileSearchProvider.BrowsePath(SubStr(root, 1, 1) "：、" StrReplace(SubStr(root, 4), "\", "、") "、rep")   ; full-width colon and ideographic comma from a Chinese IME
        eq("chinese punctuation", IsObject(wide) ? wide.Dir "|" wide.Filter : "", root "\|rep")
        ; a network folder is asked once with a time limit and the answer kept for a while (no wait for the network on every key)
        asked := 0
        there(dir) => FileSearchProvider.FolderThere(dir, (d) => true, (d) => (asked++, false))
        eq("network: unreachable", there("\\offline\share\") "|" there("\\OFFLINE\Share\") "|" asked, "0|0|1")
        eq("local: asked directly", FileSearchProvider.FolderThere(root "\", (d) => false, (d) => (asked++, false)) "|" asked, "1|1")
        home := FileSearchProvider.BrowsePath("~")
        eq("home", IsObject(home) ? home.Dir : "", EnvGet("UserProfile") "\")
        slashes := FileSearchProvider.BrowsePath(StrReplace(root, "\", "/") "/rep")   ; a path copied from a page has forward slashes
        eq("forward slashes", IsObject(slashes) ? slashes.Dir "|" slashes.Filter : "", root "\|rep")
        mixed := FileSearchProvider.BrowsePath(SubStr(root, 1, 2) "/" SubStr(root, 4) "\rep")
        eq("forward and back slashes", IsObject(mixed) ? mixed.Dir "|" mixed.Filter : "", root "\|rep")
        eq("forward slashes: home", IsObject(slashHome := FileSearchProvider.BrowsePath("~/")) ? slashHome.Dir : "", EnvGet("UserProfile") "\")
        eq("slashes in a word are no path", FileSearchProvider.BrowsePath("and/or"), "")
        titles(text) {
            list := ""
            for item in FileSearchProvider.Search(SearchQuery(text))
                list .= item.Title "|"
            return RTrim(list, "|")
        }
        eq("all, folders first, no hidden", titles(root "\"), "Archive|Reports|readme.txt|report 2026.docx")
        eq("filter", titles(root "\rep"), "Reports|report 2026.docx")
        items := FileSearchProvider.Search(SearchQuery(root "\Rep"))
        eq("folder tab completes", items[1].AutoComplete "|" items[1].Exclusive "|" items[1].Kind, root "\Reports\|1|folder")
        eq("file", items[2].Kind "|" items[2].Arg, "file|" root "\report 2026.docx")
        eq("empty", titles(root "\Reports\"), I18n.T("Files.EmptyFolder"))
        eq("file mode", FileSearchProvider.SearchOnly(root "\arc")[1].Title, "Archive")

        SearchWindow.Session.Marked := Map(StrLower(items[2].Arg), items[2].Arg)
        eq("marked", SearchWindow.IsMarked(items[2]) "|" SearchWindow.IsMarked(items[1]), "1|0")
        SearchWindow.Session.Marked := Map()
        actions := ""
        for action in ResultActions.ListForMany([root "\readme.txt", root "\Archive"])
            actions .= action.Title "|"
        eq("many: open all", InStr(actions, I18n.T("Action.OpenAll", 2)) = 1, true)
        eq("many: copy, recycle", InStr(actions, I18n.T("Action.CopyFiles", 2)) && InStr(actions, I18n.T("Action.RecycleAll", 2)) ? 1 : 0, 1)
        FileSetAttrib("-H", root "\secret.txt")
        DirDelete(root, true)

        ; Matches in the subfolders (Listary's search in the current folder): below the folder's own entries, from two letters typed,
        ; the best name match first, nothing from hidden folders; the tree is read once (no Everything here)
        deep := A_Temp "\ALTRun-deep-test"
        try DirDelete(deep, true)
        DirCreate(deep "\Archive\2025"), DirCreate(deep "\Archive\Secret"), DirCreate(deep "\Budget")
        deep := TestRunner.LongPath(deep)
        FileAppend("x", deep "\plan.txt"), FileAppend("x", deep "\Archive\2025\old plan.docx"), FileAppend("x", deep "\Budget\plans 2026.xlsx")
        FileAppend("x", deep "\Archive\Secret\plan b.txt")
        try FileAppend("x", deep "\微信笔记.txt"), FileAppend("x", deep "\Budget\周报.docx"), chinese := true   ; Wine without a UTF-8 locale can't name files in Chinese
        catch
            chinese := false
        FileSetAttrib("+H", deep "\Archive\Secret")
        options := AppSettings.Feature("FileSearch"), savedEverything := options["UseEverything"]
        options["UseEverything"] := 0
        savedBudget := FileSearchProvider.DeepBudgetMs
        FileSearchProvider.DeepBudgetMs := 5000   ; a slow runner (files just created, scanned) can pass 300 ms after one folder, leaving the rest unread
        try {
            eq("deep: own entries first, then the subfolders, best first, not hidden ones", titles(deep "\plan"), "plan.txt|plans 2026.xlsx|old plan.docx")
            items := FileSearchProvider.Search(SearchQuery(deep "\plan"))
            eq("deep: subtitle is its folder, a file", items[2].Subtitle "|" items[2].Kind "|" items[2].Arg, deep "\Budget|file|" deep "\Budget\plans 2026.xlsx")
            eq("deep: below the folder's own", items[1].Score > 150 && items[2].Score < 150, true)
            eq("deep: not for one letter", titles(deep "\p"), "plan.txt")
            items := FileSearchProvider.Search(SearchQuery(deep "\20"))
            eq("deep: a folder, Tab goes into it", items.Length ? items[1].Title "|" items[1].AutoComplete : "", "2025|" deep "\Archive\2025\")
            eq("deep: several words", titles(deep "\old pl"), "old plan.docx")
            eq("pinyin: score", FileSearchProvider.PinyinScore("zb", {Name: "周报.docx"}) > 0 && !FileSearchProvider.PinyinScore("zb", {Name: "Budget"}), true)
            if chinese {
                eq("pinyin: initials in the folder's own", titles(deep "\wx"), "微信笔记.txt")
                eq("pinyin: full pinyin", titles(deep "\weixin"), "微信笔记.txt")
                eq("pinyin: in the subfolders", titles(deep "\zb"), "周报.docx")
            }
            eq("deep: all below it", FileSearchProvider.DeepList(deep "\").Length, chinese ? 4 : 3)   ; 2025, old plan.docx, plans 2026.xlsx, 周报.docx (Secret is hidden)
            saved := [FileSearchProvider.DeepMaxEntries, FileSearchProvider.DeepCacheMs]
            FileSearchProvider.DeepMaxEntries := 2, FileSearchProvider.DeepCacheMs := 0   ; read again, stopping at 2
            eq("deep: at most DeepMaxEntries read", FileSearchProvider.DeepList(deep "\").Length, 2)
        } finally {
            options["UseEverything"] := savedEverything, FileSearchProvider.DeepBudgetMs := savedBudget
            if IsSet(saved)
                FileSearchProvider.DeepMaxEntries := saved[1], FileSearchProvider.DeepCacheMs := saved[2]
        }
        FileSetAttrib("-H", deep "\Archive\Secret")
        DirDelete(deep, true)

        ; Enter after "Search Current Folder" shows the result in that Explorer window; not for another window or kind of result
        eq("show in window: no window", ActionCatalog.ShowInWindow(ResultItem("a", "", {Kind: "file", Arg: "C:\a.txt"}), 0), false)
        eq("show in window: not Explorer", ActionCatalog.ShowInWindow(ResultItem("a", "", {Kind: "file", Arg: "C:\a.txt"}), A_ScriptHwnd), false)
        eq("show in window: not a file", ActionCatalog.ShowInWindow(ResultItem("a", "", {Kind: "url", Arg: "https://x"}), A_ScriptHwnd), false)
        SearchWindow.Session.Origin := A_ScriptHwnd
        eq("status: Enter opens when it didn't start in Explorer", SearchStatusBar.EnterTitle(ResultItem("a", "", {Kind: "file", Arg: "C:\a.txt"})), I18n.T("Status.Open"))
        SearchWindow.Session.StartShowing(false)
        eq("a new showing forgets the window", SearchWindow.Session.Origin "|" SearchWindow.Session.OriginFolder, "0|")
        ; only while the box still starts with that folder: once the path is erased for a normal search, Enter opens as usual
        s := SearchSession(), s.Origin := 123, s.OriginFolder := "D:\Projects\"
        eq("origin: the box starts with the folder", s.OriginFor("D:\Projects\plan"), 123)
        eq("origin: a subfolder browsed into, any case", s.OriginFor("d:\projects\Sub\plan"), 123)
        eq("origin: the path erased for a normal search", s.OriginFor("plan"), 0)
        eq("origin: another folder with the same start", s.OriginFor("D:\Projects2\plan"), 0)
        eq("origin: no window", (s.Origin := 0, s.OriginFor("D:\Projects\plan")), 0)
    }

    ; Type to Search (TypeToSearch): the folder must have a path (keys typed while it opens: ExtensionTests.TypeToSearchPanel)
    static TypedInExplorer() {
        eq := (n, a, e) => TestRunner.Equal("TypedInExplorer." n, a, e)
        for folder, expected in Map("C:\", 1, "D:\Work\Docs", 1, "\\server\share\x", 1, "", 0, "::{20D04FE0-3AEA-1069-A2D8-08002B30309D}", 0
                                  , "C:\Users\a\Libraries\Documents.library-ms", 0, "\\server", 0, "Work", 0)
            eq("searchable: " folder, SearchWindow.IsSearchableFolder(folder) ? 1 : 0, expected)
    }

    static WindowPosition() {
        eq := (n, a, e) => TestRunner.Equal("WindowPosition." n, a, e)
        area := {Left: 0, Top: 0, Right: 1920, Bottom: 1040}
        pos := SearchWindow.Place(area, 700, 500)
        eq("default", pos.X "," pos.Y, "610,208")
        pos := SearchWindow.Place(area, 700, 500, Map("X", 500, "Y", 200))
        eq("default map", pos.X "," pos.Y, "610,208")
        pos := SearchWindow.Place(area, 700, 500, Map("X", 0, "Y", 0))
        eq("top left", pos.X "," pos.Y, "0,0")
        pos := SearchWindow.Place(area, 700, 500, Map("X", 1000, "Y", 1000))
        eq("bottom right kept on screen", pos.X "," pos.Y, "1220,540")
        pos := SearchWindow.Place(area, 700, 500, Map("X", 1500, "Y", -30))
        eq("out of range clamped", pos.X "," pos.Y, "1220,0")
        second := {Left: 1920, Top: 0, Right: 3200, Bottom: 1024}
        pos := SearchWindow.Place(second, 700, 500)
        eq("second screen", pos.X "," pos.Y, "2210,205")
        left := {Left: -1280, Top: -200, Right: 0, Bottom: 824}
        pos := SearchWindow.Place(left, 700, 500, Map("X", 250, "Y", 100))
        eq("screen with negative coordinates", pos.X "," pos.Y, "-1135,-98")
        for bad in ["", Map(), Map("X", "a", "Y", 1), 5]
            eq("invalid position " A_Index, SearchWindow.Place(area, 700, 500, bad).X, 610)
        relative := SearchWindow.RelativePosition(area, 700, 305, 312)
        eq("relative", relative["X"] "," relative["Y"], "250,300")
        pos := SearchWindow.Place(area, 700, 500, relative)
        eq("round trip", pos.X "," pos.Y, "305,312")
        pos := SearchWindow.Place(second, 700, 500, relative)
        eq("same relative place on another screen", pos.X "," pos.Y, "2065,307")
        relative := SearchWindow.RelativePosition(area, 700, -50, 5000)
        eq("relative clamped", relative["X"] "," relative["Y"], "0,1000")
        appearance := AppSettings.Defaults()["Appearance"]
        eq("default show on", appearance["ShowOn"], "Mouse")
        eq("default remember", appearance["RememberPosition"], 0)
        eq("default position", appearance["Position"]["X"] "," appearance["Position"]["Y"], "500,200")
        eq("wiki window page", PreferencesWindow.WikiPage("Prefs.Page.Window"), "Usage")
    }

    ; Explorer's "Send to": several files are added directly, existing ones not added again (one opens a dialog, not tested here)
    static SendTo() {
        eq := (n, a, e) => TestRunner.Equal("SendTo." n, a, e)
        ; Turning off start with Windows etc. deletes only ALTRun's own shortcuts; a shortcut of the same name the user made stays (#113)
        eq("own by description", App.IsOwnShortcut("", "ALTRun - 高效的 Windows 启动器", ""), true)
        eq("own by startup flag", App.IsOwnShortcut('"D:\ALTRun\ALTRun.ahk" -Startup', "", "-Startup"), true)
        eq("user shortcut", App.IsOwnShortcut("", "", "-Startup"), false)
        eq("user start menu shortcut", App.IsOwnShortcut("", "", ""), false)
        eq("other flag", App.IsOwnShortcut("-SendTo", "", "-Startup"), false)
        lnkDir := A_Temp "\ALTRunShortcutTest"
        try DirDelete(lnkDir, true)
        DirCreate(lnkDir)
        FileCreateShortcut(A_AhkPath, lnkDir "\own.lnk", A_ScriptDir, "-Startup", "ALTRun - An effective launcher for Windows")
        FileCreateShortcut(A_AhkPath, lnkDir "\user.lnk", A_ScriptDir)
        eq("remove own", App.RemoveOwnShortcut(lnkDir "\own.lnk", "-Startup") && !FileExist(lnkDir "\own.lnk"), true)
        eq("keep user", !App.RemoveOwnShortcut(lnkDir "\user.lnk", "-Startup") && FileExist(lnkDir "\user.lnk") != "", true)
        eq("missing", App.RemoveOwnShortcut(lnkDir "\none.lnk", "-Startup"), false)
        ; at start-up an unchanged shortcut isn't rewritten
        description := "ALTRun - An effective launcher for Windows", iconFile := Path.Full("..\Resources\ALTRun.ico")
        FileCreateShortcut(A_AhkPath, lnkDir "\same.lnk", A_ScriptDir, "-SendTo", description, iconFile)
        eq("matches", App.ShortcutMatches(lnkDir "\same.lnk", A_AhkPath, A_ScriptDir, "-SendTo", description, iconFile), true)
        eq("other arguments", App.ShortcutMatches(lnkDir "\same.lnk", A_AhkPath, A_ScriptDir, "-Startup", description, iconFile), false)
        eq("other description", App.ShortcutMatches(lnkDir "\same.lnk", A_AhkPath, A_ScriptDir, "-SendTo", "ALTRun - 高效的 Windows 启动器", iconFile), false)
        eq("other target", App.ShortcutMatches(lnkDir "\same.lnk", A_ScriptFullPath, A_ScriptDir, "-SendTo", description, iconFile), false)
        eq("other icon", App.ShortcutMatches(lnkDir "\same.lnk", A_AhkPath, A_ScriptDir, "-SendTo", description, ""), false)
        FileCreateShortcut(A_AhkPath, lnkDir "\noicon.lnk", A_ScriptDir, "", description)
        eq("matches without icon", App.ShortcutMatches(lnkDir "\noicon.lnk", A_AhkPath, A_ScriptDir, "", description), true)
        eq("missing shortcut", App.ShortcutMatches(lnkDir "\none.lnk", A_AhkPath, A_ScriptDir, "", description), false)
        ; "Send to" with a shortcut adds its target, unless the shortcut would start it differently (#651)
        SplitPath(A_AhkPath, , &ahkDir)
        FileCreateShortcut(A_AhkPath, lnkDir "\plain.lnk")
        FileCreateShortcut(A_AhkPath, lnkDir "\owndir.lnk", ahkDir)
        FileCreateShortcut(A_AhkPath, lnkDir "\args.lnk", ahkDir, "/force")
        FileCreateShortcut(A_AhkPath, lnkDir "\otherdir.lnk", A_Temp)
        FileCreateShortcut(A_AhkPath, lnkDir "\admin.lnk", ahkDir)
        handle := FileOpen(lnkDir "\admin.lnk", "rw")                       ; Properties → Advanced → Run as administrator sets this bit
        handle.Seek(0x14), flags := handle.ReadUInt(), handle.Seek(0x14), handle.WriteUInt(flags | 0x2000), handle.Close()
        eq("send to: shortcut -> its target", CustomCommandProvider.SendToTarget(lnkDir "\plain.lnk"), A_AhkPath)
        eq("send to: working folder = the target's folder -> its target", CustomCommandProvider.SendToTarget(lnkDir "\owndir.lnk"), A_AhkPath)
        eq("send to: arguments -> the shortcut", CustomCommandProvider.SendToTarget(lnkDir "\args.lnk"), lnkDir "\args.lnk")
        eq("send to: another working folder -> the shortcut", CustomCommandProvider.SendToTarget(lnkDir "\otherdir.lnk"), lnkDir "\otherdir.lnk")
        eq("send to: run as administrator -> the shortcut", CustomCommandProvider.SendToTarget(lnkDir "\admin.lnk"), lnkDir "\admin.lnk")
        eq("run as administrator read", CustomCommandProvider.ShortcutRunsAsAdmin(lnkDir "\admin.lnk"), true)
        eq("run as administrator not set", CustomCommandProvider.ShortcutRunsAsAdmin(lnkDir "\owndir.lnk"), false)
        eq("send to: not a shortcut", CustomCommandProvider.SendToTarget("C:\Windows"), "C:\Windows")
        eq("send to: missing shortcut", CustomCommandProvider.SendToTarget(lnkDir "\none.lnk"), lnkDir "\none.lnk")
        try DirDelete(lnkDir, true)
        folder := A_Temp "\ALTRunSendToTest"
        try DirDelete(folder, true)
        DirCreate(folder "\PT2415 - Riverside")
        FileAppend("", folder "\Design Report.docx")
        command := CustomCommandProvider.FromPath(folder "\PT2415 - Riverside\")
        eq("folder title", command["Title"], "PT2415 - Riverside")
        eq("folder type", command["Type"], "Folder")
        eq("folder target (no trailing slash)", command["Target"], folder "\PT2415 - Riverside")
        command := CustomCommandProvider.FromPath(folder "\Design Report.docx")
        eq("file title", command["Title"], "Design Report")
        eq("file type", command["Type"], "File")
        eq("drive root", CustomCommandProvider.FromPath("C:")["Target"], "C:\")
        command := CustomCommandProvider.FromPath(folder "\PT2415 - Riverside\", [{Name: "PROJECTS", Value: folder}])
        eq("with the user's variable", command["Title"] "|" command["Target"], "PT2415 - Riverside|%PROJECTS%\PT2415 - Riverside")

        savedFile := AppSettings.File, savedCommands := AppSettings.Data["CustomCommands"]
        AppSettings.File := A_Temp "\ALTRunTest.json"
        AppSettings.Data["CustomCommands"] := [Map("Title", "Old", "Type", "Folder", "Target", folder "\pt2415 - riverside\", "Arguments", "", "Keyword", "")]
        eq("find existing (case, trailing slash)", CustomCommandProvider.FindByTarget(folder "\PT2415 - Riverside")["Title"], "Old")
        eq("find missing", CustomCommandProvider.FindByTarget(folder "\Design Report.docx"), "")
        CustomCommandProvider.AddFromPaths([folder "\PT2415 - Riverside", folder "\Design Report.docx", "C:\Windows"])
        commands := AppSettings.CustomCommands
        eq("several added, existing skipped", commands.Length, 3)
        eq("added in order", commands[2]["Title"] "|" commands[3]["Title"], "Design Report|Windows")

        ; With Preferences open: added to the list on the Commands page (counts as a change, saved by OK / Apply), not written to the settings directly
        AppSettings.Data["CustomCommands"] := [Map("Title", "Old", "Type", "Folder", "Target", folder "\pt2415 - riverside\", "Arguments", "", "Keyword", "")]
        PreferencesWindow.Show(1, -3000, -3000)                             ; added right after opening (before changes are recorded) still counts as a change
        CustomCommandProvider.AddFromPaths([folder "\PT2415 - Riverside", folder "\Design Report.docx", folder "\design report.docx", "C:\Windows"])
        working := PreferencesWindow.Working["CustomCommands"]
        eq("prefs: added to the working list", working.Length "|" working[2]["Title"] "|" working[3]["Title"], "3|Design Report|Windows")
        eq("prefs: settings not saved yet", AppSettings.CustomCommands.Length, 1)
        eq("prefs: commands page shown, dirty", PreferencesWindow.Pages[PreferencesWindow._page].Key "|" PreferencesWindow._dirty, "Prefs.Page.Commands|1")
        listView := ""
        for ctrl in PreferencesWindow.Pages[PreferencesWindow._page].Controls
            if (ctrl.Type = "ListView")
                listView := ctrl
        eq("prefs: list shows them, last selected", listView.GetCount() "|" listView.GetNext(), "3|3")
        list := PreferencesWindow._lists["CustomCommands"]                  ; More → path conversions: the items shown, changed in place
        shownItems := list.Shown.Call()
        shownItems[2]["Target"] := "%PROJECTS%\Design Report.docx"
        list.Changed.Call([shownItems[2]])
        eq("prefs: shown, changed in place", shownItems.Length "|" listView.GetText(2, 3) "|" listView.GetNext() "|" working[2]["Target"]
            , "3|%PROJECTS%\Design Report.docx|3|%PROJECTS%\Design Report.docx")
        ; right-click on a row → Use Variables in Paths / Expand Variables in Paths: that command only, after asking (answered here)
        PreferencesWindow.Working["EnvironmentVariables"] := [Map("Name", "ALTRUN_T_SENDTO", "Value", folder)]   ; as edited on the Variables page
        ; OK goes as the button's WM_COMMAND: a ControlClick right after the box came up was once lost on CI (main fba2649, like
        ; #740) and the run hung until its 600 s limit. A box still open after 15 s is closed, so the checks below fail instead,
        ; and a NOTE says whether the timer saw it and sent OK (a lost OK or a box never seen look the same otherwise)
        answer(title, started) {
            hwnd := WinExist(title " ahk_class #32770 ahk_pid " ProcessExist())
            if !(hwnd && DllCall("IsWindowVisible", "Ptr", hwnd))
                return (A_TickCount - started < 15000) ? SetTimer(answer.Bind(title, started), -50) : ""
            asked.Push(WinGetText(hwnd))
            ok := ControlGetHwnd("Button1", hwnd)                           ; OK
            PostMessage(0x111, DllCall("GetDlgCtrlID", "Ptr", ok, "Int"), ok, hwnd)   ; WM_COMMAND BN_CLICKED
            sent[title] := A_TickCount - started
        }
        giveUp(title) {
            if (hwnd := WinExist(title " ahk_class #32770 ahk_pid " ProcessExist())) {
                FileAppend("NOTE SendTo: '" title "' still open after 15 s, " (sent.Has(title) ? "OK sent at " sent[title] " ms" : "never seen by the timer") "; closed`n", "*")
                WinClose(hwnd)
            }
        }
        ask(title) => (SetTimer(answer.Bind(title, A_TickCount), -50), SetTimer(giveUp.Bind(title), -15000))
        sent := Map()
        asked := []
        ask(I18n.T("Prefs.UseVariables"))
        PrefsListPages.ConvertPaths(list, true, shownItems[1])
        eq("prefs: row conversion", shownItems[1]["Target"] "|" shownItems[3]["Target"] "|" listView.GetText(1, 3), "%ALTRUN_T_SENDTO%\pt2415 - riverside\|C:\Windows|%ALTRUN_T_SENDTO%\pt2415 - riverside\")
        eq("prefs: row conversion asked for that one", asked.Length && InStr(asked[1], I18n.T("Prefs.PathsConfirm", 1)) && InStr(asked[1], "Old:") && !InStr(asked[1], "Windows:") ? 1 : 0, 1)
        ask(I18n.T("Prefs.ExpandVariables"))
        PrefsListPages.ConvertPaths(list, false, shownItems[3])
        eq("prefs: row without variables", asked.Length = 2 && InStr(asked[2], I18n.T("Prefs.PathNone.Expand", "Windows")) ? 1 : 0, 1)
        eq("no conversion texts", PrefsListPages.NoConversionText(true, []) "|" PrefsListPages.NoConversionText(true, [1]) "|" PrefsListPages.NoConversionText(true, [1], Map("Title", "J", "Type", "Url"))
            , I18n.T("Prefs.PathsNoVariables") "|" I18n.T("Prefs.PathsNone.Use") "|" I18n.T("Prefs.PathNone.Url", "J"))
        PreferencesWindow.Close()
        eq("prefs: closed clears list hooks", PreferencesWindow._lists.Count, 0)
        ToolTip(, , , 20)
        AppSettings.Data["CustomCommands"] := savedCommands, AppSettings.File := savedFile
        try FileDelete(A_Temp "\ALTRunTest.json")
        try DirDelete(folder, true)
    }

    ; Ctrl+↑ / Ctrl+↓ browse the search history (↑ ↓ only move the selection); a hidden input box stands in for the search window, no real search
    static HistoryKeys() {
        eq := (n, a, e) => TestRunner.Equal("HistoryKeys." n, a, e)
        savedInput := SearchWindow.Input, savedHistory := Knowledge.History, savedSearch := SearchWindow.GetOwnPropDesc("_RunSearch")
        SearchWindow.DefineProp("_RunSearch", {Call: (*) => 0})
        g := Gui()
        SearchWindow.Input := g.AddEdit("w200")
        SearchWindow.Session.Mode := "results", SearchWindow.Session.FileMode := false, SearchWindow.Session.HistoryIndex := 0
        Knowledge.History := ["report", "notes", "pt tools"]
        try {
            SearchWindow.Input.Value := "typed"
            SearchWindow.RecallHistory(1)
            eq("ctrl+up newest", SearchWindow.Input.Value, "report")
            SearchWindow.RecallHistory(1)
            eq("ctrl+up older", SearchWindow.Input.Value, "notes")
            SearchWindow.RecallHistory(1), SearchWindow.RecallHistory(1)
            eq("stops at oldest", SearchWindow.Input.Value "|" SearchWindow.Session.HistoryIndex, "pt tools|3")
            SearchWindow.RecallHistory(-1)
            eq("ctrl+down newer", SearchWindow.Input.Value, "notes")
            SearchWindow.RecallHistory(-1), SearchWindow.RecallHistory(-1)
            eq("back to typed text", SearchWindow.Input.Value "|" SearchWindow.Session.HistoryIndex, "typed|0")
            SearchWindow.RecallHistory(-1)
            eq("ctrl+down at the start does nothing", SearchWindow.Input.Value, "typed")
            SearchWindow.Input.Value := "report", SearchWindow.Session.HistoryIndex := 0     ; e.g. the restored last search
            SearchWindow.RecallHistory(1)
            eq("same text skipped", SearchWindow.Input.Value, "notes")
            ; Text before the caret: only entries starting with it (#840); a selection's start counts as the caret
            caret(value, start, end) {
                SearchWindow.Input.Value := value, SearchWindow.Session.HistoryIndex := 0
                SendMessage(0xB1, start, end, SearchWindow.Input.Hwnd)          ; EM_SETSEL
            }
            caret("PT", 2, 2)
            SearchWindow.RecallHistory(1)
            eq("prefix match", SearchWindow.Input.Value, "pt tools")
            SearchWindow.RecallHistory(1)
            eq("prefix: no older match", SearchWindow.Input.Value, "pt tools")
            SearchWindow.RecallHistory(-1)
            eq("prefix: back to typed text", SearchWindow.Input.Value, "PT")
            caret("no tail", 2, 2)
            SearchWindow.RecallHistory(1)
            eq("text before the caret only", SearchWindow.Input.Value, "notes")
            caret("pt tools", 0, -1)                                            ; the restored last search is all selected
            SearchWindow.RecallHistory(1)
            eq("all selected: every entry", SearchWindow.Input.Value, "report")
            caret("zzz", 3, 3)
            SearchWindow.RecallHistory(1)
            eq("no match: unchanged", SearchWindow.Input.Value "|" SearchWindow.Session.HistoryIndex, "zzz|0")
            SearchWindow.Session.HistoryIndex := 0, SearchWindow.Session.FileMode := true
            SearchWindow.RecallHistory(1)
            eq("not in file mode", SearchWindow.Input.Value, "zzz")
        } finally {
            SearchWindow.Session.FileMode := false, SearchWindow.Session.HistoryIndex := 0
            SearchWindow.DefineProp("_RunSearch", savedSearch)
            SearchWindow.Input := savedInput, Knowledge.History := savedHistory
            g.Destroy()
        }
    }

    ; A search history row ("hs py", #840): Enter isn't recorded itself but runs its search again (RerunSearch), on the result
    ; chosen most often for it, with the same modifier. Stubs stand in for the search and for running
    static RerunSearch() {
        eq := (n, a, e) => TestRunner.Equal("RerunSearch." n, a, e)
        names := ["_SetInput", "_Execute", "IsVisible", "Show", "RerunSearch", "_TakeLiveResults"], saved := Map()
        for name in names
            saved[name] := SearchWindow.GetOwnPropDesc(name)
        session := SearchWindow.Session, savedMode := session.Mode, savedResults := session.Results, savedSelected := session.Selected
        savedHistory := Knowledge.History, savedQueryPicks := Knowledge.QueryPicks, savedRuns := Knowledge.Runs, savedTimer := Knowledge._saveTimer
        savedInput := SearchWindow.Input, savedWaits := SearchWindow.RerunWaits
        Knowledge._saveTimer := () => 0, Knowledge.Runs := Map(), SearchWindow.Input := {Value: ""}
        waiting := false, SearchWindow.RerunWaits := () => waiting
        calls := [], rows := [ResultItem("Search Bing", "", {Kind: "url", Arg: "https://bing.com"}), ResultItem("Python", "", {Uid: "app:python"})]
        try {
            SearchWindow.DefineProp("_SetInput", {Call: (this, text) => (calls.Push("set " text), SearchWindow.Input.Value := text, session.Results := rows)})
            SearchWindow.DefineProp("Show", {Call: (this, text := "", *) => (calls.Push("show " text), visible := true, SearchWindow.Input.Value := text, session.Results := rows)})
            SearchWindow.DefineProp("_Execute", {Call: (this, modifier := "") => calls.Push("run " session.Selected " " modifier)})
            visible := true, SearchWindow.DefineProp("IsVisible", {Call: (*) => visible})
            Knowledge.QueryPicks := Map()
            SearchWindow.RerunSearch("b python")
            eq("nothing learned: the first", calls.Length "|" calls[1] "|" calls[2], "2|set b python|run 1 ")
            Knowledge.QueryPicks := Map("b python", Map("app:python", 3)), calls.Length := 0
            SearchWindow.RerunSearch("B Python", "ctrl")
            eq("the result chosen for it, with the modifier", calls[2], "run 2 ctrl")
            calls.Length := 0
            SearchWindow.RerunSearch("hs py")
            eq("a history search isn't run again", calls.Length "|" calls[1], "1|set hs py")
            visible := false, calls.Length := 0
            SearchWindow.RerunSearch("b python")
            eq("window closed (action panel): shown again first", calls[1] "|" calls[2], "show b python|run 2 ")
            ; its last run: that result, with the keys it ran with (Ctrl+Enter opened its folder: again); keys pressed on the row go instead
            Knowledge.Runs := Map("b python", Map("Uid", "app:python", "How", "ctrl", "Title", "Python")), calls.Length := 0
            SearchWindow.RerunSearch("b python")
            eq("last run: its result and keys", calls[2], "run 2 ctrl")
            calls.Length := 0
            SearchWindow.RerunSearch("b python", "alt")
            eq("last run: the keys pressed now", calls[2], "run 2 alt")
            Knowledge.Runs["b python"]["Uid"] := "app:gone", calls.Length := 0
            SearchWindow.RerunSearch("b python")
            eq("last run's result gone: the most chosen, as Enter", calls[2], "run 2 ")
            ; a filter script's results still to come: waits for them (LiveResultsArrived)
            live := [ResultItem("Python", "", {Uid: "app:python"}), ResultItem("py", "", {Uid: "script:py"})]
            Knowledge.Runs["b python"] := Map("Uid", "script:py", "How", "shift", "Title", "py"), waiting := true, calls.Length := 0
            SearchWindow.DefineProp("_TakeLiveResults", {Call: (*) => session.Results := rows})
            SearchWindow.RerunSearch("b python")
            SearchWindow.LiveResultsArrived()
            eq("live results to come: waits", calls.Length, 1)
            SearchWindow.DefineProp("_TakeLiveResults", {Call: (*) => session.Results := live})
            SearchWindow.LiveResultsArrived()
            eq("its result arrived: runs", calls.Length "|" calls[2] "|" IsObject(SearchWindow._rerun), "2|run 2 shift|0")
            SearchWindow.DefineProp("_TakeLiveResults", {Call: (*) => session.Results := rows}), calls.Length := 0
            SearchWindow.RerunSearch("b python")
            waiting := false
            SearchWindow.LiveResultsArrived()
            eq("run ended without it: nothing runs", calls.Length "|" IsObject(SearchWindow._rerun), "1|0")
            waiting := true, calls.Length := 0
            SearchWindow.RerunSearch("b python")
            SearchWindow.Input.Value := "b pyt", waiting := false
            SearchWindow.DefineProp("_TakeLiveResults", {Call: (*) => session.Results := live})
            SearchWindow.LiveResultsArrived()
            eq("typed over meanwhile: nothing runs", calls.Length "|" IsObject(SearchWindow._rerun), "1|0")
            visible := false
            rows := [], calls.Length := 0
            SearchWindow.RerunSearch("gone")
            eq("no results: nothing runs", calls.Length, 1)
            ; Enter on a history row: RerunSearch, nothing recorded for "hs py"
            SearchWindow.DefineProp("_Execute", saved["_Execute"])
            SearchWindow.DefineProp("RerunSearch", {Call: (this, text, modifier := "") => calls.Push("rerun " text " " modifier)})
            Knowledge.History := ["b python"], calls.Length := 0
            session.Mode := "results", session.Results := SearchHistoryProvider.Search(SearchQuery("hs py")), session.Selected := 1
            SearchWindow._Execute("alt")
            eq("Enter on a row: its search again", calls.Length "|" calls[1], "1|rerun b python alt")
            eq("Enter on a row: not recorded", Knowledge.History.Length "|" Knowledge.History[1], "1|b python")
        } finally {
            for name in names
                SearchWindow.DefineProp(name, saved[name])
            session.Mode := savedMode, session.Results := savedResults, session.Selected := savedSelected
            Knowledge.History := savedHistory, Knowledge.QueryPicks := savedQueryPicks, Knowledge.Runs := savedRuns, Knowledge._saveTimer := savedTimer
            SearchWindow.Input := savedInput, SearchWindow.RerunWaits := savedWaits, SearchWindow._rerun := ""
        }
    }

    ; Enter before a filter script's results for what is typed are there (#1016): it runs the first of them once they come, not the row
    ; of the text before; called off by typing on, moving the selection, closing; nothing runs when the script failed
    static EnterBeforeLiveResults() {
        eq := (n, a, e) => TestRunner.Equal("EnterBeforeLiveResults." n, a, e)
        names := ["_Execute", "IsVisible", "_Layout", "_Repaint", "_AfterResults", "ResetHover", "_NoteResults"], saved := Map()
        for name in names
            saved[name] := SearchWindow.GetOwnPropDesc(name)
        savedSearch := ProviderRegistry.GetOwnPropDesc("Search"), savedReader := SearchReader.GetOwnPropDesc("Changed")
        savedState := [SearchWindow.Session, SearchWindow.Input, SearchWindow.RerunWaits, ScriptFilter._session, ScriptFilter._last]
        row := (title, arg) => ResultItem(title, "", {Kind: "script", Arg: arg})
        old := [row("in 10 min", "set|10m"), row("other", "x")], fresh := [row("in 10 min: Tea", "set|10m Tea"), row("in 10 min", "set|10m")]
        ran := [], waiting := true, visible := true, listed := old
        try {
            for name in names
                SearchWindow.DefineProp(name, {Call: (*) => 0})
            SearchReader.DefineProp("Changed", {Call: (*) => 0})
            SearchWindow.DefineProp("_Execute", {Call: (this, modifier := "") => ran.Push(SearchWindow.SelectedItem().Arg (modifier != "" ? " " modifier : ""))})
            SearchWindow.DefineProp("IsVisible", {Call: (*) => visible})
            ProviderRegistry.DefineProp("Search", {Call: (*) => listed})
            SearchWindow.RerunWaits := () => waiting
            ScriptFilter._session := "Timer.ahk", ScriptFilter._last := Map("Timer.ahk", {Items: [], Error: "", Detail: ""})
            session := SearchWindow.Session := SearchSession(), SearchWindow.Input := {Value: ""}
            start := (text) => (ran := [], waiting := true, visible := true, listed := old, session.Mode := "results"
                , SearchWindow.Input.Value := text, session.StartSearch(text), session.SetResults(old))
            arrive := (rows) => (listed := rows, waiting := false, SearchWindow.LiveResultsArrived(), ran.Length ? ran[1] : "none")
            start("timer 10m Tea"), SearchWindow.Enter()
            eq("not the old row", ran.Length, 0)
            SearchWindow.LiveResultsArrived()                               ; (the script still runs)
            eq("still going: waits", ran.Length "|" IsObject(SearchWindow._enter), "0|1")
            eq("the first result of what is typed", arrive(fresh), "set|10m Tea")
            eq("once", (SearchWindow.LiveResultsArrived(), ran.Length), 1)
            start("timer 10m Tea"), SearchWindow.Enter("ctrl")
            eq("with its modifier", arrive(fresh), "set|10m Tea ctrl")
            start("timer 10m Tea"), waiting := false, SearchWindow.Enter()
            eq("results there: at once", ran.Length ? ran[1] : "none", "set|10m")
            start("timer 10m Tea"), SearchWindow.MoveSelection(1), SearchWindow.Enter()
            eq("a row chosen with the arrow keys: that one, at once", ran.Length ? ran[1] : "none", "x")
            start("timer 10m Tea"), SearchWindow.Enter(), SearchWindow.MoveSelection(1)
            eq("moved while waiting: nothing", arrive(fresh), "none")
            start("timer 10m Tea"), SearchWindow.Enter(), SearchWindow.Input.Value := "timer 10m Teapot"
            eq("typed on: nothing", arrive(fresh), "none")
            start("timer 10m Tea"), SearchWindow.Enter(), visible := false
            eq("closed: nothing", arrive(fresh), "none")
            start("timer "), SearchWindow.Enter()
            eq("only the keyword: nothing", arrive(fresh), "none")
            start("timer 10m Tea"), SearchWindow.Enter(), ScriptFilter._last["Timer.ahk"].Error := "failed"
            eq("the script failed: nothing", arrive(fresh), "none")
            ScriptFilter._last["Timer.ahk"].Error := ""
            start("timer 10m Tea"), SearchWindow.Enter()
            eq("no results: nothing", arrive([]), "none")
        } finally {
            for name in names
                SearchWindow.DefineProp(name, saved[name])
            ProviderRegistry.DefineProp("Search", savedSearch), SearchReader.DefineProp("Changed", savedReader)
            SearchWindow.Session := savedState[1], SearchWindow.Input := savedState[2], SearchWindow.RerunWaits := savedState[3]
            if (SearchWindow._repaintLater != "")
                SetTimer(SearchWindow._repaintLater, 0)
            ScriptFilter._session := savedState[4], ScriptFilter._last := savedState[5], SearchWindow._enter := ""
        }
    }

    ; Enter while the file search still waits for its answer: it ran the first result of the text before. Now the first one of what is typed;
    ; pressed again meanwhile (a held key repeats) it runs once; typed on or closed meanwhile: nothing
    static EnterDuringSearch() {
        eq := (n, a, e) => TestRunner.Equal("EnterDuringSearch." n, a, e)
        names := ["_Execute", "IsVisible", "_Layout", "_Repaint", "_AfterResults", "ResetHover", "_NoteResults"], saved := Map()
        for name in names
            saved[name] := SearchWindow.GetOwnPropDesc(name)
        savedSearch := ProviderRegistry.GetOwnPropDesc("Search"), savedReader := SearchReader.GetOwnPropDesc("Changed")
        savedState := [SearchWindow.Session, SearchWindow.Input], ran := [], visible := true, slow := 0
        search(this, text, skip := "") {
            start := A_TickCount
            while (A_TickCount - start < slow)                              ; as Everything's wait: messages and timers go on
                Sleep(-1)
            return [ResultItem("1 " text, "", {Kind: "text", Arg: text}), ResultItem("2 " text, "", {Kind: "text", Arg: text " 2"})]
        }
        try {
            for name in names
                SearchWindow.DefineProp(name, {Call: (*) => 0})
            SearchReader.DefineProp("Changed", {Call: (*) => 0})
            SearchWindow.DefineProp("_Execute", {Call: (this, modifier := "") => (ran.Push(SearchWindow.SelectedItem().Arg), visible := false)})
            SearchWindow.DefineProp("IsVisible", {Call: (*) => visible})
            ProviderRegistry.DefineProp("Search", {Call: search})
            session := SearchWindow.Session := SearchSession(), SearchWindow.Input := {Value: ""}
            ; "bud" is listed, then "budget" is typed; its search takes 200 ms, and do(after 60 ms) comes in the middle of it
            during(do) {
                slow := 0, visible := true, ran := [], SearchWindow.Input.Value := "bud", SearchWindow._RunSearch()
                slow := 200, SearchWindow.Input.Value := "budget", SetTimer(do, -60), SearchWindow._RunSearch(), Sleep(300)
                return ran.Length "|" (ran.Length ? ran[1] : "")
            }
            eq("the first result of what is typed", during(() => SearchWindow.Enter()), "1|budget")
            eq("pressed twice: once", during(() => (SetTimer(() => SearchWindow.Enter(), -40), SearchWindow.Enter())), "1|budget")
            eq("typed on meanwhile: nothing", during(() => (SetTimer(() => SearchWindow.Input.Value := "budgets", -40), SearchWindow.Enter())), "0|")
            eq("closed meanwhile: nothing", during(() => (SetTimer(() => visible := false, -40), SearchWindow.Enter())), "0|")
            slow := 0, visible := true, ran := [], SearchWindow.Input.Value := "budget", SearchWindow._RunSearch(), SearchWindow.MoveSelection(1), SearchWindow.Enter()
            eq("a row chosen", ran[1], "budget 2")
        } finally {
            for name in names
                SearchWindow.DefineProp(name, saved[name])
            ProviderRegistry.DefineProp("Search", savedSearch), SearchReader.DefineProp("Changed", savedReader)
            SearchWindow.Session := savedState[1], SearchWindow.Input := savedState[2], SearchWindow._enter := ""
            if (SearchWindow._repaintLater != "")
                SetTimer(SearchWindow._repaintLater, 0)
        }
    }

    ; Kept open while a menu shows, and no longer after it, also when showing it failed (the window then never hid on focus loss again)
    static KeepOpenFor() {
        eq := (n, a, e) => TestRunner.Equal("KeepOpenFor." n, a, e)
        eq("meanwhile, and the result", SearchWindow._KeepOpenFor(() => "open " SearchWindow._keepOpen), "open 1")
        eq("after it", SearchWindow._keepOpen, false)
        failed := ""
        try SearchWindow._KeepOpenFor(() => Error.Prototype.NoSuchMethod())
        catch as e
            failed := Type(e)
        eq("the error comes through", failed != "", true)
        eq("after an error", SearchWindow._keepOpen, false)
    }

    ; Hiding to run something allows the started program to take the focus (AllowSetForegroundWindow) while the search window is still in the
    ; foreground; other reasons (Esc, the hotkey...) don't, and nothing happens when the window is already hidden
    static HideAllowsForeground() {
        eq := (n, a, e) => TestRunner.Equal("HideAllowsForeground." n, a, e)
        saved := {Gui: SearchWindow.Gui, Input: SearchWindow.Input, Last: SearchWindow.Session.Last, LastArea: SearchWindow.LastArea
            , HiddenAt: SearchWindow.HiddenAt, Fade: AppSettings.Appearance["Fade"]}
        savedAllow := SearchWindow.GetOwnPropDesc("_AllowForeground"), savedPrepare := SearchWindow.GetOwnPropDesc("_PrepareLater")
        allowed := 0
        SearchWindow.DefineProp("_AllowForeground", {Call: (*) => allowed++})
        SearchWindow.DefineProp("_PrepareLater", {Call: (*) => 0})
        AppSettings.Appearance["Fade"] := false
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200")
        try {
            g.Show("NoActivate w220 h40")
            SearchWindow.Hide("Esc")
            eq("Esc", allowed "|" SearchWindow.IsVisible(), "0|0")
            g.Show("NoActivate w220 h40")
            SearchWindow.Hide("run")
            eq("run", allowed "|" SearchWindow.IsVisible(), "1|0")
            SearchWindow.Hide("run")
            eq("already hidden", allowed, 1)
        } finally {
            SearchWindow.DefineProp("_AllowForeground", savedAllow), SearchWindow.DefineProp("_PrepareLater", savedPrepare)
            AppSettings.Appearance["Fade"] := saved.Fade
            SearchWindow.Gui := saved.Gui, SearchWindow.Input := saved.Input, SearchWindow.Session.Last := saved.Last
            SearchWindow.LastArea := saved.LastArea, SearchWindow.HiddenAt := saved.HiddenAt
            g.Destroy()
        }
    }

    ; Space with the caret at the start: the typed text switches to file search; Backspace at the start in file search mode: back to normal search; the text stays either way
    static FileModeKeys() {
        eq := (n, a, e) => TestRunner.Equal("FileModeKeys." n, a, e)
        savedInput := SearchWindow.Input, savedGui := SearchWindow.Gui, savedSearch := SearchWindow.GetOwnPropDesc("_RunSearch")
        options := AppSettings.Feature("FileSearch"), savedOptions := [options["SpacePrefix"], options["Enabled"]]
        SearchWindow.DefineProp("_RunSearch", {Call: (*) => 0})
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200")
        hwnd := SearchWindow.Input.Hwnd
        caret := (start, end := "") => SendMessage(0xB1, start, end = "" ? start : end, hwnd)   ; EM_SETSEL
        key := (vk) => SearchKeys.OnKeyDown(vk, 0, 0x100, hwnd)
        SearchWindow.Session.Mode := "results", SearchWindow.Session.FileMode := false
        options["SpacePrefix"] := 1, options["Enabled"] := 1
        try {
            SearchWindow.Input.Value := "seismic", caret(7)
            eq("space at the end types a space", key(0x20) "|" SearchWindow.Session.FileMode, "|0")
            caret(0, 3)
            eq("space with a selection types a space", key(0x20) "|" SearchWindow.Session.FileMode, "|0")
            caret(0)
            eq("space at the start enters file mode", key(0x20) "|" SearchWindow.Session.FileMode "|" SearchWindow.Input.Value, "0|1|seismic")
            caret(3)
            eq("backspace inside the text deletes", key(0x08) "|" SearchWindow.Session.FileMode, "|1")
            caret(0)
            eq("backspace at the start leaves file mode", key(0x08) "|" SearchWindow.Session.FileMode "|" SearchWindow.Input.Value, "0|0|seismic")
            caret(0)
            eq("backspace at the start in normal search", key(0x08) "|" SearchWindow.Session.FileMode, "|0")
            options["SpacePrefix"] := 0
            caret(0)
            eq("space prefix off", key(0x20) "|" SearchWindow.Session.FileMode, "|0")
            options["SpacePrefix"] := 1, SearchWindow.Input.Value := ""
            eq("empty box still enters file mode", key(0x20) "|" SearchWindow.Session.FileMode, "0|1")
            eq("backspace in the empty box leaves it", key(0x08) "|" SearchWindow.Session.FileMode, "0|0")
        } finally {
            SearchWindow.Session.FileMode := false
            options["SpacePrefix"] := savedOptions[1], options["Enabled"] := savedOptions[2]
            SearchWindow.DefineProp("_RunSearch", savedSearch)
            SearchWindow.Input := savedInput, SearchWindow.Gui := savedGui
            g.Destroy()
        }
    }

    ; AltGr reaches Windows as Ctrl+Alt: AltGr+3 (# on French AZERTY) and AltGr+8 (\) are typed, not run as Ctrl+3 / Ctrl+8 (AHK forum);
    ; Ctrl alone still runs row N, AltGr+E (€) doesn't edit the file
    static AltGrKeys() {
        eq := (n, a, e) => TestRunner.Equal("AltGrKeys." n, a, e)
        eq("ctrl alone", SearchKeys.CtrlShortcut(true, false), true)
        eq("ctrl + alt (AltGr)", SearchKeys.CtrlShortcut(true, true), false)
        eq("no ctrl", SearchKeys.CtrlShortcut(false, false), false)
        savedInput := SearchWindow.Input, savedGui := SearchWindow.Gui, savedState := SearchKeys.KeyState
        savedRow := SearchWindow.GetOwnPropDesc("_RunVisibleRow"), savedEdit := SearchWindow.GetOwnPropDesc("_EditFileSelected")
        ran := []
        SearchWindow.DefineProp("_RunVisibleRow", {Call: (this, n) => ran.Push("row " n)})
        SearchWindow.DefineProp("_EditFileSelected", {Call: (*) => ran.Push("edit")})
        down := Map()
        SearchKeys.KeyState := (name) => down.Has(name)
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200")
        hwnd := SearchWindow.Input.Hwnd
        key := (vk) => SearchKeys.OnKeyDown(vk, 0, 0x100, hwnd)
        try {
            down := Map("Ctrl", 1), SearchKeys.KeyState := (name) => down.Has(name)
            eq("Ctrl+3 runs row 3", key(0x33) "|" TextTools.JoinList(ran, ","), "0|row 3")
            ran.Length := 0
            down := Map("Ctrl", 1, "Alt", 1), SearchKeys.KeyState := (name) => down.Has(name)
            eq("AltGr+3 is typed", key(0x33) "|" ran.Length, "|0")
            eq("AltGr+8 is typed", key(0x38) "|" ran.Length, "|0")
            eq("AltGr+E is typed", key(0x45) "|" ran.Length, "|0")
        } finally {
            SearchKeys.KeyState := savedState
            SearchWindow.DefineProp("_RunVisibleRow", savedRow), SearchWindow.DefineProp("_EditFileSelected", savedEdit)
            SearchWindow.Input := savedInput, SearchWindow.Gui := savedGui
            g.Destroy()
        }
    }

    ; Tab: completes by default; with TabKey = "Next" it moves to the next result (wrapping), Shift+Tab to the previous
    static TabKey() {
        eq := (n, a, e) => TestRunner.Equal("TabKey." n, a, e)
        eq("default complete", AppSettings.Defaults()["Keyboard"]["TabKey"], "Complete")
        saved := {Input: SearchWindow.Input, Gui: SearchWindow.Gui, Results: SearchWindow.Session.Results, Selected: SearchWindow.Session.Selected
            , Offset: SearchWindow.Session.Offset, Mode: SearchWindow.Session.Mode, TabKey: AppSettings.Keyboard["TabKey"]}
        savedSearch := SearchWindow.GetOwnPropDesc("_RunSearch"), savedRepaint := SearchWindow.GetOwnPropDesc("_Repaint")
        SearchWindow.DefineProp("_RunSearch", {Call: (*) => 0}), SearchWindow.DefineProp("_Repaint", {Call: (*) => 0})
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200")
        hwnd := SearchWindow.Input.Hwnd
        tab := () => SearchKeys.OnKeyDown(0x09, 0, 0x100, hwnd)
        try {
            SearchWindow.Session.Mode := "results", SearchWindow.Session.Offset := 0
            SearchWindow.Session.Results := [ResultItem("Notepad"), ResultItem("Notes"), ResultItem("Notion")], SearchWindow.Session.Selected := 1
            SearchWindow.Input.Value := "no"
            AppSettings.Keyboard["TabKey"] := "Complete"
            eq("complete: handled", tab(), 0)
            eq("complete: fills in the name", SearchWindow.Input.Value "|" SearchWindow.Session.Selected, "Notepad|1")
            AppSettings.Keyboard["TabKey"] := "Next", SearchWindow.Input.Value := "no"
            tab()
            eq("next: second result", SearchWindow.Session.Selected "|" SearchWindow.Input.Value, "2|no")
            tab()
            eq("next: third result", SearchWindow.Session.Selected, 3)
            tab()
            eq("next: wraps to the first", SearchWindow.Session.Selected, 1)
            SearchWindow.MoveSelection(-1, true)                            ; what Shift+Tab does
            eq("previous: wraps to the last", SearchWindow.Session.Selected, 3)
            SearchWindow.MoveSelection(1)
            eq("down arrow still stops at the last", SearchWindow.Session.Selected, 3)
            SearchWindow.Session.Results := []
            eq("next: no results", tab() "|" SearchWindow.Session.Selected, "0|3")
            ; The cheat sheet / tip for Tab follows the setting
            savedLang := I18n.Lang
            I18n.Init("en")
            keyOf(id) {
                for item in HelpProvider.Items()
                    if (item.Id = id)
                        return item.Key "|" item.Text
                return ""
            }
            eq("tip in next mode", keyOf("Tab"), "Tab / Shift+Tab|next / previous result; Ctrl+Tab autocompletes")
            AppSettings.Keyboard["TabKey"] := "Complete"
            eq("tip in complete mode", keyOf("Tab"), "Tab|" I18n.T("Help.Tab.Text"))
            I18n.Init(savedLang)
        } finally {
            AppSettings.Keyboard["TabKey"] := saved.TabKey
            SearchWindow.DefineProp("_RunSearch", savedSearch), SearchWindow.DefineProp("_Repaint", savedRepaint)
            SearchWindow.Input := saved.Input, SearchWindow.Gui := saved.Gui, SearchWindow.Session.Results := saved.Results
            SearchWindow.Session.Selected := saved.Selected, SearchWindow.Session.Offset := saved.Offset, SearchWindow.Session.Mode := saved.Mode
            g.Destroy()
        }
    }

    ; A click on a result selects it; with Window.SingleClick (#668) it runs it as Enter does, but not the release after a drag.
    ; The ListView's own selection of the clicked row is cleared (#744: a row painted without ALTRun's drawing showed it as a light gray bar)
    static SingleClick() {
        eq := (n, a, e) => TestRunner.Equal("SingleClick." n, a, e)
        saved := {Input: SearchWindow.Input, List: SearchWindow.List, Gui: SearchWindow.Gui, Results: SearchWindow.Session.Results, Selected: SearchWindow.Session.Selected
            , Offset: SearchWindow.Session.Offset, Mode: SearchWindow.Session.Mode, Option: AppSettings.Window["SingleClick"], Drag: SearchWindow._dragTick}
        savedExecute := SearchWindow.GetOwnPropDesc("_Execute"), savedRepaint := SearchWindow.GetOwnPropDesc("_Repaint")
        ran := {Count: 0}
        SearchWindow.DefineProp("_Execute", {Call: (*) => ran.Count++}), SearchWindow.DefineProp("_Repaint", {Call: (*) => 0})
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200"), SearchWindow.List := g.AddListView("w200 r3", ["Title"])
        listState := (row) => SendMessage(0x102C, row - 1, 0x3, SearchWindow.List.Hwnd)   ; LVM_GETITEMSTATE: LVIS_FOCUSED | LVIS_SELECTED
        try {
            Loop 3
                SearchWindow.List.Add("", "")
            SearchWindow.Session.Mode := "results", SearchWindow.Session.Offset := 0
            SearchWindow.Session.Results := [ResultItem("Notepad"), ResultItem("Notes"), ResultItem("Notion")], SearchWindow.Session.Selected := 1
            eq("off by default", AppSettings.Defaults()["Window"]["SingleClick"], 0)
            AppSettings.Window["SingleClick"] := 0
            SearchWindow.List.Modify(2, "Select Focus")                     ; as the ListView does by itself under the mouse
            eq("the list selected the row itself", listState(2), 3)
            SearchWindow._OnRowClick(2)
            eq("off: selects only", SearchWindow.Session.Selected "|" ran.Count, "2|0")
            eq("the list's own selection is cleared", listState(2), 0)
            AppSettings.Window["SingleClick"] := 1
            SearchWindow._OnRowClick(3)
            eq("on: selects and runs", SearchWindow.Session.Selected "|" ran.Count, "3|1")
            SearchWindow._OnRowClick(0)
            eq("on: below the rows, nothing runs", ran.Count, 1)
            SearchWindow._dragTick := A_TickCount                           ; a result was just dragged out: its release isn't a click
            SearchWindow._OnRowClick(1)
            eq("on: not right after a drag", SearchWindow.Session.Selected "|" ran.Count, "1|1")
        } finally {
            AppSettings.Window["SingleClick"] := saved.Option, SearchWindow._dragTick := saved.Drag
            SearchWindow.DefineProp("_Execute", savedExecute), SearchWindow.DefineProp("_Repaint", savedRepaint)
            SearchWindow.Input := saved.Input, SearchWindow.List := saved.List, SearchWindow.Gui := saved.Gui, SearchWindow.Session.Results := saved.Results
            SearchWindow.Session.Selected := saved.Selected, SearchWindow.Session.Offset := saved.Offset, SearchWindow.Session.Mode := saved.Mode
            g.Destroy()
        }
    }

    ; Hover (#1007): the row under the pointer is lit once the mouse really moves; the selection stays. Not while a button is held
    ; (dragging), not when the list scrolled or the pointer left it. Windows' WM_MOUSEMOVE without a move (shown under the pointer,
    ; rows changed) lights nothing: the cursor position is compared (_CursorPos, faked here)
    static HoverRow() {
        eq := (n, a, e) => TestRunner.Equal("HoverRow." n, a, e)
        saved := {Input: SearchWindow.Input, List: SearchWindow.List, Gui: SearchWindow.Gui, Results: SearchWindow.Session.Results, Selected: SearchWindow.Session.Selected
            , Offset: SearchWindow.Session.Offset, Mode: SearchWindow.Session.Mode, Hover: SearchWindow.HoverIndex}
        savedCursor := SearchWindow.GetOwnPropDesc("_CursorPos")
        cursor := {Pos: "100,100"}
        SearchWindow.DefineProp("_CursorPos", {Call: (*) => cursor.Pos})
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200"), SearchWindow.List := g.AddListView("w200 r4", ["Title"])
        hwnd := SearchWindow.List.Hwnd
        at(row) {                                                           ; lParam of a point in the middle of a row (1-based)
            rect := Buffer(16, 0)
            SendMessage(0x100E, row - 1, rect.Ptr, hwnd)                    ; LVM_GETITEMRECT
            x := (NumGet(rect, 0, "Int") + NumGet(rect, 8, "Int")) // 2, y := (NumGet(rect, 4, "Int") + NumGet(rect, 12, "Int")) // 2
            return (y << 16) | x
        }
        move := (row, pos, buttons := 0) => (cursor.Pos := pos, SearchWindow._OnMouseMove(buttons, at(row), 0x200, hwnd), SearchWindow.HoverIndex)
        try {
            Loop 4
                SearchWindow.List.Add("", "")
            SearchWindow.Session.Mode := "results", SearchWindow.Session.Offset := 0
            SearchWindow.Session.Results := [ResultItem("Notepad"), ResultItem("Notes"), ResultItem("Notion")], SearchWindow.Session.Selected := 1
            SearchWindow.ResetHover()
            eq("shown under the pointer: nothing lit until it moves", move(2, "100,100"), 0)
            eq("moved: the row under it", move(2, "100,140") "|" SearchWindow.IsHovered(2) "|" SearchWindow.Session.Selected, "2|1|1")
            eq("another row", move(3, "100,160"), 3)
            eq("a button held (dragging): unchanged", move(1, "100,120", 0x1), 3)
            eq("below the rows: none", move(4, "100,180"), 0)
            move(2, "100,141")
            SearchWindow.Session.Selected := 3
            eq("the keyboard moved the selection: the lit row stays", SearchWindow.HoverIndex "|" SearchWindow.IsHovered(2), "2|1")
            eq("the selection isn't the lit row", SearchWindow.IsHovered(3), false)
            SearchWindow.Session.Offset := 1
            eq("scrolled: not lit (another result is under the pointer now)", SearchWindow.IsHovered(2), false)
            eq("moved again: the result under it", move(1, "100,142"), 2)
            SearchWindow.Session.Offset := 0
            SearchWindow._OnMouseLeave(0, 0, 0x2A3, hwnd)
            eq("the pointer left the list", SearchWindow.HoverIndex, 0)
            move(2, "100,150"), SearchWindow.ResetHover()
            eq("new results / hidden: none, the pointer counts as not moved", SearchWindow.HoverIndex "|" move(3, "100,150"), "0|0")
            eq("another window's message: ignored", (cursor.Pos := "1,1", SearchWindow._OnMouseMove(0, at(2), 0x200, SearchWindow.Input.Hwnd), SearchWindow.HoverIndex), 0)
            eq("hover color: 40% toward the selection", Format("{:06X}|{:06X}", ResultRows.Blend(0xFFFFFF, 0x000000, 0.4), ResultRows.Blend(0x102030, 0x405060, 0.5)), "999999|283848")
        } finally {
            SearchWindow.DefineProp("_CursorPos", savedCursor), SearchWindow.HoverIndex := saved.Hover, SearchWindow._hoverTracking := false
            SearchWindow.Input := saved.Input, SearchWindow.List := saved.List, SearchWindow.Gui := saved.Gui, SearchWindow.Session.Results := saved.Results
            SearchWindow.Session.Selected := saved.Selected, SearchWindow.Session.Offset := saved.Offset, SearchWindow.Session.Mode := saved.Mode
            g.Destroy()
        }
    }

    ; While ALTRun shows a system dialog, keys reach the search box through its window procedure (subclass),
    ; not OnMessage. A sent WM_KEYDOWN is not monitored either, so it stands in for the modal loop here
    static SystemDialogKeys() {
        eq := (n, a, e) => TestRunner.Equal("SystemDialogKeys." n, a, e)
        saved := {Input: SearchWindow.Input, List: SearchWindow.List, Gui: SearchWindow.Gui, Results: SearchWindow.Session.Results
            , Selected: SearchWindow.Session.Selected, Offset: SearchWindow.Session.Offset, Mode: SearchWindow.Session.Mode, TabKey: AppSettings.Keyboard["TabKey"]}
        savedSearch := SearchWindow.GetOwnPropDesc("_RunSearch"), savedRepaint := SearchWindow.GetOwnPropDesc("_Repaint")
        SearchWindow.DefineProp("_RunSearch", {Call: (*) => 0}), SearchWindow.DefineProp("_Repaint", {Call: (*) => 0})
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200"), SearchWindow.List := g.AddListView("w200 r3", ["Title"])
        hwnd := SearchWindow.Input.Hwnd
        tab := () => SendMessage(0x100, 0x09, 0, hwnd)                       ; WM_KEYDOWN Tab
        try {
            eq("no system dialog open", SearchKeys.InSystemDialog(), 0)
            found := 0
            SetTimer(() => (found := SearchKeys.InSystemDialog(), found && WinClose("ahk_id " found)), -300)
            MsgBox("SystemDialogKeys", , "T3")                              ; closed by the timer above (or after 3 s)
            eq("finds an open MsgBox", found != 0, true)
            SearchWindow.Session.Mode := "results", SearchWindow.Session.Offset := 0, SearchWindow.Input.Value := "no"
            SearchWindow.Session.Results := [ResultItem("Notepad"), ResultItem("Notes"), ResultItem("Notion")], SearchWindow.Session.Selected := 1
            AppSettings.Keyboard["TabKey"] := "Next"
            tab()
            eq("not hooked: the key is lost", SearchWindow.Session.Selected, 1)
            SearchKeys.Hook()
            eq("hooked: handled", tab(), 0)
            eq("hooked: next result", SearchWindow.Session.Selected, 2)
            eq("its WM_CHAR is swallowed", SendMessage(0x102, 0x09, 0, hwnd) "|" SearchKeys._swallowChar, "0|0")
            SendMessage(0x100, 0x26, 0, SearchWindow.List.Hwnd)              ; ↑ with the list focused
            eq("list: previous result", SearchWindow.Session.Selected, 1)
            SearchKeys._seen := true                                        ; OnMessage already handled this one
            tab()
            eq("seen by OnMessage: not handled twice", SearchWindow.Session.Selected "|" SearchKeys._seen, "1|0")
            SendMessage(0x100, 0x41, 0, hwnd)                               ; A: not a search window key
            eq("other keys go on to the box", SearchKeys._swallowChar, 0)
            SearchKeys.Unhook()
            tab()
            eq("unhooked", SearchWindow.Session.Selected "|" SearchKeys._hooked, "1|0")
        } finally {
            SearchKeys.Unhook()
            AppSettings.Keyboard["TabKey"] := saved.TabKey
            SearchWindow.DefineProp("_RunSearch", savedSearch), SearchWindow.DefineProp("_Repaint", savedRepaint)
            SearchWindow.Input := saved.Input, SearchWindow.List := saved.List, SearchWindow.Gui := saved.Gui, SearchWindow.Session.Results := saved.Results
            SearchWindow.Session.Selected := saved.Selected, SearchWindow.Session.Offset := saved.Offset, SearchWindow.Session.Mode := saved.Mode
            g.Destroy()
        }
    }

    ; Bottom status bar: the tip / state on the left, the selected result's Enter action on the right; the window height includes it; → ignores auto-repeat
    static StatusBar() {
        eq := (n, a, e) => TestRunner.Equal("StatusBar." n, a, e)
        eq("on by default", AppSettings.Defaults()["Window"]["StatusBar"], 1)
        fileItem := ResultItem("Notepad", "", {Kind: "file", Arg: "C:\Windows\notepad.exe"})
        eq("file: open", SearchStatusBar.EnterTitle(fileItem), "Open")
        eq("folder: open", SearchStatusBar.EnterTitle(ResultItem("Docs", "", {Kind: "folder"})), "Open")
        eq("url: open", SearchStatusBar.EnterTitle(ResultItem("Web", "", {Kind: "url"})), "Open")
        eq("text: copy", SearchStatusBar.EnterTitle(ResultItem("42", "", {Kind: "text"})), "Copy")
        eq("text with its own action: paste", SearchStatusBar.EnterTitle(ResultItem("snippet", "", {Kind: "text", OnRun: (*) => 0})), "Paste")
        eq("command: run", SearchStatusBar.EnterTitle(ResultItem("Lock", "", {OnRun: (*) => 0})), "Run")
        eq("own name", SearchStatusBar.EnterTitle(ResultItem("img", "", {Kind: "text", OnRun: (*) => 0, RunTitle: "Paste Image"})), "Paste Image")
        eq("hint row: complete", SearchStatusBar.EnterTitle(ResultItem("g", "", {Valid: false, AutoComplete: "g "})), "Complete")
        eq("hint row without completion", SearchStatusBar.EnterTitle(ResultItem("x", "", {Valid: false})), "")

        saved := {Input: SearchWindow.Input, Gui: SearchWindow.Gui, Results: SearchWindow.Session.Results, Selected: SearchWindow.Session.Selected
            , Mode: SearchWindow.Session.Mode, FileMode: SearchWindow.Session.FileMode, Tip: SearchWindow._tip, Status: SearchStatusBar.Height}
        savedOpen := SearchWindow.GetOwnPropDesc("_OpenActions")
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200")
        try {
            SearchWindow.Session.Mode := "results", SearchWindow.Session.FileMode := false, SearchWindow._tip := "Tip: ? cheat sheet"
            SearchWindow.Input.Value := "", SearchWindow.Session.Results := [], SearchWindow.Session.Selected := 0
            texts := SearchStatusBar.Texts()
            eq("empty box: the tip is in the box, not the status bar", texts.Left "|" texts.Enter "|" texts.Actions, "||0")
            SearchWindow.Input.Value := "note", SearchWindow.Session.Results := [fileItem, ResultItem("b")], SearchWindow.Session.Selected := 1
            texts := SearchStatusBar.Texts()
            eq("results: enter and actions", texts.Left "|" texts.Enter "|" texts.Actions, "|Open|1")
            parts := SearchStatusBar.Parts(texts), shown := ""
            for part in parts {
                keys := ""
                for key in part.Keys
                    keys .= (keys = "" ? "" : " ") key
                shown .= (shown = "" ? "" : " | ") part.Label " " keys
            }
            eq("two parts", shown, "Open ↵ | Actions →")
            ; A tip too long for the box ends with "…" (one character per unit here)
            eq("fit: short tip unchanged", SearchWindow.FitWidth("Tip: ? cheat sheet", 30, (t) => StrLen(t)), "Tip: ? cheat sheet")
            eq("fit: long tip shortened", SearchWindow.FitWidth("Tip: folder + name  search folders only", 20, (t) => StrLen(t)), "Tip: folder + name…")
            items := SearchWindow.MenuItems(), labels := ""
            for entry in items
                labels .= (IsObject(entry) ? StrSplit(entry[1], "`t")[1] : "-") ";"
            eq("menu", labels, "Preferences...;Shortcuts and Syntax;-;Rebuild Index;Check for Updates;-;Reload;Quit;")
            w := Win.Scale(700), pad := Win.Scale(16)                       ; the menu icon right of the box, inside the padding, a gap between them
            eq("menu icon size", SearchWindow.MenuIconSize(), Win.Scale(28))
            eq("menu icon at the right", SearchWindow.MenuIconX(w, pad) + SearchWindow.MenuIconSize(), w - pad)
            eq("box ends before the icon", SearchWindow.MenuIconX(w, pad) - (pad + SearchWindow.InputWidth(w, pad)), Win.Scale(10))
            ; the icon can be turned off (#747): on by default; without it the box reaches the right padding
            eq("menu icon on by default", AppSettings.Defaults()["Window"]["MenuIcon"], 1)
            eq("no icon: box to the right padding", pad + SearchWindow.InputWidth(w, pad, false), w - pad)
            savedIcon := AppSettings.Window.Get("MenuIcon", 1)
            AppSettings.Window["MenuIcon"] := 0
            eq("setting off", SearchWindow.ShowsMenuIcon(), false)
            AppSettings.Window["MenuIcon"] := savedIcon
            eq("setting back", SearchWindow.ShowsMenuIcon(), savedIcon ? true : false)
            SearchWindow.Session.FileMode := true, SearchWindow.Input.Value := ""
            eq("fileItem mode", SearchStatusBar.Texts().Left, I18n.T("Status.FileMode"))
            SearchWindow.Session.FileMode := false, SearchWindow.Session.Mode := "actions"
            texts := SearchStatusBar.Texts()
            eq("action panel", texts.Left "|" texts.Enter "|" texts.Actions, "Esc  Back|Run|0")
            SearchWindow.Session.Mode := "results"
            eq("mix colors", Format("{:06X}", SearchStatusBar.MixColor("FFFFFF", "000000", 0.5)), "808080")

            SearchStatusBar.Height := 0
            plain := SearchWindow._WindowHeight(3)
            SearchStatusBar.Height := 26
            eq("window height includes the status bar", SearchWindow._WindowHeight(3) - plain, 26)
            eq("no status bar without result rows", SearchWindow._WindowHeight(0) - SearchWindow._ContentHeight(0), 0)

            opened := {Count: 0}
            SearchWindow.DefineProp("_OpenActions", {Call: (*) => (opened.Count++, true)})
            hwnd := SearchWindow.Input.Hwnd
            SearchWindow.Input.Value := "note", SendMessage(0xB1, 4, 4, hwnd)   ; caret at the end
            SearchKeys.OnKeyDown(0x27, 0x40000000 | 1, 0x100, hwnd)          ; auto-repeat from holding →
            eq("held right arrow does not open actions", opened.Count, 0)
            SearchKeys.OnKeyDown(0x27, 1, 0x100, hwnd)                       ; a fresh →
            eq("fresh right arrow opens actions", opened.Count, 1)
            SearchWindow.Input.Value := "1250+500", SendMessage(0xB1, 0, -1, hwnd)   ; the restored last search: all selected
            eq("right arrow on selected text: no actions", (SearchKeys.OnKeyDown(0x27, 1, 0x100, hwnd), opened.Count), 1)
            SendMessage(0xB1, 8, 8, hwnd)                                     ; the Edit handles → itself: deselects and moves the caret to the end
            eq("right arrow again opens actions", (SearchKeys.OnKeyDown(0x27, 1, 0x100, hwnd), opened.Count), 2)
        } finally {
            SearchWindow.DefineProp("_OpenActions", savedOpen)
            SearchWindow.Input := saved.Input, SearchWindow.Gui := saved.Gui, SearchWindow.Session.Results := saved.Results, SearchWindow.Session.Selected := saved.Selected
            SearchWindow.Session.Mode := saved.Mode, SearchWindow.Session.FileMode := saved.FileMode, SearchWindow._tip := saved.Tip, SearchStatusBar.Height := saved.Status
            g.Destroy()
        }
    }

    ; At the narrowest window (450 px) the two parts on the right fit with room to spare, in every language
    static StatusBarFit() {
        savedLang := I18n.Lang, savedGdi := ResultRows.Gdi.Clone()
        ResultRows.CreateGdi()
        pad := Win.Scale(ThemeManager.Get("Padding"))
        try {
            for language in I18n.Languages() {
                I18n.Init(language[1])
                parts := SearchStatusBar.Parts({Enter: I18n.T("Status.Open"), Actions: 1})
                used := SearchStatusBar.PartsWidth(parts) + 2 * pad + Win.Scale(100)                         ; both paddings + room for the mode on the left
                TestRunner.True("StatusBarFit." language[1] " (" used " of " Win.Scale(PreferencesWindow.MinWindowWidth) ")", used <= Win.Scale(PreferencesWindow.MinWindowWidth))
            }
        } finally {
            I18n.Init(savedLang)
            ResultRows.Gdi := savedGdi
        }
    }

    ; Characters typed while the window is showing: added to the search box afterwards; Enter runs after the search, Esc closes
    ; The empty search box prepared after hiding: no search needed when showing; not used once the box changed or it was used once; the refresh after showing swaps in only when the results changed
    static ShowPrepared() {
        eq := (n, a, e) => TestRunner.Equal("ShowPrepared." n, a, e)
        savedInput := SearchWindow.Input, savedGui := SearchWindow.Gui, savedSearch := SearchWindow.GetOwnPropDesc("_RunSearch")
        saved := [SearchWindow.Session.Mode, SearchWindow.Session.FileMode, SearchWindow._prepared]
        searches := {Count: 0}
        SearchWindow.DefineProp("_RunSearch", {Call: (*) => searches.Count++})
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200")
        try {
            SearchWindow.Input.Value := "abc", SearchWindow.Session.Mode := "actions", SearchWindow.Session.FileMode := true
            SearchWindow.PrepareEmpty()                                     ; the window is hidden: clear the box and search once
            eq("prepared", SearchWindow.IsPrepared() "|" SearchWindow.Input.Value "|" SearchWindow.Session.Mode "|" SearchWindow.Session.FileMode "|" searches.Count, "1||results|0|1")
            SearchWindow.Input.Value := "x"
            eq("input changed", SearchWindow.IsPrepared(), false)
            SearchWindow.Input.Value := "", SearchWindow.Session.FileMode := true
            eq("file mode", SearchWindow.IsPrepared(), false)
            SearchWindow.Session.FileMode := false, SearchWindow._prepared := false
            eq("used", SearchWindow.IsPrepared(), false)
            g.Show("Hide"), g.Show("NoActivate")
            searches.Count := 0, SearchWindow.PrepareEmpty()
            eq("visible: not prepared", SearchWindow.IsPrepared() "|" searches.Count, "0|0")
            a := [ResultItem("Notepad", "C:\Windows\notepad.exe"), ResultItem("Paint", "mspaint.exe")]
            b := [ResultItem("Notepad", "C:\Windows\notepad.exe"), ResultItem("Paint", "mspaint.exe")]
            eq("same results", SearchWindow.SameResults(a, b), true)
            b[2] := ResultItem("Paint 3D", "mspaint.exe")
            eq("changed title", SearchWindow.SameResults(a, b), false)
            eq("changed count", SearchWindow.SameResults(a, [a[1]]), false)
        } finally {
            SearchWindow.Session.Mode := saved[1], SearchWindow.Session.FileMode := saved[2], SearchWindow._prepared := saved[3]
            SearchWindow.DefineProp("_RunSearch", savedSearch)
            SearchWindow.Input := savedInput, SearchWindow.Gui := savedGui
            g.Destroy()
        }
    }

    ; Restoring the last search when shown: files aren't searched first (the window shows at once), then a full search after showing selects last time's row; not once typing has started
    static RestoreQuick() {
        eq := (n, a, e) => TestRunner.Equal("RestoreQuick." n, a, e)
        saved := Map()
        for name in ["SetResults", "MoveSelection"]
            saved[name] := SearchWindow.GetOwnPropDesc(name)
        savedRegistry := ProviderRegistry.GetOwnPropDesc("Search")
        savedInput := SearchWindow.Input, savedGui := SearchWindow.Gui, savedTimer := SearchWindow._searchTimer
        savedState := [SearchWindow.Session.Mode, SearchWindow.Session.FileMode, SearchWindow.Session.Results, SearchWindow.Session.Selected]
        calls := []
        ProviderRegistry.DefineProp("Search", {Call: (this, text, skip := "") => (calls.Push((skip = FileSearchProvider ? "quick " : "full ") text)
            , [ResultItem("A", "a"), ResultItem("B", "b"), ResultItem("C", "c")])})
        SearchWindow.DefineProp("SetResults", {Call: (this, results) => (SearchWindow.Session.Results := results, SearchWindow.Session.Selected := results.Length ? 1 : 0)})
        SearchWindow.DefineProp("MoveSelection", {Call: (this, delta) => SearchWindow.Session.Selected += delta})
        searches := {Count: 0}
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200")
        try {
            SearchWindow.Session.Mode := "results", SearchWindow.Session.FileMode := false
            SearchWindow._ShowQuickResults("rep")
            eq("quick search, no files", calls.Length = 1 && calls[1] = "quick rep", true)
            eq("text restored", SearchWindow.Input.Value, "rep")
            SearchWindow._searchTimer := () => searches.Count++
            SearchWindow._OnInputChange()                                   ; a Change caused by the text filled in by the program: no extra search
            Sleep(30)
            eq("own text change ignored", searches.Count, 0)
            g.Show("NoActivate")
            SearchWindow._FinishRestore(SearchWindow.Session.Request, {Text: "rep", Selected: 3})
            eq("full search after showing", calls.Length = 2 && calls[2] = "full rep", true)
            eq("last row selected", SearchWindow.Session.Selected, 3)
            eq("quiet text cleared", SearchWindow._quietText, "")
            SearchWindow._ShowQuickResults("rep")
            request := SearchWindow.Session.Request
            SearchWindow._quietText := "", SearchWindow.Input.Value := "repo"   ; typed right after showing
            SearchWindow._FinishRestore(request, {Text: "rep", Selected: 3})
            eq("typed: no full search for the old text", calls.Length, 3)
            SearchWindow.Session.FileMode := true
            SearchWindow._ShowQuickResults("plan")
            eq("file mode: nothing until the full search", SearchWindow.Session.Results.Length "|" calls.Length, "0|3")
        } finally {
            for name, desc in saved
                SearchWindow.DefineProp(name, desc)
            ProviderRegistry.DefineProp("Search", savedRegistry)
            SearchWindow.Session.Mode := savedState[1], SearchWindow.Session.FileMode := savedState[2], SearchWindow.Session.Results := savedState[3], SearchWindow.Session.Selected := savedState[4]
            SearchWindow.Input := savedInput, SearchWindow.Gui := savedGui, SearchWindow._searchTimer := savedTimer, SearchWindow._quietText := ""
            g.Destroy()
        }
    }

    static TypeAhead() {
        eq := (n, a, e) => TestRunner.Equal("TypeAhead." n, a, e)
        saved := Map()
        for name in ["_RunSearch", "_Execute", "Hide", "IsVisible"]
            saved[name] := SearchWindow.GetOwnPropDesc(name)
        savedInput := SearchWindow.Input, savedGui := SearchWindow.Gui
        options := AppSettings.Feature("FileSearch"), savedOptions := [options["SpacePrefix"], options["Enabled"]]
        calls := {Text: ""}
        savedText := SearchWindow.Session.ResultsText
        SearchWindow.DefineProp("IsVisible", {Call: (*) => true})
        SearchWindow.DefineProp("_RunSearch", {Call: (*) => (SearchWindow.Session.ResultsText := SearchWindow.Input.Value, calls.Text .= "search:" SearchWindow.Input.Value ";")})
        SearchWindow.DefineProp("_Execute", {Call: (this, modifier := "") => calls.Text .= "run:" modifier ";"})
        SearchWindow.DefineProp("Hide", {Call: (*) => calls.Text .= "hide;"})
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200")
        hwnd := SearchWindow.Input.Hwnd
        apply := (text, key := "", modifier := "") => (calls.Text := "", SearchWindow._ApplyTypeAhead({Text: text, Key: key, Modifier: modifier}), calls.Text)
        SearchWindow.Session.Mode := "results", SearchWindow.Session.FileMode := false, SearchWindow.Session.Chosen := false
        options["SpacePrefix"] := 1, options["Enabled"] := 1
        try {
            SearchWindow.Input.Value := ""
            eq("nothing typed", apply(""), "")
            eq("text typed", apply("note") "|" SearchWindow.Input.Value, "search:note;|note")
            SendMessage(0xB1, 0, -1, hwnd)                                  ; the restored last search is all selected
            eq("replaces selected text", apply("calc") "|" SearchWindow.Input.Value, "search:calc;|calc")
            SendMessage(0xB1, 4, 4, hwnd)
            eq("appends at the caret", apply("s") "|" SearchWindow.Input.Value, "search:calcs;|calcs")
            eq("enter runs the first result", apply("", "Enter"), "run:;")
            SearchWindow.Input.Value := "calcs2"
            eq("enter before the last character is searched: searched first", apply("", "Enter"), "search:calcs2;run:;")
            SearchWindow.Input.Value := ""
            eq("text then ctrl+enter", apply("vsc", "NumpadEnter", "ctrl"), "search:vsc;run:ctrl;")
            eq("escape hides", apply("x", "Escape"), "hide;")
            SearchWindow.Input.Value := ""
            eq("leading space enters file mode", apply(" seismic") "|" SearchWindow.Session.FileMode "|" SearchWindow.Input.Value, "search:seismic;|1|seismic")
            SearchWindow.Session.FileMode := false, options["SpacePrefix"] := 0, SearchWindow.Input.Value := ""
            eq("space prefix off", apply(" a") "|" SearchWindow.Session.FileMode, "search: a;|0")
            eq("no hook: nothing", TypeAhead.Take().Text, "")
            eq("log: count only", TypeAhead.Summary({Text: "secret", Key: "", Modifier: ""}), "6 chars")
            eq("log: leading space and key", TypeAhead.Summary({Text: " ab", Key: "Enter", Modifier: ""}), "3 chars (leading space) + Enter")
        } finally {
            SearchWindow.Session.FileMode := false
            options["SpacePrefix"] := savedOptions[1], options["Enabled"] := savedOptions[2]
            for name, desc in saved
                SearchWindow.DefineProp(name, desc)
            SearchWindow.Input := savedInput, SearchWindow.Gui := savedGui, SearchWindow.Session.ResultsText := savedText
            g.Destroy()
        }
        ; a real InputHook: simulated typing is caught and kept, and no longer caught after stopping
        TypeAhead._hook := ""
        ih := InputHook("T3")
        ih.KeyOpt("{Enter}{NumpadEnter}{Esc}", "ES")
        ih.Start(), TypeAhead._hook := ih
        SendEvent("{Text}ab")
        SendEvent("{Enter}")
        typed := TypeAhead.Take()
        eq("hook collects text", typed.Text "|" typed.Key, "ab|Enter")
        eq("hook stopped", ih.InProgress "|" (TypeAhead._hook = "" ? 1 : 0), "0|1")
    }

    ; Shown again while still open (e.g. ALTRun.exe started again by another program, 2026-10 appinn): the text, mode
    ; and caret stay, nothing is searched again
    static ShowWhileOpen() {
        eq := (n, a, e) => TestRunner.Equal("ShowWhileOpen." n, a, e)
        savedSet := SearchWindow.GetOwnPropDesc("_SetInput")
        savedInput := SearchWindow.Input, savedGui := SearchWindow.Gui, savedMode := SearchWindow.Session.Mode
        calls := {Text: ""}
        SearchWindow.DefineProp("_SetInput", {Call: (this, text) => calls.Text .= "set:" text ";"})
        g := Gui("+ToolWindow")
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200")
        try {
            g.Show("NoActivate w220 h40")
            SearchWindow.Input.Value := "half typed", SearchWindow.Session.Mode := "actions"
            SendMessage(0xB1, 4, 4, SearchWindow.Input.Hwnd)
            SearchWindow._Show("")
            selection := SendMessage(0xB0, 0, 0, SearchWindow.Input.Hwnd)
            eq("text kept", SearchWindow.Input.Value, "half typed")
            eq("mode kept", SearchWindow.Session.Mode, "actions")
            eq("caret kept", (selection & 0xFFFF) "-" ((selection >> 16) & 0xFFFF), "4-4")
            eq("not searched again", calls.Text, "")
            eq("still visible", SearchWindow.IsVisible() ? 1 : 0, 1)
        } finally {
            SearchWindow.DefineProp("_SetInput", savedSet)
            SearchWindow.Input := savedInput, SearchWindow.Gui := savedGui, SearchWindow.Session.Mode := savedMode
            g.Destroy()
        }
    }

    ; Debug log for a search box that seems to empty itself (2026-10, appinn): counts and program names, never the text
    static EmptiedLog() {
        eq := (n, a, e) => TestRunner.Equal("EmptiedLog." n, a, e)
        eq("show: hidden", SearchWindow.ShowNote(false, false, ""), "")
        eq("show: visible, active", SearchWindow.ShowNote(true, true, "x.exe X"), " (already visible, active)")
        eq("show: visible, not active", SearchWindow.ShowNote(true, false, "ime.exe Cand"), " (already visible, not active; foreground: ime.exe Cand)")
        eq("foreground text", RegExMatch(SearchWindow.ForegroundText(), "^(none|\S+\.exe .+)$") > 0, true)
        saved := Map()
        for name in ["_RunSearch", "IsVisible"]
            saved[name] := SearchWindow.GetOwnPropDesc(name)
        savedInput := SearchWindow.Input, savedGui := SearchWindow.Gui, savedMode := SearchWindow.Session.Mode
        savedList := SearchWindow.List, savedRecent := SearchWindow._recent.Clone()
        savedLog := [Logger.Enabled, Logger.File, Logger.Immediate]
        SearchWindow.DefineProp("_RunSearch", {Call: (*) => ""})
        SearchWindow.DefineProp("IsVisible", {Call: (*) => true})
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200"), SearchWindow.List := g.AddListView("w200", ["Title"])
        SearchWindow.Session.Mode := "results"
        Logger.Enabled := true, Logger.Immediate := true, Logger.File := A_Temp "\ALTRunEmptiedTest.log"
        try FileDelete(Logger.File)
        try {
            SearchWindow._SetInput("secret words")
            SearchWindow._SetInput("")
            SearchWindow._SetInput("a")
            SearchWindow._SetInput("")                                      ; one character: not worth a line
            SearchWindow._SetInput("hello")
            SearchWindow.Input.Value := ""
            SearchWindow._OnInputChange()
            SetTimer(SearchWindow._searchTimer, 0)                          ; its search must not run in a later test
            Logger.Flush()
            logText := FileExist(Logger.File) ? FileRead(Logger.File, "UTF-8") : ""
            eq("by ALTRun", InStr(logText, "SearchWindow: input emptied (12 chars, by ALTRun, mode results)") > 0, true)
            eq("by an edit", InStr(logText, "SearchWindow: input emptied (5 chars, by an edit)") > 0, true)
            eq("one character skipped", InStr(logText, "(1 chars"), 0)
            eq("text never logged", InStr(logText, "secret") || InStr(logText, "hello"), 0)
            SearchWindow.Input.Value := "secret words", SearchWindow._NoteResults(3)
            eq("recent results: length only", RegExMatch(SearchWindow._recent[-1], "input 12 chars, mode results results 3 ") > 0
                && !InStr(SearchWindow._recent[-1], "secret"), true)
        } finally {
            try FileDelete(Logger.File)
            Logger.Enabled := savedLog[1], Logger.File := savedLog[2], Logger.Immediate := savedLog[3]
            for name, desc in saved
                SearchWindow.DefineProp(name, desc)
            SearchWindow.Input := savedInput, SearchWindow.Gui := savedGui, SearchWindow.Session.Mode := savedMode, SearchWindow._inputLen := 0
            SearchWindow.List := savedList, SearchWindow._recent := savedRecent
            g.Destroy()
        }
    }

    ; The list finished painting but the custom-draw callback didn't run (blank rows): log and paint again; a callback that ran, or nothing painted yet, doesn't count
    ; Fallback font warm-up: CJK text measured once in each result font on a memory DC (see ResultRows.WarmUpFonts)
    static FontWarmUp() {
        eq := (n, a, e) => TestRunner.Equal("FontWarmUp." n, a, e)
        saved := [ResultRows.Gdi, Logger.Enabled, Logger.File, Logger.Immediate]
        Logger.Enabled := true, Logger.Immediate := true, Logger.File := A_Temp "\ALTRunFontTest.log"
        try FileDelete(Logger.File)
        created := []
        try {
            ResultRows.Gdi := Map()
            ResultRows.WarmUpFonts()                                        ; fonts not created yet: do nothing
            eq("no fonts yet: nothing done", FileExist(Logger.File) ? 1 : 0, 0)
            for key in ["TitleFont", "SubtitleFont"]
                created.Push(ResultRows.Gdi[key] := ResultRows._CreateFont("Segoe UI", 12, 400))
            ResultRows.WarmUpFonts()
            logText := FileExist(Logger.File) ? FileRead(Logger.File, "UTF-8") : ""
            TestRunner.True("FontWarmUp.logged", InStr(logText, "Perf: font warm-up") > 0)
            text := ResultRows.FontWarmUpText
            eq("Chinese, Japanese and Korean", (RegExMatch(text, "[\x{4E00}-\x{9FFF}]") && RegExMatch(text, "[\x{3040}-\x{30FF}]")
                && RegExMatch(text, "[\x{AC00}-\x{D7AF}]")) ? 1 : 0, 1)
        } finally {
            for font in created
                DllCall("DeleteObject", "Ptr", font)
            ResultRows.Gdi := saved[1], Logger.Enabled := saved[2], Logger.File := saved[3], Logger.Immediate := saved[4]
            try FileDelete(A_Temp "\ALTRunFontTest.log")
        }
    }

    ; The custom-draw callback isn't interruptible (see ResultRows.OnCustomDraw): Critical stays on in this thread until it ends, so check after the call and then turn it off
    static CustomDrawCritical() {
        nmcd := Buffer(A_PtrSize * 4 + 64, 0)
        NumPut("UInt", 0x1, nmcd, A_PtrSize * 3)                            ; CDDS_PREPAINT
        saved := SearchWindow._paints
        Critical("Off")
        result := ResultRows.OnCustomDraw(nmcd.Ptr)
        wasCritical := A_IsCritical
        Critical("Off")
        SearchWindow._paints := saved
        TestRunner.Equal("CustomDrawCritical.prepaint result", result, 0x20)   ; CDRF_NOTIFYITEMDRAW
        TestRunner.True("CustomDrawCritical.critical", wasCritical != 0)
    }

    ; What the CapsLock Chinese / English toggle does (Win.ImeTarget), including IMEs whose reading doesn't follow (#154)
    ; Prefetching common icons after start-up: picked ones first by count; duplicates removed, cached ones skipped, at most PrefetchMax; nothing read while the window shows
    static IconPrefetch() {
        eq := (n, a, e) => TestRunner.Equal("IconPrefetch." n, a, e)
        savedPicks := Knowledge.Picks
        Knowledge.Picks := Map("app:b", Map("Count", 2), "app:c", Map("Count", 5), "app:d", Map("Count", 2), "app:e", Map("Count", 0))
        order := ""
        for item in ProviderRegistry.ByPicks([{Uid: "app:a"}, {Uid: "app:b"}, {Uid: "app:c"}, {Uid: "app:d"}, {Uid: "app:e"}, {Uid: "app:f"}])
            order .= SubStr(item.Uid, 5)
        eq("picked first, by count, ties keep order", order, "cbdaef")
        Knowledge.Picks := Map("x", "not a map")
        eq("bad pick data is ignored", ProviderRegistry.ByPicks([{Uid: "x"}]).Length, 1)
        Knowledge.Picks := savedPicks

        savedMax := IconCache.PrefetchMax, savedBusy := BackgroundWork.IsBusy
        cached := "ext:.prefetchcached"
        IconCache.GetNow(cached)
        BackgroundWork.IsBusy := () => true                                 ; the window is shown
        IconCache.PrefetchMax := 3
        IconCache.Prefetch(["ext:.pf1", "", "ext:.PF1", cached, "ext:.pf2", "ext:.pf3", "ext:.pf4"])
        eq("dedupe, skip cached, limit", IconCache.PrefetchPending, 3)
        IconCache._PrefetchStep()
        eq("waits while the window is shown", IconCache.PrefetchPending, 3)
        BackgroundWork.IsBusy := () => false
        start := A_TickCount
        while (IconCache.PrefetchPending && A_TickCount - start < 3000)
            IconCache._PrefetchStep()
        eq("all loaded", IconCache.PrefetchPending, 0)
        eq("in the cache", IconCache._icons.Has(IconCache._CacheKey("ext:.pf3")), true)
        eq("over the limit not loaded", IconCache._icons.Has(IconCache._CacheKey("ext:.pf4")), false)
        IconCache.Prefetch([])
        eq("empty list", IconCache.PrefetchPending, 0)
        IconCache.PrefetchMax := savedMax, BackgroundWork.IsBusy := savedBusy

        savedShowing := SearchWindow._showing                               ; not while half shown either (the window isn't up yet)
        SearchWindow._showing := true
        eq("not while showing", SearchWindow._AllowsBackgroundWork(), false)
        SearchWindow._showing := false
        eq("hidden and not showing", SearchWindow._AllowsBackgroundWork(), !SearchWindow.IsVisible())
        SearchWindow._showing := savedShowing
    }

    ; Icon disk cache: pixel round trips, file format (keeping the most recently used, ignoring a damaged file), showing straight from the cache, expiry
    static IconDiskCache() {
        eq := (n, a, e) => TestRunner.Equal("IconDiskCache." n, a, e)
        same := (a, b) => (a.Size = b.Size && DllCall("ntdll\RtlCompareMemory", "Ptr", a, "Ptr", b, "UPtr", a.Size, "UPtr") = a.Size)
        savedSize := IconCache.Size, savedDir := IconCache.DiskDir, savedDisk := IconCache._disk
        dir := A_Temp "\ALTRunIconDiskTest"
        try DirDelete(dir, true)
        IconCache.Size := 32, IconCache.DiskDir := dir, IconCache._disk := Map()
        try {
            hIcon := IconCache._Load("res:shell32.dll,-24")
            pixels := IconCache.IconPixels(hIcon)
            eq("pixels from icon", IsObject(pixels) ? pixels.Size : 0, 32 * 32 * 4)
            remade := IconCache.MakeIcon(pixels)
            eq("icon from pixels", IconCache.IconWidth(remade), 32)
            again := IconCache.IconPixels(remade)
            eq("round trip keeps pixels", IsObject(again) && same(pixels, again), true)
            for handle in [hIcon, remade]
                DllCall("DestroyIcon", "Ptr", handle)
            eq("short data", IconCache.MakeIcon(Buffer(16)), 0)

            entries := Map()
            entries["c:\a.exe"] := {Stamp: "20260101|10", Saved: 20260101, Used: 20260105, Data: pixels, Offset: 0}
            entries["ext:.pdf"] := {Stamp: "", Saved: 20260102, Used: 20260110, Data: pixels, Offset: 0}
            entries["res:x.dll,-1"] := {Stamp: "", Saved: 20260103, Used: 20250101, Data: pixels, Offset: 0}
            parsed := IconCache._ParseDisk(IconCache._SerializeDisk(entries, 32, 2), 32)
            eq("keeps the most recently used", parsed.Count "|" parsed.Has("ext:.pdf") "|" parsed.Has("c:\a.exe") "|" parsed.Has("res:x.dll,-1"), "2|1|1|0")
            e := parsed["c:\a.exe"]
            eq("fields", e.Stamp "|" e.Saved "|" e.Used, "20260101|10|20260101|20260105")
            stored := Buffer(32 * 32 * 4)
            DllCall("RtlMoveMemory", "Ptr", stored, "Ptr", e.Data.Ptr + e.Offset, "UPtr", stored.Size)
            eq("pixels kept", same(stored, pixels), true)
            eq("other size ignored", IconCache._ParseDisk(IconCache._SerializeDisk(entries, 32, 9), 24).Count, 0)
            eq("bad header ignored", IconCache._ParseDisk(Buffer(40, 0), 32).Count, 0)
            eq("empty cache", IconCache._ParseDisk(IconCache._SerializeDisk(Map(), 32, 9), 32).Count, 0)
            old := IconCache._SerializeDisk(entries, 32, 9)
            NumPut("UShort", 1, old, 4)
            eq("older format ignored", IconCache._ParseDisk(old, 32).Count, 0)
            cut := IconCache._SerializeDisk(entries, 32, 9), cut.Size -= 100
            rejected := false
            try IconCache._ParseDisk(cut, 32)
            catch
                rejected := true
            eq("truncated file rejected", rejected, true)

            cacheFile := dir "\Icons-32.bin"
            IconCache._disk := entries, IconCache._diskDirty := true
            eq("save", IconCache.SaveDisk(cacheFile), true)
            eq("nothing to save", IconCache.SaveDisk(cacheFile), false)
            eq("load", IconCache.LoadDisk(cacheFile), 3)
            ; written in chunks (many chunks when each is tiny), same content; no temporary file left behind
            savedChunk := IconCache.DiskChunk, IconCache.DiskChunk := 1000
            try {
                IconCache._disk := entries, IconCache._diskDirty := true
                eq("save in chunks", IconCache.SaveDisk(cacheFile), true)
            } finally {
                IconCache.DiskChunk := savedChunk
            }
            eq("chunks: same size", FileGetSize(cacheFile), IconCache._SerializeDisk(entries, 32, IconCache.DiskMax).Size)
            eq("chunks: no temp file", FileExist(cacheFile ".tmp") ? 1 : 0, 0)
            eq("chunks: load", IconCache.LoadDisk(cacheFile), 3)
            IconCache._disk := entries, IconCache._diskDirty := true, IconCache._saving := true
            eq("not while saving", IconCache.SaveDisk(cacheFile), false)
            IconCache._saving := false
            eq("failed save stays dirty", IconCache.SaveDisk(dir "\bad<name>\Icons-32.bin") "|" IconCache._diskDirty "|" IconCache._saving, "0|1|0")
            eq("save delay batches new icons", IconCache.DiskSaveDelay >= 30000, true)
            f := FileOpen(cacheFile, "w"), f.RawWrite(Buffer(30, 0x41), 30), f.Close()
            eq("broken file", IconCache.LoadDisk(cacheFile), 0)
            eq("missing file", IconCache.LoadDisk(dir "\none.bin"), 0)

            key := "ext:.diskcachetest"
            IconCache._disk := Map(key, {Stamp: "", Saved: 20200101, Used: 20200101, Data: pixels, Offset: 0})
            IconCache._verified := Map(), IconCache._verify := []
            hIcon := IconCache.Get(key)
            eq("shown from the disk cache at once", hIcon != 0 && !IconCache._queue.Has(key), true)
            eq("queued for checking", IconCache._verify.Length, 1)
            eq("used today", IconCache._disk[key].Used, IconCache._Today())
            eq("old non-file entry is stale", IconCache.IsStale(key, IconCache._disk[key]), true)
            eq("recent non-file entry is fresh", IconCache.IsStale(key, {Saved: IconCache._Today()}), false)
            IconCache._verify := []
            try IconCache._icons.Delete(key)

            target := dir "\stamp.ico"
            FileAppend("one", target)
            stamp := IconCache.Stamp(target)
            eq("file key", IconCache.IsFileKey(StrLower(target)) "|" IconCache.IsFileKey("shell:appsfolder\x") "|" IconCache.IsFileKey("::{abc}"), "1|0|0")
            eq("same file is fresh", IconCache.IsStale(StrLower(target), {Stamp: stamp}), false)
            FileAppend("two", target)
            eq("changed file is stale", IconCache.IsStale(StrLower(target), {Stamp: stamp}), true)
            eq("missing file stamp", IconCache.Stamp(dir "\none.exe"), "")

            IconCache._disk := Map()
            hIcon := IconCache._Load("folder:")
            IconCache._Remember("thumb:c:\x.png", hIcon)
            eq("thumbnails not kept", IconCache._disk.Count, 0)
            IconCache._Remember("folder:", hIcon)
            eq("new icon kept", IconCache._disk.Has("folder:") && IconCache._disk["folder:"].Saved = IconCache._Today(), true)
            DllCall("DestroyIcon", "Ptr", hIcon)
            IconCache._disk := Map()
            Loop 5
                IconCache._disk["k" A_Index] := {Stamp: "", Saved: 1, Used: 20260100 + A_Index, Data: pixels, Offset: 0}
            IconCache._TrimDisk(3)
            eq("trim keeps the most recently used", IconCache._disk.Count "|" IconCache._disk.Has("k5") "|" IconCache._disk.Has("k1"), "3|1|0")
            IconCache._disk := Map("ext:.cleartest", {Stamp: "", Saved: 1, Used: 1, Data: pixels, Offset: 0})
            IconCache.Clear()
            eq("clear empties the disk cache", IconCache._disk.Count, 0)
        } finally {
            if (IconCache._saveTimer != "")
                SetTimer(IconCache._saveTimer, 0)
            if (IconCache._verifyTimer != "")
                SetTimer(IconCache._verifyTimer, 0)
            IconCache._diskDirty := false, IconCache._diskTouched := false
            IconCache.Size := savedSize, IconCache.DiskDir := savedDir, IconCache._disk := savedDisk
            try DirDelete(dir, true)
        }
    }

    ; Reinstalling the keyboard hook after waking, unlocking or a monitor change: once for several events in a row; the mouse hook too when there are mouse hotkeys
    static WakeHooks() {
        eq := (n, a, e) => TestRunner.Equal("WakeHooks." n, a, e)
        eq("mouse hotkeys", App.UsesMouseHotkeys([Map("Key", "~MButton", "Action", "Search")]), true)
        eq("wheel", App.UsesMouseHotkeys([Map("Key", "^WheelUp", "Action", "x")]), true)
        eq("keyboard only", App.UsesMouseHotkeys([Map("Key", "^!t", "Action", "x"), "bad"]), false)
        eq("none", App.UsesMouseHotkeys([]), false)
        savedDelay := App.WakeDelay
        App.WakeDelay := 50
        App._AfterWake("resume"), App._AfterWake("unlock"), App._AfterWake("display change")
        eq("last reason wins", App._wakeReason, "display change")
        Sleep(150)                                                          ; the timer runs ReinstallHooks (without errors)
        App.WakeDelay := savedDelay
        App.ReinstallHooks("test")
        eq("hook still works", A_IsSuspended, 0)
    }

    ; Keep the last search: only within KeepLastQueryMinutes; typing or Backspace over the restored (selected) search starts a new, normal search,
    ; editing it after moving the caret keeps file search mode, Space over a restored file search starts a new file search
    static KeepLastSearch() {
        eq := (n, a, e) => TestRunner.Equal("KeepLastSearch." n, a, e)
        last := {Text: "report", FileMode: true, Selected: 1, Time: 1000000}
        general := Map("KeepLastQuery", 1, "KeepLastQueryMinutes", 5)
        session := SearchSession(), session.Last := last
        eq("within the minutes", session.KeepsLast(general, 1000000 + 4 * 60000), true)
        eq("after the minutes", session.KeepsLast(general, 1000000 + 6 * 60000), false)
        general["KeepLastQueryMinutes"] := 0
        eq("0 = no limit", session.KeepsLast(general, 1000000 + 600 * 60000), true)
        general["KeepLastQuery"] := 0
        eq("off", session.KeepsLast(general, 1000000), false)

        saved := Map()
        for name in ["_RunSearch", "IsVisible"]
            saved[name] := SearchWindow.GetOwnPropDesc(name)
        savedInput := SearchWindow.Input, savedGui := SearchWindow.Gui, savedList := SearchWindow.List, savedMode := SearchWindow.Session.Mode, savedFile := SearchWindow.Session.FileMode
        SearchWindow.DefineProp("_RunSearch", {Call: (*) => ""})
        SearchWindow.DefineProp("IsVisible", {Call: (*) => false})
        g := Gui()
        SearchWindow.Gui := g, SearchWindow.Input := g.AddEdit("w200"), SearchWindow.List := g.AddListView("w200", ["Title"])
        SearchWindow.Session.Mode := "results"
        restore := () => (SearchWindow.Input.Value := "report", SearchWindow.Session.FileMode := true, SearchWindow.Session.RestoredSelection := true
            , SendMessage(0xB1, 0, -1, SearchWindow.Input.Hwnd))            ; the restored file search, all selected
        try {
            restore()
            SendMessage(0xC2, 1, StrPtr("n"), SearchWindow.Input.Hwnd)      ; EM_REPLACESEL: typed over it
            SearchWindow._OnInputChange()
            eq("typing over it: normal search", SearchWindow.Session.FileMode "|" SearchWindow.Session.RestoredSelection "|" SearchWindow.Input.Value, "0|0|n")
            restore()
            SendMessage(0xB1, 6, 6, SearchWindow.Input.Hwnd)                ; → : the caret at the end
            SearchKeys.OnKeyDown(0x53, 0, 0x100, SearchWindow.Input.Hwnd)    ; the next key (S)
            SendMessage(0xC2, 1, StrPtr("s"), SearchWindow.Input.Hwnd)
            SearchWindow._OnInputChange()
            eq("editing it: still file search", SearchWindow.Session.FileMode "|" SearchWindow.Input.Value, "1|reports")
            restore()
            eq("space over it: handled", SearchKeys.OnKeyDown(0x20, 0, 0x100, SearchWindow.Input.Hwnd), 0)
            eq("space over it: a new file search", SearchWindow.Session.FileMode "|" SearchWindow.Input.Value "|" SearchWindow.Session.RestoredSelection, "1||0")
        } finally {
            SetTimer(SearchWindow._searchTimer, 0)
            SearchWindow.Session.RestoredSelection := false
            for name, desc in saved
                SearchWindow.DefineProp(name, desc)
            SearchWindow.Input := savedInput, SearchWindow.Gui := savedGui, SearchWindow.List := savedList, SearchWindow.Session.Mode := savedMode, SearchWindow.Session.FileMode := savedFile
            SearchWindow._inputLen := 0
            g.Destroy()
        }
    }

    ; Hide on deactivate: the timer that interrupts a showing (not active yet) doesn't hide; it checks again after the showing
    static HideWhileShowing() {
        eq := (n, a, e) => TestRunner.Equal("HideWhileShowing." n, a, e)
        saved := Map()
        for name in ["IsVisible", "Hide"]
            saved[name] := SearchWindow.GetOwnPropDesc(name)
        savedGui := SearchWindow.Gui, savedTimer := SearchWindow._hideTimer, savedKeep := SearchWindow._keepOpen
        hidden := 0
        SearchWindow.DefineProp("IsVisible", {Call: (*) => true})
        SearchWindow.DefineProp("Hide", {Call: (*) => hidden++})
        g := Gui()                                                          ; never shown: not the active window
        SearchWindow.Gui := g, SearchWindow._keepOpen := false
        SearchWindow._hideTimer := () => SearchWindow._HideIfInactive()
        try {
            SearchWindow._showing := true
            SearchWindow._HideIfInactive()
            eq("not hidden while showing", hidden, 0)
            SearchWindow._showing := false
            Sleep(120)                                                      ; the check again, after the showing
            eq("hidden once shown and inactive", hidden, 1)
        } finally {
            SetTimer(SearchWindow._hideTimer, 0)
            SearchWindow._showing := false
            for name, desc in saved
                SearchWindow.DefineProp(name, desc)
            SearchWindow.Gui := savedGui, SearchWindow._hideTimer := savedTimer, SearchWindow._keepOpen := savedKeep
            g.Destroy()
        }
    }

    ; Backspace while browsing a folder: up a level; not above the top of a path, not for other text
    static BackspaceUpLevel() {
        eq := (n, a, e) => TestRunner.Equal("BackspaceUpLevel." n, a, e)
        eq("folder", SearchKeys.UpLevel("C:\Demo Projects\Annual Report 2026\"), "C:\Demo Projects\")
        eq("to the drive", SearchKeys.UpLevel("C:\Demo Projects\"), "C:\")
        eq("drive: no further", SearchKeys.UpLevel("C:\"), "")
        eq("filter typed: a character", SearchKeys.UpLevel("C:\Demo Projects\bud"), "")
        eq("network folder", SearchKeys.UpLevel("\\server\share\Reports\"), "\\server\share\")
        eq("network share: no further", SearchKeys.UpLevel("\\server\share\"), "")
        eq("user folder", SearchKeys.UpLevel("~\Documents\"), "~\")
        eq("user folder: no further", SearchKeys.UpLevel("~\"), "")
        eq("not a path", SearchKeys.UpLevel("notes\"), "")
    }

    ; Exit log line: the reason, quit / restart, the keys still held down and the window in front
    static ExitLog() {
        eq := (n, a, e) => TestRunner.Equal("ExitLog." n, a, e)
        eq("quit", App.ExitNote("Exit", "quit", "Enter+LAlt", "totalcmd64.exe TCmpForm"), "App: exit (Exit, quit); keys held: Enter+LAlt; foreground: totalcmd64.exe TCmpForm")
        eq("tray close, no keys", App.ExitNote("Close", "", "", "none"), "App: exit (Close); keys held: none; foreground: none")
        eq("held keys", RegExMatch(App.HeldKeys(), "^([A-Za-z]+(\+[A-Za-z]+)*)?$") > 0, true)
    }

    static IconLoadingOnce() {
        eq := (n, a, e) => TestRunner.Equal("IconLoadingOnce." n, a, e)
        key := IconCache._CacheKey("ext:.loadingonce")
        IconCache._loading[key] := true
        try {
            eq("not ready", IconCache.Get("ext:.loadingonce"), 0)
            eq("not queued again", IconCache._queue.Has(key), false)
        } finally {
            IconCache._loading.Delete(key)
        }
        IconCache.Get("ext:.loadingonce")
        eq("queued when not loading", IconCache._queue.Has(key), true)
        try IconCache._queue.Delete(key)
    }

    ; Fading: the opacity curve; a real window is transparent first when fading in and ends at the theme's opacity; fading out leaves a shadow that disappears at the end
    static WindowFade() {
        eq := (n, a, e) => TestRunner.Equal("WindowFade." n, a, e)
        eq("alpha start", WindowFade.Alpha(0, 120, 0, 255), 0)
        eq("alpha end", WindowFade.Alpha(120, 120, 0, 255), 255)
        eq("alpha after end", WindowFade.Alpha(500, 120, 0, 230), 230)
        eq("alpha ease-out (half way is past half)", WindowFade.Alpha(60, 120, 0, 255) > 200, true)
        eq("alpha fade out", WindowFade.Alpha(50, 100, 255, 0) < 64, true)
        eq("alpha no duration", WindowFade.Alpha(0, 0, 255, 0), 0)
        eq("alpha before start", WindowFade.Alpha(-5, 100, 0, 255), 0)
        eq("setting off by default", AppSettings.Defaults()["Appearance"]["Fade"], 0)

        g := Gui("-Caption +ToolWindow")
        g.Add("Text", "w200 h60", "fade")
        DetectHiddenWindows(true)
        WindowFade.In(g.Hwnd, 230)
        eq("in: transparent before showing", WinGetTransparent("ahk_id " g.Hwnd), 0)
        eq("in: running", WindowFade.Running, true)
        g.Show("NA x10 y10 w200 h60")
        WindowFade.Stop()
        eq("in: theme opacity after", WinGetTransparent("ahk_id " g.Hwnd), 230)
        eq("in: stopped", WindowFade.Running, false)

        WindowFade.In(g.Hwnd, 255)
        WindowFade.Out(g.Hwnd)                                              ; hidden before the fade in finished: the window gets its opacity back and the shadow takes over
        eq("out: window opaque again", WinGetTransparent("ahk_id " g.Hwnd), 255)
        eq("out: ghost shown", WindowFade.GhostVisible, true)
        g.Hide()
        start := A_TickCount
        while (WindowFade.Running && A_TickCount - start < 2000)
            Sleep(10)
        eq("out: finished by itself", WindowFade.Running, false)
        eq("out: ghost gone", WindowFade.GhostVisible, false)

        WindowFade.Out(g.Hwnd)                                              ; the window isn't on screen: no shadow
        eq("out: hidden window has no ghost", WindowFade.Running || WindowFade.GhostVisible, false)
        g.Destroy()
    }

    static ImeToggle() {
        show := (p) => (p.Chinese ? "zh" : "en") " open " p.Open " conv " p.Conv (p.Remembered ? " remembered" : "")
        eq := (n, p, e) => TestRunner.Equal("ImeToggle." n, show(p), e)
        eq("english -> chinese", Win.ImeTarget(1, 0), "zh open 1 conv 1")
        eq("chinese -> english (also closes the IME)", Win.ImeTarget(1, 1025), "en open 0 conv 1024")
        eq("closed -> open chinese", Win.ImeTarget(0, 0), "zh open 1 conv 1")
        eq("closed with native bit -> open chinese", Win.ImeTarget(0, 1025), "zh open 1 conv 1025")
        ; a trustworthy reading: the reading after the toggle differs from this one, so go by the reading
        eq("reliable readings", Win.ImeTarget(1, 1, {Open: 0, Conv: 0, Chinese: false}), "en open 0 conv 0")
        ; WeChat IME (log of #154): the reading follows the setting and is always open; last switched to Chinese -> English this time (close the IME)
        eq("wechat ime: to english", Win.ImeTarget(1, 0x401, {Open: 1, Conv: 0x401, Chinese: true}), "en open 0 conv 1024 remembered")
        ; a reading that doesn't follow: always "not open / 0"; last switched to Chinese -> back to English this time, then Chinese again next time
        eq("stuck readings: back to english", Win.ImeTarget(0, 0, {Open: 0, Conv: 0, Chinese: true}), "en open 0 conv 0 remembered")
        eq("stuck readings: chinese again", Win.ImeTarget(0, 0, {Open: 0, Conv: 0, Chinese: false}), "zh open 1 conv 1 remembered")
        ; Order of the settings: when opening, open first then set the conversion mode; when closing, set the mode first then close (6 = IMC_SETOPENSTATUS, 2 = IMC_SETCONVERSIONMODE)
        steps(open, conv) {
            list := ""
            for step in Win.ImeSteps(open, conv)
                list .= " " step[1] ":" step[2]
            return Trim(list)
        }
        TestRunner.Equal("ImeToggle.steps: open", steps(1, 0x401), "6:1 2:1025")
        TestRunner.Equal("ImeToggle.steps: close", steps(0, 0x400), "2:1024 6:0")
        ; Switching to English mode when shown (SwitchToEnglishInput = 2): remove the native bit, close the IME, other bits unchanged
        english := Win.ImeEnglish(0x409)
        TestRunner.Equal("ImeToggle.english mode", english.Open " " english.Conv, "0 1032")
        english := Win.ImeEnglish(0)
        TestRunner.Equal("ImeToggle.english mode (already english)", english.Open " " english.Conv, "0 0")
    }

    ; Screen readers: the rows' text is asked for when it is read, and the selected result is told once things settle
    static ScreenReader() {
        eq := (n, a, e) => TestRunner.Equal("ScreenReader." n, a, e)
        session := SearchWindow.Session
        saved := {Gui: SearchWindow.Gui, List: SearchWindow.List, Results: session.Results, Selected: session.Selected, Offset: session.Offset
            , Tell: SearchReader.tellFn, Label: SearchReader._label, Marked: SearchReader._marked, Last: SearchReader._last}
        g := Gui("-Caption"), list := g.AddListView("w200 r3 -Hdr", [""]), told := []
        SearchReader.Create(g, list)
        SearchWindow.Gui := g, SearchWindow.List := list
        SearchReader.tellFn := (text) => told.Push(text)
        try {
            session.Results := [ResultItem("Notepad", "C:\Windows\notepad.exe"), ResultItem("计算器"), ResultItem("Paint", "Drawing")], session.Selected := 1, session.Offset := 0
            Loop 2
                SearchReader.NameRow(list, list.Add("", ""))
            eq("names", list.GetText(1) "|" list.GetText(2), "Notepad, C:\Windows\notepad.exe|计算器")
            session.Offset := 1
            eq("scrolled: the results shown now", list.GetText(1) "|" list.GetText(2), "计算器|Paint, Drawing")
            session.Results := [ResultItem("Only")], session.Offset := 0
            eq("fewer results than rows", list.GetText(1) "|" list.GetText(2), "Only|")
            long := ""
            Loop 100
                long .= "long name "
            session.Results := [ResultItem(long)]
            eq("a long name is cut", list.GetText(1), SubStr(long, 1, SearchReader.MaxLength))
            info := Buffer(3 * A_PtrSize + 88, 0), text := Buffer(20, 0xFF), at := 3 * A_PtrSize
            NumPut("UInt", 1, info, at), NumPut("Ptr", text.Ptr, info, at + (A_PtrSize = 8 ? 24 : 20)), NumPut("Int", 5, info, at + (A_PtrSize = 8 ? 32 : 24))
            SearchReader.OnTextRequest(info.Ptr)
            eq("a small buffer isn't overrun", StrGet(text, "UTF-16") "|" NumGet(text, 10, "UShort"), "long|65535")

            session.Results := [ResultItem("Notepad"), ResultItem("Paint")], session.Selected := 1, SearchReader._last := ""
            SearchReader._Tell()
            eq("window hidden: nothing told", told.Length, 0)
            g.Show("NA x0 y0")
            SearchReader._Tell(), SearchReader._Tell()
            session.Selected := 2, SearchReader._Tell()
            eq("told once each", told.Length ? told[1] "|" told[told.Length] "|" told.Length : "", "Notepad, 1 / 2|Paint, 2 / 2|2")
            session.Selected := 1
            Loop 5
                SearchReader.Changed()
            Sleep(SearchReader.Delay + 150)
            eq("several changes: told once", told.Length "|" told[told.Length], "3|Notepad, 1 / 2")
            SearchReader.Shown(), Sleep(SearchReader.Delay + 150)
            eq("shown again: told again", told.Length, 4)

            ; for real: the hidden text control has the text, and the event for it comes
            events := [], callback := CallbackCreate((hook, event, hwnd, object, child, *) => events.Push(event " " (hwnd = SearchReader._label.Hwnd) " " (object << 32 >> 32) " " child), , 7)
            hook := DllCall("SetWinEventHook", "UInt", 0x8019, "UInt", 0x8019, "Ptr", 0, "Ptr", callback, "UInt", DllCall("GetCurrentProcessId"), "UInt", 0, "UInt", 0, "Ptr")
            session.Results[1].Title := "R&D & Q&A", SearchReader.tellFn := saved.Tell, SearchReader._Tell(), Sleep(100)
            DllCall("UnhookWinEvent", "Ptr", hook), CallbackFree(callback)
            eq("live region", SearchReader._label.Text "|" SearchReader._label.Visible "|" (events.Length ? events[1] : "no event"), "R&&D & Q&A, 1 / 2|0|32793 1 -4 0")
        } finally {
            SearchReader.tellFn := saved.Tell, SearchReader._label := saved.Label, SearchReader._marked := saved.Marked, SearchReader._last := saved.Last
            SearchWindow.Gui := saved.Gui, SearchWindow.List := saved.List
            session.Results := saved.Results, session.Selected := saved.Selected, session.Offset := saved.Offset
            g.Destroy()
        }
    }

    static SkippedPaint() {
        eq := (n, a, e) => TestRunner.Equal("SkippedPaint." n, a, e)
        saved := [SearchWindow.Gui, SearchWindow.List, SearchWindow.Input, SearchWindow.Session.Results, Logger.Enabled, Logger.File, Logger.Immediate]
        g := Gui("-Caption")
        input := g.AddEdit("w200")
        list := g.AddListView("w200 h100 -Hdr", [""])                       ; no custom-draw callback connected: every paint is as if the callback was skipped
        list.Add("", "")
        g.Show("NA x0 y0")
        SearchWindow.Gui := g, SearchWindow.List := list, SearchWindow.Input := input, SearchWindow.Session.Results := []
        Logger.Enabled := true, Logger.Immediate := true, Logger.File := A_Temp "\ALTRunPaintTest.log"
        try FileDelete(Logger.File)
        pending := () => DllCall("GetUpdateRect", "Ptr", list.Hwnd, "Ptr", 0, "Int", 0)
        paint := () => (DllCall("InvalidateRect", "Ptr", list.Hwnd, "Ptr", 0, "Int", 0), DllCall("UpdateWindow", "Ptr", list.Hwnd))
        try {
            SearchWindow._skipLogged := false
            SearchWindow._WatchPaint(), paint(), SearchWindow._paints++     ; the callback ran
            SearchWindow._CheckPaint()
            eq("drawn: no repaint", pending() ? 1 : 0, 0)
            Critical(1000)                                                  ; as below: a message check between these lines could paint the list first (#721 CI: 0|1)
            DllCall("InvalidateRect", "Ptr", list.Hwnd, "Ptr", 0, "Int", 0)
            SearchWindow._WatchPaint(), SearchWindow._CheckPaint()          ; nothing painted yet
            tries := SearchWindow._paintTries "|" SearchWindow._paintRetries
            Critical("Off")
            eq("not painted yet: wait", tries, "1|0")
            DllCall("UpdateWindow", "Ptr", list.Hwnd)
            Critical(1000)                                                  ; no messages handled while running (with a slow log write, the repaint request would be handled first)
            SearchWindow._WatchPaint(), paint(), SearchWindow._CheckPaint()  ; painted, callback didn't run
            eq("skipped: repaint", (pending() ? 1 : 0) "|" SearchWindow._paintRetries, "1|1")
            Critical("Off")
            logText := FileExist(Logger.File) ? FileRead(Logger.File, "UTF-8") : ""
            TestRunner.True("SkippedPaint.logged", InStr(logText, "[WRN] SearchWindow: custom draw skipped") > 0)
            DllCall("UpdateWindow", "Ptr", list.Hwnd)
            SearchWindow._paintRetries := 3, SearchWindow._CheckPaint()     ; at most 3 extra paints
            eq("gives up after 3 repaints", pending() ? 1 : 0, 0)
            SearchWindow._WatchPaint(), paint(), SearchWindow._CheckPaint()
            logText := FileExist(Logger.File) ? FileRead(Logger.File, "UTF-8") : ""
            StrReplace(logText, "custom draw skipped", , , &count)
            eq("logged once per show", count, 1)
            ; how it went: not drawn after 3 repaints is a warning, drawn or hidden a debug line; each once
            seen := 0                                                       ; the log is kept open, so it isn't deleted in between
            ended() {
                local found := "", at := 0, text := FileRead(Logger.File, "UTF-8"), fresh := SubStr(text, seen + 1)
                seen := StrLen(text)
                Loop Parse, fresh, "`n", "`r"
                    if (at := InStr(A_LoopField, "after the skipped custom draw: "))
                        found .= SubStr(A_LoopField, 22, 3) " " SubStr(A_LoopField, at + 31) "|"
                return found
            }
            eq("the end: given up", ended(), "WRN still not drawn after 3 repaints|")
            Critical(1000)
            for how in ["repaint", "changed", "hidden"] {
                SearchWindow._skipLogged := false, SearchWindow._WatchPaint(), paint(), SearchWindow._CheckPaint(), paint(), SearchWindow._CheckPaint()   ; twice not drawn
                (how = "changed") ? SearchWindow._WatchPaint() : 0, (how = "hidden") ? g.Hide() : SearchWindow._paints++
                SearchWindow._CheckPaint(), SearchWindow._CheckPaint()
                eq("the end: " how, ended(), "DBG " Map("repaint", "drawn after repaint 2", "changed", "drawn after the list changed", "hidden", "hidden before it was drawn")[how] "|")
            }
            Critical("Off")
        } finally {
            Critical("Off")
            SetTimer(SearchWindow._paintCheck, 0)
            try FileDelete(Logger.File)
            SearchWindow.Gui := saved[1], SearchWindow.List := saved[2], SearchWindow.Input := saved[3], SearchWindow.Session.Results := saved[4]
            Logger.Enabled := saved[5], Logger.File := saved[6], Logger.Immediate := saved[7]
            g.Destroy()
        }
    }

    ; Notices after an action: below the search window, centered, while it is open, otherwise low in the middle of the screen; never off screen
    ; Showing the search window doesn't re-enter, but a previous showing stuck for over StuckShowMs no longer blocks a new one (stuck for 2.5 min after a monitor was turned off)
    static StuckShow() {
        eq := (n, a, e) => TestRunner.Equal("StuckShow." n, a, e)
        saved := [SearchWindow._showing, SearchWindow._showStarted, SearchWindow._showStep]
        SearchWindow._showing := false
        eq("not showing", SearchWindow._ShouldSkipShow(), false)
        SearchWindow._showing := true, SearchWindow._showStarted := A_TickCount, SearchWindow._showStep := "redraw"
        eq("still showing", SearchWindow._ShouldSkipShow(), true)
        SearchWindow._showStarted := A_TickCount - SearchWindow.StuckShowMs - 100
        eq("stuck", SearchWindow._ShouldSkipShow(), false)
        SearchWindow._showing := saved[1], SearchWindow._showStarted := saved[2], SearchWindow._showStep := saved[3]
    }

    static HudPlacement() {
        eq := (n, a, e) => TestRunner.Equal("HudPlacement." n, a, e)
        gap := Win.Scale(12)
        area := {Left: 0, Top: 0, Right: 1920, Bottom: 1040}
        pos := Hud.Position(200, 40, {Window: "", Area: area})
        eq("no window: centered", pos.X, 860)
        eq("no window: lower middle", pos.Y, 673)
        pos := Hud.Position(200, 40, {Window: {X: 610, Y: 200, W: 700, H: 400}, Area: area})
        eq("below window", pos.X "," pos.Y, "860," (600 + gap))
        pos := Hud.Position(200, 40, {Window: {X: 610, Y: 700, W: 700, H: 330}, Area: area})
        eq("above window when no room below", pos.Y, 700 - gap - 40)
        pos := Hud.Position(200, 40, {Window: {X: 1800, Y: 100, W: 700, H: 300}, Area: area})
        eq("kept on screen", pos.X, 1720)
        second := {Left: 1920, Top: 0, Right: 3840, Bottom: 1080}
        eq("second monitor", Hud.Position(200, 40, {Window: "", Area: second}).X, 2780)
        savedArea := SearchWindow.LastArea, savedAt := SearchWindow.HiddenAt, savedShowOn := AppSettings.Appearance["ShowOn"]
        SearchWindow.LastArea := second, SearchWindow.HiddenAt := A_TickCount                          ; the search window just hid on the second screen
        eq("just hidden: same screen", Hud._Anchor().Area.Left, 1920)
        SearchWindow.HiddenAt := A_TickCount - SearchWindow.RecentMs - 1
        AppSettings.Appearance["ShowOn"] := "Primary"
        primary := Win.WorkArea(MonitorGetPrimary())                        ; (or the monitor of a window of ours that is active: here the same)
        eq("later: ShowOn primary", Hud._Anchor().Area.Left "," Hud._Anchor().Area.Top, primary.Left "," primary.Top)
        SearchWindow.LastArea := savedArea, SearchWindow.HiddenAt := savedAt, AppSettings.Appearance["ShowOn"] := savedShowOn

        long := ""
        Loop 40
            long .= "long text "
        Hud.Show(long, 300)                                                 ; wider than the maximum: wraps without an error
        Hud.Gui.GetPos(, , &longW)
        eq("long text wraps", longW <= Win.Scale(Hud.MaxWidth) + Win.Scale(60), true)
        LargeType.Show(long long long)
        eq("large type long text", IsObject(LargeType.Gui), true)
        LargeType.Close()
        Hud.Show("Copied", 300)
        eq("shown", IsObject(Hud.Gui), true)
        for each in Hud.Gui
            eq("& is shown as it is", ControlGetStyle(each.Hwnd) & 0x80, 0x80)   ; SS_NOPREFIX
        Hud.Show("Second", 300)
        eq("replaced, one window", WinExist("ALTRun HUD ahk_class AutoHotkeyGUI") = Hud.Gui.Hwnd, true)
        Hud.Hide()
        eq("hidden", Hud.Gui, "")
    }
    ; The Enter trace for the debug log: notes the time, watches without blocking, stops by itself
    static EnterTrace() {
        before := A_TickCount
        SearchKeys.TraceEnter(0, 0x100)
        TestRunner.True("EnterTrace.time noted", SearchKeys.EnterAt >= before)
        TestRunner.Equal("EnterTrace.watching", SearchKeys._trace.InProgress, 1)
        SearchKeys._trace.Stop(), SetTimer(SearchKeys._traceStop, 0)
        TestRunner.Equal("EnterTrace.stopped", SearchKeys._trace.InProgress, 0)
        SearchKeys.EnterAt := 0
    }

    ; The Start menu / Windows Search are closed before showing (a left / right hotkey comes through the hook, which doesn't close them, #303)
    static StartMenuProcesses() {
        for name in ["StartMenuExperienceHost.exe", "SearchHost.exe", "SearchApp.exe", "ShellExperienceHost.exe", "searchhost.EXE"]
            TestRunner.Equal("StartMenu." name, SearchWindow.IsStartMenu(name), true)
        for name in ["explorer.exe", "notepad.exe", "TOTALCMD64.EXE", ""]
            TestRunner.Equal("StartMenu.not " name, SearchWindow.IsStartMenu(name), false)
    }
}

