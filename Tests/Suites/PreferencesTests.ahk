;===============================================================================
; PreferencesTests.ahk - Preferences and the item editors: pages, layout and fit, list editing,
;   hotkey boxes and editor fields
;-------------------------------------------------------------------------------
; Included by Tests\RunTests.ahk. Every static method whose name doesn't start with "_" is a test;
; TestRunner runs them in name order, and each one must put back the shared state it changes.
;===============================================================================
class PreferencesTests {
    static Preferences() {
        eq := (n, a, e) => TestRunner.Equal("Preferences." n, a, e)
        data := PreferencesWindow.DeepCopy(AppSettings.Defaults())
        eq("get", PreferencesWindow.GetPath(data, "General.Hotkey"), "!Space")
        eq("get missing", PreferencesWindow.GetPath(data, "General.NoSuchKey"), "")
        PreferencesWindow.SetPath(data, "Features.Calculator.StructuralCalc", 1)
        eq("set", data["Features"]["Calculator"]["StructuralCalc"], 1)
        PreferencesWindow.SetPath(data, "New.Section.Value", "x")
        eq("set creates", data["New"]["Section"]["Value"], "x")
        original := AppSettings.Defaults()
        copy := PreferencesWindow.DeepCopy(original)
        copy["General"]["Hotkey"] := "^Space"
        eq("deep copy independent", original["General"]["Hotkey"], "!Space")
        eq("lines", TextTools.SplitLines(" a `r`n`r`nb ").Length, 2)
        eq("join lines", TextTools.Join(["a", "b"]), "a`r`nb")
        eq("csv", TextTools.SplitList("open, find ,, x")[3], "x")
        eq("join csv", TextTools.JoinList(["open", "find"]), "open, find")
        sizes := TextTools.SplitList("10, 12,16", true)             ; number lists (bar diameters) are stored as numbers
        eq("numeric csv", (sizes[1] is Number) && sizes[3] = 16 ? 1 : 0, 1)
        eq("text csv stays text", TextTools.SplitList("10")[1] is String ? 1 : 0, 1)
    }

    ; A fixed-height note (Scripts: the selected script) cuts a longer text off and shows it in a tooltip: TextFits says when
    static TextFits() {
        eq := (n, a, e) => TestRunner.Equal("TextFits." n, a, e)
        g := Gui()
        try {
            g.SetFont("s8")
            long := I18n.T("Prefs.CapsLockElevated.Desc") " " I18n.T("Prefs.CapsLockElevated.Desc")   ; wraps at 200 px in any font
            note := g.Add("Text", "x10 y10 w200 r1", "")
            eq("short", PrefsForm.TextFits(note, "Short") ? 1 : 0, 1)
            eq("empty", PrefsForm.TextFits(note, "") ? 1 : 0, 1)
            eq("long", PrefsForm.TextFits(note, long) ? 1 : 0, 0)
            tall := g.Add("Text", "x10 y40 w200", long)                 ; as tall as the long text: it fits
            eq("as tall as the text", PrefsForm.TextFits(tall, long) ? 1 : 0, 1)
        } finally
            g.Destroy()
    }

    ; Lists edited in their own window ("Edit..."): the summary next to the button, splitting the edited text
    static EditList() {
        eq := (n, a, e) => TestRunner.Equal("EditList." n, a, e)
        eq("summary", TextTools.JoinList(["a.exe", "b.exe"]), "a.exe, b.exe")
        eq("empty summary", TextTools.JoinList([]), "")
        eq("file types: keywords", PrefsSearchPages.TypeFilterSummary(["doc = doc docx", "bad line", "pic = png"]), "doc, pic")
        eq("defaults", PrefsSearchPages.TypeFilterSummary(AppSettings.Defaults()["Features"]["FileSearch"]["TypeFilters"]), "doc, pic, video, audio, zip, exe, cad")
        lines := TextTools.SplitLines("  doc = doc docx `r`n`r`n pic = png`n")
        eq("split", lines.Length "|" lines[1] "|" lines[2], "2|doc = doc docx|pic = png")
        eq("help text", I18n.Strings.Has("Prefs.TypeFilters.Help"), true)
        ; file types that won't work, listed on OK: not a rule, no extensions, a keyword twice (once), a File / Folder / Recent keyword
        defaults := AppSettings.Defaults()["Features"]["FileSearch"]
        taken := []
        for setting in ["Keywords", "FolderKeywords", "RecentKeywords"]
            for each in defaults[setting]
                taken.Push(each)
        eq("file types: defaults fine", PrefsSearchPages.TypeFilterProblems(defaults["TypeFilters"], taken).Length, 0)
        problems := PrefsSearchPages.TypeFilterProblems(["doc = pdf", "pictures png jpg", "my doc = pdf", "pic =", "x = , `;", "DOC = docx"
            , "doc = txt", "Recent = lnk", "video = mp4 mkv avi mov wmv flv webm m4v mpg mpeg 3gp ts"], ["open", "folder", "recent"])
        eq("file types: problems", TextTools.JoinList(problems, "|"), I18n.T("Prefs.TypeFilters.NotRule", "pictures png jpg")
            . "|" I18n.T("Prefs.TypeFilters.NotRule", "my doc = pdf") "|" I18n.T("Prefs.TypeFilters.NoExtensions", "pic =")
            . "|" I18n.T("Prefs.TypeFilters.NoExtensions", "x = , `;") "|" I18n.T("Prefs.TypeFilters.Twice", "DOC = docx", "doc")
            . "|" I18n.T("Prefs.TypeFilters.Twice", "doc = txt", "doc") "|" I18n.T("Prefs.TypeFilters.Taken", "Recent = lnk", "recent"))
        eq("file types: long line shortened", PrefsSearchPages.TypeFilterProblems(["a b c d e f g h i j k l m n o p q r s t u v w x y z"], [])[1]
            , I18n.T("Prefs.TypeFilters.NotRule", "a b c d e f g h i j k l m n o p q r s t…"))
        eq("file types", TextTools.Join(PrefsSearchPages.FileTypes(["*.lnk, *.exe", " *.url ", "*.appref-ms,"])), "*.lnk`r`n*.exe`r`n*.url`r`n*.appref-ms")
        eq("app names", PrefsSearchPages.NameSummary(["C:\ProgramData\Microsoft\Windows\Start Menu\Programs\Administrative Tools\Disk Cleanup.lnk"
            , "shell:AppsFolder\NVIDIACorp.NVIDIAControlPanel_56jybvy8sckqj!NVIDIACorp.NVIDIAControlPanel"]), "Disk Cleanup, NVIDIACorp.NVIDIAControlPanel")
        for key in ["Prefs.SysHidden", "Prefs.AppFolders", "Prefs.AppFileTypes", "Prefs.AppHidden", "Prefs.ScopeFolders", "Prefs.ClipIgnoreApps", "Prefs.QSExclude"
                  , "Prefs.QSAutoExclude", "Prefs.QSOtherDialogs", "Prefs.RenameWindows", "Prefs.AppendWindows", "Prefs.ExpandExclude"]
            eq("help: " key, I18n.Strings.Has(key ".Help"), true)
    }

    ; The right-click menu of a Preferences list (PrefsForm.ListMenuEntries): on a row Edit (default), Duplicate and Delete first, then Add,
    ; then the page's actions after a separator, keeping their own separators, check marks and buttons; on no row only Add and the actions
    static ListMenu() {
        eq := (n, a, e) => TestRunner.Equal("ListMenu." n, a, e)
        show(entries) {
            text := ""
            for entry in entries
                text .= IsObject(entry) ? entry.Kind ":" entry.Label (entry.Default ? "*" : "") (entry.Checked ? "+" : "") (entry.Button != "" ? "@" entry.Button : "") " " : "- "
            return Trim(text)
        }
        fn := (*) => ""
        page := [{Label: "Check", Click: fn, Button: "b1"}, "-", {Label: "Import", Click: fn, Button: "b2", Checked: true}]
        editText := I18n.T("Prefs.Edit"), deleteText := I18n.T("Prefs.Delete") "`tDel", addText := I18n.T("Prefs.Add")
        eq("on a row", show(PrefsForm.ListMenuEntries(true, page)), "Edit:" editText "* Delete:" deleteText " - Add:" addText " - Page:Check@b1 - Page:Import+@b2")
        eq("no row", show(PrefsForm.ListMenuEntries(false, page)), "Add:" addText " - Page:Check@b1 - Page:Import+@b2")
        eq("no page actions", show(PrefsForm.ListMenuEntries(false, [])), "Add:" addText)
        entries := PrefsForm.ListMenuEntries(true, page)
        eq("page click kept", entries[entries.Length].Click = fn, true)
        ; Move Up / Move Down after Delete, with their keys; grayed where the item can't move (#653)
        upText := I18n.T("Prefs.MoveUp") "`tAlt+↑", downText := I18n.T("Prefs.MoveDown") "`tAlt+↓"
        entries := PrefsForm.ListMenuEntries(true, [], {Up: false, Down: true})
        eq("move entries", show(entries), "Edit:" editText "* Delete:" deleteText " - MoveUp:" upText " MoveDown:" downText " - Add:" addText)
        eq("move up grayed on the first row", entries[4].Enabled "|" entries[5].Enabled, "0|1")
        eq("no move entries on no row", show(PrefsForm.ListMenuEntries(false, [], {Up: true, Down: true})), "Add:" addText)
        ; Duplicate... after Edit, only where the list can copy an item, only on a row (#695)
        dupText := I18n.T("Prefs.Duplicate")
        eq("duplicate after edit", show(PrefsForm.ListMenuEntries(true, [], "", true)), "Edit:" editText "* Duplicate:" dupText " Delete:" deleteText " - Add:" addText)
        eq("no duplicate on no row", show(PrefsForm.ListMenuEntries(false, [], "", true)), "Add:" addText)
        ; Several rows selected (#907): the same entries, only Delete (all of them), Add and the page's actions work
        entries := PrefsForm.ListMenuEntries(true, [{Label: "Use", Click: fn, Row: fn}, {Label: "Import", Click: fn}], {Up: true, Down: true}, true, true)
        enabled := ""
        for entry in entries
            enabled .= IsObject(entry) ? entry.Kind "=" entry.Enabled " " : ""
        eq("several: only Delete, Add and page actions", Trim(enabled), "Edit=0 Duplicate=0 Delete=1 MoveUp=0 MoveDown=0 Row=0 Add=1 Page=1")
        eq("one: all of them", PrefsForm.ListMenuEntries(true, [], {Up: true, Down: true}, true)[2].Enabled, true)
        question := PrefsForm.DeleteManyQuestion(["a", "b", "c"], "", 2)
        eq("delete several: count, the first names, how many more", question, I18n.T("Prefs.ConfirmDeleteMany", 3) "`n`n- a`n- b`n" I18n.T("Prefs.PathsMore", 1))
        eq("delete several: a note last", PrefsForm.DeleteManyQuestion(["a", "b"], "note"), I18n.T("Prefs.ConfirmDeleteMany", 2) "`n`n- a`n- b`n`nnote")
        ; Actions with Row (Check Paths, the path conversions): on a row for that row only, after Move; on no row for the whole list
        rowFn := (*) => "row"
        page := [{Label: "Check", Click: fn, Button: "b1", Row: rowFn}, {Label: "Use", Click: fn, Row: rowFn}, "-", {Label: "Import", Click: fn, Button: "b2"}, "-", {Label: "Examples", Click: fn}]
        entries := PrefsForm.ListMenuEntries(true, page)
        eq("row actions on a row", show(entries), "Edit:" editText "* Delete:" deleteText " - Row:Check Row:Use - Add:" addText " - Page:Import@b2 - Page:Examples")
        eq("row action click", entries[4].Click = rowFn, true)
        eq("row actions on no row", show(PrefsForm.ListMenuEntries(false, page)), "Add:" addText " - Page:Check@b1 Page:Use - Page:Import@b2 - Page:Examples")
        eq("only row actions: no separator left", show(PrefsForm.ListMenuEntries(true, ["-", {Label: "Use", Click: fn, Row: rowFn}, "-"])), "Edit:" editText "* Delete:" deleteText " - Row:Use - Add:" addText)
        commands := [Map("Id", "abc", "Title", "Notepad", "Type", "File", "Target", "notepad.exe", "Keyword", "np", "Types", ["Text"]), Map("Title", "notepad (2)")]
        dup := PrefsListPages.DuplicateCommand(commands[1], commands)
        eq("duplicate: the next free number, case-insensitive", dup["Title"], "Notepad (3)")
        eq("duplicate: no Id, no keyword", dup.Has("Id") "|" dup["Keyword"], "0|")
        eq("duplicate: the rest copied", dup["Type"] "|" dup["Target"] "|" dup["Types"][1], "File|notepad.exe|Text")
        dup["Types"].Push("File")
        eq("duplicate: a deep copy", commands[1]["Types"].Length, 1)
        eq("duplicate: the original unchanged", commands[1]["Id"] "|" commands[1]["Keyword"] "|" commands[1]["Title"], "abc|np|Notepad")
        eq("duplicate of a copy: no (2) (2)", PrefsListPages.DuplicateCommand(Map("Title", "Notepad (2)"), commands)["Title"], "Notepad (3)")
        eq("duplicate: a year in the title kept", PrefsListPages.DuplicateCommand(Map("Title", "Report (2026)"), [])["Title"], "Report (2026) (2)")
        eq("duplicate: no title", PrefsListPages.DuplicateCommand(Map("Title", ""), [])["Title"], "")
        snippets := [Map("Name", "Signature", "Keyword", "sig, signature", "Text", "Best regards", "AutoExpand", 0), Map("Name", "Signature (2)", "Keyword", "", "Text", "x")]
        copy := PrefsListPages.DuplicateSnippet(snippets[1], snippets)
        eq("duplicate snippet: the next free name, no keyword, the rest copied", copy["Name"] "|" copy["Keyword"] "|" copy["Text"] "|" copy["AutoExpand"]
            , "Signature (3)||Best regards|0")
        eq("duplicate snippet: the original unchanged", snippets[1]["Name"] "|" snippets[1]["Keyword"], "Signature|sig, signature")
        eq("duplicate snippet: names, not titles, are compared", PrefsListPages.DuplicateSnippet(Map("Name", "A", "Title", "A (2)"), [Map("Title", "A (2)")])["Name"], "A (2)")
        eq("duplicate snippet: no name", PrefsListPages.DuplicateSnippet(Map("Text", "x"), snippets).Has("Name"), false)
        items := ["a", "b", "c"]
        eq("move down", PrefsForm.MoveIndex(items, 1, 1) "|" items[1] items[2] items[3], "2|bac")
        eq("move up", PrefsForm.MoveIndex(items, 3, -1) "|" items[1] items[2] items[3], "2|bca")
        eq("first can't move up", PrefsForm.MoveIndex(items, 1, -1) "|" items[1] items[2] items[3], "0|bca")
        eq("last can't move down", PrefsForm.MoveIndex(items, 3, 1) "|" items[1] items[2] items[3], "0|bca")
    }

    ; A value written in ALTRun.json that a drop-down doesn't offer, and a theme whose file isn't there now, stay when Preferences is saved
    static PreferencesKeepsOtherValues() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesKeepsOtherValues." n, a, e)
        options := AppSettings.Extension("AutoDate"), saved := [options["Separator"], AppSettings.Appearance["Theme"]]
        try {
            options["Separator"] := ".", AppSettings.Appearance["Theme"] := "NoSuchTheme"
            PreferencesWindow.Show("Prefs.Page.DateStamp", -3000, -3000)
            PreferencesWindow._BuildPage(PreferencesWindow._PageIndex("Prefs.Page.Appearance"))
            eq("drop-down", PreferencesWindow.BoundValue("Extensions.AutoDate.Separator"), ".")
            eq("theme", PreferencesWindow.BoundValue("Appearance.Theme"), "NoSuchTheme")
            for page in PreferencesWindow.Pages
                if (page.Key = "Prefs.Page.DateStamp")
                    for ctrl in page.Controls
                        if (ctrl.Type = "DDL")
                            eq("shown as it is", ctrl.Text, "."), ctrl.Value := 2
            eq("another one chosen", PreferencesWindow.BoundValue("Extensions.AutoDate.Separator"), "-")
        } finally {
            PreferencesWindow.Close()
            options["Separator"] := saved[1], AppSettings.Appearance["Theme"] := saved[2]
        }
    }

    ; Settings saved elsewhere while Preferences is open (from the results, the dialog panel) stay when Preferences is saved, together with the
    ; changes made there. A failed save keeps the settings in use
    static PreferencesKeepsOtherChanges() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesKeepsOtherChanges." n, a, e)
        savedData := AppSettings.Data, savedFile := AppSettings.File, savedOptions := QuickSwitch.Options, folder := A_Temp "\altrun-keep-changes"
        restart := App.GetOwnPropDesc("Restart"), helper := PreferencesWindow.GetOwnPropDesc("_ApplyAdminHelper"), save := AppSettings.GetOwnPropDesc("Save")
        snippet := (name, text) => Map("Name", name, "Keyword", "", "Text", text)
        texts() {
            text := ""
            for each in AppSettings.Snippets
                text .= each["Name"] "=" each["Text"] " "
            return Trim(text)
        }
        try DirDelete(folder, true)
        DirCreate(folder)
        try {
            App.DefineProp("Restart", {Call: (*) => 0}), PreferencesWindow.DefineProp("_ApplyAdminHelper", {Call: (*) => true})
            AppSettings.File := folder "\ALTRun.json", AppSettings.Data := PreferencesWindow.DeepCopy(savedData)
            AppSettings.General["LaunchAtLogin"] := 0
            AppSettings.Data["Snippets"] := [snippet("a", "1"), snippet("b", "1"), snippet("c", "1")], AppSettings.EnsureIds(AppSettings.Data)
            QuickSwitch.Options := AppSettings.Extension("QuickSwitch")
            PreferencesWindow.Show("Prefs.Page.Snippets", -3000, -3000)
            AppSettings.Snippets[1]["Text"] := "edited"                     ; as F3 on it in the results (SnippetProvider.Edit)
            AppSettings.Snippets.RemoveAt(2)
            QuickSwitchFavorites.AddFavorite("C:\windows"), ApplicationProvider.Hide("C:\hidden.exe")
            RecentProvider.Pin(ResultItem("pinned.txt", "", {Kind: "file", Uid: "file:pinned.txt", Arg: "C:\pinned.txt", Provider: "FileSearch"}))
            PreferencesWindow._lists["Snippets"].Append.Call(snippet("d", "from Preferences"))
            working := JSON.Stringify(PreferencesWindow.Working)
            AppSettings.DefineProp("Save", {Call: (*) => false})
            PreferencesWindow.Save(false)
            eq("not saved: the settings in use", texts() "|" (JSON.Stringify(PreferencesWindow.Working) == working), "a=edited c=1|1")
            AppSettings.DefineProp("Save", save)
            PreferencesWindow.Save(false)
            AppSettings.Data := JSON.Parse(FileRead(AppSettings.File, "UTF-8"))
            eq("snippets", texts(), "a=edited c=1 d=from Preferences")
            eq("favorite folder", AppSettings.Extension("QuickSwitch")["Favorites"].Length, savedData["Extensions"]["QuickSwitch"]["Favorites"].Length + 1)
            eq("hidden program", AppSettings.Feature("Applications")["Hidden"].Length, savedData["Features"]["Applications"]["Hidden"].Length + 1)
            eq("pinned item: once", AppSettings.Feature("Recent")["Pinned"].Length, savedData["Features"]["Recent"]["Pinned"].Length + 1)
        } finally {
            App.DefineProp("Restart", restart), PreferencesWindow.DefineProp("_ApplyAdminHelper", helper), AppSettings.DefineProp("Save", save)
            PreferencesWindow.Close()
            AppSettings.Data := savedData, AppSettings.File := savedFile, QuickSwitch.Options := savedOptions
            try DirDelete(folder, true)
        }
    }

    ; Preferences → Custom Commands: Alt+↑ / Alt+↓ in the list move the selected command; the change can be applied (#653)
    static PreferencesListMove() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesListMove." n, a, e)
        savedCommands := AppSettings.Data["CustomCommands"]
        AppSettings.Data["CustomCommands"] := [Map("Id", "mv1k2m4x", "Title", "One", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "")
            , Map("Id", "mv2k2m4x", "Title", "Two", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "")
            , Map("Id", "mv3k2m4x", "Title", "Three", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "")]
        PreferencesWindow.Show("Prefs.Page.Commands", -3000, -3000)
        try {
            list := PreferencesWindow._lists["CustomCommands"]
            titles() {
                text := ""
                for item in list.Items
                    text .= item["Title"] " "
                return Trim(text) "|" list.View.GetText(1, 1) "|" list.View.GetNext()
            }
            sendKey(vk) {                                                   ; as the keyboard does: posted to the focused list, Alt held (bit 29)
                PostMessage(0x104, vk, 0x20000001, list.View)               ; WM_SYSKEYDOWN
                Sleep(100)
            }
            list.View.Modify(2, "Select Focus")
            sendKey(0x26)                                                   ; Alt+↑
            eq("alt+up", titles(), "Two One Three|Two|1")
            eq("a change", PreferencesWindow._dirty, true)
            sendKey(0x26)
            eq("alt+up on the first row: nothing", titles(), "Two One Three|Two|1")
            sendKey(0x28), sendKey(0x28)                                    ; Alt+↓ twice
            eq("alt+down", titles(), "One Three Two|One|3")
            eq("move from the list object", list.Move.Call(-1) "|" titles(), "1|One Two Three|One|2")
        } finally {
            AppSettings.Data["CustomCommands"] := savedCommands
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Custom Commands with two rows selected (#907): Alt+↑ and Edit do nothing, the Delete key asks once, naming both,
    ; and Yes deletes both
    static PreferencesListMultiDelete() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesListMultiDelete." n, a, e)
        savedCommands := AppSettings.Data["CustomCommands"]
        AppSettings.Data["CustomCommands"] := []
        for title in ["One", "Two", "Three", "Four"]
            AppSettings.Data["CustomCommands"].Push(Map("Id", "md" A_Index "k2m4x", "Title", title, "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", ""))
        seen := {Question: ""}
        PreferencesWindow.Show("Prefs.Page.Commands", -3000, -3000)
        try {
            list := PreferencesWindow._lists["CustomCommands"]
            titles() {
                text := ""
                for item in list.Items
                    text .= item["Title"] " "
                return Trim(text)
            }
            Sleep(400)                                                      ; only changes 300 ms after opening count (see PreferencesWindow.Show)
            list.View.Modify(1, "Select Focus"), list.View.Modify(3, "Select")
            eq("two selected", list.View.GetCount("S"), 2)
            eq("selected item: none of several", list.Selected.Call(), "")
            PostMessage(0x104, 0x26, 0x20000001, list.View)                 ; WM_SYSKEYDOWN Alt+↑
            Sleep(100)
            eq("alt+up with two selected: nothing", titles(), "One Two Three Four")
            SetTimer(Answer, -100)
            SetTimer(GiveUp, -15000)                                        ; no question: closed, so the test fails instead of hanging the run
            PostMessage(0x100, 0x2E, 0x01530001, list.View)                 ; WM_KEYDOWN Delete
            Loop 60
                if (titles() = "Two Four" || A_Index = 60)
                    break
                else
                    Sleep(50)
            SetTimer(GiveUp, 0)
            eq("asked once, naming both", (InStr(seen.Question, I18n.T("Prefs.ConfirmDeleteMany", 2)) > 0) "|" (InStr(seen.Question, "- One") > 0)
                "|" (InStr(seen.Question, "- Three") > 0) "|" (InStr(seen.Question, "- Two") > 0), "1|1|1|0")
            eq("both deleted", titles(), "Two Four")
            eq("a change", PreferencesWindow._dirty, true)
            eq("the row where they were selected", list.View.GetCount("S") "|" list.View.GetNext(), "1|1")
        } finally {
            AppSettings.Data["CustomCommands"] := savedCommands
            PreferencesWindow.Close()
        }
        Shown() {
            DetectHiddenWindows(false)
            hwnd := WinExist("ahk_class #32770 ahk_pid " ProcessExist())
            return (hwnd && DllCall("IsWindowVisible", "Ptr", hwnd)) ? hwnd : 0
        }
        Answer() {
            if !(box := Shown())
                return SetTimer(Answer, -100)
            seen.Question := WinGetText(box)
            PostMessage(0x111, 6, 0, box)                                   ; WM_COMMAND IDYES
        }
        GiveUp() {
            SetTimer(Answer, 0)
            if (box := Shown())
                WinClose(box)
        }
    }

    ; Preferences → Scripts, below the list: the selected script's description, then what it needs, where it connects and its path
    ; (PrefsListPages.ScriptDetail); the Chinese description for a Chinese UI; a script without library lines shows its path only
    static ScriptDetail() {
        eq := (n, a, e) => TestRunner.Equal("ScriptDetail." n, a, e)
        meta := Map("description", "Live translation", "description_zh", "边打字边翻译", "requires", "A DeepL key", "requires_zh", "DeepL key",
            "network", "api.deepl.com")
        script := {Path: "C:\S\Translate.ahk", Meta: meta}
        saved := I18n.Lang
        try {
            I18n.Init("en")
            eq("english", PrefsListPages.ScriptDetail(script), "Live translation`nNeeds: A DeepL key · Connects to: api.deepl.com · C:\S\Translate.ahk")
            I18n.Init("zh-CN")
            eq("chinese", PrefsListPages.ScriptDetail(script), "边打字边翻译`n需要: DeepL key · 联网: api.deepl.com · C:\S\Translate.ahk")
            I18n.Init("en")
            eq("no network", PrefsListPages.ScriptDetail({Path: "C:\S\a.bat", Meta: Map("network", "none")}), "No network · C:\S\a.bat")
            eq("plain script", PrefsListPages.ScriptDetail({Path: "C:\S\b.ahk", Meta: Map("title", "B")}), "C:\S\b.ahk")
            eq("no meta", PrefsListPages.ScriptDetail({Path: "C:\S\c.ahk"}), "C:\S\c.ahk")
        } finally
            I18n.Init(saved)
        ; refilling the list ("Open Scripts Folder") leaves no row selected: the details of the one selected before are cleared
        savedControls := [PrefsListPages._scriptList, PrefsListPages._scriptDetail, PrefsListPages._scriptTip], PrefsListPages._scriptButtons := []   ; (those of a window closed before)
        window := Gui()
        try {
            PrefsListPages._scriptList := window.AddListView("w300 h100", ["Name", "Keyword", "Argument", "Types", "Mode", "File"])
            PrefsListPages._scriptDetail := window.AddText("w300 r4 0x180", "Live translation")
            PrefsListPages._scriptDetail.GetPos(, , , &fixedH)
            tip := PrefsListPages._scriptTip := InfoTip.Add([PrefsListPages._scriptDetail], PrefsListPages._scriptDetail, "", "")
            PrefsListPages._FillScripts()
            PrefsListPages._scriptDetail.GetPos(, , , &h)
            eq("cleared on refill", PrefsListPages._scriptDetail.Value "|" h, "|" fixedH)
            long := "", savedRows := PrefsListPages._scriptRows
            Loop 60
                long .= "a long description "
            PrefsListPages._scriptRows := [{Title: "Long", Path: "C:\S\long.ahk", Meta: Map("description", long)}, {Title: "Short", Path: "C:\S\b.ahk"}]
            PrefsListPages._ShowScriptDetail(1), eq("cut off: whole beside it, under the script's name", tip.Title "|" (InStr(tip.Text, "long.ahk") > 0), "Long|1")
            PrefsListPages._ShowScriptDetail(2), eq("not cut off: nothing", tip.Text, ""), PrefsListPages._scriptRows := savedRows
        } finally {
            PrefsListPages._scriptList := savedControls[1], PrefsListPages._scriptDetail := savedControls[2], PrefsListPages._scriptTip := savedControls[3]
            window.Destroy()
        }
        ; scripts in subfolders (#975): the Folder column (only then), the filter box (any column, the folder too), rows -> scripts
        root := A_Temp "\ALTRun-prefs-script-folders"
        try DirDelete(root, true)
        DirCreate(root "\Tools")
        FileAppend("; @altrun.title Backup`n", root "\backup.ahk", "UTF-8"), FileAppend("; @altrun.title OCR`n", root "\Tools\ocr.ahk", "UTF-8")
        setting := AppSettings.Feature("Scripts")
        saved := [PrefsListPages._scriptList, PrefsListPages._scriptDetail, PrefsListPages._scriptFilter, ScriptProvider.Folder, ScriptProvider.Scripts, setting["Subfolders"]]
        window := Gui()
        try {
            list := PrefsListPages._scriptList := window.AddListView("w400 h100", ["Name", "Keyword", "Argument", "Types", "Mode", "Folder", "File"])
            PrefsListPages._scriptDetail := "", filter := PrefsListPages._scriptFilter := window.AddEdit("w100")
            ScriptProvider.Folder := root, setting["Subfolders"] := 0
            PrefsListPages._FillScripts()
            eq("subfolders off: no Folder column", list.GetCount() "|" SendMessage(0x101D, 5, 0, list.Hwnd), "1|0")   ; LVM_GETCOLUMNWIDTH
            setting["Subfolders"] := 1
            PrefsListPages._FillScripts()
            eq("subfolders on: the Folder column", list.GetCount() "|" list.GetText(2, 6) "|" list.GetText(2, 7) "|" (SendMessage(0x101D, 5, 0, list.Hwnd) > 0), "2|Tools|ocr.ahk|1")
            filter.Value := "tools"
            PrefsListPages._FillScripts(false)
            eq("filtered by folder: the row's script", list.GetCount() "|" PrefsListPages._ScriptAt(1).Name, "1|Tools\ocr.ahk")
            filter.Value := "nothing like it"
            PrefsListPages._FillScripts(false)
            eq("filtered out: no rows, no script", list.GetCount() "|" PrefsListPages._ScriptAt(1), "0|")
            ; searching reads the folder again when it changed (ScriptProvider.Search), also while the page shows the list from before
            filter.Value := ""
            PrefsListPages._FillScripts(false)
            FileDelete(root "\backup.ahk"), ScriptProvider.Load()
            opens(row) {
                try return PrefsListPages._ScriptAt(row).Name
                catch as e
                    return e.Message
            }
            eq("a script gone since: each row's own script", ScriptProvider.Scripts.Length "|" list.GetText(1, 1) "=" opens(1) "|" list.GetText(2, 1) "=" opens(2)
                , "1|Backup=backup.ahk|OCR=Tools\ocr.ahk")
        } finally {
            PrefsListPages._scriptList := saved[1], PrefsListPages._scriptDetail := saved[2], PrefsListPages._scriptFilter := saved[3]
            ScriptProvider.Folder := saved[4], ScriptProvider.Scripts := saved[5], setting["Subfolders"] := saved[6]
            window.Destroy()
            try DirDelete(root, true)
        }
    }

    ; The URL column of the web searches: several addresses, one per line in the box, in one line
    static UrlCell() {
        for name, case_ in Map("one", ["https://a.com/?q={query}", "https://a.com/?q={query}"], "two", ["https://a.com`nhttps://b.com", "https://a.com  |  https://b.com"]
            , "CRLF, an empty line, spaces, the end", [" https://a.com `r`n`r`n  https://b.com`r`nhttps://c.com`r`n", "https://a.com  |  https://b.com  |  https://c.com"], "none", ["", ""])
            TestRunner.Equal("UrlCell." name, PrefsListPages.UrlCell(case_[1]), case_[2])
    }

    ; "Add Examples" / "Add Built-ins" on the list pages: only the defaults missing from the list are added, the rest are counted as skipped
    static ListExamples() {
        eq := (n, a, e) => TestRunner.Equal("ListExamples." n, a, e)
        pages := [["Hotkeys", (item) => PrefsListPages.HotkeyKeys(item)], ["CustomCommands", (item) => PrefsListPages.CommandKeys(item)]
            , ["Snippets", (item) => PrefsListPages.SnippetKeys(item)], ["Features.WebSearch.Engines", (item) => PrefsListPages.EngineKeys(item)]
            , ["ContentTypes", (item) => PrefsListPages.SelectionTypeKeys(item)]]
        for page in pages {
            defaults := PreferencesWindow.GetPath(AppSettings.Defaults(), page[1])
            items := []
            result := PrefsForm.AddMissing(items, defaults, page[2])
            eq(page[1] ": empty list gets all", result.Added "|" result.Skipped "|" items.Length, defaults.Length "|0|" defaults.Length)
            result := PrefsForm.AddMissing(items, PreferencesWindow.GetPath(AppSettings.Defaults(), page[1]), page[2])
            eq(page[1] ": again adds none", result.Added "|" result.Skipped "|" items.Length, "0|" defaults.Length "|" defaults.Length)
        }

        hotkeys := [Map("Key", "!^F", "Action", "ToggleWindow", "WinTitle", "")       ; Ctrl+Alt+F in another order and case: the same key
                  , Map("Key", "^r", "Action", "ToggleWindow", "WinTitle", "")         ; Ctrl+R everywhere: not the same as Ctrl+R only in ALTRun
                  , Map("Key", "~^!#v", "Action", "ToggleWindow", "WinTitle", "")]     ; ~ doesn't change the key
        result := PrefsForm.AddMissing(hotkeys, AppSettings.Defaults()["Hotkeys"], (item) => PrefsListPages.HotkeyKeys(item))
        eq("hotkeys: counts", result.Added "|" result.Skipped, "4|2")
        eq("hotkeys: own kept first", hotkeys[1]["Action"] "|" hotkeys.Length, "ToggleWindow|7")
        eq("hotkeys: added in order", hotkeys[4]["Key"] "|" hotkeys[7]["Key"] "|" hotkeys[7]["WinTitle"], "^!r|^r|ALTRun")
        eq("hotkey key", PrefsListPages.HotkeyKeys(Map("Key", "+^!A", "WinTitle", " ahk_exe a.exe "))[1], "^!+a|ahk_exe a.exe")
        eq("hotkey empty", PrefsListPages.HotkeyKeys(Map("Key", "", "WinTitle", "x"))[1], "")
        sameWindow := [Map("Key", "^R", "WinTitle", "altrun")]                          ; window names compared regardless of case
        eq("hotkeys: window case", PrefsForm.AddMissing(sameWindow, [Map("Key", "^r", "WinTitle", "ALTRun")], (item) => PrefsListPages.HotkeyKeys(item)).Added, 0)

        commands := [Map("Title", "notepad", "Keyword", "")                             ; the same title (any case)
                   , Map("Title", "My downloads", "Keyword", "x, DL")                    ; one of several keywords
                   , Map("Title", "", "Keyword", "")]                                    ; an empty title matches nothing
        result := PrefsForm.AddMissing(commands, AppSettings._DefaultCommands(), (item) => PrefsListPages.CommandKeys(item))
        eq("commands: counts", result.Added "|" result.Skipped, (AppSettings._DefaultCommands().Length - 2) "|2")

        snippets := [Map("Name", "Mine", "Keyword", "THX"), Map("Name", "today's date", "Keyword", "d")]
        result := PrefsForm.AddMissing(snippets, AppSettings._DefaultSnippets(), (item) => PrefsListPages.SnippetKeys(item))
        eq("snippets: counts", result.Added "|" result.Skipped, (AppSettings._DefaultSnippets().Length - 2) "|2")

        engines := [Map("Id", "", "Keyword", "g", "Title", "My search")                  ; a keyword of a built-in engine, taken by the user's own one
                  , Map("Id", "bing", "Keyword", "b", "Title", "Bing")]                  ; a built-in one with its keyword changed
        result := PrefsForm.AddMissing(engines, AppSettings._DefaultEngines(), (item) => PrefsListPages.EngineKeys(item))
        eq("engines: counts", result.Added "|" result.Skipped, (AppSettings._DefaultEngines().Length - 2) "|2")
        eq("engines: no empty key", PrefsListPages.EngineKeys(Map("Id", "", "Keyword", ""))[1], "")
    }

    ; Custom command editor: with the type set to "Folder" the browse button chooses a folder
    static BrowseKind() {
        eq := (n, a, e) => TestRunner.Equal("BrowseKind." n, a, e)
        fields := CustomCommandProvider.EditorFields()
        eq("target has rule", fields[3].FolderWhen[2], "Folder")
        controls := Map("Type", {Value: 2})                                  ; item 2 = Folder
        eq("folder type", ItemEditor.KindFor(fields[3].FolderWhen, fields, controls), "folder")
        controls["Type"].Value := 1
        eq("file type", ItemEditor.KindFor(fields[3].FolderWhen, fields, controls), "file")
        controls["Type"].Value := 4
        eq("url type", ItemEditor.KindFor(fields[3].FolderWhen, fields, controls), "file")
        eq("no such field", ItemEditor.KindFor(["Nope", "Folder"], fields, controls), "file")
    }

    ; A custom command's "Selection types" (#434): a box of type names with a menu that checks / unchecks each, saved only when set
    static CommandSelectionField() {
        eq := (n, a, e) => TestRunner.Equal("CommandSelectionField." n, a, e)
        shown := ""
        fields := CustomCommandProvider.EditorFields()
        field := fields[fields.Length]
        eq("last field", field.Key "|" field.Type "|" field.OmitEmpty "|" field.ButtonLabel, "ContentTypes|tags|1|Types")
        eq("tags text", ItemEditor.TagsText(" PO,pdf ,, po , Images") "|" ItemEditor.TagsText(["IP", "Email"]), "PO, pdf, Images|IP, Email")
        eq("toggle on", ItemEditor.ToggleTag("PO", "Email"), "PO, Email")
        eq("toggle off (any case)", ItemEditor.ToggleTag("PO, email, IP", "Email"), "PO, IP")
        eq("toggle the last off", ItemEditor.ToggleTag("Email", "email"), "")
        savedTypes := AppSettings.Data["ContentTypes"]
        AppSettings.Data["ContentTypes"] := [Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d+$")]
        try {
            names := ""
            for each in SelectionActions.TypeNamesForEditor()
                names .= each "|"
            eq("menu names: built-in, then the user's", names, "Text|Url|File|Folder|Files|-|PO|")
            box := {Value: "po, Files"}
            tagMenu := ItemEditor._TagMenu(field, box)
            eq("menu checks what is in the box", tagMenu[1].Checked "|" tagMenu[5].Checked "|" tagMenu[7].Checked "|" tagMenu[6], "0|1|1|-")
            tagMenu[1].Click.Call("", "")
            eq("menu click adds", box.Value, "po, Files, Text")
            eq("known types: no warning", SelectionActions.UnknownTypesWarning("text, PO"), "")
            eq("unknown type warned", SelectionActions.UnknownTypesWarning("PO, Invoice, PDFs"), "Not a content type: Invoice, PDFs. Add it in Preferences → Content Types, or the command won't be shown for it.")
            ; the dialog itself: what is typed is tidied, and an empty box leaves no "ContentTypes" key
            edited := CoreFieldsDialog(Map("Title", "Ping", "Type", "Command", "Target", "cmd.exe", "Arguments", "", "Keyword", "", "ContentTypes", "IP"), "Text ,po,")
            eq("shown in the box", shown, "IP")
            eq("saved tidied", IsObject(edited) ? edited["ContentTypes"] : "no result", "Text, po")
            edited := CoreFieldsDialog(Map("Title", "Ping", "Type", "Command", "Target", "cmd.exe", "Arguments", "", "Keyword", "", "ContentTypes", "IP"), "")
            eq("emptied: key removed", IsObject(edited) ? edited.Has("ContentTypes") : "no result", false)
            edited := CoreFieldsDialog(Map("Title", "Notes", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", ""), "")
            eq("never set: no key", IsObject(edited) ? edited.Has("ContentTypes") : "no result", false)
            edited := CoreFieldsDialog(Map("Title", "Notes", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "", "ContentTypes", ["Text", "PO"]), "keep")
            eq("an array is shown joined", shown, "Text, PO")
            eq("kept as text", IsObject(edited) ? edited["ContentTypes"] : "no result", "Text, PO")
        } finally
            AppSettings.Data["ContentTypes"] := savedTypes

        ; Opens the command editor with item, types into "Selection types" ("keep" leaves it as shown), clicks OK; the edited Map or "".
        ; shown: what the box showed when the dialog opened
        CoreFieldsDialog(item, typed) {
            shown := ""
            SetTimer(Fill, -200)
            return ItemEditor.Edit(ItemEditor.Owner(), "Selection Field Test", fields, item)
            Fill() {
                if !(hwnd := WinExist("Selection Field Test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist())) {
                    SetTimer(Fill, -100)
                    return
                }
                selectionBox := ControlGetHwnd("Edit5", hwnd)                ; Title, Target, Arguments, Keyword, Selection (Type is a drop-down list)
                shown := ControlGetText(selectionBox)
                if (typed != "keep")
                    ControlSetText(typed, selectionBox)
                PostMessage(0xF5, 0, 0, ControlGetHwnd("OK", hwnd))          ; BM_CLICK
            }
        }
    }

    ; A command's "Triggers" line and its hotkeys (8.2): the text, writing the dialog's draft back, and the dialog itself
    static CommandTriggers() {
        eq := (n, a, e) => TestRunner.Equal("CommandTriggers." n, a, e)
        savedLang := I18n.Lang
        I18n.Init("en")
        hk(key, id := "pg7k2m4x", winTitle := "") => Map("Key", key, "Action", "custom:" id, "SearchText", "", "WinTitle", winTitle)
        eq("all three", CustomCommandProvider.TriggerText(Map("Keyword", "ping, pg", "ContentTypes", "IP,Text files"), [hk("^!p"), hk("~#p", , "ahk_exe x.exe")])
            , "Keyword ping, pg · Content types IP, Text files · Hotkey Ctrl+Alt+P, Win+P")
        eq("hotkey only", CustomCommandProvider.TriggerText(Map("Keyword", " "), [hk("^!p")]), "Hotkey Ctrl+Alt+P")
        eq("none", CustomCommandProvider.TriggerText(Map("Title", "x"), [hk("")]), "Only found by its name in the search")

        ; the draft written back: edited in place, deleted, added at the end; the other hotkeys untouched
        other := Map("Key", "!q", "Action", "Lock", "WinTitle", "")
        first := hk("^!p"), second := hk("^!o")
        hotkeys := [first, other, second]
        draft := [{Entry: hk("^!+p"), Original: first}, {Entry: hk("^!n"), Original: ""}]
        eq("changed", CustomCommandProvider.MergeHotkeys(hotkeys, "custom:pg7k2m4x", draft), true)
        keys := ""
        for entry in hotkeys
            keys .= entry["Key"] "|"
        eq("merged", keys, "^!+p|!q|^!n|")
        eq("edited in place (the list keeps the same Map)", ObjPtr(hotkeys[1]) = ObjPtr(first) && ObjPtr(hotkeys[2]) = ObjPtr(other), true)
        eq("unchanged", CustomCommandProvider.MergeHotkeys(hotkeys, "custom:pg7k2m4x", [{Entry: hk("^!+p"), Original: hotkeys[1]}, {Entry: hk("^!n"), Original: hotkeys[3]}]), false)
        eq("all deleted", CustomCommandProvider.MergeHotkeys(hotkeys, "custom:pg7k2m4x", []) "|" hotkeys.Length, "1|1")

        ; the dialog: a new command gets its Id when it opens, the line shows its triggers and follows the keyword typed; Cancel changes nothing
        settings := {Commands: [Map("Id", "taken001", "Title", "A")], Hotkeys: [other], Value: (path) => ""}
        seen := {Text: "", Typed: "", Fits: false, Button: "", Icon: false}
        try Dialogs()
        finally I18n.Init(savedLang)                                        ; a failure in a dialog doesn't leave the language changed for the tests after this one

        Dialogs() {
            result := Dialog(CustomCommandProvider.NewCommand(), true)
            eq("new: an Id", IsObject(result) && AppSettings.IsId(result.Command["Id"]) && result.Command["Id"] != "taken001", true)
            eq("new: no Triggers key saved", IsObject(result) && !result.Command.Has("Triggers"), true)
            eq("new: no Icon key saved (the default icon)", IsObject(result) && !result.Command.Has("Icon"), true)
            eq("new: no hotkeys changed", IsObject(result) && !result.HotkeysChanged && settings.Hotkeys.Length = 1, true)
            eq("line when opened", seen.Text, "Only found by its name in the search")
            eq("line follows the keyword", seen.Typed, "Keyword np")
            eq("button", seen.Button, "Set Hotkey...")
            eq("fits", seen.Fits, true)
            existing := Map("Id", "pg7k2m4x", "Title", "Ping", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ping {query}", "Keyword", "ping", "ContentTypes", "IP")
            settings.Hotkeys.Push(hk("^!p"))
            eq("cancelled", Dialog(existing, false), "")
            eq("existing: its hotkey on the line", seen.Text, "Keyword ping · Content types IP · Hotkey Ctrl+Alt+P")
            eq("icon button at the end of the title row, showing the target's icon", seen.Icon, true)
            for language in I18n.Languages() {                                  ; the line and its button inside the window in every language
                I18n.Init(language[1])
                Dialog(existing, false)
                eq(language[1] " fits", seen.Fits, true)
            }
        }

        ; Opens the dialog, notes the line (and after typing a keyword), whether everything is inside the window, then OK / Cancel
        Dialog(item, ok) {
            SetTimer(Look, -200)
            SetTimer(GiveUp, -15000)                                        ; still open then: closed, so the test fails instead of hanging the run
            result := CustomCommandProvider.EditDialog(ItemEditor.Owner(), "Triggers Test", item, settings)
            SetTimer(GiveUp, 0)
            return result
            GiveUp() {
                DetectHiddenWindows(true)
                if (hwnd := WinExist("Triggers Test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist())) {
                    seen.Text := "(still open after 15 s)", seen.Fits := false
                    GuiFromHwnd(hwnd).Destroy()
                }
            }
            Look() {
                DetectHiddenWindows(false)                                  ; only once shown: being built, it would only be hidden by WM_CLOSE (no Close handler yet) and shown again
                if !(hwnd := WinExist("Triggers Test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist())) || !DllCall("IsWindowVisible", "Ptr", hwnd) {
                    SetTimer(Look, -100)
                    return
                }
                g := GuiFromHwnd(hwnd)
                box := "", fits := true, iconButton := ""
                WinGetClientPos(, , &clientW, &clientH, hwnd)
                for ctrl in g {
                    ctrl.GetPos(&x, &y, &w, &h)
                    fits := fits && x + w <= clientW && y + h <= clientH
                    if (ctrl.Type = "Button" && ctrl.Text = I18n.T("Prefs.Col.Icon"))
                        iconButton := ctrl
                    if (ctrl.Type = "Edit" && ControlGetStyle(ctrl) & 0x800)   ; ES_READONLY: the Triggers line
                        box := ctrl
                    if (ctrl.Type = "Button" && ctrl.Text = I18n.T("Cmd.SetHotkey")) {
                        seen.Button := ctrl.Text
                        box.GetPos(&boxX, &boxY, &boxW)
                        fits := fits && x >= boxX + boxW && Abs(y - boxY) <= 4
                    }
                }
                seen.Fits := fits
                seen.Text := IsObject(box) ? box.Value : "(no line)"
                seen.Icon := false
                if IsObject(iconButton) {                                    ; right of the title box, level with it; BM_GETIMAGE: an icon is shown
                    ControlGetPos(&titleX, &titleY, &titleW, , "Edit1", hwnd)
                    iconButton.GetPos(&x, &y)
                    seen.Icon := x >= titleX + titleW && Abs(y - titleY) <= 4 && SendMessage(0xF6, 1, 0, iconButton) != 0
                }
                if ok {
                    ControlSetText("np", ControlGetHwnd("Edit4", hwnd))        ; Title, Target, Arguments, Keyword (Type is a drop-down list)
                    Sleep(50)
                    seen.Typed := box.Value
                    ControlSetText("Notepad", ControlGetHwnd("Edit1", hwnd))
                    ControlSetText("notepad.exe", ControlGetHwnd("Edit2", hwnd))
                    for ctrl in g                                           ; the button (the line's description mentions "OK" too)
                        if (ctrl.Type = "Button" && ctrl.Text = "OK") {
                            PostMessage(0xF5, 0, 0, ctrl)                   ; BM_CLICK; then stop: the dialog may close before the next control is read
                            break
                        }
                } else
                    WinClose(hwnd)
            }
        }
    }

    ; The command edit dialog asks before saving placeholders that won't work: Yes saves, No goes back to the dialog
    static CommandPlaceholderQuestion() {
        eq := (n, a, e) => TestRunner.Equal("CommandPlaceholderQuestion." n, a, e)
        savedLang := I18n.Lang
        I18n.Init("en")
        settings := {Commands: [], Hotkeys: [], Value: (path) => ""}
        command := Map("Id", "pe7k2m4x", "Title", "Echo", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k echo {selection} {date}", "Keyword", "e")
        seen := {Question: "", Answer: ""}
        try {
            result := OpenAndAnswer("Yes")
            eq("asked: {selection}", InStr(seen.Question, "{selection} isn't replaced in commands") > 0, true)
            eq("asked: {date}", InStr(seen.Question, "Not a placeholder in commands: {date}.") > 0, true)
            eq("asked: save anyway", InStr(seen.Question, I18n.T("Editor.SaveAnyway")) > 0, true)
            eq("Yes: saved", IsObject(result) ? result.Command["Arguments"] : "no result", "/k echo {selection} {date}")
            result := OpenAndAnswer("No")
            eq("No: back in the dialog", seen.Answer, "still open")
            eq("No: then closed, nothing saved", result, "")
        } finally I18n.Init(savedLang)

        ; Opens the dialog, clicks OK, answers the question, then (after No) closes the dialog; the dialog's result
        OpenAndAnswer(answer) {
            seen.Question := "", seen.Answer := ""
            SetTimer(PressOk, -200)
            SetTimer(GiveUp, -15000)                                        ; still open then: closed, so the test fails instead of hanging the run
            result := CustomCommandProvider.EditDialog(ItemEditor.Owner(), "Placeholder Test", command, settings)
            SetTimer(GiveUp, 0)
            return result
            Shown(class) {
                DetectHiddenWindows(false)
                hwnd := WinExist("Placeholder Test ahk_class " class " ahk_pid " ProcessExist())
                return (hwnd && DllCall("IsWindowVisible", "Ptr", hwnd)) ? hwnd : 0
            }
            PressOk() {
                if !(hwnd := Shown("AutoHotkeyGUI"))
                    return SetTimer(PressOk, -100)
                for ctrl in GuiFromHwnd(hwnd)
                    if (ctrl.Type = "Button" && ctrl.Text = "OK") {
                        PostMessage(0xF5, 0, 0, ctrl)                       ; BM_CLICK; then stop: the dialog may close before the next control is read
                        break
                    }
                SetTimer(AnswerQuestion, -200)
            }
            AnswerQuestion() {
                if !(box := Shown("#32770"))
                    return SetTimer(AnswerQuestion, -100)
                seen.Question := WinGetText(box)
                PostMessage(0x111, (answer = "Yes") ? 6 : 7, 0, box)       ; WM_COMMAND IDYES / IDNO
                if (answer = "No")
                    SetTimer(CloseAfterNo, -100)
            }
            CloseAfterNo() {                                                ; only once the question has returned: the Target box got the focus back
                if !(hwnd := Shown("AutoHotkeyGUI"))
                    return
                try focused := ControlGetClassNN(ControlGetFocus(hwnd))
                catch
                    focused := ""
                if (focused != "Edit2")                                     ; Title, Target, ... (closing the window under the open question would break it)
                    return SetTimer(CloseAfterNo, -100)
                seen.Answer := "still open"
                WinClose(hwnd)
            }
            GiveUp() {
                DetectHiddenWindows(true)
                if (box := WinExist("Placeholder Test ahk_class #32770 ahk_pid " ProcessExist()))
                    WinClose(box)
                if (hwnd := WinExist("Placeholder Test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist()))
                    GuiFromHwnd(hwnd).Destroy()
            }
        }
    }

    ; Preferences -> Appearance -> Import Theme: which files are refused, and the theme list after a file was written (a new thumbnail,
    ; or the old one's picture replaced when a theme of that name was there) with it selected
    static ThemeImport() {
        eq := (n, a, e) => TestRunner.Equal("ThemeImport." n, a, e)
        dir := A_Temp "\ALTRunThemeImport" A_TickCount
        DirCreate(dir)
        g := ""
        try {
            FileAppend('{"Base": "Dark", "SelectedBackground": "1D4ED8", "Opacity": 240}', dir "\Good.json", "UTF-8")
            FileAppend('{"Base": "Dark", "Opacity": 240,}', dir "\Comma.json", "UTF-8")
            FileAppend('[1, 2]', dir "\List.json", "UTF-8")
            eq("good file", PrefsPages.ThemeFileProblem(dir "\Good.json"), "")
            eq("JSON error names the line", RegExMatch(PrefsPages.ThemeFileProblem(dir "\Comma.json"), "^JSON: line 1\b") > 0, true)
            eq("not an object", PrefsPages.ThemeFileProblem(dir "\List.json"), "JSON: not an object")
            eq("missing file", PrefsPages.ThemeFileProblem(dir "\None.json") != "", true)

            themes := ["Light", "Dark"]
            g := Gui()
            list := g.AddListView("w400 h200 Icon -Multi", ["Theme"])
            list.SetImageList(ThemePreview.ImageList(themes, 56, 38), 0)
            for index, themeName in themes
                list.Add("Icon" index, themeName)
            list.Modify(1, "Select")
            image := (row) => (item := Buffer(A_PtrSize = 8 ? 88 : 60, 0), NumPut("UInt", 0x2, "Int", row - 1, item)        ; LVM_GETITEMW, LVIF_IMAGE
                , SendMessage(0x104B, 0, item.Ptr, list), NumGet(item, (A_PtrSize = 8 ? 24 : 20) + A_PtrSize + 4, "Int"))
            PrefsPages._ShowTheme(list, themes, "Good")
            eq("new theme added", list.GetCount() "|" themes.Length "|" themes[3], "3|3|Good")
            eq("new theme selected", list.GetNext() "|" list.GetNext(list.GetNext()), "3|0")
            first := image(3)
            PrefsPages._ShowTheme(list, themes, "Dark")                     ; a theme of that name was there: no second row, a new picture
            eq("existing theme not added again", list.GetCount() "|" themes.Length, "3|3")
            eq("existing theme selected", list.GetNext() "|" list.GetNext(list.GetNext()), "2|0")
            eq("existing theme gets a new picture", image(2) > first, true)

            savedDir := ThemeManager.UserDir                                ; Edit Online: the address for the website's theme builder
            ThemeManager.UserDir := dir
            try {
                eq("address: built-in", PrefsPages.ThemeAddress("Dark"), "theme=%7B%22Base%22%3A%22Dark%22%7D&name=Dark%20Custom")
                eq("address: user theme, compact", PrefsPages.ThemeAddress("Good")
                    , "theme=" Url.Encode('{"Base": "Dark","Opacity": 240,"SelectedBackground": "1D4ED8"}') "&name=Good")
                eq("address: user theme has no line breaks or BOM", RegExMatch(PrefsPages.ThemeAddress("Good"), "%0A|%0D|%EF%BB%BF") > 0, false)
                eq("address: unreadable file as it is", PrefsPages.ThemeAddress("Comma"), "theme=" Url.Encode(FileRead(dir "\Comma.json", "UTF-8")) "&name=Comma")
                FileAppend('{"Base": "Dark", "Title": "FFFFFF"}', dir "\Dark.json", "UTF-8")
                eq("address: user theme named like a built-in one", InStr(PrefsPages.ThemeAddress("Dark"), "Title") > 0 && InStr(PrefsPages.ThemeAddress("Dark"), "&name=Dark") > 0, true)
            } finally {
                ThemeManager.UserDir := savedDir
            }
        } finally {
            if IsObject(g)
                g.Destroy()
            try DirDelete(dir, true)
        }
    }

    static ThemeGallery() {
        eq := (n, a, e) => TestRunner.Equal("ThemeGallery." n, a, e)
        pixel(hbm, x, y) {
            dc := DllCall("CreateCompatibleDC", "Ptr", 0, "Ptr")
            old := DllCall("SelectObject", "Ptr", dc, "Ptr", hbm, "Ptr")
            value := DllCall("GetPixel", "Ptr", dc, "Int", x, "Int", y, "UInt")
            DllCall("SelectObject", "Ptr", dc, "Ptr", old), DllCall("DeleteDC", "Ptr", dc)
            return value
        }
        for themeName in ThemeManager.Names() {
            hbm := ThemePreview.ForName(themeName, 112, 76)
            TestRunner.True("ThemeGallery.bitmap " themeName, hbm != 0)
            theme := ThemeManager.Resolve(themeName = "System" ? "Light" : themeName)
            if (hbm && themeName != "System") {
                eq("background " themeName, pixel(hbm, 56, 6), Win.ColorToBgr(theme["Background"]))
                eq("selected row " themeName, pixel(hbm, 104, 26), Win.ColorToBgr(theme["SelectedBackground"]))
            }
            if hbm
                DllCall("DeleteObject", "Ptr", hbm)
        }
        il := ThemePreview.ImageList(["Dark"], 112, 76)                       ; drawn through the image list: the background is opaque (GDI+ rounded corners mustn't make it transparent)
        screen := DllCall("GetDC", "Ptr", 0, "Ptr")
        dc := DllCall("CreateCompatibleDC", "Ptr", screen, "Ptr"), canvas := DllCall("CreateCompatibleBitmap", "Ptr", screen, "Int", 112, "Int", 76, "Ptr")
        DllCall("ReleaseDC", "Ptr", 0, "Ptr", screen)
        oldCanvas := DllCall("SelectObject", "Ptr", dc, "Ptr", canvas, "Ptr")
        rect := Buffer(16), NumPut("Int", 0, "Int", 0, "Int", 112, "Int", 76, rect)
        DllCall("FillRect", "Ptr", dc, "Ptr", rect, "Ptr", DllCall("GetStockObject", "Int", 0, "Ptr"))   ; white
        DllCall("comctl32\ImageList_Draw", "Ptr", il, "Int", 0, "Ptr", dc, "Int", 0, "Int", 0, "UInt", 0)   ; ILD_NORMAL
        eq("image list background opaque", DllCall("GetPixel", "Ptr", dc, "Int", 56, "Int", 6, "UInt"), Win.ColorToBgr(ThemeManager.Resolve("Dark")["Background"]))
        DllCall("SelectObject", "Ptr", dc, "Ptr", oldCanvas), DllCall("DeleteObject", "Ptr", canvas), DllCall("DeleteDC", "Ptr", dc)
        DllCall("comctl32\ImageList_Destroy", "Ptr", il)
        hbm := ThemePreview.ForName("System", 112, 76)                      ; Light on the left half, Dark on the right
        eq("system left", pixel(hbm, 20, 6), Win.ColorToBgr(ThemeManager.Defaults()["Background"]))
        eq("system right", pixel(hbm, 100, 6), Win.ColorToBgr(ThemeManager.Resolve("Dark")["Background"]))
        DllCall("DeleteObject", "Ptr", hbm)

        PreferencesWindow.Show(1, -3000, -3000)
        PreferencesWindow.BuildAll()                                         ; pages are built when needed: build them all before checking each page
        Sleep(400)                                                          ; only changes 300 ms after opening count (see PreferencesWindow.Show)
        focused := DllCall("GetFocus", "Ptr")                               ; on opening the focus is in the page list (↑ ↓ switch pages without changing the first page's settings)
        eq("focus on page list", focused = PreferencesWindow.PageList.Hwnd, true)
        info := PreferencesWindow.InputInfo()                              ; the log line of a page switch (pages switched now and then without a click)
        matched := RegExMatch(info, "^\(buttons: [^,]+, idle keyboard \d+ ms, idle any \d+ ms, prior key [^,]*, cursor row \d+, focus page list, active [01], last input [^)]*\)$") > 0
        eq("page switch input info", matched ? "ok" : info, "ok")
        ; the last key / click the page list got: ↓ posted to the list switches to page 2 and is noted (the log is on for the note)
        saved := [Logger.Enabled, Logger.File], Logger.Enabled := true, Logger.File := A_Temp "\ALTRun-test-pagekey.log"
        try {
            PostMessage(0x100, 0x28, 0x01500001, PreferencesWindow.PageList)  ; WM_KEYDOWN ↓: repeat 1, scan 0x50, extended
            Sleep(100)
            eq("key switches page", PreferencesWindow._page, 2)
            text := PreferencesWindow.LastInputText()
            eq("key noted", RegExMatch(text, "^last input Down \(scan 0x50, extended, repeat 1\) \d+ ms ago from \S+, \S+, extra 0x[0-9A-F]+$") > 0 ? "ok" : text, "ok")
        } finally {
            Logger.Close(), Logger.Enabled := saved[1], Logger.File := saved[2]
            try FileDelete(A_Temp "\ALTRun-test-pagekey.log")
        }
        PreferencesWindow.Show()                                            ; F2 / the tray menu with Preferences open: stays on the page shown
        eq("show again keeps the page", PreferencesWindow._page, 2)
        ; a row chosen while a mouse button is down: the page is built once the click is over (the list's drag loop), keys switch at once
        savedButtons := PreferencesWindow.ButtonsDown
        try {
            PreferencesWindow.ButtonsDown := () => true
            PreferencesWindow.PageList.Modify(3, "Select Focus")
            eq("click: page waits", PreferencesWindow._page " " PreferencesWindow._pending, "2 3")
            PreferencesWindow.BuildPending(true)                            ; the timer while the button is held: still waiting
            eq("click: still held", PreferencesWindow._page " " PreferencesWindow._pending, "2 3")
            DllCall("SetCapture", "Ptr", PreferencesWindow.PageList.Hwnd)  ; NM_CLICK: built; a capture still on the list is released
            PreferencesWindow.BuildPending()
            eq("click: page built", PreferencesWindow._page " " PreferencesWindow._pending " " (DllCall("GetCapture", "Ptr") ? "held" : "released"), "3 0 released")
            PreferencesWindow.PageList.Modify(4, "Select Focus")
            PreferencesWindow._SelectRow(2)                                 ; a page chosen another way replaces the waiting one
            PreferencesWindow.BuildPending()
            eq("click: replaced", PreferencesWindow._page " " PreferencesWindow._pending, "2 0")
            PreferencesWindow.ButtonsDown := () => false
            PreferencesWindow.PageList.Modify(4, "Select Focus")
            eq("keys: at once", PreferencesWindow._page " " PreferencesWindow._pending, "4 0")
        } finally {
            PreferencesWindow.ButtonsDown := savedButtons
            PreferencesWindow._pending := 0
        }
        PreferencesWindow._SelectRow(2)
        PreferencesWindow._lastInput := {Msg: 0x201, Vk: 1, LParam: 0, Tick: 1000, Device: 2, Origin: 2, Extra: 0xFF515700}
        eq("click text", PreferencesWindow.LastInputText(1016), "last input left click 16 ms ago from mouse, injected, extra 0xFF515700")
        eq("nothing recent", PreferencesWindow.LastInputText(7000), "last input none")
        PreferencesWindow._SelectRow(1)
        ; Gray text in the system's gray text color
        bgr := DllCall("GetSysColor", "Int", 17, "UInt")
        eq("gray text color", Win.GrayText, "c" Format("{:02X}{:02X}{:02X}", bgr & 0xFF, (bgr >> 8) & 0xFF, (bgr >> 16) & 0xFF))
        nextTab := DllCall("GetNextDlgTabItem", "Ptr", PreferencesWindow.Gui.Hwnd, "Ptr", PreferencesWindow.PageList.Hwnd, "Int", 0, "Ptr")
        onPage := false                                                     ; Tab: after the list come the current page's controls, not the bottom buttons
        for ctrl in PreferencesWindow.Pages[1].Controls
            onPage := onPage || ctrl.Hwnd = nextTab
        eq("tab from page list goes into the page", onPage, true)
        keys := ""                                                         ; PageKeys matches the pages actually built (the subpages in search rely on it)
        for page in PreferencesWindow.Pages
            keys .= page.Key " "
        expected := ""
        for pageKey in PreferencesWindow.PageKeys
            expected .= pageKey " "
        eq("page keys match the pages", keys, expected)
        SystemProvider._PageOpener("Prefs.Page.Calculator")()               ; with the window open, jump to that page
        eq("open a page from search", PreferencesWindow._page, PreferencesWindow._PageIndex("Prefs.Page.Calculator"))
        eq("page list follows", PreferencesWindow.PageList.GetNext(), PreferencesWindow._page)
        eq("page list rows", PreferencesWindow.PageList.GetCount(), PreferencesWindow.Pages.Length)
        appearancePage := PreferencesWindow._PageIndex("Prefs.Page.Appearance")
        PreferencesWindow.Show(appearancePage)                              ; opening by number while already open
        eq("open by number while open", PreferencesWindow._page "|" PreferencesWindow.PageList.GetNext(), appearancePage "|" appearancePage)
        gallery := ""                                                       ; the theme list on the Appearance page: exactly 4 thumbnails per row, no wide gap on the right
        for ctrl in PreferencesWindow.Pages[appearancePage].Controls
            if (ctrl.Type = "ListView" && !IsObject(gallery))
                gallery := ctrl
        itemPos := (index) => (point := Buffer(8, 0), SendMessage(0x1010, index, point.Ptr, gallery), [NumGet(point, 0, "Int"), NumGet(point, 4, "Int")])   ; LVM_GETITEMPOSITION
        spacing := SendMessage(0x1033, 0, 0, gallery) & 0xFFFF              ; LVM_GETITEMSPACING (large icons)
        galleryRect := Buffer(16)
        DllCall("GetClientRect", "Ptr", gallery.Hwnd, "Ptr", galleryRect)
        first := itemPos(0), fourth := itemPos(3), fifth := itemPos(4)
        eq("gallery: 4 per row", (fourth[2] = first[2] && fifth[2] > first[2]) ? 1 : 0, 1)
        TestRunner.True("ThemeGallery.gallery fills the row (left " (NumGet(galleryRect, 8, "Int") - 4 * spacing) ")"
            , NumGet(galleryRect, 8, "Int") - 4 * spacing < 8)
        PreferencesWindow.PageList.Modify(appearancePage, "-Select")        ; a click on the blank area below the list: the current page is selected again on release
        blankClick := Buffer(3 * A_PtrSize + 40, 0)                              ; NMITEMACTIVATE, iItem = -1 (no row hit)
        NumPut("Int", -1, blankClick, 3 * A_PtrSize)
        PreferencesWindow._OnPageClick(blankClick.Ptr)
        eq("blank click keeps the page selected", PreferencesWindow.PageList.GetNext(), appearancePage)
        draw := Buffer(6 * A_PtrSize + 40, 0)                               ; NMCUSTOMDRAW: no dotted focus rectangle on the selected row
        NumPut("UInt", 0x1, draw, 3 * A_PtrSize)
        eq("custom draw asks for each row and after painting", PreferencesWindow._OnPageListDraw(draw.Ptr), 0x30)
        NumPut("UInt", 0x10001, draw, 3 * A_PtrSize), NumPut("UInt", 0x11, draw, 6 * A_PtrSize + 16)   ; CDIS_SELECTED | CDIS_FOCUS
        PreferencesWindow._OnPageListDraw(draw.Ptr)
        Critical("Off")                                                     ; drawing turned it on in this thread
        eq("row drawn without the focus rectangle", NumGet(draw, 6 * A_PtrSize + 16, "UInt"), 0x1)
        listRect := Buffer(16)
        DllCall("GetClientRect", "Ptr", PreferencesWindow.PageList.Hwnd, "Ptr", listRect)
        rowRect := (row) => (rect := Buffer(16, 0), SendMessage(0x100E, row - 1, rect, PreferencesWindow.PageList), [NumGet(rect, 0, "Int"), NumGet(rect, 4, "Int"), NumGet(rect, 8, "Int"), NumGet(rect, 12, "Int")])   ; LVM_GETITEMRECT, LVIR_BOUNDS
        last := rowRect(PreferencesWindow.PageKeys.Length)
        style := DllCall("GetWindowLong", "Ptr", PreferencesWindow.PageList.Hwnd, "Int", -16)
        eq("every page fits in the list, no scroll bar", "bottom " (last[4] <= NumGet(listRect, 12, "Int") ? "fits" : last[4] " > " NumGet(listRect, 12, "Int"))
            . ", scroll bars " ((style & 0x300000) ? Format("{:#x}", style & 0x300000) : "none"), "bottom fits, scroll bars none")   ; WS_VSCROLL | WS_HSCROLL
        if (SendMessage(0x108F, 0, 0, PreferencesWindow.PageList) = 4) {   ; LVM_GETVIEW: tiles (Windows; Wine has no tile view and shows a plain list)
            eq("page list never taller than the list while laid out (else both scroll bars can stay)", PreferencesWindow._tileOver, 0)
            wrong := ""                                                     ; a gap before each group's first page, none inside a group
            Loop PreferencesWindow.PageKeys.Length - 1 {
                row := A_Index                                              ; (A_Index inside the for loop below is the for loop's)
                gap := rowRect(row + 1)[2] - rowRect(row)[4]
                starts := false
                for key in PreferencesWindow.GroupStarts
                    starts := starts || PreferencesWindow.PageKeys[row + 1] = key
                if (starts ? gap < 9 : gap > 4)
                    wrong .= PreferencesWindow.PageKeys[row + 1] " (" gap ") "
            }
            eq("gaps only between the groups", wrong, "")
            first := rowRect(1)
            width := NumGet(listRect, 8, "Int")                             ; tile view keeps 4 px right of the tiles (as below the last one): a wider tile scrolls
            eq("rows as wide as the list", (first[1] <= 2 && first[3] >= width - 6) ? "yes" : first[1] "-" first[3] " in " width, "yes")
            eq("lines in the gaps", PreferencesWindow._gapLines.Length, PreferencesWindow.GroupStarts.Length)
            PreferencesWindow.PageList.Modify(0, "-Select"), PreferencesWindow.PageList.Modify(PreferencesWindow._PageIndex("Prefs.Page.Snippets"), "Select Focus")
            ControlSend("{Down}", PreferencesWindow.PageList)               ; ↓ across a gap goes to the next group's first page
            Sleep(50)
            eq("down across a gap", PreferencesWindow.PageList.GetNext(), PreferencesWindow._PageIndex("Prefs.Page.Commands"))
        } else {
            listRect := Buffer(16)                                          ; the only column fills the list width (no column separator left)
            DllCall("GetClientRect", "Ptr", PreferencesWindow.PageList.Hwnd, "Ptr", listRect)
            eq("column fills the list", SendMessage(0x101D, 0, 0, PreferencesWindow.PageList), NumGet(listRect, 8, "Int"))   ; LVM_GETCOLUMNWIDTH
        }
        PreferencesWindow.PageList.Modify(5, "Select Focus")                ; the user selected a page in the list (click or ↑ ↓)
        Sleep(50)
        eq("selecting a row shows the page", PreferencesWindow._page, 5)
        wrong := 0                                                          ; switching pages shows only that page's controls, the other pages are hidden
        for index, page in PreferencesWindow.Pages
            for ctrl in page.Controls
                wrong += (ctrl.Visible != (index = 5))
        eq("only the current page is visible", wrong, 0)
        eq("every page has an icon", NavIcons.MissingPages(PreferencesWindow.PageKeys), "")
        if (NavIcons.FontName() != "") {                                    ; Windows has the icon fonts (Wine doesn't)
            il := NavIcons.ImageList(PreferencesWindow.PageKeys)
            eq("one icon per page", DllCall("comctl32\ImageList_GetImageCount", "Ptr", il), PreferencesWindow.PageKeys.Length)
            DllCall("comctl32\ImageList_Destroy", "Ptr", il)
            eq("glyphs exist in " NavIcons.FontName(), NavIcons.MissingGlyphs(), "")
            eq("glyphs within their box", NavIcons.GlyphsOutsideBox(), "")   ; ImageList converts only the box to gray
            eq("glyphs within their box, low row", NavIcons.GlyphsOutsideBox(18), "")
        }
        PreferencesWindow.SelectPage(PreferencesWindow._PageIndex("Prefs.Page.Appearance"))
        page := PreferencesWindow.Pages[PreferencesWindow._PageIndex("Prefs.Page.Appearance")]
        gallery := ""
        for ctrl in page.Controls
            if (ctrl.Type = "ListView")
                gallery := ctrl
        themes := ThemeManager.Names()
        eq("one item per theme", gallery.GetCount(), themes.Length)
        current := AppSettings.Appearance["Theme"]
        eq("current theme selected", themes[gallery.GetNext()], current)
        target := (current = "Dark") ? "Monokai" : "Dark"
        for index, themeName in themes
            if (themeName = target)
                gallery.Modify(index, "Select Focus")
        Sleep(50)
        eq("dirty after picking", (PreferencesWindow._ready ? "ready " : "not ready ") (PreferencesWindow._dirty ? 1 : 0), "ready 1")
        picked := ""
        for bind in PreferencesWindow.Binds
            if (bind.Path = "Appearance.Theme")
                picked := bind.Read.Call()
        eq("picked theme", picked, target)

        ; Search: the box above the page list. The text of the controls, the pages that match, going round them
        PreferencesWindow._dirty := false
        P := PreferencesWindow
        described(matches) {                                                ; "1=max|2=": each page with a match, its control's Id
            text := ""
            for page, ctrl in matches
                text .= (text = "" ? "" : "|") page "=" (IsObject(ctrl) ? ctrl.Id : "")
            return text
        }
        eq("search text: access keys and link tags", P.SearchText("&Apply") "|" P.SearchText("Save && exit") "|" P.SearchText('See <a href="x">Wiki</a>'), "Apply|Save & exit|See Wiki")
        eq("searchable: labels yes, boxes no", P.Searchable("CheckBox") "|" P.Searchable("Text") "|" P.Searchable("Edit") "|" P.Searchable("DropDownList"), "1|1|0|0")
        first := {Id: "max"}, second := {Id: "login"}
        texts := [{Page: 1, Ctrl: "", Name: "clipboard", Text: ""}, {Page: 1, Ctrl: first, Name: "clipboard", Text: "maximum entries"}
            , {Page: 2, Ctrl: "", Name: "general", Text: ""}, {Page: 2, Ctrl: second, Name: "general", Text: "launch at login"}]
        eq("matches: a word of a setting", described(P.PageMatches(texts, "LOGIN")), "2=login")
        eq("matches: the page's name and a setting's words", described(P.PageMatches(texts, "clip max")), "1=max")
        eq("matches: the page's name gives its first setting", described(P.PageMatches(texts, "general")), "2=login")
        eq("matches: every word must be there", described(P.PageMatches(texts, "max login")), "")
        eq("matches: nothing typed", P.PageMatches(texts, "  ").Count, 0)
        eq("matches: only a page's name", described(P.PageMatches([{Page: 4, Ctrl: "", Name: "sync", Text: ""}], "syn")), "4=")
        texts.Push({Page: 1, Ctrl: {Id: "clear"}, Name: "clipboard", Text: "clear at exit"}, {Page: 1, Ctrl: {Id: "mode"}, Name: "clipboard", Text: "max mode"})
        ids(found) {
            text := ""
            for ctrl in found
                text .= (text = "" ? "" : "|") ctrl.Id
            return text
        }
        eq("bars: each matching setting of the page", ids(P.MatchedControls(texts, 1, "max")), "max|mode")
        eq("bars: the page's name and a setting's words", ids(P.MatchedControls(texts, 1, "clipboard CLEAR")), "clear")
        eq("bars: only the page's name, none", ids(P.MatchedControls(texts, 1, "clipboard")), "")
        eq("bars: another page's settings, none", ids(P.MatchedControls(texts, 2, "max")), "")
        eq("bars: nothing typed", ids(P.MatchedControls(texts, 1, " ")), "")
        pages := Map(3, "", 7, "", 12, "")
        eq("next match: down, round at the end", P.NextMatch(pages, 0, 1) "|" P.NextMatch(pages, 7, 1) "|" P.NextMatch(pages, 12, 1), "3|12|3")
        eq("next match: up, round at the start", P.NextMatch(pages, 7, -1) "|" P.NextMatch(pages, 3, -1) "|" P.NextMatch(pages, 5, -1), "3|12|3")
        eq("next match: none", P.NextMatch(Map(), 1, 1), 0)

        ; in the window: typing grays out the pages without a match and shows the first page with one; Enter goes to the setting
        clipPage := P._PageIndex("Prefs.Page.Clipboard")
        P.FocusSearch()
        eq("Ctrl+F: the focus in the box", DllCall("GetFocus", "Ptr") = P._searchBox.Hwnd, true)
        P._searchBox.Value := StrLower(I18n.T("Prefs.ClipMaxItems"))
        P._Search()
        eq("search: the Clipboard page matches", IsObject(P._matches) && P._matches.Has(clipPage), true)
        eq("search: the first page with a match shown", P._page "|" P.PageList.GetNext(), P.NextMatch(P._matches, 0, 1) "|" P.NextMatch(P._matches, 0, 1))
        P._SelectRow(clipPage)
        shown(marks) {                                                      ; the bars visible: "y,h" each
            text := ""
            for mark in marks
                if mark.Visible {
                    mark.GetPos(, &y, , &h)
                    text .= (text = "" ? "" : "|") y "," h
                }
            return text
        }
        expected := ""
        for ctrl in P.MatchedControls(P._searchTexts, clipPage, P._searchBox.Value) {
            ctrl.GetPos(, &y, , &h)
            expected .= (expected = "" ? "" : "|") y "," h
        }
        eq("bars: beside the matching settings of the page shown", expected != "" && shown(P._marks) = expected, true)
        P._marks[1].GetPos(&x, , &w)
        eq("bars: in the margin left of the page", x + w < PrefsForm.ContentX && x > 172, true)
        P._OnSearchKey(0x0D, P._searchBox.Hwnd)                             ; Enter
        focused := DllCall("GetFocus", "Ptr"), onPage := ""
        for ctrl in P.Pages[clipPage].Controls
            if (ctrl.Hwnd = focused)
                onPage := ctrl
        eq("Enter: the focus on the setting's box", IsObject(onPage) ? onPage.Type : "elsewhere", "Edit")
        draw := Buffer(8 * A_PtrSize + 24, 0)                               ; NMLVCUSTOMDRAW of a row
        NumPut("UInt", 0x10001, draw, 3 * A_PtrSize)
        other := 0
        Loop P.Pages.Length
            if !P._matches.Has(A_Index) && !other
                other := A_Index
        NumPut("UPtr", other - 1, draw, 5 * A_PtrSize + 16)
        eq("draw: a page without a match in gray", P._OnPageListDraw(draw.Ptr) "|" NumGet(draw, 8 * A_PtrSize + 16, "UInt"), "2|" DllCall("GetSysColor", "Int", 17, "UInt"))
        NumPut("UPtr", clipPage - 1, draw, 5 * A_PtrSize + 16), NumPut("UInt", 0, draw, 8 * A_PtrSize + 16)
        eq("draw: a page with a match as usual", P._OnPageListDraw(draw.Ptr) "|" NumGet(draw, 8 * A_PtrSize + 16, "UInt"), "0|0")
        Critical("Off")
        P._OnSearchKey(0x28, P._searchBox.Hwnd)                             ; ↓: the next page with a match
        eq("down: the next page with a match", P._page, P.NextMatch(P._matches, clipPage, 1))
        eq("Esc: empties the box, no search", P._OnSearchKey(0x1B, P._searchBox.Hwnd) "|" P._searchBox.Value "|" IsObject(P._matches), "0||0")
        eq("Esc: no bars", shown(P._marks), "")
        eq("Esc in an empty box: Preferences handles it (closes)", P._OnSearchKey(0x1B, P._searchBox.Hwnd), "")
        eq("search changes no setting", P._dirty, false)
        PreferencesWindow.Close()
        eq("closed: search forgotten", IsObject(P._searchBox) "|" IsObject(P._searchTexts), "0|0")
        ; the first search in a window just opened builds every page: how long that takes (Windows CI prints it; the box shouldn't feel stuck)
        P.Show(1, -3000, -3000)
        try {
            P._searchBox.Value := "a", start := A_TickCount
            P._Search()
            FileAppend("INFO PreferencesSearch: first search built " P.Pages.Length " pages in " (A_TickCount - start) " ms`n", "*")
            eq("first search: every page built", P.Pages[P.Pages.Length].Built, true)
        } finally {
            P._dirty := false
            P.Close()
        }
        ; after closing, keys in ALTRun's other windows still pass the input note (log on): no error from the destroyed page list
        saved := Logger.Enabled, Logger.Enabled := true
        try {
            failed := ""
            try PreferencesWindow._NoteInput(0x41, 0x1E0001, 0x100, A_ScriptHwnd)
            catch as err
                failed := err.Message
            eq("key after closing", failed, "")
        } finally Logger.Enabled := saved
    }

    ; Preferences: after Apply it reopens with "-Preferences page x y"; Help opens each page's Wiki page
    static PreferencesButtons() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesButtons." n, a, e)
        args := PreferencesWindow.ParseArgs(["-Preferences", "Hotkeys", "120", "-8"])
        eq("page", args.Page, "Prefs.Page.Hotkeys")
        eq("x", args.X, 120)
        eq("y (negative, second monitor)", args.Y, -8)
        args := PreferencesWindow.ParseArgs(["-Preferences", "qspanel"])
        eq("page only (any case)", args.Page "|" args.X "|" args.Y, "Prefs.Page.QSPanel||")
        eq("page by number (current order)", PreferencesWindow.ParseArgs(["-Preferences", "3"]).Page, PreferencesWindow.PageKeys[3])
        eq("a tab of a page that isn't known", PreferencesWindow.ParseArgs(["-Preferences", "Nope:2"]).Page, 1)
        eq("unknown page", PreferencesWindow.ParseArgs(["-Preferences", "Nope"]).Page, 1)
        eq("number out of range", PreferencesWindow.ParseArgs(["-Preferences", "99"]).Page, 1)
        args := PreferencesWindow.ParseArgs(["-Preferences"])
        eq("default page", args.Page, 1)
        eq("page name", PreferencesWindow.PageName("Prefs.Page.QSPanel"), "QSPanel")
        layout := PreferencesWindow.PageLayout(591, 23, [6, 13, 17, 20, 22])   ; the page list at 96 DPI: 23 rows, 5 gaps
        eq("layout: row height", layout.RowH, 23)
        eq("layout: gap (the rest of the height spread over the gaps)", layout.Gap, 12)
        eq("layout: tops", layout.Tops[5] "|" layout.Tops[6] "|" layout.Tops[7] "|" layout.Tops[23], "92|127|150|566")
        eq("layout: lines in the middle of the gaps", layout.Lines[1] "|" layout.Lines.Length, "121|5")
        eq("layout: fits", layout.Tops[23] + layout.RowH <= 591, true)
        eq("layout: bottom", layout.Bottom, layout.Tops[23] + layout.RowH)
        layout := PreferencesWindow.PageLayout(587, 22, [6, 13, 17, 20, 21])   ; 22 rows in 591 less the 4 px below the last tile (Windows 11): rounding leaves the bottom lower
        eq("layout: 22 rows", layout.RowH "|" layout.Gap "|" layout.Bottom, "24|11|583")
        layout := PreferencesWindow.PageLayout(2000, 23, [6])
        eq("layout: tall list, rows at most 28 and the gap at most 12", layout.RowH "|" layout.Gap, "28|12")
        layout := PreferencesWindow.PageLayout(740, 23, [6, 13, 17, 20, 22], 1.25)
        eq("layout: 125%", layout.RowH "|" layout.Gap "|" (layout.Tops[23] + layout.RowH <= 740), "29|14|1")
        names := ""                                                         ; every page opens by its name, and every page has a builder
        for key in PreferencesWindow.PageKeys
            names .= (PreferencesWindow.ParseArgs(["-Preferences", PreferencesWindow.PageName(key)]).Page = key && PreferencesWindow.PageBuilders.Has(key)) ? "" : key " "
        eq("each page by name, with a builder", names, "")
        eq("builders: one per page", PreferencesWindow.PageBuilders.Count, PreferencesWindow.PageKeys.Length)
        missing := ""
        for key in PreferencesWindow.GroupStarts
            missing .= PreferencesWindow._PageIndex(key) > 1 && PreferencesWindow.PageKeys[PreferencesWindow._PageIndex(key)] = key ? "" : key " "
        eq("group starts are pages", missing, "")
        eq("wiki general", PreferencesWindow.WikiPage("Prefs.Page.General"), "Configuration")
        eq("wiki window", PreferencesWindow.WikiPage("Prefs.Page.Window"), "Usage")
        eq("wiki keyboard", PreferencesWindow.WikiPage("Prefs.Page.Keyboard"), "Hotkeys")
        eq("wiki appearance", PreferencesWindow.WikiPage("Prefs.Page.Appearance"), "Themes")
        eq("wiki features", PreferencesWindow.WikiPage("Prefs.Page.Features"), "Usage")
        eq("wiki applications", PreferencesWindow.WikiPage("Prefs.Page.Applications"), "Configuration")
        eq("wiki file search", PreferencesWindow.WikiPage("Prefs.Page.FileSearch"), "File-Search")
        eq("wiki file index", PreferencesWindow.WikiPage("Prefs.Page.FileIndex"), "File-Search")
        eq("wiki commands", PreferencesWindow.WikiPage("Prefs.Page.Commands"), "Custom-Commands")
        eq("wiki selection", PreferencesWindow.WikiPage("Prefs.Page.Selection"), "Usage")
        eq("wiki snippets", PreferencesWindow.WikiPage("Prefs.Page.Snippets"), "Snippets")
        eq("wiki clipboard", PreferencesWindow.WikiPage("Prefs.Page.Clipboard"), "Clipboard")
        eq("wiki web search", PreferencesWindow.WikiPage("Prefs.Page.WebSearch"), "Web-Search")
        eq("wiki calculator", PreferencesWindow.WikiPage("Prefs.Page.Calculator"), "Calculator")
        eq("wiki scripts", PreferencesWindow.WikiPage("Prefs.Page.Scripts"), "Scripts")
        eq("wiki hotkeys", PreferencesWindow.WikiPage("Prefs.Page.Hotkeys"), "Hotkeys")
        eq("wiki quick switch", PreferencesWindow.WikiPage("Prefs.Page.QuickSwitch"), "Quick-Switch")
        eq("wiki dialog panel", PreferencesWindow.WikiPage("Prefs.Page.QSPanel"), "Quick-Switch-Panel")
        eq("wiki date stamp", PreferencesWindow.WikiPage("Prefs.Page.DateStamp"), "Date-Stamp")
        eq("wiki usage", PreferencesWindow.WikiPage("Prefs.Page.Usage"), "Usage")
        eq("wiki advanced default", PreferencesWindow.WikiPage("Prefs.Page.Advanced"), "Configuration")
        for key in ["Prefs.OK", "Prefs.Cancel", "Prefs.Apply", "Prefs.Help", "Prefs.DiscardChanges"]
            eq("text " key, I18n.T(key) != key, true)
    }

    ; Search window position: centered and 20% from the top by default; a remembered position is per mille of the screen, so it lands in the matching place on another screen
    ; Every page's controls are above the bottom buttons (checked in Chinese and English, whose text lengths differ)
    ; Every Preferences page: vertically adjacent controls (overlapping horizontally) are at least 4 pixels apart, never crammed together.
    ; Gray descriptions (one size smaller) sit right below their setting by design and don't count
    ; Tables in Preferences: the last column fills, the columns exactly span the list (minus a vertical scroll bar if any), no horizontal scroll bar
    static ListColumnsFit() {
        eq := (n, a, e) => TestRunner.Equal("ListColumnsFit." n, a, e)
        PreferencesWindow.Show(1, -3000, -3000)
        PreferencesWindow.BuildAll()
        lists := []
        for page in PreferencesWindow.Pages
            for ctrl in page.Controls
                if (ctrl.Type = "ListView" && SendMessage(0x108F, 0, 0, ctrl.Hwnd) = 1)   ; LVM_GETVIEW = LV_VIEW_DETAILS (theme thumbnails don't count)
                    lists.Push([page.Key, ctrl])
        TestRunner.True("ListColumnsFit.found the tables (" lists.Length ")", lists.Length >= 6)
        for entry in lists {
            listView := entry[2]
            columns := SendMessage(0x1200, 0, 0, SendMessage(0x101F, 0, 0, listView.Hwnd))
            total := 0
            Loop columns
                total += SendMessage(0x101D, A_Index - 1, 0, listView.Hwnd)
            eq(entry[1] " fills the width", total, PrefsForm.ListWidth(listView))
            style := DllCall("GetWindowLong", "Ptr", listView.Hwnd, "Int", -16, "Int")
            eq(entry[1] " no horizontal scroll bar", style & 0x100000 ? 1 : 0, 0)   ; WS_HSCROLL
        }
        listView := lists[1][2]                                             ; earlier columns dragged narrower: the last column fills up
        SendMessage(0x101E, 0, 33, listView.Hwnd)
        PrefsForm.FitColumns(listView)
        columns := SendMessage(0x1200, 0, 0, SendMessage(0x101F, 0, 0, listView.Hwnd)), total := 0
        Loop columns
            total += SendMessage(0x101D, A_Index - 1, 0, listView.Hwnd)
        eq("user width kept", SendMessage(0x101D, 0, 0, listView.Hwnd) "|" total, "33|" PrefsForm.ListWidth(listView))
        PreferencesWindow.Close()
    }

    static PreferencesSpacing() {
        smallFont(ctrl) {
            if !(ctrl.Type = "Text" || ctrl.Type = "Link") || !(font := SendMessage(0x31, 0, 0, ctrl.Hwnd))   ; WM_GETFONT
                return false
            logFont := Buffer(92, 0)
            DllCall("GetObject", "Ptr", font, "Int", 92, "Ptr", logFont)
            return Abs(NumGet(logFont, 0, "Int")) <= 11 * A_ScreenDPI / 96      ; s8 is about 11 pixels, s9 about 12
        }
        savedLang := I18n.Lang
        for lang in ["en", "zh-CN", "ja"] {
            I18n.Init(lang)
            PreferencesWindow.Show(1, -3000, -3000)
            PreferencesWindow.BuildAll()
            for index, page in PreferencesWindow.Pages {
                boxes := []
                for ctrl in page.Controls {
                    ctrl.GetPos(&x, &y, &w, &h)
                    if (h > 2)                                               ; the thin line below sections doesn't count
                        boxes.Push({Ctrl: ctrl, X: x, Y: y, W: w, H: h, Small: smallFont(ctrl), Tab: PreferencesWindow.TabOf(page, ctrl)})
                }
                tight := ""
                for upper in boxes {
                    below := "", gap := 9999
                    for other in boxes {
                        if (other = upper || (upper.Tab && other.Tab && upper.Tab != other.Tab) || other.Y < upper.Y + upper.H - 2 || other.X >= upper.X + upper.W || upper.X >= other.X + other.W)
                            continue
                        if (other.Y - upper.Y - upper.H < gap)
                            below := other, gap := other.Y - upper.Y - upper.H
                    }
                    if (IsObject(below) && gap < 4 && !below.Small && !upper.Small)
                        tight .= upper.Ctrl.Type " '" SubStr(upper.Ctrl.Text, 1, 20) "' -> " below.Ctrl.Type " '" SubStr(below.Ctrl.Text, 1, 20) "' (" gap "); "
                }
                TestRunner.Equal("PreferencesSpacing." lang " page " index " " page.Key, tight, "")
            }
            PreferencesWindow._dirty := false
            PreferencesWindow.Close()
        }
        I18n.Init(savedLang)
    }

    ; Edit... next to "Show pinned items" (#514): Move Up / Unpin change only the editor's list; OK returns it, Cancel returns ""
    static PinnedEditor() {
        eq := (n, a, e) => TestRunner.Equal("PinnedEditor." n, a, e)
        pinned := [Map("Uid", "file:a", "Title", "a", "Kind", "file", "Arg", "C:\a.txt"), Map("Uid", "file:b", "Title", "b", "Kind", "file", "Arg", "C:\b.txt")
            , Map("Uid", "system:Lock", "Title", "Lock", "System", "Lock")]
        names(list) {
            text := ""
            for entry in (list is Array ? list : [])
                text .= (text = "" ? "" : "|") entry["Title"]
            return (list is Array) ? text : "(cancelled)"
        }
        eq("columns", PrefsPages.PinnedText(pinned[1])[2] "|" PrefsPages.PinnedText(pinned[3])[2], "C:\a.txt|system:Lock")
        title := I18n.T("Prefs.PinnedEditor"), steps := [], done := {Steps: 0}
        EditorShown() {
            DetectHiddenWindows(false)
            hwnd := WinExist(title " ahk_class AutoHotkeyGUI ahk_pid " ProcessExist())
            return (hwnd && DllCall("IsWindowVisible", "Ptr", hwnd)) ? hwnd : 0
        }
        FindControl(hwnd, type, text := "") {
            for ctrl in GuiFromHwnd(hwnd)
                if (ctrl.Type = type && (text = "" || ctrl.Text = text))
                    return ctrl
        }
        NextStep() {                                                            ; one step every 150 ms once the window shows: select a row, or click a button
            if !(hwnd := EditorShown())
                return SetTimer(NextStep, -100)
            action := steps.RemoveAt(1), done.Steps += 1
            if IsInteger(action)
                FindControl(hwnd, "ListView").Modify(action, "Select Focus")
            else if IsObject(button := FindControl(hwnd, "Button", action))
                PostMessage(0xF5, 0, 0, button)                             ; BM_CLICK
            if steps.Length
                SetTimer(NextStep, -150)
        }
        GiveUpEditor() {                                                          ; still open: closed, so the test fails instead of hanging the run
            DetectHiddenWindows(true)
            if (hwnd := WinExist(title " ahk_class AutoHotkeyGUI ahk_pid " ProcessExist()))
                WinClose(hwnd)
        }
        OpenEditor(list) {
            steps.Length := 0, steps.Push(list*), done.Steps := 0
            SetTimer(NextStep, -200), SetTimer(GiveUpEditor, -15000)
            edited := PrefsPages.PinnedEditor(ItemEditor.Owner(), pinned)
            SetTimer(GiveUpEditor, 0), SetTimer(NextStep, 0)
            return edited
        }
        result := OpenEditor([2, I18n.T("Prefs.MoveUp"), 3, I18n.T("Action.Unpin"), "OK"])
        eq("move up, unpin, OK", names(result) " (" done.Steps " steps)", "b|a (5 steps)")
        eq("the list given is unchanged", names(pinned), "a|b|Lock")
        eq("same entries", IsObject(result) && result.Length = 2 && result[1] == pinned[2], true)
        eq("cancel", names(OpenEditor([1, I18n.T("Action.Unpin"), I18n.T("Prefs.Cancel")])), "(cancelled)")
    }

    ; "Clicks go through pins": ticked while a pinned picture lets clicks through, and unticking it is for the pictures on the screen
    static PinSwitch() {
        eq := (n, a, e) => TestRunner.Equal("PinSwitch." n, a, e), told := "", setting := "Features.Screenshot.PinThrough"
        message := DllCall("RegisterWindowMessageW", "Str", "ALTRun.Pin", "UInt"), OnMessage(message, hear := (wParam, *) => (told .= wParam, 0))
        settings := AppSettings.Feature("Screenshot"), saved := settings["PinThrough"], pin := ""
        Open() {
            PreferencesWindow.Show("Prefs.Page.Screenshot", -3000, -3000), page := PreferencesWindow.Pages[PreferencesWindow._page]
            for ctrl in page.Controls
                if (ctrl.Type = "CheckBox" && ctrl.Text = I18n.T("Prefs.Shot.PinThrough"))
                    return {Page: page, Box: ctrl}
        }
        Read() {
            for bind in PreferencesWindow.Binds
                if (bind.Path = setting)
                    value := bind.Read.Call()
            return value
        }
        try {
            settings["PinThrough"] := 0, at := Open(), eq("no pin: the setting", at.Box.Value, 0)
            at.Box.Value := 1, eq("ticked: saved", Read(), 1), PreferencesWindow.Close()
            pin := Gui("-Caption +ToolWindow +E0x80000", "ALTRun Pinned Picture"), pin.Show("NA x-500 y-500 w50 h50")
            at := Open(), eq("a pin that can be clicked", at.Box.Value, 0), at.Box.Value := 1, at.Page.OnSaved.Call()
            TestUtil.WaitFor(() => told != ""), eq("ticked: told to let clicks through", told, "3"), PreferencesWindow.Close()
            pin.Opt("+E0x20"), told := "", at := Open(), eq("a pin that lets clicks through: ticked", at.Box.Value, 1)
            eq("... left alone: the setting stays off", Read(), 0), at.Page.OnSaved.Call(), Sleep(50), eq("... and no pin is told", told, "")
            at.Box.Value := 0, eq("unticked", Read(), 0), at.Page.OnSaved.Call(), TestUtil.WaitFor(() => told != ""), eq("... told it can be clicked", told, "2")
        } finally {
            settings["PinThrough"] := saved, OnMessage(message, hear, 0)
            if IsObject(PreferencesWindow.Gui)
                PreferencesWindow.Close()
            if IsObject(pin)
                pin.Destroy()
        }
    }

    ; The descriptions beside the settings (InfoTip) on the Screenshots page: which control has which, not for the focus, another page, the search, the end
    static InfoTips() {
        eq := (n, a, e) => TestRunner.Equal("InfoTips." n, a, e), ok := (n, c) => TestRunner.True("InfoTips." n, c)
        area := {Left: 0, Top: 0, Right: 1920, Bottom: 1040}, at := (p) => p.X "," p.Y
        eq("below the box, lined up with it", at(InfoTip.Place(1100, 300, 24, 340, 80, area, 6)), "1100,330"), eq("not beyond the monitor", at(InfoTip.Place(1800, 300, 24, 340, 80, area, 6)), "1580,330")
        eq("no room below: above", at(InfoTip.Place(500, 980, 24, 340, 80, area, 6)), "500,894"), eq("a window half off the screen", at(InfoTip.Place(-200, 300, 24, 340, 80, area, 6)), "0,330")
        eq("no room above either: below", at(InfoTip.Place(500, 60, 24, 340, 980, area, 6)), "500,90")
        PreferencesTests._TipOfClosingWindow(eq)
        try {
            PreferencesWindow.Show("Prefs.Page.Screenshot", -3000, -3000), page := PreferencesWindow.Pages[PreferencesWindow._page], box := "", name := ""
            for ctrl in page.Controls {
                if (ctrl.Type = "Text" && ctrl.Text = I18n.T("Prefs.Shot.Where"))
                    folder := ctrl, box := page.Controls[A_Index + 1]
                if (ctrl.Type = "Text" && ctrl.Text = I18n.T("Prefs.Shot.FileName"))
                    name := ctrl, nameBox := page.Controls[A_Index + 1]
            }
            ok("the folder: its whole path on this PC", InStr(InfoTip.TextOf(box.Hwnd), ":\") > 0), eq("... its name too", InfoTip.TextOf(folder.Hwnd), InfoTip.TextOf(box.Hwnd)), eq("what a setting does is on the page, not in one", InfoTip.TextOf(nameBox.Hwnd), "")
            others := ""
            for key in I18n.Strings
                others .= TextTools.Match(key, "^Prefs\..*\.Tip$") ? key " " : ""
            eq("... on every page", others, "")
            PreferencesWindow.ShowTab(2), nameBox.Focus(), Sleep(InfoTip.WaitMs + 100), ok("a box with the focus: nothing by itself", !IsObject(InfoTip.Shown))
            InfoTip.Show(InfoTip._tips[box.Hwnd]), eq("... another setting's comes up meanwhile", IsObject(InfoTip.Shown) ? InfoTip.Shown.Box : "", box.Hwnd), eq("... the focus stays", DllCall("GetFocus", "Ptr"), nameBox.Hwnd)
            here := PreferencesWindow._page, PreferencesWindow.SelectPage(1), ok("another page: gone", !IsObject(InfoTip.Shown)), PreferencesWindow.SelectPage(here), InfoTip.Show(InfoTip._tips[box.Hwnd])
            shown := InfoTip.Gui.Hwnd, PreferencesWindow.Close(), ok("closed with the window", !DllCall("IsWindow", "Ptr", shown) && !IsObject(InfoTip.Shown) && InfoTip._tips.Count = 0)
        } finally {
            if IsObject(PreferencesWindow.Gui)
                PreferencesWindow.Close()
        }
    }

    ; The window closes while its tip is being built (Thread "Interrupt", 0: at any line): no error, and no tip is taken for shown
    static _TipOfClosingWindow(eq) {
        failed := "", stale := 0
        Loop 12 {
            g := Gui(, "ALTRun tip test"), box := g.AddEdit("w200"), g.Show("x-3000 y-3000 NA"), tip := InfoTip._New(box, "Title", "One`tTwo`nThree`nFour`tFive"), built := false
            SetTimer(build, -1), SetTimer(close, -A_Index)
            TestUtil.WaitFor(() => built && !DllCall("IsWindow", "Ptr", tip.Root)), stale += IsObject(InfoTip.Shown), InfoTip.Hide()
        }
        eq("the window closes while its tip is built: no error", failed, ""), eq("... and none is left as shown", stale, 0)
        build() {
            Thread("Interrupt", 0)
            try InfoTip.Show(tip)
            catch as e
                failed := e.Message " (line " e.Line ")"
            built := true
        }
        close() => (InfoTip.Clear(tip.Root), g.Destroy())
    }

    ; The Screenshots page on three tabs: opened at one, the search shows the tab of what it finds, the Tab key goes through them, and what depends on another box
    static ScreenshotTabs() {
        eq := (n, a, e) => TestRunner.Equal("ScreenshotTabs." n, a, e), P := PreferencesWindow, settings := AppSettings.Feature("Screenshot"), saved := settings["Format"]
        T := (key) => I18n.T("Prefs.Shot." key)
        Find(text, type := "") {                                            ; the first one with this text
            for ctrl in P.Pages[P._page].Controls
                if (ctrl.Text = text && (type = "" || ctrl.Type = type))
                    return ctrl
        }
        BoxOf(key) {
            for ctrl in (controls := P.Pages[P._page].Controls)
                if (ctrl.Type = "Text" && ctrl.Text = T(key))
                    return controls[A_Index + 1]
        }
        Bars() {
            count := 0
            for mark in P._marks
                count += mark.Visible
            return count
        }
        Search(text) => (P._searchBox.Value := text, P._Search())
        Seen(ctrl) => DllCall("IsWindowVisible", "Ptr", ctrl.Hwnd) ? 1 : 0
        opened := P.ParseArgs(["-Preferences", "Screenshot:2", "5", "6"]), eq("the command line: page and tab", opened.Page "|" opened.Tab "|" opened.X, "Prefs.Page.Screenshot|2|5"), eq("... without a tab", P.ParseArgs(["-Preferences", "Screenshot"]).Tab, 1)
        try {
            settings["Format"] := "png", P.Show("Prefs.Page.Screenshot", -3000, -3000), tab := P.Pages[P._page].Tab
            eq("opens at the first", tab.Value "|" Seen(BoxOf("Hotkey")) Seen(BoxOf("Quality")), "1|10"), P.ShowTab(2), eq("the second", tab.Value "|" Seen(BoxOf("Hotkey")) Seen(BoxOf("Quality")), "2|01"), P.ShowTab(9), eq("no such tab: stays", tab.Value, 2)
            here := P._page, quality := BoxOf("Quality"), P.SelectPage(1), eq("another page: gone", Seen(tab) Seen(quality), "00"), P.SelectPage(here), eq("back: the same tab", tab.Value "|" Seen(BoxOf("Hotkey")) Seen(BoxOf("Quality")), "2|01")
            ; what depends on another box
            kind := BoxOf("Format"), name := BoxOf("FileName"), example := ""
            for ctrl in P.Pages[P._page].Controls
                if (ctrl.Type = "Text" && InStr(ctrl.Text, "_163005."))
                    example := ctrl
            eq("the example", example.Text, I18n.T("Prefs.Shot.Example", "Screenshot_20270115_163005.png")), eq("PNG: no JPG quality", quality.Enabled, 0)
            kind.Choose(2), SendMessage(0x111, 0x10000 | (DllCall("GetDlgCtrlID", "Ptr", kind.Hwnd) & 0xFFFF), kind.Hwnd, DllCall("GetParent", "Ptr", kind.Hwnd, "Ptr"))   ; CBN_SELCHANGE, as when it is picked
            TestUtil.WaitFor(() => quality.Enabled), eq("JPG: it can be set, and the example says so", quality.Enabled "|" example.Text, "1|" I18n.T("Prefs.Shot.Example", "Screenshot_20270115_163005.jpg"))
            name.Value := "Plan & {window} {size}", ControlSend("x", name), TestUtil.WaitFor(() => InStr(example.Text, "x")), eq("another name", InStr(example.Text, "Notepad 800x600") > 0, true)
            ; off: the boxes gray, the tabs can still be looked at; on again: the quality as the format says
            toggle := Find(I18n.T("Prefs.Toggle.Screenshot")), SendMessage(0xF5, 0, 0, toggle), TestUtil.WaitFor(() => !name.Enabled), eq("off", tab.Enabled "|" name.Enabled "|" quality.Enabled, "1|0|0"), SendMessage(0xF5, 0, 0, toggle), TestUtil.WaitFor(() => name.Enabled), eq("on again", name.Enabled "|" quality.Enabled, "1|1")
            ; a GIF has no sound (a control on a tab not shown counts as disabled)
            P.ShowTab(4), record := "", sound := Find(T("RecordSound"), "CheckBox"), last := BoxOf("ScrollMax")
            for ctrl in P.Pages[P._page].Controls
                if (ctrl.Type = "DDL" && InStr(ctrl.Text, T("Record.Mp4")))
                    record := ctrl
            TestUtil.WaitFor(() => last.Enabled && sound.Enabled), eq("MP4: with sound, as set", sound.Enabled "|" sound.Value, "1|1")
            pick := (n) => (record.Choose(n), SendMessage(0x111, 0x10000 | (DllCall("GetDlgCtrlID", "Ptr", record.Hwnd) & 0xFFFF), record.Hwnd, DllCall("GetParent", "Ptr", record.Hwnd, "Ptr")))
            pick(2), TestUtil.WaitFor(() => !sound.Enabled), eq("GIF: no sound to choose", sound.Enabled, 0)
            SendMessage(0xF5, 0, 0, toggle), TestUtil.WaitFor(() => !last.Enabled), SendMessage(0xF5, 0, 0, toggle), TestUtil.WaitFor(() => last.Enabled), TestUtil.WaitFor(() => !sound.Enabled), eq("... off and on again: still not", sound.Enabled, 0)
            pick(1), TestUtil.WaitFor(() => sound.Enabled), eq("MP4 again: it can be chosen", sound.Enabled, 1)
            ; the search
            P.ShowTab(1), Search(T("ScrollMax")), eq("search: the tab with the match, a bar beside it", tab.Value "|" Bars(), "4|1"), P._OnSearchKey(0x0D, P._searchBox.Hwnd), eq("Enter: the focus in its box", DllCall("GetFocus", "Ptr"), BoxOf("ScrollMax").Hwnd)
            P.ShowTab(1), eq("the user goes to a tab without a match: no bar", tab.Value "|" Bars(), "1|0"), P._OnSearchKey(0x0D, P._searchBox.Hwnd), eq("... Enter: back to it", tab.Value "|" (DllCall("GetFocus", "Ptr") = BoxOf("ScrollMax").Hwnd), "4|1")
            Search(T("Cursor")), eq("on two tabs: stays at the one shown", tab.Value "|" (Bars() > 0), "4|1"), Search(T("Quality")), eq("only on another: that one", tab.Value, 2)
            P.ShowTab(1), Search("{window}"), P._OnSearchKey(0x0D, P._searchBox.Hwnd), eq("a description found, Enter: the box above it", tab.Value "|" (DllCall("GetFocus", "Ptr") = BoxOf("FileName").Hwnd), "2|1"), Search("")
            ; the Tab key: the tabs, the boxes of the tab shown, then the buttons below
            P.ShowTab(4), order := "", at := toggle.Hwnd
            Loop 12 {
                at := DllCall("GetNextDlgTabItem", "Ptr", P.Gui.Hwnd, "Ptr", at, "Int", false, "Ptr"), ctrl := GuiCtrlFromHwnd(at)
                order .= !IsObject(ctrl) ? "? " : (ctrl = tab) ? "tabs " : (ctrl = P._helpButton) ? "help" : P.TabOf(P.Pages[P._page], ctrl) " "
                if (IsObject(ctrl) && ctrl = P._helpButton)
                    break
            }
            eq("the Tab key", order, "tabs 4 4 4 4 4 4 4 4 4 help")
        } finally {
            settings["Format"] := saved, P._dirty := false
            if IsObject(P.Gui)
                P.Close()
        }
    }

    ; A screen lower than the window: at the top of the work area, so the title bar can be seen; else centered (as Windows places it)
    static LowScreen() {
        eq := (n, a, e) => TestRunner.Equal("LowScreen." n, a, e)
        eq("1080 at 150 %", PreferencesWindow.TooHigh(1037, {Top: 0, Bottom: 1008}), true)
        eq("the taskbar at the top", PreferencesWindow.TooHigh(1037, {Top: 72, Bottom: 1080}), true)
        eq("high enough", PreferencesWindow.TooHigh(691, {Top: 0, Bottom: 728}), false)
        PreferencesWindow.Show(1)
        WinGetPos(, &y, , &h, PreferencesWindow.Gui.Hwnd), MonitorGetWorkArea(, , &top)
        eq("the height foreseen", PreferencesWindow.OuterHeight(PreferencesWindow.Gui.Hwnd, PrefsForm.ButtonY + 41), h)
        TestRunner.True("LowScreen.title bar on the screen (" y ")", y >= top)
        PreferencesWindow.Cancel()
    }

    ; Preferences opens on the search window's screen, not on that of the window active before (12-29); from the tray menu, on the one given.
    ; With one monitor here, parts of its work area stand for the screens
    static OpensOn() {
        work := Win.WorkArea(MonitorGetPrimary())
        part := (right, left := 0) => {Left: work.Left + left, Top: work.Top, Right: work.Right - right, Bottom: work.Bottom}
        saved := {Opener: Win.OpenerArea, Area: SearchWindow.LastArea, At: SearchWindow.HiddenAt}
        check(name, expected, area := "") {
            PreferencesWindow.Show(1, , , area)
            WinGetPos(&x, , &w, , PreferencesWindow.Gui.Hwnd), PreferencesWindow.Cancel()
            middle := (expected.Left + expected.Right) // 2
            TestRunner.True("OpensOn." name " (" x + w // 2 ", expected " middle ")", Abs(x + w // 2 - middle) <= 1)
        }
        try {
            Win.OpenerArea := () => SearchWindow.RecentArea()
            SearchWindow.LastArea := part(100), SearchWindow.HiddenAt := A_TickCount
            check("the search window just hid", part(100))
            SearchWindow.HiddenAt := A_TickCount
            check("the tray menu", part(0, 100), part(0, 100))
            SearchWindow.HiddenAt := A_TickCount - SearchWindow.RecentMs - 1
            TestRunner.Equal("OpensOn.later: not known", SearchWindow.RecentArea(), "")
            check("later: the active window's screen, else in the middle", work)
        } finally Win.OpenerArea := saved.Opener, SearchWindow.LastArea := saved.Area, SearchWindow.HiddenAt := saved.At
    }

    static PreferencesFit() {
        savedLang := I18n.Lang
        for language in I18n.Languages() {                                   ; sorted by code, ja before zh-TW (Wine lacks both fonts, and Japanese measured too narrow after JhengHei was used first)
            lang := language[1]
            I18n.Init(lang)
            PreferencesWindow.Show(1, -3000, -3000)
            PreferencesWindow.BuildAll()                                         ; pages are built when needed: build them all before checking each page
            limit := PrefsForm.ButtonY - 6
            rightLimit := PrefsForm.ContentX + PrefsForm.ContentW + 3                   ; the thin line below sections (SS_ETCHEDHORZ) is 2 pixels wider
            for index, page in PreferencesWindow.Pages {
                if (page.Key = "Prefs.Page.Keyboard" && !AppSettings.Keyboard["CapsLock"]) {  ; Caps Lock as usual: "also in administrator windows" is grayed out, its description as always
                    desc := 0
                    for ctrl in page.Controls
                        desc := desc || (ctrl.Type = "Text" && ctrl.Text = I18n.T("Prefs.CapsLockElevated.Desc"))
                    TestRunner.True("PreferencesFit." lang " caps lock helper description", desc)
                    shieldCheck := "", shield := ""                       ; the UAC shield sits right after the checkbox text, not on top of the checkbox
                    for ctrl in page.Controls {
                        if (ctrl.Type = "CheckBox" && ctrl.Text = I18n.T("Prefs.CapsLockElevated"))
                            shieldCheck := ctrl
                        else if (ctrl.Type = "Pic")
                            shield := ctrl
                    }
                    if IsObject(shield) && IsObject(shieldCheck) {
                        shieldCheck.GetPos(&cx, &cy, &cw, &ch), shield.GetPos(&sx, &sy, , &sh)
                        TestRunner.True("PreferencesFit." lang " shield after the text (" cx + cw " <= " sx ")", cx + cw <= sx && sx <= cx + cw + 8)
                        TestRunner.True("PreferencesFit." lang " shield centered on the row", Abs((sy + sh / 2) - (cy + ch / 2)) <= 1)
                    }
                }
                editButtons := [], rights := Map(), previous := ""         ; every list's "Edit..." (after its read-only summary) ends where something else does
                for ctrl in page.Controls {
                    if (Trim(ctrl.Text) = I18n.T("WindowPicker.Detect"))         ; between the summary and "Advanced...", which is at the edge then
                        continue
                    ctrl.GetPos(&x, , &w)
                    if (ctrl.Type = "Button" && IsObject(previous) && previous.Type = "Edit" && (ControlGetStyle(previous) & 0x800))   ; ES_READONLY
                        editButtons.Push(x + w)
                    else
                        rights[x + w] := true
                    previous := ctrl
                }
                for right in editButtons
                    TestRunner.True("PreferencesFit." lang " " page.Key " Edit... aligned (" right ")", rights.Has(right))
                if (page.Key = "Prefs.Page.Snippets") {                   ; Hotkey, Keyword, Paste by, Restore clipboard after, Keyword prefix: one column, the first four alike, the last 120 (maintainer 12-30)
                    boxes := []
                    for ctrl in page.Controls {
                        if !((ctrl.Type = "Edit" && !(ControlGetStyle(ctrl) & 0x804)) || ctrl.Type = "DDL")   ; not read-only, not multi-line
                            continue
                        ctrl.GetPos(&x, &y, &w)
                        boxes.Push({X: x, Y: y, W: w})
                    }
                    grid := (boxes.Length >= 5) ? [boxes[boxes.Length - 4], boxes[boxes.Length - 3], boxes[boxes.Length - 2], boxes[boxes.Length - 1], boxes[boxes.Length]] : []
                    TestRunner.True("PreferencesFit." lang " snippets grid", grid.Length = 5 && grid[1].W = grid[2].W && grid[2].W = grid[3].W && grid[3].W = grid[4].W && grid[5].W = Win.Scale(120)
                        && grid[1].X = grid[2].X && grid[2].X = grid[3].X && grid[3].X = grid[4].X && grid[4].X = grid[5].X && grid[1].Y < grid[2].Y && grid[3].Y < grid[4].Y)
                }
                if (page.Key = "Prefs.Page.FileSearch") {                 ; File types' "Edit..." at the right edge, as on other pages (Decisions 12-16)
                    lineEnd := 0
                    for ctrl in page.Controls
                        if (ctrl.Type = "Button" && ctrl.Text = I18n.T("Prefs.EditList"))
                            ctrl.GetPos(&x, , &w), lineEnd := x + w
                    TestRunner.True("PreferencesFit." lang " " page.Key " right edge (" lineEnd ")", lineEnd = PrefsForm.ContentX + PrefsForm.ContentW - 16)   ; 16: inside the tab
                }
                if (page.Key = "Prefs.Page.Features") {                   ; the features' descriptions: one line each
                    long := ""
                    for feature in PrefsPages._features.Checks
                        for ctrl in page.Controls
                            if (ctrl.Type = "Text" && ctrl.Text = I18n.T("Prefs.Feature." feature ".Desc") && (ctrl.GetPos(, , &w), Win.TextExtent(ctrl.Hwnd, ctrl.Text) > Win.Scale(w)))
                                long .= feature " (" Win.TextExtent(ctrl.Hwnd, ctrl.Text) " > " Win.Scale(w) ") "
                    TestRunner.Equal("PreferencesFit." lang " feature descriptions on one line", long, "")
                }
                if (page.Key = "Prefs.Page.QuickSwitch") {                ; the table of dialogs: every text in full, all rows without scrolling, the shield beside its text
                    table := PrefsToolPages.Dialogs, cut := "", inner := (column) => SendMessage(0x101D, column - 1, 0, table.List.Hwnd)   ; LVM_GETCOLUMNWIDTH
                    for row in table.Rows {
                        nameW := Win.TextExtent(table.List.Hwnd, row.Name) + Win.Scale(22 + (row.Shield ? 24 : 0)), aboutW := Win.TextExtent(table.List.Hwnd, row.About) + Win.Scale(12)
                        if (nameW > inner(1) || aboutW > inner(2))
                            cut .= row.Name " (" nameW " > " inner(1) "), " row.About " (" aboutW " > " inner(2) "); "
                    }
                    TestRunner.Equal("PreferencesFit." lang " dialogs: the texts fit", cut, "")
                    TestRunner.Equal("PreferencesFit." lang " dialogs: rows without scrolling", SendMessage(0x1028, 0, 0, table.List.Hwnd), table.Rows.Length)   ; LVM_GETCOUNTPERPAGE
                }
                if (page.Key = "Prefs.Page.DateStamp") {                  ; the date format box is as wide as the hotkey box
                    widths := []
                    for ctrl in page.Controls
                        if (ctrl.Type = "Edit" && widths.Length < 2)
                            ctrl.GetPos(, , &w), widths.Push(w)
                    TestRunner.Equal("PreferencesFit." lang " date stamp widths", widths[1] " " widths[2], widths[1] " " widths[1])
                }
                if (page.Key = "Prefs.Page.Window") {                     ; "Keep the last search for": its name in the column of the names
                    nameX := "?", labelX := ""
                    for ctrl in page.Controls {
                        if (ctrl.Type = "Text" && ctrl.Text = I18n.T("Prefs.Window.LastSearch"))
                            ctrl.GetPos(&nameX)
                        else if (ctrl.Type = "Text" && ctrl.Text = I18n.T("Prefs.KeepLastQueryMinutes"))
                            ctrl.GetPos(&labelX)
                    }
                    TestRunner.Equal("PreferencesFit." lang " keep minutes: name in the left column", labelX, nameX)
                    ; the empty search box (#514, #670): Edit... / Clear... / Clear... each on its check box's row, ending at the right edge of the tab; the number
                    ; boxes in the column of the placeholder box above; nothing running into the buttons; the names of the numbers in the left column.
                    ; The two Clear... have the same text: the frequent items' one comes first
                    found := Map()
                    for ctrl in page.Controls
                        for key in ["Prefs.ShowPinned", "Prefs.ShowRecent", "Prefs.RecentCount", "Prefs.EditList", "Prefs.ClearFrequent", "Prefs.ClearRecent", "Prefs.ShowFrequent", "Prefs.FrequentCount"]
                            if (ctrl.Text = I18n.T(key) && !found.Has(key)) {
                                found[key] := ctrl
                                break
                            }
                    boxes := []
                    for ctrl in page.Controls
                        if (ctrl.Type = "Edit")
                            boxes.Push(ctrl)                                ; keep minutes, placeholder, number of frequent items, number of recent items
                    TestRunner.Equal("PreferencesFit." lang " empty box controls", found.Count "|" boxes.Length, "8|4")
                    if (found.Count = 8 && boxes.Length = 4) {
                        pos := Map()
                        for key, ctrl in found
                            ctrl.GetPos(&x, &y, &w, &h), pos[key] := {X: x, Y: y, R: x + w, M: y + h / 2}
                        boxes[2].GetPos(&placeholderX), boxes[3].GetPos(&frequentX, &frequentY, , &frequentH), boxes[4].GetPos(&countX, &countY, , &countH)
                        editPos := pos["Prefs.EditList"], clearPos := pos["Prefs.ClearRecent"], clearFreqPos := pos["Prefs.ClearFrequent"]
                        edge := PrefsForm.ContentX + PrefsForm.ContentW - 16
                        TestRunner.True("PreferencesFit." lang " empty box buttons at the right edge, numbers under the placeholder box ("
                            editPos.R " " clearFreqPos.R " " clearPos.R " " placeholderX " " countX " " frequentX ")"
                            , editPos.R = edge && clearFreqPos.R = edge && clearPos.R = edge && countX = placeholderX && frequentX = placeholderX)
                        TestRunner.True("PreferencesFit." lang " empty box buttons on their rows"
                            , Abs(editPos.M - pos["Prefs.ShowPinned"].M) <= 2 && Abs(clearFreqPos.M - pos["Prefs.ShowFrequent"].M) <= 2 && Abs(clearPos.M - pos["Prefs.ShowRecent"].M) <= 2)
                        TestRunner.True("PreferencesFit." lang " empty box: room before the buttons (" pos["Prefs.ShowPinned"].R " " pos["Prefs.ShowFrequent"].R " " pos["Prefs.ShowRecent"].R ")"
                            , pos["Prefs.ShowPinned"].R <= editPos.X && pos["Prefs.ShowFrequent"].R + 4 <= clearFreqPos.X && pos["Prefs.ShowRecent"].R + 4 <= clearPos.X)
                        TestRunner.True("PreferencesFit." lang " empty box: number row below Clear..., its name in the left column ("
                            pos["Prefs.RecentCount"].X " " pos["Prefs.ShowRecent"].X ")"
                            , countY >= clearPos.Y + 20 && pos["Prefs.ShowRecent"].X = countX && pos["Prefs.RecentCount"].X = labelX
                            && pos["Prefs.RecentCount"].R <= countX && Abs(pos["Prefs.RecentCount"].M - (countY + countH / 2)) <= 3)
                        freqPos := pos["Prefs.ShowFrequent"]
                        TestRunner.True("PreferencesFit." lang " empty box: frequent row between Edit... and Clear..., its number below it, its name in the left column ("
                            editPos.Y " " freqPos.Y " " frequentY " " clearPos.Y ")"
                            , freqPos.Y >= editPos.Y + 20 && frequentY >= clearFreqPos.Y + 20 && frequentY + frequentH <= clearPos.Y
                            && freqPos.X = frequentX && pos["Prefs.FrequentCount"].X = labelX && pos["Prefs.FrequentCount"].R <= frequentX
                            && Abs(pos["Prefs.FrequentCount"].M - (frequentY + frequentH / 2)) <= 3)
                    }
                }
                if (page.Key = "Prefs.Page.Window" || page.Key = "Prefs.Page.Keyboard") {   ; the input boxes / drop-downs of these pages share one left edge
                    lefts := "", count := 0
                    for ctrl in page.Controls
                        if (ctrl.Type = "Edit" || ctrl.Type = "DDL")
                            ctrl.GetPos(&x), lefts .= (lefts = "" ? "" : " ") x, count += 1
                    first := StrSplit(lefts, " ")[1], expected := ""
                    Loop count
                        expected .= (A_Index = 1 ? "" : " ") first
                    TestRunner.Equal("PreferencesFit." lang " " page.Key " controls aligned", lefts, expected)
                    TestRunner.Equal("PreferencesFit." lang " " page.Key " control count", count, page.Key = "Prefs.Page.Keyboard" ? 5 : 4)   ; Keyboard: + the history search keyword (#840)
                }
                suffix := I18n.T("Prefs.DefaultChoice", "")
                for ctrl in page.Controls                                   ; every drop-down marks exactly one option "(default)" and shows its longest option in full
                    if (ctrl.Type = "DDL") {
                        marked := 0
                        for text in ControlGetItems(ctrl)
                            marked += (SubStr(text, -StrLen(suffix)) = suffix)
                        ctrl.GetPos(, , &w)
                        TestRunner.Equal("PreferencesFit." lang " " page.Key " default marked once (" ControlGetItems(ctrl)[1] ")", marked, 1)
                        TestRunner.True("PreferencesFit." lang " " page.Key " drop-down fits (" ControlGetItems(ctrl)[1] ", " w " < " PrefsForm.ChoiceWidth(ctrl) ")", w >= PrefsForm.ChoiceWidth(ctrl))
                    }
                for ctrl in page.Controls                                   ; push buttons show their whole text (Edit Online / Import Theme / Open Themes Folder share a row)
                    if (ctrl.Type = "Button" && ctrl.Text != "" && (ControlGetStyle(ctrl) & 0xF) <= 1) {     ; BS_PUSHBUTTON / BS_DEFPUSHBUTTON, not split buttons
                        ctrl.GetPos(, , &w)
                        textW := Ceil(Win.TextExtent(ctrl.Hwnd, StrReplace(ctrl.Text, "&")) * 96 / A_ScreenDPI)
                        TestRunner.True("PreferencesFit." lang " " page.Key " button text fits (" ctrl.Text ": " textW " + 8 <= " w ")", textW + 8 <= w)   ; 8: the border and focus rectangle
                    }
                listButtons := Map("Prefs.Page.Hotkeys", "Prefs.AddExamples", "Prefs.Page.WebSearch", "Prefs.More"   ; the list's extra button ends before its filter box
                    , "Prefs.Page.Commands", "Prefs.More", "Prefs.Page.Snippets", "Prefs.More")
                if listButtons.Has(page.Key) {
                    buttonRight := "", filterX := "", deleteRight := "", buttonLeft := "", buttonW := "", buttonStyle := 0
                    for ctrl in page.Controls {
                        ctrl.GetPos(&x, , &w)
                        if (ctrl.Type = "Button" && ctrl.Text = I18n.T("Prefs.Delete"))
                            deleteRight := x + w
                        if (ctrl.Type = "Button" && ctrl.Text = I18n.T(listButtons[page.Key]))
                            buttonRight := x + w, buttonLeft := x, buttonW := w, buttonStyle := ControlGetStyle(ctrl)
                        else if (ctrl.Type = "Edit" && w = 160 && buttonRight != "" && filterX = "")
                            filterX := x
                    }
                    TestRunner.True("PreferencesFit." lang " " page.Key " list button before the filter (" buttonRight " + 8 <= " filterX ")"
                        , buttonRight != "" && filterX != "" && buttonRight + 8 <= filterX)
                    TestRunner.Equal("PreferencesFit." lang " " page.Key " list button spaced like Delete", buttonLeft - deleteRight, 8)
                    if (listButtons[page.Key] = "Prefs.More")                ; the drop-down button: as wide as Add / Edit / Delete, an arrow drawn by Windows
                        TestRunner.Equal("PreferencesFit." lang " " page.Key " More button", buttonW "|" (buttonStyle & 0xF), "80|12")   ; BS_SPLITBUTTON
                    else
                        TestRunner.True("PreferencesFit." lang " " page.Key " list button at least 80 (" buttonW ")", buttonW >= 80)
                }
                if page.HasOwnProp("Tab") {                                 ; a page with tabs: no label under its box, each check box on one line, all inside the frame; Screenshots: also the boxes at one line, the drop-downs alike
                    page.Tab.GetPos(&frameX, &frameY, &frameW, &frameH), line := 0, starts := Map(), widths := Map(), outside := "", lowest := 0
                    for ctrl in page.Controls {
                        ctrl.GetPos(&x, &y, &w, &h)
                        if (PreferencesWindow.TabOf(page, ctrl) && (x < frameX + 10 || y < frameY + 24 || x + w > frameX + frameW - 10 || y + h > frameY + frameH - 6))
                            outside .= ctrl.Type " " ctrl.Text " " x "," y "," w "," h "; "
                        if PreferencesWindow.TabOf(page, ctrl)
                            lowest := Max(lowest, y + h)
                        if (ctrl.Type = "Text" && A_Index < page.Controls.Length && TextTools.Match((after := page.Controls[A_Index + 1]).Type, "^(Edit|DDL|ComboBox|Hotkey)$")) {
                            after.GetPos(&boxX), textW := Ceil(Win.TextExtent(ctrl.Hwnd, ctrl.Text) * 96 / A_ScreenDPI), starts[boxX] := true
                            TestRunner.True("PreferencesFit." lang " label not covered (" ctrl.Text ": " x " + " textW " <= " boxX ")", x + textW <= boxX)
                        }
                        if (ctrl.Type = "DDL")
                            widths[w] := true
                        if (ctrl.Type = "ComboBox")                         ; Folder: the default place in full (27: the arrow button, border and margins)
                            textW := Ceil(Win.TextExtent(ctrl.Hwnd, "%USERPROFILE%\Pictures\Screenshots") * 96 / A_ScreenDPI), TestRunner.True("PreferencesFit." lang " Folder shows the default (" textW " + 27 <= " w ")", textW + 27 <= w)
                        if (ctrl.Type = "CheckBox")
                            textW := Ceil(Win.TextExtent(ctrl.Hwnd, ctrl.Text) * 96 / A_ScreenDPI), line := line ? line : h, TestRunner.True("PreferencesFit." lang " check box on one line (" ctrl.Text ")", h = line && textW + PrefsForm.CheckIndent <= w)
                    }
                    FileAppend("INFO PreferencesFit." lang " " page.Key ": lowest " lowest ", the frame ends at " frameY + frameH "`n", "*", "UTF-8")
                    TestRunner.Equal("PreferencesFit." lang " " page.Key ": inside the tab", outside, "")
                    if (page.Key = "Prefs.Page.Screenshot")
                        TestRunner.Equal("PreferencesFit." lang " Screenshots: boxes at one line, drop-downs alike", starts.Count "," widths.Count, "1,1")
                }
                bottom := 0, right := 0
                for ctrl in page.Controls {
                    ctrl.GetPos(&x, &y, &w, &h)
                    bottom := Max(bottom, y + h), right := Max(right, x + w)
                }
                if (bottom > limit)                                        ; too tall: where the height goes (fonts differ by language, e.g. YaHei UI is taller), to choose what to shorten
                    for ctrl in page.Controls {
                        ctrl.GetPos(, &y, , &h)
                        FileAppend(Format("INFO PreferencesFit.{} page {}: y {} h {} {} {}`n", lang, index, y, h, ctrl.Type, SubStr(StrReplace(ctrl.Text, "`n", " "), 1, 40)), "*")
                    }
                TestRunner.True("PreferencesFit." lang " page " index " (bottom " bottom ", limit " limit ")", bottom <= limit)
                TestRunner.True("PreferencesFit." lang " page " index " (right " right ", limit " rightLimit ")", right <= rightLimit)
            }
            PreferencesWindow.Close()
            if (lang = "en" || lang = "zh-CN") {                            ; the left column widths for Chinese and English are tuned and need no widening
                widened := ""
                for key in PrefsForm.LabelWidths
                    if (SubStr(key, 1, StrLen(lang) + 1) = lang " ")
                        widened .= key "; "
                TestRunner.Equal("PreferencesFit." lang " no widened pages", widened, "")
            }
        }
        I18n.Init(savedLang)
    }

    ; Windows Settings pages: found by name (and English name), can be turned off as a group
    ; Preferences subpages in search: one per page ("ALTRun Preferences: Appearance"), found by page name, the main entry "ALTRun Preferences" before the subpages
    static PreferencePages() {
        eq := (n, a, e) => TestRunner.Equal("PreferencePages." n, a, e)
        best(text) {
            top := ""
            for item in SystemProvider.Search(SearchQuery(text))
                if (!IsObject(top) || item.Score > top.Score)
                    top := item
            return IsObject(top) ? top.Source["Id"] : ""
        }
        count := 0
        for command in SystemProvider.Commands()
            count += (SubStr(command["Id"], 1, 12) = "Preferences.")
        eq("one per page", count, PreferencesWindow.PageKeys.Length)
        eq("appearance", best("appearance"), "Preferences.Appearance")
        eq("hotkeys page", best("preferences hotkeys"), "Preferences.Hotkeys")
        eq("main item first", best("altrun pref"), "Preferences")
        for command in SystemProvider.Commands()
            if (command["Id"] = "Preferences.Calculator")
                eq("title", command["Title"], "ALTRun Preferences: Calculator")
    }

    static SettingsPages() {
        eq := (n, a, e) => TestRunner.Equal("SettingsPages." n, a, e)
        find(text) {
            for item in SystemProvider.Search(SearchQuery(text))
                if (item.Source["Id"] = "SetBluetooth")
                    return item
            return ""
        }
        item := find("bluetooth")
        eq("found", IsObject(item) ? item.Title "|" item.Subtitle : "", "Bluetooth & devices|Windows Settings")
        pages := 0
        for command in SystemProvider.Commands()
            if command.Has("IsSetting")
                pages += 1
        TestRunner.True("SettingsPages.count " pages, pages >= 40)
        options := AppSettings.Feature("System")
        options["SettingsPages"] := 0
        eq("turned off", IsObject(find("bluetooth")), false)
        options["SettingsPages"] := 1
        eq("default on", AppSettings.Defaults()["Features"]["System"]["SettingsPages"], 1)
    }

    ; Gray descriptions in Preferences: each "<label>.Desc" has its label, and neither Chinese nor English is empty
    static PreferenceDescriptions() {
        count := 0
        for key, english in I18n.Strings {
            if !(SubStr(key, -5) = ".Desc")
                continue
            count += 1
            base := SubStr(key, 1, -5)
            TestRunner.True("PreferenceDescriptions.label " base, I18n.Strings.Has(base))
            TestRunner.True("PreferenceDescriptions.text " key, Trim(english) != "")
        }
        TestRunner.True("PreferenceDescriptions.count " count, count >= 50)
        for key in ["Prefs.RememberPosition.Desc", "Prefs.ShowOn.Desc", "Prefs.HideOnDeactivate.Desc", "Prefs.Hotkey.Desc"]
            TestRunner.True("PreferenceDescriptions.has " key, I18n.Strings.Has(key))
        ; Descriptions with Wiki links: every language has <a href="{1}">, the URL opens the Chinese / English page by UI language; other descriptions must have no links (they would show as is)
        for language in I18n.Languages() {
            strings := (language[1] = "en") ? I18n.Strings : I18n.ReadFile(language[1])
            for key, text in strings
                if (SubStr(key, -5) = ".Desc")
                    TestRunner.True("PreferenceDescriptions.link " language[1] " " key
                        , PrefsForm.DescLinks.Has(SubStr(key, 1, -5)) ? InStr(text, '<a href="{1}">') : !InStr(text, "<a "))
        }
        TestRunner.True("PreferenceDescriptions.link url", InStr(PrefsForm.DescLink("Prefs.SelectionHotkey"), "/wiki/") && PrefsForm.DescLink("Prefs.Hotkey") = "")
    }

    ; Preferences → Advanced: links show names (Home · GitHub · Release notes · Report a problem), copyright, the data folder line (long paths with an ellipsis, the full path on hover)
    static AdvancedPage() {
        eq := (n, a, e) => TestRunner.Equal("AdvancedPage." n, a, e)
        PreferencesWindow.Show("Prefs.Page.Advanced", -3000, -3000)
        try {
            texts := "", link := "", folder := ""
            for ctrl in PreferencesWindow.Pages[PreferencesWindow._page].Controls {
                if (ctrl.Type = "Link")
                    link := ctrl
                else if (ctrl.Type = "Text" && ctrl.Text = AppSettings.DataDir)
                    folder := ctrl
                if (ctrl.Type = "Text")
                    texts .= ctrl.Text "`n"
            }
            eq("three links", StrSplit(link.Text, "<a ").Length - 1, 3)
            eq("no bare website address", InStr(link.Text, ">zhugecaomao.github.io"), 0)
            eq("no issues link: Report a Problem... is below", InStr(link.Text, "/issues"), 0)
            eq("copyright", InStr(texts, "© 2013–" SubStr(App.Version, 1, 4) " zhugecaomao") > 0, true)
            eq("settings file row removed", InStr(texts, AppSettings.File), 0)
            eq("data folder: one line, path ellipsis", IsObject(folder) && (ControlGetStyle(folder) & 0x8100) = 0x8100, true)
            changedButton := PreferencesTests._Find(PreferencesWindow.Pages[PreferencesWindow._page].Controls, "Button", I18n.T("Prefs.ChangedSettings"))
            eq("changed settings button", IsObject(changedButton), true)
            ; every button in one grid of three columns from the left (Decisions 12-16): one width, columns at three x
            columns := Map(), widths := Map(), count := 0
            for ctrl in PreferencesWindow.Pages[PreferencesWindow._page].Controls
                if (ctrl.Type = "Button")
                    ctrl.GetPos(&x, , &w), columns[x] := true, widths[w] := true, count++
            eq("buttons: 9 in 3 columns, one width", count " " columns.Count " " widths.Count, "9 3 1")
            for w in widths
                eq("button width", w, Win.Scale(PrefsForm.ColumnW(3)))
            for key in ["Tray.CheckUpdate", "Prefs.ResetLearning"]
                PreferencesTests._Find(PreferencesWindow.Pages[PreferencesWindow._page].Controls, "Button", I18n.T(key)).GetPos(&x), eq(key " in the first column", x, Win.Scale(PrefsForm.InputX()))
            ; the window it opens: every changed setting with its value, read-only; opening it again brings back the same window
            ProblemReport.ShowChanged(PreferencesWindow.Gui)
            try {
                hwnd := ProblemReport._changedGui.Hwnd
                ProblemReport.ShowChanged(PreferencesWindow.Gui)
                eq("one window", ProblemReport._changedGui.Hwnd, hwnd)
                eq("title", WinGetTitle("ahk_id " hwnd), I18n.T("Changed.Title"))
                box := ""
                for ctrl in ProblemReport._changedGui
                    if (ctrl.Type = "Edit")
                        box := ctrl
                eq("lines", StrReplace(box.Value, "`r`n", "`n"), ProblemReport.ChangedLines(AppSettings.ChangedSettings(AppSettings.Data), true))
                eq("read-only", (ControlGetStyle(box) & 0x800) = 0x800, true)   ; ES_READONLY
            } finally {
                try ProblemReport._changedGui.Destroy()
                ProblemReport._changedGui := ""
            }
        } finally {
            PreferencesWindow.Close()
        }
        g := Gui()
        label := g.AddText("w100 0x100", "C:\A very long path\to a folder")
        tip := Win.AddTooltip(label.Hwnd, "C:\A very long path\to a folder")
        eq("tooltip added", DllCall("SendMessageW", "Ptr", tip, "UInt", 0x40D, "Ptr", 0, "Ptr", 0), 1)   ; TTM_GETTOOLCOUNT
        g.Destroy()
    }

    ; Preferences → Clipboard: settings that don't apply are grayed out (no saved history -> where / images; no images -> how many), also
    ; right after a click; what is on which tab; the unit after "Max length" on its row; the short boxes and Clear History Now alike
    static ClipboardPage() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardPage." n, a, e)
        options := AppSettings.Feature("Clipboard")
        saved := [options["Persist"], options["Images"]]
        for combo in [[1, 1, "1 1 1"], [1, 0, "1 1 0"], [0, 1, "0 0 0"]] {
            options["Persist"] := combo[1], options["Images"] := combo[2]
            PreferencesWindow.Show("Prefs.Page.Clipboard", -3000, -3000)
            try {
                page := PreferencesWindow.Pages[PreferencesWindow._page], controls := page.Controls
                find := (type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
                box := (key) => PreferencesTests._Next(controls, find("Text", key))
                PreferencesWindow.ShowTab(3)                                ; the controls of a tab not shown are disabled
                persist := find("CheckBox", "Prefs.ClipPersist"), images := find("CheckBox", "Prefs.ClipImages")
                state := () => box("Prefs.ClipStorage").Enabled " " images.Enabled " " box("Prefs.ClipMaxImages").Enabled
                eq("enabled " combo[1] " " combo[2], state(), combo[3])
                if (A_Index > 1)
                    continue
                press := (ctrl) => (SendMessage(0xF5, 0, 0, ctrl), Sleep(50))   ; BM_CLICK, then the Click event runs
                press(images), was := state(), press(persist), was .= " | " state(), press(persist), was .= " | " state(), press(images)
                eq("images off, history off, history on, images on", was " | " state(), "1 1 0 | 0 0 0 | 1 1 0 | 1 1 1")

                order := ""                                                 ; every row in its place: "1:" = the tab
                keys := ["Prefs.Section.ClipOpen", "Prefs.ClipHotkey", "Prefs.ClipKeyword", "Prefs.Section.ClipList", "Prefs.ClipSnippets", "Prefs.ClipFillThumbs"
                    , "", "Prefs.Section.ClipRecording", "Prefs.ClipMaxLength", "Prefs.ClipMerge", "Prefs.Section.ClipNever", "", "Prefs.Section.ClipKeep", "Prefs.ClipMaxItems", "Prefs.ClipKeepDays", "Prefs.ClipClear"
                    , "Prefs.Section.ClipSaving", "Prefs.ClipPersist", "Prefs.ClipStorage", "Prefs.ClipImages", "Prefs.ClipMaxImages"], expected := "", onTab := 1
                for key in keys
                    key = "" ? onTab += 1 : expected .= onTab ":" key " "
                for ctrl in controls
                    for key in keys
                        if (key != "" && ctrl.Type != "Tab3" && ctrl.Text = I18n.T(key))
                            order .= PreferencesWindow.TabOf(page, ctrl) ":" key " "
                eq("rows", order, expected)

                boxes := ""                                                 ; x and width: one column, one width on each tab: 120 (maintainer 12-30), 190 with the button (12-28)
                for key in ["Prefs.ClipHotkey", "Prefs.ClipKeyword", "Prefs.ClipMaxLength", "Prefs.ClipMaxItems", "Prefs.ClipKeepDays", "Prefs.ClipMaxImages"]
                    box(key).GetPos(&x, , &w), boxes .= (x - Win.Scale(PrefsForm.ContentX + 16)) " " w " | "
                first := StrSplit(boxes, " | ")[1]
                x := StrSplit(first, " ")[1]
                eq("boxes alike on each tab", boxes, Format("{1} {2} | {1} {2} | {1} {2} | {1} {3} | {1} {3} | {1} {3} | ", x, Win.Scale(120), Win.Scale(190)))
                box("Prefs.ClipMaxItems").GetPos(&x, , &w), find("Button", "Prefs.ClipClear").GetPos(&cx, , &cw)
                eq("Clear History Now lined up with Keep items (wider only if its text needs it)", cx " " (cw >= w), x " 1")
                box("Prefs.ClipStorage").GetPos(&x, , &w)
                eq("Save in up to the right edge", Abs(x + w - Win.Scale(PrefsForm.ContentX + PrefsForm.ContentW - 16)) <= 1, true)

                box("Prefs.ClipMaxLength").GetPos(&x, &y, &w), find("Text", "Prefs.ClipMaxLength.Unit").GetPos(&ux, &uy)
                eq("unit after the box, on its row", (ux - (x + w)) " " (uy - y), "6 3")

                off := ""                                                   ; the check boxes start where the boxes do, each with its title on the left
                for key, title in Map("Prefs.ClipSnippets", "Prefs.Page.Snippets", "Prefs.ClipFillThumbs", "Prefs.ClipThumbs", "Prefs.ClipMerge", "Prefs.ClipTwice", "Prefs.ClipPersist", "Prefs.ClipHistory", "Prefs.ClipImages", "Prefs.ClipPictures") {
                    find("CheckBox", key).GetPos(&x, &y), find("Text", title).GetPos(&tx, &ty)
                    if (x != Integer(StrSplit(first, " ")[1]) + Win.Scale(PrefsForm.ContentX + 16) || Abs(ty - y) > 3)
                        off .= key " "
                }
                eq("check boxes lined up with the boxes", off, "")
                PreferencesTests._ClipTable(eq)
            } finally {
                PreferencesWindow.Close()
                options["Persist"] := saved[1], options["Images"] := saved[2]
            }
        }
    }

    ; "Never record from": the default password managers and the user's own programs, by process name
    static _ClipTable(eq) {
        PreferencesWindow.ShowTab(2)
        table := PrefsSearchPages.ClipPrograms, list := table.List, base := "Features.Clipboard.IgnoreApps"
        saved := () => TextTools.JoinList(PreferencesWindow.BoundValue(base)) " | " TextTools.JoinList(PreferencesWindow.BoundValue(base "Off"))
        press := (row) => (list.Modify(0, "-Select"), list.Modify(row, "Select Focus"), SendMessage(0x100, 0x20, 0, list), Sleep(50))
        detect := (exe) => PrefsSearchPages.DetectClip({Exe: exe}, table.Lines(), table.Covers({Exe: exe}))
        notes := 0
        for ctrl in PreferencesWindow.Pages[PreferencesWindow._page].Controls
            notes += ctrl.Type = "Text" && ctrl.Text = I18n.T("Prefs.ClipIgnoreApps.Desc")
        eq("programs: the description only once", notes, 1)
        eq("programs: as saved", saved(), TextTools.JoinList(AppSettings.Defaults()["Features"]["Clipboard"]["IgnoreApps"]) " | ")
        eq("programs: a row", list.GetText(1, 1) "|" list.GetText(1, 2) "|" table.Rows[1].Text, "KeePass|" I18n.T("Prefs.ClipPassword") "|" I18n.T("Prefs.ClipPassword.Desc", "KeePass"))
        eq("programs: Detect on one of the rows", detect("KEEPASS.exe").Row, "KeePass")
        table.Add(detect("Vault.exe").Line), eq("programs: one added", saved(), "KeePass.exe, KeePassXC.exe, 1Password.exe, Bitwarden.exe, Vault.exe | ")
        eq("programs: Detect on it again", detect("vault.exe").Note, I18n.T("Prefs.List.Listed", "vault.exe"))
        press(3), press(5), eq("programs: two cleared, the user's own is kept", saved(), "KeePass.exe, KeePassXC.exe, Bitwarden.exe | Vault.exe")
        eq("programs: a row that is off", detect("1password.exe").Row, "1Password")
        table.Edited(["Vault.exe", "1Password.exe", "Chat.exe"]), eq("programs: Advanced", saved(), "KeePass.exe, KeePassXC.exe, 1Password.exe, Bitwarden.exe, Chat.exe | Vault.exe")
    }

    ; Preferences → Clipboard with clipboard history off: every setting grayed out (its hotkey isn't even registered, #751) but the
    ; check box at the top and "Clear History Now". It is the Features page's check box too: clicking either sets the other
    static ClipboardPageWhenOff() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardPageWhenOff." n, a, e)
        options := AppSettings.Feature("Clipboard")
        saved := options["Enabled"]
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        page := (key) => PreferencesWindow.Pages[PreferencesWindow._PageIndex(key)].Controls
        press := (ctrl) => (SendMessage(0xF5, 0, 0, ctrl), Sleep(50))        ; BM_CLICK, then the Click event runs
        state := () => (
            PreferencesWindow.Pages[PreferencesWindow._PageIndex("Prefs.Page.Clipboard")].Tab.Choose(3)   ; (the controls of a tab not shown are disabled)
            , controls := page("Prefs.Page.Clipboard")
            , toggle := find(controls, "CheckBox", "Prefs.Toggle.Clipboard")
            , persist := find(controls, "CheckBox", "Prefs.ClipPersist"), clear := find(controls, "Button", "Prefs.ClipClear")
            , "toggle " (IsObject(toggle) ? toggle.Value toggle.Enabled : "?")
                . " | persist " (IsObject(persist) ? persist.Enabled : "?") " | clear " (IsObject(clear) ? clear.Enabled : "?"))
        try {
            options["Enabled"] := 0
            PreferencesWindow.Show("Prefs.Page.Clipboard", -3000, -3000)
            try {
                eq("off", state(), "toggle 01 | persist 0 | clear 1")
                PreferencesWindow.Show("Prefs.Page.Features")
                check := find(page("Prefs.Page.Features"), "CheckBox", "Prefs.Feature.Clipboard")
                eq("Features check box", IsObject(check) ? check.Value : "?", 0)
                if IsObject(check)
                    press(check)
                eq("on via Features", state(), "toggle 11 | persist 1 | clear 1")
                PreferencesWindow.Show("Prefs.Page.Clipboard")
                toggle := find(page("Prefs.Page.Clipboard"), "CheckBox", "Prefs.Toggle.Clipboard")
                if IsObject(toggle)
                    press(toggle)
                eq("off via its own page", state() " | Features " (IsObject(check) ? check.Value : "?"), "toggle 01 | persist 0 | clear 1 | Features 0")
                eq("saved value", PreferencesWindow.BoundValue("Features.Clipboard.Enabled"), 0)
            } finally {
                PreferencesWindow.Close()
            }
            options["Enabled"] := 0                                         ; the Features page first: the Clipboard page starts from its value
            PreferencesWindow.Show("Prefs.Page.Features", -3000, -3000)
            try {
                check := find(page("Prefs.Page.Features"), "CheckBox", "Prefs.Feature.Clipboard")
                if IsObject(check)
                    press(check)
                PreferencesWindow.Show("Prefs.Page.Clipboard")
                eq("built after a click on Features", state(), "toggle 11 | persist 1 | clear 1")
            } finally {
                PreferencesWindow.Close()
            }
            options["Enabled"] := 1
            PreferencesWindow.Show("Prefs.Page.Clipboard", -3000, -3000)
            try eq("on", state(), "toggle 11 | persist 1 | clear 1")
            finally PreferencesWindow.Close()
        } finally {
            options["Enabled"] := saved
        }
    }

    ; Preferences → Quick Switch: labels on the left, everything else from one line on; with the check box at the top off the rest is grayed out.
    ; The table of dialogs (CheckTable): what is ticked is saved, the user's own lines keep their row when they are turned off
    static QuickSwitchPage() {
        eq := (n, a, e) => TestRunner.Equal("QuickSwitchPage." n, a, e)
        options := AppSettings.Data["Extensions"]["QuickSwitch"], saved := Map()
        for key in ["Enabled", "DialogWindows", "DialogWindowsOff", "GimpDialogs"]
            saved[key] := options[key]
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        value := (name) => PreferencesTests._BoundValue("Extensions.QuickSwitch." name)
        lines := (name) => TextTools.JoinList(value(name), "; ")
        try {
            options["Enabled"] := 0, options["GimpDialogs"] := 0
            options["DialogWindows"] := ["ahk_class SunAwtDialog ahk_exe javaw.exe"], options["DialogWindowsOff"] := ["ahk_exe old.exe"]
            PreferencesWindow.Show("Prefs.Page.QuickSwitch", -3000, -3000)
            try {
                controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls, table := PrefsToolPages.Dialogs, list := table.List
                toggle := find(controls, "CheckBox", "Prefs.Toggle.QuickSwitch"), auto := find(controls, "CheckBox", "Prefs.QSAuto"), keyBox := ""
                for ctrl in controls
                    if (ctrl.Type = "Text" && ctrl.Text = I18n.T("Prefs.QSHotkey"))
                        keyBox := controls[A_Index + 1]
                state := () => toggle.Value toggle.Enabled " | " list.Enabled " | " auto.Enabled
                eq("off", state(), "01 | 0 | 0")
                SendMessage(0xF5, 0, 0, toggle), Sleep(50)                      ; BM_CLICK
                eq("turned on", state(), "11 | 1 | 1")
                toggle.GetPos(&tx), auto.GetPos(&ax), keyBox.GetPos(&hx)
                eq("the controls start at one line", ax " " hx, tx " " tx)

                ticked := "", names := ""
                Loop list.GetCount()
                    ticked .= (list.GetNext(A_Index - 1, "C") = A_Index) ? 1 : 0, names .= (A_Index > 8 || A_Index = 1) ? list.GetText(A_Index) "|" : ""
                eq("ticked: as saved, the user's own last", ticked, "1110111010"), eq("... by their programs' names", names, I18n.T("Prefs.QSStandard") "|javaw.exe|old.exe|")
                eq("nothing to apply yet", PreferencesWindow._dirty && !saved["Enabled"], 0)
                list.Modify(4, "Check"), list.Modify(3, "-Check"), list.Modify(9, "-Check"), list.Modify(10, "Check"), Sleep(50)
                eq("clicked", value("GimpDialogs") value("WpsDialogs") value("StandardDialogs") value("AdminDialogs"), "1010")
                eq("the user's own: the ones ticked", lines("DialogWindows"), "ahk_exe old.exe"), eq("... and not", lines("DialogWindowsOff"), "ahk_class SunAwtDialog ahk_exe javaw.exe")
                table.Add("ahk_exe new.exe")
                eq("one more: ticked, its row selected", lines("DialogWindows") "|" list.GetNext(), "ahk_exe old.exe; ahk_exe new.exe|11")
                table.Edited(["ahk_exe NEW.exe", "ahk_class SunAwtDialog ahk_exe javaw.exe"])
                eq("edited as text: what was off stays off", lines("DialogWindows") "|" lines("DialogWindowsOff") "|" list.GetCount(), "ahk_exe NEW.exe|ahk_class SunAwtDialog ahk_exe javaw.exe|10")
                eq("the built-in ones stay as they were clicked", value("GimpDialogs") value("WpsDialogs") value("StandardDialogs"), "101")
                eq("the row of a dialog that is covered", table.Select(I18n.T("Prefs.QSBlender")) "|" list.GetNext() "|" table.Select("nothing"), "1|6|0")

                InfoTip.ShowRow(list.Hwnd, 1), tip := InfoTip.Shown
                eq("the mouse on a row: all about it", IsObject(tip) ? tip.Title "|" tip.Text : "", I18n.T("Prefs.QSStandard") "|" I18n.T("Prefs.QSStandard.Desc"))
                WinGetPos(, , &tipW, , InfoTip.Gui)
                eq("... no wider than the second column (" tipW ")", tipW <= SendMessage(0x101D, 1, 0, list.Hwnd), true)   ; LVM_GETCOLUMNWIDTH
                InfoTip.ShowRow(list.Hwnd, 9), tip := InfoTip.Shown
                eq("... of the user's own the line", IsObject(tip) && InStr(tip.Text, "ahk_exe NEW.exe") = 1, true)
                InfoTip.ShowRow(list.Hwnd, 0), eq("below the rows: none", IsObject(InfoTip.Shown), false)
                InfoTip.ShowRow(list.Hwnd, 2), PreferencesWindow.SelectPage(1), eq("another page: gone", IsObject(InfoTip.Shown), false)
                found := PreferencesWindow.PageMatches(PreferencesWindow.SearchTexts(PreferencesWindow.Pages), "autocad lt")
                for index, page in PreferencesWindow.Pages
                    if (page.Key = "Prefs.Page.QuickSwitch")
                        eq("the search finds what is in the tips", found.Has(index) && found[index] = list, true)
            } finally {
                PreferencesWindow.Close()
            }
            eq("closed: no tips left", InfoTip._rows.Count, 0)
        } finally {
            for key, was in saved
                options[key] := was
        }
    }
    static _BoundValue(path) {
        for bind in PreferencesWindow.Binds
            if (bind.Path = path)
                return bind.Read.Call()
    }

    ; Preferences → Dialog Panel in sections: the names at one line, the boxes, check boxes and the descriptions of the boxes at another
    static DialogPanelPage() {
        eq := (n, a, e) => TestRunner.Equal("DialogPanelPage." n, a, e)
        PreferencesWindow.Show("Prefs.Page.QSPanel", -3000, -3000)
        try {
            controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
            find := (type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
            left(ctrl) {
                x := "none"
                if IsObject(ctrl)
                    ctrl.GetPos(&x)
                return x " "
            }
            alike(x, count) {
                text := ""
                Loop count
                    text .= x " "
                return text
            }
            labels := column := ""
            for key in ["Prefs.QSPanelShow", "Prefs.QSPanelSearch", "Prefs.QSRecent", "Prefs.QSFavorites", "Prefs.QSMenu"]
                labels .= left(find("Text", key)), column .= left(PreferencesTests._Next(controls, find("Text", key)))
            for key in ["Prefs.QSPanelSearch.Desc", "Prefs.QSRecent.Desc", "Prefs.QSFavorites.Desc"]
                column .= left(find("Text", key))
            for key in ["Prefs.QSPanel", "Prefs.QSFavoritesFlat"]
                column .= left(find("CheckBox", key))
            find("Text", "Prefs.QSPanelSection").GetPos(&titleX)
            eq("the names at one line", labels, alike(titleX + PrefsForm.Indent, 5))
            eq("boxes, descriptions and check boxes at another", column, alike(StrSplit(column, " ")[1], 10))
            eq("names left-aligned", ControlGetStyle(find("Text", "Prefs.QSPanelSearch")) & 0x2, 0)   ; SS_RIGHT
        } finally {
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Date Stamp in sections: the check box at the top first, the labels left-aligned at its left edge; with it off the
    ; rest of the page is grayed out, and clicking it brings it back
    static DateStampPage() {
        eq := (n, a, e) => TestRunner.Equal("DateStampPage." n, a, e)
        options := AppSettings.Data["Extensions"]["AutoDate"]
        saved := options.Clone(), defaults := AppSettings.Defaults()["Extensions"]["AutoDate"]
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        try {
            options["Enabled"] := 0
            for key in ["RenameWindows", "RenameWindowsOff", "AppendWindows", "AppendWindowsOff", "Arke"]
                options[key] := defaults[key]
            PreferencesWindow.Show("Prefs.Page.DateStamp", -3000, -3000)
            try {
                controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
                toggle := find(controls, "CheckBox", "Prefs.Toggle.AutoDate"), dateLabel := find(controls, "Text", "Prefs.DateFormat")
                listButton := find(controls, "Button", "Prefs.AdvancedList")
                found := IsObject(toggle) " " IsObject(dateLabel) " " IsObject(listButton)
                eq("controls found", found, "1 1 1")
                if (found != "1 1 1")
                    return
                tables := PrefsToolPages.DateTables, state := () => toggle.Value toggle.Enabled " | " dateLabel.Enabled " | " listButton.Enabled " | " tables.Files.List.Enabled tables.Texts.List.Enabled
                eq("off", state(), "01 | 0 | 0 | 00")
                SendMessage(0xF5, 0, 0, toggle), Sleep(50)                      ; BM_CLICK
                eq("turned on", state(), "11 | 1 | 1 | 11")
                toggle.GetPos(&tx), dateLabel.GetPos(&fx), tables.Files.List.GetPos(&lx), PreferencesTests._Find(controls, "Edit", "dd.MM.yyyy").GetPos(&bx)
                eq("labels and tables at one left edge", lx, fx), eq("the check box above the boxes", tx, bx)
                eq("labels left-aligned", ControlGetStyle(dateLabel) & 0x2, 0)    ; SS_RIGHT
                column := (table) => SendMessage(0x101D, 0, 0, table.List)       ; LVM_GETCOLUMNWIDTH
                eq("the second columns start at one line", column(tables.Files), column(tables.Texts))
                PreferencesTests._DateStampTables(eq, tables, defaults)
                ; the examples follow the format and separator, before Apply
                examples() {
                    texts := ""
                    for ctrl in controls
                        if (ctrl.Type = "Text" && InStr(ctrl.Text, " → ") > 0)
                            texts .= ctrl.Text "`n"
                    return texts
                }
                shows := (newName, added) => I18n.T("Prefs.RenameWindows.Desc", newName) "`n" I18n.T("Prefs.AppendWindows.Desc", added) "`n"
                eq("examples", examples(), shows("Report - 16.10.2026.docx", " - 16.10.2026"))
                formatBox := PreferencesTests._Find(controls, "Edit", "dd.MM.yyyy"), separator := PreferencesTests._Find(controls, "DDL", I18n.T("Prefs.DefaultChoice", I18n.T("Prefs.DateSep.Spaced")))
                ControlSetText("yyyy-MM-dd", formatBox), ControlChooseIndex(3, separator)
                TestUtil.WaitFor(() => InStr(examples(), "_2026") > 0)
                eq("examples: another format and separator", examples(), shows("Report_2026-10-16.docx", "_2026-10-16"))
                ControlSetText("d&M", formatBox)
                TestUtil.WaitFor(() => InStr(examples(), "&") > 0)
                eq("examples: an & shows", examples(), shows("Report_16&10.docx", "_16&10"))
                ControlSetText("", formatBox)
                TestUtil.WaitFor(() => InStr(examples(), "16.10.2026") > 0)
                eq("examples: no format is the default one", examples(), shows("Report_16.10.2026.docx", "_16.10.2026"))
                eq("the help of the list", PrefsForm.Examples["Prefs.AppendWindows"].Call(), "_16.10.2026")
            } finally {
                PreferencesWindow._dirty := false, PreferencesWindow.Close()
            }
        } finally {
            for key, was in saved
                options[key] := was
        }
    }

    ; The rows for the usual windows and the user's own are one setting (CheckTable, Usual). The lists are the defaults when the page opens
    static _DateStampTables(eq, tables, defaults) {
        join := (lines) => TextTools.JoinList(lines), bound := (name) => PreferencesWindow.BoundValue("Extensions.AutoDate." name), files := () => join(bound("RenameWindows"))
        list := tables.Files.List, press := (row) => (list.Modify(0, "-Select"), list.Modify(row, "Select Focus"), SendMessage(0x100, 0x20, 0, list), Sleep(50))   ; the space bar, as a user does it: Modify doesn't raise ItemCheck
        ticked(list) {
            text := ""
            Loop list.GetCount()
                text .= (list.GetNext(A_Index - 1, "C") = A_Index) ? 1 : 0
            return text
        }
        eq("all ticked by default but Notepad++, where Ctrl+D duplicates the line", ticked(list) " " ticked(tables.Texts.List), "1111 11101")
        eq("untouched: the same lines, in the same order", files() " | " join(bound("AppendWindows")), join(defaults["RenameWindows"]) " | " join(defaults["AppendWindows"]))
        press(3), eq("a row cleared: its lines are gone", files(), "ahk_class CabinetWClass, ahk_class Progman, ahk_class WorkerW, ahk_class #32770")
        press(3), eq("ticked again: all back", files(), join(defaults["RenameWindows"]))
        press(4), eq("Arke: a setting of its own", bound("Arke") "|" (files() = join(defaults["RenameWindows"])), "0|1"), press(4)

        listPath := "Extensions.AutoDate.RenameWindows", working := PreferencesWindow.Working["Extensions"]["AutoDate"], was := working["RenameWindows"]
        controls := PrefsForm._current.Controls, count := controls.Length, binds := PreferencesWindow.Binds.Length, y := PrefsForm._y
        make := (rows*) => CheckTable(rows, {Headers: ["Prefs.DateCol.Programs", "Prefs.DateCol.When"], Rows: 4, Added: {Path: listPath, Off: listPath "Off", About: "Prefs.QSAdded", Desc: "Prefs.QSAdded.Desc"}})
        try {                                                               ; a list edited by hand
            working["RenameWindows"] := ["ahk_exe a.exe", "ahk_class Progman", "AHK_CLASS ttotal_cmd"], working["RenameWindowsOff"] := ["ahk_exe off.exe"]
            table := make([["ahk_class CabinetWClass", "ahk_class Progman"], "Prefs.DateExplorer"], [["ahk_class #32770"], "Prefs.DateDialogs"], [["ahk_class TTOTAL_CMD", "ahk_class TSTDTREEDLG"], "Prefs.DateTC"])
            list := table.List, saved := () => ticked(list) " " join(table.Ticked())
            eq("by hand: the rows that have some of the lines, the user's own, those turned off", saved(), "10110 ahk_class Progman, AHK_CLASS ttotal_cmd, ahk_exe a.exe")
            table.Edited(["ahk_exe b.exe", "ahk_class #32770", "ahk_class CabinetWClass", "ahk_exe OFF.exe"])
            eq("Advanced: a line of a row goes to the row", saved(), "11110 ahk_class Progman, ahk_class CabinetWClass, ahk_class #32770, AHK_CLASS ttotal_cmd, ahk_exe b.exe")
            press(3), press(3)
            eq("cleared and ticked: all its lines", saved(), "11110 ahk_class Progman, ahk_class CabinetWClass, ahk_class #32770, ahk_class TTOTAL_CMD, ahk_class TSTDTREEDLG, ahk_exe b.exe")
            press(2), table.Edited(["ahk_class #32770"])
            eq("Advanced: a line of a row that is off turns it on", saved(), "111 ahk_class Progman, ahk_class CabinetWClass, ahk_class #32770, ahk_class TTOTAL_CMD, ahk_class TSTDTREEDLG")
            g := Gui(, "Rename")
            working["RenameWindows"] := [], own := make([["ahk_class TTOTAL_CMD", "ahk_class AutoHotkeyGUI"], "Prefs.DateTC"])
            eq("Detect: the row for a window", own.Covers({Hwnd: g.Hwnd}) "|" table.Covers({Hwnd: g.Hwnd}), I18n.T("Prefs.DateTC") "|")
            g.Destroy()
        } finally {
            working["RenameWindows"] := was, working["RenameWindowsOff"] := []
            while (controls.Length > count)
                InfoTip._rows.Delete(controls[-1].Hwnd), DllCall("DestroyWindow", "Ptr", controls.Pop().Hwnd)
            PreferencesWindow.Binds.Length := binds, PrefsForm._y := y
        }
    }

    ; Preferences → Scripts in sections: the check box at the top first (the same setting as on the Features page, the two in step),
    ; then three tabs, the labels left-aligned; with it off the rest of the page is grayed out but the tabs. Edit, Run and More are gray
    ; until a script is selected; the list fills the tab
    static ScriptsPage() {
        eq := (n, a, e) => TestRunner.Equal("ScriptsPage." n, a, e)
        options := AppSettings.Feature("Scripts")
        saved := options["Enabled"]
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        page := (key) => PreferencesWindow.Pages[PreferencesWindow._PageIndex(key)].Controls
        press := (ctrl) => (SendMessage(0xF5, 0, 0, ctrl), Sleep(50))        ; BM_CLICK, then the Click event runs
        state := () => (
            controls := page("Prefs.Page.Scripts")
            , toggle := find(controls, "CheckBox", "Prefs.Toggle.Scripts"), folder := find(controls, "Button", "Prefs.ScriptsFolder")
            , keyword := find(controls, "Text", "Prefs.ScriptKeyword")
            , PreferencesWindow.ShowTab(2), keywordOn := IsObject(keyword) ? keyword.Enabled : "?", PreferencesWindow.ShowTab(1)   ; (AutoHotkey disables what is on a tab not shown)
            , "toggle " (IsObject(toggle) ? toggle.Value toggle.Enabled : "?")
                . " | folder " (IsObject(folder) ? folder.Enabled : "?") " | keyword " keywordOn)
        try {
            options["Enabled"] := 0
            PreferencesWindow.Show("Prefs.Page.Scripts", -3000, -3000)
            try {
                eq("off", state(), "toggle 01 | folder 0 | keyword 0")
                controls := page("Prefs.Page.Scripts")
                toggle := find(controls, "CheckBox", "Prefs.Toggle.Scripts")
                folderLabel := find(controls, "Text", "Prefs.Group.ScriptsFolder"), keyword := find(controls, "Text", "Prefs.ScriptKeyword")
                found := IsObject(toggle) " " IsObject(folderLabel) " " IsObject(keyword)
                eq("controls found", found, "1 1 1")
                if (found = "1 1 1") {
                    toggle.GetPos(&tx), folderLabel.GetPos(&fx), keyword.GetPos(&kx)
                    eq("labels at one left edge, inside the tab", fx " " kx, Format("{1} {1}", Win.Scale(PrefsForm.ContentX + 16)))
                    eq("labels left-aligned", (ControlGetStyle(folderLabel) & 0x2) " " (ControlGetStyle(keyword) & 0x2), "0 0")   ; SS_RIGHT
                    find(controls, "CheckBox", "Prefs.ScriptSubfolders").GetPos(&sx), PreferencesTests._Next(controls, keyword).GetPos(&bx)
                    eq("Include subfolders at the line of the boxes", sx, bx)
                }
                PreferencesWindow.Show("Prefs.Page.Features")
                check := find(page("Prefs.Page.Features"), "CheckBox", "Prefs.Feature.Scripts")
                if IsObject(check)
                    press(check)
                PreferencesWindow.Show("Prefs.Page.Scripts")
                eq("on via Features", state(), "toggle 11 | folder 1 | keyword 1")
                if IsObject(toggle)
                    press(toggle)
                eq("off via its own page", state() " | Features " (IsObject(check) ? check.Value : "?"), "toggle 01 | folder 0 | keyword 0 | Features 0")
                eq("saved value", PreferencesWindow.BoundValue("Features.Scripts.Enabled"), 0)
            } finally {
                PreferencesWindow.Close()
            }
            options["Enabled"] := 1
            root := A_Temp "\ALTRun-prefs-scripts-page", before := [ScriptProvider.Folder, ScriptProvider.Scripts]
            try DirDelete(root, true)
            DirCreate(root), FileAppend("; @altrun.title Backup`n", root "\backup.ahk", "UTF-8"), ScriptProvider.Folder := root
            PreferencesWindow.Show("Prefs.Page.Scripts", -3000, -3000)
            try {
                eq("on", state(), "toggle 11 | folder 1 | keyword 1")
                shown := PreferencesWindow.Pages[PreferencesWindow._page], list := PrefsListPages._scriptList, detail := PrefsListPages._scriptDetail
                buttons() {
                    result := ""
                    for button in PrefsListPages._scriptButtons
                        result .= button.Text " " button.Enabled "|"
                    return result
                }
                eq("three tabs", shown.TabCount, 3)
                eq("no script selected: nothing to edit or run", buttons(), "Edit 0|Run 0|More 0|")
                PostMessage(0x100, 0x28, 0, list), TestUtil.WaitFor(() => detail.Text != "")   ; the Down key: a row selected by Modify raises no event
                eq("one selected", buttons() SubStr(detail.Text, -11), "Edit 1|Run 1|More 1|\backup.ahk")
                toggle := find(shown.Controls, "CheckBox", "Prefs.Toggle.Scripts"), press(toggle)
                eq("turned off: gray, the tabs not", buttons() list.Enabled shown.Tab.Enabled, "Edit 0|Run 0|More 0|01")
                press(toggle), eq("on again: the script is still selected", buttons() list.Enabled, "Edit 1|Run 1|More 1|1")
                PrefsListPages._scriptFilter.Value := "nothing like it", PrefsListPages._FillScripts(false)
                eq("filtered out", buttons() detail.Text, "Edit 0|Run 0|More 0|")
                list.GetPos(, &ly, , &lh), detail.GetPos(, &dy, , &dh), PrefsListPages._scriptButtons[1].GetPos(, &by)
                TestRunner.True("ScriptsPage.the list fills the tab, the details between it and the buttons (" lh ", " dy - ly - lh ", " by - dy - dh ")"
                    , lh > Win.Scale(250) && dy - ly - lh >= Win.Scale(4) && dy - ly - lh <= Win.Scale(8) && by - dy - dh >= Win.Scale(6) && by - dy - dh <= Win.Scale(10))
                labels(all) {
                    result := ""
                    for each in PrefsListPages.ScriptActions({Path: root "\backup.ahk", Name: "backup.ahk", FileName: "backup.ahk", Title: "Backup"}, all)
                        result .= (IsObject(each) ? each.Label : "-") "|"
                    return result
                }
                eq("right-click: Edit first, Run", SubStr(labels(true), 1, 5) (InStr(labels(true), "|Run|") > 0), "Edit|1")
                eq("More: without those two", InStr(labels(false), "Edit|") InStr(labels(false), "Run|") (SubStr(labels(false), -10) = "Copy Path|"), "001")
            } finally {
                PreferencesWindow.Close(), ScriptProvider.Folder := before[1], ScriptProvider.Scripts := before[2]
                try DirDelete(root, true)
            }
        } finally {
            options["Enabled"] := saved
        }
    }

    ; Preferences → Calculator on two tabs, below the check box that turns it on (the same setting as on the Features page, the two in step):
    ; the names at one line, the boxes, check boxes and descriptions at another; with it off the rest is grayed out except Clear..., and turning it on again leaves
    ; "Rows shown" grayed out while "Remember calculations" is off
    static CalculatorPage() {
        eq := (n, a, e) => TestRunner.Equal("CalculatorPage." n, a, e)
        options := AppSettings.Feature("Calculator")
        saved := [options["Enabled"], options["History"], options["StructuralCalc"]]
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        page := (key) => PreferencesWindow.Pages[PreferencesWindow._PageIndex(key)].Controls
        press := (ctrl) => (SendMessage(0xF5, 0, 0, ctrl), Sleep(50))        ; BM_CLICK, then the Click event runs
        turnTo := (n) => PreferencesWindow.Pages[PreferencesWindow._PageIndex("Prefs.Page.Calculator")].Tab.Choose(n)   ; (the controls of a tab not shown are disabled)
        state := () => (
            controls := page("Prefs.Page.Calculator"), turnTo(1)
            , toggle := find(controls, "CheckBox", "Prefs.Toggle.Calculator"), currency := find(controls, "CheckBox", "Prefs.Currency")
            , clear := find(controls, "Button", "Prefs.ClearRecent"), count := PreferencesTests._Next(controls, find(controls, "Text", "Prefs.CalcHistoryCount"))   ; its number box
            , coverBox := PreferencesTests._Next(controls, find(controls, "Text", "Prefs.RebarCover"))
            , "toggle " (IsObject(toggle) ? toggle.Value toggle.Enabled : "?") " | currency " (IsObject(currency) ? currency.Enabled : "?")
                . " | clear " (IsObject(clear) ? clear.Enabled : "?") " | rows " (IsObject(count) ? count.Enabled : "?") " | cover " (IsObject(coverBox) ? (turnTo(2), coverBox.Enabled) : "?"))
        try {
            options["Enabled"] := 0, options["History"] := 0, options["StructuralCalc"] := 1
            PreferencesWindow.Show("Prefs.Page.Calculator", -3000, -3000)
            try {
                eq("off", state(), "toggle 01 | currency 0 | clear 1 | rows 0 | cover 0")
                controls := page("Prefs.Page.Calculator")
                toggle := find(controls, "CheckBox", "Prefs.Toggle.Calculator"), remember := find(controls, "CheckBox", "Prefs.CalcHistory")
                cover := find(controls, "Text", "Prefs.RebarCover"), rows := find(controls, "Text", "Prefs.CalcHistoryCount")
                structural := find(controls, "CheckBox", "Prefs.StructuralCalc"), rmb := find(controls, "CheckBox", "Prefs.RmbUppercase")
                found := IsObject(toggle) " " IsObject(remember) " " IsObject(cover) " " IsObject(rows) " " IsObject(structural) " " IsObject(rmb)
                eq("controls found", found, "1 1 1 1 1 1")
                if (found = "1 1 1 1 1 1") {
                    left(ctrl) {
                        x := "none"
                        if IsObject(ctrl)
                            ctrl.GetPos(&x)
                        return x " "
                    }
                    alike(x, times) {
                        text := ""
                        Loop times
                            text .= x " "
                        return text
                    }
                    pageOf := PreferencesWindow.Pages[PreferencesWindow._page], labels := column := widths := tabs := ""
                    for key in ["Prefs.CalcDecimals", "Prefs.CalcHistoryCount", "Prefs.RebarCover", "Prefs.MaxBarSpacing", "Prefs.BarPrefix", "Prefs.BarSizes"] {
                        label := find(controls, "Text", key), box := PreferencesTests._Next(controls, label), box.GetPos(, , &w)
                        labels .= left(label), column .= left(box) left(find(controls, "Text", key ".Desc")), widths .= w " ", tabs .= PreferencesWindow.TabOf(pageOf, box)
                    }
                    for key in ["Prefs.CalcMoney", "Prefs.CalcRemember"]
                        labels .= left(find(controls, "Text", key))
                    for key in ["Prefs.Currency", "Prefs.RmbUppercase", "Prefs.CalcHistory", "Prefs.StructuralCalc"]
                        check := find(controls, "CheckBox", key), column .= left(check), tabs .= PreferencesWindow.TabOf(pageOf, check)
                    column .= left(find(controls, "Button", "Prefs.ClearRecent")), tabs .= PreferencesWindow.TabOf(pageOf, toggle)
                    eq("the names at one line", labels, alike(StrSplit(labels, " ")[1], 8))
                    eq("boxes, descriptions, check boxes and the button at another", column, alike(StrSplit(column, " ")[1], 17))
                    eq("what is on each tab, the toggle above them", tabs, "11222211120")
                    eq("boxes 120 wide (Decisions 12-16)", widths, alike(Win.Scale(120), 6))
                    eq("uppercase amount: grayed out with the calculator off", rmb.Enabled, 0)
                    eq("labels left-aligned", ControlGetStyle(cover) & 0x2, 0)      ; SS_RIGHT
                    bound := ""
                    for bind in PreferencesWindow.Binds
                        if (bind.Path = "Features.Calculator.BarSizes")
                            bound := bind.Read.Call()
                    eq("bar sizes saved as numbers", (bound is Array && bound.Length) ? Type(bound[1]) : "?", "Integer")
                }
                PreferencesWindow.Show("Prefs.Page.Features")
                check := find(page("Prefs.Page.Features"), "CheckBox", "Prefs.Feature.Calculator")
                if IsObject(check)
                    press(check)
                eq("on via Features: rows still follow Remember", state(), "toggle 11 | currency 1 | clear 1 | rows 0 | cover 1")
                turnTo(1)
                if IsObject(rmb) {
                    eq("uppercase amount: on with the calculator", rmb.Enabled, 1)
                    press(rmb)
                    bound := ""
                    for bind in PreferencesWindow.Binds
                        if (bind.Path = "Features.Calculator.RmbUppercase")
                            bound := bind.Read.Call()
                    eq("uppercase amount: saved as checked", bound, 1)
                }
                PreferencesWindow.Show("Prefs.Page.Calculator"), turnTo(1)
                if IsObject(remember)
                    press(remember)
                eq("remember checked", state(), "toggle 11 | currency 1 | clear 1 | rows 1 | cover 1")
                if IsObject(structural)
                    press(structural)
                eq("structural results off: the beam values grayed out", state(), "toggle 11 | currency 1 | clear 1 | rows 1 | cover 0")
                if IsObject(toggle)
                    press(toggle)
                eq("off via its own page", state() " | Features " (IsObject(check) ? check.Value : "?"), "toggle 01 | currency 0 | clear 1 | rows 0 | cover 0 | Features 0")
                if IsObject(toggle)
                    press(toggle)
                eq("on again: the beam values still follow Structural results", state(), "toggle 11 | currency 1 | clear 1 | rows 1 | cover 0")
            } finally {
                PreferencesWindow.Close()
            }
        } finally {
            options["Enabled"] := saved[1], options["History"] := saved[2], options["StructuralCalc"] := saved[3]
        }
    }

    ; Preferences → Search Sources in sections: the names at one left edge, left-aligned; boxes, check boxes and descriptions at another
    static SearchSourcesPage() {
        eq := (n, a, e) => TestRunner.Equal("SearchSourcesPage." n, a, e)
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        PreferencesWindow.Show("Prefs.Page.FileIndex", -3000, -3000)
        try {
            controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
            use := find(controls, "CheckBox", "Prefs.UseEverything"), filter := find(controls, "Text", "Prefs.EverythingFilter")
            folders := find(controls, "Text", "Prefs.ScopeFolders")
            found := IsObject(use) " " IsObject(filter) " " IsObject(folders)
            eq("controls found", found, "1 1 1")
            if (found != "1 1 1")
                return
            left(ctrl) => IsObject(ctrl) ? (ctrl.GetPos(&x), x " ") : "none "
            names := column := notes := ""
            for key in ["Prefs.EverythingFilter", "Prefs.EverythingPath", "Prefs.ScopeFolders", "Prefs.ScopeDepth", "Prefs.ScopeExclude", "Prefs.MaxEntries", "Prefs.RefreshMinutes"]
                label := find(controls, "Text", key), names .= left(label), column .= left(PreferencesTests._Next(controls, label)), notes .= left(find(controls, "Text", key ".Desc"))
            for key in ["Prefs.Sources.Everything", "Prefs.Sources.Path"]
                names .= left(find(controls, "Text", key))
            for key in ["Prefs.UseEverything", "Prefs.EverythingMatchPath"]
                column .= left(find(controls, "CheckBox", key))
            same := (text) => TextTools.Replace(text, "^(\d+ )\1+$", "same")
            eq("names at one line, boxes and check boxes at another", same(names) " " same(column), "same same")
            eq("the descriptions at the line of the boxes", (same(notes) = "same") " " (Abs(StrSplit(notes, " ")[1] - StrSplit(column, " ")[1]) <= 1), "1 1")
            eq("labels left-aligned", (ControlGetStyle(filter) & 0x2) " " (ControlGetStyle(folders) & 0x2), "0 0")   ; SS_RIGHT
            ; Filter and Exclude (regex): a read-only box with Edit... at its right on the same row, like Folders; Edit... opens the text
            ; wrapped, Enter is OK there and pasted line breaks become spaces
            fileSearch := PreferencesWindow.Working["Features"]["FileSearch"], rows := ""
            for value in [fileSearch["EverythingFilter"], fileSearch["ScopeExclude"]] {
                box := "", button := ""
                for ctrl in controls
                    if (ctrl.Type = "Edit" && ctrl.Value == value)
                        box := ctrl
                if IsObject(box) {
                    box.GetPos(&bx, &by, &bw, &bh)
                    for ctrl in controls
                        if (ctrl.Type = "Button" && ctrl.Text = I18n.T("Prefs.EditList") && (ctrl.GetPos(&cx, &cy), Abs(cy - by) <= 2 && cx > bx + bw))
                            button := ctrl
                }
                rows .= (IsObject(box) && (ControlGetStyle(box) & 0x800) ? 1 : 0) (IsObject(button) ? 1 : 0) " "   ; ES_READONLY: changed with Edit... only
            }
            eq("text boxes with Edit...", rows, "11 11 ")
            widths := ""                                                    ; Depth, Max entries, Refresh: 120 (Decisions 12-16)
            for key in ["Prefs.ScopeDepth", "Prefs.MaxEntries", "Prefs.RefreshMinutes"]
                (box := PreferencesTests._Next(controls, find(controls, "Text", key))) ? (box.GetPos(, , &w), widths .= w " ") : (widths .= "? ")
            eq("number boxes 120 wide", widths, Format("{1} {1} {1} ", Win.Scale(120)))
            find(controls, "Button", "Prefs.RebuildFileIndex").GetPos(&bx, , &bw)
            eq("Rebuild File Index to the right edge", Abs(bx + bw - Win.Scale(PrefsForm.ContentX + PrefsForm.ContentW)) <= 1, 1)   ; its left edge: ShortBoxes120
            seen := {Style: 0}
            SetTimer(EditAndOk, -200)
            SetTimer(GiveUp, -15000)                                        ; still open then: closed, so the test fails instead of hanging the run
            edited := ItemEditor.EditLines(PreferencesWindow.Gui, "Long Text Test", "", "a|b", true)
            SetTimer(GiveUp, 0)
            eq("text editor: wraps, Enter is OK", seen.Style & 0x1080, 0)   ; ES_AUTOHSCROLL | ES_WANTRETURN
            eq("text editor: one line back", IsObject(edited) ? edited.Text : "cancelled", "x y")
        } finally {
            PreferencesWindow.Close()
        }
        Shown() {
            DetectHiddenWindows(false)
            hwnd := WinExist("Long Text Test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist())
            return (hwnd && DllCall("IsWindowVisible", "Ptr", hwnd)) ? hwnd : 0
        }
        EditAndOk() {
            if !(hwnd := Shown())
                return SetTimer(EditAndOk, -100)
            for ctrl in GuiFromHwnd(hwnd)
                if (ctrl.Type = "Edit")
                    seen.Style := ControlGetStyle(ctrl), ctrl.Value := "x`r`ny"
            for ctrl in GuiFromHwnd(hwnd)
                if (ctrl.Type = "Button" && ctrl.Text = "OK")
                    return PostMessage(0xF5, 0, 0, ctrl)                    ; BM_CLICK; then stop: the dialog may close before the next control is read
        }
        GiveUp() {
            if (hwnd := WinExist("Long Text Test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist()))
                GuiFromHwnd(hwnd).Destroy()
        }
    }

    ; Preferences → Usage in sections: Clear Usage Statistics below the table, at its left edge
    static UsagePage() {
        eq := (n, a, e) => TestRunner.Equal("UsagePage." n, a, e)
        PreferencesWindow.Show("Prefs.Page.Usage", -3000, -3000)
        try {
            controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
            list := "", clear := PreferencesTests._Find(controls, "Button", I18n.T("Usage.Clear"))
            for ctrl in controls
                if (ctrl.Type = "ListView")
                    list := ctrl
            eq("controls found", IsObject(list) " " IsObject(clear), "1 1")
            if !(IsObject(list) && IsObject(clear))
                return
            list.GetPos(&lx, &ly, , &lh), clear.GetPos(&cx, &cy)
            eq("button at the table's left edge", cx, lx)
            eq("button below the table", cy >= ly + lh, true)
        } finally {
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Keyboard in sections: the labels at one line, the boxes, check boxes and the descriptions of the boxes at another; the
    ; check boxes that depend on a drop-down grayed out with it
    static KeyboardPage() {
        eq := (n, a, e) => TestRunner.Equal("KeyboardPage." n, a, e)
        keyboard := AppSettings.Keyboard, saved := [keyboard["CapsLock"], keyboard["SwitchToEnglishInput"]]
        keyboard["CapsLock"] := "", keyboard["SwitchToEnglishInput"] := 0
        PreferencesWindow.Show("Prefs.Page.Keyboard", -3000, -3000)
        try {
            controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
            find := (type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
            left(ctrl) {
                x := "none"
                if IsObject(ctrl)
                    ctrl.GetPos(&x)
                return x " "
            }
            labels := column := "", rows := ["Prefs.CapsLock", "Prefs.EnglishInput", "Prefs.TabKey", "Prefs.HistorySize", "Prefs.SearchHistoryKeyword"]
            for key in ["Prefs.SpaceKey", rows*]
                labels .= left(find("Text", key))
            for key in rows
                column .= left(PreferencesTests._Next(controls, find("Text", key))) left(find("Text", key ".Desc"))
            for key in ["Prefs.CapsLockNotify", "Prefs.CapsLockElevated", "Prefs.RestoreInput", "Prefs.SpaceToRun"]
                column .= left(find("CheckBox", key))
            find("Text", "Prefs.Group.InputMethod").GetPos(&titleX)
            alike(x, count) {
                text := ""
                Loop count
                    text .= x " "
                return text
            }
            eq("the labels at one line", labels, alike(titleX + PrefsForm.Indent, 6))
            eq("boxes, descriptions and check boxes at another", column, alike(StrSplit(column, " ")[1], 14))
            find("Text", "Prefs.SpaceKey").GetPos(, &y), find("CheckBox", "Prefs.SpaceToRun").GetPos(, &checkY), eq("Space key beside its check box", Abs(y - checkY) <= 3, true)
            state := () => find("CheckBox", "Prefs.CapsLockNotify").Enabled find("CheckBox", "Prefs.CapsLockElevated").Enabled find("CheckBox", "Prefs.RestoreInput").Enabled
            pick(key, row) {                                                ; as a user does it: Choose doesn't raise Change
                box := PreferencesTests._Next(controls, find("Text", key)), box.Choose(row)
                SendMessage(0x111, 1 << 16 | (DllCall("GetDlgCtrlID", "Ptr", box.Hwnd) & 0xFFFF), box.Hwnd, DllCall("GetParent", "Ptr", box.Hwnd, "Ptr")), Sleep(50)   ; WM_COMMAND, CBN_SELCHANGE
                return state() " "
            }
            eq("grayed out while they don't apply", state() " " pick("Prefs.CapsLock", 2) pick("Prefs.EnglishInput", 3) pick("Prefs.CapsLock", 1), "000 110 111 001 ")
        } finally {
            PreferencesWindow.Close()
            keyboard["CapsLock"] := saved[1], keyboard["SwitchToEnglishInput"] := saved[2]
        }
    }

    ; Preferences → Appearance on two tabs: the themes with the three buttons for custom ones below; size, position and animation, a setting per row
    static AppearancePage() {
        eq := (n, a, e) => TestRunner.Equal("AppearancePage." n, a, e)
        PreferencesWindow.Show("Prefs.Page.Appearance", -3000, -3000)
        try {
            page := PreferencesWindow.Pages[PreferencesWindow._page], controls := page.Controls
            find := (type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
            tabs := ""
            for spec in [["Text", "Prefs.Section.Theme"], ["Button", "Prefs.EditThemeOnline"], ["Button", "Prefs.ImportTheme"], ["Button", "Prefs.OpenThemes"], ["Text", "Prefs.Width"], ["Text", "Prefs.VisibleRows"]
                       , ["Text", "Prefs.Density"], ["Text", "Prefs.ShowOn"], ["Checkbox", "Prefs.RememberPosition"], ["Button", "Prefs.ResetPosition"], ["Checkbox", "Prefs.Fade"]]
                tabs .= PreferencesWindow.TabOf(page, find(spec[1], spec[2]))
            eq("what is on each tab", tabs, "11112222222")
            for ctrl in controls
                if (ctrl.Type = "ListView")
                    gallery := ctrl
            eq("the themes on the first tab", PreferencesWindow.TabOf(page, gallery), 1)
            ; at least three whole rows of themes, and part of the next one: it shows that the list scrolls
            rect := Buffer(16), DllCall("GetClientRect", "Ptr", gallery.Hwnd, "Ptr", rect), high := NumGet(rect, 12, "Int")
            row := SendMessage(0x1033, 0, 0, gallery) >> 16                 ; LVM_GETITEMSPACING (large icons)
            TestRunner.True("AppearancePage.three rows of themes and part of the next (" high " / " row ")", high > 3 * row && high < 4 * row)
            gallery.GetPos(&gx, &gy, &gw, &gh)
            find("Button", "Prefs.EditThemeOnline").GetPos(&x1, &y1, &w1), find("Button", "Prefs.ImportTheme").GetPos(, &y2, &w2), find("Button", "Prefs.OpenThemes").GetPos(&x3, &y3, &w3)
            eq("the buttons: one row as wide as the list, below it", (Abs(x1 - gx) <= 1) " " (Abs(x3 + w3 - gx - gw) <= 3) " " (y1 = y2 && y2 = y3) " " (w1 = w2 && w2 = w3) " " (y1 > gy + gh), "1 1 1 1 1")

            lefts := "", boxes := "", descriptions := ""
            for key in ["Prefs.Width", "Prefs.VisibleRows", "Prefs.Density", "Prefs.ShowOn"] {
                label := find("Text", key), box := PreferencesTests._Next(controls, label), note := find("Text", key ".Desc")
                label.GetPos(&x), box.GetPos(&bx, &by, , &bh), note.GetPos(&nx, &ny)
                lefts .= x " ", boxes .= bx " ", descriptions .= (nx = bx && ny >= by + bh) " "
            }
            for key in ["Prefs.Appearance.Dragged", "Prefs.Appearance.Fading"]
                find("Text", key).GetPos(&x), lefts .= x " "
            for key in ["Prefs.RememberPosition", "Prefs.Fade"]
                find("Checkbox", key).GetPos(&x), boxes .= x " "
            find("Text", "Prefs.Section.Size").GetPos(&edge), find("Text", "Prefs.Width.Desc").GetPos(&column)
            eq("one left edge", lefts, Format("{1} {1} {1} {1} {1} {1} ", edge))
            eq("the boxes and check boxes in one column", boxes, Format("{1} {1} {1} {1} {1} {1} ", column))
            eq("each description below its box", descriptions, "1 1 1 1 ")
            widths := ""
            for key in ["Prefs.Width", "Prefs.VisibleRows", "Prefs.Density"]
                PreferencesTests._Next(controls, find("Text", key)).GetPos(, , &w), widths .= w " "
            eq("the boxes of Size: one width", widths, Format("{1} {1} {1} ", Win.Scale(190)))
            ; Reset Window Position belongs to "Remember the position": right below it, as wide as the boxes,
            ; clickable only while the position is remembered and isn't the default one
            remember := find("Checkbox", "Prefs.RememberPosition"), reset := find("Button", "Prefs.ResetPosition")
            remember.GetPos(&rx, &ry), reset.GetPos(&bx, &by, &bw)
            eq("reset below the check box, at its line", (bx - rx) " " (by > ry), "0 1")
            eq("reset: as wide as the boxes of Size", bw, Win.Scale(190))
            PreferencesWindow.ShowTab(2)                                    ; what is on a hidden tab reads as disabled
            working := PreferencesWindow.Working["Appearance"]
            saved := [working["RememberPosition"], working["Position"]]
            try {
                for each in [[1, Map("X", 300, "Y", 100), true], [0, Map("X", 300, "Y", 100), false], [1, Map("X", 500, "Y", 200), false]] {
                    working["Position"] := each[2], remember.Value := each[1]
                    PrefsPages._appearance.Update.Call()                    ; what a click on the check box runs
                    eq("reset enabled (remember " each[1] ", " each[2]["X"] ")", reset.Enabled, each[3])
                }
                eq("default position", PrefsPages.DefaultPosition(Map("X", 500, "Y", 200)) " " PrefsPages.DefaultPosition(Map("X", 500, "Y", 201)), "1 0")
            } finally {
                working["RememberPosition"] := saved[1], working["Position"] := saved[2]
            }
        } finally {
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Features on three tabs: a row for each feature with its description right of it; the bookmarks / history / windows / menu
    ; rows; the terminal and system commands. Each feature's options gray out with it
    static FeaturesPage() {
        eq := (n, a, e) => TestRunner.Equal("FeaturesPage." n, a, e)
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        PreferencesWindow.Show("Prefs.Page.Features", -3000, -3000)
        try {
            page := PreferencesWindow.Pages[PreferencesWindow._page], controls := page.Controls, ui := PrefsPages._features, wrong := ""
            next := (key) => PreferencesTests._Next(controls, find(controls, "Text", key))
            eq("features", ui.Checks.Count, 19)
            for feature, check in ui.Checks {                               ; each on the first tab, its description on the same row, right of it
                desc := find(controls, "Text", "Prefs.Feature." feature ".Desc")
                if !IsObject(desc) {
                    wrong .= feature " (no description) "
                    continue
                }
                check.GetPos(&x, &y, &w, &h), desc.GetPos(&dx, &dy, , &dh)
                if (PreferencesWindow.TabOf(page, check) != 1 || PreferencesWindow.TabOf(page, desc) != 1 || dx < x + w || Abs(y + h / 2 - dy - dh / 2) > 3)
                    wrong .= feature " "
            }
            eq("descriptions on their rows", wrong, "")
            on := ""
            for key in ["Prefs.BookmarksKeyword", "Prefs.HistoryKeyword", "Prefs.BrowserFolders", "Prefs.WindowsKeyword", "Prefs.MenuKeyword", "Prefs.TerminalPrefix", "Prefs.TerminalShell", "Prefs.SysHidden"]
                on .= PreferencesWindow.TabOf(page, find(controls, "Text", key))
            for key in ["Prefs.ConfirmActions", "Prefs.SettingsPages"]
                on .= PreferencesWindow.TabOf(page, find(controls, "CheckBox", key))
            eq("what is on the other tabs", on, "22222333" "33")
            features := PreferencesWindow.Working["Features"]
            eq("keywords", next("Prefs.BookmarksKeyword").Value " " next("Prefs.HistoryKeyword").Value " " next("Prefs.WindowsKeyword").Value " " next("Prefs.MenuKeyword").Value
                , features["Bookmarks"]["Keyword"] " " features["BrowserHistory"]["Keyword"] " " features["Windows"]["Keyword"] " " features["Menu"]["Keyword"])
            confirm := find(controls, "CheckBox", "Prefs.ConfirmActions"), settingsPages := find(controls, "CheckBox", "Prefs.SettingsPages")
            shell := next("Prefs.TerminalShell"), others := next("Prefs.BrowserFolders"), history := next("Prefs.HistoryKeyword"), menuBox := next("Prefs.MenuKeyword")
            showBookmarks := "", showWindows := ""
            for ctrl in controls
                if (ctrl.Type = "CheckBox" && ctrl.Text = I18n.T("Prefs.ShowInNormal")) {
                    if (showBookmarks = "")
                        showBookmarks := ctrl
                    else
                        showWindows := ctrl
                }
            next("Prefs.BookmarksKeyword").GetPos(&boxX), column := names := ""
            for check in [showBookmarks, showWindows, confirm, settingsPages, find(controls, "CheckBox", "Prefs.HideNotice")]
                check.GetPos(&x), column .= x - boxX " "
            find(controls, "Text", "Prefs.BookmarksKeyword").GetPos(&nameX)
            for key in ["Prefs.System.Confirm", "Prefs.System.Also", "Sys.HideWindow", "Prefs.SysHidden"]
                find(controls, "Text", key).GetPos(&x), names .= x - nameX " "
            eq("check boxes at the line of the boxes, their names at that of the names", column "| " names, "0 0 0 0 0 | 0 0 0 0 ")
            ; Shell: "..." picks the program, at the right edge like Edit... of Hidden commands (as File manager on the General page),
            ; and the box isn't shown with its text highlighted
            browse := "", editRight := ""
            shell.GetPos(&sx, &sy, &sw), PreferencesTests._Next(controls, next("Prefs.SysHidden")).GetPos(&x, , &w), editRight := x + w
            for ctrl in controls
                if (ctrl.Type = "Button" && ctrl.Text = I18n.T("Prefs.Browse") && (ctrl.GetPos(, &y), Abs(y - sy) <= 2))
                    browse := ctrl
            eq("shell: a browse button", IsObject(browse), true)
            if IsObject(browse) {
                browse.GetPos(&bx2, , &bw)
                eq("shell: browse at the right edge, the box up to it", (Abs(bx2 + bw - editRight) <= 1) " " (Abs(bx2 - (sx + sw) - Win.Scale(4)) <= 1), "1 1")
            }
            selection := SendMessage(0x140, 0, 0, shell)                     ; CB_GETEDITSEL: start | end << 16
            eq("shell: text not selected", (selection & 0xFFFF) = (selection >> 16), true)
            eq("shell text: quoted with a space", PrefsPages.ShellText("C:\Program Files\Git\git-bash.exe") "|" PrefsPages.ShellText("D:\Tools\pwsh.exe")
                , '"C:\Program Files\Git\git-bash.exe"|D:\Tools\pwsh.exe')
            eq("shell text: read back", TerminalProvider.Parse(PrefsPages.ShellText("C:\Program Files\Git\git-bash.exe")).Program, '"C:\Program Files\Git\git-bash.exe"')
            ; each feature's options gray out while it is off (Decisions 12-01); Other browsers while both bookmarks and history are off.
            ; A control on a tab not shown is always disabled: read each tab while it is shown
            state := () => (PreferencesWindow.ShowTab(3), first := confirm.Enabled settingsPages.Enabled " " shell.Enabled, PreferencesWindow.ShowTab(2)
                , first " " showBookmarks.Enabled " " showWindows.Enabled " " history.Enabled " " others.Enabled " " menuBox.Enabled)
            saved := Map()
            for feature in ["System", "Terminal", "Bookmarks", "Windows", "BrowserHistory"]
                saved[feature] := ui.Checks[feature].Value
            try {
                for row in [[[1, 1, 1, 1, 1], "11 1 1 1 1 1 1"], [[0, 1, 1, 1, 1], "00 1 1 1 1 1 1"], [[1, 0, 1, 1, 1], "11 0 1 1 1 1 1"]
                          , [[1, 1, 0, 1, 1], "11 1 0 1 1 1 1"], [[1, 1, 0, 1, 0], "11 1 0 1 0 0 1"], [[1, 1, 1, 0, 0], "11 1 1 0 0 1 1"]] {
                    for i, feature in ["System", "Terminal", "Bookmarks", "Windows", "BrowserHistory"]
                        ui.Checks[feature].Value := row[1][i]
                    ui.Update.Call()
                    eq("grayed (System Terminal Bookmarks Windows History " TextTools.JoinList(row[1], " ") ")", state(), row[2])
                }
            } finally {
                for feature, value in saved
                    ui.Checks[feature].Value := value
                ui.Update.Call()
            }
        } finally {
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Applications in sections: the names at one line, left-aligned, the check boxes at that of the boxes, no Options group label
    static ApplicationsPage() {
        eq := (n, a, e) => TestRunner.Equal("ApplicationsPage." n, a, e)
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        PreferencesWindow.Show("Prefs.Page.Applications", -3000, -3000)
        try {
            controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
            title := find(controls, "Text", "Prefs.Section.AppIndex")
            lefts := ""
            for spec in [["Text", "Prefs.AppFolders"], ["Text", "Prefs.AppDepth"], ["Text", "Prefs.AppHidden"], ["Text", "Prefs.Apps.Store"], ["Text", "Prefs.Apps.Pinyin"], ["CheckBox", "Prefs.StoreApps"], ["CheckBox", "Prefs.MatchPinyin"], ["Text", "Prefs.AppFolders.Desc"], ["Text", "Prefs.AppDepth.Desc"]] {
                ctrl := find(controls, spec[1], spec[2]), x := "none"
                if IsObject(ctrl)
                    ctrl.GetPos(&x)
                lefts .= (lefts = "" ? "" : " ") x
            }
            title.GetPos(&tx)
            edge := tx + PrefsForm.Indent
            eq("names at one line, check boxes and descriptions at that of the boxes", lefts, Format("{1} {1} {1} {1} {1} {2} {2} {2} {2}", edge, edge + PrefsForm.LabelW))
            eq("labels left-aligned", ControlGetStyle(find(controls, "Text", "Prefs.AppDepth")) & 0x2, 0)   ; SS_RIGHT
            eq("no Options group label", IsObject(PreferencesTests._Find(controls, "Text", "Options")), false)
            ; File types and Exclude (regex): read-only boxes with Edit... on the same row, like Folders and Hidden apps
            apps := PreferencesWindow.Working["Features"]["Applications"], rows := ""
            for value in [TextTools.JoinList(apps["FileTypes"]), apps["Exclude"]] {
                box := "", button := ""
                for ctrl in controls
                    if (ctrl.Type = "Edit" && ctrl.Value == value)
                        box := ctrl
                if IsObject(box) {
                    box.GetPos(&bx, &by, &bw)
                    for ctrl in controls
                        if (ctrl.Type = "Button" && ctrl.Text = I18n.T("Prefs.EditList") && (ctrl.GetPos(&cx, &cy), Abs(cy - by) <= 2 && cx > bx + bw))
                            button := ctrl
                }
                rows .= (IsObject(box) && (ControlGetStyle(box) & 0x800) ? 1 : 0) (IsObject(button) ? 1 : 0) " "   ; ES_READONLY
            }
            eq("read-only boxes with Edit...", rows, "11 11 ")
        } finally {
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Search Window on two tabs: what is on each, and the rows that depend on a check box grayed out with it, their labels too
    static SearchWindowPage() {
        eq := (n, a, e) => TestRunner.Equal("SearchWindowPage." n, a, e)
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        window := AppSettings.Window, saved := Map()
        for name in ["KeepLastQuery", "ShowFrequent", "ShowRecent", "RecentCount"]
            saved[name] := window[name]
        try {
            window["KeepLastQuery"] := 0, window["ShowFrequent"] := 1, window["ShowRecent"] := 0, window["RecentCount"] := 0
            PreferencesWindow.Show("Prefs.Page.Window", -3000, -3000)
            try {
                page := PreferencesWindow.Pages[PreferencesWindow._page], controls := page.Controls, on := ""
                for key in ["Prefs.HideOnDeactivate", "Prefs.KeepLastQuery", "Prefs.SingleClick", "Prefs.SwitchToRunning", "Prefs.MenuIcon", "Prefs.StatusBar", "Prefs.ShowTips", "Prefs.ShowPinned", "Prefs.ShowFrequent", "Prefs.ShowRecent"]
                    on .= PreferencesWindow.TabOf(page, find(controls, "CheckBox", key))
                eq("what is on each tab", on, "1111112222")
                left(ctrl) => (ctrl.GetPos(&x), x " ")
                labels := column := ""
                for key in ["Hiding", "LastSearch", "Mouse", "EnterKey", "Menu", "Bar", "Usage", "Pinned", "Frequent", "Recent"]
                    label := find(controls, "Text", "Prefs.Window." key), labels .= left(label), column .= left(PreferencesTests._Next(controls, label))
                for key in ["Prefs.KeepLastQueryMinutes", "Prefs.Placeholder", "Prefs.FrequentCount", "Prefs.RecentCount"]
                    label := find(controls, "Text", key), labels .= left(label), column .= left(PreferencesTests._Next(controls, label))
                eq("the names at one line", TextTools.Replace(labels, "^(\d+ )\1{13}$", "same"), "same")
                eq("boxes and check boxes at another", TextTools.Replace(column, "^(\d+ )\1{13}$", "same"), "same")
                state(key) => (label := find(controls, "Text", key), label.Enabled PreferencesTests._Next(controls, label).Enabled)
                eq("minutes grayed with the check box", state("Prefs.KeepLastQueryMinutes"), "00")
                PreferencesWindow.ShowTab(2)
                eq("numbers grayed with their check boxes", state("Prefs.FrequentCount") " " state("Prefs.RecentCount"), "11 00")
                SendMessage(0xF5, 0, 0, find(controls, "CheckBox", "Prefs.ShowRecent"))   ; BM_CLICK
                TestUtil.WaitFor(() => state("Prefs.RecentCount") = "11", 2000)
                eq("ticked with no number: the default", state("Prefs.RecentCount") " " PreferencesTests._Next(controls, find(controls, "Text", "Prefs.RecentCount")).Value
                    , "11 " AppSettings.Defaults()["Window"]["RecentCount"])
            } finally {
                PreferencesWindow.Close()
            }
        } finally {
            for name, value in saved
                window[name] := value
        }
    }

    ; Preferences → File Search on two tabs, one setting per row: all boxes at one left edge in two widths (text / numbers), each description
    ; below its box; the rows that only matter with files in normal results one step in and grayed out with it, their labels too
    static GeneralPage() {
        eq := (n, a, e) => TestRunner.Equal("GeneralPage." n, a, e)
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        general := AppSettings.General, saved := Map(), hadSingleTap := general.Has("SingleTap")
        for name in ["DoubleTap", "SingleTap", "FileManager"]
            saved[name] := general.Get(name, "")
        try {
            general["DoubleTap"] := "", general["SingleTap"] := "", general["FileManager"] := "explorer.exe"
            PreferencesWindow.Show("Prefs.Page.General", -3000, -3000)
            try {
                page := PreferencesWindow.Pages[PreferencesWindow._page], controls := page.Controls, on := ""
                for key in ["Prefs.HotkeySides", "Prefs.DoubleTapNotInGames", "Prefs.LaunchAtLogin", "Prefs.CheckUpdates", "Prefs.ShowTrayIcon", "Prefs.SwitchToOpenFolder", "Prefs.FolderNewTab", "Prefs.SendToMenu", "Prefs.StartMenu"]
                    on .= PreferencesWindow.TabOf(page, find(controls, "CheckBox", key))
                for key in ["Prefs.Hotkey", "Prefs.SecondaryHotkey", "Prefs.DoubleTap", "Prefs.Language", "Prefs.FileManager", "Prefs.Browser", "Prefs.TextEditor"]
                    on .= PreferencesWindow.TabOf(page, find(controls, "Text", key))
                eq("what is on each tab", on, "111112211" "1112222")
                left(ctrl) => (ctrl.GetPos(&x), x " ")
                labels := column := ""
                for key in ["Prefs.Hotkey", "Prefs.SecondaryHotkey", "Prefs.General.Sides", "Prefs.DoubleTap", "Prefs.General.Startup", "Prefs.General.Updates", "Prefs.General.Tray", "Prefs.General.Menus", "Prefs.FileManager", "Prefs.Browser", "Prefs.TextEditor"]
                    label := find(controls, "Text", key), labels .= left(label), column .= left(PreferencesTests._Next(controls, label))
                for key in ["Prefs.DoubleTapNotInGames", "Prefs.StartMenu", "Prefs.SwitchToOpenFolder", "Prefs.FolderNewTab"]
                    column .= left(find(controls, "CheckBox", key))
                eq("the names at one line", TextTools.Replace(labels, "^(\d+ )\1{10}$", "same"), "same")
                eq("boxes and check boxes at another", TextTools.Replace(column, "^(\d+ )\1{14}$", "same"), "same")
                games := find(controls, "CheckBox", "Prefs.DoubleTapNotInGames")
                box := ""
                for ctrl in controls
                    if (!box && ctrl.Type = "DDL")
                        box := ctrl
                eq("double-tap off: games grayed", games.Enabled, 0)
                box.Choose(2), SendMessage(0x111, 0x10000 | (DllCall("GetDlgCtrlID", "Ptr", box.Hwnd) & 0xFFFF), box.Hwnd, DllCall("GetParent", "Ptr", box.Hwnd, "Ptr"))   ; CBN_SELCHANGE
                TestUtil.WaitFor(() => games.Enabled, 2000)
                eq("double-tap on: games", games.Enabled, 1)
                PreferencesWindow.ShowTab(2)
                manager := PreferencesTests._Next(controls, find(controls, "Text", "Prefs.FileManager")), browse := PreferencesTests._Next(controls, manager)
                switchToOpen := find(controls, "CheckBox", "Prefs.SwitchToOpenFolder")
                eq("File Explorer: switching to an open folder", switchToOpen.Enabled, 1)
                manager.Value := "C:\Apps\TotalCMD64\TOTALCMD64.exe /O", PrefsForm.Changed(manager)   ; as Browse does
                TestUtil.WaitFor(() => !switchToOpen.Enabled, 2000)
                eq("another file manager: grayed", switchToOpen.Enabled, 0)
                ControlSetText("explorer.exe", manager)                     ; as typed
                TestUtil.WaitFor(() => switchToOpen.Enabled, 2000)
                eq("File Explorer again", switchToOpen.Enabled, 1)
                manager.GetPos(&x, , &w), browse.GetPos(&browseX, , &browseW)
                eq("file manager: the box, then its button to the right edge", manager.Value " " browse.Type " " (browseX - x - w) " " (Abs(browseX + browseW - Win.Scale(PrefsForm.ContentX + PrefsForm.ContentW - 16)) <= 1), "explorer.exe Button " Win.Scale(4) " 1")
            } finally {
                PreferencesWindow.Close()
            }
            ; ↑ ↓ in the page list, to and from pages with tabs: the row drawn as selected is the page shown, and no other
            PreferencesWindow.Show("Prefs.Page.FileIndex")
            try {
                list := PreferencesWindow.PageList.Hwnd, wrong := ""
                for key in [0x26, 0x26, 0x26, 0x26, 0x28, 0x28, 0x28, 0x28, 0x28, 0x26] {
                    SendMessage(0x100, key, 0x01000001, list), SendMessage(0x101, key, 0xC1000001, list), row := PreferencesWindow._page   ; WM_KEYDOWN, WM_KEYUP
                    if !TestUtil.WaitFor(() => PreferencesTests._DrawnRows(list) = row " ", 1000)
                        wrong .= "page " row ": row " PreferencesTests._DrawnRows(list) "; "
                }
                eq("keys in the page list: the row highlighted", wrong " at " PreferencesWindow.PageKeys[PreferencesWindow._page], " at Prefs.Page.FileIndex")
            } finally {
                PreferencesWindow.Close()
            }
            ; a search builds every page: those not shown don't cover this one with the empty window of their tabs
            PreferencesWindow.Show("Prefs.Page.General", -3000, -3000)
            try {
                shown := () => PreferencesTests._TabSurfaces()
                eq("tab windows shown: opened", shown(), "General ")
                PreferencesWindow._searchBox.Value := "keep", PreferencesWindow._Search()
                eq("... every page built by a search", shown(), "General ")
                PreferencesWindow.SelectPage(PreferencesWindow._PageIndex("Prefs.Page.FileSearch")), eq("... another page with tabs", shown(), "FileSearch ")
                PreferencesWindow.SelectPage(PreferencesWindow._PageIndex("Prefs.Page.Usage")), eq("... a page without", shown(), "")
            } finally {
                PreferencesWindow.Close()
            }
            general["SingleTap"] := "Win"
            PreferencesWindow.Show("Prefs.Page.General", -3000, -3000)
            try
                eq("a tap of the Win key (ALTRun.json) uses it too", find(PreferencesWindow.Pages[PreferencesWindow._page].Controls, "CheckBox", "Prefs.DoubleTapNotInGames").Enabled, 1)
            finally
                PreferencesWindow.Close()
        } finally {
            for name, value in saved
                general[name] := value
            if !hadSingleTap
                general.Delete("SingleTap")
        }
    }

    static FileSearchPage() {
        eq := (n, a, e) => TestRunner.Equal("FileSearchPage." n, a, e)
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        options := AppSettings.Feature("FileSearch"), saved := options["InDefaultResults"]
        try {
            for value in [1, 0] {
                options["InDefaultResults"] := value
                PreferencesWindow.Show("Prefs.Page.FileSearch", -3000, -3000)
                try {
                    controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
                    lefts := ""
                    for spec in [["Text", "Prefs.File.Space"], ["Text", "Prefs.File.Quote"], ["Text", "Prefs.File.Sources"], ["Text", "Prefs.FileMaxResults"], ["Text", "Prefs.File.InNormal"], ["Text", "Prefs.FileDefaultMatch"], ["Text", "Prefs.FileMinLength"]
                               , ["Text", "Prefs.File.TypeToSearch"], ["CheckBox", "Prefs.SpacePrefix"], ["CheckBox", "Prefs.QuotePrefix"], ["CheckBox", "Prefs.RecentWindows"], ["CheckBox", "Prefs.RecentFileManager"], ["CheckBox", "Prefs.FileInDefault"], ["CheckBox", "Prefs.Toggle.TypeToSearch"]] {
                        ctrl := find(controls, spec[1], spec[2]), x := "none"
                        if IsObject(ctrl)
                            ctrl.GetPos(&x)
                        lefts .= (lefts = "" ? "" : " ") x
                    }
                    p0 := Win.Scale(PrefsForm.ContentX + 16), column := Win.Scale(PrefsForm.ContentX + 16 + PrefsForm.LabelW)
                    if (value = 1) {
                        eq("the names at one line, the check boxes at that of the boxes", lefts, Format("{1} {1} {1} {1} {1} {1} {1} {1} {2} {2} {2} {2} {2} {2}", p0, column))
                        rows := "", texts := Map(), numbers := Map()
                        for key in ["Prefs.FileKeywords", "Prefs.FolderKeywords", "Prefs.RecentKeywords", "Prefs.FileDefaultMatch", "Prefs.FileMaxResults", "Prefs.FileMinLength", "Prefs.FileDefaultLimit"] {
                            box := PreferencesTests._Next(controls, find(controls, "Text", key)), note := find(controls, "Text", key ".Desc")
                            box.GetPos(&x, &y, &w, &h), note.GetPos(&noteX, &noteY)
                            rows .= (x = Win.Scale(PrefsForm.ContentX + 16 + PrefsForm.LabelW) && Abs(noteX - x) <= 1 && noteY >= y + h ? 1 : key " ")
                            (A_Index <= 4 ? texts : numbers)[w] := true
                        }
                        eq("each box in the column, its description below it", rows, "1111111")
                        eq("two box widths", texts.Count " " numbers.Count " " numbers.Has(Win.Scale(60)), "1 1 1")
                        summary := PreferencesTests._Next(controls, find(controls, "Text", "Prefs.TypeFilters")), editButton := PreferencesTests._Next(controls, summary)
                        if (IsObject(summary) && IsObject(editButton)) {
                            summary.GetPos(&sx, , &sw), editButton.GetPos(&ex, , &ew)
                            eq("file types: Edit...", editButton.Text " " ew, I18n.T("Prefs.EditList") " " Win.Scale(PrefsForm.WidthS))
                            eq("file types: right edge", ex + ew, Win.Scale(PrefsForm.ContentX + PrefsForm.ContentW - 16))
                            eq("file types: box to the button", ex - (sx + sw), Win.Scale(8))
                        } else
                            eq("file types row found", IsObject(summary) " " IsObject(editButton), "1 1")
                    }
                    page := PreferencesWindow.Pages[PreferencesWindow._page], on := ""
                    for spec in [["CheckBox", "Prefs.Toggle.FileSearch"], ["CheckBox", "Prefs.SpacePrefix"], ["Text", "Prefs.TypeFilters"], ["CheckBox", "Prefs.RecentWindows"], ["Text", "Prefs.FileMaxResults"], ["CheckBox", "Prefs.Toggle.TypeToSearch"]]
                        on .= PreferencesWindow.TabOf(page, find(controls, spec[1], spec[2]))
                    eq("the switch above the tabs, then what is on each", on, "011122")
                    first := page.Tab.Value, App.OpenPreferences("Prefs.Page.FileSearch", PrefsSearchPages.ResultsTab)   ; as the menu of Type to Search's panel does
                    eq("opens at the first tab, then at the one asked for", first "|" page.Tab.Value "|" find(controls, "CheckBox", "Prefs.Toggle.TypeToSearch").Visible, "1|2|1")
                    enabled := ""                                           ; (AutoHotkey disables what is on a tab not shown)
                    for key in ["Prefs.FileDefaultMatch", "Prefs.FileMinLength", "Prefs.FileDefaultLimit", "Prefs.FileMaxResults"]
                        label := find(controls, "Text", key), enabled .= label.Enabled PreferencesTests._Next(controls, label).Enabled " "
                    eq("grayed with the check box (" value ")", enabled, value ? "11 11 11 11 " : "00 00 00 11 ")
                } finally {
                    PreferencesWindow.Close()
                }
            }
        } finally {
            options["InDefaultResults"] := saved
        }
    }

    ; Preferences → Snippets on three tabs: the list with its description (a link), searching and pasting, then auto-expansion with Keyword
    ; prefix and the table Don't expand in grayed out with it
    static SnippetsPage() {
        eq := (n, a, e) => TestRunner.Equal("SnippetsPage." n, a, e)
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        PreferencesWindow.Show("Prefs.Page.Snippets", -3000, -3000)
        try {
            controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
            lefts := ""
            for spec in [["Text", "Prefs.SnippetHotkey"], ["Text", "Prefs.PasteMode"], ["Text", "Prefs.SnippetExpansion"], ["Text", "Prefs.ExpandPrefix"], ["Text", "Prefs.Section.SnippetNever"]
                       , ["CheckBox", "Prefs.SnippetSearchText"], ["CheckBox", "Prefs.SnippetAutoExpand"]] {
                ctrl := find(controls, spec[1], spec[2]), x := "none"
                if IsObject(ctrl)
                    ctrl.GetPos(&x)
                lefts .= (lefts = "" ? "" : " ") x
            }
            PreferencesTests._Next(controls, find(controls, "Text", "Prefs.SnippetHotkey")).GetPos(&boxX)
            eq("the titles at one line, the check boxes at that of the boxes", lefts, Format("{1} {1} {1} {1} {1} {2} {2}", StrSplit(lefts, " ")[1], boxX))
            page := PreferencesWindow.Pages[PreferencesWindow._page], link := "", list := "", on := ""
            for ctrl in controls {
                if (ctrl.Type = "Link")
                    link := ctrl
                else if (ctrl.Type = "ListView" && !IsObject(list))
                    list := ctrl
            }
            link.GetPos(, &linkY, , &linkH), list.GetPos(, &listY, , &listH), page.Tab.GetPos(, &tabY, , &tabH)
            eq("the description above the list, the list most of the tab", (linkY + linkH <= listY) " " (listH > tabH * 0.7), "1 1")
            eq("the description's placeholders are not filled in, its link is", RegExReplace(link.Text, "s).*(\{date\}).*(\{cursor\}).*(https://[^`"]+).*", "$1 $2 $3"), "{date} {cursor} " HelpProvider.WikiPage("Snippets"))
            for ctrl in [list, find(controls, "Text", "Prefs.SnippetHotkey"), find(controls, "CheckBox", "Prefs.SnippetSearchText"), find(controls, "Text", "Prefs.PasteDelay"), find(controls, "CheckBox", "Prefs.SnippetAutoExpand"), PrefsListPages._snippetsPage.Table.List]
                on .= PreferencesWindow.TabOf(page, ctrl)
            eq("what is on each tab", on, "122233")
            rows := ""                                                      ; each description under its box
            for key in ["Prefs.SnippetHotkey", "Prefs.SnippetKeyword", "Prefs.PasteMode", "Prefs.PasteDelay", "Prefs.ExpandPrefix"]
                PreferencesTests._Next(controls, find(controls, "Text", key)).GetPos(&x, &y, , &h), find(controls, "Text", key ".Desc").GetPos(&noteX, &noteY), rows .= Abs(noteX - x) <= 1 && noteY >= y + h
            eq("each description below its box", rows, "11111")
            ui := PrefsListPages._snippetsPage, saved := ui.Expand.Value
            prefix := PreferencesTests._Next(controls, find(controls, "Text", "Prefs.ExpandPrefix"))
            keyword := PreferencesTests._Next(controls, find(controls, "Text", "Prefs.SnippetKeyword"))
            try {
                for value in [1, 0] {
                    PreferencesWindow.ShowTab(3), ui.Expand.Value := value, ui.Update.Call(), enabled := prefix.Enabled ui.Table.List.Enabled   ; (AutoHotkey disables what is on a tab not shown)
                    PreferencesWindow.ShowTab(2), enabled .= " " keyword.Enabled, PreferencesWindow.ShowTab(3)
                    eq("grayed with auto-expansion (" value ")", enabled " " prefix.Enabled, value value " 1 " value)
                }
            } finally {
                ui.Expand.Value := saved, ui.Update.Call()
            }
            eq("no group labels", IsObject(PreferencesTests._Find(controls, "Text", "Auto-expansion")), false)
            table := ui.Table, list := table.List, base := "Features.Snippets.ExpandExclude", defaults := TextTools.JoinList(AppSettings.DefaultExpandExclude)
            saved := () => TextTools.JoinList(PreferencesWindow.BoundValue(base)) " | " TextTools.JoinList(PreferencesWindow.BoundValue(base "Off"))
            press := (row) => (list.Modify(0, "-Select"), list.Modify(row, "Select Focus"), SendMessage(0x100, 0x20, 0, list), Sleep(50))
            eq("Don't expand in: a row for each of the default programs, as saved", table.Fixed " " saved(), AppSettings.DefaultExpandExclude.Length " " defaults " | ")
            table.Add("ahk_exe game.exe"), press(9), eq("the user's own, turned off", saved(), defaults " | ahk_exe game.exe")
            press(1), eq("Remote Desktop cleared", saved(), SubStr(defaults, StrLen("ahk_exe mstsc.exe, ") + 1) " | ahk_exe game.exe")
        } finally {
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Folder Sync in sections: a title above the list; the names at one line, boxes and check boxes at another; Search keyword
    ; grayed out while the tasks don't show in the search results
    static SyncPage() {
        eq := (n, a, e) => TestRunner.Equal("SyncPage." n, a, e)
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        PreferencesWindow.Show("Prefs.Page.Sync", -3000, -3000)
        try {
            controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
            lefts := ""
            for spec in [["Text", "Sync.Prefs.InSearch"], ["Text", "Sync.Prefs.Keyword"], ["Text", "Sync.Prefs.Preview"], ["Text", "Sync.Prefs.KeepLogDays"]
                       , ["Text", "Sync.Prefs.LogFolder"], ["CheckBox", "Sync.Prefs.Enabled"], ["CheckBox", "Sync.Prefs.AutoPreview"], ["Button", "Sync.Prefs.OpenLogFolder"]] {
                ctrl := find(controls, spec[1], spec[2]), x := "none"
                if IsObject(ctrl)
                    ctrl.GetPos(&x)
                lefts .= (lefts = "" ? "" : " ") x
            }
            PreferencesTests._Next(controls, find(controls, "Text", "Sync.Prefs.Keyword")).GetPos(&boxX)
            eq("names at one line, check boxes and the button at that of the boxes", lefts, Format("{1} {1} {1} {1} {1} {2} {2} {2}", StrSplit(lefts, " ")[1], boxX))
            title := find(controls, "Text", "Prefs.Section.SyncTasks"), list := ""
            for ctrl in controls
                if (ctrl.Type = "ListView")
                    list := ctrl
            title.GetPos(, &ty), list.GetPos(, &ly)
            eq("title above the list", ty < ly, true)
            ui := PrefsToolPages._syncPage, saved := ui.InSearch.Value
            days := PreferencesTests._Next(controls, find(controls, "Text", "Sync.Prefs.KeepLogDays"))
            try {
                for value in [1, 0] {
                    ui.InSearch.Value := value, ui.Update.Call()
                    eq("keyword grayed with the check box (" value ")", ui.Keyword.Enabled " " days.Enabled, value " 1")
                }
            } finally {
                ui.InSearch.Value := saved, ui.Update.Call()
            }
        } finally {
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Advanced in sections: the names Data folder and Debug log at the left edge under the section titles, left-aligned; the check box at the line of the buttons
    static AdvancedPageSections() {
        eq := (n, a, e) => TestRunner.Equal("AdvancedPageSections." n, a, e)
        find := (controls, type, key) => PreferencesTests._Find(controls, type, I18n.T(key))
        PreferencesWindow.Show("Prefs.Page.Advanced", -3000, -3000)
        try {
            controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
            title := find(controls, "Text", "Prefs.Section.Data"), label := find(controls, "Text", "Prefs.Group.DataFolder"), logBox := find(controls, "CheckBox", "Prefs.SaveLog"), logName := find(controls, "Text", "Prefs.SaveLog.Name")
            found := IsObject(title) IsObject(label) IsObject(logBox) IsObject(logName)
            eq("controls found", found, "1111")
            if (found != "1111")
                return
            title.GetPos(&tx), label.GetPos(&lx), logName.GetPos(&nx), logBox.GetPos(&cx), find(controls, "Button", "Prefs.OpenLog").GetPos(&bx)
            eq("names at one left edge, the check box at the line of the buttons", lx " " nx " " cx, Format("{1} {1} {2}", tx + PrefsForm.Indent, bx))
            eq("labels left-aligned", ControlGetStyle(label) & 0x2, 0)       ; SS_RIGHT
        } finally {
            PreferencesWindow.Close()
        }
    }

    ; Export to CSV: UTF-8 with a BOM (Excel), replacing an older file whole (written to a temporary file first, nothing left behind)
    static ExportCsv() {
        eq := (n, a, e) => TestRunner.Equal("ExportCsv." n, a, e)
        target := A_Temp "\ALTRunExportTest.csv"
        try FileDelete(target)
        FileAppend("an older export, longer than the new one`r`n" Format("{:200}", ""), target, "UTF-8")
        rows := [["Name", "Keyword"], ["测试 report", "a,b"]]
        try {
            PrefsListPages.WriteCsv(target, rows)
            raw := FileRead(target, "RAW")
            eq("BOM", NumGet(raw, 0, "UChar") "," NumGet(raw, 1, "UChar") "," NumGet(raw, 2, "UChar"), "239,187,191")
            eq("content replaced", FileRead(target, "UTF-8"), DelimitedText.ToCsv(rows))
            left := 0
            Loop Files, target ".*.tmp"
                left++
            eq("no temporary file left", left, 0)
        } finally {
            try FileDelete(target)
        }
    }

    ; The first control of a page with this type and text ("" if none)
    ; The short boxes of these pages are 120 wide (maintainer 12-16); Rebuild Index on Applications as on Search Sources, to the right
    ; edge; Open Log Folder lined up with the Keep logs box; the two script buttons 120 from the left, not the whole row
    ; Window Info (the system command): a window's details in its boxes, Copy All's text, the control under the mouse, ALTRun's own
    ; windows not shown, and the boxes following a drag (the finder's onMove)
    static WindowInfoWindow() {
        eq := (n, a, e) => TestRunner.Equal("WindowInfo." n, a, e)
        g := Gui(, "WindowInfo Test")
        button := g.AddButton("x20 y20 w120 h40", "A button")
        info := ""
        try {
            g.Show("x40 y40 w300 h150 NA")
            CoordMode("Mouse", "Screen")
            DllCall("GetWindowRect", "Ptr", button.Hwnd, "Ptr", rect := Buffer(16))
            MouseMove((NumGet(rect, 0, "Int") + NumGet(rect, 8, "Int")) // 2, (NumGet(rect, 4, "Int") + NumGet(rect, 12, "Int")) // 2, 0)
            eq("the control under the mouse", WindowPicker.ControlAt(g.Hwnd), button.Hwnd)
            info := WindowPicker.Info(g.Hwnd, true)
            eq("its ClassNN in the info", info.Control, "Button1")
            WinGetPos(&x, &y, &w, &h, g.Hwnd)
            eq("process and place", info.Pid "|" info.X "," info.Y "," info.W "," info.H, ProcessExist() "|" x "," y "," w "," h)
            window := WindowInfo.Show(g.Hwnd)
            eq("ALTRun's own window: not shown (empty boxes, Copy All off)", WindowInfo._boxes["Class"].Value "|" WindowInfo._buttons[1].Enabled, "|0")
            WindowInfo.Fill(info)
            values := ""
            for field in WindowInfo.Fields
                values .= WindowInfo._boxes[field].Value "|"
            eq("the boxes", values, "WindowInfo Test|AutoHotkeyGUI|" info.Exe "|" info.Path "|" info.Pid "|" Format("0x{:X}", g.Hwnd) "|"
                . x ", " y "   " w " × " h "|Button1|")
            eq("Copy All and Open Folder on", WindowInfo._buttons[1].Enabled " " WindowInfo._buttons[2].Enabled, "1 " (info.Path != "" ? 1 : 0))
            text := WindowInfo.Text(info)
            eq("Copy All: a line per field, then the lines a window list takes", InStr(text, WindowInfo.Label("Class") ": AutoHotkeyGUI`r`n") > 0
                && SubStr(text, -StrLen("ahk_exe " info.Exe "`r`nahk_class AutoHotkeyGUI")) = "ahk_exe " info.Exe "`r`nahk_class AutoHotkeyGUI", true)
            eq("fields named", WindowInfo.Label("Pid") "|" WindowInfo.Label("Handle"), I18n.T("WindowInfo.Field.Pid") "|" I18n.T("WindowInfo.Field.Handle"))
            finder := ""
            for ctrl in window
                if (ctrl.Type = "Pic" && WindowPicker._targets.Has(ctrl.Hwnd))
                    finder := WindowPicker._targets[ctrl.Hwnd]
            eq("the finder in it, following a drag", IsObject(finder) && IsObject(finder.OnMove), true)
            if IsObject(finder) {
                finder.OnMove.Call({Hwnd: 0x1234, Exe: "Test.exe", Path: "", Pid: 42, Class: "TestClass", Title: "Moved", Controls: 0, SelfDrawn: true, X: 1, Y: 2, W: 3, H: 4, Control: ""})
                eq("a drag over a self-drawn window", WindowInfo._boxes["Title"].Value "|" WindowInfo._boxes["Control"].Value "|" WindowInfo._buttons[2].Enabled
                    , "Moved|" I18n.T("WindowPicker.SelfDrawn") "|0")
            }
            eq("shown again: the same window", WindowInfo.Show() = window, true)
            WindowInfo.Close()
            eq("closed: forgotten", WindowInfo.Gui, "")
            again := WindowInfo.Show(g.Hwnd)                                ; (12-17: "Gui has no window." on every later Show)
            eq("opened again after closing: a new window", IsObject(again) && again != window && DllCall("IsWindow", "Ptr", again.Hwnd), true)
            g2 := WindowInfo.Gui
            g2.Destroy()                                                    ; destroyed some other way: Show and Fill still work
            WindowInfo.Fill(info)
            eq("destroyed without Close: shown again", DllCall("IsWindow", "Ptr", WindowInfo.Show().Hwnd), 1)
        } finally {
            WindowInfo.Close()
            g.Destroy()
        }
        title := ""
        for command in SystemProvider.Commands()
            if (command["Id"] = "WindowInfo")
                title := command["Title"]
        eq("the system command", title, I18n.T("Sys.WindowInfo"))
    }

    ; The crosshair of window lists (WindowPicker): what a window can be listed by, adding a line, and the crosshair in the list editor
    static WindowPickerLines() {
        eq := (n, a, e) => TestRunner.Equal("WindowPicker." n, a, e)
        info := {Exe: "notepad.exe", Class: "Notepad", Title: "  Untitled - Notepad ", SelfDrawn: false}
        text := ""
        for each in WindowPicker.Lines(info)
            text .= each.Kind "=" each.Line "|"
        eq("lines of a window", text, "exe=ahk_exe notepad.exe|class=ahk_class Notepad|title=Untitled - Notepad|")
        eq("lines of a program (process names)", WindowPicker.Lines(info, "exe")[1].Line "|" WindowPicker.Lines(info, "exe").Length, "notepad.exe|1")
        eq("no title: no title line", WindowPicker.Lines({Exe: "a.exe", Class: "C", Title: " "}).Length, 2)
        eq("add to empty", WindowPicker.AddLine("", "ahk_exe a.exe"), "ahk_exe a.exe")
        eq("add on a line of its own", WindowPicker.AddLine("ahk_class X`r`n`r`n", "ahk_exe a.exe"), "ahk_class X`r`nahk_exe a.exe")
        eq("there already (any case): unchanged", WindowPicker.AddLine("AHK_EXE A.EXE`r`nb", "ahk_exe a.exe"), "AHK_EXE A.EXE`r`nb")
        eq("short", WindowPicker.Short("abcdef", 4) "|" WindowPicker.Short("abc", 4), "abc…|abc")
        ; the choice window below the finder (12-17: a menu at the mouse closed at the first click beside it)
        owner := Gui(, "Picker Owner Test")
        anchor := owner.AddText("x20 y20 w32 h32", "")
        chosen := []
        try {
            owner.Show("x60 y60 w300 h120 NA")
            eq("a program list: taken at once, no window", WindowPicker.ChooseLine(info, "exe", (line) => chosen.Push(line), anchor) "|" chosen.Length "|" chosen[1], "|1|notepad.exe")
            chooser := WindowPicker.ChooseLine({Exe: "notepad.exe", Class: "Notepad", Title: "Untitled", SelfDrawn: true}, "wintitle", (line) => chosen.Push(line), anchor)
            state := WindowPicker._chooser, chooserHwnd := chooser.Hwnd
            eq("choice: a row per line, the first selected", state.List.GetCount() "|" state.List.GetNext(0) "|" state.List.GetText(1, 1) "|" state.List.GetText(2, 2)
                , "3|1|ahk_exe notepad.exe|" WindowPicker.KindText("class"))
            eq("choice: the finder's window disabled meanwhile", (WinGetStyle(owner.Hwnd) & 0x08000000) != 0, true)
            DllCall("GetWindowRect", "Ptr", anchor.Hwnd, "Ptr", a := Buffer(16)), DllCall("GetWindowRect", "Ptr", chooser.Hwnd, "Ptr", c := Buffer(16))
            onScreen := Win.FitOnScreen(NumGet(a, 0, "Int"), NumGet(a, 12, "Int") + 6, NumGet(c, 8, "Int") - NumGet(c, 0, "Int"), NumGet(c, 12, "Int") - NumGet(c, 4, "Int")
                , Win.WorkAreaAt(NumGet(a, 0, "Int"), NumGet(a, 12, "Int")))
            eq("choice: below the finder, left edges lined up", NumGet(c, 0, "Int") "," NumGet(c, 4, "Int"), onScreen.X "," onScreen.Y)
            selfDrawn := false
            for ctrl in chooser
                if (ctrl.Type = "Text" && ctrl.Text = I18n.T("WindowPicker.SelfDrawn"))
                    selfDrawn := true
            eq("choice: the self-drawn note", selfDrawn, true)
            state.List.Modify(2, "Select Focus")
            WindowPicker._Choose()
            eq("choice: the row chosen is added, the window closed, the finder's window enabled again", chosen.Length "|" chosen[2] "|" IsObject(WindowPicker._chooser)
                . "|" DllCall("IsWindow", "Ptr", chooserHwnd) "|" ((WinGetStyle(owner.Hwnd) & 0x08000000) != 0), "2|ahk_class Notepad|0|0|0")
            WindowPicker.ChooseLine(info, "wintitle", (line) => chosen.Push(line), anchor)
            WindowPicker.CloseChooser()
            eq("choice: Cancel adds nothing", chosen.Length "|" IsObject(WindowPicker._chooser) "|" ((WinGetStyle(owner.Hwnd) & 0x08000000) != 0), "2|0|0")
        } finally {
            WindowPicker.CloseChooser()
            owner.Destroy()
        }
        eq("kinds named", WindowPicker.KindText("exe") "|" WindowPicker.KindText("class") "|" WindowPicker.KindText("title"), I18n.T("WindowPicker.Kind.exe") "|" I18n.T("WindowPicker.Kind.class") "|" I18n.T("WindowPicker.Kind.title"))
        icon := WindowPicker.FinderIcon(), cursor := WindowPicker.FinderIcon(true)
        eq("the finder's picture and pointer, drawn once", (icon != 0) " " (cursor != 0) " " (icon != cursor) " " (WindowPicker.FinderIcon() = icon), "1 1 1 1")
        g := Gui(, "WindowPicker Test")
        try {
            g.Show("x-3000 y-3000 w200 h100 NA")
            picked := WindowPicker.Info(g.Hwnd)
            eq("info of a window", picked.Class "|" picked.Exe "|" picked.Title "|" picked.Controls "|" picked.SelfDrawn
                , "AutoHotkeyGUI|" ProcessGetName(ProcessExist()) "|WindowPicker Test|0|1")
            g.AddButton(, "A button")
            eq("a window with a control isn't self-drawn", WindowPicker.Info(g.Hwnd).SelfDrawn, false)
            eq("the tooltip names the program and class", InStr(WindowPicker.Describe(picked), "ahk_class AutoHotkeyGUI") > 0 && InStr(WindowPicker.Describe(picked), I18n.T("WindowPicker.SelfDrawn")) > 0, true)
        } finally
            g.Destroy()
        ; The list editor of a window list: the crosshair left on the buttons' row, a window dropped on it adds its line
        seen := {Tip: "", Cross: "", Text: "", Hide: "", Drag: "", Level: ""}
        owner := Gui()
        try {
            SetTimer(PickAndOk, -200)
            SetTimer(GiveUp, -15000)                                        ; still open then: closed, so the test fails instead of hanging the run
            edited := ItemEditor.EditLines(owner, "Picker Lines Test", "", ["KeePass.exe"], false, "exe")
            SetTimer(GiveUp, 0)
        } finally
            owner.Destroy()
        eq("editor: the crosshair left, level with OK", seen.Cross, "1 1")
        eq("editor: what the crosshair does, gone when a drag begins", seen.Tip, I18n.T("WindowPicker.Title") "|0")
        eq("editor: the text beside it", seen.Text, I18n.T("WindowPicker.Drag"))
        eq("editor: the text wrapped (not one cut line, as with SS_CENTERIMAGE), on the crosshair's middle", seen.Level, "1 1")
        eq("editor: hide ALTRun while dragging, checked", seen.Hide, "1")
        eq("editor: dragging hides the editor and Preferences' place (transparent), Esc gives them back", seen.Drag, "0 0 0 | | 1")
        eq("editor: the program dropped on is added", IsObject(edited) ? TextTools.JoinList(edited) : "cancelled", "KeePass.exe, Test.exe")
        Shown() {
            DetectHiddenWindows(false)
            hwnd := WinExist("Picker Lines Test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist())
            return (hwnd && DllCall("IsWindowVisible", "Ptr", hwnd)) ? hwnd : 0
        }
        PickAndOk() {
            if !(hwnd := Shown())
                return SetTimer(PickAndOk, -100)
            ok := "", cross := "", drag := ""
            for ctrl in GuiFromHwnd(hwnd) {
                if (ctrl.Type = "Button" && ctrl.Text = I18n.T("Prefs.OK"))
                    ok := ctrl
                if (ctrl.Type = "Pic" && WindowPicker._targets.Has(ctrl.Hwnd))
                    cross := ctrl
                if (ctrl.Type = "Text" && ctrl.Text = I18n.T("WindowPicker.Drag"))
                    seen.Text := ctrl.Text, drag := ctrl
                if (ctrl.Type = "CheckBox" && ctrl.Text = I18n.T("WindowPicker.HideOwn"))
                    seen.Hide := ctrl.Value
            }
            if IsObject(cross) {                                            ; a drag begun on the finder, then Esc: nothing picked
                DetectHiddenWindows(true)                                   ; (the owner of this test is never shown)
                InfoTip.Show(InfoTip._tips[cross.Hwnd]), seen.Tip := IsObject(InfoTip.Shown) ? InfoTip.Shown.Title : ""
                WindowPicker._OnDown(cross.Hwnd), seen.Tip .= "|" IsObject(InfoTip.Shown)
                seen.Drag := WinGetTransparent("ahk_id " hwnd) " " WinGetTransparent("ahk_id " owner.Hwnd) " " cross.Visible
                WindowPicker._OnKey(27), Sleep(100)
                seen.Drag .= " | " WinGetTransparent("ahk_id " hwnd) "|" WinGetTransparent("ahk_id " owner.Hwnd) " " cross.Visible
            }
            if (IsObject(ok) && IsObject(cross)) {
                ok.GetPos(&okX, &okY, , &okH), cross.GetPos(&crossX, &crossY, , &crossH)
                seen.Cross := (crossX < okX) " " (Abs((crossY + crossH / 2) - (okY + okH / 2)) <= 2)
                if IsObject(drag)
                    drag.GetPos(, &dragY, , &dragH), seen.Level := !(WinGetStyle(drag) & 0x200) " " (Abs((dragY + dragH / 2) - (crossY + crossH / 2)) <= 2)
                WindowPicker._targets[cross.Hwnd].OnPick.Call({Exe: "Test.exe", Class: "TestClass", Title: "Test", SelfDrawn: false})
            }
            if IsObject(ok)
                PostMessage(0xF5, 0, 0, ok)                                 ; BM_CLICK
        }
        GiveUp() {
            if (hwnd := Shown())
                WinClose("ahk_id " hwnd)
        }
    }

    ; Quick Switch's lists as the page shows them, and what "Detect..." makes of a window
    static DetectRules() {
        eq := (n, a, e) => TestRunner.Equal("DetectRules." n, a, e)
        names := (lines*) => WindowLists.Names(lines), none := I18n.T("Prefs.List.None")
        eq("nothing listed", names(), none)
        eq("the lines Never in starts with aren't shown", names(AppSettings.Defaults()["Extensions"]["QuickSwitch"]["ExcludeWindows"]*), none)
        eq("programs by name, other lines as they are", names("ahk_exe Teams.exe", "ahk_class SysListView32", "ahk_class Qt5QWindowIcon ahk_exe my app.exe ", "ahk_class SunAwtDialog", "Pick a File")
            , "Teams.exe, my app.exe, ahk_class SunAwtDialog, Pick a File")
        exe := ProcessGetName(ProcessExist()), g := Gui(, "Save As"), result := (r) => r.HasOwnProp("Line") ? r.Line : "note: " r.Note
        try {
            dialog := (lines*) => result(PrefsToolPages.DetectDialog(WindowPicker.Info(g.Hwnd), lines)), program := (lines*) => result(WindowLists.AddProgram(WindowPicker.Info(g.Hwnd), lines))
            eq("a dialog: its class and program", dialog("ahk_exe other.exe"), "ahk_class AutoHotkeyGUI ahk_exe " exe)
            eq("a dialog listed already, by any line", dialog("ahk_class AutoHotkeyGUI"), "note: " I18n.T("Prefs.List.Listed", "ahk_class AutoHotkeyGUI"))
            eq("Never in: the program", program("ahk_exe other.exe"), "ahk_exe " exe)
            eq("Never in: listed already", program("ahk_exe other.exe", "ahk_exe " exe), "note: " I18n.T("Prefs.List.Listed", "ahk_exe " exe))
            g.Title := "Document 1"
            eq("not an Open / Save dialog: not added", dialog(), "note: " I18n.T("Prefs.QSDetect.NotDialog", exe))
            eq("snippets: programs by name", names(AppSettings.Defaults()["Features"]["Snippets"]["ExpandExclude"]*), "mstsc.exe, ToDesk.exe, SunloginClient.exe, AnyDesk.exe, TeamViewer.exe, rustdesk.exe, KeePass.exe, KeePassXC.exe")
            covered := ""
            date := (rename, lines*) => result(PrefsToolPages.DetectDate(WindowPicker.Info(g.Hwnd), lines, covered, rename))
            eq("date stamp, a window without controls: not for file names", date(true) "|" date(false), "note: " I18n.T("Prefs.DateDetect.SelfDrawn", exe) "|ahk_class AutoHotkeyGUI ahk_exe " exe)
            g.AddEdit()
            eq("date stamp: the kind of window", date(true), "ahk_class AutoHotkeyGUI ahk_exe " exe)
            eq("date stamp: listed already", date(true, "ahk_exe " exe), "note: " I18n.T("Prefs.List.Listed", "ahk_exe " exe))
            covered := I18n.T("Prefs.DateTC")
            eq("date stamp: a window with a row", date(true), "note: " I18n.T("Prefs.DateDetect.Covered", I18n.T("Prefs.DateTC")))
            covered := ""
            eq("date stamp, Arke: its row", result(PrefsToolPages.DetectDate({Hwnd: 0, Exe: "Arke.exe", Class: "ArkeWindow", SelfDrawn: true}, [], "", true)), "note: " I18n.T("Prefs.DateDetect.Covered", I18n.T("Prefs.DateArke")))
            name := (exe, lines*) => result(WindowLists.AddName({Exe: exe}, lines))
            eq("clipboard: the process name, once", name("Vault.exe", "KeePass.exe") " | " name("keepass.EXE", "KeePass.exe"), "Vault.exe | note: " I18n.T("Prefs.List.Listed", "keepass.EXE"))
            kinds := ""
            for winClass in ["HwndWrapper[App.exe;;0c2f6a5e-8f7f-4c55-9a53-2f8a4e1b7c11]", "WindowsForms10.Window.8.app.0.2bf8098_r6_ad1", "Afx:00400000:8:00010003:00000000:0", "ATL:0053ABC0", "SunAwtDialog", "AfxMDIFrame140u"]
                kinds .= WindowLists.KindLine({Exe: "a.exe", Class: winClass}) "|"
            eq("a class made up by the toolkit isn't kept", kinds, "ahk_exe a.exe|ahk_exe a.exe|ahk_exe a.exe|ahk_exe a.exe|ahk_class SunAwtDialog ahk_exe a.exe|ahk_class AfxMDIFrame140u ahk_exe a.exe|")
            eq("a window without a program's name", result(WindowLists.AddProgram({Hwnd: g.Hwnd, Exe: "", Class: "Locked"}, [])), "ahk_class Locked")
        } finally
            g.Destroy()
    }

    ; "Detect..." with the real mouse, on the window of another program: a click on the button and one on the window, or a drag onto it. The
    ; click must not reach that program (its window counts them in its title); Esc and a right click pick nothing. Then a real Save dialog
    static DetectButton() {
        eq := (n, a, e) => TestRunner.Equal("DetectButton." n, a, e)
        script := A_Temp "\ALTRun-detect-test.ahk", mode := A_CoordModeMouse, level := A_SendLevel
        try FileDelete(script)
        FileAppend("
        (
            #Requires AutoHotkey v2
            #SingleInstance Off
            SetTimer(ExitApp, -60000)
            if (A_Args[1] = "dialog")
                FileSelect("S", , "ALTRun detect test: Save"), ExitApp()
            g := Gui("+AlwaysOnTop -Caption", "Save As 0"), clicks := 0
            Clicked(*) {
                global clicks
                g.Title := "Save As " (clicks += 1)
            }
            OnMessage(0x201, Clicked), OnMessage(0x204, Clicked)
            g.Show("x10 y10 w150 h90 NA")
        )", script, "UTF-8")
        CoordMode("Mouse", "Screen"), MouseGetPos(&mouseX, &mouseY)
        pids := [], exe := ProcessGetName(ProcessExist()), idle := () => !IsObject(WindowPicker._drag)
        start := (arg) => (Run('"' A_AhkPath '" "' script '" ' arg, , , &pid), pids.Push(pid), pid)
        try {
            pid := start("window"), title := () => WinExist("ahk_class AutoHotkeyGUI ahk_pid " pid) ? WinGetTitle() : ""
            if !TestUtil.WaitFor(() => title() != "", 8000)
                return eq("the other program's window shown", title(), "Save As 0")
            PreferencesWindow.Show("Prefs.Page.QuickSwitch", 180, 20)
            window := PreferencesWindow.Gui.Hwnd, controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls, buttons := [], boxes := [], detectX := 0
            WinActivate("ahk_id " window), Sleep(200)
            for ctrl in controls {
                if (ctrl.Type = "Button" && Trim(ctrl.Text) = I18n.T("WindowPicker.Detect"))
                    buttons.Push(ctrl), boxes.Push(controls[A_Index - 1])
                if (ctrl.Type = "Button" && ctrl.Text = I18n.T("Prefs.AdvancedList") && buttons.Length = 1 && !detectX) {
                    buttons[1].GetPos(&detectX, &detectY, &detectW, &detectH), ctrl.GetPos(&advancedX, &advancedY, &advancedW, &advancedH)
                    eq("beside Advanced..., alike in size", advancedX - detectX - detectW "|" advancedY - detectY "|" advancedW - detectW "|" advancedH - detectH, "8|0|0|0")
                }
            }
            eq("three buttons", buttons.Length, 3)
            if (buttons.Length != 3)
                return
            covered := () => IsObject(WindowPicker._drag) && IsObject(WindowPicker._drag.Cover)
            added := () => (list := PrefsToolPages.Dialogs.List).GetText(list.GetCount())   ; the first button is the table's: its last row
            over(ctrl) {
                WinGetPos(&x, &y, &w, &h, ctrl)
                MouseMove(x + w // 2, y + h // 2, 0), Sleep(50)
            }
            toWindow := () => (MouseMove(60, 50, 0), TestUtil.WaitFor(() => IsObject(WindowPicker._drag) && WindowPicker._drag.Over = WinExist("ahk_class AutoHotkeyGUI ahk_pid " pid)))
            over(buttons[1]), Click()
            eq("a click on the button: waiting for the next one, Preferences out of the way", TestUtil.WaitFor(covered) "|" WinGetTransparent(window), "1|0")
            eq("the window under the mouse is found", toWindow(), true)
            Click()
            eq("a click on the window: picked", TestUtil.WaitFor(idle) "|" TestUtil.WaitFor(() => added() = exe) "|" added(), "1|1|" exe)
            eq("the click didn't reach the program", title(), "Save As 0")
            eq("Preferences back, in front, with a change to apply", WinGetTransparent(window) "|" (WinActive("ahk_id " window) != 0) "|" PreferencesWindow._dirty, "|1|1")
            over(buttons[2]), Click("Down")
            eq("a drag: the window under the mouse is found", toWindow() "|" covered(), "1|0")
            Click("Up")
            eq("a drag: picked", TestUtil.WaitFor(() => boxes[2].Value = exe) "|" boxes[2].Value "|" idle(), "1|" exe "|1")
            over(buttons[3]), Click(), TestUtil.WaitFor(covered), toWindow()
            SendLevel(1), Send("{Escape}"), SendLevel(level)
            eq("Esc: nothing picked, Preferences stays open", TestUtil.WaitFor(idle) "|" boxes[3].Value "|" WinGetTransparent(window) "|" DllCall("IsWindowVisible", "Ptr", window), "1|" I18n.T("Prefs.List.None") "||1")
            buttons[3].Focus(), Send("{Space}")
            eq("the keyboard: as a click", TestUtil.WaitFor(covered), true)
            toWindow(), Click("Right")
            eq("a right click: nothing picked, not passed on", TestUtil.WaitFor(idle) "|" boxes[3].Value "|" title(), "1|" I18n.T("Prefs.List.None") "|Save As 0")
            dismiss := InfoTip.GetOwnPropDesc("Dismiss")
            InfoTip.DefineProp("Dismiss", {Call: (*) => Sleep(50)})   ; a busy PC: the release comes before the press is dealt with
            try over(buttons[3]), Click(), waiting := TestUtil.WaitFor(covered)
            finally InfoTip.DefineProp("Dismiss", dismiss)
            eq("a quick click, slowly dealt with: waiting for the next one", waiting, true)
            SendLevel(1), Send("{Escape}"), SendLevel(level)
            eq("Esc then", TestUtil.WaitFor(idle) "|" WinGetTransparent(window), "1|")
            dialogPid := start("dialog"), dialog := () => WinExist("ALTRun detect test: Save ahk_class #32770 ahk_pid " dialogPid)
            nameBox() {                                                     ; the window is there a moment before its controls: ControlGetHwnd throws then
                try return ControlGetHwnd("Edit1", "ahk_id " dialog())
                return 0
            }
            eq("a Save dialog shown", TestUtil.WaitFor(nameBox, 10000), true)
            Sleep(500)
            eq("a standard dialog: its check box is named", (dialog() ? FileDialogs.CheckBoxFor(WindowPicker.Info(dialog())) : ""), "Prefs.QSStandard")
        } finally {
            SendLevel(level)
            if !idle()
                WindowPicker._OnKey(27)
            for each in pids
                try ProcessClose(each)
            MouseMove(mouseX, mouseY, 0), CoordMode("Mouse", mode)
            PreferencesWindow.Close()
            try FileDelete(script)
        }
    }

    ; Window Info's finder frames the control under the mouse in yellow (over the window's red frame), cut to its window; hidden for none
    static WindowPickerControlFrame() {
        eq := (n, a, e) => TestRunner.Equal("WindowPickerControlFrame." n, a, e)
        g := Gui("+AlwaysOnTop -DPIScale", "Control Frame Test")
        box := g.AddEdit("x20 y20 w200 h60")
        wide := g.AddEdit("x10 y100 w600 h40")                              ; wider than its window
        g.Show("x100 y100 w300 h200 NA")
        try {
            WindowPicker._ShowControlFrame(box.Hwnd, g.Hwnd)
            frame := WindowPicker._frames["control"]
            WinGetPos(&ex, &ey, &ew, &eh, box.Hwnd)
            WinGetPos(&tx, &ty, &tw, , frame[1].Hwnd)                       ; the top part
            WinGetPos(&rx, , &rw, , frame[4].Hwnd)                          ; the right part
            eq("on the control", DllCall("IsWindowVisible", "Ptr", frame[1].Hwnd) " " (tx = ex) " " (ty = ey) " " (tw = ew) " " (rx + rw = ex + ew), "1 1 1 1 1")
            eq("yellow", frame[1].BackColor, "FFC800")
            WindowPicker._ShowControlFrame(wide.Hwnd, g.Hwnd)
            WinGetPos(&gx, , &gw, , g.Hwnd), WinGetPos(&rx, , &rw, , frame[4].Hwnd)
            eq("cut to its window", rx + rw = gx + gw, true)
            WindowPicker._ShowControlFrame(0)
            eq("hidden", DllCall("IsWindowVisible", "Ptr", frame[1].Hwnd) DllCall("IsWindowVisible", "Ptr", frame[4].Hwnd), "00")
        } finally {
            WindowPicker._ShowControlFrame(0), g.Destroy()
        }
    }

    static ShortBoxes120() {
        eq := (n, a, e) => TestRunner.Equal("ShortBoxes120." n, a, e)
        right := Win.Scale(PrefsForm.ContentX + PrefsForm.ContentW)
        width(controls, key) => (box := PreferencesTests._Next(controls, PreferencesTests._Find(controls, "Text", I18n.T(key)))) ? (box.GetPos(, , &w), w) : "?"
        sourcesX := ""
        for page in ["Prefs.Page.FileIndex", "Prefs.Page.Applications", "Prefs.Page.Sync", "Prefs.Page.Scripts", "Prefs.Page.Keyboard", "Prefs.Page.Window", "Prefs.Page.Features"] {
            PreferencesWindow.Show(page, -3000, -3000)
            try {
                controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
                switch page {
                    case "Prefs.Page.FileIndex":
                        PreferencesTests._Find(controls, "Button", I18n.T("Prefs.RebuildFileIndex")).GetPos(&sourcesX)
                    case "Prefs.Page.Applications":
                        eq("Applications: depth", width(controls, "Prefs.AppDepth"), Win.Scale(120))
                        PreferencesTests._Find(controls, "Button", I18n.T("Prefs.RebuildIndex")).GetPos(&x, , &w)
                        eq("Applications: Rebuild Index where Search Sources' is, to the right edge", (Abs(x - sourcesX) <= 1) " " (Abs(x + w - right) <= 1), "1 1")
                    case "Prefs.Page.Sync":
                        eq("Folder Sync: keyword, keep logs", width(controls, "Sync.Prefs.Keyword") " " width(controls, "Sync.Prefs.KeepLogDays"), Win.Scale(120) " " Win.Scale(120))
                        PreferencesTests._Next(controls, PreferencesTests._Find(controls, "Text", I18n.T("Sync.Prefs.KeepLogDays"))).GetPos(&daysX)
                        PreferencesTests._Find(controls, "Button", I18n.T("Sync.Prefs.OpenLogFolder")).GetPos(&x, , &w)
                        eq("Folder Sync: Open Log Folder under the Keep logs box", x " " (w >= Win.Scale(120)), daysX " 1")
                    case "Prefs.Page.Scripts":
                        eq("Scripts: keyword, as wide as on the other pages", width(controls, "Prefs.ScriptKeyword"), Win.Scale(190))
                        PreferencesTests._Find(controls, "Button", I18n.T("Prefs.ScriptsFolder")).GetPos(&x1, , &w1)
                        PreferencesTests._Find(controls, "Button", I18n.T("Prefs.ScriptLibrary")).GetPos(&x2, , &w2)
                        eq("Scripts: two buttons 120 from the left, not the whole row", (x1 = Win.Scale(PrefsForm.ContentX + 16)) " " (w1 >= Win.Scale(120)) " " (w2 >= Win.Scale(120))
                            . " " (Abs(x2 - (x1 + w1 + Win.Scale(10))) <= 1) " " (x2 + w2 < right - Win.Scale(50)), "1 1 1 1 1")
                    case "Prefs.Page.Keyboard":
                        eq("Keyboard: history size, keyword", width(controls, "Prefs.HistorySize") " " width(controls, "Prefs.SearchHistoryKeyword"), Win.Scale(120) " " Win.Scale(120))
                    case "Prefs.Page.Window":
                        eq("Search Window: minutes, frequent, recent", width(controls, "Prefs.KeepLastQueryMinutes") " " width(controls, "Prefs.FrequentCount") " " width(controls, "Prefs.RecentCount")
                            , Format("{1} {1} {1}", Win.Scale(PrefsPages.NumberW)))
                    case "Prefs.Page.Features":
                        eq("Features: the four keyword boxes", width(controls, "Prefs.BookmarksKeyword") " " width(controls, "Prefs.HistoryKeyword") " " width(controls, "Prefs.WindowsKeyword") " " width(controls, "Prefs.MenuKeyword")
                            , Format("{1} {1} {1} {1}", Win.Scale(PrefsPages.NumberW)))
                        for index, ctrl in controls
                            if (ctrl.Type = "Edit")
                                ctrl.GetPos(&x, , &w), (x + w > right + 1) && eq("Features: inside the page", ctrl.Value, "")
                }
            } finally {
                PreferencesWindow.Close()
            }
        }
    }

    ; The rows of a list that are drawn as selected (not the ones that are): those whose right end, past the text, isn't in the window color
    static _DrawnRows(list) {
        DllCall("UpdateWindow", "Ptr", list), rect := Buffer(16), rows := "", dc := DllCall("GetDC", "Ptr", list, "Ptr"), back := DllCall("GetSysColor", "Int", 5, "UInt")
        Loop SendMessage(0x1004, 0, 0, list) {                              ; LVM_GETITEMCOUNT
            NumPut("Int", 0, rect), SendMessage(0x100E, A_Index - 1, rect, list)   ; LVM_GETITEMRECT, LVIR_BOUNDS
            if (DllCall("GetPixel", "Ptr", dc, "Int", NumGet(rect, 8, "Int") - Win.Scale(10), "Int", (NumGet(rect, 4, "Int") + NumGet(rect, 12, "Int")) // 2, "UInt") != back)
                rows .= A_Index " "
        }
        DllCall("ReleaseDC", "Ptr", list, "Ptr", dc)
        return rows
    }

    static _TabSurfaces() {                                                ; the pages whose tabs' window is shown
        list := ""
        for page in PreferencesWindow.Pages
            if (page.HasOwnProp("Tab") && (surface := PrefsForm.TabSurface(page)) && DllCall("IsWindowVisible", "Ptr", surface))
                list .= StrReplace(page.Key, "Prefs.Page.") " "
        return list
    }

    static _Next(controls, ctrl) {                                         ; the control added right after ctrl (a label's input box)
        for index, each in controls
            if (IsObject(ctrl) && each = ctrl && index < controls.Length)
                return controls[index + 1]
        return ""
    }

    static _Find(controls, type, text) {
        for ctrl in controls
            if (ctrl.Type = type && ctrl.Text = text)
                return ctrl
        return ""
    }

    ; Preferences pages are built when needed: on opening only the page shown exists; switching builds the page, with Tab order list -> page -> bottom buttons;
    ; values the program fills in while building don't count as changes, later changes are recorded as usual
    ; Preferences → Selection: the hotkey, the content types with the commands that use them, and the test box (#434)
    static PreferencesSelectionPage() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesSelectionPage." n, a, e)
        savedTypes := AppSettings.Data.Has("ContentTypes") ? AppSettings.Data["ContentTypes"] : []
        savedCommands := AppSettings.Data["CustomCommands"]
        AppSettings.Data["ContentTypes"] := [Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d{8}$"), Map("Name", "PDF", "Kind", "File", "Pattern", "pdf")]
        AppSettings.Data["CustomCommands"] := [Map("Title", "ERP", "Type", "Url", "Target", "https://erp.example.com/{query}", "Arguments", "", "Keyword", "", "ContentTypes", "PO")
            , Map("Title", "WMS", "Type", "Url", "Target", "https://wms.example.com/{query}", "Arguments", "", "Keyword", "", "ContentTypes", "po, Text")]
        PreferencesWindow.Show("Prefs.Page.Selection", -3000, -3000)
        try {
            index := PreferencesWindow._PageIndex("Prefs.Page.Selection")
            eq("page in the commands and triggers group (Commands, Scripts, Selection)", index, PreferencesWindow._PageIndex("Prefs.Page.Commands") + 2)
            ui := PrefsListPages._selection
            eq("types listed", ui.List.View.GetCount(), 2)
            eq("kind shown", ui.List.View.GetText(2, 2), "File (extensions)")
            eq("commands of a type", ui.List.View.GetText(1, 5), "ERP, WMS")
            eq("test: & in names is shown", ControlGetStyle(ui.Result.Hwnd) & 0x80, 0x80)   ; SS_NOPREFIX
            eq("unused type", ui.List.View.GetText(2, 5), "")
            hotkeyHere := false
            for ctrl in PreferencesWindow.Pages[index].Controls
                hotkeyHere := hotkeyHere || (ctrl.Type = "Text" && ctrl.Text = "Selection hotkey")
            eq("hotkey on this page", hotkeyHere, true)
            ui.Sample.Value := "PO12345678"
            PreferencesWindow.Pages[index].OnShow.Call()
            eq("test: types and commands", ui.Result.Value, "Types: Text, PO`nCommands: ERP, WMS")
            ui.Sample.Value := "C:\Docs\report.PDF"
            PreferencesWindow.Pages[index].OnShow.Call()
            eq("test: a path is a file", ui.Result.Value, "Types: File, PDF`nCommands: none")
            ui.Sample.Value := "hello"
            PreferencesWindow.Pages[index].OnShow.Call()
            eq("test: no own type", ui.Result.Value, "Types: Text (none of your types matches)`nCommands: WMS")
            ui.Sample.Value := ""
            PreferencesWindow.Pages[index].OnShow.Call()
            eq("test: empty", ui.Result.Value, "")
            ui.Sample.GetPos(&sampleX), ui.Browse.GetPos(&browseX)
            eq("test: browse button after the box", browseX > sampleX, true)
            hotkeyX := testX := hotkeyW := testW := 0
            for ctrl in PreferencesWindow.Pages[index].Controls {
                if (ctrl.Type = "Text" && ctrl.Text = "Selection hotkey")
                    ctrl.GetPos(&hotkeyX, , &hotkeyW)
                if (ctrl.Type = "Text" && ctrl.Text = "Test")
                    ctrl.GetPos(&testX, , &testW)
            }
            eq("test label under the hotkey label", testX = hotkeyX && hotkeyW > 0, true)   ; in sections: labels at the same left edge
            boxX := ""
            for ctrl in PreferencesWindow.Pages[index].Controls
                if (ctrl.Type = "Edit" && HotkeyBox.Boxes.Has(ctrl.Hwnd))
                    ctrl.GetPos(&boxX)
            eq("test box under the hotkey box", sampleX, boxX)
            ui.Result.GetPos(&resultX)
            eq("test result below the box", resultX, sampleX)
            eq("testing is not a change", PreferencesWindow._dirty, false)
            ; a type added on this page (not saved yet) is used by the test box at once
            ui.List.Items.Push(Map("Name", "Mail", "Kind", "Text", "Pattern", "@"))
            ui.Sample.Value := "a@b.com"
            PreferencesWindow.Pages[index].OnShow.Call()
            eq("test: unsaved type", ui.Result.Value, "Types: Text, Mail`nCommands: WMS")
            general := PreferencesWindow._PageIndex("Prefs.Page.General")
            PreferencesWindow._SelectRow(general)
            onGeneral := false
            for ctrl in PreferencesWindow.Pages[general].Controls {
                onGeneral := onGeneral || (ctrl.Type = "Text" && ctrl.Text = "Selection hotkey")
            }
            eq("hotkey no longer on General", onGeneral, false)
            ; the page list: every page visible, and only a little space below the last row (with the icon font, i.e. on Windows)
            pageList := PreferencesWindow.PageList
            eq("page list: no scrolling", SendMessage(0x1028, 0, 0, pageList) >= pageList.GetCount(), true)   ; LVM_GETCOUNTPERPAGE
            if (NavIcons.FontName() != "") {
                rect := Buffer(16, 0), client := Buffer(16, 0)
                SendMessage(0x100E, pageList.GetCount() - 1, rect, pageList)   ; LVM_GETITEMRECT of the last row
                DllCall("GetClientRect", "Ptr", pageList.Hwnd, "Ptr", client)
                rowH := NumGet(rect, 12, "Int") - NumGet(rect, 4, "Int")
                eq("page list: little space below", NumGet(client, 12, "Int") - NumGet(rect, 12, "Int") < rowH, true)
            }
        } finally {
            AppSettings.Data["ContentTypes"] := savedTypes
            AppSettings.Data["CustomCommands"] := savedCommands
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Custom Commands: placeholders that won't work are in the Status column without checking paths; a hotkey set
    ; meanwhile (on the Hotkeys page) clears "{query} empty" when the page is shown again
    static PreferencesCommandsStatus() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesCommandsStatus." n, a, e)
        savedCommands := AppSettings.Data["CustomCommands"]
        hadHotkeys := AppSettings.Data.Has("Hotkeys"), savedHotkeys := hadHotkeys ? AppSettings.Data["Hotkeys"] : ""
        AppSettings.Data["CustomCommands"] := [Map("Id", "pa7k2m4x", "Title", "Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "")
            , Map("Id", "pb7k2m4x", "Title", "Ping", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ping {query}", "Keyword", "")
            , Map("Id", "pc7k2m4x", "Title", "Echo", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k echo {selection}", "Keyword", "e")
            , Map("Id", "pd7k2m4x", "Title", "Today", "Type", "Url", "Target", "https://example.com/{date}", "Arguments", "", "Keyword", "")]
        AppSettings.Data["Hotkeys"] := []
        PreferencesWindow.Show("Prefs.Page.Commands", -3000, -3000)
        try {
            list := PreferencesWindow._lists["CustomCommands"]
            statuses() {
                text := ""
                Loop list.View.GetCount()
                    text .= list.View.GetText(A_Index, 5) "|"
                return text
            }
            eq("shown without checking", statuses(), "|{query} empty|Use {query}|Unknown {date}|")
            fits := true                                                    ; the Status column is wide enough for its texts (LVM_GETSTRINGWIDTHW, plus the cell's margins)
            columnW := SendMessage(0x101D, 4, 0, list.View.Hwnd)            ; LVM_GETCOLUMNWIDTH
            for text in [I18n.T("Prefs.Status.QueryEmpty"), I18n.T("Prefs.Status.UseQuery"), I18n.T("Prefs.Status.Unknown", "{date}"), I18n.T("Prefs.Status.Missing")]
                fits := fits && SendMessage(0x1057, 0, StrPtr(text), list.View.Hwnd) + 12 <= columnW
            eq("status texts fit", fits, true)
            PreferencesWindow.GetPath(PreferencesWindow.Working, "Hotkeys").Push(Map("Key", "^!p", "Action", "custom:pb7k2m4x", "SearchText", "", "WinTitle", ""))
            PreferencesWindow.Pages[PreferencesWindow._PageIndex("Prefs.Page.Commands")].OnShow.Call()
            eq("a hotkey gives {query} its text", statuses(), "||Use {query}|Unknown {date}|")
            eq("not a change", PreferencesWindow._dirty, false)
        } finally {
            AppSettings.Data["CustomCommands"] := savedCommands
            if hadHotkeys
                AppSettings.Data["Hotkeys"] := savedHotkeys
            else
                AppSettings.Data.Delete("Hotkeys")
            PreferencesWindow.Close()
        }
    }

    ; Preferences → Hotkeys: "Other hotkeys" lists the hotkeys set on other pages, fits above the bottom buttons; double-click goes to that page
    static PreferencesOtherHotkeys() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesOtherHotkeys." n, a, e)
        PreferencesWindow.Show("Prefs.Page.Hotkeys", -3000, -3000)
        try {
            ui := PrefsListPages._others
            expected := PreferencesWindow.OtherHotkeys(PreferencesWindow.Working)
            eq("a row for each", ui.View.GetCount(), expected.Length)
            eq("first row: keys, use, page", ui.View.GetText(1, 1) "|" ui.View.GetText(1, 2) "|" ui.View.GetText(1, 3)
                , HotkeyBox.Label(expected[1].Key) "|" expected[1].Purpose "|" I18n.T("Prefs.Page.General"))
            ui.View.GetPos(, &y, , &h)
            eq("above the bottom buttons", y + h <= PrefsForm.ButtonY - 10, true)
            eq("room for all ten without scrolling", expected.Length = 10 && SendMessage(0x1028, 0, 0, ui.View) >= 10, true)   ; LVM_GETCOUNTPERPAGE
            for index, each in expected
                if (each.Path = "Features.Snippets.Hotkey")                 ; none by default: listed, and says so (#1153)
                    eq("without a hotkey", each.Key "|" ui.View.GetText(index, 1) "|" ui.View.GetText(index, 2), "|" I18n.T("Hotkey.None") "|" I18n.T("Prefs.Other.Snippets"))
            ; in sections: a title above each list, both lists at the page's left edge
            controls := PreferencesWindow.Pages[PreferencesWindow._page].Controls
            title := PreferencesTests._Find(controls, "Text", I18n.T("Prefs.Section.CustomHotkeys")), mine := ""
            for ctrl in controls
                if (ctrl.Type = "ListView" && !IsObject(mine))
                    mine := ctrl
            eq("title and list found", IsObject(title) " " IsObject(mine), "1 1")
            if (IsObject(title) && IsObject(mine)) {
                title.GetPos(&tx, &ty), mine.GetPos(&mx, &my), ui.View.GetPos(&ox)
                eq("title above the custom hotkeys", ty < my, true)
                eq("lists at the title's left edge", mx " " ox, tx " " tx)
            }
            selection := 0
            for index, each in ui.Items
                if (each.Page = "Prefs.Page.Selection")
                    selection := index
            eq("the selection hotkey is listed", selection > 0, true)
            PrefsListPages.GoToOtherHotkey(selection)
            eq("double-click goes to its page", PreferencesWindow.Pages[PreferencesWindow._page].Key, "Prefs.Page.Selection")
            eq("page list follows", PreferencesWindow.PageList.GetNext(), PreferencesWindow._page)
            for index, each in ui.Items {                                       ; and to the tab with its box, also when the page was left on another
                PreferencesWindow._SelectRow(PreferencesWindow._PageIndex(each.Page))
                page := PreferencesWindow.Pages[PreferencesWindow._page], PreferencesWindow.ShowTab(page.HasOwnProp("Tab") ? page.TabCount : 0)
                PrefsListPages.GoToOtherHotkey(index)
                boxes := 0
                for ctrl in page.Controls
                    boxes += HotkeyBox.Boxes.Has(ctrl.Hwnd) && DllCall("IsWindowVisible", "Ptr", ctrl.Hwnd)
                eq("its box can be seen: " each.Path, boxes > 0, true)
            }
            PrefsListPages.GoToOtherHotkey(selection)
            PrefsListPages.GoToOtherHotkey(99)                                  ; no such row: nothing happens
            eq("a row that isn't there", PreferencesWindow.Pages[PreferencesWindow._page].Key, "Prefs.Page.Selection")
        } finally {
            PreferencesWindow.Close()
        }
    }

    static PreferencesLazyPages() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesLazyPages." n, a, e)
        PreferencesWindow.Show("Prefs.Page.Appearance", -3000, -3000)
        try {
            built := ""
            for page in PreferencesWindow.Pages
                built .= page.Built ? page.Key " " : ""
            eq("only the shown page", Trim(built), "Prefs.Page.Appearance")
            eq("page list has every page", PreferencesWindow.PageList.GetCount(), PreferencesWindow.PageKeys.Length)
            Sleep(400)
            commands := PreferencesWindow._PageIndex("Prefs.Page.Commands")
            PreferencesWindow._SelectRow(commands)
            eq("built when selected", PreferencesWindow.Pages[commands].Built, true)
            eq("building is not a change", PreferencesWindow._dirty, false)
            eq("ready again", PreferencesWindow._ready, true)
            eq("open: window handle", PreferencesWindow.OpenHwnd() = PreferencesWindow.Gui.Hwnd, true)
            first := ""
            for ctrl in PreferencesWindow.Pages[commands].Controls
                if (!first && ctrl.Visible && (DllCall("GetWindowLong", "Ptr", ctrl.Hwnd, "Int", -16, "Int") & 0x10000))   ; WS_TABSTOP
                    first := ctrl.Hwnd
            next := DllCall("GetNextDlgTabItem", "Ptr", PreferencesWindow.Gui.Hwnd, "Ptr", PreferencesWindow.PageList.Hwnd, "Int", 0, "Ptr")
            eq("tab from the list goes into the page", next = first && next != PreferencesWindow._helpButton.Hwnd, true)
            general := PreferencesWindow._PageIndex("Prefs.Page.General")
            PreferencesWindow._SelectRow(general)
            for ctrl in PreferencesWindow.Pages[general].Controls
                if (ctrl.Type = "CheckBox") {
                    ctrl.Value := !ctrl.Value
                    ControlClick(ctrl)                                      ; the user clicks once (Click event)
                    break
                }
            Sleep(100)
            eq("user change after building is recorded", PreferencesWindow._dirty, true)
            built := 0
            for page in PreferencesWindow.Pages
                built += page.Built
            eq("unvisited pages still not built", built, 3)
            ; the window is closed while a page is being built (another thread interrupted the build): no controls added to a window that is gone, no error
            usagePage := PreferencesWindow._PageIndex("Prefs.Page.Usage")
            PreferencesWindow.Pages[usagePage].Builder := () => PrefsPages._TestCloseWhileBuilding()
            PrefsPages.DefineProp("_TestCloseWhileBuilding", {Call: (this) => (PreferencesWindow.Close(), PrefsForm.Add("Text", "x200 w100", "x"))})
            closedOk := true
            try PreferencesWindow._SelectRow(usagePage)
            catch
                closedOk := false
            PrefsPages.DeleteProp("_TestCloseWhileBuilding")
            eq("closed while building: no error", closedOk, true)
            eq("closed while building: window gone", IsObject(PreferencesWindow.Gui), false)
            eq("closed: no window handle", PreferencesWindow.OpenHwnd(), 0)
            ; a rebuild result arriving while Close destroys the window (#290): Gui is still set but the window is gone
            destroyed := Gui()
            destroyed.Destroy()
            PreferencesWindow.Gui := destroyed
            eq("destroyed window: no handle", PreferencesWindow.OpenHwnd(), 0)
            PreferencesWindow.Gui := ""
        } finally {
            PreferencesWindow._dirty := false
            PreferencesWindow.Close()
        }
    }

    ; A switch handled in the middle of a build (on Windows the page list's LVN_ITEMCHANGED came through although the build was Critical):
    ; it only notes the page, the build finishes on its own page, and then the newest page is built and shown. Building the next page
    ; there used to put the rest of the first page into it (Scripts' sections and Snippets' boxes on the Usage page)
    static PreferencesSwitchDuringBuild() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesSwitchDuringBuild." n, a, e)
        PreferencesWindow.Show("Prefs.Page.General", -3000, -3000)
        scripts := PreferencesWindow._PageIndex("Prefs.Page.Scripts"), usagePage := PreferencesWindow._PageIndex("Prefs.Page.Usage")
        page := PreferencesWindow.Pages[scripts], builder := page.Builder
        midBuild(*) {                                                       ; two sections, a switch to Usage between them
            PrefsForm.BeginPage("Prefs.Page.Scripts", 120, true)
            PrefsForm.Section("Prefs.Section.ScriptFolder")
            PreferencesWindow.SelectPage(usagePage)
            PrefsForm.Section("Prefs.Section.ScriptSearch")
        }
        PrefsPages.DefineProp("_TestMidBuild", {Call: midBuild})
        try {
            page.Builder := () => PrefsPages._TestMidBuild()
            PreferencesWindow.SelectPage(scripts)
            texts := ""
            for ctrl in page.Controls
                if (ctrl.Type = "Text" && ctrl.Text != "")
                    texts .= ctrl.Text "|"
            eq("both sections on the page being built", texts, I18n.T("Prefs.Section.ScriptFolder") "|" I18n.T("Prefs.Section.ScriptSearch") "|")
            eq("the newest page shown", PreferencesWindow._page, usagePage)
            eq("and built", PreferencesWindow.Pages[usagePage].Built, true)
            stray := 0
            for ctrl in PreferencesWindow.Pages[usagePage].Controls
                stray += (ctrl.Text = I18n.T("Prefs.Section.ScriptSearch"))
            eq("nothing of the first page on it", stray, 0)
            others := 0
            for index, each in PreferencesWindow.Pages
                if (index != usagePage)
                    for ctrl in each.Controls
                        others += ctrl.Visible
            eq("no other page's controls visible", others, 0)
            eq("not building any more", PreferencesWindow._building, false)
        } finally {
            page.Builder := builder
            PrefsPages.DeleteProp("_TestMidBuild")
            PreferencesWindow.Close()
        }
    }

    ; Switching pages fast (holding ↓, quick clicks): a switch starts while another is still building or showing its page. Three timers select
    ; rows so they interrupt each other as the user's clicks do; part of an interrupted page used to stay on screen under the next one,
    ; and a switch that interrupted a build started the next page in the middle of it: the rest of the first page went into the second page's controls
    static PreferencesFastSwitch() {
        eq := (n, a, e) => TestRunner.Equal("PreferencesFastSwitch." n, a, e)
        counts() {
            list := ""
            for page in PreferencesWindow.Pages
                list .= page.Key " " page.Controls.Length "`n"
            return list
        }
        PreferencesWindow.Show("Prefs.Page.General", -3000, -3000)         ; each page built once without interruption: how many controls it has
        PreferencesWindow.BuildAll()
        expected := counts()
        PreferencesWindow.Close()
        PreferencesWindow.Show("Prefs.Page.General", -3000, -3000)
        count := PreferencesWindow.Pages.Length, stray := 0, wrongRow := 0, left := 0
        tick() {                                                            ; a limited number each round: the timers interrupt each other, and on a slow PC
            if (--left < 0)                                                 ; a switch takes longer than their periods, so Sleep below might never get its turn
                return switching(false)
            try PreferencesWindow.PageList.Modify(0, "-Select")
            try PreferencesWindow.PageList.Modify(Random(1, count), "Select Focus")
        }
        tick2() => tick()
        tick3() => tick()
        switching(on) {
            for each, fn in [tick, tick2, tick3]
                SetTimer(fn, on ? [1, 3, 7][each] : 0)
        }
        try {
            Loop 8 {
                left := 30, switching(true), Sleep(60)
                switching(false), Sleep(150)
                for index, page in PreferencesWindow.Pages
                    for ctrl in page.Controls
                        stray += (ctrl.Visible != (index = PreferencesWindow._page))
                wrongRow += (PreferencesWindow.PageList.GetNext() != PreferencesWindow._page)
            }
            eq("only the current page is visible", stray, 0)
            eq("the page of the selected row", wrongRow, 0)
            PreferencesWindow.BuildAll()                                    ; the pages the switches didn't reach
            eq("each page has its own controls", counts(), expected)
        } finally {
            switching(false)
            PreferencesWindow._dirty := false
            PreferencesWindow.Close()
        }
    }

    ; Hotkey display (Alt+Space) and the rules of the recording box; duplicate global hotkeys checked before Preferences saves
    static HotkeyText() {
        eq := (n, a, e) => TestRunner.Equal("HotkeyText." n, a, e)
        ok := (n, c) => TestRunner.True("HotkeyText." n, c)
        for pair in [["!Space", "Alt+Space"], ["^!c", "Ctrl+Alt+C"], ["!^c", "Ctrl+Alt+C"], ["#e", "Win+E"], ["^+F12", "Ctrl+Shift+F12"]
                   , ["~MButton", "MButton"], ["$*F5", "F5"], ["CapsLock & j", "CapsLock+J"], ["^+", "Ctrl++"], ["!r", "Alt+R"]
                   , ["<^>!a", "AltGr+A"], ["F1 up", "F1 Up"], ["", ""], ["None", ""]
                   , ["<!Space", "LAlt+Space"], [">^>+F1", "RCtrl+RShift+F1"], ["<#e", "LWin+E"], ["^>!x", "Ctrl+RAlt+X"]]
            eq("label " pair[1], Win.HotkeyLabel(pair[1]), pair[2])
        eq("names", Win.HotkeyLabel("~^MButton", Map("MButton", "Middle")), "Ctrl+Middle")
        eq("box label", HotkeyBox.Label("~MButton"), "Middle mouse button")
        eq("box label XButton1", HotkeyBox.Label("^XButton1"), "Ctrl+Mouse back button")

        eq("compose order", HotkeyBox.Compose("#+!^", "C"), "^!+#c")
        eq("compose name", HotkeyBox.Compose("!", "Space"), "!Space")
        eq("compose none", HotkeyBox.Compose("", "F5"), "F5")
        eq("compose sides", HotkeyBox.Compose("#>+<!^", "C"), "^<!>+#c")
        ; while recording, modifiers count by the downs / ups InputHook received (keys simulated by a remote desktop aren't physically down)
        savedActive := HotkeyBox._active
        HotkeyBox._active := {Hwnd: 0}
        HotkeyBox._held := Map("RControl", true, "LAlt", true)
        eq("held mods", HotkeyBox._Mods(), "^!")
        HotkeyBox._held := Map("Control", true, "LWin", true, "RShift", true)
        eq("held generic Control", HotkeyBox._Mods(), "^+#")
        HotkeyBox._held := Map()
        eq("nothing held", HotkeyBox._Mods(), "")
        ; with Sides (#303): a modifier held on one side only keeps that side; both sides, or one without a side, mean either side
        savedSides := HotkeyBox.Sides, HotkeyBox.Sides := true
        HotkeyBox._held := Map("RControl", true, "LAlt", true)
        eq("sides: held mods", HotkeyBox._Mods(), ">^<!")
        HotkeyBox._held := Map("LShift", true, "RShift", true, "Control", true, "RWin", true)
        eq("sides: both sides or none", HotkeyBox._Mods(), "^+>#")
        eq("sides: recorded", HotkeyBox.Compose(">^<!", "k"), ">^<!k")
        HotkeyBox.Sides := savedSides, HotkeyBox._held := Map()
        HotkeyBox._active := savedActive
        ok("modifier names", HotkeyBox.IsModifier("LControl") && HotkeyBox.IsModifier("RWin") && HotkeyBox.IsModifier("Shift") && !HotkeyBox.IsModifier("k"))
        for hk in ["^!c", "!Space", "#e", "F5", "^Numpad1", "+F3", "Pause", "MButton", "!Enter", "<!Space", ">^>+k"]
            ok("allowed " hk, HotkeyBox.IsAllowed(hk))
        for hk in ["a", "+a", "Space", "+Space", "Enter", "Tab", "Numpad5", "1", "Delete", "<+a", ">+Space"]
            ok("not allowed " hk, !HotkeyBox.IsAllowed(hk))
        ; boxes of closed windows must go: handles are reused, and a middle click on another control would count as recording
        g := Gui()
        box := HotkeyBox.Add(g, "w120", "^!k", true)
        boxHwnd := box.Hwnd, state := HotkeyBox.Boxes[boxHwnd]
        ok("box alive", HotkeyBox.IsAlive(state))
        g.Destroy()
        ok("box destroyed", !HotkeyBox.IsAlive(state))
        eq("mouse on destroyed box", HotkeyBox._OnMouse(0, 0x207, boxHwnd), "")
        ok("destroyed box pruned", !HotkeyBox.Boxes.Has(boxHwnd))
        g := Gui()
        HotkeyBox.Add(g, "w120", "", false)
        HotkeyBox.Boxes[boxHwnd] := state                                   ; also cleaned up on the next Add
        HotkeyBox.Add(g, "w120", "", false)
        ok("pruned on add", !HotkeyBox.Boxes.Has(boxHwnd) || HotkeyBox.Boxes[boxHwnd] != state)
        g.Destroy()
        HotkeyBox.Prune()

        ; duplicate global hotkeys in Preferences
        list := [{Key: "!Space", Label: "A"}, {Key: "!r", Label: "B"}, {Key: "~!R", Label: "C"}]
        clash := PreferencesWindow.DuplicateHotkey(list)
        eq("duplicate", IsObject(clash) ? clash.First "|" clash.Second : "", "B|C")
        eq("duplicate order", PreferencesWindow.DuplicateHotkey([{Key: "^!c", Label: "A"}, {Key: "!^c", Label: "B"}]).Second, "B")
        eq("no duplicate", PreferencesWindow.DuplicateHotkey([{Key: "!Space", Label: "A"}, {Key: "!r", Label: "B"}]), "")
        ; left / right (#303): either side clashes with one side, the left and the right one don't
        eq("either side clashes with the left", PreferencesWindow.DuplicateHotkey([{Key: "!Space", Label: "A"}, {Key: "<!Space", Label: "B"}]).Second, "B")
        eq("left and right don't clash", PreferencesWindow.DuplicateHotkey([{Key: "<!Space", Label: "A"}, {Key: ">!Space", Label: "B"}]), "")
        eq("sides in any order", PreferencesWindow.DuplicateHotkey([{Key: "<^>!k", Label: "A"}, {Key: "~>!<^K", Label: "B"}]).Second, "B")
        eq("more modifiers aren't the same press", PreferencesWindow.DuplicateHotkey([{Key: "<!Space", Label: "A"}, {Key: "^<!Space", Label: "B"}]), "")
        data := AppSettings.Defaults()
        data["Hotkeys"] := [Map("Key", "^!c", "Action", "Lock", "WinTitle", ""), Map("Key", "!Space", "Action", "Lock", "WinTitle", "ahk_exe notepad.exe")]
        keys := ""
        for entry in PreferencesWindow._GlobalHotkeys(data)
            keys .= entry.Key "|"
        eq("global hotkeys (window-limited left out)", keys, "!Space|!r|^!\|^!c|PrintScreen|^!c|")
        ok("default clipboard hotkey clashes with a global ^!c", IsObject(PreferencesWindow.DuplicateHotkey(PreferencesWindow._GlobalHotkeys(data))))
        ok("defaults have no clash", !IsObject(PreferencesWindow.DuplicateHotkey(PreferencesWindow._GlobalHotkeys(AppSettings.Defaults()))))

        ; the Exclude boxes must be valid regular expressions before saving
        data := AppSettings.Defaults()
        eq("default patterns are valid", PreferencesWindow.BadPattern(data), "")
        data["Features"]["FileSearch"]["ScopeExclude"] := "i)\\(node_modules"
        bad := PreferencesWindow.BadPattern(data)
        eq("bad scope exclude: page", IsObject(bad) ? PreferencesWindow.PageKeys[bad.Page] : "", "Prefs.Page.FileIndex")
        ok("bad scope exclude: error given", IsObject(bad) && bad.Error != "")
        data["Features"]["Applications"]["Exclude"] := "(readme"
        eq("first bad pattern: Applications", PreferencesWindow.PageKeys[PreferencesWindow.BadPattern(data).Page], "Prefs.Page.Applications")
        eq("list cell", PrefsForm.Cell(Map("Key", "~MButton"), "Key"), "Middle mouse button")
    }

    ; After recording a hotkey: focus moves to the next control without selecting its text (with a window list below, the next typing would replace it all);
    ; while recording, the tip below the box follows the window
    static HotkeyBoxFocus() {
        eq := (n, a, e) => TestRunner.Equal("HotkeyBoxFocus." n, a, e)
        g := Gui(, "ALTRun hotkey box test")
        box := HotkeyBox.Add(g, "w160", "^!k")
        list := g.AddEdit("w300 r3 +Multi", "ahk_exe a.exe`r`nahk_exe b.exe")
        g.Show("x100 y100")
        try {
            WinActivate("ahk_id " g.Hwnd)
            if !WinWaitActive("ahk_id " g.Hwnd, , 2) {
                FileAppend("NOTE HotkeyBoxFocus: test window not active, skipped`n", "*")
                return
            }
            state := HotkeyBox.Boxes[box.Hwnd], place := () => (WinGetPos(&x, &y, , , InfoTip.Gui.Hwnd), x "," y), title := () => IsObject(InfoTip.Shown) ? InfoTip.Shown.Title : ""
            other := InfoTip.Add([list], list, "Another setting", "What it does")
            box.Focus()                                                     ; clicking into the box: recording starts
            Sleep(50)
            eq("recording", HotkeyBox._active == state, true)
            eq("tip shown", title(), I18n.T("Hotkey.PressTitle"))
            HotkeyBox._OnKeyDown(GetKeyVK("a"), GetKeySC("a")), eq("a key that needs Ctrl: said in red, still recording", title() "|" InfoTip.Shown.Alert "|" (HotkeyBox._active == state), I18n.T("Hotkey.NeedModifier", "A") "|1|1")
            InfoTip.Show(InfoTip._For(other)), eq("the mouse on another setting: that one", title(), "Another setting")   ; (not by _OnMove: the mouse isn't there, so Windows says at once that it left)
            InfoTip._over := list.Hwnd, InfoTip._OnLeave(list.Hwnd), Sleep(InfoTip.NextMs + 150), eq("... the mouse away: how to record again", title(), I18n.T("Hotkey.NeedModifier", "A"))
            before := place()
            WinMove(300, 250, , , "ahk_id " g.Hwnd)
            HotkeyBox._Watch()
            eq("tip follows the window", place() != before, true)
            HotkeyBox._Finish(state, "^d")
            Sleep(50)
            eq("value", HotkeyBox.Value(box), "^d")
            eq("hotkeys back on", A_IsSuspended, 0)
            eq("focus on the next control", DllCall("GetFocus", "Ptr") = list.Hwnd, true)
            start := 0, end := 0
            DllCall("SendMessage", "Ptr", list.Hwnd, "UInt", 0xB0, "UInt*", &start, "UInt*", &end)   ; EM_GETSEL
            eq("next control's text not selected", end - start, 0)
            eq("tip cleared", title(), "")
            box.Focus(), Sleep(50), HotkeyBox._OnClick(box.Hwnd), eq("a click in the box: goes on", HotkeyBox._active == state, true)
            PostMessage(0x201, 1, 0x50005, g.Hwnd), PostMessage(0x202, 0, 0x50005, g.Hwnd), Sleep(100)   ; WM_LBUTTONDOWN / UP on the window itself
            eq("a click on an empty part of the window: ended, the old hotkey stays", IsObject(HotkeyBox._active) "|" HotkeyBox.Value(box) "|" A_IsSuspended "|" title(), "0|^d|0|")
            box.Focus(), Sleep(50), eq("... the box records again", HotkeyBox._active == state, true)
            HotkeyBox.CancelActive(), list.Focus(), Sleep(50)
            showTip := HotkeyBox.GetOwnPropDesc("_ShowTip")                 ; a slow start, and what cancels it comes meanwhile (a tab chosen with Ctrl+Page Up): nothing of it is left
            HotkeyBox.DefineProp("_ShowTip", {Call: (self, args*) => (Sleep(150), showTip.Call.Call(self, args*))})
            SetTimer(() => (list.Focus(), HotkeyBox.CancelActive()), -60), box.Focus(), Sleep(500)
            HotkeyBox.DefineProp("_ShowTip", showTip)
            eq("canceled while it starts: not recording, no keys caught, hotkeys back on, no tip", IsObject(HotkeyBox._active) "|" IsObject(HotkeyBox._hook) "|" A_IsSuspended "|" title(), "0|0|0|")
        } finally {
            HotkeyBox.CancelActive(), InfoTip.Clear(g.Hwnd)
            g.Destroy()
            HotkeyBox.Prune()
        }
    }

    static SnippetEditor() {
        eq := (n, a, e) => TestRunner.Equal("SnippetEditor." n, a, e)
        ok := (n, c) => TestRunner.True("SnippetEditor." n, c)
        for field in SnippetProvider.EditorFields()
            ok("hint: " field.Key, field.HasOwnProp("Hint") && field.Hint != "")
        keyword := SnippetProvider.EditorFields()[2]
        ok("keyword has check", keyword.HasOwnProp("Check"))
        ok("check as ItemEditor calls it", keyword.Check.Call(StrRepeat("a", 40), Map("AutoExpand", 1)) != "")
        eq("check short keyword", keyword.Check.Call("sig", Map("AutoExpand", 1)), "")
        ok("hint shows limit", InStr(keyword.Hint, SnippetExpander.MaxAbbreviation - StrLen(AppSettings.Feature("Snippets")["ExpandPrefix"])))
        longKeyword := StrRepeat("a", 40)
        eq("short ok", SnippetProvider.CheckKeyword("sig", Map("AutoExpand", 1), ";"), "")
        eq("empty ok", SnippetProvider.CheckKeyword("", Map("AutoExpand", 1), ";"), "")
        ok("too long", SnippetProvider.CheckKeyword(longKeyword, Map("AutoExpand", 1), ";") != "")
        eq("39 + prefix ok", SnippetProvider.CheckKeyword(StrRepeat("a", 39), Map("AutoExpand", 1), ";"), "")
        ok("space", SnippetProvider.CheckKeyword("a b", Map("AutoExpand", 1), ";") != "")
        eq("no auto-expand", SnippetProvider.CheckKeyword(longKeyword, Map("AutoExpand", 0), ";"), "")
        eq("too long not registered", SnippetExpander.Abbreviations(Map("Keyword", longKeyword, "Text", "x"), ";").Length, 0)
        eq("longest registered", TextTools.JoinList(SnippetExpander.Abbreviations(Map("Keyword", StrRepeat("a", 39), "Text", "x"), ";"), ","), ";" StrRepeat("a", 39))
        eq("several keywords ok", SnippetProvider.CheckKeyword("sig, ㄴ", Map("AutoExpand", 1), ";"), "")
        ok("several: one too long", SnippetProvider.CheckKeyword("sig, " longKeyword, Map("AutoExpand", 1), ";") != "")
        store := ResultItem("Notepad", "", {Kind: "file", Arg: "shell:AppsFolder\Microsoft.WindowsNotepad_8wekyb3d8bbwe!App"})
        list := ""
        for action in ResultActions.ListFor(store)
            list .= action.Title "|"
        ok("store app: no properties", !InStr(list, I18n.T("Action.Properties") "|"))
        list := ""
        for action in ResultActions.ListFor(ResultItem("Windows", "", {Kind: "folder", Arg: A_WinDir}))
            list .= action.Title "|"
        ok("folder: properties", InStr(list, I18n.T("Action.Properties") "|"))
    }
}
