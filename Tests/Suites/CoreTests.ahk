;===============================================================================
; CoreTests.ahk - Search core, settings and shared libraries: matching, queries, settings and
;   their migration, calculator, text and list tools, JSON, logging, data locations and app
;   startup logic
;-------------------------------------------------------------------------------
; Included by Tests\RunTests.ahk. Every static method whose name doesn't start with "_" is a test;
; TestRunner runs them in name order, and each one must put back the shared state it changes.
;===============================================================================
class CoreTests {
    ; The name of a screenshot (also the example in Preferences)
    static ScreenshotNames() {
        name := (pattern) => TextTools.FileName(pattern, "a/b: c", "800x600", "20270115163005")
        for text, expected in Map("(5) Access is denied.", "(5) Access is denied.", "C:\My title\a b.png", "(path)", 'Action: <"D:\Tools\ALTRun.exe" /script "*X" ocr>', 'Action: <"(path)" /script "*X" ocr>'
            , "can't open \\server\share\My title.png", "can't open (path)", "at c:/my title/x.png: denied", "at (path): denied", "see https://example.com/a", "see https://example.com/a", "", "")
            TestRunner.Equal("TextTools.WithoutPaths " text, TextTools.WithoutPaths(text), expected)
        for each in [["Screenshot_{yyyyMMdd}_{HHmmss}", "Screenshot_20270115_163005"], ["Plan_{yyyy-MM-dd}", "Plan_2027-01-15"], ["{window} {size}", "a-b- c 800x600"], ["{date} {time}", "2027-01-15 16-30-05"], ["{other} x", "{other} x"], ["{window", "{window"], ["", "Screenshot"], [" .{nothing}. ", "{nothing}"]]
            TestRunner.Equal("ScreenshotNames." each[1], name(each[1]), each[2])
    }

    ; The count of a result counts half for every 60 days it wasn't chosen, so what was used a lot long ago makes room for what is used now
    static KnowledgeAges() {
        eq := (n, a, e) => TestRunner.Equal("KnowledgeAges." n, a, e)
        saved := [Knowledge.Picks, Knowledge.QueryPicks, Knowledge.History, Knowledge.Runs, Knowledge._saveTimer]
        used := (count, days) => Map("Count", count, "Last", DateAdd(A_Now, -Round(days * 86400), "Seconds"))
        try {
            Knowledge._saveTimer := () => 0, Knowledge.QueryPicks := Map(), Knowledge.History := [], Knowledge.Runs := Map()
            eq("half after 60 days", Round(Knowledge.Aged(used(100, 60)), 1) "|" Round(Knowledge.Aged(used(100, 120)), 1) "|" Round(Knowledge.Aged(used(100, 0)), 1), "50.0|25.0|100.0")
            Knowledge.Picks := Map("old", used(100, 180), "new", used(8, 0), "daily", used(300, 0))
            eq("8 now before 100 half a year ago", Knowledge.Boost("x", "new") > Knowledge.Boost("x", "old"), true)
            eq("used all the time: first", Knowledge.Boost("x", "daily") > Knowledge.Boost("x", "new"), true)
            Knowledge.Record("", "old")
            eq("chosen once again: not all of it back", Round(Knowledge.Picks["old"]["Count"], 1), "13.5")
            again := Knowledge.ValidPicks(JSON.Parse(JSON.Stringify(Knowledge.Picks)))["old"]["Count"]
            eq("saved and read: the same number", Type(again) "|" (Abs(again - Knowledge.Picks["old"]["Count"]) < 0.0001), "Float|1")
            Knowledge.Picks["hours"] := used(10, 0)
            Loop 60                                                         ; every 23 hours: whole days would never count
                Knowledge.Picks["hours"]["Last"] := DateAdd(A_Now, -23, "Hours"), Knowledge.Record("", "hours")
            eq("every 23 hours ages too", Knowledge.Picks["hours"]["Count"] < 60, true)
            eq("clock set back", Knowledge.Aged(used(10, -30)), 10)
            Knowledge.Picks := Map("none", Map("Count", 5), "bad", Map("Count", 5, "Last", "soon"), "empty", Map("Count", 5, "Last", ""))
            for uid in ["none", "bad", "empty"]
                eq("no time known: " uid, Round(Knowledge.Boost("x", uid), 1), Round(8 * Ln(6), 1))
        } finally
            Knowledge.Picks := saved[1], Knowledge.QueryPicks := saved[2], Knowledge.History := saved[3], Knowledge.Runs := saved[4], Knowledge._saveTimer := saved[5]
    }

    ; What a check for updates says: the heading and the text of each result, in every language
    static UpdateMessages() {
        eq := (n, a, e) => TestRunner.Equal("UpdateMessages." n, a, e)
        saved := [UpdateChecker.sayFn, UpdateChecker.StateFile, UpdateChecker.Pending, I18n.Lang], said := [], setMode := UpdateChecker.GetOwnPropDesc("SetMode")
        UpdateChecker.DefineProp("SetMode", {Call: (self, release) => release})   ; as given here, not as these tests are installed (the source)
        UpdateChecker.sayFn := (heading, text, icon := "Info", yesNo := false) => (said.Push({Heading: heading, Text: text, Icon: icon, YesNo: yesNo}), "No")
        UpdateChecker.StateFile := A_Temp "\altrun-update-messages\Update.json", DirCreate(A_Temp "\altrun-update-messages")
        found := (version, mode, test := false) => UpdateChecker._Checked({Version: version, Mode: mode, Page: "https://x.test", Via: "test"}, false, test)
        try {
            for lang in ["en", "zh-CN", "zh-TW", "ja"] {
                I18n.Init(lang), said.Length := 0
                found("2000.01.01", "page"), found("2000.01.01", "page", true), UpdateChecker._CheckFailed("HTTP 500")
                for mode in ["page", "source", "winget"]
                    found("2999.01.01", mode)
                found("2999.01.01", "source", true)
                keys := ["LatestTitle", "NoTestBuildTitle", "Failed", "DialogTitle", "DialogTitle", "DialogTitle", "TestDialogTitle"], headings := expected := "", odd := 0, texts := Map()
                for each in said {
                    headings .= each.Heading "|" each.Icon "|" each.YesNo "`n", texts[each.Text] := true, expected .= I18n.T("Update." keys[A_Index]) "|" (A_Index = 3 ? "Warning" : "Info") "|" (A_Index > 3) "`n"
                    odd += each.Text = "" || InStr(each.Text, "{") || InStr(each.Text, "Update.") || InStr(each.Text, each.Heading)
                }
                eq(lang " headings", headings, expected)
                eq(lang " texts: filled in, not the heading again", odd, 0)
                eq(lang " texts: one for each result", texts.Count, 7)
            }
        } finally {
            I18n.Init(saved[4]), UpdateChecker.DefineProp("SetMode", setMode)
            UpdateChecker.sayFn := saved[1], UpdateChecker.StateFile := saved[2], UpdateChecker.Pending := saved[3]
            try DirDelete(A_Temp "\altrun-update-messages", true)
        }
    }

    ; The real window: its answer, its font, and ALTRun goes on while it is open (timers and hotkeys, as with a message box)
    static HeadingDialogReal() {
        eq := (n, a, e) => TestRunner.Equal("HeadingDialogReal." n, a, e)
        state := {Hwnd: 0, Hotkey: false, Press: 0, Fonts: ""}
        look() {
            if !(hwnd := WinExist("ALTRun heading test ahk_class AutoHotkeyGUI ahk_pid " ProcessExist())) || !DllCall("IsWindowVisible", "Ptr", hwnd)
                return
            state.Hwnd := hwnd
            if !state.Hotkey
                return PostMessage(0x8055, 0, 0, , "ahk_id " A_ScriptHwnd)   ; a message to the main window, as a hotkey's
            SetTimer(look, 0), state.Fonts := ""
            for ctrl in GuiFromHwnd(hwnd)
                if (ctrl.Type != "Pic")
                    state.Fonts .= FontOf(ctrl) " "
            if state.Press
                PostMessage(0xF5, 0, 0, buttons()[state.Press])             ; BM_CLICK
            else
                PostMessage(0x111, 2, 0, , "ahk_id " hwnd)                  ; IDCANCEL: Esc
        }
        buttons() {
            list := []
            for ctrl in GuiFromHwnd(state.Hwnd)
                if (ctrl.Type = "Button")
                    list.Push(ctrl)
            return list
        }
        FontOf(ctrl) {
            info := Buffer(92, 0), DllCall("GetObjectW", "Ptr", SendMessage(0x31, 0, 0, ctrl), "Int", 92, "Ptr", info)   ; WM_GETFONT
            return StrGet(info.Ptr + 28, "UTF-16")
        }
        giveUp := () => (SetTimer(look, 0), state.Hwnd ? WinClose("ahk_id " state.Hwnd) : 0)
        heard := (*) => state.Hotkey := true, saved := A_DetectHiddenWindows, OnMessage(0x8055, heard), DetectHiddenWindows(true)
        for name in ["Consolas", "Courier New", "DejaVu Serif"]            ; one that isn't the font of Windows' own windows
            if Win.FontInstalled(name) {
                font := name
                break
            }
        try {
            for each in [["OK", ["OK"], "Info", 1], ["Yes", ["Yes", "No"], "Warning", 1], ["No", ["Yes", "No"], "Info", 2], ["Esc", ["Yes", "No"], "Info", 0], ["the third", ["A", "B", "C"], "", 3]] {
                state.Hwnd := 0, state.Hotkey := false, state.Press := each[4]
                SetTimer(look, 50), SetTimer(giveUp, -15000)
                answer := HeadingDialog.Show("ALTRun heading test", "Heading", "Text & more`nsecond line", each[2], each[3], font)
                SetTimer(giveUp, 0), SetTimer(look, 0), fonts := ""
                Loop each[2].Length + 2
                    fonts .= font " "
                eq(each[1] ": the button, ALTRun goes on", answer "|" state.Hotkey, each[4] "|1"), eq(each[1] ": all in the font given", state.Fonts, fonts)
            }
        } finally
            OnMessage(0x8055, heard, 0), DetectHiddenWindows(saved)
    }

    ; Two copies of the settings changed since "opened": see SettingsMerge
    static SettingsMerging() {
        merge(opened, mine, theirs) => JSON.Stringify(SettingsMerge.Merge(JSON.Parse(opened), JSON.Parse(mine), JSON.Parse(theirs)))
        same(name, opened, mine, theirs, expected) => TestRunner.Equal("SettingsMerging." name, merge(opened, mine, theirs), JSON.Stringify(JSON.Parse(expected)))
        same("one side each", '{"A":1,"B":{"x":1,"y":1}}', '{"A":2,"B":{"x":1,"y":1}}', '{"A":1,"B":{"x":1,"y":5}}', '{"A":2,"B":{"x":1,"y":5}}')
        same("the same setting: Preferences", '{"A":1}', '{"A":2}', '{"A":3}', '{"A":2}')
        same("a box's text isn't a change", '{"A":1}', '{"A":"1"}', '{"A":3}', '{"A":3}')
        same("setting added / removed elsewhere", '{"A":1,"B":1}', '{"A":2,"B":1}', '{"A":1,"C":1}', '{"A":2,"C":1}')
        same("setting removed elsewhere, changed here", '{"A":1,"B":1}', '{"A":1,"B":2}', '{"A":1}', '{"A":1,"B":2}')
        same("texts", '["a","b"]', '["b","a","c"]', '["a","d"]', '["a","c","d"]')
        same("items", '[{"Id":"1","T":"x"},{"Id":"2","T":"x"},{"Id":"3","T":"x"}]', '[{"Id":"3","T":"x"},{"Id":"1","T":"mine"},{"Id":"2","T":"x"},{"T":"new"}]'
            , '[{"Id":"1","T":"theirs"},{"Id":"3","T":"theirs"},{"Id":"4","T":"x"}]', '[{"Id":"3","T":"theirs"},{"Id":"1","T":"mine"},{"T":"new"},{"Id":"4","T":"x"}]')
        same("deleted here, changed elsewhere", '[{"Name":"a","T":1},{"Name":"b","T":1}]', '[{"Name":"b","T":1}]', '[{"Name":"a","T":2},{"Name":"b","T":1}]', '[{"Name":"b","T":1}]')
        same("changed here, deleted elsewhere", '[{"Name":"a","T":1},{"Name":"b","T":1}]', '[{"Name":"a","T":2},{"Name":"b","T":1}]', '[{"Name":"b","T":1}]', '[{"Name":"a","T":2},{"Name":"b","T":1}]')
        same("two of one name: none lost", '[{"Name":"a","T":1},{"Name":"a","T":2}]', '[{"Name":"a","T":9},{"Name":"a","T":2}]', '[{"Name":"a","T":2},{"Name":"c","T":1}]'
            , '[{"Name":"a","T":9},{"Name":"a","T":2},{"Name":"c","T":1}]')
        same("a hotkey's key", '[{"Key":"^1","Action":"x"},{"Key":"^2","Action":"y"}]', '[{"Key":"^1","Action":"x"},{"Key":"^5","Action":"y"}]'
            , '[{"Key":"^4","Action":"x"},{"Key":"^3","Action":"y"}]', '[{"Key":"^4","Action":"x"},{"Key":"^5","Action":"y"}]')
    }

    ; WinTimer: Windows timers instead of SetTimer for timers that stay set while idle (AutoHotkey checks its own every 10 ms while any is set)
    static WinTimers() {
        eq := (n, a, e) => TestRunner.Equal("WinTimers." n, a, e)
        counts := {Every: 0, Once: 0}
        every := () => counts.Every++, once := () => counts.Once++
        before := WinTimer.Count
        WinTimer.Set(every, 50), WinTimer.Set(once, -50)
        eq("set", WinTimer.Count - before, 2)
        Sleep(400)
        WinTimer.Set(every, 0)
        ran := counts.Every
        TestRunner.True("WinTimers.repeats (" ran ")", ran >= 3)
        eq("once", counts.Once, 1)
        eq("stopped and done ones removed", WinTimer.Count, before)
        Sleep(200)
        eq("stopped", counts.Every, ran)
        WinTimer.Set(once, -50), WinTimer.Set(once, -60000), Sleep(200)  ; setting it again restarts it with the new time
        eq("restarted", counts.Once, 1)
        WinTimer.Set(once, 0), WinTimer.Set(() => 0, 0)
        eq("stop", WinTimer.Count, before)
        ; Not run again while it is still running (like SetTimer): a slow function with a short period runs one at a time
        state := {Now: 0, Most: 0, Runs: 0}
        slow := () => (state.Now++, state.Most := Max(state.Most, state.Now), state.Runs++, Sleep(200), state.Now--)
        WinTimer.Set(slow, 30), Sleep(700), WinTimer.Set(slow, 0), Sleep(300)
        eq("no re-entry", state.Most, 1)
        TestRunner.True("WinTimers.slow one still repeats (" state.Runs ")", state.Runs >= 2)
        eq("tolerance: a tenth, at most 1 s", WinTimer.Tolerance(2000) " " WinTimer.Tolerance(-60000) " " WinTimer.Tolerance(50), "200 1000 5")
        hidden := A_DetectHiddenWindows
        DetectHiddenWindows(true)
        eq("message-only window", WinExist("ALTRun timers ahk_pid " ProcessExist()), 0)
        DetectHiddenWindows(hidden)
    }

    ; Full pinyin (#667): each character by a whole reading or its first letters, mixed, spaces left out, any reading of a polyphone;
    ; no error tolerance. Scored on a pinyin key only when its initials don't match; the characters of the run are highlighted
    static FullPinyin() {
        eq := (n, a, e) => TestRunner.Equal("FullPinyin." n, a, e)
        eq("readings: polyphone, most common first", StrReplace(Pinyin.Readings("长"), Chr(2), ","), "zhang,chang")
        eq("readings: ü is v", StrReplace(Pinyin.Readings("女"), Chr(2), ",") ~= "^nv(,|$)", 1)
        eq("readings: not Chinese", Pinyin.Readings("A") Pinyin.Readings("。"), "")
        eq("readings: traditional", InStr(Pinyin.Readings("長"), "chang") > 0, true)
        spelled := Pinyin.Spell("微 信A-1", true)
        eq("spell: spaces and punctuation left out, letters and digits as they are"
            , StrReplace(StrReplace(spelled.Text, Chr(1), "|"), Chr(2), ",") " " spelled.Count " " spelled.Firsts, "|wei|xin,shen|a|1 4 wxsa1")
        eq("spell: positions", spelled.Positions[1] "," spelled.Positions[2] "," spelled.Positions[3] "," spelled.Positions[4], "1,3,4,6")
        eq("spell: no Chinese", Pinyin.Spell("Notepad 2"), "")
        eq("pattern: letters and spaces only, at least 2", (Pinyin.Pattern("w") = "") (Pinyin.Pattern("wx1") = "") (Pinyin.Pattern("微x") = "")
            (Pinyin.Pattern("w x") != ""), "1111")
        key := FuzzyMatcher.PinyinKey("微信")
        for needle in ["weixin", "wxin", "weix", "wexin", "w xin", "wei xin"]
            eq("whole: " needle, FuzzyMatcher.ScoreKey(needle, key), 100)
        eq("initials still first", FuzzyMatcher.ScoreKey("wx", key), 100)
        eq("polyphone: another reading", FuzzyMatcher.ScoreKey("weishen", key), 100)
        for needle in ["win", "w in", "weixinx", "xinwei", "wiexin"]
            eq("no match: " needle, FuzzyMatcher.ScoreKey(needle, key), 0)
        long := FuzzyMatcher.PinyinKey("打开微信设置")
        eq("from the first character", Round(FuzzyMatcher.ScoreKey("dakaiwx", long), 1), 89.8)
        eq("from a later character", Round(FuzzyMatcher.ScoreKey("weixin", long), 2), 58.85)
        eq("a gap breaks the run", FuzzyMatcher.ScoreKey("dakaishezhi", long), 0)
        eq("no key without Chinese", FuzzyMatcher.PinyinKey("Notepad"), "")
        eq("mixed text", FuzzyMatcher.ScoreKey("qqyinyue", FuzzyMatcher.PinyinKey("QQ音乐")), 100)
        eq("a character without a reading stops a run", FuzzyMatcher.ScoreKey("aba", FuzzyMatcher.PinyinKey("阿" Chr(0x9FFF) "爸")), 0)
        ; several words, each by initials or full pinyin anywhere (scored like "st co"): "zj jia" -> 中交路建
        road := FuzzyMatcher.PinyinKey("中交路建")
        eq("words: initials + full pinyin later", Round(FuzzyMatcher.ScoreKey("zj jia", road), 2), Round(Min((FuzzyMatcher.ScoreKey("zj", road) + FuzzyMatcher.ScoreKey("jia", road)) / 2, 90) * 0.5, 2))
        eq("words: full pinyin of both", FuzzyMatcher.ScoreKey("lu zhong", road) > 0, true)
        eq("words: the run still wins", FuzzyMatcher.ScoreKey("zj lu", road) > FuzzyMatcher.ScoreKey("zj jia", road), true)
        eq("words: each must be found", FuzzyMatcher.ScoreKey("zj xin", road), 0)
        eq("words: a gap is fine with a space", FuzzyMatcher.ScoreKey("dakai shezhi", long) > 0, true)
        eq("pattern cache: inputs taken in turn keep their own pattern"
            , FuzzyMatcher.ScoreKey("weixin", key) " " FuzzyMatcher.ScoreKey("zj jia", road) " " FuzzyMatcher.ScoreKey("weixin", key) " " FuzzyMatcher.ScoreKey("wei xin", key)
            , "100 " FuzzyMatcher.ScoreKey("zj jia", road) " 100 100")
        ranges(needle, text) {
            list := ""
            for range in FuzzyMatcher.MatchRanges(needle, text)
                list .= range[1] "," range[2] " "
            return RTrim(list)
        }
        eq("highlight: the run", ranges("weixin", "打开微信设置"), "3,2")
        eq("highlight: across a space", ranges("weixin", "微 信"), "1,1 3,1")
        eq("highlight: initials as before", ranges("dkwx", "打开微信设置"), "1,4")
        eq("highlight: several words", ranges("zj jia", "中交路建"), "1,2")
        eq("highlight: several words apart", ranges("zhong jian", "中交路建"), "1,1 4,1")
    }

    static FuzzyMatcher() {
        eq := (n, a, e) => TestRunner.Equal("FuzzyMatcher." n, a, e)
        ok := (n, c) => TestRunner.True("FuzzyMatcher." n, c)
        eq("exact", FuzzyMatcher.Score("notepad", "Notepad"), 100)
        ok("prefix beats contains", FuzzyMatcher.Score("note", "Notepad") > FuzzyMatcher.Score("pad", "Notepad"))
        ok("word start", FuzzyMatcher.Score("code", "Visual Studio Code") >= 70)
        ok("initials", FuzzyMatcher.Score("vsc", "Visual Studio Code") >= 70)
        ok("camel initials", FuzzyMatcher.Score("ah", "AutoHotkey") >= 70)
        ok("multi token", FuzzyMatcher.Score("st co", "Visual Studio Code") > 0)
        ok("subsequence", FuzzyMatcher.Score("ntpd", "Notepad") > 0)
        eq("no match", FuzzyMatcher.Score("xyz", "Notepad"), 0)
        eq("no scattered match", FuzzyMatcher.Score("snip", "List Running Processes"), 0)
        ok("shorter wins", FuzzyMatcher.Score("word", "Word") > FuzzyMatcher.Score("word", "WordPad Document Editor"))
        ok("regex chars are literal", FuzzyMatcher.Score("c++", "Dev C++ Compiler") > 0)
        ok("\E is safe", FuzzyMatcher.Score("a\Eb", "xx a\Eb") >= 79)
        eq("Initials", FuzzyMatcher.Initials("Visual Studio Code"), "vsc")
        eq("Best", FuzzyMatcher.Best("wx", ["微信", "WX"]), 100)
    }

    static SearchQuery() {
        q := SearchQuery("  g hello  world ")
        TestRunner.Equal("SearchQuery.keyword", q.Keyword, "g")
        TestRunner.Equal("SearchQuery.rest", q.Rest, "hello  world")
        TestRunner.True("SearchQuery.match", q.MatchKeyword(["google", "G"], &term) && term = "hello  world")
        TestRunner.True("SearchQuery.nomatch", !q.MatchKeyword(["bd"], &term))
        q := SearchQuery(">ipconfig /all")
        TestRunner.True("SearchQuery.prefix", q.MatchPrefix(">", &term) && term = "ipconfig /all")
        q := SearchQuery("g")
        TestRunner.True("SearchQuery.keyword only", q.MatchKeyword(["g"], &term) && term = "" && !q.HasRest)
        q := SearchQuery("clip ")
        TestRunner.True("SearchQuery.keyword + space", q.MatchKeyword(["clip"], &term) && term = "" && q.HasRest)
        ; the start of a keyword not typed in full yet: at least 3 letters, no space, a longer keyword (case-insensitive)
        keyword := ""
        TestRunner.True("SearchQuery.starts keyword", SearchQuery("Scrip").StartsKeyword(["open", "script"], &keyword) && keyword = "script")
        TestRunner.True("SearchQuery.starts keyword: 3 letters", SearchQuery("scr").StartsKeyword(["script"], &keyword))
        TestRunner.True("SearchQuery.starts keyword: too short", !SearchQuery("sc").StartsKeyword(["script"], &keyword))
        TestRunner.True("SearchQuery.starts keyword: typed in full", !SearchQuery("script").StartsKeyword(["script"], &keyword))
        TestRunner.True("SearchQuery.starts keyword: after a space", !SearchQuery("scr ").StartsKeyword(["script"], &keyword))
        TestRunner.True("SearchQuery.starts keyword: not the start", !SearchQuery("ript").StartsKeyword(["script"], &keyword))
    }

    static SchemaMigration() {
        old := JSON.Parse('
        (
        {
          "Config": {"AutoStartup": 0, "HideOnLostFocus": 1, "FileMgr": "D:\\TC\\TOTALCMD64.EXE", "StruCalc": 1,
                     "IndexDir": "A_ProgramsCommon,A_StartMenu,C:\\Path\\IndexLocation", "IndexDepth": 2,
                     "ClipSendMode": 2, "Chinese": 1, "AutoSwitchDir": 1},
          "Hotkey": {"GlobalHotkey1": "~!Space", "GlobalHotkey2": "!r", "TotalCMDDir": "^g", "ExplorerDir": "^e",
                     "CondTitle": "ahk_exe RAPTW.exe", "CondHotkey": "~Mbutton", "CondAction": "PTTools",
                     "AutoDateBEHKey": "^d"},
          "UserCommand": {
            "File | C:\\Windows\\Notepad.exe": 9,
            "Dir | A_Desktop | Desktop": 99,
            "CMD | cmd.exe /k ipconfig | Check IP Address": 9,
            "URL | www.google.com | Google": 9,
            "Clip | Dear Sir,\\n\\nThanks.\\nLiming | sig": 9,
            "Func | NewCommand | New Command": 99
          },
          "PTTools": {"RebarSpanWidth": 4000},
          "DefaultCommand": {"Func | About | Help": 99}
        }
        )')
        eq := (n, a, e) => TestRunner.Equal("Migration." n, a, e)
        eq("detect", SchemaMigration.DetectVersion(old), 2)
        data := SchemaMigration.Upgrade(old, 2)
        eq("version", data["SchemaVersion"], AppSettings.CurrentVersion)
        eq("hotkey", data["General"]["Hotkey"], "!Space")
        eq("hotkey2", data["General"]["SecondaryHotkey"], "!r")
        eq("startup", data["General"]["LaunchAtLogin"], 0)
        eq("language", data["General"]["Language"], "zh-CN")
        eq("filemanager", data["General"]["FileManager"], "D:\TC\TOTALCMD64.EXE")
        eq("strucalc", data["Features"]["Calculator"]["StructuralCalc"], 1)
        eq("folders", data["Features"]["Applications"]["Folders"].Length, 2)
        eq("depth", data["Features"]["Applications"]["Depth"], 2)
        eq("pastemode", data["Features"]["Snippets"]["PasteMode"], "Type")
        eq("autoswitch", data["Extensions"]["QuickSwitch"]["AutoSwitch"], 1)
        eq("2.x jump hotkey -> Hotkey", data["Extensions"]["QuickSwitch"]["Hotkey"] "|" data["Extensions"]["AutoDate"]["Hotkey"], "^g|^d")
        eq("2.x dialogs: standard ones, as arrays", data["Extensions"]["QuickSwitch"]["StandardDialogs"] "|" data["Extensions"]["QuickSwitch"]["DialogWindows"].Length
            "|" (data["Extensions"]["AutoDate"]["RenameWindows"] is Array), "1|0|1")
        eq("2.x old hotkeys not kept", data["Extensions"]["QuickSwitch"].Has("ExplorerHotkey") || data["Extensions"]["QuickSwitch"].Has("TotalCmdHotkey"), false)
        eq("2.x PT Tools inputs not kept (a script with its own ini now)", data["Extensions"].Has("PTTools"), false)
        eq("hotkeys", data["Hotkeys"].Length, 1)
        eq("hotkey action", data["Hotkeys"][1]["Action"], "PTTools")
        eq("commands", data["CustomCommands"].Length, 4)                    ; Func isn't migrated
        commands := Map()
        for command in data["CustomCommands"]
            commands[command["Title"]] := command
        eq("cmd split target", commands["Check IP Address"]["Target"], "cmd.exe")
        eq("cmd split args", commands["Check IP Address"]["Arguments"], "/k ipconfig")
        eq("dir type", commands["Desktop"]["Type"], "Folder")
        eq("url type", commands["Google"]["Type"], "Url")
        eq("file title", commands["Notepad"]["Type"], "File")
        eq("snippets", data["Snippets"].Length, 1)
        eq("snippet text", data["Snippets"][1]["Text"], "Dear Sir,`r`n`r`nThanks.`r`nLiming")
        eq("snippet keyword", data["Snippets"][1]["Keyword"], "sig")
        eq("current detect", SchemaMigration.DetectVersion(data), AppSettings.CurrentVersion)
        eq("files not in default results", data["Features"]["FileSearch"]["InDefaultResults"], 0)
        v3 := Map("SchemaVersion", 3, "Features", Map("FileSearch", Map("InDefaultResults", 1, "MaxResults", 50)))
        v4 := SchemaMigration.Upgrade(v3, 3)
        eq("3->4 default results off", v4["Features"]["FileSearch"]["InDefaultResults"], 0)
        eq("3->4 keeps other settings", v4["Features"]["FileSearch"]["MaxResults"], 50)
        eq("3->4 upgraded to current", v4["SchemaVersion"], AppSettings.CurrentVersion)
        eq("3->4 without section", SchemaMigration.Upgrade(Map("SchemaVersion", 3), 3)["SchemaVersion"], AppSettings.CurrentVersion)
        ; 4 -> 5: snippet paste mode Clipboard (the old default) -> Auto; Type stays
        v5 := SchemaMigration.Upgrade(Map("SchemaVersion", 4, "Features", Map("Snippets", Map("PasteMode", "Clipboard", "PasteDelay", 500))), 4)
        eq("4->5 clipboard -> auto", v5["Features"]["Snippets"]["PasteMode"], "Auto")
        eq("4->5 keeps other settings", v5["Features"]["Snippets"]["PasteDelay"], 500)
        eq("4->5 on to the current version", v5["SchemaVersion"], AppSettings.CurrentVersion)
        eq("4->5 type stays", SchemaMigration.Upgrade(Map("SchemaVersion", 4, "Features", Map("Snippets", Map("PasteMode", "Type"))), 4)["Features"]["Snippets"]["PasteMode"], "Type")
        eq("4->5 without section", InStr(JSON.Stringify(SchemaMigration.Upgrade(Map("SchemaVersion", 4), 4)), "PasteMode"), 0)
        ; 4 -> 5: windows / keywords added to the defaults later are added for old users too (only what is missing; the user's own stay; emptied lists are left alone); small cleanups
        defaults := AppSettings.Defaults()
        old := Map("SchemaVersion", 4
            , "Features", Map("FileSearch", Map("Keywords", ["open", "find"]), "Calculator", Map("BarSizes", ["13", "16", " 20 ", 25, "abc"]))
            , "Extensions", Map("AutoDate", Map("RenameWindows", "ahk_class CabinetWClass,ahk_class Progman,ahk_class WorkerW,ahk_class #32770,ahk_class TTOTAL_CMD"
                                              , "AppendWindows", "ahk_class TCmtEditForm,ahk_exe Notepad4.exe")
                              , "QuickSwitch", Map("ExcludeWindows", "ahk_class SysListView32, ahk_exe Explorer.exe"))
            , "Hotkeys", [Map("Key", "~MButton", "Action", "PTTools", "WinTitle", "ahk_exe RAPTW.exe"), Map("Key", "F1", "Action", "About", "WinTitle", "ALTRun")])
        v5 := SchemaMigration.Upgrade(old, 4)
        eq("4->5 keywords: file added", TextTools.JoinList(v5["Features"]["FileSearch"]["Keywords"], ","), "open,find,file")
        eq("4->5 keywords = new default", TextTools.JoinList(v5["Features"]["FileSearch"]["Keywords"], ","), TextTools.JoinList(defaults["Features"]["FileSearch"]["Keywords"], ","))
        eq("4->5 rename windows: TC dialogs added", TextTools.JoinList(v5["Extensions"]["AutoDate"]["RenameWindows"], ",")
            , "ahk_class CabinetWClass,ahk_class Progman,ahk_class WorkerW,ahk_class #32770,ahk_class TTOTAL_CMD,ahk_class TSTDTREEDLG,ahk_class TCOMBOINPUT")
        eq("4->5 rename windows = new default", TextTools.JoinList(v5["Extensions"]["AutoDate"]["RenameWindows"], ","), TextTools.JoinList(defaults["Extensions"]["AutoDate"]["RenameWindows"], ","))
        eq("4->5 append windows = new default", TextTools.JoinList(v5["Extensions"]["AutoDate"]["AppendWindows"], ","), TextTools.JoinList(defaults["Extensions"]["AutoDate"]["AppendWindows"], ","))
        eq("4->5 exclude windows: 7-Zip added and removed again by 7->8 (#609), TC not (its Open dialogs are real ones)", TextTools.JoinList(v5["Extensions"]["QuickSwitch"]["ExcludeWindows"], ","), "ahk_class SysListView32,ahk_exe Explorer.exe")
        eq("4->5 old F1 hotkey removed, others kept", v5["Hotkeys"].Length "|" v5["Hotkeys"][1]["Key"], "1|~MButton")
        sizes := v5["Features"]["Calculator"]["BarSizes"]
        eq("4->5 bar sizes as numbers", (sizes[1] is Integer) "|" sizes[1] "|" sizes[3] "|" (sizes[3] is Integer) "|" sizes[4] "|" sizes[5], "1|13|20|1|25|abc")
        custom := Map("SchemaVersion", 4
            , "Features", Map("FileSearch", Map("Keywords", ["open", "FILE"])), "Extensions", Map("AutoDate", Map("RenameWindows", "ahk_exe foo.exe, AHK_CLASS tstdtreedlg"
                , "AppendWindows", "ahk_exe bar.exe"), "QuickSwitch", Map("ExcludeWindows", "")))
        v5 := SchemaMigration.Upgrade(custom, 4)
        eq("4->5 keywords: no duplicate file", TextTools.JoinList(v5["Features"]["FileSearch"]["Keywords"], ","), "open,FILE")
        eq("4->5 custom windows kept, only missing added", TextTools.JoinList(v5["Extensions"]["AutoDate"]["RenameWindows"], ","), "ahk_exe foo.exe,AHK_CLASS tstdtreedlg,ahk_class TCOMBOINPUT")
        eq("4->5 custom append windows untouched", TextTools.JoinList(v5["Extensions"]["AutoDate"]["AppendWindows"], ","), "ahk_exe bar.exe")
        eq("4->5 emptied list stays empty", TextTools.JoinList(v5["Extensions"]["QuickSwitch"]["ExcludeWindows"], ","), "")
        eq("4->5 missing sections not created", SchemaMigration.Upgrade(Map("SchemaVersion", 4), 4).Count, 1)
        ; 5 -> 6: one format for lists (arrays), StandardDialogs, hotkeys renamed, unused keys removed (#176)
        v5 := Map("SchemaVersion", 5
            , "Appearance", Map("Theme", "DarkCompact", "Density", "Comfortable")
            , "Features", Map("Snippets", Map("ExpandExclude", "ahk_exe mstsc.exe,  ahk_exe KeePass.exe ,")
                , "Applications", Map("RefreshMinutes", 120, "Depth", 3)
                , "FileSearch", Map("ScopeExclude", SchemaMigration.OldScopeExclude))
            , "Extensions", Map("QuickSwitch", Map("TotalCmdHotkey", "^!g", "ExplorerHotkey", "^e", "DialogWindows", "ahk_class #32770, ahk_class Qt5QWindowIcon"
                    , "ExcludeWindows", "ahk_exe 7zG.exe", "AutoSwitchExclude", "")
                , "AutoDate", Map("RenameHotkey", "^!d", "AppendHotkey", "^d", "RenameWindows", "ahk_class CabinetWClass", "AppendWindows", "ahk_exe a.exe, ahk_exe b.exe")))
        v6 := SchemaMigration.Upgrade(v5, 5)
        quick := v6["Extensions"]["QuickSwitch"], dates := v6["Extensions"]["AutoDate"]
        eq("5->current version", v6["SchemaVersion"], AppSettings.CurrentVersion)
        eq("5->6 jump hotkey renamed", quick["Hotkey"] "|" quick.Has("TotalCmdHotkey") "|" quick.Has("ExplorerHotkey"), "^!g|0|0")
        eq("5->6 date hotkey renamed", dates["Hotkey"] "|" dates.Has("RenameHotkey") "|" dates.Has("AppendHotkey"), "^!d|0|0")
        eq("5->6 standard dialogs split out", quick["StandardDialogs"] "|" TextTools.JoinList(quick["DialogWindows"], ","), "1|ahk_class Qt5QWindowIcon")
        eq("5->6 window lists as arrays", (quick["ExcludeWindows"] is Array) "|" quick["ExcludeWindows"].Length "|" quick["AutoSwitchExclude"].Length "|" TextTools.JoinList(dates["RenameWindows"], ",") "|" TextTools.JoinList(dates["AppendWindows"], ",")
            , "1|0|0|ahk_class CabinetWClass|ahk_exe a.exe,ahk_exe b.exe")                 ; 7-Zip removed by 7->8
        eq("5->6 snippet exclusions as an array", TextTools.JoinList(v6["Features"]["Snippets"]["ExpandExclude"], ","), "ahk_exe mstsc.exe,ahk_exe KeePass.exe," TextTools.JoinList(SchemaMigration.AddedExpandExclude, ","))
        eq("5->6 unused refresh removed", v6["Features"]["Applications"].Has("RefreshMinutes") "|" v6["Features"]["Applications"]["Depth"], "0|3")
        eq("5->6 old scope exclude -> new default", v6["Features"]["FileSearch"]["ScopeExclude"], defaults["Features"]["FileSearch"]["ScopeExclude"])
        eq("5->6 compact theme -> theme at normal density", v6["Appearance"]["Theme"] "|" v6["Appearance"]["Density"], "Dark|Normal")
        custom := Map("SchemaVersion", 5, "Appearance", Map("Theme", "LightCompact"), "Features", Map("FileSearch", Map("ScopeExclude", "i)\(build)(\|$)"))
            , "Extensions", Map("QuickSwitch", Map("Hotkey", "^h", "TotalCmdHotkey", "^g", "DialogWindows", "ahk_class Qt5QWindowIcon", "ExcludeWindows", ["ahk_exe x.exe"])))
        v6 := SchemaMigration.Upgrade(custom, 5)
        quick := v6["Extensions"]["QuickSwitch"]
        eq("5->6 new name already there wins", quick["Hotkey"] "|" quick.Has("TotalCmdHotkey"), "^h|0")
        eq("5->6 no standard dialogs", quick["StandardDialogs"] "|" TextTools.JoinList(quick["DialogWindows"], ","), "0|ahk_class Qt5QWindowIcon")
        eq("5->6 arrays left alone", TextTools.JoinList(quick["ExcludeWindows"], ","), "ahk_exe x.exe")
        eq("5->6 custom scope exclude kept", v6["Features"]["FileSearch"]["ScopeExclude"], "i)\(build)(\|$)")
        eq("5->6 compact theme without density", v6["Appearance"]["Theme"] "|" v6["Appearance"]["Density"], "Light|Normal")
        eq("5->6 other theme left alone", SchemaMigration.Upgrade(Map("SchemaVersion", 5, "Appearance", Map("Theme", "Midnight", "Density", "Comfortable")), 5)["Appearance"]["Density"], "Comfortable")
        eq("5->6 missing sections not created", SchemaMigration.Upgrade(Map("SchemaVersion", 5), 5).Count, 1)
        for setting in ["Extensions.QuickSwitch.DialogWindows", "Extensions.QuickSwitch.ExcludeWindows", "Extensions.QuickSwitch.AutoSwitchExclude", "Extensions.QuickSwitch.AddressBarDialogs"
                   , "Extensions.AutoDate.RenameWindows", "Extensions.AutoDate.AppendWindows", "Features.Snippets.ExpandExclude"]
            eq("defaults: " setting " is an array", PreferencesWindow.GetPath(defaults, setting) is Array, true)
        TestRunner.True("Migration.defaults filled", !AppSettings._MergeDefaults(data, AppSettings.Defaults()))
        TestRunner.True("Migration.no downgrade", SchemaMigration.Upgrade(Map("SchemaVersion", AppSettings.CurrentVersion), AppSettings.CurrentVersion)["SchemaVersion"] = AppSettings.CurrentVersion)
    }

    static SettingsRanges() {
        eq := (n, a, e) => TestRunner.Equal("SettingsRanges." n, a, e)
        data := AppSettings.Defaults()
        eq("defaults are in range", AppSettings.ClampNumbers(data), false)
        data["Appearance"]["Width"] := 50, data["Appearance"]["VisibleRows"] := 40, data["Appearance"]["Position"]["X"] := -5
        data["Features"]["Clipboard"]["MaxItems"] := 0, data["Features"]["FileSearch"]["MaxResults"] := "abc"
        data["Keyboard"]["HistorySize"] := "45", data["Features"]["Snippets"]["PasteDelay"] := 250.6, data["Window"]["RecentCount"] := Map()
        eq("changed", AppSettings.ClampNumbers(data), true)
        eq("raised / lowered to the range", data["Appearance"]["Width"] "|" data["Appearance"]["VisibleRows"] "|" data["Appearance"]["Position"]["X"] "|" data["Features"]["Clipboard"]["MaxItems"], "450|9|0|1")
        eq("not a number -> default", data["Features"]["FileSearch"]["MaxResults"] "|" data["Window"]["RecentCount"], "30|5")
        eq("text and decimals -> whole numbers", Type(data["Keyboard"]["HistorySize"]) "|" data["Keyboard"]["HistorySize"] "|" data["Features"]["Snippets"]["PasteDelay"], "Integer|45|251")
        eq("second pass changes nothing", AppSettings.ClampNumbers(data), false)
        eq("missing sections skipped", AppSettings.ClampNumbers(Map("General", "broken", "Appearance", Map("Position", 5))), false)
        defaults := AppSettings.Defaults()
        for range in AppSettings.NumberRanges
            eq("default " range[1] "." range[2] " exists", PreferencesWindow.GetPath(defaults, range[1] "." range[2]) is Integer, true)
        widthLow := "missing"                                               ; found by its key, so a range added before it doesn't move it
        for range in AppSettings.NumberRanges
            if (range[1] = "Appearance" && range[2] = "Width")
                widthLow := range[3]
        eq("width low end = MinWindowWidth", widthLow, PreferencesWindow.MinWindowWidth)

        ; The show hotkey may be empty only while the second hotkey or double-tap shows ALTRun (#521)
        show := (hotkey, second, tap) => Map("General", Map("Hotkey", hotkey, "SecondaryHotkey", second, "DoubleTap", tap))
        savedEnabled := Logger.Enabled, Logger.Enabled := false                 ; no warning in the log from the cases below
        try {
            data := show("", "", "")
            eq("show hotkey: none of the three -> Alt+Space", AppSettings.EnsureShowHotkey(data) "|" data["General"]["Hotkey"], "1|!Space")
            data := show("", "!r", "")
            eq("show hotkey: empty with a second hotkey", AppSettings.EnsureShowHotkey(data) "|" data["General"]["Hotkey"], "0|")
            data := show("", "", "Ctrl")
            eq("show hotkey: empty with double-tap", AppSettings.EnsureShowHotkey(data) "|" data["General"]["Hotkey"], "0|")
            data := show("^#a", "", "")
            eq("show hotkey: a hotkey of its own stays", AppSettings.EnsureShowHotkey(data) "|" data["General"]["Hotkey"], "0|^#a")
            eq("show hotkey: no General section", AppSettings.EnsureShowHotkey(Map()), false)
            eq("show hotkey: defaults unchanged", AppSettings.EnsureShowHotkey(AppSettings.Defaults()), false)
        } finally
            Logger.Enabled := savedEnabled
    }

    static Calculator() {
        eq := (n, a, e) => TestRunner.Equal("Calculator." n, a, e)
        eq("basic", CalculatorProvider.Search(SearchQuery("12*(3+4)"))[1].Title, "84")
        eq("prefix =", CalculatorProvider.Search(SearchQuery("=2^10"))[1].Title, "1,024")
        eq("decimal", CalculatorProvider.Search(SearchQuery("10/4"))[1].Title, "2.5")
        eq("not math", CalculatorProvider.Search(SearchQuery("notepad")).Length, 0)
        title := (text) => (r := CalculatorProvider.Search(SearchQuery(text))).Length ? r[1].Title : "(none)"
        eq("two decimals", title("113.6+296.6+87.7+143.6+132.9"), "774.4")
        eq("0.1+0.2", title("0.1+0.2"), "0.3")
        ; At most Decimals decimals (10 by default; it was always 2, #1005: 1.21222/1.211111 showed 1), at most 15 significant digits
        eq("round 10/3", title("10/3"), "3.3333333333")
        eq("round 2/3", title("2/3"), "0.6666666667")
        eq("#1005: differs after two decimals", title("1.21222/1.211111"), "1.0009156882")
        eq("15 significant digits", title("1000000/3") " " title("10^15/3") " " title("10^16/3"), "333,333.333333333 333,333,333,333,333 3,333,333,333,333,334")
        fmt := (value, decimals) => CalculatorProvider.Format(value, decimals)
        eq("2 decimals", fmt(10/3, 2) " " fmt(2/3, 2) " " fmt(1.21222/1.211111, 2) " " fmt(0.004, 2) " " fmt(-0.001, 2), "3.33 0.67 1 0.004 -0.001")
        eq("0 decimals", fmt(2.5, 0) " " fmt(1234.56, 0) " " fmt(0.3, 0) " " fmt(-0.4, 0), "3 1,235 0.3 -0.4")
        eq("too small for 10: first significant digit and one more", fmt(0.00000000001234, 10) " " fmt(1e-30, 10), "0.000000000012 0")
        decimals := "", saved := AppSettings.Feature("Calculator").Has("Decimals") ? AppSettings.Feature("Calculator")["Decimals"] : 10
        try {
            for setting in [3, 0, 99, -1, "x"]
                AppSettings.Feature("Calculator")["Decimals"] := setting, decimals .= (A_Index > 1 ? " " : "") CalculatorProvider.Decimals() ":" title("10/3")
        } finally
            AppSettings.Feature("Calculator")["Decimals"] := saved
        eq("the setting (0-15; not a number: 10)", decimals, "3:3.333 0:3 15:3.33333333333333 0:3 10:3.3333333333")
        eq("default", AppSettings.Defaults()["Features"]["Calculator"]["Decimals"], 10)
        eq("small", title("0.001*4"), "0.004")
        eq("negative", title("-1234.5*2"), "-2,469")
        eq("big", title("100000^4"), "100,000,000,000,000,000,000")
        eq("same operands", title("1*2+11*2"), "24")
        eq("same operands 2", title("2*3+12*3"), "42")
        eq("precedence", title("2+3*4-6/2"), "11")
        eq("left assoc", title("10-2-3"), "5")
        eq("nested parens", title("2*(3+(4-1))"), "12")
        eq("power right assoc", title("2^3^2"), "512")
        eq("power **", title("2**10"), "1,024")
        eq("negative power", title("2^-2"), "0.25")
        eq("sign before power", title("-2^2"), "-4")
        eq("divide by zero", title("5/0"), "(none)")
        eq("incomplete", title("1+"), "(none)")
        eq("unclosed", title("(1+2"), "(none)")
        eq("extra )", title("(1+2))"), "(none)")
        eq("two dots", title("1..2+1"), "(none)")
        eq("× without =", title("3×4"), "12")
        eq("÷ without =", title("8÷2"), "4")
        eq("× with parens", title("2×(3+4)"), "14")
        eq("letter x is not times", title("1920x1080"), "(none)")
        TestRunner.True("Calculator.looks ×", Calc.Looks("3×4") && Calc.Looks("8 ÷ 2") && !Calc.Looks("1920x1080"))
        eq("selected 2×(3+4)÷7", SelectionActions._TextItem("2×(3+4)÷7").Actions[1].Title, "= 2")
        TestRunner.True("Calculator.eval full precision", Abs(Calc.Eval("10/3") - 3.3333333333333335) < 1e-12)
        options := AppSettings.Feature("Calculator"), saved := Map()
        for key in ["StructuralCalc", "RebarCover", "MaxBarSpacing", "BarSizes", "BarPrefix"]
            saved[key] := options[key]
        options["StructuralCalc"] := 1
        rows := CalculatorProvider.Search(SearchQuery("300*2"))
        eq("structural rows", rows.Length, 3)
        eq("structural: beam (defaults)", rows[2].Title, I18n.T("Calc.BeamWidth", "600", 3, 260))
        eq("structural: As (defaults)", rows[3].Title, I18n.T("Calc.RebarArea", "600", "5H13  3H16  2H20  2H25  1H32"))
        options["RebarCover"] := 50, options["MaxBarSpacing"] := 150, options["BarSizes"] := ["10", "12"], options["BarPrefix"] := "T"
        rows := CalculatorProvider.Search(SearchQuery("300*2"))
        eq("structural: beam (settings)", rows[2].Title, I18n.T("Calc.BeamWidth", "600", 5, 125))
        eq("structural: As (settings)", rows[3].Title, I18n.T("Calc.RebarArea", "600", "8T10  6T12"))
        eq("structural: below 2 x edge", CalculatorProvider.Search(SearchQuery("50*2")).Length, 1)
        options["RebarCover"] := "abc", options["MaxBarSpacing"] := 0, options["BarSizes"] := ["x", 16]
        rows := CalculatorProvider.Search(SearchQuery("300*2"))
        eq("structural: invalid values use defaults", rows[2].Title "|" rows[3].Title, I18n.T("Calc.BeamWidth", "600", 3, 260) "|" I18n.T("Calc.RebarArea", "600", "3T16"))
        for key, value in saved
            options[key] := value
    }

    ; Amounts in Chinese uppercase (RMB, #914): the rules for amounts in words (a 0 between digits is one 零, also across 万 / 亿;
    ; 整 only without fen; below 1 yuan no 零元), "123.22 大写" / "v123.22", and the row under calculation results when it is on
    static CalculatorRmb() {
        eq := (n, a, e) => TestRunner.Equal("CalculatorRmb." n, a, e)
        for pair in [["0", "零元整"], ["0.00", "零元整"], ["0.05", "伍分"], ["0.5", "伍角整"], ["0.50", "伍角整"], ["0.56", "伍角陆分"]
                , ["1", "壹元整"], ["1.05", "壹元零伍分"], ["1.2", "壹元贰角整"], ["1.20", "壹元贰角整"], ["10", "壹拾元整"], ["15", "壹拾伍元整"]
                , ["101", "壹佰零壹元整"], ["110", "壹佰壹拾元整"], ["1001", "壹仟零壹元整"], ["1010", "壹仟零壹拾元整"]
                , ["123.22", "壹佰贰拾叁元贰角贰分"], ["325.04", "叁佰贰拾伍元零肆分"], ["1409.50", "壹仟肆佰零玖元伍角整"]
                , ["1680.32", "壹仟陆佰捌拾元叁角贰分"], ["6007.14", "陆仟零柒元壹角肆分"], ["100000", "壹拾万元整"]
                , ["100500", "壹拾万零伍佰元整"], ["107000.53", "壹拾万零柒仟元伍角叁分"], ["10001000", "壹仟万零壹仟元整"]
                , ["20005000", "贰仟万零伍仟元整"], ["10100000", "壹仟零壹拾万元整"], ["100000000", "壹亿元整"], ["100000001", "壹亿零壹元整"]
                , ["110000000", "壹亿壹仟万元整"], ["1000010000", "壹拾亿零壹万元整"], ["1000000100", "壹拾亿零壹佰元整"]
                , ["999999999999.99", "玖仟玖佰玖拾玖亿玖仟玖佰玖拾玖万玖仟玖佰玖拾玖元玖角玖分"], ["007", "柒元整"]]
            eq("upper " pair[1], RmbAmount.Upper(pair[1]), pair[2])
        for bad in ["", "-5", "1.234", "1,000", "1000000000000", ".5", "5.", "1e3", "1.2.3"]
            eq("upper not an amount: " bad, RmbAmount.Upper(bad), "")
        for pair in [[10 / 3, "3.33"], [2 / 3, "0.67"], [1200 * 3, "3600"], [0.125, "0.13"], [0, "0"], [-1, ""], [0.001, ""], [1e12, ""]
                , [999999999999.99, "999999999999.99"]]
            eq("from value " pair[1], RmbAmount.FromValue(pair[1]), pair[2])
        parse := (text) => ((p := RmbAmount.Parse(text)).Error != "") ? "!" p.Error : p.Amount
        for pair in [["123.22", "123.22"], ["¥1,000.5", "1000.5"], ["￥ 12", "12"], ["1,234,567", "1234567"], ["00.5", "0.5"]
                , ["1.234", "!Decimals"], ["1234567890123", "!TooBig"], ["1,00", "!Format"], ["12,3456", "!Format"], ["1.2.3", "!Format"], ["", "!Format"]]
            eq("parse " pair[1], parse(pair[1]), pair[2])

        options := AppSettings.Feature("Calculator"), saved := [options["RmbUppercase"], options["StructuralCalc"], options["History"]]
        try {
            options["RmbUppercase"] := 0, options["StructuralCalc"] := 0, options["History"] := 0
            titles(text) {
                list := ""
                for item in CalculatorProvider.Search(SearchQuery(text))
                    list .= (list = "" ? "" : "|") item.Title
                return list
            }
            ; typed forms, with the setting off too
            eq("大写", titles("123.22 大写"), "壹佰贰拾叁元贰角贰分")
            eq("大寫, ¥ and separators", titles("¥1,000.50大寫"), "壹仟元伍角整")
            eq("v form", titles("v10001000"), "壹仟万零壹仟元整")
            eq("V form", titles("V0.05"), "伍分")
            row := CalculatorProvider.Search(SearchQuery("v1234.5"))[1]
            eq("Enter copies the uppercase text", row.Arg "|" row.Kind, "壹仟贰佰叁拾肆元伍角整|text")
            eq("subtitle: the amount", row.Subtitle, I18n.T("Calc.Rmb") " · ¥1,234.5")
            eq("v form: not an amount, no row", titles("v1.2.3") "|" titles("v1.234") "|" titles("v 12") "|" titles("vx12"), "|||")
            for pair in [["1.234 大写", "Decimals"], ["1234567890123 大写", "TooBig"], ["1,00 大写", "Format"]] {
                rows := CalculatorProvider.Search(SearchQuery(pair[1]))
                eq("大写 hint " pair[2], (rows.Length = 1) ? rows[1].Subtitle "|" rows[1].Valid : "rows " rows.Length, I18n.T("Calc.Rmb." pair[2]) "|0")
            }
            eq("rmb is still a currency", CalculatorProvider._Amount("100 usd to rmb").Length, 0)
            ; under calculation results when on
            eq("off: no row under a result", titles("1200*3+450.5"), "4,050.5")
            options["RmbUppercase"] := 1
            eq("on: below the result", titles("1200*3+450.5"), "4,050.5|肆仟零伍拾元伍角整")
            eq("on: rounded to fen", titles("10/3"), "3.3333333333|叁元叁角叁分")
            eq("on: = with one number", titles("=123.22"), "123.22|壹佰贰拾叁元贰角贰分")
            eq("on: negative, none", titles("1-3"), "-2")
            eq("on: a plain number isn't a calculation", titles("2024"), "")
            eq("on: not for units, bases, dates", titles("10 km in m") "|" titles("255 in hex"), "10,000 m|FF")
            options["StructuralCalc"] := 1
            rows := CalculatorProvider.Search(SearchQuery("300*2"))
            eq("on: before the structural rows", rows.Length " " rows[2].Title " " (rows[2].Score >= rows[3].Score), "4 陆佰元整 1")
            sorted := ProviderRegistry.SortByScore(rows)
            eq("on: sorted, still second", sorted[2].Title, "陆佰元整")
        } finally {
            options["RmbUppercase"] := saved[1], options["StructuralCalc"] := saved[2], options["History"] := saved[3]
        }
    }

    ; Calculation history (#583): remembered when a result is used, listed below results and with "=" alone; Ctrl+Del / Clear
    static CalculatorHistory() {
        eq := (n, a, e) => TestRunner.Equal("CalculatorHistory." n, a, e)
        options := AppSettings.Feature("Calculator"), saved := Map()
        for key in ["History", "HistoryCount", "StructuralCalc"]
            saved[key] := options[key]
        testFile := A_Temp "\ALTRun-calc-history-test.json"
        try FileDelete(testFile)
        CalculatorProvider.HistoryFile := testFile, CalculatorProvider._history := ""
        savedProviders := ProviderRegistry.Providers, ProviderRegistry.Providers := [CalculatorProvider]   ; Ctrl+Del finds the provider by Id
        try {
            use(text, row := 1) {                                           ; like Enter on a row in the search window
                item := CalculatorProvider.Search(SearchQuery(text))[row]
                item.Provider := CalculatorProvider.Id
                CalculatorProvider.Remember(item)
                return item
            }
            titles(text) {
                list := ""
                for item in CalculatorProvider.Search(SearchQuery(text))
                    list .= (list = "" ? "" : "|") item.Title
                return list
            }
            options["StructuralCalc"] := 0, options["History"] := 0, options["HistoryCount"] := 3
            use("1+1")
            eq("off: nothing remembered", CalculatorProvider.History().Length, 0)
            eq("off: = lists nothing", CalculatorProvider.Search(SearchQuery("=")).Length, 0)
            options["History"] := 1
            for text in ["1+1", "2*3", "=5", "-7", "10 km in mi", "0xff", "2 * 3", "3×4", "=1,000*2"]
                use(text)
            eq("only calculations, same one once", titles("="), "1,000*2 = 2,000|3×4 = 12|2 * 3 = 6|1+1 = 2")
            eq("below a result: newest 3 without itself", titles("2*3"), "6|1,000*2 = 2,000|3×4 = 12|1+1 = 2")
            options["HistoryCount"] := 1
            eq("count from the settings", titles("9-1"), "8|1,000*2 = 2,000")
            eq("not below conversions", CalculatorProvider.Search(SearchQuery("0xff")).Length, 3)
            rows := CalculatorProvider.Search(SearchQuery("="))
            eq("row: Enter copies the result", rows[1].Kind "|" rows[1].Arg, "text|2,000")
            eq("row: Tab puts the calculation back", rows[1].AutoComplete "|" rows[2].AutoComplete, "=1,000*2|3×4")
            TestRunner.True("CalculatorHistory.row: below the result rows", rows[1].Score < 198 && rows[2].Score < rows[1].Score)
            eq("row: not learned, not in Recent", rows[1].Uid "|" IsObject(RecentProvider.Snapshot(rows[1])), "|0")
            ; Copy Calculation (#583): "expression = result" for a real calculation, on the result and on history rows
            calcAction := (item) => item.Actions.Length ? item.Actions[1].Title "|" item.Actions[1].Subtitle : "(none)"
            eq("copy calculation: result", calcAction(CalculatorProvider.Search(SearchQuery("3×4"))[1]), I18n.T("Action.CopyCalculation") "|3×4 = 12")
            eq("copy calculation: history row", calcAction(rows[1]), I18n.T("Action.CopyCalculation") "|1,000*2 = 2,000")
            eq("copy calculation: not for a plain number", calcAction(CalculatorProvider.Search(SearchQuery("=5"))[1]), "(none)")
            savedClip := ClipboardAll()
            try {
                CalculatorProvider.Search(SearchQuery("2*3"))[1].Actions[1].OnRun.Call()
                eq("copy calculation: the clipboard", A_Clipboard, "2*3 = 6")
            } finally
                A_Clipboard := savedClip
            rows[3].Provider := CalculatorProvider.Id
            CalculatorProvider.Remember(rows[3])                            ; Enter on a history row: back to the top
            eq("used row moves up", titles("="), "2 * 3 = 6|1,000*2 = 2,000|3×4 = 12|1+1 = 2")
            row := CalculatorProvider.Search(SearchQuery("="))[2]
            row.Provider := CalculatorProvider.Id
            TestRunner.True("CalculatorHistory.Ctrl+Del offered", ResultActions.CanDelete(row) && !ResultActions.CanDelete(CalculatorProvider.Search(SearchQuery("1+2"))[1]))
            ResultActions.DeleteItem(row)
            eq("deleted", titles("="), "2 * 3 = 6|3×4 = 12|1+1 = 2")
            CalculatorProvider._history := ""                               ; read back from the file
            eq("saved and loaded", titles("="), "2 * 3 = 6|3×4 = 12|1+1 = 2")
            Loop 60
                use(A_Index "+1")
            eq("at most HistoryKeep", CalculatorProvider.History().Length, CalculatorProvider.HistoryKeep)
            eq("cleared", CalculatorProvider.ClearHistory() "|" CalculatorProvider.Search(SearchQuery("=")).Length, CalculatorProvider.HistoryKeep "|0")
            FileDelete(testFile), FileAppend("{not json", testFile, "UTF-8"), CalculatorProvider._history := ""
            eq("bad file: empty, kept as .bad", CalculatorProvider.History().Length "|" (FileExist(testFile ".bad") != ""), "0|1")
        } finally {
            for key, value in saved
                options[key] := value
            CalculatorProvider.HistoryFile := "", CalculatorProvider._history := "", ProviderRegistry.Providers := savedProviders
            for leftover in [testFile, testFile ".bad"]
                try FileDelete(leftover)
        }
    }

    ; Simplified <-> Traditional (Lib\Kanji.ahk with Resources\Kanji.txt)
    static Chinese() {
        eq := (n, a, e) => TestRunner.Equal("Chinese." n, a, e)
        eq("to simplified", Kanji.ToSimplified("請於週五前發送報價單給臺灣客戶, 以後複核後續傳真"), "请于周五前发送报价单给台湾客户, 以后复核后续传真")
        eq("several to one", Kanji.ToSimplified("發頭髮 裏面麵條 乾淨幹部 復複 歷曆 盡儘 係繫 製 鬆 穀 隻 鍾鐘 什麼"), "发头发 里面面条 干净干部 复复 历历 尽尽 系系 制 松 谷 只 钟钟 什么")
        eq("words that stay", Kanji.ToSimplified("乾隆年間, 乾坤, 瞭望, 瞭解"), "乾隆年间, 乾坤, 瞭望, 了解")
        eq("著 or 着", Kanji.ToSimplified("看著, 隨著, 接著說, 意味著, 著急, 著手; 著名, 著作, 著者, 名著, 顯著, 土著, 著書立說, 金庸 著"), "看着, 随着, 接着说, 意味着, 着急, 着手; 著名, 著作, 著者, 名著, 显著, 土著, 著书立说, 金庸 著")
        eq("simplified stays", Kanji.ToSimplified("皇后以后, 系统 A1"), "皇后以后, 系统 A1")
        eq("to traditional", Kanji.ToTraditional("传送报价单, 树木上涨"), "傳送報價單, 樹木上漲")
        eq("one-way words aren't used to traditional", Kanji.ToTraditional("皇后, 制度, 系列, 山峰"), "皇后, 制度, 系列, 山峰")
        eq("empty", Kanji.ToSimplified("") Kanji.ToTraditional(""), "")
        bad := "", seen := Map(), seen.CaseSense := true
        for word in StrSplit(FileRead(Kanji.DataFile, "UTF-8"), " ") {      ; each Traditional character once, no other kind of word
            if !(StrLen(word) = 2 || (StrLen(word) = 3 && SubStr(word, 2, 1) = "<")) || seen.Has(SubStr(word, -1))
                bad .= word " "
            seen[SubStr(word, -1)] := true
        }
        eq("the table's words", bad, "")
        TestRunner.True("Chinese.table read (" seen.Count ")", seen.Count > 2400)
    }

    static TextTools() {
        eq := (n, a, e) => TestRunner.Equal("TextTools." n, a, e)
        eq("sort", TextTools.SortLines("b`r`na`r`nc"), "a`r`nb`r`nc")
        eq("sort desc", TextTools.SortLines("b`na`nc", true), "c`r`nb`r`na")
        eq("dedupe", TextTools.DedupeLines("a`nb`na`nc"), "a`r`nb`r`nc")
        eq("blank", TextTools.RemoveBlankLines("a`n`n  `nb"), "a`r`nb")
        eq("trim", TextTools.TrimLines("  a `n`tb"), "a`r`nb")
        eq("reverse", TextTools.Reverse("abc"), "cba")
        emoji := Chr(0x1F600)                                               ; two UTF-16 units (#653)
        eq("reverse emoji", TextTools.Reverse("a" emoji "b"), "b" emoji "a")
        ; MatchLong (the text by reference): the same as Match, also for a text starting or ending with half a pair (#653)
        for text in ["xx ab ab", Chr(0xDE00) "ab", "xab" Chr(0xD83D)] {
            long := text, m1 := "", m2 := ""
            eq("match long " A_Index, TextTools.MatchLong(&long, "ab", &m1, 2) "|" m1[0], TextTools.Match(text, "ab", &m2, 2) "|" m2[0])
        }
        eq("char at pair", TextTools.CharAt("a" emoji, 2), emoji)
        eq("char at plain", TextTools.CharAt("ab", 2), "b")
        eq("head keeps pair", TextTools.Head("ab" emoji, 4), "ab" emoji)
        eq("head drops half", TextTools.Head("ab" emoji "c", 3), "ab")
        eq("head short", TextTools.Head("ab", 5), "ab")
        TestRunner.True("TextTools.lone surrogate", TextTools.IsLoneSurrogate(Chr(0xDE00)))
        TestRunner.True("TextTools.pair not lone", !TextTools.IsLoneSurrogate(emoji))
        ; RegExMatch / RegExReplace throw on text starting with ，（Ａ or ending with 﨑 (#653); Match / Replace give the result for the text itself
        compat := Chr(0xFA11)                                               ; 﨑, a CJK compatibility ideograph (U+F900-U+FAFF)
        threw(text) {
            try RegExMatch(text, "x")
            catch
                return true
            return false
        }
        threwReplace(text, pattern, replacement) {
            try TextTools.Replace(text, pattern, replacement)
            catch
                return true
            return false
        }
        ; v2.0.32 threw on ，first / 﨑 last (a typo, fixed in v2.0.33): the first reason for Match / Replace. Half a surrogate pair standing
        ; alone first, or a first half last, still throws (since v2.0.32): why they stay; the second check fails once AutoHotkey accepts it
        ; too (the Monday run on the newest release)
        TestRunner.True("AutoHotkey: RegExMatch takes ，first / 﨑 last", !threw("，a") && !threw("a" compat) && !threw("a，" compat "a"))
        TestRunner.True("AutoHotkey: RegExMatch throws on a lone half first / a first half last", threw(Chr(0xDC00) "a") && threw("a" Chr(0xD800)) && !threw(Chr(0xD83D) Chr(0xDE00) "a" Chr(0xD83D) Chr(0xDE00)))
        ; Every UTF-16 code unit first or last: Match / Replace never throw and give the result of the text itself, whatever AutoHotkey
        ; rejects. The INFO line lists what RegExMatch itself rejects, so a release that changes it shows up (the Monday run on the newest
        ; release; compare it before pinning a new version). A lone second half right after a match is the -11 case below
        rejected := Map(), wrong := ""
        for where in ["first", "last"] {
            runStart := 0, ranges := ""
            Loop 0x10000 {
                cp := A_Index, bad := false
                if (cp <= 0xFFFF) {
                    text := (where = "first") ? Chr(cp) "a" : "a" Chr(cp)
                    bad := threw(text)
                    try {
                        if (TextTools.Match(text, "a") != InStr(text, "a", true) || TextTools.Replace(text, "a", "b") != StrReplace(text, "a", "b", true))
                            wrong .= Format("{} {:04X} ", where, cp)
                    } catch
                        wrong .= Format("{} {:04X} threw ", where, cp)
                }
                if (bad && !runStart)
                    runStart := cp
                else if (!bad && runStart)
                    ranges .= Format(" {:04X}-{:04X}", runStart, cp - 1), runStart := 0
            }
            rejected[where] := ranges ? LTrim(ranges) : "none"
        }
        FileAppend("INFO AutoHotkey " A_AhkVersion " RegExMatch rejects code units first: " rejected["first"] "; last: " rejected["last"] "`n", "*")
        eq("Match / Replace: every code unit first or last", wrong, "")
        ; A search starting on a lone half (right after a match, at StartingPos) throws -11 on every version: searched again with the
        ; half swapped for a private-use character, swapped back in the result
        lone := Chr(0xDC00), mask := Chr(0xE400)
        eq("replace: lone half right after a match", TextTools.Replace("a" lone "b", "a", "x"), "x" lone "b")
        eq("replace: lone half at the end", TextTools.Replace("a" lone, "a", "x"), "x" lone)
        eq("replace: lone first halves", TextTools.Replace("ab" Chr(0xD800) "b" Chr(0xDBFF), "b", "c"), "ac" Chr(0xD800) "c" Chr(0xDBFF))
        eq("replace: a pair stays a pair", TextTools.Replace("a" emoji "a" lone, "a", "x"), "x" emoji "x" lone)
        eq("match from a lone half", TextTools.Match("a" lone "b", "b", , 2), 3)
        TextTools.Match("a" lone "b", "(\S+)$", &m, 2)
        eq("match group with a lone half", m[1] "|" m.Pos(1) "|" m.Len(1) "|" m[0], lone "b|2|2|" lone "b")
        TextTools.Match("a" lone "b", "(?<rest>\S+)$", &m, 2)
        eq("match named group with a lone half", m["rest"] "|" m.rest "|" m.Name(1) "|" m.Count, lone "b|" lone "b|rest|1")
        eq("match from a lone half, no match", TextTools.Match("a" lone "b", "x", &m, 2) "|" m, "0|")
        TestRunner.True("TextTools.text holding the private-use character too: the error as before", threwReplace("a" lone mask, "a", "x"))
        TestRunner.True("TextTools.replacement holding it: the error as before", threwReplace("a" lone, "a", mask))
        TestRunner.True("TextTools.unsafe: lone half first, first half last", TextTools.RegExUnsafe(lone "a") && TextTools.RegExUnsafe(Chr(0xD800) "a") && TextTools.RegExUnsafe("a" Chr(0xDBFF)))
        ; ，（Ａ first / 﨑 last go to RegExMatch as they are since AutoHotkey v2.0.33, so a pattern that needs them after ^ or before $ matches
        TestRunner.True("TextTools.safe: fullwidth first, compat last", !TextTools.RegExUnsafe("（a）") && !TextTools.RegExUnsafe("Ａ") && !TextTools.RegExUnsafe(Chr(0xFFFD)) && !TextTools.RegExUnsafe("a" compat))
        eq("match: fullwidth letter right after ^, compat ideograph right before $", TextTools.Match("Ａb", "^\p{L}") "|" TextTools.Match("a" compat, "\p{Han}$"), "1|2")
        TestRunner.True("TextTools.safe: in between, emoji, CJK", !TextTools.RegExUnsafe("a（b") && !TextTools.RegExUnsafe(emoji "x" emoji) && !TextTools.RegExUnsafe("中文，"))
        eq("match fullwidth first", TextTools.Match("（a）", "a"), 2)
        eq("match none", TextTools.Match("（a）", "x"), 0)
        eq("match anchored any", TextTools.Match("（a）", "^.+$"), 1)
        eq("match anchored ascii", TextTools.Match("（http://x", "^https?://"), 0)
        eq("match compat last", TextTools.Match("a" compat, compat), 2)
        eq("match start pos", TextTools.Match("（a）a", "a", , 3), 4)
        eq("match single", TextTools.Match("，", "[\r\n]"), 0)
        TextTools.Match("（新）報告.docx", "^(.*)\.([A-Za-z0-9]{1,4})$", &m)
        eq("match groups", m[1] "|" m[2] "|" m.Pos(1) "|" m.Len(1) "|" m.Pos(2) "|" m.Count, "（新）報告|docx|1|5|7|2")
        TextTools.Match("x " compat, "(?<last>\S+)$", &m)
        eq("match group at the end", m["last"] "|" m.last "|" m.Pos(0) "|" m.Len(0), compat "|" compat "|3|1")
        eq("replace fullwidth first", TextTools.Replace("（a  b）", "\s+", " "), "（a b）")
        eq("replace takes the start", TextTools.Replace("（測試）", "[^\p{L}\p{N}]+", " "), " 測試 ")
        eq("replace compat last", TextTools.Replace("a b" compat, "\s"), "ab" compat)
        eq("replace plain", TextTools.Replace("a  b", "\s+", " "), "a b")
        eq("calculator: =（ gives nothing, no error", CalculatorProvider.Search(SearchQuery("=（1+2）")).Length, 0)
        ; the same text where ALTRun's code called RegExMatch / RegExReplace directly (#675): saving settings and data, file names, typed names
        for text in ["（a）", "a" compat, "，"] {
            eq("json round trip " A_Index, JSON.Parse(JSON.Stringify(Map("v", text)))["v"], text)
            eq("csv cell " A_Index, RTrim(DelimitedText.ToCsv([[text]]), "`r`n"), text)
        }
        eq("sync job file name", SyncJobs.FileName("（备份）"), "（备份）")
        eq("folder ending in 﨑", RoboSync.TrimSlash("D:\山" compat "\"), "D:\山" compat)
        eq("regex ok", TextTools.RegexError("i)(uninstall|readme)"), "")
        eq("regex empty", TextTools.RegexError(""), "")
        TestRunner.True("TextTools.regex error", TextTools.RegexError("i)(uninstall|readme") != "")
        eq("url", Url.Encode("a b/中"), "a%20b%2F%E4%B8%AD")
        eq("url: emoji (surrogate pair)", Url.Encode("x😀"), "x%F0%9F%98%80")
        eq("url: unreserved kept", Url.Encode("Az09-_.~"), "Az09-_.~")
        ; one command-line argument as CommandLineToArgvW reads it
        for pair in [["a b", '"a b"'], ["C:\", '"C:\\"'], ['say "hi"', '"say \"hi\""'], ['a\"b', '"a\\\"b"'], ["a\b", '"a\b"'], ["", '""']]
            eq("quote arg " pair[1], Win.QuoteArg(pair[1]), pair[2])
        ; A dialog that sticks out of the work area is moved onto it; a larger one keeps its title bar on it (#692)
        area := {Left: 0, Top: 0, Right: 1366, Bottom: 728}
        fit(x, y, w, h) => (pos := Win.FitOnScreen(x, y, w, h, area), pos.X "," pos.Y)
        eq("fit: inside stays", fit(300, 100, 700, 500), "300,100")
        eq("fit: bottom out moves up", fit(300, 100, 700, 700), "300,28")
        eq("fit: taller than the area: top on it", fit(300, -60, 700, 850), "300,0")
        eq("fit: right and left out", fit(1000, 10, 700, 500) "|" fit(-50, 10, 700, 500), "666,10|0,10")
        eq("fit: another monitor's area", Win.FitOnScreen(2000, 900, 700, 500, {Left: 1366, Top: 0, Right: 3286, Bottom: 1040}).Y, 540)
        ; Laid out hidden, moved, then shown where it was moved to (Gui.Show doesn't center it again)
        tall := Gui("-DPIScale"), MonitorGetWorkArea(MonitorGetPrimary(), , &workTop, , &workBottom)
        tall.AddText("w200 h" (workBottom - workTop + 100))
        try {
            Win.ShowOnScreen(tall)
            WinGetPos(, &shownY, , , tall.Hwnd)
            eq("show on screen: taller than the work area, opens at its top", shownY, workTop)
        } finally tall.Destroy()
        ; A dialog opens in the middle of its owner, wherever that is; one that is open already stays where it is
        owner := Gui(), owner.Show("NA x" 60 " y" (workTop + 20) " w500 h400"), dialog := Gui("+Owner" owner.Hwnd), dialog.AddText("w200 h100")
        middle(hwnd) => (WinGetPos(&x, &y, &w, &h, hwnd), {X: x + w // 2, Y: y + h // 2})
        try {
            Win.ShowOnScreen(dialog), a := middle(owner.Hwnd), b := middle(dialog.Hwnd)
            TestRunner.True("dialog in the middle of its owner " a.X "," a.Y " " b.X "," b.Y, Abs(a.X - b.X) <= 1 && Abs(a.Y - b.Y) <= 1)
            WinMove(90, workTop + 90, , , dialog.Hwnd), Win.ShowOnScreen(dialog), WinGetPos(&x, , , , dialog.Hwnd), eq("... open already: not moved", x, 90)
        } finally owner.Destroy()
        ; Without an owner on the screen: in the middle of the screen it is opened from (here a part of the work area), else of the active window's
        MonitorGetWorkArea(MonitorGetPrimary(), &workLeft, , &workRight), savedOpener := Win.OpenerArea
        part := {Left: workLeft, Top: workTop, Right: workRight - 200, Bottom: workBottom - 100}
        for step in [["opened from", () => part], ["not known", () => ""]] {
            Win.OpenerArea := step[2], dialog := Gui(), dialog.AddText("w200 h100")
            try {
                active := Win.WorkAreaOfWindow(DllCall("GetForegroundWindow", "Ptr")), expected := IsObject(Win.OpenerArea.Call()) ? part : active
                Win.ShowOnScreen(dialog), b := middle(dialog.Hwnd)
                if IsObject(expected)                                       ; (no window active: Windows places it)
                    TestRunner.True("dialog without an owner, " step[1] " " b.X "," b.Y, Abs(b.X - (expected.Left + expected.Right) // 2) <= 1 && Abs(b.Y - (expected.Top + expected.Bottom) // 2) <= 1)
            } finally dialog.Destroy(), Win.OpenerArea := savedOpener
        }
        eq("wt: semicolon kept in the text", TerminalProvider.WtText('"D:\a;b\\"'), '"D:\a\;b\\"')
        ; Terminal program: one of the four names (as before), or a program with arguments; the file name says which shell it is (#688)
        parsed(text) => (t := TerminalProvider.Parse(text), t.Kind "|" t.Program "|" t.Args)
        eq("terminal: names as before", parsed("cmd") " " parsed("PowerShell") " " parsed("pwsh") " " parsed("wt") " " parsed(""), "cmd|" A_ComSpec "| powershell|powershell.exe| pwsh|pwsh.exe| wt|wt.exe| cmd|" A_ComSpec "|")
        eq("terminal: portable pwsh with arguments", parsed("H:\Portable\pwsh\pwsh.exe -noprofile"), "pwsh|H:\Portable\pwsh\pwsh.exe|-noprofile")
        eq("terminal: unquoted path with spaces", parsed("C:\Program Files\PowerShell\7\pwsh.exe -NoProfile -NoLogo"), 'pwsh|"C:\Program Files\PowerShell\7\pwsh.exe"|-NoProfile -NoLogo')
        eq("terminal: quoted path", parsed('"C:\Program Files\PowerShell\7\pwsh.exe"'), 'pwsh|"C:\Program Files\PowerShell\7\pwsh.exe"|')
        eq("terminal: name with arguments", parsed("cmd /u") " " parsed("wt -w 0"), "cmd|" A_ComSpec "|/u wt|wt.exe|-w 0")
        eq("terminal: environment variable", parsed("%SystemRoot%\System32\cmd.exe"), "cmd|" EnvGet("SystemRoot") "\System32\cmd.exe|")
        eq("terminal: another program", parsed('"C:\Program Files\Git\git-bash.exe"') " " parsed("nu"), 'other|"C:\Program Files\Git\git-bash.exe"| other|nu|')
        runLine(text, command := "dir") => TerminalProvider.CommandLine(TerminalProvider.Parse(text), command)
        openLine(text) => TerminalProvider.OpenLine(TerminalProvider.Parse(text), "D:\a b")
        eq("terminal: run, default cmd", runLine("cmd"), LTrim(A_ComSpec " /k dir"))                ; LTrim: Wine may have no %ComSpec%
        eq("terminal: run, pwsh arguments before -NoExit -Command", runLine("H:\Portable\pwsh\pwsh.exe -NoProfile", "Get-Date"), "H:\Portable\pwsh\pwsh.exe -NoProfile -NoExit -Command Get-Date")
        eq("terminal: run, -NoExit not twice", runLine("powershell -NoExit -NoProfile", "Get-Date"), "powershell.exe -NoExit -NoProfile -Command Get-Date")
        eq("terminal: run, wt", runLine("wt -w 0", "echo a;b"), "wt.exe -w 0 cmd /k echo a\;b")
        eq("terminal: run, another program gets the command", runLine("nu -e", "ls"), "nu -e ls")
        eq("terminal: open, each kind", openLine("cmd /u") "|" openLine("pwsh -NoProfile") "|" openLine("wt") "|" openLine("nu"), LTrim(A_ComSpec " /u") "|pwsh.exe -NoProfile -NoExit|wt.exe -d " '"D:\a b"' "|nu")
        ; The terminal box in Preferences: a listed label saves its value, typed text is saved as it is, empty = the default
        labels := ["Command Prompt (cmd) (default)", "Windows PowerShell"], values := ["cmd", "powershell"]
        eq("combo: label -> value", PrefsForm.ComboValue("Windows PowerShell", values, labels, "cmd"), "powershell")
        eq("combo: typed text kept", PrefsForm.ComboValue("  H:\Portable\pwsh\pwsh.exe -NoProfile ", values, labels, "cmd"), "H:\Portable\pwsh\pwsh.exe -NoProfile")
        eq("combo: empty -> default", PrefsForm.ComboValue(" ", values, labels, "cmd"), "cmd")
    }

    static TopIndexes() {
        top := FuzzyMatcher.TopIndexes(Map(1, 10, 2, 90, 3, 50, 4, 90), 3)
        TestRunner.Equal("TopIndexes.order", top[1] " " top[2] " " top[3], "2 4 3")
        TestRunner.Equal("TopIndexes.few", FuzzyMatcher.TopIndexes(Map(5, 1, 7, 9), 10)[1], 7)
        ; a few of many (one pass keeping a short list): the same as sorting them all, ties by lower index
        many := Map(), expected := []
        Loop 500
            many[A_Index * 2] := Mod(A_Index * 37, 11) + (Mod(A_Index, 3) = 0 ? 0.5 : 0)
        for pair in StrSplit(Sort(TopListAll(many), "R"), "`n")
            expected.Push(9999999 - Integer(StrSplit(pair, "`t")[2]))
        got := FuzzyMatcher.TopIndexes(many, 10), same := ""
        Loop 10
            same .= (got[A_Index] = expected[A_Index]) ? "" : A_Index " "
        TestRunner.Equal("TopIndexes.few of many like sorting all", got.Length "|" same, "10|")
        TopListAll(scores) {
            lines := ""
            for index, score in scores
                lines .= Format("{:09.4f}", score) "`t" Format("{:07}", 9999999 - index) "`n"
            return RTrim(lines, "`n")
        }
    }

    static Sorting() {
        items := [ResultItem("low", "", {Score: 10}), ResultItem("high", "", {Score: 90}), ResultItem("mid1", "", {Score: 50}), ResultItem("mid2", "", {Score: 50})]
        sorted := ProviderRegistry.SortByScore(items)
        order := ""
        for item in sorted
            order .= item.Title " "
        TestRunner.Equal("Sorting.order", Trim(order), "high mid1 mid2 low")
    }

    ; Background work waits while the search window says it is busy; with nothing set (tests) it never waits
    static BackgroundGate() {
        eq := (n, a, e) => TestRunner.Equal("BackgroundGate." n, a, e)
        saved := BackgroundWork.IsBusy
        BackgroundWork.IsBusy := ""
        eq("nothing set", BackgroundWork.CanRun(), true)
        BackgroundWork.IsBusy := () => true
        eq("busy", BackgroundWork.CanRun(), false)
        BackgroundWork.IsBusy := () => false
        eq("idle", BackgroundWork.CanRun(), true)
        BackgroundWork.IsBusy := saved
    }

    static Knowledge() {
        eq := (n, a, e) => TestRunner.Equal("Knowledge." n, a, e)
        Knowledge.Picks := Map(), Knowledge.QueryPicks := Map(), Knowledge.History := []
        Knowledge._saveTimer := () => 0                                     ; no disk writes in tests
        Knowledge.Record("no", "app:notepad")
        Knowledge.Record("no", "app:notepad")
        TestRunner.True("Knowledge.boost exact", Knowledge.Boost("no", "app:notepad") > Knowledge.Boost("no", "app:other"))
        TestRunner.True("Knowledge.boost prefix", Knowledge.Boost("not", "app:notepad") > 20)
        TestRunner.Equal("Knowledge.history", Knowledge.History[1], "no")
        TestRunner.Equal("Knowledge.history dedupe", Knowledge.History.Length, 1)
        ; #840: kept as typed (another case is the same search, kept as typed last); learned in lower case; "hs ..." isn't kept
        Knowledge.Record("  Tr Hello World ", "web:tr")
        eq("history as typed", Knowledge.History[1] "|" Knowledge.QueryPicks.Has("tr hello world"), "Tr Hello World|1")
        Knowledge.Record("tr HELLO world", "")
        eq("history: other case is the same search", Knowledge.History.Length "|" Knowledge.History[1], "2|tr HELLO world")
        Knowledge.Record("hs py", ""), Knowledge.Record("HS", ""), Knowledge.Record("hsx", "")
        eq("history search not kept", Knowledge.History.Length "|" Knowledge.History[1], "3|hsx")
        eq("is history search", Knowledge.IsHistorySearch("hs ") "|" Knowledge.IsHistorySearch("hs py on") "|" Knowledge.IsHistorySearch("hsx") "|" Knowledge.IsHistorySearch("b hs"), "1|1|0|0")
        AppSettings.Feature("SearchHistory")["Enabled"] := 0
        eq("is history search: feature off", Knowledge.IsHistorySearch("hs py"), false)
        AppSettings.Feature("SearchHistory")["Enabled"] := 1
        eq("remove history, any case", Knowledge.RemoveHistory("HSX") "|" Knowledge.RemoveHistory("hsx") "|" Knowledge.History.Length, "1|0|2")
        ; PickedIndex: the result chosen most often for exactly this text, else the first (#840)
        rows := [ResultItem("Notes", "", {Uid: "app:notes"}), ResultItem("Notepad", "", {Uid: "app:notepad"}), ResultItem("Hint", "", {Uid: "x", Valid: false})]
        eq("picked: chosen for the text", Knowledge.PickedIndex("NO ", rows), 2)
        Knowledge.QueryPicks["no"]["x"] := 50, Knowledge.QueryPicks["no"]["app:notes"] := 1
        eq("picked: most often, valid only", Knowledge.PickedIndex("no", rows), 2)
        eq("picked: nothing learned, the first", Knowledge.PickedIndex("zzz", rows) "|" Knowledge.PickedIndex("no", [ResultItem("Other", "", {Uid: "app:other"})]), "1|1")
        eq("picked: no results", Knowledge.PickedIndex("no", []), 0)
        ; Runs: each search's last run, what and how; RerunIndex runs it again, else the one chosen most often (#840)
        Knowledge.Runs := Map(), Knowledge.History := []
        Knowledge.Record("B Python", "app:python", "ctrl", "Python")
        last := Knowledge.LastRun(" b python")
        eq("last run", last["Uid"] "|" last["How"] "|" last["Title"], "app:python|ctrl|Python")
        Knowledge.Record("b python", "app:python", "bogus", "Python")
        eq("last run: unknown keys are Enter", Knowledge.LastRun("b python")["How"], "")
        Knowledge.Record("b python", "app:python", "ctrl", "Python")
        Knowledge.Record("hs py", "app:python", "ctrl", "Python")
        eq("last run: none for a history search, none never run", Knowledge.LastRun("hs py") "|" Knowledge.LastRun("zzz"), "|")
        rows := [ResultItem("Py docs", "", {Uid: "web:py"}), ResultItem("Python", "", {Uid: "app:python"})]
        Knowledge.QueryPicks["b python"]["web:py"] := 9
        eq("rerun: the last run before the most chosen", Knowledge.RerunIndex("b python", rows, &expected) "|" expected, "2|app:python")
        eq("rerun: last run not among them (yet)", Knowledge.RerunIndex("b python", [rows[1]], &expected) "|" expected, "1|app:python")
        Knowledge.Runs.Delete("b python")
        eq("rerun: no last run, the most chosen", Knowledge.RerunIndex("b python", rows, &expected) "|" expected, "1|web:py")
        eq("rerun: nothing known", Knowledge.RerunIndex("zzz", rows, &expected) "|" expected, "1|")
        Knowledge.Record("g weather", "", "shift", "Search Google")
        eq("rerun: last run without a Uid", Knowledge.RerunIndex("g weather", rows, &expected) "|" expected "|" Knowledge.LastRun("g weather")["How"], "1||shift")
        Knowledge.Record("b python", "app:python", "", "Python")
        Knowledge.RemoveHistory("B PYTHON")
        eq("remove history: its run too", Knowledge.Runs.Has("b python"), false)
        Knowledge.Runs["gone"] := Map("Uid", "x", "How", "", "Title", "")
        Knowledge.Prune()
        eq("prune: runs of searches no longer in the history", Knowledge.Runs.Has("gone") "|" Knowledge.Runs.Has("g weather"), "0|1")
        runs := Knowledge.ValidRuns(Map("A", Map("Uid", "x", "How", "ctrl", "Title", "T"), "b", Map("Uid", "y", "How", "boom"), "c", "text"
            , "d", Map("Uid", "z", "How", "", "Title", [1]), "e", Map("How", "")))
        eq("valid runs", runs.Count "|" runs["a"]["How"] "|" runs["a"]["Title"] "|" runs["d"]["Title"], "2|ctrl|T|")
        eq("valid runs: not a map", Knowledge.ValidRuns("").Count, 0)
        Knowledge.Runs := Map()

        ; Loading keeps only usable entries (a file edited by hand or cut short)
        picks := Knowledge.ValidPicks(Map("a", Map("Count", 2, "Last", "20260101000000"), "b", Map("Count", "x"), "c", "text", "d", Map("Last", "1")))
        eq("valid picks", picks.Count "|" picks.Has("a"), "1|1")
        query := Knowledge.ValidQueryPicks(Map("no", Map("a", 1, "b", "x"), "x", 5, "y", Map("b", "y")))
        eq("valid query picks", query.Count "|" query["no"].Count, "1|1")
        eq("not maps", Knowledge.ValidPicks([]).Count "|" Knowledge.ValidQueryPicks("").Count, "0|0")

        ; Prune: past MaxPicks the results chosen longest ago go, with their inputs; past MaxQueries the inputs whose results were chosen longest ago
        savedPicks := Knowledge.MaxPicks, savedQueries := Knowledge.MaxQueries
        Knowledge.MaxPicks := 3, Knowledge.MaxQueries := 2
        Knowledge.Picks := Map("a", Map("Count", 1, "Last", "20260101000000"), "b", Map("Count", 9, "Last", "20260301000000")
            , "c", Map("Count", 1, "Last", "20260201000000"), "d", Map("Count", 1, "Last", "20260401000000"), "e", "not a map")
        Knowledge.QueryPicks := Map("x", Map("a", 1), "y", Map("a", 1, "b", 2), "z", Map("c", 1), "w", Map("d", 1))
        Knowledge.Prune()
        keys(m) {
            text := ""
            for key in m
                text .= key ","
            return RTrim(text, ",")
        }
        TestRunner.Equal("Knowledge.prune picks", keys(Knowledge.Picks), "b,c,d")
        TestRunner.Equal("Knowledge.prune queries", keys(Knowledge.QueryPicks), "w,y")       ; x (only a) went with a; of y, z, w the oldest (z: c) went
        TestRunner.Equal("Knowledge.prune query keeps the rest", keys(Knowledge.QueryPicks["y"]), "b")
        Knowledge.Prune()
        TestRunner.Equal("Knowledge.prune under the limits: nothing changes", keys(Knowledge.Picks) "|" keys(Knowledge.QueryPicks), "b,c,d|w,y")
        Knowledge.MaxPicks := savedPicks, Knowledge.MaxQueries := savedQueries
        Knowledge.Picks := Map(), Knowledge.QueryPicks := Map(), Knowledge.History := []
    }

    ; Every setting the code reads exists in AppSettings.Defaults() (a typo in a key name would only show at run time).
    ; Reads guarded by .Has("Key") are optional and may be missing. SchemaMigration reads old names on purpose
    ; Folders in a new tab (#440): which Windows has Explorer tabs, Total Commander's /O /T, the PIDL Explorer navigates to and the
    ; check of network folders before it.
    ; Opening a real tab is checked on Windows by Tests\Integration\ExplorerTabsCheck.ahk
    static FolderNewTab() {
        eq := (n, a, e) => TestRunner.Equal("FolderNewTab." n, a, e)
        eq("tabs: Windows 11 22H2", ExplorerTabs.Supported("10.0.22621") "|" ExplorerTabs.Supported("10.0.26100"), "1|1")
        eq("no tabs: Windows 10 / 11 21H2", ExplorerTabs.Supported("10.0.19045") "|" ExplorerTabs.Supported("10.0.22000"), "0|0")
        eq("same folder", ExplorerTabs.SameFolder("C:\A\b\", "c:\a\B") "|" ExplorerTabs.SameFolder("", ""), "1|0")
        bytes := ExplorerTabs.PidlBytes(A_WinDir)
        eq("pidl of a folder", IsObject(bytes) && bytes.MaxIndex() > 2, true)
        eq("pidl of nothing", ExplorerTabs.PidlBytes(A_Temp "\no such folder\really not"), "")
        ; network folders are checked on a thread of their own first (an offline server is checked on Windows CI)
        eq("network paths", ExplorerTabs.IsNetwork("\\nas\share\x") "|" ExplorerTabs.IsNetwork(A_WinDir) "|" ExplorerTabs.IsNetwork("x"), "1|0|0")
        eq("local folder: not checked", ExplorerTabs.Reachable(A_Temp "\no such folder\really not"), true)
        eq("folder within: a folder / missing / a file", ExplorerTabs.FolderWithin(A_WinDir, 2000) "|"
            . ExplorerTabs.FolderWithin(A_Temp "\no such folder\really not", 2000) "|" ExplorerTabs.FolderWithin(A_WinDir "\win.ini", 2000), "1|0|0")
        eq("folder within: no thread left waiting", ExplorerTabs._pending.Length, 0)
        general := AppSettings.General, saved := general["FolderNewTab"]
        tc := {Exe: "C:\Apps\TotalCMD64\TOTALCMD64.EXE", Args: "", Explorer: false}
        try {
            general["FolderNewTab"] := 0
            eq("TC, off", ActionCatalog.TabArgs(tc), "")
            general["FolderNewTab"] := 1
            eq("TC, on", ActionCatalog.TabArgs(tc), "/O /T")
            tc.Args := "/O /S"
            eq("TC keeps its own", ActionCatalog.TabArgs(tc), "/O /S /T")
            tc.Args := "/t /o"
            eq("TC already has them (any case)", ActionCatalog.TabArgs(tc), "/t /o")
            tc.Args := "/TT"
            eq("TC: /TT isn't /T", ActionCatalog.TabArgs(tc), "/TT /O /T")
            other := {Exe: "C:\Apps\Opus\dopus.exe", Args: "/x", Explorer: false}
            eq("other file managers untouched", ActionCatalog.TabArgs(other), "/x")
            eq("TC by its file name, not its folder", ActionCatalog.IsTotalCommander({Exe: "C:\totalcmd\dopus.exe"}), false)

            ; The command lines for Open Folder / Reveal: {path} = the folder; for Reveal, Total Commander gets the item and /P (it
            ; selects it), other file managers the containing folder; no {path} = as before
            general["FolderNewTab"] := 0
            folder := "C:\Demo Folder", item := folder "\R&D (1).txt"
            tcExe := '"' tc.Exe '"', opusExe := '"' other.Exe '"'
            tc.Args := ""
            eq("open folder, no placeholder: folder appended", ActionCatalog.FileManagerLine(tc, folder, '"' folder '"'), tcExe ' "' folder '"')
            eq("reveal TC, no placeholder: /P and the item", ActionCatalog.RevealLine(tc, item), tcExe ' /P "' item '"')
            eq("reveal other, no placeholder: the folder", ActionCatalog.RevealLine(other, item), opusExe ' /x "' folder '"')
            tc.Args := '/O /T /R="{path}"'
            eq("reveal TC {path}: the item, /P first, nothing appended", ActionCatalog.RevealLine(tc, item), tcExe ' /P /O /T /R="' item '"')
            eq("open folder {path}: the folder", ActionCatalog.FileManagerLine(tc, folder, '"' folder '"'), tcExe ' /O /T /R="' folder '"')
            eq("reveal TC a folder {path}: the folder itself, /P", ActionCatalog.RevealLine(tc, "C:\Demo\Sub"), tcExe ' /P /O /T /R="C:\Demo\Sub"')
            tc.Args := "/O /T /p /R={path}"
            eq("reveal TC: /P already there (any case), not added again", ActionCatalog.RevealLine(tc, item), tcExe ' /O /T /p /R="' item '"')
            tc.Args := "/P=R /R={path}"
            eq("reveal TC: /P=R isn't /P", ActionCatalog.RevealLine(tc, item), tcExe ' /P /P=R /R="' item '"')
            eq("open folder TC {path}: no /P", ActionCatalog.FileManagerLine(tc, folder, '"' folder '"'), tcExe ' /P=R /R="' folder '"')
            other.Args := "{PATH} --select {Path}"
            eq("reveal other {path}: the containing folder, any case, every occurrence, quoted", ActionCatalog.RevealLine(other, item), opusExe ' "' folder '" --select "' folder '"')
            eq("one pass: a folder named {path} isn't replaced again", ActionCatalog.FillPath("{path}", "C:\\a{path}b"), "C:\\a{path}b")
            eq("{file} is not a placeholder", ActionCatalog.FillPath("{file} {path}", "C:\a"), "{file} C:\a")
            eq("$ in a path stays", ActionCatalog.FillPath('"{path}"', "\\srv\share$\$1"), '"\\srv\share$\$1"')
            eq("unknown braces stay", ActionCatalog.FillPath("{paths} {path}", "C:\a"), "{paths} C:\a")
            ; Quotes added only when needed: spaces (or a tab) outside quotes; the user's own quotes are kept, not doubled
            eq("auto quotes: bare", ActionCatalog.FillPath("{path}", "C:\My Folder"), '"C:\My Folder"')
            eq("auto quotes: after /R=", ActionCatalog.FillPath("/R={path}", "C:\My Folder"), '/R="C:\My Folder"')
            eq("auto quotes: already quoted", ActionCatalog.FillPath('/R="{path}"', "C:\My Folder"), '/R="C:\My Folder"')
            eq("auto quotes: inside a longer quoted part", ActionCatalog.FillPath('"/R={path}"', "C:\My Folder"), '"/R=C:\My Folder"')
            eq("auto quotes: after a closed quote pair", ActionCatalog.FillPath('"{path}" {path}', "C:\a b"), '"C:\a b" "C:\a b"')
            eq("auto quotes: no spaces, none added", ActionCatalog.FillPath("/R={path}", "C:\Data"), "/R=C:\Data")
            eq("auto quotes: a tab", ActionCatalog.FillPath("{path}", "C:\a`tb"), '"C:\a`tb"')
            general["FolderNewTab"] := 1
            tc.Args := '/R="{path}"'
            eq("placeholder: TC still gets /O /T", ActionCatalog.RevealLine(tc, item), tcExe ' /P /R="' item '" /O /T')
            ; Pulse (#794): --reveal-item and the item when it takes it (no parameters, an existing X:\... path), else the folder
            pulse := {Exe: "C:\Program Files\Pulse\Pulse.exe", Args: "", Explorer: false}, pulseExe := '"' pulse.Exe '"'
            ini := A_WinDir "\win.ini"
            eq("pulse: by its file name, any case", ActionCatalog.IsPulse(pulse) "|" ActionCatalog.IsPulse({Exe: "C:\pulse\x.exe"}), "1|0")
            eq("pulse: a file, --reveal-item", ActionCatalog.RevealLine(pulse, ini), pulseExe ' --reveal-item "' ini '"')
            eq("pulse: a folder with \ at the end, without it", ActionCatalog.RevealLine(pulse, A_WinDir "\"), pulseExe ' --reveal-item "' A_WinDir '"')
            eq("pulse: missing item, the folder", ActionCatalog.RevealLine(pulse, A_WinDir "\no such file.txt"), pulseExe ' "' A_WinDir '"')
            eq("pulse: not taken", ActionCatalog.PulseRevealable("\\srv\share\a.txt") "|" ActionCatalog.PulseRevealable("C:\")
                . "|" ActionCatalog.PulseRevealable("C:") "|" ActionCatalog.PulseRevealable("C:\Windows\\win.ini")
                . "|" ActionCatalog.PulseRevealable("C:/Windows/win.ini") "|" ActionCatalog.PulseRevealable(A_WinDir "\.\win.ini"), "0|0|0|0|0|0")
            eq("pulse: taken, any case", ActionCatalog.PulseRevealable(StrLower(ini)) "|" ActionCatalog.PulseRevealable(A_WinDir), "1|1")
            pulse.Args := "--new-window"
            eq("pulse: with parameters, the folder as before", ActionCatalog.RevealLine(pulse, ini), pulseExe ' --new-window "' A_WinDir '"')
            ; ZSDesk (#902): /select, as File Explorer, for a file or a folder (no \ at the end: \" would escape the quote); a drive root: the drive
            zs := {Exe: "D:\Tools\ZSDesk\ZSDesk.exe", Args: "", Explorer: false}, zsExe := '"' zs.Exe '"'
            eq("zsdesk: by its file name, any case", ActionCatalog.IsZSDesk(zs) "|" ActionCatalog.IsZSDesk({Exe: "C:\zsdesk\x.exe"}), "1|0")
            eq("zsdesk: a file", ActionCatalog.RevealLine(zs, item), zsExe ' /select,"' item '"')
            eq("zsdesk: a folder, without \ at the end", ActionCatalog.RevealLine(zs, "C:\Demo\Sub\"), zsExe ' /select,"C:\Demo\Sub"')
            eq("zsdesk: a share", ActionCatalog.RevealLine(zs, "\\srv\share\a b.txt"), zsExe ' /select,"\\srv\share\a b.txt"')
            eq("zsdesk: a drive root: no /select", ActionCatalog.RevealLine(zs, "D:\"), zsExe ' "' ActionCatalog.ParentDir("D:\") '"')
            zs.Args := "--new-window"
            eq("zsdesk: with parameters, the folder as before", ActionCatalog.RevealLine(zs, item), zsExe ' --new-window "' folder '"')
        } finally
            general["FolderNewTab"] := saved
        eq("default off", AppSettings.Defaults()["General"]["FolderNewTab"], 0)

        ; A folder open already (General.SwitchToOpenFolder): which tab of a window, short paths, only with File Explorer
        eq("switch to an open folder: default on", AppSettings.Defaults()["General"]["SwitchToOpenFolder"], 1)
        tabs := [{Tab: 11, Name: "A", Path: "C:\A"}, {Tab: 12, Name: "B", Path: "C:\B"}, {Tab: 13, Name: "B", Path: "c:\b"}, {Tab: 14, Name: "Home", Path: ""}]
        eq("open folder: the tab shown first", ExplorerTabs.PickTab(tabs, 13, "C:\B\"), 13)
        eq("open folder: else the first with it", ExplorerTabs.PickTab(tabs, 11, "C:\B"), 12)
        eq("open folder: none / Home / a subfolder", ExplorerTabs.PickTab(tabs, 14, "C:\C") "|" ExplorerTabs.PickTab(tabs, 14, "") "|" ExplorerTabs.PickTab(tabs, 11, "C:\A\x"), "0|0|0")
        eq("long path: without ~ / a share / missing: unchanged", ExplorerTabs.LongPath("C:\A") "|" ExplorerTabs.LongPath("\\nas\a~1") "|" ExplorerTabs.LongPath("C:\no such~1"), "C:\A|\\nas\a~1|C:\no such~1")
        eq("file manager setting: Explorer", ActionCatalog.IsExplorerSetting("") "|" ActionCatalog.IsExplorerSetting("explorer.exe") "|" ActionCatalog.IsExplorerSetting('"C:\Windows\Explorer.exe" /e')
            "|" ActionCatalog.IsExplorerSetting("C:\Apps\TotalCMD64\TOTALCMD64.exe /O"), "1|1|1|0")

        ; Ctrl+Enter on a custom command whose program is given by name: the program's own folder (PATH, then App Paths)
        appKey := "HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\ALTRunTestReveal.exe"
        try {
            RegWrite('"%WINDIR%\notepad.exe"', "REG_EXPAND_SZ", appKey)
            eq("App Paths: quotes removed, variables expanded", Path.AppPath("ALTRunTestReveal"), A_WinDir "\notepad.exe")
            eq("reveal a name under App Paths", ActionCatalog.RevealPath("ALTRunTestReveal.exe"), A_WinDir "\notepad.exe")
        } finally
            try RegDeleteKey(appKey)
        eq("App Paths: not registered", Path.AppPath("ALTRunTestReveal"), "")
        found := ActionCatalog.RevealPath("notepad")
        eq("reveal a name in PATH: a full path", (InStr(found, "\") > 0 && FileExist(found) != "") ? "found" : found, "found")
        eq("reveal a full path: unchanged", ActionCatalog.RevealPath(A_WinDir "\no such file.txt"), A_WinDir "\no such file.txt")

        ; When a new tab isn't used: normal cases only to the debug log; Explorer failing once a run to the log even when it is off
        logged := [], savedGeneral := Map(), savedShow := ExplorerTabs.GetOwnPropDesc("ShowOpen")
        for key in ["FileManager", "FolderNewTab", "SwitchToOpenFolder"]
            savedGeneral[key] := general[key]
        savedOpen := ExplorerTabs.GetOwnPropDesc("Open"), savedRecord := Logger.GetOwnPropDesc("Record"), savedDebug := Logger.GetOwnPropDesc("Debug")
        savedWarned := ActionCatalog._tabWarned, savedError := ExplorerTabs.LastError, savedExpected := ExplorerTabs.LastErrorExpected, savedInfo := ExplorerTabs.SelectInfo
        fake := {Ok: false, Error: "", Expected: false, Info: ""}
        ExplorerTabs.DefineProp("Open", {Call: (*) => (ExplorerTabs.LastError := fake.Error, ExplorerTabs.LastErrorExpected := fake.Expected, ExplorerTabs.SelectInfo := fake.Info, fake.Ok)})
        Logger.DefineProp("Record", {Call: (cls, level, msg) => logged.Push(level ": " msg)})
        Logger.DefineProp("Debug", {Call: (cls, msg) => logged.Push("DBG: " msg)})
        try {
            ActionCatalog._tabWarned := false
            fake.Error := "no Explorer window open", fake.Expected := true
            eq("expected: a window, debug only", ActionCatalog._InExplorerTab("C:\Demo") "|" logged.Length "|" InStr(logged[1], "DBG: ") "|" ActionCatalog._tabWarned, "0|1|1|0")
            fake.Error := "no new tab came", fake.Expected := false
            eq("Explorer failing: a window, written once", ActionCatalog._InExplorerTab("C:\Demo") "|" logged.Length "|" logged[2]
                , "0|2|WRN: ActionCatalog: new Explorer tab failed (no new tab came), opened a window instead; Windows " A_OSVersion " (written once a run)")
            ActionCatalog._InExplorerTab("C:\Demo")
            eq("Explorer failing again: debug only", logged.Length "|" InStr(logged[3], "DBG: ActionCatalog: new Explorer tab failed"), "3|1")
            ActionCatalog._tabWarned := false
            fake.Ok := true, fake.Info := "failed after 30 tries, 3010 ms; last: at 'C:\Demo' items 4, no report.pdf"
            eq("tab but file not selected: written", ActionCatalog._InExplorerTab("C:\Demo", "report.pdf") "|" logged.Length "|" InStr(logged[4], "WRN: ActionCatalog: the file was not selected in the new Explorer tab (failed after 30 tries"), "1|4|1")
            fake.Info := "ok after 2 tries, 150 ms"
            eq("tab and file selected: nothing", ActionCatalog._InExplorerTab("C:\Demo", "report.pdf") "|" logged.Length, "1|4")

            ; An open folder is shown before a new tab is asked for; not open: a new tab (when on), nothing logged
            open := {Ok: true, Error: "", Expected: true}, calls := ""
            ExplorerTabs.DefineProp("ShowOpen", {Call: (cls, folder, file := "") => (calls .= "show " folder ">" file " ", ExplorerTabs.LastError := open.Error, ExplorerTabs.LastErrorExpected := open.Expected, ExplorerTabs.SelectInfo := "", open.Ok)})
            ExplorerTabs.DefineProp("Open", {Call: (cls, folder, file := "", *) => (calls .= "tab " folder ">" file " ", ExplorerTabs.SelectInfo := "", true)})
            general["FileManager"] := "explorer.exe", general["FolderNewTab"] := 1, general["SwitchToOpenFolder"] := 1
            ActionCatalog.OpenFolder(A_WinDir), ActionCatalog.Reveal(A_WinDir "\win.ini")
            eq("open already: shown, no new tab", calls, "show " A_WinDir "> show " A_WinDir ">win.ini ")
            calls := "", open.Ok := false, open.Error := "the folder isn't open"
            ActionCatalog.OpenFolder(A_WinDir), ActionCatalog.Reveal(A_WinDir "\win.ini")
            eq("not open: a new tab", calls "|" logged.Length, "show " A_WinDir "> tab " A_WinDir "> show " A_WinDir ">win.ini tab " A_WinDir ">win.ini |4")
            calls := "", general["SwitchToOpenFolder"] := 0
            ActionCatalog.OpenFolder(A_WinDir), ActionCatalog.Reveal(A_WinDir "\win.ini")
            eq("setting off: not looked for", calls, "tab " A_WinDir "> tab " A_WinDir ">win.ini ")
            ActionCatalog._tabWarned := false, open.Expected := false, open.Error := "UI Automation: x"
            eq("the tab can't be shown: opened again, written", ActionCatalog._InOpenTab("C:\Demo") "|" logged.Length "|" InStr(logged[5], "WRN: ActionCatalog: switching to the open Explorer tab failed (UI Automation: x)"), "0|5|1")
        } finally {
            for key, value in savedGeneral
                general[key] := value
            ExplorerTabs.DefineProp("ShowOpen", savedShow), ExplorerTabs.DefineProp("Open", savedOpen), Logger.DefineProp("Record", savedRecord), Logger.DefineProp("Debug", savedDebug)
            ActionCatalog._tabWarned := savedWarned, ExplorerTabs.LastError := savedError, ExplorerTabs.LastErrorExpected := savedExpected, ExplorerTabs.SelectInfo := savedInfo
        }
    }

    ; Ids of custom commands, snippets and sync tasks (settings version 7): made for missing / malformed / repeated ones, never changed otherwise
    static SettingsIds() {
        eq := (n, a, e) => TestRunner.Equal("SettingsIds." n, a, e)
        commands := [Map("Title", "a", "Id", "keep0001"), Map("Title", "b"), Map("Title", "c", "Id", "BAD-ID"), Map("Title", "d", "Id", "keep0001")
                   , "not a map", Map("Title", "e", "Id", 12345678), Map("Title", "f", "Id", "short")]
        data := Map("CustomCommands", commands, "Snippets", [Map("Name", "s", "Id", "keep0001")], "SyncTasks", "broken")
        eq("changed", AppSettings.EnsureIds(data), true)
        eq("a valid Id is kept", commands[1]["Id"], "keep0001")
        eq("the second of two equal Ids gets a new one", commands[4]["Id"] != "keep0001" && AppSettings.IsId(commands[4]["Id"]), true)
        eq("a number Id becomes text", commands[6]["Id"] "|" Type(commands[6]["Id"]), "12345678|String")
        ids := Map(), valid := true
        for command in commands
            if (command is Map)
                valid := valid && AppSettings.IsId(command["Id"]), ids[command["Id"]] := true
        eq("all valid and different", valid "|" ids.Count, "1|6")
        eq("lists are separate", data["Snippets"][1]["Id"], "keep0001")
        eq("second pass changes nothing", AppSettings.EnsureIds(data), false)
        eq("IsId", AppSettings.IsId("a1b2c3d4") "|" AppSettings.IsId("A1B2C3D4") "|" AppSettings.IsId("a1b2c3d") "|" AppSettings.IsId(12345678), "1|0|0|0")
        eq("NewId avoids taken", AppSettings.IsId(id := AppSettings.NewId(Map("aaaaaaaa", true))) && id != "aaaaaaaa", true)
        eq("ItemById", AppSettings.ItemById(commands, "keep0001")["Title"] "|" AppSettings.ItemById(commands, "nothere1") "|" AppSettings.ItemById("x", "keep0001"), "a||")
        eq("defaults have no Ids (given when saving)", AppSettings.Defaults()["CustomCommands"][1].Has("Id"), false)
    }

    ; The settings of the Search Window and Keyboard pages live in Window / Keyboard (settings version 7); MoveGroups runs at every load
    static SettingsGroups() {
        eq := (n, a, e) => TestRunner.Equal("SettingsGroups." n, a, e)
        defaults := AppSettings.Defaults()
        eq("moved keys have defaults in the new group only", CoreTests._MovedDefaults(defaults), "")
        data := Map("General", Map("Hotkey", "!q", "TabKey", "Next", "HideOnDeactivate", 0, "CapsLock", "Mode"), "Appearance", Map("Theme", "Dark", "StatusBar", 0)
            , "Features", Map("Recent", Map("Enabled", 1, "RecentCount", 4)))
        eq("moved", AppSettings.MoveGroups(data), true)
        eq("values in the new groups", data["Keyboard"]["TabKey"] "|" data["Keyboard"]["CapsLock"] "|" data["Window"]["HideOnDeactivate"] "|" data["Window"]["StatusBar"] "|" data["Window"]["RecentCount"], "Next|Mode|0|0|4")
        eq("gone from the old places", data["General"].Has("TabKey") "|" data["Appearance"].Has("StatusBar") "|" data["Features"]["Recent"].Has("RecentCount"), "0|0|0")
        eq("other keys stay", data["General"]["Hotkey"] "|" data["Appearance"]["Theme"], "!q|Dark")
        eq("second pass changes nothing", AppSettings.MoveGroups(data), false)
        ; an older ALTRun read the file and filled the old places in with its defaults: the new places win
        data["General"]["TabKey"] := "Complete", data["General"]["HideOnDeactivate"] := 1
        eq("left-overs of an older version removed", AppSettings.MoveGroups(data) "|" data["Keyboard"]["TabKey"] "|" data["Window"]["HideOnDeactivate"] "|" data["General"].Has("TabKey"), "1|Next|0|0")
        empty := Map("General", Map("Hotkey", "!q"))
        eq("no group made without a key to move", AppSettings.MoveGroups(empty) "|" empty.Has("Window") "|" empty.Has("Keyboard"), "0|0|0")
        broken := Map("General", Map("SpaceToRun", 1), "Keyboard", "broken")
        eq("a broken group is replaced", AppSettings.MoveGroups(broken) "|" broken["Keyboard"]["SpaceToRun"], "1|1")
    }

    ; The empty search box's two check boxes (#514): an existing file without ShowRecent keeps what it showed; the old feature switch turned off unchecks both
    static EmptyBoxSettings() {
        eq := (n, a, e) => TestRunner.Equal("EmptyBoxSettings." n, a, e)
        shown(data) => data["Window"].Get("ShowPinned", "-") "|" data["Window"]["ShowRecent"] "|" data["Window"]["RecentCount"]
        data := Map("Window", Map("RecentCount", 4), "Features", Map("Recent", Map("Enabled", 1)))
        eq("count > 0: recent shown", AppSettings._KeepEmptyBox(data) "|" shown(data), "1|-|1|4")
        eq("second pass changes nothing", AppSettings._KeepEmptyBox(data), false)
        data := Map("Window", Map("RecentCount", 0))
        eq("count 0: not shown, default count", AppSettings._KeepEmptyBox(data) "|" shown(data), "1|-|0|5")
        data := Map("Window", Map("RecentCount", 3), "Features", Map("Recent", Map("Enabled", 0, "Pinned", [])))
        eq("feature off: both unchecked, switch back on", AppSettings._KeepEmptyBox(data) "|" shown(data) "|" data["Features"]["Recent"]["Enabled"], "1|0|0|3|1")
        data := Map("Window", Map("ShowPinned", 1, "ShowRecent", 1, "RecentCount", 2), "Features", Map("Recent", Map("Enabled", 1)))
        eq("already there: unchanged", AppSettings._KeepEmptyBox(data) "|" shown(data), "0|1|1|2")
        data := Map("General", Map())
        eq("no Window group yet", AppSettings._KeepEmptyBox(data) "|" shown(data), "1|-|0|5")
    }

    ; "" when every moved key has a default in its new group and none in its old place; else the keys that don't
    static _MovedDefaults(defaults) {
        wrong := ""
        for move in AppSettings.MovedKeys
            if !CoreTests._HasSetting(defaults, [move[3], move[2]]) || CoreTests._HasSetting(defaults, StrSplit(move[1] "." move[2], "."))
                wrong .= move[2] " "
        return wrong
    }

    ; 6 -> 7: Ids, the groups, pinned custom commands with the new Uid
    static SettingsVersion7() {
        eq := (n, a, e) => TestRunner.Equal("SettingsVersion7." n, a, e)
        notepad := Map("Title", "Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "np")
        v6 := Map("SchemaVersion", 6, "General", Map("Hotkey", "!Space", "SpaceToRun", 1, "KeepLastQuery", 1)
            , "Appearance", Map("Placeholder", "Go"), "CustomCommands", [notepad], "Snippets", [Map("Name", "sig", "Keyword", "sig", "Text", "x")]
            , "SyncTasks", [Map("Name", "Backup")]
            , "Features", Map("Recent", Map("RecentCount", 3, "Pinned", [Map("Uid", "custom:file|notepad.exe|", "Kind", "file", "Arg", "notepad.exe")
                , Map("Uid", "system:Lock", "System", "Lock"), Map("Uid", "custom:file|gone.exe|", "Kind", "file", "Arg", "gone.exe")])))
        v7 := SchemaMigration.Upgrade(v6, 6)
        eq("version", v7["SchemaVersion"], AppSettings.CurrentVersion)
        eq("Ids", AppSettings.IsId(notepad["Id"]) "|" AppSettings.IsId(v7["Snippets"][1]["Id"]) "|" AppSettings.IsId(v7["SyncTasks"][1]["Id"]), "1|1|1")
        eq("groups", v7["Keyboard"]["SpaceToRun"] "|" v7["Window"]["KeepLastQuery"] "|" v7["Window"]["Placeholder"] "|" v7["Window"]["RecentCount"], "1|1|Go|3")
        pinned := v7["Features"]["Recent"]["Pinned"]
        eq("pinned command: new Uid", pinned[1]["Uid"], "custom:" notepad["Id"])
        eq("others unchanged (system, deleted command)", pinned[2]["Uid"] "|" pinned[3]["Uid"], "system:Lock|custom:file|gone.exe|")
        eq("missing sections not created", SchemaMigration.Upgrade(Map("SchemaVersion", 6), 6).Count, 1)
        ; a version 7 file read by a version 6 ALTRun: its defaults land in the old places; back on version 7 they go away
        back := Map("SchemaVersion", 7, "General", Map("SpaceToRun", 0), "Keyboard", Map("SpaceToRun", 1))
        AppSettings.MoveGroups(back)
        eq("after going back and forth", back["Keyboard"]["SpaceToRun"] "|" back["General"].Has("SpaceToRun"), "1|0")
    }

    ; 7 -> 8: ContentTypes (from SelectionTypes / a command's Selection), keys no longer read removed, 7-Zip out of Quick Switch's
    ; excluded windows, the remote desktops added to the snippet exclusions. Upgrading, going back to 2026.11.23 and forward, a new installation
    static SettingsVersion8() {
        eq := (n, a, e) => TestRunner.Equal("SettingsVersion8." n, a, e)
        join := (list) => (list is Array) ? TextTools.JoinList(list, ",") : "<" Type(list) ">"
        names(list) {                                                       ; the Name of each item, "a,b"
            text := ""
            for item in (list is Array) ? list : []
                text .= (A_Index > 1 ? "," : "") item["Name"]
            return text
        }

        ; upgrading from version 7
        v7 := Map("SchemaVersion", 7
            , "CustomCommands", [Map("Id", "erp00001", "Title", "ERP", "Type", "Url", "Target", "https://erp.example.com/{query}", "Selection", "PO")
                , Map("Id", "plain001", "Title", "Plain", "Type", "File", "Target", "notepad.exe")]
            , "SelectionTypes", [Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d{8}$"), Map("Name", "MD", "Kind", "File", "Pattern", "md", "OpenCommand", "plain001")]
            , "DelayedStart", [Map("Name", "Old task")]
            , "Extensions", Map("PTTools", Map("RebarSpanWidth", 4000)
                , "QuickSwitch", Map("ExcludeWindows", ["ahk_class SysListView32", " AHK_EXE 7zg.exe ", "ahk_exe Explorer.exe", "ahk_exe 7zFM.exe"]))
            , "Features", Map("Snippets", Map("ExpandExclude", ["ahk_exe mstsc.exe", "AHK_EXE anydesk.exe", "ahk_exe Mine.exe"])))
        v8 := SchemaMigration.Upgrade(v7, 7)
        eq("version", v8["SchemaVersion"], 8)
        eq("types renamed", v8.Has("SelectionTypes") "|" names(v8["ContentTypes"]) "|" v8["ContentTypes"][2]["OpenCommand"], "0|PO,MD|plain001")
        eq("command field renamed", v8["CustomCommands"][1].Has("Selection") "|" v8["CustomCommands"][1]["ContentTypes"] "|" v8["CustomCommands"][2].Has("ContentTypes"), "0|PO|0")
        eq("keys no longer read removed", v8.Has("DelayedStart") "|" v8["Extensions"].Has("PTTools"), "0|0")
        eq("7-Zip's extract window out of the excluded windows (any case and spaces; 7zFM stays)", join(v8["Extensions"]["QuickSwitch"]["ExcludeWindows"])
            , "ahk_class SysListView32,ahk_exe Explorer.exe,ahk_exe 7zFM.exe")
        eq("remote desktops added, only the missing ones, the user's kept", join(v8["Features"]["Snippets"]["ExpandExclude"])
            , "ahk_exe mstsc.exe,AHK_EXE anydesk.exe,ahk_exe Mine.exe,ahk_exe ToDesk.exe,ahk_exe SunloginClient.exe,ahk_exe TeamViewer.exe,ahk_exe rustdesk.exe")
        eq("the 5 remote desktops are the ones added to the defaults by #574", join(SchemaMigration.AddedExpandExclude), "ahk_exe ToDesk.exe,ahk_exe SunloginClient.exe,ahk_exe AnyDesk.exe,ahk_exe TeamViewer.exe,ahk_exe rustdesk.exe")
        emptied := SchemaMigration.Upgrade(Map("SchemaVersion", 7, "Features", Map("Snippets", Map("ExpandExclude", []))), 7)
        eq("an emptied snippet list stays empty", emptied["Features"]["Snippets"]["ExpandExclude"].Length, 0)
        eq("missing sections not created", SchemaMigration.Upgrade(Map("SchemaVersion", 7), 7).Count, 1)

        ; a version 8 file read by 2026.11.23 (version 7): it fills "SelectionTypes" in with its defaults and may write "Selection" on a
        ; command edited there; back on version 8 the new names win and the old keys go away
        back := Map("SchemaVersion", 8, "ContentTypes", [Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d+$")]
            , "SelectionTypes", [Map("Name", "Email", "Kind", "Text", "Pattern", "@")]
            , "CustomCommands", [Map("Title", "Both", "ContentTypes", "PO", "Selection", "Email"), Map("Title", "Old only", "Selection", "IP"), Map("Title", "None")])
        eq("back and forth: changed", AppSettings.RenameContentTypes(back), true)
        eq("back and forth: ContentTypes kept, SelectionTypes removed", names(back["ContentTypes"]) "|" back.Has("SelectionTypes"), "PO|0")
        commands := back["CustomCommands"]
        eq("back and forth: commands", commands[1]["ContentTypes"] "|" commands[1].Has("Selection") "|" commands[2]["ContentTypes"] "|" commands[2].Has("Selection")
            "|" commands[3].Has("ContentTypes"), "PO|0|IP|0|0")
        eq("back and forth: nothing more to do", AppSettings.RenameContentTypes(back), false)

        ; the whole start-up: a version 7 file is upgraded (with a backup), a version 8 file with the old keys is tidied before the
        ; defaults fill it in, and a new installation is written with the new names
        root := A_Temp "\ALTRun-v8-test"
        try DirDelete(root, true)
        DirCreate(root "\Data")
        saved := {File: AppSettings.File, Legacy: AppSettings.LegacyFile, Data: AppSettings.Data, Good: AppSettings._fileGood, Newer: AppSettings.NewerVersion
            , Migrated: AppSettings.MigratedFrom, Imported: AppSettings.ImportedFrom, Moved: AppSettings.MovedFrom, FirstRun: AppSettings.FirstRun}
        write := (data) => (FileExist(AppSettings.File) && FileDelete(AppSettings.File), FileAppend(JSON.Stringify(data), AppSettings.File, "UTF-8-RAW"))
        try {
            AppSettings.File := root "\Data\ALTRun.json", AppSettings.LegacyFile := root "\ALTRun.json"
            AppSettings.NewerVersion := 0, AppSettings.MigratedFrom := 0, AppSettings.ImportedFrom := "", AppSettings.MovedFrom := ""
            old := AppSettings.Defaults()
            old["SchemaVersion"] := 7, old["SelectionTypes"] := [Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d+$")], old.Delete("ContentTypes")
            old["CustomCommands"] := [Map("Id", "erp00001", "Title", "ERP", "Type", "Url", "Target", "https://erp.example.com/{query}", "Selection", "PO")]
            old["Extensions"]["QuickSwitch"]["ExcludeWindows"].Push("ahk_exe 7zG.exe")
            old["DelayedStart"] := []
            write(old)
            AppSettings.Load()
            data := AppSettings.Data
            eq("load 7: upgraded, backed up", AppSettings.MigratedFrom "|" data["SchemaVersion"] "|" (FileExist(SchemaMigration.BackupFile(AppSettings.File, 7)) != ""), "7|8|1")
            eq("load 7: the user's types, not the defaults", names(data["ContentTypes"]) "|" data.Has("SelectionTypes") "|" data["CustomCommands"][1]["ContentTypes"], "PO|0|PO")
            eq("load 7: removed", data.Has("DelayedStart") "|" InStr(join(data["Extensions"]["QuickSwitch"]["ExcludeWindows"]), "7zG"), "0|0")
            written := JSON.Parse(FileRead(AppSettings.File, "UTF-8"))
            eq("load 7: written with the new names", written["SchemaVersion"] "|" written.Has("SelectionTypes") "|" names(written["ContentTypes"]), "8|0|PO")

            back := AppSettings.Defaults()                                  ; as 2026.11.23 saves a version 8 file: its default types under the old name
            back["ContentTypes"] := [Map("Name", "PO", "Kind", "Text", "Pattern", "^PO\d+$")], back["SelectionTypes"] := AppSettings._DefaultContentTypes()
            back["CustomCommands"] := [Map("Id", "erp00001", "Title", "ERP", "Type", "Url", "Target", "https://erp.example.com/{query}", "ContentTypes", "PO", "Selection", "Email")]
            write(back)
            AppSettings.MigratedFrom := 0
            AppSettings.Load()
            data := AppSettings.Data
            eq("back and forth: no upgrade", AppSettings.MigratedFrom, 0)
            eq("back and forth: old keys removed", names(data["ContentTypes"]) "|" data.Has("SelectionTypes") "|" data["CustomCommands"][1].Has("Selection"), "PO|0|0")
            written := JSON.Parse(FileRead(AppSettings.File, "UTF-8"))
            eq("back and forth: written back", written.Has("SelectionTypes") "|" written["CustomCommands"][1].Has("Selection"), "0|0")

            FileDelete(AppSettings.File)                                    ; a new installation
            AppSettings.Load()
            data := AppSettings.Data
            eq("new: first run, version 8", AppSettings.FirstRun "|" data["SchemaVersion"], "1|8")
            eq("new: the default types under the new name", names(data["ContentTypes"]) "|" data.Has("SelectionTypes"), "Email,IP,Coordinates,Text files,Images|0")
            withTypes := 0, oldField := 0
            for command in data["CustomCommands"]
                withTypes += command.Has("ContentTypes"), oldField += command.Has("Selection")
            eq("new: default commands with ContentTypes", withTypes "|" oldField, "5|0")
            eq("new: no keys of old versions", data.Has("DelayedStart") "|" data["Extensions"].Has("PTTools"), "0|0")
            eq("new: 7-Zip not excluded", InStr(join(data["Extensions"]["QuickSwitch"]["ExcludeWindows"]), "7zG"), 0)
            eq("new: all remote desktops in the snippet exclusions", join(data["Features"]["Snippets"]["ExpandExclude"]), join(AppSettings.DefaultExpandExclude))
        } finally {
            AppSettings.File := saved.File, AppSettings.LegacyFile := saved.Legacy, AppSettings.Data := saved.Data, AppSettings._fileGood := saved.Good
            AppSettings.NewerVersion := saved.Newer, AppSettings.MigratedFrom := saved.Migrated, AppSettings.ImportedFrom := saved.Imported
            AppSettings.MovedFrom := saved.Moved, AppSettings.FirstRun := saved.FirstRun
            try DirDelete(root, true)
        }
    }

    ; Knowledge.json version 2: the Uids of custom commands, snippets, sync tasks (by Id) and scripts (by file name)
    static KnowledgeUids() {
        eq := (n, a, e) => TestRunner.Equal("KnowledgeUids." n, a, e)
        data := Map("CustomCommands", [Map("Id", "cmdaaaa1", "Type", "File", "Target", "Notepad.exe", "Title", "Notepad")
                , Map("Id", "cmdbbbb2", "Type", "File", "Target", "notepad.exe", "Title", "Edit notes", "Keyword", "en"), Map("Title", "no id", "Target", "x.exe")]
            , "Snippets", [Map("Id", "snpaaaa1", "Name", "Sig", "Keyword", "sig")], "SyncTasks", [Map("Id", "syncaaa1", "Name", " Backup ")])
        uidMap := Knowledge.LegacyUids(data)
        eq("same old Uid -> both commands", TextTools.JoinList(uidMap["custom:file|notepad.exe|"], ","), "custom:cmdaaaa1,custom:cmdbbbb2")
        eq("snippet and sync", uidMap["snippet:sig|sig"][1] "|" uidMap["sync:backup"][1], "snippet:snpaaaa1|sync:syncaaa1")
        eq("without an Id: nothing", uidMap.Count, 3)
        eq("script path -> file name", Knowledge.NewUids("script:c:\tools\altrun\scripts\backup.ps1", uidMap)[1], "script:backup.ps1")
        eq("others unchanged", Knowledge.NewUids("app:c:\x.lnk", uidMap)[1] "|" Knowledge.NewUids("system:lock", uidMap)[1], "app:c:\x.lnk|system:lock")

        saved := {Picks: Knowledge.Picks, QueryPicks: Knowledge.QueryPicks, Recent: Knowledge.Recent, History: Knowledge.History, Runs: Knowledge.Runs, File: Knowledge.File
            , Everything: Knowledge.EverythingExe, Version: Knowledge.FileVersion, Commands: AppSettings.Data["CustomCommands"]}
        try {
            Knowledge.Picks := Map("custom:file|notepad.exe|", Map("Count", 4, "Last", "20261101120000"), "script:d:\a\scripts\x.ahk", Map("Count", 1, "Last", "20261102120000")
                , "script:c:\b\scripts\x.ahk", Map("Count", 2, "Last", "20261103120000"))
            Knowledge.QueryPicks := Map("no", Map("custom:file|notepad.exe|", 3, "app:c:\n.lnk", 1))
            Knowledge.Recent := [Map("Uid", "custom:file|notepad.exe|", "Kind", "file", "Arg", "notepad.exe")]
            Knowledge.ConvertUids(uidMap)
            eq("picks copied to each command", Knowledge.Picks["custom:cmdaaaa1"]["Count"] "|" Knowledge.Picks["custom:cmdbbbb2"]["Count"] "|" Knowledge.Picks.Has("custom:file|notepad.exe|"), "4|4|0")
            eq("two script paths of one name add up, newest time", Round(Knowledge.Picks["script:x.ahk"]["Count"]) "|" Knowledge.Picks["script:x.ahk"]["Last"], "3|20261103120000")
            eq("query picks", Knowledge.QueryPicks["no"]["custom:cmdbbbb2"] "|" Knowledge.QueryPicks["no"]["app:c:\n.lnk"], "3|1")
            eq("recent: the first command", Knowledge.Recent[1]["Uid"], "custom:cmdaaaa1")

            ; loading a version 1 file: backed up, converted, written as version 2 (from the commands in the settings)
            Knowledge.File := A_Temp "\ALTRun-knowledge-v1-test.json"
            for testFile in [Knowledge.File, Knowledge.V1BackupFile]
                try FileDelete(testFile)
            FileAppend('{"Picks": {"custom:url|https://example.com|": {"Count": 2, "Last": "20261101000000"}}, "QueryPicks": {}, "History": [], "Recent": []}', Knowledge.File, "UTF-8")
            AppSettings.Data["CustomCommands"] := [Map("Id", "exmpl001", "Type", "Url", "Target", "https://example.com", "Title", "Example")]
            Knowledge.Load()
            written := JSON.Parse(FileRead(Knowledge.File, "UTF-8"))
            eq("loaded converted", Knowledge.Picks.Has("custom:exmpl001"), true)
            eq("written as version 2", written["Version"] "|" written["Picks"].Has("custom:exmpl001"), "2|1")
            eq("version 1 backup", FileExist(Knowledge.V1BackupFile) != "" && InStr(FileRead(Knowledge.V1BackupFile, "UTF-8"), "custom:url|https://example.com|") > 0, true)
            Knowledge.Load()
            eq("version 2 isn't converted again", Knowledge.FileVersion "|" Knowledge.Picks["custom:exmpl001"]["Count"], "2|2")
            FileDelete(Knowledge.File)
            FileAppend('{"Version": 3, "Picks": {}}', Knowledge.File, "UTF-8")
            Knowledge.Load(), Knowledge.Save()
            eq("a newer version is kept", JSON.Parse(FileRead(Knowledge.File, "UTF-8"))["Version"], 3)
            ; recent items saved without a Count (before #670, or by an older ALTRun): it starts from how often the item was chosen
            FileDelete(Knowledge.File)
            FileAppend('{"Version": 2, "Picks": {"file:a": {"Count": 7, "Last": "20261101000000"}}, "Recent": [{"Uid": "file:a"}, {"Uid": "file:b"}, {"Uid": "file:c", "Count": 3}]}'
                , Knowledge.File, "UTF-8")
            Knowledge.Load()
            eq("recent counts from the picks", Knowledge.Recent[1]["Count"] "|" Knowledge.Recent[2]["Count"] "|" Knowledge.Recent[3]["Count"], "7|1|3")
            ; the last run of each search (#840): loaded, and saved only for searches still in the history
            FileDelete(Knowledge.File)
            FileAppend('{"Version": 2, "History": ["B Python"], "HistoryRuns": {"b python": {"Uid": "app:python", "How": "ctrl", "Title": "Python"}'
                . ', "old": {"Uid": "x", "How": ""}}}', Knowledge.File, "UTF-8")
            Knowledge.Load()
            eq("history runs loaded", Knowledge.LastRun("B Python")["How"], "ctrl")
            Knowledge.Save()
            written := JSON.Parse(FileRead(Knowledge.File, "UTF-8"))["HistoryRuns"]
            eq("history runs saved", written.Count "|" written["b python"]["Title"], "1|Python")
            ; the Everything last seen running (#909): kept through a save and a load
            Knowledge.EverythingExe := "D:\Tools\Everything\Everything.exe"
            Knowledge.Save(), Knowledge.Load()
            eq("everything path saved and loaded", Knowledge.EverythingExe, "D:\Tools\Everything\Everything.exe")
            FileDelete(Knowledge.File)
            FileAppend('{"Version": 2, "EverythingExe": ["not a path"]}', Knowledge.File, "UTF-8")
            Knowledge.Load()
            eq("everything path: not a text, none", Knowledge.EverythingExe, "")
        } finally {
            for testFile in [Knowledge.File, Knowledge.V1BackupFile]
                try FileDelete(testFile)
            Knowledge.Picks := saved.Picks, Knowledge.QueryPicks := saved.QueryPicks, Knowledge.Recent := saved.Recent, Knowledge.History := saved.History
            Knowledge.Runs := saved.Runs, Knowledge.EverythingExe := saved.Everything
            Knowledge.File := saved.File, Knowledge.FileVersion := saved.Version, AppSettings.Data["CustomCommands"] := saved.Commands
        }
    }

    ; Knowledge.json / Usage.json held by another program at start-up (a sync folder, antivirus software): never written over while they
    ; can't be read, then read and this run's part added. They used to be taken for empty and the next save wiped what was learned
    static DataFilesBusy() {
        eq := (n, a, e) => TestRunner.Equal("DataFilesBusy." n, a, e)
        dir := A_Temp "\ALTRun-busy-test"
        try DirDelete(dir, true)
        DirCreate(dir)
        saved := {Read: SafeFile.readFn, Wait: SafeFile.ReadWaitMs, KFile: Knowledge.File, Picks: Knowledge.Picks, QueryPicks: Knowledge.QueryPicks, Recent: Knowledge.Recent
            , History: Knowledge.History, Runs: Knowledge.Runs, Everything: Knowledge.EverythingExe, Version: Knowledge.FileVersion, UFile: Usage.File, Days: Usage.Days, Since: Usage.Since}
        busy := {On: true}
        SafeFile.readFn := (file, encoding) => busy.On ? CoreTests._ReadFails() : FileRead(file, encoding), SafeFile.ReadWaitMs := 0
        try {
            Knowledge.File := dir "\Knowledge.json"
            before := DateAdd(A_Now, -1, "Hours")
            original := '{"Version": 2, "Picks": {"app:a": {"Count": 5, "Last": "' before '"}, "app:b": {"Count": 2, "Last": "' before '"}}, "QueryPicks": {"aa": {"app:a": 4}}'
                . ', "History": ["old", "aa"], "HistoryRuns": {"old": {"Uid": "app:b", "How": ""}}, "Recent": [{"Uid": "app:b", "Count": 2}, {"Uid": "app:a", "Count": 5}], "EverythingExe": "D:\\E.exe"}'
            FileAppend(original, Knowledge.File, "UTF-8-RAW")
            Knowledge.Load()
            eq("knowledge: noted, nothing learned yet", Knowledge._unread "|" Knowledge.Picks.Count, "1|0")
            Knowledge.Record("aa", "app:a", "ctrl", "A"), Knowledge.Record("new", "app:c")
            Knowledge.Recent := [Map("Uid", "app:c", "Count", 1), Map("Uid", "app:a", "Count", 1)]
            Knowledge.Save()
            eq("knowledge: not written over while it can't be read", FileRead(Knowledge.File, "UTF-8") == original, true)
            busy.On := false
            Knowledge.Save(), Knowledge.Load()
            eq("knowledge: counts add up", Round(Knowledge.Picks["app:a"]["Count"]) "|" Round(Knowledge.Picks["app:b"]["Count"]) "|" Round(Knowledge.Picks["app:c"]["Count"]) "|" Knowledge.QueryPicks["aa"]["app:a"], "6|2|1|5")
            eq("knowledge: the later time", Knowledge.Picks["app:a"]["Last"] > before, true)
            eq("knowledge: this run's history first", TextTools.JoinList(Knowledge.History, ","), "new,aa,old")
            eq("knowledge: last runs", Knowledge.LastRun("aa")["How"] "|" Knowledge.LastRun("old")["Uid"], "ctrl|app:b")
            recent := ""
            for entry in Knowledge.Recent
                recent .= entry["Uid"] "=" entry["Count"] " "
            eq("knowledge: recent items", recent, "app:c=1 app:a=6 app:b=2 ")
            eq("knowledge: the rest", Knowledge.EverythingExe "|" Knowledge._unread, "D:\E.exe|0")
            busy.On := true, Knowledge.Load()                               ; removing something while the file is there but unread
            busy.On := false
            eq("knowledge: a search in the unread file can be removed", Knowledge.RemoveHistory("old") "|" Knowledge.History.Length, "1|2")
            busy.On := true, Knowledge.Load()
            Knowledge.Reset(), busy.On := false, Knowledge.Load()
            eq("knowledge: reset wins over an unread file", Knowledge.Picks.Count "|" Knowledge.History.Length, "0|0")
            FileDelete(Knowledge.File), FileAppend("{broken", Knowledge.File, "UTF-8-RAW")
            Knowledge.Load()
            eq("knowledge: damaged, kept as .bad", Knowledge._unread "|" FileRead(Knowledge.File ".bad", "UTF-8"), "0|{broken")

            Usage.File := dir "\Usage.json", today := FormatTime(, "yyyy-MM-dd"), yesterday := Usage._DaysAgo(1)
            original := '{"Since": "' yesterday '", "Days": {"' yesterday '": {"Show": 3}, "' today '": {"Show": 2}}}'
            FileAppend(original, Usage.File, "UTF-8-RAW")
            busy.On := true, Usage.Load()
            Usage.Count("Show"), Usage.Count("Clipboard"), Usage.Save()
            eq("usage: not written over while it can't be read", FileRead(Usage.File, "UTF-8") == original, true)
            busy.On := false
            Usage.Save(), Usage.Load()
            eq("usage: counts add up", Usage.Since "|" Usage.Days[yesterday]["Show"] "|" Usage.Days[today]["Show"] "|" Usage.Days[today]["Clipboard"], yesterday "|3|3|1")
            busy.On := true, Usage.Load()
            Usage.Clear(), busy.On := false, Usage.Load()
            eq("usage: clear wins over an unread file", Usage.Days.Count, 0)
        } finally {
            for timer in [Knowledge._saveTimer, Usage._saveTimer]
                if IsObject(timer)
                    SetTimer(timer, 0)
            SafeFile.readFn := saved.Read, SafeFile.ReadWaitMs := saved.Wait
            Knowledge.File := saved.KFile, Knowledge.Picks := saved.Picks, Knowledge.QueryPicks := saved.QueryPicks, Knowledge.Recent := saved.Recent, Knowledge.History := saved.History
            Knowledge.Runs := saved.Runs, Knowledge.EverythingExe := saved.Everything, Knowledge.FileVersion := saved.Version, Knowledge._unread := false
            Usage.File := saved.UFile, Usage.Days := saved.Days, Usage.Since := saved.Since, Usage._unread := false
            try DirDelete(dir, true)
        }
    }

    static SettingsKeys() {
        defaults := AppSettings.Defaults(), missing := "", count := 0
        Loop Files, A_ScriptDir "\..\Src\*.ahk", "R" {
            if (A_LoopFileName = "SchemaMigration.ahk" || A_LoopFileName = "AppSettings.ahk")
                continue
            text := RegExReplace(FileRead(A_LoopFileFullPath, "UTF-8"), "m)(^|\s);[^\n]*")      ; comments out
            for setting in CoreTests._SettingPaths(text) {
                count++
                parts := StrSplit(setting, ".")
                if !CoreTests._HasSetting(defaults, parts) && !InStr(text, '.Has("' parts[parts.Length] '")')
                    missing .= setting " (" A_LoopFileName ") "
            }
        }
        TestRunner.True("SettingsKeys.found reads (" count ")", count > 100)
        TestRunner.Equal("SettingsKeys.every read key has a default", missing, "")
        TestRunner.True("SettingsKeys.a typo is caught", !CoreTests._HasSetting(defaults, ["Features", "FileSearch", "Keyword"]))
        TestRunner.True("SettingsKeys.a moved key is caught in its old place", !CoreTests._HasSetting(defaults, ["General", "TabKey"]))
    }

    ; "Features.FileSearch.Keywords"-style paths read in one source file: AppSettings.Feature("X")["Y"], .General["Y"],
    ; a variable holding AppSettings.Feature("X") then var["Y"] in the same method, base := "Extensions.X." + base "Y",
    ; and quoted paths (Preferences binds those)
    static _SettingPaths(text) {
        paths := Map()
        for m in CoreTests._Matches(text, 'AppSettings\.(Feature|Extension)\("(\w+)"\)\["(\w+)"\]')
            paths[CoreTests._Section(m[1]) "." m[2] "." m[3]] := true
        for m in CoreTests._Matches(text, 'AppSettings\.(General|Window|Keyboard|Appearance)(?:\["|\.Get\(")(\w+)"')
            paths[m[1] "." m[2]] := true
        for m in CoreTests._Matches(text, '"((?:Features|Extensions)\.\w+\.\w+|(?:General|Window|Keyboard|Appearance)\.\w+)"')
            paths[m[1]] := true
        for method in StrSplit(text, "static ") {
            for m in CoreTests._Matches(method, '(\w+) := AppSettings\.(Feature|Extension)\("(\w+)"\)')
                for key in CoreTests._Matches(method, '\b' m[1] '\["(\w+)"\]')
                    paths[CoreTests._Section(m[2]) "." m[3] "." key[1]] := true
            if RegExMatch(method, 'base := "((?:Features|Extensions)\.\w+)\."', &b)
                for key in CoreTests._Matches(method, 'base "(\w+)"')
                    paths[b[1] "." key[1]] := true
        }
        list := []
        for settingPath in paths
            list.Push(settingPath)
        return list
    }

    static _Section(kind) => (kind = "Feature") ? "Features" : "Extensions"

    static _Matches(haystack, pattern) {
        found := [], pos := 1
        while (pos := RegExMatch(haystack, pattern, &m, pos))
            found.Push(m), pos += m.Len
        return found
    }

    static _HasSetting(data, parts) {
        for part in parts {
            if !(data is Map) || !data.Has(part)
                return false
            data := data[part]
        }
        return true
    }

    ; Double-tap Ctrl / Shift: only two separate short presses count
    static DoubleTap() {
        eq := (n, a, e) => TestRunner.Equal("DoubleTap." n, a, e)
        saved := [App._tapHeld, App._tapDownAt, App._tapSeen], App._tapHeld := false
        App._TapDown(10000), App._TapDown(10500), App._TapDown(10530)
        eq("held: since the first press", App._tapDownAt, 10000)
        App._TapDown(30000)
        eq("a press long after one whose release wasn't seen: a new one", App._tapDownAt, 30000)
        App._tapHeld := saved[1], App._tapDownAt := saved[2], App._tapSeen := saved[3]
        eq("first tap", App.TapDecision("LControl", "LCtrl", 80, 99999), "first")
        eq("second tap", App.TapDecision("LControl", "LCtrl", 80, 250), "show")
        eq("right ctrl", App.TapDecision("RControl", "RCtrl", 80, 250), "show")
        eq("shift", App.TapDecision("LShift", "LShift", 80, 250), "show")
        eq("too slow", App.TapDecision("LControl", "LCtrl", 80, 900), "first")
        eq("ctrl+c", App.TapDecision("c", "LCtrl", 80, 250), "reset")
        eq("held too long", App.TapDecision("LControl", "LCtrl", 800, 250), "reset")
        eq("default off", AppSettings.Defaults()["General"]["DoubleTap"], "")
        eq("same key twice", App.TapDecision("LShift", "LShift", 80, 250, "LShift"), "show")
        eq("left then right shift: a new first tap", App.TapDecision("RShift", "RShift", 80, 250, "LShift"), "first")
        eq("left then right ctrl", App.TapDecision("RControl", "RCtrl", 80, 250, "LCtrl"), "first")
        eq("left alt", App.TapDecision("LAlt", "LAlt", 80, 250, "LAlt"), "show")
        eq("alt+tab", App.TapDecision("Tab", "LAlt", 80, 250), "reset")
        eq("alt+space (the hotkey) then alt", App.TapDecision("Space", "LAlt", 80, 250), "reset")
        keys(setting) {                                                     ; the hotkeys registered for a DoubleTap setting
            text := ""
            for key in App.TapKeys(setting)
                text .= (text = "" ? "" : " ") key
            return text
        }
        eq("keys: either shift", keys("Shift"), "LShift RShift")
        eq("keys: either ctrl", keys("Ctrl"), "LCtrl RCtrl")
        eq("keys: left shift only", keys("LShift"), "LShift")
        eq("keys: right ctrl only", keys("RCtrl"), "RCtrl")
        eq("keys: off", keys(""), "")
        eq("keys: left alt only", keys("LAlt"), "LAlt")
        eq("keys: no right alt (AltGr)", keys("RAlt") "|" keys("Alt"), "|")
        eq("keys: unknown", keys("Alt"), "")
        ; one tap of the Win key (SingleTap, only in ALTRun.json, #943): the same rule as a tap of double-tap, any time since the last
        single(setting) {
            text := ""
            for key in App.SingleTapKeys(setting)
                text .= (text = "" ? "" : " ") key
            return text
        }
        eq("single: default off", AppSettings.Defaults()["General"]["SingleTap"] "|" single(""), "|")
        eq("single: either win", single("Win"), "LWin RWin")
        eq("single: left win only", single("LWin") "|" single("rwin"), "LWin|rwin")
        eq("single: other keys not taken", single("LCtrl") "|" single("Alt") "|" single("#"), "||")
        eq("single: a tap", App.SingleTapAction("LWin", "LWin", 80), "show")
        eq("single: win+e", App.SingleTapAction("e", "LWin", 80), "")
        eq("single: win+e held", App.SingleTapAction("e", "LWin", 800), "")
        eq("single: held alone -> the Start menu", App.SingleTapAction("LWin", "LWin", 800), "start")
        eq("single: right win", App.SingleTapAction("RWin", "RWin", 80), "show")
        eq("single: at the limit still a tap", App.SingleTapAction("LWin", "LWin", App.TapHoldMs), "show")
        ; in games (DoubleTapNotInGames): ignored over exclusive full screen or a program holding the mouse, never over ALTRun / the desktop
        eq("games: default on", AppSettings.Defaults()["General"]["DoubleTapNotInGames"], 1)
        ignored := (facts) => App.GameReason(facts) != ""
        eq("games: a normal window", ignored(game()), false)
        eq("games: exclusive full screen", ignored(game("Exclusive")), true)
        eq("games: hidden and confined", ignored(game("CursorHidden", "Confined")), true)
        eq("games: hidden and captured", ignored(game("CursorHidden", "Captured")), true)
        eq("games: confined but the pointer shows (dragging)", ignored(game("Confined", "Captured")), false)
        eq("games: hidden, covering the screen", ignored(game("CursorHidden", "CoversMonitor")), true)
        eq("games: hidden while typing at full screen (Windows' setting)", ignored(game("CursorHidden", "CoversMonitor", "HideWhileTyping")), false)
        eq("games: hidden while typing, but confined", ignored(game("CursorHidden", "Confined", "HideWhileTyping")), true)
        eq("games: hidden in a window, not covering", ignored(game("CursorHidden")), false)
        eq("games: ALTRun / desktop in front", ignored(game("Own", "Exclusive", "CursorHidden", "Confined")), false)
        eq("games: reason names the program", InStr(App.GameReason(game("Exclusive")), "game.exe") > 0, true)
        game(props*) {                                                      ; the facts of a window of game.exe, with props set to true
            facts := {Own: false, Program: "game.exe", Exclusive: false, CursorHidden: false, Confined: false, Captured: false
                    , CoversMonitor: false, HideWhileTyping: false}
            for prop in props
                facts.%prop% := true
            return facts
        }
    }

    ; Several keywords in the keyword field (comma-separated): web searches, custom commands, snippets work with any of them; hints and completion use the one typed (the first if none)
    static MultipleKeywords() {
        eq := (n, a, e) => TestRunner.Equal("MultipleKeywords." n, a, e)
        eq("split", TextTools.JoinList(SearchQuery.Keywords(" g , ㅎ,,google，구글 "), ","), "g,ㅎ,google,구글")
        eq("empty", SearchQuery.Keywords("").Length "|" SearchQuery.Keywords(" , ").Length, "0|0")
        eq("matched keyword", SearchQuery("ㅎ hello").MatchKeyword(["g", "ㅎ"], &term, &matched) ? matched "|" term : "no", "ㅎ|hello")

        options := AppSettings.Feature("WebSearch"), savedEngines := options["Engines"]
        options["Engines"] := [Map("Id", "multi", "Keyword", "gg, ㅎㅎ", "Title", "Multi", "Url", "https://x.test/?q={query}")]
        items := WebSearchProvider.Search(SearchQuery("ㅎㅎ hello"))
        eq("web: second keyword", items.Length "|" items[1].Arg "|" items[1].AutoComplete, "1|https://x.test/?q=hello|ㅎㅎ hello")
        items := WebSearchProvider.Search(SearchQuery("GG"))
        eq("web: first keyword, any case", items.Length "|" items[1].Valid, "1|0")
        eq("web: waiting hint", items[1].Subtitle, I18n.T("Search.TypeAfter", "gg"))
        eq("web: whole text is not a keyword", WebSearchProvider.Search(SearchQuery("gg, x")).Length, 0)
        eq("web: fallback uses first", WebSearchProvider.ItemFor(options["Engines"][1], "a").AutoComplete, "gg a")
        eq("web: help example", HelpProvider._Args("WebSearch")[1], "gg")
        options["Engines"] := savedEngines

        saved := AppSettings.Data["CustomCommands"]
        AppSettings.Data["CustomCommands"] := [
            Map("Title", "Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "np, ㅜㅔ"),
            Map("Title", "Jira", "Type", "Url", "Target", "https://jira.test/{query}", "Arguments", "", "Keyword", "jira, ㅓㅑㄱㅁ")]
        CustomCommandProvider._ResetNarrowing()
        top(text) {
            items := ProviderRegistry.SortByScore(CustomCommandProvider.Search(SearchQuery(text)))
            return items.Length ? items[1].Title "|" items[1].Score : ""
        }
        eq("command: first keyword", top("np"), "Notepad|115")
        eq("command: second keyword", top("ㅜㅔ"), "Notepad|115")
        items := CustomCommandProvider.Search(SearchQuery("ㅓㅑㄱㅁ ABC-1"))
        eq("command: query after second keyword", items.Length "|" items[1].Arg "|" items[1].AutoComplete, "1|https://jira.test/ABC-1|ㅓㅑㄱㅁ ABC-1")
        item := CustomCommandProvider._ToItem(AppSettings.Data["CustomCommands"][2], 50)
        eq("command: hint uses first", item.AutoComplete "|" (InStr(item.Subtitle, I18n.T("Search.TypeAfter", "jira")) = 1), "jira |1")
        ; One keyword for several commands (a hotkey "po {selection}" lists only these, see Usage "A hotkey for one content type")
        AppSettings.Data["CustomCommands"].Push(Map("Title", "ERP order", "Type", "Url", "Target", "https://erp.test/?id={query}", "Arguments", "", "Keyword", "po")
            , Map("Title", "WMS order", "Type", "Url", "Target", "https://wms.test/{query}", "Arguments", "", "Keyword", "po"))
        CustomCommandProvider._ResetNarrowing()
        items := CustomCommandProvider.Search(SearchQuery("po PO12345678"))
        eq("command: shared keyword lists each, only them", items.Length "|" items[1].Title "|" items[1].Arg "|" items[2].Title "|" items[2].Arg "|" items[1].Exclusive "|" items[2].Exclusive
            , "2|ERP order: PO12345678|https://erp.test/?id=PO12345678|WMS order: PO12345678|https://wms.test/PO12345678|1|1")
        AppSettings.Data["CustomCommands"] := saved
        CustomCommandProvider._ResetNarrowing()

        savedSnippets := AppSettings.Data["Snippets"]
        AppSettings.Data["Snippets"] := [Map("Name", "Signature", "Keyword", "sig, ㄴㅑㅎ", "Text", "Best regards", "AutoExpand", 1)]
        found := (text) => SnippetProvider.Search(SearchQuery(text)).Length
        eq("snippet: each keyword", found("sig") "|" found("ㄴㅑㅎ") "|" found("signature"), "1|1|1")
        ; "sni": the snip keyword's hint at the end of the list; "snip" alone lists the snippets (no hint)
        hint := SnippetProvider.Search(SearchQuery("sni"))
        eq("snippet keyword start: hint", hint.Length "|" hint[1].Valid "|" hint[1].AutoComplete "|" hint[1].Score, "1|0|snip |" ResultItem.KeywordPrefixHintScore)
        listed := SnippetProvider.Search(SearchQuery("snip"))
        eq("snippet keyword alone: the snippets", listed.Length "|" listed[1].Title, "1|Signature")
        AppSettings.Data["Snippets"] := savedSnippets
    }

    ; The hint row for a built-in keyword: can't run, completes "keyword ", typed in full / only the start typed decide the score
    static KeywordHint() {
        eq := (n, a, e) => TestRunner.Equal("KeywordHint." n, a, e)
        hint := ResultItem.KeywordHint("Find scripts by name", "script", "res:imageres.dll,-5323")
        eq("typed in full", hint.Valid "|" hint.AutoComplete "|" hint.Subtitle "|" hint.Score, "0|script |script ...|" ResultItem.KeywordHintScore)
        eq("only the start typed", ResultItem.KeywordHint("t", "script", "", true).Score, ResultItem.KeywordPrefixHintScore)
        eq("own subtitle", ResultItem.KeywordHint("t", "open", "", false, "'... / open ...").Subtitle, "'... / open ...")
        eq("no keyword: nothing to complete", ResultItem.KeywordHint("t", "", "").AutoComplete, "")
        eq("the start after every match", ResultItem.KeywordPrefixHintScore < ResultItem.KeywordHintScore, true)
    }

    ; Data folder: "DataLocation" in ALTRun.json at the default location (environment variables, relative paths); setting / back to default
    static DataLocation() {
        eq := (n, a, e) => TestRunner.Equal("DataLocation." n, a, e)
        eq("full: absolute", Path.Full("C:\Sync\ALTRun\"), "C:\Sync\ALTRun")
        eq("full: env", Path.Full("%SystemRoot%\Temp"), A_WinDir "\Temp")
        eq("full: relative", Path.Full("..\Shared\Data", "C:\Apps\ALTRun"), "C:\Apps\Shared\Data")
        eq("full: builtin", Path.Full("A_AppData\ALTRun"), A_AppData "\ALTRun")
        eq("missing env: none", Path.MissingEnv("%SystemRoot%\Temp\Data-%COMPUTERNAME%"), "")
        eq("missing env: found", Path.MissingEnv("%SystemRoot%\%ALTRUN_TEST_NO_VAR%\Data"), "ALTRUN_TEST_NO_VAR")
        eq("missing env: a lone percent sign", Path.MissingEnv("C:\100% done"), "")
        root := A_Temp "\ALTRun-location-test"
        try DirDelete(root, true)
        DirCreate(root "\user\Data")
        saved := {Portable: AppSettings.Portable, UserDir: AppSettings.UserDir, DataDir: AppSettings.DataDir
            , Location: AppSettings.DataLocation, Missing: AppSettings.DataLocationMissing}
        AppSettings.Portable := false, AppSettings.UserDir := root "\user"   ; default location = root\user\Data
        settingsFile := root "\user\Data\ALTRun.json"
        eq("default when not portable", AppSettings.DefaultDataDir(), root "\user\Data")
        eq("no settings settingsFile", AppSettings.ResolveDataDir(), root "\user\Data")
        FileAppend('{"General": {"Hotkey": "!Space"}, "Snippets": [{"Text": "\"DataLocation\": \"X:\\\\fake\""}]}', settingsFile, "UTF-8")
        eq("no key (text in a snippet does not count)", AppSettings.ResolveDataDir(), root "\user\Data")
        FileDelete(settingsFile)
        FileAppend('{"General": {}, "DataLocation": "D:\\OneDrive\\ALTRun\\"}', settingsFile, "UTF-8")
        eq("key", AppSettings.ResolveDataDir(), "D:\OneDrive\ALTRun")
        FileDelete(settingsFile)
        FileAppend('{"DataLocation": "%SystemRoot%\\Temp"}', settingsFile, "UTF-8")
        eq("environment variable", AppSettings.ResolveDataDir(), A_WinDir "\Temp")
        eq("environment variable: kept as written", AppSettings.DataLocation "|" AppSettings.DataLocationMissing, "%SystemRoot%\Temp|")
        FileDelete(settingsFile)
        FileAppend('{"DataLocation": "%ALTRUN_TEST_NO_VAR%\\ALTRun\\Data"}', settingsFile, "UTF-8")   ; e.g. %OneDrive% on a PC without OneDrive
        eq("variable this PC doesn't have = default", AppSettings.ResolveDataDir(), root "\user\Data")
        eq("variable this PC doesn't have: reported", AppSettings.DataLocation "|" AppSettings.DataLocationMissing
            , "%ALTRUN_TEST_NO_VAR%\ALTRun\Data|ALTRUN_TEST_NO_VAR")
        FileDelete(settingsFile)
        FileAppend('{"DataLocation": ""}', settingsFile, "UTF-8")
        eq("empty = default", AppSettings.ResolveDataDir(), root "\user\Data")
        eq("empty = default: nothing to show", AppSettings.DataLocation "|" AppSettings.DataLocationMissing, "|")
        FileDelete(settingsFile)

        AppSettings.DataDir := "E:\Elsewhere"                                ; settings from elsewhere in use: only the file at the default location changes
        FileAppend('{"General": {"Hotkey": "!r"}}', settingsFile, "UTF-8")
        AppSettings.SetDataLocation("E:\Sync\ALTRun")
        data := JSON.Parse(FileRead(settingsFile, "UTF-8"))
        eq("set: key added, other settings kept", data["DataLocation"] "|" data["General"]["Hotkey"], "E:\Sync\ALTRun|!r")
        eq("set: resolves", AppSettings.ResolveDataDir(), "E:\Sync\ALTRun")
        AppSettings.SetDataLocation("")
        data := JSON.Parse(FileRead(settingsFile, "UTF-8"))
        eq("reset: key removed", data.Has("DataLocation") "|" data["General"]["Hotkey"], "0|!r")
        AppSettings.SetDataLocation("E:\Sync\ALTRun"), AppSettings.SetDataLocation(AppSettings.DefaultDataDir())
        eq("default folder = reset", JSON.Parse(FileRead(settingsFile, "UTF-8")).Has("DataLocation"), 0)
        FileDelete(settingsFile)
        AppSettings.SetDataLocation("")
        eq("reset without a settingsFile: nothing written", FileExist(settingsFile) ? "exists" : "missing", "missing")
        AppSettings.SetDataLocation("E:\Sync\ALTRun")
        eq("set without a settingsFile: creates it", AppSettings.ResolveDataDir(), "E:\Sync\ALTRun")

        AppSettings.SetDataLocation("%SystemRoot%\Temp")
        eq("set with a variable: written as it is", JSON.Parse(FileRead(settingsFile, "UTF-8"))["DataLocation"], "%SystemRoot%\Temp")
        AppSettings.SetDataLocation("%APPDATA%\ALTRun\Data")                 ; not the default here (UserDir is the test folder): kept
        eq("set: another folder written with a variable", AppSettings.ResolveDataDir(), A_AppData "\ALTRun\Data")

        AppSettings.DataDir := saved.DataDir, AppSettings.Portable := saved.Portable, AppSettings.UserDir := saved.UserDir
        AppSettings.DataLocation := saved.Location, AppSettings.DataLocationMissing := saved.Missing
        eq("default when portable", AppSettings.DefaultDataDir(), A_ScriptDir "\Data")

        ; The dialog of Preferences → Advanced → Change Location...: what each place means, the places offered on this PC
        eq("kind: per computer", PrefsToolPages.DataFolderKind("%OneDrive%\ALTRun\Data-%COMPUTERNAME%"), "Computer")
        eq("kind: per user", PrefsToolPages.DataFolderKind("D:\Sync\ALTRun\Data-%USERNAME%"), "User")
        eq("kind: shared", PrefsToolPages.DataFolderKind("D:\Sync\ALTRun\Data"), "Shared")
        eq("kind: the default as offered", PrefsToolPages.DataFolderKind(PrefsToolPages.DefaultDataFolderText()), "Default")
        has := (list, value) => CoreTests._Has(list, value)
        oneDrive := EnvGet("OneDrive"), business := EnvGet("OneDriveCommercial")
        EnvSet("OneDrive", root), EnvSet("OneDriveCommercial", root)
        presets := PrefsToolPages.DataFolderPresets()
        eq("presets: OneDrive shared and per computer", has(presets, "%OneDrive%\ALTRun\Data") "|" has(presets, "%OneDrive%\ALTRun\Data-%COMPUTERNAME%"), "1|1")
        eq("presets: work OneDrive only when it is another one", has(presets, "%OneDriveCommercial%\ALTRun\Data"), 0)
        eq("presets: the default last", presets[presets.Length], PrefsToolPages.DefaultDataFolderText())
        EnvSet("OneDrive"), EnvSet("OneDriveCommercial", root "\work")
        presets := PrefsToolPages.DataFolderPresets()
        eq("presets: no OneDrive on this PC", has(presets, "%OneDrive%\ALTRun\Data") "|" has(presets, "%OneDriveCommercial%\ALTRun\Data"), "0|1")
        for each in presets
            eq("presets: every one usable here (" each ")", Path.MissingEnv(each), "")
        (oneDrive = "") ? EnvSet("OneDrive") : EnvSet("OneDrive", oneDrive)
        (business = "") ? EnvSet("OneDriveCommercial") : EnvSet("OneDriveCommercial", business)
        DirDelete(root, true)
    }

    ; A drive root as the data folder, with ALTRun running from a folder on that drive ("D:" alone means that folder to Windows): a free
    ; drive letter stands for a folder of its own
    static DataLocationRoot() {
        eq := (n, a, e) => TestRunner.Equal("DataLocationRoot." n, a, e)
        eq("root text", Path.WithRoot("D:") "|" Path.WithRoot("D:\") "|" Path.WithRoot("D:\x") "|" Path.WithRoot("\\server\share") "|" Path.WithRoot(""), "D:\|D:\|D:\x|\\server\share|")
        names := 0, missing := ""                                             ; every file the source writes to the data folder is in the pattern
        Loop Files A_ScriptDir "\..\Src\*.ahk", "R" {
            text := FileRead(A_LoopFileFullPath, "UTF-8"), pos := 1
            while (pos := RegExMatch(text, 'DataDir "\\([\w.]+\.(?:json|bin))"', &m, pos))
                pos += m.Len, names++, missing .= RegExMatch(m[1], PrefsToolPages.DataFilePattern) ? "" : m[1] " "
        }
        eq("files in the source", (names >= 10) "|" missing, "1|")
        for name in ["ALTRun.json.bak", "ALTRun.json.bad", "ALTRun.reset.backup.json", "Knowledge.v1.backup.json", "ClipboardHistory.json.bad"]
            eq("a backup is ALTRun's: " name, RegExMatch(name, PrefsToolPages.DataFilePattern), 1)
        for name in ["package.json", "ALTRun.exe", "ALTRun.ahk", "MyUsage.json", "Usage.json.txt"]
            eq("not ALTRun's data: " name, RegExMatch(name, PrefsToolPages.DataFilePattern), 0)
        root := A_Temp "\ALTRun-drive-root-test", workingDir := A_WorkingDir, drive := SubStr(A_Temp, 1, 2)
        SetWorkingDir(A_Temp)
        eq("full: root", Path.Full(drive "\") "|" Path.Full(drive) "|" Path.Full(drive "\Data\"), drive "|" drive "|" drive "\Data")
        SetWorkingDir(workingDir), drive := ""
        if DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            return                                                          ; Wine doesn't show a drive letter made this way
        try DirDelete(root, true)
        DirCreate(root "\drive\Tools"), DirCreate(root "\data\Icons"), DirCreate(root "\copy")
        for letter in ["R", "S", "T", "U", "V", "W"]
            if (!DirExist(letter ":\") && DllCall("DefineDosDeviceW", "UInt", 0, "Str", letter ":", "Str", root "\drive")) {
                drive := letter ":"
                break
            }
        eq("a drive for the test", drive != "" && DirExist(drive "\Tools") != "", true)
        if (drive = "")
            return
        try {
            SetWorkingDir(drive "\Tools")
            FileAppend("{}", root "\data\ALTRun.json"), FileAppend("i", root "\data\Icons\a.ico")
            PrefsToolPages._CopyData(root "\data", Path.Full(drive "\"))
            eq("copied to the root", (FileExist(root "\drive\ALTRun.json") != "") "|" (FileExist(root "\drive\Icons\a.ico") != "") "|" (FileExist(root "\drive\Tools\ALTRun.json") != ""), "1|1|0")
            ; from the root: ALTRun's files, its clipboard folder and the icons its settings use, nothing else on the drive
            for name in ["ALTRun.v7.backup.json", "Usage.json", "FileIndex.bin", "Clipboard\1.png", "MyIcons\b.png", "MyIcons\other.png", "Tools\big.iso", "notes.json"] {
                SplitPath(root "\drive\" name, , &folder)
                DirCreate(folder), FileAppend("x", root "\drive\" name)
            }
            settings := Map("CustomCommands", [Map("Title", "b", "Icon", '"MyIcons\b.png"'), Map("Title", "gone", "Icon", "Icons\gone.png")]
                , "Features", Map("WebSearch", Map("Engines", [Map("Icon", "Icons\a.ico"), Map("Icon", "res:shell32.dll,-1"), Map("Icon", "C:\x.ico")])))
            for from in [drive, drive "\"] {
                try DirDelete(root "\copy", true)
                PrefsToolPages._CopyData(from, root "\copy", settings)
                copied := ""
                Loop Files root "\copy\*", "FR"
                    copied .= SubStr(A_LoopFilePath, StrLen(root "\copy\") + 1) "`n"      ; not A_LoopFileFullPath: the long form of a short A_Temp (RUNNER~1)
                eq("copied from the root (" StrLen(from) ")", StrReplace(RTrim(Sort(copied), "`n"), "`n", "|")
                    , "ALTRun.json|ALTRun.v7.backup.json|Clipboard\1.png|FileIndex.bin|Icons\a.ico|MyIcons\b.png|Usage.json")
            }
            try DirDelete(root "\copy", true)
            PrefsToolPages._CopyData(drive "\MyIcons", root "\copy", settings)
            eq("another folder: all of it", (FileExist(root "\copy\b.png") != "") "|" (FileExist(root "\copy\other.png") != ""), "1|1")

            settingsFile := root "\location.json"
            eq("location: root", location(drive "\"), drive)
            FileAppend("{}", root "\drive\Tools\ALTRun.json")
            eq("location: written as D: before, data in the root", location(drive), drive)
            FileDelete(root "\drive\ALTRun.json")
            eq("location: written as D: before, data in ALTRun's folder", location(drive), drive "\Tools")
            eq("location: D:\ is always the root", location(drive "\"), drive)
            FileDelete(root "\drive\Tools\ALTRun.json")
            eq("location: no data anywhere", location(drive), drive)
        } finally {
            SetWorkingDir(workingDir)
            DllCall("DefineDosDeviceW", "UInt", 2, "Str", drive, "Ptr", 0)       ; DDD_REMOVE_DEFINITION
            try DirDelete(root, true)
        }

        location(text) {
            try FileDelete(settingsFile)
            FileAppend(JSON.Stringify(Map("DataLocation", text)), settingsFile, "UTF-8")
            return AppSettings.DataLocationIn(settingsFile, , , drive "\Tools")
        }
    }

    static _Has(list, value) {
        for each in list
            if (each == value)
                return 1
        return 0
    }

    ; Calculator: number bases and date arithmetic
    static CalcBasesDates() {
        eq := (n, a, e) => TestRunner.Equal("CalcBasesDates." n, a, e)
        first(text) {
            items := CalculatorProvider.Search(SearchQuery(text))
            return items.Length ? items[1].Title : ""
        }
        eq("hex in", first("255 in hex"), "FF")
        eq("to dec", first("0xff to dec"), "255")
        eq("bin", first("10 in bin"), "1010")
        eq("oct", first("0o17 in dec"), "15")
        items := CalculatorProvider.Search(SearchQuery("0b1010"))
        eq("prefixed alone: three forms", items.Length "|" items[1].Title "|" items[2].Title "|" items[3].Title, "3|10|0xA|0b1010")
        eq("plain number not a base", first("255"), "")
        eq("zero", CalculatorProvider.ToBase(0, 16), "0")
        eq("big", CalculatorProvider.ParseInteger("0xFFFFFFFF"), 4294967295)
        eq("too big", CalculatorProvider.ParseInteger("0x" "FFFFFFFFFFFFFFFFFF"), "")

        date := (text) => (items := CalculatorProvider._Dates(text, "20261004")).Length ? SubStr(items[1].Title, 1, 10) : ""
        eq("today + days", date("today + 30 days"), "2026-11-03")
        eq("today - weeks", date("today - 2w"), "2026-09-20")
        eq("chinese units", date("今天 + 1 年"), "2027-10-04")
        eq("months clamp", date("2026-01-31 + 1 month"), "2026-02-28")
        eq("leap year", date("2028-01-31 + 1m"), "2028-02-29")
        eq("months back across year", date("2026-02-15 - 3 months"), "2025-11-15")
        eq("date difference", CalculatorProvider._Dates("2026-12-25 - today", "20261004")[1].Title, I18n.T("Calc.Days", 82))
        eq("invalid date", date("2026-02-30 + 1d"), "")
        eq("normal math still works", first("12*(3+4)"), "84")
    }

    ; Quitting / restarting waits until Enter is let go (Total Commander opened a properties window when ALTRun exited with Enter held)
    ; "Launch ALTRun at login" turned off in Task Manager → Startup apps: Preferences shows it off; ticking it turns it on there again
    static LaunchAtLoginTaskManager() {
        eq := (n, a, e) => TestRunner.Equal("LaunchAtLoginTaskManager." n, a, e)
        name := "ALTRun unit test.lnk"                                      ; a value of its own: the real ALTRun.lnk entry is left alone
        key := App.StartupApprovedKey
        try {
            try RegDelete(key, name)
            eq("no entry: on", App.LaunchOffInTaskManager(name), false)
            eq("on: nothing written", App.TurnOnInTaskManager(name), false)
            RegWrite(StartupApproved.Data(true), "REG_BINARY", key, name)
            eq("turned off in Task Manager", App.LaunchOffInTaskManager(name), true)
            eq("turned on again", App.TurnOnInTaskManager(name) "|" App.LaunchOffInTaskManager(name) "|" RegRead(key, name), "1|0|020000000000000000000000")
        } finally {
            try RegDelete(key, name)
        }
        working := Map("General", Map("LaunchAtLogin", 1))
        PreferencesWindow.ShowActualStartup(working, false)
        eq("Preferences: on", working["General"]["LaunchAtLogin"], 1)
        PreferencesWindow.ShowActualStartup(working, true)
        eq("Preferences: off in Task Manager shows off", working["General"]["LaunchAtLogin"], 0)
    }

    ; Errors nothing caught after start-up: logged even with the log off, with the place and stack; handled (no dialog) unless they end the
    ; script. Also for real: an error thrown in a timer is caught by the installed handler, logged, and the test run goes on
    static UncaughtErrors() {
        eq := (n, a, e) => TestRunner.Equal("UncaughtErrors." n, a, e)
        logFile := A_Temp "\ALTRunErrorTest.log"
        read := () => FileExist(logFile) ? FileRead(logFile, "UTF-8") : ""
        saved := [Logger.Enabled, Logger.File, Logger.Immediate, ErrorHandler.Count]
        Logger.Close()
        try FileDelete(logFile)
        Logger.Enabled := false, Logger.Immediate := true, Logger.File := logFile
        handler := (thrown, mode) => ErrorHandler.Handle(thrown, mode, false)
        try {
            try throw ValueError("bad value", , "the extra")
            catch as err
                caught := err
            eq("handled", ErrorHandler.Handle(caught, "Exit", false), 1)
            text := read()
            eq("logged with the log off", InStr(text, "[ERR] Uncaught error (Exit): ValueError: bad value (the extra) at CoreTests.ahk:") > 0, true)
            eq("with the stack", InStr(text, "stack: ") > 0, true)
            eq("one line", StrSplit(Trim(text, "`r`n"), "`r`n").Length, 1)
            eq("log still off", Logger.Enabled, false)
            eq("ending the script: AutoHotkey's dialog", ErrorHandler.Handle(caught, "ExitApp", false), 0)
            eq("thrown string", ErrorHandler.Describe("oops") "|" ErrorHandler.Summary("oops"), "thrown value: oops|oops")
            eq("summary", ErrorHandler.Summary(caught), "bad value")
            OnError(handler, -1)                                            ; before the test runner's own handler (which ends the run)
            SetTimer(ThrowForTest, -1)
            Sleep(200)
            eq("from a timer: caught and logged", InStr(read(), "Error: thrown in a timer") > 0, true)
            ; the same error 1000 times (a timer failing every second): the first 5 in full, then only counted; the count on WriteCounts
            Logger.Close()
            try FileDelete(logFile)
            Loop 1000 {
                try throw Error("again and again")
                catch as err
                    ErrorHandler.Handle(err, "Exit", false)
            }
            lines := StrSplit(Trim(read(), "`r`n"), "`r`n")
            eq("1000 times: 5 lines", lines.Length, 5)
            eq("the 5th says the rest is counted", InStr(lines[5], "only counted") > 0, true)
            ErrorHandler.WriteCounts()
            lines := StrSplit(Trim(read(), "`r`n"), "`r`n")
            eq("then one line with the count", lines.Length "|" (RegExMatch(lines[6], "Uncaught error at CoreTests\.ahk:\d+: 995 more since the last note \(1000 since start-up\)") > 0), "6|1")
            ErrorHandler.WriteCounts()
            eq("nothing more to write", StrSplit(Trim(read(), "`r`n"), "`r`n").Length, 6)
            ErrorHandler.Handle(ValueError("elsewhere"), "Exit", false)
            eq("a different place is written in full", InStr(read(), "ValueError: elsewhere") > 0, true)
        } finally {
            OnError(handler, 0)
            Logger.Close()
            try FileDelete(logFile)
            Logger.Enabled := saved[1], Logger.File := saved[2], Logger.Immediate := saved[3], ErrorHandler.Count := saved[4]
            ErrorHandler._places := Map()
        }
    }

    ; ALTRun.json.bak: each save keeps the previous file; when ALTRun.json can't be read, the backup is offered (yes: used and written
    ; back, no: the defaults); a file that didn't read is never copied over the backup. Also how long a safe save takes (printed, not checked)
    static SettingsBackup() {
        eq := (n, a, e) => TestRunner.Equal("SettingsBackup." n, a, e)
        dir := A_Temp "\ALTRun-backup-test"
        try DirDelete(dir, true)
        DirCreate(dir)
        saved := {File: AppSettings.File, Data: AppSettings.Data, Good: AppSettings._fileGood, Restored: AppSettings.Restored, Ask: AppSettings._askFn, Notice: AppSettings._noticeFn}
        asked := [], noticed := []
        AppSettings._askFn := (text) => (asked.Push(text), asked.Length = 1)    ; yes the first time, then no
        AppSettings._noticeFn := (text) => noticed.Push(text)
        read := (file) => FileExist(file) ? JSON.Parse(FileRead(file, "UTF-8"))["A"] : "none"
        try {
            AppSettings.File := dir "\ALTRun.json", AppSettings._fileGood := false, AppSettings.Restored := false
            AppSettings.Data := Map("A", 1), AppSettings.Save()
            eq("first save: no backup", read(AppSettings.BackupFile), "none")
            AppSettings.Data := Map("A", 2), AppSettings.Save()
            eq("second save: the previous one kept", read(AppSettings.File) "|" read(AppSettings.BackupFile), "2|1")
            FileDelete(AppSettings.File), FileAppend("{broken", AppSettings.File)
            data := AppSettings._ReadFile()
            eq("broken: backup offered and used", (data is Map ? data["A"] : "?") "|" AppSettings.Restored "|" asked.Length, "1|1|1")
            eq("broken file kept as .bad", FileExist(AppSettings.File ".bad") != "" && InStr(asked[1], AppSettings.File ".bad") > 0, true)
            AppSettings.Restored := false
            FileAppend("{broken again", AppSettings.File)
            data := AppSettings._ReadFile()
            eq("declined: the defaults", data.Count "|" AppSettings.Restored "|" asked.Length, "0|0|2")
            FileAppend("{still broken", AppSettings.File), AppSettings._fileGood := false
            AppSettings.Data := Map("A", 3), AppSettings.Save()
            eq("a file that didn't read isn't copied over the backup", read(AppSettings.BackupFile), 1)
            FileDelete(AppSettings.BackupFile), FileAppend("{broken", AppSettings.BackupFile)
            FileDelete(AppSettings.File), FileAppend("{broken", AppSettings.File)
            AppSettings._ReadFile()
            eq("no usable backup: the old notice", asked.Length "|" noticed.Length, "2|1")
            text := ""
            Loop 2000
                text .= "line " A_Index " of the settings`n"
            started := A_TickCount
            Loop 20 {                                                       ; as before: no flush, a plain replace
                out := FileOpen(dir "\timing.json.tmp", "w", "UTF-8-RAW"), out.Write(text), out.Close()
                FileMove(dir "\timing.json.tmp", dir "\timing.json", true)
            }
            before := Round((A_TickCount - started) / 20, 1), started := A_TickCount
            Loop 20
                SafeFile.WriteText(dir "\timing.json", text)
            FileAppend("NOTE SafeFile: " before " ms before, " Round((A_TickCount - started) / 20, 1) " ms flushed, per write of " Round(StrLen(text) / 1024) " KB`n", "*")
        } finally {
            AppSettings.File := saved.File, AppSettings.Data := saved.Data, AppSettings._fileGood := saved.Good, AppSettings.Restored := saved.Restored
            AppSettings._askFn := saved.Ask, AppSettings._noticeFn := saved.Notice
            try DirDelete(dir, true)
        }
    }

    static ExitAfterEnter() {
        eq := (n, a, e) => TestRunner.Equal("ExitAfterEnter." n, a, e)
        pauses := 0
        pauser := (ms) => (pauses++, Sleep(ms))
        eq("not held: no wait", App.WaitForEnterUp(2000, () => false, pauser) "|" pauses, "0|0")
        checks := 0
        waited := App.WaitForEnterUp(2000, () => ++checks <= 3, pauser)       ; held for the first 3 checks
        eq("held: waits until let go", pauses = 3 && waited > 0 && waited < 1000, true)
        input := Buffer(40, 0)                                              ; Enter typed by a remote desktop tool: SendInput, marked as Chrome Remote Desktop marks it
        inject := (up) => (NumPut("UInt", 1, input, 0), NumPut("UShort", 0x0D, input, 8), NumPut("UInt", up ? 2 : 0, input, 12), NumPut("UPtr", 0x43524430, input, 24)
            , DllCall("SendInput", "UInt", 1, "Ptr", input, "Int", 40, "UInt"))
        guard := Gui(, "Injected Enter test"), guard.AddEdit("w100"), guard.Show("NoActivate w150 h50")   ; the Enter goes to this window, not to whatever is in front
        WinActivate("ahk_id " guard.Hwnd), WinWaitActive("ahk_id " guard.Hwnd, , 2)
        try {
            inject(false), Sleep(50)
            eq("injected Enter is down", App.IsEnterDown() "|" (InStr(App.HeldKeys(), "Enter") > 0), "1|1")
        } finally {
            inject(true), Sleep(50)
            guard.Destroy()
        }
        eq("injected Enter let go", App.IsEnterDown(), 0)
        pauses := 0, started := A_TickCount
        waited := App.WaitForEnterUp(100, () => true, pauser)                ; never let go: gives up after maxMs
        eq("stuck key: gives up", waited >= 100 && A_TickCount - started < 1000, true)
        ; Quit and Reload open no window of their own: the search window waits for Enter's key-up before hiding (the window coming back
        ; to the front would get it alone); other commands don't wait
        for text, expected in Map("quit", true, "reload", true, "lock", false) {
            item := ""
            for result in SystemProvider.Search(SearchQuery(text))
                if (result.Uid = "system:" StrTitle(text)) {
                    item := result
                    break
                }
            eq(text ": waits for Enter up", IsObject(item) ? item.WaitKeysUp : "not found", expected)
        }
    }

    ; Only one ALTRun: a second start hands the command-line arguments to the running one (WM_COPYDATA); a restart (/restart) replaces it
    static SingleInstance() {
        eq := (n, a, e) => TestRunner.Equal("SingleInstance." n, a, e)
        eq("restart (compiled)", App.IsRestart('"C:\ALTRun\ALTRun.exe" /restart -Reloaded'), true)
        eq("restart (script)", App.IsRestart('"C:\AHK\AutoHotkey64.exe" /restart "C:\ALTRun\ALTRun.ahk" -Preferences Appearance'), true)
        eq("restart (no quotes)", App.IsRestart('ALTRun.exe /RESTART'), true)
        eq("double-click", App.IsRestart('"C:\ALTRun\ALTRun.exe"'), false)
        eq("send to", App.IsRestart('"C:\ALTRun\ALTRun.exe" -SendTo "D:\a /restart b"'), false)
        eq("no other instance", App._RunningInstance(), 0)
        eq("title: compiled exe", App.IsInstanceTitle("C:\ALTRun\ALTRun.exe", "C:\ALTRun\ALTRun.exe"), true)
        eq("title: script", App.IsInstanceTitle("C:\ALTRun\ALTRun.ahk - AutoHotkey v2.0.19", "C:\ALTRun\ALTRun.ahk"), true)
        eq("title: other case", App.IsInstanceTitle("c:\altrun\ALTRun.exe", "C:\ALTRun\ALTRun.exe"), true)
        eq("title: other script", App.IsInstanceTitle("C:\ALTRun\ALTRun.ahk.bak - AutoHotkey v2.0.19", "C:\ALTRun\ALTRun.ahk"), false)
        eq("title: other folder", App.IsInstanceTitle("D:\Test\ALTRun.exe", "C:\ALTRun\ALTRun.exe"), false)

        received := []
        saved := App.GetOwnPropDesc("_HandleCommandLine")
        App.DefineProp("_HandleCommandLine", {Call: (self, args, forwarded := false) => received.Push([args, forwarded])})
        OnMessage(0x4A, onCopyData := (p*) => App._OnCopyData(p*))
        try {
            eq("sent", App.SendArgs(A_ScriptHwnd, ["-SendTo", "D:\项目 A\Report.docx", "C:\Windows"]), true)
            eq("no arguments sent", App.SendArgs(A_ScriptHwnd, []), true)
            Sleep(50)
            eq("handled after replying", received.Length, 2)
            if (received.Length = 2) {
                args := received[1][1]
                eq("arguments", args.Length "|" args[1] "|" args[2] "|" args[3], "3|-SendTo|D:\项目 A\Report.docx|C:\Windows")
                eq("forwarded", received[1][2], true)
                eq("double-click: no arguments", received[2][1].Length, 0)
            }
            copyData := Buffer(A_PtrSize * 3, 0)                            ; WM_COPYDATA of other programs (e.g. Everything) isn't handled
            NumPut("UPtr", 0x1234, copyData, 0)
            eq("other copydata ignored", App._OnCopyData(0, copyData.Ptr, 0x4A, A_ScriptHwnd), "")
        } finally {
            OnMessage(0x4A, onCopyData, 0)
            App.DefineProp("_HandleCommandLine", saved)
        }

        ; WM_COPYDATA text is read only within the size the sender gave (no terminating 0 needed), up to a 0 and at most maxChars
        data := Buffer(16, 0), StrPut("-Exit", data, "UTF-16"), NumPut("UShort", Ord("X"), data, 12)   ; "-Exit", 0, "X"
        copyData := Buffer(A_PtrSize * 3, 0)
        NumPut("UPtr", App.CopyDataId, copyData, 0), NumPut("Ptr", data.Ptr, copyData, A_PtrSize * 2)
        text(size, maxChars := 32768) => (NumPut("UInt", size, copyData, A_PtrSize), Win.CopyDataText(copyData.Ptr, maxChars))
        eq("copydata: within the size", text(10), "-Exit")
        eq("copydata: the 0 ends it", text(16), "-Exit")
        eq("copydata: no terminating 0, shorter size", text(4), "-E")
        eq("copydata: at most maxChars", text(16, 3), "-Ex")
        eq("copydata: empty", text(0) "|" text(1), "|")

        ; -Update: installs right away when ALTRun starts with it; handed over to a running ALTRun (any program can send it) it asks first
        checks := []
        savedCheck := UpdateChecker.GetOwnPropDesc("Check")
        UpdateChecker.DefineProp("Check", {Call: (self, install := false, test := false) => checks.Push(install test)})
        try {
            App._HandleCommandLine(["-ScreenshotNote", "the clipboard is kept open by X.exe"], true)
            eq("a note of a screenshot goes to the log", Logger.Recent.Length && InStr(Logger.Recent[-1], "Screenshot: the clipboard is kept open by X.exe") > 0, true)
            App._HandleCommandLine(["-ScreenshotProblem", "The screenshot was not saved: C:\My title.png", "not saved by itself: png, 200 x 100"], true)
            eq("a screenshot that wasn't saved: logged without its name", InStr(Logger.Recent[-1], "[WRN] Screenshot: not saved by itself: png, 200 x 100") > 0 && !InStr(Logger.Recent[-1], "title"), true)
            App._HandleCommandLine(["-ScreenshotProblem", "not saved: C:\My title.png"], true)
            eq("... also when it doesn't say what to log", InStr(Logger.Recent[-1], "[WRN] Screenshot: ") > 0 && !InStr(Logger.Recent[-1], "title"), true), Hud.Hide()
            warned := Logger.Recent.Length, lines := [], savedDebug := Logger.GetOwnPropDesc("Debug"), Logger.DefineProp("Debug", {Call: (self, line) => lines.Push(line)})
            try App._HandleCommandLine(["-ScreenshotStep", "copied: 200 x 100" Format("{:400}", "")], true)
            finally Logger.DefineProp("Debug", savedDebug)
            eq("a step of a screenshot: a debug line, no warning, not too long", (lines.Length ? RTrim(lines[1]) " " StrLen(lines[1]) : "") "|" (Logger.Recent.Length - warned), "Screenshot: copied: 200 x 100 312|0")
            shown := "", savedReveal := ActionCatalog.GetOwnPropDesc("Reveal"), ActionCatalog.DefineProp("Reveal", {Call: (self, target) => shown .= target "|"})
            picture := A_Temp "\ALTRun shot.png", program := A_Temp "\ALTRun shot.cmd", FileAppend("", picture), FileAppend("", program)
            try {
                for target in [picture, program, A_Temp "\ALTRun not there.png", A_Temp, "shot.png"]
                    App._HandleCommandLine(["-ScreenshotShow", target], true)
                eq("a saved screenshot is shown in its folder; nothing else is", shown, picture "|")
            } finally ActionCatalog.DefineProp("Reveal", savedReveal), FileDelete(picture), FileDelete(program)
            App._HandleCommandLine(["-Update"])
            App._HandleCommandLine(["-Update"], true)
            eq("-Update: at start-up / handed over", checks.Length = 2 ? checks[1] "|" checks[2] : checks.Length, "10|00")
            checks.Length := 0
            App._HandleCommandLine(["-Update", "test"])
            App._HandleCommandLine(["-Update", "Test"], true)
            eq("-Update test: the test build", checks.Length = 2 ? checks[1] "|" checks[2] : checks.Length, "11|01")
        } finally
            UpdateChecker.DefineProp("Check", savedCheck)
    }

    ; an icon being read: when the UI asks again it isn't queued twice (slow icons used to be read twice)
    ; Running a program without a shell (Lib\ChildProcess.ahk), with small AutoHotkey scripts as the programs: the argument and
    ; a variable arrive as typed (& " % ^ \ are not taken as commands), output in UTF-8, standard error and the exit code
    static ChildProcessOutput() {
        eq := (n, a, e) => TestRunner.Equal("ChildProcessOutput." n, a, e)
        script := CoreTests._ChildScript("echo.ahk"
            , 'FileAppend(A_Args[1] "|" EnvGet("ALTRUN_CP_TEST") "|中文", "*", "UTF-8-RAW")`n'
            . 'FileAppend("bad thing", "**", "UTF-8-RAW")`n'
            . 'ExitApp(3)`n')
        typed := 'a & b "q" %PATH% ^ <x> \'
        result := CoreTests._RunChild(CoreTests._AhkLine(script, typed), {Env: Map("ALTRUN_CP_TEST", "v & %OS%")})
        eq("stdout", result.Stdout, typed "|v & %OS%|中文")
        eq("stderr", result.Stderr, "bad thing")
        eq("exit code", result.ExitCode, 3)
        eq("ran", result.Error "|" result.TimedOut "|" result.Truncated, "|0|0")
        eq("the variable is only the program's", EnvGet("ALTRUN_CP_TEST"), "")
        eq("nothing left running", ChildProcess.Pending, 0)

        ; standard input is NUL: reading it ends at once; the working folder is passed
        script := CoreTests._ChildScript("stdin.ahk", 'FileAppend("[" FileOpen("*", "r").Read() "]" A_InitialWorkingDir, "*", "UTF-8-RAW")`n')
        result := CoreTests._RunChild(CoreTests._AhkLine(script), {Dir: A_WinDir, TimeoutMs: 15000})
        eq("stdin is empty, working folder", result.Stdout, "[]" A_WinDir)
        eq("stdin doesn't wait", result.TimedOut, false)

        ; more than the maximum: the rest is read and thrown away, so the program doesn't stop on a full pipe
        script := CoreTests._ChildScript("big.ahk", 'line := Format("{:1000}", "") "``n"`nLoop 300`n    FileAppend(line, "*")`n')
        result := CoreTests._RunChild(CoreTests._AhkLine(script), {MaxStdout: 65536})
        eq("cut at the maximum", StrLen(result.Stdout) " " result.Truncated " " result.TimedOut " " result.Stderr, "65536 1 0 ")

        ; a program that can't start: done is called with the reason
        result := CoreTests._RunChild('"' A_Temp '\ALTRun-no-such-program.exe"')
        TestRunner.True("ChildProcessOutput.can't start: " result.Error, result.Error != "" && result.ExitCode = "")
    }

    ; The program's variables come in their own block (CreateProcessW's lpEnvironment): this process's variables with Env on top,
    ; names in any case, an empty value removing one; this process's own variables never change. The block is sorted by name, ignoring case
    static ChildProcessEnvironment() {
        eq := (n, a, e) => TestRunner.Equal("ChildProcessEnvironment." n, a, e)
        EnvSet("ALTRUN_CP_KEEP", "kept"), EnvSet("ALTRUN_CP_DROP", "dropped")
        try {
            script := CoreTests._ChildScript("env.ahk", 'for name in ["ALTRUN_CP_KEEP", "ALTRUN_CP_DROP", "ALTRUN_CP_NEW", "SystemRoot"]`n'
                . '    FileAppend(EnvGet(name) "|", "*", "UTF-8-RAW")`n')
            result := CoreTests._RunChild(CoreTests._AhkLine(script)
                , {Env: Map("altrun_cp_keep", "new = 中文", "ALTRUN_CP_DROP", "", "ALTRUN_CP_NEW", "a=b")})
            eq("the program's variables", result.Stdout, "new = 中文||a=b|" EnvGet("SystemRoot") "|")
            eq("this process's unchanged", EnvGet("ALTRUN_CP_KEEP") "|" EnvGet("ALTRUN_CP_DROP") "|" EnvGet("ALTRUN_CP_NEW"), "kept|dropped|")

            block := ChildProcess.EnvironmentBlock(Map("ALTRUN_CP_NEW", "x"))
            names := [], ptr := block.Ptr
            while ((entry := StrGet(ptr, "UTF-16")) != "")
                ptr += (StrLen(entry) + 1) * 2, names.Push(StrUpper(SubStr(entry, 1, InStr(entry, "=", , 2) - 1)))
            sorted := true
            Loop names.Length - 1
                sorted := sorted && StrCompare(names[A_Index], names[A_Index + 1], true) < 0
            TestRunner.True("ChildProcessEnvironment.sorted, ends inside the block (" names.Length ")", sorted && names.Length > 3 && ptr + 2 <= block.Ptr + block.Size)
        } finally
            EnvSet("ALTRUN_CP_KEEP"), EnvSet("ALTRUN_CP_DROP")
    }

    ; Kill and a timeout end the program and what it started (the job object); done isn't called after Kill. A program that
    ; ends and leaves something running: that ends too (the job is closed)
    static ChildProcessKill() {
        eq := (n, a, e) => TestRunner.Equal("ChildProcessKill." n, a, e)
        dir := CoreTests._ChildDir()
        grand := CoreTests._ChildScript("grand.ahk", CoreTests._WritePid(1) 'Sleep(60000)`n')
        parent := CoreTests._ChildScript("parent.ahk"
            , 'q := Chr(34)`nRun(q A_AhkPath q " " q A_Args[1] q " " q A_Args[2] q)`n'
            . 'while (!FileExist(A_Args[2]) && A_Index < 400)`n    Sleep(50)`n'   ; "end": end only once the other one runs
            . CoreTests._WritePid(3)
            . 'if (A_Args[4] = "stay")`n    Sleep(60000)`n')
        for how in ["kill", "timeout", "ends"] {
            pidFiles := [dir "\grand-" how ".pid", dir "\parent-" how ".pid"]
            for each in pidFiles
                try FileDelete(each)
            called := []
            child := ChildProcess.Start(CoreTests._AhkLine(parent, grand, pidFiles[1], pidFiles[2], how = "ends" ? "end" : "stay")
                , (result) => called.Push(result), {TimeoutMs: (how = "timeout") ? 3000 : 30000})   ; both start in well under 1 s (CI and Wine;
                                                                                                ; with 8000 the test took 8.4 / 8.9 s)
            TestRunner.True("ChildProcessKill." how ": both started", TestUtil.WaitFor(() => CoreTests._PidsIn(pidFiles).Length = 2, 20000))
            pids := CoreTests._PidsIn(pidFiles)
            if (how = "kill") {
                eq("kill: was running", ChildProcess.Kill(child), true)
                eq("kill: again", ChildProcess.Kill(child), false)
            } else
                TestUtil.WaitFor(() => called.Length, 20000)
            gone := TestUtil.WaitFor(() => !CoreTests._AnyRunning(pids), 5000)
            TestRunner.True("ChildProcessKill." how ": all ended (" CoreTests._AnyRunning(pids) ")", gone && pids.Length = 2)
            Sleep(50)
            switch how {
                case "kill":    eq("kill: done not called", called.Length, 0)
                case "timeout": eq("timeout: reported", called.Length ? called[1].TimedOut : "none", true)
                case "ends":    eq("ends: exit code", called.Length ? called[1].ExitCode : "none", 0)
            }
        }
        eq("nothing left running", ChildProcess.Pending, 0)
    }

    ; KeepStarted (a script item's run): no job, so what the program started keeps running after it ends, and Kill ends the
    ; program itself only
    static ChildProcessKeepStarted() {
        eq := (n, a, e) => TestRunner.Equal("ChildProcessKeepStarted." n, a, e)
        dir := CoreTests._ChildDir()
        grand := CoreTests._ChildScript("keep-grand.ahk", CoreTests._WritePid(1) 'Sleep(60000)`n')
        parent := CoreTests._ChildScript("keep-parent.ahk"
            , 'q := Chr(34)`nRun(q A_AhkPath q " " q A_Args[1] q " " q A_Args[2] q)`n'
            . 'while (!FileExist(A_Args[2]) && A_Index < 400)`n    Sleep(50)`n'
            . CoreTests._WritePid(3)
            . 'if (A_Args[4] = "stay")`n    Sleep(60000)`n')
        for how in ["kill", "ends"] {
            pidFiles := [dir "\keep-grand-" how ".pid", dir "\keep-parent-" how ".pid"]
            for each in pidFiles
                try FileDelete(each)
            called := [], pids := []
            try {
                child := ChildProcess.Start(CoreTests._AhkLine(parent, grand, pidFiles[1], pidFiles[2], how = "ends" ? "end" : "stay")
                    , (result) => called.Push(result), {KeepStarted: true})
                TestRunner.True("ChildProcessKeepStarted." how ": both started", TestUtil.WaitFor(() => CoreTests._PidsIn(pidFiles).Length = 2, 20000))
                pids := CoreTests._PidsIn(pidFiles)
                if (how = "kill")
                    eq("kill: was running", ChildProcess.Kill(child), true)
                else
                    TestUtil.WaitFor(() => called.Length, 20000)
                TestRunner.True("ChildProcessKeepStarted." how ": the program ended", pids.Length = 2 && TestUtil.WaitFor(() => !ProcessExist(pids[2]), 5000))
                Sleep(300)
                TestRunner.True("ChildProcessKeepStarted." how ": what it started still runs", pids.Length = 2 && ProcessExist(pids[1]))
                if (how = "ends")
                    eq("ends: exit code", called.Length ? called[1].ExitCode : "none", 0)
            } finally {
                for pid in pids
                    try ProcessClose(pid)
            }
        }
        eq("nothing left running", ChildProcess.Pending, 0)
    }

    ; Bytes -> text: UTF-8 (BOM removed), the OEM code page when they aren't UTF-8, a character cut at the end dropped
    static ChildProcessDecode() {
        eq := (n, a, e) => TestRunner.Equal("ChildProcessDecode." n, a, e)
        bytes := (list*) => (buf := Buffer(list.Length), CoreTests._Fill(buf, list), buf)
        eq("UTF-8", ChildProcess.Decode(bytes(0x41, 0xE4, 0xB8, 0xAD), 4), "A中")
        eq("BOM", ChildProcess.Decode(bytes(0xEF, 0xBB, 0xBF, 0x41), 4), "A")
        eq("empty", ChildProcess.Decode(bytes(0xEF, 0xBB, 0xBF), 3) ChildProcess.Decode(Buffer(1), 0), "")
        gbk := bytes(0xC4, 0xE3, 0xBA, 0xC3)                                ; "你好" in GBK: not UTF-8
        eq("OEM code page", ChildProcess.Decode(gbk, 4), StrGet(gbk, 4, "CP" DllCall("GetOEMCP", "UInt")))
        eq("code page given (ANSI for AutoHotkey's output)", ChildProcess.Decode(bytes(0x63, 0xE9), 2, false, 1252) "|" ChildProcess.Decode(gbk, 4, false, 0), "c" Chr(0xE9) "|" StrGet(gbk, 4, "CP0"))
        eq("UTF-8 still first", ChildProcess.Decode(bytes(0x41, 0xE4, 0xB8, 0xAD), 4, false, 1252), "A中")
        eq("cut character dropped", ChildProcess.Decode(bytes(0x41, 0xE4, 0xB8), 3, true), "A")
    }

    static _ChildDir() {
        dir := A_Temp "\ALTRun-ChildProcess-test"
        DirCreate(dir)
        return dir
    }

    ; The test scripts' line that writes their process id to the file in A_Args[n]: written under another name and renamed, so the
    ; file shows up whole. Written in place, the test could read it after FileAppend created it and before it wrote the number
    ; (ChildProcessKeepStarted failed this way on CI), and a test reading it while it is written made that FileAppend fail
    ; with a sharing violation (seen in Wine)
    static _WritePid(n) => 'FileAppend(ProcessExist(), A_Args[' n '] ".tmp")`nFileMove(A_Args[' n '] ".tmp", A_Args[' n '], true)`n'

    ; The process ids in the files, once every file holds one ([] until then)
    static _PidsIn(files) {
        pids := []
        for each in files {
            text := ""
            try text := Trim(FileRead(each))
            if !IsInteger(text)
                return []
            pids.Push(Integer(text))
        }
        return pids
    }

    static _ChildScript(name, code) {
        scriptFile := CoreTests._ChildDir() "\" name
        try FileDelete(scriptFile)
        FileAppend("#NoTrayIcon`n" code, scriptFile, "UTF-8")
        return scriptFile
    }

    static _AhkLine(script, args*) {
        line := '"' A_AhkPath '" /ErrorStdOut "' script '"'
        for each in args
            line .= " " Win.QuoteArg(each)
        return line
    }

    ; Runs the command line and waits for its result (up to 20 s: a program starts slowly under Wine)
    static _RunChild(line, options := "") {
        got := []
        ChildProcess.Start(line, (result) => got.Push(result), options)
        TestUtil.WaitFor(() => got.Length, 20000)
        return got.Length ? got[1] : {Stdout: "(no result)", Stderr: "", ExitCode: "", Error: "", TimedOut: "", Truncated: ""}
    }

    static _AnyRunning(pids) {
        running := ""
        for pid in pids
            if ProcessExist(pid)
                running .= " " pid
        return Trim(running)
    }

    static _Fill(buf, list) {
        for index, value in list
            NumPut("UChar", value, buf, index - 1)
    }

    ; Background downloads: asynchronous requests; on completion / error / timeout the callback runs in its own thread (fake requests, no network)
    static HttpGet() {
        eq := (n, a, e) => TestRunner.Equal("HttpGet." n, a, e)
        saved := [HttpGet.NewRequest, HttpGet.PollMs, HttpGet.NewFollowRequest]
        fakes := []
        HttpGet.NewRequest := () => (fakes.Push(r := FakeHttpRequest()), r)
        HttpGet.NewFollowRequest := () => (fakes.Push(r := FakeHttpRequest()), r.Follow := true, r)
        HttpGet.PollMs := 10
        got := []
        try {
            HttpGet.Start("https://example.test/ok", (t) => got.Push("done " t), (m) => got.Push("fail " m))
            eq("async GET", fakes[1].Method " " fakes[1].Url " " fakes[1].Async, "GET https://example.test/ok 1")
            eq("asks the server, not the cache", fakes[1].Header, "If-Modified-Since")
            eq("pending", HttpGet.Pending, 1)
            Sleep(60)
            eq("waits until complete", got.Length, 0)
            fakes[1].status := 200, fakes[1].responseText := "hello", fakes[1].readyState := 4
            eq("done", TestUtil.WaitFor(() => got.Length) ? got[1] : "", "done hello")
            eq("nothing pending", HttpGet.Pending, 0)

            got.Length := 0
            HttpGet.Start("https://example.test/missing", (t) => got.Push("done " t), (m) => got.Push("fail " m))
            fakes[2].status := 404, fakes[2].statusText := "Not Found", fakes[2].readyState := 4
            eq("http error", TestUtil.WaitFor(() => got.Length) ? got[1] : "", "fail HTTP 404 Not Found")

            got.Length := 0
            HttpGet.Start("https://example.test/offline", (t) => got.Push("done " t), (m) => got.Push("fail " m))
            fakes[3].status := 12007, fakes[3].readyState := 4
            eq("network error", TestUtil.WaitFor(() => got.Length) ? got[1] : "", "fail Network error 12007")

            got.Length := 0
            HttpGet.Start("https://example.test/bad", (t) => (got.Push("parsing"), JSON.Parse(t)), (m) => got.Push("fail"))
            fakes[4].status := 200, fakes[4].responseText := "{not json", fakes[4].readyState := 4
            TestUtil.WaitFor(() => got.Length >= 2)
            eq("done throws -> fail", got.Length = 2 ? got[1] " " got[2] : got.Length, "parsing fail")

            got.Length := 0
            HttpGet.Start("https://example.test/slow", (t) => got.Push("done"), (m) => got.Push("fail " m), 50)
            eq("timeout", TestUtil.WaitFor(() => got.Length) ? got[1] : "", "fail Timed out after 0 s")
            eq("timeout aborts", fakes[5].Aborted, true)
            eq("nothing pending after timeout", HttpGet.Pending, 0)

            ; while one request's callback is still running (e.g. it showed a dialog), another one still completes
            got.Length := 0, release := false
            HttpGet.Start("https://example.test/b", (t) => (got.Push("b"), release := true))
            HttpGet.Start("https://example.test/a", (t) => (got.Push("a start"), TestUtil.WaitFor(() => release, 2000), got.Push("a end")))
            fakes[6].status := 200, fakes[6].readyState := 4
            fakes[7].status := 200, fakes[7].readyState := 4
            TestUtil.WaitFor(() => got.Length >= 3, 4000)
            eq("callbacks do not block each other", got.Length = 3 ? got[3] : TextTools.JoinList(got, ","), "a end")

            ; with a file: the body is saved as it came (binary) and done gets the file name
            got.Length := 0, savedFile := A_Temp "\ALTRun-httpget-test.bin"
            try FileDelete(savedFile)
            request := HttpGet.Start("https://example.test/zip", (f) => got.Push("done " f), (m) => got.Push("fail " m), , savedFile, true)
            eq("follow: the request that follows redirects", fakes[fakes.Length].HasOwnProp("Follow"), true)
            body := ComObjArray(0x11, 4)                                       ; VT_UI1
            for i, byte in [0x50, 0x4B, 0x00, 0xFF]
                body[i - 1] := byte
            n := fakes.Length, fakes[n].status := 200, fakes[n].responseBody := body, fakes[n].readyState := 4
            eq("file: done with its name", TestUtil.WaitFor(() => got.Length) ? got[1] : "", "done " savedFile)
            data := FileRead(savedFile, "RAW")
            eq("file: the bytes as they came", data.Size "|" NumGet(data, 0, "UChar") "|" NumGet(data, 2, "UChar") "|" NumGet(data, 3, "UChar"), "4|80|0|255")
            try FileDelete(savedFile)

            got.Length := 0                                                    ; Cancel: aborted, no callback, nothing pending
            request := HttpGet.Start("https://example.test/cancel", (t) => got.Push("done"), (m) => got.Push("fail " m))
            n := fakes.Length
            eq("cancel", HttpGet.Cancel(request) "|" fakes[n].Aborted "|" HttpGet.Pending, "1|1|0")
            fakes[n].status := 200, fakes[n].readyState := 4
            Sleep(60)
            eq("cancel: no callback", got.Length "|" HttpGet.Cancel(request), "0|0")

            HttpGet.NewRequest := () => ComObject("ALTRun.NoSuchClass")
            got.Length := 0
            HttpGet.Start("https://example.test/x", (t) => got.Push("done"), (m) => got.Push("fail " m))
            eq("cannot start -> fail", TestUtil.WaitFor(() => got.Length) ? SubStr(got[1], 1, 5) : "", "fail ")
        } finally {
            HttpGet.NewRequest := saved[1], HttpGet.PollMs := saved[2], HttpGet.NewFollowRequest := saved[3]
        }
        proxy := HttpGet.SystemProxy()
        eq("system proxy read", proxy.HasOwnProp("Server") && proxy.HasOwnProp("Bypass"), true)

        ; update checks and exchange rates don't use Download() (the whole program stops while it downloads); the update's download uses it
        ; only as a fallback when the background download fails for a network reason
        for name in ["UpdateChecker", "CurrencyRates"] {
            text := FileRead(A_ScriptDir "\..\Src\Extensions\" name ".ahk", "UTF-8")
            pos := 1, count := 0
            while (pos := RegExMatch(text, "\bDownload\(", , pos)) {
                count++, pos++
            }
            eq(name ": synchronous downloads", count, name = "UpdateChecker" ? 1 : 0)   ; the update's fallback only (_DownloadFailed)
        }

        ; Check for updates: the release info is handled after it has downloaded (a fake reply)
        savedState := [UpdateChecker.StateFile, UpdateChecker.Pending, UpdateChecker.TempDir]
        root := A_Temp "\ALTRun-test-update-async"
        try DirDelete(root, true)
        eq("update: downloaded next to the program, not in %TEMP%", savedState[3], A_ScriptDir "\Update.tmp")
        UpdateChecker.StateFile := root "\Update.json", UpdateChecker.TempDir := root "\Update.tmp"
        fakes := []
        HttpGet.NewRequest := () => (fakes.Push(r := FakeHttpRequest()), r)
        HttpGet.NewFollowRequest := HttpGet.NewRequest
        HttpGet.PollMs := 10
        try {
            UpdateChecker.Pending := ""
            UpdateChecker.CheckInBackground()
            eq("update: asks GitHub", fakes[1].Url, UpdateChecker.ApiUrl)
            request := UpdateChecker.FetchAsync((*) => 0, (*) => 0, true)
            eq("update: the test build", fakes.Length = 2 ? fakes[2].Url : fakes.Length, "https://api.github.com/repos/zhugecaomao/ALTRun/releases/tags/test-latest")
            HttpGet.Cancel(request)
            eq("update: not yet", UpdateChecker.Pending, "")
            fakes[1].status := 200, fakes[1].responseText := '{"tag_name": "v2999.01.01", "html_url": "https://x/notes"}', fakes[1].readyState := 4
            TestUtil.WaitFor(() => IsObject(UpdateChecker.Pending))
            eq("update: found in background", IsObject(UpdateChecker.Pending) ? UpdateChecker.Pending.Version : "", "2999.01.01")
            eq("update: check time saved", UpdateChecker.LoadState()["LastCheck"] != "", true)
            eq("manual check: busy flag starts clear", UpdateChecker._checking, false)

            ; GitHub out of reach: the CNB mirror's release.json instead (WinHTTP: it redirects to another host); both failing reports both errors
            got := "", failed := "", count := fakes.Length
            UpdateChecker.FetchAsync((r) => got := r, (m) => failed := m)
            fakes[count + 1].status := 12007, fakes[count + 1].readyState := 4
            TestUtil.WaitFor(() => fakes.Length > count + 1)
            eq("update: GitHub fails -> CNB", fakes.Length > count + 1 ? fakes[count + 2].Url : fakes.Length, UpdateChecker.MirrorInfoUrl)
            fakes[count + 2].status := 200, fakes[count + 2].readyState := 4
            fakes[count + 2].responseText := '{"tag": "2999.01.01", "version": "2999.01.01", "zip": "ALTRun_v2999.01.01.zip", "sha256": "' StrRepeat("A", 64) '"}'
            TestUtil.WaitFor(() => IsObject(got))
            eq("update: found on CNB", IsObject(got) ? got.Version "|" got.ZipUrl "|" got.Page "|" got.Sha256 : failed
                , "2999.01.01|https://cnb.cool/altrun.ahk/ALTRun/-/releases/download/2999.01.01/ALTRun_v2999.01.01.zip|https://cnb.cool/altrun.ahk/ALTRun/-/releases/tag/2999.01.01|" StrRepeat("a", 64))
            got := "", failed := "", count := fakes.Length
            UpdateChecker.FetchAsync((r) => got := r, (m) => failed := m, true)
            fakes[count + 1].status := 200, fakes[count + 1].responseText := '<html>sign in to the Wi-Fi</html>', fakes[count + 1].readyState := 4
            TestUtil.WaitFor(() => fakes.Length > count + 1)
            eq("update: test build, GitHub's answer not a release -> CNB", fakes.Length > count + 1 ? fakes[count + 2].Url : fakes.Length, UpdateChecker.MirrorTestInfoUrl)
            fakes[count + 2].status := 404, fakes[count + 2].statusText := "Not Found", fakes[count + 2].readyState := 4
            TestUtil.WaitFor(() => failed != "")
            eq("update: both fail -> GitHub's error, then CNB's", got "|" (InStr(failed, " | CNB: ") > 1) "|" SubStr(failed, -StrLen(" | CNB: HTTP 404 Not Found")), "|1| | CNB: HTTP 404 Not Found")

            ; a manual check: a query that differs each time (no cached copy on the way)
            count := fakes.Length
            HttpGet.Cancel(UpdateChecker.FetchAsync((*) => 0, (*) => 0, true, true))
            eq("manual check: no cached copy (?t=)", InStr(fakes[count + 1].Url, UpdateChecker.TestApiUrl "?t=") = 1 && StrLen(fakes[count + 1].Url) > StrLen(UpdateChecker.TestApiUrl) + 10, true)

            ; one-click update: downloads in the background; a second request shows the same window; a broken download offers the page
            asked := [], savedAsk := UpdateChecker.askFn
            UpdateChecker.askFn := (text) => (asked.Push(text), "No")
            release := {Version: "2999.01.01", ZipUrl: "https://example.test/ALTRun_v2999.01.01.zip", Sha256: StrRepeat("0", 64), Page: "https://x/notes"}
            try {
                count := fakes.Length
                UpdateChecker.Install(release)
                job := UpdateChecker._installing, hwnd := IsObject(job) ? job.Progress.Hwnd : 0
                eq("install: downloading in the background", IsObject(job) && fakes.Length = count + 1 && fakes[count + 1].Url = release.ZipUrl, true)
                eq("install: progress window with Cancel", IsObject(job) && WinExist("ahk_id " job.Progress.Hwnd) && job.Progress["Cancel"].Enabled, true)
                UpdateChecker.Install(release)
                eq("install: asked again, no second download", fakes.Length "|" (UpdateChecker._installing == job), (count + 1) "|1")
                body := ComObjArray(0x11, 1), body[0] := 1
                fakes[count + 1].status := 200, fakes[count + 1].responseBody := body, fakes[count + 1].readyState := 4
                TestUtil.WaitFor(() => asked.Length)
                eq("install: wrong checksum -> not installed, page offered", asked.Length && InStr(asked[1], I18n.T("Update.Corrupt")) > 0, true)
                eq("install: window closed", UpdateChecker._installing "|" WinExist("ahk_id " hwnd), "|0")
                eq("install failed: nothing left in the update folder", FileExist(UpdateChecker.TempDir), "")

                UpdateChecker.Install(release)                                  ; Cancel: the download stops, its folder is deleted
                job := UpdateChecker._installing, n := fakes.Length, hwnd := job.Progress.Hwnd
                eq("cancel: stopped", UpdateChecker.CancelInstall() "|" fakes[n].Aborted "|" HttpGet.Pending "|" UpdateChecker._installing, "1|1|0|")
                eq("cancel: files and window gone", FileExist(UpdateChecker.TempDir) "|" WinExist("ahk_id " hwnd), "|0")
                eq("cancel: nothing to cancel now", UpdateChecker.CancelInstall(), false)

                ; a network error: one more try with Download() (fake here); an HTTP error isn't tried again
                downloads := [], savedDownload := UpdateChecker.downloadFn, asked.Length := 0, problem := ""
                shown := {Text: "", BarBelow: 0}                                   ; what the progress window says while Download() holds ALTRun
                FakeDownload(url, target, done) {
                    downloads.Push(url), FileAppend("x", target), cancelOn := UpdateChecker._installing.Progress["Cancel"].Enabled
                    dlg := UpdateChecker._installing.Progress
                    dlg["Text"].GetPos(, &textY, , &textH), dlg["Bar"].GetPos(, &barY)
                    shown.Text := dlg["Text"].Value, shown.BarBelow := (barY >= textY + textH) "|" cancelOn
                    SetTimer(() => done.Call(problem), -20)
                    return ""
                }
                UpdateChecker.downloadFn := FakeDownload
                try {
                    UpdateChecker.Install(release), n := fakes.Length
                    fakes[n].status := 12029, fakes[n].readyState := 4             ; ERROR_INTERNET_CANNOT_CONNECT
                    TestUtil.WaitFor(() => asked.Length)
                    eq("network error: tried again with Download()", downloads.Length "|" (downloads.Length ? downloads[1] : ""), "1|" release.ZipUrl)
                    eq("network error: the window says so, the bar below the longer text, it can be cancelled", shown.Text "|" shown.BarBelow, I18n.T("Update.Fallback") "|1|1")
                    eq("network error: then verified (wrong checksum here)", asked.Length && InStr(asked[1], I18n.T("Update.Corrupt")) > 0, true)
                    asked.Length := 0, downloads.Length := 0, problem := "Timed out after 300 s"
                    UpdateChecker.Install(release), n := fakes.Length
                    fakes[n].status := 12029, fakes[n].readyState := 4
                    TestUtil.WaitFor(() => asked.Length)
                    eq("Download() fails too: says why, window closed", (asked.Length && InStr(asked[1], problem) > 0) "|" UpdateChecker._installing, "1|")
                    asked.Length := 0, downloads.Length := 0, problem := ""
                    UpdateChecker.Install(release), n := fakes.Length
                    fakes[n].status := 404, fakes[n].statusText := "Not Found", fakes[n].readyState := 4
                    TestUtil.WaitFor(() => asked.Length)
                    eq("http error: not tried again", downloads.Length "|" (asked.Length && InStr(asked[1], I18n.T("Update.NotFound")) > 0), "0|1")
                    asked.Length := 0, downloads.Length := 0
                    UpdateChecker.Install(release), n := fakes.Length
                    fakes[n].status := 504, fakes[n].statusText := "Gateway Time-out", fakes[n].readyState := 4
                    TestUtil.WaitFor(() => asked.Length)
                    eq("server error (504): tried again with Download()", downloads.Length, 1)

                    ; from GitHub's API first (Accept: the file itself); when the API refuses (here its hourly limit), the link
                    asked.Length := 0, downloads.Length := 0
                    viaApi := release.Clone(), viaApi.AssetUrl := "https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/1"
                    UpdateChecker.Install(viaApi), n := fakes.Length
                    eq("API: asked first, for the file", fakes[n].Url "|" (fakes[n].Headers.Has("Accept") ? fakes[n].Headers["Accept"] : "")
                        , viaApi.AssetUrl "|application/octet-stream")
                    eq("API: with a User-Agent", fakes[n].Headers.Has("User-Agent") && fakes[n].Headers["User-Agent"] != "", true)
                    fakes[n].status := 403, fakes[n].statusText := "rate limit exceeded", fakes[n].readyState := 4
                    TestUtil.WaitFor(() => fakes.Length > n)
                    eq("API refused: then the link, in the background", fakes.Length > n ? fakes[n + 1].Url "|" fakes[n + 1].Headers.Count "|" downloads.Length : "", release.ZipUrl "|0|0")
                    fakes[n + 1].status := 200, fakes[n + 1].responseBody := body, fakes[n + 1].readyState := 4
                    TestUtil.WaitFor(() => asked.Length)
                    eq("API refused: the link's download verified (wrong checksum here)", asked.Length && InStr(asked[1], I18n.T("Update.Corrupt")) > 0, true)
                    ; a network error from the API (e.g. only a proxy script lets it out): the link would fail the same way, so Download() at once
                    asked.Length := 0, downloads.Length := 0
                    UpdateChecker.Install(viaApi), n := fakes.Length
                    fakes[n].status := 12029, fakes[n].readyState := 4
                    TestUtil.WaitFor(() => asked.Length)
                    eq("API network error: Download() of the link at once", (fakes.Length - n) "|" downloads.Length "|" (downloads.Length ? downloads[1] : ""), "0|1|" release.ZipUrl)
                    ; the CNB mirror first, with a shorter limit: a network error there (another network than GitHub's) moves on to GitHub in the background
                    asked.Length := 0, downloads.Length := 0
                    viaMirror := viaApi.Clone(), viaMirror.MirrorUrl := "https://cnb.cool/altrun.ahk/ALTRun/-/releases/download/2999.01.01/ALTRun_v2999.01.01.zip"
                    UpdateChecker.Install(viaMirror), n := fakes.Length
                    eq("mirror: asked first, no headers, shorter limit", fakes[n].Url "|" fakes[n].Headers.Count "|" (UpdateChecker.MirrorTimeoutMs < UpdateChecker.DownloadTimeoutMs)
                        , viaMirror.MirrorUrl "|0|1")
                    fakes[n].status := 12029, fakes[n].readyState := 4
                    TestUtil.WaitFor(() => fakes.Length > n)
                    eq("mirror network error: then GitHub's API, not Download()", fakes.Length > n ? fakes[n + 1].Url "|" downloads.Length : "", viaApi.AssetUrl "|0")
                    UpdateChecker.CancelInstall()
                    ; a zip from the mirror that doesn't match GitHub's SHA256 (a mirror behind GitHub): GitHub's zip instead, verified too
                    UpdateChecker.Install(viaMirror), n := fakes.Length
                    fakes[n].status := 200, fakes[n].responseBody := body, fakes[n].readyState := 4
                    TestUtil.WaitFor(() => fakes.Length > n)
                    eq("mirror wrong checksum: then GitHub's API, nothing asked yet", fakes.Length > n ? fakes[n + 1].Url "|" asked.Length : "", viaApi.AssetUrl "|0")
                    fakes[n + 1].status := 200, fakes[n + 1].responseBody := body, fakes[n + 1].readyState := 4
                    TestUtil.WaitFor(() => asked.Length)
                    eq("mirror wrong checksum: GitHub's zip verified (wrong here too)", asked.Length && InStr(asked[1], I18n.T("Update.Corrupt")) > 0, true)
                } finally
                    UpdateChecker.downloadFn := savedDownload
                ; the real one is a process of its own: refuses other addresses, ends at the time limit, and Cancel ends it
                ended := [], limit := UpdateChecker.DownloadTimeoutMs
                try {
                    UpdateChecker._DownloadApart("https://example.test/x.zip", root "\x.zip", (error) => ended.Push(error))
                    TestUtil.WaitFor(() => ended.Length, 15000)
                    eq("apart: only ALTRun's releases", ended.Length ? ended[1] : "", "not a download of an ALTRun release")
                    UpdateChecker.DownloadTimeoutMs := 1, ended.Length := 0
                    UpdateChecker._DownloadApart("https://example.test/x.zip", root "\x.zip", (error) => ended.Push(error))
                    TestUtil.WaitFor(() => ended.Length)
                    eq("apart: time limit", ended.Length && InStr(ended[1], "Timed out after") = 1, true)
                } finally
                    UpdateChecker.DownloadTimeoutMs := limit
                for address, own in Map("https://github.com/zhugecaomao/ALTRun/releases/download/1/a.zip", true, UpdateChecker.MirrorUrl "1/a.zip", true, "https://github.com/other/ALTRun/releases/download/1/a.zip", false
                                  , "http://github.com/zhugecaomao/ALTRun/releases/download/1/a.zip", false)
                    eq("release address " address, UpdateChecker.IsReleaseUrl(address), own)
                Hud.Hide()
            } finally {
                UpdateChecker.askFn := savedAsk
                if IsObject(UpdateChecker._installing)
                    UpdateChecker.CancelInstall()
            }
        } finally {
            HttpGet.NewRequest := saved[1], HttpGet.PollMs := saved[2], HttpGet.NewFollowRequest := saved[3]
            UpdateChecker.StateFile := savedState[1], UpdateChecker.Pending := savedState[2], UpdateChecker.TempDir := savedState[3]
            try DirDelete(root, true)
        }

        ; A real request (Msxml2.XMLHTTP.6.0, only on Windows in GitHub Actions): the program keeps running while waiting, and the content is right.
        ; no network / a timeout isn't a failure (it has nothing to do with the program); it only prints a note
        if (EnvGet("GITHUB_ACTIONS") = "true") {
            Loop 4 {                                                        ; again when GitHub's server is overloaded ("HTTP 503 Backend.max_conn reached", twice on 12-26)
                got := [], ticks := 0
                HttpGet.Start("https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/LICENSE", (t) => got.Push("done " SubStr(Trim(t, " `t`r`n"), 1, 26)), (m) => got.Push("fail " m))
                start := A_TickCount
                while (!got.Length && A_TickCount - start < 35000)
                    Sleep(10), ticks++
                result := got.Length ? got[1] : "fail no answer"
                if !(result ~= "^fail HTTP 5\d\d")
                    break
                FileAppend("NOTE HttpGet.real request: " result ", try " A_Index "`n", "*")
                Sleep(3000)
            }
            if RegExMatch(result, "^fail (Network error|Timed out|no answer)")
                FileAppend("NOTE HttpGet.real request skipped: " result "`n", "*")
            else {
                eq("real request", result, "done GNU GENERAL PUBLIC LICENSE")
                eq("real request: kept running while waiting", ticks > 1, true)
            }
            ; a real release zip (binary, through GitHub's redirect to its download server): saved byte for byte, so its SHA256 matches
            savedFile := A_Temp "\ALTRun-httpget-zip-test.zip", got := [], ticks := 0
            try FileDelete(savedFile)
            HttpGet.Start("https://github.com/zhugecaomao/ALTRun/releases/download/2026.11.03/ALTRun_v2026.11.03.zip", (f) => got.Push("done"), (m) => got.Push("fail " m), 60000, savedFile, true)
            start := A_TickCount
            while (!got.Length && A_TickCount - start < 65000)
                Sleep(10), ticks++
            result := got.Length ? got[1] : "fail no answer"
            if RegExMatch(result, "^fail (Network error|Timed out|no answer|HTTP 5\d\d)")   ; GitHub's 5xx: its release download is slow on a first request (~10 s) and its gateway may give up (504)
                FileAppend("NOTE HttpGet.real zip skipped: " result "`n", "*")
            else {
                eq("real zip", result, "done")
                eq("real zip: SHA256", FileExist(savedFile) ? UpdateChecker.Sha256File(savedFile) : "", "ec0bb1848f799a92ed9a8bbf501bc1488907eaee78dfa1534cc193f6aa9c68b8")
                eq("real zip: kept running while downloading", ticks > 1, true)
                FileAppend("NOTE HttpGet.real zip from the link: " (A_TickCount - start) " ms`n", "*")
            }
            try FileDelete(savedFile)
            ; the same zip from GitHub's API (as the update downloads it first): the API redirects to the download server; the
            ; headers go along. A refusal (403: the hourly limit without an account) is a note too, the update then uses the link
            got := [], ticks := 0
            HttpGet.Start("https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/704518218", (f) => got.Push("done"), (m) => got.Push("fail " m), 60000, savedFile, true
                , UpdateChecker.DownloadSources({AssetUrl: "x", ZipUrl: ""})[1].Headers)
            start := A_TickCount
            while (!got.Length && A_TickCount - start < 65000)
                Sleep(10), ticks++
            result := got.Length ? got[1] : "fail no answer"
            if RegExMatch(result, "^fail (Network error|Timed out|no answer|HTTP 5\d\d|HTTP 403)")
                FileAppend("NOTE HttpGet.real zip from the API skipped: " result "`n", "*")
            else {
                eq("real zip from the API", result, "done")
                eq("real zip from the API: SHA256", FileExist(savedFile) ? UpdateChecker.Sha256File(savedFile) : "", "ec0bb1848f799a92ed9a8bbf501bc1488907eaee78dfa1534cc193f6aa9c68b8")
                FileAppend("NOTE HttpGet.real zip from the API: " (A_TickCount - start) " ms`n", "*")
            }
            try FileDelete(savedFile)
            ; the same zip with AutoHotkey's Download in a process of its own, as the last try of an update
            got := []
            UpdateChecker._DownloadApart("https://github.com/zhugecaomao/ALTRun/releases/download/2026.11.03/ALTRun_v2026.11.03.zip", savedFile, (error) => got.Push(error))
            TestUtil.WaitFor(() => got.Length, 65000)
            if (got.Length && got[1] != "")
                FileAppend("NOTE UpdateChecker.apart skipped: " got[1] "`n", "*")
            else
                eq("real zip, downloaded apart: SHA256", FileExist(savedFile) ? UpdateChecker.Sha256File(savedFile) : "", "ec0bb1848f799a92ed9a8bbf501bc1488907eaee78dfa1534cc193f6aa9c68b8")
            try FileDelete(savedFile)
        }
    }

    ; The log file stays open (not opened and closed per line): readable right after writing; reopened after a file change, deletion or truncation
    static LoggerFile() {
        eq := (n, a, e) => TestRunner.Equal("LoggerFile." n, a, e)
        read := (file) => FileExist(file) ? FileRead(file, "UTF-8") : ""
        lines := (file) => (text := read(file), StrSplit(Trim(text, "`r`n"), "`r`n").Length * (text != ""))
        first := A_Temp "\ALTRunLoggerTest1.log", second := A_Temp "\ALTRunLoggerTest2.log"
        saved := [Logger.Enabled, Logger.File, Logger.Immediate]
        Logger.Close()
        for logPath in [first, second, second ".old"]
            try FileDelete(logPath)
        Logger.Enabled := true, Logger.Immediate := true, Logger.File := first
        try {
            Logger.Debug("one 中文")
            eq("kept open", Logger._file != "", true)
            eq("written right away", InStr(read(first), "[DBG] one 中文") > 0, true)
            Logger.Warn("two")
            eq("appended", lines(first), 2)
            Logger.File := second
            Logger.Debug("three")
            eq("new file", lines(second), 1)
            eq("old file unchanged", lines(first), 2)
            Logger.Close()
            eq("closed", Logger._file, "")
            FileDelete(second)
            Logger.Debug("four")
            eq("reopened after close", InStr(read(second), "four") > 0 && lines(second) = 1, true)
            if !DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr") {
                FileDelete(second)                                          ; deleted while open (Wine can't delete an open file, so skipped there)
                Logger.Debug("five")
                eq("recreated after delete", read(second) ~= "^\x{FEFF}?[^\r\n]*five\r\n$" ? 1 : 0, 1)
            }
            Logger.Rotate(1)
            eq("rotated", FileExist(second ".old") != "", true)
            Logger.Debug("six")
            eq("new file after rotate", lines(second), 1)
            Logger.Immediate := false
            Logger.Debug("seven")
            eq("buffered", lines(second), 1)
            Logger.Flush()
            eq("flushed", lines(second), 2)
        } finally {
            Logger.Close()
            for logPath in [first, second, second ".old"]
                try FileDelete(logPath)
            Logger.Enabled := saved[1], Logger.File := saved[2], Logger.Immediate := saved[3]
        }
    }

    ; Warnings and errors stay in memory for a problem report, also while the log is off; debug lines don't; only the last RecentMax
    static LoggerRecent() {
        eq := (n, a, e) => TestRunner.Equal("LoggerRecent." n, a, e)
        saved := [Logger.Enabled, Logger.Recent, Logger.RecentMax]
        Logger.Enabled := false, Logger.Recent := [], Logger.RecentMax := 3
        try {
            Logger.Debug("debug")
            Logger.Warn("one")
            Logger.Error("two`nlines")
            eq("kept while off", Logger.Recent.Length, 2)
            eq("line", Logger.Recent[2] ~= "^\d{4}-\d\d-\d\d \d\d:\d\d:\d\d \[ERR\] two \| lines$" ? 1 : 0, 1)
            Logger.Warn("three"), Logger.Warn("four")
            eq("last ones", Logger.Recent.Length " " SubStr(Logger.Recent[1], -3) " " SubStr(Logger.Recent[3], -4), "3 nes four")
        } finally Logger.Enabled := saved[1], Logger.Recent := saved[2], Logger.RecentMax := saved[3]
    }

    ; High-resolution milliseconds: rising, in milliseconds; no static state left to lose (12-17: a static "freq" was found unset)
    static LoggerMs() {
        eq := (n, a, e) => TestRunner.Equal("LoggerMs." n, a, e)
        first := Logger.Ms(), Sleep(50), second := Logger.Ms()
        eq("milliseconds", (second - first >= 20 && second - first < 1000) ? 1 : 0, 1)
        eq("icon cache: the same clock", Abs(IconCache._Ms() - Logger.Ms()) < 100, true)
    }

    ; Report a Problem: system info, features on, recent warnings and errors; the user folder hidden; the issue form filled in
    static ProblemReportText() {
        eq := (n, a, e) => TestRunner.Equal("ProblemReport." n, a, e)
        text := ProblemReport.Text(["2026-12-03 10:00:00 [WRN] Icon: " EnvGet("USERPROFILE") "\Desktop\x.lnk"])
        eq("system info first", InStr(text, App.SystemInfo()), 1)
        eq("sections", (InStr(text, "`nFeatures on: ") && InStr(text, "`nDebug log: ") && InStr(text, "`nRecent warnings and errors (1):`n2026-12-03")) ? 1 : 0, 1)
        eq("user folder hidden", (InStr(text, "%USERPROFILE%\Desktop\x.lnk") && !InStr(text, EnvGet("USERPROFILE") "\")) ? 1 : 0, 1)
        eq("none", InStr(ProblemReport.Text([]), "(0):`n(none)`n") > 0, true)
        eq("hide any case", ProblemReport.HideUserFolder("a C:\USERS\Alex\b c:\users\alex", "C:\Users\Alex\"), "a %USERPROFILE%\b %USERPROFILE%")
        eq("hide nothing", ProblemReport.HideUserFolder("C:\x", ""), "C:\x")
        data := Map("Features", Map("Clipboard", Map("Enabled", 1), "Recent", Map("Enabled", 0), "System", Map("Hidden", []))
            , "Extensions", Map("TypeToSearch", Map("Enabled", true)))
        eq("features on", ProblemReport.FeaturesOn(data), "Clipboard, TypeToSearch")
        eq("features none", ProblemReport.FeaturesOn(Map()), "(none)")
        eq("Windows 11", ProblemReport.WindowsName("10.0.26100", 2894, "24H2"), "Windows 11 24H2 (10.0.26100.2894)")
        eq("Windows 10", ProblemReport.WindowsName("10.0.19045", "", "22H2"), "Windows 10 22H2 (10.0.19045)")
        eq("Windows 7", ProblemReport.WindowsName("6.1.7601"), "Windows 7 (6.1.7601)")
        eq("issue url", ProblemReport.IssueUrl("2026.12.03", "Windows 11 24H2 (10.0.26100.2894)")
            , App.RepoUrl "/issues/new?template=bug_report.yml&version=2026.12.03&windows=Windows%2011%2024H2%20%2810.0.26100.2894%29")

        eq("changed section", InStr(text, "`nSettings changed from the defaults (") > 0, true)
    }

    ; Settings that differ from the defaults: numbers and text (case-sensitive), lists as a whole (counts only), keys the defaults
    ; don't have; nested sections; SchemaVersion and what ALTRun remembers (an empty default Map) skipped; the report shows numbers only,
    ; the window every value
    static ChangedSettings() {
        eq := (n, a, e) => TestRunner.Equal("ChangedSettings." n, a, e)
        eq("defaults unchanged", AppSettings.ChangedSettings(AppSettings.Defaults()).Length, 0)
        defaults := Map("SchemaVersion", 8, "General", Map("Hotkey", "!Space", "SaveLog", 0, "Width", 700, "Language", "auto")
            , "Hidden", ["a"], "Same", ["x", Map("k", 1)], "Pos", Map("X", 1), "Remembered", Map())
        data := Map("SchemaVersion", 7, "General", Map("Hotkey", "!space", "SaveLog", 1, "Width", 700.0, "Language", "auto", "Old", "C:\Tools")
            , "Hidden", ["a", "b"], "Same", ["x", Map("k", 1)], "Pos", 5, "Remembered", Map("Left", 10))
        list := AppSettings.ChangedSettings(data, defaults)
        text := ""
        for each in list
            text .= each.Kind " " each.Path " " (IsObject(each.Value) ? Type(each.Value) : each.Value) "|"
        eq("found", text, "value General.Hotkey !space|extra General.Old C:\Tools|value General.SaveLog 1|list Hidden 2|value Pos 5|")
        eq("report", ProblemReport.ChangedLines(list, false)
            , "General.Hotkey: changed`n+ General.Old`nGeneral.SaveLog: 0 → 1`nHidden: [1] → [2]`nPos: changed`n")
        eq("window", ProblemReport.ChangedLines(list, true)
            , 'General.Hotkey: "!Space" → "!space"`n+ General.Old = "C:\Tools"`nGeneral.SaveLog: 0 → 1`nHidden: [1] → [2]`nPos: Map → 5`n')
        eq("none", ProblemReport.ChangedLines([], false), "(none)`n")
    }

    ; A background task run over SlowMs logs "Perf: slow"; fast ones and quiet ones don't; return values and parameters as usual
    static SlowTaskLog() {
        eq := (n, a, e) => TestRunner.Equal("SlowTaskLog." n, a, e)
        saved := [Logger.Enabled, Logger.File, Logger.Immediate, Logger.SlowMs, Logger.StallMs, Logger.OnStall]
        Logger.Enabled := true, Logger.Immediate := true, Logger.File := A_Temp "\ALTRunSlowTaskTest.log", Logger.SlowMs := 30
        stalls := ""
        ; a run of StallMs or more: OnStall (App reinstalls the hooks). 30 like SlowMs: Sleep(60) below can end some 16 ms early (AutoHotkey
        ; counts it in system ticks), and with 50 the failing task once came out under it on Windows CI (2026-12-01, main df0c114)
        Logger.StallMs := 30, Logger.OnStall := (label, ms) => stalls .= label ","
        try FileDelete(Logger.File)
        try {
            fast := Logger.Watch("fast task", (a, b) => a + b)
            eq("returns the result", fast(2, 3), 5)
            slow := Logger.Watch("slow task", () => (Sleep(60), "ok"))
            eq("slow returns", slow(), "ok")
            failing := Logger.Watch("failing task", () => (Sleep(60), JSON.Parse("{bad")))
            try failing()
            catch
                threw := true
            eq("errors still thrown", IsSet(threw), true)
            quiet := Logger.Watch("quiet task", () => (Sleep(60), "done"), true)   ; quiet: no line (the task logs a summary), stalls still reported
            eq("quiet returns", quiet(), "done")
            Logger.Flush()
            logText := FileExist(Logger.File) ? FileRead(Logger.File, "UTF-8") : ""
            eq("fast not logged", InStr(logText, "fast task") > 0, false)
            eq("slow logged", RegExMatch(logText, "Perf: slow slow task \d+ ms") > 0, true)
            eq("failing logged too", InStr(logText, "Perf: slow failing task") > 0, true)
            eq("quiet not logged", InStr(logText, "quiet task") > 0, false)
            eq("stalls reported", stalls, "slow task,failing task,quiet task,")
        } finally {
            try FileDelete(Logger.File)
            Logger.Enabled := saved[1], Logger.File := saved[2], Logger.Immediate := saved[3], Logger.SlowMs := saved[4]
            Logger.StallMs := saved[5], Logger.OnStall := saved[6]
        }
        eq("default threshold", Logger.SlowMs "|" Logger.StallMs, "50|1000")
        for source, label in Map("Core\Usage", "save usage", "Core\Knowledge", "save knowledge", "Providers\ClipboardProvider", "save clipboard"
                             , "Extensions\QuickSwitch", "quick switch watch", "Core\FileIndex", "file index scan", "UI\IconCache", "save icon cache")
            eq("watched: " label, InStr(FileRead(A_ScriptDir "\..\Src\" source ".ahk", "UTF-8"), 'Logger.Watch("' label '"') > 0, true)
    }

    ; The released v2026.08.12 used ALTRun.ini: imported as a whole at the first start of the new version
    static LegacyIni() {
        eq := (n, a, e) => TestRunner.Equal("LegacyIni." n, a, e)
        folder := A_Temp "\ALTRunLegacyTest"
        try DirDelete(folder, true)
        DirCreate(folder)
        iniFile := folder "\ALTRun.ini"
        ; like the files 2.x writes: UTF-16, comment lines, = and ; escaped in keys
        FileAppend("
        (
[Config]
AutoStartup=0
Chinese=1
FileMgr=C:\Apps\TotalCMD64.exe /O /T /S
IndexDir=A_ProgramsCommon,A_StartMenu,C:\Path\IndexLocation
IndexType=*.lnk,*.exe
IndexDepth=2
StruCalc=1
AutoSwitchDir=1
SpaceToRun=1
KeepInput=0
AutoEngIME=1
[Hotkey]
GlobalHotkey1=~!Space
GlobalHotkey2=!r
TotalCMDDir=^g
CondTitle=ahk_exe RAPTW.exe
CondHotkey=~Mbutton
CondAction=PTTools
[UserCommand]
; This section is User-Defined commands, modify as desired
; Format: Command Type | Command | Description=Rank
File | C:\Windows\Notepad.exe=9
Dir | A_Desktop | Desktop=99
CMD | cmd.exe /k ipconfig | Check IP Address=9
URL | https://www.google.com/search?q_Equal_x_Semicolon_y | Google Query=5
Dir | Q:\Demo\P1001 - Riverside Park | Tower A, B, C=3
Func | PTTools | PT Tools (AHK)=99
[History]
1=Dir | A_Desktop | Desktop
        )", iniFile, "UTF-16")

        data := SchemaMigration.ReadLegacyIni(iniFile)
        eq("config number", data["Config"]["IndexDepth"], 2)
        eq("config value with spaces", data["Config"]["FileMgr"], "C:\Apps\TotalCMD64.exe /O /T /S")
        eq("comments skipped", data["UserCommand"].Count, 6)
        TestRunner.True("LegacyIni.escaped key restored", data["UserCommand"].Has("URL | https://www.google.com/search?q=x;y | Google Query"))
        eq("detected as 2.x", SchemaMigration.DetectVersion(data), 2)

        ; The full start-up: no ALTRun.json, only ALTRun.ini in the program folder
        savedFile := AppSettings.File, savedLegacy := AppSettings.LegacyFile, savedData := AppSettings.Data
        AppSettings.File := folder "\Data\ALTRun.json", AppSettings.LegacyFile := folder "\ALTRun.json"
        AppSettings.ImportedFrom := "", AppSettings.MigratedFrom := 0, AppSettings.MovedFrom := ""
        AppSettings.Load()
        settings := AppSettings.Data
        eq("imported from", AppSettings.ImportedFrom, iniFile)
        eq("upgrade, not a new installation", AppSettings.FirstRun, false)
        eq("version", settings["SchemaVersion"], AppSettings.CurrentVersion)
        eq("json written to Data", FileExist(folder "\Data\ALTRun.json") != "", true)
        eq("nothing moved", AppSettings.MovedFrom, "")
        eq("ini kept", FileExist(iniFile) != "", true)
        eq("hotkey", settings["General"]["Hotkey"], "!Space")
        eq("second hotkey", settings["General"]["SecondaryHotkey"], "!r")
        eq("language", settings["General"]["Language"], "zh-CN")
        eq("startup", settings["General"]["LaunchAtLogin"], 0)
        eq("file manager", settings["General"]["FileManager"], "C:\Apps\TotalCMD64.exe /O /T /S")
        eq("index depth", settings["Features"]["Applications"]["Depth"], 2)
        eq("index placeholder dropped", settings["Features"]["Applications"]["Folders"].Length, 2)
        eq("structural calc", settings["Features"]["Calculator"]["StructuralCalc"], 1)
        eq("quick switch", settings["Extensions"]["QuickSwitch"]["AutoSwitch"], 1)
        eq("space to run", settings["Keyboard"]["SpaceToRun"], 1)
        eq("keep input off", settings["Window"]["KeepLastQuery"], 0)
        eq("english input", settings["Keyboard"]["SwitchToEnglishInput"], 1)
        eq("not left in General", settings["General"].Has("SpaceToRun") "|" settings["General"].Has("KeepLastQuery"), "0|0")
        eq("conditional hotkey", settings["Hotkeys"][1]["Action"], "PTTools")
        eq("commands (Func skipped)", settings["CustomCommands"].Length, 5)
        commands := Map()
        for command in settings["CustomCommands"]
            commands[command["Title"]] := command
        eq("folder command", commands["Tower A, B, C"]["Target"], "Q:\Demo\P1001 - Riverside Park")
        eq("command args", commands["Check IP Address"]["Arguments"], "/k ipconfig")
        eq("url unescaped", commands["Google Query"]["Target"], "https://www.google.com/search?q=x;y")
        eq("file title", commands["Notepad"]["Type"], "File")

        ; an ALTRun.ini written by the real v2026.08.12 (UTF-16, with default commands) + a command and settings the user added
        fixture := SchemaMigration.Upgrade(SchemaMigration.ReadLegacyIni(A_ScriptDir "\Fixtures\ALTRun.v2026.08.12.ini"), 2)
        eq("fixture commands", fixture["CustomCommands"].Length, 10)
        eq("fixture language", fixture["General"]["Language"], "zh-CN")
        eq("fixture keep input (2.x default on)", fixture["Window"]["KeepLastQuery"], 1)
        eq("keep last query default off", AppSettings.Defaults()["Window"]["KeepLastQuery"], 0)
        eq("fixture hotkey", fixture["Hotkeys"][1]["Key"], "~Mbutton")

        ; second start: ALTRun.json exists now, no import again
        AppSettings.ImportedFrom := ""
        AppSettings.Load()
        eq("no second import", AppSettings.ImportedFrom, "")

        AppSettings.File := savedFile, AppSettings.LegacyFile := savedLegacy, AppSettings.Data := savedData
        AppSettings.ImportedFrom := "", AppSettings.MigratedFrom := 0
        try DirDelete(folder, true)
    }

    ; A new installation (no ALTRun.json, no ALTRun.ini) asks whether to start at login: off until answered, asked only once;
    ; settings that already exist (or can't be read) aren't a new installation and keep their value
    static FirstRunLaunchAtLogin() {
        eq := (n, a, e) => TestRunner.Equal("FirstRunLaunchAtLogin." n, a, e)
        TestRunner.True("FirstRunLaunchAtLogin.default still on", AppSettings.Defaults()["General"]["LaunchAtLogin"] = 1)
        root := A_Temp "\ALTRunFirstRunTest"
        try DirDelete(root, true)
        DirCreate(root)
        savedFile := AppSettings.File, savedLegacy := AppSettings.LegacyFile, savedData := AppSettings.Data
        savedAsk := App._askLaunchFn, savedShortcuts := App._shortcutsFn, savedNotice := AppSettings._noticeFn, savedRestore := AppSettings._askFn
        stored := () => JSON.Parse(FileRead(AppSettings.File, "UTF-8"))["General"]["LaunchAtLogin"]
        try {
            AppSettings.File := root "\Data\ALTRun.json", AppSettings.LegacyFile := root "\ALTRun.json"
            AppSettings.ImportedFrom := "", AppSettings.MigratedFrom := 0, AppSettings.MovedFrom := ""
            AppSettings.Load()
            eq("new installation", AppSettings.FirstRun, true)
            eq("off until answered", AppSettings.General["LaunchAtLogin"] "|" stored(), "0|0")

            asked := "", shortcuts := 0
            App._askLaunchFn := (text) => (asked := text, true)
            App._shortcutsFn := () => shortcuts++
            eq("yes", App.AskLaunchAtLogin(), 1)
            eq("yes: on and saved", AppSettings.General["LaunchAtLogin"] "|" stored(), "1|1")
            eq("asked with the text", asked, I18n.T("App.AskLaunchAtLogin"))
            eq("yes: shortcuts updated", shortcuts, 1)
            App._askLaunchFn := (text) => false
            eq("no", App.AskLaunchAtLogin(), 0)
            eq("no: off and saved", AppSettings.General["LaunchAtLogin"] "|" stored() "|" shortcuts, "0|0|2")

            AppSettings.Load()                                              ; the next start: the file is there now
            eq("asked only once", AppSettings.FirstRun, false)
            eq("answer kept", AppSettings.General["LaunchAtLogin"], 0)

            data := AppSettings.Defaults()                                  ; settings that already exist (an upgrade): unchanged
            FileDelete(AppSettings.File), FileAppend(JSON.Stringify(data), AppSettings.File, "UTF-8")
            AppSettings.Load()
            eq("existing settings", AppSettings.FirstRun "|" AppSettings.General["LaunchAtLogin"], "0|1")

            ; a file that can't be read is set aside and the defaults are used: settings the user had, not a new installation
            try FileDelete(AppSettings.BackupFile)
            AppSettings._noticeFn := (text) => 0, AppSettings._askFn := (text) => false
            FileDelete(AppSettings.File), FileAppend("{not json", AppSettings.File, "UTF-8")
            AppSettings.Load()
            eq("invalid file", AppSettings.FirstRun "|" AppSettings.General["LaunchAtLogin"], "0|1")
        } finally {
            App._askLaunchFn := savedAsk, App._shortcutsFn := savedShortcuts, AppSettings._noticeFn := savedNotice, AppSettings._askFn := savedRestore
            AppSettings.File := savedFile, AppSettings.LegacyFile := savedLegacy, AppSettings.Data := savedData
            AppSettings.ImportedFrom := "", AppSettings.MigratedFrom := 0, AppSettings.MovedFrom := "", AppSettings.FirstRun := false
            try DirDelete(root, true)
        }
    }

    ; An old ALTRun.json in the program folder moves to Data\ at start-up
    static SettingsLocation() {
        eq := (n, a, e) => TestRunner.Equal("SettingsLocation." n, a, e)
        read := (f) => FileExist(f) ? FileRead(f, "UTF-8") : "<missing>"
        write := (f, text) => (FileExist(f) && FileDelete(f), FileAppend(text, f, "UTF-8"))
        eq("default file in Data", AppSettings.File, AppSettings.DataDir "\ALTRun.json")

        root := A_Temp "\ALTRunSettingsTest"
        try DirDelete(root, true)
        DirCreate(root)
        savedFile := AppSettings.File, savedLegacy := AppSettings.LegacyFile, savedData := AppSettings.Data
        AppSettings.File := root "\Data\ALTRun.json", AppSettings.LegacyFile := root "\ALTRun.json"

        ; the 3.x layout: ALTRun.json, upgrade backups and .bad all in the program folder, no Data\ yet
        old := AppSettings.Defaults()
        old["SchemaVersion"] := 3, old["General"]["Hotkey"] := "#Space"
        write(root "\ALTRun.json", JSON.Stringify(old))
        write(root "\ALTRun.v2.backup.json", "backup")
        write(root "\ALTRun.json.bad", "bad")
        write(root "\ALTRun.ini", "[Config]")
        AppSettings.MovedFrom := "", AppSettings.MigratedFrom := 0, AppSettings.ImportedFrom := ""
        AppSettings.Load()
        eq("moved from", AppSettings.MovedFrom, root "\ALTRun.json")
        eq("old file gone", FileExist(root "\ALTRun.json"), "")
        eq("settings kept", AppSettings.General["Hotkey"], "#Space")
        eq("not imported again", AppSettings.ImportedFrom, "")
        eq("schema upgraded", AppSettings.MigratedFrom, 3)
        eq("upgrade backup in Data", FileExist(root "\Data\ALTRun.v3.backup.json") != "", true)
        eq("old backups moved", read(root "\Data\ALTRun.v2.backup.json") "|" read(root "\Data\ALTRun.json.bad"), "backup|bad")
        eq("ini left alone", read(root "\ALTRun.ini"), "[Config]")

        ; the next start: already in Data\, no move
        AppSettings.MovedFrom := "", AppSettings.MigratedFrom := 0
        AppSettings.Load()
        eq("second start", AppSettings.MovedFrom "|" AppSettings.MigratedFrom, "|0")

        ; both exist (e.g. an old version run again made another): the one in Data\ is used, the old file left alone
        write(root "\ALTRun.json", "{}")
        AppSettings.Load()
        eq("both exist: Data wins", AppSettings.General["Hotkey"] "|" AppSettings.MovedFrom, "#Space|")
        eq("both exist: old file kept", read(root "\ALTRun.json"), "{}")

        ; can't move (the file is in use): keep the old location this time
        FileDelete(root "\Data\ALTRun.json")
        lock := FileOpen(root "\ALTRun.json", "r -rwd")
        AppSettings.MoveLegacyFile()
        lock.Close()
        eq("locked: keep using old file", AppSettings.File "|" AppSettings.MovedFrom, root "\ALTRun.json|")

        AppSettings.File := savedFile, AppSettings.LegacyFile := savedLegacy, AppSettings.Data := savedData
        AppSettings.MovedFrom := "", AppSettings.MigratedFrom := 0, AppSettings.ImportedFrom := ""
        try DirDelete(root, true)
    }

    ; A settings file that can't be read is not a damaged one: tried again, then the user retries or quits; it is never renamed and
    ; nothing is written over it. An invalid file that can't be kept as .bad is treated the same way
    static _ReadFails() {                                                   ; as a file held by another program: ERROR_SHARING_VIOLATION
        throw OSError(32, -1)
    }

    static SettingsUnreadable() {
        eq := (n, a, e) => TestRunner.Equal("SettingsUnreadable." n, a, e)
        dir := A_Temp "\ALTRun-unreadable-test"
        try DirDelete(dir, true)
        DirCreate(dir)
        saved := {File: AppSettings.File, Data: AppSettings.Data, Good: AppSettings._fileGood, Retry: AppSettings._retryFn, Quit: AppSettings._quitFn
            , Ask: AppSettings._askFn, Notice: AppSettings._noticeFn, Read: SafeFile.readFn, Wait: SafeFile.ReadWaitMs}
        state := {Fail: 0, Reads: 0, Asked: [], Quit: 0, Retries: 0}
        SafeFile.ReadWaitMs := 0
        SafeFile.readFn := (file, encoding) => (state.Reads += 1, (state.Fail = -1 || state.Reads <= state.Fail) ? CoreTests._ReadFails() : FileRead(file, encoding))
        AppSettings._retryFn := (text) => (state.Asked.Push(text), state.Asked.Length <= state.Retries)
        AppSettings._quitFn := () => state.Quit += 1
        AppSettings._askFn := (text) => false, AppSettings._noticeFn := (text) => 0
        content := (file) => FileExist(file) ? FileRead(file, "UTF-8") : "none"
        try {
            AppSettings.File := dir "\ALTRun.json", AppSettings._fileGood := false
            AppSettings.Data := Map("A", 1), AppSettings.Save()
            good := content(AppSettings.File)

            state.Fail := 3, state.Reads := 0                               ; busy for a moment: read on the 4th try, nobody asked
            data := AppSettings._ReadFile()
            eq("busy for a moment: read", data["A"] "|" state.Reads "|" state.Asked.Length "|" AppSettings._fileGood, "1|4|0|1")

            state.Fail := -1, state.Reads := 0, state.Retries := 1          ; never readable: asked, retried once, then quit
            thrown := ""
            try AppSettings._ReadFile()
            catch as e
                thrown := e.Message
            eq("unreadable: asked twice, quit once", state.Asked.Length "|" state.Quit "|" (thrown != ""), "2|1|1")
            eq("unreadable: tried ReadTries times each", state.Reads, SafeFile.ReadTries * 2)
            eq("unreadable: the message names the file", InStr(state.Asked[1], AppSettings.File) > 0, true)
            eq("unreadable: file untouched, no .bad", (content(AppSettings.File) == good) "|" FileExist(AppSettings.File ".bad"), "1|")
            eq("unreadable: not counted as a good file", AppSettings._fileGood, 0)

            state.Fail := 0, state.Asked := [], state.Quit := 0, state.Retries := 0   ; invalid, and it can't be kept as .bad (a folder has that name)
            FileDelete(AppSettings.File), FileAppend("{broken", AppSettings.File, "UTF-8-RAW")
            FileAppend("older", AppSettings.File ".bad", "UTF-8-RAW")
            lock := FileOpen(AppSettings.File ".bad", "r -rwd")             ; held by another program: can't be replaced
            thrown := ""
            try AppSettings._ReadFile()
            catch as e
                thrown := e.Message
            eq("invalid and can't be set aside: asked, quit", state.Asked.Length "|" state.Quit "|" (thrown != ""), "1|1|1")
            lock.Close()
            eq("invalid and can't be set aside: file untouched", content(AppSettings.File) "|" content(AppSettings.File ".bad"), "{broken|older")

            data := AppSettings._ReadFile()                                 ; as before when it can be kept: .bad, then the defaults
            eq("invalid: kept as .bad", data.Count "|" content(AppSettings.File ".bad") "|" FileExist(AppSettings.File), "0|{broken|")

            state.Fail := 0, state.Reads := 0                               ; SafeFile.ReadText itself: a missing file throws at once
            missing := ""
            try SafeFile.ReadText(dir "\none.json")
            catch OSError as e
                missing := e.Number
            eq("ReadText: a missing file isn't tried again", missing "|" state.Reads, "2|1")
        } finally {
            AppSettings.File := saved.File, AppSettings.Data := saved.Data, AppSettings._fileGood := saved.Good
            AppSettings._retryFn := saved.Retry, AppSettings._quitFn := saved.Quit, AppSettings._askFn := saved.Ask, AppSettings._noticeFn := saved.Notice
            SafeFile.readFn := saved.Read, SafeFile.ReadWaitMs := saved.Wait
            try DirDelete(dir, true)
        }
    }

    ; Settings saved by a newer ALTRun keep their version (written back as this version's, the newer one would upgrade them again)
    ; and the entries this version doesn't know
    static SettingsNewer() {
        eq := (n, a, e) => TestRunner.Equal("SettingsNewer." n, a, e)
        root := A_Temp "\ALTRun-newer-test"
        try DirDelete(root, true)
        DirCreate(root "\Data")
        saved := {File: AppSettings.File, Legacy: AppSettings.LegacyFile, Data: AppSettings.Data, Good: AppSettings._fileGood, Newer: AppSettings.NewerVersion
            , Migrated: AppSettings.MigratedFrom, Imported: AppSettings.ImportedFrom, Moved: AppSettings.MovedFrom}
        try {
            AppSettings.File := root "\Data\ALTRun.json", AppSettings.LegacyFile := root "\ALTRun.json"
            newer := AppSettings.Defaults(), version := AppSettings.CurrentVersion + 2
            newer["SchemaVersion"] := version, newer["FromTheFuture"] := Map("Kept", 1), newer["General"]["Hotkey"] := "#Space"
            FileAppend(JSON.Stringify(newer), AppSettings.File, "UTF-8-RAW")
            AppSettings.NewerVersion := 0, AppSettings.MigratedFrom := 0, AppSettings.ImportedFrom := "", AppSettings.MovedFrom := ""
            AppSettings.Load()
            eq("noted, not upgraded", AppSettings.NewerVersion "|" AppSettings.MigratedFrom, version "|0")
            eq("settings used", AppSettings.General["Hotkey"], "#Space")
            AppSettings.General["Hotkey"] := "#a", AppSettings.Save()
            written := JSON.Parse(FileRead(AppSettings.File, "UTF-8"))
            eq("saved with its version and unknown entries", written["SchemaVersion"] "|" written["FromTheFuture"]["Kept"] "|" written["General"]["Hotkey"], version "|1|#a")
            eq("no upgrade backup", FileExist(SchemaMigration.BackupFile(AppSettings.File, version)), "")
            current := AppSettings.Defaults()
            FileDelete(AppSettings.File), FileAppend(JSON.Stringify(current), AppSettings.File, "UTF-8-RAW")
            AppSettings.NewerVersion := 0
            AppSettings.Load()
            eq("this version's file: nothing noted", AppSettings.NewerVersion "|" AppSettings.Data["SchemaVersion"], "0|" AppSettings.CurrentVersion)
        } finally {
            AppSettings.File := saved.File, AppSettings.LegacyFile := saved.Legacy, AppSettings.Data := saved.Data, AppSettings._fileGood := saved.Good
            AppSettings.NewerVersion := saved.Newer, AppSettings.MigratedFrom := saved.Migrated, AppSettings.ImportedFrom := saved.Imported, AppSettings.MovedFrom := saved.Moved
            try DirDelete(root, true)
        }
    }

    ; Usage statistics: counted per day and feature; totals / per day / save and load (with temporary files, not the real Data\Usage.json)
    static UsageStats() {
        eq := (n, a, e) => TestRunner.Equal("Usage." n, a, e)
        saved := {File: Usage.File, Days: Usage.Days, Since: Usage.Since}
        Usage.File := A_Temp "\ALTRun-usage-test.json"
        try FileDelete(Usage.File)
        Usage.Days := Map(), Usage.Since := ""
        try {
            Usage.Count("Show", "2026-09-20")
            Usage.Count("Applications", "2026-09-20")
            Usage.Count("Applications", "2026-09-26")
            Usage.Count("Applications", "2026-09-26")
            Usage.Count("Show", "2026-09-26")
            Usage.Count("Calculator", "2026-09-25")
            Usage.Count("Calculator", "2026-08-01")
            eq("since", Usage.Since, "2026-09-20")
            today := Usage.Summary(1, "2026-09-26")
            eq("today", today["Applications"] "|" today["Show"] "|" Usage.Total(today), "2|1|2")
            eq("7 days (from 09-20)", Usage.Total(Usage.Summary(7, "2026-09-26")), 4)
            eq("6 days (not 09-20)", Usage.Total(Usage.Summary(6, "2026-09-26")), 3)
            eq("all", Usage.Total(Usage.Summary(0)), 5)
            daily := Usage.Daily(3, "2026-09-26")
            eq("daily", daily.Length "|" daily[1][1] "|" daily[1][2] "|" daily[2][2] "|" daily[3][1] "|" daily[3][2], "3|2026-09-24|0|1|2026-09-26|2")
            eq("daily across month end", Usage.Daily(2, "2026-10-01")[1][1], "2026-09-30")

            Usage.Days := Map()
            Usage.CountItem({Provider: "CustomCommands", Kind: "file"})
            Usage.CountItem({Provider: "", Kind: "url"})                    ; web search fallback
            Usage.CountItem({Provider: "", Kind: ""})                       ; file search fallback
            Usage.CountItem({Provider: "Help", Kind: "url"})                ; the cheat sheet doesn't count
            all := Usage.Summary(0)
            eq("count item", all["CustomCommands"] "|" all["WebSearch"] "|" all["FileSearch"] "|" all.Has("Help"), "1|1|1|0")

            Usage.Days := Map()
            Usage.CountItem({Provider: "System", Kind: ""})                 ; run from the search window: the feature and the command
            Usage.CountCommand("Lock")
            Usage.CountCommand("Lock")                                      ; from a hotkey: only the command
            Usage.CountCommand("")
            all := Usage.Summary(0)
            eq("count command", all["System"] "|" all["System:Lock"] "|" all.Count, "1|2|2")
            eq("commands not in total", Usage.Total(all) "|" Usage.Daily(1)[1][2], "1|1")

            valid := Usage.ValidDays(Map("2026-11-01", Map("A", 2, "B", "x"), "bad", Map("A", 1), "2026-11-02", "not a map"))
            eq("load: only usable days and counts", valid.Count "|" valid["2026-11-01"].Count "|" valid["2026-11-01"]["A"], "1|1|2")
            eq("load: not a map", Usage.ValidDays([1, 2]).Count, 0)
            Usage.Days := Map("2020-01-01", Map("Calculator", 9))           ; too old: removed when saving
            Usage.Count("Snippets")
            Usage.Save()
            Usage.Days := Map(), Usage.Since := ""
            Usage.Load()
            eq("save / load", Usage.Total(Usage.Summary(0)) "|" Usage.Days.Has("2020-01-01"), "1|0")
            Usage.Clear()
            eq("clear", Usage.Days.Count "|" Usage.Since, "0|")
        } finally {
            try FileDelete(Usage.File)
            Usage.File := saved.File, Usage.Days := saved.Days, Usage.Since := saved.Since
        }
    }

    ; JSON: escaping, numbers, nesting, round trips; reading large files is linear (passing the whole text by value used to get slower with size)
    static JsonReadWrite() {
        eq := (n, a, e) => TestRunner.Equal("Json." n, a, e)
        ok := (n, c) => TestRunner.True("Json." n, c)
        data := JSON.Parse('{"a": "x\"y", "b": [1, -2.5, 3e2, true, false, null], "c": {"d": "\u4e2d\n\t\/\\"}, "e": "", "f": "C:\\Temp\\"}')
        eq("escaped quote", data["a"], 'x"y')
        eq("numbers", data["b"][1] "|" data["b"][2] "|" data["b"][3], "1|-2.5|300.0")
        eq("true false null", data["b"][4] "|" data["b"][5] "|" data["b"][6], "1|0|")
        eq("escapes", data["c"]["d"], "中`n`t/\")
        eq("empty string", data["e"], "")
        eq("backslash before quote", data["f"], "C:\Temp\")
        eq("empty containers", JSON.Stringify(JSON.Parse('{"x": [], "y": {}}')), '{`r`n  "x": [],`r`n  "y": {}`r`n}')
        original := Map("Text", 'line1`r`nline2 "quoted" \ back`ttab', "List", [1, "two", Map("k", "v")])
        again := JSON.Parse(JSON.Stringify(original))
        eq("round trip text", again["Text"], original["Text"])
        eq("round trip nested", again["List"][3]["k"], "v")
        for bad in ['{"a": 1', '{"a" 1}', '[1, 2', '"open', '{a: 1}', '[1 2]', '@']
            ok("error: " bad, !JsonReadWrite_Parses(bad))
        try {
            JSON.Parse('{`n  "a": 1,`n  "b" 2`n}')
            eq("error line and column", "no error", "an error")
        } catch as e {
            eq("error line and column", e.Message "|" e.Extra, "JSON: line 3, column 7: ':' expected|3")
        }

        ; control characters (e.g. ESC copied from a terminal) are written as \u001B; no raw control characters in the file
        control := "a" Chr(27) "[0m" Chr(8) Chr(12) Chr(1) "z"
        written := JSON.Stringify(Map("Text", control))
        ok("control chars escaped", !RegExMatch(written, "[\x00-\x08\x0B\x0C\x0E-\x1F]") && InStr(written, "\u001B[0m\u0008\u000C\u0001z"))
        eq("control chars round trip", JSON.Parse(written)["Text"], control)
        ; Writing files (SafeFile.WriteText, used by JSON.WriteFile): a temporary file first, then replaced; no BOM, no .tmp left behind
        dir := A_Temp "\ALTRun-json-test"
        try DirDelete(dir, true)
        jsonFile := dir "\sub\data.json"
        JSON.WriteFile(jsonFile, Map("k", "中文"))
        JSON.WriteFile(jsonFile, Map("k", "v2"))
        firstByte := FileOpen(jsonFile, "r").RawRead(bytes := Buffer(3), 3) ? NumGet(bytes, 0, "UChar") : 0
        eq("write file", JSON.Parse(FileRead(jsonFile, "UTF-8"))["k"] "|" (firstByte = 0xEF ? "bom" : "no bom") "|" (FileExist(jsonFile "*.tmp") ? "tmp" : ""), "v2|no bom|")
        locked := FileOpen(jsonFile, "r -rwd")                              ; a sync folder / antivirus holds the file for a moment: written once it is released
        SetTimer(() => locked.Close(), -300)
        JSON.WriteFile(jsonFile, Map("k", "v3"))
        eq("write file: retries while locked", JSON.Parse(FileRead(jsonFile, "UTF-8"))["k"], "v3")
        locked := FileOpen(jsonFile, "r -rwd"), saved := SafeFile.MoveTries, SafeFile.MoveTries := 2
        failed := false
        try JSON.WriteFile(jsonFile, Map("k", "v4"))
        catch
            failed := true
        locked.Close(), SafeFile.MoveTries := saved
        if failed                                                           ; Wine may not support exclusive opening; then the write just succeeds
            eq("write file: gives up, original kept, no tmp left", JSON.Parse(FileRead(jsonFile, "UTF-8"))["k"] "|" (FileExist(jsonFile "*.tmp") ? "tmp" : ""), "v3|")
        binFile := dir "\data.bin", bytes := Buffer(4), NumPut("UInt", 0x01020304, bytes)    ; binary content through SafeFile.Write
        SafeFile.Write(binFile, (out) => (out.Write("AB"), out.RawWrite(bytes, 4)), 6)
        back := FileRead(binFile, "RAW")
        eq("write binary", back.Size "|" StrGet(back, 2, "CP0") "|" Format("{:X}", NumGet(back, 2, "UInt")), "6|AB|1020304")
        failed := false
        try SafeFile.Write(binFile, (out) => (out.Write("x"), Integer("not a number")), 1)
        catch
            failed := true
        eq("write: a writer error keeps the old file, no tmp left", failed "|" FileGetSize(binFile) "|" (FileExist(binFile "*.tmp") ? "tmp" : ""), "1|6|")
        ; A full disk: AutoHotkey's Write / RawWrite don't report it, the file is only shorter. It must not replace the good one (settings were lost so)
        failed := ""
        try SafeFile.Write(binFile, (out) => out.RawWrite(bytes, 3), 4)
        catch as e
            failed := InStr(e.Message, "(3 / 4 bytes)") > 0
        eq("write: cut short is an error, old file kept, no tmp left", failed "|" FileGetSize(binFile) "|" (FileExist(binFile "*.tmp") ? "tmp" : ""), "1|6|")
        flush := SafeFile.flushFn, failed := ""
        try {
            SafeFile.flushFn := (handle) => 112                             ; ERROR_DISK_FULL
            try SafeFile.WriteText(jsonFile, "lost")
            catch OSError as e
                failed := e.Number
            eq("write: a failed flush is an error, old file kept, no tmp left", failed "|" (FileRead(jsonFile, "UTF-8") = "lost") "|" (FileExist(jsonFile "*.tmp") ? "tmp" : ""), "112|0|")
            SafeFile.flushFn := (handle) => 50                              ; ERROR_NOT_SUPPORTED: a drive that can't flush; saving still works there
            SafeFile.WriteText(dir "\noflush.txt", "a中😀" Chr(0xD83D) "`n")   ; also a lone surrogate: the size must still match
            eq("write: a drive that can't flush", FileRead(dir "\noflush.txt", "UTF-8"), "a中😀" Chr(0xFFFD) "`n")
        } finally
            SafeFile.flushFn := flush
        SafeFile.WriteText(dir "\empty.txt", "")
        eq("write: an empty text", FileGetSize(dir "\empty.txt"), 0)
        ; Overlapping writes of one file: while the first waits for the locked file (Sleep), a timer writes the file again. Each has
        ; its own temporary file (a shared one was deleted by the second write and the first failed after 2 s of retries), and the
        ; first, finding the later content already written, keeps it instead of putting its older content over it
        overlap := dir "\overlap.json", order := []
        SafeFile.WriteText(overlap, "old")
        locked := FileOpen(overlap, "r -rwd")
        SetTimer(() => (locked.Close(), SafeFile.WriteText(overlap, "second"), order.Push("second")), -150)
        start := A_TickCount
        SafeFile.WriteText(overlap, "first"), order.Push("first")
        TestUtil.WaitFor(() => order.Length = 2)
        eq("overlapping writes: both done, the later content kept, no tmp left"
            , order.Length "|" FileRead(overlap, "UTF-8") "|" (FileExist(dir "\*.tmp") ? "tmp" : ""), "2|second|")
        ok("overlapping writes: no 2 s of retries (" (A_TickCount - start) " ms)", A_TickCount - start < 1500)
        ; a temporary file that has gone while waiting isn't retried for 2 s: the write fails at once, the file keeps its content
        locked := FileOpen(overlap, "r -rwd"), code := "", start := A_TickCount
        SetTimer(() => (DeleteTemp(), locked.Close()), -150)
        DeleteTemp() {
            Loop Files, dir "\overlap.json.*.tmp"
                FileDelete(A_LoopFileFullPath)
        }
        try SafeFile.WriteText(overlap, "third")
        catch OSError as e
            code := e.Number
        if (code != "")                                                     ; Wine may not support exclusive opening; then the write just succeeds
            eq("temporary file gone: fails at once, content kept", code "|" (A_TickCount - start < 1500) "|" FileRead(overlap, "UTF-8"), "2|1|second")
        DirDelete(dir, true)

        ; In OneDrive the temporary file is on this PC, not in the synced folder; next to the file outside OneDrive, on another drive, and when
        ; the folder on this PC can't be used
        env := [EnvGet("OneDrive"), EnvGet("OneDriveConsumer"), EnvGet("OneDriveCommercial")], localWas := SafeFile.LocalDir, besideWas := SafeFile._beside, move := SafeFile.moveFn, place := ""
        DirCreate(dir "\Cloud\Data"), DirCreate(dir "\Clouds"), FileAppend("x", dir "\a file")
        Where(file, text) {
            Seen(out) {
                place .= (FileExist(file ".*.tmp") ? "beside " : "") (FileExist(dir "\Temp\*.tmp") ? "local " : "")
                out.Write(text)
            }
            place := "", SafeFile.Write(file, Seen, StrLen(text))
            return place FileRead(file, "UTF-8") ((FileExist(file ".*.tmp") || FileExist(dir "\Temp\*.tmp")) ? " tmp left" : "")
        }
        try {
            EnvSet("OneDrive", ""), EnvSet("OneDriveConsumer", ""), EnvSet("OneDriveCommercial", dir "\Cloud\"), SafeFile.LocalDir := dir "\Temp", SafeFile._beside := Map()
            eq("OneDrive: written on this PC, new and replaced", Where(dir "\Cloud\Data\a.json", "one") "|" Where(dir "\Cloud\Data\a.json", "two"), "local one|local two")
            eq("OneDrive: another folder", Where(dir "\Clouds\a.json", "one"), "beside one")
            locked := FileOpen(dir "\Cloud\Data\a.json", "r -rwd"), tries := SafeFile.MoveTries, SafeFile.MoveTries := 2, code := ""
            try SafeFile.WriteText(dir "\Cloud\Data\a.json", "lost")
            catch OSError as e
                code := e.Number
            locked.Close(), SafeFile.MoveTries := tries
            if (code != "")                                                 ; Wine may not support exclusive opening
                eq("OneDrive: held too long, the old one kept, no tmp left", FileRead(dir "\Cloud\Data\a.json", "UTF-8") (FileExist(dir "\Temp\*.tmp") ? " tmp left" : ""), "two")
            SafeFile.LocalDir := dir "\a file\Temp"
            eq("OneDrive: this PC's folder can't be made", Where(dir "\Cloud\Data\b.json", "one"), "beside one")
            SafeFile.LocalDir := dir "\Temp", SafeFile._beside := Map()
            SafeFile.moveFn := (from, target) => InStr(from, dir "\Temp\") ? 17 : move(from, target)   ; ERROR_NOT_SAME_DEVICE
            eq("OneDrive on another drive: then beside, at once the next time", Where(dir "\Cloud\Data\c.json", "one") "|" Where(dir "\Cloud\Data\c.json", "two"), "local beside one|beside two")
            SafeFile.moveFn := move, FileAppend("x", dir "\Temp\Any.json.8.1.tmp"), FileSetTime(DateAdd(A_Now, -25, "Hours"), dir "\Temp\Any.json.8.1.tmp")
            App._CleanUpTempFiles(), eq("OneDrive: left behind on this PC, deleted", FileExist(dir "\Temp\Any.json.8.1.tmp"), "")
        } finally {
            EnvSet("OneDrive", env[1]), EnvSet("OneDriveConsumer", env[2]), EnvSet("OneDriveCommercial", env[3]), SafeFile.LocalDir := localWas, SafeFile._beside := besideWas, SafeFile.moveFn := move
            DirDelete(dir, true)
        }

        ; Temporary files a killed ALTRun left behind: only ALTRun's own, a day old or more, in the folder itself and in Clipboard
        old := ["Knowledge.json.31784.22.tmp", "FileIndex.bin.8.1.tmp", "ALTRun.json.bak.8.2.tmp", "Clipboard\20261218102000-123456.txt.8.3.tmp"]
        kept := ["Knowledge.json", "Knowledge.json.tmp", "Knowledge.json.22.tmp", "Knowledge.json.31784.22.tmp.txt", "other.json.31784.22.tmp", "31784.22.tmp"
            , "Sub\Knowledge.json.8.1.tmp", "Clipboard\20261218102000-123456.txt", "Clipboard\notes.txt.8.3.tmp"]
        DirCreate(dir "\Sub"), DirCreate(dir "\Clipboard")
        for names in [old, kept]
            for name in names
                FileAppend("x", dir "\" name), FileSetTime(DateAdd(A_Now, -25, "Hours"), dir "\" name)
        FileAppend("x", dir "\Usage.json.8.4.tmp"), FileSetTime(DateAdd(A_Now, -23, "Hours"), dir "\Usage.json.8.4.tmp")   ; not a day old: maybe being written
        kept.Push("Usage.json.8.4.tmp")
        try FileAppend("x", dir "\，（a.json.8.1.tmp"), kept.Push("，（a.json.8.1.tmp")    ; see ProjectTests.RawRegex; Wine in the C locale can't create such a name
        eq("left behind: deleted", App._CleanUpTempFiles(["", dir, dir "\none"]), old.Length)
        wrong := ""
        for name in old
            wrong .= FileExist(dir "\" name) ? name " still there " : ""
        for name in kept
            wrong .= FileExist(dir "\" name) ? "" : name " deleted "
        eq("left behind: only those", wrong, "")
        FileAppend("x", dir "\Knowledge.json.8.9.tmp"), FileSetTime(DateAdd(A_Now, -3, "Days"), dir "\Knowledge.json.8.9.tmp"), locked := FileOpen(dir "\Knowledge.json.8.9.tmp", "r -rwd")
        count := App._CleanUpTempFiles([dir]), locked.Close()
        if FileExist(dir "\Knowledge.json.8.9.tmp")                         ; Wine may not support exclusive opening; then it is just deleted
            eq("left behind: still held, not counted, deleted the next time", count "|" App._CleanUpTempFiles([dir]), "0|1")
        DirDelete(dir, true)

        paths := []
        Loop 20000
            paths.Push("C:\Users\someone\Documents\Folder" A_Index "\Report " A_Index ".docx")
        text := JSON.Stringify(Map("Paths", paths))
        start := A_TickCount
        parsed := JSON.Parse(text)
        elapsed := A_TickCount - start
        eq("big file", parsed["Paths"].Length "|" parsed["Paths"][20000], "20000|" paths[20000])
        ok("big file is fast (" elapsed " ms)", elapsed < 3000)             ; used to take minutes
    }

    ; Unit / currency conversion (calculator)
    static UnitConversion() {
        eq := (n, a, e) => TestRunner.Equal("Units." n, a, e)
        ok := (n, c) => TestRunner.True("Units." n, c)
        r := Units.Parse("10 km in mi")
        eq("parse", r.Value "|" r.From "|" r.To, "10|km|mi")
        r := Units.Parse("5ft to cm")
        eq("parse no space", r.From "|" r.To, "ft|cm")
        r := Units.Parse("1,500 kg->t")
        eq("parse arrow + thousands", r.Value "|" r.From "|" r.To, "1500|kg|t")
        r := Units.Parse("3亩转平方米")
        eq("parse chinese", r.From "|" r.To, "亩|平方米")
        eq("not a conversion", Units.Parse("notepad"), "")
        eq("not a conversion 2", Units.Parse("12*3"), "")
        fmt := (v) => CalculatorProvider.Format(v, 2)                    ; the conversions, checked to 2 decimals
        eq("km mi", fmt(Units.Convert(10, "km", "mi")), "6.21")
        eq("f c", fmt(Units.Convert(212, "f", "c")), "100")
        eq("c f", fmt(Units.Convert(-40, "°c", "f")), "-40")
        eq("c k", fmt(Units.Convert(0, "C", "K")), "273.15")
        eq("mpa psi", fmt(Units.Convert(1, "MPa", "psi")), "145.04")
        eq("n/mm2 mpa", fmt(Units.Convert(30, "n/mm2", "mpa")), "30")
        eq("kn kip", fmt(Units.Convert(100, "kN", "kip")), "22.48")
        eq("mu m2", fmt(Units.Convert(1, "亩", "m²")), "666.67")
        eq("gb mb", fmt(Units.Convert(1, "GB", "MB")), "1,024")
        eq("mph km/h", fmt(Units.Convert(60, "mph", "km/h")), "96.56")
        eq("lb kg", fmt(Units.Convert(1, "lb", "kg")), "0.45")
        eq("different kinds", Units.Convert(1, "km", "kg"), "")
        eq("unknown unit", Units.Convert(1, "km", "xyz"), "")
        eq("label", Units.Label("m2"), "m²")

        ; results in the calculator
        results := CalculatorProvider.Search(SearchQuery("10 km in mi"))
        eq("calc result", results.Length ? results[1].Title "|" results[1].Arg : "", "6.2137119224 mi|6.2137119224")
        ok("calc subtitle", results.Length && InStr(results[1].Subtitle, "10 km = 6.2137119224 mi"))
        saved := Units.Rates
        Units.Rates := Map()
        results := CalculatorProvider.Search(SearchQuery("100 usd to sgd"))
        ok("currency off hint", results.Length = 1 && results[1].Valid && IsObject(results[1].OnRun) && InStr(results[1].Subtitle, "Preferences"))
        CurrencyRates.Apply(JSON.Parse('{"amount": 1.0, "base": "EUR", "date": "2026-09-26", "rates": {"USD": 1.10, "SGD": 1.43, "CNY": 7.8}}'))
        eq("rates date", CurrencyRates.Date, "2026-09-26")
        eq("usd sgd", fmt(Units.Convert(100, "usd", "sgd")), "130")
        eq("eur base", fmt(Units.Convert(10, "EUR", "CNY")), "78")
        eq("chinese currency name", fmt(Units.Convert(110, "美元", "人民币")), "780")
        results := CalculatorProvider.Search(SearchQuery("100 usd to sgd"))
        ok("currency result", results.Length && results[1].Title = "130 SGD" && InStr(results[1].Subtitle, "2026-09-26"))
        ; Frankfurter v2 (#649): rows with their own dates, the newest is shown; TWD and the traditional Chinese names
        CurrencyRates.Apply(JSON.Parse('[{"date": "2026-11-23", "base": "EUR", "quote": "BTC", "rate": 0.000012}, {"date": "2026-11-24", "base": "EUR", "quote": "USD", "rate": 1.1}, {"date": "2026-11-24", "base": "EUR", "quote": "TWD", "rate": 36}]'))
        eq("v2 rates date: the newest", CurrencyRates.Date, "2026-11-24")
        eq("v2 twd usd", fmt(Units.Convert(360, "twd", "usd")), "11")
        eq("traditional chinese names", fmt(Units.Convert(1.1, "美金", "新台幣")), "36")
        eq("v2 eur base", fmt(Units.Convert(1, "eur", "twd")), "36")
        options := AppSettings.Feature("Calculator"), savedCurrency := options["Currency"]
        try {
            options["Currency"] := 1
            results := CalculatorProvider.Search(SearchQuery("100 usd to sgd"))
            ok("no rate hint names the currency", results.Length = 1 && !results[1].Valid && InStr(results[1].Subtitle, "SGD") && !InStr(results[1].Subtitle, "USD"))
            eq("not a currency: no hint", CalculatorProvider.Search(SearchQuery("100 usd to km")).Length, 0)
            Units.Rates := Map()
            results := CalculatorProvider.Search(SearchQuery("100 usd to sgd"))
            ok("rates not yet hint", results.Length = 1 && !results[1].Valid && results[1].Subtitle = I18n.T("Calc.RatesNotYet"))
        } finally
            options["Currency"] := savedCurrency
        Units.Rates := saved
        ok("stale: never", CurrencyRates.IsStale("", "20260929120000"))
        ok("stale: 13 h", CurrencyRates.IsStale("20260928230000", "20260929120000"))
        ok("fresh: 2 h", !CurrencyRates.IsStale("20260929100000", "20260929120000"))
    }

    ; Snippet editor: every field has a gray description; warns when a keyword is too long / has spaces
    ; Table text: copied from Excel (Tab-separated, quoted when a cell has line breaks), CSV, European Excel's ; separator
    static DelimitedText() {
        eq := (n, a, e) => TestRunner.Equal("DelimitedText." n, a, e)
        joined(rows) {
            text := ""
            for row in rows {
                for index, cell in row
                    text .= (index > 1 ? "|" : "") cell
                text .= "/"
            }
            return text
        }
        eq("excel paste", joined(DelimitedText.Parse("Name`tKey`tText`r`nMail`tem`t" '"a@b.com' "`r`n" 'Thanks"' "`r`n")), "Name|Key|Text/Mail|em|a@b.com`nThanks/")
        eq("csv quotes", joined(DelimitedText.Parse('a,"b,c","say ""hi"""' "`n" "d,,e")), 'a|b,c|say "hi"/d||e/')
        eq("semicolon", joined(DelimitedText.Parse("a;b,c;d`n1;2;3")), "a|b,c|d/1|2|3/")
        eq("blank lines skipped", joined(DelimitedText.Parse("`n`na`tb`n`t`n")), "a|b/")
        eq("quote inside a field", joined(DelimitedText.Parse('5" pipe,ok')), '5" pipe|ok/')
        eq("delimiter in quotes ignored", DelimitedText.Delimiter('"a`tb",c,d'), ",")
        eq("tab wins", DelimitedText.Delimiter("a`tb,c`td"), "`t")
        rows := [["Name", "Text"], ["Mail", "line1`r`nline2"], ["Quote", 'say "hi", ok'], [" pad", "1"]]
        csv := DelimitedText.ToCsv(rows)
        eq("to csv", csv, "Name,Text`r`nMail," '"line1' "`r`n" 'line2"' "`r`nQuote," '"say ""hi"", ok"' "`r`n" '" pad",1' "`r`n")
        eq("round trip", joined(DelimitedText.Parse(csv)), "Name|Text/Mail|line1`nline2/Quote|say " '"hi", ok/ pad|1/')
        csvFile := A_Temp "\ALTRunDelimited.csv"
        for encoding in ["UTF-8", "UTF-8-RAW"] {                            ; with BOM / without BOM
            try FileDelete(csvFile)
            FileAppend("名称,正文`r`n邮箱,谢谢", csvFile, encoding)
            eq("read " encoding, DelimitedText.ReadFile(csvFile), "名称,正文`r`n邮箱,谢谢")
        }
        try FileDelete(csvFile)
        FileAppend("名称,正文", csvFile, "CP936")                              ; GBK (the CSV Chinese Excel saves by default): read with the system code page (CI isn't a Chinese system, so it only checks both ways read the same)
        eq("read system code page", DelimitedText.ReadFile(csvFile), FileRead(csvFile, "CP0"))
        try FileDelete(csvFile)
    }

    static Misc() {
        ; The log and .txt output open with the default program, or Notepad when that fails (no association)
        calls := []
        Path.OpenText("C:\Temp\a.log", (cmd) => calls.Push(cmd))
        TestRunner.Equal("Misc.open text: default program", calls.Length ? calls[1] : "", '"C:\Temp\a.log"')
        calls := []
        failFirst(cmd) {
            calls.Push(cmd)
            if (calls.Length = 1)
                throw Error("no association")
        }
        Path.OpenText("C:\Temp\a.log", failFirst)
        TestRunner.Equal("Misc.open text: falls back to Notepad", calls.Length = 2 ? calls[2] : "", 'notepad.exe "C:\Temp\a.log"')
        TestRunner.True("Input.layout of this thread", Win.KeyboardLayout() != 0)
        TestRunner.True("Input.per-window setting is a flag", Win.PerWindowInputMethod() = true || Win.PerWindowInputMethod() = false)
        saved := AppSettings.Keyboard["SwitchToEnglishInput"]
        AppSettings.Keyboard["SwitchToEnglishInput"] := 0
        SearchInputLanguage._layoutBefore := 0x08040804
        SearchInputLanguage.Restore()                                        ; the option is off: do nothing, only clear the record
        TestRunner.Equal("Input.restore clears the saved layout", SearchInputLanguage._layoutBefore, 0)
        SearchInputLanguage._imeBefore := {Open: 1, Conv: 0x401}
        SearchInputLanguage.Restore()                                        ; English mode too: not restored when off, only the record cleared
        TestRunner.Equal("Input.restore clears the saved IME mode", SearchInputLanguage._imeBefore, "")
        AppSettings.Keyboard["SwitchToEnglishInput"] := 1
        SearchInputLanguage._imeBefore := {Open: 1, Conv: 0x401}
        SearchInputLanguage.Restore()                                        ; the English keyboard was chosen: the Chinese / English mode is left alone
        TestRunner.Equal("Input.keyboard choice leaves the IME mode alone", SearchInputLanguage._imeBefore, "")
        ; Not switched back (logged with the reason), so no switch back is recorded: already in that layout / switching back off
        restoredAt := SearchInputLanguage._restoredAt, savedRestore := AppSettings.Keyboard["RestoreInput"]
        try {
            SearchInputLanguage._layoutBefore := Win.KeyboardLayout()
            SearchInputLanguage.Restore()
            TestRunner.Equal("Input.already in that layout: nothing done", SearchInputLanguage._restoredAt "|" SearchInputLanguage._layoutBefore, restoredAt "|0")
            AppSettings.Keyboard["RestoreInput"] := 0
            SearchInputLanguage._layoutBefore := 0x08040804
            SearchInputLanguage.Restore()
            TestRunner.Equal("Input.switching back off: nothing done", SearchInputLanguage._restoredAt "|" SearchInputLanguage._layoutBefore, restoredAt "|0")
        } finally
            AppSettings.Keyboard["RestoreInput"] := savedRestore
        ; Hidden by a click elsewhere: for a moment there is no window in front, so the layout waits for one (Windows CI 12-03: it was
        ; dropped, "no window in front, nothing done", and every program stayed in English)
        savedForeground := SearchInputLanguage.Foreground, savedAsk := SearchInputLanguage.Ask, asked := [], frontHwnd := 0
        try {
            SearchInputLanguage.Foreground := () => frontHwnd
            SearchInputLanguage.Ask := (hwnd, layout) => asked.Push(hwnd "|" SearchInputLanguage._Hkl(layout))
            SearchInputLanguage._pending := 0x08040804, SearchInputLanguage._pendingSince := A_TickCount
            TestRunner.Equal("Input.no window in front: waits", SearchInputLanguage.AskFront() "|" asked.Length "|" SearchInputLanguage._Hkl(SearchInputLanguage._pending), "waiting|0|0x08040804")
            frontHwnd := 0x1234
            TestRunner.Equal("Input.then a window in front: asked", SearchInputLanguage.AskFront() "|" (asked.Length ? asked[1] : ""), "asked|4660|0x08040804")
            TestRunner.Equal("Input.asked once", SearchInputLanguage.AskFront() "|" asked.Length, "nothing waiting|1")
            frontHwnd := 0
            SearchInputLanguage._pending := 0x08040804, SearchInputLanguage._pendingSince := A_TickCount - SearchInputLanguage.AskForMs
            TestRunner.Equal("Input.no window for a second: gives up", SearchInputLanguage.AskFront() "|" SearchInputLanguage._pending "|" asked.Length, "gave up|0|1")
            if IsObject(SearchWindow.Gui) {
                frontHwnd := SearchWindow.Gui.Hwnd
                SearchInputLanguage._pending := 0x08040804, SearchInputLanguage._pendingSince := A_TickCount
                TestRunner.Equal("Input.search window in front again: not asked", SearchInputLanguage.AskFront() "|" asked.Length, "shown again|1")
            }
            SearchInputLanguage._pending := 0x08040804
            ; Switched back that way, Microsoft Pinyin comes in English mode: the window in front is then set to Pinyin's default mode
            frontHwnd := 0x1234
            SearchInputLanguage._pending := 0x08040804, SearchInputLanguage._pendingSince := A_TickCount
            SearchInputLanguage.AskFront()
            w := SearchInputLanguage._modeWatch
            TestRunner.Equal("Input.asked: the mode is watched", IsObject(w) ? SearchInputLanguage._Hkl(w.Layout) "|" w.SeenAt : "none", "0x08040804|0")
            SearchInputLanguage._StopModeWatch()
            SearchInputLanguage._pending := 0x04110411, SearchInputLanguage._pendingSince := A_TickCount
            SearchInputLanguage.AskFront()
            TestRunner.Equal("Input.not Simplified Chinese: mode left alone", SearchInputLanguage._modeWatch, "")
            ; Every way of hiding ends the same: Restore watches the mode whichever way it switched back (here the search window isn't in front, so it asks)
            savedLayoutBefore := SearchInputLanguage._layoutBefore, savedRestore := AppSettings.Keyboard["RestoreInput"]
            try {
                AppSettings.Keyboard["RestoreInput"] := 1
                SearchInputLanguage._layoutBefore := Win.KeyboardLayout() = 0x08040804 ? 0x00000804 : 0x08040804
                SearchInputLanguage.Restore()
                if !Win.PerWindowInputMethod()
                    TestRunner.True("Input.switched back on hiding: the mode is watched", IsObject(SearchInputLanguage._modeWatch))
            } finally {
                AppSettings.Keyboard["RestoreInput"] := savedRestore, SearchInputLanguage._layoutBefore := savedLayoutBefore
                SearchInputLanguage._StopModeWatch(), SearchInputLanguage._pending := 0
                if (SearchInputLanguage._askTimer != "")
                    SetTimer(SearchInputLanguage._askTimer, 0)
            }
            chinese := {Open: 1, Conv: 0x401}, english := {Open: 0, Conv: 0x400}, closed := {Open: 0, Conv: 0}
            TestRunner.Equal("Input.default Chinese: already", SearchInputLanguage.DefaultModeTarget(0, chinese), "")
            t := SearchInputLanguage.DefaultModeTarget(0, closed)
            TestRunner.Equal("Input.default Chinese: from English", IsObject(t) ? t.Open "|" t.Conv : "", "1|1")
            t := SearchInputLanguage.DefaultModeTarget(0, english)
            TestRunner.Equal("Input.default Chinese: keeps the other bits", IsObject(t) ? t.Open "|" Format("0x{:X}", t.Conv) : "", "1|0x401")
            t := SearchInputLanguage.DefaultModeTarget(1, chinese)
            TestRunner.Equal("Input.default English: from Chinese", IsObject(t) ? t.Open "|" Format("0x{:X}", t.Conv) : "", "0|0x400")
            TestRunner.Equal("Input.default English: already", SearchInputLanguage.DefaultModeTarget(1, closed) "|" SearchInputLanguage.DefaultModeTarget(1, {Open: 1, Conv: 0}), "|")
            settle := SearchInputLanguage.ModeSettleMs, limit := SearchInputLanguage.AskForMs
            TestRunner.Equal("Input.mode: waits for the layout", SearchInputLanguage.ModeStep(false, 0, 1000, 1000 + limit - 1), "wait")
            TestRunner.Equal("Input.mode: gives up without the layout", SearchInputLanguage.ModeStep(false, 0, 1000, 1000 + limit), "give up")
            TestRunner.Equal("Input.mode: waits a moment after it came", SearchInputLanguage.ModeStep(true, 5000, 1000, 5000 + settle - 1), "wait")
            TestRunner.Equal("Input.mode: then sets it", SearchInputLanguage.ModeStep(true, 5000, 1000, 5000 + settle), "set")
            SearchInputLanguage._pending := 0x08040804
            TestRunner.Equal("Input.shown again: takes the waiting layout", SearchInputLanguage._Hkl(SearchInputLanguage.TakePending()) "|" SearchInputLanguage._pending "|" SearchInputLanguage.TakePending(), "0x08040804|0|0")
        } finally {
            SearchInputLanguage.Foreground := savedForeground, SearchInputLanguage.Ask := savedAsk, SearchInputLanguage._pending := 0
            SearchInputLanguage._StopModeWatch()
            if (SearchInputLanguage._askTimer != "")
                SetTimer(SearchInputLanguage._askTimer, 0)
        }
        TestRunner.Equal("Input.layout in the log", SearchInputLanguage._Hkl(0x08040804) "|" SearchInputLanguage._Hkl(-0xFF7FBF7) "|" SearchInputLanguage._Describe(0), "0x08040804|0xF0080409|no window")
        savedPlaceholder := AppSettings.Window["Placeholder"]
        AppSettings.Window["Placeholder"] := ""
        TestRunner.Equal("Placeholder.default", SearchWindow.Placeholder(), "ALTRun Search")
        AppSettings.Window["Placeholder"] := " "
        TestRunner.Equal("Placeholder.only spaces: nothing", SearchWindow.Placeholder(), "")
        AppSettings.Window["Placeholder"] := " Type to search "
        TestRunner.Equal("Placeholder.custom (trimmed)", SearchWindow.Placeholder(), "Type to search")
        AppSettings.Window["Placeholder"] := savedPlaceholder
        ; The input box is centered on the capital-letter height (#158): at 150% the baseline measured 42 and the capital height 33, so it moves down 7 pixels
        TestRunner.Equal("InputTop.cap centered", SearchWindow.InputTop(64, 64, 21, 42, 33), 7)
        TestRunner.Equal("InputTop.at most half the padding", SearchWindow.InputTop(64, 64, 8, 42, 33), 4)
        TestRunner.Equal("InputTop.no metrics: centered", SearchWindow.InputTop(60, 40, 14, 0, 0), 10)
        TestRunner.Equal("InputTop.never above centered", SearchWindow.InputTop(60, 40, 14, 42, 10), 10)
        g := Gui()
        g.SetFont("s20", "Segoe UI")
        metrics := Win.CapMetrics(g.AddEdit("w200 r1").Hwnd)
        ; The real row height of the result list (the last row isn't cut off): rows set by a 48-pixel image list, as in SearchWindow
        list := g.AddListView("w300 h0 -Hdr +0x2000", ["Result"])
        images := DllCall("comctl32\ImageList_Create", "Int", 1, "Int", 48, "UInt", 0x21, "Int", 1, "Int", 1, "Ptr")
        list.SetImageList(images, 1)
        rowH := Win.ListRowHeight(list, 0)
        TestRunner.True("ListRowHeight.measured (" rowH ")", rowH >= 48 && rowH <= 50)
        TestRunner.Equal("ListRowHeight.temporary row removed", list.GetCount(), 0)
        list.Add(), list.Add()
        TestRunner.Equal("ListRowHeight.existing rows kept", (Win.ListRowHeight(list, 0) = rowH) " " list.GetCount(), "1 2")
        ; Text pasted with `n alone (a browser's clipboard text) shows its line breaks: lone `n / `r become `r`n, the caret moves along
        lineBox := g.AddEdit("w300 r6 +Multi +WantTab")
        codes(text) => StrReplace(StrReplace(text, "`r", "\r"), "`n", "\n")
        setRaw(text, selStart, selEnd) => (DllCall("SetWindowText", "Ptr", lineBox.Hwnd, "Str", text), SendMessage(0xB1, selStart, selEnd, lineBox.Hwnd))
        selection() {
            start := Buffer(4, 0), end := Buffer(4, 0)
            SendMessage(0xB0, start.Ptr, end.Ptr, lineBox.Hwnd)
            return NumGet(start, "UInt") "-" NumGet(end, "UInt")
        }
        setRaw("A`n`nB", 4, 4)
        TestRunner.Equal("LineBreaks.lone LF: CRLF, caret at the end", Win.NormalizeLineBreaks(lineBox.Hwnd) " " codes(ControlGetText(lineBox)) " " selection() " " codes(lineBox.Value), "1 A\r\n\r\nB 6-6 A\n\nB")
        setRaw("AB`nCD`rE", 3, 6)
        TestRunner.Equal("LineBreaks.LF and CR: the selection moves with the text", Win.NormalizeLineBreaks(lineBox.Hwnd) " " codes(ControlGetText(lineBox)) " " selection(), "1 AB\r\nCD\r\nE 4-8")
        setRaw("A`r`nB`nC", 2, 2)                                           ; the caret between `r and `n of a pair: after the pair
        TestRunner.Equal("LineBreaks.caret inside a pair", Win.NormalizeLineBreaks(lineBox.Hwnd) " " codes(ControlGetText(lineBox)) " " selection(), "1 A\r\nB\r\nC 3-3")
        setRaw("A`r`n`r`nB", 1, 1)
        TestRunner.Equal("LineBreaks.CRLF only: untouched", Win.NormalizeLineBreaks(lineBox.Hwnd) " " codes(ControlGetText(lineBox)) " " selection(), "0 A\r\n\r\nB 1-1")
        Win.FixLineBreaks(lineBox)
        savedClip := ClipboardAll()
        try {
            lineBox.Value := "", lineBox.Focus()
            A_Clipboard := "One`n`nTwo"
            SendMessage(0x302, 0, 0, lineBox.Hwnd)                             ; WM_PASTE: the Change event fixes it
            Sleep(50)
            TestRunner.Equal("LineBreaks.pasted: shown as three lines, saved as typed", codes(ControlGetText(lineBox)) " " SendMessage(0xBA, 0, 0, lineBox.Hwnd) " " codes(lineBox.Value), "One\r\n\r\nTwo 3 One\n\nTwo")
        } finally
            A_Clipboard := savedClip
        g.Destroy()
        TestRunner.True("InputTop.font metrics (ascent " metrics.Ascent ", cap " metrics.Cap ")", metrics.Ascent > metrics.Cap && metrics.Cap > 10)
        TestRunner.Equal("Input.english choices", AppSettings.Defaults()["Keyboard"]["SwitchToEnglishInput"] " " I18n.T("Prefs.EnglishInput.Mode"), "0 English mode of the current input method")
        AppSettings.Keyboard["SwitchToEnglishInput"] := saved
        ; Reset to defaults: options become the defaults, what the user added (commands, snippets, hotkeys, web searches, pinned items, hidden system commands) stays
        current := AppSettings.Defaults()
        current["General"]["Hotkey"] := "^Space", current["Appearance"]["Theme"] := "Dark"
        current["CustomCommands"] := [Map("Title", "Mine")], current["Snippets"] := [Map("Keyword", "sig")]
        current["Features"]["WebSearch"]["Engines"] := [Map("Id", "mine")], current["Features"]["Recent"]["Pinned"] := ["x"]
        current["Features"]["System"]["Hidden"] := ["Lock"], current["Features"]["WebSearch"]["Fallbacks"] := []
        reset := AppSettings.ResetData(current)
        TestRunner.Equal("RestoreDefaults.options reset", reset["General"]["Hotkey"] " " reset["Appearance"]["Theme"] " " reset["Features"]["WebSearch"]["Fallbacks"].Length
            , AppSettings.Defaults()["General"]["Hotkey"] " " AppSettings.Defaults()["Appearance"]["Theme"] " " AppSettings.Defaults()["Features"]["WebSearch"]["Fallbacks"].Length)
        TestRunner.Equal("RestoreDefaults.content kept", reset["CustomCommands"][1]["Title"] " " reset["Snippets"][1]["Keyword"] " " reset["Features"]["WebSearch"]["Engines"][1]["Id"]
            " " reset["Features"]["Recent"]["Pinned"][1] " " reset["Features"]["System"]["Hidden"][1], "Mine sig mine x Lock")
        TestRunner.Equal("RestoreDefaults.no data location", AppSettings.ResetData(Map()).Has("DataLocation") ? 1 : 0, 0)
        TestRunner.Equal("RestoreDefaults.data location kept", AppSettings.ResetData(Map("DataLocation", "D:\Sync"))["DataLocation"], "D:\Sync")
        ; System info: has the version, no data folder path
        info := App.SystemInfo()
        TestRunner.True("SystemInfo.version", InStr(info, App.Name " " App.Version " (") = 1)
        TestRunner.True("SystemInfo.no paths", !InStr(info, AppSettings.DataDir) && !InStr(info, A_ScriptDir))
        TestRunner.Equal("SystemInfo.lines", StrSplit(Trim(info, "`n"), "`n").Length, 9)
        ; Running as administrator (#158): a new elevated instance replaces a running non-elevated one; otherwise the arguments are handed over as usual
        TestRunner.Equal("Admin.takes over", (App.TakesOver(true, false) ? 1 : 0) (App.TakesOver(true, true) ? 1 : 0) (App.TakesOver(false, false) ? 1 : 0) (App.TakesOver(false, true) ? 1 : 0), "1000")
        TestRunner.Equal("Admin.this process", Win.IsElevated(ProcessExist()) ? 1 : 0, A_IsAdmin ? 1 : 0)
        TestRunner.Equal("Admin.no such process", Win.IsElevated(0) ? 1 : 0, 0)
        TestRunner.Equal("Admin.suffix", App.AdminSuffix(), A_IsAdmin ? " (Administrator)" : "")
        TestRunner.True("App.Website", RegExMatch(App.Website, "^https://\S+/$") > 0)
        TestRunner.True("UpdateChecker.newer", UpdateChecker.Compare("2026.10.01", "2026.09.23") > 0)
        TestRunner.True("UpdateChecker.same", UpdateChecker.Compare("2026.09.23", "2026.09.23") = 0)
        TestRunner.Equal("UpdateChecker.scoop", UpdateChecker.InstalledBy("C:\Users\me\scoop\apps\altrun\current"), "scoop")
        TestRunner.Equal("UpdateChecker.scoop version dir", UpdateChecker.InstalledBy("D:\Scoop\apps\ALTRun\2026.09.25"), "scoop")
        TestRunner.Equal("UpdateChecker.winget", UpdateChecker.InstalledBy("C:\Users\me\AppData\Local\Microsoft\WinGet\Packages\zhugecaomao.ALTRun_Microsoft.Winget.Source_8wekyb3d8bbwe"), "winget")
        TestRunner.Equal("UpdateChecker.by hand", UpdateChecker.InstalledBy("C:\Tools\ALTRun"), "")
        TestRunner.Equal("UpdateChecker.other altrun folder", UpdateChecker.InstalledBy("C:\apps\altrun\sub\deeper"), "")
        ; Installed with Scoop: Scoop's Start menu shortcut is used instead of ALTRun's own (#575)
        menus := A_Temp "\ALTRunTest-ScoopMenus", scoopDir := "C:\Users\me\scoop\apps\altrun\current"
        try DirDelete(menus, true)
        try {
            DirCreate(menus "\user\Scoop Apps"), DirCreate(menus "\common\Scoop Apps")
            starts := [menus "\user", menus "\common"]
            TestRunner.Equal("ScoopShortcut.none yet", App.ScoopShortcut(scoopDir, starts), "")
            FileAppend("", menus "\common\Scoop Apps\ALTRun.lnk")
            TestRunner.Equal("ScoopShortcut.global install", App.ScoopShortcut(scoopDir, starts), menus "\common\Scoop Apps\ALTRun.lnk")
            FileAppend("", menus "\user\Scoop Apps\ALTRun.lnk")
            TestRunner.Equal("ScoopShortcut.user install", App.ScoopShortcut(scoopDir, starts), menus "\user\Scoop Apps\ALTRun.lnk")
            TestRunner.Equal("ScoopShortcut.not Scoop", App.ScoopShortcut("C:\Tools\ALTRun", starts), "")
            TestRunner.Equal("ScoopShortcut.winget", App.ScoopShortcut("C:\Users\me\AppData\Local\Microsoft\WinGet\Packages\zhugecaomao.ALTRun_x", starts), "")
        } finally
            try DirDelete(menus, true)
        TestRunner.Equal("I18n.args", I18n.T("Web.SearchFor", "Google", "x"), "Search Google for 'x'")
        TestRunner.Equal("I18n.missing", I18n.T("No.Such.Key"), "No.Such.Key")
        TestRunner.True("System commands", SystemProvider.Commands().Length > 40)
        TestRunner.True("System search", SystemProvider.Search(SearchQuery("lock")).Length >= 1)
        TestRunner.Equal("Color", Win.ColorToBgr("#112233"), 0x332211)
    }
    ; The Windows context menu (Lib\ShellContextMenu.ahk) and the actions panel item for it: files / folders, several only in one folder
    ; The right-click menu's access keys, Explorer's letters (#690)
    static MenuAccessKeys() {
        eq := (n, a, e) => TestRunner.Equal("MenuAccessKeys." n, a, e)
        eq("in the title (any case) / added", ResultActions.WithAccessKey("Properties", "R") "|" ResultActions.WithAccessKey("Open", "O") "|"
            . ResultActions.WithAccessKey("Cut File", "T") "|" ResultActions.WithAccessKey("Move to Recycle Bin", "D") "|"
            . ResultActions.WithAccessKey("属性", "R"), "P&roperties|&Open|Cu&t File|Move to Recycle Bin (&D)|属性(&R)")
        action := (key, hint := "") => ResultItem(I18n.T(key), hint)
        labels := ResultActions.MenuLabels([action("Action.Open", "Enter"), ResultItem("Tom & Jerry", ""), action("Action.CopyFile"), action("Action.CutFile")
            , action("Action.Properties"), action("Action.Recycle"), action("Action.Delete", "Ctrl+Del"), action("Action.Open")])
        expected := [ResultActions.WithAccessKey(I18n.T("Action.Open"), "O") "`tEnter", "Tom && Jerry", ResultActions.WithAccessKey(I18n.T("Action.CopyFile"), "C")
            , ResultActions.WithAccessKey(I18n.T("Action.CutFile"), "T"), ResultActions.WithAccessKey(I18n.T("Action.Properties"), "R")
            , ResultActions.WithAccessKey(I18n.T("Action.Recycle"), "D"), I18n.T("Action.Delete") "`tCtrl+Del", I18n.T("Action.Open")]
        for label in expected
            eq("label " A_Index " (a letter once, the first item that has it)", labels.Length >= A_Index ? labels[A_Index] : "", label)
        eq("Delete without Recycle: D", ResultActions.MenuLabels([action("Action.Delete", "Ctrl+Del")])[1], ResultActions.WithAccessKey(I18n.T("Action.Delete"), "D") "`tCtrl+Del")
        ; the real menu of a file: Open, Properties and Move to Recycle Bin get their letters
        tempFile := A_Temp "\ALTRun access keys.txt"
        FileAppend("", tempFile)
        try {
            joined := ""
            for label in ResultActions.MenuLabels(ResultActions.ListFor(ResultItem("a", "", {Kind: "file", Arg: tempFile})))
                joined .= label "|"
            for key, letter in Map("Action.Open", "O", "Action.Properties", "R", "Action.Recycle", "D")
                eq("file menu: " key, InStr(joined, ResultActions.WithAccessKey(I18n.T(key), letter)) > 0, true)
        } finally
            FileDelete(tempFile)
    }

    ; Data that can't be saved: tried again soon, one notification after a minute of it, then less often; saved once, it starts over
    static SaveRetries() {
        eq := (n, a, e) => TestRunner.Equal("SaveRetries." n, a, e)
        tell := SaveRetry.Tell, told := [], after := (saved, now) => SaveRetry.After("Save.Learned", saved, now)
        SaveRetry.Tell := (text) => told.Push(text)
        try {
            eq("saved", after(true, 1000) "|" told.Length, "0|0")
            eq("first failure", after(false, 1000) "|" told.Length, SaveRetry.SoonMs "|0")
            eq("three failures in some seconds: a file kept open", after(false, 3000) after(false, 9000) "|" told.Length, SaveRetry.SoonMs SaveRetry.SoonMs "|0")
            eq("another one has its own time", SaveRetry.After("Prefs.Feature.Clipboard", false, 61000) "|" told.Length, SaveRetry.SoonMs "|0")
            eq("after a minute", after(false, 61000) "|" told.Length, SaveRetry.LaterMs "|1")
            eq("the text", told[1], I18n.T("Save.Failing", I18n.T("Save.Learned")))
            eq("told once", after(false, 400000) "|" told.Length, SaveRetry.LaterMs "|1")
            eq("saved again", after(true, 500000), 0)
            eq("the next time from the start", after(false, 600000) after(false, 661000) "|" told.Length, SaveRetry.SoonMs SaveRetry.LaterMs "|2")
        } finally {
            SaveRetry.Tell := tell, SaveRetry._failing.Clear()
        }
        ; a history that can't be written says so to its timer
        savedFile := Knowledge.File, blocker := A_Temp "\ALTRun-save-retry-test"
        try DirDelete(blocker, true)
        try FileDelete(blocker)
        FileAppend("not a folder", blocker)
        try {
            Knowledge.File := blocker "\Knowledge.json"
            eq("knowledge: not saved", Knowledge.Save(), false)
            FileDelete(blocker)
            eq("knowledge: saved", Knowledge.Save(), true)
        } finally {
            Knowledge.File := savedFile
            try FileDelete(blocker)
            try DirDelete(blocker, true)
        }
    }

    static ShellMenu() {
        eq := (n, a, e) => TestRunner.Equal("ShellMenu." n, a, e)
        root := A_Temp "\ALTRun-shell-menu-test"
        try DirDelete(root, true)
        DirCreate(root "\sub")
        FileAppend("a", root "\a.txt"), FileAppend("b", root "\b.txt"), FileAppend("c", root "\sub\c.txt")
        try {
            eq("for the log: no names", SearchWindow.PathsForLog([root "\a.txt"]) " / " SearchWindow.PathsForLog([root "\sub", root "\a.txt"]) " / " SearchWindow.PathsForLog([root "\gone.txt"])
                , "1 item, a .txt file / 2 items, the first a folder / 1 item, not there")
            eq("one file", ShellContextMenu.CanShow([root "\a.txt"]), true)
            eq("same folder", ShellContextMenu.CanShow([root "\a.txt", root "\b.txt", root "\sub"]), true)
            eq("other folder", ShellContextMenu.CanShow([root "\a.txt", root "\sub\c.txt"]), false)
            eq("missing", ShellContextMenu.CanShow([root "\a.txt", root "\gone.txt"]), false)
            eq("drive root alone", ShellContextMenu.CanShow([SubStr(A_WinDir, 1, 3)]), true)
            eq("drive root with others", ShellContextMenu.CanShow([SubStr(A_WinDir, 1, 3), root "\a.txt"]), false)
            eq("none", ShellContextMenu.CanShow([]), false)
            eq("Store app", ShellContextMenu.CanShow(["shell:AppsFolder\Microsoft.WindowsNotepad_8wekyb3d8bbwe!App"]), true)
            started := A_TickCount
            eq("offline server: offered, checked when opened", ShellContextMenu.CanShow(["\\192.0.2.1\share\a.txt", "\\192.0.2.1\share\b.txt"]), true)
            eq("without waiting", A_TickCount - started < 200, true)
            eq("not a path", ShellContextMenu.CanShow(["https://example.com"]), false)
            shellMenu := ShellContextMenu([root "\a.txt", root "\b.txt"])
            TestRunner.True("ShellMenu.filled", DllCall("GetMenuItemCount", "Ptr", shellMenu.Fill(), "Int") > 0)
            TestRunner.True("ShellMenu.submenu handler", shellMenu.HandlerLevel >= 2)
            TestRunner.True("ShellMenu.menu text", ShellContextMenu.MenuText(shellMenu.Menu) != "")
            shellMenu := ""
            if !DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr") {   ; Wine's GetCommandString doesn't return
                has(verbs, name) {
                    for verb in verbs
                        if (verb = name)
                            return true
                    return false
                }
                program := ShellContextMenu([A_WinDir "\System32\notepad.exe"]).Verbs()
                eq("verbs: a program can run as administrator", has(program, "runas") && has(program, "open"), true)
                eq("verbs: a text file can't", has(ShellContextMenu([root "\a.txt"]).Verbs(), "runas"), false)
                ; "Copy as path" (an extended item) needs an owner window: without one it failed and copied nothing
                savedClip := ClipboardAll(), A_Clipboard := "before"
                copyMenu := ShellContextMenu([root "\sub"])
                result := copyMenu.InvokeVerb("copyaspath")
                Sleep(300)
                eq("copy as path", Format("0x{:X}", result & 0xFFFFFFFF) " " A_Clipboard, '0x0 "' TestRunner.LongPath(root "\sub") '"')   ; Windows copies the long form of a short (8.3) temp path
                copyMenu := "", A_Clipboard := savedClip
            }
            thrown := false
            try ShellContextMenu([root "\gone.txt"])
            catch
                thrown := true
            eq("missing throws", thrown, true)

            titles(list) {
                text := "", flags := ""
                for action in list
                    text .= action.Title "|", flags .= action.KeepWindow ? action.Title "|" : ""
                return {Text: text, KeepWindow: flags}
            }
            label := I18n.T("Action.ShellMenu") "|"
            feature := AppSettings.Feature("ContextMenu"), wasEnabled := feature["Enabled"]
            feature["Enabled"] := 0
            eq("off by default: not offered", InStr(titles(ResultActions.ListFor(ResultItem("a", "", {Kind: "file", Arg: root "\a.txt"}))).Text, label), 0)
            feature["Enabled"] := 1
            single := titles(ResultActions.ListFor(ResultItem("a", "", {Kind: "file", Arg: root "\a.txt"})))
            eq("file: offered, keeps the window", InStr(single.Text, label) > 0 && single.KeepWindow = label, true)
            eq("folder: offered", InStr(titles(ResultActions.ListFor(ResultItem("sub", "", {Kind: "folder", Arg: root "\sub"}))).Text, label) > 0, true)
            eq("missing file: not offered", InStr(titles(ResultActions.ListFor(ResultItem("x", "", {Kind: "file", Arg: root "\gone.txt"}))).Text, label), 0)
            eq("store app: offered", InStr(titles(ResultActions.ListFor(ResultItem("Notepad", "", {Kind: "file", Arg: "shell:AppsFolder\Microsoft.WindowsNotepad_8wekyb3d8bbwe!App"}))).Text, label) > 0, true)
            ; Shift+→ / Shift+F10 / the Menu key / Shift+right-click (SearchWindow.OpenShellMenu): the targets, and the shortcut shown in the panel
            fileItem := ResultItem("a", "", {Kind: "file", Arg: root "\a.txt"})
            hint := "", icon := ""
            for action in ResultActions.ListFor(fileItem)
                if (action.Title = I18n.T("Action.ShellMenu"))
                    hint := action.Subtitle, icon := action.Icon
            eq("shortcut hint", hint, "Shift+→")
            eq("its own icon, not the file's", icon, "res:shell32.dll,-16788")
            eq("targets: the file", ResultActions.ShellMenuTargets(fileItem, [])[1], root "\a.txt")
            eq("targets: the marked ones first", ResultActions.ShellMenuTargets(fileItem, [root "\sub", root "\a.txt"]).Length, 2)
            eq("targets: not a url", ResultActions.ShellMenuTargets(ResultItem("u", "", {Kind: "url", Arg: "https://example.com"}), []).Length, 0)
            eq("paths: offered", ResultActions.ShellMenuPaths([root "\a.txt"]).Length, 1)
            eq("paths: nothing", ResultActions.ShellMenuPaths([]), "")
            feature["Enabled"] := 0
            eq("paths: off", ResultActions.ShellMenuPaths([root "\a.txt"]), "")
            feature["Enabled"] := 1

            ; Run as administrator: by extension, and for Store / packaged apps when their context menu has it (as in the Start menu)
            admin := I18n.T("Action.RunAsAdmin") "|"
            savedVerbs := ActionCatalog.AppVerbs, asked := []
            fakeVerbs(target) {                                             ; Terminal: a desktop app; Broken: no context menu
                asked.Push(target)
                if InStr(target, "Broken")
                    throw Error("no menu")
                return InStr(target, "Terminal") ? ["open", "runas"] : ["open"]
            }
            ActionCatalog.AppVerbs := fakeVerbs
            ActionCatalog._runAs.Clear()
            try {
                terminal := "shell:AppsFolder\Microsoft.WindowsTerminal_8wekyb3d8bbwe!App", calculator := "shell:AppsFolder\Microsoft.WindowsCalculator_8wekyb3d8bbwe!App"
                eq("run as admin: desktop Store app", InStr(titles(ResultActions.ListFor(ResultItem("Terminal", "", {Kind: "file", Arg: terminal}))).Text, admin) > 0, true)
                eq("run as admin: UWP app not", InStr(titles(ResultActions.ListFor(ResultItem("Calculator", "", {Kind: "file", Arg: calculator}))).Text, admin), 0)
                ResultActions.ListFor(ResultItem("Terminal", "", {Kind: "file", Arg: terminal}))
                eq("run as admin: asked once per app", asked.Length, 2)
                eq("run as admin: no menu = not offered", ActionCatalog.CanRunAsAdmin("shell:AppsFolder\Broken_1!App"), false)
                eq("run as admin: by extension, without asking", (ActionCatalog.CanRunAsAdmin("C:\Tools\x.EXE") ? 1 : 0) (ActionCatalog.CanRunAsAdmin("C:\a.txt") ? 1 : 0) (ActionCatalog.CanRunAsAdmin("shell:AppsFolder\a\b") ? 1 : 0) "|" asked.Length, "100|3")
                ; Ctrl+Shift+Enter: as administrator when it fits; anything else (a folder, a document, a result with its own action) runs as Enter does
                eq("Ctrl+Shift+Enter: program", ActionCatalog.CanRunElevated(ResultItem("x", "", {Kind: "file", Arg: "C:\Tools\x.exe"})) ? 1 : 0, 1)
                eq("Ctrl+Shift+Enter: Store desktop app", ActionCatalog.CanRunElevated(ResultItem("t", "", {Kind: "file", Arg: terminal})) ? 1 : 0, 1)
                eq("Ctrl+Shift+Enter: not a document, folder or own action", (ActionCatalog.CanRunElevated(ResultItem("a", "", {Kind: "file", Arg: "C:\a.txt"})) ? 1 : 0)
                    . (ActionCatalog.CanRunElevated(ResultItem("f", "", {Kind: "folder", Arg: "C:\Tools"})) ? 1 : 0)
                    . (ActionCatalog.CanRunElevated(ResultItem("s", "", {Kind: "file", Arg: "C:\Tools\x.exe", OnRun: (*) => 0})) ? 1 : 0), "000")
                ran := []
                ActionCatalog.RunModifier(ResultItem("s", "", {Kind: "text", Arg: "x", OnRun: (*) => ran.Push("default")}), "admin")
                eq("Ctrl+Shift+Enter: otherwise what Enter does", ran.Length ? ran[1] : "", "default")
                eq("run as admin: shortcut shown", InStr(titles(ResultActions.ListFor(ResultItem("x", "", {Kind: "file", Arg: "C:\Tools\x.exe"}))).Text, admin) > 0, true)
                eq("packaged app", (ActionCatalog.IsPackagedApp(terminal) ? 1 : 0) (ActionCatalog.IsPackagedApp("shell:AppsFolder") ? 1 : 0) (ActionCatalog.IsPackagedApp("shell:Downloads") ? 1 : 0), "100")
            } finally {
                ActionCatalog.AppVerbs := savedVerbs, ActionCatalog._runAs.Clear()
            }
            eq("custom command with %Temp%: offered", InStr(titles(ResultActions.ListFor(ResultItem("a", "", {Kind: "file", Arg: "%Temp%\ALTRun-shell-menu-test\a.txt"}))).Text, label) > 0, true)
            eq("custom command by program name: offered", InStr(titles(ResultActions.ListFor(ResultItem("Notepad", "", {Kind: "file", Arg: "notepad"}))).Text, label) > 0, true)
            eq("command line: not offered", InStr(titles(ResultActions.ListFor(ResultItem("ping", "", {Kind: "file", Arg: "ping -t localhost"}))).Text, label), 0)
            eq("marked in one folder: offered", InStr(titles(ResultActions.ListForMany([root "\a.txt", root "\b.txt"])).Text, label) > 0, true)
            eq("marked in two folders: not offered", InStr(titles(ResultActions.ListForMany([root "\a.txt", root "\sub\c.txt"])).Text, label), 0)
        } finally {
            try feature["Enabled"] := wasEnabled
            try DirDelete(root, true)
        }
    }
    ; Path.Compact: long paths keep the root and the last folder (the copy / move targets in the action panel and the right-click menu)
    static PathCompact() {
        eq := (n, a, e) => TestRunner.Equal("PathCompact." n, a, e)
        dots := Chr(0x2026)
        eq("short stays", Path.Compact("C:\Projects\Reports"), "C:\Projects\Reports")
        eq("long", Path.Compact("Q:\TENDER PROPOSAL\2026\64. Jalan Buroh (SoilBuild, BK)\From BK\13. BK cmts - 23.10.2026"), "Q:\" dots "\13. BK cmts - 23.10.2026")
        eq("trailing backslash", Path.Compact("Q:\TENDER PROPOSAL\2026\64. Jalan Buroh (SoilBuild, BK)\Reports\"), "Q:\" dots "\Reports")
        eq("network share", Path.Compact("\\server\share\Projects\2026\Very Long Folder Name\Final"), "\\server\share\" dots "\Final")
        long := Path.Compact("D:\Work\" StrRepeat("x", 60))
        eq("long last folder cut", StrLen(long) <= 40 && SubStr(long, -1) = dots && InStr(long, "D:\" dots "\xxx") = 1, true)
    }

    ; %Environment variables% in paths: all of them (only four before), unknown ones kept; network paths offered without waiting
    static PathEnvironment() {
        eq := (n, a, e) => TestRunner.Equal("PathEnvironment." n, a, e)
        EnvSet("ALTRUN_TEST_DIR", "C:\Tools Dir")
        try {
            eq("any variable", Path.Resolve("%ALTRUN_TEST_DIR%\TotalCMD64\TOTALCMD64.exe"), "C:\Tools Dir\TotalCMD64\TOTALCMD64.exe")
            eq("temp as before", Path.Resolve("%Temp%\x.txt"), A_Temp "\x.txt")
            eq("unknown kept", Path.Resolve("%ALTRUN_NO_SUCH_VAR%\x.exe"), "%ALTRUN_NO_SUCH_VAR%\x.exe")
            eq("percent sign in a name", Path.Resolve("C:\Reports\100% done.txt"), "C:\Reports\100% done.txt")
            eq("full path", Path.Full("%ALTRUN_TEST_DIR%\Sub"), "C:\Tools Dir\Sub")
        } finally
            EnvSet("ALTRUN_TEST_DIR")
        started := A_TickCount
        eq("offline server: offered", Path.ExistsOrRemote("\\192.0.2.1\share\report.docx"), true)
        eq("without waiting", A_TickCount - started < 200, true)
        eq("local missing", Path.ExistsOrRemote(A_Temp "\ALTRun-no-such-file.txt"), false)
        eq("local present", Path.ExistsOrRemote(A_WinDir), true)
        eq("not a path", Path.ExistsOrRemote("\\\Uninstaller\"), false)    ; a Total Commander plugin folder
    }

    ; The FileManager setting: program with %variables% and parameters; File Explorer when empty, explorer.exe or missing
    static FileManagerCommand() {
        eq := (n, a, e) => TestRunner.Equal("FileManagerCommand." n, a, e)
        root := A_Temp "\ALTRun-file-manager-test"
        try DirDelete(root, true)
        DirCreate(root "\My Tools")
        FileAppend("", root "\TOTALCMD64.exe"), FileAppend("", root "\My Tools\dopus.exe"), FileAppend("", root "\Explorer++.exe")
        EnvSet("ALTRUN_FM", root)
        try {
            m := ActionCatalog.FileManagerCommand("%ALTRUN_FM%\TOTALCMD64.exe /O /T /S")
            eq("variable expanded", m.Exe "|" m.Args "|" m.Explorer, root "\TOTALCMD64.exe|/O /T /S|0")
            m := ActionCatalog.FileManagerCommand('"%ALTRUN_FM%\My Tools\dopus.exe" /acmd Go')
            eq("quoted with spaces", m.Exe "|" m.Args, root "\My Tools\dopus.exe|/acmd Go")
            m := ActionCatalog.FileManagerCommand(root "\TOTALCMD64.exe")
            eq("no parameters", m.Exe "|" m.Args "|" m.Explorer, root "\TOTALCMD64.exe||0")
            eq("Explorer++ is not File Explorer", ActionCatalog.FileManagerCommand(root "\Explorer++.exe").Explorer, false)
            eq("explorer.exe", ActionCatalog.FileManagerCommand("explorer.exe").Explorer, true)
            eq("full explorer path", ActionCatalog.FileManagerCommand(A_WinDir "\explorer.exe /e").Explorer, true)
            eq("empty", ActionCatalog.FileManagerCommand("").Explorer, true)
            eq("missing: File Explorer", ActionCatalog.FileManagerCommand("%ALTRUN_FM%\gone.exe /O").Explorer, true)
        } finally {
            EnvSet("ALTRUN_FM")
            try DirDelete(root, true)
        }
    }

    ; The Browser setting: program with %variables% and parameters; the default browser when empty or missing. The command
    ; line keeps the address one argument; "url:" icons show the browser's
    static BrowserCommand() {
        eq := (n, a, e) => TestRunner.Equal("BrowserCommand." n, a, e)
        root := A_Temp "\ALTRun-browser-test"
        try DirDelete(root, true)
        DirCreate(root "\My Apps")
        FileAppend("", root "\My Apps\vivaldi.exe")
        EnvSet("ALTRUN_BR", root)
        saved := AppSettings.General["Browser"]
        try {
            b := ActionCatalog.BrowserCommand('"%ALTRUN_BR%\My Apps\vivaldi.exe" --new-window')
            eq("quoted with spaces", b.Exe "|" b.Args, root "\My Apps\vivaldi.exe|--new-window")
            b := ActionCatalog.BrowserCommand(root "\My Apps\vivaldi.exe")
            eq("no parameters", b.Exe "|" b.Args, root "\My Apps\vivaldi.exe|")
            eq("empty: default browser", ActionCatalog.BrowserCommand("").Exe, "")
            eq("missing: default browser", ActionCatalog.BrowserCommand("%ALTRUN_BR%\gone.exe --incognito").Exe, "")

            b := {Exe: root "\My Apps\vivaldi.exe", Args: "--new-window"}
            eq("command line", ActionCatalog.BrowserCommandLine(b, "https://example.com/a?q=1&b=2")
                , '"' b.Exe '" --new-window "https://example.com/a?q=1&b=2"')
            eq("quote encoded", ActionCatalog.BrowserCommandLine(b, 'https://example.com/?q="hi"'), '"' b.Exe '" --new-window "https://example.com/?q=%22hi%22"')
            eq("trailing backslash", ActionCatalog.BrowserCommandLine(b, "https://example.com/a\"), '"' b.Exe '" --new-window "https://example.com/a\\"')
            eq("no parameters: one space", ActionCatalog.BrowserCommandLine({Exe: b.Exe, Args: ""}, "https://example.com"), '"' b.Exe '" "https://example.com"')

            AppSettings.General["Browser"] := '"%ALTRUN_BR%\My Apps\vivaldi.exe" --new-window'
            eq("icon: the browser", IconCache.BrowserSpec("url:"), root "\My Apps\vivaldi.exe")
            eq("icon: other specs kept", IconCache.BrowserSpec("ext:.pdf"), "ext:.pdf")
            AppSettings.General["Browser"] := "%ALTRUN_BR%\gone.exe"
            eq("icon: missing browser", IconCache.BrowserSpec("url:"), "url:")
            AppSettings.General["Browser"] := ""
            eq("icon: default browser", IconCache.BrowserSpec("url:"), "url:")
        } finally {
            AppSettings.General["Browser"] := saved
            IconCache.BrowserSpec("url:")
            EnvSet("ALTRUN_BR")
            try DirDelete(root, true)
        }
    }

    ; Paths written with the user's variables: new commands (Send To, Browse) and Preferences → Custom Commands → More; and results
    ; give the full path where Windows needs one (copy, marks, shell menu, content types; #829)
    static PathVariables() {
        eq := (n, a, e) => TestRunner.Equal("PathVariables." n, a, e)
        vars := [{Name: "ONE", Value: "C:\Users\me\OneDrive"}, {Name: "LIB", Value: "C:\Users\me\OneDrive\Work\Team Library"}
            , {Name: "SAME", Value: "c:\users\me\onedrive\"}, {Name: "KEY", Value: "sk-abc123"}, {Name: "TOOL", Value: "D:\Tools\x.exe"}
            , {Name: "ROOT", Value: "E:\"}, {Name: "WORK", Value: "F:\Work\"}, {Name: "NET", Value: "\\server\share"}]
        collapse := (p) => EnvironmentVariables.Collapse(p, vars)
        eq("longest", collapse("C:\Users\me\OneDrive\Work\Team Library\Reports 2026"), "%LIB%\Reports 2026")
        eq("case, whole path", collapse("c:\users\ME\onedrive\work\team library"), "%LIB%")
        eq("folder boundary", collapse("C:\Users\me\OneDrive\Work\Team Library2\x"), "%ONE%\Work\Team Library2\x")
        eq("not inside a name", collapse("C:\Users\me\OneDriveX\a"), "C:\Users\me\OneDriveX\a")
        eq("same length: the first", collapse("C:\Users\me\OneDrive\b"), "%ONE%\b")
        eq("file variable", collapse("D:\Tools\x.exe") "|" collapse("D:\Tools\x.exe.bak"), "%TOOL%|D:\Tools\x.exe.bak")
        eq("value ending in \", collapse("E:\Data") "|" collapse("F:\Work\a") "|" collapse("F:\Work"), "%ROOT%Data|%WORK%a|%WORK%")
        eq("network", collapse("\\server\share\x") "|" collapse("\\server\shares\x"), "%NET%\x|\\server\shares\x")
        eq("not a full path", collapse("notepad.exe") "|" collapse("sk-abc123\x") "|" collapse("%LIB%\x"), "notepad.exe|sk-abc123\x|%LIB%\x")
        eq("no variables", EnvironmentVariables.Collapse("C:\Users\me\OneDrive\x", []), "C:\Users\me\OneDrive\x")

        ; More → Use Variables in Paths / Expand Variables in Paths: "" = no change
        convert := (target, toVariables, type := "File") => CustomCommandProvider.ConvertedTarget(Map("Title", "T", "Type", type, "Target", target), toVariables, vars)
        EnvSet("ALTRUN_T_OD", "C:\Users\me\OneDrive")
        try {
            eq("use: through a Windows variable", convert("%ALTRUN_T_OD%\Work\Team Library\x", true), "%LIB%\x")
            eq("use: full path", convert("C:\Users\me\OneDrive\Work\Team Library\a.exe", true), "%LIB%\a.exe")
            eq("use: run as admin kept", convert("*RunAs C:\Users\me\OneDrive\a.exe", true), "*RunAs %ONE%\a.exe")
            eq("use: no variable covers it", convert("G:\Other\x", true) "|" convert("%ALTRUN_T_OD%2\x", true), "|")
            eq("use: already", convert("%LIB%\x", true), "")
            eq("use: not URLs", convert("C:\Users\me\OneDrive\x", true, "Url"), "")
            eq("expand", convert("%ALTRUN_T_OD%\a", false) "|" convert("A_ScriptDir\x", false), "C:\Users\me\OneDrive\a|" A_ScriptDir "\x")
            eq("expand: run as admin kept", convert("*RunAs %ALTRUN_T_OD%\a.exe", false), "*RunAs C:\Users\me\OneDrive\a.exe")
            eq("expand: nothing to expand", convert("C:\plain", false) "|" convert("%ALTRUN_T_NONE%\x", false), "|")
            eq("expand: not URLs", convert("%ALTRUN_T_OD%", false, "Url"), "")
            items := [Map("Title", "A", "Type", "Folder", "Target", "%ALTRUN_T_OD%\Work\Team Library")]
            Loop 7
                items.Push(Map("Title", "C" A_Index, "Type", "File", "Target", "C:\Users\me\OneDrive\c" A_Index ".txt"))
            changes := []
            for command in items
                changes.Push({Command: command, Target: CustomCommandProvider.ConvertedTarget(command, true, vars)})
            prompt := PrefsListPages.ConvertPrompt(changes)
            eq("prompt", InStr(prompt, I18n.T("Prefs.PathsConfirm", 8)) = 1 && InStr(prompt, "A:`n    %ALTRUN_T_OD%\Work\Team Library`n→ %LIB%")
                && InStr(prompt, "C4:") && !InStr(prompt, "C5:") && InStr(prompt, I18n.T("Prefs.PathsMore", 3)) && InStr(prompt, I18n.T("Prefs.PathsSaved")) ? 1 : 0, 1)

            ; results: the full path where Windows needs one, what the user wrote kept in Arg
            fileItem := ResultItem("f", "", {Kind: "file", Arg: "%ALTRUN_T_OD%\a.txt"})
            eq("full path", fileItem.FullPath() "|" fileItem.CopyText() "|" fileItem.Arg, "C:\Users\me\OneDrive\a.txt|C:\Users\me\OneDrive\a.txt|%ALTRUN_T_OD%\a.txt")
            eq("full path: A_ and run as admin", ResultItem("f", "", {Kind: "folder", Arg: "A_ScriptDir\Tools"}).FullPath() "|"
                . ResultItem("f", "", {Kind: "file", Arg: "*RunAs C:\x.exe"}).FullPath(), A_ScriptDir "\Tools|C:\x.exe")
            eq("full path: others as they are", ResultItem("u", "", {Kind: "url", Arg: "https://x/%ALTRUN_T_OD%"}).CopyText() "|"
                . ResultItem("t", "", {Kind: "text", Arg: "%ALTRUN_T_OD%"}).CopyText(), "https://x/%ALTRUN_T_OD%|%ALTRUN_T_OD%")
            eq("shell menu", ResultActions.ShellMenuTargets(fileItem, [])[1], "C:\Users\me\OneDrive\a.txt")
            session := SearchSession()
            session.ToggleMark(fileItem)
            eq("marked", session.MarkedPaths()[1] "|" session.IsMarked(ResultItem("g", "", {Kind: "file", Arg: "c:\users\me\onedrive\A.TXT"})), "C:\Users\me\OneDrive\a.txt|1")
            EnvSet("ALTRUN_T_OD", A_Temp)
            types := ContentTypes.ForResult(ResultItem("d", "", {Kind: "folder", Arg: "%ALTRUN_T_OD%"}))
            eq("content types", IsObject(types) && types.Kind = "folder" && types.Path = A_Temp, true)
        } finally
            EnvSet("ALTRUN_T_OD")
    }

    ; ALTRun's own environment variables (#829): set in this process in list order, the ones a previous ALTRun set removed first,
    ; never over a variable from outside; programs started get them; custom command arguments expand them, typed text not
    static OwnEnvironmentVariables() {
        eq := (n, a, e) => TestRunner.Equal("EnvironmentVariables." n, a, e)
        marker := EnvironmentVariables.Marker, savedMarker := EnvGet(marker)
        out := A_Temp "\ALTRunEnvVarTest.txt"
        try {
            EnvSet(marker)
            items := [Map("Name", "ALTRUN_T_A", "Value", " C:\Base "), Map("Name", "ALTRUN_T_B", "Value", "%altrun_t_a%\Sub")
                , Map("Name", "altrun_t_a", "Value", "D:\Other"), Map("Name", "1BAD", "Value", "x"), Map("Name", "PATH", "Value", "x")
                , Map("Name", "ALTRUN_T_E", "Value", ""), Map("Name", "ALTRUN_T_F", "Value", "A_ScriptDir\Tools")
                , Map("Name", "ALTRUN_T_G", "Value", "%ALTRUN_T_NONE%\x"), "not a map"]
            pathBefore := EnvGet("PATH")
            entries := EnvironmentVariables.Apply(items)
            reasons := ""
            for entry in entries
                reasons .= entry.Reason "|"
            eq("reasons", reasons, "||Duplicate|Name|Exists|Empty|||Name|")
            eq("set", EnvGet("ALTRUN_T_A") "|" EnvGet("ALTRUN_T_B") "|" EnvGet("ALTRUN_T_F") "|" EnvGet("ALTRUN_T_G"), "C:\Base|C:\Base\Sub|" A_ScriptDir "\Tools|%ALTRUN_T_NONE%\x")
            eq("not set", EnvGet("ALTRUN_T_E") "|" (EnvGet("PATH") = pathBefore), "|1")
            eq("marker", EnvGet(marker), "ALTRUN_T_A;ALTRUN_T_B;ALTRUN_T_F;ALTRUN_T_G")
            inEffect := ""
            for var in EnvironmentVariables.InEffect()
                inEffect .= var.Name "=" var.Value "|"
            eq("in effect", inEffect, "ALTRUN_T_A=C:\Base|ALTRUN_T_B=C:\Base\Sub|ALTRUN_T_F=" A_ScriptDir "\Tools|ALTRUN_T_G=%ALTRUN_T_NONE%\x|")
            eq("collapse: own ones only", EnvironmentVariables.Collapse("C:\Base\Sub\y") "|" EnvironmentVariables.Collapse("c:\base\z") "|" EnvironmentVariables.Collapse(A_WinDir "\x")
                , "%ALTRUN_T_B%\y|%ALTRUN_T_A%\z|" A_WinDir "\x")
            eq("own / outside", EnvironmentVariables.IsOutside("altrun_t_a") "|" EnvironmentVariables.IsOutside("PATH") "|" EnvironmentVariables.IsOutside("ALTRUN_T_NONE"), "0|1|0")
            ; a program started gets them (cmd expands its own environment)
            try FileDelete(out)
            RunWait(A_ComSpec ' /c echo %ALTRUN_T_B%> "' out '"', , "Hide")
            eq("inherited", Trim(FileRead(out), " `r`n"), "C:\Base\Sub")
            ; the edit dialog's check and the Status column
            eq("problem: name", EnvironmentVariables.Problem(Map("Name", "A B"), items), I18n.T("EnvVar.BadName"))
            eq("problem: duplicate", EnvironmentVariables.Problem(Map("Name", "altrun_t_b"), items), I18n.T("EnvVar.Duplicate", "altrun_t_b"))
            eq("problem: editing itself", EnvironmentVariables.Problem(Map("Name", "ALTRUN_T_B"), items, items[2]), "")
            eq("problem: outside", EnvironmentVariables.Problem(Map("Name", "Path"), [items[1]]), I18n.T("EnvVar.Exists", "Path"))
            eq("status", EnvironmentVariables.StatusText(items[1], items) "|" EnvironmentVariables.StatusText(items[2], items) "|" EnvironmentVariables.StatusText(items[3], items)
                , "|C:\Base\Sub|" I18n.T("EnvVar.Status.Duplicate"))
            ; arguments of a custom command: %variables% expanded, the typed text not; URLs left alone
            command := Map("Title", "T", "Type", "Command", "Target", "notepad.exe", "Arguments", "%ALTRUN_T_A%\x.txt {query}", "Keyword", "t")
            eq("arguments", CustomCommandProvider._ToItem(command, 50, "%ALTRUN_T_A%", "t").Arguments, "C:\Base\x.txt %ALTRUN_T_A%")
            command["Type"] := "Url", command["Target"] := "https://example.com/{query}"
            eq("url arguments", CustomCommandProvider._ToItem(command, 50, "x", "t").Arguments, "%ALTRUN_T_A%\x.txt x")
            ; restarted: the new process inherits them; the ones no longer in the list go
            EnvironmentVariables.Apply([Map("Name", "ALTRUN_T_B", "Value", "E:\New")])
            eq("after restart", EnvGet("ALTRUN_T_A") "|" EnvGet("ALTRUN_T_B") "|" EnvGet("ALTRUN_T_F") "|" EnvGet(marker), "|E:\New||ALTRUN_T_B")
            EnvironmentVariables.Apply([])
            eq("none", EnvGet("ALTRUN_T_B") "|" EnvGet(marker), "|")
        } finally {
            EnvironmentVariables.Clear()
            if (savedMarker != "")
                EnvSet(marker, savedMarker)
            try FileDelete(out)
        }
    }
}

ThrowForTest() {                                                            ; for CoreTests.UncaughtErrors: an error nothing catches
    throw Error("thrown in a timer")
}
