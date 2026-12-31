;===============================================================================
; ProviderTests.ahk - Result providers: web search, clipboard, file index and file search,
;   applications, commands, windows, recent items, scripts, bookmarks, browser history and snippets search
;-------------------------------------------------------------------------------
; Included by Tests\RunTests.ahk. Every static method whose name doesn't start with "_" is a test;
; TestRunner runs them in name order, and each one must put back the shared state it changes.
;===============================================================================
class ProviderTests {
    ; The clipboard history is written once the search window is closed, as writing it can stall typing
    static ClipboardSavesWhenIdle() {
        busy := BackgroundWork.IsBusy, saveNow := ClipboardProvider.GetOwnPropDesc("Save"), state := {Busy: true, Saves: 0}, timer := ClipboardProvider._saveTimer
        delays := [ClipboardProvider.SaveDelay, ClipboardProvider.SaveRetryMs]
        try {
            BackgroundWork.IsBusy := () => state.Busy, ClipboardProvider.DefineProp("Save", {Call: (*) => state.Saves += 1})
            ClipboardProvider._saveTimer := "", ClipboardProvider.SaveDelay := 20, ClipboardProvider.SaveRetryMs := 40
            ClipboardProvider._SaveLater()
            Sleep(250)
            TestRunner.Equal("ClipboardSavesWhenIdle.typing", state.Saves, 0)
            state.Busy := false
            TestUtil.WaitFor(() => state.Saves, 3000)
            Sleep(150)
            TestRunner.Equal("ClipboardSavesWhenIdle.window closed: once", state.Saves, 1)
        } finally {
            if IsObject(ClipboardProvider._saveTimer)
                SetTimer(ClipboardProvider._saveTimer, 0)
            ClipboardProvider.DefineProp("Save", saveNow), ClipboardProvider._saveTimer := timer, BackgroundWork.IsBusy := busy
            ClipboardProvider.SaveDelay := delays[1], ClipboardProvider.SaveRetryMs := delays[2]
        }
    }

    ; Menu Search tells the program about each menu before reading it. A slow program isn't told about all of them: reading would hold ALTRun
    ; as long as they take together. Every command is still listed
    static MenuSlowProgram() {
        bar := MenuBar(), told := {Count: 0, Ms: 0}, savedCache := MenuProvider._cache
        Loop 25 {
            sub := Menu(), sub.Add("Command " A_Index, (*) => 0)
            bar.Add("Menu " A_Index, sub)
        }
        opening := (*) => (told.Count += 1, DllCall("Sleep", "UInt", told.Ms))
        g := Gui(), g.MenuBar := bar, OnMessage(0x117, opening)             ; WM_INITMENUPOPUP
        read(ms) {
            told.Count := 0, told.Ms := ms, MenuProvider._cache := {Hwnd: 0, Time: 0, Commands: []}
            return MenuProvider.Commands(g.Hwnd, DllCall("GetMenu", "Ptr", g.Hwnd, "Ptr")).Length
        }
        try {
            TestRunner.Equal("MenuSlowProgram.quick: all told", read(0) "|" told.Count, "25|25")
            commands := read(150)
            TestRunner.True("MenuSlowProgram.slow: " told.Count " told, " commands " commands", commands = 25 && told.Count >= 3 && told.Count <= 5)
        } finally {
            OnMessage(0x117, opening, 0)
            MenuProvider._cache := savedCache
            g.Destroy()
        }
    }

    static WebSearch() {
        items := WebSearchProvider.Search(SearchQuery("g hello world"))
        TestRunner.Equal("WebSearch.count", items.Length, 1)
        TestRunner.Equal("WebSearch.url", items[1].Arg, "https://www.google.com/search?q=hello%20world")
        items := WebSearchProvider.Search(SearchQuery("bd 中文"))
        TestRunner.Equal("WebSearch.utf8", items[1].Arg, "https://www.baidu.com/s?wd=%E4%B8%AD%E6%96%87")
        saved := ClipboardAll()
        A_Clipboard := ""
        items := WebSearchProvider.Search(SearchQuery("g "))
        TestRunner.True("WebSearch.keyword and space with empty clipboard is not runnable", items.Length = 1 && !items[1].Valid && items[1].Subtitle = I18n.T("Web.ClipboardEmpty"))
        A_Clipboard := "from clipboard"
        items := WebSearchProvider.Search(SearchQuery("g"))
        TestRunner.True("WebSearch.keyword only: hint, clipboard not used", items.Length = 1 && !items[1].Valid && items[1].Title = I18n.T("Web.SearchEmpty", "Google") && items[1].AutoComplete = "g ")
        items := WebSearchProvider.Search(SearchQuery("g "))
        TestRunner.True("WebSearch.keyword and space: clipboard", items.Length = 1 && items[1].Valid && items[1].Arg = "https://www.google.com/search?q=from%20clipboard")
        items := WebSearchProvider.Search(SearchQuery("g typed"))
        TestRunner.Equal("WebSearch.keyword and text: typed text", items[1].Arg, "https://www.google.com/search?q=typed")
        A_Clipboard := ""
        fallbacks := WebSearchProvider.Fallbacks(SearchQuery("xyz"))
        TestRunner.Equal("WebSearch.fallbacks", fallbacks.Length, 3)

        ; {query|default}: with only the keyword typed the default is used, so it opens directly
        eq := (n, a, e) => TestRunner.Equal("WebSearch." n, a, e)
        engine := Map("Id", "engine", "Keyword", "lh", "Title", "Localhost", "Url", "http://localhost:{query|8000}/")
        eq("default value", WebSearchProvider.Fill(engine["Url"], ""), "http://localhost:8000/")
        eq("typed value", WebSearchProvider.Fill(engine["Url"], "3000"), "http://localhost:3000/")
        eq("plain {query}", WebSearchProvider.Fill("https://x.com/?q={query}&r={query}", "a b"), "https://x.com/?q=a%20b&r=a%20b")
        eq("no default", WebSearchProvider.DefaultTerm("https://x.com/?q={query}"), "")
        ; several addresses, one per line (#565): all filled, blank lines skipped, at most MaxUrls; the subtitle shows the first and how many more
        multi := Map("Id", "multi", "Keyword", "mm", "Title", "Multi", "Url", "https://a.com/?q={query}`r`n`r`n  https://b.com/{query}  `n")
        eq("several: urls", WebSearchProvider.Urls(multi["Url"]).Length, 2)
        item := WebSearchProvider.ItemFor(multi, "a b")
        eq("several: arg", item.Arg, "https://a.com/?q=a%20b`nhttps://b.com/a%20b")
        eq("several: subtitle", item.Subtitle, I18n.T("Web.MoreUrls", "https://a.com/?q=a%20b", 1))
        eq("one: subtitle is the url", WebSearchProvider.ItemFor(engine, "1").Subtitle, "http://localhost:1/")
        eq("several: first url", WebSearchProvider.FirstUrl("`n https://a.com/{query}`nhttps://b.com"), "https://a.com/{query}")
        eq("several: {query|} each line", WebSearchProvider.FillAll("https://a.com/{query|}`nhttps://b.com/{query|x}", ""), "https://a.com/`nhttps://b.com/x")
        many := ""
        Loop 12
            many .= "https://s" A_Index ".com/{query}`n"
        eq("several: at most MaxUrls", WebSearchProvider.Urls(many).Length, WebSearchProvider.MaxUrls)
        item := WebSearchProvider.ItemFor(engine, "")
        eq("keyword only with default", (item.Valid ? 1 : 0) "|" item.Arg "|" item.AutoComplete, "1|http://localhost:8000/|lh ")
        eq("keyword only with default: title", item.Title, I18n.T("Web.SearchFor", "Localhost", "8000"))
        item := WebSearchProvider.ItemFor(engine, "", "lh", true)
        eq("keyword without space: hint, default not used", (item.Valid ? 1 : 0) "|" item.Title "|" item.AutoComplete, "0|" I18n.T("Web.SearchEmpty", "Localhost") "|lh ")
        ; {query|clipboard}: with only the keyword typed the text on the clipboard is searched
        google := Map("Id", "google", "Keyword", "g", "Title", "Google", "Url", "https://www.google.com/search?q={query|clipboard}")
        eq("clipboard default", WebSearchProvider.UsesClipboard(google["Url"]) && WebSearchProvider.UsesClipboard("https://x/?q={query|Clipboard}") && !WebSearchProvider.UsesClipboard(engine["Url"]), true)
        A_Clipboard := "  hello`r`n  world  "
        item := WebSearchProvider.ItemFor(google, "")
        eq("clipboard: item", (item.Valid ? 1 : 0) "|" item.Arg "|" item.AutoComplete, "1|https://www.google.com/search?q=hello%20world|g ")
        eq("clipboard: title", item.Title, I18n.T("Web.SearchClipboardFor", "Google", "hello world"))
        item := WebSearchProvider.ItemFor(google, "typed")
        eq("clipboard: typed text wins", item.Arg "|" item.Title, "https://www.google.com/search?q=typed|" I18n.T("Web.SearchFor", "Google", "typed"))
        item := WebSearchProvider.ItemFor(google, "", "", true)
        eq("clipboard: name hint does not read the clipboard", (item.Valid ? 1 : 0) "|" item.Title, "0|" I18n.T("Web.SearchEmpty", "Google"))
        A_Clipboard := ""
        item := WebSearchProvider.ItemFor(google, "")
        eq("clipboard: empty", (item.Valid ? 1 : 0) "|" item.Title "|" item.Subtitle, "0|" I18n.T("Web.SearchClipboard", "Google") "|" I18n.T("Web.ClipboardEmpty"))
        A_Clipboard := "line1`nline2"
        eq("clipboard: one line", WebSearchProvider.ClipboardText(), "line1 line2")
        A_Clipboard := ""
        Loop 300
            A_Clipboard .= "a"
        eq("clipboard: truncated", StrLen(WebSearchProvider.ClipboardText()), WebSearchProvider.MaxTermChars)
        eq("term: truncated", StrLen(WebSearchProvider.Term(A_Clipboard " more")), WebSearchProvider.MaxTermChars)
        ; text with an image (cells copied from Excel): the text is used; marked "don't record" by a password manager: not read; copied files: not read
        putText("cell text", ClipboardData.CF_BITMAP)
        eq("clipboard: text with a bitmap", WebSearchProvider.ClipboardText(), "cell text")
        putText("secret", DllCall("RegisterClipboardFormat", "Str", "ExcludeClipboardContentFromMonitorProcessing", "UInt"))
        eq("clipboard: private", WebSearchProvider.ClipboardText(), "")
        ClipboardData.SetFiles([A_ScriptDir])
        eq("clipboard: files", WebSearchProvider.ClipboardText(), "")
        A_Clipboard := saved
        for engine2 in AppSettings.Feature("WebSearch")["Engines"]
            eq("default engine uses clipboard: " engine2["Id"], WebSearchProvider.UsesClipboard(engine2["Url"]), true)
        ; Icon: the browser's icon when not given / the file doesn't exist; images as thumbnails; relative paths start from the Data folder
        eq("icon: none", WebSearchProvider.IconFor(engine), "url:")

        ; puts text and another format on the clipboard (the format's content: a 1x1 bitmap for bitmap formats, a 0 otherwise)
        putText(text, format) {
            if !DllCall("OpenClipboard", "Ptr", A_ScriptHwnd)
                return
            DllCall("EmptyClipboard")
            size := (StrLen(text) + 1) * 2
            hText := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", size, "Ptr")
            StrPut(text, DllCall("GlobalLock", "Ptr", hText, "Ptr"), "UTF-16"), DllCall("GlobalUnlock", "Ptr", hText)
            DllCall("SetClipboardData", "UInt", 13, "Ptr", hText)            ; CF_UNICODETEXT
            if (format = ClipboardData.CF_BITMAP) {
                DllCall("SetClipboardData", "UInt", format, "Ptr", DllCall("CreateBitmap", "Int", 1, "Int", 1, "UInt", 1, "UInt", 32, "Ptr", 0, "Ptr"))
            } else {
                hFlag := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", 4, "Ptr")
                DllCall("SetClipboardData", "UInt", format, "Ptr", hFlag)
            }
            DllCall("CloseClipboard")
        }
        engine["Icon"] := "res:imageres.dll,-1"
        eq("icon: resource", WebSearchProvider.IconFor(engine), "res:imageres.dll,-1")
        engine["Icon"] := A_Temp "\no-such-icon.png"
        eq("icon: missing file", WebSearchProvider.IconFor(engine), "url:")
        png := A_Temp "\ALTRunEngineIcon.png"
        FileOpen(png, "w").Close()
        engine["Icon"] := png
        eq("icon: image", WebSearchProvider.IconFor(engine), "thumb:" png)
        engine["Icon"] := A_ScriptDir "\..\Resources\ALTRun.ico"
        eq("icon: ico file", WebSearchProvider.IconFor(engine), engine["Icon"])
        FileDelete(png)
        engine["Icon"] := "Icons\site.png"
        eq("icon: relative to Data", WebSearchProvider.IconFor(engine), FileExist(AppSettings.DataDir "\Icons\site.png") ? "thumb:" AppSettings.DataDir "\Icons\site.png" : "url:")
        eq("item uses the icon", WebSearchProvider.ItemFor(Map("Keyword", "x", "Title", "X", "Url", "https://x/{query}", "Icon", "res:imageres.dll,-1"), "a").Icon, "res:imageres.dll,-1")

        ; built-in engines have their own icons (Resources\Icons\Web\<Id>.png)
        savedDir := WebSearchProvider.BuiltinIconDir
        WebSearchProvider.BuiltinIconDir := A_ScriptDir "\..\Resources\Icons\Web", WebSearchProvider._builtinIcons := Map()
        missing := ""
        for engine in AppSettings._DefaultEngines()
            if !FileExist(WebSearchProvider.BuiltinIconDir "\" engine["Id"] ".png")
                missing .= engine["Id"] " "
        eq("every default engine has an icon", missing, "")
        eq("builtin icon", WebSearchProvider.IconFor(Map("Id", "google", "Url", "x")), "thumb:" WebSearchProvider.BuiltinIconDir "\google.png")
        eq("builtin icon when the file is missing", WebSearchProvider.IconFor(Map("Id", "google", "Url", "x", "Icon", "C:\no\such.png")), "thumb:" WebSearchProvider.BuiltinIconDir "\google.png")
        eq("custom engine: browser icon", WebSearchProvider.IconFor(Map("Id", "mysite", "Url", "x")), "url:")
        eq("odd id: browser icon", WebSearchProvider.IconFor(Map("Id", "..\x", "Url", "x")), "url:")
        WebSearchProvider.BuiltinIconDir := savedDir, WebSearchProvider._builtinIcons := Map()
    }

    ; Downloading site icons: the icons a page names, file header checks, stored in Data\Icons (a fake fetch stands in for the network)
    static SiteIcon() {
        eq := (n, a, e) => TestRunner.Equal("SiteIcon." n, a, e)
        html := '<html><head><link rel="icon" href="/favicon-16.png" sizes="16x16"><link rel="shortcut icon" href="/favicon.ico">'
            . '<LINK REL="icon" TYPE="image/svg+xml" HREF="/icon.svg"><link href="//cdn.example.com/touch.png?v=2&amp;x=1" rel="apple-touch-icon">'
            . "<link rel='icon' href='img/icon-64.png' sizes='64x64'><link rel=stylesheet href=/a.css><link rel=icon href=data:image/png;base64,AAAA></head>"
        urls := WebSearchProvider.IconCandidates(html, "https://www.example.com/sub/page.html?q=1")
        eq("candidates", urls.Length, 4)
        eq("apple-touch-icon first", urls[1], "https://cdn.example.com/touch.png?v=2&x=1")
        eq("then the biggest size", urls[2], "https://www.example.com/sub/img/icon-64.png")
        eq("unknown size before 16 px", urls[3], "https://www.example.com/favicon.ico")
        eq("16 px last", urls[4], "https://www.example.com/favicon-16.png")
        eq("relative to the site root", WebSearchProvider._Absolute("a.png", "https://x.com"), "https://x.com/a.png")

        png := Buffer(16, 0), bytes := [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]
        for b in bytes
            NumPut("UChar", b, png, A_Index - 1)
        ico := Buffer(16, 0), NumPut("UChar", 1, ico, 2)
        text := Buffer(16, 0), StrPut("<html>", text, "UTF-8")
        eq("png", WebSearchProvider.ImageType(png, 16), "png")
        eq("ico", WebSearchProvider.ImageType(ico, 16), "ico")
        eq("html is not an image", WebSearchProvider.ImageType(text, 16), "")

        page := Buffer(StrPut(html, "UTF-8")), StrPut(html, page, "UTF-8")
        responses := Map("https://www.example.com/", {Status: 200, Body: page, Size: page.Size - 1, Url: "https://www.example.com/sub/page.html"}
            , "https://cdn.example.com/touch.png?v=2&x=1", {Status: 404, Body: Buffer(0), Size: 0, Url: ""}
            , "https://www.example.com/sub/img/icon-64.png", {Status: 200, Body: text, Size: 16, Url: ""}          ; not an image
            , "https://www.example.com/favicon.ico", {Status: 200, Body: ico, Size: 16, Url: ""})
        asked := []
        fetch := (target) => (asked.Push(target), responses.Has(target) ? responses[target] : {Status: 404, Body: Buffer(0), Size: 0, Url: ""})
        savedData := AppSettings.DataDir
        AppSettings.DataDir := A_Temp "\ALTRunIconTest"
        try DirDelete(AppSettings.DataDir, true)
        DirCreate(AppSettings.DataDir "\Icons")
        FileAppend("old", AppSettings.DataDir "\Icons\ex.png")
        try {
            result := WebSearchProvider.DownloadIcon("https://www.example.com/search?q={query}", "ex", fetch)
            eq("saved the first real image", result.HasOwnProp("File") ? result.File : result.Error, "Icons\ex.ico")
            eq("file written", FileGetSize(AppSettings.DataDir "\Icons\ex.ico"), 16)
            eq("old icon with the same name removed", FileExist(AppSettings.DataDir "\Icons\ex.png") ? 1 : 0, 0)
            eq("visited only that site", asked[1], "https://www.example.com/")
            result := WebSearchProvider.DownloadIcon("http://localhost:{query|8000}/x", "", (t) => (asked.Push(t), {Status: 404, Body: Buffer(0), Size: 0, Url: ""}))
            eq("default value in the host", asked[asked.Length], "http://localhost:8000/favicon.ico")
            eq("nothing found", result.HasOwnProp("Error") && InStr(result.Error, "localhost:8000") ? 1 : 0, 1)
            eq("not a web address", WebSearchProvider.DownloadIcon("notes.txt", "x", fetch).HasOwnProp("Error"), true)
            big := WebSearchProvider.DownloadIcon("https://big.example.com/", "big", (t) => {Status: 200, Body: png, Size: WebSearchProvider.MaxIconBytes + 1, Url: ""})
            eq("too big", big.HasOwnProp("Error"), true)
        } finally {
            try DirDelete(AppSettings.DataDir, true)
            AppSettings.DataDir := savedData
        }
    }

    ; A saved history that can't be read at start-up is not an empty one: nothing is saved over it and none of its files are deleted;
    ; once it can be read, its entries come back after this run's. A file that doesn't parse is kept as .bad
    static _CountFiles(pattern) {
        count := 0
        Loop Files, pattern
            count++
        return count
    }

    static ClipboardUnread() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardUnread." n, a, e)
        saved := {File: ClipboardProvider.File, Folder: ClipboardProvider.Folder, Entries: ClipboardProvider.Entries, Unread: ClipboardProvider._unread
            , Persist: AppSettings.Feature("Clipboard")["Persist"], Read: SafeFile.readFn, Wait: SafeFile.ReadWaitMs}
        root := A_Temp "\ALTRun-test-clip-unread"
        try DirDelete(root, true)
        DirCreate(root)
        fail := {On: false}
        try {
            ClipboardProvider.File := root "\ClipboardHistory.json", ClipboardProvider.Folder := root "\Clipboard"
            AppSettings.Feature("Clipboard")["Persist"] := 1
            long := ""
            Loop 500
                long .= "line " A_Index "`r`n"
            ClipboardProvider._unread := false
            ClipboardProvider.Entries := [Map("Text", "old pinned", "Time", "20260929010101", "App", "a.exe", "Pinned", 1), Map("Text", long, "Time", "20260929010102", "App", "b.exe")
                , Map("Text", "both", "Time", "20260929010103", "App", "c.exe", "Pinned", 1)]
            ClipboardProvider.Save()
            onDisk := FileRead(ClipboardProvider.File, "UTF-8")
            longFiles := () => ProviderTests._CountFiles(root "\Clipboard\*.txt")

            SafeFile.ReadWaitMs := 0
            SafeFile.readFn := (file, encoding) => fail.On ? CoreTests._ReadFails() : FileRead(file, encoding)
            fail.On := true
            ClipboardProvider.Entries := [], ClipboardProvider._Load()
            eq("unreadable: noted, nothing loaded", ClipboardProvider._unread "|" ClipboardProvider.Entries.Length, "1|0")
            ClipboardProvider.Entries := [Map("Text", "new one", "Time", A_Now, "App", "d.exe"), Map("Text", "both", "Time", A_Now, "App", "d.exe")]
            ClipboardProvider.Save()
            eq("still unreadable: file and long entry untouched", (FileRead(ClipboardProvider.File, "UTF-8") == onDisk) "|" longFiles(), "1|1")

            fail.On := false                                                ; readable again: merged before the next save
            ClipboardProvider.Save()
            texts := ""
            for entry in ClipboardProvider.Entries
                texts .= (StrLen(entry["Text"]) > 50 ? "long" : entry["Text"]) (ClipboardProvider.IsPinned(entry) ? "*" : "") "|"
            eq("readable again: this run's first, then the saved ones, the same text once", texts, "new one|both*|old pinned*|long|")
            eq("readable again: saved, long entry kept", ClipboardProvider._unread "|" longFiles(), "0|1")
            ClipboardProvider.Entries := [], ClipboardProvider._Load()
            eq("reloaded", ClipboardProvider.Entries.Length, 4)

            FileDelete(ClipboardProvider.File), FileAppend("{broken", ClipboardProvider.File, "UTF-8-RAW")   ; doesn't parse: kept as .bad
            ClipboardProvider.Entries := [], ClipboardProvider._Load()
            eq("invalid: kept as .bad, empty history", ClipboardProvider.Entries.Length "|" ClipboardProvider._unread "|" FileRead(ClipboardProvider.File ".bad", "UTF-8"), "0|0|{broken")
        } finally {
            SafeFile.readFn := saved.Read, SafeFile.ReadWaitMs := saved.Wait
            ClipboardProvider.File := saved.File, ClipboardProvider.Folder := saved.Folder, ClipboardProvider.Entries := saved.Entries, ClipboardProvider._unread := saved.Unread
            AppSettings.Feature("Clipboard")["Persist"] := saved.Persist
            try DirDelete(root, true)
        }
    }

    ; Another program keeps the clipboard open (WeChat while it puts a copied picture there, #730): reads and writes return instead of throwing
    ; ("ALTRun ran into an unexpected error"), the clipboard history tries the copy again later, and gives up after BusyTries.
    ; A copied image is tried again too (not taken for a folder that can't be written), and recorded once the clipboard is free
    static ClipboardBusy() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardBusy." n, a, e)
        dir := A_Temp "\ALTRunClipboardBusy" A_TickCount
        DirCreate(dir)
        holder := dir "\Hold.ahk", opened := dir "\opened", pid := 0
        savedPending := ClipboardProvider._pending
        options := AppSettings.Feature("Clipboard")
        saved := [options["Images"], options["Persist"], ClipboardProvider.Folder, ClipboardProvider.Entries, ClipboardProvider.File]
        options["Images"] := 1, options["Persist"] := 1
        ClipboardProvider.Folder := dir "\Clipboard", ClipboardProvider.File := dir "\Clipboard.json", ClipboardProvider.Entries := []
        ClipboardData.Borrow(3000)                                          ; (the history's own clipboard watch leaves these alone)
        sample := A_ScriptDir "\..\docs\images\screenshots\clipboard.png"
        ClipboardData.Write("before")
        if (hasImage := FileExist(sample) && ClipboardData.SetImage(sample))   ; the image and text "before" too (A_Clipboard doesn't open a clipboard without text)
            ProviderTests._AddClipboardText("before")
        try {
            FileAppend('#NoTrayIcon`nDllCall("OpenClipboard", "Ptr", A_ScriptHwnd)`nFileAppend("1", A_Args[1])`nSleep(15000)`n', holder, "UTF-8")
            Run('"' A_AhkPath '" /ErrorStdOut "' holder '" "' opened '"', , , &pid)
            start := A_TickCount
            while !FileExist(opened) && A_TickCount - start < 10000
                Sleep(50)
            eq("the other process holds the clipboard", FileExist(opened) != "", true)   ; each refused read or write below waits about 1 s (#ClipboardTimeout)
            text := ClipboardData.ReadText(&ok)
            eq("read refused", ok "|" text, "0|")
            ClipboardData.Save(&ok)
            eq("save refused", ok, 0)
            eq("write refused", ClipboardData.Write("x"), false)
            ClipboardData.Files(&ok)                                        ; no files on it: nothing to read, so nothing refused
            eq("files when there are none", ok, 1)
            eq("history: not recorded yet, try again", ClipboardProvider._Record(1, "test.exe"), false)
            ClipboardProvider._ReadLater({Type: 1, App: "test.exe"})
            eq("history: second try planned", ClipboardProvider._pending.Tries, 2)
            ClipboardProvider._ReadLater(ClipboardProvider._pending)
            eq("history: third try planned", ClipboardProvider._pending.Tries, 3)
            last := ClipboardProvider._pending
            ClipboardProvider._pending := ""
            ClipboardProvider._ReadLater(last)
            eq("history: gives up after BusyTries", ClipboardProvider._pending, "")
            eq("command: refused with a notice", ActionCatalog.SetClipboard("x"), false)
            if hasImage {
                eq("image: not recorded yet, try again", ClipboardProvider._Record(2, "test.exe"), false)
                eq("image: nothing kept", ClipboardProvider.Entries.Length "|" FileExist(ClipboardProvider.Folder "\*.png"), "0|")
                if pid
                    ProcessClose(pid), ProcessWaitClose(pid, 5), pid := 0
                eq("image: recorded once free", ClipboardProvider._Record(2, "test.exe"), true)
                eq("image: in the history", ClipboardProvider.Entries.Length ? ClipboardProvider.TypeOf(ClipboardProvider.Entries[1]) : "", "image")
            }
        } finally {
            if IsObject(ClipboardProvider._readTimer)
                SetTimer(ClipboardProvider._readTimer, 0)
            if IsObject(ClipboardProvider._saveTimer)
                SetTimer(ClipboardProvider._saveTimer, 0)
            ClipboardProvider._pending := savedPending
            options["Images"] := saved[1], options["Persist"] := saved[2]
            ClipboardProvider.Folder := saved[3], ClipboardProvider.Entries := saved[4], ClipboardProvider.File := saved[5]
            if pid
                ProcessClose(pid), ProcessWaitClose(pid, 5)
            try DirDelete(dir, true)
        }
        eq("free again: write and read", ClipboardData.Write("after") "|" ClipboardData.ReadText(), "1|after")
    }

    ; A copy marked CanIncludeInClipboardHistory = 0 (a password) isn't recorded, also when another program keeps the clipboard open while the
    ; mark is read: it used to count as allowed then, and the text, read again until it worked, went into the history
    static ClipboardPrivateBusy() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardPrivateBusy." n, a, e)
        dir := A_Temp "\ALTRunClipboardPrivate" A_TickCount
        DirCreate(dir)
        holder := dir "\Hold.ahk", opened := dir "\opened", pid := 0
        options := AppSettings.Feature("Clipboard")
        saved := [options["Persist"], ClipboardProvider.Folder, ClipboardProvider.Entries, ClipboardProvider.File]
        options["Persist"] := 0
        ClipboardProvider.Folder := dir "\Clipboard", ClipboardProvider.File := dir "\Clipboard.json", ClipboardProvider.Entries := []
        ClipboardData.Borrow(20000)                                         ; (the history's own clipboard watch leaves these alone)
        mark(text, allowed) {
            ClipboardData.Write("")
            ProviderTests._AddClipboardText(text)
            hMem := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", 4, "Ptr")
            NumPut("UInt", allowed, DllCall("GlobalLock", "Ptr", hMem, "Ptr")), DllCall("GlobalUnlock", "Ptr", hMem)
            DllCall("OpenClipboard", "Ptr", A_ScriptHwnd)
            DllCall("SetClipboardData", "UInt", DllCall("RegisterClipboardFormat", "Str", "CanIncludeInClipboardHistory", "UInt"), "Ptr", hMem, "Ptr")
            DllCall("CloseClipboard")
        }
        try {
            mark("allowed text", 1)
            eq("marked 1: recorded", ClipboardProvider.IsPrivate() "|" ClipboardProvider._Record(1, "test.exe") "|" ClipboardProvider.Entries.Length, "0|1|1")
            ClipboardProvider.Entries := []
            mark("secret", 0)
            eq("marked 0: not recorded", ClipboardProvider.IsPrivate() "|" ClipboardProvider._Record(1, "test.exe") "|" ClipboardProvider.Entries.Length, "1|1|0")
            FileAppend('#NoTrayIcon`nDllCall("OpenClipboard", "Ptr", A_ScriptHwnd)`nFileAppend("1", A_Args[1])`nSleep(15000)`n', holder, "UTF-8")
            Run('"' A_AhkPath '" /ErrorStdOut "' holder '" "' opened '"', , , &pid)
            start := A_TickCount
            while !FileExist(opened) && A_TickCount - start < 10000
                Sleep(50)
            eq("the other process holds the clipboard", FileExist(opened) != "", true)
            eq("busy: private for now", ClipboardProvider.IsPrivate(&busy) "|" busy, "1|1")
            eq("busy: read again later", ClipboardProvider._Record(1, "test.exe") "|" ClipboardProvider.Entries.Length, "0|0")
            eq("busy: not used for a web search", WebSearchProvider.ClipboardText(), "")
            SetTimer(() => (ProcessClose(pid), pid := 0), -60)              ; closed a moment later, as programs do
            eq("free a moment later: still not recorded", ClipboardProvider._Record(1, "test.exe") "|" ClipboardProvider.Entries.Length, "1|0")
        } finally {
            if IsObject(ClipboardProvider._saveTimer)
                SetTimer(ClipboardProvider._saveTimer, 0)
            options["Persist"] := saved[1]
            ClipboardProvider.Folder := saved[2], ClipboardProvider.Entries := saved[3], ClipboardProvider.File := saved[4]
            if pid
                ProcessClose(pid), ProcessWaitClose(pid, 5)
            ClipboardData.Write("")
            try DirDelete(dir, true)
        }
    }

    ; Adds CF_UNICODETEXT to what is on the clipboard (without emptying it first, unlike A_Clipboard)
    static _AddClipboardText(text) {
        hMem := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", StrPut(text, "UTF-16"), "Ptr")
        StrPut(text, DllCall("GlobalLock", "Ptr", hMem, "Ptr"), "UTF-16")
        DllCall("GlobalUnlock", "Ptr", hMem)
        if !DllCall("OpenClipboard", "Ptr", A_ScriptHwnd)
            return DllCall("GlobalFree", "Ptr", hMem)
        if !DllCall("SetClipboardData", "UInt", 13, "Ptr", hMem, "Ptr")   ; CF_UNICODETEXT; on success the memory belongs to the clipboard
            DllCall("GlobalFree", "Ptr", hMem)
        DllCall("CloseClipboard")
    }

    ; An image another program put on the clipboard (CF_DIB) is only handed to GDI+ when its header matches the data: GDI+ reads as many
    ; pixels as the header says, past the end of shorter data (health check 2026.11.30 C07)
    static ClipboardDib() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardDib." n, a, e)
        dib(width, height, bits, compression := 0) {
            colors := (bits <= 8) ? (1 << bits) : 0, stride := ((width * bits + 31) // 32) * 4
            buf := Buffer(40 + (compression = 3 ? 12 : 0) + colors * 4 + stride * Abs(height), 0)
            NumPut("UInt", 40, "Int", width, "Int", height, "UShort", 1, "UShort", bits, "UInt", compression, buf)   ; BITMAPINFOHEADER
            return buf
        }
        good := dib(2, 2, 32)
        eq("32-bit: pixels right after the header", ClipboardData.DibPixels(good), 40)
        eq("8-bit: after the palette", ClipboardData.DibPixels(dib(3, 2, 8)), 40 + 256 * 4)
        eq("bit fields: after the masks", ClipboardData.DibPixels(dib(2, 2, 32, 3)), 52)
        eq("top-down (negative height)", ClipboardData.DibPixels(dib(5, -3, 24)), 40)
        wide := dib(2, 2, 32), NumPut("Int", 10000, wide, 4)                ; the header claims 10000 pixels a row, the data has 2
        tall := dib(2, 2, 32), NumPut("Int", -10000, tall, 8)
        eq("header wider than the data", ClipboardData.DibPixels(wide), 0)
        eq("header taller than the data", ClipboardData.DibPixels(tall), 0)
        eq("compressed (BI_PNG)", ClipboardData.DibPixels(dib(2, 2, 32, 5)), 0)
        eq("odd bit count", ClipboardData.DibPixels((odd := dib(2, 2, 32), NumPut("UShort", 7, odd, 14), odd)), 0)
        eq("shorter than a header", ClipboardData.DibPixels(Buffer(20, 0)), 0)
        ClipboardData.StartGdiplus()
        bitmap := ClipboardData._FromDib(good)
        eq("a good one becomes a bitmap", bitmap != 0, true)
        if bitmap
            DllCall("gdiplus\GdipDisposeImage", "Ptr", bitmap)
        eq("a bad one isn't read", ClipboardData._FromDib(wide), 0)
    }

    static _DiskFull() {
        throw OSError(112)                                                  ; ERROR_DISK_FULL
    }

    static Clipboard() {
        eq := (n, a, e) => TestRunner.Equal("Clipboard." n, a, e)
        ; saving: very long entries are stored as separate files and read back the same; files not in the history are deleted
        saved := [ClipboardProvider.File, ClipboardProvider.Folder, ClipboardProvider.Entries, AppSettings.Feature("Clipboard")["Persist"]]
        root := A_Temp "\ALTRun-test-clip-store"
        try DirDelete(root, true)
        DirCreate(root)
        ClipboardProvider.File := root "\ClipboardHistory.json", ClipboardProvider.Folder := root "\Clipboard"
        AppSettings.Feature("Clipboard")["Persist"] := 1
        long := ""
        Loop 500
            long .= "line " A_Index " `"quoted`" \ tab`t end`r`n"
        ClipboardProvider.Entries := [Map("Text", "short one", "Time", "20260929010101", "App", "a.exe"), Map("Text", long, "Time", "20260929010102", "App", "b.exe")]
        ClipboardProvider.Save()
        files := 0
        Loop Files, root "\Clipboard\*.txt"
            files++
        eq("store: one file", files, 1)
        eq("store: json has no long text", InStr(FileRead(ClipboardProvider.File, "UTF-8"), "line 250") ? 1 : 0, 0)
        ClipboardProvider.Entries := []
        ClipboardProvider._Load()
        eq("store: reload count", ClipboardProvider.Entries.Length, 2)
        eq("store: long text exact", ClipboardProvider.Entries[2]["Text"] == long ? 1 : 0, 1)
        eq("store: short text", ClipboardProvider.Entries[1]["Text"], "short one")
        ; a new long entry whose file can't be written (disk full) gets no file name: nothing cut short is kept and read back later;
        ; the next save writes it whole
        another := long "and more"
        ClipboardProvider.Entries.Push(Map("Text", another, "Time", "20260929010103", "App", "c.exe"))
        realWrite := SafeFile.GetOwnPropDesc("WriteText")
        SafeFile.DefineProp("WriteText", {Call: (*) => ProviderTests._DiskFull()})
        try eq("store: says it wasn't saved", ClipboardProvider.Save(), false)
        finally SafeFile.DefineProp("WriteText", realWrite)
        eq("store: a failed write leaves no file name", ClipboardProvider.Entries[3].Has("File"), false)
        ClipboardProvider.Save()
        eq("store: written whole at the next save", ClipboardProvider.Entries[3].Has("File")
            && FileRead(root "\Clipboard\" ClipboardProvider.Entries[3]["File"], "UTF-8") == another, true)
        ClipboardProvider.Entries.Pop()
        ClipboardProvider.Entries.RemoveAt(2)
        ClipboardProvider.Save()
        files := 0
        Loop Files, root "\Clipboard\*.txt"
            files++
        eq("store: orphan deleted", files, 0)
        ClipboardProvider.File := saved[1], ClipboardProvider.Folder := saved[2], ClipboardProvider.Entries := saved[3]
        AppSettings.Feature("Clipboard")["Persist"] := saved[4]
        try DirDelete(root, true)
        ClipboardProvider.Entries := []
        eq("empty", ClipboardProvider.Search(SearchQuery("clip")).Length, 1)
        eq("empty invalid", ClipboardProvider.Search(SearchQuery("clip"))[1].Valid, false)
        ClipboardProvider.Add("first entry", "notepad.exe")
        ClipboardProvider.Add("second entry", "code.exe")
        ClipboardProvider.Add("first entry", "notepad.exe")                 ; duplicate content moves to the top
        eq("dedupe", ClipboardProvider.Entries.Length, 2)
        eq("newest first", ClipboardProvider.Entries[1]["Text"], "first entry")
        eq("blank ignored", ClipboardProvider.Add("  `r`n ", ""), false)
        items := ClipboardProvider.Search(SearchQuery("clip"))
        eq("list + clear item", items.Length, 3)
        eq("clear item last", items[3].Title, I18n.T("Clipboard.Clear"))
        eq("filter", ClipboardProvider.Search(SearchQuery("clip second")).Length, 1)
        eq("multi token filter", ClipboardProvider.Search(SearchQuery("clip ent sec")).Length, 1)
        eq("keyword only", ClipboardProvider.Search(SearchQuery("second")).Length, 0)
        TestRunner.True("Clipboard.exclusive after space", ClipboardProvider.Search(SearchQuery("clip "))[1].Exclusive)
        TestRunner.True("Clipboard.not exclusive without space", !ClipboardProvider.Search(SearchQuery("clip"))[1].Exclusive)
        hint := ClipboardProvider.Search(SearchQuery("cli"))                ; only the start of the keyword: its hint at the end of the list
        eq("keyword start: hint", hint.Length "|" hint[1].Valid "|" hint[1].AutoComplete "|" hint[1].Score, "1|0|clip |" ResultItem.KeywordPrefixHintScore)
        eq("two letters: nothing", ClipboardProvider.Search(SearchQuery("cl")).Length, 0)
        mixed := [ResultItem("a", "", {Exclusive: true}), ResultItem("b")]
        eq("registry keeps exclusive", ProviderRegistry._KeepExclusive(mixed).Length, 1)
        AppSettings.Feature("Clipboard")["MaxItems"] := 2
        ClipboardProvider.Add("third", "")
        eq("max items", ClipboardProvider.Entries.Length, 2)
        AppSettings.Feature("Clipboard")["MaxItems"] := 200
        ClipboardProvider.Remove("third")
        eq("remove", ClipboardProvider.Entries[1]["Text"], "first entry")
        ClipboardData.Borrow(10000)
        ClipboardProvider._OnChange(1)
        eq("paused", ClipboardProvider.Entries.Length, 1)
        ClipboardProvider.Entries := []
        ; After the clipboard changes, read after ReadDelay (without holding the clipboard); if it changes again while waiting, read the previous one first
        saved := ClipboardAll(), ClipboardData.BorrowedUntil := 0
        A_Clipboard := "first copy"
        ClipboardProvider.Entries := []
        ClipboardProvider._OnChange(1)
        eq("read later", ClipboardProvider.Entries.Length, 0)
        A_Clipboard := "second copy"
        ClipboardProvider._OnChange(1)
        eq("earlier change read first", ClipboardProvider.Entries.Length ? ClipboardProvider.Entries[1]["Text"] : "", "second copy")
        Sleep(ClipboardProvider.ReadDelay + 150)
        eq("read after the delay", ClipboardProvider.Entries.Length " " ClipboardProvider.Entries[1]["Text"], "1 second copy")
        eq("nothing pending", IsObject(ClipboardProvider._pending), false)
        A_Clipboard := "copied before ALTRun borrows the clipboard"
        ClipboardProvider.Entries := []
        ClipboardProvider._OnChange(1)
        ClipboardData.Borrow(1000)                              ; e.g. pasting a snippet: the clipboard gets temporary content right away
        Sleep(ClipboardProvider.ReadDelay + 150)
        eq("not read while ALTRun borrows it", ClipboardProvider.Entries.Length, 0)
        ClipboardData.BorrowedUntil := 0
        A_Clipboard := saved
        Sleep(ClipboardProvider.ReadDelay + 150)
        ClipboardProvider.Entries := []
    }

    ; Files and images in the clipboard history, merging a double Ctrl+C
    ; Thumbnails in the clipboard history: images and one copied image file show a thumbnail, filling the square (FillThumbnails) or the whole image;
    ; a wide image filled covers the corners, fitted it leaves them transparent; big files go through the shell's thumbnails (falling back to GDI+)
    static ClipboardThumbnails() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardThumbnails." n, a, e)
        ok := (n, v) => TestRunner.True("ClipboardThumbnails." n, v)
        options := AppSettings.Feature("Clipboard")
        saved := [options["FillThumbnails"], IconCache.ShellThumbBytes]
        root := A_Temp "\ALTRun-test-clip-thumbs"
        try DirDelete(root, true)
        DirCreate(root)
        try {
            eq("default fill", options["FillThumbnails"], 1)
            eq("image fill", ClipboardProvider.Thumbnail("C:\x.png"), "thumbfill:C:\x.png")
            eq("image file", ClipboardProvider.FileIcon("C:\Cache\a.JPG"), "thumbfill:C:\Cache\a.JPG")
            eq("webp file", ClipboardProvider.FileIcon("C:\Cache\a.webp"), "thumbfill:C:\Cache\a.webp")
            eq("other file", ClipboardProvider.FileIcon("C:\x.txt"), "C:\x.txt")
            eq("network image file", ClipboardProvider.FileIcon("\\server\share\a.png"), "\\server\share\a.png")
            options["FillThumbnails"] := 0
            eq("image fit", ClipboardProvider.Thumbnail("C:\x.png"), "thumb:C:\x.png")
            eq("image file fit", ClipboardProvider.FileIcon("C:\a.png"), "thumb:C:\a.png")
            eq("cache key", IconCache._CacheKey("thumbfill:C:\A.png"), "thumbfill:c:\a.png")
            ok("not a file key", !IconCache.IsFileKey("thumbfill:c:\a.png"))

            ; a 64 x 16 opaque image: fitted, the top-left corner of the square stays transparent; filled, it is covered.
            ; Wine's GDI+ can't write or read image files (ClipboardKinds.thumbnail icon fails there too): Windows only
            isWine := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            if !isWine {
                ok("gdiplus", ClipboardData.StartGdiplus())
                wide := root "\wide.png", bitmap := 0, graphics := 0
                DllCall("gdiplus\GdipCreateBitmapFromScan0", "Int", 64, "Int", 16, "Int", 0, "Int", 0x26200A, "Ptr", 0, "Ptr*", &bitmap)
                DllCall("gdiplus\GdipGetImageGraphicsContext", "Ptr", bitmap, "Ptr*", &graphics)
                DllCall("gdiplus\GdipGraphicsClear", "Ptr", graphics, "UInt", 0xFFCC2020)
                DllCall("gdiplus\GdipDeleteGraphics", "Ptr", graphics)
                clsid := Buffer(16)
                DllCall("ole32\CLSIDFromString", "Str", "{557CF406-1A04-11D3-9A73-0000F81EF32E}", "Ptr", clsid)   ; PNG encoder
                DllCall("gdiplus\GdipSaveImageToFile", "Ptr", bitmap, "WStr", wide, "Ptr", clsid, "Ptr", 0)
                DllCall("gdiplus\GdipDisposeImage", "Ptr", bitmap)
                ok("wide image saved", FileExist(wide))
                corner := (hIcon) => (hIcon && (pixels := IconCache.IconPixels(hIcon))) ? NumGet(pixels, 3, "UChar") : -1   ; alpha of the top-left pixel
                middle := (hIcon) => (hIcon && (pixels := IconCache.IconPixels(hIcon))) ? NumGet(pixels, ((IconCache.Size // 2) * IconCache.Size + IconCache.Size // 2) * 4 + 3, "UChar") : -1
                for name, bytes in Map("gdiplus", 1 << 30, "shell", 0) {    ; "shell": every file goes through the shell's thumbnails first
                    IconCache.ShellThumbBytes := bytes
                    fit := IconCache._FromImage(wide, false), fill := IconCache._FromImage(wide, true)
                    ok(name " fit icon", fit)
                    ok(name " fill icon", fill)
                    eq(name " fit corner transparent", corner(fit), 0)
                    eq(name " fit middle opaque", middle(fit), 255)
                    eq(name " fill corner covered", corner(fill), 255)   ; solid up to the edge: no half-transparent frame from scaling
                    for hIcon in [fit, fill]
                        if hIcon
                            DllCall("DestroyIcon", "Ptr", hIcon)
                }
                IconCache.ShellThumbBytes := saved[2]
                hbm := 0                                                    ; Windows has a thumbnail handler for PNG: the shell path itself gives an image
                image := IconCache._ShellThumbnail(wide, 128, &hbm)
                ok("shell thumbnail", image && hbm)
                if image
                    DllCall("gdiplus\GdipDisposeImage", "Ptr", image)
                if hbm
                    DllCall("DeleteObject", "Ptr", hbm)
            }
            ; a file that can't be read as an image: the file's own icon instead of none
            FileAppend("not an image", root "\broken.png")
            eq("broken image", IconCache._FromImage(root "\broken.png", true), 0)
            fallback := IconCache._LoadRaw("thumbfill:" root "\broken.png")
            ok("broken image falls back to the file icon", fallback)
            if fallback
                DllCall("DestroyIcon", "Ptr", fallback)
        } finally {
            options["FillThumbnails"] := saved[1], IconCache.ShellThumbBytes := saved[2]
            try DirDelete(root, true)
        }
    }

    static ClipboardKinds() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardKinds." n, a, e)
        ok := (n, v) => TestRunner.True("ClipboardKinds." n, v)
        options := AppSettings.Feature("Clipboard")
        saved := [ClipboardProvider.File, ClipboardProvider.Folder, ClipboardProvider.Entries, options["Persist"], options["MaxImages"], ProviderRegistry.Providers]
        root := A_Temp "\ALTRun-test-clip-kinds"
        try DirDelete(root, true)
        DirCreate(root "\Clipboard")
        ClipboardProvider.File := root "\ClipboardHistory.json", ClipboardProvider.Folder := root "\Clipboard"
        options["Persist"] := 1
        ProviderRegistry.Providers := [ClipboardProvider]
        ClipboardProvider.Entries := []

        ; files: several files in one entry; copying the same files again only moves it to the top
        ClipboardProvider.Add("some text", "notepad.exe")
        ClipboardProvider.AddFiles(["C:\Reports\a.xlsx", "C:\Reports\b.docx"], "explorer.exe")
        ClipboardProvider.Add("C:\Reports\a.xlsx`r`nC:\Reports\b.docx", "")  ; the same text is another entry
        ClipboardProvider.AddFiles(["C:\Reports\a.xlsx", "C:\Reports\b.docx"], "explorer.exe")
        eq("files dedupe", ClipboardProvider.Entries.Length, 3)
        eq("files newest", ClipboardProvider.TypeOf(ClipboardProvider.Entries[1]), "files")
        items := ClipboardProvider.Search(SearchQuery("clip b.docx"))
        eq("files search", items.Length, 2)
        item := items[1], item.Provider := "Clipboard"
        eq("files title", item.Title, "a.xlsx, b.docx")
        eq("files subtitle", item.Subtitle, I18n.T("Clipboard.FilesSubtitle", ClipboardProvider._FormatTime(item.Source["Time"]), "explorer.exe", 2))
        eq("files kind", item.Kind, "text")
        actions := ResultActions.ListFor(item)
        eq("files first action", actions[1].Title, I18n.T("Clipboard.PasteFiles"))
        eq("files first hint", actions[1].Subtitle, "Enter")
        eq("files copy no enter", actions[2].Subtitle, "")
        ok("files add all", ResultActions.CanEdit(item))
        ClipboardProvider.AddFiles([A_WinDir], "explorer.exe")               ; one folder: like a file search result
        single := ClipboardProvider.Search(SearchQuery("clip"))[1]
        eq("single kind", single.Kind, "folder")
        eq("single arg", single.Arg, A_WinDir)
        ; on an offline server: listed without asking it (Windows waits some 20 s), told apart by the name
        kinds := "", started := A_TickCount
        for onServer in ["\\192.0.2.1\share\report.docx", "\\192.0.2.1\share\26. Main Street (A)"] {
            item := ClipboardProvider._ToItem(Map("Type", "files", "Files", [onServer], "Text", onServer, "Time", "20261201010102", "App", "explorer.exe"), "", 1)
            item.Provider := "Clipboard", ResultActions.ListFor(item)
            kinds .= item.Kind " " item.Icon "|"
            recent := ResultItem("r", "", {Kind: item.Kind, Arg: onServer})   ; as in the recent items: also its content types
            ResultActions.ListFor(recent), kinds .= ContentTypes.ForResult(recent).Types[1] "|"
        }
        eq("offline server: kinds", kinds, "file \\192.0.2.1\share\report.docx|File|folder folder:|Folder|")
        ok("offline server: no waiting", A_TickCount - started < 1000)
        eq("text at 1", ClipboardProvider.TextAt(1), "C:\Reports\a.xlsx`r`nC:\Reports\b.docx")
        eq("text at 2", ClipboardProvider.TextAt(2), "some text")
        eq("text at 3", ClipboardProvider.TextAt(3), "")

        ; images: identical images are kept once; over MaxImages the oldest is removed
        FileAppend("image-one", root "\Clipboard\one.png")
        FileAppend("image-two", root "\Clipboard\two.png")
        FileAppend("image-one", root "\Clipboard\dup.png")
        ClipboardProvider.AddImageFile("one.png", 800, 600, "mspaint.exe")
        ClipboardProvider.AddImageFile("two.png", 800, 600, "mspaint.exe")
        ClipboardProvider.AddImageFile("dup.png", 800, 600, "mspaint.exe")
        ok("image dup deleted", !FileExist(root "\Clipboard\dup.png"))
        eq("image dup moved", ClipboardProvider.Entries[1]["Image"], "one.png")
        imageItem := ClipboardProvider.Search(SearchQuery("clip 800"))[1], imageItem.Provider := "Clipboard"
        eq("image title", imageItem.Title, I18n.T("Clipboard.Image", 800, 600))
        eq("image kind", imageItem.Kind, "file")
        eq("image arg", imageItem.Arg, root "\Clipboard\one.png")
        eq("image thumbnail", imageItem.Icon, "thumbfill:" root "\Clipboard\one.png")
        eq("image search word", ClipboardProvider.Search(SearchQuery("clip image")).Length, 2)
        ok("image not editable", !ResultActions.CanEdit(imageItem))
        ok("image deletable", ResultActions.CanDelete(imageItem))
        eq("image first action", ResultActions.ListFor(imageItem)[1].Title, I18n.T("Clipboard.PasteImage"))
        options["MaxImages"] := 1
        ClipboardProvider._Trim()
        imageCount := 0
        for entry in ClipboardProvider.Entries
            imageCount += ClipboardProvider.TypeOf(entry) = "image"
        eq("max images", imageCount, 1)

        ; save and read back; image files not in the history are deleted
        ClipboardProvider.Save()
        ok("orphan png deleted", !FileExist(root "\Clipboard\two.png"))
        ok("kept png", FileExist(root "\Clipboard\one.png"))
        before := ClipboardProvider.Entries.Length
        ClipboardProvider.Entries := []
        ClipboardProvider._Load()
        eq("reload count", ClipboardProvider.Entries.Length, before)
        eq("reload image", ClipboardProvider.Entries[1]["Image"], "one.png")
        eq("reload image width", ClipboardProvider.Entries[1]["Width"], 800)
        eq("reload folder", ClipboardProvider.Entries[2]["Files"][1], A_WinDir)
        eq("reload files text", ClipboardProvider.Entries[3]["Text"], "C:\Reports\a.xlsx`r`nC:\Reports\b.docx")
        ClipboardProvider.DeleteItem(imageItem)                              ; the old object is gone: nothing deleted
        eq("delete stale", ClipboardProvider.Entries.Length, before)
        ClipboardProvider.RemoveEntry(ClipboardProvider.Entries[1])
        eq("delete image", ClipboardProvider.TypeOf(ClipboardProvider.Entries[1]), "files")
        FileDelete(root "\Clipboard\one.png")                               ; the image file is gone: skipped when read back
        ClipboardProvider.Entries.InsertAt(1, Map("Type", "image", "Image", "one.png", "Width", 1, "Height", 1, "Text", "", "Time", A_Now, "App", ""))
        ClipboardProvider.Save(), ClipboardProvider._Load()
        eq("missing image skipped", ClipboardProvider.TypeOf(ClipboardProvider.Entries[1]), "files")

        ; Double Ctrl+C: the same text copied a second time is appended to the previous entry
        ClipboardProvider.Entries := []
        ClipboardProvider.Add("first part", "")
        ClipboardProvider.Add("second part", "")
        eq("merge different text", ClipboardProvider._Merge("other", ""), false)
        ok("merge", ClipboardProvider._Merge("second part", ""))
        eq("merge count", ClipboardProvider.Entries.Length, 1)
        eq("merge text", ClipboardProvider.Entries[1]["Text"], "first part`r`nsecond part")
        eq("merge clipboard", A_Clipboard, "first part`r`nsecond part")
        ClipboardProvider.AddFiles(["C:\x.txt"], "")
        eq("merge needs text", ClipboardProvider._Merge("C:\x.txt", ""), false)

        ; Files (CF_HDROP) and images (bitmaps) put on the clipboard and read back
        ClipboardData.Borrow(3000)
        ok("set files", ClipboardData.SetFiles([A_WinDir "\win.ini", A_WinDir "\System32"]))
        ok("has files", ClipboardData.HasFiles())
        clipFiles := ClipboardData.Files()
        eq("files count", clipFiles.Length, 2)
        eq("files path", clipFiles.Length ? clipFiles[1] : "", A_WinDir "\win.ini")
        sample := A_ScriptDir "\..\docs\images\screenshots\clipboard.png"
        if FileExist(sample) {
            ok("set image", ClipboardData.SetImage(sample))
            ok("has image", ClipboardData.HasImage())
            size := ClipboardData.SaveImage(root "\out.png")
            ok("save image", IsObject(size) && FileExist(root "\out.png"))
            ok("thumbnail icon", IconCache._FromImage(root "\out.png"))
            if IsObject(size) {
                width := 0, height := 0, bitmap := 0
                DllCall("gdiplus\GdipCreateBitmapFromFile", "WStr", sample, "Ptr*", &bitmap)
                DllCall("gdiplus\GdipGetImageWidth", "Ptr", bitmap, "UInt*", &width)
                DllCall("gdiplus\GdipGetImageHeight", "Ptr", bitmap, "UInt*", &height)
                DllCall("gdiplus\GdipDisposeImage", "Ptr", bitmap)
                eq("image size", size.Width "x" size.Height, width "x" height)
            }
        }
        A_Clipboard := ""

        ClipboardProvider.File := saved[1], ClipboardProvider.Folder := saved[2], ClipboardProvider.Entries := saved[3]
        options["Persist"] := saved[4], options["MaxImages"] := saved[5], ProviderRegistry.Providers := saved[6]
        try DirDelete(root, true)
    }

    static FileIndex() {
        eq := (n, a, e) => TestRunner.Equal("FileIndex." n, a, e)
        FileIndex.SetEntries(["C:\Docs\Project Atlas", "C:\Docs\Project Atlas\Atlas Plan.dwg", "C:\Docs\notes.txt", "C:\Docs\Status Report.pdf"], [1, 0, 0, 0])
        found := FileIndex.Search("atlas", 10)
        eq("count", found.Length, 2)
        eq("prefix first", found[1].Path, "C:\Docs\Project Atlas\Atlas Plan.dwg")
        eq("narrowed", FileIndex.Search("atlas p", 10).Length, 1)
        eq("new search", FileIndex.Search("rep", 10)[1].Path, "C:\Docs\Status Report.pdf")
        TestRunner.True("FileIndex.word start >= 70", FileIndex.ScoreName("atlas", "project atlas") >= 70)
        eq("no match", FileIndex.ScoreName("xyz", "notes.txt"), 0)
        FileIndex.SetEntries([])
    }

    ; The packed index (FileIndex.Entries): names, folders and paths come back as added; Find scores like ScoreName; the cache file round-trips
    static FileIndexPacked() {
        eq := (n, a, e) => TestRunner.Equal("FileIndexPacked." n, a, e)
        ; Find == ScoreName on every name, for matches close together, far apart (the stride doubles) and at the very end
        data := FileIndex.Entries()
        Loop 3000
            data.Add("C:\Big", (Mod(A_Index, 1000) = 0 ? "far " : Mod(A_Index, 3) = 0 ? "near " : "x ") A_Index ".txt", false)
        data.Seal()
        for needle in ["near", "far", "3000.txt", "x 1", "zzz"] {
            scores := Map(), matches := [], expected := "", got := ""
            data.Find(needle, scores, matches)
            Loop data.Count
                if (score := FileIndex.ScoreName(needle, StrLower(data.NameAt(A_Index))))
                    expected .= A_Index "=" score " "
            for index in matches
                got .= index "=" scores[index] " "
            eq("find all, like ScoreName: " needle, got, expected)
        }
        paths := ["C:\Docs\Project Atlas", "C:\Docs\Project Atlas\Atlas Plan.DWG", "D:\notes.txt", "C:\Docs\Status Report (atlas).pdf"
            , "C:\Docs\atlas", "C:\Docs\测试 Atlas.docx", "C:\Docs\atlasatlas.txt"]
        FileIndex.SetEntries(paths, [1, 0, 0, 0, 1, 0, 0])
        data := FileIndex.Data
        eq("count", FileIndex.Count, 7)
        back := ""
        Loop data.Count
            back .= data.PathAt(A_Index) "|" data.IsFolderAt(A_Index) ";"
        eq("paths, case and folders kept", back, "C:\Docs\Project Atlas|1;C:\Docs\Project Atlas\Atlas Plan.DWG|0;D:\notes.txt|0;C:\Docs\Status Report (atlas).pdf|0;"
            . "C:\Docs\atlas|1;C:\Docs\测试 Atlas.docx|0;C:\Docs\atlasatlas.txt|0;")
        eq("each folder once", data.Dirs.Length, 3)
        for needle in ["atlas", "a", "plan.dwg", "notes.txt", "(", "测试", "xyz", "atlasatlas.txt"] {
            scores := Map(), matches := []
            data.Find(needle, scores, matches)
            expected := "", found := ""
            Loop data.Count
                if (score := FileIndex.ScoreName(needle, StrLower(data.NameAt(A_Index))))
                    expected .= A_Index "=" score " "
            for index in matches
                found .= index "=" scores[index] " "
            eq("Find scores like ScoreName: " needle, found, expected)
        }
        eq("an entry once (two matches in the name)", FileIndex.Search("atlas", 10).Length, 6)
        eq("extension filter", FileIndex.Search("atlas", 10, false, Map("dwg", true))[1].Path, "C:\Docs\Project Atlas\Atlas Plan.DWG")
        eq("folders only", FileIndex.Search("atlas", 10, true).Length, 2)
        savedFile := FileIndex.File, savedOld := FileIndex.OldFiles
        FileIndex.File := A_Temp "\ALTRunPackedIndex.bin", FileIndex.OldFiles := [A_Temp "\ALTRunPackedIndex.txt", A_Temp "\ALTRunPackedIndex.json"]
        try {
            FileIndex._SaveCache()
            FileIndex.SetEntries([])
            for oldFile in FileIndex.OldFiles
                FileAppend("ALTRun file index 2`n", oldFile)
            eq("cache read", FileIndex._LoadCache(), true)
            again := ""
            Loop FileIndex.Count
                again .= FileIndex.Data.PathAt(A_Index) "|" FileIndex.Data.IsFolderAt(A_Index) ";"
            eq("cache round trip", again, back)
            eq("cache round trip: each folder once", FileIndex.Data.Dirs.Length, 3)
            eq("cache round trip: search", FileIndex.Search("atlas", 10).Length "|" FileIndex.Search("plan.dwg", 10)[1].Path, "6|C:\Docs\Project Atlas\Atlas Plan.DWG")
            eq("cache round trip: pinyin initials", FileIndex.Initials.Count "|" FileIndex.Initials[6] "|" (FileIndex._initialsFor == FileIndex.Data), "1|cs atlas.docx|1")
            eq("old caches deleted", FileExist(FileIndex.OldFiles[1]) FileExist(FileIndex.OldFiles[2]), "")
            whole := FileRead(FileIndex.File, "RAW")
            cut := FileOpen(FileIndex.File, "w"), cut.RawWrite(whole, whole.Size - 2), cut.Close()
            eq("a cache cut short isn't read", FileIndex._LoadCache(), false)
            FileDelete(FileIndex.File), FileAppend("ALTRun file index 2`nD`tC:\Docs`n1`tatlas.txt`n", FileIndex.File)
            eq("a cache in another format isn't read", FileIndex._LoadCache(), false)
            FileIndex.SetEntries([])
            FileIndex._SaveCache()
            eq("an empty index round-trips", FileIndex._LoadCache() "|" FileIndex.Count "|" FileIndex.Data.Dirs.Length, "1|0|0")
        } finally {
            try FileDelete(FileIndex.File)
            for oldFile in FileIndex.OldFiles
                try FileDelete(oldFile)
            FileIndex.File := savedFile, FileIndex.OldFiles := savedOld
        }
        FileIndex.SetEntries([])
        eq("empty index", FileIndex.Search("atlas", 10).Length, 0)
    }

    ; Watching the indexed folders: which changes need a rescan, rescanning after changes, writing the cache after the scan when idle
    static FileIndexWatch() {
        eq := (n, a, e) => TestRunner.Equal("FileIndexWatch." n, a, e)
        roots := ["C:\Users\me\Desktop", "D:\Docs"]
        changed := (fullPath, exclude := "") => FileIndex.IsWatchedChange(fullPath, roots, 2, exclude, "D:\ALTRun")
        eq("file in root", changed("C:\Users\me\Desktop\Plan.dwg"), true)
        eq("second level", changed("D:\Docs\Tower\Plan.pdf"), true)
        eq("deeper than the scan", changed("D:\Docs\Tower\Old\Plan.pdf"), false)
        eq("outside the roots", changed("C:\Users\me\Downloads\a.zip"), false)
        eq("similar root name", changed("D:\Docs2\a.txt"), false)
        eq("download in progress", changed("C:\Users\me\Desktop\setup.exe.crdownload"), false)
        eq("office lock file", changed("D:\Docs\~$Report.docx"), false)
        eq("temp file", changed("D:\Docs\~WRL0001.tmp"), false)
        eq("libreoffice lock", changed("D:\Docs\.~lock.Report.odt#"), false)
        eq("excluded", changed("D:\Docs\node_modules", "i)\\node_modules(\\|$)"), false)
        ; the default exclusions: code repositories, virtual environments, development tool caches (whole folders, case-insensitive); names that are only similar are scanned as usual
        exclude := AppSettings.Defaults()["Features"]["FileSearch"]["ScopeExclude"]
        for folder in ["node_modules", ".git", ".SVN", ".hg", "__pycache__", ".venv", "venv", ".tox", ".cache", ".idea", ".vs", "$RECYCLE.BIN"]
            eq("default exclude " folder, RegExMatch("D:\Docs\Tool\" folder "\x.txt", exclude) > 0, true)
        for folder in ["venvs", "my.venv", "cache", "Visual Studio", ".vscode", "github", "idea"]
            eq("default keeps " folder, RegExMatch("D:\Docs\" folder "\x.txt", exclude), 0)
        eq("own folder", FileIndex.IsWatchedChange("D:\Docs\ALTRun\Data\FileIndex.txt", roots, 3, "", "D:\Docs\ALTRun"), false)
        ; a ScopeExclude that isn't a valid regex (edited by hand) is ignored instead of failing every scan step
        eq("valid exclude used", FileIndex._Exclude(Map("ScopeExclude", exclude)), exclude)
        eq("bad exclude ignored", FileIndex._Exclude(Map("ScopeExclude", "i)\\(node_modules")), "")

        root := A_Temp "\ALTRunFileIndexWatch"
        try DirDelete(root, true)
        DirCreate(root)
        FileAppend("", root "\Old Plan.dwg")
        options := AppSettings.Feature("FileSearch")
        saved := {Folders: options["ScopeFolders"], Everything: options["UseEverything"], File: FileIndex.File
            , Data: FileIndex.Data, Initials: FileIndex.Initials, InitialsFor: FileIndex._initialsFor
            , Quiet: FileIndex.WatchQuietMs, Gap: FileIndex.WatchMinGapMs, Idle: FileIndex.SaveIdleMs
            , Log: [Logger.Enabled, Logger.File, Logger.Immediate]}
        options["ScopeFolders"] := [root], options["UseEverything"] := 0
        FileIndex.File := A_Temp "\ALTRunFileIndexWatch.txt"
        try FileDelete(FileIndex.File)
        FileIndex.WatchQuietMs := 0, FileIndex.WatchMinGapMs := 0, FileIndex.SaveIdleMs := 999999999   ; not written automatically; the test writes it itself
        waitScan() {
            Loop 100 {
                if !FileIndex.Scanning
                    break
                Sleep(20)
            }
        }
        try {
            FileIndex.StartWatching()
            eq("watching", FileIndex._watcher.Count, 1)
            Logger.Enabled := true, Logger.Immediate := true, Logger.File := A_Temp "\ALTRunFileIndexWatch.log"
            try FileDelete(Logger.File)
            FileIndex.Rebuild(), waitScan()
            eq("scanned", FileIndex.Count, 1)
            ; one summary line when the scan ends (a line per run filled the log with hundreds on a network folder, 2026-12-10)
            Logger.Flush()
            logText := FileExist(Logger.File) ? FileRead(Logger.File, "UTF-8") : ""
            eq("scan summary", RegExMatch(logText, "FileIndex: 1 entries, scanned in [\d.]+ s \(\d+ runs, \d+ of them 50 ms or more\)") > 0, true)
            eq("runs counted", FileIndex._slices >= 1 && FileIndex._longest > 0, true)
            Logger.Enabled := saved.Log[1], Logger.File := saved.Log[2], Logger.Immediate := saved.Log[3]
            eq("save waits for idle", FileIndex._savePending && !FileExist(FileIndex.File), true)
            FileIndex.SavePending()
            eq("saved on demand", !FileIndex._savePending && FileExist(FileIndex.File) != "", true)
            FileIndex._PollWatches()
            eq("no change, no scan", FileIndex.Scanning, false)
            FileAppend("x", root "\Old Plan.dwg")                         ; modified files: the index only has paths, no rescan needed
            FileAppend("", root "\Report.docx.crdownload")                ; temporary files don't count either
            Sleep(300)
            FileIndex._PollWatches()
            eq("edit and temp file ignored", FileIndex.Scanning || FileIndex._changedAt != 0, false)
            FileAppend("", root "\New Plan.dwg")
            Sleep(300)
            FileIndex._PollWatches()
            eq("new file rescans", FileIndex.Scanning || FileIndex.Count = 3, true)
            waitScan()
            eq("new file indexed", FileIndex.Count, 3)               ; including .crdownload (scanning doesn't skip it, it just doesn't trigger)
            FileIndex.WatchMinGapMs := 600000
            FileDelete(root "\New Plan.dwg")
            Sleep(300)
            FileIndex._PollWatches()
            eq("minimum gap", FileIndex.Scanning = false && FileIndex._changedAt != 0, true)
            FileIndex.StopWatching()
            eq("stopped", FileIndex._watcher, "")
        } finally {
            FileIndex.StopWatching()
            waitScan()
            if (FileIndex._saveTimer != "")
                SetTimer(FileIndex._saveTimer, 0)
            FileIndex._savePending := false, FileIndex._changedAt := 0, FileIndex._lastScan := 0
            options["ScopeFolders"] := saved.Folders, options["UseEverything"] := saved.Everything
            FileIndex.File := saved.File
            FileIndex.Data := saved.Data, FileIndex.Initials := saved.Initials, FileIndex._initialsFor := saved.InitialsFor
            FileIndex.WatchQuietMs := saved.Quiet, FileIndex.WatchMinGapMs := saved.Gap, FileIndex.SaveIdleMs := saved.Idle
            Logger.Enabled := saved.Log[1], Logger.File := saved.Log[2], Logger.Immediate := saved.Log[3]
            try FileDelete(A_Temp "\ALTRunFileIndexWatch.txt")
            try FileDelete(A_Temp "\ALTRunFileIndexWatch.log")
            try DirDelete(root, true)
        }
    }

    ; File type filters: doc report / cad plan (as in Listary)
    static FileTypes() {
        eq := (n, a, e) => TestRunner.Equal("FileTypes." n, a, e)
        options := AppSettings.Feature("FileSearch")
        savedEverything := options["UseEverything"]
        options["UseEverything"] := 0                                       ; the test uses the built-in index
        parsed := FileSearchProvider.ParseTypeFilter(" Doc = doc, .DOCX;pdf  *.doc ")
        eq("parse keyword", parsed.Keyword, "doc")
        eq("parse everything", parsed.Everything, "ext:doc;docx;pdf")
        eq("parse invalid", FileSearchProvider.ParseTypeFilter("no equals sign"), "")
        eq("parse empty list", FileSearchProvider.ParseTypeFilter("x = , `;"), "")
        keywords := ""
        for filter in FileSearchProvider.TypeFilters()
            keywords .= filter.Keyword " "
        eq("default keywords", keywords, "doc pic video audio zip exe cad ")
        FileIndex.SetEntries(["C:\P\Tower Plan.dwg", "C:\P\Tower Plan.pdf", "C:\P\Tower photo.jpg", "C:\P\Tower"], [0, 0, 0, 1])
        titles(results) {
            list := ""
            for item in results
                if (item.Kind = "file" || item.Kind = "folder")
                    list .= item.Title "|"
            return RTrim(list, "|")
        }
        eq("cad", titles(FileSearchProvider.Search(SearchQuery("cad tower"))), "Tower Plan.dwg")
        eq("doc", titles(FileSearchProvider.Search(SearchQuery("doc tower"))), "Tower Plan.pdf")
        eq("pic", titles(FileSearchProvider.Search(SearchQuery("pic tower"))), "Tower photo.jpg")
        eq("exclusive", FileSearchProvider.Search(SearchQuery("cad tower"))[1].Exclusive, true)
        eq("file mode", titles(ProviderRegistry.SearchOnly(FileSearchProvider, "cad tower")), "Tower Plan.dwg")
        eq("file mode plain", titles(ProviderRegistry.SearchOnly(FileSearchProvider, "tower")), "Tower|Tower Plan.dwg|Tower Plan.pdf|Tower photo.jpg")
        hint := FileSearchProvider.Search(SearchQuery("cad"))
        eq("keyword alone hint", hint.Length, 1)
        eq("keyword alone hint score", hint[1].Score = ResultItem.KeywordHintScore && !hint[1].Exclusive, true)
        eq("hint lists extensions", InStr(hint[1].Title, "dwg dxf") ? 1 : 0, 1)
        eq("not a keyword", FileSearchProvider.Search(SearchQuery("cadence")).Length, 0)
        eq("everything prefix", FileSearchProvider._ScopePrefix(parsed), "ext:doc;docx;pdf ")
        eq("everything folder prefix", FileSearchProvider._ScopePrefix(true), "folder:")
        ; Ctrl+F / "Search in Everything" (#566): the words typed and the keyword's scope
        scoped(text) => (term := FileSearchProvider.TypedScope(text, &scope)) "|" (IsObject(scope) ? scope.Keyword : scope)
        eq("typed: plain", scoped(" tower plan "), "tower plan|0")
        eq("typed: quote", scoped("'tower"), "tower|0")
        eq("typed: file keyword", scoped("find tower"), "tower|0")
        eq("typed: folder keyword", scoped("folder tower"), "tower|1")
        eq("typed: type filter", scoped("cad tower"), "tower|cad")
        eq("typed: keyword without space", scoped("cad"), "cad|0")
        eq("typed: recent keyword", scoped("recent tower"), "tower|0")
        found := FileSearchProvider.Search(SearchQuery("cad tower"))
        action := (found.Length && found[1].Actions.Length) ? found[1].Actions[found[1].Actions.Length] : ""
        eq("result action: the fallback search with the scope", IsObject(action) ? action.Subtitle "|" (InStr(action.Title, "tower") > 0) "|" IsObject(action.OnRun) : "", "Ctrl+F|1|1")
        options["TypeFilters"].Push("dwgonly = dwg")                        ; a changed setting applies at once
        eq("settings change", titles(FileSearchProvider.Search(SearchQuery("dwgonly tower"))), "Tower Plan.dwg")
        options["TypeFilters"].Pop()
        options["UseEverything"] := savedEverything
        FileIndex.SetEntries([])
    }

    ; "recent report": Windows' recent files and folders (shortcuts in the Recent folder), newest first, without Everything
    static RecentFiles() {
        eq := (n, a, e) => TestRunner.Equal("RecentFiles." n, a, e)
        root := A_Temp "\ALTRun-test-recentfiles"
        try DirDelete(root, true)
        DirCreate(root "\Recent"), DirCreate(root "\Projects\Tower"), DirCreate(root "\Docs")
        longPath := Buffer(2048)                                            ; A_Temp may be an 8.3 path; shortcuts give the long one
        if DllCall("GetLongPathNameW", "Str", root, "Ptr", longPath, "UInt", 1024)
            root := StrGet(longPath)
        recent := root "\Recent"
        link := (target, name, time) => (FileCreateShortcut(target, recent "\" name ".lnk"), FileSetTime(time, recent "\" name ".lnk"))
        FileAppend("x", root "\Docs\Report 2026.pdf"), FileAppend("x", root "\Docs\notes.txt")
        link(root "\Docs\Report 2026.pdf", "Report 2026.pdf", "20260301000000")
        link(root "\Docs\notes.txt", "notes.txt", "20260201000000")
        link(root "\Projects\Tower", "Tower", "20260101000000")
        link(root "\Docs\Report 2026.pdf", "Report copy", "20251201000000")   ; the same target twice: listed once
        link(root "\Docs\Gone.docx", "Gone.docx", "20260401000000")           ; deleted: left out
        FileAppend("not a shortcut", recent "\Broken.lnk"), FileSetTime("20260501000000", recent "\Broken.lnk")
        FileAppend("x", recent "\desktop.ini")                             ; not a shortcut
        saved := [WindowsRecent.Dir, WindowsRecent.CacheMs]
        WindowsRecent.Dir := recent, WindowsRecent.CacheMs := 0
        options := AppSettings.Feature("FileSearch")
        try {
            items := WindowsRecent.Items(300)
            names := ""
            for item in items
                names .= item.Name (item.IsFolder ? "/" : "") ";"
            eq("newest first, once, existing only", names, "Report 2026.pdf;notes.txt;Tower/;")
            eq("target path", items.Length ? items[1].Path : "", root "\Docs\Report 2026.pdf")
            eq("newest shortcuts only", WindowsRecent.Items(2).Length, 0)   ; Broken and Gone are the two newest
            listed := FileSearchProvider.RecentResults("", options, true)
            eq("recent + space: newest", listed.Length "|" listed[1].Title "|" listed[1].Subtitle "|" listed[1].Arg, "3|Report 2026.pdf|" root "\Docs|" root "\Docs\Report 2026.pdf")
            eq("folder kind and Tab", listed[3].Kind "|" listed[3].AutoComplete, "folder|" root "\Projects\Tower\")
            eq("exclusive", listed[1].Exclusive, true)
            found := FileSearchProvider.RecentResults("rep", options, true)
            eq("filtered", found.Length "|" found[1].Title, "1|Report 2026.pdf")
            none := FileSearchProvider.RecentResults("zzz", options, true)
            eq("nothing found", none.Length "|" none[1].Valid "|" none[1].Title, "1|0|" I18n.T("Files.RecentNone"))
            hint := FileSearchProvider.RecentResults("", options, false)
            eq("keyword only: a hint", hint.Length "|" hint[1].Valid "|" hint[1].Score "|" hint[1].Subtitle, "1|0|" ResultItem.KeywordHintScore "|recent ...")
            results := FileSearchProvider.Search(SearchQuery("recent note"))
            eq("through Search", results.Length ? results[1].Title : "", "notes.txt")
            eq("file search mode", FileSearchProvider.SearchOnly("recent tower")[1].Title, "Tower")
            eq("default keyword", AppSettings.Defaults()["Features"]["FileSearch"]["RecentKeywords"][1], "recent")
            FileSetTime("20260601000000", recent "\notes.txt.lnk")             ; opened again: moves to the top
            eq("reopened moves up", WindowsRecent.Items(300)[1].Name, "notes.txt")
            eq("quick switch folders", FileManagers.RecentFolders(10, recent).Length, 2)
        } finally {
            WindowsRecent.Dir := saved[1], WindowsRecent.CacheMs := saved[2]
            try DirDelete(root, true)
        }
    }

    ; "recent": folders left in Total Commander (FolderHistory, RecentFileManager), with or without Windows' recent items
    static RecentFolders() {
        eq := (n, a, e) => TestRunner.Equal("RecentFolders." n, a, e)
        FolderHistoryText(list) {
            text := ""
            for entry in list
                text .= entry.Path ";"
            return text
        }
        eq("defaults", AppSettings.Defaults()["Features"]["FileSearch"]["RecentWindows"] AppSettings.Defaults()["Features"]["FileSearch"]["RecentFileManager"], "10")
        eq("Total Commander setting", FolderHistory.IsTotalCmdSetting("%OneDrive%\Apps\TotalCMD64\TOTALCMD64.exe /O /T /S")
            FolderHistory.IsTotalCmdSetting('"C:\My Apps\TC\totalcmd.exe" /O') FolderHistory.IsTotalCmdSetting("explorer.exe")
            FolderHistory.IsTotalCmdSetting("") FolderHistory.IsTotalCmdSetting("C:\Tools\doublecmd.exe -C -T"), "11000")
        ; why TC can't be asked: a dialog (main window disabled), a caret, a capture, a menu, the focus in another window of its own; TC
        ; behind (no focus or active window in its thread) can be asked
        main := Gui(), box := main.AddEdit("w100")
        state := (focus, extra := "", active := main.Hwnd) => {Flags: 0, Active: active, Focus: focus, Capture: extra = "capture" ? box.Hwnd : 0
            , Caret: extra = "caret" ? box.Hwnd : 0, MenuOrMove: extra = "menu"}
        eq("can ask: nothing in progress", FolderHistory.BusyReason(main.Hwnd, state(main.Hwnd), true) "|" FolderHistory.BusyReason(main.Hwnd, state(box.Hwnd), true)
            "|" FolderHistory.BusyReason(main.Hwnd, state(0), true) "|" FolderHistory.BusyReason(main.Hwnd, state(0, , 0), true), "|||")
        eq("can't ask: busy", FolderHistory.BusyReason(main.Hwnd, state(main.Hwnd), false) "|" FolderHistory.BusyReason(main.Hwnd, state(box.Hwnd, "caret"), true)
            "|" FolderHistory.BusyReason(main.Hwnd, state(box.Hwnd, "capture"), true) "|" FolderHistory.BusyReason(main.Hwnd, state(main.Hwnd, "menu"), true)
            "|" FolderHistory.BusyReason(main.Hwnd, state(A_ScriptHwnd, , A_ScriptHwnd), true) "|" FolderHistory.BusyReason(main.Hwnd, "", true)
            "|" FolderHistory.BusyReason(main.Hwnd, state(0, "caret", 0), true), "dialog|caret|mouse|menu|other window|no info|caret")
        main.Destroy()
        eq("thread info has the caret", (info := Win.GuiThreadInfo(A_ScriptHwnd)) ? info.HasOwnProp("Caret") : "no info", true)
        eq("folder of an answer", FolderHistory.FolderOf("C:\") "|" FolderHistory.FolderOf("C:\Projects\") "|" FolderHistory.FolderOf("\\server\share\dir\")
            "|" FolderHistory.FolderOf("ftp://host/dir/") "|" FolderHistory.FolderOf("\\server\") "|" FolderHistory.FolderOf("C:\Data\archive.zip\inner"),
            "C:\|C:\Projects|\\server\share\dir|||C:\Data\archive.zip\inner")
        saved := [FolderHistory.Entries, FolderHistory._window, FolderHistory._panes, FolderHistory.askFn, FolderHistory.existsFn, FolderHistory.File
            , FolderHistory._dirty, FolderHistory._unread, FolderHistory._saveTimer, FolderHistory._pollTimer, FolderHistory.busyFn, FolderHistory._front, FolderHistory._busy, FolderHistory._asked]
        options := AppSettings.Feature("FileSearch"), savedOptions := [options["RecentWindows"], options["RecentFileManager"]]
        root := A_Temp "\ALTRun-test-recentfolders"
        try DirDelete(root, true)
        try {
            ; a panel that shows another folder left the one before; no answer changes nothing; FTP / an archive: the folder before is left
            FolderHistory.Entries := [], FolderHistory._saveTimer := "", FolderHistory._pollTimer := ""
            answers := Map("L", "C:\A\", "R", "D:\B\"), there := true
            FolderHistory.askFn := (hwnd, command) => answers[SubStr(command, 1, 1)]
            FolderHistory.existsFn := (hwnd) => there
            busy := "", FolderHistory.busyFn := (hwnd) => busy
            FolderHistory._window := 4242, FolderHistory._panes := Map()
            FolderHistory.Poll()
            eq("first look notes nothing", FolderHistory.Entries.Length, 0)
            answers["L"] := "C:\A\Sub\"
            FolderHistory.Poll()
            eq("another folder", FolderHistoryText(FolderHistory.Entries), "C:\A;")
            eq("source and time", FolderHistory.Entries[1].Source "|" StrLen(FolderHistory.Entries[1].Time), "Total Commander|14")
            answers["L"] := ""
            FolderHistory.Poll()
            eq("no answer", FolderHistoryText(FolderHistory.Entries), "C:\A;")
            answers["L"] := "ftp://host/dir/"
            FolderHistory.Poll()
            eq("not a folder on a disk", FolderHistoryText(FolderHistory.Entries), "C:\A\Sub;C:\A;")
            answers["L"] := "C:\A\"
            FolderHistory.Poll()
            eq("back from FTP", FolderHistoryText(FolderHistory.Entries), "C:\A\Sub;C:\A;")
            answers["L"] := "c:\a\sub\"
            FolderHistory.Poll()
            eq("left again: to the top, once, case ignored", FolderHistoryText(FolderHistory.Entries), "C:\A;C:\A\Sub;")
            answers["R"] := "D:\B\"
            FolderHistory.Poll()
            eq("same folder: nothing", FolderHistory.Entries.Length, 2)
            ; TC busy (renaming in place, a dialog, a menu...): not asked, the reason counted; the folder changed meanwhile is noted when it can be asked
            asked := 0, savedAsk := FolderHistory.askFn
            FolderHistory.askFn := (hwnd, command) => (asked += 1, answers[SubStr(command, 1, 1)])
            busy := "caret", answers["R"] := "D:\B\Inner\", FolderHistory._busy := Map()
            FolderHistory.Poll(), FolderHistory.Poll()
            eq("busy: not asked", asked "|" FolderHistory.Entries.Length "|" FolderHistory._busy.Get("caret", 0), "0|2|2")
            busy := ""
            FolderHistory.Poll()
            eq("free again: the change noted", asked "|" FolderHistoryText(FolderHistory.Entries), "2|D:\B;C:\A;C:\A\Sub;")
            answers["R"] := "D:\B\", FolderHistory.Poll(), FolderHistory.Entries.RemoveAt(1, 2)   ; back as before for the steps below
            ; TC goes behind: asked once more then, not again for the windows in front after it
            FolderHistory._front := true, asked := 0, answers["L"] := "C:\A\Sub2\"
            FolderHistory.Front(A_ScriptHwnd)
            eq("behind: asked once, kept", asked "|" FolderHistory._window "|" FolderHistory._front "|" FolderHistoryText(FolderHistory.Entries), "2|4242|0|c:\a\sub;C:\A;")
            FolderHistory.Front(A_ScriptHwnd)
            eq("still behind: not asked", asked, 2)
            answers["L"] := "c:\a\sub\", FolderHistory._panes["L"] := "c:\a\sub", FolderHistory.Entries.RemoveAt(1)
            eq("log counters reset", FolderHistory._asked "|" FolderHistory._busy.Count, "0|0")
            FolderHistory.askFn := savedAsk
            there := false
            FolderHistory.Front(A_ScriptHwnd)                               ; TC closed: its last folders are left
            eq("closed: its folders left", FolderHistoryText(FolderHistory.Entries) "|" FolderHistory._window, "D:\B;c:\a\sub;C:\A;|0")
            eq("dirty", FolderHistory._dirty, true)
            FolderHistory.Entries := []
            Loop 35
                FolderHistory.Add("C:\F" A_Index)
            eq("at most Limit, newest first", FolderHistory.Entries.Length "|" FolderHistory.Entries[1].Path "|" FolderHistory.Entries[30].Path, "30|C:\F35|C:\F6")
            ; the file: only usable entries, each folder once; saved and read back
            parsed := FolderHistory.Parse('{"Folders": [{"Path": "C:\\X\\", "Time": "20261201101500", "Source": "Total Commander"}, {"Path": "c:\\x", "Time": "20261130000000"},'
                . ' {"Path": "ftp://a", "Time": "20261130000000"}, {"Path": "D:\\Y", "Time": "2026"}, {"Path": ["D:\\Z"], "Time": "20261130000000"}, "text",'
                . ' {"Path": "E:", "Time": 20261129000000}]}')
            eq("parse", FolderHistoryText(parsed) "|" parsed[1].Source "|" parsed[2].Source "|" parsed[2].Time, "C:\X;E:\;|Total Commander||20261129000000")
            eq("damaged file", FolderHistory.Parse("{not json").Length "|" FolderHistory.Parse('{"Folders": 5}').Length "|" FolderHistory.Parse("[]").Length, "0|0|0")
            DirCreate(root "\Projects\Tower"), DirCreate(root "\Docs")
            FolderHistory.File := root "\FolderHistory.json", FolderHistory.Entries := []
            FolderHistory.Add(root "\Docs", "Total Commander", "20261201080000")
            FolderHistory.Add(root "\Projects\Tower", "Total Commander", "20261201090000")
            FolderHistory.Add(root "\Gone", "Total Commander", "20261201100000")
            FolderHistory.Save()
            eq("saved", FolderHistory._dirty "|" (FileExist(FolderHistory.File) != ""), "0|1")
            FolderHistory._Load()
            eq("read back", FolderHistoryText(FolderHistory.Entries) "|" FolderHistory.Entries[1].Time, root "\Gone;" root "\Projects\Tower;" root "\Docs;|20261201100000")
            ; a file that couldn't be read at start-up: read again before saving, its folders after this run's
            FolderHistory.Entries := [], FolderHistory._unread := true
            FolderHistory.Add("C:\New", "Total Commander", "20261202000000")
            FolderHistory.Save()
            FolderHistory._Load()
            eq("unread file kept", FolderHistoryText(FolderHistory.Entries), "C:\New;" root "\Gone;" root "\Projects\Tower;" root "\Docs;")
            ; recent items: deleted local folders left out; merged with Windows' recent items by time, each path once
            FolderHistory.Entries := []
            FolderHistory.Add(root "\Docs", "Total Commander", "20261201080000")
            FolderHistory.Add(root "\Gone", "Total Commander", "20261201085000")
            FolderHistory.Add(root "\Projects\Tower", "Total Commander", "20261201090000")
            items := FolderHistory.Items()
            eq("items", items.Length "|" items[1].Name "|" items[1].IsFolder "|" items[2].Name, "2|Tower|1|Docs")
            windows := [{Path: "C:\W1", Name: "W1", IsFolder: false, Time: "20261201095000"}, {Path: root "\Docs", Name: "Docs", IsFolder: true, Time: "20261201085500"}
                , {Path: "C:\W2", Name: "W2", IsFolder: false, Time: "20261101000000"}]
            merged := FileSearchProvider.RecentItems(windows, items)
            eq("merged by time", FolderHistoryText(merged), "C:\W1;" root "\Projects\Tower;" root "\Docs;C:\W2;")
            eq("in both: the newer time, where it was left", merged[3].Time "|" merged[3].Source, "20261201085500|Total Commander")
            eq("only one source", FolderHistoryText(FileSearchProvider.RecentItems([], items)) FolderHistoryText(FileSearchProvider.RecentItems(windows, [])),
                root "\Projects\Tower;" root "\Docs;C:\W1;" root "\Docs;C:\W2;")
            ; the check boxes: Windows' items off, the file manager's on; both off
            options["RecentWindows"] := 0, options["RecentFileManager"] := 1
            listed := FileSearchProvider.RecentResults("", options, true)
            eq("file manager only", listed.Length "|" listed[1].Title "|" listed[1].Kind "|" listed[1].Arg, "2|Tower|folder|" root "\Projects\Tower")
            eq("subtitle: when and where", listed[1].Subtitle, I18n.T("Files.RecentLeft", FileSearchProvider.RecentTime("20261201090000"), "Total Commander") " · " root "\Projects")
            eq("filtered", FileSearchProvider.RecentResults("doc", options, true)[1].Title, "Docs")
            eq("ordered: no bonus for how often opened", listed[1].Ordered listed[2].Ordered, "11")
            options["RecentFileManager"] := 0
            off := FileSearchProvider.RecentResults("", options, true)
            eq("no source", off.Length "|" off[1].Valid "|" off[1].Title, "1|0|" I18n.T("Files.RecentOff"))
            eq("hint still shown", FileSearchProvider.RecentResults("", options, false)[1].Subtitle, "recent ...")
            eq("time today / before", FileSearchProvider.RecentTime(FormatTime(, "yyyyMMdd") "143200") "|" FileSearchProvider.RecentTime("20251231235900"), "14:32|2025-12-31 23:59")
        } finally {
            FolderHistory.Entries := saved[1], FolderHistory._window := saved[2], FolderHistory._panes := saved[3], FolderHistory.askFn := saved[4]
            FolderHistory.existsFn := saved[5], FolderHistory.File := saved[6], FolderHistory._dirty := saved[7], FolderHistory._unread := saved[8]
            FolderHistory._saveTimer := saved[9], FolderHistory._pollTimer := saved[10], FolderHistory.busyFn := saved[11]
            FolderHistory._front := saved[12], FolderHistory._busy := saved[13], FolderHistory._asked := saved[14]
            options["RecentWindows"] := savedOptions[1], options["RecentFileManager"] := savedOptions[2]
            try DirDelete(root, true)
        }
    }

    ; File-only search (space / ' first): up to Features.FileSearch.MaxResults + the fallback row, not the general 50 (#515)
    static ResultLimit() {
        eq := (n, a, e) => TestRunner.Equal("ResultLimit." n, a, e)
        options := AppSettings.Feature("FileSearch"), saved := options["MaxResults"]
        try {
            files := [], mixed := []
            Loop 3
                files.Push(ResultItem("f" A_Index, "", {Exclusive: true, Provider: FileSearchProvider.Id}))
            mixed.Push(ResultItem("f", "", {Exclusive: true, Provider: FileSearchProvider.Id}), ResultItem("c", "", {Exclusive: true, Provider: "Clipboard"}))
            options["MaxResults"] := 200
            eq("file search", ProviderRegistry.ResultLimit(files), 201)
            eq("other exclusive", ProviderRegistry.ResultLimit(mixed), ProviderRegistry.MaxResults)
            eq("not exclusive", ProviderRegistry.ResultLimit([ResultItem("a", "", {Provider: FileSearchProvider.Id})]), ProviderRegistry.MaxResults)
            eq("empty", ProviderRegistry.ResultLimit([]), ProviderRegistry.MaxResults)
            options["MaxResults"] := 30
            eq("smaller setting keeps 50", ProviderRegistry.ResultLimit(files), ProviderRegistry.MaxResults)
        } finally
            options["MaxResults"] := saved
    }

    ; With many commands: results only for the top MaxResults (counting the learned bonus); typing on only searches the previous results
    static CommandSearchScale() {
        eq := (n, a, e) => TestRunner.Equal("CommandSearchScale." n, a, e)
        saved := AppSettings.Data["CustomCommands"]
        savedPicks := Knowledge.Picks, savedQueryPicks := Knowledge.QueryPicks, savedHistory := Knowledge.History
        Knowledge.Picks := Map(), Knowledge.QueryPicks := Map(), Knowledge.History := []
        commands := []
        Loop 120
            commands.Push(Map("Title", "Note " A_Index, "Type", "Folder", "Target", "C:\Work\Folder " A_Index, "Arguments", "", "Keyword", ""))
        rare := Map("Title", "Annual Report", "Type", "File", "Target", "C:\Work\annual.pdf", "Arguments", "", "Keyword", "")
        commands.Push(rare)
        AppSettings.Data["CustomCommands"] := commands
        titles(text) {
            list := ""
            for item in ProviderRegistry.SortByScore(CustomCommandProvider.Search(SearchQuery(text)))
                list .= item.Title "|"
            return RTrim(list, "|")
        }
        results := CustomCommandProvider.Search(SearchQuery("n"))
        eq("capped at MaxResults", results.Length, ProviderRegistry.MaxResults)
        found := false
        for item in results
            found := found || (item.Title = "Annual Report")
        eq("weak match not in top without learning", found, false)
        ; an often chosen command: the learned bonus brings it into the top MaxResults
        Knowledge.Record("n", CustomCommandProvider._Uid(rare))
        Knowledge.Record("n", CustomCommandProvider._Uid(rare))
        found := false
        for item in CustomCommandProvider.Search(SearchQuery("n"))
            found := found || (item.Title = "Annual Report")
        eq("learned pick kept", found, true)

        ; typing on only searches the previous results, with the same result as searching from scratch
        CustomCommandProvider._ResetNarrowing()
        full := titles("note 11")
        titles("not"), titles("note"), titles("note ")
        eq("narrowed equals full search", titles("note 11"), full)
        eq("narrowed result", full, "Note 11|Note 110|Note 111|Note 112|Note 113|Note 114|Note 115|Note 116|Note 117|Note 118|Note 119")
        ; after a command changes, all commands are searched again
        titles("rep")
        commands[5]["Title"] := "Report Folder"
        CustomCommandProvider._ResetNarrowing()
        eq("edited command found", InStr(titles("repo"), "Report Folder") > 0, true)
        ; adding / deleting commands (a different count) searches again too
        titles("zzz")
        commands.Push(Map("Title", "zzz top", "Type", "Folder", "Target", "C:\z", "Arguments", "", "Keyword", ""))
        eq("added command found", titles("zzz t"), "zzz top")

        AppSettings.Data["CustomCommands"] := saved
        Knowledge.Picks := savedPicks, Knowledge.QueryPicks := savedQueryPicks, Knowledge.History := savedHistory
        if (Knowledge._saveTimer != "")
            SetTimer(Knowledge._saveTimer, 0)                               ; don't run the disk write Record() scheduled
        CustomCommandProvider._ResetNarrowing()

        ; Icons on network locations don't read the disk: UNC paths use the generic folder / extension icons
        ; Cache limit: only the most recently used stay (fake icons with handle 0, so DestroyIcon isn't called)
        savedIcons := IconCache._icons, savedUsed := IconCache._used
        IconCache._icons := Map("a", 0, "b", 0, "c", 0, "d", 0), IconCache._used := Map("a", 5, "b", 1, "c", 9, "d", 3)
        IconCache.Trim(2)
        keys := ""
        for key in IconCache._icons
            keys .= key
        eq("trim keeps newest", keys, "ac")
        eq("trim used map", IconCache._used.Count, 2)
        IconCache._icons := savedIcons, IconCache._used := savedUsed
        eq("remote unc", Path.IsRemote("\\server\share\P1001"), true)
        eq("remote local", Path.IsRemote("C:\Windows"), false)
        eq("remote folder key", IconCache._CacheKey("\\server\share\P1001 - Riverside Park"), "folder:")
        eq("remote folder slash", IconCache._CacheKey("\\server\share\P1001\"), "folder:")
        eq("remote file key", IconCache._CacheKey("\\server\share\Report.PDF"), "ext:.pdf")
        eq("remote exe key", IconCache._CacheKey("\\server\share\tool.exe"), "ext:.exe")
        ; a folder with a dot in its name has no "extension" (it used to get a blank icon)
        eq("remote dotted folder", IconCache._CacheKey("\\server\Proposals\2025\26. 18 Sample Road (A)"), "folder:")
        eq("remote dotted folder slash", IconCache._CacheKey("\\server\share\10.P1002-Riverside\"), "folder:")
        eq("local dotted folder", IconCache._CacheKey("C:\Projects\26. 18 Sample Road (A)"), "c:\projects\26. 18 sample road (a)")
        eq("extension", Path.Extension("C:\a\Report.PDF"), "PDF")
        eq("extension with spaces", Path.Extension("C:\a\26. 18 New Road"), "")
        eq("extension appref-ms", Path.Extension("C:\a\App.appref-ms"), "appref-ms")
        eq("extension 7z", Path.Extension("C:\a\backup.7z"), "7z")
        eq("extension sldprt", Path.Extension("C:\a\Beam.SLDPRT"), "SLDPRT")
        eq("extension digits only", Path.Extension("C:\a\Design.2019"), "")
        eq("folder command icon remote", CustomCommandProvider._FolderIcon("\\server\share\26. 18 Sample Road (A)"), "folder:")
        ; normal folders use the generic icon; those with desktop.ini (a custom icon) and drive roots use their own
        iconRoot := A_Temp "\ALTRun-folder-icon-test"
        try DirDelete(iconRoot, true)

        ; Computing search keys after start-up: broken entries are skipped without affecting the rest
        saved := AppSettings.CustomCommands
        AppSettings.Data["CustomCommands"] := ["not a map", Map("Title", "No target"), Map("Title", "Warm Test Folder", "Type", "Folder", "Target", "C:\"), Map("Title", "记事本", "Target", "notepad.exe")]
        warmed := true
        try CustomCommandProvider.Warm()
        catch
            warmed := false
        eq("warm skips bad entries", warmed, true)
        eq("warm then search", CustomCommandProvider.Search(SearchQuery("jsb")).Length, 1)
        AppSettings.Data["CustomCommands"] := saved
        CustomCommandProvider._ResetNarrowing()
        DirCreate(iconRoot "\Plain 26. 18 Road")
        DirCreate(iconRoot "\Custom")
        FileAppend("[.ShellClassInfo]`n", iconRoot "\Custom\desktop.ini")
        eq("folder command icon local", CustomCommandProvider._FolderIcon(iconRoot "\Plain 26. 18 Road"), "folder:")
        eq("folder icon drive root", CustomCommandProvider._FolderIcon("C:\"), "C:\")
        ; no disk access while searching: the generic icon first, its own only after desktop.ini was checked in the background
        eq("folder icon with desktop.ini, not probed yet", CustomCommandProvider._FolderIcon(iconRoot "\Custom"), "folder:")
        IconCache._ProbeQueued()
        eq("folder icon with desktop.ini, after probe", CustomCommandProvider._FolderIcon(iconRoot "\Custom"), iconRoot "\Custom")
        ; handling the queue is interrupted by another round (the background timer) that already handled the rest: skipped, no "Item has no value"
        savedProbe := IconCache.GetOwnPropDesc("_ProbeFolder"), savedProbes := IconCache._folderProbes
        IconCache._folderProbes := Map("X:\probe-a", true, "X:\probe-b", true, "X:\probe-c", true)
        IconCache.DefineProp("_ProbeFolder", {Call: (this, folder) => (IconCache._folderProbes.Clear(), "folder:")})
        interrupted := true
        try IconCache._ProbeQueued()
        catch
            interrupted := false
        IconCache.DefineProp("_ProbeFolder", savedProbe), IconCache._folderProbes := savedProbes
        eq("probe queue emptied by another run", interrupted, true)
        eq("folder icon probe now (warm-up)", IconCache.FolderIcon(iconRoot "\Plain 26. 18 Road", true), "folder:")
        try DirDelete(iconRoot, true)
        eq("remote load spec", IconCache._LoadSpec("\\server\share\Report.pdf", "ext:.pdf"), "ext:.pdf")
        eq("local exe key", IconCache._CacheKey("C:\Tools\app.exe"), "c:\tools\app.exe")
        eq("local load spec", IconCache._LoadSpec("C:\Tools\app.exe", "c:\tools\app.exe"), "C:\Tools\app.exe")
    }

    ; Placeholders that won't work (the Commands page's Status column): {selection}, {query} that gets no text, other {word}s
    static PlaceholderProblems() {
        eq := (n, a, e) => TestRunner.Equal("PlaceholderProblems." n, a, e)
        kinds(command, hotkeys := "") {
            text := ""
            for each in CustomCommandProvider.PlaceholderProblems(command, IsObject(hotkeys) ? hotkeys : [])
                text .= each.Kind (each.HasOwnProp("Name") ? " " each.Name : "") "|"
            return text
        }
        cmd(target, arguments := "", keyword := "", extra*) {
            command := Map("Id", "pq7k2m4x", "Title", "t", "Type", "Command", "Target", target, "Arguments", arguments, "Keyword", keyword)
            Loop extra.Length // 2
                command[extra[A_Index * 2 - 1]] := extra[A_Index * 2]
            return command
        }
        hk(key) => Map("Key", key, "Action", "custom:pq7k2m4x", "SearchText", "", "WinTitle", "")
        eq("plain command", kinds(cmd("notepad.exe")), "")
        eq("query with a keyword", kinds(cmd("cmd.exe", "/k ping {query}", "ping")), "")
        eq("query with a content type", kinds(cmd("cmd.exe", "/k ping {query}", "", "ContentTypes", "IP")), "")
        eq("query with a hotkey", kinds(cmd("cmd.exe", "/k ping {query}"), [hk("^!p")]), "")
        eq("query with nothing", kinds(cmd("cmd.exe", "/k ping {query}")), "Query|")
        eq("query: any case, in the target", kinds(cmd("https://x.example.com/{Query}")), "Query|")
        eq("query: blank keyword", kinds(cmd("cmd.exe", "{query}", " , ")), "Query|")
        eq("query: hotkey without keys", kinds(cmd("cmd.exe", "{query}"), [hk(""), hk("~")]), "Query|")
        other := hk("^!o"), other["Action"] := "custom:zz9k2m4x"
        eq("query: another command's hotkey", kinds(cmd("cmd.exe", "{query}"), [other]), "Query|")
        eq("window placeholders", kinds(cmd("cmd.exe", "/c echo {hwnd} {PID}")), "")
        eq("selection", kinds(cmd("cmd.exe", "/c echo {selection}", "e")), "Selection|")
        eq("selection first", kinds(cmd("cmd.exe", "{date} {query} {Selection}")), "Selection|Query|Unknown {date}|")
        eq("unknown, each once", kinds(cmd("x.ahk", "{clipboard} {Enter} {clipboard}")), "Unknown {clipboard}|Unknown {Enter}|")
        eq("GUIDs and code aren't placeholders", kinds(cmd("shell:::{20D04FE0-3AEA-1069-A2D8-08002B30309D}", "-Command & { $_ } {} {1x}")), "")

        savedLang := I18n.Lang
        I18n.Init("en")
        try {
            status := (command, hotkeys := "") => CustomCommandProvider.PlaceholderStatus(command, IsObject(hotkeys) ? hotkeys : [])
            eq("status: none", status(cmd("notepad.exe")), "")
            eq("status: query", status(cmd("cmd.exe", "{query}")), "{query} empty")
            eq("status: selection first", status(cmd("cmd.exe", "{query} {selection}")), "Use {query}")
            eq("status: unknown", status(cmd("cmd.exe", "{date}", "d")), "Unknown {date}")
            warning := (command) => CustomCommandProvider.PlaceholderWarning(command, [])
            eq("warning: none", warning(cmd("notepad.exe")), "")
            eq("warning: each problem, the unknown ones together", warning(cmd("cmd.exe", "{query} {selection} {date} {Enter}"))
                , I18n.T("Cmd.Placeholder.Selection") "`n`n" I18n.T("Cmd.Placeholder.Query") "`n`n"
                . "Not a placeholder in commands: {date}, {Enter}. Only {query}, {query1} to {query9}, {hwnd} and {pid} are replaced; others are passed to the program as written.")
        } finally I18n.Init(savedLang)
    }

    ; {query|default} / {query|}: the same rules for custom commands and web searches (SearchQuery.PlaceholderDefault / FillPlaceholder)
    static QueryDefaults() {
        eq := (n, a, e) => TestRunner.Equal("QueryDefaults." n, a, e)
        eq("has: plain, default, empty, any case", SearchQuery.HasPlaceholder("a {query} b") SearchQuery.HasPlaceholder("{query|x}")
            . SearchQuery.HasPlaceholder("{query|}") SearchQuery.HasPlaceholder("{Query|X}") SearchQuery.HasPlaceholder("{querys} {query x}"), "11110")
        eq("default: written", SearchQuery.PlaceholderDefault("ping {query|127.0.0.1}", &value) "|" value, "1|127.0.0.1")
        eq("default: empty", SearchQuery.PlaceholderDefault("x {query|} y", &value) "|" value, "1|")
        eq("default: none", SearchQuery.PlaceholderDefault("x {query} y", &value) "|" value, "0|")
        eq("default: the first written", SearchQuery.PlaceholderDefault("{query} {query|a} {query|b}", &value) "|" value, "1|a")
        eq("fill: every form, any case, $ kept", SearchQuery.FillPlaceholder("{query}-{Query|a}-{query|}", "$1 \x"), "$1 \x-$1 \x-$1 \x")
        eq("plain: only {query|...} changed", SearchQuery.PlainPlaceholder("-c '{query|a b}' {query} {Query|}"), "-c '{query}' {query} {query}")
        eq("clipboard: any case", SearchQuery.IsClipboardDefault("Clipboard") && !SearchQuery.IsClipboardDefault("clip"), true)

        ; web search {query|}: "kw " opens it with nothing in place of {query}; "kw" still offers completion
        engine := Map("Id", "site", "Keyword", "bd", "Title", "Baidu", "Url", "https://www.baidu.com/s?wd={query|}")
        item := WebSearchProvider.ItemFor(engine, "")
        eq("web {query|}: runs empty", (item.Valid ? 1 : 0) "|" item.Arg "|" item.Title "|" item.AutoComplete, "1|https://www.baidu.com/s?wd=|" I18n.T("Web.Open", "Baidu") "|bd ")
        item := WebSearchProvider.ItemFor(engine, "", "bd", true)
        eq("web {query|}: keyword only completes", (item.Valid ? 1 : 0) "|" item.AutoComplete, "0|bd ")
        eq("web {query|}: typed", WebSearchProvider.ItemFor(engine, "a b").Arg, "https://www.baidu.com/s?wd=a%20b")
        eq("web: plain {query} still waits", WebSearchProvider.ItemFor(Map("Id", "x", "Keyword", "x", "Title", "X", "Url", "https://x.test/?q={query}"), "").Valid, false)

        saved := AppSettings.Data["CustomCommands"], savedClip := ClipboardAll()
        cmd(title, type, target, arguments, keyword) => Map("Id", RegExReplace(title, "\W"), "Title", title, "Type", type, "Target", target, "Arguments", arguments, "Keyword", keyword)
        AppSettings.Data["CustomCommands"] := [
            cmd("Ping Default", "Command", "cmd.exe", "/k ping {query|127.0.0.1}", "pd"),
            cmd("Everything", "File", "C:\Tools\Everything.exe", "-s {query|}", "ev"),
            cmd("Docs Site", "Url", "https://docs.example.com/search?q={query|start here}", "", "ds"),
            cmd("Clip Ping", "Command", "cmd.exe", "/k ping {query|clipboard}", "cp"),
            cmd("Clip Map", "Url", "https://maps.example.com/?q={query|Clipboard}", "", "cm"),
            cmd("Clip PS", "Command", "powershell.exe", "-NoProfile -Command `"Write-Output '{query|clipboard}'`"", "cps"),
            cmd("Notes Default", "Folder", "D:\Notes\{query|Inbox}", "", "")]
        CustomCommandProvider._ResetNarrowing()
        first(text) {
            items := CustomCommandProvider.Search(SearchQuery(text))
            return items.Length ? items[1] : ResultItem("none", "")
        }
        find(text, title) {
            for found in CustomCommandProvider.Search(SearchQuery(text))
                if (found.Title = title)
                    return found
            return ResultItem("none", "")
        }
        try {
            item := find("pd", "Ping Default")
            eq("keyword only: completion", (item.Valid ? 1 : 0) "|" item.AutoComplete "|" item.Title, "0|pd |Ping Default")
            item := first("pd ")
            eq("keyword and space: the default", (item.Valid ? 1 : 0) "|" item.Arguments "|" item.Title "|" item.Exclusive, "1|/k ping 127.0.0.1|Ping Default: 127.0.0.1|1")
            item := first("pd 10.0.0.1")
            eq("keyword and text: typed", item.Arguments "|" item.Title, "/k ping 10.0.0.1|Ping Default: 10.0.0.1")
            item := first("ev ")
            eq("{query|}: runs without it", (item.Valid ? 1 : 0) "|" item.Arguments "|" item.Title, "1|-s |Everything")
            item := find("ev", "Everything")
            eq("{query|}: keyword only completes", (item.Valid ? 1 : 0) "|" item.AutoComplete, "0|ev ")
            eq("{query|} typed", first("ev report.pdf").Arguments, "-s report.pdf")
            item := first("ds ")
            eq("url default: encoded", item.Arg "|" item.Title, "https://docs.example.com/search?q=start%20here|Docs Site: start here")
            item := find("notes", "Notes Default: Inbox")
            eq("no keyword, found by name: the default", (item.Valid ? 1 : 0) "|" item.Arg, "1|D:\Notes\Inbox")
            item := find("default", "Ping Default")
            eq("keyword, found by name: completion, as web searches", (item.Valid ? 1 : 0) "|" item.AutoComplete, "0|pd ")

            ; {query|clipboard}: the clipboard text, one line; outside URLs checked like a selection
            A_Clipboard := "  10.0.0.8`r`n "
            item := first("cp ")
            eq("clipboard: safe text", (item.Valid ? 1 : 0) "|" item.Arguments "|" item.Title, "1|/k ping 10.0.0.8|Clip Ping: 10.0.0.8")
            eq("clipboard: keyword only still completes", find("cp", "Clip Ping").Valid, false)
            A_Clipboard := "8.8.8.8 & del x"
            item := first("cp ")
            eq("clipboard: shell characters refused", (item.Valid ? 1 : 0) "|" item.Subtitle, "0|" I18n.T("Cmd.Clipboard.Refused.Shell", "&", "cmd"))
            eq("clipboard: typed text not checked (typed on purpose)", first("cp a & b").Arguments, "/k ping a & b")
            item := first("cm ")
            eq("clipboard url: encoded, not refused", (item.Valid ? 1 : 0) "|" item.Arg, "1|https://maps.example.com/?q=8.8.8.8%20%26%20del%20x")
            A_Clipboard := "it's (1)"
            item := first("cps ")
            eq("clipboard PowerShell in single quotes: quote doubled", (item.Valid ? 1 : 0) "|" item.Arguments, "1|-NoProfile -Command `"Write-Output 'it''s (1)'`"")
            A_Clipboard := "two `"quoted`" words"
            item := first("cp ")
            eq("clipboard: double quote refused", (item.Valid ? 1 : 0) "|" item.Subtitle, "0|" I18n.T("Cmd.Clipboard.Refused", '"'))
            A_Clipboard := ""
            item := first("cp ")
            eq("clipboard: empty", (item.Valid ? 1 : 0) "|" item.Subtitle "|" item.AutoComplete, "0|" I18n.T("Web.ClipboardEmpty") "|cp ")

            ; the editor's checks: a default fills {query}, the target with a placeholder isn't looked for on disk
            commands := AppSettings.Data["CustomCommands"]
            noKeyword := cmd("x", "Command", "cmd.exe", "/k ping {query|}", "")
            eq("problems: a default needs no keyword", CustomCommandProvider.PlaceholderProblems(noKeyword, []).Length, 0)
            noKeyword["Arguments"] := "/k ping {query}"
            eq("problems: plain {query} still reported", CustomCommandProvider.PlaceholderProblems(noKeyword, [])[1].Kind, "Query")
            eq("problems: {query|x} not unknown", CustomCommandProvider.PlaceholderProblems(cmd("x", "Command", "a.exe", "{query|x} {Query|}", "k"), []).Length, 0)
            eq("check target skipped", CustomCommandProvider.CheckTarget(commands[7]), "Skipped")
            eq("mailto keeps @ with a default", CustomCommandProvider.UrlTerm("mailto:{query|a@b.c}", "x@y.z"), "x@y.z")
            eq("PowerShell mode as {query}", SelectionActions.PowerShellMode(commands[6]) "|"
                . SelectionActions.PowerShellMode(cmd("p", "Command", "powershell.exe", "-File C:\a.ps1 {query|a b}", "")), "quoted|file")
        } finally {
            AppSettings.Data["CustomCommands"] := saved, A_Clipboard := savedClip
            CustomCommandProvider._ResetNarrowing()
        }
    }

    ; {query1} ... {query9}: the words of the typed text (or the selection), the highest number takes the rest (SearchQuery.SplitTerm / FillAll)
    static NumberedPlaceholders() {
        eq := (n, a, e) => TestRunner.Equal("NumberedPlaceholders." n, a, e)
        joined(parts) {
            text := ""
            for part in parts
                text .= (A_Index = 1 ? "" : "|") part
            return parts.Length ":" text
        }
        eq("has: 1-9, any case, with a default", SearchQuery.HasNumbered("a {query1} b") SearchQuery.HasNumbered("{Query9|x}")
            . SearchQuery.HasNumbered("{query0} {query10} {query} {query|x} {query1x}"), "110")
        eq("count: the highest", SearchQuery.NumberedCount("{query2} {query1|a} x {Query3}") "|" SearchQuery.NumberedCount("{query}"), "3|0")
        eq("split: the last takes the rest", joined(SearchQuery.SplitTerm("en zh hello world", 3)), "3:en|zh|hello world")
        eq("split: fewer words", joined(SearchQuery.SplitTerm("en", 3)), "3:en||")
        eq("split: nothing", joined(SearchQuery.SplitTerm("", 2)), "2:|")
        eq("split: quoted word", joined(SearchQuery.SplitTerm('"New York" 3 days', 2)), "2:New York|3 days")
        eq("split: empty quotes leave a word empty", joined(SearchQuery.SplitTerm('"" zh hi', 3)), "3:|zh|hi")
        eq("split: spaces and tabs between words", joined(SearchQuery.SplitTerm("  a  `t b  ", 2)), "2:a|b")
        eq("split: the rest as one quoted piece loses its quotes", joined(SearchQuery.SplitTerm('a "b c"', 2)), "2:a|b c")
        eq("split: the rest otherwise as typed", joined(SearchQuery.SplitTerm('a "b" c', 2)), '2:a|"b" c')
        eq("split: an unclosed quote is part of the word", joined(SearchQuery.SplitTerm('"open x y', 2)), '2:"open|x y')
        eq("split: one part is the whole text", joined(SearchQuery.SplitTerm("a b", 1)) "|" SearchQuery.SplitTerm("a b", 0).Length, "1:a b|0")
        eq("fill: words, a default, {query} whole", SearchQuery.FillAll("{query1}-{Query2|zh}-{query}", "en", ["en", ""], , &missing) "|" missing, "en-zh-en|0")
        eq("fill: a word without a default missing", SearchQuery.FillAll("{query1} {query2}", "x", ["x", ""], , &missing) "|" missing, "x |1")
        eq("fill: more numbers than parts", SearchQuery.FillAll("{query3|z}{query4}", "", [], , &missing) "|" missing, "z|1")
        eq("fill: typed text like a placeholder stays", SearchQuery.FillAll("{query} {query1} $1", "{query1} $0", ["{query1} $0"]), "{query1} $0 {query1} $0 $1")
        eq("fill: encode each value", SearchQuery.FillAll("q={query1}&t={query2|a b}", "x&y", ["x&y", ""], (value) => Url.Encode(value)), "q=x%26y&t=a%20b")

        saved := AppSettings.Data["CustomCommands"]
        cmd(title, type, target, arguments, keyword) => Map("Id", StrReplace(title, " "), "Title", title, "Type", type, "Target", target, "Arguments", arguments, "Keyword", keyword)
        AppSettings.Data["CustomCommands"] := [
            cmd("Translate", "Url", "https://translate.example.com/?sl={query1}&tl={query2|zh}&text={query3}", "", "tr"),
            cmd("Robocopy", "Command", "robocopy.exe", '"{query1}" "{query2}" /E', "rc"),
            cmd("Translate Default", "Url", "https://t.example.com/?sl={query1|auto}&tl={query2|en}", "", "td"),
            cmd("Mixed", "Command", "cmd.exe", "/k echo {query2}<{query1}> [{query}]", "mx"),
            cmd("Mail", "Url", "mailto:{query1}?subject={query2}", "", "ml"),
            cmd("Two Words", "Command", "cmd.exe", "/c copy {query1} {query2}", "")]
        CustomCommandProvider._ResetNarrowing()
        first(text) {
            items := CustomCommandProvider.Search(SearchQuery(text))
            return items.Length ? items[1] : ResultItem("none", "")
        }
        find(text, title) {
            for found in CustomCommandProvider.Search(SearchQuery(text))
                if (found.Title = title)
                    return found
            return ResultItem("none", "")
        }
        try {
            commands := AppSettings.Data["CustomCommands"]
            item := first("tr en ja hello world")
            eq("typed: the words, the last the rest, encoded", (item.Valid ? 1 : 0) "|" item.Arg "|" item.Title "|" item.Exclusive
                , "1|https://translate.example.com/?sl=en&tl=ja&text=hello%20world|Translate: en ja hello world|1")
            item := first('tr en "" bonjour')
            eq("typed: an empty word takes the default", item.Arg, "https://translate.example.com/?sl=en&tl=zh&text=bonjour")
            item := first("tr en")
            eq("too few words: Enter completes, says what to type", (item.Valid ? 1 : 0) "|" item.AutoComplete "|" item.Subtitle
                , "0|tr en |" I18n.T("Search.TypeAfter", "tr en") " · https://translate.example.com/?sl=en&tl=zh&text=")
            item := first("tr ")
            eq("nothing typed: as {query}", (item.Valid ? 1 : 0) "|" item.AutoComplete, "0|tr ")
            eq("quoted path with spaces", first('rc "D:\My Files" E:\Backup').Arguments, '"D:\My Files" "E:\Backup" /E')
            item := first("td ")
            eq("every word with a default: keyword and space runs", (item.Valid ? 1 : 0) "|" item.Arg "|" item.Title, "1|https://t.example.com/?sl=auto&tl=en|Translate Default")
            item := find("td", "Translate Default")
            eq("every word with a default: the keyword alone completes", (item.Valid ? 1 : 0) "|" item.AutoComplete, "0|td ")
            eq("every word with a default: one typed", first("td fr").Arg, "https://t.example.com/?sl=fr&tl=en")
            eq("with {query}: the whole text", first("mx a b c").Arguments, "/k echo b c<a> [a b c]")
            eq("typed placeholders stay", first("mx {query2} $1").Arguments, "/k echo $1<{query2}> [{query2} $1]")
            eq("mailto keeps @ in {query1}", first("ml x@y.z hi there").Arg, "mailto:x@y.z?subject=hi%20there")
            eq("takes query / default", CustomCommandProvider.TakesQuery(commands[1]) CustomCommandProvider.QueryDefault(commands[1])
                . CustomCommandProvider.QueryDefault(commands[3]) CustomCommandProvider.QueryDefault(cmd("x", "Url", "https://x.test/{query1|a}/{query}", "", "")), "1010")
            item := find("two", "Two Words")
            eq("no keyword, found by name: runs as {query} would, empty", (item.Valid ? 1 : 0) "|" item.Arguments, "1|/c copy  ")

            ; the editor's checks
            problems := (command) => CustomCommandProvider.PlaceholderProblems(command, [])
            eq("problems: no keyword, no default", problems(commands[6]).Length "|" problems(commands[6])[1].Kind, "1|Query")
            eq("problems: with a keyword, every word with a default, not unknown", problems(commands[1]).Length problems(commands[3]).Length
                . problems(cmd("x", "Command", "a.exe", "{query1|a} {Query2|}", "")).Length, "000")
            eq("problems: {query0} {query10} unknown", problems(cmd("x", "Command", "a.exe", "{query0} {query10}", "k")).Length, 2)
            eq("check target skipped", CustomCommandProvider.CheckTarget(cmd("x", "File", "C:\Tools\{query1}\a.exe", "", "k")), "Skipped")

            ; the selection panel: the selection's words, no row when there are too few
            eq("selection: too few words, no row", SelectionActions._CommandAction(commands[6], ContentTypes.Classify({Text: "one"})), "")
            eq("selection: its words", SelectionActions._CommandAction(commands[6], ContentTypes.Classify({Text: "D:\a E:\b"})).Arguments, "/c copy D:\a E:\b")
            eq("PowerShell: after -File text, in -Command code the strict checks", SelectionActions.PowerShellMode(cmd("p", "Command", "powershell.exe", "-File C:\a.ps1 {query1}", "")) "|"
                . SelectionActions.PowerShellMode(cmd("p", "Command", "powershell.exe", "-Command `"Write-Output '{query1}'`"", "")), "file|")
        } finally {
            AppSettings.Data["CustomCommands"] := saved
            CustomCommandProvider._ResetNarrowing()
        }
    }

    static CheckTargets() {
        eq := (n, a, e) => TestRunner.Equal("CheckTargets." n, a, e)
        dir := A_Temp "\ALTRunTest_CheckTargets"
        try DirDelete(dir, true)
        DirCreate(dir "\P1001 - Riverside Park")
        FileAppend("", dir "\summary.pdf")
        check(type, target, roots := "") => CustomCommandProvider.CheckTarget(Map("Title", "t", "Type", type, "Target", target), roots)
        eq("folder ok", check("Folder", dir "\P1001 - Riverside Park"), "OK")
        eq("folder renamed", check("Folder", dir "\P1001 - Riverside Park (old)"), "Missing")
        eq("folder trailing slash", check("Folder", dir "\P1001 - Riverside Park\"), "OK")
        eq("file ok", check("File", dir "\summary.pdf"), "OK")
        eq("quoted file", check("File", '"' dir '\summary.pdf"'), "OK")
        eq("file moved", check("File", dir "\summary-old.pdf"), "Missing")
        eq("file type pointing at folder", check("File", dir), "OK")
        eq("folder type pointing at file", check("Folder", dir "\summary.pdf"), "Missing")
        eq("runas prefix", check("File", "*RunAs " dir "\summary.pdf"), "OK")
        eq("builtin variable", check("Folder", "A_WinDir"), "OK")
        eq("program in PATH", check("Command", "cmd.exe"), "OK")
        eq("program without extension", check("Command", "cmd"), "OK")
        eq("unknown program", check("Command", "altrun-no-such-program-12345.exe"), "Missing")
        eq("empty target", check("File", ""), "Missing")
        eq("url skipped", check("Url", "https://github.com"), "Skipped")
        eq("shell location skipped", check("Folder", "shell:Downloads"), "Skipped")
        eq("clsid skipped", check("Folder", "::{20D04FE0-3AEA-1069-A2D8-08002B30309D}"), "Skipped")
        ; disconnected network drives: whether a drive is reachable is kept in roots, so it isn't waited for item by item
        offline := Map("Q:", false)
        eq("drive offline", check("Folder", "Q:\Demo\P1001", offline), "Unavailable")
        eq("unc offline", check("File", "\\server\share\a.pdf", Map("\\server\share", false)), "Unavailable")
        roots := Map()
        check("Folder", dir, roots)
        SplitPath(dir, , , , , &drive)
        eq("root remembered", roots.Has(drive) && roots[drive], true)
        try DirDelete(dir, true)
    }

    static CommandTargets() {
        eq := (n, a, e) => TestRunner.Equal("CommandTargets." n, a, e)
        saved := AppSettings.Data["CustomCommands"]
        AppSettings.Data["CustomCommands"] := [
            Map("Title", "Tower A, B, C", "Type", "Folder", "Target", "Q:\Demo\P1001 - Riverside Park", "Arguments", "", "Keyword", ""),
            Map("Title", "Riverside Report", "Type", "File", "Target", "Q:\Docs\summary.pdf", "Arguments", "", "Keyword", ""),
            Map("Title", "Check IP", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ipconfig", "Keyword", ""),
            Map("Title", "Drive Q", "Type", "Folder", "Target", "Q:\", "Arguments", "", "Keyword", "")]
        titles(text) {
            list := ""
            for item in ProviderRegistry.SortByScore(CustomCommandProvider.Search(SearchQuery(text)))
                list .= item.Title "|"
            return RTrim(list, "|")
        }
        eq("folder name", titles("1001"), "Tower A, B, C")
        eq("title first", titles("riverside"), "Riverside Report|Tower A, B, C")
        eq("file name without extension", titles("summary"), "Riverside Report")
        eq("extension not searched", titles("pdf"), "")
        eq("command target not searched", titles("cmd"), "")
        eq("drive root not a name", titles("q:"), "")

        ; {query}: "keyword text" replaces {query} in the target / arguments (encoded in URLs), only this command shown
        AppSettings.Data["CustomCommands"].Push(
            Map("Title", "Jira", "Type", "Url", "Target", "https://jira.example.com/browse/{query}", "Arguments", "", "Keyword", "jira"),
            Map("Title", "Ping Host", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ping {query}", "Keyword", "ping"),
            Map("Title", "Notes Folder", "Type", "Folder", "Target", "D:\Notes\{query}", "Arguments", "", "Keyword", ""))
        CustomCommandProvider._ResetNarrowing()
        items := CustomCommandProvider.Search(SearchQuery("jira ABC 12"))
        eq("query: only that command", items.Length, 1)
        eq("query: url encoded", items[1].Title "|" items[1].Arg "|" items[1].Exclusive, "Jira: ABC 12|https://jira.example.com/browse/ABC%2012|1")
        items := CustomCommandProvider.Search(SearchQuery("ping 10.0.0.1"))
        eq("query: arguments", items[1].Arg "|" items[1].Arguments, "cmd.exe|/k ping 10.0.0.1")
        items := CustomCommandProvider.Search(SearchQuery("ping 10.0.0.12"))   ; typing on: don't narrow down with the previous results
        eq("query: keep typing", items.Length "|" items[1].Arguments, "1|/k ping 10.0.0.12")
        item := ""
        for found in CustomCommandProvider.Search(SearchQuery("jir"))
            if (found.Title = "Jira")
                item := found
        eq("query: not typed yet -> complete keyword", IsObject(item) ? item.Valid "|" item.AutoComplete : "none", "0|jira ")
        for found in CustomCommandProvider.Search(SearchQuery("notes"))
            item := found
        eq("query: no keyword -> empty", item.Valid "|" item.Arg, "1|D:\Notes\")
        eq("query: path not checked", CustomCommandProvider.CheckTarget(AppSettings.Data["CustomCommands"][7]), "Skipped")
        AppSettings.Data["CustomCommands"] := saved
        CustomCommandProvider._ResetNarrowing()
    }

    static HiddenApps() {
        eq := (n, a, e) => TestRunner.Equal("HiddenApps." n, a, e)
        saved := ProviderRegistry.Providers
        ProviderRegistry.Providers := [ApplicationProvider]
        options := AppSettings.Feature("Applications")
        options["Hidden"] := []
        savedFile := AppSettings.File
        AppSettings.File := A_Temp "\ALTRunTest.json"                     ; deleting saves the settings: write to a temporary file
        ApplicationProvider.Apps := [
            Map("Title", "Notepad", "Target", "C:\Start Menu\Notepad.lnk", "Detail", "", "Search", ""),
            Map("Title", "Notepad++", "Target", "C:\Start Menu\Notepad++.lnk", "Detail", "", "Search", "")]
        titles() {
            list := ""
            for item in ApplicationProvider.Search(SearchQuery("notepad"))
                list .= item.Title "|"
            return RTrim(list, "|")
        }
        eq("before", titles(), "Notepad|Notepad++")
        item := ApplicationProvider.Search(SearchQuery("notepad++"))[1]
        item.Provider := "Applications"
        TestRunner.True("HiddenApps.can delete", ResultActions.CanDelete(item))
        TestRunner.True("HiddenApps.prompt", InStr(ResultActions.DeletePrompt(item), "Notepad++") && InStr(ResultActions.DeletePrompt(item), "uninstalled"))
        ResultActions.DeleteItem(item)
        eq("hidden", titles(), "Notepad")
        eq("saved in settings", options["Hidden"][1], "C:\Start Menu\Notepad++.lnk")
        ApplicationProvider.Apps := [
            Map("Title", "Notepad", "Target", "C:\Start Menu\Notepad.lnk", "Detail", "", "Search", ""),
            Map("Title", "Notepad++", "Target", "c:\start menu\NOTEPAD++.lnk", "Detail", "", "Search", "")]
        eq("stays hidden after rebuild", titles(), "Notepad")
        options["Hidden"] := []
        eq("restored", titles(), "Notepad|Notepad++")
        ApplicationProvider.Apps := []
        ProviderRegistry.Providers := saved
        AppSettings.File := savedFile
        try FileDelete(A_Temp "\ALTRunTest.json")
    }

    ; Broken shortcuts in an indexed folder: still indexed (without a target), the scan isn't interrupted (it once threw "linkTarget not assigned")
    static BrokenShortcut() {
        eq := (n, a, e) => TestRunner.Equal("BrokenShortcut." n, a, e)
        root := A_Temp "\ALTRunBrokenShortcut"
        try DirDelete(root, true)
        DirCreate(root)
        FileAppend("not a shortcut", root "\Broken.lnk")
        FileAppend("", root "\Editor.exe")
        options := AppSettings.Feature("Applications")
        saved := Map("Folders", options["Folders"], "StoreApps", options["StoreApps"])
        savedFile := ApplicationProvider.IndexFile, savedApps := ApplicationProvider.Apps
        options["Folders"] := [root], options["StoreApps"] := 0
        ApplicationProvider.IndexFile := A_Temp "\ALTRunBrokenShortcut.json"
        try {
            eq("count", ApplicationProvider.Rebuild(), 2)
            titles := ""
            for entry in ApplicationProvider.Apps
                titles .= entry["Title"] "|"
            eq("titles", titles, "Broken|Editor|")
        } finally {
            options["Folders"] := saved["Folders"], options["StoreApps"] := saved["StoreApps"]
            ApplicationProvider.IndexFile := savedFile, ApplicationProvider.Apps := savedApps
            try FileDelete(A_Temp "\ALTRunBrokenShortcut.json")
            try DirDelete(root, true)
        }
    }

    ; The index scan scope changed in Preferences: the cache expires after saving and is rescanned in the background after restarting
    static StaleIndexes() {
        eq := (n, a, e) => TestRunner.Equal("StaleIndexes." n, a, e)
        before := AppSettings.Defaults()
        stale(change) {
            after := PreferencesWindow.DeepCopy(before)
            change(after)
            result := PreferencesWindow.StaleIndexes(before, after)
            return result.Apps "/" result.Files
        }
        eq("nothing changed", stale((data) => 0), "0/0")
        eq("app depth", stale((data) => data["Features"]["Applications"]["Depth"] := 5), "1/0")
        eq("app folders", stale((data) => data["Features"]["Applications"]["Folders"].Push("D:\Tools")), "1/0")
        eq("app hidden list is not the scan range", stale((data) => data["Features"]["Applications"]["Hidden"].Push("x")), "0/0")
        eq("file exclude", stale((data) => data["Features"]["FileSearch"]["ScopeExclude"] := "i)temp"), "0/1")
        eq("file max entries", stale((data) => data["Features"]["FileSearch"]["MaxEntries"] := 1000), "0/1")
        eq("refresh interval is not the scan range", stale((data) => data["Features"]["FileSearch"]["RefreshMinutes"] := 30), "0/0")
        eq("environment variables: folders can use them", stale((data) => data["EnvironmentVariables"].Push(Map("Name", "P", "Value", "D:\P"))), "1/1")
        savedApp := ApplicationProvider.IndexFile, savedFile := FileIndex.File
        ApplicationProvider.IndexFile := A_Temp "\ALTRunStaleApp.json", FileIndex.File := A_Temp "\ALTRunStaleFile.json"
        try {
            for cacheFile in [ApplicationProvider.IndexFile, FileIndex.File] {
                try FileDelete(cacheFile)
                FileAppend("{}", cacheFile)
            }
            eq("fresh caches", ApplicationProvider._CacheExpired() || FileIndex._CacheExpired(), false)
            FileIndex._savePending := true
            ApplicationProvider.ExpireCache(), FileIndex.ExpireCache()
            eq("expired", ApplicationProvider._CacheExpired() && FileIndex._CacheExpired(), true)
            eq("pending save dropped", FileIndex._savePending, false)
            ApplicationProvider.ExpireCache()                               ; no error without a cache file either
        } finally {
            FileIndex._savePending := false
            try FileDelete(ApplicationProvider.IndexFile)
            try FileDelete(FileIndex.File)
            ApplicationProvider.IndexFile := savedApp, FileIndex.File := savedFile
        }
    }

    ; Store apps are listed through COM (shell:AppsFolder): they replace the previous ones, other apps are kept, Exclude applies.
    ; Wine has no Store apps: only checked that nothing else is lost
    static StoreAppsScan() {
        eq := (n, a, e) => TestRunner.Equal("StoreAppsScan." n, a, e)
        options := AppSettings.Feature("Applications"), savedExclude := options["Exclude"]
        savedFile := ApplicationProvider.IndexFile, savedApps := ApplicationProvider.Apps, savedScanned := ApplicationProvider._storeScanned
        ApplicationProvider.IndexFile := A_Temp "\ALTRunStoreAppsScan.json"
        normal := Map("Title", "Editor", "Target", "C:\Tools\Editor.exe", "Detail", "", "Search", "")
        old := Map("Title", "Old", "Target", "shell:AppsFolder\Old_1!App", "Detail", "", "Search", "")
        store() {
            list := []
            for entry in ApplicationProvider.Apps
                if (InStr(entry["Target"], "shell:AppsFolder\") = 1)
                    list.Push(entry)
            return list
        }
        try {
            ApplicationProvider.Apps := [normal, old]
            start := A_TickCount
            ApplicationProvider._ScanStoreApps()
            ms := A_TickCount - start
            eq("other apps kept", ApplicationProvider.Apps.Length && ApplicationProvider.Apps[1] == normal, true)
            if DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
                return
            apps := store()
            FileAppend("INFO StoreAppsScan: " apps.Length " store apps in " ms " ms`n", "*")
            eq("listed", apps.Length > 0, true)
            eq("previous replaced", InStr(JSON.Stringify(apps), "Old_1!App"), 0)
            good := true
            for entry in apps
                good := good && InStr(entry["Target"], "!") > 0 && entry["Title"] != ""
            eq("package!app targets with names", good, true)
            if !apps.Length
                return
            name := apps[1]["Title"]
            options["Exclude"] := "^\Q" name "\E$"
            ApplicationProvider._ScanStoreApps()
            excluded := true
            for entry in store()
                excluded := excluded && entry["Title"] != name
            eq("Exclude applies", excluded, true)
        } finally {
            options["Exclude"] := savedExclude
            ApplicationProvider.IndexFile := savedFile, ApplicationProvider.Apps := savedApps, ApplicationProvider._storeScanned := savedScanned
            try FileDelete(A_Temp "\ALTRunStoreAppsScan.json")
        }
    }

    static AppIndexRefresh() {
        eq := (n, a, e) => TestRunner.Equal("AppIndexRefresh." n, a, e)
        root := A_Temp "\ALTRunAppIndexTest"
        try DirDelete(root, true)
        for dir in ["", "\Office", "\Office\Tools", "\Office\Tools\More", "\Office\Tools\More\TooDeep", "\Games"]
            DirCreate(root dir)                                             ; created level by level (creating several levels at once hangs in Wine)
        for relative in ["\Editor.exe", "\Office\Writer.exe", "\Office\Uninstall Writer.exe", "\Office\Tools\Sheet.url"
                , "\Office\Tools\More\Draw.exe", "\Office\Tools\More\TooDeep\Hidden.exe", "\Games\Chess.exe", "\Games\notes.txt"]
            FileAppend("", root relative)
        options := AppSettings.Feature("Applications")
        saved := Map("Folders", options["Folders"], "StoreApps", options["StoreApps"])
        savedFile := ApplicationProvider.IndexFile, savedApps := ApplicationProvider.Apps
        options["Folders"] := [root], options["StoreApps"] := 0
        ApplicationProvider.IndexFile := A_Temp "\ALTRunAppIndexTest.json"
        try FileDelete(ApplicationProvider.IndexFile)
        titles() {
            list := ""
            for entry in ApplicationProvider.Apps
                list .= entry["Title"] "|"
            return RTrim(list, "|")
        }
        expected := "Chess|Draw|Editor|Sheet|Writer"                       ; Hidden at depth 4, Uninstall in Exclude and txt files are left out

        eq("no cache = expired", ApplicationProvider._CacheExpired(), true)
        eq("manual count", ApplicationProvider.Rebuild(), 5)
        eq("manual", titles(), expected)
        eq("fresh cache", ApplicationProvider._CacheExpired(), false)
        FileSetTime(DateAdd(A_Now, -(ApplicationProvider.FallbackMinutes + 1), "Minutes"), ApplicationProvider.IndexFile, "M")
        eq("older than the fallback interval", ApplicationProvider._CacheExpired(), true)

        ApplicationProvider.Apps := []
        job := ApplicationProvider._NewJob(), steps := 1
        while !ApplicationProvider._Step(job, -1)                          ; -1: stops after each folder scanned and goes on next time
            steps++
        eq("background in steps", steps > 5, true)
        eq("not replaced while scanning", titles(), "")
        ApplicationProvider._Finish(job, false)
        eq("background", titles(), expected)
        eq("bad Exclude ignored", ApplicationProvider._Exclude(Map("Exclude", "(uninstall")), "")
        eq("valid Exclude used", ApplicationProvider._Exclude(Map("Exclude", "i)uninstall")), "i)uninstall")
        for folders in [[root, root "\Office"], [root "\office\", root]] {  ; a listed folder inside another (Programs in the Start menu, #673)
            options["Folders"] := folders                                   ; scanned once, from its own depth: Hidden is 3 below Office
            eq("nested folder " A_Index, ApplicationProvider.Rebuild() " " titles(), "6 Chess|Draw|Editor|Hidden|Sheet|Writer")
            job := ApplicationProvider._NewJob(), scanned := 0
            while !ApplicationProvider._Step(job, -1)                      ; root and Games, then Office, Tools, More, TooDeep (9 if Office were scanned twice)
                scanned++
            eq("nested folder scanned once " A_Index, scanned, 6)
            if (scanned != 6) {                                             ; diagnostics: what the roots are and what Loop Files gives
                info := "roots"
                for r in job.Roots
                    info .= " [" r "]"
                Loop Files, root "\*", "D"
                    info .= " | [" A_LoopFileFullPath "] root: " job.IsRoot.Has(A_LoopFileFullPath)
                FileAppend("NOTE AppIndexRefresh: " info "`n", "*")
            }
        }
        options["Folders"] := [root, root]
        eq("same folder twice", ApplicationProvider._NewJob().Roots.Length, 1)
        options["Folders"] := [root]

        ; Watching folders: a new file rebuilds in the background (after a short quiet); the cache of a background rebuild is written when idle
        savedQuiet := ApplicationProvider.WatchQuietMs, savedGap := ApplicationProvider.WatchMinGapMs
        ApplicationProvider.WatchQuietMs := 0, ApplicationProvider.WatchMinGapMs := 0
        ApplicationProvider.StartWatching()
        eq("watching the folder", ApplicationProvider._watcher.Count, 1)
        eq("watch read pending", ApplicationProvider._watcher.Watches[1].Pending, true)
        ApplicationProvider._PollWatches()
        eq("no change, no rebuild", IsObject(ApplicationProvider._job), false)
        FileAppend("", root "\notes2.txt")                                  ; files that aren't applications: no rebuild
        Sleep(300)
        ApplicationProvider._PollWatches()
        eq("other file, no rebuild", IsObject(ApplicationProvider._job), false)
        FileAppend("", root "\Solitaire.exe")
        Sleep(300)
        ApplicationProvider._PollWatches()
        eq("new file starts a rebuild", IsObject(ApplicationProvider._job), true)
        job := ApplicationProvider._job
        ApplicationProvider._StopJob()
        if !DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr") {
            ApplicationProvider._lastBackground := 0                        ; changes in subfolders arrive too (most Start menu shortcuts are in subfolders; Wine doesn't support it)
            FileAppend("", root "\Games\Chess2.exe")
            Sleep(300)
            ApplicationProvider._PollWatches()
            eq("change in a subfolder starts a rebuild", IsObject(ApplicationProvider._job), true)
            ApplicationProvider._StopJob()
            job := ApplicationProvider._NewJob()
        }
        while !ApplicationProvider._Step(job, 0)
            continue
        modified := FileGetTime(ApplicationProvider.IndexFile, "M")
        ApplicationProvider._Finish(job, false)
        eq("new app found", InStr(titles(), "Solitaire") > 0, true)
        eq("background save waits", ApplicationProvider._savePending && FileGetTime(ApplicationProvider.IndexFile, "M") = modified, true)
        ApplicationProvider.SavePending()
        eq("saved", ApplicationProvider._savePending, false)
        ApplicationProvider.StopWatching()
        types := ApplicationProvider._TypesPattern(options)
        dotFolder := root "\Vendor.Office"
        DirCreate(dotFolder)
        eq("watch: folder with extension", ApplicationProvider.IsWatchedChange(dotFolder, types, "D:\ALTRun"), true)
        DirDelete(dotFolder)
        eq("watch: shortcut", ApplicationProvider.IsWatchedChange("C:\Start\Tool.lnk", types, "D:\ALTRun"), true)
        eq("watch: folder (no extension)", ApplicationProvider.IsWatchedChange("C:\Start\Vendor", types, "D:\ALTRun"), true)
        eq("watch: other file", ApplicationProvider.IsWatchedChange("C:\Desktop\Report.docx", types, "D:\ALTRun"), false)
        eq("watch: ALTRun's own folder", ApplicationProvider.IsWatchedChange("C:\Desktop\ALTRun\Data\AppIndex.json", types, "C:\Desktop\ALTRun"), false)
        eq("watch: ALTRun's own exe", ApplicationProvider.IsWatchedChange("C:\Desktop\ALTRun\ALTRun.exe", types, "C:\Desktop\ALTRun"), false)
        ApplicationProvider.WatchQuietMs := savedQuiet, ApplicationProvider.WatchMinGapMs := savedGap
        if (ApplicationProvider._saveTimer != "")
            SetTimer(ApplicationProvider._saveTimer, 0)

        for key, value in saved
            options[key] := value
        ApplicationProvider.IndexFile := savedFile, ApplicationProvider.Apps := savedApps
        try FileDelete(A_Temp "\ALTRunAppIndexTest.json")
        try DirDelete(root, true)
    }

    ; A folder watcher should reattach after a failure and safely end pending asynchronous I/O when closed
    static WatcherRecovery() {
        eq := (n, a, e) => TestRunner.Equal("WatcherRecovery." n, a, e)
        root := A_Temp "\ALTRunWatcherRecoveryTest"
        try DirDelete(root, true)
        DirCreate(root)
        watcher := ""
        try {
            watcher := FolderWatcher([root, root " missing"])
            eq("missing folder skipped", watcher.Count "|" watcher.Inside, "1|0")
            if !watcher.Count
                return
            watch := watcher.Watches[1]
            eq("initial read pending", watch.Pending, true)
            eq("nothing yet", watcher.Poll().Length, 0)

            ; a folder stopped after it failed to start waiting again: reopened when it is time, reports "*" (changes may have been missed meanwhile), then watched as usual
            watch.Disabled := true, watch.RetryAt := A_TickCount + 60000
            eq("waits for retry", watcher.Poll().Length, 0)
            watch.RetryAt := 0
            changes := watcher.Poll()
            recovered := watcher.Watches[1]
            eq("disabled watch replaced", recovered != watch, true)
            eq("recovery reports unknown changes", changes.Length = 1 && changes[1] = "*", true)
            eq("recovered read pending", recovered.Pending && !recovered.Disabled, true)
            FileAppend("", root "\Recovered.exe")
            Sleep(300)
            changes := watcher.Poll()
            eq("recovered watch reports the file", changes.Length >= 1 && changes[1] = root "\Recovered.exe", true)

            ; closing a pending read: the buffer is freed only after it ended; opening / closing several times works
            for i in [1, 2, 3] {
                pendingWatch := FolderWatcher.Create(root)
                eq("close cycle " i " created", IsObject(pendingWatch) && pendingWatch.Pending, true)
                if !IsObject(pendingWatch)
                    continue
                FolderWatcher.Close(pendingWatch)
                eq("close cycle " i " completed", pendingWatch.Pending || pendingWatch.Handle || pendingWatch.Event, false)
                FolderWatcher.Close(pendingWatch)                           ; closing again is fine
            }
            eq("create missing", FolderWatcher.Create(root "\missing"), "")
        } finally {
            if IsObject(watcher)
                watcher.Stop()
            try DirDelete(root, true)
        }
    }

    ; A network folder that doesn't answer (ReachableFn, ExplorerTabs.NetworkTimeout) isn't waited for: it is kept as a stopped watch,
    ; tried again every RetryMs and watched once it answers ("*"); the application scan leaves it out meanwhile
    static WatcherOfflineFolder() {
        eq := (n, a, e) => TestRunner.Equal("WatcherOfflineFolder." n, a, e)
        root := A_Temp "\ALTRunWatcherOfflineTest"
        try DirDelete(root, true)
        DirCreate(root)
        saved := FolderWatcher.ReachableFn, online := false
        FolderWatcher.ReachableFn := (folder) => online || folder != root
        options := AppSettings.Feature("Applications"), savedFolders := options["Folders"]
        watcher := ""
        try {
            watcher := FolderWatcher([root "\"])
            watch := watcher.Watches.Length ? watcher.Watches[1] : {Disabled: "", Handle: ""}
            eq("kept, waiting", watcher.Count "|" watch.Disabled "|" watch.Handle, "1|1|0")
            eq("nothing while it waits", watcher.Poll().Length, 0)
            watch.RetryAt := 0
            eq("still offline: tried again later", watcher.Poll().Length "|" watch.Disabled "|" (watch.RetryAt > A_TickCount), "0|1|1")
            eq("IsThere offline", FolderWatcher.IsThere(root), false)
            options["Folders"] := [root]
            eq("app scan leaves it out", ApplicationProvider._NewJob().Roots.Length, 0)
            online := true, watch.RetryAt := 0
            changes := watcher.Poll()
            eq("back: watched, unknown changes", changes.Length "|" (changes.Length ? changes[1] : "") "|" watcher.Watches[1].Pending, "1|*|1")
            eq("IsThere online", FolderWatcher.IsThere(root), true)
            eq("app scan includes it", ApplicationProvider._NewJob().Roots.Length, 1)
        } finally {
            FolderWatcher.ReachableFn := saved
            options["Folders"] := savedFolders
            if IsObject(watcher)
                watcher.Stop()
            try DirDelete(root, true)
        }
        eq("a local folder counts as reachable", FolderWatcher.ReachableFn.Call(A_Temp), true)
    }

    ; A folder inside another one in the list (the Start Menu and its Programs folder) isn't watched again: the outer one watches
    ; its subfolders, so each change would be reported twice. Kept when the outer one can't be opened
    static WatcherNestedFolders() {
        eq := (n, a, e) => TestRunner.Equal("WatcherNestedFolders." n, a, e)
        root := A_Temp "\ALTRunWatcherNestedTest"
        try DirDelete(root, true)
        DirCreate(root "\Start Menu\Programs\Tools")
        DirCreate(root "\Start Menu2")
        watchers := []
        listed(watcher) {                                                   ; the watched folders, relative to root
            list := ""
            for watch in watcher.Watches
                list .= SubStr(watch.Folder, StrLen(root) + 2) ","
            return list
        }
        try {
            watchers.Push(watcher := FolderWatcher([root "\Start Menu\Programs", root "\Start Menu\", root "\START MENU\Programs\Tools", root "\Start Menu"
                , root "\Start Menu2"]))
            eq("inside another: left out (any case, a trailing \ or given first)", watcher.Count "|" watcher.Inside "|" listed(watcher), "2|3|Start Menu,Start Menu2,")
            watchers.Push(watcher := FolderWatcher([root "\Start Menu\Programs", root "\no such folder", root "\no such folder\Programs"]))
            eq("a folder that isn't watched covers nothing", watcher.Count "|" watcher.Inside "|" listed(watcher), "1|0|Start Menu\Programs,")
            watchers.Push(watcher := FolderWatcher([root "\Start Menu\Programs", A_Temp]))
            eq("inside a watched parent", watcher.Count "|" watcher.Inside, "1|1")
        } finally {
            for each in watchers
                each.Stop()
            try DirDelete(root, true)
        }
    }

    ; The root of a drive is watched itself, not the current folder of that drive ("D:" without a "\"). On a drive letter made
    ; for the test; Wine can't make one: there only the last check, on the drive of the temporary folder
    static WatcherDriveRoot() {
        eq := (n, a, e) => TestRunner.Equal("WatcherDriveRoot." n, a, e)
        root := A_Temp "\ALTRunWatcherDriveTest", drive := "", watcher := "", savedDir := A_WorkingDir
        try DirDelete(root, true)
        DirCreate(root "\current")
        for free in ["Q", "R", "S", "T", "U", "V", "W", "X"]
            if !DirExist(free ":\") {
                drive := free ":"
                break
            }
        defined := drive != "" && DllCall("DefineDosDeviceW", "UInt", 0, "Str", letter := drive, "Str", root)
        made := defined && DirExist(drive "\current") != ""
        try {
            onWine := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            if !made
                drive := SubStr(root, 1, 2)
            current := made ? drive "\current" : root "\current"
            SetWorkingDir(current)
            watcher := FolderWatcher([drive "\"], FolderWatcher.NameChanges)
            eq("watched", watcher.Count "|" (watcher.Count ? watcher.Watches[1].Folder : ""), "1|" drive)
            if made {
                FileAppend("", drive "\In root.txt")
                Sleep(300)
                changes := watcher.Poll()
                eq("a new file in the root", changes.Length ? changes[1] : "nothing", drive "\In root.txt")
            } else if !onWine
                eq("test drive", "not made, error " A_LastError, "made")
            FileAppend("", current "\In folder.txt")
            Sleep(300)
            wrong := 0
            for changed in watcher.Poll()
                wrong += (changed = drive "\In folder.txt")
            eq("a file in the current folder isn't reported as one in the root", wrong, 0)
        } finally {
            if IsObject(watcher)
                watcher.Stop()
            SetWorkingDir(savedDir)
            if defined
                DllCall("DefineDosDeviceW", "UInt", 2, "Str", letter, "Ptr", 0)   ; DDD_REMOVE_DEFINITION
            try DirDelete(root, true)
        }
    }

    static HiddenSystemCommands() {
        eq := (n, a, e) => TestRunner.Equal("HiddenSystemCommands." n, a, e)
        saved := ProviderRegistry.Providers
        ProviderRegistry.Providers := [SystemProvider]
        options := AppSettings.Feature("System")
        savedHidden := options["Hidden"], options["Hidden"] := []
        savedFile := AppSettings.File
        AppSettings.File := A_Temp "\ALTRunTest.json"                     ; deleting saves the settings: write to a temporary file
        titles() {
            list := ""
            for item in SystemProvider.Search(SearchQuery("devices and printers"))
                list .= item.Title "|"
            return list
        }
        TestRunner.True("HiddenSystemCommands.found", InStr(titles(), I18n.T("Tool.Printers")))
        item := SystemProvider.Search(SearchQuery("devices and printers"))[1]
        item.Provider := "System"
        TestRunner.True("HiddenSystemCommands.can delete", ResultActions.CanDelete(item))
        TestRunner.True("HiddenSystemCommands.prompt", InStr(ResultActions.DeletePrompt(item), I18n.T("Tool.Printers")))
        ResultActions.DeleteItem(item)
        eq("saved in settings", options["Hidden"].Length ? options["Hidden"][1] : "", "Printers")
        TestRunner.True("HiddenSystemCommands.hidden", !InStr(titles(), I18n.T("Tool.Printers")))
        SystemProvider.Hide("Printers")
        eq("added once", options["Hidden"].Length, 1)
        options["Hidden"] := [" printers "]                                 ; written by hand in the settings: case-insensitive, spaces trimmed
        TestRunner.True("HiddenSystemCommands.case-insensitive", !InStr(titles(), I18n.T("Tool.Printers")))
        options["Hidden"] := []
        TestRunner.True("HiddenSystemCommands.restored", InStr(titles(), I18n.T("Tool.Printers")))
        eq("default", AppSettings.Defaults()["Features"]["System"]["Hidden"].Length, 0)
        options["Hidden"] := savedHidden
        ProviderRegistry.Providers := saved
        AppSettings.File := savedFile
        try FileDelete(A_Temp "\ALTRunTest.json")
    }

    ; The built-in Windows tools that are programs or consoles run as administrator too (#158): Ctrl+Shift+Enter and the actions panel
    static WindowsToolsAsAdmin() {
        eq := (n, a, e) => TestRunner.Equal("WindowsToolsAsAdmin." n, a, e)
        admin := Map(), admin.CaseSense := "Off"
        for command in SystemProvider.Commands()
            admin[command["Id"]] := command.Has("RunAsAdmin")
        has(ids) {
            out := ""
            for id in ids
                out .= admin[id] ? 1 : 0
            return out
        }
        eq("programs and consoles", has(["CommandPrompt", "PowerShell", "TaskManager", "Registry", "Services", "ControlPanel", "Programs", "Notepad"]), "11111111")
        eq("not shell folders, Settings, Explorer, Printers or system commands", has(["Settings", "RecycleBin", "ThisPC", "Explorer", "Printers", "Lock", "EmptyRecycle"]), "0000000")
        item := ""
        for found in SystemProvider.Search(SearchQuery(I18n.T("Tool.CommandPrompt")))
            if (found.Uid = "system:CommandPrompt")
                item := found
        TestRunner.True("WindowsToolsAsAdmin.found", IsObject(item))
        if !IsObject(item)
            return
        eq("Ctrl+Shift+Enter runs it elevated", ActionCatalog.CanRunElevated(item), true)
        panel := ""
        for row in ResultActions.ListFor(item)
            if (row.Title = I18n.T("Action.RunAsAdmin"))
                panel := row.Subtitle
        eq("actions panel", panel, "Ctrl+Shift+Enter")
        lock := ""
        for found in SystemProvider.Search(SearchQuery(I18n.T("Sys.Lock")))
            if (found.Uid = "system:Lock")
                lock := found
        eq("a system command: not elevated", IsObject(lock) ? ActionCatalog.CanRunElevated(lock) : "no Lock", false)
        saved := ActionCatalog.GetOwnPropDesc("RunAsAdmin"), rec := {Got: ""}
        ActionCatalog.DefineProp("RunAsAdmin", {Call: (this, target, arguments := "") => (rec.Got := target "|" arguments)})
        try {
            ActionCatalog.RunModifier(item, "admin")
            eq("runs the program elevated", rec.Got, A_WinDir "\System32\cmd.exe|")
            rec.Got := ""
            for found in SystemProvider.Search(SearchQuery(I18n.T("Tool.Programs")))
                if (found.Uid = "system:Programs")
                    found.RunAsAdmin.Call(found)
            eq("with its arguments", rec.Got, A_WinDir "\System32\control.exe|appwiz.cpl")
        } finally ActionCatalog.DefineProp("RunAsAdmin", saved)
    }

    ; Old command Ids (2.x names and removed commands) lead to an existing command: in hotkeys and in recent / pinned items
    static SystemCommandAliases() {
        eq := (n, a, e) => TestRunner.Equal("SystemCommandAliases." n, a, e)
        ids := Map(), ids.CaseSense := "Off"
        for command in SystemProvider.Commands()
            ids[command["Id"]] := true
        missing := ""
        for old, id in SystemProvider.Aliases {
            if (id != "Show" && !ids.Has(id) && !SystemProvider.MovedToScript.Has(id))   ; Show: only for hotkeys, handled in RunCommand; moved: run by a script
                missing .= old " -> " id "|"
            if ids.Has(old)
                missing .= old " is still a command|"
        }
        eq("every alias leads to a command", missing, "")
        eq("removed: list processes", ids.Has("ListProcesses") "|" ids.Has("ListServices"), "0|0")
        eq("hotkey", HotkeyEditor.Normalize(Map("Key", "^!p", "Action", "ListProcesses"))["Action"], "TaskManager")
        item := RecentProvider.ItemFor(Map("Uid", "System:ListServices", "System", "ListServices"), true)
        eq("pinned item", IsObject(item) ? item.Title : "", I18n.T("Tool.Services"))
    }

    ; Every folder written with A_ variables in the default settings must resolve to a real path (otherwise that folder would never be indexed)
    static DefaultFolders() {
        defaults := AppSettings.Defaults()
        unresolved := ""
        for folder in defaults["Features"]["Applications"]["Folders"]
            if (InStr(Path.Resolve(folder), "A_") = 1)
                unresolved .= folder " "
        for folder in defaults["Features"]["FileSearch"]["ScopeFolders"]
            if (InStr(Path.Resolve(folder), "A_") = 1 || InStr(Path.Resolve(folder), "%"))
                unresolved .= folder " "
        TestRunner.Equal("DefaultFolders.all resolve", unresolved, "")
    }

    ; Chinese file names Everything finds with pinyin on: sorted by pinyin initials (a little below a direct match of the same tier), with the matching characters highlighted
    ; Everything's command line for Ctrl+F / "Search in Everything": -matchpath only with Match path on (#909), just the window without text
    static EverythingCommandLine() {
        eq := (n, a, e) => TestRunner.Equal("EverythingCommandLine." n, a, e)
        exe := "C:\Program Files\Everything\Everything.exe"
        eq("search", FileSearchProvider.EverythingCommandLine(exe, "folder:budget", false), '"' exe '" -s "folder:budget"')
        eq("match path", FileSearchProvider.EverythingCommandLine(exe, "portable code", true), '"' exe '" -matchpath -s "portable code"')
        eq("no text: just the window", FileSearchProvider.EverythingCommandLine(exe, "", true), '"' exe '"')
        eq("a named instance running (1.5a)", FileSearchProvider.EverythingCommandLine(exe, "plan", false, "1.5a"), '"' exe '" -instance "1.5a" -s "plan"')
        eq("a named instance, no text", FileSearchProvider.EverythingCommandLine(exe, "", false, "1.5a"), '"' exe '" -instance "1.5a"')
    }

    ; Where Everything's program is for "Search in Everything" / Ctrl+F (#909): the setting (a file or a folder, Everything64.exe
    ; too), the one running, the one last seen running, the usual folders, a shortcut in the application index, in that order;
    ; a path that isn't there is skipped
    static FindEverythingExe() {
        eq := (n, a, e) => TestRunner.Equal("FindEverythingExe." n, a, e)
        root := A_Temp "\ALTRun-everything-test"
        try DirDelete(root, true)
        for dir in ["setting", "portable", "remembered", "installed", "alpha", "linked"]
            DirCreate(root "\" dir)
        for name in ["setting\Everything.exe", "portable\Everything.exe", "remembered\Everything.exe", "installed\Everything.exe", "alpha\Everything64.exe", "linked\Everything.exe"]
            FileAppend("", root "\" name)
        none := {Running: "", Remembered: "", Folders: [], Apps: [], Admin: false}
        find(configured, sources) {
            result := FileSearchProvider.FindEverythingExe(configured, sources)
            return result.Source ":" StrReplace(result.Path, root "\")
        }
        with(changes) {                                                     ; none, with some sources given
            sources := {Running: none.Running, Remembered: none.Remembered, Folders: none.Folders, Apps: none.Apps, Admin: none.Admin}
            for name, value in changes.OwnProps()
                sources.%name% := value
            return sources
        }
        try {
            all := with({Running: root "\portable\Everything.exe", Remembered: root "\remembered\Everything.exe", Folders: [root "\installed"]})
            eq("the setting first", find(root "\setting\Everything.exe", all), "setting:setting\Everything.exe")
            eq("setting: a folder", find(root "\setting\", all), "setting:setting\Everything.exe")
            eq("setting: a folder with Everything64.exe", find(root "\alpha", all), "setting:alpha\Everything64.exe")
            eq("setting not there: the running one", find(root "\gone\Everything.exe", all), "running:portable\Everything.exe")
            eq("then the remembered one", find("", with({Remembered: root "\remembered\Everything.exe", Folders: [root "\installed"]})), "remembered:remembered\Everything.exe")
            eq("remembered but gone: the usual folders", find("", with({Remembered: root "\gone\Everything.exe", Folders: [root "\none", root "\installed"]})), "folder:installed\Everything.exe")
            eq("a folder with Everything64.exe", find("", with({Folders: [root "\alpha"]})), "folder:alpha\Everything64.exe")
            apps := [Map("Title", "Notepad", "Target", "C:\Windows\notepad.exe", "Detail", "")
                , Map("Title", "Everything", "Target", "C:\Start Menu\Everything.lnk", "Detail", root "\linked\Everything.exe -startup")]
            eq("a shortcut in the application index", find("", with({Apps: apps})), "shortcut:linked\Everything.exe")
            eq("a program in the application index", find("", with({Apps: [Map("Title", "Everything", "Target", root "\linked\Everything.exe")]})), "shortcut:linked\Everything.exe")
            eq("a shortcut to a program that is gone", find("", with({Apps: [Map("Title", "E", "Target", "C:\E.lnk", "Detail", root "\gone\Everything.exe")]})), ":")
            eq("not a file named like it", find("", with({Apps: [Map("Title", "E", "Target", "C:\E.lnk", "Detail", root "\linked\NotEverything.exe")]})), ":")
            eq("nothing: Windows Search", find("", none), ":")
            ; as administrator (health check 12-16 S1): only the setting and programs in a protected folder; here root\installed
            ; stands for Program Files
            admin := (changes) => (sources := with(changes), sources.Admin := true, sources.Protected := [root "\installed"], sources)
            linked := [Map("Title", "Everything", "Target", "C:\Start Menu\Everything.lnk", "Detail", root "\linked\Everything.exe")]
            eq("admin: the setting still first", find(root "\setting\Everything.exe", admin({Running: root "\portable\Everything.exe"})), "setting:setting\Everything.exe")
            eq("admin: a running one elsewhere skipped", find("", admin({Running: root "\portable\Everything.exe", Folders: [root "\installed"]})), "folder:installed\Everything.exe")
            eq("admin: a running one in a protected folder", find("", admin({Running: root "\installed\Everything.exe"})), "running:installed\Everything.exe")
            eq("admin: remembered, folders and shortcuts elsewhere skipped", find("", admin({Remembered: root "\remembered\Everything.exe", Folders: [root "\alpha"], Apps: linked})), ":")
            eq("admin: a path with .. is not in the folder", FileSearchProvider.InFolders(root "\installed\..\portable\Everything.exe", [root "\installed"]), false)
            eq("admin: a folder name that only starts alike", FileSearchProvider.InFolders(root "\installed2\Everything.exe", [root "\installed"]), false)
            eq("protected folders: Program Files and Windows", FileSearchProvider.InFolders(A_ProgramFiles "\Everything\Everything.exe", FileSearchProvider.ProtectedFolders())
                " " FileSearchProvider.InFolders(EnvGet("LocalAppData") "\Everything\Everything.exe", FileSearchProvider.ProtectedFolders()), "1 0")
        } finally
            try DirDelete(root, true)
    }

    static FileSearchPinyin() {
        eq := (n, a, e) => TestRunner.Equal("FileSearchPinyin." n, a, e)
        score := (needle, name) => FileSearchProvider.NameScore(needle, name)
        eq("pinyin exact", score("cs.bat", "测试.bat"), 95)
        eq("pinyin prefix", Round(score("cs", "测试.bat"), 1), 84.6)
        eq("pinyin word start", score("bg", "项目-报告.docx") > 70 && score("bg", "项目-报告.docx") < 80, true)
        eq("name still first", score("cs.bat", "cs.bat"), 100)
        order := [score("cs.bat", "cs.bat"), score("cs.bat", "测试.bat"), score("cs", "cs_report.bat"), score("cs", "测试.bat")]
        eq("order: exact > pinyin exact > prefix > pinyin prefix", order[1] > order[2] && order[2] > order[3] && order[3] > order[4], true)
        eq("chinese input", Round(score("测试", "测试.bat"), 1), 89.6)
        eq("no match", score("report", "测试.bat"), 50)
        eq("no chinese in the name", score("cs", "report.bat"), 50)
        eq("chinese needle: no pinyin", score("测s", "测试.bat"), 50)
        eq("several words: no pinyin", score("cs bat", "测 试.bat"), 50)
        eq("initials cached", Pinyin.Initials("测试") Pinyin.Initials("试测") Pinyin._cache.Has("测"), "CSSC1")
        eq("unknown character", Pinyin.Initials("A" Chr(0x9FFF) "B"), "AB")
        ; The full table (#257): GB2312 level-2, GBK-only and traditional characters; level-1 ones keep their letter
        eq("table loaded", Pinyin._letters.Size, 0x9FFF - 0x3400 + 1)
        eq("level-2 characters", Pinyin.Initials("麋鹿昊鑫琪璐"), "MLHXQL")
        eq("GBK-only and traditional", Pinyin.Initials("喆記事本"), "ZJSB")
        eq("polyphones keep their old letter", Pinyin.Initials("长城長"), "CCC")
        eq("CJK punctuation dropped as before", Pinyin.Initials("测试。"), "CS")
        letters := Pinyin._letters, Pinyin._letters := Buffer(0), Pinyin._cache := Map()     ; without the file: the ranges
        eq("no table: level-1 only", Pinyin.Initials("记事本麋"), "JSB")
        Pinyin._letters := letters, Pinyin._cache := Map()

        ; the built-in index (without Everything) also finds by pinyin initials
        paths := ["C:\D\测试.bat", "C:\D\cs_report.bat", "C:\D\证件扫描文件.zip", "C:\D\项目测试报告.docx", "C:\D\notes.txt"]
        FileIndex.SetEntries(paths)                                           ; with the initials (a scan computes them as it goes)
        eq("index initials", FileIndex.Initials.Count "|" FileIndex.Initials[1] "|" FileIndex.Initials.Has(2) "|" FileIndex.Initials[3], "3|cs.bat|0|zjsmwj.zip")
        names(needle) {
            list := ""
            for item in FileIndex.Search(needle, 10) {
                SplitPath(item.Path, &fileName)
                list .= fileName "|"
            }
            return RTrim(list, "|")
        }
        eq("index: direct first, then pinyin", names("cs"), "cs_report.bat|测试.bat|项目测试报告.docx")
        eq("index: initials", names("zjsm"), "证件扫描文件.zip")
        eq("index: typing on keeps pinyin", (names("c"), names("cs")), "cs_report.bat|测试.bat|项目测试报告.docx")
        eq("index: chinese input", names("测试"), "测试.bat|项目测试报告.docx")
        eq("index: several words (spaces left out: full pinyin)", names("zj sm"), "证件扫描文件.zip")
        ; full pinyin (#667): whole readings or their first letters, mixed, spaces left out; 5 below a direct match like the initials
        eq("index: full pinyin", names("ceshi"), "测试.bat|项目测试报告.docx")
        eq("index: full pinyin, mixed", names("zhengjsmiao"), "证件扫描文件.zip")
        eq("index: full pinyin, from a later character", names("baogao"), "项目测试报告.docx")
        eq("index: full pinyin, no error tolerance", names("cehsi"), "")
        eq("index: full pinyin score", Round(FileIndex.Search("ceshi", 1)[1].Score, 1), Round(FuzzyMatcher.SpelledScore({Whole: false, Start: 1, Count: 2}, 5) - 5, 1))   ; 测 试 b a t
        ; many Chinese names, matches far apart: the packed initials find the same as checking each one
        many := []
        Loop 400
            many.Push("C:\D\" (Mod(A_Index, 97) = 0 ? "证件扫描" : Mod(A_Index, 2) ? "测试" : "项目") A_Index ".txt")
        FileIndex.SetEntries(many)
        expected := 0
        for index, text in FileIndex.Initials
            expected += FileIndex.PinyinScore("zjsm", text) ? 1 : 0
        scores := Map(), matches := []
        FileIndex._FindInitials("zjsm", scores, matches)
        eq("index: packed initials, far apart", matches.Length "|" expected "|" FileIndex.Search("zjsm", 10)[1].Path, "4|4|C:\D\证件扫描97.txt")
        scores := Map(), matches := []
        FileIndex._FindSpelled(Pinyin.Pattern("zhengjian"), scores, matches)
        eq("index: packed full pinyin, far apart", matches.Length "|" FileIndex.Search("zhengjian", 10).Length, "4|4")
        FileIndex.SetEntries(paths)
        FileIndex._initialsFor := ""                                          ; initials of another index: no pinyin
        eq("index: initials for another index", names("zjsm"), "")
        savedFile := FileIndex.File, FileIndex.File := A_Temp "\ALTRunPinyinIndex.bin"
        try {
            FileIndex.SetEntries(["C:\D\证件扫描文件.zip", "C:\D\notes.txt"])
            FileIndex._SaveCache(), FileIndex.SetEntries([])
            FileIndex._LoadCache()
            eq("cache keeps the initials", (FileIndex._initialsFor == FileIndex.Data) "|" FileIndex.Initials.Count "|" FileIndex.Initials[1], "1|1|zjsmwj.zip")
            eq("index: pinyin after reading the cache", names("zjsm"), "证件扫描文件.zip")
        } finally {
            try FileDelete(FileIndex.File)
            FileIndex.File := savedFile
        }
        FileIndex.SetEntries([])
        ranges := FuzzyMatcher.MatchRanges("cs", "测试.bat")
        eq("highlight", ranges.Length = 1 ? ranges[1][1] "," ranges[1][2] : ranges.Length, "1,2")
    }

    static FileSearchModes() {
        eq := (n, a, e) => TestRunner.Equal("FileSearchModes." n, a, e)
        options := AppSettings.Feature("FileSearch")
        saved := [options["InDefaultResults"], options["UseEverything"]]
        options["UseEverything"] := 0                                       ; the tests use the built-in index
        FileIndex.SetEntries(["C:\Windows\Fonts\MARLETT.TTF", "C:\Docs\Market Notes.pdf"], [0, 0])
        eq("default off", AppSettings.Defaults()["Features"]["FileSearch"]["InDefaultResults"], 0)
        eq("space prefix on", AppSettings.Defaults()["Features"]["FileSearch"]["SpacePrefix"], 1)
        options["InDefaultResults"] := 0
        eq("normal search has no files", FileSearchProvider.Search(SearchQuery("mar")).Length, 0)
        files := ProviderRegistry.SearchOnly(FileSearchProvider, "mar")
        TestRunner.True("FileSearchModes.file mode finds files", files.Length >= 2 && files[1].Provider = "FileSearch")
        eq("file mode empty", ProviderRegistry.SearchOnly(FileSearchProvider, "  ").Length, 0)
        TestRunner.True("FileSearchModes.quote still works", FileSearchProvider.Search(SearchQuery("'mar")).Length >= 2)
        ; files in normal results: by default only the start of the name or of a word; Contains = anywhere in the name (discussion #308)
        savedMatch := options["DefaultResultsMatch"]
        eq("match default", AppSettings.Defaults()["Features"]["FileSearch"]["DefaultResultsMatch"], "Start")
        options["InDefaultResults"] := 1, options["DefaultResultsMatch"] := "Start"
        eq("start: word start found", FileSearchProvider.Search(SearchQuery("notes")).Length, 1)
        eq("start: middle of a word not found", FileSearchProvider.Search(SearchQuery("ket")).Length, 0)
        options["DefaultResultsMatch"] := "Contains"
        found := FileSearchProvider.Search(SearchQuery("ket"))
        eq("contains: middle of a word found", found.Length = 1 ? found[1].Title : found.Length, "Market Notes.pdf")
        FileIndex.SetEntries(["C:\Docs\Annotated.txt", "C:\Docs\Market Notes.pdf"], [0, 0])
        found := FileSearchProvider.Search(SearchQuery("not"))
        eq("contains: a word start still ranks first", found.Length = 2 ? found[1].Title : found.Length, "Market Notes.pdf")
        options["DefaultResultsMatch"] := "Start"
        eq("start: only the word start", FileSearchProvider.Search(SearchQuery("not")).Length, 1)
        options["DefaultResultsMatch"] := savedMatch
        options["InDefaultResults"] := saved[1], options["UseEverything"] := saved[2]
        FileIndex.SetEntries([])
    }

    ; "folder atlas" searches folders only; a keyword without a following space does not hide other results; results are sorted by name match
    static FolderSearch() {
        eq := (n, a, e) => TestRunner.Equal("FolderSearch." n, a, e)
        options := AppSettings.Feature("FileSearch")
        savedEverything := options["UseEverything"]
        options["UseEverything"] := 0                                       ; the tests use the built-in index
        FileIndex.SetEntries(["C:\Docs\noteatlas.pdf", "C:\Projects\Atlas Tower", "C:\Docs\Atlas drawing.dwg", "C:\Projects\Old Atlas"], [0, 1, 0, 1])
        titles(results) {
            list := ""
            for item in results
                if (item.Kind = "file" || item.Kind = "folder")             ; not the trailing "Search with Everything / Windows"
                    list .= item.Title "|"
            return RTrim(list, "|")
        }
        eq("default keyword", AppSettings.Defaults()["Features"]["FileSearch"]["FolderKeywords"][1], "folder")
        eq("folders only", titles(FileSearchProvider.Search(SearchQuery("folder atlas"))), "Atlas Tower|Old Atlas")
        eq("folders exclusive", FileSearchProvider.Search(SearchQuery("folder atlas"))[1].Exclusive, true)
        eq("files keyword", titles(FileSearchProvider.Search(SearchQuery("open atlas"))), "Atlas Tower|Atlas drawing.dwg|Old Atlas|noteatlas.pdf")
        eq("file mode folder keyword", titles(ProviderRegistry.SearchOnly(FileSearchProvider, "folder atlas")), "Atlas Tower|Old Atlas")
        eq("file mode plain", titles(ProviderRegistry.SearchOnly(FileSearchProvider, "atlas")), "Atlas Tower|Atlas drawing.dwg|Old Atlas|noteatlas.pdf")
        ; Only the keyword (no space yet): the hint ranks low and does not hide commands with folder in their name
        hint := FileSearchProvider.Search(SearchQuery("folder"))
        eq("keyword alone hint", hint.Length, 1)
        eq("keyword alone not exclusive", hint[1].Exclusive, false)
        eq("keyword alone hint score", hint[1].Score, ResultItem.KeywordHintScore)
        ; where the hint ranks: after names starting with the word or matching by initials, before "contains" (apps get +10, see ApplicationProvider)
        hintScore := ResultItem.KeywordHintScore
        eq("hint after app starting with it", FuzzyMatcher.Score("doc", "Docker Desktop") + 10 > hintScore, true)
        eq("hint after command starting with it", FuzzyMatcher.Score("doc", "Docker") > hintScore, true)
        eq("hint after command word start", FuzzyMatcher.Score("doc", "Shared Documents Folder") > hintScore, true)
        eq("hint after command initials", FuzzyMatcher.Score("doc", "Daily Order Check") > hintScore, true)
        eq("hint before app containing it", FuzzyMatcher.Score("doc", "MyDocs") + 10 < hintScore, true)
        eq("hint before command containing it", FuzzyMatcher.Score("doc", "MyDocs") < hintScore, true)
        eq("open alone not exclusive", FileSearchProvider.Search(SearchQuery("open"))[1].Exclusive, false)
        eq("keyword with space exclusive", FileSearchProvider.Search(SearchQuery("folder "))[1].Exclusive, true)
        ; the hint completes to the keyword typed and a space (Enter / Tab / click); nothing to complete once the space is there
        complete := (text) => FileSearchProvider.Search(SearchQuery(text))[1].AutoComplete
        eq("hint completes: folder", complete("folder"), "folder ")
        eq("hint completes: the keyword typed", complete("Find"), "find ")
        eq("hint completes: file type", complete("doc"), "doc ")
        eq("hint completes: recent", complete("recent"), "recent ")
        eq("keyword with space: no completion", complete("folder "), "")
        ; a keyword not typed in full yet: the same hint at the end of the list
        prefixHint := (text) => FileSearchProvider.Search(SearchQuery(text))
        eq("prefix hint: folder", prefixHint("fol").Length "|" prefixHint("fol")[1].AutoComplete "|" prefixHint("fol")[1].Score, "1|folder |" ResultItem.KeywordPrefixHintScore)
        eq("prefix hint: recent", prefixHint("rec")[1].AutoComplete, "recent ")
        eq("prefix hint: file type", prefixHint("vid")[1].AutoComplete, "video ")
        eq("prefix hint: the keyword it starts", prefixHint("fin")[1].AutoComplete, "find ")
        eq("prefix hint: not exclusive, can't run", prefixHint("fol")[1].Exclusive "|" prefixHint("fol")[1].Valid, "0|0")
        eq("prefix hint: two letters are not enough", prefixHint("fo").Length, 0)
        eq("prefix hint: after every match", ResultItem.KeywordPrefixHintScore < 30 - 4, true)      ; the weakest match (letters in order, long text) scores 26
        eq("quote alone exclusive", FileSearchProvider.Search(SearchQuery("'"))[1].Exclusive, true)
        ; Everything results come by modification time: name-start / word-start matches first, folders first on ties
        found := [{Path: "C:\a\noteatlas.pdf", IsFolder: 0, Score: FileIndex.ScoreName("atlas", "noteatlas.pdf")}
                , {Path: "C:\a\Atlas x.dwg", IsFolder: 0, Score: FileIndex.ScoreName("atlas", "atlas x.dwg")}
                , {Path: "C:\a\Atlas x.pdf", IsFolder: 1, Score: FileIndex.ScoreName("atlas", "atlas x.pdf")}]
        best := FileSearchProvider._Best(found, 3)
        eq("best order", best[1].Path "|" best[2].Path "|" best[3].Path, "C:\a\Atlas x.pdf|C:\a\Atlas x.dwg|C:\a\noteatlas.pdf")
        eq("everything fetches more", FileSearchProvider.EverythingFetch >= 300, true)
        eq("score needle folder:", FileSearchProvider.ScoreNeedle("folder:atlas"), "atlas")
        eq("score needle ext:", FileSearchProvider.ScoreNeedle("ext:pdf report"), "pdf report")
        eq("score needle plain", FileSearchProvider.ScoreNeedle("atlas tower"), "atlas tower")
        eq("only Everything syntax (d:)", FileSearchProvider.NameScore(FileSearchProvider.ScoreNeedle("d:"), "AhkScripts"), 50)
        eq("only Everything syntax (folder:)", FileSearchProvider.NameScore(FileSearchProvider.ScoreNeedle("folder:"), "AhkScripts"), 50)
        options["UseEverything"] := savedEverything
        FileIndex.SetEntries([])
    }

    static _HelpIds() {
        ids := ""
        for item in HelpProvider.Items()
            ids .= " " item.Id
        return Trim(ids)
    }

    ; Typing ? shows the cheat sheet; usage tips rotate in the empty search box
    static HelpAndTips() {
        eq := (n, a, e) => TestRunner.Equal("HelpAndTips." n, a, e)
        eq("tips default on", AppSettings.Defaults()["Window"]["ShowTips"], 1)
        eq("help default on", AppSettings.Defaults()["Features"]["Help"]["Enabled"], 1)
        items := HelpProvider.Items()
        all := HelpProvider.Search(SearchQuery("?"))
        eq("all entries", all.Length, items.Length)
        eq("exclusive", all[1].Exclusive, true)
        eq("no help without ?", HelpProvider.Search(SearchQuery("folder")).Length, 0)
        ids := ""
        for item in items
            ids .= item.Id " "
        eq("folder entry listed", InStr(ids, "Folders ") > 0, true)
        eq("recent entry listed", InStr(ids, "Recent ") > 0, true)
        ; The Type to Search tip says where to turn it on, so it goes once it is on
        hasTip := (id) => InStr(" " ProviderTests._HelpIds() " ", " " id " ") > 0
        tts := AppSettings.Extension("TypeToSearch"), was := tts["Enabled"]
        try {
            tts["Enabled"] := 0
            eq("type to search tip while off", hasTip("TypeToSearch"), true)
            tts["Enabled"] := 1
            eq("no type to search tip while on", hasTip("TypeToSearch"), false)
        } finally
            tts["Enabled"] := was
        ; The most useful entries come first
        eq("order", InStr(ids, "Files Folders Recent FileKeyword FileTypes Reveal Actions QuickSwitch About Prefs Edit EditJson ") = 1, true)
        ; Short keyword lists for the tips: preferred ones first, then the rest in order
        eq("keywords preferred", HelpProvider._Keywords(["open", "find", "file"], ["file", "open"], 2), "file / open")
        eq("keywords changed by user", HelpProvider._Keywords(["find", "search"], ["file", "open"], 2), "find / search")
        eq("keywords type filters", HelpProvider._Keywords(["doc", "pic", "video", "zip"], ["doc", "zip"], 2), "doc / zip")
        eq("keywords none", HelpProvider._Keywords([], ["doc"], 2), "")
        savedLang := I18n.Lang
        I18n.Init("en")
        keyOf(id) {
            for item in HelpProvider.Items()
                if (item.Id = id)
                    return item.Key
            return ""
        }
        options := AppSettings.Feature("FileSearch"), savedKeywords := options["Keywords"]
        options["Keywords"] := ["open", "find", "file"]
        eq("file keyword key", keyOf("FileKeyword"), "file / open / ' + name")
        options["Keywords"] := savedKeywords
        quick := AppSettings.Extension("QuickSwitch"), savedQuick := [quick["Enabled"], quick["Hotkey"]]
        quick["Enabled"] := 1, quick["Hotkey"] := "^g"
        eq("quick switch key", keyOf("QuickSwitch"), "Ctrl+G (in an Open / Save dialog)")
        quick["Hotkey"] := ""
        eq("quick switch without hotkeys", keyOf("QuickSwitch"), "")
        quick["Enabled"] := savedQuick[1], quick["Hotkey"] := savedQuick[2]
        I18n.Init(savedLang)
        savedLang := I18n.Lang                                              ; the pinyin tip is only for the Simplified Chinese UI
        hasPinyin(lang) {
            I18n.Init(lang)
            for item in HelpProvider.Items()
                if (item.Id = "Pinyin")
                    return item.Key " " item.Url
            return ""
        }
        eq("pinyin tip in zh-CN", hasPinyin("zh-CN"), "cs " HelpProvider.WikiUrl "File-Search-zh")
        eq("no pinyin tip in zh-TW / en", hasPinyin("zh-TW") hasPinyin("en"), "")
        I18n.Init(savedLang)
        ; filtering: the text after ?
        keys := ""
        for item in HelpProvider.Search(SearchQuery("? f3"))
            keys .= item.Title "|"
        eq("filter", keys, "F3|")
        ; placeholders become the keywords from the current settings
        folderItem := ""
        for item in items
            if (item.Id = "Folders")
                folderItem := item
        eq("configured keyword", InStr(folderItem.Key, AppSettings.Feature("FileSearch")["FolderKeywords"][1] " + ") = 1, true)
        eq("wiki page", folderItem.Url, HelpProvider.WikiPage("File-Search"))
        eq("wiki page in English", HelpProvider.WikiPage("File-Search", "en"), "https://github.com/zhugecaomao/ALTRun/wiki/File-Search")
        eq("wiki page in Japanese UI", HelpProvider.WikiPage("Usage", "ja"), "https://github.com/zhugecaomao/ALTRun/wiki/Usage")
        eq("wiki page in Chinese", HelpProvider.WikiPage("File-Search", "zh-CN"), "https://github.com/zhugecaomao/ALTRun/wiki/File-Search-zh")
        eq("wiki page in Traditional Chinese", HelpProvider.WikiPage("Usage", "zh-TW"), "https://github.com/zhugecaomao/ALTRun/wiki/Usage-zh")
        ; features that are off aren't shown
        clip := AppSettings.Feature("Clipboard"), savedClip := clip["Enabled"]
        clip["Enabled"] := 0
        ids := ""
        for item in HelpProvider.Items()
            ids .= item.Id " "
        eq("disabled feature hidden", InStr(ids, "Clipboard "), 0)
        clip["Enabled"] := savedClip
        ; tips rotate in order, each gets its turn
        seen := Map()
        Loop items.Length
            seen[HelpProvider.NextTip()] := true
        eq("tips rotate", seen.Count, items.Length)
        tip := HelpProvider.NextTip(), matched := false
        for item in items
            matched := matched || (tip = I18n.T("Help.TipFormat", item.Key, item.Text))
        eq("tip text", matched, true)
    }

    ; Default examples for new users: custom commands of every type, snippets only with supported placeholders; default hotkeys; window lists
    ; Search hotkeys: {selection} becomes the selected text (one line, at most 100 characters), nothing / files selected: left out
    static HotkeySearchText() {
        eq := (n, a, e) => TestRunner.Equal("HotkeySearchText." n, a, e)
        fill := (template, selection) => SystemProvider.FillSearchText(template, selection)
        eq("selected text", fill("folder {selection}", {Text: "  Project X  "}), "folder Project X")
        eq("any case", fill("doc {Selection}", {Text: "budget"}), "doc budget")
        eq("several lines on one", fill("folder {selection}", {Text: "Tower`r`n  B`tlevel 3`n"}), "folder Tower B level 3")
        eq("nothing selected", fill("folder {selection}", ""), "folder ")
        eq("files selected", fill("folder {selection}", {Files: ["C:\a.txt"]}), "folder ")
        eq("dollar kept", fill("g {selection}", {Text: "$1 and $$"}), "g $1 and $$")
        long := ""
        Loop 30
            long .= "word "
        eq("at most 100 characters", StrLen(fill("{selection}", {Text: long})), 99)   ; 100, the space at the end trimmed
        eq("without {selection}: as it is, nothing copied", fill("recent ", "not looked at"), "recent ")
        eq("twice", fill("{selection} {selection}", {Text: "a"}), "a a")
    }

    ; A hotkey with Action "custom:<Id>": runs the custom command; the selection goes to commands that take it, with the panel's checks
    static HotkeyCustomCommand() {
        eq := (n, a, e) => TestRunner.Equal("HotkeyCustomCommand." n, a, e)
        ran := [], notices := [], shown := [], captured := 0
        savedRun := ActionCatalog.GetOwnPropDesc("RunDefault"), savedNotify := App.GetOwnPropDesc("Notify"), savedShow := SearchWindow.GetOwnPropDesc("Show")
        savedCommands := AppSettings.Data["CustomCommands"], savedUsage := Usage.Days.Clone()
        ActionCatalog.DefineProp("RunDefault", {Call: (this, item) => ran.Push(item)})
        App.DefineProp("Notify", {Call: (this, text, *) => notices.Push(text)})
        SearchWindow.DefineProp("Show", {Call: (this, text := "", *) => shown.Push(text)})
        capture(selection) => () => (captured++, selection)
        try {
            AppSettings.Data["CustomCommands"] := [
                Map("Id", "plain001", "Title", "Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "np")
              , Map("Id", "query001", "Title", "Google", "Type", "Url", "Target", "https://www.google.com/search?q={query}", "Arguments", "", "Keyword", "gg")
              , Map("Id", "query002", "Title", "Ping", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ping {query}", "Keyword", "")
              , Map("Id", "types001", "Title", "Open in Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "", "ContentTypes", "Text files")
              , Map("Id", "deflt001", "Title", "Ping Default", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ping {query|127.0.0.1}", "Keyword", "pd")
              , Map("Id", "deflt002", "Title", "Ping Clipboard", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ping {query|clipboard}", "Keyword", "")
              , Map("Id", "words001", "Title", "Copy Two", "Type", "Command", "Target", "cmd.exe", "Arguments", "/c copy {query1} {query2}", "Keyword", "")]
            savedClip := ClipboardAll()
            runHotkey := (id, selection := "") => CustomCommandProvider.RunFromHotkey(id, capture(selection))

            runHotkey("plain001", {Text: "ignored"})
            eq("plain: runs, the selection isn't copied", ran.Length "|" ran[1].Arg "|" ran[1].Arguments "|" captured, "1|notepad.exe||0")
            runHotkey("query001", {Text: "red apple"})
            eq("{query}: the selected text, encoded", ran.Length "|" ran[2].Arg "|" captured, "2|https://www.google.com/search?q=red%20apple|1")
            runHotkey("query001")
            eq("nothing selected, with a keyword: the search window with it", shown.Length "|" shown[1] "|" ran.Length, "1|gg |2")
            runHotkey("query002")
            eq("nothing selected, no keyword: says so", notices.Length "|" notices[1] "|" ran.Length, "1|" I18n.T("Selection.None") "|2")
            runHotkey("query002", {Text: "8.8.8.8 & del x"})
            eq("shell characters for cmd: refused", notices.Length "|" notices[2] "|" ran.Length, "2|" I18n.T("Hotkey.SelectionRefused", "Ping") "|2")
            runHotkey("query002", {Text: "8.8.8.8"})
            eq("safe text: passed", ran.Length "|" ran[3].Arguments, "3|/k ping 8.8.8.8")
            runHotkey("types001", {Files: ["C:\Docs\report.pdf"]})
            eq("content types: the path as the last argument, type not checked", ran.Length "|" ran[4].Arguments, '4|"C:\Docs\report.pdf"')
            runHotkey("types001")
            eq("content types, nothing selected: runs as it is", ran.Length "|" ran[5].Arguments, "5|")
            runHotkey("gone0001", {Text: "x"})
            eq("deleted command: says so, nothing runs", notices.Length "|" notices[3] "|" ran.Length, "3|" I18n.T("Hotkey.CommandMissing") "|5")
            runHotkey("deflt001")
            eq("{query|default}, nothing selected: runs with the default, no search window", ran.Length "|" ran[6].Arguments "|" shown.Length, "6|/k ping 127.0.0.1|1")
            runHotkey("deflt001", {Text: "10.0.0.9"})
            eq("{query|default}, selected: the selection", ran.Length "|" ran[7].Arguments, "7|/k ping 10.0.0.9")
            A_Clipboard := "10.0.0.7"
            runHotkey("deflt002")
            eq("{query|clipboard}, nothing selected: the clipboard", ran.Length "|" ran[8].Arguments, "8|/k ping 10.0.0.7")
            A_Clipboard := "1.1.1.1 & calc"
            runHotkey("deflt002")
            eq("{query|clipboard}: shell characters refused", ran.Length "|" notices.Length "|" notices[4], "8|4|" I18n.T("Cmd.Clipboard.Refused.Shell", "&", "cmd"))
            A_Clipboard := ""
            runHotkey("deflt002")
            eq("{query|clipboard}: empty clipboard says so", ran.Length "|" notices[5], "8|" I18n.T("Web.ClipboardEmpty"))
            runHotkey("words001", {Text: "one"})
            eq("{query1} {query2}: too few words says so", ran.Length "|" notices[6], "8|" I18n.T("Hotkey.SelectionFewWords", "Copy Two"))
            runHotkey("words001", {Text: "D:\a E:\b"})
            eq("{query1} {query2}: the words of the selection", ran.Length "|" ran[9].Arguments, "9|/c copy D:\a E:\b")
            eq("summary names the command", InStr(HotkeyEditor.Summary(Map("Key", "^!n", "Action", "custom:plain001", "WinTitle", "")), "Notepad") > 0, true)
            eq("summary of a deleted command: its Id", InStr(HotkeyEditor.Summary(Map("Key", "^!n", "Action", "custom:gone0001", "WinTitle", "")), "custom:gone0001") > 0, true)
            eq("editor keeps the action", HotkeyEditor.Normalize(Map("Key", "^!n", "Action", "custom:plain001"))["Action"], "custom:plain001")
        } finally {
            ActionCatalog.DefineProp("RunDefault", savedRun), App.DefineProp("Notify", savedNotify), SearchWindow.DefineProp("Show", savedShow)
            AppSettings.Data["CustomCommands"] := savedCommands, Usage.Days := savedUsage
            if IsSet(savedClip)
                A_Clipboard := savedClip
        }
    }

    ; The hotkey edit window: old forms shown as Search, the summary line, and every control inside the window in every language
    ; "Detect...": the line chosen fills the box and selects "Only in windows matching"; Cancel changes nothing. (Clicks: PreferencesTests.DetectButton)
    static _HotkeyEditorPick(eq, ui, lang) {
        target := WindowPicker._targets[ui.Pick.Hwnd], info := {Exe: "notepad.exe", Class: "Notepad", Title: "Packing List", SelfDrawn: false}
        state := () => ui.All.Value ui.Only.Value " " ui.WinTitle.Value, was := ui.WinTitle.Value
        ui.All.Value := 1
        target.OnPick.Call(info), WindowPicker.CloseChooser()
        eq(lang " Detect, cancelled: as before", target.Click " " state(), "1 10 " was)
        target.OnPick.Call(info), WindowPicker._chooser.List.Modify(3, "Select Focus"), WindowPicker._Choose()
        eq(lang " Detect: the line chosen, only in it", state(), "01 Packing List")
        eq(lang " Detect: the summary follows", ui.SummaryText.Value, HotkeyEditor.Summary(HotkeyEditor.Read(ui)))
        ui.WinTitle.Value := was
    }

    static HotkeyEditorWindow() {
        eq := (n, a, e) => TestRunner.Equal("HotkeyEditorWindow." n, a, e)
        item := HotkeyEditor.Normalize(Map("Key", "^!a", "Action", "Activate", "WinTitle", ""))   ; the 2.x name of Show
        eq("old Show: an empty search", item["Action"] "|" item["SearchText"], "Search|")
        item := HotkeyEditor.Normalize(Map("Key", "^!r", "Action", "Reindex"))
        eq("old command name", item["Action"] "|" item["WinTitle"], "RebuildIndex|")
        eq("unknown action kept as it is", HotkeyEditor.Normalize(Map("Key", "^!x", "Action", "FutureCommand"))["Action"] "|" HotkeyEditor.ActionName("FutureCommand", []), "FutureCommand|FutureCommand")
        savedLang := I18n.Lang
        I18n.Init("en")
        eq("summary search", HotkeyEditor.Summary(Map("Key", "^!f", "Action", "Search", "SearchText", "folder {selection}", "WinTitle", ""))
            , 'Ctrl+Alt+F opens ALTRun and searches "folder <selected text>" in all programs.')
        eq("summary empty search, ALTRun", HotkeyEditor.Summary(Map("Key", "~^r", "Action", "Search", "SearchText", "", "WinTitle", "ALTRun"))
            , "Ctrl+R opens ALTRun only in the ALTRun search window.")
        lockName := ""
        for command in SystemProvider.Commands()                            ; the names as the command list has them (made once, in the language of that time)
            if (command["Id"] = "Lock")
                lockName := command["Title"]
        eq("summary command in a window", HotkeyEditor.Summary(Map("Key", "^!t", "Action", "Lock", "WinTitle", "ahk_class CabinetWClass"))
            , 'Ctrl+Alt+T runs "' lockName '" only in windows matching ahk_class CabinetWClass.')
        eq("summary no key", HotkeyEditor.Summary(Map("Key", "", "Action", "Search")), I18n.T("HotkeyEditor.Summary.NoKey"))
        owner := Gui()
        for language in I18n.Languages() {
            I18n.Init(language[1])
            ui := HotkeyEditor.Build(owner, Map("Key", "^!f", "Action", "Search", "SearchText", "folder {selection}", "WinTitle", "ahk_exe WINWORD.EXE"), Map())
            g := ui.Gui
            g.Show("Hide")
            WinGetClientPos(, , &clientW, &clientH, g.Hwnd)
            right := 0, bottom := 0
            for ctrl in g {
                ctrl.GetPos(&x, &y, &w, &h)
                right := Max(right, x + w), bottom := Max(bottom, y + h)
            }
            TestRunner.True("HotkeyEditorWindow." language[1] " fits (" right " x " bottom " in " clientW " x " clientH ")", right <= clientW && bottom <= clientH)
            eq(language[1] " title", g.Title, I18n.T("HotkeyEditor.TitleEdit"))
            eq(language[1] " read back", HotkeyEditor.Read(ui)["Action"] "|" HotkeyEditor.Read(ui)["SearchText"] "|" HotkeyEditor.Read(ui)["WinTitle"] "|" ui.Only.Value
                , "Search|folder {selection}|ahk_exe WINWORD.EXE|1")
            eq(language[1] " summary shown", ui.SummaryText.Value, HotkeyEditor.Summary(HotkeyEditor.Read(ui)))
            for name in ["KeyHint", "Detail", "SummaryText"]                 ; command names and targets
                eq(language[1] " & is shown: " name, ControlGetStyle(ui.%name%.Hwnd) & 0x80, 0x80)   ; SS_NOPREFIX
            eq(language[1] " insert is a drop-down", ControlGetStyle(ui.Insert) & 0xF, 12)   ; BS_SPLITBUTTON
            for ctrl in g                                                   ; the hotkey hint on one line, the check box beside the box
                if (ctrl.Type = "Text" && ctrl.Text = I18n.T("Prefs.HotkeyHint")) {
                    ctrl.GetPos(, , &hintW)
                    TestRunner.True("HotkeyEditorWindow." language[1] " hotkey hint on one line (" Win.TextExtent(ctrl.Hwnd, ctrl.Text) " <= " hintW ")", Win.TextExtent(ctrl.Hwnd, ctrl.Text) <= hintW)
                }
            ui.Key.GetPos(&keyX, &keyY, &keyW), ui.Pass.GetPos(&passX, &passY)
            TestRunner.True("HotkeyEditorWindow." language[1] " keep-function box beside the hotkey box", passX > keyX + keyW && Abs(passY - keyY) <= 4)
            eq(language[1] " action name", ui.Action.Value, I18n.T("HotkeyEditor.Action.Search"))
            ui.Action.GetPos(&actionX, &actionY, &actionW), ui.Choose.GetPos(&chooseX, &chooseY)
            ui.WinTitle.GetPos(&titleX, &titleY, &titleW, &titleH), ui.Pick.GetPos(&pickX, &pickY, , &pickH)   ; Detect... right of "Works in"
            TestRunner.True("HotkeyEditorWindow." language[1] " Detect beside the window box, under Choose", pickX = chooseX && pickX > titleX + titleW && Abs((pickY + pickH / 2) - (titleY + titleH / 2)) <= 2)
            ui.Choose.GetPos(, , &chooseW), ui.Pick.GetPos(, , &pickW), pickText := Win.TextExtent(ui.Pick.Hwnd, ui.Pick.Text)
            TestRunner.True("HotkeyEditorWindow." language[1] " Detect as wide as Choose, its icon and text fit (" pickText " in " pickW ")", pickW = chooseW && pickText + Win.Scale(16 + 8) <= pickW)
            for ctrl in g                                                   ; the hint under them, below the button
                if (ctrl.Type = "Text" && ctrl.Text = I18n.T("HotkeyEditor.Scope.Hint")) {
                    ctrl.GetPos(, &scopeHintY)
                    TestRunner.True("HotkeyEditorWindow." language[1] " window hint below Detect (" scopeHintY " >= " (pickY + pickH + 4) ")", scopeHintY >= pickY + pickH + 4)
                }
            TestRunner.True("HotkeyEditorWindow." language[1] " Choose beside the action box", chooseX > actionX + actionW && Abs(chooseY - actionY) <= 4)
            ProviderTests._HotkeyEditorPick(eq, ui, language[1])
            ui.SetAction.Call("ToggleWindow")                               ; Show / hide: no search text
            eq(language[1] " read without search", HotkeyEditor.Read(ui)["Action"] "|" HotkeyEditor.Read(ui)["SearchText"] "|" ui.SearchText.Enabled, "ToggleWindow||0")
            eq(language[1] " detail", ui.Detail.Value, I18n.T("HotkeyEditor.Detail.Toggle"))
            eq(language[1] " no clash: how to record a hotkey", ui.KeyHint.Value, I18n.T("Prefs.HotkeyHint"))
            eq(language[1] " the line under the box: one line, ends in ...", ControlGetStyle(ui.KeyHint) & 0x400F, 0x400C)   ; SS_ENDELLIPSIS | SS_LEFTNOWORDWRAP
            g.Destroy()
            ; a clash: said on the line under the hotkey box, in place of how to record one; the hotkey being edited isn't a clash with itself
            editing := Map("Key", "^!f", "Action", "Lock", "WinTitle", "")
            inUse := [{Key: "!Space", Label: I18n.T("Prefs.Hotkey"), WinTitle: "", Entry: ""}, {Key: "^!f", Label: "x", WinTitle: "", Entry: editing}
                , {Key: "~^!F", Label: I18n.T("Prefs.Page.Hotkeys") " (" I18n.T("Prefs.Hotkey.Search", "folder {selection} with a rather long search text") ")", WinTitle: "", Entry: ""}]
            ui := HotkeyEditor.Build(owner, editing, editing, "", [], inUse)
            g := ui.Gui
            g.Show("Hide")
            eq(language[1] " clash shown", ui.KeyHint.Value, I18n.T("HotkeyEditor.Clash", inUse[3].Label))
            ui.Key.GetPos(, &keyY, , &keyH), ui.KeyHint.GetPos(, &hintY)
            TestRunner.True("HotkeyEditorWindow." language[1] " clash right under the hotkey box", hintY >= keyY + keyH && hintY <= keyY + keyH + 10)
            ui.Only.Value := 1, ui.WinTitle.Value := "ahk_exe notepad.exe"
            ui.SetAction.Call("Lock")                                       ; the window checks again (as on any change)
            eq(language[1] " only in a window: no clash with global ones", ui.KeyHint.Value, I18n.T("Prefs.HotkeyHint"))
            g.Destroy()
        }
        ; a taskbar button only for an editor of the hidden owner (opened from the search window: an owned window has none)
        appWindow(ownerGui) {
            ui := HotkeyEditor.Build(ownerGui, Map("Key", "^!f", "Action", "Search"), Map())
            result := (WinGetExStyle(ui.Gui.Hwnd) & 0x40000 ? "button" : "none") " " (DllCall("GetWindow", "Ptr", ui.Gui.Hwnd, "UInt", 4, "Ptr") = ownerGui.Hwnd)
            ui.Gui.Destroy()
            return result
        }
        eq("editor of another window: no taskbar button of its own", appWindow(owner), "none 1")
        if !IsObject(PreferencesWindow.Gui)
            eq("editor of the hidden owner: on the taskbar", appWindow(ItemEditor.Owner()), "button 1")
        owner.Destroy()
        I18n.Init(savedLang)
    }

    ; A hotkey that the same key press of another one also triggers in the same windows (the red line of the edit window)
    static HotkeyEditorClash() {
        eq := (n, a, e) => TestRunner.Equal("HotkeyEditorClash." n, a, e)
        label(clash) => IsObject(clash) ? clash.Label : ""
        inUse := [{Key: "!Space", Label: "show", WinTitle: "", Entry: ""}
            , {Key: "^!c", Label: "clipboard", WinTitle: "", Entry: ""}
            , {Key: "^!t", Label: "terminal", WinTitle: "ahk_class CabinetWClass", Entry: ""}]
        hk(key, winTitle := "") => Map("Key", key, "Action", "Lock", "WinTitle", winTitle)
        eq("same key", label(HotkeyEditor.Clash(hk("!Space"), inUse)), "show")
        eq("~ and order of modifiers don't matter", label(HotkeyEditor.Clash(hk("~!^C"), inUse)), "clipboard")
        eq("left Alt is one of either Alt", label(HotkeyEditor.Clash(hk("<!Space"), inUse)), "show")
        eq("other key", label(HotkeyEditor.Clash(hk("!r"), inUse)), "")
        eq("no key", label(HotkeyEditor.Clash(hk(""), inUse)), "")
        eq("limited to a window over a global one: fine", label(HotkeyEditor.Clash(hk("!Space", "ahk_exe notepad.exe"), inUse)), "")
        eq("the same window", label(HotkeyEditor.Clash(hk("^!T", " ahk_class CabinetWClass"), inUse)), "terminal")
        eq("a global one over one limited to a window: fine", label(HotkeyEditor.Clash(hk("^!t"), inUse)), "")

        ; the hotkeys in use: the fixed ones as settings, custom ones named as in the list (window-limited ones too); the one being edited left out
        savedLang := I18n.Lang
        I18n.Init("en")
        data := AppSettings.Defaults()
        data["CustomCommands"] := [Map("Id", "plain001", "Title", "Notepad", "Type", "File", "Target", "notepad.exe")]
        own := Map("Key", "^!n", "Action", "custom:plain001", "WinTitle", "")
        data["Hotkeys"] := [own, Map("Key", "^!t", "Action", "custom:plain001", "WinTitle", "ahk_exe code.exe")]
        list := PreferencesWindow.AllHotkeys(data)
        keys := ""
        for each in list
            keys .= each.Key "/" each.WinTitle "|"
        eq("all hotkeys", keys, "!Space/|!r/|^!\/|^!c/|PrintScreen/|^!n/|^!t/ahk_exe code.exe|")
        eq("custom one named as in the list", list[6].Label, "Hotkeys (Run: Notepad)")
        others := HotkeyEditor._Others(list, own)
        eq("the one being edited left out", others.Length, list.Length - 1)
        eq("not a clash with itself", label(HotkeyEditor.Clash(own, others)), "")
        eq("a new one with its keys", label(HotkeyEditor.Clash(hk("^!n"), HotkeyEditor._Others(list, ""))), "Hotkeys (Run: Notepad)")
        eq("the boxes not applied yet", PreferencesWindow.AllHotkeys(data, (path) => (path = "General.Hotkey") ? "#Space" : PreferencesWindow.GetPath(data, path))[1].Key, "#Space")
        data["Features"]["Clipboard"]["Enabled"] := false
        keys := ""
        for each in PreferencesWindow._GlobalHotkeys(data)
            keys .= each.Key "|"
        eq("global ones; clipboard history off", keys, "!Space|!r|^!\|PrintScreen|^!n|")

        ; the hotkeys set on other pages (the Hotkeys page's "Other hotkeys"): of the features that are on, also with no key set (#1153), with the page they are set on
        list := ""
        row := (each) => each.Key "/" StrReplace(each.Page, "Prefs.Page.") "/" (each.Global ? "all" : "some") "|"
        data["Features"]["Clipboard"]["Enabled"] := true
        data["Extensions"]["QuickSwitch"]["Enabled"] := true, data["Extensions"]["QuickSwitch"]["Hotkey"] := "^g", data["Extensions"]["QuickSwitch"]["MenuHotkey"] := "^+g"
        data["Extensions"]["AutoDate"]["Enabled"] := true, data["Extensions"]["AutoDate"]["Hotkey"] := "^d"
        data["Features"]["Snippets"]["Hotkey"] := "^!s"                     ; lists all snippets (#889)
        for each in PreferencesWindow.OtherHotkeys(data)
            list .= row(each)
        eq("other hotkeys, all on", list, "!Space/General/all|!r/General/all|^!\/Selection/all|/Selection/all|^!c/Clipboard/all|^!s/Snippets/all|PrintScreen/Screenshot/all|^g/QuickSwitch/some|^+g/QSPanel/some|^d/DateStamp/some|")
        eq("other hotkeys: what each is for", PreferencesWindow.OtherHotkeys(data)[5].Purpose "|" PreferencesWindow.OtherHotkeys(data)[6].Purpose "|" PreferencesWindow.OtherHotkeys(data)[10].Purpose, "Clipboard history|All snippets|Add the date")
        data["Features"]["Clipboard"]["Enabled"] := false, data["Extensions"]["QuickSwitch"]["Enabled"] := false, data["Extensions"]["AutoDate"]["Enabled"] := false
        data["Features"]["Snippets"]["Enabled"] := false
        data["General"]["SecondaryHotkey"] := ""
        list := ""
        for each in PreferencesWindow.OtherHotkeys(data)
            list .= row(each)
        eq("other hotkeys: features off not listed, an empty box is", list, "!Space/General/all|/General/all|^!\/Selection/all|/Selection/all|PrintScreen/Screenshot/all|")
        without := 0
        for each in PreferencesWindow.AllHotkeys(data)
            without += each.Key = ""
        eq("all hotkeys (what the clash check looks at): none without a key", without, 0)
        list := ""
        for each in PreferencesWindow.OtherHotkeys(data, (path) => (path = "Extensions.AutoDate.Enabled") ? true : PreferencesWindow.GetPath(data, path))
            list .= row(each)
        eq("other hotkeys: as the boxes are now (not applied yet)", list, "!Space/General/all|/General/all|^!\/Selection/all|/Selection/all|PrintScreen/Screenshot/all|^d/DateStamp/some|")
        I18n.Init(savedLang)
    }

    ; Choosing a hotkey's command: the names and the line below the name, the list (order, filtering), and the window in every language
    static HotkeyCommandPicker() {
        eq := (n, a, e) => TestRunner.Equal("HotkeyCommandPicker." n, a, e)
        savedLang := I18n.Lang
        I18n.Init("en")
        commands := [
            Map("Id", "plain001", "Title", "Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "np")
          , Map("Id", "query001", "Title", "Google", "Type", "Url", "Target", "https://www.google.com/search?q={query}", "Arguments", "", "Keyword", "gg")
          , Map("Id", "types001", "Title", "Open in Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "", "ContentTypes", "Text files")
          , Map("Title", "Just added", "Type", "File", "Target", "calc.exe", "Arguments", "", "Keyword", "ja")]   ; added in Preferences, no Id yet

        eq("name: custom", HotkeyEditor.ActionName("custom:plain001", commands), "Notepad")
        eq("name: deleted", HotkeyEditor.ActionName("custom:gone0001", commands), "(deleted command) custom:gone0001")
        eq("name: own", HotkeyEditor.ActionName("Search", commands), I18n.T("HotkeyEditor.Action.Search"))
        eq("summary from the commands given", InStr(HotkeyEditor.Summary(Map("Key", "^!g", "Action", "custom:query001", "WinTitle", ""), commands), '"Google"') > 0, true)
        detail := HotkeyEditor.ActionDetail("custom:plain001", commands)
        eq("detail: plain", detail.Text "|" detail.Missing, "Custom command · notepad.exe · doesn't use the selection|0")
        eq("detail: {query}", HotkeyEditor.ActionDetail("custom:query001", commands).Text, "Custom command · https://www.google.com/search?q={query} · " I18n.T("HotkeyEditor.Detail.Query"))
        eq("detail: content types", HotkeyEditor.ActionDetail("custom:types001", commands).Text, "Custom command · notepad.exe · " I18n.T("HotkeyEditor.Detail.Types"))
        detail := HotkeyEditor.ActionDetail("custom:gone0001", commands)
        eq("detail: deleted", detail.Text "|" detail.Missing, I18n.T("HotkeyEditor.Detail.Missing") "|1")

        choices := CommandPicker.Choices(commands, [])
        eq("own first, then custom (with an Id), then system", choices[1].Id "|" choices[2].Id "|" choices[3].Id "|" choices[5].Id "|" choices[6].Kind
            , "Search|ToggleWindow|custom:plain001|custom:types001|" I18n.T("CommandPicker.Kind.System"))
        ids(list) => list.Length ? list[1].Id : ""
        firstOf(list, kind) {
            for choice in list
                if (choice.Kind = kind)
                    return choice.Id
            return ""
        }
        eq("filter all", CommandPicker.Filter(choices, "  ").Length, choices.Length)
        eq("filter by keyword", ids(CommandPicker.Filter(choices, "gg")), "custom:query001")
        filtered := CommandPicker.Filter(choices, "notepad")
        eq("filter: best first within a kind", firstOf(filtered, I18n.T("CommandPicker.Kind.Custom")), "custom:plain001")
        eq("filter: system commands by English name", firstOf(CommandPicker.Filter(choices, "lock"), I18n.T("CommandPicker.Kind.System")), "Lock")
        eq("filter: nothing", CommandPicker.Filter(choices, "zzqqxx").Length, 0)

        AppSettings.EnsureIds(Map("CustomCommands", commands))              ; what Choose does first
        eq("a new command gets an Id to be chosen", AppSettings.IsId(commands[4]["Id"]) "|" (CommandPicker.Choices(commands, []).Length = choices.Length + 1), "1|1")

        owner := Gui()
        for language in I18n.Languages() {
            I18n.Init(language[1])
            ui := CommandPicker.Build(owner, "custom:types001", commands)
            g := ui.Gui
            g.Show("Hide")
            WinGetClientPos(, , &clientW, &clientH, g.Hwnd)
            right := 0, bottom := 0
            for ctrl in g {
                ctrl.GetPos(&x, &y, &w, &h)
                right := Max(right, x + w), bottom := Max(bottom, y + h)
            }
            TestRunner.True("HotkeyCommandPicker." language[1] " fits (" right " x " bottom " in " clientW " x " clientH ")", right <= clientW && bottom <= clientH)
            eq(language[1] " current selected", CommandPicker.Selected(ui), "custom:types001")
            total := 0
            Loop 3
                total += SendMessage(0x101D, A_Index - 1, 0, ui.List)        ; LVM_GETCOLUMNWIDTH
            ui.List.GetPos(, , &listW)
            TestRunner.True("HotkeyCommandPicker." language[1] " columns fit without a horizontal scroll bar (" total " < " listW ")", total < listW - SysGet(2))   ; SM_CXVSCROLL
            row := ui.List.GetNext()
            eq(language[1] " down key moves in the list", CommandPicker._OnKeyDown(ui, 0x28, 0, 0x100, ui.Search.Hwnd) "|" ui.List.GetNext(), "0|" (row + 1))
            eq(language[1] " other keys stay in the box", CommandPicker._OnKeyDown(ui, 0x41, 0, 0x100, ui.Search.Hwnd) "|" ui.List.GetNext(), "|" (row + 1))
            ui.Release.Call()
            g.Destroy()
        }
        owner.Destroy()
        I18n.Init(savedLang)
    }

    ; Preferences → Hotkeys shows what each hotkey runs by name, a deleted custom command in red; deleting a command deletes its hotkeys
    static HotkeyCommandList() {
        eq := (n, a, e) => TestRunner.Equal("HotkeyCommandList." n, a, e)
        savedLang := I18n.Lang
        I18n.Init("en")
        commands := [Map("Id", "plain001", "Title", "Notepad", "Type", "File", "Target", "notepad.exe", "Arguments", "", "Keyword", "np")
                   , Map("Id", "other001", "Title", "Calculator", "Type", "File", "Target", "calc.exe", "Arguments", "", "Keyword", "")]
        runKey := Map("Key", "^!n", "Action", "custom:plain001", "WinTitle", "")
        gone := Map("Key", "^!q", "Action", "custom:gone0001", "WinTitle", "")
        eq("custom command", HotkeyEditor.ListText(runKey, commands), "Run: Notepad")
        eq("deleted command", HotkeyEditor.ListText(gone, commands), "(deleted command) custom:gone0001")
        eq("system command by name", HotkeyEditor.ListText(Map("Key", "^!t", "Action", "TerminalHere"), commands), HotkeyEditor.ActionName("TerminalHere"))
        eq("show / hide", HotkeyEditor.ListText(Map("Key", "^!h", "Action", "ToggleWindow"), commands), "Show / hide ALTRun")
        eq("old Show: an empty search", HotkeyEditor.ListText(Map("Key", "^!s", "Action", "Show"), commands), "Search in ALTRun")
        eq("missing", HotkeyEditor.IsMissing(runKey, commands) "|" HotkeyEditor.IsMissing(gone, commands) "|" HotkeyEditor.IsMissing(Map("Action", "Lock"), commands), "0|1|0")

        savedWorking := PreferencesWindow.Working
        PreferencesWindow.Working := Map("CustomCommands", commands, "Hotkeys", [runKey, gone])
        try {
            eq("list cell: the commands being edited", PrefsForm.Cell(runKey, "Action"), "Run: Notepad")
            eq("row color: red only when deleted", PrefsListPages.HotkeyRowColor(runKey) "|" PrefsListPages.HotkeyRowColor(gone), "|" 0x1C2BC4)
        } finally
            PreferencesWindow.Working := savedWorking

        hotkeys := [runKey, gone, Map("Key", "^!m", "Action", "custom:plain001", "WinTitle", "ahk_exe WINWORD.EXE"), Map("Key", "^!c", "Action", "custom:other001")]
        eq("hotkeys of a command", CustomCommandProvider.HotkeysFor(commands[1], hotkeys).Length, 2)
        eq("question names them", CustomCommandProvider.DeleteQuestion(commands[1], hotkeys), "Delete 'Notepad'?`n`nThe hotkeys that run it are deleted too: Ctrl+Alt+N, Ctrl+Alt+M")
        eq("no hotkey: the usual question", CustomCommandProvider.DeleteQuestion(Map("Id", "none0001", "Title", "X"), hotkeys), "")
        eq("several: the hotkeys of all of them", CustomCommandProvider.DeleteManyNote([commands[1], Map("Id", "none0001"), Map("Id", "other001")], hotkeys)
            , "The hotkeys that run them are deleted too: Ctrl+Alt+N, Ctrl+Alt+M, Ctrl+Alt+C")
        eq("several, no hotkey: no note", CustomCommandProvider.DeleteManyNote([Map("Id", "none0001"), Map("Title", "no Id")], hotkeys), "")
        removed := CustomCommandProvider.RemoveHotkeys(commands[1], hotkeys)
        eq("removed in place", removed.Length "|" hotkeys.Length "|" hotkeys[1]["Action"] "|" hotkeys[2]["Action"], "2|2|custom:gone0001|custom:other001")

        ; Ctrl+Del in the results: the command and its hotkeys go, the hotkeys are turned off, the settings saved
        savedCommands := AppSettings.Data["CustomCommands"], savedHotkeys := AppSettings.Data["Hotkeys"], savedFile := AppSettings.File
        savedUnregister := App.GetOwnPropDesc("UnregisterHotkey")
        turnedOff := []
        App.DefineProp("UnregisterHotkey", {Call: (this, entry) => turnedOff.Push(entry["Key"])})
        AppSettings.File := A_Temp "\ALTRunTest.json"                     ; deleting saves the settings: write to a temporary file
        try {
            AppSettings.Data["CustomCommands"] := [commands[1].Clone(), commands[2].Clone()]
            AppSettings.Data["Hotkeys"] := [runKey.Clone(), Map("Key", "^!c", "Action", "custom:other001", "WinTitle", "")]
            item := {Source: AppSettings.Data["CustomCommands"][1], Title: "Notepad"}
            eq("search prompt names the hotkey", CustomCommandProvider.DeletePrompt(item), "Delete 'Notepad'?`n`nThe hotkeys that run it are deleted too: Ctrl+Alt+N")
            eq("search prompt without hotkeys", CustomCommandProvider.DeletePrompt({Source: Map("Id", "none0001", "Title", "Paint"), Title: "Paint"}), I18n.T("Search.ConfirmDelete", "Paint"))
            CustomCommandProvider.DeleteItem(item)
            eq("deleted with its hotkey, turned off", AppSettings.CustomCommands.Length "|" AppSettings.Hotkeys.Length "|" AppSettings.Hotkeys[1]["Key"] "|" turnedOff.Length "|" turnedOff[1], "1|1|^!c|1|^!n")
        } finally {
            App.DefineProp("UnregisterHotkey", savedUnregister)
            AppSettings.Data["CustomCommands"] := savedCommands, AppSettings.Data["Hotkeys"] := savedHotkeys, AppSettings.File := savedFile
            try FileDelete(A_Temp "\ALTRunTest.json")
            CustomCommandProvider._ResetNarrowing()
        }
        App.UnregisterHotkey(Map("Key", "^!F24", "WinTitle", "ALTRun"))      ; never registered: no error
        I18n.Init(savedLang)
    }

    static DefaultExamples() {
        eq := (n, a, e) => TestRunner.Equal("DefaultExamples." n, a, e)
        defaults := AppSettings.Defaults()
        types := Map()
        for command in defaults["CustomCommands"]
            types[command["Type"]] := true
        for commandType in ["File", "Folder", "Command", "Url"]
            eq("command type " commandType, types.Has(commandType), true)
        keywords := Map()
        for snippet in defaults["Snippets"] {
            TestRunner.True("DefaultExamples.snippet keyword " snippet["Name"], snippet["Keyword"] != "" && !keywords.Has(snippet["Keyword"]))
            keywords[snippet["Keyword"]] := true
            unknown := RegExReplace(snippet["Text"], "\{(date|time|datetime|clipboard|cursor)\}")
            eq("snippet placeholders " snippet["Name"], RegExMatch(unknown, "\{\w+\}"), 0)
        }
        TestRunner.True("DefaultExamples.snippets for email", keywords.Has("sig") && keywords.Has("thx"))
        eq("second hotkey", defaults["General"]["SecondaryHotkey"], "!r")
        commandIds := Map()
        for command in SystemProvider.Commands()
            commandIds[command["Id"]] := true
        commandIds["Search"] := true                                        ; the Ids only for hotkeys
        scopes := ""
        prefixes := ""
        for entry in defaults["Hotkeys"] {                                  ; F1 ~ F4 are built into the search window, not custom hotkeys
            TestRunner.True("DefaultExamples.no F-key hotkey " entry["Key"], !RegExMatch(entry["Key"], "i)^F[1-4]$"))
            TestRunner.True("DefaultExamples.hotkey action " entry["Action"], commandIds.Has(entry["Action"]))
            eq("hotkey key order " entry["Key"], HotkeyBox.Compose(RegExReplace(entry["Key"], "i)\w+$"), RegExReplace(entry["Key"], "^[\^!+#]+")), entry["Key"])   ; as Preferences would record it
            scopes .= (entry["WinTitle"] = "" ? "global" : entry["WinTitle"] = "ALTRun" ? "altrun" : "window") " "
            if (entry["Action"] = "Search")
                prefixes .= entry["SearchText"] "|"
        }
        eq("hotkey examples: global, one program, ALTRun", scopes, "global global global global window altrun ")
        eq("hotkey examples: Search with the selected text", prefixes, "folder {selection}|recent |doc {selection}|")
        eq("hotkey search text: Search types it", App.HotkeySearchText(Map("Key", "^!f", "Action", "Search", "SearchText", "folder {selection}", "WinTitle", "")), "folder {selection}")
        eq("hotkey search text: only for Search", App.HotkeySearchText(Map("Key", "^!f", "Action", "Lock", "SearchText", "folder ")), "")
        eq("hotkey search text: none set", App.HotkeySearchText(Map("Key", "^!f", "Action", "Search")), "")
        eq("hotkey plain Show stays", App.HotkeyActionId(Map("Key", "^!f", "Action", "Show")), "Show")
        eq("no mouse hotkeys by default (no mouse hook)", App.UsesMouseHotkeys(defaults["Hotkeys"]), false)
        help := ""
        for item in HelpProvider.Items()
            help .= item.Id " "
        eq("help lists F1 and F4", (InStr(help, "About ") && InStr(help, "EditJson ")) ? 1 : 0, 1)
        eq("hotkey action shows its search text", PrefsForm.Cell(Map("Key", "^!f", "Action", "Search", "SearchText", "folder {selection}"), "Action"), I18n.T("Prefs.Hotkey.Search", "folder {selection}"))
        eq("hotkey action without text", PrefsForm.Cell(Map("Key", "^!f", "Action", "Search", "SearchText", " "), "Action"), I18n.T("HotkeyEditor.Action.Search"))
        eq("hotkey search text only for Search; a system command by name", PrefsForm.Cell(Map("Key", "^!f", "Action", "Lock", "SearchText", "folder "), "Action"), HotkeyEditor.ActionName("Lock"))
        eq("command target shows arguments", PrefsForm.Cell(Map("Target", "cmd.exe", "Arguments", "/k ipconfig /all"), "Target"), "cmd.exe /k ipconfig /all")
        eq("url type name", I18n.Strings["Prefs.Type.Url"], "Web address / link")
        ids := Map()
        for command in SystemProvider.Commands()
            ids[command["Id"]] := true
        eq("about command exists", ids.Has("About"), true)
        eq("auto switch exclude default", defaults["Extensions"]["QuickSwitch"]["AutoSwitchExclude"].Length, 0)
        eq("address bar dialogs default (WeCom, #600)", TextTools.JoinList(defaults["Extensions"]["QuickSwitch"]["AddressBarDialogs"], ","), "ahk_exe WXWork.exe")
        saved := ["ahk_exe WXWork.exe", "ahk_exe sample.exe"]               ; as in an ALTRun.json saved earlier: QQ (#1010) comes with the program
        eq("address bar dialogs: the saved list and QQ", TextTools.JoinList(QuickSwitch.AddressBarWindows(Map("AddressBarDialogs", saved)), ","), "ahk_exe WXWork.exe,ahk_exe sample.exe,ahk_exe QQ.exe")
        eq("address bar dialogs: the saved list itself unchanged", saved.Length, 2)
        eq("address bar dialogs: no list saved", TextTools.JoinList(QuickSwitch.AddressBarWindows(Map()), ","), "ahk_exe QQ.exe")
        eq("standard dialogs default", defaults["Extensions"]["QuickSwitch"]["StandardDialogs"] "|" defaults["Extensions"]["QuickSwitch"]["DialogWindows"].Length, "1|0")
    }

    ; Switching windows: another process shows a window, "w title" finds it, then it is closed; our own windows aren't listed
    static WindowSwitch() {
        eq := (n, a, e) => TestRunner.Equal("WindowSwitch." n, a, e)
        script := A_Temp "\ALTRun-window-test.ahk", title := "ALTRun Window Test " A_TickCount
        try FileDelete(script)
        FileAppend('#NoTrayIcon`ng := Gui(, "' title '")`ng.OnEvent("Close", (*) => ExitApp())`ng.Show("w300 h120")'
            . '`ng2 := Gui(, "' title ' second")`ng2.Show("x10 y10 w300 h120")`nSetTimer(() => ExitApp(), -20000)', script, "UTF-8")
        Run('"' A_AhkPath '" "' script '"', , , &pid)
        found := WinWait(title, , 10)
        eq("test window shown", found != 0, true)
        WindowProvider._listTime := 0
        items := WindowProvider.Search(SearchQuery("w " SubStr(title, 1, 18)))
        item := ""
        for candidate in items
            if (candidate.Title = title)
                item := candidate
        eq("found by keyword", IsObject(item) ? item.Exclusive "|" InStr(item.Subtitle, "AutoHotkey") : "missing", "1|1")
        WinWait(title " second", , 5)
        WindowProvider._listTime := 0
        both := 0
        for candidate in ProviderRegistry._Dedupe(WindowProvider.Search(SearchQuery("w " SubStr(title, 1, 18))))   ; as the results are merged
            both += InStr(candidate.Title, title) ? 1 : 0
        eq("two windows of one program: both", both, 2)
        all := WindowProvider.Search(SearchQuery("w "))
        own := false
        for candidate in all
            if (candidate.Title = title)
                own := true
        eq("listed with empty keyword", own, true)
        savedPrevious := App.PreviousWindow                                  ; the window in use comes last (#1154)
        try {
            order := (previous) => (App.PreviousWindow := previous, OrderOfBoth())
            OrderOfBoth() {
                names := ""
                for candidate in WindowProvider.Search(SearchQuery("w "))
                    if (InStr(candidate.Title, title) = 1)
                        names .= (candidate.Title = title) ? "first " : "second "
                return Trim(names)
            }
            eq("the window in use: last", order(WinExist(title " second")), "first second")
            eq("the other one in use", IsObject(item) ? order(item.Source.Hwnd) : "missing", "second first")
        } finally
            App.PreviousWindow := savedPrevious
        test := Gui(, "ALTRun own window " A_TickCount)
        test.Show("w200 h80")
        WindowProvider._listTime := 0
        mine := false
        for window in WindowProvider.List()
            if (window.Hwnd = test.Hwnd)
                mine := true
        eq("own windows not listed", mine, false)
        test.Destroy()
        if IsObject(item) {                                                  ; the actions panel: Window Info, the lines to copy, the title and path, Reveal, close last
            item.Provider := WindowProvider.Id
            titles := ""
            for action in ResultActions.ListFor(item)
                titles .= action.Title "|"
            exe := item.Source.Process
            eq("actions panel: Enter switches (named so, no Run row)", SubStr(titles, 1, StrLen(I18n.T("Action.SwitchWindow")) + 1) "|" InStr(titles, I18n.T("Action.Run") "|"), I18n.T("Action.SwitchWindow") "||0")
            eq("actions panel", InStr(titles, I18n.T("Sys.WindowInfo") "|" I18n.T("Action.CopyLine", "ahk_exe " exe) "|" I18n.T("Action.CopyLine", "ahk_class AutoHotkeyGUI") "|"
                . I18n.T("Action.CopyTitle") "|" I18n.T("Action.CopyPath") "|" I18n.T("Action.Reveal") "|" I18n.T("Sys.HideWindow") "|" I18n.T("Action.CloseWindow") "|") > 0, true)
            actions := WindowProvider.Actions(item)
            saved := ClipboardAll()
            try {
                A_Clipboard := ""
                actions[2].OnRun.Call()                                      ; Copy ahk_exe ...
                eq("copies the line", A_Clipboard, "ahk_exe " exe)
            } finally
                A_Clipboard := saved
            actions[actions.Length].OnRun.Call()                             ; "Close window"
            eq("closed", WinWaitClose(title, , 5), 1)
        }
        try ProcessClose(pid)
        try FileDelete(script)
        AppSettings.Feature("Windows")["InDefaultResults"] := 0
        eq("default results off", WindowProvider.Search(SearchQuery("ALTRun Window")).Length, 0)
        AppSettings.Feature("Windows")["InDefaultResults"] := 1
    }

    ; Hide Window (HiddenWindows), on the windows of another process: one with a palette it owns and a dialog it keeps hidden itself, and
    ; a second one. Hidden with its palette, listed last, shown as it was; handed over by a restart, shown again after quitting or a crash
    static HideWindow() {
        eq := (n, a, e) => TestRunner.Equal("HideWindow." n, a, e)
        script := A_Temp "\ALTRun-hide-test.ahk", title := "ALTRun Hide Test " A_TickCount
        try FileDelete(script)
        FileAppend('#NoTrayIcon`ng := Gui("+Resize", "' title '")`ng.Show("x40 y40 w300 h120")'
            . '`np := Gui("+ToolWindow +Owner" g.Hwnd, "' title ' palette")`np.Show("x60 y60 w120 h60 NA")'
            . '`nd := Gui("+Owner" g.Hwnd, "' title ' dialog")`nd.Show("Hide w120 h60")'
            . '`nc := Buffer(80, 0), NumPut("UInt", 80, c), NumPut("Ptr", DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "user32", "Ptr"), "AStr", "DefWindowProcW", "Ptr"), c, 8), NumPut("Ptr", StrPtr(n := "PseudoConsoleWindow"), c, 64)'
            . '`nDllCall("RegisterClassExW", "Ptr", c), DllCall("CreateWindowExW", "UInt", 0x80, "Str", n, "Ptr", 0, "UInt", 0x90000000, "Int", 0, "Int", 0, "Int", 0, "Int", 0, "Ptr", g.Hwnd, "Ptr", 0, "Ptr", 0, "Ptr", 0, "Ptr")'
            . '`nNumPut("Ptr", StrPtr(m := "Windows.UI.Core.CoreWindow"), c, 64), DllCall("RegisterClassExW", "Ptr", c), DllCall("CreateWindowExW", "UInt", 0, "Str", m, "Str", "start ' title '", "UInt", 0x90000000, "Int", 5, "Int", 300, "Int", 60, "Int", 60, "Ptr", 0, "Ptr", 0, "Ptr", 0, "Ptr", 0, "Ptr")'
            . '`ns := Gui(, "' title ' second")`ns.OnEvent("Close", (*) => s.Destroy())`ns.Show("x400 y40 w300 h120")'
            . '`nt := Gui("+ToolWindow -Caption +AlwaysOnTop", ""), t.Show("x400 y240 w120 h60 NA"), k := Gui("+ToolWindow -Caption +Owner" t.Hwnd, "' title ' toolbar"), k.Show("x400 y310 w120 h30 NA")'
            . '`no := Gui("+ToolWindow -Caption", "' title ' dot"), o.Show("x5 y5 w1 h1 NA")`nSetTimer(() => ExitApp(), -60000)', script, "UTF-8")
        Run('"' A_AhkPath '" "' script '"', , , &pid)
        exact := A_TitleMatchMode, SetTitleMatchMode(3), notices := []
        savedFile := HiddenWindows.File, savedNotify := App.GetOwnPropDesc("Notify"), options := AppSettings.Feature("Windows")
        HiddenWindows.File := A_Temp "\ALTRun-hide-test.json", HiddenWindows.Entries := []
        App.DefineProp("Notify", {Call: (this, text, *) => notices.Push(text)})
        try {
            try FileDelete(HiddenWindows.File)
            second := WinWait(title " second", , 10), main := WinExist(title), palette := WinExist(title " palette")
            DetectHiddenWindows(true), dialog := WinExist(title " dialog"), DetectHiddenWindows(false)
            eq("test windows", (main && palette && dialog && second) != 0, true)
            shown := (hwnds*) => HideShown(hwnds)
            HideShown(hwnds) {
                text := ""
                for hwnd in hwnds
                    text .= DllCall("IsWindowVisible", "Ptr", hwnd) ? 1 : 0
                return text
            }
            search(text) {
                WindowProvider.Forget(), out := ""
                for item in WindowProvider.Search(SearchQuery(text))
                    if (InStr(item.Title, title) = 1)
                        out .= SubStr(item.Source.Title, StrLen(title) + 2) "(" (item.Source.HasProp("Hidden") ? "hidden" : "open") ")"
                return out
            }

            WinMaximize(main)
            eq("the palette hides the window it belongs to", HiddenWindows.Hide(palette), true)
            eq("hidden with its palette", TestUtil.WaitFor(() => shown(main, palette, dialog, second) = "0001"), true)
            eq("notice", notices.Length ? InStr(notices[notices.Length], title) > 0 : "none", true)
            console := WinExist("ahk_class PseudoConsoleWindow ahk_pid " pid)
            eq("the window Windows Terminal owns for a tab isn't hidden", console && shown(console), 1)
            eq("another window has the keyboard", DllCall("IsWindowVisible", "Ptr", DllCall("GetForegroundWindow", "Ptr")), 1)
            eq("listed last", search("w ") "/" search("w second"), "second(open)(hidden)/second(open)")
            eq("only hidden ones", search("w hidden") "/" search("w hidden second") "/" search("w HIDDEN " title), "(hidden)//(hidden)")
            hiddenItem := ""
            for item in WindowProvider.Search(SearchQuery("w hidden"))
                hiddenItem := item
            eq("marked, else as the other windows", hiddenItem.Title "|" hiddenItem.Badge "|" hiddenItem.Subtitle, I18n.T("Win.HiddenTitle", title) "|Hidden|" I18n.T("Win.Subtitle", hiddenItem.Source.Process))
            eq("an open one isn't", WindowProvider.Search(SearchQuery("w " title " second"))[1].Badge, "")
            copied := ""
            for action in WindowProvider.Actions(hiddenItem)
                copied .= (action.Title = I18n.T("Action.CopyTitle")) ? action.Subtitle : ""
            eq("Copy Title: the window's own title", copied, title)
            titles := ""
            for action in WindowProvider.Actions(hiddenItem)
                titles .= action.Title "|"
            eq("no Hide Window on a hidden one", InStr(titles, I18n.T("Sys.HideWindow") "|"), 0)
            hiddenItem.OnRun.Call()
            eq("Enter shows it, the dialog stays hidden", TestUtil.WaitFor(() => shown(main, palette, dialog) = "110"), true)
            eq("still maximized", WinGetMinMax(main), 1)
            eq("off the list", HiddenWindows.List().Length "|" FileExist(HiddenWindows.File) "|" HiddenWindows._hook, "0||0")
            eq("the word without hidden windows is an ordinary one", HiddenWindows.IsListTerm("hidden", &rest), false)

            HiddenWindows.Hide(main)
            entry := HiddenWindows.Entries[1]
            HiddenWindows.CameToFront(main, (entry.At - 50) & 0xFFFFFFFF)
            eq("in front before it was hidden: stays hidden", HiddenWindows.Entries.Length "|" shown(main), "1|0")
            HiddenWindows.CameToFront(second, A_TickCount & 0xFFFFFFFF)
            eq("another window in front: stays hidden", HiddenWindows.Entries.Length "|" shown(main), "1|0")
            HiddenWindows.CameToFront(main, A_TickCount & 0xFFFFFFFF)
            eq("its program brings it to the front: shown", TestUtil.WaitFor(() => shown(main, palette) = "11") "|" HiddenWindows.Entries.Length, "1|0")

            HiddenWindows.Hide(main)
            DllCall("ShowWindow", "Ptr", main, "Int", 8)                      ; as its program would (Chrome does)
            eq("shown by its program: off the list, the palette too", HiddenWindows.List().Length "|" TestUtil.WaitFor(() => shown(main, palette) = "11"), "0|1")

            HiddenWindows.Hide(main), HiddenWindows.Hide(second)
            HiddenWindows.Shutdown("restart -Reloaded")
            eq("a restart hands them over", shown(main, second) "|" JSON.Parse(FileRead(HiddenWindows.File, "UTF-8"))["HandedOver"], "00|1")
            HiddenWindows.Entries := [], HiddenWindows.Init()
            eq("taken over, still hidden", shown(main, second) "|" HiddenWindows.List().Length "|" JSON.Parse(FileRead(HiddenWindows.File, "UTF-8"))["HandedOver"], "00|2|0")
            HiddenWindows.Entries := [], HiddenWindows.Init()                 ; no hand-over this time: ALTRun was killed
            eq("after a crash: shown", TestUtil.WaitFor(() => shown(main, palette, second) = "111") "|" HiddenWindows.Entries.Length "|" FileExist(HiddenWindows.File), "1|0|")
            HiddenWindows.Hide(main)
            HiddenWindows.Shutdown("quit")
            eq("quitting shows them", TestUtil.WaitFor(() => shown(main, palette) = "11") "|" FileExist(HiddenWindows.File), "1|")

            HiddenWindows.Hide(main)
            text := StrReplace(FileRead(HiddenWindows.File, "UTF-8"), HiddenWindows.Entries[1].Started, "1")
            HiddenWindows.ShowAll(), TestUtil.WaitFor(() => shown(main) = "1")
            for name, content in Map("another process with that handle", text, "a damaged file", "{", "other data", '{"Windows": [1, {"Hwnd": "a"}]}') {
                FileAppend(content, HiddenWindows.File, "UTF-8")
                HiddenWindows.Init()
                eq(name ": nothing taken over", HiddenWindows.Entries.Length, 0)
                try FileDelete(HiddenWindows.File)
            }

            HiddenWindows.Hide(second), WinClose(second)
            eq("closed while hidden: off the list", TestUtil.WaitFor(() => !DllCall("IsWindow", "Ptr", second)) "|" search("w ") "|" HiddenWindows.Entries.Length, "1|(open)|0")

            count := notices.Length, options["HideNotice"] := 0, HiddenWindows.Hide(main)
            eq("no notice when turned off", TestUtil.WaitFor(() => shown(main) = "0") "|" (notices.Length - count), "1|0")
            DllCall("ShowWindowAsync", "Ptr", main, "Int", 7)                ; SW_SHOWMINNOACTIVE, as Windows Terminal did
            eq("... but when it shows itself again: off the list, its palette too", TestUtil.WaitFor(() => notices.Length > count) "|" notices[notices.Length] "|" HiddenWindows.Entries.Length "|" TestUtil.WaitFor(() => shown(main, palette) = "11")
                , "1|" I18n.T("Hidden.Back", title) "|0|1")
            options["HideNotice"] := 1
            HiddenWindows.Hide(main), HiddenWindows.ShowAllCommand()
            eq("Show All", TestUtil.WaitFor(() => shown(main) = "1") "|" notices[notices.Length], "1|" I18n.T("Hidden.AllShown", 1))
            HiddenWindows.OpenList()
            eq("Hidden Windows without any", notices[notices.Length], I18n.T("Hidden.None"))
            toolbar := WinExist(title " toolbar"), pinned := DllCall("GetWindow", "Ptr", toolbar, "UInt", 4, "Ptr")   ; a pinned image: no title, not on the taskbar
            eq("a floating window, by the toolbar it owns", HiddenWindows.Hide(toolbar) "|" TestUtil.WaitFor(() => shown(pinned, toolbar) = "00"), "1|1")
            WindowProvider.Forget(), items := WindowProvider.Search(SearchQuery("w hidden")), program := TextTools.Replace(WinGetProcessName(main), "i)\.exe$")
            eq("... its program's name stands for the title", items.Length ? items[1].Title "|" (InStr(notices[notices.Length], program) > 0) : "none", I18n.T("Win.HiddenTitle", program " " HiddenWindows.Entries[1].Time) "|1")
            time := HiddenWindows.Entries[1].Time, WinGetPos(, , &w, &h, pinned)
            eq("... with the time it was hidden, and its size", TextTools.Match(time, "^\d\d:\d\d:\d\d$") "|" (items.Length ? items[1].Subtitle : ""), "1|" I18n.T("Win.Subtitle", WinGetProcessName(main) " - " w " × " h))
            WindowProvider.Forget(), eq("... found by that time", WindowProvider.Search(SearchQuery("w hidden " SubStr(time, 1, 5))).Length, 1)
            HiddenWindows.Shutdown("restart -Reloaded"), HiddenWindows.Entries := [], HiddenWindows.Init()
            eq("... kept by a restart", HiddenWindows.Entries.Length ? HiddenWindows.Entries[1].Time : "none", time)
            if items.Length
                items[1].OnRun.Call()
            eq("... shown again", TestUtil.WaitFor(() => shown(pinned, toolbar) = "11") "|" HiddenWindows.Entries.Length, "1|0")
            mine := Gui(, "ALTRun own window " A_TickCount), mine.Show("w200 h80")
            for name, hwnd in Map("no window", 0, "ALTRun's own", mine.Hwnd, "the desktop", DllCall("GetDesktopWindow", "Ptr"), "a 1-pixel window", WinExist(title " dot"), "the Start menu", WinExist("start " title)
                , "the taskbar", WinExist("ahk_class Shell_TrayWnd"), "the desktop's icons", WinExist("ahk_class Progman"))
                eq("not hidden: " name, HiddenWindows.Hide(hwnd) "|" notices[notices.Length], "0|" I18n.T("Hidden.NoWindow"))
            mine.Destroy()

            for name, key in Map("^!h", "h", "#F9", "F9", "CapsLock & j", "j", "~*LWin", "LWin", "^+", "+", "$h up", "h", "", "")
                eq("key of " name, HiddenWindows.KeyOf(name), key)
            commands := 0
            for command in SystemProvider.Commands()
                commands += command.Has("IsWindow")
            eq("commands", commands, 4)
            found := (*) => HideFound()
            HideFound() {
                for item in SystemProvider.Search(SearchQuery("hide window"))
                    if (item.Source["Id"] = "HideWindow")
                        return true
                return false
            }
            options["Enabled"] := 0
            eq("window switching off: nothing hidden", found() "|" HiddenWindows.Hide(main) "|" shown(main) "|" notices[notices.Length], "0|0|1|" I18n.T("Hidden.Off"))
            options["Enabled"] := 1
            eq("on: the command is found", found(), true)
        } finally {
            options["Enabled"] := options["HideNotice"] := 1, SetTitleMatchMode(exact), DetectHiddenWindows(false)
            HiddenWindows.ShowAll()
            HiddenWindows.File := savedFile, App.DefineProp("Notify", savedNotify)
            try ProcessClose(pid)
            try FileDelete(script)
            try FileDelete(A_Temp "\ALTRun-hide-test.json")
        }
    }

    ; File Explorer tabs in the window list (WindowProvider.ExpandTabs): every tab a result, the tab shown first, then the tab bar's
    ; order; the subtitle is the folder (the tab's name for This PC), Enter shows that tab, Copy Path copies the folder
    static WindowTabs() {
        eq := (n, a, e) => TestRunner.Equal("WindowTabs." n, a, e)
        win(hwnd, title, cls, process := "explorer.exe") => ({Hwnd: hwnd, Title: title, Process: process, Path: "C:\Windows\" process, Class: cls, Keys: [FuzzyMatcher.Key(title)]})
        list := [win(1, "Notes - Notepad", "Notepad", "notepad.exe"), win(2, "B and 2 more tabs - File Explorer", "CabinetWClass")
            , win(3, "Lonely - File Explorer", "CabinetWClass"), win(4, "Docs - File Explorer", "CabinetWClass")]
        tabs := Map(2, [{Tab: 21, Name: "A", Path: "C:\A"}, {Tab: 22, Name: "B", Path: "C:\B"}, {Tab: 23, Name: "This PC", Path: ""}]
            , 3, [{Tab: 31, Name: "Lonely", Path: "D:\Lonely"}])                ; window 4: Shell.Application didn't list it
        out := WindowProvider.ExpandTabs(list, tabs, (hwnd) => (hwnd = 2) ? 22 : 0)
        titles := ""
        for window in out
            titles .= window.Title "/" window.Hwnd "/" (window.HasProp("Tab") ? window.Tab : "-") "|"
        eq("tabs take the window's place, the shown one first", titles, "Notes - Notepad/1/-|B/2/22|A/2/21|This PC/2/23|Lonely/3/31|Docs - File Explorer/4/-|")
        eq("no Shell.Application answer: no change", WindowProvider.ExpandTabs(list, Map(), (h) => 0).Length, 4)
        ; the window in use (#1154): all its tabs after the other open windows, before the hidden ones; the list itself stays as it is
        withHidden := out.Clone(), withHidden.Push({Hwnd: 5, Title: "Gone", Hidden: true})
        orderFor(previous) {
            text := ""
            for window in WindowProvider._InUseLast(withHidden, previous)
                text .= window.Title "|"
            return text
        }
        asListed := "Notes - Notepad|B|A|This PC|Lonely|Docs - File Explorer|Gone|"
        eq("in use: its tabs last", orderFor(2), "Notes - Notepad|Lonely|Docs - File Explorer|B|A|This PC|Gone|")
        eq("in use: a window that isn't listed (the desktop) or none", orderFor(99) "/" orderFor(0), asListed "/" asListed)
        eq("in use: a hidden one stays last", orderFor(5), asListed)
        eq("in use: the list as it was", withHidden[1].Title "|" withHidden.Length, "Notes - Notepad|7")
        item := WindowProvider.ItemFor(out[3], 100, true)
        eq("title and subtitle", item.Title "|" item.Subtitle, "A|" I18n.T("Win.Tab", "C:\A"))
        eq("not a folder: the name", WindowProvider.ItemFor(out[4], 100, true).Subtitle, I18n.T("Win.Tab", "This PC"))
        eq("a window: as before", WindowProvider.ItemFor(out[1], 100, true).Subtitle, I18n.T("Win.Subtitle", "notepad.exe"))
        eq("matched by the tab's name", FuzzyMatcher.BestKey("lonely", out[5].Keys) > 0 && FuzzyMatcher.BestKey("explorer", out[5].Keys) > 0, true)
        savedSelect := ExplorerTabs.GetOwnPropDesc("SelectTab"), shown := []
        ExplorerTabs.DefineProp("SelectTab", {Call: (this, hwnd, tab) => (shown.Push(hwnd ":" tab), false)})
        try {
            tabGui := Gui(, "ALTRun tab test " A_TickCount)
            tabGui.Show("w200 h80")
            tabWindow := {Hwnd: tabGui.Hwnd, Title: "A", Process: "explorer.exe", Path: "", Class: "CabinetWClass", Tab: 21, Folder: "C:\A", Keys: []}
            WindowProvider.ItemFor(tabWindow, 100, true).OnRun.Call()
            eq("Enter shows that tab", shown.Length ? shown[1] : "", tabGui.Hwnd ":21")
            tabGui.Destroy()
        } finally
            ExplorerTabs.DefineProp("SelectTab", savedSelect)
        item.Provider := WindowProvider.Id
        actions := ""
        for action in WindowProvider.Actions(item)
            actions .= action.Title "=" action.Subtitle "|"
        eq("Copy Path: the folder, no Reveal of explorer.exe", InStr(actions, I18n.T("Action.CopyPath") "=C:\A|") > 0 && !InStr(actions, I18n.T("Action.Reveal")), true)
        eq("url to path", ExplorerTabs._UrlPath("file:///C:/A%20b/%E4%B8%AD%25x") "|" ExplorerTabs._UrlPath("file:///C:/" Chr(0x4E2D) "/100%") "|"
            . ExplorerTabs._UrlPath("file://server/share/a") "|" ExplorerTabs._UrlPath(""), "C:\A b\" Chr(0x4E2D) "%x|C:\" Chr(0x4E2D) "\100%|\\server\share\a|")
    }

    ; Keyboard.SwitchToRunning: Enter on a program with a window open switches to it, Shift+Enter starts another (WindowProvider.ProgramWindow)
    static SwitchToRunning() {
        eq := (n, a, e) => TestRunner.Equal("SwitchToRunning." n, a, e)
        prog(arg, arguments := "", extra := "") {
            item := ResultItem("t", "", {Kind: "file", Arg: arg, Arguments: arguments})
            if IsObject(extra)
                for name, value in extra.OwnProps()
                    item.%name% := value
            return item
        }
        found := (item) => WindowProvider.ProgramWindow(item)
        windows := [{Hwnd: 101, Path: "C:\Tools\Other.exe"}, {Hwnd: 102, Path: "C:\Tools\App.exe"}, {Hwnd: 103, Path: "C:\Tools\app.exe"}
            , {Hwnd: 104, Path: A_WinDir "\notepad.exe"}]
        savedOption := AppSettings.Keyboard["SwitchToRunning"], savedList := WindowProvider.GetOwnPropDesc("List")
        savedActivate := WindowProvider.GetOwnPropDesc("Activate"), savedRun := ActionCatalog.GetOwnPropDesc("RunDefault")
        activated := [], ran := []
        WindowProvider.DefineProp("List", {Call: (this) => windows})
        WindowProvider.DefineProp("Activate", {Call: (this, hwnd) => activated.Push(hwnd)})
        ActionCatalog.DefineProp("RunDefault", {Call: (this, item) => ran.Push(item.Arg)})
        try {
            eq("off by default", AppSettings.Defaults()["Keyboard"]["SwitchToRunning"], 0)
            AppSettings.Keyboard["SwitchToRunning"] := 0
            eq("off: never", found(prog("C:\Tools\App.exe")), 0)
            AppSettings.Keyboard["SwitchToRunning"] := 1
            eq("its frontmost window", found(prog("C:\Tools\App.exe")), 102)
            eq("any case, quoted, ..\ resolved", found(prog("c:\tools\APP.EXE")) "|" found(prog('"C:\Tools\App.exe"')) "|" found(prog("C:\Tools\Sub\..\App.exe")), "102|102|102")
            eq("%variables%", found(prog("%SystemRoot%\notepad.exe")), 104)
            eq("not running", found(prog("C:\Tools\New.exe")), 0)
            eq("with arguments: started", found(prog("C:\Tools\App.exe", "D:\a.txt")), 0)
            eq("not a program", found(prog("C:\Tools\a.ahk")) found(prog("C:\Tools\App.exe.txt")) found(prog("shell:AppsFolder\Microsoft.WindowsCalculator_8wekyb3d8bbwe!App")), "000")
            eq("as administrator", found(prog("*RunAs C:\Tools\App.exe")), 0)
            eq("folder / url / own OnRun / {hwnd}", found(prog("C:\Tools", , {Kind: "folder"})) found(prog("https://x.test/App.exe", , {Kind: "url"}))
                . found(prog("C:\Tools\App.exe", , {OnRun: (*) => 0})) found(prog("C:\Tools\App.exe", , {WindowArgs: true})), "0000")
            eq("not an item", found(""), 0)
            eq("a name on PATH", TextTools.Match(WindowProvider.ProgramPath("notepad"), "i)^[a-z]:\\.*\\notepad\.exe$") > 0, true)

            lnkDir := A_Temp "\ALTRunTest_SwitchToRunning"
            try DirDelete(lnkDir, true)
            DirCreate(lnkDir)
            wine := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            try {
                FileCreateShortcut(A_AhkPath, lnkDir "\Plain.lnk")
                FileCreateShortcut(A_AhkPath, lnkDir "\WithArgs.lnk", , "/ErrorStdOut x.ahk")
            }
            if !wine
                eq("shortcuts made", FileExist(lnkDir "\Plain.lnk") != "" && FileExist(lnkDir "\WithArgs.lnk") != "", true)
            if FileExist(lnkDir "\Plain.lnk")
                eq("shortcut: its .exe, not with arguments", WindowProvider.ProgramPath(lnkDir "\Plain.lnk") "|" WindowProvider.ProgramPath(lnkDir "\WithArgs.lnk"), A_AhkPath "|")
            try DirDelete(lnkDir, true)

            ; Enter / Shift+Enter, the status bar
            SearchWindow._RunEnter(prog("C:\Tools\App.exe"))
            eq("Enter: switches", activated.Length "|" (activated.Length ? activated[1] : "") "|" ran.Length, "1|102|0")
            SearchWindow._RunEnter(prog("C:\Tools\App.exe"), 0, true)
            eq("Shift+Enter: starts another", activated.Length "|" ran.Length, "1|1")
            SearchWindow._RunEnter(prog("C:\Tools\New.exe"))
            eq("Enter, not running: starts", activated.Length "|" ran.Length, "1|2")
            eq("status bar", SearchStatusBar.EnterTitle(prog("C:\Tools\App.exe")) "|" SearchStatusBar.EnterTitle(prog("C:\Tools\New.exe"))
                , I18n.T("Action.SwitchWindow") "|" I18n.T("Status.Open"))
            AppSettings.Keyboard["SwitchToRunning"] := 0
            SearchWindow._RunEnter(prog("C:\Tools\App.exe"))
            eq("off: Enter starts", activated.Length "|" ran.Length "|" SearchStatusBar.EnterTitle(prog("C:\Tools\App.exe")), "1|3|" I18n.T("Status.Open"))
        } finally {
            WindowProvider.DefineProp("List", savedList), WindowProvider.DefineProp("Activate", savedActivate), ActionCatalog.DefineProp("RunDefault", savedRun)
            AppSettings.Keyboard["SwitchToRunning"] := savedOption
            WindowProvider._listTime := 0
        }

        ; a real window of another program: AutoHotkey.exe running a script with a window
        script := A_Temp "\ALTRun-switch-test.ahk", title := "ALTRun Switch Test " A_TickCount
        try FileDelete(script)
        FileAppend('#NoTrayIcon`ng := Gui(, "' title '")`ng.OnEvent("Close", (*) => ExitApp())`ng.Show("w300 h120")`nSetTimer(() => ExitApp(), -20000)', script, "UTF-8")
        Run('"' A_AhkPath '" "' script '"', , , &pid)
        try {
            eq("real: window shown", WinWait(title, , 10) != 0, true)
            AppSettings.Keyboard["SwitchToRunning"] := 1
            hwnd := WindowProvider.ProgramWindow(prog(A_AhkPath), true)
            exePath := ""
            try exePath := WinGetProcessPath("ahk_id " hwnd)
            eq("real: a window of that program", (hwnd != 0) "|" exePath, "1|" A_AhkPath)
        } finally {
            AppSettings.Keyboard["SwitchToRunning"] := savedOption
            try ProcessClose(pid)
            try FileDelete(script)
            WindowProvider._listTime := 0
        }
    }

    ; Empty search box: pinned first, then recently opened (deduplicated, limited count); only results that can be opened again are kept
    ; {hwnd} / {pid} in a custom command (#445): left in the result, filled in with the window in front before ALTRun when it runs,
    ; also for pinned / recently used entries; empty when that window is gone
    static WindowPlaceholders() {
        eq := (n, a, e) => TestRunner.Equal("WindowPlaceholders." n, a, e)
        g := Gui("+ToolWindow", "ALTRun window placeholder test")
        g.Show("x-3000 y-3000 w120 h40 NoActivate")
        hwnd := g.Hwnd, pid := DllCall("GetCurrentProcessId")
        eq("fill", ActionCatalog.FillWindow("/c {hwnd} {PID} {Hwnd}", hwnd), "/c " hwnd " " pid " " hwnd)
        eq("nothing to fill", ActionCatalog.FillWindow("/k ping {query}", hwnd), "/k ping {query}")
        eq("no window", ActionCatalog.FillWindow("{hwnd}|{pid}", 0), "|")
        eq("uses window", ActionCatalog.UsesWindow("cmd.exe", "/c {pid}") "|" ActionCatalog.UsesWindow("cmd.exe", "/c {query}"), "1|0")

        command := Map("Title", "Window Info", "Type", "Command", "Target", "cmd.exe", "Arguments", "/c echo {hwnd} {pid}", "Keyword", "wi")
        item := CustomCommandProvider._ToItem(command, 0)
        eq("result keeps placeholders", item.WindowArgs "|" item.Arguments, "1|/c echo {hwnd} {pid}")
        eq("plain command", CustomCommandProvider._ToItem(Map("Title", "t", "Type", "File", "Target", "notepad.exe"), 0).WindowArgs, false)
        eq("path not checked", CustomCommandProvider.CheckTarget(Map("Title", "t", "Type", "File", "Target", "C:\Tools\{pid}.txt")), "Skipped")

        savedPrevious := App.PreviousWindow
        App.PreviousWindow := hwnd
        filled := ActionCatalog.ForWindow(item)
        eq("filled when run", filled.Kind "|" filled.Arg "|" filled.Arguments "|" filled.WindowArgs, "file|cmd.exe|/c echo " hwnd " " pid "|0")
        eq("others unchanged", ActionCatalog.ForWindow(item := ResultItem("a", "", {Kind: "file", Arg: "C:\a{pid}.txt"})) == item, true)

        entry := RecentProvider.Snapshot(CustomCommandProvider._ToItem(command, 0).DefineProp("Provider", {Value: "CustomCommands"}))
        eq("saved with placeholders", entry["Arguments"] "|" entry["WindowArgs"], "/c echo {hwnd} {pid}|1")
        again := RecentProvider.ItemFor(entry, true)
        eq("recent entry filled when run", ActionCatalog.ForWindow(again).Arguments, "/c echo " hwnd " " pid)
        g.Destroy()
        eq("window gone", ActionCatalog.ForWindow(again).Arguments, "/c echo  ")
        App.PreviousWindow := savedPrevious
    }

    static RecentItems() {
        eq := (n, a, e) => TestRunner.Equal("RecentItems." n, a, e)
        defaults := AppSettings.Defaults()["Window"]
        eq("defaults", defaults["ShowPinned"] "|" defaults["ShowFrequent"] "|" defaults["FrequentCount"] "|" defaults["ShowRecent"] "|" defaults["RecentCount"]
            , "1|0|5|0|5")                                                  ; by default only pinned items show
        window := AppSettings.Window
        saved := {Recent: Knowledge.Recent, File: Knowledge.File, SettingsFile: AppSettings.File, ShowPinned: window["ShowPinned"], ShowRecent: window["ShowRecent"]
            , ShowFrequent: window["ShowFrequent"], FrequentCount: window["FrequentCount"]}
        window["ShowFrequent"] := 0
        options := AppSettings.Feature("Recent"), savedPinned := options["Pinned"], savedCount := window["RecentCount"]
        Knowledge.Recent := [], Knowledge.File := A_Temp "\ALTRun-recent-test.json", AppSettings.File := A_Temp "\ALTRun-recent-settings.json"
        options["Pinned"] := [], window["RecentCount"] := 2, window["ShowPinned"] := 1, window["ShowRecent"] := 1
        fileItem := (name) => ResultItem(name, "C:\Docs\" name, {Kind: "file", Arg: "C:\Docs\" name, Uid: "file:" name, Provider: "FileSearch", Icon: "C:\Docs\" name})
        RecentProvider.Remember(fileItem("a.txt"))
        RecentProvider.Remember(fileItem("b.txt"))
        RecentProvider.Remember(fileItem("c.txt"))
        RecentProvider.Remember(fileItem("a.txt"))                               ; opened again: moves to the top, no duplicate
        clip := ResultItem("secret", "", {Kind: "text", Arg: "secret", Uid: "clip:1", Provider: "Clipboard"})
        RecentProvider.Remember(clip)                                        ; the clipboard history isn't kept
        sys := ResultItem("Lock", "", {Uid: "system:Lock", Provider: "System", OnRun: (*) => 0})
        RecentProvider.Remember(sys)
        eq("order", Knowledge.Recent.Length "|" Knowledge.Recent[1]["Uid"] "|" Knowledge.Recent[2]["Uid"] "|" Knowledge.Recent[3]["Uid"], "4|system:Lock|file:a.txt|file:c.txt")
        titles(items) {
            list := ""
            for item in items
                list .= item.Title "|"
            return RTrim(list, "|")
        }
        eq("empty box: recent count", titles(RecentProvider.EmptyResults()), I18n.T("Sys.Lock") "|a.txt")
        options["Pinned"].Push(RecentProvider.Snapshot(fileItem("c.txt")))
        items := RecentProvider.EmptyResults()
        eq("pinned first", titles(items), "c.txt|" I18n.T("Sys.Lock") "|a.txt")
        eq("pinned flag", items[1].Pinned "|" items[2].Pinned "|" items[1].Provider, "1|0|Recent")
        window["ShowPinned"] := 0                                            ; pinned not shown: c.txt only counts as recently used (third, after the 2 shown)
        eq("pinned off", titles(RecentProvider.EmptyResults()), I18n.T("Sys.Lock") "|a.txt")
        window["ShowPinned"] := 1, window["ShowRecent"] := 0
        eq("recent off", titles(RecentProvider.EmptyResults()), "c.txt")
        window["ShowRecent"] := 1
        eq("is pinned", RecentProvider.IsPinned(fileItem("c.txt")) "|" RecentProvider.IsPinned(fileItem("b.txt")), "1|0")
        eq("can pin", RecentProvider.CanPin(fileItem("b.txt")) "|" RecentProvider.CanPin(clip), "1|0")
        actions := ""
        for action in ResultActions.ListFor(items[2])
            actions .= action.Title "|"
        eq("pin action", InStr(actions, I18n.T("Action.Pin")) > 0, true)
        RecentProvider.DeleteItem(items[3])                                  ; Ctrl+Del: removed from the recently used
        eq("forget", titles(RecentProvider.EmptyResults()), "c.txt|" I18n.T("Sys.Lock") "|b.txt")
        RecentProvider.DeleteItem(items[1])                                  ; pinned: unpinned
        eq("unpin", options["Pinned"].Length, 0)
        window["RecentCount"] := 0
        eq("count 0", RecentProvider.EmptyResults().Length, 0)
        eq("clear: how many", RecentProvider.ClearRecent() "|" Knowledge.Recent.Length, "3|0")
        eq("clear: nothing left", RecentProvider.ClearRecent(), 0)

        ; frequently used (#670): opened at least twice, the most often first (equal: the more recent first), then the recently used without them
        open(name, times) {
            Loop times
                RecentProvider.Remember(fileItem(name))
        }
        open("often.txt", 4), open("twice.txt", 2), open("also twice.txt", 2), open("once.txt", 1), open("last.txt", 1)
        eq("counts", RecentProvider.OpenCount(Knowledge.Recent[1]) "|" RecentProvider.OpenCount(Knowledge.Recent[5]), "1|4")
        window["ShowFrequent"] := 1, window["FrequentCount"] := 2, window["RecentCount"] := 2
        eq("frequent, then recent", titles(RecentProvider.EmptyResults()), "often.txt|also twice.txt|last.txt|once.txt")
        window["FrequentCount"] := 5
        eq("frequent: only those opened twice", titles(RecentProvider.EmptyResults()), "often.txt|also twice.txt|twice.txt|last.txt|once.txt")
        options["Pinned"].Push(RecentProvider.Snapshot(fileItem("often.txt")))
        eq("frequent: a pinned one shows once", titles(RecentProvider.EmptyResults()), "often.txt|also twice.txt|twice.txt|last.txt|once.txt")
        eq("frequent: the pinned flag", RecentProvider.EmptyResults()[1].Pinned "|" RecentProvider.EmptyResults()[2].Pinned, "1|0")
        options["Pinned"] := [], window["ShowRecent"] := 0
        eq("frequent without recent", titles(RecentProvider.EmptyResults()), "often.txt|also twice.txt|twice.txt")
        window["ShowRecent"] := 1, window["ShowFrequent"] := 0
        eq("frequent off", titles(RecentProvider.EmptyResults()), "last.txt|once.txt")
        ; past Keep entries the oldest go, but not the KeepFrequent most often opened
        Loop RecentProvider.Keep
            open("new" A_Index ".txt", 1)
        uids := Map()
        for entry in Knowledge.Recent
            uids[entry["Uid"]] := RecentProvider.OpenCount(entry)
        eq("trim: how many, the frequent kept, the old once gone", Knowledge.Recent.Length "|" uids.Get("file:often.txt", 0) "|" uids.Has("file:twice.txt")
            "|" uids.Has("file:once.txt") "|" uids.Has("file:new1.txt") "|" uids.Has("file:new" RecentProvider.Keep ".txt"), RecentProvider.Keep "|4|1|0|0|1")
        ; Clear... of the frequent items: the counts start again, kept as 1 (a missing count would come back from Picks when loading); the recent list stays
        before := Knowledge.Recent.Length, frequent := RecentProvider.ByCount(Knowledge.Recent).Length
        eq("clear frequent: how many, the recent list kept, none frequent, counts kept as 1", (frequent > 0) "|" RecentProvider.ClearFrequent() "|" Knowledge.Recent.Length
            "|" RecentProvider.ByCount(Knowledge.Recent).Length "|" Knowledge.Recent[Knowledge.Recent.Length]["Count"], "1|" frequent "|" before "|0|1")
        eq("clear frequent: nothing left", RecentProvider.ClearFrequent(), 0)
        open("often.txt", 1)
        eq("clear frequent: counted again", RecentProvider.OpenCount(Knowledge.Recent[1]), 2)
        RecentProvider.ClearRecent()
        open("often.txt", 1)
        eq("clear: counted again", RecentProvider.OpenCount(Knowledge.Recent[1]), 1)
        Knowledge.Recent := saved.Recent, Knowledge.File := saved.File, AppSettings.File := saved.SettingsFile
        options["Pinned"] := savedPinned, window["RecentCount"] := savedCount, window["ShowPinned"] := saved.ShowPinned, window["ShowRecent"] := saved.ShowRecent
        window["ShowFrequent"] := saved.ShowFrequent, window["FrequentCount"] := saved.FrequentCount
        try FileDelete(A_Temp "\ALTRun-recent-test.json")
        try FileDelete(A_Temp "\ALTRun-recent-settings.json")
    }

    ; Where the clipboard is stored (LocalFiles): 1 = the Clipboard folder moves to this PC, ClipboardHistory.json stays in Data (syncs as usual);
    ; 2 = the json moves to this PC too; 0 = everything back to Data; nothing overwritten when both exist; all in Data without a local folder
    static ClipboardLocal() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardLocal." n, a, e)
        root := A_Temp "\ALTRun-clip-local-test"
        data := root "\Data", localDir := root "\Local"
        try DirDelete(root, true)
        DirCreate(data "\Clipboard")
        FileAppend('{"Entries": []}', data "\ClipboardHistory.json", "UTF-8")
        FileAppend("long text", data "\Clipboard\t-1.txt", "UTF-8")
        saved := [ClipboardProvider.File, ClipboardProvider.Folder]
        where := () => (FileExist(data "\ClipboardHistory.json") ? "D" : "-") (FileExist(localDir "\ClipboardHistory.json") ? "L" : "-")
            . " " (FileExist(data "\Clipboard\t-1.txt") ? "D" : "-") (FileExist(localDir "\Clipboard\t-1.txt") ? "L" : "-")
        ClipboardProvider.PlaceStorage(1, data, localDir)
        eq("1 json stays in Data", ClipboardProvider.File, data "\ClipboardHistory.json")
        eq("1 folder", ClipboardProvider.Folder, localDir "\Clipboard")
        eq("1 files", where(), "D- -L")
        ClipboardProvider.PlaceStorage(1, data, localDir)                      ; already on this PC: nothing to do
        eq("1 again", where(), "D- -L")
        ClipboardProvider.PlaceStorage(2, data, localDir)
        eq("2 json", ClipboardProvider.File, localDir "\ClipboardHistory.json")
        eq("2 files", where(), "-L -L")
        ClipboardProvider.PlaceStorage(0, data, localDir)
        eq("0 json", ClipboardProvider.File, data "\ClipboardHistory.json")
        eq("0 folder", ClipboardProvider.Folder, data "\Clipboard")
        eq("0 files", where(), "D- D-")
        FileAppend('{"Entries": []}', localDir "\ClipboardHistory.json", "UTF-8")   ; both exist: nothing overwritten, the new location's is used
        ClipboardProvider.PlaceStorage(0, data, localDir)
        eq("both kept", where(), "DL D-")
        ClipboardProvider.PlaceStorage(2, data, "")                            ; no %LOCALAPPDATA%: all in Data
        eq("no local", ClipboardProvider.File "|" ClipboardProvider.Folder, data "\ClipboardHistory.json|" data "\Clipboard")
        eq("default", AppSettings.Defaults()["Features"]["Clipboard"]["LocalFiles"], 2)
        old := Map("Features", Map("Clipboard", Map("Persist", 1)))          ; a settings file from before the default changed: stays 1
        eq("existing file keeps 1", AppSettings._KeepPrevious(old) "|" old["Features"]["Clipboard"]["LocalFiles"], "1|1")
        old := Map("Features", Map("Help", Map("Enabled", 1)))
        eq("existing file without Clipboard", AppSettings._KeepClipboardStorage(old) "|" old["Features"]["Clipboard"]["LocalFiles"], "1|1")
        set := Map("Features", Map("Clipboard", Map("LocalFiles", 0)))
        eq("already set", AppSettings._KeepClipboardStorage(set) "|" set["Features"]["Clipboard"]["LocalFiles"], "0|0")
        eq("new file", AppSettings._KeepClipboardStorage(Map()), false)
        savedImport := AppSettings.ImportedFrom, AppSettings.ImportedFrom := "ALTRun.ini"   ; imported from 2.x (no clipboard history there): the new default
        eq("imported from 2.x", AppSettings._KeepClipboardStorage(Map("Features", Map("Help", Map("Enabled", 1)))), false)
        AppSettings.ImportedFrom := savedImport
        ; turning off saving the history may delete what was saved (the list, its .bad copy, long entries and images)
        ClipboardProvider.PlaceStorage(0, data, localDir)
        FileAppend("x", ClipboardProvider.File ".bad")
        eq("delete saved: all gone", ClipboardProvider.DeleteSaved() "|" FileExist(ClipboardProvider.File ".bad") "|" (FileExist(data "\ClipboardHistory.json") || DirExist(data "\Clipboard")), "1||")
        ClipboardProvider.File := saved[1], ClipboardProvider.Folder := saved[2]
        try DirDelete(root, true)
    }

    ; Pinned clipboard entries: listed first, not removed over the limit, still pinned when copied again, kept by Clear, still there after saving
    static ClipboardPin() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardPin." n, a, e)
        root := A_Temp "\ALTRun-clip-pin-test"
        try DirDelete(root, true)
        DirCreate(root)
        saved := [ClipboardProvider.File, ClipboardProvider.Folder, ClipboardProvider.Entries]
        options := AppSettings.Feature("Clipboard"), savedMax := options["MaxItems"], savedPersist := options["Persist"]
        ClipboardProvider.File := root "\ClipboardHistory.json", ClipboardProvider.Folder := root "\Clipboard", ClipboardProvider.Entries := []
        options["MaxItems"] := 3, options["Persist"] := 1
        ClipboardProvider.Add("one"), ClipboardProvider.Add("two")
        ClipboardProvider.Entries[2]["Pinned"] := 1                          ; "one" pinned
        ClipboardProvider.Add("three"), ClipboardProvider.Add("four"), ClipboardProvider.Add("five")
        texts() {
            list := ""
            for item in ClipboardProvider.Search(SearchQuery("clip "))
                if (item.Kind = "text")
                    list .= item.Arg "|"
            return RTrim(list, "|")
        }
        eq("pinned first, kept when trimming", texts(), "one|five|four")
        items := ClipboardProvider.Search(SearchQuery("clip one"))
        eq("pinned badge", items[1].Pinned, true)
        eq("unpinned: no badge", ClipboardProvider.Search(SearchQuery("clip five"))[1].Pinned, false)
        actions := ""
        for action in items[1].Actions
            actions .= action.Title "|"
        eq("unpin action", InStr(actions, I18n.T("Clipboard.Unpin")) > 0, true)
        ClipboardProvider.Add("one")                                         ; copied again: still pinned
        eq("copy again keeps pin", ClipboardProvider.IsPinned(ClipboardProvider.Entries[1]), true)
        ClipboardProvider.Save()
        ClipboardProvider.Entries := [], ClipboardProvider._Load()
        eq("saved", texts(), "one|five|four")
        counts := ClipboardProvider.Counts()                                 ; for the question before "Clear History Now"
        eq("counts", counts.Total " " counts.Pinned, "3 1")
        ClipboardProvider.Clear()
        eq("clear keeps pinned", texts(), "one")
        ClipboardProvider.Entries[1].Delete("Pinned"), ClipboardProvider.Clear()
        eq("unpinned cleared", ClipboardProvider.Entries.Length, 0)
        ClipboardProvider.File := saved[1], ClipboardProvider.Folder := saved[2], ClipboardProvider.Entries := saved[3]
        options["MaxItems"] := savedMax, options["Persist"] := savedPersist
        try DirDelete(root, true)
    }

    ; KeepDays: entries not copied or pasted for that many days go (their files with the next save), pinned ones and those without a valid
    ; time stay; 0 = never. After a copy, at start-up (_DeleteExpired) and when a history that couldn't be read is read
    static ClipboardExpiry() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardExpiry." n, a, e)
        root := A_Temp "\ALTRun-clip-expiry-test"
        try DirDelete(root, true)
        DirCreate(root "\Clipboard")
        saved := [ClipboardProvider.File, ClipboardProvider.Folder, ClipboardProvider.Entries]
        options := AppSettings.Feature("Clipboard"), savedDays := options["KeepDays"], savedPersist := options["Persist"]
        eq("off by default", AppSettings.Defaults()["Features"]["Clipboard"]["KeepDays"], 0)
        ClipboardProvider.File := root "\ClipboardHistory.json", ClipboardProvider.Folder := root "\Clipboard"
        options["Persist"] := 1
        ago := (days, minutes := 0) => DateAdd(DateAdd(A_Now, -days, "Days"), minutes, "Minutes")
        fill() {
            FileAppend("png", root "\Clipboard\old.png"), FileAppend("png", root "\Clipboard\new.png")
            image := (name, time) => Map("Type", "image", "Image", name, "Width", 1, "Height", 1, "Text", "", "Time", time, "App", "")
            text := (value, time) => Map("Text", value, "Time", time, "App", "")
            ClipboardProvider.Entries := [text("today", A_Now), image("new.png", ago(6)), text("just inside", ago(7, 5)), text("just outside", ago(7, -5))
                , text("pinned", ago(300)), image("old.png", ago(8)), text("no time", ""), text("old", ago(300))]
            ClipboardProvider.Entries[5]["Pinned"] := 1
        }
        list() {
            names := ""
            for entry in ClipboardProvider.Entries
                names .= (ClipboardProvider.TypeOf(entry) = "image" ? entry["Image"] : entry["Text"]) "|"
            return RTrim(names, "|")
        }
        all := "today|new.png|just inside|just outside|pinned|old.png|no time|old", kept := "today|new.png|just inside|pinned|no time"
        try {
            fill(), options["KeepDays"] := 0
            ClipboardProvider._DeleteExpired(), ClipboardProvider._Trim()
            eq("0: nothing deleted", list(), all)
            options["KeepDays"] := 7
            ClipboardProvider._DeleteExpired()
            eq("7 days: the older ones deleted, pinned kept", list(), kept)
            ClipboardProvider.Save()
            eq("their files too", (FileExist(root "\Clipboard\old.png") ? 1 : 0) " " (FileExist(root "\Clipboard\new.png") ? 1 : 0), "0 1")
            fill(), ClipboardProvider.Add("copied")
            eq("when something is copied", list(), "copied|" kept)

            fill(), options["KeepDays"] := 0
            ClipboardProvider.Save(), ClipboardProvider.Entries := [], ClipboardProvider._Load(), options["KeepDays"] := 7
            ClipboardProvider._DeleteExpired()
            eq("from the saved file", list(), kept)
            fill(), ClipboardProvider.Save()                                 ; the file has them all; it couldn't be read at start-up
            ClipboardProvider.Entries := [], ClipboardProvider._unread := true
            ClipboardProvider._LoadUnread()
            eq("from a file read late", list(), kept)

            fill(), ClipboardProvider._MoveToTop(ClipboardProvider.Entries[8])   ; as pasting does: its days start again
            ClipboardProvider._DeleteExpired()
            eq("pasted: kept", list(), "old|" kept)
        } finally {
            SetTimer(ClipboardProvider._saveTimer, 0)
            ClipboardProvider.File := saved[1], ClipboardProvider.Folder := saved[2], ClipboardProvider.Entries := saved[3], ClipboardProvider._unread := false
            options["KeepDays"] := savedDays, options["Persist"] := savedPersist
            try DirDelete(root, true)
        }
    }

    ; Save reuses the JSON of entries that didn't change (_Line): what is written stays what the entries are after a pin, a move to the
    ; top, a removal and a long entry getting its file; the file keeps the format JSON.Stringify writes
    static ClipboardSaveCache() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardSaveCache." n, a, e)
        root := A_Temp "\ALTRun-clip-cache-test"
        try DirDelete(root, true)
        DirCreate(root)
        saved := [ClipboardProvider.File, ClipboardProvider.Folder, ClipboardProvider.Entries]
        options := AppSettings.Feature("Clipboard"), savedPersist := options["Persist"]
        ClipboardProvider.File := root "\ClipboardHistory.json", ClipboardProvider.Folder := root "\Clipboard"
        options["Persist"] := 1
        long := ""
        Loop 400
            long .= "long `"line`" " A_Index "`r`n"
        files := ["C:\a b\one.txt", "D:\two.txt"]
        written() => FileRead(ClipboardProvider.File, "UTF-8")
        stored() {                                                           ; the history as read back: one line per entry
            list := ""
            for entry in ClipboardProvider._ParseHistory(written())
                list .= ClipboardProvider.TypeOf(entry) " " SubStr(entry["Text"], 1, 9) " " entry["Time"] (ClipboardProvider.IsPinned(entry) ? " pinned" : "") "|"
            return RTrim(list, "|")
        }
        try {
            ClipboardProvider.Entries := [Map("Text", "plain \ `"quoted`"`ttab", "Time", "20261201010101", "App", "a.exe")
                , Map("Type", "files", "Files", files, "Text", TextTools.Join(files), "Time", "20261201010102", "App", "explorer.exe")
                , Map("Text", long, "Time", "20261201010103", "App", "b.exe")]
            ClipboardProvider.Save()
            eq("format as JSON.Stringify writes it", written() == JSON.Stringify(JSON.Parse(written())), true)
            eq("long entry in its own file", ClipboardProvider.Entries[3].Has("File") && !InStr(written(), "long ") ? 1 : 0, 1)
            eq("first save", stored(), "text plain \ `" 20261201010101|files C:\a b\on 20261201010102|text long `"lin 20261201010103")
            ClipboardProvider.Entries[2]["Pinned"] := 1                          ; as SetPinned does (without its notice)
            ClipboardProvider.Save()
            eq("pinned", stored(), "text plain \ `" 20261201010101|files C:\a b\on 20261201010102 pinned|text long `"lin 20261201010103")
            ClipboardProvider._MoveToTop(ClipboardProvider.Entries[1])
            stamp := ClipboardProvider.Entries[1]["Time"]
            ClipboardProvider.Entries[2].Delete("Pinned")                   ; changed in place, not through SetPinned
            ClipboardProvider.Save()
            eq("moved to the top, unpinned", stored(), "text plain \ `" " stamp "|files C:\a b\on 20261201010102|text long `"lin 20261201010103")
            ClipboardProvider.Entries.RemoveAt(3)
            ClipboardProvider.Add("new one", "c.exe")
            ClipboardProvider.Save()
            eq("removed and added", stored(), "text new one " ClipboardProvider.Entries[1]["Time"] "|text plain \ `" " stamp "|files C:\a b\on 20261201010102")
            eq("format after changes", written() == JSON.Stringify(JSON.Parse(written())), true)
            eq("only current entries cached", ClipboardProvider._lines.Count, 3)
            n := 0
            Loop Files, root "\Clipboard\*.txt"
                n++
            eq("file of the removed long entry deleted", n, 0)
            ClipboardProvider.Entries := []
            ClipboardProvider.Save()
            eq("empty", written(), "{`r`n  `"Entries`": []`r`n}")
            eq("empty: same as JSON.Stringify", written() == JSON.Stringify(Map("Entries", [])), true)
        } finally {
            ClipboardProvider.File := saved[1], ClipboardProvider.Folder := saved[2], ClipboardProvider.Entries := saved[3]
            options["Persist"] := savedPersist
            try DirDelete(root, true)
        }
    }

    ; Text copied with formatting (HTML, RTF) keeps it: read from the clipboard with the text, saved as a .fmt file, put back with the text when pasted
    static ClipboardFormats() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardFormats." n, a, e)
        bytes := (data) => IsObject(data) ? StrGet(data, data.Size, "CP0") : "(none)"
        utf8(text) {
            data := Buffer(StrPut(text, "UTF-8") - 1)
            StrPut(text, data, data.Size, "UTF-8")
            return data
        }
        listed(formats) {
            if !IsObject(formats)
                return "(none)"
            list := ""
            for name, data in formats
                list .= name "=" bytes(data) "|"
            return RTrim(list, "|")
        }
        kept() {                                                            ; "Newest:1|Oldest:0": each entry, whether it has formatting
            list := ""
            for entry in ClipboardProvider.Entries
                list .= entry["Text"] ":" entry.Has("Formats") "|"
            return RTrim(list, "|")
        }
        root := A_Temp "\ALTRun-clip-formats-test"
        try DirDelete(root, true)
        DirCreate(root)
        saved := [ClipboardProvider.File, ClipboardProvider.Folder, ClipboardProvider.Entries, ClipboardData.MaxFormatSize, ClipboardProvider.MaxFormatBytes], savedMaxText := ClipboardData.MaxFormatText
        options := AppSettings.Feature("Clipboard"), savedOptions := [options["Persist"], options["IgnoreApps"]]
        ClipboardProvider.File := root "\ClipboardHistory.json", ClipboardProvider.Folder := root "\Clipboard", ClipboardProvider.Entries := []
        options["Persist"] := 1, options["IgnoreApps"] := []
        html := "Version:0.9`r`nStartHTML:0`r`nEndHTML:0`r`n<b>Bold</b>", rtf := "{\rtf1 {\b Bold}}"
        formats := Map("HTML Format", utf8(html), "Rich Text Format", utf8(rtf))
        ClipboardData.Borrow(5000)                                          ; (the history's own clipboard watch leaves these alone)
        userClipboard := ClipboardData.Save()
        try {
            ; packed into one file and read back; a damaged or other file isn't read
            packed := ClipboardData.PackFormats(formats)
            eq("pack round trip", listed(ClipboardData.UnpackFormats(packed)), "HTML Format=" html "|Rich Text Format=" rtf)
            eq("pack empty", listed(ClipboardData.UnpackFormats(ClipboardData.PackFormats(Map()))), "")
            cut := Buffer(packed.Size - 3)
            DllCall("RtlMoveMemory", "Ptr", cut, "Ptr", packed, "UPtr", cut.Size)
            eq("cut short", ClipboardData.UnpackFormats(cut), "")
            eq("not a formats file", ClipboardData.UnpackFormats(utf8("{rtf}")), "")
            eq("zero-filled", ClipboardData.UnpackFormats(Buffer(64, 0)), "")

            ; onto the clipboard with the text and read back; only while the clipboard still has that text
            eq("set text with formats", ClipboardData.SetText("Bold", formats), true)
            eq("text on the clipboard", ClipboardData.ReadText(), "Bold")
            eq("read formats", listed(ClipboardData.ReadFormats("Bold")), "HTML Format=" html "|Rich Text Format=" rtf)
            eq("other text: none", listed(ClipboardData.ReadFormats("bold")), "")
            ClipboardData.MaxFormatSize := StrLen(html) - 1                 ; larger than the limit: left out
            eq("over the size limit", listed(ClipboardData.ReadFormats("Bold")), "Rich Text Format=" rtf)
            ClipboardData.MaxFormatSize := saved[4]
            ClipboardData.MaxFormatText := 3                                ; longer text: not asked for at all (a huge Excel copy renders them slowly)
            eq("text over the length limit: none", listed(ClipboardData.ReadFormats("Bold")), "")
            ClipboardData.MaxFormatText := 4
            eq("text at the length limit: read", listed(ClipboardData.ReadFormats("Bold")), "HTML Format=" html "|Rich Text Format=" rtf)
            ClipboardData.MaxFormatText := savedMaxText
            ClipboardData.Write("plain")
            eq("plain text: none", listed(ClipboardData.ReadFormats("plain")), "")

            ; recorded with the text, saved and read back; pasting reads them from the file
            ClipboardData.SetText("Bold", formats)
            eq("recorded", ClipboardProvider._Record(1, "winword.exe"), true)
            entry := ClipboardProvider.Entries.Length ? ClipboardProvider.Entries[1] : Map()
            eq("entry has formats", entry.Has("Formats") && FileExist(root "\Clipboard\" entry["Formats"]) ? 1 : 0, 1)
            eq("formats of the entry", listed(ClipboardProvider.FormatsOf(entry)), "HTML Format=" html "|Rich Text Format=" rtf)
            item := ClipboardProvider.Search(SearchQuery("clip bold"))[1], item.Provider := "Clipboard"
            plain := ""
            for action in ResultActions.ListFor(item)
                plain .= (action.Title = I18n.T("Sys.PastePlain")) ? "found" : ""
            eq("paste as plain text action", plain, "found")
            ClipboardProvider.Add("no formatting", "notepad.exe")
            item := ClipboardProvider.Search(SearchQuery("clip no formatting"))[1], item.Provider := "Clipboard", plain := ""
            for action in ResultActions.ListFor(item)
                plain .= (action.Title = I18n.T("Sys.PastePlain")) ? "found" : ""
            eq("plain entry: no such action", plain, "")
            ClipboardProvider.Save()
            ClipboardProvider.Entries := [], ClipboardProvider._Load()
            eq("reloaded", ClipboardProvider.Entries.Length "|" listed(ClipboardProvider.FormatsOf(ClipboardProvider.Entries[2])), "2|HTML Format=" html "|Rich Text Format=" rtf)
            eq("plain entry reloaded", ClipboardProvider.Entries[1].Has("Formats"), false)

            ; copied again without formatting: the new entry replaces it, its file is deleted at the next save
            name := ClipboardProvider.Entries[2]["Formats"]
            ClipboardProvider.Add("Bold", "notepad.exe")
            ClipboardProvider.Save()
            eq("replaced: file deleted", FileExist(root "\Clipboard\" name) ? 1 : 0, 0)
            eq("replaced: no formats", ClipboardProvider.Entries[1].Has("Formats"), false)

            ; Copy: with its formatting, moved to the top, not recorded again as a plain copy (that would replace the entry and lose the formatting)
            ClipboardProvider.Add("Copied", "winword.exe", formats)
            ClipboardProvider.Add("Newer", "notepad.exe")
            item := ClipboardProvider.Search(SearchQuery("clip copied"))[1], item.Provider := "Clipboard"
            copy := ""
            for action in ResultActions.ListFor(item)
                if (action.Title = I18n.T("Action.Copy"))
                    copy := action
            ClipboardData.BorrowedUntil := 0
            if IsObject(copy)
                copy.OnRun.Call(copy)
            eq("copy: moved to the top with its formatting", ClipboardProvider.Entries[1]["Text"] "|" ClipboardProvider.Entries[1]["App"] "|" ClipboardProvider.Entries[1].Has("Formats"), "Copied|winword.exe|1")
            eq("copy: on the clipboard with it", listed(ClipboardData.ReadFormats("Copied")), "HTML Format=" html "|Rich Text Format=" rtf)
            eq("copy: not recorded as a new copy", ClipboardData.Borrowed(), true)
            ClipboardData.Borrow(5000)

            ; a "Formats" that isn't a file name ALTRun gave is dropped when read
            ClipboardProvider.Entries[1]["Formats"] := "..\" ClipboardProvider.Entries[1]["Formats"]
            ClipboardProvider.Save(), ClipboardProvider.Entries := [], ClipboardProvider._Load()
            eq("not a plain file name", ClipboardProvider.Entries[1]["Text"] "|" ClipboardProvider.Entries[1].Has("Formats"), "Copied|0")

            ; the file is gone (another PC with LocalFiles = 1) or damaged: plain text
            ClipboardProvider.Add("Gone", "", formats)
            name := ClipboardProvider.Entries[1]["Formats"]
            ClipboardProvider.Add("Damaged", "", formats)
            FileOpen(root "\Clipboard\" ClipboardProvider.Entries[1]["Formats"], "w").Write("damaged")
            eq("damaged file", ClipboardProvider.FormatsOf(ClipboardProvider.Entries[1]), "")
            ClipboardProvider.Save()
            FileDelete(root "\Clipboard\" name)
            ClipboardProvider.Entries := [], ClipboardProvider._Load()
            eq("missing file: dropped when read", ClipboardProvider.Entries[2]["Text"] "|" ClipboardProvider.Entries[2].Has("Formats"), "Gone|0")

            ; over MaxFormatBytes in all: the oldest lose their formatting and their files go at the next save; pinned ones keep it
            ClipboardProvider.Entries := []
            ClipboardProvider.Add("Old pinned", "", formats), ClipboardProvider.Entries[1]["Pinned"] := 1
            ClipboardProvider.Add("Oldest", "", formats)
            oldest := ClipboardProvider.Entries[1]["Formats"], size := FileGetSize(root "\Clipboard\" oldest)
            ClipboardProvider.MaxFormatBytes := 2 * size
            ClipboardProvider.Add("Middle", "", formats)
            eq("cap: within it, all kept", kept(), "Middle:1|Oldest:1|Old pinned:1")
            ClipboardProvider.Add("Newest", "", formats)
            eq("cap: the oldest over it dropped, the pinned one kept", kept(), "Newest:1|Middle:1|Oldest:0|Old pinned:1")
            ClipboardProvider.Save()
            eq("cap: its file deleted at the save", FileExist(root "\Clipboard\" oldest) ? 1 : 0, 0)
            eq("cap: pastes as plain text", IsObject(ClipboardProvider.FormatsOf(ClipboardProvider.Entries[3])) ? "formatted" : "plain", "plain")
            ClipboardProvider.Entries := [], ClipboardProvider._Load()
            eq("cap: reloaded the same", kept(), "Newest:1|Middle:1|Oldest:0|Old pinned:1")
            ClipboardProvider.MaxFormatBytes := saved[5]

            ; not saved (Persist = 0): no formats
            options["Persist"] := 0
            ClipboardData.SetText("Memory only", formats)
            ClipboardProvider._Record(1, "winword.exe")
            eq("persist off", ClipboardProvider.Entries[1]["Text"] "|" ClipboardProvider.Entries[1].Has("Formats"), "Memory only|0")
        } finally {
            ClipboardData.Write(userClipboard)
            ClipboardProvider.File := saved[1], ClipboardProvider.Folder := saved[2], ClipboardProvider.Entries := saved[3], ClipboardData.MaxFormatSize := saved[4], ClipboardProvider.MaxFormatBytes := saved[5], ClipboardData.MaxFormatText := savedMaxText
            options["Persist"] := savedOptions[1], options["IgnoreApps"] := savedOptions[2]
            try DirDelete(root, true)
        }
    }

    ; A background run's end (ScriptProvider.Finished, with made-up ChildProcess results): the notification of a silent script, the
    ; text an output script opens; and the real thing once (silent .ahk printing ANSI, with the variables of a background run)
    static _ScriptFinished(eq, silent, output, root) {
        savedNotify := ScriptProvider.NotifyFn, savedOpen := ScriptProvider.OpenFn, savedPrevious := App.PreviousWindow
        notices := [], opened := []
        ScriptProvider.NotifyFn := (text, ms) => notices.Push(text "/" ms)
        ScriptProvider.OpenFn := (file) => opened.Push(file)
        result(out, err := "", code := 0, extra := "") {
            r := {ExitCode: code, Stdout: out, Stderr: err, TimedOut: false, Error: "", Truncated: false, Ms: 5, Pid: 1}
            if IsObject(extra)
                for name, value in extra.OwnProps()
                    r.%name% := value
            return r
        }
        try {
            title := silent.Title
            eq("silent: last line", ScriptProvider.Finished(silent, result("line one`r`n`r`nlast line  `r`n")), "last line")
            eq("silent: no output", ScriptProvider.Finished(silent, result("", "a warning")), I18n.T("Script.Done", title))
            eq("silent: failed, first line of standard error", ScriptProvider.Finished(silent, result("out", "`r`nC:\x.ps1 : bad thing`r`n    + CategoryInfo", 1)), title ": C:\x.ps1 : bad thing")
            eq("silent: other exit code, no error text: last line (robocopy and the like)", ScriptProvider.Finished(silent, result("copied 3`n", "", 1)), "copied 3")
            eq("silent: other exit code, nothing printed", ScriptProvider.Finished(silent, result("", "", 7)), title ": " I18n.T("ScriptFilter.ExitCode", 7))
            eq("silent: timed out", ScriptProvider.Finished(silent, result("partial", "", "", {TimedOut: true})), title ": " I18n.T("Script.TimedOut", 120))
            eq("silent: can't start", ScriptProvider.Finished(silent, result("", "", "", {Error: "no such file"})), title ": " I18n.T("ScriptFilter.CantStart", "no such file"))
            eq("silent: notification times", notices[1] "|" notices[3], "last line/3000|" title ": C:\x.ps1 : bad thing/4000")

            textFile := ScriptProvider.Finished(output, result("a`r`nb`r`n`r`n", "err line`r`n", 1))
            eq("output: opened", opened.Length "|" (opened.Length ? opened[1] : ""), "1|" textFile)
            eq("output: standard error after an empty line", FileRead(textFile, "UTF-8"), "a`r`nb`r`n`r`nerr line`r`n")
            head := FileRead(textFile, "RAW")
            eq("output: UTF-8 with a BOM", NumGet(head, 0, "UChar") "," NumGet(head, 1, "UChar") "," NumGet(head, 2, "UChar"), "239,187,191")
            textFile := ScriptProvider.Finished(output, result("caf" Chr(0xE9) " " Chr(0x4E2D), "", "", {TimedOut: true, Truncated: true}))
            eq("output: cut and stopped noted", FileRead(textFile, "UTF-8"), "caf" Chr(0xE9) " " Chr(0x4E2D) "`r`n`r`n" I18n.T("Script.OutputCut", 16) "`r`n`r`n" I18n.T("Script.TimedOut", 120))
            eq("output: nothing printed", FileRead(ScriptProvider.Finished(output, result("")), "UTF-8"), "")
            eq("output: can't start: no file", ScriptProvider.Finished(output, result("", "", "", {Error: "x"})) "|" opened.Length, output.Title ": " I18n.T("ScriptFilter.CantStart", "x") "|3")
            ; the text can't be written (here: a folder that doesn't exist): a notification, not an error dialog, and nothing opened
            ScriptProvider.OutputDir := root "\no such folder"
            try shown := ScriptProvider.Finished(output, result("text"))
            catch as e
                shown := "error: " e.Message
            finally
                ScriptProvider.OutputDir := ""
            prefix := output.Title ": " I18n.T("Script.CantWriteOutput", "")
            eq("output: can't write: notified", (InStr(shown, prefix) = 1) "|" opened.Length "|" notices[notices.Length], "1|3|" shown "/4000")
            for each in opened
                try FileDelete(each)

            ; the real run: a silent .ahk printing without an encoding (ANSI), an argument with cmd's characters and a quote, and
            ; the variables of a background run
            scriptPath := root "\real.ahk"
            FileAppend('FileAppend("caf' Chr(0xE9) ' [" A_Args[1] "] " EnvGet("ALTRUN_ACTION") " " EnvGet("ALTRUN_ARG") " " EnvGet("ALTRUN_HWND") " " EnvGet("ALTRUN_PROCESS") "``n", "*")`n', scriptPath, "UTF-8")
            script := ScriptProvider.ReadScript(scriptPath), script.Mode := "silent"
            App.PreviousWindow := A_ScriptHwnd
            notices := []
            saved := DetectHiddenWindows(true)                                ; (the test's own window stands for the one in front)
            processName := ""
            try processName := WinGetProcessName("ahk_id " A_ScriptHwnd)
            ScriptProvider.Run(script, 'a "b" & c')
            DetectHiddenWindows(saved)
            started := A_TickCount
            while (!notices.Length && A_TickCount - started < 15000)
                Sleep(50)
            ansi := Buffer(StrPut("caf" Chr(0xE9), "CP0")), StrPut("caf" Chr(0xE9), ansi, "CP0")   ; what an ANSI code page keeps of it
            eq("real silent run", notices.Length ? notices[1] : "(no notification)", Trim(StrGet(ansi, "CP0") ' [a "b" & c] run a "b" & c ' A_ScriptHwnd " " processName) "/3000")
        } finally {
            ScriptProvider.NotifyFn := savedNotify, ScriptProvider.OpenFn := savedOpen, App.PreviousWindow := savedPrevious
        }
    }

    ; Text with line breaks, double quotes, backslashes and cmd's characters reaches a script started directly exactly as it was
    ; (#653): each kind of script writes its first argument to the file named by the second, run with the command lines ALTRun uses
    ; (BackgroundLine for silent / output, CommandLine for window). PowerShell and Python only where they are installed (not in Wine:
    ; its powershell.exe is a stand-in that runs nothing)
    static ScriptArgumentRoundTrip() {
        eq := (n, a, e) => TestRunner.Equal("ScriptArgumentRoundTrip." n, a, e)
        note := (text) => FileAppend("NOTE ScriptArgumentRoundTrip: " text "`n", "*")
        root := A_Temp "\ALTRun-script-roundtrip"
        try DirDelete(root, true)
        DirCreate(root)
        try {
            sent := 'line 1`r`nline 2 "quoted" \"escaped\" & | % ^ < > 中文`ttab \\server\share\'   ; ends in a backslash, before the closing quote
            FileAppend('FileAppend(A_Args[1], A_Args[2], "UTF-8-RAW")`n', root "\echo.ahk", "UTF-8")
            FileAppend('[IO.File]::WriteAllText($args[1], $args[0], (New-Object System.Text.UTF8Encoding $false))`n', root "\echo.ps1", "UTF-8")
            FileAppend('import sys`nopen(sys.argv[2], "w", encoding="utf-8", newline="").write(sys.argv[1])`n', root "\echo.py", "UTF-8")
            received(name, background) {
                script := ScriptProvider.ReadScript(root "\" name), out := root "\" name ".txt"
                try FileDelete(out)
                line := background ? ScriptProvider.BackgroundLine(script, [sent, out]) : ScriptProvider.CommandLine(script, [sent, out])
                RunWait(line, root, "Hide")
                return FileExist(out) ? FileRead(out, "UTF-8") : "(nothing written)"
            }
            eq(".ahk, background", received("echo.ahk", true), sent)
            eq(".ahk, window", received("echo.ahk", false), sent)
            wine := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            if (FileExist(A_WinDir "\System32\WindowsPowerShell\v1.0\powershell.exe") && !wine)
                eq(".ps1", received("echo.ps1", true), sent)
            else
                note("no powershell.exe" (wine ? " (Wine)" : "") ", .ps1 not run")
            if FileExist(A_WinDir "\py.exe")
                eq(".py", received("echo.py", true), sent)
            else
                note("no py launcher, .py not run")
        } finally {
            try DirDelete(root, true)
        }
    }

    ; Scripts extension: @altrun.xxx read from the leading comments, found by name / keyword, arguments, command lines, output of background runs
    ; Script headers in each encoding a script can be saved in: UTF-8 without a byte order mark (Notepad's default) and with one,
    ; UTF-16 with one, and the ANSI code page (bytes that aren't valid UTF-8, read as CP0); a long first part is cut at a line break
    static ScriptHeaderEncoding() {
        eq := (n, a, e) => TestRunner.Equal("ScriptHeaderEncoding." n, a, e)
        dir := A_Temp "\ALTRun-script-encoding"
        try DirDelete(dir, true)
        DirCreate(dir)
        try {
            write(name, bytes*) {
                handle := FileOpen(dir "\" name, "w"), buf := Buffer(bytes.Length)
                for b in bytes
                    NumPut("UChar", b, buf, A_Index - 1)
                handle.RawWrite(buf), handle.Close()
                return dir "\" name
            }
            utf8(text) {                                                    ; text -> its UTF-8 bytes, as an array
                buf := Buffer(StrPut(text, "UTF-8")), StrPut(text, buf, "UTF-8"), out := []
                Loop buf.Size - 1
                    out.Push(NumGet(buf, A_Index - 1, "UChar"))
                return out
            }
            head := "; @altrun.title 今天的日期`r`n; @altrun.keyword jt`r`n"
            eq("UTF-8 without BOM", ScriptProvider.ReadScript(write("a.ahk", utf8(head)*)).Title, "今天的日期")
            eq("UTF-8 with BOM", ScriptProvider.ReadScript(write("b.ahk", 0xEF, 0xBB, 0xBF, utf8(head)*)).Title, "今天的日期")
            utf16 := [0xFF, 0xFE]
            Loop Parse, head
                code := Ord(A_LoopField), utf16.Push(code & 0xFF, code >> 8)
            script := ScriptProvider.ReadScript(write("c.ahk", utf16*))
            eq("UTF-16 with BOM", script.Title "|" script.Keyword, "今天的日期|jt")
            gbk := [0x3B, 0x20, 0x40, 0x61, 0x6C, 0x74, 0x72, 0x75, 0x6E, 0x2E, 0x74, 0x69, 0x74, 0x6C, 0x65, 0x20, 0xBD, 0xF1, 0xCC, 0xEC, 0x0D, 0x0A]   ; "; @altrun.title 今天" in GBK
            ansi := Buffer(2), NumPut("UChar", 0xBD, "UChar", 0xF1, ansi), expected := StrGet(ansi, 2, "CP0")
            NumPut("UChar", 0xCC, "UChar", 0xEC, ansi), expected .= StrGet(ansi, 2, "CP0")
            eq("ANSI code page", ScriptProvider.ReadScript(write("d.ahk", gbk*)).Title, expected)
            long := utf8("; @altrun.title 长`n" StrReplace(Format("{:9000}", ""), " ", "x") "`n")    ; past 8 KB: still read up to the last line break
            eq("long file", ScriptProvider.ReadScript(write("e.ahk", long*)).Title, "长")
            eq("missing file", ScriptProvider.ReadScript(dir "\none.ahk"), "")
            ; .ah2: an AutoHotkey v2 script, found and run like .ahk (#689)
            ah2 := ScriptProvider.ReadScript(write("f.ah2", utf8("; @altrun.title Today`r`n; @altrun.keyword td`r`n; @altrun.mode filter`r`n")*))
            eq(".ah2: read as AutoHotkey", ah2.Name "|" ah2.Ext "|" ah2.Title, "f.ah2|ahk|Today")
            eq(".ah2: found in the folder", ScriptProvider.Extensions.Has("ah2"), true)
            eq(".ah2: run with ALTRun's AutoHotkey", InStr(ScriptProvider.CommandLine(ah2), '"' A_AhkPath '"') = 1 && InStr(ScriptProvider.CommandLine(ah2), '"' ah2.Path '"') > 0, true)
            eq(".ah2: live results", ScriptFilter.Supports(ah2) "|" ScriptProvider.ThroughCmd(ah2), "1|0")
        } finally
            try DirDelete(dir, true)
    }

    ; #802: the Scripts folder can be set (empty = the default), and a program to edit scripts with (the text editor on the General page
    ; since #908, see TextEditor)
    static ScriptFolderAndEditor() {
        eq := (n, a, e) => TestRunner.Equal("ScriptFolderAndEditor." n, a, e)
        defaults := AppSettings.Defaults()
        eq("defaults", defaults["Features"]["Scripts"]["Folder"] "|" defaults["Features"]["Scripts"].Has("Editor") "|" defaults["General"]["Editor"], "|0|")
        eq("empty: default folder", ScriptProvider.DirFor(""), ScriptProvider.DefaultDir)
        eq("spaces: default folder", ScriptProvider.DirFor("  "), ScriptProvider.DefaultDir)
        eq("full path, trailing backslash", ScriptProvider.DirFor("C:\My Scripts\"), "C:\My Scripts")
        eq("environment variable", ScriptProvider.DirFor("%TEMP%\s"), Path.Full(A_Temp "\s"))
        eq("relative: from ALTRun's folder", ScriptProvider.DirFor("MyScripts"), Path.Full(A_ScriptDir "\MyScripts"))
        saved := ScriptProvider.Folder, setting := AppSettings.Feature("Scripts"), savedFolder := setting["Folder"]
        try {
            ScriptProvider.Folder := "", setting["Folder"] := "C:\Tools\Scripts"
            eq("setting used", ScriptProvider.Dir, "C:\Tools\Scripts")
            ScriptProvider.Folder := "C:\Test"
            eq("tests' folder first", ScriptProvider.Dir, "C:\Test")
        } finally
            ScriptProvider.Folder := saved, setting["Folder"] := savedFolder
        eq("editor line", ActionCatalog.EditorCommandLine("C:\VS Code\Code.exe", "--reuse-window", "C:\s\a b.ahk"), '"C:\VS Code\Code.exe" --reuse-window "C:\s\a b.ahk"')
        eq("editor line without parameters", ActionCatalog.EditorCommandLine("C:\npp\notepad++.exe", "", "C:\s\a.ps1"), '"C:\npp\notepad++.exe" "C:\s\a.ps1"')
        editor := ActionCatalog.SplitCommand('"C:\VS Code\Code.exe" -n')
        eq("editor setting split", editor.Program "|" editor.Args, "C:\VS Code\Code.exe|-n")
    }

    ; #908: scripts, ALTRun.json and logs open in the text editor (General.Editor) when it is set and found; otherwise editing uses
    ; Windows' Edit for the type, else Notepad, and viewing the default program for the type, else Notepad. "Edit with" Windows'
    ; program only when a text editor is set and Windows' is another one. The old setting under Features.Scripts moves to General
    static TextEditor() {
        eq := (n, a, e) => TestRunner.Equal("TextEditor." n, a, e)
        textFile := A_Temp "\ALTRun-texteditor-test.altrunnone"             ; a type with no Edit verb and no default program
        FileOpen(textFile, "w").Write("x")
        general := AppSettings.General, saved := general["Editor"]
        calls := []
        runner := (line) => calls.Push(line)
        open(view) {                                                        ; the one command line it runs
            calls.Length := 0
            ActionCatalog.EditText(textFile, view, runner)
            return (calls.Length = 1) ? calls[1] : calls.Length " calls"
        }
        try {
            general["Editor"] := '"' A_AhkPath '" /ErrorStdOut'
            eq("set: edits with it, parameters kept", open(false), '"' A_AhkPath '" /ErrorStdOut "' textFile '"')
            eq("set: views with it too", open(true), '"' A_AhkPath '" /ErrorStdOut "' textFile '"')
            eq("set: no other editor for a type without Edit", ActionCatalog.OtherEditorFor(textFile), "")
            general["Editor"] := "C:\ALTRun-no-such-editor\editor.exe"
            eq("not found: Notepad for a type without Edit", open(false), 'notepad.exe "' textFile '"')
            eq("not found: viewing opens it with the default program", open(true), '"' textFile '"')
            general["Editor"] := ""
            eq("empty: Notepad for a type without Edit", open(false), 'notepad.exe "' textFile '"')
            eq("empty: viewing opens it with the default program", open(true), '"' textFile '"')
            eq("empty: no other editor", ActionCatalog.OtherEditorFor(textFile), "")
        } finally {
            general["Editor"] := saved
            try FileDelete(textFile)
        }
        data := Map("General", Map("FileManager", "explorer.exe"), "Features", Map("Scripts", Map("Folder", "", "Editor", "C:\npp\notepad++.exe")))
        eq("old setting moved", AppSettings.MoveGroups(data) "|" data["General"]["Editor"] "|" data["Features"]["Scripts"].Has("Editor"), "1|C:\npp\notepad++.exe|0")
        data["Features"]["Scripts"]["Editor"] := ""                         ; an older ALTRun filled the old place in with its default
        eq("new place wins", AppSettings.MoveGroups(data) "|" data["General"]["Editor"] "|" data["Features"]["Scripts"].Has("Editor"), "1|C:\npp\notepad++.exe|0")
    }

    ; Screenshots: the commands, the line that starts the program and what it is given
    ; Where screenshots go: the default, OneDrive or another folder, in the settings, for the program and on the page
    static ScreenshotFolder() {
        eq := (n, a, e) => TestRunner.Equal("ScreenshotFolder." n, a, e), settings := AppSettings.Feature("Screenshot"), setting := "Features.Screenshot.Folder"
        savedDrive := EnvGet("OneDrive"), savedWork := EnvGet("OneDriveCommercial"), savedFolder := settings["Folder"], usual := ScreenshotProvider.DefaultFolder()
        sent() => TextTools.Match(ScreenshotProvider.SettingLines(), "`nFolder=([^`n]*)`n", &m) ? m[1] : ""
        joined() {
            text := ""
            for place in ScreenshotProvider.Places()
                text .= (A_Index = 1 ? "" : "|") place
            return text
        }
        try {
            settings["Folder"] := "", EnvSet("OneDrive", "C:\Cloud"), EnvSet("OneDriveCommercial", "C:\Cloud"), drives := "|%OneDrive%\Screenshots|%OneDrive%\Screenshots-%COMPUTERNAME%"
            eq("the default", sent(), Path.Full(usual)), eq("choices", joined(), usual drives)
            EnvSet("OneDriveCommercial", "C:\Work"), eq("choices: a work account too", joined(), usual drives "|%OneDriveCommercial%\Screenshots")
            settings["Folder"] := "%OneDrive%\Screenshots-%COMPUTERNAME%", eq("OneDrive, a folder for each PC", sent(), "C:\Cloud\Screenshots-" A_ComputerName)
            EnvSet("OneDrive"), EnvSet("OneDriveCommercial"), eq("a PC without OneDrive: the default", sent(), Path.Full(usual)), eq("... and not offered", ScreenshotProvider.Places().Length, 1)
            settings["Folder"] := "D:\Shots", eq("another folder", sent(), "D:\Shots")
            ; the page: what it shows and what it saves
            EnvSet("OneDrive", "C:\Cloud"), settings["Folder"] := ""
            PreferencesWindow.Show("Prefs.Page.Screenshot", -3000, -3000)
            for ctrl in PrefsForm._current.Controls
                if (ctrl.Type = "ComboBox")
                    box := ctrl
            saves(text) => (box.Text := text, PreferencesWindow.BoundValue(setting))
            eq("page: the default is shown", box.Text "|" PreferencesWindow.BoundValue(setting), usual "|"), eq("page: OneDrive from the list", (box.Choose(2), PreferencesWindow.BoundValue(setting)), "%OneDrive%\Screenshots")
            eq("page: typed", saves(" D:\Shots "), "D:\Shots"), eq("page: emptied", saves(""), ""), eq("page: the default written out", saves(Path.Full(usual)), "")
        } finally {
            PreferencesWindow.Close(), EnvSet("OneDrive", savedDrive), EnvSet("OneDriveCommercial", savedWork), settings["Folder"] := savedFolder
        }
    }

    ; What the screenshot program remembers (Data\ScreenshotState.json): run in a process of its own, as its classes have names ALTRun has too
    static ScreenshotState() {
        eq := (n, a, e) => TestRunner.Equal("ScreenshotState." n, a, e)
        root := A_Temp "\ALTRun-screenshot-state-test"
        try DirDelete(root, true)
        DirCreate(root), root := TestRunner.LongPath(root), kept := root "\ScreenshotState.json", script := root "\run.ahk", result := root "\result.txt"
        run_(lines, stateFile := kept) {
            for each in [script, result]
                try FileDelete(each)
            FileAppend("#Requires AutoHotkey v2.0`n#Include " A_ScriptDir "\..\Src\Extensions\Screenshot\Screenshot.ahk`nSay(text) => FileAppend(text, A_Args[1], `"UTF-8`")`nOnError((e, *) => (Say(`"error: `" e.Message), ExitApp(8)))`n" lines "`nExitApp(7)", script, "UTF-8")
            EnvSet("ALTRUN_SHOT", "StateFile=" stateFile)
            try code := RunWait('"' A_AhkPath '" /ErrorStdOut "' script '" "' result '"', root, "Hide")
            finally EnvSet("ALTRUN_SHOT")
            return code " " (FileExist(result) ? FileRead(result, "UTF-8") : "")
        }
        saved() => FileExist(kept) ? RegExReplace(FileRead(kept, "UTF-8"), "\s+") : "none"
        put(text) {
            try FileDelete(kept)
            FileAppend(text, kept, "UTF-8-RAW")
        }
        try {
            eq("nothing yet: the default", run_('Say(Settings.Recall("Width", 3) "|" Settings.Recall("LastArea") "|" (Screenshot.LastArea() = ""))'), "7 3||1"), eq("... only reading writes nothing", saved(), "none")
            eq("remembered: known at once, written later", run_('Settings.Remember("Width", 5), Settings.Remember("Width", 6), Say(Settings.Recall("Width") "|" (FileExist(Settings.Get("StateFile")) != ""))'), "7 6|0")
            eq("... on the way out at the latest", saved(), '{"Width":6}')
            eq("... by itself a moment later", run_('Settings.SaveMs := 50, Settings.Remember("Color", 255), Sleep(600), Say((InStr(FileRead(Settings.Get("StateFile")), "255") > 0) "|" Settings._changed.Count)'), "7 1|0")
            eq("... beside the others", saved(), '{"Color":255,"Width":6}')
            eq("another screenshot saved meanwhile: both are kept", run_('Settings.Recall("Width"), JSON.WriteFile(Settings.Get("StateFile"), Map("Width", 9, "Fill", 1)), Settings.Remember("Color", 7)') saved(), '7 {"Color":7,"Fill":1,"Width":9}')
            put('{"LastArea": {"X": 10, "Y": 20, "W": 30, "H": 40}}'), area := 'Screenshot.W := 500, Screenshot.H := 500, area := Screenshot.LastArea(), Say(IsObject(area) ? area.X " " area.Y " " area.W " " area.H : "none")'
            eq("the last area", run_(area), "7 10 20 30 40")
            for text in ['{"LastArea": {"X": 10, "Y": 20, "W": 30}}', '{"LastArea": {"X": "a", "Y": 20, "W": 30, "H": 40}}', '{"LastArea": "10,20,30,40"}', '{"LastArea": [1, 2', '[]', '']
                put(text), eq("not an area: " text, run_(area), "7 none")
            put('{"Width": '), run_('Settings.Remember("Fill", 1)'), eq("a damaged file: starts again", saved(), '{"Fill":1}')
            ; a file another program holds: not taken for an empty one
            put('{"Width": 6}'), held := FileOpen(kept, "r-rwd")
            try got := run_('SafeFile.ReadTries := 2, Say(Settings.Recall("Width", 3)), Settings.Remember("Fill", 1)')
            finally held.Close()
            eq("a file that can't be opened: the default, nothing is written over it", got " " saved(), '7 3 {"Width":6}')
            eq("no file given: nothing is written", run_('Settings.Remember("Width", 4), Say(Settings.Recall("Width"))', ""), "7 4")
        } finally {
            DirDelete(root, true)
        }
    }

    ; The size of a mark changed by its handles (Marks.Resize), in a process of its own as above. The mouse itself: ScreenshotCheck.ahk
    static MarkHandles() {
        eq := (n, a, e) => TestRunner.Equal("MarkHandles." n, a, e)
        root := A_Temp "\ALTRun-mark-handles-test"
        try DirDelete(root, true)
        DirCreate(root), root := TestRunner.LongPath(root), script := root "\run.ahk", result := root "\result.txt"
        FileAppend("#Requires AutoHotkey v2.0`n#Include " A_ScriptDir "\..\Src\Extensions\Screenshot\Screenshot.ahk`n" "
        (`
            OnError((e, *) => (Say("error: " e.Message), ExitApp(8)))
            Say(text) => FileAppend(text "`n", A_Args[1], "UTF-8")
            ; a mark from 10, 20 to 110, 70 (or the other way round), pulled
            Pulled(type, id, dx, dy, straight := false, turned := false) {
                from := {Type: type, X1: turned ? 110 : 10, Y1: turned ? 70 : 20, X2: turned ? 10 : 110, Y2: turned ? 20 : 70, Width: 4, Text: "Some text", N: 1}
                mark := from.Clone(), Marks.Resize(mark, from, id, dx, dy, straight)
                return (type = "Text" || type = "Number") ? mark.Width : mark.X1 "," mark.Y1 " " mark.X2 "," mark.Y2
            }
            Ids(mark) {
                list := ""
                for handle in Marks.Handles(mark)
                    list .= handle.Id " "
                return RTrim(list)
            }
            Say(Pulled("Rect", "SE", 20, 10) "|" Pulled("Rect", "NW", 20, 10) "|" Pulled("Rect", "E", 20, 10) "|" Pulled("Rect", "N", 20, 10))
            Say(Pulled("Mosaic", "SE", 20, 10, , true) "|" Pulled("Rect", "W", 150, 0))
            Say(Pulled("Ellipse", "SE", 0, 0, true) "|" Pulled("Rect", "E", 20, 0, true))
            Say(Pulled("Rect", "SE", -100, -50))
            Say(Pulled("Arrow", "End", 20, 10) "|" Pulled("Arrow", "Start", 20, 10) "|" Pulled("Line", "End", 0, -45, true) "|" Pulled("Line", "Start", 0, 45, true))
            Say((Pulled("Text", "SE", 60, 20) > 4) "|" (Pulled("Text", "SE", -30, -10) < 4) "|" Pulled("Text", "SE", 0, 0) "|" Pulled("Text", "SE", -900, -900) "|" Pulled("Text", "SE", 9000, 9000))
            Say(Pulled("Number", "SE", 15, 15) "|" Pulled("Number", "SE", 0, 0) "|" Pulled("Number", "SE", -90, -90))
            box := {Type: "Rect", X1: 10, Y1: 20, X2: 110, Y2: 70, Width: 4}, small := {Type: "Blur", X1: 10, Y1: 20, X2: 16, Y2: 26, Width: 4}
            Say(Marks.HandleAt(box, 112, 73) "|" Marks.HandleAt(box, 60, 18) "|" Marks.HandleAt(box, 60, 45) "|" Marks.HandleAt(box, 119, 70) "|" Marks.HandleAt(small, 16, 26) "|" Marks.HandleAt(box, 3, 45) "|" Marks.HandleAt(box, 10, 53))
            Say(Ids(box) "|" Ids({Type: "Arrow", X1: 1, Y1: 1, X2: 9, Y2: 9}) "|" Ids({Type: "Pen", Points: [[1, 1], [9, 9]]}) "|" Ids({Type: "Rect", X1: 10, Y1: 20, X2: 41, Y2: 70}))
            ; a mark half see-through: half of what is below it, half its color, also where a shape and its outline cross; a cloud stays in its box
            Marks.Source := Picture(200, 120), Marks.Source.Graphics((g) => Gdip.FillRect(g, Gdip.Brush(0x0000FF), -1, -1, 202, 122))
            Drawn(mark) => (Marks.List := [mark], Marks.Rebuild(), Marks.Layer)
            Hex(x, y) => Format("{:06X}", Marks.Layer.Pixel(x, y))
            Half(x, y) => (c := Marks.Layer.Pixel(x, y), Abs((c >> 16) - 128) < 4 && Abs((c & 255) - 128) < 4)
            Drawn({Type: "Rect", X1: 20, Y1: 20, X2: 120, Y2: 80, Color: 0xFF0000, Width: 8, FillColor: 0xFF0000, FillOpacity: 50, Opacity: 50}), Say(Half(70, 50) " " Half(22, 50) " " Half(18, 50) " " Hex(10, 50))
            Drawn({Type: "Cloud", X1: 20, Y1: 20, X2: 180, Y2: 100, Color: 0xFF0000, Width: 2}), out := 0
            Loop 200
                out += Marks.Layer.Pixel(A_Index - 1, 17) != 0xFF, out += Marks.Layer.Pixel(A_Index - 1, 103) != 0xFF
            Say(out " " Hex(100, 60) " " Marks.At(100, 60) " " Marks.At(22, 60))
            Drawn({Type: "Cloud", X1: 20, Y1: 20, X2: 180, Y2: 100, Color: 0xFF0000, Width: 2, FillColor: 0xFF0000}), Say(Hex(100, 60) " " Marks.At(100, 60))
            Say(Marks.NextOpacity(100) " " Marks.NextOpacity(75) " " Marks.NextOpacity(60) " " Marks.NextOpacity(50) " " Marks.NextOpacity(20) "|" Marks.Of({Type: "Rect"}, "Opacity"))
            Say(Round(Marks._HeadLength({Type: "Arrow", X1: 0, Y1: 0, X2: 20, Y2: 0, Width: 8, Head: "Both"})) "|" Round(Marks._HeadLength({Type: "Arrow", X1: 0, Y1: 0, X2: 20, Y2: 0, Width: 8})))
            ; the looks of a text: left of its letters the box, the frame's inside or nothing; how many white pixels its outline leaves
            seen := ""
            for look in Marks.Looks {
                text := {Type: "Text", X1: 60, Y1: 40, X2: 60, Y2: 40, Color: 0xE81123, Width: 8, Look: look, Text: "HH"}, Drawn(text), b := Marks.Bounds(text), white := 0
                Loop 60
                    white += Marks.Layer.Pixel(59 + A_Index, 60) = 0xFFFFFF
                seen .= (A_Index > 1 ? "|" : "") Hex(54, 60) " " (white > 0) " " Hex(b.X, 60) " " Marks.At(50, 60)
            }
            Say(seen)
            Say(Hex(60, 5) " " Format("{:06X} {:06X} {:06X}", Marks.Against(0xFFD400), Marks.Against(0x0078D7), Marks.Against(0xFFFFFF)) " " (Marks.FontOf({Type: "Text"}) = Words.Font) " " Marks.FontOf({Font: "Arial"}) " " (Gdip.FontName("No Such Font") = "") " " (Gdip.FontNames().Length > 0) " " (Gdip.FontName(Gdip.FontNames()[1]) = Gdip.FontNames()[1]))
            ; a spotlight: the rest darker, two together, below a mark drawn before it; found by its edge; how dark: for all of them, undone together
            Marks.List := [{Type: "Rect", X1: 150, Y1: 20, X2: 190, Y2: 60, Color: 0xFF0000, Width: 2, FillColor: 0xFF0000}]
            Marks.Add({Type: "Spot", X1: 20, Y1: 20, X2: 80, Y2: 100, Width: 1, Shape: "Round", Dark: 60}), Say(Hex(50, 60) " " Hex(20, 60) " " Hex(19, 60) " " Hex(80, 60) " " Hex(120, 60) " " Hex(170, 40))
            Marks.Add({Type: "Spot", X1: 70, Y1: 20, X2: 130, Y2: 100, Width: 1, Shape: "Ellipse", Dark: 60}), Say(Hex(50, 60) " " Hex(75, 60) " " Hex(100, 60) " " Hex(127, 23) " " Marks.At(50, 60) " " Marks.At(20, 60) " " Marks.At(130, 60))
            Marks.Change({Dark: 80}), Say(Hex(140, 60) " " Marks.List[2].Dark " " Marks.List[3].Dark " " Marks.Style("Dark")), Marks.Undo(), Say(Hex(140, 60) " " Marks.List[2].Dark " " Marks.List[3].Dark)
            Marks.Remove(3), Marks.Remove(2), Say(Hex(140, 60) " " Hex(170, 40))
            Marks.List := [], Marks.Current := {Type: "Spot", X1: 20, Y1: 20, X2: 80, Y2: 100, Width: 1, Shape: "Round", Dark: 60}, Marks.Rebuild(), drawing := Format("{:06X} {:06X}", Marks.Picture.Pixel(50, 60), Marks.Picture.Pixel(120, 60))
            Marks.Current := "", Say(drawing " " Format("{:06X}", Marks.Picture.Pixel(120, 60)))
            Say(Marks.NextDark(60, true) " " Marks.NextDark(60, false) " " Marks.NextDark(90, true) " " Marks.NextDark(10, false) " " Marks.NextDark(45, true) " " Marks.NextDark(45, false))
            ; the inside and the border: a light inside half see-through within a solid border; the inside alone, in its box; seldom both the same
            Marks.Source := Picture(200, 120), Marks.Source.Graphics((g) => Gdip.FillRect(g, Gdip.Brush(0x0000FF), -1, -1, 202, 122)), Marks.Selected := 0, Marks.Layer := ""
            Shape(type, more) {
                mark := {Type: type, X1: 20, Y1: 20, X2: 120, Y2: 80, Color: 0xFF0000, Width: 8}
                for name, value in more.OwnProps()
                    mark.%name% := value
                return mark
            }
            seen := ""
            for kind in ["Rect", "Round", "Ellipse", "Cloud"]
                Drawn(Shape(kind, {FillColor: 0xFFFF00, FillOpacity: 50})), c := Marks.Layer.Pixel(70, 50), seen .= (Abs((c >> 16) - 128) < 4 && Abs((c >> 8 & 255) - 128) < 4 && Abs((c & 255) - 128) < 4) " " (kind = "Cloud" ? "" : Hex(70, 20)) "|"
            Say(seen), seen := ""
            for kind in ["Rect", "Ellipse", "Cloud"]
                Drawn(alone := Shape(kind, {FillColor: 0x00FF00, Border: false})), b := Marks.Bounds(alone), seen .= Hex(70, 50) " " Hex(70, 18) " " b.X " " b.W " " Marks.At(70, 50) "|"
            Say(seen), seen := ""
            ; the buttons: the inside chosen, a color, its opacity; no border, no inside either: the border is back; no border first: filled with its color
            Marks.List := [], Marks.Tool := "Rect", Marks.Target := "Border", Marks.Border := true, Marks.FillColor := -1, Marks.Color := 0xFF0000, Marks.Opacity := Marks.FillOpacity := 100
            for button in ["Color255", "Fill", "Color65535", "Opacity", "Border", "NoneBorder", "Opacity", "Fill", "NoneFill", "Border", "NoneBorder", "Color128"]
                Screenshot.Do(button), seen .= Marks.Color " " Marks.Border " " Marks.FillColor " " Marks.Opacity "/" Marks.FillOpacity "|"
            Say(seen)
            ; of a mark selected: only that one, undone in one step
            Marks.Tool := "", Marks.Target := "Border", Marks.List := [Shape("Rect", {}), Shape("Rect", {})], Marks.Selected := 1, Marks.Past := [], Screenshot.Do("NoneBorder"), mark := Marks.List[1]
            Say(mark.Border " " Format("{:X}", mark.FillColor) " " Marks.Of(Marks.List[2], "Border") " " Marks.Of(Marks.List[2], "FillColor") " " Marks.Color), Marks.Undo(), Say(Marks.Past.Length " " Marks.Of(Marks.List[1], "Border") " " Marks.Of(Marks.List[1], "FillColor"))
            Marks.Tool := "Line", Marks.Target := "Fill", Screenshot.Do("Color7"), Say(Marks.Color " " (Marks.FillColor != 7) " " Marks.OpacityName), Marks.Tool := ""
            ; selected: the frame beside the mark, blue and light blue; a corner's handle larger than a side's, cream inside; a line has no frame
            Marks.Source := Picture(200, 120), Shown(mark) => (Marks.List := [], Marks.Layer := Picture(200, 120), Marks.Layer.Graphics((g) => Marks.PaintSelected(g, mark)))
            Cream(x, y) => (c := Marks.Layer.Pixel(x, y), (c >> 16) > 0xF0 && (c >> 8 & 255) > 0xC8 && (c & 255) > 0x50 && (c & 255) < 0xE8)
            Wide(x, y) {
                count := 0
                Loop 21
                    count += Cream(x - 11 + A_Index, y)
                return count
            }
            box := {Type: "Rect", X1: 30, Y1: 30, X2: 170, Y2: 90, Width: 4}, Shown(box), blue := light := 0
            Loop 30
                c := Hex(50 + A_Index, 27), blue += c = "1883DC", light += c = "C0DCF5"
            Say(Cream(30, 30) " " Cream(100, 30) " " (Wide(170, 90) > Wide(100, 90) && Wide(100, 90) > 3) " " (blue > 8 && light > 8) " " Hex(65, 60))
            Shown({Type: "Arrow", X1: 30, Y1: 30, X2: 170, Y2: 90, Width: 4}), left := 0
            Loop 100
                left += Marks.Layer.Pixel(49 + A_Index, 27) != 0
            Say(Cream(30, 30) " " Cream(170, 90) " " left)
            ; what is taken at a point of a row or column: nothing (-) or the mark, as from:what. First each kind of mark, then one filled, also with a tool
            Row(what, from, to) {
                seen := "", last := ""
                Loop to - from + 1
                    if ((now := what(from + A_Index - 1)) != last)
                        seen .= (seen = "" ? "" : " ") (from + A_Index - 1) ":" (last := now)
                return seen
            }
            Hits(mark, edge := false, y := 60) => (Marks.List := [mark], Row((x) => Marks.At(x, y, edge) ? "yes" : "-", 0, 100))
            Framed(type, more := {}) {
                mark := {Type: type, X1: 20, Y1: 20, X2: 180, Y2: 100, Width: 4}
                for name, value in more.OwnProps()
                    mark.%name% := value
                return mark
            }
            Marks.Selected := 0, Say(Hits(Framed("Rect")) "|" Hits(Framed("Rect", {FillColor: 0xFF0000})) "|" Hits(Framed("Rect", {FillColor: 0xFF0000}), true) "|" Hits(Framed("Mosaic")) "|" Hits(Framed("Mosaic"), true))
            ; an ellipse: by its line, also between the sides, not in the empty corner of its box; selected: by the frame around it too
            Say(Hits(Framed("Ellipse"), , 32) "|" Hits(Framed("Ellipse", {FillColor: 0xFF0000}), , 32) "|" Hits(Framed("Ellipse"), , 20) "|" (Marks.Selected := 1, Hits(Framed("Ellipse"), , 32)))
            ; the area chosen, 100, 100 to 300, 200, along its top, down its left side and in a row across; a small one; then with a tool
            Marks.List := [], Marks.Selected := 0, Screenshot.X := Screenshot.Y := 0, Screenshot.Adjusting := true, Screenshot.DefineProp("MonitorAt", {Call: (*) => {Scale: 1}})
            Part(x, y) => (part := Screenshot.PartAt(x, y)) = "" ? "-" : part
            for tool in ["", "Rect"]
                Marks.Tool := tool, Screenshot.Area := {X: 100, Y: 100, W: 200, H: 100}, Say(Row((x) => Part(x, 99), 90, 310) "|" Row((y) => Part(99, y), 90, 210) "|" Row((x) => Part(x, 130), 90, 310))
            Screenshot.Area := {X: 100, Y: 100, W: 24, H: 24}, Say(Row((x) => Part(x, 99), 90, 134))
            ; a mark on the area's edge comes first; Ctrl aside, the pen and the highlighter take none
            Screenshot.Area := {X: 0, Y: 0, W: 200, H: 120}, Marks.List := [Framed("Rect"), Framed("Rect", {X1: 1, X2: 90, Y1: 40})], seen := ""
            for tool in ["", "Rect", "Text", "Pen", "Marker"]
                Marks.Tool := tool, seen .= Screenshot.MarkPartAt(1, 40) "," Screenshot.MarkPartAt(180, 70) "," Screenshot.MarkPartAt(140, 70) " "
            Say(seen), Marks.Tool := "", Screenshot.Adjusting := false
            ; a small mark, 24 wide: its line between the handles moves it
            Say(Row((x) => (id := Marks.HandleAt(Framed("Rect", {X2: 44, Y2: 44}), x, 20)) = "" ? "-" : id, 10, 54))
            ; turns of the wheel: one, five in one message with Ctrl, two halves, a half and then the other way
            Say(Screenshot.Turns(120 << 16) " " Screenshot.Turns(-600 << 16 & 0xFFFFFFFF | 8) " " Screenshot.Turns(60 << 16) " " Screenshot.Turns(60 << 16) " " Screenshot.Turns(60 << 16) " " Screenshot.Turns(-120 << 16 & 0xFFFFFFFF))
        )", script, "UTF-8")
        try {
            RunWait('"' A_AhkPath '" /ErrorStdOut "' script '" "' result '"', root, "Hide")
            lines := StrSplit(FileRead(result, "UTF-8"), "`n", "`r")
            for each in [["corner and side of a shape", "10,20 130,80|110,70 30,30|10,20 130,70|10,70 110,30"], ["drawn from its lower right corner; a side pulled past the other", "10,20 130,80|110,20 160,70"]
                , ["Shift: a circle; not for a side", "10,20 110,120|10,20 130,70"], ["nothing left: as it was", "10,20 110,70"]
                , ["ends of a line; Shift: level or 45 degrees", "10,20 130,80|30,30 110,70|10,20 110,20|10,70 110,70"], ["text: larger, smaller, the limits", "1|1|4|1|40"], ["number: larger, the limit", "14|4|1"]
                , ["found near it, the nearest on a small one", "SE|N|||SE|W|"], ["which; in the middle only of a long side", "NW NE SW SE N S W E|Start End||NW NE SW SE W E"]
                , ["half see-through, its outline too", "1 1 1 0000FF"], ["a cloud: in its box, empty inside", "0 0000FF 0 1"], ["... filled", "FF0000 1"], ["opacity, click by click; without one", "75 50 50 25 100|100"], ["short arrow: two heads share it", "10|20"]
                , ["a text: letters only, an outline, a box, a frame", "0000FF 0 0000FF 0|0000FF 1 0000FF 0|E81123 1 0000FF 1|FFFFFF 1 0000FF 1"], ["black or white against a color; its font", "0000FF 000000 FFFFFF 000000 1 Arial 1 1 1"]
                , ["a spotlight: the rest darker, not a mark", "0000FF 0000FF 000066 000066 000066 FF0000"], ["two together; found by their edges", "0000FF 0000FF 0000FF 000066 0 2 3"]
                , ["how dark: both", "000033 80 80 80"], ["... undone", "000066 60 60"], ["none left: as it was", "0000FF FF0000"], ["seen while it is drawn, gone when cancelled", "0000FF 000066 0000FF"], ["darker and lighter by tens", "70 50 90 10 50 40"], ["a light inside in a solid border", "1 FF0000|1 FF0000|1 FF0000|1 |"], ["the inside alone, in its box", "00FF00 0000FF 18 104 1|00FF00 0000FF 18 104 1|00FF00 0000FF 18 104 1|"]
                , ["the buttons: border and inside apart, never both none", "255 1 -1 100/100|255 1 -1 100/100|255 1 65535 100/100|255 1 65535 100/75|255 1 65535 100/75|255 0 65535 100/75|255 0 65535 100/50|255 0 65535 100/50|255 1 -1 100/50|255 1 -1 100/50|255 0 255 100/100|128 1 255 100/100|"]
                , ["no border for the mark selected only", "0 FF0000 1 -1 128"], ["... undone at once", "0 1 -1"], ["a line: its color, whatever was chosen for shapes", "7 1 Opacity"], ["selected: its frame and handles", "1 1 1 1 000000"], ["... a line: only its ends", "1 1 0"]
                , ["taken: by the line of a shape, by its border with a tool", "0:- 13:yes 28:-|0:- 13:yes|0:- 13:yes 28:-|0:- 13:yes|0:- 13:yes 28:-"]
                , ["an ellipse: by its line, selected by its frame too", "0:- 30:yes 62:-|0:- 30:yes|0:- 54:yes|0:- 13:yes 28:- 30:yes 62:-"]
                , ["the area: handles, moved between them, its inside", "90:- 92:NW 109:Move 192:N 209:Move 292:NE 309:-|90:- 92:NW 109:Move 142:W 159:Move 192:SW 209:-|90:- 92:Move 103:Inside 297:Move 309:-"]
                , ["... with a tool: only from outside", "90:- 92:NW 109:Move 192:N 209:Move 292:NE 309:-|90:- 92:NW 109:Move 142:W 159:Move 192:SW 209:-|90:- 92:Move 100:Inside 300:Move 309:-"]
                , ["... a short side: no handle in its middle", "90:- 92:NW 107:Move 118:NE 133:-"]
                , ["a mark at its edge comes first; with a pen none", "Mark,Mark, Mark,Mark, Mark,Mark, ,, ,, "]
                , ["a small mark: moved between its corners", "10:- 13:NW 28:- 37:NE 52:-"]
                , ["turns of the wheel", "1 -5 0 1 0 -1"]]
                eq(each[1], lines.Has(A_Index) ? lines[A_Index] : "", each[2])
        } finally
            DirDelete(root, true)
    }

    static Screenshots() {
        eq := (n, a, e) => TestRunner.Equal("Screenshots." n, a, e), ok := (n, c) => TestRunner.True("Screenshots." n, c)
        settings := AppSettings.Feature("Screenshot"), saved := settings.Clone(), savedStart := ScreenshotProvider.StartFn, savedScript := ScreenshotProvider.Script, started := ""
        titles(results) {
            list := ""
            for item in results
                list .= item.Uid " "
            return RTrim(list)
        }
        HasHint(results) {
            for item in results
                if (item.AutoComplete = "screenshot ")
                    return true
            return false
        }
        eq("PrintScreen before Windows' own", App.HotkeyName("PrintScreen") " " App.HotkeyName("^PrintScreen") " " App.HotkeyName("$PrintScreen") " " App.HotkeyName("^!c"), "$PrintScreen $^PrintScreen $PrintScreen ^!c")
        try {
            settings["Enabled"] := 1, settings["Keyword"] := "cap"
            eq("cap: the hint", ScreenshotProvider.Search(SearchQuery("cap")).Length, 1)
            all := ScreenshotProvider.Search(SearchQuery("cap "))
            eq("cap and a space: every command", all.Length, ScreenshotProvider.Modes.Count), eq("the plain one first", all[1].Uid, "system:Screenshot"), ok("nothing else beside them", all[1].Exclusive)
            eq("cap record", titles(ScreenshotProvider.Search(SearchQuery("cap record"))), "system:ScreenshotRecord")
            eq("another word", ScreenshotProvider.Search(SearchQuery("captain")).Length, 0)
            settings["Keyword"] := AppSettings.Defaults()["Features"]["Screenshot"]["Keyword"]   ; "screenshot" below: the name of the first command
            eq("the default keyword", settings["Keyword"], "ss")
            all := ScreenshotProvider.Search(SearchQuery("ss ")), eq("ss and a space: every command", all.Length, ScreenshotProvider.Modes.Count), settings["Keyword"] := "screenshot"
            found := SystemProvider.Search(SearchQuery("screenshot")), found.Push(ScreenshotProvider.Search(SearchQuery("screenshot"))*), found := ProviderRegistry.SortByScore(found), eq("typed without a space: Enter takes one, the hint comes after", found[1].Uid, "system:Screenshot")
            ok("... the hint is there", HasHint(found)), all := ScreenshotProvider.Search(SearchQuery("screenshot "))
            eq("with a space: every command", all.Length, ScreenshotProvider.Modes.Count), eq("screenshot record", titles(ScreenshotProvider.Search(SearchQuery("screenshot record"))), "system:ScreenshotRecord")
            ok("found without the keyword", InStr(titles(SystemProvider.Search(SearchQuery("long screenshot"))), "system:ScreenshotLong"))
            settings["Enabled"] := 0
            ok("off: not offered", !InStr(titles(SystemProvider.Search(SearchQuery("long screenshot"))), "Screenshot"))
            settings["Enabled"] := 1, given := {}, ScreenshotProvider.Script := A_ScriptDir "\..\Src\Extensions\Screenshot\Screenshot.ahk"
            ScreenshotProvider.StartFn := (line) => (started := line, given.Settings := EnvGet("ALTRUN_SHOT"), given.Texts := EnvGet("ALTRUN_SHOT_TEXT"))
            settings["OutlineColor"] := "#e81123", settings["Dim"] := 30, theme := ThemeManager.Current, ThemeManager.Current := Map("Background", "1E1F22", "Title", "#E8E8E8", "Border", "a name")
            try SystemProvider.RunCommand("ScreenshotLong")
            finally ThemeManager.Current := theme
            ok("the program and its mode", TextTools.Match(started, 'Screenshot\\Screenshot\.ahk" scroll$')), ok("the color", InStr(given.Settings, "`nOutlineColor=0xe81123`n")), ok("a number", InStr(given.Settings, "`nDim=30`n"))
            ok("when it was asked for", TextTools.Match(given.Settings, "`nAsked=(\d+)$", &m) && Abs(Logger.Ms() - m[1]) < 5000)
            eq("not left behind for other programs", EnvGet("ALTRUN_SHOT") EnvGet("ALTRUN_SHOT_TEXT"), "")
            ok("the notices in the theme's colors", InStr(given.Settings, "`nNoticeBack=1E1F22`n") && InStr(given.Settings, "`nNoticeText=E8E8E8`n") && InStr(given.Settings, "`nNoticeFont=") && !InStr(given.Settings, "NoticeEdge"))
            settings["OutlineColor"] := "nonsense", ok("a wrong color: the default", InStr(ScreenshotProvider.SettingLines(), "OutlineColor=0x0078D7`n"))
            ; how to stop a recording, said before it starts: its hotkey, not one of another command or one for some window only
            hotkeys := AppSettings.Data["Hotkeys"], keyOf := () => TextTools.Match(ScreenshotProvider.SettingLines(), "`nRecordKey=([^`n]*)`n", &m) ? m[1] : "none"
            try {
                AppSettings.Data["Hotkeys"] := [], eq("the hotkey of a recording: none", keyOf(), "")
                AppSettings.Data["Hotkeys"] := [Map("Key", "^!s", "Action", "ScreenshotLong"), Map("Key", "^!w", "Action", "ScreenshotRecord", "WinTitle", "Notepad"), Map("Key", "", "Action", "ScreenshotRecord"), Map("Key", "^!r", "Action", "ScreenshotRecord")]
                eq("... the one that always works", keyOf(), "Ctrl+Alt+R")
            } finally AppSettings.Data["Hotkeys"] := hotkeys
            ; the log: which one was started, why one couldn't be (without paths), and whether the program is to tell its steps
            Throws(message) {
                throw Error(message)
            }
            lines := [], savedLog := [Logger.Enabled, Logger.GetOwnPropDesc("Debug"), Logger.GetOwnPropDesc("Warn")]
            Logger.DefineProp("Debug", {Call: (self, line) => lines.Push("DBG " line)}), Logger.DefineProp("Warn", {Call: (self, line) => lines.Push("WRN " line)})
            try {
                for on in [true, false]
                    Logger.Enabled := on, eq("steps told: debug log " (on ? "on" : "off"), InStr(ScreenshotProvider.SettingLines(), "`nDebugLog=" (on ? 1 : 0) "`n") > 0, true)
                ScreenshotProvider.Start("ScreenshotRecord"), ScreenshotProvider.StartFn := (line) => Throws("Failed: C:\My folder\ALTRun.exe"), ScreenshotProvider.Start("ScreenshotText")
                ScreenshotProvider.Script := A_Temp "\not there.ahk", ScreenshotProvider.Start("Screenshot"), Hud.Hide()
            } finally Logger.Enabled := savedLog[1], Logger.DefineProp("Debug", savedLog[2]), Logger.DefineProp("Warn", savedLog[3])
            eq("what the log says", TextTools.JoinList(lines, "|"), "DBG Screenshot: start ScreenshotRecord|DBG Screenshot: start ScreenshotText|WRN Screenshot: ScreenshotText couldn't start: Failed: (path)|WRN Screenshot: the program is missing (Screenshot)")
        } finally {
            ScreenshotProvider.StartFn := savedStart, ScreenshotProvider.Script := savedScript
            for name, value in saved
                settings[name] := value
        }
        ; the program knows every setting it is given, and has a text for each it asks for
        dir := A_ScriptDir "\..\Src\Extensions\Screenshot\", code := ""
        Loop Files, dir "*.ahk"
            code .= FileRead(A_LoopFileFullPath, "UTF-8") "`n"
        known := SubStr(code, InStr(code, "static Defaults := Map("), 1600), unknown := "", missing := ""
        Loop Parse, ScreenshotProvider.SettingLines(), "`n"
            if !InStr(known, '"' StrSplit(A_LoopField, "=")[1] '"')
                unknown .= A_LoopField " "
        eq("settings the program doesn't know", unknown, "")
        pos := 1
        while (pos := RegExMatch(code, 'Words\.Get\("([\w.]+)"[,)]', &m, pos))
            missing .= I18n.Strings.Has("Shot." m[1]) ? "" : m[1] " ", pos += m.Len
        for id in ["Rect", "Round", "Border", "Fill", "NoneBorder", "NoneFill", "Ellipse", "Line", "Arrow", "Pen", "Marker", "Text", "Number", "Mosaic", "Blur", "Undo", "Redo", "Scroll", "Record", "Ocr", "Pin", "Save", "Cancel", "Done", "Stop", "Folder", "More", "Width", "Block", "Color", "Cloud", "Opacity", "Dash", "HeadSolid", "HeadHollow", "HeadOpen", "HeadBoth", "Font", "LookPlain", "LookOutline", "LookBox", "LookFrame", "Spot", "SpotRound", "SpotEllipse", "Dark"]
            missing .= I18n.Strings.Has("Shot.Tip." id) ? "" : "Tip." id " "
        eq("texts that are missing", missing, "")
        ok("a line for each text", InStr(ScreenshotProvider.TextLines(), "`nTip.Rect=") && InStr(ScreenshotProvider.TextLines(), "\n"))
    }

    ; The Scripts folder's subfolders (#975): only with Features.Scripts.Subfolders, up to MaxDepth levels down, not Lib / node_modules /
    ; venv / . and _ folders; files starting with . or _ are never read (#1035); a script in one is named by its path from the folder, the folder's own scripts first
    static ScriptSubfolders() {
        eq := (n, a, e) => TestRunner.Equal("ScriptSubfolders." n, a, e)
        root := A_Temp "\ALTRun-script-subfolders-test"
        try DirDelete(root, true)
        DirCreate(root)
        root := TestRunner.LongPath(root)
        for each in ["a.ahk", "_tray.ahk", ".hidden.ps1", "b_c.ahk", "Tools\_shared.ahk", "Tools\ocr.ahk", "Tools\Deep\x.ahk", "Tools\Deep\Deeper\d3.ahk", "Tools\Deep\Deeper\Deepest\too-deep.ahk", "Another\ocr.ahk"
                   , "Lib\lib.ahk", "lib2\ok.ahk", "_helpers\h.ahk", ".git\g.ahk", "node_modules\n.ahk", "venv\Scripts\activate.bat", "Tools\notes.txt"] {
            SplitPath(root "\" each, , &dir), DirCreate(dir)
            FileAppend("; @altrun.title " StrReplace(each, "\", " ") "`n", root "\" each, "UTF-8")
        }
        setting := AppSettings.Feature("Scripts")
        saved := [ScriptProvider.Folder, ScriptProvider.Scripts, setting.Has("Subfolders") ? setting["Subfolders"] : 0]
        names() {
            list := ""
            for script in ScriptProvider.Scripts
                list .= script.Name "|"
            return list
        }
        try {
            ScriptProvider.Folder := root, setting["Subfolders"] := 0
            ScriptProvider.Load()
            eq("off: the folder's own, not _ / . files", names(), "a.ahk|b_c.ahk|")
            eq("off by default", AppSettings.Defaults()["Features"]["Scripts"]["Subfolders"], 0)
            setting["Subfolders"] := 1
            ScriptProvider.Load()
            eq("on: by folder, three levels, not Lib / _ / . / node_modules / venv", names()
                , "a.ahk|b_c.ahk|Another\ocr.ahk|lib2\ok.ahk|Tools\ocr.ahk|Tools\Deep\x.ahk|Tools\Deep\Deeper\d3.ahk|")
            ocr := ScriptProvider.FindByName("tools\OCR.ahk")
            eq("found by its path (any case)", IsObject(ocr) ? ocr.Path : "", root "\Tools\ocr.ahk")
            eq("subfolder, file name, uid", ocr.Subfolder "|" ocr.FileName "|" ScriptProvider.Uid(ocr), "Tools|ocr.ahk|script:tools\ocr.ahk")
            eq("same file name in two folders", ScriptProvider.FindByName("Another\ocr.ahk").Path, root "\Another\ocr.ahk")
            eq("the folder's own: as before", ScriptProvider.Uid(ScriptProvider.FindByName("a.ahk")) "|" ScriptProvider.FindByName("a.ahk").Subfolder, "script:a.ahk|")
            ; By file name (TC Commands, Media Keys): also in a subfolder, the first folder that has it; the folder's own first
            eq("by file name: in a subfolder", ScriptProvider.FindByFileName("X.ahk").Path, root "\Tools\Deep\x.ahk")
            eq("by file name: two folders, the first", ScriptProvider.FindByFileName("ocr.ahk").Path, root "\Another\ocr.ahk")
            eq("by file name: none", ScriptProvider.FindByFileName("missing.ahk"), "")
            FileAppend("; @altrun.title Own ocr`n", root "\ocr.ahk", "UTF-8")
            ScriptProvider.Load()
            eq("by file name: the folder's own first", ScriptProvider.FindByFileName("ocr.ahk").Path, root "\ocr.ahk")
            FileAppend("; @altrun.title Fresh`n", root "\Tools\Deep\fresh.ahk", "UTF-8")
            ScriptProvider._checked := 0                                     ; a new file in a subfolder: read again at the next search
            found := ""
            for item in ScriptProvider.Search(SearchQuery("fresh"))
                found .= item.Title "|"
            eq("refresh: a new file in a subfolder", found, "Fresh|")
        } finally {
            ScriptProvider.Folder := saved[1], ScriptProvider.Scripts := saved[2], setting["Subfolders"] := saved[3]
            try DirDelete(root, true)
        }
    }

    ; Another Scripts folder (#1157): a hotkey follows its script where the very same file is in the new folder too, both ways; not to
    ; another file of the same name. Then the same through Preferences: only what is saved changes
    static ScriptHotkeysFollow() {
        eq := (n, a, e) => TestRunner.Equal("ScriptHotkeysFollow." n, a, e)
        root := A_Temp "\ALTRun-script-follow-test"
        try DirDelete(root, true)
        for each in ["own.ahk", "same.ahk", "Tools\ocr.ahk", "Tools\same.ahk", "Tools\Deep\x.ahk", "Tools2\ocr.ahk"] {
            SplitPath(root "\" each, , &dir), DirCreate(dir)
            FileAppend("; " each, root "\" each, "UTF-8")
        }
        settings := Map("Hotkeys", []), tools := root "\Tools"
        set(actions*) {
            settings["Hotkeys"] := []
            for action in actions
                settings["Hotkeys"].Push(Map("Key", "F" A_Index, "Action", action))
        }
        actions(data) {
            text := ""
            for entry in data["Hotkeys"]
                text .= (entry.Has("Action") ? entry["Action"] : "-") "|"
            return text
        }
        try {
            set("script:own.ahk", "script:tools\OCR.ahk", "script:Tools\Deep\x.ahk", "script:same.ahk", "script:Tools2\ocr.ahk", "script:Tools\gone.ahk", "custom:ocr.ahk", "Lock")
            settings["Hotkeys"].Push(Map("Key", "F9"))
            before := actions(settings)
            eq("to a subfolder: how many", ScriptProvider.FollowFolder(settings, root, tools), 2)
            eq("to a subfolder", actions(settings), "script:own.ahk|script:OCR.ahk|script:Deep\x.ahk|script:same.ahk|script:Tools2\ocr.ahk|script:Tools\gone.ahk|custom:ocr.ahk|Lock|-|")
            set("script:ocr.ahk", "script:Deep\x.ahk", "script:own.ahk")
            eq("to the parent: how many", ScriptProvider.FollowFolder(settings, tools "\", StrUpper(root)), 2)
            eq("to the parent", actions(settings), "script:Tools\ocr.ahk|script:Tools\Deep\x.ahk|script:own.ahk|")
            eq("the same folder, written otherwise", ScriptProvider.FollowFolder(settings, root, root "\Tools\..\") "|" actions(settings), "0|script:Tools\ocr.ahk|script:Tools\Deep\x.ahk|script:own.ahk|")
            eq("a folder that only begins the same", ScriptProvider.FollowFolder(settings, root, root "\Too") "|" ScriptProvider.FollowFolder(Map(), root, tools), "0|0")

            savedData := AppSettings.Data, savedFile := AppSettings.File
            restart := App.GetOwnPropDesc("Restart"), helper := PreferencesWindow.GetOwnPropDesc("_ApplyAdminHelper")
            try {
                App.DefineProp("Restart", {Call: (*) => 0}), PreferencesWindow.DefineProp("_ApplyAdminHelper", {Call: (*) => true})
                AppSettings.File := root "\ALTRun.json", AppSettings.Data := PreferencesWindow.DeepCopy(savedData)
                AppSettings.General["LaunchAtLogin"] := 0
                AppSettings.Feature("Scripts")["Folder"] := root
                AppSettings.Data["Hotkeys"] := [Map("Key", "^!F9", "Action", "script:Tools\ocr.ahk", "WinTitle", "")]
                PreferencesWindow.Show("Prefs.Page.Scripts", -3000, -3000)
                for ctrl in PreferencesWindow.Pages[PreferencesWindow._page].Controls
                    if (ctrl.Type = "Edit" && ctrl.Value = root)
                        ctrl.Value := tools
                PreferencesWindow.Save(false)
                AppSettings.Data := JSON.Parse(FileRead(AppSettings.File, "UTF-8"))
                eq("saved in Preferences", AppSettings.Feature("Scripts")["Folder"] "|" actions(AppSettings.Data), tools "|script:ocr.ahk|")
            } finally {
                App.DefineProp("Restart", restart), PreferencesWindow.DefineProp("_ApplyAdminHelper", helper)
                PreferencesWindow.Close()
                AppSettings.Data := savedData, AppSettings.File := savedFile
            }
        } finally
            try DirDelete(root, true)
    }

    static Scripts() {
        eq := (n, a, e) => TestRunner.Equal("Scripts." n, a, e)
        root := A_Temp "\ALTRun-scripts-test"
        try DirDelete(root, true)
        DirCreate(root)
        root := TestRunner.LongPath(root)
        FileAppend("; @altrun.title Restart Explorer`n; @altrun.keyword rex`n; @altrun.mode silent`nProcessClose(`"explorer.exe`")`n", root "\restart.ahk", "UTF-8")
        FileAppend("# @altrun.title  Ping Host`n# @altrun.keyword ping`n# @altrun.argument Host name or IP`n# @altrun.mode output`nping $args[0]`n", root "\ping.ps1", "UTF-8")
        FileAppend("@echo off`nREM @altrun.title Clean Temp`necho done`n", root "\clean.bat", "UTF-8")
        FileAppend("not a script", root "\notes.txt")
        saved := [ScriptProvider.Folder, ScriptProvider.Scripts]
        ScriptProvider.Folder := root
        ScriptProvider.Load()
        eq("loaded", ScriptProvider.Scripts.Length, 3)
        byTitle := Map()
        for script in ScriptProvider.Scripts
            byTitle[script.Title] := script
        eq("meta", byTitle["Ping Host"].Keyword "|" byTitle["Ping Host"].Argument "|" byTitle["Ping Host"].Mode, "ping|Host name or IP|output")
        eq("bat comment, default mode", byTitle["Clean Temp"].Mode, "window")
        titles(text) {
            list := ""
            for item in ProviderRegistry.SortByScore(ScriptProvider.Search(SearchQuery(text)))
                list .= item.Title "|"
            return RTrim(list, "|")
        }
        eq("by title", titles("restart"), "Restart Explorer")
        eq("by keyword", titles("rex"), "Restart Explorer")
        items := ScriptProvider.Search(SearchQuery("ping 10.0.0.1"))
        eq("argument", items.Length "|" items[1].Title "|" items[1].Exclusive, "1|Ping Host: 10.0.0.1|1")
        items[1].Provider := ScriptProvider.Id                              ; as ProviderRegistry sets it when it gathers the results
        savedProviders := ProviderRegistry.Providers, ProviderRegistry.Providers := [ScriptProvider, CustomCommandProvider]   ; found by Id
        try eq("F3 edits in another program: the search window doesn't come back", ResultActions.EditsElsewhere(items[1]) "|"
            ResultActions.EditsElsewhere(ResultItem("Notepad", "", {Provider: CustomCommandProvider.Id, Source: Map()})) "|"
            ResultActions.EditsElsewhere(ResultItem("Fallback")), "1|0|0")
        finally
            ProviderRegistry.Providers := savedProviders
        item := ""
        for found in ScriptProvider.Search(SearchQuery("pin"))
            if (found.Source.Title = "Ping Host")
                item := found
        eq("needs argument: complete keyword", item.Valid "|" item.AutoComplete, "0|ping ")
        eq("script keyword: all scripts", titles("script "), "Clean Temp|Ping Host|Restart Explorer")
        eq("script keyword: by name", titles("script expl"), "Restart Explorer")
        onlyScripts := ScriptProvider.Search(SearchQuery("script clean"))
        eq("script keyword: exclusive", onlyScripts.Length "|" onlyScripts[1].Exclusive, "1|1")
        hint := ScriptProvider.Search(SearchQuery("script"))                ; without the space: only a hint
        eq("keyword without space: a hint", hint.Length "|" hint[1].Valid "|" hint[1].Exclusive "|" hint[1].Subtitle, "1|0|0|script ...")
        eq("keyword without space: hint score", hint[1].Score, ResultItem.KeywordHintScore)
        eq("keyword without space: Enter / Tab complete", hint[1].AutoComplete, "script ")
        prefix := ScriptProvider.Search(SearchQuery("scrip"))               ; not typed in full yet: the hint at the end of the list
        eq("keyword start: a hint", prefix.Length "|" prefix[1].Valid "|" prefix[1].AutoComplete "|" prefix[1].Score, "1|0|script |" ResultItem.KeywordPrefixHintScore)
        eq("keyword start: two letters are not enough", ScriptProvider.Search(SearchQuery("sc")).Length, 0)
        eq("keyword with space: no hint", titles("script "), "Clean Temp|Ping Host|Restart Explorer")
        eq("default script keyword", AppSettings.Defaults()["Features"]["Scripts"]["Keyword"], "script")
        eq("ps1 command", ScriptProvider.CommandLine(byTitle["Ping Host"], "a b"), '"' A_WinDir '\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "' root '\ping.ps1" "a b"')
        eq("bat command", ScriptProvider.CommandLine(byTitle["Clean Temp"]), A_ComSpec ' /c ""' root '\clean.bat""')
        ; arguments as programs read them; through cmd.exe (batch files) a quote isn't safe and is refused
        eq("argument: quote and trailing backslash", ScriptProvider.CommandLine(byTitle["Ping Host"], 'say "hi" C:\'), '"' A_WinDir '\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "' root '\ping.ps1" "say \"hi\" C:\\"')
        eq("through cmd: batch files only", ScriptProvider.ThroughCmd({Ext: "bat", Mode: "silent"}) "|" ScriptProvider.ThroughCmd({Ext: "cmd", Mode: "window"}) "|"
            . ScriptProvider.ThroughCmd({Ext: "ps1", Mode: "output"}) "|" ScriptProvider.ThroughCmd({Ext: "ahk", Mode: "silent"}) "|" ScriptProvider.ThroughCmd({Ext: "py", Mode: "window"}), "1|1|0|0|0")
        eq("background ahk: errors printed", ScriptProvider.BackgroundLine(byTitle["Restart Explorer"], 'a "b" & c')
            , '"' A_AhkPath '"' (A_IsCompiled ? " /script" : "") ' /ErrorStdOut "' root '\restart.ahk" "a \"b\" & c"')
        eq("background ps1: as in a window", ScriptProvider.BackgroundLine(byTitle["Ping Host"], "x"), ScriptProvider.CommandLine(byTitle["Ping Host"], "x"))
        ; output files of earlier runs are deleted after a day
        FileAppend("old", root "\ALTRun-script-1.txt"), FileAppend("new", root "\ALTRun-script-2.txt")
        FileSetTime(DateAdd(A_Now, -25, "Hours"), root "\ALTRun-script-1.txt", "M")
        ScriptProvider.CleanOutputs(root)
        eq("old output deleted, new kept", (FileExist(root "\ALTRun-script-1.txt") ? 1 : 0) "|" (FileExist(root "\ALTRun-script-2.txt") ? 1 : 0), "0|1")
        ProviderTests._ScriptFinished(eq, byTitle["Restart Explorer"], byTitle["Ping Host"], root)
        FileAppend("; @altrun.title New One`n", root "\new.ahk", "UTF-8")
        ScriptProvider._checked := 0                                         ; the folder changed: read again at the next search
        eq("refresh", titles("new one"), "New One")
        ScriptProvider.Folder := saved[1], ScriptProvider.Scripts := saved[2]
        ; Opening the Scripts folder the first time creates it empty (ready-made scripts are in the script library, docs\scripts);
        ; the library's scripts read as their headers say
        examples := A_Temp "\ALTRunScriptExamples"
        try DirDelete(examples, true)
        savedOpen := ActionCatalog.GetOwnPropDesc("OpenFolder"), opened := ""
        ActionCatalog.DefineProp("OpenFolder", {Call: (this, folder) => opened := folder})
        ScriptProvider.Folder := examples
        try {
            ScriptProvider.OpenFolder()
            eq("open folder: created and opened", opened "|" DirExist(examples), examples "|D")
            ScriptProvider.Load()
            eq("open folder: empty", ScriptProvider.Scripts.Length, 0)
            Loop Files, A_ScriptDir "\..\docs\scripts\*.*", "F"
                if (A_LoopFileExt != "md")
                    FileCopy(A_LoopFileFullPath, examples "\" A_LoopFileName)
            ScriptProvider.Load()
            found := Map()
            for script in ScriptProvider.Scripts
                found[script.Name] := script.Title "|" script.Mode "|" script.Keyword "|" script.Argument
            eq("library filter", found.Get("Environment Variables.ahk", ""), "Environment Variables|filter|envvar|part of a name")
            eq("library bat", found.Get("Who Uses a Port.bat", ""), "Who Uses a Port|window|port|a port number")
            eq("library ps1", found.Get("IP Addresses.ps1", ""), "IP Addresses|output||")
            eq("library ps1 with BOM", found.Get("File Hash.ps1", ""), "File Hash|output|hash|file path")
            ; While waiting for an argument the subtitle says what to type next (scripts, custom commands, web searches)
            port := ""                                                      ; the port script's result ("port" also matches other library scripts' titles)
            for item in ScriptProvider.Search(SearchQuery("port"))
                if InStr(item.Subtitle, "Who Uses a Port.bat")
                    port := item
            eq("waiting hint: script", port ? port.Subtitle : "", I18n.T("Search.TypeArgAfter", "port", "a port number") " · " I18n.T("Script.Subtitle", "Who Uses a Port.bat"))
            eq("waiting: script autocompletes", port ? port.Valid "|" port.AutoComplete : "", "0|port ")
            ping := Map("Title", "Ping", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ping {query}", "Keyword", "ping")
            TestRunner.True("Scripts.waiting hint: custom command", InStr(CustomCommandProvider._ToItem(ping, 100).Subtitle, I18n.T("Search.TypeAfter", "ping") " · ") = 1)
            TestRunner.True("Scripts.with argument: no hint", !InStr(CustomCommandProvider._ToItem(ping, 100, "8.8.8.8").Subtitle, I18n.T("Search.TypeAfter", "ping")))
            eq("waiting hint: web search", WebSearchProvider.ItemFor(Map("Title", "Google", "Keyword", "g", "Url", "https://example.com/?q={query}"), "").Subtitle, I18n.T("Search.TypeAfter", "g"))
            ScriptProvider.OpenFolder()
            eq("open folder: existing folder untouched", FileExist(examples "\Who Uses a Port.bat") ? 1 : 0, 1)
        } finally {
            ActionCatalog.DefineProp("OpenFolder", savedOpen)
            ScriptProvider.Folder := saved[1], ScriptProvider.Scripts := saved[2]
            try DirDelete(examples, true)
        }
        DirDelete(root, true)
    }

    ; A filter script as ScriptProvider.ReadScript makes it, in C:\s (ScriptFilter tests)
    static _FilterScript(name, keyword) {
        SplitPath(name, , , &ext, &baseName)
        return {Path: "C:\s\" name, Name: name, Ext: ext, Title: StrTitle(baseName), Keyword: keyword, Argument: "", Mode: "filter", Selection: [], FilterBy: "script", Keys: []}
    }

    ; Live results of a filter script (ScriptFilter): what it prints -> results (JSON or one per line), the type guessed from the
    ; target, web icons dropped, at most MaxItems; a run's result -> items, the error row or "No results"
    static ScriptFilterParse() {
        eq := (n, a, e) => TestRunner.Equal("ScriptFilterParse." n, a, e)
        show(items) {
            list := ""
            for each in items
                list .= each.Title "|" each.Type "|" each.Arg "|" each.Icon "|" each.Uid "|" each.Valid "|" each.AutoComplete "|" each.LargeText "/"
            return list
        }
        items := ScriptFilter.Parse('`n {"items": [{"title": "A", "subtitle": "s", "arg": "C:\\x\\", "uid": "a", "icon": {"path": "C:\\i.ico"}, "text": {"largetype": "L"}},'
            . ' {"title": ""}, {"title": "Web", "arg": "https://e.test", "icon": "https://e.test/i.png", "valid": false, "autocomplete": "web"}, {"title": "T", "type": "default"}, 5, {"title": 7, "extra": [1]}]}')
        eq("JSON", show(items), "A|folder|C:\x\|C:\i.ico|a|1||L/Web|url|https://e.test||" "|0|web|/T|text|T|||1||/7|text|7|||1||/")
        eq("subtitle", items[1].Subtitle, "s")
        items := ScriptFilter.Parse("One`tsub`tC:\f.txt`r`n`r`nTwo`t`t`tfolder`t res:imageres.dll,-3 `nmailto:x@example.test`n`tno title")
        eq("lines", show(items), "One|file|C:\f.txt||" "|1||/Two|folder|Two|res:imageres.dll,-3||1||/mailto:x@example.test|url|mailto:x@example.test|||1||/")
        eq("type guessed from the form only", ScriptFilter.KindOf("", "\\server\share\a") ScriptFilter.KindOf("", "C:\") ScriptFilter.KindOf("", "obsidian://open")
            . ScriptFilter.KindOf("FILE", "x") ScriptFilter.KindOf("", "hello") ScriptFilter.KindOf("", "\\"), "filefolderurlfiletexttext")
        many := ""
        Loop 250
            many .= "item " A_Index "`n"
        eq("at most MaxItems", ScriptFilter.Parse(many).Length, ScriptFilter.MaxItems)
        problem := ""
        try ScriptFilter.Parse('{"items": [')
        catch as e
            problem := e.Message
        TestRunner.True("ScriptFilterParse.bad JSON throws: " problem, problem != "")
        problem := ""
        try ScriptFilter.Parse('{"x": 1}')
        catch as e
            problem := e.Message
        eq("no items list", problem, I18n.T("ScriptFilter.NoItems"))

        readRun := (out, err := "", code := 0, timedOut := false, failed := "") => ScriptFilter.Read({Stdout: out, Stderr: err, ExitCode: code, TimedOut: timedOut, Error: failed})
        entry := readRun("A`nB", "a warning", 1)
        eq("items win over the exit code", entry.Items.Length "|" entry.Error, "2|")
        entry := readRun("", "`n boom `nmore", 2)
        eq("stderr's first line", entry.Error "|" entry.Detail, "boom|boom `nmore")
        eq("no items, exit 0", readRun("").Error "|" readRun("").Items.Length, "|0")
        eq("exit code", readRun("", "", 3).Error, I18n.T("ScriptFilter.ExitCode", 3))
        TestRunner.True("ScriptFilterParse.bad JSON row", InStr(readRun('{"items": [').Error, I18n.T("ScriptFilter.BadJson", "")) = 1)
        eq("timed out", readRun("", "", "", true).Error, I18n.T("ScriptFilter.TimedOut", 10))
        eq("can't start", readRun("", "", "", false, "(2) not found").Error, I18n.T("ScriptFilter.CantStart", "(2) not found"))

        script := ProviderTests._FilterScript("find.ahk", "fd")
        rows := ScriptFilter.Rows(script, readRun('{"items": [{"title": "F", "arg": "C:\\f.txt", "uid": "f"}, {"title": "U", "arg": "https://e.test", "autocomplete": "u"}, {"title": "T"}]}'))
        list := ""
        for row in rows
            list .= row.Title "|" row.Kind "|" row.Icon "|" row.Uid "|" row.Exclusive "|" row.Score "|" row.AutoComplete "|" (row.Source == script) "/"
        eq("rows", list, "F|file|C:\f.txt|script:find.ahk:f|1|999||1/U|url|url:||1|998|fd u|1/T|text|" ScriptProvider.IconOf(script) "||1|997||1/")
        rows := ScriptFilter.Rows(script, readRun("", "bad thing", 1))
        eq("error row", rows.Length "|" rows[1].Title "|" rows[1].Subtitle "|" rows[1].Valid "|" rows[1].LargeText "|" rows[1].Exclusive, "1|" I18n.T("ScriptFilter.Error", "Find") "|bad thing|1|bad thing|1")
        rows := ScriptFilter.Rows(script, readRun(""))
        eq("no results row", rows.Length "|" rows[1].Title "|" rows[1].Valid, "1|" I18n.T("ScriptFilter.NoResults") "|0")

        eq("ahk command", ScriptFilter.CommandLine(script, 'a "b"'), '"' A_AhkPath '" /ErrorStdOut "C:\s\find.ahk" "a \"b\""')
        eq("py command", ScriptFilter.CommandLine(ProviderTests._FilterScript("f.py", "fp"), ""), 'py "C:\s\f.py" ""')
        ps := ProviderTests._FilterScript("it's.ps1", "fs")
        eq("ps1: the text only from the variable", ScriptFilter.CommandLine(ps, "x; calc")
            , '"' A_WinDir "\System32\WindowsPowerShell\v1.0\powershell.exe" '" -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command "'
            . "[Console]::OutputEncoding=[Text.Encoding]::UTF8; & 'C:\s\it''s.ps1' $env:ALTRUN_QUERY; exit $LASTEXITCODE" '"')
        eq("problems", ScriptFilter.Problem(script) "|" ScriptFilter.Problem(ProviderTests._FilterScript("b.bat", "fb")) "|" ScriptFilter.Problem(ProviderTests._FilterScript("n.ahk", ""))
            . "|" ScriptFilter.Problem({Mode: "window", Keyword: "", Ext: "bat"}), "|NotForType|NeedsKeyword|")
    }

    ; The window in front before ALTRun was shown, for a filter script: ALTRUN_HWND / ALTRUN_PID / ALTRUN_PROCESS (as {hwnd} / {pid});
    ; none of them when that window is gone
    static ScriptFilterWindow() {
        eq := (n, a, e) => TestRunner.Equal("ScriptFilterWindow." n, a, e)
        g := Gui(), savedPrevious := App.PreviousWindow
        try {
            SplitPath(A_AhkPath, &exe)
            g.Show("NoActivate x0 y0 w120 h40")                             ; (a hidden window counts as gone, as for {hwnd})
            App.PreviousWindow := g.Hwnd
            env := ScriptFilter.Environment(ProviderTests._FilterScript("find.ahk", "fd"), "abc")
            eq("the window", env["ALTRUN_HWND"] "|" env["ALTRUN_PID"] "|" StrLower(env["ALTRUN_PROCESS"]) "|" env["ALTRUN_QUERY"]
                , g.Hwnd "|" ProcessExist() "|" StrLower(exe) "|abc")
            eq("same as {hwnd} {pid}", ActionCatalog.FillWindow("{hwnd} {pid}", g.Hwnd), env["ALTRUN_HWND"] " " env["ALTRUN_PID"])
            hwnd := g.Hwnd, g.Destroy()
            env := ScriptFilter.WindowVariables(hwnd)
            eq("gone: not passed", env["ALTRUN_HWND"] "|" env["ALTRUN_PID"] "|" env["ALTRUN_PROCESS"], "||")
            eq("none", ScriptFilter.WindowVariables(0)["ALTRUN_HWND"], "")
        } finally {
            App.PreviousWindow := savedPrevious
            try g.Destroy()
        }
    }

    ; type script: Enter runs the same script again in the background with arg (ALTRUN_ARG, ALTRUN_ACTION=run, the typed text and the
    ; window), what it starts kept (KeepStarted), not ended by hiding the window; then the last line printed, nothing, or the reason.
    ; Last, a real run of an .ahk script
    static ScriptFilterRunItem() {
        eq := (n, a, e) => TestRunner.Equal("ScriptFilterRunItem." n, a, e)
        saved := [ScriptFilter.StartFn, ScriptFilter.KillFn, ScriptFilter.NotifyFn]
        starts := [], kills := [], notices := []
        ScriptFilter.StartFn := (line, done, options) => (starts.Push({Line: line, Done: done, Options: options}), {Id: starts.Length})
        ScriptFilter.KillFn := (child) => kills.Push(child.Id)
        ScriptFilter.NotifyFn := (text, ms) => notices.Push(text)
        script := ProviderTests._FilterScript("find.ahk", "fd")
        try {
            items := ScriptFilter.Parse('{"items": [{"title": "Go", "arg": "cm_Go", "type": "Script"}, {"title": "Off", "type": "script", "valid": false}]}')
            eq("JSON type", items[1].Type "|" items[1].Arg "|" items[2].Valid, "script|cm_Go|0")
            eq("line type", ScriptFilter.Parse("Go`t`tcm_Go`tscript")[1].Type, "script")
            eq("never guessed", ScriptFilter.KindOf("", "script"), "text")
            rows := ScriptFilter.Rows(script, {Items: items, Error: "", Detail: ""}, "g o")
            eq("row", rows[1].Kind "|" rows[1].RunTitle "|" rows[1].CopyText() "|" IsObject(rows[1].OnRun), "script|" I18n.T("ScriptFilter.RunIn", "Find") "|cm_Go|1")
            eq("filter runs: ALTRUN_ACTION", ScriptFilter.Environment(script, "")["ALTRUN_ACTION"], "filter")

            rows[1].OnRun.Call(rows[1])
            started := starts.Length ? starts[1] : {Line: "", Options: {Env: Map(), TimeoutMs: "", KeepStarted: "", Dir: ""}}
            env := started.Options.Env
            eq("command line: arg first", started.Line, ScriptFilter.CommandLine(script, "cm_Go", "ALTRUN_ARG"))
            eq("variables", env["ALTRUN_ACTION"] "|" env["ALTRUN_ARG"] "|" env["ALTRUN_QUERY"] "|" env["ALTRUN_KEYWORD"] "|" env.Has("ALTRUN_HWND")
                , "run|cm_Go|g o|fd|1")
            eq("options", started.Options.TimeoutMs "|" started.Options.KeepStarted "|" started.Options.Dir, ScriptFilter.RunTimeoutMs "|1|C:\s")
            ScriptFilter.Stop()
            eq("hiding doesn't end it", kills.Length, 0)
            ps := ProviderTests._FilterScript("cmds.ps1", "tc")
            TestRunner.True("ScriptFilterRunItem.PowerShell takes ALTRUN_ARG", InStr(ScriptFilter.CommandLine(ps, "-x", "ALTRUN_ARG"), "$env:ALTRUN_ARG;") > 0
                && !InStr(ScriptFilter.CommandLine(ps, "-x", "ALTRUN_ARG"), "-x"))

            result := (out, err := "", code := 0, timedOut := false, problem := "") => {Stdout: out, Stderr: err, ExitCode: code, TimedOut: timedOut, Error: problem, Ms: 5}
            eq("last line", ScriptFilter.Finished(script, result("one`r`nTwo done`r`n`r`n")), "Two done")
            eq("nothing printed: nothing", ScriptFilter.Finished(script, result("  `n")) "|" notices.Length, "|1")
            eq("exit code: first error line", ScriptFilter.Finished(script, result("out", "`nboom`nmore", 2)), "Find: boom")
            eq("exit code alone", ScriptFilter.Finished(script, result("", "", 3)), "Find: " I18n.T("ScriptFilter.ExitCode", 3))
            eq("timed out", ScriptFilter.Finished(script, result("", "", "", true)), "Find: " I18n.T("ScriptFilter.TimedOut", 120))
            eq("can't start", ScriptFilter.Finished(script, result("", "", "", false, "nope")), "Find: " I18n.T("ScriptFilter.CantStart", "nope"))
            eq("notified", notices.Length, 5)

            ; a real run: the .ahk script gets arg, the action and the text
            root := A_Temp "\ALTRun-script-item-test"
            try DirDelete(root, true)
            DirCreate(root)
            FileAppend("; @altrun.keyword ri`n; @altrun.mode filter`n#NoTrayIcon`n"
                . 'FileAppend(A_Args[1] "|" EnvGet("ALTRUN_ACTION") "|" EnvGet("ALTRUN_ARG") "|" EnvGet("ALTRUN_QUERY") "``n", "*", "UTF-8-RAW")`n', root "\item.ahk", "UTF-8")
            ScriptFilter.StartFn := saved[1], notices.Length := 0
            real := {Path: root "\item.ahk", Name: "item.ahk", Ext: "ahk", Title: "Item", Keyword: "ri", Argument: "", Mode: "filter", Selection: [], FilterBy: "script", Keys: []}
            ScriptFilter.RunItem(real, 'a & "b"', "typed")
            TestUtil.WaitFor(() => notices.Length, 20000)
            eq("real run", notices.Length ? notices[1] : "none", 'a & "b"|run|a & "b"|typed')
            try DirDelete(root, true)
        } finally
            ScriptFilter.StartFn := saved[1], ScriptFilter.KillFn := saved[2], ScriptFilter.NotifyFn := saved[3]
    }

    ; When a filter script runs (fake runs): at once on entering the keyword, then once typing paused; a new run ends the one before;
    ; the last results stay while the next one runs; "Running..." only after WaitRowMs; results kept per text; late results of an
    ; ended run dropped; leaving the keyword / hiding ends it
    static ScriptFilterRules() {
        eq := (n, a, e) => TestRunner.Equal("ScriptFilterRules." n, a, e)
        saved := [ScriptFilter.StartFn, ScriptFilter.KillFn, ScriptFilter.OnResults]
        starts := [], kills := [], refreshed := {Count: 0}
        ScriptFilter.StartFn := (line, done, options) => (starts.Push({Line: line, Done: done, Options: options}), {Id: starts.Length})
        ScriptFilter.KillFn := (child) => kills.Push(child.Id)
        ScriptFilter.OnResults := () => refreshed.Count++
        ScriptFilter.Stop()
        script := ProviderTests._FilterScript("find.ahk", "fd")
        result := (out, code := 0) => {Stdout: out, Stderr: "", ExitCode: code, TimedOut: false, Error: "", Ms: 5}
        titles(rows) {
            list := ""
            for row in rows
                list .= row.Title "|"
            return RTrim(list, "|")
        }
        try {
            rows := ScriptFilter.Results(script, "")
            eq("first: the script's own row", rows[1].Title "|" rows[1].Valid "|" rows[1].Exclusive "|" rows[1].Subtitle, "Find|0|1|" I18n.T("Script.FilterHint"))
            Sleep(40)
            eq("first: starts at once", starts.Length, 1)
            eq("first: text, variables, folder, time limit", starts[1].Options.Env["ALTRUN_QUERY"] "|" starts[1].Options.Env["ALTRUN_KEYWORD"] "|"
                . starts[1].Options.Dir "|" starts[1].Options.TimeoutMs "|" starts[1].Line, "|fd|C:\s|10000|" ScriptFilter.CommandLine(script, ""))
            ScriptFilter.Results(script, "a"), Sleep(40), ScriptFilter.Results(script, "ab"), Sleep(40), ScriptFilter.Results(script, "abc"), Sleep(40)
            eq("typing: waits for a pause", starts.Length, 1)
            Sleep(250)
            eq("typing: one run for the last text", starts.Length "|" starts[2].Options.Env["ALTRUN_QUERY"], "2|abc")
            eq("the run before was ended", kills.Length ? kills[1] : 0, 1)
            eq("nothing yet after WaitRowMs: Running...", titles(ScriptFilter.Results(script, "abc")), I18n.T("ScriptFilter.Running", "Find"))
            TestRunner.True("ScriptFilterRules.the window searched again for the Running row", refreshed.Count >= 1)
            before := refreshed.Count
            starts[2].Done.Call(result("Hit`tsub"))
            eq("results arrived: searched again", refreshed.Count, before + 1)
            eq("results shown", titles(ScriptFilter.Results(script, "abc")), "Hit")
            ScriptFilter.Results(script, "abcd")
            eq("while the next runs: the last results stay", titles(ScriptFilter.Results(script, "abcd")), "Hit")
            Sleep(250)
            eq("next run", starts.Length, 3)
            eq("back to a text with results: no run, the running one ended", titles(ScriptFilter.Results(script, "abc")) "|" starts.Length "|" kills[kills.Length], "Hit|3|3")
            before := refreshed.Count
            starts[3].Done.Call(result("Late"))
            eq("late results of an ended run dropped", refreshed.Count, before)
            ScriptFilter.Results(script, "x")
            ScriptFilter.Leave()
            Sleep(250)
            eq("left the keyword: no run", starts.Length, 3)
            ScriptFilter.Results(script, "abc")
            eq("kept until hidden", starts.Length, 3)
            ScriptFilter.Stop()
            eq("hidden: forgotten", titles(ScriptFilter.Results(script, "abc")), "Find")
            Sleep(40)
            eq("hidden: runs again at once", starts.Length, 4)
            starts[4].Done.Call(result("", 1))
            eq("error", titles(ScriptFilter.Results(script, "abc")), I18n.T("ScriptFilter.Error", "Find"))
        } finally {
            ScriptFilter.Stop()
            ScriptFilter.StartFn := saved[1], ScriptFilter.KillFn := saved[2], ScriptFilter.OnResults := saved[3]
        }
    }

    ; "@altrun.filter altrun" (fake runs): one run with an empty text on entering the keyword, none while typing; ALTRun filters the
    ; items on "match" or the title, best first; nothing matching: "No results"; hidden: forgotten
    static ScriptFilterLocal() {
        eq := (n, a, e) => TestRunner.Equal("ScriptFilterLocal." n, a, e)
        saved := [ScriptFilter.StartFn, ScriptFilter.KillFn, ScriptFilter.OnResults]
        starts := []
        ScriptFilter.StartFn := (line, done, options) => (starts.Push({Done: done, Options: options}), {Id: starts.Length})
        ScriptFilter.KillFn := (child) => 0
        ScriptFilter.OnResults := () => 0
        ScriptFilter.Stop()
        script := ProviderTests._FilterScript("hosts.ps1", "host"), script.FilterBy := "altrun"
        titles(rows) {
            list := ""
            for row in ProviderRegistry.SortByScore(rows)
                list .= row.Title "|"
            return RTrim(list, "|")
        }
        try {
            ScriptFilter.Results(script, "al")
            Sleep(40)
            eq("runs at once, with an empty text", starts.Length "|" starts[1].Options.Env["ALTRUN_QUERY"], "1|")
            ScriptFilter.Results(script, "alt"), Sleep(250)
            eq("no run while typing", starts.Length, 1)
            starts[1].Done.Call({Stdout: '{"items": [{"title": "Coral Bay"}, {"title": "Altair Tower"}, {"title": "Zed", "match": "alder"}, {"title": "Harbor"}]}'
                , Stderr: "", ExitCode: 0, TimedOut: false, Error: "", Ms: 5})
            eq("filtered, best first (a shorter match ranks higher)", titles(ScriptFilter.Results(script, "al")), "Zed|Altair Tower|Coral Bay")
            eq("match instead of the title", titles(ScriptFilter.Results(script, "alder")), "Zed")
            eq("empty: all, in the script's order", titles(ScriptFilter.Results(script, "")), "Coral Bay|Altair Tower|Zed|Harbor")
            eq("nothing matching", titles(ScriptFilter.Results(script, "qqq")), I18n.T("ScriptFilter.NoResults"))
            Sleep(250)
            eq("still one run", starts.Length, 1)
            ScriptFilter.Stop()
            ScriptFilter.Results(script, "al"), Sleep(40)
            eq("hidden: runs again", starts.Length, 2)
            ; a long list (e.g. Total Commander's ~600 commands, TC Commands.ahk): up to MaxListItems items, not MaxItems; time to filter
            many := ""
            Loop 2500
                many .= "item " A_Index "`tsub`tcm_Item" A_Index "`tscript`n"
            starts[2].Done.Call({Stdout: many, Stderr: "", ExitCode: 0, TimedOut: false, Error: "", Ms: 5})
            eq("up to MaxListItems items", ScriptFilter.Results(script, "").Length "|" ScriptFilter.MaxListItems "|" ScriptFilter.Limit(script)
                . "|" ScriptFilter.Limit(ProviderTests._FilterScript("x.ahk", "x")), "2000|2000|2000|" ScriptFilter.MaxItems)
            ScriptFilter.Stop()
            ScriptFilter.Results(script, ""), Sleep(40)
            words := ["Source", "Copy", "Move", "Panel", "Tab", "Sort", "View", "Mark", "Search", "Config"], listing := '{"items": ['
            Loop 650 {
                title := words[Mod(A_Index, 10) + 1] ": command " A_Index, chinese := "源面板 复制 第" A_Index "个"
                listing .= (A_Index > 1 ? "," : "") '{"title": "' chinese '", "subtitle": "Source · cm_Command' A_Index '", "arg": "cm_Command' A_Index
                    . '", "type": "script", "uid": "cm_Command' A_Index '", "match": "' chinese " " title " cm_Command" A_Index '"}'
            }
            started := A_TickCount
            starts[3].Done.Call({Stdout: listing "]}", Stderr: "", ExitCode: 0, TimedOut: false, Error: "", Ms: 5})
            readMs := A_TickCount - started, started := A_TickCount
            all := ScriptFilter.Results(script, "").Length
            allMs := A_TickCount - started, started := A_TickCount
            first := ScriptFilter.Results(script, "cop").Length
            firstMs := A_TickCount - started, started := A_TickCount
            again := ScriptFilter.Results(script, "copy").Length
            againMs := A_TickCount - started, started := A_TickCount
            initials := ScriptFilter.Results(script, "fz").Length
            pinyinMs := A_TickCount - started
            FileAppend("NOTE ScriptFilter: 650 items read in " readMs " ms; all rows " allMs " ms; filter first " firstMs " ms, again " againMs " ms, pinyin " pinyinMs " ms`n", "*")
            eq("650 items: all, filtered, pinyin", all "|" (first >= 65) "|" (again >= 65) "|" (initials >= 650), "650|1|1|1")
        } finally {
            ScriptFilter.Stop()
            ScriptFilter.StartFn := saved[1], ScriptFilter.KillFn := saved[2], ScriptFilter.OnResults := saved[3]
        }
    }

    ; docs\scripts\TC Commands.ahk (the wiki's Total Commander example) with made-up TC files and FakeTotalCmd: the list (em_ from
    ; usercmd.ini first, names from the language file in UTF-8 or the ANSI code page, no "(etc...)" titles, no commands with parameters),
    ; Enter sends a cm_ as its number (WM_USER+51) and an em_ (or an unknown cm_) by name (WM_COPYDATA "EM"); without TC a hint
    static ScriptFilterTotalCmd() {
        eq := (n, a, e) => TestRunner.Equal("ScriptFilterTotalCmd." n, a, e)
        script := A_ScriptDir "\..\docs\scripts\TC Commands.ahk", dir := A_Temp "\ALTRun-TC-test", sentFile := dir "\sent.txt"
        if !FileExist(script)
            return TestRunner.True("ScriptFilterTotalCmd.script found: " script, false)
        try DirDelete(dir, true)
        DirCreate(dir "\Language")
        FileAppend("[________________Source________________]=0`r`ncm_SrcComments=300;Source: Show comments`r`ncm_GoToDriveF=2066;(etc, define your own if)`r`n"
            . "[________________File Operations________________]=0`r`ncm_Copy=3101;Copy files`r`n[________Commands with Parameters_________]=0`r`n"
            . ";These negative numbers are just used for translation`r`nCD <directory>=-2;Switch to the given directory`r`n", dir "\TOTALCMD.INC", "UTF-8-RAW")
        FileAppend("[Configuration]`r`nLanguageIni=WCMD_TST.LNG`r`n", dir "\wincmd.ini", "UTF-16")
        FileAppend("[em_hello]`r`ncmd=notepad.exe`r`nmenu=Say hello`r`n[em_bare]`r`ncmd=calc.exe`r`n[Other]`r`nmenu=x`r`n", dir "\usercmd.ini", "UTF-16")
        FileAppend('All="全部"`r`nFileOperations="文件操作"`r`n300="源面板: 显示文件注释"`r`n3101="..."`r`n', dir "\Language\WCMD_TST.INC", "UTF-8-RAW")
        Run('"' A_AhkPath '" "' A_ScriptDir '\Fixtures\FakeTotalCmd.ahk" "' sentFile '"', , , &fakePid)
        fakeHwnd := WinWait("ALTRun Fake Total Commander ahk_pid " fakePid, , 5)
        runScript(action, process, arg := "") {
            env := Map("COMMANDER_PATH", dir, "COMMANDER_INI", dir "\wincmd.ini", "ALTRUN_ACTION", action, "ALTRUN_PROCESS", process
                , "ALTRUN_HWND", (process = "") ? "" : fakeHwnd, "ALTRUN_PID", (process = "") ? "" : fakePid, "ALTRUN_ARG", arg)
            return CoreTests._RunChild('"' A_AhkPath '" /ErrorStdOut "' script '"' (arg != "" ? " " Win.QuoteArg(arg) : ""), {Env: env, TimeoutMs: 15000})
        }
        show(result) {
            list := ""
            for each in ScriptFilter.Parse(result.Stdout, ScriptFilter.MaxListItems)
                list .= each.Title "|" each.Subtitle "|" each.Arg "|" each.Type "|" each.Uid "|" (each.Icon != "") "/"
            return list result.Stderr
        }
        sent(expected) {
            TestUtil.WaitFor(() => FileExist(sentFile) && InStr(TestUtil.Read(sentFile), expected) > 0, 3000)
            return FileExist(sentFile) ? Trim(StrReplace(TestUtil.Read(sentFile), "`n", "/"), "/") : ""
        }
        try {
            dot := " " Chr(0xB7) " ", icon := 0                              ; the icon: TC's program file (Wine doesn't tell a window's program)
            try icon := (WinGetProcessPath("ahk_id " fakeHwnd) != "")
            eq("list", show(runScript("filter", "TOTALCMD64.EXE")), "Say hello|usercmd.ini" dot "em_hello|em_hello|script|em_hello|" icon "/bare|usercmd.ini" dot "em_bare|em_bare|script|em_bare|" icon "/"
                . "源面板: 显示文件注释|Source" dot "cm_SrcComments|cm_SrcComments|script|cm_SrcComments|" icon "/GoToDriveF|Source" dot "cm_GoToDriveF|cm_GoToDriveF|script|cm_GoToDriveF|" icon "/"
                . "Copy files|文件操作" dot "cm_Copy|cm_Copy|script|cm_Copy|" icon "/")
            items := ScriptFilter.Parse(runScript("filter", "TOTALCMD64.EXE").Stdout, ScriptFilter.MaxListItems)
            eq("matched on both names", items.Length > 2 ? items[3].Match : "", "源面板: 显示文件注释 Source: Show comments cm_SrcComments")
            ansi := Buffer(16, 0), size := StrPut("300=" Chr(0x22) "Fen" Chr(0xEA) "tre" Chr(0x22), ansi, "CP1252") - 1
            langFile := FileOpen(dir "\Language\WCMD_TST.INC", "w"), langFile.RawWrite(ansi, size), langFile.Close()
            items := ScriptFilter.Parse(runScript("filter", "TOTALCMD64.EXE").Stdout, ScriptFilter.MaxListItems)
            eq("language file in the ANSI code page", items.Length > 2 ? items[3].Title : "", StrGet(ansi.Ptr + 5, size - 6, "CP0"))
            result := runScript("run", "TOTALCMD64.EXE", "cm_SrcComments")
            eq("cm_ as its number", result.ExitCode "|" result.Stdout result.Stderr "|" sent("cm 300"), "0||cm 300")
            runScript("run", "TOTALCMD64.EXE", "em_hello")
            eq("em_ by name", sent("em em_hello"), "cm 300/em em_hello")
            runScript("run", "TOTALCMD64.EXE", "CM_Copy")
            eq("prefix in lower case", sent("cm 3101"), "cm 300/em em_hello/cm 3101")
            runScript("run", "TOTALCMD64.EXE", "cm_NotInTheFile")
            eq("unknown cm_ by name", sent("em cm_NotInTheFile"), "cm 300/em em_hello/cm 3101/em cm_NotInTheFile")
            result := runScript("run", "TOTALCMD64.EXE", "notepad.exe")
            eq("not a command", result.ExitCode "|" Trim(result.Stderr, "`r`n"), "1|Not a Total Commander command: notepad.exe")
            if !WinExist("ahk_class TTOTAL_CMD") {                          ; (a real Total Commander open would be used)
                eq("no TC: a hint", show(runScript("filter", "")), "Total Commander is not running|Start it, then type tc again|Total Commander is not running|text||0/")
                result := runScript("run", "", "cm_SrcComments")
                eq("no TC: run fails", result.ExitCode "|" Trim(result.Stderr, "`r`n"), "1|Total Commander isn't running")
            }
        } finally {
            ProcessClose(fakePid)
            try DirDelete(dir, true)
        }
    }

    ; Menu Search (MenuProvider): "m" alone is a hint; "m " lists the menu bar of App.PreviousWindow in menu order (the path and
    ; shortcut in the subtitle, "&" taken out, a checked item marked, a grayed-out item listed but not runnable, a grayed-out submenu
    ; left out, an owner-drawn item listed by its text and one without a text left out); "m word" filters by the name, the path, the
    ; shortcut and pinyin initials; Enter sends the command's WM_COMMAND; a grayed-out or gone command and a closed window aren't run;
    ; hints without a window or menu bar. First a window of this process (Wine keeps a menu to its process), then FakeMenuWindow in
    ; another process (Windows only), as a real program is
    static MenuSearch() {
        eq := (n, a, e) => TestRunner.Equal("MenuSearch." n, a, e)
        ok := (n, c) => TestRunner.True("MenuSearch." n, c)
        options := AppSettings.Feature("Menu"), notices := [], picked := []
        saved := {Keyword: options["Keyword"], Previous: App.PreviousWindow, Notify: MenuProvider.NotifyFn}
        options["Keyword"] := "m", MenuProvider.NotifyFn := (text) => notices.Push(text)
        pick := (name, *) => picked.Push(name)
        fileMenu := Menu(), fileMenu.Add("&Open`tCtrl+O", pick), fileMenu.Add("Save &As...", pick), fileMenu.Add()
        recent := Menu(), recent.Add("Report.txt", pick), fileMenu.Add("&Recent", recent)
        fileMenu.Add("&Print", pick), fileMenu.Disable("&Print")
        view := Menu(), view.Add("&Word Wrap", pick), view.Check("&Word Wrap"), view.Add("Copy && Paste", pick), view.Add("&Zoom In`tCtrl+=", pick)
        gone := Menu(), gone.Add("Hidden", pick)
        bar := MenuBar(), bar.Add("&File", fileMenu), bar.Add("视图(&V)", view), bar.Add("Gone", gone), bar.Disable("Gone")
        g := Gui("+ToolWindow", "ALTRun menu search test"), g.MenuBar := bar
        g.Show("NA x0 y0 w240 h80")
        ownerDrawn(view.Handle, 2), ownerDrawn(view.Handle, -1)             ; Zoom In: drawn by the program, its text kept; an item with no text
        ownerDrawn(menu, pos) {                                             ; as FakeMenuWindow.OwnerDrawn
            info := Buffer(((A_PtrSize = 8) ? 24 : 20) + 7 * A_PtrSize, 0)
            NumPut("UInt", info.Size, info, 0), NumPut("UInt", 0x100, info, 8)
            if (pos >= 0) {
                NumPut("UInt", 0x100, info, 4)
                return DllCall("SetMenuItemInfoW", "Ptr", menu, "UInt", pos, "Int", true, "Ptr", info)
            }
            NumPut("UInt", 0x102, info, 4), NumPut("UInt", 0x7F00, info, 16)
            DllCall("InsertMenuItemW", "Ptr", menu, "UInt", DllCall("GetMenuItemCount", "Ptr", menu, "Int"), "Int", true, "Ptr", info)
        }
        search(text, hwnd) {
            App.PreviousWindow := hwnd, MenuProvider._cache := {Hwnd: 0, Time: 0, Commands: []}
            return MenuProvider.Search(SearchQuery(text))
        }
        ; A fake window's log, its lines joined by "|"; "" while the window is writing it (a sharing violation: 12-19 on main) or before it is there
        readLog(path) {
            try return StrReplace(Trim(FileRead(path, "UTF-8"), "`n"), "`n", "|")
            return ""
        }
        logged() => readLog(A_Temp "\ALTRun-menu-init-test.txt")      ; FakeMenuInitWindow's
        show(items) {
            list := ""
            for item in items
                list .= item.Title "|" item.Subtitle "|" (item.Valid ? 1 : 0) "/"
            return list
        }
        dot := "  " Chr(0xB7) "  ", inside := " " Chr(0x203A) " "
        expected := "Open|File" dot "Ctrl+O|1/Save As...|File|1/Report.txt|File" inside "Recent|1/Print|File" dot "not available now|0/"
            . "Word Wrap|" Chr(0x2713) " 视图|1/Copy & Paste|视图|1/Zoom In|视图" dot "Ctrl+=|1/"
        try {
            hint := search("m", g.Hwnd)
            eq("m alone: the keyword's hint", hint.Length ? hint[1].Title "|" hint[1].AutoComplete "|" hint[1].Valid : "", "Search the menu bar of the program you came from|m |0")
            eq("list in this process", show(search("m ", g.Hwnd)), expected)
            items := search("m ", g.Hwnd)
            eq("uid: the program and the place", items.Length >= 2 ? items[2].Uid : "", "menu:" StrLower(MenuProvider.ProgramName(g.Hwnd)) ">File>Save As...")
            eq("filter: the name", (items := search("m zoom", g.Hwnd)).Length ? items[1].Title : "", "Zoom In")
            eq("filter: the menu above it", (items := search("m recent", g.Hwnd)).Length ? items[1].Title : "", "Report.txt")
            eq("filter: the shortcut", (items := search("m ctrl+o", g.Hwnd)).Length ? items[1].Title : "", "Open")
            ok("filter: pinyin initials of the menu", InStr(show(search("m st", g.Hwnd)), "Word Wrap|"))
            eq("filter: nothing", search("m qqqqzz", g.Hwnd).Length, 0)

            items := search("m save", g.Hwnd)
            eq("run", (items.Length ? items[1].OnRun.Call() : "") "|" TestUtil.WaitFor(() => picked.Length, 2000) "|" (picked.Length ? picked[1] : ""), "1|1|Save &As...")
            printId := DllCall("GetMenuItemID", "Ptr", fileMenu.Handle, "Int", 4, "UInt")   ; Open, Save As, -, Recent, Print
            eq("grayed out: not run", MenuProvider.Run(g.Hwnd, printId) "|" (notices.Length ? notices[notices.Length] : ""), "0|That command isn't available now")
            eq("gone: not run", MenuProvider.Run(g.Hwnd, 65000) "|" (notices.Length ? notices[notices.Length] : ""), "0|That command isn't in the menu anymore")
            Sleep(100)
            eq("only Save As ran", picked.Length, 1)


            eq("no window: a hint", show(search("m ", 0)), "Open ALTRun from a program's window, then type m|Menu Search lists the menu bar of the window you came from|0/")
            noMenu := Gui("+ToolWindow", "ALTRun menu test without a menu"), noMenu.Show("NA x0 y100 w200 h60")
            try eq("no menu bar: a hint", show(search("m ", noMenu.Hwnd)), MenuProvider.ProgramName(noMenu.Hwnd) " has no menu bar to search|Ribbons, browsers and programs that draw their own menus have none; classic programs do|0/")
            finally noMenu.Destroy()
            closed := g.Hwnd
            g.Destroy()
            eq("window closed: not run", MenuProvider.Run(closed, 1) "|" (notices.Length ? notices[notices.Length] : ""), "0|That window has been closed")

            ; another program's menu bar, as in real use (Wine keeps a menu to its process: ERROR_INVALID_MENU_HANDLE)
            if !DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr") {
                pickedFile := A_Temp "\ALTRun-menu-test.txt"
                try FileDelete(pickedFile)
                Run('"' A_AhkPath '" "' A_ScriptDir '\Fixtures\FakeMenuWindow.ahk" "' pickedFile '"', , , &fakePid)
                try {
                    fakeHwnd := WinWait("ALTRun Fake Menu Window ahk_pid " fakePid, , 5)
                    eq("another program: list", show(search("m ", fakeHwnd)), expected)
                    items := search("m report", fakeHwnd)
                    if items.Length
                        items[1].OnRun.Call()
                    TestUtil.WaitFor(() => InStr(readLog(pickedFile), "Report.txt"), 3000)
                    eq("another program: run", readLog(pickedFile), "Report.txt")
                } finally {
                    ProcessClose(fakePid)
                    try FileDelete(pickedFile)
                }

                ; A program that sets its states only when a submenu opens (WM_INITMENUPOPUP, as all MFC programs do): told before the
                ; list is read, with the submenu's position, and again before Enter runs a command (grayed out since, enabled again by
                ; the program). In another process: a menu changed by the script's own handler of the message crashed AutoHotkey at exit
                logFile := A_Temp "\ALTRun-menu-init-test.txt"
                try FileDelete(logFile)
                Run('"' A_AhkPath '" "' A_ScriptDir '\Fixtures\FakeMenuInitWindow.ahk" "' logFile '"', , , &initPid)
                try {
                    initHwnd := WinWait("ALTRun Fake Menu Init Window ahk_pid " initPid, , 5)
                    ; shown but still starting: ALTRun gives a program 200 ms to answer, so wait until it answers at all (WM_NULL)
                    try SendMessage(0, 0, 0, , "ahk_id " initHwnd, , , , 5000)
                    eq("states set when the submenu opens: read after it", show(search("m ", initHwnd)), "Paste|Edit|1/")
                    eq("the submenu's position", logged(), "init 0")
                    items := search("m paste", initHwnd)
                    SendMessage(0x8001, 0, 0, , "ahk_id " initHwnd)            ; Paste grayed out again
                    eq("run: told again first", (items.Length ? items[1].OnRun.Call() : "") "|" TestUtil.WaitFor(() => InStr(logged(), "&Paste"), 3000) "|" logged()
                        , "1|1|init 0|init 0|init 0|&Paste")
                } finally {
                    ProcessClose(initPid)
                    try FileDelete(logFile)
                }
            }
        } finally {
            try g.Destroy()
            options["Keyword"] := saved.Keyword, App.PreviousWindow := saved.Previous, MenuProvider.NotifyFn := saved.Notify
            MenuProvider._cache := {Hwnd: 0, Time: 0, Commands: []}
        }
    }

    ; A real filter script found by the search: "keyword text" runs it (an .ahk; .ps1 and .py on Windows when there, with their
    ; times in the log), "keyword" alone completes "keyword ", a batch file and a script without keyword don't run, not in the
    ; selection panel, a hotkey opens the search window with "keyword " and the selected line
    static ScriptFilterSearch() {
        eq := (n, a, e) => TestRunner.Equal("ScriptFilterSearch." n, a, e)
        root := A_Temp "\ALTRun-script-filter-test"
        try DirDelete(root, true)
        DirCreate(root)
        root := TestRunner.LongPath(root)
        FileAppend("; @altrun.keyword fd`n; @altrun.mode filter`n#NoTrayIcon`n"
            . 'FileAppend("got " A_Args[1] "``t" EnvGet("ALTRUN_KEYWORD") "``t" A_Args[1] " 中文``ttext``n", "*", "UTF-8-RAW")`n', root "\find.ahk", "UTF-8")
        FileAppend("# @altrun.keyword fl`n# @altrun.mode filter`n# @altrun.filter  ALTRun`n"
            . "Write-Output ('Alpha host [' + $env:ALTRUN_QUERY + ']')`nWrite-Output 'Beta host'`n", root "\list.ps1", "UTF-8")
        FileAppend("# @altrun.keyword fs`n# @altrun.mode filter`n"
            . "Write-Output ('{`"items`": [{`"title`": `"ps ' + $env:ALTRUN_QUERY + '`"}]}')`n", root "\ps.ps1", "UTF-8")
        FileAppend("# @altrun.keyword fp`n# @altrun.mode filter`nimport sys`nprint('py ' + sys.argv[1])`n", root "\py.py", "UTF-8")
        FileAppend("rem @altrun.keyword bt`nrem @altrun.mode filter`necho x`n", root "\bad.bat", "UTF-8")
        FileAppend("; @altrun.mode filter`n; @altrun.selection Text`n", root "\nokw.ahk", "UTF-8")
        saved := [ScriptProvider.Folder, ScriptProvider.Scripts, ScriptProvider._checked, ScriptFilter.OnResults]
        savedShow := SearchWindow.GetOwnPropDesc("Show"), savedNotify := App.GetOwnPropDesc("Notify")
        arrived := {Count: 0}, shown := [], notices := []
        ScriptFilter.OnResults := () => arrived.Count++
        try {
            ScriptProvider.Folder := root
            ScriptProvider.Load()
            byName := Map()
            for script in ScriptProvider.Scripts
                byName[script.Name] := script
            eq("mode read", byName["find.ahk"].Mode "|" byName["bad.bat"].Mode "|" byName["find.ahk"].FilterBy "|" byName["list.ps1"].FilterBy, "filter|filter|script|altrun")
            hint := ScriptProvider.Search(SearchQuery("fd"))
            found := ""
            for item in hint
                if (item.Source == byName["find.ahk"])
                    found := item.Valid "|" item.AutoComplete "|" item.Subtitle
            eq("keyword alone: completes", found, "0|fd |" I18n.T("Search.TypeArgAfter", "fd", I18n.T("Script.FilterHint")) " · " I18n.T("Script.Subtitle", "find.ahk"))

            timed(keyword, text, expected) {
                started := A_TickCount, arrived.Count := 0
                ScriptProvider.Search(SearchQuery(keyword " " text))
                TestUtil.WaitFor(() => arrived.Count && !ScriptFilter.Running && !IsObject(ScriptFilter._wanted), 20000)
                rows := ScriptProvider.Search(SearchQuery(keyword " " text))
                eq(keyword ": results", rows.Length ? rows[1].Title "|" rows[1].Exclusive : "none", expected "|1")
                FileAppend("NOTE ScriptFilter: " keyword " " (A_TickCount - started) " ms from typing to results`n", "*")
                if (rows.Length && rows[1].Title != expected) {                 ; an error row: why (time-out, exit code, standard error)
                    detail := (rows[1].LargeText is String) ? rows[1].LargeText : ""
                    FileAppend("NOTE ScriptFilter: " keyword " error row [" rows[1].Subtitle "]" (detail != rows[1].Subtitle ? ", standard error ["
                        . StrReplace(Trim(detail, "`r`n"), "`n", " | ") "]" : "") "`n", "*")
                }
                return rows
            }
            rows := timed("fd", 'a & "b"', 'got a & "b"')
            eq("fd: the rest of the line", rows.Length ? rows[1].Subtitle "|" rows[1].Arg "|" rows[1].Kind : "", 'fd|a & "b" 中文|text')
            onWine := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "ntdll", "Ptr"), "AStr", "wine_get_version", "Ptr")
            if !onWine {
                timed("fs", "x; y", "ps x; y")
                timed("fl", "beta", "Beta host")                            ; @altrun.filter altrun: one run, ALTRun filters
                rows := ScriptProvider.Search(SearchQuery("fl "))
                eq("fl: run once with an empty text", rows.Length ? rows[1].Title : "", "Alpha host []")
                if FileExist(A_WinDir "\py.exe")
                    timed("fp", "q", "py q")
                else
                    FileAppend("NOTE ScriptFilter: no py.exe, the .py script wasn't run`n", "*")
            }
            plain := ScriptProvider.Search(SearchQuery("bt x"))
            exclusive := false
            for item in plain
                exclusive := exclusive || item.Exclusive
            eq("batch file: not run", exclusive "|" ScriptFilter.Running, "0|0")

            SearchWindow.DefineProp("Show", {Call: (this, text := "", *) => shown.Push(text)})
            App.DefineProp("Notify", {Call: (this, text, *) => notices.Push(text)})
            ScriptProvider.RunFromHotkey("find.ahk", () => {Text: "hello there"})
            ScriptProvider.RunFromHotkey("find.ahk", () => {Text: "two`nlines"})
            ScriptProvider.RunFromHotkey("find.ahk", () => "")
            eq("hotkey: search window with the keyword and the selected line", shown.Length "|" shown[1] "|" shown[2] "|" shown[3], "3|fd hello there|fd |fd ")
            ScriptProvider.RunFromHotkey("nokw.ahk", () => {Text: "hello"})
            eq("hotkey: no keyword", notices.Length ? notices[1] : "", I18n.T("Script.Filter.NeedsKeyword", "nokw"))
            panel := ScriptProvider.ActionsFor({Kind: "text", Types: ["Text"], Term: "hello", Quoted: '"hello"', Text: "hello"})
            eq("not in the selection panel", panel.Length, 0)
            ScriptProvider.Hidden()
            eq("hidden: nothing running", ScriptFilter.Running "|" ChildProcess.Pending, "0|0")
        } finally {
            ScriptFilter.Stop()
            SearchWindow.DefineProp("Show", savedShow), App.DefineProp("Notify", savedNotify)
            ScriptProvider.Folder := saved[1], ScriptProvider.Scripts := saved[2], ScriptProvider._checked := saved[3], ScriptFilter.OnResults := saved[4]
            try DirDelete(root, true)
        }
    }

    ; Scripts for a selection ("@altrun.selection") and hotkeys that run a script ("script:<file name>"): the panel rows with the
    ; command-line checks of the script's real command line, several files as one argument each, the hotkey rules, the names in Preferences
    static ScriptSelection() {
        eq := (n, a, e) => TestRunner.Equal("ScriptSelection." n, a, e)
        root := A_Temp "\ALTRun-script-selection-test"
        try DirDelete(root, true)
        DirCreate(root)
        root := TestRunner.LongPath(root)
        FileAppend("; @altrun.title PDF Tool`n; @altrun.selection PDF, Files`n", root "\pdf.ahk", "UTF-8")
        FileAppend("@echo off`nREM @altrun.title Ping IP`nREM @altrun.selection IP`n", root "\ip.bat", "UTF-8")
        FileAppend("; @altrun.title Quiet`n; @altrun.mode silent`n; @altrun.selection Text`n", root "\quiet.ahk", "UTF-8")
        FileAppend("# @altrun.title Lookup`n# @altrun.keyword lk`n# @altrun.argument a word`n", root "\lookup.ps1", "UTF-8")
        FileAppend("# @altrun.title No Keyword`n# @altrun.argument some text`n", root "\noword.py", "UTF-8")
        FileAppend("; @altrun.title Plain`n", root "\plain.ahk", "UTF-8")
        saved := [ScriptProvider.Folder, ScriptProvider.Scripts, ScriptProvider._checked]
        savedRun := ScriptProvider.GetOwnPropDesc("Run"), savedNotify := App.GetOwnPropDesc("Notify"), savedShow := SearchWindow.GetOwnPropDesc("Show")
        savedUsage := Usage.Days.Clone(), scripts := AppSettings.Feature("Scripts"), savedEnabled := scripts["Enabled"]
        ran := [], notices := [], shown := [], captured := 0
        try {
            ScriptProvider.Folder := root
            ScriptProvider.Load()
            byName := Map()
            for script in ScriptProvider.Scripts
                byName[script.Name] := script
            names := ""
            for script in ScriptProvider.Scripts
                names .= script.Name "|"
            eq("by file name", names, "ip.bat|lookup.ps1|noword.py|pdf.ahk|plain.ahk|quiet.ahk|")
            eq("types read", PrefsListPages.JoinNames(byName["pdf.ahk"].Selection) "/" byName["plain.ahk"].Selection.Length, "PDF, Files/0")
            eq("types any case", ScriptProvider.ForTypes(byName["pdf.ahk"], ["File", "pdf"]) "|" ScriptProvider.ForTypes(byName["pdf.ahk"], ["Text"]), "1|0")
            typesFile := A_Temp "\ALTRun-script-types-test.ahk"                ; "@altrun.types": another name, the types of both add up
            try FileDelete(typesFile)
            FileAppend("; @altrun.types PO; PDF`n; @altrun.selection Text`n", typesFile, "UTF-8")
            eq("@altrun.types", PrefsListPages.JoinNames(ScriptProvider.ReadScript(typesFile).Selection), "Text, PO, PDF")
            FileDelete(typesFile), FileAppend("; @altrun.types IP`n", typesFile, "UTF-8")
            eq("@altrun.types alone", PrefsListPages.JoinNames(ScriptProvider.ReadScript(typesFile).Selection), "IP")
            FileDelete(typesFile)
            eq("shell of the real command line", SelectionActions.ShellIn(ScriptProvider.ShellCommand(byName["pdf.ahk"])["Target"]) "|"
                SelectionActions.ShellIn(ScriptProvider.ShellCommand(byName["quiet.ahk"])["Target"]) "|" SelectionActions.ShellIn(ScriptProvider.ShellCommand(byName["ip.bat"])["Target"]) "|"
                SelectionActions.ShellIn(ScriptProvider.ShellCommand(byName["lookup.ps1"])["Target"]), "||cmd|powershell")
            psText := {Kind: "text", Types: ["Text"], Term: "(x) {y}; 'z' & $w", Quoted: "", Text: ""}
            eq("ps1 after -File: PowerShell's characters are only text", SelectionActions.SafeArgument(psText, ScriptProvider.ShellCommand(byName["lookup.ps1"])), true)
            psText.Term := "two`nlines"
            eq("command line check: a line break refused", SelectionActions.SafeArgument(psText, ScriptProvider.ShellCommand(byName["lookup.ps1"])), false)
            psText.Term := 'two`r`nlines "quoted"'                         ; scripts started directly: ALTRun quotes the argument itself (#653)
            eq("scripts: line breaks and quotes for .ps1 / .ahk / .py", ScriptProvider.ArgumentProblem(psText, byName["lookup.ps1"]) "|"
                ScriptProvider.ArgumentProblem(psText, byName["pdf.ahk"]) "|" ScriptProvider.ArgumentProblem(psText, byName["noword.py"]), "||")
            eq("scripts: still refused for a batch file (cmd)", IsObject(ScriptProvider.ArgumentProblem(psText, byName["ip.bat"])), true)
            psText.Term := "-Verbose"                                       ; .ps1 runs with -File: a leading dash would be a parameter name
            problem := ScriptProvider.ArgumentProblem(psText, byName["lookup.ps1"])
            eq("scripts: a leading dash refused for .ps1 only", (IsObject(problem) && problem.HasOwnProp("Dash") && problem.HasOwnProp("Script")) "|"
                ScriptProvider.ArgumentProblem(psText, byName["pdf.ahk"]) "|" ScriptProvider.ArgumentProblem(psText, byName["noword.py"]), "1||")

            scripts["Enabled"] := 1
            titles(info) {
                list := ""
                for row in ScriptProvider.ActionsFor(info)
                    list .= row.Title (row.HasOwnProp("Refused") ? " (refused)" : "") "|"
                return RTrim(list, "|")
            }
            text(term, types) => {Kind: "text", Types: types, Term: term, Quoted: SelectionActions.Quote(term), Text: term}
            eq("panel: a file of the type", titles({Kind: "file", Types: ["File", "PDF"], Term: "C:\a.pdf", Quoted: '"C:\a.pdf"', Path: "C:\a.pdf"}), "PDF Tool")
            eq("panel: safe text for cmd", titles(text("10.0.0.1", ["Text", "IP"])), "Ping IP|Quiet")
            eq("panel: cmd characters refused for a batch file, not for a silent ahk (no cmd)", titles(text("10.0.0.1 & del x", ["Text", "IP"])), "Ping IP (refused)|Quiet")
            refused := ScriptProvider.ActionsFor(text("10.0.0.1 & del x", ["IP"]))[1]
            eq("panel: the refused row says why", refused.Subtitle, I18n.T("Selection.Refused.Shell", "&", "cmd"))
            eq("panel: no type, no script", titles(text("hello", ["Url"])), "")
            eq("panel: text on two lines for the ahk, not the batch file", titles(text("10.0.0.1`r`n10.0.0.2", ["Text", "IP"])), "Ping IP (refused)|Quiet")
            files := ["C:\a b\1.pdf", "C:\2.pdf"]
            argument := ScriptProvider.SelectionArgument({Kind: "files", Files: files, Term: '"C:\a b\1.pdf" "C:\2.pdf"'})
            eq("several files: one argument each", (argument is Array) "|" ScriptProvider.CommandLine(byName["pdf.ahk"], argument)
                , "1|" SubStr(ScriptProvider.CommandLine(byName["pdf.ahk"]), 1) ' "C:\a b\1.pdf" "C:\2.pdf"')
            scripts["Enabled"] := 0
            eq("panel: scripts turned off", titles(text("10.0.0.1", ["Text", "IP"])), "")
            scripts["Enabled"] := 1
            eq("titles for Preferences", PrefsListPages.JoinNames(SelectionActions.CommandTitles(["pdf"], [Map("Title", "Open", "ContentTypes", "PDF")], ScriptProvider.Scripts))
                , "Open, " I18n.T("Selection.ScriptTitle", "PDF Tool"))

            ScriptProvider.DefineProp("Run", {Call: (this, script, argument := "") => ran.Push({Name: script.Name, Argument: argument})})
            App.DefineProp("Notify", {Call: (this, message, *) => notices.Push(message)})
            SearchWindow.DefineProp("Show", {Call: (this, value := "", *) => shown.Push(value)})
            capture(selection) => () => (captured++, selection)
            runHotkey := (name, selection := "") => ScriptProvider.RunFromHotkey(name, capture(selection))
            runHotkey("plain.ahk", {Text: "ignored"})
            eq("plain: runs, the selection isn't copied", ran.Length "|" ran[1].Argument "|" captured, "1||0")
            runHotkey("PDF.AHK", {Files: ["C:\Docs\report.docx"]})
            eq("any case; the type isn't checked", ran.Length "|" ran[2].Name "|" ran[2].Argument "|" captured, "2|pdf.ahk|C:\Docs\report.docx|1")
            runHotkey("pdf.ahk")
            eq("content types, nothing selected: runs without one", ran.Length "|" ran[3].Argument, "3|")
            runHotkey("lookup.ps1")
            eq("argument and keyword, nothing selected: the search window", shown.Length "|" shown[1] "|" ran.Length, "1|lk |3")
            runHotkey("noword.py")
            eq("argument without keyword, nothing selected: says so", notices.Length "|" notices[1] "|" ran.Length, "1|" I18n.T("Selection.None") "|3")
            runHotkey("lookup.ps1", {Text: "red apple"})
            eq("argument: the selected text", ran.Length "|" ran[4].Argument, "4|red apple")
            runHotkey("ip.bat", {Text: "8.8.8.8 & del x"})
            eq("cmd characters: refused", notices.Length "|" notices[2] "|" ran.Length, "2|" I18n.T("Hotkey.SelectionRefused", "Ping IP") "|4")
            runHotkey("pdf.ahk", {Files: files})
            eq("several files", ran.Length "|" (ran[5].Argument is Array) "|" ran[5].Argument.Length, "5|1|2")
            runHotkey("gone.ahk", {Text: "x"})
            eq("missing script: says so", notices.Length "|" notices[3] "|" ran.Length, "3|" I18n.T("Hotkey.ScriptMissing", "gone.ahk") "|5")

            eq("name", HotkeyEditor.ActionName("script:pdf.ahk") "|" HotkeyEditor.ActionName("script:gone.ahk"), "PDF Tool|" I18n.T("HotkeyEditor.ScriptMissing", "script:gone.ahk"))
            eq("list text", HotkeyEditor.ListText(Map("Key", "^!p", "Action", "script:pdf.ahk")), I18n.T("Prefs.Hotkey.Run", "PDF Tool"))
            eq("missing", HotkeyEditor.IsMissing(Map("Action", "script:gone.ahk")) "|" HotkeyEditor.IsMissing(Map("Action", "script:pdf.ahk")), "1|0")
            detail := HotkeyEditor.ActionDetail("script:pdf.ahk")
            eq("detail: takes the selection", detail.Text "|" detail.Missing, I18n.T("CommandPicker.Kind.Script") " · pdf.ahk · " I18n.T("HotkeyEditor.Detail.ScriptArgument") "|0")
            eq("detail: plain", HotkeyEditor.ActionDetail("script:plain.ahk").Text, I18n.T("CommandPicker.Kind.Script") " · plain.ahk · " I18n.T("HotkeyEditor.Detail.Plain"))
            detail := HotkeyEditor.ActionDetail("script:gone.ahk")
            eq("detail: missing", detail.Text "|" detail.Missing, I18n.T("HotkeyEditor.Detail.ScriptMissing") "|1")
            eq("summary", InStr(HotkeyEditor.Summary(Map("Key", "^!p", "Action", "script:pdf.ahk", "WinTitle", "")), '"PDF Tool"') > 0, true)

            choices := CommandPicker.Choices([], ScriptProvider.Scripts)
            kinds := Map()
            for choice in choices
                kinds[choice.Kind] := (kinds.Has(choice.Kind) ? kinds[choice.Kind] : 0) + 1
            eq("picker: the scripts as their own kind, before the system commands", kinds[I18n.T("CommandPicker.Kind.Script")] "|" choices[3].Id "|" choices[3].Kind "|" choices[9].Kind
                , "6|script:ip.bat|" I18n.T("CommandPicker.Kind.Script") "|" I18n.T("CommandPicker.Kind.System"))
            found := CommandPicker.Filter(choices, "noword")
            eq("picker: found by file name", found.Length ? found[1].Id : "", "script:noword.py")
            found := CommandPicker.Filter(choices, "lk")
            eq("picker: found by keyword", found.Length ? found[1].Id : "", "script:lookup.ps1")
        } finally {
            ScriptProvider.DefineProp("Run", savedRun), App.DefineProp("Notify", savedNotify), SearchWindow.DefineProp("Show", savedShow)
            Usage.Days := savedUsage, scripts["Enabled"] := savedEnabled
            ScriptProvider.Folder := saved[1], ScriptProvider.Scripts := saved[2], ScriptProvider._checked := saved[3]
            try DirDelete(root, true)
        }
    }

    ; @altrun.argument_optional: like {query|default} in a custom command, "keyword" + Enter completes "keyword ", Enter then runs the
    ; script without an argument; with text it is passed as usual; a hotkey with nothing selected runs it; other scripts as before
    static ScriptOptionalArgument() {
        eq := (n, a, e) => TestRunner.Equal("ScriptOptional." n, a, e)
        root := A_Temp "\ALTRun-script-optional-test"
        try DirDelete(root, true)
        DirCreate(root)
        root := TestRunner.LongPath(root)
        FileAppend("; @altrun.title QR`n; @altrun.keyword qr`n; @altrun.argument text or URL`n; @altrun.argument_optional true`n", root "\qr.ahk", "UTF-8")
        FileAppend("; @altrun.title Need`n; @altrun.keyword nd`n; @altrun.argument a word`n; @altrun.argument_optional no`n", root "\need.ahk", "UTF-8")
        FileAppend("; @altrun.title Free`n; @altrun.argument some text`n; @altrun.argument_optional yes`n", root "\free.ahk", "UTF-8")
        FileAppend("; @altrun.title Bare`n; @altrun.keyword br`n; @altrun.argument_optional true`n", root "\bare.ahk", "UTF-8")
        saved := [ScriptProvider.Folder, ScriptProvider.Scripts, ScriptProvider._checked]
        savedRun := ScriptProvider.GetOwnPropDesc("Run"), savedShow := SearchWindow.GetOwnPropDesc("Show"), savedUsage := Usage.Days.Clone()
        ran := [], shown := []
        try {
            ScriptProvider.Folder := root
            ScriptProvider.Load()
            byName := Map()
            for script in ScriptProvider.Scripts
                byName[script.Name] := script
            eq("read", byName["qr.ahk"].ArgumentOptional "|" byName["need.ahk"].ArgumentOptional "|" byName["free.ahk"].ArgumentOptional "|" byName["bare.ahk"].ArgumentOptional, "1|0|1|0")
            find(text, name) {
                for item in ScriptProvider.Search(SearchQuery(text))
                    if (item.Source.Name = name)
                        return item
                return ""
            }
            item := find("qr", "qr.ahk")
            eq("keyword alone: Enter completes", item.Valid "|" item.AutoComplete, "0|qr ")
            item := find("qr ", "qr.ahk")
            eq("keyword and space: Enter runs", item.Valid "|" item.Exclusive "|" item.Title, "1|1|QR")
            eq("keyword and space: the hint", item.Subtitle, I18n.T("Script.ArgumentOptional", "text or URL") " · " I18n.T("Script.Subtitle", "qr.ahk"))
            ScriptProvider.DefineProp("Run", {Call: (this, script, argument := "") => ran.Push(script.Name "=" argument)})
            item.OnRun.Call(item)
            item := find("qr hello", "qr.ahk")
            item.OnRun.Call(item)
            eq("run without / with text", ran[1] "|" ran[2] "|" item.Title, "qr.ahk=|qr.ahk=hello|QR: hello")
            item := find("nd ", "need.ahk")
            eq("not optional: keyword and space still waits", item.Valid "|" item.AutoComplete, "0|nd ")
            item := find("free", "free.ahk")
            eq("no keyword: runs", item.Valid, 1)
            SearchWindow.DefineProp("Show", {Call: (this, value := "", *) => shown.Push(value)})
            ScriptProvider.RunFromHotkey("qr.ahk", () => "")
            ScriptProvider.RunFromHotkey("need.ahk", () => "")
            eq("hotkey, nothing selected", ran.Length "|" ran[-1] "|" shown.Length "|" shown[1], "3|qr.ahk=|1|nd ")
        } finally {
            ScriptProvider.DefineProp("Run", savedRun), SearchWindow.DefineProp("Show", savedShow), Usage.Days := savedUsage
            ScriptProvider.Folder := saved[1], ScriptProvider.Scripts := saved[2], ScriptProvider._checked := saved[3]
            try DirDelete(root, true)
        }
    }

    ; Snippets: the text is searched too
    static SnippetTextSearch() {
        eq := (n, a, e) => TestRunner.Equal("SnippetText." n, a, e)
        ok := (n, c) => TestRunner.True("SnippetText." n, c)
        options := AppSettings.Feature("Snippets")
        savedSnippets := AppSettings.Snippets, savedSearch := options["SearchText"], savedExpand := [options["AutoExpand"], options["ExpandPrefix"]]
        options["AutoExpand"] := 0                                          ; the subtitles below without the abbreviations (SnippetTriggers)
        long := "Dear Sir, " StrRepeat("please see the attached drawings. ", 4) "We offer a goodwill discount on the revised quotation."
        AppSettings.Data["Snippets"] := [Map("Name", "Quote reply", "Keyword", "qr", "Text", long)
                               , Map("Name", "Signature", "Keyword", "sig", "Text", "Best regards")
                               , Map("Name", "Discount note", "Keyword", "dn", "Text", "No text match here")]
        titles(text) {
            list := ""
            for item in SnippetProvider.Search(SearchQuery(text))
                list .= item.Title "=" Round(item.Score) "|"
            return list
        }
        options["SearchText"] := 1
        list := titles("goodwill")
        eq("text match", list, "Quote reply=" SnippetProvider.TextScore "|")
        ok("case-insensitive", InStr(titles("GOODWILL"), "Quote reply="))
        ok("every word", InStr(titles("revised goodwill"), "Quote reply="))
        ok("missing word", !InStr(titles("revised tender"), "Quote reply="))
        ok("too short", !InStr(titles("se"), "Quote reply="))
        scores := Map()
        for item in SnippetProvider.Search(SearchQuery("discount"))
            scores[item.Title] := item.Score
        ok("name match ranks higher", scores.Has("Discount note") && scores.Has("Quote reply") && scores["Discount note"] > scores["Quote reply"])
        eq("text-only score", scores.Has("Quote reply") ? scores["Quote reply"] : "", SnippetProvider.TextScore)
        ok("no fuzzy on text", !InStr(titles("dsgd"), "Quote reply="))
        item := SnippetProvider.Search(SearchQuery("goodwill"))[1]
        ok("preview shows match", InStr(item.Subtitle, "...") && InStr(item.Subtitle, "goodwill"))
        item := SnippetProvider.Search(SearchQuery("Best reg"))[1]
        eq("preview from start", item.Subtitle, I18n.T("Snippet.Subtitle", "Best regards"))
        ok("large text worked out only when shown", IsObject(item.LargeText) && item.DisplayText() = "Best regards")
        AppSettings.Data["Snippets"].Push(Map("Name", "Today", "Keyword", "td", "Text", "On {date:yyyy}"))
        eq("large text expands placeholders", SnippetProvider.Search(SearchQuery("snip td"))[1].DisplayText(), "On " A_YYYY)
        ok("snip keyword boosts", InStr(titles("snip goodwill"), "Quote reply=" (SnippetProvider.TextScore + 30) "|"))
        options["SearchText"] := 0
        eq("switched off", titles("goodwill"), "")
        options["SearchText"] := savedSearch, options["AutoExpand"] := savedExpand[1], options["ExpandPrefix"] := savedExpand[2]
        AppSettings.Data["Snippets"] := savedSnippets
        eq("match position", SnippetProvider.TextMatch("abc def", ["DEF", "abc"]), 5)
        eq("no match", SnippetProvider.TextMatch("abc def", ["abc", "xyz"]), 0)
    }

    ; "Also list matching snippets" (#889): the clipboard history lists the snippets after its items (pinned ones still first) and above
    ; "Clear"; they stay snippet rows (Provider) for Enter / F3 / Ctrl+Del, also through the registry; off by default
    static ClipboardSnippets() {
        eq := (n, a, e) => TestRunner.Equal("ClipboardSnippets." n, a, e)
        clip := AppSettings.Feature("Clipboard"), snip := AppSettings.Feature("Snippets")
        saved := [ClipboardProvider.Entries, AppSettings.Snippets, clip["ShowSnippets"], clip["Persist"], snip["Enabled"], snip["AutoExpand"]]
        rows(text) {
            list := ""
            for item in ProviderRegistry.SortByScore(ClipboardProvider.Search(SearchQuery(text)))
                list .= (item.Provider = SnippetProvider.Id ? "S:" : item.Valid ? "C:" : "-:") item.Title "|"
            return list
        }
        try {
            clip["Persist"] := 0, snip["AutoExpand"] := 0
            ClipboardProvider.Entries := []
            ClipboardProvider.Add("older invoice", "")
            ClipboardProvider.Add("newer note", "")
            AppSettings.Data["Snippets"] := [Map("Name", "Signature", "Keyword", "sig", "Text", "Best regards")
                                   , Map("Name", "Invoice footer", "Keyword", "inv", "Text", "Payment within 30 days")]
            eq("off by default", AppSettings.Defaults()["Features"]["Clipboard"]["ShowSnippets"], 0)
            clip["ShowSnippets"] := 0
            eq("off", rows("clip"), "C:newer note|C:older invoice|C:" I18n.T("Clipboard.Clear") "|")
            clip["ShowSnippets"] := 1
            eq("on: after the items, above Clear", rows("clip"), "C:newer note|C:older invoice|S:Signature|S:Invoice footer|C:" I18n.T("Clipboard.Clear") "|")
            ClipboardProvider.SetPinned(ClipboardProvider.Entries[2], true)
            eq("pinned still first", rows("clip"), "C:older invoice|C:newer note|S:Signature|S:Invoice footer|C:" I18n.T("Clipboard.Clear") "|")
            eq("filtered", rows("clip inv"), "C:older invoice|S:Invoice footer|")
            eq("only snippets match", rows("clip sig"), "S:Signature|")
            item := ClipboardProvider.Search(SearchQuery("clip sig"))[1]
            eq("a snippet row", item.Exclusive "|" item.Arg "|" (item.Source == AppSettings.Snippets[1]), "1|Best regards|1")
            found := "", savedProviders := ProviderRegistry.Providers
            ProviderRegistry.Providers := [ClipboardProvider, SnippetProvider]
            try {
                for each in ProviderRegistry.Search("clip sig")
                    found .= each.Title "=" each.Provider "|"
            } finally {
                ProviderRegistry.Providers := savedProviders
            }
            eq("through the registry: still a snippet", found, "Signature=" SnippetProvider.Id "|")
            snip["Enabled"] := 0
            eq("snippets off", rows("clip sig"), "")
            snip["Enabled"] := 1
            ClipboardProvider.Entries := []
            eq("empty history", rows("clip"), "-:" I18n.T("Clipboard.Empty") "|S:Signature|S:Invoice footer|")
            Loop ProviderRegistry.MaxResults + 10
                ClipboardProvider.Add("entry " A_Index, "")
            list := ClipboardProvider.Search(SearchQuery("clip"))
            snippets := 0
            for each in list
                snippets += each.Provider = SnippetProvider.Id
            eq("room kept for the snippets", list.Length "|" snippets, ProviderRegistry.MaxResults "|2")
        } finally {
            ClipboardProvider.Entries := saved[1], AppSettings.Data["Snippets"] := saved[2]
            clip["ShowSnippets"] := saved[3], clip["Persist"] := saved[4], snip["Enabled"] := saved[5], snip["AutoExpand"] := saved[6]
        }
    }

    ; A snippet's subtitle starts with what expands it while typing (AHK forum: "a view of all the hotstrings"): ";sig, ;signature · ..."
    static SnippetTriggers() {
        eq := (n, a, e) => TestRunner.Equal("SnippetTriggers." n, a, e)
        options := AppSettings.Feature("Snippets")
        saved := [options["Enabled"], options["AutoExpand"], options["ExpandPrefix"]]
        paste := I18n.T("Snippet.Subtitle", "Best regards")
        try {
            options["Enabled"] := 1, options["AutoExpand"] := 1, options["ExpandPrefix"] := ";"
            eq("one keyword", SnippetProvider.Subtitle(Map("Keyword", "sig", "Text", "x"), "Best regards", options), ";sig · " paste)
            eq("two keywords", SnippetProvider.Subtitle(Map("Keyword", "sig, signature", "Text", "x"), "Best regards", options), ";sig, `;signature · " paste)
            eq("its own expansion off", SnippetProvider.Subtitle(Map("Keyword", "sig", "Text", "x", "AutoExpand", 0), "Best regards", options), paste)
            eq("no keyword", SnippetProvider.Subtitle(Map("Keyword", "", "Text", "x"), "Best regards", options), paste)
            options["ExpandPrefix"] := "//"
            eq("other prefix", SnippetProvider.Subtitle(Map("Keyword", "sig", "Text", "x"), "Best regards", options), "//sig · " paste)
            options["AutoExpand"] := 0
            eq("auto expansion off", SnippetProvider.Subtitle(Map("Keyword", "sig", "Text", "x"), "Best regards", options), paste)
        } finally {
            options["Enabled"] := saved[1], options["AutoExpand"] := saved[2], options["ExpandPrefix"] := saved[3]
        }
    }

    ; Browser bookmarks
    static Bookmarks() {
        eq := (n, a, e) => TestRunner.Equal("Bookmarks." n, a, e)
        ok := (n, c) => TestRunner.True("Bookmarks." n, c)
        sample := '{"roots": {"bookmark_bar": {"type": "folder", "children": ['
            . '{"type": "url", "name": "GitHub", "url": "https://github.com/"},'
            . '{"type": "folder", "name": "Work", "children": [{"type": "url", "name": "Tender Portal", "url": "https://www.tenders.example.com/login"}]},'
            . '{"type": "url", "name": "Bookmarklet", "url": "javascript:alert(1)"}]},'
            . '"other": {"type": "folder", "children": [{"type": "url", "name": "", "url": "http://intranet.local/"}]}}}'
        items := BookmarkProvider.ParseFile(sample)
        eq("count (http only)", items.Length, 3)
        eq("nested", items[2].Title, "Tender Portal")
        eq("empty name uses url", items[3].Title, "http://intranet.local/")
        savedItems := BookmarkProvider.Items, savedChecked := BookmarkProvider._checked
        BookmarkProvider.Items := items, BookmarkProvider._checked := A_TickCount   ; don't read this PC's bookmark files
        results := BookmarkProvider.Search(SearchQuery("tender"))
        eq("default results", results.Length ? results[1].Arg : "", "https://www.tenders.example.com/login")
        ok("default results rank below commands", results.Length && results[1].Score < 100 && !results[1].Exclusive)
        results := BookmarkProvider.Search(SearchQuery("bm tenders"))
        ok("keyword + host", results.Length = 1 && results[1].Exclusive)
        eq("too short", BookmarkProvider.Search(SearchQuery("g")).Length, 0)
        hint := BookmarkProvider.Search(SearchQuery("bm"))                  ; the keyword alone: its hint, Enter completes "bm "
        eq("keyword alone: hint", hint.Length "|" hint[1].Valid "|" hint[1].AutoComplete "|" hint[1].Score "|" hint[1].Exclusive, "1|0|bm |" ResultItem.KeywordHintScore "|0")
        ; when a bookmark file can't be read (the browser is writing it) its time isn't noted, so it is read again at the next search
        root := A_Temp "\ALTRun-test-bookmarks"
        try DirDelete(root, true)
        DirCreate(root "\Google\Chrome\User Data\Default")
        bookmarkPath := root "\Google\Chrome\User Data\Default\Bookmarks"
        FileAppend('{"roots": {"bookmark_bar": {"type": "folder", "children": [', bookmarkPath, "UTF-8")
        savedLocal := EnvGet("LOCALAPPDATA"), savedStamp := BookmarkProvider._stamp
        EnvSet("LOCALAPPDATA", root)
        BookmarkProvider.Load()
        eq("broken file not stamped", BookmarkProvider._stamp, "")
        eq("broken file no items", BookmarkProvider.Items.Length, 0)
        FileDelete(bookmarkPath)
        FileAppend(sample, bookmarkPath, "UTF-8")
        BookmarkProvider.Load()
        ok("good file stamped", InStr(BookmarkProvider._stamp, "\Default\Bookmarks"))   ; A_Temp may be an 8.3 short path, so whole paths aren't compared
        eq("good file items", BookmarkProvider.Items.Length, 3)
        EnvSet("LOCALAPPDATA", savedLocal)
        try DirDelete(root, true)
        BookmarkProvider.Items := savedItems, BookmarkProvider._checked := savedChecked, BookmarkProvider._stamp := savedStamp
    }

    ; T22: the media and volume commands moved to the script library (docs\scripts\Media Keys.ahk). Not listed any more; a hotkey
    ; with one of their Ids (or an old name) runs the script's item when the script is there, and otherwise says where it went
    static SystemMovedToScript() {
        eq := (n, a, e) => TestRunner.Equal("SystemMovedToScript." n, a, e)
        ids := "|"
        for command in SystemProvider.Commands()
            ids .= command["Id"] "|"
        for id in SystemProvider.MovedToScript
            eq("not listed: " id, InStr(ids, "|" id "|"), 0)
        eq("moved Id, old name, other", SystemProvider.MovedId("VolumeUp") "|" SystemProvider.MovedId("IncreaseVolume") "|" SystemProvider.MovedId("Lock"), "VolumeUp|VolumeUp|")
        ; the library script lists exactly the items the moved Ids run (a real run of it, as ALTRun does on its keyword)
        library := A_ScriptDir "\..\docs\scripts\" SystemProvider.MediaScript
        out := A_Temp "\ALTRunMediaKeys.json"
        try FileDelete(out)
        RunWait(A_ComSpec ' /c ""' A_AhkPath '" /ErrorStdOut "' library '" > "' out '""', , "Hide")
        args := ""
        for item in ScriptFilter.Parse(FileExist(out) ? FileRead(out, "UTF-8") : "")
            args .= item.Arg "|"
        try FileDelete(out)
        expected := ""
        for , arg in SystemProvider.MovedToScript
            expected .= arg "|"
        eq("the script's items", ProviderTests._SortedBars(args), ProviderTests._SortedBars(expected))
        root := A_Temp "\ALTRunMovedToScript"
        try DirDelete(root, true)
        DirCreate(root)
        saved := [ScriptProvider.Folder, ScriptProvider.Scripts, ScriptProvider.NotifyFn, ScriptFilter.StartFn]
        notices := [], starts := []
        ScriptProvider.NotifyFn := (text, ms) => notices.Push(text)
        ScriptFilter.StartFn := (line, done, options) => (starts.Push({Line: line, Options: options}), {Id: starts.Length})
        try {
            ScriptProvider.Folder := root, ScriptProvider.Load()
            SystemProvider.RunCommand("MediaNext")
            eq("without the script: says where it went", notices.Length "|" starts.Length "|" (notices.Length ? notices[1] : ""), "1|0|" I18n.T("Sys.MovedToScript", "MediaNext", "Media Keys"))
            eq("hotkey list without the script", HotkeyEditor.ActionName("Mute") "|" HotkeyEditor.ActionDetail("Mute").Missing, I18n.T("HotkeyEditor.Moved", "Mute", "Media Keys") "|1")
            FileCopy(library, root "\" SystemProvider.MediaScript)
            ScriptProvider._checked := 0
            SystemProvider.RunCommand("IncreaseVolume")                    ; an old name too
            eq("with the script: runs its item", starts.Length "|" (starts.Length ? InStr(starts[1].Line, SystemProvider.MediaScript '" "up"') > 0 : "")
                . "|" (starts.Length ? starts[1].Options.Env["ALTRUN_ACTION"] : ""), "1|1|run")
            eq("hotkey list with the script", HotkeyEditor.ActionDetail("MediaStop").Missing "|" HotkeyEditor.ActionDetail("MediaStop").Text, "0|" I18n.T("HotkeyEditor.Detail.Moved", "Media Keys"))
        } finally {
            ScriptProvider.Folder := saved[1], ScriptProvider.Scripts := saved[2], ScriptProvider.NotifyFn := saved[3], ScriptFilter.StartFn := saved[4]
            ScriptProvider._checked := 0
            try DirDelete(root, true)
        }
    }

    static _SortedBars(text) => Sort(Trim(text, "|"), "D|")

    ; Other browsers (#492): Features.Bookmarks.BrowserFolders adds the profiles of portable browsers to bookmarks and history,
    ; a User Data folder (profiles inside) or one profile folder, relative to the program folder or with variables; each file once
    static BrowserFolders() {
        eq := (n, a, e) => TestRunner.Equal("BrowserFolders." n, a, e)
        ok := (n, c) => TestRunner.True("BrowserFolders." n, c)
        root := A_Temp "\ALTRun-test-browser-folders"
        try DirDelete(root, true)
        portable := root "\Portable\Data\profile"                         ; a User Data folder: Default and Profile 1 inside
        DirCreate(portable "\Default"), DirCreate(portable "\Profile 1"), DirCreate(portable "\Crashpad")
        FileAppend("{}", portable "\Default\Bookmarks"), FileAppend("{}", portable "\Default\Preferences")
        FileAppend("{}", portable "\Profile 1\Preferences"), FileAppend("", portable "\Profile 1\History")
        single := root "\Single"                                            ; one profile folder
        DirCreate(single), FileAppend("{}", single "\Bookmarks"), FileAppend("{}", single "\Preferences"), FileAppend("", single "\History")
        DirCreate(root "\Local")                                            ; %LOCALAPPDATA% without any browser
        options := AppSettings.Feature("Bookmarks"), saved := options["BrowserFolders"], savedLocal := EnvGet("LOCALAPPDATA")
        try {
            EnvSet("LOCALAPPDATA", root "\Local"), EnvSet("ALTRUN_TEST_BROWSERS", root)
            options["BrowserFolders"] := []
            eq("none", BookmarkProvider.Files().Length, 0)
            options["BrowserFolders"] := ["%ALTRUN_TEST_BROWSERS%\Portable\Data\profile", single, "", root "\Missing", single "\"]
            short := (path) => RegExReplace(path, "i)^.*\\ALTRun-test-browser-folders")   ; A_Temp may be an 8.3 short path, expanded or not
            names := ""
            for each in BookmarkProvider.Files()
                names .= each[1] ":" short(each[2]) "|"
            eq("bookmarks: user data + profile folder, once each", names, "Other:\Portable\Data\profile\Default\Bookmarks|Other:\Single\Bookmarks|")
            names := ""
            for historyFile in BrowserHistoryProvider.Files()
                names .= short(historyFile) "|"
            eq("history: the same folders", names, "\Portable\Data\profile\Profile 1\History|\Single\History|")
            eq("profiles in user data", BookmarkProvider.ProfileCount(portable), 2)
            eq("profile folder", BookmarkProvider.ProfileCount(single), 1)
            eq("missing folder", BookmarkProvider.ProfileCount(root "\Missing"), 0)
            summary := PrefsPages.BrowserFolderSummary([portable, root "\Missing"])
            ok("summary: profiles found / not found", InStr(summary, I18n.T("Prefs.BrowserFolders.Profiles", 2)) > 0 && InStr(summary, I18n.T("Prefs.BrowserFolders.NotFound")) > 0)
            eq("empty lines skipped", BookmarkProvider.ExtraFolders().Length, 4)
            options["BrowserFolders"] := ["..\x"]                           ; a portable browser next to ALTRun: relative to the program folder
            eq("relative path", BookmarkProvider.ExtraFolders()[1], Path.Full(A_ScriptDir "\..\x"))
            ; the standard Chrome folder listed again isn't read twice
            DirCreate(root "\Local\Google\Chrome\User Data\Default"), FileAppend("{}", root "\Local\Google\Chrome\User Data\Default\Bookmarks")
            options["BrowserFolders"] := ["%LOCALAPPDATA%\Google\Chrome\User Data"]
            files := BookmarkProvider.Files()
            eq("standard folder once", files.Length "|" files[1][1], "1|Chrome")
        } finally {
            options["BrowserFolders"] := saved
            EnvSet("LOCALAPPDATA", savedLocal), EnvSet("ALTRUN_TEST_BROWSERS")
            try DirDelete(root, true)
        }
    }

    ; Browser history: "h word" (keyword only), most recent first, every word in the title or URL; the History files read through winsqlite3.dll
    static BrowserHistory() {
        eq := (n, a, e) => TestRunner.Equal("BrowserHistory." n, a, e)
        ok := (n, c) => TestRunner.True("BrowserHistory." n, c)
        savedItems := BrowserHistoryProvider.Items, savedLoaded := BrowserHistoryProvider._loaded, savedActive := BrowserHistoryProvider._active
        page := (title, url, time) => {Title: title, Url: url, Time: time, Text: StrLower(title " " url), Cjk: RegExMatch(title, "[\x{2E80}-\x{9FFF}]") > 0, Initials: ""}
        BrowserHistoryProvider.Items := [page("Tender Portal - Login", "https://tenders.example.com/login", 3)       ; most recent first
            , page("中文 标题 测试", "https://example.cn/zh", 2), page("GitHub", "https://github.com/", 1)]
        BrowserHistoryProvider._loaded := A_TickCount, BrowserHistoryProvider._active := true   ; don't read this PC's history files
        eq("not without the keyword", BrowserHistoryProvider.Search(SearchQuery("tender")).Length, 0)
        hint := BrowserHistoryProvider.Search(SearchQuery("h"))           ; the keyword alone: its hint, Enter completes "h "
        eq("keyword alone: hint", hint.Length "|" hint[1].Valid "|" hint[1].AutoComplete "|" hint[1].Exclusive, "1|0|h |0")
        eq("every word, title or URL", BrowserHistoryProvider.Matches("tender LOGIN", 10).Length, 1)
        eq("a word missing", BrowserHistoryProvider.Matches("tender github", 10).Length, 0)
        eq("Chinese title", BrowserHistoryProvider.Matches("标题", 10).Length, 1)
        eq("pinyin initials", BrowserHistoryProvider.Matches("zwbt", 10).Length "|" BrowserHistoryProvider.Matches("zwbt", 10)[1].Url, "1|https://example.cn/zh")
        eq("empty: most recent first", BrowserHistoryProvider.Matches("", 2).Length "|" BrowserHistoryProvider.Matches("", 2)[1].Title, "2|Tender Portal - Login")
        eq("most recent first", BrowserHistoryProvider.Matches("https", 10)[3].Title, "GitHub")
        if Sqlite.Available() {
            results := BrowserHistoryProvider.Search(SearchQuery("h com"))
            eq("keyword: urls in order", results.Length "|" results[1].Arg "|" results[2].Arg, "2|https://tenders.example.com/login|https://github.com/")
            ok("keyword: exclusive url results", results[1].Exclusive && results[1].Kind = "url" && results[1].Uid = "history:https://tenders.example.com/login" && results[1].Score = results[2].Score)
            none := BrowserHistoryProvider.Search(SearchQuery("h nothing-like-this"))
            eq("no match: says so", none.Length "|" none[1].Valid "|" none[1].Exclusive "|" none[1].Title, "1|0|1|" I18n.T("BrowserHistory.NoMatch"))
        } else {
            none := BrowserHistoryProvider.Search(SearchQuery("h com"))
            eq("no winsqlite3.dll: says so", none.Length "|" none[1].Valid "|" none[1].Title, "1|0|" I18n.T("BrowserHistory.Unavailable"))
        }
        BrowserHistoryProvider.Search(SearchQuery("tender"))                ; leaving history search: the next one reads again when old
        eq("leaving history search", BrowserHistoryProvider._active, false)
        SetTimer(BrowserHistoryProvider._releaseTimer, 0)                   ; let go ReloadMs later; called here right away
        kept := BrowserHistoryProvider.Items
        BrowserHistoryProvider._releaseTimer.Call()
        eq("pages let go after leaving", BrowserHistoryProvider.Items.Length "|" BrowserHistoryProvider._loaded, "0|0")
        BrowserHistoryProvider.Items := kept, BrowserHistoryProvider._loaded := A_TickCount, BrowserHistoryProvider._active := true
        BrowserHistoryProvider._releaseTimer.Call()
        eq("kept while searching history again", BrowserHistoryProvider.Items.Length > 0, true)
        BrowserHistoryProvider._active := true                               ; the search window hidden in history search ("keep the last search": no other search follows)
        savedProviders := ProviderRegistry.Providers
        ProviderRegistry.Providers := [ApplicationProvider, BrowserHistoryProvider]   ; one without Hidden() is skipped
        ProviderRegistry.WindowHidden()
        ProviderRegistry.Providers := savedProviders
        eq("hidden: leaves history search", BrowserHistoryProvider._active, false)
        SetTimer(BrowserHistoryProvider._releaseTimer, 0)
        kept := BrowserHistoryProvider.Items
        BrowserHistoryProvider._releaseTimer.Call()
        eq("hidden: pages let go", BrowserHistoryProvider.Items.Length "|" BrowserHistoryProvider._loaded, "0|0")
        BrowserHistoryProvider.Items := kept
        BrowserHistoryProvider._active := false
        ; Chromium's time: microseconds since 1601-01-01 UTC
        offset := DateDiff(A_Now, A_NowUTC, "Seconds")
        chrome := (localStamp) => (DateDiff(localStamp, "16010101", "Seconds") - offset) * 1000000
        eq("time today", BrowserHistoryProvider.TimeText(chrome("20261111140500"), "20261111200000"), "14:05")
        eq("time this year", BrowserHistoryProvider.TimeText(chrome("20260309081500"), "20261111200000"), "03-09 08:15")
        eq("time earlier", BrowserHistoryProvider.TimeText(chrome("20251231235900"), "20261111200000"), "2025-12-31")
        eq("no time", BrowserHistoryProvider.TimeText(0), "")
        eq("file uri", Sqlite.FileUri("C:\A b#%\中文\History"), "file:///C:/A%20b%23%25/中文/History")
        if !Sqlite.Available() {
            TestRunner.Equal("BrowserHistory.files (skipped: no winsqlite3.dll, e.g. Wine)", true, true)
        } else {
            ; real History files: two browsers / profiles, a page in both (its last visit counts), hidden and non-http pages left out
            root := A_Temp "\ALTRun-test-history"
            try DirDelete(root, true)
            schema := "CREATE TABLE urls(id INTEGER PRIMARY KEY, url LONGVARCHAR, title LONGVARCHAR, visit_count INTEGER DEFAULT 0 NOT NULL,"
                . " typed_count INTEGER DEFAULT 0 NOT NULL, last_visit_time INTEGER NOT NULL, hidden INTEGER DEFAULT 0 NOT NULL);"
            DirCreate(root "\Google\Chrome\User Data\Default")
            Sqlite.Exec(root "\Google\Chrome\User Data\Default\History", schema
                . "INSERT INTO urls(url, title, last_visit_time) VALUES ('https://a.example.com/', 'Page A', 13400000000000000),"
                . " ('https://b.example.com/', '中文 页面', 13400000000000300), ('javascript:alert(1)', 'Script', 13400000000000400),"
                . " ('chrome://settings/', 'Settings', 13400000000000500), ('https://shared.example.com/', 'Shared', 13400000000000100);"
                . "INSERT INTO urls(url, title, last_visit_time, hidden) VALUES ('https://hidden.example.com/', 'Hidden', 13400000000000600, 1);")
            DirCreate(root "\Microsoft\Edge\User Data\Profile 1")
            Sqlite.Exec(root "\Microsoft\Edge\User Data\Profile 1\History", schema
                . "INSERT INTO urls(url, title, last_visit_time) VALUES ('https://shared.example.com/', 'Shared', 13400000000000700),"
                . " ('http://c.example.com/', '', 13400000000000200);")
            savedLocal := EnvGet("LOCALAPPDATA")
            EnvSet("LOCALAPPDATA", root)
            BrowserHistoryProvider.Load()
            EnvSet("LOCALAPPDATA", savedLocal)
            list := ""
            for item in BrowserHistoryProvider.Items
                list .= item.Title "|"
            eq("files: merged, most recent first", list, "Shared|中文 页面|http://c.example.com/|Page A|")
            eq("files: Chinese title read", BrowserHistoryProvider.Matches("zwym", 5).Length, 1)
            rows := Sqlite.Query(root "\Google\Chrome\User Data\Default\History", "SELECT count(*) FROM urls", 0, "immutable")
            eq("immutable read", rows[1][1], 6)
            ok("nothing copied to TEMP", !DirExist(A_Temp "\ALTRun-History-" DllCall("GetCurrentProcessId")))
            threw := false
            try Sqlite.Query(root "\nothing\History", "SELECT 1", 0, "read")
            catch
                threw := true
            ok("missing file throws", threw)
            ; time: 10,000 pages (MaxItems of one profile), half with Chinese titles; the first pinyin search works out every initial
            try DirDelete(root, true)
            DirCreate(root "\Google\Chrome\User Data\Default")
            Sqlite.Exec(root "\Google\Chrome\User Data\Default\History", schema
                . "INSERT INTO urls(url, title, last_visit_time) WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 10000)"
                . " SELECT 'https://site' || i || '.example.com/docs/page', CASE WHEN i % 2 THEN 'Project page ' || i ELSE '项目 文档 第' || i || '页' END,"
                . " 13400000000000000 + i FROM n;")
            EnvSet("LOCALAPPDATA", root)
            started := A_TickCount
            BrowserHistoryProvider.Load()
            loadMs := A_TickCount - started
            EnvSet("LOCALAPPDATA", savedLocal)
            started := A_TickCount
            words := BrowserHistoryProvider.Matches("site9 docs", 30).Length
            wordsMs := A_TickCount - started
            started := A_TickCount
            pinyinCount := BrowserHistoryProvider.Matches("xmwd", 30).Length
            pinyinMs := A_TickCount - started
            started := A_TickCount
            none := BrowserHistoryProvider.Matches("nothing here", 30).Length
            noneMs := A_TickCount - started
            FileAppend("NOTE BrowserHistory: 10000 pages read in " loadMs " ms; search 2 words " wordsMs " ms, pinyin (first) " pinyinMs " ms, no match " noneMs " ms`n", "*")
            eq("time: pages", BrowserHistoryProvider.Items.Length "|" words "|" pinyinCount "|" none, "10000|30|30|0")
            ok("time: read under 3 s", loadMs < 3000)
            try DirDelete(root, true)
        }
        BrowserHistoryProvider.Items := savedItems, BrowserHistoryProvider._loaded := savedLoaded, BrowserHistoryProvider._active := savedActive
    }

    ; "hs words": earlier searches containing every word, newest first; Enter runs one again (Rerun), Tab edits it, Ctrl+Del removes it (#840)
    static SearchHistory() {
        eq := (n, a, e) => TestRunner.Equal("SearchHistory." n, a, e)
        options := AppSettings.Feature("SearchHistory"), keyboard := AppSettings.Keyboard
        savedHistory := Knowledge.History, savedKeyword := options["Keyword"], savedSize := keyboard["HistorySize"], savedTimer := Knowledge._saveTimer
        savedRuns := Knowledge.Runs, Knowledge.Runs := Map()
        Knowledge._saveTimer := () => 0                                     ; no disk writes in tests
        texts(list) {
            out := ""
            for each in list
                out .= (out = "" ? "" : "|") (IsObject(each) ? each.Title : each)
            return out
        }
        try {
            Knowledge.History := ["gg Python tutorial", "hs old", "notes", "b python", "g 中文输入法"]
            eq("every word, any order and case", texts(SearchHistoryProvider.Matches("ON py", 10)), "gg Python tutorial|b python")
            eq("a word missing", SearchHistoryProvider.Matches("py notes", 10).Length, 0)
            eq("pinyin initials", texts(SearchHistoryProvider.Matches("zwsr", 10)), "g 中文输入法")
            eq("empty: newest first, not the history searches", texts(SearchHistoryProvider.Matches("", 10)), "gg Python tutorial|notes|b python|g 中文输入法")
            eq("limit", SearchHistoryProvider.Matches("", 2).Length, 2)
            eq("not without the keyword", SearchHistoryProvider.Search(SearchQuery("python")).Length, 0)
            hint := SearchHistoryProvider.Search(SearchQuery("hs"))
            eq("the keyword alone: its hint", hint.Length "|" hint[1].Valid "|" hint[1].AutoComplete, "1|0|hs ")
            results := SearchHistoryProvider.Search(SearchQuery("HS py"))
            first := results[1]
            eq("rows", texts(results), "gg Python tutorial|b python")
            eq("row: Enter runs it again, Tab edits it", first.Rerun "|" first.AutoComplete "|" first.Valid "|" first.Exclusive "|" first.Uid, "gg Python tutorial|gg Python tutorial|1|1|")
            eq("row: same score, newest first", first.Score = results[2].Score, true)
            eq("row: copy the text", first.Actions.Length "|" first.Actions[1].Title, "1|" I18n.T("SearchHistory.CopyText"))
            eq("row: delete prompt", SearchHistoryProvider.DeletePrompt(first), I18n.T("SearchHistory.ConfirmDelete", "gg Python tutorial"))
            ; the subtitle says what Enter runs again: the last run and its keys, else the plain line
            eq("row: not run since kept", first.Subtitle, I18n.T("SearchHistory.Subtitle"))
            Knowledge.Runs["b python"] := Map("Uid", "app:python", "How", "ctrl", "Title", "Python")
            eq("row: its last run", SearchHistoryProvider.Search(SearchQuery("hs py"))[2].Subtitle, I18n.T("SearchHistory.LastRun", "Python", " (Ctrl+Enter)"))
            eq("subtitle: Enter, no title", SearchHistoryProvider.Subtitle(Map("Uid", "a", "How", "", "Title", "Notes")) "|" SearchHistoryProvider.Subtitle(Map("Uid", "", "How", "alt", "Title", ""))
                , I18n.T("SearchHistory.LastRun", "Notes", "") "|" I18n.T("SearchHistory.Subtitle"))
            eq("all with hs and a space", SearchHistoryProvider.Search(SearchQuery("hs ")).Length, 4)
            none := SearchHistoryProvider.Search(SearchQuery("hs nothing"))
            eq("no match: says so", none.Length "|" none[1].Valid "|" none[1].Exclusive "|" none[1].Title, "1|0|1|" I18n.T("SearchHistory.NoMatch"))
            first.Provider := SearchHistoryProvider.Id
            eq("Ctrl+Del: removed", SearchHistoryProvider.DeleteItem(first) "|" Knowledge.History.Length "|" Knowledge.History[1], "1|4|hs old")
            eq("Ctrl+Del: gone already", SearchHistoryProvider.DeleteItem(first), false)
            options["Keyword"] := "his"
            eq("another keyword", SearchHistoryProvider.Search(SearchQuery("his note")).Length "|" SearchHistoryProvider.Search(SearchQuery("hs note")).Length, "1|0")
            Knowledge.History := []
            eq("empty history: says so", SearchHistoryProvider.Search(SearchQuery("his "))[1].Title, I18n.T("SearchHistory.Empty"))
            keyboard["HistorySize"] := 0
            eq("history off: says where", SearchHistoryProvider.Search(SearchQuery("his "))[1].Title, I18n.T("SearchHistory.Off"))
        } finally {
            Knowledge.History := savedHistory, options["Keyword"] := savedKeyword, keyboard["HistorySize"] := savedSize, Knowledge._saveTimer := savedTimer
            Knowledge.Runs := savedRuns
        }
    }
}
