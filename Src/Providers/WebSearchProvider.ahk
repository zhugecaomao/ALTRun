;===============================================================================
; WebSearchProvider.ahk - web search + fallback results (AutoHotkey v2)
;-------------------------------------------------------------------------------
; ALTRun.json -> Features.WebSearch.Engines, each engine:
;   { "Id": "google", "Keyword": "g", "Title": "Google", "Url": "https://...?q={query}", "Icon": "" }
; Url can hold several addresses, one per line (#565): one search opens them all, in that order (at most MaxUrls).
;   The result's Arg holds the filled addresses one per line; ActionCatalog.OpenUrl opens each line.
; "g words" searches with that engine; typing only the keyword "g" offers completion. Keyword can hold several, separated by commas ("g, ㅎ").
; With {query|default} in the Url it opens even without search words after the keyword, using the default, e.g. "http://localhost:{query|8000}".
; A default of clipboard ({query|clipboard}) searches the text on the clipboard (text only, joined into one line, at most MaxTermChars characters).
; {query|} (an empty default) opens the URL with nothing in place of {query}, e.g. "https://www.baidu.com/s?wd={query|}" opens the site.
; The default is used only with a space after the keyword and no search words ("g "); only the keyword ("g") offers completion.
; The rules are shared with custom commands (SearchQuery.PlaceholderDefault / FillPlaceholder).
; Id: not in the edit dialog; a new engine gets one from its keyword when saving (FillId), an engine edited keeps its own (ALTRun.json or
; an imported table can set it). Fallbacks and the built-in icons use it.
; Icon: the result's icon, a .ico / .png / .exe etc. file (relative paths start from the Data folder) or an IconCache form
; (res:, ext: etc.); if not given, built-in engines (by Id) use the icons in Resources\Icons\Web, others the default browser's icon.
; The icon button at the end of the Title row in the edit dialog (ItemEditor's Icon, as for custom commands) chooses it: an icon file, or
; "Download Site Icon": only when the user clicks does it visit the URL's site (no third-party icon service); the icon found goes into
; Data\Icons\<site>.<ext>, shared by the engines and commands of one site.
;
; Fallbacks: shown when no other feature has results, e.g. "Search Google for 'xxx'".
; The list holds engine Ids, or "files" (handed to FileSearchProvider to search files).
;===============================================================================

class WebSearchProvider {
    static Id := "WebSearch"

    static Init() {
    }

    static Engines() {
        return AppSettings.Feature("WebSearch")["Engines"]
    }

    static Search(query) {
        results := []
        for engine in WebSearchProvider.Engines() {
            if !(engine is Map) || !engine.Has("Keyword") || !(keywords := SearchQuery.Keywords(engine["Keyword"])).Length
                continue
            if query.MatchKeyword(keywords, &term, &keyword) {
                item := WebSearchProvider.ItemFor(engine, term, keyword, !query.HasRest)   ; only "g" -> offer completion; "g " -> default / clipboard
                item.Score := 150
                item.Exclusive := query.HasRest
                results.Push(item)
            } else if (!query.HasRest && StrLen(query.Text) >= 2 && FuzzyMatcher.Score(query.Text, engine["Title"]) >= 80) {
                item := WebSearchProvider.ItemFor(engine, "", "", true)      ; typing an engine's name -> offer "g " completion (without reading the clipboard)
                item.Score := 20
                results.Push(item)
            }
        }
        return results
    }

    ; keyword: the keyword typed (kept when completing); the first if none
    ; hintOnly: only offer completion (just the keyword typed, or the engine's name): no default and no clipboard reading
    static ItemFor(engine, term, keyword := "", hintOnly := false) {
        icon := WebSearchProvider.IconFor(engine)
        if (keyword = "")
            keyword := WebSearchProvider.FirstKeyword(engine)
        autoComplete := keyword " " term
        fromClipboard := false, empty := false
        if (term = "" && !hintOnly && SearchQuery.PlaceholderDefault(engine["Url"], &defaultText)) {
            if SearchQuery.IsClipboardDefault(defaultText) {
                term := WebSearchProvider.ClipboardText(), fromClipboard := true
                if (term = "")
                    return ResultItem(I18n.T("Web.SearchClipboard", engine["Title"]), I18n.T("Web.ClipboardEmpty"), {
                        Kind: "url", Icon: icon, Valid: false, AutoComplete: autoComplete, Source: engine
                    })
            } else
                term := defaultText, empty := (defaultText = "")          ; {query|}: open it with nothing in place of {query}
        }
        if empty {
            target := WebSearchProvider.FillAll(engine["Url"], "")
            return ResultItem(I18n.T("Web.Open", engine["Title"]), WebSearchProvider.Subtitle(target), {
                Kind: "url", Arg: target, Icon: icon, AutoComplete: autoComplete, Source: engine
            })
        }
        if (term = "") {
            return ResultItem(I18n.T("Web.SearchEmpty", engine["Title"]), I18n.T("Search.TypeAfter", keyword), {
                Kind: "url", Icon: icon, Valid: false, AutoComplete: autoComplete, Source: engine
            })
        }
        target := WebSearchProvider.FillAll(engine["Url"], term)
        title := fromClipboard ? I18n.T("Web.SearchClipboardFor", engine["Title"], WebSearchProvider.Preview(term)) : I18n.T("Web.SearchFor", engine["Title"], term)
        return ResultItem(title, WebSearchProvider.Subtitle(target), {
            Kind: "url", Arg: target, Icon: icon, AutoComplete: autoComplete, Source: engine
        })
    }

    static FirstKeyword(engine) {
        keywords := SearchQuery.Keywords((engine is Map && engine.Has("Keyword")) ? engine["Keyword"] : "")
        return keywords.Length ? keywords[1] : ""
    }

    ; {query} / {query|default} in the URL -> the search words (encoded); with empty search words the default (clipboard = the text on the clipboard)
    ; readClipboard: false = don't read the clipboard even when the default is clipboard (when only the rest of the URL is needed)
    static Fill(template, term, readClipboard := true) {
        if (term = "") {
            term := WebSearchProvider.DefaultTerm(template)
            if SearchQuery.IsClipboardDefault(term)
                term := readClipboard ? WebSearchProvider.ClipboardText() : ""
        }
        return SearchQuery.FillPlaceholder(template, Url.Encode(term))
    }

    ; The addresses in an engine's Url, one per line (blank lines skipped), at most MaxUrls
    static MaxUrls := 10
    static Urls(template) {
        urls := []
        for line in StrSplit(template, "`n", "`r `t")
            if (line != "" && urls.Length < WebSearchProvider.MaxUrls)
                urls.Push(line)
        return urls
    }

    static FirstUrl(template) => (urls := WebSearchProvider.Urls(template)).Length ? urls[1] : ""

    ; Fill for each address in template; the results one per line (the default of {query|default} is read from each line)
    static FillAll(template, term, readClipboard := true) {
        filled := ""
        for line in WebSearchProvider.Urls(template)
            filled .= (filled = "" ? "" : "`n") WebSearchProvider.Fill(line, term, readClipboard)
        return filled
    }

    ; A result's second line: the address, or the first one and how many more
    static Subtitle(target) {
        lines := StrSplit(target, "`n")
        return (lines.Length > 1) ? I18n.T("Web.MoreUrls", lines[1], lines.Length - 1) : target
    }

    ; The default in {query|default}, "" if none (or {query|})
    static DefaultTerm(template) {
        SearchQuery.PlaceholderDefault(template, &value)
        return value
    }

    ; the default is clipboard (case-insensitive)
    static UsesClipboard(template) => SearchQuery.IsClipboardDefault(WebSearchProvider.DefaultTerm(template))

    static MaxTermChars := 200

    ; The text on the clipboard (processed by Term); "" when files were copied, there is no text, or a password manager marked it "don't record".
    ; With both text and an image (e.g. cells copied from Excel) the text is used, as in the clipboard history
    static ClipboardText() {
        if (ClipboardData.HasFiles() || ClipboardProvider.IsPrivate())
            return ""
        text := ClipboardData.ReadText()
        return WebSearchProvider.Term(text)
    }

    ; Search words for the URL: white space collapsed to one space, at most MaxTermChars characters (search sites reject URLs that are too long)
    static Term(text) {
        text := Trim(TextTools.Replace(text, "\s+", " "))
        return StrLen(text) > WebSearchProvider.MaxTermChars ? Trim(SubStr(text, 1, WebSearchProvider.MaxTermChars)) : text
    }

    ; Search words shown in the result title: shortened when too long
    static Preview(text) => StrLen(text) > 60 ? TextTools.Head(text, 60) "..." : text

    ; The engine's Icon (UserIcon); when not given or the file doesn't exist, built-in engines use their own icon (BuiltinIcon),
    ; others the default browser's icon
    static IconFor(engine) {
        icon := WebSearchProvider.UserIcon(engine.Has("Icon") ? engine["Icon"] : "")
        return (icon != "") ? icon : WebSearchProvider.BuiltinIcon(engine)
    }

    ; An icon the user chose (the Icon of a web search engine or a custom command) as an IconCache form: image files as thumbnails,
    ; .ico / .exe etc. with their own icon, IconCache forms (res:, ext:...) as they are; a relative path starts from the Data folder,
    ; so a downloaded site icon (Data\Icons) moves with the settings. "" when not given or the file doesn't exist
    static UserIcon(spec) {
        spec := Trim(spec, " `t`"")
        if (spec = "")
            return ""
        if TextTools.Match(spec, "i)^(res|ext|url|folder|thumb|shell):")
            return spec
        if !TextTools.Match(spec, "i)^([a-z]:\\|\\\\|%|A_)")
            spec := AppSettings.DataDir "\" spec
        iconFile := Path.Resolve(spec)
        if !FileExist(iconFile)
            return ""
        return TextTools.Match(iconFile, "i)\.(png|jpe?g|bmp|gif)$") ? "thumb:" iconFile : iconFile
    }

    ; Icons of the built-in engines (Google, Bing, GitHub...): Resources\Icons\Web\<Id>.png (each site's own icon), the default browser's icon if missing
    static BuiltinIconDir := A_ScriptDir "\Resources\Icons\Web", _builtinIcons := Map()
    static BuiltinIcon(engine) {
        id := (engine.Has("Id") && engine["Id"] != "") ? engine["Id"] : ""
        if (id = "" || !TextTools.Match(id, "^[\w-]+$"))
            return "url:"
        found := WebSearchProvider._builtinIcons
        if !found.Has(id) {
            iconFile := WebSearchProvider.BuiltinIconDir "\" id ".png"
            found[id] := FileExist(iconFile) ? "thumb:" iconFile : "url:"
        }
        return found[id]
    }

    ;---------------------------------------------------------------------------
    ; Download site icon (the button in the edit dialog)
    ;---------------------------------------------------------------------------
    static MaxIconBytes := 1024 * 1024, MaxPageBytes := 2 * 1024 * 1024

    ; Downloads the icon of url's site and stores it as Data\Icons\<name>.<extension>.
    ; Returns {File: "Icons\x.png"} (relative to the Data folder, so it works on another PC) or {Error: message}.
    ; First the icons the home page names (apple-touch-icon is usually a 180 px PNG, the sharpest), then /apple-touch-icon.png and /favicon.ico.
    ; Only PNG / ICO / JPG / GIF / BMP are accepted (by file header), at most 1 MB. fetch is passed only by tests (instead of the network)
    static DownloadIcon(address, name, fetch := "") {
        fetch := IsObject(fetch) ? fetch : (target) => WebSearchProvider._Fetch(target)
        page := WebSearchProvider.Fill(WebSearchProvider.FirstUrl(address), "", false)   ; the first address's site, no clipboard reading
        if !TextTools.Match(page, "i)^(https?://[^/?#{}]+)", &m)
            return {Error: I18n.T("Web.IconBadUrl")}
        origin := RTrim(m[1], ":")
        candidates := []
        try {
            response := fetch(origin "/")
            if (response.Status = 200 && response.Size && response.Size <= WebSearchProvider.MaxPageBytes)
                candidates := WebSearchProvider.IconCandidates(StrGet(response.Body, Min(response.Size, 512 * 1024), "UTF-8")
                    , response.Url != "" ? response.Url : origin "/")
        }
        for fallback in [origin "/apple-touch-icon.png", origin "/favicon.ico"]
            if !WebSearchProvider._Contains(candidates, fallback)
                candidates.Push(fallback)
        name := TextTools.Replace(name, "[^\w.-]", "_")
        if (name = "")
            name := TextTools.Replace(TextTools.Replace(origin, "i)^https?://"), "[^\w.-]", "_")
        for candidate in candidates {
            try response := fetch(candidate)
            catch
                continue
            if (response.Status != 200 || !response.Size || response.Size > WebSearchProvider.MaxIconBytes)
                continue
            if ((ext := WebSearchProvider.ImageType(response.Body, response.Size)) = "")
                continue
            folder := AppSettings.DataDir "\Icons"
            DirCreate(folder)
            for old in ["png", "ico", "jpg", "gif", "bmp"]                     ; an icon of the same name downloaded earlier (maybe another format)
                try FileDelete(folder "\" name "." old)
            f := FileOpen(folder "\" name "." ext, "w")
            f.RawWrite(response.Body, response.Size)
            f.Close()
            IconCache.Clear()                                               ; the old icon of the same file name is still in the cache
            Logger.Debug("WebSearch: downloaded icon " candidate " -> Icons\" name "." ext)
            return {File: "Icons\" name "." ext}
        }
        Logger.Debug("WebSearch: no icon found for " origin)
        return {Error: I18n.T("Web.IconNotFound", origin)}
    }

    ; The icons a page names in <link rel="apple-touch-icon"> / <link rel="icon">, sharpest first (apple-touch-icon, then by sizes);
    ; no SVG (can't be drawn) and no data: URLs. pageUrl: the page's URL, to turn relative paths into full URLs
    static IconCandidates(html, pageUrl) {
        found := []
        pos := 1
        while (pos := TextTools.Match(html, "is)<link\b[^>]*>", &m, pos)) {
            tag := m[0], pos += StrLen(tag)
            rel := WebSearchProvider._Attribute(tag, "rel"), href := WebSearchProvider._Attribute(tag, "href")
            if (href = "" || !TextTools.Match(rel, "i)(^|\s)(apple-touch-icon(-precomposed)?|icon)(\s|$)"))
                continue
            href := StrReplace(href, "&amp;", "&")
            if (TextTools.Match(href, "i)^data:|\.svgz?([?#]|$)") || InStr(WebSearchProvider._Attribute(tag, "type"), "svg"))
                continue
            apple := InStr(rel, "apple-touch-icon") > 0
            size := TextTools.Match(WebSearchProvider._Attribute(tag, "sizes"), "(\d+)x\d+", &sz) ? Integer(sz[1]) : (apple ? 180 : 32)
            found.Push({Url: WebSearchProvider._Absolute(href, pageUrl), Score: (apple ? 10000 : 0) + size})
        }
        ; by Score, highest first (insertion sort, usually only a few)
        Loop found.Length - 1 {
            i := A_Index + 1, current := found[i], j := i - 1
            while (j >= 1 && found[j].Score < current.Score)
                found[j + 1] := found[j], j--
            found[j + 1] := current
        }
        urls := []
        for item in found
            if !WebSearchProvider._Contains(urls, item.Url)
                urls.Push(item.Url)
        return urls
    }

    ; Which image type the file header is: "png" / "ico" / "jpg" / "gif" / "bmp", "" if not an image
    static ImageType(buf, size) {
        byte := (i) => NumGet(buf, i, "UChar")
        if (size >= 8 && byte(0) = 0x89 && byte(1) = 0x50 && byte(2) = 0x4E && byte(3) = 0x47)
            return "png"
        if (size >= 6 && byte(0) = 0 && byte(1) = 0 && byte(2) = 1 && byte(3) = 0)
            return "ico"
        if (size >= 3 && byte(0) = 0xFF && byte(1) = 0xD8 && byte(2) = 0xFF)
            return "jpg"
        if (size >= 6 && byte(0) = 0x47 && byte(1) = 0x49 && byte(2) = 0x46 && byte(3) = 0x38)
            return "gif"
        if (size >= 26 && byte(0) = 0x42 && byte(1) = 0x4D)
            return "bmp"
        return ""
    }

    static _Attribute(tag, name) {
        return TextTools.Match(tag, 'is)\s' name '\s*=\s*(?:"([^"]*)"|`'([^`']*)`'|([^\s>]+))', &m) ? Trim(m[1] m[2] m[3]) : ""
    }

    static _Absolute(href, base) {
        if TextTools.Match(href, "i)^https?://")
            return href
        if !TextTools.Match(base, "i)^(https?:)//([^/?#]+)", &b)
            return href
        if (SubStr(href, 1, 2) = "//")
            return b[1] href
        if (SubStr(href, 1, 1) = "/")
            return b[1] "//" b[2] href
        dir := TextTools.Replace(base, "[?#].*")
        dir := TextTools.Match(dir, "i)^https?://[^/]+$") ? dir "/" : TextTools.Replace(dir, "[^/]*$")
        return dir href
    }

    static _Contains(list, value) {
        for item in list
            if (item = value)
                return true
        return false
    }

    static NewRequest := () => ComObject("WinHttp.WinHttpRequest.5.1")    ; replaced by a fake request in the tests
    static FetchTimeoutMs := 26000, PollMs := 20                            ; the whole request: what the four time-outs below add up to
    static _busy := false

    ; GETs a URL: {Status, Body (Buffer), Size, Url (after redirects)}; throws if it can't connect, after FetchTimeoutMs, or once
    ; alive() is false (the edit dialog was closed: "Cancelled"). Asynchronous: while it waits, Sleep lets ALTRun handle messages, so the
    ; dialog repaints and can be closed and hotkeys work, instead of everything freezing for up to 26 s on a slow or unreachable site
    static _Fetch(target, alive := "") {
        if (IsObject(alive) && !alive.Call())
            throw Error("Cancelled")
        request := WebSearchProvider.NewRequest.Call()
        request.SetTimeouts(5000, 5000, 8000, 8000)
        request.Open("GET", target, true)
        request.SetRequestHeader("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) ALTRun/" App.Version)
        request.Send()
        deadline := A_TickCount + WebSearchProvider.FetchTimeoutMs
        while !request.WaitForResponse(0) {                                 ; 0: only asks whether it is done (throws on a network error)
            if (IsObject(alive) && !alive.Call()) || (A_TickCount >= deadline) {
                try request.Abort()
                throw Error((A_TickCount >= deadline) ? "Timed out" : "Cancelled")
            }
            Sleep(WebSearchProvider.PollMs)
        }
        size := 0, body := Buffer(0)
        try {
            data := request.ResponseBody                                    ; byte array (SAFEARRAY)
            size := data.MaxIndex() + 1
            if (size > 0) {
                body := Buffer(size)
                DllCall("RtlMoveMemory", "Ptr", body, "Ptr", NumGet(ComObjValue(data) + 8 + A_PtrSize, "Ptr"), "Ptr", size)
            }
        }
        finalUrl := ""
        try finalUrl := request.Option(1)                                   ; WinHttpRequestOption_URL
        return {Status: request.Status, Body: body, Size: size, Url: finalUrl}
    }

    static EditorFields() {
        title := ItemEditor.Field("Title", "Prefs.Col.Title", "text", true)
        title.Icon := {Key: "Icon", Preview: (edited) => WebSearchProvider.IconFor(edited)   ; the icon button beside the title, as for custom commands
            , Site: (edited) => WebSearchProvider.IconSite(edited)
            , Download: (address, g, button := "") => WebSearchProvider.DownloadWithUi(address, "", g, button)}
        return [title
              , ItemEditor.Field("Keyword", "Prefs.Col.Keyword", "text", true, "", I18n.T("Web.Field.Keyword"))
              , WebSearchProvider._UrlField()]                            ; no Id field: a new engine gets one from its keyword (FillId), an engine edited keeps its own
    }

    ; The edit dialog (Preferences and F3 in the results): a new engine's Id is made from the keyword (FillId). engines: the list the
    ; engine is in, original: the engine edited ("" when new)
    static Edit(owner, title, item, engines, original := "") {
        edited := ItemEditor.Edit(owner, title, WebSearchProvider.EditorFields(), item)
        if IsObject(edited)
            WebSearchProvider.FillId(edited, engines, original)
        return edited
    }

    ; Pure function: gives engine an Id from its keyword when it has none (NewId, unique among the other engines). An Id that is
    ; there stays, even when the keyword changes: Fallbacks refer to it
    static FillId(engine, engines, original := "") {
        if (engine.Has("Id") && Trim(engine["Id"]) != "")
            return engine["Id"] := Trim(engine["Id"])
        others := []
        for each in engines
            if IsObject(each) && !(IsObject(original) && ObjPtr(each) = ObjPtr(original)) && ObjPtr(each) != ObjPtr(engine)
                others.Push(each)
        return engine["Id"] := WebSearchProvider.NewId(engine.Has("Keyword") ? engine["Keyword"] : "", others)
    }

    ; The Url field: a few lines, one address per line; long addresses don't wrap (each line is one address) and scroll
    ; sideways with the caret, without a horizontal scroll bar (always shown, even when not needed)
    static _UrlField() {
        field := ItemEditor.Field("Url", "Prefs.Col.Url", "multiline", true, "", I18n.T("Web.Field.Url"))
        field.EditOptions := "r3 -Wrap"
        field.Button := [{Label: I18n.T("Web.Test"), OnClick: (edited, g, *) => WebSearchProvider.TestInBrowser(edited, g)}
            , {Label: I18n.T("Web.Lookup"), OnClick: (edited, g, controls, button) => WebSearchProvider.LookupWithUi(edited, g, controls, button)}]
        return field
    }

    ; "Test" beside the URL in the edit dialog g: asks for search words (the last ones used, "test" at first) and opens the addresses
    ; with them as a search would (TestTarget), before the engine is saved. Left empty: as typing just the keyword and a space
    static TestWords := "test"
    static TestInBrowser(edited, g) {
        g.Opt("+OwnDialogs")
        if !WebSearchProvider.Urls(edited.Has("Url") ? edited["Url"] : "").Length
            return MsgBox(I18n.T("Web.Test.NoUrl"), App.Name, 48)
        answer := InputBox(I18n.T("Web.Test.Prompt"), I18n.T("Web.Test"), "w360 h130", WebSearchProvider.TestWords)
        if (answer.Result != "OK")
            return
        WebSearchProvider.TestWords := answer.Value
        if ((target := WebSearchProvider.TestTarget(edited, answer.Value)) != "")
            ActionCatalog.OpenUrl(target)
    }

    ; Pure function (but for a {query|clipboard} default, which reads the clipboard): what Test opens, the addresses one per line;
    ; words "": as the keyword and a space ({query|default}: the default; none: "", nothing to open)
    static TestTarget(engine, words) {
        template := engine.Has("Url") ? engine["Url"] : ""
        words := Trim(words)
        if (words = "") {
            if !SearchQuery.PlaceholderDefault(template, &defaultText)
                return ""
            words := defaultText
            if SearchQuery.IsClipboardDefault(words) && (words := WebSearchProvider.ClipboardText()) = ""
                return ""
        }
        return WebSearchProvider.FillAll(template, words)
    }

    ;---------------------------------------------------------------------------
    ; Find URL... (Lookup) in the edit dialog: the search address a website declares, so it needn't be found by hand
    ;---------------------------------------------------------------------------
    static MaxDescriptionBytes := 256 * 1024

    ; "Find URL..." beside the URL: asks for the website (the site of the URL box at first), finds its search address (LookupSearch)
    ; and puts it into the URL box, and its name into an empty Title box; or says that none was found. Online only when clicked
    ; button: the "Find URL..." button, grayed while it looks (_WhileOpen)
    static LookupWithUi(edited, g, controls, button := "") {
        if WebSearchProvider._busy
            return
        g.Opt("+OwnDialogs")
        answer := InputBox(I18n.T("Web.Lookup.Prompt"), I18n.T("Web.Lookup"), "w360 h130", WebSearchProvider.SiteOf(edited.Has("Url") ? edited["Url"] : ""))
        if (answer.Result != "OK" || Trim(answer.Value) = "")
            return
        found := WebSearchProvider._WhileOpen(g, button, (fetch) => WebSearchProvider.LookupSearch(answer.Value, fetch))
        if !IsObject(found)                                                 ; the dialog was closed meanwhile
            return
        if found.HasOwnProp("Error")
            return MsgBox(found.Error, App.Name, 48)
        controls["Url"].Value := found.Url
        if (found.Title != "" && controls.Has("Title") && Trim(controls["Title"].Value) = "")
            controls["Title"].Value := found.Title
        controls["Url"].Focus()
    }

    ; Runs work(fetch) for the edit dialog g without freezing it (_Fetch waits handling messages): button (if any) is grayed meanwhile,
    ; a second click on either online button does nothing until it ends, and closing the dialog stops it. Returns work's result
    ; ({Error: message} when it throws), or "" when the dialog was closed meanwhile
    static _WhileOpen(g, button, work) {
        if WebSearchProvider._busy
            return ""
        hwnd := g.Hwnd
        alive := () => DllCall("IsWindow", "Ptr", hwnd)
        WebSearchProvider._busy := true
        try button.Enabled := false
        try {
            result := work.Call((target) => WebSearchProvider._Fetch(target, alive))
        } catch as e {
            result := {Error: e.Message}
        } finally {
            WebSearchProvider._busy := false
            if alive() {
                try button.Enabled := true
                try (!g.FocusedCtrl) && button.Focus()                       ; a grayed button loses the focus: give it back
            }
        }
        return alive() ? result : ""
    }

    ; The website of a URL box or of what was typed: "stackoverflow.com" from "https://stackoverflow.com/search?q={query}", "" if none
    static SiteOf(text) {
        address := Trim(WebSearchProvider.FirstUrl(text))
        return TextTools.Match(address, "i)^(?:https?://)?([a-z0-9][^/?#{}\s:]*\.[^/?#{}\s:]+)", &m) ? m[1] : ""
    }

    ; The search address a website declares: an OpenSearch description (<link rel="search"> on its home page), else a schema.org
    ; SearchAction (JSON-LD). site: "example.com" or an address on it. Returns {Url (with {query}), Title} or {Error: message}.
    ; fetch is passed only by tests (instead of the network)
    static LookupSearch(site, fetch := "") {
        fetch := IsObject(fetch) ? fetch : (target) => WebSearchProvider._Fetch(target)
        site := Trim(site)
        if !TextTools.Match(site, "i)^[a-z][a-z0-9+.\-]*://")
            site := "https://" site
        if !TextTools.Match(site, "i)^(https?://[^/?#{}\s]+)", &m)
            return {Error: I18n.T("Web.Lookup.BadSite")}
        origin := RTrim(m[1], ":"), home := ""
        try {
            response := fetch(origin "/")
            if (response.Status = 200 && response.Size && response.Size <= WebSearchProvider.MaxPageBytes)
                home := StrGet(response.Body, Min(response.Size, 512 * 1024), "UTF-8"), pageUrl := response.Url != "" ? response.Url : origin "/"
        } catch
            return {Error: I18n.T("Web.Lookup.Offline", origin)}
        if (home = "")
            return {Error: I18n.T("Web.Lookup.NotFound", origin)}
        for description in WebSearchProvider.SearchLinks(home, pageUrl) {
            try response := fetch(description)
            catch
                continue
            if (response.Status != 200 || !response.Size || response.Size > WebSearchProvider.MaxDescriptionBytes)
                continue
            found := WebSearchProvider.OpenSearchTemplate(StrGet(response.Body, response.Size, "UTF-8"))
            if IsObject(found) {
                Logger.Debug("WebSearch: found " found.Url " in " description)
                return found
            }
        }
        if IsObject(found := WebSearchProvider.SearchActionTemplate(home)) {
            Logger.Debug("WebSearch: found " found.Url " on " origin " (SearchAction)")
            return found
        }
        Logger.Debug("WebSearch: no search address found on " origin)
        return {Error: I18n.T("Web.Lookup.NotFound", origin)}
    }

    ; Pure function: the OpenSearch descriptions a page names in <link rel="search" type="application/opensearchdescription+xml">, as full URLs
    static SearchLinks(html, pageUrl) {
        links := [], pos := 1
        while (pos := TextTools.Match(html, "is)<link\b[^>]*>", &m, pos)) {
            tag := m[0], pos += StrLen(tag)
            href := StrReplace(WebSearchProvider._Attribute(tag, "href"), "&amp;", "&")
            if (href = "" || !TextTools.Match(WebSearchProvider._Attribute(tag, "rel"), "i)(^|\s)search(\s|$)")
                || !InStr(WebSearchProvider._Attribute(tag, "type"), "opensearchdescription"))
                continue
            if !WebSearchProvider._Contains(links, href := WebSearchProvider._Absolute(href, pageUrl))
                links.Push(href)
        }
        return links
    }

    ; Pure function: {Url, Title} from an OpenSearch description: the template of its <Url type="text/html"> (GET), its <ShortName>; "" if none
    static OpenSearchTemplate(xml) {
        title := TextTools.Match(xml, "is)<ShortName>\s*(.*?)\s*</ShortName>", &m) ? WebSearchProvider._XmlText(m[1]) : ""
        pos := 1
        while (pos := TextTools.Match(xml, "is)<Url\b[^>]*>", &m, pos)) {
            tag := m[0], pos += StrLen(tag)
            if (WebSearchProvider._Attribute(tag, "type") != "text/html" || !TextTools.Match(WebSearchProvider._Attribute(tag, "method"), "i)^(get)?$"))
                continue
            if ((address := WebSearchProvider.OpenSearchUrl(WebSearchProvider._XmlText(WebSearchProvider._Attribute(tag, "template")))) != "")
                return {Url: address, Title: title}
        }
        return ""
    }

    ; Pure function: an OpenSearch template as a web search URL: {searchTerms} -> {query}; optional parameters ({name?}) dropped;
    ; {inputEncoding} / {outputEncoding} = UTF-8, {language} = *, {startIndex} / {startPage} = 1, {count} = 10. "" when it has no
    ; {searchTerms}, isn't http(s), or needs another parameter
    static OpenSearchUrl(template) {
        template := Trim(template)
        if (!InStr(template, "{searchTerms}") || !TextTools.Match(template, "i)^https?://[^/?#{}]"))
            return ""
        if TextTools.Match(template, "^(?:[^?{]|\{[^{}]*\})*\?", &q) {           ; the query's "?", not the one of a {name?} in the path
            at := StrLen(q[0])
            query := ""
            for pair in StrSplit(SubStr(template, at + 1), "&")
                if (pair != "" && !TextTools.Match(pair, "^[^=]*=\{[^{}]*\?\}$"))
                    query .= (query = "" ? "" : "&") pair
            template := SubStr(template, 1, at - 1) (query = "" ? "" : "?" query)
        }
        template := TextTools.Replace(template, "\{[^{}]*\?\}")
        for name, value in Map("searchTerms", "{query}", "inputEncoding", "UTF-8", "outputEncoding", "UTF-8", "language", "*"
                , "startIndex", "1", "startPage", "1", "count", "10")
            if (name != "searchTerms")
                template := StrReplace(template, "{" name "}", value, true)
        template := StrReplace(template, "{searchTerms}", "{query}", true)
        return TextTools.Match(StrReplace(template, "{query}"), "[{}]") ? "" : template
    }

    ; Pure function: {Url, Title} from a schema.org SearchAction in a page's JSON-LD ("target" / "urlTemplate" with the "query-input"
    ; name in braces, e.g. https://example.com/s?q={search_term_string}); Title: the page's og:site_name. "" if none
    static SearchActionTemplate(html) {
        if (!InStr(html, "SearchAction") || !TextTools.Match(html, 'i)"query-input"\s*:\s*"(?:required\s+)?name=(\w+)', &m))
            return ""
        name := m[1], pos := 1
        while (pos := TextTools.Match(html, '"(?:urlTemplate|target)"\s*:\s*"((?:[^"\\]|\\.)*)"', &m, pos)) {
            pos += StrLen(m[0])
            address := StrReplace(WebSearchProvider._JsonText(m[1]), "{" name "}", "{query}")
            if (InStr(address, "{query}") && TextTools.Match(address, "i)^https?://[^/?#{}]") && !TextTools.Match(StrReplace(address, "{query}"), "[{}\s]")) {
                title := ""
                pos := 1
                while (pos := TextTools.Match(html, "is)<meta\b[^>]*>", &t, pos)) {
                    pos += StrLen(t[0])
                    if (WebSearchProvider._Attribute(t[0], "property") = "og:site_name") {
                        title := WebSearchProvider._XmlText(WebSearchProvider._Attribute(t[0], "content"))
                        break
                    }
                }
                return {Url: address, Title: title}
            }
        }
        return ""
    }

    static _XmlText(text) {
        for entity, char in Map("&lt;", "<", "&gt;", ">", "&quot;", '"', "&apos;", "'", "&#39;", "'", "&amp;", "&")
            text := StrReplace(text, entity, char)
        return Trim(text)
    }

    static _JsonText(text) {
        while TextTools.Match(text, "i)\\u([0-9a-f]{4})", &m)
            text := StrReplace(text, m[0], Chr(Integer("0x" m[1])))
        return StrReplace(StrReplace(StrReplace(text, "\/", "/"), '\"', '"'), "\\", "\")
    }

    ; "Download Site Icon" of the icon button: the first address when it is a web page (http / https), else ""
    static IconSite(engine) {
        address := Trim(WebSearchProvider.FirstUrl(engine.Has("Url") ? engine["Url"] : ""))
        return TextTools.Match(address, "i)^https?://[^/?#{}]") ? address : ""
    }

    ; "Download Site Icon" in an edit dialog g: downloads the icon of address's site (the first address) as Data\Icons\<name>.<ext>
    ; (name "": from the site) without freezing the dialog, the icon button (button) grayed meanwhile (_WhileOpen); returns the file
    ; relative to the Data folder, or "" after saying why in a message box ("" without a message when the dialog was closed meanwhile)
    static DownloadWithUi(address, name, g, button := "") {
        if WebSearchProvider._busy
            return ""
        g.Opt("+OwnDialogs")
        address := WebSearchProvider.FirstUrl(address)
        if !TextTools.Match(address, "i)^https?://") {
            MsgBox(I18n.T("Web.IconBadUrl"), App.Name, 48)
            return ""
        }
        result := WebSearchProvider._WhileOpen(g, button, (fetch) => WebSearchProvider.DownloadIcon(address, name, fetch))
        if !IsObject(result)
            return ""
        if result.HasOwnProp("File")
            return result.File
        MsgBox(result.Error, App.Name, 48)
        return ""
    }

    static NewEngine() {
        return Map("Id", "", "Keyword", "", "Title", "", "Url", "https://", "Icon", "")
    }

    ;---------------------------------------------------------------------------
    ; Import / export (Preferences → Web Search → More, #691): table columns Name | Keyword | URL | Id (optional) | Icon (optional)
    ;---------------------------------------------------------------------------
    ; Pure function: merges rows (the result of DelimitedText.Parse) into engines (in place). A row with the name of an engine
    ; (case-insensitive) updates its keyword, URL and, when given, Id and icon; other rows are appended. A header first row is skipped;
    ; rows without a keyword or URL are skipped. Without a name: the keyword. Several addresses go in one cell, one per line, as in the
    ; edit dialog. A new engine without an Id gets one from its keyword (letters, digits, - and _; "web" if none), made unique.
    ; Returns {Added, Updated, Skipped}
    static ImportRows(rows, engines) {
        result := {Added: 0, Updated: 0, Skipped: 0}
        for index, row in rows {
            if (index = 1 && WebSearchProvider.IsHeaderRow(row))
                continue
            cell := DelimitedText.Cells(row, 5)
            keyword := cell[2], address := cell[3]
            if (keyword = "" || address = "") {
                result.Skipped++
                continue
            }
            name := (cell[1] != "") ? cell[1] : keyword, id := cell[4], icon := cell[5]
            existing := ""
            for engine in engines
                if (engine is Map && engine.Has("Title") && Trim(engine["Title"]) = name) {
                    existing := engine
                    break
                }
            if IsObject(existing) {
                existing["Keyword"] := keyword, existing["Url"] := address
                if (id != "")
                    existing["Id"] := id
                if (icon != "")
                    existing["Icon"] := icon
                result.Updated++
            } else {
                engines.Push(Map("Id", (id != "") ? id : WebSearchProvider.NewId(keyword, engines), "Keyword", keyword, "Title", name, "Url", address, "Icon", icon))
                result.Added++
            }
        }
        return result
    }

    ; An Id for a new engine (Fallbacks and the built-in icons refer to engines by it): its keyword in lower case, without other
    ; characters; a number is added when another engine has it
    static NewId(keyword, engines) {
        base := StrLower(TextTools.Replace(StrSplit(keyword, ",")[1], "[^\w-]")), base := (base = "") ? "web" : base
        used := Map()
        for engine in engines
            if (engine is Map && engine.Has("Id"))
                used[StrLower(engine["Id"])] := true
        id := base, n := 1
        while used.Has(id)
            id := base (++n)
        return id
    }

    ; The exported table: the header (column names in the current interface language), then the engines
    static ExportRows(engines) {
        rows := [[I18n.T("Prefs.Col.Title"), I18n.T("Prefs.Col.Keyword"), I18n.T("Prefs.Col.Url"), I18n.T("Prefs.Col.Id"), I18n.T("Prefs.Col.Icon")]]
        field := (engine, key) => engine.Has(key) ? engine[key] : ""
        for engine in engines
            if (engine is Map)
                rows.Push([field(engine, "Title"), field(engine, "Keyword"), field(engine, "Url"), field(engine, "Id"), field(engine, "Icon")])
        return rows
    }

    ; a first column "Name" and a third column "URL" (in any interface language) make it a header
    static IsHeaderRow(row) => DelimitedText.IsHeader(row, Map(1, "|name|title|名称|名稱|名前|标题|標題|" StrLower(I18n.T("Prefs.Col.Title")) "|"
        , 3, "|url|address|网址|網址|アドレス|" StrLower(I18n.T("Prefs.Col.Url")) "|"))

    ; F3 / right-click "Edit" in the results: edit that search engine
    static EditItem(item) {
        engine := item.Source
        if !IsObject(engine)
            return false
        edited := WebSearchProvider.Edit(ItemEditor.Owner(), I18n.T("Prefs.Page.WebSearch"), engine, WebSearchProvider.Engines(), engine)
        if !IsObject(edited)
            return false
        for key, value in edited
            engine[key] := value
        return AppSettings.Save()
    }

    static DeleteItem(item) {
        engines := WebSearchProvider.Engines()
        for index, engine in engines {
            if (ObjPtr(engine) = ObjPtr(item.Source)) {
                engines.RemoveAt(index)
                return AppSettings.Save()
            }
        }
        return false
    }

    static Fallbacks(query) {
        results := []
        for id in AppSettings.Feature("WebSearch")["Fallbacks"] {
            if (id = "files") {
                if ProviderRegistry.IsEnabled(FileSearchProvider)
                    results.Push(FileSearchProvider.FallbackItem(query.Text))
                continue
            }
            for engine in WebSearchProvider.Engines() {
                if (engine is Map && engine.Has("Id") && engine["Id"] = id) {
                    results.Push(WebSearchProvider.ItemFor(engine, query.Text))
                    break
                }
            }
        }
        return results
    }
}
