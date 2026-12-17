;===============================================================================
; SearchQuery.ahk - parses the text in the search box (AutoHotkey v2)
;-------------------------------------------------------------------------------
; "g hello world" -> Keyword = "g", Rest = "hello world", HasRest = true
; "clip "         -> Keyword = "clip", Rest = "", HasRest = true   (a space after the keyword)
; "notepad"       -> Keyword = "notepad", Rest = "", HasRest = false
;
; Usage:
;   q := SearchQuery("g hello")
;   if q.MatchKeyword(["g", "google"], &term)   ; term = "hello"
;   SearchQuery("scrip").StartsKeyword(["script"], &keyword)   ; true, keyword = "script" (a keyword not typed in full yet)
;   SearchQuery.Keywords("g, ㅎ, google")        ["g", "ㅎ", "google"] (the keyword field can hold several, separated by commas)
;   SearchQuery.FillPlaceholder("x/?q={query|a}", "b")   "x/?q=b" (the {query} rules shared by web searches and custom commands)
;===============================================================================

class SearchQuery {
    __New(raw) {
        this.Raw  := raw
        this.Text := Trim(raw)
        leading := LTrim(raw)                                               ; keep a trailing space: "clip " means keyword mode has started
        spacePos := InStr(leading, " ")
        this.Keyword := StrLower(spacePos ? SubStr(leading, 1, spacePos - 1) : this.Text)
        this.Rest    := spacePos ? Trim(SubStr(leading, spacePos + 1)) : ""
        this.HasRest := spacePos > 0
    }

    ; true when the first word is one of keywords (case-insensitive); the text after it goes into term, the matched keyword into matched
    MatchKeyword(keywords, &term, &matched := "") {
        term := "", matched := ""
        for keyword in keywords {
            if (keyword != "" && this.Keyword = keyword) {
                term := this.Rest, matched := keyword
                return true
            }
        }
        return false
    }

    ; true when the text (one word, at least PrefixMin letters, no space yet) is the start of a longer keyword, put into keyword
    static PrefixMin := 3
    StartsKeyword(keywords, &keyword) {
        keyword := ""
        length := StrLen(this.Text)
        if (this.HasRest || length < SearchQuery.PrefixMin)
            return false
        for candidate in keywords {
            if (StrLen(candidate) > length && SubStr(candidate, 1, length) = this.Text) {
                keyword := StrLower(candidate)
                return true
            }
        }
        return false
    }

    ; The keyword field of web searches, custom commands and snippets can hold several, separated by commas (half- or full-width), e.g. "g, ㅎ, google"
    ; (works whichever keyboard is active, Chinese / English / Korean). Split, trimmed, empty ones dropped. Cached per text (used on every key press): don't change the result
    static Keywords(text) {
        static cache := Map()
        text := text ""
        if !cache.Has(text) {
            cache[text] := TextTools.SplitList(StrReplace(text, "，", ","))   ; a full-width comma separates too
        }
        return cache[text]
    }

    ;---------------------------------------------------------------------------
    ; {query} placeholders: one set of rules for web search URLs and custom commands (target / arguments)
    ;   {query}           the text typed after "keyword " (or the selection); nothing typed yet: wait for it (Enter completes "keyword ")
    ;   {query|default}   nothing typed after "keyword ": use the default; {query|clipboard} (any case): the text on the clipboard
    ;   {query|}          an empty default: run with nothing in its place
    ; Any case. All placeholders in a text get the same text; the first default written counts. The default ends at the first }
    ;---------------------------------------------------------------------------
    static PlaceholderPattern := "i)\{query(?:\|[^}]*)?\}"

    static HasPlaceholder(text) => TextTools.Match(text, SearchQuery.PlaceholderPattern) > 0

    ; true when text has a {query|...}, its default put into value ("" for {query|}); false when there is only {query} or none
    static PlaceholderDefault(text, &value := "") {
        value := ""
        if !TextTools.Match(text, "i)\{query\|([^}]*)\}", &m)
            return false
        value := m[1]
        return true
    }

    static IsClipboardDefault(value) => (value = "clipboard")

    ; every {query} / {query|...} replaced by term, as given (encode it first for URLs)
    static FillPlaceholder(text, term) => TextTools.Replace(text, SearchQuery.PlaceholderPattern, StrReplace(term, "$", "$$"))

    ;---------------------------------------------------------------------------
    ; {query1} ... {query9}: numbered placeholders, custom commands only (not web searches, whose URLs only ever had {query}). Not {1} {2}:
    ; command lines already use those as text (PowerShell's '{0} {1}' -f a, b; a regex's \d{1}), and they would change meaning.
    ;   {queryN}          word N of the text (SplitTerm); the highest N written takes the rest of the text
    ;   {queryN|default}  that word is missing or typed as "": use the default (plain text: "clipboard" is the word, not the clipboard)
    ; {query} still gets the whole text. All of them are filled in one pass (FillAll), so typed text that looks like a placeholder stays
    ;---------------------------------------------------------------------------
    static NumberedPattern := "i)\{query([1-9])(?:\|[^}]*)?\}"

    static HasNumbered(text) => TextTools.Match(text, SearchQuery.NumberedPattern) > 0

    ; The highest N of the {queryN} in text, 0 when there is none
    static NumberedCount(text) {
        count := 0, pos := 1
        while (found := TextTools.Match(text, SearchQuery.NumberedPattern, &m, pos))
            count := Max(count, Integer(m[1])), pos := found + m.Len
        return count
    }

    ; term split into count parts at spaces (or tabs). "a b" in double quotes is one part, without the quotes ("" is an empty part, to
    ; leave a word to its default); the last part is the rest as typed, only losing the quotes when it is one quoted piece. Fewer words
    ; than count: the parts after them are ""
    static SplitTerm(term, count) {
        parts := [], rest := Trim(term, " `t")
        Loop count {
            if (A_Index = count) {
                parts.Push(TextTools.Match(rest, '^"([^"]*)"$', &m) ? m[1] : rest)
                break
            }
            if !TextTools.Match(rest, '^"([^"]*)"(?:[ \t]+|$)', &m)          ; an unclosed quote is part of the word
                TextTools.Match(rest, "^([^ \t]*)[ \t]*", &m)
            parts.Push(m[1]), rest := SubStr(rest, m.Len + 1)
        }
        return parts
    }

    ; text with every {query} / {query|...} replaced by term (its default already applied by the caller) and every {queryN} /
    ; {queryN|default} by parts[N], or its default when that part is ""; encode (a function, e.g. for URLs) is applied to each value
    ; put in. missing: true when a {queryN} without a default got nothing
    static FillAll(text, term, parts, encode := "", &missing := false) {
        out := "", pos := 1, missing := false
        while (found := TextTools.Match(text, "i)\{query([1-9]?)(\|[^}]*)?\}", &m, pos)) {
            value := term
            if (m[1] != "") {
                value := (Integer(m[1]) <= parts.Length) ? parts[Integer(m[1])] : ""
                if (value = "" && m[2] != "")
                    value := SubStr(m[2], 2)
                else if (value = "")
                    missing := true
            }
            out .= SubStr(text, pos, found - pos) (IsObject(encode) ? encode.Call(value) : value)
            pos := found + m.Len
        }
        return out SubStr(text, pos)
    }

    ; {query|...} written as {query}: for code that looks at where {query} is in a command line (SelectionActions)
    static PlainPlaceholder(text) => TextTools.Replace(text, "i)\{query\|[^}]*\}", "{query}")

    ; true when it starts with prefix (no space needed after the prefix, e.g. ">dir" or "'report")
    MatchPrefix(prefix, &term) {
        term := ""
        if (prefix = "" || SubStr(this.Text, 1, StrLen(prefix)) != prefix)
            return false
        term := Trim(SubStr(this.Text, StrLen(prefix) + 1))
        return true
    }
}
