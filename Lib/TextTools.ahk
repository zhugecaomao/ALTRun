;===============================================================================
; TextTools.ahk - text conversions (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Pure functions: take text, return the converted text, never touch the clipboard. Lines are split at `n / `r`n
; and joined with `r`n.
;
; Usage: TextTools.SortLines(text) / TextTools.DedupeLines(text) / ...
;===============================================================================

class TextTools {
    static Upper(text)     => StrUpper(text)
    static Lower(text)     => StrLower(text)
    static TitleCase(text) => StrTitle(text)

    static Reverse(text) {
        out := "", i := 1
        while (i <= StrLen(text)) {
            char := TextTools.CharAt(text, i)                               ; an emoji stays one character, not two swapped halves
            out := char . out, i += StrLen(char)
        }
        return out
    }

    ; The character at UTF-16 position i: both halves of a surrogate pair (an emoji, a CJK Extension B character) together. Loop Parse and
    ; SubStr count UTF-16 units and split such a pair, and a lone half makes RegExMatch throw (PCRE error -10, #653)
    static CharAt(text, i) {
        high := Ord(SubStr(text, i, 1))
        if (high >= 0xD800 && high <= 0xDBFF) {
            low := Ord(SubStr(text, i + 1, 1))
            if (low >= 0xDC00 && low <= 0xDFFF)
                return SubStr(text, i, 2)
        }
        return SubStr(text, i, 1)
    }

    ; True for half of a surrogate pair standing alone (cut off, or so in the data): not a character RegExMatch accepts
    static IsLoneSurrogate(char) => StrLen(char) = 1 && Ord(char) >= 0xD800 && Ord(char) <= 0xDFFF

    ; AutoHotkey's RegExMatch / RegExReplace throw (PCRE error -10) when the text STARTS with half a surrogate pair standing alone or
    ; ENDS with a first half (an emoji cut in two: in a file name, a window title, the clipboard, a SubStr), wherever the match starts;
    ; in between is fine. (v2.0.32 also threw on ，（Ａ first / 﨑 last, U+F800-U+FFFF: a typo fixed in v2.0.33, #653.)
    ; Match / Replace put U+0001 at such an end and take it out of the result: the same result as RegExMatch / RegExReplace for patterns
    ; that treat U+0001 like that half (".*", "\S+", "[^,]+", ...) or don't look at the very start / end. Match: m is then a
    ; TextTools.MatchInfo (m[n], m.Pos(n), m.Len(n), m.Count, m.Name(n), named groups) without U+0001
    static RegExUnsafe(text) => TextTools._UnsafeStart(text) || TextTools._UnsafeEnd(text)
    static _UnsafeStart(text) => (cp := Ord(text)) >= 0xD800 && cp <= 0xDFFF                     ; Ord: a whole pair is one code point
    static _UnsafeEnd(text) => (u := Ord(SubStr(text, -1))) >= 0xD800 && u <= 0xDBFF

    ; Match on a long text (the built-in file index's names in one text, a megabyte or more), taken by reference: passing a string copies
    ; it, and Match passes it on several times, which made each call over 20,000 names take milliseconds. The same results as Match
    static MatchLong(&text, pattern, &m := "", start := 1) {
        if (((cp := Ord(text)) >= 0xD800 && cp <= 0xDFFF) || ((u := Ord(SubStr(text, -1))) >= 0xD800 && u <= 0xDBFF))
            return TextTools.Match(text, pattern, &m, start)               ; (as _UnsafeStart / _UnsafeEnd, without copying the text)
        try
            return RegExMatch(text, pattern, &m, start)
        return TextTools.Match(text, pattern, &m, start)                   ; it threw: Match handles that
    }

    static Match(text, pattern, &m := "", start := 1) {
        try
            return TextTools._Match(text, pattern, &m, start)
        catch as e
            if !(masked := TextTools._LoneMasked(e, text, pattern))
                throw e
        inner := ""
        found := TextTools._Match(masked.Text, pattern, &inner, start)
        m := found ? TextTools.UnmaskedInfo(inner, masked.Originals) : inner
        return found
    }

    ; A search that starts on half a surrogate pair standing alone (right after a match, at StartingPos) throws PCRE error -11 on every
    ; AutoHotkey version. Match / Replace then search again with each lone half swapped for the private-use character at the same
    ; offset (U+D800-U+DFFF -> U+E000-U+E7FF: one UTF-16 unit each, so positions stay) and swap it back in the result; not when the
    ; text, pattern or replacement already holds one of those (the error is thrown as before). Returns {Text, Originals} or ""
    static _LoneMasked(e, text, others) {
        if (e.Extra != -11)
            return ""
        originals := Map(), out := "", from := 1, i := 1, length := StrLen(text)
        while (i <= length) {
            u := Ord(SubStr(text, i, 1))
            if (u >= 0xD800 && u <= 0xDBFF && i < length && (low := Ord(SubStr(text, i + 1, 1))) >= 0xDC00 && low <= 0xDFFF) {
                i += 2                                                      ; a whole pair: left as it is
                continue
            }
            if (u >= 0xD800 && u <= 0xDFFF)
                out .= SubStr(text, from, i - from) (mask := Chr(u - 0xD800 + 0xE000)), from := i + 1, originals[mask] := Chr(u)
            i++
        }
        if !originals.Count
            return ""
        for mask in originals
            if InStr(text others, mask, true)
                return ""
        return {Text: out SubStr(text, from), Originals: originals}
    }

    static _Unmask(str, originals) {
        for mask, original in originals
            str := StrReplace(str, mask, original, true)
        return str
    }

    ; The match of the masked text (_LoneMasked): the same positions, the values with the lone halves back
    class UnmaskedInfo {
        __New(inner, originals) => (this._inner := inner, this._originals := originals)
        Pos(n := 0) => this._inner.Pos(n)
        Len(n := 0) => this._inner.Len(n)
        Name(n) => this._inner.Name(n)
        Count => this._inner.Count
        Mark => this._inner.Mark
        __Item[n := 0] => TextTools._Unmask(this._inner[n], this._originals)
        __Get(name, params) => TextTools._Unmask(this._inner[name], this._originals)
    }

    static _Match(text, pattern, &m, start) {
        if !TextTools.RegExUnsafe(text)
            return RegExMatch(text, pattern, &m, start)
        before := TextTools._UnsafeStart(text) ? 1 : 0
        padded := (before ? Chr(1) : "") text (TextTools._UnsafeEnd(text) ? Chr(1) : "")
        if !RegExMatch(padded, pattern, &found, start + before * (start > 1))
            return 0
        m := TextTools.MatchInfo(found, before, StrLen(text))
        return m.Pos(0)
    }

    ; A RegExMatchInfo of the text with U+0001 added (Match): positions and values of the text itself
    class MatchInfo {
        __New(found, before, length) => (this._found := found, this._before := before, this._length := length)
        Pos(n := 0) => (this._found.Len(n) = 0 && this._found.Pos(n) = 0) ? 0 : Min(Max(this._found.Pos(n) - this._before, 1), this._length + 1)
        Len(n := 0) => StrLen(this._Value(n))
        _Value(n := 0) {
            start := this._found.Pos(n) - this._before, last := start + this._found.Len(n) - 1   ; in the text: 0 or length + 1 = U+0001
            return (this._found.Len(n) = 0) ? "" : SubStr(this._found[n], (start < 1) ? 2 : 1, Min(last, this._length) - Max(start, 1) + 1)
        }
        Name(n) => this._found.Name(n)
        Count => this._found.Count
        Mark => this._found.Mark
        __Item[n := 0] => this._Value(n)
        __Get(name, params) => this._Value(name)
    }

    static Replace(text, pattern, replacement := "") {
        try
            return TextTools._Replace(text, pattern, replacement)
        catch as e
            if !(masked := TextTools._LoneMasked(e, text, pattern replacement))
                throw e
        return TextTools._Unmask(TextTools._Replace(masked.Text, pattern, replacement), masked.Originals)
    }

    static _Replace(text, pattern, replacement) {
        if !TextTools.RegExUnsafe(text)
            return RegExReplace(text, pattern, replacement)
        before := TextTools._UnsafeStart(text), after := TextTools._UnsafeEnd(text)
        out := RegExReplace((before ? Chr(1) : "") text (after ? Chr(1) : ""), pattern, replacement)
        if (before && SubStr(out, 1, 1) = Chr(1))                           ; still there: not part of a match
            out := SubStr(out, 2)
        if (after && SubStr(out, -1) = Chr(1))
            out := SubStr(out, 1, -1)
        return out
    }

    ; The first count UTF-16 units of text, one fewer when the last would be the first half of a surrogate pair (for "..." previews)
    static Head(text, count) {
        head := SubStr(text, 1, count), last := Ord(SubStr(head, -1))
        return (StrLen(head) = count && last >= 0xD800 && last <= 0xDBFF) ? SubStr(head, 1, count - 1) : head
    }

    static Lines(text) => StrSplit(text, "`n", "`r")

    ; "" when pattern is a valid regular expression (or empty), otherwise the error, e.g. "Compile error 14 at offset 4: missing )"
    static RegexError(pattern) {
        try RegExMatch("", pattern)
        catch as e
            return e.Message
        return ""
    }

    ; Pure function: an error's text for the log without the paths in it: the name of a screenshot can have a window's title in it. A path goes
    ; on to the first character it can't have, so what follows it can go too
    static WithoutPaths(text) => TextTools.Replace(text, 'i)(?<![a-z])[a-z]:[\\/][^:*?"<>|\r\n]*|\\\\[^:*?"<>|\r\n]+', "(path)")

    ; Pure function: the name of a screenshot (also the example in Preferences): {window}, {size}, {date}, {time}, and dates and times as in
    ; {yyyy-MM-dd} filled in; anything else in braces stays as it is. What a file name can't have becomes "-"; time: YYYYMMDDHH24MISS, "" = now
    static FileName(pattern, window := "", size := "", time := "") {
        name := "", pos := 1
        while TextTools.Match(pattern, "\{([^{}]*)\}", &m, pos) {
            name .= SubStr(pattern, pos, m.Pos - pos), pos := m.Pos + m.Len
            name .= (m[1] = "window") ? SubStr(window, 1, 60) : (m[1] = "size") ? size : (m[1] = "date") ? FormatTime(time, "yyyy-MM-dd") : (m[1] = "time") ? FormatTime(time, "HH-mm-ss") : TextTools.Match(m[1], "^[yMdHhmst\W_]*[yMdHhmst][yMdHhmst\W_]*$") ? FormatTime(time, m[1]) : m[0]
        }
        name := Trim(TextTools.Replace(name SubStr(pattern, pos), '[\\/:*?"<>|\x00-\x1f]+', "-"), " .-_")
        return (name = "") ? "Screenshot" : RTrim(SubStr(name, 1, 150), " .")
    }

    ; One item per line: trimmed, blank lines dropped (the lists edited in Preferences)
    static SplitLines(text) {
        items := []
        for line in StrSplit(text, "`n", "`r")
            if ((line := Trim(line)) != "")
                items.Push(line)
        return items
    }

    static Join(lines) => TextTools.JoinList(lines, "`r`n")

    ; Comma-separated items (a one-line list in Preferences, an old settings value): trimmed, blanks dropped;
    ; numeric: numbers become numbers ("10, 12" -> [10, 12])
    static SplitList(text, numeric := false) {
        items := []
        for item in StrSplit(text, ",")
            if ((item := Trim(item)) != "")
                items.Push((numeric && IsNumber(item)) ? item + 0 : item)
        return items
    }

    ; The items joined with separator (default ", "); a value that isn't an array is returned as it is
    static JoinList(items, separator := ", ") {
        if !(items is Array)
            return items
        out := ""
        for index, item in items
            out .= (index = 1 ? "" : separator) item
        return out
    }

    static SortLines(text, descending := false) {
        return TextTools.Join(TextTools.Lines(Sort(StrReplace(text, "`r`n", "`n"), descending ? "R" : "")))
    }

    ; Trims spaces / Tabs at both ends of each line; blank lines stay
    static TrimLines(text) {
        trimmed := []
        for line in TextTools.Lines(text)
            trimmed.Push(Trim(line, " `t"))
        return TextTools.Join(trimmed)
    }

    static RemoveBlankLines(text) {
        kept := []
        for line in TextTools.Lines(text)
            if (Trim(line) != "")
                kept.Push(line)
        return TextTools.Join(kept)
    }

    ; Removes duplicates keeping the order (Sort's U option would also re-sort)
    static DedupeLines(text) {
        seen := Map(), kept := []
        for line in TextTools.Lines(text) {
            if seen.Has(line)
                continue
            seen[line] := true
            kept.Push(line)
        }
        return TextTools.Join(kept)
    }
}
