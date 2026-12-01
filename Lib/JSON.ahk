;===============================================================================
; JSON.ahk - a minimal JSON reader / writer (AutoHotkey v2)
;-------------------------------------------------------------------------------
; object -> Map, array -> Array, true / false -> 1 / 0, null -> ""
; Stringify writes an indented, readable form, so the settings can be edited in Notepad.
;
; Usage:
;   data := JSON.Parse(FileRead("x.json", "UTF-8"))
;   text := JSON.Stringify(data)
;   JSON.WriteFile("x.json", data)      writes a temporary file first and then replaces the file; UTF-8 without BOM
;   JSON.Join(parts, sep)               joins already serialized parts (fast for large texts)
;===============================================================================

#Include %A_LineFile%\..\SafeFile.ahk                                          ; JSON.WriteFile: included here so a script needs only JSON.ahk
#Include %A_LineFile%\..\TextTools.ahk                                         ; TextTools.Match: strings starting or ending with half an emoji (#675)

class JSON {

    ;--- Parsing -----------------------------------------------------------------
    static Parse(text) {
        pos := 1
        value := JSON._Value(&text, &pos)
        JSON._Space(&text, &pos)
        return value
    }

    ;--- Serializing -------------------------------------------------------------
    ; obj    : Map / Array / string / number
    ; indent : current indent level (for recursion; callers leave it out)
    static Stringify(obj, indent := 0) {
        pad    := JSON._Pad(indent)
        padIn  := JSON._Pad(indent + 1)

        if (obj is Map) {
            if (obj.Count = 0)
                return "{}"
            parts := []
            for key, val in obj
                parts.Push(padIn '"' JSON.Escape(key) '": ' JSON.Stringify(val, indent + 1))
            return "{`r`n" JSON.Join(parts, ",`r`n") "`r`n" pad "}"
        }

        if (obj is Array) {
            if (obj.Length = 0)
                return "[]"
            parts := []
            for val in obj
                parts.Push(padIn JSON.Stringify(val, indent + 1))
            return "[`r`n" JSON.Join(parts, ",`r`n") "`r`n" pad "]"
        }

        ; integers / floats as they are; everything else as a string
        if (obj is Integer || obj is Float)
            return obj ""

        return '"' JSON.Escape(obj "") '"'
    }

    ;--- Writing files -----------------------------------------------------------
    ; UTF-8 without BOM (JSON standard RFC 8259), written safely: see Lib\SafeFile.ahk
    static WriteFile(file, data, indent := 0) => SafeFile.WriteText(file, JSON.Stringify(data, indent))

    ;--- String escaping ---------------------------------------------------------
    static Escape(str) {
        str := StrReplace(str, "\", "\\")
        str := StrReplace(str, '"', '\"')
        str := StrReplace(str, "`r", "\r")
        str := StrReplace(str, "`n", "\n")
        str := StrReplace(str, "`t", "\t")
        if TextTools.Match(str, "[\x00-\x1F]") {                                ; other control characters (rare, e.g. ESC copied from a terminal): \u00XX
            out := ""
            Loop Parse, str
                out .= (Ord(A_LoopField) < 32) ? Format("\u{:04X}", Ord(A_LoopField)) : A_LoopField
            str := out
        }
        return str
    }

    ;=== Internals ===============================================================

    static _Pad(level) {
        pad := ""
        Loop level
            pad .= "  "
        return pad
    }

    ; parts joined with sep between them. The whole size is reserved first: a string appended to piece by piece is enlarged (and
    ; copied) again and again, which grows faster than its size (10,000 pieces, 6.9 MB: 358 ms; reserved first: 7 ms, in Wine)
    static Join(parts, sep) {
        size := 0
        for p in parts
            size += StrLen(p) + StrLen(sep)
        out := ""
        VarSetStrCapacity(&out, size)
        for i, p in parts
            out .= (i = 1 ? "" : sep) p
        return out
    }

    ; The whole text is always passed by reference (&text) to the internal functions: AutoHotkey copies a string passed by value,
    ; so each value read would copy the whole file, and the total time grew with the square of its size (9 s for 6,000 paths, minutes for 30,000).
    ; Reading also moves along with InStr / SubStr only, never running a regex over the whole text.

    ; skip white space (space, Tab, CR, LF)
    static _Space(&text, &pos) {
        while ((ch := Ord(SubStr(text, pos, 1))) = 32 || ch = 9 || ch = 13 || ch = 10)
            pos++
    }

    static _Value(&text, &pos) {
        JSON._Space(&text, &pos)
        ch := SubStr(text, pos, 1)

        switch ch, true {
            case "{" : return JSON._Object(&text, &pos)
            case "[" : return JSON._Array(&text, &pos)
            case '"' : return JSON._String(&text, &pos)
        }
        if (SubStr(text, pos, 4) = "true") {
            pos += 4
            return 1
        }
        if (SubStr(text, pos, 5) = "false") {
            pos += 5
            return 0
        }
        if (SubStr(text, pos, 4) = "null") {
            pos += 4
            return ""
        }
        stop := pos                                 ; numbers: take the run of number characters first, then check only that short piece with a regex
        while ((c := SubStr(text, stop, 1)) != "" && InStr("0123456789+-.eE", c, true))
            stop++
        numText := SubStr(text, pos, stop - pos)
        if (numText != "" && TextTools.Match(numText, "^-?\d+(\.\d+)?([eE][-+]?\d+)?$")) {
            pos := stop
            return numText + 0
        }
        JSON._Fail(&text, pos, "unexpected character")
    }

    ; A parse error at character pos: the message names the line and column; Extra is the line (the settings / theme notices show it)
    static _Fail(&text, pos, problem) {
        before := SubStr(text, 1, pos - 1)
        StrReplace(before, "`n", , , &breaks)
        column := pos - InStr(before, "`n", , -1)
        throw Error(Format("JSON: line {1}, column {2}: {3}", breaks + 1, column, problem), "JSON.Parse", breaks + 1)
    }

    static _Object(&text, &pos) {
        obj := Map()
        pos++                                       ; skip {
        JSON._Space(&text, &pos)
        if (SubStr(text, pos, 1) = "}") {
            pos++
            return obj
        }
        loop {
            JSON._Space(&text, &pos)
            if (SubStr(text, pos, 1) != '"')
                JSON._Fail(&text, pos, "a key in quotes expected")
            key := JSON._String(&text, &pos)
            JSON._Space(&text, &pos)
            if (SubStr(text, pos, 1) != ":")
                JSON._Fail(&text, pos, "':' expected")
            pos++
            obj[key] := JSON._Value(&text, &pos)
            JSON._Space(&text, &pos)
            ch := SubStr(text, pos, 1)
            pos++
            if (ch = ",")
                continue
            if (ch = "}")
                return obj
            JSON._Fail(&text, pos - 1, "',' or '}' expected")
        }
    }

    static _Array(&text, &pos) {
        items := Array()
        pos++                                       ; skip [
        JSON._Space(&text, &pos)
        if (SubStr(text, pos, 1) = "]") {
            pos++
            return items
        }
        loop {
            items.Push(JSON._Value(&text, &pos))
            JSON._Space(&text, &pos)
            ch := SubStr(text, pos, 1)
            pos++
            if (ch = ",")
                continue
            if (ch = "]")
                return items
            JSON._Fail(&text, pos - 1, "',' or ']' expected")
        }
    }

    ; pos is at the opening quote: InStr finds the next quote; one after an odd number of backslashes is escaped, so look further
    static _String(&text, &pos) {
        from := pos + 1
        loop {
            quote := InStr(text, '"', true, from)
            if !quote
                JSON._Fail(&text, pos, "the string isn't closed")
            back := quote - 1
            while (SubStr(text, back, 1) = "\")
                back--
            if Mod(quote - 1 - back, 2) = 0         ; an even number of backslashes: this quote is the end
                break
            from := quote + 1
        }
        raw := SubStr(text, pos + 1, quote - pos - 1)
        pos := quote + 1
        return JSON._Unescape(raw)
    }

    ; joined piece by piece between backslashes (not character by character)
    static _Unescape(str) {
        if !InStr(str, "\")                        ; no escapes: return it as it is
            return str
        out := "", i := 1
        while (j := InStr(str, "\", true, i)) {
            out .= SubStr(str, i, j - i)
            esc := SubStr(str, j + 1, 1)
            switch esc, true {
                case '"': out .= '"'
                case "\": out .= "\"
                case "/": out .= "/"
                case "b": out .= Chr(8)
                case "f": out .= Chr(12)
                case "n": out .= "`n"
                case "r": out .= "`r"
                case "t": out .= "`t"
                case "u":
                    out .= Chr("0x" SubStr(str, j + 2, 4))
                    j += 4
                default : out .= esc
            }
            i := j + 2
        }
        return out SubStr(str, i)
    }
}
