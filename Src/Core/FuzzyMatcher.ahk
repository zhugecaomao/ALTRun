;===============================================================================
; FuzzyMatcher.ahk - match scoring for search (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Returns 0 (no match) ~ 100 (identical), following Alfred:
;   100  identical                     "notepad"  -> Notepad
;    90  same start                    "note"     -> Notepad
;    80  start of a word               "code"     -> Visual Studio Code
;    75  word initials                 "vsc"      -> Visual Studio Code
;    60  contains (higher nearer the start)  "pad"      -> Notepad
;    45  several words all match       "st co"    -> Visual Studio Code
;    30  letters in order (at least 3, same first letter)  "ntpd" -> Notepad
; Within a tier, shorter text scores higher (more exact). All case-insensitive.
; A pinyin key (PinyinKey) scores the pinyin initials of a Chinese text the same way ("jsb" -> 记事本), and when they don't match, full
; pinyin (#667, Pinyin.Spell): each character by a whole reading or its first letters, spaces left out ("jishiben", "jsben", "ji shi"):
;   100  from the first character to the last           90  from the first character     60  from a later one (lower further in)
;
; Performance: thousands of candidates are scored on each key press, so each candidate's SearchKey (lower case,
; word boundaries, initials) is computed in advance and scoring is just a few InStr calls, no regex. Candidates that don't match (most of them)
; are usually ruled out after two InStr calls, or by one bit test: the characters of the candidates are kept as bits too (Mask), and a
; character of the input that a candidate doesn't have rules it out before any InStr.
;
; Usage:
;   key := FuzzyMatcher.Key("Visual Studio Code")          build once per candidate and cache it
;   FuzzyMatcher.ScoreKey("vsc", key)                      needle must already be lower case
;   FuzzyMatcher.PinyinKey("微信")                          the pinyin key of a Chinese text ("" without one): initials and full pinyin
;   FuzzyMatcher.BestKey("wx", [titleKey, pinyinKey])      the best score of several ("weixin", "wxin" too)
;   FuzzyMatcher.Score("vsc", "Visual Studio Code")        one-off scoring (builds the key itself)
;   FuzzyMatcher.TopIndexes(scores, limit)                 scores -> the indexes of the limit best
;   FuzzyMatcher.MatchRanges("vsc", "Visual Studio Code")  the positions to highlight -> [[1, 1], [8, 1], [15, 1]]
;===============================================================================

class FuzzyMatcher {

    static Score(needle, text) {
        needle := StrLower(Trim(needle))
        if (needle = "")
            return 1
        return FuzzyMatcher.ScoreKey(needle, FuzzyMatcher.Key(text, false))
    }

    static Best(needle, candidates) {
        needle := StrLower(Trim(needle))
        best := 0
        for text in candidates {
            if (text = "")
                continue
            score := (needle = "") ? 1 : FuzzyMatcher.ScoreKey(needle, FuzzyMatcher.Key(text, false))
            if (score > best)
                best := score
        }
        return best
    }

    ; Precomputed candidate text: Lower = the text in lower case, Words = " " + the lower-case text with only spaces between words,
    ; Initials = the initials of the words (camel case counts as words), Mask = the letters and digits it has (see Mask). A key that is
    ; used once only (Score, Best) is made with bits = false: working out its bits would cost more than the matching they save, and
    ; Mask = -1 (all of them) never drops a match
    static Key(text, bits := true) {
        lower := StrLower(text)
        words := " " TextTools.Replace(lower, "[\s\-_.\\/()\[\]]+", " ")
        return {Lower: lower, Words: words, Initials: FuzzyMatcher.Initials(text), Length: StrLen(lower)
              , Mask: bits ? FuzzyMatcher.Mask(lower) : -1}
    }

    ; The letters and digits of a text as bits: a-z take 0-25 (in either case), 0-9 take 26-35. Every way of matching needs each character of
    ; the input to be in the text (the word initials too: they are letters of it), so one bit test drops most candidates before any matching.
    ; A character of another script has no bit, and an ASCII character of the input can never be such a character, so leaving them out drops no
    ; match. 36 bits: an int64 holds them all
    static Mask(text) {
        bits := 0
        Loop Parse text {                                                   ; each character, without making a list of them
            code := Ord(A_LoopField)
            if (code >= 0x41 && code <= 0x5A)
                code += 0x20                                                  ; A-Z count as a-z
            if (code >= 0x61 && code <= 0x7A)
                bits |= 1 << (code - 0x61)
            else if (code >= 0x30 && code <= 0x39)
                bits |= 1 << (code - 0x30 + 26)
        }
        return bits
    }

    ; The bits the input needs, worked out once per search (it changes only when a key is pressed): 0 for an input with a character of another
    ; script (Chinese), whose text may well match by pinyin: then nothing is dropped
    static _bitsFor := "", _bits := 0
    static NeedleBits(needle) {
        if !(needle == FuzzyMatcher._bitsFor)
            FuzzyMatcher._bits := TextTools.Match(needle, "[^\x{00}-\x{ff}]") ? 0 : FuzzyMatcher.Mask(needle)
            , FuzzyMatcher._bitsFor := needle
        return FuzzyMatcher._bits
    }

    ; The key for matching a text by pinyin: the initials ("微信" -> "wx", scored like any text) and the text spelled in full pinyin
    ; (Spelled, Firsts, Chars; see Pinyin.Spell), used when the initials don't match. "" when the text has no Chinese character
    static PinyinKey(text) {
        initials := Pinyin.Initials(text)
        if (initials == text)                                               ; nothing Chinese in it
            return ""
        key := FuzzyMatcher.Key(initials)
        if IsObject(spelled := Pinyin.Spell(text))
            key.Spelled := spelled.Text, key.Firsts := spelled.Firsts, key.Chars := spelled.Count
            , key.Mask |= FuzzyMatcher.Mask(spelled.Text)                    ; full pinyin matches letters the initials may not have ("weixin")
        return key
    }

    static BestKey(needle, keys) {
        best := 0
        for key in keys {
            if !IsObject(key)
                continue
            score := FuzzyMatcher.ScoreKey(needle, key)
            if (score > best)
                best := score
        }
        return best
    }

    ; needle: already trimmed and lower case
    static ScoreKey(needle, key) {
        if (FuzzyMatcher.NeedleBits(needle) & ~key.Mask)                    ; a character of the input the text doesn't have: no match
            return 0
        score := FuzzyMatcher._ScoreText(needle, key)
        if ((!score || InStr(needle, " ")) && key.HasOwnProp("Spelled")) { ; with spaces: "wei xin" as several words scores about 45, as full pinyin 100
            score := Max(score, FuzzyMatcher.FullPinyinScore(needle, key))
            if (!score && InStr(needle, " "))                               ; neither: each word by its initials or full pinyin, anywhere
                score := FuzzyMatcher._PinyinWordsScore(needle, key)
        }
        return score
    }

    ; Several words, each found by the pinyin initials or by full pinyin anywhere in the text, as "st co" finds Visual Studio Code:
    ; "zj jia" -> 中交路建 (zj the initials of 中交, jia the start of jiao / jian). Scored like several words in _ScoreText
    static _wordsFor := "", _words := []
    static _PinyinWordsScore(needle, key) {
        if !(needle == FuzzyMatcher._wordsFor) {                           ; the words of the input, split once per search, not per item
            FuzzyMatcher._words := []
            for token in StrSplit(needle, " ")
                if (token != "")
                    FuzzyMatcher._words.Push(token)
            FuzzyMatcher._wordsFor := needle
        }
        for token in FuzzyMatcher._words                                    ; a quick no for most items: each word must start like one of
            if !InStr(key.Firsts, SubStr(token, 1, 1), true)                ; the characters (initials and full pinyin both do)
                return 0
        total := 0, count := 0
        for token in FuzzyMatcher._words {
            tokenScore := FuzzyMatcher._ScoreText(token, key)
            if (tokenScore <= 1)
                tokenScore := FuzzyMatcher.FullPinyinScore(token, key)
            if (tokenScore <= 1)
                return 0
            total += tokenScore, count++
        }
        return count ? Min(total / count, 90) * 0.5 : 0
    }

    ; Full pinyin of a pinyin key (PinyinKey): 100 the whole text, 90 from its first character, 60 from a later one (less the further
    ; in); shorter texts higher, as in _ScoreText. 0 when it doesn't match or the input isn't for full pinyin (Pinyin.Pattern)
    static FullPinyinScore(needle, key) {
        if (!InStr(key.Firsts, SubStr(needle, 1, 1), true) || (pattern := Pinyin.Pattern(needle)) = "")   ; the cheap check first
            return 0
        for letter in Pinyin.PatternLetters                                 ; a quick no for most texts: a letter none of its readings has
            if !InStr(key.Spelled, letter, true)
                return 0
        return FuzzyMatcher.SpelledScore(Pinyin.MatchSpelled(pattern, key.Spelled), key.Chars)
    }

    ; The score of a full pinyin match (Pinyin.MatchSpelled) in a text of chars characters (0 for none)
    static SpelledScore(match, chars) {
        if !IsObject(match)
            return 0
        if match.Whole
            return 100
        lengthPenalty := Min(Max(chars - match.Count, 0), 40) * 0.1
        return (match.Start = 1) ? 90 - lengthPenalty : 60 - Min(match.Start, 20) * 0.25 - lengthPenalty
    }

    static _ScoreText(needle, key) {
        if (needle = "")
            return 1
        h := key.Lower
        if (h = "")
            return 0
        needleLength := StrLen(needle)
        lengthPenalty := Min(Max(key.Length - needleLength, 0), 40) * 0.1  ; at most 4 points off

        if (pos := InStr(h, needle)) {
            if (key.Length = needleLength)
                return 100
            if (pos = 1)
                return 90 - lengthPenalty
            if (InStr(key.Words, " " needle) || InStr(" -_.\/()[]", SubStr(h, pos - 1, 1)))   ; second condition: when the needle itself contains separators
                return 80 - lengthPenalty
            return 60 - Min(pos, 20) * 0.25 - lengthPenalty
        }
        if (needleLength >= 2 && InStr(key.Initials, needle) = 1)
            return 75 - lengthPenalty

        if InStr(needle, " ") {                                             ; several words: each must match
            total := 0, count := 0
            for token in StrSplit(needle, " ") {
                if (token = "")
                    continue
                tokenScore := FuzzyMatcher._ScoreText(token, key)            ; (full pinyin takes the words together, see ScoreKey)
                if (tokenScore <= 1)
                    return 0
                total += tokenScore, count++
            }
            return count ? Min(total / count, 90) * 0.5 : 0
        }

        ; letters in order: at least 3 and the same first letter, otherwise too many unrelated items match
        if (needleLength >= 3 && SubStr(needle, 1, 1) = SubStr(h, 1, 1) && FuzzyMatcher.IsSubsequence(needle, h))
            return 30 - lengthPenalty
        return 0
    }

    ; The characters to highlight in a result: where needle hits text, as [[start, length], ...] (1-based, sorted by position, adjacent ones merged).
    ; Matches the way ScoreKey matches: a contiguous run (preferring word starts) / word initials / several words each found / letters in order;
    ; failing those, by pinyin initials (one letter per Chinese character, same positions). When several words don't match as a whole (e.g. "snip 报价",
    ; where the first is a keyword), the words that are found are marked on their own. [] if nothing is found
    static MatchRanges(needle, text) {
        needle := StrLower(Trim(TextTools.Replace(needle, "\s+", " ")))
        if (needle = "" || text = "")
            return []
        ranges := FuzzyMatcher._Ranges(needle, text, true)
        if (!ranges.Length && InStr(needle, " ")) {
            for token in StrSplit(needle, " ")
                if (token != "")
                    for range in FuzzyMatcher._Ranges(token, text, false)
                        ranges.Push(range)
        }
        if (!ranges.Length && TextTools.Match(text, "[^\x{00}-\x{ff}]")) {
            initials := Pinyin.Initials(text)
            if (initials != text && StrLen(initials) = StrLen(text))
                ranges := FuzzyMatcher._Ranges(needle, initials, true)
            if !ranges.Length                                               ; full pinyin: the characters of the run
                ranges := FuzzyMatcher.SpelledRanges(needle, text)
            if (!ranges.Length && InStr(needle, " "))                       ; several words, each by initials or full pinyin (_PinyinWordsScore)
                ranges := FuzzyMatcher._PinyinWordRanges(needle, text, initials)
        }
        return FuzzyMatcher._MergeRanges(ranges)
    }

    static _PinyinWordRanges(needle, text, initials) {
        ranges := []
        for token in StrSplit(needle, " ") {
            if (token = "")
                continue
            found := (StrLen(initials) = StrLen(text)) ? FuzzyMatcher._Ranges(token, initials, false) : []
            if !found.Length
                found := FuzzyMatcher.SpelledRanges(token, text)
            if !found.Length
                return []
            for range in found
                ranges.Push(range)
        }
        return ranges
    }

    ; The characters full pinyin matches in text (Pinyin.MatchSpelled), one range each: "weixin" in "打开微信" -> [[3, 1], [4, 1]]; [] for none
    static SpelledRanges(needle, text) {
        ranges := []
        if ((pattern := Pinyin.Pattern(needle)) != "" && IsObject(spelled := Pinyin.Spell(text, true))
            && IsObject(match := Pinyin.MatchSpelled(pattern, spelled.Text)))
            Loop match.Count
                ranges.Push([spelled.Positions[match.Start + A_Index - 1], 1])
        return ranges
    }

    static _Ranges(needle, text, allowSubsequence) {
        h := StrLower(text)
        if (pos := InStr(h, needle)) {                                      ; contiguous: use one at a word start if there is one
            starts := FuzzyMatcher.WordStarts(text), found := pos
            while pos {
                if FuzzyMatcher._Has(starts, pos) {
                    found := pos
                    break
                }
                pos := InStr(h, needle, false, pos + 1)
            }
            return [[found, StrLen(needle)]]
        }
        needleLength := StrLen(needle)
        if (needleLength >= 2 && !InStr(needle, " ")) {                     ; word initials
            starts := FuzzyMatcher.WordStarts(text), initials := ""
            for start in starts
                initials .= SubStr(h, start, 1)
            if (InStr(initials, needle) = 1) {
                ranges := []
                Loop needleLength
                    ranges.Push([starts[A_Index], 1])
                return ranges
            }
        }
        if InStr(needle, " ") {                                             ; several words: each must be found
            ranges := []
            for token in StrSplit(needle, " ") {
                if (token = "")
                    continue
                found := FuzzyMatcher._Ranges(token, text, allowSubsequence)
                if !found.Length
                    return []
                for range in found
                    ranges.Push(range)
            }
            return ranges
        }
        if (allowSubsequence && needleLength >= 3 && SubStr(needle, 1, 1) = SubStr(h, 1, 1)) {   ; letters in order
            ranges := [], pos := 1
            Loop Parse needle {
                if !(pos := InStr(h, A_LoopField, false, pos))
                    return []
                ranges.Push([pos, 1]), pos++
            }
            return ranges
        }
        return []
    }

    ; Position of the first character of each word (split like Initials: characters other than letters and digits separate, camel case counts as words)
    ; Positions are UTF-16 units like InStr / SubStr; an emoji is read as one character (TextTools.CharAt), not as two halves
    static WordStarts(text) {
        starts := [], previous := "", i := 1, length := StrLen(text)
        while (i <= length) {
            char := TextTools.CharAt(text, i)
            isWord := FuzzyMatcher._IsWordChar(char)
            if (isWord && (previous = "" || !FuzzyMatcher._IsWordChar(previous) || (Ord(previous) >= 0x61 && Ord(previous) <= 0x7A && Ord(char) >= 0x41 && Ord(char) <= 0x5A)))
                starts.Push(i)
            previous := char, i += StrLen(char)
        }
        return starts
    }

    static _IsWordChar(char) => !TextTools.IsLoneSurrogate(char) && RegExMatch(" " char " ", "^ [\p{L}\p{N}] $") > 0   ; spaces around: Ａ or 﨑 alone threw on AutoHotkey v2.0.32

    static _Has(list, value) {
        for item in list
            if (item = value)
                return true
        return false
    }

    static _MergeRanges(ranges) {
        if (ranges.Length <= 1)
            return ranges
        lines := ""
        for range in ranges
            lines .= Format("{:06}", range[1]) "`t" range[2] "`n"
        merged := []
        for line in StrSplit(RTrim(Sort(lines), "`n"), "`n") {
            parts := StrSplit(line, "`t"), start := Integer(parts[1]), length := Integer(parts[2])
            if (merged.Length && start <= merged[merged.Length][1] + merged[merged.Length][2]) {
                last := merged[merged.Length]
                last[2] := Max(last[1] + last[2], start + length) - last[1]
            } else {
                merged.Push([start, length])
            }
        }
        return merged
    }

    ; Splits the text at the hits: [[text, highlighted], ...] (anything beyond the text's length is ignored)
    static Segments(text, ranges) {
        segments := [], pos := 1, textLength := StrLen(text)
        for range in ranges {
            start := range[1], stop := Min(range[1] + range[2], textLength + 1)
            if (start > textLength || stop <= pos)
                continue
            start := Max(start, pos)
            if (start > pos)
                segments.Push([SubStr(text, pos, start - pos), false])
            segments.Push([SubStr(text, start, stop - start), true])
            pos := stop
        }
        if (pos <= textLength)
            segments.Push([SubStr(text, pos), false])
        return segments
    }

    ; "Visual Studio Code" -> "vsc"; "my_file-name" -> "mfn"; "AutoHotkey" -> "ah" (camel case counts as words)
    static Initials(text) {
        text := TextTools.Replace(text, "([a-z])([A-Z])", "$1 $2")
        initials := ""
        for word in StrSplit(TextTools.Replace(text, "[^\p{L}\p{N}]+", " "), " ")
            if (word != "")
                initials .= SubStr(word, 1, 1)
        return StrLower(initials)
    }

    static IsSubsequence(needle, text) {
        pos := 1
        Loop Parse needle {
            pos := InStr(text, A_LoopField, false, pos)
            if !pos
                return false
            pos++
        }
        return true
    }

    ; scores: index -> score (Map, integer keys: they come in ascending order); returns the indexes of the limit highest scores (on ties, lower
    ; indexes first). A few wanted from many (a file search where 12,800 names match): one pass keeping a short sorted list, 37 -> 4.6 ms;
    ; otherwise all sorted with Sort
    static TopIndexes(scores, limit) {
        if !scores.Count
            return []
        if (limit <= 64 && scores.Count > limit * 4) {
            best := [], cutoff := ""
            for index, score in scores {
                if (cutoff != "" && score <= cutoff)                         ; not better than the last of a full list (ties: the earlier one stays)
                    continue
                at := best.Length
                while (at >= 1 && best[at][1] < score)
                    at--
                best.InsertAt(at + 1, [score, index])
                if (best.Length > limit)
                    best.Pop()
                if (best.Length = limit)
                    cutoff := best[limit][1]
            }
            indexes := []
            for pair in best
                indexes.Push(pair[2])
            return indexes
        }
        lines := ""
        for index, score in scores
            lines .= Format("{:09.4f}", score) "`t" Format("{:07}", 9999999 - index) "`n"
        indexes := []
        for line in StrSplit(Sort(RTrim(lines, "`n"), "R"), "`n") {
            indexes.Push(9999999 - Integer(StrSplit(line, "`t")[2]))
            if (indexes.Length >= limit)
                break
        }
        return indexes
    }
}
