;===============================================================================
; Kanji.ahk - converts Chinese between Simplified and Traditional, character by character (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Ported from the Plugins/Kanji.ahk plugin of the old ALTRun (AutoHotkey v1); the table originally comes from
; https://autohotkey.com/boards/viewtopic.php?t=9133 - looked up in a local text file,
; no external API or network requests.
;
; Resources/Kanji.txt: one line of words separated by spaces (one line, so no line endings can be converted on a checkout):
; - "锕錒"   both ways: the first character is Simplified, the second the matching Traditional one
; - "后<後"  only Traditional to Simplified: 后 is written the same in 皇后, so which one is meant takes a dictionary of words
; The second kind and 15 pairs of the first come from OpenCC (Apache License 2.0, https://github.com/BYVoid/OpenCC). Windows' own
; conversion (LCMapStringEx) knows as many characters but leaves 後 於 麼 as they are and turns every 著 into 着, also 著名 (compared on Windows CI).
;
; Usage: Kanji.ToSimplified(text) / Kanji.ToTraditional(text)
;===============================================================================

Class Kanji {
    static _s2t := ""    ; Simplified character -> Traditional character
    static _t2s := ""    ; Traditional character -> Simplified character
    static DataFile := A_ScriptDir "\Resources\Kanji.txt"
    static Kept := ["乾隆", "乾坤", "瞭望"]                                 ; words written the same in both, though 乾 and 瞭 are 干 and 了 elsewhere
    ; 著 is 着 (看著 -> 看着) except about writings and fame: 著名, 著作, 著者, 著述, 著稱, 著錄, 著書立說, 名著, 原著, 顯著, 卓著, 土著, "金庸 著"...
    static Works := "(?<=[名原論论專专編编譯译遺遗雜杂土顯显卓昭較较新拙撰巨合])著|著(?=[名作者述稱称錄录]|[書书]立)|(?<=\s)著(?=[\s,.;，。；、）)]|$)"

    static _Load() {
        if (Kanji._s2t != "")
            return
        Kanji._s2t := Map()
        Kanji._t2s := Map()

        if !FileExist(Kanji.DataFile) {
            Logger.Debug("Kanji: " Kanji.DataFile " not found, simplified/traditional conversion disabled")
            return
        }
        for word in StrSplit(FileRead(Kanji.DataFile, "UTF-8"), " ", "`r`n") {
            if (StrLen(word) = 2)
                Kanji._s2t[SubStr(word, 1, 1)] := SubStr(word, 2, 1)
            else if !(StrLen(word) = 3 && SubStr(word, 2, 1) = "<")
                continue
            Kanji._t2s[SubStr(word, -1)] := SubStr(word, 1, 1)
        }
    }

    static ToTraditional(text) {
        Kanji._Load()
        return Kanji._Convert(text, Kanji._s2t)
    }

    static ToSimplified(text) {
        Kanji._Load()
        for word in Kanji.Kept
            text := StrReplace(text, word, Chr(0xFDD0 + A_Index))           ; characters Unicode never assigns
        text := Kanji._Convert(TextTools.Replace(text, Kanji.Works, Chr(0xFDEF)), Kanji._t2s)
        for word in Kanji.Kept
            text := StrReplace(text, Chr(0xFDD0 + A_Index), word)
        return StrReplace(text, Chr(0xFDEF), "著")
    }

    static _Convert(text, map) {
        out := ""
        Loop Parse text
            out .= map.Has(A_LoopField) ? map[A_LoopField] : A_LoopField
        return out
    }
}
