;===============================================================================
; RmbAmount.ahk - an amount in Chinese uppercase (RMB), as written on cheques and invoices (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The rules of the People's Bank of China for amounts in words (支付结算办法 / 正确填写票据和结算凭证的基本规定):
;   - a 0 between digits is written 零, several 0s in a row (also across 万 / 亿) one 零: 10001000 -> 壹仟万零壹仟元整; where the
;     零 is optional (0s in 万's place before 仟: 107000.53) it is written too, 壹拾万零柒仟元伍角叁分: nothing can be put in between
;   - 拾 keeps its 壹: 10 -> 壹拾元整
;   - nothing after 元 or 角 (no fen) ends in 整; an amount with fen has no 整; a 0 jiao before fen is 零: 325.04 -> 叁佰贰拾伍元零肆分
;   - the optional 零 for a 0 in the yuan place before jiao is left out (1680.32 -> 壹仟陆佰捌拾元叁角贰分, both are allowed)
;   - below 1 yuan without 零元: 0.05 -> 伍分, 0.5 -> 伍角整
; Up to 12 integer digits (千亿), at most 2 decimals; not negative.
;
; Usage:
;   RmbAmount.Upper("123.22")          -> "壹佰贰拾叁元贰角贰分" ("" when it isn't such an amount)
;   RmbAmount.FromValue(10 / 3)         -> "3.33" (a calculation result rounded to fen; "" when negative, too big, or rounding to 0)
;   RmbAmount.Parse("¥1,000.5")         -> {Amount: "1000.5", Error: ""} / {Amount: "", Error: "Decimals" | "TooBig" | "Format"}
;===============================================================================

class RmbAmount {
    static MaxDigits := 12
    static Digits := ["零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"]

    ; "123.22" (digits, at most 2 decimals, no sign or separators) -> uppercase; "" otherwise
    static Upper(amount) {
        if !TextTools.Match(amount, "^(\d+)(?:\.(\d{1,2}))?$", &m)
            return ""
        whole := LTrim(m[1], "0"), cents := SubStr(m[2] "00", 1, 2)
        if (StrLen(whole) > RmbAmount.MaxDigits)
            return ""
        jiao := SubStr(cents, 1, 1) + 0, fen := SubStr(cents, 2, 1) + 0
        out := ""
        if (whole != "")
            out := RmbAmount._Integer(whole) "元"
        if (jiao > 0)
            out .= RmbAmount.Digits[jiao + 1] "角"
        else if (fen > 0 && out != "")
            out .= "零"                                                     ; 325.04: the 0 jiao is written
        if (fen > 0)
            return out RmbAmount.Digits[fen + 1] "分"
        return (out = "") ? "零元整" : out "整"
    }

    ; The integer part (no leading 0s), digit by digit from the highest: a 0 waits and becomes one 零 before the next digit
    ; that isn't 0, also when 万 / 亿 come between (10001000: 壹仟万, then 零壹仟); 万 / 亿 only after a group with a digit
    static _Integer(whole) {
        static units := ["", "拾", "佰", "仟"], groups := ["", "万", "亿"]
        out := "", zero := false, groupHasDigit := false, count := StrLen(whole)
        Loop Parse, whole {
            place := count - A_Index                                        ; 0 = 个, 4 = 万, 8 = 亿
            digit := A_LoopField + 0
            if (digit = 0)
                zero := true
            else {
                if zero
                    out .= "零"
                out .= RmbAmount.Digits[digit + 1] units[Mod(place, 4) + 1]
                zero := false, groupHasDigit := true
            }
            if (Mod(place, 4) = 0) {
                if groupHasDigit
                    out .= groups[place // 4 + 1]
                groupHasDigit := false
            }
        }
        return out
    }

    ; A calculation result -> the amount rounded to fen ("1234.5"); "" when negative, above 12 integer digits, or a non-zero
    ; value that rounds to 0 (0.001 isn't an amount)
    static FromValue(value) {
        if !IsNumber(value) || value < 0
            return ""
        text := Format("{:.2f}", Round(value, 2))
        if (value != 0 && text = "0.00")
            return ""
        whole := StrSplit(text, ".")[1]
        if (StrLen(whole) > RmbAmount.MaxDigits)
            return ""
        return RTrim(RTrim(text, "0"), ".")
    }

    ; An amount as typed: a ¥ / ￥ in front and thousands separators (1,000.50; only in groups of 3) are allowed.
    ; Error: Decimals (more than 2), TooBig (more than 12 integer digits), Format (anything else)
    static Parse(text) {
        text := Trim(text)
        text := Trim(TextTools.Replace(text, "^[¥￥]", ""))
        if !TextTools.Match(text, "^(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?$", &m)
            return {Amount: "", Error: "Format"}
        whole := LTrim(StrReplace(m[1], ","), "0")
        if (StrLen(m[2]) > 2)
            return {Amount: "", Error: "Decimals"}
        if (StrLen(whole) > RmbAmount.MaxDigits)
            return {Amount: "", Error: "TooBig"}
        return {Amount: ((whole = "") ? "0" : whole) ((m[2] != "") ? "." m[2] : ""), Error: ""}
    }
}
