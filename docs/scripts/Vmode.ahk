; @altrun.title          VMode - amount to Chinese uppercase
; @altrun.keyword        v
; @altrun.argument       金额
; @altrun.mode           filter
; @altrun.description    Live conversion: type "v 123.22" (keyword, space, amount) and the Chinese uppercase amount (RMB, precise to fen) appears as you type. Enter copies it, Ctrl+Enter pastes it.
; @altrun.description_zh 边打字边转换: 输入 "v 123.22" (关键字, 空格, 金额) 实时显示中文大写金额 (精确到分); 回车复制, Ctrl+Enter 粘贴
; @altrun.network        none                                                ; this script is offline only
; @altrun.version        2026.12.13
; @altrun.author         sfcboy
;
; HOW TO USE / 用法
;   Type "v 123.22" in ALTRun (keyword, SPACE, then the amount): the result
;   贰佰贰拾叁元贰角贰分 shows up while you type. Enter copies it, Ctrl+Enter
;   pastes it into the previous window. A space is required: filter scripts
;   only start after "keyword + space"; "v123" is treated as a plain search
;   and jumps to web search. "@altrun.argument" makes Enter on "v" type "v ".
;   An invalid amount shows a hint row telling you what is wrong; just keep
;   typing to correct it (e.g. 123.22.2 -> hint, no conversion).
;   Type just "v" and press Enter on "打开金额输入框" to get the old dialog,
;   which re-prompts until the amount is valid.
;   在 ALTRun 输入 "v 123.22" (关键字 + 空格 + 金额), 边打边显示 贰佰贰拾叁元贰角贰分;
;   回车复制, Ctrl+Enter 粘贴到之前的窗口. 必须有空格: filter 脚本要在
;   "关键字 + 空格" 后才启动, "v123" 会被当成普通搜索而跳转网页搜索.
;   金额不合法时显示提示行, 继续改输入即可
;   (例如 123.22.2 只提示不转换). 只输入 "v" 回车选 "打开金额输入框"
;   可以调出原来的对话框, 输入不合法会一直提示重新输入.
;
; FORMAT / 格式
;   Accept: 123, 123.2, 123.22, 0.05 (1~15 integer digits, at most one ".", at most 2 decimals).
;   Reject: 123.22.2, 123., .5, -5, 12a, 1,000.00.
;   接受: 123、123.2、123.22、0.05 (整数 1~15 位, 最多一个小数点, 最多两位小数).
;   拒绝: 123.22.2、123.、.5、-5、12a、1,000.00.
;
#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; run again before the last run ended: no AutoHotkey "already running" prompt
#NoTrayIcon

text := A_Args.Length ? Trim(A_Args[1]) : ""

; Enter on the "open amount dialog" row: ALTRun re-runs the script with this
; argument and ALTRUN_ACTION=run (same trick as Translate Free's key row).
if (EnvGet("ALTRUN_ACTION") = "run" && text = "--input-box") {
    DialogAmount(&amount)
    ShowMoney(amount, NumToChineseMoney(amount))
}

if (text = "")                                                              ; keyword only: hint + dialog row
    Rows(Hint("输入金额, 实时显示中文大写", "例如 v123.22 → 贰佰贰拾叁元贰角贰分 · Ctrl+Enter 粘贴")
        , InputBoxRow())

if !ValidAmount(text, &amount)                                              ; bad amount: hint row, user keeps typing
    Rows(Hint("「" text "」不是合法金额", "最多一个小数点、最多两位小数; 例如 123.22、123、0.05")
        , InputBoxRow())

ShowMoney(amount, NumToChineseMoney(amount))

;-------------------------------------------------------------------------------
; Filter-mode rows: one JSON object, then exit (as in Translate Free.ahk).
;-------------------------------------------------------------------------------
Rows(rows*) {
    out := ""
    for row in rows
        if IsObject(row)
            out .= (out = "" ? "" : ", ") '{"title": "' Escape(row.Title) '", "subtitle": "' Escape(row.Subtitle) '", "arg": "' Escape(row.Arg) '", "type": "' row.Type '", "valid": ' (row.Valid ? "true" : "false") '}'
    FileAppend('{"items": [' out ']}', "*", "UTF-8-RAW")                    ; filter mode needs pure UTF-8 JSON
    ExitApp
}
ShowMoney(amount, cn) => Rows({Title: cn, Subtitle: "v" amount " · 人民币大写 (精确到分)", Arg: cn, Type: "text", Valid: true})
Hint(title, subtitle) => {Title: title, Subtitle: subtitle, Arg: "", Type: "text", Valid: false}
InputBoxRow() => {Title: "打开金额输入框", Subtitle: "在对话框里输入金额, 不合法会提示重新输入", Arg: "--input-box", Type: "script", Valid: true}

;-------------------------------------------------------------------------------
; Old dialog behaviour, kept behind the "打开金额输入框" row.
;-------------------------------------------------------------------------------
DialogAmount(&amount) {
    prompt := "请输入金额 (阿拉伯数字, 精确到分):`n`n例如: 123.22  →  贰佰贰拾叁元贰角贰分`n"
            . "        0.05   →  零元零伍分`n"
            . "        123    →  壹佰贰拾叁元整"
    default := ""
    loop {
        ib := InputBox(prompt, "VMode - 金额转中文大写", "w400 h200", default)
        if (ib.Result = "Cancel")
            ExitApp
        raw := Trim(ib.Value)
        default := ib.Value                                                 ; offer the bad value for editing on a retry
        if ValidAmount(raw, &amount)
            return
        MsgBox("「" raw "」不是合法金额。`n`n请输入数字 (最多一个小数点, 精确到分, 最多两位小数),`n"
            . "例如 123.22、123、0.05。`n`n请重新输入。", "VMode - 输入有误", 0x10)
    }
}

;-------------------------------------------------------------------------------
; Validate an amount. A single optional "." and at most two decimals make the
; format unambiguous; this is what rejects inputs such as 123.22.2.
;-------------------------------------------------------------------------------
ValidAmount(s, &normalized) {
    if !RegExMatch(s, "^\d{1,15}(\.\d{1,2})?$")
        return false
    normalized := s
    return true
}

;-------------------------------------------------------------------------------
; Arabic amount -> RMB uppercase, e.g. 123.22 -> 贰佰贰拾叁元贰角贰分.
; "Precise to fen": keep jiao and fen, use 整 only when both are zero.
;-------------------------------------------------------------------------------
NumToChineseMoney(amount) {
    static digits := ["零","壹","贰","叁","肆","伍","陆","柒","捌","玖"]
    if InStr(amount, ".") {
        parts := StrSplit(amount, ".")
        intPart := parts[1]
        decPart := parts[2]
    } else {
        intPart := amount
        decPart := ""
    }
    while (StrLen(decPart) < 2)                                             ; 123.2 -> 20 fen
        decPart .= "0"

    yuan := IntegerToCn(intPart)
    if (yuan = "")
        yuan := "零"                                                        ; 0.05 -> 零元零伍分
    out := yuan "元"

    jiao := Integer(SubStr(decPart, 1, 1))
    fen  := Integer(SubStr(decPart, 2, 1))
    if (jiao = 0 && fen = 0) {
        out .= "整"
        return out
    }
    if (jiao > 0)
        out .= digits[jiao + 1] "角"
    else
        out .= "零"                                                         ; 1.05 -> 壹元零伍分
    if (fen > 0)
        out .= digits[fen + 1] "分"
    else
        out .= "整"                                                         ; 1.20 -> 壹元贰角整
    return out
}

;-------------------------------------------------------------------------------
; Integer part -> uppercase, using 4-digit groups (个/万/亿/兆).
; Each group is converted separately so zeros collapse correctly and the
; group unit is added only where it belongs (1001 -> 壹仟零壹, not 壹仟零零壹).
;-------------------------------------------------------------------------------
IntegerToCn(intStr) {
    static groupUnit := ["", "万", "亿", "兆"]                              ; index 1 = 个级
    intStr := RegExReplace(intStr, "^0+(?=\d)")                             ; 000123 -> 123
    if (intStr = "0")
        return ""                                                           ; caller writes 零
    while (Mod(StrLen(intStr), 4) != 0)                                     ; pad left to whole groups
        intStr := "0" intStr

    groups := StrLen(intStr) // 4                                           ; integer division
    out := "", prevEmpty := true
    loop groups {
        g := SubStr(intStr, (A_Index - 1) * 4 + 1, 4)                       ; highest group first
        gstr := GroupToCn(g)
        if (gstr = "") {
            prevEmpty := true                                              ; 1 0000 0001 -> 壹亿零壹
            continue
        }
        ; A lower group with a leading zero, or one following an empty group,
        ; needs a 零 separator: 10 0500 -> 壹拾万零伍佰, 1 0000 0001 -> 壹亿零壹
        if (out != "" && (prevEmpty || SubStr(g, 1, 1) = "0"))
            out .= "零"
        out .= gstr groupUnit[groups - A_Index + 1]
        prevEmpty := false
    }
    return out
}

; Exactly four digits -> uppercase with 仟/佰/拾; internal zeros collapse to
; one 零 and trailing zeros disappear (0500 -> 伍佰, 1001 -> 壹仟零壹).
GroupToCn(g4) {
    static digits := ["零","壹","贰","叁","肆","伍","陆","柒","捌","玖"]
    static unit   := ["", "拾", "佰", "仟"]                                 ; index 1 = 个, 4 = 仟
    out := "", pendingZero := false
    loop 4 {
        d := Integer(SubStr(g4, A_Index, 1))
        pos := 5 - A_Index                                                 ; 1st digit -> 4 (仟)
        if (d = 0) {
            pendingZero := true
            continue
        }
        if (pendingZero && out != "")
            out .= "零"
        pendingZero := false
        out .= digits[d + 1] unit[pos]
    }
    return out
}

; text -> inside a JSON string (same as Translate Free.ahk)
Escape(s) {
    s := StrReplace(StrReplace(s, "\", "\\"), '"', '\"')
    s := StrReplace(StrReplace(StrReplace(s, "`r", "\r"), "`n", "\n"), "`t", "\t")
    while RegExMatch(s, "[\x01-\x1F]", &c)
        s := StrReplace(s, c[0], Format("\u{:04X}", Ord(c[0])))
    return s
}
