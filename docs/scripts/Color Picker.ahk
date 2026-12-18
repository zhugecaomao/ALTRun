; @altrun.title          Color Picker
; @altrun.keyword        color
; @altrun.mode           filter
; @altrun.description    Pick a color anywhere on the screen with a magnifier (the HEX is copied), or type a color (#FF8800, rgb(255, 136, 0), hsl(32, 100%, 50%)) to get it in the other formats
; @altrun.description_zh 用放大镜在屏幕任意位置取色 (复制 HEX), 或者输入颜色 (#FF8800、rgb(255, 136, 0)、hsl(32, 100%, 50%)) 换算成其他格式
; @altrun.network        none
; @altrun.version        2026.12.18.1
; @altrun.author         zhugecaomao
;
; Type "color" and a space in ALTRun:
;   - "Pick a color from the screen" + Enter: a magnifier follows the mouse; click (or Enter / Space) picks the color under it and
;     copies its HEX (#FF8800); the arrow keys move the mouse 1 pixel; Esc or a right click cancels. Your last 10 colors are listed
;     under it (Enter copies, Tab shows the other formats). They are kept in "Color Picker.ini" next to this script.
;   - a color after the space (#F80, #FF8800, FF8800, 0xFF8800, rgb(255, 136, 0), 255 136 0, hsl(32, 100%, 50%)): it in HEX, RGB,
;     HSL, AutoHotkey (0xRRGGBB) and Windows COLORREF (0xBBGGRR); Enter copies one.
#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; run again before the last run ended: no AutoHotkey "already running" prompt
#NoTrayIcon

if (A_LineFile = A_ScriptFullPath)                                          ; run as a program; ALTRun's tests #Include this file instead
    ColorPicker.Main()

;===============================================================================
; ColorPicker - colors in their formats, the magnifier, the recent colors
;-------------------------------------------------------------------------------
;   Parse(text)            "#FF8800" / "rgb(...)" / "hsl(...)"... -> [r, g, b], "" when it isn't a color
;   Formats(rgb)           [{Text, Name}]: HEX, RGB, HSL, the three numbers, AutoHotkey, COLORREF
;   List(query)            the results as JSON
;   Pick()                 the magnifier: the picked color as "#RRGGBB", "" when cancelled
;   Swatch(hex)            a small .ico of the color in the temporary folder (the results' icons)
;===============================================================================
class ColorPicker {
    static Chinese := RegExMatch(A_Language, "i)^(0804|0404|0C04|1004|1404)$") > 0
    static IniFile := RegExReplace(A_LineFile, "i)\.ahk$", ".ini")
    static SwatchDir := A_Temp "\ALTRun-Colors"
    static MaxRecent := 10, PickSeconds := 100                              ; ALTRun stops a background run after 2 minutes
    static _picker := ""

    static Main() {
        if (EnvGet("ALTRUN_ACTION") = "run") {                              ; Enter on "Pick a color from the screen"
            if ((A_Args.Length ? A_Args[1] : EnvGet("ALTRUN_ARG")) = "pick" && (hex := ColorPicker.Pick()) != "") {
                A_Clipboard := hex
                ColorPicker.AddRecent(hex)
                rgb := ColorPicker.Parse(hex)
                FileAppend((ColorPicker.Chinese ? "已复制 " : "Copied ") hex " · rgb(" rgb[1] ", " rgb[2] ", " rgb[3] ")", "*", "UTF-8-RAW")
            }
            ExitApp                                                         ; cancelled: nothing printed, no notification
        }
        FileAppend(ColorPicker.List(A_Args.Length ? A_Args[1] : EnvGet("ALTRUN_QUERY")), "*", "UTF-8-RAW")
        ExitApp
    }

    static Parse(text) {
        t := Trim(text), n := "(\d{1,3}(?:\.\d+)?)", sep := "\s*[,\s]\s*"
        if RegExMatch(t, "i)^#([0-9a-f])([0-9a-f])([0-9a-f])$", &m)
            return [Integer("0x" m[1] m[1]), Integer("0x" m[2] m[2]), Integer("0x" m[3] m[3])]
        if RegExMatch(t, "i)^(?:#|0x)?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$", &m)
            return [Integer("0x" m[1]), Integer("0x" m[2]), Integer("0x" m[3])]
        if RegExMatch(t, "i)^(?:rgba?\(\s*" n sep n sep n "(?:\s*[,/]\s*[\d.]+%?)?\s*\)|" n sep n sep n ")$", &m) {
            rgb := (m[1] != "") ? [m[1], m[2], m[3]] : [m[4], m[5], m[6]]
            for value in rgb
                if (value > 255)
                    return ""
            return [Round(rgb[1]), Round(rgb[2]), Round(rgb[3])]
        }
        if RegExMatch(t, "i)^hsla?\(\s*(\d{1,3}(?:\.\d+)?)(?:deg)?" sep n "%?" sep n "%?(?:\s*[,/]\s*[\d.]+%?)?\s*\)$", &m) {
            if (m[1] > 360 || m[2] > 100 || m[3] > 100)
                return ""
            return ColorPicker.HslToRgb(m[1], m[2], m[3])
        }
        return ""
    }

    static Hex(rgb) => Format("#{:02X}{:02X}{:02X}", rgb*)

    static RgbToHsl(rgb) {                                                  ; [hue 0-359, saturation %, lightness %], rounded
        r := rgb[1] / 255, g := rgb[2] / 255, b := rgb[3] / 255
        high := Max(r, g, b), low := Min(r, g, b), l := (high + low) / 2, h := 0, s := 0
        if (high != low) {
            d := high - low
            s := (l > 0.5) ? d / (2 - high - low) : d / (high + low)
            h := (high = r) ? (g - b) / d + (g < b ? 6 : 0) : (high = g) ? (b - r) / d + 2 : (r - g) / d + 4
            h *= 60
        }
        return [Mod(Round(h), 360), Round(s * 100), Round(l * 100)]
    }

    static HslToRgb(h, s, l) {
        h := Mod(h, 360) / 360, s /= 100, l /= 100
        if (s = 0)
            return [Round(l * 255), Round(l * 255), Round(l * 255)]
        q := (l < 0.5) ? l * (1 + s) : l + s - l * s, p := 2 * l - q
        part(t) {
            t := (t < 0) ? t + 1 : (t > 1) ? t - 1 : t
            return (t < 1/6) ? p + (q - p) * 6 * t : (t < 1/2) ? q : (t < 2/3) ? p + (q - p) * (2/3 - t) * 6 : p
        }
        return [Round(part(h + 1/3) * 255), Round(part(h) * 255), Round(part(h - 1/3) * 255)]
    }

    static Formats(rgb) {
        zh := ColorPicker.Chinese, hsl := ColorPicker.RgbToHsl(rgb)
        return [{Text: ColorPicker.Hex(rgb), Name: "HEX"}
            , {Text: "rgb(" rgb[1] ", " rgb[2] ", " rgb[3] ")", Name: "RGB"}
            , {Text: "hsl(" hsl[1] ", " hsl[2] "%, " hsl[3] "%)", Name: "HSL"}
            , {Text: rgb[1] ", " rgb[2] ", " rgb[3], Name: zh ? "红, 绿, 蓝 (Office 等的颜色对话框)" : "Red, green, blue (color dialogs such as Office's)"}
            , {Text: Format("0x{:02X}{:02X}{:02X}", rgb*), Name: zh ? "AutoHotkey (0xRRGGBB)" : "AutoHotkey (0xRRGGBB)"}
            , {Text: Format("0x{:02X}{:02X}{:02X}", rgb[3], rgb[2], rgb[1]), Name: zh ? "Windows COLORREF (0xBBGGRR, 程序里用)" : "Windows COLORREF (0xBBGGRR, for programs)"}]
    }

    static List(query) {
        zh := ColorPicker.Chinese, q := Trim(query), items := []
        if (q = "") {
            items.Push({title: zh ? "从屏幕取色" : "Pick a color from the screen"
                , subtitle: zh ? "单击取色并复制 HEX; 方向键移动 1 个像素; Esc 取消" : "Click to pick it and copy its HEX; arrow keys move 1 pixel; Esc cancels"
                , arg: "pick", type: "script"})
            for hex in ColorPicker.Recent() {
                rgb := ColorPicker.Parse(hex)
                items.Push({title: hex, subtitle: "rgb(" rgb[1] ", " rgb[2] ", " rgb[3] ")" (zh ? " · 回车复制, Tab 显示其他格式" : " · Enter copies, Tab shows the other formats")
                    , arg: hex, type: "text", autocomplete: hex, icon: ColorPicker.Swatch(hex)})
            }
        } else if IsObject(rgb := ColorPicker.Parse(q)) {
            icon := ColorPicker.Swatch(ColorPicker.Hex(rgb))
            for each in ColorPicker.Formats(rgb)
                items.Push({title: each.Text, subtitle: each.Name (zh ? " · 回车复制" : " · Enter copies"), arg: each.Text, type: "text", icon: icon})
        } else
            items.Push({title: zh ? "输入颜色, 例如 #FF8800、rgb(255, 136, 0)、hsl(32, 100%, 50%)" : "Type a color, e.g. #FF8800, rgb(255, 136, 0), hsl(32, 100%, 50%)"
                , subtitle: zh ? "也可以写 #F80、FF8800、0xFF8800、255 136 0" : "#F80, FF8800, 0xFF8800 and 255 136 0 work too", valid: false})
        out := ""
        for item in items {
            row := ""
            for name, value in item.OwnProps()
                row .= (row = "" ? "" : ", ") '"' name '": ' ((name = "valid") ? (value ? "true" : "false") : '"' ColorPicker.Json(value) '"')
            out .= (out = "" ? "" : ",`n") "{" row "}"
        }
        return '{"items": [' out ']}'
    }

    static Recent() {                                                       ; ["#RRGGBB"...], the newest first
        colors := []
        try for hex in StrSplit(IniRead(ColorPicker.IniFile, "Recent", "Colors", ""), ",", " ")
            if RegExMatch(hex, "i)^#[0-9a-f]{6}$")
                colors.Push(StrUpper(hex))
        return colors
    }

    static AddRecent(hex) {
        list := hex
        for each in ColorPicker.Recent()
            if (each != hex && StrSplit(list, ",").Length < ColorPicker.MaxRecent)
                list .= "," each
        try IniWrite(list, ColorPicker.IniFile, "Recent", "Colors")
    }

    ; A 32x32 icon of the color with a gray border (white shows too), written once: its path, "" when it can't be written
    static Swatch(hex) {
        icoPath := ColorPicker.SwatchDir "\" SubStr(hex, 2) ".ico"
        if FileExist(icoPath)
            return icoPath
        rgb := ColorPicker.Parse(hex), size := 32, pixels := size * size * 4, maskSize := size * 4
        data := Buffer(6 + 16 + 40 + pixels + maskSize, 0)
        NumPut("UShort", 0, "UShort", 1, "UShort", 1, data, 0)              ; ICONDIR: an icon, one image
        NumPut("UChar", size, "UChar", size, "UChar", 0, "UChar", 0, "UShort", 1, "UShort", 32, "UInt", 40 + pixels + maskSize, "UInt", 22, data, 6)
        NumPut("UInt", 40, "Int", size, "Int", size * 2, "UShort", 1, "UShort", 32, "UInt", 0, "UInt", pixels + maskSize, data, 22)   ; BITMAPINFOHEADER (height: image and mask)
        inner := 0xFF000000 | (rgb[1] << 16) | (rgb[2] << 8) | rgb[3]       ; BGRA in memory
        Loop size {
            y := A_Index - 1
            Loop size {
                x := A_Index - 1
                NumPut("UInt", (x = 0 || y = 0 || x = size - 1 || y = size - 1) ? 0xFF808080 : inner, data, 62 + (y * size + x) * 4)
            }
        }
        try {
            DirCreate(ColorPicker.SwatchDir)
            f := FileOpen(icoPath, "w"), f.RawWrite(data, data.Size), f.Close()
        } catch
            return ""
        return icoPath
    }

    ; The magnifier: 11 x 11 screen pixels around the mouse, 11 times as large, and the color under it
    static Pick() {
        DllCall("SetThreadDpiAwarenessContext", "Ptr", -4, "Ptr")          ; per-monitor: screen pixels on every monitor
        CoordMode("Mouse", "Screen"), CoordMode("Pixel", "Screen")
        zh := ColorPicker.Chinese
        lens := Gui("+AlwaysOnTop -Caption +ToolWindow +Border +E0x20")    ; WS_EX_TRANSPARENT: clicks go through it
        lens.MarginX := 0, lens.MarginY := 0, lens.BackColor := "White"
        lens.SetFont("s9", zh ? "Microsoft YaHei UI" : "Segoe UI")
        view := lens.AddText("x0 y0 w121 h121")
        swatch := lens.AddText("x0 y121 w121 h24 Center +0x200")            ; SS_CENTERIMAGE
        p := ColorPicker._picker := {Gui: lens, View: view, Swatch: swatch, Last: "", Color: "", Done: false, Picked: false}
        keys := Map("*LButton", true, "*Enter", true, "*Space", true, "*NumpadEnter", true, "*RButton", false, "*Escape", false)
        for key, picked in keys                                             ; the keys first: once the magnifier shows, they work
            Hotkey(key, ColorPicker._Finish.Bind(ColorPicker, picked), "On")
        for key, step in Map("*Left", [-1, 0], "*Right", [1, 0], "*Up", [0, -1], "*Down", [0, 1])
            Hotkey(key, ColorPicker._Nudge.Bind(ColorPicker, step), "On")
        lens.Show("NoActivate x-2000 y-2000 w121 h145")
        follow := () => ColorPicker._Follow()
        SetTimer(follow, 30), follow()
        stop := ColorPicker._Finish.Bind(ColorPicker, false)
        SetTimer(stop, -ColorPicker.PickSeconds * 1000)
        while !p.Done
            Sleep(20)
        SetTimer(follow, 0), SetTimer(stop, 0)
        for key in keys
            Hotkey(key, "Off")
        for key in ["*Left", "*Right", "*Up", "*Down"]
            Hotkey(key, "Off")
        lens.Destroy()
        return p.Picked ? "#" SubStr(p.Color, 3) : ""
    }

    static _Finish(picked, *) {
        p := ColorPicker._picker
        if !p.Done {
            ColorPicker._Follow()                                           ; the color where the mouse is now
            p.Picked := picked && p.Color != "", p.Done := true
        }
    }

    static _Nudge(step, *) {
        MouseMove(step[1], step[2], 0, "R")
        ColorPicker._Follow()
    }

    static _Follow() {
        p := ColorPicker._picker
        if p.Done
            return
        MouseGetPos(&x, &y)
        p.Color := PixelGetColor(x, y)
        ; next to the mouse, on the other side near the monitor's edge
        monitor := DllCall("MonitorFromPoint", "Int64", (y << 32) | (x & 0xFFFFFFFF), "UInt", 2, "Ptr")
        info := Buffer(40, 0), NumPut("UInt", 40, info), DllCall("GetMonitorInfoW", "Ptr", monitor, "Ptr", info)
        WinGetPos(, , &w, &h, p.Gui.Hwnd)
        gx := (x + 24 + w > NumGet(info, 28, "Int")) ? x - 24 - w : x + 24
        gy := (y + 24 + h > NumGet(info, 32, "Int")) ? y - 24 - h : y + 24
        DllCall("SetWindowPos", "Ptr", p.Gui.Hwnd, "Ptr", -1, "Int", gx, "Int", gy, "Int", 0, "Int", 0, "UInt", 0x11)   ; HWND_TOPMOST, SWP_NOSIZE | SWP_NOACTIVATE
        screen := DllCall("GetDC", "Ptr", 0, "Ptr"), dc := DllCall("GetDC", "Ptr", p.View.Hwnd, "Ptr")
        DllCall("SetStretchBltMode", "Ptr", dc, "Int", 3)                   ; COLORONCOLOR: sharp pixels
        DllCall("StretchBlt", "Ptr", dc, "Int", 0, "Int", 0, "Int", 121, "Int", 121, "Ptr", screen, "Int", x - 5, "Int", y - 5, "Int", 11, "Int", 11, "UInt", 0x00CC0020)
        frame := Buffer(16)
        NumPut("Int", 54, "Int", 54, "Int", 67, "Int", 67, frame), DllCall("FrameRect", "Ptr", dc, "Ptr", frame, "Ptr", DllCall("GetStockObject", "Int", 4, "Ptr"))   ; black
        NumPut("Int", 55, "Int", 55, "Int", 66, "Int", 66, frame), DllCall("FrameRect", "Ptr", dc, "Ptr", frame, "Ptr", DllCall("GetStockObject", "Int", 0, "Ptr"))   ; white
        DllCall("ReleaseDC", "Ptr", p.View.Hwnd, "Ptr", dc), DllCall("ReleaseDC", "Ptr", 0, "Ptr", screen)
        if (p.Color != p.Last) {
            p.Last := p.Color, rgb := ColorPicker.Parse(p.Color)
            light := (rgb[1] * 299 + rgb[2] * 587 + rgb[3] * 114) / 1000 > 140
            p.Swatch.Opt("Background" SubStr(p.Color, 3) " c" (light ? "Black" : "White"))
            p.Swatch.Text := "#" SubStr(p.Color, 3)
        }
    }

    static Json(s) {                                                        ; text -> inside a JSON string
        s := StrReplace(StrReplace(s, "\", "\\"), '"', '\"')
        s := StrReplace(StrReplace(StrReplace(s, "`r", "\r"), "`n", "\n"), "`t", "\t")
        while RegExMatch(s, "[\x01-\x1F]", &c)
            s := StrReplace(s, c[0], Format("\u{:04X}", Ord(c[0])))
        return s
    }
}
