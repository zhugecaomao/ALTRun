;===============================================================================
; ColorPickerTests.ahk - the script library's Color Picker.ahk (docs\scripts): the colors it understands, the formats, the list,
; the recent colors, the swatch icons, and picking with the magnifier in its own program
;-------------------------------------------------------------------------------
; Included by Tests\RunTests.ahk, which also #Includes the script: it lists or picks nothing when included.
; Every static method whose name doesn't start with "_" is a test; each one must put back the shared state it changes.
;===============================================================================
class ColorPickerTests {
    ; Colors typed in their forms, and the formats they are shown in
    static Formats() {
        eq := (n, a, e) => TestRunner.Equal("ColorFormats." n, a, e)
        parse := (t) => IsObject(rgb := ColorPicker.Parse(t)) ? rgb[1] "," rgb[2] "," rgb[3] : "-"
        for text in ["#FF8800", "#f80", "FF8800", "0xff8800", "rgb(255, 136, 0)", "RGB(255,136,0)", "rgba(255 136 0 / 50%)", "255 136 0", "255, 136, 0", " hsl(32, 100%, 50%) ", "hsl(32deg 100% 50%)"]
            eq("parse " text, parse(text), "255,136,0")
        for text in ["", "#FF880", "#GG8800", "rgb(256, 0, 0)", "300 0 0", "hsl(400, 50%, 50%)", "hsl(30, 150%, 50%)", "red", "1 2"]
            eq("not a color: " text, parse(text), "-")
        lang := ColorPicker.Chinese
        try {
            ColorPicker.Chinese := false
            show(t) {
                list := ""
                for each in ColorPicker.Formats(ColorPicker.Parse(t))
                    list .= each.Text "|"
                return list
            }
            eq("orange", show("#FF8800"), "#FF8800|rgb(255, 136, 0)|hsl(32, 100%, 50%)|255, 136, 0|0xFF8800|0x0088FF|")
            eq("black", show("#000"), "#000000|rgb(0, 0, 0)|hsl(0, 0%, 0%)|0, 0, 0|0x000000|0x000000|")
            eq("white", show("#FFF"), "#FFFFFF|rgb(255, 255, 255)|hsl(0, 0%, 100%)|255, 255, 255|0xFFFFFF|0xFFFFFF|")
            eq("gray", show("#808080"), "#808080|rgb(128, 128, 128)|hsl(0, 0%, 50%)|128, 128, 128|0x808080|0x808080|")
            eq("blue", show("#3366CC"), "#3366CC|rgb(51, 102, 204)|hsl(220, 60%, 50%)|51, 102, 204|0x3366CC|0xCC6633|")
            eq("magenta: hue near 360", show("#FF0080"), "#FF0080|rgb(255, 0, 128)|hsl(330, 100%, 50%)|255, 0, 128|0xFF0080|0x8000FF|")
            eq("hsl to rgb", parse("hsl(120, 100%, 25%)") " " parse("hsl(0, 0%, 50%)") " " parse("hsl(360, 100%, 50%)"), "0,128,0 128,128,128 255,0,0")
        } finally ColorPicker.Chinese := lang
    }

    ; What ALTRun lists: the picker and the recent colors (newest first, each once, at most 10), the formats of a color, a hint
    static List() {
        eq := (n, a, e) => TestRunner.Equal("ColorList." n, a, e)
        lang := ColorPicker.Chinese, ini := ColorPicker.IniFile, swatches := ColorPicker.SwatchDir
        dir := A_Temp "\ALTRun-Color-test"
        ColorPicker.Chinese := false, ColorPicker.IniFile := dir "\Color Picker.ini", ColorPicker.SwatchDir := dir "\Swatches"
        show(json) {
            rows := ""
            for item in ScriptFilter.Parse(json, ScriptFilter.MaxListItems)
                rows .= item.Title "|" item.Subtitle "|" item.Arg "|" item.Type "|" item.Valid "|" item.AutoComplete "|" (item.Icon != "" && FileExist(item.Icon) ? "icon" : "") "/"
            return rows
        }
        try {
            try DirDelete(dir, true)
            DirCreate(dir)
            pick := "Pick a color from the screen|Click to pick it and copy its HEX; arrow keys move 1 pixel; Esc cancels|pick|script|1||/"
            eq("nothing picked yet", show(ColorPicker.List("")), pick)
            for hex in ["#111111", "#222222", "#111111"]
                ColorPicker.AddRecent(hex)
            dot := " " Chr(0xB7) " "
            eq("recent", show(ColorPicker.List("")), pick "#111111|rgb(17, 17, 17)" dot "Enter copies, Tab shows the other formats|#111111|text|1|#111111|icon/"
                . "#222222|rgb(34, 34, 34)" dot "Enter copies, Tab shows the other formats|#222222|text|1|#222222|icon/")
            Loop 12
                ColorPicker.AddRecent(Format("#0000{:02X}", A_Index))
            recent := ColorPicker.Recent()
            eq("at most 10, newest first", recent.Length " " recent[1] " " recent[10], "10 #00000C #000003")
            eq("formats", show(ColorPicker.List(" #f80 ")), "#FF8800|HEX" dot "Enter copies|#FF8800|text|1||icon/rgb(255, 136, 0)|RGB" dot "Enter copies|rgb(255, 136, 0)|text|1||icon/"
                . "hsl(32, 100%, 50%)|HSL" dot "Enter copies|hsl(32, 100%, 50%)|text|1||icon/255, 136, 0|Red, green, blue (color dialogs such as Office's)" dot "Enter copies|255, 136, 0|text|1||icon/"
                . "0xFF8800|AutoHotkey (0xRRGGBB)" dot "Enter copies|0xFF8800|text|1||icon/0x0088FF|Windows COLORREF (0xBBGGRR, for programs)" dot "Enter copies|0x0088FF|text|1||icon/")
            eq("not a color", show(ColorPicker.List("red")), "Type a color, e.g. #FF8800, rgb(255, 136, 0), hsl(32, 100%, 50%)|#F80, FF8800, 0xFF8800 and 255 136 0 work too|"
                . "Type a color, e.g. #FF8800, rgb(255, 136, 0), hsl(32, 100%, 50%)|text|0||/")
            ; the swatch: a 32x32 icon Windows reads, the color inside a gray border
            swatchFile := ColorPicker.Swatch("#FF8800")
            eq("swatch file", swatchFile "|" FileGetSize(swatchFile), dir "\Swatches\FF8800.ico|" (6 + 16 + 40 + 4096 + 128))
            handle := DllCall("LoadImageW", "Ptr", 0, "Str", swatchFile, "UInt", 1, "Int", 32, "Int", 32, "UInt", 0x10, "Ptr")   ; IMAGE_ICON, LR_LOADFROMFILE
            eq("swatch loads", handle != 0, true)
            if handle
                DllCall("DestroyIcon", "Ptr", handle)
            data := FileRead(swatchFile, "RAW")
            eq("swatch pixels", Format("{:08X} {:08X}", NumGet(data, 62, "UInt"), NumGet(data, 62 + (16 * 32 + 16) * 4, "UInt")), "FF808080 FFFF8800")
        } finally {
            try DirDelete(dir, true)
            ColorPicker.Chinese := lang, ColorPicker.IniFile := ini, ColorPicker.SwatchDir := swatches
        }
    }

    ; Picking, run as ALTRun runs it on Enter: the magnifier follows the mouse; an arrow key moves it, a click picks (the HEX
    ; copied, a recent color, the notification), Esc cancels (nothing printed). The keys are sent at SendLevel 1: the script's
    ; hotkeys ignore what another AutoHotkey script sends at level 0. Wine's screen reads black, so the color is checked on Windows
    static Pick() {
        eq := (n, a, e) => TestRunner.Equal("ColorPick." n, a, e)
        dir := A_Temp "\ALTRun-Color-pick-test", script := dir "\Color Picker.ahk"
        try DirDelete(dir, true)
        DirCreate(dir)
        FileCopy(A_ScriptDir "\..\docs\scripts\Color Picker.ahk", script)  ; its recent colors are kept next to it
        saved := ClipboardAll(), level := A_SendLevel
        CoordMode("Mouse", "Screen"), MouseGetPos(&mouseX, &mouseY)
        target := Gui("+AlwaysOnTop -Caption +ToolWindow", "ALTRun color pick target"), target.BackColor := "3366CC"
        start(results) {
            env := Map("ALTRUN_ACTION", "run", "ALTRUN_ARG", "pick")
            ChildProcess.Start('"' A_AhkPath '" /ErrorStdOut "' script '" pick', (r) => results.Push(r), {Env: env, KeepStarted: true, TimeoutMs: 20000})
        }
        lensShown() => WinExist("Color Picker.ahk ahk_class AutoHotkeyGUI")
        try {
            target.Show("x100 y100 w200 h200 NoActivate")
            MouseMove(200, 200, 0)
            start(results := [])
            eq("magnifier shown", TestUtil.WaitFor(lensShown, 8000), true)
            Sleep(200)
            SendLevel(1)
            Send("{Right}")
            mouseAt() {
                MouseGetPos(&x)
                return x
            }
            TestUtil.WaitFor(() => mouseAt() = 201, 3000)
            eq("arrow key: 1 pixel", mouseAt(), 201)
            A_Clipboard := ""
            Click()
            eq("picked", TestUtil.WaitFor(() => results.Length, 8000), true)
            r := results.Length ? results[1] : {ExitCode: "", Stdout: "", Stderr: ""}
            color := RegExMatch(r.Stdout, "#[0-9A-F]{6}", &m) ? m[0] : ""
            eq("notification", r.ExitCode "|" RegExReplace(r.Stdout r.Stderr, "#[0-9A-F]{6}|\d+, \d+, \d+", "*"), "0|" (ColorPicker.Chinese ? "已复制 " : "Copied ") "* " Chr(0xB7) " rgb(*)")
            eq("copied, recent", A_Clipboard "|" IniRead(dir "\Color Picker.ini", "Recent", "Colors", ""), color "|" color)
            if (EnvGet("GITHUB_ACTIONS") = "true")
                eq("the color under the mouse", color, "#3366CC")
            eq("magnifier closed", TestUtil.WaitFor(() => !lensShown(), 3000), true)

            start(results := [])
            eq("magnifier shown again", TestUtil.WaitFor(lensShown, 8000), true)
            Sleep(200)
            Send("{Escape}")
            eq("Esc: ended", TestUtil.WaitFor(() => results.Length, 8000), true)
            r := results.Length ? results[1] : {ExitCode: "", Stdout: "", Stderr: ""}
            eq("Esc: nothing printed, nothing kept", r.ExitCode "|" r.Stdout r.Stderr "|" IniRead(dir "\Color Picker.ini", "Recent", "Colors", ""), "0||" color)
        } finally {
            SendLevel(level)
            while (hwnd := lensShown())
                ProcessClose(WinGetPID(hwnd))
            target.Destroy()
            MouseMove(mouseX, mouseY, 0)
            A_Clipboard := saved
            try DirDelete(dir, true)
        }
    }
}
