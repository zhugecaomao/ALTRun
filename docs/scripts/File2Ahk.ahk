; @altrun.title          File2Ahk
; @altrun.keyword        file2ahk
; @altrun.argument       file path
; @altrun.argument_optional true
; @altrun.mode           window
; @altrun.selection      File
; @altrun.description    Turn any file into AutoHotkey v2 code that writes it back out, to carry an icon, DLL or other file inside a script
; @altrun.description_zh 把任意文件转成 AutoHotkey v2 代码, 运行时还原成文件, 用来把图标、DLL 等文件带在脚本里
; @altrun.network        none
; @altrun.version        2026.12.14
; @altrun.author         zhugecaomao
;
; Type "file2ahk", or select a file and choose File2Ahk in the actions panel (Ctrl+Alt+\); a file can also be dropped on the
; window. It makes two functions, to paste into a script or save as a .ahk file to #Include:
;   Extract_<Name>(destPath, overwrite := true)   writes the file; false when it exists and overwrite is false
;   <Name>_Info()                                 {Size, Name, Ext} of the file
; The file is kept as Base64 (about 4/3 of its size) and decoded with Windows' Crypt32. Based on the idea of File2Ahk by
; Robert Eding (AutoHotkey v1), written anew for v2.
#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; run again before the last run ended: no AutoHotkey "already running" prompt

if (A_LineFile = A_ScriptFullPath)                                          ; run as a program; ALTRun's tests #Include this file instead
    File2AhkWindow.Open(A_Args.Length ? A_Args[1] : "")

class File2Ahk {
    static LineWidth := 76                                                  ; Base64 characters on each line of the code
    static ChunkLines := 1000                                               ; lines in one string literal: AutoHotkey (2.0.33) runs out of stack
                                                                            ; loading a script with one of about 2 million characters (1.5 MB of file)
    static WarnSize := 5 * 1024 * 1024                                      ; asks first above this: the code is about 4/3 as large

    ; A function name from a file name: what AutoHotkey doesn't allow in a name becomes "_" (non-ASCII letters, Chinese
    ; included, are allowed); "_" before a leading digit; "File" when nothing is left
    static SuggestName(path) {
        SplitPath(path, , , , &stem)
        name := RegExReplace(stem, "[\x00-\x2F\x3A-\x40\x5B-\x5E\x60\x7B-\x7F]", "_")
        if (name = "" || RegExMatch(name, "^_*$"))
            return "File"
        return RegExMatch(name, "^\d") ? "_" name : name
    }

    static IsValidName(name) => RegExMatch(name, "^(?:[A-Za-z_]|[^\x00-\x7F])(?:\w|[^\x00-\x7F])*$") > 0

    ; The code for the file at path (an Error when it can't be read)
    static Code(path, name) {
        data := FileRead(path, "RAW")
        size := data.Size
        if !size
            throw ValueError("The file is empty")
        b64 := File2Ahk.Base64(data)
        SplitPath(path, &fileName, , &ext)
        lines := ""                                                         ; the string literals: a few lines each, joined with .=
        VarSetStrCapacity(&lines, StrLen(b64) + StrLen(b64) // File2Ahk.LineWidth * 2 + 1024)
        Loop Ceil(StrLen(b64) / File2Ahk.LineWidth) {
            if (Mod(A_Index - 1, File2Ahk.ChunkLines) = 0)
                lines .= (A_Index = 1 ? "    b64 := `"`r`n" : "    )`"`r`n    b64 .= `"`r`n") "    (Join`r`n"
            lines .= SubStr(b64, (A_Index - 1) * File2Ahk.LineWidth + 1, File2Ahk.LineWidth) "`r`n"
        }
        q := (s) => '"' StrReplace(StrReplace(s, "``", "````"), '"', '``"') '"'   ; an AutoHotkey string literal
        return "; Made by File2Ahk from " fileName " (" size " bytes)`r`n"
            . name "_Info() => {Size: " size ", Name: " q(fileName) ", Ext: " q(ext) "}`r`n`r`n"
            . "Extract_" name "(destPath, overwrite := true) {`r`n"
            . "    if (!overwrite && FileExist(destPath))`r`n"
            . "        return false`r`n"
            . lines
            . "    )`"`r`n"
            . "    buf := Buffer(" size "), n := buf.Size`r`n"
            . "    if !DllCall(`"Crypt32\CryptStringToBinaryW`", `"Str`", b64, `"UInt`", 0, `"UInt`", 1, `"Ptr`", buf, `"UInt*`", &n, `"Ptr`", 0, `"Ptr`", 0) || n != buf.Size`r`n"
            . "        throw OSError(A_LastError, -1, `"Base64 decoding failed`")`r`n"
            . "    f := FileOpen(destPath, `"w`")                    `; the file is replaced only now, with the data decoded`r`n"
            . "    f.RawWrite(buf), f.Close()`r`n"
            . "    return true`r`n"
            . "}`r`n"
    }

    static Base64(buf) {
        static flags := 0x40000001                                          ; CRYPT_STRING_BASE64 | CRYPT_STRING_NOCRLF
        if !DllCall("Crypt32\CryptBinaryToStringW", "Ptr", buf, "UInt", buf.Size, "UInt", flags, "Ptr", 0, "UInt*", &chars := 0)
            throw OSError()
        out := Buffer(chars * 2)
        if !DllCall("Crypt32\CryptBinaryToStringW", "Ptr", buf, "UInt", buf.Size, "UInt", flags, "Ptr", out, "UInt*", &chars)
            throw OSError()
        return StrGet(out, chars, "UTF-16")
    }
}

class File2AhkWindow {
    static Title := "File2Ahk"
    static Chinese := RegExMatch(A_Language, "i)^(0804|0404|0C04|1004|1404)$") > 0

    ; Opens the window, with the file given when there is one; without one, an open window comes to the front instead
    static Open(file := "") {
        T := (en, zh) => File2AhkWindow.Chinese ? zh : en                   ; the window's text in the system's language
        if (file = "" && WinExist(File2AhkWindow.Title " ahk_class AutoHotkeyGUI")) {
            WinActivate()
            ExitApp()
        }
        g := Gui("-MaximizeBox", File2AhkWindow.Title)
        g.SetFont("s10", "Segoe UI")
        g.AddText("xm", T("Source file:", "源文件:"))
        edFile := g.AddEdit("xm w360 r1")
        g.AddButton("x+6 yp-1 w70", T("Browse...", "浏览...")).OnEvent("Click", Browse)
        g.AddText("xm", T("Function name (letters, digits and _, not starting with a digit):", "函数名 (字母、数字和下划线, 不能以数字开头):"))
        edName := g.AddEdit("xm w436 r1")
        btnSave := g.AddButton("xm w140 Default", T("Save as .ahk...", "保存为 .ahk..."))
        btnCopy := g.AddButton("x+8 w140", T("Copy", "复制到剪贴板"))
        status := g.AddText("xm w436 cGray")
        btnSave.OnEvent("Click", (*) => Convert("save"))
        btnCopy.OnEvent("Click", (*) => Convert("copy"))
        edFile.OnEvent("Change", (*) => Suggest())
        g.OnEvent("DropFiles", (gui, ctrl, files, *) => SetFile(files[1]))
        g.OnEvent("Close", (*) => ExitApp())
        g.OnEvent("Escape", (*) => ExitApp())
        suggested := ""                                                     ; the name suggested last: replaced when the file changes, a name typed by hand isn't
        if (file != "")
            SetFile(file)
        g.Show()
        return

        Browse(*) {
            if ((chosen := FileSelect(1, edFile.Value, T("Choose the file to convert", "选择要转换的文件"))) != "")
                SetFile(chosen)
        }

        SetFile(chosen) {
            edFile.Value := chosen
            Suggest()
        }

        Suggest() {
            if (edName.Value = "" || edName.Value = suggested)
                edName.Value := suggested := File2Ahk.SuggestName(Trim(edFile.Value))
        }

        Convert(mode) {
            source := Trim(edFile.Value, " `t`""), name := Trim(edName.Value)   ; a path pasted in quotes too
            if (!FileExist(source) || InStr(FileExist(source), "D"))
                return Fail(T("The source file isn't there, or it is a folder.", "找不到源文件, 或选的是文件夹."))
            if !File2Ahk.IsValidName(name)
                return Fail(T("Not a valid function name.", "函数名不合法."))
            if !(size := FileGetSize(source))
                return Fail(T("The source file is empty.", "源文件是空的."))
            if (size > File2Ahk.WarnSize && MsgBox(Format(T("The file is {} MB: the code will be about {} MB. Go on?", "文件有 {} MB, 生成的代码约 {} MB, 继续吗?"), Round(size / 1048576, 1), Round(size / 786432, 1)), File2AhkWindow.Title, "YesNo Icon! Owner" g.Hwnd) != "Yes")
                return
            status.Value := T("Converting...", "转换中...")
            started := A_TickCount
            try code := File2Ahk.Code(source, name)
            catch as e
                return Fail(T("Can't convert: ", "转换失败: ") e.Message)
            if (mode = "copy") {
                A_Clipboard := code
                return status.Value := Format(T("Copied ({} s).", "已复制到剪贴板 ({} 秒)."), Round((A_TickCount - started) / 1000, 2))
            }
            SplitPath(source, , &dir)
            out := FileSelect("S16", dir "\" name ".ahk", T("Save the functions", "保存生成的函数"), T("AutoHotkey script (*.ahk)", "AHK 脚本 (*.ahk)"))
            if (out = "")
                return status.Value := ""
            if !RegExMatch(out, "i)\.ahk$")
                out .= ".ahk"
            try {
                f := FileOpen(out, "w", "UTF-8")                            ; replaces a file there (Save As asked first)
                f.Write(code), f.Close()
            } catch as e
                return Fail(T("Can't save: ", "保存失败: ") e.Message)
            status.Value := T("Saved: ", "已保存: ") out
        }

        Fail(message) {
            status.Value := ""
            MsgBox(message, File2AhkWindow.Title, "Icon! Owner" g.Hwnd)
        }
    }
}
