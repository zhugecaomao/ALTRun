;===============================================================================
; File2AhkTests.ahk - the script library's File2Ahk.ahk (docs\scripts): function names, and the code it makes written back out
;-------------------------------------------------------------------------------
; Included by Tests\RunTests.ahk, which also #Includes the script: it opens its window only when run as a program.
; Every static method whose name doesn't start with "_" is a test; each one must put back the shared state it changes.
;===============================================================================
class File2AhkTests {
    ; Names from file names: ASCII punctuation and spaces become "_", non-ASCII letters stay (AutoHotkey allows them)
    static Names() {
        eq := (n, a, e) => TestRunner.Equal("File2Ahk." n, a, e)
        names := ""
        for sample in ["C:\x\logo.png", "C:\x\my icon-2.ico", "C:\x\7zip.dll", "D:\图标 (新).ico", "C:\x\...", "C:\x\noext"]
            names .= File2Ahk.SuggestName(sample) "|"
        eq("suggested from the file name", names, "logo|my_icon_2|_7zip|图标__新_|File|noext|")
        valid := ""
        for name in ["logo", "_7zip", "图标", "a1_b", "7zip", "my-icon", "a b", "", "a.b"]
            valid .= File2Ahk.IsValidName(name)
        eq("valid names", valid, "111100000")
    }

    ; The code written to a script and run by AutoHotkey: the file comes back byte for byte, for sizes around the Base64 groups, one
    ; over two string literals, and 1.7 MB (as one string literal of 2.3 million characters it made AutoHotkey 2.0.33 run out of
    ; stack loading the script); Info; overwrite := false leaves the file there
    static RoundTrip() {
        eq := (n, a, e) => TestRunner.Equal("File2Ahk.RoundTrip." n, a, e)
        dir := A_Temp "\ALTRunTest-File2Ahk-" A_TickCount
        DirCreate(dir)
        try {
            for size in [1, 2, 3, 57, 58, 76000, 1700000] {
                source := dir "\sample ``" size ".bin", out := dir "\out.bin"     ; a backtick in the name: Info's string literal
                data := Buffer(size)
                Loop size
                    NumPut("UChar", Mod(A_Index * 151 + size, 256), data, A_Index - 1)
                f := FileOpen(source, "w"), f.RawWrite(data), f.Close()
                script := dir "\run.ahk", result := dir "\result.txt"
                f := FileOpen(script, "w", "UTF-8")
                f.Write("#Requires AutoHotkey v2.0`r`n#NoTrayIcon`r`n" File2Ahk.Code(source, "Sample")
                    . "info := Sample_Info()`r`n"
                    . "FileAppend(Extract_Sample(A_Args[1]) `"|`" Extract_Sample(A_Args[1], false) `"|`" info.Size `"|`" info.Name `"|`" info.Ext, A_Args[2], `"UTF-8`")`r`n")
                f.Close()
                code := RunWait('"' A_AhkPath '" /ErrorStdOut "' script '" "' out '" "' result '"', dir, "Hide")
                got := FileExist(result) ? FileRead(result, "UTF-8") : "(no result)"
                eq(size " bytes: run", code " " got, "0 1|0|" size "|sample ``" size ".bin|bin")
                same := FileExist(out) && FileGetSize(out) = size
                    && DllCall("ntdll\RtlCompareMemory", "Ptr", FileRead(out, "RAW"), "Ptr", data, "UPtr", size, "UPtr") = size
                eq(size " bytes: the same bytes", same, true)
                for written in [out, result]
                    try FileDelete(written)
            }
            ; a source that can't be read and an empty one
            err := ""
            try File2Ahk.Code(dir "\missing.bin", "X")
            catch as e
                err .= Type(e) "|"
            FileAppend("", dir "\empty.bin")
            try File2Ahk.Code(dir "\empty.bin", "X")
            catch as e
                err .= Type(e)
            eq("missing / empty file", err, "OSError|ValueError")
        } finally
            try DirDelete(dir, true)
    }
}
