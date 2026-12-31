;===============================================================================
; SaveCheck.ahk - a picture saved where the disk is full (Src\Extensions\Screenshot\Picture.ahk, Save) (AutoHotkey v2)
;-------------------------------------------------------------------------------
; On a disk of its own, a file of 8 MB (diskpart, needs administrator rights): the picture that was there stays as it was, and no half of the
; new one is left. Run by ScreenshotCheck (part "options"); also on its own.
; Arguments: the file for the results, else they are printed; a folder on a disk with about 300 KB free, instead of the disk made here.
; The exit code is the number that failed.
;===============================================================================
#Requires AutoHotkey v2.0
#Include ..\..\Src\Extensions\Screenshot\Screenshot.ahk

failed := 0, results := A_Args.Length ? A_Args[1] : "*", disk := A_Temp "\ALTRun SaveCheck.vhd", dir := (A_Args.Length > 1) ? A_Args[2] : ""
if (results != "*" && FileExist(results))
    FileDelete(results)
OnError((e, *) => (Result("no error", false, e.Message " " e.Extra " line " e.Line), ExitApp(failed)))   ; no message box, nobody would close it
if (dir = "") {
    try FileDelete(disk)
    DiskPart("create vdisk file=`"" disk "`" maximum=8 type=fixed`nselect vdisk file=`"" disk "`"`nattach vdisk`ncreate partition primary`nformat fs=fat quick`nassign letter=S")
    dir := "S:", OnExit((*) => (DiskPart("select vdisk file=`"" disk "`"`ndetach vdisk"), Deleted(disk), 0))
    if !DirExist("S:\")
        Result("a small disk", false, "diskpart made none"), ExitApp(failed)
    filler := FileOpen("S:\filler.bin", "w"), DllCall("GetDiskFreeSpaceExW", "Str", "S:\", "Int64*", &room := 0, "Ptr", 0, "Ptr", 0)
    filler.Length := room - 300 * 1024, filler.Close()
}
small := Picture(20, 20), large := Picture(700, 500)                       ; of noise: 1 MB in each type
Loop large.W * large.H
    NumPut("UInt", Random(0, 0xFFFFFF), large.Bits, (A_Index - 1) * 4)
for ext in ["png", "jpg", "bmp"] {
    target := dir "\Plan." ext, went := large.Save(target, 100)
    Result(ext ": the disk is full, nothing left", !went && Files() = "" && InStr(large.Fault, "Windows "), Files() "(" large.Fault ")")
    went := small.Save(target), before := Files(), Result(ext ": a small one", went && TextTools.Match(before, "^Plan\." ext " \d+ $"), before small.Fault)
    went := large.Save(target, 100), Result(ext ": over it, the disk is full: as it was", !went && Files() = before, Files())
    held := FileOpen(target, "r-d"), went := small.Save(target), held.Close()   ; the file can't be renamed or deleted then, only written
    Result(ext ": over it, while a program has it open", went && Files() = before, Files() small.Fault)
    FileDelete(target)
}
ExitApp(failed)

Files() {
    text := ""
    loop files dir "\Plan*"
        text .= A_LoopFileName " " A_LoopFileSize " "
    return text
}
Result(name, ok, info) {
    global failed += !ok
    FileAppend((ok ? "PASS " : "FAIL ") name "  (" info ")`n", results)
}
DiskPart(commands) {
    list := A_Temp "\ALTRun SaveCheck.txt"
    try FileDelete(list)
    FileAppend(commands, list), RunWait('diskpart /s "' list '"', , "Hide"), Deleted(list)
}
Deleted(path) {                                                             ; Windows may hold it for a moment longer
    Loop 30 {
        try return FileDelete(path)
        Sleep(100)
    }
}
