; @altrun.title          Quick Note
; @altrun.keyword        note
; @altrun.argument       the note
; @altrun.argument_optional true
; @altrun.mode           silent
; @altrun.description    Adds a line with the date and time to a Markdown notes file (Documents\Notes.md unless you choose another), or opens the file
; @altrun.description_zh 把一行带日期时间的笔记追加到 Markdown 笔记文件 (默认 "文档\Notes.md", 可以改), 或打开这个文件
; @altrun.network        none
; @altrun.version        2026.12.31
; @altrun.author         zhugecaomao
;
; Type "note call the client back tomorrow" in ALTRun and press Enter: "- 2026-11-17 16:30 call the client back tomorrow" is
; added at the end of the notes file, which is created when it doesn't exist yet. "note" + Enter completes "note "; Enter again opens
; the file in the program Windows opens it with (ALTRun 2026.12.09 or later: the argument is optional).
; Another file: set NotesFile below, or QUICKNOTE_FILE to its full path in ALTRun's Preferences → Variables.
; A hotkey for this script adds the selected text, and opens the file when nothing is selected. A hotkey to type a note: choose
; "Search in ALTRun" for it, with "note " (and the space) as the text.
#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; run again before the last run ended: no AutoHotkey "already running" prompt
#NoTrayIcon

NotesFile := ""                                     ; e.g. "D:\OneDrive\Notes.md"; empty: QUICKNOTE_FILE, else Documents\Notes.md
Chinese := RegExMatch(A_Language, "i)^(0804|0404|0C04|1004|1404)$") > 0
notes := NotesFile != "" ? NotesFile : EnvGet("QUICKNOTE_FILE") != "" ? EnvGet("QUICKNOTE_FILE") : A_MyDocuments "\Notes.md"
text := Trim(A_Args.Length ? A_Args[1] : "")
SplitPath(notes, &name)
if (text = "") {
    try {
        if !FileExist(notes)
            FileAppend("", notes, "UTF-8-RAW")
        try Run('"' notes '"')
        catch                                                               ; no program for this type of file
            Run('notepad.exe "' notes '"')
    } catch as e {
        FileAppend((Chinese ? "打不开 " : "Can't open ") notes ": " e.Message "`n", "**", "UTF-8-RAW")
        ExitApp(1)
    }
    FileAppend((Chinese ? "已打开 " : "Opened ") name, "*", "UTF-8-RAW")
    ExitApp()
}
try FileAppend("- " FormatTime(, "yyyy-MM-dd HH:mm") " " StrReplace(StrReplace(text, "`r"), "`n", " ") "`n", notes, "UTF-8-RAW")
catch as e {
    FileAppend((Chinese ? "不能写入 " : "Can't write to ") notes ": " e.Message "`n", "**", "UTF-8-RAW")
    ExitApp(1)
}
FileAppend((Chinese ? "已记到 " : "Added to ") name, "*", "UTF-8-RAW")
