; @altrun.title          Menu Commands
; @altrun.keyword        m
; @altrun.mode           filter
; @altrun.filter         altrun
; @altrun.description    Search the menu bar of the program you came from: type part of a command's name, Enter runs it there
; @altrun.description_zh 搜索当前程序的菜单栏: 输入命令名的一部分, 回车在那个程序里执行
; @altrun.network        none
; @altrun.requires       A program with a standard menu bar; ALTRun 2026.11.23 or later
; @altrun.requires_zh    有标准菜单栏的程序; ALTRun 2026.11.23 或更新
; @altrun.version        2026.12.18
; @altrun.author         zhugecaomao
;
; The menu bar of the window you opened ALTRun from, as a list to search: type "m " and part of a command's name (pinyin initials
; too), and Enter runs it in that window, as if you had picked it in the menu. Each row shows where the command is in the menu and
; its shortcut ("File > Recent", "Ctrl+O"), so the shortcut is learned on the way.
; Save it in ALTRun's Scripts folder (Preferences -> Scripts -> Open Scripts Folder). See the Scripts page of ALTRun's wiki.
;
; Works with programs that have a standard Windows menu bar (Notepad4, SumatraPDF, 7-Zip, Total Commander and many classic
; programs). Not with a ribbon (Office), a browser, or a program that draws its own menus (Electron, Qt, the new Windows 11
; Notepad and Paint): they have no menu ALTRun can read, and say so. Commands that are grayed out are listed but don't run;
; a submenu a program fills only when it is opened is empty here. For Total Commander, TC Commands (keyword tc) lists all its
; commands, also those that aren't in its menu.
;
; How it works: ALTRun runs this script once when you type "m " (ALTRUN_ACTION=filter): it reads the menu of the window in
; ALTRUN_HWND (GetMenu, GetMenuItemInfo, GetMenuString) and prints it. Enter runs it again with the window and the command's
; number (ALTRUN_ACTION=run, A_Args[1]): the menu is read again (the command must still be there and not grayed out), then the
; window gets WM_COMMAND, as when the command is picked. A program running as administrator doesn't accept it from ALTRun.

#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; run again before the last run ended: no AutoHotkey "already running" prompt
#NoTrayIcon

if (EnvGet("ALTRUN_ACTION") = "run")
    RunCommand(A_Args.Length ? A_Args[1] : "")
else
    ListCommands(EnvGet("ALTRUN_HWND"))
ExitApp

ListCommands(hwnd) {
    try hwnd := Integer(hwnd)
    catch
        hwnd := 0
    if !(hwnd && WinExist("ahk_id " hwnd))
        return Hint("Open ALTRun from a program's window, then type m", "Menu Commands lists the menu bar of the window you came from")
    name := ProgramName(hwnd), exe := ""
    try exe := WinGetProcessPath("ahk_id " hwnd)
    menu := DllCall("GetMenu", "Ptr", hwnd, "Ptr")
    if !(menu && DllCall("IsMenu", "Ptr", menu))
        return Hint(name " has no menu bar to list", "Ribbons, browsers and programs that draw their own menus have none; classic programs do")
    commands := []
    ReadMenu(menu, [], commands)
    out := ""
    if RegExMatch(EnvGet("ALTRUN_PROCESS"), "i)^TOTALCMD(64)?\.EXE$")       ; the TC Commands script knows them all
        out .= Item("Total Commander: tc lists all its commands", "The TC Commands script in the script library", "", "", "tc", "", false)
    for command in commands {
        subtitle := (command.Checked ? Chr(0x2713) " " : "") Join(command.Path, " " Chr(0x203A) " ")
            . (command.Keys != "" ? Dot() command.Keys : "") . (command.Grayed ? Dot() "not available now" : "")
        out .= (out != "" ? ",`n" : "") Item(command.Title, subtitle, hwnd "/" command.Id, exe
            , command.Title " " Join(command.Path, " ") " " command.Keys, name ">" Join(command.Path, ">") ">" command.Title, !command.Grayed)
    }
    if !commands.Length
        return Hint(name " draws its menu itself: nothing to list", "Its menu bar has no items Windows can read")
    FileAppend('{"items": [' out ']}', "*", "UTF-8-RAW")
}

; The commands of a menu and its submenus -> commands: [{Title, Keys, Path, Id, Grayed, Checked}], in menu order. path: the
; names of the menus above it
ReadMenu(menu, path, commands) {
    count := DllCall("GetMenuItemCount", "Ptr", menu, "Int")
    if (count <= 0 || path.Length >= 8 || (MenuStyle(menu) & 0x08000000))  ; MNS_NOTIFYBYPOS: its items are told by position (WM_MENUCOMMAND), not run here
        return
    Loop count {
        info := ItemInfo(menu, A_Index - 1)
        if (!IsObject(info) || (info.Type & 0x804))                         ; MFT_SEPARATOR, MFT_BITMAP; an owner-drawn item counts when it has a text (Total Commander draws them all)
            continue
        text := ItemText(menu, A_Index - 1)
        tab := InStr(text, "`t")
        title := CleanText(tab ? SubStr(text, 1, tab - 1) : text), keys := tab ? Trim(SubStr(text, tab + 1)) : ""
        if (title = "")
            continue
        if info.Sub {
            if !(info.State & 0x3)                                          ; a grayed-out submenu: none of it can be picked
                ReadMenu(info.Sub, Append(path, title), commands)
            continue
        }
        commands.Push({Title: title, Keys: keys, Path: path, Id: info.Id, Grayed: (info.State & 0x3) != 0, Checked: (info.State & 0x8) != 0})
    }
}

Append(list, value) => (copy := list.Clone(), copy.Push(value), copy)

; MENUITEMINFOW of the item at pos -> {Type, State, Id, Sub}, or "" when it can't be read
ItemInfo(menu, pos) {
    subOffset := (A_PtrSize = 8) ? 24 : 20                                  ; after cbSize, fMask, fType, fState, wID (aligned)
    info := Buffer(subOffset + 7 * A_PtrSize, 0)
    NumPut("UInt", info.Size, info, 0), NumPut("UInt", 0x107, info, 4)     ; MIIM_FTYPE | MIIM_STATE | MIIM_ID | MIIM_SUBMENU
    if !DllCall("GetMenuItemInfoW", "Ptr", menu, "UInt", pos, "Int", true, "Ptr", info)
        return ""
    return {Type: NumGet(info, 8, "UInt"), State: NumGet(info, 12, "UInt"), Id: NumGet(info, 16, "UInt"), Sub: NumGet(info, subOffset, "Ptr")}
}

ItemText(menu, pos) {
    length := DllCall("GetMenuStringW", "Ptr", menu, "UInt", pos, "Ptr", 0, "Int", 0, "UInt", 0x400, "Int")   ; MF_BYPOSITION
    if (length <= 0)
        return ""
    text := Buffer((length + 1) * 2, 0)
    DllCall("GetMenuStringW", "Ptr", menu, "UInt", pos, "Ptr", text, "Int", length + 1, "UInt", 0x400, "Int")
    return StrGet(text, "UTF-16")
}

MenuStyle(menu) {
    info := Buffer(A_PtrSize = 8 ? 40 : 28, 0)                               ; MENUINFO
    NumPut("UInt", info.Size, info, 0), NumPut("UInt", 0x10, info, 4)       ; MIM_STYLE
    return DllCall("GetMenuInfo", "Ptr", menu, "Ptr", info) ? NumGet(info, 8, "UInt") : 0
}

; "&File" -> "File", "Save &As..." -> "Save As...", "文件(&F)" -> "文件", "Copy && Paste" -> "Copy & Paste"
CleanText(text) {
    text := RegExReplace(text, "\s*\(&[^&\s]\)", "")
    return Trim(StrReplace(StrReplace(StrReplace(text, "&&", Chr(1)), "&"), Chr(1), "&"))
}

RunCommand(arg) {
    if !RegExMatch(arg, "^(\d+)/(\d+)$", &m)
        Fail("Not a menu command: " arg)
    hwnd := Integer(m[1]), id := Integer(m[2])
    if !WinExist("ahk_id " hwnd)
        Fail("The window was closed")
    menu := DllCall("GetMenu", "Ptr", hwnd, "Ptr")
    state := menu ? DllCall("GetMenuState", "Ptr", menu, "UInt", id, "UInt", 0, "UInt") : 0xFFFFFFFF   ; MF_BYCOMMAND: in the submenus too
    if (state = 0xFFFFFFFF || (state & 0x10))                               ; not there anymore, or a submenu (MF_POPUP)
        Fail("The command isn't in the menu anymore")
    if (state & 0x3)                                                        ; MF_GRAYED | MF_DISABLED
        Fail("The command isn't available now")
    if !WinActive("ahk_id " hwnd) {                                         ; ALTRun was closed: its window comes back to the front
        WinActivate("ahk_id " hwnd)
        try WinWaitActive("ahk_id " hwnd, , 1)
    }
    try PostMessage(0x111, id, 0, , "ahk_id " hwnd)                         ; WM_COMMAND from a menu; posted: a command opening a dialog doesn't hold this script
    catch
        Fail("The command couldn't be sent (does the program run as administrator?)")
}

ProgramName(hwnd) {
    name := ""
    try name := WinGetProcessName("ahk_id " hwnd)
    return (name != "") ? RegExReplace(name, "i)\.exe$") : "This window"
}

Join(list, separator) {
    text := ""
    for each in list
        text .= (A_Index > 1 ? separator : "") each
    return text
}

Dot() => "  " Chr(0xB7) "  "                                                ; between the parts of a subtitle

Hint(title, subtitle) => FileAppend('{"items": [' Item(title, subtitle, "", "", title, "", false) ']}', "*", "UTF-8-RAW")

Item(title, subtitle, arg, icon, match, uid, valid) => '{"title": ' Json(title) ', "subtitle": ' Json(subtitle)
    . (valid ? ', "arg": ' Json(arg) ', "type": "script", "uid": ' Json(uid) : ', "valid": false') ', "match": ' Json(match)
    . (icon != "" ? ', "icon": ' Json(icon) : "") "}"

Json(text) => '"' StrReplace(StrReplace(StrReplace(StrReplace(StrReplace(text, "\", "\\"), '"', '\"'), "`t", " "), "`r", ""), "`n", " ") '"'

Fail(message) {                                                             ; ALTRun shows the first line of standard error
    FileAppend(message "`n", "**", "UTF-8-RAW")
    ExitApp(1)
}
