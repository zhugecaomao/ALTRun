;===============================================================================
; MenuProvider.ahk - Menu Search: the menu bar of the program you came from, as a list to search (AutoHotkey v2)
;-------------------------------------------------------------------------------
; "m " lists the commands in the menu bar of the window that was in front before ALTRun was shown (App.PreviousWindow), "m word"
; filters them by the name, the menus above it and the shortcut (pinyin initials too); Enter runs one in that window, as if it was
; picked in the menu (Run: WM_COMMAND with its id, posted once the window is back in front). Each row: the command, then where it is
; in the menu and its shortcut ("File › Recent  ·  Ctrl+O"), with a check mark when it is checked. Grayed-out commands are listed
; but can't run; a grayed-out submenu is left out.
; What counts (ReadMenu): items with a text, also owner-drawn ones (Total Commander draws all of its items, and Windows still keeps
; their text). Separators, bitmaps, items without a text and menus told by position (MNS_NOTIFYBYPOS) aren't listed; a submenu a
; program fills only when it opens is empty here. A ribbon (Office), a browser or a program drawing its own menu bar (Electron, Qt,
; the new Notepad) has none: a hint row says so. In Total Commander a row points to the TC Commands script (keyword tc) when it is
; installed: it lists all of TC's commands. A program running as administrator doesn't take WM_COMMAND from ALTRun (UIPI): Run says so.
; The menu is read once per window within CacheMs (typing doesn't read it again); not in Recent (RecentProvider.Skip); commands chosen
; before rank higher (Uid: the program and the command's place). Until 2026.12.16.25 this was the library script Menu Commands.
;
; Settings (ALTRun.json -> Features.Menu): Enabled / Keyword
;===============================================================================

class MenuProvider {
    static Id := "Menu"
    static CacheMs := 3000
    static MaxItems := 2000                                                 ; Total Commander: about 100; menus of thousands are not read on
    static Icon := "res:shell32.dll,-16788"                                 ; as "Windows Context Menu" (ResultActions.ShellMenuIcon)
    static NotifyFn := (text) => App.Notify(text)                          ; replaced in tests
    static _cache := {Hwnd: 0, Time: 0, Commands: []}

    static Init() {
    }

    static Search(query) {
        if !query.MatchKeyword([AppSettings.Feature("Menu")["Keyword"]], &rest, &keyword)
            return []
        if !query.HasRest                                                   ; "m" alone: the keyword's hint, Enter completes "m "
            return [ResultItem.KeywordHint(I18n.T("MenuSearch.Keyword"), keyword, MenuProvider.Icon)]
        hwnd := App.PreviousWindow
        if !(hwnd && WinExist("ahk_id " hwnd))
            return [MenuProvider._Hint(I18n.T("MenuSearch.NoWindow", keyword), I18n.T("MenuSearch.NoWindowHint"), MenuProvider.Icon)]
        program := MenuProvider.ProgramName(hwnd), exe := ""
        try exe := WinGetProcessPath("ahk_id " hwnd)
        icon := (exe != "") ? exe : MenuProvider.Icon
        bar := DllCall("GetMenu", "Ptr", hwnd, "Ptr")
        if !(bar && DllCall("IsMenu", "Ptr", bar))
            return [MenuProvider._Hint(I18n.T("MenuSearch.NoMenu", program), I18n.T("MenuSearch.NoMenuHint"), icon)]
        commands := MenuProvider.Commands(hwnd, bar)
        results := []
        if TextTools.Match(exe, "i)\\TOTALCMD(64)?\.EXE$") && (tc := MenuProvider._TcKeyword()) != ""   ; the TC Commands script knows them all
            results.Push(ResultItem(I18n.T("MenuSearch.TC", tc), I18n.T("MenuSearch.TCHint"), {Icon: icon, Valid: false, AutoComplete: tc " ", Score: 2000, Exclusive: true}))
        if !commands.Length {
            results.Push(MenuProvider._Hint(I18n.T("MenuSearch.Empty", program), I18n.T("MenuSearch.EmptyHint"), icon))
            return results
        }
        needle := StrLower(Trim(rest)), scores := Map()
        for index, command in commands {
            score := (needle = "") ? 1000 - index * 0.01 : FuzzyMatcher.BestKey(needle, command.Keys)
            if (score > 0)
                scores[index] := score
        }
        for index in FuzzyMatcher.TopIndexes(scores, MenuProvider.MaxItems)
            results.Push(MenuProvider.ItemFor(commands[index], hwnd, program, icon, scores[index]))
        return results
    }

    static ItemFor(command, hwnd, program, icon, score) {
        dot := "  " Chr(0xB7) "  ", id := command.Id
        subtitle := (command.Checked ? Chr(0x2713) " " : "") TextTools.JoinList(command.Path, " " Chr(0x203A) " ")
            . (command.Shortcut != "" ? dot command.Shortcut : "") . (command.Grayed ? dot I18n.T("MenuSearch.Unavailable") : "")
        return ResultItem(command.Title, subtitle, {
            Icon: icon, Score: score, Exclusive: true, Valid: !command.Grayed, Source: command,
            Uid: "menu:" StrLower(program) ">" TextTools.JoinList(command.Path, ">") ">" command.Title,   ; the same command in the same program each time
            RunTitle: I18n.T("MenuSearch.RunTitle"), OnRun: (*) => MenuProvider.Run(hwnd, id, command.Owner)
        })
    }

    ; The commands of hwnd's menu bar, read again after CacheMs or for another window: [{Title, Shortcut, Path, Id, Grayed, Checked, Keys}]
    static Commands(hwnd, menu) {
        cache := MenuProvider._cache
        if (cache.Hwnd = hwnd && A_TickCount - cache.Time < MenuProvider.CacheMs)
            return cache.Commands
        commands := []
        MenuProvider._initUntil := A_TickCount + MenuProvider.InitTotalMs
        MenuProvider.InitMenu(hwnd, 0x116, menu, 0)                         ; WM_INITMENU: the menu bar is about to be used
        MenuProvider.ReadMenu(menu, [], commands, hwnd)
        for command in commands {
            place := TextTools.JoinList(command.Path, " ")
            command.Keys := [FuzzyMatcher.Key(command.Title), FuzzyMatcher.Key(command.Title " " place " " command.Shortcut), FuzzyMatcher.PinyinKey(command.Title)
                , FuzzyMatcher.PinyinKey(command.Title " " place)]
        }
        MenuProvider._cache := {Hwnd: hwnd, Time: A_TickCount, Commands: commands}
        return commands
    }

    ; The commands of a menu and its submenus -> commands: [{Title, Shortcut, Path, Id, Grayed, Checked, Owner}], in menu order. above:
    ; the names of the menus above it. With hwnd, each submenu is first announced to the window (WM_INITMENUPOPUP) as when it opens:
    ; many programs (all MFC ones: ON_UPDATE_COMMAND_UI) gray out and check their items only then, so without it the states were
    ; those of the last time the menu was opened (a Paste grayed out with text on the clipboard: Enter refused it), and menus they
    ; fill only then ("recent files") were empty. Owner: {Menu, Pos} of the submenu the command is in, announced again before it runs
    static ReadMenu(menu, above, commands, hwnd := 0, owner := "") {
        count := DllCall("GetMenuItemCount", "Ptr", menu, "Int")
        if (count <= 0 || above.Length >= 8 || (MenuProvider.MenuStyle(menu) & 0x08000000))   ; MNS_NOTIFYBYPOS: its items are told by position (WM_MENUCOMMAND), not run here
            return
        Loop count {
            if (commands.Length >= MenuProvider.MaxItems)
                return
            info := MenuProvider.ItemInfo(menu, A_Index - 1)
            if (!IsObject(info) || (info.Type & 0x804))                     ; MFT_SEPARATOR, MFT_BITMAP; an owner-drawn item counts when it has a text
                continue
            text := MenuProvider.ItemText(menu, A_Index - 1)
            tab := InStr(text, "`t")
            title := MenuProvider.CleanText(tab ? SubStr(text, 1, tab - 1) : text), shortcut := tab ? Trim(SubStr(text, tab + 1)) : ""
            if (title = "")
                continue
            if info.Sub {
                if !(info.State & 0x3) {                                    ; a grayed-out submenu: none of it can be picked
                    sub := {Menu: info.Sub, Pos: A_Index - 1}
                    MenuProvider.InitMenu(hwnd, 0x117, sub.Menu, sub.Pos)
                    MenuProvider.ReadMenu(sub.Menu, MenuProvider._Append(above, title), commands, hwnd, sub)
                }
                continue
            }
            commands.Push({Title: title, Shortcut: shortcut, Path: above, Id: info.Id, Grayed: (info.State & 0x3) != 0, Checked: (info.State & 0x8) != 0
                , Owner: owner})
        }
    }

    static _Append(list, value) => (copy := list.Clone(), copy.Push(value), copy)

    ; WM_INITMENU (0x116) / WM_INITMENUPOPUP (0x117, lParam: the submenu's position in its menu) to hwnd, waiting at most 200 ms (not at
    ; all for a program that doesn't respond). After one that fails (a hung or slow program, one running as administrator), or when they took
    ; InitTotalMs together (150 ms for each of 25 menus held ALTRun for almost 4 s), none more until the menu is read again: the states
    ; are then read as they are, as before; Run asks again for the menu its command is in
    static InitTotalMs := 500, _initUntil := 0
    static InitMenu(hwnd, msg, menu, pos) {
        if (!hwnd || A_TickCount >= MenuProvider._initUntil)
            return
        if !DllCall("SendMessageTimeoutW", "Ptr", hwnd, "UInt", msg, "Ptr", menu, "Ptr", pos & 0xFFFF, "UInt", 0x2, "UInt", 200, "Ptr*", &result := 0, "Ptr")   ; SMTO_ABORTIFHUNG
            MenuProvider._initUntil := 0
    }

    ; MENUITEMINFOW of the item at pos -> {Type, State, Id, Sub}, or "" when it can't be read
    static ItemInfo(menu, pos) {
        subOffset := (A_PtrSize = 8) ? 24 : 20                              ; after cbSize, fMask, fType, fState, wID (aligned)
        info := Buffer(subOffset + 7 * A_PtrSize, 0)
        NumPut("UInt", info.Size, info, 0), NumPut("UInt", 0x107, info, 4)  ; MIIM_FTYPE | MIIM_STATE | MIIM_ID | MIIM_SUBMENU
        if !DllCall("GetMenuItemInfoW", "Ptr", menu, "UInt", pos, "Int", true, "Ptr", info)
            return ""
        return {Type: NumGet(info, 8, "UInt"), State: NumGet(info, 12, "UInt"), Id: NumGet(info, 16, "UInt"), Sub: NumGet(info, subOffset, "Ptr")}
    }

    static ItemText(menu, pos) {
        length := DllCall("GetMenuStringW", "Ptr", menu, "UInt", pos, "Ptr", 0, "Int", 0, "UInt", 0x400, "Int")   ; MF_BYPOSITION
        if (length <= 0)
            return ""
        text := Buffer((length + 1) * 2, 0)
        DllCall("GetMenuStringW", "Ptr", menu, "UInt", pos, "Ptr", text, "Int", length + 1, "UInt", 0x400, "Int")
        return StrGet(text, "UTF-16")
    }

    static MenuStyle(menu) {
        info := Buffer(A_PtrSize = 8 ? 40 : 28, 0)                          ; MENUINFO
        NumPut("UInt", info.Size, info, 0), NumPut("UInt", 0x10, info, 4)   ; MIM_STYLE
        return DllCall("GetMenuInfo", "Ptr", menu, "Ptr", info) ? NumGet(info, 8, "UInt") : 0
    }

    ; "&File" -> "File", "Save &As..." -> "Save As...", "文件(&F)" -> "文件", "Copy && Paste" -> "Copy & Paste"
    static CleanText(text) {
        text := TextTools.Replace(text, "\s*\(&[^&\s]\)", "")
        return Trim(StrReplace(StrReplace(StrReplace(text, "&&", Chr(1)), "&"), Chr(1), "&"))
    }

    ; Enter: the command must still be in the menu and not grayed out (read again by its id, also in the submenus; its submenu, owner,
    ; announced to the window first, as when it opens); the window comes back to the front, then gets WM_COMMAND as when the command
    ; is picked (posted: a command opening a dialog doesn't hold ALTRun)
    static Run(hwnd, id, owner := "") {
        if !WinExist("ahk_id " hwnd)
            return (MenuProvider.NotifyFn.Call(I18n.T("Win.Gone")), false)
        bar := DllCall("GetMenu", "Ptr", hwnd, "Ptr")
        if (bar && IsObject(owner)) {
            MenuProvider._initUntil := A_TickCount + MenuProvider.InitTotalMs
            MenuProvider.InitMenu(hwnd, 0x116, bar, 0)
            MenuProvider.InitMenu(hwnd, 0x117, owner.Menu, owner.Pos)
        }
        state := bar ? DllCall("GetMenuState", "Ptr", bar, "UInt", id, "UInt", 0, "UInt") : 0xFFFFFFFF   ; MF_BYCOMMAND
        if (state = 0xFFFFFFFF || (state & 0x10))                           ; not there anymore, or a submenu (MF_POPUP)
            return (MenuProvider.NotifyFn.Call(I18n.T("MenuSearch.NotThere")), false)
        if (state & 0x3)                                                    ; MF_GRAYED | MF_DISABLED
            return (MenuProvider.NotifyFn.Call(I18n.T("MenuSearch.Grayed")), false)
        if !WinActive("ahk_id " hwnd) {
            Win.BringToFront(hwnd)
            try WinWaitActive("ahk_id " hwnd, , 1)
        }
        try PostMessage(0x111, id, 0, , "ahk_id " hwnd)                     ; WM_COMMAND from a menu
        catch
            return (MenuProvider.NotifyFn.Call(I18n.T("MenuSearch.Refused", MenuProvider.ProgramName(hwnd))), false)   ; a program running as administrator
        return true
    }

    ; "notepad4" for Notepad4.exe; "This window" when the program can't be told
    static ProgramName(hwnd) {
        name := ""
        try name := WinGetProcessName("ahk_id " hwnd)
        return (name = "") ? I18n.T("MenuSearch.ThisWindow") : TextTools.Replace(name, "i)\.exe$")
    }

    ; The keyword of the TC Commands library script when it is installed, else ""
    static _TcKeyword() {
        if !ProviderRegistry.IsEnabled(ScriptProvider)
            return ""
        script := ScriptProvider.FindByFileName("TC Commands.ahk", ScriptProvider.Scripts)   ; also in a subfolder
        return IsObject(script) ? script.Keyword : ""
    }

    static _Hint(title, subtitle, icon) => ResultItem(title, subtitle, {Icon: icon, Valid: false, Score: 1000, Exclusive: true})
}
