;===============================================================================
; FileManagers.ahk - the current folder of file managers (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Reads, without touching the clipboard, the folder open in Total Commander (its WM_COPYDATA interface), Directory Opus
; (dopusrt.exe /info), XYplorer (its WM_COPYDATA interface), Arke (Lib\Arke.ahk), ZSDesk (the text of its folder window,
; ZSDeskFolder) and File Explorer windows, which of them was used last, and Windows' recently used folders. Used by Quick Switch, "terminal here" and the result actions.
;
; Usage:
;   FileManagers.FileManagerFolder()        {Path, Tag} of the file manager used last
;   FileManagers.FolderOfWindow(hwnd)       current folder of a TC / Opus / XYplorer / Arke / ZSDesk / Explorer window (read only, for "terminal here")
;   FileManagers.RecentFolders(n)           the n most recently used folders (opened files count by their folder)
;   FileManagers.RecentFolderList(n, left)  the same with the folders left in the file manager (FolderHistory), newest first: [{Path, Source}]
;===============================================================================

class FileManagers {
    ; The folder of a Total Commander panel: asked directly through TC's WM_COPYDATA interface (since TC 8.0), without touching the clipboard.
    ; hwnd = 0 takes the frontmost TC window; otherPanel = true takes the other panel
    static TotalCmdFolder(hwnd := 0, otherPanel := false) {
        if !(hwnd := hwnd ? hwnd : WinExist("ahk_class TTOTAL_CMD"))
            return ""
        folder := RTrim(FileManagers.TotalCmdAsk(hwnd, otherPanel ? "TP" : "SP"), "\")
        return TextTools.Match(folder, "^([A-Za-z]:|\\\\)") ? folder : ""               ; only real paths (no FTP, inside archives etc.)
    }

    ; Sends WM_COPYDATA (dwData = "GW", an ANSI command) to TC, which replies at once with WM_COPYDATA (dwData = "RW", UTF-16)
    ; to the window in wParam. Commands: A = which side is active (L / R); two letters: first L left / R right / S active / T the other,
    ; second P path / C file count / I caret position / N file name under the caret. "" if TC doesn't reply
    static TotalCmdAsk(hwnd, command, timeoutMs := 500) {
        request := Buffer(StrPut(command, "CP0"))
        StrPut(command, request, "CP0")
        return FileManagers._Ask(hwnd, Ord("G") + 256 * Ord("W"), request, Ord("R") + 256 * Ord("W"), timeoutMs)
    }

    ; Sends request (a Buffer) to hwnd as a WM_COPYDATA with dwData = id and returns the UTF-16 text it answers with, a WM_COPYDATA with
    ; dwData = replyId; "" without an answer. TC and XYplorer answer while they handle the message, so there is no further wait
    static _replyId := 0, _reply := "", _listening := false
    static _Ask(hwnd, id, request, replyId, timeoutMs) {
        if !FileManagers._listening {
            OnMessage(0x4A, (p*) => FileManagers._OnReply(p*))                 ; WM_COPYDATA
            FileManagers._listening := true
        }
        copyData := Buffer(A_PtrSize * 3, 0)                                    ; COPYDATASTRUCT
        NumPut("UPtr", id, copyData, 0)
        NumPut("UInt", request.Size, copyData, A_PtrSize)
        NumPut("Ptr", request.Ptr, copyData, A_PtrSize * 2)
        FileManagers._reply := "", FileManagers._replyId := replyId
        DllCall("SendMessageTimeoutW", "Ptr", hwnd, "UInt", 0x4A, "Ptr", A_ScriptHwnd, "Ptr", copyData.Ptr
              , "UInt", 2, "UInt", timeoutMs, "UPtr*", 0)                       ; 2 = SMTO_ABORTIFHUNG: don't wait for a window that hangs
        FileManagers._replyId := 0
        return FileManagers._reply
    }

    static _OnReply(wParam, lParam, msg, hwnd) {
        if (!FileManagers._replyId || NumGet(lParam, 0, "UPtr") != FileManagers._replyId)
            return                                                              ; not the reply waited for: leave it to other handlers (Everything)
        FileManagers._reply := Win.CopyDataText(lParam), FileManagers._replyId := 0
        return true
    }

    ;---------------------------------------------------------------------------
    ; XYplorer: runs a script sent with WM_COPYDATA, here one line that sends the folders back the same way (::copydata), without the
    ; clipboard. Its windows have the class of every Visual Basic 6 program, so the program's name is compared too; the main window
    ; is the one owned by the program's empty ThunderRT6Main (the others belong to the main window)
    ;---------------------------------------------------------------------------
    static XYplorerClass := "ThunderRT6FormDC", XYplorerExe := "XYplorer.exe"   ; the program's name is replaced in the tests

    static IsXYplorer(hwnd) {
        try return WinGetClass("ahk_id " hwnd) = FileManagers.XYplorerClass && WinGetProcessName("ahk_id " hwnd) = FileManagers.XYplorerExe
            && WinGetClass(DllCall("GetWindow", "Ptr", hwnd, "UInt", 4, "Ptr")) = "ThunderRT6Main"   ; 4 = GW_OWNER; a number: also a hidden window
        return false
    }

    ; {Path, Other} of an XYplorer window: the active pane and, with Dual Pane on, the other one; "" for one that shows no real folder
    ; (This PC, the Recycle Bin). A search gives the folder searched. #800 = View | Dual Pane, 1 when it is on
    static XYplorerFolders(hwnd) {
        command := "::copydata " A_ScriptHwnd ", get('path', 'a') . '|' . get('path', 'i') . '|' . get('#800');"
        request := Buffer(StrLen(command) * 2)
        StrPut(command, request, StrLen(command), "UTF-16")                     ; no terminating 0, as its interface asks
        parts := StrSplit(FileManagers._Ask(hwnd, 0x400001, request, 0x400000, 500), "|")
        return {Path: parts.Length ? FileManagers.FolderPath(parts[1]) : ""
            , Other: (parts.Length = 3 && parts[3] = "1") ? FileManagers.FolderPath(parts[2]) : ""}
    }

    ; The newest limit folders of Windows "Recent items" (WindowsRecent); a file gives its folder.
    ; Only the newest limit * 6 shortcuts are looked at, not all of the hundreds there may be
    static RecentFolders(limit, recentDir := "") {
        folders := []
        for entry in FileManagers.RecentFolderList(limit, [], recentDir)
            folders.Push(entry.Path)
        return folders
    }

    ; The newest limit folders of Windows "Recent items" and of left (the folders left in the file manager, FolderHistory.Items():
    ; [{Path, Time, Source}], newest first), merged newest first, each folder once -> [{Path, Source}] (Source "" for Windows' items).
    ; For users who turned Windows' recent items off, the folders left in TC fill the list (12-18: the panel listed none)
    static RecentFolderList(limit, left := "", recentDir := "") {
        folders := [], seen := Map(), left := IsObject(left) ? left : []
        if (limit <= 0)
            return folders
        windows := WindowsRecent.Items(limit * 6, recentDir), i := 1, j := 1
        while ((i <= windows.Length || j <= left.Length) && folders.Length < limit) {
            if (j > left.Length || (i <= windows.Length && StrCompare(windows[i].Time, left[j].Time) > 0))
                item := windows[i++], folder := RTrim(item.IsFolder ? item.Path : FileManagers._Parent(item.Path), "\"), source := ""
            else
                item := left[j++], folder := RTrim(item.Path, "\"), source := item.Source
            if TextTools.Match(folder, "^[A-Za-z]:$")
                folder .= "\"
            if (folder = "" || seen.Has(StrLower(folder)))
                continue
            seen[StrLower(folder)] := true
            folders.Push({Path: folder, Source: source})
        }
        return folders
    }

    static _Parent(target) {
        SplitPath(RTrim(target, "\"), , &dir)
        return dir
    }

    ; The current folder of an Explorer window: the folder of the tab shown, not of its first tab (#521, see ExplorerTabs.CurrentItem);
    ; hwnd = 0 takes the frontmost Explorer window
    static ExplorerFolder(hwnd := 0) {
        if !hwnd
            hwnd := WinExist("ahk_class CabinetWClass")
        if !hwnd
            return ""
        try return ExplorerTabs.CurrentItem(hwnd).Document.Folder.Self.Path
        return ""
    }

    ; The file manager a window belongs to: {Name, Folder: () => its current folder}, "" when it is none ALTRun can read
    static _ManagerOf(hwnd) {
        className := ""
        try className := WinGetClass("ahk_id " hwnd)
        switch className {
            case "TTOTAL_CMD"   : return {Name: "Total Commander", Folder: (*) => FileManagers.TotalCmdFolder(hwnd)}
            case "dopus.lister" : return {Name: "Directory Opus", Folder: (*) => FileManagers.DOpusFolder(hwnd)}
            case "ArkeWindow"   : return {Name: "Arke", Folder: (*) => Arke.Folder(hwnd)}
            case FileManagers.ZSDeskClass: return {Name: "ZSDesk", Folder: (*) => FileManagers.ZSDeskFolder(hwnd)}
            case "CabinetWClass": return {Name: I18n.T("QuickSwitch.TagExplorer"), Folder: (*) => FileManagers.ExplorerFolder(hwnd)}
            case FileManagers.XYplorerClass:
                if FileManagers.IsXYplorer(hwnd)
                    return {Name: "XYplorer", Folder: (*) => FileManagers.XYplorerFolders(hwnd).Path}
        }
        return ""
    }

    ; Current folder of the file manager window nearest the top: {Path, Tag, Hwnd}, "" when none.
    ; Windows are listed front to back, so with a dialog in front this is the file manager used last
    ; (the jump hotkey, auto jump, "Copy to ..." in the actions)
    static FileManagerFolder() {
        for hwnd in WinGetList()
            if (manager := FileManagers._ManagerOf(hwnd))
                return {Path: manager.Folder(), Tag: manager.Name, Hwnd: hwnd}
        return ""
    }

    static IsFileManager(hwnd) => IsObject(FileManagers._ManagerOf(hwnd))

    static FolderOfWindow(hwnd) => (manager := FileManagers._ManagerOf(hwnd)) ? manager.Folder() : ""

    ;---------------------------------------------------------------------------
    ; ZSDesk (#902): each of its file windows (class ZSDesk.Native.Explorer) has a hidden child window (ZSDesk.Listary.Folder.v1,
    ; made for Listary's Quick Switch, ZSDesk 0.3.6+) whose text is the folder of the tab shown, once it has opened; empty for a
    ; search, a virtual location or while it is still opening. Read directly: no program started, no clipboard
    ;---------------------------------------------------------------------------
    static ZSDeskClass := "ZSDesk.Native.Explorer", ZSDeskFolderClass := "ZSDesk.Listary.Folder.v1"

    ; The folder of a ZSDesk window (hwnd 0 = the frontmost one), "" when it shows none
    static ZSDeskFolder(hwnd := 0) {
        if !(hwnd := hwnd ? hwnd : WinExist("ahk_class " FileManagers.ZSDeskClass))
            return ""
        if !(endpoint := DllCall("FindWindowExW", "Ptr", hwnd, "Ptr", 0, "Str", FileManagers.ZSDeskFolderClass, "Ptr", 0, "Ptr"))
            return ""
        length := DllCall("GetWindowTextLengthW", "Ptr", endpoint, "Int")
        if (length <= 0 || length >= 32768)
            return ""
        text := Buffer((length + 1) * 2, 0)
        DllCall("GetWindowTextW", "Ptr", endpoint, "Ptr", text, "Int", length + 1, "Int")
        return FileManagers.FolderPath(StrGet(text))
    }

    ; Pure function: a folder path as the file managers give it -> the form used here: a drive root "D:\", else no "\" at the
    ; end; "" unless it is a real path (a drive or a \\server share; no shell: / ::{GUID} locations)
    static FolderPath(text) {
        text := Trim(text)
        if !TextTools.Match(text, "^([A-Za-z]:(\\|$)|\\\\[^\\])")
            return ""
        return TextTools.Match(text, "^[A-Za-z]:\\?$") ? SubStr(text, 1, 2) "\" : RTrim(text, "\")
    }

    ;---------------------------------------------------------------------------
    ; Directory Opus: its own "dopusrt.exe /info <file>,paths" writes every lister's tabs to a small XML file
    ; (read only, no clipboard). It runs only when an Opus window is open and a folder is actually needed,
    ; and a result is reused for DOpusCacheMs
    ;---------------------------------------------------------------------------
    static DOpusCacheMs := 1500, _dopusTabs := [], _dopusAt := 0

    ; Source (focused) tab of a lister; hwnd 0 = the active lister
    static DOpusFolder(hwnd := 0) => FileManagers.PickDOpusFolder(FileManagers.DOpusTabs(), hwnd)

    static PickDOpusFolder(tabs, hwnd := 0) {
        for tab in tabs
            if (tab.State = 1 && (hwnd ? tab.Lister = hwnd : tab.ActiveLister))
                return tab.Path
        for tab in tabs                                                     ; lister not found (e.g. Opus just opened it): the active one
            if (tab.State = 1 && tab.ActiveLister)
                return tab.Path
        return ""
    }

    static DOpusTabs() {
        if !(lister := WinExist("ahk_class dopus.lister"))
            return []
        if (FileManagers._dopusAt && A_TickCount - FileManagers._dopusAt < FileManagers.DOpusCacheMs)
            return FileManagers._dopusTabs
        started := Logger.Ms(), tabs := []
        try {
            SplitPath(WinGetProcessPath("ahk_id " lister), , &dir)
            xmlFile := A_Temp "\ALTRun.dopus-paths.xml"
            try FileDelete(xmlFile)
            Run('"' dir '\dopusrt.exe" /info "' xmlFile '",paths', , "Hide", &pid)
            if ProcessWaitClose(pid, 3)                                     ; still running after 3 s (returns its PID): never hang the dialog on it
                try ProcessClose(pid)
            tabs := FileManagers.ParseDOpusPaths(FileRead(xmlFile, "UTF-8"))
            try FileDelete(xmlFile)
        } catch as e {
            Logger.Error("QuickSwitch: cannot read the Directory Opus folders - " e.Message)
        }
        FileManagers._dopusTabs := tabs, FileManagers._dopusAt := A_TickCount
        if Logger.Enabled
            Logger.Debug(Format("Perf: Directory Opus paths {} ms, {} tabs", Round(Logger.Ms() - started), tabs.Length))
        return tabs
    }

    ; <path active_lister="1" active_tab="1" tab_state="1" side="1" lister="0x70e2a" tab="0x50e1a" ...>C:\Folder</path>
    ; tab_state: 1 = the source (focused) tab of its lister, 2 = the tab shown on the other side of a dual lister
    static ParseDOpusPaths(xml) {
        tabs := [], pos := 1, attrs := ""
        value(name) => TextTools.Match(attrs, "\b" name '="([^"]*)"', &a) ? a[1] : ""
        while (pos := TextTools.Match(xml, "s)<path\b([^>]*)>(.*?)</path>", &m, pos)) {
            pos += m.Len
            attrs := m[1], folder := m[2]
            for entity in [["&lt;", "<"], ["&gt;", ">"], ["&quot;", '"'], ["&apos;", "'"], ["&amp;", "&"]]   ; &amp; last
                folder := StrReplace(folder, entity[1], entity[2])
            lister := value("lister"), state := value("tab_state")
            tabs.Push({Path: Trim(folder), Lister: IsInteger(lister) ? Integer(lister) : 0, State: IsInteger(state) ? Integer(state) : 0
                , ActiveLister: value("active_lister") = "1"})
        }
        return tabs
    }
}
