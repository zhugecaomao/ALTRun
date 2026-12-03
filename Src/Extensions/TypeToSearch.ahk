;===============================================================================
; TypeToSearch.ahk - Type to Search: typing in File Explorer's file list searches the current folder (AutoHotkey v2)
;-------------------------------------------------------------------------------
; As in Listary: with Extensions.TypeToSearch.Enabled on (off by default; its own page in Preferences), a letter or digit (the numpad's too) typed in the file list of a File
; Explorer window doesn't go to Explorer (whose own typing jumps to a file by its name) but opens the search window on that folder
; with the letter already typed (SearchWindow.SearchFolder): the folder's own items, then the matches in its subfolders, and Enter
; shows the result in that window ("Search Current Folder", the system command SearchHere, without its step of opening ALTRun first).
;
; Only taken when (InFileList, checked by the keyboard hook on every such key, so it stays cheap: no COM there):
;   - a File Explorer window (CabinetWClass) is in front, and the focus is in its file list (DirectUIHWND in SHELLDLL_DefView): not
;     the address bar, the search box, the navigation pane, or a name being edited (rename: the focus is in an Edit)
;   - no menu is open in it (a context menu takes letters as its access keys) and it isn't being moved or sized (GetGUIThreadInfo)
;   - no Ctrl / Alt / Win held (the hotkeys have no modifiers; Shift + a letter is taken too, as the upper-case letter)
; "This PC": a drive letter opens the search window on that drive (Q -> Q:\), so a drive is picked by its letter, which Explorer's
; own typing can't do (it matches the name, "Local Disk (Q:)"); other keys, a drive that isn't there or isn't ready (a card reader or
; DVD drive without a disc, a network drive that doesn't answer) go to Explorer. Another folder without a path (Home, a library)
; gets the key back (sent on), so Explorer's own typing works there.
; Not in Total Commander (it has its own quick search) or the desktop. A File Explorer running as administrator doesn't send its keys
; to ALTRun's keyboard hook (Windows' UIPI), so there nothing changes. Keys typed while the window is opening: the hotkeys still fire
; while Explorer is in front, collected in _pending and put after the first; after that, the search window has them (TypeAhead)
;
; Usage:
;   TypeToSearch.Init(enabled)      at start-up (Preferences restart ALTRun after a change)
;   TypeToSearch.IsFileList(hwnd)   whether the focus of that window's thread is in an Explorer file list
;===============================================================================

class TypeToSearch {
    static Keys := "abcdefghijklmnopqrstuvwxyz0123456789"
    static ThisPC := "::{20D04FE0-3AEA-1069-A2D8-08002B30309D}"             ; the "path" of This PC (Shell Folder.Self.Path)
    static _on := false, _busy := false, _pending := ""

    static Init(enabled) {
        if (!enabled || TypeToSearch._on)
            return
        TypeToSearch._on := true
        HotIf((*) => TypeToSearch.InFileList())
        try {
            ; $: the keyboard hook, so the key sent back to Explorer (SendText, a folder without a path) doesn't come here again;
            ; T4: the same key again while the first is handled ("aa") isn't lost
            for name, char in TypeToSearch.KeyMap()
                Hotkey("$" name, TypeToSearch._OnKey.Bind(TypeToSearch, char), "T4")
        } catch as e {
            Logger.Error("TypeToSearch: cannot register the keys - " e.Message)
        }
        HotIf()
    }

    ; This PC in front and a letter typed: the root of that drive ("Q:\") when it is there and ready, else "". GetDriveType answers without
    ; touching the drive; a network drive must answer within ExplorerTabs.NetworkTimeout (Reachable, waited for on a thread of its own),
    ; then DirExist: a drive without a disc is not ready (SEM_FAILCRITICALERRORS on this thread, so Windows doesn't ask to insert one)
    static DriveOf(folder, key) {
        if (folder != TypeToSearch.ThisPC || !IsAlpha(key))
            return ""
        root := StrUpper(key) ":\"
        if (DllCall("GetDriveTypeW", "Str", root, "UInt") <= 1)              ; DRIVE_UNKNOWN / DRIVE_NO_ROOT_DIR: no such drive
            return ""
        if !ExplorerTabs.Reachable(root)
            return ""
        DllCall("SetThreadErrorMode", "UInt", 1, "UInt*", &mode := 0)
        ready := DirExist(root) != ""
        DllCall("SetThreadErrorMode", "UInt", mode, "Ptr", 0)
        return ready ? root : ""
    }

    ; Hotkey name -> the character it types: the letters (Shift: upper case) and the digits, the numpad's too (a key of its own, Numpad0-9;
    ; with NumLock off the numpad sends NumpadEnd, NumpadDown etc., not taken, so it still moves in the list)
    static KeyMap() {
        keys := Map()
        for key in StrSplit(TypeToSearch.Keys) {
            keys[key] := key
            if IsAlpha(key)
                keys["+" key] := StrUpper(key)
            else
                keys["Numpad" key] := key
        }
        return keys
    }

    static InFileList() {
        return (hwnd := WinActive("ahk_class CabinetWClass")) && TypeToSearch.IsFileList(hwnd)
    }

    ; GUITHREADINFO of the window's thread: its flags (menu / move / size modes) and the focused window, whose class and parent's class
    ; tell the file list from the other parts of the window
    static IsFileList(hwnd) {
        info := Buffer(A_PtrSize = 8 ? 72 : 48, 0)
        NumPut("UInt", info.Size, info)
        tid := DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt")
        if !(tid && DllCall("GetGUIThreadInfo", "UInt", tid, "Ptr", info))
            return false
        if (NumGet(info, 4, "UInt") & 0x1E)                                 ; GUI_INMOVESIZE | GUI_INMENUMODE | GUI_SYSTEMMENUMODE | GUI_POPUPMENUMODE
            return false
        focus := NumGet(info, 8 + A_PtrSize, "Ptr")                         ; hwndFocus, after cbSize, flags and hwndActive
        return focus && TypeToSearch.ClassOf(focus) = "DirectUIHWND"
            && TypeToSearch.ClassOf(DllCall("GetParent", "Ptr", focus, "Ptr")) = "SHELLDLL_DefView"
    }

    static ClassOf(hwnd) {
        buf := Buffer(512, 0)
        return (hwnd && DllCall("GetClassNameW", "Ptr", hwnd, "Ptr", buf, "Int", 256)) ? StrGet(buf) : ""
    }

    ; A key typed in the file list. Reading the folder (COM) and showing the window take a moment: keys typed meanwhile in Explorer
    ; are collected and put right after the first one
    static _OnKey(key, *) {
        if TypeToSearch._busy {
            TypeToSearch._pending .= key
            return
        }
        TypeToSearch._busy := true, TypeToSearch._pending := ""
        try {
            hwnd := WinActive("ahk_class CabinetWClass")
            folder := FileManagers.ExplorerFolder(hwnd)
            if !SearchWindow.IsSearchableFolder(folder) {
                if ((drive := TypeToSearch.DriveOf(folder, key)) = "") {
                    Logger.Debug("TypeToSearch: no folder with a path in front, the key goes to Explorer")
                    SendText(key TypeToSearch._pending)                  ; Explorer's own typing (SendText: not taken by these hotkeys again)
                    return
                }
                folder := drive, key := ""                               ; the letter picked the drive; what follows searches in it
            }
            Usage.Count("TypeToSearch")
            SearchWindow.SearchFolder(folder, hwnd, key)
            if (TypeToSearch._pending != "")
                SearchWindow.InsertAfter(RTrim(folder, "\") "\" key, TypeToSearch._pending)
        } catch as e {
            Logger.Error("TypeToSearch: " e.Message)
        } finally {
            TypeToSearch._busy := false, TypeToSearch._pending := ""
        }
    }
}
