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
; A folder without a path ("This PC", Home, a library) gets the key back (sent on), so Explorer's own typing works there.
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
                Logger.Debug("TypeToSearch: no folder with a path in front, the key goes to Explorer")
                SendText(key TypeToSearch._pending)                      ; Explorer's own typing (SendText: not taken by these hotkeys again)
                return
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
