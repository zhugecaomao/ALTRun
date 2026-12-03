;===============================================================================
; ExplorerTyping.ahk - typing in File Explorer's file list searches the current folder (AutoHotkey v2)
;-------------------------------------------------------------------------------
; As in Listary: with Features.FileSearch.TypeInExplorer on (off by default), a letter or digit typed in the file list of a File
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
;   ExplorerTyping.Init(enabled)      at start-up (Preferences restart ALTRun after a change)
;   ExplorerTyping.IsFileList(hwnd)   whether the focus of that window's thread is in an Explorer file list
;===============================================================================

class ExplorerTyping {
    static Keys := "abcdefghijklmnopqrstuvwxyz0123456789"
    static _on := false, _busy := false, _pending := ""

    static Init(enabled) {
        if (!enabled || ExplorerTyping._on)
            return
        ExplorerTyping._on := true
        HotIf((*) => ExplorerTyping.InFileList())
        try {
            for key in StrSplit(ExplorerTyping.Keys) {
                ; $: the keyboard hook, so the key sent back to Explorer (SendText, a folder without a path) doesn't come here again;
                ; T4: the same key again while the first is handled ("aa") isn't lost
                Hotkey("$" key, ExplorerTyping._OnKey.Bind(ExplorerTyping, key), "T4")
                if IsAlpha(key)
                    Hotkey("$+" key, ExplorerTyping._OnKey.Bind(ExplorerTyping, StrUpper(key)), "T4")
            }
        } catch as e {
            Logger.Error("ExplorerTyping: cannot register the keys - " e.Message)
        }
        HotIf()
    }

    static InFileList() {
        return (hwnd := WinActive("ahk_class CabinetWClass")) && ExplorerTyping.IsFileList(hwnd)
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
        return focus && ExplorerTyping.ClassOf(focus) = "DirectUIHWND"
            && ExplorerTyping.ClassOf(DllCall("GetParent", "Ptr", focus, "Ptr")) = "SHELLDLL_DefView"
    }

    static ClassOf(hwnd) {
        buf := Buffer(512, 0)
        return (hwnd && DllCall("GetClassNameW", "Ptr", hwnd, "Ptr", buf, "Int", 256)) ? StrGet(buf) : ""
    }

    ; A key typed in the file list. Reading the folder (COM) and showing the window take a moment: keys typed meanwhile in Explorer
    ; are collected and put right after the first one
    static _OnKey(key, *) {
        if ExplorerTyping._busy {
            ExplorerTyping._pending .= key
            return
        }
        ExplorerTyping._busy := true, ExplorerTyping._pending := ""
        try {
            hwnd := WinActive("ahk_class CabinetWClass")
            folder := FileManagers.ExplorerFolder(hwnd)
            if !SearchWindow.IsSearchableFolder(folder) {
                Logger.Debug("ExplorerTyping: no folder with a path in front, the key goes to Explorer")
                SendText(key ExplorerTyping._pending)                      ; Explorer's own typing (SendText: not taken by these hotkeys again)
                return
            }
            Usage.Count("ExplorerTyping")
            SearchWindow.SearchFolder(folder, hwnd, key)
            if (ExplorerTyping._pending != "")
                SearchWindow.InsertAfter(RTrim(folder, "\") "\" key, ExplorerTyping._pending)
        } catch as e {
            Logger.Error("ExplorerTyping: " e.Message)
        } finally {
            ExplorerTyping._busy := false, ExplorerTyping._pending := ""
        }
    }
}
