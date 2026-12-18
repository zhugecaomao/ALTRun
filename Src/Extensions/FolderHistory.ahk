;===============================================================================
; FolderHistory.ahk - folders left in the file manager, listed by "recent" (AutoHotkey v2)
;-------------------------------------------------------------------------------
; With Features.FileSearch.RecentFileManager on and Total Commander set as the file manager (General → File manager), the folders
; of TC's two panels are noted while a TC window is in front. A folder a panel leaves (for another folder or tab, the tab closed,
; TC closed) goes to the top of the list, at most Limit, kept in Data\FolderHistory.json; "recent" lists them with Windows' recent
; items (FileSearchProvider.RecentResults), for users who turned Windows' recent items off or don't open folders in File Explorer.
; TC doesn't tell other programs when a panel changes folder, and its tabs can't be listed from outside (WM_COPYDATA answers only
; the folder of each panel), so the panels are asked every PollMs while TC is in front (a WinTimer: nothing runs while it is behind):
; a folder passed through quicker than that can be missed, and a tab closed without being shown isn't seen. The window in front
; comes from EVENT_SYSTEM_FOREGROUND; when TC goes behind its panels are asked once more, and when it is gone its last folders count
; as left. A path is kept as TC gave it: nothing on the network is touched while noting it.
; TC is asked only while it sits idle in its main window (CanAsk): handling the question ends what is in progress there, at least a
; rename in place (maintainer 12-18: Shift+F6 closed by itself within a second). Rather than leaving out the states found so far one by
; one, it is asked only in the one state known to be safe; a folder changed meanwhile is noted at the next quiet moment, as the panels
; are compared with what they showed when last asked.
;
; Usage:
;   FolderHistory.Init()             loads the list and starts watching when the settings ask for it (App.Start)
;   FolderHistory.Items()            [{Path, Name, IsFolder, Time, Source}], newest first (Time: local yyyyMMddHHmmss)
;   FolderHistory.Save()             on exit (App._OnExit); also a minute after a change
;===============================================================================

class FolderHistory {
    static File := AppSettings.DataDir "\FolderHistory.json"
    static Limit := 30, PollMs := 1000, SaveDelayMs := 60000, QuietMs := 500
    static Entries := [], _unread := false, _dirty := false, _asked := 0, _skipped := 0
    static _hook := 0, _callback := 0, _window := 0, _panes := Map(), _pollTimer := "", _saveTimer := ""
    static askFn := (hwnd, command) => FileManagers.TotalCmdAsk(hwnd, command)   ; replaced in the tests
    static existsFn := (hwnd) => WinExist("ahk_id " hwnd) != 0
    static canAskFn := (hwnd) => FolderHistory.CanAsk(hwnd)

    static Listed() => AppSettings.Feature("FileSearch")["RecentFileManager"] ? true : false

    ; The file manager setting names Total Commander (by its file name: the program needn't be there yet)
    static IsTotalCmdSetting(setting) => InStr(Path.Leaf(ActionCatalog.SplitCommand(setting).Program), "totalcmd") > 0

    static Init() {
        if !FolderHistory.Listed()
            return
        FolderHistory._Load()
        FolderHistory._saveTimer := Logger.Watch("folder history save", () => FolderHistory.Save())
        if !(ProviderRegistry.IsEnabled(FileSearchProvider) && FolderHistory.IsTotalCmdSetting(AppSettings.General["FileManager"]))
            return
        FolderHistory._pollTimer := Logger.Watch("folder history", () => FolderHistory.Poll())
        FolderHistory._callback := CallbackCreate((p*) => FolderHistory._OnForeground(p*), , 7)
        FolderHistory._hook := DllCall("SetWinEventHook", "UInt", 0x3, "UInt", 0x3, "Ptr", 0, "Ptr", FolderHistory._callback
            , "UInt", 0, "UInt", 0, "UInt", 0, "Ptr")                       ; EVENT_SYSTEM_FOREGROUND, every process, WINEVENT_OUTOFCONTEXT
        if !FolderHistory._hook
            return Logger.Error("FolderHistory: cannot watch the window in front; folders left in Total Commander aren't noted")
        FolderHistory.Front(WinExist("A"))
    }

    ; The callback only hands the window over: asking TC waits for its answer, which isn't done inside a hook callback
    static _OnForeground(hook, event, hwnd, idObject, idChild, thread, time) {
        if ((idObject << 32 >> 32) = 0)                                     ; OBJID_WINDOW (the high half of a 32-bit argument isn't cleared)
            SetTimer(() => FolderHistory.Front(hwnd), -1)
    }

    ; Another window came to the front: TC is watched while it is there; the one watched before is asked once more, or, if it is
    ; gone, its last folders count as left
    static Front(hwnd) {
        className := ""
        try className := WinGetClass("ahk_id " hwnd)
        if (FolderHistory._window && FolderHistory._window != hwnd)
            FolderHistory._Behind()
        if (className != "TTOTAL_CMD")
            return
        if (FolderHistory._window != hwnd)
            FolderHistory._window := hwnd, FolderHistory._panes := Map()
        FolderHistory.Poll()
        if FolderHistory._pollTimer
            WinTimer.Set(FolderHistory._pollTimer, FolderHistory.PollMs)
    }

    static _Behind() {
        if FolderHistory._pollTimer
            WinTimer.Set(FolderHistory._pollTimer, 0)
        if (Logger.Enabled && FolderHistory._asked + FolderHistory._skipped)
            Logger.Debug("FolderHistory: Total Commander asked " FolderHistory._asked " times, not asked " FolderHistory._skipped " times (busy)")
        FolderHistory._asked := FolderHistory._skipped := 0
        if FolderHistory.existsFn.Call(FolderHistory._window)
            return FolderHistory.Poll()                                     ; kept: compared with what it shows when it comes back
        for side, folder in FolderHistory._panes
            FolderHistory.Add(folder)
        FolderHistory._window := 0, FolderHistory._panes := Map()
    }

    ; Asks the watched TC window for the folder of each panel; a panel that shows another folder than last time left that one
    static Poll() {
        if !(hwnd := FolderHistory._window)
            return
        if !FolderHistory.existsFn.Call(hwnd)
            return FolderHistory._Behind()
        if !FolderHistory.canAskFn.Call(hwnd)
            return FolderHistory._skipped += 1
        FolderHistory._asked += 1
        for side in ["L", "R"] {
            reply := FolderHistory.askFn.Call(hwnd, side "P")
            if (reply = "")
                continue                                                    ; no answer (TC busy): asked again next time
            folder := FolderHistory.FolderOf(reply)                         ; "" for FTP, an archive...: the folder before still counts as left
            if (FolderHistory._panes.Has(side) && FolderHistory._panes[side] != "" && folder != FolderHistory._panes[side])
                FolderHistory.Add(FolderHistory._panes[side])
            FolderHistory._panes[side] := folder
        }
    }

    ; Whether TC can be asked now: its thread is in its main window (not a dialog or another window of its own), with no text box taking
    ; typing (a caret: rename in place, quick search, the command line, the address bar, any box of a dialog), no mouse capture (a drag, a
    ; selection with the mouse) and no menu or move loop; while it is in front, also nothing typed or clicked in the last QuietMs (a key or
    ; click going on). The asking once more when it goes behind isn't held up by the click or key that put another window in front
    static CanAsk(hwnd, info := Win.GuiThreadInfo(hwnd), idleMs := A_TimeIdle, inFront := WinActive("ahk_id " hwnd) != 0) {
        if (!IsObject(info) || (inFront && idleMs < FolderHistory.QuietMs) || info.Caret || info.Capture || info.MenuOrMove)
            return false
        inside := info.Focus ? info.Focus : info.Active
        return inside != 0 && DllCall("GetAncestor", "Ptr", inside, "UInt", 2, "Ptr") = hwnd   ; GA_ROOT
    }

    ; TC's answer -> a folder path ("C:\", "D:\Projects", "\\server\share\dir"); "" for what isn't a folder on a disk
    static FolderOf(reply) {
        folder := RTrim(reply, "\")
        if TextTools.Match(folder, "^[A-Za-z]:$")
            return folder "\"
        return TextTools.Match(folder, "^([A-Za-z]:|\\\\[^\\]+\\[^\\]+)") ? folder : ""
    }

    static Add(folder, source := "Total Commander", time := A_Now) {
        if (folder = "")
            return
        entries := FolderHistory.Entries
        index := entries.Length
        while (index >= 1) {
            if (entries[index].Path = folder)                               ; = ignores case, as Windows paths do
                entries.RemoveAt(index)
            index -= 1
        }
        entries.InsertAt(1, {Path: folder, Time: time, Source: source})
        if (entries.Length > FolderHistory.Limit)
            entries.Length := FolderHistory.Limit
        FolderHistory._dirty := true
        if FolderHistory._saveTimer
            WinTimer.Set(FolderHistory._saveTimer, -FolderHistory.SaveDelayMs)
    }

    ; The folders left, newest first, as recent items; a local folder deleted since is left out (a network one isn't checked)
    static Items() {
        items := []
        for entry in FolderHistory.Entries {
            if !Path.ExistsOrRemote(entry.Path)
                continue
            SplitPath(entry.Path, &name)
            items.Push({Path: entry.Path, Name: (name != "") ? name : entry.Path, IsFolder: true, Time: entry.Time, Source: entry.Source})
        }
        return items
    }

    static _Load() {
        FolderHistory.Entries := [], FolderHistory._unread := false
        if !FileExist(FolderHistory.File)
            return
        try text := SafeFile.ReadText(FolderHistory.File)
        catch as e {
            FolderHistory._unread := true                                   ; not written over while it couldn't be read
            return Logger.Error("FolderHistory: cannot read the list now (kept; read again before saving) - " e.Message)
        }
        FolderHistory.Entries := FolderHistory.Parse(text)
    }

    ; The file's text -> entries; only those the code can use, from a file that may have been edited by hand or cut short
    static Parse(text) {
        valid := []
        try data := JSON.Parse(text)
        catch as e {
            Logger.Warn("FolderHistory: the list is damaged, starting a new one - " e.Message)
            return valid
        }
        if !(data is Map && data.Has("Folders") && data["Folders"] is Array)
            return valid
        for each in data["Folders"] {
            if !(each is Map && each.Has("Path") && each.Has("Time") && !IsObject(each["Path"]) && !IsObject(each["Time"]))
                continue
            folder := FolderHistory.FolderOf(each["Path"])
            if (folder = "" || !TextTools.Match(each["Time"], "^\d{14}$"))
                continue
            duplicate := false
            for entry in valid
                duplicate := duplicate || entry.Path = folder
            if duplicate
                continue
            source := (each.Has("Source") && !IsObject(each["Source"])) ? each["Source"] : ""
            valid.Push({Path: folder, Time: String(each["Time"]), Source: source})
            if (valid.Length >= FolderHistory.Limit)
                break
        }
        return valid
    }

    static Save() {
        if !FolderHistory._dirty
            return
        if FolderHistory._unread {                                          ; read it now: its folders go after this run's
            if FileExist(FolderHistory.File) {
                try text := SafeFile.ReadText(FolderHistory.File, , 1)
                catch
                    return
                older := FolderHistory.Parse(text), current := FolderHistory.Entries
                FolderHistory.Entries := []
                Loop older.Length
                    FolderHistory.Add(older[older.Length - A_Index + 1].Path, older[older.Length - A_Index + 1].Source, older[older.Length - A_Index + 1].Time)
                Loop current.Length
                    FolderHistory.Add(current[current.Length - A_Index + 1].Path, current[current.Length - A_Index + 1].Source, current[current.Length - A_Index + 1].Time)
            }
            FolderHistory._unread := false
        }
        folders := []
        for entry in FolderHistory.Entries
            folders.Push(Map("Path", entry.Path, "Time", entry.Time, "Source", entry.Source))
        try {
            JSON.WriteFile(FolderHistory.File, Map("Folders", folders))
            FolderHistory._dirty := false
        } catch as e
            Logger.Error("FolderHistory: cannot save the list - " e.Message)
    }
}
