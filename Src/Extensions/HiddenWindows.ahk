;===============================================================================
; HiddenWindows.ahk - hides windows until they are wanted again (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The system commands "Hide Window" (the window ALTRun was called over; with a hotkey the one in front), "Hidden Windows" (lists
; them: "w hidden ") and "Show All Hidden Windows" (#1071). Window switching finds the hidden windows too, "w " lists them last; Enter
; shows one again. Only windows hidden here are listed: programs have many hidden windows of their own.
;
; What Windows does (Windows CI, 2026-12-29), and so what the code has to do:
;   - hiding a window leaves the windows it owns (tool palettes, dialogs) on the screen: they are hidden with it, and only those that
;     were visible are shown again
;   - hiding the window in front leaves the keyboard with it, though it can't be seen: the next window is brought to the front
;   - ShowWindow waits for a program that doesn't answer (18 s): ShowWindowAsync, then a look whether it happened (WaitMs)
;   - Windows Terminal owns an unseen window for each tab (class PseudoConsoleWindow): with that hidden too it takes itself for
;     minimized and is back on the taskbar 0.2 s later
;   - the window of a program with more rights (as administrator) can't be hidden: access denied
;   - a program that brings its hidden window to the front (a second start, a file opened) gets the keyboard but stays hidden: seen
;     through EVENT_SYSTEM_FOREGROUND, the window is shown. Some show it themselves (Chrome, Edge): taken off the list. Firefox does
;     neither: nothing to notice
; No window may get lost: quitting shows them all; the list is kept in a file, so after a crash the next start does. A restart (settings
; saved, an update) hands the list over and they stay hidden. The file is on this PC (not in Data, which may be synced): a window
; handle means nothing on another one.
;
; Usage:
;   HiddenWindows.Init() / Shutdown(exitBy)    App.Start / App._OnExit
;   HiddenWindows.HideCommand()                the window ALTRun was called over
;   HiddenWindows.Hide(hwnd)                   hides it (or the window owning it) and says so
;   HiddenWindows.List()                       [{Hwnd, ...}], the last one hidden first
;   HiddenWindows.Show(entry, activate)        shows one again
;===============================================================================

class HiddenWindows {
    static File := (ClipboardProvider.LocalDir != "" ? ClipboardProvider.LocalDir : AppSettings.DataDir) "\HiddenWindows.json"
    static Icon => IconCache.Own("HideWindow", "res:imageres.dll,-110")
    static ShowIcon => IconCache.Own("ShowWindow", "res:imageres.dll,-110")
    static WaitMs := 1000                                                   ; for a window to be hidden or shown
    static Entries := []                                                    ; {Hwnd, Pid, Started (its process), Owned: [the windows hidden with it], At (tick), Time (see NameOf)}
    static _hook := 0, _callback := 0, _unread := false, _working := false

    ; A hidden window has to be found again, so windows are only hidden while window switching is on and has a keyword
    static IsOn => ProviderRegistry.IsEnabled(WindowProvider) && Trim(AppSettings.Feature("Windows")["Keyword"]) != ""

    ; The windows ALTRun hid before a restart stay hidden; without one (it was killed, the PC lost power) they are shown
    static Init(tries := 5) {
        handedOver := HiddenWindows._Load()
        if (HiddenWindows._unread && tries > 0)
            SetTimer(() => HiddenWindows.Init(tries - 1), -3000)
        if !HiddenWindows.Entries.Length {
            if !HiddenWindows._unread
                HiddenWindows._Save()                                       ; (all closed meanwhile: no file left)
            return
        }
        if (handedOver && HiddenWindows.IsOn)
            return (HiddenWindows._Save(), HiddenWindows._Watch())
        Logger.Debug("HiddenWindows: " HiddenWindows.Entries.Length " window(s) hidden by the last ALTRun shown again")
        HiddenWindows.ShowAll()
    }

    static Shutdown(exitBy) {
        if !HiddenWindows.Entries.Length
            return
        if !(SubStr(exitBy, 1, 7) = "restart" && HiddenWindows._Save(, true))
            HiddenWindows.ShowAll()
    }

    ;---------------------------------------------------------------------------
    ; Commands
    ;---------------------------------------------------------------------------
    ; "Hide Window". Its hotkey held down repeats, and each repeat would hide the next window: they are dropped as long as this one
    ; hasn't returned, so it waits for the key (both states, as Win.WaitModifiersUp; at once when it is up, as from the search window)
    static HideCommand() {
        HiddenWindows.Hide(App.PreviousWindow)
        if ((key := HiddenWindows.KeyOf(A_ThisHotkey)) != "")
            try KeyWait(key, "T10"), KeyWait(key, "L T10")
    }

    ; "^!h" -> "h", "CapsLock & h" -> "h"
    static KeyOf(hotkeyName) => TextTools.Replace(TextTools.Replace(hotkeyName, "i)^.+ & | up$"), "^[~*$<>^!+#]+(?=.)")

    static Hide(hwnd) {
        if !HiddenWindows.IsOn
            return (App.Notify(I18n.T("Hidden.Off"), 4000), false)
        if HiddenWindows._working                                           ; its hotkey again while the last window is being hidden
            return false
        if !(target := HiddenWindows.Target(hwnd))
            return (App.Notify(I18n.T("Hidden.NoWindow"), 3000), false)
        HiddenWindows._working := true
        try return HiddenWindows._Hide(target)
        finally HiddenWindows._working := false
    }

    static _Hide(target) {
        time := WindowProvider.IsSwitchable(target) ? "" : FormatTime(, "HH:mm:ss"), title := HiddenWindows.NameOf(target, time), pid := WinGetPID(target)
        entry := {Hwnd: target, Pid: pid, Started: HiddenWindows.ProcessStarted(pid), Owned: HiddenWindows.OwnedBy(target), At: 0, Time: time}
        next := HiddenWindows._NextWindow(entry)
        HiddenWindows._Save(entry)                                          ; first: known to the next start if ALTRun is killed right after hiding it
        if !HiddenWindows._SetShown(target, false) {
            Logger.Debug("HiddenWindows: not hidden, error " A_LastError)
            HiddenWindows._Save()
            return (App.Notify(I18n.T("Hidden.Denied", title), 5000), false)
        }
        for each in entry.Owned
            HiddenWindows._SetShown(each, false)
        if !HiddenWindows._WaitShown(target, false) {                       ; its program doesn't answer: it would vanish whenever it does again
            for each in [target, entry.Owned*]
                HiddenWindows._SetShown(each, true)
            HiddenWindows._Save()
            return (App.Notify(I18n.T("Hidden.Busy", title), 4000), false)
        }
        front := DllCall("GetForegroundWindow", "Ptr")
        if (!front || !HiddenWindows._IsShown(front))
            try WinActivate(next ? next : "ahk_class Progman")              ; no other window: the desktop
        entry.At := A_TickCount
        HiddenWindows.Entries.Push(entry), HiddenWindows._Changed(false)
        Logger.Debug("HiddenWindows: hidden, with " entry.Owned.Length " owned window(s)")
        SetTimer(() => HiddenWindows._CheckStays(entry, title), -HiddenWindows.WaitMs)
        if AppSettings.Feature("Windows")["HideNotice"]
            App.Notify(I18n.T("Hidden.Done", title, AppSettings.Feature("Windows")["Keyword"]), 3000)
        return true
    }

    ; Its program may have shown it again right away
    static _CheckStays(entry, title) {
        if (HiddenWindows.Find(entry.Hwnd) != entry || !HiddenWindows._SameWindow(entry) || !HiddenWindows._IsShown(entry.Hwnd))
            return
        Logger.Debug("HiddenWindows: shown again by its program right after it was hidden")
        HiddenWindows.Show(entry, false), App.Notify(I18n.T("Hidden.Back", title), 5000)
    }

    ; "Hidden Windows": the search window with only them
    static OpenList() {
        if !HiddenWindows.IsOn
            return App.Notify(I18n.T("Hidden.Off"), 4000)
        if !HiddenWindows.List().Length
            return App.Notify(I18n.T("Hidden.None"))
        SearchWindow.Show(AppSettings.Feature("Windows")["Keyword"] " " I18n.T("Hidden.Word") " ")
    }

    static ShowAllCommand() {
        count := HiddenWindows.List().Length
        HiddenWindows.ShowAll()
        App.Notify(count ? I18n.T("Hidden.AllShown", count) : I18n.T("Hidden.None"))
    }

    ; In the place they had, without bringing one to the front
    static ShowAll() {
        for entry in HiddenWindows.Entries.Clone()
            HiddenWindows.Show(entry, false)
    }

    ; false when the window is gone or its program doesn't answer (it then shows once it does)
    static Show(entry, activate := true) {
        for index, each in HiddenWindows.Entries
            if (each = entry) {
                HiddenWindows.Entries.RemoveAt(index)
                break
            }
        shown := HiddenWindows._SameWindow(entry)
        if shown {
            for each in [entry.Hwnd, entry.Owned*]
                HiddenWindows._SetShown(each, true)
            if activate {
                if (shown := HiddenWindows._WaitShown(entry.Hwnd, true)) {
                    front := DllCall("IsWindowEnabled", "Ptr", entry.Hwnd) ? entry.Hwnd : DllCall("GetLastActivePopup", "Ptr", entry.Hwnd, "Ptr")
                    try Win.BringToFront(front)                             ; (its dialog when one is open: the window itself doesn't take keys then)
                }
            }
        }
        HiddenWindows._Changed()
        return shown
    }

    ;---------------------------------------------------------------------------
    ; The list
    ;---------------------------------------------------------------------------
    static List() {
        HiddenWindows._Refresh()
        list := []
        for entry in HiddenWindows.Entries
            list.InsertAt(1, entry)
        return list
    }

    ; Floating windows of a program often have the same title (images pinned with PixPin or ALTRun): the time they were hidden tells them
    ; apart. A number in the list would change with it. Time is "" for a window that was on the taskbar
    static NameOf(hwnd, time) => WindowProvider.NameOf(hwnd) (time != "" ? " " time : "")

    static Find(hwnd) {
        for entry in HiddenWindows.Entries
            if (entry.Hwnd = hwnd)
                return entry
        return ""
    }

    ; "hidden report" (also with the interface language's word) -> true, rest = "report": only hidden windows are wanted. Without any
    ; the word is an ordinary one, looked for in the titles
    static IsListTerm(term, &rest) {
        words := StrSplit(Trim(term), " ", , 2), rest := (words.Length > 1) ? Trim(words[2]) : ""
        return words.Length && (words[1] = I18n.T("Hidden.Word") || words[1] = I18n.Strings["Hidden.Word"]) && HiddenWindows.List().Length > 0
    }

    ; Windows closed meanwhile, or shown by their own program, leave the list; what was hidden with the latter is shown too
    static _Refresh() {
        for entry in HiddenWindows.Entries.Clone()
            if (!HiddenWindows._SameWindow(entry) || HiddenWindows._IsShown(entry.Hwnd))
                HiddenWindows.Show(entry, false)
    }

    ; The window to hide for hwnd: itself or, for a dialog or tool palette, the window on the taskbar that owns it. Without one on the
    ; taskbar, the floating window itself: an image pinned with PixPin is a tool window nothing owns. 0 for what can't be hidden:
    ; the desktop, the taskbar, the Start menu and Windows Search (they have a title, as a program's window), ALTRun's own windows
    static Target(hwnd) {
        target := 0, floating := 0
        try if (WinGetClass(hwnd) = "Windows.UI.Core.CoreWindow")           ; (a Store app's window is an ApplicationFrameWindow)
            return 0
        while hwnd {
            if WindowProvider.IsSwitchable(hwnd)
                target := hwnd
            else if HiddenWindows.IsFloating(hwnd)
                floating := hwnd
            hwnd := DllCall("GetWindow", "Ptr", hwnd, "UInt", 4, "Ptr")     ; GW_OWNER
        }
        return target ? target : floating
    }

    ; A window on the screen that the taskbar doesn't show. Not those of Windows itself: the desktop, the taskbar and all else its
    ; program has (the tray's flyouts); nor the 1-pixel windows programs keep for themselves
    static IsFloating(hwnd) {
        try {
            if (!HiddenWindows._IsShown(hwnd) || WindowProvider.IsCloaked(hwnd))
                return false
            pid := WinGetPID(hwnd), taskbar := WinExist("ahk_class Shell_TrayWnd")
            if (pid = DllCall("GetCurrentProcessId") || taskbar && pid = WinGetPID(taskbar)
                || TextTools.Match(WinGetClass(hwnd), "^(#32769|Progman|WorkerW|Shell_TrayWnd|Shell_SecondaryTrayWnd)$"))
                return false
            WinGetPos(, , &w, &h, hwnd)
            return w > 1 && h > 1
        }
        return false
    }

    ; The visible windows hwnd owns, directly or through another one. Not tooltips: they go by themselves, and would come back as a
    ; leftover; nor those of Windows Terminal (see the top)
    static OwnedBy(hwnd) {
        owned := []
        for each in WinGetList() {
            if (each != hwnd && HiddenWindows._IsOwnedBy(each, hwnd) && HiddenWindows._IsShown(each)) {
                try if ((class_ := WinGetClass(each)) != "tooltips_class32" && class_ != "PseudoConsoleWindow")
                    owned.Push(each)
            }
        }
        return owned
    }

    static _IsOwnedBy(hwnd, owner) {
        while (hwnd := DllCall("GetWindow", "Ptr", hwnd, "UInt", 4, "Ptr"))
            if (hwnd = owner)
                return true
        return false
    }

    ; The window behind entry's, as Alt+Tab would go to: the first in z-order that isn't minimized
    static _NextWindow(entry) {
        for each in WinGetList()
            if (each != entry.Hwnd && !HiddenWindows._IsOwnedBy(each, entry.Hwnd) && WindowProvider.IsSwitchable(each) && !DllCall("IsIconic", "Ptr", each))
                return each
        return 0
    }

    ;---------------------------------------------------------------------------
    ; A hidden window brought to the front by its program
    ;---------------------------------------------------------------------------
    ; Watched only while there are hidden windows
    static _Watch() {
        if (HiddenWindows.Entries.Length && !HiddenWindows._hook) {
            if !HiddenWindows._callback
                HiddenWindows._callback := CallbackCreate((p*) => HiddenWindows._OnForeground(p*), , 7)
            HiddenWindows._hook := DllCall("SetWinEventHook", "UInt", 0x3, "UInt", 0x3, "Ptr", 0, "Ptr", HiddenWindows._callback
                , "UInt", 0, "UInt", 0, "UInt", 0, "Ptr")                   ; EVENT_SYSTEM_FOREGROUND, every process, WINEVENT_OUTOFCONTEXT
            if !HiddenWindows._hook
                Logger.Warn("HiddenWindows: cannot watch the window in front")
        } else if (!HiddenWindows.Entries.Length && HiddenWindows._hook)
            DllCall("UnhookWinEvent", "Ptr", HiddenWindows._hook), HiddenWindows._hook := 0
    }

    ; The callback only hands the window over: showing it waits for its program
    static _OnForeground(hook, event, hwnd, idObject, idChild, thread, time) {
        if ((idObject << 32 >> 32) = 0)                                     ; OBJID_WINDOW (the high half of a 32-bit argument isn't cleared)
            SetTimer(() => HiddenWindows.CameToFront(hwnd, time & 0xFFFFFFFF), -1)
    }

    ; hwnd came to the front at time (a 32-bit tick count): a hidden window, or a dialog of one, is shown. Not for an event from before
    ; it was hidden, such as the search window closing just now, which is still on its way
    static CameToFront(hwnd, time) {
        HiddenWindows._Refresh()
        for entry in HiddenWindows.Entries
            if ((hwnd = entry.Hwnd || HiddenWindows._IsOwnedBy(hwnd, entry.Hwnd)) && ((time - entry.At) & 0xFFFFFFFF) < 0x80000000) {
                Logger.Debug("HiddenWindows: brought to the front by its program, shown")
                return HiddenWindows.Show(entry)
            }
    }

    ;---------------------------------------------------------------------------
    ; Windows and processes
    ;---------------------------------------------------------------------------
    static _IsShown(hwnd) => DllCall("IsWindowVisible", "Ptr", hwnd) != 0

    ; SW_SHOWNA: as it was, maximized or minimized (SW_RESTORE would undo that), and not to the front
    static _SetShown(hwnd, shown) => DllCall("ShowWindowAsync", "Ptr", hwnd, "Int", shown ? 8 : 0)

    static _WaitShown(hwnd, shown) {
        end := A_TickCount + HiddenWindows.WaitMs
        while (HiddenWindows._IsShown(hwnd) != shown) {
            if (A_TickCount > end)
                return false
            Sleep(10)
        }
        return true
    }

    ; Still the window that was hidden: Windows gives the handles and process IDs of closed ones to others
    static _SameWindow(entry) {
        DllCall("GetWindowThreadProcessId", "Ptr", entry.Hwnd, "UInt*", &pid := 0)
        return pid && pid = entry.Pid && HiddenWindows.ProcessStarted(pid) = entry.Started
    }

    ; When a process started (as text: more digits than JSON numbers keep), "" when Windows doesn't tell
    static ProcessStarted(pid) {
        if !(handle := DllCall("OpenProcess", "UInt", 0x1000, "Int", 0, "UInt", pid, "Ptr"))   ; PROCESS_QUERY_LIMITED_INFORMATION
            return ""
        ok := DllCall("GetProcessTimes", "Ptr", handle, "Int64*", &created := 0, "Int64*", 0, "Int64*", 0, "Int64*", 0)
        DllCall("CloseHandle", "Ptr", handle)
        return ok ? String(created) : ""
    }

    ;---------------------------------------------------------------------------
    ; The file
    ;---------------------------------------------------------------------------
    static _Changed(save := true) {
        if save
            HiddenWindows._Save()
        HiddenWindows._Watch()
        WindowProvider.Forget()
    }

    ; Adds the windows in the file that are still hidden to Entries; returns whether a restart handed them over
    static _Load() {
        HiddenWindows._unread := false
        if !FileExist(HiddenWindows.File)
            return false
        try text := SafeFile.ReadText(HiddenWindows.File)
        catch as e {
            HiddenWindows._unread := true                                   ; not written over before it has been read
            Logger.Error("HiddenWindows: cannot read the list now - " e.Message)
            return false
        }
        try data := JSON.Parse(text)
        catch as e {
            Logger.Warn("HiddenWindows: the list is damaged - " e.Message)
            return false
        }
        if !(data is Map && data.Has("Windows") && data["Windows"] is Array)
            return false
        for each in data["Windows"] {
            if !(each is Map && each.Has("Hwnd") && each.Has("Pid") && each.Has("Started") && each.Has("Owned")
                && each["Hwnd"] is Integer && each["Pid"] is Integer && each["Started"] is String && each["Owned"] is Array)
                continue
            entry := {Hwnd: each["Hwnd"], Pid: each["Pid"], Started: each["Started"], Owned: [], At: A_TickCount
                , Time: (each.Has("Time") && each["Time"] is String) ? each["Time"] : ""}
            for hwnd in each["Owned"]
                if (hwnd is Integer)
                    entry.Owned.Push(hwnd)
            if (HiddenWindows._SameWindow(entry) && !HiddenWindows._IsShown(entry.Hwnd) && !HiddenWindows.Find(entry.Hwnd))
                HiddenWindows.Entries.Push(entry)
        }
        return data.Has("HandedOver") && data["HandedOver"] = 1
    }

    ; adding: a window about to be hidden; handOver: for the ALTRun a restart starts. Without windows there is no file
    static _Save(adding := "", handOver := false) {
        if HiddenWindows._unread {
            HiddenWindows._Load()
            if HiddenWindows._unread
                return false
        }
        windows := [], entries := HiddenWindows.Entries.Clone()
        if IsObject(adding)
            entries.Push(adding)
        for entry in entries
            windows.Push(Map("Hwnd", entry.Hwnd, "Pid", entry.Pid, "Started", entry.Started, "Owned", entry.Owned, "Time", entry.Time))
        try {
            if !windows.Length {
                if FileExist(HiddenWindows.File)
                    FileDelete(HiddenWindows.File)
                return true
            }
            SplitPath(HiddenWindows.File, , &folder), DirCreate(folder)
            JSON.WriteFile(HiddenWindows.File, Map("Windows", windows, "HandedOver", handOver ? 1 : 0))
            return true
        } catch as e {
            Logger.Error("HiddenWindows: cannot save the list - " e.Message)
            return false
        }
    }
}
