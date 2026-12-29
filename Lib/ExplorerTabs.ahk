;===============================================================================
; ExplorerTabs.ahk - open a folder in a new tab of a File Explorer window that is already open; the tab shown; list and switch tabs (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Explorer has tabs since Windows 11 22H2 (build 22621) but no switch or API to open one. What works (probed on Windows CI,
; Windows Server 2025 24H2, see Tests\Integration\ExplorerTabsCheck.ahk):
;   1. WM_COMMAND 0xA21B to the window's tab view (ShellTabWindowClass1) opens a new tab, also when the window isn't in front
;      (the command behind Ctrl+T; not documented, ExplorerTabUtility and others use it)
;   2. the new tab is the item of Shell.Application.Windows whose tab view handle (IShellBrowser::GetWindow) wasn't there before
;      (counting items would be fooled by other windows opening and closing meanwhile)
;   3. Navigate2 with the folder's PIDL as a byte array reaches any folder: no URL, so spaces, # % and Chinese need no escaping
;   4. Document.SelectItem selects a file in it (Reveal)
; Tried and not working: explorer.exe has no switch for it; Navigate2's navOpenInNewTab replaces the current tab;
; BrowseObject(SBSP_NEWBROWSER) opens no tab; the "opennewtab" verb through ShellExecute opens a new window; keys (Ctrl+T, Ctrl+L,
; typing the path) depend on the focus, the input method and tab bar add-ons. Thanks to the ideas in #440 and AHK forum t=141197 #47.
; Anything that fails returns false (LastError says why) and the caller opens a new window as before; an empty tab this
; opened is closed again.
; Modifier keys: Explorer reads them while it navigates - with Ctrl still held from Ctrl+Enter (Reveal) it takes the navigation
; for Ctrl+click, the new tab stays empty and the folder opens elsewhere - so Open first waits for Ctrl / Alt / Shift / Win to be let go.
; Two Opens can overlap: a hotkey or timer starts a second one while the first waits. A new tab is listed 60-125 ms after the
; command (CI), so the second could take the first's tab for its own; each Open takes only a new tab that no Open running now has
; taken, and the waits check once more after their deadline (the Open that interrupted may have taken longer than it).
; Network folders: parsing a path on a server that is offline waits for the network timeout on the calling thread (21 s on CI for
; an address that doesn't answer), which would hang ALTRun's window, so a network folder is first checked on a thread of its own
; for up to NetworkTimeout (Reachable); one that doesn't answer opens in a new window, where Explorer does the waiting.
;
; Usage:
;   ExplorerTabs.Supported()                          Windows 11 22H2 or later
;   ExplorerTabs.Open(folder [, file, preferred])     true = shown in a new tab of an open window (file selected in it);
;                                                     preferred: an Explorer window to use first (e.g. the one in front before)
;   ExplorerTabs.ShowOpen(folder [, file])            true = the folder was open in a window or tab, which is shown now (file selected in
;                                                     it); no tab changes its folder. false = not open (Windows 10 too: its windows)
;   ExplorerTabs.ShowIn(hwnd, folder [, file])        the tab shown in that window goes to the folder (unless it is there) and
;                                                     selects the file ("Search Current Folder"); no tabs needed (Windows 10 too)
;   ExplorerTabs.Reachable(folder)                    false when a network folder doesn't answer within NetworkTimeout
;   ExplorerTabs.CurrentItem(hwnd)                    the Shell.Application.Windows item of the tab shown in an Explorer window
;                                                     (see CurrentTab), "" when the window has none
;   ExplorerTabs.WindowTabs()                         Map of Explorer window -> its tabs [{Tab, Name, Path}], in the tab bar's order
;   ExplorerTabs.SelectTab(hwnd, tab)                 show that tab of the window (UI Automation, see SelectTab); true = shown
;   ExplorerTabs.LastError                            why the last Open returned false
;   ExplorerTabs.LastErrorExpected                    true when that is a normal case (no tabs on this Windows, no Explorer
;                                                     window open, a key held, a folder that can't be reached), not Explorer failing
;===============================================================================

#Include %A_LineFile%\..\TextTools.ahk                                         ; TextTools.Match, so a script needs only this file

class ExplorerTabs {
    static MinVersion := "10.0.22621"
    static TabTimeout := 3000, NavigateTimeout := 3000                    ; ms; on CI a tab came in 100-800 ms, a navigation in 300-550 ms
    static SelectTimeout := 3000                                          ; a new tab ignored SelectItem for more than 1.5 s once on CI
    static KeysTimeout := 2000                                            ; ms to wait for modifier keys to be let go
    static NetworkTimeout := 500                                          ; ms to wait for a network folder to answer (Reachable)
    static LastError := ""
    static LastErrorExpected := false
    static SelectInfo := ""                                               ; how the last selection went (tries, time, last state), for diagnosis
    static _claimed := Map()                                              ; new tabs taken by the Opens running now (cleared when none runs)
    static _running := 0
    static _pending := []                                                 ; network checks still waiting after NetworkTimeout
    static _endPendingTimer := ObjBindMethod(ExplorerTabs, "_EndPending")

    static Supported(version := A_OSVersion) => VerCompare(version, ExplorerTabs.MinVersion) >= 0

    static Open(folder, file := "", preferred := 0) {
        ExplorerTabs.LastError := "", ExplorerTabs.LastErrorExpected := false, ExplorerTabs.SelectInfo := ""
        if !ExplorerTabs.Supported()
            return ExplorerTabs._Fail("no tabs before Windows 11 22H2", true)
        if !(hwnd := ExplorerTabs.Target(preferred))
            return ExplorerTabs._Fail("no Explorer window open", true)
        if !ExplorerTabs.AllAnswer(ExplorerTabs.OpenAnswerMs)                                        ; (its tabs couldn't be told from the new one)
            return ExplorerTabs._Fail("an Explorer window doesn't answer", true)
        if !ExplorerTabs._WaitKeysUp()
            return ExplorerTabs._Fail("a modifier key is still held", true)
        if !ExplorerTabs.Reachable(folder)                                  ; before parsing it: that would wait for an offline server
            return ExplorerTabs._Fail("the network folder can't be reached or didn't answer in " ExplorerTabs.NetworkTimeout " ms", true)
        if !IsObject(bytes := ExplorerTabs.PidlBytes(folder))                ; before a tab is opened: no empty tab for a missing folder
            return ExplorerTabs._Fail("the folder can't be reached", true)
        ExplorerTabs._running += 1
        try {
            before := ExplorerTabs._TabSet(hwnd)
            SendMessage(0x0111, 0xA21B, 0, "ShellTabWindowClass1", "ahk_id " hwnd, , , , 2000)   ; WM_COMMAND: new tab
            if !(tab := ExplorerTabs._WaitNewTab(hwnd, before))
                return ExplorerTabs._Fail("no new tab came")
            if !(ExplorerTabs._Navigate(hwnd, tab, bytes) && ExplorerTabs._WaitPath(hwnd, tab, folder)) {
                ExplorerTabs._CloseTab(hwnd, tab)                           ; don't leave an empty tab behind
                return ExplorerTabs._Fail("the new tab didn't go to the folder")
            }
            ExplorerTabs._Show(hwnd)                                        ; in front first: a tab in a window behind may not list its files
            if (file != "")
                ExplorerTabs._Select(hwnd, tab, file)
            return true
        } catch as err {
            return ExplorerTabs._Fail(err.Message)
        } finally {
            ExplorerTabs._running -= 1
            if (ExplorerTabs._running = 0)
                ExplorerTabs._claimed.Clear()
        }
    }

    ; A folder that is open already: its window comes to the front with its tab shown, and file is selected in it. Tabs are only switched, never
    ; sent elsewhere. Windows doesn't do this itself: explorer.exe "folder" always opens another window, ShellExecute only finds a tab that is
    ; shown (probed on CI 2026-12-29). false: not open (expected), or the tab couldn't be shown (LastError)
    static ShowOpen(folder, file := "") {
        ExplorerTabs.LastError := "", ExplorerTabs.LastErrorExpected := false, ExplorerTabs.SelectInfo := ""
        if !(found := ExplorerTabs.FindTab(folder))
            return ExplorerTabs._Fail("the folder isn't open", true)
        if !(found.Only || ExplorerTabs.SelectTab(found.Window, found.Tab))
            return false                                                    ; SelectTab set LastError
        ExplorerTabs._Show(found.Window)
        if (file != "")
            ExplorerTabs._Select(found.Window, found.Tab, file)
        return true
    }

    ; {Window, Tab, Only: the window's only tab} of the tab showing folder, "" when none does: the frontmost window first, in it the tab shown
    ; first. Windows on another virtual desktop don't count, nor do hidden ones. Two ways to one place (a mapped drive and its share, a link
    ; and its target) are two folders, as in Explorer's address bar. About 16 ms with 6 tabs on CI
    static FindTab(folder) {
        if !WinExist("ahk_class CabinetWClass")
            return ""
        folder := ExplorerTabs.LongPath(folder), all := ExplorerTabs.WindowTabs()
        for hwnd in WinGetList("ahk_class CabinetWClass") {                ; in Z-order, frontmost first
            if !(all.Has(hwnd) && ExplorerTabs._Usable(hwnd))
                continue
            if (tab := ExplorerTabs.PickTab(all[hwnd], ExplorerTabs.CurrentTab(hwnd), folder))
                return {Window: hwnd, Tab: tab, Only: all[hwnd].Length = 1}
        }
        return ""
    }

    ; The tab view of the tab showing folder in a window's tabs (WindowTabs): the one shown when it does, else the first; 0 = none
    static PickTab(tabs, shown, folder) {
        first := 0
        for each in tabs {
            if !ExplorerTabs.SameFolder(each.Path, folder)
                continue
            if (each.Tab = shown)
                return shown
            first := first ? first : each.Tab
        }
        return first
    }

    ; C:\PROGRA~1 -> C:\Program Files, as Explorer names it. Only a local path with ~ is asked about: a server that is offline would be waited for
    static LongPath(folder) {
        if (!InStr(folder, "~") || ExplorerTabs.IsNetwork(folder))
            return folder
        buf := Buffer(65536)
        return DllCall("GetLongPathNameW", "Str", folder, "Ptr", buf, "UInt", 32768, "UInt") ? StrGet(buf, "UTF-16") : folder
    }

    ; The tab shown in the window goes to folder (Navigate2, which keeps it in that tab) and selects file in it: the result of
    ; "Search Current Folder" shown where the search started. Already at that folder: only selects. true = the tab shows the folder (whether
    ; the file got selected: SelectInfo); false (LastError) when the window is gone, a key is held, the folder can't be reached or the tab didn't get there
    static ShowIn(hwnd, folder, file := "") {
        ExplorerTabs.LastError := "", ExplorerTabs.LastErrorExpected := false, ExplorerTabs.SelectInfo := ""
        if !ExplorerTabs._Usable(hwnd)
            return ExplorerTabs._Fail("the Explorer window is gone", true)
        if !ExplorerTabs.AllAnswer(ExplorerTabs.OpenAnswerMs)
            return ExplorerTabs._Fail("an Explorer window doesn't answer", true)
        if !(tab := ExplorerTabs.CurrentTab(hwnd))
            return ExplorerTabs._Fail("the window has no tab view")
        if !ExplorerTabs._WaitKeysUp()
            return ExplorerTabs._Fail("a modifier key is still held", true)
        try {
            if !ExplorerTabs.SameFolder(ExplorerTabs._Path(hwnd, tab), folder) {
                if !ExplorerTabs.Reachable(folder)
                    return ExplorerTabs._Fail("the network folder can't be reached or didn't answer in " ExplorerTabs.NetworkTimeout " ms", true)
                if !IsObject(bytes := ExplorerTabs.PidlBytes(folder))
                    return ExplorerTabs._Fail("the folder can't be reached", true)
                if !(ExplorerTabs._Navigate(hwnd, tab, bytes) && ExplorerTabs._WaitPath(hwnd, tab, folder))
                    return ExplorerTabs._Fail("the tab didn't go to the folder")
            }
            ExplorerTabs._Show(hwnd)
            if (file != "")                                                 ; not selected: still true (the folder is shown), SelectInfo says why
                ExplorerTabs._Select(hwnd, tab, file)
            return true
        } catch as err {
            return ExplorerTabs._Fail(err.Message)
        }
    }

    ; The window to use: preferred when it is a visible Explorer window, else the frontmost visible one on the current virtual desktop
    static Target(preferred := 0) {
        if ExplorerTabs._Usable(preferred)
            return preferred
        for hwnd in WinGetList("ahk_class CabinetWClass")                  ; in Z-order, frontmost first
            if ExplorerTabs._Usable(hwnd)
                return hwnd
        return 0
    }

    static _Usable(hwnd) {
        if !(hwnd && WinExist("ahk_id " hwnd) && DllCall("IsWindowVisible", "Ptr", hwnd))
            return false
        try {
            if (WinGetClass("ahk_id " hwnd) != "CabinetWClass")
                return false
        } catch
            return false
        return ExplorerTabs._OnCurrentDesktop(hwnd)
    }

    ; IVirtualDesktopManager::IsWindowOnCurrentVirtualDesktop; true when it can't be told
    static _OnCurrentDesktop(hwnd) {
        static manager := ""
        try {
            if !IsObject(manager)
                manager := ComObject("{AA509086-5CA9-4C25-8F95-589D3C07B48A}", "{A5CD92FF-29BE-454C-8D04-D82879FB3F1B}")
            onCurrent := 1
            ComCall(3, manager, "Ptr", hwnd, "Int*", &onCurrent)
            return onCurrent != 0
        }
        return true
    }

    ; The tab shown in an Explorer window. Every tab is an item of Shell.Application.Windows with the window's HWND, listed in the
    ; order the tabs were opened, so the first item with that HWND is the first tab, not the one shown (#521). Each tab has its own
    ; tab view (ShellTabWindowClass, a child of the window, see _TabOf), and the view of the tab shown is the frontmost of them
    ; (CurrentTab). The item whose view that is; when no item has it (a tab add-on, a Windows that answers differently), the
    ; first item of the window, as before
    static CurrentItem(hwnd) {
        if !hwnd
            return ""
        view := ExplorerTabs.CurrentTab(hwnd), first := ""
        try {
            for item in ExplorerTabs.Windows() {
                try {
                    if (item.HWND != hwnd)
                        continue
                } catch
                    continue
                if (view && ExplorerTabs._TabOf(item) = view)
                    return item
                if !IsObject(first)
                    first := item
            }
        }
        return first
    }

    ; The tab view of the tab shown: the frontmost ShellTabWindowClass child of the window (ShellTabWindowClass1), 0 when it has
    ; none. Explorer keeps the views of all tabs visible (probed on CI, Windows Server 2025: 7 tabs, 7 visible views) and brings
    ; the shown one to the top: after a new tab and after switching with Ctrl+1 / Ctrl+2 / Ctrl+4 it was the frontmost
    static CurrentTab(hwnd) => DllCall("FindWindowExW", "Ptr", hwnd, "Ptr", 0, "Str", "ShellTabWindowClass", "Ptr", 0, "Ptr")

    ; Shell.Application.Windows, none while an Explorer window hangs (a network drive that is gone...): each item's properties are asked
    ; of its window's thread, one after the other and without a time limit, so a single hung window held ALTRun until it went on
    ; (7.3 s in a test of 8 s, Windows CI 2026-12-26), whichever window was asked about
    static Windows() => ExplorerTabs.AllAnswer() ? ComObject("Shell.Application").Windows : []

    ; ms for a window to answer: one just opened or loading a folder is only slow. One that didn't is asked for a moment only until it answers
    ; again, so a hang is waited for once
    static AnswerMs := 1000, SilentMs := 50, OpenAnswerMs := 2000
    static _silent := Map()

    static AllAnswer(ms := ExplorerTabs.AnswerMs) {
        next := (parent, after, className) => DllCall("FindWindowExW", "Ptr", parent, "Ptr", after, "Str", className, "Ptr", 0, "Ptr")
        hwnd := 0                                                           ; not WinGetList: Windows can hide a hung window behind a copy ("Not Responding")
        while (hwnd := next(0, hwnd, "CabinetWClass")) {
            if !ExplorerTabs.Answers(hwnd, ms)
                return false
            view := 0                                                       ; the tabs, which can run in threads of their own
            while (view := next(hwnd, view, "ShellTabWindowClass"))
                if !ExplorerTabs.Answers(view, ms)
                    return false
        }
        return true
    }

    static Answers(hwnd, ms := ExplorerTabs.AnswerMs) {
        limit := ExplorerTabs._silent.Has(hwnd) ? ExplorerTabs.SilentMs : ms
        if DllCall("SendMessageTimeoutW", "Ptr", hwnd, "UInt", 0, "Ptr", 0, "Ptr", 0, "UInt", 2, "UInt", limit, "Ptr*", 0) {   ; WM_NULL, SMTO_ABORTIFHUNG
            if ExplorerTabs._silent.Has(hwnd)
                ExplorerTabs._silent.Delete(hwnd)
            return true
        }
        if ExplorerTabs._silent.Count > 50                                  ; windows long gone
            ExplorerTabs._silent.Clear()
        ExplorerTabs._silent[hwnd] := true
        return false
    }

    ; [{Tab: tab view handle, Item}] of the window's tabs (Shell.Application.Windows has an item for every tab)
    static _Tabs(hwnd) {
        tabs := []
        for item in ExplorerTabs.Windows() {
            try {
                if (item.HWND != hwnd)
                    continue
            } catch
                continue
            tabs.Push({Tab: ExplorerTabs._TabOf(item), Item: item})
        }
        return tabs
    }

    ; Every Explorer window's tabs, read once: Map(window -> [{Tab: tab view handle, Name: the tab's title, Path: its folder, "" for
    ; one that isn't a folder on disk (This PC, Home)}]), each window's tabs in the order they were opened, which is the tab bar's
    ; order (probed on CI, Tests\Probe\ExplorerTabSelect). LocationURL is one call where Document.Folder.Self.Path is four across
    ; processes; with 5 tabs this took 15 ms on CI. An empty Map when Shell.Application can't be asked
    static WindowTabs() {
        found := Map()
        try {
            for item in ExplorerTabs.Windows() {
                try {
                    hwnd := item.HWND, name := item.LocationName, link := item.LocationURL
                } catch
                    continue
                if !found.Has(hwnd)
                    found[hwnd] := []
                found[hwnd].Push({Tab: ExplorerTabs._TabOf(item), Name: name, Path: ExplorerTabs._UrlPath(link)})
            }
        }
        return found
    }

    ; file:///C:/A%20b -> C:\A b, file://server/share -> \\server\share; "" for anything else (an empty URL for This PC and other
    ; places that aren't folders on disk). Escapes are UTF-8 bytes; PathCreateFromUrlW reads them in the ANSI code page (a Chinese character came out as
    ; three Latin letters), so they are decoded here
    static _UrlPath(link) {
        if (SubStr(link, 1, 5) != "file:")
            return ""
        rest := SubStr(link, 6)
        rest := (SubStr(rest, 1, 3) = "///") ? SubStr(rest, 4) : (SubStr(rest, 1, 2) = "//") ? "\\" SubStr(rest, 3) : rest
        rest := StrReplace(rest, "/", "\")
        decoded := "", bytes := Buffer(StrLen(rest)), count := 0, i := 1, size := StrLen(rest)
        while (i <= size) {
            hex := SubStr(rest, i + 1, 2)
            if (SubStr(rest, i, 1) = "%" && StrLen(hex) = 2 && IsXDigit(hex)) {
                NumPut("UChar", Integer("0x" hex), bytes, count), count += 1, i += 3
                continue
            }
            if count
                decoded .= StrGet(bytes, count, "UTF-8"), count := 0
            decoded .= SubStr(rest, i, 1), i += 1
        }
        if count
            decoded .= StrGet(bytes, count, "UTF-8")
        return decoded
    }

    ; Show a tab of a window. Windows has no API for it, and keys (Ctrl+Tab, Ctrl+number) depend on the focus, so UI Automation
    ; selects the tab's item on the tab bar (SelectionItem.Select, Invoke when an item has no SelectionItem). Probed on CI: it
    ; works with the window in front and behind another (Explorer then comes to the front), not while it is minimized, so the
    ; window is restored first. Which item: the one with the tab's title when exactly one has it, else the one at the tab's
    ; place when the tab bar has as many items as the window has tabs (WindowTabs: same order); otherwise nothing is guessed.
    ; true when that tab is shown afterwards (CurrentTab); false: LastError says why (expected: the window or the tab is gone);
    ; SelectInfo: how the item was found and how long it took
    static SelectTab(hwnd, tab) {
        ExplorerTabs.LastError := "", ExplorerTabs.LastErrorExpected := false, ExplorerTabs.SelectInfo := ""
        if !(hwnd && WinExist("ahk_id " hwnd))
            return ExplorerTabs._Fail("the Explorer window is gone", true)
        if (tab && ExplorerTabs.CurrentTab(hwnd) = tab)
            return true
        tabs := ExplorerTabs._Tabs(hwnd), place := 0, name := ""
        for index, each in tabs
            if (each.Tab = tab) {
                place := index
                try name := each.Item.LocationName
            }
        if !(tab && place)
            return ExplorerTabs._Fail("the tab has been closed", true)
        try {
            if (WinGetMinMax("ahk_id " hwnd) = -1)
                WinRestore("ahk_id " hwnd)
        }
        start := A_TickCount
        loop 3 {                                                            ; a window just restored may not show its tab bar yet
            try way := ExplorerTabs._UiaSelect(hwnd, name, place, tabs.Length)
            catch as err
                return ExplorerTabs._Fail("UI Automation: " err.Message)
            if (way != "" || !InStr(ExplorerTabs.LastError, "has 0 items"))
                break
            Sleep(200)
        }
        if (way = "")
            return false                                                    ; _UiaSelect set LastError
        deadline := A_TickCount + 1000
        while (ExplorerTabs.CurrentTab(hwnd) != tab && A_TickCount < deadline)
            Sleep(20)
        ExplorerTabs.SelectInfo := way ", " (A_TickCount - start) " ms"
        if (ExplorerTabs.CurrentTab(hwnd) != tab)
            return ExplorerTabs._Fail("selected " way ", but another tab is shown")
        return true
    }

    ; Find the tab bar's items (control type TabItem) and select one: its title name if exactly one has it, else number place of count.
    ; The tab bar is a WinUI island (a DesktopChildSiteBridge child window), searched first: the whole window has the file list too,
    ; which can be thousands of items. Returns how the item was chosen, "" when none could be (LastError says why). Raw COM
    ; pointers, released in finally
    static _UiaSelect(hwnd, name, place, count) {
        static uia := ""
        static IID_SelectionItem := ExplorerTabs._Guid("{A8EFA66A-0FDA-421A-9194-38021F3578EA}")
        static IID_Invoke := ExplorerTabs._Guid("{FB377FBE-8EA6-46D5-9C73-6499642D3059}")
        if !IsObject(uia)                                                   ; CUIAutomation, IUIAutomation
            uia := ComObject("{FF48DBA4-60EF-4201-AA87-54103EEF594E}", "{30CBE57D-D9D0-452A-AB13-7AC5AC4825EE}")
        held := [], cond := 0
        try {
            variant := Buffer(24, 0)                                        ; VARIANT: VT_I4 UIA_TabItemControlTypeId
            NumPut("UShort", 3, variant, 0), NumPut("Int", 50019, variant, 8)
            if (A_PtrSize = 8)                                              ; CreatePropertyCondition(UIA_ControlTypePropertyId, VARIANT by value)
                ComCall(23, uia, "Int", 30003, "Ptr", variant, "Ptr*", &cond)
            else
                ComCall(23, uia, "Int", 30003, "Int64", NumGet(variant, 0, "Int64"), "Int64", NumGet(variant, 8, "Int64"), "Ptr*", &cond)
            roots := []
            child := 0
            while (child := DllCall("FindWindowExW", "Ptr", hwnd, "Ptr", child, "Str", "Microsoft.UI.Content.DesktopChildSiteBridge", "Ptr", 0, "Ptr"))
                roots.Push(child)
            roots.Push(hwnd)                                                ; then the whole window, when the islands have no tab items
            items := [], where := ""
            for root in roots {
                element := 0, found := 0
                ComCall(6, uia, "Ptr", root, "Ptr*", &element)              ; ElementFromHandle
                if !element
                    continue
                held.Push(element)
                ComCall(6, element, "Int", 4, "Ptr", cond, "Ptr*", &found)  ; FindAll(TreeScope_Descendants)
                if !found
                    continue
                held.Push(found)
                length := 0
                ComCall(3, found, "Int*", &length)
                loop length {
                    item := 0
                    ComCall(4, found, "Int", A_Index - 1, "Ptr*", &item)
                    if !item
                        continue
                    held.Push(item)
                    bstr := 0, title := ""
                    try ComCall(23, item, "Ptr*", &bstr)                    ; get_CurrentName
                    if bstr
                        title := StrGet(bstr, "UTF-16"), DllCall("oleaut32\SysFreeString", "Ptr", bstr)
                    items.Push({Element: item, Name: title})
                }
                if items.Length {
                    where := (root = hwnd) ? "window" : "tab bar"
                    break
                }
            }
            pick := 0, same := 0
            for index, each in items
                if (name != "" && each.Name = name)
                    same += 1, pick := index
            way := "by title"
            if (same != 1) {
                if (items.Length != count)
                    return (ExplorerTabs._Fail("the tab bar has " items.Length " items for " count " tabs and " same " titled '" name "'"), "")
                pick := place, way := "by place"
            }
            way .= " (" pick " of " items.Length " in the " where ")"
            pattern := 0
            ComCall(14, items[pick].Element, "Int", 10010, "Ptr", IID_SelectionItem, "Ptr*", &pattern)   ; GetCurrentPatternAs(SelectionItem)
            if pattern {
                held.Push(pattern)
                ComCall(3, pattern)                                         ; Select
                return way
            }
            ComCall(14, items[pick].Element, "Int", 10000, "Ptr", IID_Invoke, "Ptr*", &pattern)          ; Invoke, for a tab bar without SelectionItem
            if !pattern
                return (ExplorerTabs._Fail("the tab's item can't be selected or invoked"), "")
            held.Push(pattern)
            ComCall(3, pattern)
            return way ", invoked"
        } finally {
            for pointer in held
                ObjRelease(pointer)
            if cond
                ObjRelease(cond)
        }
    }

    static _Guid(text) {
        guid := Buffer(16)
        DllCall("ole32\CLSIDFromString", "Str", text, "Ptr", guid)
        return guid
    }

    static _TabSet(hwnd) {
        set := Map()
        for each in ExplorerTabs._Tabs(hwnd)
            if each.Tab
                set[each.Tab] := true
        return set
    }

    static _Item(hwnd, tab) {
        for each in ExplorerTabs._Tabs(hwnd)
            if (each.Tab = tab)
                return each.Item
        return ""
    }

    ; The tab view handle of an item: IShellBrowser's GetWindow (IOleWindow, the fourth method)
    static _TabOf(item) {
        static IID_IShellBrowser := "{000214E2-0000-0000-C000-000000000046}"
        try {
            browser := ComObjQuery(item, IID_IShellBrowser, IID_IShellBrowser)
            tab := 0
            ComCall(3, browser, "Ptr*", &tab)
            return tab
        }
        return 0
    }

    ; The new tab: one the window didn't have before and no other Open running now has taken (see the header)
    static _WaitNewTab(hwnd, before) {
        deadline := A_TickCount + ExplorerTabs.TabTimeout
        loop {
            for each in ExplorerTabs._Tabs(hwnd)
                if (each.Tab && !before.Has(each.Tab) && !ExplorerTabs._claimed.Has(each.Tab)) {
                    ExplorerTabs._claimed[each.Tab] := true
                    return each.Tab
                }
            if (A_TickCount >= deadline)
                return 0
            Sleep(50)
        }
    }

    ; Navigate2 with the folder's PIDL (VT_ARRAY | VT_UI1), which only moves that tab
    static _Navigate(hwnd, tab, bytes) {
        if !IsObject(item := ExplorerTabs._Item(hwnd, tab))
            return false
        item.Navigate2(bytes)
        return true
    }

    ; \\server\share\... or a mapped network drive (GetDriveType answers without the network)
    static IsNetwork(path) {
        if (SubStr(path, 1, 2) = "\\")
            return true
        return TextTools.Match(path, "^[A-Za-z]:") > 0 && DllCall("GetDriveTypeW", "Str", SubStr(path, 1, 2) "\", "UInt") = 4   ; DRIVE_REMOTE
    }

    ; Whether a folder can be opened without waiting: local folders aren't checked here (PidlBytes tells a missing one quickly);
    ; a network folder must be there within NetworkTimeout ms (see the header)
    static Reachable(folder) => !ExplorerTabs.IsNetwork(folder) || ExplorerTabs.FolderWithin(folder, ExplorerTabs.NetworkTimeout)

    ; Whether folder is a folder, asked on a thread of its own and waited for up to timeout ms; false when it isn't or didn't answer.
    ; GetFileAttributesW takes one pointer and returns a DWORD, so it serves as the thread routine itself and its result is the
    ; thread's exit code (probed on CI: an offline server timed out after 500 ms, the thread ending 21 s later; \\localhost\C$ 0 ms).
    ; The wait sleeps, so hotkeys and timers keep working meanwhile. A thread still waiting keeps its handle and path buffer in
    ; _pending until it ends (_EndPending)
    static FolderWithin(folder, timeout) {
        static routine := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "kernel32", "Ptr"), "AStr", "GetFileAttributesW", "Ptr")
        buf := Buffer(StrPut(folder, "UTF-16")), StrPut(folder, buf, "UTF-16")
        if !(routine && (hThread := DllCall("CreateThread", "Ptr", 0, "UPtr", 0, "Ptr", routine, "Ptr", buf, "UInt", 0, "Ptr", 0, "Ptr")))
            return false
        deadline := A_TickCount + timeout
        while (DllCall("WaitForSingleObject", "Ptr", hThread, "UInt", 0, "UInt") = 0x102) {     ; WAIT_TIMEOUT: still running
            if (A_TickCount >= deadline) {
                ExplorerTabs._pending.Push({Thread: hThread, Path: buf})
                SetTimer(ExplorerTabs._endPendingTimer, 1000)
                return false
            }
            Sleep(15)
        }
        attributes := 0xFFFFFFFF
        DllCall("GetExitCodeThread", "Ptr", hThread, "UInt*", &attributes)
        DllCall("CloseHandle", "Ptr", hThread)
        return attributes != 0xFFFFFFFF && (attributes & 0x10) != 0          ; INVALID_FILE_ATTRIBUTES, FILE_ATTRIBUTE_DIRECTORY
    }

    static _EndPending() {
        waiting := []
        for each in ExplorerTabs._pending
            if (DllCall("WaitForSingleObject", "Ptr", each.Thread, "UInt", 0, "UInt") = 0x102)
                waiting.Push(each)
            else
                DllCall("CloseHandle", "Ptr", each.Thread)
        ExplorerTabs._pending := waiting
        if !waiting.Length
            SetTimer(ExplorerTabs._endPendingTimer, 0)
    }

    ; The PIDL of a path as a COM byte array, "" when the path can't be parsed
    static PidlBytes(path) {
        pidl := 0
        if (DllCall("shell32\SHParseDisplayName", "WStr", path, "Ptr", 0, "Ptr*", &pidl, "UInt", 0, "Ptr", 0, "Int") < 0 || !pidl)
            return ""
        try {
            size := DllCall("shell32\ILGetSize", "Ptr", pidl, "UInt")
            bytes := ComObjArray(0x11, size)                                ; VT_UI1
            Loop size
                bytes[A_Index - 1] := NumGet(pidl, A_Index - 1, "UChar")
            return bytes
        } finally
            DllCall("ole32\CoTaskMemFree", "Ptr", pidl)
    }

    static _WaitPath(hwnd, tab, folder) {
        deadline := A_TickCount + ExplorerTabs.NavigateTimeout
        loop {
            if ExplorerTabs.SameFolder(ExplorerTabs._Path(hwnd, tab), folder)
                return true
            if (A_TickCount >= deadline)
                return false
            Sleep(50)
        }
    }

    static _Path(hwnd, tab) {
        try return ExplorerTabs._Item(hwnd, tab).Document.Folder.Self.Path
        return ""
    }

    static SameFolder(a, b) => (a != "" && StrLower(RTrim(a, "\ ")) = StrLower(RTrim(b, "\ ")))

    ; Select a file of the folder in that tab (select, deselect the others, make it visible, focus it). A tab that has only just
    ; reached the folder may not list its files yet and ignore it: on CI some new tabs listed no files at all for 3 s (items 0),
    ; so the window is brought up before (Open) and, with still no files after 1 s, the tab is refreshed once. Checked and tried
    ; again for up to SelectTimeout; true = selected; SelectInfo says how it went
    static _Select(hwnd, tab, file) {
        deadline := A_TickCount + ExplorerTabs.SelectTimeout, tries := 0, start := A_TickCount, refreshed := false
        loop {
            tries += 1, state := ""
            try {
                item := ExplorerTabs._Item(hwnd, tab)
                if !IsObject(item) {
                    state := "tab not found"
                } else {
                    doc := item.Document
                    count := doc.Folder.Items().Count
                    state := "at '" doc.Folder.Self.Path "' items " count
                    if (count = 0 && !refreshed && A_TickCount - start > 1000) {   ; still no files listed: have the tab list them again
                        refreshed := true
                        item.Refresh()
                    }
                    if !IsObject(fileItem := doc.Folder.ParseName(file)) {
                        state .= ", no " file
                    } else {
                        doc.SelectItem(fileItem, 1 | 4 | 8 | 16)
                        chosen := doc.SelectedItems()
                        state .= ", selected " chosen.Count (chosen.Count ? " '" chosen.Item(0).Path "'" : "")
                        if (chosen.Count = 1 && chosen.Item(0).Path = fileItem.Path) {
                            ExplorerTabs.SelectInfo := "ok after " tries " tries, " (A_TickCount - start) " ms" (refreshed ? ", refreshed" : "")
                            return true
                        }
                    }
                }
            } catch as err {
                state .= " error: " err.Message
            }
            if (A_TickCount >= deadline) {
                ExplorerTabs.SelectInfo := "failed after " tries " tries, " (A_TickCount - start) " ms" (refreshed ? ", refreshed" : "") "; last: " state
                    . "; window in front: " (WinActive("ahk_id " hwnd) ? "yes" : "no")
                return false
            }
            Sleep(100)
        }
    }

    static _CloseTab(hwnd, tab) {
        try ExplorerTabs._Item(hwnd, tab).Quit()                          ; IWebBrowser2.Quit on a tab's item closes that tab only
    }

    static _Show(hwnd) {
        try {
            if (WinGetMinMax("ahk_id " hwnd) = -1)
                WinRestore("ahk_id " hwnd)
            WinActivate("ahk_id " hwnd)
        }
    }

    ; true when Ctrl, Alt, Shift and the Win keys are all up (their logical state, which remote desktop tools set too)
    static _WaitKeysUp() {
        deadline := A_TickCount + ExplorerTabs.KeysTimeout
        loop {
            down := false
            for key in ["Ctrl", "Alt", "Shift", "LWin", "RWin"]
                down := down || GetKeyState(key)
            if !down
                return true
            if (A_TickCount >= deadline)
                return false
            Sleep(30)
        }
    }

    static _Fail(reason, expected := false) {
        ExplorerTabs.LastError := reason, ExplorerTabs.LastErrorExpected := expected
        return false
    }
}
