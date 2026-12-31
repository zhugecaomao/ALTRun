;===============================================================================
; WindowProvider.ahk - switches to windows that are already open (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Like PowerToys Run's Window Walker and Raycast's Switch Windows: type a window title or program name,
; Enter switches to it (restoring it first if minimized).
;   "w word" (Keyword)     searches windows only; only "w " lists all windows (in z-order, the one in use last: _InUseLast). The command
;                          Switch Window opens that list, whatever the keyword is (OpenList)
;   "w hidden word"        only the windows hidden with ALTRun (HiddenWindows); "w " lists them after the open ones
;   typing directly        with InDefaultResults = 1, windows whose title matches well show too (after applications and commands, at most 3)
; Actions panel (→, built when it opens: Actions): Window Info, copy the lines a window list takes (ahk_exe program.exe / ahk_class
; Class), the title or the program's path, show the program in the file manager, close the window. Every window is a result of its own (three documents open in Word: three results).
; File Explorer: every tab is a result of its own (title: the folder's name, subtitle: its path; the tab shown first, then the others
; in the tab bar's order); Enter shows that tab (ExplorerTabs.SelectTab) and switches to the window.
; Only windows visible on the taskbar are listed: visible, with a title, not tool windows / windows owned by another window,
; not on another virtual desktop (DWM cloaked), and none of ALTRun's own windows.
; The window list is reused within a search; typing within 1 s doesn't enumerate again.
;
; Settings (ALTRun.json -> Features.Windows): Enabled / Keyword / InDefaultResults
; ProgramWindow: with Keyboard.SwitchToRunning, Enter on a program (an application, a custom command for an .exe) that has a window
; in this list switches to it instead of starting another (SearchWindow._RunEnter; the status bar says so, SearchStatusBar.EnterTitle)
;===============================================================================

class WindowProvider {
    static Id := "Windows"
    static Icon => IconCache.Own("SwitchWindow", "res:imageres.dll,-110")
    static CacheMs := 1000
    static _list := [], _listTime := 0

    static Init() {
    }

    static Search(query) {
        options := AppSettings.Feature("Windows")
        exclusive := false, term := query.Text
        if query.MatchKeyword([options["Keyword"]], &rest) {
            term := rest, exclusive := true
        } else if (!options["InDefaultResults"] || StrLen(query.Text) < 2) {
            return []
        }
        hiddenOnly := exclusive && HiddenWindows.IsListTerm(term, &hiddenTerm)
        if hiddenOnly
            term := hiddenTerm
        windows := exclusive ? WindowProvider._InUseLast(WindowProvider.List(), App.PreviousWindow) : WindowProvider.List()
        needle := StrLower(Trim(term))
        scores := Map()
        for index, window in windows {
            if (hiddenOnly && !window.HasProp("Hidden"))
                continue
            score := (needle = "") ? 100 - index * 0.01 : FuzzyMatcher.BestKey(needle, window.Keys)
            if (score > 0 && (exclusive || score >= 60))                   ; only good matches in the default results, to avoid a pile of browser tabs
                scores[index] := score
        }
        results := []
        for index in FuzzyMatcher.TopIndexes(scores, exclusive ? ProviderRegistry.MaxResults : 3) {
            window := windows[index]
            results.Push(WindowProvider.ItemFor(window, scores[index] - (exclusive ? 0 : 14), exclusive))
        }
        return results
    }

    ; "Switch Window": the search window with the list
    static OpenList() {
        if !HiddenWindows.IsOn
            return App.Notify(I18n.T("Win.Off"), 4000)
        SearchWindow.Show(AppSettings.Feature("Windows")["Keyword"] " ")
    }

    ; The list with the window ALTRun was called over (previous; for a dialog, the window it belongs to) after the other open ones, all
    ; tabs of an Explorer window with it: there is no use in switching to it, and Enter goes to the window used before, as Alt+Tab (#1154).
    ; A new list: the windows are kept in z-order for the others that read them
    static _InUseLast(list, previous) {
        inUse := previous ? DllCall("GetAncestor", "Ptr", previous, "UInt", 3, "Ptr") : 0   ; GA_ROOTOWNER
        others := [], mine := [], hidden := []
        for window in list
            (window.HasProp("Hidden") ? hidden : (window.Hwnd = previous || window.Hwnd = inUse) ? mine : others).Push(window)
        others.Push(mine*), others.Push(hidden*)
        return others
    }

    static ItemFor(window, score, exclusive := false) {
        hwnd := window.Hwnd, tab := window.HasProp("Tab") ? window.Tab : 0
        hidden := window.HasProp("Hidden"), size := window.HasProp("Size") ? " - " window.Size : ""
        subtitle := tab ? I18n.T("Win.Tab", window.Folder != "" ? window.Folder : window.Title) : I18n.T("Win.Subtitle", window.Process size)
        return ResultItem(hidden ? I18n.T("Win.HiddenTitle", window.Name) : window.Title, subtitle, {
            Badge: hidden ? "Hidden" : "",                                 ; (the word at the end of a long title is cut off)
            Icon: (window.Path != "") ? window.Path : "res:imageres.dll,-102", Score: score, Exclusive: exclusive,
            Arg: window.Title, Source: window, RunTitle: I18n.T("Action.SwitchWindow"),   ; (Enter's name in the actions panel and the status bar)                              ; no Uid: results with the same Uid are merged (one window per program), and a window isn't worth learning
            OnRun: (*) => WindowProvider.Activate(hwnd, tab)
        })
    }

    ; The actions panel of a window's result (ResultActions.ListFor), after switching to it: what Window Info shows, the lines to copy
    ; for the window lists of Preferences and a hotkey's "Works in" (WindowPicker.Lines), the program; closing it last
    static Actions(item) {
        window := item.Source, hwnd := window.Hwnd, list := []
        add(title, subtitle, icon, fn) => list.Push(ResultItem(title, subtitle, {Icon: icon, OnRun: fn}))
        add(I18n.T("Sys.WindowInfo"), I18n.T("Action.WindowInfoHint"), WindowInfo.Icon, (*) => WindowInfo.Show(hwnd))
        for line in WindowPicker.Lines({Exe: window.Process, Class: window.Class, Title: ""})   ; ahk_exe / ahk_class
            add(I18n.T("Action.CopyLine", line.Line), WindowPicker.KindText(line.Kind), ResultActions.CopyIcon, ((text, *) => ActionCatalog.CopyText(text)).Bind(line.Line))
        add(I18n.T("Action.CopyTitle"), window.Title, ResultActions.CopyIcon, (*) => ActionCatalog.CopyText(window.Title))
        if window.HasProp("Tab") {                                          ; an Explorer tab: its folder, not explorer.exe
            if (window.Folder != "")
                add(I18n.T("Action.CopyPath"), window.Folder, ResultActions.CopyIcon, (*) => ActionCatalog.CopyText(window.Folder))
        } else if (window.Path != "") {
            add(I18n.T("Action.CopyPath"), window.Path, ResultActions.CopyIcon, (*) => ActionCatalog.CopyText(window.Path))
            add(I18n.T("Action.Reveal"), window.Path, "folder:", (*) => ActionCatalog.Reveal(window.Path))
        }
        if !window.HasProp("Hidden")
            add(I18n.T("Sys.HideWindow"), window.Title, HiddenWindows.Icon, (*) => HiddenWindows.Hide(hwnd))
        add(I18n.T("Action.CloseWindow"), window.Title, "res:imageres.dll,-98", (*) => WindowProvider.Close(hwnd))
        return list
    }

    ; The windows on the taskbar, in z-order (frontmost first): [{Hwnd, Title, Process, Path, Keys}]; an Explorer window's tabs
    ; each take its place (ExpandTabs), with Tab (the tab view handle) and Folder too. Last, the windows hidden with ALTRun
    ; (Hidden: true, Name: the title shown, Size: of a floating one)
    static List() {
        if (A_TickCount - WindowProvider._listTime < WindowProvider.CacheMs)
            return WindowProvider._list
        list := [], explorer := false
        for hwnd in WinGetList() {
            if (!WindowProvider.IsSwitchable(hwnd) || !IsObject(window := WindowProvider._Describe(hwnd)))
                continue
            explorer := explorer || window.Class = "CabinetWClass"
            list.Push(window)
        }
        if explorer                                                         ; Shell.Application is asked only when an Explorer window is open
            list := WindowProvider.ExpandTabs(list, ExplorerTabs.WindowTabs(), (h) => ExplorerTabs.CurrentTab(h))
        for entry in HiddenWindows.List()
            if IsObject(window := WindowProvider._Describe(entry.Hwnd)) {
                window.Hidden := true, window.Name := HiddenWindows.NameOf(entry.Hwnd, entry.Time), list.Push(window)
                if (entry.Time != "") {                                     ; a floating window: found by that time too; its size helps to know it
                    window.Keys.Push(FuzzyMatcher.Key(window.Name))
                    try WinGetPos(, , &w, &h, entry.Hwnd), window.Size := w " × " h
                }
            }
        WindowProvider._list := list, WindowProvider._listTime := A_TickCount
        return list
    }

    ; The next search lists the windows again
    static Forget() {
        WindowProvider._listTime := 0
    }

    ; A window as List gives it, "" when it is gone. The handle itself, not "ahk_id": that wouldn't find a hidden window
    static _Describe(hwnd) {
        try title := WindowProvider.NameOf(hwnd), process := WinGetProcessName(hwnd)
        catch
            return ""
        exePath := "", className := ""
        try exePath := WinGetProcessPath(hwnd)
        try className := WinGetClass(hwnd)
        return {Hwnd: hwnd, Title: title, Process: process, Path: exePath, Class: className
            , Keys: [FuzzyMatcher.Key(title), FuzzyMatcher.Key(TextTools.Replace(process, "i)\.exe$")), FuzzyMatcher.PinyinKey(title)]}
    }

    ; Each Explorer window (Class CabinetWClass) in list replaced by its tabs (tabs: ExplorerTabs.WindowTabs), the tab shown first
    ; (current: window -> its tab view handle, ExplorerTabs.CurrentTab), then the others in the tab bar's order. A tab: the window's
    ; fields, Title its name, Tab, Folder ("" when it isn't a folder on disk), matched by its name and the program's. A window with no
    ; tabs listed (Shell.Application didn't answer) stays as it is
    static ExpandTabs(list, tabs, current) {
        expanded := []
        for window in list {
            if (window.Class != "CabinetWClass" || !tabs.Has(window.Hwnd) || !tabs[window.Hwnd].Length) {
                expanded.Push(window)
                continue
            }
            shown := current(window.Hwnd), ordered := []
            for tab in tabs[window.Hwnd]
                if (shown && tab.Tab = shown)
                    ordered.InsertAt(1, tab)
                else
                    ordered.Push(tab)
            name := TextTools.Replace(window.Process, "i)\.exe$")
            for tab in ordered {
                title := (tab.Name != "") ? tab.Name : window.Title
                expanded.Push({Hwnd: window.Hwnd, Title: title, Process: window.Process, Path: window.Path, Class: window.Class
                    , Tab: tab.Tab, Folder: tab.Path
                    , Keys: [FuzzyMatcher.Key(title), FuzzyMatcher.Key(name), FuzzyMatcher.PinyinKey(title)]})
            }
        }
        return expanded
    }

    ; The same test as the taskbar: visible, with a title, not a tool window, no owner, not hidden by DWM (another virtual desktop / a suspended Store app)
    static IsSwitchable(hwnd) {
        try {
            if !DllCall("IsWindowVisible", "Ptr", hwnd) || WinGetTitle("ahk_id " hwnd) = ""
                return false
            exStyle := WinGetExStyle("ahk_id " hwnd)
            if (exStyle & 0x80) && !(exStyle & 0x40000)                     ; WS_EX_TOOLWINDOW, unless WS_EX_APPWINDOW
                return false
            if DllCall("GetWindow", "Ptr", hwnd, "UInt", 4, "Ptr") && !(exStyle & 0x40000)   ; GW_OWNER: dialogs etc.
                return false
            if WindowProvider.IsCloaked(hwnd)
                return false
            if (WinGetPID("ahk_id " hwnd) = DllCall("GetCurrentProcessId"))  ; ALTRun's own windows
                return false
            return WinGetClass("ahk_id " hwnd) != "Progman"
        }
        return false
    }

    static IsCloaked(hwnd) {
        cloaked := 0
        DllCall("dwmapi\DwmGetWindowAttribute", "Ptr", hwnd, "UInt", 14, "UInt*", &cloaked, "UInt", 4)   ; DWMWA_CLOAKED
        return cloaked != 0
    }

    ; Its title, or its program's name when it has none (a hidden window: HiddenWindows)
    static NameOf(hwnd) => (title := WinGetTitle(hwnd)) != "" ? title : TextTools.Replace(WinGetProcessName(hwnd), "i)\.exe$")

    ; tab: an Explorer tab to show first (a tab closed meanwhile: the window as it is)
    static Activate(hwnd, tab := 0) {
        if (IsObject(entry := HiddenWindows.Find(hwnd)) && DllCall("IsWindow", "Ptr", hwnd))
            return HiddenWindows.Show(entry)
        if !WinExist("ahk_id " hwnd)
            return App.Notify(I18n.T("Win.Gone"))
        if tab {
            if ExplorerTabs.SelectTab(hwnd, tab)
                Logger.Debug("Windows: tab shown (" ExplorerTabs.SelectInfo ")")
            else if !ExplorerTabs.LastErrorExpected
                Logger.Warn("Windows: the Explorer tab wasn't shown: " ExplorerTabs.LastError)
        }
        Win.BringToFront(hwnd)
    }

    ; Keyboard.SwitchToRunning: the window to switch to instead of running item, 0 to run it. Only a program started as it is: a file result
    ; (an application, a file found, a custom command) for an .exe or a shortcut to one, without arguments (with them it is asked to do
    ; something, such as open a file) and without its own OnRun. Its frontmost window on the taskbar (List, z-order). A program running
    ; as administrator isn't found while ALTRun isn't (its path can't be read): it starts again, as before. One hidden with ALTRun is
    ; shown when the program has no other. fresh: list the windows again
    ; (Enter: one closed in the last second isn't switched to)
    static ProgramWindow(item, fresh := false) {
        if (!AppSettings.Keyboard["SwitchToRunning"] || !IsObject(item) || item.Kind != "file" || IsObject(item.OnRun) || item.WindowArgs
            || Trim(item.Arguments) != "" || (exe := WindowProvider.ProgramPath(item.Arg)) = "")
            return 0
        if fresh
            WindowProvider._listTime := 0
        for window in WindowProvider.List()
            if (window.Path = exe)                                          ; = ignores case, as Windows does for paths
                return window.Hwnd
        return 0
    }

    ; The full path of the .exe a target starts as it is, "" otherwise: a path (A_ and %variables%, ".." resolved), a name found on PATH
    ; or under App Paths ("chrome"), or a shortcut (.lnk) to an .exe without arguments (read once). Not "*RunAs " targets (as administrator:
    ; another program's window couldn't be told apart), Store apps (shell:AppsFolder\...), scripts or documents
    static ProgramPath(target) {
        static links := Map()
        raw := Path.Resolve(Trim(target, '" `t'), true)
        if (raw != "" && !InStr(raw, "\") && !InStr(raw, "*"))           ; not found on PATH: registered under App Paths?
            raw := Path.AppPath(raw)
        if TextTools.Match(raw, "i)^(?:[a-z]:\\|\\\\)")
            raw := Path.Full(raw)
        if TextTools.Match(raw, "i)\.lnk$") {
            if !links.Has(raw) {
                linkTarget := "", linkArgs := ""
                try FileGetShortcut(raw, &linkTarget, , &linkArgs)
                catch                                                       ; broken: both are left unassigned
                    linkTarget := "", linkArgs := ""
                links[raw] := (Trim(linkArgs) = "" && linkTarget != "") ? Path.Full(Path.ExpandEnv(linkTarget)) : ""
            }
            raw := links[raw]
        }
        return TextTools.Match(raw, "i)^(?:[a-z]:\\|\\\\)[^*?<>|]*\.exe$") ? raw : ""
    }

    static Close(hwnd) {
        if IsObject(entry := HiddenWindows.Find(hwnd))                      ; shown first: its program may ask about unsaved changes
            HiddenWindows.Show(entry)
        if WinExist("ahk_id " hwnd)
            WinClose("ahk_id " hwnd)
        WindowProvider._listTime := 0
    }
}
