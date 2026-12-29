;===============================================================================
; ExplorerTabsCheck.ahk - opening folders in a new tab of File Explorer on a real Windows desktop (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Run by .github/workflows/explorer-tabs.yml (windows-latest: Windows Server 2025, whose Explorer has tabs):
;   - with no Explorer window open, ExplorerTabs.Open returns false (ALTRun opens a new window instead)
;   - with one open, a plain folder, one with spaces / # / % and a Chinese one each open in a new tab of it, with the file selected,
;     also when the window isn't in front
;   - Ctrl still held from Ctrl+Enter (Reveal) when it starts: it waits for the key, so the tab still goes to the folder and
;     no other window opens (with Ctrl down, Explorer took the navigation for Ctrl+click and the tab stayed empty)
;   - two Opens at once (the second interrupting the first while it waits for its tab) each get their own tab
;   - a folder that can't be reached returns false and leaves no empty tab behind
;   - a network folder on a server that doesn't answer returns false within about NetworkTimeout (not after the network timeout);
;     a network folder that answers (\\localhost\C$) opens in a new tab
;   - the tab shown (CurrentItem, #521): after each new tab, and after switching tabs with Ctrl+1 / Ctrl+2, it is the tab whose
;     folder the window's title shows, also with the window behind another one (the first item of the window is the first tab)
;   - WindowTabs lists every tab with its name and folder; SelectTab ("w", Enter on a tab) shows a tab with the window behind another,
;     minimized and in front, the first of 20 tabs, and one of two tabs with the same title (by its place)
;   - ShowOpen (Enter on a folder that is open already): its tab is shown, with the window behind another and minimized, no tab or window is
;     added and the tab left keeps its folder; a file is selected in it with Ctrl still held; the frontmost of two windows; a short path
;     (PROGRA~1) is the same folder; a search in the folder isn't the folder; one that isn't open returns false
;   - ShowIn ("Search Current Folder", Enter on a result): the tab shown goes to a file's folder and selects it, no new tab; a file
;     in the folder already shown is only selected; a folder: the tab goes there; a window that is gone returns false
; Prints PASS / FAIL lines; the exit code is the number of failures. On a system without Explorer tabs it prints SKIP and exits 0
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#Warn All, StdOut
#Include %A_ScriptDir%\..\..\Lib\ExplorerTabs.ahk

OnError(PrintError)
Main()

; an error is printed as a FAIL line and ends the check, instead of a dialog that keeps it waiting until the time limit
PrintError(err, *) {
    FileAppend("FAIL exception: " err.Message " (" err.What ", line " err.Line ")`n", "*", "UTF-8")
    ExitApp(99)
}

Main() {
    failures := 0
    out(text) => FileAppend(text "`n", "*", "UTF-8")
    check(name, ok, detail := "") {
        out((ok ? "PASS " : "FAIL ") name (detail != "" ? " (" detail ")" : ""))
        failures += ok ? 0 : 1
    }
    out("Windows " A_OSVersion)
    if !ExplorerTabs.Supported() {
        out("SKIP: no Explorer tabs on this Windows")
        ExitApp(0)
    }
    root := "C:\ExplorerTabsCheck"
    try DirDelete(root, true)
    folders := [root "\Plain", root "\A b #1 100% x", root "\中文 文件夹"                    ; two of each kind: more tries of the selection
             , root "\Plain 2", root "\A b #2 100% y", root "\中文 文件夹 二"]
    for folder in folders {
        DirCreate(folder)
        FileAppend("x", folder "\note.txt", "UTF-8")
    }
    for hwnd in WinGetList("ahk_class CabinetWClass")
        try WinClose("ahk_id " hwnd)
    Sleep(500)

    check("no window: not opened", !ExplorerTabs.Open(folders[1]), ExplorerTabs.LastError)

    Run('explorer.exe "' root '"')                                         ; the window starts at the root: each folder below is only in its new tab
    hwnd := WinWait("ahk_class CabinetWClass", , 15)
    check("explorer window", hwnd != 0)
    if !hwnd
        ExitApp(failures)
    ready() => ExplorerTabs.AllAnswer(ExplorerTabs.OpenAnswerMs) && ExplorerTabs.SameFolder(ShownPath(hwnd), root)
    started := A_TickCount                                                 ; on a slow runner it takes a while to answer: everything after it failed (12-29)
    while !(answers := ready()) && A_TickCount - started < 30000
        Sleep(100)
    check("explorer window answers, at its folder", answers, (A_TickCount - started) " ms")
    Sleep(1500)
    front := Gui("+AlwaysOnTop", "ExplorerTabsCheck front")                ; Explorer isn't the window in front
    front.Show("w300 h80")
    Sleep(300)

    for folder in folders {
        before := ExplorerTabs._Tabs(hwnd).Length
        front.Show()
        t0 := A_TickCount
        opened := ExplorerTabs.Open(folder, "note.txt")
        check("opened " folder, opened, (A_TickCount - t0) " ms " ExplorerTabs.LastError)
        check("one more tab " folder, ExplorerTabs._Tabs(hwnd).Length = before + 1, ExplorerTabs._Tabs(hwnd).Length " tabs")
        check("in that window " folder, HasTab(hwnd, folder))
        check("file selected " folder, Selected(hwnd, folder) = "note.txt", Selected(hwnd, folder) "; " ExplorerTabs.SelectInfo)
        front.Show()                                                       ; the tab shown doesn't depend on the window being in front
        Sleep(200)
        check("shown tab " folder, ExplorerTabs.SameFolder(ShownPath(hwnd), folder) && TitleShows(hwnd, folder)
            , "current item '" ShownPath(hwnd) "', title '" WinGetTitle("ahk_id " hwnd) "', " ViewInfo(hwnd))
    }

    ; The tab shown after switching tabs by hand: Ctrl+2 shows the second tab (the first folder above), Ctrl+1 the first (root)
    for each in [{Keys: "^2", Folder: folders[1]}, {Keys: "^1", Folder: root}, {Keys: "^4", Folder: folders[3]}] {
        WinActivate("ahk_id " hwnd)
        WinWaitActive("ahk_id " hwnd, , 3)
        Sleep(300)
        Send(each.Keys)
        deadline := A_TickCount + 3000
        while (!TitleShows(hwnd, each.Folder) && A_TickCount < deadline)
            Sleep(50)
        Sleep(300)
        name := "switched with " each.Keys ": "
        check(name "the title shows " each.Folder, TitleShows(hwnd, each.Folder), "title '" WinGetTitle("ahk_id " hwnd) "'")
        front.Show()
        Sleep(200)
        check(name "shown tab", ExplorerTabs.SameFolder(ShownPath(hwnd), each.Folder)
            , "current item '" ShownPath(hwnd) "', title '" WinGetTitle("ahk_id " hwnd) "', " ViewInfo(hwnd))
        out("INFO " name ViewInfo(hwnd))
    }

    ; Two at once (two folder hotkeys pressed quickly): a timer starts the second Open while the first waits for its tab, so
    ; the second interrupts the first. Each folder must end up in its own new tab with its file selected, no tab left empty
    for delay in [10, 30, 50, 80, 150] {
        pairDelay := delay                                                 ; a for-loop variable has no value in OpenSecond
        pairA := root "\Pair " delay " A", pairB := root "\Pair " delay " B"
        for folder in [pairA, pairB]
            DirCreate(folder), FileAppend("x", folder "\note.txt", "UTF-8")
        before := ExplorerTabs._Tabs(hwnd).Length
        front.Show()
        second := ""
        SetTimer(OpenSecond, -delay)
        out("INFO two at once (" delay " ms): first starts")
        first := ExplorerTabs.Open(pairA, "note.txt")
        out("INFO two at once (" delay " ms): first done")
        firstError := ExplorerTabs.LastError
        deadline := A_TickCount + 15000
        while (second = "" && A_TickCount < deadline)
            Sleep(100)
        name := "two at once (" delay " ms): "
        check(name "first opened", first, firstError)
        check(name "second opened", second != "" && second.Opened, second = "" ? "didn't finish" : second.Error)
        check(name "two more tabs", ExplorerTabs._Tabs(hwnd).Length = before + 2, ExplorerTabs._Tabs(hwnd).Length " tabs, " before " before")
        for folder in [pairA, pairB] {
            check(name "in that window " folder, HasTab(hwnd, folder), TabPaths(hwnd))
            check(name "file selected " folder, Selected(hwnd, folder) = "note.txt", Selected(hwnd, folder))
        }
    }
    OpenSecond() {
        out("INFO two at once (" pairDelay " ms): the second starts with " (ExplorerTabs._Tabs(hwnd).Length - before) " new tab(s) there")
        opened := ExplorerTabs.Open(pairB, "note.txt")
        second := {Opened: opened, Error: ExplorerTabs.LastError}
        out("INFO two at once (" pairDelay " ms): second done")
    }

    ctrlFolder := root "\Ctrl held"                                        ; Reveal with Ctrl+Enter, Ctrl let go 0.7 s later
    DirCreate(ctrlFolder), FileAppend("x", ctrlFolder "\note.txt", "UTF-8")
    before := ExplorerTabs._Tabs(hwnd).Length
    windows := WinGetList("ahk_class CabinetWClass").Length
    front.Show()
    Send("{Ctrl down}")
    SetTimer(() => Send("{Ctrl up}"), -700)
    try opened := ExplorerTabs.Open(ctrlFolder, "note.txt")
    finally {
        Sleep(800)
        if GetKeyState("Ctrl")
            Send("{Ctrl up}")
    }
    check("Ctrl held: opened", opened, ExplorerTabs.LastError)
    check("Ctrl held: one more tab", ExplorerTabs._Tabs(hwnd).Length = before + 1, ExplorerTabs._Tabs(hwnd).Length " tabs, " before " before")
    check("Ctrl held: in that window", HasTab(hwnd, ctrlFolder))
    check("Ctrl held: file selected", Selected(hwnd, ctrlFolder) = "note.txt", Selected(hwnd, ctrlFolder))
    check("Ctrl held: no other window", WinGetList("ahk_class CabinetWClass").Length = windows, WinGetList("ahk_class CabinetWClass").Length " windows")
    for other in WinGetList("ahk_class CabinetWClass")                     ; a window Explorer opened for the folder instead
        if (other != hwnd)
            try WinClose("ahk_id " other)

    before := ExplorerTabs._Tabs(hwnd).Length
    check("unreachable folder: not opened", !ExplorerTabs.Open(root "\Missing\Nowhere"), ExplorerTabs.LastError)
    check("unreachable folder: a normal case (not logged as Explorer failing)", ExplorerTabs.LastErrorExpected = true, ExplorerTabs.LastError)
    Sleep(500)
    check("unreachable folder: no empty tab left", ExplorerTabs._Tabs(hwnd).Length = before, ExplorerTabs._Tabs(hwnd).Length " tabs, " before " before")

    ; A network folder on a server that doesn't answer (192.0.2.x is reserved for documentation, nothing answers there): Open gives
    ; up after NetworkTimeout instead of waiting for the network (21 s), and ALTRun opens a new window. One that answers gets a tab
    offline := "\\192.0.2.1\share\folder"
    before := ExplorerTabs._Tabs(hwnd).Length
    t0 := A_TickCount
    opened := ExplorerTabs.Open(offline)
    elapsed := A_TickCount - t0
    check("offline network folder: not opened", !opened, ExplorerTabs.LastError)
    check("offline network folder: no long wait", elapsed < ExplorerTabs.NetworkTimeout + 1500, elapsed " ms")
    check("offline network folder: a normal case", ExplorerTabs.LastErrorExpected = true, ExplorerTabs.LastError)
    check("offline network folder: no empty tab", ExplorerTabs._Tabs(hwnd).Length = before, ExplorerTabs._Tabs(hwnd).Length " tabs, " before " before")
    shared := "\\localhost\C$\ExplorerTabsCheck\Plain"
    before := ExplorerTabs._Tabs(hwnd).Length
    front.Show()
    t0 := A_TickCount
    opened := ExplorerTabs.Open(shared, "note.txt")
    check("network folder: opened", opened, (A_TickCount - t0) " ms " ExplorerTabs.LastError)
    check("network folder: one more tab", ExplorerTabs._Tabs(hwnd).Length = before + 1, ExplorerTabs._Tabs(hwnd).Length " tabs, " before " before")
    check("network folder: in that window", HasTab(hwnd, shared), TabPaths(hwnd))
    check("network folder: file selected", Selected(hwnd, shared) = "note.txt", Selected(hwnd, shared))

    ; ShowIn: the result of "Search Current Folder" shown in the window it started from, in the tab shown
    showRoot := root "\Show In", showDeep := showRoot "\Deep 1 #"
    DirCreate(showDeep)
    FileAppend("x", showDeep "\found.txt"), FileAppend("x", showDeep "\other.txt")
    before := ExplorerTabs._Tabs(hwnd).Length
    front.Show()
    t0 := A_TickCount
    shown := ExplorerTabs.ShowIn(hwnd, showDeep, "found.txt")
    check("show in: done", shown, (A_TickCount - t0) " ms " ExplorerTabs.LastError)
    check("show in: no new tab", ExplorerTabs._Tabs(hwnd).Length = before, ExplorerTabs._Tabs(hwnd).Length " tabs, " before " before")
    check("show in: the tab shown is there", ExplorerTabs.SameFolder(ShownPath(hwnd), showDeep), "'" ShownPath(hwnd) "', " ViewInfo(hwnd))
    check("show in: file selected", Selected(hwnd, showDeep) = "found.txt", Selected(hwnd, showDeep) "; " ExplorerTabs.SelectInfo)
    check("show in: window in front", WinActive("ahk_id " hwnd) != 0)
    shown := ExplorerTabs.ShowIn(hwnd, showDeep, "other.txt")
    check("show in, same folder: other file selected", shown && Selected(hwnd, showDeep) = "other.txt", Selected(hwnd, showDeep) "; " ExplorerTabs.SelectInfo)
    shown := ExplorerTabs.ShowIn(hwnd, showRoot)
    check("show in, a folder: the tab goes there", shown && ExplorerTabs.SameFolder(ShownPath(hwnd), showRoot), "'" ShownPath(hwnd) "' " ExplorerTabs.LastError)
    check("show in: still no new tab", ExplorerTabs._Tabs(hwnd).Length = before, ExplorerTabs._Tabs(hwnd).Length " tabs, " before " before")
    check("show in, no such window: false", !ExplorerTabs.ShowIn(front.Hwnd, showDeep, "found.txt") && ExplorerTabs.LastErrorExpected, ExplorerTabs.LastError)

    ; SelectTab ("w", Enter on an Explorer tab): UI Automation selects the tab's item on the tab bar, with the window behind another,
    ; minimized and in front, also the first tab with 20 open; two tabs with the same title are told apart by their place
    dupA := root "\Dup A\Same", dupB := root "\Dup B\Same"
    for folder in [dupA, dupB]
        DirCreate(folder)
    ExplorerTabs.Open(dupA), ExplorerTabs.Open(dupB)
    t0 := A_TickCount
    all := ExplorerTabs.WindowTabs()
    listed := all.Has(hwnd) ? all[hwnd] : []
    out("INFO WindowTabs: " listed.Length " tabs of " all.Count " window(s) in " (A_TickCount - t0) " ms")
    check("window tabs: every tab", listed.Length = ExplorerTabs._Tabs(hwnd).Length && listed.Length > 10, listed.Length " listed, " ExplorerTabs._Tabs(hwnd).Length " tabs")
    place := (folder) => ListedAt(listed, folder)
    check("window tabs: name and path", place(dupB) && listed[place(dupB)].Name = "Same" && listed[place(dupB)].Tab = ExplorerTabs.CurrentTab(hwnd)
        , place(dupB) ? listed[place(dupB)].Name " " listed[place(dupB)].Path : TabPaths(hwnd))
    for each in [{Name: "behind", Folder: folders[2]}, {Name: "minimized", Folder: folders[5]}, {Name: "in front", Folder: folders[3]}
            , {Name: "the first tab", Folder: root}, {Name: "same title, by place", Folder: dupA}, {Name: "same title, the other", Folder: dupB}] {
        if !(at := place(each.Folder)) {
            check("select tab, " each.Name ": listed", false, TabPaths(hwnd))
            continue
        }
        tab := listed[at].Tab
        if (each.Name = "minimized") {
            WinMinimize("ahk_id " hwnd)
            Sleep(500)
        } else if (each.Name = "in front") {
            WinActivate("ahk_id " hwnd)
            WinWaitActive("ahk_id " hwnd, , 3)
        } else {
            front.Show()
            Sleep(200)
        }
        t0 := A_TickCount
        done := ExplorerTabs.SelectTab(hwnd, tab)
        elapsed := A_TickCount - t0
        Sleep(200)
        check("select tab, " each.Name, done && ExplorerTabs.CurrentTab(hwnd) = tab && ExplorerTabs.SameFolder(ShownPath(hwnd), each.Folder)
            , elapsed " ms, " ExplorerTabs.SelectInfo " " ExplorerTabs.LastError "; shown '" ShownPath(hwnd) "'")
        out("INFO select tab, " each.Name ": " elapsed " ms, " ExplorerTabs.SelectInfo)
    }
    check("select tab, already shown: true", ExplorerTabs.SelectTab(hwnd, ExplorerTabs.CurrentTab(hwnd)), ExplorerTabs.LastError)
    check("select tab, closed: false, expected", !ExplorerTabs.SelectTab(hwnd, 0x7FFF0001) && ExplorerTabs.LastErrorExpected, ExplorerTabs.LastError)

    ; ShowOpen: a folder open already is shown where it is, and the tab that was in use keeps its folder (it is never sent elsewhere)
    used := folders[1], wanted := folders[4]
    windows := WinGetList("ahk_class CabinetWClass").Length, before := ExplorerTabs._Tabs(hwnd).Length
    for each in ["in front", "behind", "minimized"] {
        name := "show open, " each ": "
        ExplorerTabs.SelectTab(hwnd, listed[place(used)].Tab)
        WinActivate("ahk_id " hwnd), WinWaitActive("ahk_id " hwnd, , 3)
        usedTab := ExplorerTabs.CurrentTab(hwnd)
        if (each = "behind")
            front.Show(), Sleep(200)
        else if (each = "minimized")
            WinMinimize("ahk_id " hwnd), Sleep(500)
        t0 := A_TickCount
        shown := ExplorerTabs.ShowOpen(wanted)
        elapsed := A_TickCount - t0
        check(name "done", shown, elapsed " ms, " ExplorerTabs.SelectInfo " " ExplorerTabs.LastError)
        check(name "that folder is shown, in front", ExplorerTabs.SameFolder(ShownPath(hwnd), wanted) && WinActive("ahk_id " hwnd), "'" ShownPath(hwnd) "'")
        check(name "the tab in use keeps its folder", usedTab != ExplorerTabs.CurrentTab(hwnd) && ExplorerTabs.SameFolder(ExplorerTabs._Path(hwnd, usedTab), used)
            , "'" ExplorerTabs._Path(hwnd, usedTab) "'")
        check(name "no tab or window more", ExplorerTabs._Tabs(hwnd).Length = before && WinGetList("ahk_class CabinetWClass").Length = windows
            , ExplorerTabs._Tabs(hwnd).Length " tabs, " WinGetList("ahk_class CabinetWClass").Length " windows")
    }
    FileAppend("x", used "\second.txt")
    Send("{Ctrl down}")                                                     ; Reveal is Ctrl+Enter
    try shown := ExplorerTabs.ShowOpen(used, "second.txt")
    finally
        Send("{Ctrl up}")
    check("show open, a file, Ctrl held: selected", shown && Selected(hwnd, used) = "second.txt", Selected(hwnd, used) "; " ExplorerTabs.SelectInfo " " ExplorerTabs.LastError)
    check("show open, not open: false, expected", !ExplorerTabs.ShowOpen(root "\Pair 10 A\none") && ExplorerTabs.LastErrorExpected, ExplorerTabs.LastError)
    check("show open, not open: no tab more", ExplorerTabs._Tabs(hwnd).Length = before, ExplorerTabs._Tabs(hwnd).Length " tabs")

    short := Buffer(1024)
    DllCall("GetShortPathNameW", "Str", ctrlFolder, "Ptr", short, "UInt", 512, "UInt")
    short := StrGet(short, "UTF-16")
    if InStr(short, "~")
        check("find tab, a short path", IsObject(ExplorerTabs.FindTab(short)), short)
    else
        out("INFO find tab, a short path: not checked, this drive has none (" short ")")

    searched := root "\Searched"                                            ; a window of its own shows a search in this folder
    DirCreate(searched), FileAppend("x", searched "\note.txt")
    second := OtherWindow(hwnd, "search-ms:query=note&crumb=location:" StrReplace(StrReplace(searched, ":", "%3A"), "\", "%5C"))
    Sleep(1500)
    item := ExplorerTabs.CurrentItem(second)
    check("find tab, a search in the folder: not the folder", IsObject(item) && !IsObject(ExplorerTabs.FindTab(searched))
        , IsObject(item) ? "'" item.LocationName "' " item.LocationURL : "no search window")
    CloseWindow(second)

    second := OtherWindow(hwnd, used)                                      ; the folder in a second window too: the one in front is used
    deadline := A_TickCount + 5000
    while (second && !ExplorerTabs.SameFolder(ShownPath(second), used) && A_TickCount < deadline)
        Sleep(50)
    for each in [second, hwnd] {
        name := "find tab, two windows, " (each = second ? "the new one" : "the first") " in front"
        WinActivate("ahk_id " each), WinWaitActive("ahk_id " each, , 3)
        found := ExplorerTabs.FindTab(used)
        check(name, second && IsObject(found) && found.Window = each && found.Only = (each = second), IsObject(found) ? "window " found.Window ", only " found.Only : "none")
    }
    CloseWindow(second)

    check("window still open", WinExist("ahk_id " hwnd) != 0)

    front.Destroy()
    try WinClose("ahk_id " hwnd)
    try DirDelete(root, true)
    ExitApp(failures)
}

; explorer.exe target: the window it opens, 0 when none comes
OtherWindow(hwnd, target) {
    Run('explorer.exe "' target '"')
    deadline := A_TickCount + 15000
    while (A_TickCount < deadline) {
        for other in WinGetList("ahk_class CabinetWClass")
            if (other != hwnd)
                return other
        Sleep(50)
    }
    return 0
}

CloseWindow(hwnd) {
    if !hwnd
        return
    try WinClose("ahk_id " hwnd)
    WinWaitClose("ahk_id " hwnd, , 5)
}

HasTab(hwnd, folder) {
    for each in ExplorerTabs._Tabs(hwnd)
        if ExplorerTabs.SameFolder(ExplorerTabs._Path(hwnd, each.Tab), folder)
            return true
    return false
}

; the selected file's name in the tab showing folder (from its path: Name is the display name, without the extension when
; Explorer hides extensions)
Selected(hwnd, folder) {
    for each in ExplorerTabs._Tabs(hwnd) {
        try {
            doc := each.Item.Document
            if !ExplorerTabs.SameFolder(doc.Folder.Self.Path, folder)
                continue
            items := doc.SelectedItems()
            if (items.Count != 1)
                return items.Count " selected"
            SplitPath(items.Item(0).Path, &name)
            return name
        }
    }
    return "no tab"
}

; the folder of the tab shown, by ExplorerTabs.CurrentItem
ShownPath(hwnd) {
    try return ExplorerTabs.CurrentItem(hwnd).Document.Folder.Self.Path
    return ""
}

; the window's title starts with the folder's name: Explorer shows the name of the tab shown ("<name>", "<name> - File Explorer",
; "<name> and 6 more tabs - File Explorer" on Windows Server 2025)
TitleShows(hwnd, folder) {
    SplitPath(RTrim(folder, "\"), &name)
    title := WinGetTitle("ahk_id " hwnd)
    return title = name || InStr(title, name " - ") = 1 || InStr(title, name " and ") = 1
}

; the window's tab views (ShellTabWindowClass): how many, how many visible, whether the frontmost is the visible one, for a failure's detail
ViewInfo(hwnd) {
    views := 0, visible := 0, frontmostVisible := false, view := 0
    while (view := DllCall("FindWindowExW", "Ptr", hwnd, "Ptr", view, "Str", "ShellTabWindowClass", "Ptr", 0, "Ptr")) {
        views += 1
        if DllCall("IsWindowVisible", "Ptr", view)
            visible += 1, frontmostVisible := frontmostVisible || views = 1
    }
    return views " tab views, " visible " visible, frontmost visible " (frontmostVisible ? "yes" : "no") ", " ExplorerTabs._Tabs(hwnd).Length " tabs"
}

; the place of folder's tab in a list of WindowTabs, 0 when it isn't there
ListedAt(listed, folder) {
    for index, each in listed
        if ExplorerTabs.SameFolder(each.Path, folder)
            return index
    return 0
}

; the folders of the window's tabs, for a failure's detail
TabPaths(hwnd) {
    paths := ""
    for each in ExplorerTabs._Tabs(hwnd)
        paths .= (paths = "" ? "" : " | ") ExplorerTabs._Path(hwnd, each.Tab)
    return paths
}
