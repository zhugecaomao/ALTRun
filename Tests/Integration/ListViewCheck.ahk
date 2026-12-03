;===============================================================================
; ListViewCheck.ahk - reading and selecting rows of another program's list view, on a real Windows desktop (AutoHotkey v2)
;-------------------------------------------------------------------------------
; "Search Current Folder" with the focus in a standard list (ListSearch) reads the list through memory in the list's process
; (Lib\ListViews.ahk). The unit tests use a list of their own process; this one starts a list in another process, once with the
; 32-bit and once with the 64-bit AutoHotkey (the LVITEM layouts differ), and checks:
;   - the row count, the columns, the text of rows (Chinese too), how long 3000 rows x 3 columns take
;   - selecting a row: it alone is selected and focused, and scrolled into view
;   - a list view in a window that is gone: an error, no hang
; Prints PASS / FAIL / INFO lines; the exit code is the number of failures. Run: AutoHotkey64.exe Tests\Integration\ListViewCheck.ahk
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#Include %A_ScriptDir%\..\..\Lib\ListViews.ahk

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
    out("Windows " A_OSVersion ", this AutoHotkey " (A_PtrSize * 8) "-bit")
    helper := A_Temp "\ALTRunListViewHelper.ahk"
    try FileDelete(helper)
    FileAppend("
    (
    #Requires AutoHotkey v2.0
    #SingleInstance Off
    #NoTrayIcon
    g := Gui(, "ListViewCheck " A_PtrSize * 8)
    lv := g.AddListView("w500 r10", ["Name", "Value", "Note"])
    Loop 3000
        lv.Add(, "Item " A_Index, "Value " A_Index, Mod(A_Index, 100) = 0 ? "环境变量 " A_Index : "")
    lv.Modify(1, , "第一行", "中文", "")
    g.Show()
    SetTimer(() => ExitApp(), -120000)                                      ; never left behind
    )", helper, "UTF-8")
    SplitPath(A_AhkPath, , &ahkDir)
    for bits in [32, 64] {
        exe := ahkDir "\AutoHotkey" bits ".exe"
        if !FileExist(exe) {
            check(bits "-bit: AutoHotkey" bits ".exe is there", false, exe)
            continue
        }
        Run('"' exe '" "' helper '"', , , &pid)
        if !WinWait("ListViewCheck " bits " ahk_pid " pid, , 15) {
            check(bits "-bit: the list window opened", false)
            continue
        }
        window := WinExist("ListViewCheck " bits " ahk_pid " pid)
        list := ControlGetHwnd("SysListView321", "ahk_id " window)
        check(bits "-bit: a list view", ListViews.IsListView(list))
        data := ListViews.Read(list)
        check(bits "-bit: read without error", data.Error = "", data.Error)
        check(bits "-bit: rows and columns", data.Total = 3000 && data.Rows.Length = 3000 && data.Columns = 3, data.Total " / " data.Rows.Length " / " data.Columns)
        if (data.Rows.Length = 3000) {
            check(bits "-bit: text", data.Rows[1][1] "|" data.Rows[1][2] "|" data.Rows[2][1] "|" data.Rows[2][2] = "第一行|中文|Item 2|Value 2"
                , data.Rows[1][1] "|" data.Rows[1][2] "|" data.Rows[2][1] "|" data.Rows[2][2])
            check(bits "-bit: last row, third column", data.Rows[3000][1] "|" data.Rows[3000][3] = "Item 3000|环境变量 3000", data.Rows[3000][1] "|" data.Rows[3000][3])
        }
        out("INFO " bits "-bit: 3000 rows x 3 columns read in " data.Ms " ms")
        check(bits "-bit: row text", ListViews.RowText(list, 1500, 2) = "Value 1500", ListViews.RowText(list, 1500, 2))
        selected := ListViews.Select(list, 1500)
        focused := ListViews._Send(list, 0x100C, -1, 0x1)                  ; LVM_GETNEXTITEM, LVNI_FOCUSED
        count := ListViews._Send(list, 0x1032, 0, 0)                        ; LVM_GETSELECTEDCOUNT
        check(bits "-bit: select row 1500", selected && focused = 1499 && count = 1, "selected " selected ", focused " focused ", count " count)
        visible := ListViews._Send(list, 0x1027, 0, 0)                      ; LVM_GETTOPINDEX
        check(bits "-bit: scrolled to it", visible <= 1499 && visible > 1400, "top row " visible)
        ListViews.Select(list, 3)
        check(bits "-bit: select another, alone", ListViews._Send(list, 0x1032, 0, 0) = 1 && ListViews._Send(list, 0x100C, -1, 0x2) = 2)
        check(bits "-bit: selection mark", ListViews._Send(list, 0x1042, 0, 0) = 2, ListViews._Send(list, 0x1042, 0, 0))   ; LVM_GETSELECTIONMARK
        ProcessClose(pid), ProcessWaitClose(pid, 5)
        gone := ListViews.Read(list)
        check(bits "-bit: closed: an error, no hang", gone.Error != "" && !gone.Rows.Length, gone.Error)
    }
    try FileDelete(helper)
    ExitApp(failures)
}
