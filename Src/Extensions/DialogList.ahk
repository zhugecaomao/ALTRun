;===============================================================================
; DialogList.ahk - selects a file in the list of an Open dialog (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A file chosen in the dialog panel: the dialog goes to its folder with its name in the file name box (FileDialogs.PickFile), and the
; file is selected in the list, scrolled into view. The list has no messages for that (DirectUIHWND), only UI Automation. Its first use in
; a process can hold it for seconds (Windows starts a service for it; 1 ~ 7 s seen on Windows CI, no time limit helps), so ALTRun starts itself
; once more for it, which does only that and ends:
;   ALTRun.exe -SelectInDialog <dialog> <path>
;
; With a row selected, the dialog's OK takes the row, not the text in the box, and goes into the folder when the row is one. So a wrong row
; must never be selected; when in doubt none is, and the name in the box works as before:
;   - the box must still have the file's name (typing or another choice meanwhile: nothing is selected)
;   - the row must be the only one with the file's name as Windows shows it. The folder is read as well: with file name extensions hidden,
;     "Report" can be Report.docx, Report.pdf or a folder. Then the row's type has to match too, where the view has it (Details, Tiles)
;===============================================================================

class DialogList {
    static Arg   := "-SelectInDialog"
    static Title := "ALTRun Select in Dialog"                               ; of its main window, so it isn't taken for "an ALTRun already running"
    static Script := A_ScriptFullPath                                       ; replaced in the tests
    static TimeoutMs := 10000                                               ; it is ended then
    static ListWaitMs := 2000                                               ; for the row: the list may still be loading
    static _child := "", LastResult := ""

    ;---------------------------------------------------------------------------
    ; ALTRun's side
    ;---------------------------------------------------------------------------
    static Select(filePath, dialog) {
        DialogList.Stop(), DialogList.LastResult := ""
        DialogList._child := ChildProcess.Start(DialogList.LineFor(filePath, dialog), (result) => DialogList._Done(result), {TimeoutMs: DialogList.TimeoutMs, MaxStdout: 4096})
    }

    static LineFor(filePath, dialog) {
        return (A_IsCompiled ? "" : '"' A_AhkPath '" /ErrorStdOut ') '"' DialogList.Script '" ' DialogList.Arg " " dialog " " Win.QuoteArg(filePath)
    }

    ; Another folder or file was chosen
    static Stop() {
        if IsObject(DialogList._child)
            ChildProcess.Kill(DialogList._child)
        DialogList._child := ""
    }

    static _Done(result) {
        DialogList._child := ""
        text := (result.Error != "") ? "not started: " result.Error : result.TimedOut ? "timed out" : Trim(result.Stdout " " result.Stderr, " `r`n")
        DialogList.LastResult := (text != "") ? text : "exit code " result.ExitCode
        if Logger.Enabled
            Logger.Debug("QuickSwitch: file in the dialog's list: " DialogList.LastResult " (" result.Ms " ms)")
    }

    ;---------------------------------------------------------------------------
    ; The started process
    ;---------------------------------------------------------------------------
    static Run(args) {
        A_IconHidden := true
        Logger.Enabled := false                                             ; ALTRun writes the log; the result goes to it as output
        DllCall("SetWindowTextW", "Ptr", A_ScriptHwnd, "Str", DialogList.Title)
        try text := DialogList._SelectNow(args.Length >= 3 && IsInteger(args[2]) ? Integer(args[2]) : 0, args.Length >= 3 ? args[3] : "")
        catch as e
            text := "not selected: " e.Message " (" e.What ", line " e.Line ")"
        try FileAppend(text "`n", "*", "UTF-8-RAW")
        ExitApp(0)
    }

    static _SelectNow(dialog, filePath) {
        SplitPath(filePath, &name, &dir)
        if !(name != "" && dir != "" && FileDialogs.IsOpenDialog(dialog))
            return "not selected: not an Open dialog"
        SetWinDelay(-1), SetControlDelay(-1)
        hasName := () => (now := FileDialogs._Text(box)) = name || now = filePath   ; (the path in Documents and the like)
        started := A_TickCount, box := ControlGetHwnd("Edit1", "ahk_id " dialog)
        shown := DialogList.FileInfo(filePath), like := DialogList.LikeIt(filePath, shown)
        if (like.Types > 1)
            return "not selected: " like.Types " files with this name and type"
        ui := DialogList._Automation(), row := ""
        while !IsObject(row) {
            if !hasName()
                return "not selected: the file name box has changed"
            searched := A_TickCount
            if (list := DialogList._ListOf(ui, dialog)) {
                rows := DialogList._RowsNamed(list, shown.Name)
                if rows.Length {
                    matching := []
                    for each in rows
                        if (like.Names = 1 && rows.Length = 1 || DialogList._TypeOf(ui, each) = shown.Type)
                            matching.Push(each)
                    if (matching.Length != 1)
                        return "not selected: " rows.Length " rows with this name, " matching.Length " of this type"
                    row := {Item: matching[1]}
                    continue
                }
            }
            took := A_TickCount - searched
            if (A_TickCount - started > DialogList.ListWaitMs || took > 500)   ; (each search holds the dialog: not again and again in a huge folder)
                return "not selected: no row with this name"
            Sleep(Max(150, took * 2))
        }
        DialogList._Realize(row.Item)
        if !(choose := DialogList._Pattern(row.Item, 10010, "{A8EFA66A-0FDA-421A-9194-38021F3578EA}"))   ; SelectionItem
            return "not selected: the row can't be selected"
        if !(hasName() && FileDialogs.Shows(dialog, RTrim(dir, "\")))
            return "not selected: the dialog has changed"
        ComCall(3, choose)                                                  ; Select
        try {
            if (view := DialogList._Pattern(row.Item, 10017, "{B488300F-D015-4F19-9C29-BB595E3645EF}"))   ; ScrollItem
                ComCall(3, view)
        }
        Sleep(100)
        now := FileDialogs._Text(box)
        if (now = "") {                                                     ; the dialog doesn't take it as a file: as before
            ComCall(5, choose), Sleep(50)                                   ; RemoveFromSelection
            FileDialogs._SetText(box, filePath)
            return "not selected: the dialog didn't take the row"
        }
        ComCall(6, choose, "Int*", &selected := 0)                          ; CurrentIsSelected
        return selected ? "selected in " (A_TickCount - started) " ms" : "not selected: the row didn't stay selected"
    }

    ; Its name and type as the list shows them (without the extension when Windows hides those)
    static FileInfo(path) {
        info := Buffer(A_PtrSize + 8 + 520 + 160, 0)                        ; SHFILEINFOW
        if !DllCall("shell32\SHGetFileInfoW", "Str", path, "UInt", 0, "Ptr", info, "UInt", info.Size, "UInt", 0x600, "Ptr")   ; SHGFI_DISPLAYNAME | SHGFI_TYPENAME
            throw OSError(2, , path)
        return {Name: StrGet(info.Ptr + A_PtrSize + 8, 260, "UTF-16"), Type: StrGet(info.Ptr + A_PtrSize + 528, 80, "UTF-16")}
    }

    ; How many files and folders in its folder, itself included, show the same name, and how many of them the same type
    static LikeIt(path, shown) {
        names := types := 0
        SplitPath(path, , &dir)
        Loop Files RTrim(dir, "\") "\" shown.Name "*", "FD" {
            each := DialogList.FileInfo(A_LoopFileFullPath)
            if (each.Name = shown.Name)
                names++, types += (each.Type = shown.Type)
        }
        return {Names: names, Types: types}
    }

    ;---------------------------------------------------------------------------
    ; UI Automation (raw COM pointers; not released: the process ends)
    ;---------------------------------------------------------------------------
    static _Automation() {
        ui := ComObject("{E22AD333-B25F-460C-83D0-0581107395C9}", "{34723AFF-0C9D-49D0-9896-7AB52DF8CD8A}")   ; CUIAutomation8, IUIAutomation2
        ComCall(59, ui, "Int", 0)                                           ; AutoSetFocus off: the caret stays in the file name box
        ComCall(63, ui, "UInt", 3000)                                       ; TransactionTimeout
        return ui
    }

    static _ListOf(ui, dialog) {
        view := 0
        try view := DllCall("FindWindowExW", "Ptr", ControlGetHwnd("SHELLDLL_DefView1", "ahk_id " dialog), "Ptr", 0, "Str", "DirectUIHWND", "Ptr", 0, "Ptr")
        if !view
            return 0
        ComCall(6, ui, "Ptr", view, "Ptr*", &root := 0)                     ; ElementFromHandle
        condition := list := 0
        DialogList._Call(23, ui, ["Int", 30003], 3, 50008, ["Ptr*", &condition])   ; CreatePropertyCondition: ControlType = List
        ComCall(5, root, "Int", 7, "Ptr", condition, "Ptr*", &list)         ; FindFirst, TreeScope_Subtree
        return list
    }

    ; The rows with this name, also those not scrolled into view yet (ItemContainer; walking through the list only finds the visible ones)
    static _RowsNamed(list, name) {
        if !(container := DialogList._Pattern(list, 10019, "{C690FDB2-27A8-423C-812D-429773C9084E}"))
            throw Error("the list can't be searched")
        rows := [], after := 0, text := DllCall("oleaut32\SysAllocString", "Str", name, "Ptr")
        Loop 20 {
            found := 0
            DialogList._Call(3, container, ["Ptr", after, "Int", 30005], 8, text, ["Ptr*", &found])   ; FindItemByProperty, Name
            if !found
                break
            rows.Push(after := found)
        }
        DllCall("oleaut32\SysFreeString", "Ptr", text)
        return rows
    }

    ; What the row's Type column / line says, "" when the view shows none
    static _TypeOf(ui, row) {
        DialogList._Realize(row)
        ComCall(21, ui, "Ptr*", &all := 0), ComCall(6, row, "Int", 4, "Ptr", all, "Ptr*", &parts := 0), ComCall(3, parts, "Int*", &count := 0)   ; its descendants
        Loop count {
            ComCall(4, parts, "Int", A_Index - 1, "Ptr*", &part := 0)
            if (DialogList._Property(part, 30011) = "System.ItemTypeText")  ; AutomationId
                return DialogList._Property(part, 30045)                    ; Value
        }
        return ""
    }

    static _Property(element, id) {
        value := Buffer(24, 0)
        ComCall(10, element, "Int", id, "Ptr", value)
        return (NumGet(value, 0, "UShort") = 8 && (text := NumGet(value, 8, "Ptr"))) ? StrGet(text, "UTF-16") : ""
    }

    static _Realize(row) {                                                  ; a row out of view has only its name until then
        if (virtual := DialogList._Pattern(row, 10020, "{6BA3D7A6-04CF-4F11-8793-A8D1CDE9969F}"))
            ComCall(3, virtual)
    }

    static _Pattern(element, id, interface) {
        pattern := 0
        try ComCall(14, element, "Int", id, "Ptr", ExplorerTabs._Guid(interface), "Ptr*", &pattern)
        return pattern
    }

    ; A method that takes a VARIANT by value: its address in 64-bit programs, its 16 bytes in 32-bit ones
    static _Call(index, object, before, type, value, after) {
        variant := Buffer(24, 0)
        NumPut("UShort", type, variant), NumPut("Int64", value, variant, 8)
        middle := (A_PtrSize = 8) ? ["Ptr", variant] : ["Int64", NumGet(variant, 0, "Int64"), "Int64", NumGet(variant, 8, "Int64")]
        parameters := before.Clone(), parameters.Push(middle*), parameters.Push(after*)
        ComCall(index, object, parameters*)
    }
}
