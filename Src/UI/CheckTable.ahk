;===============================================================================
; CheckTable.ahk - settings that are on or off, as a table with check boxes on a Preferences page (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Column 1: the check box and what it is for; column 2, in gray: a few words about it; the whole description comes up beside the row
; (InfoTip.AddRows). For lists of programs that keep getting longer: more rows scroll, the page stays as it is.
;   table := CheckTable([[path, labelKey], ...], {Headers: [labelKey, labelKey], Rows: 9, Shield: path, Added: {...}})
; labelKey, labelKey ".About" and labelKey ".Desc" are the three texts. Shield: the row that asks for UAC has its shield after the text.
; Added: rows of the user's own below those, one per line of a list of window conditions. {Path: the lines in use, Off: the setting with the
; lines whose check box was cleared, About, Desc: text keys}; see Add, Edited and Buttons
; [lines, labelKey] instead of a path: a row for the usual lines of the list at Added.Path, not a setting of its own. Ticked = its lines are in
; the list. A list edited by hand can have only some of them: ticked, and kept that way (Some) until the check box is clicked
; {Name, About, Desc} instead of a labelKey: a program's name, the same in all languages, and two text keys; Desc gets the name
; Added.Names: the list is one of process names (program.exe), not of window conditions. Tall: as high as Rows rows even with fewer
;===============================================================================

class CheckTable {
    static RowH := 21, Gap := 24                                            ; at 96 DPI; Gap: between the longest text of column 1 and column 2

    __New(settings, options) {
        this.Rows := [], this.Options := options, this._filling := false, this.NameW := 0, left := PrefsForm.LabelX()
        for each in settings {
            texts := IsObject(each[2]) ? each[2] : {Name: I18n.T(each[2]), About: each[2] ".About", Desc: each[2] ".Desc"}
            this.Rows.Push(row := {Name: texts.Name, About: I18n.T(texts.About), Text: I18n.T(texts.Desc, texts.Name), On: 0, Shield: false})
            if (each[1] is Array)
                row.Usual := each[1], row.Some := []
            else
                row.Path := each[1], row.On := PreferencesWindow.GetPath(PreferencesWindow.Working, row.Path) ? 1 : 0, row.Shield := options.HasOwnProp("Shield") && options.Shield = row.Path
        }
        this.Fixed := this.Rows.Length
        this.List := list := PrefsForm.Add("ListView", "x" left " w" (PrefsForm.ContentX + PrefsForm.ContentW - left) " h200 Checked NoSort NoSortHdr -Multi ReadOnly LV0x10000"   ; LVS_EX_DOUBLEBUFFER
            , [I18n.T(options.Headers[1]), I18n.T(options.Headers[2])])
        DllCall("uxtheme\SetWindowTheme", "Ptr", list.Hwnd, "WStr", "Explorer", "Ptr", 0)   ; a light bar on the selected row: the gray text stays readable
        this._images := DllCall("comctl32\ImageList_Create", "Int", 1, "Int", Win.Scale(CheckTable.RowH) - 1, "UInt", 0x20, "Int", 1, "Int", 1, "Ptr")   ; taller rows: as high as the (empty) images
        list.SetImageList(this._images, 1)
        for row in this.Rows
            if row.HasOwnProp("Path")
                PrefsForm.Bind(row.Path, this._ReaderOf(row))
        if options.HasOwnProp("Added") {
            for line in this._Saved(options.Added.Path)
                this._Take(line) || this._Push(line, 1)
            for line in this._Saved(options.Added.Off)
                this._Push(line, 0)
            PrefsForm.Bind(options.Added.Path, () => this.Ticked()), PrefsForm.Bind(options.Added.Off, () => this.Lines(0))
        }
        this._Fill()
        list.OnEvent("ItemCheck", (ctrl, item, *) => this._filling || this._Clicked(item))
        list.OnNotify(-12, (ctrl, lParam) => this._Draw(lParam))            ; NM_CUSTOMDRAW
        InfoTip.AddRows(list, (row) => (row <= this.Rows.Length) ? {Title: this.Rows[row].Name, Text: this.Rows[row].Text} : "", () => this._Words())
        this._Size(), PrefsForm.Below(8, list)
    }

    _ReaderOf(row) => () => (this._Read(), row.On)
    _Read() {                                                               ; the check boxes as they are now
        ticked := Map(), item := 0
        while (item := this.List.GetNext(item, "C"))
            ticked[item] := true
        for index, row in this.Rows
            row.On := ticked.Has(index) ? 1 : 0
    }
    _Clicked(item) {
        if this.Rows[item].HasOwnProp("Usual")
            this.Rows[item].Some := []                                      ; from now on all of its lines or none
        PreferencesWindow.MarkDirty()
    }
    _Words() {                                                              ; for the search in Preferences
        text := ""
        for row in this.Rows
            text .= row.Name " " row.About " " row.Text "`n"
        return text
    }
    _Saved(path) => ((lines := PreferencesWindow.GetPath(PreferencesWindow.Working, path)) is Array) ? lines : []
    _Push(line, on) => this.Rows.Push({Line: line, Name: (name := WindowLists.Name(line)) = "" ? line : name, About: I18n.T(this.Options.Added.About)
        , Text: I18n.T(this.Options.Added.Desc, line), On: on, Shield: false})

    ; A line that belongs to one of the rows for the usual lines: that row is ticked. False: no row has it
    _Take(line) {
        line := Trim(line)
        for row in this.Rows
            if (row.HasOwnProp("Usual") && WindowLists._Has(row.Usual, line)) {
                if !row.On
                    row.On := 1, row.Some := [line]
                else if (row.Some.Length && !WindowLists._Has(row.Some, line))
                    row.Some.Push(line)
                return true
            }
        return false
    }

    ; The list as it is saved: the lines of the rows that are ticked, the user's own last
    Ticked() {
        lines := [], this._Read()
        for row in this.Rows
            if row.On
                lines.Push((row.HasOwnProp("Line") ? [row.Line] : row.HasOwnProp("Usual") ? (row.Some.Length ? row.Some : row.Usual) : [])*)
        return lines
    }

    ; The name of the row whose usual lines are for that window (WindowPicker.Info), "" = none
    Covers(info) {
        for row in this.Rows
            if row.HasOwnProp("Usual")
                for line in row.Usual
                    if (this._OfNames() ? line = info.Exe : QuickSwitch._Matches(line, info.Hwnd))
                        return row.Name
        return ""
    }

    _OfNames() => this.Options.HasOwnProp("Added") && this.Options.Added.HasOwnProp("Names")

    ; The user's own lines: those ticked (1), not ticked (0) or, without on, all
    Lines(on := "") {
        lines := [], this._Read()
        for row in this.Rows
            if (row.HasOwnProp("Line") && (on = "" || row.On = on))
                lines.Push(row.Line)
        return lines
    }

    ; A new line of the user's own, ticked: its row is selected, scrolled to if need be
    Add(line) {
        this._Read(), this._Push(line, 1), this._Fill(this.Rows.Length)
        PreferencesWindow.MarkDirty()
    }

    ; Selects the row with this text (the row that is for a window already): false when there is none
    Select(name) {
        for index, row in this.Rows
            if (row.Name = name)
                return (this.List.Modify(0, "-Select"), this.List.Modify(index, "Select Focus Vis"), true)
        return false
    }

    ; The user's own lines were edited as text ("Advanced..."): a line that was there before stays ticked or not
    Edited(lines) {
        off := this.Lines(0)
        this.Rows.Length := this.Fixed
        for line in lines
            this._Take(line) || this._Push(line, WindowLists._Has(off, line) ? 0 : 1)
        this._Fill()
        PreferencesWindow.MarkDirty()
    }

    ; Below the table: "Detect...", which adds the window clicked, "Advanced..." with the user's own lines as text, and labelKey ".Desc" beside
    ; them. detect: (info, the user's own lines) => {Line} to add, or {Note} why not, with Row: the name of the row that is for the window
    Buttons(labelKey, detect) {
        width := PrefsForm.WidthD, left := PrefsForm.LabelX()
        button := PrefsForm.Add("Button", "x" left " w" width " h" PrefsForm.ButtonH, "  " I18n.T("WindowPicker.Detect"))
        WindowPicker.AddTo(button, Detected, I18n.T("WindowPicker.Detect.Tip"))
        PrefsForm.Add("Button", "x" (left + width + 8) " w" width " h" PrefsForm.ButtonH, I18n.T("Prefs.AdvancedList")).OnEvent("Click", Advanced)
        top := PrefsForm._y, this.Note := PrefsForm.Desc(labelKey, left + 2 * width + 20), this._noteTop := top
        this.Say(this.Note.Text), PrefsForm._y := top, PrefsForm.Below(8, button)

        Detected(info) {
            result := detect.Call(info, this.Lines())
            if result.HasOwnProp("Row")
                this.Select(result.Row)
            if result.HasOwnProp("Note")
                return MsgBox(result.Note, I18n.T(labelKey), "Iconi Owner" PreferencesWindow.Gui.Hwnd)
            this.Add(result.Line)
        }
        Advanced(*) {
            state := {Lines: this.Lines()}, before := state.Lines
            PrefsForm.EditLines(labelKey, state, {Value: ""}, (lines) => "", , , this._OfNames() ? "exe" : "wintitle")
            if (state.Lines != before)
                this.Edited(state.Lines)
        }
    }

    ; The text beside the buttons, in their middle: one or two lines
    Say(text) {
        this.Note.GetPos(, , &w), high := Min(PrefsForm.ButtonH, Ceil(Win.TextHeight(this.Note.Hwnd, text, Round(w * A_ScreenDPI / 96)) * 96 / A_ScreenDPI))
        this.Note.Move(, this._noteTop + (PrefsForm.ButtonH - high) // 2, , high), this.Note.Text := text
    }

    ; Tables below each other: the second columns start at one line
    static Align(tables*) {
        width := 0
        for table in tables
            width := Max(width, table.NameW)
        for table in tables
            table.NameW := width, table.List.ModifyCol(2, 50), table.List.ModifyCol(1, width), PrefsForm.FitColumns(table.List)   ; column 2 first: no scroll bar meanwhile
    }

    _Fill(select := 0) {                                                    ; filling checks rows: not a change by the user
        this._filling := true, list := this.List
        list.Opt("-Redraw"), list.Delete()
        for row in this.Rows
            list.Add(row.On ? "Check" : "", row.Name, row.About)
        if select
            list.Modify(select, "Select Focus Vis")
        width := 0
        for row in this.Rows
            width := Max(width, Win.TextExtent(list.Hwnd, row.Name) + (row.Shield ? Win.Scale(22) : 0))
        this.NameW := Max(this.NameW, Round(Min(width * 96 / A_ScreenDPI + CheckTable.Gap + 22, 300)))   ; 22: the check box
        list.ModifyCol(1, this.NameW)
        PrefsForm.FitColumns(list), list.Opt("+Redraw")
        this._filling := false
    }

    ; As high as the header and the rows (Tall: Options.Rows of them) need, whatever the font and scaling; more than Options.Rows rows scroll
    _Size() {
        rect := Buffer(16, 0), list := this.List, header := SendMessage(0x101F, 0, 0, list.Hwnd)   ; LVM_GETHEADER
        SendMessage(0x100E, 0, rect.Ptr, list.Hwnd)                         ; LVM_GETITEMRECT
        rowH := NumGet(rect, 12, "Int") - NumGet(rect, 4, "Int")
        DllCall("GetWindowRect", "Ptr", header, "Ptr", rect), headerH := NumGet(rect, 12, "Int") - NumGet(rect, 4, "Int")
        list.Move(, , , Ceil((headerH + rowH * (this.Options.HasOwnProp("Tall") ? this.Options.Rows : Min(this.Rows.Length, this.Options.Rows))) * 96 / A_ScreenDPI) + 4)   ; 4: the border
        PrefsForm.FitColumns(list)
    }

    ; NM_CUSTOMDRAW: column 2 in gray, the shield after a text. Everything in gray while the feature is off (a list that is disabled keeps black text)
    _Draw(lParam) {
        static CDDS_PREPAINT := 0x1, CDDS_ITEMPREPAINT := 0x10001, CDDS_ITEMPOSTPAINT := 0x10002, CDDS_SUBITEMPREPAINT := 0x30001
        static CDRF_NEWFONT := 0x2, CDRF_NOTIFYPOSTPAINT := 0x10, CDRF_NOTIFYITEMDRAW := 0x20
        static ItemAt := (A_PtrSize = 8) ? 56 : 36, ColorAt := (A_PtrSize = 8) ? 80 : 48, SubItemAt := (A_PtrSize = 8) ? 88 : 56   ; NMLVCUSTOMDRAW
        Critical("On")                                                      ; as in ResultRows.OnCustomDraw
        stage := NumGet(lParam, A_PtrSize * 3, "UInt"), item := NumGet(lParam, ItemAt, "UPtr") + 1
        switch stage {
            case CDDS_PREPAINT: return CDRF_NOTIFYITEMDRAW
            case CDDS_ITEMPREPAINT: return CDRF_NOTIFYITEMDRAW | ((item <= this.Rows.Length && this.Rows[item].Shield) ? CDRF_NOTIFYPOSTPAINT : 0)   ; the same value asks for the columns
            case CDDS_SUBITEMPREPAINT:
                gray := NumGet(lParam, SubItemAt, "Int") = 1 || !this.List.Enabled
                NumPut("UInt", DllCall("GetSysColor", "Int", gray ? 17 : 8, "UInt"), lParam, ColorAt)   ; COLOR_GRAYTEXT, COLOR_WINDOWTEXT
                return CDRF_NEWFONT
            case CDDS_ITEMPOSTPAINT: this._DrawShield(NumGet(lParam, A_PtrSize * 4, "Ptr"), item)
        }
        return 0
    }

    _DrawShield(hdc, item) {
        size := Win.Scale(16), icon := PreferencesWindow.ShieldIcon(size), rect := Buffer(16, 0)
        NumPut("Int", 2, rect)                                              ; LVIR_LABEL
        if (!icon || !SendMessage(0x100E, item - 1, rect.Ptr, this.List.Hwnd))   ; LVM_GETITEMRECT
            return
        x := NumGet(rect, 0, "Int") + Win.TextExtent(this.List.Hwnd, this.Rows[item].Name) + Win.Scale(8), y := (NumGet(rect, 4, "Int") + NumGet(rect, 12, "Int") - size) // 2
        DllCall("DrawIconEx", "Ptr", hdc, "Int", x, "Int", y, "Ptr", icon, "Int", size, "Int", size, "UInt", 0, "Ptr", 0, "UInt", 3)   ; DI_NORMAL
    }
}
