;===============================================================================
; ItemEditor.ahk - the general "edit one record" dialog (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Custom commands / snippets / search engines / custom hotkeys in Preferences share this dialog; each kind of
; record only describes its fields:
;   fields := [
;     {Key: "Title",  Label: "Name", Type: "text", Required: true},
;     {Key: "Type",   Label: "Type", Type: "choice", Choices: [["File", "File"], ["Folder", "Folder"]]},
;     {Key: "Target", Label: "Target", Type: "file"},      ; text box + "..." to choose a file
;       a file field can have Button: {Label, OnClick(controls, g)}: one more button after "..."
;       and Collapse: (path) => the text the box gets for a chosen path (custom commands: with the user's %variables%)
;     {Key: "Text",   Label: "Text", Type: "multiline"},
;     {Key: "AutoExpand", Label: "Auto expand", Type: "check"}
;   ]
; Type can be: text / multiline / choice / check / file / folder / number / hotkey / tags / info
; info: not a value of the record but a read-only line about it: Text(edited) gives the text from the fields as they are now (updated on
;   every change); Button: {Label, OnClick(edited, g, button, refresh)} beside it; the line is updated after the click (a menu shown by the click
;   calls refresh() itself after its item ran). Not saved
; tags: a text box of names separated by commas + a drop-down button whose menu checks / unchecks each name (Choices: an array of names,
;   or a function returning one, read each time the menu opens; "-" = a separator); an Array value is shown joined with ", "
; OmitEmpty: true = an empty value removes the key instead of saving "" (an optional key most records don't have)
; A file field can have FolderWhen: ["Type", "Folder"] = when another field (Type) is set to Folder, "Browse" chooses a folder instead
; hotkey: a hotkey recording box (HotkeyBox, can record middle / side buttons) + a check box "keep the key's own function" (the ~ in front)
; A multiline field can have EditOptions: the box's options instead of "r8 +WantTab" (e.g. "r3 -Wrap"), and Button: {Label,
;   OnClick(edited, g, controls, button)} or an array of them: buttons at the right of the box, one below the other, given the record with
;   the fields as they are now, the boxes by key (to fill some in; Web Search: Test, Find URL...) and the button clicked
; Hint: gray description below the box; Check: (value, editedMap) => warning text; on OK a warning asks "Save anyway?"
; A text field can have Icon: {Key, Preview(edited), Site(edited), Download(address, g, button)}: an icon button at the end of its row (it takes
;   no row of its own) that shows Preview's icon (the icon the record has with the fields as they are now) and opens a menu: Choose
;   Icon File... / Download Site Icon (only when Site gives an address; Download returns the file or "") / Use Default Icon. The record's
;   Key is the chosen file (relative to the Data folder when inside it), removed when it is the default icon
;
; Usage:
;   result := ItemEditor.Edit(ownerGui, "Title", fields, itemMap)
;   returns the edited new Map (keeping keys of itemMap not listed), "" when canceled
;   ItemEditor.WithDefaults(itemMap, defaultsMap)   fills missing keys with the defaults (old settings may lack newer keys)
;   ItemEditor.Field("Title", "Prefs.Col.Title", "text", true)   makes a field description (the label is an I18n key)
;===============================================================================

class ItemEditor {
    static RowGap := 14, HintGap := 4                                       ; space between rows, and between a box and the gray description below it

    ; The lowest bottom of the controls added after first (the box, buttons, check box of one row)
    static _RowBottom(g, first) {
        bottom := 0, after := false
        for ctrl in g {
            if (ctrl.Hwnd = first.Hwnd) {
                after := true
                continue
            }
            if after {
                ctrl.GetPos(, &y, , &h)
                bottom := Max(bottom, y + h)
            }
        }
        return bottom
    }

    static Edit(owner, title, fields, item) {
        state := {Result: ""}                                               ; the nested function OnOk hands the result back through it
        g := Gui(ItemEditor.OwnerOptions(owner) " -MinimizeBox", title)
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        controls := Map(), passBoxes := Map(), infos := [], iconState := ""
        labelW := 110, inputW := 540                                        ; wider, so long paths and command-line arguments are visible in full

        ; single-line boxes must have r1: without a row count, an initial text wider than the box (e.g. a long path) makes AHK
        ; turn it multi-line and taller, covering the controls below
        for field in fields {
            g.AddText("xm w" labelW " y+" ItemEditor.RowGap " Section", (field.Type = "check") ? "" : field.Label)   ; a check box's text goes after the box
            first := g.AddText("x+0 yp w0 h0")                              ; note which control the row starts with (the gray description goes below the row's lowest control)
            value := item.Has(field.Key) ? item[field.Key] : ""
            switch field.Type {
                case "multiline":
                    buttonW := field.HasOwnProp("Button") ? 88 : 0
                    ctrl := g.AddEdit("x+8 ys-3 w" (inputW - buttonW) " +Multi " (field.HasOwnProp("EditOptions") ? field.EditOptions : "r8 +WantTab"), value)
                    Win.FixLineBreaks(ctrl)                                 ; text pasted from a browser: its line breaks shown
                    if buttonW
                        for button in (field.Button is Array) ? field.Button : [field.Button]
                            g.AddButton((A_Index = 1 ? "x+8 yp-1" : "xp y+4") " w80", button.Label).OnEvent("Click", ItemEditor._EditedButton(button, () => ReadAll(), g, controls))
                case "check":
                    ctrl := g.AddCheckbox("x+8 ys w" inputW, field.Label)
                    ctrl.Value := value ? 1 : 0
                case "choice":
                    labels := []
                    for choice in field.Choices
                        labels.Push(choice[2])
                    ctrl := g.AddDropDownList("x+8 ys-3 w" inputW, labels)
                    ctrl.Value := Max(1, ItemEditor._ChoiceIndex(field.Choices, value))
                case "file", "folder":
                    extraW := field.HasOwnProp("Button") ? 154 : 0           ; the field's own button (e.g. "Download site icon")
                    ctrl := g.AddEdit("x+8 ys-3 w" (inputW - 34 - extraW) " r1 -Multi", value)
                    browse := g.AddButton("x+4 yp-1 w30", I18n.T("Prefs.Browse"))
                    kind := field.HasOwnProp("FolderWhen") ? ItemEditor._KindGetter(field.FolderWhen, fields, controls) : field.Type
                    browse.OnEvent("Click", ItemEditor._Browser(ctrl, kind, g, field))
                    if extraW
                        g.AddButton("x+4 yp w" (extraW - 4), field.Button.Label).OnEvent("Click", ItemEditor._FieldButton(field.Button, controls, g))
                case "tags":
                    ctrl := g.AddEdit("x+8 ys-3 w" (inputW - 88) " r1 -Multi", ItemEditor.TagsText(value))
                    pick := g.AddButton("x+8 yp-1 w80", field.HasOwnProp("ButtonLabel") ? field.ButtonLabel : I18n.T("Editor.Choose"))
                    PrefsForm.MenuButton(pick, ItemEditor._TagActions(field, ctrl), "")
                case "number":
                    ctrl := g.AddEdit("x+8 ys-3 w100 r1 -Multi Number", value)
                case "info":
                    ctrl := g.AddEdit("x+8 ys-3 w" (inputW - (field.HasOwnProp("Button") ? 128 : 0)) " r1 -Multi ReadOnly -TabStop")
                    if field.HasOwnProp("Button")
                        g.AddButton("x+8 yp-1 w120", field.Button.Label).OnEvent("Click", ItemEditor._InfoButton(field, () => ReadAll(), g, Refresh))
                    infos.Push({Field: field, Box: ctrl})
                case "hotkey":
                    ctrl := HotkeyBox.Add(g, "x+8 ys-3 w200", LTrim(value, "~"), true)
                    passBoxes[field.Key] := g.AddCheckbox("x+14 yp+3", I18n.T("Hotkey.PassThrough"))
                    passBoxes[field.Key].Value := (SubStr(value, 1, 1) = "~") ? 1 : 0
                default:
                    ctrl := g.AddEdit("x+8 ys-3 w" (inputW - (field.HasOwnProp("Icon") ? 34 : 0)) " r1 -Multi", value)
                    if field.HasOwnProp("Icon")
                        iconState := ItemEditor._IconButton(g, field.Icon, item, () => ReadAll())
            }
            if field.HasOwnProp("Hint") {                                   ; small gray description, as in Preferences
                indent := (field.Type = "check") ? 18 : 0                   ; check box: aligned with the text after the box
                g.SetFont("s8")                                             ; below the row's lowest control (a check box after a hotkey box is shorter than the box; placed by it, the description would touch the box)
                g.AddText("xs+" (labelW + 8 + indent) " y" (ItemEditor._RowBottom(g, first) + ItemEditor.HintGap) " w" (inputW - indent) " " Win.GrayText, field.Hint)
                g.SetFont("s9")
            }
            controls[field.Key] := ctrl
        }
        if infos.Length {                                                   ; the info lines follow every change
            for field in fields {
                if (field.Type = "check")
                    controls[field.Key].OnEvent("Click", Refresh)
                else if (field.Type != "info" && field.Type != "hotkey")
                    controls[field.Key].OnEvent("Change", Refresh)
                if (field.Type = "tags")                                    ; a name checked in its menu: the box gets the focus back
                    controls[field.Key].OnEvent("Focus", Refresh)
            }
            Refresh()
        }
        if IsObject(iconState) {                                            ; the icon follows the fields (a target typed in), shortly after typing stops
            later := (*) => SetTimer(iconState.Update, -300)
            for field in fields
                if (field.Type = "check")
                    controls[field.Key].OnEvent("Click", later)
                else if (field.Type != "info" && field.Type != "hotkey")
                    controls[field.Key].OnEvent("Change", later)
            ItemEditor.ShowIcon(iconState)
        }

        g.AddButton("xm+" (labelW + 8 + inputW - 170) " y+18 w80 Default", I18n.T("Prefs.OK")).OnEvent("Click", OnOk)   ; Cancel ends at the right edge of the boxes
        g.AddButton("x+10 yp w80", I18n.T("Prefs.Cancel")).OnEvent("Click", (*) => g.Destroy())
        g.OnEvent("Escape", (*) => g.Destroy())
        g.OnEvent("Close", (*) => g.Destroy())

        hwnd := g.Hwnd                                                      ; kept: closed while being shown (a timer), g has no window any more
        owner.Opt("+Disabled")
        Win.ShowOnScreen(g)
        WinWaitClose("ahk_id " hwnd)
        if IsObject(iconState)
            ItemEditor._ReleaseIcon(iconState)
        HotkeyBox.CancelActive()                                            ; the dialog was closed while a hotkey was being recorded
        owner.Opt("-Disabled")
        try WinActivate("ahk_id " owner.Hwnd)
        return state.Result

        Refresh(*) {
            edited := ReadAll()
            for info in infos
                info.Box.Value := info.Field.Text.Call(edited)
        }
        ReadAll() {                                                         ; the record as the fields show it now, not checked (Required) yet
            edited := item.Clone()
            for spec in fields
                if (spec.Type != "info")
                    edited[spec.Key] := ItemEditor._Value(spec, controls[spec.Key], passBoxes)
            if IsObject(iconState)
                ItemEditor.PutIcon(edited, iconState)
            return edited
        }

        OnOk(*) {
            g.Opt("+OwnDialogs")                                            ; the message box covers the edit window, which can't be used until it closes
            edited := item.Clone()
            for spec in fields {
                if (spec.Type = "info")
                    continue
                input := controls[spec.Key]
                newValue := ItemEditor._Value(spec, input, passBoxes)
                if (spec.Type = "tags")
                    newValue := ItemEditor.TagsText(newValue)                   ; tidy: "a,b ,, c" -> "a, b, c"
                if (spec.HasOwnProp("OmitEmpty") && spec.OmitEmpty && Trim(newValue) = "") {
                    if edited.Has(spec.Key)
                        edited.Delete(spec.Key)
                    continue
                }
                if (spec.HasOwnProp("Required") && spec.Required && Trim(newValue) = "") {
                    MsgBox(I18n.T("Prefs.Required", spec.Label), title, 48)
                    input.Focus()
                    return
                }
                edited[spec.Key] := newValue
            }
            for spec in fields {                                            ; Check: run after all fields are read, so it can look at other fields (returns warning text = a problem)
                if !spec.HasOwnProp("Check") || (warning := spec.Check.Call(edited.Has(spec.Key) ? edited[spec.Key] : "", edited)) = ""
                    continue
                if (MsgBox(warning "`n`n" I18n.T("Editor.SaveAnyway"), title, "YesNo Icon! Default2") != "Yes") {
                    controls[spec.Key].Focus()
                    return
                }
            }
            if IsObject(iconState)
                ItemEditor.PutIcon(edited, iconState)
            state.Result := edited
            g.Destroy()
        }
    }

    ; A list with one item per line in a roomy window of its own (PrefsForm.LinesButton): help text on top, a big
    ; box that doesn't wrap (long paths stay on one line), OK / Cancel. Returns the lines (blank ones dropped), or "" on Cancel.
    ; asText: lines is one line of text (a regular expression, Everything's filter; PrefsForm.TextButton), shown wrapped in the box;
    ; Enter is OK as in a one-line box, line breaks pasted in become spaces. Returns {Text}, or "" on Cancel
    ; pick: "wintitle" or "exe" for a list of windows or programs: a crosshair left of the buttons adds a window dragged onto (WindowPicker)
    static EditLines(owner, title, help, lines, asText := false, pick := "") {
        state := {Result: ""}
        g := Gui(ItemEditor.OwnerOptions(owner) " -MinimizeBox", title)
        g.SetFont("s9", ThemeManager.FontName())
        g.MarginX := 14, g.MarginY := 12
        width := 680
        if (help != "")
            g.AddText("w" width, help)
        box := g.AddEdit("xm y+10 w" width " r16 +Multi +VScroll " (asText ? "+Wrap -WantReturn" : "-Wrap +HScroll"), asText ? lines : TextTools.Join(lines))
        Win.FixLineBreaks(box)
        ok := g.AddButton("xm+" (width - 170) " y+14 w80 Default", I18n.T("Prefs.OK"))
        ok.OnEvent("Click", OnOk)
        g.AddButton("x+10 yp w80", I18n.T("Prefs.Cancel")).OnEvent("Click", (*) => g.Destroy())
        if (pick != "") {                                                   ; the finder tool on the buttons' row, at the left (as in WinSpy++)
            ok.GetPos(&okX, &okY, , &okH)
            finder := WindowPicker.Add(g, "xm y" (okY + (okH - WindowPicker.BoxSize) // 2), (info) => WindowPicker.ChooseLine(info, pick, AddPicked, finder))
            finder.GetPos(&finderX, &finderY, &finderW, &finderH)
            WindowPicker.AddHideBox(g, "x" (okX - 200) " y" okY " w190 h" okH)
            drag := g.AddText("x" (finderX + finderW + 8) " y" finderY " w" (okX - 200 - finderX - finderW - 16), I18n.T("WindowPicker.Drag"))   ; wrapped
            drag.GetPos(, , , &dragH), drag.Move(, finderY + (finderH - dragH) // 2)          ; on the finder's middle
        }
        g.OnEvent("Escape", (*) => g.Destroy())
        g.OnEvent("Close", (*) => g.Destroy())
        hwnd := g.Hwnd                                                      ; g.Hwnd throws once the window is destroyed
        owner.Opt("+Disabled")
        Win.ShowOnScreen(g)
        SendMessage(0xB1, 0, 0, box.Hwnd)                                   ; EM_SETSEL: caret at the start, nothing selected
        WinWaitClose("ahk_id " hwnd)
        owner.Opt("-Disabled")
        try WinActivate("ahk_id " owner.Hwnd)
        return state.Result

        AddPicked(line) {
            box.Value := WindowPicker.AddLine(box.Value, line)
            box.Focus()
            SendMessage(0xB1, -2, -1, box.Hwnd)                             ; EM_SETSEL: the caret at the end, by the line added
            SendMessage(0xB7, 0, 0, box.Hwnd)                               ; EM_SCROLLCARET
        }
        OnOk(*) {
            state.Result := asText ? {Text: TextTools.Replace(box.Value, "\R+", " ")} : TextTools.SplitLines(box.Value)
            g.Destroy()
        }
    }

    ; A field's value as its control shows it
    static _Value(spec, input, passBoxes) {
        switch spec.Type {
            case "check" : return input.Value
            case "choice": return spec.Choices[input.Value][1]
            case "number": return IsInteger(input.Value) ? Integer(input.Value) : 0
            case "hotkey":
                newValue := HotkeyBox.Value(input)
                if (newValue != "" && passBoxes[spec.Key].Value && SubStr(newValue, 1, 1) != "~")
                    newValue := "~" newValue
                else if !passBoxes[spec.Key].Value
                    newValue := LTrim(newValue, "~")
                return newValue
        }
        return input.Value
    }

    ; The button of an info line: OnClick(the record as shown now, g, button, refresh), then the line is updated
    static _InfoButton(field, read, g, refresh) {
        return (button, *) => (field.Button.OnClick.Call(read(), g, button, refresh), refresh())
    }

    ; The names of a tags field as text: "a, b" (from an Array or from text with stray commas / spaces); names compared without case, repeats dropped
    static TagsText(value) {
        names := [], seen := Map(), seen.CaseSense := false
        for each in (value is Array) ? value : StrSplit(value "", ",")
            if (!IsObject(each) && (each := Trim(each)) != "" && !seen.Has(each))
                seen[each] := true, names.Push(each)
        text := ""
        for each in names
            text .= (text = "" ? "" : ", ") each
        return text
    }

    ; The text with name checked or unchecked: added at the end, or removed (any case)
    static ToggleTag(text, name) {
        names := [], found := false
        for each in StrSplit(ItemEditor.TagsText(text), ",") {
            each := Trim(each)
            if (each = "")
                continue
            if (each = name)
                found := true
            else
                names.Push(each)
        }
        if !found
            names.Push(name)
        return ItemEditor.TagsText(names)
    }

    ; The menu of a tags field: one item per name (checked when in the box), built when the menu opens
    static _TagActions(field, box) {
        return () => ItemEditor._TagMenu(field, box)
    }

    static _TagMenu(field, box) {
        actions := []
        names := field.Choices
        if !(names is Array)
            names := names.Call()
        for name in names {
            if (name = "-") {
                actions.Push("-")
                continue
            }
            actions.Push({Label: name, Checked: ItemEditor._HasTag(box.Value, name), Click: ((name, *) => ItemEditor._Toggle(box, name)).Bind(name)})
        }
        return actions
    }

    static _Toggle(box, name) {
        box.Value := ItemEditor.ToggleTag(box.Value, name)
        try box.Focus()                                                     ; back to the box, so typing goes on there
    }

    static _HasTag(text, name) {
        for each in StrSplit(text, ",")
            if (Trim(each) = name)
                return true
        return false
    }

    ;---------------------------------------------------------------------------
    ; The icon button of a field with Icon (see the top of the file)
    ;---------------------------------------------------------------------------
    static _IconButton(g, spec, item, readAll) {
        static BS_ICON := 0x40                                              ; only the icon; the text stays for screen readers
        state := {Spec: spec, Value: item.Has(spec.Key) ? Trim(item[spec.Key]) : "", ReadAll: readAll, Gui: g, Handle: 0, Closed: false}
        state.Button := g.AddButton("x+4 yp-1 w30 +" BS_ICON, I18n.T("Prefs.Col.Icon"))
        state.Button.OnEvent("Click", (*) => ItemEditor._ShowIconMenu(state))
        state.Update := () => ItemEditor.ShowIcon(state)
        return state
    }

    ; The record's icon key from the button: the chosen file, or no key for the default icon
    static PutIcon(edited, state) {
        if (state.Value != "")
            edited[state.Spec.Key] := state.Value
        else if edited.Has(state.Spec.Key)
            edited.Delete(state.Spec.Key)
    }

    ; Shows the icon of the record as edited on the button (16 px at 96 DPI)
    static ShowIcon(state) {
        static BM_SETIMAGE := 0xF7, IMAGE_ICON := 1
        if state.Closed
            return
        spec := ""
        try spec := state.Spec.Preview.Call(state.ReadAll.Call())
        hIcon := (spec != "") ? IconCache.LoadAt(spec, Round(16 * A_ScreenDPI / 96)) : 0
        try SendMessage(BM_SETIMAGE, IMAGE_ICON, hIcon, state.Button)
        catch {                                                             ; closed meanwhile
            if hIcon
                DllCall("DestroyIcon", "Ptr", hIcon)
            return
        }
        if state.Handle
            DllCall("DestroyIcon", "Ptr", state.Handle)
        state.Handle := hIcon
    }

    static _ReleaseIcon(state) {
        state.Closed := true
        try SetTimer(state.Update, 0)
        if state.Handle
            DllCall("DestroyIcon", "Ptr", state.Handle)
        state.Handle := 0
    }

    ; The menu of the icon button: [{Label, Enabled, Click}] (Label "" = a separator). First, grayed: the icon chosen, or that it is the default
    static IconMenu(state, edited) {
        current := (state.Value != "") ? StrReplace(state.Value, "&", "&&") : I18n.T("Editor.Icon.IsDefault")
        site := state.Spec.HasOwnProp("Site") ? state.Spec.Site.Call(edited) : ""
        entries := [{Label: current, Enabled: false, Click: (*) => 0}, {Label: ""}
            , {Label: I18n.T("Editor.Icon.Choose"), Enabled: true, Click: (*) => ItemEditor._ChooseIcon(state)}]
        if state.Spec.HasOwnProp("Download")
            entries.Push({Label: I18n.T("Web.IconDownload"), Enabled: site != "", Click: (*) => ItemEditor._DownloadIcon(state, site)})
        entries.Push({Label: I18n.T("Editor.Icon.UseDefault"), Enabled: state.Value != "", Click: (*) => ItemEditor.SetIcon(state, "")})
        return entries
    }

    static _ShowIconMenu(state) {
        popup := Menu()
        for entry in ItemEditor.IconMenu(state, state.ReadAll.Call()) {
            if (entry.Label = "") {
                popup.Add()
                continue
            }
            popup.Add(entry.Label, entry.Click)
            if !entry.Enabled
                popup.Disable(entry.Label)
        }
        state.Button.GetPos(&x, &y, , &h)
        popup.Show(x, y + h)
    }

    static SetIcon(state, value) {
        state.Value := value
        ItemEditor.ShowIcon(state)
    }

    static _ChooseIcon(state) {
        state.Gui.Opt("+OwnDialogs")
        data := AppSettings.DataDir
        start := DirExist(data "\Icons") ? data "\Icons\" : data "\"
        selected := FileSelect(3, start, I18n.T("Editor.Icon.Choose"), I18n.T("Prefs.Col.Icon") " (*.ico; *.png; *.exe; *.jpg; *.jpeg; *.gif; *.bmp)")
        if (selected != "")
            ItemEditor.SetIcon(state, ItemEditor.DataRelative(selected, data))
    }

    ; A file inside the Data folder as a path relative to it (it moves with the settings, e.g. to a USB drive); others as they are
    static DataRelative(chosen, data) {
        data := RTrim(data, "\") "\"
        return (StrLen(chosen) > StrLen(data) && SubStr(chosen, 1, StrLen(data)) = data) ? SubStr(chosen, StrLen(data) + 1) : chosen
    }

    static _DownloadIcon(state, address) {
        if ((saved := state.Spec.Download.Call(address, state.Gui, state.Button)) != "")
            ItemEditor.SetIcon(state, saved)
    }

    ; A multiline field's button: OnClick(edited, g, controls, the button), controls = field Key -> control
    static _EditedButton(button, read, g, controls) {
        return (control, *) => button.OnClick.Call(read(), g, controls, control)
    }

    ; A file field's own button: OnClick(controls, g)
    static _FieldButton(button, controls, g) {
        return (*) => button.OnClick.Call(controls, g)
    }

    static WithDefaults(item, defaults) {
        filled := item.Clone()
        for key, value in defaults
            if !filled.Has(key)
                filled[key] := value
        return filled
    }

    static Field(key, labelKey, type := "text", required := false, choices := "", hint := "") {
        spec := {Key: key, Label: I18n.T(labelKey), Type: type, Required: required}
        if IsObject(choices)
            spec.Choices := choices
        if (hint != "")
            spec.Hint := hint
        return spec
    }

    ; Owner of the edit dialog: Preferences when it is open, otherwise a hidden window (not on the taskbar)
    static Owner() {
        if IsObject(PreferencesWindow.Gui)
            return PreferencesWindow.Gui
        if !IsObject(ItemEditor._hiddenOwner)
            ItemEditor._hiddenOwner := Gui("+ToolWindow -Caption", App.Name)
        return ItemEditor._hiddenOwner
    }
    static _hiddenOwner := ""

    ; Gui options that make a dialog owned by owner. An owned window gets no taskbar button, so a dialog of the hidden
    ; owner (opened from the search window) would be missing from the taskbar and Alt+Tab: WS_EX_APPWINDOW gives it one.
    ; Owned by Preferences it stays under Preferences' button
    static OwnerOptions(owner) => "+Owner" owner.Hwnd (IsObject(ItemEditor._hiddenOwner) && owner.Hwnd = ItemEditor._hiddenOwner.Hwnd ? " +E0x40000" : "")

    static _ChoiceIndex(choices, value) {
        for index, choice in choices
            if (choice[1] = value)
                return index
        return 0
    }

    static _Browser(ctrl, kind, owner, field := "") {
        return (*) => ItemEditor._Browse(ctrl, kind, owner, field)
    }

    ; Only when "Browse" is clicked is the other field's current choice looked at: when[2] chooses a folder, otherwise a file
    static _KindGetter(when, fields, controls) {
        return () => ItemEditor.KindFor(when, fields, controls)
    }

    static KindFor(when, fields, controls) {
        for spec in fields {
            if (spec.Key = when[1] && controls.Has(spec.Key) && spec.HasOwnProp("Choices")) {
                index := controls[spec.Key].Value
                return (index >= 1 && index <= spec.Choices.Length && spec.Choices[index][1] = when[2]) ? "folder" : "file"
            }
        }
        return "file"
    }

    ; field.Collapse (optional): the chosen path -> what the box gets (custom commands: written with the user's variables)
    static _Browse(ctrl, kind, owner, field := "") {
        if HasMethod(kind)
            kind := kind()
        owner.Opt("+OwnDialogs")
        current := Path.Resolve(ctrl.Value)
        selected := (kind = "folder") ? DirSelect("*" current, 3) : FileSelect(3, current)
        if (selected != "")
            ctrl.Value := (IsObject(field) && field.HasOwnProp("Collapse")) ? field.Collapse.Call(selected) : selected
    }
}
