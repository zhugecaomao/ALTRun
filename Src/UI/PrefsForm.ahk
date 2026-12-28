;===============================================================================
; PrefsForm.ahk - the form helpers and layout constants of the Preferences pages (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A page is a two-column form: labels on the left (LabelW wide), every control starting at InputX(),
; and a gray description below a setting when I18n has "<label key>.Desc". Each setting takes one line, e.g.
;   PrefsForm.BeginPage("Prefs.Page.General", 120, true)                         true: in sections (Section titles, no group labels)
;   PrefsForm.Section("Prefs.Section.Startup")
;   PrefsForm.Check("General.LaunchAtLogin", "Prefs.LaunchAtLogin")
;   PrefsForm.Field("Features.Snippets.Keyword", "Prefs.SnippetKeyword", "M")      widths "S" / "M" / "K" / "L"
;   PrefsForm.Pair([...], [...]) / Choice(...) / LinesButton(...) / List(...) / Button(...)
; Paths are keys in ALTRun.json joined with "."; values are read from and written back to PreferencesWindow.Working.
; Two layouts: group labels right-aligned in the left column (BeginPage without sectioned), or sections
; (BeginPage(key, labelW, true)): Section titles, the content indented under them, labels left-aligned, check boxes at the labels' edge
; The pages themselves are in PrefsPages; the window, page list and buttons in PreferencesWindow.
;===============================================================================

class PrefsForm {
    ;---------------------------------------------------------------------------
    ; Layout (pixels at 96 DPI; the window scales them)
    ;---------------------------------------------------------------------------
    ; Two-column form (as in Alfred / Listary): right-aligned labels on the left, and a page's controls start at one vertical line (InputX);
    ; the left column's width is set per page by its labels (BeginPage); input boxes have only three widths, check boxes get group labels in the left column,
    ; buttons share one size, and gray descriptions align with the controls
    static ContentX := 190, ContentW := 560, LabelW := 190
    static CheckIndent := 18                                                ; a check box's text (its description and sub-options start there)
    static Indent := 16                                                     ; on a page in sections: the content under a section title
    static WidthS := 70, WidthM := 220, ButtonW := 200, ButtonH := 26       ; WidthL = the whole control column (InputW)
    static WidthK := 150                                                    ; hotkey box ("K")
    static ButtonY := 619                                                   ; where the bottom buttons are; page content must stay above (y < ButtonY - 10)
    static LabelMax := 250                                                  ; widest the left column gets; longer labels wrap

    ; State of the page being built
    static _current := "", _y := 0                                          ; the page and the y of its next row
    static _pairX := 0, _pairFirstW := 0, _pairSecondW := 0, _pairSizes := ["", ""]
    static _pageKey := "", Wider := Map()                                   ; the page being built; pages whose labels don't fit -> the left column width they need
    static Sectioned := false                                               ; the page being built is in sections (see BeginPage)
    static SubIndent := 0                                                   ; on a page in sections: rows that depend on a check box above (see Sub)
    static Links := Map()                                                   ; setting path -> {Value, Controls}: check boxes on several pages for one setting, see LinkCheck
    static LabelWidths := Map()                                             ; "language page" -> the widened left column (remembered once opened)

    ;---------------------------------------------------------------------------
    ; Rows
    ;---------------------------------------------------------------------------
    ; labelW: width of this page's left-column labels (set by its longest label, so the content isn't pushed right as a whole);
    ; sectioned: the page is arranged in sections (Section titles, no group labels in the left column)
    static BeginPage(nameKey, labelW := 190, sectioned := false) {
        page := PreferencesWindow.Pages[PreferencesWindow._PageIndex(nameKey)]
        page.Controls := [], page.Built := true
        PrefsForm._current := page
        PrefsForm._y := 14
        PrefsForm._pageKey := nameKey
        PrefsForm._pairX := 0                                               ; right-column position of this page's paired settings, see Pair
        PrefsForm.Sectioned := sectioned, PrefsForm.SubIndent := 0
        PrefsForm.LabelW := Max(labelW, PrefsForm.LabelWidths.Get(I18n.Lang " " nameKey, 0))
    }

    ; when a left-column label doesn't fit (it would wrap), note the width this page needs, see Show
    static FitLabel(ctrl, text) {
        need := Ceil(Win.TextExtent(ctrl.Hwnd, text) * 96 / A_ScreenDPI) + 12 + 2 + PrefsForm.SubIndent
        if (need > PrefsForm.LabelW && PrefsForm.LabelW < PrefsForm.LabelMax) {
            key := PrefsForm._pageKey
            PrefsForm.Wider[key] := Min(PrefsForm.LabelMax, Max(need, PrefsForm.Wider.Get(key, 0)))
        }
    }

    static Add(type, options, text := "") {
        pos := InStr(options, " x") || InStr(options, "x") = 1 ? "" : "x" PrefsForm.ContentX " "
        ctrl := PreferencesWindow.Gui.Add(type, pos "y" PrefsForm._y " " options " Hidden", text)
        PrefsForm._current.Controls.Push(ctrl)
        switch type, false {                                                ; a user change -> "Apply" becomes available (type names are case-insensitive)
            case "Edit", "DropDownList", "ComboBox": ctrl.OnEvent("Change", (*) => PreferencesWindow.MarkDirty())
            case "CheckBox", "Radio":                ctrl.OnEvent("Click", (*) => PreferencesWindow.MarkDirty())
        }
        return ctrl
    }

    static Bind(path, readFn) {
        PreferencesWindow.Binds.Push({Path: path, Read: readFn})
    }

    ; Moves _y below the lowest of these controls (their real height, so wrapped text never overlaps)
    static Below(gap, controls*) {
        bottom := PrefsForm._y
        for ctrl in controls {
            ctrl.GetPos(, &top, , &height)
            bottom := Max(bottom, top + height)
        }
        PrefsForm._y := bottom + gap
    }

    ; Section title: bold + a thin line below; a little space above when it isn't the page's first row
    static Section(labelKey) {
        if (PrefsForm._y > 20)
            PrefsForm._y += 8
        PreferencesWindow.Gui.SetFont("bold")
        ctrl := PrefsForm.Add("Text", "w" PrefsForm.ContentW, I18n.T(labelKey))
        PreferencesWindow.Gui.SetFont("norm")
        PrefsForm.Below(3, ctrl)
        line := PrefsForm.Add("Text", "w" PrefsForm.ContentW " h1 0x10")                    ; SS_ETCHEDHORZ
        PrefsForm.Below(PrefsForm.HasDesc(labelKey) ? 4 : 10, line)
        PrefsForm.Desc(labelKey, PrefsForm.ContentX)
    }

    static HasDesc(labelKey) {
        return I18n.Strings.Has(labelKey ".Desc")
    }

    ; Settings whose description has a Wiki link: {1} in the description becomes the URL of [page, anchor on the Chinese page, anchor on the English page]
    static DescLinks := Map("Prefs.SelectionHotkey", ["Usage", "#选中内容的操作", "#actions-on-selected-content"]
        , "Prefs.SelectionOpenHotkey", ["Content-Types", "#用它打开选中的文件-直接打开热键", "#opening-a-selected-file-with-it-the-open-hotkey"]
        , "Prefs.FileManager", ["File-Managers", "#选择文件管理器", "#choosing-the-file-manager"]
        , "Prefs.Section.ContentTypes", ["Usage", "#自己的操作-内容类型", "#your-own-actions-for-a-selection"])

    ; The small gray description below a setting ("<labelKey>.Desc" in I18n); nothing if there is none. x: aligned with the left of the control above;
    ; right: where it ends (0 = the right edge of the page)
    static Desc(labelKey, x, text := "", right := 0) {
        controlType := "Text"
        if (text = "") {
            if !PrefsForm.HasDesc(labelKey)
                return
            text := I18n.T(labelKey ".Desc", PrefsForm.DescLink(labelKey))
            if PrefsForm.DescLinks.Has(labelKey)
                controlType := "Link"                                              ; <a href="...">...</a>, opens the web page when clicked
        }
        PreferencesWindow.Gui.SetFont("s8")
        ctrl := PrefsForm.Add(controlType, "x" x " w" ((right ? right : PrefsForm.ContentX + PrefsForm.ContentW) - x) " " Win.GrayText, text)
        PreferencesWindow.Gui.SetFont("s9")
        PrefsForm.Below(10, ctrl)
    }

    ; The description in a small window (InfoTip) instead of on the page: "<labelKey>.Tip" in I18n, nothing if there is none; {1} in it: TipNames
    static Tip(labelKey, controls, box) {
        if I18n.Strings.Has(labelKey ".Tip")
            InfoTip.Add(controls, box, I18n.T(labelKey), I18n.T(labelKey ".Tip", PrefsForm.TipNames.Has(labelKey) ? I18n.T(PrefsForm.TipNames[labelKey]) : ""))
    }
    static TipNames := Map("Prefs.Shot.Delay", "Sys.ShotDelay")

    ; Whether text fits in the control as it is (wrapped at its width), e.g. a fixed-height note that shows a longer text beside it (InfoTip)
    static TextFits(ctrl, text) {
        ctrl.GetPos(, , &w, &h)
        return Ceil(Win.TextHeight(ctrl.Hwnd, text, Round(w * A_ScreenDPI / 96)) * 96 / A_ScreenDPI) <= h
    }

    static DescLink(labelKey) {
        if !PrefsForm.DescLinks.Has(labelKey)
            return ""
        link := PrefsForm.DescLinks[labelKey]
        return HelpProvider.WikiPage(link[1]) (SubStr(I18n.Lang, 1, 2) = "zh" ? link[2] : link[3])
    }

    ; A gray description with links (<a href="...">...</a>, opens the page when clicked), below a section title that has no description of its own
    static LinkDesc(text, x) {
        PrefsForm._y -= 6                                                   ; like a section's own description, 4 pixels below the title's line
        PreferencesWindow.Gui.SetFont("s8")
        ctrl := PrefsForm.Add("Link", "x" x " w" (PrefsForm.ContentX + PrefsForm.ContentW - x) " " Win.GrayText, text)
        PreferencesWindow.Gui.SetFont("s9")
        PrefsForm.Below(10, ctrl)
    }

    ; A full-width gray description (below lists)
    static Note(textKey) {
        PrefsForm.Desc("", PrefsForm.ContentX, I18n.T(textKey))
    }

    static Gap() {
        PrefsForm._y += 10
    }

    ; A label and an input box on the same row: the label moves down 3 pixels to align with the box's text (dy 5: with a button's text)
    static Label(labelKey, dy := 3) {
        PrefsForm._y += dy
        ctrl := PrefsForm.Add("Text", "x" PrefsForm.LabelX() " w" (PrefsForm.LabelW - 12 - PrefsForm.SubIndent) (PrefsForm.Sectioned ? "" : " Right"), I18n.T(labelKey))
        PrefsForm._y -= dy
        PrefsForm.FitLabel(ctrl, I18n.T(labelKey))
        return ctrl
    }

    ; where the left column starts: indented under the section titles on a page in sections (and further for a dependent row, see Sub)
    static LabelX() {
        return PrefsForm.ContentX + (PrefsForm.Sectioned ? PrefsForm.Indent + PrefsForm.SubIndent : 0)
    }

    ; the control column: the same for dependent rows, so their boxes stay in line with the others
    static InputX() {
        return PrefsForm.ContentX + (PrefsForm.Sectioned ? PrefsForm.Indent : 0) + PrefsForm.LabelW
    }

    ; On a page in sections, the rows that follow depend on the check box above them (they only matter while it is checked):
    ; their labels, check boxes and descriptions start at its text, one more step per level (Windows' dependent controls); 0 = back
    static Sub(level) {
        PrefsForm.SubIndent := level * PrefsForm.CheckIndent
    }

    ; width of the control column (the width of a long "L" input box)
    static InputW() {
        return PrefsForm.ContentX + PrefsForm.ContentW - PrefsForm.InputX()
    }

    ; Input box width: "S" numbers / "M" hotkeys, keywords / "L" paths, filters (the whole control column; leaves room for a browse button if there is one)
    static Width(size, withBrowse := false) {
        if IsInteger(size)                                                  ; a width of its own (e.g. boxes of one page lined up with its hotkey box)
            return size
        switch size {
            case "S": return PrefsForm.WidthS
            case "M": return PrefsForm.WidthM
            case "K": return PrefsForm.WidthK
        }
        return PrefsForm.InputW() - (withBrowse ? 34 : 0)
    }

    ; Check box in the control column (on a page in sections: at the labels' left edge); group: the group label in the left column
    ; (only on the first check box of a group; not on a page in sections).
    ; desc: a description shown instead of "<labelKey>.Desc" (e.g. text that changes with a state); width: to the right edge of the page by default
    static Check(path, labelKey, x := 0, desc := "", group := "", width := 0) {
        x := x ? x : PrefsForm.Sectioned ? PrefsForm.LabelX() : PrefsForm.InputX()
        if (group != "")
            PrefsForm.GroupLabel(group)
        ctrl := PrefsForm.Add("Checkbox", "x" x " w" (width ? width : PrefsForm.ContentX + PrefsForm.ContentW - x), I18n.T(labelKey))
        ctrl.Value := PreferencesWindow.GetPath(PreferencesWindow.Working, path) ? 1 : 0
        PrefsForm.Bind(path, () => ctrl.Value)
        hasDesc := (desc != "" || PrefsForm.HasDesc(labelKey))
        PrefsForm.Below(hasDesc ? 0 : 6, ctrl)
        PrefsForm.Desc(labelKey, x + PrefsForm.CheckIndent, desc, width ? x + width : 0)   ; aligned with the check box's text, no wider than it
        return ctrl
    }

    ; A group label in the left column, on the same row as the first control on the right
    static GroupLabel(labelKey, dy := 1) {
        if PrefsForm.Sectioned                                              ; the check box would be drawn over it: a page in sections uses Section titles
            throw ValueError("PrefsForm: no group labels on a page in sections", -1, labelKey)
        PrefsForm._y += dy
        ctrl := PrefsForm.Add("Text", "x" PrefsForm.ContentX " w" (PrefsForm.LabelW - 12) " Right", I18n.T(labelKey))
        PrefsForm._y -= dy
        PrefsForm.FitLabel(ctrl, I18n.T(labelKey))
        return ctrl
    }

    ; Left-column label + some text (or a link) on the right, e.g. "Version: 2026.09.26"; on a page in sections the label is
    ; left-aligned like the other labels there
    static Info(labelKey, text, options := "", type := "Text", tip := "") {
        if PrefsForm.Sectioned {
            label := PrefsForm.Add("Text", "x" PrefsForm.LabelX() " w" (PrefsForm.LabelW - 12 - PrefsForm.SubIndent), I18n.T(labelKey))
            PrefsForm.FitLabel(label, I18n.T(labelKey))
        } else
            label := PrefsForm.GroupLabel(labelKey)
        ctrl := PrefsForm.Add(type, "x" PrefsForm.InputX() " w" PrefsForm.InputW() options, text)
        PrefsForm.Below(6, label, ctrl)
        if (tip != "")
            InfoTip.Add([label, ctrl], ctrl, I18n.T(labelKey), tip)
        return ctrl
    }

    ; The check box that turns a feature on or off, at the top of its own page (labelKey: "Prefs.Toggle.<feature>"): the same setting as
    ; its check box on the Features page, the two kept in step (LinkCheck); onChange (optional) runs after either is clicked
    static FeatureToggle(feature, labelKey, onChange := "") {
        setting := "Features." feature ".Enabled"
        ctrl := PrefsForm.Check(setting, labelKey)
        PrefsForm.LinkCheck(setting, ctrl, onChange)
        return ctrl
    }

    ; Grays out controls[from..] while the check box toggle is off, now and whenever it is clicked (a page's on / off check box at its top);
    ; returns the function that does it, for a FeatureToggle's onChange (a click on the Features page changes the toggle too).
    ; keep: controls that stay enabled (e.g. clearing what is saved); refresh: run after turning on, for controls that also depend
    ; on another check box on the page
    static EnableWith(toggle, controls, from, keep := [], refresh := "") {
        kept := Map()
        for ctrl in keep
            kept[ctrl.Hwnd] := true
        dependent := []
        Loop controls.Length - from + 1
            if !kept.Has(controls[from + A_Index - 1].Hwnd)
                dependent.Push(controls[from + A_Index - 1])
        apply := (*) => (PrefsForm._EnableAll(dependent, toggle.Value), (toggle.Value && IsObject(refresh)) ? refresh() : 0)
        toggle.OnEvent("Click", apply)
        apply()
        return apply
    }

    static _EnableAll(controls, on) {
        for ctrl in controls
            ctrl.Enabled := on ? true : false
    }

    ; Check boxes on several pages for one setting: clicking one sets the others (pages are built when first shown, so a later one
    ; starts from the value clicked so far, not from the saved settings); each is bound to the path, all with the same value
    static LinkCheck(path, ctrl, onChange := "") {
        if !PrefsForm.Links.Has(path)
            PrefsForm.Links[path] := {Value: ctrl.Value, Controls: []}
        link := PrefsForm.Links[path]
        ctrl.Value := link.Value
        link.Controls.Push({Ctrl: ctrl, OnChange: onChange})
        ctrl.OnEvent("Click", (clicked, *) => PrefsForm._LinkClicked(link, clicked))
    }

    static _LinkClicked(link, clicked) {
        link.Value := clicked.Value
        for entry in link.Controls {
            if (entry.Ctrl != clicked)
                entry.Ctrl.Value := link.Value                              ; also the hidden first build of a page built again (wider labels): harmless
        }
        for entry in link.Controls
            if IsObject(entry.OnChange)
                entry.OnChange.Call()
    }

    ; A label directly followed by an input box (for pages arranged in sections, without the left column): "Search history entries [30]".
    ; indent: a sub-option of the check box above, the label aligned with that check box's text
    static InlineField(path, labelKey, size, kind := "text", indent := false) {
        x := PrefsForm.InputX() + (indent ? PrefsForm.CheckIndent : 0)
        PrefsForm._y += 3
        label := PrefsForm.Add("Text", "x" x, I18n.T(labelKey))
        PrefsForm._y -= 3
        label.GetPos(, , &labelW)
        value := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        ctrl := PrefsForm.Add("Edit", "x" (x + labelW + 8) " w" PrefsForm.Width(size) " r1 -Multi" (kind = "number" ? " Number" : ""), value)
        if (kind = "number")
            PrefsForm.Bind(path, () => IsInteger(ctrl.Value) ? Integer(ctrl.Value) : 0)
        else
            PrefsForm.Bind(path, () => ctrl.Value)
        PrefsForm.Below(PrefsForm.HasDesc(labelKey) ? 3 : 8, label, ctrl)
        PrefsForm.Desc(labelKey, x)
        return ctrl
    }

    ; Aligns the left edges of several controls (the input boxes of InlineField rows) to the rightmost one
    static AlignLeft(controls*) {
        left := 0
        for ctrl in controls {
            ctrl.GetPos(&x)
            left := Max(left, x)
        }
        for ctrl in controls {
            ctrl.GetPos(&x)
            if (x < left)
                ctrl.Move(left)
        }
    }

    ; kind: text / number / file / folder; size: "S" / "M" / "L" (see Width)
    static Field(path, labelKey, size, kind := "text") {
        label := PrefsForm.Label(labelKey)
        if (kind = "hotkey")
            return PrefsForm.BelowInput(labelKey, label, PrefsForm.HotkeyField(PrefsForm.InputX(), path, IsInteger(size) ? size : 0))
        value := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        browseKind := (kind = "file" || kind = "folder")
        ctrl := PrefsForm.Add("Edit", "x" PrefsForm.InputX() " w" PrefsForm.Width(size, browseKind) " r1 -Multi" (kind = "number" ? " Number" : ""), value)
        if browseKind {
            browse := PrefsForm.Add("Button", "x+4 yp-1 w30", I18n.T("Prefs.Browse"))
            browseFn := ItemEditor._Browser(ctrl, kind, PreferencesWindow.Gui)
            browse.OnEvent("Click", (p*) => (browseFn(p*), PreferencesWindow.MarkDirty()))
        }
        if (kind = "number")
            PrefsForm.Bind(path, () => IsInteger(ctrl.Value) ? Integer(ctrl.Value) : 0)
        else
            PrefsForm.Bind(path, () => ctrl.Value)
        PrefsForm.BelowInput(labelKey, label, ctrl)
        return ctrl
    }

    ; After a label + input box row: a description goes right below the box (on a page in sections below the label, as on the
    ; Search Window page: the whole width, fewer lines)
    static BelowInput(labelKey, controls*) {
        hasDesc := PrefsForm.HasDesc(labelKey)
        PrefsForm.Below(hasDesc ? 3 : 8, controls*)
        PrefsForm.Desc(labelKey, PrefsForm.Sectioned ? PrefsForm.LabelX() : PrefsForm.InputX())
    }

    static Choice(path, labelKey, values, labels, size := "M") {
        label := PrefsForm.Label(labelKey)
        ctrl := PrefsForm.DropDown(PrefsForm.InputX(), path, values, labels, size)
        PrefsForm.BelowInput(labelKey, label, ctrl)
        return ctrl
    }

    ; A drop-down bound to path. The option matching the default value is marked "(default)",
    ; and the box widens (up to the right edge of the page) when an option would be cut off. Another value, written in ALTRun.json,
    ; is one more option: shown as the first one it would become that when Preferences is saved
    static DropDown(x, path, values, labels, size) {
        static defaults := AppSettings.Defaults()
        default := PreferencesWindow.GetPath(defaults, path), current := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        chosen := 0
        for index, value in values
            if (value = current)
                chosen := index
        if (!chosen && !IsObject(current) && current != "")
            values := values.Clone(), labels := labels.Clone(), values.Push(current), labels.Push(current ""), chosen := values.Length
        marked := []
        for index, label in labels
            marked.Push(values[index] = default ? I18n.T("Prefs.DefaultChoice", label) : label)
        ctrl := PrefsForm.Add("DropDownList", "x" x " w" PrefsForm.Width(size), marked)
        width := Min(PrefsForm.ChoiceWidth(ctrl), PrefsForm.ContentX + PrefsForm.ContentW - x)
        if (width > PrefsForm.Width(size))
            ctrl.Move(, , width)
        ctrl.Value := Max(chosen, 1)
        PrefsForm.Bind(path, () => values[ctrl.Value])
        return ctrl
    }

    ; A drop-down that also takes typed text (e.g. the terminal: a listed shell, or a program path with arguments, #688):
    ; a listed label saves its value, anything else is saved as typed; empty = the default
    static Combo(x, path, values, labels, size) {
        static defaults := AppSettings.Defaults()
        default := PreferencesWindow.GetPath(defaults, path)
        marked := []
        for index, label in labels
            marked.Push(values[index] = default ? I18n.T("Prefs.DefaultChoice", label) : label)
        current := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        ctrl := PrefsForm.Add("ComboBox", "x" x " w" PrefsForm.Width(size), marked)
        ctrl.Text := current
        for index, value in values
            if (value = current)
                ctrl.Choose(index)
        PrefsForm.Bind(path, () => PrefsForm.ComboValue(ctrl.Text, values, marked, default))
        return ctrl
    }

    ; A drop-down that takes typed text: its text without the selection. Resizing it (or setting its text) selects the whole text, and
    ; Windows shows that highlighted even while another control has the focus
    static Unselect(ctrl) {
        if (ctrl.Type = "ComboBox")
            SendMessage(0x142, 0, 0xFFFF, ctrl)                             ; CB_SETEDITSEL, start -1: no selection
    }

    static ComboValue(text, values, labels, default) {
        text := Trim(text)
        if (text = "")
            return default
        for index, label in labels
            if (text = label)
                return values[index]
        return text
    }

    ; The same for drop-downs not made yet: the widest any of these options needs, marked "(default)" or not; hwnd: a control of the page
    static OptionsWidth(hwnd, options) {
        width := 0
        for text in options
            width := Max(width, Ceil(Win.TextExtent(hwnd, I18n.T("Prefs.DefaultChoice", text)) * 96 / A_ScreenDPI) + 32)
        return width
    }

    ; Width a drop-down needs to show its longest option in full
    static ChoiceWidth(ctrl) {
        width := 0
        for text in ControlGetItems(ctrl)
            width := Max(width, Ceil(Win.TextExtent(ctrl.Hwnd, text) * 96 / A_ScreenDPI) + 32)   ; plus the arrow button and border
        return width
    }

    ; A list with one item per line, shown as a read-only summary + "Edit...", which opens it in a roomy window of its own
    ; (ItemEditor.EditLines, with the longer "<labelKey>.Help" text): the page stays short and long lines are easy to read.
    ; The setting at path is an array. options (all optional):
    ;   Summary:    (lines) => the text shown on the page (default: the items joined with commas; the box cuts off what doesn't fit)
    ;   Parse:      (lines) => the items to keep, after the window's OK (e.g. file types: also split at commas, out of habit)
    static LinesButton(path, labelKey, options := "") {
        label := PrefsForm.Label(labelKey)
        value := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        state := {Lines: (value is Array) ? value.Clone() : []}
        summarize := (IsObject(options) && options.HasOwnProp("Summary")) ? options.Summary : (lines) => TextTools.JoinList(lines)
        parse := (IsObject(options) && options.HasOwnProp("Parse")) ? options.Parse : (lines) => lines
        check := (IsObject(options) && options.HasOwnProp("Check")) ? options.Check : ""
        pick := (IsObject(options) && options.HasOwnProp("Pick")) ? options.Pick : ""      ; "wintitle" / "exe": windows can be picked (WindowPicker)
        x := PrefsForm.InputX(), buttonX := x + PrefsForm.InputW() - PrefsForm.WidthS
        box := PrefsForm.Add("Edit", "x" x " w" (buttonX - 8 - x) " r1 -Multi ReadOnly", summarize(state.Lines))
        box.GetPos(, , , &boxH)
        button := PrefsForm.Add("Button", "x" buttonX " yp-1 w" PrefsForm.WidthS " h" (boxH + 2), I18n.T("Prefs.EditList"))
        button.OnEvent("Click", (*) => PrefsForm.EditLines(labelKey, state, box, summarize, parse, check, pick))
        PrefsForm.Bind(path, () => state.Lines)
        PrefsForm.BelowInput(labelKey, label, box, button)
    }

    ; check: optional, (lines) => [problem...]: on OK the problems are listed, and "No" goes back to the window with the lines as typed
    static EditLines(labelKey, state, box, summarize, parse := (lines) => lines, check := "", pick := "") {
        help := I18n.Strings.Has(labelKey ".Help") ? I18n.T(labelKey ".Help") : I18n.T(labelKey ".Desc")
        lines := state.Lines
        loop {
            edited := ItemEditor.EditLines(PreferencesWindow.Gui, I18n.T(labelKey), help, lines, false, pick)
            if !(edited is Array)
                return
            edited := parse(edited)
            if !HasMethod(check) || !(problems := check.Call(edited)).Length
                break
            list := ""
            for problem in problems
                list .= "• " problem "`n"
            if (MsgBox(I18n.T("Prefs.LinesProblems", list), I18n.T(labelKey), "YesNo Icon! Default2 Owner" PreferencesWindow.Gui.Hwnd) = "Yes")
                break
            lines := edited
        }
        if (TextTools.Join(edited) == TextTools.Join(state.Lines))
            return
        state.Lines := edited, box.Value := summarize(edited)
        PreferencesWindow.MarkDirty()
    }

    ; One line of text too long for its box (a regular expression, Everything's filter): a read-only box like LinesButton's, and Edit...
    ; beside it opens the whole text wrapped in a big box (ItemEditor.EditLines); the setting stays one line of text
    static TextButton(path, labelKey) {
        label := PrefsForm.Label(labelKey)
        x := PrefsForm.InputX(), buttonX := x + PrefsForm.InputW() - PrefsForm.WidthS
        box := PrefsForm.Add("Edit", "x" x " w" (buttonX - 8 - x) " r1 -Multi ReadOnly", PreferencesWindow.GetPath(PreferencesWindow.Working, path))
        box.GetPos(, , , &boxH)
        button := PrefsForm.Add("Button", "x" buttonX " yp-1 w" PrefsForm.WidthS " h" (boxH + 2), I18n.T("Prefs.EditList"))
        button.OnEvent("Click", (*) => PrefsForm.EditText(labelKey, box))
        PrefsForm.Bind(path, () => box.Value)
        PrefsForm.BelowInput(labelKey, label, box, button)
        return box
    }

    static EditText(labelKey, box) {
        help := I18n.Strings.Has(labelKey ".Help") ? I18n.T(labelKey ".Help") : I18n.T(labelKey ".Desc")
        edited := ItemEditor.EditLines(PreferencesWindow.Gui, I18n.T(labelKey), help, box.Value, true)
        if (!IsObject(edited) || edited.Text == box.Value)
            return
        box.Value := edited.Text
        PreferencesWindow.MarkDirty()
    }

    ; numeric: a list of numbers (e.g. bar diameters), stored as numbers rather than text
    static Csv(path, labelKey, size, numeric := false) {
        label := PrefsForm.Label(labelKey)
        value := TextTools.JoinList(PreferencesWindow.GetPath(PreferencesWindow.Working, path))
        ctrl := PrefsForm.Add("Edit", "x" PrefsForm.InputX() " w" PrefsForm.Width(size) " r1 -Multi", value)
        PrefsForm.Bind(path, () => TextTools.SplitList(ctrl.Value, numeric))
        PrefsForm.BelowInput(labelKey, label, ctrl)
    }

    ; The label of a row of buttons, aligned with their text: a group label, or on a page in sections a label like the others there
    static ButtonLabel(labelKey) {
        if PrefsForm.Sectioned
            return PrefsForm.Label(labelKey, 5)
        return PrefsForm.GroupLabel(labelKey, 5)
    }

    ; Button in the control column, one size for all; group: the group label in the left column;
    ; x: elsewhere, e.g. below a check box at its text (a button that only matters while the check box is on)
    static Button(labelKey, fn, group := "", x := 0) {
        if (group != "")
            PrefsForm.ButtonLabel(group)
        x := x ? x : PrefsForm.InputX()
        ctrl := PrefsForm.Add("Button", "x" x " w" PrefsForm.ButtonW " h" PrefsForm.ButtonH, I18n.T(labelKey))
        ctrl.OnEvent("Click", fn)
        PrefsForm.Below(PrefsForm.HasDesc(labelKey) ? 2 : 6, ctrl)
        PrefsForm.Desc(labelKey, x)
        return ctrl
    }

    ; A button lined up with an input box (x and width, Decisions 12-16), wider if its text needs it; then it ends at the right edge at most
    static AlignButton(button, x, w) {
        w := Max(w, PrefsForm.ButtonTextW(button))
        button.Move(Min(x, PrefsForm.ContentX + PrefsForm.ContentW - w), , w)
    }

    ; The width a button's text needs (with its padding), in the page's units
    static ButtonTextW(button) => Ceil(Win.TextExtent(button.Hwnd, button.Text) * 96 / A_ScreenDPI) + 16

    ; A button from x to the right edge of the content (Rebuild index on Applications and Search Sources, maintainer 12-16)
    static ButtonToEdge(button, x) {
        right := PrefsForm.ContentX + PrefsForm.ContentW
        x := Min(x, right - PrefsForm.ButtonTextW(button))                  ; its text always fits
        button.Move(x, , right - x)
    }

    ; Where the right box of Pair goes after a left box of width firstW and the right label rightKey (measured with the font of the
    ; control hwnd): for a button lined up with the right column of another page (Applications' Rebuild Index with Search Sources')
    static PairSecondX(firstW, rightKey, hwnd) => PrefsForm.InputX() + firstW + 18 + Ceil(Win.TextExtent(hwnd, I18n.T(rightKey)) * 96 / A_ScreenDPI) + 8

    ; Several buttons side by side: specs = [labelKey, fn], ...; the description is the first button's "<labelKey>.Desc"
    static Buttons(group, specs*) => PrefsForm._ButtonRow(group, specs.Length, specs)

    ; Buttons side by side, each width wide (wider if its text needs it), from the left: not the whole row (Scripts, maintainer 12-16)
    static ShortButtons(width, group, specs*) => PrefsForm._ButtonRow(group, specs.Length, specs, width)

    ; Rows of buttons in a grid of columns, from the left: a row with fewer buttons leaves the last columns empty (Advanced page, Decisions 12-16)
    static ColumnButtons(columns, specs*) => PrefsForm._ButtonRow("", columns, specs)

    static ColumnW(columns) => (PrefsForm.InputW() - 10 * (columns - 1)) // columns

    static _ButtonRow(group, columns, specs, width := 0) {
        if (group != "")
            PrefsForm.ButtonLabel(group)
        x := PrefsForm.InputX(), controls := []
        buttonW := width ? width : PrefsForm.ColumnW(columns)               ; columns = buttons: the row filled, it ends at the right edge of the content
        for spec in specs {
            ctrl := PrefsForm.Add("Button", "x" x " w" buttonW " h" PrefsForm.ButtonH, I18n.T(spec[1]))
            ctrl.OnEvent("Click", spec[2])
            if width
                ctrl.Move(, , w := Max(width, PrefsForm.ButtonTextW(ctrl)))
            controls.Push(ctrl)
            x += (width ? w : buttonW) + 10
        }
        PrefsForm.Below(PrefsForm.HasDesc(specs[1][1]) ? 2 : 6, controls*)
        PrefsForm.Desc(specs[1][1], PrefsForm.InputX())
    }

    ; Two settings on one row: the left one's label in the left column, the right one's label right after the left input box.
    ; left / right = [path, labelKey, size, kind := "text", values, labels] (kind: text / number / csv / choice / combo)
    ; the description is the left one's "<labelKey>.Desc"
    static Pair(left, right) {
        label := PrefsForm.Label(left[2])
        first := PrefsForm.Input(PrefsForm.InputX(), left*)
        first.GetPos(&x, , &w)
        sameAsFirstRow := PrefsForm._pairX && left[3] = PrefsForm._pairSizes[1] && right[3] = PrefsForm._pairSizes[2]
        if sameAsFirstRow {                                                 ; the same kind of input box as the first row of the page: the same width, right side aligned to the same column
            w := PrefsForm._pairFirstW
            first.Move(, , w)
        }
        PrefsForm._y += 3
        label2 := PrefsForm.Add("Text", "x" (x + w + 18), I18n.T(right[2]))
        PrefsForm._y -= 3
        label2.GetPos(&x2, , &w2)
        ; With a widened left column the control column is narrower: if it doesn't fit, shorten the left input box (down to "S"); with the same kind of box on both sides shorten both, keeping them equal
        secondW := sameAsFirstRow ? PrefsForm._pairSecondW : 0
        overflow := x2 + w2 + 8 + (secondW ? secondW : PrefsForm.Width(right[3])) - (PrefsForm.ContentX + PrefsForm.ContentW)
        if (!sameAsFirstRow && overflow > 0 && left[3] = right[3] && w > PrefsForm.WidthS) {
            w := Max(PrefsForm.WidthS, (PrefsForm.ContentX + PrefsForm.ContentW - x - 18 - w2 - 8) // 2)
            first.Move(, , w)
            label2.Move(x + w + 18)
            label2.GetPos(&x2)
            secondW := w, overflow := x2 + w2 + 8 + w - (PrefsForm.ContentX + PrefsForm.ContentW)
        }
        if (overflow > 0 && w > PrefsForm.WidthS) {
            shrink := Min(overflow, w - PrefsForm.WidthS)
            w -= shrink, overflow -= shrink
            first.Move(, , w)
            label2.Move(x + w + 18)
            label2.GetPos(&x2)
        }
        if (overflow > 0) {                                                 ; still doesn't fit: the right one moves to the next row
            first.GetPos(, &firstY, , &firstH)
            PrefsForm._y := firstY + firstH + 6
            label2.Move(PrefsForm.InputX(), PrefsForm._y + 3)
            label2.GetPos(&x2)
        }
        secondX := x2 + w2 + 8
        ; Paired settings on several rows of a page, with the left boxes as wide or narrower: the right boxes align with the first row's right box (labels right-aligned against the boxes)
        if (overflow <= 0) {
            target := PrefsForm._pairX
            if !target
                PrefsForm._pairX := secondX, PrefsForm._pairFirstW := w, PrefsForm._pairSizes := [left[3], right[3]]
                , PrefsForm._pairSecondW := secondW ? secondW : PrefsForm.Width(right[3])
            else if (w <= PrefsForm._pairFirstW && target >= secondX && target + (secondW ? secondW : PrefsForm.Width(right[3])) <= PrefsForm.ContentX + PrefsForm.ContentW) {
                label2.Move(target - 8 - w2)
                secondX := target
            }
        }
        second := PrefsForm.Input(secondX, right*)
        if secondW
            second.Move(, , secondW)
        PrefsForm.BelowInput(left[2], label, first, label2, second)
        return {First: first, Label2: label2, Second: second}
    }

    ; A page with many short settings, in columns: boxes = the width of each column's boxes; keys: for each column, all the labels in it. The
    ; labels of a column are as wide as its longest one in this language, those of the first one get what is left; when that is too little,
    ; the boxes after the first column become narrower. The last column ends at the right edge of the page
    static _columns := ""
    ; The first title takes at most FirstTitleMax and the 8 before its box, for more room in the other columns; a longer one
    ; ("Middle click", 64) ends 4 before its box
    static FirstTitleMax := 60
    static Columns(boxes, keys*) {
        hwnd := PrefsForm._current.Controls[PrefsForm._current.Controls.Length].Hwnd, gap := 14, labels := [], left := PrefsForm.ContentX + PrefsForm.ContentW - PrefsForm.LabelX() - gap * (keys.Length - 1)
        for column in keys {
            width := 0
            for key in column
                width := Max(width, Ceil(Win.TextExtent(hwnd, I18n.T(key)) * 96 / A_ScreenDPI) + 8)
            if (A_Index = 1)
                width := Max(Min(width, PrefsForm.FirstTitleMax + 8), width - 4)
            labels.Push(width), left -= width + boxes[A_Index]
        }
        boxes := boxes.Clone(), wider := Max(left, 0) // (keys.Length - 1)  ; room left over: for the boxes after the first column
        Loop keys.Length - 1
            boxes[A_Index + 1] += wider
        labels[keys.Length] += Max(left, 0) - wider * (keys.Length - 1)     ; (the odd pixel: not to the first title)
        narrower := Ceil(Max(-left, 0) / (keys.Length - 1)), x := PrefsForm.ContentX + PrefsForm.ContentW, PrefsForm._columns := []
        Loop keys.Length {                                                  ; from the right
            column := keys.Length + 1 - A_Index, boxes[column] -= (column > 1) ? narrower : 0, x -= boxes[column]
            PrefsForm._columns.InsertAt(1, {Label: (column = 1) ? PrefsForm.LabelX() : x - labels[column], Box: x, W: boxes[column]}), x -= labels[column] + gap
        }
    }

    ; A row of them: cells = [column, path, labelKey, kind := "text", values, labels] (kind as in Input), or [column, to, path...]: up to the
    ; end of column to. A drop-down that needs more room (another language) takes it from the cell after it, the last one from the cell before it. Returns the boxes
    static Cells(cells*) {
        controls := [], boxes := [], end := 0
        for cell in cells {
            cell := cell.Clone(), from := PrefsForm._columns[cell.RemoveAt(1)], to := IsInteger(cell[1]) ? PrefsForm._columns[cell.RemoveAt(1)] : from
            push := Max(end + 10 - from.Label, 0), PrefsForm._y += 3
            controls.Push(label := PrefsForm.Add("Text", "x" (from.Label + push), I18n.T(cell[2])))
            PrefsForm._y -= 3
            boxes.Push(box := PrefsForm.Input(from.Box + push, cell[1], cell[2], to.Box + to.W - from.Box - push, SubArray(cell, 3)*)), controls.Push(box), PrefsForm.Tip(cell[2], [label, box], box)
            box.GetPos(&x, , &w), end := x + w
            if (box.Type = "DDL" && boxes.Length > 1 && (short := PrefsForm.ChoiceWidth(box) - w) > 0)
                box.Move(x - short, , w + short), controls[controls.Length - 1].Move(from.Label + push - short), boxes[boxes.Length - 1].GetPos(, , &before), boxes[boxes.Length - 1].Move(, , before - short)
        }
        PrefsForm.Below(8, controls*)
        return boxes
        SubArray(list, start) {
            rest := []
            Loop Max(list.Length - start + 1, 0)
                rest.Push(list[start + A_Index - 1])
            return rest
        }
    }

    ; Check boxes on a row, one at the start of each column; each [path, labelKey]
    static CellChecks(checks*) {
        top := PrefsForm._y, below := top, row := PrefsForm._columns, boxes := []
        for check in checks {
            x := row[A_Index].Label, end := (A_Index < row.Length) ? row[A_Index + 1].Label - 8 : PrefsForm.ContentX + PrefsForm.ContentW
            PrefsForm._y := top, boxes.Push(PrefsForm.Check(check[1], check[2], x, , , end - x)), below := Max(below, PrefsForm._y), PrefsForm.Tip(check[2], [boxes[A_Index]], boxes[A_Index])
        }
        PrefsForm._y := below
        return boxes
    }

    ; Where files go, on a page in Columns: an editable list of typical places, written with environment variables so one setting works on
    ; every PC (as the data folder dialog, PrefsToolPages.DataFolderPresets), and a button to choose a folder. On hover the folder on this PC;
    ; column: the one it starts in; red when this PC doesn't have the variable. places: the first one is the default, saved as ""
    static PlaceRow(setting, labelKey, places, column := 1) {
        current := PreferencesWindow.GetPath(PreferencesWindow.Working, setting), at := PrefsForm._columns[column], right := PrefsForm.ContentX + PrefsForm.ContentW
        PrefsForm._y += 3, label := PrefsForm.Add("Text", "x" at.Label, I18n.T(labelKey)), PrefsForm._y -= 3
        box := PrefsForm.Add("ComboBox", "x" at.Box " w" (right - 30 - at.Box), places), box.Text := (current = "") ? places[1] : current
        button := PrefsForm.Add("Button", "x" (right - 26) " yp-1 w26", I18n.T("Prefs.Browse"))
        SendMessage(0x160, Round(PrefsForm.ChoiceWidth(box) * A_ScreenDPI / 96), 0, box)   ; CB_SETDROPPEDWIDTH: the list shows each place in full
        tip := InfoTip.Add([label, box], box, I18n.T(labelKey), "")
        read := () => (box.Text = "" || PrefsForm.SamePlace(box.Text, places[1])) ? "" : Trim(box.Text)
        show() {
            if !DllCall("IsWindow", "Ptr", tip.Box)                         ; the timer can come after Preferences was closed
                return
            missing := Path.MissingEnv(box.Text), box.SetFont(missing != "" ? "cC42B1C" : "cDefault")
            InfoTip.SetText(tip, missing != "" ? I18n.T("Prefs.DataFolderMissing", "%" missing "%") : I18n.T("Prefs.DataFolderHere", Path.Full(read() = "" ? places[1] : read())))
        }
        choose(*) {
            PreferencesWindow.Gui.Opt("+OwnDialogs"), start := (Path.MissingEnv(box.Text) = "") ? Path.Full(box.Text = "" ? places[1] : box.Text) : ""
            if ((folder := DirSelect("*" start, 3)) != "")
                box.Text := folder, show(), PreferencesWindow.MarkDirty()
        }
        box.OnEvent("Change", (*) => SetTimer(show, -1)), button.OnEvent("Click", choose), show()   ; (picked from the list: its text changes after the event)
        PrefsForm.Bind(setting, read), PrefsForm.Below(8, label, box, button)
    }
    static SamePlace(a, b) => Trim(a) = b || Path.MissingEnv(a) = "" && Path.Full(a) = Path.Full(b)

    ; Rows from Pair whose right boxes should start at the same x even when a later row's right label is wider:
    ; move the right label and box of the other rows to the rightmost one
    static AlignPairRows(rows*) {
        target := 0
        for row in rows
            row.Second.GetPos(&x), target := Max(target, x)
        for row in rows {
            row.Second.GetPos(&x), row.Label2.GetPos(&labelX)
            row.Second.Move(target), row.Label2.Move(labelX + target - x)
        }
    }

    ; A unit right after an input box, on its row (e.g. "Max length [100000] characters")
    static Unit(ctrl, textKey) {
        ctrl.GetPos(&x, &y, &w)
        saved := PrefsForm._y, PrefsForm._y := y + 3                       ; like a label, aligned with the box's text
        unit := PrefsForm.Add("Text", "x" (x + w + 6), I18n.T(textKey))
        PrefsForm._y := saved
        return unit
    }

    ; A single input control (without a label) bound to path; kind as in Pair
    static Input(x, path, labelKey, size, kind := "text", values := "", labels := "") {
        current := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        if (kind = "hotkey")
            return PrefsForm.HotkeyField(x, path, IsInteger(size) ? size : 0)
        if (kind = "choice")
            return PrefsForm.DropDown(x, path, values, labels, size)
        if (kind = "combo")
            return PrefsForm.Combo(x, path, values, labels, size)
        text := (kind = "csv" || kind = "numbers") ? TextTools.JoinList(current) : current
        ctrl := PrefsForm.Add("Edit", "x" x " w" PrefsForm.Width(size) " r1 -Multi" (kind = "number" ? " Number" : ""), text)
        switch kind {
            case "number": PrefsForm.Bind(path, () => IsInteger(ctrl.Value) ? Integer(ctrl.Value) : 0)
            case "csv":    PrefsForm.Bind(path, () => TextTools.SplitList(ctrl.Value))
            case "numbers": PrefsForm.Bind(path, () => TextTools.SplitList(ctrl.Value, true))   ; a list of numbers (bar sizes), saved as numbers
            default:       PrefsForm.Bind(path, () => ctrl.Value)
        }
        return ctrl
    }

    ; The hotkey recording box: not through Add (the program changing its text isn't a change); marked as changed only when a new hotkey is recorded
    static HotkeyField(x, path, width := 0) {
        ctrl := HotkeyBox.Add(PreferencesWindow.Gui, "x" x " y" PrefsForm._y " w" (width ? width : PrefsForm.WidthK) " Hidden"
            , PreferencesWindow.GetPath(PreferencesWindow.Working, path), false, () => PreferencesWindow.MarkDirty())
        PrefsForm._current.Controls.Push(ctrl)
        PrefsForm.Bind(path, () => HotkeyBox.Value(ctrl))
        return ctrl
    }

    ; A button on the same row as the short input box ("S") above (e.g. "Subfolder depth [4]  [Rebuild file index]")
    ; "label [input box]" right of a check box on the same row: the box starts at x, the label just before it, centered vertically
    ; with the check box; labelX: where the label starts, for what is left of it
    static SideField(rowY, x, path, labelKey, size := "S", &labelX := 0) {
        label := PrefsForm.Add("Text", "x" x " y" (rowY + 1), I18n.T(labelKey))
        label.GetPos(, , &labelW)
        labelX := x - 8 - labelW, label.Move(labelX)
        ctrl := PrefsForm.Input(x, path, labelKey, size)
        ctrl.Move(, rowY - 3)
        return ctrl
    }

    ; A number box (width "S", or size) and a button at the right edge of the row (e.g. "Subfolder depth" + "Rebuild index"), with the gray description (of labelKey) below both
    static FieldButton(path, labelKey, buttonKey, fn, size := "S", &button := "") {
        label := PrefsForm.Label(labelKey)
        rowY := PrefsForm._y
        ctrl := PrefsForm.Add("Edit", "x" PrefsForm.InputX() " w" PrefsForm.Width(size) " r1 -Multi Number", PreferencesWindow.GetPath(PreferencesWindow.Working, path))
        PrefsForm.Bind(path, () => IsInteger(ctrl.Value) ? Integer(ctrl.Value) : 0)
        button := PrefsForm.Add("Button", "x" (PrefsForm.ContentX + PrefsForm.ContentW - PrefsForm.ButtonW) " y" (rowY - 2) " w" PrefsForm.ButtonW " h" PrefsForm.ButtonH, I18n.T(buttonKey))
        button.OnEvent("Click", fn)
        PrefsForm.BelowInput(labelKey, label, ctrl, button)
        return ctrl
    }

    ; List page: a ListView shows the array at path; Add / Edit / Delete use ItemEditor (fields), or an editor of the page's own
    ; (fields = (owner, title, item, original) => the edited item or "")
    ; Returns the list object: {Items, Insert, Append, Edit, Reload, Redraw, Selected, View, Move, Shown, Changed}; its functions are properties, called with .Call
    ; check: optional, (item, roots) => "OK" / "Missing" / "Unavailable" / "Skipped".
    ; When given there is a "Check paths" command, with the results in a "Status" column (the items themselves have no such key)
    ; The filter box right of the buttons: only items containing all the typed words (searched in every column's text, case-insensitive).
    ; withFilter: false leaves it out, for a short list whose own buttons need the row (Folder Sync)
    ; examples: optional {Label, Keys: (item) => [...], After: () => ""}: a button that adds the default items (AppSettings.Defaults() at path) missing from the list;
    ; After (optional) runs next, e.g. to add what belongs with them elsewhere, and returns a line for the message ("" = nothing more).
    ; Keys gives the texts that identify an item (compared case-insensitively); a default sharing any of them with an item in the list is skipped
    ; menuActions: optional, the page's own commands [{Label, Click: (list, button) => ...}] for the "More" menu (not "menu":
    ; names are case-insensitive, and a parameter named menu hides the Menu class, so the right-click menu failed).
    ; Check paths, menuActions and examples share one button: shown as it is when there is just one of them, else a "More" drop-down button (MenuButton)
    ; options: optional {RowColor, DeletePrompt, AfterDelete, Hint, Duplicate}, each a function of the item:
    ;   RowColor: the row's text color as a COLORREF (0xBBGGRR), "" = the normal color (drawn with NM_CUSTOMDRAW)
    ;   Hint: a short text for the Status column, shown at once (no check needed) unless a check found the path missing / offline
    ;   DeletePrompt: the question before deleting it ("" = "Delete '<first column>'?"); AfterDelete: called once it is removed
    ;   DeleteNote: (items) => a line added to the question when several are deleted at once ("" = none)
    ;   Duplicate: (item, items) => a copy to prefill the edit dialog with; given, the right-click menu has "Duplicate..." (#695)
    ;   Changed: () => ..., called after the list is shown again (an item added, edited, deleted, moved, imported; also filtering)
    static List(path, height, columns, fields, newItem, check := "", buttons := "", withFilter := true, examples := "", menuActions := "", options := "") {
        items := PreferencesWindow.GetPath(PreferencesWindow.Working, path)
        headers := []
        for column in columns
            headers.Push(I18n.T(column[1]))
        listView := PrefsForm.Add("ListView", "w" PrefsForm.ContentW " h" (height - 40) " NoSort Grid", headers)   ; several rows can be selected (Ctrl / Shift, Ctrl+A), to delete them at once (#907)
        for index, column in columns
            listView.ModifyCol(index, column[3])
        pageName := PrefsForm._current.Name
        statuses := Map()                                                   ; ObjPtr(item) -> check result, only after checking
        shown := []                                                         ; which item in items each row shows (filtering shows only some)
        filterBox := ""

        Refresh(selectRow := 0) {
            listView.Opt("-Redraw")
            listView.Delete()
            shown.Length := 0
            filter := IsObject(filterBox) ? filterBox.Value : ""
            for index, item in items {
                cells := []
                for column in columns
                    cells.Push((column[2] = "Status") ? StatusText(item)
                        : (column.Length >= 4) ? column[4].Call(item is Map && item.Has(column[2]) ? item[column[2]] : "")   ; the column's own text, e.g. a delay as "5 min"
                        : PrefsForm.Cell(item, column[2]))
                if !PrefsForm.FilterMatch(filter, cells)
                    continue
                listView.Add("", cells*)
                shown.Push(index)
            }
            if (selectRow && shown.Length)
                listView.Modify(Min(selectRow, shown.Length), "Select Focus Vis")
            listView.Opt("+Redraw")
            PrefsForm.FitColumns(listView)
            if Option("Changed")                                            ; the page's controls that show the items (Web Search: the fallback list)
                options.Changed.Call()
        }
        RowOf(index) {                                                      ; The row showing item index of items, 0 if not shown
            for row, shownIndex in shown
                if (shownIndex = index)
                    return row
            return 0
        }
        StatusText(item) {                                                  ; a path problem of the last check first, then the Hint (shown without checking)
            key := ObjPtr(item)
            status := statuses.Has(key) ? statuses[key] : ""
            if (Option("Hint") && status != "Missing" && status != "Unavailable" && (hint := options.Hint.Call(item)) != "")
                return hint
            return (status != "") ? I18n.T("Prefs.Status." status) : ""
        }
        Recheck(item) {                                                     ; after a check, added / changed items are checked right away too
            if statuses.Count
                statuses[ObjPtr(item)] := check(item, Map())
        }
        AddItem(*) => Insert(newItem())
        DuplicateItem() => IsObject(selected := SelectedItem()) ? Insert(options.Duplicate.Call(selected, items)) : ""   ; saved as a new item only on OK
        EditWith(item, original := "") {                                    ; fields: the editor's fields, or an editor of its own: (owner, title, item, original) => edited / ""
            if (fields is Array)
                return ItemEditor.Edit(PreferencesWindow.Gui, pageName, fields, item)
            return fields.Call(PreferencesWindow.Gui, pageName, item, original)
        }
        SelectedItem() {                                                    ; the item of the selected row, "" when none or several are selected
            return (listView.GetCount("S") = 1) ? items[shown[listView.GetNext()]] : ""
        }
        SelectedRows() {                                                    ; the selected rows, top to bottom
            rows := [], row := 0
            while (row := listView.GetNext(row))
                rows.Push(row)
            return rows
        }
        Insert(item) {                                                      ; Opens the edit dialog (item = the prefilled content) and adds the result to the list on OK
            edited := EditWith(item)
            if IsObject(edited)
                Append(edited)
        }
        Append(item) {
            items.Push(item)
            PreferencesWindow.MarkDirty(true)
            Recheck(item)
            if IsObject(filterBox)
                filterBox.Value := ""                                       ; clear the filter so the new item is surely visible
            Refresh(items.Length)
        }
        EditExisting(item) {                                                ; Selects this item in the list and opens the edit dialog
            for index, existing in items {
                if (existing = item) {
                    if IsObject(filterBox)
                        filterBox.Value := ""
                    Refresh(index)
                    return EditItem()
                }
            }
        }
        EditItem(*) {
            if (listView.GetCount("S") != 1)                                ; none, or several: which one to edit isn't clear
                return
            row := listView.GetNext()
            index := shown[row]
            edited := EditWith(ItemEditor.WithDefaults(items[index], newItem()), items[index])
            if IsObject(edited) {
                if statuses.Has(ObjPtr(items[index]))
                    statuses.Delete(ObjPtr(items[index]))
                items[index] := edited
                PreferencesWindow.MarkDirty()
                Recheck(edited)
                Refresh(row)
            }
        }
        CheckItems(button, *) {
            button.Enabled := false
            statuses.Clear()
            roots := Map()
            counts := Map("OK", 0, "Missing", 0, "Unavailable", 0, "Skipped", 0)
            firstProblem := 0
            for index, item in items {
                result := check(item, roots)
                statuses[ObjPtr(item)] := result
                counts[result] += 1
                if (!firstProblem && (result = "Missing" || result = "Unavailable"))
                    firstProblem := index
            }
            Refresh(RowOf(firstProblem))
            button.Enabled := true
            if !firstProblem
                message := I18n.T("Prefs.CheckAllOk", counts["OK"])
            else
                message := I18n.T("Prefs.CheckResult", counts["Missing"], counts["Unavailable"])
            if counts["Skipped"]
                message .= "`n`n" I18n.T("Prefs.CheckSkipped", counts["Skipped"])
            MsgBox(message, pageName, (firstProblem ? "Icon!" : "Iconi") " Owner" PreferencesWindow.Gui.Hwnd)
        }
        CheckOne(item) {                                                    ; right-click on a row → Check Paths: just that one, the result in its Status column
            statuses[ObjPtr(item)] := check(item, Map())
            Refresh(listView.GetNext())
        }
        DeleteItem(*) {                                                     ; the selected rows (Delete button / key, right-click), after one question
            rows := SelectedRows()
            if !rows.Length
                return
            picked := [], names := []
            for row in rows
                picked.Push(items[shown[row]]), names.Push(listView.GetText(row, 1))
            if (rows.Length = 1) {
                prompt := Option("DeletePrompt") ? options.DeletePrompt.Call(picked[1]) : ""
                question := (prompt != "") ? prompt : I18n.T("Prefs.ConfirmDelete", names[1])
            } else
                question := PrefsForm.DeleteManyQuestion(names, Option("DeleteNote") ? options.DeleteNote.Call(picked) : "")
            if (MsgBox(question, pageName, "YesNo Icon? Owner" PreferencesWindow.Gui.Hwnd) != "Yes")
                return
            Loop rows.Length                                                ; from the bottom up, so the rows above keep their items' places
                items.RemoveAt(shown[rows[rows.Length - A_Index + 1]])
            if Option("AfterDelete")
                for item in picked
                    options.AfterDelete.Call(item)
            PreferencesWindow.MarkDirty()
            Refresh(rows[1])
        }
        OnListKey(lParam) {                                                 ; LVN_KEYDOWN: Delete deletes the selected rows, Ctrl+A selects all rows shown
            static VK_DELETE := 0x2E
            key := NumGet(lParam, A_PtrSize * 3, "UShort")                  ; NMLVKEYDOWN.wVKey
            if (key = VK_DELETE && !GetKeyState("Ctrl") && !GetKeyState("Alt") && !GetKeyState("Shift"))
                DeleteItem()
            else if (key = Ord("A") && GetKeyState("Ctrl") && !GetKeyState("Alt"))
                listView.Modify(0, "Select")
        }
        ; Move Up / Move Down (right-click menu, Alt+↑ / Alt+↓ in the list; #653): e.g. the order of the commands in the selection's
        ; actions panel. Not while filtered: the row above on screen may not be the item before
        CanMove(delta) {
            row := listView.GetNext()
            return row && listView.GetCount("S") = 1 && !(IsObject(filterBox) && filterBox.Value != "") && shown[row] + delta >= 1 && shown[row] + delta <= items.Length
        }
        MoveItem(delta) {
            if !CanMove(delta)
                return false
            PrefsForm.MoveIndex(items, shown[listView.GetNext()], delta)
            PreferencesWindow.MarkDirty(true)                               ; a change even right after opening
            Refresh(listView.GetNext() + delta)
            return true
        }
        Option(name) => IsObject(options) && options.HasOwnProp(name) && IsObject(options.%name%)
        RowDraw(lParam) {                                                   ; NM_CUSTOMDRAW: RowColor's text color for the rows that have one
            static CDDS_PREPAINT := 0x1, CDDS_ITEMPREPAINT := 0x10001, CDRF_NEWFONT := 0x2, CDRF_NOTIFYITEMDRAW := 0x20
            stage := NumGet(lParam, A_PtrSize * 3, "UInt")
            if (stage = CDDS_PREPAINT)
                return CDRF_NOTIFYITEMDRAW
            if (stage != CDDS_ITEMPREPAINT)
                return 0
            row := NumGet(lParam, (A_PtrSize = 8) ? 56 : 36, "UPtr") + 1    ; NMCUSTOMDRAW.dwItemSpec: the 0-based row
            if (row > shown.Length)
                return 0
            color := options.RowColor.Call(items[shown[row]])
            if (color = "")
                return 0
            NumPut("UInt", color, lParam, (A_PtrSize = 8) ? 80 : 48)        ; NMLVCUSTOMDRAW.clrText
            return CDRF_NEWFONT
        }

        AddExamples(*) {                                                    ; the default items not yet in the list, then how many were added / skipped
            result := PrefsForm.AddMissing(items, PreferencesWindow.GetPath(AppSettings.Defaults(), path), examples.Keys)
            more := examples.HasOwnProp("After") ? examples.After.Call() : ""   ; the page's own follow-up (Selection: the example commands), "" or a line for the message
            if (more != "" && !result.Added)
                Refresh(listView.GetNext())
            if result.Added {
                PreferencesWindow.MarkDirty(true)
                Loop result.Added
                    Recheck(items[items.Length - result.Added + A_Index])
                if IsObject(filterBox)
                    filterBox.Value := ""
                Refresh(items.Length - result.Added + 1)
            }
            MsgBox(I18n.T(result.Added ? "Prefs.ExamplesAdded" : "Prefs.ExamplesNone", result.Added, result.Skipped) (more != "" ? "`n`n" more : ""), pageName, "Iconi Owner" PreferencesWindow.Gui.Hwnd)
        }

        listView.OnEvent("DoubleClick", EditItem)
        ; Right-click (also the Menu key / Shift+F10): the same commands as the buttons below the list. On a row: Edit (the default,
        ; like double-click) and Delete; then Add and the page's own buttons and actions (each given the button it belongs to)
        ShowContextMenu(ctrl, row, isRightClick, x, y) {
            if row {                                                        ; on a row of the selection the selection stays, on another row just that one
                selected := false
                for each in SelectedRows()
                    selected := selected || each = row
                if !selected
                    listView.Modify(0, "-Select"), listView.Modify(row, "Select Focus")
            }
            pageActions := []
            for extra in extraButtons
                pageActions.Push({Label: extra[1].Label, Click: extra[1].Click, Button: extra[2]})
            for action in (actions is Array ? actions : actions.Call())
                pageActions.Push(IsObject(action) ? {Label: action.Label, Click: action.Click, Button: actionButton, Checked: action.HasOwnProp("Checked") && action.Checked
                    , Row: action.HasOwnProp("Row") ? action.Row : ""} : "-")
            popup := Menu()
            for entry in PrefsForm.ListMenuEntries(row > 0, pageActions, {Up: CanMove(-1), Down: CanMove(1)}, Option("Duplicate"), listView.GetCount("S") > 1) {
                if !IsObject(entry) {
                    popup.Add()
                    continue
                }
                popup.Add(entry.Label, ((entry, *) => (entry.Kind = "Edit") ? EditItem() : (entry.Kind = "Delete") ? DeleteItem()
                    : (entry.Kind = "Duplicate") ? DuplicateItem()
                    : (entry.Kind = "Add") ? AddItem() : (entry.Kind = "MoveUp") ? MoveItem(-1) : (entry.Kind = "MoveDown") ? MoveItem(1)
                    : (entry.Kind = "Row") ? (IsObject(selected := SelectedItem()) ? entry.Click.Call(list, selected) : "")   ; the right-clicked row only
                    : entry.Click.Call(list, entry.Button)).Bind(entry))
                if !entry.Enabled
                    popup.Disable(entry.Label)
                if entry.Default
                    popup.Default := entry.Label
                if entry.Checked
                    popup.Check(entry.Label)
            }
            popup.Show(x, y)
        }
        listView.OnEvent("ContextMenu", ShowContextMenu)
        listView.OnNotify(-155, (ctrl, lParam) => OnListKey(lParam))        ; LVN_KEYDOWN
        if Option("RowColor")
            listView.OnNotify(-12, (ctrl, lParam) => RowDraw(lParam))       ; NM_CUSTOMDRAW
        Refresh()
        ReloadList() {                                                      ; after items were changed from outside (import)
            if IsObject(filterBox)
                filterBox.Value := ""
            Refresh()
        }
        RedrawList() => Refresh(listView.GetNext())                          ; the texts again (e.g. a state column), keeping the filter and the selection
        ShownItems() {                                                      ; the items the list shows now (all, or those the filter lets through)
            result := []
            for index in shown
                result.Push(items[index])
            return result
        }
        ItemsChanged(changed) {                                             ; after the page changed these items in place (Custom Commands: their paths)
            if !changed.Length
                return
            PreferencesWindow.MarkDirty(true)
            for item in changed
                Recheck(item)
            Refresh(listView.GetNext())
        }
        list := {Items: items, Insert: Insert, Append: Append, Edit: EditExisting, Reload: ReloadList, Redraw: RedrawList, Selected: SelectedItem, View: listView, Move: MoveItem
            , Shown: ShownItems, Changed: ItemsChanged}
        PrefsForm.WatchMoveKeys(listView.Hwnd, MoveItem)
        PreferencesWindow._lists[path] := list                              ; items added from outside (AddCommands)
        PrefsForm._y += height - 34
        PrefsForm.Add("Button", "w80", I18n.T("Prefs.Add")).OnEvent("Click", AddItem)
        PrefsForm.Add("Button", "x+8 yp w80", I18n.T("Prefs.Edit")).OnEvent("Click", EditItem)
        PrefsForm.Add("Button", "x+8 yp w80", I18n.T("Prefs.Delete")).OnEvent("Click", DeleteItem)
        actions := [], actionButton := "", extraButtons := []               ; Check paths, the page's menu, Add examples: one button, or "More" with a menu
        if IsObject(check)
            actions.Push({Label: I18n.T("Prefs.CheckTargets"), Click: (list, button) => CheckItems(button), Row: (list, item) => CheckOne(item)})
        if IsObject(menuActions)
            actions.Push(menuActions*)
        if IsObject(examples) {
            if actions.Length
                actions.Push("-")
            actions.Push({Label: I18n.T(examples.Label), Click: (*) => AddExamples()})
        }
        if (actions.Length = 1) {                                           ; spaced and sized like Add / Edit / Delete; wider only for a longer text
            action := actions[1]
            actionButton := PrefsForm.Add("Button", "x+8 yp w80", action.Label)
            actionButton.Move(, , Max(80, Win.TextExtent(actionButton.Hwnd, action.Label) + 24))
            actionButton.OnEvent("Click", (button, *) => action.Click.Call(list, button))
        } else if actions.Length {
            PrefsForm.MenuButton(actionButton := PrefsForm.Add("Button", "x+8 yp w80", I18n.T("Prefs.More")), actions, list)
        }
        if IsObject(buttons)                                                ; the page's own buttons: [{Label, Width, Click: (list, button) => ..., Gap}]
            for extra in buttons                                            ; Gap: the space before it (default 8: one row with Add / Edit / Delete)
                extraButtons.Push([extra, PrefsForm.Add("Button", "x+" (extra.HasOwnProp("Gap") ? extra.Gap : 8) " yp w" extra.Width, extra.Label)])
                , extraButtons[-1][2].OnEvent("Click", ((extra, button, *) => extra.Click.Call(list, button)).Bind(extra))
        if withFilter {
            listView.GetPos(&listX, , &listW)
            filterBox := PreferencesWindow.Gui.Add("Edit", "x" (listX + listW - 160) " yp+1 w160 r1 -Multi Hidden")   ; not Add: filtering doesn't change the settings
            PrefsForm._current.Controls.Push(filterBox)
            Win.SetCueBanner(filterBox.Hwnd, I18n.T("Prefs.Filter"))
            filterBox.OnEvent("Change", (*) => Refresh())
        }
        PrefsForm._y += 38
        return list
    }

    ; The right-click menu of a PrefsForm.List: onRow -> Edit (default), Duplicate (with duplicate: the list can copy an item) and Delete
    ; first (with several rows selected only Delete works: it deletes them all; the others are grayed), then Move Up / Move Down (with their keys; grayed where move = {Up, Down} says it can't); then Add; then pageActions
    ; ([{Label, Click, Button[, Checked][, Row]} or "-"]), after a separator.
    ; A page action with Row: (list, item) => ... works on one item: on a row it comes after Move Up / Move Down for that row only (kind Row,
    ; Click = its Row), as right-click menus do, and not again with the page's actions; on no row it is a page action for the whole list
    ; (like the More button). Separators left at the start or end, or twice in a row, are dropped.
    ; Entries: {Kind: Edit / Duplicate / Delete / MoveUp / MoveDown / Row / Add / Page, Label, Default, Checked, Enabled, Click, Button} or "-"
    static ListMenuEntries(onRow, pageActions, move := "", duplicate := false, several := false) {
        entry(kind, label, action := "", enabled := true) => {Kind: kind, Label: label, Default: kind = "Edit", Checked: IsObject(action) && action.HasOwnProp("Checked") && action.Checked
            , Enabled: enabled, Click: IsObject(action) ? action.Click : "", Button: IsObject(action) && action.HasOwnProp("Button") ? action.Button : ""}
        entries := []
        if onRow {
            entries.Push(entry("Edit", I18n.T("Prefs.Edit"), , !several))
            if duplicate
                entries.Push(entry("Duplicate", I18n.T("Prefs.Duplicate"), , !several))
            entries.Push(entry("Delete", I18n.T("Prefs.Delete") "`tDel"), "-")
            if IsObject(move)
                entries.Push(entry("MoveUp", I18n.T("Prefs.MoveUp") "`tAlt+↑", , move.Up && !several), entry("MoveDown", I18n.T("Prefs.MoveDown") "`tAlt+↓", , move.Down && !several), "-")
            rowActions := 0
            for action in pageActions
                if (IsObject(action) && action.HasOwnProp("Row") && IsObject(action.Row))
                    entries.Push(entry("Row", action.Label, {Click: action.Row}, !several)), rowActions += 1
            if rowActions
                entries.Push("-")
        }
        entries.Push(entry("Add", I18n.T("Prefs.Add")))
        page := []
        for action in pageActions
            if !(onRow && IsObject(action) && action.HasOwnProp("Row") && IsObject(action.Row))
                page.Push(IsObject(action) ? entry("Page", action.Label, action) : "-")
        while (page.Length && !IsObject(page[1]))
            page.RemoveAt(1)
        while (page.Length && !IsObject(page[-1]))
            page.Pop()
        if page.Length
            entries.Push("-")
        for item in page
            if (IsObject(item) || IsObject(entries[-1]))                  ; not two separators in a row
                entries.Push(item)
        return entries
    }

    ; The question before deleting several rows at once: how many, the first-column texts of the first ones, then note (e.g. the
    ; hotkeys that go too) if any
    static DeleteManyQuestion(names, note := "", listed := 10) {
        text := I18n.T("Prefs.ConfirmDeleteMany", names.Length) "`n"
        for name in names {
            if (A_Index > listed) {
                text .= "`n" I18n.T("Prefs.PathsMore", names.Length - listed)
                break
            }
            text .= "`n- " name
        }
        return (note != "") ? text "`n`n" note : text
    }

    ; Swaps items[index] with its neighbour index + delta; returns the new index, 0 when there is no such neighbour
    static MoveIndex(items, index, delta) {
        target := index + delta
        if (index < 1 || index > items.Length || target < 1 || target > items.Length)
            return 0
        item := items[index], items[index] := items[target], items[target] := item
        return target
    }

    ; Alt+↑ / Alt+↓ in a list: Windows sends them as WM_SYSKEYDOWN to the focused list, which does nothing with them (no beep either,
    ; since the key is handled here). Lists are forgotten when Preferences closes (ForgetMoveKeys)
    static _movers := Map()
    static WatchMoveKeys(hwnd, move) {
        static watching := false
        if !watching
            OnMessage(0x104, (p*) => PrefsForm._OnSysKeyDown(p*)), watching := true    ; WM_SYSKEYDOWN
        PrefsForm._movers[hwnd] := move
    }
    static ForgetMoveKeys() => PrefsForm._movers := Map()
    static _OnSysKeyDown(wParam, lParam, msg, hwnd) {
        static VK_UP := 0x26, VK_DOWN := 0x28
        if ((wParam != VK_UP && wParam != VK_DOWN) || !PrefsForm._movers.Has(hwnd))
            return
        PrefsForm._movers[hwnd].Call(wParam = VK_UP ? -1 : 1)
        return 0
    }

    ; A button that opens a menu below it: a split button (BS_SPLITBUTTON), Windows draws the drop-down arrow and the line before it.
    ; Both parts open the menu (there is no default command): a click on the text (also Space / Enter) and the arrow's BCN_DROPDOWN, once.
    ; actions = [{Label, Click: (list, button) => ...[, Checked: true]} or "-" (a separator)], or a function returning them (built each time the menu opens)
    static MenuButton(button, actions, list) {
        static BM_SETSTYLE := 0xF4, BS_SPLITBUTTON := 0xC, BCN_DROPDOWN := -1248
        SendMessage(BM_SETSTYLE, BS_SPLITBUTTON, true, button)              ; not as a Gui option: AutoHotkey keeps a Button a push button
        state := {Closed: 0}
        Open(*) {
            if (A_TickCount - state.Closed < 300)                           ; the click that follows a drop-down (or closes the menu) doesn't open it again
                return
            PrefsForm.ShowMenu(actions, list, button)
            state.Closed := A_TickCount
        }
        button.OnEvent("Click", Open)
        button.OnNotify(BCN_DROPDOWN, Open)
    }

    static ShowMenu(actions, list, button) {
        static BCM_SETDROPDOWNSTATE := 0x1606
        popup := Menu()
        if !(actions is Array)
            actions := actions.Call()
        for action in actions {
            if !IsObject(action) {
                popup.Add()
                continue
            }
            popup.Add(action.Label, ((action, *) => action.Click.Call(list, button)).Bind(action))
            if (action.HasOwnProp("Checked") && action.Checked)
                popup.Check(action.Label)
        }
        button.GetPos(&x, &y, , &h)
        try SendMessage(BCM_SETDROPDOWNSTATE, 1, 0, button)                 ; the arrow stays pressed while the menu is open
        popup.Show(x, y + h)
        try SendMessage(BCM_SETDROPDOWNSTATE, 0, 0, button)
    }

    ; Adds the defaults that aren't in items yet: one is left out when keysFn gives it a text (compared case-insensitively) that an item in items
    ; (or a default added before it) also has. Returns {Added, Skipped}; the added ones are at the end of items, in the order of defaults
    static AddMissing(items, defaults, keysFn) {
        seen := Map(), seen.CaseSense := false
        for item in items
            for key in keysFn(item)
                if (key != "")
                    seen[key] := true
        added := 0, skipped := 0
        for item in defaults {
            keys := keysFn(item), found := false
            for key in keys
                found := found || (key != "" && seen.Has(key))
            if found {
                skipped += 1
                continue
            }
            for key in keys
                if (key != "")
                    seen[key] := true
            items.Push(item)
            added += 1
        }
        return {Added: added, Skipped: skipped}
    }

    ; Filter box: shown only when every word of filter (separated by spaces) appears in some column, case-insensitive, or, for a
    ; word of Latin letters, a column with Chinese in it matches it by pinyin (#907); all shown when empty
    static FilterMatch(filter, cells) {
        filter := Trim(filter)
        if (filter = "")
            return true
        text := ""
        for cell in cells
            text .= cell "`n"
        for word in StrSplit(filter, " ")
            if (word != "" && !InStr(text, word) && !PrefsForm.PinyinMatch(StrLower(word), cells))
                return false
        return true
    }

    ; As in the search window: the pinyin initials ("sjc" -> 时间戳) or full pinyin ("shijian") anywhere in the text. Not letters in
    ; order (FuzzyMatcher's weakest tier, 30), which would let a filter keep rows that have nothing to do with the word
    static PinyinMatch(word, cells) {
        if !TextTools.Match(word, "^[a-z]+$")
            return false
        for cell in cells
            if (IsObject(key := PrefsForm._PinyinKeyOf(cell)) && FuzzyMatcher.ScoreKey(word, key) >= 40)
                return true
        return false
    }

    ; Pinyin keys of the cells (Pinyin.Spell is too slow to redo for every row on each key press), kept while Preferences is used
    static _pinyinKeys := Map()
    static _PinyinKeyOf(cell) {
        if (cell = "" || !TextTools.Match(cell, "[\x{3400}-\x{9FFF}]"))
            return ""
        if !PrefsForm._pinyinKeys.Has(cell) {
            if (PrefsForm._pinyinKeys.Count > 5000)
                PrefsForm._pinyinKeys := Map()
            PrefsForm._pinyinKeys[cell] := FuzzyMatcher.PinyinKey(cell)
        }
        return PrefsForm._pinyinKeys[cell]
    }

    static Cell(item, key) {
        if !(item is Map) || !item.Has(key)
            return ""
        if (key = "Target" && item.Has("Arguments") && Trim(item["Arguments"]) != "")   ; custom commands: the arguments follow the target
            return TextTools.Replace(item["Target"] " " item["Arguments"], "\s+", " ")
        if (key = "Action")                                                 ; custom hotkeys: "Search: folder {selection}", "Run: Notepad", a system command's name
            return HotkeyEditor.ListText(item, PreferencesWindow.GetPath(PreferencesWindow.Working, "CustomCommands"))   ; the commands being edited ("" outside Preferences: the saved ones)
        if (key = "Key")                                                    ; custom hotkeys: shown as Ctrl+Alt+P, Middle button
            return HotkeyBox.Label(item[key])
        if (key = "Type") {                                                 ; the type of a custom command shows its translated name
            label := I18n.T("Prefs.TypeShort." item[key])
            if (label != "Prefs.TypeShort." item[key])
                return label
        }
        return TextTools.Replace(item[key] "", "\s+", " ")
    }

    ; Drop-downs in one column get one width: wide enough for the longest option of any of them, at least "M"
    ; (a button in the column just takes the same width)
    static SameWidth(ctrls*) {
        width := PrefsForm.WidthM
        for ctrl in ctrls
            if (ctrl.Type = "DDL")
                width := Max(width, PrefsForm.ChoiceWidth(ctrl))
        width := Min(width, PrefsForm.InputW())
        for ctrl in ctrls
            ctrl.Move(, , width)
    }

    ; The table's last column fills the remaining width (like AutoHdr) but first leaves room for the vertical scroll bar: Windows doesn't draw it for a list not yet shown,
    ; so AutoHdr counts without it and a horizontal scroll bar appears once shown. Call again when the list contents change (add, delete, filter)
    static FitColumns(listView) {
        static LVM_GETCOLUMNWIDTH := 0x101D, LVM_SETCOLUMNWIDTH := 0x101E, LVM_GETHEADER := 0x101F, HDM_GETITEMCOUNT := 0x1200
        columns := SendMessage(HDM_GETITEMCOUNT, 0, 0, SendMessage(LVM_GETHEADER, 0, 0, listView.Hwnd))
        width := PrefsForm.ListWidth(listView)
        Loop columns - 1
            width -= SendMessage(LVM_GETCOLUMNWIDTH, A_Index - 1, 0, listView.Hwnd)
        SendMessage(LVM_SETCOLUMNWIDTH, columns - 1, Max(width, 50), listView.Hwnd)
    }

    ; The width the table's columns should add up to: the client width, minus the scroll bar's width when the rows don't fit on one screen (the scroll bar is there or will be)
    static ListWidth(listView) {
        static LVM_GETCOUNTPERPAGE := 0x1028
        rect := Buffer(16, 0)
        DllCall("GetClientRect", "Ptr", listView.Hwnd, "Ptr", rect)
        hasVScroll := DllCall("GetWindowLong", "Ptr", listView.Hwnd, "Int", -16, "Int") & 0x200000   ; WS_VSCROLL
        needVScroll := hasVScroll || listView.GetCount() > SendMessage(LVM_GETCOUNTPERPAGE, 0, 0, listView.Hwnd)
        return NumGet(rect, 8, "Int") + (hasVScroll ? SysGet(2) : 0) - (needVScroll ? SysGet(2) : 0)   ; SM_CXVSCROLL
    }
}
