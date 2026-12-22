;===============================================================================
; SearchKeys.ahk - the search window's keyboard handling (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Every key pressed in the search box or the result list goes through OnKeyDown (WM_KEYDOWN / WM_SYSKEYDOWN via
; OnMessage, or the subclassed window procedure while a system dialog's modal loop runs); the keys are listed at
; the top of SearchWindow.ahk. Also the caret helpers of the search box. Part of SearchWindow, whose state and
; actions it uses.
; AltGr (French, German, Polish... layouts: AltGr+3 types #, AltGr+8 \, AltGr+E €) reaches Windows as Ctrl+Alt, so the Ctrl
; shortcuts (Ctrl+1..9, Ctrl+N / P / C / L / E / ,) only count without Alt (CtrlShortcut): the character is typed instead.
;
; Usage:
;   OnMessage(0x100, (p*) => SearchKeys.OnKeyMessage(p*))   in SearchWindow.Create
;   SearchKeys.HookIfModal() / Unhook()                      when the window shows / hides
;===============================================================================

class SearchKeys {
    static KeyState := (name) => GetKeyState(name)                          ; whether a key is down (replaced in tests)

    ; Whether the held modifiers make a key a Ctrl shortcut of the search window: Ctrl without Alt (Ctrl+Alt is AltGr, which types a character)
    static CtrlShortcut(ctrl, alt) => ctrl && !alt

    static IsOwnWindow(hwnd) {
        try return IsObject(SearchWindow.Gui) && (hwnd = SearchWindow.Gui.Hwnd || hwnd = SearchWindow.Input.Hwnd || hwnd = SearchWindow.List.Hwnd)
        return false                                                        ; destroyed (exiting): see SearchWindow.IsWindow
    }

    static OnKeyMessage(wParam, lParam, msg, hwnd) {
        result := SearchKeys.OnKeyDown(wParam, lParam, msg, hwnd)
        SearchKeys._seen := (result = "" && SearchKeys.IsOwnWindow(hwnd))           ; dispatched next: the subclass (if any) lets it through
        return result
    }

    ; While ALTRun shows a system dialog (MsgBox, FileSelect, DirSelect...), that dialog's modal message loop
    ; dispatches posted messages without calling OnMessage, so the keys never reach OnKeyDown: typing still
    ; searches, but Enter, Esc, arrows... do nothing. Shown at such a time, the window subclasses the search box
    ; and the list and handles the keys in their window procedure instead (until it hides)
    static _callback := 0, _hooked := false, _seen := false, _swallowChar := false

    ; A visible dialog (#32770) of this process: MsgBox, FileSelect, DirSelect... (about 0.04 ms: only dialogs are looked at)
    static InSystemDialog() {
        pid := DllCall("GetCurrentProcessId"), hwnd := 0
        while (hwnd := DllCall("FindWindowEx", "Ptr", 0, "Ptr", hwnd, "Str", "#32770", "Ptr", 0, "Ptr")) {
            DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "UInt*", &owner := 0)
            if (owner = pid && DllCall("IsWindowVisible", "Ptr", hwnd))
                return hwnd
        }
        return 0
    }

    static HookIfModal() {
        if SearchKeys.InSystemDialog()
            SearchKeys.Hook()
    }

    static Hook() {
        if SearchKeys._hooked
            return
        if !SearchKeys._callback                                            ; created once and kept: it may be running when the window hides
            SearchKeys._callback := CallbackCreate((hwnd, msg, wParam, lParam, id, data) => SearchKeys._Proc(hwnd, msg, wParam, lParam), , 6)
        SearchKeys._seen := false, SearchKeys._swallowChar := false
        for hwnd in [SearchWindow.Input.Hwnd, SearchWindow.List.Hwnd]
            DllCall("comctl32\SetWindowSubclass", "Ptr", hwnd, "Ptr", SearchKeys._callback, "UPtr", 1, "UPtr", 0)
        SearchKeys._hooked := true
        Logger.Debug("SearchWindow: keys handled in the window procedure (a system dialog is open)")
    }

    static Unhook() {
        if !SearchKeys._hooked
            return
        for hwnd in [SearchWindow.Input.Hwnd, SearchWindow.List.Hwnd]
            DllCall("comctl32\RemoveWindowSubclass", "Ptr", hwnd, "Ptr", SearchKeys._callback, "UPtr", 1)
        SearchKeys._hooked := false
    }

    static _Proc(hwnd, msg, wParam, lParam) {
        if (msg = 0x100 || msg = 0x104) {                                   ; WM_KEYDOWN / WM_SYSKEYDOWN
            SearchKeys._swallowChar := false
            if SearchKeys._seen                                             ; OnMessage already saw it (no modal loop)
                SearchKeys._seen := false
            else if (SearchKeys.OnKeyDown(wParam, lParam, msg, hwnd) != "") {
                SearchKeys._swallowChar := true                             ; the WM_CHAR made from it (Enter, Esc, Space...) must not reach the box either
                return 0
            }
        } else if ((msg = 0x102 || msg = 0x106) && SearchKeys._swallowChar) {     ; WM_CHAR / WM_SYSCHAR
            SearchKeys._swallowChar := false
            return 0
        }
        return DllCall("comctl32\DefSubclassProc", "Ptr", hwnd, "UInt", msg, "UPtr", wParam, "Ptr", lParam, "Ptr")
    }

    ; Debug log only (2026-10: Total Commander opened a properties dialog right after Enter ran a result, as if Alt+Enter reached it):
    ; how Enter came in and the keys held then, and for EnterTraceMs afterwards each Enter / Alt key event with the window in front.
    ; It only watches (InputHook "V"): nothing is blocked. Tests\Tools\KeyDiag.ahk also records after ALTRun exits
    static EnterTraceMs := 2000, EnterAt := 0, _trace := "", _traceStop := ""
    static TraceEnter(lParam, msg) {
        SearchKeys.EnterAt := A_TickCount
        Logger.Debug("SearchKeys: Enter " ((lParam >> 30) & 1 ? "repeat" : "down") (msg = 0x104 ? " (WM_SYSKEYDOWN)" : "")
            . "; keys held: " ((held := App.HeldKeys()) = "" ? "none" : held))
        if !IsObject(SearchKeys._trace) {
            trace := InputHook("V L0")
            trace.KeyOpt("{Enter}{NumpadEnter}{LAlt}{RAlt}", "N")
            trace.OnKeyDown := (hook, vk, sc) => SearchKeys._TraceKey(vk, sc, "down")
            trace.OnKeyUp := (hook, vk, sc) => SearchKeys._TraceKey(vk, sc, "up")
            SearchKeys._trace := trace, SearchKeys._traceStop := () => SearchKeys._trace.Stop()
        }
        SearchKeys._trace.Start()                                           ; already running: goes on, the stop below moves later
        SetTimer(SearchKeys._traceStop, -SearchKeys.EnterTraceMs)
    }

    static _TraceKey(vk, sc, direction) {
        Logger.Debug(Format("SearchKeys: +{} ms {} {}, foreground: {}", A_TickCount - SearchKeys.EnterAt, GetKeyName(Format("vk{:X}sc{:X}", vk, sc)), direction, SearchWindow.ForegroundText()))
    }

    ; How Enter runs the result with these modifiers held (see ActionCatalog.RunModifier): Ctrl+Shift+Enter as administrator (as in
    ; Start and Explorer), Ctrl+Enter / Alt+Enter their own actions, Shift+Enter alone the same as Enter except after "Search Current Folder" (opens
    ; the result instead of showing it in the file manager, see SearchWindow._RunEnter)
    static EnterModifier(ctrl, shift, alt) => (ctrl && shift) ? "admin" : ctrl ? "ctrl" : alt ? "alt" : shift ? "shift" : ""

    ; 0 = the key is handled and not passed to the input box; empty = handled the normal way
    static OnKeyDown(wParam, lParam, msg, hwnd) {
        if !SearchKeys.IsOwnWindow(hwnd)
            return
        vk := wParam
        if (vk = 0x1B && FileDrag.Active) {                                 ; PROBE
            Logger.Debug("PROBE: Esc reached ALTRun during the drag, msg 0x" Format("{:X}", msg) ", threads " A_IsCritical " " A_ThisHotkey)
            if InStr(EnvGet("DRAG_PROBE"), "fix") {
                if InStr(EnvGet("DRAG_PROBE"), "late")
                    SetTimer(() => DllCall("PostMessageW", "Ptr", hwnd, "UInt", msg, "Ptr", wParam, "Ptr", lParam), -10)
                else
                    DllCall("PostMessageW", "Ptr", hwnd, "UInt", msg, "Ptr", wParam, "Ptr", lParam)
                return 0
            }
        }
        ctrl  := SearchKeys.KeyState.Call("Ctrl")
        shift := SearchKeys.KeyState.Call("Shift")
        alt   := (msg = 0x104) || SearchKeys.KeyState.Call("Alt")
        actions := SearchWindow.Session.Mode = "actions"
        if (SearchWindow.Session.RestoredSelection && !SearchKeys.AllTextSelected())   ; the caret moved off the restored search: editing it keeps file search mode
            SearchWindow.Session.RestoredSelection := false

        switch vk {
            case 0x0D:                                                      ; Enter
                if Logger.Enabled
                    SearchKeys.TraceEnter(lParam, msg)
                SearchWindow._Execute(SearchKeys.EnterModifier(ctrl, shift, alt))
                return 0
            case 0x1B:                                                      ; Esc
                if (actions && SearchWindow.Session.ActionsOnly)
                    SearchWindow.Hide("Esc")
                else if actions
                    SearchWindow._CloseActions()
                else
                    SearchWindow.Hide("Esc")
                return 0
            case 0x20:                                                      ; Space: in the empty search box (or with the caret at the start), enter file search mode
                if (ctrl || alt)
                    return
                ; with all text selected (the restored last search) a space would replace it, so treat it as an empty search box;
                ; over a restored file search: a new, empty file search
                if (!shift && !actions && SearchKeys.AllTextSelected() && (!SearchWindow.Session.FileMode || SearchWindow.Session.RestoredSelection)) {
                    SearchWindow.Session.RestoredSelection := false
                    SearchWindow._SetInput("")
                    if SearchWindow.Session.FileMode
                        return 0
                    if SearchWindow._CanEnterFileMode() {
                        SearchWindow._SetFileMode(true)
                        return 0
                    }
                    return
                }
                if (!shift && SearchWindow._CanEnterFileMode()) {
                    SearchWindow._SetFileMode(true)
                    return 0
                }
                ; SpaceToRun (the 2.x option of the same name): with text typed, Space runs the selected result; Shift+Space types a space as usual
                if (!shift && AppSettings.Keyboard["SpaceToRun"] && SearchWindow.Input.Value != "" && IsObject(SearchWindow.SelectedItem())) {
                    SearchWindow._Execute()
                    return 0
                }
                return
            case 0x26:                                                      ; ↑ / Ctrl+↑ previous search in the history
                if ctrl
                    SearchWindow.RecallHistory(1)
                else
                    SearchWindow.MoveSelection(-1)
                return 0
            case 0x28:                                                      ; ↓ / Ctrl+↓ next search in the history
                if ctrl
                    SearchWindow.RecallHistory(-1)
                else
                    SearchWindow.MoveSelection(1)
                return 0
            case 0x21:                                                      ; PgUp
                SearchWindow.MoveSelection(-SearchWindow.VisibleRows)
                return 0
            case 0x22:                                                      ; PgDn
                SearchWindow.MoveSelection(SearchWindow.VisibleRows)
                return 0
            case 0x2D:                                                      ; Insert: mark / unmark (as in Total Commander) and move to the next row
                if (!actions && !ctrl && !shift && !alt) {
                    SearchWindow.ToggleMark()
                    return 0
                }
                return
            case 0x09:                                                      ; Tab: complete, or (TabKey = "Next") next / previous result; Ctrl+Tab always completes
                if (!ctrl && AppSettings.Keyboard["TabKey"] = "Next")
                    SearchWindow.MoveSelection(shift ? -1 : 1, true)
                else
                    SearchWindow._AutoComplete()
                return 0
            case 0x27:                                                      ; →  (Shift+→: the Windows context menu, see OpenShellMenu)
                ; Only a fresh →: holding → to move the caret doesn't open the actions panel by auto-repeat when the caret reaches the end (lParam bit 30 = already down)
                ; With text selected (e.g. the restored last search selected all), like a normal input box it only deselects and moves the caret to the end, so editing an expression doesn't open the panel
                if (!(lParam & 0x40000000) && SearchKeys.CaretAtEnd() && !SearchKeys.HasTextSelection()
                    && ((shift && !actions && SearchWindow.OpenShellMenu()) || SearchWindow._OpenActions()))
                    return 0
                return
            case 0x79:                                                      ; Shift+F10 (a system key: WM_SYSKEYDOWN, so not taken for Alt): the Windows context menu
                if (shift && !GetKeyState("Alt") && !ctrl && SearchWindow.OpenShellMenu())
                    return 0                                                ; not passed on: the box would show its own Cut / Copy / Paste menu
                return
            case 0x25:                                                      ; ←
                if (actions && SearchWindow.Input.Value = "") {
                    if SearchWindow.Session.ActionsOnly
                        SearchWindow.Hide()
                    else
                        SearchWindow._CloseActions()
                    return 0
                }
                return
            case 0x70:                                                      ; F1
                SearchWindow.Hide()
                App.About()
                return 0
            case 0x72:                                                      ; F3
                SearchWindow._EditSelected()
                return 0
            case 0x71:                                                      ; F2
                SearchWindow.Hide()
                App.OpenPreferences()
                return 0
            case 0x73:                                                      ; F4
                SearchWindow.Hide()
                App.EditSettingsFile()
                return 0
            case 0x2E:                                                      ; Ctrl+Del
                if (ctrl && SearchKeys.CaretAtEnd() && IsObject(item := SearchWindow._TargetItem()) && ResultActions.CanDelete(item)) {
                    SearchWindow._Later(() => SearchWindow.DeleteItem(item))
                    return 0
                }
                return
            case 0x08:                                                      ; Backspace
                if (actions && SearchWindow.Input.Value = "") {
                    if SearchWindow.Session.ActionsOnly
                        SearchWindow.Hide()
                    else
                        SearchWindow._CloseActions()
                    return 0
                }
                ; pressed again after emptying the box in file search mode, or with the caret at the start: back to normal search
                if (SearchWindow.Session.FileMode && (SearchWindow.Input.Value = "" || !actions && SearchKeys.CaretAtStart())) {
                    SearchWindow._SetFileMode(false)
                    return 0
                }
                if ctrl {                                                   ; Ctrl+Backspace: delete the previous word (a normal Edit control doesn't support it)
                    SearchKeys.DeletePreviousWord()
                    return 0
                }
                ; browsing a folder ("C:\Projects\Reports\", caret at the end): up a level to "C:\Projects\" instead of deleting the "\"
                if (!actions && SearchKeys.CaretAtEnd() && !SearchKeys.HasTextSelection()
                    && (parent := SearchKeys.UpLevel(SearchWindow.Input.Value)) != "") {
                    SearchWindow._SetInput(parent)
                    return 0
                }
                return
        }

        if !SearchKeys.CtrlShortcut(ctrl, alt)                             ; AltGr+3 types "#", it doesn't run row 3
            return
        switch vk {
            case 0x4E:                                                      ; Ctrl+N
                SearchWindow.MoveSelection(1)
                return 0
            case 0x50:                                                      ; Ctrl+P
                SearchWindow.MoveSelection(-1)
                return 0
            case 0x43:                                                      ; Ctrl+C
                if (shift || SearchKeys.HasTextSelection())
                    return
                SearchWindow._CopySelected()
                return 0
            case 0x4C:                                                      ; Ctrl+L
                if LargeType.Enabled()
                    SearchWindow._ShowLargeType()
                return 0
            case 0x45:                                                      ; Ctrl+E
                SearchWindow._EditFileSelected()
                return 0
            case 0x46:                                                      ; Ctrl+F
                if (SearchWindow.Session.Mode != "results")
                    return
                SearchWindow.SearchInEverything()
                return 0
            case 0xBC:                                                      ; Ctrl+,
                SearchWindow.Hide()
                App.OpenPreferences()
                return 0
        }
        if (vk >= 0x31 && vk <= 0x39) {                                     ; Ctrl+1..9
            SearchWindow._RunVisibleRow(vk - 0x30)
            return 0
        }
    }

    ; A browsed folder path ending in "\" -> the path of the folder above it ("C:\Projects\Reports\" -> "C:\Projects\"); "" when it isn't
    ; one, or is already the top (C:\, \\server\share\, ~\, %OneDrive%\): Backspace then deletes a character as usual
    static UpLevel(text) {
        if (SubStr(text, -1) != "\" || !IsObject(FileSearchProvider.BrowsePath(text)))
            return ""
        if !(pos := InStr(SubStr(text, 1, -1), "\", , -1))
            return ""
        parent := SubStr(text, 1, pos)
        return IsObject(FileSearchProvider.BrowsePath(parent)) ? parent : ""
    }

    ; Caret at the start, no text selected
    static CaretAtStart() {
        return SendMessage(0xB0, 0, 0, SearchWindow.Input.Hwnd) = 0             ; EM_GETSEL: start and end both 0
    }

    static CaretAtEnd() {
        selection := SendMessage(0xB0, 0, 0, SearchWindow.Input.Hwnd)        ; EM_GETSEL
        return ((selection >> 16) & 0xFFFF) >= StrLen(SearchWindow.Input.Value)
    }

    ; All text in the box is selected (after restoring the last search): a key press now replaces it
    static AllTextSelected() {
        len := StrLen(SearchWindow.Input.Value)
        selection := SendMessage(0xB0, 0, 0, SearchWindow.Input.Hwnd)        ; EM_GETSEL
        return len && (selection & 0xFFFF) = 0 && ((selection >> 16) & 0xFFFF) >= len
    }

    static HasTextSelection() {
        selection := SendMessage(0xB0, 0, 0, SearchWindow.Input.Hwnd)
        return (selection & 0xFFFF) != ((selection >> 16) & 0xFFFF)
    }

    static DeletePreviousWord() {
        text := SearchWindow.Input.Value
        caret := (SendMessage(0xB0, 0, 0, SearchWindow.Input.Hwnd) >> 16) & 0xFFFF
        before := TextTools.Replace(SubStr(text, 1, caret), "\S*\s*$")
        SearchWindow.Input.Value := before SubStr(text, caret + 1)
        len := StrLen(before)
        SendMessage(0xB1, len, len, SearchWindow.Input.Hwnd)
        SearchWindow._OnInputChange()
    }
}
