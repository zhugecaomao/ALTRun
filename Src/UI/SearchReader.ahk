;===============================================================================
; SearchReader.ahk - the result list for screen readers: Narrator, NVDA, JAWS (AutoHotkey v2)
;-------------------------------------------------------------------------------
; ALTRun draws the rows itself and keeps the selection itself (ResultRows, SearchSession), and the focus stays in the search box. So a
; screen reader found rows without a name, and heard nothing when the selection moved. Two things make up for it, and neither runs while a
; row is searched for or painted:
;   - the rows' text is a "text callback" (LPSTR_TEXTCALLBACK): the ListView asks for it (LVN_GETDISPINFO) only when a program reads a
;     row, so it is always that of the result shown there
;   - the selected result goes into a hidden text control marked as a live region, and an event says that its text changed: that is how Windows
;     programs tell a screen reader something that doesn't have the focus. Shortly after the results or the selection changed, so while typing
;     or holding an arrow key only the last one. NVDA speaks it (Windows CI); a UI Automation notification (UiaRaiseNotificationEvent on the
;     window's own provider) returned success there but reached neither NVDA nor another UI Automation program
;
; Usage:
;   SearchReader.Create(gui, list)  SearchWindow.Create: the hidden text control; answers the list's text requests
;   SearchReader.NameRow(list, n)   after adding row n
;   SearchReader.Changed()          the results or the selection changed
;   SearchReader.Shown()            the window was shown: the selected result is told again
;===============================================================================

class SearchReader {
    static Delay := 150, MaxLength := 300                                   ; ms after the last change; a clipboard entry or a path can be long
    static _label := "", _marked := 0, _timer := "", _last := ""
    static tellFn := (text) => SearchReader._Say(text)                      ; replaced in the tests

    static Create(g, list) {
        SearchReader._label := g.AddText("x0 y0 w1 h1 Hidden")
        list.OnNotify(-177, (ctrl, lParam) => SearchReader.OnTextRequest(lParam))   ; LVN_GETDISPINFOW
    }

    static NameRow(list, row) {
        item := Buffer(A_PtrSize = 8 ? 88 : 60, 0)                          ; LVITEMW, iSubItem 0
        NumPut("Ptr", -1, item, A_PtrSize = 8 ? 24 : 20)                    ; pszText = LPSTR_TEXTCALLBACK
        SendMessage(0x1074, row - 1, item.Ptr, list.Hwnd)                   ; LVM_SETITEMTEXTW
    }

    ; NMLVDISPINFOW: the text goes into the buffer the ListView gives, cchTextMax characters with the ending 0
    static OnTextRequest(lParam) {
        info := lParam + 3 * A_PtrSize
        if !(NumGet(info, 0, "UInt") & 0x1)                                 ; LVIF_TEXT
            return
        target := NumGet(info, A_PtrSize = 8 ? 24 : 20, "Ptr"), size := NumGet(info, A_PtrSize = 8 ? 32 : 24, "Int")
        results := SearchWindow.Session.Results, index := SearchWindow.Session.Offset + NumGet(info, 4, "Int") + 1
        if (target && size > 0)
            StrPut(index <= results.Length ? TextTools.Head(SearchReader.NameOf(results[index]), size - 1) : "", target, size, "UTF-16")
    }

    ; "Notepad, C:\Windows\notepad.exe": what the row shows
    static NameOf(item) => TextTools.Head(item.Title (item.Subtitle != "" ? ", " item.Subtitle : ""), SearchReader.MaxLength)

    static Changed() {
        if (SearchReader._timer = "")
            SearchReader._timer := () => SearchReader._Tell()
        SetTimer(SearchReader._timer, -SearchReader.Delay)
    }

    static Shown() {
        SearchReader._last := ""
        SearchReader.Changed()
    }

    static _Tell() {
        item := SearchWindow.SelectedItem()
        if (!SearchWindow.IsVisible() || !IsObject(item))
            return SearchReader._last := ""                                 ; found again after no results: told again
        text := SearchReader.NameOf(item) ", " SearchWindow.Session.Selected " / " SearchWindow.Session.Results.Length
        if (text == SearchReader._last)                                     ; the same results came again (live results, icons)
            return
        SearchReader._last := text
        SearchReader.tellFn.Call(text)
    }

    ; NotifyWinEvent does nothing when no program listens
    static _Say(text) {
        label := SearchReader._label
        if (SearchReader._marked != label.Hwnd) {                           ; not at start-up: it loads oleacc.dll. Tried once per window
            SearchReader._marked := label.Hwnd
            try SearchReader._MarkLive(label.Hwnd)
            catch as e
                Logger.Warn("SearchReader: not marked as a live region - " e.Message)
        }
        label.Text := StrReplace(text, "&", "&&", , , 1)                    ; Windows leaves the first one out of the name, as for an underlined letter ("RD")
        DllCall("NotifyWinEvent", "UInt", 0x8019, "Ptr", label.Hwnd, "Int", -4, "Int", 0)   ; EVENT_OBJECT_LIVEREGIONCHANGED, OBJID_CLIENT, CHILDID_SELF
    }

    ; IAccPropServices::SetHwndProp(hwnd, OBJID_CLIENT, CHILDID_SELF, LiveSetting_Property_GUID, VARIANT): Assertive, the setting tested.
    ; The GUID and the VARIANT are passed by value: by address in 64-bit
    static _MarkLive(hwnd) {
        services := ComObject("{B5F8350B-0548-48B1-A6EE-88BD00B4A5E7}", "{6E26E776-04F0-495D-80E4-3330352E3169}")
        id := Buffer(16), live := Buffer(24, 0)
        DllCall("ole32\CLSIDFromString", "WStr", "{C12BCD8E-2A8E-4950-8AE7-3625111D58EB}", "Ptr", id)
        NumPut("UShort", 3, live), NumPut("Int", 2, live, 8)                ; VT_I4
        if (A_PtrSize = 8)
            ComCall(6, services, "Ptr", hwnd, "UInt", 0xFFFFFFFC, "UInt", 0, "Ptr", id, "Ptr", live)
        else
            ComCall(6, services, "Ptr", hwnd, "UInt", 0xFFFFFFFC, "UInt", 0, "Int64", NumGet(id, 0, "Int64"), "Int64", NumGet(id, 8, "Int64")
                , "Int64", NumGet(live, 0, "Int64"), "Int64", NumGet(live, 8, "Int64"))
    }
}
