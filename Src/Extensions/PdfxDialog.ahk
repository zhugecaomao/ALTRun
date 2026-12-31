;===============================================================================
; PdfxDialog.ahk - the Open / Save dialogs PDF-XChange Editor draws itself (AutoHotkey v2)
;-------------------------------------------------------------------------------
; With "Use system dialog boxes to open/save files and select folders" unticked in PDF-XChange (Preferences → General) its dialogs have no
; controls, and every window it draws is the same class (UIX:Window), its message boxes and menus too. UI Automation gives their parts by
; fixed ids, whatever the language: the dialog, its file name box, its OK button and the folders in its address bar.
; Read and tried on Windows CI with 11.1.2 (2026-12). The box takes no text by UI Automation (no error, it stays as it was), and the
; address bar can't be edited: so the folder is typed into the file name box, once that has the focus.
;
; Usage:
;   PdfxDialog.Is(hwnd)                  one of these dialogs, and the check box in Preferences is ticked
;   PdfxDialog.Kind(hwnd)                "open", "save" or "" for any other window
;   PdfxDialog.Jump(folder, dialog)      false when it didn't get there
;===============================================================================

class PdfxDialog {
    static WindowClass := "UIX:Window"
    static Programs := ["PXCEditor.exe", "PDFXEdit.exe"]                    ; version 11, and 10 and older
    static TypeMs := 4000, GoMs := 5000                                     ; it was busy for 2.8 s now and then on Windows CI

    static Is(hwnd) => QuickSwitch._Matches("ahk_group ALTRunPdfxDialogs", hwnd) && PdfxDialog.Kind(hwnd) != ""

    static LooksLike(exe, winClass) {
        for name in PdfxDialog.Programs
            if (exe = name && winClass = PdfxDialog.WindowClass)
                return true
        return false
    }

    ; What its id says is remembered for the dialog in front, as this is asked at every press of a hotkey; menus and the like have no title
    static Kind(hwnd) {
        static known := {Hwnd: 0, Title: "", Kind: ""}
        title := ""
        try title := WinGetTitle("ahk_id " hwnd)
        if (title = "")
            return ""
        if (known.Hwnd != hwnd || known.Title != title) {
            if !Win.Answers(hwnd, 200)
                return ""
            kind := ""
            try kind := PdfxDialog.KindOf(PdfxDialog._Text(PdfxDialog._Root(hwnd), 30011))   ; AutomationId
            if (kind = "")                                                  ; not remembered: a dialog just opened may not have its id yet
                return ""
            known := {Hwnd: hwnd, Title: title, Kind: kind}
        }
        return known.Kind
    }

    static KindOf(id) => (id == "OpenFilesDlg@") ? "open" : (id == "SaveFileDlg@") ? "save" : ""

    ; The folder into the file name box, then the dialog's own OK. It goes there and empties the box, so the name Save As had is put back.
    ; Not before the box is empty and the address bar shows the folder, for a moment: put back as soon as the text changed, while the dialog
    ; was busy, the OK still at work saved the file (Windows CI).
    ; Up from a folder its button in the address bar is pressed instead: OK goes up, selects the folder the dialog was in and opens that again.
    ; Each step is read back, and when one doesn't come nothing more is typed or pressed
    static Jump(folder, dialog) {
        FileDialogs.LastTyped := true
        try return PdfxDialog._Jump(folder, dialog)
        catch as e
            return (Logger.Warn("QuickSwitch: no jump in the PDF-XChange dialog - " e.Message), false)
    }

    static _Jump(folder, dialog) {
        kind := "", PdfxDialog._Until(() => (kind := PdfxDialog.Kind(dialog)) != "", dialog, PdfxDialog.TypeMs)   ; "" from a busy one: its name would be lost
        if (kind = "")
            throw Error("it doesn't answer")
        saving := kind = "save", name := saving ? PdfxDialog._Read(dialog, () => PdfxDialog._Name(dialog)) : ""
        crumbs := PdfxDialog._Read(dialog, () => PdfxDialog._Crumbs(dialog)), at := PdfxDialog.PlaceOf(folder, crumbs)
        if (at && at = crumbs.Length)
            return true                                                     ; there already
        if !at {
            try PdfxDialog._Type(dialog, folder)
            catch as e {
                if (saving && name != "")                                   ; nothing pressed yet: as it was
                    try PdfxDialog._Type(dialog, name)
                throw e
            }
        }
        PdfxDialog._Press(dialog, at ? PdfxDialog._CrumbId(at) : "btn.ok@")
        left := at ? name : ""                                              ; its button may leave the box as it is
        if !PdfxDialog._Until(() => ((now := PdfxDialog._Name(dialog)) = "" || now == left) && PdfxDialog._Shows(dialog, folder), dialog, PdfxDialog.GoMs, 150)
            throw Error("it didn't go to the folder" (saving ? ", the file name isn't put back" : ""))
        if (saving && PdfxDialog._Read(dialog, () => PdfxDialog._Name(dialog)) = "" && FileDialogs.ShouldRestoreName(name))
            PdfxDialog._Type(dialog, name)
        return true
    }

    ; Types over what the file name box holds; an error when the box hasn't the focus before, or not exactly this text after
    static _Type(dialog, text) {
        static UIA_EditControlTypeId := 50004, UIA_ComboBoxControlTypeId := 50003
        if !WinActive("ahk_id " dialog)                                     ; before it gets the focus: the user may have gone on elsewhere (Rest)
            throw Error("it isn't in front any more")
        box := PdfxDialog._Read(dialog, () => PdfxDialog._Find(dialog, "fileDlg.names@", UIA_EditControlTypeId))
        combo := PdfxDialog._Read(dialog, () => PdfxDialog._Find(dialog, "fileDlg.names@", UIA_ComboBoxControlTypeId))   ; around it, with the same id: either says it has the focus
        try ComCall(3, box)                                                 ; SetFocus: a busy dialog answers too late (an error), and does it all the same
        if !PdfxDialog._Until(() => PdfxDialog._HasFocus(box) || PdfxDialog._HasFocus(combo), dialog, PdfxDialog.TypeMs)
            throw Error("the file name box didn't get the focus")
        if !WinActive("ahk_id " dialog)
            throw Error("it isn't in front any more")
        SendInput("^a"), SendText(text)
        if !PdfxDialog._Until(() => PdfxDialog._Name(dialog) == text, dialog, PdfxDialog.TypeMs)
            throw Error("the file name box holds something else than what was typed")
    }

    static _Press(dialog, id) {
        pattern := PdfxDialog._Read(dialog, () => PdfxDialog._Invoke(PdfxDialog._Find(dialog, id)))
        if !pattern
            throw Error("its button can't be pressed")
        try ComCall(3, pattern)                                             ; (as SetFocus above)
    }

    static _Invoke(button) {
        ComCall(14, button, "Int", 10000, "Ptr", ExplorerTabs._Guid("{FB377FBE-8EA6-46D5-9C73-6499642D3059}"), "Ptr*", &pattern := 0)   ; GetCurrentPatternAs
        return pattern ? ComValue(13, pattern) : ""
    }

    ; What get() gives, asked again while the dialog is too busy to answer
    static _Read(dialog, get) {
        value := "", wrong := ""
        ask() {
            try return (value := get(), true)
            catch as e
                return (wrong := e.Message, false)
        }
        if !PdfxDialog._Until(ask, dialog, PdfxDialog.TypeMs)
            throw Error("it doesn't answer: " wrong)
        return value
    }

    ; Until it has been so for hold ms. Asking fails for a moment while the dialog builds its parts anew: not yet. A dialog that doesn't
    ; answer isn't asked: UI Automation waits for it for seconds, and ALTRun with it
    static _Until(check, dialog, ms, hold := 0) {
        started := A_TickCount, since := 0
        loop {
            if !WinExist("ahk_id " dialog)
                throw Error("it was closed")
            so := false
            if Win.Answers(dialog, 50)
                try so := check()
            since := !so ? 0 : since ? since : A_TickCount
            if (so && A_TickCount - since >= hold)
                return true
            if (A_TickCount - started > ms + (so ? hold : 0))
                return false
            FileDialogs.Rest(20)
        }
    }

    static _Name(dialog) => PdfxDialog._Text(PdfxDialog._Find(dialog, "fileDlg.names@", 50004), 30045)   ; Value

    ; The address bar's buttons, one a folder, named as Explorer names them: "Home", "This PC", "Windows (C:)", "Projects"
    static _Crumbs(dialog) {
        names := []
        while (crumb := PdfxDialog._Find(dialog, PdfxDialog._CrumbId(names.Length + 1), 0, false))
            names.Push(PdfxDialog._Text(crumb, 30005))                      ; Name
        return names
    }

    static _CrumbId(place) => "ufd.cmd.pathNavigator." Format("{:02}", place - 1) "@"

    static _Shows(dialog, folder) {
        crumbs := PdfxDialog._Crumbs(dialog)
        return crumbs.Length && PdfxDialog.IsNameOf(crumbs[crumbs.Length], folder)
    }

    ; Which of the address bar's buttons is this folder, 0 if none: with all the folders above it too, as another drive may have one of the same name
    static PlaceOf(folder, crumbs) {
        above := [folder := RTrim(folder, "\")]
        while (cut := InStr(folder, "\", , -1)) > 2                         ; up to the drive or the computer (\\server)
            above.Push(folder := SubStr(folder, 1, cut - 1))
        loop crumbs.Length - above.Length + 1 {
            place := crumbs.Length - A_Index + 1, same := true
            for each in above
                if !PdfxDialog.IsNameOf(crumbs[place - A_Index + 1], each) {
                    same := false
                    break
                }
            if same
                return place
        }
        return 0
    }

    static IsNameOf(shown, folder) {
        folder := RTrim(folder, "\")
        if (shown = "")
            return false
        if (shown = SubStr(folder, InStr(folder, "\", , -1) + 1))
            return true
        try return shown = DialogList.FileInfo(folder (StrLen(folder) = 2 ? "\" : "")).Name   ; "C:" alone is the folder a program is in on C:
        return false
    }

    ;---------------------------------------------------------------------------
    ; UI Automation: elements are held in ComValue, which releases them
    ;---------------------------------------------------------------------------
    static _Ui() {
        static ui := 0
        if !IsObject(ui) {
            ui := ComObject("{E22AD333-B25F-460C-83D0-0581107395C9}", "{34723AFF-0C9D-49D0-9896-7AB52DF8CD8A}")   ; CUIAutomation8, IUIAutomation2
            ComCall(59, ui, "Int", 0)                                       ; AutoSetFocus off: pressing the button leaves the focus in the box
            ComCall(61, ui, "UInt", 400), ComCall(63, ui, "UInt", 400)     ; ConnectionTimeout, TransactionTimeout: ALTRun stands still that long
        }
        return ui
    }

    static _Root(hwnd) => (ComCall(6, PdfxDialog._Ui(), "Ptr", hwnd, "Ptr*", &root := 0), ComValue(13, root))   ; ElementFromHandle

    ; The part of the dialog with this id, and of this control type if one is given
    static _Find(dialog, id, type := 0, must := true) {
        ui := PdfxDialog._Ui(), text := DllCall("oleaut32\SysAllocString", "Str", id, "Ptr"), found := 0
        try {
            DialogList._Call(23, ui, ["Int", 30011], 8, text, ["Ptr*", &condition := 0]), condition := ComValue(13, condition)   ; CreatePropertyCondition, AutomationId
            if type {
                DialogList._Call(23, ui, ["Int", 30003], 3, type, ["Ptr*", &kind := 0]), kind := ComValue(13, kind)   ; ControlType
                ComCall(25, ui, "Ptr", condition, "Ptr", kind, "Ptr*", &both := 0), condition := ComValue(13, both)   ; CreateAndCondition
            }
            ComCall(5, PdfxDialog._Root(dialog), "Int", 4, "Ptr", condition, "Ptr*", &found)   ; FindFirst, TreeScope_Descendants
        } finally DllCall("oleaut32\SysFreeString", "Ptr", text)
        if found
            return ComValue(13, found)
        if must
            throw Error(id " isn't there")
        return ""
    }

    static _Text(element, property) {
        value := Buffer(24, 0)
        ComCall(10, element, "Int", property, "Ptr", value)                 ; GetCurrentPropertyValue
        text := (NumGet(value, 0, "UShort") = 8 && (at := NumGet(value, 8, "Ptr"))) ? StrGet(at, "UTF-16") : ""
        DllCall("oleaut32\VariantClear", "Ptr", value)
        return text
    }

    static _HasFocus(element) {
        value := Buffer(24, 0)
        ComCall(10, element, "Int", 30008, "Ptr", value)                    ; HasKeyboardFocus
        return NumGet(value, 8, "Short") != 0
    }
}
