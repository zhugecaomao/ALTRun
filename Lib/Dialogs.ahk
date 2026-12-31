;===============================================================================
; Dialogs.ahk - the system color dialog, and a message with a heading (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Calls the Win32 ChooseColor common dialog directly; doesn't depend on the settings or the UI.
;
; Usage:
;   color   := ColorDialog.Choose(color, hwnd, &customColors, "full")
;   if (HeadingDialog.Show(title, heading, text, ["Yes", "No"], "Info", fontName) = 1)
;
; Naming: AutoHotkey names are case-insensitive, so the parameters of these classes deliberately avoid
; names like "color" / "ColorDialog" that would collide with class names or other identifiers.
; Path.Resolve() in Lib/Util.ahk once had a real bug because its parameter was called path (the same as the class Path);
; this is the lesson from it.
;===============================================================================

;===============================================================================
; ColorDialog - color dialog + RGB / BGR conversion
;-------------------------------------------------------------------------------
; Win32 color structures are in BGR byte order while AHK / HTML use RGB, so every color value exchanged with
; the Win32 API goes through RgbBgr() to swap the channels.
;===============================================================================
class ColorDialog {
    ; RGB <-> BGR (swaps the red and blue channels); Win32 color structures are all in BGR byte order
    static RgbBgr(rgbOrBgr) {
        rgbOrBgr := rgbOrBgr + 0
        return ((rgbOrBgr & 0xFF) << 16) | (rgbOrBgr & 0xFF00) | ((rgbOrBgr >> 16) & 0xFF)
    }

    ; output is always "0xRRGGBB"
    static Hex(rgbValue) {
        return Format("0x{:06X}", rgbValue & 0xFFFFFF)
    }

    ; Shows the system color dialog (ChooseColor).
    ; initColor    : initial color (RGB).
    ; ownerHwnd    : optional, owner window handle.
    ; customColors : optional array / Map (1..16) of custom colors, used for input and output.
    ; full         : true = full panel (with custom colors), false = basic panel.
    ; Returns -1 when the user cancels; otherwise the chosen color "0xRRGGBB", and customColors is updated.
    static Choose(initColor := 0, ownerHwnd := 0, &customColors := "", full := 1) {
        initColor := (initColor = "") ? 0 : initColor              ; empty means black
        panel := full ? 0x3 : 0x1                                  ; 0x3 = full panel, 0x1 = basic panel
        bgrColor := ColorDialog.RgbBgr(initColor)                  ; convert the input color, RGB -> BGR

        CUSTOM := Buffer(16 * 4, 0)                                 ; custom color buffer (16 colors, 4 bytes each)

        CHOOSECOLOR := Buffer(9 * A_PtrSize, 0)                     ; CHOOSECOLOR structure buffer
        size := CHOOSECOLOR.size

        if (IsObject(customColors)) {
            Loop 16 {
                if (customColors.Has(A_Index)) {
                    col := customColors[A_Index] = "" ? 0 : customColors[A_Index]  ; empty is treated as black
                    custBgr := ColorDialog.RgbBgr(col)
                    NumPut "UInt", custBgr, CUSTOM, ((A_Index - 1) * 4)
                }
            }
        }

        NumPut "UInt", size, CHOOSECOLOR, 0
        NumPut "UPtr", ownerHwnd, CHOOSECOLOR, A_PtrSize
        NumPut "UInt", bgrColor, CHOOSECOLOR, 3 * A_PtrSize
        NumPut "UInt", panel, CHOOSECOLOR, 5 * A_PtrSize
        NumPut "UPtr", CUSTOM.ptr, CHOOSECOLOR, 4 * A_PtrSize

        ret := DllCall("comdlg32\ChooseColor", "UPtr", CHOOSECOLOR.ptr, "UInt")

        if !ret
            return -1

        customColors := Array()
        Loop 16 {
            newCustBgr := NumGet(CUSTOM, (A_Index - 1) * 4, "UInt")
            customColors.InsertAt(A_Index, ColorDialog.Hex(ColorDialog.RgbBgr(newCustBgr)))
        }

        pickedBgr := NumGet(CHOOSECOLOR, 3 * A_PtrSize, "UInt")
        return ColorDialog.Hex(ColorDialog.RgbBgr(pickedBgr))       ; convert the output color, BGR -> RGB
    }
}

;===============================================================================
; HeadingDialog - a message with a heading in larger letters, in a font given: Windows chooses that of its own message boxes, for Chinese
; on an English Windows an old one without smooth edges
;===============================================================================
class HeadingDialog {
    ; buttons: their texts, the first is the default one; icon: "Info" / "Warning" / "". Returns the number of the button pressed, 0 for Esc
    ; or the close button. Ctrl+C copies the texts, as in a message box
    static Show(title, heading, text, buttons, icon := "", font := "Segoe UI") {
        pressed := 0, wide := buttons.Length > 2, buttonW := wide ? 150 : 90, textW := wide ? 470 : 380, left := (icon = "") ? 20 : 68
        press := (n, *) => (pressed := n, g.Destroy())
        g := Gui("+AlwaysOnTop -MinimizeBox -MaximizeBox", title), g.MarginX := 20, g.MarginY := 16
        if (icon != "")
            try g.AddPicture("xm ym w32 h32 Icon-" (icon = "Warning" ? 84 : 81), "imageres.dll")   ; those of Windows' own (LoadIcon gives the ones of Windows 7); without them: only the texts
        g.SetFont("s12 c003399", font), g.AddText("x" left " ym 0x80 w" textW, heading)   ; SS_NOPREFIX: & as it is
        g.SetFont("s10 cDefault"), g.AddText("y+10 0x80 w" textW, text)
        for label in buttons
            g.AddButton((A_Index = 1 ? "Default y+18" : "yp") " w" buttonW " x" (left + textW + 10 - (buttons.Length + 1 - A_Index) * (buttonW + 10)), label).OnEvent("Click", press.Bind(A_Index))
        g.OnEvent("Close", press.Bind(0)), g.OnEvent("Escape", press.Bind(0))
        copy := (wParam, lParam, msg, hwnd) => (wParam = 0x43 && GetKeyState("Ctrl") && DllCall("IsChild", "Ptr", window, "Ptr", hwnd)) ? (ClipboardData.Write(heading "`r`n`r`n" StrReplace(text, "`n", "`r`n")), 0) : ""
        window := g.Hwnd, OnMessage(0x100, copy)                            ; WM_KEYDOWN
        try Win.ShowOnScreen(g), WinWaitClose("ahk_id " window)
        finally OnMessage(0x100, copy, 0)
        return pressed
    }
}
