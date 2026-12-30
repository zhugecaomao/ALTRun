;===============================================================================
; Util.ahk - general helper functions
;-------------------------------------------------------------------------------
; Grouped into small classes by purpose; all pure functions that don't depend on the settings or the UI, so they are easy to test on their own.
;===============================================================================


;===============================================================================
; Path - path resolution
;-------------------------------------------------------------------------------
; Three forms are supported:
;   A_ScriptDir\x.txt   starts with an AHK built-in variable
;   %Temp%\x.txt        environment-variable placeholder
;   notepad.exe         bare program name (looked up in PATH)
;===============================================================================
class Path {
    static _varCache := ""

    ; A UNC path, or a drive letter Windows calls a network drive (GetDriveType doesn't touch the network; each letter
    ; is asked once)
    static IsRemote(target) {
        static drives := Map()
        if (SubStr(target, 1, 2) = "\\")
            return true
        if !TextTools.Match(target, "^([A-Za-z]):", &match)
            return false
        letter := StrUpper(match[1])
        if !drives.Has(letter)
            drives[letter] := DllCall("GetDriveTypeW", "WStr", letter ":\", "UInt") = 4      ; DRIVE_REMOTE
        return drives[letter]
    }

    ; Only what looks like an extension counts (1-6 letters / digits, at least one letter: pdf, docx, dwg, sldprt):
    ; folders with a dot in the name such as "26. Main Street (A)", "10.Project-2310", "Design.2019" have none
    static Extension(path) {
        SplitPath(RTrim(path, "\/"), , , &ext)
        return (TextTools.Match(ext, "^(?=.*[A-Za-z])[A-Za-z0-9]{1,6}$") || ext = "appref-ms") ? ext : ""
    }

    ; The built-in variable table is filled on first use (reading it at start-up slows a cold start)
    static _Vars() {
        if (Path._varCache != "")
            return Path._varCache
        Path._varCache := Map(
            "A_ScriptDir"      , A_ScriptDir,
            "A_Temp"           , A_Temp,
            "A_Startup"        , A_Startup,
            "A_StartMenu"      , A_StartMenu,
            "A_Programs"       , A_Programs,
            "A_AppData"        , A_AppData,
            "A_Desktop"        , A_Desktop,
            "A_DesktopCommon"  , A_DesktopCommon,
            "A_MyDocuments"    , A_MyDocuments,
            "A_ProgramFiles"   , A_ProgramFiles,
            "A_ProgramsCommon" , A_ProgramsCommon,
            "A_StartupCommon"  , A_StartupCommon,
            "A_StartMenuCommon", A_StartMenuCommon,
            "A_WinDir"         , A_WinDir
        )
        return Path._varCache
    }

    ; A folder path the user wrote -> full path: expands %environment variables% and built-in variables starting with A_; relative paths start from base.
    ; Without a backslash at the end, so that "\name" can follow: a drive root is "D:" (WithRoot for the folder itself)
    static Full(raw, base := A_ScriptDir) {
        raw := Trim(raw)
        if (InStr(raw, "A_") = 1)
            raw := Path.Resolve(raw)
        raw := Path.ExpandEnv(raw)
        if !TextTools.Match(raw, "^([A-Za-z]:|\\\\)")
            raw := RTrim(base, "\") "\" raw
        raw := Path.WithRoot(raw)
        buf := Buffer(32767 * 2)
        if DllCall("GetFullPathNameW", "WStr", raw, "UInt", 32767, "Ptr", buf, "Ptr", 0, "UInt")
            raw := StrGet(buf)
        return RTrim(raw, "\")
    }

    ; "D:" -> "D:\", others as they are: to Windows "D:" alone is the folder this process is in on that drive (ALTRun's own when it runs from there)
    static WithRoot(folder) => TextTools.Match(folder, "^[A-Za-z]:$") ? folder "\" : folder

    ; %Environment variables% expanded (%OneDrive%, %LocalAppData%, %ProgramFiles%...); unknown ones stay as they are
    static ExpandEnv(text) {
        if !InStr(text, "%")
            return text
        size := DllCall("ExpandEnvironmentStringsW", "WStr", text, "Ptr", 0, "UInt", 0, "UInt")
        buf := Buffer(size * 2)
        DllCall("ExpandEnvironmentStringsW", "WStr", text, "Ptr", buf, "UInt", size, "UInt")
        return StrGet(buf)
    }

    ; The name of the first %variable% in text that isn't an environment variable on this PC ("" = all are): ExpandEnv leaves
    ; those as they are, so "%OneDrive%\ALTRun" on a PC without OneDrive would become a folder named "%OneDrive%"
    static MissingEnv(text) {
        pos := 1
        while (pos := TextTools.Match(text, "%([^%\\/:*?`"<>|]+)%", &m, pos)) {
            if (EnvGet(m[1]) = "")
                return m[1]
            pos += m.Len
        }
        return ""
    }

    ; Whether a full path can be offered without waiting: local paths are checked (FileExist), paths on the network (\\server\share,
    ; a mapped network drive) are taken as they are, since FileExist waits for the network timeout when the server is offline
    ; (seconds). For lists such as the actions panel; the action itself reports a path that turns out to be missing
    static ExistsOrRemote(fullPath) {
        if TextTools.Match(fullPath, "^\\\\[^\\]+\\")
            return true
        if !TextTools.Match(fullPath, "^[A-Za-z]:")
            return FileExist(fullPath) != ""
        if (DllCall("GetDriveTypeW", "Str", SubStr(fullPath, 1, 2) "\", "UInt") = 4)   ; DRIVE_REMOTE: answers without the network
            return true
        return FileExist(fullPath) != ""
    }

    ; The full path of a program registered under App Paths (chrome, winword.exe...: names that Run finds without PATH),
    ; "" when it isn't registered. name has no extension -> .exe, as ShellExecute does
    static AppPath(name) {
        SplitPath(name, , , &ext)
        if (ext = "")
            name .= ".exe"
        for root in ["HKCU", "HKLM"]
            try if ((registered := Trim(RegRead(root "\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\" name, ""), ' "`t')) != "")
                return Path.ExpandEnv(registered)                               ; often REG_EXPAND_SZ (%ProgramFiles%\...)
        return ""
    }

    ; Whether files can be written in this folder (tries to create a temporary file and delete it)
    static IsWritable(dir) {
        probe := dir "\ALTRun.write-test.tmp"
        try {
            FileAppend("", probe)
            FileDelete(probe)
            return true
        }
        return false
    }

    ; To an absolute path. keepRunAs = true keeps the "*RunAs " prefix (used when actually running it)
    ; Note: the parameter must not be called path. AHK names are case-insensitive, so "path" and the class name "Path"
    ; are the same identifier, and every Path.xxx self-reference in the method body would read the parameter instead.
    static Resolve(raw, keepRunAs := false) {
        raw := Trim(raw)
        if (raw = "")
            return ""

        if (!keepRunAs)
            raw := StrReplace(raw, "*RunAs ", "")

        vars := Path._Vars()

        ; Like "A_ScriptDir\sub\x.exe": it must start with A_, otherwise something like "Plot A_IGLS" would be mistaken for one
        if (InStr(raw, "A_") = 1) {
            if (InStr(raw, "\")) {
                parts := StrSplit(raw, "\",, 2)
                if (vars.Has(parts[1]))
                    raw := vars[parts[1]] "\" (parts.Has(2) ? parts[2] : "")
            } else if (vars.Has(raw)) {
                raw := vars[raw]
            }
        }

        ; %environment variables%: all of them (only %Temp%, %OneDrive%, %AppData% and %UserProfile% before)
        raw := Path.ExpandEnv(raw)

        ; Bare file name: search PATH; without an extension look for .exe ("notepad" -> notepad.exe)
        ; Check for "\" first: a full path doesn't touch the disk (FileExist hangs when a network drive is disconnected)
        if (!InStr(raw, "\") && !FileExist(raw)) {
            buf := Buffer(260 * 2)
            if DllCall("kernel32\SearchPathW", "Ptr", 0, "WStr", raw, "WStr", ".exe",
                       "UInt", buf.Size // 2, "Ptr", buf, "Ptr", 0)
                raw := StrGet(buf, "UTF-16")
        }
        return raw
    }

    ; Opens a text file with the default program for its type (e.g. .log set to open with Notepad4), or Notepad if that fails.
    ; Only for types whose default action is viewing (.log .txt): scripts (.ahk .bat) run by default, .json often has no association.
    ; runner is passed only by tests (instead of Run)
    static OpenText(file, runner := "") {
        runner := IsObject(runner) ? runner : Run
        try
            runner('"' file '"')
        catch
            runner('notepad.exe "' file '"')
    }

    static Leaf(path) {
        SplitPath(path, &name)
        return name != "" ? name : path
    }

    ; A long path shortened for a menu or a hint: the root and the last folder, the middle left out ("Q:\…\13. Reports").
    ; Paths up to maxLen characters stay as they are; a last folder that is itself too long is cut with "…"
    static Compact(fullPath, maxLen := 40) {
        if (StrLen(fullPath) <= maxLen)
            return fullPath
        trimmed := RTrim(fullPath, "\")
        root := TextTools.Match(trimmed, "^(\\\\[^\\]+\\[^\\]+\\|[A-Za-z]:\\)", &m) ? m[1] : ""
        last := Path.Leaf(trimmed)
        dots := Chr(0x2026), room := maxLen - StrLen(root) - 2              ; "…\"
        if (StrLen(last) > room)
            last := SubStr(last, 1, Max(room - 1, 1)) dots
        return root dots "\" last
    }
}


;===============================================================================
; Win - small window helpers
;===============================================================================
class Win {
    ; The color option of gray text (secondary text, hints) for Gui: Windows' own gray text color (COLOR_GRAYTEXT), darker than "Gray"
    ; (#808080) on Windows 10 / 11, so small text reads better, and it follows high contrast themes
    static GrayText {
        get {
            bgr := DllCall("GetSysColor", "Int", 17, "UInt")
            return "c" Format("{:06X}", ((bgr & 0xFF) << 16) | (bgr & 0xFF00) | ((bgr >> 16) & 0xFF))
        }
    }

    ; A multi-line Edit shows only `r`n as a line break. Text with Unix (`n) or old Mac (`r) line breaks - browsers put text from web pages
    ; (ChatGPT) on the clipboard with `n alone - shows on one line while its breaks are still there, unseen; lines then added by hand
    ; to fix the look came out doubled once saved (Value turns each `r`n into `n: "\n\n" pasted + two Enters = four line breaks).
    ; After each change, any lone `n or `r becomes `r`n, keeping the selection. Typing never makes one (Enter gives `r`n), so this
    ; acts only on a paste or a drop; the paste can't be undone then (setting the text clears the Edit's undo)
    static FixLineBreaks(edit) {
        edit.OnEvent("Change", (ctrl, *) => Win.NormalizeLineBreaks(ctrl.Hwnd))
    }

    ; Lone `n / `r in the Edit's text (WM_GETTEXT: Value would hide `n) -> `r`n, the selection moved with the text; true when changed
    static NormalizeLineBreaks(hwnd) {
        raw := ControlGetText(hwnd)
        if !TextTools.Match(raw, "\r(?!\n)|(?<!\r)\n")
            return false
        start := Buffer(4, 0), end := Buffer(4, 0)
        SendMessage(0xB0, start.Ptr, end.Ptr, hwnd)                         ; EM_GETSEL
        selStart := NumGet(start, "UInt"), selEnd := NumGet(end, "UInt")
        before := (offset) => StrLen(Win.CrLf(SubStr(raw, 1, offset)))     ; a break split at the offset counts as it was before
        newStart := before(selStart), newEnd := before(selEnd)
        if (selStart > 0 && SubStr(raw, selStart, 2) = "`r`n")              ; the offset between `r and `n: keep it after the pair
            newStart := before(selStart + 1)
        if (selEnd > 0 && SubStr(raw, selEnd, 2) = "`r`n")
            newEnd := before(selEnd + 1)
        DllCall("SetWindowText", "Ptr", hwnd, "Str", Win.CrLf(raw))
        SendMessage(0xB1, newStart, newEnd, hwnd)                           ; EM_SETSEL
        SendMessage(0xB7, 0, 0, hwnd)                                       ; EM_SCROLLCARET
        return true
    }

    static CrLf(text) => TextTools.Replace(text, "\r\n|\r|\n", "`r`n")

    ; Windows 11 rounded corners
    static SetCorner(hwnd, rounded := true) {
        static ATTR := 33, ROUND := 2, SQUARE := 1
        try DllCall("dwmapi\DwmSetWindowAttribute", "Ptr", hwnd, "UInt", ATTR,
                    "Int*", rounded ? ROUND : SQUARE, "UInt", 4)
    }

    ; Another program's window can hang for seconds. AutoHotkey's ControlGetText, ControlSetText and WinGetText wait 5 s for each control
    ; then, ControlFocus and WinRestore until it goes on, and ALTRun hangs with it. These have a time limit; NoAnswer when it was reached
    class NoAnswer extends Error {
    }

    static Answers(hwnd, ms := 500) => Win.SendWithin(hwnd, 0, 0, 0, ms)    ; WM_NULL

    ; SendMessage with a time limit in ms: true when the window handled it
    static SendWithin(hwnd, msg, wParam, lParam, ms) {
        started := A_TickCount
        answered := DllCall("SendMessageTimeoutW", "Ptr", hwnd, "UInt", msg, "Ptr", wParam, "Ptr", lParam, "UInt", 0, "UInt", ms, "Ptr*", 0) != 0
        if (Logger.Enabled && A_TickCount - started > 200)
            Logger.Debug(Format("Perf: slow window: message 0x{:X} {} after {} ms", msg, answered ? "answered" : "not answered", A_TickCount - started))
        return answered
    }

    static ReadText(control, ms := 500) {
        text := Buffer(65536, 0)
        if !Win.SendWithin(control, 0xD, 32768, text, ms)                   ; WM_GETTEXT
            throw Win.NoAnswer("the window doesn't answer")
        return StrGet(text, "UTF-16")
    }

    static PutText(control, text, ms := 500) {
        if !Win.SendWithin(control, 0xC, 0, StrPtr(text), ms)               ; WM_SETTEXT
            throw Win.NoAnswer("the window doesn't answer")
    }

    ; The window in front, restored when it is minimized. A hung one is only asked to restore itself, which it does once it goes on
    static BringToFront(hwnd) {
        if (WinGetMinMax("ahk_id " hwnd) = -1) {
            if !Win.Answers(hwnd) {
                DllCall("ShowWindowAsync", "Ptr", hwnd, "Int", 9)           ; SW_RESTORE
                return DllCall("SetForegroundWindow", "Ptr", hwnd)          ; (WinActivate would restore it itself, and wait)
            }
            WinRestore("ahk_id " hwnd)
        }
        WinActivate("ahk_id " hwnd)
    }

    ; A ListView whose clicks act at once: call it before its other events are set. While the button is down the list captures the mouse
    ; and waits for the release in a loop of its own. A script thread that runs meanwhile (a timer) can take that message instead: the
    ; list then waited on, and the click came only with the next one (Windows CI, 2026-12-26: 9 of 640 clicks in the dialog panel, 43
    ; of 320 with a busy timer). Normally the script never sees the release before the click: when it does, the list's capture is
    ; released, which ends its loop with the click (63 of 63). The release posted or sent to it again, or a real one, didn't
    static ReleaseMs := 15, ReleaseTries := 20
    static _listDown := Map()                                               ; list -> 1 from the press until the list tells of a click or a drag
    static _waiting := "", _releaseTimer := ""                              ; the list whose release was taken: {Hwnd, Tries}
    static KeepClicks(list) {
        hwnd := list.Hwnd
        for known in [Win._listDown*]
            if !DllCall("IsWindow", "Ptr", known)
                Win._listDown.Delete(known)
        Win._listDown[hwnd] := 0
        for code in [-2, -3, -109]                                          ; NM_CLICK, NM_DBLCLK, LVN_BEGINDRAG
            list.OnNotify(code, (*) => (Win._listDown[hwnd] := 0, ""))
        if IsObject(Win._releaseTimer)
            return
        Win._releaseTimer := () => Win._EndWait()
        OnMessage(0x201, (wParam, lParam, msg, hwnd) => (Win._listDown.Has(hwnd) ? Win._listDown[hwnd] := 1 : 0, ""))   ; WM_LBUTTONDOWN
        OnMessage(0x202, (wParam, lParam, msg, hwnd) => (Win._ReleaseTaken(hwnd), ""))                                  ; WM_LBUTTONUP
    }

    static _ReleaseTaken(hwnd) {
        if !Win._listDown.Get(hwnd, 0)
            return
        Win._waiting := {Hwnd: hwnd, Tries: 0}
        SetTimer(Win._releaseTimer, Win.ReleaseMs)
    }

    static _EndWait() {
        waiting := Win._waiting
        if (!IsObject(waiting) || !Win._listDown.Get(waiting.Hwnd, 0) || ++waiting.Tries > Win.ReleaseTries
            || GetKeyState("LButton") || GetKeyState("RButton")) {          ; the click came, or a button is down again (either: they can be swapped)
            Win._waiting := ""
            return SetTimer(Win._releaseTimer, 0)
        }
        if (DllCall("GetCapture", "Ptr") = waiting.Hwnd)
            DllCall("ReleaseCapture")
    }

    ; Width of one line of text in a control (pixels, in the control's own font)
    ; The real height of one ListView row (pixels): measured by adding a row for a moment (LVM_GETITEMRECT); fallback if that fails
    static ListRowHeight(list, fallback) {
        added := !list.GetCount() && list.Add()
        rect := Buffer(16, 0)                                               ; left = LVIR_BOUNDS (0)
        height := SendMessage(0x100E, 0, rect.Ptr, list.Hwnd) ? NumGet(rect, 12, "Int") - NumGet(rect, 4, "Int") : 0   ; LVM_GETITEMRECT
        if added
            list.Delete()
        return (height > 0) ? height : fallback
    }

    ; The control font's {Ascent: baseline to top, Cap: height of a capital H} (pixels); both 0 if they can't be measured
    static CapMetrics(hwnd) {
        result := {Ascent: 0, Cap: 0}
        hdc := DllCall("GetDC", "Ptr", hwnd, "Ptr")
        font := SendMessage(0x31, 0, 0, hwnd)                               ; WM_GETFONT
        old := DllCall("SelectObject", "Ptr", hdc, "Ptr", font, "Ptr")
        tm := Buffer(60, 0)                                                 ; TEXTMETRICW
        if DllCall("GetTextMetricsW", "Ptr", hdc, "Ptr", tm)
            result.Ascent := NumGet(tm, 4, "Int")
        gm := Buffer(20, 0), mat := Buffer(16, 0)                           ; GLYPHMETRICS, MAT2 (identity matrix)
        NumPut("Short", 1, mat, 2), NumPut("Short", 1, mat, 14)
        if (DllCall("GetGlyphOutlineW", "Ptr", hdc, "UInt", Ord("H"), "UInt", 0, "Ptr", gm, "UInt", 0, "Ptr", 0, "Ptr", mat, "UInt") != 0xFFFFFFFF)
            result.Cap := NumGet(gm, 12, "Int")                             ; gmptGlyphOrigin.y: how far the top of the glyph is above the baseline
        DllCall("SelectObject", "Ptr", hdc, "Ptr", old)
        DllCall("ReleaseDC", "Ptr", hwnd, "Ptr", hdc)
        return result
    }

    static TextExtent(hwnd, text) {
        hdc := DllCall("GetDC", "Ptr", hwnd, "Ptr")
        font := SendMessage(0x31, 0, 0, hwnd)                               ; WM_GETFONT
        old := DllCall("SelectObject", "Ptr", hdc, "Ptr", font, "Ptr")
        size := Buffer(8, 0)
        DllCall("GetTextExtentPoint32W", "Ptr", hdc, "WStr", text, "Int", StrLen(text), "Ptr", size)
        DllCall("SelectObject", "Ptr", hdc, "Ptr", old)
        DllCall("ReleaseDC", "Ptr", hwnd, "Ptr", hdc)
        return NumGet(size, 0, "Int")
    }

    ; Height of text wrapped at width (both in pixels), measured the way a Text control draws it (DrawText with DT_WORDBREAK)
    static TextHeight(hwnd, text, width) {
        hdc := DllCall("GetDC", "Ptr", hwnd, "Ptr")
        font := SendMessage(0x31, 0, 0, hwnd)                               ; WM_GETFONT
        old := DllCall("SelectObject", "Ptr", hdc, "Ptr", font, "Ptr")
        rect := Buffer(16, 0)
        NumPut("Int", width, rect, 8)
        DllCall("DrawTextW", "Ptr", hdc, "WStr", text, "Int", -1, "Ptr", rect, "UInt", 0x450)   ; DT_CALCRECT | DT_EXPANDTABS | DT_WORDBREAK
        DllCall("SelectObject", "Ptr", hdc, "Ptr", old)
        DllCall("ReleaseDC", "Ptr", hwnd, "Ptr", hdc)
        return NumGet(rect, 12, "Int")
    }

    ; Windows 11 window border color, color as "RRGGBB"
    static SetBorderColor(hwnd, color) {
        static ATTR := 34
        bgr := Win.ColorToBgr(color)
        try DllCall("dwmapi\DwmSetWindowAttribute", "Ptr", hwnd, "UInt", ATTR,
                    "UInt*", bgr, "UInt", 4)
    }

    ; Whether a font is installed, by its name as Windows lists it (e.g. "Segoe UI Variable Text", "Microsoft YaHei UI Light"):
    ; without it Windows substitutes another font, whose name GetTextFace gives. Asked once per name
    static FontInstalled(name) {
        static known := Map()
        if known.Has(name)
            return known[name]
        hdc := DllCall("CreateCompatibleDC", "Ptr", 0, "Ptr")
        hFont := DllCall("CreateFontW", "Int", -16, "Int", 0, "Int", 0, "Int", 0, "Int", 400, "UInt", 0, "UInt", 0, "UInt", 0
                       , "UInt", 1, "UInt", 0, "UInt", 0, "UInt", 0, "UInt", 0, "Str", name, "Ptr")
        old := DllCall("SelectObject", "Ptr", hdc, "Ptr", hFont, "Ptr")
        face := Buffer(64 * 2, 0)
        DllCall("GetTextFaceW", "Ptr", hdc, "Int", 64, "Ptr", face)
        DllCall("SelectObject", "Ptr", hdc, "Ptr", old)
        DllCall("DeleteObject", "Ptr", hFont)
        DllCall("DeleteDC", "Ptr", hdc)
        return known[name] := (StrGet(face, "UTF-16") = name)
    }

    ; "RRGGBB" / "#RRGGBB" -> 0x00BBGGRR as GDI uses it
    static ColorToBgr(color) {
        color := LTrim(color, "#")
        rgb := Integer("0x" color)
        return ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | ((rgb >> 16) & 0xFF)
    }

    ; An antialiased filled rounded rectangle (selected row, theme thumbnails): GDI's RoundRect draws arcs on whole pixels, so the
    ; corners are jagged; GDI+ fills an antialiased path that blends into the background. right / bottom are exclusive (as in FillRect);
    ; PixelOffsetModeHalf puts integer coordinates on pixel edges, so straight edges stay sharp. Falls back to RoundRect without GDI+
    static FillRoundRect(hdc, left, top, right, bottom, radius, bgr) {
        w := right - left, h := bottom - top
        if (w <= 0 || h <= 0)
            return
        d := Min(radius * 2, w, h), graphics := 0, shape := 0, brush := 0
        if (d > 0 && ClipboardData.StartGdiplus() && !DllCall("gdiplus\GdipCreateFromHDC", "Ptr", hdc, "Ptr*", &graphics) && graphics) {
            DllCall("gdiplus\GdipSetSmoothingMode", "Ptr", graphics, "Int", 4)        ; SmoothingModeAntiAlias
            DllCall("gdiplus\GdipSetPixelOffsetMode", "Ptr", graphics, "Int", 4)      ; PixelOffsetModeHalf
            DllCall("gdiplus\GdipCreatePath", "Int", 0, "Ptr*", &shape)
            for arc in [[left, top, 180], [right - d, top, 270], [right - d, bottom - d, 0], [left, bottom - d, 90]]
                DllCall("gdiplus\GdipAddPathArc", "Ptr", shape, "Float", arc[1], "Float", arc[2], "Float", d, "Float", d, "Float", arc[3], "Float", 90)
            DllCall("gdiplus\GdipClosePathFigure", "Ptr", shape)
            argb := 0xFF000000 | ((bgr & 0xFF) << 16) | (bgr & 0xFF00) | ((bgr >> 16) & 0xFF)
            DllCall("gdiplus\GdipCreateSolidFill", "UInt", argb, "Ptr*", &brush)
            DllCall("gdiplus\GdipFillPath", "Ptr", graphics, "Ptr", brush, "Ptr", shape)
            DllCall("gdiplus\GdipDeleteBrush", "Ptr", brush)
            DllCall("gdiplus\GdipDeletePath", "Ptr", shape)
            DllCall("gdiplus\GdipDeleteGraphics", "Ptr", graphics)
            return
        }
        brush := DllCall("CreateSolidBrush", "UInt", bgr, "Ptr")
        oldBrush := DllCall("SelectObject", "Ptr", hdc, "Ptr", brush, "Ptr")
        oldPen := DllCall("SelectObject", "Ptr", hdc, "Ptr", DllCall("GetStockObject", "Int", 8, "Ptr"), "Ptr")   ; NULL_PEN
        DllCall("RoundRect", "Ptr", hdc, "Int", left, "Int", top, "Int", right + 1, "Int", bottom + 1, "Int", d, "Int", d)
        DllCall("SelectObject", "Ptr", hdc, "Ptr", oldPen)
        DllCall("SelectObject", "Ptr", hdc, "Ptr", oldBrush)
        DllCall("DeleteObject", "Ptr", brush)
    }

    ; Scales a pixel value by the system DPI (windows are created with -DPIScale and scale themselves)
    static Scale(px) {
        return Round(px * A_ScreenDPI / 96)
    }

    ; Work area of the monitor under the mouse, as {Left, Top, Right, Bottom}
    static WorkAreaAtMouse() {
        CoordMode("Mouse", "Screen")
        MouseGetPos(&mouseX, &mouseY)
        return Win.WorkAreaAt(mouseX, mouseY)
    }

    ; Work area of the monitor that contains screen point (x, y); the primary monitor if it is on none
    static WorkAreaAt(x, y) {
        Loop MonitorGetCount() {
            MonitorGet(A_Index, &left, &top, &right, &bottom)
            if (x >= left && x < right && y >= top && y < bottom)
                return Win.WorkArea(A_Index)
        }
        return Win.WorkArea(MonitorGetPrimary())
    }

    ; Work area of the monitor under the window's center; "" if the window doesn't exist
    static WorkAreaOfWindow(hwnd) {
        if !hwnd
            return ""
        try WinGetPos(&x, &y, &w, &h, "ahk_id " hwnd)
        catch
            return ""
        return Win.WorkAreaAt(x + w // 2, y + h // 2)
    }

    ; A window's rectangle {Left, Top, Right, Bottom} in physical pixels: GetWindowRect while this thread is per-monitor DPI aware
    ; for a moment (WinGetPos gives coordinates scaled to ALTRun's system DPI on a monitor with another scale).
    ; "" before Windows 10 1607 (no SetThreadDpiAwarenessContext) or when the window is gone
    static PhysicalWindowRect(hwnd) {
        static PER_MONITOR_AWARE_V2 := -4
        try previous := DllCall("SetThreadDpiAwarenessContext", "Ptr", PER_MONITOR_AWARE_V2, "Ptr")
        catch
            return ""
        if !previous
            return ""
        try {
            rect := Buffer(16, 0)
            if !DllCall("GetWindowRect", "Ptr", hwnd, "Ptr", rect)
                return ""
            return {Left: NumGet(rect, 0, "Int"), Top: NumGet(rect, 4, "Int"), Right: NumGet(rect, 8, "Int"), Bottom: NumGet(rect, 12, "Int")}
        } finally DllCall("SetThreadDpiAwarenessContext", "Ptr", previous, "Ptr")
    }

    static WorkArea(monitor) {
        MonitorGetWorkArea(monitor, &left, &top, &right, &bottom)
        return {Left: left, Top: top, Right: right, Bottom: bottom}
    }

    ; Shows a modal dialog where it fits: laid out hidden first, in the middle of its owner (AutoHotkey puts it in the middle of the primary
    ; monitor, whichever one the owner is on), moved onto the work area if it sticks out, then shown. A dialog taller than a small or scaled screen (1366x768, #692) otherwise opened with OK / Cancel below the taskbar
    static ShowOnScreen(g) {
        hwnd := g.Hwnd
        opens := !DllCall("IsWindowVisible", "Ptr", hwnd), g.Show("Hide")
        if opens                                                            ; (Window Info may be open already: it stays where it is)
            Win.CenterOnOwner(hwnd)
        Win.KeepOnScreen(hwnd)
        try g.Show()                                                        ; closed meanwhile (a timer): nothing left to show
    }

    ; Work area of the screen a window without an owner is opened from, "" when not known: a function, set by the search window (SearchWindow.Create)
    static OpenerArea := () => ""

    ; The work area for a window without an owner: of the search window it was opened from, else (a hotkey) of the active window; "" = neither
    static AreaForWindow() {
        area := Win.OpenerArea.Call()
        return IsObject(area) ? area : Win.WorkAreaOfWindow(DllCall("GetForegroundWindow", "Ptr"))
    }

    ; A hidden window to the middle of its owner; without one on the screen, of area (default: AreaForWindow)
    static CenterOnOwner(hwnd, area := "") {
        owner := DllCall("GetWindow", "Ptr", hwnd, "UInt", 4, "Ptr"), rect := Buffer(16, 0)   ; GW_OWNER
        if (owner && DllCall("IsWindowVisible", "Ptr", owner) && !DllCall("IsIconic", "Ptr", owner) && DllCall("GetWindowRect", "Ptr", owner, "Ptr", rect))
            area := {Left: NumGet(rect, 0, "Int"), Top: NumGet(rect, 4, "Int"), Right: NumGet(rect, 8, "Int"), Bottom: NumGet(rect, 12, "Int")}
        else if (!IsObject(area) && !IsObject(area := Win.AreaForWindow()))
            return
        DllCall("GetWindowRect", "Ptr", hwnd, "Ptr", rect), w := NumGet(rect, 8, "Int") - NumGet(rect, 0, "Int"), h := NumGet(rect, 12, "Int") - NumGet(rect, 4, "Int")
        DllCall("SetWindowPos", "Ptr", hwnd, "Ptr", 0, "Int", (area.Left + area.Right - w) // 2, "Int", (area.Top + area.Bottom - h) // 2, "Int", 0, "Int", 0, "UInt", 0x15)   ; SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE
    }

    ; Moves a window (also a hidden one) onto the work area of its monitor when part of it is off it; true = moved
    static KeepOnScreen(hwnd) {
        rect := Buffer(16, 0)
        if !DllCall("GetWindowRect", "Ptr", hwnd, "Ptr", rect)
            return false
        x := NumGet(rect, 0, "Int"), y := NumGet(rect, 4, "Int"), w := NumGet(rect, 8, "Int") - x, h := NumGet(rect, 12, "Int") - y
        pos := Win.FitOnScreen(x, y, w, h, Win.WorkAreaAt(x + w // 2, y + h // 2))
        if (pos.X = x && pos.Y = y)
            return false
        return DllCall("SetWindowPos", "Ptr", hwnd, "Ptr", 0, "Int", pos.X, "Int", pos.Y, "Int", 0, "Int", 0, "UInt", 0x15) != 0   ; SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE
    }

    ; Where a w x h window at (x, y) goes so it is on area {Left, Top, Right, Bottom}: moved in by what sticks out; when it is larger
    ; than the area, its top-left (the title bar) stays on it
    static FitOnScreen(x, y, w, h, area) => {X: Max(area.Left, Min(x, area.Right - w)), Y: Max(area.Top, Min(y, area.Bottom - h))}

    ; Switch to an English input language (US keyboard layout)
    static SwitchToEnglishIME() {
        try DllCall("ActivateKeyboardLayout", "UInt", 0x04090409, "UInt", 0)
    }

    ; Switches the foreground window to the next installed input language (like Win+Space); returns the new one (HKL), 0 with only one
    static NextInputLanguage() {
        if !(hwnd := WinExist("A"))
            return 0
        count := DllCall("GetKeyboardLayoutList", "Int", 0, "Ptr", 0, "Int")
        if (count < 2)
            return 0
        buf := Buffer(count * A_PtrSize)
        DllCall("GetKeyboardLayoutList", "Int", count, "Ptr", buf, "Int")
        layouts := []
        Loop count
            layouts.Push(NumGet(buf, (A_Index - 1) * A_PtrSize, "Ptr"))
        current := Win.KeyboardLayout(hwnd)
        next := Win.NextLayout(layouts, current)
        ; When the foreground is ALTRun's own window (e.g. the search window), switch directly: 2026-10 report that CapsLock couldn't switch
        ; to Chinese in the search window (with "switch to English when shown" on, the window had switched to English with
        ; ActivateKeyboardLayout), and the message sent to our own window had no effect. Like restoring on hide (SearchInputLanguage.Restore), use ActivateKeyboardLayout
        own := DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt") = DllCall("GetCurrentThreadId", "UInt")
        if own {
            try DllCall("ActivateKeyboardLayout", "Ptr", next, "UInt", 0)
        } else {
            try PostMessage(0x50, 0, next, , "ahk_id " hwnd)               ; WM_INPUTLANGCHANGEREQUEST: ask the foreground window to switch
        }
        if Logger.Enabled
            Logger.Debug(Format("Input language: {:08X} -> {:08X} ({}), now {:08X}", current & 0xFFFFFFFF, next & 0xFFFFFFFF
                , own ? "ALTRun window" : "posted", Win.KeyboardLayout(hwnd) & 0xFFFFFFFF))   ; While sending, now is still the old one (the other window switches a little later)
        return next
    }

    ; The one after current in layouts (after the last, the first again); the first if current isn't in it
    static NextLayout(layouts, current) {
        for index, layout in layouts
            if (layout = current)
                return layouts[Mod(index, layouts.Length) + 1]
        return layouts.Length ? layouts[1] : 0
    }

    ; Toggles the Chinese / English mode of the input method in the foreground window (like Shift in Microsoft Pinyin). true = a toggle was sent (false when the window has no input method).
    ; Chinese = open the IME + add the native bit to the conversion mode; English = remove the native bit + close the IME. Both are set because input methods differ:
    ; WeChat IME only reacts to open / close; changing only the conversion mode leaves its Chinese / English indicator as it is (log of #154, 2026-10).
    ; After each toggle the reading and the side it went to are kept; if the next reading is unchanged, that is used (for IMEs whose reading doesn't follow), see ImeTarget
    static _imeLast := Map()                                                ; window -> {Open, Conv: reading after the toggle, Chinese: switched to Chinese}
    static ToggleImeMode() {
        if !(hwnd := WinExist("A")) || !(imeWnd := Win.ImeWindow(hwnd))
            return false
        before := Win.ImeState(imeWnd)
        open := before.Open, conv := before.Conv
        last := Win._imeLast.Has(hwnd) ? Win._imeLast[hwnd] : ""
        plan := Win.ImeTarget(open, conv, last)
        Win.SetImeState(imeWnd, plan.Open, plan.Conv)
        after := Win.ImeState(imeWnd)
        after.Chinese := plan.Chinese
        if (Win._imeLast.Count > 50)                                        ; only the windows used recently are kept
            Win._imeLast := Map()
        Win._imeLast[hwnd] := after
        if Logger.Enabled
            Logger.Debug(Format("IME mode: open {} conv 0x{:X}{} -> {} (set open {}, conv 0x{:X}), now open {} conv 0x{:X}"
                , open, conv, plan.Remembered ? " (readings unchanged, using the last switch)" : "", plan.Chinese ? "Chinese" : "English"
                , plan.Open, plan.Conv, after.Open, after.Conv))
        return true
    }

    ; The IME window of the window's focused control (or the window itself), for WM_IME_CONTROL; 0 if not found
    static ImeWindow(hwnd) {
        focus := (guiThread := Win.GuiThreadInfo(hwnd)) ? guiThread.Focus : 0
        return DllCall("imm32\ImmGetDefaultIMEWnd", "Ptr", focus ? focus : hwnd, "Ptr")
    }

    ; The GUI state of the window's thread (GUITHREADINFO): {Flags, Active, Focus, Capture, Caret, CaretY, MenuOrMove}, "" when it can't be read
    ; (no window: thread 0 would mean the foreground thread). MenuOrMove: the thread is in a move / size or menu loop
    ; (GUI_INMOVESIZE | GUI_INMENUMODE | GUI_SYSTEMMENUMODE | GUI_POPUPMENUMODE), which takes the keys and the mouse meanwhile
    static GuiThreadInfo(hwnd) {
        info := Buffer(24 + 6 * A_PtrSize, 0)                                ; cbSize, flags, 6 window handles, the caret's RECT
        NumPut("UInt", info.Size, info)
        if !(hwnd && (threadId := DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt"))
            && DllCall("GetGUIThreadInfo", "UInt", threadId, "Ptr", info))
            return ""
        flags := NumGet(info, 4, "UInt")
        return {Flags: flags, Active: NumGet(info, 8, "Ptr"), Focus: NumGet(info, 8 + A_PtrSize, "Ptr"), Capture: NumGet(info, 8 + 2 * A_PtrSize, "Ptr")
            , Caret: NumGet(info, 8 + 5 * A_PtrSize, "Ptr"), CaretY: NumGet(info, 12 + 6 * A_PtrSize, "Int"), MenuOrMove: (flags & 0x1E) != 0}
    }

    ; The IME's current {Open: open status, Conv: conversion mode}
    static ImeState(imeWnd) {
        return {Open: Win._ImeControl(imeWnd, 5), Conv: Win._ImeControl(imeWnd, 1)}    ; IMC_GETOPENSTATUS, IMC_GETCONVERSIONMODE
    }

    ; Sets the IME's open status and conversion mode, in the order given by ImeSteps
    static SetImeState(imeWnd, open, conv) {
        for step in Win.ImeSteps(open, conv)
            Win._ImeControl(imeWnd, step[1], step[2])
    }

    ; The [WM_IME_CONTROL command, value] pairs to send: when opening, open first and then set the mode (some IMEs reset the mode on open); when closing, set the mode first and then close
    static ImeSteps(open, conv) {
        static IMC_SETCONVERSIONMODE := 2, IMC_SETOPENSTATUS := 6
        if open
            return [[IMC_SETOPENSTATUS, 1], [IMC_SETCONVERSIONMODE, conv]]
        return [[IMC_SETCONVERSIONMODE, conv], [IMC_SETOPENSTATUS, 0]]
    }

    ; The {Open, Conv} for English mode: remove the native bit (IME_CMODE_NATIVE = 1) and close the IME
    static ImeEnglish(conv) {
        return {Open: 0, Conv: conv & ~1}
    }

    static _ImeControl(imeWnd, command, value := 0) {                        ; 2 = SMTO_ABORTIFHUNG: don't hang along with a hung foreground program
        result := 0
        DllCall("SendMessageTimeoutW", "Ptr", imeWnd, "UInt", 0x283, "Ptr", command, "Ptr", value, "UInt", 2, "UInt", 300, "Ptr*", &result)   ; WM_IME_CONTROL
        return result
    }

    ; What a Chinese / English toggle does: {Chinese: switch to Chinese, Open: open status to set, Conv: mode to set, Remembered: decided from the kept state}
    ;   open / conv: the open status and conversion mode read now (IME_CMODE_NATIVE = 1 is Chinese)
    ;   last:        {Open, Conv, Chinese} after the last toggle, "" if none. A reading equal to that one = the reading didn't follow (or nothing changed),
    ;                so it is taken as still being on the side switched to last time
    static ImeTarget(open, conv, last := "") {
        remembered := IsObject(last) && last.Open = open && last.Conv = conv
        chinese := remembered ? last.Chinese : (open && (conv & 1))
        if chinese
            return {Chinese: false, Open: 0, Conv: conv & ~1, Remembered: remembered}
        return {Chinese: true, Open: 1, Conv: conv | 1, Remembered: remembered}
    }

    ; The input language (HKL) the window's thread uses; hwnd = 0: the current thread
    static KeyboardLayout(hwnd := 0) {
        threadId := hwnd ? DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt") : 0
        return DllCall("GetKeyboardLayout", "UInt", threadId, "Ptr")
    }

    ; Whether the process runs as administrator (elevated token); false if it can't be opened (e.g. a normal process asking about an elevated one)
    static IsElevated(pid) {
        elevated := 0
        if !(process := DllCall("OpenProcess", "UInt", 0x1000, "Int", 0, "UInt", pid, "Ptr"))   ; PROCESS_QUERY_LIMITED_INFORMATION
            return false
        token := 0
        if DllCall("advapi32\OpenProcessToken", "Ptr", process, "UInt", 0x8, "Ptr*", &token) {   ; TOKEN_QUERY
            DllCall("advapi32\GetTokenInformation", "Ptr", token, "Int", 20, "UInt*", &elevated, "UInt", 4, "UInt*", &size := 0)   ; TokenElevation
            DllCall("CloseHandle", "Ptr", token)
        }
        DllCall("CloseHandle", "Ptr", process)
        return elevated != 0
    }

    ; The user running this process as a SID (S-1-5-21-...), "" if it can't be read. Unlike DOMAIN\name, Windows never has to look it up
    static UserSid() {
        token := 0, text := 0, sid := "", info := Buffer(256, 0)
        if !DllCall("advapi32\OpenProcessToken", "Ptr", DllCall("GetCurrentProcess", "Ptr"), "UInt", 0x8, "Ptr*", &token)   ; TOKEN_QUERY
            return ""
        if (DllCall("advapi32\GetTokenInformation", "Ptr", token, "Int", 1, "Ptr", info, "UInt", info.Size, "UInt*", &size := 0)   ; TokenUser
            && DllCall("advapi32\ConvertSidToStringSidW", "Ptr", NumGet(info, 0, "Ptr"), "Ptr*", &text)) {
            sid := StrGet(text, "UTF-16")
            DllCall("LocalFree", "Ptr", text)
        }
        DllCall("CloseHandle", "Ptr", token)
        return sid
    }

    ; Windows setting "Let me use a different input method for each app window" is on (SPI_GETTHREADLOCALINPUTSETTINGS)
    static PerWindowInputMethod() {
        on := 0
        try DllCall("SystemParametersInfo", "UInt", 0x104E, "UInt", 0, "Int*", &on, "UInt", 0)
        return on != 0
    }

    ; The arguments of a command line, as programs started with it read them (CommandLineToArgvW); a dummy program name goes first,
    ; since the first word is read by other rules
    static Args(commandLine) {
        tokens := []
        if (Trim(commandLine) = "")
            return tokens
        count := 0
        argv := DllCall("shell32\CommandLineToArgvW", "WStr", "x " commandLine, "Int*", &count, "Ptr")
        if !argv
            return tokens
        Loop count - 1
            tokens.Push(StrGet(NumGet(argv, A_Index * A_PtrSize, "Ptr"), "UTF-16"))
        DllCall("LocalFree", "Ptr", argv)
        return tokens
    }

    ; One argument in double quotes as programs read it (CommandLineToArgvW): \" for a quote, and the backslashes before a quote or
    ; the closing one doubled ("C:\" would otherwise escape the closing quote)
    static QuoteArg(arg) {
        out := '"', slashes := 0
        Loop Parse, arg {
            if (A_LoopField = "\") {
                slashes++
                continue
            }
            out .= StrReplace(Format("{:" (A_LoopField = '"' ? slashes * 2 + 1 : slashes) "}", ""), " ", "\") A_LoopField, slashes := 0
        }
        return out StrReplace(Format("{:" slashes * 2 "}", ""), " ", "\") '"'
    }

    ; The UTF-16 text of a WM_COPYDATA (lParam = its COPYDATASTRUCT): read only within the cbData bytes the sender gave, up to the first 0,
    ; at most maxChars; "" when there is none. Another program can send anything: without the length, text with no terminating 0 would be
    ; read past its data
    static CopyDataText(lParam, maxChars := 32768) {
        size := NumGet(lParam, A_PtrSize, "UInt"), data := NumGet(lParam, A_PtrSize * 2, "Ptr")
        return (data && size >= 2) ? StrGet(data, Min(size // 2, maxChars), "UTF-16") : ""
    }

    ; Waits until all modifier keys are up, so Ctrl / Alt don't leak into the next Send. Both states: the physical one (the user still
    ; holding the hotkey) and the logical one (keys sent by another program, e.g. a macro tool or remote desktop, never count as
    ; physically down: while such a Ctrl is still logically down, Send("^c") wouldn't press Ctrl, and its key-up would turn it into "c")
    static WaitModifiersUp(timeout := 0.5) {
        for key in ["Ctrl", "Alt", "Shift", "LWin", "RWin"] {
            KeyWait(key, "T" timeout)
            KeyWait(key, "L T" timeout)
        }
    }

    ; Gray system cue text while the box is empty (it stays while the box has focus and is never taken for real input);
    ; it gives way as soon as the user types and comes back when the box is emptied.
    ; A tooltip when the mouse rests on a control (e.g. the full path of one cut off with an ellipsis); a static text needs SS_NOTIFY (0x100) to get mouse messages.
    ; The tooltip belongs to the control's window and is destroyed with it. Returns the tooltip window
    static AddTooltip(ctrlHwnd, text) {
        static TTS_ALWAYSTIP := 0x1, TTS_NOPREFIX := 0x2, TTF_IDISHWND := 0x1, TTF_SUBCLASS := 0x10
        static TTM_ADDTOOLW := 0x432, TTM_SETMAXTIPWIDTH := 0x418
        owner := DllCall("GetAncestor", "Ptr", ctrlHwnd, "UInt", 2, "Ptr")  ; GA_ROOT
        tip := DllCall("CreateWindowExW", "UInt", 0x8, "Str", "tooltips_class32", "Ptr", 0, "UInt", 0x80000000 | TTS_ALWAYSTIP | TTS_NOPREFIX
                     , "Int", 0x80000000, "Int", 0x80000000, "Int", 0x80000000, "Int", 0x80000000, "Ptr", owner, "Ptr", 0, "Ptr", 0, "Ptr", 0, "Ptr")
        info := Buffer(24 + 6 * A_PtrSize, 0)                               ; TOOLINFOW
        NumPut("UInt", info.Size, "UInt", TTF_IDISHWND | TTF_SUBCLASS, info)
        NumPut("Ptr", owner, "Ptr", ctrlHwnd, info, 8)
        NumPut("Ptr", StrPtr(text), info, 24 + 3 * A_PtrSize)               ; the tooltip keeps its own copy of the text
        DllCall("SendMessageW", "Ptr", tip, "UInt", TTM_SETMAXTIPWIDTH, "Ptr", 0, "Ptr", Round(600 * A_ScreenDPI / 96))
        DllCall("SendMessageW", "Ptr", tip, "UInt", TTM_ADDTOOLW, "Ptr", 0, "Ptr", info)
        return tip
    }

    static SetCueBanner(hwnd, text) {
        static EM_SETCUEBANNER := 0x1501
        try DllCall("User32\SendMessageW", "Ptr", hwnd, "UInt", EM_SETCUEBANNER, "Ptr", 1, "WStr", text)
        DllCall("InvalidateRect", "Ptr", hwnd, "Ptr", 0, "Int", 1)          ; changing the cue of a box already shown needs a repaint
    }

    ; Hotkey string -> human-readable label: "^!c" -> "Ctrl+Alt+C", "!Space" -> "Alt+Space", "<!Space" -> "LAlt+Space", "~MButton" -> "MButton",
    ; "CapsLock & j" -> "CapsLock+J". Only leading modifiers count (so "^+" is Ctrl + the plus key); ~ * $ aren't shown.
    ; names: optional Map that replaces key names with other text, e.g. Map("MButton", "Middle button")
    static HotkeyLabel(hk, names := "") {
        hk := Trim(hk)
        if (hk = "" || hk = "None")
            return ""
        if InStr(hk, " & ") {                                               ; a combination of two keys (CapsLock & j)
            parts := StrSplit(hk, "&", " `t")
            return Win.HotkeyLabel(parts[1], names) "+" Win.HotkeyLabel(parts[2], names)
        }
        mods := "", i := 1
        while (i < StrLen(hk) && InStr("~*$<>^!+#", SubStr(hk, i, 1)))
            mods .= SubStr(hk, i++, 1)
        key := SubStr(hk, i), up := ""
        if TextTools.Match(key, "i)^(.+?)\s+up$", &m)
            key := m[1], up := " Up"
        sides := Map(), side := ""                                          ; "<" / ">" before a modifier: only the left / right one ("<!" -> "LAlt")
        Loop Parse, mods
            if InStr("<>", A_LoopField)
                side := (A_LoopField = "<") ? "L" : "R"
            else if InStr("^!+#", A_LoopField)
                sides[A_LoopField] := side, side := ""
        label := ""
        if (sides.Has("^") && sides.Has("!") && sides["^"] = "L" && sides["!"] = "R")   ; <^>! is how AutoHotkey writes AltGr
            label := "AltGr+", sides.Delete("^"), sides.Delete("!")
        for pair in [["^", "Ctrl"], ["!", "Alt"], ["+", "Shift"], ["#", "Win"]]
            if sides.Has(pair[1])
                label .= sides[pair[1]] pair[2] "+"
        return label Win.KeyLabel(key, names) up
    }

    ; The display name of a key: "space" -> "Space", "c" -> "C", "esc" -> "Escape"
    static KeyLabel(key, names := "") {
        if (StrLen(key) = 1)                                                ; a single character is shown as it is (GetKeyName("+") would give "=", on the same key)
            return StrUpper(key)
        name := GetKeyName(key)
        if (name = "")
            name := key
        if (IsObject(names) && names.Has(name))
            return names[name]
        return (StrLen(name) = 1) ? StrUpper(name) : name
    }
}


;===============================================================================
; Pinyin - initials of Chinese characters (Resources\Pinyin.txt, GB2312 ranges as fallback), and full pinyin with every reading
; (Resources\PinyinReadings.txt) for matching "weixin" / "wxin" / "weix" with 微信 (#667, see Spell)
;===============================================================================
class Pinyin {
    static _ranges := [
        [-20319,-20284,"A"], [-20283,-19776,"B"], [-19775,-19219,"C"], [-19218,-18711,"D"],
        [-18710,-18527,"E"], [-18526,-18240,"F"], [-18239,-17923,"G"], [-17922,-17418,"H"],
        [-17417,-16475,"J"], [-16474,-16213,"K"], [-16212,-15641,"L"], [-15640,-15166,"M"],
        [-15165,-14923,"N"], [-14922,-14915,"O"], [-14914,-14631,"P"], [-14630,-14150,"Q"],
        [-14149,-14091,"R"], [-14090,-13319,"S"], [-13318,-12839,"T"], [-12838,-12557,"W"],
        [-12556,-11848,"X"], [-11847,-11056,"Y"], [-11055,-10247,"Z"] ]

    ; "记事本" (Notepad) -> "JSB"; other characters stay as they are
    ; Each character is looked up once (_cache): the same characters come up again and again in file and app names
    static _cache := Map(), _buf := Buffer(4)
    static Initials(str) {
        if !TextTools.Match(str, "[^\x{00}-\x{ff}]")     ; No Chinese: return it as it is
            return str
        out := "", cache := Pinyin._cache
        for ch in StrSplit(str) {
            code := Ord(ch)
            if (code >= 0x2E80 && code <= 0x9FFF)
                out .= cache.Has(ch) ? cache[ch] : (cache[ch] := Pinyin._Initial(ch))
            else
                out .= ch
        }
        return out
    }

    ; The initial of one character: CJK U+3400 - U+9FFF from Resources\Pinyin.txt (one ASCII letter per code point,
    ; made by Tests\Tools\MakePinyin.py; "-" = no reading), so GB2312 level-2, GBK and traditional characters work too.
    ; Other characters, or without the file: the GB2312 ranges below (only the 3755 level-1 characters, sorted by pinyin)
    static DataFile := A_ScriptDir "\Resources\Pinyin.txt", TableStart := 0x3400, _letters := Buffer(0), _tried := false
    static _Initial(ch) {
        if !Pinyin._tried
            Pinyin._Load()
        index := Ord(ch) - Pinyin.TableStart
        if (index >= 0 && index < Pinyin._letters.Size) {
            letter := NumGet(Pinyin._letters, index, "UChar")
            return (letter = 45) ? "" : Chr(letter)                         ; 45 = "-"
        }
        buf := Pinyin._buf
        StrPut(ch, buf, "CP936")
        gbk := (NumGet(buf, 0, "UChar") << 8) + NumGet(buf, 1, "UChar") - 65536
        for r in Pinyin._ranges
            if (gbk >= r[1] && gbk <= r[2])
                return r[3]
        return ""
    }

    ; Read once, the first time a character is looked up (a Buffer: no string copies; empty when the file is missing,
    ; then the ranges still work)
    static _Load() {
        Pinyin._tried := true
        try Pinyin._letters := FileRead(Pinyin.DataFile, "RAW")
    }

    ;---------------------------------------------------------------------------
    ; Full pinyin (#667). Each character can be typed with a whole reading or its first letters, mixed freely, spaces left out, any
    ; reading of a polyphone: "weixin", "wxin", "weix", "wx" and "w xin" all find 微信. There is no error tolerance ("win" doesn't):
    ; it would bring in many unrelated results and spoil the order.
    ; A text is spelled once (Spell): Chr(1) before each character's readings, Chr(2) between the readings of a polyphone
    ; ("长" -> Chr(1) "zhang" Chr(2) "chang"); a letter or digit is itself in lower case; a Chinese character without a reading is an
    ; empty Chr(1) (no run goes past it); anything else (spaces, punctuation) is left out, so "微 信" is spelled as 微信. The input becomes
    ; one regular expression (Pattern): its first letter at the start of a reading, then each next letter either the next one of that
    ; reading or the start of one of the next character's readings. So a match is a run of adjacent characters, each giving the first
    ; one or more letters of one of its readings, and one expression serves a whole list (FileIndex runs it over all names in one text)
    ;---------------------------------------------------------------------------
    static ReadingsFile := A_ScriptDir "\Resources\PinyinReadings.txt", MinLetters := 2, MaxLetters := 40
    static _readings := Buffer(0), _readingsAt := Buffer(0), _readingsTried := false, _readingCache := Map()

    ; A character's readings: "zhang" Chr(2) "chang" for 长, "" for one without (or outside U+3400 - U+9FFF, or without the file)
    static Readings(ch) {
        cache := Pinyin._readingCache
        if cache.Has(ch)
            return cache[ch]
        if !Pinyin._readingsTried
            Pinyin._LoadReadings()
        index := Ord(ch) - Pinyin.TableStart, found := ""
        if (index >= 0 && index * 4 + 8 <= Pinyin._readingsAt.Size) {
            start := NumGet(Pinyin._readingsAt, index * 4, "UInt"), stop := NumGet(Pinyin._readingsAt, index * 4 + 4, "UInt")
            found := StrReplace(StrGet(Pinyin._readings.Ptr + start - 1, stop - start - 1, "CP0"), ",", Chr(2))   ; (stop - 1: without the ";")
        }
        return cache[ch] := found
    }

    ; One line of ASCII, "readings;" per code point from TableStart; _readingsAt: where each one starts (UInt, one more for the end).
    ; Kept as a Buffer (read with StrGet): a string in a property is copied each time it is read. Read the first time a text is
    ; spelled; empty when the file is missing (then nothing matches by full pinyin)
    static _LoadReadings() {
        Pinyin._readingsTried := true
        try {
            raw := FileRead(Pinyin.ReadingsFile, "RAW"), text := StrGet(raw, raw.Size, "CP0")
            count := StrLen(text) - StrLen(StrReplace(text, ";"))
            at := Buffer((count + 1) * 4), pos := 1
            Loop count {
                NumPut("UInt", pos, at, (A_Index - 1) * 4)
                pos := InStr(text, ";", true, pos) + 1
            }
            NumPut("UInt", pos, at, count * 4)
            Pinyin._readings := raw, Pinyin._readingsAt := at
        }
    }

    ; text -> {Text: spelled (see above), Firsts: the letters a run can start with, Count: the number of characters spelled,
    ; Positions: where each one is in text (only with positions = true, for highlighting)}; "" when text has no Chinese character
    static Spell(text, positions := false) {
        if !TextTools.Match(text, "[\x{3400}-\x{9FFF}]")
            return ""
        spelled := "", firsts := "", count := 0, places := positions ? [] : ""
        Loop Parse, text {
            ch := A_LoopField, code := Ord(ch), at := A_Index                ; (A_Index before the inner loop below)
            if (code >= 0x3400 && code <= 0x9FFF) {
                readings := Pinyin.Readings(ch)
                Loop Parse, readings, Chr(2)
                    firsts .= SubStr(A_LoopField, 1, 1)
            } else if ((code >= 0x30 && code <= 0x39) || (code >= 0x41 && code <= 0x5A) || (code >= 0x61 && code <= 0x7A)) {
                readings := StrLower(ch), firsts .= readings
            } else {
                continue                                                    ; a space, punctuation, another script: left out
            }
            spelled .= Chr(1) readings, count++
            if positions
                places.Push(at)
        }
        return {Text: spelled, Firsts: firsts, Count: count, Positions: places}
    }

    ; The regular expression for an input full pinyin can match: letters (and spaces, left out), MinLetters to MaxLetters of them;
    ; "" for any other input (digits, other characters, one letter: the initials match that). Cached by input (a search scores every
    ; item with the whole input and, with several words, each word: with only the last one cached it was built again for every item)
    ; PatternLetters: the letters of that input, each once (for a quick check before the expression runs)
    static _patternFor := "", _pattern := "", _whole := "", PatternLetters := [], _patterns := Map(), PatternsMax := 64
    static Pattern(needle) {
        if (needle == Pinyin._patternFor)
            return Pinyin._pattern
        if Pinyin._patterns.Has(needle) {
            entry := Pinyin._patterns[needle]
            Pinyin._patternFor := needle, Pinyin._pattern := entry.Pattern, Pinyin._whole := entry.Whole, Pinyin.PatternLetters := entry.Letters
            return entry.Pattern
        }
        letters := StrLower(StrReplace(needle, " ")), pattern := "", Pinyin.PatternLetters := []
        if (StrLen(letters) >= Pinyin.MinLetters && StrLen(letters) <= Pinyin.MaxLetters && TextTools.Match(letters, "^[a-z]+$")) {
            seen := ""
            Loop Parse, letters
                if !InStr(seen, A_LoopField, true)
                    seen .= A_LoopField, Pinyin.PatternLetters.Push(A_LoopField)
            ; Then a letter either goes on in the same reading or, after the rest of it and the polyphone's other readings (possessive:
            ; nothing to give back), starts one of the next character's readings. The first letter starts a reading (the look-behind
            ; leaves the expression starting with that letter, so a long text is scanned for it quickly instead of trying each character)
            next := "(?:[^\x01\x02\n]*+(?:\x02[^\x01\x02\n]*+)*+\x01(?:[^\x01\x02\n]*\x02)*)?"
            Loop Parse, letters
                pattern .= (A_Index > 1 ? next : "") A_LoopField
            Pinyin._whole := "^\x01(?:[^\x01\x02\n]*\x02)*" pattern "[^\x01\n]*$"   ; from the first character to the last
            pattern := "(?<=[\x01\x02])" pattern
        }
        Pinyin._patternFor := needle, Pinyin._pattern := pattern
        if (Pinyin._patterns.Count >= Pinyin.PatternsMax)                         ; inputs typed over a session: start over rather than grow
            Pinyin._patterns.Clear()
        Pinyin._patterns[needle] := {Pattern: pattern, Whole: Pinyin._whole, Letters: Pinyin.PatternLetters}
        return pattern
    }

    ; The first run of pattern (Pattern) in spelled text: {Start: its first character (1-based), Count: how many characters, Whole:
    ; whether it can take the whole text (from the first character to the last)}; "" when there is none
    static MatchSpelled(pattern, spelled) {
        if (pattern = "" || spelled = "" || !TextTools.Match(spelled, pattern, &m))
            return ""
        before := SubStr(spelled, 1, m.Pos)
        start := StrLen(before) - StrLen(StrReplace(before, Chr(1)))       ; the characters up to the run's first one
        count := 1 + StrLen(m[0]) - StrLen(StrReplace(m[0], Chr(1)))       ; it and each one it moved on to
        whole := (start = 1) && pattern == Pinyin._pattern && TextTools.Match(spelled, Pinyin._whole)
        return {Start: start, Count: count, Whole: whole ? true : false}
    }
}


;===============================================================================
; Calc - evaluates arithmetic expressions (only numbers and + - * / ^ ** ( ))
; Deliberately no eval, so no arbitrary code runs. Recursive descent, all in floating point (large numbers don't overflow);
; precedence: parentheses > power (right-associative, 2^3^2 = 2^(3^2)) > sign (-2^2 = -4, 2^-2 = 0.25) > * / > + -
;===============================================================================
class Calc {
    ; Whether it looks like an expression; × ÷ count as operators (callers turn them into * / before Eval),
    ; a letter x doesn't (1920x1080 stays a file search)
    static Looks(expr) {
        ops := Chr(0xD7) Chr(0xF7)                                          ; × ÷
        return TextTools.Match(expr, "[\+\-\*/\^" ops "]") && TextTools.Match(expr, "^[\d\+\-\*/\^\(\)\.\s" ops "]+$")
    }

    ; Returns the result (a float); "" when it isn't a complete expression, divides by 0 or is out of range
    static Eval(expr) {
        expr := RegExReplace(expr, "\s")
        if !RegExMatch(expr, "^[\d\+\-\*/\^\(\)\.]+$")
            return ""
        state := {Text: expr, Pos: 1}
        try {
            value := Calc._Sum(state)
            if (state.Pos <= StrLen(expr))                                  ; characters left over, e.g. "(1+2))"
                return ""
        } catch
            return ""
        return (Abs(value) <= 1.7976931348623157e308) ? value : ""          ; overflow (inf) / NaN aren't results
    }

    static _Sum(state) {                                                    ; + -
        value := Calc._Product(state)
        while (op := Calc._Peek(state, "+-")) {
            state.Pos += 1
            operand := Calc._Product(state)
            value := (op = "+") ? value + operand : value - operand
        }
        return value
    }

    static _Product(state) {                                                ; * /
        value := Calc._Signed(state)
        while (op := Calc._Peek(state, "*/")) {
            state.Pos += 1
            operand := Calc._Signed(state)
            value := (op = "*") ? value * operand : value / operand         ; division by 0 throws; Eval returns ""
        }
        return value
    }

    static _Signed(state) {                                                 ; sign
        if (op := Calc._Peek(state, "+-")) {
            state.Pos += 1
            return (op = "-") ? -Calc._Signed(state) : Calc._Signed(state)
        }
        return Calc._Power(state)
    }

    static _Power(state) {                                                  ; power: ^ or **
        base := Calc._Primary(state)
        if (SubStr(state.Text, state.Pos, 1) = "^")
            state.Pos += 1
        else if (SubStr(state.Text, state.Pos, 2) = "**")
            state.Pos += 2
        else
            return base
        return base ** Calc._Signed(state)                                  ; the exponent can have a sign and be a power itself
    }

    static _Primary(state) {                                                ; a number or parentheses
        if (SubStr(state.Text, state.Pos, 1) = "(") {
            state.Pos += 1
            value := Calc._Sum(state)
            if (SubStr(state.Text, state.Pos, 1) != ")")
                throw ValueError("Missing )")
            state.Pos += 1
            return value
        }
        if !RegExMatch(state.Text, "\G(\d+\.?\d*|\.\d+)", &m, state.Pos)
            throw ValueError("Number expected")
        state.Pos += m.Len
        return Float(m[0])
    }

    static _Peek(state, chars) {
        ch := SubStr(state.Text, state.Pos, 1)
        return (ch != "" && InStr(chars, ch)) ? ch : ""
    }

    ; Thousands separators (negative numbers too): -1234567.5 -> -1,234,567.5
    static Thousands(num) {
        return TextTools.Replace(num "", "\G-?\d+?(?=(\d{3})+(?:\D|$))", "$0,")
    }
}


;===============================================================================
; Url - URL helpers
;===============================================================================
class Url {
    ; Percent-encodes as UTF-8, to put search words into a {query} URL. The whole text is converted at once: character by character,
    ; the two halves of an emoji or another character beyond U+FFFF (a surrogate pair) would each become a replacement character
    static Encode(text) {
        buf := Buffer(StrPut(text, "UTF-8")), len := StrPut(text, buf, "UTF-8") - 1, out := ""
        Loop len {
            byte := NumGet(buf, A_Index - 1, "UChar")
            out .= (byte >= 0x30 && byte <= 0x39 || byte >= 0x41 && byte <= 0x5A || byte >= 0x61 && byte <= 0x7A || byte = 0x2D || byte = 0x5F || byte = 0x2E || byte = 0x7E)
                ? Chr(byte) : Format("%{:02X}", byte)
        }
        return out
    }
}
