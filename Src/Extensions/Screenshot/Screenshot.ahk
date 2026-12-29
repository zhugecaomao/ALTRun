;===============================================================================
; Screenshot.ahk - screenshots, a process of its own (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Started by ALTRun (Src\Extensions\Screenshot.ahk) for each screenshot: ALTRun.exe /script Screenshot.ahk [mode]. A small script of
; its own, not a part of ALTRun's: it has the picture about 50 ms after the hotkey, and nothing that goes wrong here holds up ALTRun.
; While it covers the screen its hidden window is called ALTRunScreenshot.Capturing: the next run ends such a process first, so if one
; ever hangs, pressing the hotkey again is enough. Pinned pictures and recordings aren't touched.
;
; Modes: (none)   choose an area
;        screen   the monitor the mouse is on        last      the area taken last           delay    after Settings.Delay seconds
;        free     an area of any shape, drawn by hand        scroll record ocr pin save        choose, then that at once
;        clip     pins the picture or text on the clipboard            unpin / unlock        close every pin / let them be clicked again
;
; Settings: the environment variable ALTRUN_SHOT, a "Name=value" a line (defaults: Settings.Defaults); texts: ALTRUN_SHOT_TEXT, the same.
;
; Choosing: drag an area; click the outlined window or control (wheel: the one around it / inside it); Enter the monitor, Ctrl+A every
; monitor, R the last area; F draws any shape by hand; arrow keys move the mouse 1 pixel (Shift 10); C copies the color; Esc / right click cancels.
; Then the outline can be changed and drawn on (AfterChoosing = adjust), or it is copied at once (copy); Ctrl while letting go: the other.
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
#Warn All, StdOut
#Warn LocalSameAsGlobal, Off
#Include ..\..\..\Lib\JSON.ahk
#Include ..\..\..\Lib\TextTools.ahk
#Include Picture.ahk
#Include Notice.ahk
#Include Marks.ahk
#Include Toolbar.ahk
#Include FontPicker.ahk
#Include Pin.ahk
#Include Scroll.ahk
#Include Record.ahk
#Include Sound.ahk
#Include Reader.ahk
#Include WindowsOcr.ahk

if (A_LineFile = A_ScriptFullPath || A_LineFile = "*SCREENSHOT")           ; run as a file, or from inside ALTRun.exe (packaging\Join-Includes.ps1)
    Screenshot.Main(A_Args.Length ? A_Args[1] : "")

class Settings {
    static Defaults := Map("AfterChoosing", "adjust", "Detect", "window", "Snap", 0, "Middle", "pin", "Magnifier", 1, "Dim", 45, "OutlineColor", 0x0078D7, "OutlineWidth", 2, "Cursor", 0, "Delay", 3
        , "BarSeconds", 5, "HidePrivate", 0, "PasteAfter", 0, "PinAfter", 0, "AutoSave", 0, "CopyFile", 0, "ShowFile", 0, "Folder", "", "FileName", "Screenshot_{yyyyMMdd}_{HHmmss}", "Format", "png", "JpegQuality", 90
        , "PinOpacity", 100, "PinBorder", 1, "PinThrough", 0, "Border", 0, "ScrollMax", 20000, "BusyPixels", 10000000, "RecordFormat", "mp4", "RecordFps", 30, "RecordCursor", 1, "RecordSound", 1, "RecordHideBar", 1, "RecordKey", "", "StateFile", "", "OcrScript", "", "Font", "Segoe UI", "NoticeBack", "FAFAFA", "NoticeText", "1F1F1F", "NoticeEdge", "C8C8C8", "NoticeFont", "Segoe UI", "AltRun", 0, "DebugLog", 0, "Asked", 0)
    static _values := ""

    static Get(name) {
        if !IsObject(Settings._values) {
            Settings._values := Settings.Defaults.Clone()
            Loop Parse, EnvGet("ALTRUN_SHOT"), "`n", "`r"
                if ((at := InStr(A_LoopField, "=")) && Settings.Defaults.Has(key := SubStr(A_LoopField, 1, at - 1))) {
                    value := SubStr(A_LoopField, at + 1)
                    Settings._values[key] := (IsInteger(Settings.Defaults[key]) && IsInteger(value)) ? Integer(value) : value
                }
        }
        return Settings._values[name]
    }

    ;--- what is remembered from one screenshot to the next (colors, width, mosaic size, the last area...): Data\ScreenshotState.json ---
    ; Not in ALTRun.json: ALTRun has that in memory and would write its own over it
    static _state := "", _changed := Map(), SaveMs := 500

    static Recall(name, default := "") {
        if !IsObject(Settings._state) {
            Settings._state := Map()
            try Settings._state := Settings._ReadState(1)
        }
        return Settings._state.Get(name, default)
    }

    ; Saved a moment later, or when the program ends: the wheel changes a width many times in a row, and copying doesn't wait for the disk
    static Remember(name, value) {
        static save := () => Settings.SaveState(), atExit := OnExit((*) => Settings.SaveState())
        Settings.Recall(name), Settings._state[name] := Settings._changed[name] := value, SetTimer(save, -Settings.SaveMs)
    }

    ; Only what was changed here goes into what the file has now: a screenshot started meanwhile may have saved too
    static SaveState() {
        if (Settings.Get("StateFile") = "" || !Settings._changed.Count)
            return
        changed := Settings._changed.Clone()
        try {
            state := Settings._ReadState()
            for name, value in changed
                state[name] := value
            JSON.WriteFile(Settings.Get("StateFile"), state)
            for name, value in changed                                      ; only now: ended before that, it is written on the way out
                if (Settings._changed[name] = value)
                    Settings._changed.Delete(name)
        }
    }

    ; Throws when the file is there but can't be opened: it must not be taken for an empty one and written over
    static _ReadState(tries := SafeFile.ReadTries) {
        file := Settings.Get("StateFile"), state := ""
        if (file != "" && FileExist(file)) {
            text := SafeFile.ReadText(file, , tries)
            try state := JSON.Parse(text)                                   ; damaged: starts from the defaults
        }
        return (state is Map) ? state : Map()
    }

    static Folder() {
        dir := RTrim(Settings.Get("Folder"), "\")
        if (TextTools.Match(dir, "^([A-Za-z]:|\\\\)")) {                                      ; made when it is first needed; a drive that isn't there: the Pictures folder
            try DirCreate(dir)
            if DirExist(dir)
                return dir
        }
        dir := A_MyDocuments
        try dir := RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders", "My Pictures")
        size := DllCall("ExpandEnvironmentStringsW", "Str", dir, "Ptr", 0, "UInt", 0), full := Buffer(size * 2)
        DllCall("ExpandEnvironmentStringsW", "Str", dir, "Ptr", full, "UInt", size), dir := StrGet(full) "\Screenshots"
        try DirCreate(dir)
        return DirExist(dir) ? dir : A_MyDocuments
    }

    ; A name (Settings.FileName) that isn't taken yet; window: the title of the window that was taken
    static Window := ""
    static NewFile(ext := "", shot := "") {
        ext := (ext = "") ? Settings.Get("Format") : ext, shot := IsObject(shot) ? shot : Screenshot.Shot
        start := Settings.Folder() "\" TextTools.FileName(Settings.Get("FileName"), Settings.Window, IsObject(shot) ? shot.W "x" shot.H : ""), file := start "." ext
        while FileExist(file)
            file := start "_" (A_Index + 1) "." ext
        return file
    }
}

; The texts, in ALTRun's language
class Words {
    static _texts := "", Font := "Microsoft YaHei UI"
    static Get(key, args*) {
        if !IsObject(Words._texts) {
            Words._texts := Map()
            Loop Parse, EnvGet("ALTRUN_SHOT_TEXT"), "`n", "`r"
                if (at := InStr(A_LoopField, "="))
                    Words._texts[SubStr(A_LoopField, 1, at - 1)] := StrReplace(SubStr(A_LoopField, at + 1), "\n", "`n")
        }
        result := Words._texts.Has(key) ? Words._texts[key] : key
        for value in args
            result := StrReplace(result, "{" A_Index "}", value)
        return result
    }
    ; What a button does and its keys; while choosing also the middle button, on the one it stands for (Settings.Middle)
    static Tip(id) {
        tip := Words.Get("Tip." (TextTools.Match(id, "^(Width|Block|Color|Dark)\d+$", &m) ? m[1] : id))
        if (!IsObject(Screenshot.Overlay) || id != Settings.Get("Middle"))
            return (id = "Font") ? tip ": " Marks.FontOf({Font: Marks.Style("Font")}) : tip
        return (SubStr(tip, -1) = ")" ? SubStr(tip, 1, -1) ", " : tip " (") Words.Get("Tip.Middle") ")"
    }
}

class Screenshot {
    ; The command line that runs this program again, before the mode
    static Self => '"' A_AhkPath '"' (TextTools.Match(A_AhkPath, "i)\\AutoHotkey[^\\]*$") ? "" : " /script") ' "' (SubStr(A_LineFile, 1, 1) = "*" ? A_LineFile : A_ScriptFullPath) '"'
    static CapturingTitle := "ALTRunScreenshot.Capturing", Log := EnvGet("ALTRUN_SHOT_LOG"), DragPx := 4
    static X := 0, Y := 0, W := 0, H := 0, Screen := "", Dim := ""         ; all monitors: their place, the picture, the same darkened
    static Overlay := "", Windows := [], Inner := Map(), Level := 0, Hover := "", Mouse := {X: 0, Y: 0}, Painted := [], Before := 0
    static Free := false, Lasso := [], Start := "", Area := "", Adjusting := false, Grab := "", Then := "", Bar := "", Shot := "", Editor := ""

    static Main(mode) {
        Words.Font := Settings.Get("Font")
        try DllCall("SetThreadDpiAwarenessContext", "Ptr", -4, "Ptr")      ; screen pixels on every monitor, whatever its scale (Windows 10 1703+)
        CoordMode("Mouse", "Screen"), CoordMode("ToolTip", "Screen"), Persistent(), OnError((e, *) => (Screenshot.Fail(e), 1))
        switch mode {
            case "clip":   return Pin.FromClipboard()
            case "readclip":
                shot := Picture.FromClipboard()
                return IsObject(shot) ? Reader.Read(shot) : ExitApp()
            case "folder": return (Run(Settings.Folder()), ExitApp())
            case "unpin":  return (Pin.TellAll("Close"), ExitApp())
            case "unlock": return (Pin.TellAll("Unlock"), ExitApp())
        }
        if ((busy := WinExist(Scroll.Title)) && !DllCall("IsHungAppWindow", "Ptr", busy))   ; the two would take the mouse from each other
            return (Notice.Show(Words.Get("StillScrolling")), Border.NotSeen(Notice.Gui.Hwnd), SetTimer(() => ExitApp(), -2500))   ; not in its pictures
        if (mode = "record" && Record.StopRunning())
            return ExitApp()
        Screenshot.EndOthers(), WinSetTitle(Screenshot.CapturingTitle, A_ScriptHwnd)
        OnExit((*) => IsObject(Screenshot.Taken) ? 0 : Clip.Step("ended without a picture"))   ; a start with nothing after it in the log: it crashed or was ended
        if (mode = "delay")
            Screenshot.Wait(Settings.Get("Delay"))
        Screenshot.Before := DllCall("GetForegroundWindow", "Ptr")
        Screenshot.Timed("program"), Screenshot.Capture(), Screenshot.Timed("captured"), Screenshot.Then := Map("scroll", "Scroll", "record", "Record", "ocr", "Ocr", "pin", "Pin", "save", "Save").Get(mode, "")
        Screenshot.Free := mode = "free"
        if (mode = "screen") {
            MouseGetPos(&x, &y)
            return Screenshot.TakeHidden(Screenshot.MonitorAt(x, y))
        }
        Screenshot.Windows := Screenshot.ListWindows()
        Screenshot.ShowOverlay(), Screenshot.Note("overlay shown"), Screenshot.Timed("shown")
        if (mode != "delay")
            Screenshot.Opened := "opened, ms from the hotkey: " Screenshot._times ", " Screenshot.W " x " Screenshot.H
        if (mode = "last" && IsObject(area := Screenshot.LastArea()))
            Screenshot.Chosen(area)
    }

    ; A run still covering the screen (it may hang: ended, not asked), a long screenshot that hangs, and the bar of an earlier picture. Not a
    ; recording: that goes on, its bar has another title
    static EndOthers() {
        DetectHiddenWindows(true), SetTitleMatchMode(3)
        for title in [Screenshot.CapturingTitle " ahk_class AutoHotkey", Scroll.Title, "ALTRun Screenshot Bar"]
            for hwnd in WinGetList(title)
                if (hwnd != A_ScriptHwnd)
                    try ProcessClose(pid := WinGetPID(hwnd)), ProcessWaitClose(pid, 1)
        DetectHiddenWindows(false)
    }

    static Fail(e) {
        try Record.Finish("failed")
        if IsObject(Screenshot.Overlay)
            try Screenshot.Overlay.Destroy()
        Clip.Failed("failed", e)
        MsgBox(Words.Get("Failed", e.Message " (" TextTools.Replace(e.File, ".*\\") " " e.Line ")"), "ALTRun", 48)
        ExitApp(1)
    }

    ; For measuring: ms since this process was started, a line in the file ALTRUN_SHOT_LOG
    static Note(what) {
        if (Screenshot.Log = "")
            return
        created := 0, now := 0, a := 0, b := 0, c := 0
        DllCall("GetProcessTimes", "Ptr", -1, "Int64*", &created, "Int64*", &a, "Int64*", &b, "Int64*", &c), DllCall("GetSystemTimeAsFileTime", "Int64*", &now)
        try FileAppend(Round((now - created) / 10000) " ms " what "`n", Screenshot.Log, "UTF-8")
    }

    ; How long opening took, for the debug log (Clip.Step): from when ALTRun was asked (Settings.Asked)
    static Opened := "", _times := ""
    static Timed(what) => Screenshot._times .= (Screenshot._times != "" ? ", " : "") what " " Round(Record.Now() - Settings.Get("Asked"))

    static Wait(seconds) {
        MouseGetPos(&x, &y), work := Screenshot.MonitorAt(x, y, true), s := work.Scale, g := Notice.Window(26, s), g.MarginX := Round(12 * s), g.MarginY := Round(6 * s)
        count := g.AddText("Center w" Round(90 * s), seconds), g.Show("Hide AutoSize"), g.GetPos(, , &w), Notice.Put(g, work.X + (work.W - w) // 2, work.Y + Round(40 * s))
        Hotkey("Esc", (*) => ExitApp(), "On")
        Loop seconds
            count.Text := seconds + 1 - A_Index, Sleep(1000)
        Hotkey("Esc", "Off"), g.Destroy()
        try DllCall("dwmapi\DwmFlush")
    }

    ;---------------------------------------------------------------------------
    ; The picture of the screen, the windows on it
    ;---------------------------------------------------------------------------
    static Capture() {
        metric := (n) => DllCall("GetSystemMetrics", "Int", n)
        Screenshot.X := metric(76), Screenshot.Y := metric(77), Screenshot.W := metric(78), Screenshot.H := metric(79)
        try DllCall("dwmapi\DwmFlush")                                      ; ALTRun's search window, just hidden, is gone from the screen
        dc := DllCall("GetDC", "Ptr", 0, "Ptr"), Screenshot.Screen := Picture(Screenshot.W, Screenshot.H).Copy(dc, Screenshot.X, Screenshot.Y)
        DllCall("ReleaseDC", "Ptr", 0, "Ptr", dc), Screenshot.Note("captured")
        if Settings.Get("Cursor")
            Screenshot.DrawCursor(Screenshot.Screen.Dc, Screenshot.X, Screenshot.Y)
        Marks.Source := Screenshot.Screen
    }

    ; The mouse pointer onto a picture whose top left corner is at left, top on the screen
    static DrawCursor(dc, left, top) {
        info := Buffer(24, 0), NumPut("UInt", 24, info)                     ; CURSORINFO
        if (!DllCall("GetCursorInfo", "Ptr", info) || !(NumGet(info, 4, "UInt") & 1))
            return
        icon := Buffer(32, 0), cursor := NumGet(info, 8, "Ptr")
        if !DllCall("GetIconInfo", "Ptr", cursor, "Ptr", icon)
            return
        DllCall("DrawIconEx", "Ptr", dc, "Int", NumGet(info, 16, "Int") - left - NumGet(icon, 4, "UInt"), "Int", NumGet(info, 20, "Int") - top - NumGet(icon, 8, "UInt")
            , "Ptr", cursor, "Int", 0, "Int", 0, "UInt", 0, "Ptr", 0, "UInt", 3)
        for at in [16, 24]
            if (bitmap := NumGet(icon, at, "Ptr"))
                DllCall("DeleteObject", "Ptr", bitmap)
    }

    ; The windows a click can take, front to back: visible, not minimized, not cloaked (other virtual desktops), not click-through
    static ListWindows() {
        windows := []
        for hwnd in WinGetList() {
            try {
                if (WinGetMinMax(hwnd) = -1 || (WinGetExStyle(hwnd) & 0x20) || TextTools.Match(WinGetClass(hwnd), "^(Progman|WorkerW)$"))
                    continue
                cloaked := 0, DllCall("dwmapi\DwmGetWindowAttribute", "Ptr", hwnd, "UInt", 14, "UInt*", &cloaked, "UInt", 4)
                if (!cloaked && IsObject(area := Screenshot.FrameOf(hwnd)))
                    area.Hwnd := hwnd, windows.Push(area)
            }
        }
        return windows
    }
    static FrameOf(hwnd, inner := false) {                                  ; what is seen of it, without the invisible borders
        rect := Buffer(16)
        if (inner || DllCall("dwmapi\DwmGetWindowAttribute", "Ptr", hwnd, "UInt", 9, "Ptr", rect, "UInt", 16))
            DllCall("GetWindowRect", "Ptr", hwnd, "Ptr", rect)
        return Screenshot.Inside(NumGet(rect, 0, "Int"), NumGet(rect, 4, "Int"), NumGet(rect, 8, "Int"), NumGet(rect, 12, "Int"), 8)
    }

    ; The part of a rectangle (screen coordinates) on the screen -> {X, Y, W, H}, "" when less than this many pixels of it are
    static Inside(left, top, right, bottom, least := 1) {
        left := Max(left, Screenshot.X), top := Max(top, Screenshot.Y), right := Min(right, Screenshot.X + Screenshot.W), bottom := Min(bottom, Screenshot.Y + Screenshot.H)
        return (right - left >= least && bottom - top >= least) ? {X: left, Y: top, W: right - left, H: bottom - top} : ""
    }

    static MonitorAt(x, y, work := false) {
        monitor := DllCall("MonitorFromPoint", "Int64", (y << 32) | (x & 0xFFFFFFFF), "UInt", 2, "Ptr")
        info := Buffer(40, 0), NumPut("UInt", 40, info), DllCall("GetMonitorInfoW", "Ptr", monitor, "Ptr", info)
        at := work ? 20 : 4, dpi := 96
        try DllCall("shcore\GetDpiForMonitor", "Ptr", monitor, "Int", 0, "UInt*", &dpi, "UInt*", &dpiY := 0)
        left := NumGet(info, at, "Int"), top := NumGet(info, at + 4, "Int")
        return {X: left, Y: top, W: NumGet(info, at + 8, "Int") - left, H: NumGet(info, at + 12, "Int") - top, Scale: dpi / 96}
    }

    ; The window or control at a point (Settings.Detect): from the outside in the monitor, the window, with "controls" its controls there
    ; from large to small. Level 0 is the innermost, the wheel goes from there. With "off" nothing: an empty area
    static TargetAt(x, y) {
        if (Settings.Get("Detect") = "off")
            return {X: x, Y: y, W: 0, H: 0}
        there := (a) => x >= a.X && x < a.X + a.W && y >= a.Y && y < a.Y + a.H
        for area in Screenshot.Windows
            if there(area) {
                chain := [Screenshot.MonitorAt(x, y), area]
                for control in Screenshot.InnerOf(area)
                    if (there(control) && control.W * control.H < chain[chain.Length].W * chain[chain.Length].H)
                        chain.Push(control)
                Screenshot.Level := Min(Max(Screenshot.Level, 1 - chain.Length), 0)
                return chain[chain.Length + Screenshot.Level]
            }
        Screenshot.Level := 0
        return Screenshot.MonitorAt(x, y)
    }
    static InnerOf(window) {                                                ; its controls, found once; none without "controls"
        if !Screenshot.Inner.Has(window.Hwnd)
            Screenshot.Inner[window.Hwnd] := (Settings.Get("Detect") = "controls") ? Screenshot.ControlsOf(window) : []
        return Screenshot.Inner[window.Hwnd]
    }
    static ControlsOf(window) {                                             ; the larger ones first
        controls := [], order := ""
        try for hwnd in WinGetControlsHwnd(window.Hwnd)
            if (DllCall("IsWindowVisible", "Ptr", hwnd) && IsObject(area := Screenshot.FrameOf(hwnd, true)))
                controls.Push(area), order .= area.W * area.H "|" controls.Length "`n"
        sorted := []
        Loop Parse, Sort(RTrim(order, "`n"), "N R"), "`n"
            if (A_LoopField != "")
                sorted.Push(controls[StrSplit(A_LoopField, "|")[2]])
        return sorted
    }

    ;--- edges the outline goes to by itself while it is dragged (Settings.Snap; not with Alt held) ---
    ; The edge of a window, a control ("controls") or a monitor near a line of the outline, else the line as it is. at: where it is, before
    ; this pixel; other: where the mouse is along it; across: an x (a vertical line), else a y. An edge hidden by another window doesn't count
    static SnapTo(at, other, across) {
        near := Round(8 * Screenshot.MonitorAt(across ? at : other, across ? other : at).Scale), best := at, gap := near + 1
        top := (from) => Screenshot.WindowAt(across ? from : other, across ? other : from)
        try_(area, seen) {
            low := across ? area.X : area.Y, high := low + (across ? area.W : area.H), start := across ? area.Y : area.X, end := start + (across ? area.H : area.W)
            if (other < start - near || other >= end + near)
                return
            for edge in [low, high]
                if (Abs(edge - at) < gap && (!seen || Screenshot.IsSeen(area, edge = low ? low : high - 1, Min(Max(other, start), end - 1), across)))
                    gap := Abs(edge - at), best := edge
        }
        for area in Screenshot.Windows
            try_(area, true)
        for window in [top(at), top(at - 1)]
            if IsObject(window)
                for control in Screenshot.InnerOf(window)
                    try_(control, false)
        try_(Screenshot.MonitorAt(across ? at : other, across ? other : at), false)
        return best
    }
    static WindowAt(x, y) {
        for area in Screenshot.Windows
            if (x >= area.X && x < area.X + area.W && y >= area.Y && y < area.Y + area.H)
                return area
        return ""
    }
    static IsSeen(window, at, other, across) => IsObject(front := Screenshot.WindowAt(across ? at : other, across ? other : at)) && front.Hwnd = window.Hwnd
    static Snaps => Settings.Get("Snap") && !GetKeyState("Alt")

    ; The area from where the mouse went down to where it is, both pixels in it
    static Drawn(start, x, y) {
        left := Min(start.X, x), right := Max(start.X, x) + 1, top := Min(start.Y, y), bottom := Max(start.Y, y) + 1
        if Screenshot.Snaps {
            fromLeft := start.X <= x, fromTop := start.Y <= y
            l := Screenshot.SnapTo(left, fromLeft ? start.Y : y, true), r := Screenshot.SnapTo(right, fromLeft ? y : start.Y, true)
            t := Screenshot.SnapTo(top, fromTop ? start.X : x, false), b := Screenshot.SnapTo(bottom, fromTop ? x : start.X, false)
            if (r > l)
                left := l, right := r
            if (b > t)
                top := t, bottom := b
        }
        return {X: left, Y: top, W: right - left, H: bottom - top}
    }

    ; The area whose edge or corner is dragged: the edges that move
    static Snapped(area, part, x, y) {
        if (part = "Move" || !Screenshot.Snaps)
            return area
        left := area.X, right := area.X + area.W, top := area.Y, bottom := area.Y + area.H
        if (TextTools.Match(part, "[WE]"))
            (Abs(left - x) < Abs(right - x)) ? left := Screenshot.SnapTo(left, y, true) : right := Screenshot.SnapTo(right, y, true)
        if (TextTools.Match(part, "[NS]"))
            (Abs(top - y) < Abs(bottom - y)) ? top := Screenshot.SnapTo(top, x, false) : bottom := Screenshot.SnapTo(bottom, x, false)
        return (right > left && bottom > top) ? {X: left, Y: top, W: right - left, H: bottom - top} : area
    }

    static LastArea() {
        area := Settings.Recall("LastArea")
        for name in ["X", "Y", "W", "H"]
            if !(area is Map && IsInteger(area.Get(name, "")))
                return ""
        return Screenshot.Inside(area["X"], area["Y"], area["X"] + area["W"], area["Y"] + area["H"], 1)
    }

    ;---------------------------------------------------------------------------
    ; The overlay
    ;---------------------------------------------------------------------------
    static Keys := ["Esc", "Enter", "Left", "Right", "Up", "Down", "+Left", "+Right", "+Up", "+Down", "^Left", "^Right", "^Up", "^Down", "^+Left", "^+Right", "^+Up", "^+Down"
        , "^c", "^s", "^z", "^y", "^+z", "^a", "Del", "c", "r", "f"]
    static ShowOverlay() {
        Screenshot.Dim := Picture(Screenshot.W, Screenshot.H)               ; new: black
        DllCall("msimg32\AlphaBlend", "Ptr", Screenshot.Dim.Dc, "Int", 0, "Int", 0, "Int", Screenshot.W, "Int", Screenshot.H
            , "Ptr", Screenshot.Screen.Dc, "Int", 0, "Int", 0, "Int", Screenshot.W, "Int", Screenshot.H, "UInt", Round((100 - Settings.Get("Dim")) * 2.55) << 16)
        g := Screenshot.Overlay := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale", "ALTRun Screenshot")
        for message, name in Map(0xF, "OnPaint", 0x14, "OnErase", 0x20, "OnCursor", 0x200, "OnMove", 0x201, "OnDown", 0x202, "OnUp", 0x203, "OnDouble", 0x205, "OnCancel", 0x208, "OnMiddle", 0x100, "OnKeyDown", 0x20A, "OnWheel", 0x112, "OnCommand")
            OnMessage(message, ObjBindMethod(Screenshot, name))
        Screenshot.KeysOn(true)
        MouseGetPos(&x, &y), Screenshot.Mouse := {X: x, Y: y}, Screenshot.Hover := Screenshot.TargetAt(x, y), Marks.Scale := Screenshot.MonitorAt(x, y).Scale
        DllCall("SetWindowPos", "Ptr", g.Hwnd, "Ptr", -1, "Int", Screenshot.X, "Int", Screenshot.Y, "Int", Screenshot.W, "Int", Screenshot.H, "UInt", 0x40)   ; SWP_SHOWWINDOW
        DllCall("UpdateWindow", "Ptr", g.Hwnd)                              ; painted first: AutoHotkey waits 100 ms after activating a window
        delay := SetWinDelay(-1)
        try WinActivate(g.Hwnd)
        SetWinDelay(delay)
    }
    static IsOverlay(hwnd) => IsObject(Screenshot.Overlay) && hwnd = Screenshot.Overlay.Hwnd

    ; Hotkeys, so they work without the focus too; off while a text is typed
    static KeysOn(on) {
        for key in Screenshot.Keys
            Hotkey(key, Screenshot.OnKey.Bind(Screenshot), on ? "On" : "Off")
    }

    static CloseOverlay() {
        Screenshot.CloseBar(), Screenshot.KeysOn(false)
        overlay := Screenshot.Overlay, Screenshot.Overlay := "", overlay.Destroy()
        WinSetTitle("ALTRunScreenshot", A_ScriptHwnd)
        try WinActivate(Screenshot.Before)                                  ; back to where the user was, to paste there
    }

    static OnKey(key, *) {
        name := LTrim(key, "+^"), shift := InStr(key, "+") > 0, ctrl := InStr(key, "^") > 0
        if (!IsObject(Screenshot.Overlay) || Screenshot.Waiting && key != "Esc")
            return
        if Screenshot.Adjusting {
            switch key {
                case "Esc":   return (Marks.Tool != "") ? Screenshot.Do(Marks.Tool) : ExitApp()   ; first puts the tool away
                case "Enter", "^c": return Screenshot.Do("Done")
                case "^s":    return Screenshot.Do("Save")
                case "^z":    return Screenshot.Do("Undo")
                case "^y", "^+z": return Screenshot.Do("Redo")
                case "Del":   return Marks.Selected ? (Marks.Remove(Marks.Selected), Screenshot.RedrawAll(), Screenshot.RefreshBar()) : 0
                case "c", "r", "f", "^a": return
            }
            return Screenshot.KeyAdjust(name, shift, ctrl ? 10 : 1)
        }
        step := (shift || ctrl) ? 10 : 1, MouseGetPos(&x, &y)
        switch key {
            case "Esc":   ExitApp()
            case "Enter": Screenshot.Chosen(Screenshot.MonitorAt(x, y))
            case "^a":    Screenshot.Chosen({X: Screenshot.X, Y: Screenshot.Y, W: Screenshot.W, H: Screenshot.H}, false)
            case "r":     IsObject(area := Screenshot.LastArea()) ? Screenshot.Chosen(area) : 0
            case "f":     Screenshot.Free := !Screenshot.Free, Notice.Show(Words.Get(Screenshot.Free ? "FreeOn" : "FreeOff"), 1500), Screenshot.RedrawAll()
            case "c":
                color := "#" Format("{:06X}", Screenshot.Screen.Pixel(x - Screenshot.X, y - Screenshot.Y))
                Notice.Show(Clip.Write(color) ? Words.Get("ColorCopied", color) : Words.Get("ClipboardBusy", ""), 1500)
            case "^c", "^s", "^z", "^y", "^+z", "Del": return
            default:
                DllCall("SetCursorPos", "Int", x + ((name = "Left") ? -step : (name = "Right") ? step : 0), "Int", y + ((name = "Up") ? -step : (name = "Down") ? step : 0))
        }
    }

    ; The keys once more, for when their hotkeys don't come (Enter and the arrows need a keyboard hook, which another program can hold up)
    static OnKeyDown(wParam, lParam, msg, hwnd) {
        static names := Map(27, "Esc", 13, "Enter", 37, "Left", 38, "Up", 39, "Right", 40, "Down", 46, "Del", 65, "a", 67, "c", 70, "f", 82, "r", 83, "s", 89, "y", 90, "z")
        if (!Screenshot.IsOverlay(hwnd) || !names.Has(wParam))
            return
        key := (GetKeyState("Ctrl") ? "^" : "") (GetKeyState("Shift") ? "+" : "") names[wParam]
        for known in Screenshot.Keys
            if (known = key) {
                SetTimer(() => Screenshot.OnKey(key), -1)
                return 0
            }
    }

    static OnCommand(wParam, lParam, msg, hwnd) => (Screenshot.IsOverlay(hwnd) && (wParam & 0xFFF0) = 0xF100) ? 0 : ""   ; Alt (no snapping) doesn't open a menu
    static OnErase(wParam, lParam, msg, hwnd) => Screenshot.IsOverlay(hwnd) ? 1 : ""
    static OnCursor(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        static shapes := Map("", 32515, "Move", 32646, "NW", 32642, "SE", 32642, "NE", 32643, "SW", 32643, "N", 32645, "S", 32645, "W", 32644, "E", 32644, "Mark", 32649, "Start", 32649, "End", 32649)   ; IDC_...
        MouseGetPos(&x, &y), part := IsObject(grab := Screenshot.Grab) ? (grab.Part = "Mark" ? grab.Handle : grab.Part) : Screenshot.MarkPartAt(x, y)
        if (part = "" && (part := Screenshot.PartAt(x, y)) = "Move" && Marks.Tool != "")
            part := ""
        DllCall("SetCursor", "Ptr", DllCall("LoadCursor", "Ptr", 0, "Ptr", shapes[part], "Ptr"))
        return 1
    }

    ; Where the mouse was when a message was sent: when this program is busy (just started, a slow PC) it is somewhere else by now
    static MouseThen(lParam, &x, &y) => (x := Screenshot.X + (lParam << 48 >> 48), y := Screenshot.Y + (lParam << 32 >> 48))

    static OnDown(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        if Screenshot.Waiting
            return 0
        ; Mouse too: the move to here may not have come, and a drag that ends where the one before did would count as not moved
        Screenshot.MouseThen(lParam, &x, &y), px := x - Screenshot.X, py := y - Screenshot.Y, Screenshot.Mouse := {X: x, Y: y}
        if Screenshot.EndText()                                             ; a click beside the text being typed only ends it
            return 0
        DllCall("SetCapture", "Ptr", hwnd), part := Screenshot.PartAt(x, y)
        if ((handle := Screenshot.MarkPartAt(x, y)) != "") {                ; a mark: selected, and moved or its size changed
            index := (handle = "Mark") ? Marks.At(px, py) : Marks.Selected
            if (Marks.Selected != index)
                Marks.Selected := index, Screenshot.Redraw()
            Screenshot.Grab := {Part: "Mark", Handle: handle, From: Marks.List[index].Clone(), X: x, Y: y, Moved: false}
            return 0
        }
        if (part = "Move" && Marks.Tool != "") {
            Marks.Selected := 0
            if (Marks.Tool = "Text") {
                DllCall("ReleaseCapture"), Screenshot.Redraw(), SetTimer(() => Screenshot.TypeText({Type: "Text", X1: px, Y1: py, X2: px, Y2: py, Color: Marks.Color, Width: Marks.Width, Opacity: Marks.Opacity, Look: Marks.Look, Font: Marks.Font, Text: ""}), -1)
                return 0
            }
            Marks.Current := Marks.New(px, py), Screenshot.Redraw()
            return 0
        }
        if Marks.Selected
            Marks.Selected := 0, Screenshot.Redraw(), Screenshot.RefreshBar()
        if (part != "")
            Screenshot.Grab := {Part: part, X: x, Y: y, Area: Screenshot.Area.Clone()}
        else
            Screenshot.Hover := Screenshot.TargetAt(x, y), Screenshot.Start := {X: x, Y: y}, Screenshot.Lasso := (Screenshot.Free && !Screenshot.Adjusting) ? [[px, py]] : Screenshot.Lasso
        return 0
    }

    static OnMove(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        ; the button isn't held any more, but its message went elsewhere (the Start menu or a question of Windows came up): let go there
        if (msg = 0x200 && !(wParam & 1) && (IsObject(Marks.Current) || IsObject(Screenshot.Grab) || IsObject(Screenshot.Start)))
            return Screenshot.LetGo()
        Screenshot.MouseThen(lParam, &x, &y)
        if (x = Screenshot.Mouse.X && y = Screenshot.Mouse.Y)
            return
        dx := x - Screenshot.Mouse.X, dy := y - Screenshot.Mouse.Y, Screenshot.Mouse := {X: x, Y: y}
        if IsObject(Marks.Current)
            Marks.Stretch(Marks.Current, x - Screenshot.X, y - Screenshot.Y, GetKeyState("Shift")), (Marks.Current.Type = "Spot") && Marks.Rebuild()
        else if IsObject(grab := Screenshot.Grab) {
            if (grab.Part = "Mark") {
                if (!grab.Moved && Abs(x - grab.X) + Abs(y - grab.Y) < Screenshot.DragPx)
                    return
                if !grab.Moved
                    Marks.Remember(), grab.Moved := true, dx := x - grab.X, dy := y - grab.Y
                mark := Marks.List[Marks.Selected]
                (grab.Handle = "Mark") ? Marks.Move(mark, dx, dy) : Marks.Resize(mark, grab.From, grab.Handle, x - grab.X, y - grab.Y, GetKeyState("Shift"))
                Marks.Rebuild(), Screenshot.RedrawAll()
                return
            }
            Screenshot.ShowBarNow(false)
            Screenshot.Area := Screenshot.Snapped(Screenshot.Changed(grab.Area, grab.Part, x - grab.X, y - grab.Y), grab.Part, x, y)
        } else if IsObject(start := Screenshot.Start) {
            if (IsObject(Screenshot.Area) && !Screenshot.Adjusting || Abs(x - start.X) >= Screenshot.DragPx || Abs(y - start.Y) >= Screenshot.DragPx) {
                Screenshot.Leave()
                if Screenshot.Free {                                        ; the area is what the line goes around
                    Screenshot.Lasso.Push([x - Screenshot.X, y - Screenshot.Y]), a := IsObject(Screenshot.Area) ? Screenshot.Area : {X: start.X, Y: start.Y, W: 1, H: 1}
                    left := Min(a.X, x), top := Min(a.Y, y), Screenshot.Area := {X: left, Y: top, W: Max(a.X + a.W, x + 1) - left, H: Max(a.Y + a.H, y + 1) - top}
                } else
                    Screenshot.Area := Screenshot.Drawn(start, x, y)
            }
        } else if Screenshot.Adjusting
            return
        else
            Screenshot.Hover := Screenshot.TargetAt(x, y)
        Screenshot.Redraw()
    }

    static OnUp(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        Screenshot.OnMove(wParam, lParam, msg, hwnd)                        ; the last move may not have come (a redraw was still running)
        return Screenshot.LetGo()
    }
    static LetGo() {
        DllCall("ReleaseCapture")
        if IsObject(mark := Marks.Current) {
            Marks.Current := ""
            if Marks.IsThere(mark)
                Screenshot.AddMark(mark)
            else if (mark.Type = "Spot")
                Marks.Rebuild()
            Screenshot.RedrawAll(), Screenshot.RefreshBar()
        } else if IsObject(Screenshot.Grab)
            Screenshot.Grab := "", Screenshot.Redraw(), Screenshot.ShowBarNow(true), Screenshot.RefreshBar(), Screenshot.HideSoon()
        else if IsObject(Screenshot.Start) {
            Screenshot.Start := ""
            if !Screenshot.Adjusting {                                      ; (adjusting: a click outside the outline does nothing)
                area := IsObject(Screenshot.Area) ? Screenshot.Area : Screenshot.Hover
                SetTimer(() => Screenshot.Chosen(area), -1)                 ; not in the message itself: the window may be destroyed there
            }
        }
        return 0
    }

    ; Drawn: selected, so that it can be moved and its size changed at once. Not a line drawn by hand: the next stroke often starts on the one before
    static AddMark(mark) => (Marks.Add(mark), Marks.Selected := mark.HasOwnProp("Points") ? 0 : Marks.List.Length)

    static OnDouble(wParam, lParam, msg, hwnd) {                            ; the second press of a double-click
        if !Screenshot.IsOverlay(hwnd)
            return
        Screenshot.MouseThen(lParam, &x, &y), index := Marks.At(x - Screenshot.X, y - Screenshot.Y)
        if ((Marks.Tool = "" || index && index = Marks.Selected) && Screenshot.PartAt(x, y) = "Move") {
            if (index && Marks.List[index].Type = "Text")                   ; a text: typed on
                return (SetTimer(() => Screenshot.TypeText(Marks.List[index].Clone(), index), -1), 0)
            if (!index && Screenshot.MarkPartAt(x, y) = "")                 ; (its handles go out a little further than the mark)
                return (SetTimer(() => Screenshot.Do("Done"), -1), 0)
        }
        return Screenshot.OnDown(wParam, lParam, msg, hwnd)                 ; also any other mark: selected with a click, then pulled at once
    }

    ; The middle button (Settings.Middle): pins, saves or reads the area, or the window under the mouse
    static OnMiddle(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        id := Map("pin", "Pin", "save", "Save", "ocr", "Ocr").Get(Settings.Get("Middle"), ""), area := Screenshot.Hover
        if (id = "" || Screenshot.Waiting || IsObject(Marks.Current) || IsObject(Screenshot.Grab) || IsObject(Screenshot.Start))
            return 0
        if Screenshot.Adjusting
            SetTimer(() => Screenshot.Do(id), -1)
        else if area.W
            SetTimer(() => (Screenshot.Then := id, Screenshot.Chosen(area)), -1)
        return 0
    }

    static OnCancel(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        if Screenshot.EndText()
            return 0
        if IsObject(Marks.Current)
            Marks.Current := "", Marks.Rebuild(), DllCall("ReleaseCapture")
        else if (Marks.Tool != "")                                          ; puts the tool away
            SetTimer(() => Screenshot.Do(Marks.Tool), -1)
        else if (!IsObject(Screenshot.Start) && !Screenshot.Adjusting)
            ExitApp()
        else {
            DllCall("ReleaseCapture"), Screenshot.Grab := "", Screenshot.Leave()
            MouseGetPos(&x, &y), Screenshot.Mouse := {X: x, Y: y}
            Screenshot.Start := "", Screenshot.Area := "", Marks.Selected := 0, Screenshot.Lasso := [], Screenshot.Hover := Screenshot.TargetAt(x, y)
        }
        Screenshot.RedrawAll()
        return 0
    }

    ; How far the wheel was turned, up: more than 0. While a turn is still being drawn the next ones would be dropped by AutoHotkey, so
    ; they wait (Critical); Windows makes one message of those waiting. A wheel without notches sends parts of a turn: they add up
    static Turns(wParam) {
        static rest := 0
        Critical(-1), delta := wParam << 32 >> 48, rest := (rest * delta < 0) ? delta : rest + delta
        turns := rest // 120, rest -= turns * 120
        return turns
    }

    ; Choosing: the window around it / the control inside it; with a tool or a mark selected: its width, with Ctrl its opacity
    static OnWheel(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        turns := Screenshot.Turns(wParam), up := turns > 0
        if !turns
            return 0
        if Screenshot.Adjusting {
            if (Marks.Type = "")
                return 0
            name := (Marks.Type = "Spot") ? "Dark" : Marks.Hides(Marks.Type) ? "Block" : (wParam & 8) ? Marks.OpacityName : "Width", value := Marks.Style(name)   ; MK_CONTROL
            Loop Abs(turns)
                switch name {
                    case "Dark":    value := Marks.NextDark(value, up)
                    case "Block":   value := Marks.NextBlock(value, up)
                    case "Opacity", "FillOpacity": value := Min(Max((up ? value // 10 + 1 : Ceil(value / 10) - 1) * 10, 10), 100)
                    case "Width":   value := Min(Max(value + (up ? 1 : -1), 1), Marks.MaxWidth)
                }
            Screenshot.Restyle({%name%: value}, true)
            return 0
        }
        Screenshot.Level -= turns, Screenshot.Hover := Screenshot.TargetAt(Screenshot.Mouse.X, Screenshot.Mouse.Y), Screenshot.Redraw()
        return 0
    }

    ;---------------------------------------------------------------------------
    ; Changing the outline
    ;---------------------------------------------------------------------------
    ; An area was chosen: its outline can be changed, or it is taken at once
    static Chosen(area, ctrl := GetKeyState("Ctrl")) {
        if (!IsObject(Screenshot.Overlay) || !IsObject(area := Screenshot.Inside(area.X, area.Y, area.X + area.W, area.Y + area.H)))
            return
        if (Screenshot.Then != "")
            return Screenshot.TakeHidden(area, Screenshot.Then)
        if ((Settings.Get("AfterChoosing") = "adjust") = ctrl)       ; Ctrl: the other way (not that of Ctrl+A)
            return Screenshot.TakeHidden(area)
        Marks.Color := Settings.Recall("Color", Marks.Color), Marks.Width := Settings.Recall("Width", Marks.Width)
        Marks.Color := IsInteger(Marks.Color) ? Integer(Marks.Color) : 0xE81123, Marks.Width := IsInteger(Marks.Width) ? Min(Max(Integer(Marks.Width), 1), Marks.MaxWidth) : 3
        block := Settings.Recall("Block"), Marks.Block := (block = 2 || block = 8) ? Integer(block) : 4, Marks.Dash := Settings.Recall("Dash", 0) = 1
        opacity := Settings.Recall("Opacity", 100), Marks.Opacity := IsInteger(opacity) ? Min(Max(Integer(opacity), 10), 100) : 100
        fill := Settings.Recall("FillColor", -1), Marks.FillColor := IsInteger(fill) ? Min(Max(Integer(fill), -1), 0xFFFFFF) : -1, Marks.Border := Marks.FillColor = -1 || Settings.Recall("Border", 1) != 0
        opacity := Settings.Recall("FillOpacity", 100), Marks.FillOpacity := IsInteger(opacity) ? Min(Max(Integer(opacity), 10), 100) : 100
        for head in Marks.Heads
            Marks.Head := (Settings.Recall("Head") = head) ? head : Marks.Head
        for look in Marks.Looks
            Marks.Look := (Settings.Recall("Look") = look) ? look : Marks.Look
        dark := Settings.Recall("Dark", 60), Marks.Dark := IsInteger(dark) ? Min(Max(Integer(dark), 10), 90) : 60, Marks.Shape := (Settings.Recall("Shape") = "Ellipse") ? "Ellipse" : "Round"
        font := Settings.Recall("Font"), Marks.Font := IsObject(font) ? "" : Gdip.FontName(font)
        Screenshot.Area := area, Screenshot.Adjusting := true, Screenshot.Start := "", Screenshot.RedrawAll(), Screenshot.Note("chosen " area.W " x " area.H)
        Screenshot.Bar := Toolbar([Marks.Tools*], Screenshot.Overlay.Hwnd, (id) => Screenshot.Do(id))
        Screenshot.Bar.Ids.Push("|", "Undo", "Redo", "|", "Scroll", "Record", "Ocr", "Pin", "Save", "|", "Cancel", "Done")
        Screenshot.PlaceBar(), Screenshot.HideSoon()
    }

    ; Back to choosing: a new area is drawn, or a right click
    static Leave() {
        if Screenshot.Adjusting
            Screenshot.Adjusting := false, Screenshot.Wanted := "", Screenshot.CloseBar(), Screenshot.Level := 0, Screenshot.Area := "", Screenshot.Lasso := Screenshot.Free ? [[Screenshot.Start ? Screenshot.Start.X - Screenshot.X : 0, Screenshot.Start ? Screenshot.Start.Y - Screenshot.Y : 0]] : []
    }

    ; What the mouse is over while the outline can be changed: an edge or corner ("NW", "N"...), "Move" inside, "" outside.
    ; With a tool chosen only the eight handles change the outline, so it can be drawn up to the edge
    static PartAt(x, y) {
        if !Screenshot.Adjusting
            return ""
        a := Screenshot.Area, near := Round(8 * Screenshot.MonitorAt(x, y).Scale), inner := Min(near, Min(a.W, a.H) // 4)
        if (x < a.X - near || y < a.Y - near || x > a.X + a.W + near || y > a.Y + a.H + near)
            return ""
        part := (y <= a.Y + inner ? "N" : y >= a.Y + a.H - inner ? "S" : "") (x <= a.X + inner ? "W" : x >= a.X + a.W - inner ? "E" : "")
        if (Marks.Tool != "" && StrLen(part) = 1 && ((part = "N" || part = "S") ? Abs(x - a.X - a.W // 2) : Abs(y - a.Y - a.H // 2)) > near)
            part := (x >= a.X && y >= a.Y && x < a.X + a.W && y < a.Y + a.H) ? "Move" : ""
        else if (part = "")
            part := "Move"
        return part
    }

    ; What the mouse would take of the marks: a handle of the one selected (its Id), "Mark" to move one, "" neither. With a tool chosen only the
    ; one just drawn, so that others can be drawn over, and with Ctrl none: the next one can start on it
    static MarkPartAt(x, y) {
        px := x - Screenshot.X, py := y - Screenshot.Y
        if (!Screenshot.Adjusting || Marks.Tool != "" && (!Marks.Selected || GetKeyState("Ctrl")))
            return ""
        if (Marks.Selected && (id := Marks.HandleAt(Marks.List[Marks.Selected], px, py)) != "")
            return id
        return (Screenshot.PartAt(x, y) = "Move" && (index := Marks.At(px, py)) && (Marks.Tool = "" || index = Marks.Selected)) ? "Mark" : ""
    }

    ; The area with a part of it moved by dx, dy: never smaller than a pixel, never off the screen; an edge pulled past the other turns it over
    static Changed(area, part, dx, dy) {
        left := area.X, top := area.Y, right := area.X + area.W, bottom := area.Y + area.H
        maxX := Screenshot.X + Screenshot.W, maxY := Screenshot.Y + Screenshot.H
        if (part = "Move")
            return {X: Min(Max(left + dx, Screenshot.X), maxX - area.W), Y: Min(Max(top + dy, Screenshot.Y), maxY - area.H), W: area.W, H: area.H}
        left += InStr(part, "W") ? dx : 0, right += InStr(part, "E") ? dx : 0, top += InStr(part, "N") ? dy : 0, bottom += InStr(part, "S") ? dy : 0
        x := Min(Max(Min(left, right), Screenshot.X), maxX - 1), y := Min(Max(Min(top, bottom), Screenshot.Y), maxY - 1)
        return {X: x, Y: y, W: Max(Min(Max(left, right), maxX) - x, 1), H: Max(Min(Max(top, bottom), maxY) - y, 1)}
    }

    static KeyAdjust(name, resize, step) {                                  ; Shift: the right / bottom edge
        dx := (name = "Left") ? -step : (name = "Right") ? step : 0, dy := (name = "Up") ? -step : (name = "Down") ? step : 0, area := Screenshot.Area
        if Marks.Selected
            Marks.Remember(), Marks.Move(Marks.List[Marks.Selected], dx, dy), Marks.Rebuild(), Screenshot.RedrawAll()
        else if (!resize || area.W + dx >= 1 && area.H + dy >= 1)
            Screenshot.Area := Screenshot.Changed(area, resize ? "SE" : "Move", dx, dy), Screenshot.Redraw(), Screenshot.PlaceBar(), Screenshot.HideSoon()
    }

    ;---------------------------------------------------------------------------
    ; The bar
    ;---------------------------------------------------------------------------
    static PlaceBar() {
        if IsObject(Screenshot.Bar)
            area := Screenshot.Adjusting ? Screenshot.Area : Screenshot.Taken, Screenshot.Bar.Place(area, Screenshot.MonitorAt(area.X + area.W - 1, area.Y + area.H - 1, true))
    }
    static RefreshBar() => IsObject(Screenshot.Bar) ? Screenshot.Bar.Refresh() : 0
    static ShowBarNow(show) {                                               ; out of the way while the outline is dragged
        if IsObject(Screenshot.Bar)
            show ? Screenshot.PlaceBar() : Screenshot.Bar.Hide()
    }
    static CloseBar() {
        if IsObject(Screenshot.Bar)
            Screenshot.Bar.Close(), Screenshot.Bar := ""
    }

    ; A button of the bar, or its key
    static Do(id) {
        if TextTools.Match(id, "^(Width|Block|Dark)(\d+)$", &m)
            return Screenshot.Restyle({%m[1]%: Integer(m[2])})
        if TextTools.Match(id, "^(Color(\d+)|None\w+)$", &m)
            return Screenshot.Restyle(Marks.Colored((m[2] = "") ? -1 : Integer(m[2])))
        if TextTools.Match(id, "^(Head|Look)(\w+)$", &m)
            return Screenshot.Restyle({%m[1]%: m[2]})
        if TextTools.Match(id, "^Spot(\w+)$", &m)
            return Screenshot.Restyle({Shape: m[1]})
        for tool in Marks.Tools
            if (tool = id) {
                Screenshot.EndText(), Marks.Tool := (Marks.Tool = id) ? "" : id, Marks.Selected := 0
                return (Screenshot.RedrawAll(), Screenshot.RefreshBar())
            }
        switch id {
            case "Border", "Fill": Marks.Target := id, Screenshot.RefreshBar()
            case "Dash":   Screenshot.Restyle({Dash: Marks.Style(id) ? 0 : 1})
            case "Opacity": Screenshot.Restyle({%Marks.OpacityName%: Marks.NextOpacity(Marks.Style(Marks.OpacityName))})
            case "More":   Screenshot.PickColor()
            case "Font":   Screenshot.PickFont()
            case "Undo":   Screenshot.EndText(), Marks.Undo(), Screenshot.RedrawAll(), Screenshot.RefreshBar()
            case "Redo":   Screenshot.EndText(), Marks.Redo(), Screenshot.RedrawAll(), Screenshot.RefreshBar()
            case "Cancel": ExitApp()
            default:
                Screenshot.EndText()
                if Screenshot.MustWait(id)
                    return
                if IsObject(Screenshot.Overlay)
                    Screenshot.Take(Screenshot.Area, id)
                else
                    Screenshot.Act(id)
        }
    }

    ; Another color, width, size, opacity... ({Color: ...}): for the text being typed or the mark selected; with a tool chosen for what is drawn next too
    static Restyle(values, wheel := false) {
        if (Marks.Tool != "")
            for name, value in values.OwnProps()
                Marks.%name% := value, Settings.Remember(name, value)
        if values.HasOwnProp("Block")                                       ; a mark has it as its width
            values := {Width: values.Block}
        if IsObject(Screenshot.Editor) {
            for name, value in values.OwnProps()
                Screenshot.Editor.Mark.%name% := value
            Screenshot.Editor.Restyle()
        } else if (IsObject(Marks.Active) || values.HasOwnProp("Dark") && Marks.Spots.Length)   ; how dark: seen at once, also with the tool chosen
            Marks.Change(values, wheel), Screenshot.RedrawAll()
        Screenshot.RefreshBar()
    }

    ;---------------------------------------------------------------------------
    ; E-mail addresses and phone numbers covered by themselves (Settings.HidePrivate). Looking takes about two seconds: it is done while the
    ; outline can be changed, and again for another area; a copy, a file or a pin asked for meanwhile waits for it
    ;---------------------------------------------------------------------------
    static Looking := false, Waiting := false, Wanted := "", Looked := "", Covered := []
    static AreaKey => Screenshot.Area.X "," Screenshot.Area.Y "," Screenshot.Area.W "," Screenshot.Area.H
    static Hides(id := "") => Settings.Get("HidePrivate") && id != "Scroll" && id != "Record"   ; those take the screen as it is then

    static HideSoon() {
        static look := () => Screenshot.HideNow()
        if Screenshot.Hides()
            SetTimer(look, -300)
    }
    static HideNow() {
        if (Screenshot.Looking || !Screenshot.Adjusting || !IsObject(Screenshot.Overlay) || Screenshot.Looked = Screenshot.AreaKey)
            return
        if IsObject(Screenshot.Grab)                                        ; still being dragged
            return Screenshot.HideSoon()
        area := Screenshot.Area, key := Screenshot.AreaKey, found := Screenshot.CoverIn(area)
        if (!Screenshot.Adjusting || !IsObject(Screenshot.Overlay))
            return
        if (key != Screenshot.AreaKey)                                      ; changed meanwhile
            return Screenshot.HideSoon()
        id := Screenshot.Wanted, Screenshot.Wanted := ""
        if (found || id != "" && Screenshot.AskUnhidden())
            Screenshot.Looked := key, (id != "") ? SetTimer(() => Screenshot.Do(id), -1) : 0
    }
    static MustWait(id) {
        if (!Screenshot.Hides(id) || !Screenshot.Adjusting || Screenshot.Looked = Screenshot.AreaKey)
            return false
        Screenshot.Wanted := id, Screenshot.ShowLooking(Screenshot.Area), SetTimer(() => Screenshot.HideNow(), -1)
        return true
    }

    ; Takes the area at once, as it is chosen: looks first
    static TakeHidden(area, action := "") {
        if Screenshot.Hides(action) {
            Screenshot.Waiting := true, Screenshot.Area := area
            if IsObject(Screenshot.Overlay)
                Screenshot.RedrawAll()
            found := Screenshot.CoverIn(area), Screenshot.Waiting := false
            if (!found && !Screenshot.AskUnhidden())
                ExitApp()
        }
        Screenshot.Take(area, action)
    }

    ; Looks and covers what is there with gray (a mosaic of a number can be worked out again), except where one was before (the user may have deleted it); false: could not look
    static CoverIn(area) {
        Screenshot.Looking := true, Screenshot.ShowLooking(area), x := area.X - Screenshot.X, y := area.Y - Screenshot.Y
        places := Reader.Private(Picture(area.W, area.H).Copy(Marks.Source.Dc, x, y)), Screenshot.Looking := false, Notice.Hide()
        if !IsObject(places)
            return false
        fresh := []
        for place in places {
            box := {X: x + place.X - 3, Y: y + place.Y - 3, W: place.W + 6, H: place.H + 6}, known := false
            for old in Screenshot.Covered
                known := known || box.X >= old.X - 4 && box.Y >= old.Y - 4 && box.X + box.W <= old.X + old.W + 4 && box.Y + box.H <= old.Y + old.H + 4
            if !known
                fresh.Push(box), Screenshot.Covered.Push(box)
        }
        if fresh.Length {
            Marks.Remember()
            for box in fresh
                Marks.List.Push({Type: "Rect", X1: box.X, Y1: box.Y, X2: box.X + box.W, Y2: box.Y + box.H, Color: 0x6E6E6E, Width: 1, FillColor: 0x6E6E6E})
            Marks.Rebuild(), Screenshot.RedrawAll(), Screenshot.RefreshBar()
        }
        return true
    }
    static ShowLooking(area) => Notice.Show(Words.Get("Looking"), 0, area)
    static AskUnhidden() => MsgBox(Words.Get("NotHidden"), "ALTRun", 0x131 (IsObject(Screenshot.Overlay) ? " Owner" Screenshot.Overlay.Hwnd : "")) = "OK"   ; Cancel is chosen first

    static PickColor() {
        static custom := Buffer(64, 0xFF)
        cc := Buffer(72, 0), rgb := (Marks.ColorNow = -1) ? Marks.Style("Color") : Marks.ColorNow, bgr := (rgb & 255) << 16 | rgb & 0xFF00 | rgb >> 16
        NumPut("UInt", 72, cc), NumPut("Ptr", Screenshot.Overlay.Hwnd, cc, 8), NumPut("UInt", bgr, cc, 24), NumPut("Ptr", custom.Ptr, cc, 32), NumPut("UInt", 0x103, cc, 40)
        Screenshot.KeysOn(false)
        if DllCall("comdlg32\ChooseColorW", "Ptr", cc)
            bgr := NumGet(cc, 24, "UInt"), Screenshot.Do("Color" ((bgr & 255) << 16 | bgr & 0xFF00 | bgr >> 16))
        IsObject(Screenshot.Editor) ? WinActivate(Screenshot.Editor.Gui.Hwnd) : Screenshot.KeysOn(true)   ; back to typing
    }

    static PickFont() {                                                     ; "": the usual one
        Screenshot.KeysOn(false), name := FontPicker.Pick(Marks.FontOf({Font: Marks.Style("Font")}))
        if (name != "")
            Screenshot.Restyle({Font: (name = FontPicker.Usual) ? "" : name})
        IsObject(Screenshot.Editor) ? WinActivate(Screenshot.Editor.Gui.Hwnd) : Screenshot.KeysOn(true)   ; back to typing
    }

    ;---------------------------------------------------------------------------
    ; Typing a text
    ;---------------------------------------------------------------------------
    static TypeText(mark, index := 0) {
        if index
            Marks.Remember(), Marks.List.RemoveAt(index), Marks.Selected := 0, Marks.Rebuild(), Screenshot.RedrawAll()
        Screenshot.KeysOn(false), Screenshot.Editor := TextEditor(mark), index ? Screenshot.RefreshBar() : 0
    }
    ; Ends it, the text becomes a mark; false when none was being typed
    static EndText(keep := true) {
        if !IsObject(editor := Screenshot.Editor)
            return false
        Screenshot.Editor := "", mark := editor.Close()
        if (keep && Marks.IsThere(mark))
            Screenshot.AddMark(mark)
        try WinActivate(Screenshot.Overlay.Hwnd)
        Screenshot.KeysOn(true), Screenshot.RedrawAll(), Screenshot.RefreshBar()   ; the bar last: in front of the overlay again
        return true
    }

    ;---------------------------------------------------------------------------
    ; Drawing: only the parts that changed (the darkened picture, the chosen area as it is, its outline and size, the magnifier)
    ;---------------------------------------------------------------------------
    static RedrawAll() => IsObject(Screenshot.Overlay) ? DllCall("InvalidateRect", "Ptr", Screenshot.Overlay.Hwnd, "Ptr", 0, "Int", 0) : 0
    static Redraw() {
        for part in Screenshot.Painted
            Screenshot.Invalidate(part)
        for part in Screenshot.Parts()
            Screenshot.Invalidate(part)
        DllCall("UpdateWindow", "Ptr", Screenshot.Overlay.Hwnd)
    }
    static Invalidate(part) {
        edge := part.HasOwnProp("Edge") ? part.Edge : 3                     ; the outline and its handles are outside the area
        rect := Buffer(16), NumPut("Int", part.X - edge, "Int", part.Y - edge, "Int", part.X + part.W + edge, "Int", part.Y + part.H + edge, rect)
        DllCall("InvalidateRect", "Ptr", Screenshot.Overlay.Hwnd, "Ptr", rect, "Int", 0)
    }

    ; In the overlay's coordinates: the area, its size label, then the mark being drawn, the mark selected, the magnifier
    static Parts() {
        area := IsObject(Screenshot.Area) ? Screenshot.Area : Screenshot.Hover, mouse := Screenshot.Mouse, grab := Screenshot.Grab
        monitor := Screenshot.MonitorAt(mouse.X, mouse.Y), s := monitor.Scale, parts := []
        box := {X: area.X - Screenshot.X, Y: area.Y - Screenshot.Y, W: area.W, H: area.H, Edge: Max(Round(8 * s), Settings.Get("OutlineWidth") // 2 + Round(6 * Marks.Scale)), Is: "Area"}
        labelW := Round(100 * s), labelH := Round(22 * s)
        if area.W                                                           ; (nothing under the mouse is taken: Settings.Detect = "off")
            parts := [box, {X: box.X, Y: (area.Y - labelH - 6 >= monitor.Y) ? box.Y - labelH - 6 : box.Y + 6, W: labelW, H: labelH, Is: "Size", Caption: area.W " × " area.H, Scale: s}]
        if IsObject(Marks.Current)
            part := Marks.Bounds(Marks.Current), part.Is := "Mark", parts.Push(part)
        if (Marks.Selected && Marks.Selected <= Marks.List.Length)
            part := Marks.Bounds(Marks.List[Marks.Selected]), part.Is := "Selected", part.Edge := Round(8 * Marks.Scale), parts.Push(part)
        if (Settings.Get("Magnifier") && !IsObject(Marks.Current) && (!Screenshot.Adjusting || IsObject(grab) && grab.Part != "Move" && grab.Part != "Mark")) {
            size := Round(9 * s) * 15, textH := Round(20 * s), gap := Round(20 * s)   ; 15 x 15 pixels, each 9 times as large
            x := (mouse.X + gap + size > monitor.X + monitor.W) ? mouse.X - gap - size : mouse.X + gap
            y := (mouse.Y + gap + size + 2 * textH > monitor.Y + monitor.H) ? mouse.Y - gap - size - 2 * textH : mouse.Y + gap
            parts.Push({X: x - Screenshot.X, Y: y - Screenshot.Y, W: size, H: size + 2 * textH, Is: "Magnifier", Size: size, Scale: s})
        }
        return parts
    }

    static OnPaint(wParam, lParam, msg, hwnd) {
        if !Screenshot.IsOverlay(hwnd)
            return
        ps := Buffer(72, 0), dc := DllCall("BeginPaint", "Ptr", hwnd, "Ptr", ps, "Ptr")
        left := NumGet(ps, 12, "Int"), top := NumGet(ps, 16, "Int"), w := NumGet(ps, 20, "Int") - left, h := NumGet(ps, 24, "Int") - top
        if (w > 0 && h > 0) {
            memory := DllCall("CreateCompatibleDC", "Ptr", dc, "Ptr"), bitmap := DllCall("CreateCompatibleBitmap", "Ptr", dc, "Int", w, "Int", h, "Ptr")
            old := DllCall("SelectObject", "Ptr", memory, "Ptr", bitmap, "Ptr")
            origin := (x, y) => DllCall("SetViewportOrgEx", "Ptr", memory, "Int", x, "Int", y, "Ptr", 0)   ; drawn in the overlay's coordinates
            copy := (from, x, y, w, h) => DllCall("BitBlt", "Ptr", memory, "Int", x, "Int", y, "Int", w, "Int", h, "Ptr", from, "Int", x, "Int", y, "UInt", 0xCC0020)
            origin(-left, -top), copy(Screenshot.Dim.Dc, left, top, w, h)
            for part in Screenshot.Painted := Screenshot.Parts()
                switch part.Is {
                    case "Area":
                        area := part                                        ; (a function made in a for loop doesn't see the loop's variable)
                        Screenshot.InLasso(memory, 0, 0, () => copy(Marks.Picture.Dc, area.X, area.Y, area.W, area.H), left, top)
                        if (IsObject(mark := Marks.Current) && mark.Type != "Spot")   ; (that one is in the picture already)
                            Screenshot.PaintMark(memory, mark, part, left, top)
                        if Screenshot.Adjusting                             ; chosen: as a mark selected
                            Screenshot.Dashes(memory, part, Settings.Get("OutlineColor"), Settings.Get("OutlineWidth")), Screenshot.Smooth(memory, left, top, (g) => Screenshot.PaintHandles(g, area))
                        else
                            Screenshot.Frame(memory, part, Screenshot.Bgr(Settings.Get("OutlineColor")), Settings.Get("OutlineWidth"))
                    case "Size":      Screenshot.Label(memory, part, part.Caption)
                    case "Selected":  Screenshot.Smooth(memory, left, top, (g) => Marks.PaintSelected(g, Marks.List[Marks.Selected]))
                    case "Magnifier": Screenshot.Magnify(memory, part)
                }
            origin(0, 0), DllCall("BitBlt", "Ptr", dc, "Int", left, "Int", top, "Int", w, "Int", h, "Ptr", memory, "Int", 0, "Int", 0, "UInt", 0xCC0020)
            DllCall("SelectObject", "Ptr", memory, "Ptr", old, "Ptr"), DllCall("DeleteObject", "Ptr", bitmap), DllCall("DeleteDC", "Ptr", memory)
        }
        DllCall("EndPaint", "Ptr", hwnd, "Ptr", ps)
        return 0
    }
    static Bgr(rgb) => (rgb & 255) << 16 | rgb & 0xFF00 | rgb >> 16

    ; fn() drawing only inside the shape drawn by hand (all of it without one); the shape is moved by dx, dy. Clip regions are in the
    ; DC's own pixels: left, top as its viewport is moved
    static InLasso(dc, dx, dy, fn, left := 0, top := 0) {
        points := Screenshot.Lasso
        if (points.Length < 3)
            return fn()
        data := Buffer(points.Length * 8)
        for point in points
            NumPut("Int", point[1] + dx - left, "Int", point[2] + dy - top, data, (A_Index - 1) * 8)
        region := DllCall("CreatePolygonRgn", "Ptr", data, "Int", points.Length, "Int", 2, "Ptr")
        DllCall("SelectClipRgn", "Ptr", dc, "Ptr", region), fn(), DllCall("SelectClipRgn", "Ptr", dc, "Ptr", 0), DllCall("DeleteObject", "Ptr", region)
    }

    ; The mark being drawn, only inside the area
    static PaintMark(dc, mark, area, left, top) {
        DllCall("IntersectClipRect", "Ptr", dc, "Int", area.X, "Int", area.Y, "Int", area.X + area.W, "Int", area.Y + area.H)
        if Marks.Hides(mark.Type)
            Marks.Hide(dc, Marks.Picture.Dc, mark)
        else
            for part in Marks.Parts(mark)
                (Marks.Of(part, "Opacity") < 100) ? Marks.Fade(dc, part, area) : Screenshot.Smooth(dc, left, top, ObjBindMethod(Marks, "_PaintOn", part))
        DllCall("SelectClipRgn", "Ptr", dc, "Ptr", 0)
    }

    ; fn(graphics) on a DC whose viewport is moved by left, top (GDI+ wants to move it itself)
    static Smooth(dc, left, top, fn) {
        DllCall("SetViewportOrgEx", "Ptr", dc, "Int", 0, "Int", 0, "Ptr", 0), g := 0, Gdip.Start()
        DllCall("gdiplus\GdipCreateFromHDC", "Ptr", dc, "Ptr*", &g), DllCall("gdiplus\GdipSetSmoothingMode", "Ptr", g, "Int", 4)
        DllCall("gdiplus\GdipTranslateWorldTransform", "Ptr", g, "Float", -left, "Float", -top, "Int", 0)
        fn(g), DllCall("gdiplus\GdipDeleteGraphics", "Ptr", g)
        DllCall("SetViewportOrgEx", "Ptr", dc, "Int", -left, "Int", -top, "Ptr", 0)
    }

    ; The eight handles of the area chosen, in the middle of its outline
    static PaintHandles(g, area) {
        out := Settings.Get("OutlineWidth") // 2, left := area.X - out, top := area.Y - out, right := area.X + area.W + out, bottom := area.Y + area.H + out
        for at in [[area.X + area.W // 2, top], [area.X + area.W // 2, bottom], [left, area.Y + area.H // 2], [right, area.Y + area.H // 2]]
            Marks.PaintHandle(g, at[1], at[2], false)
        for at in [[left, top], [right, top], [left, bottom], [right, bottom]]
            Marks.PaintHandle(g, at[1], at[2], true)
    }

    ; An outline of n pixels around a part, outside it
    static Frame(dc, part, color, n) {
        brush := DllCall("CreateSolidBrush", "UInt", color, "Ptr"), rect := Buffer(16)
        Loop n {
            NumPut("Int", part.X - A_Index, "Int", part.Y - A_Index, "Int", part.X + part.W + A_Index, "Int", part.Y + part.H + A_Index, rect)
            DllCall("FrameRect", "Ptr", dc, "Ptr", rect, "Ptr", brush)
        }
        DllCall("DeleteObject", "Ptr", brush)
    }

    ; The same, dashed: rgb and a light one of it in turn, so it is seen on any background. Lines of n pixels filled with a brush of
    ; n x n checks (on a 4K screen the dashed pen of GDI+ takes 4 ms, this 0.1)
    static Dashes(dc, part, rgb, n) {
        light := 0, size := 2 * n, checks := Buffer(40 + 4 * size * size, 0), NumPut("UInt", 40, "Int", size, "Int", size, "UShort", 1, "UShort", 32, checks)
        for shift in [16, 8, 0]
            one := rgb >> shift & 255, light |= one + Round((255 - one) * 0.72) << shift
        Loop size * size
            NumPut("UInt", (Mod(A_Index - 1, size) // n + (A_Index - 1) // size // n) & 1 ? light : rgb, checks, 36 + 4 * A_Index)
        brush := DllCall("CreateDIBPatternBrushPt", "Ptr", checks, "UInt", 0, "Ptr"), rect := Buffer(16), origin := Buffer(8), DllCall("GetViewportOrgEx", "Ptr", dc, "Ptr", origin)
        left := part.X - n, top := part.Y - n, right := part.X + part.W, bottom := part.Y + part.H
        for at in [[left, top], [right, bottom]] {                          ; the checks begin at the corner where the two lines meet
            DllCall("SetBrushOrgEx", "Ptr", dc, "Int", NumGet(origin, 0, "Int") + at[1], "Int", NumGet(origin, 4, "Int") + at[2], "Ptr", 0)
            for line in [[left, at[2], right + n, at[2] + n], [at[1], top, at[1] + n, bottom + n]]
                NumPut("Int", line[1], "Int", line[2], "Int", line[3], "Int", line[4], rect), DllCall("FillRect", "Ptr", dc, "Ptr", rect, "Ptr", brush)
        }
        DllCall("DeleteObject", "Ptr", brush)
    }

    static Label(dc, part, caption) {
        static fonts := Map()
        height := Round(13 * part.Scale)
        if !fonts.Has(height)
            fonts[height] := DllCall("CreateFontW", "Int", -height, "Int", 0, "Int", 0, "Int", 0, "Int", 400, "UInt", 0, "UInt", 0, "UInt", 0, "UInt", 1, "UInt", 0, "UInt", 0, "UInt", 5, "UInt", 0, "Str", Words.Font, "Ptr")
        rect := Buffer(16), NumPut("Int", part.X, "Int", part.Y, "Int", part.X + part.W, "Int", part.Y + part.H, rect)
        brush := DllCall("CreateSolidBrush", "UInt", 0x202020, "Ptr"), DllCall("FillRect", "Ptr", dc, "Ptr", rect, "Ptr", brush), DllCall("DeleteObject", "Ptr", brush)
        DllCall("SelectObject", "Ptr", dc, "Ptr", fonts[height], "Ptr"), DllCall("SetBkMode", "Ptr", dc, "Int", 1), DllCall("SetTextColor", "Ptr", dc, "UInt", 0xFFFFFF)
        DllCall("DrawTextW", "Ptr", dc, "Str", caption, "Int", -1, "Ptr", rect, "UInt", 0x25)   ; centered both ways, one line
    }

    static Magnify(dc, part) {
        x := Screenshot.Mouse.X - Screenshot.X, y := Screenshot.Mouse.Y - Screenshot.Y, cell := part.Size // 15, line := (part.H - part.Size) // 2
        rect := Buffer(16), NumPut("Int", part.X, "Int", part.Y, "Int", part.X + part.W, "Int", part.Y + part.H, rect)
        DllCall("FillRect", "Ptr", dc, "Ptr", rect, "Ptr", DllCall("GetStockObject", "Int", 4, "Ptr"))   ; black: what is off the screen
        DllCall("SetStretchBltMode", "Ptr", dc, "Int", 3)                   ; COLORONCOLOR: sharp pixels
        DllCall("StretchBlt", "Ptr", dc, "Int", part.X, "Int", part.Y, "Int", part.Size, "Int", part.Size, "Ptr", Screenshot.Screen.Dc, "Int", x - 7, "Int", y - 7, "Int", 15, "Int", 15, "UInt", 0xCC0020)
        Screenshot.Frame(dc, {X: part.X + 7 * cell, Y: part.Y + 7 * cell, W: cell, H: cell}, 0, 1)   ; the pixel under the mouse
        Screenshot.Frame(dc, {X: part.X + 7 * cell - 1, Y: part.Y + 7 * cell - 1, W: cell + 2, H: cell + 2}, 0xFFFFFF, 1)
        for caption in [Screenshot.Mouse.X ", " Screenshot.Mouse.Y "  #" Format("{:06X}", Screenshot.Screen.Pixel(x, y)), Words.Get("MagnifierHint")]
            Screenshot.Label(dc, {X: part.X, Y: part.Y + part.Size + (A_Index - 1) * line, W: part.W, H: line, Scale: part.Scale * (A_Index = 1 ? 1 : 0.85)}, caption)
        Screenshot.Frame(dc, part, 0xFFFFFF, 1)
    }

    ;---------------------------------------------------------------------------
    ; The picture taken
    ;---------------------------------------------------------------------------
    ; action: Done (copied), Save, Pin, Ocr, Scroll, Record; "": copied, then the bar
    static Taken := "", Out := ""                                           ; Out: Shot as it is copied and saved, with its border
    static Take(area, action := "") {
        plain := Screenshot.Lasso.Length > 2, Screenshot.Taken := area, Settings.Remember("LastArea", Map("X", area.X, "Y", area.Y, "W", area.W, "H", area.H))
        shot := Screenshot.Shot := Picture(area.W, area.H), x := area.X - Screenshot.X, y := area.Y - Screenshot.Y
        if (Screenshot.Lasso.Length > 2)                                    ; white around a shape drawn by hand
            DllCall("PatBlt", "Ptr", shot.Dc, "Int", 0, "Int", 0, "Int", area.W, "Int", area.H, "UInt", 0xFF0062)
        Screenshot.InLasso(shot.Dc, -x, -y, () => shot.Copy(Marks.Picture.Dc, x, y)), Screenshot.Lasso := []
        window := Screenshot.WindowAt(area.X + area.W // 2, area.Y + area.H // 2)
        try Settings.Window := WinGetTitle(IsObject(window) ? window.Hwnd : Screenshot.Before)
        if IsObject(Screenshot.Overlay)
            Screenshot.CloseOverlay()
        else
            WinSetTitle("ALTRunScreenshot", A_ScriptHwnd)
        Screenshot.Out := plain ? shot : Screenshot.Bordered(shot)
        Marks.Source := Marks.Layer := Marks.Darker := Screenshot.Screen := Screenshot.Dim := "", Marks.Tool := "", Marks.List := []   ; the pictures of the whole screen aren't needed any more
        if (action = "" || action = "Done")
            Screenshot.ShowCopying(Screenshot.Out, area)
        if (action != "Scroll" && action != "Record")
            Screenshot.AutoSave()
        if (action != "")
            return Screenshot.Act(action)
        copied := Screenshot.Copy(Screenshot.Out)
        if !Screenshot.AfterCopy(copied)
            Screenshot.Finished(copied)
    }

    ; Also into the folder (Settings.AutoSave). When that fails ALTRun says so: there may be no bar here that could
    static AutoSave() {
        if !Settings.Get("AutoSave")
            return
        if Screenshot.Out.Save(file := Settings.NewFile("", Screenshot.Out), Settings.Get("JpegQuality"))
            return (Clip.Step("saved by itself: " Settings.Get("Format") ", " Screenshot.Out.Size), Screenshot.Saved := file)
        try FileDelete(file)                                                ; half of it, when the disk is full
        Clip.Tell(Words.Get("NotSaved", file), "-ScreenshotProblem", "not saved by itself: " Settings.Get("Format") ", " Screenshot.Out.Size " (" Screenshot.Out.Fault ")")
    }

    ; The file that was saved by itself, in its folder (Settings.ShowFile): once the picture is copied and pasted, as another window comes to the
    ; front then. By ALTRun, in the file manager set there
    static Saved := ""
    static ShowSaved() {
        if (Screenshot.Saved != "" && Settings.Get("ShowFile"))
            Screenshot.ShowFile(Screenshot.Saved)
        Screenshot.Saved := ""
    }
    static ShowFile(file) {
        DllCall("AllowSetForegroundWindow", "UInt", 0xFFFFFFFF)             ; ASFW_ANY: the new window may come to the front
        Settings.Get("AltRun") ? Clip.Tell(file, "-ScreenshotShow") : Run('explorer.exe /select,"' file '"')
    }

    ; The picture with a border around it (Settings.Border), as the outline while choosing: its color and width. Outside, so nothing is covered.
    ; Not for a shape drawn by hand, a pin (it has its own) and a text to be read
    static Bordered(shot) {
        if !(Settings.Get("Border") && (edge := Settings.Get("OutlineWidth")) > 0)
            return shot
        framed := Picture(shot.W + 2 * edge, shot.H + 2 * edge)
        Screenshot.Frame(framed.Dc, {X: edge, Y: edge, W: shot.W, H: shot.H}, Screenshot.Bgr(Settings.Get("OutlineColor")), edge)
        DllCall("BitBlt", "Ptr", framed.Dc, "Int", edge, "Int", edge, "Int", shot.W, "Int", shot.H, "Ptr", shot.Dc, "Int", 0, "Int", 0, "UInt", 0xCC0020)
        return framed
    }

    ; Making the PNG of a very big picture takes about 1 s for 20 million pixels: says so, or it looks as if nothing happened. Up to
    ; Settings.BusyPixels it is over before anyone could read it (a whole 4K screen has 8.3 million). area: in the middle of it, "" = by the mouse
    static ShowCopying(size, area) => (size.W * size.H >= Settings.Get("BusyPixels")) ? Notice.Show(Words.Get("Copying"), 0, area) : 0

    ; Onto the clipboard. While another program keeps that open, asks in front of the other windows: the picture isn't lost
    static Copy(shot, area := Screenshot.Taken) {
        while !(Screenshot.ShowCopying(shot, area), copied := shot.ToClipboard(), Notice.Hide(), copied)
            if (MsgBox(Words.Get("ClipboardBusy") (Clip.Holder != "" ? " (" Clip.Holder ")" : ""), "ALTRun", 0x50035) != "Retry")   ; Retry / Cancel, topmost
                return false
        Clip.Step("copied: " shot.Size)
        return true
    }
    ; A moment later: another program may have put its own picture there meanwhile (Windows' Snipping Tool writes each of its up to three
    ; times, within a second). An image of another size makes way for this one, once
    static KeepMs := 400
    static Keep(shot) {
        if (DllCall("GetClipboardSequenceNumber", "UInt") = Clip.Sequence || !IsObject(now := Picture.FromClipboard()) || now.W = shot.W && now.H = shot.H)
            return
        Clip.Tell("another picture (" now.W " x " now.H ") took the place of the one just copied (" shot.W " x " shot.H "): copied again"), shot.ToClipboard()
    }

    ; What else a copied picture does (Settings.PasteAfter, PinAfter); true: it is pinned, this program goes on as the pin
    static AfterCopy(copied) {
        if (copied && Settings.Get("PasteAfter"))
            Screenshot.Paste()
        Screenshot.ShowSaved()
        if Settings.Get("PinAfter")
            Pin.Show(Screenshot.Shot, Screenshot.Taken.X, Screenshot.Taken.Y)
        return Settings.Get("PinAfter")
    }
    static Paste() {                                                        ; into the window the user came from; not the desktop or the taskbar
        try {
            if (TextTools.Match(WinGetClass(Screenshot.Before), "^(Progman|WorkerW|Shell_\w*TrayWnd)$"))
                return
            WinActivate(Screenshot.Before)
            if WinWaitActive(Screenshot.Before, , 1)
                KeyWait("Ctrl", "T1"), KeyWait("Shift", "T1"), KeyWait("Alt", "T1"), Send("^v"), Sleep(200)
        }
    }

    ; The bar after the picture was copied (also a long one): goes by itself
    static Finished(copied) {
        shot := Screenshot.Out, Screenshot.Note("copied " shot.W " x " shot.H), Screenshot.Adjusting := false
        Screenshot.Bar := Toolbar(["|", "Save", "Pin", "Ocr", "|", "Cancel"], 0, (id) => Screenshot.Act(id), Words.Get(copied ? "Copied" : "ClipboardBusy", shot.W " × " shot.H))
        Screenshot.PlaceBar(), Screenshot._until := A_TickCount + Settings.Get("BarSeconds") * 1000
        if copied
            SetTimer(() => Screenshot.Keep(shot), -Screenshot.KeepMs)
        SetTimer(Screenshot._watchTimer := () => Screenshot.WatchBar(), 200)
    }
    static _until := 0, _watchTimer := ""
    static WatchBar() {
        MouseGetPos(, , &under)
        if (IsObject(Screenshot.Bar) && under = Screenshot.Bar.Hwnd)
            Screenshot._until := A_TickCount + 1500
        else if (A_TickCount > Screenshot._until)
            ExitApp()
    }

    static Act(action) {
        if Screenshot._watchTimer
            SetTimer(Screenshot._watchTimer, 0), Screenshot._watchTimer := ""
        Screenshot.CloseBar(), shot := Screenshot.Shot, area := Screenshot.Taken
        switch action {
            case "Done":
                shot := Screenshot.Out, copied := Screenshot.Copy(shot), Screenshot.Note("copied " shot.W " x " shot.H)
                if !Screenshot.AfterCopy(copied)
                    (copied ? (Sleep(Screenshot.KeepMs), Screenshot.Keep(shot)) : 0), ExitApp()
            case "Save":   Screenshot.Save(Screenshot.Out) ? 0 : Screenshot.ShowSaved(), ExitApp()
            case "Pin":    Screenshot.ShowSaved(), Pin.Show(shot, area.X, area.Y)
            case "Ocr":    Screenshot.ShowSaved(), Reader.Read(shot, area)
            case "Scroll": Scroll.Begin(area)
            case "Record": Record.Begin(area)
            default:       ExitApp()
        }
    }

    ; Asks for the file; its type by the name
    static Save(shot, owner := 0) {
        if owner
            owner.Opt("+OwnDialogs")
        ext := Settings.Get("Format"), file := FileSelect("S", Settings.NewFile(ext, shot), Words.Get("SaveTitle"), "PNG / JPG / BMP (*.png; *.jpg; *.bmp)")
        if (file = "")
            return false
        if !(TextTools.Match(file, "i)\.(png|jpe?g|bmp)$"))
            file .= "." ext
        if (FileExist(file) && MsgBox(Words.Get("Replace", file), Words.Get("SaveTitle"), 0x134) != "Yes")
            return false
        if !shot.Save(file, Settings.Get("JpegQuality"))
            return (Clip.Tell("not saved: " TextTools.Replace(file, ".*\.") ", " shot.Size " (" shot.Fault ")"), MsgBox(Words.Get("CantWrite", file), Words.Get("SaveTitle"), 48), true)
        Clip.Step("saved: " TextTools.Replace(file, ".*\.") ", " shot.Size)
        Settings.Get("CopyFile") ? Record.ToClipboard(file) : 0, Settings.Get("ShowFile") ? Screenshot.ShowFile(file) : 0
        return true
    }
}

; The box a text is typed in, at its place on the picture. Enter: a new line; Ctrl+Enter or a click beside it: done; Esc: dropped
class TextEditor {
    __New(mark) {
        this.Mark := mark, this.Gui := g := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale +Owner" Screenshot.Overlay.Hwnd, "ALTRun Screenshot Text")
        g.MarginX := 0, g.MarginY := 0, this.Edit := g.AddEdit("x0 y0 w10 h10 -VScroll -Wrap +Multi -E0x200 +0x800000", mark.Text)
        this.Edit.OnEvent("Change", (*) => this.Fit()), this.Restyle()
        HotIf((*) => IsObject(Screenshot.Editor) && WinActive(g.Hwnd))
        Hotkey("^Enter", (*) => SetTimer(() => Screenshot.EndText(), -1), "On"), Hotkey("Esc", (*) => SetTimer(() => Screenshot.EndText(false), -1), "On"), HotIf()
        g.Show("Hide"), this.Fit(), WinActivate(g.Hwnd), this.Edit.Focus()
        SendMessage(0xB1, -1, -1, this.Edit), SendMessage(0xB1, StrLen(mark.Text), StrLen(mark.Text), this.Edit)
    }
    Restyle() {
        color := this.Mark.Color, size := Marks.TextSize(this.Mark.Width), look := Marks.Of(this.Mark, "Look"), back := (look = "Box") ? color : (look = "Frame") ? Marks.Against(color) : Marks.Light(color, 200) ? 0x404040 : 0xFFFFFF
        this.Edit.SetFont("s" Format("{:.2f}", size * 72 / A_ScreenDPI) " c" Format("{:06X}", (look = "Box") ? Marks.Against(color) : color), Marks.FontOf(this.Mark)), this.Edit.Opt("Background" Format("{:06X}", back)), this.Fit()
        SendMessage(0xD3, 3, 0, this.Edit)                                  ; EM_SETMARGINS: another font brings its own, the letters would jump
    }
    Fit() {
        this.Mark.Text := StrReplace(this.Edit.Value, "`r"), size := Marks._TextArea({Text: this.Mark.Text = "" ? "W" : this.Mark.Text "W", Width: this.Mark.Width, Font: Marks.Of(this.Mark, "Font")}), line := Marks.TextSize(this.Mark.Width) * 1.4
        lines := StrSplit(this.Mark.Text, "`n").Length, w := Ceil(Max(size.W, line * 3)) + 8, h := Ceil(Max(line * Max(lines, 1), size.H)) + 6
        this.Edit.Move(0, 0, w, h)
        DllCall("SetWindowPos", "Ptr", this.Gui.Hwnd, "Ptr", -1, "Int", Screenshot.X + this.Mark.X1 - 2, "Int", Screenshot.Y + this.Mark.Y1 - 1, "Int", w, "Int", h, "UInt", 0x50)
    }
    Close() {
        this.Mark.Text := RTrim(StrReplace(this.Edit.Value, "`r"), "`n"), this.Gui.Destroy()
        return this.Mark
    }
}
