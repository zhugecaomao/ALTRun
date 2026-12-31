;===============================================================================
; ScreenshotCheck.ahk - screenshots (Src\Extensions\Screenshot) on a real Windows desktop (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Run by .github/workflows/screenshot.yml; also works on your own PC (it takes over the mouse and the keyboard for about a
; minute a part). Opens a window with known colors, takes screenshots of it with the mouse and the keys as a user does, and compares sizes
; and pixels on the clipboard. Prints a line per check (PASS / FAIL); the exit code is the number that failed.
;   outline   choosing, changing the outline, copying, pinning, saving
;   marks     the drawing tools, undo, moving and deleting, the sizes of a mosaic
;   edit      a mark changed afterwards, what is remembered, the control under the mouse, an area of any shape, the delay
;   pins      from the clipboard, turning, closing them all; saving by itself; a long picture of a list, every row once
;   altrun    started from ALTRun with its default settings (a copy of it in a temporary folder): PrintScreen, the keyword, a search
;   options   what is found under the mouse, going to window edges, file names, the middle button, pasting, a border
;   after     another program holds the clipboard; what follows a copy or a saved file
;   record    MP4 and GIF, reading a text, a long picture of a web page with a heading that stays (Edge)
;
;   AutoHotkey64.exe ScreenshotCheck.ahk [part] [folder for pictures] [folder of an ALTRun.exe: tests that one instead of the source]
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon
CoordMode("Mouse", "Screen"), CoordMode("Pixel", "Screen"), SetTitleMatchMode(3), SendMode("Event"), SetMouseDelay(15)
part := A_Args.Length ? A_Args[1] : "", out := (A_Args.Length > 1) ? A_Args[2] : A_Temp "\ScreenshotCheck", package := (A_Args.Length > 2) ? A_Args[3] : "", program := (package != "") ? '"' package '\ALTRun.exe" /script' : '"' A_AhkPath '"'
script := (package != "") ? "*SCREENSHOT" : A_ScriptDir "\..\..\Src\Extensions\Screenshot\Screenshot.ahk", failed := 0, pids := [], Parts := Map("outline", OutlinePart, "marks", MarksPart, "edit", EditPart, "pins", PinsPart, "options", OptionsPart, "after", AfterPart, "record", RecordPart, "altrun", AltrunPart)
try DllCall("SetThreadDpiAwarenessContext", "Ptr", -4, "Ptr")
Say(t) => FileAppend(t "`n", "*")
Check(name, ok, info := "") {
    static last := A_TickCount
    global failed
    failed += !ok, Say((ok ? "PASS " : "FAIL ") name (info != "" ? "  (" info ")" : "") "  " Round((A_TickCount - last) / 1000, 1) " s"), last := A_TickCount   ; since the check before
}
; Waits until something is so, instead of a fixed time that is too short on a slow computer; false when it isn't after ms
WaitFor(test, ms := 5000) {
    began := A_TickCount
    while !(result := test()) && A_TickCount - began < ms
        Sleep(20)
    return result
}
; Typed into a text of the screenshot, once its box is there and has the focus: on a slow computer letters sent earlier went nowhere (12-29)
TypeIn(text) {
    box := "ALTRun Screenshot Text"
    if !WaitFor(() => WinActive(box) && ControlGetFocus(box))
        Say("INFO no text box for " text)
    SendText(text)
}
TextOf(window) {                                                            ; "" when there is none, also when it goes just now
    try return WinGetText(window)
    return ""
}
global started := 0                                                         ; the last screenshot program
State(name := "") {                                                         ; what the program remembers: a value ("" when there is none), or all of it in one line
    global started
    if started                                                              ; it writes a little later, or when it ends
        ProcessWaitClose(started, 5)
    text := ""
    try text := RegExReplace(FileRead(out "\state.json", "UTF-8"), "\s+", " ")
    return (name = "") ? text : RegExMatch(text, '"' name '": (?:(-?\d+)|"([^"]*)")', &m) ? m[1] m[2] : ""
}
; Whether the magnifier beside the mouse at x, y has that line of text (3: F, draw any shape), with room left and right of it: dark there from top to bottom
FreeLine(x, y, line := 3) {
    left := x + Round(20 * Scale), top := y + Round(20 * Scale) + Round(9 * Scale) * 15 + (line - 1) * Round(20 * Scale), right := left + Round(9 * Scale) * 15 - 1
    Loop Round(20 * Scale) - 2
        if (PixelGetColor(left + 2, top + A_Index - 1) != "0x202020" || PixelGetColor(right - 2, top + A_Index - 1) != "0x202020")
            return false
    return true
}
; The text of a notice whose program is busy: WinGetText asks that program and waits, and by its answer the notice is gone
TextNow(window) {
    text := Buffer(400, 0)
    return (hwnd := WinExist(window)) && DllCall("InternalGetWindowText", "Ptr", DllCall("GetWindow", "Ptr", hwnd, "UInt", 5, "Ptr"), "Ptr", text, "Int", 200) ? StrGet(text) : ""   ; its first child
}
Copied() => DllCall("IsClipboardFormatAvailable", "UInt", 8)                ; a picture is on the clipboard
Start() {
    global started
    A_Clipboard := "", Run(program ' "' script '"', , , &pid), started := pid
    if !WinWait("ALTRun Screenshot ahk_pid " pid, , 10)
        Say("INFO no overlay; windows of the process: " Windows(pid))
    Sleep(300), pids.Push(pid)
    return pid
}
Windows(pid) {
    text := ""
    for w in WinGetList("ahk_pid " pid)
        try text .= "[" WinGetTitle(w) "] " StrReplace(WinGetText(w), "`r`n", " / ") "; "
    return text
}
Drag(x1, y1, x2, y2) {
    MouseMove(x1, y1, 2), Click("Down"), MouseMove((x1 + x2) // 2, (y1 + y2) // 2, 3), MouseMove(x2, y2, 3), Sleep(120)
}
; size and the color of a pixel of the clipboard's CF_DIB (top row = 0)
Clip(px := -1, py := 0) {
    r := {W: 0, H: 0, Color: "", Png: 0}
    Loop 20
        if (ok := DllCall("OpenClipboard", "Ptr", A_ScriptHwnd))
            break
        else Sleep(50)
    if !ok
        return r
    if (h := DllCall("GetClipboardData", "UInt", 8, "Ptr")) {
        p := DllCall("GlobalLock", "Ptr", h, "Ptr"), r.W := NumGet(p, 4, "Int"), r.H := NumGet(p, 8, "Int"), bits := NumGet(p, 14, "UShort")
        r.Bits := bits
        if (px >= 0) {
            at := p + 40 + (r.H - 1 - py) * ((r.W * 3 + 3) & ~3) + px * 3
            r.Color := Format("{:06X}", NumGet(at, 0, "UChar") | NumGet(at, 1, "UChar") << 8 | NumGet(at, 2, "UChar") << 16)
        }
        DllCall("GlobalUnlock", "Ptr", h)
    }
    r.Png := DllCall("IsClipboardFormatAvailable", "UInt", DllCall("RegisterClipboardFormatW", "Str", "PNG", "UInt"))
    DllCall("CloseClipboard")
    return r
}
Shot(name) {
    screen := DllCall("GetDC", "Ptr", 0, "Ptr"), dc := DllCall("CreateCompatibleDC", "Ptr", screen, "Ptr"), w := A_ScreenWidth, h := A_ScreenHeight
    bm := DllCall("CreateCompatibleBitmap", "Ptr", screen, "Int", w, "Int", h, "Ptr"), DllCall("SelectObject", "Ptr", dc, "Ptr", bm)
    DllCall("BitBlt", "Ptr", dc, "Int", 0, "Int", 0, "Int", w, "Int", h, "Ptr", screen, "Int", 0, "Int", 0, "UInt", 0x40CC0020)
    cursor := Buffer(24, 0), NumPut("UInt", 24, cursor), DllCall("GetCursorInfo", "Ptr", cursor)      ; the mouse too: its shape tells what a drag would do
    if (icon := NumGet(cursor, 8, "Ptr")) {
        about := Buffer(32, 0), DllCall("GetIconInfo", "Ptr", icon, "Ptr", about)
        DllCall("DrawIconEx", "Ptr", dc, "Int", NumGet(cursor, 16, "Int") - NumGet(about, 4, "UInt"), "Int", NumGet(cursor, 20, "Int") - NumGet(about, 8, "UInt"), "Ptr", icon, "Int", 0, "Int", 0, "UInt", 0, "Ptr", 0, "UInt", 3)
        for at in [16, 24]
            (bitmap := NumGet(about, at, "Ptr")) && DllCall("DeleteObject", "Ptr", bitmap)
    }
    static token := 0
    if !token
        DllCall("LoadLibraryW", "Str", "gdiplus"), i := Buffer(24, 0), NumPut("UInt", 1, i), DllCall("gdiplus\GdiplusStartup", "Ptr*", &token, "Ptr", i, "Ptr", 0)
    DllCall("gdiplus\GdipCreateBitmapFromHBITMAP", "Ptr", bm, "Ptr", 0, "Ptr*", &image := 0), enc := Buffer(16), DllCall("ole32\CLSIDFromString", "Str", "{557CF406-1A04-11D3-9A73-0000F81EF32E}", "Ptr", enc)
    DllCall("gdiplus\GdipSaveImageToFile", "Ptr", image, "WStr", out "\" name ".png", "Ptr", enc, "Ptr", 0), DllCall("gdiplus\GdipDisposeImage", "Ptr", image)
    DllCall("DeleteDC", "Ptr", dc), DllCall("DeleteObject", "Ptr", bm), DllCall("ReleaseDC", "Ptr", 0, "Ptr", screen)
}
; no snapping but in the "options" part: another window that happens to have an edge near (the console of the CI) would change the area
EnvSet("ALTRUN_SHOT_TEXT", Texts()), base := "Detect=window`nSnap=0`nStateFile=" out "\state.json`nFolder=" out "`nAfterChoosing="
; the English texts, as ALTRun gives them (ScreenshotProvider.TextLines)
Texts(language := "en") {
    english := language = "en", lines := "", source := FileRead(A_ScriptDir "\..\..\" (english ? "Src\Core\I18n.ahk" : "Resources\Lang\" language ".json"), "UTF-8"), pos := 1
    while (pos := RegExMatch(source, english ? 's\["Shot\.([\w.]+)"\] := "(.*)"' : '"Shot\.([\w.]+)": "(.*)"', &m, pos))
        lines .= m[1] "=" StrReplace(StrReplace(m[2], "``n", "\n"), '``"', '"') "`n", pos += m.Len
    return lines
}
Mode(settings, more := "") => EnvSet("ALTRUN_SHOT", base settings "`n" more)
try FileDelete(out "\state.json")
Mode("adjust")
OnError((e, *) => (Say("FAIL driver: " e.Message " line " e.Line), ExitApp(9)))
DirCreate(out)
; a window with known colors
g := Gui("-DPIScale", "Known window"), g.BackColor := "3366CC", g.AddText("x40 y40 w120 h60 BackgroundFF8800"), g.SetFont("s16"), g.AddText("x40 y130 w360 cWhite", "Hello ALTRun 2026")
g.Show("x200 y150 w500 h300"), WinWaitActive(g.Hwnd, , 3), Sleep(500)
WinGetClientPos(&cx, &cy, , , g.Hwnd)


Bar := "ALTRun Screenshot Bar"
Scale := 1, DllCall("shcore\GetDpiForMonitor", "Ptr", DllCall("MonitorFromWindow", "Ptr", g.Hwnd, "UInt", 2, "Ptr"), "Int", 0, "UInt*", &dpi := 96, "UInt*", &dpiY := 0) || Scale := dpi / 96
Say("INFO scale " Scale ", screen " A_ScreenWidth " x " A_ScreenHeight ", " program)
; Chosen: its bar has come (one from before is hidden while the mouse drags), or the picture is copied
Pick(x1, y1, x2, y2) => (Drag(x1, y1, x2, y2), WaitFor(() => !WinExist(Bar), 1000), Click("Up"), WaitFor(() => WinExist(Bar) || Copied()), Sleep(100))
Hold(x1, y1, x2, y2) => (MouseMove(x1, y1, 3), Sleep(60), Click("Down"), MouseMove((x1 + x2) // 2, (y1 + y2) // 2, 4), MouseMove(x2, y2, 4), Sleep(60))
; The outline dragged by a corner: on a slow computer the bar can still be at its old place, or come back there, when the button is let go;
; a click on it then went nowhere (12-28). So: until it is at another place
BarAt() {
    try return (WinGetPos(&bx, &by, , , Bar), bx " " by)
    return ""
}
Corner(x1, y1, x2, y2, name := "") {
    old := BarAt(), Hold(x1, y1, x2, y2), (name != "") ? Shot(name) : 0, Click("Up")
    if !WaitFor(() => (at := BarAt()) != "" && at != old)
        Say("INFO the bar is still at " old ", now " BarAt())
    Sleep(100)
}
Ids := ["Rect", "Round", "Ellipse", "Cloud", "Line", "Arrow", "Pen", "Marker", "Text", "Number", "Mosaic", "Blur", "Spot", "|", "Undo", "Redo", "|", "Scroll", "Record", "Ocr", "Pin", "Save", "|", "Cancel", "Done"]
Press(id, row := 1, down := true) {                                                        ; a real click on a button of the bar
    if !(hwnd := WaitFor(() => WinExist(Bar)))                              ; after a drag it can take a moment on a slow computer
        return Say("INFO no bar for " id)
    WinGetPos(&bx, &by, , , hwnd), x := 4
    if (row = 1) {
        for each in Ids {
            if (each = id)
                break
            x += (each = "|") ? 5 : 30
        }
        MouseMove(bx + Round((x + 15) * Scale), by + Round(19 * Scale), 2)
    } else
        MouseMove(bx + Round((4 + id * 24 + 12) * Scale), by + Round((38 + 12) * Scale), 2)
    if down
        Sleep(60), Click(), (id = "Done") ? WaitFor(Copied) : Sleep(350)
}
; ... of the second row for a rectangle, rounded rectangle, ellipse or cloud: after the widths a line, border and inside, a line, then their colors
PressShape(id) {
    static places := Map("Border", 93, "Fill", 117, "None", 146, "Red", 170, "Yellow", 218, "Blue", 266, "Purple", 290, "Opacity", 399, "Dash", 431)
    WinGetPos(&bx, &by, , , Bar), MouseMove(bx + Round(places[id] * Scale), by + Round(50 * Scale), 2), Sleep(60), Click(), Sleep(350)
}
; ALTRun's notice of a process, on the monitor's middle (or of an area)
NoticeOf(pid) => TextOf("ALTRun Notice ahk_pid " pid)
Noticed(name, pid, expected) => Check(name, WaitFor(() => (expected = "") ? NoticeOf(pid) != "" : InStr(NoticeOf(pid), expected), 8000), NoticeOf(pid))
WaitPicture() {                                                             ; the first one on a PC takes longer, and with the heap checks
    began := A_TickCount
    while (A_TickCount - began < 10000 && !Copied())
        Sleep(20)
    if (A_TickCount - began > 1500)
        Say("INFO waited " (A_TickCount - began) " ms for the picture")
}
Clipped(w, h, color := "", x := 0, y := 0) {
    if w
        WaitPicture()
    return (r := Clip(x, y), r.W = w && r.H = h && (color = "" || r.Color = color))
}
Got(x := 0, y := 0) => (r := Clip(x, y), r.W " x " r.H " " r.Color)
L := cx + 20, T := cy + 20                                                 ; the area chosen: 200 x 100; the orange block is 20, 20 further, 120 x 60
for name, run_ in Parts
    if (part = "" || part = name)
        run_()
Say(failed " failed"), ExitApp(failed)

OutlinePart() {
    pid := Start(), Pick(L, T, L + 199, T + 99)
    Check("let go: still choosing, with the bar", WinExist("ALTRun Screenshot ahk_pid " pid) && WinExist(Bar) != 0 && !Copied(), Windows(pid)), Shot("a1-adjust")
    Hold(L + 200, T + 100, L + 250, T + 130), Check("the bar is out of the way", WaitFor(() => !WinExist(Bar))), Check("the magnifier: the position, no keys", FreeLine(L + 250, T + 130, 1) && !FreeLine(L + 250, T + 130, 2) && !FreeLine(L + 250, T + 130)), Shot("a2-resize"), Click("Up"), began := A_TickCount, back := WaitFor(() => WinExist(Bar)), Check("the bar is back", back != 0, (A_TickCount - began) " ms")   ; the first drag on a PC can lag behind
    Press("Done"), Check("corner dragged: larger, copied, ended", Clipped(250, 130) && !ProcessWaitClose(pid, 3), Got())
    Check("the area is remembered", State("X") = L && State("Y") = T && State("W") = 250 && State("H") = 130, State())
    A_Clipboard := "", Run(program ' "' script '" last', , , &pid), Check("the last area: chosen again", WaitFor(() => WinExist(Bar)) != 0), Sleep(100), Press("Done"), Check("... and copied", Clipped(250, 130), Got())
    pid := Start(), Pick(L, T, L + 199, T + 99), Hold(L + 60, T + 50, L + 80, T + 70), inside := A_Cursor, Click("Up"), Sleep(150), Send("{Enter}")
    Check("dragged inside: stays", Clipped(200, 100, "3366CC") && Clip(20, 20).Color = "FF8800" && Clip(19, 19).Color = "3366CC", Got(20, 20)), Check("... an arrow", inside = "Arrow", inside)
    pid := Start(), Pick(L, T, L + 199, T + 99), Hold(L + 60, T - 1, L + 80, T + 19), border := A_Cursor, Shot("a8-moved"), Click("Up"), Sleep(150), Send("{Enter}")
    Check("moved by its outline: same size, other place", Clipped(200, 100, "FF8800"), Got()), Check("... four arrows", border = "SizeAll", border)
    pid := Start(), Pick(L, T, L + 199, T + 99), Hold(L, T + 50, L + 20, T + 60), Click("Up"), Sleep(100), Hold(L + 110, T, L + 110, T + 20), Click("Up"), Sleep(150), Send("^c")
    Check("left and top edge", Clipped(180, 80, "FF8800"), Got())
    pid := Start(), Pick(L, T, L + 199, T + 99), Send("{Right}{Down}"), Sleep(60), Send("^{Right}"), Sleep(60), Send("+{Left}"), Sleep(60), Send("^+{Down}"), Sleep(100), Send("{Enter}")
    Check("keys: moved 11, 1; size -1, +10", Clipped(199, 110, "3366CC") && Clip(9, 19).Color = "FF8800" && Clip(8, 19).Color = "3366CC", Got(9, 19))
    pid := Start(), Pick(L, T, L + 199, T + 99), Pick(L + 230, T + 30, L + 289, T + 69), Press("Done"), Check("drawn anew outside", Clipped(60, 40), Got())
    pid := Start(), Pick(L, T, L + 199, T + 99), Corner(L + 200, T + 100, L - 50, T - 10), Press("Done"), Check("corner pulled past the other", Clipped(50, 10), Got())
    pid := Start(), Pick(L, T, L + 199, T + 99), MouseMove(L + 100, T + 50, 2), Click(2), Check("double-click copies", Clipped(200, 100) && !ProcessWaitClose(pid, 3), Got())
    pid := Start(), Pick(L, T, L + 199, T + 99), Click("Right"), Check("right click: choosing again", WaitFor(() => !WinExist(Bar)) && ProcessExist(pid)), Sleep(200), Click("Right"), Check("again: cancelled", !ProcessWaitClose(pid, 3))
    pid := Start(), Pick(L, T, L + 199, T + 99), Send("{Esc}"), Check("Esc: cancelled", !ProcessWaitClose(pid, 3))
    pid := Start(), MouseMove(cx + 300, cy + 200, 2), Sleep(150), Click(), Check("a window clicked: can be changed", WaitFor(() => WinExist(Bar)) != 0), Sleep(100), Shot("a3-window"), Send("{Enter}")
    WinGetPos(, , &gw, &gh, g.Hwnd), WaitPicture(), r := Clip(), Check("the window copied", r.W >= gw - 20 && r.W <= gw && r.H >= gh - 20 && r.H <= gh, r.W " x " r.H)
    pid := Start(), Drag(L, T, L + 199, T + 99), Send("{Ctrl down}"), Sleep(60), Click("Up"), WaitFor(Copied), Send("{Ctrl up}"), Check("Ctrl: copied at once", Clipped(200, 100) && WaitFor(() => !WinExist("ALTRun Screenshot ahk_pid " pid) && WinExist(Bar)), Got())
    pid := Start(), Pick(L, T, L + 199, T + 99), Press("Pin"), Check("pinned from the bar", WaitFor(() => Windows(pid) = "[ALTRun Pinned Picture] `; "), Windows(pid)), ProcessClose(pid)
    ; what a button does: below the bar, a moment later; gone with a click
    pid := Start(), Pick(L, T, L + 199, T + 99), Press("Pin", , false), Sleep(150), hint := WinExist("ahk_class tooltips_class32 ahk_pid " pid), early := hint && DllCall("IsWindowVisible", "Ptr", hint), hint := WaitFor(() => WinExist("ahk_class tooltips_class32 ahk_pid " pid)), Sleep(100)
    WinGetPos(&bx, &by, , &bh, WinExist(Bar)), ty := 0, hint && WinGetPos(&tx, &ty, , , hint), Check("a button's tip: not at once, below the bar", !early && hint && ty >= by + bh && InStr(ControlGetText(hint), "Pin in front"), "early " early " y " ty " bar " by + bh), Check("... with F and the middle button", hint && InStr(ControlGetText(hint), "(F, middle click)"), hint ? ControlGetText(hint) : ""), Shot("a6-button-tip")
    Press("Rect"), Check("... gone with a click", WaitFor(() => !WinExist("ahk_class tooltips_class32 ahk_pid " pid))), Send("{Esc}"), Sleep(200), Send("{Esc}"), Sleep(200), ProcessClose(pid)
    ; the middle button saves: on that button, not on Pin
    TipOf(id) => (Press(id, , false), hint := WaitFor(() => (each := WinExist("ahk_class tooltips_class32 ahk_pid " pid)) && InStr(ControlGetText(each), (id = "Pin") ? "Pin" : "Save") ? each : 0), hint ? ControlGetText(hint) : "")
    Mode("adjust", "Middle=save"), pid := Start(), Pick(L, T, L + 199, T + 99), tips := TipOf("Save") " | " TipOf("Pin"), Check("the middle button saves: its tip", tips = "Save... (Ctrl+S, middle click) | Pin in front of the other windows (F)", tips), ProcessClose(pid), Mode("adjust")
    pid := Start(), Pick(L, T, L + 199, T + 99), Press("Save"), began := A_TickCount, dialog := WinWait("Save Screenshot ahk_class #32770 ahk_pid " pid, , 25), (dialog || Shot("a5-no-dialog"))   ; the first one on a new PC: up to 2.5 s in 50 runs, more than 8 s in 2 of about 100
    Check("save dialog", dialog != 0, (A_TickCount - began) " ms " Windows(pid)), ProcessClose(pid)
    pid := Start(), Send("{Enter}"), WaitFor(() => WinExist(Bar)), Sleep(100), Shot("a4-monitor"), Press("Done"), Check("the monitor, bar inside", Clipped(A_ScreenWidth, A_ScreenHeight), Got())
    ; many drags one after the other, slow, quick and in small steps: exactly from where the button went down to where it came up. (A redraw
    ; still running when the mouse moves its last pixel must not lose it)
    logged := out "\drags.txt", FileExist(logged) && FileDelete(logged), EnvSet("ALTRUN_SHOT_LOG", logged), Mode("adjust"), pid := Start(), sizes := "", count := 60
    Loop count {
        MouseMove(L, T, 0), Sleep(20), Click("Down")
        switch Mod(A_Index, 3) {
            case 0: MouseMove(L + 199, T + 99, 0)
            case 1: MouseMove(L + 199, T + 99, 2), Sleep(60)
            case 2:
                Loop 12
                    MouseMove(L + 187 + A_Index, T + 87 + A_Index, 0)
        }
        Click("Up"), turn := A_Index
        Loop 100 {                                                          ; until it is chosen: before that a right click would end the program
            Sleep(30), chosen := 0
            try StrReplace(FileRead(logged), "chosen ", , , &chosen)        ; (it may be writing just now)
            if (chosen >= turn)
                break
        }
        Click("Right"), Sleep(60)
    }
    Send("{Esc}"), Sleep(100), Send("{Esc}"), ProcessWaitClose(pid, 3), EnvSet("ALTRUN_SHOT_LOG"), exact := wrong := 0
    Loop Parse, FileRead(logged), "`n"
        if RegExMatch(A_LoopField, "chosen (.*)$", &m)
            (m[1] = "200 x 100") ? exact++ : (wrong++, sizes .= m[1] ", ")
    ; the move to where the button goes down doesn't come (as on a busy computer), and the drag ends where the one before did: still that area
    Mode("adjust"), EnvSet("ALTRUN_SHOT_LOG", logged := out "\drag.txt"), FileExist(logged) && FileDelete(logged), pid := Start(), overlay := WinExist("ALTRun Screenshot ahk_pid " pid)
    Mouse(message, held, x, y) => (PostMessage(message, held, (y & 0xFFFF) << 16 | (x & 0xFFFF), , overlay), Sleep(150))
    Mouse(0x200, 0, 299, 199), Mouse(0x201, 1, 100, 100), Mouse(0x200, 1, 299, 199), Mouse(0x202, 0, 299, 199), WaitFor(() => WinExist(Bar)), told := FileExist(logged) ? FileRead(logged) : ""
    EnvSet("ALTRUN_SHOT_LOG"), Check("a drag to where the last one ended", RegExMatch(told, "chosen [^\r\n]*", &chose) && chose[0] = "chosen 200 x 100", chose ? chose[0] : told), ProcessClose(pid)
    ; a drag while the program is busy (held up here), as right after it has started on a slow PC
    Mode("copy"), WinGetPos(, , &gw, &gh, g.Hwnd), A_Clipboard := "", pid := Start(), process := DllCall("OpenProcess", "UInt", 0x800, "Int", 0, "UInt", pid, "Ptr")
    MouseMove(5, A_ScreenHeight - 5, 0), Sleep(100), DllCall("ntdll\NtSuspendProcess", "Ptr", process), MouseMove(L + 40, T + 40, 0), Sleep(30), Click(), Sleep(30), MouseMove(5, A_ScreenHeight - 5, 0)
    DllCall("ntdll\NtResumeProcess", "Ptr", process), DllCall("CloseHandle", "Ptr", process), WaitPicture(), r := Clip(), Check("a click while it is busy: that window", Abs(r.W - gw) < 20 && Abs(r.H - gh) < 20, Got() ", window " gw " x " gh), ProcessClose(pid)
    A_Clipboard := "", pid := Start(), process := DllCall("OpenProcess", "UInt", 0x800, "Int", 0, "UInt", pid, "Ptr")
    MouseMove(L, T, 0), Sleep(100), DllCall("ntdll\NtSuspendProcess", "Ptr", process), Click("Down"), Sleep(30), MouseMove(L + 60, T + 30, 0), Sleep(30), MouseMove(L + 199, T + 99, 0), Sleep(30), Click("Up"), Sleep(30), MouseMove(L + 230, T + 130, 0)
    DllCall("ntdll\NtResumeProcess", "Ptr", process), DllCall("CloseHandle", "Ptr", process), Check("a drag while it is busy: exact", Clipped(200, 100), Got()), ProcessClose(pid)
    ; set to copy at once: Ctrl shows the bar, and only this time
    pid := Start(), Drag(L, T, L + 199, T + 99), Send("{Ctrl down}"), Sleep(60), Click("Up"), shown := WaitFor(() => WinExist(Bar) || Copied()), Send("{Ctrl up}")
    Check("copy at once, with Ctrl: the bar, nothing copied", shown && WinExist(Bar) && !Copied(), Windows(pid)), Press("Done"), Check("... copied from there", Clipped(200, 100), Got())
    pid := Start(), Pick(L, T, L + 199, T + 99), Check("the next one: copied at once", Clipped(200, 100) && WaitFor(() => !WinExist("ALTRun Screenshot ahk_pid " pid) && WinExist(Bar)), Got()), ProcessClose(pid)
    Check("many drags: each exact", exact = count && !wrong, exact " of " count (sizes != "" ? ", others: " sizes : ""))
}

Smallest(y, x1, x2) {                                                   ; the narrowest run of one color in a row of the picture
    length := 0, narrowest := 9999, last := ""
    WaitPicture()
    Loop x2 - x1 {
        now := Clip(x1 + A_Index - 1, y).Color
        if (now != last && last != "")
            narrowest := Min(narrowest, length), length := 0
        length++, last := now
    }
    return Min(narrowest, length)
}

MarksPart() {
    L := cx - 60, T := cy + 20, W := 460, H := 260                              ; a larger area, left of the window too
    Begin() => (pid := Start(), Pick(L, T, L + W - 1, T + H - 1), pid)
    P(x, y) => (WaitPicture(), Clip(x, y).Color)
    Line(x1, y1, x2, y2) => (Hold(L + x1, T + y1, L + x2, T + y2), Click("Up"), Sleep(120))
    pid := Begin()
    Press("Rect"), Line(200, 20, 300, 80), Press("Ellipse"), Line(320, 20, 420, 80), Press("Line"), Line(200, 110, 300, 150), Press("Arrow"), Line(320, 150, 420, 110)
    Press("Pen"), Line(200, 180, 300, 200), Press("Marker"), Line(320, 190, 420, 190), Press("Number"), MouseMove(L + 220, T + 230, 2), Click(), Sleep(100), MouseMove(L + 260, T + 230, 2), Click(), Sleep(150)
    Press("Mosaic"), Line(70, 105, 180, 135), Press("Blur"), Line(70, 20, 130, 60), Press("Text"), MouseMove(L + 320, T + 215, 2), Click(), Sleep(400), TypeIn("Hi 26"), Sleep(200), Shot("m1-typing")
    MouseMove(L + 440, T + 245, 2), Click(), Sleep(250), Shot("m2-marks"), Press("Done"), r := Clip()
    Check("copied with the marks", r.W = W && r.H = H && !ProcessWaitClose(pid, 3), Got())
    Check("rectangle", P(200, 50) = "E81123", P(200, 50)), Check("ellipse", P(320, 50) = "E81123", P(320, 50)), Check("line", P(250, 130) = "E81123", P(250, 130)), Check("arrow's head", P(415, 112) = "E81123", P(415, 112))
    Check("pen", P(250, 190) = "E81123", P(250, 190)), Check("highlighter: see-through", !(P(370, 190) ~= "E81123|3366CC"), P(370, 190)), Check("numbers", P(210, 230) = "E81123" && P(250, 230) = "E81123", P(210, 230) " " P(250, 230))
    Check("nothing beside them", P(250, 50) = "3366CC", P(250, 50))
    ; undo, redo, another color and width, a mark moved and deleted
    pid := Begin(), Press("Rect"), Line(200, 20, 300, 80), PressShape("Purple")
    Sleep(100), Line(200, 110, 300, 170), Press("Undo"), Press("Undo"), Press("Redo"), Press("Done")
    Check("undo twice, redo once", P(200, 50) = "E81123" && P(200, 140) = "3366CC", P(200, 50) " " P(200, 140))
    pid := Begin(), Press("Rect"), Line(200, 20, 300, 80), Press("Rect"), Hold(L + 200, T + 50, L + 230, T + 90), Click("Up"), Sleep(150), Shot("m3-moved"), Send("{Enter}")
    color := P(230, 90), Check("moved by its line", color != "3366CC" && P(200, 50) = "FF8800", color " " P(200, 50))
    pid := Begin(), Press("Rect"), Line(200, 20, 300, 80), Press("Rect"), MouseMove(L + 200, T + 50, 2), Click(), Sleep(150), Send("{Delete}"), Sleep(150), Send("{Enter}"), Check("deleted", P(200, 50) = "FF8800", P(200, 50))
    ; mosaic has sizes of its own: a thin line chosen before doesn't make it fine
    for size, cell in Map(0, 16, 1, 24, 2, 40) {
        pid := Begin(), Press("Rect"), Press(0, 2)                          ; the thinnest line
        Press("Mosaic"), Press(size, 2), Line(100, 110, 260, 140), (size = 2) ? Shot("m5-mosaic") : 0, Press("Done"), least := Smallest(125, 101, 259)
        Check("mosaic size " size + 1 ": squares of " cell " or more", least >= Floor(cell * Scale) - 2 && least < 100, least), ProcessWaitClose(pid, 3)
    }
    Check("... remembered apart from the line", State("Block") = 8 && State("Width") = 2, State()), without := StrReplace(State(), ', "Width": 2'), FileDelete(out "\state.json"), FileAppend(without, out "\state.json", "UTF-8-RAW")
    color := State("Color"), Check("color remembered", color != "", color)
}

EditPart() {
    L := cx - 60, T := cy + 20, W := 460, H := 260                              ; a larger area, left of the window too
    Begin() => (pid := Start(), Pick(L, T, L + W - 1, T + H - 1), pid)
    P(x, y) => (WaitPicture(), Clip(x, y).Color)
    Line(x1, y1, x2, y2) => (Hold(L + x1, T + y1, L + x2, T + y2), Click("Up"), Sleep(120))
    ; a mark selected: the second row is about it, and changes that one thing of this mark only
    BarHigh() => WinExist(Bar) ? (WinGetPos(, , , &barH), Round(barH / Scale)) : 0
    Rows(name, two) => Check(name, WaitFor(() => two ? BarHigh() > 60 : BarHigh() = 38), BarHigh())
    Select(x, y) => (MouseMove(L + x, T + y, 2), Click(), Sleep(300))
    Turn(count) {                                                           ; "WheelUp 6" would be one turn
        Loop count
            Click("WheelUp"), Sleep(60)
        Sleep(300)
    }
    pid := Begin(), Press("Rect"), Line(200, 20, 300, 80), Line(200, 110, 300, 170), Press("Rect"), Rows("no tool, nothing selected: one row", false)
    Select(200, 50), Rows("a mark selected: the second row", true), PressShape("Blue"), Shot("m8-restyled"), Press(2, 2), Select(250, 95), Rows("beside it: one row again", false)
    Press("Line"), Line(320, 20, 320, 80), Press("Done"), color := P(200, 140)
    Check("its color and width changed", P(200, 50) = "0078D7" && P(203, 50) = "0078D7", P(200, 50) " " P(203, 50)), Check("... not the other mark", color != "0078D7" && P(204, 140) != color, color " " P(204, 140)), Check("... nor the next one", P(320, 50) = color, P(320, 50))
    pid := Begin(), Press("Rect"), Line(200, 110, 300, 170), Press("Rect"), Select(200, 140), Turn(6), Shot("m9-wheel"), Press("Done"), Check("the wheel: wider", P(204, 140) = color, P(204, 140))
    pid := Begin(), Press("Rect"), Line(200, 110, 300, 170), Press("Rect"), Select(200, 140), Turn(6), Send("^z"), Rows("undone: one row", false), Press("Done"), Check("... all turns at once, the mark stays", P(200, 140) = color && P(204, 140) != color, P(200, 140) " " P(204, 140))
    pid := Begin(), Press("Mosaic"), Press(2, 2), Line(100, 110, 260, 140), Press("Mosaic"), Select(180, 125), Press(0, 2), Press("Done"), least := Smallest(125, 101, 259), Check("mosaic made finer afterwards", least >= Floor(16 * Scale) - 2 && least < 24 * Scale, least)
    pid := Begin(), Press("Text"), Select(200, 110), TypeIn("MMMM"), Sleep(200), Select(420, 200), Press("Text"), MouseMove(L + 215, T + 125, 2), Click(2), Rows("a text typed on: the second row", true), Sleep(100)
    Press(2, 2), Press(7, 2), Shot("m10-text"), Send("^{Enter}"), Sleep(300), Press("Done"), WaitPicture(), found := false
    Loop 80
        found := found || Clip(200 + A_Index, 132).Color = "0078D7"
    Check("... its color changed", found)
    pid := Begin(), Press("Rect"), Line(200, 20, 300, 80), Send("{Esc}"), Sleep(200), Check("Esc: only the tool", ProcessExist(pid) != 0), Send("{Esc}"), Check("Esc again: ends", !ProcessWaitClose(pid, 3))
    ; selected: the handles of a mark and of the area; the area's outline a plain line. Only on the screen, not in the picture
    pid := Begin(), Press("Rect"), Line(330, 180, 420, 220), MouseMove(L + 250, T + 60, 2), Sleep(150), Shot("m30-selected"), handle := SubStr(PixelGetColor(L + 420, T + 220), 3), corner := SubStr(PixelGetColor(L + W, T + H), 3), plain := 0
    Loop 12
        plain += SubStr(PixelGetColor(L + 40 + A_Index, T - 1), 3) = "0078D7"
    Press("Undo"), Press("Done"), Check("selected: its handles cream, those of the area too", handle ~= "^F[0-9A-F][C-F][0-9A-F][5-D]" && corner ~= "^F[0-9A-F][C-F][0-9A-F][5-D]", handle " " corner)
    Check("the area: a plain outline", plain = 12, plain), Check("... none left in the picture", P(420, 220) = "3366CC", P(420, 220))
    ; just drawn: selected with the tool still chosen. A corner makes it larger, its line moves it, another is drawn inside it; undone one by one
    Send("{Esc}"), color := "", pid := Begin(), Press("Rect"), Line(200, 20, 300, 80), Shot("m11-drawn"), Line(300, 80, 340, 100), Shot("m12-larger"), Line(200, 40, 190, 40), Line(230, 40, 270, 70), Press("Done"), color := P(190, 60)
    Check("just drawn: larger by its corner, moved by its line, the next one inside", color != "3366CC" && color != "FF8800" && P(330, 60) = color && P(250, 100) = color && P(230, 60) = color && P(300, 60) = "3366CC" && P(200, 60) = "FF8800", P(190, 60) " " P(330, 60) " " P(250, 100) " " P(230, 60) " " P(300, 60) " " P(200, 60))
    pid := Begin(), Press("Rect"), Line(200, 20, 300, 80), Line(300, 80, 340, 100), Line(200, 40, 190, 40), Send("^z"), Sleep(200), Send("^z"), Sleep(200), Press("Done")
    Check("... undone: its first size and place", P(200, 60) = color && P(300, 60) = color && P(330, 60) = "3366CC", P(200, 60) " " P(300, 60) " " P(330, 60))
    ; Ctrl: the next one starts on it; a line's end; Delete; a stroke that starts on the one before
    pid := Begin(), Press("Rect"), Line(200, 20, 300, 80), Send("{Ctrl down}"), Line(300, 80, 360, 120), Send("{Ctrl up}"), Press("Done")
    Check("Ctrl: drawn from its corner", P(300, 50) = color && P(300, 100) = color && P(360, 100) = color, P(300, 50) " " P(300, 100) " " P(360, 100))
    pid := Begin(), Press("Line"), Line(320, 40, 400, 40), Line(400, 40, 400, 120), Line(320, 180, 400, 180), Send("{Delete}"), Sleep(200), Press("Pen"), Line(200, 200, 260, 200), Line(230, 200, 230, 240), Shot("m13-ends"), Press("Done")
    Check("a line's end pulled", P(360, 80) = color && P(360, 40) = "3366CC", P(360, 80) " " P(360, 40)), Check("Delete: the one just drawn", P(360, 180) = "3366CC", P(360, 180)), Check("a stroke on another", P(210, 200) = color && P(230, 230) = color, P(210, 200) " " P(230, 230))
    ; with a tool chosen a mark drawn earlier is moved by its line; beside it, and inside it, the next one is drawn. On a mosaic too, and with the pen from a line
    pid := Begin(), Press("Rect"), Line(200, 20, 300, 80), Line(330, 20, 420, 80), MouseMove(L + 200, T + 65, 2), Sleep(100), Shot("m34-older"), over := A_Cursor, Hold(L + 200, T + 65, L + 170, T + 95), Shot("m35-moved"), Click("Up"), Sleep(120), MouseMove(L + 220, T + 135, 2), Sleep(100), beside := A_Cursor
    Line(210, 70, 240, 90), Press("Done"), Check("an earlier mark moved, the tool still chosen", P(170, 90) = color && P(200, 40) = "FF8800" && P(330, 50) = color && P(210, 80) = color, P(170, 90) " " P(200, 40) " " P(330, 50) " " P(210, 80))
    Check("... four arrows on it, a cross beside it", over = "SizeAll" && beside = "Cross", over " " beside)
    pid := Begin(), Press("Mosaic"), Line(200, 110, 300, 170), Press("Line"), Line(230, 140, 280, 140), Press("Rect"), Line(330, 110, 420, 170), Press("Pen"), Line(330, 125, 370, 145), Press("Done")
    Check("drawn on a mosaic, a stroke from a line", P(250, 140) = color && P(350, 135) = color && P(330, 160) = color, P(250, 140) " " P(350, 135) " " P(330, 160))
    pid := Begin(), Press("Text"), Select(200, 110), TypeIn("MMMM"), Sleep(200), Select(420, 200), Shot("m14-text"), Press("Number"), MouseMove(L + 380, T + 60, 2), Click(), Sleep(200), Shot("m15-number"), ProcessClose(pid)
    ; a cloud, how see-through, dashes, the heads of an arrow. At: a click in the second row, x pixels from its left; there the opacity follows
    ; after the widths, the colors, More and two lines (it is 40 wide), then dashed and the heads
    At(x) => (WinGetPos(&bx, &by, , , Bar), MouseMove(bx + Round(x * Scale), by + Round(50 * Scale), 2), Sleep(60), Click(), Sleep(350))
    after := 4 + 12 * 24 + 10, kept := FileRead(out "\state.json", "UTF-8")
    Changes(y) {                                                            ; how often the color changes along a line across
        count := 0, before := ""
        Loop 90
            now := Clip(204 + A_Index, y).Color, count += before != "" && now != before, before := now
        return count
    }
    pid := Begin(), Press("Cloud"), Line(200, 20, 300, 100), Press("Line"), Press(0, 2), At(after + 52), Line(200, 130, 300, 130), Shot("m16-cloud"), Press("Done"), inside := P(250, 60)
    Check("a cloud: arcs around it, nothing inside", inside = "3366CC" && Changes(24) >= 6, inside " " Changes(24)), Check("dashed, remembered", Changes(130) >= 8 && State("Dash") = 1, Changes(130) " " State())
    Mixed(seen, of) {                                                       ; half that color, half the window's blue
        for place in [1, 3, 5]
            if (Abs(Integer("0x" SubStr(seen, place, 2)) - (Integer("0x" SubStr(of, place, 2)) + Integer("0x" SubStr("3366CC", place, 2))) / 2) > 3)
                return false
        return true
    }
    ; border and inside: the same color and opacity
    same := (color = "E81123") ? "Red" : "Purple", pid := Begin(), Press("Rect"), Press(2, 2), PressShape("Opacity"), PressShape("Opacity"), PressShape("Fill"), PressShape(same), PressShape("Opacity"), PressShape("Opacity"), PressShape("Dash")
    Line(220, 20, 320, 80), Shot("m17-opacity"), Press("Done"), seen := P(270, 50)
    Check("filled, half see-through, remembered", Mixed(seen, color) && State("Opacity") = 50 && State("FillOpacity") = 50 && State("Dash") = 0, seen " with " color " " State()), Check("... its outline no darker", P(221, 50) = seen, P(221, 50))
    wide := State("Width"), pid := Begin(), Press("Line"), MouseMove(L + 250, T + 60, 2), Send("{Ctrl down}"), Turn(3), Send("{Ctrl up}"), Press("Done"), Check("Ctrl+wheel: the opacity, not the width", WaitFor(() => State("Opacity") = 80) && State("Width") = wide, State())
    ; ... a light inside within a solid border; the inside alone; without either the border is back
    pid := Begin(), Press("Rect")
    Loop 4                                                                  ; 80, 75, 50, 25, 100%
        PressShape("Opacity")
    PressShape("Fill"), PressShape("Yellow"), Line(200, 20, 290, 80), Shot("m31-inside"), PressShape("Border"), PressShape("None"), Line(320, 20, 410, 80), Shot("m32-no-border")
    Press("Ellipse"), PressShape("Fill"), PressShape("None"), Line(200, 110, 290, 170), Shot("m33-not-filled"), Press("Done")
    Check("a light inside, a solid border", Mixed(P(245, 50), "FFD400") && P(200, 50) = color, P(245, 50) " " P(200, 50)), Check("no border", Mixed(P(365, 50), "FFD400") && P(317, 50) = "3366CC" && Mixed(P(322, 50), "FFD400"), P(365, 50) " " P(317, 50) " " P(322, 50))
    Check("not filled: with a border again, remembered", P(245, 140) = "3366CC" && P(200, 140) = color && State("FillColor") = -1 && State("Border") = 1, P(245, 140) " " P(200, 140) " " State())
    for head in ["Solid", "Hollow", "Open", "Both"] {
        pid := Begin(), Press("Arrow"), Press(2, 2), At(after + 40 + 24 * A_Index + 12), Line(200, 130, 300, 130), Shot("m18-" head), Press("Done")
        tip := P(300 - Round(25 * Scale), 130) != "3366CC", wing := P(300 - Round(30 * Scale), 130 + Round(7 * Scale)) != "3366CC", tail := P(200 + Round(16 * Scale), 130 + Round(5 * Scale)) != "3366CC"
        Check("arrowhead: " head ", remembered", tip = (head != "Hollow") && (head = "Hollow" || wing = (head != "Open")) && tail = (head = "Both") && InStr(State(), '"' head '"'), tip " " wing " " tail " " State())
    }
    ; the looks of a text, after its font (32 wide): what is left of the letters, and whether there is white in them
    FileDelete(out "\state.json"), FileAppend(kept, out "\state.json", "UTF-8-RAW")
    for look in ["Plain", "Outline", "Box", "Frame"] {
        pid := Begin(), Press("Text"), Press(2, 2), At(after + 72 + 24 * A_Index - 12), Select(200, 110), TypeIn("HHHH"), Sleep(200), Shot("m19-typing-" look), Press("Done")
        beside := P(200 - Round(6 * Scale), 110 + Round(20 * Scale)), white := 0
        Loop 60
            white += Clip(200 + A_Index, 110 + Round(20 * Scale)).Color = "FFFFFF"
        Check("a text: " look ", remembered", beside = (look = "Box" ? color : look = "Frame" ? "FFFFFF" : "3366CC") && (white > 0) = (look != "Plain") && State("Look") = look, beside " " white " " State())
    }
    pid := Begin(), Press("Text"), Press(1, 2)
    for look in ["Plain", "Outline", "Box", "Frame"]
        At(after + 72 + 24 * A_Index - 12), Select(200, 60 * A_Index - 40), TypeIn(look " 123"), Sleep(150), Select(420, 240)
    Press("Text"), Select(210, 32), Shot("m19-done"), At(after + 72 + 24 * 3 - 12), Shot("m19-selected"), Press("Done"), beside := P(200 - Round(4 * Scale), 20 + Round(14 * Scale))
    Check("a text selected: another look, the others as they were", beside = color && P(200 - Round(4 * Scale), 80 + Round(14 * Scale)) = "3366CC" && P(200 - Round(4 * Scale), 200 + Round(14 * Scale)) = "FFFFFF", beside)
    ; its font: from the menu for what is typed next, then while typing, and any other one from the list of all
    FontMenu(keys, name := "") => (At(after + 56), opened := WaitFor(() => WinExist("ahk_class #32768 ahk_pid " pid)), Sleep(200), (name != "") && Shot(name), Send(keys), Sleep(300), opened)
    Typed() => ControlGetText("Edit1", "ALTRun Screenshot Text ahk_pid " pid)
    pid := Begin(), Press("Text"), Press(2, 2), first := FontMenu("{Down 4}{Enter}", "m20-fonts"), Select(200, 40), TypeIn("Font"), Sleep(200), Shot("m21-consolas"), second := FontMenu("{Down 3}{Enter}"), TypeIn("ab"), Sleep(200), typed_ := Typed(), Shot("m22-font"), Press("Done")
    Check("the menu of fonts, typing goes on", first && second && typed_ = "Fontab" && State("Font") = "Times New Roman", typed_ " " State())
    pid := Begin(), Press("Text"), FontMenu("{Esc}"), Select(200, 40), TypeIn("Font"), FontMenu("{Up}{Enter}"), dialog := WinWait("Choose a Font ahk_pid " pid, , 25), Sleep(500), Shot("m23-font-list"), Send("{Esc}")
    closed := WinWaitClose("Choose a Font ahk_pid " pid, , 5), Sleep(200), TypeIn("cd"), Sleep(200), typed_ := Typed(), FontMenu("{Up}{Enter}"), WinWait("Choose a Font ahk_pid " pid, , 25), Sleep(500), SendText("Arial"), Sleep(200), Send("{Enter}"), WinWaitClose("Choose a Font ahk_pid " pid, , 5), Sleep(200), Shot("m24-other-font"), Press("Done"), WaitPicture()
    Check("any other font: closed, then chosen", dialog && closed && typed_ = "Fontcd" && State("Font") = "Arial", typed_ " " State())
    ; a spotlight, alone in its row: two shapes, a line, how dark (24 wide each). The rest gets darker, not the other marks
    DarkBy(seen, percent, of := "3366CC") {
        for place in [1, 3, 5]
            if (Abs(Integer("0x" SubStr(seen, place, 2)) - Integer("0x" SubStr(of, place, 2)) * (100 - percent) / 100) > 2)
                return false
        return true
    }
    pid := Begin(), Press("Rect"), Line(230, 100, 290, 150), Press("Spot"), Shot("m25-spot-tool"), Hold(L + 320, T + 160, L + 440, T + 230), Shot("m26-spot-drawing"), Click("Up"), Sleep(300), Shot("m27-spot"), Press("Done")
    Check("a spotlight: the rest darker", P(380, 195) = "3366CC" && DarkBy(P(250, 195), 60) && DarkBy(P(380, 245), 60) && DarkBy(P(150, 50), 60, "FF8800"), P(380, 195) " " P(250, 195) " " P(380, 245) " " P(150, 50)), Check("... a mark drawn before it isn't", P(230, 125) = color, P(230, 125))
    pid := Begin(), Press("Spot"), Line(320, 160, 440, 230), At(117), At(40), Line(100, 160, 200, 230), Shot("m28-spots"), Press("Done")
    Check("two: an ellipse, darker, remembered", P(380, 195) = "3366CC" && P(150, 195) = "3366CC" && DarkBy(P(104, 163), 80) && DarkBy(P(250, 195), 80) && State("Dark") = 80 && State("Shape") = "Ellipse", P(380, 195) " " P(150, 195) " " P(104, 163) " " P(250, 195) " " State())
    pid := Begin(), Press("Spot"), At(16), Line(320, 160, 440, 230)
    Loop 6                                                                  ; one right after the other: none is lost
        Click("WheelDown")
    Sleep(500), Press("Spot"), Select(320, 195), Shot("m29-spot-selected"), Line(320, 195, 290, 195), Press("Done")
    Check("the wheel: less dark; its side pulled", P(300, 195) = "3366CC" && P(380, 195) = "3366CC" && DarkBy(P(250, 195), 20) && State("Dark") = 20, P(300, 195) " " P(380, 195) " " P(250, 195) " " State())
    ; clicked and pulled at once: Windows calls the second press a double-click, on a handle a little beside the mark too. In the middle of nothing it copies
    pid := Begin(), Press("Spot"), Line(320, 160, 440, 230), Press("Spot"), x := L + 320 - Round(7 * Scale), MouseMove(x, T + 195, 2), Sleep(700), Select(322, 195), MouseMove(x, T + 195, 0), Click(), Sleep(100), Hold(x, T + 195, x - 30, T + 195), Click("Up"), Sleep(150), kept_ := !Copied(), Press("Done")
    Check("clicked and pulled at once: not a double-click", kept_ && P(300, 195) = "3366CC", kept_ " " P(300, 195))
    pid := Begin(), Press("Spot"), Line(320, 160, 440, 230), Send("{Delete}"), Sleep(200), Press("Done"), Check("deleted: nothing darker", P(250, 195) = "3366CC", P(250, 195))
    FileDelete(out "\state.json"), FileAppend(kept, out "\state.json", "UTF-8-RAW")
    ; remembered: the last area
    EnvSet("ALTRUN_SHOT", base "copy"), A_Clipboard := "", Run(program ' "' script '" last', , , &pid), WaitPicture(), r := Clip(), Check("last area again", r.W = W && r.H = H, r.W " x " r.H), ProcessClose(pid)
    A_Clipboard := "", Run(program ' "' script '" screen', , , &pid), WaitPicture(), r := Clip(), Check("the monitor at once", r.W = A_ScreenWidth, r.W " x " r.H), ProcessClose(pid)
    ; the control under the mouse, the window around it with the wheel, every monitor, a mark's color changed
    EnvSet("ALTRUN_SHOT", StrReplace(base, "Detect=window", "Detect=controls") "copy"), pid := Start(), MouseMove(cx + 80, cy + 60, 2), Sleep(200), Shot("m4-control"), Click(), Check("a control clicked", Clipped(120, 60, "FF8800"), Got()), ProcessClose(pid)
    pid := Start(), MouseMove(cx + 80, cy + 60, 2), Sleep(150), Click("WheelUp"), Sleep(200), Click(), WaitPicture(), r := Clip(), Check("wheel: the window around it", r.W > 480 && r.H > 300, Got()), ProcessClose(pid)
    pid := Start(), Send("^a"), Check("every monitor", Clipped(SysGet(78), SysGet(79)), Got()), ProcessClose(pid)
    Mode("adjust"), pid := Begin(), Press("Rect"), Line(240, 20, 300, 80), Press("Rect"), MouseMove(L + 240, T + 50, 2), Click(), Sleep(150), Shot("m5-selected"), Send("{Esc}"), Check("Esc ends", !ProcessWaitClose(pid, 3))
    ; round corners, filled; an area of any shape
    pid := Begin(), Press("Round"), Line(200, 20, 300, 80), PressShape("Fill"), PressShape((color = "E81123") ? "Red" : "Purple"), Line(320, 20, 420, 80), Sleep(100), Shot("m6-round"), Press("Done"), color := P(250, 20)
    Check("round corners", color != "3366CC" && color != "FF8800" && P(200, 20) = "FF8800" && P(250, 50) = "3366CC", color " " P(200, 20) " " P(250, 50)), Check("filled", P(370, 50) = color && P(320, 20) = "3366CC", P(370, 50) " " P(320, 20))
    EnvSet("ALTRUN_SHOT", base "copy"), A_Clipboard := "", Run(program ' "' script '" free', , , &pid), WinWait("ALTRun Screenshot ahk_pid " pid, , 8), Sleep(400)
    MouseMove(cx + 300, cy + 20, 2), Click("Down"), MouseMove(cx + 400, cy + 120, 6), MouseMove(cx + 300, cy + 220, 6), MouseMove(cx + 200, cy + 120, 6), MouseMove(cx + 295, cy + 25, 6), Sleep(100), Shot("m7-free"), Click("Up"), WaitPicture()
    r := Clip(100, 100), Check("any shape: what is inside", Abs(r.W - 201) < 5 && Abs(r.H - 201) < 5 && r.Color = "3366CC", r.W " x " r.H " " r.Color), Check("white around it", P(5, 5) = "FFFFFF" && P(195, 195) = "FFFFFF", P(5, 5) " " P(195, 195)), ProcessClose(pid)
    ; after a delay
    EnvSet("ALTRUN_SHOT", base "copy`nDelay=1"), Run(program ' "' script '" delay', , , &pid), Noticed("the countdown", pid, "1"), Shot("m8-countdown"), early := WinExist("ALTRun Screenshot ahk_pid " pid), Check("delay: not yet, then choosing", !early && WinWait("ALTRun Screenshot ahk_pid " pid, , 4)), Send("{Esc}")
}

PinsPart() {
    global failed
    ; pins: from the clipboard (text, color, image), turned, told
    Run2(mode) => (Run(program ' "' script '" ' mode, , , &pid), (mode = "clip") ? (WinWait("ALTRun Pinned Picture ahk_pid " pid, , 8), Sleep(300)) : 0, pid)
    PinOf(pid) => WinExist("ALTRun Pinned Picture ahk_pid " pid)
    Turned(test) => WaitFor(() => (WinGetPos(, , &w1, &h1, pin), test()), 3000)
    Mode("copy"), MouseMove(500, 300, 2)
    A_Clipboard := "Hello pin`nsecond line", p1 := Run2("clip"), Check("a text pinned", PinOf(p1) != 0, Windows(p1)), Shot("p1-text")
    A_Clipboard := "#FF8800", p2 := Run2("clip"), Check("a color pinned", PinOf(p2) != 0, Windows(p2)), Shot("p2-color")
    pid := Start(), Drag(L, T, L + 199, T + 99), Click("Up"), Check("copied", Clipped(200, 100)), Send("{Esc}"), p3 := Run2("clip"), pin := PinOf(p3), Check("a picture pinned", pin != 0)
    WinGetPos(&x, &y, &w0, &h0, pin), Check("its size", w0 = 202 && h0 = 102, w0 " x " h0), WinActivate(pin), Sleep(200), Send("2"), w1 := h1 := 0, Check("2 turns it", Turned(() => w1 = 102 && h1 = 202), w1 " x " h1), Shot("p3-turned")
    Send("1"), Check("1 turns it back", Turned(() => w1 = 202 && h1 = 102), w1 " x " h1)
    WinGetPos(&x, &y, , , pin), MouseMove(x + 100, y + 50, 2), Send("{Shift down}"), Click(2), Send("{Shift up}"), Check("Shift+double-click: small", Turned(() => w1 < 110), w1 " x " h1)
    Run2("unpin"), Check("every pin closed", WaitFor(() => !ProcessExist(p1) && !ProcessExist(p2) && !ProcessExist(p3)))
    ; auto save, jpg, the color under the mouse
    EnvSet("ALTRUN_SHOT", base "copy`nAutoSave=1`nFormat=jpg`nFileName=auto_{HHmmss}"), pid := Start(), Drag(L, T, L + 199, T + 99), Click("Up"), WaitFor(() => FileExist(out "\auto_*.jpg")), Sleep(300), ProcessClose(pid), files := 0
    Loop Files, out "\auto_*.jpg"
        files += FileGetSize(A_LoopFileFullPath) > 500, FileDelete(A_LoopFileFullPath)
    Check("saved by itself as JPG", files = 1, files)
    Mode("adjust"), pid := Start(), MouseMove(L + 40, T + 40, 2), Sleep(150), Send("c"), Check("C copies the color", WaitFor(() => A_Clipboard = "#FF8800"), A_Clipboard), Noticed("... and says so", pid, "Copied #FF8800"), Shot("p4-color-copied")
    WinGetPos(&nx, &ny, &nw, &nh, "ALTRun Notice"), MonitorGetWorkArea(, &left, &top, &right, &bottom), Check("... low in the middle of the screen", Abs(nx + nw // 2 - (left + right) // 2) < 3 && ny > (top + bottom) // 2 && ny + nh < bottom, nx " " ny " " nw " " nh)
    Check("... gone by itself", WaitFor(() => NoticeOf(pid) = "")), Check("the magnifier names F", FreeLine(L + 40, T + 40)), Send("f"), Noticed("F: drawing by hand", pid, "Draw around"), Check("... still a line, now for rectangles", FreeLine(L + 40, T + 40)), Shot("p5-free"), Send("{Esc}"), Sleep(200)
    for language in ["zh-CN", "zh-TW", "ja"] {
        EnvSet("ALTRUN_SHOT_TEXT", Texts(language)), pid := Start(), MouseMove(L + 40, T + 40, 2), Sleep(150), first := FreeLine(L + 40, T + 40), Shot("p5-" language), Send("f"), Sleep(150)
        Check("... both fit in " language, first && FreeLine(L + 40, T + 40)), Shot("p5-" language "-free"), Send("{Esc}"), Sleep(200)
    }
    EnvSet("ALTRUN_SHOT_TEXT", Texts())
    ; dark, as with ALTRun's dark theme; a copied pin; clicks through a pin; nothing to pin
    dark := "`nNoticeBack=1E1F22`nNoticeText=E8E8E8`nNoticeEdge=3C3F44", Mode("copy", dark), A_Clipboard := "R&D pin", p1 := Run2("clip"), WinActivate(PinOf(p1)), Sleep(200), Send("^c"), Noticed("a pin copied", p1, "Copied "), Shot("p6-pin-copied"), ProcessClose(p1)
    Mode("copy", dark "`nPinThrough=1"), A_Clipboard := "Hello pin", p1 := Run2("clip"), Noticed("clicks go through a pin: how to get it back", p1, "Clicks go through"), Shot("p7-through"), ProcessClose(p1)
    A_Clipboard := "", Mode("copy", dark), Run(program ' "' script '" clip', , , &pid), Noticed("nothing to pin", pid, "Nothing on the clipboard"), ProcessWaitClose(pid, 4)
    ; a long picture of a list
    list := Gui("-DPIScale", "Long list"), list.SetFont("s10"), rows := []
    Loop 120
        rows.Push("Row " A_Index " - " Format("{:X}", A_Index * 7919))
    box := list.AddListBox("x10 y10 w300 h300", rows), list.Show("x700 y150"), WinWaitActive(list.Hwnd, , 3), Sleep(400)
    box.GetPos(, , &bw, &bh), WinGetPos(&bx, &by, , , box.Hwnd), rowH := SendMessage(0x1A1, 0, 0, box)
    Loop 2 {
        SendMessage(0x197, 0, 0, box), A_Clipboard := "", Run(program ' "' script '" scroll', , , &pid), WinWait("ALTRun Screenshot ahk_pid " pid, , 8), Sleep(400), Drag(bx + 2, by + 2, bx + bw - 3, by + bh - 3), Click("Up")   ; LB_SETTOPINDEX
        began := A_TickCount
        WaitFor(Copied, 45000), r := Clip(), Check("a long picture " A_Index ": every row", Abs(r.H - 120 * rowH) <= rowH, r.W " x " r.H ", rows " rowH " x 120 = " 120 * rowH ", " (A_TickCount - began) " ms"), Shot("s" A_Index "-long"), ProcessClose(pid)
    }
    if (package = "")                                                       ; how it joins them when something goes wrong
        failed += RunWait('"' A_AhkPath '" /ErrorStdOut "' A_ScriptDir '\ScrollCheck.ahk" "' out '\joined.txt"'), Say(RTrim(FileRead(out "\joined.txt"), "`n"))
}

OptionsPart() {
    global failed
    ; the window as it is seen, without its invisible borders
    rect := Buffer(16), DllCall("dwmapi\DwmGetWindowAttribute", "Ptr", g.Hwnd, "UInt", 9, "Ptr", rect, "UInt", 16) && DllCall("GetWindowRect", "Ptr", g.Hwnd, "Ptr", rect)
    fx := NumGet(rect, 0, "Int"), fy := NumGet(rect, 4, "Int"), fw := NumGet(rect, 8, "Int") - fx, fh := NumGet(rect, 12, "Int") - fy
    PinOf(pid) => WinExist("ALTRun Pinned Picture ahk_pid " pid)
    With(more, how := "copy") => (Mode(how, "Snap=1`n" more), pid := Start())
    ; under the mouse: the window, not the control in it; nothing
    With(""), MouseMove(cx + 80, cy + 60, 2), Sleep(150), Click(), Check("the window, not the control", Clipped(fw, fh), Got()), ProcessClose(pid)
    With("Detect=off"), MouseMove(cx + 80, cy + 60, 2), Sleep(150), Shot("s1-off"), Click(), Sleep(400), Check("nothing found: a click takes nothing", ProcessExist(pid) && Clipped(0, 0), Got())
    Pick(L, T, L + 199, T + 99), Check("... but an area is taken", Clipped(200, 100), Got()), ProcessClose(pid)
    ; the outline goes to the edges near it; not with Alt, not when turned off, not to an edge behind another window
    With(""), Pick(fx + 5, fy - 4, fx + fw + 4, fy + fh - 6), Check("snaps to the window", Clipped(fw, fh), Got() ", window " fw " x " fh), ProcessClose(pid)
    With(""), Drag(fx + 5, fy + 5, fx + fw - 6, fy + fh - 6), Send("{Alt down}"), MouseMove(fx + fw - 5, fy + fh - 5, 2), Sleep(100), Click("Up"), Sleep(100), Send("{Alt up}"), Check("not with Alt", Clipped(fw - 9, fh - 9), Got()), ProcessClose(pid)
    With("Snap=0"), Pick(fx + 5, fy + 5, fx + fw - 6, fy + fh - 6), Check("not when turned off", Clipped(fw - 10, fh - 10), Got()), ProcessClose(pid)
    With("", "adjust"), Pick(L, T, L + 199, T + 99), Corner(L + 200, T + 100, fx + fw - 5, fy + fh + 5, "s2-snap"), Press("Done"), Check("a corner dragged snaps", Clipped(fx + fw - L, fy + fh - T), Got())
    cover := Gui("-DPIScale +AlwaysOnTop -Caption", "Cover"), cover.BackColor := "EEEEEE", cover.Show("NoActivate x" (fx + fw - 100) " y" (fy + 60) " w200 h150"), Sleep(300)
    With(""), Pick(L, T, fx + fw - 100 + 40, T + 99), WaitPicture(), r := Clip(), Check("no edge near", r.W = fx + fw - 100 + 41 - L, Got()), ProcessClose(pid)
    With(""), Pick(L, fy + 100, fx + fw - 5, fy + 180), WaitPicture(), r := Clip(), Check("an edge behind another window doesn't count", r.W = fx + fw - 4 - L, Got()), ProcessClose(pid), cover.Destroy(), Sleep(200)
    ; the name of the file: date, title, size; what a name can't have; the second one of the same name
    Loop Files, out "\Plan*.png"
        FileDelete(A_LoopFileFullPath)
    g.Title := "（A/B: plan?", name := out "\Plan_" FormatTime(, "yyyy-MM") " （A-B- plan-_200x100"
    Loop 2
        With("AutoSave=1`nFileName=Plan_{yyyy-MM} {window}_{size}"), file := name (A_Index = 2 ? "_2" : "") ".png", Pick(L, T, L + 199, T + 99), WaitFor(() => FileExist(file)), Sleep(100), ProcessClose(pid)
    Check("the file's name", FileExist(name ".png") && FileExist(name "_2.png"), name), g.Title := "Known window"
    ; a folder that isn't there yet is made; one that can't be made: the Pictures folder, nothing is lost
    DirExist(out "\new") && DirDelete(out "\new", true), EnvSet("ALTRUN_SHOT", StrReplace(base, "Folder=" out, "Folder=" out "\new\folder") "copy`nAutoSave=1`nFileName=made"), pid := Start(), Pick(L, T, L + 199, T + 99), WaitFor(() => FileExist(out "\new\folder\made.png")), ProcessClose(pid)
    Check("a new folder", FileExist(out "\new\folder\made.png") != ""), name := "check " A_TickCount
    EnvSet("ALTRUN_SHOT", StrReplace(base, "Folder=" out, "Folder=Q:\gone\folder") "copy`nAutoSave=1`nFileName=" name), pid := Start(), Pick(L, T, L + 199, T + 99), WaitPicture(), Sleep(700), ProcessClose(pid), found := 0
    Loop Files, EnvGet("USERPROFILE") "\" name ".png", "FR"
        found += 1, FileDelete(A_LoopFileFullPath)
    Check("a drive that isn't there: in the Pictures folder", found = 1, found)
    ; F pins the area once it is chosen (before that it draws by hand), also with the middle button for something else; in a text it is a letter
    With("Middle=off", "adjust"), Pick(L, T, L + 199, T + 99), Send("f"), pin := WaitFor(() => PinOf(pid)), pin && WinGetPos(, , &pw, &ph, pin), Check("F pins the area", pin && Abs(pw - 200) <= 2 && Abs(ph - 100) <= 2 && !WinExist("ALTRun Screenshot ahk_pid " pid), pin ? pw " x " ph : Windows(pid)), ProcessClose(pid)
    With("", "adjust"), Pick(L, T, L + 199, T + 99), Press("Text"), Sleep(100), MouseMove(L + 50, T + 40, 2), Click(), Sleep(300), Send("f"), Sleep(400), Check("... not while a text is typed", !PinOf(pid) && WinExist("ALTRun Screenshot ahk_pid " pid), Windows(pid)), Shot("o9-text-f"), ProcessClose(pid)
    ; the middle button pins the area, or the window under the mouse; a copy that is pinned too
    With("", "adjust"), Pick(L, T, L + 199, T + 99), MouseMove(L + 50, T + 50, 2), Click("Middle"), Check("the middle button pins", WaitFor(() => PinOf(pid)) != 0, Windows(pid)), ProcessClose(pid)
    With("", "adjust"), MouseMove(cx + 80, cy + 60, 2), Sleep(100), Click("Middle"), pin := WaitFor(() => PinOf(pid)), pin && WinGetPos(, , &pw, , pin), Check("... the window at once", pin && Abs(pw - fw) <= 2, pin ? pw : ""), ProcessClose(pid)
    With("Middle=off", "adjust"), Pick(L, T, L + 199, T + 99), MouseMove(L + 50, T + 50, 2), Click("Middle"), Sleep(400), Check("... not when turned off", !PinOf(pid) && WinExist("ALTRun Screenshot ahk_pid " pid)), Send("{Esc}")
    With("PinAfter=1"), Pick(L, T, L + 199, T + 99), Check("copied and pinned", WaitFor(() => PinOf(pid)) && Clipped(200, 100), Got()), ProcessClose(pid)
    ; pasted into the window it was started from: its box gets a Ctrl+V
    writing := Gui("-DPIScale", "Writing"), box := writing.AddEdit("w200 h60 Multi"), writing.Show("x900 y500"), WinWaitActive(writing.Hwnd, , 3), box.Focus(), pasted := 0
    OnMessage(0x102, (wParam, lParam, msg, hwnd) => (hwnd = box.Hwnd && wParam = 0x16) ? (pasted += 1, 0) : "")
    for how in ["copy", "adjust"] {
        WinActivate(writing.Hwnd), WinWaitActive(writing.Hwnd, , 3), pasted := 0, With("PasteAfter=1", how), Pick(L, T, L + 199, T + 99), (how = "adjust") ? Press("Done") : 0, WaitFor(() => pasted), Sleep(200)
        Check("pasted after copying (" how ")", pasted = 1 && Clipped(200, 100), pasted " " Got()), ProcessClose(pid)
    }
    WinActivate(writing.Hwnd), pasted := 0, With(""), Pick(L, T, L + 199, T + 99), Sleep(600), Check("not pasted by default", pasted = 0), ProcessClose(pid), writing.Destroy()
    ; saving by itself into a folder where nothing can be written: ALTRun is told, the picture is copied all the same
    DirCreate(out "\denied"), RunWait('icacls "' out '\denied" /deny *S-1-1-0:(W,WD,AD)', , "Hide"), told := "", OnMessage(0x4A, tell := (w, l, *) => (told .= StrGet(NumGet(l, A_PtrSize * 2, "Ptr"), "UTF-16"), 1))
    EnvSet("ALTRUN_SHOT", StrReplace(base, "Folder=" out, "Folder=" out "\denied") "copy`nAutoSave=1`nAltRun=" A_ScriptHwnd), pid := Start(), Pick(L, T, L + 199, T + 99)
    Check("not saved: said, and copied", WaitFor(() => InStr(told, "-ScreenshotProblem`n") && InStr(told, "denied")) && Clipped(200, 100), told)
    Check("... the log's line has no file name, but why", RegExMatch(told, "-ScreenshotProblem`n[^`n]+`nnot saved by itself: png, 200 x 100 \(Windows 5\)`n") && !InStr(told, "-ScreenshotStep"), told), ProcessClose(pid)
    if (package = "")
        failed += RunWait('"' A_AhkPath '" /ErrorStdOut "' A_ScriptDir '\SaveCheck.ahk" "' out '\saved.txt"', , "Hide"), Say(RTrim(FileRead(out "\saved.txt"), "`n"))
    ; a recording that can't write its file there
    told := "", EnvSet("ALTRUN_SHOT", StrReplace(base, "Folder=" out, "Folder=" out "\denied") "copy`nFileName=My title`nAltRun=" A_ScriptHwnd), Run(program ' "' script '" record', , , &pid), pids.Push(pid), WinWait("ALTRun Screenshot ahk_pid " pid, , 10), Sleep(300), Pick(L, T, L + 199, T + 99)
    Check("a recording that can't start: told before its message", WinWait("ALTRun ahk_class #32770 ahk_pid " pid, , 20) && RegExMatch(told, "-ScreenshotNote`nthe recording couldn't start \(mp4, 30 fps, 200 x 100\): ") && !InStr(told, "My title") && !InStr(told, "denied\"), told)
    ProcessClose(pid), OnMessage(0x4A, tell, 0), RunWait('icacls "' out '\denied" /remove:d *S-1-1-0', , "Hide")
    ; the button let go where this program doesn't hear of it (the Start menu came up): a move without it ends the drag
    With("Snap=0", "adjust"), Drag(L, T, L + 199, T + 99), Check("dragging: no bar yet", !WinExist(Bar)), PostMessage(0x200, 0, (T + 99) << 16 | (L + 199), , "ALTRun Screenshot ahk_pid " pid)
    Check("the button is not held any more: chosen", WaitFor(() => WinExist(Bar)) != 0), Click("Up"), Sleep(200), Send("{Enter}"), Check("... the area up to there", Clipped(200, 100), Got()), ProcessWaitClose(pid, 3)
    ; a border: around what is copied and saved, not over it, and not around a pin or a shape drawn by hand; its size in the name
    With("Border=1`nOutlineColor=0xE81123`nOutlineWidth=3`nAutoSave=1`nFileName=border {size}", "adjust"), Pick(L, T, L + 199, T + 99), Send("{Enter}")
    Check("a border around the copy", Clipped(206, 106, "E81123") && Clipped(206, 106, "E81123", 205, 105) && Clipped(206, 106, "E81123", 2, 50) && Clipped(206, 106, "3366CC", 3, 50) && Clipped(206, 106, "FF8800", 23, 23), Got() " " Got(3, 50)), ProcessWaitClose(pid, 3)
    Check("... and the file", WaitFor(() => FileExist(out "\border 206x106.png")) != ""), With("Border=1`nPinAfter=1"), Pick(L, T, L + 199, T + 99), pw := px := 0, pin := WaitFor(() => PinOf(pid)), pin && WinGetPos(&px, , &pw, , pin)
    Check("... not the pin", pin && pw = 202 && px = L - 1 && Clipped(204, 104), px " " pw " " Got()), ProcessClose(pid)
    With("PinThrough=1`nPinAfter=1"), Pick(L, T, L + 199, T + 99), pin := WaitFor(() => PinOf(pid)), Check("clicks go through a new pin", pin && WaitFor(() => WinGetExStyle(pin) & 0x20), pin), ProcessClose(pid)
    With("PinAfter=1"), Pick(L, T, L + 199, T + 99), pin := WaitFor(() => PinOf(pid)), Sleep(300), Check("... not by default", pin && !(WinGetExStyle(pin) & 0x20), pin), ProcessClose(pid)
}

AfterPart() {
    pid := 0
    With(more, how := "copy") => (Mode(how, more), pid := Start())
    ; another program holds the clipboard: waited for; held for longer: asked, and Retry copies it; ALTRun is told (this script takes its place)
    told := "", OnMessage(0x4A, tell := (w, l, *) => (told .= StrGet(NumGet(l, A_PtrSize * 2, "Ptr"), "UTF-16"), 1))
    logged := out "\held.txt", FileExist(logged) && FileDelete(logged), EnvSet("ALTRUN_SHOT_LOG", logged)
    With("AltRun=" A_ScriptHwnd, "adjust"), Pick(L, T, L + 199, T + 99), A_Clipboard := "old", DllCall("OpenClipboard", "Ptr", A_ScriptHwnd), Send("{Enter}"), began := A_TickCount
    WaitFor(() => !WinExist("ALTRun Screenshot ahk_pid " pid)), taken := A_TickCount - began, Sleep(1500), DllCall("CloseClipboard"), EnvSet("ALTRUN_SHOT_LOG")   ; held for that long from when it is copied, not from the key
    Check("clipboard held for 1.5 s: copied, no question", Clipped(200, 100) && !WinExist("ALTRun ahk_class #32770 ahk_pid " pid), Got()), Check("told ALTRun who held it", WaitFor(() => InStr(told, "-ScreenshotNote`nwaited ") && InStr(told, "AutoHotkey")), "taken after " taken " ms, " StrReplace(FileRead(logged), "`n", "; ") StrReplace(told, "`n", " "))
    told := "", With("AltRun=" A_ScriptHwnd, "adjust"), Pick(L, T, L + 149, T + 99), A_Clipboard := "old", DllCall("OpenClipboard", "Ptr", A_ScriptHwnd), Send("{Enter}"), question := WinWait("ALTRun ahk_class #32770 ahk_pid " pid, , 8)
    Check("held for longer: asks, in front", question && (WinGetExStyle(question) & 8), Windows(pid)), Shot("o9-held"), DllCall("CloseClipboard"), PostMessage(0x111, 4, 0, , question), WinWaitClose(question, , 3)   ; WM_COMMAND, IDRETRY
    Check("Retry copies it", Clipped(150, 100) && !ProcessWaitClose(pid, 3), Got())
    ; the steps, for the debug log: only when it is on; an error nothing caught: told before its message, without the path in it
    told := "", With("DebugLog=1`nAutoSave=1`nFileName=My title`nAltRun=" A_ScriptHwnd, "adjust"), Pick(L, T, L + 149, T + 99), Send("{Enter}"), ProcessWaitClose(pid, 5)
    Check("steps for the log", told = "-ScreenshotStep`nsaved by itself: png, 150 x 100`n-ScreenshotStep`ncopied: 150 x 100`n", told)
    ; how long it took to open, counted from when ALTRun was asked: with the first step
    DllCall("QueryPerformanceFrequency", "Int64*", &perSecond := 0), DllCall("QueryPerformanceCounter", "Int64*", &count := 0)
    told := "", With("DebugLog=1`nAltRun=" A_ScriptHwnd "`nAsked=" Round(count * 1000 / perSecond), "adjust"), Send("{Esc}"), ProcessWaitClose(pid, 5)
    Check("how long opening took", RegExMatch(told, "^-ScreenshotStep`nopened, ms from the hotkey: program (\d+), captured (\d+), shown (\d+), \d+ x \d+`n-ScreenshotStep`nended without a picture`n$", &ms) && ms[1] > 0 && ms[1] < ms[2] && ms[2] < ms[3], told)
    told := "", With("DebugLog=1`nAltRun=" A_ScriptHwnd, "adjust"), Send("{Esc}"), ProcessWaitClose(pid, 5), Check("... cancelled", told = "-ScreenshotStep`nended without a picture`n", told)
    told := "", With("AltRun=" A_ScriptHwnd, "adjust"), Pick(L, T, L + 149, T + 99), Send("{Enter}"), ProcessWaitClose(pid, 5), Check("... none with the debug log off", told = "" && Clipped(150, 100), told " " Got())
    fails := out "\fails.ahk", FileExist(fails) && FileDelete(fails)
    FileAppend('#Requires AutoHotkey v2.0`n#Include "' A_ScriptDir '\..\..\Src\Extensions\Screenshot\Screenshot.ahk"`nOnError((e, *) => (Screenshot.Fail(e), 1)), Persistent(), SetTimer(Fails, -50)`nFails() {`n    throw Error("no access to C:\My title\a.png")`n}`n', fails, "UTF-8")
    told := "", EnvSet("ALTRUN_SHOT", "AltRun=" A_ScriptHwnd), Run('"' A_AhkPath '" "' fails '"', , , &pid), pids.Push(pid)
    Check("an error nothing caught: told, without the path", WinWait("ALTRun ahk_class #32770 ahk_pid " pid, , 10) && RegExMatch(told, "^-ScreenshotNote`nfailed: no access to \(path\) \(Error in Fails, fails\.ahk 5\)`n$"), told), ProcessClose(pid)
    ; an older picture put back right after the copy, as Windows' Snipping Tool can: this one stays
    With("", "adjust"), Pick(L, T, L + 119, T + 79), Send("{Enter}"), WaitPicture(), Sleep(300), older := ClipboardAll(), ProcessWaitClose(pid, 3)
    told := "", With("AltRun=" A_ScriptHwnd, "adjust"), Pick(L, T, L + 199, T + 99), Send("{Enter}"), WaitPicture(), A_Clipboard := older, was := Got()
    Check("an older picture put back: replaced", InStr(was, "120 x 80") && WaitFor(() => Clipped(200, 100)), was " then " Got() " " told), ProcessClose(pid), OnMessage(0x4A, tell, 0)
    ; saved with the dialog: the file is on the clipboard
    With("CopyFile=1`nFileName=Plan dialog", "adjust"), Pick(L, T, L + 199, T + 99), Send("^s"), dialog := WinWait("ahk_class #32770 ahk_pid " pid, , 25), WinWaitActive(dialog, , 5), Sleep(700), Send("{Enter}"), WinWaitClose(dialog, , 5)
    Check("saved, and the file copied", WaitFor(() => FileExist(out "\Plan dialog.png") && DllCall("IsClipboardFormatAvailable", "UInt", 15)), Windows(pid)), ProcessClose(pid)
    ; shown in its folder, by ALTRun (this script takes its place): one saved with the dialog, one saved by itself once it is copied; not by default
    told := "", OnMessage(0x4A, tell := (w, l, *) => (told .= StrGet(NumGet(l, A_PtrSize * 2, "Ptr"), "UTF-16"), 1))
    With("ShowFile=1`nFileName=Shown dialog`nAltRun=" A_ScriptHwnd, "adjust"), Pick(L, T, L + 199, T + 99), Send("^s"), dialog := WinWait("ahk_class #32770 ahk_pid " pid, , 25), WinWaitActive(dialog, , 5), Sleep(700), Check("not before it is saved", told = "", told)
    Send("{Enter}"), WinWaitClose(dialog, , 5), Check("saved, and shown in its folder", WaitFor(() => InStr(told, "-ScreenshotShow`n") && InStr(told, "Shown dialog.png")), told), ProcessClose(pid)
    for how in ["copy", "adjust"] {
        told := "", With("AutoSave=1`nShowFile=1`nFileName=Shown " how "`nAltRun=" A_ScriptHwnd, how), saved := "Shown " how ".png", Pick(L, T, L + 199, T + 99), (how = "adjust") ? Send("{Enter}") : 0, WaitPicture()
        Check("saved by itself, copied and shown (" how ")", WaitFor(() => InStr(told, "-ScreenshotShow`n") && InStr(told, saved)) && Clipped(200, 100), told " " Got()), ProcessClose(pid)
    }
    told := "", With("AutoSave=1`nFileName=Not shown`nAltRun=" A_ScriptHwnd), Pick(L, T, L + 199, T + 99), WaitPicture(), Sleep(500), Check("not shown by default", !InStr(told, "-ScreenshotShow"), told), ProcessClose(pid), OnMessage(0x4A, tell, 0)
}

RecordPart() {
    global failed
    RunRead() {                                                             ; the text of the picture on the clipboard takes its place
        Run(program ' "' script '" readclip', , , &reader), Noticed("reading a text: says so", reader, ""), Shot("r0-reading"), WaitFor(() => !Copied(), 20000)
        Check("... and what it read", WaitFor(() => InStr(NoticeOf(reader), "Copied ")), NoticeOf(reader)), WinGetPos(&noticeX, , &noticeW, , "ALTRun Notice ahk_pid " reader), Check("... in the middle of the screen, not at the mouse", Abs(noticeX + noticeW // 2 - A_ScreenWidth // 2) < 3, noticeX " " noticeW), Shot("r1-read"), ProcessClose(reader)
    }
    ; recordings, the text, a web page with a heading that stays
    Working := "ALTRun Screenshot Recording"
    ; its bar is there once the encoder is ready, which once took over 10 s or failed (0 bytes, no bar): how long, and what is there instead
    Recording(name, pid) {
        local began := A_TickCount, bar := WinWait(Working " ahk_pid " pid, , 30)
        Say("INFO " name ": " (bar ? "recording after " : "not recording after ") (A_TickCount - began) " ms" (bar ? "" : ", " (ProcessExist(pid) ? "running" : "ended") ": " Windows(pid)))
        if !bar
            Shot("r-none-" name)
        return bar
    }
    ; a file that can be played has its index ("moov") / its end (";")
    Playable(made) {
        data := FileRead(made, "RAW")
        if (SubStr(made, -4) = ".gif")
            return NumGet(data, data.Size - 1, "UChar") = 0x3B
        Loop data.Size - 4
            if (NumGet(data, A_Index - 1, "UInt") = 0x766F6F6D)
                return true
        return false
    }
    LastOf(pattern) {
        local found := ""
        Loop Files, out "\" pattern
            found := A_LoopFileFullPath
        return found
    }
    if (package = "") {                                                     ; ended at the worst moment; the sound
        failed += RunWait('"' A_AhkPath '" /ErrorStdOut "' A_ScriptDir '\RecordStopCheck.ahk" "' out '\stopped.txt"'), Say(RTrim(FileRead(out "\stopped.txt"), "`n"))
        failed += RunWait('"' A_AhkPath '" /ErrorStdOut "' A_ScriptDir '\SoundCheck.ahk" "' out '\sound.txt"'), Say(RTrim(FileRead(out "\sound.txt"), "`n"))
    }
    ; the frame and the bar with the stop button can be seen in a picture of the screen, so also over remote control programs, but aren't in the recording
    Hidden(hwnd) => (DllCall("GetWindowDisplayAffinity", "Ptr", hwnd, "UInt*", &affinity := 0), affinity = 0x11)
    EnvSet("ALTRUN_SHOT", base "copy`nRecordFormat=mp4`nFileName=seen"), Run(program ' "' script '" record', , , &recorder), WinWait("ALTRun Screenshot ahk_pid " recorder, , 10), Sleep(400), Drag(L, T, L + 299, T + 199), Click("Up"), told := NoticeOf(recorder), bar := Recording("seen", recorder)
    Check("a recording with room for its bar: starts at once, says nothing", told = "" && NoticeOf(recorder) = "", told)
    seen := "", frames := WinGetList("ALTRun Screenshot Border ahk_pid " recorder)
    for hwnd in frames
        seen .= Hidden(hwnd)
    Check("a recording: the frame and the bar can be seen", bar && seen = "0000" && !Hidden(bar) && WaitFor(() => PixelGetColor(L - 1, T + 100) = 0xE81123), seen " " (bar ? Hidden(bar) : "") " " PixelGetColor(L - 1, T + 100)), Shot("r2-bar")
    WinGetPos(&bx, &by, &bw, &bh, bar), Check("... the bar beside the area", by >= T + 200 || by + bh <= T, by " " bh), Sleep(1000)
    ; "record" again: that one is finished and saved, no second one starts
    Run(program ' "' script '" record', , , &again), Check("... recording again ends it", WinWaitClose(bar, , 10) && WaitFor(() => !ProcessExist(again)) && !WinExist(Working)), made := LastOf("seen*"), Check("... saved", made != "" && WaitFor(() => Playable(made), 10000), made != "" ? FileGetSize(made) " bytes" : "")
    Shot("r3-saved"), ProcessClose(recorder)
    ; the whole monitor: no room beside it, the bar is kept out of the recording
    EnvSet("ALTRUN_SHOT", base "copy`nRecordFormat=mp4`nFileName=whole`nRecordKey=Ctrl+Alt+R"), Run(program ' "' script '" record', , , &recorder), WinWait("ALTRun Screenshot ahk_pid " recorder, , 10), Sleep(400), Send("{Enter}")
    Noticed("the whole monitor: says first how to stop", recorder, "press Ctrl+Alt+R or run"), Check("... not recording yet", !WinExist(Working " ahk_pid " recorder)), Shot("r4-how-to-stop"), bar := Recording("whole", recorder), Check("... gone before it starts", NoticeOf(recorder) = "", NoticeOf(recorder))
    Check("the whole monitor: the bar isn't in the recording", bar && WaitFor(() => Hidden(bar))), Sleep(1000), Run(program ' "' script '" record', , , &again), Check("... recording again ends it", bar && WinWaitClose(bar, , 20)), made := LastOf("whole*"), Check("... saved", made != "" && WaitFor(() => Playable(made), 10000)), ProcessClose(recorder)
    ; again while it says how to stop: nothing is recorded
    EnvSet("ALTRUN_SHOT", base "copy`nRecordFormat=mp4`nFileName=never"), Run(program ' "' script '" record', , , &recorder), WinWait("ALTRun Screenshot ahk_pid " recorder, , 10), Sleep(400), Send("{Enter}"), Noticed("without a hotkey: how to stop", recorder, "To stop it, run")
    Run(program ' "' script '" record', , , &again), Check("... stopped before it starts", WaitFor(() => !ProcessExist(recorder) && !ProcessExist(again)) && LastOf("never*") = "", LastOf("never*")), ProcessClose(recorder), ProcessClose(again)
    ; the bar may be in the recording: it can always be seen, nothing to say
    EnvSet("ALTRUN_SHOT", base "copy`nRecordFormat=mp4`nFileName=withbar`nRecordHideBar=0"), Run(program ' "' script '" record', , , &recorder), WinWait("ALTRun Screenshot ahk_pid " recorder, , 10), Sleep(400), Send("{Enter}"), told := ""
    WaitFor(() => ((text := NoticeOf(recorder)) != "" ? told := text : 0, WinExist(Working " ahk_pid " recorder)), 30000), bar := Recording("withbar", recorder), Check("the bar in the recording: says nothing first", told = "", told)
    Sleep(1000), Check("... the bar can be seen", bar && !Hidden(bar)), Shot("r5-bar-in-it"), Run(program ' "' script '" record', , , &again), Check("... recording again ends it", bar && WinWaitClose(bar, , 20)), made := LastOf("withbar*"), Check("... saved", made != "" && WaitFor(() => Playable(made), 10000)), ProcessClose(recorder)
    ; another screenshot while recording: the recording goes on; closed from outside: what there is can be played; a very small area
    for kind in ["mp4", "gif"] {
        EnvSet("ALTRUN_SHOT", base "copy`nRecordFormat=" kind "`nFileName=cut_" kind)
        Run(program ' "' script '" record', , , &recorder), WinWait("ALTRun Screenshot ahk_pid " recorder, , 10), Sleep(400), Drag(L - 20, T - 20, L + 380, T + 220), Click("Up"), Recording("cut_" kind, recorder), Sleep(600)
        Mode("copy"), pid := Start(), Pick(L, T, L + 199, T + 99), Check(kind ": a screenshot while recording, both work", Clipped(200, 100) && ProcessExist(recorder) && WinExist(Working " ahk_pid " recorder), Got()), ProcessClose(pid), Sleep(800)
        DetectHiddenWindows(true), WinClose("ahk_class AutoHotkey ahk_pid " recorder), DetectHiddenWindows(false), ended := !ProcessWaitClose(recorder, 5), made := LastOf("cut_" kind "*")
        Check(kind ": closed from outside, can be played", ended && made != "" && Playable(made), made != "" ? FileGetSize(made) " bytes" : ""), ProcessClose(recorder)
    }
    EnvSet("ALTRUN_SHOT", base "copy`nRecordFormat=mp4`nFileName=small"), Run(program ' "' script '" record', , , &pid), WinWait("ALTRun Screenshot ahk_pid " pid, , 10), Sleep(400), Drag(L, T, L + 29, T + 29), Click("Up")
    Check("a very small area is recorded", Recording("small", pid) != 0, Windows(pid)), Sleep(1000), DetectHiddenWindows(true), WinClose("ahk_class AutoHotkey ahk_pid " pid), DetectHiddenWindows(false), ProcessWaitClose(pid, 5), made := LastOf("small*"), Check("... and can be played", made != "" && Playable(made)), ProcessClose(pid)
    told := "", OnMessage(0x4A, tell := (w, l, *) => (told .= StrGet(NumGet(l, A_PtrSize * 2, "Ptr"), "UTF-16"), 1))
    for kind in ["mp4", "gif"] {
        told := "", EnvSet("ALTRUN_SHOT", base "copy`nRecordFormat=" kind "`nFileName=rec_{HHmmss}`nDebugLog=1`nAltRun=" A_ScriptHwnd), A_Clipboard := ""
        Run(program ' "' script '" record', , , &pid), WinWait("ALTRun Screenshot ahk_pid " pid, , 10), Sleep(400), Drag(L - 20, T - 20, L + 380, T + 220), Click("Up")
        Recording(kind, pid), Shot("r-" kind)
        Loop 30
            g.Move(200 + A_Index * 3), Sleep(100)
        WinGetPos(&bx, &by, &bw, , Working " ahk_pid " pid), MouseMove(bx + bw - Round(50 * Scale), by + Round(19 * Scale), 2), Sleep(100), Click(), found := ""
        Loop 60                                                             ; copied once the file is complete: that can take seconds on a busy computer
            if DllCall("IsClipboardFormatAvailable", "UInt", 15)
                break
            else Sleep(250)
        Sleep(500)
        Loop Files, out "\rec_*." kind
            found := A_LoopFileFullPath, size := A_LoopFileSize
        Check(kind " recorded", found != "" && size > 3000, found != "" ? size " bytes" : Windows(pid)), Check(kind " on the clipboard as a file", DllCall("IsClipboardFormatAvailable", "UInt", 15) != 0), Shot("r-" kind "-end"), ProcessClose(pid), g.Move(200), Sleep(300)
        Check(kind " in the log", RegExMatch(told, "^-ScreenshotStep`nrecording: " kind ", (30|10) fps, \d+ x \d+" (kind = "gif" ? "" : "(?:, with sound|, without sound \(nothing here plays sound yet\))") "`n-ScreenshotStep`nrecording stopped: ([\d.]+) s, (\d+) frames(?:, [\d.]+ s of sound)?`n$", &m), told)
        ; with a timer of 1000 // fps it was 21 instead of 30 at best (8 instead of 10); some room for a busy computer
        Check(kind ": about as many pictures as set", IsObject(m) && m[3] / m[2] > m[1] * 0.8, IsObject(m) ? Round(m[3] / m[2], 1) " a second, set " m[1] : "")
    }
    told := "", Mode("copy", "DebugLog=1`nAltRun=" A_ScriptHwnd), EnvSet("ALTRUN_OCR_LANG", "en-US"), WinGetClientPos(&cx, &cy, , , g.Hwnd), A_Clipboard := ""
    Run(program ' "' script '" ocr', , , &pid), WinWait("ALTRun Screenshot ahk_pid " pid, , 10), Sleep(400), Drag(cx + 20, cy + 110, cx + 450, cy + 190), Click("Up"), ok := ClipWait(25), Sleep(300)
    Check("text read", InStr(A_Clipboard, "Hello ALTRun 2026") != 0, A_Clipboard), Check("no file left or needed for it", !FileExist(A_Temp "\altrun-shot-*")), Shot("o-text"), ProcessClose(pid)
    Check("the text isn't told, only how long it is", RegExMatch(told, "^-ScreenshotStep`ntext read from \d+ x \d+: \d+ characters, \d+ ms`n$"), told), OnMessage(0x4A, tell, 0), Mode("copy")
    ; what shouldn't be seen: found by its text, and gone when the picture is read again
    note := Gui("-DPIScale", "Private note"), note.BackColor := "FFFFFF", note.SetFont("s16", "Segoe UI"), note.AddText("x20 y20 w600", "Contact: test.user@example.com"), note.AddText("x20 y70 w600", "Phone: 9123 4567   Date: 2027-01-15")
    note.Show("x100 y420 w640 h130"), WinWaitActive(note.Hwnd, , 3), Sleep(400), WinGetClientPos(&nx, &ny, , , note.Hwnd)
    ; by themselves, once as the picture is copied before they are found (it waits), once copied as soon as it is chosen
    for how in ["adjust", "copy"] {
        Mode(how, "HidePrivate=1`nAutoSave=1`nFileName=private-" how), pid := Start(), Pick(nx + 5, ny + 5, nx + 630, ny + 125)
        if (how = "adjust")
            began := A_TickCount, Press("Done"), Say("INFO copied after " (A_TickCount - began) " ms")   ; it may still be looking then; what is copied is checked below
        WaitFor(Copied, 25000), Sleep(300), dark := gray := 0
        Loop 24 {                                                           ; the line of the address: its first word is still there (dark), the address is one gray
            row := 12 + A_Index
            Loop 60
                dark += Clip(12 + A_Index, row).Color = "000000"
        }
        Loop 40
            gray += Clip(Round(110 * Scale) + A_Index * 2, Round(28 * Scale)).Color = "6E6E6E"
        ProcessClose(pid), RunRead()
        Check(how ": e-mail and phone hidden", InStr(A_Clipboard, "2027") && !InStr(A_Clipboard, "example") && !InStr(A_Clipboard, "4567"), A_Clipboard)
        Check(how ": under one gray, the word before it not", dark > 20 && gray = 40, "dark " dark ", gray " gray)
    }
    note.Destroy()
    ; the page: 100 rows of 40 pixels, each with a bar whose color tells its number; the heading (50 pixels) stays
    page := out "\page.html"
    try FileDelete(page)
    html := "<!doctype html><title>Long page</title><style>body{margin:0;font:16px Segoe UI}h1{position:sticky;top:0;height:50px;margin:0;background:#222;color:#fff;font-size:20px}div{height:40px;border-bottom:0;padding-left:40px;line-height:40px}</style><h1>Heading</h1>"
    Loop 100
        html .= '<div style="background:linear-gradient(90deg,rgb(' A_Index ',100,200) 20px,#fff 20px)">Row ' A_Index " of the page, " Format("{:X}", A_Index * 7919) "</div>"
    FileAppend(html, page, "UTF-8")
    edge := "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
    if FileExist(edge) {
        Run('"' edge '" --no-first-run --user-data-dir="' A_Temp '\edge-shot" --window-size=760,640 --window-position=100,60 --app="file:///' StrReplace(page, "\", "/") '"')
        if (web := WinWait("Long page", , 30)) {
            Sleep(4000), WinActivate(web), WinGetPos(&wx, &wy, , &wh, web), MonitorGetWorkArea(, , , , &workBottom), WinMove(, , , Min(wh, workBottom - 20 - wy), web)   ; not behind the taskbar
            Sleep(800), top := 0
            ; where the page starts: the heading's dark color down the column at 200 from the left
            Loop 160
                if (PixelGetColor(wx + 300, wy + A_Index) = "0x222222") {
                    top := wy + A_Index
                    break
                }
            left := wx
            while (PixelGetColor(left, top + Round(70 * Scale)) != "0x0164C8" && left < wx + 60)
                left++
            Say("INFO page at " left "," top), Shot("w-before"), A_Clipboard := "", began := A_TickCount
            EnvSet("ALTRUN_SHOT", base "copy`nAutoSave=1`nFileName=long page`nBusyPixels=1000000")
            Run(program ' "' script '" scroll', , , &pid), WinWait("ALTRun Screenshot ahk_pid " pid, , 10), Sleep(400), WinGetPos(, &webY, , &webH, web), Drag(left, top, left + 690, webY + webH - 12), Click("Up"), Sleep(500)
            EnvSet("ALTRUN_SHOT", base "copy"), Run(program ' "' script '"', , , &other), Sleep(1500), Check("a long screenshot isn't disturbed by another one", ProcessExist(pid) && !WinExist("ALTRun Screenshot ahk_pid " other)), ProcessClose(other), Shot("w-during")   ; it would show its notice for 2.5 s: this one may end meanwhile
            ; a big picture says that it is being copied, until it is
            copying := WaitFor(() => InStr(TextNow("ALTRun Notice ahk_pid " pid), "Copying") > 0 || Copied(), 60000) && !Copied(), copying ? Shot("w-copying") : 0
            WaitFor(Copied, 60000)
            Check("a big picture: says that it is being copied", copying), Check("gone once it is copied", WaitFor(() => !WinExist("ALTRun Notice ahk_pid " pid)))
            long := Clip(), before := 0, wrong := "", seen := 0
            Loop Round((long.H / Scale - 50) / 40) {                          ; (rows of 40 and a heading of 50 pixels at 100%)
                n := Integer("0x" SubStr(Clip(5, Round((50 + (A_Index - 1) * 40 + 20) * Scale)).Color, 1, 2)), seen++
                if (n != before + 1)
                    wrong .= before "->" n " "
                before := n
            }
            Check("the whole page, each row once", Abs(long.H - 4050 * Scale) < 12 * Scale && wrong = "" && before >= 99, long.W " x " long.H ", rows " seen ", last " before ", jumps: " wrong ", " (A_TickCount - began) " ms"), Shot("w-end"), ProcessClose(pid)
            ; its text, read in pieces: every row
            began := A_TickCount, RunRead(), missing := ""
            Loop 100
                missing .= RegExMatch(A_Clipboard, "Row " A_Index " of") ? "" : A_Index " "
            Check("the long picture's text", StrSplit(Trim(missing), " ").Length <= 3, "rows not read: " missing "; " (A_TickCount - began) " ms")   ; (a row or two may be read wrong)
            try WinClose(web)
        } else
            Say("INFO Edge didn't open")
    }
    if (package = "")                                                       ; last: it shows another desktop for a moment
        failed += RunWait('"' A_AhkPath '" /ErrorStdOut "' A_ScriptDir '\RecordLockCheck.ahk" "' out '\locked.txt"'), Say(RTrim(FileRead(out "\locked.txt"), "`n"))
}

AltrunPart() {
    app := A_Temp "\ScreenshotCheckApp", DirExist(app) && DirDelete(app, true), DirCreate(app "\Data")
    launch := '"' app '\ALTRun.exe"', loose := ""
    if (package != "")
        Loop Files, package "\*.ahk", "R"
            loose .= A_LoopFileName " "
    Check("no scripts beside ALTRun.exe", loose = "", loose)
    if (package != "")
        DirCopy(package "\Resources", app "\Resources"), FileCopy(package "\ALTRun.exe", app)
    else {
        FileCopy(A_ScriptDir "\..\..\ALTRun.ahk", app), launch := '"' A_AhkPath '" "' app '\ALTRun.ahk"'
        for folder in ["Lib", "Src", "Resources"]
            DirCopy(A_ScriptDir "\..\..\" folder, app "\" folder)
    }
    FileAppend('{"SchemaVersion": 8, "General": {"Language": "zh-CN", "LaunchAtLogin": 0, "CheckForUpdates": 0, "ShowTips": 0, "SendToMenu": 0, "StartMenuShortcut": 0}}', app "\Data\ALTRun.json", "UTF-8-RAW")
    EnvSet("ALTRUN_SHOT"), EnvSet("ALTRUN_SHOT_TEXT"), WinMinimize(g.Hwnd), Run(launch, app, , &appPid)
    ToAltrun(keys) => (SendLevel(1), Send(keys), SendLevel(0))              ; a hotkey of another script needs a level above 0
    Search(text) => (ToAltrun("!{Space}"), WinWaitActive("ahk_class AutoHotkeyGUI ahk_pid " appPid, , 5), Sleep(300), SendText(text), Sleep(1000))
    ControlOf(text, window) {                                               ; once the page is there
        Find() {
            try return ControlGetHwnd(text, window)
        }
        return WaitFor(Find, 10000)
    }
    Loop 25 {                                                               ; started when its window opens (minimized: Alt+Space would open our own window's menu)
        Sleep(1500), ToAltrun("!{Space}")
        if (ready := WinWait("ahk_class AutoHotkeyGUI ahk_pid " appPid, , 1))
            break
    }
    Check("ALTRun started", ready != 0), Send("{Esc}"), Sleep(300), g.Restore(), WinActivate(g.Hwnd), Sleep(500)
    Written(before := "") {                                                 ; files of ours in TEMP and beside the program, but for Data (the area and the tools used last)
        files := Map(), fresh := ""
        for dir in [A_Temp, app]
            Loop Files, dir "\*", "R"
                if ((dir = app || A_LoopFileName ~= "i)altrun|\.ahk$|screenshot") && !InStr(A_LoopFileFullPath, "\ScreenshotCheckApp\Data\"))
                    files[A_LoopFileFullPath] := true, fresh .= (IsObject(before) && !before.Has(A_LoopFileFullPath)) ? A_LoopFileFullPath " " : ""
        return IsObject(before) ? fresh : files
    }
    there := Written()
    A_Clipboard := "", ToAltrun("{PrintScreen}"), Check("PrintScreen, as installed", WinWait("ALTRun Screenshot", , 8) != 0, "in front: " WinGetProcessName("A") " " WinGetTitle("A")), Sleep(500)   ; not Windows' own
    Pick(L, T, L + 199, T + 99), Shot("q1-chinese"), fresh := Written(there), Send("{Enter}"), WaitPicture(), Sleep(500), fresh .= Written(there), Check("no file written for it", fresh = "", fresh), Check("copied", Clipped(200, 100, "3366CC"), Got())
    for typed in ["ss ", "jt", "jietu", "screenshot"]
        Search(typed), Shot("q2-" (typed = "ss " ? "keyword" : typed)), Send("{Esc}"), Sleep(150), Send("{Esc}"), Sleep(300)
    Search("ss "), Send("{Enter}"), Check("the first command of the keyword", WinWait("ALTRun Screenshot", , 8) != 0), Sleep(300), Send("{Esc}")
    Run(launch " -Preferences Screenshot", app), prefs := WinWait("ALTRun 偏好设置 ahk_pid " appPid, , 10), Sleep(1500), Shot("q3-preferences"), WinGetPos(, &top, , , prefs), Check("the preferences page, its title bar on the screen", prefs != 0 && top >= 0, top)
    ProcessClose(appPid), ProcessWaitClose(appPid, 3)
    ; in English, with a custom command on PrintScreen: that one has the key; when it is deleted, the screenshot has it back at once
    FileDelete(app "\Data\ALTRun.json"), FileAppend('{"SchemaVersion": 8, "General": {"Language": "en", "LaunchAtLogin": 0, "CheckForUpdates": 0, "ShowTips": 0, "SendToMenu": 0, "StartMenuShortcut": 0}, "CustomCommands": [{"Id": "old00001", "Title": "Old capture", "Type": "File", "Target": "winver.exe"}], "Hotkeys": [{"Key": "PrintScreen", "Action": "custom:old00001"}]}', app "\Data\ALTRun.json", "UTF-8-RAW")
    WinMinimize(g.Hwnd), Run(launch, app, , &appPid)
    Loop 25 {
        Sleep(1500), ToAltrun("!{Space}")
        if (ready := WinWait("ahk_class AutoHotkeyGUI ahk_pid " appPid, , 1))
            break
    }
    Send("{Esc}"), Sleep(300), g.Restore(), WinActivate(g.Hwnd), Sleep(500), ToAltrun("{PrintScreen}"), other := WinWait("ahk_exe winver.exe", , 8)
    Check("a custom command on PrintScreen comes first", other && !WinExist("ALTRun Screenshot"))
    if other
        WinClose(other)
    Sleep(500), WinActivate(g.Hwnd)
    Search("old capture"), Shot("q4-custom"), Send("^{Del}"), asked := WinWait("ahk_class #32770 ahk_pid " appPid, , 5), Sleep(300), Shot("q5-delete")
    if asked
        PostMessage(0x111, 6, 0, asked), WinWaitClose(asked, , 3)           ; WM_COMMAND, IDYES: a click can be lost when the box has just come up
    Sleep(1200), Send("{Esc}"), Sleep(200), Send("{Esc}"), Sleep(300), WinActivate(g.Hwnd), Sleep(300)
    ToAltrun("{PrintScreen}"), Check("deleted: PrintScreen takes a screenshot again", WinWait("ALTRun Screenshot", , 8) != 0, "in front: " WinGetProcessName("A")), Sleep(300), Send("{Esc}")
    ; two pinned pictures hidden with ALTRun: Enter in the list shows the last one; "Close All Pinned Pictures" closes a hidden one too
    Seen(hwnd) => DllCall("IsWindowVisible", "Ptr", hwnd) != 0
    pinned := []
    for text in ["A pinned text", "Another pinned text, a longer one"]
        A_Clipboard := text, MouseMove(300 * A_Index, 300, 2), Run(program ' "' script '" clip', , , &pinPid), pinned.Push(WinWait("ALTRun Pinned Picture ahk_pid " pinPid, , 8))
    for each in pinned
        pin := each, WinActivate(pin), WinWaitActive(pin, , 3), Search("hide window"), Send("{Enter}"), Check("pinned picture " A_Index " hidden", WaitFor(() => !Seen(pin), 3000)), Sleep(1500)
    Search("w hidden"), Shot("q7-hidden-pins"), Send("{Enter}"), Check("... Enter in the list shows the last one", WaitFor(() => Seen(pinned[2]), 3000) && !Seen(pinned[1]))
    Run(program ' "' script '" unpin'), Check("... all closed, the hidden one too", WaitFor(() => !DllCall("IsWindow", "Ptr", pinned[1]) && !DllCall("IsWindow", "Ptr", pinned[2]), 8000)), WinActivate(g.Hwnd), Sleep(300)
    Run(launch " -Preferences Screenshot", app), prefs := WinWait("ALTRun Preferences ahk_pid " appPid, , 10), ControlOf("Delay", prefs), Sleep(500), Shot("q6-preferences-en"), WinGetPos(, &top, , &high, ControlGetHwnd("OK", prefs)), MonitorGetWorkArea(, , , , &bottom), Check("the preferences page in English, its buttons above the taskbar", prefs != 0 && top + high <= bottom, top + high " of " bottom)
    ; what a setting does is on the page, also for a screen reader; the folder: its whole path beside it, only while the mouse is on it or its name
    Rest(hwnd) => (WinGetPos(&bx, &by, &bw, &bh, hwnd), MouseMove(bx + 30, by + bh // 2, 3), Sleep(50), MouseMove(bx + 33, by + bh // 2, 2), WinWait("ALTRun Info ahk_pid " appPid, , 2))
    Tip() => TextOf("ALTRun Info ahk_pid " appPid)
    WinActivate(prefs), WinWaitActive(prefs, , 3), TabTo(n) => (ControlChooseIndex(n, "SysTabControl321", prefs), Sleep(300)), names := Map(), nameBox := 0
    for hwnd in WinGetControlsHwnd(prefs)
        names[ControlGetText(hwnd)] := hwnd, nameBox := (ControlGetText(hwnd) = "Screenshot_{yyyyMMdd}_{HHmmss}") ? hwnd : nameBox
    folder := names["%USERPROFILE%\Pictures\Screenshots"], folder := (WinGetClass(folder) = "Edit") ? DllCall("GetParent", "Ptr", folder, "Ptr") : folder, Path() => InStr(Tip(), ":\") && InStr(Tip(), "\Pictures\Screenshots")
    WinGetPos(&wx, &wy, &ww, , prefs), TabTo(2), Rest(names["Folder"]), Check("the mouse on Folder: the whole path", WaitFor(Path, 3000), Tip()), WinGetPos(&tx, &ty, , , "ALTRun Info"), WinGetPos(&bx, &by, , , folder), Shot("t1-folder")
    Check("... below it, lined up with the box", ty > by && tx = bx, tx " " ty " " bx), Check("... the window keeps the focus", WinActive(prefs) != 0), TabTo(1), Check("another tab: gone", WaitFor(() => Tip() = "", 3000), Tip()), TabTo(2)
    MouseMove(wx + 40, by, 2), Sleep(200), Rest(folder), Check("the mouse on the box: the same", WaitFor(Path, 3000), Tip()), Click(), Sleep(300), Send("{F4}"), Check("not over the open list", WaitFor(() => Tip() = "", 3000), Tip()), Shot("t3-list"), Send("{F4}"), Sleep(300)
    MouseMove(wx + 40, by, 2), Sleep(200), Rest(folder), Send("{End}x"), Check("typing with the mouse on the box: the new path", WaitFor(() => InStr(Tip(), "\Screenshotsx"), 3000), Tip()), Shot("t4-typing")
    MouseMove(wx + 40, by, 2), Check("... the mouse away: gone, though the box has the focus", WinWaitClose("ALTRun Info", , 2) != 0), Send("{Tab}"), Sleep(700), Check("Tab: nothing", Tip() = "", Tip())
    Rest(nameBox), Sleep(700), Check("the mouse on another setting: nothing, its description is on the page", Tip() = "", Tip()), MouseMove(wx + 40, by, 2)
    DllCall("LoadLibrary", "Str", "oleacc.dll", "Ptr"), iid := Buffer(16), DllCall("ole32\CLSIDFromString", "Str", "{618736E0-3C3D-11CF-810C-00AA00389B71}", "Ptr", iid), found := ""   ; (loaded for good: its object is used after the call); IAccessible
    if !DllCall("oleacc\AccessibleObjectFromWindow", "Ptr", names["Cover e-mail addresses and phone numbers"], "UInt", 0xFFFFFFFC, "Ptr", iid, "Ptr*", &pacc := 0)
        try acc := ComValue(9, pacc), found := acc.accDescription(0)
    Check("a screen reader says the description with the box", InStr(found, "It can miss some"), found)
    ; recording a hotkey: how to, below the box; a key that needs Ctrl; a click on an empty part ends it
    ; back to the first tab, by its header and with the keyboard: the hotkey box there doesn't start recording
    keyBox := names["PrintScreen"], tabs := ControlGetHwnd("SysTabControl321", prefs), Still() => (Sleep(700), Tip() = "" && ControlGetText(keyBox) = "PrintScreen" && ControlGetFocus(prefs) != keyBox)
    TabTo(2), ControlFocus(nameBox), Sleep(200), WinGetPos(&bx, &by, , , tabs), MouseMove(bx + Round(25 * A_ScreenDPI / 96), by + Round(10 * A_ScreenDPI / 96), 2), Click(), Check("a click on a tab: nothing records", WaitFor(() => ControlGetIndex(tabs) = 1, 3000) && Still(), Tip()), Shot("q8-capture-tab")
    ControlFocus(names["ss"]), Sleep(200), Send("^{PgDn}"), moved := WaitFor(() => ControlGetIndex(tabs) = 2, 3000), Send("^{PgUp}"), Check("Ctrl+Page Down and Up: the same", moved && WaitFor(() => ControlGetIndex(tabs) = 1, 3000) && Still(), Tip())
    WinGetPos(&bx, &by, &bw, &bh, keyBox)
    MouseMove(bx + 40, by + bh // 2, 2), Click(), Sleep(700), Check("recording: how to", WaitFor(() => InStr(Tip(), "Press a shortcut") && InStr(Tip(), "no hotkey"), 3000), Tip()), Shot("t6-recording")
    Send("a"), Sleep(300), Check("... a key that needs Ctrl", WaitFor(() => InStr(Tip(), "A needs Ctrl, Alt or Win") && ControlGetFocus(prefs) = keyBox, 3000), Tip()), Shot("t7-needs")
    MouseMove(wx + ww // 2, top - 20, 2), Sleep(500), Check("... the mouse away: how to record stays", WaitFor(() => InStr(Tip(), "A needs"), 3000), Tip())
    Click(), Sleep(400), Check("... a click on an empty part: ended, the old hotkey stays", WaitFor(() => Tip() = "" && ControlGetText(keyBox) = "PrintScreen" && ControlGetFocus(prefs) != keyBox, 3000), ControlGetText(keyBox) " " Tip())
    WinGetPos(&bx, &by, &bw, &bh, keyBox), MouseMove(bx + 40, by + bh // 2, 2), Click(), Sleep(400), Check("... it records again", WaitFor(() => InStr(Tip(), "Press a shortcut"), 3000), Tip()), Send("{Esc}"), Sleep(300), Check("... Esc: ended, Preferences still open", ControlGetText(keyBox) = "PrintScreen" && WinExist(prefs))
    ; a pinned picture that lets clicks through: the box is ticked, unticking it gives the picture back
    WinActivate(g.Hwnd), Sleep(300), ToAltrun("{PrintScreen}"), WinWait("ALTRun Screenshot", , 8), Sleep(500), Pick(L, T, L + 199, T + 99), Press("Pin"), pin := WinWait("ALTRun Pinned Picture", , 5)
    PostMessage(DllCall("RegisterWindowMessageW", "Str", "ALTRun.Pin", "UInt"), 3, 0, , pin), Check("a pin lets clicks through", pin && WaitFor(() => WinGetExStyle(pin) & 0x20))
    PostMessage(0x10, 0, 0, , prefs), asked := WinWait("ahk_class #32770 ahk_pid " appPid, , 5), Check("closing asks about the folder that was changed", asked != 0)   ; WM_CLOSE
    if asked
        Sleep(300), PostMessage(0x111, 6, 0, asked)                         ; IDYES: thrown away
    WinWaitClose(prefs, , 5), Run(launch " -Preferences Screenshot:4", app), prefs := WinWait("ALTRun Preferences", , 10), box := ControlOf("Let clicks go through to the window below", prefs), Sleep(500)
    Check("the box is ticked then", ControlGetChecked(box)), WinActivate(prefs), Sleep(200), SendMessage(0xF5, 0, 0, box), Check("unticked", WaitFor(() => !ControlGetChecked(box))), PostMessage(0xF5, 0, 0, ControlGetHwnd("Apply", prefs))   ; BM_CLICK
    WinWaitClose(prefs, , 10), Check("Apply: the pin can be clicked again", WinExist(pin) && WaitFor(() => !(WinGetExStyle(pin) & 0x20), 10000)), WinClose(pin)
    prefs := WinWait("ALTRun Preferences", , 15), Check("... Preferences is back at the same tab", prefs && ControlOf("Let clicks go through to the window below", prefs) && WaitFor(() => ControlGetIndex("SysTabControl321", prefs) = 4, 5000)), Shot("q9-applied"), PostMessage(0x10, 0, 0, , prefs), WinWaitClose(prefs, , 5)
    ; the same window elsewhere: the data folder, the finder tool (gone when a drag begins)
    Info() => TextOf("ALTRun Info")
    Over(hwnd) => (WinGetPos(&bx, &by, &bw, &bh, hwnd), MouseMove(bx + 10, by + bh // 2, 3), Sleep(50), MouseMove(bx + 13, by + bh // 2, 2), WinWait("ALTRun Info", , 2))
    Run(launch " -Preferences Hotkeys", app), prefs := WinWait("ALTRun Preferences", , 10), ControlOf("Other hotkeys", prefs), Sleep(500), WinActivate(prefs), Shot("t0-hotkeys")   ; its lowest list ends level with the page list
    Run(launch " -Preferences Advanced", app), prefs := WinWait("ALTRun Preferences", , 10), folder := ControlOf("Data folder", prefs), Sleep(500), WinActivate(prefs), Over(folder), Check("the data folder: its whole path", WaitFor(() => InStr(Info(), "\ScreenshotCheckApp\Data"), 3000), Info()), Shot("t8-folder")
    PostMessage(0x10, 0, 0, , prefs), WinWaitClose(prefs, , 5), WinActivate(g.Hwnd), Sleep(300), ToAltrun("!{Space}"), Sleep(900), SendText("window info"), Sleep(1200), Send("{Enter}"), window := WinWait("Window Info", , 8), Sleep(800), WinActivate(window)
    WinGetPos(&wx, &wy, , , window), WinGetClientPos(&cx, &cy, , , window), MouseMove(cx + Round(28 * A_ScreenDPI / 96), cy + Round(26 * A_ScreenDPI / 96), 3), Sleep(50), MouseMove(cx + Round(30 * A_ScreenDPI / 96), cy + Round(28 * A_ScreenDPI / 96), 2), WinWait("ALTRun Info", , 2)
    Check("the finder tool: how to use it", WaitFor(() => InStr(Info(), "Finder tool") && InStr(Info(), "Drag over a window"), 3000), Info()), Shot("t9-finder"), Click("Down"), Check("... gone while dragging", WaitFor(() => Info() = "", 3000), Info()), Send("{Esc}"), Sleep(200), Click("Up"), WinClose(window)
    DetectHiddenWindows(true), SetTitleMatchMode(1)
    for hwnd in WinGetList(app "\ALTRun ahk_class AutoHotkey")              ; Apply restarted ALTRun: another process
        try ProcessClose(WinGetPID(hwnd))
    DetectHiddenWindows(false), SetTitleMatchMode(3)
}
