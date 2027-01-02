; @altrun.title          Volume Wheel
; @altrun.keyword        volwheel
; @altrun.mode           window
; @altrun.description    Wheel at the chosen screen edge changes the volume, with Ctrl the brightness
; @altrun.description_zh 在选定的屏幕边缘滚动滚轮调音量, 按住 Ctrl 调亮度
; @altrun.network        none
; @altrun.version        2027.01.02
; @altrun.author         yanxinwu946
;
; volwheel runs it once, volwheel again (or Stop in the tray) ends it.
; Only within Edge pixels of Sides is the wheel taken; elsewhere it passes on.
; Edge, Sides, Steps and BrightnessSteps below are the settings.
#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; no "already running" prompt
DetectHiddenWindows true                                                    ; the running instance is a hidden window of this title
CoordMode "Mouse", "Screen"                                                 ; the monitor, not the active window
CoordMode "ToolTip", "Screen"

; --- settings --------------------------------------------------------------
Edge := 4                                                                   ; pixels at the edge that count
Sides := "top"                                                              ; "top", "bottom" or "both"
Steps := 1                                                                  ; volume steps per notch (1 = 2%)
BrightnessSteps := 5                                                        ; percent per notch with Ctrl
; ---------------------------------------------------------------------------

Chinese := RegExMatch(A_Language, "i)^(0804|0404|0C04|1004|1404)$") > 0

if (A_Args.Length && A_Args[1] = "--check")                                 ; self-test
    ExitApp(VolumeWheel.SelfTest(Edge, Sides, BrightnessSteps))

if (hwnd := WinExist("ALTRun Volume Wheel")) {                              ; already running: stop it
    PostMessage(0x0010, 0, 0, , "ahk_id " hwnd)                             ; WM_CLOSE
    ExitApp
}

GuiObj := Gui("+LastFound +ToolWindow -Caption", "ALTRun Volume Wheel")
GuiObj.OnEvent("Close", (*) => ExitApp())
GuiObj.Show("Hide")                                                         ; so the next run finds this one
TraySetToolTip(Chinese ? "滚轮调音量: 指针在设置的屏幕边缘时滚动, 按住 Ctrl 调亮度" : "Volume Wheel: wheel at the chosen edge, Ctrl for brightness")
A_TrayMenu.Delete()
A_TrayMenu.Add(Chinese ? "停止 (滚轮调音量)" : "Stop (Volume Wheel)", (*) => ExitApp())
A_TrayMenu.Add()
A_TrayMenu.Add(Chinese ? "退出" : "Exit", (*) => ExitApp())

; wildcard, so a held modifier still delivers the notch
#HotIf VolumeWheel.EdgeHit(Sides, Edge)
*WheelUp::VolumeWheel.Wheel(Steps, BrightnessSteps)
*WheelDown::VolumeWheel.Wheel(-Steps, -BrightnessSteps)
#HotIf

class VolumeWheel {

    ; screen coordinates, whatever CoordMode a fresh thread starts with
    static Pointer() {
        point := Buffer(8, 0)
        DllCall("GetCursorPos", "ptr", point)
        return {X: NumGet(point, 0, "int"), Y: NumGet(point, 4, "int")}
    }

    ; is the point in the edge pixels of the monitor it is on
    static EdgeHit(sides, edge, x := unset, y := unset) {
        wantsTop := (sides = "top" || sides = "both")
        wantsBottom := (sides = "bottom" || sides = "both")
        if !wantsTop && !wantsBottom
            return false
        if !(IsSet(x) && IsSet(y)) {
            pointer := VolumeWheel.Pointer()
            x := pointer.X, y := pointer.Y
        }
        Loop MonitorGetCount() {
            MonitorGet(A_Index, &left, &top, &right, &bottom)               ; the whole screen, the taskbar included
            if (x >= left && x < right && y >= top && y < bottom)
                return (wantsTop && y - top < edge) || (wantsBottom && bottom - y <= edge)
        }
        return false
    }

    ; volume, or the brightness with Ctrl held
    static Wheel(volumeSteps, brightnessSteps) {
        if GetKeyState("Ctrl", "P") || GetKeyState("Ctrl")
            VolumeWheel.Brightness(brightnessSteps)
        else
            VolumeWheel.Volume(volumeSteps)
    }

    static Volume(steps) {
        Loop Abs(steps)
            Send(steps > 0 ? "{Volume_Up}" : "{Volume_Down}")
    }

    ; one notch, kept inside the range
    static Brightness(steps) {
        if !IsObject(level := VolumeWheel.Levels())
            return VolumeWheel._NoBrightness()
        step := Max(1, Round((level.Max - level.Min) * Abs(steps) / 100))
        target := (steps > 0) ? Min(level.Now + step, level.Max) : Max(level.Now - step, level.Min)
        if !VolumeWheel._Set(level, target)
            return VolumeWheel._NoBrightness()
        VolumeWheel.Tip(Round((target - level.Min) / (level.Max - level.Min) * 100) "%")
    }

    ; DDC/CI where the monitor answers, else the laptop panel's WMI value
    static Levels() {
        pointer := VolumeWheel.Pointer()
        if IsObject(ddc := VolumeWheel._Ddc(pointer.X, pointer.Y))
            return ddc
        try {
            service := ComObjGet("winmgmts:root\wmi")
            if IsObject(item := service.ExecQuery("SELECT * FROM WmiMonitorBrightness").ItemIndex(0))
                return {Kind: "wmi", Now: item.CurrentBrightness, Min: 0, Max: 100, Service: service}
        }
        return ""
    }

    ; "" when the monitor under the point doesn't answer
    static _Ddc(x, y) {
        point := Buffer(8, 0)
        NumPut("int", x, point, 0), NumPut("int", y, point, 4)
        hMonitor := DllCall("MonitorFromPoint", "ptr", point, "uint", 2, "ptr")   ; 2 = nearest
        count := 0
        if !hMonitor || !DllCall("dxva2\GetNumberOfPhysicalMonitorsFromHMONITOR", "ptr", hMonitor, "uint*", &count) || !count
            return ""
        monitors := Buffer(264 * count, 0)                                  ; PHYSICAL_MONITOR: a handle and a name
        if !DllCall("dxva2\GetPhysicalMonitorsFromHMONITOR", "ptr", hMonitor, "uint", count, "ptr", monitors)
            return ""
        handle := NumGet(monitors, 0, "ptr")
        min := 0, now := 0, max := 0
        ok := DllCall("dxva2\GetMonitorBrightness", "ptr", handle, "uint*", &min, "uint*", &now, "uint*", &max)
        DllCall("dxva2\DestroyPhysicalMonitors", "uint", count, "ptr", monitors)
        return (ok && max > min) ? {Kind: "ddc", Now: now, Min: min, Max: max, X: x, Y: y} : ""
    }

    static _Set(level, target) {
        if (level.Kind = "ddc") {
            point := Buffer(8, 0)
            NumPut("int", level.X, point, 0), NumPut("int", level.Y, point, 4)
            hMonitor := DllCall("MonitorFromPoint", "ptr", point, "uint", 2, "ptr")
            count := 0
            if !hMonitor || !DllCall("dxva2\GetNumberOfPhysicalMonitorsFromHMONITOR", "ptr", hMonitor, "uint*", &count) || !count
                return false
            monitors := Buffer(264 * count, 0)
            if !DllCall("dxva2\GetPhysicalMonitorsFromHMONITOR", "ptr", hMonitor, "uint", count, "ptr", monitors)
                return false
            ok := DllCall("dxva2\SetMonitorBrightness", "ptr", NumGet(monitors, 0, "ptr"), "uint", target)
            DllCall("dxva2\DestroyPhysicalMonitors", "uint", count, "ptr", monitors)
            return ok
        }
        try {
            level.Service.ExecQuery("SELECT * FROM WmiMonitorBrightnessMethods").ItemIndex(0).WmiSetBrightness(0, target)
            return true
        }
        return false
    }

    static _NoBrightness() => VolumeWheel.Tip(Chinese ? "这个屏幕不能调亮度" : "This screen can't be dimmed")

    ; no native bar for the brightness, so a tip near the pointer
    static Tip(text) {
        pointer := VolumeWheel.Pointer()
        CoordMode("ToolTip", "Screen")                                       ; a fresh thread starts with the default
        ToolTip(text, pointer.X, pointer.Y + 24, 1)
        SetTimer(() => ToolTip("", , , 1), -900)
    }

    ; edge cases, then a volume step and a brightness step, each put back
    static SelfTest(edge, sides, brightnessSteps) {
        failed := 0
        MonitorGet(1, &left, &top, &right, &bottom)
        midX := left + (right - left) // 2, midY := top + (bottom - top) // 2
        cases := []
        cases.Push(["top edge, top only", VolumeWheel.EdgeHit("top", edge, midX, top), 1])
        cases.Push(["top edge, last pixel", VolumeWheel.EdgeHit("top", edge, midX, top + edge - 1), 1])
        cases.Push(["below the top edge", VolumeWheel.EdgeHit("top", edge, midX, top + edge), 0])
        cases.Push(["top edge, bottom only", VolumeWheel.EdgeHit("bottom", edge, midX, top), 0])
        cases.Push(["the middle", VolumeWheel.EdgeHit("both", edge, midX, midY), 0])
        cases.Push(["bottom edge, bottom only", VolumeWheel.EdgeHit("bottom", edge, midX, bottom - 1), 1])
        cases.Push(["bottom edge, last pixel", VolumeWheel.EdgeHit("bottom", edge, midX, bottom - edge), 1])
        cases.Push(["above the bottom edge", VolumeWheel.EdgeHit("bottom", edge, midX, bottom - edge - 1), 0])
        cases.Push(["bottom edge, top only", VolumeWheel.EdgeHit("top", edge, midX, bottom - 1), 0])
        cases.Push(["both, top", VolumeWheel.EdgeHit("both", edge, midX, top), 1])
        cases.Push(["both, bottom", VolumeWheel.EdgeHit("both", edge, midX, bottom - 1), 1])
        cases.Push(["outside every monitor", VolumeWheel.EdgeHit("both", edge, left - 50, top), 0])
        cases.Push(["the setting is understood: " sides, InStr("top bottom both", sides) > 0, 1])
        for pair in cases {
            good := (pair[2] + 0) = pair[3]
            FileAppend((good ? "ok " : "FAIL ") pair[1] " = " pair[2] "`n", "*")
            if !good
                failed += 1
        }
        before := Round(SoundGetVolume())
        VolumeWheel.Volume(1)
        Sleep(200)
        after := Round(SoundGetVolume())
        good := (after = Min(before + 2, 100))
        FileAppend((good ? "ok " : "FAIL ") "a volume step up: " before " -> " after "`n", "*")
        if !good
            failed += 1
        VolumeWheel.Volume(-1)
        Sleep(200)
        back := Round(SoundGetVolume())
        good := (back = before)
        FileAppend((good ? "ok " : "FAIL ") "a volume step back: " after " -> " back "`n", "*")
        if !good
            failed += 1
        ; reported, not required: a screen may take no brightness, and it is put back
        if !IsObject(level := VolumeWheel.Levels())
            FileAppend("note this screen takes no brightness`n", "*")
        else {
            FileAppend("note brightness " level.Now " of " level.Min "-" level.Max " (" level.Kind ")`n", "*")
            VolumeWheel.Brightness(brightnessSteps)
            Sleep(500)
            up := VolumeWheel.Levels()
            good := IsObject(up) && (up.Now != level.Now)
            FileAppend((good ? "ok " : "FAIL ") "a brightness step up: " level.Now " -> " (IsObject(up) ? up.Now : "?") "`n", "*")
            if !good
                failed += 1
            VolumeWheel.Brightness(-brightnessSteps)
            Sleep(500)
            back := VolumeWheel.Levels()
            good := IsObject(back) && (back.Now = level.Now)
            FileAppend((good ? "ok " : "FAIL ") "a brightness step back: " (IsObject(back) ? back.Now : "?") "`n", "*")
            if !good
                failed += 1
        }
        FileAppend((failed ? failed " failed" : "all passed") "`n", "*")
        return failed
    }
}
