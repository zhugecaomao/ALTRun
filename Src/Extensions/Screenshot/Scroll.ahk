;===============================================================================
; Scroll.ahk - a long picture of something that scrolls (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Turns the wheel over the area, takes it again and again and puts the new rows below. How far it moved is found by the rows
; themselves (a checksum of each): rows seen only a few times vote for the distance. Rows that don't move (a heading or a status bar that
; stays) are left out at the top and kept once at the bottom. Ends when nothing moves any more, at Settings.ScrollMax rows, with Stop / Esc, or when the PC is locked.
;===============================================================================
class Scroll {
    static Title := "ALTRun Screenshot Scrolling"                          ; of its bar
    static Area := "", Strips := [], Height := 0, Stopped := false, Why := "", Edge := 24, Side := 8   ; columns not compared: at the right (a scroll bar moves otherwise) and at the left (a window's round corner)

    static Begin(area) {
        Scroll.Area := area := Scroll.WithoutFrame(area), Scroll.Border := Border(area), quit := (id) => (Scroll.Stopped := (id = "Cancel") ? "Cancel" : "Stop")
        Hotkey("Esc", (*) => Scroll.Stopped := "Stop", "On")
        Scroll.Bar := Toolbar(["|", "Stop", "Cancel"], 0, quit, Words.Get("Scrolling", 0, ""), Scroll.Title), Border.NotSeen(Scroll.Bar.Hwnd)
        Scroll.Place(), Sleep(150), Scroll.Run()
        Hotkey("Esc", "Off"), Scroll.Bar.Close(), Scroll.Border.Close(), Clip.Step("long screenshot: " area.W " x " Scroll.Height ", " Scroll.Strips.Length " parts, " Scroll.Why)
        if (Scroll.Stopped = "Cancel")
            ExitApp()
        Screenshot.ShowCopying({W: area.W, H: Scroll.Height}, area)         ; now: joining and saving by itself take their time too
        Screenshot.Shot := Scroll.Joined(), Scroll.Strips := [], Screenshot.Out := Screenshot.Bordered(Screenshot.Shot)
        Screenshot.AutoSave()
        copied := Screenshot.Copy(Screenshot.Out), Screenshot.ShowSaved(), Screenshot.Finished(copied)
    }
    static Place() => (Scroll.Bar.Place(Scroll.Area, Screenshot.MonitorAt(Scroll.Area.X + Scroll.Area.W - 1, Scroll.Area.Y + Scroll.Area.H - 1, true)), Border.KeepOut(Scroll.Bar.Hwnd, Scroll.Area))

    ; An area that goes to the edge of its window, less the window's frame: that thin line lets what is behind it through and doesn't scroll
    static WithoutFrame(area) {
        window := Screenshot.WindowAt(area.X + area.W // 2, area.Y + area.H // 2), n := Ceil(Screenshot.MonitorAt(area.X, area.Y).Scale)
        if (!IsObject(window) || area.W < 50 || area.H < 50)
            return area
        left := area.X + (area.X = window.X ? n : 0), right := area.X + area.W, right -= (right = window.X + window.W) ? n : 0
        bottom := area.Y + area.H, bottom -= (bottom = window.Y + window.H) ? n : 0
        return {X: left, Y: area.Y, W: right - left, H: bottom - area.Y}
    }

    static Take() {
        area := Scroll.Area, p := Picture(area.W, area.H).CopyScreen(area.X, area.Y), DllCall("GdiFlush"), p.Rows := Scroll.Sums(p)
        return p
    }
    static Sums(p) {
        skip := Min(Round(Scroll.Side * Marks.Scale), p.W // 8), rows := [], rows.Length := p.H
        length := (Max(p.W - Round(Scroll.Edge * Marks.Scale), p.W // 2) - skip) * 4, bits := p.Bits + skip * 4, line := p.W * 4
        Loop p.H
            rows[A_Index] := DllCall("ntdll\RtlComputeCrc32", "UInt", 0, "Ptr", bits + (A_Index - 1) * line, "UInt", length, "UInt")
        return rows
    }
    static Same(a, b) {
        for sum in a.Rows
            if (sum != b.Rows[A_Index])
                return false
        return true
    }

    ; The area once it has stopped moving (smooth scrolling), at most 1.2 s
    static Settled(before) {
        Sleep(60), last := Scroll.Take(), start := A_TickCount, moved := !Scroll.Same(before, last)
        while (A_TickCount - start < 1200) {
            Sleep(moved ? 50 : 80), now := Scroll.Take()
            if (Scroll.Same(last, now) && (moved || A_TickCount - start > 400))
                return now
            moved := moved || !Scroll.Same(before, now), last := now
        }
        return last
    }

    ; The area when it has been the same twice in a row, at most 1.5 s: the overlay may still be going from the screen
    static Still() {
        try DllCall("dwmapi\DwmFlush")
        last := Scroll.Take(), start := A_TickCount
        while (A_TickCount - start < 1500) {
            Sleep(60), now := Scroll.Take()
            if Scroll.Same(last, now)
                return now
            last := now
        }
        return last
    }
    static Wheel(notches) => (MouseMove(Scroll.Area.X + Scroll.Area.W // 2, Scroll.Area.Y + Scroll.Area.H // 2, 0), Click((notches > 0 ? "WheelDown " : "WheelUp ") Abs(notches)))
    static StartWith(shot) => (Scroll.Strips := [{Shot: shot, Y: 0, H: shot.H}], Scroll.Height := shot.H)

    static Run() {
        area := Scroll.Area, last := Scroll.Still(), Scroll.StartWith(last), notches := 1, still := lost := 0, unseen := false
        MouseGetPos(&mouseX, &mouseY)
        while (!Scroll.Stopped && Scroll.Height < Settings.Get("ScrollMax")) {
            Scroll.Wheel(notches)
            try now := Scroll.Settled(last)
            catch OSError {                                                 ; the PC is locked, or UAC asks: what there is
                unseen := true
                break
            }
            if Scroll.Same(last, now) {                                     ; the end, or a program that is slow to answer
                if (++still >= 3)
                    break
                continue
            }
            if !IsObject(move := Scroll.Moved(last.Rows, now.Rows)) {       ; it can't tell how far: back, and less at a time; a few times, then what there is
                if (++lost >= 4)
                    break
                Scroll.Wheel(-notches), notches := 1
                try back := Scroll.Settled(now)
                catch OSError {
                    unseen := true
                    break
                }
                if (Scroll.Strips.Length = 1)                               ; the first picture may be the one that is wrong
                    last := back, Scroll.StartWith(last)
                continue
            }
            still := lost := 0, Scroll.Append(now, move), last := now
            Scroll.Bar.Label := Words.Get("Scrolling", Scroll.Height), Scroll.Place()
            notches := Min(Max(Floor(area.H * 0.55 / (move.By / notches)), 1), 10)
        }
        Scroll.Why := (Scroll.Stopped = "Cancel") ? "cancelled" : Scroll.Stopped ? "stopped by the user" : unseen ? "the screen was gone (locked or UAC)" : (still >= 3) ? "nothing moved any more" : (lost >= 4) ? "it couldn't tell how far it moved" : "as long as it may get"
        MouseMove(mouseX, mouseY, 0)
    }

    ; Pure function: rows before and after -> {By: how far it moved up, Bottom: rows at the bottom that stayed}, "" when it didn't or it can't tell
    static Moved(before, after) {
        n := before.Length, top := 0, bottom := 0
        while (top < n && before[top + 1] = after[top + 1])
            top++
        if (top = n)
            return ""
        while (before[n - bottom] = after[n - bottom])
            bottom++
        places := Map(), votes := Map()
        Loop n - top - bottom
            i := top + A_Index, sum := before[i], places.Has(sum) ? places[sum].Push(i) : places[sum] := [i]
        Loop n - top - bottom {
            i := top + A_Index
            if (places.Has(after[i]) && places[after[i]].Length <= 4)
                for place in places[after[i]]
                    if (place > i)
                        votes[place - i] := votes.Get(place - i, 0) + 1
        }
        best := 0, by := 0
        for distance, count in votes
            if (count > best)
                best := count, by := distance
        if !by
            return ""
        rows := n - top - bottom - by, same := 0                            ; the rows both have: nearly all must be the same (a blinking caret, a picture that moves)
        Loop rows
            same += before[top + A_Index + by] = after[top + A_Index]
        return (rows > 0 && same >= rows * 0.8) ? {By: by, Bottom: bottom} : ""
    }

    ; The rows that stayed at the bottom come off, then the new ones and those again
    static Append(shot, move) {
        cut := move.Bottom
        while (cut > 0 && Scroll.Strips.Length) {
            strip := Scroll.Strips[Scroll.Strips.Length], less := Min(cut, strip.H), strip.H -= less, cut -= less, Scroll.Height -= less
            if !strip.H
                Scroll.Strips.Pop()
        }
        rows := move.By + move.Bottom, part := Picture(shot.W, rows).Copy(shot.Dc, 0, shot.H - rows)   ; only what is needed is kept
        Scroll.Strips.Push({Shot: part, Y: 0, H: rows}), Scroll.Height += rows
    }

    static Joined() {
        long := Picture(Scroll.Area.W, Scroll.Height), y := 0
        for strip in Scroll.Strips
            long.Copy(strip.Shot.Dc, 0, strip.Y, 0, y, long.W, strip.H), y += strip.H
        return long
    }
}

; Thin lines around an area that is being scrolled or recorded: four windows, outside it, so they aren't in the pictures
class Border {
    __New(area, color := 0xE81123, n := 2) {
        this.Lines := []
        for line in [[area.X - n, area.Y - n, area.W + 2 * n, n], [area.X - n, area.Y + area.H, area.W + 2 * n, n], [area.X - n, area.Y, n, area.H], [area.X + area.W, area.Y, n, area.H]] {
            g := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale +E0x08000020", "ALTRun Screenshot Border"), g.BackColor := Format("{:06X}", color)
            DllCall("SetWindowPos", "Ptr", g.Hwnd, "Ptr", -1, "Int", line[1], "Int", line[2], "Int", line[3], "Int", line[4], "UInt", 0x50)
            this.Lines.Push(g)
        }
    }
    static NotSeen(hwnd, hide := true) => DllCall("SetWindowDisplayAffinity", "Ptr", hwnd, "UInt", hide ? 0x11 : 0)   ; WDA_EXCLUDEFROMCAPTURE (Windows 10 2004+)
    ; A bar is kept out of the pictures only where it lies on the area (no room beside it): such a window is on the monitor alone, so somebody
    ; working over Chrome Remote Desktop and the like doesn't see it, and could not stop a recording
    static KeepOut(hwnd, area) {
        WinGetPos(&x, &y, &w, &h, hwnd), Border.NotSeen(hwnd, Border.Overlap({X: x, Y: y, W: w, H: h}, area))
    }
    static Overlap(a, b) => a.X < b.X + b.W && a.X + a.W > b.X && a.Y < b.Y + b.H && a.Y + a.H > b.Y
    Close() {
        for g in this.Lines
            g.Destroy()
        this.Lines := []
    }
}
