;===============================================================================
; TimerScriptTests.ahk - the script library's Timer.ahk (docs\scripts): the times it understands, the list, and real reminders
; (started, shown, snoozed, cancelled) in their own programs
;-------------------------------------------------------------------------------
; Included by Tests\RunTests.ahk, which also #Includes the script: it lists or starts nothing when included.
; Every static method whose name doesn't start with "_" is a test; each one must put back the shared state it changes.
;===============================================================================
class TimerScriptTests {
    ; "25m", "1h30m Tea", "15:30 Tea"... at a fixed time (10:00), and the time spans as shown
    static Parse() {
        eq := (n, a, e) => TestRunner.Equal("TimerParse." n, a, e)
        now := "20261218100000"
        show(q) {
            t := TimerScript.Parse(q, now)
            return IsObject(t) ? t.Kind " " t.Seconds " " t.Due " [" t.Text "]" : "-"
        }
        eq("minutes", show("25m"), "in 1500 20261218102500 []")
        eq("hours and minutes, text", show("1h30m 煮饭"), "in 5400 20261218113000 [煮饭]")
        eq("hours and a number", show("1h30 Tea"), "in 5400 20261218113000 [Tea]")
        eq("words", show(" 2 hours 5 mins  Call back "), "in 7500 20261218120500 [Call back]")
        eq("decimal hours", show("1.5h"), "in 5400 20261218113000 []")
        eq("seconds", show("90s"), "in 90 20261218100130 []")
        eq("a number alone: minutes", show("25"), "in 1500 20261218102500 []")
        eq("Chinese units", show("25分钟 煮饭"), "in 1500 20261218102500 [煮饭]")
        eq("Chinese units, no space", show("2小时交图"), "in 7200 20261218120000 [交图]")
        eq("a word starting like a unit", show("25 mangoes"), "in 1500 20261218102500 [mangoes]")
        eq("a number in the text", show("1h 3 eggs"), "in 3600 20261218110000 [3 eggs]")
        eq("clock today", show("15:30 交图"), "at 19800 20261218153000 [交图]")
        eq("clock passed: tomorrow", show("09:00"), "at 82800 20261219090000 []")
        eq("clock now: tomorrow", show("10:00"), "at 86400 20261219100000 []")
        eq("clock, full-width colon", show("15" Chr(0xFF1A) "30"), "at 19800 20261218153000 []")
        eq("clock, one digit hour, no space", show("9:05交图"), "at 83100 20261219090500 [交图]")
        for q in ["", "abc", "0m", "25:00", "12:60", "200h", "Tea 25m"]
            eq("not a time: " q, show(q), "-")

        lang := TimerScript.Chinese
        try {
            for zh in [false, true] {
                TimerScript.Chinese := zh, spans := ""
                for seconds in [0, 45, 60, 90, 1500, 3600, 3601, 5400, 90000]
                    spans .= TimerScript.Span(seconds) "/"
                eq("spans " (zh ? "zh" : "en"), spans, zh ? "0 秒/45 秒/1 分钟/1 分钟 30 秒/25 分钟/1 小时/1 小时 1 分钟/1 小时 30 分钟/25 小时/"
                    : "0 s/45 s/1 min/1 min 30 s/25 min/1 h/1 h 1 min/1 h 30 min/25 h/")
                eq("clock " (zh ? "zh" : "en"), TimerScript.Clock("20261218153000", now) "|" TimerScript.Clock("20261219090000", now) "|" TimerScript.Clock("20261222090000", now)
                    , zh ? "15:30|明天 09:00|12-22 09:00" : "15:30|tomorrow 09:00|12-22 09:00")
            }
        } finally TimerScript.Chinese := lang
    }

    ; What ALTRun lists: the reminder to start, a hint, the running ones (a file whose program is gone is deleted)
    static List() {
        eq := (n, a, e) => TestRunner.Equal("TimerList." n, a, e)
        lang := TimerScript.Chinese, dir := TimerScript.Dir
        TimerScript.Chinese := false, TimerScript.Dir := A_Temp "\ALTRun-Timer-list-test"
        show(json) {
            rows := ""
            for item in ScriptFilter.Parse(json, ScriptFilter.MaxListItems)
                rows .= item.Title "|" item.Subtitle "|" item.Arg "|" item.Type "|" item.Valid "/"
            return rows
        }
        try {
            try DirDelete(TimerScript.Dir, true)
            dot := " " Chr(0xB7) " ", now := "20261218100000"
            eq("start", show(TimerScript.List("1h30m Tea", now)), "Remind me in 1 h 30 min: Tea|At 11:30" dot "Enter starts it|set|1h30m Tea|script|1/")
            eq("start at", show(TimerScript.List("09:00", now)), "Remind me at tomorrow 09:00|In 23 h" dot "Enter starts it|set|09:00|script|1/")
            eq("not a time", show(TimerScript.List("tea", now)), "Type a time, e.g. 25m, 1h30m Tea, 15:30 Call back|m minutes, h hours, s seconds; what to remind you of can follow the time|"
                . "Type a time, e.g. 25m, 1h30m Tea, 15:30 Call back|text|0/")
            eq("none running", show(TimerScript.List("")), "No reminders running|Type a time, e.g. timer 25m, timer 1h30m Tea, timer 15:30 Call back|No reminders running|text|0/")
            DirCreate(TimerScript.Dir)
            TimerScript.Save("1", DateAdd(A_NowUTC, 630, "Seconds"), DateAdd(A_NowUTC, -60, "Seconds"), "Gone")   ; its program ended a minute ago
            TimerScript.Save("2", DateAdd(A_NowUTC, 3030, "Seconds"), A_NowUTC, "Later")                         ; just set: its program may be starting
            TimerScript.Save("3", DateAdd(A_NowUTC, 630, "Seconds"), A_NowUTC, "")
            FileAppend("not a reminder", TimerScript.Dir "\4.txt")
            left := (rows) => RegExReplace(rows, "(\d+ min)( \d+ s)? left" dot "at (tomorrow )?\d\d:\d\d", "$1 left")   ; (the seconds go by; due after midnight in the last hour of a day)
            eq("running, the soonest first", left(show(TimerScript.List(""))),
                "Reminder|10 min left" dot "Enter cancels it|cancel|3|script|1/Later|50 min left" dot "Enter cancels it|cancel|2|script|1/")
            eq("gone: deleted", FileExist(TimerScript.File("1")) "|" (FileExist(TimerScript.File("2")) != ""), "|1")
            TimerScript.Save("2", DateAdd(A_NowUTC, -5, "Seconds"), A_NowUTC, "Now")
            eq("due: being shown", left(show(TimerScript.List(""))), "Now|Reminding now" dot "Enter closes it|cancel|2|script|1/"
                . "Reminder|10 min left" dot "Enter cancels it|cancel|3|script|1/")
            eq("time shown", RegExMatch(show(TimerScript.List("")), "left" dot "at " TimerScript.Clock(TimerScript.ToLocal(DateAdd(A_NowUTC, 630, "Seconds")))) > 0, true)
        } finally {
            try DirDelete(TimerScript.Dir, true)
            TimerScript.Chinese := lang, TimerScript.Dir := dir
        }
    }

    ; Real reminders, run as ALTRun runs the script on Enter (in the background, programs it starts kept): started at once (the
    ; script doesn't wait), shown on time, "Remind me in 5 min" and "OK", cancelled from the list, a time it doesn't understand
    static Reminders() {
        eq := (n, a, e) => TestRunner.Equal("TimerReminders." n, a, e)
        dir := TimerScript.Dir, TimerScript.Dir := A_Temp "\ALTRun-Timer-test"
        size := DllCall("GetFullPathNameW", "Str", A_ScriptDir "\..\docs\scripts\Timer.ahk", "UInt", 0, "Ptr", 0, "Ptr", 0)
        full := Buffer(size * 2), DllCall("GetFullPathNameW", "Str", A_ScriptDir "\..\docs\scripts\Timer.ahk", "UInt", size, "Ptr", full, "Ptr", 0)
        script := StrGet(full)
        run(arg) {
            env := Map("ALTRUN_ACTION", "run", "ALTRUN_ARG", arg, "ALTRUN_TIMER_DIR", TimerScript.Dir)
            return CoreTests._RunChild('"' A_AhkPath '" /ErrorStdOut "' script '" ' Win.QuoteArg(arg), {Env: env, KeepStarted: true, TimeoutMs: 15000})
        }
        waiting(id) {                                                       ; its program is running
            handle := DllCall("OpenEventW", "UInt", 0x100000, "Int", false, "Str", TimerScript.EventName(id), "Ptr")
            return handle ? (DllCall("CloseHandle", "Ptr", handle), true) : false
        }
        title := TimerScript.Chinese ? "ALTRun 计时提醒" : "ALTRun Timer"
        click(hwnd, n) {                                                    ; button n as its WM_COMMAND (a ControlClick can be lost on CI)
            button := ControlGetHwnd("Button" n, hwnd)
            PostMessage(0x111, DllCall("GetDlgCtrlID", "Ptr", button, "Int"), button, hwnd)
        }
        try {
            try DirDelete(TimerScript.Dir, true)
            started := A_TickCount, result := run("set|2s Test reminder")
            eq("started", result.ExitCode "|" RegExReplace(result.Stdout result.Stderr, "\d\d:\d\d", "hh:mm"), "0|" (TimerScript.Chinese ? "hh:mm 提醒: Test reminder" : "Reminder at hh:mm: Test reminder"))
            TestRunner.True("TimerReminders.the script doesn't wait (" A_TickCount - started " ms)", A_TickCount - started < 5000)
            timers := TimerScript.Timers()
            eq("listed", timers.Length ? timers[1].Text : "", "Test reminder")
            id := timers.Length ? timers[1].Id : ""
            eq("its program", TestUtil.WaitFor(() => waiting(id), 5000) ? 1 : 0, 1)
            hwnd := WinWait(title " ahk_class AutoHotkeyGUI", , 10)
            eq("shown", hwnd ? ControlGetText("Static1", hwnd) "|" ControlGetText("Button2", hwnd) : "(none)", "Test reminder|" (TimerScript.Chinese ? "5 分钟后再提醒" : "Remind me in 5 min"))
            eq("on top", hwnd ? (WinGetExStyle(hwnd) & 0x8) : "", 8)            ; WS_EX_TOPMOST
            if hwnd {
                click(hwnd, 1)                                              ; OK
                eq("OK: ended", TestUtil.WaitFor(() => !waiting(id) && !FileExist(TimerScript.File(id)), 5000) ? 1 : 0, 1)
            }

            run("set|1s Snooze")
            id := (timers := TimerScript.Timers()).Length ? timers[1].Id : ""
            hwnd := WinWait(title " ahk_class AutoHotkeyGUI", , 10)
            if hwnd {
                click(hwnd, 2)                                              ; Remind me in 5 min
                WinWaitClose("ahk_id " hwnd, , 5)
                timer := TimerScript.Read(id)
                left := IsObject(timer) ? DateDiff(timer.Due, A_NowUTC, "Seconds") : 0
                eq("snoozed: 5 min later, still running", (left > 290 && left <= 300) "|" waiting(id), "1|1")
            } else
                eq("snooze: shown", "(none)", title)
            result := run("cancel|" id)
            eq("cancelled", result.ExitCode "|" result.Stdout result.Stderr, "0|" (TimerScript.Chinese ? "已取消提醒: Snooze" : "Reminder cancelled: Snooze"))
            eq("cancelled: ended", TestUtil.WaitFor(() => !waiting(id), 5000) "|" FileExist(TimerScript.File(id)) "|" TimerScript.Timers().Length, "1||0")
            result := run("cancel|" id)
            eq("cancelled again", result.ExitCode "|" result.Stdout, "0|" (TimerScript.Chinese ? "这个提醒已经结束" : "That reminder has already ended"))
            result := run("set|tea")
            eq("not a time", result.ExitCode "|" Trim(result.Stderr, "`r`n"), "1|" (TimerScript.Chinese ? "不是时间: tea" : "Not a time: tea"))
        } finally {
            Loop Files, TimerScript.Dir "\*.txt", "F"
                TimerScript.Cancel(SubStr(A_LoopFileName, 1, -4))
            Sleep(1500)                                                     ; their programs see it within a second
            try DirDelete(TimerScript.Dir, true)
            TimerScript.Dir := dir
        }
    }
}
