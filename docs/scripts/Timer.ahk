; @altrun.title          Timer
; @altrun.keyword        timer
; @altrun.mode           filter
; @altrun.description    Reminders: "timer 25m", "timer 1h30m Tea" or "timer 15:30 Send the drawings" shows a reminder window then; "timer " lists the running ones, Enter cancels one
; @altrun.description_zh 计时提醒: "timer 25m"、"timer 1h30m 煮饭" 或 "timer 15:30 交图" 到时弹出提醒窗口; "timer " 列出正在计时的提醒, 回车取消
; @altrun.network        none
; @altrun.version        2026.12.18
; @altrun.author         zhugecaomao
;
; Type "timer" and a space in ALTRun, then a time and, if you like, what to remind you of:
;   timer 25m              in 25 minutes (also 90s, 1.5h, 1h30m, 1h30, 25 = minutes, 25分钟, 2小时)
;   timer 1h30m Tea        in 1 hour 30 minutes, with the text "Tea"
;   timer 15:30 Send it    at 15:30 today, or tomorrow when 15:30 has passed
; Enter starts it. When it is time, a small window stays on top of the others with the text and a sound: "OK" closes it,
; "Remind me in 5 min" brings it back 5 minutes later. "timer " alone lists the running reminders with the time left; Enter on one
; cancels it. A computer that sleeps through the time shows the reminder when it wakes up.
; Each reminder waits in a small background program of its own (no tray icon). Reminders don't survive a restart or signing out.
#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; one program per reminder: no AutoHotkey "already running" prompt
#NoTrayIcon

if (A_LineFile = A_ScriptFullPath)                                          ; run as a program; ALTRun's tests #Include this file instead
    TimerScript.Main()

;===============================================================================
; TimerScript - the reminders
;-------------------------------------------------------------------------------
;   Parse(query, now?)  "25m Tea" / "15:30 Tea" -> {Seconds, Due (local time), Text, Kind: "in" or "at"}, "" when it isn't a time
;   List(query)         the results as JSON: the reminder to start, or the running ones
;   Start(query) / Cancel(id)   what Enter does: the notification text, or throws
;   Timers()            the running reminders: [{Id, Due (UTC), Text, Created (UTC)}], the soonest first
; Each reminder is a file Dir\<id>.txt (due time, time set, text) and a waiting program that holds the event Local\ALTRun-Timer-<id>:
; a file whose program is gone (the computer restarted) is deleted when the list is shown.
;===============================================================================
class TimerScript {
    static Chinese := RegExMatch(A_Language, "i)^(0804|0404|0C04|1004|1404)$") > 0
    static Dir := EnvGet("ALTRUN_TIMER_DIR") != "" ? EnvGet("ALTRUN_TIMER_DIR") : A_Temp "\ALTRun-Timers"
    static MaxSeconds := 7 * 24 * 3600, SnoozeMinutes := 5
    static _waiting := "", _event := 0

    static Main() {
        if (A_Args.Length >= 2 && A_Args[1] = "--wait")                    ; the waiting program started by Start
            return TimerScript.Wait(A_Args[2])
        if (EnvGet("ALTRUN_ACTION") = "run") {                              ; Enter on a result
            arg := A_Args.Length ? A_Args[1] : EnvGet("ALTRUN_ARG")
            try {
                if (SubStr(arg, 1, 4) = "set|")
                    message := TimerScript.Start(SubStr(arg, 5))
                else if (SubStr(arg, 1, 7) = "cancel|")
                    message := TimerScript.Cancel(SubStr(arg, 8))
                else
                    throw Error("Unknown action: " arg)
            } catch as e {
                FileAppend(e.Message "`n", "**", "UTF-8-RAW")               ; ALTRun shows the first line of standard error as the reason
                ExitApp(1)
            }
            FileAppend(message, "*", "UTF-8-RAW")                           ; the last line printed is shown as a notification
            ExitApp
        }
        FileAppend(TimerScript.List(A_Args.Length ? A_Args[1] : EnvGet("ALTRUN_QUERY")), "*", "UTF-8-RAW")
        ExitApp
    }

    ; "25m", "1h30m Tea", "1.5h", "90s", "25" (minutes), "25分钟 煮饭", "15:30 Tea" (today, or tomorrow when it has passed)
    static Parse(query, now := "") {
        now := (now = "") ? A_Now : now, q := Trim(query)
        if RegExMatch(q, "^(\d{1,2})\s*[:：]\s*(\d{2})(?!\d)\s*(.*)$", &m) {
            if (m[1] > 23 || m[2] > 59)
                return ""
            due := SubStr(now, 1, 8) Format("{:02}{:02}00", m[1], m[2])
            if (DateDiff(due, now, "Seconds") <= 0)
                due := DateAdd(due, 1, "Days")
            return {Seconds: DateDiff(due, now, "Seconds"), Due: due, Text: Trim(m[3]), Kind: "at"}
        }
        total := 0, count := 0, last := "", rest := q
        while RegExMatch(rest, "i)^(\s*)(\d+(?:\.\d+)?)\s*(?:(hours?|hrs?|h|minutes?|mins?|m|seconds?|secs?|s)(?![a-z])|(小时|时|分钟|分|秒))?", &m) {
            unit := m[3] m[4]
            if (unit = "") {                                                ; a number alone: minutes, first ("25") or right after hours ("1h30")
                if !(count = 0 || (last = "h" && m[1] = ""))
                    break
                unit := "m"
            }
            kind := RegExMatch(unit, "i)^h|^小|^时") ? "h" : RegExMatch(unit, "i)^m|^分") ? "m" : "s"
            total += m[2] * (kind = "h" ? 3600 : kind = "m" ? 60 : 1)
            count += 1, last := kind, rest := SubStr(rest, m.Len + 1)
        }
        seconds := Round(total)
        if (count = 0 || seconds < 1 || seconds > TimerScript.MaxSeconds)
            return ""
        return {Seconds: seconds, Due: DateAdd(now, seconds, "Seconds"), Text: Trim(rest), Kind: "in"}
    }

    ; 45 -> "45 s", 90 -> "1 min 30 s", 5400 -> "1 h 30 min" (a part of a minute counts as one from an hour up)
    static Span(seconds) {
        zh := TimerScript.Chinese, seconds := Max(0, Round(seconds))
        if (seconds < 60)
            return seconds (zh ? " 秒" : " s")
        if (seconds < 3600)
            return (seconds // 60) (zh ? " 分钟" : " min") (Mod(seconds, 60) ? " " Mod(seconds, 60) (zh ? " 秒" : " s") : "")
        minutes := Ceil(seconds / 60)
        return (minutes // 60) (zh ? " 小时" : " h") (Mod(minutes, 60) ? " " Mod(minutes, 60) (zh ? " 分钟" : " min") : "")
    }

    ; "15:42", "tomorrow 15:42" or "12-20 15:42" (local time)
    static Clock(due, now := "") {
        now := (now = "") ? A_Now : now, zh := TimerScript.Chinese
        days := DateDiff(SubStr(due, 1, 8), SubStr(now, 1, 8), "Days")
        return (days = 0 ? "" : days = 1 ? (zh ? "明天 " : "tomorrow ") : FormatTime(due, "MM-dd ")) FormatTime(due, "HH:mm")
    }

    static List(query, now := "") {
        zh := TimerScript.Chinese, q := Trim(query), items := []
        if (q != "") {
            t := TimerScript.Parse(q, now)
            if !IsObject(t)
                items.Push({title: zh ? "输入时间, 例如 25m、1h30m 煮饭、15:30 交图" : "Type a time, e.g. 25m, 1h30m Tea, 15:30 Call back"
                    , subtitle: zh ? "m 分钟, h 小时, s 秒; 时间后面可以写提醒的内容" : "m minutes, h hours, s seconds; what to remind you of can follow the time", valid: false})
            else {
                when := (t.Kind = "in") ? (zh ? TimerScript.Span(t.Seconds) "后提醒" : "Remind me in " TimerScript.Span(t.Seconds))
                    : (zh ? TimerScript.Clock(t.Due, now) " 提醒" : "Remind me at " TimerScript.Clock(t.Due, now))
                at := (t.Kind = "in") ? (zh ? TimerScript.Clock(t.Due, now) " 提醒" : "At " TimerScript.Clock(t.Due, now)) : (zh ? TimerScript.Span(t.Seconds) "后" : "In " TimerScript.Span(t.Seconds))
                items.Push({title: when (t.Text != "" ? ": " t.Text : ""), subtitle: at (zh ? " · 回车开始计时" : " · Enter starts it"), arg: "set|" q, type: "script"})
            }
        } else {
            for timer in TimerScript.Timers() {
                left := DateDiff(timer.Due, A_NowUTC, "Seconds")
                title := timer.Text != "" ? timer.Text : (zh ? "计时提醒" : "Reminder")
                subtitle := (left > 0) ? (zh ? "还剩 " TimerScript.Span(left) " · " TimerScript.Clock(TimerScript.ToLocal(timer.Due)) " 提醒 · 回车取消"
                    : TimerScript.Span(left) " left · at " TimerScript.Clock(TimerScript.ToLocal(timer.Due)) " · Enter cancels it")
                    : (zh ? "正在提醒 · 回车关闭" : "Reminding now · Enter closes it")
                items.Push({title: title, subtitle: subtitle, arg: "cancel|" timer.Id, type: "script"})
            }
            if !items.Length
                items.Push({title: zh ? "没有正在计时的提醒" : "No reminders running"
                    , subtitle: zh ? "输入时间, 例如 timer 25m、timer 1h30m 煮饭、timer 15:30 交图" : "Type a time, e.g. timer 25m, timer 1h30m Tea, timer 15:30 Call back", valid: false})
        }
        out := ""
        for item in items {
            row := ""
            for name, value in item.OwnProps()
                row .= (row = "" ? "" : ", ") '"' name '": ' ((name = "valid") ? (value ? "true" : "false") : '"' TimerScript.Json(value) '"')
            out .= (out = "" ? "" : ",`n") "{" row "}"
        }
        return '{"items": [' out ']}'
    }

    ; Enter on "Remind me in ...": the file, then the waiting program. The notification text
    static Start(query) {
        zh := TimerScript.Chinese, t := TimerScript.Parse(query)
        if !IsObject(t)
            throw Error((zh ? "不是时间: " : "Not a time: ") query)
        id := A_NowUTC A_MSec Random(100, 999)
        DirCreate(TimerScript.Dir)
        TimerScript.Save(id, DateAdd(t.Due, -TimerScript.Offset, "Seconds"), A_NowUTC, t.Text)
        if !TimerScript.Spawn(TimerScript.WaiterCommand(id)) {
            code := A_LastError
            try FileDelete(TimerScript.File(id))
            throw Error((zh ? "不能启动计时: " : "Can't start the timer: ") OSError(code).Message)
        }
        return (zh ? TimerScript.Clock(t.Due) " 提醒" : "Reminder at " TimerScript.Clock(t.Due)) (t.Text != "" ? ": " t.Text : "")
    }

    ; Enter on a running reminder: its program ends (the event set, the file deleted). The notification text
    static Cancel(id) {
        zh := TimerScript.Chinese, timer := TimerScript.Read(id)
        handle := DllCall("OpenEventW", "UInt", 0x2, "Int", false, "Str", TimerScript.EventName(id), "Ptr")   ; EVENT_MODIFY_STATE
        if handle
            DllCall("SetEvent", "Ptr", handle), DllCall("CloseHandle", "Ptr", handle)
        try FileDelete(TimerScript.File(id))
        if !IsObject(timer)
            return zh ? "这个提醒已经结束" : "That reminder has already ended"
        return (zh ? "已取消提醒" : "Reminder cancelled") (timer.Text != "" ? ": " timer.Text : "")
    }

    static Timers() {
        timers := []
        Loop Files, TimerScript.Dir "\*.txt", "F" {
            id := SubStr(A_LoopFileName, 1, -4), timer := TimerScript.Read(id)
            if !IsObject(timer)
                continue
            handle := DllCall("OpenEventW", "UInt", 0x100000, "Int", false, "Str", TimerScript.EventName(id), "Ptr")   ; SYNCHRONIZE
            if handle
                DllCall("CloseHandle", "Ptr", handle)
            else if (DateDiff(A_NowUTC, timer.Created, "Seconds") > 15) {  ; its program is gone (just set: it may still be starting)
                try FileDelete(A_LoopFileFullPath)
                continue
            }
            timers.Push(timer)
        }
        Loop timers.Length - 1 {                                            ; the soonest first (a few at most)
            i := A_Index + 1, timer := timers[i]
            while (i > 1 && timers[i - 1].Due > timer.Due)
                timers[i] := timers[i - 1], i -= 1
            timers[i] := timer
        }
        return timers
    }

    static File(id) => TimerScript.Dir "\" id ".txt"
    static EventName(id) => "Local\ALTRun-Timer-" id
    static Offset => Round(DateDiff(A_Now, A_NowUTC, "Seconds") / 60) * 60   ; local time - UTC (whole minutes: the two are read one after the other)
    static ToLocal(utc) => DateAdd(utc, TimerScript.Offset, "Seconds")

    static Save(id, due, created, text) {
        f := FileOpen(TimerScript.File(id), "w", "UTF-8")
        f.Write(due "`n" created "`n" text), f.Close()
    }

    static Read(id) {                                                       ; {Id, Due, Created, Text}, "" when there is no such reminder
        try lines := StrSplit(FileRead(TimerScript.File(id), "UTF-8"), "`n", "`r")
        catch
            return ""
        if (lines.Length < 2 || !RegExMatch(lines[1], "^\d{14}$") || !RegExMatch(lines[2], "^\d{14}$"))
            return ""
        return {Id: id, Due: lines[1], Created: lines[2], Text: lines.Length >= 3 ? lines[3] : ""}
    }

    ; This script again with --wait id, the way it was started (ALTRun.exe /script ... when ALTRun is the program file)
    static WaiterCommand(id) {
        line := DllCall("GetCommandLineW", "Str"), script := '"' A_ScriptFullPath '"'
        if (at := InStr(line, script))
            program := SubStr(line, 1, at - 1)
        else
            program := '"' A_AhkPath '" ' (RegExMatch(A_AhkPath, "i)\\AutoHotkey[^\\]*\.exe$") ? "" : "/script ")
        program := RegExReplace(program, "i)\s/ErrorStdOut(=\S*)?(?=\s)")   ; no one reads its output: errors in a window
        return program script " --wait " id
    }

    ; Starts the waiting program without handing it any of this program's handles (ALTRun reads this one's output), out of a job
    ; when allowed so it outlives this program. Its process ID, 0 when it couldn't start (A_LastError)
    static Spawn(commandLine) {
        startup := Buffer(A_PtrSize = 8 ? 104 : 68, 0), NumPut("UInt", startup.Size, startup, 0)   ; STARTUPINFOW
        info := Buffer(A_PtrSize * 2 + 8, 0)                                ; PROCESS_INFORMATION
        for flags in [0x01000000, 0] {                                      ; CREATE_BREAKAWAY_FROM_JOB, refused when the job doesn't allow it
            line := Buffer(StrPut(commandLine) * 2), StrPut(commandLine, line)
            if DllCall("CreateProcessW", "Ptr", 0, "Ptr", line, "Ptr", 0, "Ptr", 0, "Int", false, "UInt", flags, "Ptr", 0, "Ptr", 0, "Ptr", startup, "Ptr", info) {
                DllCall("CloseHandle", "Ptr", NumGet(info, 0, "Ptr")), DllCall("CloseHandle", "Ptr", NumGet(info, A_PtrSize, "Ptr"))
                return NumGet(info, A_PtrSize * 2, "UInt")
            }
        }
        return 0
    }

    ; The waiting program: checks every second whether it is time or the reminder was cancelled
    static Wait(id) {
        timer := TimerScript.Read(id)
        if !IsObject(timer)
            ExitApp
        TimerScript._event := DllCall("CreateEventW", "Ptr", 0, "Int", true, "Int", false, "Str", TimerScript.EventName(id), "Ptr")
        TimerScript._waiting := {Id: id, Due: timer.Due, Created: timer.Created, Text: timer.Text, Window: ""}
        Persistent()
        SetTimer(() => TimerScript._Tick(), 1000)
        TimerScript._Tick()
    }

    static _Tick() {
        w := TimerScript._waiting
        if (DllCall("WaitForSingleObject", "Ptr", TimerScript._event, "UInt", 0) = 0 || !FileExist(TimerScript.File(w.Id)))
            return TimerScript._Done()
        if (w.Window = "" && DateDiff(A_NowUTC, w.Due, "Seconds") >= 0)
            TimerScript._Show()
    }

    static _Show() {
        w := TimerScript._waiting, zh := TimerScript.Chinese
        reminder := Gui("+AlwaysOnTop -MinimizeBox", zh ? "ALTRun 计时提醒" : "ALTRun Timer")
        reminder.SetFont("s9", zh ? "Microsoft YaHei UI" : "Segoe UI")
        reminder.SetFont("s16 bold")
        reminder.AddText("w380", w.Text != "" ? w.Text : (zh ? "时间到!" : "Time's up!"))
        reminder.SetFont("s9 norm")
        reminder.AddText("w380 cGray", zh ? TimerScript.Clock(TimerScript.ToLocal(w.Created)) " 设置 · " TimerScript.Clock(TimerScript.ToLocal(w.Due)) " 到时"
            : "Set at " TimerScript.Clock(TimerScript.ToLocal(w.Created)) " · due " TimerScript.Clock(TimerScript.ToLocal(w.Due)))
        reminder.AddButton("w120 Default", zh ? "知道了" : "OK").OnEvent("Click", (*) => TimerScript._Done())
        reminder.AddButton("x+10 w160", zh ? TimerScript.SnoozeMinutes " 分钟后再提醒" : "Remind me in " TimerScript.SnoozeMinutes " min").OnEvent("Click", (*) => TimerScript._Snooze())
        reminder.OnEvent("Close", (*) => TimerScript._Done())
        reminder.OnEvent("Escape", (*) => TimerScript._Done())
        reminder.Show("NoActivate")                                         ; not activated: keys typed in another window don't close it
        w.Window := reminder
        SoundPlay("*48")
    }

    static _Snooze() {
        w := TimerScript._waiting
        w.Due := DateAdd(A_NowUTC, TimerScript.SnoozeMinutes * 60, "Seconds")
        TimerScript.Save(w.Id, w.Due, w.Created, w.Text)
        w.Window.Destroy(), w.Window := ""
    }

    static _Done() {
        try FileDelete(TimerScript.File(TimerScript._waiting.Id))
        ExitApp
    }

    static Json(s) {                                                        ; text -> inside a JSON string
        s := StrReplace(StrReplace(s, "\", "\\"), '"', '\"')
        s := StrReplace(StrReplace(StrReplace(s, "`r", "\r"), "`n", "\n"), "`t", "\t")
        while RegExMatch(s, "[\x01-\x1F]", &c)
            s := StrReplace(s, c[0], Format("\u{:04X}", Ord(c[0])))
        return s
    }
}
