;===============================================================================
; RecordVideo.ahk - plays the promo video's chapters on a Windows desktop while Record.ps1 records the screen (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Prepares a demo ALTRun in C:\ALTRun (Chinese UI, made-up project files, snippets, clipboard history...), then for each chapter starts
; ALTRun afresh, asks Record.ps1 for a clip, flashes the screen magenta (Edit.py finds the end of the flash: time 0 of the clip's events)
; and acts like a person: hotkeys, typing, the mouse. Every step goes into <clip>.json next to the clip: the shot (Edit.py has its caption),
; the keys pressed (shown as key caps), the area to zoom to, parts to cut out (waiting for a program) and moments for the opening montage.
; Nothing personal: the projects, names, numbers and addresses are made up.
;
;   AutoHotkey64.exe Tests\Video\RecordVideo.ahk <output folder> [wallpaper.png] [chapter...]       no chapters = all (01 ... 09)
; Without the environment variable ALTRUN_VIDEO_CTL (set by Record.ps1) nothing is recorded: a dry run that only plays the chapters.
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Force
#Warn All, StdOut
#Include ..\..\Lib\JSON.ahk
CoordMode("Mouse", "Screen")
SetTitleMatchMode(2)

Video.Run(A_Args)
ExitApp(Video.Failures)

class Video {
    static RepoDir  := Video._FullPath(A_ScriptDir "\..\..")
    static AppDir   := "C:\ALTRun"
    static Root     := (DirExist("D:\") ? "D:" : "C:") "\Projects"
    static Project  := Video.Root "\滨江大厦"
    static AppsDir  := "C:\ALTRun Demo Apps"
    static OutDir   := "", Wallpaper := ""
    static Ctl      := EnvGet("ALTRUN_VIDEO_CTL")
    static Pid      := 0, Failures := 0
    static Scale    := A_ScreenDPI / 96
    static Code     := A_ProgramFiles "\Microsoft VS Code\Code.exe"
    static Edge     := A_ProgramFiles " (x86)\Microsoft\Edge\Application\msedge.exe"

    static Chapters := Map("01", () => Video.Ch01(), "02", () => Video.Ch02(), "03", () => Video.Ch03(), "04", () => Video.Ch04()
                         , "05", () => Video.Ch05(), "06", () => Video.Ch06(), "07", () => Video.Ch07(), "08", () => Video.Ch08()
                         , "09", () => Video.Ch09())

    static Run(args) {
        Video.OutDir := (args.Length >= 1) ? Video._FullPath(args[1]) : A_Temp "\ALTRunVideo"
        Video.Wallpaper := (args.Length >= 2 && args[2] != "") ? Video._FullPath(args[2]) : ""
        wanted := []
        Loop args.Length - 2
            wanted.Push(Format("{:02}", Integer(args[A_Index + 2])))
        if !wanted.Length
            for name in Video.Chapters
                wanted.Push(name)
        DirCreate(Video.OutDir)
        DetectHiddenWindows(true)                                           ; the runner's own windows (its hidden terminal): never closed or typed into
        Video.Initial := WinGetList()
        DetectHiddenWindows(false)
        DllCall("QueryPerformanceFrequency", "Int64*", &freq := 0), Video.Freq := freq
        Video.Log("screen " A_ScreenWidth " x " A_ScreenHeight ", DPI " A_ScreenDPI ", projects in " Video.Root
            . ", VS Code " (FileExist(Video.Code) ? "installed" : "missing") ", recording " (Video.Ctl ? "on" : "off (dry run)"))
        Video.PrepareApp()
        Video.PrepareFiles()
        Video.PrepareAppIndex()
        Video.PrepareDesktop()
        for name in wanted {
            if !Video.Chapters.Has(name) {
                Video.Log("FAIL no chapter " name)
                Video.Failures += 1
                continue
            }
            Video.Log("== chapter " name)
            try Video.Chapters[name]()
            catch as e {
                Video.Failures += 1
                Video.Log("FAIL chapter " name ": " e.Message " (line " e.Line ")" (e.Extra != "" ? " " e.Extra : ""))
                Video.Diagnose()
                try Video.End()
            }
            Video.Close()
            Video.CleanDesktop()
        }
        Video.Log("done, " Video.Failures " failure(s)")
    }

    ;---------------------------------------------------------------------------
    ; Recording and the event log
    ;---------------------------------------------------------------------------
    static Initial := []
    static Freq := 1, Start := 0, Clip := "", Events := [], Recording := false

    static Clock() {
        DllCall("QueryPerformanceCounter", "Int64*", &count := 0)
        return count * 1000 // Video.Freq
    }
    static Now() => Video.Clock() - Video.Start

    ; Starts clip <name> (mouse: draw the pointer) and sets time 0 at the end of a magenta flash
    static Begin(name, mouse := false) {
        Video.Clip := name, Video.Events := []
        if !mouse
            MouseMove(A_ScreenWidth - 2, Round(A_ScreenHeight / 2), 0)      ; out of the way all the same
        if Video.Ctl {
            for name in ["started", "stopped"]
                try FileDelete(Video.Ctl "\" name)
            FileAppend(name "`t" (mouse ? 1 : 0), Video.Ctl "\start.tmp", "UTF-8-RAW")
            FileMove(Video.Ctl "\start.tmp", Video.Ctl "\start", true)      ; whole: Record.ps1 never reads half a request
            if !Video.WaitFile(Video.Ctl "\started", 20000)
                throw Error("the recording didn't start")
            Sleep(1500)                                                     ; ffmpeg's first frames
        }
        flash := Gui("-Caption +ToolWindow +AlwaysOnTop -DPIScale")
        flash.BackColor := "FF00FF"
        flash.Show("NA x0 y0 w" A_ScreenWidth " h" A_ScreenHeight)
        Sleep(500)
        flash.Destroy()
        Video.Start := Video.Clock()
        Video.Recording := true
        Sleep(400)
    }

    static End() {
        if !Video.Recording
            return
        Video.Mark("end")
        Sleep(600)
        Video.Recording := false
        if Video.Ctl {
            FileAppend("", Video.Ctl "\stop")
            if !Video.WaitFile(Video.Ctl "\stopped", 40000)
                Video.Log("the recording didn't stop in 40 s")
        }
        logFile := Video.OutDir "\" Video.Clip ".json"
        try FileDelete(logFile)
        FileAppend(JSON.Stringify(Map("clip", Video.Clip, "screen", [A_ScreenWidth, A_ScreenHeight], "events", Video.Events), 2), logFile, "UTF-8")
        Video.Log("saved " Video.Clip " (" Video.Events.Length " events)")
    }

    static Mark(type, value := "", extra := "") {
        event := Map("t", Video.Now(), "type", type)
        if (value != "")
            event["value"] := value
        if IsObject(extra)
            for key, item in extra.OwnProps()
                event[key] := item
        Video.Events.Push(event)
    }

    static Shot(id) => (Video.Log("  shot " id), Video.Mark("shot", id))
    static Highlight(name) => Video.Mark("highlight", name)             ; a moment for the opening montage (Edit.py knows how long)
    static CutStart() => Video.Mark("cut", "start")                     ; waiting for a program: left out of the video
    static CutEnd() => (Sleep(300), Video.Mark("cut", "end"))

    ; Zoom to a window (or {X, Y, W, H}), with a margin; Focus() = the whole screen
    static Focus(target := "", pad := 40) {
        if (!IsObject(target) && target = "")
            return Video.Mark("focus", "", {rect: ""})
        r := IsObject(target) ? target : Video.Rect(target)
        p := Round(pad * Video.Scale)
        Video.Mark("focus", "", {rect: [Max(0, r.X - p), Max(0, r.Y - p), r.W + 2 * p, r.H + 2 * p]})
    }

    ; The search window with room for the result list below it
    static FocusSearch(hwnd, rows := 8) {
        r := Video.Rect(hwnd)
        Video.Focus({X: r.X, Y: r.Y, W: r.W, H: Max(r.H, Round((60 + rows * 49 + 40) * Video.Scale))})   ; box, rows, status bar (Normal density)
    }

    ;---------------------------------------------------------------------------
    ; Acting
    ;---------------------------------------------------------------------------
    ; A key or hotkey: shown as key caps (label, e.g. "Ctrl+Alt+C") and sent so that other scripts' hotkeys see it
    static Key(label, keys := "") {
        Video.Guard()
        Video.Mark("key", label)
        SendLevel(1)
        Send(keys = "" ? Video.KeysOf(label) : keys)
        SendLevel(0)
        Sleep(250)
    }

    ; Keys sent without showing them (after the check above)
    static Raw(keys) {
        Video.Guard()
        Send(keys)
    }

    static KeysOf(label) {
        static names := Map("Enter", "{Enter}", "Esc", "{Esc}", "Space", "{Space}", "Tab", "{Tab}", "Backspace", "{Backspace}"
            , "↑", "{Up}", "↓", "{Down}", "←", "{Left}", "→", "{Right}", "Insert", "{Insert}", "F2", "{F2}", "Delete", "{Delete}")
        if names.Has(label)
            return names[label]
        mods := "", parts := StrSplit(label, "+")
        key := parts.Pop()
        for part in parts
            mods .= Map("Ctrl", "^", "Alt", "!", "Shift", "+", "Win", "#")[part]
        return mods (names.Has(key) ? names[key] : StrLen(key) = 1 ? StrLower(key) : "{" key "}")
    }

    ; Types like a person (ms per character, a little uneven); keys at send level 1 so ALTRun's snippets and hotkeys see them.
    ; Lowercase letters, digits and spaces as real keys: {Text} sends them as Unicode packets, which hotkeys on letters (Type to Search)
    ; never see. Capitals stay {Text}: a real Shift+A with Caps Lock on would come out lowercase
    static Type(text, ms := 120) {
        Video.Guard()
        SendLevel(1)
        for char in StrSplit(text) {
            Send(char = " " ? "{Space}" : RegExMatch(char, "^[a-z0-9]$") ? char : "{Text}" char)
            Sleep(ms + Random(-ms // 4, ms // 3))
        }
        SendLevel(0)
    }

    ; Empties the search box without showing a key (Ctrl+A, Backspace)
    static Clear(hwnd := "") {
        Video.Guard()
        SendLevel(1), Send("^a{Backspace}"), SendLevel(0)
        Sleep(300)
    }

    ; Alt+Space: the search window, shown and ready
    static Show(withKey := true) {
        Video.HideRunner()
        if withKey
            Video.Key("Alt+Space")
        else
            SendLevel(1), Send("!{Space}"), SendLevel(0)
        hwnd := Video.SearchWindow()
        PostMessage(0x50, 0, 0x04090409, , hwnd)                            ; WM_INPUTLANGCHANGEREQUEST: English (chapter 07 leaves Microsoft Pinyin on)
        Sleep(350)
        return hwnd
    }

    static SearchWindow() {
        hwnd := WinWait("ALTRun ahk_class AutoHotkeyGUI ahk_pid " Video.Pid, , 10)
        if !hwnd
            throw Error("search window not found")
        WinWaitActive(hwnd, , 3)
        return hwnd
    }

    static Hidden(hwnd, seconds := 5) {
        start := A_TickCount
        while (A_TickCount - start < seconds * 1000) {
            if !DllCall("IsWindowVisible", "Ptr", hwnd)
                return true
            Sleep(50)
        }
        return false
    }

    ; Moves the mouse there smoothly (ms), as a hand would
    static Glide(x, y, ms := 500) {
        MouseGetPos(&mx, &my)
        steps := Max(8, ms // 16)
        Loop steps {
            t := A_Index / steps, e := t < 0.5 ? 2 * t * t : 1 - (-2 * t + 2) ** 2 / 2      ; ease in and out
            MouseMove(Round(mx + (x - mx) * e), Round(my + (y - my) * e), 0)
            Sleep(16)
        }
    }

    static ClickAt(x, y, ms := 500) {
        Video.Glide(x, y, ms)
        Sleep(150)
        Click()
        Sleep(200)
    }

    static Rect(hwnd) {
        WinGetPos(&x, &y, &w, &h, hwnd)
        return {X: x, Y: y, W: w, H: h}
    }

    ; The screen position of result row n of the search window
    static Row(hwnd, n := 1) {
        ControlGetPos(&cx, &cy, &cw, &ch, "SysListView321", hwnd)
        WinGetClientPos(&wx, &wy, , , hwnd)
        rowH := Round(49 * Video.Scale)                                    ; Normal density
        return {X: wx + cx + cw // 3, Y: wy + cy + rowH * (n - 1) + rowH // 2}
    }

    ;---------------------------------------------------------------------------
    ; Windows of other programs
    ;---------------------------------------------------------------------------
    static Pids := []

    static Place(hwnd, x, y, w, h) {
        k := Video.Scale / 1.5                                              ; positions are for 150% (1920 x 1080)
        try WinRestore(hwnd)
        WinMove(Round(x * k), Round(y * k), Round(w * k), Round(h * k), hwnd)
    }

    ; Explorer on folder, with item select selected and focused (Shell's SelectItem: "explorer /select" left nothing selected on the runner)
    static Explorer(folder, select := "") {
        SplitPath(folder, &name)
        Run('explorer.exe "' folder '"')
        hwnd := WinWait(name " ahk_class CabinetWClass", , 15)
        if !hwnd
            throw Error("Explorer didn't open " folder)
        Sleep(800)
        if select != "" {
            Video.Selects[hwnd] := select                                   ; selected again by FileList: the view can drop it while it fills
            Video.SelectItem(hwnd, select)
        }
        return hwnd
    }

    static Selects := Map()

    ; Selects item and checks that it stays selected (on the runner a selection made too early was gone a moment later)
    static SelectItem(explorer, item) {
        loop 20 {
            for window in ComObject("Shell.Application").Windows {
                try {
                    if window.HWND != explorer
                        continue
                    view := window.Document
                    view.SelectItem(view.Folder.ParseName(item), 1 | 4 | 8 | 16)    ; select, deselect the others, show, focus
                    Sleep(600)
                    selected := view.SelectedItems()
                    if (selected.Count = 1 && SubStr(selected.Item(0).Path, -StrLen(item) - 1) = "\" item)    ; Path: Name has no extension
                        return Video.Log("  selected " item)
                }
            }
            Sleep(300)
        }
        throw Error("couldn't select " item " in Explorer")
    }

    ; Explorer's file list (the keys go there: Windows 11 may leave the focus in the command bar)
    static FileList(explorer) {
        view := 0
        try view := DllCall("FindWindowEx", "Ptr", ControlGetHwnd("SHELLDLL_DefView1", explorer), "Ptr", 0, "Str", "DirectUIHWND", "Ptr", 0, "Ptr")
        if !view
            throw Error("Explorer file list not found")
        ControlFocus(view)
        Sleep(300)
        if Video.Selects.Has(explorer)
            Video.SelectItem(explorer, Video.Selects[explorer])
        return view
    }

    static Notepad(file := "") {
        before := WinGetList("ahk_class Notepad")
        Run(file = "" ? "notepad.exe" : 'notepad.exe "' file '"', , , &pid)
        Video.Pids.Push(pid)
        start := A_TickCount
        while (A_TickCount - start < 15000) {                               ; the new Notepad may be another process (Store app): the new window
            for hwnd in WinGetList("ahk_class Notepad")
                if !Video.Has(before, hwnd) {
                    Sleep(600)
                    WinActivate(hwnd), WinWaitActive(hwnd, , 3)
                    loop 5                                                  ; 150 %: its 11 pt text is hard to read in the video
                        Send("^{NumpadAdd}"), Sleep(60)
                    return hwnd
                }
            Sleep(100)
        }
        throw Error("Notepad didn't open")
    }

    static Has(list, value) {
        for item in list
            if (item = value)
                return true
        return false
    }

    static Activate(hwnd) {
        WinActivate(hwnd)
        WinWaitActive(hwnd, , 3)
        Sleep(300)
    }

    ; A window of another program that opens after a while (VS Code, Edge): waits, cut out of the video
    static WaitWindow(title, seconds := 40) {
        Video.CutStart()
        start := A_TickCount
        while (A_TickCount - start < seconds * 1000) {
            for hwnd in WinGetList(title)
                if !Video.Has(Video.Initial, hwnd)                          ; not one the runner had before (its terminal is a Windows Terminal too)
                    return (Video.Activate(hwnd), hwnd)
            Sleep(100)
        }
        throw Error("window didn't open: " title)
    }

    ; Keys go to the window in front: never to a window the runner had before the script started (its terminal: Ctrl+C there would stop the job)
    static Guard() {
        active := WinExist("A")
        if (active && Video.Has(Video.Initial, active) && WinGetClass(active) != "Shell_TrayWnd" && WinGetClass(active) != "Progman")
            throw Error("a window of the runner is in front, no keys sent: [" WinGetClass(active) "] " WinGetTitle(active))
    }

    ;---------------------------------------------------------------------------
    ; Preparation: the demo ALTRun, files, apps, desktop
    ;---------------------------------------------------------------------------
    static PrepareApp() {
        try ProcessClose("ALTRun.exe")
        try DirDelete(Video.AppDir, true)
        DirCreate(Video.AppDir)
        FileCopy(Video.RepoDir "\ALTRun.ahk", Video.AppDir "\ALTRun.ahk")
        for folder in ["Lib", "Src", "Resources"]
            DirCopy(Video.RepoDir "\" folder, Video.AppDir "\" folder)
        DirCreate(Video.AppDir "\Scripts")
        for name in ["Translate.ahk", "QR Code.ahk", "World Clock.ahk"]       ; from the script library (fy, qr, tz)
            FileCopy(Video.RepoDir "\docs\scripts\" name, Video.AppDir "\Scripts\" name)
        Video.PrepareCode()
    }

    ; VS Code as someone uses it: dark like the desktop, larger text, no welcome page, AI side bar or sign-in prompt (a new install opens with all of them)
    static PrepareCode() {
        user := A_AppData "\Code\User"
        DirCreate(user)
        try FileDelete(user "\settings.json")
        FileAppend('
        (
        {
            "workbench.colorTheme": "Default Dark Modern", "workbench.startupEditor": "none", "workbench.tips.enabled": false,
            "workbench.welcomePage.walkthroughs.openOnInstall": false, "workbench.secondarySideBar.defaultVisibility": "hidden",
            "chat.disableAIFeatures": true, "chat.commandCenter.enabled": false, "window.commandCenter": false,
            "security.workspace.trust.enabled": false, "extensions.ignoreRecommendations": true, "update.mode": "none",
            "telemetry.telemetryLevel": "off", "editor.fontSize": 17, "editor.minimap.enabled": false
        }
        )', user "\settings.json", "UTF-8-RAW")                            ; written as text: Lib\JSON writes true / false as 1 / 0
    }

    static PrepareFiles() {
        try DirDelete(Video.Root, true)
        if FileExist("D:\CollectGuestLogsTemp")                           ; the runner's own folder next to Projects: hidden, out of the path browsing
            try FileSetAttrib("+H", "D:\CollectGuestLogsTemp")
        p := "滨江大厦\"
        for relative in [p "会议纪要.docx", p "报价单.xlsx", p "现场照片.jpg",
                         p "报告\滨江大厦 周报 2026-12-04.docx", p "报告\滨江大厦 进度报告 11月.pdf", p "报告\滨江大厦 月度报告 10月.docx",
                         p "图纸\一层平面图.dwg", p "图纸\二层平面图.dwg", p "图纸\立面图.pdf", p "图纸\结构说明.pdf",
                         p "合同\施工合同.pdf", p "合同\设计合同.pdf",
                         p "发票\发票 2026-11 设计费.pdf", p "发票\发票 2026-12 材料费.pdf", p "发票\发票 2026-12 运输费.xlsx",
                         "城东学校\城东学校 周报 2026-12-04.docx", "城东学校\发票\发票 2026-10 设计费.pdf", "城东学校\图纸\总平面图.dwg",
                         "笔记\周计划.md", "笔记\待办.md", "文档\说明.txt"] {
            SplitPath(Video.Root "\" relative, , &dir)
            DirCreate(dir)
            FileAppend("", Video.Root "\" relative)
        }
        FileDelete(Video.Root "\笔记\周计划.md"), FileDelete(Video.Root "\笔记\待办.md")
        FileAppend("# 本周计划`n`n- 周一: 滨江大厦 图纸会审`n- 周三: 城东学校 现场检查`n- 周四: 进度会 (下午三点)`n", Video.Root "\笔记\周计划.md", "UTF-8")
        FileAppend("# 待办`n`n- [ ] 回复王经理的邮件`n- [ ] 核对 12 月发票`n- [x] 发周报`n", Video.Root "\笔记\待办.md", "UTF-8")
        ; Notepad pretends to be the e-mail and the order list
        FileAppend("王经理:`r`n`r`n您好! 12 月的进度会改到周四下午三点, 地点在项目部二楼会议室。`r`n`r`n", Video.Root "\文档\回复王经理.txt", "UTF-16")
        FileAppend("本周到货`r`n`r`nPO20261205    钢筋 120 吨      已到货`r`nPO20261207    水泥 300 吨      运输中`r`nPO20261209    砂石 800 方      待发货`r`n"
            , Video.Root "\文档\订单列表.txt", "UTF-16")
        ; Applications: only these shortcuts are indexed, so the results don't depend on what the runner has installed
        try DirDelete(Video.AppsDir, true)
        DirCreate(Video.AppsDir)
        for shortcut in [["Visual Studio Code", Video.Code], ["记事本", A_WinDir "\System32\notepad.exe"],
                         ["计算器", A_WinDir "\System32\calc.exe"], ["Microsoft Edge", Video.Edge],
                         ["Google Chrome", A_ProgramFiles "\Google\Chrome\Application\chrome.exe"],
                         ["7-Zip File Manager", A_ProgramFiles "\7-Zip\7zFM.exe"], ["远程桌面连接", A_WinDir "\System32\mstsc.exe"]]
            if FileExist(shortcut[2])
                FileCreateShortcut(shortcut[2], Video.AppsDir "\" shortcut[1] ".lnk")
    }

    ; The app index built once with ALTRun in the background (as TakeScreenshots.ahk does), copied into each chapter's Data folder
    static AppIndexCopy => Video.AppDir "\AppIndex.ready.json"
    static PrepareAppIndex() {
        indexFile := Video.AppDir "\Data\AppIndex.json"
        Video.WriteSettings()
        started := A_TickCount
        Run('"' A_AhkPath '" "' Video.AppDir '\ALTRun.ahk" -Startup', Video.AppDir, , &pid)
        while (!FileExist(indexFile) && A_TickCount - started < 30000)
            Sleep(250)
        Sleep(500)
        try ProcessClose(pid)
        ProcessWaitClose(pid, 5)
        if FileExist(indexFile)
            FileCopy(indexFile, Video.AppIndexCopy, true)
        Video.Log("app index " (FileExist(indexFile) ? "ready" : "not written") " after " Round((A_TickCount - started) / 1000, 1) " s")
    }

    ; A desktop for the video: the runner's terminal windows hidden, the desktop (icons, "Test Mode" text) behind a wallpaper of its own,
    ; the taskbar hidden (English, and a "Start" tooltip). Dialogs the runner left open (System Properties) closed: they are active and
    ; Guard would stop at them. Recent items for the dialogs' folder panel
    static Backdrop := ""
    static PrepareDesktop() {
        for window in Video.Initial
            try {
                if WinGetProcessName(window) ~= "i)^SystemProperties" {
                    Video.Log("  closing " WinGetTitle(window) " (" WinGetProcessName(window) ")")
                    WinClose(window)
                }
            }
        for window in WinGetList("ahk_class Shell_TrayWnd")
            try WinHide(window)
        Video.HideRunner()
        backdrop := Gui("-Caption +ToolWindow -DPIScale +E0x08000000")     ; WS_EX_NOACTIVATE: never comes forward
        backdrop.BackColor := "2A3560"
        backdrop.MarginX := 0, backdrop.MarginY := 0
        if (Video.Wallpaper != "" && FileExist(Video.Wallpaper))
            backdrop.AddPicture("x0 y0 w" A_ScreenWidth " h" A_ScreenHeight, Video.Wallpaper)
        backdrop.Show("NA x0 y0 w" A_ScreenWidth " h" A_ScreenHeight)
        Video.Backdrop := backdrop
        Video.BackdropDown()
        recent := A_AppData "\Microsoft\Windows\Recent"
        DirCreate(recent)
        stamp := DateAdd(A_Now, 10, "Minutes")
        for relative in ["滨江大厦\合同\施工合同.pdf", "滨江大厦\发票\发票 2026-12 材料费.pdf", "城东学校\城东学校 周报 2026-12-04.docx"] {
            SplitPath(relative, &name)
            FileCreateShortcut(Video.Root "\" relative, recent "\" name ".lnk")
            FileSetTime(stamp := DateAdd(stamp, -1, "Minutes"), recent "\" name ".lnk")
        }
    }

    ; The runner's own terminal windows hidden (never closed); again before each search: one came back and was in the window list (w)
    static HideRunner() {
        for title in ["ahk_class CASCADIA_HOSTING_WINDOW_CLASS", "ahk_class ConsoleWindowClass", "ahk_class PseudoConsoleWindow"]
            for window in WinGetList(title)
                if Video.Has(Video.Initial, window)
                    try WinHide(window)
    }

    static BackdropDown() {
        if IsObject(Video.Backdrop)
            DllCall("SetWindowPos", "Ptr", Video.Backdrop.Hwnd, "Ptr", 1, "Int", 0, "Int", 0, "Int", 0, "Int", 0, "UInt", 0x13)   ; HWND_BOTTOM, no size / move / activate
    }

    ; Closes what a chapter opened
    static CleanDesktop() {
        for pid in Video.Pids
            try ProcessClose(pid)
        Video.Pids := []
        for title in ["ahk_class CabinetWClass", "ahk_class Notepad", "ahk_exe Code.exe", "ahk_exe msedge.exe", "ahk_exe WindowsTerminal.exe", "工作群 ahk_class AutoHotkeyGUI"]
            for window in WinGetList(title)
                if !Video.Has(Video.Initial, window)
                    try WinClose(window)
        Sleep(1500)
        for title in ["ahk_class Notepad", "ahk_exe msedge.exe", "ahk_exe Code.exe"]    ; "Save changes?" and the like
            for window in WinGetList(title)
                if !Video.Has(Video.Initial, window)
                    try WinKill(window)
        for name in ["notepad.exe", "Code.exe", "msedge.exe", "PING.EXE"]
            while ProcessExist(name)
                try ProcessClose(name)
        Video.BackdropDown()
    }

    ;---------------------------------------------------------------------------
    ; ALTRun settings and start
    ;---------------------------------------------------------------------------
    static SchemaVersion() {
        return RegExMatch(FileRead(Video.RepoDir "\Src\Core\AppSettings.ahk", "UTF-8"), "static CurrentVersion\s*:=\s*(\d+)", &m) ? Integer(m[1]) : 5
    }

    static Entry(title, kind, target) {
        SplitPath(target, , &dir)
        return Map("Title", title, "Subtitle", (kind = "folder") ? target : dir, "Kind", kind, "Arg", target, "Arguments", ""
                 , "Icon", "", "Uid", kind ":" StrLower(target))
    }

    static WriteSettings(theme := "DarkModern") {
        p := Video.Project
        settings := Map(
            "SchemaVersion", Video.SchemaVersion(),
            "General", Map("Language", "zh-CN", "LaunchAtLogin", 0, "SendToMenu", 1, "StartMenuShortcut", 0, "CheckForUpdates", 0, "Hotkey", "!Space"),
            "Window", Map("HideOnDeactivate", 1, "ShowTips", 0, "ShowPinned", 1, "ShowFrequent", 0, "ShowRecent", 1, "RecentCount", 4),
            "Keyboard", Map("CapsLock", "Mode"),
            "Appearance", Map("Theme", theme, "Density", "Normal", "Width", 760, "VisibleRows", 8, "Fade", 1),
            "Features", Map(
                "Applications", Map("Folders", [Video.AppsDir], "StoreApps", 0),
                "Calculator", Map("Currency", 1),
                "Recent", Map("Pinned", [Video.Entry("滨江大厦", "folder", p), Video.Entry("报价单.xlsx", "file", p "\报价单.xlsx")]),
                "FileSearch", Map("UseEverything", 0, "ScopeFolders", [Video.Root], "InDefaultResults", 0,
                                  "TypeFilters", ["doc = doc docx xls xlsx pdf txt md", "pdf = pdf", "pic = jpg jpeg png", "cad = dwg dxf"]),
                "Clipboard", Map("LocalFiles", 0),
                "LargeType", Map("Enabled", 1),
                "ContextMenu", Map("Enabled", 1)
            ),
            "Extensions", Map(
                "QuickSwitch", Map("RecentFolders", 3, "Favorites", [Video.Root, p]),
                "TypeToSearch", Map("Enabled", 1)
            ),
            "CustomCommands", [
                Map("Title", "Ping", "Type", "Command", "Target", "cmd.exe", "Arguments", "/k ping {query}", "Keyword", "ping"),
                Map("Title", "ERP 查订单", "Type", "Url", "Target", "http://erp.example.test:8017/order.html?po={query}", "Arguments", "", "Keyword", "erp", "ContentTypes", "订单号"),
                Map("Title", "用 VS Code 打开", "Type", "File", "Target", Video.Code, "Arguments", "", "Keyword", "", "ContentTypes", "Markdown"),
                Map("Title", "ALTRun 脚本库", "Type", "Url", "Target", "https://zhugecaomao.github.io/ALTRun/#scripts", "Arguments", "", "Keyword", "jb")
            ],
            "ContentTypes", [Map("Name", "订单号", "Kind", "Text", "Pattern", "^PO\d{8}$"), Map("Name", "Markdown", "Kind", "File", "Pattern", "md")],
            "Snippets", [
                Map("Name", "今天的日期", "Keyword", "today", "Text", "{date}", "AutoExpand", 1),
                Map("Name", "地址", "Keyword", "addr", "Text", "示例市滨江区示例路 88 号`r`n滨江大厦项目部 2 楼`r`n邮编 100000", "AutoExpand", 1),
                Map("Name", "签名", "Keyword", "sig", "Text", "此致`r`n敬礼`r`n`r`n王工 | 滨江大厦项目部`r`n{date}", "AutoExpand", 1)
            ]
        )
        try DirDelete(Video.AppDir "\Data", true)
        DirCreate(Video.AppDir "\Data")
        if FileExist(Video.AppIndexCopy)
            FileCopy(Video.AppIndexCopy, Video.AppDir "\Data\AppIndex.json", true)
        FileAppend(JSON.Stringify(settings, 4), Video.AppDir "\Data\ALTRun.json", "UTF-8")
        ; recent items in the empty search box, and searches Ctrl+Up brings back (newest first)
        recent := [Video.Entry("滨江大厦 周报 2026-12-04.docx", "file", p "\报告\滨江大厦 周报 2026-12-04.docx")
                 , Video.Entry("图纸", "folder", p "\图纸")
                 , Video.Entry("会议纪要.docx", "file", p "\会议纪要.docx")]
        FileAppend(JSON.Stringify(Map("Picks", Map(), "QueryPicks", Map(), "Recent", recent
            , "History", ["报价单", "g python 教程", "cad 平面图", "w 城东"])), Video.AppDir "\Data\Knowledge.json", "UTF-8")
        ; clipboard history: a few texts copied earlier
        entries := [], stamp := A_Now
        for text in ["滨江大厦 12 月进度会改到周四下午三点", "王经理 电话 138 0013 8000", Video.Project "\报告", "PO20261207 水泥 300 吨",
                     "请在周五前把图纸会审意见发给设计院", "https://github.com/zhugecaomao/ALTRun"]
            entries.Push(Map("Text", text, "Time", stamp := DateAdd(stamp, -7, "Minutes"), "App", "notepad.exe"))
        FileAppend(JSON.Stringify(Map("Entries", entries)), Video.AppDir "\Data\ClipboardHistory.json", "UTF-8")
    }

    ; Starts ALTRun with fresh settings and data (prepare: changes them first) and hides its search window and start-up notice
    static Launch(theme := "DarkModern", prepare := "") {
        Video.WriteSettings(theme)
        if IsObject(prepare)
            prepare()
        Run('"' A_AhkPath '" "' Video.AppDir '\ALTRun.ahk"', Video.AppDir, , &pid)
        Video.Pid := pid
        if (hud := WinWait("ALTRun HUD ahk_pid " pid, , 15))
            try WinHide(hud)
        hwnd := Video.SearchWindow()
        Sleep(4000)                                                         ; the file index, icons, warm-up
        SendLevel(1), Send("{Esc}"), SendLevel(0)
        Video.Hidden(hwnd, 3)
        Sleep(800)
    }

    ; Today's exchange rates as ALTRun's cache (it reads Frankfurter's reply as it is): its own download comes 90 s after start-up
    static Rates() {
        try {
            Download("https://api.frankfurter.dev/v2/rates?base=EUR", Video.AppDir "\Data\Currency.json")
            Video.Log("  exchange rates downloaded")
        } catch as e
            Video.Log("  exchange rates not downloaded: " e.Message)
    }

    static Close() {
        if Video.Pid
            try ProcessClose(Video.Pid)
        try ProcessWaitClose(Video.Pid, 5)
        Video.Pid := 0
        Sleep(500)
    }

    ;---------------------------------------------------------------------------
    ; 01 呼出和搜索: open programs by name, pinyin initials, learned ranking, pinned / recent, window switching
    ;---------------------------------------------------------------------------
    static Ch01() {
        Video.Launch()
        city := Video.Explorer(Video.Root "\城东学校")                     ; windows to switch to later
        Video.Place(city, 700, 260, 1100, 700)                              ; behind the windows opened later, not minimized: on the runner
                                                                            ; switching to a minimized Explorer left it behind (not looked into)
        Run('"' A_AhkPath '" "' A_ScriptDir '\FakeChat.ahk"', , , &pid), Video.Pids.Push(pid)
        if (chat := WinWait("工作群 ahk_class AutoHotkeyGUI", , 10))
            WinMinimize(chat)
        Sleep(1000)
        Video.Begin("01")
        Sleep(1200)

        Video.Shot("01-2")
        win := Video.Show()
        Video.FocusSearch(win, 1)
        Video.Type("vsc"), Sleep(1400)
        Video.Key("Enter")
        Video.Focus()
        code := Video.WaitWindow("Visual Studio Code ahk_exe Code.exe", 60)
        Video.Place(code, 120, 60, 1500, 880)
        Sleep(3000), Video.CutEnd()
        Sleep(1500)

        Video.Shot("01-3")
        win := Video.Show()
        Video.FocusSearch(win, 2)
        Video.Highlight("pinyin")
        Video.Type("js", 220), Sleep(1500)
        Video.Key("↓"), Sleep(600)
        Video.Key("Enter")
        Video.Focus()
        note := Video.WaitWindow("ahk_class Notepad", 20)
        Video.Place(note, 520, 200, 1000, 620)
        Sleep(800), Video.CutEnd()
        Sleep(1200)

        Video.Shot("01-4")
        win := Video.Show()
        Video.FocusSearch(win, 2)
        Video.Type("js", 220), Sleep(2500)
        Video.Key("Esc"), Sleep(600)

        Video.Shot("01-5")
        win := Video.Show()
        Video.Highlight("empty")
        Video.FocusSearch(win, 6)
        Sleep(2500)
        Video.Key("Ctrl+1")                                                 ; pinned first: 滨江大厦 (Ctrl+2 is 报价单.xlsx)
        Video.Focus()
        project := Video.WaitWindow("滨江大厦 ahk_class CabinetWClass", 15)
        Video.Place(project, 260, 120, 1400, 820)
        Sleep(800), Video.CutEnd()
        Sleep(1500)

        Video.Shot("01-6")
        win := Video.Show()
        Video.FocusSearch(win, 6)
        Video.Type("w "), Sleep(2000)
        Video.Type("城东", 250), Sleep(1500)
        Video.Key("Enter")
        Video.Focus()
        if !WinWaitActive(city, , 5)
            Video.Log("  城东学校 not active after the switch")
        Sleep(2000)
        Video.End()
    }

    ;---------------------------------------------------------------------------
    ; 02 找文件: file search, type filter, browsing folders, Type to Search in Explorer, drag to a chat, Ctrl+Up
    ;---------------------------------------------------------------------------
    static Ch02() {
        Video.Launch()
        project := Video.Explorer(Video.Project)
        Video.Place(project, 80, 100, 1150, 760)
        Run('"' A_AhkPath '" "' A_ScriptDir '\FakeChat.ahk"', , , &pid), Video.Pids.Push(pid)
        chat := WinWait("工作群 ahk_class AutoHotkeyGUI", , 10)
        if !chat
            throw Error("the chat window didn't open")
        Video.Place(chat, 1290, 80, 600, 915)
        Video.Activate(project)
        Video.Begin("02", true)
        MouseMove(1700, 1000, 0)
        Sleep(1200)

        Video.Shot("02-2")
        win := Video.Show()
        Video.FocusSearch(win, 4)
        Video.Highlight("files")
        Video.Key("Space"), Sleep(400)
        Video.Type("平面图", 220), Sleep(2200)

        Video.Shot("02-3")
        Video.Key("Esc"), Video.Hidden(win, 3), Sleep(300)
        win := Video.Show()
        Video.Type("pdf 发票", 180), Sleep(2400)

        Video.Shot("02-4")
        Video.Clear()
        Video.Type(Video.Root "\滨", 70), Sleep(1500)
        Video.Key("Tab"), Sleep(1800)
        Video.Type("图", 200), Sleep(1500)
        Video.Key("Backspace"), Sleep(700)
        Video.Key("Backspace"), Sleep(1800)
        Video.Key("Esc"), Video.Hidden(win, 3)

        Video.Shot("02-5")
        Video.Activate(project)
        Video.FileList(project)
        Video.Focus(project, 20)
        Sleep(800)
        Video.Type("hy", 250)
        panel := WinWait("ALTRun Type to Search ahk_pid " Video.Pid, , 8)
        if !panel
            throw Error("Type to Search panel not shown")
        Sleep(2500)
        Video.Key("Esc"), Sleep(800)

        Video.Shot("02-6")
        Video.Focus()
        win := Video.Show()
        Video.Key("Space"), Sleep(400)
        Video.Type("周报", 220), Sleep(1800)
        row := Video.Row(win, 1)
        Video.Glide(row.X, row.Y, 700), Sleep(300)
        Click("Down"), Sleep(200)
        Video.Glide(row.X + 60, row.Y + 40, 300)                            ; starts the drag (ALTRun hides its window)
        r := Video.Rect(chat)
        Video.Glide(r.X + r.W // 2, r.Y + r.H // 2, 900), Sleep(300)
        Click("Up")
        Sleep(3500)
        MouseMove(1700, 1000, 0)

        Video.Shot("02-7")
        win := Video.Show()
        Video.FocusSearch(win, 3)
        Video.Type("g py", 200), Sleep(900)
        Video.Key("Ctrl+↑", "^{Up}"), Sleep(2200)
        Video.Key("Esc"), Sleep(500)
        Video.Focus()
        Video.End()
    }

    ;---------------------------------------------------------------------------
    ; 03 操作面板: → and its actions (pinyin filter), Alt+Enter, Shift+→ (Windows context menu), Insert
    ;---------------------------------------------------------------------------
    static Ch03() {
        Video.Launch()
        Video.Begin("03")
        Sleep(1000)

        Video.Shot("03-2")
        win := Video.Show()
        Video.FocusSearch(win, 8)
        Video.Key("Space"), Sleep(300)
        Video.Type("进度报告", 200), Sleep(1800)
        Video.Key("→"), Sleep(2200)
        Video.Type("zd", 250), Sleep(1500)
        Video.Key("Enter")
        Video.Focus()
        term := Video.WaitWindow("ahk_exe WindowsTerminal.exe", 20)
        Video.Place(term, 300, 160, 1300, 700)
        Sleep(500), Video.CutEnd()
        Sleep(2200)
        try WinClose(term)
        Sleep(800)

        Video.Shot("03-3")
        win := Video.Show()
        Video.FocusSearch(win, 4)
        Video.Key("Space"), Sleep(300)
        Video.Type("施工合同", 200), Sleep(1800)
        Video.Key("Alt+Enter")
        Video.Focus()
        Sleep(2500)

        Video.Shot("03-4")
        win := Video.Show()
        Video.Key("Space"), Sleep(300)
        Video.Type("施工合同", 120), Sleep(1500)
        Video.Key("Shift+→")
        popup := WinWait("ahk_class #32768", , 5)
        if popup
            Video.Focus(Video.Around([Video.Rect(win), Video.Rect(popup)]))
        Sleep(3500)
        Video.Key("Esc"), Sleep(400)
        Video.Raw("{Esc}"), Sleep(600)
        Video.Focus()

        Video.Shot("03-5")
        win := Video.Show()
        Video.FocusSearch(win, 8)
        Video.Type(Video.Project "\图纸\", 50), Sleep(1800)
        Loop 3
            Video.Key("Insert"), Sleep(600)
        Sleep(800)
        Video.Key("→"), Sleep(2500)
        Video.Key("Esc"), Sleep(400)
        Video.Key("Esc"), Sleep(600)
        Video.Focus()
        Video.End()
    }

    static Around(rects) {
        left := 99999, top := 99999, right := -99999, bottom := -99999
        for r in rects
            left := Min(left, r.X), top := Min(top, r.Y), right := Max(right, r.X + r.W), bottom := Max(bottom, r.Y + r.H)
        return {X: left, Y: top, W: right - left, H: bottom - top}
    }

    ;---------------------------------------------------------------------------
    ; 04 对话框: Ctrl+G jumps to the open Explorer folder, the folder panel, Ctrl+D date stamp when renaming
    ;---------------------------------------------------------------------------
    static Ch04() {
        Video.Launch()
        drawings := Video.Explorer(Video.Project "\图纸")
        Video.Place(drawings, 980, 80, 900, 640)
        note := Video.Notepad()
        Video.Place(note, 60, 60, 900, 600)
        Video.Activate(note)
        Video.Type("图纸会审意见`n1. 一层楼梯间尺寸和结构图不一致`n", 15)
        Video.Activate(drawings)
        Video.Activate(note)
        Video.Begin("04", true)
        MouseMove(1700, 1000, 0)
        Sleep(1000)

        Video.Shot("04-2")
        Video.Key("Ctrl+Shift+S")
        dialog := WinWait("ahk_class #32770", , 20)
        if !dialog
            throw Error("Save As didn't open")
        WinMove(Round(240 * Video.Scale / 1.5), Round(60 * Video.Scale / 1.5), , , dialog)
        panel := WinWait("ALTRun Quick Switch ahk_pid " Video.Pid, , 8)
        Sleep(1800)
        Video.Focus(panel ? Video.Around([Video.Rect(dialog), Video.Rect(panel)]) : dialog)
        Sleep(1000)
        Video.Highlight("quickswitch")
        Video.Key("Ctrl+G"), Sleep(2800)

        Video.Shot("04-3")
        if panel {
            ControlGetPos(&cx, &cy, &cw, &ch, "SysListView321", panel)
            WinGetClientPos(&px, &py, , , panel)
            rowH := Round(19.5 * Video.Scale)
            Video.ClickAt(px + cx + cw // 4, py + cy + rowH * 3 + rowH // 2, 800)   ; the fourth row: a recent folder
            Sleep(2500)
            Video.ClickAt(px + cx + cw // 4, py + cy + rowH * 4 + rowH // 2, 500)
            Sleep(2500)
        }
        Video.Key("Esc"), Sleep(800)
        Video.Focus()

        Video.CutStart()                                                    ; Notepad's "Save changes?" and the next window opening: left out
        try WinClose(note)
        Sleep(500)
        try Video.Raw("n")                                                       ; Don't save
        Sleep(500)
        project := Video.Explorer(Video.Project, "报价单.xlsx")
        Video.Place(project, 260, 120, 1400, 820)
        Video.Activate(project)
        Video.FileList(project)
        Video.CutEnd()
        Video.Shot("04-4")
        Sleep(1200)
        Video.Focus(project, 20)
        Video.Key("F2"), Sleep(1200)
        Video.Key("Ctrl+D"), Sleep(1500)
        Video.Key("Enter"), Sleep(2500)
        Video.Focus()
        Video.End()
    }

    ;---------------------------------------------------------------------------
    ; 05 剪贴板和片段: clipboard history, pin, snippets, large type, web search keywords
    ;---------------------------------------------------------------------------
    static Ch05() {
        Video.Launch()
        note := Video.Notepad(Video.Root "\文档\回复王经理.txt")
        Video.Place(note, 160, 200, 1100, 700)
        Video.Activate(note)
        Video.Raw("^{End}")
        Video.Begin("05")
        Sleep(1000)

        Video.Shot("05-2")
        Video.Key("Ctrl+Alt+C")
        win := Video.SearchWindow()
        Video.Highlight("clipboard")
        Video.Focus(Video.Around([Video.Rect(win), Video.Rect(note)]))
        Sleep(1500)
        Video.Type("电话", 250), Sleep(1500)
        Video.Key("Enter"), Sleep(1800)

        Video.Shot("05-3")
        Video.Key("Ctrl+Alt+C")
        win := Video.SearchWindow()
        Sleep(800)
        Video.Key("↓"), Video.Key("↓"), Sleep(500)
        Video.Key("→"), Sleep(1500)
        Video.Type("zd", 250), Sleep(1000)
        Video.Key("Enter"), Sleep(1500)
        Video.Key("Ctrl+Alt+C")
        win := Video.SearchWindow()
        Sleep(2200)
        Video.Key("Esc"), Sleep(600)

        Video.Shot("05-4")
        Video.Activate(note)
        Video.Focus(note)
        Video.Highlight("snippet")
        Video.Raw("{Enter}"), Video.Type("地址: ", 150), Video.Type(";addr", 180), Sleep(1800)
        Video.Raw("{Enter 2}"), Sleep(300)
        Video.Type(";sig", 180), Sleep(2500)

        Video.Shot("05-5")
        Video.Focus()
        Video.Key("Ctrl+Alt+C")
        win := Video.SearchWindow()
        Video.Type("138", 200), Sleep(1200)
        Video.Key("Ctrl+L"), Sleep(3000)
        Video.Key("Esc"), Sleep(800)
        if WinActive("ALTRun ahk_pid " Video.Pid)
            Video.Key("Esc"), Sleep(500)

        Video.Shot("05-6")
        win := Video.Show()
        Video.FocusSearch(win, 3)
        Video.Type("g autohotkey 教程", 110), Sleep(1800)
        Video.Clear()
        Video.Type("bd 滨江大厦", 180), Sleep(2200)
        Video.Key("Esc"), Sleep(500)
        Video.Focus()
        Video.End()
    }

    ;---------------------------------------------------------------------------
    ; 06 自己的命令: Send to → keyword, a command with an argument, selected text → ERP, selected files → VS Code
    ;---------------------------------------------------------------------------
    static Ch06() {
        Video.Launch()
        root := Video.Explorer(Video.Root, "滨江大厦")
        Video.Place(root, 200, 100, 1300, 780)
        Video.Activate(root)
        Video.Begin("06", true)
        MouseMove(1700, 1000, 0)
        Sleep(1000)

        Video.Shot("06-2")
        Video.WaitFile(RegExReplace(A_StartMenu, "\\Start Menu$", "\SendTo") "\ALTRun.lnk", 5000)   ; written at start-up (SendToMenu)
        view := Video.FileList(root)
        Video.Focus(root, 20)
        PostMessage(0x7B, view, -1, , view)                                 ; WM_CONTEXTMENU at the selection (see TakeScreenshots.ahk SendTo)
        if !WinWait("ahk_class #32768", , 4) {
            Video.Raw("+{F10}")
            if !WinWait("ahk_class #32768", , 5)
                throw Error("context menu not shown")
        }
        Sleep(1500)
        Video.Raw("n"), Sleep(1500)                                              ; Se&nd to: ALTRun is selected first
        Video.Key("Enter")
        editor := WinWait("自定义命令 ahk_pid " Video.Pid, , 10)
        if !editor
            throw Error("the command editor didn't open")
        Video.Focus(editor)
        Sleep(1500)
        keyword := Video.EditAfter(editor, "关键字")
        ControlFocus(keyword)
        Sleep(400)
        Video.Type("bj", 300), Sleep(1200)
        Video.Key("Enter"), Sleep(1800)
        Video.Focus()
        try WinClose(root)
        Sleep(800)
        win := Video.Show()
        Video.FocusSearch(win, 3)
        Video.Type("bj", 250), Sleep(1500)
        Video.Key("Enter")
        Video.Focus()
        project := Video.WaitWindow("滨江大厦 ahk_class CabinetWClass", 15)
        Video.Place(project, 260, 120, 1400, 820)
        Sleep(800), Video.CutEnd()
        Sleep(1500)
        try WinClose(project)

        Video.Shot("06-3")
        win := Video.Show()
        Video.FocusSearch(win, 3)
        Video.Type("ping 127.0.0.1", 110), Sleep(1500)
        Video.Key("Enter")
        Video.Focus()
        term := Video.WaitWindow("ahk_exe WindowsTerminal.exe", 20)
        Video.Place(term, 300, 160, 1300, 700)
        Video.CutEnd()
        Sleep(4500)
        try WinClose(term)
        Sleep(600)

        Video.Shot("06-4")
        orders := Video.Notepad(Video.Root "\文档\订单列表.txt")
        Video.Place(orders, 160, 160, 1150, 620)
        Video.Activate(orders)
        Video.Raw("^{Home}{Down 3}{Home}"), Sleep(400)
        Video.Focus(orders)
        Sleep(800)
        Video.Raw("+{Right 10}"), Sleep(1200)
        Video.Highlight("selection")
        Video.Key("Ctrl+Alt+\", "^!\")
        win := Video.SearchWindow()
        Video.Focus(Video.Around([Video.Rect(win), Video.Rect(orders)]))
        Sleep(2500)
        Video.Key("Enter")
        Video.Focus()
        edge := Video.WaitWindow("ahk_exe msedge.exe", 40)
        Video.Place(edge, 160, 60, 1600, 900)
        Sleep(2500), Video.CutEnd()
        Sleep(3000)
        try WinClose(edge)
        try WinClose(orders)
        Sleep(800)

        Video.Shot("06-5")
        notes := Video.Explorer(Video.Root "\笔记")
        Video.Place(notes, 260, 120, 1300, 760)
        Video.Activate(notes)
        Video.FileList(notes)
        Video.Focus(notes, 20)
        Sleep(800)
        Video.Key("Ctrl+A"), Sleep(1000)                                  ; the two .md files
        Video.Key("Ctrl+Alt+\", "^!\")
        win := Video.SearchWindow()
        Video.Focus(Video.Around([Video.Rect(win), Video.Rect(notes)]))
        Sleep(2500)
        Video.Key("Enter")
        Video.Focus()
        code := Video.WaitWindow("Visual Studio Code ahk_exe Code.exe", 60)
        Video.Place(code, 120, 60, 1600, 900)
        Sleep(3000), Video.CutEnd()
        Sleep(3000)
        Video.End()
    }

    ; The Edit after the label with this text in a window of ALTRun (an ItemEditor field)
    static EditAfter(window, label) {
        found := false
        for ctrl in WinGetControlsHwnd(window) {
            cls := WinGetClass(ctrl)
            if (!found && cls = "Static" && Trim(ControlGetText(ctrl)) = label)
                found := true
            else if (found && cls = "Edit")
                return ctrl
        }
        throw Error("no box after " label)
    }

    ;---------------------------------------------------------------------------
    ; 07 小工具: calculator, conversions, CapsLock (Chinese / English), system commands, world clock
    ;---------------------------------------------------------------------------
    static Ch07() {
        Video.Launch(, () => Video.Rates())
        Sleep(1000)
        Video.Begin("07")
        Sleep(1000)

        Video.Shot("07-2")
        win := Video.Show()
        Video.FocusSearch(win, 3)
        Video.Type("12*(3+4)", 160), Sleep(1800)
        Video.Key("Enter"), Sleep(1800)

        Video.Shot("07-3")
        win := Video.Show()
        Video.FocusSearch(win, 3)
        Video.Highlight("convert")
        Video.Type("5 ft to m", 130), Sleep(1800)
        Video.Clear()
        Video.Type("3 亩 to m2", 150), Sleep(1800)
        Video.Clear()
        Video.Type("100 usd to cny", 120), Sleep(2200)
        Video.Key("Esc"), Sleep(500)

        Video.Shot("07-4")
        note := Video.Notepad()
        Video.Place(note, 360, 200, 1200, 560)
        Video.Activate(note)
        PostMessage(0x50, 0, 0x08040804, , note)                            ; WM_INPUTLANGCHANGEREQUEST: Chinese (Simplified), Microsoft Pinyin
        Sleep(1200)
        Video.ImeChinese(note)
        area := Video.Rect(note)
        Video.Focus({X: area.X, Y: area.Y, W: area.W, H: Round(300 * Video.Scale / 1.5)})   ; the lines typed and the candidate window under them
        Sleep(800)
        Video.Pinyin("jintian"), Sleep(1000)
        Video.Caps(80), Sleep(800)
        Video.Type(" meeting ", 140), Sleep(800)
        Video.Caps(80), Sleep(800)
        Video.Pinyin("kaihui"), Sleep(1200)
        Video.Caps(900), Sleep(1000)                                        ; held: Caps Lock on
        Video.Type(" ABC", 160), Sleep(800)
        Video.Caps(900), Sleep(1500)
        Video.Focus()
        PostMessage(0x50, 0, 0x04090409, , note)                            ; English again
        Sleep(500)
        Video.CutStart()
        try WinClose(note)
        Sleep(500)
        try Video.Raw("n")
        Sleep(500)
        Video.CutEnd()

        Video.Shot("07-5")
        win := Video.Show()
        Video.FocusSearch(win, 3)
        Video.Type("lock", 160), Sleep(1800)
        Video.Clear()
        Video.Type("回收站", 220), Sleep(1800)
        Video.Key("Esc"), Sleep(500)

        Video.Shot("07-6")
        win := Video.Show()
        Video.FocusSearch(win, 8)
        Video.Type("tz", 200), Sleep(3500)
        Video.Key("Esc"), Sleep(500)
        Video.Focus()
        Video.End()
    }

    ; Pinyin typed into Microsoft Pinyin, then Space picks the first candidate (real keys, not text: the IME takes them)
    static Pinyin(letters) {
        Video.Guard()
        SendLevel(1)
        for char in StrSplit(letters)
            Send(char), Sleep(130 + Random(-30, 40))
        Sleep(500)
        Send("{Space}")
        SendLevel(0)
    }

    ; Microsoft Pinyin in the window set to Chinese mode (open, IME_CMODE_NATIVE), whatever mode it started in
    static ImeChinese(hwnd) {
        ime := DllCall("imm32\ImmGetDefaultIMEWnd", "Ptr", hwnd, "Ptr")
        if !ime
            return Video.Log("  no IME window")
        control(command, value := 0) {
            result := 0
            DllCall("SendMessageTimeoutW", "Ptr", ime, "UInt", 0x283, "Ptr", command, "Ptr", value, "UInt", 2, "UInt", 300, "Ptr*", &result)   ; WM_IME_CONTROL
            return result
        }
        layout := DllCall("GetKeyboardLayout", "UInt", DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "Ptr", 0, "UInt"), "Ptr") & 0xFFFFFFFF
        conv := control(1)                                                  ; IMC_GETCONVERSIONMODE
        control(6, 1), control(2, conv | 1)                                 ; IMC_SETOPENSTATUS, IMC_SETCONVERSIONMODE
        Video.Log(Format("  IME: layout {:08X}, open {}, conv 0x{:X} (was 0x{:X})", layout, control(5), control(1), conv))
    }

    ; CapsLock pressed for ms (short: switches Chinese / English; held: Caps Lock), as a person presses it (ALTRun ignores taps under 25 ms)
    static Caps(ms) {
        Video.Guard()
        Video.Mark("key", "CapsLock")
        SendLevel(1)
        Send("{CapsLock down}"), Sleep(ms), Send("{CapsLock up}")
        SendLevel(0)
        Sleep(300)
    }

    ;---------------------------------------------------------------------------
    ; 08 脚本: translate as you type, QR code, the script library page
    ;---------------------------------------------------------------------------
    static Ch08() {
        Video.Launch()
        Video.Begin("08")
        Sleep(1000)

        Video.Shot("08-2")
        win := Video.Show()
        Video.FocusSearch(win, 4)
        Video.Type("fy ", 180)
        Video.Highlight("translate")
        Video.Type("今天下午三点开会", 260), Sleep(3500)
        Video.Key("Enter"), Sleep(1500)

        Video.Shot("08-3")
        win := Video.Show()
        Video.FocusSearch(win, 3)
        Video.Type("qr https://github.com/zhugecaomao/ALTRun", 45), Sleep(1500)
        Video.Key("Enter")
        Video.Focus()
        qr := WinWait("ahk_class AutoHotkeyGUI", "", 10, "ALTRun")
        Sleep(3500)
        if qr
            try WinClose(qr)
        Sleep(800)

        Video.Shot("08-4")
        win := Video.Show()
        Video.FocusSearch(win, 3)
        Video.Type("jb", 250), Sleep(1500)
        Video.Key("Enter")
        Video.Focus()
        edge := Video.WaitWindow("ahk_exe msedge.exe", 40)
        Video.Place(edge, 120, 50, 1680, 940)
        Sleep(4000), Video.CutEnd()
        Sleep(1500)
        Loop 6
            Video.Raw("{WheelDown}"), Sleep(250)
        Sleep(2500)
        Video.End()
    }

    ;---------------------------------------------------------------------------
    ; 09 结尾: themes, Preferences pages, winget
    ;---------------------------------------------------------------------------
    static Ch09() {
        Video.Begin("09", true)
        MouseMove(1700, 1000, 0)
        Video.Shot("09-1")
        for theme in ["DarkModern", "LightModern", "Midnight", "Frost"] {
            Video.CutStart()
            Video.Close()
            Video.Launch(theme)
            Video.CutEnd()
            win := Video.Show(theme = "DarkModern")
            if (theme = "DarkModern")
                Video.FocusSearch(win, 6)
            Sleep(2600)                                                     ; the empty box: pinned and recent items show each theme best
            SendLevel(1), Send("{Esc}"), SendLevel(0)
            Video.Hidden(win, 3)
        }
        Video.Focus()

        Video.Shot("09-2")
        Video.CutStart()
        Video.Close()
        Video.WriteSettings()
        Run('"' A_AhkPath '" "' Video.AppDir '\ALTRun.ahk" -Preferences General', Video.AppDir, , &pid)
        Video.Pid := pid
        prefs := WinWait("ALTRun ahk_class AutoHotkeyGUI ahk_pid " pid, , 15)
        if !prefs
            throw Error("Preferences didn't open")
        Sleep(2500)
        Video.CutEnd()
        Video.Focus(prefs)
        WinGetClientPos(&px, &py, , , prefs)
        k := Video.Scale
        for y in [103, 206, 355, 527]                                       ; Keyboard, File Search, Custom Commands, Date Stamp (100% positions)
            Video.ClickAt(px + Round(75 * k), py + Round(y * k), 600), Sleep(1500)
        Video.Focus()
        Video.Key("Esc"), Sleep(800)

        Video.Shot("09-3")
        ; in the projects folder, without PowerShell's banner and the runner's user name in the prompt
        Run("wt.exe -d `"" Video.Root "`" pwsh.exe -NoLogo -NoExit -Command `"function prompt { 'PS ' + (Get-Location).Path + '> ' }`"")
        term := Video.WaitWindow("ahk_exe WindowsTerminal.exe", 20)
        Video.Place(term, 300, 200, 1300, 600)
        Sleep(1500)
        Video.Activate(term)
        loop 4                                                              ; larger text
            Video.Raw("^="), Sleep(150)
        Sleep(800), Video.CutEnd()
        Video.Focus(term)
        Video.Type("winget install zhugecaomao.ALTRun", 90), Sleep(3000)
        Video.Focus()
        Video.End()
    }

    ;---------------------------------------------------------------------------
    static WaitFile(path, ms) {
        start := A_TickCount
        while (A_TickCount - start < ms) {
            if FileExist(path)
                return true
            Sleep(50)
        }
        return false
    }

    ; What is on screen when a chapter fails
    static Diagnose() {
        try {
            active := WinExist("A")
            Video.Log("  active: [" WinGetClass(active) "] " WinGetTitle(active) " (" WinGetProcessName(active) ")")
        }
        for window in WinGetList() {
            try {
                if DllCall("IsWindowVisible", "Ptr", window) && WinGetTitle(window) != ""
                    Video.Log("  window: [" WinGetClass(window) "] " WinGetTitle(window) " (" WinGetProcessName(window) ")")
            }
        }
    }

    static Log(text) => FileAppend(FormatTime(, "HH:mm:ss") " " text "`n", "*", "UTF-8")

    static _FullPath(path) {
        size := DllCall("GetFullPathName", "Str", path, "UInt", 0, "Ptr", 0, "Ptr", 0, "UInt")
        buf := Buffer(size * 2)
        DllCall("GetFullPathName", "Str", path, "UInt", size, "Ptr", buf, "Ptr", 0)
        return StrGet(buf)
    }
}
