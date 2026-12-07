;===============================================================================
; FakeChat.ahk - a made-up team chat window for the promo video (chapter 02: a file dragged from ALTRun's results into a chat)
;-------------------------------------------------------------------------------
; Looks like a simple chat; files dropped on it appear as a message with the file name and size, and a colleague answers.
; Not any real chat program: no names, logos or look of one.
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon

chat := Gui("+Resize -MaximizeBox", "工作群")
chat.BackColor := "1E1F22"                                                ; dark, like the desktop in the video
chat.MarginX := 0, chat.MarginY := 0
chat.SetFont("s11", "Microsoft YaHei UI")
header := chat.AddText("x0 y0 w400 h52 +0x200 Background2563EB cWhite", "    滨江大厦 项目组 (5)")
header.SetFont("s12 bold")
y := 70
Message("李工", "早, 今天下午去现场看一下楼梯间", false)
Message("陈经理", "@王工 上周的周报能发一下吗?", false)
input := chat.AddEdit("x12 w376 h36 y" 560 " Background2B2D31 cE5E7EB -E0x200", "")
DllCall("dwmapi\DwmSetWindowAttribute", "Ptr", chat.Hwnd, "UInt", 20, "Int*", 1, "UInt", 4)   ; DWMWA_USE_IMMERSIVE_DARK_MODE: a dark title bar
chat.OnEvent("DropFiles", Dropped)
chat.OnEvent("Size", Resized)
chat.Show("w400 h610")
return

; A message bubble: name above, text in a box (dark gray on the left, blue on the right for "me")
Message(name, text, mine, file := "") {
    global y
    width := 270
    x := mine ? 400 - width - 16 : 16
    if !mine {
        label := chat.AddText("x" x " y" y " w" width " c9CA3AF", name)
        label.SetFont("s9")
        y += 22
    }
    lines := file != "" ? 2 : Ceil(StrLen(text) / 15)
    h := 14 + lines * 24
    bubble := chat.AddText("x" x " y" y " w" width " h" h " Background" (mine ? "2563EB" : "2B2D31"), "")
    body := chat.AddText("x" (x + 12) " y" (y + 7) " w" (width - 24) " h" (h - 14) " BackgroundTrans" (mine ? " cWhite" : " cE5E7EB"), file != "" ? text "`n" file : text)
    y += h + 14
}

Dropped(guiObj, ctrl, files, x, y2) {
    for path in files {
        SplitPath(path, &name)
        size := FileGetSize(path)
        Message("我", name, true, size < 1024 ? "文件 · " Max(size, 18) " KB" : "文件 · " Round(size / 1024) " KB")
    }
    WinRedraw(chat)
    SetTimer(Answer, -1800)
}

Answer() {
    Message("陈经理", "收到, 谢谢!", false)
    WinRedraw(chat)
}

Resized(guiObj, minMax, w, h) {
    try header.Move(, , w)
    try input.Move(12, h - 50, w - 24)
}
