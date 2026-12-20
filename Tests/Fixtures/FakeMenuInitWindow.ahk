;===============================================================================
; FakeMenuInitWindow.ahk - for tests: a window in another process that sets its menu states only when a submenu opens
; (WM_INITMENUPOPUP), as all MFC programs do, for Menu Search (MenuProvider) (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Edit: Paste, grayed out until the Edit menu is told it opens; each time it is, its position is added to the file in the first
; argument ("init 0"), and Paste is enabled. A command picked (WM_COMMAND from the menu) is added as its name. The test grays Paste
; out again by posting WM_APP + 1. Started by the tests; exits by itself after 20 s.
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon

log := A_Args[1]
edit := Menu(), edit.Add("&Paste", (name, *) => FileAppend(name "`n", log, "UTF-8")), edit.Disable("&Paste")
bar := MenuBar(), bar.Add("&Edit", edit)
g := Gui("+ToolWindow", "ALTRun Fake Menu Init Window")
g.MenuBar := bar
OnMessage(0x117, Init)                                                      ; WM_INITMENUPOPUP
OnMessage(0x8001, (*) => edit.Disable("&Paste"))                            ; WM_APP + 1: grayed out again
g.Show("NA x0 y0 w240 h80")
SetTimer(() => ExitApp(), -20000)

Init(wParam, lParam, msg, hwnd) {
    if (hwnd != g.Hwnd || wParam != edit.Handle)
        return
    FileAppend("init " (lParam & 0xFFFF) "`n", log, "UTF-8")
    edit.Enable("&Paste")
}
