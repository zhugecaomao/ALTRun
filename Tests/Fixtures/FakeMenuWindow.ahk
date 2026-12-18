;===============================================================================
; FakeMenuWindow.ahk - for tests: a window with a standard menu bar in another process, for Menu Search (MenuProvider) (AutoHotkey v2)
;-------------------------------------------------------------------------------
; File: Open (Ctrl+O), Save As..., Recent > Report.txt, Print (grayed out); 视图(&V): Word Wrap (checked), Copy && Paste,
; Zoom In (Ctrl+=; owner-drawn with a text, as all of Total Commander's), an owner-drawn item without a text; Gone (a grayed-out submenu). A command picked (WM_COMMAND from the menu) is added to the file in its first argument, one per line.
; Started by the tests; exits by itself after 20 s.
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon

picked := (name, *) => FileAppend(name "`n", A_Args[1], "UTF-8")
fileMenu := Menu(), fileMenu.Add("&Open`tCtrl+O", picked), fileMenu.Add("Save &As...", picked), fileMenu.Add()
recent := Menu(), recent.Add("Report.txt", picked), fileMenu.Add("&Recent", recent)
fileMenu.Add("&Print", picked), fileMenu.Disable("&Print")
view := Menu(), view.Add("&Word Wrap", picked), view.Check("&Word Wrap"), view.Add("Copy && Paste", picked), view.Add("&Zoom In`tCtrl+=", picked)
gone := Menu(), gone.Add("Hidden", picked)
bar := MenuBar(), bar.Add("&File", fileMenu), bar.Add("视图(&V)", view), bar.Add("Gone", gone), bar.Disable("Gone")
g := Gui("+ToolWindow", "ALTRun Fake Menu Window")
g.MenuBar := bar
OwnerDrawn(view.Handle, 2)                                                  ; Zoom In: its text stays
OwnerDrawn(view.Handle, -1)                                                 ; a new item without a text, at the end
g.Show("NA x0 y0 w240 h80")
SetTimer(() => ExitApp(), -20000)

; Makes the item at pos owner-drawn (MFT_OWNERDRAW, MIIM_FTYPE: a text it has stays); pos -1 appends an owner-drawn item with no text
OwnerDrawn(menu, pos) {
    info := Buffer(((A_PtrSize = 8) ? 24 : 20) + 7 * A_PtrSize, 0)          ; MENUITEMINFOW
    NumPut("UInt", info.Size, info, 0), NumPut("UInt", 0x100, info, 8)      ; MFT_OWNERDRAW
    if (pos >= 0) {
        NumPut("UInt", 0x100, info, 4)                                      ; MIIM_FTYPE
        return DllCall("SetMenuItemInfoW", "Ptr", menu, "UInt", pos, "Int", true, "Ptr", info)
    }
    NumPut("UInt", 0x102, info, 4), NumPut("UInt", 0x7F00, info, 16)        ; MIIM_FTYPE | MIIM_ID
    DllCall("InsertMenuItemW", "Ptr", menu, "UInt", DllCall("GetMenuItemCount", "Ptr", menu, "Int"), "Int", true, "Ptr", info)
}
