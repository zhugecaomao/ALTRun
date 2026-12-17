;===============================================================================
; FakeMenuWindow.ahk - for tests: a window with a standard menu bar, for Menu Commands.ahk (AutoHotkey v2)
;-------------------------------------------------------------------------------
; File: Open (Ctrl+O), Save As..., Recent > Report.txt, Print (grayed out); 视图(&V): Word Wrap (checked), Copy && Paste;
; Gone (a grayed-out submenu). A command picked (WM_COMMAND from the menu) is added to the file in its first argument, one per line.
; Started by the tests; exits by itself after 20 s.
;===============================================================================
#Requires AutoHotkey v2.0
#SingleInstance Off
#NoTrayIcon

picked := (name, *) => FileAppend(name "`n", A_Args[1], "UTF-8")
fileMenu := Menu(), fileMenu.Add("&Open`tCtrl+O", picked), fileMenu.Add("Save &As...", picked), fileMenu.Add()
recent := Menu(), recent.Add("Report.txt", picked), fileMenu.Add("&Recent", recent)
fileMenu.Add("&Print", picked), fileMenu.Disable("&Print")
view := Menu(), view.Add("&Word Wrap", picked), view.Check("&Word Wrap"), view.Add("Copy && Paste", picked)
gone := Menu(), gone.Add("Hidden", picked)
bar := MenuBar(), bar.Add("&File", fileMenu), bar.Add("视图(&V)", view), bar.Add("Gone", gone), bar.Disable("Gone")
g := Gui("+ToolWindow", "ALTRun Fake Menu Window")
g.MenuBar := bar
g.Show("NA x0 y0 w240 h80")
SetTimer(() => ExitApp(), -20000)
