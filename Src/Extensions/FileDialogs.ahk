;===============================================================================
; FileDialogs.ahk - recognizing file dialogs and jumping them to a folder (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Which window is a real open / save file dialog or a "Browse for Folder" dialog, and how to send one to a folder:
; the folder box, a message to the dialog, the address bar or typing (DialogJumpMethod); selecting the folder in a
; Browse for Folder dialog's tree; reading a dialog's current folder. Used by QuickSwitch and its panel.
;
; Usage:
;   FileDialogs.IsFileDialog()                      the front window is a file dialog (also the hotkeys' condition)
;   FileDialogs.SetDialogPath(folder, dialog := 0)  jump a dialog to a folder
;   FileDialogs.PickFile(path, dialog := 0)         jump a dialog to a file's folder; an Open dialog gets its name too
; The extract windows of WinRAR and 7-Zip (ExtractDialogs) count too, with a jump of their own: the folder only goes into the
; destination box (Enter or OK there would start extracting), and AutoSwitch / AutoSwitchOnOpen leave them alone (see QuickSwitch._Check)
;===============================================================================

class FileDialogs {
    ; Only real open / save file dialogs count (a file name box + a file list + buttons or an address bar)
    static IsFileDialog(*) => FileDialogs._IsFileDialogWindow(WinExist("A"))   ; also the hotkeys' condition (HotIf)

    static _IsFileDialogWindow(hwnd) {
        if !(hwnd && DllCall("IsWindowVisible", "Ptr", hwnd) && QuickSwitch._MayBeDialog(hwnd))
            return false
        target := "ahk_id " hwnd, controls := [], title := "", winClass := ""  ; read once for both kinds
        try controls := WinGetControls(target)
        try title := WinGetTitle(target)
        try winClass := WinGetClass(target)
        browse := QuickSwitch.Options.Has("BrowseDialogs") && QuickSwitch.Options["BrowseDialogs"]
        if (browse && FileDialogs.LooksLikeBrowseDialog(winClass, controls, FileDialogs._TreeId(controls, target)))
            return true
        if (QuickSwitch._ExtractEnabled() && QuickSwitch._Matches("ahk_group ALTRunExtractDialogs", hwnd) && FileDialogs.ExtractPathBox(hwnd))
            return true
        if (FileDialogs.IsWpsDialog(hwnd) || FileDialogs.IsGimpDialog(hwnd) || PdfxDialog.Is(hwnd) || BlenderDialog.Is(hwnd))
            return true
        return QuickSwitch._Matches("ahk_group ALTRunDialogs", hwnd) && FileDialogs.LooksLikeFileDialog(winClass, controls, title)
    }

    ; WPS Office draws its Open / Save As dialogs itself: no controls, and in the international version (12.2) no title either, so
    ; LooksLikeFileDialog can't tell them; the Chinese version (12.1) has 打开文件 / 另存为. Its other windows differ: Print, Font, Find... are
    ; Qt5QWindow, its message boxes have the title "WPS Office" (Windows CI, 2026-12).
    ; (Its accessibility tree isn't read: that hung)
    static IsWpsDialog(hwnd) {
        if !QuickSwitch._Matches("ahk_group ALTRunWpsDialogs", hwnd)
            return false
        try return FileDialogs.LooksLikeWpsDialog(WinGetClass(hwnd), WinGetTitle(hwnd), QuickSwitch.ClassOf(DllCall("GetWindow", "Ptr", hwnd, "UInt", 4, "Ptr")))   ; GW_OWNER
        return false
    }

    static LooksLikeWpsDialog(winClass, title, ownerClass) => winClass = "Qt5QWindowIcon" && ownerClass = "OpusApp" && (title = "" || TextTools.Match(title, "^(打开|另存)") > 0)

    ; GIMP (GTK) draws its dialogs itself: no controls, and every window is the same class, so it is their titles, as GIMP has them in
    ; ALTRun's four languages (3.0 and 2.10). Exactly these: the main window says "(imported)", the options of a format "Export Image as PNG"
    static GimpOpenTitles := "Open Image|Open Image as Layers|打开图像|作为图层打开图像|開啟影像|開啟影像作為圖層|画像ファイルを開く|レイヤーとして画像ファイルを開く"
    static GimpSaveTitles := "Save Image|Save a Copy of the Image|Export Image|保存图像|保存图像的副本|导出图像|儲存影像|儲存影像的副本|匯出影像|画像の保存|画像のコピーを保存|画像のエクスポート|画像をエクスポート"

    static IsGimpDialog(hwnd) {
        if !QuickSwitch._Matches("ahk_group ALTRunGimpDialogs", hwnd)
            return false
        try return FileDialogs.LooksLikeGimpDialog(WinGetProcessName(hwnd), WinGetClass(hwnd), WinGetTitle(hwnd))
        return false
    }

    static LooksLikeGimpDialog(exe, winClass, title) => winClass = "gdkWindowToplevel" && TextTools.Match(exe, "i)^gimp[-\d.]*\.exe$") > 0
        && InStr("|" FileDialogs.GimpOpenTitles "|" FileDialogs.GimpSaveTitles "|", "|" title "|", true) > 0

    ; For "Detect..." in Preferences (PrefsToolPages.DetectDialog), whatever is ticked there; info: WindowPicker.Info.
    ; The check box a dialog belongs to (its text's key, "": none)
    static CheckBoxFor(info) {
        controls := []
        try controls := WinGetControls(info.Hwnd)
        if FileDialogs.LooksLikeBrowseDialog(info.Class, controls, FileDialogs._TreeId(controls, "ahk_id " info.Hwnd))
            return "Prefs.QSBrowse"
        if FileDialogs.ExtractPathBox(info.Hwnd)
            return "Prefs.QSExtract"
        if (TextTools.Match(info.Exe, "i)^(wps|et|wpp)\.exe$") && FileDialogs.LooksLikeWpsDialog(info.Class, info.Title, QuickSwitch.ClassOf(DllCall("GetWindow", "Ptr", info.Hwnd, "UInt", 4, "Ptr"))))
            return "Prefs.QSWps"
        if FileDialogs.LooksLikeGimpDialog(info.Exe, info.Class, info.Title)
            return "Prefs.QSGimp"
        if (PdfxDialog.LooksLike(info.Exe, info.Class) && PdfxDialog.Kind(info.Hwnd) != "")
            return "Prefs.QSPdfx"
        if BlenderDialog.LooksLike(info.Exe, info.Class, info.Title)
            return "Prefs.QSBlender"
        return (info.Class = "#32770" && FileDialogs.LooksLikeFileDialog(info.Class, controls, info.Title)) ? "Prefs.QSStandard" : ""
    }

    ; Listed in "Other dialogs", the window would count as an Open / Save dialog
    static CanBeAdded(info) {
        controls := []
        try controls := WinGetControls(info.Hwnd)
        return info.Exe != "" && info.Class != "" && FileDialogs.LooksLikeFileDialog(info.Class, controls, info.Title)
    }

    ; Decided by the window's controls (independent of the system language). #32770 is a system dialog: it needs Explorer's file view to count;
    ; one with only a plain list (e.g. the main window of "System Information" msinfo32, with a find box, a list and buttons) doesn't.
    ; Other programs ("other dialogs" added in Preferences) count with a plain list too; those whose controls can't be read (Qt etc.) are decided by title
    static LooksLikeFileDialog(winClass, controls, title := "") {
        if !controls.Length
            return TextTools.Match(title, "i)(open|save|select|import|export|browse|打开|另存|选择|导入|导出)") > 0
        hasNameEdit := FileDialogs._HasControl(controls, "^Edit\d+$")
        hasFileView := (winClass = "#32770")
            ? FileDialogs._HasControl(controls, "^DirectUIHWND\d+$", "^SHELLDLL_DefView\d*$")
            : FileDialogs._HasControl(controls, "^DirectUIHWND\d+$", "^SHELLDLL_DefView\d*$", "^SysListView32\d*$")
        hasButtons  := FileDialogs._HasControl(controls, "^Button\d+$", "^ToolbarWindow32\d+$", "^ComboBoxEx32\d+$", "^ComboBox\d+$")
        return hasNameEdit && hasFileView && hasButtons
    }

    ; The old "Browse for Folder" dialog (SHBrowseForFolder): only a folder tree, no file list, so it is not one
    ; of the dialogs above. Told apart by fixed names, whatever the system language: the new style puts the tree
    ; in a "SHBrowseForFolder ShellNameSpace Control", the classic style has the tree itself with control ID 0x3741.
    ; Turned on by Works in → "Browse for Folder dialogs" (BrowseDialogs); ExcludeWindows applies too
    static IsBrowseWindow(hwnd) {
        controls := [], winClass := ""
        try controls := WinGetControls("ahk_id " hwnd), winClass := WinGetClass("ahk_id " hwnd)
        return FileDialogs.LooksLikeBrowseDialog(winClass, controls, FileDialogs._TreeId(controls, "ahk_id " hwnd))
    }

    static LooksLikeBrowseDialog(winClass, controls, treeId := 0) {
        return winClass = "#32770" && (treeId = 0x3741 || FileDialogs._HasControl(controls, "^SHBrowseForFolder ShellNameSpace Control\d+$"))
    }

    ; Control ID of the dialog's first tree view (0 = none)
    static _TreeId(controls, win) {
        for name in controls
            if (name = "SysTreeView321")
                try return DllCall("GetDlgCtrlID", "Ptr", ControlGetHwnd(name, win), "Int")
        return 0
    }

    ; Select a folder in a "Browse for Folder" dialog's tree, like Listary: BFFM_SETSELECTIONW expands the tree to it.
    ; The message carries a pointer, so the path is first written into the dialog's own process. Doesn't press OK.
    ; A dialog of a program running as administrator can't be reached from ALTRun without administrator rights (its process can't
    ; be opened, and Windows blocks the message, UIPI): SetDialogPath hands those to AdminHelper; one that gets here anyway is logged, with a hint
    static SelectInBrowseDialog(folder, dialog) {
        folder := RTrim(folder, "\")
        if TextTools.Match(folder, "^[A-Za-z]:$")
            folder .= "\"                                                   ; a drive needs its backslash
        pid := 0
        try pid := WinGetPID("ahk_id " dialog)
        size := (StrLen(folder) + 1) * 2, ok := false
        mem := RemoteMemory(pid, size)                                      ; the path is written into the dialog's process (Lib\RemoteMemory.ahk)
        if (mem.Error != "")
            return FileDialogs._BrowseFailed(folder, dialog, pid, mem.Error, mem.Denied)
        text := Buffer(size), StrPut(folder, text, "UTF-16")
        if !mem.Write(text)
            reason := "cannot write into its process"
        else {
            try {
                SendMessage(0x467, 1, mem.Address, , "ahk_id " dialog, , , , 2000)   ; BFFM_SETSELECTIONW (WM_USER + 103); wParam TRUE = lParam is a path
                ok := true
            } catch
                mem.Keep(), reason := "the message didn't get through in 2 s"   ; the dialog may still read the path later: not from freed memory (a few hundred bytes are left instead)
        }
        mem.Close()
        if !ok
            return FileDialogs._BrowseFailed(folder, dialog, pid, reason)
        Logger.Debug("QuickSwitch: selected [" folder "] in the Browse for Folder dialog")
        return true
    }

    ; Logs why the folder couldn't be selected; when the dialog's program runs as administrator and ALTRun doesn't, also tells the user.
    ; denied: opening the process was refused (a normal process can't always ask an elevated one whether it is elevated)
    static _BrowseFailed(folder, dialog, pid, reason, denied := false) {
        Logger.Error("QuickSwitch: cannot select " folder " in the Browse for Folder dialog - " reason)
        if (!A_IsAdmin && pid && (denied || Win.IsElevated(pid)))
            FileDialogs.ElevatedHint(dialog)
        return false
    }

    ; The dialog's program runs as administrator (and ALTRun doesn't, see SetDialogPath): Windows blocks ALTRun's messages and keys to it.
    ; A normal process can't always ask an elevated one whether it is elevated, so being refused the access a jump needs counts too (ERROR_ACCESS_DENIED)
    static IsElevatedDialog(dialog) {
        pid := 0
        try pid := WinGetPID("ahk_id " dialog)
        if !pid
            return false
        if Win.IsElevated(pid)
            return true
        if (process := DllCall("OpenProcess", "UInt", 0x38, "Int", false, "UInt", pid, "Ptr"))   ; PROCESS_VM_OPERATION | VM_READ | VM_WRITE
            return (DllCall("CloseHandle", "Ptr", process), false)
        return A_LastError = 5
    }

    ; "This dialog's program runs as administrator" and where to turn on the jump for it; once per dialog (AutoSwitch would repeat it at every switch)
    static _hinted := Map()
    static ElevatedHint(dialog) {
        if FileDialogs._hinted.Has(dialog)
            return false
        if (FileDialogs._hinted.Count > 50)                                 ; window handles of closed dialogs
            FileDialogs._hinted := Map()
        FileDialogs._hinted[dialog] := true
        App.Notify(I18n.T("QuickSwitch.ElevatedDialog"), 6000)
        return false
    }

    ; The destination box (a combo box) of a WinRAR / 7-Zip extract window, 0 if the window isn't one. Told apart by control IDs, whatever the
    ; language (control trees read on Windows CI, WinRAR 7 / 7-Zip 25): see ExtractBoxIn
    static ExtractPathBox(dialog) {
        exe := "", controls := []
        if DllCall("GetWindowThreadProcessId", "Ptr", dialog, "UInt*", &pid := 0, "UInt")   ; WinGetProcessName doesn't see hidden windows
            try exe := ProcessGetName(pid)
        if !(TextTools.Match(exe, "i)^(7zG|7zFM|WinRAR)\.exe$") && QuickSwitch.ClassOf(dialog) = "#32770")
            return 0
        try for control in WinGetControlsHwnd("ahk_id " dialog)
            controls.Push({Hwnd: control, Class: QuickSwitch.ClassOf(control), Id: DllCall("GetDlgCtrlID", "Ptr", control, "Int"), Parent: DllCall("GetParent", "Ptr", control, "Ptr")})
        return FileDialogs.ExtractBoxIn(exe, dialog, controls)
    }

    ; controls: {Hwnd, Class, Id, Parent} of every control in the window
    ;   7-Zip "Extract" (7zG, or 7zFM's Extract button): path combo box 100, overwrite mode 103. "Add to Archive" has those IDs too, and its
    ;     archive format box 104, which Extract lacks
    ;   7-Zip File Manager "Copy" / "Move" (F5 / F6, also how it extracts from an archive open there): label 100, path combo box 101, "..." 102
    ;   WinRAR "Extraction path and options": a property sheet; its General page holds the path combo box 101 next to the folder tree 104
    static ExtractBoxIn(exe, dialog, controls) {
        find(parent, id, wanted := "") {
            for control in controls
                if (control.Parent = parent && control.Id = id)
                    return (wanted = "" || control.Class = wanted) ? control.Hwnd : 0
            return 0
        }
        if (exe = "7zG.exe" || exe = "7zFM.exe") {
            if ((box := find(dialog, 100, "ComboBox")) && find(dialog, 103, "ComboBox") && !find(dialog, 104))
                return box
            if (exe = "7zFM.exe" && (box := find(dialog, 101, "ComboBox")) && find(dialog, 102, "Button") && find(dialog, 100, "Static"))
                return box
        } else if (exe = "WinRAR.exe") {
            for control in controls
                if (control.Id = 101 && control.Class = "ComboBox" && find(control.Parent, 104, "SysTreeView32"))
                    return control.Hwnd
        }
        return 0
    }

    ; An extract window: the folder into its destination box, as typing does (the program reads the box when OK is clicked). No Enter and
    ; no OK: that would start extracting, which the user does after checking the other options.
    ; A history item picked in the box's list stays selected when only the text changes, and 7-Zip's OK takes the selected item before
    ; the text (CExtractDialog::OnOK): it extracted to the picked folder while the box showed ours (Windows CI). So the selection is
    ; cleared first, as 7-Zip's own "..." button does (CB_SETCURSEL -1, which also empties the box); the old text goes back if ours isn't taken
    static FillExtractPath(folder, dialog) {
        if !(box := FileDialogs.ExtractPathBox(dialog))
            return false
        editBox := DllCall("GetWindow", "Ptr", box, "UInt", 5, "Ptr")       ; GW_CHILD: the combo box's edit box
        try {
            saved := FileDialogs._Text(editBox, FileDialogs.JumpAnswerMs)
            SendMessage(0x14E, -1, 0, box, , , , , 2000)                    ; CB_SETCURSEL -1
            if !(ok := editBox && FileDialogs._SetBoxText(editBox, folder))
                FileDialogs._SetText(editBox, saved)
        } catch
            ok := false
        if !ok
            Logger.Error("QuickSwitch: the extract window's destination box didn't take " folder)
        else if Logger.Enabled
            Logger.Debug("QuickSwitch: filled [" folder "] into the extract window's destination box")
        return ok
    }

    static _HasControl(controls, patterns*) {
        for name in controls
            for pattern in patterns
                if TextTools.Match(name, "i)" pattern)
                    return true
        return false
    }

    ; Choosing a file in a dialog: jump to its folder, and in an Open dialog put its name into the file name box (#1010). OK is left to
    ; the user: it would open or send the file at once. Not in a Save As: its suggested name would be lost, and OK would overwrite the file
    static PickFile(filePath, dialog := 0) {
        SplitPath(filePath, , &dir)
        if (dir = "" || !(dialog := dialog ? dialog : WinExist("A")))
            return
        jumps := FileDialogs._jumps
        FileDialogs.SetDialogPath(RTrim(dir, "\") "\", dialog)
        if (FileDialogs._jumps = jumps + 1 && !FileDialogs._gaveUp && FileDialogs.IsOpenDialog(dialog))   ; the jump was made, and no other one since
            if (FileDialogs._FillFileName(filePath, RTrim(dir, "\"), dialog) && FileDialogs.Shows(dialog, RTrim(dir, "\")))
                DialogList.Select(filePath, dialog)
    }

    static _gaveUp := false                                                 ; the last jump wasn't made, as the dialog didn't answer
    static _jumps := 0                                                      ; counts the jumps begun: a later one ends the filling of an earlier one's name

    ; A standard dialog for opening files, told by its file name box (control lists read on Windows CI, 12-26): a ComboBoxEx32 1148; a Save As has
    ; an Edit 1001 instead, a folder picker an Edit 1152. The old style ("Look in" list, 1137) has the same box for both: not counted
    static IsOpenDialog(dialog) {
        if (QuickSwitch.ClassOf(dialog) != "#32770")
            return false
        box := DllCall("GetDlgItem", "Ptr", dialog, "Int", 1148, "Ptr")
        return box && QuickSwitch.ClassOf(box) = "ComboBoxEx32" && !DllCall("GetDlgItem", "Ptr", dialog, "Int", 1137, "Ptr")
    }

    ; The dialog empties the box when it gets to the folder (30 ~ 60 ms after OK on Windows CI), so the name goes in after that, and again if
    ; it is emptied all the same. The whole path when the dialog doesn't show the folder as a path ("Documents") or isn't there: it means
    ; the same file wherever the dialog is.
    ; Enter chose the file: while it is held its repeats would press the dialog's OK, so it must be up first
    ; A dialog that doesn't answer meanwhile (a large folder, a slow drive) gets the name once it does, within PatienceMs
    static FillWaitMs := 1000

    static _FillFileName(filePath, dir, dialog) {
        if (!A_IsAdmin && FileDialogs.IsElevatedDialog(dialog))             ; Windows blocks it there
            return false
        jumps := FileDialogs._jumps, started := A_TickCount, waited := false
        loop {
            try return FileDialogs._PutFileName(filePath, dir, dialog, jumps, waited)
            catch Win.NoAnswer
                waited := true
            catch as e {
                Logger.Debug("QuickSwitch: the file name wasn't filled in - " e.Message)   ; the dialog closed meanwhile
                return false
            }
            if !FileDialogs._WaitAnswer(dialog, FileDialogs.PatienceMs - (A_TickCount - started)) {
                Logger.Debug("QuickSwitch: the file name isn't filled in, the dialog doesn't answer")
                return false
            }
        }
    }

    ; waited: the dialog didn't answer for a while; what the user typed since then stays
    static _PutFileName(filePath, dir, dialog, jumps, waited) {
        target := "ahk_id " dialog, box := ControlGetHwnd("Edit1", target), started := A_TickCount
        while (A_TickCount - started < FileDialogs.FillWaitMs) {
            if (RTrim(FileDialogs._Text(box), "\") != dir && !App.IsKeyDown("Enter"))
                break
            Sleep(20)
        }
        if App.IsKeyDown("Enter")
            return (Logger.Debug("QuickSwitch: Enter still held, the file name isn't filled in"), false)
        Loop 10 {                                                           ; the address bar shows the folder about when the box is emptied
            if (FileDialogs.DialogFolder(dialog) = dir)
                break
            FileDialogs._MustAnswer(dialog)                                 ; (DialogFolder gives "" when it doesn't)
            Sleep(20)
        }
        SplitPath(filePath, &name)
        now := FileDialogs._Text(box)
        if (waited && now != "" && now != name && now != filePath && RTrim(now, "\") != dir)
            return (Logger.Debug("QuickSwitch: the file name isn't filled in, there is another one"), false)
        Loop 3 {
            if (jumps != FileDialogs._jumps || !WinExist(target))           ; another folder chosen meanwhile, or closed
                return false
            text := FileDialogs.DialogFolder(dialog) = dir ? name : filePath
            if !FileDialogs._SetBoxText(box, text) {
                FileDialogs._MustAnswer(dialog)
                return false
            }
            Loop 6 {
                Sleep(50)
                if (FileDialogs._Text(box) = "")
                    continue 2
            }
            if WinActive(target) {                                          ; posted, as setting the focus waits for the dialog without a limit
                DllCall("PostMessageW", "Ptr", dialog, "UInt", 0x28, "Ptr", box, "Ptr", 1)                  ; WM_NEXTDLGCTL: the focus into the box
                DllCall("PostMessageW", "Ptr", box, "UInt", 0xB1, "Ptr", StrLen(text), "Ptr", StrLen(text))   ; EM_SETSEL: the caret at the end
            }
            return true
        }
        return false
    }

    ; fill the old name back only when the file name box held a normal file name (not when empty, a path or a filter like *.txt)
    static ShouldRestoreName(saved) {
        saved := Trim(saved)
        return saved != "" && !TextTools.Match(saved, "[\\/:*?]")
    }

    ; dialog: the dialog to jump in (the current window by default). A dialog of a program running as administrator, with ALTRun not
    ; running as one, is jumped by the helper with administrator rights (AdminHelper.Jump): Windows blocks ALTRun's messages and keys there
    ; A network folder must answer within ExplorerTabs.NetworkTimeout: asking an offline server waits ~21 s on this thread
    static SetDialogPath(folder, dialog := 0) {
        if (folder = "")
            return
        if !ExplorerTabs.Reachable(folder)
            return Logger.Debug("QuickSwitch: the network folder [" folder "] didn't answer within " ExplorerTabs.NetworkTimeout " ms")
        if !FileExist(folder)
            return
        if !dialog
            dialog := WinExist("A")
        if !(dialog && WinExist("ahk_id " dialog))
            return
        Usage.Count("QuickSwitch")
        jump := ++FileDialogs._jumps, FileDialogs._gaveUp := false
        DialogList.Stop()                                                   ; still selecting an earlier file
        if (!A_IsAdmin && FileDialogs.IsElevatedDialog(dialog))
            return AdminHelper.Jump(folder, dialog)
        if !FileDialogs.Answers(dialog, 300) {                              ; without letting a second jump go first (see Jump)
            answered := FileDialogs._WaitAnswer(dialog, FileDialogs.PatienceMs)
            if (jump != FileDialogs._jumps)                                 ; another one was asked for while waiting: that one counts
                return
            if !answered {
                Logger.Warn("QuickSwitch: no jump, the dialog doesn't answer")
                return FileDialogs._gaveUp := true
            }
        }
        return FileDialogs.Jump(folder, dialog, jump)
    }

    ; A dialog can hang for seconds: its controls are read and set with a time limit (see Win.Answers), and Win.NoAnswer ends the work
    static AnswerMs := 500, JumpAnswerMs := 2000                            ; longer for the jump: a dialog still loading a folder is only slow
    static PatienceMs := 10000                                              ; waiting for it while ALTRun goes on (_WaitAnswer)

    static Answers(hwnd, ms := FileDialogs.AnswerMs) => Win.Answers(hwnd, ms)
    static _Text(control, ms := FileDialogs.AnswerMs) => Win.ReadText(control, ms)
    static _SetText(control, text, ms := FileDialogs.AnswerMs) => Win.PutText(control, text, ms)

    ; Waits until the window answers, at most ms, while ALTRun goes on (Sleep): false when it didn't, or is gone
    static _WaitAnswer(hwnd, ms) {
        started := A_TickCount
        while !FileDialogs.Answers(hwnd, 50) {
            if (A_TickCount - started > ms || !WinExist("ahk_id " hwnd))
                return false
            Sleep(50)
        }
        return true
    }

    static _MustAnswer(hwnd) {
        if !FileDialogs.Answers(hwnd)
            throw Win.NoAnswer("the dialog doesn't answer")
    }

    ; The jump itself, with the method that suits the dialog (DialogJumpMethod); also run by the helper for administrator windows.
    ; Before simulating keyboard input, make sure it is the foreground window, otherwise the text would go to another window (e.g.
    ; switching back to the dialog failed and the panel is still in front). false when it surely didn't go there
    ; One jump at a time (Critical): a jump that types takes a moment, longer when SendInput falls back to single key events (another
    ; program's keyboard hook), and a second click in the panel meanwhile started a second jump whose path was typed into the middle
    ; of the first (#600). Now it waits until this one is done, then runs
    ; jump: its number (_jumps); a later one that already ran, while this one waited for the dialog's answer, counts: this one isn't made
    ; One asked for while a jump lets the rest of ALTRun go on (Rest) can't wait here, on top of it: made once that one is over, only the last
    static Jump(folder, dialog, jump := 0) {
        if FileDialogs._jumping {
            FileDialogs._gaveUp := true                                     ; not made yet: no file name goes in now (PickFile)
            FileDialogs._next := () => FileDialogs.Jump(folder, dialog)
            return ""
        }
        wasCritical := A_IsCritical
        Critical
        FileDialogs._jumping := A_TickCount || 1
        try return (jump && jump != FileDialogs._jumps) ? "" : FileDialogs._Jump(folder, dialog)
        finally {
            FileDialogs._jumping := 0
            if (next := FileDialogs._next)
                FileDialogs._next := "", SetTimer(next, -1)
            Critical(wasCritical)
        }
    }
    static _jumping := 0, _next := ""                                       ; since when a jump is being made (A_TickCount), the one after it

    ; Waiting in a jump for a program that is busy: after RestAfterMs hotkeys and windows of ALTRun work meanwhile. Not at once: an
    ; ordinary jump is over by then, and nothing should come between its keys
    static RestAfterMs := 700
    static Rest(ms) {
        wasCritical := A_IsCritical
        if (FileDialogs._jumping && A_TickCount - FileDialogs._jumping > FileDialogs.RestAfterMs)
            Critical("Off")
        Sleep(ms)
        Critical(wasCritical)
    }

    static LastTyped := false                                               ; whether the last jump typed the folder (for the tests)
    static LastFilled := ""                                                 ; the box the last address bar jump filled, as ControlInfo gives it (for the tests)

    static _Jump(folder, dialog) {
        FileDialogs.LastTyped := false, FileDialogs.LastFilled := ""
        method := FileDialogs.DialogJumpMethod(dialog)
        if (method = "fill")                                                ; an extract window: Enter there would extract
            return FileDialogs.FillExtractPath(folder, dialog)
        if (method = "browse")                                              ; folder tree only: select it there, pressing Enter would mean OK
            return FileDialogs.SelectInBrowseDialog(folder, dialog)
        if (method = "message") {
            if FileDialogs._JumpByMessage(folder, dialog)
                return
            method := "address"                                             ; the box didn't take the folder: as if there were none
        }
        className := ""
        try className := WinGetClass("ahk_id " dialog)
        if (method = "edit") {
            try {
                box := ControlGetHwnd("Edit1", "ahk_id " dialog), limit := FileDialogs.JumpAnswerMs
                saved := FileDialogs._Text(box, limit)                      ; what the file name box held (e.g. a name Save As filled in)
                ControlFocus(box)
                FileDialogs._SetText(box, folder, limit)
                if (FileDialogs._Text(box, limit) != folder)                ; Enter with anything else in the box would open / save that
                    throw Error("the file name box didn't take the folder")
                ControlSend("{Enter}", "Edit1", "ahk_id " dialog)
                if FileDialogs.ShouldRestoreName(saved) {                   ; put it back after the jump, so the suggested name isn't lost
                    Sleep(150)
                    FileDialogs._SetText(box, saved)
                }
                return
            } catch Win.NoAnswer {
                Logger.Warn("QuickSwitch: no jump, the dialog stopped answering")
                return FileDialogs._gaveUp := true
            } catch as e
                Logger.Debug("QuickSwitch: the file name box refused - " e.Message)
            method := (className = "#32770") ? "address" : "type"           ; the box refused: as if there were none
        }
        if !WinActive("ahk_id " dialog) {                                   ; typing goes to the foreground window: only into the dialog
            Logger.Debug("QuickSwitch: no jump, the dialog isn't in front (" method ")")
            return false
        }
        if (method = "address") {                                           ; a system dialog without the box: its address bar
            SendInput("!d")
            if !(box := FileDialogs._WaitForAddressBar(dialog)) {           ; not there: the folder must not go into the file name box,
                Logger.Debug("QuickSwitch: no jump, Alt+D didn't put the focus into the address bar (" FileDialogs.LastFilled ")")
                return false                                                ; which some of these dialogs take as the item chosen (#600)
            }
            if FileDialogs._FillBox(folder, box) {                          ; the whole folder at once, nothing typed
                FileDialogs._PressEnter()
                return FileDialogs._WaitForFolder(folder, dialog, box)
            }
        }
        if (method = "gtk")
            return FileDialogs._JumpGtk(folder, dialog)
        if (method = "pdfx")
            return PdfxDialog.Jump(folder, dialog)
        if (method = "blender")
            return BlenderDialog.Jump(folder, dialog)
        if (method = "wps") {                                               ; Enter with the focus anywhere else would save or open
            if !FileDialogs._FocusWpsName(dialog) {
                Logger.Warn("QuickSwitch: no jump, the caret isn't in the file name box of the WPS dialog")
                return false
            }
            SendInput("^a")
        }
        FileDialogs.LastTyped := true
        SendText(folder)                                                    ; dialogs a program draws itself (WPS / Qt, GTK, Java...): the
        SendInput("{Enter}")                                                ; file name box has the focus; a folder path + Enter goes there
        if (method = "address")
            return FileDialogs._WaitForFolder(folder, dialog)
    }

    ; A dialog of GTK (GIMP): a key goes to its box, wherever the focus was.
    ;   open: "/" (Ctrl+L would also close a box that is open, in GIMP 2.10), then the folder and Enter goes there. No "\" at its end: GTK
    ;         completes what is typed, after "\" with a file, and Enter would open that; a drive ends in "\", so what was completed (it is
    ;         selected) is deleted first
    ;   save: Ctrl+L, the folder goes before the name, and no Enter: with a name left in the box, Enter saves. The list stays where it was;
    ;         Save puts the file into the folder. A second jump replaces the folder of the first
    ; Windows CI, GIMP 3.2 and 2.10 (2026-12)
    static _gtkPut := {Dialog: 0, Length: 0}

    static _JumpGtk(folder, dialog) {
        title := "", FileDialogs.LastTyped := true
        try title := WinGetTitle("ahk_id " dialog)
        if FileDialogs.IsGtkOpenTitle(title) {
            SendInput("{NumpadDiv}^a"), SendText(folder), Sleep(200)        ; the number pad's "/": an input method leaves it alone
            return SendInput("{Delete}{Enter}")
        }
        put := FileDialogs._gtkPut, folder := RTrim(folder, "\") "\"
        SendInput("^l{Home}" (put.Dialog = dialog ? "+{Right " put.Length "}" : ""))
        SendText(folder)
        FileDialogs._gtkPut := {Dialog: dialog, Length: StrLen(folder)}
    }

    static IsGtkOpenTitle(title) => InStr("|" FileDialogs.GimpOpenTitles "|", "|" title "|", true) || TextTools.Match(title, "i)^(open|打开)") > 0

    ; Puts the focus into the file name box of a WPS dialog; false when the caret didn't get there. The box is drawn like the rest of the
    ; dialog, always at the same distance from the bottom right corner, and the thread has a caret once a text box was clicked. (Without
    ; this, after a click in the file list, Enter pressed Save: the file was saved where the dialog was)
    static WpsBox := {Right: 300, Bottom: 110, Half: 20}                    ; at 100 %: a point in it, and half its height with some room

    static _FocusWpsName(dialog) {
        if !(rect := Win.PhysicalWindowRect(dialog))                        ; as large as its client area: it has no frame
            return false
        zoom := DllCall("GetDpiForWindow", "Ptr", dialog, "UInt") / 96, box := FileDialogs.WpsBox
        x := rect.Right - rect.Left - Round(box.Right * zoom), y := rect.Bottom - rect.Top - Round(box.Bottom * zoom), half := Round(box.Half * zoom)
        if (x < 0 || y < 0)
            return false
        for message in [0x201, 0x202]                                       ; WM_LBUTTONDOWN, WM_LBUTTONUP: the mouse stays where it is
            DllCall("PostMessageW", "Ptr", dialog, "UInt", message, "Ptr", message = 0x201, "Ptr", (y << 16) | x)
        started := A_TickCount
        while (A_TickCount - started < 1000) {
            if ((guiThread := Win.GuiThreadInfo(dialog)) && guiThread.Caret = dialog && Abs(guiThread.CaretY - y) <= half)
                return true
            Sleep(10)
        }
        return false
    }

    ; After Enter in the address bar: wait until the dialog shows the folder (at most WaitForFolderMs), so the jump is over when Jump returns.
    ; A jump right after it (a second click in the panel) otherwise ran while the dialog was still going to this folder: when it got there
    ; it put this folder back into the address bar over the next one, and the dialog stayed here (measured on Windows CI)
    ; box: the address bar's edit box. Now and then Enter did nothing there (Windows CI: the folder in the box and the focus too, the dialog where
    ; it was; not in 1441 jumps made to find out why): it is pressed once more, but only while the box still has both. Anywhere else it
    ; could mean Open. A jump that worked took 0.22 s at most and moved the focus out of the box
    static WaitForFolderMs := 1000

    static _WaitForFolder(folder, dialog, box := 0) {
        target := RTrim(folder, "\")
        loop 2 {
            started := A_TickCount
            while (A_TickCount - started < FileDialogs.WaitForFolderMs) {
                if !WinExist("ahk_id " dialog)
                    return
                if (FileDialogs.DialogFolder(dialog) = target)
                    return
                Sleep(30)
            }
            if (A_Index = 2 || !FileDialogs._StillInBox(folder, dialog, box))
                break
            Logger.Debug("QuickSwitch: Enter in the address bar did nothing, pressed once more")
            FileDialogs._PressEnter()
        }
        Logger.Debug("QuickSwitch: the dialog didn't show [" folder "] within " FileDialogs.WaitForFolderMs " ms after Enter in the address bar")
    }

    static _PressEnter() => SendInput("{Enter}")

    static _StillInBox(folder, dialog, box) {
        try return box && WinActive("ahk_id " dialog) && ControlGetFocus("ahk_id " dialog) = box && FileDialogs._Text(box, FileDialogs.JumpAnswerMs) = folder
        return false
    }

    ; After Alt+D: the address bar's edit box once the focus is in it (at most AddressBarWaitMs), else 0. A fixed 60 ms wasn't always
    ; enough on Windows CI: the focus was still in the file name box (Edit1), the folder went there, and the dialog stayed where it was.
    ; LastFilled: the box found, or where the focus was when it gave up
    static AddressBarWaitMs := 1000

    static _WaitForAddressBar(dialog) {
        started := A_TickCount
        loop {
            box := 0
            try box := ControlGetFocus("ahk_id " dialog)
            FileDialogs.LastFilled := FileDialogs.ControlInfo(box)
            if (box && FileDialogs.IsAddressBar(box))
                return box
            if (A_TickCount - started >= FileDialogs.AddressBarWaitMs || !WinExist("ahk_id " dialog))
                return 0
            Sleep(20)
        }
    }

    ; The edit box of an Explorer-style address bar: an Edit in a ComboBox in a ComboBoxEx32. An Open dialog's file name box is built the
    ; same way, but its ComboBoxEx32 sits in the dialog itself, the address bar's deeper (in its band). Taken for the address bar while Alt+D
    ; hadn't moved the focus yet, the file name box got the folder and the dialog stayed (12-26, Windows CI: 13 of 15 jumps in Open dialogs)
    static IsAddressBar(hwnd) {
        try {
            parent := DllCall("GetParent", "Ptr", hwnd, "Ptr"), grand := parent ? DllCall("GetParent", "Ptr", parent, "Ptr") : 0
            return QuickSwitch.ClassOf(hwnd) = "Edit" && parent && QuickSwitch.ClassOf(parent) = "ComboBox"
                && grand && QuickSwitch.ClassOf(grand) = "ComboBoxEx32"
                && QuickSwitch.ClassOf(DllCall("GetParent", "Ptr", grand, "Ptr")) != "#32770"
        }
        return false
    }

    ; Puts the folder into the box with WM_SETTEXT; false if it doesn't hold exactly the folder afterwards (then the folder is typed)
    static _FillBox(folder, box) {
        try {
            FileDialogs._SetText(box, folder, FileDialogs.JumpAnswerMs)
            return FileDialogs._Text(box, FileDialogs.JumpAnswerMs) = folder
        }
        return false
    }

    ; A control for a diagnostic line: "Edit2 in ComboBoxEx32 < Address Band Root" (its ClassNN, then the classes of its parent and
    ; grandparent), "none" for 0
    static ControlInfo(hwnd) {
        if !hwnd
            return "none"
        info := "?"
        try info := ControlGetClassNN(hwnd)
        parent := DllCall("GetParent", "Ptr", hwnd, "Ptr"), grand := parent ? DllCall("GetParent", "Ptr", parent, "Ptr") : 0
        return info " in " (parent ? QuickSwitch.ClassOf(parent) : "-") " < " (grand ? QuickSwitch.ClassOf(grand) : "-")
    }

    ; A system dialog's file name box gets the folder and the dialog its OK command, all as messages, no keys: the jump works while Alt or a
    ; mouse button is still held (AutoSwitch right after Alt+Tab or a click on the title bar, the Ctrl of the hotkey), during the title bar's
    ; move loop and wherever the focus is. Keys were not safe there: with Alt held, a Save As took the posted Enter as OK for the name it
    ; already had and saved that file in its old folder (measured on Windows Server 2025).
    ;   1. WM_SETTEXT puts the folder into the box, and it is read back: OK with anything else in it would open or save that
    ;   2. the box's parent is told the text changed, as typing does (CBN_EDITCHANGE from the combo box of an Explorer-style dialog,
    ;      EN_CHANGE from a plain edit box): the Explorer-style dialog keeps the name it last saw and would otherwise use that one
    ;   3. WM_COMMAND IDOK, what Enter in a dialog becomes (IsDialogMessage): with a folder in the box the dialog goes there, for open and
    ;      save dialogs alike. Sent, not posted, so the old name goes back only after the dialog has read the box
    static _JumpByMessage(folder, dialog) {
        target := "ahk_id " dialog, saved := ""
        if Logger.Enabled
            Logger.Debug("QuickSwitch: jump to [" folder "] by message" FileDialogs._DialogState(dialog))
        try {
            box := ControlGetHwnd("Edit1", target)
            saved := FileDialogs._Text(box, FileDialogs.JumpAnswerMs)
            if !FileDialogs._SetBoxText(box, folder, FileDialogs.JumpAnswerMs) {
                FileDialogs._MustAnswer(dialog)                             ; the change notice may have waited in vain
                Logger.Debug("QuickSwitch: the file name box didn't take the folder, or the dialog didn't take the change notice")
                return false
            }
        } catch Win.NoAnswer {
            Logger.Warn("QuickSwitch: no jump, the dialog stopped answering")   ; no second try with keys: they would come when it goes on
            FileDialogs._gaveUp := true
            return true
        } catch as e {
            Logger.Debug("QuickSwitch: no file name box - " e.Message)
            return false
        }
        started := A_TickCount
        if !(answered := FileDialogs._SendCommand(dialog, DllCall("GetDlgItem", "Ptr", dialog, "Int", 1, "Ptr"), 0, 1))   ; BN_CLICKED from IDOK
            Logger.Warn("QuickSwitch: the dialog didn't answer the OK command in 2 s")   ; it may still go there: no second try with keys
        else if Logger.Enabled
            Logger.Debug("QuickSwitch: OK command answered in " (A_TickCount - started) " ms" FileDialogs._DialogState(dialog))
        if (answered && FileDialogs.ShouldRestoreName(saved)) {             ; put back a name Save As suggested, so it isn't lost
            Loop 6 {                                                        ; the dialog may put it back itself after going there: leave that
                Sleep(50)
                text := ""
                try text := FileDialogs._Text(box)
                if (text != folder && text != "")
                    return true
            }
            try FileDialogs._SetBoxText(box, saved)
        }
        return true
    }

    ; The folder a system dialog shows, from its address bar ("Address: C:\Docs", the label in the UI language); "" if it can't be read.
    ; The tests check a jump with it
    static DialogFolder(dialog) {
        text := ""
        if (box := FileDialogs.ExtractPathBox(dialog)) {                   ; an extract window: its destination, if it is a folder already
            try text := RTrim(FileDialogs._Text(box), "\")
            return (text != "" && DirExist(text)) ? text : ""
        }
        Loop Parse, FileDialogs._AddressText(dialog), "`n", "`r"
            if TextTools.Match(A_LoopField, "^[^:：\\]{1,40}[:：]\s*((?:[A-Za-z]:\\|\\\\)[^\r\n]*)$", &m)
                return RTrim(m[1], "\")
        return ""
    }

    static _AddressText(dialog) {                                           ; the address bar's toolbar has it as its text
        text := ""
        try for control in WinGetControlsHwnd("ahk_id " dialog)
            if (QuickSwitch.ClassOf(control) = "ToolbarWindow32")
                text .= FileDialogs._Text(control) "`n"
        return text
    }

    ; Whether the dialog is at dir. The address bar shows Documents, Downloads and the like by name, without a path: taken for dir only when
    ; dir is that very folder (another folder called Downloads is shown with its path)
    static Shows(dialog, dir) {
        if (FileDialogs.DialogFolder(dialog) = dir)
            return true
        static known := ["{B4BFCC3A-DB2C-424C-B029-7FE99A87C641}", "{FDD39AD0-238F-46AF-ADB4-6C85480369C7}", "{374DE290-123F-4565-9164-39C4925E467B}"   ; Desktop, Documents, Downloads
            , "{33E28130-4E1E-4676-835A-98395C3BC3BB}", "{4BD8D571-6D19-48D3-BE97-422220080E43}", "{18989B1D-99B5-455B-841C-AB7C74E4DDFC}"]   ; Pictures, Music, Videos
        for id in known {
            folder := 0
            DllCall("shell32\SHGetKnownFolderPath", "Ptr", ExplorerTabs._Guid(id), "UInt", 0, "Ptr", 0, "Ptr*", &folder)
            same := folder && StrGet(folder, "UTF-16") = dir
            DllCall("ole32\CoTaskMemFree", "Ptr", folder)
            if same {
                name := DialogList.FileInfo(dir).Name
                Loop Parse, FileDialogs._AddressText(dialog), "`n", "`r"
                    if TextTools.Match(A_LoopField, "^[^:：\\]{1,40}[:：]\s*(.+)$", &m) && RTrim(m[1]) = name
                        return true
            }
        }
        return false
    }

    ; For the debug log: the file name box, the focused control, the dialog thread's state (GUITHREADINFO flags) and whether it is in front
    static _DialogState(dialog) {
        box := "", focus := "", flags := -1
        try box := FileDialogs._Text(ControlGetHwnd("Edit1", "ahk_id " dialog))
        if (guiThread := Win.GuiThreadInfo(dialog)) {
            flags := guiThread.Flags
            if guiThread.Focus
                try focus := WinGetClass("ahk_id " guiThread.Focus)
        }
        return Format(" (0x{:X}), box [{}], focus {}, thread flags 0x{:X}, in front {}", dialog, box, focus, flags, DllCall("GetForegroundWindow", "Ptr") = dialog)
    }

    ; Puts text into a dialog's file name box and tells its parent, as typing does (see _JumpByMessage, step 2); false if the box
    ; doesn't hold exactly that text afterwards or the dialog didn't take the notice
    static _SetBoxText(box, text, ms := FileDialogs.AnswerMs) {
        FileDialogs._SetText(box, text, ms)
        if (FileDialogs._Text(box, ms) != text)
            return false
        parent := DllCall("GetParent", "Ptr", box, "Ptr")
        if (WinGetClass("ahk_id " parent) = "ComboBox")
            return FileDialogs._SendCommand(DllCall("GetParent", "Ptr", parent, "Ptr"), parent, 5)   ; CBN_EDITCHANGE
        return FileDialogs._SendCommand(parent, box, 0x300)                                       ; EN_CHANGE
    }

    ; WM_COMMAND (code, the control's id) from control to window, sent with a 2 s limit; false if it didn't get through
    static _SendCommand(window, control, code, id := "") {
        id := (id != "") ? id : DllCall("GetDlgCtrlID", "Ptr", control, "Int")
        return window && DllCall("SendMessageTimeoutW", "Ptr", window, "UInt", 0x111, "Ptr", (code << 16) | (id & 0xFFFF), "Ptr", control
            , "UInt", 0x2, "UInt", 2000, "Ptr", 0, "Ptr") != 0              ; SMTO_ABORTIFHUNG
    }

    ; How the folder goes into this dialog, see JumpMethod; "browse" = a folder tree dialog (SelectInBrowseDialog), "fill" = an extract
    ; window (FillExtractPath), "wps" = a WPS Office dialog: typed like "type", once the caret is in the file name box,
    ; "pdfx" = one that PDF-XChange Editor draws (PdfxDialog), "blender" = Blender's file window (BlenderDialog)
    static DialogJumpMethod(dialog) {
        if FileDialogs.ExtractPathBox(dialog)
            return "fill"
        if FileDialogs.IsBrowseWindow(dialog)
            return "browse"
        if FileDialogs.IsWpsDialog(dialog)
            return "wps"
        if QuickSwitch._Matches("ahk_group ALTRunPdfxDialogs", dialog)      ; not PdfxDialog.Is: a busy one doesn't say what it is, and
            return "pdfx"                                                   ; the folder must not be typed into it blindly then
        if BlenderDialog.Is(dialog)
            return "blender"
        className := "", hasEdit := false
        try className := WinGetClass("ahk_id " dialog)
        if (className = "#32770" && QuickSwitch._hasAddressBar && QuickSwitch._Matches("ahk_group ALTRunAddressBarDialogs", dialog))
            return "address"
        try hasEdit := ControlGetHwnd("Edit1", "ahk_id " dialog) != 0
        return FileDialogs.JumpMethod(className, hasEdit, DllCall("GetDlgItem", "Ptr", dialog, "Int", 1, "Ptr") != 0)
    }

    ; How to put the folder into a dialog:
    ;   message = a system dialog (#32770) with a file name box and an OK button (IDOK): the folder and OK as messages (see _JumpByMessage)
    ;   edit    = into its file name box (Edit1) + Enter: programs with real edit controls that aren't system dialogs
    ;   address = a system dialog (#32770) without that box: Alt+D (address bar), the folder put in (typed if that fails), Enter.
    ;             Also the standard dialogs of QuickSwitch.AddressBarWindows (DialogJumpMethod): they take a folder in the file
    ;             name box + OK as the item chosen, not as a place to go (WeCom WXWork.exe sends that folder to the chat, #600);
    ;             Enter in the address bar only goes there
    ;   type    = a dialog a program draws itself (WPS / Qt, GTK, Java...): type into the focused file name box, Enter.
    ;             No Alt+D there: it isn't the address bar and may press some button of the dialog
    ;   gtk     = one that GTK draws (GIMP): Enter there can save or open a file, see _JumpGtk
    static JumpMethod(className, hasEdit, hasOk := false) {
        if (hasEdit && hasOk && className = "#32770")
            return "message"
        if hasEdit
            return "edit"
        if (className = "gdkWindowToplevel")
            return "gtk"
        return (className = "#32770") ? "address" : "type"
    }
}
