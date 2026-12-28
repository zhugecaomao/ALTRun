;===============================================================================
; ClipboardProvider.ahk - clipboard history (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Like Alfred's Clipboard History: remembers copied text, files and images; "clip" (Keyword)
; or the hotkey (default Ctrl+Alt+C) lists them, "clip word" filters, Enter pastes into the foreground window
; (files paste back as files, images as images).
;
; Privacy:
;   - content copied by password managers and the like (marked with ExcludeClipboardContentFromMonitorProcessing
;     or CanIncludeInClipboardHistory = 0) is never recorded
;   - content copied by programs in IgnoreApps (process names) is never recorded
;   - with Persist = 0 it is kept in memory only and cleared on exit (images aren't recorded then)
;
; Storage: ClipboardHistory.json; entries longer than LargeText characters are stored separately as Clipboard\*.txt,
; images as Clipboard\img-*.png, formatting as Clipboard\*.fmt, with only the file name in the JSON. It is saved on every copy, so very long text
; isn't rewritten each time (up to 200 entries x 100,000 characters).
;
; Pinning ("Pin" in the actions panel): the entry gets "Pinned": 1, is listed first, isn't removed when over the limit and survives "Clear".
;
; Entries: Map("Text", "Time", "App") is text; the two other kinds have "Type":
;   "files"  copied files: "Files" [paths...], "Text" has one path per line (for searching)
;   "image"  an image: "Image" file name, "Width" / "Height"
; Text copied with formatting (HTML, RTF: from a browser, Word, a mail program) also has "Formats": a Clipboard\*.fmt file holding them
; (ClipboardData.PackFormats); pasting puts them back with the text, so it pastes formatted, as when it was copied. Kept only when the
; history is saved (Persist = 1), like images, and only for the newest entries up to MaxFormatBytes of .fmt files in all (_Trim)
;
; Settings (ALTRun.json -> Features.Clipboard):
;   Enabled / Keyword / Hotkey / MaxItems / MaxItemLength / Persist / IgnoreApps
;   KeepDays               entries not copied or pasted for this many days are deleted, except pinned ones (0 = never, the default)
;   Images / MaxImages     record images, how many to keep at most
;   MergeDoubleCopy        press Ctrl+C twice quickly: append the copied text to the previous entry (off by default)
;   LocalFiles             where it is stored: 0 = all in the Data folder; 1 = images and long entries (Clipboard folder) only on this PC;
;                          2 = the history (ClipboardHistory.json) too (default; older settings files keep 1). This PC = %LOCALAPPDATA%\ALTRun, see PlaceStorage
;
; Usage:
;   ClipboardProvider.Add(text, source)    adds an entry by hand (source = process name of the program it came from)
;   ClipboardProvider.AddFiles(paths, source) / AddImage(source)
;   ClipboardProvider.TextAt(n)            text of entry n (1 = newest), for the {clipboard:N} of snippets
;===============================================================================

class ClipboardProvider {
    static Id      := "Clipboard"
    static File    := AppSettings.DataDir "\ClipboardHistory.json"
    static Folder  := AppSettings.DataDir "\Clipboard"                         ; very long entries and images
    static LocalDir := EnvGet("LOCALAPPDATA") != "" ? EnvGet("LOCALAPPDATA") "\ALTRun" : ""   ; stored here with LocalFiles = 1 / 2 (default)
    static LargeText := 4000
    static LongEntryPattern := "^\d{14}-\d{6}\.txt$"                       ; the file name of a very long entry (see Save)
    static Icon => IconCache.Own("Clipboard", "res:imageres.dll,-5314")   ; icon of text entries
    static MergeWindow := 400                                               ; at most this many milliseconds between two Ctrl+C count as a double press
    static Entries := []              ; newest first, see the top of the file
    static ReadDelay := 150                                                 ; how long to wait after the clipboard changed before reading it (milliseconds)
    static _saveTimer := "", _mergeUntil := 0, _pending := "", _readTimer := ""
    static _lines := Map()                                                  ; entry -> [what it depends on, its JSON] from the last save (see _Line)
    static _unread := false                                                 ; the saved history is there but couldn't be read yet (see _Load)

    static Init() {
        options := AppSettings.Feature("Clipboard")
        ClipboardProvider.PlaceStorage(options["LocalFiles"])
        if options["Persist"]
            ClipboardProvider._Load()
        if options["KeepDays"] {
            ClipboardProvider._DeleteExpired()
            SetTimer(Logger.Watch("clipboard expiry", () => ClipboardProvider._DeleteExpired()), ClipboardProvider.ExpiryCheckMs)
        }
        OnClipboardChange(Logger.Watch("clipboard change", (dataType) => ClipboardProvider._OnChange(dataType)))
        if options["MergeDoubleCopy"] {
            try Hotkey("~^c", (*) => ClipboardProvider._OnCopyKey())         ; ~ : Ctrl+C copies as usual
            catch as e
                Logger.Error("ClipboardProvider: cannot register Ctrl+C - " e.Message)
        }
    }

    ; Where the clipboard history is stored (LocalFiles): on this PC it doesn't travel with the Data folder into OneDrive and other sync folders or a USB drive.
    ;   1: images and very long entries (Clipboard folder) on this PC: images are big, and in a sync folder every copy would upload one.
    ;      ClipboardHistory.json stays in Data (the text history syncs as usual); on another PC images / long entries without their files are skipped when read
    ;   2 (default; settings files from before 2026.11.09 keep 1): ClipboardHistory.json on this PC too: the clipboard history never leaves this PC
    ;   0: all in Data (e.g. the whole folder carried on a USB drive)
    ; After the setting changes, the files are moved from the other location at the first start-up; if they can't be moved, the old location is used this time and it tries again next time.
    ; When both exist (e.g. another PC's history in a sync folder) nothing is overwritten and the new location's is used
    static PlaceStorage(level, dataDir := AppSettings.DataDir, localDir := ClipboardProvider.LocalDir) {
        if (localDir = "" || localDir = dataDir)
            level := 0
        folderDir := (level >= 1) ? localDir : dataDir
        fileDir := (level >= 2) ? localDir : dataDir
        otherDir := (folderDir = dataDir) ? localDir : dataDir
        ClipboardProvider.Folder := (otherDir = "") ? folderDir "\Clipboard" : ClipboardProvider._Relocate(otherDir "\Clipboard", folderDir "\Clipboard", true)
        otherDir := (fileDir = dataDir) ? localDir : dataDir
        ClipboardProvider.File := (otherDir = "") ? fileDir "\ClipboardHistory.json" : ClipboardProvider._Relocate(otherDir "\ClipboardHistory.json", fileDir "\ClipboardHistory.json", false)
    }

    ; Moves source (folder or file) to target and returns the location to use: target when already there / source doesn't exist / both exist, source if it can't be moved
    static _Relocate(source, target, isFolder) {
        exists := (where) => isFolder ? InStr(FileExist(where), "D") : (FileExist(where) != "" && !InStr(FileExist(where), "D"))
        if (source = target || !exists(source))
            return target
        if exists(target) {
            Logger.Debug("ClipboardProvider: both " source " and " target " exist, using " target)
            return target
        }
        try {
            SplitPath(target, , &dir)
            DirCreate(dir)
            if isFolder {
                DirCopy(source, target)
                DirDelete(source, true)
            } else {
                FileMove(source, target)
            }
            Logger.Debug("ClipboardProvider: moved " source " to " target)
            return target
        } catch as e {
            Logger.Error("ClipboardProvider: cannot move " source " to " target " - " e.Message)
            return source
        }
    }

    static Search(query) {
        options := AppSettings.Feature("Clipboard")
        if !query.MatchKeyword([options["Keyword"]], &term) {
            full := ""
            if query.StartsKeyword([options["Keyword"]], &full)            ; "cli": the keyword's hint at the end of the list ("clip" alone lists the history)
                return [ResultItem.KeywordHint(I18n.T("Clipboard.Keyword"), full, ClipboardProvider.Icon, true)]
            return []
        }
        icon := ClipboardProvider.Icon
        exclusive := query.HasRest                                          ; after "clip " only the clipboard history is shown
        snippets := ClipboardProvider._Snippets(term)
        results := []
        if !ClipboardProvider.Entries.Length {
            results.Push(ResultItem(I18n.T("Clipboard.Empty"), I18n.T("Clipboard.EmptyHint", Win.HotkeyLabel(options["Hotkey"])), {Icon: icon, Valid: false, Score: 300, Exclusive: exclusive}))
        } else {
            room := ProviderRegistry.MaxResults - 1 - snippets.Length       ; one row for "Clear", the snippets after the entries
            tokens := StrSplit(Trim(term), " ")
            for pass in [true, false] {                                     ; pinned first, the rest by time
                for index, entry in ClipboardProvider.Entries {
                    if (ClipboardProvider.IsPinned(entry) != pass || !ClipboardProvider._Matches(ClipboardProvider._SearchText(entry), tokens))
                        continue
                    item := ClipboardProvider._ToItem(entry, icon, 300 - results.Length * 0.001)
                    item.Exclusive := exclusive
                    results.Push(item)
                    if (results.Length >= room)
                        break 2
                }
            }
        }
        for item in snippets {
            item.Exclusive := exclusive
            results.Push(item)
        }
        if (term = "" && ClipboardProvider.Entries.Length)
            results.Push(ResultItem(I18n.T("Clipboard.Clear"), I18n.T("Clipboard.ClearHint", ClipboardProvider.Entries.Length), {
                Icon: "res:shell32.dll,-32", Score: 0, Exclusive: exclusive, OnRun: (*) => ClipboardProvider.Clear()
            }))
        return results
    }

    ; "Also list matching snippets" (#889): the snippets matching term ("clip" alone: all of them), best first and at most half the list,
    ; to go after the clipboard items (scores 100-102 under their 300, above "Clear"). They stay snippet rows (Provider): Enter pastes the
    ; snippet, F3 / Ctrl+Del edit and delete it; running one isn't recorded as a clipboard item
    static _Snippets(term) {
        if (!AppSettings.Feature("Clipboard")["ShowSnippets"] || !ProviderRegistry.IsEnabled(SnippetProvider))
            return []
        found := ProviderRegistry.SortByScore(SnippetProvider.Find(term, true))
        if (found.Length > (most := ProviderRegistry.MaxResults // 2))
            found.Length := most
        for item in found
            item.Provider := SnippetProvider.Id, item.Score := 100 + item.Score / 100
        return found
    }

    static _Matches(text, tokens) {
        for token in tokens
            if (token != "" && !InStr(text, token))
                return false
        return true
    }

    static TypeOf(entry) => entry.Has("Type") ? entry["Type"] : "text"

    static IsPinned(entry) => (entry.Has("Pinned") && entry["Pinned"]) ? true : false

    static SetPinned(entry, pinned) {
        if pinned
            entry["Pinned"] := 1
        else if entry.Has("Pinned")
            entry.Delete("Pinned")
        ClipboardProvider._SaveLater()
        App.Notify(I18n.T(pinned ? "Clipboard.PinnedDone" : "Clipboard.UnpinnedDone"))
    }

    static _SearchText(entry) {
        if (ClipboardProvider.TypeOf(entry) = "image")                      ; images: found by "image" and their size
            return ClipboardProvider._ImageTitle(entry) " image png"
        return entry["Text"]
    }

    static _ToItem(entry, icon, score) {
        when := ClipboardProvider._FormatTime(entry["Time"])
        source := (entry.Has("App") && entry["App"] != "") ? entry["App"] : "?"
        pinned := ClipboardProvider.IsPinned(entry)
        props := {Score: score, Source: entry, OnRun: (item) => ClipboardProvider.PasteEntry(item.Source), Actions: []}
        switch ClipboardProvider.TypeOf(entry) {
            case "files":
                files := entry["Files"]
                if (files.Length = 1) {                                     ; one file: like a file search result, with open / reveal and the other actions
                    filePath := files[1], isFolder := ClipboardProvider._IsFolder(filePath)
                    props.Kind := isFolder ? "folder" : "file", props.Arg := filePath
                    props.Icon := isFolder ? IconCache.FolderIcon(filePath) : ClipboardProvider.FileIcon(filePath)
                    title := Path.Leaf(RTrim(filePath, "\"))
                    subtitle := I18n.T("Clipboard.FileSubtitle", when, source, filePath)
                } else {
                    props.Kind := "text", props.Arg := entry["Text"], props.Icon := "folder:"
                    props.Actions.Push(ResultItem(I18n.T("Action.AddAllCommands"), "", {Icon: "res:imageres.dll,-2", OnRun: (*) => CustomCommandProvider.AddFromPaths(files)}))
                    title := ClipboardProvider._Names(files)
                    subtitle := I18n.T("Clipboard.FilesSubtitle", when, source, files.Length)
                }
                props.RunTitle := I18n.T("Clipboard.PasteFiles")
            case "image":
                imageFile := ClipboardProvider.Folder "\" entry["Image"]
                props.Kind := "file", props.Arg := imageFile, props.Icon := ClipboardProvider.Thumbnail(imageFile)
                props.RunTitle := I18n.T("Clipboard.PasteImage")
                title := ClipboardProvider._ImageTitle(entry)
                subtitle := I18n.T("Clipboard.ImageSubtitle", when, source)
            default:
                text := entry["Text"]
                props.Kind := "text", props.Arg := text, props.Icon := icon, props.LargeText := text
                if entry.Has("Formats")
                    props.Actions.Push(ResultItem(I18n.T("Sys.PastePlain"), "", {Icon: ClipboardProvider.Icon, OnRun: (*) => ClipboardProvider.PastePlain(entry)}))
                title := ClipboardProvider._Preview(text)
                subtitle := I18n.T("Clipboard.Subtitle", when, source, StrLen(text))
        }
        props.Actions.Push(ResultItem(I18n.T(pinned ? "Clipboard.Unpin" : "Clipboard.Pin"), "", {Icon: IconCache.Own("Pinned", "res:imageres.dll,-5303")
            , OnRun: (*) => ClipboardProvider.SetPinned(entry, !pinned)}))
        props.Pinned := pinned                                              ; pinned: a pin is drawn on the icon (SearchWindow)
        return ResultItem(title, subtitle, props)
    }

    ; On the network the name decides, as in WindowsRecent: asking an offline server would hold up the list for each such entry (seconds)
    static _IsFolder(file) => Path.IsRemote(file) ? Path.Extension(file) = "" : InStr(FileExist(file), "D") > 0

    ; Icon of an image: its thumbnail, filling the icon square or the whole image (Features.Clipboard.FillThumbnails, see IconCache)
    static Thumbnail(file) => (AppSettings.Feature("Clipboard")["FillThumbnails"] ? "thumbfill:" : "thumb:") file

    ; Icon of one copied file: image files (a picture copied in a chat program is often a file in its cache) show a thumbnail like copied images;
    ; not on network locations, where IconCache reads no files
    static FileIcon(file) => (TextTools.Match(file, "i)\.(jpe?g|png|gif|bmp|webp|tiff?|heic|avif)$") && !Path.IsRemote(file)) ? ClipboardProvider.Thumbnail(file) : file

    static _ImageTitle(entry) => I18n.T("Clipboard.Image", entry.Has("Width") ? entry["Width"] : "?", entry.Has("Height") ? entry["Height"] : "?")

    static _Names(files) {
        names := ""
        for filePath in files {
            names .= (names = "" ? "" : ", ") Path.Leaf(RTrim(filePath, "\"))
            if (StrLen(names) > 100)
                return TextTools.Head(names, 100) "..."
        }
        return names
    }

    ; F3 / right-click "Edit": text is saved as a snippet, files are added as custom commands; images can't be edited
    static CanEditItem(item) => ClipboardProvider.TypeOf(item.Source) != "image"

    static EditItem(item) {
        switch ClipboardProvider.TypeOf(item.Source) {
            case "files": return CustomCommandProvider.AddFromPaths(item.Source["Files"])
            case "image": return false
        }
        return SnippetProvider.Edit("", Map("Name", TextTools.Head(ClipboardProvider._Preview(item.Arg), 40), "Text", item.Arg))
    }

    static DeleteItem(item) {
        ClipboardProvider.RemoveEntry(item.Source)
        return true
    }

    ; Pastes a history entry into the foreground window and moves it to the top; it stays on the clipboard, so Ctrl+V pastes it again
    ; (like Ditto and Win+V). Putting it there isn't recorded as a new copy: the clipboard is borrowed meanwhile
    static Paste(text) {
        ClipboardProvider.Add(text, ClipboardProvider._EntryApp(text))
        return ActionCatalog.PasteText(text, true, true)
    }

    static PasteEntry(entry) {
        switch ClipboardProvider.TypeOf(entry) {
            case "files":
                ClipboardProvider._MoveToTop(entry)
                files := entry["Files"]
                return ClipboardProvider._PasteWith(() => ClipboardData.SetFiles(files))
            case "image":
                ClipboardProvider._MoveToTop(entry)
                imageFile := ClipboardProvider.Folder "\" entry["Image"]
                return ClipboardProvider._PasteWith(() => ClipboardData.SetImage(imageFile))
        }
        if !IsObject(formats := ClipboardProvider.FormatsOf(entry))
            return ClipboardProvider.Paste(entry["Text"])
        ClipboardProvider._MoveToTop(entry)
        return ActionCatalog.PasteText(entry["Text"], true, true, formats)
    }

    ; "Copy" of a text entry: with its formatting, and it moves to the top. Copied as plain text, the history would record that copy
    ; as a new entry without formatting in place of this one (the same text), and the formatting would be lost
    static CopyEntry(entry) {
        if !IsObject(formats := ClipboardProvider.FormatsOf(entry))
            return ActionCatalog.CopyText(entry["Text"])
        ClipboardData.Borrow(1000)                                          ; not recorded as a new copy
        if !ClipboardData.SetText(entry["Text"], formats)
            return (App.Notify(I18n.T("Clipboard.Busy"), 3000), false)
        ClipboardProvider._MoveToTop(entry)
        App.Notify(I18n.T("Search.Copied", ActionCatalog._Preview(entry["Text"])))
        return true
    }

    ; "Paste as Plain Text" of an entry with formatting: the text alone (it stays on the clipboard like a paste, without the formatting)
    static PastePlain(entry) {
        ClipboardProvider._MoveToTop(entry)
        return ActionCatalog.PasteText(entry["Text"], true, true)
    }

    ; Puts files / an image on the clipboard and pastes them with Ctrl+V; they stay there, like text (see Paste)
    static _PasteWith(setter) {
        if !App.FocusPreviousWindow()
            return ActionCatalog.CopyInstead(setter, true)
        Win.WaitModifiersUp()
        ClipboardData.Borrow(AppSettings.Feature("Snippets")["PasteDelay"] + 1000)
        saved := ClipboardData.Save(&ok), pasted := false
        if !ok
            return (App.Notify(I18n.T("Clipboard.Busy"), 3000), false)
        try {                                                               ; the user's clipboard comes back unless the paste went out
            if !setter()
                return false
            SendInput("^v")
            pasted := true
        } finally {
            if !pasted
                ClipboardData.Write(saved)
        }
        return true
    }

    ;---------------------------------------------------------------------------
    ; History
    ;---------------------------------------------------------------------------
    ; formats: Map(name -> Buffer) from ClipboardData.ReadFormats, saved as a .fmt file at once (like images)
    static Add(text, source := "", formats := "") {
        options := AppSettings.Feature("Clipboard")
        if (Trim(text, " `t`r`n") = "" || StrLen(text) > options["MaxItemLength"])
            return false
        entry := Map("Text", text, "Time", A_Now, "App", source)
        if (IsObject(formats) && formats.Count && (name := ClipboardProvider._SaveFormats(formats)) != "")
            entry["Formats"] := name
        if IsObject(previous := ClipboardProvider._RemoveSame("text", text)) && ClipboardProvider.IsPinned(previous)
            entry["Pinned"] := 1                                            ; a pinned entry copied / pasted again stays pinned
        ClipboardProvider.Entries.InsertAt(1, entry)
        ClipboardProvider._Trim()
        ClipboardProvider._SaveLater()
        return true
    }

    static AddFiles(files, source := "") {
        if !files.Length
            return false
        joined := TextTools.Join(files)
        entry := Map("Type", "files", "Files", files, "Text", joined, "Time", A_Now, "App", source)
        if IsObject(previous := ClipboardProvider._RemoveSame("files", joined)) && ClipboardProvider.IsPinned(previous)
            entry["Pinned"] := 1
        ClipboardProvider.Entries.InsertAt(1, entry)
        ClipboardProvider._Trim()
        ClipboardProvider._SaveLater()
        return true
    }

    ; Saves the image on the clipboard as a PNG and adds it to the history; if it is identical to an existing one, that one just moves to the top.
    ; busy: another program kept the clipboard open, nothing was read (_Record tries again later)
    static AddImage(source := "", &busy := false) {
        try DirCreate(ClipboardProvider.Folder)
        name := "img-" A_Now "-" Random(100000, 999999) ".png"
        imageFile := ClipboardProvider.Folder "\" name
        size := ClipboardData.SaveImage(imageFile, &busy)
        if !IsObject(size) {
            if (!busy && ClipboardData.HasImage())                          ; there was an image, but it couldn't be read (data that doesn't match its header) or written (folder not writable, disk full)
                Logger.Warn("ClipboardProvider: could not read the clipboard image or save it to " ClipboardProvider.Folder)
            return false
        }
        return ClipboardProvider.AddImageFile(name, size.Width, size.Height, source)
    }

    ; Adds a PNG already saved in Data\Clipboard to the history (for AddImage and tests)
    static AddImageFile(name, width, height, source := "") {
        imageFile := ClipboardProvider.Folder "\" name
        for entry in ClipboardProvider.Entries {
            if (ClipboardProvider.TypeOf(entry) = "image" && entry["Image"] != name && entry["Width"] = width && entry["Height"] = height
                && ClipboardProvider._SameFile(ClipboardProvider.Folder "\" entry["Image"], imageFile)) {
                try FileDelete(imageFile)
                ClipboardProvider._MoveToTop(entry)
                ClipboardProvider._SaveLater()
                return true
            }
        }
        ClipboardProvider.Entries.InsertAt(1, Map("Type", "image", "Image", name, "Width", width, "Height", height, "Text", "", "Time", A_Now, "App", source))
        ClipboardProvider._Trim()
        ClipboardProvider._SaveLater()
        return true
    }

    static Remove(text) {
        ClipboardProvider._RemoveSame("text", text)
        ClipboardProvider._SaveLater()
    }

    static RemoveEntry(target) {
        for index, entry in ClipboardProvider.Entries {
            if (entry = target) {
                ClipboardProvider.Entries.RemoveAt(index)
                break
            }
        }
        ClipboardProvider._SaveLater()
    }

    ; How many entries there are and how many of them are pinned (the saved history too, if it can be read now), e.g. for the question before Clear
    static Counts() {
        if ClipboardProvider._unread
            ClipboardProvider._LoadUnread()
        pinned := 0
        for entry in ClipboardProvider.Entries
            pinned += ClipboardProvider.IsPinned(entry) ? 1 : 0
        return {Total: ClipboardProvider.Entries.Length, Pinned: pinned}
    }

    static Clear() {                                                        ; pinned entries are kept
        if ClipboardProvider._unread                                        ; the saved history too, if it can be read now
            ClipboardProvider._LoadUnread()
        kept := []
        for entry in ClipboardProvider.Entries
            if ClipboardProvider.IsPinned(entry)
                kept.Push(entry)
        ClipboardProvider.Entries := kept
        ClipboardProvider._SaveLater()
        App.Notify(I18n.T("Clipboard.Cleared"))
    }

    ; Text of entry n (1 = newest), skipping files and images; "" if none
    static TextAt(n) {
        for entry in ClipboardProvider.Entries
            if (ClipboardProvider.TypeOf(entry) = "text" && --n = 0)
                return entry["Text"]
        return ""
    }

    ; Removes entries with the same content and returns the removed one ("" if none)
    static _RemoveSame(type, text) {
        for index, entry in ClipboardProvider.Entries {
            if (ClipboardProvider.TypeOf(entry) = type && entry["Text"] == text)
                return ClipboardProvider.Entries.RemoveAt(index)
        }
        return ""
    }

    static _MoveToTop(target) {
        for index, entry in ClipboardProvider.Entries {
            if (entry = target) {
                ClipboardProvider.Entries.RemoveAt(index)
                break
            }
        }
        target["Time"] := A_Now
        ClipboardProvider.Entries.InsertAt(1, target)
        ClipboardProvider._SaveLater()
    }

    ; Formatting kept for the newest entries up to this many bytes of .fmt files in all: one can be up to about 4 MB (two formats of
    ; ClipboardData.MaxFormatSize), and with MaxItems up to 10,000 the folder had no bound
    static MaxFormatBytes := 100 * 1024 * 1024

    ; Entries older than KeepDays are removed at start-up, when something is copied (_Trim) and every ExpiryCheckMs, so also on a PC where
    ; ALTRun runs for weeks and nothing is copied. An entry's time is when it was last copied or pasted (_MoveToTop)
    static ExpiryCheckMs := 60 * 60 * 1000

    ; Returns how many entries were removed. The times are compared as text (yyyyMMddHHmmss); an entry without a valid one is kept
    static _Expire(entries) {
        if !(days := AppSettings.Feature("Clipboard")["KeepDays"])
            return 0
        oldest := DateAdd(A_Now, -days, "Days"), index := entries.Length, removed := 0
        while (index >= 1) {
            stamp := String(entries[index]["Time"])
            if (IsTime(stamp) && StrCompare(stamp, oldest) < 0 && !ClipboardProvider.IsPinned(entries[index]))
                entries.RemoveAt(index), removed++
            index--
        }
        return removed
    }

    ; Their files (images, long texts, formatting) are deleted by the save
    static _DeleteExpired() {
        if !(removed := ClipboardProvider._Expire(ClipboardProvider.Entries))
            return
        Logger.Debug("ClipboardProvider: " removed " entries older than " AppSettings.Feature("Clipboard")["KeepDays"] " days deleted")
        ClipboardProvider._SaveLater()
    }

    ; Removes expired entries, then over the limit the oldest (not pinned ones); images have their own limit (MaxImages); then older entries past
    ; MaxFormatBytes of formatting lose it and paste as plain text (pinned ones keep it). Files no longer used are deleted when saving
    static _Trim() {
        options := AppSettings.Feature("Clipboard"), entries := ClipboardProvider.Entries
        ClipboardProvider._Expire(entries)
        index := entries.Length
        while (entries.Length > options["MaxItems"] && index >= 1) {
            if !ClipboardProvider.IsPinned(entries[index])
                entries.RemoveAt(index)
            index--
        }
        images := 0, index := 1
        while (index <= entries.Length) {
            if (ClipboardProvider.TypeOf(entries[index]) = "image" && ++images > options["MaxImages"] && !ClipboardProvider.IsPinned(entries[index])) {
                entries.RemoveAt(index)
                continue
            }
            index++
        }
        total := 0, over := false, dropped := 0
        for entry in entries {
            if !entry.Has("Formats")
                continue
            size := ClipboardProvider._FormatsSize(entry)
            over := over || (total + size > ClipboardProvider.MaxFormatBytes)
            if (over && !ClipboardProvider.IsPinned(entry))
                entry.Delete("Formats"), entry.Delete("FormatsSize"), dropped++
            else
                total += size
        }
        if dropped
            Logger.Debug("ClipboardProvider: formatting of " dropped " older entries dropped (over " ClipboardProvider.MaxFormatBytes " bytes)")
    }

    ; The size of an entry's .fmt file, kept in the entry (in memory only, not saved); 0 when it can't be read
    static _FormatsSize(entry) {
        if !entry.Has("FormatsSize") {
            try size := FileGetSize(ClipboardProvider.Folder "\" entry["Formats"])
            catch
                size := 0
            entry["FormatsSize"] := size
        }
        return entry["FormatsSize"]
    }

    static _SameFile(a, b) {
        try {
            if (FileGetSize(a) != FileGetSize(b))
                return false
            first := FileRead(a, "RAW"), second := FileRead(b, "RAW")
            return DllCall("ntdll\RtlCompareMemory", "Ptr", first, "Ptr", second, "UPtr", first.Size, "UPtr") = first.Size
        }
        return false
    }

    static _EntryApp(text) {
        for entry in ClipboardProvider.Entries
            if (ClipboardProvider.TypeOf(entry) = "text" && entry["Text"] == text)
                return entry["App"]
        return ""
    }

    ;---------------------------------------------------------------------------
    ; Recording
    ;---------------------------------------------------------------------------
    ; The clipboard changed: wait ReadDelay before reading. Many programs (screenshot tools etc.) open the clipboard again right after writing it,
    ; and reading at once would hold it and make their OpenClipboard fail. If it changes again while waiting: read the previous change first, then wait for this one
    ; (when merging a double Ctrl+C, the first copy has to be recorded first)
    static _OnChange(dataType) {
        if (dataType = 0 || ClipboardData.Borrowed())                      ; 0 = the clipboard was emptied
            return
        processName := ""
        try processName := WinGetProcessName("A")                          ; the foreground program at the time of copying
        if IsObject(ClipboardProvider._pending)
            ClipboardProvider._ReadPending()
        ClipboardProvider._pending := {Type: dataType, App: processName}
        if !IsObject(ClipboardProvider._readTimer)
            ClipboardProvider._readTimer := ObjBindMethod(ClipboardProvider, "_ReadPending")
        SetTimer(ClipboardProvider._readTimer, -ClipboardProvider.ReadDelay)
    }

    static _ReadPending() {
        pending := ClipboardProvider._pending
        ClipboardProvider._pending := ""
        if IsObject(ClipboardProvider._readTimer)
            SetTimer(ClipboardProvider._readTimer, 0)
        if (IsObject(pending) && !ClipboardData.Borrowed()                  ; ALTRun borrowed the clipboard meanwhile: it now holds temporary content, not recorded
            && !ClipboardProvider._Record(pending.Type, pending.App))
            ClipboardProvider._ReadLater(pending)
    }

    ; The copying program still keeps the clipboard open (WeChat while it puts a copied picture there, #730): read again in BusyRetryMs,
    ; BusyTries times in all; then this copy isn't recorded (the reads logged why). A newer copy meanwhile reads this one first, as usual
    static BusyRetryMs := 300, BusyTries := 3
    static _ReadLater(pending) {
        tries := pending.HasOwnProp("Tries") ? pending.Tries + 1 : 2
        if (tries > ClipboardProvider.BusyTries)
            return Logger.Warn("Clipboard history: the clipboard stayed busy, this copy isn't recorded")
        ClipboardProvider._pending := {Type: pending.Type, App: pending.App, Tries: tries}
        if !IsObject(ClipboardProvider._readTimer)
            ClipboardProvider._readTimer := ObjBindMethod(ClipboardProvider, "_ReadPending")
        SetTimer(ClipboardProvider._readTimer, -ClipboardProvider.BusyRetryMs)
    }

    ; false: the clipboard couldn't be read (another program keeps it open), try again later
    static _Record(dataType, processName) {
        if ClipboardProvider.IsPrivate(&busy)
            return !busy
        options := AppSettings.Feature("Clipboard")
        for ignored in options["IgnoreApps"]
            if (processName = ignored)
                return true
        if (dataType = 1) {                                                 ; 1 = text (copied files too; the content is their paths)
            if ClipboardData.HasFiles() {
                files := ClipboardData.Files(&ok)
                if ok
                    ClipboardProvider.AddFiles(files, processName)
                return ok
            }
            text := ClipboardData.ReadText(&ok)
            if !ok
                return false
            if !(A_TickCount < ClipboardProvider._mergeUntil && ClipboardProvider._Merge(text, processName))
                ClipboardProvider.Add(text, processName, (options["Persist"] && StrLen(text) <= options["MaxItemLength"])   ; (text that isn't recorded: its formatting isn't
                    ? ClipboardData.ReadFormats(text) : "")                                                                   ; read either, a huge Excel copy is slow to produce)
            return true
        }
        if (options["Images"] && options["Persist"] && ClipboardData.HasImage()) {   ; 2 = other formats; images are only recorded when the history is saved
            ClipboardProvider.AddImage(processName, &busy)
            return !busy
        }
        return true
    }

    ; Double Ctrl+C: the text of the first copy is already the newest entry; when the second copy has the same text it is appended to the previous entry,
    ; and the clipboard gets the merged text too
    static _OnCopyKey() {
        if (A_PriorHotkey = A_ThisHotkey && A_TimeSincePriorHotkey < ClipboardProvider.MergeWindow)
            ClipboardProvider._mergeUntil := A_TickCount + 1500
    }

    static _Merge(text, source := "") {
        entries := ClipboardProvider.Entries
        if (entries.Length < 2 || ClipboardProvider.TypeOf(entries[1]) != "text" || !(entries[1]["Text"] == text)
            || ClipboardProvider.TypeOf(entries[2]) != "text")
            return false
        merged := RTrim(entries[2]["Text"], "`r`n") "`r`n" text
        if (StrLen(merged) > AppSettings.Feature("Clipboard")["MaxItemLength"])
            return false
        ClipboardProvider._mergeUntil := 0
        entries.RemoveAt(1, 2)
        ClipboardProvider.Add(merged, source)
        ClipboardData.Borrow(500)
        if ClipboardData.Write(merged)
            App.Notify(I18n.T("Clipboard.Merged"))
        return true
    }

    ; Password managers and the like mark clipboard content "don't record" (Windows' clipboard history respects it too; {query|clipboard} in web searches doesn't read it either).
    ; CanIncludeInClipboardHistory has to be read (0 = don't): when it can't be, the content counts as private, and busy tells that another
    ; program keeps the clipboard open. It used to count as allowed, so a password could be recorded when the clipboard was free again a moment later
    static IsPrivate(&busy := false) {
        static excludeFormat := DllCall("RegisterClipboardFormat", "Str", "ExcludeClipboardContentFromMonitorProcessing", "UInt")
        static historyFormat := DllCall("RegisterClipboardFormat", "Str", "CanIncludeInClipboardHistory", "UInt")
        busy := false
        if DllCall("IsClipboardFormatAvailable", "UInt", excludeFormat)
            return true
        if !DllCall("IsClipboardFormatAvailable", "UInt", historyFormat)
            return false
        if (busy := !ClipboardData._Open())
            return true
        allowed := 0
        if (handle := DllCall("GetClipboardData", "UInt", historyFormat, "Ptr")) {
            if (pointer := DllCall("GlobalLock", "Ptr", handle, "Ptr")) {
                allowed := NumGet(pointer, "UInt")
                DllCall("GlobalUnlock", "Ptr", handle)
            }
        }
        DllCall("CloseClipboard")
        return !allowed
    }

    ;---------------------------------------------------------------------------
    ; Formatting
    ;---------------------------------------------------------------------------
    static _Preview(text) {
        text := Trim(TextTools.Replace(text, "\s+", " "))
        return (StrLen(text) > 120) ? TextTools.Head(text, 120) "..." : text
    }

    static _FormatTime(timestamp) {
        if (SubStr(timestamp, 1, 8) = FormatTime(, "yyyyMMdd"))
            return FormatTime(timestamp, "HH:mm")
        return FormatTime(timestamp, "yyyy-MM-dd HH:mm")
    }

    ;---------------------------------------------------------------------------
    ; Persistence
    ;---------------------------------------------------------------------------
    ; Reads the saved history. A file that can't be read right now (held by a sync tool or antivirus) is not an empty history: taken
    ; for one, the next copy would save the new list over it and delete the long entries and images it lists as "no longer in the
    ; history". It is left alone and read again before anything is saved (_LoadUnread)
    static _Load() {
        ClipboardProvider._unread := false
        if !FileExist(ClipboardProvider.File)
            return
        try text := SafeFile.ReadText(ClipboardProvider.File)
        catch as e {
            ClipboardProvider._unread := true
            Logger.Error("ClipboardProvider: cannot read history now (kept; read again before saving) - " e.Message)
            return
        }
        ClipboardProvider.Entries := ClipboardProvider._ParseHistory(text)
    }

    ; The history that couldn't be read at start-up, read now: its entries go after this run's (the same text or files once, pinned
    ; if either was). false while it still can't be read: nothing is saved then
    static _LoadUnread() {
        if FileExist(ClipboardProvider.File) {
            try text := SafeFile.ReadText(ClipboardProvider.File, , 1)
            catch
                return false
            for entry in ClipboardProvider._ParseHistory(text) {
                same := ""
                if (ClipboardProvider.TypeOf(entry) != "image") {
                    for current in ClipboardProvider.Entries
                        if (ClipboardProvider.TypeOf(current) = ClipboardProvider.TypeOf(entry) && current["Text"] == entry["Text"]) {
                            same := current
                            break
                        }
                }
                if !IsObject(same)
                    ClipboardProvider.Entries.Push(entry)
                else if ClipboardProvider.IsPinned(entry)
                    same["Pinned"] := 1
            }
            ClipboardProvider._Trim()
        }
        ClipboardProvider._unread := false
        return true
    }

    ; The text of ClipboardHistory.json -> its entries. A file that doesn't parse is kept as .bad before a save replaces it
    static _ParseHistory(text) {
        entries := []
        try {
            data := JSON.Parse(text)
            if !(data is Map && data.Has("Entries") && data["Entries"] is Array)
                return entries
            for entry in data["Entries"] {
                if !(entry is Map)
                    continue
                switch ClipboardProvider.TypeOf(entry) {
                    case "files":
                        if !(entry.Has("Files") && entry["Files"] is Array && entry["Files"].Length)
                            continue
                        entry["Text"] := TextTools.Join(entry["Files"])
                    case "image":
                        if !(entry.Has("Image") && FileExist(ClipboardProvider.Folder "\" entry["Image"]))
                            continue
                        entry["Text"] := ""
                    default:
                        if (entry.Has("Formats") && !(entry["Formats"] is String && TextTools.Match(entry["Formats"], "^[\w-]+\.fmt$")   ; only a file name ALTRun gave it
                            && FileExist(ClipboardProvider.Folder "\" entry["Formats"])))   ; gone (another PC, LocalFiles = 1): pastes as plain text
                            entry.Delete("Formats")
                        if entry.Has("File") {                              ; a very long entry: the text is in a separate file
                            try entry["Text"] := FileRead(ClipboardProvider.Folder "\" entry["File"], "UTF-8")
                            catch
                                continue
                        }
                        if !entry.Has("Text")
                            continue
                }
                if !entry.Has("Time")
                    entry["Time"] := A_Now
                entries.Push(entry)
            }
        } catch as e {
            Logger.Error("ClipboardProvider: cannot read history - " e.Message)
            try FileCopy(ClipboardProvider.File, ClipboardProvider.File ".bad", true)
            return []
        }
        return entries
    }

    ; Deletes the history saved on disk (the list, a .bad copy of it, the long entries and images): asked when saving it is turned off
    static DeleteSaved() {
        for saved in [ClipboardProvider.File, ClipboardProvider.File ".bad"]
            try FileDelete(saved)
        try DirDelete(ClipboardProvider.Folder, true)
        ClipboardProvider._lines := Map()                                   ; nothing is saved from now on: don't keep the entries' JSON
        return !FileExist(ClipboardProvider.File) && !InStr(FileExist(ClipboardProvider.Folder), "D")
    }

    static Save() {
        if !AppSettings.Feature("Clipboard")["Persist"]
            return true
        if (ClipboardProvider._unread && !ClipboardProvider._LoadUnread())  ; the saved history still can't be read: nothing is written
            return false                                                    ; over it (tried again at the next save)
        try {
            DirCreate(AppSettings.DataDir)
            lines := [], keep := Map(), cache := Map()
            for entry in ClipboardProvider.Entries {
                switch ClipboardProvider.TypeOf(entry) {
                    case "image":
                        keep[StrLower(entry["Image"])] := true
                    case "text":
                        if entry.Has("Formats")
                            keep[StrLower(entry["Formats"])] := true
                        if (StrLen(entry["Text"]) > ClipboardProvider.LargeText) {
                            if (!entry.Has("File") || !FileExist(ClipboardProvider.Folder "\" entry["File"])) {   ; a new long entry: written only this once
                                DirCreate(ClipboardProvider.Folder)
                                name := (entry.Has("Time") ? entry["Time"] : A_Now) "-" Random(100000, 999999) ".txt"
                                SafeFile.WriteText(ClipboardProvider.Folder "\" name, entry["Text"])   ; whole or not at all: a file cut short (disk full) would be kept
                                entry["File"] := name                       ; as it is and read back cut short; only once it is there
                            }
                            keep[StrLower(entry["File"])] := true
                        }
                }
                lines.Push(ClipboardProvider._Line(entry, cache))
            }
            ClipboardProvider._lines := cache                               ; entries no longer in the history drop out
            SafeFile.WriteText(ClipboardProvider.File, "{`r`n  `"Entries`": " (lines.Length ? "[`r`n" JSON.Join(lines, ",`r`n") "`r`n  ]" : "[]") "`r`n}")
            Loop Files, ClipboardProvider.Folder "\*.*" {                  ; Deletes long entries, images and formatting no longer in the history
                if (TextTools.Match(A_LoopFileName, "i)\.(txt|png|fmt)$") && !keep.Has(StrLower(A_LoopFileName)))
                    try FileDelete(A_LoopFileFullPath)
            }
            return true
        } catch as e {
            Logger.Error("ClipboardProvider: cannot write history - " e.Message)
            return false
        }
    }

    ; The JSON of one entry as Save writes it (an item of the Entries array). Converting every entry on every copy took about 1 s with
    ; 10,000 entries (in Wine), so the text of the last save is kept per entry (_lines) and reused while the entry is unchanged. Only these fields
    ; are changed in place (pin, move to top, the file of a long entry); the text and files of an entry never are (a merge adds a new entry)
    static _Line(entry, cache) {
        stamp := entry.Has("Time") ? entry["Time"] : A_Now, source := entry.Has("App") ? entry["App"] : ""
        formats := entry.Has("Formats") ? entry["Formats"] : ""
        key := stamp "|" source "|" ClipboardProvider.IsPinned(entry) "|" (entry.Has("File") ? entry["File"] : "") "|" StrLen(entry["Text"]) "|" formats
        if (ClipboardProvider._lines.Has(entry) && ClipboardProvider._lines[entry][1] == key)
            return (cache[entry] := ClipboardProvider._lines[entry])[2]
        switch ClipboardProvider.TypeOf(entry) {
            case "files": saved := Map("Type", "files", "Files", entry["Files"], "Time", stamp, "App", source)
            case "image": saved := Map("Type", "image", "Image", entry["Image"], "Width", entry["Width"], "Height", entry["Height"], "Time", stamp, "App", source)
            default:      saved := entry.Has("File") && StrLen(entry["Text"]) > ClipboardProvider.LargeText
                              ? Map("File", entry["File"], "Time", stamp, "App", source) : Map("Text", entry["Text"], "Time", stamp, "App", source)
                          if (formats != "")
                              saved["Formats"] := formats
        }
        if ClipboardProvider.IsPinned(entry)
            saved["Pinned"] := 1
        cache[entry] := [key, line := "    " JSON.Stringify(saved, 2)]
        return line
    }

    ; Writes formatting to a new .fmt file in the Clipboard folder and returns its name, "" when it can't be written (the entry is then plain text).
    ; Not through SafeFile (flushed to the disk on every copy): a file cut short or zero-filled by a power cut isn't read (UnpackFormats), the entry pastes as plain text
    static _SaveFormats(formats) {
        try {
            DirCreate(ClipboardProvider.Folder)
            name := A_Now "-" Random(100000, 999999) ".fmt", packed := ClipboardData.PackFormats(formats)
            out := FileOpen(ClipboardProvider.Folder "\" name, "w")
            written := out.RawWrite(packed, packed.Size), out.Close()
            if (written != packed.Size)
                throw Error("disk full?")
            return name
        } catch as e {
            Logger.Error("ClipboardProvider: cannot save the formatting to " ClipboardProvider.Folder " - " e.Message)
            return ""
        }
    }

    ; The formatting of an entry (Map(name -> Buffer)), "" when it has none or its file can't be read (it then pastes as plain text)
    static FormatsOf(entry) {
        if !entry.Has("Formats")
            return ""
        try formats := ClipboardData.UnpackFormats(FileRead(ClipboardProvider.Folder "\" entry["Formats"], "RAW"))
        catch as e
            return (Logger.Warn("ClipboardProvider: cannot read " entry["Formats"] " - " e.Message), "")
        if !IsObject(formats)
            Logger.Warn("ClipboardProvider: " entry["Formats"] " isn't formatting saved by ALTRun")
        return formats
    }

    ; Not while the search window is open: writing the history (about 0.1 s) would stall typing
    static SaveDelay := 2000, SaveRetryMs := 2000
    static _SaveLater() {
        if (ClipboardProvider._saveTimer = "")
            ClipboardProvider._saveTimer := Logger.Watch("save clipboard", () => ClipboardProvider._SaveWhenIdle())
        SetTimer(ClipboardProvider._saveTimer, -ClipboardProvider.SaveDelay)
    }

    static _SaveWhenIdle() {
        if !BackgroundWork.CanRun()
            return SetTimer(ClipboardProvider._saveTimer, -ClipboardProvider.SaveRetryMs)
        if (retry := SaveRetry.After("Prefs.Feature.Clipboard", ClipboardProvider.Save()))
            SetTimer(ClipboardProvider._saveTimer, -retry)
    }
}
