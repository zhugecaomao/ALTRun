;===============================================================================
; FileIndex.ahk - the built-in file / folder index (used when Everything isn't running) (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Indexes the folders in Features.FileSearch.ScopeFolders (default: Desktop, Documents, Downloads),
; ScopeDepth levels deep, folders and files, at most MaxEntries entries.
;
; Scanning runs in the background in batches (at most about 15 ms per timer tick, with a stack of folders to scan instead of recursion),
; so the UI keeps responding; the result is cached in Data\FileIndex.bin and read at the next start-up. When the search window is open (or opening)
; during a scan it pauses (if an old index is available) and goes on after it closes; the cache write after a scan (in one go) waits
; until keyboard and mouse have been idle for SaveIdleMs, and is done at once on exit if still pending. When it rescans:
;   - watching ScopeFolders (FolderWatcher): files / folders added, deleted or renamed (not file modifications, temporary files, anything deeper than ScopeDepth,
;     matching ScopeExclude or in ALTRun's own folders); rescans after WatchQuietMs of quiet, at least WatchMinGapMs apart
;   - as a fallback: the cache is older than RefreshMinutes (at least 5), checked at start-up and every minute after, waiting for RefreshIdleMs of keyboard and mouse idle
;   - never while Everything is used (UseEverything and running)
; If Everything is running at start-up (and UseEverything), neither the cache is read nor a scan done (up to 30,000 entries that wouldn't be used);
; it is read when the built-in index is really needed (Everything was closed).
;
; Usage:
;   FileIndex.Start()                      at start-up (reads the cache, starts a background scan if needed)
;   FileIndex.Search("report", 20)         -> [{Path, IsFolder, Score}] sorted by score
;   FileIndex.Search("cs", 20)             Chinese file names also match by pinyin initials ("测试.bat"), 5 points below a direct match of the same tier,
;                                          and by full pinyin ("ceshi", "cshi", #667) once it is spelled in the background (_SpellSome)
;   FileIndex.Count                        entries in the index
;   FileIndex.SetEntries(paths, folders)   replaces the index (tests); folders: 1 / 0 per path
;
; The entries are packed (FileIndex.Entries): every name in one long text, per entry its place and folder in a Buffer, each folder path once.
; Kept as arrays (full path, lower-case name and folder flag per entry, each string a separate allocation), the index data of 30,000
; entries took about 35 MB, some 1.2 KB per entry; packed it takes about 4.7 MB (measured on Windows Server 2025, GitHub Actions).
; A search finds the needle in the long lower-case string with InStr (case-sensitive, both sides are lower case) instead of scoring
; every name in a loop, so it only touches the names that contain it, see Entries.Find.
; AutoHotkey copies a string held in an object property whenever an expression reads it, and "obj.prop .= x" builds a new string each time.
; So the names are collected in short pieces and joined once (Seal), and the names as shown are kept in a Buffer, read one at a time with
; StrGet: appending to the property and reading names out of it made a rescan of 64,000 entries take 94 s and reading its cache 92 s.
; The cache is binary (Entries.Save / Load): the Buffer and the folder table as they are in memory, read back in a few milliseconds
;===============================================================================

class FileIndex {
    static File     := AppSettings.DataDir "\FileIndex.bin"
    static OldFiles := [AppSettings.DataDir "\FileIndex.txt", AppSettings.DataDir "\FileIndex.json"]   ; the caches of older versions (text, JSON): deleted, the index is rebuilt once
    static CacheMagic := "ALTRunIX", CacheVersion := 1
    static Data     := FileIndex.Entries()                                 ; the index, see Entries
    ; Lower-case pinyin initials of Chinese file names: Map(index, "cs.bat") (only names with Chinese; search only needs these). _initialsFor = the Data they belong to
    ; (after the index changed they don't match and pinyin isn't used). Computed while scanning and kept in the cache
    static Initials := Map(), _initialsFor := ""
    static Scanning := false
    static _stack := [], _new := "", _newInitials := "", _timer := "", _unreadable := 0, _truncated := false   ; folders that couldn't be read, MaxEntries reached (for the log)
    static _slices := 0, _slowSlices := 0, _longest := 0                   ; timer runs of this scan, how many took SlowMs or more, the longest (ms): one summary line

    static Count => FileIndex.Data.Count
    static Deferred := false                                               ; Everything ran at start-up; the cache isn't read yet
    static _refreshTimer := "", _onDone := ""
    static RefreshIdleMs := 30000                                          ; a scheduled rebuild waits for keyboard and mouse to be idle this long
    static WatchQuietMs := 5000, WatchMinGapMs := 300000, SaveIdleMs := 2000
    static _watcher := "", _watchTimer := "", _changedAt := 0, _lastScan := 0, _savePending := false, _saveTimer := ""
    ; temporary files that don't count as changes: downloads in progress, Office lock files for open documents, editors' temporary files
    static TempNames := "i)(\.(crdownload|part|partial|download|tmp|temp)$|^~\$|^\.~lock\.|~$)"

    static Start() {
        FileIndex._refreshTimer := Logger.Watch("file index refresh check", () => FileIndex._CheckRefresh())
        WinTimer.Set(FileIndex._refreshTimer, 60000)
        options := AppSettings.Feature("FileSearch")
        if (options["UseEverything"] && Everything.IsRunning()) {
            FileIndex.Deferred := true
            Logger.Debug("FileIndex: Everything is running, built-in index not loaded")
            return
        }
        FileIndex._Load(5000)
    }

    ; Reads the cache; without one, or if it is out of date, rescans in the background after delay ms. Starts watching the folders (the built-in index is in use)
    static _Load(delay) {
        FileIndex.Deferred := false
        FileIndex.StartWatching()
        if FileIndex._LoadCache() && !FileIndex._CacheExpired()
            return
        SetTimer(() => FileIndex.Rebuild(), -delay)
    }

    ;---------------------------------------------------------------------------
    ; Watch the indexed folders: rescan in the background on changes (see the top of the file)
    ;---------------------------------------------------------------------------
    static StartWatching() {
        FileIndex.StopWatching()
        folders := []
        for folder in AppSettings.Feature("FileSearch")["ScopeFolders"]
            folders.Push(Path.Resolve(folder))
        FileIndex._watcher := FolderWatcher(folders, FolderWatcher.NameChanges)  ; the index only has paths: modified files need no rescan
        if (FileIndex._watchTimer = "")
            FileIndex._watchTimer := Logger.Watch("file index watch", () => FileIndex._PollWatches())
        if FileIndex._watcher.Count
            WinTimer.Set(FileIndex._watchTimer, 2000)
    }

    static StopWatching() {
        if (FileIndex._watchTimer != "")
            WinTimer.Set(FileIndex._watchTimer, 0)
        if IsObject(FileIndex._watcher)
            FileIndex._watcher.Stop()
        FileIndex._watcher := "", FileIndex._changedAt := 0
    }

    ; Every 2 s: note the time of relevant changes; rescan after WatchQuietMs of quiet, at least WatchMinGapMs after the last scan, when Everything isn't used
    static _PollWatches() {
        if !IsObject(FileIndex._watcher)
            return
        options := AppSettings.Feature("FileSearch")
        if (changes := FileIndex._watcher.Poll()).Length {
            roots := []
            for watch in FileIndex._watcher.Watches
                roots.Push(watch.Folder)
            for fullPath in changes
                if (fullPath = "*" || FileIndex.IsWatchedChange(fullPath, roots, options["ScopeDepth"], FileIndex._Exclude(options))) {
                    FileIndex._changedAt := A_TickCount
                    break
                }
        }
        if (!FileIndex._changedAt || A_TickCount - FileIndex._changedAt < FileIndex.WatchQuietMs || FileIndex.Scanning)
            return
        if (FileIndex._lastScan && A_TickCount - FileIndex._lastScan < FileIndex.WatchMinGapMs)
            return
        if (FileIndex.Deferred || (options["UseEverything"] && Everything.IsRunning()))
            return
        FileIndex._changedAt := 0
        Logger.Debug("FileIndex: folders changed, rescanning")
        FileIndex.Rebuild()
    }

    ; Pure function: whether a change at this path needs a rescan -- inside an indexed folder, no deeper than depth levels (as in scanning: the first level is 0),
    ; not a temporary file, not matching exclude (a regex on the full path), not in ALTRun's own folders
    static IsWatchedChange(fullPath, roots, depth, exclude := "", ownDir := A_ScriptDir) {
        if (ownDir != "" && InStr(fullPath, RTrim(ownDir, "\") "\") = 1)
            return false
        SplitPath(fullPath, &name)
        if TextTools.Match(name, FileIndex.TempNames)
            return false
        if (exclude != "" && TextTools.Match(fullPath, exclude))
            return false
        for root in roots {
            if (InStr(fullPath, root "\") != 1)
                continue
            relative := SubStr(fullPath, StrLen(root) + 2)
            return (StrLen(relative) - StrLen(StrReplace(relative, "\")) < depth) ? true : false
        }
        return false
    }

    ; The built-in index is needed now (Everything isn't running): read it now if it was skipped at start-up
    static EnsureLoaded() {
        if FileIndex.Deferred
            FileIndex._Load(10)
    }

    ; Every minute: when the built-in index is in use (read, Everything not used) and the cache is out of date, rescan in the background.
    ; While the user is working (idle less than RefreshIdleMs) or the search window is open, wait for the next time
    static _CheckRefresh() {
        if (FileIndex.Scanning || FileIndex.Deferred || FileIndex._savePending || !BackgroundWork.CanRun() || A_TimeIdlePhysical < FileIndex.RefreshIdleMs)
            return                                                          ; _savePending: just scanned, the cache file isn't written yet (its time is old)
        options := AppSettings.Feature("FileSearch")
        if (options["UseEverything"] && Everything.IsRunning())
            return
        if FileIndex._CacheExpired()
            FileIndex.Rebuild()
    }

    ; onDone: optional, called as onDone(count) after the scan (in a new thread, so it may show a dialog); during a scan it waits for that one to finish
    static Rebuild(onDone := "") {
        if IsObject(onDone)
            FileIndex._onDone := onDone
        if FileIndex.Scanning
            return
        FileIndex.Deferred := false, FileIndex._lastScan := A_TickCount
        options := AppSettings.Feature("FileSearch")
        FileIndex._stack := []
        for folder in options["ScopeFolders"] {
            resolved := RTrim(Path.Resolve(folder), "\")
            if (resolved != "" && FolderWatcher.IsThere(resolved))           ; an offline network folder isn't waited for (its watch reports "*" once it is back)
                FileIndex._stack.Push([resolved, 0])
        }
        FileIndex._new := FileIndex.Entries(), FileIndex._newInitials := Map(), FileIndex._unreadable := 0, FileIndex._truncated := false
        FileIndex._slices := 0, FileIndex._slowSlices := 0, FileIndex._longest := 0
        FileIndex.Scanning := true
        ; quiet: on a slow (network) folder nearly every run takes over 50 ms, and a line for each filled the log with hundreds; one
        ; summary line when the scan ends instead. A run of a second or more still reinstalls the keyboard hook (Logger.OnStall)
        if (FileIndex._timer = "")
            FileIndex._timer := Logger.Watch("file index scan", () => FileIndex._ScanSome(), true)
        SetTimer(FileIndex._timer, 10)
    }

    ; ScopeExclude when it is a valid regular expression; "" (nothing excluded) when it isn't, with a warning in the log once. Preferences
    ; checks it when saving, but the settings file can be edited by hand
    static _badExclude := ""
    static _Exclude(options) {
        pattern := options["ScopeExclude"]
        if ((problem := TextTools.RegexError(pattern)) = "")
            return pattern
        if (pattern != FileIndex._badExclude)
            Logger.Warn("FileIndex: ScopeExclude isn't a valid regular expression, nothing is excluded - " problem)
        FileIndex._badExclude := pattern
        return ""
    }

    static _ScanSome() {
        if (FileIndex.Data.Count && !BackgroundWork.CanRun())               ; pause while the search window is open or opening, go on
            return                                                          ; when it closes (the cache write too); with no index yet (first run), scan anyway
        startMs := Logger.Ms()
        options := AppSettings.Feature("FileSearch")
        exclude := FileIndex._Exclude(options)
        start := A_TickCount
        found := FileIndex._new, initials := FileIndex._newInitials
        while (FileIndex._stack.Length && A_TickCount - start < 15) {
            entry := FileIndex._stack.Pop()
            folder := entry[1], depth := entry[2]
            try {
                Loop Files, folder "\*", "FD" {
                    if TextTools.Match(A_LoopFileAttrib, "[HS]")                             ; skip hidden / system files
                        continue
                    if (exclude != "" && TextTools.Match(A_LoopFileFullPath, exclude))
                        continue
                    isFolder := InStr(A_LoopFileAttrib, "D") ? true : false
                    found.Add(A_LoopFileDir, A_LoopFileName, isFolder)
                    if ((text := FileIndex.InitialsOf(A_LoopFileName)) != "")
                        initials[found.Count] := text
                    if (isFolder && depth + 1 < options["ScopeDepth"])
                        FileIndex._stack.Push([A_LoopFileFullPath, depth + 1])
                    if (found.Count >= options["MaxEntries"]) {
                        FileIndex._stack := [], FileIndex._truncated := true
                        break
                    }
                }
            } catch
                FileIndex._unreadable += 1                                  ; e.g. a folder removed during the scan; counted for the log line below
        }
        if FileIndex._stack.Length
            return FileIndex._CountSlice(startMs)
        SetTimer(FileIndex._timer, 0)
        FileIndex.Data := found.Seal()
        FileIndex.Initials := initials, FileIndex._initialsFor := found
        FileIndex._SpellLater()
        FileIndex._new := "", FileIndex._newInitials := "", FileIndex.Scanning := false
        FileIndex._SaveWhenIdle()
        FileIndex._CountSlice(startMs)
        Logger.Debug("FileIndex: " found.Count " entries" (FileIndex._unreadable ? ", " FileIndex._unreadable " folders could not be read" : "")
            . ", scanned in " Round((A_TickCount - FileIndex._lastScan) / 1000, 1) " s (" FileIndex._slices " runs, "
            . FileIndex._slowSlices " of them " Logger.SlowMs " ms or more)")
        if (FileIndex._longest >= Logger.SlowMs)                            ; the longest run, as a "Perf: slow" line (BenchDriver reads these)
            Logger.Debug("Perf: slow file index scan " Round(FileIndex._longest) " ms")
        if FileIndex._truncated                                             ; files beyond the limit are missing from the index without anything else showing it
            Logger.Warn("FileIndex: stopped at MaxEntries (" options["MaxEntries"] "); narrow the indexed folders or raise the limit")
        if IsObject(done := FileIndex._onDone) {
            FileIndex._onDone := "", count := found.Count
            SetTimer(() => done.Call(count), -1)                            ; no dialog inside the scan timer (it would count towards its time)
        }
    }

    ; One run of the scan timer took the time since startMs (Logger.Ms): for the summary when the scan ends. One folder is read whole,
    ; so a run lasts longer than its 15 ms when reading a folder is slow (a folder on a company server: some 40 ms each, 2026-12-10)
    static _CountSlice(startMs) {
        elapsed := Logger.Ms() - startMs
        FileIndex._slices += 1, FileIndex._longest := Max(FileIndex._longest, elapsed)
        if (elapsed >= Logger.SlowMs)
            FileIndex._slowSlices += 1
    }

    ; Matches file names: exact 100 / start 90 / start of a word 80 / contains 60 (see ScoreName).
    ; foldersOnly: folders only ("folder budget")
    ; extensions: with Map("pdf", true, ...) only files with these extensions (file type filter, e.g. "doc report")
    static Search(needle, limit, foldersOnly := false, extensions := "") {
        FileIndex.EnsureLoaded()
        needle := StrLower(Trim(needle))
        if (needle = "")
            return []
        data := FileIndex.Data
        scores := Map(), matches := []
        data.Find(needle, scores, matches)
        if (FileIndex._initialsFor == data && FileIndex.UsePinyin(needle))  ; pinyin: the initials are ready and the input is one English word
            FileIndex._FindInitials(needle, scores, matches)
        if (FileIndex._initialsFor == data && IsObject(FileIndex._spelled) && FileIndex._spelled.For == FileIndex.Initials
            && (pattern := Pinyin.Pattern(needle)) != "")                   ; full pinyin: spelled and the input is letters (spaces left out)
            FileIndex._FindSpelled(pattern, scores, matches)
        if (foldersOnly || IsObject(extensions))
            for index in matches
                if (foldersOnly ? !data.IsFolderAt(index) : data.IsFolderAt(index) || !extensions.Has(StrLower(FileIndex._Ext(data.NameAt(index)))))
                    scores.Delete(index)
        results := []
        for index in FuzzyMatcher.TopIndexes(scores, limit)
            results.Push({Path: data.PathAt(index), IsFolder: data.IsFolderAt(index), Score: scores[index]})
        return results
    }

    ; The pinyin initials (only Chinese file names) as one text, "`n" before each, searched with one InStr like the names: checking them one
    ; by one took 2 ms per search with 6,400 Chinese names. Built when the initials change (after a scan or reading the cache)
    static _pinyin := ""
    static _FindInitials(needle, scores, matches) {
        initials := FileIndex.Initials
        if !(IsObject(packed := FileIndex._pinyin) && packed.For == initials) {
            text := "`n", starts := [], indexes := []
            for index, initialsText in initials
                starts.Push(StrLen(text)), indexes.Push(index), text .= initialsText "`n"   ; starts: the place of the "`n" before each
            starts.Push(StrLen(text))                                       ; and the closing one
            FileIndex._pinyin := packed := {For: initials, Text: text, Starts: starts, Indexes: indexes}
        }
        text := packed.Text, starts := packed.Starts, indexes := packed.Indexes, at := 1
        while (at := InStr(text, needle, true, at)) {
            lo := 1, hi := indexes.Length                                   ; the last line starting before at
            while (lo < hi) {
                mid := (lo + hi + 1) >> 1
                if (starts[mid] < at)
                    lo := mid
                else
                    hi := mid - 1
            }
            index := indexes[lo]
            if (!scores.Has(index) && (score := FileIndex.PinyinScore(needle, SubStr(text, starts[lo] + 1, starts[lo + 1] - starts[lo] - 1))))
                scores[index] := score, matches.Push(index)
            at := starts[lo + 1] + 1                                        ; on to the next line
        }
    }

    ; Full pinyin of the Chinese file names (#667): their Pinyin.Spell texts in one text, "`n" before each, the same layout as _pinyin, so
    ; one regular expression (Pinyin.Pattern) runs over all of them. Spelled in the background after the initials change, SpellSliceMs
    ; at a time (spelling every name at once would hold up the first search), also while the search window is open: until it is ready,
    ; file names match by their initials only
    static SpellSliceMs := 15, _spelled := "", _spellJob := "", _spellTimer := ""
    static _SpellLater() {
        indexes := []
        for index in FileIndex.Initials
            indexes.Push(index)
        FileIndex._spellJob := {For: FileIndex.Initials, Data: FileIndex._initialsFor, Pending: indexes, Next: 1, Pieces: [], Starts: [], Indexes: [], Length: 1}
        if (FileIndex._spellTimer = "")
            FileIndex._spellTimer := Logger.Watch("file index pinyin", () => FileIndex._SpellSome())
        SetTimer(FileIndex._spellTimer, 10)
    }

    ; One slice of spelling; true when there is nothing left to do (all spelled: _spelled holds them)
    static _SpellSome() {
        job := FileIndex._spellJob
        if !(IsObject(job) && job.For == FileIndex.Initials) {              ; none, or the initials changed without a new job
            FileIndex._spellJob := ""
            SetTimer(FileIndex._spellTimer, 0)
            return true
        }
        start := A_TickCount
        while (job.Next <= job.Pending.Length && A_TickCount - start < FileIndex.SpellSliceMs) {
            index := job.Pending[job.Next++]
            if !IsObject(spelled := Pinyin.Spell(job.Data.NameAt(index)))
                continue
            job.Starts.Push(job.Length), job.Indexes.Push(index), job.Pieces.Push(spelled.Text), job.Length += StrLen(spelled.Text) + 1
        }
        if (job.Next <= job.Pending.Length)
            return false
        text := "`n"                                                        ; joined once in a local variable (see the top of the file)
        for piece in job.Pieces
            text .= piece "`n"
        job.Starts.Push(job.Length)                                         ; and the closing one
        FileIndex._spelled := {For: job.For, Text: text, Starts: job.Starts, Indexes: job.Indexes}
        FileIndex._spellJob := ""
        SetTimer(FileIndex._spellTimer, 0)
        Logger.Debug("FileIndex: " job.Indexes.Length " Chinese names spelled for full pinyin")
        return true
    }

    static _FindSpelled(pattern, scores, matches) {
        packed := FileIndex._spelled, text := packed.Text, starts := packed.Starts, indexes := packed.Indexes, at := 1
        while (at := TextTools.MatchLong(&text, pattern, , at)) {
            lo := 1, hi := indexes.Length                                   ; the last line starting before at
            while (lo < hi) {
                mid := (lo + hi + 1) >> 1
                if (starts[mid] < at)
                    lo := mid
                else
                    hi := mid - 1
            }
            index := indexes[lo]
            if !scores.Has(index) {
                line := SubStr(text, starts[lo] + 1, starts[lo + 1] - starts[lo] - 1)
                if (score := FuzzyMatcher.SpelledScore(Pinyin.MatchSpelled(pattern, line), StrLen(line) - StrLen(StrReplace(line, Chr(1)))))
                    scores[index] := Max(score - 5, 50), matches.Push(index)   ; 5 lower, as PinyinScore
            }
            at := starts[lo + 1] + 1                                        ; on to the next line
        }
    }

    static _Ext(filePath) {
        SplitPath(filePath, , , &ext)
        return ext
    }

    ; Pinyin initials only when the input is one English word (several words wouldn't match ScoreName anyway; input with Chinese matches the text itself)
    static UsePinyin(needle) => !InStr(needle, " ") && !TextTools.Match(needle, "[^\x{00}-\x{7f}]")

    ; Lower-case pinyin initials of a file name ("测试.bat" -> "cs.bat"); "" without Chinese (no separate match needed)
    static InitialsOf(name) => TextTools.Match(name, "[^\x{00}-\x{ff}]") ? StrLower(Pinyin.Initials(name)) : ""

    ; Score by pinyin initials: the same rules as ScoreName, 5 points lower (direct name matches of the same tier come first), at least 50; 0 if no match
    static PinyinScore(needle, initials) => (score := FileIndex.ScoreName(needle, initials)) ? Max(score - 5, 50) : 0

    static ScoreName(needle, name) {
        if !(pos := InStr(name, needle))
            return 0
        penalty := Min(StrLen(name) - StrLen(needle), 40) * 0.1
        if (StrLen(name) = StrLen(needle))
            return 100
        if (pos = 1)
            return 90 - penalty
        if InStr(" -_.()[]", SubStr(name, pos - 1, 1))
            return 80 - penalty
        return 60 - Min(pos, 20) * 0.25 - penalty
    }

    ; The cache (see Entries.Save); an old or damaged one isn't read (false), the index is then rebuilt
    static _LoadCache() {
        for oldFile in FileIndex.OldFiles                                   ; the caches of older versions: a rescan replaces them
            if FileExist(oldFile)
                try FileDelete(oldFile)
        if !FileExist(FileIndex.File)
            return false
        try {
            if !IsObject(loaded := FileIndex.Entries.Load(FileIndex.File))
                return false
            FileIndex.Data := loaded.Data, FileIndex.Initials := loaded.Initials, FileIndex._initialsFor := loaded.Data
            FileIndex._SpellLater()
            return true
        } catch as e {
            Logger.Error("FileIndex: cannot read cache - " e.Message)
            return false
        }
    }

    ; Replaces the index with these full paths (folders: 1 for a folder, 0 for a file, per path; all files when omitted), with their pinyin initials
    ; and full pinyin (spelled at once, not in the background). For tests
    static SetEntries(paths, folders := "") {
        data := FileIndex.Entries(), initials := Map()
        for index, fullPath in paths {
            SplitPath(fullPath, &name, &dir)
            data.Add(dir, name, IsObject(folders) && folders[index])
            if ((text := FileIndex.InitialsOf(name)) != "")
                initials[data.Count] := text
        }
        FileIndex.Data := data.Seal(), FileIndex.Initials := initials, FileIndex._initialsFor := data
        FileIndex._SpellLater()
        ; spelled at once (tests search right after), here only: left running, the timer could run a slice between this loop's check
        ; and its next name and finish the job, and the loop then read past the end (Invalid index, Wine 2026-12-01)
        SetTimer(FileIndex._spellTimer, 0)
        while !FileIndex._SpellSome()
            continue
    }

    ; Whether the cache is older than RefreshMinutes (at least 5); no cache file counts as out of date
    ; Makes the cache count as out of date (the scan scope changed in Preferences): the next start-up still reads it first, then rescans in the background.
    ; A pending cache write is dropped too (scanned with the old scope; writing it on exit would make its time current again)
    static ExpireCache() {
        FileIndex._savePending := false
        try FileSetTime("20000101000000", FileIndex.File, "M")
    }

    static _CacheExpired() {
        minutes := Max(5, AppSettings.Feature("FileSearch")["RefreshMinutes"])
        try return DateDiff(A_Now, FileGetTime(FileIndex.File, "M"), "Minutes") >= minutes
        return true
    }

    ; The cache write after a scan: waits until keyboard and mouse have been idle for SaveIdleMs and the search window is closed, so it never stalls while the user works
    static _SaveWhenIdle() {
        FileIndex._savePending := true
        if (FileIndex._saveTimer = "")
            FileIndex._saveTimer := Logger.Watch("file index save", () => FileIndex._SaveIfIdle())
        SetTimer(FileIndex._saveTimer, 1000)
    }

    static _SaveIfIdle() {
        if (A_TimeIdlePhysical < FileIndex.SaveIdleMs || !BackgroundWork.CanRun())
            return
        SetTimer(FileIndex._saveTimer, 0)
        FileIndex.SavePending()
    }

    ; write a pending cache now (on exit)
    static SavePending() {
        if FileIndex._savePending
            FileIndex._SaveCache()
    }

    static _SaveCache() {
        FileIndex._savePending := false
        try {
            FileIndex.Data.Save(FileIndex.File, FileIndex._initialsFor == FileIndex.Data ? FileIndex.Initials : Map())
        } catch as e {
            Logger.Error("FileIndex: cannot write cache - " e.Message)
        }
    }

    ;---------------------------------------------------------------------------
    ; The entries, packed (see the top of the file). The names one after another, each after a "`n" and with a "`n" at the end: as they are
    ; in the Buffer Shown (UTF-16, read a name at a time with StrGet) and lower case in the string Lower (searched with InStr; StrLower keeps
    ; the length, so a place is the same in both). Info holds per entry (index 1..Count) two Int32: the place of the "`n" before its name
    ; and its folder number (negative = the entry is a folder); one more place at the end (the closing "`n"), so a name ends where the next
    ; one starts. Dirs: each folder path once, by number. Built with Add, then Seal; or read from the cache with Load
    ;---------------------------------------------------------------------------
    class Entries {
        Count := 0, Lower := "`n", Shown := "", Dirs := [], Info := Buffer(8 * 1024), _dirIds := Map(), _end := 1
        _pieces := [], _piece := "", _inPiece := 0                          ; the names added so far, in pieces of up to PieceNames (see Add)
        static PieceNames := 64

        Add(dir, name, isFolder) {
            if !this._dirIds.Has(dir)
                this.Dirs.Push(dir), this._dirIds[dir] := this.Dirs.Length
            id := this._dirIds[dir]
            if ((this.Count + 2) * 8 > this.Info.Size)
                this.Info.Size *= 2
            NumPut("Int", this._end, "Int", isFolder ? -id : id, this.Info, this.Count * 8)
            this.Count++
            this._end += StrLen(name) + 1
            ; Appending to a property copies it, so the piece is kept short and set aside every PieceNames names; joined once in Seal.
            ; A separate string per name (an array of names) left about 8 MB more in use after scanning 30,000 files (freed, but the heap keeps it)
            this._piece .= name "`n"
            if (++this._inPiece >= FileIndex.Entries.PieceNames)
                this._pieces.Push(this._piece), this._piece := "", this._inPiece := 0
        }

        ; Done adding: the closing place, no spare room, no lookup of folder numbers; the names joined into Shown and Lower
        Seal() {
            NumPut("Int", this._end, this.Info, this.Count * 8)
            this.Info.Size := (this.Count + 1) * 8, this._dirIds := ""
            text := "`n"
            for piece in this._pieces                                       ; a local variable grows in place
                text .= piece
            text .= this._piece
            this._pieces := "", this._piece := ""
            this.Shown := Buffer(StrLen(text) * 2 + 2)
            StrPut(text, this.Shown, "UTF-16")
            this.Lower := StrLower(text)
            return this
        }

        _Place(index) => NumGet(this.Info, (index - 1) * 8, "Int")
        NameAt(index) => StrGet(this.Shown.Ptr + (place := this._Place(index)) * 2, this._Place(index + 1) - place - 1, "UTF-16")
        IsFolderAt(index) => NumGet(this.Info, (index - 1) * 8 + 4, "Int") < 0
        PathAt(index) => this.Dirs[Abs(NumGet(this.Info, (index - 1) * 8 + 4, "Int"))] "\" this.NameAt(index)

        ; Every entry whose name contains needle (lower-case, no "`n"), scored like FileIndex.ScoreName: scores[index] := score, matches.Push(index).
        ; InStr finds each place in Lower; places come in order, so the entry is a few steps on from the last one, or further on found by
        ; doubling the stride (8, 16, 32...) and a binary search in the last stride: with many matches they are close together, and this
        ; took 27 instead of 42 ms when 5,000 of 30,000 names matched (a binary search over all the rest each time). The score comes from
        ; the places without cutting the name out, and the rest of that name is skipped (only its first match counts)
        Find(needle, scores, matches) {
            len := StrLen(needle), lower := this.Lower, info := this.Info, count := this.Count, entry := 0, at := 1   ; Lower read (copied) once
            while (at := InStr(lower, needle, true, at)) {                 ; case-sensitive: both sides are lower case already, and it is faster
                steps := 0
                while (entry + 1 < count && NumGet(info, (entry + 1) * 8, "Int") < at && ++steps <= 4)
                    entry++
                if (steps > 4) {                                            ; further on: double the stride, then a binary search in it
                    lo := entry, gap := 8                                   ; for the last entry starting before at
                    while ((hi := entry + gap) < count && NumGet(info, hi * 8, "Int") < at)
                        lo := hi, gap *= 2
                    hi := Min(hi, count) - 1
                    while (lo < hi) {
                        mid := (lo + hi + 1) >> 1
                        if (NumGet(info, mid * 8, "Int") < at)
                            lo := mid
                        else
                            hi := mid - 1
                    }
                    entry := lo
                }
                start := NumGet(info, entry * 8, "Int") + 1                 ; the name's first character
                next := NumGet(info, (entry + 1) * 8, "Int")
                nameLen := next - start, pos := at - start + 1
                if (nameLen = len)
                    score := 100
                else {
                    penalty := Min(nameLen - len, 40) * 0.1
                    score := (pos = 1) ? 90 - penalty
                        : InStr(" -_.()[]", SubStr(lower, at - 1, 1)) ? 80 - penalty
                        : 60 - Min(pos, 20) * 0.25 - penalty
                }
                scores[entry + 1] := score, matches.Push(entry + 1)
                if (++entry >= count)
                    break
                at := next + 1                                              ; on to the next name
            }
        }

        static HeaderSize := 28                                             ; the cache file's magic and five UInt32

        ; The cache file, binary, little-endian: the magic "ALTRunIX" (8 bytes), five UInt32 (version, Count, then the lengths in UTF-16
        ; characters of the names, the folders and the initials), Info as it is, the names as in Shown, the folder paths each followed
        ; by "`n", the pinyin initials as "index Tab initials`n" lines. Written in one go, replacing the old file only when complete (SafeFile)
        Save(file, initials) {
            dirs := "", lines := ""
            for dir in this.Dirs
                dirs .= dir "`n"
            for index, text in initials
                lines .= index "`t" text "`n"
            shownChars := this._Place(this.Count + 1)
            SafeFile.Write(file, (out) => (out.Write(FileIndex.CacheMagic)
                , out.WriteUInt(FileIndex.CacheVersion), out.WriteUInt(this.Count), out.WriteUInt(shownChars), out.WriteUInt(StrLen(dirs)), out.WriteUInt(StrLen(lines))
                , out.RawWrite(this.Info, (this.Count + 1) * 8), out.RawWrite(this.Shown, shownChars * 2)
                , StrLen(dirs) && out.RawWrite(StrPtr(dirs), StrLen(dirs) * 2), StrLen(lines) && out.RawWrite(StrPtr(lines), StrLen(lines) * 2))
                , FileIndex.Entries.HeaderSize + (this.Count + 1) * 8 + (shownChars + StrLen(dirs) + StrLen(lines)) * 2)
        }

        ; Reads a cache written by Save -> {Data, Initials}; "" if it isn't one of this version or doesn't add up (cut short, damaged)
        static Load(file) {
            headerSize := FileIndex.Entries.HeaderSize
            if !(input := FileOpen(file, "r"))
                return ""
            try {
                size := input.Length
                if (size < headerSize)
                    return ""
                magic := Buffer(8), input.RawRead(magic, 8)
                if (StrGet(magic, 8, "CP0") != FileIndex.CacheMagic || input.ReadUInt() != FileIndex.CacheVersion)
                    return ""
                count := input.ReadUInt(), shownChars := input.ReadUInt(), dirsChars := input.ReadUInt(), initialsChars := input.ReadUInt()
                if (size != headerSize + (count + 1) * 8 + (shownChars + dirsChars + initialsChars) * 2)
                    return ""
                data := FileIndex.Entries(), data._pieces := "", data._dirIds := ""
                data.Count := count, data.Info := Buffer((count + 1) * 8), input.RawRead(data.Info, data.Info.Size)
                if (NumGet(data.Info, 0, "Int") != 1 || NumGet(data.Info, count * 8, "Int") != shownChars)
                    return ""
                data.Shown := Buffer(shownChars * 2 + 2, 0), input.RawRead(data.Shown, shownChars * 2)
                data.Lower := StrLower(StrGet(data.Shown, shownChars, "UTF-16")), data._end := shownChars
                dirs := FileIndex.Entries._ReadText(input, dirsChars)
                data.Dirs := (dirs = "") ? [] : StrSplit(SubStr(dirs, 1, -1), "`n")
                initials := Map()
                Loop Parse, FileIndex.Entries._ReadText(input, initialsChars), "`n" {
                    if (A_LoopField != "" && (tab := InStr(A_LoopField, "`t")))
                        initials[Integer(SubStr(A_LoopField, 1, tab - 1))] := SubStr(A_LoopField, tab + 1)
                }
                return {Data: data, Initials: initials}
            } finally input.Close()
        }

        static _ReadText(input, chars) {
            if !chars
                return ""
            text := Buffer(chars * 2), input.RawRead(text, chars * 2)
            return StrGet(text, chars, "UTF-16")
        }
    }
}
