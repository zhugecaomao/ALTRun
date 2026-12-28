;===============================================================================
; Knowledge.ahk - learned ranking + search history (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Like Alfred's Knowledge, it remembers "what was typed -> which result was chosen in the end":
;   - how often each result was chosen in total and when last (more used = higher; a choice counts half after 60 days, see Aged)
;   - which result an input (and its prefixes) chose (after choosing Notepad for "no", it comes first next time
;     for "no" or "not")
;   - recent search text as typed (any case), recalled with Ctrl+↑ / Ctrl+↓ and searched with "hs" (SearchHistoryProvider),
;     with the result each one ran last and how (Enter, Ctrl+Enter...), so running it again from "hs" does the same
; The data is in Data\Knowledge.json; deleting it only makes the ranking start learning again.
;
; Usage:
;   Knowledge.Load()                    at start-up
;   Knowledge.Record(queryText, uid, how, title)   after running a result (how: "" / ctrl / alt / shift / admin, as SearchWindow._Execute)
;   Knowledge.Boost(queryText, uid)     the bonus when ranking search results
;   Knowledge.History                   recent search text (newest first)
;   Knowledge.RemoveHistory(text)       Ctrl+Del on a search history row
;   Knowledge.LastRun(text)             how text was run last: Map(Uid, How, Title) or "" (running a search history row again)
;   Knowledge.RerunIndex(text, results) the result to run again for text: the one run last, else the one chosen most often
;   Knowledge.Reset()                   forgets everything ("Reset learned ranking" in Preferences)
;   Knowledge.ReadUnread()              before removing something: a file that couldn't be read at start-up is read now
;   Knowledge.Prune()                   before each save: forgets the results chosen longest ago past MaxPicks / MaxQueries
;
; The file has a "Version" (none = 1). Version 2 (settings version 7) keys custom commands, snippets and sync tasks by their Id and
; scripts by their file name; a version 1 file is backed up as Knowledge.v1.backup.json and converted when loaded (ConvertUids)
;===============================================================================

class Knowledge {
    static File        := AppSettings.DataDir "\Knowledge.json"
    static Picks       := Map()      ; uid -> Map("Count", n as of Last, "Last", "yyyyMMddHHmmss")
    static HalfLifeDays := 60
    static QueryPicks  := Map()      ; lower-case input -> Map(uid -> count)
    static History     := []
    static Recent      := []         ; recently opened items (newest first) with how often each was opened (Count), see RecentProvider
    static Runs        := Map()      ; lower-case search text in History -> Map("Uid", uid, "How", modifier, "Title", title): its last run
    static EverythingExe := ""       ; the program of the Everything last seen running, for "Search in Everything" when it isn't (#909)
    static MaxQueryLen := 20
    static MaxPicks    := 3000       ; past these the oldest are forgotten when saving (Prune), so the file and each save stay small
    static MaxQueries  := 5000
    static Version     := 2          ; the version this ALTRun writes (see the top); a newer file keeps its own
    static FileVersion := 2          ; the version of the file loaded
    static V1BackupFile => TextTools.Replace(Knowledge.File, "i)\.json$", ".v1.backup.json")   ; Knowledge.v1.backup.json next to it
    static _saveTimer  := "", _unread := false                              ; the file is there but couldn't be read: nothing is written over it until it was

    ; A file held by another program (a sync folder, antivirus software) is read again when saving; what this run learned meanwhile is added to it
    static Load() {
        Knowledge._Empty(), Knowledge._unread := false
        if !FileExist(Knowledge.File)
            return
        try text := SafeFile.ReadText(Knowledge.File, , 3)                  ; start-up doesn't wait longer: it is read again soon
        catch as e {
            Knowledge._unread := true
            Logger.Error("Knowledge: cannot read the learned ranking now (kept; read again before saving) - " e.Message)
            return Knowledge._SaveLater()
        }
        Knowledge._Read(text)
    }

    static _Empty() {
        Knowledge.Picks := Map(), Knowledge.QueryPicks := Map(), Knowledge.History := [], Knowledge.Recent := [], Knowledge.Runs := Map(), Knowledge.EverythingExe := ""
        Knowledge.FileVersion := Knowledge.Version
    }

    static Reset() {
        Knowledge._unread := false, everythingExe := Knowledge.EverythingExe
        Knowledge._Empty(), Knowledge.EverythingExe := everythingExe
        try FileDelete(Knowledge.File ".bad")
        Knowledge.Save()
    }

    ; false = the file still can't be read
    static ReadUnread() {
        if !Knowledge._unread
            return true
        if FileExist(Knowledge.File) {
            try text := SafeFile.ReadText(Knowledge.File, , 1)
            catch
                return false
            learned := {Picks: Knowledge.Picks, QueryPicks: Knowledge.QueryPicks, History: Knowledge.History, Recent: Knowledge.Recent, Runs: Knowledge.Runs, EverythingExe: Knowledge.EverythingExe}
            Knowledge._unread := false                                      ; before _Read: converting an old file saves it
            Knowledge._Empty(), Knowledge._Read(text), Knowledge._Add(learned)
            Logger.Debug("Knowledge: read now, with " learned.Picks.Count " results chosen meanwhile")
        }
        Knowledge._unread := false
        return true
    }

    ; Adds what was learned while the file couldn't be read: counts add up, its history and recent items come first
    static _Add(learned) {
        for uid, entry in learned.Picks
            Knowledge._AddPick(Knowledge.Picks, uid, entry)
        for queryText, chosen in learned.QueryPicks {
            if !Knowledge.QueryPicks.Has(queryText)
                Knowledge.QueryPicks[queryText] := Map()
            picks := Knowledge.QueryPicks[queryText]
            for uid, count in chosen
                picks[uid] := (picks.Has(uid) ? picks[uid] : 0) + count
        }
        Loop learned.History.Length
            Knowledge.AddHistory(learned.History[learned.History.Length - A_Index + 1])
        for text, last in learned.Runs
            Knowledge.Runs[text] := last
        Loop learned.Recent.Length {
            entry := learned.Recent[learned.Recent.Length - A_Index + 1]
            for index, previous in Knowledge.Recent {
                if (previous["Uid"] = entry["Uid"]) {
                    if (IsNumber(previous["Count"]))
                        entry["Count"] += previous["Count"]
                    Knowledge.Recent.RemoveAt(index)
                    break
                }
            }
            Knowledge.Recent.InsertAt(1, entry)
        }
        if (learned.EverythingExe != "")
            Knowledge.EverythingExe := learned.EverythingExe
    }

    static _AddPick(picks, uid, entry) {
        if !picks.Has(uid)
            return picks[uid] := entry.Clone()
        have := picks[uid]
        last := (Knowledge._Last(entry) > Knowledge._Last(have)) ? entry["Last"] : have.Get("Last", "")
        have["Count"] := Knowledge.Aged(have, last) + Knowledge.Aged(entry, last), have["Last"] := last
    }

    ; entry's count at a time: half for every HalfLifeDays since it was chosen last. Without that, what was used 100 times half a year ago
    ; stayed before a new project until that was chosen 54 times. As it is when the time isn't known
    static Aged(entry, at := A_Now) {
        try return entry["Count"] * 0.5 ** (Max(0, DateDiff(at, entry["Last"], "Seconds")) / 86400 / Knowledge.HalfLifeDays)
        return entry["Count"]
    }

    static _Read(text) {
        try {
            data := JSON.Parse(text)
            Knowledge.FileVersion := (data is Map && data.Has("Version") && IsInteger(data["Version"])) ? data["Version"] + 0 : 1
            Knowledge.Picks := Knowledge.ValidPicks(data.Has("Picks") ? data["Picks"] : "")
            Knowledge.QueryPicks := Knowledge.ValidQueryPicks(data.Has("QueryPicks") ? data["QueryPicks"] : "")
            if (data.Has("History") && data["History"] is Array)
                for text in data["History"]
                    if (!IsObject(text) && text != "")
                        Knowledge.History.Push(text)
            Knowledge.Runs := Knowledge.ValidRuns(data.Has("HistoryRuns") ? data["HistoryRuns"] : "")
            if (data.Has("EverythingExe") && !IsObject(data["EverythingExe"]))
                Knowledge.EverythingExe := data["EverythingExe"] ""
            if (data.Has("Recent") && data["Recent"] is Array)
                for entry in data["Recent"]
                    if (entry is Map && entry.Has("Uid")) {
                        if !entry.Has("Count")                              ; saved before the frequent items (#670), or by an older ALTRun: start from how often it was chosen
                            entry["Count"] := Knowledge.Picks.Has(entry["Uid"]) ? Max(1, Round(Knowledge.Picks[entry["Uid"]]["Count"])) : 1
                        Knowledge.Recent.Push(entry)
                    }
        } catch as e {
            Logger.Error("Knowledge: the file is damaged, kept as .bad - " e.Message)
            try FileCopy(Knowledge.File, Knowledge.File ".bad", true)
            return
        }
        if (Knowledge.FileVersion < 2) {
            try FileCopy(Knowledge.File, Knowledge.V1BackupFile)            ; an older backup is kept (the one from before the first conversion)
            Knowledge.ConvertUids(Knowledge.LegacyUids(AppSettings.Data))
            Knowledge.FileVersion := 2
            Knowledge.Save()
            Logger.Debug("Knowledge: converted to version 2")
        }
    }

    ; Uid before settings version 7 -> [the Uid now, ...], from the items in the settings data: several when commands are the same
    ; but for their name or keyword (the old Uid didn't tell them apart; each keeps what was learned)
    static LegacyUids(data) {
        result := Map()
        add(old, new) {
            if (old == new)
                return
            if !result.Has(old)
                result[old] := []
            result[old].Push(new)
        }
        for listName, kind in Map("CustomCommands", "custom", "Snippets", "snippet", "SyncTasks", "sync")
            if (data is Map && data.Has(listName) && data[listName] is Array)
                for item in data[listName]
                    if (item is Map && item.Has("Id") && AppSettings.IsId(item["Id"]))
                        add(Knowledge.LegacyUid(kind, item), kind ":" item["Id"])
        return result
    }

    ; The Uid of a custom command / snippet / sync task (kind "custom" / "snippet" / "sync") before settings version 7: custom commands by
    ; type | target | arguments, snippets by keyword | name, sync tasks by name. Also used for an item that has no Id yet (added since loading)
    static LegacyUid(kind, item) {
        field(key, fallback := "") => item.Has(key) ? item[key] : fallback
        switch kind {
            case "custom":  return "custom:" StrLower(field("Type", "File") "|" field("Target") "|" field("Arguments"))
            case "snippet": return "snippet:" StrLower(field("Keyword") "|" field("Name"))
            case "sync":    return "sync:" StrLower(Trim(field("Name")))
        }
        return ""
    }

    ; The Uids of an old Uid (LegacyUids); scripts: the full path becomes the file name; anything else stays as it is
    ; (applications, files, system commands; a deleted command's old Uid is forgotten by Prune in time)
    static NewUids(uid, uidMap) {
        if uidMap.Has(uid)
            return uidMap[uid]
        if TextTools.Match(uid, "^script:.*\\([^\\]+)$", &m)
            return ["script:" m[1]]
        return [uid]
    }

    ; Converts Picks, QueryPicks and Recent to the Uids of version 2 (Uids that become one are added up)
    static ConvertUids(uidMap) {
        picks := Map()
        for uid, entry in Knowledge.Picks {
            for newUid in Knowledge.NewUids(uid, uidMap)
                Knowledge._AddPick(picks, newUid, entry)
        }
        queryPicks := Map()
        for queryText, chosen in Knowledge.QueryPicks {
            converted := Map()
            for uid, count in chosen
                for newUid in Knowledge.NewUids(uid, uidMap)
                    converted[newUid] := (converted.Has(newUid) ? converted[newUid] : 0) + count
            queryPicks[queryText] := converted
        }
        for entry in Knowledge.Recent
            entry["Uid"] := Knowledge.NewUids(entry["Uid"], uidMap)[1]
        Knowledge.Picks := picks, Knowledge.QueryPicks := queryPicks
    }

    ; Only entries the ranking can use, from a file that may have been edited by hand or cut short: uid -> Map with a number Count
    ; (Boost would fail on every search otherwise); input -> Map(uid -> number)
    static ValidPicks(picks) {
        valid := Map()
        if (picks is Map)
            for uid, entry in picks
                if (entry is Map && entry.Has("Count") && IsNumber(entry["Count"]))
                    valid[uid] := entry
        return valid
    }
    static ValidQueryPicks(queryPicks) {
        valid := Map()
        if (queryPicks is Map)
            for queryText, picks in queryPicks {
                if !(picks is Map)
                    continue
                kept := Map()
                for uid, count in picks
                    if IsNumber(count)
                        kept[uid] := count
                if kept.Count
                    valid[queryText] := kept
            }
        return valid
    }

    ; text -> Map with Uid, How (one of the modifiers) and Title as text; anything else in a hand-edited file is dropped
    static ValidRuns(runs) {
        valid := Map()
        if (runs is Map)
            for text, entry in runs
                if (entry is Map && entry.Has("Uid") && entry.Has("How") && !IsObject(entry["Uid"]) && Knowledge.Hows.Has(entry["How"] ""))
                    valid[StrLower(text)] := Map("Uid", entry["Uid"] "", "How", entry["How"] "", "Title", entry.Has("Title") && !IsObject(entry["Title"]) ? entry["Title"] "" : "")
        return valid
    }
    static Hows := Map("", 1, "ctrl", 1, "alt", 1, "shift", 1, "admin", 1)

    ; -> whether it was saved
    static Save() {
        if !Knowledge.ReadUnread()                                          ; nothing is written over a file that still can't be read
            return false
        Knowledge.Prune()
        try {
            JSON.WriteFile(Knowledge.File, Map("Version", Max(Knowledge.Version, Knowledge.FileVersion), "Picks", Knowledge.Picks
                , "QueryPicks", Knowledge.QueryPicks, "History", Knowledge.History, "HistoryRuns", Knowledge.Runs, "Recent", Knowledge.Recent
                , "EverythingExe", Knowledge.EverythingExe))
            return true
        } catch as e {
            Logger.Error("Knowledge.Save: " e.Message)
            return false
        }
    }

    ; Past MaxPicks results, the ones chosen longest ago are forgotten, and what they were chosen for with them; past MaxQueries inputs,
    ; the ones whose results were chosen longest ago. Ties at the cut are kept, so a few more may stay
    static Prune() {
        if Knowledge.Runs.Count {                                           ; runs of searches no longer in the history
            kept := Map()
            for text in Knowledge.History
                kept[StrLower(text)] := true
            gone := []
            for text in Knowledge.Runs
                if !kept.Has(text)
                    gone.Push(text)
            for text in gone
                Knowledge.Runs.Delete(text)
        }
        if (Knowledge.Picks.Count > Knowledge.MaxPicks) {
            cutoff := Knowledge._Cutoff(Knowledge.Picks, Knowledge.MaxPicks, (entry) => Knowledge._Last(entry))
            gone := []
            for uid, entry in Knowledge.Picks
                if (Knowledge._Last(entry) < cutoff)
                    gone.Push(uid)
            for uid in gone
                Knowledge.Picks.Delete(uid)
            empty := []
            for queryText, picks in Knowledge.QueryPicks {
                if !(picks is Map) {
                    empty.Push(queryText)
                    continue
                }
                for uid in gone
                    if picks.Has(uid)
                        picks.Delete(uid)
                if !picks.Count
                    empty.Push(queryText)
            }
            for queryText in empty
                Knowledge.QueryPicks.Delete(queryText)
        }
        if (Knowledge.QueryPicks.Count > Knowledge.MaxQueries) {
            cutoff := Knowledge._Cutoff(Knowledge.QueryPicks, Knowledge.MaxQueries, (picks) => Knowledge._NewestPick(picks))
            gone := []
            for queryText, picks in Knowledge.QueryPicks
                if (Knowledge._NewestPick(picks) < cutoff)
                    gone.Push(queryText)
            for queryText in gone
                Knowledge.QueryPicks.Delete(queryText)
        }
    }

    ; The time (yyyyMMddHHmmss as a number, 0 = unknown) of the keep-th newest value in items; those older than it are dropped
    static _Cutoff(items, keep, timeOf) {
        times := ""
        for key, value in items
            times .= timeOf(value) "`n"
        return Number(StrSplit(Sort(RTrim(times, "`n"), "N R"), "`n")[keep])
    }
    static _Last(entry) => (entry is Map && entry.Has("Last") && IsNumber(entry["Last"])) ? Number(entry["Last"]) : 0
    static _NewestPick(picks) {
        newest := 0
        if (picks is Map)
            for uid in picks
                if (Knowledge.Picks.Has(uid) && (last := Knowledge._Last(Knowledge.Picks[uid])) > newest)
                    newest := last
        return newest
    }

    ; how: the modifier it ran with ("" Enter, ctrl, alt, shift, admin = Ctrl+Shift+Enter; "" also for an action from the actions
    ; panel, which can't be told apart later); title: the result's title, shown on its search history row
    static Record(queryText, uid, how := "", title := "") {
        Knowledge.AddHistory(Trim(queryText))                               ; as typed: Ctrl+↑ and "hs" bring back "tr Hello World", not "tr hello world"
        queryText := StrLower(Trim(queryText))
        if (queryText != "" && !Knowledge.IsHistorySearch(queryText))
            Knowledge.Runs[queryText] := Map("Uid", uid, "How", Knowledge.Hows.Has(how) ? how : "", "Title", title)
        if (uid = "")
            return Knowledge._SaveLater()

        entry := Knowledge.Picks.Has(uid) ? Knowledge.Picks[uid] : Map("Count", 0, "Last", "")
        entry["Count"] := Knowledge.Aged(entry) + 1                         ; aged first, or one choice would bring all of an old count back
        entry["Last"]  := A_Now
        Knowledge.Picks[uid] := entry

        if (queryText != "" && StrLen(queryText) <= Knowledge.MaxQueryLen) {
            picks := Knowledge.QueryPicks.Has(queryText) ? Knowledge.QueryPicks[queryText] : Map()
            picks[uid] := (picks.Has(uid) ? picks[uid] : 0) + 1
            Knowledge.QueryPicks[queryText] := picks
        }
        Knowledge._SaveLater()
    }

    ; The same text in another case counts as the same search (= ignores case): it moves to the top as typed this time. A search
    ; for the history itself ("hs py") isn't kept: running a row of it records the search it runs (SearchWindow.RerunSearch)
    static AddHistory(queryText) {
        if (queryText = "" || Knowledge.IsHistorySearch(queryText))
            return
        for index, previous in Knowledge.History {
            if (previous = queryText) {
                Knowledge.History.RemoveAt(index)
                break
            }
        }
        Knowledge.History.InsertAt(1, queryText)
        limit := AppSettings.Keyboard["HistorySize"]
        while (Knowledge.History.Length > limit)
            Knowledge.History.Pop()
    }

    ; "hs ..." with the feature on (off: "hs" may be one of the user's own keywords, kept as any search)
    static IsHistorySearch(text) {
        options := AppSettings.Feature("SearchHistory")
        return options["Enabled"] && SearchQuery(text).MatchKeyword([options["Keyword"]], &rest)
    }

    ; Ctrl+Del on a search history row; true = it was there (any case)
    static RemoveHistory(text) {
        Knowledge.ReadUnread()
        for index, previous in Knowledge.History
            if (previous = text) {
                Knowledge.History.RemoveAt(index)
                if Knowledge.Runs.Has(key := StrLower(previous))
                    Knowledge.Runs.Delete(key)
                Knowledge._SaveLater()
                return true
            }
        return false
    }

    ; How text was run last (Record): Map("Uid", ..., "How", ..., "Title", ...), or "" when not known (run before this was kept)
    static LastRun(text) {
        key := StrLower(Trim(text))
        return Knowledge.Runs.Has(key) ? Knowledge.Runs[key] : ""
    }

    ; The result a search history row runs: the one this text ran last (LastRun), else the one chosen most often for it
    ; (PickedIndex). expected: the Uid it looked for ("" = none known); when that one isn't among results (a filter script's
    ; live results still to come) the caller may wait for them
    static RerunIndex(text, results, &expected := "") {
        expected := ""
        if IsObject(last := Knowledge.LastRun(text)) && last["Uid"] != "" {
            expected := last["Uid"]
            for index, item in results
                if (item.Valid && item.Uid == expected)
                    return index
        }
        if (expected = "" && Knowledge.QueryPicks.Has(key := StrLower(Trim(text)))) {
            best := 0
            for uid, count in Knowledge.QueryPicks[key]
                if (count > best)
                    expected := uid, best := count
        }
        return Knowledge.PickedIndex(text, results)
    }

    ; Which of results to run when a search history row runs text again: the one chosen most often for exactly this text
    ; (QueryPicks), so the ranking of the moment (a new file, an app ranked higher since) doesn't change what it runs; else
    ; the first, as Enter would. Results without a Uid (web searches) and texts over MaxQueryLen aren't learned: the first, as Enter would
    static PickedIndex(text, results) {
        key := StrLower(Trim(text))
        if !Knowledge.QueryPicks.Has(key)
            return results.Length ? 1 : 0
        picks := Knowledge.QueryPicks[key], best := 0, bestCount := 0
        for index, item in results
            if (item.Valid && item.Uid != "" && picks.Has(item.Uid) && picks[item.Uid] > bestCount)
                best := index, bestCount := picks[item.Uid]
        return best ? best : (results.Length ? 1 : 0)
    }

    ; Ranking bonus: how often it is used (up to about +25) + used recently (+5) + chosen for this input and its prefixes (up to about +60)
    static Boost(queryText, uid) {
        if (uid = "" || !Knowledge.Picks.Has(uid))
            return 0
        entry := Knowledge.Picks[uid]
        boost := 8 * Ln(1 + Knowledge.Aged(entry))
        if (entry.Get("Last", "") != "")
            try boost += (DateDiff(A_Now, entry["Last"], "Days") <= 7) ? 5 : 0

        queryText := StrLower(Trim(queryText))
        len := Min(StrLen(queryText), Knowledge.MaxQueryLen)
        Loop len {
            prefix := SubStr(queryText, 1, len - A_Index + 1)
            if (Knowledge.QueryPicks.Has(prefix) && Knowledge.QueryPicks[prefix].Has(uid)) {
                exact := (A_Index = 1) ? 1.5 : 1                            ; an identical input weighs more
                boost += Min(25 * exact * Ln(1 + Knowledge.QueryPicks[prefix][uid]), 60)
                break
            }
        }
        return boost
    }

    ; The Everything seen running (FileSearchProvider.EverythingExe): saved only when it changed
    static RememberEverything(exe) {
        if (exe = "" || exe = Knowledge.EverythingExe)                      ; = ignores case, as Windows paths do
            return
        Knowledge.EverythingExe := exe
        Knowledge._SaveLater()
    }

    ; Writes once after several commands in a row; not while the search window is open (typing), so typing never stalls
    static _SaveLater() {
        if (Knowledge._saveTimer = "")
            Knowledge._saveTimer := Logger.Watch("save knowledge", () => Knowledge._SaveWhenIdle())
        SetTimer(Knowledge._saveTimer, -3000)
    }

    static _SaveWhenIdle() {
        if !BackgroundWork.CanRun()
            return SetTimer(Knowledge._saveTimer, -2000)
        if (retry := SaveRetry.After("Save.Learned", Knowledge.Save()))
            SetTimer(Knowledge._saveTimer, -retry)
    }
}
