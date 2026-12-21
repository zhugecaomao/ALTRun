;===============================================================================
; RecentProvider.ahk - pinned, frequently and recently used items in the empty search box (AutoHotkey v2)
;-------------------------------------------------------------------------------
; As in Raycast / Alfred, they are listed when the search window is shown and nothing is typed yet:
;   1. pinned items (Window.ShowPinned): "Pin to empty search box" in the actions panel (→), stored in ALTRun.json (Features.Recent.Pinned),
;      so they go with the settings; reordered / removed in Preferences → Search Window → Edit... (PrefsPages.EditPinned)
;   2. frequently opened items (Window.ShowFrequent, at most FrequentCount, #670): opened at least FrequentMin times, the most often first
;      (ties: the more recent first); Count is kept with each recently opened item, so Clear... starts the counts again
;   3. recently opened items (Window.ShowRecent, at most RecentCount), stored in Data\Knowledge.json (Knowledge.Recent); Clear... in Preferences
; An item shows once: in the first of these lists it is in.
; Ctrl+Del: unpin / remove from the recently used.
; Only results that can be opened again are kept: files, folders, programs, URLs (path saved) and system commands (Id saved, shown with the name in the current language);
; clipboard history, calculation results, snippets, web searches, windows and others that depend on the input or the moment aren't.
;
; Settings (ALTRun.json): Features.Recent: Enabled (always on) / Pinned; Window: ShowPinned / ShowFrequent / FrequentCount / ShowRecent / RecentCount
;===============================================================================

class RecentProvider {
    static Id := "Recent"
    static Keep := 50                                                       ; at most this many entries kept in Knowledge.json
    static KeepFrequent := 20                                               ; the most often opened ones are never dropped for being old (_Trim)
    static FrequentMin := 2                                                 ; opened once may only have been a look: not "frequent" yet
    static Skip := Map("WebSearch", 1, "Windows", 1, "Clipboard", 1, "Calculator", 1, "Snippets", 1, "Help", 1, "Terminal", 1, "Menu", 1)

    static Init() {
    }

    static Search(query) {
        return []
    }

    ; Empty search box: pinned first, then the frequently used, then the recently used (each without the ones shown above)
    static EmptyResults() {
        options := AppSettings.Feature("Recent"), window := AppSettings.Window
        results := [], seen := Map()
        if window["ShowPinned"]
            for entry in options["Pinned"] {
                if IsObject(item := RecentProvider.ItemFor(entry, true))
                    results.Push(item), seen[entry["Uid"]] := true
            }
        add(entries, limit) {
            shown := 0
            for entry in entries {
                if (shown >= limit)
                    break
                if (!(entry is Map) || !entry.Has("Uid") || seen.Has(entry["Uid"]))
                    continue
                if IsObject(item := RecentProvider.ItemFor(entry, false))
                    results.Push(item), seen[entry["Uid"]] := true, shown += 1
            }
        }
        if (window["ShowFrequent"] && window["FrequentCount"] > 0)
            add(RecentProvider.ByCount(Knowledge.Recent), window["FrequentCount"])
        add(Knowledge.Recent, window["ShowRecent"] ? window["RecentCount"] : 0)
        return results
    }

    ; The entries opened at least FrequentMin times, the most often first; equal counts keep their order (the more recent first)
    static ByCount(entries, limit := 0) {
        ranked := []
        for entry in entries {
            if (!(entry is Map) || !entry.Has("Uid") || (count := RecentProvider.OpenCount(entry)) < RecentProvider.FrequentMin)
                continue
            index := ranked.Length + 1
            while (index > 1 && RecentProvider.OpenCount(ranked[index - 1]) < count)
                index -= 1
            ranked.InsertAt(index, entry)
        }
        if (limit > 0 && ranked.Length > limit)
            ranked.Length := limit
        return ranked
    }

    static OpenCount(entry) => (entry.Has("Count") && IsInteger(entry["Count"]) && entry["Count"] > 0) ? Integer(entry["Count"]) : 1

    ; Result -> the Map to save; "" for results that can't be opened again
    static Snapshot(item) {
        if (!IsObject(item) || item.Provider = "" || RecentProvider.Skip.Has(item.Provider) || !item.Valid)
            return ""
        if TextTools.Match(item.Uid, "^system:(.+)$", &m)
            return Map("System", m[1], "Title", item.Title, "Uid", item.Uid)
        if (TextTools.Match(item.Kind, "^(file|folder|url)$") && item.Arg != "" && !IsObject(item.OnRun)) {
            entry := Map("Title", item.Title, "Subtitle", item.Subtitle, "Kind", item.Kind, "Arg", item.Arg, "Arguments", item.Arguments
                       , "Icon", IsObject(item.Icon) ? "" : item.Icon, "Uid", (item.Uid != "") ? item.Uid : item.Kind ":" StrLower(item.Arg))
            if item.WindowArgs                                              ; {hwnd} / {pid} stay as they are, filled in each time it runs
                entry["WindowArgs"] := 1
            return entry
        }
        return ""
    }

    ; An item was opened (Enter / an action / the context menu in the search window)
    static Remember(item) {
        if !IsObject(entry := RecentProvider.Snapshot(item))
            return
        recent := Knowledge.Recent, count := 0
        for index, previous in recent {
            if (previous is Map && previous.Has("Uid") && previous["Uid"] = entry["Uid"]) {
                count := RecentProvider.OpenCount(previous)
                recent.RemoveAt(index)
                break
            }
        }
        entry["Count"] := count + 1
        recent.InsertAt(1, entry)
        RecentProvider._Trim(recent)
        Knowledge._SaveLater()
    }

    ; Past Keep entries the oldest go, except the KeepFrequent most often opened: an item used every week stays "frequent"
    ; however many other things were opened once since
    static _Trim(recent) {
        if (recent.Length <= RecentProvider.Keep)
            return
        kept := Map()
        for entry in RecentProvider.ByCount(recent, RecentProvider.KeepFrequent)
            kept[entry] := true
        index := recent.Length
        while (recent.Length > RecentProvider.Keep && index >= 1) {
            if !kept.Has(recent[index])
                recent.RemoveAt(index)
            index -= 1
        }
    }

    static IsPinned(item) {
        uid := IsObject(entry := RecentProvider.Snapshot(item)) ? entry["Uid"] : ""
        for pinned in AppSettings.Feature("Recent")["Pinned"]
            if (pinned is Map && pinned.Has("Uid") && pinned["Uid"] = uid)
                return true
        return false
    }

    static CanPin(item) => IsObject(RecentProvider.Snapshot(item))

    static Pin(item) {
        if (!IsObject(entry := RecentProvider.Snapshot(item)) || RecentProvider.IsPinned(item))
            return false
        for pinned in RecentProvider._PinnedLists()
            pinned.Push(A_Index = 1 ? entry : entry.Clone())
        App.Notify(I18n.T("Recent.PinnedHint", item.Title))
        return AppSettings.Save()
    }

    static Unpin(uid) {
        found := false
        for pinned in RecentProvider._PinnedLists() {
            for index, entry in pinned {
                if (entry is Map && entry.Has("Uid") && entry["Uid"] = uid) {
                    pinned.RemoveAt(index), found := true
                    break
                }
            }
        }
        return found ? AppSettings.Save() : false
    }

    ; The pinned lists a pin / unpin goes to: the settings, and while Preferences is open its copy too
    ; (OK there replaces all settings with that copy, which would otherwise undo the change)
    static _PinnedLists() {
        lists := [AppSettings.Feature("Recent")["Pinned"]]
        if (IsObject(PreferencesWindow.Gui) && IsObject(PreferencesWindow.Working))
            try {
                working := PreferencesWindow.Working["Features"]["Recent"]["Pinned"]
                if (working is Array && working != lists[1])
                    lists.Push(working)
            }
        return lists
    }

    ; Saved Map -> result; system commands are looked up by Id ("" if the command no longer exists)
    static ItemFor(entry, pinned) {
        if !(entry is Map) || !entry.Has("Uid")
            return ""
        extra := {Source: entry, Uid: entry["Uid"], Pinned: pinned}
        if entry.Has("System") {
            id := SystemProvider.Aliases.Get(entry["System"], entry["System"])   ; a removed command saved by an older version (ListProcesses -> TaskManager)
            for command in SystemProvider.Commands() {
                if (command["Id"] = id) {
                    extra.Icon := command["Icon"], extra.OnRun := SystemProvider._Runner(command["Id"])
                    return RecentProvider._Item(command["Title"], command["Subtitle"], extra, pinned)
                }
            }
            return ""
        }
        if !(entry.Has("Kind") && entry.Has("Arg"))
            return ""
        kind := entry["Kind"], icon := entry.Has("Icon") ? entry["Icon"] : ""
        if (icon = "")
            icon := (kind = "folder") ? IconCache.FolderIcon(entry["Arg"]) : (kind = "url") ? "url:" : Path.Resolve(entry["Arg"])
        extra.Kind := kind, extra.Arg := entry["Arg"], extra.Arguments := entry.Has("Arguments") ? entry["Arguments"] : "", extra.Icon := icon
        extra.WindowArgs := entry.Has("WindowArgs") && entry["WindowArgs"] ? true : false
        return RecentProvider._Item(entry["Title"], entry.Has("Subtitle") ? entry["Subtitle"] : "", extra, pinned)
    }

    static _Item(title, subtitle, extra, pinned) {
        item := ResultItem(title, subtitle)
        for name, value in extra.OwnProps()
            item.%name% := value
        item.Provider := RecentProvider.Id
        return item
    }

    static DeleteItem(item) {
        if item.Pinned
            return RecentProvider.Unpin(item.Uid)
        Knowledge.ReadUnread()
        for index, entry in Knowledge.Recent {
            if (entry is Map && entry.Has("Uid") && entry["Uid"] = item.Uid) {
                Knowledge.Recent.RemoveAt(index)
                Knowledge.Save()
                return true
            }
        }
        return false
    }

    ; Clear... next to "Show recently used items": forgets all the recently used items and how often they were opened, so the frequent ones go too
    ; (they are counted from this list; the pinned ones stay); returns how many there were
    static ClearRecent() {
        Knowledge.ReadUnread()
        count := Knowledge.Recent.Length
        if count {
            Knowledge.Recent.Length := 0
            Knowledge.Save()
        }
        return count
    }

    ; Clear... next to "Show frequently used items": every count starts again at 1, the recently used and pinned items stay; returns how many
    ; items were frequent. Count is set to 1, not removed: a recent item without one gets it from Picks when loading (Knowledge.Load)
    static ClearFrequent() {
        Knowledge.ReadUnread()
        count := RecentProvider.ByCount(Knowledge.Recent).Length
        if count {
            for entry in Knowledge.Recent
                if (entry is Map)
                    entry["Count"] := 1
            Knowledge.Save()
        }
        return count
    }

    static DeletePrompt(item) {
        return I18n.T(item.Pinned ? "Recent.ConfirmUnpin" : "Recent.ConfirmForget", item.Title)
    }
}
