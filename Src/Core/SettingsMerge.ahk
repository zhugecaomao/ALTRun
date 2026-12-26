;===============================================================================
; SettingsMerge.ahk - puts together two changed copies of the settings (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Preferences changes a copy of the settings while ALTRun goes on, and settings are also saved elsewhere meanwhile: a snippet, command or
; hotkey edited or deleted in the results, a favorite folder, a hidden program. OK used to replace all settings with that copy, so
; those changes were lost. Saving now compares both with the settings as they were when Preferences opened:
;   - changed in one of them only: that change
;   - the same setting changed in both: the one in Preferences
;   - lists: item by item (ItemName tells which are the same), so items added, changed and deleted on either side all count. The order is the
;     one in Preferences, items added elsewhere at the end
;
; Usage:
;   merged := SettingsMerge.Merge(opened, mine, theirs)       mine is changed and theirs may become part of the result: pass copies
;===============================================================================

class SettingsMerge {
    static Merge(opened, mine, theirs) {
        if SettingsMerge.Same(opened, theirs)
            return mine
        if SettingsMerge.Same(opened, mine)
            return theirs
        if (opened is Map && mine is Map && theirs is Map)
            return SettingsMerge._Maps(opened, mine, theirs)
        if (opened is Array && mine is Array && theirs is Array)
            return SettingsMerge._Lists(opened, mine, theirs)
        return mine
    }

    ; A number and its text are the same ("1" from an input box)
    static Same(a, b) {
        if !(IsObject(a) && IsObject(b))
            return !IsObject(a) && !IsObject(b) && a == b
        if (Type(a) != Type(b))
            return false
        if (a is Array) {
            if (a.Length != b.Length)
                return false
            for index, value in a
                if !SettingsMerge.Same(value, b[index])
                    return false
            return true
        }
        if (a.Count != b.Count)
            return false
        for key, value in a
            if !(b.Has(key) && SettingsMerge.Same(value, b[key]))
                return false
        return true
    }

    static _Maps(opened, mine, theirs) {
        for key, value in theirs {
            if (mine.Has(key) && opened.Has(key))
                mine[key] := SettingsMerge.Merge(opened[key], mine[key], value)
            else if !(mine.Has(key) || opened.Has(key))
                mine[key] := value
        }
        for key, value in opened
            if (!theirs.Has(key) && mine.Has(key) && SettingsMerge.Same(value, mine[key]))
                mine.Delete(key)
        return mine
    }

    static _Lists(opened, mine, theirs) {
        lists := [opened, mine, theirs], unclear := Map()                   ; names two items of a list have: their items count as the same only when all of it is
        for list in lists {
            seen := Map()
            for item in list {
                if ((name := SettingsMerge.ItemName(item)) != "" && seen.Has(name))
                    unclear[name] := true
                seen[name] := true
            }
        }
        for list in lists
            lists[A_Index] := SettingsMerge._Named(list, unclear)
        before := lists[1], here := lists[2], there := lists[3], merged := []
        for name in here.Names {
            if !(before.Items.Has(name) && SettingsMerge.Same(before.Items[name], here.Items[name]))
                merged.Push(here.Items[name])                               ; added or changed in Preferences
            else if there.Items.Has(name)
                merged.Push(there.Items[name])                              ; (else deleted elsewhere)
        }
        for name in there.Names
            if !(before.Items.Has(name) || here.Items.Has(name))
                merged.Push(there.Items[name])
        return merged
    }

    ; {Names (in order), Items: name -> item}
    static _Named(list, unclear) {
        names := [], items := Map()
        for item in list {
            name := SettingsMerge.ItemName(item)
            if (name = "" || unclear.Has(name))
                name := IsObject(item) ? JSON.Stringify(item) : "=" item
            times := 1, unique := name
            while items.Has(unique)
                unique := name "`n" (++times)
            names.Push(unique), items[unique] := item
        }
        return {Names: names, Items: items}
    }

    ; What stays the same in a list's item when it is edited; "" when nothing does
    static ItemName(item) {
        if !(item is Map)
            return ""
        for field in ["Id", "Uid", "Name"]
            if (item.Has(field) && !IsObject(item[field]) && item[field] != "")
                return field ": " item[field]
        if !(item.Has("Key") && item.Has("Action"))
            return ""
        text := ""                                                          ; a hotkey: what it does and where
        for field in ["Action", "SearchText", "WinTitle"]
            text .= (item.Has(field) && !IsObject(item[field]) ? item[field] : "") "`n"
        return "Hotkey: " text
    }
}
