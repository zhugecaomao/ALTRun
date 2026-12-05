;===============================================================================
; EnvironmentVariables.ahk - ALTRun's own environment variables (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The user's list (Preferences → Variables, ALTRun.json "EnvironmentVariables": [{Name, Value}]) is set in ALTRun's
; own process at start-up, as Total Commander does with %COMMANDER_PATH%. Every place that expands %variables% (custom command
; targets and arguments, app folders, file search folders, Quick Switch favorites, sync tasks) then knows them without code of its
; own, and the programs and scripts ALTRun starts inherit them. Windows' own environment variables are not changed (#829).
;
; Rules (Resolve):
;   - a name is letters, digits and _ and doesn't start with a digit (it is written %NAME%); case-insensitive, as in Windows
;   - a name that exists outside ALTRun (PATH, TEMP, OneDrive...) is skipped: it would change them for every program ALTRun starts
;   - a second item with the same name is skipped; so is an empty value
;   - values are expanded in list order: %Windows variables%, the items above, and a leading A_ScriptDir, A_Desktop...
;   - ALTRun restarts by starting itself, and the new process inherits these variables: Marker lists the names that were set,
;     so Apply removes them first (a deleted or renamed one would stay otherwise)
;
; Usage:
;   EnvironmentVariables.Apply(AppSettings.Data["EnvironmentVariables"])    at start-up, right after AppSettings.Load()
;   EnvironmentVariables.Problem(edited, items, original)                   the edit dialog's check: "" or what is wrong
;   EnvironmentVariables.StatusText(item, items)                            the Status column of Preferences
;===============================================================================

class EnvironmentVariables {
    static Marker := "ALTRUN_VARS"                                          ; the names set by ALTRun, separated by ;
    static NamePattern := "^[A-Za-z_][A-Za-z0-9_]*$"

    ; Sets the usable items of the list in this process, after removing those a previous ALTRun set. Returns Resolve's entries
    static Apply(items) {
        EnvironmentVariables.Clear()
        entries := EnvironmentVariables.Resolve(items), names := ""
        for entry in entries {
            if (entry.Reason != "") {
                Logger.Debug("EnvironmentVariables: " entry.Name " not set (" entry.Reason ")")
                continue
            }
            EnvSet(entry.Name, entry.Value)
            names .= (names = "" ? "" : ";") entry.Name
        }
        if (names != "")
            EnvSet(EnvironmentVariables.Marker, names)
        return entries
    }

    ; Removes the variables set by this ALTRun or by the one it was started from (Marker)
    static Clear() {
        for name in StrSplit(EnvGet(EnvironmentVariables.Marker), ";")
            if TextTools.Match(name, EnvironmentVariables.NamePattern)
                EnvSet(name)
        EnvSet(EnvironmentVariables.Marker)
    }

    ; Pure apart from reading the environment: items -> [{Item, Name, Value (expanded), Reason}], one per item in order.
    ; Reason: "" (set), "Name" (not a valid name), "Duplicate" (an item above has it), "Exists" (outside ALTRun), "Empty"
    static Resolve(items) {
        entries := [], own := Map(), own.CaseSense := false
        for item in (items is Array ? items : []) {
            name := Trim(item is Map && item.Has("Name") ? item["Name"] "" : "")
            value := Trim(item is Map && item.Has("Value") ? item["Value"] "" : "")
            reason := !TextTools.Match(name, EnvironmentVariables.NamePattern) ? "Name"
                    : own.Has(name) ? "Duplicate"
                    : EnvironmentVariables.IsOutside(name) ? "Exists"
                    : (value = "") ? "Empty" : ""
            entry := {Item: item, Name: name, Value: "", Reason: reason}
            if (reason = "")
                own[name] := entry.Value := EnvironmentVariables.Expand(value, own)
            entries.Push(entry)
        }
        return entries
    }

    ; A value -> what the variable holds: a leading A_ variable (A_ScriptDir\..\Tools), then %NAME% of own (Map name -> value,
    ; the items above), then the other %variables%; unknown ones stay as written
    static Expand(value, own := "") {
        value := Trim(value)
        if (InStr(value, "A_") = 1) {
            parts := StrSplit(value, "\", , 2)
            vars := Path._Vars()
            if vars.Has(parts[1])
                value := vars[parts[1]] (parts.Length > 1 ? "\" parts[2] : "")
        }
        if (own is Map && own.Count) {
            pos := 1
            while (pos := TextTools.Match(value, "%([A-Za-z_][A-Za-z0-9_]*)%", &m, pos)) {
                if own.Has(m[1]) {
                    value := SubStr(value, 1, pos - 1) own[m[1]] SubStr(value, pos + m.Len)
                    pos += StrLen(own[m[1]])
                } else
                    pos += m.Len
            }
        }
        return Path.ExpandEnv(value)
    }

    ; Whether name exists outside ALTRun: in this process, but not one ALTRun set
    static IsOutside(name) {
        if (EnvGet(name) = "")
            return false
        for own in StrSplit(EnvGet(EnvironmentVariables.Marker), ";")
            if (own = name)                                                 ; case-insensitive, as variable names
                return false
        return true
    }

    ; The edit dialog's check: edited among items (the list being edited; original = the item edited, "" for a new one). "" = fine
    static Problem(edited, items, original := "") {
        name := Trim(edited.Has("Name") ? edited["Name"] "" : "")
        if !TextTools.Match(name, EnvironmentVariables.NamePattern)
            return I18n.T("EnvVar.BadName")
        for other in (items is Array ? items : [])
            if (other is Map && !(IsObject(original) && ObjPtr(other) = ObjPtr(original)) && other.Has("Name") && Trim(other["Name"] "") = name)
                return I18n.T("EnvVar.Duplicate", name)
        if EnvironmentVariables.IsOutside(name)
            return I18n.T("EnvVar.Exists", name)
        return ""
    }

    ; The Status column: why item isn't set, or what it expands to when that differs from what is written ("" otherwise)
    static StatusText(item, items) {
        for entry in EnvironmentVariables.Resolve(items) {
            if !IsObject(entry.Item) || (ObjPtr(entry.Item) != ObjPtr(item))
                continue
            if (entry.Reason != "")
                return I18n.T("EnvVar.Status." entry.Reason)
            return (entry.Value != Trim(item["Value"] "")) ? entry.Value : ""
        }
        return ""
    }
}
