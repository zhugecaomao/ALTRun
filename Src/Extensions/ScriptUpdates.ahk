;===============================================================================
; ScriptUpdates.ahk - newer versions of the script library's scripts in the Scripts folder (AutoHotkey v2)
;-------------------------------------------------------------------------------
; The website publishes scripts.json (site/scripts_manifest.py) with each library script's newest version, its SHA-256, where to
; download it (raw.githubusercontent.com at the commit the site was built from, then the CNB mirror) and the SHA-256 of every
; content it had before ("known"). With the automatic update check (UpdateChecker._Tick, and a manual check) ALTRun reads it too,
; only when the Scripts extension is on and its folder has a library script (one with @altrun.network, which every library
; script has had since that line was required; a user's own script doesn't name the hosts it connects to).
;
; A local script is matched by file name and then by its content, not by the version line, so a copy the user changed is never
; replaced:
;   SHA-256 = the newest         up to date
;   SHA-256 in "known"           an unchanged older copy: can be updated
;   neither                      changed by the user: only said (the search window row, Preferences → Scripts), never replaced
; A copy saved with the other line endings (git's autocrlf, an editor) counts as the same content. Nothing is offered when the
; local @altrun.version is the same or newer, when min_altrun is newer than this ALTRun, or for a version skipped (Update.json SkipScripts).
;
; Found updates show as one row in the empty search window and for "update" (SystemProvider): Enter updates (ScriptUpdates.Install),
; → opens the script library or skips these versions. An update that connects to hosts the old copy didn't asks first. Each script
; is downloaded next to itself (name.download), its SHA-256 checked against scripts.json, the old copy kept as name.bak, then
; replaced; a copy changed meanwhile isn't replaced. Preferences → Scripts shows the version and the update in the script's details.
;===============================================================================

class ScriptUpdates {
    static ManifestUrl := App.Website "scripts.json"
    static Sources := ["https://raw.githubusercontent.com/zhugecaomao/ALTRun/", "https://cnb.cool/altrun.ahk/ALTRun/-/git/raw/"]   ; the only addresses a script is downloaded from
    static TimeoutMs := 60000
    static Pending := []                                                    ; [{Script, Entry, Changed}] from the last check
    static HashFn := (path) => ScriptUpdates.Hashes(path)                   ; replaced in tests
    static AskFn := (text) => MsgBox(text, App.Name, "YesNo Icon? Default2")
    static NotifyFn := (text, ms) => App.Notify(text, ms)
    static ReportFn := (text) => MsgBox(text, App.Name, "Icon!")
    static _checking := false, _installing := false

    ; Reads scripts.json in the background when there is a library script to compare; errors only go to the log (the next check tries again)
    static CheckInBackground() {
        if (ScriptUpdates._checking || !IsObject(scripts := ScriptUpdates.LibraryScripts()))
            return false
        ScriptUpdates._checking := true
        HttpGet.Start(ScriptUpdates.ManifestUrl
            , (text) => (ScriptUpdates._checking := false, ScriptUpdates._Checked(ScriptUpdates.ParseManifest(text)))
            , (message) => (ScriptUpdates._checking := false, Logger.Warn("ScriptUpdates: " message)))
        return true
    }

    ; The Scripts extension's scripts when it is on and one of them is from the script library, else ""
    static LibraryScripts() {
        if !ProviderRegistry.IsEnabled(ScriptProvider)
            return ""
        ScriptProvider._RefreshIfChanged()
        for script in ScriptProvider.Scripts
            if script.Meta.Has("network")
                return ScriptProvider.Scripts
        return ""
    }

    static _Checked(manifest) {
        ScriptUpdates.Pending := ScriptUpdates.Find(ScriptProvider.Scripts, manifest, App.Version, UpdateChecker.LoadState()["SkipScripts"])
        text := ""
        for item in ScriptUpdates.Pending
            text .= (text = "" ? "" : ", ") item.Script.Name " " item.Entry.Version (item.Changed ? " (changed here)" : "")
        Logger.Debug("ScriptUpdates: " manifest.Count " library scripts" (text != "" ? "; newer: " text : ""))
    }

    ; scripts.json -> Map (file name, case-insensitive) -> {File, Title, Version, MinAltrun, Network, Sha256, Urls, Known (Map of SHA-256)}.
    ; An entry that isn't right (a name with a folder, a download address elsewhere) is left out
    static ParseManifest(text) {
        data := JSON.Parse(text)
        if !(data is Map) || !data.Has("format") || data["format"] != 1 || !data.Has("scripts") || !(data["scripts"] is Array)
            throw Error("scripts.json: not format 1")
        manifest := Map(), manifest.CaseSense := "Off"
        for each in data["scripts"] {
            if !IsObject(entry := ScriptUpdates._Entry(each))
                continue
            manifest[entry.File] := entry
        }
        return manifest
    }

    static _Entry(each) {
        static version := "^\d{4}\.\d{2}\.\d{2}(\.\d+)?$"
        get(key) => (each.Has(key) && (each[key] is String || each[key] is Number)) ? Trim(String(each[key])) : ""
        if !(each is Map)
            return ""
        name := get("file"), sha := StrLower(get("sha256")), minimum := get("min_altrun")
        if !TextTools.Match(name, 'i)^[^\\/:*?"<>|]+\.(ahk|ah2|ps1|bat|cmd|py)$') || InStr(name, "..") || !TextTools.Match(get("version"), version)
            || !TextTools.Match(sha, "^[0-9a-f]{64}$") || (minimum != "" && !TextTools.Match(minimum, version))
            return ""
        urls := []
        for key in ["url", "mirror"]
            if ScriptUpdates.IsSource(address := get(key))
                urls.Push(address)
        known := Map()
        if (each.Has("known") && each["known"] is Array)
            for hash in each["known"]
                if (hash is String && TextTools.Match(hash, "i)^[0-9a-f]{64}$"))
                    known[StrLower(hash)] := true
        return urls.Length ? {File: name, Title: get("title"), Version: get("version"), MinAltrun: minimum, Network: get("network"), Sha256: sha, Urls: urls, Known: known} : ""
    }

    ; An https address under one of Sources, with no tricks such as "..", spaces or quotes
    static IsSource(address) {
        if TextTools.Match(address, '\.\.|[\s"<>^|&\\]')
            return false
        for prefix in ScriptUpdates.Sources
            if (InStr(address, prefix, true) = 1)
                return true
        return false
    }

    ; The scripts with a newer version: [{Script, Entry, Changed}]. skip: Map file name -> skipped version. By file name: a library
    ; script moved into a subfolder (#975) is still the library's
    static Find(scripts, manifest, current, skip := "") {
        found := []
        for script in scripts {
            if !manifest.Has(name := ScriptUpdates.FileName(script))
                continue
            entry := manifest[name]
            installed := script.Meta.Has("version") ? Trim(script.Meta["version"]) : ""
            if (entry.MinAltrun != "" && UpdateChecker.Compare(entry.MinAltrun, current) > 0)
                || (installed != "" && UpdateChecker.Compare(entry.Version, installed) <= 0)
                || (skip is Map && skip.Has(name) && skip[name] = entry.Version)
                continue
            if ((kind := ScriptUpdates.Classify(script.Path, entry)) != "current")
                found.Push({Script: script, Entry: entry, Changed: kind = "changed"})
        }
        return found
    }

    ; "current" (the newest content), "old" (an earlier content of the library) or "changed" (neither: edited here); "" when unreadable
    static Classify(path, entry) {
        try hashes := ScriptUpdates.HashFn.Call(path)
        catch
            return ""
        for hash in hashes
            if (hash = entry.Sha256)
                return "current"
        for hash in hashes
            if entry.Known.Has(hash)
                return "old"
        return "changed"
    }

    ; The SHA-256 of the file as it is and with its other line endings (CRLF <-> LF), so a copy that git or an editor saved
    ; differently still counts as unchanged. Latin-1 (CP28591) maps each byte to one character and back
    static Hashes(path) {
        data := FileRead(path, "RAW")
        hashes := [UpdateChecker.Sha256Data(data, data.Size)]
        if !data.Size
            return hashes
        text := StrGet(data, -data.Size, "CP28591")                         ; negative: exactly this many, binary zeros included
        other := InStr(text, "`r`n") ? StrReplace(text, "`r`n", "`n") : StrReplace(text, "`n", "`r`n")
        if (other != text) {
            converted := Buffer(StrLen(other) + 1)
            StrPut(other, converted, StrLen(other), "CP28591")
            hashes.Push(UpdateChecker.Sha256Data(converted, StrLen(other)))
        }
        return hashes
    }

    static Updatable() {
        list := []
        for item in ScriptUpdates.Pending
            if !item.Changed
                list.Push(item)
        return list
    }

    static PendingFor(script) {
        for item in ScriptUpdates.Pending
            if (item.Script.Path = script.Path)
                return item
        return ""
    }

    ; The search window row: "Script Updates Available: Dark Mode, Translate"; "" with none (or the Scripts extension off)
    static PendingItem() {
        if (!ScriptUpdates.Pending.Length || !ProviderRegistry.IsEnabled(ScriptProvider))
            return ""
        names := ""
        for item in ScriptUpdates.Pending
            names .= (names = "" ? "" : ", ") ((item.Script.Title != "") ? item.Script.Title : item.Script.Name)
        updatable := ScriptUpdates.Updatable().Length, changed := ScriptUpdates.Pending.Length - updatable
        subtitle := !updatable ? I18n.T("ScriptUpdate.ItemChanged")
            : I18n.T("ScriptUpdate.ItemInstall") (changed ? "  ·  " I18n.T("ScriptUpdate.ItemSomeChanged", changed) : "")
        actions := [ResultItem(I18n.T("Prefs.ScriptLibrary"), "", {Icon: "url:", OnRun: (*) => ActionCatalog.OpenUrl(App.Website "#scripts")})
                  , ResultItem(I18n.T("ScriptUpdate.Skip"), I18n.T("Update.SkipHint"), {Icon: "res:imageres.dll,-5338", OnRun: (*) => ScriptUpdates.Skip()})]
        return ResultItem(I18n.T(ScriptUpdates.Pending.Length = 1 ? "ScriptUpdate.ItemTitle" : "ScriptUpdate.ItemTitles", names), subtitle
            , {Icon: ScriptProvider.HintIcon, OnRun: (*) => updatable ? ScriptUpdates.Install() : ActionCatalog.OpenUrl(App.Website "#scripts")
            , Actions: actions})
    }

    static FileName(script) => script.HasOwnProp("FileName") ? script.FileName : script.Name   ; Name: the path from the Scripts folder

    ; Skips the versions found (all, or the given items): not offered again until a newer one
    static Skip(items := "") {
        items := IsObject(items) ? items : ScriptUpdates.Pending.Clone()
        state := UpdateChecker.LoadState()
        for item in items
            state["SkipScripts"][ScriptUpdates.FileName(item.Script)] := item.Entry.Version
        UpdateChecker.SaveState(state)
        ScriptUpdates._Drop(items)
    }

    static _Drop(items) {
        left := []
        for pending in ScriptUpdates.Pending {
            keep := true
            for item in items
                keep := keep && !(item == pending)
            if keep
                left.Push(pending)
        }
        ScriptUpdates.Pending := left
    }

    ; New hosts the newer version connects to: those in its @altrun.network the old copy didn't name ("none" names none)
    static NewHosts(old, new) {
        hosts(text) => (Trim(text) = "none") ? [] : StrSplit(text, ",", " `t")
        had := Map(), had.CaseSense := "Off", added := []
        for host in hosts(old)
            had[host] := true
        for host in hosts(new)
            if (host != "" && !had.Has(host))
                added.Push(host)
        return added
    }

    ; Updates the unchanged copies (all of them, or the given items) one after another in the background; one that would connect
    ; to new hosts asks first. A notification or a dialog says what was done when all are done
    static Install(items := "") {
        if ScriptUpdates._installing
            return false
        queue := []
        for item in IsObject(items) ? items : ScriptUpdates.Updatable() {
            if item.Changed
                continue
            added := ScriptUpdates.NewHosts(item.Script.Meta.Has("network") ? item.Script.Meta["network"] : "", item.Entry.Network)
            if (added.Length && ScriptUpdates.AskFn.Call(I18n.T("ScriptUpdate.NewHosts", item.Script.Title, item.Entry.Version, PrefsListPages.JoinNames(added))) != "Yes")
                continue
            queue.Push(item)
        }
        if !queue.Length
            return false
        ScriptUpdates._installing := true
        ScriptUpdates._Next({Queue: queue, Done: [], Failed: []})
        return true
    }

    static _Next(job) {
        if !job.Queue.Length
            return ScriptUpdates._Finished(job)
        item := job.Queue.RemoveAt(1)
        ScriptUpdates._Download(job, item, 1)
    }

    static _Download(job, item, index) {
        temp := item.Script.Path ".download"
        HttpGet.Start(item.Entry.Urls[index], (file) => ScriptUpdates._Downloaded(job, item, index, file)
            , (message) => ScriptUpdates._Failed(job, item, index, message), ScriptUpdates.TimeoutMs, temp)
    }

    ; One address failed: the next (the mirror), else this script failed
    static _Failed(job, item, index, message) {
        try FileDelete(item.Script.Path ".download")
        if (index < item.Entry.Urls.Length) {
            Logger.Warn("ScriptUpdates: " item.Script.Name " from " UpdateChecker.Host(item.Entry.Urls[index]) " failed (" message "), trying " UpdateChecker.Host(item.Entry.Urls[index + 1]))
            return ScriptUpdates._Download(job, item, index + 1)
        }
        Logger.Error("ScriptUpdates: " item.Script.Name " " item.Entry.Version " - " message)
        job.Failed.Push([item, message])
        ScriptUpdates._Next(job)
    }

    static _Downloaded(job, item, index, file) {
        try {
            if ((actual := UpdateChecker.Sha256File(file)) != item.Entry.Sha256)
                throw Error("SHA256 does not match (expected " item.Entry.Sha256 ", got " actual ").")
            ScriptUpdates.Replace(file, item)
        } catch as e
            return ScriptUpdates._Failed(job, item, index, e.Message)
        Logger.Debug("ScriptUpdates: " item.Script.Name " updated to " item.Entry.Version " (" UpdateChecker.Host(item.Entry.Urls[index]) ")")
        job.Done.Push(item)
        ScriptUpdates._Next(job)
    }

    ; The downloaded file takes the script's place; the old copy is kept as name.bak (an older .bak is overwritten). A copy changed
    ; since the check (edited meanwhile) isn't replaced
    static Replace(file, item) {
        target := item.Script.Path
        if FileExist(target) && (ScriptUpdates.Classify(target, item.Entry) = "changed")
            throw Error(item.Script.Name " was changed since the check, so it was not replaced.")
        if FileExist(target)
            FileCopy(target, target ".bak", true)
        FileMove(file, target, true)
    }

    static _Finished(job) {
        ScriptUpdates._installing := false
        ScriptUpdates._Drop(job.Done)
        for pair in job.Failed
            ScriptUpdates._Drop([pair[1]])                                  ; offered again at the next check
        ScriptProvider.Load()
        try PrefsListPages._FillScripts()                                   ; Preferences → Scripts, when open: the new versions
        names := ""
        for item in job.Done
            names .= (names = "" ? "" : ", ") item.Script.Title " " item.Entry.Version
        if !job.Failed.Length
            return ScriptUpdates.NotifyFn.Call(I18n.T("ScriptUpdate.Done", names), 4000)
        failed := ""
        for pair in job.Failed
            failed .= "`n`n" pair[1].Script.Title ": " UpdateChecker.FailureText(pair[2])
        ScriptUpdates.ReportFn.Call(((names != "") ? I18n.T("ScriptUpdate.Done", names) "`n`n" : "") I18n.T("ScriptUpdate.Failed") failed)
    }
}
