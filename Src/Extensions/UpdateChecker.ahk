;===============================================================================
; UpdateChecker.ahk - checks GitHub (or its CNB mirror) for a new version, one-click update (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Versions are dates (2026.09.23), compared with the GitHub Release tag.
;
; Usage:
;   UpdateChecker.Schedule()           at start-up: automatic background checks, the first after 1 minute, then every 6 hours (see below)
;   UpdateChecker.Check()              manual check (tray menu / system command / Preferences), always reports a result
;   UpdateChecker.Check(true)          updates right away when there is a new version, without asking (command line -Update when starting ALTRun)
;   UpdateChecker.Check(false, true)   the test build instead (system command UpdateTest, -Update test): asks once, see "Test build" below
;   UpdateChecker.PendingItem()        a new version found in the background -> a result in the search window ("" if none)
;   UpdateChecker.CleanUp()            at start-up: deletes the old program and temporary files left by the last update
; Each check (not the test build's) also reads the script library's versions in the background (ScriptUpdates).
;
; Automatic checks (General.CheckForUpdates) don't pop up, as in Alfred. ALTRun often starts with Windows and keeps running,
; so it doesn't only check at start-up: 1 minute after start-up it checks if the last check is at least 1 hour old (so a version released the previous evening
; is found at each day's boot, and reloading after settings changes doesn't check again and again), then every hour it looks whether the last check is 6 hours old (the time is kept in
; Data\Update.json; a failed check retries the next hour). After a new version is found, the empty search box and a search for "update" show
; "New version available: ALTRun x": Enter installs it, → release notes / skip this version (skipped versions are kept in Update.json).
;
; One-click update ("Update now" when a new version is found):
;   1. download ALTRun_v<version>.zip from the Release in the background (HttpGet with follow: ALTRun keeps responding; a progress
;      window with Cancel; at most DownloadTimeoutMs for each address). First from the CNB mirror (cnb.cool, MirrorUrl: the same
;      tag and zip, uploaded by the Release workflow, packaging/Update-CnbRelease.ps1), which people in mainland China reach faster
;      than GitHub; it gets MirrorTimeoutMs, and anything going wrong there (an error, no answer, a zip that doesn't match GitHub's
;      SHA256) moves on to GitHub. The version and the SHA256 come from GitHub, or from CNB only when GitHub can't be
;      reached (FetchAsync, ParseMirror: then the zip and the page are CNB's alone). Then from GitHub's API (the asset's "url" with Accept:
;      application/octet-stream), then from the Release's download link: the link (github.com/.../releases/download/...) goes through
;      GitHub's web front end, which took 9 ~ 11 s to answer and sometimes gave up with 504 during GitHub's incidents of November 2026,
;      while the API answered in under half a second (and an API refusal, e.g. its hourly limit of 60 requests without an account, only
;      moves on to the link). When the link fails too for a network reason (e.g. only a proxy script lets it out), it downloads once
;      more with AutoHotkey's Download (WinINet, the system proxy as the update check uses it), which holds ALTRun until done.
;      Then verify the SHA256 GitHub gives
;   2. extract to a temporary folder next to the program (Update.tmp, deleted afterwards), copy the files other than the exe first (Resources\ etc.), then rename the running
;      ALTRun.exe to ALTRun.exe.old (a running exe can't be overwritten but can be renamed) and copy the new exe;
;      overwritten files are backed up first, and any failing step restores everything. Data\ (with ALTRun.json) and Themes\ aren't in the zip and stay untouched
;   3. start the new version (-Updated), which deletes ALTRun.exe.old at start-up, or later (every hour) while something still runs from it: a pinned
;      picture is a program of its own that stays on the screen. With that one still there the next update takes .old2, .old3...
; Installed with Scoop / winget: show the matching upgrade command (Enter in the search window copies it); running the source: suggest
; git pull or downloading the new version; when the program folder isn't writable or the Release has no SHA256, open the download page.
;
; Test build: the pre-release "test-latest" holds the newest build from main (packaging/Update-TestRelease.ps1), for someone asked
; to try a fix. Only on request (search "update test", or ALTRun.exe -Update test), once: no setting, no background check, nothing in
; Update.json; its version is in the zip's name (the tag isn't a version), and an older or the same build isn't installed (no
; downgrade). It is installed the same way, SHA256 included; with Scoop / winget or running the source it opens its download page.
; Its version (2026.12.02.2) is older than the next release (a later date), which the usual check then offers.
; A manual check (the tray, Preferences, "update", "update test") asks GitHub with a query that differs each time. GitHub's answer can
; still lag a new build by about a minute (maintainer 12-18: the old test build 55 s after the new zip was up, the new one 6 s later;
; GitHub sends Cache-Control: max-age=60); a check a minute or two later finds it. Asking the CNB mirror as well (#966) made every
; manual check that found nothing newer noticeably slower, so it was taken out again
;===============================================================================

class UpdateChecker {
    static ApiUrl      := "https://api.github.com/repos/zhugecaomao/ALTRun/releases/latest"
    static TestApiUrl  := "https://api.github.com/repos/zhugecaomao/ALTRun/releases/tags/test-latest"
    static ReleasePage := "https://github.com/zhugecaomao/ALTRun/releases"
    static AssetApiUrl := "https://api.github.com/repos/zhugecaomao/ALTRun/releases/assets/"   ; + the asset's number
    static RepoUrl     := "https://github.com/zhugecaomao/ALTRun/"
    static MirrorUrl   := "https://cnb.cool/altrun.ahk/ALTRun/-/releases/download/"   ; + tag "/" zip name; CNB's API needs an account, this link doesn't
    ; When GitHub can't be reached: the version, zip name and SHA256 from CNB (release.json next to the zip, see ParseMirror), its page
    static MirrorInfoUrl     := "https://cnb.cool/altrun.ahk/ALTRun/-/releases/latest/download/release.json"
    static MirrorTestInfoUrl := "https://cnb.cool/altrun.ahk/ALTRun/-/releases/download/test-latest/release.json"
    static MirrorPage        := "https://cnb.cool/altrun.ahk/ALTRun/-/releases/tag/"   ; + tag
    ; The download is kept, verified, extracted and copied from here: next to the program, not in %TEMP%, where any program with normal rights
    ; could swap the files between the SHA256 check and the copy (a privilege gain when ALTRun runs as administrator from a protected folder).
    ; One-click updates need the program folder writable anyway (CanInstall)
    static TempDir     := A_ScriptDir "\Update.tmp"
    static OldTempDir  := A_Temp "\ALTRun-update"                         ; where versions up to 2026.11.11 kept it, deleted by CleanUp
    static OldSuffix   := ".old"
    static PackageExe  := "ALTRun.exe"                                     ; the program name in the zip (the local exe may have been renamed)
    ; files older versions shipped that the new one no longer needs, deleted on update (other files in Resources\ may be the user's, left alone)
    static ObsoleteFiles := ["Resources\DOSBox.exe", "Resources\SDL.dll", "Resources\SDL_net.dll",
                             "Resources\SPF2M.exe", "Resources\Run.bat"]
    static UpgradeCommands := Map("scoop", "scoop update altrun", "winget", "winget upgrade zhugecaomao.ALTRun")
    static StateFile   := AppSettings.DataDir "\Update.json"                    ; {LastCheck, Skip}
    static CheckHours  := 6                                                 ; while running: check when the last check is this many hours old
    static StartupHours := 1                                                ; at start-up: check when the last check is this many hours old
    static Pending     := ""                                                ; a new version found in the background (the result of ParseRelease + Mode)
    static DownloadTimeoutMs := 5 * 60 * 1000                               ; the zip is about 1.3 MB: minutes only on a very slow network
    static MirrorTimeoutMs := 60 * 1000                                     ; the mirror is tried first: a stuck one mustn't hold the update for minutes
    static _timer      := "", _checking := false, _installing := ""

    ; Downloads the release info in the background (ALTRun doesn't hang) and reports when done; clicking again during a check doesn't start another
    ; test: the test build (TestApiUrl) instead of the latest release
    static Check(install := false, test := false) {
        if UpdateChecker._checking
            return
        UpdateChecker._checking := true
        ScriptUpdates.CheckInBackground()                                   ; quietly: newer library scripts show in the search window; "update test" too (12-18: a tester only ran that one, and never saw a script update)
        UpdateChecker.FetchAsync((release) => (UpdateChecker._checking := false, UpdateChecker._Checked(release, install, test))
            , (message) => (UpdateChecker._checking := false, UpdateChecker._CheckFailed(message)), test, true)
    }

    static _CheckFailed(message) {
        Logger.Error("UpdateChecker: " message)
        UpdateChecker.sayFn.Call(I18n.T("Update.Failed"), UpdateChecker.FailureText(message), "Warning")
    }

    static sayFn := (heading, text, icon := "Info", yesNo := false) => UpdateChecker._Say(heading, text, icon, yesNo)   ; replaced in the tests
    static _Say(heading, text, icon, yesNo) {
        pressed := HeadingDialog.Show(App.Name, heading, text, yesNo ? [I18n.T("Dialog.Yes"), I18n.T("Dialog.No")] : [I18n.T("Prefs.OK")], icon, ThemeManager.FontName())
        return !yesNo ? "OK" : (pressed = 1) ? "Yes" : "No"
    }

    ; What went wrong, in words people understand, with the raw error as the last line (for bug reports):
    ;   HTTP 403 / 429 = GitHub's hourly limit for requests without an account, counted per IP address, so on a shared
    ;   network (company, ISP NAT) other programs can use it up
    static FailureText(message) {
        static kinds := [["i)^HTTP (403|429)\b|rate limit", "Update.RateLimited"]
                       , ["i)^(Network error|Timed out)", "Update.Offline"]
                       , ["i)^HTTP 5\d\d\b", "Update.ServerError"]
                       , ["i)^HTTP 4\d\d\b|has no zip", "Update.NotFound"]
                       , ["i)SHA256 does not match", "Update.Corrupt"]
                       , ["i)extract|missing from the update package", "Update.BadPackage"]
                       , ["i)tag_name|JSON", "Update.BadResponse"]]
        reason := I18n.T("Update.Unknown")
        for kind in kinds
            if TextTools.Match(message, kind[1]) {
                reason := I18n.T(kind[2])
                break
            }
        return reason "`n`n" I18n.T("Update.Detail", message)
    }

    ; test: the test build, asked for once: it doesn't count as an update check and doesn't stay in the search window
    static _Checked(release, install, test := false) {
        Logger.Debug("UpdateChecker: " (test ? "test build " : "latest ") release.Version " (from " release.Via "), this version " App.Version)
        if !test {
            state := UpdateChecker.LoadState()
            state["LastCheck"] := A_Now
            UpdateChecker.SaveState(state)
        }
        if (UpdateChecker.Compare(release.Version, App.Version) <= 0) {
            if test
                return UpdateChecker.sayFn.Call(I18n.T("Update.NoTestBuildTitle"), I18n.T("Update.NoTestBuild", release.Version, App.Version))
            UpdateChecker.Pending := ""
            UpdateChecker.sayFn.Call(I18n.T("Update.LatestTitle"), I18n.T("Update.Latest", App.Version))
            return
        }
        if test
            UpdateChecker.SetMode(release)
        else
            UpdateChecker.SetPending(release)                               ; with "Later" the result stays in the search window
        if (release.Mode = "install") {
            choice := install ? "Install" : UpdateChecker._Ask(release, test)
            if (choice = "Install")
                UpdateChecker.Install(release)
            else if (choice = "Notes")
                ActionCatalog.OpenUrl(release.Page)
            return
        }
        switch test ? "test" : release.Mode {
            case "test":   text := I18n.T("Update.TestAvailable", release.Version, App.Version)   ; Scoop / winget, the source, a folder it can't write to
            case "source": text := I18n.T("Update.AvailableSource", release.Version)
            case "page":   text := I18n.T("Update.Available", release.Version)
            default:       text := I18n.T("Update.AvailableVia", release.Version, UpdateChecker.UpgradeCommands[release.Mode])
        }
        if (UpdateChecker.sayFn.Call(I18n.T(test ? "Update.TestDialogTitle" : "Update.DialogTitle"), text, "Info", true) = "Yes")
            ActionCatalog.OpenUrl(release.Page)
    }

    ;---------------------------------------------------------------------------
    ; Automatic background checks + the update notice in the search window
    ;---------------------------------------------------------------------------
    ; Called at start-up: the network may not be up yet at boot, so the first check is after 1 minute
    static Schedule() {
        UpdateChecker._timer := () => UpdateChecker._Tick()
        WinTimer.Set(() => UpdateChecker._Tick(UpdateChecker.StartupHours), -60000)
    }

    static _Tick(hours := "") {
        if UpdateChecker.IsDue(UpdateChecker.LoadState()["LastCheck"], A_Now, hours) {
            UpdateChecker.CheckInBackground()
            ScriptUpdates.CheckInBackground()                               ; the script library's newer versions, with the same check
        }
        WinTimer.Set(UpdateChecker._timer, -3600000)
    }

    ; Whether the last check (yyyyMMddHHmmss) is at least hours old (default CheckHours); also checks when never checked or the time is invalid (system clock changed)
    static IsDue(lastCheck, now, hours := "") {
        if (hours = "")
            hours := UpdateChecker.CheckHours
        if (lastCheck = "")
            return true
        try {
            elapsed := DateDiff(now, lastCheck, "Hours")
            return elapsed >= hours || elapsed < 0
        }
        return true
    }

    ; Silent check: errors only go to the log (the time isn't recorded, so it retries next hour); a new version (not a skipped one) goes into Pending
    static CheckInBackground() {
        UpdateChecker.FetchAsync((release) => UpdateChecker._CheckedInBackground(release), (message) => Logger.Error("UpdateChecker: " message))
    }

    static _CheckedInBackground(release) {
        state := UpdateChecker.LoadState()
        state["LastCheck"] := A_Now
        UpdateChecker.SaveState(state)
        if UpdateChecker.IsWanted(release.Version, App.Version, state["Skip"])
            UpdateChecker.SetPending(release)
        else
            UpdateChecker.Pending := ""
        Logger.Debug("UpdateChecker: latest " release.Version (IsObject(UpdateChecker.Pending) ? " (update available)" : ""))
    }

    static IsWanted(version, current, skip) {
        return UpdateChecker.Compare(version, current) > 0 && version != skip
    }

    ; Notes the new version and decides how to update (Mode): "scoop" / "winget" / "source" (running the source) / "install" (one-click update) / "page" (open the download page)
    static SetPending(release) {
        UpdateChecker.Pending := UpdateChecker.SetMode(release)
    }

    static SetMode(release) {
        manager := UpdateChecker.InstalledBy(A_ScriptDir)
        release.Mode := (manager != "") ? manager : !A_IsCompiled ? "source" : UpdateChecker.CanInstall(release) ? "install" : "page"
        return release
    }

    ; The "New version available: ALTRun x" result in the search window (empty search box, or shown by SystemProvider when searching "update"); "" without a new version
    static PendingItem() {
        release := UpdateChecker.Pending
        if !IsObject(release)
            return ""
        switch release.Mode {
            case "install": subtitle := I18n.T("Update.ItemInstall", App.Version)
            case "source" : subtitle := I18n.T("Update.ItemSource")
            case "page"   : subtitle := I18n.T("Update.ItemPage", App.Version)
            default       : subtitle := I18n.T("Update.ItemVia", UpdateChecker.UpgradeCommands[release.Mode])
        }
        actions := [ResultItem(I18n.T("Update.ReleaseNotes"), "", {Icon: "url:", OnRun: (*) => ActionCatalog.OpenUrl(release.Page)})
                  , ResultItem(I18n.T("Update.Skip"), I18n.T("Update.SkipHint"), {Icon: "res:imageres.dll,-5338", OnRun: (*) => UpdateChecker.SkipVersion(release.Version)})]
        icon := FileExist(App.IconFile) ? App.IconFile : A_ScriptFullPath
        return ResultItem(I18n.T("Update.ItemTitle", release.Version), subtitle
            , {Icon: icon, OnRun: (*) => UpdateChecker.RunPending(), Actions: actions})
    }

    ; Enter in the search window: one-click update / open the download page / copy the package manager's upgrade command
    static RunPending() {
        release := UpdateChecker.Pending
        if !IsObject(release)
            return
        switch release.Mode {
            case "install"       : UpdateChecker.Install(release)
            case "source", "page": ActionCatalog.OpenUrl(release.Page)
            default:
                command := UpdateChecker.UpgradeCommands[release.Mode]
                if ActionCatalog.SetClipboard(command)
                    App.Notify(I18n.T("Update.CommandCopied", command), 4000)
        }
    }

    static SkipVersion(version) {
        state := UpdateChecker.LoadState()
        state["Skip"] := version
        UpdateChecker.SaveState(state)
        UpdateChecker.Pending := ""
        App.Notify(I18n.T("Update.Skipped", version), 3000)
    }

    ; {LastCheck, Skip, SkipScripts: Map of a library script's file name -> its skipped version (ScriptUpdates)}
    static LoadState() {
        skipScripts := Map(), skipScripts.CaseSense := "Off"
        state := Map("LastCheck", "", "Skip", "", "SkipScripts", skipScripts)
        if !FileExist(UpdateChecker.StateFile)
            return state
        try {
            data := JSON.Parse(FileRead(UpdateChecker.StateFile, "UTF-8"))
            for key in ["LastCheck", "Skip"]
                if (data is Map && data.Has(key))
                    state[key] := String(data[key])
            if (data is Map && data.Has("SkipScripts") && data["SkipScripts"] is Map)
                for name, version in data["SkipScripts"]
                    if (version is String)
                        skipScripts[name] := version
        } catch as e
            Logger.Warn("UpdateChecker.LoadState: " e.Message " (checking again and forgetting a skipped version)")
        return state
    }

    static SaveState(state) {
        try {
            JSON.WriteFile(UpdateChecker.StateFile, state)
        } catch as e {
            Logger.Error("UpdateChecker.SaveState: " e.Message)
        }
    }

    ;---------------------------------------------------------------------------
    ; GitHub Release
    ;---------------------------------------------------------------------------
    ; Downloads the latest release info (test: the test build's) in the background: done(release) (the result of ParseRelease), fail(message) on errors
    ; When GitHub fails in any way (no connection, a time-out, its hourly limit, an answer that isn't a release: GitHub may be out of
    ; reach in mainland China), the CNB mirror's release.json is read instead (ParseMirror); fail then gets both errors.
    ; Returns GitHub's request (for HttpGet.Cancel)
    ; fresh: a query that differs each time (?t=...), so no cache on the way can answer with an old copy (manual checks)
    static FetchAsync(done, fail, test := false, fresh := false) {
        fromMirror(message) {
            Logger.Warn("UpdateChecker: GitHub failed (" message "), asking the CNB mirror")
            ; follow: the link redirects to CNB's download server, another host
            HttpGet.Start(test ? UpdateChecker.MirrorTestInfoUrl : UpdateChecker.MirrorInfoUrl, (text) => done.Call(UpdateChecker.ParseMirror(text))
                , (mirrorMessage) => fail.Call(message " | CNB: " mirrorMessage), , , true)
        }
        address := (test ? UpdateChecker.TestApiUrl : UpdateChecker.ApiUrl) (fresh ? "?t=" A_NowUTC A_MSec : "")
        return HttpGet.Start(address, (text) => done.Call(UpdateChecker.ParseRelease(text)), fromMirror)
    }

    ; The CNB mirror's release.json (written by packaging/Update-CnbRelease.ps1 next to the zip: {tag, version, zip, sha256}) -> the same
    ; object as ParseRelease, with the zip and the page on CNB and no GitHub address. Without GitHub the SHA256 comes from CNB too: it catches
    ; a broken download, as GitHub's does. Addresses are built from fixed prefixes and the checked tag and zip name, never taken from the file
    static ParseMirror(text) {
        data := JSON.Parse(text)
        get := (key) => (data is Map && data.Has(key) && data[key] is String) ? data[key] : ""
        tag := get("tag"), zip := get("zip"), sha := StrLower(get("sha256"))
        if !TextTools.Match(zip, "i)^ALTRun_v(\d+(?:\.\d+)*)\.zip$", &name) || !TextTools.Match(tag, "^[0-9A-Za-z][0-9A-Za-z._-]*$") || InStr(tag, "..")
            throw Error("The CNB mirror's release.json has no zip.")
        return {Version: name[1], Page: UpdateChecker.MirrorPage tag, ZipUrl: UpdateChecker.MirrorUrl tag "/" zip, AssetUrl: "", MirrorUrl: ""
              , Sha256: TextTools.Match(sha, "^[0-9a-f]{64}$") ? sha : "", Via: "CNB"}
    }

    ; GitHub API releases/latest (or tags/test-latest) -> {Version, Page, ZipUrl, AssetUrl, MirrorUrl, Sha256, Via} ("" without zip / SHA256); AssetUrl:
    ; the zip in GitHub's API; MirrorUrl: the same tag and zip on CNB. A tag that isn't a version (test-latest) takes the version from the
    ; zip's name (ALTRun_v2026.12.02.2.zip). With more than one zip the newest is taken: a new test build is uploaded before the old zip is
    ; deleted (packaging/Update-TestRelease.ps1), and the first one listed then was the old one (maintainer 12-18: "update test" found
    ; nothing, and the new build when asked again at once)
    static ParseRelease(text) {
        data := JSON.Parse(text)
        if !(data is Map) || !data.Has("tag_name") || data["tag_name"] = ""
            throw Error("Cannot find 'tag_name' in the GitHub response.")
        tag := Trim(data["tag_name"], "vV ")
        release := {Version: tag, Page: UpdateChecker.ReleasePage, ZipUrl: "", AssetUrl: "", MirrorUrl: "", Sha256: "", Via: "GitHub"}
        ; The page is opened with Run and the zip is downloaded: only addresses in this repository are used, whatever
        ; else the response says (the SHA256 comes from the same response, so it only catches a broken download)
        if data.Has("html_url") && UpdateChecker.InRepo(data["html_url"])
            release.Page := data["html_url"]
        newest := "", newestVersion := ""
        if data.Has("assets") && data["assets"] is Array {
            for asset in data["assets"] {
                if !(asset is Map) || !asset.Has("name") || !TextTools.Match(asset["name"], "i)^ALTRun_v?(\d+(?:\.\d+)*)\.zip$", &name)
                    continue
                if (newest = "" || UpdateChecker.Compare(name[1], newestVersion) > 0)
                    newest := asset, newestVersion := name[1]
            }
        }
        if (newest != "") {
            asset := newest
            if !TextTools.Match(tag, "^\d+(\.\d+)*$")
                release.Version := newestVersion
            release.ZipUrl := (asset.Has("browser_download_url") && UpdateChecker.InRepo(asset["browser_download_url"], "releases/download/"))
                ? asset["browser_download_url"] : ""
            if asset.Has("url") && (asset["url"] is String) && TextTools.Match(asset["url"], "^\Q" UpdateChecker.AssetApiUrl "\E\d+$")
                release.AssetUrl := asset["url"]
            if asset.Has("digest") && TextTools.Match(asset["digest"], "i)^sha256:([0-9a-f]{64})$", &m)
                release.Sha256 := StrLower(m[1])
            ; built from the fixed address, the tag and the zip's name (both checked), never from an address in the response
            if TextTools.Match(data["tag_name"], "^[0-9A-Za-z][0-9A-Za-z._-]*$") && !InStr(data["tag_name"], "..")
                release.MirrorUrl := UpdateChecker.MirrorUrl data["tag_name"] "/" asset["name"]
        }
        if !TextTools.Match(release.Version, "^\d+(\.\d+)*$")
            throw Error("The release '" data["tag_name"] "' has no zip.")
        return release
    }

    ; An https address in this repository (under sub, e.g. "releases/download/"), with no tricks such as "..", spaces or quotes
    static InRepo(address, sub := "") {
        return (address is String) && InStr(address, UpdateChecker.RepoUrl sub, true) = 1 && !TextTools.Match(address, '\.\.|[\s"<>^|&]')
    }

    ; Whether it can update itself: a compiled exe, a Release with zip and SHA256, and a writable program folder
    static CanInstall(release) {
        return A_IsCompiled && release.ZipUrl != "" && release.Sha256 != "" && UpdateChecker.IsWritable(A_ScriptDir)
    }

    static IsWritable(dir) => Path.IsWritable(dir)

    ; Installed with a package manager: suggest upgrading with it (replacing files itself would leave the package manager's records wrong):
    ;   Scoop   ...\scoop\apps\altrun\current (or a version folder)
    ;   winget  %LOCALAPPDATA%\Microsoft\WinGet\Packages\zhugecaomao.ALTRun_...
    static InstalledBy(dir) {
        if TextTools.Match(dir, "i)\\apps\\altrun\\[^\\]+$")
            return "scoop"
        if TextTools.Match(dir, "i)\\WinGet\\Packages\\zhugecaomao\.ALTRun")
            return "winget"
        return ""
    }

    ; Download (in the background) -> verify SHA256 -> extract -> replace -> start the new version; on errors offer to open the download
    ; page. While it downloads, ALTRun keeps responding and the progress window's Cancel (or Esc) stops it; asking again while it
    ; downloads shows that window instead of starting a second download
    static Install(release) {
        if IsObject(UpdateChecker._installing) {
            try WinActivate("ahk_id " UpdateChecker._installing.Progress.Hwnd)
            return
        }
        progress := UpdateChecker._Progress(I18n.T("Update.Downloading", release.Version), () => UpdateChecker.CancelInstall())
        job := {Release: release, Progress: progress, Request: "", Child: "", Sources: UpdateChecker.DownloadSources(release), Source: 0, Started: A_TickCount, Via: ""}
        UpdateChecker._installing := job
        try {
            dir := UpdateChecker.TempDir
            try DirDelete(dir, true)
            DirCreate(dir)
            zip := dir "\ALTRun_v" release.Version ".zip"
        } catch as e
            return UpdateChecker._InstallFailed(job, e.Message)
        UpdateChecker._StartDownload(job, zip, 1)
    }

    ; Where the zip is downloaded from, in order: [{Url, Headers, Mirror}...]: the CNB mirror, GitHub's API, the link. GitHub's API needs
    ; a User-Agent and, for the file itself rather than its description, Accept: application/octet-stream; it then redirects to the
    ; same download server as the link
    static DownloadSources(release) {
        sources := []
        if (release.HasOwnProp("MirrorUrl") && release.MirrorUrl != "")
            sources.Push({Url: release.MirrorUrl, Headers: "", Mirror: true})
        if (release.HasOwnProp("AssetUrl") && release.AssetUrl != "")
            sources.Push({Url: release.AssetUrl, Headers: Map("Accept", "application/octet-stream", "User-Agent", App.Name "/" App.Version), Mirror: false})
        sources.Push({Url: release.ZipUrl, Headers: "", Mirror: false})
        return sources
    }

    static _StartDownload(job, zip, index) {
        source := job.Sources[index]
        job.Source := index, job.Via := UpdateChecker.Host(source.Url)
        job.Request := HttpGet.Start(source.Url, (file) => UpdateChecker._Downloaded(job, file)
            , (message) => UpdateChecker._DownloadFailed(job, message, zip)
            , source.Mirror ? UpdateChecker.MirrorTimeoutMs : UpdateChecker.DownloadTimeoutMs, zip, true, source.Headers)
    }

    ; The mirror failed (any way): GitHub next. The mirror is never the last source (the link always follows)
    static _FromMirror(job) => job.Source < job.Sources.Length && job.Sources[job.Source].Mirror

    static Host(url) => TextTools.Replace(url, "^[a-z]+://([^/]+).*$", "$1")

    ; A background download failed. From the mirror, whatever went wrong, GitHub is tried next (the mirror is a different network).
    ; When the server answered with an error (the API refused, e.g. its hourly limit, or failed) and another address is left, that
    ; one is tried. A network error (no direct connection, a proxy script WinHTTP can't use) would
    ; come back the same from the next address, so it goes straight to one more try with AutoHotkey's Download, as before this
    ; download moved to the background; so does a server error from the last address. An HTTP 4xx from the last address would come back the same
    static _DownloadFailed(job, message, zip) {
        if (UpdateChecker._installing != job)
            return
        if UpdateChecker._FromMirror(job) || (job.Source < job.Sources.Length && TextTools.Match(message, "^HTTP ")) {
            next := job.Sources[job.Source + 1]
            Logger.Warn("UpdateChecker: download from " job.Via " failed (" message "), trying " UpdateChecker.Host(next.Url))
            return UpdateChecker._StartDownload(job, zip, job.Source + 1)
        }
        if TextTools.Match(message, "^HTTP 4\d\d")
            return UpdateChecker._InstallFailed(job, message)
        Logger.Warn("UpdateChecker: background download failed (" message "), trying again with AutoHotkey's Download")
        UpdateChecker._SayFallback(job.Progress)
        job.Via := "AutoHotkey Download, " UpdateChecker.Host(job.Release.ZipUrl)
        job.Request := "", job.Child := UpdateChecker.downloadFn.Call(job.Release.ZipUrl, zip
            , (error) => (error = "") ? UpdateChecker._Downloaded(job, zip) : UpdateChecker._InstallFailed(job, error))
    }
    static downloadFn := (url, file, done) => UpdateChecker._DownloadApart(url, file, done)   ; replaced in the tests

    ; AutoHotkey's Download holds the program until it ends and has no time limit. So ALTRun starts itself once more for it
    ; (-DownloadUpdate <url> <file>), which can be stopped: by Cancel and after DownloadTimeoutMs. done(error): "" = downloaded
    static DownloadArg := "-DownloadUpdate"
    static _DownloadApart(url, file, done) {
        limit := UpdateChecker.DownloadTimeoutMs
        return ChildProcess.Start(App.OwnLine(UpdateChecker.DownloadArg, url, file), (result) => done.Call(result.Error != "" ? result.Error
            : result.TimedOut ? "Timed out after " Round(limit / 1000) " s"
            : result.ExitCode ? Trim(result.Stdout " " result.Stderr, " `r`n") || "exit code " result.ExitCode : ""), {TimeoutMs: limit, MaxStdout: 4096})
    }

    ; The started process. Only ALTRun's own releases: this isn't a way to download anything else
    static RunDownload(args) {
        A_IconHidden := true, Logger.Enabled := false, problem := ""
        DllCall("SetWindowTextW", "Ptr", A_ScriptHwnd, "Str", "ALTRun Update Download")   ; not taken for "an ALTRun already running"
        if !(args.Length >= 3 && UpdateChecker.IsReleaseUrl(args[2]))
            problem := "not a download of an ALTRun release"
        else
            try Download(args[2], args[3])
            catch as e
                problem := e.Message
        if (problem != "")
            try FileAppend(problem "`n", "*", "UTF-8-RAW")
        ExitApp(problem = "" ? 0 : 1)
    }
    static IsReleaseUrl(url) {
        for start in [App.RepoUrl "/releases/download/", UpdateChecker.MirrorUrl]
            if (SubStr(url, 1, StrLen(start)) = start)
                return true
        return false
    }

    ; The progress window says so (one more line for the text)
    static _SayFallback(dlg) {
        try {
            text := dlg["Text"]
            text.GetPos(, , , &h)
            text.Move(, , , h * 2), text.Value := I18n.T("Update.Fallback")
            for name in ["Bar", "Cancel"] {
                dlg[name].GetPos(, &y)
                dlg[name].Move(, y + h)
            }
            dlg.Show("AutoSize NoActivate")
        }
    }

    ; The zip has downloaded: verify, extract and replace (quick, so Cancel is off now), then restart as the new version
    static _Downloaded(job, zip) {
        if (UpdateChecker._installing != job)                               ; cancelled meanwhile
            return
        release := job.Release
        Logger.Debug("Perf: update download " (A_TickCount - job.Started) " ms (" job.Via ")")
        try {
            actual := UpdateChecker.Sha256File(zip)
            if (actual != release.Sha256 && UpdateChecker._FromMirror(job)) {   ; e.g. a test build the mirror hasn't caught up with: GitHub's zip instead
                next := job.Sources[job.Source + 1]
                Logger.Warn("UpdateChecker: the zip from " job.Via " doesn't match GitHub's SHA256, trying " UpdateChecker.Host(next.Url))
                try FileDelete(zip)
                return UpdateChecker._StartDownload(job, zip, job.Source + 1)
            }
            if (actual != release.Sha256)
                throw Error("SHA256 does not match (expected " release.Sha256 ", got " actual ").")
            try job.Progress["Text"].Value := I18n.T("Update.Installing", release.Version), job.Progress["Cancel"].Enabled := false
            files := UpdateChecker.TempDir "\files"
            UpdateChecker.Extract(zip, files)
            UpdateChecker.Apply(files, A_ScriptDir, A_ScriptName)
        } catch as e
            return UpdateChecker._InstallFailed(job, e.Message)
        UpdateChecker._EndInstall(job)
        Logger.Debug("UpdateChecker: updated to " release.Version)
        App.Restart("-Updated " release.Version)
    }

    static _InstallFailed(job, message) {
        if (UpdateChecker._installing != job)
            return
        UpdateChecker._EndInstall(job)
        try DirDelete(UpdateChecker.TempDir, true)                          ; nothing left in the program folder
        Logger.Error("UpdateChecker: install " job.Release.Version " - " message)
        if (UpdateChecker.askFn.Call(I18n.T("Update.InstallFailed", UpdateChecker.FailureText(message))) = "Yes")
            Run(job.Release.Page)
    }
    static askFn := (text) => MsgBox(text, App.Name, "YesNo Icon!")         ; replaced in the tests

    ; Cancel in the progress window: the download stops, its files are deleted and nothing is changed
    static CancelInstall() {
        job := UpdateChecker._installing
        if !IsObject(job)
            return false
        if IsObject(job.Request)
            HttpGet.Cancel(job.Request)
        if IsObject(job.Child)
            ChildProcess.Kill(job.Child)
        UpdateChecker._EndInstall(job)
        try DirDelete(UpdateChecker.TempDir, true)
        Logger.Debug("UpdateChecker: download of " job.Release.Version " cancelled")
        App.Notify(I18n.T("Update.Cancelled", job.Release.Version), 3000)
        return true
    }

    static _EndInstall(job) {
        try job.Progress.Destroy()
        UpdateChecker._installing := ""
    }

    ; zip -> folder with tar.exe, built in since Windows 10 (1803). There is no PowerShell fallback (Expand-Archive) any more, so
    ; ALTRun runs no hidden PowerShell command of its own; where tar.exe is missing or fails, the failure dialog offers the download page
    static Extract(zip, dest) {
        tar := A_WinDir "\System32\tar.exe"
        if !FileExist(tar)
            throw Error("Could not extract the downloaded package: " tar " is missing.")
        DirCreate(dest)
        try exitCode := RunWait('"' tar '" -xf "' zip '" -C "' dest '"', , "Hide")
        catch as e
            throw Error("Could not extract the downloaded package: tar.exe could not be started - " e.Message)
        if (exitCode != 0 || !FileExist(dest "\" UpdateChecker.PackageExe))
            throw Error("Could not extract the downloaded package (tar.exe exit code " exitCode ").")
    }

    ; Copies the new version in src to dest: other files first, dest\exeName last (renamed to .old, then the new one copied).
    ; Overwritten files are backed up to src.backup first; any failing step restores (overwritten ones put back, new ones deleted) and then throws
    static Apply(src, dest, exeName) {
        newExe := src "\" UpdateChecker.PackageExe
        if !FileExist(newExe)
            throw Error(UpdateChecker.PackageExe " is missing from the update package.")
        exe := dest "\" exeName, old := ""
        backup := src ".backup"
        try DirDelete(backup, true)
        changes := {Replaced: [], Created: [], Dirs: []}
        movedExe := false
        try {
            UpdateChecker._CopyTree(src, dest, backup, changes, UpdateChecker.PackageExe)
            if FileExist(exe) {
                FileMove(exe, old := UpdateChecker._OldName(exe))
                movedExe := true
            }
            FileCopy(newExe, exe)
        } catch as e {
            if movedExe {
                try FileDelete(exe)
                try FileMove(old, exe)
                catch as restoreError                                       ; ALTRun.exe may be missing now: say where the old one is
                    Logger.Error("UpdateChecker: cannot put back " exe " from " old " - " restoreError.Message)
            }
            UpdateChecker._Undo(changes)
            try DirDelete(backup, true)
            throw e
        }
        try DirDelete(backup, true)
        for rel in UpdateChecker.ObsoleteFiles
            if !FileExist(src "\" rel)                                    ; keep what the new version still has
                try FileDelete(dest "\" rel)
    }

    ; Copies level by level (building paths from file names: A_Temp and Loop Files may give one a long name and the other an 8.3 short name,
    ; so relative paths can't be cut by length). Existing files are copied to backup before being overwritten and noted in changes so they can be restored
    static _CopyTree(src, dest, backup, changes, skipFile := "") {
        if !InStr(FileExist(dest), "D") {
            DirCreate(dest)
            changes.Dirs.Push(dest)
        }
        Loop Files src "\*", "FD" {
            name := A_LoopFileName
            if InStr(A_LoopFileAttrib, "D") {
                UpdateChecker._CopyTree(src "\" name, dest "\" name, backup "\" name, changes)
                continue
            }
            if (name = skipFile)
                continue
            target := dest "\" name
            if FileExist(target) {
                DirCreate(backup)
                FileCopy(target, backup "\" name, true)
                changes.Replaced.Push([target, backup "\" name])
            } else {
                changes.Created.Push(target)
            }
            FileCopy(src "\" name, target, true)
        }
    }

    static _Undo(changes) {
        for pair in changes.Replaced
            try FileCopy(pair[2], pair[1], true)
            catch as e
                Logger.Error("UpdateChecker: cannot restore " pair[1] " from " pair[2] " - " e.Message)
        for created in changes.Created
            try FileDelete(created)
        Loop changes.Dirs.Length                                            ; delete the new (empty) folders from the inside out
            try DirDelete(changes.Dirs[changes.Dirs.Length - A_Index + 1])
    }

    ; The name the program is moved to: .old, or .old2, .old3... An earlier one that still runs can't be deleted or replaced
    static _OldName(exe) {
        loop {
            old := exe UpdateChecker.OldSuffix (A_Index > 1 ? A_Index : "")
            try FileDelete(old)
            if !FileExist(old)
                return old
        }
    }

    ; Deletes the old programs that nothing runs any more -> how many are left. Every hour too (App.Start)
    static DeleteOld(exe := "") {
        if (exe = "" && !A_IsCompiled)                                      ; the source isn't updated: such a file there isn't ours
            return 0
        exe := (exe != "") ? exe : A_ScriptFullPath, found := [], left := 0
        Loop Files exe UpdateChecker.OldSuffix "*", "F"
            if TextTools.Match(A_LoopFileName, "i)\.old\d*$")
                found.Push(A_LoopFileFullPath)
        for old in found {
            try FileDelete(old)
            left += FileExist(old) ? 1 : 0
        }
        return left
    }

    ; At the new version's start-up: deletes the renamed old program (the old process may not have exited yet; retried a little later) and the downloaded temporary files
    static CleanUp(attempt := 1) {
        if (left := UpdateChecker.DeleteOld()) {
            if (attempt < 10)
                SetTimer(() => UpdateChecker.CleanUp(attempt + 1), -1000)
            else
                Logger.Debug("UpdateChecker: " left " old program(s) still running, e.g. a picture pinned before the update: deleted later")
        }
        if (attempt = 1)
            for dir in [UpdateChecker.TempDir, UpdateChecker.OldTempDir]
                if InStr(FileExist(dir), "D")
                    try DirDelete(dir, true)
    }

    static Sha256File(path) {
        data := FileRead(path, "RAW")
        return UpdateChecker.Sha256Data(data, data.Size)
    }

    ; The SHA-256 of size bytes at data (a Buffer or an address) as 64 lowercase hex digits
    static Sha256Data(data, size) {
        hAlg := 0
        if DllCall("bcrypt\BCryptOpenAlgorithmProvider", "Ptr*", &hAlg, "WStr", "SHA256", "Ptr", 0, "UInt", 0, "UInt")
            throw Error("SHA256 is not available.")
        digest := Buffer(32)
        status := DllCall("bcrypt\BCryptHash", "Ptr", hAlg, "Ptr", 0, "UInt", 0
                        , "Ptr", data, "UInt", size, "Ptr", digest, "UInt", 32, "UInt")
        DllCall("bcrypt\BCryptCloseAlgorithmProvider", "Ptr", hAlg, "UInt", 0)
        if status
            throw Error(Format("SHA256 failed (0x{:08X}).", status))
        hex := ""
        Loop 32
            hex .= Format("{:02x}", NumGet(digest, A_Index - 1, "UChar"))
        return hex
    }

    ; Compares the numbers between the dots one by one: > 0 means v1 is newer
    static Compare(v1, v2) {
        parts1 := StrSplit(v1, "."), parts2 := StrSplit(v2, ".")
        Loop Max(parts1.Length, parts2.Length) {
            a := (A_Index <= parts1.Length && IsNumber(parts1[A_Index])) ? parts1[A_Index] + 0 : 0
            b := (A_Index <= parts2.Length && IsNumber(parts2[A_Index])) ? parts2[A_Index] + 0 : 0
            if (a != b)
                return a - b
        }
        return 0
    }

    ; The new version dialog -> "Install" / "Notes" / "" (later)
    static _Ask(release, test := false) {
        pressed := HeadingDialog.Show(App.Name, I18n.T(test ? "Update.TestDialogTitle" : "Update.DialogTitle")
            , I18n.T(test ? "Update.TestPrompt" : "Update.Prompt", release.Version, App.Version)
            , [I18n.T("Update.InstallNow"), I18n.T("Update.ReleaseNotes"), I18n.T("Update.Later")], , ThemeManager.FontName())
        return (pressed = 1) ? "Install" : (pressed = 2) ? "Notes" : ""
    }

    ; The download / install window: the text, a moving bar (the download's size isn't known while it runs) and Cancel (also Esc)
    static _Progress(text, cancel) {
        dlg := Gui("+AlwaysOnTop -SysMenu +ToolWindow", App.Name)
        dlg.SetFont("s10")
        dlg.MarginX := 24, dlg.MarginY := 18
        dlg.AddText("w320 vText", text)
        bar := dlg.AddProgress("w320 h12 y+10 vBar 0x8")                    ; PBS_MARQUEE
        SendMessage(0x40A, 1, 30, bar)                                      ; PBM_SETMARQUEE: on, every 30 ms
        dlg.AddButton("x" (24 + 320 - 90) " y+14 w90 vCancel", I18n.T("Update.Cancel")).OnEvent("Click", (*) => cancel.Call())
        dlg.OnEvent("Escape", (*) => (dlg["Cancel"].Enabled ? cancel.Call() : 0))
        dlg.Show()
        return dlg
    }
}
