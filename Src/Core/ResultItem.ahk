;===============================================================================
; ResultItem.ahk - one search result (AutoHotkey v2)
;-------------------------------------------------------------------------------
; Every feature (provider) returns ResultItems; the search window knows only this format:
;
;   Title        main title
;   Subtitle     gray subtitle (path / URL / description)
;   Icon         icon description, see IconCache.Get(): file path / "res:dll,index" / "url:" ...
;   Kind         result type, decides the actions: file / folder / url / text / command / script (a filter script's item that runs
;                the script again with Arg: OnRun; Alt+Enter copies Arg, see ScriptFilter.RunItem)
;   Arg          what the action works on: file path / URL / text
;   Arguments    command-line arguments when running a program (optional, file type)
;   Uid          a stable unique Id to learn "what was typed -> what was chosen"; empty = not learned
;   OnRun        the function fn(item) for the default action (Enter); empty = the default action for Kind
;   RunAsAdmin   the function fn(item) that runs it as administrator (Ctrl+Shift+Enter, "Run as Administrator" in the actions panel),
;                for a result with its own OnRun (the built-in Windows tools, #158); a file result needs none (ActionCatalog.CanRunElevated)
;   OnReveal     the function fn(item) for Ctrl+Enter ("Reveal in File Manager" in the actions panel) on a result with its own OnRun that
;                stands for a file (Open ALTRun Log); a file or folder result needs none (it reveals Arg)
;   WindowArgs   true = Arg / Arguments contain {hwnd} / {pid} (a custom command), filled in only when it runs (ActionCatalog.ForWindow)
;   RunTitle     OnRun's name in the actions panel (e.g. "Paste image"); when set it is the first row of the panel
;   Actions      extra actions [{Title, Subtitle, Icon, Run: fn(item)}], shown in the actions panel
;   LeadActions  actions shown first in the actions panel, before the built-in ones (the custom commands for a selection, see SelectionActions)
;   TrailActions actions shown last in the actions panel (a selection without commands: "Add a Command for This Content...")
;   Valid        false = can't run (e.g. a hint row); Enter autocompletes instead
;   AutoComplete the text Tab completes to
;   Rerun        a search history row (SearchHistoryProvider): Enter runs this text again as a search (SearchWindow.RerunSearch)
;   LargeText    the text for Ctrl+L Large Type, Title if empty; or a function that returns it (worked out only when shown)
;   Score        ranking score, higher comes first
;   Ordered      true = Score alone decides: no bonus for how often it was chosen (Knowledge.Boost), for a list whose order means something
;                (recent: newest first)
;   Source       the settings entry the result comes from (the Map of a custom command / snippet / search engine), for editing and deleting
;   Exclusive    true = a keyword-mode result ("clip " / "g xxx" / ">cmd"); when there are such results only they are shown
;   Pinned       true = a pinned result (clipboard, empty search box); a pin is drawn at the icon's bottom right
;   Badge        another mark there: the name of an icon in Resources\Icons ("Hidden", a hidden window), "" = none
;   KeepWindow   for an action: run it with the search window still open (it shows something over the window first and closes the window itself,
;                e.g. the Windows context menu); otherwise the window closes before the action runs
;   WaitKeysUp   true = the window stays until Enter is let go before it closes and runs it: for commands that open no window of their own
;                (Quit, Reload), so Enter's key-up doesn't go alone to the window that comes back to the front (see App.WaitForEnterUp)
;
; Usage:
;   ResultItem("Notepad", "C:\Windows\notepad.exe", {Kind: "file", Arg: path, Uid: "app:" path})
;   ResultItem.KeywordHint("Find scripts by name", "script", icon)   the hint row for a built-in keyword (see below)
;===============================================================================

class ResultItem {
    ; Score of the hint for a built-in keyword typed alone (script, recent, folder, doc...): below names starting with that
    ; word or matching by initials (commands 71+, apps 81+: FuzzyMatcher tiers, +10 for apps), above "contains" and weaker
    ; matches (commands below 60, apps below 70). So "doc" + Enter still opens Docker, and completes "doc " when nothing starts with it
    static KeywordHintScore := 70
    ; the same hint while the keyword isn't typed in full yet ("scrip"): after every match, like the web search hint for an engine's name
    static KeywordPrefixHintScore := 20

    __New(title, subtitle := "", props := "") {
        this.Title        := title
        this.Subtitle     := subtitle
        this.Icon         := ""
        this.Kind         := "command"
        this.Arg          := ""
        this.Arguments    := ""
        this.WindowArgs   := false
        this.Uid          := ""
        this.OnRun        := ""
        this.RunAsAdmin   := ""
        this.OnReveal     := ""
        this.RunTitle     := ""
        this.Actions      := []
        this.LeadActions  := []
        this.TrailActions := []
        this.Valid        := true
        this.AutoComplete := ""
        this.Rerun        := ""
        this.LargeText    := ""
        this.Score        := 0
        this.Ordered      := false
        this.Exclusive    := false
        this.Pinned       := false
        this.Badge        := ""
        this.KeepWindow   := false
        this.WaitKeysUp   := false
        this.Source       := ""
        this.Provider     := ""
        this.Keyword      := ""             ; a row of an action panel: the keyword(s) of what it runs (search engine, command, script), matched when filtering
        if IsObject(props) {
            for name, value in props.OwnProps()
                this.%name% := value
        }
    }

    ; the text copied to the clipboard: files and folders as FullPath
    CopyText() {
        if ((this.Kind = "file" || this.Kind = "folder") && this.Arg != "")
            return this.FullPath()
        if (this.Kind = "text" || this.Kind = "url" || this.Kind = "script")
            return (this.Arg != "") ? this.Arg : this.Title
        return this.Title
    }

    ; A file or folder's path as Windows knows it: a custom command's target keeps what the user wrote (%LIBRARY%\x,
    ; A_ScriptDir\Tools\x.exe, *RunAs ..., a program name found in PATH), so copying, marking, dragging, the shell menu and the
    ; content types use this instead (#829). A full path without variables as it is (no disk); other results: Arg
    FullPath() {
        if !(this.Kind = "file" || this.Kind = "folder") || this.Arg = ""
            return this.Arg
        if (!InStr(this.Arg, "%") && TextTools.Match(this.Arg, "^(?:[A-Za-z]:\\|\\\\)"))
            return this.Arg
        return Path.Resolve(this.Arg)
    }

    ; the text for Ctrl+L Large Type
    DisplayText() {
        text := (IsObject(this.LargeText) && HasMethod(this.LargeText)) ? this.LargeText.Call() : this.LargeText
        return (text != "") ? text : this.CopyText()
    }

    ; The hint row for a built-in keyword ("script", "snip", "recent"...): can't run, Enter / Tab / double-click complete "keyword ".
    ; prefix: only the start of the keyword is typed ("scrip"), so it goes to the end of the list. subtitle: "keyword ..." if empty
    static KeywordHint(title, keyword, icon, prefix := false, subtitle := "") {
        return ResultItem(title, (subtitle != "") ? subtitle : keyword " ...", {
            Icon: icon, Valid: false, AutoComplete: (keyword != "") ? keyword " " : "",
            Score: prefix ? ResultItem.KeywordPrefixHintScore : ResultItem.KeywordHintScore
        })
    }
}
