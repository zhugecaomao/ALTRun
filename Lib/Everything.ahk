;===============================================================================
; Everything.ahk - queries Everything (voidtools) directly over IPC (AutoHotkey v2)
;-------------------------------------------------------------------------------
; No Everything64.dll / es.exe needed: as long as Everything runs, it is queried through its public IPC
; interface (WM_COPYDATA, EVERYTHING_IPC_COPYDATA_QUERY2W), the same thing the official SDK does.
; Everything sends the results back to our window (A_ScriptHwnd) with WM_COPYDATA.
; Works with Everything 1.4 and 1.5 (checked on Windows by .github/workflows/everything.yml); the 1.5 alphas ran as a
; named instance "1.5a", whose IPC window has the instance name in its class.
;
; Usage:
;   if Everything.IsRunning()
;       for item in Everything.Query("report", 30)      ; -> [{Path, IsFolder}]
;   Everything.Query("projects code", 30, , , Everything.MATCHPATH)   ; the words anywhere in the full path
;
; Sort constants (sort parameter): 1 = name ascending, 14 = date modified descending (most recent first)
;===============================================================================

class Everything {
    static SORT_NAME := 1, SORT_DATE_MODIFIED_DESC := 14
    static MATCHPATH := 0x4                                                 ; search flag: the words match the full path, as Everything's "Match Path" (#909)
    ; Reply ids: ReplyIdBase + 1 to ReplyIdBase + 0xFFFF, then from the start again. The other WM_COPYDATA ids this window gets must stay outside
    ; that range (App.CopyDataId, Arke's, Total Commander's): the reply would go to the other handler and the query time out
    static ReplyIdBase := 0x45560000, _replyCount := 0, _listening := false
    ; The queries waiting for their reply: reply id -> "" until the reply has come, then its results. One slot per query, since a
    ; query can start while another waits (the wait handles messages, and a keystroke handled then may start a new search)
    static _replies := Map()
    static LastProblem := "", _foreign := 0                               ; Why the last query came back empty (not received / timed out), for the caller's log

    ; The IPC window of the default instance (1.4, 1.5), then of the 1.5 alphas' named instance
    static WindowClasses := ["EVERYTHING_TASKBAR_NOTIFICATION", "EVERYTHING_TASKBAR_NOTIFICATION_(1.5a)"]

    static IsRunning() => Everything._Window() != 0

    ; The named instance of the Everything running now ("1.5a" for the 1.5 alphas), "" for the default one or none. Its program run
    ; without -instance would start (or talk to) the default instance, a second Everything
    static Instance() {
        for cls in Everything.WindowClasses
            if DllCall("FindWindowW", "Str", cls, "Ptr", 0, "Ptr")
                return (open := InStr(cls, "_(")) ? SubStr(cls, open + 2, StrLen(cls) - open - 2) : ""   ; "..._(1.5a)" -> "1.5a"
        return ""
    }

    ; The program of the Everything running now (its IPC window's process: Everything.exe, or Everything64.exe for the 1.5 alphas),
    ; "" when none runs. Works for an Everything running as administrator too (PROCESS_QUERY_LIMITED_INFORMATION)
    static ExePath() {
        if !(hwnd := Everything._Window())
            return ""
        pid := 0
        DllCall("GetWindowThreadProcessId", "Ptr", hwnd, "UInt*", &pid)
        try return pid ? ProcessGetPath(pid) : ""
        return ""
    }

    static _Window() {
        for cls in Everything.WindowClasses
            if (hwnd := DllCall("FindWindowW", "Str", cls, "Ptr", 0, "Ptr"))
                return hwnd
        return 0
    }

    ; Returns [{Path, IsFolder}]; an empty array when Everything isn't running or times out (the reason is in LastProblem).
    ; flags: EVERYTHING_IPC_MATCHCASE 1, MATCHWHOLEWORD 2, MATCHPATH 4, REGEX 8. The options ticked in Everything's own window
    ; don't apply to IPC queries: each query brings its own
    static Query(search, maxResults := 30, sort := 14, timeoutMs := 1000, flags := 0) {
        Everything.LastProblem := ""
        everythingHwnd := Everything._Window()
        if !everythingHwnd
            return []
        if !Everything._listening {
            OnMessage(0x4A, (p*) => Everything._OnCopyData(p*))                ; WM_COPYDATA
            Everything._listening := true
        }

        replyId := Everything._NextReplyId()
        Everything._replies[replyId] := "", Everything._foreign := 0       ; a reply can already come while the query is being sent

        ; EVERYTHING_IPC_QUERY2: 7 DWORDs + the UTF-16 search text (with the terminating 0)
        size := 28 + (StrLen(search) + 1) * 2
        query := Buffer(size, 0)
        NumPut("UInt", A_ScriptHwnd, "UInt", replyId, "UInt", flags, "UInt", 0
             , "UInt", maxResults, "UInt", 0x4, "UInt", sort, query)            ; 0x4 = REQUEST_FULL_PATH_AND_NAME
        StrPut(search, query.Ptr + 28, "UTF-16")

        copyData := Buffer(A_PtrSize * 3, 0)                                    ; COPYDATASTRUCT
        NumPut("UPtr", 18, copyData, 0)                                         ; EVERYTHING_IPC_COPYDATA_QUERY2W
        NumPut("UInt", size, copyData, A_PtrSize)
        NumPut("Ptr", query.Ptr, copyData, A_PtrSize * 2)
        ; Everything's IPC window is hidden and AHK's SendMessage("ahk_id ...") doesn't find hidden windows by default,
        ; so SendMessageTimeout is called directly (2 = SMTO_ABORTIFHUNG)
        accepted := 0, started := A_TickCount
        if !DllCall("SendMessageTimeoutW", "Ptr", everythingHwnd, "UInt", 0x4A, "Ptr", A_ScriptHwnd, "Ptr", copyData.Ptr
                  , "UInt", 2, "UInt", timeoutMs, "UPtr*", &accepted) || !accepted {
            Everything.LastProblem := "query not accepted after " (A_TickCount - started) " ms"
            Everything._replies.Delete(replyId)
            return []
        }

        Everything._WaitForReply(replyId, A_TickCount + timeoutMs)
        results := Everything._replies.Delete(replyId)
        if !IsObject(results) {                                             ; no reply: Everything is busy, or the reply collided with another WM_COPYDATA
            Everything.LastProblem := "no reply in " (A_TickCount - started) " ms (other WM_COPYDATA while waiting: " Everything._foreign ")"
            results := []
        }
        return results
    }

    static _NextReplyId() => Everything.ReplyIdBase + (Everything._replyCount := Mod(Everything._replyCount, 0xFFFF) + 1)

    ; Waits until the reply has come (or the deadline): MsgWaitForMultipleObjects returns as soon as a message arrives
    ; (Everything's reply is a WM_COPYDATA sent from its thread: QS_SENDMESSAGE), and Sleep(-1) lets AutoHotkey hand it to
    ; _OnCopyData at once. Sleep(5) used to wait a whole timer tick (15.6 ms) each round: on a Windows CI runner with Everything
    ; 1.4 and 1.5 every query took 31 ms (median), whatever Everything needed itself
    static _WaitForReply(replyId, deadline) {
        while (!IsObject(Everything._replies[replyId]) && (remaining := deadline - A_TickCount) > 0) {
            DllCall("MsgWaitForMultipleObjects", "UInt", 0, "Ptr", 0, "Int", 0, "UInt", remaining, "UInt", 0x4FF)   ; QS_ALLINPUT
            Sleep(-1)
        }
    }

    ; The EVERYTHING_IPC_LIST2 Everything sends back:
    ;   totitems, numitems, offset, request_flags, sort_type (5 DWORDs)
    ;   then numitems {flags, data_offset}; at data_offset a DWORD length + the UTF-16 path
    static _OnCopyData(wParam, lParam, msg, hwnd) {
        replyId := NumGet(lParam, 0, "UPtr")
        if !Everything._replies.Has(replyId) {                              ; not a reply to a waiting query (an old one, another program's)
            if Everything._replies.Count
                Everything._foreign++
            return
        }
        Everything._replies[replyId] := Everything.ParseList(NumGet(lParam, A_PtrSize * 2, "Ptr"), NumGet(lParam, A_PtrSize, "UInt"))
        return true
    }

    ; list, size: the EVERYTHING_IPC_LIST2 and its size in bytes (cbData) -> [{Path, IsFolder}...]. Every count and offset in it is
    ; checked against size, so a malformed reply (or another program's message with a matching id) can't make it read past the data:
    ; such a reply gives no results
    static ParseList(list, size) {
        results := []
        if (!list || size < 20)
            return results
        count := NumGet(list, 4, "UInt")
        if (count > (size - 20) // 8)
            return results
        Loop count {
            itemPtr := list + 20 + (A_Index - 1) * 8
            flags := NumGet(itemPtr, 0, "UInt"), offset := NumGet(itemPtr, 4, "UInt")
            if (offset < 20 || offset + 4 > size)
                return []
            length := NumGet(list + offset, 0, "UInt")
            if (length > (size - offset - 4) // 2)
                return []
            results.Push({Path: StrGet(list + offset + 4, length, "UTF-16"), IsFolder: (flags & 1) ? true : false})
        }
        return results
    }
}
