;===============================================================================
; TestUtil.ahk - helpers shared by the test suites, and test doubles
;===============================================================================
class TestUtil {
    static WaitFor(fn, ms := 2000) {
        start := A_TickCount
        while !fn() {
            if (A_TickCount - start > ms)
                return false
            Sleep(10)
        }
        return true
    }

    ; A file another process writes: waits while that one has it open (sharing violation)
    static Read(file, ms := 2000) {
        start := A_TickCount
        Loop {
            try return FileRead(file)
            catch OSError as e
                if (e.Number != 32 || A_TickCount - start > ms)
                    throw e
            Sleep(10)
        }
    }
}

class FakeHttpRequest {                                                    ; a fake request for the HttpGet tests (the parts of Msxml2.XMLHTTP that are used)
    readyState := 1, status := 0, statusText := "", responseText := "", responseBody := ""
    Method := "", Url := "", Async := "", Header := "", Headers := Map(), Aborted := false
    open(method, url, async) => (this.Method := method, this.Url := url, this.Async := async)
    setRequestHeader(name, value) => (this.Header := name, this.Headers[name] := value)
    send() => ""
    abort() => (this.Aborted := true)
}

class FakeWinHttp {                                                         ; a fake WinHttp.WinHttpRequest.5.1 for WebSearchProvider._Fetch: done after Ready polls
    Ready := 3, Polls := 0, Status := 200, Url := "", Async := "", Aborted := false, Bytes := [65, 66, 67]
    SetTimeouts(*) => ""
    Open(method, url, async) => (this.Url := url, this.Async := async)
    SetRequestHeader(*) => ""
    Send() => ""
    WaitForResponse(timeout) => (++this.Polls >= this.Ready)
    Abort() => (this.Aborted := true)
    Option(n) => this.Url
    ResponseBody {
        get {
            data := ComObjArray(0x11, this.Bytes.Length)                    ; VT_UI1
            for i, byte in this.Bytes
                data[i - 1] := byte
            return data
        }
    }
}

JsonReadWrite_Parses(text) {
    try {
        JSON.Parse(text)
        return true
    }
    return false
}

StrRepeat(text, count) => StrReplace(Format("{:" count "}", ""), " ", text)
