;===============================================================================
; Record.ahk - an area as a video (MP4, H.264) with sound (Sound.ahk) or a GIF (AutoHotkey v2)
;-------------------------------------------------------------------------------
; MP4: Media Foundation's sink writer (part of Windows, not of its N editions), H.264 and AAC. GIF: Windows Imaging Component; at most 10 pictures a
; second, a picture like the one before only makes that one longer. The file is written while it records, under a name of its own.
;===============================================================================
class Record {
    static Title := "ALTRun Screenshot Recording"                          ; of its bar
    static Area := "", Writer := "", File := "", Started := 0, Frames := 0, Unseen := 0, Shot := "", TellMs := 2000, Step := 0, Due := 0, _tickTimer := ""
    static Track := "", SoundDue := 0, SoundNote := ""                      ; the sound (SoundTrack), "" without; what the log says of it

    static Begin(area) {
        gif := Settings.Get("RecordFormat") = "gif", fps := Min(Max(Settings.Get("RecordFps"), 1), gif ? 10 : 30)
        w := Max(area.W & ~1, gif ? 16 : 64), h := Max(area.H & ~1, gif ? 16 : 64)   ; H.264 wants even sizes, and can't do very small ones
        area := {X: Max(Min(area.X, Screenshot.X + Screenshot.W - w), Screenshot.X), Y: Max(Min(area.Y, Screenshot.Y + Screenshot.H - h), Screenshot.Y), W: w, H: h}
        Record.Area := area, Record.File := Settings.NewFile(gif ? "gif" : "mp4"), Record.Shot := Picture(area.W, area.H)
        OnMessage(Record.StopMessage, (*) => (SetTimer(() => Record.End(true), -1), 0))
        Record.Bar := Toolbar(["|", "Stop", "Cancel"], 0, (id) => Record.End(id = "Stop"), Words.Get("Recording", "0:00"), Record.Title)
        if (Settings.Get("RecordHideBar") && Border.Overlap(Record.Bar.Where(area, Record.Monitor()), area))
            Record.TellHowToStop()
        try Record.Writer := gif ? GifWriter(Record.File, area.W, area.H) : Record._Mp4(area.W, area.H, fps)
        catch as e
            return (Record.Bar.Close(), Record._Delete(), Clip.Failed("the recording couldn't start (" (gif ? "gif" : "mp4") ", " fps " fps, " w " x " h ")", e), MsgBox(Words.Get("CantRecord", e.Message), "ALTRun", 48), ExitApp())
        OnExit((*) => Record.Finish())                                      ; ended another way (sign out, an error): what there is can still be played
        Record.Border := Border(area), Border.NotSeen(Record.Bar.Hwnd, Settings.Get("RecordHideBar")), Record.PlaceBar()
        DllCall("winmm\timeBeginPeriod", "UInt", 1)                         ; until this program ends: timers to the millisecond, not in steps of 15.6 ms
        Record.Frames := Record.Unseen := 0, Record.Step := 1000 / fps, Record.Due := 0, Record.SoundDue := 0, Record.Started := Record.Now()
        if IsObject(Record.Track)
            Record.Track.Start(Record.Started)
        SetTimer(Record._tickTimer := () => Record.Tick(), 1), Record.Tick()
        Clip.Step("recording: " (gif ? "gif" : "mp4") ", " fps " fps, " w " x " h Record.SoundNote)
    }

    ; Without sound when there can't be any: the pictures matter more
    static _Mp4(w, h, fps) {
        Record.SoundNote := ", without sound"
        if Settings.Get("RecordSound") {
            try {
                writer := Mp4Writer(Record.File, w, h, fps, true), track := SoundTrack(writer, SpeakerSound), Record.Track := track
                if IsObject(track.Source)
                    Record.SoundNote := ", with sound"
                else if (track.Missing is OSError && (track.Missing.Number & 0xFFFFFFFF) = SpeakerSound.NoDevice)
                    Record.SoundNote .= " (nothing here plays sound yet)"
                else
                    Clip.Failed("no sound in the recording yet", track.Missing)
                return writer
            } catch as e
                Clip.Failed("no sound in the recording", e)
        }
        return Mp4Writer(Record.File, w, h, fps)
    }

    ; The bar can't be seen over a remote control program when it is kept out of the recording (Border.KeepOut): said before it starts, so it isn't in it
    static TellHowToStop() {
        key := Settings.Get("RecordKey"), Notice.Show((key != "") ? Words.Get("HowToStopKey", key) : Words.Get("HowToStop"), 0, Record.Area)
        Sleep(Record.TellMs), Notice.Hide()
        try DllCall("dwmapi\DwmFlush")
    }

    ; Not interrupted (Critical): ended between copying the screen and writing it, there would be no writer any more
    static Tick() {
        wasCritical := Critical("On")
        try Record._Frame()
        finally Critical(wasCritical)
    }
    static _Frame() {
        static shown := ""
        if !IsObject(Record.Writer)
            return
        at := Record.Now() - Record.Started
        if (IsObject(Record.Track) && at >= Record.SoundDue)
            Record.Track.Pump(at), Record.SoundDue := at + 50
        if (at < Record.Due)
            return
        Record.Due := Record.NextDue(Record.Due, at, Record.Step), at := Round(at)
        area := Record.Area
        try {
            Record.Shot.CopyScreen(area.X, area.Y)
            if Settings.Get("RecordCursor")
                Screenshot.DrawCursor(Record.Shot.Dc, area.X, area.Y)
        } catch OSError                                                     ; the PC is locked, or UAC asks: the last picture stays until the screen is back
            Record.Unseen++
        DllCall("GdiFlush"), Record.Writer.Add(Record.Shot, at), Record.Frames++
        if ((time := Format("{}:{:02}", at // 60000, Mod(at // 1000, 60))) != shown)
            shown := time, Record.Bar.Label := Words.Get("Recording", time), Record.PlaceBar()
    }
    ; When the next picture is due. A timer of 1000 // fps came late each time, by up to 15 ms: 21 pictures a second instead of 30. So the timer
    ; looks often, and one that came late doesn't move those after it; after a longer stop (a busy computer) those missed aren't made up for
    static NextDue(due, at, step) => Max(due + step, at - step)
    static Now() {                                                          ; ms, exact (A_TickCount goes in steps of 15.6)
        static perMs := (DllCall("QueryPerformanceFrequency", "Int64*", &n := 0), n / 1000)
        return (DllCall("QueryPerformanceCounter", "Int64*", &count := 0), count / perMs)
    }
    static PlaceBar() {
        Record.Bar.Place(Record.Area, Record.Monitor())
        if Settings.Get("RecordHideBar")
            Border.KeepOut(Record.Bar.Hwnd, Record.Area)
    }
    static Monitor() => Screenshot.MonitorAt(Record.Area.X + Record.Area.W - 1, Record.Area.Y + Record.Area.H - 1, true)   ; where the bar goes

    ; "Record the Screen" while one is recording: that one is finished, as with its button -> whether there was one
    static StopMessage := DllCall("RegisterWindowMessageW", "Str", "ALTRun.StopRecording", "UInt")
    static StopRunning() {
        stopped := false, saved := DetectHiddenWindows(true)                ; its bar is hidden while it says how to stop
        for hwnd in WinGetList(Record.Title)
            if !DllCall("IsHungAppWindow", "Ptr", hwnd)
                PostMessage(Record.StopMessage, 0, 0, , hwnd), stopped := true
        DetectHiddenWindows(saved)
        return stopped
    }

    ; The file is completed: an MP4 without its end can't be played at all
    static Finish(how := "ended from outside") {
        if !IsObject(writer := Record.Writer)
            return
        SetTimer(Record._tickTimer, 0), Record.Writer := "", time := Round(Record.Now() - Record.Started), heard := ""
        if IsObject(Record.Track)
            Record.Track.Close(time), heard := ", " Round(Record.Track.Heard / 1000, 1) " s of sound" (Record.Track.Sources > 1 ? " (devices: " Record.Track.Sources ")" : ""), Record.Track := ""
        writer.Close(time), Clip.Step("recording " how ": " Round(time / 1000, 1) " s, " Record.Frames " frames" (Record.Unseen ? " (" Record.Unseen " without the screen: locked or UAC)" : "") heard)
    }

    static End(keep) {
        if !IsObject(Record.Writer)                                         ; asked twice, or before it started: then there is nothing to save
            return Record.Started ? 0 : ExitApp()
        Record.Bar.Close(), Record.Border.Close(), Record.Finish(keep ? "stopped" : "cancelled")
        if !keep
            return (Record._Delete(), ExitApp())
        Record.ToClipboard(Record.File), SplitPath(Record.File, &name), Screenshot.Taken := Record.Area
        Screenshot.Bar := Toolbar(["|", "Folder", "Cancel"], 0, (id) => ((id = "Folder") ? Screenshot.ShowFile(Record.File) : 0, ExitApp()), Words.Get("Recorded", name))
        Screenshot.PlaceBar(), Screenshot._until := A_TickCount + Settings.Get("BarSeconds") * 1000, SetTimer(Screenshot._watchTimer := () => Screenshot.WatchBar(), 200)
    }
    static _Delete() {
        try FileDelete(Record.File)
    }

    static ToClipboard(path) {                                              ; the file, as Explorer copies it (CF_HDROP)
        size := 20 + (StrLen(path) + 2) * 2, memory := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", size, "Ptr"), p := DllCall("GlobalLock", "Ptr", memory, "Ptr")
        NumPut("UInt", 20, p), NumPut("UInt", 1, p, 16), StrPut(path, p + 20, "UTF-16"), DllCall("GlobalUnlock", "Ptr", memory)
        if Clip.Open()
            DllCall("EmptyClipboard"), DllCall("SetClipboardData", "UInt", 15, "Ptr", memory), DllCall("CloseClipboard")
    }
}

Guid(text) {
    id := Buffer(16)
    if DllCall("ole32\CLSIDFromString", "Str", text, "Ptr", id)
        throw ValueError("not a GUID", , text)
    return id
}

class Mp4Writer {
    Writer := 0, SoundStream := ""
    __Delete() => this.Writer ? ObjRelease(this.Writer) : 0                 ; it could not start: lets go of the file, so it can be deleted
    __New(file, w, h, fps, sound := false) {
        for dll in ["mfplat", "mfreadwrite"]
            if !DllCall("LoadLibraryExW", "Str", dll, "Ptr", 0, "UInt", 0x800, "Ptr")   ; from Windows' folder only (as Gdip.Start)
                throw Error("Media Foundation")
        this.Scale := Min(1, 4096 / w, 2304 / h), this.InW := w, this.InH := h, w := Round(w * this.Scale) & ~1, h := Round(h * this.Scale) & ~1   ; the encoder's limits
        this.W := w, this.H := h, this.Small := (this.Scale < 1) ? Picture(w, h) : "", this.Step := 10000000 // fps
        DllCall("mfplat\MFStartup", "UInt", 0x20070, "UInt", 1, "HRESULT")
        DllCall("mfreadwrite\MFCreateSinkWriterFromURL", "WStr", file, "Ptr", 0, "Ptr", 0, "Ptr*", &writer := 0, "HRESULT"), this.Writer := writer
        out := this._Type(w, h, fps, "{34363248-0000-0010-8000-00AA00389B71}"), from := this._Type(w, h, fps, "{00000016-0000-0010-8000-00AA00389B71}")   ; H.264 from RGB32
        ComCall(21, out, "Ptr", Guid("{20332624-FB0D-4D9E-BD0D-CBF6786C102E}"), "UInt", Min(Max(w * h * fps // 8, 800000), 12000000))   ; MF_MT_AVG_BITRATE
        ComCall(21, from, "Ptr", Guid("{644B4E48-1E02-4516-B0EB-C01CA9D49AC6}"), "UInt", w * 4)   ; MF_MT_DEFAULT_STRIDE: the top row first
        ComCall(3, writer, "Ptr", out, "UInt*", &stream := 0), ComCall(4, writer, "UInt", stream, "Ptr", from, "Ptr", 0), this.Stream := stream
        ObjRelease(out), ObjRelease(from), this.Last := -1
        if sound {
            out := this._SoundType("{00001610-0000-0010-8000-00AA00389B71}", 20000), from := this._SoundType("{00000001-0000-0010-8000-00AA00389B71}", SoundTrack.Rate * 4)   ; AAC (160 kbit/s) from PCM
            ComCall(3, writer, "Ptr", out, "UInt*", &stream := 0), ComCall(4, writer, "UInt", stream, "Ptr", from, "Ptr", 0), this.SoundStream := stream
            ObjRelease(out), ObjRelease(from)
        }
        ComCall(5, writer)
    }
    _Type(w, h, fps, kind) {
        DllCall("mfplat\MFCreateMediaType", "Ptr*", &type := 0, "HRESULT")
        ComCall(24, type, "Ptr", Guid("{48EBA18E-F8C9-4687-BF11-0A74C9F96A8F}"), "Ptr", Guid("{73646976-0000-0010-8000-00AA00389B71}"))   ; major type: video
        ComCall(24, type, "Ptr", Guid("{F7E34C9A-42E8-4714-B74B-CB29D72C35E5}"), "Ptr", Guid(kind))
        ComCall(21, type, "Ptr", Guid("{E2724BB8-E676-4806-B4B2-A8D6EFB44CCD}"), "UInt", 2)   ; progressive
        for id, value in Map("{1652C33D-D6B2-4012-B834-72030849A37D}", w << 32 | h, "{C459A2E8-3D2C-4E44-B132-FEE5156C7BB0}", fps << 32 | 1, "{C6376A1E-8D0A-4027-BE45-6D9A0AD39BB6}", 1 << 32 | 1)
            ComCall(22, type, "Ptr", Guid(id), "Int64", value)              ; size, pictures a second, square pixels
        return type
    }
    _SoundType(kind, bytes) {                                               ; 16 bits, stereo
        DllCall("mfplat\MFCreateMediaType", "Ptr*", &type := 0, "HRESULT")
        ComCall(24, type, "Ptr", Guid("{48EBA18E-F8C9-4687-BF11-0A74C9F96A8F}"), "Ptr", Guid("{73647561-0000-0010-8000-00AA00389B71}"))   ; major type: audio
        ComCall(24, type, "Ptr", Guid("{F7E34C9A-42E8-4714-B74B-CB29D72C35E5}"), "Ptr", Guid(kind))
        for id, value in Map("{37E48BF5-645E-4C5B-89DE-ADA9E29B696A}", 2, "{5FAEEAE7-0290-4C31-9E8A-C534F68D9DBA}", SoundTrack.Rate, "{F2DEB57F-40FA-4764-AA33-ED4F2D1FF669}", 16, "{1AAB75C8-CFEF-451C-AB95-AC034B8E1731}", bytes)
            ComCall(21, type, "Ptr", Guid(id), "UInt", value)               ; channels, samples a second, bits, bytes a second
        if (kind = "{00000001-0000-0010-8000-00AA00389B71}")
            ComCall(21, type, "Ptr", Guid("{322DE230-9EEB-43BD-AB7A-FF412251541D}"), "UInt", 4)   ; bytes of one sample of both channels
        return type
    }
    Add(shot, ms) {
        if IsObject(this.Small)
            DllCall("SetStretchBltMode", "Ptr", this.Small.Dc, "Int", 4), DllCall("StretchBlt", "Ptr", this.Small.Dc, "Int", 0, "Int", 0, "Int", this.W, "Int", this.H, "Ptr", shot.Dc, "Int", 0, "Int", 0, "Int", shot.W, "Int", shot.H, "UInt", 0xCC0020), DllCall("GdiFlush"), shot := this.Small
        at := Max(ms * 10000, this.Last + 1), this._Write(this.Stream, shot.Bits, this.W * this.H * 4, at, this.Step), this.Last := at
    }
    AddSound(p, frames, ms) => this._Write(this.SoundStream, p, frames * 4, Round(ms * 10000), Round(frames * 10000000 / SoundTrack.Rate))   ; p 0: silence
    _Write(stream, from, size, at, long) {
        DllCall("mfplat\MFCreateMemoryBuffer", "UInt", size, "Ptr*", &memory := 0, "HRESULT")
        ComCall(3, memory, "Ptr*", &p := 0, "Ptr", 0, "Ptr", 0)
        if from
            DllCall("RtlMoveMemory", "Ptr", p, "Ptr", from, "UPtr", size)
        else
            DllCall("RtlZeroMemory", "Ptr", p, "UPtr", size)
        ComCall(4, memory), ComCall(6, memory, "UInt", size)
        DllCall("mfplat\MFCreateSample", "Ptr*", &sample := 0, "HRESULT")
        ComCall(42, sample, "Ptr", memory), ComCall(36, sample, "Int64", at), ComCall(38, sample, "Int64", long), ComCall(6, this.Writer, "UInt", stream, "Ptr", sample)
        ObjRelease(sample), ObjRelease(memory)
    }
    Close(ms) {
        if (this.Last >= 0)
            ComCall(11, this.Writer)
        ObjRelease(this.Writer), this.Writer := 0, DllCall("mfplat\MFShutdown")
    }
}

class GifWriter {
    __New(file, w, h) {
        this.W := w, this.H := h, this.Factory := ComObject("{CACAF262-9370-4615-A13B-9F5539DA4C0A}", "{EC5EC8A9-C395-4314-9C77-54D7A935FF70}")
        ComCall(14, this.Factory, "Ptr*", &stream := 0), ComCall(15, stream, "WStr", file, "UInt", 0x40000000), this.Stream := stream   ; for writing
        ComCall(8, this.Factory, "Ptr", Guid("{1F8A5601-7D4D-4CBD-9C82-1BC8D4EEB9A5}"), "Ptr", 0, "Ptr*", &encoder := 0), this.Encoder := encoder
        ComCall(3, encoder, "Ptr", stream, "Int", 2)
        ComCall(12, encoder, "Ptr*", &meta := 0)
        this._Set(meta, "/appext/application", "NETSCAPE2.0"), this._Set(meta, "/appext/data", Chr(3) Chr(1) Chr(0) Chr(0) Chr(0), 5), ObjRelease(meta)   ; again and again
        this.Held := "", this.HeldAt := 0, this.Sum := ""
    }
    _Set(meta, name, bytes, count := 0) {                                   ; a list of bytes (VT_UI1 | VT_VECTOR), or a number (VT_UI2)
        value := Buffer(24, 0)
        if IsInteger(bytes) && !count
            NumPut("UShort", 18, value), NumPut("UShort", bytes, value, 8)
        else {
            count := count ? count : StrLen(bytes), data := Buffer(count, 0)
            if (count = 5)
                NumPut("UChar", 3, "UChar", 1, data)
            else
                StrPut(bytes, data, count, "CP0")
            NumPut("UShort", 0x1011, value), NumPut("UInt", count, value, 8), NumPut("Ptr", data.Ptr, value, 16)
        }
        ComCall(7, meta, "WStr", name, "Ptr", value)
    }

    ; A picture is written once the next different one comes: only then is it known how long it was there
    Add(shot, ms) {
        sum := DllCall("ntdll\RtlComputeCrc32", "UInt", 0, "Ptr", shot.Bits, "UInt", shot.W * shot.H * 4, "UInt")
        if (sum = this.Sum)
            return
        if IsObject(this.Held)
            this._Write(this.Held, ms - this.HeldAt)
        else
            this.Held := Picture(this.W, this.H)
        this.Held.Copy(shot.Dc), DllCall("GdiFlush"), this.HeldAt := ms, this.Sum := sum
    }
    _Write(shot, ms) {
        ComCall(10, this.Encoder, "Ptr*", &frame := 0, "Ptr*", &options := 0), ComCall(3, frame, "Ptr", options), ComCall(4, frame, "UInt", this.W, "UInt", this.H)
        indexed := Guid("{6FDDC324-4E03-4BFE-B185-3D77768DC904}"), ComCall(6, frame, "Ptr", indexed)
        ComCall(20, this.Factory, "UInt", this.W, "UInt", this.H, "Ptr", Guid("{6FDDC324-4E03-4BFE-B185-3D77768DC90E}"), "UInt", this.W * 4, "UInt", this.W * this.H * 4, "Ptr", shot.Bits, "Ptr*", &source := 0)
        ComCall(9, this.Factory, "Ptr*", &palette := 0), ComCall(5, palette, "Ptr", source, "UInt", 256, "Int", 0)
        ComCall(10, this.Factory, "Ptr*", &converter := 0), ComCall(8, converter, "Ptr", source, "Ptr", Guid("{6FDDC324-4E03-4BFE-B185-3D77768DC904}"), "Int", 0, "Ptr", palette, "Double", 0, "Int", 0)
        ComCall(8, frame, "Ptr", palette), ComCall(13, frame, "Ptr*", &meta := 0), this._Set(meta, "/grctlext/Delay", Min(Max(Round(ms / 10), 2), 65000))
        ComCall(11, frame, "Ptr", converter, "Ptr", 0), ComCall(12, frame)
        for object in [meta, converter, palette, source, options, frame]
            object ? ObjRelease(object) : 0
    }
    Close(ms) {
        if IsObject(this.Held)
            this._Write(this.Held, Max(ms - this.HeldAt, 100)), ComCall(11, this.Encoder)
        ObjRelease(this.Encoder), ObjRelease(this.Stream)
    }
}
