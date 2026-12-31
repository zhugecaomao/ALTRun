;===============================================================================
; Sound.ahk - the sound of a recording: what the speakers play (AutoHotkey v2)
;-------------------------------------------------------------------------------
;   source := SpeakerSound()             what the default device plays, 48 kHz, 16 bits, stereo (WASAPI loopback); throws when there is none
;   source.IsDefault()                   Windows still plays on that device
;   track := SoundTrack(writer, open)    hands what open() gives to writer.AddSound without a hole: silence where nothing plays. Follows the
;                                        default device: headphones unplugged or plugged in while it records
;   track.Start(began), .Pump(ms), .Close(ms)
;===============================================================================
class SpeakerSound {
    static NoDevice := 0x80070490                                           ; what Windows answers when nothing here can play sound
    Client := 0, Capture := 0, Id := ""

    __New() {
        device := SpeakerSound._Default()
        try this.Id := SpeakerSound._IdOf(device), ComCall(3, device, "Ptr", Guid("{1CB9AD4C-DBFA-4C32-B178-C2F568A703B2}"), "UInt", 23, "Ptr", 0, "Ptr*", &client := 0), this.Client := client
        finally ObjRelease(device)
        wave := Buffer(18, 0), NumPut("UShort", 1, "UShort", 2, "UInt", SoundTrack.Rate, "UInt", SoundTrack.Rate * 4, "UShort", 4, "UShort", 16, wave)
        ComCall(3, client, "Int", 0, "UInt", 0x88020000, "Int64", 10000000, "Int64", 0, "Ptr", wave, "Ptr", 0)   ; loopback, Windows converts; room for 1 s
        ComCall(14, client, "Ptr", Guid("{C8ADBD64-E71E-48A0-A4DE-185C395CD317}"), "Ptr*", &capture := 0), this.Capture := capture
    }
    static _Default() {                                                     ; the default device for playing (IMMDevice)
        static all := ComObject("{BCDE0395-E52F-467C-8E3D-C4579291692E}", "{A95664D2-9614-4F35-A746-DE8DB63617E6}")
        ComCall(4, all, "Int", 0, "Int", 0, "Ptr*", &device := 0)
        return device
    }
    static _IdOf(device) => (ComCall(5, device, "Ptr*", &p := 0), id := StrGet(p, "UTF-16"), DllCall("ole32\CoTaskMemFree", "Ptr", p), id)
    IsDefault() {
        device := SpeakerSound._Default()
        try return SpeakerSound._IdOf(device) = this.Id
        finally ObjRelease(device)
    }
    __Delete() {
        if this.Capture
            ObjRelease(this.Capture)
        if this.Client
            ObjRelease(this.Client)
    }

    Start() => ComCall(10, this.Client)

    ; put(p, frames, when) for each piece there is; when in ms as Record.Now() counts, "" when Windows doesn't know; p 0: silence
    Read(put) {
        while (ComCall(5, this.Capture, "UInt*", &waiting := 0), waiting) {
            ComCall(3, this.Capture, "Ptr*", &p := 0, "UInt*", &frames := 0, "UInt*", &flags := 0, "Ptr", 0, "UInt64*", &when := 0)
            try put((flags & 2) ? 0 : p, frames, (flags & 4) ? "" : when / 10000)
            finally ComCall(4, this.Capture, "UInt", frames)
        }
    }
}

; Windows hands over nothing while nothing plays, and the sink writer holds up the pictures, about a second each, until there is sound for
; the same time. So the track is always written up to about now. Times in ms since the recording began
class SoundTrack {
    static Rate := 48000
    static Late := 300, Keep := 200                                         ; this far behind, silence is written up to Keep ago: what still comes in is that late at most
    static Off := 20                                                        ; a piece this close to the end of the one before belongs right after it
    static Look := 1000                                                     ; this often: is it still the device Windows plays on?
    At := 0, Heard := 0, Began := 0, Looked := 0, Source := "", Sources := 0, Missing := ""   ; written up to; ms that came from the sources; Missing: why there is none

    __New(writer, open) {
        this.Writer := writer, this._openFn := open
        try this.Source := open(), this.Sources := 1
        catch as e
            this.Missing := e
    }
    Start(began) => (this.Began := began, this._FromSource(() => this.Source.Start()))

    Pump(now, late := SoundTrack.Late, keep := SoundTrack.Keep) {
        this._FromSource(() => this.Source.Read((p, frames, when) => this._Put(p, frames, (when = "") ? this.At : when - this.Began)))
        if (now - this.Looked >= SoundTrack.Look)
            this.Looked := now, this._Follow()
        if (now - this.At > late)
            this._Silence(now - keep - this.At)
    }
    Close(now) => (this.Pump(now, 0, 0), this.Source := "")                 ; as long as the pictures

    _FromSource(fn) {
        if IsObject(this.Source)
            try fn()
            catch as e                                                      ; the headphones were unplugged...: silence until _Follow finds another
                this.Source := "", this.Missing := e, Clip.Failed("recording: the device that played the sound is gone", e)
    }
    ; To the device Windows plays on now. Until that one can be opened the old one stays
    _Follow() {
        try {
            if (IsObject(this.Source) && this.Source.IsDefault())
                return
            open := this._openFn, next := open(), next.Start()
        } catch as e                                                        ; none, or it isn't ready yet: the next look
            return this.Missing := e
        this.Source := next, this.Sources++, Clip.Step("recording: the sound comes from the device that plays now")
    }
    _Put(p, frames, at) {
        this.Heard += frames * 1000 / SoundTrack.Rate
        if (at > this.At + SoundTrack.Off)
            this._Silence(at - this.At)
        else if (at < this.At - SoundTrack.Off) {                           ; from before the start, or silence was written there
            cut := Min(Round((this.At - at) * SoundTrack.Rate / 1000), frames), frames -= cut
            if p
                p += cut * 4
        }
        this._Write(p, frames)
    }
    _Silence(ms) {
        frames := Round(ms * SoundTrack.Rate / 1000)
        while (frames > 0)
            piece := Min(frames, SoundTrack.Rate), this._Write(0, piece), frames -= piece
    }
    _Write(p, frames) {
        if (frames > 0)
            this.Writer.AddSound(p, frames, this.At), this.At += frames * 1000 / SoundTrack.Rate
    }
}
