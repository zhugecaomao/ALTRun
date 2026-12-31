;===============================================================================
; SoundCheck.ahk - the sound of a recording (Src\Extensions\Screenshot\Sound.ahk, Mp4Writer in Record.ahk) (AutoHotkey v2)
;-------------------------------------------------------------------------------
; A made-up source takes the place of the speakers: Windows on GitHub has no sound device. First the track alone (no hole, silence, what comes
; late, a source that fails, another device), then a file that is written and read back: is the sound where it belongs, and do the pictures wait for it?
; Run by ScreenshotCheck (part "record"); also on its own. Argument: the file for the results, else they are printed. The exit code is the
; number that failed.
;===============================================================================
#Requires AutoHotkey v2.0
#Include ..\..\Src\Extensions\Screenshot\Screenshot.ahk

results := A_Args.Length ? A_Args[1] : "*", failed := 0
if (A_Args.Length && FileExist(results))
    FileDelete(results)
EnvSet("ALTRUN_SHOT", "Folder=" A_Temp)

; Has pieces of 10 ms wherever playing(ms) says so; each can be had "delay" ms after it began
class MadeUpSource {
    Now := 0, Next := 0, FailsAt := "", Replaced := "", Started := 0         ; Replaced: from then on Windows plays on another device
    __New(playing, delay := 30) {
        this.Playing := playing, this.Delay := delay, this.Tone := Buffer(480 * 4)
        Loop 480
            v := Round(12000 * Sin(6.283185307 * A_Index / 48)), NumPut("Short", v, "Short", v, this.Tone, (A_Index - 1) * 4)
    }
    Start() => this.Started++
    IsDefault() => this.Replaced = "" || this.Now < this.Replaced
    Read(put) {
        playing := this.Playing
        while (this.Next + this.Delay <= this.Now) {
            if (this.FailsAt != "" && this.Next >= this.FailsAt)
                throw OSError(0x88890004)                                   ; the device is gone
            if playing(this.Next)
                put(this.Tone.Ptr, 480, this.Next)
            this.Next += 10
        }
    }
}
class Pieces {                                                              ; instead of a file: what was written, one after the other
    End := 0, Holes := 0, Loud := "", _loud := false
    AddSound(p, frames, ms) {
        this.Holes += Abs(ms - this.End) > 0.1
        if ((p != 0) != this._loud)
            this._loud := p != 0, this.Loud .= Round(ms) " "
        this.End := ms + frames / 48
    }
}
Written(playing, seconds, delay := 30, failsAt := "") {
    writer := Pieces(), source := MadeUpSource(playing, delay), source.FailsAt := failsAt, track := SoundTrack(writer, () => source), track.Start(0), behind := 0
    Loop seconds * 20
        source.Now := A_Index * 50, track.Pump(A_Index * 50), behind := Max(behind, A_Index * 50 - writer.End)
    source.Now := seconds * 1000 + 7, track.Close(seconds * 1000 + 7)
    writer.Behind := Round(behind), writer.Heard := Round(track.Heard)
    return writer
}
Say(w) => "starts and stops at " w.Loud ", " w.Holes " holes, at most " w.Behind " ms behind, ends at " Round(w.End, 1)

w := Written((ms) => true, 3), Report(Trim(w.Loud) = "0 2980" && !w.Holes && Abs(w.End - 3007) < 1, "sound all the time", Say(w))
w := Written((ms) => false, 3), Report(w.Loud = "" && !w.Holes && w.Behind <= 300 && Abs(w.End - 3007) < 1 && w.Heard = 0, "nothing plays: silence up to the end, never far behind", Say(w))
w := Written((ms) => ms >= 1000 && ms < 1500, 3), Report(Trim(w.Loud) = "1000 1500" && !w.Holes && w.Heard = 500, "it plays from 1 s to 1.5 s: there it is", Say(w))
; later than silence is written: the part that has some already is left out, the rest is where it belongs
w := Written((ms) => ms >= 1000 && ms < 2000, 3, 250), at := StrSplit(Trim(w.Loud), " "), Report(!w.Holes && at.Length = 2 && at[1] >= 1000 && at[1] <= 1100 && at[2] = 2000, "it comes in late: no shift", Say(w))
w := Written((ms) => true, 3, 30, 1200), Report(Trim(w.Loud) = "0 1200" && !w.Holes && Abs(w.End - 3007) < 1, "the device goes away: silence from there", Say(w))

; Devices one after the other, each plays all the time: there from "there" on; gone at "gone", or not the default any more at "replaced"
Followed(devices, seconds) {
    writer := Pieces(), now := 0, writer.Behind := 0
    open() {
        for d in devices
            if (now >= d.there && !d.HasProp("Opened")) {
                d.Opened := true, s := MadeUpSource((ms) => true), s.Now := s.Next := now
                if d.HasProp("gone")
                    s.FailsAt := d.gone
                if d.HasProp("replaced")
                    s.Replaced := d.replaced
                return (sources.Push(s), s)
            }
        throw OSError(0x80070490)                                           ; nothing here plays sound
    }
    sources := [], track := SoundTrack(writer, open), track.Start(0)
    Loop seconds * 20 {
        now := A_Index * 50
        for s in sources
            s.Now := now
        track.Pump(now), writer.Behind := Max(writer.Behind, Round(now - writer.End))
    }
    track.Close(seconds * 1000), writer.Sources := track.Sources, writer.Started := ""
    for s in sources
        writer.Started .= s.Started
    return writer
}
; when the sound starts and stops: what there is, to 100 ms
Times(w) {
    text := ""
    for ms in StrSplit(Trim(w.Loud), " ")
        text .= Round(ms / 100) * 100 " "
    return Trim(text)
}
w := Followed([{there: 0, gone: 1200}, {there: 1200}], 5), Report(Times(w) = "0 1200 2000 5000" && !w.Holes && w.Started = "11" && Abs(w.End - 5000) < 1, "headphones unplugged: the speakers within a second", Say(w))
w := Followed([{there: 0, gone: 1200}, {there: 3500}], 6), Report(Times(w) = "0 1200 4000 6000" && !w.Holes && w.Sources = 2, "unplugged and plugged in again: sound again", Say(w))
w := Followed([{there: 0, replaced: 1500}, {there: 1500}], 5), Report(Times(w) = "0 5000" && !w.Holes && w.Sources = 2 && Abs(w.End - 5000) < 1, "headphones plugged in: from the speakers to them", Say(w))
w := Followed([{there: 0, replaced: 1500}], 4), Report(Times(w) = "0 4000" && !w.Holes && w.Sources = 1, "the new one can't be opened: stays with the old one", Say(w))
w := Followed([{there: 1700}], 4), Report(Times(w) = "2000 4000" && !w.Holes && w.Sources = 1 && w.Started = "1", "no device at first: sound once there is one", Say(w))
w := Followed([], 3), Report(w.Loud = "" && !w.Holes && Abs(w.End - 3000) < 1 && !w.Sources, "no device at all: silence", Say(w))

; a file: tones of 200 ms at 1, 2 and 3.5 s
path := A_Temp "\altrun-soundcheck.mp4", tones := Map(1000, 1, 2000, 1, 3500, 1)
try {
    shot := Picture(640, 480), writer := Mp4Writer(path, 640, 480, 30, true), source := MadeUpSource((ms) => tones.Has(ms - Mod(ms, 500)) && Mod(ms, 500) < 200), track := SoundTrack(writer, () => source), track.Start(0), slowest := 0
    Loop 150 {
        now := (A_Index - 1) * 1000 / 30, source.Now := now, began := Record.Now(), track.Pump(now), writer.Add(shot, now), slowest := Max(slowest, Record.Now() - began)
    }
    track.Close(5000), writer.Close(5000), heard := ReadBack(path, &long)
    Report(heard = "1000 2000 3500", "in the file the sound is where it was played", "heard at " heard), Report(Abs(long - 5000) < 60, "as long as the pictures", Round(long) " ms of 5000")
    ; without the silence each picture waited about a second for the sound
    Report(slowest < 500, "no picture waits for the sound", "slowest " Round(slowest) " ms")
} catch as e
    Report(false, "a file with sound", e.Message " (line " e.Line ")")
try FileDelete(path)
ExitApp(failed)

; Where the sound of a file gets loud, to 10 ms; long: how much there is
ReadBack(path, &long) {
    DllCall("mfplat\MFStartup", "UInt", 0x20070, "UInt", 1, "HRESULT"), DllCall("mfreadwrite\MFCreateSourceReaderFromURL", "WStr", path, "Ptr", 0, "Ptr*", &reader := 0, "HRESULT")
    DllCall("mfplat\MFCreateMediaType", "Ptr*", &pcm := 0, "HRESULT"), found := "", quiet := 1000000, long := 0, sound := 0xFFFFFFFD
    ComCall(24, pcm, "Ptr", Guid("{48EBA18E-F8C9-4687-BF11-0A74C9F96A8F}"), "Ptr", Guid("{73647561-0000-0010-8000-00AA00389B71}"))
    ComCall(24, pcm, "Ptr", Guid("{F7E34C9A-42E8-4714-B74B-CB29D72C35E5}"), "Ptr", Guid("{00000001-0000-0010-8000-00AA00389B71}"))
    ComCall(7, reader, "UInt", sound, "Ptr", 0, "Ptr", pcm), ObjRelease(pcm)
    Loop {
        ComCall(9, reader, "UInt", sound, "UInt", 0, "Ptr", 0, "UInt*", &flags := 0, "Int64*", &at := 0, "Ptr*", &sample := 0)
        if sample {
            ComCall(41, sample, "Ptr*", &memory := 0), ComCall(3, memory, "Ptr*", &p := 0, "Ptr", 0, "UInt*", &size := 0)
            Loop size // 4 {
                if (Abs(NumGet(p, (A_Index - 1) * 4, "Short")) > 3000)
                    found .= (quiet > 4800) ? Round((at / 10000 + A_Index / 48) / 10) * 10 " " : "", quiet := 0
                else
                    quiet++
            }
            ComCall(4, memory), ObjRelease(memory), ObjRelease(sample), long := at / 10000 + size / 192
        }
    } until (flags & 2)                                                     ; the end of it
    ObjRelease(reader), DllCall("mfplat\MFShutdown")
    return Trim(found)
}
Report(ok, name, info) {
    global failed
    failed += !ok, FileAppend((ok ? "PASS " : "FAIL ") name "  (" info ")`n", results)
}
