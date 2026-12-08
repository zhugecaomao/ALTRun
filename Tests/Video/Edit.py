"""Edit.py - puts the promo video together from the chapters RecordVideo.ahk recorded (Tests/Video)

For each chapter clip (NN.mkv + NN.json): finds time 0 (the end of the magenta flash), leaves out the parts marked "cut", zooms
smoothly to the areas marked "focus", and draws the caption of each shot (SHOTS below, so captions can change without recording
again) and the keys pressed as key caps. Before the chapters: the opening (a question, a quick montage of the "highlight" moments,
the empty search box, the logo); a title card before each chapter; the closing card at the end. Each part is encoded on its own
(part-NN.mp4) and the parts are joined without encoding again. Chapters in the order of ORDER. With --music, that track under the
whole video (looped with a crossfade when shorter); without, a silent audio track (some sites want one).

    python Tests/Video/Edit.py <raw folder> <output.mp4> [--parts 00,01,...] [--music track.mp3] [--font font file] [--keep]

Needs ffmpeg on PATH (or FFMPEG), Pillow and numpy. Fonts: Microsoft YaHei on Windows, else Noto Sans CJK (--font to choose).
Also: python Tests/Video/Edit.py --wallpaper <out.png>  writes the desktop wallpaper RecordVideo.ahk shows (1920 x 1080).
"""
import json
import math
import os
import subprocess
import sys
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

W, H, FPS = 1920, 1080, 30
FFMPEG = os.environ.get("FFMPEG", "ffmpeg")
HERE = Path(__file__).resolve().parent
REPO = HERE.parent.parent

# Title card of each chapter, and the caption of each shot (the storyboard, video/storyboard.md in the notes)
CHAPTERS = {                                                            # the recorded chapters (RecordVideo.ahk Ch01 ...), by what they show
    "01": "打开程序, 切换窗口",
    "02": "找文件",
    "03": "不只是打开",
    "04": "保存文件时, 直接跳到要的文件夹",
    "05": "剪贴板历史和常用语",
    "06": "把常用的东西变成命令",
    "07": "顺手的小工具",
    "08": "还能自己扩展",
    "09": "最后, 按自己的习惯来",
}
ORDER = ["01", "02", "05", "03", "04", "07", "06", "08", "09"]           # in the video: the features most used and asked for first
SHOTS = {
    "01-2": "输入几个字母, 回车就打开",
    "01-3": "中文名字? 打拼音首字母",
    "01-4": "它记得你上次选了什么",
    "01-5": "不输入也行: 常用的就在下面",
    "01-6": "窗口太多? 打名字就切过去",
    "02-2": "空格开头, 搜遍整个电脑",
    "02-3": "加上类型, 只看想要的",
    "02-4": "像在资源管理器里走, 但更快",
    "02-5": "在资源管理器里直接打字就搜",
    "02-6": "找到了? 直接拖过去发给同事",
    "02-7": "刚才搜过的, Ctrl+↑ 找回来",
    "03-2": "按 →, 能做的事都在这里",
    "03-3": "Alt+Enter: 复制路径",
    "03-4": "系统右键菜单也在",
    "03-5": "标记几个, 一起处理",
    "04-2": "资源管理器开着哪里, Ctrl+G 就跳到哪里",
    "04-3": "想去别的文件夹? 下面点一下",
    "04-4": "重命名时 Ctrl+D: 加上今天的日期",
    "05-2": "复制过的, 都还在",
    "05-3": "常用的置顶",
    "05-4": "常打的字, 输入 ;关键字 自动展开",
    "05-5": "念给别人听? 全屏大字",
    "05-6": "g、bd 加空格: 直接搜网页",
    "06-2": "右键 → 发送到 ALTRun, 以后打两个字母就开",
    "06-3": "命令也能带参数",
    "06-4": "选中订单号, 一键去 ERP 查",
    "06-5": "文件也一样: 不同类型, 不同命令",
    "07-2": "直接算",
    "07-3": "单位和货币也能换算",
    "07-4": "CapsLock 切换中英文, 和 Mac 一样",
    "07-5": "系统命令也在这里",
    "07-6": "世界时钟",
    "08-2": "fy: 边打字边翻译",
    "08-3": "qr: 生成二维码, 不联网",
    "08-4": "脚本库里还有很多, 下载就能用",
    "09-1": "喜欢什么样子, 自己选",
    "09-2": "每个功能都能调, 不想要的就关掉",
    "09-3": "一行命令安装, 或者到 GitHub 下载",
}
# The opening montage: highlight name -> (clip, seconds after the mark to start, seconds of video, speed)
MONTAGE = [("pinyin", 0.0, 1.6, 1.0), ("files", 0.2, 2.6, 2.0), ("quickswitch", 0.0, 2.2, 1.5), ("translate", 0.0, 3.6, 2.5),
           ("clipboard", 0.0, 2.4, 2.0), ("snippet", 0.8, 2.4, 2.0), ("convert", 0.0, 2.6, 2.0), ("selection", 0.0, 2.6, 2.0)]
OPENING_QUESTION = "每天, 你要在电脑上找多少东西?"
OPENING_LINE = "一个快捷键, 都能做到"
TAGLINE = "Windows 上的快速启动工具"
TAGLINE2 = "免费 · 开源 · 不联网也能用"
CLOSING = "ALTRun, 让找东西不再花时间"
URL = "github.com/zhugecaomao/ALTRun"
CARD_S, KEY_S, ZOOM_S, MAX_ZOOM = 1.6, 1.3, 0.7, 1.6
HOLD_S, CAPTION_MIN_S = 1.6, 2.4                                        # a still screen is cut after HOLD_S; a caption stays CAPTION_MIN_S all the same
RESULT_S = 2.2                                                          # and what a wait cut out ends on (the program opened) RESULT_S
STILL_PIXELS = 60                                                       # of the half-size frame: a caret is 20-40, a character typed 150 or more
MUSIC_FADE_S, MUSIC_VOLUME = 4, 0.8                                    # the track crossfaded into itself when the video is longer
CAPTION_H = 93                                                          # the caption pill: 46 px text, padding (pill())
CAPTION_ROOM = 180                                                      # screen px kept below a focus rectangle for it (70 px margin + pill, at any zoom)


def font_file(bold=False):
    names = (["msyhbd.ttc", "msyh.ttc"] if bold else ["msyh.ttc"])
    for name in names:
        path = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts" / name
        if path.exists():
            return str(path), 0
    for path in (["/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"] if bold else []) + ["/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"]:
        if Path(path).exists():
            return path, 2                                                  # the SC face
    raise SystemExit("no Chinese font: give --font")


FONT_OVERRIDE = None


def font(size, bold=False):
    if FONT_OVERRIDE:
        return ImageFont.truetype(FONT_OVERRIDE, size)
    path, index = font_file(bold)
    return ImageFont.truetype(path, size, index=index)


# ---------------------------------------------------------------------------------------------------------------------------
# Pictures drawn once: background, caption pill, key caps, cards
# ---------------------------------------------------------------------------------------------------------------------------
def gradient(size=(W, H)):
    """The dark blue-purple background with soft light spots (as the Wiki animations' background)"""
    sys.path.insert(0, str(REPO / "Tests" / "Screenshots"))
    from MakeDemo import background                                     # noqa: E402 (Tests/Screenshots)
    return background(size)


def pill(text, size=46):
    f = font(size, True)
    box = f.getbbox(text)
    tw, th = box[2] - box[0], box[3] - box[1]
    pad_x, pad_y = 34, 20
    img = Image.new("RGBA", (tw + 2 * pad_x, th + 2 * pad_y + 8), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((0, 0, img.width - 1, img.height - 1), radius=img.height // 2, fill=(17, 24, 39, 215))
    d.text((pad_x - box[0], pad_y - box[1] + 4), text, font=f, fill=(255, 255, 255, 255))
    return img


def keycaps(label, size=34):
    """Key caps for "Ctrl+Alt+C": white rounded keys with a plus between them"""
    parts = [p for p in label.split("+") if p] if label != "+" else ["+"]
    f = font(size, True)
    caps = []
    for part in parts:
        box = f.getbbox(part)
        tw, th = box[2] - box[0], box[3] - box[1]
        w, h = max(tw + 36, 64), 66
        cap = Image.new("RGBA", (w, h + 6), (0, 0, 0, 0))
        d = ImageDraw.Draw(cap)
        d.rounded_rectangle((0, 6, w - 1, h + 5), radius=12, fill=(148, 163, 184, 255))          # the key's side
        d.rounded_rectangle((0, 0, w - 1, h - 1), radius=12, fill=(255, 255, 255, 255))
        d.text(((w - tw) // 2 - box[0], (h - th) // 2 - box[1] - 2), part, font=f, fill=(17, 24, 39, 255))
        caps.append(cap)
    plus = font(30, True)
    gap = 34
    width = sum(c.width for c in caps) + gap * (len(caps) - 1) + 28
    img = Image.new("RGBA", (width, 72 + 28), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((0, 0, img.width - 1, img.height - 1), radius=20, fill=(17, 24, 39, 190))
    x = 14
    for i, cap in enumerate(caps):
        img.alpha_composite(cap, (x, 14))
        x += cap.width
        if i < len(caps) - 1:
            d.text((x + 9, 30), "+", font=plus, fill=(226, 232, 240, 255))
            x += gap
    return img


def logo(size):
    for path in (REPO / "docs" / "images" / "logo.png",):
        if path.exists():
            return Image.open(path).convert("RGBA").resize((size, size), Image.LANCZOS)
    return Image.new("RGBA", (size, size), (37, 99, 235, 255))


def centered(draw, y, text, f, fill):
    box = f.getbbox(text)
    draw.text(((W - (box[2] - box[0])) // 2 - box[0], y), text, font=f, fill=fill)


BG = None


def card(title, number=None, total=None):
    img = BG.copy().convert("RGBA")
    shade = Image.new("RGBA", (W, H), (8, 10, 24, 120))
    img.alpha_composite(shade)
    d = ImageDraw.Draw(img)
    if number:
        d.text((96, 80), f"{number} / {total}", font=font(34), fill=(203, 213, 225, 255))
    centered(d, H // 2 - 50, title, font(76, True), (255, 255, 255, 255))
    return img.convert("RGB")


def logo_card(lines, logo_size=220):
    img = BG.copy().convert("RGBA")
    img.alpha_composite(Image.new("RGBA", (W, H), (8, 10, 24, 90)))
    mark = logo(logo_size)
    top = H // 2 - logo_size // 2 - 120
    img.alpha_composite(mark, ((W - logo_size) // 2, top))
    d = ImageDraw.Draw(img)
    y = top + logo_size + 40
    for text, size, bold, color in lines:
        centered(d, y, text, font(size, bold), color)
        y += int(size * 1.55)
    return img.convert("RGB")


# ---------------------------------------------------------------------------------------------------------------------------
# Clips
# ---------------------------------------------------------------------------------------------------------------------------
def decode(path, start=0.0, scale=None):
    """Frames of a clip at 30 fps from start (seconds), as numpy arrays (H, W, 3)"""
    size = scale or (W, H)
    vf = f"fps={FPS},scale={size[0]}:{size[1]}:flags=bicubic"
    cmd = [FFMPEG, "-v", "error", "-ss", f"{start:.3f}", "-i", str(path), "-vf", vf, "-f", "rawvideo", "-pix_fmt", "rgb24", "-"]
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)
    frame_bytes = size[0] * size[1] * 3
    try:
        while True:
            data = proc.stdout.read(frame_bytes)
            if len(data) < frame_bytes:
                break
            yield np.frombuffer(data, np.uint8).reshape(size[1], size[0], 3)
    finally:
        proc.kill()                                                         # stopped early: no need to decode the rest
        proc.stdout.close()
        proc.wait()


def sync_time(path):
    """Seconds into the clip where the magenta flash ends (time 0 of its events)"""
    last = None
    for i, frame in enumerate(decode(path, 0, (64, 36))):
        if i > FPS * 12:
            break
        r, g, b = (frame[..., c].mean() for c in range(3))
        if r > 200 and b > 200 and g < 70:
            last = i
        elif last is not None:
            break
    if last is None:
        raise ValueError(f"{path}: no magenta flash found")
    return (last + 1) / FPS


class Clip:
    def __init__(self, raw, name):
        self.name = name
        self.path = raw / f"{name}.mkv"
        data = json.loads((raw / f"{name}.json").read_text(encoding="utf-8-sig"))
        self.events = data["events"]
        self.screen = data.get("screen", [W, H])
        self.t0 = sync_time(self.path)
        self.end = next((e["t"] for e in self.events if e["type"] == "end"), self.events[-1]["t"] if self.events else 0) / 1000
        cuts, start = [], None
        for e in self.events:
            if e["type"] == "cut" and e.get("value") == "start" and start is None:
                start = e["t"] / 1000
            elif e["type"] == "cut" and e.get("value") == "end" and start is not None:
                cuts.append((start, e["t"] / 1000))
                start = None
        self.cuts = cuts
        print(f"{name}: time 0 at {self.t0:.2f} s, {self.end:.1f} s long, {sum(b - a for a, b in cuts):.1f} s cut out")

    def kept(self):
        """The (start, end) times kept, in event seconds"""
        parts, t = [], 0.0
        for a, b in self.cuts:
            if a > t:
                parts.append((t, a))
            t = max(t, b)
        if self.end > t:
            parts.append((t, self.end))
        return parts

    def last(self, kind, t):
        """The last event of this kind at or before t (event seconds)"""
        found = None
        for e in self.events:
            if e["t"] / 1000 > t:
                break
            if e["type"] == kind:
                found = e
        return found

    def highlight(self, name):
        for e in self.events:
            if e["type"] == "highlight" and e.get("value") == name:
                return e["t"] / 1000
        return None


def fit(rect, sw, sh):
    """A 16:9 crop of the screen that shows the rectangle (zoom at most MAX_ZOOM), as (x, y, w, h)"""
    if not rect:
        return (0.0, 0.0, float(sw), float(sh))
    x, y, w, h = rect
    h = min(h + CAPTION_ROOM, sh - y)                                   # room below for the caption, which would cover the rectangle's bottom
    cw = max(w, h * 16 / 9, sw / MAX_ZOOM)
    cw = min(cw, sw)
    ch = cw * 9 / 16
    cx, cy = x + w / 2, y + h / 2
    left = min(max(cx - cw / 2, 0), sw - cw)
    top = min(max(cy - ch / 2, 0), sh - ch)
    return (left, top, cw, ch)


def ease(t):
    t = min(max(t, 0.0), 1.0)
    return t * t * (3 - 2 * t)


class Overlay:
    """Caption and key caps over the frames of one part"""
    def __init__(self):
        self.captions, self.keys = {}, {}

    def caption(self, text):
        if text not in self.captions:
            self.captions[text] = pill(text)
        return self.captions[text]

    def key(self, label):
        if label not in self.keys:
            self.keys[label] = keycaps(label)
        return self.keys[label]


OVER = None


def compose(frame, crop, caption=None, caption_alpha=1.0, key=None, key_alpha=1.0):
    img = Image.fromarray(frame)
    x, y, w, h = crop
    if w < img.width - 0.5:
        img = img.resize((W, H), Image.BICUBIC, box=(x, y, x + w, y + h))
    elif img.size != (W, H):
        img = img.resize((W, H), Image.BICUBIC)
    if caption or key:
        img = img.convert("RGBA")
        if caption:
            pic = OVER.caption(caption)
            paste_alpha(img, pic, ((W - pic.width) // 2, H - pic.height - 70), caption_alpha)
        if key:
            pic = OVER.key(key)
            paste_alpha(img, pic, (W - pic.width - 60, H - 70 - CAPTION_H // 2 - pic.height // 2), key_alpha)   # on the caption's line
        img = img.convert("RGB")
    return img


def paste_alpha(img, pic, pos, alpha):
    if alpha < 0.999:
        pic = pic.copy()
        pic.putalpha(pic.getchannel("A").point(lambda v: int(v * alpha)))
    img.alpha_composite(pic, pos)


# ---------------------------------------------------------------------------------------------------------------------------
# Parts
# ---------------------------------------------------------------------------------------------------------------------------
class Writer:
    def __init__(self, path):
        cmd = [FFMPEG, "-v", "error", "-y", "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{W}x{H}", "-r", str(FPS), "-i", "-",
               "-f", "lavfi", "-i", "anullsrc=channel_layout=stereo:sample_rate=48000", "-shortest",
               "-c:v", "libx264", "-preset", "medium", "-crf", "18", "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", "128k", str(path)]
        self.proc = subprocess.Popen(cmd, stdin=subprocess.PIPE)
        self.count = 0

    def write(self, img):
        self.proc.stdin.write(img.tobytes())
        self.count += 1

    def still(self, img, seconds, fade_in=0.0, fade_out=0.0):
        n = round(seconds * FPS)
        black = Image.new("RGB", (W, H))
        for i in range(n):
            t = i / FPS
            a = 1.0
            if fade_in and t < fade_in:
                a = t / fade_in
            if fade_out and seconds - t < fade_out:
                a = min(a, (seconds - t) / fade_out)
            self.write(img if a >= 1 else Image.blend(black, img, a))

    def close(self):
        self.proc.stdin.close()
        self.proc.wait()
        return self.count / FPS


def chapter(clip, out, number, total):
    w = Writer(out)
    w.still(card(CHAPTERS.get(clip.name, ""), number, total), CARD_S, 0.25, 0.25)
    sw, sh = clip.screen
    current = fit(None, sw, sh)
    moving_from, moving_to, moving_at = current, current, -99.0
    focus_seen = None
    out_t = 0.0
    shots = [e for e in clip.events if e["type"] == "shot"]
    keys = [e for e in clip.events if e["type"] == "key"]
    results = [e["t"] / 1000 for e in clip.events if e["type"] == "cut" and e.get("value") == "end"]
    shot_seen, shot_out = None, 0.0
    dropped = 0
    for start, end in clip.kept():
        frames = decode(clip.path, clip.t0 + start)
        n = round((end - start) * FPS)
        previous, still = None, 0.0
        for i, frame in enumerate(frames):
            if i >= n:
                break
            t = start + i / FPS
            # Waits in the script (results shown, a page loading) shortened: frames of a still screen past HOLD_S are left out, but not
            # while the view moves, a key cap shows or the caption is new. "Still": fewer than STILL_PIXELS of every other pixel changed (a caret blinks)
            sample = frame[::2, ::2].astype(np.int16)
            if previous is not None and int((np.abs(sample - previous).max(axis=2) > 24).sum()) < STILL_PIXELS:
                still += 1 / FPS
            else:
                still = 0.0
            previous = sample
            shot_now = max((e for e in shots if e["t"] / 1000 <= t), key=lambda e: e["t"], default=None)
            if shot_now is not shot_seen:
                shot_seen, shot_out = shot_now, out_t
            if (still > HOLD_S and out_t - moving_at > ZOOM_S and out_t - shot_out > CAPTION_MIN_S
                    and not any(0 <= t - e["t"] / 1000 < KEY_S for e in keys) and not any(0 <= t - r < RESULT_S for r in results)):
                dropped += 1
                continue
            focus = clip.last("focus", t)
            if focus is not focus_seen:                                 # a new zoom target: move there from where the view is now
                focus_seen = focus
                target = fit(focus.get("rect") if focus else None, sw, sh)
                moving_from = current
                moving_to, moving_at = target, out_t
            k = ease((out_t - moving_at) / ZOOM_S)
            current = tuple(a + (b - a) * k for a, b in zip(moving_from, moving_to))
            shot = max((e for e in shots if e["t"] / 1000 <= t), key=lambda e: e["t"], default=None)
            caption, ca = None, 1.0
            if shot and SHOTS.get(shot["value"]):
                caption = SHOTS[shot["value"]]
                since = t - shot["t"] / 1000
                nxt = next((e["t"] / 1000 for e in shots if e["t"] > shot["t"]), clip.end)
                ca = min(1.0, since / 0.25, max(0.0, (nxt - t) / 0.25))
            key = max((e for e in keys if 0 <= t - e["t"] / 1000 < KEY_S), key=lambda e: e["t"], default=None)
            ka = 1.0
            if key:
                since = t - key["t"] / 1000
                ka = min(1.0, since / 0.08, (KEY_S - since) / 0.3)
            w.write(compose(frame, current, caption, ca, key["value"] if key else None, ka))
            out_t += 1 / FPS
    print(f"{clip.name}: {dropped / FPS:.1f} s of still screen left out")
    return w.close()


def opening(clips, out):
    w = Writer(out)
    question = card(OPENING_QUESTION)
    w.still(Image.new("RGB", (W, H)), 0.4)
    w.still(question, 2.6, 0.5, 0.3)
    for name, offset, length, speed in MONTAGE:
        clip = next((c for c in clips.values() if c.highlight(name) is not None), None)
        if clip is None:
            print(f"montage: no highlight {name}")
            continue
        t = clip.highlight(name) + offset
        sw, sh = clip.screen
        focus = clip.last("focus", t)
        crop = fit(focus.get("rect") if focus else None, sw, sh)
        keys = [e for e in clip.events if e["type"] == "key"]
        n, next_src = round(length * FPS), 0.0
        for i, frame in enumerate(decode(clip.path, clip.t0 + t)):
            if i >= n:
                break
            if i + 1e-6 < next_src:                                         # faster than real time: frames left out
                continue
            next_src += speed
            src = t + i / FPS
            key = max((e for e in keys if 0 <= src - e["t"] / 1000 < 0.8), key=lambda e: e["t"], default=None)
            w.write(compose(frame, crop, None, 1.0, key["value"] if key else None, 1.0))
    # the empty search box, then the logo
    clip = next((c for c in clips.values() if c.highlight("empty") is not None), None)
    if clip:
        t = clip.highlight("empty") + 0.2
        focus = clip.last("focus", t + 0.8)
        crop = fit(focus.get("rect") if focus else None, *clip.screen)
        for i, frame in enumerate(decode(clip.path, clip.t0 + t)):
            if i >= 3 * FPS:
                break
            w.write(compose(frame, crop, OPENING_LINE, min(1.0, i / 8), "Alt+Space", 1.0))
    w.still(logo_card([("ALTRun", 84, True, (255, 255, 255, 255)), (TAGLINE, 40, False, (226, 232, 240, 255)),
                       (TAGLINE2, 34, False, (165, 180, 252, 255))]), 4.5, 0.4, 0.4)
    return w.close()


def closing(out):
    w = Writer(out)
    w.still(logo_card([(CLOSING, 64, True, (255, 255, 255, 255)), (URL, 40, False, (191, 219, 254, 255)),
                       ("免费 · 开源 · GPL-3.0", 34, False, (165, 180, 252, 255))]), 7.0, 0.5, 1.0)
    return w.close()


def add_music(video, music, output, length, track):
    """The music under the whole video: the track again after itself as often as needed, crossfaded (MUSIC_FADE_S), faded in and out"""
    copies = max(1, math.ceil((length - MUSIC_FADE_S) / (track - MUSIC_FADE_S))) + 1    # one more: the silence trimmed below shortens each
    inputs = ["-i", str(video)]
    for _ in range(copies):
        inputs += ["-i", str(music)]
    # each copy without the silence at its start and end (a track that dies away would leave a quiet gap where it starts again)
    trim = "silenceremove=start_periods=1:start_threshold=-40dB"
    chain = [f"[{k}:a]{trim},areverse,{trim},areverse[t{k}]" for k in range(1, copies + 1)]
    last = "[t1]"
    for k in range(2, copies + 1):
        chain.append(f"{last}[t{k}]acrossfade=d={MUSIC_FADE_S}:c1=tri:c2=tri[m{k}]")
        last = f"[m{k}]"
    chain.append(f"{last}atrim=0:{length:.3f},afade=t=in:d=1,afade=t=out:st={max(0.0, length - 3.5):.3f}:d=3.5,volume={MUSIC_VOLUME}[music]")
    subprocess.run([FFMPEG, "-v", "error", "-y", *inputs, "-filter_complex", ";".join(chain), "-map", "0:v", "-map", "[music]",
                    "-c:v", "copy", "-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart", str(output)], check=True)
    print(f"music: {music.name}, {copies} time(s)")


def main(args):
    global BG, OVER, FONT_OVERRIDE
    if "--font" in args:
        i = args.index("--font")
        FONT_OVERRIDE = args[i + 1]
        del args[i:i + 2]
    if args and args[0] == "--wallpaper":
        gradient().save(args[1])
        print(f"wallpaper {args[1]}")
        return
    music = None
    if "--music" in args:
        i = args.index("--music")
        music = args[i + 1]
        del args[i:i + 2]
    keep = "--keep" in args
    if keep:
        args.remove("--keep")
    parts = None
    if "--parts" in args:
        i = args.index("--parts")
        parts = args[i + 1].split(",")
        del args[i:i + 2]
    if len(args) != 2:
        raise SystemExit(__doc__)
    raw, output = Path(args[0]), Path(args[1])
    BG = gradient()
    OVER = Overlay()
    names = sorted(p.stem for p in raw.glob("*.json") if (raw / f"{p.stem}.mkv").exists())
    clips = {}
    for name in names:
        try:
            clips[name] = Clip(raw, name)
        except ValueError as e:                                         # a clip without its sync flash: left out, the others still make a video
            print(f"WARNING {e}: chapter {name} left out")
    names = [n for n in ORDER if n in clips] + [n for n in names if n in clips and n not in ORDER]
    work = output.parent / (output.stem + "-parts")
    work.mkdir(parents=True, exist_ok=True)
    made = []
    wanted = parts or (["00"] + names + ["99"])
    for part in wanted:
        out = work / f"part-{part}.mp4"
        if part == "00":
            seconds = opening(clips, out)
        elif part == "99":
            seconds = closing(out)
        elif part in clips:
            seconds = chapter(clips[part], out, f"{ORDER.index(part) + 1:02}" if part in ORDER else part, f"{len(ORDER):02}")
        else:
            print(f"no part {part}")
            continue
        print(f"part {part}: {seconds:.1f} s")
        made.append(out)
    listing = work / "parts.txt"
    listing.write_text("".join(f"file '{p.resolve().as_posix()}'\n" for p in made), encoding="utf-8")
    joined = output.with_name(output.stem + "-silent.mp4") if music else output
    subprocess.run([FFMPEG, "-v", "error", "-y", "-f", "concat", "-safe", "0", "-i", str(listing), "-c", "copy",
                    "-movflags", "+faststart", str(joined)], check=True)
    probe = str(Path(FFMPEG).with_name(Path(FFMPEG).name.replace("ffmpeg", "ffprobe"))) if os.sep in FFMPEG or "/" in FFMPEG else "ffprobe"
    duration = lambda path: float(subprocess.run([probe, "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0",
                                                  str(path)], capture_output=True, text=True).stdout.strip() or 0)
    if music:
        add_music(joined, Path(music), output, duration(joined), duration(music))
        if not keep:
            joined.unlink()
    total = duration(output)
    print(f"{output}: {total:.1f} s ({int(total // 60)}:{int(total % 60):02})")


if __name__ == "__main__":
    main(sys.argv[1:])
