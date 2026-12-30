"""MakeHighlights.py - the pictures of the README's "Highlights": all one size, the window centered on the background of the animations

Every picture is 1200 x 850: a window that fits keeps its size, so the text is as large in all of them, and a larger one is scaled down
(never up). A short window leaves more background instead of making its row uneven. The Wiki shows the plain screenshots, where size matters more.

Animations come from the frames a scene saved (frames.txt, see MakeDemo.py), the others from a finished screenshot. Scenes named "highlight-..."
are only shot for this: windows whose screenshot is taken at 100%, once more at 150%; such a screenshot is deleted once it is in its picture.

    python Tests/Screenshots/MakeHighlights.py                   the still pictures, from docs/images/screenshots (after RoundCorners.py)
    python Tests/Screenshots/MakeHighlights.py <frame folder>    one animation (MakeDemos.ps1), named after the scene without "demo-" / "highlight-"
"""
import re
import sys
from pathlib import Path

from PIL import Image, ImageChops, ImageFilter

from MakeDemo import BACKDROP, CORNER, background, load_frames, save, window_box
from RoundCorners import round_image

SIZE = (1200, 850)
MARGIN_X, MARGIN_Y = 75, 56                                              # the background left around the largest window
SHADOW_BLUR, SHADOW_OFFSET, SHADOW_OPACITY = 27, 15, 110                 # as in the animations at 150%
IMAGES = Path(__file__).resolve().parents[2] / "docs" / "images"
SHOTS, OUT = IMAGES / "screenshots", IMAGES / "highlights"
STILLS = ["search", "actions", "actions-file-type", "screenshot-marks", "screenshot-recording", "files", "filetype", "pinyin", "windows",
          "menu-search", "websearch", "script-filter", "highlight-appearance"]


def picture_name(scene):
    return re.sub("^(demo|highlight)-", "", scene) + ".png"


def on_background(windows):
    """The pictures for these images of a window (RGBA, all one size): scaled alike and in the same place, so an animation doesn't jump"""
    width, height = windows[0].size
    scale = min(1, (SIZE[0] - 2 * MARGIN_X) / width, (SIZE[1] - 2 * MARGIN_Y) / height)
    size = (round(width * scale), round(height * scale))
    left, top = (SIZE[0] - size[0]) // 2, (SIZE[1] - size[1]) // 2
    plain = background(SIZE).convert("RGBA")
    pictures = []
    for window in windows:
        window = window if size == window.size else window.resize(size, Image.LANCZOS)
        shadow = Image.new("RGBA", SIZE, (0, 0, 0, 0))
        shadow.paste((0, 0, 0, 255), (left, top + SHADOW_OFFSET), window.getchannel("A").point(lambda v: v * SHADOW_OPACITY // 255))
        picture = Image.alpha_composite(plain, shadow.filter(ImageFilter.GaussianBlur(SHADOW_BLUR)))
        picture.alpha_composite(window, (left, top))
        pictures.append(picture.convert("RGB"))
    return pictures


def cut_out(images, several):
    """The windows of the frames without the plain backdrop, as RGBA images of one size (the area any window covers in any frame)"""
    boxes = [window_box(image) or (0, 0, image.width, image.height) for image in images]
    left, top, right, bottom = min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes)
    windows = []
    for image, box in zip(images, boxes):
        if several:                                                      # a dialog and its panel, Notepad and the search window: the backdrop between them goes too
            window = image.crop((left, top, right, bottom))
            window.putalpha(ImageChops.difference(window, Image.new("RGB", window.size, BACKDROP)).convert("L").point(lambda v: 255 if v > 8 else 0))
        else:
            window = Image.new("RGBA", (right - left, bottom - top), (0, 0, 0, 0))
            window.paste(round_image(image.crop(box), CORNER), (box[0] - left, box[1] - top))
        windows.append(window)
    return windows


def same(path, picture):
    """Whether the file already shows this picture: left alone then, so a run that shot other scenes doesn't change it"""
    if not path.exists():
        return False
    with Image.open(path) as old:
        return old.size == picture.size and max(high for low, high in ImageChops.difference(old.convert("RGB"), picture).getextrema()) <= 2


def main(frame_dir=None):
    OUT.mkdir(exist_ok=True)
    if frame_dir:
        frame_dir = Path(frame_dir)
        entries = load_frames(frame_dir)
        save(on_background(cut_out([entry[0] for entry in entries], (frame_dir / "windows").exists())), entries, OUT / picture_name(frame_dir.name))
        return
    count = 0
    for scene in STILLS:
        shot = SHOTS / f"{scene}.png"
        if not shot.exists():                                            # a "highlight-..." scene that wasn't shot this time
            if not scene.startswith("highlight-"):
                raise SystemExit(f"{shot} is missing")
            continue
        with Image.open(shot) as image:
            picture = on_background([image.convert("RGBA")])[0]
        if not same(OUT / picture_name(scene), picture):
            picture.save(OUT / picture_name(scene), optimize=True)
            count += 1
        if scene.startswith("highlight-"):
            shot.unlink()
    print(f"{count} highlight picture(s) made in {OUT}")


if __name__ == "__main__":
    main(*sys.argv[1:2])
