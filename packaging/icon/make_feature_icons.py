"""Draw feature icons for Resources/Icons (16-256 px), in the flat style of the others there.

    python packaging/icon/make_feature_icons.py [name...]      (needs Pillow; no name = all of them)

Icons:
    Sync    two white arrows going round on a blue disc (Folder Sync in the search results)
    Copy    a white sheet with lines over a blue one (Copy Path / Copy File in the actions panel)
    Cut     scissors with blue handles (Cut File in the actions panel)
    Hidden  a crossed-out eye on a gray disc (the badge of a hidden window, as Pinned.ico)
    HideWindow, ShowWindow    a window with that eye, or an open one on a green disc, at its corner
    SwitchWindow    two windows, one over the other

Like make_icon.py, everything is drawn from simple shapes (no fonts, no third-party artwork), and
small sizes get thicker strokes instead of being scaled down from the large one. A feature icon of
our own looks the same on every Windows version: the icon numbers inside imageres.dll are not stable
(the "sync" icon there turned into a printer on another Windows build).
"""
import math
import os
import sys

from PIL import Image, ImageChops, ImageDraw

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_icon import SIZES, SS, write_ico   # noqa: E402  (same folder)


def disc(n, color):
    img = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    ImageDraw.Draw(img).ellipse([0, 0, n - 1, n - 1], fill=color)
    return img


def arrow_arc(draw, c, r, start, end, width, head, fill):
    """Arc from start to end degrees (clockwise, 0 = 3 o'clock) with an arrowhead at the end."""
    draw.arc([c - r, c - r, c + r, c + r], start, end, fill=fill, width=int(width))
    t = math.radians(end)
    px, py = c + r * math.cos(t), c + r * math.sin(t)          # the arc's end
    tx, ty = -math.sin(t), math.cos(t)                         # going on clockwise
    nx, ny = math.cos(t), math.sin(t)                          # outwards
    tip = (px + tx * head, py + ty * head)
    draw.polygon([tip, (px + nx * head * 0.8, py + ny * head * 0.8), (px - nx * head * 0.8, py - ny * head * 0.8)], fill=fill)


def design_sync(n, weight):
    img = disc(n, (2, 132, 199, 255))
    d = ImageDraw.Draw(img)
    c, r = n / 2, n * 0.27
    width, head = n * 0.085 * weight, n * 0.15 * min(weight, 1.25)
    arrow_arc(d, c, r, 195, 320, width, head, 'white')         # over the top, to the right
    arrow_arc(d, c, r, 15, 140, width, head, 'white')          # under the bottom, to the left
    return img


BLUE, DARK_BLUE, GRAY = (59, 130, 246, 255), (29, 99, 196, 255), (148, 163, 184, 255)   # as Clipboard.ico
STEEL = (100, 116, 139, 255)                                       # the blades: a mid gray, seen on light and dark themes


def design_copy(n, weight):
    img = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    border, radius = n * 0.05 * weight, n * 0.08
    d.rounded_rectangle([n * 0.12, n * 0.04, n * 0.64, n * 0.70], radius, fill=BLUE, outline=DARK_BLUE, width=int(border))
    d.rounded_rectangle([n * 0.34, n * 0.28, n * 0.88, n * 0.96], radius, fill='white', outline=DARK_BLUE, width=int(border))
    line = n * 0.06 * weight
    for y, right in ((0.48, 0.76), (0.62, 0.76), (0.76, 0.66)):
        d.line([(n * 0.46, n * y), (n * right, n * y)], fill=GRAY, width=int(line))
        for x in (0.46, right):                                    # round ends
            d.ellipse([n * x - line / 2, n * y - line / 2, n * x + line / 2, n * y + line / 2], fill=GRAY)
    return img


def design_cut(n, weight):
    img = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    blade = n * 0.13 * weight
    for (x0, y0), (x1, y1) in (((0.33, 0.68), (0.74, 0.06)), ((0.67, 0.68), (0.26, 0.06))):
        d.line([(n * x0, n * y0), (n * x1, n * y1)], fill=STEEL, width=int(blade))
        d.ellipse([n * x1 - blade / 2, n * y1 - blade / 2, n * x1 + blade / 2, n * y1 + blade / 2], fill=STEEL)
    pin = n * 0.04 * max(weight, 1.2)
    d.ellipse([n * 0.5 - pin, n * 0.43 - pin, n * 0.5 + pin, n * 0.43 + pin], fill='white')
    r, ring = n * 0.205, n * 0.10 * weight
    for cx in (0.25, 0.75):
        c = (n * cx, n * 0.775)
        d.ellipse([c[0] - r, c[1] - r, c[0] + r, c[1] + r], fill=BLUE)
        d.ellipse([c[0] - r + ring, c[1] - r + ring, c[0] + r - ring, c[1] + r - ring], fill=(0, 0, 0, 0))
    return img


GREEN = (15, 159, 110, 255)


def eye(n, weight, color, crossed):
    """A white eye on a disc: the part two circles share, its pupil in the disc's color; crossed: a stroke through it, with a gap beside it."""
    img = disc(n, color)
    c, half, height = n / 2, n * 0.35, n * 0.235                   # half its width, half its height
    r = (half * half + height * height) / (2 * height)
    lens = None
    for cy in (c + r - height, c - r + height):
        mask = Image.new('L', (n, n), 0)
        ImageDraw.Draw(mask).ellipse([c - r, cy - r, c + r, cy + r], fill=255)
        lens = mask if lens is None else ImageChops.multiply(lens, mask)
    img.paste('white', (0, 0, n, n), lens)
    d = ImageDraw.Draw(img)
    pupil = n * 0.125
    d.ellipse([c - pupil, c - pupil, c + pupil, c + pupil], fill=color)
    if crossed:
        width, a, b = n * 0.085 * weight, n * 0.25, n * 0.77
        reach = n * 0.04                                           # the gap goes on past the stroke's ends
        d.line([(a - reach, b + reach), (b + reach, a - reach)], fill=color, width=int(width + n * 0.12))
        d.line([(a, b), (b, a)], fill='white', width=int(width))
        for x, y in ((a, b), (b, a)):
            d.ellipse([x - width / 2, y - width / 2, x + width / 2, y + width / 2], fill='white')
    return img


def design_hidden(n, weight):
    return eye(n, weight, STEEL, True)


def window_with(n, weight, color, crossed):
    img = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    border, radius = n * 0.05 * weight, n * 0.08
    d.rounded_rectangle([n * 0.03, n * 0.08, n * 0.91, n * 0.80], radius, fill='white', outline=DARK_BLUE, width=int(border))
    d.rounded_rectangle([n * 0.03 + border, n * 0.08 + border, n * 0.91 - border, n * 0.30], radius * 0.5, fill=BLUE)
    dot = n * 0.03 * weight
    for x in (0.18, 0.30):
        d.ellipse([n * x - dot, n * 0.205 - dot, n * x + dot, n * 0.205 + dot], fill='white')
    line = n * 0.06 * weight
    for y, right in ((0.44, 0.52), (0.60, 0.36)):
        d.line([(n * 0.18, n * y), (n * right, n * y)], fill=GRAY, width=int(line))
        for x in (0.18, right):                                    # round ends
            d.ellipse([n * x - line / 2, n * y - line / 2, n * x + line / 2, n * y + line / 2], fill=GRAY)
    size = int(n * 0.56)
    left, gap = n - size, n * 0.05
    d.ellipse([left - gap, left - gap, n + gap, n + gap], fill=(0, 0, 0, 0))   # cut out around the eye: it fits any background
    badge = eye(size, weight, color, crossed)
    img.paste(badge, (left, left), badge)
    return img


def design_hide_window(n, weight):
    return window_with(n, weight, STEEL, True)


def design_show_window(n, weight):
    return window_with(n, weight, GREEN, False)


def design_switch_window(n, weight):
    img = Image.new('RGBA', (n, n), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    border, radius = n * 0.05 * weight, n * 0.08

    def window(left, top, right, bottom, fill):
        d.rounded_rectangle([n * left, n * top, n * right, n * bottom], radius, fill=fill, outline=DARK_BLUE, width=int(border))
        d.rounded_rectangle([n * left + border, n * top + border, n * right - border, n * (top + 0.19)], radius * 0.5, fill=BLUE)

    window(0.03, 0.06, 0.70, 0.62, (219, 234, 254, 255))           # the one behind: light blue
    gap = n * 0.05
    d.rounded_rectangle([n * 0.30 - gap, n * 0.36 - gap, n * 0.97 + gap, n * 0.94 + gap], radius + gap, fill=(0, 0, 0, 0))   # cut out: it fits any background
    window(0.30, 0.36, 0.97, 0.94, 'white')
    return img


DESIGNS = {'Sync': design_sync, 'Copy': design_copy, 'Cut': design_cut, 'Hidden': design_hidden, 'HideWindow': design_hide_window,
           'ShowWindow': design_show_window, 'SwitchWindow': design_switch_window}


def render(design, size):
    weight = 1.45 if size <= 16 else 1.3 if size <= 24 else 1.15 if size <= 40 else 1.0
    big = DESIGNS[design](size * SS, weight)
    return big.resize((size, size), Image.LANCZOS)


def main():
    names = sys.argv[1:] or list(DESIGNS)
    root = os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..'))
    for name in names:
        path = os.path.join(root, 'Resources', 'Icons', name + '.ico')
        write_ico([render(name, s) for s in SIZES], path)
        print('%s (%s px)' % (path, ', '.join(map(str, SIZES))))


if __name__ == '__main__':
    main()
