**English** · [中文](Screenshots-zh)

# Screenshots

Capture an area, a window or the whole screen, draw on it, then copy, save or pin it. Long screenshots, screen recording (MP4 / GIF) and reading the text in a picture are built in too. Everything stays on this PC: nothing is uploaded.

## Starting
- **Hotkey**: Preferences → Screenshots → **Hotkey**, `PrintScreen` by default (clear it to leave that key to Windows or another program). It works also while "Use the Print screen key to open screen capture" is on in Windows Settings → Accessibility → Keyboard. In front of a program running as administrator Windows' own screenshot opens, unless ALTRun runs as administrator too
- **Keyword**: `cap ` lists every screenshot command
- Each command below can have a hotkey of its own: Preferences → Hotkeys → **Add...** and choose it as the action

| Command | Does |
|---|---|
| Screenshot | Choose an area, a window or a control |
| Screenshot: Whole Monitor | The monitor the mouse is on, at once |
| Screenshot: Last Area Again | The same area as last time |
| Screenshot: Any Shape | Draw around what you want; the rest is white |
| Screenshot: After a Delay | After 3 seconds (**Delay**), for menus and tooltips that close when you press a key |
| Long Screenshot | Choose an area; it scrolls down by itself and joins the pictures |
| Record the Screen | Choose an area; recorded as MP4 or GIF |
| Read Text on the Screen (OCR) | Choose an area; its text is copied |
| Screenshot and Pin It | Choose an area; it stays in front of the other windows |
| Pin the Clipboard on the Screen | The picture, text or color (`#FF8800`) on the clipboard |
| Let Pinned Pictures Be Clicked Again / Close All Pinned Pictures | See [Pinned pictures](#pinned-pictures) |

## Choosing
The screen stops as it is, open menus too.

| Do this | To choose |
|---|---|
| Drag | An area; the magnifier shows the exact pixel |
| Click | The outlined control or window; the mouse wheel goes to the window around it or the control inside it |
| `Enter` / `Ctrl+A` | The monitor the mouse is on / every monitor |
| `R` | The last area |
| `F` | Draw any shape by hand, and back to rectangles |
| Arrow keys, with `Shift` | Move the mouse 1 pixel, 10 pixels |
| `C` | Copy the color under the mouse (`#3366CC`) |
| `Esc` or right click | Cancel |

Hold `Ctrl` while letting go of the mouse to copy at once, without the next step (with **After choosing** set to "Copy at once" it is the other way round).

## Adjusting and drawing
The outline stays and a bar appears below it.

- **Outline**: drag an edge or a corner; drag inside to move it; drag outside to choose again. Arrow keys move it 1 pixel (`Ctrl`: 10), with `Shift` they move its right and bottom edge
- **Tools**: rectangle, rounded rectangle, ellipse, line, arrow, pen, highlighter, text, numbers (1, 2, 3...), mosaic and blur. A second row has the width and color, and whether a shape is filled; the wheel changes the width too. `Shift` makes squares, circles and straight lines. The color and width are remembered
- **Text**: click where it should start and type. `Enter` starts a new line; click beside it (or `Ctrl+Enter`) when done. Double-click a text to change it
- **Hide private data** (off by default: Preferences → Screenshots → **Button to hide e-mails and phones**): a button after Blur looks for e-mail addresses and phone numbers and puts a mosaic over them (it reads the text offline, about 2 seconds). It can miss some, so look before you send the picture
- **Change a mark**: with no tool chosen (click the tool again, or `Esc`), drag a mark to move it, `Delete` removes it, a color or width in the bar changes it
- `Ctrl+Z` / `Ctrl+Y` undo and redo

| Finish with | |
|---|---|
| `Enter`, double-click, `Ctrl+C` or ✓ | Copy |
| `Ctrl+S` or the disk | Save as PNG, JPG or BMP |
| Pin | Keep it in front of the other windows |
| OCR | Copy its text |
| The up-down arrows / the camera | Long screenshot / record this area |

A copied screenshot is in the [clipboard history](Clipboard) too.

## Pinned pictures
| Do this | |
|---|---|
| Drag / wheel / `Ctrl`+wheel | Move / size / opacity |
| `1` `2` / `3` `4` | Turn left, right / mirror, flip |
| `Ctrl+C` / `Ctrl+S` | Copy / save |
| `Shift`+double-click | Small, and back |
| Double-click or `Esc` | Close |
| Right click | All of these, read the text, let clicks through |

**Let Clicks Through** sends the mouse to the window under the picture, for example to trace over it. Run "Let Pinned Pictures Be Clicked Again" to get it back.

## Long screenshots
Choose the part that scrolls, without its scroll bar if you can. ALTRun turns the wheel, waits until the page is still, and adds the new rows; a heading that stays at the top is kept only once. It ends at the bottom, at the longest length (**Longest**, 20000 pixels), or with the stop button or `Esc`; what it has by then is copied. Don't use the mouse meanwhile. Pages with moving pictures or videos in them may not join.

## Recording
The red frame and the bar aren't in the recording. The stop button ends it: the file is saved in the screenshots folder and copied, so it can be pasted into a chat or a folder. There is no sound. MP4 is smaller and smoother; GIF (at most 10 pictures a second) plays everywhere. Windows N editions need the Media Feature Pack for MP4.

## Reading text
Uses Windows' own text recognition, offline; a language needs its pack in Windows Settings → Time & language → Language. With [OCR.ahk](https://zhugecaomao.github.io/ALTRun/#scripts) from the script library in the Scripts folder, that is used instead (it can also read online with your own key).

## Settings
Preferences → **Screenshots**; in `ALTRun.json` under `Features.Screenshot`:

| Setting | Default | |
|---|---|---|
| `Enabled`, `Hotkey`, `Keyword` | 1, `PrintScreen`, `cap` | |
| `AfterChoosing` | `adjust` | `copy`: copied at once |
| `OutlineColor`, `OutlineWidth` | `0078D7`, 2 | Any color as `RRGGBB` |
| `Dim` | 45 | How much the screen is darkened, in % |
| `Delay` | 3 | Seconds |
| `Controls` | 1 | 0: a click takes only whole windows |
| `Magnifier`, `Cursor` | 1, 0 | The mouse pointer in the picture |
| `Folder`, `Prefix` | empty, `screenshot` | Empty: Pictures\Screenshots. Files are named `screenshot_20270101_093000.png` |
| `Format`, `JpegQuality` | `png`, 90 | `png`, `jpg` or `bmp` |
| `AutoSave` | 0 | Save every screenshot without asking |
| `BarSeconds` | 5 | How long the bar stays beside a copied screenshot |
| `RecordFormat`, `RecordFps`, `RecordCursor` | `mp4`, 15, 1 | |
| `HidePrivate` | 0 | 1: the button that hides e-mail addresses and phone numbers |
| `PinOpacity`, `PinBorder` | 100, 1 | |
| `ScrollMax` | 20000 | The longest long screenshot, in pixels |

## When something goes wrong
- **It doesn't react**: press the hotkey again; a screenshot that hangs is ended and a new one starts. ALTRun itself isn't affected
- **A program running as administrator is in front**: the hotkey may not reach ALTRun
- **Black areas**: protected videos can't be captured
- **Colors too bright on an HDR screen**: HDR isn't converted
