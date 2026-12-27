**English** · [中文](Screenshots-zh)

# Screenshots

Capture an area, a window or the whole screen, draw on it, then copy, save or pin it. Long screenshots, screen recording (MP4 / GIF) and reading the text in a picture are built in too. Everything stays on this PC: nothing is uploaded.

## Starting
- **Hotkey**: Preferences → Screenshots → **Hotkey**, `PrintScreen` by default (clear it to leave that key to Windows or another program). It works also while "Use the Print screen key to open screen capture" is on in Windows Settings → Accessibility → Keyboard. In front of a program running as administrator Windows' own screenshot opens, unless ALTRun runs as administrator too. If a **custom command** or a script has this key as well, that one runs; delete it or give it another key, and the key takes screenshots again
- **Keyword**: `screenshot ` lists every screenshot command (a shorter one, such as `cap`, can be set in Preferences)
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
| Drag | An area; the magnifier shows the exact pixel. Near the edge of a window (8 pixels) the outline goes to it; not while `Alt` is held |
| Click | The outlined window; the mouse wheel goes to the whole monitor |
| Middle button | Pins the outlined window on the screen at once |
| `Enter` / `Ctrl+A` | The monitor the mouse is on / every monitor |
| `R` | The last area |
| `F` | Draw any shape by hand, and back to rectangles |
| Arrow keys, with `Shift` | Move the mouse 1 pixel, 10 pixels |
| `C` | Copy the color under the mouse (`#3366CC`) |
| `Esc` or right click | Cancel |

Hold `Ctrl` while letting go of the mouse to copy at once instead of adjusting (with **Next step** set to "Copy at once" it is the other way round).

**Detect** is what a click takes:

| Choice | What is outlined |
|---|---|
| Windows (default) | The whole window |
| Also controls | Buttons, lists and other controls in a window; the wheel goes to what is around it (a larger control, the window, the monitor) and back in. The outline goes to the edges of controls too |
| Nothing | Nothing: a click takes no picture, only dragging does |

Some programs (browsers, Office...) draw their buttons themselves, where Windows can't see them; only larger areas are found there.

## Adjusting and drawing
The outline stays and a bar appears below it.

- **Outline**: drag an edge or a corner; drag inside to move it; drag outside to choose again. Arrow keys move it 1 pixel (`Ctrl`: 10), with `Shift` they move its right and bottom edge
- **Tools**: rectangle, rounded rectangle, ellipse, line, arrow, pen, highlighter, text, numbers (1, 2, 3...), mosaic and blur. A second row has the width and color, and whether a shape is filled; the wheel changes the width too. `Shift` makes squares, circles and straight lines. The color and width are remembered
- **Text**: click where it should start and type. `Enter` starts a new line; click beside it (or `Ctrl+Enter`) when done. Double-click a text to change it
- **Hide e-mails and phone numbers** (off by default, in Preferences → Screenshots): looks for them as soon as an area is chosen and puts a mosaic over each (it reads the text offline, about 2 seconds); you can draw meanwhile. Copying, saving or pinning before that waits for it, and another area is looked at again. To show one after all, click its mosaic and press `Delete`. It can miss some or take something else for one, so look before you send the picture. Long screenshots and recordings aren't covered
- **Change a mark**: with no tool chosen (click the tool again, or `Esc`), drag a mark to move it, `Delete` removes it, a color or width in the bar changes it
- `Ctrl+Z` / `Ctrl+Y` undo and redo

| Finish with | |
|---|---|
| `Enter`, double-click, `Ctrl+C` or ✓ | Copy |
| `Ctrl+S` or the disk | Save as PNG, JPG or BMP |
| The pin or the middle button | Keep it in front of the other windows (**Middle button** can also save, read the text or do nothing) |
| OCR | Copy its text |
| The up-down arrows / the camera | Long screenshot / record this area |

A copied screenshot is in the [clipboard history](Clipboard) too. When another program keeps the clipboard busy, ALTRun waits up to 3 seconds and then asks whether to try again; the picture isn't lost.

Three more steps can follow by themselves, all off by default, in Preferences → Screenshots:

| Setting | |
|---|---|
| Paste after copying | Goes back to the window you came from and presses `Ctrl+V` once; not on the desktop or the taskbar |
| Also pin after copying | Copies it and keeps one in front of the other windows, see [Pinned pictures](#pinned-pictures) |
| Copy the saved file | The saved file can be pasted as an attachment or into a folder |

A long screenshot is only copied, not pasted or pinned.

## The bar after a screenshot
When a picture was copied without the step **Adjust and draw**, a small bar comes up beside it for a few seconds: it says that the picture was copied and its size, and has buttons to save it, pin it, read its text, or close the bar.

| | The bar |
|---|---|
| **Next step** is **Copy at once** (or `Ctrl` held while letting go), "Screenshot: Whole Monitor" | Save, pin, read text, close |
| A long screenshot | The same |
| A recording | Open its folder, close |
| Copied from **Adjust and draw** with `Enter` or ✓ | None: the buttons were there before |

It goes away after 5 seconds (Preferences → Screenshots → **Bar stays (s)**, 1 to 60), and stays while the mouse is on it.

## Where they are saved
Preferences → Screenshots → **Save in**: choose a place, type one, or pick a folder with `...`. With the mouse on the box you see the folder on this PC:

| Written as | Folder |
|---|---|
| `%USERPROFILE%\Pictures\Screenshots` (default) | Windows' Pictures folder. If OneDrive backs it up, the place in OneDrive is shown here |
| `%OneDrive%\Screenshots` | OneDrive, the screenshots of all your PCs together |
| `%OneDrive%\Screenshots-%COMPUTERNAME%` | OneDrive, a folder for each PC |
| `%OneDriveCommercial%\Screenshots` | The OneDrive of work or school; listed when it isn't the same one |
| `D:\Shots` | Any folder |

Written with environment variables, one setting works on every PC. If this PC doesn't have the variable (no OneDrive, for example), the text turns red and the default is used. A folder that isn't there yet is made; if its drive is missing (a USB drive that isn't plugged in), files go to the default folder. Screenshots already taken aren't moved when you change it. Recordings go there too.

## File names
In **File name**, these are replaced:

| Write | To get |
|---|---|
| `{yyyy}` `{MM}` `{dd}` `{HH}` `{mm}` `{ss}` | Year, month, day, hour, minute, second; also together: `{yyyy-MM-dd}`, `{HHmmss}` |
| `{date}` / `{time}` | `2027-01-15` / `16-30-05` |
| `{window}` | The title of the window in the picture (at most 60 characters) |
| `{size}` | The size, for example `800x600` |

| Example | File |
|---|---|
| `Screenshot_{yyyyMMdd}_{HHmmss}` (default) | `Screenshot_20270115_163005.png` |
| `Plan_{yyyy-MM-dd}_{HHmm}` | `Plan_2027-01-15_1630.png` |
| `{window} {size}` | `Price list 800x600.png` |

Characters a file name can't have (`\ / : * ? " < > |`) become `-`. If there is a file of that name already, `_2`, `_3`... is added; nothing is overwritten. Recordings are named the same way.

## Pinned pictures
| Do this | |
|---|---|
| Drag / wheel / `Ctrl`+wheel | Move / size / opacity |
| `1` `2` / `3` `4` | Turn left, right / mirror, flip |
| `Ctrl+C` / `Ctrl+S` | Copy / save |
| `Shift`+double-click | Small, and back |
| Double-click or `Esc` | Close |
| Right click | All of these, read the text, let clicks through |

**Let Clicks Through** sends the mouse to the window under the picture, for example to trace over it. Run "Let Pinned Pictures Be Clicked Again" to get it back. With **Clicks go through pins** in Preferences → Screenshots every new pinned picture starts that way. That box is a switch for the pictures on the screen too: it is ticked while one of them lets clicks through, and changing it (**Apply** or **OK**) is for all of them at once.

## Long screenshots
Choose the part that scrolls, without its scroll bar if you can. ALTRun turns the wheel, waits until the page is still, and adds the new rows; a heading that stays at the top is kept only once. It ends at the bottom, at the longest length (**Longest (px)**, 20000), or with the stop button or `Esc`; what it has by then is copied. Don't use the mouse meanwhile. Pages with moving pictures or videos in them may not join.

## Recording
The red frame and the bar aren't in the recording. The stop button ends it: the file is saved in the screenshots folder and copied, so it can be pasted into a chat or a folder. There is no sound. MP4 is smaller and smoother; GIF (at most 10 pictures a second) plays everywhere. Windows N editions need the Media Feature Pack for MP4.

## Reading text
Uses Windows' own text recognition, offline; a language needs its pack in Windows Settings → Time & language → Language. ALTRun calls it directly, without saving the picture. With [OCR.ahk](https://zhugecaomao.github.io/ALTRun/#scripts) from the script library in the Scripts folder and your key for its online recognition (`VOLC_AK`, `VOLC_SK` in Preferences → Variables), that script reads online instead.

## Settings
Preferences → **Screenshots**; in `ALTRun.json` under `Features.Screenshot`:

| Setting | Default | |
|---|---|---|
| `Enabled`, `Hotkey`, `Keyword` | 1, `PrintScreen`, `screenshot` | |
| `AfterChoosing` (**Next step**) | `adjust` | `copy`: copied at once |
| `OutlineColor`, `OutlineWidth` | `0078D7`, 2 | Any color as `RRGGBB` |
| `Dim` | 45 | How much the screen is darkened, in % |
| `Delay` | 3 | Seconds |
| `Detect` | `window` | `controls`: also the controls in a window; `off`: nothing |
| `Snap` | 1 | The outline goes to the edges of windows while dragging |
| `Middle` | `pin` | The middle button: `pin`, `save`, `ocr` or `off` |
| `Magnifier`, `Cursor` | 1, 0 | The mouse pointer in the picture |
| `Folder`, `FileName` | empty, `Screenshot_{yyyyMMdd}_{HHmmss}` | Empty: Pictures\Screenshots. `%OneDrive%\Screenshots` = OneDrive. See [Where they are saved](#where-they-are-saved) and [File names](#file-names) |
| `Format`, `JpegQuality` | `png`, 90 | `png`, `jpg` or `bmp` |
| `AutoSave`, `CopyFile` | 0, 0 | Save every screenshot without asking; copy the file after saving it |
| `PasteAfter`, `PinAfter` | 0, 0 | After copying: paste into the last window; also pin it |
| `BarSeconds` (**Bar stays (s)**) | 5 | Seconds, see [The bar after a screenshot](#the-bar-after-a-screenshot) |
| `RecordFormat`, `RecordFps` (**Frames/s**), `RecordCursor` | `mp4`, 15, 1 | |
| `Border` | 0 | A border around the picture that is copied or saved, in the color and width of the outline (`OutlineColor`, `OutlineWidth`). It is added outside, so the picture gets that much larger. Not for a shape drawn by hand, pinned pictures (they have `PinBorder`) and text recognition |
| `HidePrivate` | 0 | Hide e-mail addresses and phone numbers by itself |
| `PinOpacity`, `PinBorder` | 100, 1 | |
| `PinThrough` | 0 | Clicks go through every new pinned picture, see [Pinned pictures](#pinned-pictures) |
| `ScrollMax` (**Longest (px)**) | 20000 | The longest long screenshot, in pixels |

## When something goes wrong
- **It doesn't react**: press the hotkey again; a screenshot that hangs is ended and a new one starts. ALTRun itself isn't affected
- **A program running as administrator is in front**: the hotkey may not reach ALTRun
- **Black areas**: protected videos can't be captured
- **Colors too bright on an HDR screen**: HDR isn't converted
