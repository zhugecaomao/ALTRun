**English** · [中文](Screenshots-zh)

# Screenshots

Capture an area, a window or the whole screen, draw on it, then copy, save or pin it. Long screenshots, screen recording (MP4 / GIF) and reading the text in a picture are built in too. Everything stays on this PC: nothing is uploaded.

Every key at a glance: [All keys](#all-keys).

## Starting
- **Hotkey**: Preferences → Screenshots → **Hotkey**, `PrintScreen` by default (clear it to leave that key to Windows or another program). It works also while "Use the Print screen key to open screen capture" is on in Windows Settings → Accessibility → Keyboard. In front of a program running as administrator Windows' own screenshot opens, unless ALTRun runs as administrator too. If a **custom command** or a script has this key as well, that one runs; delete it or give it another key, and the key takes screenshots again
- **Keyword**: `ss ` lists every screenshot command (another one can be set in Preferences)
- Each command below can have a hotkey of its own: Preferences → Hotkeys → **Add...** and choose it as the action

| Command | Does |
|---|---|
| Screenshot | Choose an area, a window or a control |
| Screenshot: Whole Monitor | The monitor the mouse is on, at once |
| Screenshot: Last Area Again | The same area as last time |
| Screenshot: Any Shape | Draw around what you want; the rest is white |
| Screenshot: After a Delay | After 3 seconds (**Delay**), for menus and tooltips that close when you press a key. The seconds are counted down at the top of the screen the mouse is on, `Esc` cancels |
| Long Screenshot | Choose an area; it scrolls down by itself and joins the pictures |
| Record the Screen | Choose an area; recorded as MP4 or GIF |
| Read Text on the Screen (OCR) | Choose an area; its text is copied |
| Screenshot and Pin It | Choose an area; it stays in front of the other windows |
| Pin the Clipboard on the Screen | The picture, text or color (`#FF8800`) on the clipboard |
| Let Pinned Pictures Be Clicked Again / Close All Pinned Pictures | See [Pinned pictures](#pinned-pictures) |
| Open the Screenshots Folder | The folder set in [Folder](#where-they-are-saved) |

## Choosing
The screen stops as it is, open menus too.

| Do this | To choose |
|---|---|
| Drag | An area; the magnifier shows the exact pixel. With **Snap to window edges** turned on (off by default) the outline goes to the edge of a window or the monitor that is near (8 pixels, more on a scaled display); not while `Alt` is held |
| Click | The outlined window; the mouse wheel goes to the whole monitor |
| Middle button | Pins the outlined window on the screen at once; **Middle click** can also save it, read its text or do nothing |
| `Enter` / `Ctrl+A` | The monitor the mouse is on / every monitor |
| `R` | The last area |
| `F` | Draw any shape by hand, and back to rectangles; a notice low on the screen says which. The magnifier names the key: **F: draw any shape**, then **F: rectangles again**. To start like that at once, run "Screenshot: Any Shape". Once an area is chosen and the bar is there, `F` [pins it](#adjusting-and-drawing) |
| Arrow keys, with `Shift` | Move the mouse 1 pixel, 10 pixels |
| `C` | Copy the color under the mouse (`#3366CC`); a notice low on the screen says so |
| `Esc` or right click | Cancel |

What comes next is set in Preferences → Screenshots → Capture → **After choosing**. Hold `Ctrl` as you let go of the mouse to use the other one, just this once:

| After choosing | Let go | Let go with `Ctrl` held |
|---|---|---|
| Adjust and draw (default) | The toolbar comes, to change the outline and draw | Copied at once |
| Copy at once | Copied at once | The toolbar comes, to change the outline and draw |

`Ctrl` counts at the moment you let go: press it before or during the drag, and keep it down until then. It works the same when you click a window.

**Click selects** is what a click takes:

| Choice | What is outlined |
|---|---|
| Window (default) | The whole window |
| Window or control | Buttons, lists and other controls in a window; the wheel goes to what is around it (a larger control, the window, the monitor) and back in. With **Snap to window edges** on, the outline goes to the edges of controls too |
| Nothing | Nothing: a click takes no picture, only dragging does |

Some programs (browsers, Office...) draw their buttons themselves, where Windows can't see them; only larger areas are found there.

## Adjusting and drawing
The outline stays and a bar appears below it. Rest the mouse on a button: below the bar you see its name and its key; on the button the middle button of the mouse stands for (**Middle click**, the pin unless you change it), that too.

- **Outline**: it now has eight cream handles, larger at the corners. Drag a handle to change its size, the outline between the handles to move it (the mouse becomes four arrows there); drag outside to choose again. Dragging inside doesn't move it, so a mark that is missed by a little stays where it is, and so does the area. A side shorter than 32 pixels (more on a scaled display) has no handle in its middle, so that some of it is left to move the area by. Arrow keys move it 1 pixel (`Ctrl`: 10), with `Shift` they move its right and bottom edge
- **Tools**: rectangle, rounded rectangle, ellipse, cloud, line, arrow, pen, highlighter, text, numbers (1, 2, 3...), mosaic, blur and spotlight. A second row has the width and color, for a shape one for its border and one for its inside; the wheel changes the width too. For mosaic and blur it has three sizes instead (small, medium, large; medium at first): they are remembered apart from the width, so a thin line doesn't make the squares fine. `Shift` makes squares, circles and straight lines. What you choose in the second row is remembered
- **The second row**: its buttons depend on the tool

  | Button | For | What it does |
  |---|---|---|
  | Width | All but mosaic, blur and spotlight | Thin, medium, thick; the wheel changes it by 1, up to 40. For a text or number it is the size of the letters |
  | Border / Inside | Rectangle, rounded rectangle, ellipse, cloud | What the colors and the opacity to the right are for: the border (the thick ring) or the inside (the square in a thin one). Both show the color they have now, with a red line across when there is none. See **Border and inside** below |
  | Color | All but mosaic, blur and spotlight | Eight, or **More colors...**. For a border or inside also none (white with a red line across) |
  | Opacity (`100%`) | All but mosaic, blur and spotlight | Each click goes on: 100%, 75%, 50%, 25%, then 100% again; `Ctrl`+wheel changes it by 10%, down to 10%. The button is highlighted while it isn't 100%. What is below can be seen through it, so don't cover a password with such a mark |
  | Dashed | Rectangle, rounded rectangle, ellipse, line, arrow | Draws the line in dashes; the head of an arrow stays whole |
  | Arrowhead | Arrow | Full, outlined, of two lines, or full ones at both ends |
  | Font (`Aa`) | Text | A menu of common fonts this PC has, or **Other Font...** for a list of all of them with a sample (type the first letters to get there). The button shows the letters in the font chosen, its tip the name |
  | Look | Text | Letters only, with an outline, on a box, or in a frame; see **Text** below |
  | Size | Mosaic, blur | Small, medium, large |
  | Shape | Spotlight | A rectangle (with slightly round corners) or an ellipse |
  | How dark | Spotlight | The rest becomes 40%, 60% (at first) or 80% darker; the wheel changes it by 10%, from 10% to 90% |

- **Border and inside**: a rectangle, rounded rectangle, ellipse and cloud have a color and an opacity for each. Click the border or the inside in the second row, then a color; the opacity, also with `Ctrl`+wheel, is that of the one you clicked

  | You want | Click |
  |---|---|
  | Only a border (at first) | Inside, then none |
  | A light background with a border, the text in it still readable | Inside, yellow, then the opacity until it shows 50% or 25%. The border stays as it is |
  | Only a colored area, like a highlighter in any shape | Border, then none; inside, a color, and the opacity |
  | Something covered | Inside, a color, the opacity at `100%` |

  A shape always has at least one of them. If you take away the border of one that isn't filled, it is filled with the color of the border; if you take away the inside of one without a border, the border is back. With **Border** none the opacity is that of the inside. Both are remembered for the next shape, also in the next screenshot, and can be changed later for one already drawn: select it first. A click inside a filled shape selects it, without a fill only one on its border
- **Cloud**: the revision cloud of technical drawings. Drag from one corner to the other: arcs go around that rectangle, curving outwards. A thicker line has larger arcs; they stay inside the rectangle you dragged
- **Spotlight**: shows people where to look. Drag around what matters: it stays as it is, everything else in the picture gets darker, which you see already while you drag
  - Draw as many as you like, also over each other: everything inside any of them stays bright
  - Arrows, texts and all other marks keep their full color, also in the dark part, and whether you draw them before or after the spotlight. So you can point an arrow at it or write beside it
  - There is one darkness for the whole picture: changing it changes it for all spotlights. The shape is that of the next one; to change the shape of one already drawn, select it first
  - To select one with no tool chosen, click its edge (what is inside it can be clicked as usual). Then drag its handles, move it by its edge, or press `Delete`. Without a spotlight the picture is as bright as before
  - It only makes things darker: what is in the dark part can still be read. To hide something, see below
- **Hiding something for certain**: mosaic and blur make text hard to read, but short numbers have been worked out from such pictures. For a password, an account or phone number use a filled rectangle with its inside at 100% opacity
- **Text**: click where it should start and type. `Enter` starts a new line; click beside it (or `Ctrl+Enter`) when done. Double-click a text to change it. The font, look, color and size can also be changed while you type; you type on where you were

  | Look | What you get | Good for |
  |---|---|---|
  | Letters only | The letters in the color chosen | A plain background |
  | Outline | The letters in the color, with a white line around them (black for light colors such as yellow or white) | A photo or a busy background |
  | Box | A box with round corners in the color, white letters on it (black on light colors) | A title or a warning |
  | Frame | A white box with a frame and letters in the color (black for light colors) | A note beside a drawing |

  The box and frame go out a little around the letters, which stay where you typed them. While you type, the outline and frame aren't shown yet; they appear when you are done. Without a choice the text has the font of the notices of ALTRun. A font that is no longer on the PC is replaced by that one too. Font and look are remembered for the next text
- **Cover e-mail addresses and phone numbers** (off by default, in Preferences → Screenshots → Picture and file): looks for them as soon as an area is chosen and covers each with a gray block (it reads the text offline, about 2 seconds); you can draw meanwhile. Copying, saving, pinning or reading the text before that waits for it, and another area is looked at again. Text that is read (OCR) leaves out what is covered. To show one after all, click its block and press `Delete`. It can miss some or take something else for one, so look before you send the picture. Long screenshots and recordings aren't covered
- **Move it, change its size**: a mark just drawn is selected: it has a blue dashed frame and cream handles, larger at the corners (the outline of the screenshot has the same handles, but is a plain line). They are only on the screen, not in the picture. The tool stays chosen. Drag a handle to change its size, its border to move it (the arrow keys move it by 1 pixel, with `Ctrl` by 10), `Delete` removes it. Drag anywhere else to draw the next one

  | Mark | Handles |
  |---|---|
  | Rectangle, rounded rectangle, ellipse, cloud, mosaic, blur, spotlight | Eight: corners and sides (a side shorter than 32 pixels has none in its middle). `Shift` with a corner: a square or circle |
  | Line, arrow | Both ends. `Shift`: level, upright or at 45 degrees |
  | Text, number | One at the lower right: the letters become larger or smaller |
  | Pen, highlighter | None, as the next stroke often starts on the last one. They are moved by their line, with any other tool or none |

  The second row stays that of the tool: a color you click there is for the next mark, not for the one selected
- **Move an earlier mark**: with the tool still chosen, go near its border: the mouse becomes four arrows, and dragging moves that mark instead of drawing. Where it is a cross, a new one is drawn

  | What | Where you take it |
  |---|---|
  | Rectangle, rounded rectangle, ellipse, cloud, spotlight | Its border. A filled one anywhere, with no tool chosen |
  | Mosaic, blur | The edge of the block; anywhere, with no tool chosen. So you can draw and type on it with a tool |
  | Line, arrow, pen, highlighter | The line |
  | Text, number | Anywhere |

  To draw from the border of a mark, such as an arrow that starts at a box, hold `Ctrl`: marks are left alone then. The pen and the highlighter always draw, also with no key held
- **Change a mark**: with no tool chosen (click the tool again, or `Esc`), click a mark to select it: the second row shows its colors, width, opacity and so on (mosaic and blur: its size; spotlight: its shape and how dark the rest is), and what you click there changes only that, and only this mark (how dark: all spotlights). The wheel changes its width too, `Ctrl`+wheel its opacity. It has the same handles: drag them to change its size, drag it as above to move it, `Delete` removes it. What you draw next keeps the settings of the tool. A text you double-click can be changed the same way while you type
- `Ctrl+Z` / `Ctrl+Y` undo and redo

| Finish with | |
|---|---|
| `Enter`, double-click, `Ctrl+C` or ✓ | Copy |
| `Ctrl+S` or the disk | Save as PNG, JPG or BMP |
| `F`, the pin or the middle button | Keep it in front of the other windows. In a text you are typing, `F` is a letter. **Middle click** can also save, read the text or do nothing; `F` always pins |
| OCR | Copy its text |
| The up-down arrows / the camera | Long screenshot / record this area |

A copied screenshot is in the [clipboard history](Clipboard) too. When another program keeps the clipboard busy, ALTRun waits up to 3 seconds and then asks whether to try again; the picture isn't lost.

Four more steps can follow by themselves, all off by default, in Preferences → Screenshots → Afterwards:

| Setting | |
|---|---|
| After copying: Paste into the window you came from | Goes back to the window you came from and presses `Ctrl+V` once; not on the desktop or the taskbar |
| After copying: Pin to the screen | Copies it and keeps one in front of the other windows, see [Pinned pictures](#pinned-pictures). [The bar](#the-bar-after-a-screenshot) doesn't come up then |
| After saving: Copy the file | A picture you save yourself (`Ctrl+S`, the disk) is copied as a file, to paste it as an attachment or into a folder. Not the files that **Save every screenshot automatically** writes |
| After saving: Show it in its folder | Opens the folder of a saved picture in your file manager (Preferences → General → **File manager**), with the file selected if it can. Both for the ones you save yourself and for those of **Save every screenshot automatically**, then once the picture is copied and pasted |

A long screenshot is only copied, not pasted or pinned; one saved by **Save every screenshot automatically** is shown in its folder too.

## The bar after a screenshot
When a picture was copied without the step **Adjust and draw**, a small bar comes up beside it for a few seconds: it says that the picture was copied and its size, and has buttons to save it, pin it, read its text, or close the bar.

| | The bar |
|---|---|
| **After choosing** is **Copy at once** (or `Ctrl` held while letting go), "Screenshot: Whole Monitor" | Save, pin, read text, close |
| A long screenshot | The same |
| A recording | Open its folder, close |
| Copied from **Adjust and draw** with `Enter` or ✓ | None: the buttons were there before |

It goes away after 5 seconds (Preferences → Screenshots → Afterwards → **Toolbar stays**, 1 to 60), and stays while the mouse is on it.

## Where they are saved
Preferences → Screenshots → Picture and file → **Folder**: choose a place, type one, or pick a folder with **Browse...**. With the mouse on the box you see the folder on this PC:

| Written as | Folder |
|---|---|
| `%USERPROFILE%\Pictures\Screenshots` (default) | Windows' Pictures folder. If OneDrive backs it up, the place in OneDrive is shown here |
| `%OneDrive%\Screenshots` | OneDrive, the screenshots of all your PCs together |
| `%OneDrive%\Screenshots-%COMPUTERNAME%` | OneDrive, a folder for each PC |
| `%OneDriveCommercial%\Screenshots` | The OneDrive of work or school; listed when it isn't the same one |
| `D:\Shots` | Any folder |

Written with environment variables, one setting works on every PC. If this PC doesn't have the variable (no OneDrive, for example), the text turns red and the default is used. A folder that isn't there yet is made; if its drive is missing (a USB drive that isn't plugged in), files go to the default folder. Screenshots already taken aren't moved when you change it. Recordings go there too.

## File names
In **Name** below it, these are replaced (the gray line under the box shows an example of what you typed):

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
| Drag / wheel (or `+` `-`) / `Ctrl`+wheel | Move / size / opacity |
| `1` `2` / `3` `4` | Turn left, right / mirror, flip |
| `Ctrl+C` / `Ctrl+S` | Copy (with a notice) / save |
| `Shift`+double-click | Small, and back |
| Double-click or `Esc` | Close |
| Right click | All of these, read the text, let clicks through |

A pinned picture is a program of its own: it stays on the screen when ALTRun is quit, reloaded or [updated](Installation#one-key-updates). "Close All Pinned Pictures" closes all of them. To put one out of sight for a while, click it and use [Hide Window](Window-Switching#hiding-windows); "Close All Pinned Pictures" closes hidden ones too. After Windows restarts they are gone.

**Let Clicks Through** sends the mouse to the window under the picture, for example to trace over it. Run "Let Pinned Pictures Be Clicked Again" to get it back. With **Let clicks go through to the window below** in Preferences → Screenshots → Pins and recording every new pinned picture starts that way. That box is a switch for the pictures on the screen too: it is ticked while one of them lets clicks through, and changing it (**Apply** or **OK**) is for all of them at once.

## Long screenshots
Choose the part that scrolls, without its scroll bar if you can. ALTRun turns the wheel, waits until the page is still, and adds the new rows; a heading that stays at the top is kept only once. It ends at the bottom, at the longest length (**Maximum height**, 20000), or with the stop button or `Esc`; what it has by then is copied. It also ends when you lock the PC or Windows asks for permission (UAC), with what it has. Don't use the mouse meanwhile. A very long picture takes a moment to copy (about 1 second for 1000 × 20000 pixels): **Copying the screenshot...** shows in the middle of the area until it is on the clipboard, then the small bar says that it was copied. Pages with moving pictures or videos in them may not join.

## Recording
Run "Record the Screen (MP4 / GIF)" and choose an area, or click the camera in the bar while adjusting a screenshot. Recording starts at once. A red frame shows the area, the bar beside it the time and the stop button. They are outside the area, so they aren't in the recording. The area stays where it is, it doesn't follow a window that is moved. An MP4 has [the sound the computer plays](#sound). Screenshots can be taken meanwhile; they don't end the recording, but choosing the area is seen in it.

| Button | |
|---|---|
| Stop | Ends it: the file is saved in the [screenshots folder](#where-they-are-saved) and copied, so it can be pasted into a chat or a folder |
| ✕ | Throws the recording away, nothing is saved |

Another way to stop: run "Record the Screen (MP4 / GIF)" again while it records (or press its hotkey). It stops and saves, as with the stop button. `Esc` doesn't end a recording.

When you lock the PC (`Win+L`) or Windows asks for permission (UAC) while it records, the recording goes on: Windows lets no program see those screens, so the last picture stays in the video until you are back, and the sound goes on. A password typed there is never in it. A recording you forgot keeps running while the PC is locked, so stop it before you leave.

When there is no room for the bar beside the area, as with the whole screen, see [Recording the whole screen](#recording-the-whole-screen).

Five settings are for recordings, all in Preferences → Screenshots → Pins and recording, under **Recording**. They count from the next recording.

### MP4 or GIF
**Format** (`RecordFormat`) is the kind of file:

| | MP4 (default) | GIF |
|---|---|---|
| Good for | Most recordings, above all long ones and ones with much movement | A few seconds that should play by themselves, in a web page, a document or an issue |
| Pictures a second | As set, up to 30 | As set, but never more than 10 |
| Sound | What the computer plays, see [Sound](#sound) | None |
| Colors | All | At most 256 in each picture, so photos and soft shadows look coarser |
| Largest size | 4096 × 2304; a larger area is made smaller | The area as it is |
| File | Smaller and smoother | Larger; while nothing changes on the screen it hardly grows |
| Plays | In a video player, once | Wherever pictures are shown, again and again |
| Needs | On Windows N editions the Media Feature Pack | Nothing |

### Frames per second
**Frame rate** (`RecordFps`) is how many pictures are taken in a second: 1 to 30, 30 by default. With more of them movement looks smoother, but the file gets larger and the PC has more to do. It doesn't change the speed: 10 seconds on the screen are 10 seconds in the recording.

| Frame rate | For |
|---|---|
| 5 to 10 | Slides, forms, typing: little moves, the file stays small |
| 15 | Showing how something is done: menus, windows, clicking |
| 25 to 30 (30 is the default) | Everything with movement: scrolling, dragging, animations |

With GIF a number above 10 counts as 10. If a GIF gets too large, record a smaller area or set 5.

A slow or busy PC may not manage 30 with a large area: then the recording has fewer, at the right speed. With "Write a debug log" on (Preferences → Advanced → Troubleshooting) the log says how many there were ("recording stopped: 12.3 s, 369 frames").

About how large one minute of MP4 gets, worked out from the data rate ALTRun asks Windows for (the real size depends on what is on the screen):

| Area | 15 frames/s | 30 frames/s |
|---|---|---|
| 800 × 600 | 7 MB | 14 MB |
| 1920 × 1080 | 29 MB | 58 MB |
| 3840 × 2160 | 90 MB | 90 MB (the most there is) |

Sound adds about 1 MB a minute.

### Sound
**Record the computer's sound** (`RecordSound`, on by default) puts what the speakers or headphones play into the recording, together with the picture. It is for MP4; a GIF can't have sound, so the box is grayed out while **Format** is GIF.

| | |
|---|---|
| What is recorded | Everything this computer plays on the device Windows plays on (its default device): the video in the area, but also music in the background and the sounds of notifications. It can't be only one program's. Pause the music first, or turn the setting off |
| The microphone | Isn't recorded, and Windows doesn't ask for permission to use it |
| Nothing plays | The recording is silent there, the rest stays in step with the picture |
| Headphones are unplugged, plugged in, or you choose another device in Windows while it records | The sound follows Windows to the device it plays on now, within about a second. That second can be silent in the recording; the picture goes on, and what comes after is still in step with it |
| No sound device | The recording is silent. When a device appears while it records, for example headphones are plugged in, its sound is recorded from then on |

With "Write a debug log" on (Preferences → Advanced → Troubleshooting) the log says whether there was sound: "recording: mp4, 30 fps, 800 x 600, with sound" and, at the end, "12.3 s, 369 frames, 8.1 s of sound". 0.0 s means that nothing played. When the device changed, the end also says how many there were: "8.1 s of sound (devices: 2)".

### The pointer in a recording
**Include the mouse pointer** (`RecordCursor`, on by default) draws the mouse pointer into the recording, so people can follow what you point at. Turn it off when only the contents matter, or when the pointer would cover them. Clicks aren't marked. It is for recordings only; for screenshots there is another **Include the mouse pointer** (`Cursor`), on the tab **Picture and file** under **Picture**, off by default.

### Recording the whole screen
When there is no room for the bar beside the area, as with the whole screen, it has to be inside it. Then it can't be both out of the video and on a remote screen, so you choose, with **Keep the bar out of the recording** (`RecordHideBar`, on by default):

| | The video | On the PC's own monitor | Over Chrome Remote Desktop and the like |
|---|---|---|---|
| On (default) | Without the bar | You see the bar | You don't see it: Windows shows such a window on the monitor only |
| Off | The bar is in it | You see the bar | You see the bar |

When it is on, ALTRun first says for 2 seconds how to stop: `Recording starts. To stop it, press Ctrl+Alt+R or run "Record the Screen" again.` The recording starts after that, so the notice isn't in it. A hotkey is named only when the command has one that works in every window (Preferences → Hotkeys → **Add...**, "Record the Screen (MP4 / GIF)"). Running the command again while the notice is there cancels: nothing is recorded.

With room beside the area this setting changes nothing: the red frame and the bar are outside it, never in the video, can also be seen on a remote screen, and the recording starts at once.

## Reading text
Uses Windows' own text recognition, offline; a language needs its pack in Windows Settings → Time & language → Language. ALTRun calls it directly, without saving the picture. With [OCR.ahk](https://zhugecaomao.github.io/ALTRun/#scripts) from the script library in the Scripts folder and your key for its online recognition (`VOLC_AK`, `VOLC_SK` in Preferences → Variables), that script reads online instead.

## All keys
Every key and mouse action in one place; the sections above explain them. The keys work without clicking the picture first.

**While choosing**

| Key or mouse | Does |
|---|---|
| Drag | An area. Hold `Alt` to keep the outline from going to the edges of windows (with **Snap to window edges** on) |
| Click | The outlined window |
| Wheel | From the outlined window to the whole monitor, and back; with **Click selects** set to **Window or control** also from a control to what is around it |
| Middle button | Pins the outlined window at once; **Middle click** can change that |
| `Ctrl` held as you let go of the mouse | The other choice of **After choosing**, just this once |
| `Enter` / `Ctrl+A` | The monitor the mouse is on / all monitors |
| `R` | The last area again |
| `F` | Draw any shape by hand, and back to rectangles |
| `C` | Copies the color under the mouse |
| Arrow keys, with `Shift` or `Ctrl` | Move the mouse 1 pixel, 10 pixels |
| `Esc`, right click | Cancel |

**After choosing, with the toolbar**

| Key or mouse | Does |
|---|---|
| `Enter`, `Ctrl+C`, double-click | Copy |
| `Ctrl+S` | Save |
| `F`, middle button | Pin (the middle button: see **Middle click**) |
| `Ctrl+Z` / `Ctrl+Y` or `Ctrl+Shift+Z` | Undo / redo |
| Arrow keys, with `Ctrl` | Move the selected mark, or the outline when none is selected, 1 pixel, 10 pixels |
| `Shift` or `Ctrl+Shift` + arrow keys | With no mark selected: move the right and bottom edge of the outline 1 pixel, 10 pixels |
| `Delete` | Remove the selected mark |
| `Shift` held while drawing or changing the size | A square or circle; a line level, upright or at 45 degrees |
| `Ctrl` held while drawing | Starts a new mark on the border of another one, instead of moving that one |
| Wheel / `Ctrl`+wheel | Width / opacity; for mosaic and blur the size, for a spotlight how dark the rest is |
| `Esc` | Puts the tool away; without a tool: cancels |

**While typing a text** on the picture the keys above are off, so `F` and `C` are letters

| Key or mouse | Does |
|---|---|
| `Enter` | A new line |
| `Ctrl+Enter`, a click beside it | Done |
| `Esc` | Drops the text |
| Double-click a text (later) | Change it |

**On a pinned picture** (click it first for the keys)

| Key or mouse | Does |
|---|---|
| Drag | Move |
| Wheel, or `+` / `-` | Larger, smaller |
| `Ctrl`+wheel | Opacity |
| `1` / `2` | Turn left / right |
| `3` / `4` | Mirror / turn upside down |
| `Ctrl+C` / `Ctrl+S` | Copy / save |
| `Shift`+double-click | Small, and back |
| Double-click, `Esc` | Close |
| Right click | The menu with all of these, reading the text and letting clicks through |

**Long screenshots and recordings**

| Key | Does |
|---|---|
| `Esc` during a long screenshot | Ends it and copies what it has; so does the stop button |
| The hotkey of "Record the Screen (MP4 / GIF)" again | Ends the recording and saves it, as the stop button; `Esc` doesn't end it |
| `Esc` during the countdown of "Screenshot: After a Delay" | Cancels |

## With the script library
Two scripts from the [script library](https://zhugecaomao.github.io/ALTRun/#scripts) go near what is built in. You need them only for this:

| Script | Built in | What the script adds |
|---|---|---|
| Save Screenshot (`shot`) | `Ctrl+S` saves a screenshot of ALTRun | Saves **any** picture on the clipboard, also from another program, and starts in the folder open in File Explorer |
| OCR (`ocr`) | Reads text offline | Reads it online (Volcengine) with your key. With the script and the key there, the built-in command uses it too |
| Color Picker (`color`) | `C` copies the color under the mouse | Converts colors (HEX, RGB, HSL...) and keeps the last 10 |

## Settings
Preferences → **Screenshots**; in `ALTRun.json` under `Features.Screenshot`. The page has four tabs, in the order you need them: **Capture**, **Picture and file**, **Afterwards**, **Pins and recording**. The tables follow them from top to bottom, a row for each setting, with the heading it is under before the colon.

- **What a setting does** is in gray below it, where the name does not say it all. The tables here say more
- **Finding one**: type a word of it in the search box above the page list (`Ctrl+F`). The tab with the setting is opened, with a bar beside it; `Enter` goes to its box
- **Gray settings**: with **Turn on screenshots** off all of them are gray, the tabs can still be opened. **JPG quality** can be set only while **Format** is JPG
- **The example below the file name** shows the name a picture gets, while you type
- In the tables, 1 is on and 0 is off. A number outside its range is set to the nearest one allowed. A change counts from the next screenshot; pictures already pinned stay as they are (except with **Let clicks go through to the window below**)
- **Apply** keeps you on the tab you are on

### Capture
![Preferences → Screenshots → Capture](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-screenshots.png)

| In Preferences | In `ALTRun.json` | Default | Values | What it does |
|---|---|---|---|---|
| Turn on screenshots | `Enabled` | 1 | 0, 1 | All of it. Off: the hotkey is free for Windows or another program again, and the keyword and the commands aren't in the results |
| Start: Hotkey | `Hotkey` | `PrintScreen` | A hotkey, or empty | Starts a screenshot, see [Starting](#starting). Empty: no hotkey, the commands still work |
| Start: Keyword | `Keyword` | `ss` | A word, or empty | The word and a space list the screenshot commands. Empty: no list, the commands are still found by their names |
| Start: Delay | `Delay` | 3 | 1 to 60 seconds | How long "Screenshot: After a Delay" waits; the other commands don't wait. Set more when opening the menu takes longer |
| Choosing an area: Click selects | `Detect` | `window` | `window`, `controls`, `off` | What is outlined and taken with a click: Window, Window or control, Nothing. See [Choosing](#choosing) |
| Choosing an area: Middle click | `Middle` | `pin` | `pin`, `save`, `ocr`, `off` | What the middle button does with the outlined window, or with the area while adjusting: Pin to the screen, Save, Read the text, Nothing |
| Choosing an area: After choosing | `AfterChoosing` | `adjust` | `adjust`, `copy` | What comes after choosing. Adjust and draw: the outline stays, to change it and draw on the picture. Copy at once: copied right away, for when you rarely draw. `Ctrl` while letting go takes the other one, once |
| Snap to window edges (Alt: place freely) | `Snap` | 0 | 0, 1 | On: while you drag an area for a screenshot or a recording, the outline goes to an edge of a window or monitor that is near (with **Click selects** on Window or control, of a control too), and `Alt` turns that off for one drag. Off: the outline is exactly where you drag it; to take a whole window, click it |
| Show a magnifier (C copies the color) | `Magnifier` | 1 | 0, 1 | Beside the mouse, the pixels around it enlarged, with the position, the color and the keys `C` and `F` (draw any shape). Both keys work with the magnifier off too. `F` isn't named for a long screenshot or a recording, which are always rectangles. While you change the size of a chosen area it shows no keys: `C` does nothing then, and `F` pins the area |
| Outline: Color | `OutlineColor` | `0078D7` (blue) | A color as `RRGGBB` | The color of the outline while choosing, also of the border around pinned pictures (**Show an outline**) and around the picture (**Add a border in the color of the outline**). Preferences lists six colors; any other can be written in `ALTRun.json`, for example `FF00FF`. Choose one that stands out from what you usually capture |
| Outline: Width | `OutlineWidth` | 2 | 1 to 10 pixels | How thick the outline is, and the border around the picture (**Add a border in the color of the outline**). The outline is drawn outside the area, so it covers nothing in it |
| Outline: Darken the rest | `Dim` | 45 | 0 to 90 | How much the screen around the area is darkened while choosing. 0: not at all; more makes the area stand out. The picture itself isn't darkened |

### Picture and file
![Preferences → Screenshots → Picture and file](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-screenshots-save.png)

| In Preferences | In `ALTRun.json` | Default | Values | What it does |
|---|---|---|---|---|
| File: Folder | `Folder` | empty | A folder | Where files go, recordings too. Empty is the Screenshots folder in Pictures. See [Where they are saved](#where-they-are-saved) |
| File: Name | `FileName` | `Screenshot_{yyyyMMdd}_{HHmmss}` | Text with `{...}` | How files are named, recordings too. See [File names](#file-names) |
| File: Format | `Format` | `png` | `png`, `jpg`, `bmp` | The file type of saved pictures. PNG: exact, best for windows and text. JPG: smaller for photos, slightly blurred. BMP: exact but very large, for programs that take nothing else. When you save a picture yourself, another ending in the file name (`.jpg`) goes before this |
| JPG quality | `JpegQuality` | 90 | 10 to 100 | Only for JPG: higher is sharper and larger. 90 is hard to tell from the original; about 70 makes smaller files to send |
| Save every screenshot automatically | `AutoSave` | 0 | 0, 1 | Every screenshot is also written to the folder, without asking: long ones, and ones you pin or read the text of, too. With Adjust and draw that is when you finish, with what you drew; a cancelled one isn't saved. Turn it on to look back at them later. Recordings are always saved |
| Picture: Include the mouse pointer | `Cursor` | 0 | 0, 1 | The mouse pointer is in the picture, where it was when the screen stopped. For instructions that show where to click. Not in long screenshots; recordings have one of their own |
| Picture: Add a border in the color of the outline | `Border` | 0 | 0, 1 | A border around the picture that is copied or saved, in the color and width of the outline (**Color** and **Width** on the tab Capture), for example for a white window on a white page. It is added outside, so the picture gets that much larger. Not for a shape drawn by hand, pinned pictures (they have **Show an outline**), text recognition and recordings |
| Picture: Cover e-mail addresses and phone numbers | `HidePrivate` | 0 | 0, 1 | Covers the e-mail addresses and phone numbers it finds with gray blocks; takes about 2 seconds for each picture. See [Adjusting and drawing](#adjusting-and-drawing) |

### Afterwards
![Preferences → Screenshots → Afterwards](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-screenshots-after.png)

| In Preferences | In `ALTRun.json` | Default | Values | What it does |
|---|---|---|---|---|
| After copying: Paste into the window you came from | `PasteAfter` | 0 | 0, 1 | After a screenshot is copied, goes back to the window you came from and presses `Ctrl+V` once, for putting many pictures into a chat or a document. Not on the desktop or the taskbar, and not with long screenshots |
| After copying: Pin to the screen | `PinAfter` | 0 | 0, 1 | A copied picture is also pinned in front of the other windows, to keep it in sight. Not with long screenshots. See [Pinned pictures](#pinned-pictures) |
| After saving: Copy the file | `CopyFile` | 0 | 0, 1 | After you save a picture (`Ctrl+S`, the disk), its file is on the clipboard, to paste it as an attachment or into a folder. Not with **Save every screenshot automatically** |
| After saving: Show it in its folder | `ShowFile` | 0 | 0, 1 | After a picture is saved, by you or by **Save every screenshot automatically**, opens its folder in your file manager with the file selected if it can. With **Save every screenshot automatically** that is after every screenshot. Not for recordings, their bar has a button for it |
| Toolbar: Toolbar stays | `BarSeconds` | 5 | 1 to 60 seconds | How long the bar beside a finished picture or recording stays. Set more if it is gone before you get to it. See [The bar after a screenshot](#the-bar-after-a-screenshot) |

### Pins and recording
![Preferences → Screenshots → Pins and recording](https://raw.githubusercontent.com/zhugecaomao/ALTRun/main/docs/images/screenshots/prefs-screenshots-more.png)

| In Preferences | In `ALTRun.json` | Default | Values | What it does |
|---|---|---|---|---|
| Pinned pictures: Opacity | `PinOpacity` | 100 | 20 to 100 | How solid a new pinned picture is: 100 hides what is behind it, less lets it show through, for example to compare or trace. `Ctrl`+wheel changes one picture |
| Pinned pictures: Show an outline | `PinBorder` | 1 | 0, 1 | A line of 1 pixel around pinned pictures, in the color of the outline, so that they stand out from the window below. It isn't in the picture when that is copied or saved |
| Pinned pictures: Let clicks go through to the window below | `PinThrough` | 0 | 0, 1 | New pinned pictures let the mouse through to the window under them. Also a switch for the ones on the screen, see [Pinned pictures](#pinned-pictures) |
| Recording: Format | `RecordFormat` | `mp4` | `mp4`, `gif` | The kind of file of a recording: MP4 video or GIF animation. See [MP4 or GIF](#mp4-or-gif) |
| Recording: Frame rate | `RecordFps` | 30 | 1 to 30 (GIF: at most 10) | How many pictures a second a recording has: more is smoother and larger. See [Frames per second](#frames-per-second) |
| Recording: Include the mouse pointer | `RecordCursor` | 1 | 0, 1 | The mouse pointer is in the recording. See [The pointer in a recording](#the-pointer-in-a-recording) |
| Recording: Record the computer's sound | `RecordSound` | 1 | 0, 1 | What the speakers or headphones play is in the recording. Only in MP4; not the microphone. See [Sound](#sound) |
| Recording: Keep the bar out of the recording | `RecordHideBar` | 1 | 0, 1 | Matters only when there is no room for the bar beside the area, as with the whole screen. 1: it isn't in the video, and can't be seen on a remote screen. 0: it can always be seen, and is in the video. See [Recording the whole screen](#recording-the-whole-screen) |
| Long screenshots: Maximum height | `ScrollMax` | 20000 | 1000 to 60000 pixels | A long screenshot ends at about this height. Set more for very long pages; such pictures need more memory, and not every program can open them |

## When something goes wrong
- **It doesn't react**: press the hotkey again; a screenshot that hangs is ended and a new one starts. ALTRun itself isn't affected
- **It opens slowly**: with "Write a debug log" on (Preferences → Advanced → Troubleshooting) the log says how long it took, counted from the hotkey: "opened, ms from the hotkey: program 45, captured 90, shown 140, 1920 x 1080". **program**: Windows started the screenshot program (slow when a virus scanner checks it first, or on a busy PC); **captured**: the screen was copied; **shown**: the screenshot is on the screen. The line is written with the next step, e.g. when the picture is copied or the screenshot is cancelled
- **A program running as administrator is in front**: the hotkey may not reach ALTRun
- **Black areas**: protected videos can't be captured
- **Colors too bright on an HDR screen**: HDR isn't converted
