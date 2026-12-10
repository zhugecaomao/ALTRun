; @altrun.title          QR Code
; @altrun.keyword        qr
; @altrun.argument       text or URL
; @altrun.argument_optional true
; @altrun.mode           window
; @altrun.selection      Text, Url
; @altrun.description    Generate a QR code offline from the argument, the selected text or the clipboard, with live edit, Copy Image & Save PNG
; @altrun.description_zh 本地离线生成二维码 (支持传入文本、选中文本或剪贴板)，支持实时编辑、复制图片与保存 PNG
; @altrun.network        none
; @altrun.version        2026.12.09
; @altrun.author         ZhangSanMo
;
; Type "qr some text" in ALTRun and press Enter to generate a QR code, or select text and choose QR Code in the actions panel
; (Ctrl+Alt+\). "qr" + Enter completes "qr "; Enter again uses the text on the clipboard (ALTRun 2026.12.09 or later: the
; argument is optional). Press Esc to close the window.
#Requires AutoHotkey v2.0
#SingleInstance Off                                                         ; run again before the last run ended: no AutoHotkey "already running" prompt
#NoTrayIcon

Chinese := RegExMatch(A_Language, "i)^(0804|0404|0C04|1004|1404)$") > 0

; Initialize GDI+. gdiplus.dll is loaded for the whole run first: DllCall alone loads and unloads it around each call, and
; GdiplusShutdown on exit could then crash (0xc0000005)
DllCall("LoadLibrary", "Str", "gdiplus", "Ptr")
si := Buffer(A_PtrSize = 8 ? 24 : 16, 0)
NumPut("UInt", 1, si)
if DllCall("gdiplus\GdiplusStartup", "Ptr*", &gdipToken := 0, "Ptr", si, "Ptr", 0) != 0 {
    MsgBox(Chinese ? "无法初始化 GDI+ 绘图环境。" : "Failed to initialize GDI+.")
    ExitApp(1)
}

currentBitmap := 0
OnExit(Cleanup)

; Read initial text: CLI args -> Clipboard
initText := ""
if (A_Args.Length >= 1) {
    for idx, arg in A_Args
        initText .= (idx > 1 ? " " : "") arg
} else if (A_Clipboard != "") {
    initText := A_Clipboard
}

; Build GUI
g := Gui("-MaximizeBox -MinimizeBox", Chinese ? "二维码生成" : "QR Code")
g.BackColor := "FFFFFF"
g.SetFont("s9", "Microsoft YaHei UI")

pic := g.AddPicture("x16 y16 w320 h320 Border")
infoText := g.AddText("x16 y+8 w320 Center c666666", "")
edtInput := g.AddEdit("x16 y+8 w320 r3", initText)
btnCopy := g.AddButton("x16 y+10 w155 h32", Chinese ? "复制图片" : "Copy Image")
btnSave := g.AddButton("x+10 yp w155 h32", Chinese ? "保存 PNG..." : "Save PNG...")

btnCopy.OnEvent("Click", CopyQrImage)
btnSave.OnEvent("Click", SaveQrPng)
edtInput.OnEvent("Change", ScheduleRefresh)
g.OnEvent("Close", (*) => ExitApp())
g.OnEvent("Escape", (*) => ExitApp())

g.Show("AutoSize")
WinGetClientPos(, , &picPx, &picH, pic.Hwnd)
picPx := Min(picPx, picH)
RefreshQr()
return

ScheduleRefresh(*) {
    SetTimer(RefreshQr, -120)
}

RefreshQr() {
    global currentBitmap, picPx
    text := edtInput.Value
    qr := QrEncodeText(text)
    if !qr {
        infoText.Value := Chinese ? "内容过长，超出二维码最大容量 (2953 字节)" : "Text too long (max 2953 UTF-8 bytes)"
        return
    }
    if currentBitmap {
        DllCall("gdiplus\GdipDisposeImage", "Ptr", currentBitmap)
        currentBitmap := 0
    }
    currentBitmap := RenderQrBitmap(qr, picPx)
    DllCall("gdiplus\GdipCreateHBITMAPFromBitmap", "Ptr", currentBitmap, "Ptr*", &hBmp := 0, "UInt", 0xFFFFFFFF)
    pic.Value := "HBITMAP:" hBmp

    byteLen := StrPut(text, "UTF-8") - 1
    infoText.Value := Chinese
        ? Format("版本 {1}-{2} ({3}×{3}) · {4} 字节 · Esc 关闭", qr.Version, qr.EccName, qr.Size, byteLen)
        : Format("Version {1}-{2} ({3}×{3}) · {4} bytes · Esc to close", qr.Version, qr.EccName, qr.Size, byteLen)
}

CopyQrImage(*) {
    global currentBitmap
    if !currentBitmap
        return
    ; The image goes on the clipboard as a DIB (CF_DIB): every program understands it, while a plain CF_BITMAP is
    ; refused by the ones that only read the device-independent format (as ALTRun's own ClipboardData.SetImage does).
    dib := QrBitmapToDib(currentBitmap)
    if !dib {
        MsgBox(Chinese ? "复制失败：无法读取图片。" : "Copy failed: the image can't be read.")
        return
    }
    if QrOpenClipboard() {
        DllCall("EmptyClipboard")
        if DllCall("SetClipboardData", "UInt", 8, "Ptr", dib) {      ; CF_DIB = 8; on success the memory belongs to the clipboard
            btnCopy.Text := Chinese ? "已复制 ✓" : "Copied ✓"
            SetTimer(() => btnCopy.Text := Chinese ? "复制图片" : "Copy Image", -1500)
        } else {
            DllCall("GlobalFree", "Ptr", dib)
            MsgBox(Chinese ? "复制失败：无法写入剪贴板。" : "Copy failed: the clipboard can't be written.")
        }
        DllCall("CloseClipboard")
    } else {
        DllCall("GlobalFree", "Ptr", dib)
        MsgBox(Chinese ? "复制失败：剪贴板正被其他程序占用，请稍后再试。" : "Copy failed: another program is using the clipboard. Try again in a moment.")
    }
}

; Another program may have the clipboard open for a moment: try for about 200 ms, as ALTRun does
QrOpenClipboard() {
    Loop 10 {
        if DllCall("OpenClipboard", "Ptr", g.Hwnd)
            return true
        Sleep(20)
    }
    return false
}

; A GDI+ bitmap -> a DIB in memory (the BITMAPINFOHEADER and the pixels), as the clipboard takes it. 0 when it fails.
; The pixels are 32-bit BI_RGB; the alpha byte is 0 there and the programs that read it show the white background.
QrBitmapToDib(bitmap) {
    width := 0, height := 0
    DllCall("gdiplus\GdipGetImageWidth", "Ptr", bitmap, "UInt*", &width)
    DllCall("gdiplus\GdipGetImageHeight", "Ptr", bitmap, "UInt*", &height)
    if (width <= 0 || height <= 0)
        return 0
    hbm := 0
    if DllCall("gdiplus\GdipCreateHBITMAPFromBitmap", "Ptr", bitmap, "Ptr*", &hbm, "UInt", 0xFFFFFFFF) || !hbm   ; transparent areas become white
        return 0
    hMem := DllCall("GlobalAlloc", "UInt", 0x42, "UPtr", 40 + width * height * 4, "Ptr")   ; 0x42: moveable and zeroed
    if !hMem {
        DllCall("DeleteObject", "Ptr", hbm)
        return 0
    }
    info := DllCall("GlobalLock", "Ptr", hMem, "Ptr")
    NumPut("UInt", 40, "Int", width, "Int", height, "UShort", 1, "UShort", 32, info)          ; BITMAPINFOHEADER, bottom-up, 32-bit BI_RGB
    hdc := DllCall("GetDC", "Ptr", 0, "Ptr")
    lines := DllCall("GetDIBits", "Ptr", hdc, "Ptr", hbm, "UInt", 0, "UInt", height, "Ptr", info + 40, "Ptr", info, "UInt", 0)
    DllCall("ReleaseDC", "Ptr", 0, "Ptr", hdc)
    DllCall("GlobalUnlock", "Ptr", hMem)
    DllCall("DeleteObject", "Ptr", hbm)
    if !lines {
        DllCall("GlobalFree", "Ptr", hMem)
        return 0
    }
    return hMem
}

SaveQrPng(*) {
    global currentBitmap
    if !currentBitmap
        return
    g.Opt("+OwnDialogs")
    path := FileSelect("S16", A_Desktop "\qrcode.png", Chinese ? "保存二维码" : "Save QR Code", "PNG (*.png)")
    if (path = "")
        return
    if !RegExMatch(path, "i)\.png$")
        path .= ".png"
    clsid := Buffer(16, 0)
    DllCall("ole32\CLSIDFromString", "WStr", "{557CF406-1A04-11D3-9A73-0000F81EF32E}", "Ptr", clsid)
    if DllCall("gdiplus\GdipSaveImageToFile", "Ptr", currentBitmap, "WStr", path, "Ptr", clsid, "Ptr", 0) = 0 {
        btnSave.Text := Chinese ? "已保存 ✓" : "Saved ✓"
        SetTimer(() => btnSave.Text := Chinese ? "保存 PNG..." : "Save PNG...", -1500)
    } else {
        MsgBox(Chinese ? "保存失败，请检查路径权限。" : "Failed to save PNG.")
    }
}

RenderQrBitmap(qr, targetPx) {
    size := qr.Size
    scale := Max(2, targetPx // (size + 8))
    canvasPx := Max(targetPx, (size + 8) * scale)
    offset := (canvasPx - size * scale) // 2

    DllCall("gdiplus\GdipCreateBitmapFromScan0", "Int", canvasPx, "Int", canvasPx, "Int", 0, "Int", 0x26200A, "Ptr", 0, "Ptr*", &pBitmap := 0)
    DllCall("gdiplus\GdipGetImageGraphicsContext", "Ptr", pBitmap, "Ptr*", &pGfx := 0)
    DllCall("gdiplus\GdipGraphicsClear", "Ptr", pGfx, "UInt", 0xFFFFFFFF)
    DllCall("gdiplus\GdipCreateSolidFill", "UInt", 0xFF000000, "Ptr*", &pBrush := 0)

    mods := qr.Modules
    Loop size {
        y := A_Index - 1
        rowOff := y * size
        Loop size {
            x := A_Index - 1
            if mods[rowOff + x + 1] {
                DllCall("gdiplus\GdipFillRectangleI", "Ptr", pGfx, "Ptr", pBrush, "Int", offset + x * scale, "Int", offset + y * scale, "Int", scale, "Int", scale)
            }
        }
    }

    DllCall("gdiplus\GdipDeleteBrush", "Ptr", pBrush)
    DllCall("gdiplus\GdipDeleteGraphics", "Ptr", pGfx)
    return pBitmap
}

Cleanup(*) {
    global currentBitmap, gdipToken
    if currentBitmap {
        DllCall("gdiplus\GdipDisposeImage", "Ptr", currentBitmap)
        currentBitmap := 0
    }
    if gdipToken {
        DllCall("gdiplus\GdiplusShutdown", "Ptr", gdipToken)
        gdipToken := 0
    }
}

; ============================================================================
; Pure AutoHotkey v2 QR Code Encoder (ISO/IEC 18004, Byte Mode, Version 1-40, ECC-L)
;
; Based on the QR Code generator library by Project Nayuki (MIT License):
; https://www.nayuki.io/page/qr-code-generator-library
;
; Copyright (c) Project Nayuki. (MIT License)
;
; Permission is hereby granted, free of charge, to any person obtaining a copy of
; this software and associated documentation files (the "Software"), to deal in
; the Software without restriction, including without limitation the rights to
; use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of
; the Software, and to permit persons to whom the Software is furnished to do so,
; subject to the following conditions:
; - The above copyright notice and this permission notice shall be included in
;   all copies or substantial portions of the Software.
; - The Software is provided "as is", without warranty of any kind, express or
;   implied, including but not limited to the warranties of merchantability,
;   fitness for a particular purpose and noninfringement. In no event shall the
;   authors or copyright holders be liable for any claim, damages or other
;   liability, whether in an action of contract, tort or otherwise, arising from,
;   out of or in connection with the Software or the use or other dealings in the
;   Software.
; ============================================================================

QrEncodeText(text) {
    ; ECC Level L tables for Versions 1..40
    static eccPerBlock := [
        7, 10, 15, 20, 26, 18, 20, 24, 30, 18,
        20, 24, 26, 30, 22, 24, 28, 30, 28, 28,
        28, 28, 30, 30, 26, 28, 30, 30, 30, 30,
        30, 30, 30, 30, 30, 30, 30, 30, 30, 30
    ]
    static numBlocksTbl := [
        1, 1, 1, 1, 1, 2, 2, 2, 2, 4,
        4, 4, 4, 4, 6, 6, 6, 6, 7, 8,
        8, 9, 9, 10, 12, 12, 12, 13, 14, 15,
        16, 17, 18, 19, 19, 20, 21, 22, 24, 25
    ]

    byteLen := StrPut(text, "UTF-8") - 1
    if (byteLen > 2953)
        return 0

    utf8 := Buffer(byteLen + 1, 0)
    if (byteLen > 0)
        StrPut(text, utf8, "UTF-8")

    ; 1. Select minimum version
    ver := 0
    rawCodewords := 0
    dataCodewords := 0
    Loop 40 {
        v := A_Index
        rawCw := QrGetRawCodewords(v)
        dataCw := rawCw - eccPerBlock[v] * numBlocksTbl[v]
        ccBits := (v <= 9) ? 8 : 16
        if (4 + ccBits + byteLen * 8 <= dataCw * 8) {
            ver := v
            rawCodewords := rawCw
            dataCodewords := dataCw
            break
        }
    }
    if (ver = 0)
        return 0

    ; 2. Encode data bitstream (Byte mode = 0100)
    bits := []
    QrAppendBits(bits, 0x4, 4)
    QrAppendBits(bits, byteLen, (ver <= 9) ? 8 : 16)
    Loop byteLen
        QrAppendBits(bits, NumGet(utf8, A_Index - 1, "UChar"), 8)

    dataCapBits := dataCodewords * 8
    QrAppendBits(bits, 0, Min(4, dataCapBits - bits.Length))
    while (Mod(bits.Length, 8) != 0)
        bits.Push(0)

    dataBytes := []
    i := 1
    while (i <= bits.Length) {
        b := 0
        Loop 8
            b := (b << 1) | bits[i + A_Index - 1]
        dataBytes.Push(b)
        i += 8
    }

    padIdx := 0
    while (dataBytes.Length < dataCodewords) {
        dataBytes.Push(Mod(padIdx, 2) = 0 ? 0xEC : 0x11)
        padIdx += 1
    }

    ; 3. Split into blocks, compute Reed-Solomon ECC, and interleave
    numBlocks := numBlocksTbl[ver]
    eccLen := eccPerBlock[ver]
    numLongBlocks := Mod(rawCodewords, numBlocks)
    numShortBlocks := numBlocks - numLongBlocks
    shortDataLen := (rawCodewords // numBlocks) - eccLen
    rsPoly := QrRsGenerator(eccLen)

    blocks := []
    eccs := []
    pos := 1
    Loop numBlocks {
        blkLen := shortDataLen + (A_Index > numShortBlocks ? 1 : 0)
        blk := []
        Loop blkLen {
            blk.Push(dataBytes[pos])
            pos += 1
        }
        blocks.Push(blk)
        eccs.Push(QrRsRemainder(blk, rsPoly))
    }

    codewords := []
    Loop shortDataLen + 1 {
        idx := A_Index
        Loop numBlocks {
            blk := blocks[A_Index]
            if (idx <= blk.Length)
                codewords.Push(blk[idx])
        }
    }
    Loop eccLen {
        idx := A_Index
        Loop numBlocks
            codewords.Push(eccs[A_Index][idx])
    }

    ; 4. Build matrix & draw function patterns
    size := 17 + 4 * ver
    totalMods := size * size
    mods := []
    isFunc := []
    mods.Length := totalMods
    isFunc.Length := totalMods
    Loop totalMods {
        mods[A_Index] := 0
        isFunc[A_Index] := 0
    }

    QrDrawFunctionPatterns(mods, isFunc, ver, size)
    QrDrawCodewords(mods, isFunc, size, codewords)

    ; 5. Evaluate all 8 masks and apply the optimal one
    bestMask := 0
    bestPenalty := 0x7FFFFFFF
    Loop 8 {
        mask := A_Index - 1
        QrApplyMask(mods, isFunc, size, mask)
        QrDrawFormatBits(mods, isFunc, size, 1, mask) ; 1 = ECC Level L
        pen := QrCalcPenalty(mods, size)
        if (pen < bestPenalty) {
            bestPenalty := pen
            bestMask := mask
        }
        QrApplyMask(mods, isFunc, size, mask)
    }

    QrApplyMask(mods, isFunc, size, bestMask)
    QrDrawFormatBits(mods, isFunc, size, 1, bestMask)

    return { Version: ver, EccName: "L", Size: size, Modules: mods }
}

QrGetRawCodewords(ver) {
    size := 17 + 4 * ver
    bits := size * size - 192 - 2 * (size - 16) - 31
    if (ver >= 2) {
        n := ver // 7 + 2
        bits -= (n * n - 3) * 25 - 2 * (n - 2) * 5
    }
    if (ver >= 7)
        bits -= 36
    return bits // 8
}

QrAppendBits(arr, val, count) {
    Loop count {
        shift := count - A_Index
        arr.Push((val >> shift) & 1)
    }
}

QrGfMul(x, y) {
    z := 0
    Loop 8 {
        i := 8 - A_Index
        z := (z << 1) ^ ((z >> 7) * 0x11D)
        z ^= ((y >> i) & 1) * x
    }
    return z
}

QrRsGenerator(deg) {
    poly := []
    Loop deg
        poly.Push(0)
    poly[deg] := 1
    root := 1
    Loop deg {
        Loop deg {
            j := A_Index
            poly[j] := QrGfMul(poly[j], root)
            if (j < deg)
                poly[j] ^= poly[j + 1]
        }
        root := QrGfMul(root, 0x02)
    }
    return poly
}

QrRsRemainder(data, poly) {
    deg := poly.Length
    rem := []
    Loop deg
        rem.Push(0)
    for b in data {
        factor := b ^ rem[1]
        rem.RemoveAt(1)
        rem.Push(0)
        Loop deg
            rem[A_Index] ^= QrGfMul(poly[A_Index], factor)
    }
    return rem
}

QrGetAlignmentPositions(ver) {
    if (ver = 1)
        return []
    size := 17 + 4 * ver
    numAlign := ver // 7 + 2
    step := (ver = 32) ? 26 : ((ver * 4 + numAlign * 2 + 1) // (numAlign * 2 - 2)) * 2
    pos := [6]
    Loop numAlign - 1 {
        i := numAlign - 1 - A_Index
        pos.Push(size - 7 - i * step)
    }
    return pos
}

QrSetFunc(mods, isFunc, size, x, y, dark) {
    idx := y * size + x + 1
    mods[idx] := dark
    isFunc[idx] := 1
}

QrDrawFunctionPatterns(mods, isFunc, ver, size) {
    ; Timing patterns
    Loop size {
        i := A_Index - 1
        d := (Mod(i, 2) = 0) ? 1 : 0
        QrSetFunc(mods, isFunc, size, 6, i, d)
        QrSetFunc(mods, isFunc, size, i, 6, d)
    }

    ; 3 Finder patterns + separators
    for pt in [[3, 3], [size - 4, 3], [3, size - 4]] {
        cx := pt[1], cy := pt[2]
        Loop 9 {
            dy := A_Index - 5
            yy := cy + dy
            if (yy < 0 || yy >= size)
                continue
            Loop 9 {
                dx := A_Index - 5
                xx := cx + dx
                if (xx < 0 || xx >= size)
                    continue
                dist := Max(Abs(dx), Abs(dy))
                QrSetFunc(mods, isFunc, size, xx, yy, (dist != 2 && dist != 4) ? 1 : 0)
            }
        }
    }

    ; Alignment patterns
    alignPos := QrGetAlignmentPositions(ver)
    for cy in alignPos {
        for cx in alignPos {
            if ((cx = 6 && cy = 6) || (cx = 6 && cy = size - 7) || (cx = size - 7 && cy = 6))
                continue
            Loop 5 {
                dy := A_Index - 3
                Loop 5 {
                    dx := A_Index - 3
                    QrSetFunc(mods, isFunc, size, cx + dx, cy + dy, (Max(Abs(dx), Abs(dy)) != 1) ? 1 : 0)
                }
            }
        }
    }

    ; Reserve format info & dark module
    QrDrawFormatBits(mods, isFunc, size, 1, 0)

    ; Version info (Version >= 7)
    if (ver >= 7) {
        rem := ver
        Loop 12
            rem := (rem << 1) ^ ((rem >> 11) * 0x1F25)
        vBits := (ver << 12) | rem
        Loop 18 {
            i := A_Index - 1
            bit := (vBits >> i) & 1
            a := size - 11 + Mod(i, 3)
            b := i // 3
            QrSetFunc(mods, isFunc, size, b, a, bit)
            QrSetFunc(mods, isFunc, size, a, b, bit)
        }
    }
}

QrDrawFormatBits(mods, isFunc, size, eccFormatBits, mask) {
    data := (eccFormatBits << 3) | mask
    rem := data
    Loop 10
        rem := (rem << 1) ^ ((rem >> 9) * 0x537)
    bits := ((data << 10) | rem) ^ 0x5412

    ; First copy (top-left)
    Loop 6 {
        i := A_Index - 1
        QrSetFunc(mods, isFunc, size, 8, i, (bits >> i) & 1)
    }
    QrSetFunc(mods, isFunc, size, 8, 7, (bits >> 6) & 1)
    QrSetFunc(mods, isFunc, size, 8, 8, (bits >> 7) & 1)
    QrSetFunc(mods, isFunc, size, 7, 8, (bits >> 8) & 1)
    Loop 6 {
        i := 8 + A_Index
        QrSetFunc(mods, isFunc, size, 14 - i, 8, (bits >> i) & 1)
    }

    ; Second copy (top-right & bottom-left)
    Loop 8 {
        i := A_Index - 1
        QrSetFunc(mods, isFunc, size, size - 1 - i, 8, (bits >> i) & 1)
    }
    Loop 7 {
        i := 7 + A_Index
        QrSetFunc(mods, isFunc, size, 8, size - 15 + i, (bits >> i) & 1)
    }
    QrSetFunc(mods, isFunc, size, 8, size - 8, 1) ; Fixed dark module
}

QrDrawCodewords(mods, isFunc, size, codewords) {
    bitIdx := 0
    totalBits := codewords.Length * 8
    right := size - 1
    while (right >= 1) {
        if (right = 6)
            right := 5
        upward := (((right + 1) & 2) = 0)
        Loop size {
            vert := A_Index - 1
            y := upward ? (size - 1 - vert) : vert
            Loop 2 {
                x := right - (A_Index - 1)
                idx := y * size + x + 1
                if !isFunc[idx] {
                    dark := 0
                    if (bitIdx < totalBits) {
                        dark := (codewords[(bitIdx >> 3) + 1] >> (7 - (bitIdx & 7))) & 1
                        bitIdx += 1
                    }
                    mods[idx] := dark
                }
            }
        }
        right -= 2
    }
}

QrApplyMask(mods, isFunc, size, mask) {
    Loop size {
        y := A_Index - 1
        rowOff := y * size
        Loop size {
            x := A_Index - 1
            idx := rowOff + x + 1
            if isFunc[idx]
                continue
            switch mask {
                case 0: inv := (Mod(x + y, 2) = 0)
                case 1: inv := (Mod(y, 2) = 0)
                case 2: inv := (Mod(x, 3) = 0)
                case 3: inv := (Mod(x + y, 3) = 0)
                case 4: inv := (Mod((x // 3) + (y // 2), 2) = 0)
                case 5: inv := (Mod(x * y, 2) + Mod(x * y, 3) = 0)
                case 6: inv := (Mod(Mod(x * y, 2) + Mod(x * y, 3), 2) = 0)
                case 7: inv := (Mod(Mod(x + y, 2) + Mod(x * y, 3), 2) = 0)
            }
            if inv
                mods[idx] ^= 1
        }
    }
}

QrCalcPenalty(mods, size) {
    pen := 0
    dark := 0

    ; Rule 1 (adjacent runs) + Rule 3 (finder-like pattern) - Rows
    Loop size {
        rowOff := (A_Index - 1) * size
        runColor := mods[rowOff + 1]
        runLen := 1
        win := runColor
        dark += runColor
        Loop size - 1 {
            x := A_Index
            c := mods[rowOff + x + 1]
            dark += c
            if (c = runColor) {
                runLen += 1
                if (runLen = 5)
                    pen += 3
                else if (runLen > 5)
                    pen += 1
            } else {
                runColor := c
                runLen := 1
            }
            win := ((win << 1) | c) & 0x7FF
            if (x >= 10 && (win = 0x05D || win = 0x5D0))
                pen += 40
        }
    }

    ; Rule 1 + Rule 3 - Columns
    Loop size {
        x := A_Index - 1
        runColor := mods[x + 1]
        runLen := 1
        win := runColor
        Loop size - 1 {
            y := A_Index
            c := mods[y * size + x + 1]
            if (c = runColor) {
                runLen += 1
                if (runLen = 5)
                    pen += 3
                else if (runLen > 5)
                    pen += 1
            } else {
                runColor := c
                runLen := 1
            }
            win := ((win << 1) | c) & 0x7FF
            if (y >= 10 && (win = 0x05D || win = 0x5D0))
                pen += 40
        }
    }

    ; Rule 2 (2x2 same-color blocks)
    Loop size - 1 {
        y := A_Index - 1
        r0 := y * size
        r1 := (y + 1) * size
        Loop size - 1 {
            x := A_Index - 1
            c := mods[r0 + x + 1]
            if (c = mods[r0 + x + 2] && c = mods[r1 + x + 1] && c = mods[r1 + x + 2])
                pen += 3
        }
    }

    ; Rule 4 (dark/light balance)
    total := size * size
    diff := Abs(dark * 20 - total * 10)
    if (diff > 0)
        pen += ((diff - 1) // total) * 10

    return pen
}
