Attribute VB_Name = "modQrRenderer"
Option Explicit
Option Base 0

' =============================================================================
' modQrRenderer.bas
' Offline QR Code Shape Renderer for Windows Excel (32-bit & 64-bit VBA7)
' Primary mode: Pure-VBA 1-bit monochrome BMP written to %TEMP% -> AddPicture
'               (embedded into workbook, temp file deleted immediately).
' Fallback mode: Zero-disk-I/O horizontal RLE grouped Excel vector shapes.
' Uses explicit numeric MSO/XL constants to avoid Office typelib version issues.
' =============================================================================

Public Const QR_PREVIEW_SHAPE_NAME As String = "QR_AUTO_PREVIEW"
Public Const QR_QUIET_ZONE As Long = 4
Public Const QR_DISPLAY_SIZE_PT As Single = 135!
Public Const QR_RENDER_MODE As String = "AUTO" ' "AUTO", "BMP", or "SHAPES"

' Explicit numeric constants (avoids Office typelib version dependencies)
Private Const MSO_FALSE As Long = 0
Private Const MSO_TRUE As Long = -1
Private Const MSO_SHAPE_RECTANGLE As Long = 1
Private Const XL_FREE_FLOATING As Long = 3

Private gTempCounter As Long

' -----------------------------------------------------------------------------
' Main Entry Point: Renders QR boolean matrix as a floating Shape on ws
' Positioned cleanly next to anchorCell inside ActiveWindow.VisibleRange.
' -----------------------------------------------------------------------------
Public Function RenderQrToSheet( _
    ByVal ws As Worksheet, _
    ByVal anchorCell As Range, _
    ByRef modules() As Boolean, _
    ByVal shapeName As String, _
    Optional ByVal displaySizePt As Single = QR_DISPLAY_SIZE_PT _
) As Shape
    Dim shp As Shape
    Dim posLeft As Single
    Dim posTop As Single
    Dim modeUpper As String

    ComputeQrPosition ws, anchorCell, displaySizePt, posLeft, posTop
    modeUpper = UCase$(Trim$(QR_RENDER_MODE))

    If modeUpper = "SHAPES" Then
        Set shp = InsertQrAsGroupedShapes(ws, modules, posLeft, posTop, displaySizePt, shapeName)
    ElseIf modeUpper = "BMP" Then
        Set shp = InsertQrAsBmpPicture(ws, modules, posLeft, posTop, displaySizePt, shapeName)
    Else
        ' AUTO: try crisp 1-bit BMP first; seamlessly fall back to RLE shapes if %TEMP% blocked
        On Error Resume Next
        Set shp = InsertQrAsBmpPicture(ws, modules, posLeft, posTop, displaySizePt, shapeName)
        On Error GoTo 0
        If shp Is Nothing Then
            Set shp = InsertQrAsGroupedShapes(ws, modules, posLeft, posTop, displaySizePt, shapeName)
        End If
    End If

    If Not shp Is Nothing Then
        StyleQrShape shp, shapeName
    End If

    Set RenderQrToSheet = shp
End Function

' -----------------------------------------------------------------------------
' Pure-VBA 1-Bit Monochrome BMP Binary Builder
' Palette 0 = White (0xFFFFFF), Palette 1 = Black (0x000000)
' Bottom-up scanlines, 4-byte row alignment, 4-module ISO quiet zone.
' -----------------------------------------------------------------------------
Public Function BuildQrBmpBytes( _
    ByRef modules() As Boolean, _
    Optional ByVal quietZone As Long = QR_QUIET_ZONE, _
    Optional ByVal targetMinPx As Long = 240 _
) As Byte()
    Dim modSize As Long
    Dim totalMods As Long
    Dim scalePx As Long
    Dim imgPx As Long
    Dim rowStride As Long
    Dim pixelDataSize As Long
    Dim fileSize As Long
    Dim buf() As Byte
    Dim mr As Long
    Dim mc As Long
    Dim py As Long
    Dim px As Long
    Dim y As Long
    Dim x As Long
    Dim bmpY As Long
    Dim byteOffset As Long
    Dim bitMask As Long

    modSize = UBound(modules, 1) - LBound(modules, 1) + 1
    totalMods = modSize + quietZone * 2

    scalePx = targetMinPx \ totalMods
    If scalePx < 2 Then scalePx = 2
    If scalePx > 10 Then scalePx = 10

    imgPx = totalMods * scalePx
    rowStride = ((imgPx + 31&) \ 32&) * 4&
    pixelDataSize = rowStride * imgPx
    fileSize = 62& + pixelDataSize

    ' Byte array initializes to 0 = Palette Index 0 (White quiet zone & light modules)
    ReDim buf(0 To fileSize - 1)

    ' --- BITMAPFILEHEADER (14 bytes) ---
    buf(0) = &H42 ' "B"
    buf(1) = &H4D ' "M"
    WriteUInt32LE buf, 2, fileSize
    ' Bytes 6..9 reserved = 0
    WriteUInt32LE buf, 10, 62& ' Pixel data offset

    ' --- BITMAPINFOHEADER (40 bytes) ---
    WriteUInt32LE buf, 14, 40&            ' Header size
    WriteUInt32LE buf, 18, imgPx          ' Width (px)
    WriteUInt32LE buf, 22, imgPx          ' Height (px, positive = bottom-up)
    WriteUInt16LE buf, 26, 1&             ' Color planes = 1
    WriteUInt16LE buf, 28, 1&             ' Bits per pixel = 1 (monochrome)
    WriteUInt32LE buf, 30, 0&             ' Compression = BI_RGB (0)
    WriteUInt32LE buf, 34, pixelDataSize  ' Image size (bytes)
    WriteUInt32LE buf, 38, 2835&          ' X pixels/meter (72 DPI)
    WriteUInt32LE buf, 42, 2835&          ' Y pixels/meter (72 DPI)
    WriteUInt32LE buf, 46, 2&             ' Colors used = 2
    WriteUInt32LE buf, 50, 2&             ' Important colors = 2

    ' --- Color Table (8 bytes: BGRA) ---
    ' Index 0: White
    buf(54) = &HFF
    buf(55) = &HFF
    buf(56) = &HFF
    buf(57) = &H0
    ' Index 1: Black
    buf(58) = &H0
    buf(59) = &H0
    buf(60) = &H0
    buf(61) = &H0

    ' --- Pixel Data (set bit to 1 for dark modules) ---
    For mr = 0 To modSize - 1
        For mc = 0 To modSize - 1
            If modules(mr, mc) Then
                For py = 0 To scalePx - 1
                    y = (quietZone + mr) * scalePx + py
                    bmpY = imgPx - 1 - y
                    For px = 0 To scalePx - 1
                        x = (quietZone + mc) * scalePx + px
                        byteOffset = 62& + bmpY * rowStride + (x \ 8&)
                        bitMask = BitMaskMsb(x Mod 8&)
                        buf(byteOffset) = buf(byteOffset) Or CByte(bitMask)
                    Next px
                Next py
            End If
        Next mc
    Next mr

    BuildQrBmpBytes = buf
End Function

Private Function InsertQrAsBmpPicture( _
    ByVal ws As Worksheet, _
    ByRef modules() As Boolean, _
    ByVal posLeft As Single, _
    ByVal posTop As Single, _
    ByVal displaySizePt As Single, _
    ByVal shapeName As String _
) As Shape
    Dim bmpBytes() As Byte
    Dim tempDir As String
    Dim tempPath As String
    Dim fNum As Integer
    Dim shp As Shape

    tempDir = GetWindowsTempDir()
    If Len(tempDir) = 0 Then
        Err.Raise vbObjectError + 1101, "modQrRenderer", "Windows TEMP directory unavailable."
    End If

    gTempCounter = gTempCounter + 1
    tempPath = tempDir & "excel_qr_" & CStr(gTempCounter) & "_" & Format$(Timer * 100, "0") & ".bmp"
    bmpBytes = BuildQrBmpBytes(modules, QR_QUIET_ZONE, 240)

    On Error GoTo CleanupErr
    fNum = FreeFile
    Open tempPath For Binary Access Write As #fNum
    Put #fNum, , bmpBytes
    Close #fNum
    fNum = 0

    Set shp = ws.Shapes.AddPicture( _
        Filename:=tempPath, _
        LinkToFile:=MSO_FALSE, _
        SaveWithDocument:=MSO_TRUE, _
        Left:=posLeft, _
        Top:=posTop, _
        Width:=displaySizePt, _
        Height:=displaySizePt _
    )

    On Error Resume Next
    Kill tempPath
    On Error GoTo 0

    Set InsertQrAsBmpPicture = shp
    Exit Function

CleanupErr:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If fNum <> 0 Then Close #fNum
    Kill tempPath
    On Error GoTo 0
    Err.Raise errNum, "modQrRenderer.InsertQrAsBmpPicture", errDesc
End Function

' -----------------------------------------------------------------------------
' Zero-Disk-I/O Fallback: Horizontal Run-Length Encoded Grouped Shapes
' -----------------------------------------------------------------------------
Private Function InsertQrAsGroupedShapes( _
    ByVal ws As Worksheet, _
    ByRef modules() As Boolean, _
    ByVal posLeft As Single, _
    ByVal posTop As Single, _
    ByVal displaySizePt As Single, _
    ByVal shapeName As String _
) As Shape
    Dim modSize As Long
    Dim totalMods As Long
    Dim modPt As Single
    Dim names() As String
    Dim nameCount As Long
    Dim cap As Long
    Dim bg As Shape
    Dim rect As Shape
    Dim r As Long
    Dim c As Long
    Dim runStart As Long
    Dim runLen As Long
    Dim grp As Shape
    Dim prefix As String

    modSize = UBound(modules, 1) - LBound(modules, 1) + 1
    totalMods = modSize + QR_QUIET_ZONE * 2
    modPt = displaySizePt / CSng(totalMods)

    gTempCounter = gTempCounter + 1
    prefix = "QR_TMP_" & CStr(gTempCounter) & "_"

    cap = 256
    ReDim names(0 To cap - 1)
    nameCount = 0

    ' White background rectangle (includes 4-module quiet zone)
    Set bg = ws.Shapes.AddShape(MSO_SHAPE_RECTANGLE, posLeft, posTop, displaySizePt, displaySizePt)
    bg.Name = prefix & "BG"
    bg.Fill.Visible = MSO_TRUE
    bg.Fill.Solid
    bg.Fill.ForeColor.RGB = RGB(255, 255, 255)
    bg.Line.Visible = MSO_FALSE
    names(nameCount) = bg.Name
    nameCount = nameCount + 1

    ' Horizontal RLE black rectangles for dark modules
    For r = 0 To modSize - 1
        c = 0
        Do While c < modSize
            If modules(r, c) Then
                runStart = c
                Do While c < modSize
                    If Not modules(r, c) Then Exit Do
                    c = c + 1
                Loop
                runLen = c - runStart

                ' Slight overlap (+0.15 pt) prevents hairline anti-aliasing gaps at arbitrary zoom
                Set rect = ws.Shapes.AddShape( _
                    MSO_SHAPE_RECTANGLE, _
                    posLeft + (QR_QUIET_ZONE + runStart) * modPt, _
                    posTop + (QR_QUIET_ZONE + r) * modPt, _
                    runLen * modPt + 0.15!, _
                    modPt + 0.15! _
                )
                rect.Name = prefix & CStr(nameCount)
                rect.Fill.Visible = MSO_TRUE
                rect.Fill.Solid
                rect.Fill.ForeColor.RGB = RGB(0, 0, 0)
                rect.Line.Visible = MSO_FALSE

                If nameCount >= cap Then
                    cap = cap * 2
                    ReDim Preserve names(0 To cap - 1)
                End If
                names(nameCount) = rect.Name
                nameCount = nameCount + 1
            Else
                c = c + 1
            End If
        Loop
    Next r

    ReDim Preserve names(0 To nameCount - 1)
    If nameCount > 1 Then
        Set grp = ws.Shapes.Range(names).Group
    Else
        Set grp = bg
    End If

    Set InsertQrAsGroupedShapes = grp
End Function

' -----------------------------------------------------------------------------
' Shape Styling & Visible-Window Smart Placement
' -----------------------------------------------------------------------------
Private Sub StyleQrShape(ByVal shp As Shape, ByVal shapeName As String)
    On Error Resume Next
    shp.Name = shapeName
    shp.Placement = XL_FREE_FLOATING
    shp.LockAspectRatio = MSO_TRUE
    shp.Line.Visible = MSO_TRUE
    shp.Line.ForeColor.RGB = RGB(205, 205, 205)
    shp.Line.Weight = 0.75!
    On Error GoTo 0
End Sub

Private Sub ComputeQrPosition( _
    ByVal ws As Worksheet, _
    ByVal anchorCell As Range, _
    ByVal displaySizePt As Single, _
    ByRef outLeft As Single, _
    ByRef outTop As Single _
)
    Const GAP_PT As Single = 12!
    Dim visRange As Range
    Dim visLeft As Single
    Dim visTop As Single
    Dim visRight As Single
    Dim visBottom As Single

    outLeft = CSng(anchorCell.Left + anchorCell.Width) + GAP_PT
    outTop = CSng(anchorCell.Top)

    On Error Resume Next
    If Not ActiveWindow Is Nothing Then
        Set visRange = ActiveWindow.VisibleRange
    End If
    On Error GoTo 0

    If Not visRange Is Nothing Then
        visLeft = CSng(visRange.Left)
        visTop = CSng(visRange.Top)
        visRight = CSng(visRange.Left + visRange.Width)
        visBottom = CSng(visRange.Top + visRange.Height)

        ' Flip to left of cell if overflowing right edge of visible area
        If outLeft + displaySizePt > visRight - 6! Then
            outLeft = CSng(anchorCell.Left) - displaySizePt - GAP_PT
            If outLeft < visLeft + 6! Then
                outLeft = visRight - displaySizePt - 12!
                If outLeft < visLeft + 6! Then outLeft = visLeft + 6!
            End If
        End If

        ' Shift upward if overflowing bottom edge of visible area
        If outTop + displaySizePt > visBottom - 6! Then
            outTop = visBottom - displaySizePt - 12!
            If outTop < visTop + 6! Then outTop = visTop + 6!
        End If
    End If

    If outLeft < 4! Then outLeft = 4!
    If outTop < 4! Then outTop = 4!
End Sub

' -----------------------------------------------------------------------------
' Low-Level Helpers
' -----------------------------------------------------------------------------
Private Function GetWindowsTempDir() As String
    Dim d As String
    d = Trim$(Environ$("TEMP"))
    If Len(d) = 0 Then d = Trim$(Environ$("TMP"))
    If Len(d) > 0 Then
        If Right$(d, 1) <> "\" Then d = d & "\"
    End If
    GetWindowsTempDir = d
End Function

Private Sub WriteUInt16LE(ByRef buf() As Byte, ByVal offset As Long, ByVal numVal As Long)
    buf(offset) = CByte(numVal And &HFF&)
    buf(offset + 1) = CByte((numVal \ 256&) And &HFF&)
End Sub

Private Sub WriteUInt32LE(ByRef buf() As Byte, ByVal offset As Long, ByVal numVal As Long)
    buf(offset) = CByte(numVal And &HFF&)
    buf(offset + 1) = CByte((numVal \ 256&) And &HFF&)
    buf(offset + 2) = CByte((numVal \ 65536) And &HFF&)
    buf(offset + 3) = CByte((numVal \ 16777216) And &HFF&)
End Sub

Private Function BitMaskMsb(ByVal bitIndex As Long) As Long
    Select Case bitIndex
        Case 0: BitMaskMsb = 128
        Case 1: BitMaskMsb = 64
        Case 2: BitMaskMsb = 32
        Case 3: BitMaskMsb = 16
        Case 4: BitMaskMsb = 8
        Case 5: BitMaskMsb = 4
        Case 6: BitMaskMsb = 2
        Case 7: BitMaskMsb = 1
    End Select
End Function
