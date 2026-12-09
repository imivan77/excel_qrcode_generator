Attribute VB_Name = "modQrCore"
Option Explicit
Option Base 0

' =============================================================================
' modQrCore.bas
' Pure VBA ISO/IEC 18004 QR Code Encoder (100% Offline, Zero Dependencies)
' Supports:
'   - Byte Mode with Pure-VBA UTF-8 Encoding (ASCII, Unicode, CJK, Surrogate Pairs)
'   - Versions 1 to 40 (up to 2,953 UTF-8 bytes at Level L / 2,331 bytes at Level M)
'   - Error Correction Levels L, M, Q, H
'   - GF(256) Reed-Solomon Error Correction (primitive polynomial 0x11D)
'   - All 8 ISO Mask Patterns with N1-N4 Penalty Evaluation
'   - BCH(15,5) Format Info & BCH(18,6) Version Info
' Compatible with 32-bit and 64-bit Windows Excel (VBA7)
' =============================================================================

Public Const QR_ECC_LOW As Long = 0       ' ~7% recovery
Public Const QR_ECC_MEDIUM As Long = 1    ' ~15% recovery (default)
Public Const QR_ECC_QUARTILE As Long = 2  ' ~25% recovery
Public Const QR_ECC_HIGH As Long = 3      ' ~30% recovery

Private Const PENALTY_N1 As Long = 3
Private Const PENALTY_N2 As Long = 3
Private Const PENALTY_N3 As Long = 40
Private Const PENALTY_N4 As Long = 10

' -----------------------------------------------------------------------------
' Public Entry Point: Encodes a VBA String into a 0-based 2D Boolean Matrix
' True = dark module, False = light module.
' -----------------------------------------------------------------------------
Public Function EncodeTextToQrMatrix( _
    ByVal text As String, _
    Optional ByVal eccLevel As Long = QR_ECC_MEDIUM _
) As Boolean()
    Dim utf8Bytes() As Byte
    Dim byteCount As Long
    Dim version As Long
    Dim size As Long
    Dim dataCodewords() As Byte
    Dim allCodewords() As Byte
    Dim modules() As Boolean
    Dim isFunction() As Boolean
    Dim bestMask As Long
    Dim bestPenalty As Long
    Dim mask As Long
    Dim penalty As Long

    utf8Bytes = TextToUtf8Bytes(text, byteCount)
    version = SelectMinVersion(byteCount, eccLevel)
    If version = 0 Then
        Err.Raise vbObjectError + 1001, "modQrCore.EncodeTextToQrMatrix", _
            "Text length (" & CStr(byteCount) & " UTF-8 bytes) exceeds maximum QR capacity for selected EC level."
    End If

    size = version * 4 + 17
    dataCodewords = BuildDataCodewords(utf8Bytes, byteCount, version, eccLevel)
    allCodewords = AddEccAndInterleave(dataCodewords, version, eccLevel)

    ReDim modules(0 To size - 1, 0 To size - 1)
    ReDim isFunction(0 To size - 1, 0 To size - 1)

    DrawFunctionPatterns modules, isFunction, version
    DrawCodewords modules, isFunction, allCodewords, size

    bestMask = 0
    bestPenalty = &H7FFFFFFF

    For mask = 0 To 7
        ApplyMask modules, isFunction, size, mask
        DrawFormatBits modules, isFunction, size, eccLevel, mask
        penalty = ComputePenaltyScore(modules, size)
        If penalty < bestPenalty Then
            bestPenalty = penalty
            bestMask = mask
        End If
        ' Undo mask before trying next mask
        ApplyMask modules, isFunction, size, mask
    Next mask

    ' Apply winning mask and final format bits
    ApplyMask modules, isFunction, size, bestMask
    DrawFormatBits modules, isFunction, size, eccLevel, bestMask

    EncodeTextToQrMatrix = modules
End Function

' -----------------------------------------------------------------------------
' Pure-VBA UTF-8 Encoder (handles BMP and UTF-16 surrogate pairs)
' -----------------------------------------------------------------------------
Public Function TextToUtf8Bytes(ByVal text As String, ByRef outLen As Long) As Byte()
    Dim charCount As Long
    Dim buf() As Byte
    Dim pos As Long
    Dim i As Long
    Dim u1 As Long
    Dim u2 As Long
    Dim cp As Long

    charCount = Len(text)
    If charCount = 0 Then
        outLen = 0
        ReDim buf(0 To 0)
        TextToUtf8Bytes = buf
        Exit Function
    End If

    ' Worst case: 3 bytes per UTF-16 code unit (surrogate pair = 2 units -> 4 bytes)
    ReDim buf(0 To charCount * 3 - 1)
    pos = 0
    i = 1

    Do While i <= charCount
        u1 = CLng(AscW(Mid$(text, i, 1))) And &HFFFF&

        If u1 < &H80& Then
            buf(pos) = CByte(u1)
            pos = pos + 1
        ElseIf u1 < &H800& Then
            buf(pos) = CByte(&HC0& Or (u1 \ &H40&))
            buf(pos + 1) = CByte(&H80& Or (u1 And &H3F&))
            pos = pos + 2
        ElseIf u1 >= &HD800& And u1 <= &HDBFF& And i < charCount Then
            u2 = CLng(AscW(Mid$(text, i + 1, 1))) And &HFFFF&
            If u2 >= &HDC00& And u2 <= &HDFFF& Then
                cp = &H10000 + ((u1 - &HD800&) * &H400&) + (u2 - &HDC00&)
                buf(pos) = CByte(&HF0& Or (cp \ &H40000))
                buf(pos + 1) = CByte(&H80& Or ((cp \ &H1000&) And &H3F&))
                buf(pos + 2) = CByte(&H80& Or ((cp \ &H40&) And &H3F&))
                buf(pos + 3) = CByte(&H80& Or (cp And &H3F&))
                pos = pos + 4
                i = i + 1
            Else
                ' Unpaired high surrogate -> U+FFFD replacement
                buf(pos) = &HEF
                buf(pos + 1) = &HBF
                buf(pos + 2) = &HBD
                pos = pos + 3
            End If
        ElseIf u1 >= &HD800& And u1 <= &HDFFF& Then
            ' Unpaired surrogate -> U+FFFD replacement
            buf(pos) = &HEF
            buf(pos + 1) = &HBF
            buf(pos + 2) = &HBD
            pos = pos + 3
        Else
            buf(pos) = CByte(&HE0& Or (u1 \ &H1000&))
            buf(pos + 1) = CByte(&H80& Or ((u1 \ &H40&) And &H3F&))
            buf(pos + 2) = CByte(&H80& Or (u1 And &H3F&))
            pos = pos + 3
        End If

        i = i + 1
    Loop

    outLen = pos
    If outLen > 0 Then
        ReDim Preserve buf(0 To outLen - 1)
    Else
        ReDim buf(0 To 0)
    End If
    TextToUtf8Bytes = buf
End Function

' -----------------------------------------------------------------------------
' ISO/IEC 18004 Table 9 Lookup Tables (Versions 1..40, EC Levels L, M, Q, H)
' -----------------------------------------------------------------------------
Private Function GetEccCodewordsPerBlock(ByVal version As Long, ByVal eccLevel As Long) As Long
    Dim rowStr As String
    Dim parts() As String

    Select Case eccLevel
        Case QR_ECC_LOW
            rowStr = "7,10,15,20,26,18,20,24,30,18,20,24,26,30,22,24,28,30,28,28,28,28,30,30,26,28,30,30,30,30,30,30,30,30,30,30,30,30,30,30"
        Case QR_ECC_MEDIUM
            rowStr = "10,16,26,18,24,16,18,22,22,26,30,22,22,24,24,28,28,26,26,26,26,28,28,28,28,28,28,28,28,28,28,28,28,28,28,28,28,28,28,28"
        Case QR_ECC_QUARTILE
            rowStr = "13,22,18,26,18,24,18,22,20,24,28,26,24,20,30,24,28,28,26,30,28,30,30,30,30,28,30,30,30,30,30,30,30,30,30,30,30,30,30,30"
        Case QR_ECC_HIGH
            rowStr = "17,28,22,16,22,28,26,26,24,28,24,28,22,24,24,30,28,28,26,28,30,24,30,30,30,30,30,30,30,30,30,30,30,30,30,30,30,30,30,30"
    End Select

    parts = Split(rowStr, ",")
    GetEccCodewordsPerBlock = CLng(parts(version - 1))
End Function

Private Function GetNumEccBlocks(ByVal version As Long, ByVal eccLevel As Long) As Long
    Dim rowStr As String
    Dim parts() As String

    Select Case eccLevel
        Case QR_ECC_LOW
            rowStr = "1,1,1,1,1,2,2,2,2,4,4,4,4,4,6,6,6,6,7,8,8,9,9,10,12,12,12,13,14,15,16,17,18,19,19,20,21,22,24,25"
        Case QR_ECC_MEDIUM
            rowStr = "1,1,1,2,2,4,4,4,5,5,5,8,9,9,10,10,11,13,14,16,17,17,18,20,21,23,25,26,28,29,31,33,35,37,38,40,43,45,47,49"
        Case QR_ECC_QUARTILE
            rowStr = "1,1,2,2,4,4,6,6,8,8,8,10,12,16,12,17,16,18,21,20,23,23,25,27,29,34,34,35,38,40,43,45,48,51,53,56,59,62,65,68"
        Case QR_ECC_HIGH
            rowStr = "1,1,2,4,4,4,5,6,8,8,11,11,16,16,18,16,19,21,25,25,25,34,30,32,35,37,40,42,45,48,51,54,57,60,63,66,70,74,77,81"
    End Select

    parts = Split(rowStr, ",")
    GetNumEccBlocks = CLng(parts(version - 1))
End Function

' Exact total raw data bits available in a QR symbol of the given version
Private Function GetNumRawDataModules(ByVal version As Long) As Long
    Dim result As Long
    Dim numAlign As Long

    result = (16& * version + 128&) * version + 64&
    If version >= 2 Then
        numAlign = (version \ 7) + 2
        result = result - (25& * numAlign - 10&) * numAlign + 55&
        If version >= 7 Then
            result = result - 36&
        End If
    End If
    GetNumRawDataModules = result
End Function

Private Function GetNumDataCodewords(ByVal version As Long, ByVal eccLevel As Long) As Long
    GetNumDataCodewords = (GetNumRawDataModules(version) \ 8) _
        - GetEccCodewordsPerBlock(version, eccLevel) * GetNumEccBlocks(version, eccLevel)
End Function

Private Function SelectMinVersion(ByVal byteCount As Long, ByVal eccLevel As Long) As Long
    Dim v As Long
    Dim countBits As Long
    Dim requiredBits As Long
    Dim capacityBits As Long

    For v = 1 To 40
        If v <= 9 Then
            countBits = 8
        Else
            countBits = 16
        End If
        requiredBits = 4 + countBits + byteCount * 8
        capacityBits = GetNumDataCodewords(v, eccLevel) * 8
        If requiredBits <= capacityBits Then
            SelectMinVersion = v
            Exit Function
        End If
    Next v
    SelectMinVersion = 0
End Function

' -----------------------------------------------------------------------------
' Bitstream Packing (Byte Mode 0100 + Count + UTF-8 Payload + Terminator + Pad)
' -----------------------------------------------------------------------------
Private Function BuildDataCodewords( _
    ByRef utf8Bytes() As Byte, _
    ByVal byteCount As Long, _
    ByVal version As Long, _
    ByVal eccLevel As Long _
) As Byte()
    Dim dataCapacityBytes As Long
    Dim dataCapacityBits As Long
    Dim bits() As Byte
    Dim bitPos As Long
    Dim countBits As Long
    Dim i As Long
    Dim termBits As Long
    Dim outBytes() As Byte
    Dim byteIdx As Long
    Dim padToggle As Boolean
    Dim b As Long
    Dim k As Long

    dataCapacityBytes = GetNumDataCodewords(version, eccLevel)
    dataCapacityBits = dataCapacityBytes * 8
    ReDim bits(0 To dataCapacityBits - 1)
    bitPos = 0

    ' Mode indicator: Byte mode = 0100
    AppendBits bits, bitPos, 4, 4

    ' Character count indicator: 8 bits (v1..9) or 16 bits (v10..40)
    If version <= 9 Then
        countBits = 8
    Else
        countBits = 16
    End If
    AppendBits bits, bitPos, byteCount, countBits

    ' Payload bytes
    For i = 0 To byteCount - 1
        AppendBits bits, bitPos, CLng(utf8Bytes(i)), 8
    Next i

    ' Terminator (up to 4 zero bits)
    termBits = dataCapacityBits - bitPos
    If termBits > 4 Then termBits = 4
    AppendBits bits, bitPos, 0, termBits

    ' Zero-pad to byte boundary
    Do While (bitPos Mod 8) <> 0
        AppendBits bits, bitPos, 0, 1
    Loop

    ' Pack bits into bytes
    ReDim outBytes(0 To dataCapacityBytes - 1)
    byteIdx = 0
    For i = 0 To bitPos - 1 Step 8
        b = 0
        For k = 0 To 7
            b = b * 2 + CLng(bits(i + k))
        Next k
        outBytes(byteIdx) = CByte(b)
        byteIdx = byteIdx + 1
    Next i

    ' Pad remaining capacity with alternating 0xEC and 0x11
    padToggle = True
    Do While byteIdx < dataCapacityBytes
        If padToggle Then
            outBytes(byteIdx) = &HEC
        Else
            outBytes(byteIdx) = &H11
        End If
        padToggle = Not padToggle
        byteIdx = byteIdx + 1
    Loop

    BuildDataCodewords = outBytes
End Function

Private Sub AppendBits(ByRef bits() As Byte, ByRef bitPos As Long, ByVal bitValue As Long, ByVal bitLen As Long)
    Dim i As Long
    Dim divisor As Long

    For i = bitLen - 1 To 0 Step -1
        divisor = Pow2Long(i)
        bits(bitPos) = CByte((bitValue \ divisor) And 1&)
        bitPos = bitPos + 1
    Next i
End Sub

Private Function Pow2Long(ByVal exp As Long) As Long
    Static table(0 To 30) As Long
    Static initialized As Boolean
    Dim i As Long

    If Not initialized Then
        table(0) = 1
        For i = 1 To 30
            table(i) = table(i - 1) * 2
        Next i
        initialized = True
    End If
    Pow2Long = table(exp)
End Function

' -----------------------------------------------------------------------------
' GF(256) Reed-Solomon Error Correction & Block Interleaving
' -----------------------------------------------------------------------------
Private Function GfMul(ByVal x As Long, ByVal y As Long) As Long
    Dim z As Long
    Dim i As Long
    Dim bitVal As Long

    z = 0
    For i = 7 To 0 Step -1
        z = (z * 2) Xor ((z \ 128) * &H11D&)
        bitVal = (y \ Pow2Long(i)) And 1&
        If bitVal <> 0 Then
            z = z Xor x
        End If
    Next i
    GfMul = z
End Function

Private Function ComputeRsGenerator(ByVal degree As Long) As Byte()
    Dim poly() As Byte
    Dim root As Long
    Dim i As Long
    Dim j As Long

    ReDim poly(0 To degree - 1)
    poly(degree - 1) = 1
    root = 1

    For i = 0 To degree - 1
        For j = 0 To degree - 1
            poly(j) = CByte(GfMul(CLng(poly(j)), root))
            If j + 1 < degree Then
                poly(j) = CByte(CLng(poly(j)) Xor CLng(poly(j + 1)))
            End If
        Next j
        root = GfMul(root, 2)
    Next i

    ComputeRsGenerator = poly
End Function

Private Function ComputeRsRemainder( _
    ByRef data() As Byte, _
    ByVal dataOffset As Long, _
    ByVal dataLen As Long, _
    ByRef gen() As Byte, _
    ByVal ecLen As Long _
) As Byte()
    Dim remBuf() As Byte
    Dim i As Long
    Dim j As Long
    Dim factor As Long

    ReDim remBuf(0 To ecLen - 1)
    For i = 0 To dataLen - 1
        factor = CLng(data(dataOffset + i)) Xor CLng(remBuf(0))
        For j = 0 To ecLen - 2
            remBuf(j) = remBuf(j + 1)
        Next j
        remBuf(ecLen - 1) = 0
        For j = 0 To ecLen - 1
            remBuf(j) = CByte(CLng(remBuf(j)) Xor GfMul(CLng(gen(j)), factor))
        Next j
    Next i

    ComputeRsRemainder = remBuf
End Function

Private Function AddEccAndInterleave( _
    ByRef dataCodewords() As Byte, _
    ByVal version As Long, _
    ByVal eccLevel As Long _
) As Byte()
    Dim numBlocks As Long
    Dim blockEccLen As Long
    Dim rawCodewords As Long
    Dim numShortBlocks As Long
    Dim shortBlockLen As Long
    Dim shortDataLen As Long
    Dim longDataLen As Long
    Dim gen() As Byte
    Dim eccBlocks() As Byte    ' 2D: (0 To numBlocks - 1, 0 To blockEccLen - 1)
    Dim blockStarts() As Long
    Dim blockLens() As Long
    Dim b As Long
    Dim offset As Long
    Dim curDataLen As Long
    Dim remBuf() As Byte
    Dim j As Long
    Dim result() As Byte
    Dim outPos As Long
    Dim i As Long

    numBlocks = GetNumEccBlocks(version, eccLevel)
    blockEccLen = GetEccCodewordsPerBlock(version, eccLevel)
    rawCodewords = GetNumRawDataModules(version) \ 8
    numShortBlocks = numBlocks - (rawCodewords Mod numBlocks)
    shortBlockLen = rawCodewords \ numBlocks
    shortDataLen = shortBlockLen - blockEccLen
    longDataLen = shortDataLen + 1

    gen = ComputeRsGenerator(blockEccLen)

    ReDim eccBlocks(0 To numBlocks - 1, 0 To blockEccLen - 1)
    ReDim blockStarts(0 To numBlocks - 1)
    ReDim blockLens(0 To numBlocks - 1)

    offset = 0
    For b = 0 To numBlocks - 1
        If b < numShortBlocks Then
            curDataLen = shortDataLen
        Else
            curDataLen = longDataLen
        End If
        blockStarts(b) = offset
        blockLens(b) = curDataLen

        remBuf = ComputeRsRemainder(dataCodewords, offset, curDataLen, gen, blockEccLen)
        For j = 0 To blockEccLen - 1
            eccBlocks(b, j) = remBuf(j)
        Next j

        offset = offset + curDataLen
    Next b

    ReDim result(0 To rawCodewords - 1)
    outPos = 0

    ' Interleave data codewords
    For i = 0 To longDataLen - 1
        For b = 0 To numBlocks - 1
            If i < blockLens(b) Then
                result(outPos) = dataCodewords(blockStarts(b) + i)
                outPos = outPos + 1
            End If
        Next b
    Next i

    ' Interleave EC codewords
    For i = 0 To blockEccLen - 1
        For b = 0 To numBlocks - 1
            result(outPos) = eccBlocks(b, i)
            outPos = outPos + 1
        Next b
    Next i

    AddEccAndInterleave = result
End Function

' -----------------------------------------------------------------------------
' Matrix Function Patterns (Finders, Timing, Alignment, Format & Version Info)
' -----------------------------------------------------------------------------
Private Sub SetFunctionModule( _
    ByRef modules() As Boolean, _
    ByRef isFunction() As Boolean, _
    ByVal row As Long, _
    ByVal col As Long, _
    ByVal isDark As Boolean _
)
    modules(row, col) = isDark
    isFunction(row, col) = True
End Sub

Private Sub DrawFunctionPatterns( _
    ByRef modules() As Boolean, _
    ByRef isFunction() As Boolean, _
    ByVal version As Long _
)
    Dim size As Long
    Dim i As Long
    Dim j As Long
    Dim alignPos() As Long
    Dim alignCount As Long

    size = version * 4 + 17

    ' Timing patterns (row 6 and col 6)
    For i = 0 To size - 1
        SetFunctionModule modules, isFunction, 6, i, (i Mod 2 = 0)
        SetFunctionModule modules, isFunction, i, 6, (i Mod 2 = 0)
    Next i

    ' Three 7x7 finder patterns + 1-module separators
    DrawFinderPattern modules, isFunction, size, 3, 3
    DrawFinderPattern modules, isFunction, size, 3, size - 4
    DrawFinderPattern modules, isFunction, size, size - 4, 3

    ' Alignment patterns (v >= 2)
    If version >= 2 Then
        alignPos = GetAlignmentPositions(version, alignCount)
        For i = 0 To alignCount - 1
            For j = 0 To alignCount - 1
                ' Skip the three corners overlapping finder patterns
                If Not ((i = 0 And j = 0) Or _
                        (i = 0 And j = alignCount - 1) Or _
                        (i = alignCount - 1 And j = 0)) Then
                    DrawAlignmentPattern modules, isFunction, alignPos(i), alignPos(j)
                End If
            Next j
        Next i
    End If

    ' Reserve format info areas (dummy mask 0; overwritten during mask evaluation)
    DrawFormatBits modules, isFunction, size, QR_ECC_LOW, 0

    ' Version info (v >= 7)
    If version >= 7 Then
        DrawVersionBits modules, isFunction, size, version
    End If
End Sub

Private Sub DrawFinderPattern( _
    ByRef modules() As Boolean, _
    ByRef isFunction() As Boolean, _
    ByVal size As Long, _
    ByVal centerRow As Long, _
    ByVal centerCol As Long _
)
    Dim dr As Long
    Dim dc As Long
    Dim r As Long
    Dim c As Long
    Dim dist As Long
    Dim absR As Long
    Dim absC As Long

    For dr = -4 To 4
        For dc = -4 To 4
            r = centerRow + dr
            c = centerCol + dc
            If r >= 0 And r < size And c >= 0 And c < size Then
                absR = Abs(dr)
                absC = Abs(dc)
                If absR > absC Then dist = absR Else dist = absC
                SetFunctionModule modules, isFunction, r, c, (dist <> 2 And dist <> 4)
            End If
        Next dc
    Next dr
End Sub

Private Sub DrawAlignmentPattern( _
    ByRef modules() As Boolean, _
    ByRef isFunction() As Boolean, _
    ByVal centerRow As Long, _
    ByVal centerCol As Long _
)
    Dim dr As Long
    Dim dc As Long
    Dim dist As Long
    Dim absR As Long
    Dim absC As Long

    For dr = -2 To 2
        For dc = -2 To 2
            absR = Abs(dr)
            absC = Abs(dc)
            If absR > absC Then dist = absR Else dist = absC
            SetFunctionModule modules, isFunction, centerRow + dr, centerCol + dc, (dist <> 1)
        Next dc
    Next dr
End Sub

Private Function GetAlignmentPositions(ByVal version As Long, ByRef outCount As Long) As Long()
    Dim numAlign As Long
    Dim stepSize As Long
    Dim pos() As Long
    Dim i As Long
    Dim curPos As Long

    numAlign = (version \ 7) + 2
    If version = 32 Then
        stepSize = 26
    Else
        stepSize = ((version * 4 + numAlign * 2 + 1) \ (numAlign * 2 - 2)) * 2
    End If

    ReDim pos(0 To numAlign - 1)
    pos(0) = 6
    curPos = version * 4 + 10
    For i = numAlign - 1 To 1 Step -1
        pos(i) = curPos
        curPos = curPos - stepSize
    Next i

    outCount = numAlign
    GetAlignmentPositions = pos
End Function

Private Sub DrawFormatBits( _
    ByRef modules() As Boolean, _
    ByRef isFunction() As Boolean, _
    ByVal size As Long, _
    ByVal eccLevel As Long, _
    ByVal mask As Long _
)
    Dim eccFormatBits As Long
    Dim data As Long
    Dim remVal As Long
    Dim bits As Long
    Dim i As Long
    Dim isDark As Boolean

    Select Case eccLevel
        Case QR_ECC_LOW:      eccFormatBits = 1
        Case QR_ECC_MEDIUM:   eccFormatBits = 0
        Case QR_ECC_QUARTILE: eccFormatBits = 3
        Case QR_ECC_HIGH:     eccFormatBits = 2
    End Select

    data = eccFormatBits * 8 + mask
    remVal = data
    For i = 0 To 9
        remVal = (remVal * 2) Xor ((remVal \ 512) * &H537&)
    Next i
    bits = ((data * 1024&) Or remVal) Xor &H5412&

    ' Copy 1: around top-left finder
    For i = 0 To 5
        isDark = ((bits \ Pow2Long(i)) And 1&) <> 0
        SetFunctionModule modules, isFunction, i, 8, isDark
    Next i
    SetFunctionModule modules, isFunction, 7, 8, (((bits \ 64&) And 1&) <> 0)
    SetFunctionModule modules, isFunction, 8, 8, (((bits \ 128&) And 1&) <> 0)
    SetFunctionModule modules, isFunction, 8, 7, (((bits \ 256&) And 1&) <> 0)
    For i = 9 To 14
        isDark = ((bits \ Pow2Long(i)) And 1&) <> 0
        SetFunctionModule modules, isFunction, 8, 14 - i, isDark
    Next i

    ' Copy 2: top-right & bottom-left
    For i = 0 To 7
        isDark = ((bits \ Pow2Long(i)) And 1&) <> 0
        SetFunctionModule modules, isFunction, 8, size - 1 - i, isDark
    Next i
    For i = 8 To 14
        isDark = ((bits \ Pow2Long(i)) And 1&) <> 0
        SetFunctionModule modules, isFunction, size - 15 + i, 8, isDark
    Next i

    ' Always-dark module at (4*v + 9, 8) = (size - 8, 8)
    SetFunctionModule modules, isFunction, size - 8, 8, True
End Sub

Private Sub DrawVersionBits( _
    ByRef modules() As Boolean, _
    ByRef isFunction() As Boolean, _
    ByVal size As Long, _
    ByVal version As Long _
)
    Dim remVal As Long
    Dim bits As Long
    Dim i As Long
    Dim a As Long
    Dim b As Long
    Dim isDark As Boolean

    remVal = version
    For i = 0 To 11
        remVal = (remVal * 2) Xor ((remVal \ 2048&) * &H1F25&)
    Next i
    bits = (version * 4096&) Or remVal

    For i = 0 To 17
        a = size - 11 + (i Mod 3)
        b = i \ 3
        isDark = ((bits \ Pow2Long(i)) And 1&) <> 0
        SetFunctionModule modules, isFunction, a, b, isDark
        SetFunctionModule modules, isFunction, b, a, isDark
    Next i
End Sub

' -----------------------------------------------------------------------------
' Zigzag Data Placement (bottom-right upward/downward, skipping column 6)
' -----------------------------------------------------------------------------
Private Sub DrawCodewords( _
    ByRef modules() As Boolean, _
    ByRef isFunction() As Boolean, _
    ByRef codewords() As Byte, _
    ByVal size As Long _
)
    Dim totalBits As Long
    Dim bitIdx As Long
    Dim rightCol As Long
    Dim upward As Boolean
    Dim vert As Long
    Dim row As Long
    Dim j As Long
    Dim col As Long
    Dim bitVal As Boolean
    Dim byteVal As Long

    totalBits = (UBound(codewords) - LBound(codewords) + 1) * 8
    bitIdx = 0
    upward = True

    rightCol = size - 1
    Do While rightCol >= 1
        If rightCol = 6 Then rightCol = 5 ' Skip vertical timing column

        For vert = 0 To size - 1
            If upward Then
                row = size - 1 - vert
            Else
                row = vert
            End If

            For j = 0 To 1
                col = rightCol - j
                If Not isFunction(row, col) Then
                    bitVal = False
                    If bitIdx < totalBits Then
                        byteVal = CLng(codewords(bitIdx \ 8))
                        bitVal = ((byteVal \ Pow2Long(7 - (bitIdx Mod 8))) And 1&) <> 0
                        bitIdx = bitIdx + 1
                    End If
                    modules(row, col) = bitVal
                End If
            Next j
        Next vert

        upward = Not upward
        rightCol = rightCol - 2
    Loop
End Sub

' -----------------------------------------------------------------------------
' Masking & ISO/IEC 18004 Penalty Scoring (Rules N1..N4)
' -----------------------------------------------------------------------------
Private Sub ApplyMask( _
    ByRef modules() As Boolean, _
    ByRef isFunction() As Boolean, _
    ByVal size As Long, _
    ByVal mask As Long _
)
    Dim r As Long
    Dim c As Long
    Dim invert As Boolean

    For r = 0 To size - 1
        For c = 0 To size - 1
            If Not isFunction(r, c) Then
                Select Case mask
                    Case 0: invert = ((r + c) Mod 2 = 0)
                    Case 1: invert = (r Mod 2 = 0)
                    Case 2: invert = (c Mod 3 = 0)
                    Case 3: invert = ((r + c) Mod 3 = 0)
                    Case 4: invert = (((r \ 2) + (c \ 3)) Mod 2 = 0)
                    Case 5: invert = (((r * c) Mod 2) + ((r * c) Mod 3) = 0)
                    Case 6: invert = ((((r * c) Mod 2) + ((r * c) Mod 3)) Mod 2 = 0)
                    Case 7: invert = ((((r + c) Mod 2) + ((r * c) Mod 3)) Mod 2 = 0)
                End Select
                If invert Then
                    modules(r, c) = Not modules(r, c)
                End If
            End If
        Next c
    Next r
End Sub

Private Function ComputePenaltyScore(ByRef modules() As Boolean, ByVal size As Long) As Long
    Dim result As Long
    Dim r As Long
    Dim c As Long
    Dim runColor As Boolean
    Dim runLen As Long
    Dim darkCount As Long
    Dim totalModules As Long
    Dim pctDiff As Long
    Dim curColor As Boolean

    result = 0

    ' Rule N1: 5+ consecutive same-color modules in rows
    For r = 0 To size - 1
        runColor = modules(r, 0)
        runLen = 1
        For c = 1 To size - 1
            curColor = modules(r, c)
            If curColor = runColor Then
                runLen = runLen + 1
                If runLen = 5 Then
                    result = result + PENALTY_N1
                ElseIf runLen > 5 Then
                    result = result + 1
                End If
            Else
                runColor = curColor
                runLen = 1
            End If
        Next c
    Next r

    ' Rule N1: 5+ consecutive same-color modules in columns
    For c = 0 To size - 1
        runColor = modules(0, c)
        runLen = 1
        For r = 1 To size - 1
            curColor = modules(r, c)
            If curColor = runColor Then
                runLen = runLen + 1
                If runLen = 5 Then
                    result = result + PENALTY_N1
                ElseIf runLen > 5 Then
                    result = result + 1
                End If
            Else
                runColor = curColor
                runLen = 1
            End If
        Next r
    Next c

    ' Rule N2: 2x2 same-color blocks
    For r = 0 To size - 2
        For c = 0 To size - 2
            curColor = modules(r, c)
            If curColor = modules(r, c + 1) And _
               curColor = modules(r + 1, c) And _
               curColor = modules(r + 1, c + 1) Then
                result = result + PENALTY_N2
            End If
        Next c
    Next r

    ' Rule N3: 1:1:3:1:1 finder-like patterns (10111010000 or 00001011101)
    For r = 0 To size - 1
        For c = 0 To size - 11
            If (modules(r, c) And Not modules(r, c + 1) And modules(r, c + 2) And modules(r, c + 3) And _
                modules(r, c + 4) And Not modules(r, c + 5) And modules(r, c + 6) And _
                Not modules(r, c + 7) And Not modules(r, c + 8) And Not modules(r, c + 9) And Not modules(r, c + 10)) Or _
               (Not modules(r, c) And Not modules(r, c + 1) And Not modules(r, c + 2) And Not modules(r, c + 3) And _
                modules(r, c + 4) And Not modules(r, c + 5) And modules(r, c + 6) And modules(r, c + 7) And _
                modules(r, c + 8) And Not modules(r, c + 9) And modules(r, c + 10)) Then
                result = result + PENALTY_N3
            End If
        Next c
    Next r

    For c = 0 To size - 1
        For r = 0 To size - 11
            If (modules(r, c) And Not modules(r + 1, c) And modules(r + 2, c) And modules(r + 3, c) And _
                modules(r + 4, c) And Not modules(r + 5, c) And modules(r + 6, c) And _
                Not modules(r + 7, c) And Not modules(r + 8, c) And Not modules(r + 9, c) And Not modules(r + 10, c)) Or _
               (Not modules(r, c) And Not modules(r + 1, c) And Not modules(r + 2, c) And Not modules(r + 3, c) And _
                modules(r + 4, c) And Not modules(r + 5, c) And modules(r + 6, c) And modules(r + 7, c) And _
                modules(r + 8, c) And Not modules(r + 9, c) And modules(r + 10, c)) Then
                result = result + PENALTY_N3
            End If
        Next r
    Next c

    ' Rule N4: Dark module ratio balance (every 5% deviation from 50%)
    darkCount = 0
    For r = 0 To size - 1
        For c = 0 To size - 1
            If modules(r, c) Then darkCount = darkCount + 1
        Next c
    Next r
    totalModules = size * size
    pctDiff = Abs(darkCount * 100& - totalModules * 50&) \ (totalModules * 5&)
    result = result + pctDiff * PENALTY_N4

    ComputePenaltyScore = result
End Function
