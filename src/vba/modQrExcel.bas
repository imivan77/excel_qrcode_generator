Attribute VB_Name = "modQrExcel"
Option Explicit
Option Base 0

' =============================================================================
' modQrExcel.bas
' Excel Event Handlers, Selection Tracking, Toggle & Stamp Macros
' 100% Offline, Windows Excel (32-bit & 64-bit VBA7)
' =============================================================================

Public Const QR_DEFAULT_ECC As Long = 1 ' 0=L (~7%), 1=M (~15%), 2=Q (~25%), 3=H (~30%)
Public Const QR_TOGGLE_SHORTCUT As String = "^+q" ' Ctrl+Shift+Q

Private gAutoQrEnabled As Boolean
Private gInitialized As Boolean
Private gLastSheetName As String
Private gLastCellAddress As String
Private gLastText As String
Private gStampCounter As Long

' -----------------------------------------------------------------------------
' Lifecycle Hooks (called by ThisWorkbook)
' -----------------------------------------------------------------------------
Public Sub InitAutoQR()
    gAutoQrEnabled = True
    gInitialized = True
    gLastSheetName = ""
    gLastCellAddress = ""
    gLastText = ""

    On Error Resume Next
    Application.OnKey QR_TOGGLE_SHORTCUT, "ToggleAutoQR"
    Application.StatusBar = "Auto QR: ON (Select any non-empty cell; press Ctrl+Shift+Q to toggle)"
    On Error GoTo 0
End Sub

Public Sub CleanupAutoQR()
    Dim ws As Worksheet

    On Error Resume Next
    Application.OnKey QR_TOGGLE_SHORTCUT
    Application.StatusBar = False

    For Each ws In ThisWorkbook.Worksheets
        RemoveQrPreviewFromSheet ws
    Next ws

    gLastSheetName = ""
    gLastCellAddress = ""
    gLastText = ""
    On Error GoTo 0
End Sub

' -----------------------------------------------------------------------------
' Automatic Selection Handler (called from Workbook_SheetSelectionChange)
' -----------------------------------------------------------------------------
Public Sub HandleSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Dim ws As Worksheet
    Dim cellText As String
    Dim modules() As Boolean
    Dim prevScreenUpdating As Boolean
    Dim prevEnableEvents As Boolean

    If Not gInitialized Then
        gAutoQrEnabled = True
        gInitialized = True
    End If

    If Not gAutoQrEnabled Then Exit Sub
    If Target Is Nothing Then Exit Sub
    If Not TypeOf Sh Is Worksheet Then Exit Sub

    Set ws = Sh
    If ws.ProtectContents Then Exit Sub

    prevScreenUpdating = Application.ScreenUpdating
    prevEnableEvents = Application.EnableEvents

    On Error GoTo ErrHandler
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    ' Clean up stale preview if user switched worksheets
    If Len(gLastSheetName) > 0 And gLastSheetName <> ws.Name Then
        RemoveQrPreviewByName gLastSheetName
        gLastSheetName = ""
        gLastCellAddress = ""
        gLastText = ""
    End If

    ' Multi-cell selection -> hide floating preview
    If Target.Cells.CountLarge > 1 Then
        RemoveQrPreviewFromSheet ws
        gLastCellAddress = ""
        gLastText = ""
        GoTo CleanExit
    End If

    cellText = ExtractCellText(Target)
    If Len(cellText) = 0 Then
        RemoveQrPreviewFromSheet ws
        gLastCellAddress = ""
        gLastText = ""
        GoTo CleanExit
    End If

    ' Avoid redundant work if clicking the exact same cell with unchanged text
    If ws.Name = gLastSheetName And Target.Address = gLastCellAddress And cellText = gLastText Then
        If ShapeExists(ws, QR_PREVIEW_SHAPE_NAME) Then
            GoTo CleanExit
        End If
    End If

    RemoveQrPreviewFromSheet ws

    modules = EncodeTextToQrMatrix(cellText, QR_DEFAULT_ECC)
    RenderQrToSheet ws, Target, modules, QR_PREVIEW_SHAPE_NAME, QR_DISPLAY_SIZE_PT

    gLastSheetName = ws.Name
    gLastCellAddress = Target.Address
    gLastText = cellText

CleanExit:
    Application.ScreenUpdating = prevScreenUpdating
    Application.EnableEvents = prevEnableEvents
    Exit Sub

ErrHandler:
    On Error Resume Next
    RemoveQrPreviewFromSheet ws
    Application.StatusBar = "Auto QR: " & Err.Description
    Application.ScreenUpdating = prevScreenUpdating
    Application.EnableEvents = prevEnableEvents
End Sub

' -----------------------------------------------------------------------------
' User Macros (Alt+F8 or Ctrl+Shift+Q)
' -----------------------------------------------------------------------------
Public Sub ToggleAutoQR()
    Dim ws As Worksheet

    If Not gInitialized Then
        gAutoQrEnabled = True
        gInitialized = True
    End If

    gAutoQrEnabled = Not gAutoQrEnabled

    If gAutoQrEnabled Then
        Application.StatusBar = "Auto QR: ON (Ctrl+Shift+Q to toggle)"
        On Error Resume Next
        If TypeOf ActiveSheet Is Worksheet And TypeOf Selection Is Range Then
            gLastCellAddress = ""
            gLastText = ""
            HandleSelectionChange ActiveSheet, Selection
        End If
        On Error GoTo 0
    Else
        On Error Resume Next
        For Each ws In ThisWorkbook.Worksheets
            RemoveQrPreviewFromSheet ws
        Next ws
        gLastSheetName = ""
        gLastCellAddress = ""
        gLastText = ""
        Application.StatusBar = "Auto QR: OFF (Ctrl+Shift+Q to re-enable)"
        On Error GoTo 0
    End If
End Sub

Public Sub ClearAutoQR()
    Dim ws As Worksheet

    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        RemoveQrPreviewFromSheet ws
    Next ws
    gLastSheetName = ""
    gLastCellAddress = ""
    gLastText = ""
    Application.StatusBar = False
    On Error GoTo 0
End Sub

' Inserts a permanent (stamped) QR code next to the currently selected cell
Public Sub StampQRAtSelection()
    Dim ws As Worksheet
    Dim cell As Range
    Dim cellText As String
    Dim modules() As Boolean
    Dim stampName As String
    Dim prevScreenUpdating As Boolean

    If Not TypeOf ActiveSheet Is Worksheet Then Exit Sub
    If Not TypeOf Selection Is Range Then Exit Sub

    Set ws = ActiveSheet
    If ws.ProtectContents Then
        MsgBox "Cannot stamp QR code on a protected worksheet.", vbExclamation, "QR Code Generator"
        Exit Sub
    End If

    Set cell = Selection.Cells(1, 1)
    cellText = ExtractCellText(cell)
    If Len(cellText) = 0 Then
        MsgBox "Please select a non-empty cell to stamp a QR code.", vbInformation, "QR Code Generator"
        Exit Sub
    End If

    prevScreenUpdating = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    RemoveQrPreviewFromSheet ws
    gStampCounter = gStampCounter + 1
    stampName = "QR_STAMP_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & CStr(gStampCounter)

    modules = EncodeTextToQrMatrix(cellText, QR_DEFAULT_ECC)
    RenderQrToSheet ws, cell, modules, stampName, QR_DISPLAY_SIZE_PT

    Application.ScreenUpdating = prevScreenUpdating
    Application.StatusBar = "Stamped permanent QR code (" & stampName & ") for " & cell.Address(False, False)
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = prevScreenUpdating
    MsgBox "Failed to generate QR code: " & Err.Description, vbExclamation, "QR Code Generator"
End Sub

' -----------------------------------------------------------------------------
' Helpers
' -----------------------------------------------------------------------------
Public Sub RemoveQrPreviewFromSheet(ByVal Sh As Object)
    Dim ws As Worksheet
    If Not TypeOf Sh Is Worksheet Then Exit Sub
    Set ws = Sh
    If ws.ProtectContents Then Exit Sub
    On Error Resume Next
    ws.Shapes(QR_PREVIEW_SHAPE_NAME).Delete
    On Error GoTo 0
End Sub

Private Sub RemoveQrPreviewByName(ByVal sheetName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    If Not ws Is Nothing Then
        RemoveQrPreviewFromSheet ws
    End If
    On Error GoTo 0
End Sub

Private Function ShapeExists(ByVal ws As Worksheet, ByVal shapeName As String) As Boolean
    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    ShapeExists = Not (shp Is Nothing)
    On Error GoTo 0
End Function

Private Function ExtractCellText(ByVal cell As Range) As String
    Dim v As Variant
    Dim displayed As String

    v = cell.Value
    If IsError(v) Then
        ExtractCellText = ""
        Exit Function
    End If
    If IsEmpty(v) Then
        ExtractCellText = ""
        Exit Function
    End If

    displayed = Trim$(CStr(cell.Text))
    ' If column is too narrow, Excel returns "####" for .Text -> fall back to raw value
    If Len(displayed) = 0 Or displayed = String$(Len(displayed), "#") Then
        displayed = Trim$(CStr(v))
    End If

    ExtractCellText = displayed
End Function
