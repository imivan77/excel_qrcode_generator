VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

' =============================================================================
' ThisWorkbook.cls
' Paste into the "ThisWorkbook" module in Excel VBA Editor (Alt+F11),
' or let scripts/build_xlsm.py package everything automatically into an .xlsm.
' =============================================================================

Private Sub Workbook_Open()
    InitAutoQR
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    CleanupAutoQR
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    HandleSelectionChange Sh, Target
End Sub

Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    RemoveQrPreviewFromSheet Sh
End Sub
