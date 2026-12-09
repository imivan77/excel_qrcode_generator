<#
.SYNOPSIS
    Optional Windows-only offline Excel COM builder for QRCodeGenerator.xlsm.
.DESCRIPTION
    Assembles QRCodeGenerator.xlsm using local Microsoft Excel COM automation
    so Excel pre-compiles the VBA p-code directly.
    Note: Requires Excel Trust Center -> Macro Settings ->
    "Trust access to the VBA project object model" to be enabled.
    For a zero-Excel cross-platform build (macOS/Linux/Windows), use:
      python3 scripts/build_xlsm.py
#>

param(
    [string]$OutputPath = (Join-Path (Split-Path -Parent $PSScriptRoot) "QRCodeGenerator.xlsm")
)

$ErrorActionPreference = "Stop"
$vbaDir = Join-Path (Split-Path -Parent $PSScriptRoot) "src\vba"

$excel = $null
$wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $wb = $excel.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = "QR Demo"

    $rows = @(
        @("Sample Word / Text", "Category", "Notes"),
        @("Hello", "Single word", "Click this cell to generate an offline QR code"),
        @("SKU-2026-0042", "Inventory ID", "Scan with any phone camera or barcode scanner"),
        @("https://offline.local/docs", "URL", "Works completely offline (no internet needed)"),
        @("Wi-Fi:WIFI:S:OfficeGuest;T:WPA;P:Secret123;;", "Payload", "Standard QR payload string"),
        @([string]::Concat([char]0x4F60, [char]0x597D, [char]0x4E16, [char]0x754C), "Unicode (CJK)", "Pure-VBA UTF-8 encoding works offline"),
        @("Press Ctrl+Shift+Q to pause/resume Auto QR", "Shortcut", "Run StampQRAtSelection to keep a QR permanently")
    )

    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $rows[$r].Count; $c++) {
            $ws.Cells.Item($r + 1, $c + 1).Value2 = $rows[$r][$c]
        }
    }
    $ws.Range("A1:C1").Font.Bold = $true
    $ws.Columns.Item("A:C").AutoFit() | Out-Null

    # Import standard modules
    foreach ($bas in @("modQrCore.bas", "modQrRenderer.bas", "modQrExcel.bas")) {
        $wb.VBProject.VBComponents.Import((Join-Path $vbaDir $bas)) | Out-Null
    }

    # Inject ThisWorkbook event handlers (strip class header lines)
    $clsLines = Get-Content -Path (Join-Path $vbaDir "ThisWorkbook.cls") -Encoding UTF8
    $codeLines = @()
    $inBegin = $false
    foreach ($line in $clsLines) {
        $t = $line.Trim()
        if ($t -like "VERSION *") { continue }
        if ($t -eq "BEGIN") { $inBegin = $true; continue }
        if ($inBegin) { if ($t -eq "END") { $inBegin = $false }; continue }
        if ($t -like "Attribute VB_*") { continue }
        $codeLines += $line
    }
    $thisWbMod = $wb.VBProject.VBComponents.Item("ThisWorkbook").CodeModule
    if ($thisWbMod.CountOfLines -gt 0) {
        $thisWbMod.DeleteLines(1, $thisWbMod.CountOfLines)
    }
    $thisWbMod.AddFromString(($codeLines -join "`r`n"))

    if (Test-Path $OutputPath) {
        Remove-Item $OutputPath -Force
    }

    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    $wb.SaveAs($OutputPath, 52)
    Write-Host "Built $OutputPath via local Windows Excel COM successfully."
}
finally {
    if ($wb -ne $null) { $wb.Close($false) | Out-Null }
    if ($excel -ne $null) { $excel.Quit() | Out-Null }
}
