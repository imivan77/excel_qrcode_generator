# Offline Excel QR Code Generator Macro

A **100% offline, zero-dependency Excel VBA macro** (for **Windows Excel 32-bit & 64-bit**) that automatically generates a scannable ISO/IEC 18004 QR code whenever you select any non-empty cell — paired with a **cross-platform pure-Python `.xlsm` builder** that runs natively on **macOS, Linux, and Windows**.

## Features

- **100% Offline**: Pure VBA ISO/IEC 18004 QR Code encoder (no internet, no external APIs, no DLLs, no ActiveX controls).
- **Automatic on Cell Selection**: Click any cell containing a word, number, URL, or Unicode/CJK text on any worksheet to immediately display a floating scannable QR code next to the cell.
- **Smart Positioning**: Automatically stays inside Excel's visible viewport (`ActiveWindow.VisibleRange`), hides on empty cells or multi-cell selections, and cleans up when switching sheets or closing the workbook.
- **Full QR Standard Support**: Byte mode with pure-VBA UTF-8 encoding, Versions 1–40 (up to 2,331 UTF-8 bytes at default Medium error correction / 2,953 bytes at Low), GF(256) Reed-Solomon, all 8 ISO masks with N1–N4 penalty scoring, and 4-module quiet zone.
- **Crisp Rendering with Fallback**: Writes a lightweight 1-bit monochrome BMP to `%TEMP%`, embeds it via `Shapes.AddPicture`, and immediately deletes the temp file. If `%TEMP%` is restricted by policy, automatically falls back to zero-disk-I/O run-length-encoded grouped Excel shapes.
- **Cross-Platform Builder**: Build `QRCodeGenerator.xlsm` on **macOS, Linux, or Windows** using only the Python 3 standard library (`scripts/build_xlsm.py`).

---

## Project Structure

```text
excel_qrcode_generator/
├── QRCodeGenerator.xlsm          # Pre-built macro-enabled workbook (for Windows Excel)
├── src/vba/
│   ├── modQrCore.bas             # Pure-VBA ISO/IEC 18004 QR Code encoder (v1–v40, UTF-8)
│   ├── modQrRenderer.bas         # 1-bit BMP writer + AddPicture + RLE shapes fallback
│   ├── modQrExcel.bas            # Selection handler, Ctrl+Shift+Q toggle, Stamp & Clear macros
│   └── ThisWorkbook.cls          # Workbook event hooks (Open/Close/SelectionChange/Deactivate)
├── scripts/
│   ├── build_xlsm.py             # Cross-platform pure-Python .xlsm builder (macOS/Linux/Windows)
│   └── build_xlsm_excel_com.ps1  # Optional Windows-only local Excel COM builder
├── tests/
│   └── verify_qr.py              # Offline automated verification suite (VBA lint + QR decode + .xlsm binary check)
└── README.md
```

---

## Quick Start

### 1. Build `QRCodeGenerator.xlsm` (macOS, Linux, or Windows)

Requires only Python 3 (no `pip install`, no internet, no Excel installation needed on the build machine):

```bash
python3 scripts/build_xlsm.py
```

Custom output path:

```bash
python3 scripts/build_xlsm.py -o /path/to/MyQRWorkbook.xlsm
```

*(Optional Windows alternative using local Excel COM automation: `powershell -ExecutionPolicy Bypass -File scripts\build_xlsm_excel_com.ps1` — requires Excel's Trust Center → Macro Settings → "Trust access to the VBA project object model".)*

### 2. Open & Use in Windows Excel (Offline)

1. Open `QRCodeGenerator.xlsm` in Windows Excel (works in Airplane Mode / offline).
2. Click **Enable Content** when Excel prompts for macros.
3. Click any non-empty cell (e.g., on the included **QR Demo** sheet) — a floating QR code appears next to the cell, ready to scan with any phone camera or QR scanner.
4. Click an empty cell or select multiple cells to hide the preview.

### Keyboard Shortcuts & Macros

| Action | Shortcut / Macro (`Alt+F8`) | Description |
| :--- | :--- | :--- |
| **Pause / Resume Auto QR** | **`Ctrl+Shift+Q`** (`ToggleAutoQR`) | Toggles automatic QR generation on selection ON/OFF |
| **Stamp Permanent QR** | `StampQRAtSelection` | Places a permanent QR code next to the active cell (kept for saving/printing) |
| **Clear Preview** | `ClearAutoQR` | Removes the current floating preview QR code |

---

## Manual Setup (Adding to an Existing Workbook)

If you want to add this macro to your own `.xlsm` workbook without running the builder:

1. Open your workbook in Windows Excel and press **`Alt+F11`** to open the VBA Editor.
2. Go to **File → Import File...** and import:
   - `src/vba/modQrCore.bas`
   - `src/vba/modQrRenderer.bas`
   - `src/vba/modQrExcel.bas`
3. Double-click **`ThisWorkbook`** in the Project Explorer and paste the `Sub` handlers from `src/vba/ThisWorkbook.cls` (from `Option Explicit` downward).
4. Save the workbook as **Excel Macro-Enabled Workbook (`.xlsm`)**, close, and reopen it.

---

## Configuration Constants

You can customize behavior at the top of `src/vba/modQrRenderer.bas` and `src/vba/modQrExcel.bas`:

- `QR_DEFAULT_ECC` (`modQrExcel.bas`): `0` (`QR_ECC_LOW`), `1` (`QR_ECC_MEDIUM`, default), `2` (`QR_ECC_QUARTILE`), or `3` (`QR_ECC_HIGH`).
- `QR_DISPLAY_SIZE_PT` (`modQrRenderer.bas`): Display width/height in points (default `135` pt ≈ 4.75 cm).
- `QR_RENDER_MODE` (`modQrRenderer.bas`): `"AUTO"` (default: 1-bit BMP with grouped-shapes fallback), `"BMP"`, or `"SHAPES"`.
- `QR_TOGGLE_SHORTCUT` (`modQrExcel.bas`): Default `"^+q"` (`Ctrl+Shift+Q`).

---

## Running Offline Verification Tests

```bash
python3 tests/verify_qr.py
```

This runs offline verification of:
1. VBA static & offline hygiene checks (no network APIs, balanced blocks, 32/64-bit safety).
2. End-to-end QR encoding → 1-bit BMP generation → independent ISO/IEC 18004 decoding (verifying Finder/Timing/Alignment patterns, BCH format & version info, zero Reed-Solomon syndromes, and byte-exact UTF-8 payload recovery across Versions 1–40 and EC levels L/M/Q/H).
3. `.xlsm` binary verification (OOXML structure, MS-CFB OLE2 FAT/Mini-FAT/RB-tree directory, MS-OVBA `VBA/dir` & LZ77 module decompression, and `CMG`/`DPB`/`GC` decryption).
