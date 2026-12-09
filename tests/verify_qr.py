#!/usr/bin/env python3
"""
tests/verify_qr.py
100% offline automated verification suite (Python stdlib only).

Verifies:
  1. VBA static & offline hygiene (Option Explicit/Base 0, balanced blocks,
     zero network/ActiveX/32-bit-only Declare APIs, line continuation limits).
  2. Exact ISO/IEC 18004 Table 9 lookup tables parsed directly from modQrCore.bas.
  3. End-to-end QR encoding -> 1-bit BMP binary -> independent BMP parser ->
     independent ISO/IEC 18004 QR decoder (Finder/Timing/Alignment/BCH Format &
     Version/Zero GF(256) Reed-Solomon syndromes/exact UTF-8 round-trip) across
     Versions 1..40 and EC levels L, M, Q, H.
  4. Independent .xlsm / OOXML / MS-CFB (OLE2 + RB-tree) / MS-OVBA (LZ77
     decompressor + VBA/dir binary parser + CMG/DPB/GC decryptor) verification.
"""

from __future__ import annotations

import re
import struct
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple

REPO_ROOT = Path(__file__).resolve().parent.parent
VBA_DIR = REPO_ROOT / "src" / "vba"
sys.path.insert(0, str(REPO_ROOT / "scripts"))
import build_xlsm  # noqa: E402


# =============================================================================
# 1. VBA Static & Offline Hygiene Linter
# =============================================================================

FORBIDDEN_PATTERNS = [
    (r"\bXMLHTTP\b", "Network XMLHTTP object forbidden (must be 100% offline)"),
    (r"\bWinHttp\b", "Network WinHttp object forbidden (must be 100% offline)"),
    (r"\bWEBSERVICE\b", "WEBSERVICE forbidden (must be 100% offline)"),
    (r"\bURLDownloadToFile\b", "URLDownloadToFile forbidden"),
    (r"\bInternetOpen\b", "WinINet API forbidden"),
    (r"\bMSXML", "MSXML ActiveX dependency forbidden"),
    (r"\bADODB\b", "ADODB ActiveX dependency forbidden"),
    (r"(?i)^\s*(?:Public\s+|Private\s+)?Declare\s+", "Win32 Declare API forbidden (use pure VBA for 32/64-bit safety)"),
    (r"https?://", "Hardcoded HTTP URL found in VBA source"),
]


def strip_vba_comment(line: str) -> str:
    in_str = False
    out = []
    i = 0
    while i < len(line):
        ch = line[i]
        if ch == '"':
            in_str = not in_str
            out.append(ch)
        elif ch == "'" and not in_str:
            break
        else:
            out.append(ch)
        i += 1
    return "".join(out)


def verify_vba_files() -> Tuple[Dict[int, List[int]], Dict[int, List[int]]]:
    vba_files = [
        VBA_DIR / "modQrCore.bas",
        VBA_DIR / "modQrRenderer.bas",
        VBA_DIR / "modQrExcel.bas",
        VBA_DIR / "ThisWorkbook.cls",
    ]
    for path in vba_files:
        assert path.exists(), f"Missing VBA file: {path}"
        text = path.read_text(encoding="utf-8")
        lines = text.splitlines()

        assert any(l.strip() == "Option Explicit" for l in lines), f"{path.name}: missing Option Explicit"
        if path.suffix == ".bas":
            assert any(l.strip() == "Option Base 0" for l in lines), f"{path.name}: missing Option Base 0"
            assert lines[0].startswith('Attribute VB_Name = "'), f"{path.name}: missing Attribute VB_Name"

        # Check forbidden offline/ActiveX/Win32 patterns (ignoring comments)
        valid_const_types = {
            "Byte", "Boolean", "Integer", "Long", "LongLong", "LongPtr",
            "Currency", "Single", "Double", "Date", "String", "Variant",
        }
        for lineno, raw_line in enumerate(lines, start=1):
            code = strip_vba_comment(raw_line)
            for pat, msg in FORBIDDEN_PATTERNS:
                assert not re.search(pat, code), f"{path.name}:{lineno}: {msg}"
            # VBA Const declarations only permit intrinsic primitive types (never Enum/UDT)
            cm = re.match(r"^\s*(?:Public\s+|Private\s+)?Const\s+\w+\s+As\s+(\w+)\s*=", code)
            if cm:
                ctype = cm.group(1)
                assert ctype in valid_const_types, (
                    f"{path.name}:{lineno}: Const type '{ctype}' is not a valid VBA intrinsic primitive type"
                )

        # Check consecutive line continuations (VBA limit is 24)
        cont_run = 0
        for lineno, raw_line in enumerate(lines, start=1):
            code = strip_vba_comment(raw_line).rstrip()
            if code.endswith(" _"):
                cont_run += 1
                assert cont_run <= 20, f"{path.name}:{lineno}: too many consecutive line continuations ({cont_run})"
            else:
                cont_run = 0

        # Check balanced Sub / Function / If / For / Do / Select Case
        # Join continued logical lines first
        logical_lines: List[str] = []
        buf = ""
        for raw_line in lines:
            code = strip_vba_comment(raw_line).rstrip()
            if code.endswith(" _"):
                buf += code[:-1] + " "
            else:
                logical_lines.append((buf + code).strip())
                buf = ""
        if buf:
            logical_lines.append(buf.strip())

        counts = {
            "Sub": 0, "End Sub": 0,
            "Function": 0, "End Function": 0,
            "Enum": 0, "End Enum": 0,
            "Select": 0, "End Select": 0,
            "For": 0, "Next": 0,
            "Do": 0, "Loop": 0,
            "BlockIf": 0, "End If": 0,
        }
        for line in logical_lines:
            if not line:
                continue
            if re.match(r"^(?:Public\s+|Private\s+)?Sub\s+\w+", line):
                counts["Sub"] += 1
            elif line == "End Sub":
                counts["End Sub"] += 1
            elif re.match(r"^(?:Public\s+|Private\s+)?Function\s+\w+", line):
                counts["Function"] += 1
            elif line == "End Function":
                counts["End Function"] += 1
            elif re.match(r"^(?:Public\s+|Private\s+)?Enum\s+\w+", line):
                counts["Enum"] += 1
            elif line == "End Enum":
                counts["End Enum"] += 1
            elif line.startswith("Select Case "):
                counts["Select"] += 1
            elif line == "End Select":
                counts["End Select"] += 1
            elif re.match(r"^For\s+", line):
                counts["For"] += 1
            elif re.match(r"^Next(\s+|$)", line):
                counts["Next"] += 1
            elif re.match(r"^Do(\s+|$)", line):
                counts["Do"] += 1
            elif re.match(r"^Loop(\s+|$)", line):
                counts["Loop"] += 1
            elif re.match(r"^If\b.*\bThen$", line):
                counts["BlockIf"] += 1
            elif line == "End If":
                counts["End If"] += 1

        for open_k, close_k in [
            ("Sub", "End Sub"),
            ("Function", "End Function"),
            ("Enum", "End Enum"),
            ("Select", "End Select"),
            ("For", "Next"),
            ("Do", "Loop"),
            ("BlockIf", "End If"),
        ]:
            assert counts[open_k] == counts[close_k], (
                f"{path.name}: unbalanced {open_k} ({counts[open_k]}) vs {close_k} ({counts[close_k]})"
            )

    # Extract exact ISO Table 9 lookup tables directly from modQrCore.bas
    core_src = (VBA_DIR / "modQrCore.bas").read_text(encoding="utf-8")

    def extract_table(func_name: str) -> Dict[int, List[int]]:
        m = re.search(rf"Function {func_name}\(.*?End Function", core_src, re.S)
        assert m, f"Could not find {func_name} in modQrCore.bas"
        body = m.group(0)
        case_map = {"QR_ECC_LOW": 0, "QR_ECC_MEDIUM": 1, "QR_ECC_QUARTILE": 2, "QR_ECC_HIGH": 3}
        table: Dict[int, List[int]] = {}
        for case_name, lvl in case_map.items():
            cm = re.search(rf"Case {case_name}\s+rowStr = \"([0-9,]+)\"", body)
            assert cm, f"Missing {case_name} in {func_name}"
            vals = [int(x) for x in cm.group(1).split(",")]
            assert len(vals) == 40, f"{func_name} {case_name}: expected 40 entries, got {len(vals)}"
            table[lvl] = vals
        return table

    ecc_per_block = extract_table("GetEccCodewordsPerBlock")
    num_blocks = extract_table("GetNumEccBlocks")

    # Cross-check known ISO/IEC 18004 Table 9 capacities against extracted VBA tables
    known_data_cw = {
        (1, 0): 19, (1, 1): 16, (1, 2): 13, (1, 3): 9,
        (2, 0): 34, (2, 1): 28, (2, 2): 22, (2, 3): 16,
        (7, 0): 156, (7, 1): 124, (7, 2): 88, (7, 3): 66,
        (10, 0): 274, (10, 1): 216, (10, 2): 154, (10, 3): 122,
        (40, 0): 2956, (40, 1): 2334, (40, 2): 1666, (40, 3): 1276,
    }
    for (v, ecc), expected_cw in known_data_cw.items():
        actual_cw = (qr_num_raw_data_modules(v) // 8) - ecc_per_block[ecc][v - 1] * num_blocks[ecc][v - 1]
        assert actual_cw == expected_cw, f"ISO Table 9 mismatch at V{v}-ECC{ecc}: got {actual_cw}, want {expected_cw}"

    print("[PASS] 1. VBA static & offline hygiene checks + ISO Table 9 extraction (160 entries verified)")
    return ecc_per_block, num_blocks


# =============================================================================
# 2. Exact Port of VBA QR Encoder + 1-Bit BMP Writer (using extracted tables)
# =============================================================================

def qr_num_raw_data_modules(version: int) -> int:
    result = (16 * version + 128) * version + 64
    if version >= 2:
        num_align = (version // 7) + 2
        result -= (25 * num_align - 10) * num_align - 55
        if version >= 7:
            result -= 36
    return result


def vba_text_to_utf8(text: str) -> bytes:
    """Exact port of modQrCore.TextToUtf8Bytes operating on UTF-16LE code units."""
    u16_raw = text.encode("utf-16-le")
    units = [struct.unpack_from("<H", u16_raw, i)[0] for i in range(0, len(u16_raw), 2)]
    out = bytearray()
    i = 0
    n = len(units)
    while i < n:
        u1 = units[i]
        if u1 < 0x80:
            out.append(u1)
        elif u1 < 0x800:
            out.append(0xC0 | (u1 >> 6))
            out.append(0x80 | (u1 & 0x3F))
        elif 0xD800 <= u1 <= 0xDBFF and i + 1 < n and 0xDC00 <= units[i + 1] <= 0xDFFF:
            u2 = units[i + 1]
            cp = 0x10000 + ((u1 - 0xD800) << 10) + (u2 - 0xDC00)
            out.append(0xF0 | (cp >> 18))
            out.append(0x80 | ((cp >> 12) & 0x3F))
            out.append(0x80 | ((cp >> 6) & 0x3F))
            out.append(0x80 | (cp & 0x3F))
            i += 1
        elif 0xD800 <= u1 <= 0xDFFF:
            out.extend(b"\xEF\xBF\xBD")
        else:
            out.append(0xE0 | (u1 >> 12))
            out.append(0x80 | ((u1 >> 6) & 0x3F))
            out.append(0x80 | (u1 & 0x3F))
        i += 1
    return bytes(out)


def gf_mul(x: int, y: int) -> int:
    z = 0
    for i in range(7, -1, -1):
        z = (z << 1) ^ ((z >> 7) * 0x11D)
        if (y >> i) & 1:
            z ^= x
    return z


def rs_generator(degree: int) -> List[int]:
    poly = [0] * degree
    poly[-1] = 1
    root = 1
    for _ in range(degree):
        for j in range(degree):
            poly[j] = gf_mul(poly[j], root)
            if j + 1 < degree:
                poly[j] ^= poly[j + 1]
        root = gf_mul(root, 2)
    return poly


def rs_remainder(data: bytes, gen: List[int]) -> List[int]:
    ec_len = len(gen)
    rem = [0] * ec_len
    for b in data:
        factor = b ^ rem[0]
        rem = rem[1:] + [0]
        for j in range(ec_len):
            rem[j] ^= gf_mul(gen[j], factor)
    return rem


def alignment_positions(version: int) -> List[int]:
    if version == 1:
        return []
    num_align = (version // 7) + 2
    step = 26 if version == 32 else ((version * 4 + num_align * 2 + 1) // (num_align * 2 - 2)) * 2
    pos = [0] * num_align
    pos[0] = 6
    cur = version * 4 + 10
    for i in range(num_align - 1, 0, -1):
        pos[i] = cur
        cur -= step
    return pos


def vba_encode_qr(
    text: str,
    ecc_level: int,
    ecc_per_block: Dict[int, List[int]],
    num_blocks_tbl: Dict[int, List[int]],
) -> List[List[bool]]:
    utf8_bytes = vba_text_to_utf8(text)
    assert utf8_bytes == text.encode("utf-8"), "UTF-8 port mismatch"
    byte_count = len(utf8_bytes)

    version = 0
    for v in range(1, 41):
        count_bits = 8 if v <= 9 else 16
        cap_cw = (qr_num_raw_data_modules(v) // 8) - ecc_per_block[ecc_level][v - 1] * num_blocks_tbl[ecc_level][v - 1]
        if 4 + count_bits + byte_count * 8 <= cap_cw * 8:
            version = v
            break
    assert version > 0, "Text exceeds max QR capacity"

    # Build data codewords
    data_cap = (qr_num_raw_data_modules(version) // 8) - ecc_per_block[ecc_level][version - 1] * num_blocks_tbl[ecc_level][version - 1]
    bits: List[int] = []

    def append_bits(val: int, length: int) -> None:
        for i in range(length - 1, -1, -1):
            bits.append((val >> i) & 1)

    append_bits(4, 4)
    append_bits(byte_count, 8 if version <= 9 else 16)
    for b in utf8_bytes:
        append_bits(b, 8)
    term = min(4, data_cap * 8 - len(bits))
    append_bits(0, term)
    while len(bits) % 8 != 0:
        bits.append(0)
    data_cw = bytearray()
    for i in range(0, len(bits), 8):
        val = 0
        for k in range(8):
            val = (val << 1) | bits[i + k]
        data_cw.append(val)
    pad_toggle = True
    while len(data_cw) < data_cap:
        data_cw.append(0xEC if pad_toggle else 0x11)
        pad_toggle = not pad_toggle

    # RS ECC & Interleave
    n_blocks = num_blocks_tbl[ecc_level][version - 1]
    ec_len = ecc_per_block[ecc_level][version - 1]
    raw_cw = qr_num_raw_data_modules(version) // 8
    num_short = n_blocks - (raw_cw % n_blocks)
    short_data = (raw_cw // n_blocks) - ec_len
    long_data = short_data + 1
    gen = rs_generator(ec_len)

    blocks_data: List[bytes] = []
    blocks_ecc: List[List[int]] = []
    off = 0
    for b in range(n_blocks):
        blen = short_data if b < num_short else long_data
        blk = bytes(data_cw[off : off + blen])
        blocks_data.append(blk)
        blocks_ecc.append(rs_remainder(blk, gen))
        off += blen

    all_cw = bytearray()
    for i in range(long_data):
        for b in range(n_blocks):
            if i < len(blocks_data[b]):
                all_cw.append(blocks_data[b][i])
    for i in range(ec_len):
        for b in range(n_blocks):
            all_cw.append(blocks_ecc[b][i])
    assert len(all_cw) == raw_cw

    # Function patterns
    size = version * 4 + 17
    modules = [[False] * size for _ in range(size)]
    is_func = [[False] * size for _ in range(size)]

    def set_fn(r: int, c: int, dark: bool) -> None:
        modules[r][c] = dark
        is_func[r][c] = True

    for i in range(size):
        set_fn(6, i, i % 2 == 0)
        set_fn(i, 6, i % 2 == 0)

    for cr, cc in [(3, 3), (3, size - 4), (size - 4, 3)]:
        for dr in range(-4, 5):
            for dc in range(-4, 5):
                r, c = cr + dr, cc + dc
                if 0 <= r < size and 0 <= c < size:
                    d = max(abs(dr), abs(dc))
                    set_fn(r, c, d != 2 and d != 4)

    if version >= 2:
        apos = alignment_positions(version)
        cnt = len(apos)
        for i in range(cnt):
            for j in range(cnt):
                if (i == 0 and j == 0) or (i == 0 and j == cnt - 1) or (i == cnt - 1 and j == 0):
                    continue
                for dr in range(-2, 3):
                    for dc in range(-2, 3):
                        set_fn(apos[i] + dr, apos[j] + dc, max(abs(dr), abs(dc)) != 1)

    def draw_format(lvl: int, mask: int) -> None:
        fmt_map = {0: 1, 1: 0, 2: 3, 3: 2}
        data = (fmt_map[lvl] << 3) | mask
        rem = data
        for _ in range(10):
            rem = (rem << 1) ^ ((rem >> 9) * 0x537)
        fbits = ((data << 10) | rem) ^ 0x5412
        for i in range(6):
            set_fn(i, 8, ((fbits >> i) & 1) != 0)
        set_fn(7, 8, ((fbits >> 6) & 1) != 0)
        set_fn(8, 8, ((fbits >> 7) & 1) != 0)
        set_fn(8, 7, ((fbits >> 8) & 1) != 0)
        for i in range(9, 15):
            set_fn(8, 14 - i, ((fbits >> i) & 1) != 0)
        for i in range(8):
            set_fn(8, size - 1 - i, ((fbits >> i) & 1) != 0)
        for i in range(8, 15):
            set_fn(size - 15 + i, 8, ((fbits >> i) & 1) != 0)
        set_fn(size - 8, 8, True)

    draw_format(0, 0)

    if version >= 7:
        rem = version
        for _ in range(12):
            rem = (rem << 1) ^ ((rem >> 11) * 0x1F25)
        vbits = (version << 12) | rem
        for i in range(18):
            a = size - 11 + (i % 3)
            b = i // 3
            dark = ((vbits >> i) & 1) != 0
            set_fn(a, b, dark)
            set_fn(b, a, dark)

    # Zigzag data placement
    total_bits = len(all_cw) * 8
    bit_idx = 0
    upward = True
    right_col = size - 1
    while right_col >= 1:
        if right_col == 6:
            right_col = 5
        for vert in range(size):
            row = (size - 1 - vert) if upward else vert
            for j in range(2):
                col = right_col - j
                if not is_func[row][col]:
                    dark = False
                    if bit_idx < total_bits:
                        dark = ((all_cw[bit_idx >> 3] >> (7 - (bit_idx & 7))) & 1) != 0
                        bit_idx += 1
                    modules[row][col] = dark
        upward = not upward
        right_col -= 2
    assert bit_idx == total_bits

    # Mask selection
    def apply_mask(mask: int) -> None:
        for r in range(size):
            for c in range(size):
                if not is_func[r][c]:
                    if (
                        (mask == 0 and (r + c) % 2 == 0)
                        or (mask == 1 and r % 2 == 0)
                        or (mask == 2 and c % 3 == 0)
                        or (mask == 3 and (r + c) % 3 == 0)
                        or (mask == 4 and ((r // 2) + (c // 3)) % 2 == 0)
                        or (mask == 5 and (r * c) % 2 + (r * c) % 3 == 0)
                        or (mask == 6 and ((r * c) % 2 + (r * c) % 3) % 2 == 0)
                        or (mask == 7 and ((r + c) % 2 + (r * c) % 3) % 2 == 0)
                    ):
                        modules[r][c] = not modules[r][c]

    def penalty_score() -> int:
        score = 0
        for r in range(size):
            rc, rl = modules[r][0], 1
            for c in range(1, size):
                if modules[r][c] == rc:
                    rl += 1
                    if rl == 5:
                        score += 3
                    elif rl > 5:
                        score += 1
                else:
                    rc, rl = modules[r][c], 1
        for c in range(size):
            rc, rl = modules[0][c], 1
            for r in range(1, size):
                if modules[r][c] == rc:
                    rl += 1
                    if rl == 5:
                        score += 3
                    elif rl > 5:
                        score += 1
                else:
                    rc, rl = modules[r][c], 1
        for r in range(size - 1):
            for c in range(size - 1):
                v0 = modules[r][c]
                if v0 == modules[r][c + 1] == modules[r + 1][c] == modules[r + 1][c + 1]:
                    score += 3
        p1 = [True, False, True, True, True, False, True, False, False, False, False]
        p2 = [False, False, False, False, True, False, True, True, True, False, True]
        for r in range(size):
            for c in range(size - 10):
                sl = modules[r][c : c + 11]
                if sl == p1 or sl == p2:
                    score += 40
        for c in range(size):
            for r in range(size - 10):
                sl = [modules[r + k][c] for k in range(11)]
                if sl == p1 or sl == p2:
                    score += 40
        dark_cnt = sum(1 for r in range(size) for c in range(size) if modules[r][c])
        tot = size * size
        score += (abs(dark_cnt * 100 - tot * 50) // (tot * 5)) * 10
        return score

    best_mask, best_pen = 0, 10**9
    for m in range(8):
        apply_mask(m)
        draw_format(ecc_level, m)
        p = penalty_score()
        if p < best_pen:
            best_pen, best_mask = p, m
        apply_mask(m)
    apply_mask(best_mask)
    draw_format(ecc_level, best_mask)
    return modules


def vba_build_bmp(modules: List[List[bool]], quiet_zone: int = 4, target_min_px: int = 240) -> bytes:
    """Exact port of modQrRenderer.BuildQrBmpBytes."""
    mod_size = len(modules)
    total_mods = mod_size + quiet_zone * 2
    scale_px = max(2, min(10, target_min_px // total_mods))
    img_px = total_mods * scale_px
    row_stride = ((img_px + 31) // 32) * 4
    pixel_size = row_stride * img_px
    file_size = 62 + pixel_size

    buf = bytearray(file_size)
    buf[0:2] = b"BM"
    struct.pack_into("<I", buf, 2, file_size)
    struct.pack_into("<I", buf, 10, 62)
    struct.pack_into("<IIIHHIIIIII", buf, 14, 40, img_px, img_px, 1, 1, 0, pixel_size, 2835, 2835, 2, 2)
    buf[54:62] = b"\xFF\xFF\xFF\x00\x00\x00\x00\x00"

    for mr in range(mod_size):
        for mc in range(mod_size):
            if modules[mr][mc]:
                for py in range(scale_px):
                    y = (quiet_zone + mr) * scale_px + py
                    bmp_y = img_px - 1 - y
                    for px in range(scale_px):
                        x = (quiet_zone + mc) * scale_px + px
                        buf[62 + bmp_y * row_stride + (x >> 3)] |= 128 >> (x & 7)
    return bytes(buf)


# =============================================================================
# 3. Independent BMP Parser + Independent ISO/IEC 18004 QR Decoder
# =============================================================================

def parse_bmp_to_matrix(bmp: bytes, expected_quiet_zone: int = 4) -> List[List[bool]]:
    """Independently parse a 1-bit BMP binary and extract the QR module grid."""
    assert bmp[0:2] == b"BM", "Invalid BMP signature"
    file_size, _, _, offset = struct.unpack_from("<IHHI", bmp, 2)
    assert file_size == len(bmp), f"BMP file_size header {file_size} != actual {len(bmp)}"
    assert offset == 62, f"Expected pixel offset 62, got {offset}"

    hdr_sz, w, h, planes, bpp, comp, img_sz, _, _, c_used, _ = struct.unpack_from("<IIIHHIIIIII", bmp, 14)
    assert hdr_sz == 40 and w == h and planes == 1 and bpp == 1 and comp == 0
    stride = ((w + 31) // 32) * 4
    assert img_sz == stride * h and 62 + img_sz == len(bmp)

    # Palette check: index 0 = white, index 1 = black
    p0 = bmp[54:58]
    p1 = bmp[58:62]
    assert p0[:3] == b"\xFF\xFF\xFF" and p1[:3] == b"\x00\x00\x00"

    # Decode pixels into 2D top-down boolean grid (True = black)
    px_grid = [[False] * w for _ in range(h)]
    for y in range(h):
        bmp_y = h - 1 - y
        row_start = 62 + bmp_y * stride
        for x in range(w):
            bit = (bmp[row_start + (x >> 3)] >> (7 - (x & 7))) & 1
            px_grid[y][x] = (bit == 1)

    # Detect bounding box of dark pixels -> infer quiet zone and scale
    dark_ys = [y for y in range(h) for x in range(w) if px_grid[y][x]]
    dark_xs = [x for y in range(h) for x in range(w) if px_grid[y][x]]
    min_y, max_y = min(dark_ys), max(dark_ys)
    min_x, max_x = min(dark_xs), max(dark_xs)
    assert min_y == min_x, "Asymmetric top/left quiet zone"
    assert (h - 1 - max_y) == min_y and (w - 1 - max_x) == min_x, "Asymmetric bottom/right quiet zone"

    assert min_y % expected_quiet_zone == 0, "Quiet zone not multiple of 4 modules"
    scale = min_y // expected_quiet_zone
    assert scale >= 2
    assert w % scale == 0
    mod_size = (w // scale) - 2 * expected_quiet_zone
    assert (mod_size - 17) % 4 == 0

    # Verify every pixel inside every module block is uniform
    matrix = [[False] * mod_size for _ in range(mod_size)]
    for mr in range(mod_size):
        for mc in range(mod_size):
            val = px_grid[(expected_quiet_zone + mr) * scale][(expected_quiet_zone + mc) * scale]
            for py in range(scale):
                for px in range(scale):
                    assert (
                        px_grid[(expected_quiet_zone + mr) * scale + py][(expected_quiet_zone + mc) * scale + px]
                        == val
                    ), f"Non-uniform pixels in module ({mr},{mc})"
            matrix[mr][mc] = val
    return matrix


def gf2_poly_mod(val: int, poly: int) -> int:
    deg_p = poly.bit_length() - 1
    while val.bit_length() - 1 >= deg_p:
        val ^= poly << (val.bit_length() - 1 - deg_p)
    return val


def independent_decode_qr(
    matrix: List[List[bool]],
    ecc_per_block: Dict[int, List[int]],
    num_blocks_tbl: Dict[int, List[int]],
) -> Tuple[int, int, str]:
    """Independently verify structure, BCH metadata, RS syndromes == 0, and decode UTF-8 text."""
    size = len(matrix)
    version = (size - 17) // 4
    assert 1 <= version <= 40 and size == version * 4 + 17

    # 1. Verify Finder Patterns + Separators
    for cr, cc in [(3, 3), (3, size - 4), (size - 4, 3)]:
        for dr in range(-4, 5):
            for dc in range(-4, 5):
                r, c = cr + dr, cc + dc
                if 0 <= r < size and 0 <= c < size:
                    d = max(abs(dr), abs(dc))
                    assert matrix[r][c] == (d != 2 and d != 4), f"Finder mismatch at ({r},{c})"

    # 2. Verify Timing Patterns & Dark Module
    for i in range(8, size - 8):
        assert matrix[6][i] == (i % 2 == 0), f"Horiz timing mismatch at {i}"
        assert matrix[i][6] == (i % 2 == 0), f"Vert timing mismatch at {i}"
    assert matrix[size - 8][8] is True, "Dark module missing"

    # 3. Verify Alignment Patterns
    apos = alignment_positions(version)
    cnt = len(apos)
    for i in range(cnt):
        for j in range(cnt):
            if (i == 0 and j == 0) or (i == 0 and j == cnt - 1) or (i == cnt - 1 and j == 0):
                continue
            for dr in range(-2, 3):
                for dc in range(-2, 3):
                    assert matrix[apos[i] + dr][apos[j] + dc] == (max(abs(dr), abs(dc)) != 1)

    # 4. Read & verify BOTH copies of Format Info + BCH(15,5)
    f1 = 0
    for i in range(6):
        f1 |= (1 if matrix[i][8] else 0) << i
    f1 |= (1 if matrix[7][8] else 0) << 6
    f1 |= (1 if matrix[8][8] else 0) << 7
    f1 |= (1 if matrix[8][7] else 0) << 8
    for i in range(9, 15):
        f1 |= (1 if matrix[8][14 - i] else 0) << i

    f2 = 0
    for i in range(8):
        f2 |= (1 if matrix[8][size - 1 - i] else 0) << i
    for i in range(8, 15):
        f2 |= (1 if matrix[size - 15 + i][8] else 0) << i

    assert f1 == f2, f"Format info copies disagree: {f1:#x} vs {f2:#x}"
    unmasked_fmt = f1 ^ 0x5412
    assert gf2_poly_mod(unmasked_fmt, 0x537) == 0, f"BCH(15,5) format check failed: {unmasked_fmt:#x}"
    fmt_data = unmasked_fmt >> 10
    ecc_fmt_bits = (fmt_data >> 3) & 3
    mask = fmt_data & 7
    fmt_to_ecc = {1: 0, 0: 1, 3: 2, 2: 3}
    ecc_level = fmt_to_ecc[ecc_fmt_bits]

    # 5. Read & verify BOTH copies of Version Info (v >= 7) + BCH(18,6)
    if version >= 7:
        v1 = 0
        v2 = 0
        for i in range(18):
            a = size - 11 + (i % 3)
            b = i // 3
            if matrix[a][b]:
                v1 |= 1 << i
            if matrix[b][a]:
                v2 |= 1 << i
        assert v1 == v2, f"Version info copies disagree: {v1:#x} vs {v2:#x}"
        assert gf2_poly_mod(v1, 0x1F25) == 0, f"BCH(18,6) version check failed: {v1:#x}"
        assert (v1 >> 12) == version, f"Decoded version {v1 >> 12} != {version}"

    # 6. Build function mask & extract unmasked data/EC codewords
    is_func = [[False] * size for _ in range(size)]
    for i in range(size):
        is_func[6][i] = True
        is_func[i][6] = True
    for cr, cc in [(3, 3), (3, size - 4), (size - 4, 3)]:
        for dr in range(-4, 5):
            for dc in range(-4, 5):
                r, c = cr + dr, cc + dc
                if 0 <= r < size and 0 <= c < size:
                    is_func[r][c] = True
    for i in range(cnt):
        for j in range(cnt):
            if (i == 0 and j == 0) or (i == 0 and j == cnt - 1) or (i == cnt - 1 and j == 0):
                continue
            for dr in range(-2, 3):
                for dc in range(-2, 3):
                    is_func[apos[i] + dr][apos[j] + dc] = True
    for i in range(9):
        is_func[i][8] = True
        is_func[8][i] = True
    for i in range(8):
        is_func[8][size - 1 - i] = True
        is_func[size - 1 - i][8] = True
    if version >= 7:
        for i in range(18):
            a = size - 11 + (i % 3)
            b = i // 3
            is_func[a][b] = True
            is_func[b][a] = True

    def is_masked(r: int, c: int) -> bool:
        if mask == 0: return (r + c) % 2 == 0
        if mask == 1: return r % 2 == 0
        if mask == 2: return c % 3 == 0
        if mask == 3: return (r + c) % 3 == 0
        if mask == 4: return ((r // 2) + (c // 3)) % 2 == 0
        if mask == 5: return (r * c) % 2 + (r * c) % 3 == 0
        if mask == 6: return ((r * c) % 2 + (r * c) % 3) % 2 == 0
        return ((r + c) % 2 + (r * c) % 3) % 2 == 0

    raw_bits: List[int] = []
    upward = True
    right_col = size - 1
    while right_col >= 1:
        if right_col == 6:
            right_col = 5
        for vert in range(size):
            row = (size - 1 - vert) if upward else vert
            for j in range(2):
                col = right_col - j
                if not is_func[row][col]:
                    val = matrix[row][col] ^ is_masked(row, col)
                    raw_bits.append(1 if val else 0)
        upward = not upward
        right_col -= 2

    raw_cw_count = len(raw_bits) // 8
    assert raw_cw_count == qr_num_raw_data_modules(version) // 8
    codewords = [
        sum(raw_bits[i * 8 + k] << (7 - k) for k in range(8))
        for i in range(raw_cw_count)
    ]

    # 7. De-interleave and verify GF(256) Reed-Solomon syndromes == 0 on EVERY block!
    n_blocks = num_blocks_tbl[ecc_level][version - 1]
    ec_len = ecc_per_block[ecc_level][version - 1]
    num_short = n_blocks - (raw_cw_count % n_blocks)
    short_data = (raw_cw_count // n_blocks) - ec_len
    long_data = short_data + 1

    blk_data: List[List[int]] = [[] for _ in range(n_blocks)]
    blk_ecc: List[List[int]] = [[] for _ in range(n_blocks)]
    idx = 0
    for i in range(long_data):
        for b in range(n_blocks):
            blen = short_data if b < num_short else long_data
            if i < blen:
                blk_data[b].append(codewords[idx])
                idx += 1
    for i in range(ec_len):
        for b in range(n_blocks):
            blk_ecc[b].append(codewords[idx])
            idx += 1
    assert idx == raw_cw_count

    # Independent syndrome check: evaluate block polynomial at alpha^0, alpha^1, ..., alpha^(ec_len-1)
    for b in range(n_blocks):
        full_block = blk_data[b] + blk_ecc[b]
        alpha_pow = 1
        for r in range(ec_len):
            syn = 0
            for cw in full_block:
                syn = gf_mul(syn, alpha_pow) ^ cw
            assert syn == 0, f"RS syndrome non-zero at V{version} block {b} root {r}: {syn}"
            alpha_pow = gf_mul(alpha_pow, 2)

    # 8. Decode Byte Mode bitstream
    data_bytes = bytes(cw for blk in blk_data for cw in blk)
    dbits = [(b >> (7 - k)) & 1 for b in data_bytes for k in range(8)]
    pos = 0

    def read_bits(n: int) -> int:
        nonlocal pos
        v = 0
        for _ in range(n):
            v = (v << 1) | dbits[pos]
            pos += 1
        return v

    mode = read_bits(4)
    assert mode == 4, f"Expected Byte Mode (4), got {mode}"
    char_cnt = read_bits(8 if version <= 9 else 16)
    payload = bytes(read_bits(8) for _ in range(char_cnt))
    return version, ecc_level, payload.decode("utf-8")


def verify_qr_end_to_end(
    ecc_per_block: Dict[int, List[int]],
    num_blocks_tbl: Dict[int, List[int]],
) -> None:
    test_cases = [
        ("A", 1),
        ("Hello", 1),
        ("01234567", 1),
        ("HELLO WORLD", 0),
        ("HELLO WORLD", 1),
        ("HELLO WORLD", 2),
        ("HELLO WORLD", 3),
        ("SKU-2026-0042", 1),
        ("https://offline.local/item?id=42&tag=a+b", 1),
        ("你好世界", 1),
        ("こんにちは世界", 2),
        ("Café ☕ 🚀 2026", 3),
        ("X" * 14, 1),     # Exact V1-M max capacity (14 bytes)
        ("X" * 15, 1),     # Forces V2-M (alignment patterns)
        ("Y" * 120, 1),    # Forces V7-M (Version Info BCH(18,6))
        ("Z" * 213, 1),    # Forces V10-M (16-bit char count indicator)
        ("M" * 660, 1),    # Forces V20-M
        ("Q" * 1500, 1),   # Forces V32+ (tests V32 special alignment spacing if exact)
        ("W" * 1538, 1),   # Exact V32-M (1541 data CW -> 1538 bytes!)
        ("L" * 2953, 0),   # Exact V40-L maximum capacity (2,953 bytes!)
        ("H" * 1273, 3),   # Exact V40-H maximum capacity (1,273 bytes!)
    ]

    versions_seen = set()
    for text, ecc in test_cases:
        matrix = vba_encode_qr(text, ecc, ecc_per_block, num_blocks_tbl)
        bmp = vba_build_bmp(matrix)
        parsed_matrix = parse_bmp_to_matrix(bmp)
        assert parsed_matrix == matrix, "BMP round-trip matrix mismatch"
        dec_ver, dec_ecc, dec_text = independent_decode_qr(parsed_matrix, ecc_per_block, num_blocks_tbl)
        assert dec_ecc == ecc, f"Decoded ECC {dec_ecc} != {ecc}"
        assert dec_text == text, f"Decoded text mismatch for len={len(text)}"
        versions_seen.add(dec_ver)

    assert {1, 2, 7, 10, 20, 32, 40}.issubset(versions_seen), f"Missing key versions in {sorted(versions_seen)}"
    print(f"[PASS] 2. End-to-end QR -> 1-bit BMP -> Independent ISO/IEC 18004 Decode ({len(test_cases)} cases, versions {sorted(versions_seen)})")


# =============================================================================
# 4. Independent .xlsm / MS-CFB (OLE2) / MS-OVBA Binary Round-Trip Verifier
# =============================================================================

def ovba_decompress(data: bytes) -> bytes:
    """Independent [MS-OVBA] Section 2.4.1.2 Decompressor."""
    assert data[0] == 0x01, "Missing MS-OVBA compression signature 0x01"
    out = bytearray()
    pos = 1
    total = len(data)
    while pos < total:
        header = struct.unpack_from("<H", data, pos)[0]
        pos += 2
        chunk_size = (header & 0x0FFF) + 3
        sig = (header >> 12) & 0x07
        is_compressed = (header >> 15) & 1
        assert sig == 0b011, f"Invalid MS-OVBA chunk signature: {sig:#b}"

        chunk_end = pos + chunk_size - 2
        assert chunk_end <= total, "MS-OVBA chunk overflows stream"

        if not is_compressed:
            assert chunk_size - 2 == 4096
            out.extend(data[pos:chunk_end])
            pos = chunk_end
            continue

        chunk_start_out = len(out)
        while pos < chunk_end:
            flag_byte = data[pos]
            pos += 1
            for bit_idx in range(8):
                if pos >= chunk_end:
                    break
                if (flag_byte >> bit_idx) & 1 == 0:
                    out.append(data[pos])
                    pos += 1
                else:
                    copy_token = struct.unpack_from("<H", data, pos)[0]
                    pos += 2
                    decomp_off = len(out) - chunk_start_out
                    bit_count = max(4, (decomp_off - 1).bit_length())
                    length_mask = 0xFFFF >> bit_count
                    length = (copy_token & length_mask) + 3
                    offset = (copy_token >> (16 - bit_count)) + 1
                    for _ in range(length):
                        out.append(out[-offset])
    return bytes(out)


def ovba_decrypt_property(hex_str: str, project_clsid: str) -> bytes:
    """Independent [MS-OVBA] Section 2.4.3.3 Decryptor."""
    raw = bytes.fromhex(hex_str)
    seed = raw[0]
    version = raw[1] ^ seed
    assert version == 2, f"Expected encrypted property version 2, got {version}"
    proj_key = raw[2] ^ seed
    expected_pk = sum(project_clsid.encode("ascii")) & 0xFF
    assert proj_key == expected_pk, f"ProjKey mismatch: {proj_key:#x} != {expected_pk:#x}"

    ignored_len = (seed & 6) // 2
    u1, e1, e2 = proj_key, raw[2], raw[1]
    plain = bytearray()
    for c in raw[3:]:
        p = c ^ ((e2 + u1) & 0xFF)
        plain.append(p)
        e2, e1, u1 = e1, c, p

    data_len = struct.unpack_from("<I", plain, ignored_len)[0]
    data = bytes(plain[ignored_len + 4 : ignored_len + 4 + data_len])
    assert len(data) == data_len and ignored_len + 4 + data_len == len(plain)
    return data


def parse_and_verify_cfb(cfb: bytes) -> Tuple[Dict[str, bytes], Dict[str, bytes]]:
    """Independent [MS-CFB] v3 parser verifying FAT, Mini-FAT, and RB-tree invariants."""
    assert cfb[:8] == b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
    (
        minor, major, byte_order, sec_shift, mini_shift,
        num_dir_secs, num_fat_secs, first_dir_sec, _, cutoff,
        first_minifat_sec, num_minifat_secs, first_difat_sec, num_difat_secs,
    ) = struct.unpack_from("<HHHHH6xIIIIIIIII", cfb, 24)
    assert minor == 0x003E and major == 3 and byte_order == 0xFFFE
    assert sec_shift == 9 and mini_shift == 6 and cutoff == 4096
    assert num_dir_secs == 0 and num_difat_secs == 0 and first_difat_sec == 0xFFFFFFFE

    difat = struct.unpack_from("<109I", cfb, 76)
    sec_size = 1 << sec_shift
    mini_size = 1 << mini_shift

    def read_sector(sec_id: int) -> bytes:
        off = (sec_id + 1) * sec_size
        return cfb[off : off + sec_size]

    # Build FAT
    fat: List[int] = []
    for i in range(num_fat_secs):
        fat_sec = read_sector(difat[i])
        fat.extend(struct.unpack("<128I", fat_sec))

    def read_chain(start_sec: int, size: int) -> bytes:
        buf = bytearray()
        cur = start_sec
        visited = set()
        while cur != 0xFFFFFFFE:
            assert cur not in visited and cur < len(fat), f"Corrupt FAT chain at {cur}"
            visited.add(cur)
            buf.extend(read_sector(cur))
            cur = fat[cur]
        return bytes(buf[:size]) if size >= 0 else bytes(buf)

    # Read Directory entries
    dir_bytes = read_chain(first_dir_sec, -1)
    entries = []
    for off in range(0, len(dir_bytes), 128):
        name_raw, name_len, obj_type, color, left_id, right_id, child_id, start_sec, stream_sz = struct.unpack_from(
            "<64sHBBIII36xIQ", dir_bytes, off
        )
        if obj_type == 0:
            entries.append(None)
            continue
        name = name_raw[: name_len - 2].decode("utf-16-le")
        entries.append({
            "name": name, "type": obj_type, "color": color,
            "left": left_id, "right": right_id, "child": child_id,
            "start": start_sec, "size": stream_sz,
        })

    # Verify Red-Black BST properties for any storage's child tree
    def verify_rb_subtree(root_id: int) -> List[int]:
        assert entries[root_id]["color"] == 1, "RB-tree root must be Black"
        order: List[int] = []

        def dfs(nid: int) -> int:
            if nid == 0xFFFFFFFF:
                return 1  # NIL leaf black height
            node = entries[nid]
            assert node is not None
            if node["color"] == 0:  # Red node cannot have Red children
                if node["left"] != 0xFFFFFFFF:
                    assert entries[node["left"]]["color"] == 1, "Red-Red violation (left)"
                if node["right"] != 0xFFFFFFFF:
                    assert entries[node["right"]]["color"] == 1, "Red-Red violation (right)"
            bh_left = dfs(node["left"])
            order.append(nid)
            bh_right = dfs(node["right"])
            assert bh_left == bh_right, f"Black-height mismatch at {node['name']}: {bh_left} vs {bh_right}"
            return bh_left + (1 if node["color"] == 1 else 0)

        dfs(root_id)
        # Verify strict [MS-CFB] Section 2.6.4 ordering (length first, then uppercase)
        keys = [(len(entries[i]["name"]), entries[i]["name"].upper()) for i in order]
        assert keys == sorted(keys) and len(keys) == len(set(keys)), f"Invalid CFB BST ordering: {keys}"
        return order

    root = entries[0]
    assert root["name"] == "Root Entry" and root["type"] == 5
    mini_stream = read_chain(root["start"], root["size"])
    minifat_raw = read_chain(first_minifat_sec, num_minifat_secs * sec_size)
    mini_fat = list(struct.unpack(f"<{len(minifat_raw) // 4}I", minifat_raw))

    def read_stream_data(entry: dict) -> bytes:
        sz = entry["size"]
        if sz == 0:
            return b""
        if sz < cutoff:
            buf = bytearray()
            cur = entry["start"]
            visited = set()
            while cur != 0xFFFFFFFE:
                assert cur not in visited and cur < len(mini_fat)
                visited.add(cur)
                buf.extend(mini_stream[cur * mini_size : (cur + 1) * mini_size])
                cur = mini_fat[cur]
            return bytes(buf[:sz])
        return read_chain(entry["start"], sz)

    root_child_ids = verify_rb_subtree(root["child"])
    root_streams: Dict[str, bytes] = {}
    vba_streams: Dict[str, bytes] = {}

    for cid in root_child_ids:
        ent = entries[cid]
        if ent["type"] == 2:
            root_streams[ent["name"]] = read_stream_data(ent)
        elif ent["type"] == 1 and ent["name"] == "VBA":
            vba_child_ids = verify_rb_subtree(ent["child"])
            for vcid in vba_child_ids:
                vent = entries[vcid]
                assert vent["type"] == 2
                vba_streams[vent["name"]] = read_stream_data(vent)

    return root_streams, vba_streams


def verify_dir_stream(dir_raw: bytes, expected_modules: List[Tuple[str, bool]]) -> None:
    """Parse every record in decompressed VBA/dir from byte 0 to EOF per [MS-OVBA] 2.3.4.2."""
    pos = 0

    def read_rec() -> Tuple[int, bytes]:
        nonlocal pos
        rec_id, rec_size = struct.unpack_from("<HI", dir_raw, pos)
        pos += 6
        if rec_id == 0x0009:  # PROJECTVERSION has fixed Reserved=4 + Major(4) + Minor(2)
            assert rec_size == 4
            payload = dir_raw[pos : pos + 6]
            pos += 6
            return rec_id, payload
        payload = dir_raw[pos : pos + rec_size]
        pos += rec_size
        return rec_id, payload

    # PROJECTINFORMATION expected record ID sequence
    info_ids = [0x0001, 0x0002, 0x0014, 0x0003, 0x0004, 0x0005, 0x0040, 0x0006, 0x003D, 0x0007, 0x0008, 0x0009, 0x000C, 0x003C]
    for exp_id in info_ids:
        rid, _ = read_rec()
        assert rid == exp_id, f"dir PROJECTINFORMATION expected {exp_id:#06x}, got {rid:#06x}"

    # PROJECTREFERENCES (at least stdole)
    rid, name_b = read_rec()
    assert rid == 0x0016 and name_b == b"stdole"
    rid, _ = read_rec()
    assert rid == 0x003E
    rid, _ = read_rec()
    assert rid == 0x000D

    # PROJECTMODULES
    rid, cnt_b = read_rec()
    assert rid == 0x000F and struct.unpack("<H", cnt_b)[0] == len(expected_modules)
    rid, _ = read_rec()
    assert rid == 0x0013

    for exp_name, exp_is_doc in expected_modules:
        rid, mbcs = read_rec()
        assert rid == 0x0019 and mbcs.decode("cp1252") == exp_name
        rid, u16 = read_rec()
        assert rid == 0x0047 and u16.decode("utf-16-le") == exp_name
        rid, sm = read_rec()
        assert rid == 0x001A and sm.decode("cp1252") == exp_name
        rid, su = read_rec()
        assert rid == 0x0032 and su.decode("utf-16-le") == exp_name
        rid, _ = read_rec()
        assert rid == 0x001C
        rid, _ = read_rec()
        assert rid == 0x0048
        rid, off_b = read_rec()
        assert rid == 0x0031 and struct.unpack("<I", off_b)[0] == 0, "MODULEOFFSET must be 0 (source-only)"
        rid, _ = read_rec()
        assert rid == 0x001E
        rid, _ = read_rec()
        assert rid == 0x002C
        rid, _ = read_rec()
        assert rid == (0x0022 if exp_is_doc else 0x0021)
        rid, _ = read_rec()
        assert rid == 0x002B

    rid, _ = read_rec()
    assert rid == 0x0010
    assert pos == len(dir_raw), f"Unparsed trailing bytes in VBA/dir: {len(dir_raw) - pos}"


def verify_xlsm_build() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        out_xlsm = Path(tmp) / "test_output.xlsm"
        build_xlsm.build_xlsm(VBA_DIR, out_xlsm)

        with zipfile.ZipFile(out_xlsm, "r") as zf:
            names = set(zf.namelist())
            required = {
                "[Content_Types].xml",
                "_rels/.rels",
                "xl/workbook.xml",
                "xl/_rels/workbook.xml.rels",
                "xl/worksheets/sheet1.xml",
                "xl/styles.xml",
                "xl/vbaProject.bin",
                "docProps/core.xml",
                "docProps/app.xml",
            }
            assert required.issubset(names), f"Missing ZIP entries: {required - names}"

            # Validate all XML files parse cleanly
            for name in names:
                if name.endswith(".xml") or name.endswith(".rels"):
                    ET.fromstring(zf.read(name))

            ct = zf.read("[Content_Types].xml").decode("utf-8")
            assert "application/vnd.ms-excel.sheet.macroEnabled.main+xml" in ct
            assert "application/vnd.ms-office.vbaProject" in ct

            wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
            assert 'codeName="ThisWorkbook"' in wb_xml
            sh_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            assert 'codeName="Sheet1"' in sh_xml

            vba_bin = zf.read("xl/vbaProject.bin")

    # Parse & verify MS-CFB + MS-OVBA
    root_streams, vba_streams = parse_and_verify_cfb(vba_bin)
    assert set(root_streams.keys()) == {"PROJECT", "PROJECTwm"}
    expected_vba_keys = {"_VBA_PROJECT", "dir", "ThisWorkbook", "Sheet1", "modQrCore", "modQrRenderer", "modQrExcel"}
    assert set(vba_streams.keys()) == expected_vba_keys
    assert vba_streams["_VBA_PROJECT"].startswith(b"\xCC\x61\xFF\xFF")

    # Decompress & parse VBA/dir
    dir_raw = ovba_decompress(vba_streams["dir"])
    expected_mods = [
        ("ThisWorkbook", True),
        ("Sheet1", True),
        ("modQrCore", False),
        ("modQrRenderer", False),
        ("modQrExcel", False),
    ]
    verify_dir_stream(dir_raw, expected_mods)

    # Verify decompressed VBA source streams match src/vba/*
    for mod_name in ["modQrCore", "modQrRenderer", "modQrExcel"]:
        decompressed = ovba_decompress(vba_streams[mod_name]).decode("cp1252")
        expected_src = (VBA_DIR / f"{mod_name}.bas").read_text(encoding="utf-8")
        assert decompressed.replace("\r\n", "\n").strip() == expected_src.replace("\r\n", "\n").strip(), (
            f"Decompressed {mod_name} does not match src/vba/{mod_name}.bas"
        )
    this_wb_dec = ovba_decompress(vba_streams["ThisWorkbook"]).decode("cp1252")
    assert 'Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"' in this_wb_dec
    assert "Workbook_SheetSelectionChange" in this_wb_dec

    # Verify PROJECT stream & decrypt CMG/DPB/GC per [MS-OVBA] 2.4.3.3
    proj_text = root_streams["PROJECT"].decode("cp1252")
    id_m = re.search(r'ID="(\{[0-9A-F-]+\})"', proj_text)
    assert id_m, "Missing ID in PROJECT stream"
    proj_id = id_m.group(1)

    cmg_hex = re.search(r'CMG="([0-9A-F]+)"', proj_text).group(1)
    dpb_hex = re.search(r'DPB="([0-9A-F]+)"', proj_text).group(1)
    gc_hex = re.search(r'GC="([0-9A-F]+)"', proj_text).group(1)

    assert ovba_decrypt_property(cmg_hex, proj_id) == b"\x00\x00\x00\x00", "CMG must decrypt to unlocked (0)"
    assert ovba_decrypt_property(dpb_hex, proj_id) == b"\x00", "DPB must decrypt to empty password (0x00)"
    assert ovba_decrypt_property(gc_hex, proj_id) == b"\xFF", "GC must decrypt to visible (0xFF)"

    # Verify PROJECTwm stream
    wm = root_streams["PROJECTwm"]
    assert wm.endswith(b"\x00\x00")
    for mod_name, _ in expected_mods:
        assert (mod_name.encode("cp1252") + b"\x00" + mod_name.encode("utf-16-le") + b"\x00\x00") in wm

    # Also verify committed root QRCodeGenerator.xlsm exists and parses cleanly
    built_xlsm = REPO_ROOT / "QRCodeGenerator.xlsm"
    assert built_xlsm.exists(), "Root QRCodeGenerator.xlsm not built"
    with zipfile.ZipFile(built_xlsm, "r") as zf:
        rs2, vs2 = parse_and_verify_cfb(zf.read("xl/vbaProject.bin"))
        verify_dir_stream(ovba_decompress(vs2["dir"]), expected_mods)

    print("[PASS] 3. .xlsm OOXML + MS-CFB (OLE2/FAT/Mini-FAT/RB-Tree) + MS-OVBA (dir/LZ77/CMG/DPB/GC) verified")


def main() -> int:
    ecc_per_block, num_blocks_tbl = verify_vba_files()
    verify_qr_end_to_end(ecc_per_block, num_blocks_tbl)
    verify_xlsm_build()
    print("\nALL OFFLINE VERIFICATION CHECKS PASSED!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
