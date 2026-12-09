#!/usr/bin/env python3
"""
scripts/build_xlsm.py
Cross-platform (macOS, Linux, Windows) 100% offline pure-Python builder for
QRCodeGenerator.xlsm (targeting Windows Excel 32-bit & 64-bit).

Implements:
  - [MS-OVBA] Section 2.4.1 LZ77 Compression
  - [MS-OVBA] Section 2.4.3.2 Project Property Encryption (CMG/DPB/GC)
  - [MS-OVBA] Section 2.3.4.2 VBA/dir, _VBA_PROJECT, PROJECT, PROJECTwm & Modules
  - [MS-CFB]  Version 3 OLE2 Compound File Binary (FAT, Mini-FAT, RB-Tree Dir)
  - OOXML     Macro-enabled Excel Workbook (.xlsm) with demo QR sheet

Zero third-party packages. Zero internet access. Zero Excel install required.
"""

from __future__ import annotations

import argparse
import os
import struct
import zipfile
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape


# =============================================================================
# 1. [MS-OVBA] Section 2.4.1 LZ77 Compression
# =============================================================================

def _ovba_copytoken_params(decompressed_offset: int) -> Tuple[int, int, int]:
    """Return (bit_count, max_length, max_offset) for a CopyToken at offset >= 1."""
    bit_count = max(4, (decompressed_offset - 1).bit_length())
    length_mask = 0xFFFF >> bit_count
    max_length = length_mask + 3
    max_offset = min(decompressed_offset, 1 << bit_count)
    return bit_count, max_length, max_offset


def ovba_compress(data: bytes) -> bytes:
    """Compress raw bytes into an [MS-OVBA] 2.4.1 CompressedContainer."""
    out = bytearray(b"\x01")  # SignatureByte

    if not data:
        return bytes(out)

    pos = 0
    total = len(data)
    while pos < total:
        chunk = data[pos : pos + 4096]
        chunk_len = len(chunk)
        pos += chunk_len

        comp_buf = bytearray()
        i = 0
        # Hash map from 3-byte prefix -> list of recent positions for fast LZ77 matching
        buckets: Dict[bytes, List[int]] = {}

        while i < chunk_len:
            flag_byte = 0
            token_buf = bytearray()

            for bit_idx in range(8):
                if i >= chunk_len:
                    break

                best_len = 0
                best_off = 0

                if i >= 1 and i + 3 <= chunk_len:
                    bit_count, max_len, max_off = _ovba_copytoken_params(i)
                    limit_len = min(max_len, chunk_len - i)
                    key = chunk[i : i + 3]
                    candidates = buckets.get(key)
                    if candidates:
                        # Search most recent candidates first
                        min_start = i - max_off
                        for cand in reversed(candidates[-32:]):
                            if cand < min_start:
                                break
                            # Allow overlapping LZ77 copy per [MS-OVBA] ByteCopy
                            match_len = 0
                            while (
                                match_len < limit_len
                                and chunk[cand + (match_len % (i - cand))]
                                == chunk[i + match_len]
                            ):
                                match_len += 1
                            if match_len >= 3 and match_len > best_len:
                                best_len = match_len
                                best_off = i - cand
                                if best_len == limit_len:
                                    break

                if best_len >= 3:
                    bit_count, _, _ = _ovba_copytoken_params(i)
                    copy_token = ((best_off - 1) << (16 - bit_count)) | (best_len - 3)
                    flag_byte |= 1 << bit_idx
                    token_buf.extend(struct.pack("<H", copy_token))
                    for step in range(best_len):
                        idx = i + step
                        if idx + 3 <= chunk_len:
                            buckets.setdefault(chunk[idx : idx + 3], []).append(idx)
                    i += best_len
                else:
                    token_buf.append(chunk[i])
                    if i + 3 <= chunk_len:
                        buckets.setdefault(chunk[i : i + 3], []).append(i)
                    i += 1

            comp_buf.append(flag_byte)
            comp_buf.extend(token_buf)

        if len(comp_buf) > 4096 and chunk_len == 4096:
            # Emit RawChunk (ChunkFlag = 0, Signature = 0b011, Size-3 = 4095)
            header = 0x3FFF
            out.extend(struct.pack("<H", header))
            out.extend(chunk)
        else:
            if len(comp_buf) > 4096:
                raise ValueError("Incompressible partial chunk exceeded 4096 bytes")
            # ChunkFlag = 1, Signature = 0b011, Size-3 = (len(comp_buf) + 2) - 3
            header = ((len(comp_buf) - 1) & 0x0FFF) | 0xB000
            out.extend(struct.pack("<H", header))
            out.extend(comp_buf)

    return bytes(out)


# =============================================================================
# 2. [MS-OVBA] Section 2.4.3.2 Project Property Encryption (CMG, DPB, GC)
# =============================================================================

def ovba_encrypt_property(project_clsid: str, data: bytes, seed: int) -> str:
    """Encrypt a PROJECT stream property (CMG/DPB/GC) per [MS-OVBA] 2.4.3.2."""
    proj_key = sum(project_clsid.encode("ascii")) & 0xFF
    version = 2
    seed &= 0xFF

    version_enc = seed ^ version
    proj_key_enc = seed ^ proj_key
    ignored_len = (seed & 0x06) // 2

    out = bytearray([seed, version_enc, proj_key_enc])

    unenc_1 = proj_key
    enc_1 = proj_key_enc
    enc_2 = version_enc

    payload = bytes([0] * ignored_len) + struct.pack("<I", len(data)) + data
    for b in payload:
        b_enc = b ^ ((enc_2 + unenc_1) & 0xFF)
        out.append(b_enc)
        enc_2 = enc_1
        enc_1 = b_enc
        unenc_1 = b

    return out.hex().upper()


# =============================================================================
# 3. [MS-CFB] Version 3 OLE2 Compound File Binary Writer
# =============================================================================

SECTOR_SIZE = 512
MINI_SECTOR_SIZE = 64
MINI_STREAM_CUTOFF = 4096
FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF


@dataclass
class _CfbEntry:
    name: str
    obj_type: int  # 1=Storage, 2=Stream, 5=Root
    data: bytes = b""
    children: Optional[List[int]] = None
    left_id: int = NOSTREAM
    right_id: int = NOSTREAM
    child_id: int = NOSTREAM
    color: int = 1  # 0=Red, 1=Black
    start_sector: int = ENDOFCHAIN
    stream_size: int = 0


def _cfb_name_sort_key(name: str) -> Tuple[int, str]:
    """[MS-CFB] Section 2.6.4 directory entry comparison: length first, then uppercase."""
    u16_len = len(name.encode("utf-16-le")) // 2
    return (u16_len, name.upper())


def _build_rb_tree(entries: List[_CfbEntry], child_indices: List[int]) -> int:
    """Arrange child_indices into a valid Red-Black BST and return root entry index."""
    if not child_indices:
        return NOSTREAM

    ordered = sorted(child_indices, key=lambda idx: _cfb_name_sort_key(entries[idx].name))

    # Height of complete levels: color deepest incomplete level Red, all upper levels Black
    n = len(ordered)
    max_depth = n.bit_length() - 1
    is_full = (n & (n + 1)) == 0

    def build(lo: int, hi: int, depth: int) -> int:
        if lo > hi:
            return NOSTREAM
        mid = (lo + hi) // 2
        idx = ordered[mid]
        entries[idx].left_id = build(lo, mid - 1, depth + 1)
        entries[idx].right_id = build(mid + 1, hi, depth + 1)
        if not is_full and depth == max_depth:
            entries[idx].color = 0  # Red
        else:
            entries[idx].color = 1  # Black
        return idx

    root = build(0, n - 1, 0)
    entries[root].color = 1  # Root of sibling tree must be Black
    return root


def _pack_dir_entry(entry: _CfbEntry) -> bytes:
    name_u16 = entry.name.encode("utf-16-le") + b"\x00\x00"
    if len(name_u16) > 64:
        raise ValueError(f"CFB entry name too long: {entry.name}")
    name_padded = name_u16.ljust(64, b"\x00")
    packed = struct.pack(
        "<64sHBBIII16sIQQIQ",
        name_padded,
        len(name_u16),
        entry.obj_type,
        entry.color,
        entry.left_id,
        entry.right_id,
        entry.child_id,
        b"\x00" * 16,  # CLSID
        0,             # State bits
        0,             # Creation time
        0,             # Modified time
        entry.start_sector,
        entry.stream_size,
    )
    assert len(packed) == 128
    return packed


def build_cfb(root_streams: Dict[str, bytes], vba_streams: Dict[str, bytes]) -> bytes:
    """Build a spec-compliant MS-CFB v3 binary for vbaProject.bin."""
    entries: List[_CfbEntry] = []

    # Entry 0: Root Entry
    entries.append(_CfbEntry(name="Root Entry", obj_type=5))
    # Entry 1: VBA Storage
    entries.append(_CfbEntry(name="VBA", obj_type=1))

    root_children = [1]
    for name, data in root_streams.items():
        idx = len(entries)
        entries.append(_CfbEntry(name=name, obj_type=2, data=data))
        root_children.append(idx)

    vba_children: List[int] = []
    for name, data in vba_streams.items():
        idx = len(entries)
        entries.append(_CfbEntry(name=name, obj_type=2, data=data))
        vba_children.append(idx)

    entries[0].child_id = _build_rb_tree(entries, root_children)
    entries[1].child_id = _build_rb_tree(entries, vba_children)

    # Allocate sectors
    sectors: List[bytearray] = []
    fat: List[int] = []
    mini_stream = bytearray()
    mini_fat: List[int] = []

    def alloc_regular_chain(raw: bytes) -> int:
        if not raw:
            return ENDOFCHAIN
        start = len(sectors)
        num_secs = (len(raw) + SECTOR_SIZE - 1) // SECTOR_SIZE
        for s_i in range(num_secs):
            chunk = raw[s_i * SECTOR_SIZE : (s_i + 1) * SECTOR_SIZE]
            sectors.append(bytearray(chunk.ljust(SECTOR_SIZE, b"\x00")))
            fat.append(start + s_i + 1 if s_i + 1 < num_secs else ENDOFCHAIN)
        return start

    def alloc_mini_chain(raw: bytes) -> int:
        if not raw:
            return ENDOFCHAIN
        start = len(mini_fat)
        num_secs = (len(raw) + MINI_SECTOR_SIZE - 1) // MINI_SECTOR_SIZE
        for s_i in range(num_secs):
            chunk = raw[s_i * MINI_SECTOR_SIZE : (s_i + 1) * MINI_SECTOR_SIZE]
            mini_stream.extend(chunk.ljust(MINI_SECTOR_SIZE, b"\x00"))
            mini_fat.append(start + s_i + 1 if s_i + 1 < num_secs else ENDOFCHAIN)
        return start

    # Place streams into mini-stream (< 4096 bytes) or regular sectors (>= 4096 bytes)
    for entry in entries[2:]:
        entry.stream_size = len(entry.data)
        if entry.stream_size == 0:
            entry.start_sector = ENDOFCHAIN
        elif entry.stream_size < MINI_STREAM_CUTOFF:
            entry.start_sector = alloc_mini_chain(entry.data)
        else:
            entry.start_sector = alloc_regular_chain(entry.data)

    # Root entry holds the mini-stream in regular sectors
    entries[0].stream_size = len(mini_stream)
    entries[0].start_sector = alloc_regular_chain(bytes(mini_stream)) if mini_stream else ENDOFCHAIN

    # Mini-FAT sectors
    if mini_fat:
        entries_per_sec = SECTOR_SIZE // 4
        padded_mf = mini_fat + [FREESECT] * ((-len(mini_fat)) % entries_per_sec)
        mf_bytes = struct.pack(f"<{len(padded_mf)}I", *padded_mf)
        first_minifat_sector = alloc_regular_chain(mf_bytes)
        num_minifat_sectors = len(mf_bytes) // SECTOR_SIZE
    else:
        first_minifat_sector = ENDOFCHAIN
        num_minifat_sectors = 0

    # Directory sectors (4 entries of 128 bytes per 512-byte sector)
    dir_raw = bytearray()
    for entry in entries:
        dir_raw.extend(_pack_dir_entry(entry))
    empty_entry = b"\x00" * 128
    while len(dir_raw) % SECTOR_SIZE != 0:
        dir_raw.extend(empty_entry)
    first_dir_sector = alloc_regular_chain(bytes(dir_raw))

    # FAT sectors (iterative convergence because FAT itself consumes sectors)
    entries_per_fat_sec = SECTOR_SIZE // 4
    num_fat_sectors = 1
    while True:
        needed = (len(fat) + num_fat_sectors + entries_per_fat_sec - 1) // entries_per_fat_sec
        if needed == num_fat_sectors:
            break
        num_fat_sectors = needed
    if num_fat_sectors > 109:
        raise ValueError("CFB file too large for inline DIFAT (>109 FAT sectors)")

    fat_sector_ids: List[int] = []
    for _ in range(num_fat_sectors):
        fat_sec_id = len(sectors)
        fat_sector_ids.append(fat_sec_id)
        fat.append(FATSECT)
        sectors.append(bytearray(SECTOR_SIZE))  # placeholder

    padded_fat = fat + [FREESECT] * ((-len(fat)) % entries_per_fat_sec)
    for i, sec_id in enumerate(fat_sector_ids):
        chunk_ints = padded_fat[i * entries_per_fat_sec : (i + 1) * entries_per_fat_sec]
        sectors[sec_id] = bytearray(struct.pack(f"<{entries_per_fat_sec}I", *chunk_ints))

    # Header (512 bytes)
    difat = fat_sector_ids + [FREESECT] * (109 - len(fat_sector_ids))
    header = struct.pack(
        "<8s16sHHHHH6s9I109I",
        b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1",  # Signature
        b"\x00" * 16,                         # CLSID
        0x003E,                               # MinorVersion
        0x0003,                               # MajorVersion (v3)
        0xFFFE,                               # ByteOrder (little-endian)
        9,                                    # SectorShift (512)
        6,                                    # MiniSectorShift (64)
        b"\x00" * 6,                          # Reserved (6 bytes)
        0,                                    # NumDirectorySectors (0 for v3)
        num_fat_sectors,                      # NumFATSectors
        first_dir_sector,                     # FirstDirectorySectorLocation
        0,                                    # TransactionSignatureNumber
        MINI_STREAM_CUTOFF,                   # MiniStreamCutoffSize (4096)
        first_minifat_sector,                 # FirstMiniFATSectorLocation
        num_minifat_sectors,                  # NumMiniFATSectors
        ENDOFCHAIN,                           # FirstDIFATSectorLocation
        0,                                    # NumDIFATSectors
        *difat,
    )
    assert len(header) == SECTOR_SIZE

    out = bytearray(header)
    for sec in sectors:
        out.extend(sec)
    return bytes(out)


# =============================================================================
# 4. [MS-OVBA] vbaProject.bin Builder
# =============================================================================

@dataclass
class VbaModuleSpec:
    name: str
    is_document: bool
    source_code: str  # Complete VBA module text including Attribute VB_* lines


def _normalize_vba_source(text: str) -> bytes:
    """Normalize line endings to CRLF and encode as Windows-1252 (cp1252)."""
    normalized = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
    if not normalized.endswith("\r\n"):
        normalized += "\r\n"
    return normalized.encode("cp1252")


def _strip_cls_header_for_document(raw_cls: str, doc_name: str, base_clsid: str) -> str:
    """Extract clean VBA code from .cls file and prepend Excel Document Attributes."""
    lines = raw_cls.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    body_lines: List[str] = []
    in_header = False
    for line in lines:
        stripped = line.strip()
        if stripped.startswith("VERSION "):
            continue
        if stripped == "BEGIN":
            in_header = True
            continue
        if in_header:
            if stripped == "END":
                in_header = False
            continue
        if stripped.startswith("Attribute VB_"):
            continue
        body_lines.append(line)

    body = "\n".join(body_lines).lstrip("\n")
    attrs = (
        f'Attribute VB_Name = "{doc_name}"\n'
        f'Attribute VB_Base = "0{{{base_clsid}}}"\n'
        f"Attribute VB_GlobalNameSpace = False\n"
        f"Attribute VB_Creatable = False\n"
        f"Attribute VB_PredeclaredId = True\n"
        f"Attribute VB_Exposed = True\n"
        f"Attribute VB_TemplateDerived = False\n"
        f"Attribute VB_Customizable = True\n"
    )
    return attrs + body


def _build_dir_stream(modules: List[VbaModuleSpec], project_name: str = "VBAProject") -> bytes:
    """Build uncompressed [MS-OVBA] Section 2.3.4.2 VBA/dir binary stream."""
    buf = bytearray()

    # PROJECTINFORMATION
    buf.extend(struct.pack("<HII", 0x0001, 4, 1))          # PROJECTSYSKIND (Win32)
    buf.extend(struct.pack("<HII", 0x0002, 4, 0x0409))     # PROJECTLCID (en-US)
    buf.extend(struct.pack("<HII", 0x0014, 4, 0x0409))     # PROJECTLCIDINVOKE
    buf.extend(struct.pack("<HIH", 0x0003, 2, 1252))       # PROJECTCODEPAGE (cp1252)

    proj_b = project_name.encode("cp1252")
    buf.extend(struct.pack("<HI", 0x0004, len(proj_b)) + proj_b)  # PROJECTNAME

    buf.extend(struct.pack("<HI", 0x0005, 0))              # PROJECTDOCSTRING
    buf.extend(struct.pack("<HI", 0x0040, 0))              # PROJECTDOCSTRINGUNICODE
    buf.extend(struct.pack("<HI", 0x0006, 0))              # PROJECTHELPFILEPATH1
    buf.extend(struct.pack("<HI", 0x003D, 0))              # PROJECTHELPFILEPATH2
    buf.extend(struct.pack("<HII", 0x0007, 4, 0))          # PROJECTHELPCONTEXT
    buf.extend(struct.pack("<HII", 0x0008, 4, 0))          # PROJECTLIBFLAGS
    buf.extend(struct.pack("<HIIH", 0x0009, 4, 1, 0))      # PROJECTVERSION (Reserved=4, Maj=1, Min=0)
    buf.extend(struct.pack("<HI", 0x000C, 0))              # PROJECTCONSTANTS
    buf.extend(struct.pack("<HI", 0x003C, 0))              # PROJECTCONSTANTSUNICODE

    # PROJECTREFERENCES: stdole (OLE Automation - standard on every Windows PC)
    ref_name = "stdole"
    ref_mbcs = ref_name.encode("cp1252")
    ref_u16 = ref_name.encode("utf-16-le")
    buf.extend(struct.pack("<HI", 0x0016, len(ref_mbcs)) + ref_mbcs)
    buf.extend(struct.pack("<HI", 0x003E, len(ref_u16)) + ref_u16)

    libid = (
        b"*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#"
        b"C:\\Windows\\System32\\stdole2.tlb#OLE Automation"
    )
    reg_body = struct.pack("<I", len(libid)) + libid + struct.pack("<IH", 0, 0)
    buf.extend(struct.pack("<HI", 0x000D, len(reg_body)) + reg_body)

    # PROJECTMODULES
    buf.extend(struct.pack("<HIH", 0x000F, 2, len(modules)))
    buf.extend(struct.pack("<HIH", 0x0013, 2, 0xFFFF))     # PROJECTCOOKIE

    for mod in modules:
        m_mbcs = mod.name.encode("cp1252")
        m_u16 = mod.name.encode("utf-16-le")

        buf.extend(struct.pack("<HI", 0x0019, len(m_mbcs)) + m_mbcs)  # MODULENAME
        buf.extend(struct.pack("<HI", 0x0047, len(m_u16)) + m_u16)    # MODULENAMEUNICODE
        buf.extend(struct.pack("<HI", 0x001A, len(m_mbcs)) + m_mbcs)  # MODULESTREAMNAME
        buf.extend(struct.pack("<HI", 0x0032, len(m_u16)) + m_u16)    # MODULESTREAMNAMEUNICODE
        buf.extend(struct.pack("<HI", 0x001C, 0))                     # MODULEDOCSTRING
        buf.extend(struct.pack("<HI", 0x0048, 0))                     # MODULEDOCSTRINGUNICODE
        buf.extend(struct.pack("<HII", 0x0031, 4, 0))                 # MODULEOFFSET (TextOffset=0)
        buf.extend(struct.pack("<HII", 0x001E, 4, 0))                 # MODULEHELPCONTEXT
        buf.extend(struct.pack("<HIH", 0x002C, 2, 0xFFFF))            # MODULECOOKIE
        mod_type_id = 0x0022 if mod.is_document else 0x0021           # Document/Class vs Procedural
        buf.extend(struct.pack("<HI", mod_type_id, 0))                # MODULETYPE
        buf.extend(struct.pack("<HI", 0x002B, 0))                     # Module Terminator

    buf.extend(struct.pack("<HI", 0x0010, 0))                         # PROJECTMODULES Terminator
    return bytes(buf)


def _build_project_stream(modules: List[VbaModuleSpec], project_clsid: str) -> bytes:
    """Build [MS-OVBA] Section 2.3.1 PROJECT text stream."""
    cmg = ovba_encrypt_property(project_clsid, b"\x00\x00\x00\x00", seed=0x48)
    dpb = ovba_encrypt_property(project_clsid, b"\x00", seed=0x52)
    gc = ovba_encrypt_property(project_clsid, b"\xFF", seed=0x64)

    lines = [f'ID="{project_clsid}"']
    for mod in modules:
        if mod.is_document:
            lines.append(f"Document={mod.name}/&H00000000")
        else:
            lines.append(f"Module={mod.name}")

    lines.extend([
        'Name="VBAProject"',
        'HelpContextID="0"',
        'VersionCompatible32="393222000"',
        f'CMG="{cmg}"',
        f'DPB="{dpb}"',
        f'GC="{gc}"',
        "",
        "[Host Extender Info]",
        "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
        "",
        "[Workspace]",
    ])
    for mod in modules:
        lines.append(f"{mod.name}=0, 0, 0, 0, C")

    return ("\r\n".join(lines) + "\r\n").encode("cp1252")


def _build_projectwm_stream(modules: List[VbaModuleSpec]) -> bytes:
    """Build [MS-OVBA] Section 2.3.3.1 PROJECTwm name mapping stream."""
    buf = bytearray()
    for mod in modules:
        buf.extend(mod.name.encode("cp1252") + b"\x00")
        buf.extend(mod.name.encode("utf-16-le") + b"\x00\x00")
    buf.extend(b"\x00\x00")
    return bytes(buf)


def build_vba_project_bin(vba_dir: Path) -> bytes:
    """Read VBA source files from vba_dir and return complete xl/vbaProject.bin bytes."""
    this_wb_raw = (vba_dir / "ThisWorkbook.cls").read_text(encoding="utf-8")
    mod_core_raw = (vba_dir / "modQrCore.bas").read_text(encoding="utf-8")
    mod_rend_raw = (vba_dir / "modQrRenderer.bas").read_text(encoding="utf-8")
    mod_excel_raw = (vba_dir / "modQrExcel.bas").read_text(encoding="utf-8")

    # Standard Excel COM CLSIDs for Workbook and Worksheet document modules
    this_wb_src = _strip_cls_header_for_document(
        this_wb_raw, "ThisWorkbook", "00020819-0000-0000-C000-000000000046"
    )
    sheet1_src = _strip_cls_header_for_document(
        "Option Explicit\n", "Sheet1", "00020820-0000-0000-C000-000000000046"
    )

    modules = [
        VbaModuleSpec(name="ThisWorkbook", is_document=True, source_code=this_wb_src),
        VbaModuleSpec(name="Sheet1", is_document=True, source_code=sheet1_src),
        VbaModuleSpec(name="modQrCore", is_document=False, source_code=mod_core_raw),
        VbaModuleSpec(name="modQrRenderer", is_document=False, source_code=mod_rend_raw),
        VbaModuleSpec(name="modQrExcel", is_document=False, source_code=mod_excel_raw),
    ]

    project_clsid = "{B4E8A312-7F4C-4D9E-A105-6C2D9F8B3E41}"

    vba_streams: Dict[str, bytes] = {
        # Version-independent header (0xFFFF) instructs Excel to recompile from source
        "_VBA_PROJECT": b"\xCC\x61\xFF\xFF\x00\x00\x00",
        "dir": ovba_compress(_build_dir_stream(modules)),
    }
    for mod in modules:
        vba_streams[mod.name] = ovba_compress(_normalize_vba_source(mod.source_code))

    root_streams: Dict[str, bytes] = {
        "PROJECT": _build_project_stream(modules, project_clsid),
        "PROJECTwm": _build_projectwm_stream(modules),
    }

    return build_cfb(root_streams, vba_streams)


# =============================================================================
# 5. OOXML Macro-Enabled Workbook (.xlsm) Packager
# =============================================================================

DEMO_ROWS = [
    ("Sample Word / Text", "Category", "Notes"),
    ("Hello", "Single word", "Click this cell to generate an offline QR code"),
    ("SKU-2026-0042", "Inventory ID", "Scan with any phone camera or barcode scanner"),
    ("https://offline.local/docs", "URL", "Works completely offline (no internet needed)"),
    ("Wi-Fi:WIFI:S:OfficeGuest;T:WPA;P:Secret123;;", "Payload", "Standard QR payload string"),
    ("你好世界", "Unicode (CJK)", "Pure-VBA UTF-8 encoding works offline"),
    ("Café ☕ 2026", "Unicode + Symbols", "Supports accented chars and symbols"),
    ("Press Ctrl+Shift+Q to pause/resume Auto QR", "Shortcut", "Run StampQRAtSelection to keep a QR permanently"),
]


def _col_letter(col_idx_1based: int) -> str:
    res = ""
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _build_sheet1_xml() -> str:
    row_xml_parts: List[str] = []
    for r_idx, row_vals in enumerate(DEMO_ROWS, start=1):
        cells_xml: List[str] = []
        style_id = 1 if r_idx == 1 else 0
        for c_idx, val in enumerate(row_vals, start=1):
            ref = f"{_col_letter(c_idx)}{r_idx}"
            esc_val = xml_escape(val)
            cells_xml.append(
                f'<c r="{ref}" s="{style_id}" t="inlineStr"><is><t>{esc_val}</t></is></c>'
            )
        row_xml_parts.append(f'<row r="{r_idx}">{"".join(cells_xml)}</row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n'
        '  <sheetPr codeName="Sheet1"/>\n'
        '  <dimension ref="A1:C8"/>\n'
        '  <sheetViews>\n'
        '    <sheetView tabSelected="1" workbookViewId="0">\n'
        '      <selection activeCell="A2" sqref="A2"/>\n'
        '    </sheetView>\n'
        '  </sheetViews>\n'
        '  <sheetFormatPr defaultRowHeight="18"/>\n'
        '  <cols>\n'
        '    <col min="1" max="1" width="44" customWidth="1"/>\n'
        '    <col min="2" max="2" width="20" customWidth="1"/>\n'
        '    <col min="3" max="3" width="48" customWidth="1"/>\n'
        '  </cols>\n'
        f'  <sheetData>{"".join(row_xml_parts)}</sheetData>\n'
        '</worksheet>\n'
    )


def build_xlsm(vba_dir: Path, output_path: Path) -> None:
    """Assemble complete macro-enabled .xlsm workbook."""
    vba_bin = build_vba_project_bin(vba_dir)
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n'
        '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n'
        '  <Default Extension="xml" ContentType="application/xml"/>\n'
        '  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>\n'
        '  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>\n'
        '  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>\n'
        '  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>\n'
        '  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>\n'
        '  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>\n'
        '</Types>\n'
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
        '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>\n'
        '  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>\n'
        '  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>\n'
        '</Relationships>\n'
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n'
        '  <fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="22228"/>\n'
        '  <workbookPr codeName="ThisWorkbook" defaultThemeVersion="166925"/>\n'
        '  <bookViews>\n'
        '    <workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14000"/>\n'
        '  </bookViews>\n'
        '  <sheets>\n'
        '    <sheet name="QR Demo" sheetId="1" r:id="rId1"/>\n'
        '  </sheets>\n'
        '  <calcPr calcId="191029"/>\n'
        '</workbook>\n'
    )

    workbook_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
        '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>\n'
        '  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>\n'
        '  <Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>\n'
        '</Relationships>\n'
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\n'
        '  <fonts count="2">\n'
        '    <font><sz val="11"/><name val="Calibri"/></font>\n'
        '    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>\n'
        '  </fonts>\n'
        '  <fills count="3">\n'
        '    <fill><patternFill patternType="none"/></fill>\n'
        '    <fill><patternFill patternType="gray125"/></fill>\n'
        '    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>\n'
        '  </fills>\n'
        '  <borders count="1">\n'
        '    <border><left/><right/><top/><bottom/><diagonal/></border>\n'
        '  </borders>\n'
        '  <cellStyleXfs count="1">\n'
        '    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>\n'
        '  </cellStyleXfs>\n'
        '  <cellXfs count="2">\n'
        '    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>\n'
        '    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>\n'
        '  </cellXfs>\n'
        '  <cellStyles count="1">\n'
        '    <cellStyle name="Normal" xfId="0" builtinId="0"/>\n'
        '  </cellStyles>\n'
        '</styleSheet>\n'
    )

    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
        ' xmlns:dc="http://purl.org/dc/elements/1.1/"'
        ' xmlns:dcterms="http://purl.org/dc/terms/"'
        ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
        '  <dc:title>Offline Excel QR Code Generator</dc:title>\n'
        '  <dc:creator>Excel QR Generator Builder</dc:creator>\n'
        f'  <dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>\n'
        f'  <dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>\n'
        '</cp:coreProperties>\n'
    )

    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"'
        ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">\n'
        '  <Application>Microsoft Excel</Application>\n'
        '  <AppVersion>16.0300</AppVersion>\n'
        '</Properties>\n'
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet1.xml", _build_sheet1_xml().encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
        zf.writestr("xl/vbaProject.bin", vba_bin)
        zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))
        zf.writestr("docProps/app.xml", app_xml.encode("utf-8"))


def main() -> int:
    repo_root = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(
        description="Build offline Windows Excel QRCodeGenerator.xlsm (runs on macOS, Linux, and Windows)."
    )
    parser.add_argument(
        "-v",
        "--vba-dir",
        type=Path,
        default=repo_root / "src" / "vba",
        help="Directory containing VBA source files (default: src/vba)",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=repo_root / "QRCodeGenerator.xlsm",
        help="Output .xlsm path (default: QRCodeGenerator.xlsm)",
    )
    args = parser.parse_args()

    build_xlsm(args.vba_dir, args.output)
    size_kb = os.path.getsize(args.output) / 1024.0
    print(f"Built {args.output} ({size_kb:.1f} KB) successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
