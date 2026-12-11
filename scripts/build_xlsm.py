#!/usr/bin/env python3
"""
build_xlsm.py
100% offline, zero-dependency (Python 3 standard library only) builder that
compiles src/vba/*.cls and src/vba/*.bas into a spec-compliant Microsoft Excel
Macro-Enabled Workbook (.xlsm) directly on Linux, macOS, or Windows.

Implements:
  - [MS-OVBA] Section 2.4.1 LZ77 Compression
  - [MS-OVBA] Section 2.3   VBA Project Storage (_VBA_PROJECT, dir, PROJECT,
                             PROJECTwm, Document/Class/Standard module streams)
  - [MS-CFB]  Version 3     OLE2 Compound File Binary Format (FAT, MiniFAT,
                             MiniStream, Red-Black Directory BST)
  - ECMA-376  SpreadsheetML Control Panel worksheet, Yes/No data validations,
                             and VML Form Control buttons wired to VBA macros
"""

from __future__ import annotations

import argparse
import os
import struct
import sys
import uuid
import zipfile
from dataclasses import dataclass
from datetime import datetime, timezone
from xml.sax.saxutils import escape as xml_escape

# =============================================================================
# 1. [MS-OVBA] Section 2.4.1 Compression
# =============================================================================

def _copy_token_help(difference: int) -> tuple[int, int]:
    """Return (bit_count, max_length) per [MS-OVBA] 2.4.1.3.19."""
    bit_count = max(4, (difference - 1).bit_length())
    max_length = (0xFFFF >> bit_count) + 3
    return bit_count, max_length


def _compress_chunk(chunk: bytes) -> bytes:
    """Compress a single chunk of length 1..4096 per [MS-OVBA] 2.4.1.3.7."""
    n = len(chunk)
    out = bytearray()
    pos = 0

    while pos < n:
        flag_byte = 0
        tokens = bytearray()
        for bit_idx in range(8):
            if pos >= n:
                break

            best_len = 0
            best_offset = 0

            if pos > 0 and pos + 3 <= n:
                bit_count, max_len = _copy_token_help(pos)
                limit_len = min(max_len, n - pos)
                prefix = chunk[pos : pos + 3]

                # Search backwards within the chunk for longest match
                search_end = pos
                idx = chunk.rfind(prefix, 0, search_end)
                checks = 0
                while idx != -1 and checks < 64:
                    checks += 1
                    mlen = 3
                    while mlen < limit_len and chunk[idx + mlen] == chunk[pos + mlen]:
                        mlen += 1
                    if mlen > best_len:
                        best_len = mlen
                        best_offset = pos - idx
                        if best_len == limit_len:
                            break
                    if idx == 0:
                        break
                    idx = chunk.rfind(prefix, 0, idx)

            if best_len >= 3:
                bit_count, _ = _copy_token_help(pos)
                token = ((best_offset - 1) << (16 - bit_count)) | (best_len - 3)
                tokens.extend(struct.pack("<H", token))
                flag_byte |= 1 << bit_idx
                pos += best_len
            else:
                tokens.append(chunk[pos])
                pos += 1

        out.append(flag_byte)
        out.extend(tokens)

    if len(out) <= 4096:
        # CompressedChunk: Flag=1 (0x8000), Sig=0b011 (0x3000), Size=len(out)-1
        header = 0xB000 | (len(out) - 1)
        return struct.pack("<H", header) + bytes(out)

    # RawChunk fallback (valid per MS-OVBA when uncompressed chunk is 4096 bytes)
    if n == 4096:
        header = 0x3000 | 4095
        return struct.pack("<H", header) + chunk

    raise ValueError(f"Chunk of {n} bytes expanded beyond 4096-byte MS-OVBA chunk limit.")


def ovba_compress(data: bytes) -> bytes:
    """Compress raw bytes into an [MS-OVBA] CompressedContainer."""
    result = bytearray(b"\x01")
    if not data:
        return bytes(result)
    for offset in range(0, len(data), 4096):
        result.extend(_compress_chunk(data[offset : offset + 4096]))
    return bytes(result)


# =============================================================================
# 2. [MS-CFB] Version 3 (OLE2) Compound File Writer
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
    children: list[int] | None = None
    left_id: int = NOSTREAM
    right_id: int = NOSTREAM
    child_id: int = NOSTREAM
    color: int = 1  # 0=Red, 1=Black
    start_sect: int = 0
    stream_size: int = 0


def _cfb_name_key(name: str) -> tuple[int, str]:
    """[MS-CFB] 2.6.4 directory entry comparison key: length first, then uppercase."""
    return (len(name), name.upper())


def _build_rb_bst(entries: list[_CfbEntry], child_ids: list[int]) -> int:
    """Arrange sibling directory IDs into a valid Red-Black BST and return root ID."""
    if not child_ids:
        return NOSTREAM

    ordered = sorted(child_ids, key=lambda idx: _cfb_name_key(entries[idx].name))

    def max_depth_of(n: int) -> int:
        if n <= 0:
            return 0
        return 1 + max(max_depth_of(n // 2), max_depth_of(n - 1 - n // 2))

    full_depth = max_depth_of(len(ordered))
    is_perfect = (len(ordered) & (len(ordered) + 1)) == 0

    def build(sub: list[int], depth: int) -> int:
        if not sub:
            return NOSTREAM
        mid = len(sub) // 2
        nid = sub[mid]
        entries[nid].left_id = build(sub[:mid], depth + 1)
        entries[nid].right_id = build(sub[mid + 1 :], depth + 1)
        # Color only the incomplete bottom leaf level Red (0); all other levels Black (1)
        if not is_perfect and depth == full_depth and depth > 1:
            entries[nid].color = 0
        else:
            entries[nid].color = 1
        return nid

    root_id = build(ordered, 1)
    entries[root_id].color = 1  # Root of every sibling tree MUST be Black
    return root_id


def _pack_dir_entry(entry: _CfbEntry) -> bytes:
    if entry.obj_type == 0:
        return b"\x00" * 128

    name_u16 = entry.name.encode("utf-16-le") + b"\x00\x00"
    if len(name_u16) > 64:
        raise ValueError(f"CFB directory entry name too long: {entry.name}")
    name_padded = name_u16.ljust(64, b"\x00")

    return struct.pack(
        "<64sHBBIII16sIQQIQ",
        name_padded,
        len(name_u16),
        entry.obj_type,
        entry.color,
        entry.left_id,
        entry.right_id,
        entry.child_id,
        b"\x00" * 16,  # CLSID
        0,  # State bits
        0,  # Creation time
        0,  # Modified time
        entry.start_sect,
        entry.stream_size,
    )


def build_cfb_file(root_streams: dict[str, bytes], vba_streams: dict[str, bytes]) -> bytes:
    """
    Build a spec-compliant [MS-CFB] v3 compound file containing:
      Root Entry
        ├── <root_streams>  (PROJECT, PROJECTwm)
        └── VBA             (Storage)
              └── <vba_streams> (_VBA_PROJECT, dir, modules...)
    """
    entries: list[_CfbEntry] = []
    entries.append(_CfbEntry(name="Root Entry", obj_type=5, children=[]))

    vba_idx = len(entries)
    entries.append(_CfbEntry(name="VBA", obj_type=1, children=[]))
    entries[0].children.append(vba_idx)

    for name, data in root_streams.items():
        idx = len(entries)
        entries.append(_CfbEntry(name=name, obj_type=2, data=data))
        entries[0].children.append(idx)

    for name, data in vba_streams.items():
        idx = len(entries)
        entries.append(_CfbEntry(name=name, obj_type=2, data=data))
        entries[vba_idx].children.append(idx)

    # Wire valid Red-Black BST links for Root Entry and VBA storage
    entries[0].child_id = _build_rb_bst(entries, entries[0].children)
    entries[vba_idx].child_id = _build_rb_bst(entries, entries[vba_idx].children)

    # Sector allocation lists
    sectors: list[bytes] = []
    fat: list[int] = []
    mini_stream = bytearray()
    mini_fat: list[int] = []

    def alloc_regular_chain(raw: bytes) -> int:
        if not raw:
            return ENDOFCHAIN
        start = len(sectors)
        num_sects = (len(raw) + SECTOR_SIZE - 1) // SECTOR_SIZE
        for i in range(num_sects):
            chunk = raw[i * SECTOR_SIZE : (i + 1) * SECTOR_SIZE]
            sectors.append(chunk.ljust(SECTOR_SIZE, b"\x00"))
            fat.append(start + i + 1 if i + 1 < num_sects else ENDOFCHAIN)
        return start

    def alloc_mini_chain(raw: bytes) -> int:
        if not raw:
            return ENDOFCHAIN
        start = len(mini_fat)
        num_mini = (len(raw) + MINI_SECTOR_SIZE - 1) // MINI_SECTOR_SIZE
        for i in range(num_mini):
            chunk = raw[i * MINI_SECTOR_SIZE : (i + 1) * MINI_SECTOR_SIZE]
            mini_stream.extend(chunk.ljust(MINI_SECTOR_SIZE, b"\x00"))
            mini_fat.append(start + i + 1 if i + 1 < num_mini else ENDOFCHAIN)
        return start

    # Allocate data for all stream entries
    for entry in entries:
        if entry.obj_type == 2:
            entry.stream_size = len(entry.data)
            if len(entry.data) == 0:
                entry.start_sect = ENDOFCHAIN
            elif len(entry.data) < MINI_STREAM_CUTOFF:
                entry.start_sect = alloc_mini_chain(entry.data)
            else:
                entry.start_sect = alloc_regular_chain(entry.data)
        elif entry.obj_type == 1:
            entry.start_sect = 0
            entry.stream_size = 0

    # Allocate MiniStream inside Root Entry
    if mini_stream:
        entries[0].start_sect = alloc_regular_chain(bytes(mini_stream))
        entries[0].stream_size = len(mini_stream)
    else:
        entries[0].start_sect = ENDOFCHAIN
        entries[0].stream_size = 0

    # Allocate MiniFAT sectors
    if mini_fat:
        entries_per_sect = SECTOR_SIZE // 4
        padded_len = ((len(mini_fat) + entries_per_sect - 1) // entries_per_sect) * entries_per_sect
        padded_mf = mini_fat + [FREESECT] * (padded_len - len(mini_fat))
        mini_fat_bytes = struct.pack(f"<{len(padded_mf)}I", *padded_mf)
        first_mini_fat_sect = alloc_regular_chain(mini_fat_bytes)
        num_mini_fat_sects = len(mini_fat_bytes) // SECTOR_SIZE
    else:
        first_mini_fat_sect = ENDOFCHAIN
        num_mini_fat_sects = 0

    # Pack Directory Stream (4 entries per 512-byte sector)
    dir_bytes = bytearray()
    for entry in entries:
        dir_bytes.extend(_pack_dir_entry(entry))
    rem = len(dir_bytes) % SECTOR_SIZE
    if rem:
        dir_bytes.extend(b"\x00" * (SECTOR_SIZE - rem))
    first_dir_sect = alloc_regular_chain(bytes(dir_bytes))

    # Allocate FAT sectors (converges in 1-2 iterations; <= 109 FAT sectors fits in header DIFAT)
    entries_per_fat = SECTOR_SIZE // 4
    num_fat_sects = 1
    while True:
        total_sects = len(sectors) + num_fat_sects
        needed = (total_sects + entries_per_fat - 1) // entries_per_fat
        if needed == num_fat_sects:
            break
        num_fat_sects = needed

    if num_fat_sects > 109:
        raise ValueError("CFB file exceeds 109 FAT sectors (DIFAT chaining not implemented).")

    fat_sect_ids: list[int] = []
    for _ in range(num_fat_sects):
        fat_sect_ids.append(len(fat))
        fat.append(FATSECT)

    padded_fat_len = num_fat_sects * entries_per_fat
    fat.extend([FREESECT] * (padded_fat_len - len(fat)))

    for i in range(num_fat_sects):
        chunk_entries = fat[i * entries_per_fat : (i + 1) * entries_per_fat]
        sectors.append(struct.pack(f"<{entries_per_fat}I", *chunk_entries))

    # Build 512-byte CFB v3 Header
    difat = fat_sect_ids + [FREESECT] * (109 - len(fat_sect_ids))
    header = struct.pack(
        "<8s16sHHHHHHIIIIIIIIII109I",
        b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1",  # Signature
        b"\x00" * 16,  # CLSID
        0x003E,  # MinorVersion
        0x0003,  # MajorVersion (v3)
        0xFFFE,  # ByteOrder (little-endian)
        0x0009,  # SectorShift (512)
        0x0006,  # MiniSectorShift (64)
        0,  # Reserved1 (uint16)
        0,  # Reserved2 (uint32)
        0,  # NumDirSectors (must be 0 for v3)
        num_fat_sects,
        first_dir_sect,
        0,  # TransactionSignature
        MINI_STREAM_CUTOFF,
        first_mini_fat_sect,
        num_mini_fat_sects,
        ENDOFCHAIN,  # FirstDIFATSectorLoc
        0,  # NumDIFATSectors
        *difat,
    )
    assert len(header) == 512

    return header + b"".join(sectors)


# =============================================================================
# 3. [MS-OVBA] VBA Project Compiler (xl/vbaProject.bin)
# =============================================================================

@dataclass
class VbaModuleSpec:
    name: str
    kind: str  # "document", "class", "standard"
    source_bytes: bytes


def _prepare_module_source(file_path: str, kind: str) -> bytes:
    """
    Read a .bas or .cls file as CP1252/ASCII CRLF bytes ready for MS-OVBA.
    For .cls files, strips the external VBE import wrapper (VERSION 1.0 CLASS .. END)
    while retaining all Attribute VB_* directives and VBA source code.
    """
    with open(file_path, "rb") as f:
        raw = f.read()

    # Ensure CRLF line endings
    raw = raw.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")

    if kind == "class":
        lines = raw.split(b"\r\n")
        # Strip leading VERSION / BEGIN ... END block if present
        start_idx = 0
        if lines and lines[0].startswith(b"VERSION "):
            for i, line in enumerate(lines):
                if line.strip() == b"END":
                    start_idx = i + 1
                    break
        raw = b"\r\n".join(lines[start_idx:])

    return raw


def _build_document_module_source(name: str, base_guid: str) -> bytes:
    lines = [
        f'Attribute VB_Name = "{name}"',
        f'Attribute VB_Base = "0{base_guid}"',
        "Attribute VB_GlobalNameSpace = False",
        "Attribute VB_Creatable = False",
        "Attribute VB_PredeclaredId = True",
        "Attribute VB_Exposed = True",
        "Attribute VB_TemplateDerived = False",
        "Attribute VB_Customizable = True",
        "",
    ]
    return "\r\n".join(lines).encode("cp1252")


def _build_dir_stream(modules: list[VbaModuleSpec]) -> bytes:
    """Build uncompressed [MS-OVBA] 2.3.4.2 dir stream bytes."""
    buf = bytearray()

    # PROJECTSYSKIND (Win32 = 1; universally compatible with 32-bit & 64-bit Excel)
    buf.extend(struct.pack("<HII", 0x0001, 4, 0x00000001))
    # PROJECTLCID (en-US = 0x0409)
    buf.extend(struct.pack("<HII", 0x0002, 4, 0x00000409))
    # PROJECTLCIDINVOKE (en-US = 0x0409)
    buf.extend(struct.pack("<HII", 0x0014, 4, 0x00000409))
    # PROJECTCODEPAGE (1252 = 0x04E4)
    buf.extend(struct.pack("<HIH", 0x0003, 2, 1252))
    # PROJECTNAME
    proj_name = b"VBAProject"
    buf.extend(struct.pack("<HI", 0x0004, len(proj_name)) + proj_name)
    # PROJECTDOCSTRING (empty)
    buf.extend(struct.pack("<HIHI", 0x0005, 0, 0x0040, 0))
    # PROJECTHELPFILEPATH (empty)
    buf.extend(struct.pack("<HIHI", 0x0006, 0, 0x003D, 0))
    # PROJECTHELPCONTEXT
    buf.extend(struct.pack("<HII", 0x0007, 4, 0))
    # PROJECTLIBFLAGS
    buf.extend(struct.pack("<HII", 0x0008, 4, 0))
    # PROJECTVERSION (Id=0x0009, Reserved=4, Major=1, Minor=0)
    buf.extend(struct.pack("<HIIH", 0x0009, 4, 1, 0))
    # PROJECTCONSTANTS (empty)
    buf.extend(struct.pack("<HIHI", 0x000C, 0, 0x003C, 0))

    # PROJECTREFERENCES: standard Excel built-in TypeLibs in Excel priority order
    # Baseline minor versions (VBA 4.0, Excel 1.6, stdole 2.0, Office 2.4)
    # automatically upgrade forward on Excel 2007/2010/2013/2016/2019/2021/365.
    references = [
        (
            "VBA",
            b"*\\G{000204EF-0000-0000-C000-000000000046}#4.0#9#"
            b"C:\\Program Files\\Common Files\\Microsoft Shared\\VBA\\VBA7.1\\VBE7.DLL#"
            b"Visual Basic For Applications",
        ),
        (
            "Excel",
            b"*\\G{00020813-0000-0000-C000-000000000046}#1.6#0#"
            b"C:\\Program Files\\Microsoft Office\\Root\\Office16\\EXCEL.EXE#"
            b"Microsoft Excel 16.0 Object Library",
        ),
        (
            "stdole",
            b"*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#"
            b"C:\\Windows\\System32\\stdole2.tlb#OLE Automation",
        ),
        (
            "Office",
            b"*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.4#0#"
            b"C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#"
            b"Microsoft Office 16.0 Object Library",
        ),
    ]

    for ref_label, libid in references:
        ref_name = ref_label.encode("cp1252")
        ref_name_u16 = ref_label.encode("utf-16-le")
        buf.extend(struct.pack("<HI", 0x0016, len(ref_name)) + ref_name)
        buf.extend(struct.pack("<HI", 0x003E, len(ref_name_u16)) + ref_name_u16)

        ref_reg_size = 4 + len(libid) + 4 + 2
        buf.extend(struct.pack("<HII", 0x000D, ref_reg_size, len(libid)))
        buf.extend(libid)
        buf.extend(struct.pack("<IH", 0, 0))

    # PROJECTMODULES
    buf.extend(struct.pack("<HIH", 0x000F, 2, len(modules)))
    # PROJECTCOOKIE
    buf.extend(struct.pack("<HIH", 0x0013, 2, 0xFFFF))

    for mod in modules:
        name_mbcs = mod.name.encode("cp1252")
        name_u16 = mod.name.encode("utf-16-le")

        # MODULENAME
        buf.extend(struct.pack("<HI", 0x0019, len(name_mbcs)) + name_mbcs)
        # MODULENAMEUNICODE
        buf.extend(struct.pack("<HI", 0x0047, len(name_u16)) + name_u16)
        # MODULESTREAMNAME
        buf.extend(struct.pack("<HI", 0x001A, len(name_mbcs)) + name_mbcs)
        buf.extend(struct.pack("<HI", 0x0032, len(name_u16)) + name_u16)
        # MODULEDOCSTRING (empty)
        buf.extend(struct.pack("<HIHI", 0x001C, 0, 0x0048, 0))
        # MODULEOFFSET (0 = no PerformanceCache, compressed source starts at byte 0)
        buf.extend(struct.pack("<HII", 0x0031, 4, 0))
        # MODULEHELPCONTEXT
        buf.extend(struct.pack("<HII", 0x001E, 4, 0))
        # MODULECOOKIE
        buf.extend(struct.pack("<HIH", 0x002C, 2, 0xFFFF))
        # MODULETYPE (0x0021 = procedural standard module, 0x0022 = document/class)
        type_id = 0x0021 if mod.kind == "standard" else 0x0022
        buf.extend(struct.pack("<HI", type_id, 0))
        # MODULETERMINATOR
        buf.extend(struct.pack("<HI", 0x002B, 0))

    # Project Information Terminator
    buf.extend(struct.pack("<HI", 0x0010, 0))
    return bytes(buf)


def _build_project_stream(modules: list[VbaModuleSpec], project_guid: str) -> bytes:
    """Build [MS-OVBA] 2.3.1 PROJECT text stream."""
    lines = [f'ID="{project_guid}"']
    for mod in modules:
        if mod.kind == "document":
            lines.append(f"Document={mod.name}/&H00000000")
        elif mod.kind == "class":
            lines.append(f"Class={mod.name}")
        else:
            lines.append(f"Module={mod.name}")

    lines.extend(
        [
            'Name="VBAProject"',
            'HelpContextID="0"',
            'VersionCompatible32="393222000"',
            "",
            "[Host Extender Info]",
            "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
            "",
            "[Workspace]",
        ]
    )
    for mod in modules:
        lines.append(f"{mod.name}=0, 0, 0, 0, C")
    lines.append("")
    return "\r\n".join(lines).encode("cp1252")


def _build_projectwm_stream(modules: list[VbaModuleSpec]) -> bytes:
    """Build [MS-OVBA] 2.3.3.1 PROJECTwm stream."""
    buf = bytearray()
    for mod in modules:
        buf.extend(mod.name.encode("cp1252") + b"\x00")
        buf.extend(mod.name.encode("utf-16-le") + b"\x00\x00")
    buf.extend(b"\x00\x00")
    return bytes(buf)


def build_vba_project_bin(vba_dir: str) -> bytes:
    """Compile all VBA modules in src/vba/ into xl/vbaProject.bin."""
    modules = [
        VbaModuleSpec(
            name="ThisWorkbook",
            kind="document",
            source_bytes=_build_document_module_source(
                "ThisWorkbook", "{00020819-0000-0000-C000-000000000046}"
            ),
        ),
        VbaModuleSpec(
            name="Sheet1",
            kind="document",
            source_bytes=_build_document_module_source(
                "Sheet1", "{00020820-0000-0000-C000-000000000046}"
            ),
        ),
        VbaModuleSpec(
            name="clsStringBuilder",
            kind="class",
            source_bytes=_prepare_module_source(
                os.path.join(vba_dir, "clsStringBuilder.cls"), "class"
            ),
        ),
        VbaModuleSpec(
            name="modZipAndFile",
            kind="standard",
            source_bytes=_prepare_module_source(
                os.path.join(vba_dir, "modZipAndFile.bas"), "standard"
            ),
        ),
        VbaModuleSpec(
            name="modOoxmlMeta",
            kind="standard",
            source_bytes=_prepare_module_source(
                os.path.join(vba_dir, "modOoxmlMeta.bas"), "standard"
            ),
        ),
        VbaModuleSpec(
            name="modDocxParser",
            kind="standard",
            source_bytes=_prepare_module_source(
                os.path.join(vba_dir, "modDocxParser.bas"), "standard"
            ),
        ),
        VbaModuleSpec(
            name="modDocxEntry",
            kind="standard",
            source_bytes=_prepare_module_source(
                os.path.join(vba_dir, "modDocxEntry.bas"), "standard"
            ),
        ),
    ]

    # Deterministic project UUID based on project namespace
    project_guid = "{" + str(uuid.uuid5(uuid.NAMESPACE_DNS, "docx-to-markdown.offline.vba")).upper() + "}"

    # _VBA_PROJECT version-independent 7-byte header (forces clean compilation on Excel open)
    vba_streams: dict[str, bytes] = {
        "_VBA_PROJECT": b"\xCC\x61\xFF\xFF\x00\x00\x00",
        "dir": ovba_compress(_build_dir_stream(modules)),
    }
    for mod in modules:
        vba_streams[mod.name] = ovba_compress(mod.source_bytes)

    root_streams: dict[str, bytes] = {
        "PROJECT": _build_project_stream(modules, project_guid),
        "PROJECTwm": _build_projectwm_stream(modules),
    }

    return build_cfb_file(root_streams, vba_streams)


# =============================================================================
# 4. ECMA-376 SpreadsheetML (.xlsm) Control Panel Package Builder
# =============================================================================

CONTENT_TYPES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
"""

ROOT_RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"""

WORKBOOK_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="24720"/>
  <workbookPr codeName="ThisWorkbook"/>
  <bookViews>
    <workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14000"/>
  </bookViews>
  <sheets>
    <sheet name="DOCX to Markdown" sheetId="1" r:id="rId1"/>
  </sheets>
  <calcPr calcId="191029"/>
</workbook>
"""

WORKBOOK_RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
</Relationships>
"""

SHEET1_RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
</Relationships>
"""

STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="6">
    <font><sz val="10"/><color rgb="FF263238"/><name val="Segoe UI"/></font>
    <font><b/><sz val="15"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/></font>
    <font><sz val="9.5"/><color rgb="FF37474F"/><name val="Segoe UI"/></font>
    <font><b/><sz val="10"/><color rgb="FF263238"/><name val="Segoe UI"/></font>
    <font><i/><sz val="10"/><color rgb="FF6E7D8A"/><name val="Segoe UI"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDF2F8"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF34495E"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFB4C6D6"/></left>
      <right style="thin"><color rgb="FFB4C6D6"/></right>
      <top style="thin"><color rgb="FFB4C6D6"/></top>
      <bottom style="thin"><color rgb="FFB4C6D6"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="9">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">
      <alignment vertical="center" indent="1"/>
    </xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">
      <alignment vertical="center" indent="1"/>
    </xf>
    <xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1">
      <alignment vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1">
      <alignment vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="5" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">
      <alignment horizontal="left" vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="5" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>
"""


def _inline_cell(ref: str, style_idx: int, text: str = "") -> str:
    if text:
        return f'<c r="{ref}" s="{style_idx}" t="inlineStr"><is><t>{xml_escape(text)}</t></is></c>'
    return f'<c r="{ref}" s="{style_idx}"/>'


def _build_sheet1_xml() -> str:
    row2_cells = [_inline_cell("B2", 1, "DOCX to Markdown Converter (100% Offline)")] + [
        _inline_cell(f"{c}2", 1) for c in "CDEFGH"
    ]
    row3_cells = [
        _inline_cell(
            "B3",
            2,
            "Converts .docx files to GitHub Flavored Markdown (GFM) with embedded image extraction. No internet or MS Word required.",
        )
    ] + [_inline_cell(f"{c}3", 2) for c in "CDEFGH"]

    row5_cells = [_inline_cell("B5", 3, "Source Folder (Batch Mode):")] + [
        _inline_cell(f"{c}5", 4) for c in "CDEF"
    ]
    row6_cells = [_inline_cell("B6", 3, "Output Folder (Optional):")] + [
        _inline_cell(f"{c}6", 4) for c in "CDEF"
    ]
    row7_cells = [
        _inline_cell("B7", 3, "Include Subfolders:"),
        _inline_cell("C7", 5, "Yes"),
        _inline_cell("D7", 6, "(Applies to Batch Folder Conversion)"),
        _inline_cell("E7", 6),
        _inline_cell("F7", 6),
    ]
    row8_cells = [
        _inline_cell("B8", 3, "Extract Embedded Images:"),
        _inline_cell("C8", 5, "Yes"),
        _inline_cell("D8", 6, "(Saves images to <docname>_media\\ next to each .md)"),
        _inline_cell("E8", 6),
        _inline_cell("F8", 6),
    ]
    row12_cells = [
        _inline_cell("B12", 7, "Timestamp"),
        _inline_cell("C12", 7, "Source DOCX"),
        _inline_cell("D12", 7, "Output Markdown"),
        _inline_cell("E12", 8, "Status"),
        _inline_cell("F12", 8, "Images"),
        _inline_cell("G12", 8, "Duration (s)"),
        _inline_cell("H12", 7, "Details"),
    ]

    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr codeName="Sheet1"/>
  <dimension ref="A1:H12"/>
  <sheetViews>
    <sheetView tabSelected="1" workbookViewId="0">
      <selection activeCell="B5" sqref="B5"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols>
    <col min="1" max="1" width="3.5" customWidth="1"/>
    <col min="2" max="2" width="25" customWidth="1"/>
    <col min="3" max="3" width="35" customWidth="1"/>
    <col min="4" max="4" width="35" customWidth="1"/>
    <col min="5" max="5" width="13" customWidth="1"/>
    <col min="6" max="6" width="12" customWidth="1"/>
    <col min="7" max="7" width="15" customWidth="1"/>
    <col min="8" max="8" width="37" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="2" ht="32" customHeight="1">{"".join(row2_cells)}</row>
    <row r="3" ht="20" customHeight="1">{"".join(row3_cells)}</row>
    <row r="5" ht="23" customHeight="1">{"".join(row5_cells)}</row>
    <row r="6" ht="23" customHeight="1">{"".join(row6_cells)}</row>
    <row r="7" ht="23" customHeight="1">{"".join(row7_cells)}</row>
    <row r="8" ht="23" customHeight="1">{"".join(row8_cells)}</row>
    <row r="9" ht="10" customHeight="1"/>
    <row r="10" ht="28" customHeight="1"/>
    <row r="11" ht="12" customHeight="1"/>
    <row r="12" ht="24" customHeight="1">{"".join(row12_cells)}</row>
  </sheetData>
  <mergeCells count="6">
    <mergeCell ref="B2:H2"/>
    <mergeCell ref="B3:H3"/>
    <mergeCell ref="C5:F5"/>
    <mergeCell ref="C6:F6"/>
    <mergeCell ref="D7:F7"/>
    <mergeCell ref="D8:F8"/>
  </mergeCells>
  <dataValidations count="2">
    <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C7">
      <formula1>&quot;Yes,No&quot;</formula1>
    </dataValidation>
    <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C8">
      <formula1>&quot;Yes,No&quot;</formula1>
    </dataValidation>
  </dataValidations>
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  <legacyDrawing r:id="rId1"/>
</worksheet>
"""


def _vml_button(shape_id: int, caption: str, macro_name: str, anchor: str) -> str:
    return f"""  <v:shape id="_x0000_s{shape_id}" type="#_x0000_t201"
           style="position:absolute;margin-left:0;margin-top:0;width:120pt;height:22pt;z-index:{shape_id - 1024};mso-wrap-style:tight"
           o:button="t" fillcolor="buttonFace [67]" strokecolor="windowText [64]" o:insetmode="auto">
    <v:fill color2="buttonFace [67]" o:detectmouseclick="t"/>
    <o:lock v:ext="edit" rotation="t"/>
    <v:textbox style="mso-direction-alt:auto" o:singleclick="f">
      <div style="text-align:center"><font face="Segoe UI" size="200" color="#000000">{xml_escape(caption)}</font></div>
    </v:textbox>
    <x:ClientData ObjectType="Button">
      <x:Anchor>{anchor}</x:Anchor>
      <x:PrintObject>False</x:PrintObject>
      <x:AutoFill>False</x:AutoFill>
      <x:FmlaMacro>{xml_escape(macro_name)}</x:FmlaMacro>
      <x:TextHAlign>Center</x:TextHAlign>
      <x:TextVAlign>Center</x:TextVAlign>
    </x:ClientData>
  </v:shape>"""


def _build_vml_drawing() -> str:
    # Anchors are 0-based: col1, dx1, row1, dy1, col2, dx2, row2, dy2
    buttons = [
        _vml_button(1025, "Browse Source...", "BrowseSourceFolder", "6, 4, 4, 2, 7, 40, 4, 21"),
        _vml_button(1026, "Browse Output...", "BrowseOutputFolder", "6, 4, 5, 2, 7, 40, 5, 21"),
        _vml_button(1027, "Convert Single DOCX...", "ConvertSingleDocx", "1, 0, 9, 2, 2, 0, 9, 26"),
        _vml_button(1028, "Run Batch Conversion", "ConvertBatchFolder", "2, 12, 9, 2, 3, 12, 9, 26"),
        _vml_button(1029, "Clear Log", "ClearLog", "3, 24, 9, 2, 4, 0, 9, 26"),
    ]
    return f"""<xml xmlns:v="urn:schemas-microsoft-com:vml"
     xmlns:o="urn:schemas-microsoft-com:office:office"
     xmlns:x="urn:schemas-microsoft-com:office:excel">
  <o:shapelayout v:ext="edit">
    <o:idmap v:ext="edit" data="1"/>
  </o:shapelayout>
  <v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe">
    <v:stroke joinstyle="miter"/>
    <v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>
    <o:lock v:ext="edit" shapetype="t"/>
  </v:shapetype>
{chr(10).join(buttons)}
</xml>
"""


def _build_core_props() -> str:
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:dcterms="http://purl.org/dc/terms/"
                   xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>DOCX to Markdown Converter (Offline)</dc:title>
  <dc:creator>DocxToMarkdown Offline Builder</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>
</cp:coreProperties>
"""


APP_PROPS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
            xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Microsoft Excel</Application>
  <HeadingPairs>
    <vt:vector size="2" baseType="variant">
      <vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>
      <vt:variant><vt:i4>1</vt:i4></vt:variant>
    </vt:vector>
  </HeadingPairs>
  <TitlesOfParts>
    <vt:vector size="1" baseType="lpstr">
      <vt:lpstr>DOCX to Markdown</vt:lpstr>
    </vt:vector>
  </TitlesOfParts>
</Properties>
"""


def build_xlsm(vba_dir: str, output_path: str) -> None:
    vba_bin = build_vba_project_bin(vba_dir)
    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    parts: list[tuple[str, bytes]] = [
        ("[Content_Types].xml", CONTENT_TYPES_XML.encode("utf-8")),
        ("_rels/.rels", ROOT_RELS_XML.encode("utf-8")),
        ("docProps/core.xml", _build_core_props().encode("utf-8")),
        ("docProps/app.xml", APP_PROPS_XML.encode("utf-8")),
        ("xl/workbook.xml", WORKBOOK_XML.encode("utf-8")),
        ("xl/_rels/workbook.xml.rels", WORKBOOK_RELS_XML.encode("utf-8")),
        ("xl/styles.xml", STYLES_XML.encode("utf-8")),
        ("xl/worksheets/sheet1.xml", _build_sheet1_xml().encode("utf-8")),
        ("xl/worksheets/_rels/sheet1.xml.rels", SHEET1_RELS_XML.encode("utf-8")),
        ("xl/drawings/vmlDrawing1.vml", _build_vml_drawing().encode("utf-8")),
        ("xl/vbaProject.bin", vba_bin),
    ]

    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for arcname, content in parts:
            zf.writestr(arcname, content)


def main() -> int:
    repo_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    parser = argparse.ArgumentParser(
        description="Build DocxToMarkdown.xlsm offline on Linux, macOS, or Windows (Python stdlib only)."
    )
    parser.add_argument(
        "--vba-dir",
        default=os.path.join(repo_root, "src", "vba"),
        help="Path to VBA source directory (default: src/vba).",
    )
    parser.add_argument(
        "--output",
        "-o",
        default=os.path.join(repo_root, "DocxToMarkdown.xlsm"),
        help="Output .xlsm path (default: DocxToMarkdown.xlsm).",
    )
    args = parser.parse_args()

    build_xlsm(args.vba_dir, args.output)
    size_bytes = os.path.getsize(args.output)
    print(f"SUCCESS: Built {args.output} ({size_bytes:,} bytes) completely offline.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
