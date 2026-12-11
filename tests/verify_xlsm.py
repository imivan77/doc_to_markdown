#!/usr/bin/env python3
"""
Independent structural & binary verifier for DocxToMarkdown.xlsm.
Does NOT import build_xlsm.py — parses the .xlsm ZIP, SpreadsheetML XML/VML,
MS-CFB v3 OLE2 container, Red-Black directory trees, MS-OVBA compressed streams,
and dir records from scratch to verify byte-exact integrity.
"""

from __future__ import annotations

import os
import struct
import sys
import xml.etree.ElementTree as ET
import zipfile

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_XLSM = os.path.join(REPO_ROOT, "DocxToMarkdown.xlsm")
VBA_DIR = os.path.join(REPO_ROOT, "src", "vba")

NOSTREAM = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
FREESECT = 0xFFFFFFFF


# =============================================================================
# Independent [MS-OVBA] 2.4.1.3.1 Decompressor
# =============================================================================

def ovba_decompress(buf: bytes) -> bytes:
    assert len(buf) >= 1 and buf[0] == 0x01, "Missing MS-OVBA 0x01 container signature."
    out = bytearray()
    pos = 1
    while pos < len(buf):
        assert pos + 2 <= len(buf), "Truncated CompressedChunkHeader."
        (header,) = struct.unpack_from("<H", buf, pos)
        pos += 2
        chunk_size = (header & 0x0FFF) + 1  # payload bytes following the 2-byte header
        sig = (header >> 12) & 0x07
        flag = (header >> 15) & 0x01
        assert sig == 0b011, f"Invalid MS-OVBA chunk signature: {bin(sig)}"
        chunk_end = pos + chunk_size
        assert chunk_end <= len(buf), f"Chunk overruns buffer ({chunk_end} > {len(buf)})."

        if flag == 0:
            assert chunk_size == 4096, f"RawChunk must be 4096 bytes, got {chunk_size}."
            out.extend(buf[pos:chunk_end])
            pos = chunk_end
            continue

        chunk_start_out = len(out)
        while pos < chunk_end:
            flag_byte = buf[pos]
            pos += 1
            for bit in range(8):
                if pos >= chunk_end:
                    break
                if (flag_byte >> bit) & 1:
                    assert pos + 2 <= chunk_end, "Truncated CopyToken."
                    (token,) = struct.unpack_from("<H", buf, pos)
                    pos += 2
                    diff = len(out) - chunk_start_out
                    assert diff > 0, "CopyToken at start of chunk."
                    bit_count = max(4, (diff - 1).bit_length())
                    length_mask = 0xFFFF >> bit_count
                    offset_mask = (~length_mask) & 0xFFFF
                    copy_len = (token & length_mask) + 3
                    copy_off = ((token & offset_mask) >> (16 - bit_count)) + 1
                    assert copy_off <= diff, f"CopyToken offset {copy_off} exceeds window {diff}."
                    for _ in range(copy_len):
                        out.append(out[-copy_off])
                else:
                    out.append(buf[pos])
                    pos += 1
    return bytes(out)


# =============================================================================
# Independent [MS-CFB] v3 OLE2 Reader + Red-Black Tree Validator
# =============================================================================

class CfbReader:
    def __init__(self, data: bytes) -> None:
        self.data = data
        assert len(data) >= 512 and len(data) % 512 == 0, "CFB file must be multiple of 512 bytes."
        assert data[:8] == b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1", "Invalid CFB signature."

        (
            minor_ver,
            major_ver,
            byte_order,
            sect_shift,
            mini_shift,
            _res1,
            _res2,
            num_dir_sects,
            num_fat_sects,
            first_dir_sect,
            _tx_sig,
            mini_cutoff,
            first_mini_fat_sect,
            num_mini_fat_sects,
            first_difat_sect,
            num_difat_sects,
        ) = struct.unpack_from("<HHHHHHIIIIIIIIII", data, 24)

        assert major_ver == 3 and minor_ver == 0x003E, f"Unexpected CFB version {major_ver}.{minor_ver}"
        assert byte_order == 0xFFFE, "CFB byte order must be little-endian."
        assert sect_shift == 9 and mini_shift == 6, "Expected 512B sectors and 64B mini-sectors."
        assert num_dir_sects == 0, "CFB v3 NumDirSectors must be 0."
        assert mini_cutoff == 4096, "Expected 4096-byte MiniStreamCutoff."
        assert num_difat_sects == 0 and first_difat_sect == ENDOFCHAIN

        self.sector_size = 1 << sect_shift
        self.mini_size = 1 << mini_shift
        self.mini_cutoff = mini_cutoff

        difat = struct.unpack_from("<109I", data, 76)
        fat_sectors = [s for s in difat[:num_fat_sects]]
        assert len(fat_sectors) == num_fat_sects and all(s < FREESECT for s in fat_sectors)

        self.fat: list[int] = []
        for s in fat_sectors:
            sect_bytes = self._read_sector(s)
            self.fat.extend(struct.unpack("<128I", sect_bytes))

        # Verify FAT marks its own sectors as FATSECT
        for s in fat_sectors:
            assert self.fat[s] == FATSECT, f"FAT sector {s} not marked FATSECT."

        # Read MiniFAT
        self.mini_fat: list[int] = []
        if num_mini_fat_sects > 0:
            mf_bytes = self._read_chain(first_mini_fat_sect, num_mini_fat_sects * self.sector_size)
            self.mini_fat = list(struct.unpack(f"<{len(mf_bytes) // 4}I", mf_bytes))

        # Read Directory Entries
        dir_bytes = self._read_chain(first_dir_sect)
        assert len(dir_bytes) % 128 == 0
        self.entries = []
        for off in range(0, len(dir_bytes), 128):
            chunk = dir_bytes[off : off + 128]
            name_raw, name_len, obj_type, color, left_id, right_id, child_id = struct.unpack_from(
                "<64sHBBIII", chunk, 0
            )
            start_sect, stream_size = struct.unpack_from("<IQ", chunk, 116)
            if obj_type == 0:
                self.entries.append(None)
                continue
            assert name_len >= 2 and name_len % 2 == 0 and name_len <= 64
            name = name_raw[: name_len - 2].decode("utf-16-le")
            self.entries.append(
                {
                    "name": name,
                    "type": obj_type,
                    "color": color,
                    "left": left_id,
                    "right": right_id,
                    "child": child_id,
                    "start": start_sect,
                    "size": stream_size,
                }
            )

        root = self.entries[0]
        assert root is not None and root["type"] == 5 and root["name"] == "Root Entry"
        self.mini_stream = (
            self._read_chain(root["start"], root["size"]) if root["size"] > 0 else b""
        )

    def _read_sector(self, sect_id: int) -> bytes:
        off = (sect_id + 1) * self.sector_size
        assert off + self.sector_size <= len(self.data), f"Sector {sect_id} out of range."
        return self.data[off : off + self.sector_size]

    def _read_chain(self, start_sect: int, exact_size: int | None = None) -> bytes:
        if start_sect == ENDOFCHAIN:
            return b""
        out = bytearray()
        curr = start_sect
        seen = set()
        while curr != ENDOFCHAIN:
            assert curr not in seen, "Cycle in FAT chain."
            seen.add(curr)
            out.extend(self._read_sector(curr))
            curr = self.fat[curr]
        return bytes(out[:exact_size]) if exact_size is not None else bytes(out)

    def _read_mini_chain(self, start_mini: int, exact_size: int) -> bytes:
        if exact_size == 0 or start_mini == ENDOFCHAIN:
            return b""
        out = bytearray()
        curr = start_mini
        seen = set()
        while curr != ENDOFCHAIN:
            assert curr not in seen, "Cycle in MiniFAT chain."
            seen.add(curr)
            off = curr * self.mini_size
            assert off + self.mini_size <= len(self.mini_stream), "Mini-sector out of bounds."
            out.extend(self.mini_stream[off : off + self.mini_size])
            curr = self.mini_fat[curr]
        return bytes(out[:exact_size])

    def validate_rb_tree(self, root_child_id: int) -> list[dict]:
        """Validate Red-Black BST properties and return entries in sorted order."""
        if root_child_id == NOSTREAM:
            return []
        root_node = self.entries[root_child_id]
        assert root_node is not None and root_node["color"] == 1, "RB-tree root must be Black."

        visited: set[int] = set()
        ordered: list[dict] = []

        def key_of(name: str) -> tuple[int, str]:
            return (len(name), name.upper())

        def dfs(nid: int, low: tuple[int, str] | None, high: tuple[int, str] | None) -> int:
            if nid == NOSTREAM:
                return 1  # Null leaves count as black height 1
            assert nid not in visited, "Cycle in directory sibling tree."
            visited.add(nid)
            node = self.entries[nid]
            assert node is not None
            k = key_of(node["name"])
            if low is not None:
                assert k > low, f"BST order violation: {node['name']} <= {low}"
            if high is not None:
                assert k < high, f"BST order violation: {node['name']} >= {high}"
            if node["color"] == 0:  # Red node cannot have Red children
                for cid in (node["left"], node["right"]):
                    if cid != NOSTREAM:
                        assert self.entries[cid]["color"] == 1, f"Red-Red violation at {node['name']}"

            bh_left = dfs(node["left"], low, k)
            ordered.append(node)
            bh_right = dfs(node["right"], k, high)
            assert bh_left == bh_right, f"Black-height mismatch at {node['name']}: {bh_left} != {bh_right}"
            return bh_left + (1 if node["color"] == 1 else 0)

        dfs(root_child_id, None, None)
        return ordered

    def list_streams(self) -> dict[str, bytes]:
        streams: dict[str, bytes] = {}
        root_children = self.validate_rb_tree(self.entries[0]["child"])
        for entry in root_children:
            if entry["type"] == 2:
                streams[entry["name"]] = self._extract_stream(entry)
            elif entry["type"] == 1:
                sub_children = self.validate_rb_tree(entry["child"])
                for sub in sub_children:
                    assert sub["type"] == 2
                    streams[f"{entry['name']}/{sub['name']}"] = self._extract_stream(sub)
        return streams

    def _extract_stream(self, entry: dict) -> bytes:
        if entry["size"] < self.mini_cutoff:
            return self._read_mini_chain(entry["start"], entry["size"])
        return self._read_chain(entry["start"], entry["size"])


# =============================================================================
# Independent [MS-OVBA] dir Stream Parser
# =============================================================================

def parse_dir_stream(dir_raw: bytes) -> dict:
    pos = 0
    n = len(dir_raw)

    def read_u16() -> int:
        nonlocal pos
        (v,) = struct.unpack_from("<H", dir_raw, pos)
        pos += 2
        return v

    def read_u32() -> int:
        nonlocal pos
        (v,) = struct.unpack_from("<I", dir_raw, pos)
        pos += 4
        return v

    def read_bytes(k: int) -> bytes:
        nonlocal pos
        b = dir_raw[pos : pos + k]
        assert len(b) == k, "Truncated dir stream."
        pos += k
        return b

    # PROJECTINFORMATION
    assert read_u16() == 0x0001 and read_u32() == 4
    syskind = read_u32()
    assert syskind in (1, 3)

    nxt = read_u16()
    if nxt == 0x004A:  # Optional PROJECTCOMPATVERSION
        assert read_u32() == 4
        read_u32()
        nxt = read_u16()

    assert nxt == 0x0002 and read_u32() == 4
    lcid = read_u32()
    assert read_u16() == 0x0014 and read_u32() == 4
    _lcid_inv = read_u32()
    assert read_u16() == 0x0003 and read_u32() == 2
    codepage = read_u16()
    assert read_u16() == 0x0004
    proj_name = read_bytes(read_u32()).decode("cp1252")
    assert read_u16() == 0x0005
    read_bytes(read_u32())
    assert read_u16() == 0x0040
    read_bytes(read_u32())
    assert read_u16() == 0x0006
    read_bytes(read_u32())
    assert read_u16() == 0x003D
    read_bytes(read_u32())
    assert read_u16() == 0x0007 and read_u32() == 4
    read_u32()
    assert read_u16() == 0x0008 and read_u32() == 4
    read_u32()
    assert read_u16() == 0x0009 and read_u32() == 4
    _ver_major, _ver_minor = read_u32(), read_u16()
    assert read_u16() == 0x000C
    read_bytes(read_u32())
    assert read_u16() == 0x003C
    read_bytes(read_u32())

    # PROJECTREFERENCES
    refs = []
    rec_id = read_u16()
    while rec_id == 0x0016:
        rname = read_bytes(read_u32()).decode("cp1252")
        assert read_u16() == 0x003E
        rname_u = read_bytes(read_u32()).decode("utf-16-le")
        assert rname == rname_u
        ref_kind = read_u16()
        assert ref_kind == 0x000D, f"Unexpected reference record 0x{ref_kind:04X}"
        rsize = read_u32()
        rpayload = read_bytes(rsize)
        (libid_len,) = struct.unpack_from("<I", rpayload, 0)
        assert rsize == 4 + libid_len + 4 + 2, f"Invalid REFERENCEREGISTERED size for {rname}"
        libid = rpayload[4 : 4 + libid_len].decode("cp1252")
        refs.append({"name": rname, "libid": libid})
        rec_id = read_u16()

    # PROJECTMODULES
    assert rec_id == 0x000F and read_u32() == 2
    mod_count = read_u16()
    assert read_u16() == 0x0013 and read_u32() == 2
    _proj_cookie = read_u16()

    modules = []
    for _ in range(mod_count):
        assert read_u16() == 0x0019
        mname = read_bytes(read_u32()).decode("cp1252")
        assert read_u16() == 0x0047
        mname_u = read_bytes(read_u32()).decode("utf-16-le")
        assert mname == mname_u
        assert read_u16() == 0x001A
        sname = read_bytes(read_u32()).decode("cp1252")
        assert read_u16() == 0x0032
        sname_u = read_bytes(read_u32()).decode("utf-16-le")
        assert sname == sname_u
        assert read_u16() == 0x001C
        read_bytes(read_u32())
        assert read_u16() == 0x0048
        read_bytes(read_u32())
        assert read_u16() == 0x0031 and read_u32() == 4
        text_offset = read_u32()
        assert read_u16() == 0x001E and read_u32() == 4
        read_u32()
        assert read_u16() == 0x002C and read_u32() == 2
        read_u16()
        mtype = read_u16()
        assert mtype in (0x0021, 0x0022) and read_u32() == 0
        assert read_u16() == 0x002B and read_u32() == 0
        modules.append({"name": mname, "stream": sname, "offset": text_offset, "type": mtype})

    assert read_u16() == 0x0010 and read_u32() == 0
    assert pos == n, f"Unexpected trailing bytes in dir stream: {n - pos}"

    return {
        "proj_name": proj_name,
        "lcid": lcid,
        "codepage": codepage,
        "refs": refs,
        "modules": modules,
    }


def expected_module_source(filename: str, is_class: bool) -> bytes:
    with open(os.path.join(VBA_DIR, filename), "rb") as f:
        raw = f.read().replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
    if is_class:
        lines = raw.split(b"\r\n")
        for i, line in enumerate(lines):
            if line.strip() == b"END":
                return b"\r\n".join(lines[i + 1 :])
    return raw


def verify_xlsm(xlsm_path: str) -> int:
    assert os.path.isfile(xlsm_path), f"Workbook not found: {xlsm_path}"

    with zipfile.ZipFile(xlsm_path, "r") as zf:
        bad = zf.testzip()
        assert bad is None, f"Corrupt ZIP entry: {bad}"
        names = set(zf.namelist())

        required = {
            "[Content_Types].xml",
            "_rels/.rels",
            "docProps/core.xml",
            "docProps/app.xml",
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
            "xl/styles.xml",
            "xl/worksheets/sheet1.xml",
            "xl/worksheets/_rels/sheet1.xml.rels",
            "xl/drawings/vmlDrawing1.vml",
            "xl/vbaProject.bin",
        }
        missing = required - names
        assert not missing, f"Missing required .xlsm parts: {missing}"

        # 1. Verify all XML/RELS/VML parts parse cleanly
        for part in names:
            if part.endswith((".xml", ".rels", ".vml")):
                ET.fromstring(zf.read(part))

        ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
        assert "application/vnd.ms-excel.sheet.macroEnabled.main+xml" in ct_xml
        assert "application/vnd.ms-office.vbaProject" in ct_xml

        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        assert 'codeName="ThisWorkbook"' in wb_xml
        assert 'name="DOCX to Markdown"' in wb_xml

        sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert 'codeName="Sheet1"' in sheet_xml
        assert 'sqref="C7"' in sheet_xml and 'sqref="C8"' in sheet_xml
        assert "&quot;Yes,No&quot;" in sheet_xml
        assert '<legacyDrawing r:id="rId1"/>' in sheet_xml

        vml_xml = zf.read("xl/drawings/vmlDrawing1.vml").decode("utf-8")
        expected_macros = [
            "BrowseSourceFolder",
            "BrowseOutputFolder",
            "ConvertSingleDocx",
            "ConvertBatchFolder",
            "ClearLog",
        ]
        for macro in expected_macros:
            assert f"<x:FmlaMacro>{macro}</x:FmlaMacro>" in vml_xml, f"Missing button binding for {macro}"

        vba_bin = zf.read("xl/vbaProject.bin")

    # 2. Verify MS-CFB v3 container + Red-Black trees
    cfb = CfbReader(vba_bin)
    streams = cfb.list_streams()

    assert streams["VBA/_VBA_PROJECT"] == b"\xCC\x61\xFF\xFF\x00\x00\x00"

    # 3. Verify MS-OVBA dir stream & all 4 core Excel TypeLib references
    dir_raw = ovba_decompress(streams["VBA/dir"])
    dir_info = parse_dir_stream(dir_raw)
    assert dir_info["proj_name"] == "VBAProject"

    expected_refs = [
        ("VBA", "{000204EF-0000-0000-C000-000000000046}"),
        ("Excel", "{00020813-0000-0000-C000-000000000046}"),
        ("stdole", "{00020430-0000-0000-C000-000000000046}"),
        ("Office", "{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}"),
    ]
    assert [r["name"] for r in dir_info["refs"]] == [n for n, _ in expected_refs], (
        f"Unexpected references: {dir_info['refs']}"
    )
    for ref_obj, (exp_name, exp_guid) in zip(dir_info["refs"], expected_refs):
        assert exp_guid in ref_obj["libid"], f"Missing GUID {exp_guid} in {exp_name} libid: {ref_obj['libid']}"

    mod_map = {m["name"]: m for m in dir_info["modules"]}
    expected_mod_names = [
        "ThisWorkbook",
        "Sheet1",
        "clsStringBuilder",
        "modZipAndFile",
        "modOoxmlMeta",
        "modDocxParser",
        "modDocxEntry",
    ]
    assert list(mod_map.keys()) == expected_mod_names, f"Unexpected modules: {list(mod_map.keys())}"

    # 4. Verify PROJECT and PROJECTwm streams
    project_txt = streams["PROJECT"].decode("cp1252")
    assert "Document=ThisWorkbook/&H00000000" in project_txt
    assert "Document=Sheet1/&H00000000" in project_txt
    assert "Class=clsStringBuilder" in project_txt
    for m in ("modZipAndFile", "modOoxmlMeta", "modDocxParser", "modDocxEntry"):
        assert f"Module={m}" in project_txt

    pwm = streams["PROJECTwm"]
    assert pwm.endswith(b"\x00\x00")
    for m in expected_mod_names:
        assert (m.encode("cp1252") + b"\x00" + m.encode("utf-16-le") + b"\x00\x00") in pwm

    # 5. Verify byte-for-byte round-trip decompression of all 5 VBA source files
    source_checks = [
        ("clsStringBuilder", "clsStringBuilder.cls", True, 0x0022),
        ("modZipAndFile", "modZipAndFile.bas", False, 0x0021),
        ("modOoxmlMeta", "modOoxmlMeta.bas", False, 0x0021),
        ("modDocxParser", "modDocxParser.bas", False, 0x0021),
        ("modDocxEntry", "modDocxEntry.bas", False, 0x0021),
    ]
    for mod_name, fname, is_cls, exp_type in source_checks:
        assert mod_map[mod_name]["type"] == exp_type
        assert mod_map[mod_name]["offset"] == 0
        raw_stream = streams[f"VBA/{mod_name}"]
        decompressed = ovba_decompress(raw_stream)
        expected = expected_module_source(fname, is_cls)
        assert decompressed == expected, f"Source mismatch after MS-OVBA round-trip for {mod_name}!"

    # Also verify document module stubs decompress cleanly
    for doc_mod in ("ThisWorkbook", "Sheet1"):
        doc_src = ovba_decompress(streams[f"VBA/{doc_mod}"]).decode("cp1252")
        assert f'Attribute VB_Name = "{doc_mod}"' in doc_src

    print(f"XLSM binary & OOXML verification PASSED for {xlsm_path}!")
    print(f"  - OLE2 (MS-CFB v3) container: {len(vba_bin):,} bytes, {len(streams)} streams, Red-Black BST valid")
    print(f"  - MS-OVBA dir stream: {len(dir_raw)} bytes decompressed, {len(dir_info['modules'])} modules, 0 trailing bytes")
    print(f"  - All 5 VBA source modules verified byte-for-byte after MS-OVBA LZ77 round-trip")
    print(f"  - Control Panel sheet, Yes/No validations, and 5 VML Form Control button macros verified")
    return 0


def main() -> int:
    path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_XLSM
    return verify_xlsm(path)


if __name__ == "__main__":
    sys.exit(main())
