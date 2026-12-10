#!/usr/bin/env python3
"""
Reference parity validator mirroring the exact OOXML resolution & GFM rendering
algorithm of modOoxmlMeta.bas + modDocxParser.bas.

Runs against tests/fixtures/*.docx, asserts all GFM feature requirements, verifies
image extraction and UTF-8 (no BOM) encoding, and writes golden reference .md
outputs into tests/expected/ for manual diff comparison with Windows Excel.
"""

import os
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile

TESTS_DIR = os.path.dirname(os.path.abspath(__file__))
FIXTURES_DIR = os.path.join(TESTS_DIR, "fixtures")
EXPECTED_DIR = os.path.join(TESTS_DIR, "expected")

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "v": "urn:schemas-microsoft-com:vml",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def qname(prefix: str, local: str) -> str:
    return f"{{{NS[prefix]}}}{local}"


def local_name(tag: str) -> str:
    return tag.split("}", 1)[1] if "}" in tag else tag


def get_attr(node: ET.Element | None, attr: str) -> str:
    if node is None:
        return ""
    if ":" in attr:
        p, loc = attr.split(":", 1)
        if p in NS:
            return node.attrib.get(qname(p, loc), "")
    return node.attrib.get(attr, "")


def read_toggle(parent: ET.Element | None, xpath: str) -> tuple[bool, bool]:
    if parent is None:
        return False, False
    node = parent.find(xpath, NS)
    if node is None:
        return False, False
    val = get_attr(node, "w:val").strip().lower()
    return True, val not in ("0", "false", "off")


def is_monospace_font(name: str) -> bool:
    low = name.strip().lower()
    if not low:
        return False
    tokens = (
        "mono", "courier", "consolas", "fira code", "cascadia",
        "menlo", "monaco", "inconsolata", "source code", "lucida console",
    )
    return any(t in low for t in tokens)


def parse_outline_level(val: str) -> int:
    val = val.strip()
    if val.isdigit():
        n = int(val)
        if 0 <= n <= 5:
            return n + 1
    return 0


def detect_heading_from_name(style_id: str, style_name: str) -> int:
    for raw in (style_id, style_name):
        s = raw.strip().lower()
        if s == "title":
            return 1
        if s.startswith("heading"):
            suffix = s[7:].strip()
            if len(suffix) == 1 and suffix.isdigit():
                lvl = int(suffix)
                if 1 <= lvl <= 6:
                    return lvl
    return 0


def encode_relative_url(rel_path: str) -> str:
    rel_path = rel_path.replace("\\", "/")
    repl = {" ": "%20", "%": "%25", "#": "%23", "?": "%3F", "(": "%28", ")": "%29", "[": "%5B", "]": "%5D"}
    return "".join(repl.get(ch, ch) for ch in rel_path)


def sanitize_filename(raw: str) -> str:
    cleaned = raw.strip()
    for ch in '\\/:*?"<>|':
        cleaned = cleaned.replace(ch, "_")
    cleaned = cleaned.rstrip(".")
    return cleaned or "document"


def load_xml(path: str) -> ET.Element | None:
    if not os.path.exists(path):
        return None
    return ET.parse(path).getroot()


def load_relationships(path: str) -> dict[str, dict[str, str]]:
    root = load_xml(path)
    if root is None:
        return {}
    rels = {}
    for node in root.findall(".//rel:Relationship", NS):
        rid = get_attr(node, "Id")
        if rid:
            rels[rid] = {
                "Target": get_attr(node, "Target"),
                "Type": get_attr(node, "Type"),
                "TargetMode": get_attr(node, "TargetMode"),
            }
    return rels


def load_styles(path: str) -> dict[str, dict]:
    root = load_xml(path)
    if root is None:
        return {}
    raw = {}
    for snode in root.findall(".//w:style", NS):
        sid = get_attr(snode, "w:styleId")
        if not sid:
            continue
        stype = get_attr(snode, "w:type").lower()
        sname = get_attr(snode.find("w:name", NS), "w:val")
        based_on = get_attr(snode.find("w:basedOn", NS), "w:val")
        ppr = snode.find("w:pPr", NS)
        rpr = snode.find("w:rPr", NS)

        hlvl = 0
        if ppr is not None:
            ol = ppr.find("w:outlineLvl", NS)
            if ol is not None:
                hlvl = parse_outline_level(get_attr(ol, "w:val"))
        if hlvl == 0:
            hlvl = detect_heading_from_name(sid, sname)

        comb = f"{sid} {sname}".lower()
        is_quote = any(k in comb for k in ("quote", "blocktext", "block text"))
        is_code = any(k in comb for k in ("code", "macrotext", "macro text", "verbatim", "preformatted", "htmlpre"))

        num_id = ""
        ilvl = -1
        if ppr is not None:
            nid = ppr.find("w:numPr/w:numId", NS)
            if nid is not None:
                num_id = get_attr(nid, "w:val")
            il = ppr.find("w:numPr/w:ilvl", NS)
            if il is not None and get_attr(il, "w:val").isdigit():
                ilvl = int(get_attr(il, "w:val"))

        has_b, is_b = read_toggle(rpr, "w:b")
        has_i, is_i = read_toggle(rpr, "w:i")
        has_s, is_s = read_toggle(rpr, "w:strike")
        if not has_s:
            has_s, is_s = read_toggle(rpr, "w:dstrike")

        has_mono, is_mono = False, False
        if rpr is not None:
            rfonts = rpr.find("w:rFonts", NS)
            if rfonts is not None:
                fname = get_attr(rfonts, "w:ascii") or get_attr(rfonts, "w:hAnsi") or get_attr(rfonts, "w:cs")
                if fname:
                    has_mono = True
                    is_mono = is_monospace_font(fname)
                    if is_mono and stype == "paragraph":
                        is_code = True

        raw[sid] = {
            "styleId": sid, "basedOn": based_on, "headingLevel": hlvl,
            "isQuote": is_quote, "isCode": is_code, "numId": num_id, "ilvl": ilvl,
            "hasBold": has_b, "bold": is_b, "hasItalic": has_i, "italic": is_i,
            "hasStrike": has_s, "strike": is_s, "hasMono": has_mono, "mono": is_mono,
        }

    resolved = {}
    for sid in raw:
        chain = []
        visited = set()
        curr = sid
        while curr and curr in raw and curr not in visited and len(chain) < 16:
            visited.add(curr)
            chain.append(raw[curr])
            curr = raw[curr]["basedOn"]
        merged = {
            "styleId": sid, "headingLevel": 0, "isQuote": False, "isCode": False,
            "numId": "", "ilvl": -1, "bold": False, "italic": False, "strike": False, "mono": False,
        }
        for item in reversed(chain):
            if item["headingLevel"] > 0:
                merged["headingLevel"] = item["headingLevel"]
            if item["isQuote"]:
                merged["isQuote"] = True
            if item["isCode"]:
                merged["isCode"] = True
            if item["numId"]:
                merged["numId"] = item["numId"]
            if item["ilvl"] >= 0:
                merged["ilvl"] = item["ilvl"]
            if item["hasBold"]:
                merged["bold"] = item["bold"]
            if item["hasItalic"]:
                merged["italic"] = item["italic"]
            if item["hasStrike"]:
                merged["strike"] = item["strike"]
            if item["hasMono"]:
                merged["mono"] = item["mono"]
        resolved[sid] = merged
    return resolved


def load_numbering(path: str) -> dict[str, dict[str, dict]]:
    root = load_xml(path)
    if root is None:
        return {}

    def parse_lvl(lvl_node: ET.Element) -> dict:
        nfmt = get_attr(lvl_node.find("w:numFmt", NS), "w:val").lower() or "decimal"
        st_s = get_attr(lvl_node.find("w:start", NS), "w:val")
        start = int(st_s) if st_s.isdigit() else 1
        ltxt = get_attr(lvl_node.find("w:lvlText", NS), "w:val")
        return {"numFmt": nfmt, "start": start, "lvlText": ltxt, "ordered": nfmt not in ("bullet", "none")}

    abstracts = {}
    for anode in root.findall(".//w:abstractNum", NS):
        aid = get_attr(anode, "w:abstractNumId")
        if aid:
            lvls = {}
            for lnode in anode.findall("w:lvl", NS):
                il = get_attr(lnode, "w:ilvl")
                if il:
                    lvls[il] = parse_lvl(lnode)
            abstracts[aid] = lvls

    nums = {}
    for nnode in root.findall(".//w:num", NS):
        nid = get_attr(nnode, "w:numId")
        aid = get_attr(nnode.find("w:abstractNumId", NS), "w:val")
        if nid and aid in abstracts:
            cloned = {k: dict(v) for k, v in abstracts[aid].items()}
            for ovr in nnode.findall("w:lvlOverride", NS):
                il = get_attr(ovr, "w:ilvl")
                lnode = ovr.find("w:lvl", NS)
                if lnode is not None:
                    cloned[il] = parse_lvl(lnode)
                st_ovr = ovr.find("w:startOverride", NS)
                if st_ovr is not None and il in cloned:
                    val = get_attr(st_ovr, "w:val")
                    if val.isdigit():
                        cloned[il]["start"] = int(val)
            nums[nid] = cloned
    return nums


def load_notes(path: str, xpath: str) -> dict[str, ET.Element]:
    root = load_xml(path)
    if root is None:
        return {}
    notes = {}
    for node in root.findall(xpath, NS):
        nid = get_attr(node, "w:id")
        ntype = get_attr(node, "w:type").lower()
        if nid and nid.lstrip("-").isdigit() and int(nid) > 0:
            if ntype not in ("separator", "continuationseparator", "continuationnotice"):
                notes[nid] = node
    return notes


def escape_md(s: str, in_table: bool) -> str:
    for ch in ("\\", "`", "*", "_", "[", "]"):
        s = s.replace(ch, "\\" + ch)
    if in_table:
        s = s.replace("|", "\\|")
    return s


def split_outer_spaces(s: str) -> tuple[str, str, str]:
    left = len(s) - len(s.lstrip(" "))
    if left == len(s):
        return s, "", ""
    right = len(s) - len(s.rstrip(" "))
    core = s[left:len(s) - right if right > 0 else len(s)]
    return s[:left], core, s[len(s) - right:] if right > 0 else ""


def extract_hyperlink_from_instr(instr: str) -> str:
    idx = instr.upper().find("HYPERLINK")
    if idx == -1:
        return ""
    rem = instr[idx + 9:].strip()
    is_local = "\\l " in rem.lower()
    m = re.search(r'"([^"]+)"', rem)
    if not m:
        return ""
    val = m.group(1)
    if is_local and not val.startswith("#"):
        val = "#" + val
    return val


def convert_docx_mirror(docx_path: str, out_md_path: str, extract_images: bool = True) -> tuple[str, dict]:
    tmp = tempfile.mkdtemp(prefix="docx2md_val_")
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            zf.extractall(tmp)

        doc_root = load_xml(os.path.join(tmp, "word", "document.xml"))
        assert doc_root is not None
        body = doc_root.find(".//w:body", NS)
        assert body is not None

        base = sanitize_filename(os.path.splitext(os.path.basename(out_md_path))[0])
        md_dir = os.path.dirname(out_md_path)

        ctx = {
            "extractDir": tmp,
            "mdDir": md_dir,
            "mediaFolderName": f"{base}_media",
            "extractImages": extract_images,
            "rels": load_relationships(os.path.join(tmp, "word", "_rels", "document.xml.rels")),
            "footnoteRels": load_relationships(os.path.join(tmp, "word", "_rels", "footnotes.xml.rels")),
            "endnoteRels": load_relationships(os.path.join(tmp, "word", "_rels", "endnotes.xml.rels")),
            "styles": load_styles(os.path.join(tmp, "word", "styles.xml")),
            "numbering": load_numbering(os.path.join(tmp, "word", "numbering.xml")),
            "footnotes": load_notes(os.path.join(tmp, "word", "footnotes.xml"), ".//w:footnote"),
            "endnotes": load_notes(os.path.join(tmp, "word", "endnotes.xml"), ".//w:endnote"),
            "usedFootnotes": [],
            "usedFootnoteMap": {},
            "usedEndnotes": [],
            "usedEndnoteMap": {},
            "copiedMedia": {},
            "listCounters": {},
            "imageCount": 0,
            "tableCount": 0,
            "headingCount": 0,
        }
        state = {"inCodeBlock": False, "prevBlockType": ""}
        out: list[str] = []

        def emit_sep(cur_type: str) -> None:
            prev = state["prevBlockType"]
            if not prev:
                return
            if cur_type == "list" and prev == "list":
                return
            out.append("\n")

        def close_code() -> None:
            if state["inCodeBlock"]:
                out.append("```\n")
                state["inCodeBlock"] = False
                state["prevBlockType"] = "code"

        def collect_plain(node: ET.Element, parts: list[str]) -> None:
            for ch in list(node):
                ln = local_name(ch.tag)
                if ln in ("pPr", "rPr", "del", "instrText", "Fallback"):
                    continue
                if ln == "t":
                    parts.append(ch.text or "")
                elif ln == "tab":
                    parts.append("    ")
                elif ln in ("br", "cr"):
                    parts.append("\n")
                elif ln == "AlternateContent":
                    c = ch.find("mc:Choice", NS)
                    if c is not None:
                        collect_plain(c, parts)
                else:
                    collect_plain(ch, parts)

        def materialize_img(rid: str, alt: str) -> str:
            if rid not in ctx["rels"]:
                return ""
            rel = ctx["rels"][rid]
            target = rel["Target"]
            tmode = rel["TargetMode"].lower()
            clean_alt = alt.replace("\r", " ").replace("\n", " ").replace("[", "\\[").replace("]", "\\]")
            if tmode == "external":
                return f"![{clean_alt}]({target})"
            if not ctx["extractImages"]:
                return f"![{clean_alt or 'image'}]()"

            norm = target.replace("\\", "/")
            if norm.startswith("/"):
                src = os.path.join(ctx["extractDir"], norm.lstrip("/"))
            elif norm.startswith("../"):
                src = os.path.join(ctx["extractDir"], norm[3:])
            else:
                src = os.path.join(ctx["extractDir"], "word", norm)

            if not os.path.exists(src):
                return ""

            if norm in ctx["copiedMedia"]:
                mfile = ctx["copiedMedia"][norm]
            else:
                mdir = os.path.join(ctx["mdDir"], ctx["mediaFolderName"])
                os.makedirs(mdir, exist_ok=True)
                mfile = os.path.basename(src)
                shutil.copy2(src, os.path.join(mdir, mfile))
                ctx["copiedMedia"][norm] = mfile
                ctx["imageCount"] += 1

            if not clean_alt:
                clean_alt = os.path.splitext(mfile)[0]
            rel_link = encode_relative_url(f"{ctx['mediaFolderName']}/{mfile}")
            return f"![{clean_alt}]({rel_link})"

        def resolve_run_fmt(rnode: ET.Element, pstyle: dict | None) -> dict:
            fmt = {"bold": False, "italic": False, "strike": False, "code": False, "sup": False, "sub": False}
            if pstyle:
                fmt["bold"] = pstyle["bold"]
                fmt["italic"] = pstyle["italic"]
                fmt["strike"] = pstyle["strike"]
                if pstyle["mono"]:
                    fmt["code"] = True
            rpr = rnode.find("w:rPr", NS)
            if rpr is None:
                return fmt
            rs = get_attr(rpr.find("w:rStyle", NS), "w:val")
            if rs in ctx["styles"]:
                cs = ctx["styles"][rs]
                if cs["bold"]:
                    fmt["bold"] = True
                if cs["italic"]:
                    fmt["italic"] = True
                if cs["strike"]:
                    fmt["strike"] = True
                if cs["isCode"] or cs["mono"]:
                    fmt["code"] = True
            hb, vb = read_toggle(rpr, "w:b")
            if hb:
                fmt["bold"] = vb
            hi, vi = read_toggle(rpr, "w:i")
            if hi:
                fmt["italic"] = vi
            hs, vs = read_toggle(rpr, "w:strike")
            if not hs:
                hs, vs = read_toggle(rpr, "w:dstrike")
            if hs:
                fmt["strike"] = vs
            rf = rpr.find("w:rFonts", NS)
            if rf is not None:
                fn = get_attr(rf, "w:ascii") or get_attr(rf, "w:hAnsi")
                if fn and is_monospace_font(fn):
                    fmt["code"] = True
            va = get_attr(rpr.find("w:vertAlign", NS), "w:val").lower()
            if va == "superscript":
                fmt["sup"] = True
            elif va == "subscript":
                fmt["sub"] = True
            return fmt

        def add_text_tok(tokens: list, text: str, fmt: dict) -> None:
            if not text:
                return
            text = text.replace("\u00a0", " ")
            if tokens and tokens[-1]["kind"] == "text":
                prev = tokens[-1]
                if all(prev[k] == fmt[k] for k in ("bold", "italic", "strike", "code", "sup", "sub")):
                    prev["text"] += text
                    return
            tokens.append({"kind": "text", "text": text, **fmt})

        def format_tokens(tokens: list, in_table: bool) -> str:
            res = []
            for tok in tokens:
                if tok["kind"] == "raw":
                    res.append(tok["text"])
                else:
                    raw = tok["text"]
                    if tok["code"]:
                        lead, core, trail = split_outer_spaces(raw)
                        if not core:
                            res.append(raw)
                        else:
                            if in_table:
                                core = core.replace("|", "\\|")
                            if "`" in core:
                                if core.startswith("`") or core.endswith("`"):
                                    core = f" {core} "
                                res.append(f"{lead}``{core}``{trail}")
                            else:
                                res.append(f"{lead}`{core}`{trail}")
                    else:
                        styled = any(tok[k] for k in ("bold", "italic", "strike", "sup", "sub"))
                        if not styled:
                            res.append(escape_md(raw, in_table))
                        else:
                            lead, core, trail = split_outer_spaces(raw)
                            if not core:
                                res.append(raw)
                            else:
                                esc = escape_md(core, in_table)
                                if tok["sub"]:
                                    esc = f"<sub>{esc}</sub>"
                                if tok["sup"]:
                                    esc = f"<sup>{esc}</sup>"
                                if tok["strike"]:
                                    esc = f"~~{esc}~~"
                                if tok["bold"] and tok["italic"]:
                                    esc = f"***{esc}***"
                                elif tok["bold"]:
                                    esc = f"**{esc}**"
                                elif tok["italic"]:
                                    esc = f"*{esc}*"
                                res.append(f"{lead}{esc}{trail}")
            return "".join(res)

        def register_note(ref_node: ET.Element, is_endnote: bool) -> str:
            nid = get_attr(ref_node, "w:id")
            notes = ctx["endnotes"] if is_endnote else ctx["footnotes"]
            ulist = ctx["usedEndnotes"] if is_endnote else ctx["usedFootnotes"]
            umap = ctx["usedEndnoteMap"] if is_endnote else ctx["usedFootnoteMap"]
            if not nid or nid not in notes:
                return ""
            if nid in umap:
                lbl = umap[nid]
            else:
                ulist.append(nid)
                lbl = f"e{len(ulist)}" if is_endnote else str(len(ulist))
                umap[nid] = lbl
            return f"[^{lbl}]"

        def render_inline(pnode: ET.Element, pstyle: dict | None, in_table: bool) -> str:
            tokens: list = []
            fld = {"phase": 0, "instr": "", "display": []}

            def active() -> list:
                return fld["display"] if fld["phase"] == 2 else tokens

            def walk(parent: ET.Element) -> None:
                for ch in list(parent):
                    ln = local_name(ch.tag)
                    if ln in ("pPr", "rPr", "del", "bookmarkStart", "bookmarkEnd", "proofErr", "Fallback"):
                        continue
                    elif ln == "r":
                        fmt = resolve_run_fmt(ch, pstyle)
                        for rch in list(ch):
                            rln = local_name(rch.tag)
                            if rln in ("rPr", "delText", "delInstrText"):
                                continue
                            elif rln == "fldChar":
                                ftype = get_attr(rch, "w:fldCharType").lower()
                                if ftype == "begin":
                                    fld["phase"], fld["instr"], fld["display"] = 1, "", []
                                elif ftype == "separate" and fld["phase"] == 1:
                                    fld["phase"] = 2
                                elif ftype == "end":
                                    if fld["phase"] == 2:
                                        url = extract_hyperlink_from_instr(fld["instr"])
                                        disp = format_tokens(fld["display"], in_table)
                                        if url and disp.strip():
                                            tokens.append({"kind": "raw", "text": f"[{disp.strip()}]({url})"})
                                        else:
                                            tokens.extend(fld["display"])
                                    fld["phase"], fld["instr"], fld["display"] = 0, "", []
                            elif rln == "instrText":
                                if fld["phase"] == 1:
                                    fld["instr"] += rch.text or ""
                            elif rln == "t":
                                if fld["phase"] != 1:
                                    add_text_tok(active(), rch.text or "", fmt)
                            elif rln == "tab":
                                if fld["phase"] != 1:
                                    add_text_tok(active(), " ", fmt)
                            elif rln in ("br", "cr"):
                                if fld["phase"] != 1:
                                    active().append({"kind": "raw", "text": "<br>" if in_table else "  \n"})
                            elif rln == "drawing":
                                if fld["phase"] != 1:
                                    blip = rch.find(".//a:blip", NS)
                                    if blip is not None:
                                        rid = get_attr(blip, "r:embed") or get_attr(blip, "r:link")
                                        dp = rch.find(".//wp:docPr", NS)
                                        alt = (get_attr(dp, "descr") or get_attr(dp, "title") or get_attr(dp, "name")).strip()
                                        md = materialize_img(rid, alt)
                                        if md:
                                            active().append({"kind": "raw", "text": md})
                            elif rln == "footnoteReference":
                                ref = register_note(rch, False)
                                if ref:
                                    active().append({"kind": "raw", "text": ref})
                            elif rln == "endnoteReference":
                                ref = register_note(rch, True)
                                if ref:
                                    active().append({"kind": "raw", "text": ref})
                    elif ln == "hyperlink":
                        rid = get_attr(ch, "r:id")
                        anchor = get_attr(ch, "w:anchor")
                        url = ctx["rels"][rid]["Target"] if rid in ctx["rels"] else (f"#{anchor}" if anchor else "")
                        sub_md = render_inline(ch, pstyle, in_table).strip()
                        if sub_md:
                            active().append({"kind": "raw", "text": f"[{sub_md}]({url})" if url else sub_md})
                    elif ln == "fldSimple":
                        url = extract_hyperlink_from_instr(get_attr(ch, "w:instr"))
                        sub_md = render_inline(ch, pstyle, in_table).strip()
                        if sub_md:
                            active().append({"kind": "raw", "text": f"[{sub_md}]({url})" if url else sub_md})
                    elif ln in ("ins", "smartTag"):
                        walk(ch)
                    elif ln == "sdt":
                        sc = ch.find("w:sdtContent", NS)
                        if sc is not None:
                            walk(sc)
                    elif ln == "AlternateContent":
                        c = ch.find("mc:Choice", NS)
                        if c is not None:
                            walk(c)

            walk(pnode)
            return format_tokens(tokens, in_table)

        def build_list_prefix(num_id: str, ilvl: int) -> str:
            ilvl = max(0, ilvl)
            indent = " " * (ilvl * 4)
            is_ord = False
            start = 1
            if num_id in ctx["numbering"] and str(ilvl) in ctx["numbering"][num_id]:
                lvl = ctx["numbering"][num_id][str(ilvl)]
                is_ord = lvl["ordered"]
                start = lvl["start"]
            if not is_ord:
                return f"{indent}- "
            key = f"{num_id}:{ilvl}"
            nxt = ctx["listCounters"].get(key, start - 1) + 1
            ctx["listCounters"][key] = nxt
            for d in range(ilvl + 1, 10):
                ctx["listCounters"].pop(f"{num_id}:{d}", None)
            return f"{indent}{nxt}. "

        def process_para(pnode: ET.Element) -> None:
            ppr = pnode.find("w:pPr", NS)
            sid = get_attr(ppr.find("w:pStyle", NS), "w:val") if ppr is not None else ""
            sinfo = ctx["styles"].get(sid)

            hlvl = 0
            if ppr is not None:
                ol = ppr.find("w:outlineLvl", NS)
                if ol is not None:
                    hlvl = parse_outline_level(get_attr(ol, "w:val"))
            if hlvl == 0 and sinfo:
                hlvl = sinfo["headingLevel"]
            if hlvl == 0 and sid:
                hlvl = detect_heading_from_name(sid, "")

            is_quote = bool(sinfo["isQuote"]) if sinfo else False
            is_code = bool(sinfo["isCode"]) if sinfo else False

            num_id = ""
            ilvl = 0
            if ppr is not None:
                nid = ppr.find("w:numPr/w:numId", NS)
                if nid is not None:
                    num_id = get_attr(nid, "w:val")
                il = ppr.find("w:numPr/w:ilvl", NS)
                if il is not None and get_attr(il, "w:val").isdigit():
                    ilvl = int(get_attr(il, "w:val"))
            if not num_id and sinfo:
                num_id = sinfo["numId"]
                if sinfo["ilvl"] >= 0:
                    ilvl = sinfo["ilvl"]
            if num_id == "0":
                num_id = ""

            if is_code and hlvl == 0 and not num_id:
                parts: list[str] = []
                collect_plain(pnode, parts)
                if not state["inCodeBlock"]:
                    emit_sep("code")
                    out.append("```\n")
                    state["inCodeBlock"] = True
                out.append("".join(parts) + "\n")
                state["prevBlockType"] = "code"
                return

            close_code()

            bdr = ppr.find("w:pBdr/w:bottom", NS) if ppr is not None else None
            bdr_val = get_attr(bdr, "w:val").lower() if bdr is not None else ""
            is_hr = bool(bdr_val and bdr_val not in ("none", "nil"))

            inline = render_inline(pnode, sinfo, False)
            if not inline.strip():
                if is_hr:
                    emit_sep("hr")
                    out.append("---\n")
                    state["prevBlockType"] = "hr"
                return

            if 1 <= hlvl <= 6:
                emit_sep("heading")
                out.append(f"{'#' * hlvl} {inline.replace(chr(10), ' ').strip()}\n")
                ctx["headingCount"] += 1
                state["prevBlockType"] = "heading"
            elif num_id:
                emit_sep("list")
                pref = build_list_prefix(num_id, ilvl)
                lines = inline.strip().split("\n")
                out.append(f"{pref}{lines[0]}\n")
                for ln in lines[1:]:
                    out.append(f"{' ' * len(pref)}{ln}\n")
                state["prevBlockType"] = "list"
            elif is_quote:
                emit_sep("quote")
                for ln in inline.strip().split("\n"):
                    out.append(f"> {ln}\n")
                state["prevBlockType"] = "quote"
            else:
                emit_sep("paragraph")
                out.append(f"{inline.strip()}\n")
                state["prevBlockType"] = "paragraph"

        def process_table(tnode: ET.Element) -> None:
            tr_nodes = [ch for ch in list(tnode) if local_name(ch.tag) == "tr"]
            if not tr_nodes:
                return
            rows = []
            aligns: dict[int, str] = {}
            max_cols = 0
            for tr in tr_nodes:
                rcells = []
                cidx = 0
                for tc in list(tr):
                    if local_name(tc.tag) != "tc":
                        continue
                    gs_n = tc.find("w:tcPr/w:gridSpan", NS)
                    gs = int(get_attr(gs_n, "w:val")) if gs_n is not None and get_attr(gs_n, "w:val").isdigit() else 1
                    if cidx not in aligns:
                        jc = get_attr(tc.find("w:p/w:pPr/w:jc", NS), "w:val").lower()
                        if jc in ("center", "right", "end", "left", "start"):
                            aligns[cidx] = "right" if jc in ("right", "end") else ("left" if jc in ("left", "start") else "center")
                    cparts = []
                    for pch in list(tc):
                        if local_name(pch.tag) == "p":
                            ppr = pch.find("w:pPr", NS)
                            sid = get_attr(ppr.find("w:pStyle", NS), "w:val") if ppr is not None else ""
                            ptxt = render_inline(pch, ctx["styles"].get(sid), True).strip().replace("\n", "<br>")
                            if ptxt:
                                cparts.append(ptxt)
                    rcells.append("<br>".join(cparts))
                    cidx += 1
                    for _ in range(1, gs):
                        rcells.append("")
                        cidx += 1
                max_cols = max(max_cols, len(rcells))
                rows.append(rcells)
            if max_cols == 0:
                return
            emit_sep("table")
            hdr = [rows[0][i] if i < len(rows[0]) else "" for i in range(max_cols)]
            out.append("| " + " | ".join(hdr) + " |\n")
            sep_map = {"center": ":---:", "right": "---:", "left": ":---", "": "---"}
            seps = [sep_map[aligns.get(i, "")] for i in range(max_cols)]
            out.append("| " + " | ".join(seps) + " |\n")
            for row in rows[1:]:
                cells = [row[i] if i < len(row) else "" for i in range(max_cols)]
                out.append("| " + " | ".join(cells) + " |\n")
            ctx["tableCount"] += 1
            state["prevBlockType"] = "table"

        def walk_blocks(container: ET.Element) -> None:
            for ch in list(container):
                ln = local_name(ch.tag)
                if ln == "p":
                    process_para(ch)
                elif ln == "tbl":
                    close_code()
                    process_table(ch)
                elif ln == "sdt":
                    sc = ch.find("w:sdtContent", NS)
                    if sc is not None:
                        walk_blocks(sc)

        walk_blocks(body)
        close_code()

        # Append footnotes & endnotes
        saved_rels = ctx["rels"]
        for is_end, ulist, umap, ndict, nrels in (
            (False, ctx["usedFootnotes"], ctx["usedFootnoteMap"], ctx["footnotes"], ctx["footnoteRels"]),
            (True, ctx["usedEndnotes"], ctx["usedEndnoteMap"], ctx["endnotes"], ctx["endnoteRels"]),
        ):
            if ulist:
                if nrels:
                    ctx["rels"] = nrels
                for nid in ulist:
                    lbl = umap[nid]
                    nnode = ndict[nid]
                    nparts = []
                    for pn in nnode.findall("w:p", NS):
                        pt = render_inline(pn, None, False).strip().replace("\n", " ")
                        if pt:
                            nparts.append(pt)
                    if nparts:
                        emit_sep("note")
                        out.append(f"[^{lbl}]: " + "\n    ".join(nparts) + "\n")
                        state["prevBlockType"] = "note"
                ctx["rels"] = saved_rels

        md = "".join(out).replace("\r\n", "\n")
        while "\n\n\n" in md:
            md = md.replace("\n\n\n", "\n\n")
        md = md.strip("\n")
        if md:
            md += "\n"

        os.makedirs(md_dir, exist_ok=True)
        with open(out_md_path, "wb") as f:
            f.write(md.encode("utf-8"))

        return md, {
            "ImagesExtracted": ctx["imageCount"],
            "TablesConverted": ctx["tableCount"],
            "HeadingsFound": ctx["headingCount"],
            "FootnotesUsed": len(ctx["usedFootnotes"]) + len(ctx["usedEndnotes"]),
        }
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def run_validation() -> int:
    if os.path.exists(EXPECTED_DIR):
        shutil.rmtree(EXPECTED_DIR)
    os.makedirs(EXPECTED_DIR, exist_ok=True)

    # 1. Formatting & Headings
    md1, st1 = convert_docx_mirror(
        os.path.join(FIXTURES_DIR, "01_formatting_and_headings.docx"),
        os.path.join(EXPECTED_DIR, "01_formatting_and_headings.md"),
    )
    assert "# Formatting & Headings Demo\n" in md1, md1
    assert "## Inherited Heading Two\n" in md1, md1
    assert "### Outline Level Three\n" in md1, md1
    assert "**bold merged** and *italic*, plus ***bold italic***, ~~removed~~, and `run_macro()`." in md1, md1
    assert "Water is H<sub>2</sub>O and E=mc<sup>2</sup> with **character style**." in md1, md1
    assert "Line one  \nLine two with escaped \\*stars\\* and \\_underscores\\_." in md1, md1
    assert "\n---\n" in md1, md1
    assert st1["HeadingsFound"] == 3, st1

    # 2. Lists & Hyperlinks
    md2, st2 = convert_docx_mirror(
        os.path.join(FIXTURES_DIR, "02_lists_and_links.docx"),
        os.path.join(EXPECTED_DIR, "02_lists_and_links.md"),
    )
    assert "- Top bullet A\n    1. Nested ordered 1\n        - Deep bullet leaf\n    2. Nested ordered 2\n- Top bullet B\n" in md2, md2
    assert "1. First step\n2. Second step\n" in md2, md2
    assert "[Offline Guide](https://example.com/offline-guide)" in md2, md2
    assert "[Summary](#summary)" in md2, md2
    assert "[Legacy Link](https://example.org/legacy)" in md2, md2

    # 3. Tables, Quotes & Code
    md3, st3 = convert_docx_mirror(
        os.path.join(FIXTURES_DIR, "03_tables_quotes_code.docx"),
        os.path.join(EXPECTED_DIR, "03_tables_quotes_code.md"),
    )
    assert "| **Item** | **Status** | **Count** |\n| :--- | :---: | ---: |" in md3, md3
    assert "| Alpha \\| Beta | Line 1<br>Line 2 | 42 |" in md3, md3
    assert "| Merged Span |  | 99 |" in md3, md3
    assert "> Offline conversion keeps sensitive documents private." in md3, md3
    assert "```\nSub Demo()\n    MsgBox \"Offline *ready*\"\nEnd Sub\n```" in md3, md3
    assert "Inside a Word content control." in md3, md3
    assert st3["TablesConverted"] == 1, st3

    # 4. Images, Footnotes, Tracked Changes, AlternateContent & Unicode
    md4_path = os.path.join(EXPECTED_DIR, "04_images_footnotes_unicode.md")
    md4, st4 = convert_docx_mirror(
        os.path.join(FIXTURES_DIR, "04_images_footnotes_unicode.docx"),
        md4_path,
    )
    assert "Claim with footnote[^1] and endnote[^e1]." in md4, md4
    assert "![Architecture diagram](04_images_footnotes_unicode_media/sample.png)" in md4, md4
    assert "accepted text" in md4 and "deleted text" not in md4, md4
    assert "primary choice" in md4 and "duplicate fallback" not in md4, md4
    assert "UTF-8 check: Café — 日本語 & 中文." in md4, md4
    assert "[^1]: Footnote details with [OOXML spec](https://example.com/spec)." in md4, md4
    assert "[^e1]: Final endnote remark." in md4, md4
    assert st4["ImagesExtracted"] == 1 and st4["FootnotesUsed"] == 2, st4

    # Verify extracted PNG exists and has valid PNG magic bytes
    extracted_png = os.path.join(EXPECTED_DIR, "04_images_footnotes_unicode_media", "sample.png")
    assert os.path.isfile(extracted_png), "Extracted PNG missing!"
    with open(extracted_png, "rb") as f:
        assert f.read(8) == b"\x89PNG\r\n\x1a\n", "Extracted PNG header corrupt!"

    # Verify UTF-8 WITHOUT BOM on generated .md
    with open(md4_path, "rb") as f:
        raw = f.read()
        assert not raw.startswith(b"\xef\xbb\xbf"), "Output .md must not have UTF-8 BOM!"

    print("OOXML parity validation PASSED for all 4 fixtures!")
    print(f"Golden expected outputs written to: {EXPECTED_DIR}")
    return 0


if __name__ == "__main__":
    sys.exit(run_validation())
