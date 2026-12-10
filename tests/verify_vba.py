#!/usr/bin/env python3
"""
Static auditor for Excel VBA source modules in src/vba/.
Verifies:
  1. CRLF (\r\n) line endings and pure 7-bit ASCII encoding (VBE import safety).
  2. Attribute VB_Name headers, .cls headers, and Option Explicit.
  3. Balanced VBA block statements (Sub/Function/Property/If/For/Do/Select/With).
  4. 100% offline safety (zero HTTP/network COM objects or WinINet calls).
  5. 32/64-bit compatibility (zero Win32 Declare calls) & late-bound COM.
  6. Cross-module qualified calls resolve to existing Public procedures.
  7. No chained late-bound dict(a)(b) indexing patterns.
"""

import os
import re
import sys

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VBA_DIR = os.path.join(REPO_ROOT, "src", "vba")

FORBIDDEN_OFFLINE_PATTERNS = [
    r"\bXMLHTTP\b",
    r"\bServerXMLHTTP\b",
    r"\bWinHttp\b",
    r"\bInternetExplorer\b",
    r"\bURLDownloadToFile\b",
    r"\bWinInet\b",
    r"\bQueryTables\.Add\b",
]


def strip_vba_string_and_comment(line: str) -> str:
    """Remove string literals and trailing comments for syntax scanning."""
    out = []
    in_str = False
    i = 0
    while i < len(line):
        ch = line[i]
        if ch == '"':
            if in_str and i + 1 < len(line) and line[i + 1] == '"':
                i += 2
                continue
            in_str = not in_str
            out.append(" ")
        elif ch == "'" and not in_str:
            break
        elif not in_str:
            out.append(ch)
        i += 1
    return "".join(out)


def join_continuations(lines: list[str]) -> list[tuple[int, str]]:
    """Join VBA line-continuation (' _') lines while tracking starting line numbers."""
    joined = []
    buf = ""
    start_no = 1
    for idx, raw in enumerate(lines, start=1):
        code = strip_vba_string_and_comment(raw).rstrip()
        if not buf:
            start_no = idx
        if code.endswith(" _") or code == "_":
            buf += code[:-1] + " "
        else:
            buf += code
            joined.append((start_no, buf.strip()))
            buf = ""
    if buf:
        joined.append((start_no, buf.strip()))
    return joined


def audit_file(path: str, public_symbols: dict[str, set[str]]) -> list[str]:
    errors = []
    fname = os.path.basename(path)
    stem, ext = os.path.splitext(fname)

    with open(path, "rb") as f:
        raw_bytes = f.read()

    # 1. CRLF check
    bare_lf = re.findall(rb"(?<!\r)\n", raw_bytes)
    if bare_lf:
        errors.append(f"{fname}: contains {len(bare_lf)} non-CRLF line ending(s); Windows VBE requires CRLF.")

    # 2. Pure 7-bit ASCII check
    non_ascii = [(i, b) for i, b in enumerate(raw_bytes) if b > 127]
    if non_ascii:
        errors.append(f"{fname}: contains {len(non_ascii)} non-ASCII byte(s); use ChrW$() in VBA source.")

    text = raw_bytes.decode("ascii", errors="replace")
    lines = text.splitlines()

    # 3. Header & Option Explicit checks
    if f'Attribute VB_Name = "{stem}"' not in text:
        errors.append(f'{fname}: missing `Attribute VB_Name = "{stem}"` header.')
    if ext.lower() == ".cls" and not lines[0].startswith("VERSION 1.0 CLASS"):
        errors.append(f"{fname}: .cls file must start with `VERSION 1.0 CLASS`.")
    if not any(l.strip() == "Option Explicit" for l in lines):
        errors.append(f"{fname}: missing `Option Explicit`.")

    # 4. Offline safety check
    for pat in FORBIDDEN_OFFLINE_PATTERNS:
        if re.search(pat, text, re.IGNORECASE):
            errors.append(f"{fname}: forbidden network/online reference matching `{pat}`.")

    # Check raw http:// or https:// URLs outside OOXML schema namespaces
    for idx, raw in enumerate(lines, start=1):
        if re.search(r"https?://", raw, re.IGNORECASE):
            if (
                "schemas.openxmlformats.org" not in raw
                and "schemas.microsoft.com" not in raw
                and not raw.lstrip().startswith("'")
            ):
                errors.append(f"{fname}:{idx}: unexpected URL literal outside OOXML namespace.")

    # 5. 32/64-bit Win32 Declare check
    for idx, raw in enumerate(lines, start=1):
        code = strip_vba_string_and_comment(raw).strip()
        if re.match(r"^(Public\s+|Private\s+)?Declare\b", code, re.IGNORECASE):
            errors.append(f"{fname}:{idx}: Win32 Declare found; use pure COM for 32/64-bit safety.")

    # 6. Chained indexing check (excluding valid Method()(x) or Function() calls; specifically var("k")("k"))
    for idx, raw in enumerate(lines, start=1):
        code = strip_vba_string_and_comment(raw)
        if re.search(r"\b[A-Za-z_]\w*\s*\([^)]+\)\s*\([^)]+\)", code):
            errors.append(f"{fname}:{idx}: chained indexing pattern found (`{raw.strip()}`).")

    # 7. Balanced block checker & public symbol collector
    stack: list[tuple[str, int]] = []
    public_symbols[stem] = set()

    for line_no, stmt in join_continuations(lines):
        if not stmt:
            continue

        # Collect Public Sub/Function/Property symbols
        m_pub = re.match(
            r"^Public\s+(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)",
            stmt,
            re.IGNORECASE,
        )
        if m_pub:
            public_symbols[stem].add(m_pub.group(2))

        # Block openers/closers
        if re.match(r"^(Public\s+|Private\s+|Friend\s+)?(Static\s+)?Sub\s+", stmt, re.I):
            stack.append(("Sub", line_no))
        elif re.match(r"^End\s+Sub\b", stmt, re.I):
            pop_expect(stack, "Sub", fname, line_no, errors)
        elif re.match(r"^(Public\s+|Private\s+|Friend\s+)?(Static\s+)?Function\s+", stmt, re.I):
            stack.append(("Function", line_no))
        elif re.match(r"^End\s+Function\b", stmt, re.I):
            pop_expect(stack, "Function", fname, line_no, errors)
        elif re.match(r"^(Public\s+|Private\s+|Friend\s+)?Property\s+(Get|Let|Set)\s+", stmt, re.I):
            stack.append(("Property", line_no))
        elif re.match(r"^End\s+Property\b", stmt, re.I):
            pop_expect(stack, "Property", fname, line_no, errors)
        elif re.match(r"^If\b.*\bThen$", stmt, re.I):
            stack.append(("If", line_no))
        elif re.match(r"^End\s+If\b", stmt, re.I):
            pop_expect(stack, "If", fname, line_no, errors)
        elif re.match(r"^For\b", stmt, re.I):
            stack.append(("For", line_no))
        elif re.match(r"^Next\b", stmt, re.I):
            pop_expect(stack, "For", fname, line_no, errors)
        elif re.match(r"^Do\b", stmt, re.I):
            stack.append(("Do", line_no))
        elif re.match(r"^Loop\b", stmt, re.I):
            pop_expect(stack, "Do", fname, line_no, errors)
        elif re.match(r"^Select\s+Case\b", stmt, re.I):
            stack.append(("Select", line_no))
        elif re.match(r"^End\s+Select\b", stmt, re.I):
            pop_expect(stack, "Select", fname, line_no, errors)
        elif re.match(r"^With\b", stmt, re.I):
            stack.append(("With", line_no))
        elif re.match(r"^End\s+With\b", stmt, re.I):
            pop_expect(stack, "With", fname, line_no, errors)

    for block_kind, start_line in stack:
        errors.append(f"{fname}:{start_line}: unclosed `{block_kind}` block.")

    return errors


def pop_expect(stack: list[tuple[str, int]], expected: str, fname: str, line_no: int, errors: list[str]) -> None:
    if not stack:
        errors.append(f"{fname}:{line_no}: unexpected `End {expected}` with empty block stack.")
        return
    actual, opened_at = stack.pop()
    if actual != expected:
        errors.append(
            f"{fname}:{line_no}: mismatched block closer `End {expected}` (opened `{actual}` at line {opened_at})."
        )


def check_cross_module_calls(vba_files: list[str], public_symbols: dict[str, set[str]]) -> list[str]:
    errors = []
    mod_names = [m for m in public_symbols if m.startswith("mod")]
    pattern = re.compile(r"\b(" + "|".join(re.escape(m) for m in mod_names) + r")\.([A-Za-z_]\w*)\b")

    for path in vba_files:
        fname = os.path.basename(path)
        with open(path, "r", encoding="ascii") as f:
            for idx, raw in enumerate(f, start=1):
                code = strip_vba_string_and_comment(raw)
                for m in pattern.finditer(code):
                    mod_name, proc_name = m.group(1), m.group(2)
                    if proc_name not in public_symbols.get(mod_name, set()):
                        errors.append(
                            f"{fname}:{idx}: calls `{mod_name}.{proc_name}` which is not a Public procedure in `{mod_name}`."
                        )
    return errors


def main() -> int:
    vba_files = sorted(
        os.path.join(VBA_DIR, f)
        for f in os.listdir(VBA_DIR)
        if f.lower().endswith((".bas", ".cls"))
    )
    if not vba_files:
        print("ERROR: No VBA files found in src/vba/", file=sys.stderr)
        return 1

    all_errors: list[str] = []
    public_symbols: dict[str, set[str]] = {}

    for path in vba_files:
        all_errors.extend(audit_file(path, public_symbols))

    all_errors.extend(check_cross_module_calls(vba_files, public_symbols))

    if all_errors:
        print("VBA STATIC AUDIT FAILED:")
        for err in all_errors:
            print(f"  [FAIL] {err}")
        return 1

    print(f"VBA static audit PASSED ({len(vba_files)} modules verified):")
    for mod, syms in sorted(public_symbols.items()):
        print(f"  - {mod}: {len(syms)} public symbol(s) -> {', '.join(sorted(syms))}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
