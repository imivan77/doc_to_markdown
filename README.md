# Offline Excel VBA DOCX-to-Markdown Converter

A **100% offline** Windows Excel VBA tool that converts Microsoft Word `.docx` files into **GitHub Flavored Markdown (GFM)** with embedded image extraction — requiring **no internet access**, **no external binaries**, and **no Microsoft Word installation**.

## Features

- **100% Offline & Late-Bound**: Uses only built-in Windows COM components (`Shell.Application`, `MSXML2.DOMDocument.6.0` with external entities/DTDs disabled, `Scripting.FileSystemObject`, `Scripting.Dictionary`, and `ADODB.Stream`). Works on both **32-bit and 64-bit Windows Excel** with zero manual `Tools -> References` setup.
- **Single-File & Batch Folder Modes**:
  - Pick one or multiple `.docx` files directly, or run a batch folder conversion (with optional recursive subfolder traversal and optional output folder mirroring).
  - Automatically skips Microsoft Word lock files (`~$*.docx`) and reads files even while they are open in Word.
  - Logs every conversion result (`OK` / `FAILED`), image count, duration, and stats to the Excel Control Panel sheet.
- **Embedded Image Extraction**:
  - Extracts referenced DrawingML (`w:drawing`) and legacy VML (`w:pict`) images from `word/media/` into `<docname>_media/` alongside each `.md` file and emits relative Markdown image links (`![alt](<docname>_media/image1.png)`).
- **Rich GitHub Flavored Markdown (GFM) Support**:
  - Headings (`#` through `######`) from both standard styles (`Title`, `Heading 1`–`Heading 6`) and custom styles with `w:outlineLvl` / `w:basedOn` inheritance
  - Inline formatting with adjacent run coalescing and clean whitespace trimming: **bold**, *italic*, ***bold italic***, ~~strikethrough~~, `` `inline code` ``, `<sup>` superscript, `<sub>` subscript
  - Hyperlinks (`w:hyperlink`, internal `#anchor` links, `w:fldSimple`, and complex `HYPERLINK` fields)
  - Nested unordered (`- `) and ordered (`1. `) lists resolved from `word/numbering.xml` (including `lvlOverride` and per-level counter resets)
  - GFM pipe tables with column alignments (`:---`, `:---:`, `---:`), multi-paragraph cells (`<br>`), pipe escaping (`\|`), and `gridSpan` merges
  - Blockquotes (`> `), coalesced fenced code blocks (` ``` `), and horizontal rules (`---`)
  - Footnotes (`[^1]`) and endnotes (`[^e1]`) with definitions appended at the bottom (preserving hyperlinks inside notes)
  - Tracked changes awareness (`w:ins` kept, `w:del` ignored) and `mc:AlternateContent` deduplication
  - Clean **UTF-8 without BOM** output

---

## Quick Start

### Option 1: Use the Pre-Built `DocxToMarkdown.xlsm` (Fastest)

A ready-to-use **`DocxToMarkdown.xlsm`** is already built in the repository root with all 5 VBA modules and the styled **`DOCX to Markdown`** Control Panel sheet pre-assembled:
1. Copy `DocxToMarkdown.xlsm` to your Windows machine (no internet connection needed).
2. Open it in Microsoft Excel and click **Enable Content** if prompted.

### Option 2: Rebuild on Linux or macOS (100% Offline, Zero Dependencies)

Uses only Python 3's standard library (no Excel, LibreOffice, or pip packages required):

```bash
./build-workbook.sh
# Or specify a custom output path:
./build-workbook.sh /path/to/DocxToMarkdown.xlsm
```

### Option 3: Native Windows Excel Builder

1. Copy this folder to your Windows machine (no internet connection needed).
2. Double-click **`Build-Workbook.bat`** (or run `powershell -ExecutionPolicy Bypass -File scripts\Build-DocxToMarkdownWorkbook.ps1`).
3. Open the generated **`DocxToMarkdown.xlsm`** in Microsoft Excel and click **Enable Content** if prompted.

> **Note:** Automated module import on Windows requires Excel's Trust Center option *"Trust access to the VBA project object model"* (`File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings`). If your organization restricts this setting, use Option 1, Option 2, or Option 4 below.

### Option 4: Manual Import into Any Excel Workbook (~30 seconds)

1. Open Microsoft Excel, create a blank workbook, and save it as **`DocxToMarkdown.xlsm`** (*Excel Macro-Enabled Workbook*).
2. Press **`Alt + F11`** to open the VBA Editor.
3. Click **`File -> Import File...`** and import all 5 files from `src\vba\`:
   - `clsStringBuilder.cls`
   - `modZipAndFile.bas`
   - `modOoxmlMeta.bas`
   - `modDocxParser.bas`
   - `modDocxEntry.bas`
4. Close the VBA Editor, press **`Alt + F8`**, select **`SetupControlSheet`**, and click **Run**.
5. Save the workbook (`Ctrl + S`).

---

## Using the Control Panel

On the **`DOCX to Markdown`** worksheet:

| Setting / Button | Purpose |
| --- | --- |
| **Source Folder (Batch Mode)** | Root folder containing `.docx` files to convert in batch mode. |
| **Output Folder (Optional)** | Where to write `.md` files (and `<docname>_media\` folders). Leave blank to save each `.md` right next to its `.docx`. |
| **Include Subfolders** | `Yes` to recursively scan subfolders in batch mode (preserves relative subfolder structure when Output Folder is set). |
| **Extract Embedded Images** | `Yes` to copy embedded images to `<docname>_media\` and link them; `No` to emit alt-text placeholders only. |
| **Convert Single DOCX...** | Opens a file picker (supports multi-select) and converts chosen `.docx` files immediately. |
| **Run Batch Conversion** | Converts all `.docx` files under Source Folder, logging progress and per-file outcomes. |
| **Clear Log** | Clears the Conversion Log table. |

### Programmatic VBA Usage

You can also call the converter directly from your own Excel macros:

```vb
Dim stats As Object
Dim ok As Boolean

ok = modDocxEntry.ConvertDocxToMarkdown( _
    docxPath:="C:\Docs\report.docx", _
    outputMdPath:="C:\Docs\report.md", _
    extractImages:=True, _
    outStats:=stats)

If ok Then
    Debug.Print "Converted! Images: " & stats("ImagesExtracted")
Else
    Debug.Print "Failed: " & stats("Error")
End If
```

---

## Project Layout

```text
├── DocxToMarkdown.xlsm                        # Pre-built macro-enabled Excel workbook
├── build-workbook.sh                          # Linux/macOS offline builder script
├── Build-Workbook.bat                         # Double-click launcher for Windows
├── scripts/
│   ├── build_xlsm.py                          # Cross-platform pure-Python .xlsm compiler (stdlib only)
│   └── Build-DocxToMarkdownWorkbook.ps1       # Offline Windows Excel COM workbook builder
├── src/
│   └── vba/
│       ├── clsStringBuilder.cls               # O(n) string builder
│       ├── modZipAndFile.bas                  # Offline ZIP extraction & UTF-8 no-BOM I/O
│       ├── modOoxmlMeta.bas                   # .rels, styles, numbering & notes loaders
│       ├── modDocxParser.bas                  # OOXML -> GFM converter & media extractor
│       └── modDocxEntry.bas                   # Public API, Control Panel UI & batch runner
└── tests/
    ├── generate_fixtures.py                   # Generates 4 realistic .docx test fixtures
    ├── verify_vba.py                          # Static VBA syntax, encoding & offline auditor
    ├── verify_xlsm.py                         # Independent MS-CFB, MS-OVBA & OOXML .xlsm verifier
    ├── validate_ooxml_logic.py                # Reference parity validator & golden outputs
    ├── fixtures/                              # Sample .docx files for testing in Excel
    └── expected/                              # Expected golden .md outputs
```

---

## Limitations & Troubleshooting

- **Legacy `.doc` files**: Binary `.doc` (Word 97–2003) files are not ZIP/OOXML archives and will be logged as `FAILED`. Re-save them as `.docx` first.
- **Password-protected `.docx` files**: Encrypted `.docx` files are wrapped in OLE2 containers instead of ZIP archives and cannot be parsed offline without decrypting first.
- **Macros blocked ("Mark of the Web")**: If you downloaded/copied the `.xlsm` from another computer and Excel blocks macros, right-click `DocxToMarkdown.xlsm` -> **Properties** -> check **Unblock** -> **OK**.
- **Verify Offline**: Run `tests/fixtures/` through the macro while disconnected from the network and compare the generated `.md` files against `tests/expected/`.
