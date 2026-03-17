# Session State — JonsMarkitdownConverter
**Saved:** 2026-03-17  
**Purpose:** Pick up exactly where we left off.

---

## Project

- **Flask app:** `JonsMarkitdownConverter.py` (port 5050)
- **Venv:** `C:/Temp/Python/MARKITDOWN.NEW/.venv/`
  - Always use `.venv/Scripts/pip.exe` and `.venv/Scripts/python.exe` — never system Python
- **Auto-reload:** Flask runs `debug=True` → Werkzeug reloads on `.py` save; HTML changes immediate
- **Start server:** `start-server.bat`

---

## Packages in .venv (confirmed)

| Package | Version |
|---|---|
| Flask | 3.0.0 |
| markitdown | 0.1.5 |
| marker-pdf | latest |
| markdown | 3.10.2 |
| python-docx | 1.2.0 |
| htmldocx | 0.0.6 |
| pymupdf | 1.27.2 |
| pdfplumber | 0.11.9 |
| pillow | 10.4.0 |

**System Python:** `Markdown` and `python-docx` were uninstalled — system Python is clean.

---

## Converter Pipeline

| Converter key | What it does |
|---|---|
| `auto` | pdfplumber for PDFs (if available), else markitdown |
| `pdfplumber` | PDF → text + tables (pdfplumber) + images (PyMuPDF fitz) |
| `marker` | PDF → advanced ML/OCR (marker-pdf models) |
| `markitdown` | Generic MarkItDown (no reliable table support) |
| `md2docx` | .md → Word via `/api/download-docx` (markdown → HTML → docx) |
| `docx_tables` | .docx → markdown via python-docx (headings, tables, inline images as base64) |

---

## All Changes Made This Session

### `JonsMarkitdownConverter.py`

1. **Imports block** — added `PYMUPDF_AVAILABLE` (fitz, base64), `DOCX_TABLES_AVAILABLE` (DocxDocument, qn, _b64)
2. **`_HEADING_MAP`** — maps Word heading style names to `#` / `##` etc.
3. **`_postprocess_markdown(text)`** — regex post-processor applied to ALL converter output:
   - Converts `**Label: **` / `**Label:**` bold-as-heading lines → `## Label` proper headings
   - Ensures blank lines before each heading
   - Collapses 3+ consecutive blank lines to 2
4. **`_docx_paragraph_to_md(para)`** — converts a python-docx Paragraph to markdown (respects bold/italic runs, heading prefix)
   - **Fixed (2026-03-17):** Bold runs now preserve leading/trailing spaces *outside* `**...**` markers to avoid `**Label:**Value` (no space after `**`) rendering as closed bold. Now produces `**Label:** Value` correctly.
5. **`_docx_table_to_md(table)`** — converts a python-docx Table to a proper `| col | col |` markdown table
6. **`_docx_extract_inline_images(para, doc)`** — extracts inline images from a paragraph as base64 data URIs
7. **`extract_pdf_images_for_page(fitz_doc, page_num)`** — helper; extracts images per PDF page as base64 data URIs
8. **`extract_pdf_with_tables(pdf_path)`** — rewrote to use pdfplumber (text/tables) + fitz (images) together
9. **`extract_docx_with_tables(docx_path)`** — new function; walks Word XML body in order, outputs headings/paragraphs/images/tables as markdown
10. **`/api/convert` endpoint** — added `docx_tables` branch calling `extract_docx_with_tables()`
11. **`/api/convert` endpoint** — added `_postprocess_markdown()` call after ALL converters
12. **`/api/download-docx` endpoint** — removed `nl2br` from markdown extensions (fixed blocked text in Word output)

### `templates/index.html`

1. **Dropdown** — added `<option value="docx_tables">python-docx - Word tables & images (.docx only)</option>`
2. **Info panel `#infoDocxTables`** — clear description of what docx_tables does
3. **`converterFormats['docx_tables']`** = `['docx']`
4. **`converterHints['docx_tables']`** — upload area hint text
5. **`converterInfos['docx_tables']`** — shows/hides info panel on selection
6. **`converterSelect` change handler** — `docx_tables` sets button text to `"Extract Word Document"`, shows `#docxTablesNote`
7. **`#docxTablesNote`** — hidden hint div shown when docx_tables selected
8. **`downloadDocxBtn`** — changed from auto-download to `showSaveFilePicker` (Save As dialog, never auto-download)
9. **`md2docx` option** — added earlier in session (option, info panel, formats, hints, infos, button text, save-as flow)

### `requirements.txt`

Added `pymupdf` and `pdfplumber`.

---

## Known Issues / Notes

- **MarkText rendering:** Fixed by `_postprocess_markdown()` — Copilot AI exports use `**Bold: **` as fake headings with no blank lines; post-processor converts these to real `##` headings
- **Word tables via MarkItDown:** MarkItDown cannot reliably extract tables → use `docx_tables` converter instead
- **marker-pdf on Windows:** May not work reliably (PyTorch dependency); error shown in UI if unavailable
- **`showSaveFilePicker`:** Falls back to blob download if browser doesn't support the File System Access API

---

## Last Thing Done

Fixed `_docx_paragraph_to_md()` formatting bug where bold runs with trailing spaces were stripped, producing `**Label:**Value` (no space after `**`, breaks bold close). Now preserves leading/trailing spaces *outside* the `**...**` markers for proper markdown: `**Label:** Value`.

---

## What To Do Next (if any)

- **TEST:** Convert the `.docx` with the bold formatting issue (user mentioned "Decision on SQL Server Recovery Mode:Keagan") to verify the fix produces proper spacing
- **VERIFY:** Check that `_postprocess_markdown()` still converts `**Bold: **` headings correctly (should still work; post-processor runs after)
- **END-TO-END:** Test `docx_tables` with tables and images; verify `showSaveFilePicker` save dialog works
