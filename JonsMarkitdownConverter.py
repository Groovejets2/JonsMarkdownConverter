"""
Jon's Local Markdown Converter
A local web server for converting Office documents to Markdown using markitdown or marker
"""

from flask import Flask, render_template, request, jsonify, send_file
from markitdown import MarkItDown
import os
import tempfile
from pathlib import Path
import traceback
from datetime import datetime
import io

# MD to DOCX conversion
try:
    import markdown
    from docx import Document
    from htmldocx import HtmlToDocx
    DOCX_EXPORT_AVAILABLE = True
except ImportError as e:
    DOCX_EXPORT_AVAILABLE = False
    print(f"⚠ MD→DOCX export not available: {e}")

# NEW: Marker imports with proper error handling
MARKER_MODELS = None
MARKER_ERROR = None
try:
    from marker.convert import convert_single_pdf
    from marker.models import load_all_models
    print("Loading Marker models (this may take a minute)...")
    MARKER_MODELS = load_all_models()
    print("✓ Marker models loaded successfully")
except Exception as e:
    MARKER_ERROR = str(e)
    print(f"⚠ Marker not available: {e}")

# PDF table extraction using pdfplumber (better than markitdown for tables)
try:
    import pdfplumber
    PDFPLUMBER_AVAILABLE = True
except ImportError:
    PDFPLUMBER_AVAILABLE = False
    print("⚠ pdfplumber not installed - install with: pip install pdfplumber")

# PDF image extraction using PyMuPDF
try:
    import fitz  # PyMuPDF
    import base64
    PYMUPDF_AVAILABLE = True
except ImportError:
    PYMUPDF_AVAILABLE = False
    print("⚠ PyMuPDF not installed - install with: pip install pymupdf")

# Word document (docx) extraction with tables and images using python-docx
try:
    from docx import Document as DocxDocument
    from docx.oxml.ns import qn
    import base64 as _b64
    DOCX_TABLES_AVAILABLE = True
except ImportError:
    DOCX_TABLES_AVAILABLE = False
    print("⚠ python-docx not installed - install with: pip install python-docx")

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max file size
app.config['UPLOAD_FOLDER'] = tempfile.gettempdir()

# Initialize MarkItDown
md = MarkItDown()

# Supported file extensions
SUPPORTED_FORMATS = {
    'md': 'Markdown (convert to .docx)',
    'docx': 'Word Document',
    'xlsx': 'Excel Spreadsheet',
    'pptx': 'PowerPoint Presentation',
    'pdf': 'PDF Document',
    'html': 'HTML',
    'txt': 'Plain Text',
    'rtf': 'Rich Text Format',
    'jpg': 'JPEG Image',
    'jpeg': 'JPEG Image',
    'png': 'PNG Image',
    'gif': 'GIF Image',
    'bmp': 'Bitmap Image',
    'tiff': 'TIFF Image',
    'webp': 'WebP Image'
}


def extract_pdf_images_for_page(fitz_doc, page_num_0based):
    """
    Extract images from a single PDF page using PyMuPDF.
    Returns a list of markdown image strings (base64 data URIs).
    page_num_0based is 0-indexed.
    """
    image_strings = []
    if not PYMUPDF_AVAILABLE:
        return image_strings

    page = fitz_doc[page_num_0based]
    image_list = page.get_images(full=True)

    for img_index, img_info in enumerate(image_list, 1):
        xref = img_info[0]
        try:
            base_image = fitz_doc.extract_image(xref)
            image_bytes = base_image["image"]
            image_ext = base_image["ext"]  # e.g. "png", "jpeg"
            if image_ext == "jpx":
                image_ext = "jpeg"
            b64 = base64.b64encode(image_bytes).decode("utf-8")
            mime = f"image/{image_ext}"
            image_strings.append(
                f"![Image {img_index} (page {page_num_0based + 1})](data:{mime};base64,{b64})"
            )
        except Exception:
            pass  # Skip unreadable images silently

    return image_strings


def extract_pdf_with_tables(pdf_path):
    """
    Extract PDF content including tables and images.
    Uses pdfplumber for text/tables, PyMuPDF for embedded images.
    """
    if not PDFPLUMBER_AVAILABLE:
        # Fallback to basic markitdown
        result = md.convert(pdf_path, keep_formatting=True)
        return result.text_content

    # Open with PyMuPDF in parallel for image extraction
    fitz_doc = None
    if PYMUPDF_AVAILABLE:
        try:
            fitz_doc = fitz.open(pdf_path)
        except Exception:
            fitz_doc = None

    markdown_output = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, 1):
            markdown_output.append(f"\n## Page {page_num}\n")

            # --- Images (via PyMuPDF) ---
            if fitz_doc is not None:
                images = extract_pdf_images_for_page(fitz_doc, page_num - 1)
                for img_md in images:
                    markdown_output.append(img_md)
                    markdown_output.append("\n")

            # --- Tables (via pdfplumber) ---
            tables = page.extract_tables()
            if tables:
                for table_num, table in enumerate(tables, 1):
                    markdown_output.append(f"\n### Table {table_num}\n")
                    if table and len(table) > 0:
                        headers = table[0]
                        markdown_output.append("| " + " | ".join(str(cell or "") for cell in headers) + " |")
                        markdown_output.append("| " + " | ".join("---" for _ in headers) + " |")
                        for row in table[1:]:
                            markdown_output.append("| " + " | ".join(str(cell or "") for cell in row) + " |")
                    markdown_output.append("\n")

            # --- Text ---
            text = page.extract_text()
            if text:
                markdown_output.append(text)
                markdown_output.append("\n")

    if fitz_doc is not None:
        fitz_doc.close()

    return "\n".join(markdown_output)


# Heading style name prefixes → markdown level
_HEADING_MAP = {
    'heading 1': '#', 'heading 2': '##', 'heading 3': '###',
    'heading 4': '####', 'heading 5': '#####', 'heading 6': '######',
    'title': '#', 'subtitle': '##',
}

import re as _re

def _postprocess_markdown(text):
    """
    Fix common markdown formatting issues from AI/Copilot exported documents:
    - Standalone lines: **Label:** or **Label: ** → ## Label heading
    - Inside list items: **Label: **rest → **Label:** rest (fix trailing space in bold)
    - Ensure blank lines between paragraphs/sections
    """
    lines = text.splitlines()
    result = []
    for line in lines:
        stripped = line.strip()

        # Check if it's a list item line (bullet or numbered, any indent level)
        list_match = _re.match(r'^(\s*(?:[-*+]|\d+\.)\s+)(.*)', line)
        if list_match:
            list_prefix = list_match.group(1)
            rest = list_match.group(2)
            # Fix **Label: **rest → **Label:** rest (trailing space before closing **)
            rest = _re.sub(r'\*\*(.+?)\s+\*\*', lambda m: f'**{m.group(1).rstrip()}**', rest)
            result.append(f'{list_prefix}{rest}')
            continue

        # Standalone line: **Some heading text:** or **Some heading text: **
        m = _re.match(r'^\*\*(.+?):\s*\*\*(.*)$', stripped)
        if m:
            heading = m.group(1).strip()
            remainder = m.group(2).strip()
            if result and result[-1] != '':
                result.append('')
            result.append(f'## {heading}')
            if remainder:
                result.append('')
                result.append(remainder)
        else:
            result.append(line)
    # Collapse 3+ consecutive blank lines to 2
    collapsed = []
    blank_count = 0
    for line in result:
        if line == '':
            blank_count += 1
            if blank_count <= 2:
                collapsed.append(line)
        else:
            blank_count = 0
            collapsed.append(line)
    return '\n'.join(collapsed)


def _docx_get_list_info(para):
    """
    Returns (is_list, level, is_ordered) for a paragraph.
    Reads <w:numPr> from the paragraph XML to detect Word list items.
    level is 0-based (0 = top level, 1 = first sub-level, etc.)
    is_ordered: True for numbered lists, False for bullet lists.
    """
    pPr = para._p.find(qn('w:pPr'))
    if pPr is None:
        return False, 0, False
    numPr = pPr.find(qn('w:numPr'))
    if numPr is None:
        return False, 0, False

    ilvl_el = numPr.find(qn('w:ilvl'))
    numId_el = numPr.find(qn('w:numId'))
    level = int(ilvl_el.get(qn('w:val'), 0)) if ilvl_el is not None else 0
    numId = int(numId_el.get(qn('w:val'), 0)) if numId_el is not None else 0

    if numId == 0:
        return False, 0, False

    # Look up the abstract numbering definition to find bullet vs numbered
    is_ordered = False
    try:
        numbering_part = para.part.numbering_part
        numId_elem = numbering_part._element.xpath(
            f'w:num[@w:numId="{numId}"]',
            namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
        )
        if numId_elem:
            abstractNumId_el = numId_elem[0].find(qn('w:abstractNumId'))
            if abstractNumId_el is not None:
                abs_id = abstractNumId_el.get(qn('w:val'))
                abs_elem = numbering_part._element.xpath(
                    f'w:abstractNum[@w:abstractNumId="{abs_id}"]',
                    namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
                )
                if abs_elem:
                    lvl_elem = abs_elem[0].xpath(
                        f'w:lvl[@w:ilvl="{level}"]/w:numFmt',
                        namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
                    )
                    if lvl_elem:
                        fmt = lvl_elem[0].get(qn('w:val'), 'bullet')
                        is_ordered = fmt not in ('bullet', 'none')
    except Exception:
        pass  # If numbering lookup fails, default to bullet

    return True, level, is_ordered


def _docx_paragraph_to_md(para):
    """Convert a python-docx Paragraph to a markdown string."""
    style = para.style.name.lower() if para.style and para.style.name else ''
    heading_prefix = _HEADING_MAP.get(style, '')

    # Build inline text with bold/italic formatting.
    # Keep leading/trailing whitespace OUTSIDE the markers so renderers see
    # "**Label:** Value" not "**Label:**Value" (missing space breaks bold close).
    parts = []
    for run in para.runs:
        text = run.text
        if not text:
            continue
        inner = text.strip()
        if not inner:
            # Whitespace-only run — preserve as spacing between runs
            parts.append(text)
            continue
        leading = text[: len(text) - len(text.lstrip())]
        trailing = text[len(text.rstrip()) :]
        if run.bold and run.italic:
            text = f"{leading}***{inner}***{trailing}"
        elif run.bold:
            text = f"{leading}**{inner}**{trailing}"
        elif run.italic:
            text = f"{leading}*{inner}*{trailing}"
        parts.append(text)
    line = ''.join(parts).strip()
    if not line:
        return ''

    # Heading takes priority
    if heading_prefix:
        return f"{heading_prefix} {line}"

    # Check for list item
    is_list, level, is_ordered = _docx_get_list_info(para)
    if is_list:
        indent = '   ' * level  # 3 spaces per level for nested lists
        marker = '1.' if is_ordered else '-'
        return f"{indent}{marker} {line}"

    return line


def _docx_table_to_md(table):
    """Convert a python-docx Table to a markdown table string."""
    rows = []
    for row in table.rows:
        cells = [cell.text.replace('\n', ' ').strip() for cell in row.cells]
        rows.append(cells)
    if not rows:
        return ''
    col_count = max(len(r) for r in rows)
    # Pad rows to same width
    rows = [r + [''] * (col_count - len(r)) for r in rows]
    lines = []
    lines.append('| ' + ' | '.join(rows[0]) + ' |')
    lines.append('| ' + ' | '.join('---' for _ in rows[0]) + ' |')
    for row in rows[1:]:
        lines.append('| ' + ' | '.join(row) + ' |')
    return '\n'.join(lines)


def _docx_extract_inline_images(para, doc):
    """
    Extract any inline images in a paragraph.
    Returns a list of markdown image strings (base64 data URIs).
    """
    images = []
    for run in para.runs:
        for elem in run._r:
            # Inline drawings
            if elem.tag.endswith('}drawing'):
                for blip in elem.iter(qn('a:blip')):
                    rEmbed = blip.get(qn('r:embed'))
                    if rEmbed:
                        try:
                            part = doc.part.related_parts[rEmbed]
                            img_bytes = part.blob
                            ct = part.content_type  # e.g. image/png
                            ext = ct.split('/')[-1].replace('jpeg', 'jpg')
                            b64 = _b64.b64encode(img_bytes).decode('utf-8')
                            images.append(f"![image](data:{ct};base64,{b64})")
                        except Exception:
                            pass
    return images


def extract_docx_with_tables(docx_path):
    """
    Extract Word .docx content in document order: headings, paragraphs,
    inline images, and tables — all converted to Markdown.
    Uses python-docx directly for full fidelity table and image support.
    """
    doc = DocxDocument(docx_path)
    output = []

    # python-docx body children are paragraphs and tables in document order
    for block in doc.element.body:
        tag = block.tag.split('}')[-1] if '}' in block.tag else block.tag

        if tag == 'p':
            # Wrap back to Paragraph object
            from docx.text.paragraph import Paragraph
            para = Paragraph(block, doc)

            # Check for inline images first
            imgs = _docx_extract_inline_images(para, doc)
            for img in imgs:
                output.append(img)
                output.append('')

            line = _docx_paragraph_to_md(para)
            if line:
                output.append(line)

        elif tag == 'tbl':
            from docx.table import Table
            table = Table(block, doc)
            md_table = _docx_table_to_md(table)
            if md_table:
                output.append('')
                output.append(md_table)
                output.append('')

    return '\n'.join(output)


@app.route('/')
def index():
    """Render the main page"""
    return render_template('index.html', supported_formats=SUPPORTED_FORMATS)


@app.route('/api/convert', methods=['POST'])
def convert_file():
    """Convert uploaded file to Markdown"""
    try:
        if 'file' not in request.files:
            return jsonify({'error': 'No file provided'}), 400
        
        file = request.files['file']
        
        if file.filename == '':
            return jsonify({'error': 'No file selected'}), 400
        
        # Get file extension
        file_ext = Path(file.filename).suffix.lower().lstrip('.')
        
        # Check if format is supported
        if file_ext not in SUPPORTED_FORMATS:
            return jsonify({
                'error': f'Unsupported file format: .{file_ext}',
                'supported': list(SUPPORTED_FORMATS.keys())
            }), 400
        
        # Save temporary file
        temp_path = os.path.join(app.config['UPLOAD_FOLDER'], file.filename)
        file.save(temp_path)
        
        try:
            # Get converter choice (default to auto/markitdown)
            converter = request.form.get('converter', 'markitdown')
            
            # Handle "auto" mode - select best converter for file type
            if converter == "auto" or converter == "markitdown":
                if file_ext == 'pdf' and PDFPLUMBER_AVAILABLE:
                    converter = "pdfplumber"
                # else defaults to markitdown
            
            if converter == "marker":
                if MARKER_MODELS is None:
                    error_msg = "Marker is not available."
                    if MARKER_ERROR:
                        error_msg += f" Reason: {MARKER_ERROR}"
                    error_msg += "\n\nCommon fixes:\n"
                    error_msg += "1. Install PyTorch: pip install torch torchvision\n"
                    error_msg += "2. Install Marker: pip install marker-pdf\n"
                    error_msg += "3. Ensure CUDA is properly configured (if using GPU)\n"
                    error_msg += "4. Try reinstalling: pip uninstall marker-pdf && pip install marker-pdf"
                    raise Exception(error_msg)
                
                # Marker works best with PDFs
                if file_ext != 'pdf':
                    raise Exception("Marker is optimized for PDFs. Use MarkItDown or pdfplumber for other formats.")
                
                # Use Marker with proper error handling
                try:
                    full_text, images, out_meta = convert_single_pdf(temp_path, MARKER_MODELS)
                    markdown_content = full_text
                except Exception as marker_err:
                    raise Exception(f"Marker conversion failed: {str(marker_err)}")
            
            elif converter == "pdfplumber":
                if not PDFPLUMBER_AVAILABLE:
                    raise Exception("pdfplumber is not installed. Install with: pip install pdfplumber")
                if file_ext != 'pdf':
                    raise Exception("pdfplumber only works with PDF files. Use MarkItDown for other formats.")
                markdown_content = extract_pdf_with_tables(temp_path)
            
            elif converter == "docx_tables":
                if not DOCX_TABLES_AVAILABLE:
                    raise Exception("python-docx is not installed. Install with: pip install python-docx")
                if file_ext != 'docx':
                    raise Exception("python-docx (Word + tables) only works with .docx files.")
                markdown_content = extract_docx_with_tables(temp_path)

            elif file_ext == 'md':
                # .md files are already markdown - just read the content
                with open(temp_path, 'r', encoding='utf-8', errors='replace') as f:
                    markdown_content = f.read()

            else:
                # MarkItDown for everything else (or fallback)
                result = md.convert(temp_path, keep_formatting=True)
                markdown_content = result.text_content
            
            # Post-process markdown to fix bold-as-heading and paragraph spacing
            markdown_content = _postprocess_markdown(markdown_content)

            # Get metadata if available
            metadata = {
                'source_file': file.filename,
                'file_format': SUPPORTED_FORMATS.get(file_ext, 'Unknown'),
                'converted_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'content_length': len(markdown_content),
                'word_count': len(markdown_content.split())
            }
            
            return jsonify({
                'success': True,
                'markdown': markdown_content,
                'metadata': metadata,
                'filename': Path(file.filename).stem
            }), 200
        
        finally:
            # Clean up temporary file
            if os.path.exists(temp_path):
                os.remove(temp_path)
    
    except Exception as e:
        print(f"Error converting file: {str(e)}")
        print(traceback.format_exc())
        return jsonify({
            'error': f'Conversion failed: {str(e)}',
            'details': traceback.format_exc()
        }), 500


@app.route('/api/download', methods=['POST'])
def download_markdown():
    """Download converted Markdown as a file"""
    try:
        data = request.get_json()
        markdown_content = data.get('markdown', '')
        filename = data.get('filename', 'converted')
        
        # Create file-like object
        file_bytes = io.BytesIO(markdown_content.encode('utf-8'))
        
        return send_file(
            file_bytes,
            as_attachment=True,
            download_name=f'{filename}.md',
            mimetype='text/markdown'
        )
    
    except Exception as e:
        return jsonify({'error': f'Download failed: {str(e)}'}), 500


@app.route('/api/download-docx', methods=['POST'])
def download_docx():
    """Convert Markdown content to .docx and download"""
    if not DOCX_EXPORT_AVAILABLE:
        return jsonify({'error': 'DOCX export requires: pip install markdown python-docx htmldocx'}), 500
    try:
        data = request.get_json()
        markdown_content = data.get('markdown', '')
        filename = data.get('filename', 'converted')

        # Convert markdown → HTML → DOCX in memory
        # Note: nl2br is intentionally excluded so single newlines within a
        # paragraph are treated as soft wraps, not hard breaks — this prevents
        # paragraphs being split into fragmented single lines in the Word doc.
        html_content = markdown.markdown(
            markdown_content,
            extensions=['tables', 'fenced_code']
        )

        doc = Document()
        parser = HtmlToDocx()
        parser.add_html_to_document(html_content, doc)

        file_bytes = io.BytesIO()
        doc.save(file_bytes)
        file_bytes.seek(0)

        return send_file(
            file_bytes,
            as_attachment=True,
            download_name=f'{filename}.docx',
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )

    except Exception as e:
        return jsonify({'error': f'DOCX conversion failed: {str(e)}'}), 500


if __name__ == '__main__':
    print("\n" + "="*60)
    print("Jon's Local Markdown Converter")
    print("="*60)
    print("\nAvailable converters:")
    print(f"  - MarkItDown: ✓ (basic)")
    print(f"  - pdfplumber: {'✓' if PDFPLUMBER_AVAILABLE else '✗'} (PDF tables)")
    print(f"  - PyMuPDF:    {'✓' if PYMUPDF_AVAILABLE else '✗'} (PDF image extraction)")
    print(f"  - Marker: {'✓' if MARKER_MODELS else '✗'} (advanced PDF)")
    print(f"  - MD→DOCX export: {'✓' if DOCX_EXPORT_AVAILABLE else '✗'} (markdown to Word)")
    if not PDFPLUMBER_AVAILABLE:
        print("\n⚠ Install pdfplumber for better PDF table extraction:")
        print("    pip install pdfplumber")
    if not MARKER_MODELS and MARKER_ERROR:
        print(f"\n⚠ Marker unavailable: {MARKER_ERROR}")
    print("\nStarting web server...")
    print("Open your browser and navigate to: http://localhost:5050")
    print("\nSupported formats:", ', '.join(SUPPORTED_FORMATS.keys()))
    print("="*60 + "\n")
    
    app.run(debug=True, host='localhost', port=5050)