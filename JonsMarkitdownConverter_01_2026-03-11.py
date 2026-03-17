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

# NEW: Marker imports and preloading (optimization)
try:
    from marker.convert import convert_single_pdf
    from marker.models import load_all_models
    MARKER_MODELS = load_all_models()  # Preload once at startup
except ImportError:
    MARKER_MODELS = None  # Fallback if not installed

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max file size
app.config['UPLOAD_FOLDER'] = tempfile.gettempdir()

# Initialize MarkItDown
md = MarkItDown()

# Supported file extensions
SUPPORTED_FORMATS = {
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
            # NEW: Get converter choice (default to markitdown)
            converter = request.form.get('converter', 'markitdown')
            
            if converter == "marker":
                if MARKER_MODELS is None:
                    raise Exception("Marker is not installed or failed to load models.")
                # Marker works best with PDFs; for non-PDF, fallback or warn
                if file_ext != 'pdf':
                    raise Exception("Marker is optimized for PDFs. Use MarkItDown for other formats.")
                full_text, images, out_meta = convert_single_pdf(temp_path, MARKER_MODELS)
                markdown_content = full_text  # Marker returns Markdown string
            else:
                # Original MarkItDown path
                result = md.convert(temp_path, keep_formatting=True)
                markdown_content = result.text_content
            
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


if __name__ == '__main__':
    print("\n" + "="*60)
    print("Jon's Local Markdown Converter")
    print("="*60)
    print("\nStarting web server...")
    print("Open your browser and navigate to: http://localhost:5050")
    print("\nSupported formats:", ', '.join(SUPPORTED_FORMATS.keys()))
    print("="*60 + "\n")
    
    app.run(debug=True, host='localhost', port=5050)