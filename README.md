# Jon's Markdown Converter

A local web application for converting Office documents, PDFs, and other files to Markdown. Runs as a lightweight Flask server on your machine — no cloud, no data leaves your PC.

![Python](https://img.shields.io/badge/python-3.10%2B-blue) ![Flask](https://img.shields.io/badge/flask-3.0-green) ![License](https://img.shields.io/badge/license-MIT-lightgrey)

---

## Features

| Feature | Details |
|---|---|
| **Word → Markdown** | Headings, bold/italic, bullet & numbered lists, tables, inline images (base64) |
| **PDF → Markdown** | Text extraction with pdfplumber; embedded images via PyMuPDF; tables detected |
| **PDF (AI-quality)** | Optional Marker engine for high-fidelity PDF conversion (requires GPU-friendly env) |
| **Excel / PowerPoint / HTML / RTF / Images** | Via Microsoft's MarkItDown library |
| **Markdown → Word** | Export any markdown output back to a `.docx` file |
| **Copy to clipboard** | One-click copy of the full converted output |
| **Runs fully offline** | No API keys, no internet required |

---

## Screenshots

> The web UI runs at `http://localhost:5050`. Upload a file, choose a converter, and get clean Markdown output.

---

## Requirements

- Python 3.10 or higher
- Windows (`.bat` helper scripts are Windows-only; the Python app itself is cross-platform)

---

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/your-username/jons-markdown-converter.git
cd jons-markdown-converter
```

### 2. Create a virtual environment

```bash
python -m venv .venv
```

### 3. Activate the virtual environment

```bash
# Windows (PowerShell)
.\.venv\Scripts\Activate.ps1

# Windows (Command Prompt)
.venv\Scripts\activate.bat
```

### 4. Install dependencies

```bash
pip install -r JonsMarkitdownConverter/requirements.txt
```

> **Note:** `marker-pdf` and `torch` are large packages (~2–5 GB). If you don't need AI-quality PDF conversion, you can skip them — the app degrades gracefully and the other converters still work.

---

## Running the Server

### Option A — Batch file (Windows)

```bat
JonsMarkitdownConverter\start-server.bat
```

### Option B — Direct Python

```bash
python JonsMarkitdownConverter/JonsMarkitdownConverter.py
```

Then open your browser at: **http://localhost:5050**

### Auto-start on Windows boot (optional)

Run `setup-auto-start.bat` **as Administrator** once. It creates a startup shortcut so the server launches automatically when you log in.

---

## Usage

1. Open **http://localhost:5050** in your browser.
2. Click **Choose File** and select any supported document.
3. Choose a **converter** from the dropdown:
   - **MarkItDown** — general-purpose (DOCX, XLSX, PPTX, HTML, images, etc.)
   - **python-docx — Word tables & images** — best for Word documents with complex formatting
   - **PDF + tables + images** — structured PDF extraction with pdfplumber + PyMuPDF
   - **Marker (AI PDF)** — high-fidelity PDF conversion using ML models
4. Click **Convert**.
5. Use **Copy** to copy the Markdown, or **Download .md** to save it.
6. Optionally click **Download .docx** to export the Markdown back to Word.

---

## Project Structure

```
jons-markdown-converter/
├── README.md
├── JonsMarkitdownConverter/
│   ├── JonsMarkitdownConverter.py   # Flask application (main entry point)
│   ├── requirements.txt             # Python dependencies
│   ├── start-server.bat             # Start the server (Windows)
│   ├── stop-server.bat              # Stop the server (Windows)
│   ├── setup-auto-start.bat         # Configure Windows auto-start on boot
│   ├── static/
│   │   └── style.css                # Web UI stylesheet
│   └── templates/
│       └── index.html               # Web UI (Jinja2 template)
```

---

## Dependencies

| Package | Purpose |
|---|---|
| `Flask` | Web server framework |
| `markitdown[all]` | Microsoft's document-to-markdown library |
| `python-docx` | Word document parsing (tables, images, lists) |
| `pdfplumber` | PDF text and table extraction |
| `pymupdf` | PDF embedded image extraction |
| `Markdown` | Markdown rendering (for MD → DOCX export) |
| `htmldocx` | HTML → DOCX conversion (used in export pipeline) |
| `marker-pdf` + `torch` | Optional: AI/ML high-fidelity PDF conversion |

---

## Configuration

The server listens on `localhost:5050` by default. To change the port or allow access from other machines on your network, edit the last line of `JonsMarkitdownConverter.py`:

```python
# Default — localhost only
app.run(debug=True, host='localhost', port=5050)

# Allow LAN access
app.run(debug=True, host='0.0.0.0', port=5050)
```

Maximum upload size is set to **50 MB**. Adjust `MAX_CONTENT_LENGTH` in the app config if needed.

---

## Deployment

### Auto-Start on Windows Boot

**Option 1: Automatic setup (recommended)**
1. Open Command Prompt **as Administrator**
2. Run: `setup-auto-start.bat`
3. A shortcut will be created in your Windows Startup folder
4. Restart — the server starts automatically at login
5. Access at: **http://localhost:5050**

**Option 2: Manual startup**
Double-click `start-server.bat` whenever you want to start the server. A console window shows the server logs.

### Stopping the Server
Double-click `stop-server.bat`, or simply close the console window where the server is running.

### LAN Access (optional)
By default the server only accepts connections from `localhost`. To allow other machines on your network, edit the last line of `JonsMarkitdownConverter.py`:

```python
# Change this:
app.run(debug=True, host='localhost', port=5050)
# To this:
app.run(debug=True, host='0.0.0.0', port=5050)
```

Then restart and connect from other devices via your machine's IP address (e.g. `http://192.168.1.100:5050`).

### Installing Dependencies Manually
```powershell
.\.venv\Scripts\pip install -r JonsMarkitdownConverter\requirements.txt
```

---

## Troubleshooting

### Port already in use
Run `stop-server.bat`, or kill the process manually:
```powershell
Stop-Process -Id (Get-NetTCPConnection -LocalPort 5050).OwningProcess -Force
```

### Server doesn't start automatically after setup
- Verify the shortcut exists in: `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup`
- Ensure you're using Python 3.10+
- Confirm the `.venv` virtual environment is set up correctly

### Bold or formatting not rendering in Markdown viewer
The app post-processes output to fix common issues (e.g. `**Label: **` with a trailing space before closing markers). If you still see rendering problems, open an issue with a sample file.

---

## PDF Conversion — Detailed Notes

### Choosing a PDF Converter

| Converter | Best For | Limitations |
|---|---|---|
| **PDF + tables + images** | Most PDFs — good table and image support | Can't OCR scanned/image-only PDFs |
| **Marker (AI PDF)** | Scanned PDFs, complex layouts, OCR needed | Requires ~5 GB disk, slow, tricky on Windows |
| **MarkItDown (default)** | Quick/simple text-only PDFs | No table structure, no image extraction |

**Recommendation:** Use **PDF + tables + images** for the vast majority of cases. Only reach for Marker if you have scanned or image-only PDFs.

### Marker / PyTorch Setup Issues

Marker downloads ML models (~5 GB) on first run. Common failure causes on Windows:

**PyTorch not installed or wrong version**
```bash
# Check
python -c "import torch; print(torch.__version__)"

# Install CPU version
pip install torch torchvision torchaudio

# Install GPU version (NVIDIA with CUDA)
pip install torch torchvision torchaudio --index-url https://download.pytorch.org/whl/cu118
```

**CUDA errors on a machine without an NVIDIA GPU**
```bash
pip uninstall torch torchvision torchaudio -y
pip install torch torchvision torchaudio   # reinstalls CPU-only build
```

**Model download blocked by firewall/antivirus**
Marker fetches HuggingFace models on first run. If this is blocked, try setting a local cache path:
```bat
set TORCH_HOME=C:\torch_cache
set HF_HOME=C:\hf_cache
```

**Memory**
Marker requires 8 GB+ RAM. Check Task Manager during conversion if it crashes silently.

If Marker fails to load, the app falls back silently to pdfplumber-based extraction — the other converters are unaffected.

### Error Messages

| Message | Meaning | Fix |
|---|---|---|
| `Marker is not available` | Marker failed to load at startup | Check server console; usually a PyTorch issue |
| `Marker conversion failed: [error]` | Marker loaded but crashed mid-conversion | Try a simpler PDF; check available RAM |
| `pdfplumber not installed` | pdfplumber missing | `pip install pdfplumber` |

---

## Contributing

Pull requests are welcome. For major changes, please open an issue first to discuss what you'd like to change.

---

## License

MIT — see [LICENSE](LICENSE) for details.
