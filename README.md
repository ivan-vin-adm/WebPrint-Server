# WebPrint

**Turn any locally connected printer into a network printer** — a lightweight web application that lets you upload, preview, and print documents from any device on your local network.

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10+-blue.svg" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/Platform-Windows-blue" alt="Windows">
  <img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License">
</p>

## How It Works

WebPrint runs on the Windows PC that has a printer connected via USB. It starts a local web server that exposes a clean web interface. Any device on the same network — phone, tablet, laptop — can open that page, upload a document, preview it, and send it to the printer.

```
┌──────────────┐         ┌──────────────────────┐         ┌─────────┐
│  Phone /     │  HTTP   │  Windows PC          │  Win32  │ Printer │
│  Tablet /    │ ──────► │  (WebPrint server)   │ ──────► │ (USB)   │
│  Laptop      │         │                      │         │         │
└──────────────┘         └──────────────────────┘         └─────────┘
```

The server communicates with Windows printers through the native Win32 API, so **any printer installed in Windows is automatically detected** — no additional drivers or configuration needed.

## Features

- **Multi-format support** — PDF, DOC, DOCX, images (PNG, JPG, BMP, TIFF, GIF, WebP), and TXT files
- **In-browser preview** — view document pages before printing
- **Fullscreen mode** — click the preview to expand it to full screen with page navigation (keyboard arrows, swipe on mobile)
- **Page range selection** — print specific pages (e.g. `1-3, 5, 8-10`) for PDF and DOC/DOCX
- **Copy count** — set number of copies to print
- **Printer selection** — choose from all printers installed on the host machine
- **Drag & drop upload** — drag files directly into the browser or click to browse
- **Bilingual UI** — Ukrainian and English, language preference saved in browser
- **DOC/DOCX conversion** — Microsoft Word documents are automatically converted to PDF via COM automation for preview and printing
- **Production WSGI server** — runs on [Waitress](https://docs.pylonsproject.org/projects/waitress/), no Flask dev server warnings

## Requirements

- **OS:** Windows (uses Win32 printing API)
- **Python:** 3.10 or newer
- **Microsoft Word** (optional) — required for DOC/DOCX preview and printing. If not installed, only PDF, images, and TXT will work.

## Quick Start

### 1. Clone the repository

```bash
git clone https://github.com/YOUR_USERNAME/webprint.git
cd webprint
```

### 2. Create a virtual environment (recommended)

```bash
python -m venv venv
venv\Scripts\activate
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

### 4. Run the server

```bash
python app.py
```

You will see output like:

```
Printer found: Samsung SCX-4200 Series
Using Waitress production WSGI server
Starting WebPrint server on http://0.0.0.0:5000
```

### 5. Open from any device

On any device connected to the same local network, open a browser and go to:

```
http://<YOUR_PC_IP_ADDRESS>:5000
```

You can find your PC's local IP by running `ipconfig` in Command Prompt (look for the IPv4 address under your active network adapter).

## Command Line Options

```
usage: app.py [-h] [--host HOST] [--port PORT]

WebPrint — Network Print Server

options:
  -h, --help       show help message and exit
  --host HOST      Bind host (default: 0.0.0.0)
  --port PORT      Bind port (default: 5000)
```

Example — run on a custom port:

```bash
python app.py --port 8080
```

## API Endpoints

| Method | Endpoint | Description |
|--------|----------|-------------|
| `GET` | `/` | Web interface |
| `GET` | `/api/printers` | List available printers |
| `POST` | `/api/upload` | Upload a file (multipart/form-data) |
| `GET` | `/api/files` | List uploaded files |
| `GET` | `/api/files/<id>` | Download a file |
| `DELETE` | `/api/files/<id>` | Delete a file |
| `GET` | `/api/preview/<id>?page=0&dpi=150` | Get page preview as PNG |
| `POST` | `/api/print` | Send document to printer |

### Print Request Body

```json
{
  "file_id": "uuid-of-file",
  "printer": "Printer Name (optional, uses default if omitted)",
  "copies": 1,
  "page_range": "1-3, 5 (optional, PDF/DOC/DOCX only)"
}
```

## Project Structure

```
webprint/
├── app.py              # Flask application with print logic
├── requirements.txt    # Python dependencies
├── templates/
│   └── index.html      # Single-page web UI
├── static/             # Static assets
└── uploads/            # Temporary file storage (created at runtime)
```

## How Printing Works

| File Type | Processing |
|-----------|-----------|
| **PDF** | Rendered to images via PyMuPDF, sent to printer via Win32 GDI |
| **DOC / DOCX** | Converted to PDF via Microsoft Word COM, then processed as PDF |
| **Images** | Sent directly to printer via Win32 GDI with auto-scaling to fit page |
| **TXT** | Rendered as monospace text via Win32 GDI font drawing |

## Troubleshooting

**Printer not showing up in the list**
- Make sure the printer is installed in Windows and appears in "Printers & scanners" settings
- Restart the WebPrint server after installing a new printer

**DOC/DOCX preview not working**
- Ensure Microsoft Word is installed on the host PC
- Check that Word is not showing any dialog boxes (close any open Word windows)

**Cannot access from another device**
- Verify both devices are on the same Wi-Fi/network
- Check that Windows Firewall allows inbound connections on the port (default 5000)
- Try adding a firewall rule: `netsh advfirewall firewall add rule name="WebPrint" dir=in action=allow protocol=TCP localport=5000`

**Slow DOC/DOCX preview**
- First preview triggers a Word COM conversion which takes a few seconds; subsequent pages use a cached PDF and are instant

## License

This project is licensed under the MIT License. See the [LICENSE](LICENSE) file for details.
