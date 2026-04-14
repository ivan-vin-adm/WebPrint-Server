import os
import sys
import uuid
import tempfile
from pathlib import Path

from flask import Flask, render_template, request, jsonify, send_from_directory, url_for
import win32print
import win32ui
import win32con
from PIL import Image, ImageWin

try:
    import fitz
    FITZ_AVAILABLE = True
except ImportError:
    FITZ_AVAILABLE = False

try:
    import comtypes.client
    COMTYPES_AVAILABLE = True
except ImportError:
    COMTYPES_AVAILABLE = False

try:
    import win32com.client
    WIN32COM_AVAILABLE = True
except ImportError:
    WIN32COM_AVAILABLE = False

app = Flask(__name__)
app.config["UPLOAD_FOLDER"] = os.path.join(os.path.dirname(os.path.abspath(__file__)), "uploads")
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024

ALLOWED_EXTENSIONS = {"pdf", "png", "jpg", "jpeg", "bmp", "tiff", "tif", "gif", "webp", "txt", "doc", "docx"}

os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)


DOC_EXTENSIONS = {"doc", "docx"}

_doc_pdf_cache = {}


def convert_doc_to_pdf(doc_path):
    if not WIN32COM_AVAILABLE and not COMTYPES_AVAILABLE:
        raise RuntimeError("Neither win32com nor comtypes available. Install pywin32 or comtypes.")

    abs_path = os.path.abspath(doc_path)
    pdf_path = os.path.join(tempfile.gettempdir(), f"webprint_{uuid.uuid4().hex}.pdf")

    import pythoncom
    pythoncom.CoInitialize()

    word = None
    doc = None
    try:
        if WIN32COM_AVAILABLE:
            word = win32com.client.Dispatch("Word.Application")
        else:
            word = comtypes.client.CreateObject("Word.Application")

        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Open(
            abs_path,
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            PasswordDocument="",
            PasswordTemplate="",
            Revert=False,
            WritePasswordDocument="",
            WritePasswordTemplate="",
            Format=0,
            Visible=False,
        )

        doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17)
        doc.Close(SaveChanges=False)
        doc = None
        word.Quit()
        word = None

        if not os.path.exists(pdf_path):
            raise RuntimeError("PDF file was not created")

        return pdf_path
    except Exception as e:
        if doc:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
        if word:
            try:
                word.Quit()
            except Exception:
                pass
        raise RuntimeError(f"DOC/DOCX conversion error: {e}")
    finally:
        pythoncom.CoUninitialize()


def allowed_file(filename):
    ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""
    return ext in ALLOWED_EXTENSIONS


def get_printer_name():
    try:
        default = win32print.GetDefaultPrinter()
        return default
    except Exception:
        printers = win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)
        if printers:
            return printers[0][2]
    return None


def get_all_printers():
    printers = []
    try:
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        for p in win32print.EnumPrinters(flags):
            printers.append({"name": p[2], "is_default": False})
        default = win32print.GetDefaultPrinter()
        for p in printers:
            if p["name"] == default:
                p["is_default"] = True
    except Exception:
        pass
    return printers


def print_image_file(image_path, printer_name=None, copies=1):
    if printer_name is None:
        printer_name = get_printer_name()
        if not printer_name:
            raise RuntimeError("Принтер не знайдено")

    hprinter = win32print.OpenPrinter(printer_name)
    printer_info = win32print.GetPrinter(hprinter, 2)
    devmode = printer_info["pDevMode"]
    devmode.Copies = copies

    hdc = win32ui.CreateDC()
    hdc.CreatePrinterDC(printer_name)

    hdc.StartDoc(image_path)
    img = Image.open(image_path)

    if img.mode == "RGBA" or img.mode == "LA" or (img.mode == "P" and "transparency" in img.info):
        img = img.convert("RGB")

    printable_width = hdc.GetDeviceCaps(win32con.HORZRES)
    printable_height = hdc.GetDeviceCaps(win32con.VERTRES)

    img_w, img_h = img.size
    scale_w = printable_width / img_w
    scale_h = printable_height / img_h
    scale = min(scale_w, scale_h)

    scaled_w = int(img_w * scale)
    scaled_h = int(img_h * scale)

    x_offset = (printable_width - scaled_w) // 2
    y_offset = (printable_height - scaled_h) // 2

    hdc.StartPage()
    dib = ImageWin.Dib(img)
    dib.draw(hdc.GetHandleOutput(), (x_offset, y_offset, x_offset + scaled_w, y_offset + scaled_h))
    hdc.EndPage()
    hdc.EndDoc()
    hdc.DeleteDC()
    win32print.ClosePrinter(hprinter)


def print_pdf_file(pdf_path, printer_name=None, copies=1):
    if not FITZ_AVAILABLE:
        raise RuntimeError("PyMuPDF не встановлено. Встановіть: pip install PyMuPDF")

    if printer_name is None:
        printer_name = get_printer_name()
        if not printer_name:
            raise RuntimeError("Принтер не знайдено")

    doc = fitz.open(pdf_path)
    with tempfile.TemporaryDirectory() as tmpdir:
        for page_num in range(len(doc)):
            page = doc[page_num]
            pix = page.get_pixmap(dpi=300)
            img_path = os.path.join(tmpdir, f"page_{page_num}.png")
            pix.save(img_path)
            print_image_file(img_path, printer_name, copies=1 if page_num > 0 else copies)
    doc.close()


def print_text_file(text_path, printer_name=None, copies=1):
    if printer_name is None:
        printer_name = get_printer_name()
        if not printer_name:
            raise RuntimeError("Принтер не знайдено")

    with open(text_path, "r", encoding="utf-8", errors="replace") as f:
        text = f.read()

    hprinter = win32print.OpenPrinter(printer_name)
    printer_info = win32print.GetPrinter(hprinter, 2)
    devmode = printer_info["pDevMode"]
    devmode.Copies = copies

    hdc = win32ui.CreateDC()
    hdc.CreatePrinterDC(printer_name)

    font_size = 12
    line_height = int(font_size * 1.5)
    margin_left = 50
    margin_top = 50

    hdc.StartDoc(text_path)
    hdc.StartPage()

    font = win32ui.CreateFont({
        "name": "Courier New",
        "height": font_size,
        "weight": 400,
    })

    hdc.SelectObject(font)
    printable_width = hdc.GetDeviceCaps(win32con.HORZRES)
    printable_height = hdc.GetDeviceCaps(win32con.VERTRES)
    chars_per_line = (printable_width - margin_left * 2) // (font_size // 2)
    max_lines = (printable_height - margin_top * 2) // line_height

    lines = []
    for paragraph in text.split("\n"):
        while len(paragraph) > chars_per_line:
            lines.append(paragraph[:chars_per_line])
            paragraph = paragraph[chars_per_line:]
        lines.append(paragraph)

    y = margin_top
    line_count = 0
    for line in lines:
        if line_count >= max_lines:
            hdc.EndPage()
            hdc.StartPage()
            hdc.SelectObject(font)
            y = margin_top
            line_count = 0
        hdc.TextOut(margin_left, y, line)
        y += line_height
        line_count += 1

    hdc.EndPage()
    hdc.EndDoc()
    hdc.DeleteDC()
    win32print.ClosePrinter(hprinter)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/printers", methods=["GET"])
def api_printers():
    return jsonify(get_all_printers())


@app.route("/api/upload", methods=["POST"])
def api_upload():
    if "file" not in request.files:
        return jsonify({"error": "Файл не обрано"}), 400

    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "Файл не обрано"}), 400

    if not allowed_file(file.filename):
        return jsonify({"error": f"Непідтримуваний формат. Дозволені: {', '.join(sorted(ALLOWED_EXTENSIONS))}"}), 400

    ext = file.filename.rsplit(".", 1)[-1].lower()
    file_id = str(uuid.uuid4())
    safe_name = f"{file_id}.{ext}"
    save_path = os.path.join(app.config["UPLOAD_FOLDER"], safe_name)
    file.save(save_path)

    original_name = file.filename
    file_size = os.path.getsize(save_path)
    file_type = ext

    pages = None
    if ext == "pdf" and FITZ_AVAILABLE:
        try:
            doc = fitz.open(save_path)
            pages = len(doc)
            doc.close()
        except Exception:
            pass
    elif ext in DOC_EXTENSIONS and COMTYPES_AVAILABLE:
        try:
            pdf_path = convert_doc_to_pdf(save_path)
            _doc_pdf_cache[file_id] = pdf_path
            if FITZ_AVAILABLE:
                pdf_doc = fitz.open(pdf_path)
                pages = len(pdf_doc)
                pdf_doc.close()
        except Exception:
            pass

    return jsonify({
        "id": file_id,
        "name": original_name,
        "size": file_size,
        "type": file_type,
        "pages": pages,
        "url": url_for("api_file", file_id=safe_name),
        "preview_url": url_for("api_preview", file_id=file_id, page=0),
    })


@app.route("/api/files/<file_id>")
def api_file(file_id):
    return send_from_directory(app.config["UPLOAD_FOLDER"], file_id)


@app.route("/api/preview/<file_id>")
def api_preview(file_id):
    page = request.args.get("page", 0, type=int)
    dpi = request.args.get("dpi", 150, type=int)

    files = os.listdir(app.config["UPLOAD_FOLDER"])
    target = None
    for f in files:
        if f.startswith(file_id + "."):
            target = f
            break

    if not target:
        return jsonify({"error": "Файл не знайдено"}), 404

    file_path = os.path.join(app.config["UPLOAD_FOLDER"], target)
    ext = target.rsplit(".", 1)[-1].lower()

    if ext == "pdf":
        if not FITZ_AVAILABLE:
            return jsonify({"error": "PyMuPDF не встановлено"}), 500
        try:
            doc = fitz.open(file_path)
            if page >= len(doc):
                doc.close()
                return jsonify({"error": "Сторінка не знайдено"}), 404
            pix = doc[page].get_pixmap(dpi=dpi)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            doc.close()
        except Exception as e:
            return jsonify({"error": str(e)}), 500
    elif ext in {"png", "jpg", "jpeg", "bmp", "tiff", "tif", "gif", "webp"}:
        try:
            img = Image.open(file_path)
            if img.mode != "RGB":
                img = img.convert("RGB")
        except Exception as e:
            return jsonify({"error": str(e)}), 500
    elif ext == "txt":
        try:
            with open(file_path, "r", encoding="utf-8", errors="replace") as f:
                text = f.read()
            from PIL import ImageDraw, ImageFont
            img = Image.new("RGB", (800, 1200), "white")
            draw = ImageDraw.Draw(img)
            try:
                font = ImageFont.truetype("cour.ttf", 14)
            except Exception:
                font = ImageFont.load_default()
            draw.text((20, 20), text[:3000], fill="black", font=font)
        except Exception as e:
            return jsonify({"error": str(e)}), 500
    elif ext in DOC_EXTENSIONS:
        try:
            if file_id in _doc_pdf_cache and os.path.exists(_doc_pdf_cache[file_id]):
                pdf_path = _doc_pdf_cache[file_id]
            else:
                pdf_path = convert_doc_to_pdf(file_path)
                _doc_pdf_cache[file_id] = pdf_path
            if not FITZ_AVAILABLE:
                return jsonify({"error": "PyMuPDF not available"}), 500
            pdf_doc = fitz.open(pdf_path)
            if page >= len(pdf_doc):
                pdf_doc.close()
                return jsonify({"error": "Page not found"}), 404
            pix = pdf_doc[page].get_pixmap(dpi=dpi)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            pdf_doc.close()
        except Exception as e:
            return jsonify({"error": str(e)}), 500
    else:
        return jsonify({"error": "Непідтримуваний формат для перегляду"}), 400

    img_io = tempfile.SpooledTemporaryFile(max_size=1024 * 1024 * 5)
    img.save(img_io, "PNG", optimize=True)
    img_io.seek(0)

    from flask import send_file
    return send_file(img_io, mimetype="image/png")


@app.route("/api/print", methods=["POST"])
def api_print():
    data = request.get_json()
    if not data:
        return jsonify({"error": "Невірний запит"}), 400

    file_id = data.get("file_id")
    printer_name = data.get("printer")
    copies = data.get("copies", 1)
    page_range = data.get("page_range")

    if not file_id:
        return jsonify({"error": "Не вказано файл"}), 400

    files = os.listdir(app.config["UPLOAD_FOLDER"])
    target = None
    for f in files:
        if f.startswith(file_id + "."):
            target = f
            break

    if not target:
        return jsonify({"error": "Файл не знайдено"}), 404

    file_path = os.path.join(app.config["UPLOAD_FOLDER"], target)
    ext = target.rsplit(".", 1)[-1].lower()

    try:
        if ext == "pdf":
            if page_range and FITZ_AVAILABLE:
                doc = fitz.open(file_path)
                pages_to_print = parse_page_range(page_range, len(doc))
                doc.close()
                with tempfile.TemporaryDirectory() as tmpdir:
                    doc = fitz.open(file_path)
                    for i, page_num in enumerate(pages_to_print):
                        page = doc[page_num]
                        pix = page.get_pixmap(dpi=300)
                        img_path = os.path.join(tmpdir, f"page_{i}.png")
                        pix.save(img_path)
                        print_image_file(img_path, printer_name, copies=copies if i == 0 else 1)
                    doc.close()
            else:
                print_pdf_file(file_path, printer_name, copies)
        elif ext in {"png", "jpg", "jpeg", "bmp", "tiff", "tif", "gif", "webp"}:
            print_image_file(file_path, printer_name, copies)
        elif ext == "txt":
            print_text_file(file_path, printer_name, copies)
        elif ext in DOC_EXTENSIONS:
            if file_id in _doc_pdf_cache and os.path.exists(_doc_pdf_cache[file_id]):
                pdf_path = _doc_pdf_cache[file_id]
            else:
                pdf_path = convert_doc_to_pdf(file_path)
                _doc_pdf_cache[file_id] = pdf_path
            try:
                if page_range and FITZ_AVAILABLE:
                    pdf_doc = fitz.open(pdf_path)
                    pages_to_print = parse_page_range(page_range, len(pdf_doc))
                    pdf_doc.close()
                    with tempfile.TemporaryDirectory() as tmpdir:
                        pdf_doc = fitz.open(pdf_path)
                        for i, page_num in enumerate(pages_to_print):
                            p = pdf_doc[page_num]
                            pix = p.get_pixmap(dpi=300)
                            img_path = os.path.join(tmpdir, f"page_{i}.png")
                            pix.save(img_path)
                            print_image_file(img_path, printer_name, copies=copies if i == 0 else 1)
                        pdf_doc.close()
                else:
                    print_pdf_file(pdf_path, printer_name, copies)
            finally:
                pass
        else:
            return jsonify({"error": "Непідтримуваний формат для друку"}), 400

        return jsonify({"success": True, "message": "Документ надіслано на друк"})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


def parse_page_range(page_range, total_pages):
    pages = set()
    for part in page_range.split(","):
        part = part.strip()
        if "-" in part:
            start, end = part.split("-", 1)
            start = int(start) - 1
            end = int(end) - 1
            pages.update(range(max(0, start), min(end + 1, total_pages)))
        else:
            p = int(part) - 1
            if 0 <= p < total_pages:
                pages.add(p)
    return sorted(pages)


@app.route("/api/files", methods=["GET"])
def api_files_list():
    files_list = []
    for f in os.listdir(app.config["UPLOAD_FOLDER"]):
        if "." in f:
            file_id, ext = f.rsplit(".", 1)
            file_path = os.path.join(app.config["UPLOAD_FOLDER"], f)
            stat = os.stat(file_path)
            pages = None
            if ext.lower() == "pdf" and FITZ_AVAILABLE:
                try:
                    doc = fitz.open(file_path)
                    pages = len(doc)
                    doc.close()
                except Exception:
                    pass
            elif ext.lower() in DOC_EXTENSIONS and COMTYPES_AVAILABLE:
                try:
                    pdf_path = convert_doc_to_pdf(file_path)
                    _doc_pdf_cache[f.rsplit(".", 1)[0]] = pdf_path
                    if FITZ_AVAILABLE:
                        pdf_doc = fitz.open(pdf_path)
                        pages = len(pdf_doc)
                        pdf_doc.close()
                except Exception:
                    pass
            files_list.append({
                "id": file_id,
                "name": f,
                "type": ext.lower(),
                "size": stat.st_size,
                "pages": pages,
                "url": url_for("api_file", file_id=f),
                "preview_url": url_for("api_preview", file_id=file_id, page=0),
                "uploaded": stat.st_ctime,
            })
    files_list.sort(key=lambda x: x["uploaded"], reverse=True)
    return jsonify(files_list)


@app.route("/api/files/<file_id>", methods=["DELETE"])
def api_delete_file(file_id):
    files = os.listdir(app.config["UPLOAD_FOLDER"])
    for f in files:
        if f.startswith(file_id + "."):
            os.remove(os.path.join(app.config["UPLOAD_FOLDER"], f))
            return jsonify({"success": True})
    return jsonify({"error": "Файл не знайдено"}), 404


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="WebPrint — Network Print Server")
    parser.add_argument("--host", default="0.0.0.0", help="Bind host (default: 0.0.0.0)")
    parser.add_argument("--port", type=int, default=5000, help="Bind port (default: 5000)")
    args = parser.parse_args()

    printer = get_printer_name()
    if printer:
        print(f"Printer found: {printer}")
    else:
        print("Warning: no printer found!")

    print(f"Starting WebPrint server on http://{args.host}:{args.port}")
    try:
        from waitress import serve
        print("Using Waitress production WSGI server")
        serve(app, host=args.host, port=args.port)
    except ImportError:
        print("Waitress not installed, falling back to Flask dev server")
        print("Install waitress for production: pip install waitress")
        app.run(host=args.host, port=args.port, debug=False)
