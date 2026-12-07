"""Mo Converter: local Flask app for common image, PDF and DOCX tasks."""
from __future__ import annotations
from flask import Response

import io
import os
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

import pymupdf as fitz  # PyMuPDF
from docx import Document
from flask import Flask, after_this_request, jsonify, render_template, request, send_file
from PIL import Image, ImageOps
from pypdf import PdfReader, PdfWriter
from werkzeug.exceptions import RequestEntityTooLarge

BASE_DIR = Path(__file__).resolve().parent
MAX_FILE_BYTES = 50 * 1024 * 1024
MAX_FILES = 20
MAX_REQUEST_BYTES = 100 * 1024 * 1024
MAX_RENDER_PIXELS = 20_000_000
ALLOWED = {
    "image_pdf": {"jpg", "jpeg", "png", "webp"},
    "pdf_jpg": {"pdf"}, "pdf_png": {"pdf"}, "pdf_docx": {"pdf"},
    "merge_pdf": {"pdf"}, "split_pdf": {"pdf"}, "compress_pdf": {"pdf"},
    "rotate_pdf": {"pdf"}, "docx_pdf": {"docx"}, "docx_jpg": {"docx"},
    "extract_text": {"pdf"},
}
TOOL_OUTPUT_NAMES = {
    "image_pdf": "images.pdf", "pdf_jpg": "pages-jpg.zip", "pdf_png": "pages-png.zip",
    "pdf_docx": "document.docx", "merge_pdf": "merged.pdf", "split_pdf": "split-pages.zip",
    "compress_pdf": "compressed.pdf", "rotate_pdf": "rotated.pdf", "docx_pdf": "document.pdf",
    "docx_jpg": "pages-jpg.zip", "extract_text": "extracted-text.txt",
}

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_REQUEST_BYTES
Image.MAX_IMAGE_PIXELS = 40_000_000


@app.route('/robots.txt')
def robots_txt():
    content = """User-agent: *
Allow: /
"""
    return Response(content, mimetype='text/plain')




def clear_runtime_folders() -> None:
    """Remove stale files from the legacy folders; each request uses its own temp folder."""
    for folder_name in ("uploads", "converted"):
        folder = BASE_DIR / folder_name
        folder.mkdir(exist_ok=True)
        for item in folder.iterdir():
            try:
                shutil.rmtree(item) if item.is_dir() else item.unlink()
            except OSError:
                app.logger.warning("Could not clear a stale temporary item")


def extension(filename: str) -> str:
    return Path(filename).suffix.lower().lstrip(".")


def read_uploads(tool: str, temp_dir: Path) -> list[tuple[str, Path]]:
    uploads = [item for item in request.files.getlist("files") if item and item.filename]
    if not uploads:
        raise ValueError("اختر ملفًا واحدًا على الأقل.")
    if len(uploads) > MAX_FILES:
        raise ValueError(f"الحد الأقصى هو {MAX_FILES} ملفات في الطلب الواحد.")
    result = []
    for number, upload in enumerate(uploads, 1):
        ext = extension(upload.filename)
        if ext not in ALLOWED[tool]:
            allowed = "، ".join(sorted(ALLOWED[tool])).upper()
            raise ValueError(f"نوع الملف غير مدعوم. الأنواع المسموحة: {allowed}.")
        safe_path = temp_dir / f"input_{number}.{ext}"
        upload.save(safe_path)
        if safe_path.stat().st_size == 0:
            raise ValueError("أحد الملفات فارغ.")
        if safe_path.stat().st_size > MAX_FILE_BYTES:
            raise ValueError("حجم الملف يتجاوز الحد الأقصى (50 ميغابايت).")
        # Check file signatures before passing data to a parser.
        with safe_path.open("rb") as stream:
            header = stream.read(16)
        if ext == "pdf" and not header.startswith(b"%PDF-"):
            raise ValueError("الملف لا يبدو كملف PDF صالح.")
        if ext in {"jpg", "jpeg"} and not header.startswith(b"\xff\xd8\xff"):
            raise ValueError("محتوى الملف لا يطابق امتداد JPG.")
        if ext == "png" and not header.startswith(b"\x89PNG\r\n\x1a\n"):
            raise ValueError("محتوى الملف لا يطابق امتداد PNG.")
        if ext == "webp" and not (header.startswith(b"RIFF") and header[8:12] == b"WEBP"):
            raise ValueError("محتوى الملف لا يطابق امتداد WEBP.")
        if ext == "docx" and not zipfile.is_zipfile(safe_path):
            raise ValueError("ملف DOCX غير صالح.")
        result.append((upload.filename, safe_path))
    return result


def pdf_pages_to_zip(pdf_path: Path, output: Path, image_format: str) -> None:
    doc = fitz.open(pdf_path)
    if len(doc) > 250:
        doc.close()
        raise ValueError("يحتوي PDF على صفحات كثيرة جدًا (الحد 250 صفحة).")
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for index, page in enumerate(doc, 1):
            page_area = max(1.0, page.rect.width * page.rect.height)
            scale = min(1.5, (MAX_RENDER_PIXELS / page_area) ** 0.5)
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            image_bytes = pix.tobytes(image_format)
            archive.writestr(f"page-{index:03d}.{image_format}", image_bytes)
    doc.close()


def pdf_to_docx(source: Path, target: Path) -> None:
    pdf = fitz.open(source)
    document = Document()
    for index, page in enumerate(pdf):
        text = page.get_text("text").strip()
        if index and text:
            document.add_page_break()
        for paragraph in text.splitlines():
            if paragraph.strip():
                document.add_paragraph(paragraph.strip())
    pdf.close()
    document.save(target)


def docx_to_pdf(source: Path, target: Path) -> None:
    """Use LibreOffice when present; otherwise create a text-first PDF fallback."""
    office = shutil.which("soffice") or shutil.which("libreoffice")
    if office:
        result = subprocess.run([office, "--headless", "--convert-to", "pdf", "--outdir", str(target.parent), str(source)], capture_output=True, timeout=60)
        generated = target.parent / f"{source.stem}.pdf"
        if result.returncode == 0 and generated.exists():
            if generated != target:
                generated.replace(target)
            return
    # The fallback preserves paragraph text, but cannot reproduce Word page layout or embedded images.
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer
    from xml.sax.saxutils import escape
    doc = Document(source)
    story = []
    styles = getSampleStyleSheet()
    for paragraph in doc.paragraphs:
        text = escape(paragraph.text).replace("\n", "<br/>")
        if text:
            story.extend([Paragraph(text, styles["Normal"]), Spacer(1, 7)])
    if not story:
        story = [Paragraph(" ", styles["Normal"])]
    SimpleDocTemplate(str(target), pagesize=letter).build(story)


def perform_conversion(tool: str, inputs: list[tuple[str, Path]], temp_dir: Path, rotation: int) -> tuple[Path, str]:
    out = temp_dir / TOOL_OUTPUT_NAMES[tool]
    paths = [path for _, path in inputs]
    if tool == "image_pdf":
        pages = []
        for path in paths:
            with Image.open(path) as im:
                image = ImageOps.exif_transpose(im).convert("RGB")
                pages.append(image.copy())
        pages[0].save(out, "PDF", save_all=True, append_images=pages[1:])
        for image in pages:
            image.close()
    elif tool in {"pdf_jpg", "pdf_png"}:
        pdf_pages_to_zip(paths[0], out, "jpeg" if tool == "pdf_jpg" else "png")
    elif tool == "docx_jpg":
        pdf_path = temp_dir / "intermediate.pdf"
        docx_to_pdf(paths[0], pdf_path)
        pdf_pages_to_zip(pdf_path, out, "jpeg")
    elif tool == "pdf_docx":
        pdf_to_docx(paths[0], out)
    elif tool == "docx_pdf":
        docx_to_pdf(paths[0], out)
    elif tool == "merge_pdf":
        writer = PdfWriter()
        for path in paths:
            reader = PdfReader(str(path), strict=True)
            if reader.is_encrypted:
                raise ValueError("ملفات PDF المحمية بكلمة مرور غير مدعومة.")
            for page in reader.pages:
                writer.add_page(page)
        with out.open("wb") as stream:
            writer.write(stream)
    elif tool == "split_pdf":
        reader = PdfReader(str(paths[0]), strict=True)
        if reader.is_encrypted:
            raise ValueError("ملفات PDF المحمية بكلمة مرور غير مدعومة.")
        if len(reader.pages) > 250:
            raise ValueError("يحتوي PDF على صفحات كثيرة جدًا (الحد 250 صفحة).")
        with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for index, page in enumerate(reader.pages, 1):
                writer = PdfWriter(); writer.add_page(page)
                data = io.BytesIO(); writer.write(data)
                archive.writestr(f"page-{index:03d}.pdf", data.getvalue())
    elif tool == "compress_pdf":
        doc = fitz.open(paths[0])
        doc.save(out, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True, clean=True)
        doc.close()
    elif tool == "rotate_pdf":
        reader = PdfReader(str(paths[0]), strict=True)
        if reader.is_encrypted:
            raise ValueError("ملفات PDF المحمية بكلمة مرور غير مدعومة.")
        writer = PdfWriter()
        for page in reader.pages:
            page.rotate(rotation)
            writer.add_page(page)
        with out.open("wb") as stream:
            writer.write(stream)
    elif tool == "extract_text":
        doc = fitz.open(paths[0])
        out.write_text("\n\n".join(f"--- الصفحة {i + 1} ---\n{page.get_text('text')}" for i, page in enumerate(doc)), encoding="utf-8")
        doc.close()
    else:
        raise ValueError("الأداة المطلوبة غير معروفة.")
    mime = "application/zip" if out.suffix == ".zip" else "application/octet-stream"
    if out.suffix == ".pdf": mime = "application/pdf"
    elif out.suffix == ".docx": mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    elif out.suffix == ".txt": mime = "text/plain; charset=utf-8"
    return out, mime


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/tools")
def tools_page():
    return render_template("index.html")


@app.get("/about")
def about():
    return render_template("about.html")


@app.post("/api/convert")
def convert():
    tool = request.form.get("tool", "")
    if tool not in ALLOWED:
        return jsonify(error="أداة التحويل غير معروفة."), 400
    try:
        with tempfile.TemporaryDirectory(prefix="mo_converter_") as temp_name:
            temp_dir = Path(temp_name)
            inputs = read_uploads(tool, temp_dir)
            if tool in {"merge_pdf", "image_pdf"} and len(inputs) < 2 and tool == "merge_pdf":
                # A single input is still useful; it will be saved as a valid one-file merge.
                pass
            if len(inputs) > 1 and tool not in {"merge_pdf", "image_pdf"}:
                raise ValueError("هذه الأداة تقبل ملفًا واحدًا في كل مرة.")
            try:
                rotation = int(request.form.get("rotation", "90"))
            except ValueError:
                rotation = 90
            if rotation not in {90, 180, 270}:
                raise ValueError("زاوية التدوير يجب أن تكون 90 أو 180 أو 270 درجة.")
            output, mime = perform_conversion(tool, inputs, temp_dir, rotation)
            payload = output.read_bytes()
            download_name = TOOL_OUTPUT_NAMES[tool]
        # BytesIO response means the temporary directory is already deleted before the response is sent.
        return send_file(io.BytesIO(payload), mimetype=mime, as_attachment=True, download_name=download_name)
    except (ValueError, fitz.FileDataError, zipfile.BadZipFile, Image.DecompressionBombError) as error:
        return jsonify(error=str(error)), 400
    except (OSError, RuntimeError) as error:
        app.logger.info("Conversion failed: %s", type(error).__name__)
        return jsonify(error="تعذر قراءة الملف أو تحويله. تأكد من أن الملف سليم وغير محمي بكلمة مرور."), 400
    except Exception:
        app.logger.exception("Unexpected conversion error")
        return jsonify(error="حدث خطأ أثناء التحويل. جرّب ملفًا آخر أو صيغة مختلفة."), 500


@app.errorhandler(RequestEntityTooLarge)
def too_large(_error):
    return jsonify(error="تجاوز إجمالي الملفات الحد المسموح به للطلب."), 413


if __name__ == "__main__":
    clear_runtime_folders()
    app.run(debug=False, host="127.0.0.1", port=5000)


