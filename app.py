"""Server web tools-pdf."""
import base64
import io
import json
import os
import tempfile
import threading
from pathlib import Path
from urllib.parse import quote

import pymupdf
from flask import Flask, jsonify, redirect, render_template, request, send_file, url_for
from werkzeug.exceptions import HTTPException, RequestEntityTooLarge

from toolspdf.common import ToolError, Upload, open_pdf, to_int
from toolspdf.ocr import find_tessdata
from toolspdf.registry import (CATEGORIES, TOOLS_BY_ID, TOOLS_BY_SLUG, office_ready,
                               public_tools)

MAX_UPLOAD_MB = int(os.environ.get("MAX_UPLOAD_MB", "100"))
MAX_FILES = 50
MAX_PREVIEW_PAGES = 300

# PyMuPDF tidak aman dipakai beberapa thread sekaligus, jadi pemrosesan diantrekan
# per proses. Untuk paralel, tambah jumlah worker gunicorn.
ENGINE_LOCK = threading.Lock()

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024
pymupdf.TOOLS.mupdf_display_errors(False)


def save_uploads(workdir: Path, accept: list) -> list:
    incoming = [f for f in request.files.getlist("files") if f.filename]
    if not incoming:
        raise ToolError("Belum ada file yang dipilih.")
    if len(incoming) > MAX_FILES:
        raise ToolError(f"Maksimal {MAX_FILES} file sekali proses.")
    uploads = []
    for number, item in enumerate(incoming):
        name = item.filename.replace("\\", "/").rsplit("/", 1)[-1]
        suffix = Path(name).suffix.lower()
        if suffix not in accept:
            raise ToolError(f"“{name}” tidak didukung. Gunakan file {', '.join(accept)}.")
        # Nama di disk dibuat server sendiri; nama dari pengguna tidak pernah jadi path.
        path = workdir / f"input_{number:03d}{suffix}"
        item.save(path)
        if path.stat().st_size == 0:
            raise ToolError(f"“{name}” kosong.")
        uploads.append(Upload(path, name))
    return uploads


def safe_name(name: str) -> str:
    cleaned = "".join("_" if c in '<>:"/\\|?*' or ord(c) < 32 else c for c in name)
    stem, suffix = os.path.splitext(cleaned)
    return (stem[:120] or "hasil") + suffix


def render_page(tool=None, missing=False):
    """Satu template untuk semua halaman; judul dan isi awalnya mengikuti alamat."""
    return render_template("index.html", tool=tool, missing=missing, catalog={
        "categories": CATEGORIES,
        "tools": public_tools(),
        "maxUploadMb": MAX_UPLOAD_MB,
        "maxFiles": MAX_FILES,
        "available": {"office": office_ready(), "ocr": bool(find_tessdata()[0])},
    })


@app.get("/")
def index():
    return render_page()


@app.get("/<slug>")
def tool_page(slug):
    if slug in TOOLS_BY_SLUG:
        return render_page(TOOLS_BY_SLUG[slug])
    # Huruf besar atau id lama ("merge") diarahkan ke alamat resminya.
    known = TOOLS_BY_SLUG.get(slug.lower()) or TOOLS_BY_ID.get(slug.lower())
    if known:
        return redirect(url_for("tool_page", slug=known["slug"]), code=301)
    return render_page(missing=True), 404


@app.get("/<slug>/")
def trailing_slash(slug):
    return redirect(url_for("tool_page", slug=slug), code=301)


@app.post("/api/tools/<tool_id>")
def run_tool(tool_id):
    spec = TOOLS_BY_ID.get(tool_id)
    if not spec:
        return jsonify(error="Alat tidak ditemukan."), 404
    # Folder sementara terhapus begitu hasil sudah dibaca ke memori.
    with tempfile.TemporaryDirectory(prefix="toolspdf-", ignore_cleanup_errors=True) as temp:
        workdir = Path(temp)
        uploads = save_uploads(workdir, spec["accept"])
        if len(uploads) < spec["minFiles"]:
            raise ToolError(f"Pilih minimal {spec['minFiles']} file.")
        if not spec["multiple"]:
            uploads = uploads[:1]
        original = sum(u.path.stat().st_size for u in uploads)
        with ENGINE_LOCK:
            result = spec["handler"](uploads, request.form.to_dict(), workdir)
        payload = io.BytesIO(result.path.read_bytes())

    filename = safe_name(result.filename)
    response = send_file(payload, as_attachment=True, download_name=filename)
    response.headers["X-Filename"] = quote(filename)
    response.headers["X-Original-Size"] = str(original)
    response.headers["X-Notes"] = quote(json.dumps(result.notes))
    response.headers["Cache-Control"] = "no-store"
    return response


@app.post("/api/preview")
def preview():
    """Gambar kecil halaman untuk kartu file serta untuk memilih dan menyusun halaman.

    Kirim limit=N untuk hanya N halaman pertama (dipakai kartu file).
    """
    with tempfile.TemporaryDirectory(prefix="toolspdf-", ignore_cleanup_errors=True) as temp:
        upload = save_uploads(Path(temp), [".pdf"])[0]
        with ENGINE_LOCK, open_pdf(upload) as doc:
            limit = to_int(request.form.get("limit"), 0, 0, MAX_PREVIEW_PAGES)
            if not limit and doc.page_count > MAX_PREVIEW_PAGES:
                return jsonify(total=doc.page_count, pages=[])
            count = min(limit or doc.page_count, doc.page_count)
            pages = []
            for page in (doc[i] for i in range(count)):
                zoom = 220 / max(page.rect.width, page.rect.height)
                pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
                data = base64.b64encode(pix.tobytes("jpg", jpg_quality=70)).decode()
                pages.append(f"data:image/jpeg;base64,{data}")
            total = doc.page_count
    return jsonify(total=total, pages=pages)


@app.get("/health")
def health():
    return jsonify(status="healthy", office=office_ready(), ocr=bool(find_tessdata()[0]))


@app.errorhandler(ToolError)
def handle_tool_error(error):
    return jsonify(error=str(error)), 400


@app.errorhandler(RequestEntityTooLarge)
def handle_too_large(_error):
    return jsonify(error=f"Total ukuran file melebihi {MAX_UPLOAD_MB} MB."), 413


@app.errorhandler(404)
def handle_not_found(error):
    if request.path.startswith(("/api/", "/static/")):
        return error
    return render_page(missing=True), 404


@app.errorhandler(Exception)
def handle_unexpected(error):
    if isinstance(error, HTTPException):
        return error
    app.logger.exception("Gagal memproses permintaan")
    return jsonify(error="File tidak bisa diproses. Coba alat Perbaiki PDF atau pakai file lain."), 500


@app.after_request
def security_headers(response):
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "DENY")
    response.headers.setdefault("Referrer-Policy", "no-referrer")
    return response


if __name__ == "__main__":
    app.run(host=os.environ.get("HOST", "127.0.0.1"),
            port=int(os.environ.get("PORT", "5000")),
            debug=os.environ.get("FLASK_DEBUG") == "1", threaded=True)
