"""Konversi ke PDF (gambar, Office) dan dari PDF (gambar, Word, Excel, PowerPoint, teks)."""
import io
import json
import logging
import os
import shutil
import subprocess
from functools import lru_cache
from pathlib import Path

import pymupdf
from PIL import Image, ImageOps

from . import msoffice, ocr
from .common import Result, ToolError, open_pdf, save_pdf, selected_pages, to_int, zip_files
from .layout import read_page
from .render import render_page
from .to_excel import ExcelWriter
from .to_powerpoint import PowerPointWriter
from .to_word import WordWriter

log = logging.getLogger(__name__)
OFFICE_TIMEOUT = 180
MAX_CONVERT_PAGES = 300
PAPER = {"a4": (595.28, 841.89), "letter": (612, 792)}


# ---------------------------------------------------------------- ke PDF

@lru_cache(maxsize=1)
def find_office():
    """Cari LibreOffice. Bisa dipaksa lewat variabel lingkungan SOFFICE_PATH."""
    candidates = [os.environ.get("SOFFICE_PATH"), shutil.which("soffice"),
                  shutil.which("libreoffice")]
    for root in (os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)")):
        if root:
            candidates.append(str(Path(root) / "LibreOffice" / "program" / "soffice.exe"))
    candidates.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            path = Path(candidate)
            # Di Windows, soffice.com menunggu proses selesai; soffice.exe tidak selalu.
            console = path.with_suffix(".com")
            return str(console if path.suffix.lower() == ".exe" and console.is_file() else path)
    return None


# Nama filter ekspor LibreOffice menurut jenis dokumen.
PDF_FILTERS = {
    ".doc": "writer_pdf_Export", ".docx": "writer_pdf_Export", ".odt": "writer_pdf_Export",
    ".rtf": "writer_pdf_Export", ".xls": "calc_pdf_Export", ".xlsx": "calc_pdf_Export",
    ".ods": "calc_pdf_Export", ".csv": "calc_pdf_Export", ".ppt": "impress_pdf_Export",
    ".pptx": "impress_pdf_Export", ".odp": "impress_pdf_Export",
}


def _export_filter(suffix):
    """Ekspor tanpa menurunkan resolusi gambar, dengan bookmark dari judul dokumen."""
    settings = {
        "ReduceImageResolution": ("boolean", "false"),
        "Quality": ("long", "95"),
        "ExportBookmarks": ("boolean", "true"),
    }
    data = {key: {"type": kind, "value": value} for key, (kind, value) in settings.items()}
    return f"pdf:{PDF_FILTERS[suffix]}:{json.dumps(data, separators=(',', ':'))}"


def office_available(suffixes):
    """True bila ada mesin yang bisa mengonversi salah satu jenis file ini."""
    return bool(find_office()) or any(msoffice.app_for(suffix) for suffix in suffixes)


def _libreoffice(upload, workdir):
    soffice = find_office()
    outdir = workdir / "office"
    outdir.mkdir(exist_ok=True)
    # Profil terpisah per permintaan supaya konversi bersamaan tidak saling mengunci.
    profile = (workdir / "profil").resolve().as_uri()
    command = [soffice, f"-env:UserInstallation={profile}", "--headless", "--norestore",
               "--convert-to", _export_filter(upload.path.suffix.lower()),
               "--outdir", str(outdir), str(upload.path)]
    try:
        subprocess.run(command, capture_output=True, timeout=OFFICE_TIMEOUT, check=False)
    except subprocess.TimeoutExpired:
        raise ToolError(f"Konversi “{upload.name}” terlalu lama dan dihentikan.") from None
    produced = outdir / f"{upload.path.stem}.pdf"
    if not produced.is_file():
        raise ToolError(f"“{upload.name}” gagal dikonversi. Pastikan file tidak rusak atau dikunci.")
    return produced


def _convert_office(upload, workdir):
    """Kembalikan (file PDF, nama mesin). Microsoft Office dulu, LibreOffice sebagai cadangan."""
    app = msoffice.app_for(upload.path.suffix)
    if app:
        target = workdir / f"{upload.path.stem}_ms.pdf"
        try:
            msoffice.export_pdf(upload.path, target)
            return target, f"Microsoft {app}"
        except msoffice.MsOfficeError as error:
            log.warning("Microsoft %s gagal: %s", app, error)
            if not find_office():
                raise ToolError(f"“{upload.name}” gagal dikonversi oleh Microsoft {app}. "
                                "Pastikan file tidak rusak atau dikunci.") from None
    elif not find_office():
        raise ToolError("Server belum punya Microsoft Office atau LibreOffice untuk file ini.")
    return _libreoffice(upload, workdir), "LibreOffice"


def office_to_pdf(files, options, workdir):
    converted, engines = [], []
    for number, upload in enumerate(files, 1):
        produced, engine = _convert_office(upload, workdir)
        target = workdir / f"{upload.stem[:60]}_{number:02d}.pdf"
        shutil.move(produced, target)
        converted.append(target)
        if engine not in engines:
            engines.append(engine)

    note = f"Dikonversi dengan {' dan '.join(engines)}."
    if len(converted) == 1:
        return Result(converted[0], f"{files[0].stem}.pdf", [note])
    archive = zip_files(converted, workdir / "hasil.zip")
    return Result(archive, "dokumen_pdf.zip", [f"{len(converted)} file dikonversi.", note])


def images_to_pdf(files, options, workdir):
    paper = options.get("paper", "a4")
    orientation = options.get("orientation", "auto")
    margin = {"none": 0, "small": 20, "large": 48}.get(options.get("margin"), 0)

    out = pymupdf.open()
    for upload in files:
        try:
            with Image.open(upload.path) as source:
                upright = source.getexif().get(0x0112, 1) == 1
                if source.format == "JPEG" and upright and source.mode in ("RGB", "L"):
                    source.load()
                    data, (width, height) = upload.path.read_bytes(), source.size
                else:
                    image = ImageOps.exif_transpose(source)
                    if image.mode in ("RGBA", "LA") or "transparency" in image.info:
                        image = image.convert("RGBA")
                        canvas = Image.new("RGB", image.size, "white")
                        canvas.paste(image, mask=image.getchannel("A"))
                        image = canvas
                    elif image.mode != "L":
                        image = image.convert("RGB")
                    buffer = io.BytesIO()
                    if source.format == "JPEG":
                        image.save(buffer, "JPEG", quality=95)
                    else:
                        image.save(buffer, "PNG")
                    data, (width, height) = buffer.getvalue(), image.size
        except (OSError, ValueError, Image.DecompressionBombError):
            raise ToolError(f"“{upload.name}” bukan gambar yang bisa dibaca, atau terlalu besar.") from None

        if paper == "fit":
            # 96 dpi: ukuran halaman mengikuti gambar seperti tampil di layar.
            page_w, page_h = width * 0.75 + margin * 2, height * 0.75 + margin * 2
        else:
            page_w, page_h = PAPER.get(paper, PAPER["a4"])
            landscape = orientation == "landscape" or (orientation == "auto" and width > height)
            if landscape:
                page_w, page_h = page_h, page_w
        page = out.new_page(width=page_w, height=page_h)
        box = pymupdf.Rect(margin, margin, page_w - margin, page_h - margin)
        page.insert_image(box, stream=data, keep_proportion=True)

    path = save_pdf(out, workdir / "hasil.pdf")
    out.close()
    name = f"{files[0].stem}.pdf" if len(files) == 1 else "gambar.pdf"
    return Result(path, name, [f"{len(files)} gambar menjadi {len(files)} halaman."])


# ---------------------------------------------------------------- dari PDF

def pdf_to_images(files, options, workdir):
    upload = files[0]
    fmt = "png" if options.get("format") == "png" else "jpg"
    dpi = to_int(options.get("dpi"), 150, 72, 300)
    outputs = []
    with open_pdf(upload) as doc:
        for index in selected_pages(options.get("ranges"), doc.page_count):
            path = workdir / f"{upload.stem[:60]}_hal-{index + 1:03d}.{fmt}"
            pix = render_page(doc[index], dpi)
            if fmt == "jpg":
                pix.save(path, jpg_quality=92)
            else:
                pix.save(path)
            outputs.append(path)
    if len(outputs) == 1:
        return Result(outputs[0], outputs[0].name)
    archive = zip_files(outputs, workdir / "gambar.zip")
    return Result(archive, f"{upload.stem}_{fmt}.zip", [f"{len(outputs)} gambar dibuat."])


def _layouts(doc):
    """Baca halaman satu per satu; halaman scan di-OCR selama masih dalam batas."""
    if doc.page_count > MAX_CONVERT_PAGES:
        raise ToolError(f"Maksimal {MAX_CONVERT_PAGES} halaman sekali konversi. Pisahkan PDF dulu.")
    recognized = 0
    for number in range(doc.page_count):
        layout = read_page(doc, number, use_ocr=recognized < ocr.MAX_OCR_PAGES)
        recognized += layout.scanned
        yield layout


def _has_text(layout):
    return bool(layout.all_rows or layout.rotated)


def _scan_notes(scanned, with_text):
    if not scanned:
        return []
    if with_text:
        return [f"{scanned} halaman hasil scan dibaca dengan OCR. Periksa ejaannya."]
    return [f"{scanned} halaman hasil scan tetap berupa gambar karena teksnya tidak terbaca."]


def pdf_to_text(files, options, workdir):
    upload = files[0]
    pages = []
    with open_pdf(upload) as doc:
        for layout in _layouts(doc):
            lines = []
            for row in layout.all_rows:
                line = ""
                for segment in row.segments:
                    # Posisi mendatar dipertahankan dengan spasi.
                    column = int(segment.x0 / 4.5)
                    line += " " * max(column - len(line), 1 if line else 0) + segment.text
                lines.append(line.rstrip())
            lines += [item.text for item in layout.rotated]
            pages.append("\n".join(lines))
    if not any(page.strip() for page in pages):
        raise ToolError("Tidak ada teks di PDF ini. Kalau ini hasil scan, jalankan alat OCR PDF dulu.")
    # Buang indentasi kiri yang sama di semua baris.
    lines = [line for page in pages for line in page.splitlines() if line.strip()]
    margin = min(len(line) - len(line.lstrip(" ")) for line in lines)
    pages = ["\n".join(line[margin:] for line in page.splitlines()) for page in pages]
    path = workdir / "hasil.txt"
    path.write_text("\n\n\f\n".join(pages), encoding="utf-8")
    return Result(path, f"{upload.stem}.txt")


def pdf_to_word(files, options, workdir):
    upload = files[0]
    writer = WordWriter()
    scanned = unread = 0
    with open_pdf(upload) as doc:
        for number, layout in enumerate(_layouts(doc), 1):
            writer.add_page(layout, number == doc.page_count)
            scanned += layout.scanned
            unread += layout.scanned and not _has_text(layout)
    path = workdir / "hasil.docx"
    writer.save(path)
    notes = _scan_notes(scanned - unread, True) + _scan_notes(unread, False)
    return Result(path, f"{upload.stem}.docx", notes)


def pdf_to_excel(files, options, workdir):
    upload = files[0]
    writer = ExcelWriter()
    scanned = 0
    found_text = False
    with open_pdf(upload) as doc:
        for number, layout in enumerate(_layouts(doc), 1):
            writer.add_page(layout, number)
            found_text = found_text or _has_text(layout)
            scanned += layout.scanned and _has_text(layout)
    if not found_text:
        raise ToolError("Tidak ada teks atau tabel di PDF ini. Kalau hasil scan, jalankan OCR PDF dulu.")
    path = workdir / "hasil.xlsx"
    writer.save(path)
    notes = ["Satu lembar per halaman, kolom mengikuti posisi teks."]
    if writer.tables:
        notes.append(f"{writer.tables} tabel bergaris dikenali.")
    return Result(path, f"{upload.stem}.xlsx", notes + _scan_notes(scanned, True))


def pdf_to_powerpoint(files, options, workdir):
    upload = files[0]
    writer = None
    scanned = unread = 0
    with open_pdf(upload) as doc:
        for layout in _layouts(doc):
            writer = writer or PowerPointWriter(layout.width, layout.height)
            writer.add_page(layout)
            scanned += layout.scanned
            unread += layout.scanned and not _has_text(layout)
        count = doc.page_count
    path = workdir / "hasil.pptx"
    writer.save(path)
    notes = [f"{count} slide dengan teks, gambar, dan bentuk yang bisa diedit."]
    return Result(path, f"{upload.stem}.pptx",
                  notes + _scan_notes(scanned - unread, True) + _scan_notes(unread, False))
