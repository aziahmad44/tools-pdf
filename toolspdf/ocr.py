"""OCR: tambahkan lapisan teks tak terlihat pada PDF hasil scan.

Mesin Tesseract sudah menyatu di PyMuPDF; yang dibutuhkan hanya file data bahasa
(*.traineddata) di folder `tessdata/`, di TESSDATA_PREFIX, atau dari instalasi Tesseract.
"""
import os
import unicodedata
from functools import lru_cache
from pathlib import Path

import pymupdf

from .common import Result, ToolError, open_pdf, save_pdf, selected_pages
from .render import render_page

LANGUAGE_NAMES = {"ind": "Indonesia", "eng": "Inggris"}
LOCAL_TESSDATA = Path(__file__).resolve().parent.parent / "tessdata"
MAX_OCR_PAGES = int(os.environ.get("MAX_OCR_PAGES", "100"))
OCR_DPI = 300
# Halaman dengan teks lebih sedikit dari ini dianggap hasil scan.
TEXT_THRESHOLD = 20
# Font bawaan PDF hanya memuat Latin-1; tanda baca "pintar" disederhanakan.
PLAIN = str.maketrans({"‘": "'", "’": "'", "“": '"', "”": '"', "–": "-", "—": "-", "•": "·", "…": "..."})


@lru_cache(maxsize=1)
def find_tessdata():
    """Kembalikan (folder, bahasa_tersedia), atau (None, ()) bila data bahasa tidak ada."""
    candidates = [os.environ.get("TESSDATA_PREFIX"), LOCAL_TESSDATA]
    try:
        candidates.append(pymupdf.get_tessdata())
    except Exception:  # tidak ada instalasi Tesseract di sistem
        pass
    for candidate in candidates:
        if not candidate:
            continue
        folder = Path(candidate)
        found = tuple(code for code in LANGUAGE_NAMES if (folder / f"{code}.traineddata").is_file())
        if found:
            return str(folder), found
    return None, ()


def language_choices():
    available = find_tessdata()[1]
    choices = [{"value": code, "label": LANGUAGE_NAMES[code]} for code in available]
    if len(available) > 1:
        choices.insert(0, {"value": "+".join(available), "label": "Keduanya"})
    return choices


def _recognize(page, language, tessdata):
    """Baca halaman sebagai gambar; hasil: daftar (kotak, kata) dalam koordinat yang terlihat."""
    pix = render_page(page, OCR_DPI)
    with pymupdf.open("pdf", pix.pdfocr_tobytes(language=language, tessdata=tessdata)) as scanned:
        result = scanned[0]
        scale = pymupdf.Matrix(page.rect.width / result.rect.width,
                               page.rect.height / result.rect.height)
        return [(pymupdf.Rect(word[:4]) * scale, word[4], word[5], word[6])
                for word in result.get_text("words")]


def _add_text_layer(page, words):
    """Tulis kata-kata sebagai teks tak terlihat tepat di atas posisinya pada gambar."""
    page.wrap_contents()
    font = pymupdf.Font("helv")
    for box, text, *_ in words:
        text = unicodedata.normalize("NFKC", text.translate(PLAIN))
        length = font.text_length(text, fontsize=1)
        if not length or box.width <= 0 or box.height <= 0:
            continue
        size = box.height * 0.85
        origin = pymupdf.Point(box.x0, box.y1 - box.height * 0.2) * page.derotation_matrix
        # Lebarkan atau sempitkan teks supaya pas dengan lebar kata aslinya.
        stretch = box.width / (length * size)
        horizontal = page.rotation in (0, 180)
        matrix = pymupdf.Matrix(stretch, 1) if horizontal else pymupdf.Matrix(1, stretch)
        page.insert_text(origin, text, fontsize=size, fontname="helv", rotate=page.rotation,
                         morph=(origin, matrix), render_mode=3)


def add_text_to_page(page, language, tessdata):
    """OCR satu halaman dan tempelkan teksnya; kembalikan daftar kata yang terbaca."""
    words = _recognize(page, language, tessdata)
    _add_text_layer(page, words)
    return words


def _as_lines(words):
    lines = {}
    for _, text, block, line in words:
        lines.setdefault((block, line), []).append(text)
    return "\n".join(" ".join(parts) for parts in lines.values())


def ocr_pdf(files, options, workdir):
    tessdata, available = find_tessdata()
    if not tessdata:
        raise ToolError("Data bahasa OCR belum terpasang di server.")
    language = options.get("language") or "+".join(available)
    if not set(language.split("+")) <= set(available):
        raise ToolError("Bahasa OCR itu belum terpasang di server.")
    force = options.get("mode") == "all"
    as_text = options.get("output") == "txt"
    upload = files[0]

    with open_pdf(upload) as doc:
        pages = selected_pages(options.get("ranges"), doc.page_count)
        targets = {i for i in pages
                   if force or len(doc[i].get_text().strip()) < TEXT_THRESHOLD}
        if len(targets) > MAX_OCR_PAGES:
            raise ToolError(f"Maksimal {MAX_OCR_PAGES} halaman sekali OCR. "
                            "Isi kolom Halaman atau pisahkan PDF dulu.")
        if not targets and not as_text:
            raise ToolError("Semua halaman sudah punya teks, jadi tidak perlu OCR. "
                            "Pilih “Semua halaman” bila tetap ingin membacanya ulang.")

        texts, word_count = [], 0
        for index in sorted(pages):
            page = doc[index]
            if index not in targets:
                texts.append(page.get_text(sort=True).strip())
                continue
            words = _recognize(page, language, tessdata)
            word_count += len(words)
            texts.append(_as_lines(words))
            if not as_text:
                _add_text_layer(page, words)

        if targets and not word_count:
            raise ToolError("Tidak ada teks yang terbaca. Pastikan scan cukup tajam dan tidak miring.")
        notes = [f"{len(targets)} halaman dibaca OCR, {word_count} kata dikenali."]
        skipped = len(pages) - len(targets)
        if skipped:
            notes.append(f"{skipped} halaman sudah punya teks dan tidak dibaca ulang.")

        if as_text:
            path = workdir / "hasil.txt"
            path.write_text("\n\n\f\n".join(texts), encoding="utf-8")
            return Result(path, f"{upload.stem}_ocr.txt", notes)
        path = save_pdf(doc, workdir / "hasil.pdf")
    return Result(path, f"{upload.stem}_ocr.pdf", notes)
