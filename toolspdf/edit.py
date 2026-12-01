"""Watermark dan nomor halaman."""
import pymupdf

from .common import Result, ToolError, open_pdf, save_pdf, selected_pages, to_int

COLORS = {
    "gray": (0.45, 0.45, 0.45),
    "red": (0.8, 0.12, 0.12),
    "blue": (0.12, 0.25, 0.8),
    "black": (0, 0, 0),
}


def _write(page, point, text, size, color, opacity=1.0, angle=0, font="helv"):
    """Tulis teks memakai koordinat yang terlihat di layar, termasuk pada halaman berotasi."""
    origin = pymupdf.Point(point) * page.derotation_matrix
    morph = None
    if angle:
        center_visual = pymupdf.Point(page.rect.width / 2, page.rect.height / 2)
        morph = (center_visual * page.derotation_matrix, pymupdf.Matrix(angle))
    page.insert_text(origin, text, fontsize=size, fontname=font, color=color,
                     fill_opacity=opacity, rotate=page.rotation, morph=morph, overlay=True)


def _check_latin(text):
    try:
        text.encode("cp1252")
    except UnicodeEncodeError:
        raise ToolError("Teks hanya mendukung huruf Latin, tanpa emoji atau aksara lain.") from None


def watermark(files, options, workdir):
    upload = files[0]
    text = (options.get("text") or "").strip()
    if not text:
        raise ToolError("Isi teks watermark dulu.")
    if len(text) > 80:
        raise ToolError("Teks watermark maksimal 80 karakter.")
    _check_latin(text)
    opacity = to_int(options.get("opacity"), 25, 5, 100) / 100
    color = COLORS.get(options.get("color"), COLORS["gray"])
    position = options.get("position", "diagonal")

    with open_pdf(upload) as doc:
        pages = selected_pages(options.get("ranges"), doc.page_count)
        for index in pages:
            page = doc[index]
            width, height = page.rect.width, page.rect.height
            unit = pymupdf.get_text_length(text, fontname="hebo", fontsize=1)
            if position == "diagonal":
                size = min(width * 0.85 / unit, 110)
                x, y = (width - unit * size) / 2, height / 2 + size * 0.35
                _write(page, (x, y), text, size, color, opacity, angle=45, font="hebo")
            else:
                size = min(width * 0.7 / unit, 48)
                x = (width - unit * size) / 2
                y = {"top": size + 24, "bottom": height - 30}.get(position, height / 2 + size * 0.35)
                _write(page, (x, y), text, size, color, opacity, font="hebo")
        path = save_pdf(doc, workdir / "hasil.pdf")
    return Result(path, f"{upload.stem}_watermark.pdf", [f"Watermark dipasang di {len(pages)} halaman."])


def page_numbers(files, options, workdir):
    upload = files[0]
    position = options.get("position", "bottom-center")
    pattern = {"n": "{n}", "n-of-total": "{n} / {total}", "page-n": "Halaman {n}"}.get(
        options.get("format"), "{n}")
    start = to_int(options.get("start"), 1, 0, 100000)
    size = to_int(options.get("size"), 11, 6, 36)
    margin = 28

    with open_pdf(upload) as doc:
        pages = selected_pages(options.get("ranges"), doc.page_count)
        total = start + len(pages) - 1
        for offset, index in enumerate(sorted(pages)):
            page = doc[index]
            width, height = page.rect.width, page.rect.height
            label = pattern.format(n=start + offset, total=total)
            length = pymupdf.get_text_length(label, fontname="helv", fontsize=size)
            vertical, _, horizontal = position.partition("-")
            x = {"left": margin, "right": width - margin - length}.get(horizontal, (width - length) / 2)
            y = margin + size if vertical == "top" else height - margin
            _write(page, (x, y), label, size, COLORS["black"])
        path = save_pdf(doc, workdir / "hasil.pdf")
    return Result(path, f"{upload.stem}_bernomor.pdf", [f"{len(pages)} halaman diberi nomor."])
