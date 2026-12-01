"""Baca tata letak halaman PDF: teks per baris, gambar, garis/bidang, dan tabel.

Semua koordinat dalam poin, mengikuti tampilan halaman (rotasi sudah diterapkan).
Model ini dipakai bersama oleh konversi ke Word, PowerPoint, Excel, dan teks.
"""
import io
import math
import re
import unicodedata
from dataclasses import dataclass, field, replace

import pymupdf
from PIL import Image

from . import ocr

MAX_SHAPES = 700          # halaman dengan vektor lebih banyak digambar sebagai satu latar
TEXT_FLAGS = pymupdf.TEXT_PRESERVE_WHITESPACE | pymupdf.TEXT_MEDIABOX_CLIP
CONTROL_CHARS = re.compile(r"[\x00-\x08\x0b-\x1f\ud800-\udfff￾￿]")


@dataclass(frozen=True)
class Style:
    font: str
    size: float
    bold: bool = False
    italic: bool = False
    underline: bool = False
    color: str = "000000"
    raise_by: float = 0.0   # superskrip/subskrip relatif terhadap garis dasar baris


@dataclass
class Run:
    text: str
    style: Style
    spacing: float = 0.0    # jarak tambahan setelah tiap huruf (poin)


@dataclass
class Segment:
    """Potongan teks yang menyambung; jeda lebar memisahkan segmen."""
    x0: float
    x1: float
    runs: list

    @property
    def text(self):
        return "".join(run.text for run in self.runs)


@dataclass
class Row:
    baseline: float
    size: float
    segments: list

    @property
    def x0(self):
        return self.segments[0].x0

    @property
    def x1(self):
        return self.segments[-1].x1


@dataclass
class Picture:
    box: tuple
    data: bytes


@dataclass
class Shape:
    box: tuple
    paths: list             # [[("M", p), ("L", p), ("C", p1, p2, p3), ("Z",)], ...]
    fill: str | None
    stroke: str | None
    width: float
    fill_alpha: float = 1.0
    stroke_alpha: float = 1.0


@dataclass
class Cell:
    column: int
    span: int
    box: tuple
    rows: list = field(default_factory=list)


@dataclass
class Table:
    box: tuple
    columns: list           # posisi x batas kolom
    lines: list             # [(atas, bawah, [Cell, ...]), ...]


@dataclass
class Rotated:
    """Teks miring atau vertikal (misalnya watermark)."""
    text: str
    center: tuple
    length: float
    angle: float            # derajat searah jarum jam
    style: Style


@dataclass
class PageLayout:
    width: float
    height: float
    rows: list              # teks di luar tabel
    pictures: list
    shapes: list
    tables: list
    scanned: bool = False
    rotated: list = field(default_factory=list)

    @property
    def all_rows(self):
        inside = [row for t in self.tables for _, _, cells in t.lines for c in cells for row in c.rows]
        return sorted(self.rows + inside, key=lambda r: (r.baseline, r.x0))


# ---------------------------------------------------------------- font

KNOWN_FONTS = {
    "arial": "Arial", "arialmt": "Arial", "arialnarrow": "Arial Narrow",
    "helvetica": "Arial", "helv": "Arial", "helveticaneue": "Helvetica Neue",
    "times": "Times New Roman", "timesroman": "Times New Roman",
    "timesnewroman": "Times New Roman", "timesnewromanps": "Times New Roman",
    "courier": "Courier New", "couriernew": "Courier New", "couriernewps": "Courier New",
    "calibri": "Calibri", "cambria": "Cambria", "verdana": "Verdana", "tahoma": "Tahoma",
    "segoeui": "Segoe UI", "wingdings": "Wingdings", "symbol": "Symbol",
    "bookantiqua": "Book Antiqua", "centurygothic": "Century Gothic",
    "trebuchetms": "Trebuchet MS", "comicsansms": "Comic Sans MS", "georgia": "Georgia",
}
STYLE_WORDS = re.compile(
    r"(?i)[-,]?(bold|italic|oblique|regular|roman|semibold|demibold|light|medium|black|heavy|book)+(mt)?$")


def font_name(raw: str) -> str:
    """"BCDEEE+ArialNarrow-Bold" menjadi "Arial Narrow"."""
    name = raw.split("+", 1)[-1]
    family = re.split(r"[-,]", name)[0]
    key = re.sub(r"(?i)(psmt|ps|mt)$", "", family).lower().replace(" ", "")
    key = re.sub(r"(bold|italic|oblique|regular)+$", "", key) or key
    if key in KNOWN_FONTS:
        return KNOWN_FONTS[key]
    if key.startswith("wingdings"):
        return "Wingdings"
    family = STYLE_WORDS.sub("", re.sub(r"(PSMT|PS|MT)$", "", family)) or family
    return re.sub(r"(?<=[a-z])(?=[A-Z])", " ", family).strip() or "Arial"


def _style(span, size):
    name = span["font"].lower()
    # Teks transparan diwakili warna yang dipudarkan ke arah putih.
    alpha = span.get("alpha", 255) / 255 or 1
    rgb = span["color"] & 0xFFFFFF
    color = "".join(f"{round(255 - (255 - (rgb >> shift & 255)) * alpha):02X}" for shift in (16, 8, 0))
    return Style(
        font=font_name(span["font"]), size=size,
        bold=bool(span["flags"] & pymupdf.TEXT_FONT_BOLD) or "bold" in name,
        italic=bool(span["flags"] & pymupdf.TEXT_FONT_ITALIC) or "italic" in name or "oblique" in name,
        color=color,
    )


# ---------------------------------------------------------------- teks

@dataclass
class Char:
    text: str
    x0: float
    x1: float
    y: float
    style: Style


def _angle(direction, matrix):
    vector = pymupdf.Point(direction) * matrix - pymupdf.Point(0, 0) * matrix
    return math.degrees(math.atan2(vector.y, vector.x))


def _chars(page, include_invisible, rotated):
    matrix = page.rotation_matrix
    seen = set()
    for block in page.get_text("rawdict", flags=TEXT_FLAGS)["blocks"]:
        for line in block.get("lines", []):
            angle = _angle(line["dir"], matrix)
            if abs(angle) > 2:
                item = _rotated_line(line, angle, matrix, include_invisible)
                if item:
                    rotated.append(item)
                continue
            for span in line["spans"]:
                if span.get("alpha", 255) == 0 and not include_invisible:
                    continue
                style = _style(span, round(span["size"] * 2) / 2 or 1)
                for char in span["chars"]:
                    text = char["c"]
                    if CONTROL_CHARS.match(text):
                        continue
                    if text in "\t\xa0":
                        text = " "
                    elif "ﬀ" <= text <= "ﬆ":
                        text = unicodedata.normalize("NFKC", text)
                    box = (pymupdf.Rect(char["bbox"]) * matrix).normalize()
                    origin = pymupdf.Point(char["origin"]) * matrix
                    # Teks tebal tiruan digambar dua kali di tempat yang sama.
                    key = (text, round(origin.x), round(origin.y))
                    if key in seen:
                        continue
                    seen.add(key)
                    current = style
                    # Simbol yang sudah diterjemahkan ke Unicode tidak cocok lagi dengan font simbol.
                    if style.font in ("Wingdings", "Symbol") and 0x100 <= ord(text[0]) < 0xE000:
                        current = replace(style, font="Segoe UI Symbol")
                    yield Char(text, box.x0, box.x1, origin.y, current)


def _rotated_line(line, angle, matrix, include_invisible):
    spans = [s for s in line["spans"] if include_invisible or s.get("alpha", 255) != 0]
    chars = [c for s in spans for c in s["chars"] if not CONTROL_CHARS.match(c["c"])]
    text = "".join(c["c"] for c in chars).strip()
    if not text:
        return None
    # Pusat dan panjang diukur sepanjang arah baca.
    first, last = pymupdf.Rect(chars[0]["bbox"]), pymupdf.Rect(chars[-1]["bbox"])
    center = ((first.tl + first.br) / 2 + (last.tl + last.br) / 2) / 2 * matrix
    box = pymupdf.Rect(line["bbox"])
    size = round(spans[0]["size"] * 2) / 2 or 1
    length = max(math.hypot(box.width, box.height) - size, size)
    return Rotated(text, (center.x, center.y), length, angle, _style(spans[0], size))


def _cluster_rows(chars):
    rows = []
    for char in sorted(chars, key=lambda c: (c.y, c.x0)):
        row = rows[-1] if rows else None
        if row and char.y - row[0].y <= 0.3 * min(char.style.size, row[0].style.size):
            row.append(char)
        else:
            rows.append([char])
    return _merge_columns(rows)


def _merge_columns(rows):
    """Satukan baris dari kolom berbeda yang garis dasarnya hanya selisih sedikit.

    Teks yang tidak berdampingan secara horizontal bisa berada dalam satu baris;
    selisih tingginya disimpan sebagai posisi naik/turun tiap huruf.
    """
    def spans(row):
        result = []
        for c in sorted((c for c in row if c.text.strip()), key=lambda c: c.x0):
            if result and c.x0 - result[-1][1] < c.style.size:
                result[-1][1] = max(result[-1][1], c.x1)
            else:
                result.append([c.x0, c.x1])
        return result

    merged = []
    for row in rows:
        if merged:
            previous = merged[-1]
            size = min(previous[0].style.size, row[0].style.size)
            if (row[0].y - previous[0].y < size * 0.75
                    and not any(a < d + 2 and c < b + 2
                                for a, b in spans(previous) for c, d in spans(row))):
                previous.extend(row)
                continue
        merged.append(row)
    return merged


def _make_segment(chars):
    runs = []
    for index, char in enumerate(chars):
        following = chars[index + 1] if index + 1 < len(chars) else None
        extra = following.x0 - char.x1 if following else 0.0
        if abs(extra) < 0.12 or (char.text != " " and abs(extra) > char.style.size * 0.6):
            extra = 0.0
        extra = round(extra * 10) / 10
        text = char.text
        if len(text) > 1:
            extra = 0.0
        previous = runs[-1] if runs else None
        if previous and previous.style == char.style and previous.spacing == extra:
            previous.text += text
        else:
            runs.append(Run(text, char.style, extra))
    return Segment(chars[0].x0, chars[-1].x1, runs)


def _build_row(chars):
    chars = sorted(chars, key=lambda c: c.x0)
    visible = [c for c in chars if c.text.strip()]
    if not visible:
        return None
    sizes = [c.style.size for c in visible]
    size = max(set(sizes), key=sizes.count)
    baselines = [round(c.y, 1) for c in visible if c.style.size == size]
    baseline = max(set(baselines), key=baselines.count)

    segments, current = [], []
    for char in visible_with_spaces(chars):
        if abs(char.y - baseline) > 0.8:
            style = replace(char.style, raise_by=round((baseline - char.y) * 2) / 2)
            char = Char(char.text, char.x0, char.x1, char.y, style)
        if current and char.text != " ":
            last = next((c for c in reversed(current) if c.text != " "), current[-1])
            gap = char.x0 - last.x1
            if gap > max(char.style.size * 1.1, 7):
                while current and current[-1].text == " ":
                    current.pop()
                segments.append(_make_segment(current))
                current = []
            elif gap > char.style.size * 0.18 and current[-1].text != " ":
                # PDF tanpa karakter spasi: jeda antarkata dijadikan spasi.
                current.append(Char(" ", last.x1, min(last.x1 + char.style.size * 0.25, char.x0),
                                    char.y, last.style))
        if current or char.text != " ":
            current.append(char)
    while current and current[-1].text == " ":
        current.pop()
    if current:
        segments.append(_make_segment(current))
    return Row(baseline, size, segments)


def visible_with_spaces(chars):
    """Buang spasi yang menumpuk di atas huruf lain."""
    result = []
    for char in chars:
        if char.text == " " and result and char.x0 < result[-1].x1 - char.style.size * 0.15:
            continue
        result.append(char)
    return result


# ---------------------------------------------------------------- gambar

def _pictures(doc, page):
    pictures = []
    matrix = page.rotation_matrix
    smasks = {item[0]: item[1] for item in page.get_images(full=True)}
    for info in page.get_image_info(xrefs=True):
        box = (pymupdf.Rect(info["bbox"]) * matrix).normalize()
        visible = box & page.rect
        if visible.is_empty or box.width < 1 or box.height < 1:
            continue
        try:
            xref = info["xref"]
            if xref:
                pix = pymupdf.Pixmap(doc, xref)
                if pix.colorspace is None:      # gambar stensil: ambil hasil render
                    raise ValueError("stencil")
                if pix.colorspace.n != 3:
                    pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                if smasks.get(xref):
                    mask = pymupdf.Pixmap(doc, smasks[xref])
                    if (mask.width, mask.height) != (pix.width, pix.height):
                        mask = pymupdf.Pixmap(mask, pix.width, pix.height, None)
                    if pix.alpha:
                        pix = pymupdf.Pixmap(pix, 0)
                    pix = pymupdf.Pixmap(pix, mask)
                image = Image.open(io.BytesIO(pix.tobytes("png")))
                a, b, c, d = (pymupdf.Matrix(info["transform"]) * matrix)[:4]
                if abs(b) > abs(a):             # gambar diputar 90 atau 270 derajat
                    image = image.transpose(Image.Transpose.ROTATE_270 if b > 0
                                            else Image.Transpose.ROTATE_90)
                    if (c > 0) == (b > 0):
                        image = image.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
                else:
                    if a < 0:
                        image = image.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
                    if d < 0:
                        image = image.transpose(Image.Transpose.FLIP_TOP_BOTTOM)
                data = _encode(image)
            else:
                raise ValueError("inline")
        except Exception:  # format yang tidak bisa diekstrak: potret bagian halaman itu
            pix = page.get_pixmap(clip=visible, dpi=200, alpha=False)
            data, box = pix.tobytes("png"), visible
        pictures.append(Picture(tuple(box), data))
    return pictures


def _encode(image):
    """PNG bila transparan, selain itu pilih yang lebih kecil antara PNG dan JPEG."""
    buffer = io.BytesIO()
    image.save(buffer, "PNG", optimize=False)
    if image.mode == "RGB" and buffer.tell() > 150_000:
        jpeg = io.BytesIO()
        image.save(jpeg, "JPEG", quality=92)
        if jpeg.tell() < buffer.tell():
            return jpeg.getvalue()
    return buffer.getvalue()


# ---------------------------------------------------------------- vektor

def _hex(color):
    if color is None:
        return None
    values = list(color)
    if len(values) == 1:
        values *= 3
    elif len(values) == 4:
        c, m, y, k = values
        values = [(1 - c) * (1 - k), (1 - m) * (1 - k), (1 - y) * (1 - k)]
    return "".join(f"{max(0, min(255, round(v * 255))):02X}" for v in values[:3])


def _path(items, matrix, close):
    paths, current, last = [], [], None

    def move(point):
        nonlocal current, last
        if last is None or abs(last - point) > 0.05:
            if current:
                paths.append(current)
            current = [("M", point)]

    for item in items:
        kind = item[0]
        if kind == "l":
            a, b = item[1] * matrix, item[2] * matrix
            move(a)
            current.append(("L", b))
            last = b
        elif kind == "c":
            a, b, c, d = (p * matrix for p in item[1:5])
            move(a)
            current.append(("C", b, c, d))
            last = d
        elif kind in ("re", "qu"):
            quad = item[1].quad if kind == "re" else item[1]
            points = [p * matrix for p in (quad.ul, quad.ur, quad.lr, quad.ll)]
            if current:
                paths.append(current)
            paths.append([("M", points[0])] + [("L", p) for p in points[1:]] + [("Z",)])
            current, last = [], None
    if current:
        if close:
            current.append(("Z",))
        paths.append(current)
    return paths


def _shapes(page):
    drawings = page.get_drawings()
    matrix = page.rotation_matrix
    shapes = []
    for drawing in drawings:
        fill = _hex(drawing.get("fill")) if "f" in drawing["type"] else None
        stroke = _hex(drawing.get("color")) if "s" in drawing["type"] else None
        if not fill and not stroke:
            continue
        paths = _path(drawing["items"], matrix, drawing.get("closePath"))
        if not paths:
            continue
        points = [p for path in paths for step in path for p in step[1:]]
        box = (min(p.x for p in points), min(p.y for p in points),
               max(p.x for p in points), max(p.y for p in points))
        if box[2] < 0 or box[3] < 0 or box[0] > page.rect.width or box[1] > page.rect.height:
            continue
        white_page = (fill == "FFFFFF" and not stroke and box[2] - box[0] >= page.rect.width * 0.98
                      and box[3] - box[1] >= page.rect.height * 0.98)
        if white_page:
            continue
        shapes.append(Shape(box, paths, fill, stroke, drawing.get("width") or 0.5,
                            drawing.get("fill_opacity") or 1.0, drawing.get("stroke_opacity") or 1.0))
    return shapes


def _background(doc, number):
    """Gambar seluruh vektor sebagai satu latar (teks dan foto dihapus dari salinan)."""
    with pymupdf.open() as copy:
        copy.insert_pdf(doc, from_page=number, to_page=number)
        page = copy[0]
        page.add_redact_annot(page.mediabox)
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_REMOVE,
                              graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
        pix = page.get_pixmap(dpi=150, alpha=True)
        return Picture(tuple(page.rect), pix.tobytes("png"))


def _underlines(rows, shapes):
    """Garis tipis tepat di bawah teks diubah menjadi format garis bawah."""
    remaining = []
    for shape in shapes:
        x0, y0, x1, y1 = shape.box
        used = False
        if y1 - y0 <= 1.6 and x1 - x0 > 4:
            for row in rows:
                if not -0.2 <= y0 - row.baseline <= row.size * 0.28:
                    continue
                for segment in row.segments:
                    overlap = min(x1, segment.x1) - max(x0, segment.x0)
                    if overlap < (x1 - x0) * 0.92 or x0 < segment.x0 - 3 or x1 > segment.x1 + 3:
                        continue
                    _underline_range(segment, x0, x1)
                    used = True
                    break
                if used:
                    break
        if not used:
            remaining.append(shape)
    return remaining


def _underline_range(segment, x0, x1):
    # Posisi huruf diperkirakan sebanding dengan urutannya di dalam segmen.
    total = len(segment.text)
    width = max(segment.x1 - segment.x0, 1)
    start = round((x0 - segment.x0) / width * total)
    end = round((x1 - segment.x0) / width * total)
    if start <= 1:
        start = 0
    if end >= total - 1:
        end = total
    runs, position = [], 0
    for run in segment.runs:
        length = len(run.text)
        cuts = sorted({0, length, max(0, min(length, start - position)),
                       max(0, min(length, end - position))})
        for a, b in zip(cuts, cuts[1:]):
            style = run.style
            if start <= position + a < end:
                style = replace(style, underline=True)
            runs.append(Run(run.text[a:b], style, run.spacing))
        position += length
    segment.runs = runs


# ---------------------------------------------------------------- tabel

def _find_tables(page, chars):
    """Tabel bergaris saja; hasilnya sekaligus memisahkan huruf yang ada di dalamnya."""
    if page.rotation:
        return [], chars
    try:
        found = page.find_tables(strategy="lines_strict").tables
    except Exception:  # deteksi gagal pada sebagian PDF; anggap tidak ada tabel
        return [], chars
    tables = []
    for table in found:
        if table.col_count < 2 or table.row_count < 1 or len(table.cells) < 2:
            continue
        columns = sorted({round(v, 1) for c in table.cells if c for v in (c[0], c[2])})
        merged = [columns[0]]
        for value in columns[1:]:
            if value - merged[-1] > 2:
                merged.append(value)

        def nearest(x, edges=merged):
            return min(range(len(edges)), key=lambda i: abs(edges[i] - x))

        lines = []
        for row in table.rows:
            cells = []
            for box in row.cells:
                if not box:
                    continue
                start, end = nearest(box[0]), nearest(box[2])
                if end > start:
                    cells.append(Cell(start, end - start, tuple(box)))
            if cells:
                top, bottom = row.bbox[1], row.bbox[3]
                lines.append((top, bottom, sorted(cells, key=lambda c: c.column)))
        # Kolom sangat sempit biasanya kotak-kotak hiasan, bukan kolom tabel.
        if any(b - a < 8 for a, b in zip(merged, merged[1:])):
            continue
        if any(_splits_text(chars, cells) for _, _, cells in lines):
            continue
        # Baris yang bertumpuk (sel gabung vertikal) tidak bisa jadi tabel sederhana.
        if not lines or any(b[0] < a[1] - 2 for a, b in zip(lines, lines[1:])):
            continue
        tables.append(Table(tuple(table.bbox), merged, lines))

    # Tabel ditulis mengikuti alur halaman, jadi tidak boleh ada teks di sampingnya.
    tables = [t for t in tables if not any(_beside(c, t) for c in chars if c.text.strip())]
    tables.sort(key=lambda t: t.box[1])

    outside = []
    buckets = {}
    for char in chars:
        point = _middle(char)
        for table in tables:
            cell = next((c for _, _, cells in table.lines for c in cells
                         if c.box[0] <= point[0] < c.box[2] and c.box[1] <= point[1] < c.box[3]), None)
            if cell:
                buckets.setdefault(id(cell), (cell, []))[1].append(char)
                break
        else:
            outside.append(char)
    for cell, inside in buckets.values():
        cell.rows = [row for row in map(_build_row, _cluster_rows(inside)) if row]
    return tables, outside


def _middle(char):
    return (char.x0 + char.x1) / 2, char.y - char.style.size * 0.3


def _beside(char, table):
    x, y = _middle(char)
    x0, y0, x1, y1 = table.box
    return y0 - 1 <= y <= y1 + 1 and not x0 - 1 <= x <= x1 + 1


def _splits_text(chars, cells):
    """True bila batas sel memotong kata yang menyambung."""
    for cell in cells[1:]:
        edge, top, bottom = cell.box[0], cell.box[1], cell.box[3]
        near = [c for c in chars if c.text.strip() and top <= _middle(c)[1] < bottom
                and abs(_middle(c)[0] - edge) < c.style.size]
        left = [c for c in near if _middle(c)[0] < edge]
        right = [c for c in near if _middle(c)[0] >= edge]
        if left and right and min(c.x0 for c in right) - max(c.x1 for c in left) < 2:
            return True
    return False


# ---------------------------------------------------------------- halaman

def read_page(doc, number, use_ocr=True) -> PageLayout:
    page = doc[number]
    pictures = _pictures(doc, page)
    area = abs(page.rect)
    full_image = any(abs(pymupdf.Rect(p.box) & page.rect) > area * 0.85 for p in pictures)
    rotated = []
    chars = list(_chars(page, False, rotated))
    scanned = full_image and len([c for c in chars if c.text.strip()]) < ocr.TEXT_THRESHOLD

    if scanned:
        rotated = []
        chars = list(_chars(page, True, rotated))
        tessdata, languages = ocr.find_tessdata()
        if len(chars) < ocr.TEXT_THRESHOLD and use_ocr and tessdata:
            ocr.add_text_to_page(page, "+".join(languages), tessdata)
            rotated = []
            chars = list(_chars(page, True, rotated))
        if len(chars) >= ocr.TEXT_THRESHOLD:
            # Halaman scan: teks hasil OCR menggantikan gambar halaman.
            pictures = [p for p in pictures if abs(pymupdf.Rect(p.box) & page.rect) <= area * 0.85]
            chars = [Char(c.text, c.x0, c.x1, c.y,
                          Style("Arial", c.style.size, color="000000")) for c in chars]

    shapes = _shapes(page)
    if len(shapes) > MAX_SHAPES:
        pictures.insert(0, _background(doc, number))
        shapes = []
    tables, outside = _find_tables(page, chars)
    rows = [row for row in map(_build_row, _cluster_rows(outside)) if row]
    all_rows = rows + [r for t in tables for _, _, cells in t.lines for c in cells for r in c.rows]
    shapes = _underlines(all_rows, shapes)
    return PageLayout(page.rect.width, page.rect.height, rows, pictures, shapes, tables,
                      scanned, rotated)


def paragraphs(rows):
    """Kelompokkan baris berurutan menjadi paragraf: jarak teratur dan tepi kiri selaras."""
    groups = []
    for row in rows:
        group = groups[-1] if groups else None
        if group:
            last = group[-1]
            leading = row.baseline - last.baseline
            expected = (last.baseline - group[-2].baseline) if len(group) > 1 else None
            hanging = len(last.segments) == 2 and len(group) == 1 and abs(row.x0 - last.segments[1].x0) < 2
            aligned = abs(row.x0 - last.x0) < 2 and len(last.segments) == 1
            if (len(row.segments) == 1 and (aligned or hanging)
                    and abs(row.size - last.size) < 0.6
                    and row.size * 0.95 <= leading <= row.size * 1.75
                    and (expected is None or abs(leading - expected) < 1.2)):
                group.append(row)
                continue
        groups.append([row])
    return groups
