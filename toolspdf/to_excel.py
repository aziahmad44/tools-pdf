"""Tulis tata letak PDF ke .xlsx: satu lembar per halaman, kolom mengikuti posisi teks."""
import io
import re

from openpyxl import Workbook
from openpyxl.drawing.image import Image as SheetImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SNAP = 9            # tepi kiri yang berjarak kurang dari ini dianggap satu kolom
POINTS_PER_CHAR = 5.6
THIN = Side(style="thin", color="BFBFBF")
PIXELS = 96 / 72


def cell_value(value):
    """Kembalikan (nilai, format angka). Yang meragukan tetap teks, tidak pernah rumus."""
    text = value.strip()
    if re.fullmatch(r"-?(0|[1-9]\d{0,10})", text):
        return int(text), None
    if re.fullmatch(r"-?(0|[1-9]\d{0,10})\.\d{1,2}", text):
        decimals = len(text.split(".")[1])
        return float(text), "0." + "0" * decimals
    # Angka gaya Indonesia dengan minimal dua titik ribuan, mis. 4.060.927 atau 1.250.000,50
    if re.fullmatch(r"-?[1-9]\d{0,2}(\.\d{3}){2,}(,\d{1,2})?", text):
        number = float(text.replace(".", "").replace(",", "."))
        return (number, "#,##0.00") if "," in text else (int(number), "#,##0")
    return text, None


def _columns(layout):
    """Posisi x awal setiap kolom lembar."""
    edges = [edge for table in layout.tables for edge in table.columns[:-1]]
    starts = sorted([s.x0 for row in layout.rows for s in row.segments] + edges)
    columns = []
    for x in starts:
        if not columns or x - columns[-1] > SNAP:
            columns.append(x)
    return columns or [0.0]


def _column_of(columns, x):
    index = 0
    for number, start in enumerate(columns):
        if x >= start - SNAP / 2 - 0.5:
            index = number
    return index + 1


def _background(layout, x, y):
    """Warna bidang terkecil di bawah titik, agar teks putih tetap terbaca."""
    best = None
    for shape in layout.shapes:
        x0, y0, x1, y1 = shape.box
        if shape.fill and shape.fill != "FFFFFF" and x0 <= x <= x1 and y0 <= y <= y1 and y1 - y0 > 4:
            area = (x1 - x0) * (y1 - y0)
            if best is None or area < best[0]:
                best = (area, shape.fill)
    return best[1] if best else None


class ExcelWriter:
    def __init__(self):
        self.book = Workbook()
        self.book.remove(self.book.active)
        self.tables = 0

    def _write(self, sheet, layout, row, column, segments, baseline, numeric=True):
        cell = sheet.cell(row, column)
        text = " ".join(s.text for s in segments).strip()
        if cell.value is not None:
            text = f"{cell.value} {text}"
        value, number_format = cell_value(text) if numeric else (text, None)
        cell.value = value
        if isinstance(value, str):
            cell.data_type = "s"     # teks berawalan "=" tidak boleh dijalankan sebagai rumus
        if number_format:
            cell.number_format = number_format
        style = segments[0].runs[0].style
        fill = _background(layout, segments[0].x0 + 1, baseline - style.size * 0.3)
        color = style.color
        if not fill and all(int(color[i:i + 2], 16) > 225 for i in (0, 2, 4)):
            color = "000000"
        cell.font = Font(name=style.font, size=style.size, bold=style.bold, italic=style.italic,
                         underline="single" if style.underline else None, color=color)
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
        return cell

    def add_page(self, layout, number):
        sheet = self.book.create_sheet(f"Hal {number}")
        sheet.sheet_view.showGridLines = False
        columns = _columns(layout)
        edges = columns + [max(layout.width, columns[-1] + 60)]
        if columns[0] > SNAP:
            sheet.page_setup.horizontalCentered = True
        for index, (a, b) in enumerate(zip(edges, edges[1:]), 1):
            sheet.column_dimensions[get_column_letter(index)].width = max((b - a) / POINTS_PER_CHAR, 1.5)

        entries = [(row.baseline - row.size, "row", row) for row in layout.rows]
        for table in layout.tables:
            entries += [(top, "table", (table, top, bottom, cells)) for top, bottom, cells in table.lines]
        entries.sort(key=lambda entry: entry[0])

        positions = []      # (posisi y, nomor baris lembar) untuk menempatkan gambar
        for line, (top, kind, item) in enumerate(entries, 1):
            following = entries[line][0] if line < len(entries) else None
            positions.append((top, line))
            if kind == "row":
                gap = following - top if following else item.size * 1.3
                sheet.row_dimensions[line].height = max(item.size * 1.3, min(gap, 60))
                for segment in item.segments:
                    column = _column_of(columns, segment.x0)
                    cell = self._write(sheet, layout, line, column, [segment], item.baseline)
                    cell.alignment = Alignment(vertical="top")
                continue
            table, row_top, bottom, cells = item
            height = max(bottom - row_top, 12)
            for source in cells:
                first = _column_of(columns, table.columns[source.column])
                last = max(_column_of(columns, table.columns[source.column + source.span] - SNAP), first)
                for column in range(first, last + 1):
                    sheet.cell(line, column).border = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
                if source.rows:
                    segments = [s for row in source.rows for s in row.segments]
                    cell = self._write(sheet, layout, line, first, segments, source.rows[0].baseline)
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    height = max(height, len(source.rows) * source.rows[0].size * 1.3)
                if last > first:
                    sheet.merge_cells(start_row=line, end_row=line, start_column=first, end_column=last)
            sheet.row_dimensions[line].height = height
        self.tables += len(layout.tables)

        for item in layout.rotated:
            line = len(entries) + 1
            sheet.cell(line, 1, item.text).data_type = "s"

        for picture in layout.pictures:
            x0, y0, x1, y1 = picture.box
            if (x1 - x0) * (y1 - y0) > layout.width * layout.height * 0.85:
                continue
            image = SheetImage(io.BytesIO(picture.data))
            image.width, image.height = (x1 - x0) * PIXELS, (y1 - y0) * PIXELS
            row = next((n for top, n in reversed(positions) if top <= y0), 1)
            sheet.add_image(image, f"{get_column_letter(_column_of(columns, x0))}{row}")

        sheet.page_setup.orientation = "landscape" if layout.width > layout.height else "portrait"
        sheet.page_setup.fitToWidth = sheet.page_setup.fitToHeight = 1   # satu halaman PDF, satu lembar cetak
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_margins.left = sheet.page_margins.right = 0.3

    def save(self, path):
        self.book.save(path)
