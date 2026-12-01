"""Tulis tata letak PDF ke .pptx: kotak teks, vektor, dan gambar yang bisa diedit."""
import io
from dataclasses import replace

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Emu, Pt

from .drawingml import EMU, properties
from .layout import Row, paragraphs

ASCENT = 0.8
MIN_SIDE, MAX_SIDE = 72, 4000   # batas ukuran slide PowerPoint dalam poin


class PowerPointWriter:
    def __init__(self, width, height):
        self.deck = Presentation()
        fit = min(1.0, MAX_SIDE / max(width, height))
        self.width = max(width * fit, MIN_SIDE)
        self.height = max(height * fit, MIN_SIDE)
        self.deck.slide_width = Emu(int(self.width * EMU))
        self.deck.slide_height = Emu(int(self.height * EMU))
        self.next_id = 1000

    def add_page(self, layout):
        slide = self.deck.slides.add_slide(self.deck.slide_layouts[6])
        # Halaman berukuran lain diskalakan dan diletakkan di tengah.
        scale = min(self.width / layout.width, self.height / layout.height)
        dx = (self.width - layout.width * scale) / 2
        dy = (self.height - layout.height * scale) / 2

        def box(source):
            return (source[0] * scale + dx, source[1] * scale + dy,
                    source[2] * scale + dx, source[3] * scale + dy)

        for shape in layout.shapes:
            self._shape(slide, shape, box(shape.box), scale, dx, dy)
        for picture in layout.pictures:
            x0, y0, x1, y1 = box(picture.box)
            slide.shapes.add_picture(io.BytesIO(picture.data), Emu(int(x0 * EMU)), Emu(int(y0 * EMU)),
                                     Emu(max(int((x1 - x0) * EMU), 1)), Emu(max(int((y1 - y0) * EMU), 1)))
        for lines, leading in self._blocks(layout):
            self._text(slide, lines, leading, scale, dx, dy)
        for item in layout.rotated:
            self._rotated(slide, item, scale, dx, dy)

    @staticmethod
    def _blocks(layout):
        """Pecah halaman menjadi kotak teks: (baris satu segmen, jarak baris)."""
        for group in paragraphs(layout.all_rows):
            first = group[0]
            leading = ((group[-1].baseline - first.baseline) / (len(group) - 1)
                       if len(group) > 1 else first.size * 1.15)
            if len(group) > 1 and len(first.segments) == 2:
                # Daftar dengan nomor menggantung: nomor terpisah, isinya satu kotak.
                yield [Row(first.baseline, first.size, first.segments[:1])], leading
                yield [Row(first.baseline, first.size, first.segments[1:])] + group[1:], leading
            elif all(len(row.segments) == 1 for row in group):
                yield group, leading
            else:
                for row in group:
                    for segment in row.segments:
                        yield [Row(row.baseline, row.size, [segment])], row.size * 1.15

    def _shape(self, slide, shape, box, scale, dx, dy):
        def move(point):
            return type(point)(point.x * scale + dx, point.y * scale + dy)

        paths = [[(step[0], *map(move, step[1:])) for step in path] for path in shape.paths]
        moved = replace(shape, box=box, paths=paths, width=shape.width * scale)
        self.next_id += 1
        element = parse_xml(
            f'<p:sp {nsdecls("p", "a")}><p:nvSpPr><p:cNvPr id="{self.next_id}" name="Bentuk {self.next_id}"/>'
            f'<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{properties(moved)}</p:spPr></p:sp>')
        slide.shapes._spTree.append(element)

    def _frame(self, slide, x, y, width, height):
        shape = slide.shapes.add_textbox(Emu(int(x * EMU)), Emu(int(y * EMU)),
                                         Emu(max(int(width * EMU), 1)), Emu(max(int(height * EMU), 1)))
        frame = shape.text_frame
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        frame.word_wrap = False
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.vertical_anchor = MSO_ANCHOR.TOP
        return shape, frame

    @staticmethod
    def _run(paragraph, text, style, scale, spacing=0.0):
        run = paragraph.add_run()
        run.text = text
        font = run.font
        font.name = style.font
        font.size = Pt(max(style.size * scale, 1))
        font.bold, font.italic, font.underline = style.bold, style.italic, style.underline
        font.color.rgb = RGBColor.from_string(style.color)
        if spacing:
            run._r.get_or_add_rPr().set("spc", str(int(round(spacing * scale * 100))))
        if style.raise_by:
            run._r.get_or_add_rPr().set("baseline", str(int(style.raise_by / style.size * 100000)))

    def _text(self, slide, rows, leading, scale, dx, dy):
        left = min(row.x0 for row in rows)
        width = max(row.x1 for row in rows) - left
        top = rows[0].baseline - ASCENT * leading
        _, frame = self._frame(slide, left * scale + dx, top * scale + dy,
                               (width + rows[0].size * 0.5) * scale, leading * len(rows) * scale)
        paragraph = frame.paragraphs[0]
        paragraph.line_spacing = Pt(max(leading * scale, 1))
        for number, row in enumerate(rows):
            if number:
                paragraph.add_line_break()
            for run in row.segments[0].runs:
                self._run(paragraph, run.text, run.style, scale, run.spacing)

    def _rotated(self, slide, item, scale, dx, dy):
        width, height = item.length * scale * 1.05, item.style.size * scale * 1.3
        cx, cy = item.center[0] * scale + dx, item.center[1] * scale + dy
        shape, frame = self._frame(slide, cx - width / 2, cy - height / 2, width, height)
        shape.rotation = item.angle % 360
        self._run(frame.paragraphs[0], item.text, item.style, scale)

    def add_notes(self, text):
        self.deck.slides[len(self.deck.slides) - 1].notes_slide.notes_text_frame.text = text

    def save(self, path):
        self.deck.save(path)
