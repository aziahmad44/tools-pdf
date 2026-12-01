"""Tulis tata letak PDF ke .docx.

Setiap halaman menjadi satu section tanpa margin. Teks tetap teks biasa (paragraf,
tab, dan tabel Word) yang diposisikan lewat indentasi dan jarak baris; gambar dan
garis menjadi objek yang ditempel pada koordinat aslinya.
"""
import io
from itertools import count
from xml.sax.saxutils import escape, quoteattr

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt

from .drawingml import emu, properties
from .layout import paragraphs

NAMESPACES = (
    nsdecls("w", "wp", "a", "pic", "r")
    + ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
    + ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
)
# Letak garis dasar di dalam baris berjarak tetap.
ASCENT = 0.8


def twips(points) -> int:
    return int(round(points * 20))


def _element(tag, **attributes):
    inner = " ".join(f'w:{key}="{value}"' for key, value in attributes.items())
    return parse_xml(f'<w:{tag} {nsdecls("w")} {inner}/>')


class WordWriter:
    def __init__(self):
        self.document = Document()
        self.ids = count(1)
        self.body = self.document.element.body
        for child in list(self.body):
            if child.tag != qn("w:sectPr"):
                self.body.remove(child)
        normal = self.document.styles["Normal"]
        normal.font.name = "Arial"
        normal.font.size = Pt(10)
        fmt = normal.paragraph_format
        fmt.space_before = fmt.space_after = Pt(0)
        fmt.line_spacing = 1.0
        fmt.widow_control = False
        self._modern_mode()

    def _modern_mode(self):
        """Hindari "Compatibility Mode" saat dibuka di Word."""
        settings = self.document.settings.element
        compat = settings.find(qn("w:compat"))
        if compat is None:
            compat = _element("compat")
            settings.append(compat)
        for child in list(compat):
            compat.remove(child)
        compat.append(parse_xml(
            f'<w:compatSetting {nsdecls("w")} w:name="compatibilityMode" '
            'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>'))

    # ------------------------------------------------------------ paragraf

    def _paragraph(self, container=None):
        if container is None:
            paragraph = self.document.add_paragraph()
        else:
            paragraph = container.add_paragraph()
        return paragraph

    @staticmethod
    def _format(paragraph, before, line, left=0.0, first=0.0, right=0.0, tabs=()):
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(max(before, 0))
        fmt.space_after = Pt(0)
        fmt.line_spacing = Pt(max(line, 1))
        fmt.left_indent = Pt(left)
        fmt.first_line_indent = Pt(first)
        fmt.right_indent = Pt(right)
        for stop in tabs:
            fmt.tab_stops.add_tab_stop(Pt(stop))

    @staticmethod
    def _run(paragraph, text, style, spacing=0.0):
        run = paragraph.add_run(text)
        font = run.font
        font.name = style.font
        font.size = Pt(style.size)
        font.bold = style.bold
        font.italic = style.italic
        font.underline = style.underline
        properties_element = run._r.get_or_add_rPr()
        fonts = properties_element.find(qn("w:rFonts"))
        for attribute in ("w:eastAsia", "w:cs"):
            fonts.set(qn(attribute), style.font)
        properties_element.get_or_add_color().set(qn("w:val"), style.color)
        # Urutan elemen di rPr ditentukan skema Word.
        extra = []
        if spacing:
            extra.append(("w:spacing", twips(spacing), ("w:color",)))
        if style.raise_by:
            extra.append(("w:position", int(round(style.raise_by * 2)),
                          ("w:spacing", "w:color")))
        for tag, value, after in extra:
            element = _element(tag.split(":")[1], val=value)
            anchor = next((properties_element.find(qn(t)) for t in after
                           if properties_element.find(qn(t)) is not None), None)
            anchor.addnext(element)
        return run

    def _segments(self, paragraph, row, origin):
        for index, segment in enumerate(row.segments):
            if index:
                paragraph.add_run("\t")
            for run in segment.runs:
                self._run(paragraph, run.text, run.style, run.spacing)

    def _flow(self, rows, top, left_edge, container=None, first_paragraph=None):
        """Tulis baris-baris berurutan; kembalikan paragraf yang dibuat."""
        cursor = top
        created = []
        groups = paragraphs(rows)
        for index, group in enumerate(groups):
            first = group[0]
            if len(group) > 1:
                leading = (group[-1].baseline - first.baseline) / (len(group) - 1)
            else:
                leading = first.size * 1.15
                if index + 1 < len(groups):
                    # Sisakan ruang untuk baris berikutnya tanpa memotong huruf baris ini.
                    following = groups[index + 1][0]
                    gap = following.baseline - first.baseline
                    room = (gap - ASCENT * following.size) / (1 - ASCENT)
                    leading = min(leading, max(room, first.size * 0.9))
            # Huruf yang dinaikkan (kolom sejajar, superskrip) butuh baris lebih tinggi.
            raised = max((run.style.raise_by for s in first.segments for run in s.runs), default=0)
            if raised > 0 and len(group) == 1:
                leading = max(leading, (first.size * 0.8 + raised) / ASCENT)
            start = first.baseline - ASCENT * leading
            if start < cursor:
                # Baris rapat: mulai tepat setelah paragraf sebelumnya.
                if len(group) == 1:
                    leading = max((first.baseline - cursor) / ASCENT, first.size * 0.35)
                start = max(cursor, first.baseline - ASCENT * leading)
            if first_paragraph is not None:
                paragraph, first_paragraph = first_paragraph, None
            else:
                paragraph = self._paragraph(container)
            # Tepi kiri baris lanjutan menentukan indentasi gantung.
            body_x = group[1].x0 if len(group) > 1 else first.x0
            left = body_x - left_edge
            tabs = [s.x0 - left_edge for s in first.segments[1:]]
            self._format(paragraph, start - cursor, leading, left=left,
                         first=first.x0 - body_x, right=-24, tabs=tabs)
            for number, row in enumerate(group):
                if number:
                    paragraph.add_run().add_break()
                self._segments(paragraph, row, left_edge)
            cursor = start + leading * len(group)
            created.append(paragraph)
        return created, cursor

    # ------------------------------------------------------------ objek

    def _anchor(self, box, graphic, order, behind=True):
        x0, y0, x1, y1 = box
        number = next(self.ids)
        return (
            f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
            f'relativeHeight="{order}" behindDoc="{int(behind)}" locked="0" '
            'layoutInCell="1" allowOverlap="1">'
            '<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="page"><wp:posOffset>{emu(x0)}</wp:posOffset></wp:positionH>'
            f'<wp:positionV relativeFrom="page"><wp:posOffset>{emu(y0)}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{max(emu(x1 - x0), 1)}" cy="{max(emu(y1 - y0), 1)}"/>'
            '<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
            f'<wp:docPr id="{number}" name={quoteattr(f"Objek {number}")}/>'
            '<wp:cNvGraphicFramePr/>'
            f'<a:graphic>{graphic}</a:graphic></wp:anchor>'
        )

    def _shape_xml(self, shape, order):
        graphic = ('<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
                   f'<wps:wsp><wps:cNvSpPr/><wps:spPr>{properties(shape, offset=False)}</wps:spPr>'
                   '<wps:bodyPr/></wps:wsp></a:graphicData>')
        anchor = self._anchor(shape.box, graphic, order)
        return ('<mc:AlternateContent><mc:Choice Requires="wps">'
                f'<w:drawing>{anchor}</w:drawing></mc:Choice></mc:AlternateContent>')

    def _picture_xml(self, picture, order):
        relation, _ = self.document.part.get_or_add_image(io.BytesIO(picture.data))
        x0, y0, x1, y1 = picture.box
        graphic = (
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="gambar"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{relation}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            '<pic:spPr><a:xfrm><a:off x="0" y="0"/>'
            f'<a:ext cx="{max(emu(x1 - x0), 1)}" cy="{max(emu(y1 - y0), 1)}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>')
        return f"<w:drawing>{self._anchor(picture.box, graphic, order)}</w:drawing>"

    def _rotated_xml(self, item, order):
        width, height = item.length * 1.05, item.style.size * 1.3
        x, y = item.center[0] - width / 2, item.center[1] - height / 2
        style = item.style
        font = quoteattr(style.font)
        flags = ("<w:b/>" if style.bold else "") + ("<w:i/>" if style.italic else "")
        graphic = (
            '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
            f'<a:xfrm rot="{int(item.angle % 360 * 60000)}"><a:off x="0" y="0"/>'
            f'<a:ext cx="{emu(width)}" cy="{emu(height)}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr>'
            '<wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr>'
            f'<w:rFonts w:ascii={font} w:hAnsi={font} w:cs={font}/>{flags}'
            f'<w:color w:val="{style.color}"/><w:sz w:val="{int(round(style.size * 2))}"/></w:rPr>'
            f'<w:t xml:space="preserve">{escape(item.text)}</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
            '<wps:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></wps:bodyPr>'
            '</wps:wsp></a:graphicData>')
        anchor = self._anchor((x, y, x + width, y + height), graphic, order, behind=False)
        return ('<mc:AlternateContent><mc:Choice Requires="wps">'
                f'<w:drawing>{anchor}</w:drawing></mc:Choice></mc:AlternateContent>')

    def _attach(self, paragraph, layout):
        drawings = []
        order = 1
        # Latar penuh lebih dulu, lalu vektor, lalu foto di atasnya.
        for shape in layout.shapes:
            drawings.append(self._shape_xml(shape, order))
            order += 1
        for picture in layout.pictures:
            drawings.append(self._picture_xml(picture, order))
            order += 1
        for item in layout.rotated:
            drawings.append(self._rotated_xml(item, order))
            order += 1
        for position, drawing in enumerate(drawings):
            run = parse_xml(f"<w:r {NAMESPACES}>{drawing}</w:r>")
            properties_element = paragraph._p.pPr
            if properties_element is not None:
                paragraph._p.insert(1 + position, run)
            else:
                paragraph._p.insert(position, run)

    # ------------------------------------------------------------ tabel

    def _table(self, table):
        columns = table.columns
        element = self.document.add_table(rows=len(table.lines), cols=len(columns) - 1)
        element.autofit = False
        tbl = element._tbl
        tbl_properties = tbl.tblPr
        for child in list(tbl_properties):
            tbl_properties.remove(child)
        total = columns[-1] - columns[0]
        for xml in (
            f'<w:tblW {nsdecls("w")} w:w="{twips(total)}" w:type="dxa"/>',
            f'<w:tblInd {nsdecls("w")} w:w="{twips(columns[0])}" w:type="dxa"/>',
            f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>',
            f'<w:tblCellMar {nsdecls("w")}><w:left w:w="0" w:type="dxa"/>'
            '<w:right w:w="0" w:type="dxa"/></w:tblCellMar>',
        ):
            tbl_properties.append(parse_xml(xml))
        for grid, (a, b) in zip(tbl.tblGrid.findall(qn("w:gridCol")), zip(columns, columns[1:])):
            grid.set(qn("w:w"), str(twips(b - a)))

        for number, (top, bottom, cells) in enumerate(table.lines):
            row = element.rows[number]
            height = (table.lines[number + 1][0] if number + 1 < len(table.lines) else bottom) - top
            row._tr.get_or_add_trPr().append(_element("trHeight", val=twips(height), hRule="exact"))
            slots = list(row.cells)
            by_column = {cell.column: cell for cell in cells}
            column = 0
            while column < len(columns) - 1:
                source = by_column.get(column)
                span = source.span if source else 1
                target = slots[column]
                if span > 1:
                    target = target.merge(slots[column + span - 1])
                width = columns[column + span] - columns[column]
                target.width = Pt(width)
                first = target.paragraphs[0]
                if source and source.rows:
                    self._flow(source.rows, top, columns[column], container=target,
                               first_paragraph=first)
                else:
                    self._format(first, 0, 1)
                column += span

    # ------------------------------------------------------------ halaman

    def add_page(self, layout, last):
        # Paragraf jangkar: tempat menempel gambar dan garis milik halaman ini.
        anchor = self._paragraph()
        self._format(anchor, 0, 1)
        cursor, tail = 1.0, anchor
        remaining = list(layout.rows)
        for table in layout.tables:
            top = table.lines[0][0]
            above = [row for row in remaining if row.baseline < top]
            remaining = [row for row in remaining if row.baseline >= top]
            _, cursor = self._flow(above, cursor, 0.0)
            # Paragraf pengisi mengatur jarak ke tabel dan memisahkan tabel yang berurutan.
            spacer = self._paragraph()
            self._format(spacer, 0, max(top - cursor, 1))
            self._table(table)
            cursor = max(table.lines[-1][1], cursor + 1)
            tail = None
        created, _ = self._flow(remaining, cursor, 0.0)
        self._attach(anchor, layout)
        if created:
            tail = created[-1]
        elif tail is None:
            tail = self._paragraph()
            self._format(tail, 0, 1)

        section = self._section(layout.width, layout.height)
        if last:
            existing = self.body.find(qn("w:sectPr"))
            self.body.replace(existing, section)
        else:
            tail._p.get_or_add_pPr().append(section)

    @staticmethod
    def _section(width, height):
        orientation = ' w:orient="landscape"' if width > height else ""
        return parse_xml(
            f'<w:sectPr {nsdecls("w")}><w:type w:val="nextPage"/>'
            f'<w:pgSz w:w="{twips(width)}" w:h="{twips(height)}"{orientation}/>'
            '<w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" '
            'w:footer="0" w:gutter="0"/></w:sectPr>')

    def save(self, path):
        self.document.save(path)
