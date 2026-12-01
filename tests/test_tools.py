"""Uji setiap alat lewat endpoint sungguhan. Jalankan: python -m unittest discover tests"""
import io
import json
import os
import sys
import unittest
import zipfile
from pathlib import Path
from unittest import mock
from urllib.parse import unquote

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pymupdf
from docx import Document
from openpyxl import Workbook, load_workbook
from PIL import Image
from pptx import Presentation

# Tes bawaan memakai LibreOffice supaya tidak membuka aplikasi Office di komputer.
os.environ["OFFICE_ENGINE"] = "libreoffice"

from app import app
from toolspdf import msoffice
from toolspdf.common import ToolError, parse_ranges
from toolspdf.convert import find_office
from toolspdf.ocr import find_tessdata
from toolspdf.registry import TOOLS
from toolspdf.to_excel import cell_value


def make_pdf(pages=3, rotation=0, table=False, password=None):
    doc = pymupdf.open()
    for number in range(1, pages + 1):
        page = doc.new_page()
        page.insert_text((72, 72), f"Halaman uji {number}", fontsize=16)
        if table:
            for r, row in enumerate([("Nama", "Jumlah"), ("Apel", "12"), ("=1+1", "7")]):
                for c, value in enumerate(row):
                    cell = pymupdf.Rect(72 + c * 120, 120 + r * 24, 192 + c * 120, 144 + r * 24)
                    page.draw_rect(cell, width=0.7)
                    page.insert_text((cell.x0 + 4, cell.y1 - 7), value, fontsize=10)
        page.set_rotation(rotation)
    extra = {}
    if password:
        extra = dict(encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw=password, owner_pw=password)
    return doc.tobytes(**extra)


def make_image(fmt="PNG", mode="RGBA"):
    buffer = io.BytesIO()
    Image.new(mode, (300, 200), (200, 40, 40, 128) if mode == "RGBA" else (20, 90, 200)).save(buffer, fmt)
    return buffer.getvalue()


class ToolTestCase(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()
        self.used = None

    def run_tool(self, tool_id, files, expect=200, **options):
        data = dict(options)
        data["files"] = [(io.BytesIO(content), name) for name, content in files]
        response = self.client.post(f"/api/tools/{tool_id}", data=data,
                                    content_type="multipart/form-data")
        self.assertEqual(response.status_code, expect, response.data[:300])
        return response

    def pdf(self, response):
        return pymupdf.open(stream=response.data, filetype="pdf")

    def names(self, response):
        return zipfile.ZipFile(io.BytesIO(response.data)).namelist()


class Ranges(unittest.TestCase):
    def test_valid(self):
        self.assertEqual(parse_ranges("1-3, 5, 8-", 9), [[0, 1, 2], [4], [7, 8]])
        self.assertEqual(parse_ranges("3-1", 3), [[2, 1, 0]])

    def test_invalid(self):
        for text in ("", "0", "4", "a", "1-2-3", "-", ",,"):
            with self.assertRaises(ToolError, msg=text):
                parse_ranges(text, 3)


class Organize(ToolTestCase):
    def test_merge(self):
        r = self.run_tool("merge", [("a.pdf", make_pdf(2)), ("b.pdf", make_pdf(3))])
        self.assertEqual(self.pdf(r).page_count, 5)

    def test_merge_needs_two(self):
        self.run_tool("merge", [("a.pdf", make_pdf(1))], expect=400)

    def test_split_modes(self):
        files = [("a.pdf", make_pdf(5))]
        self.assertEqual(len(self.names(self.run_tool("split", files, mode="each"))), 5)
        self.assertEqual(len(self.names(self.run_tool("split", files, mode="every", every="2"))), 3)
        r = self.run_tool("split", files, mode="ranges", ranges="2-3")
        self.assertEqual(self.pdf(r).page_count, 2)

    def test_extract_and_remove(self):
        files = [("a.pdf", make_pdf(5))]
        self.assertEqual(self.pdf(self.run_tool("extract-pages", files, ranges="1,3")).page_count, 2)
        self.assertEqual(self.pdf(self.run_tool("remove-pages", files, ranges="1,3")).page_count, 3)
        self.run_tool("remove-pages", files, expect=400, ranges="1-5")
        self.run_tool("extract-pages", files, expect=400, ranges="")

    def test_organize(self):
        plan = json.dumps([{"p": 2, "r": 90}, {"p": 0, "r": 0}])
        doc = self.pdf(self.run_tool("organize", [("a.pdf", make_pdf(3))], pages=plan))
        self.assertEqual(doc.page_count, 2)
        self.assertIn("uji 3", doc[0].get_text())
        self.assertEqual(doc[0].rotation, 90)
        self.run_tool("organize", [("a.pdf", make_pdf(1))], expect=400, pages='[{"p": 9}]')
        self.run_tool("organize", [("a.pdf", make_pdf(1))], expect=400, pages="rusak")

    def test_rotate(self):
        doc = self.pdf(self.run_tool("rotate", [("a.pdf", make_pdf(2))], angle="180", ranges="2"))
        self.assertEqual([p.rotation for p in doc], [0, 180])


class Optimize(ToolTestCase):
    def test_compress_shrinks_large_image(self):
        noisy = Image.effect_noise((1800, 1800), 80).convert("RGB")
        buffer = io.BytesIO()
        noisy.save(buffer, "PNG")
        doc = pymupdf.open()
        doc.new_page().insert_image(pymupdf.Rect(0, 0, 300, 300), stream=buffer.getvalue())
        source = doc.tobytes()
        r = self.run_tool("compress", [("a.pdf", source)], level="high")
        self.assertLess(len(r.data), len(source) / 2)
        self.assertEqual(self.pdf(r).page_count, 1)

    def test_compress_never_grows(self):
        source = make_pdf(1)
        r = self.run_tool("compress", [("a.pdf", source)])
        self.assertLessEqual(len(r.data), len(source))

    def test_repair_truncated(self):
        source = make_pdf(2)
        damaged = source[:source.rfind(b"xref")]
        self.assertGreaterEqual(self.pdf(self.run_tool("repair", [("a.pdf", damaged)])).page_count, 1)

    def test_protect_then_unlock(self):
        locked = self.run_tool("protect", [("a.pdf", make_pdf(1))], password="rahasia", confirm="rahasia")
        self.assertTrue(self.pdf(locked).needs_pass)
        files = [("a.pdf", locked.data)]
        self.run_tool("unlock", files, expect=400, password="salah")
        self.assertFalse(self.pdf(self.run_tool("unlock", files, password="rahasia")).needs_pass)

    def test_protect_validation(self):
        files = [("a.pdf", make_pdf(1))]
        self.run_tool("protect", files, expect=400, password="abc", confirm="abc")
        self.run_tool("protect", files, expect=400, password="abcd", confirm="abce")

    def test_locked_file_rejected_elsewhere(self):
        r = self.run_tool("compress", [("a.pdf", make_pdf(1, password="rahasia"))], expect=400)
        self.assertIn("password", r.get_json()["error"])


class Edit(ToolTestCase):
    def test_watermark_all_positions_and_rotations(self):
        for rotation in (0, 90, 180, 270):
            for position in ("diagonal", "top", "center", "bottom"):
                r = self.run_tool("watermark", [("a.pdf", make_pdf(1, rotation))],
                                  text="RAHASIA", position=position)
                page = self.pdf(r)[0]
                hits = page.search_for("RAHASIA")
                self.assertTrue(hits, (rotation, position))
                center = (hits[0].tl + hits[0].br) / 2 * page.rotation_matrix
                self.assertTrue(page.rect.contains(center), (rotation, position, center))

    def test_watermark_validation(self):
        files = [("a.pdf", make_pdf(1))]
        self.run_tool("watermark", files, expect=400, text="")
        self.run_tool("watermark", files, expect=400, text="😀")

    def test_page_numbers_visible_position_on_rotated_page(self):
        for rotation in (0, 90, 180, 270):
            r = self.run_tool("page-numbers", [("a.pdf", make_pdf(1, rotation))],
                              format="page-n", start="7", position="bottom-right")
            page = self.pdf(r)[0]
            rect = page.search_for("Halaman 7")[0] * page.rotation_matrix
            self.assertGreater(rect.x0, page.rect.width / 2, rotation)
            self.assertGreater(rect.y0, page.rect.height * 0.8, rotation)


class Convert(ToolTestCase):
    def test_images_to_pdf(self):
        r = self.run_tool("image-to-pdf", [("a.png", make_image()), ("b.jpg", make_image("JPEG", "RGB"))])
        self.assertEqual(self.pdf(r).page_count, 2)
        self.run_tool("image-to-pdf", [("a.png", b"bukan gambar")], expect=400)

    def test_pdf_to_image(self):
        r = self.run_tool("pdf-to-image", [("a.pdf", make_pdf(2))], format="png")
        self.assertEqual(len(self.names(r)), 2)
        single = self.run_tool("pdf-to-image", [("a.pdf", make_pdf(1))])
        self.assertTrue(single.data.startswith(b"\xff\xd8"))

    def test_pdf_to_text(self):
        r = self.run_tool("pdf-to-text", [("a.pdf", make_pdf(2))])
        self.assertIn("Halaman uji 2", r.data.decode("utf-8"))

    def test_pdf_to_word(self):
        r = self.run_tool("pdf-to-word", [("a.pdf", make_pdf(2, table=True))])
        doc = Document(io.BytesIO(r.data))
        self.assertIn("Halaman uji 1", "\n".join(p.text for p in doc.paragraphs))
        self.assertEqual(doc.tables[0].cell(1, 0).text, "Apel")
        self.assertEqual(len(doc.sections), 2)

    def test_pdf_to_word_keeps_lines_columns_and_styles(self):
        source = pymupdf.open()
        page = source.new_page()
        page.insert_text((60, 100), "Judul Dokumen", fontsize=18, fontname="hebo")
        page.insert_text((60, 140), "Nama", fontsize=11)
        page.insert_text((220, 140), ": Contoh Orang", fontsize=11)
        page.insert_text((60, 156), "Alamat", fontsize=11)
        page.insert_text((220, 156), ": Jalan Uji", fontsize=11)
        page.draw_line((60, 102), (60 + pymupdf.get_text_length("Judul Dokumen", "hebo", 18), 102))
        r = self.run_tool("pdf-to-word", [("a.pdf", source.tobytes())])
        doc = Document(io.BytesIO(r.data))
        texts = [p.text for p in doc.paragraphs if p.text]
        self.assertEqual(texts, ["Judul Dokumen", "Nama\t: Contoh Orang", "Alamat\t: Jalan Uji"])
        title = next(p for p in doc.paragraphs if p.text == "Judul Dokumen").runs[0]
        self.assertTrue(title.bold and title.underline)
        self.assertEqual((title.font.name, title.font.size.pt), ("Arial", 18))

    def test_transparent_image_keeps_transparency(self):
        source = pymupdf.open()
        page = source.new_page()
        page.insert_text((72, 72), "Tanda tangan")
        page.insert_image(pymupdf.Rect(72, 100, 222, 200), stream=make_image())
        r = self.run_tool("pdf-to-word", [("a.pdf", source.tobytes())])
        archive = zipfile.ZipFile(io.BytesIO(r.data))
        names = [n for n in archive.namelist() if n.startswith("word/media/")]
        image = Image.open(io.BytesIO(archive.read(names[0])))
        self.assertEqual(image.mode, "RGBA")
        self.assertLess(image.getchannel("A").getextrema()[0], 255)

    def test_rotated_pages_and_text(self):
        source = make_pdf(1, rotation=90)
        for tool_id in ("pdf-to-word", "pdf-to-ppt", "pdf-to-excel", "pdf-to-text"):
            self.run_tool(tool_id, [("a.pdf", source)])
        marked = self.run_tool("watermark", [("a.pdf", make_pdf(1))], text="RAHASIA").data
        word = self.run_tool("pdf-to-word", [("a.pdf", marked)])
        xml = zipfile.ZipFile(io.BytesIO(word.data)).read("word/document.xml").decode()
        self.assertIn("RAHASIA</w:t>", xml)
        self.assertIn("rot=", xml)

    def test_pdf_to_excel_keeps_formula_as_text(self):
        r = self.run_tool("pdf-to-excel", [("a.pdf", make_pdf(1, table=True))])
        sheet = load_workbook(io.BytesIO(r.data)).worksheets[0]
        cells = {c.value: c for row in sheet.iter_rows() for c in row if c.value is not None}
        self.assertIn(12, cells)
        self.assertEqual(cells["=1+1"].data_type, "s")

    def test_excel_number_formats(self):
        self.assertEqual(cell_value("4.060.927"), (4060927, "#,##0"))
        self.assertEqual(cell_value("3.9"), (3.9, "0.0"))
        for text in ("6201022111710003", "007", "4.060", "1.1.", "=A1"):
            self.assertEqual(cell_value(text), (text, None))

    def test_pdf_to_ppt(self):
        r = self.run_tool("pdf-to-ppt", [("a.pdf", make_pdf(3, table=True))])
        slides = Presentation(io.BytesIO(r.data)).slides
        self.assertEqual(len(slides), 3)
        text = " ".join(s.text_frame.text for s in slides[0].shapes if s.has_text_frame)
        self.assertIn("Halaman uji 1", text)
        self.assertIn("Apel", text)

    def test_jpeg_is_not_recompressed(self):
        photo = make_image("JPEG", "RGB")
        doc = self.pdf(self.run_tool("image-to-pdf", [("a.jpg", photo)]))
        xref = doc[0].get_images()[0][0]
        self.assertEqual(doc.extract_image(xref)["image"], photo)

    @unittest.skipUnless(find_office(), "LibreOffice tidak terpasang")
    def test_office_to_pdf(self):
        word, sheet, deck = io.BytesIO(), io.BytesIO(), io.BytesIO()
        d = Document()
        d.add_paragraph("Uji Word")
        d.save(word)
        book = Workbook()
        book.active["A1"] = "Uji Excel"
        book.save(sheet)
        p = Presentation()
        p.slides.add_slide(p.slide_layouts[0]).shapes.title.text = "Uji Slide"
        p.save(deck)
        for tool_id, name, content, expected in (
                ("word-to-pdf", "Laporan é.docx", word.getvalue(), "Uji Word"),
                ("excel-to-pdf", "data.xlsx", sheet.getvalue(), "Uji Excel"),
                ("ppt-to-pdf", "slide.pptx", deck.getvalue(), "Uji Slide")):
            r = self.run_tool(tool_id, [(name, content)])
            self.assertIn(expected, self.pdf(r)[0].get_text())
        picture = Document()
        picture.add_picture(io.BytesIO(make_image("PNG", "RGB")), width=914400 // 2)
        saved = io.BytesIO()
        picture.save(saved)
        result = self.pdf(self.run_tool("word-to-pdf", [("gambar.docx", saved.getvalue())]))
        # 300x200 piksel pada lebar setengah inci tidak boleh diperkecil.
        self.assertEqual(result[0].get_images()[0][2:4], (300, 200))
        both = self.run_tool("word-to-pdf", [("a.docx", word.getvalue()), ("a.docx", word.getvalue())])
        self.assertEqual(len(self.names(both)), 2)


def make_scan(rotation=0, text="LAPORAN KEUANGAN 2026"):
    """PDF berisi gambar teks saja, seperti hasil scan (tampil tegak pada rotasi apa pun)."""
    source = pymupdf.open()
    source.new_page().insert_text((60, 140), text, fontsize=30)
    image = Image.open(io.BytesIO(source[0].get_pixmap(dpi=200).tobytes("png")))
    buffer = io.BytesIO()
    # PDF memutar searah jarum jam, jadi gambar diputar berlawanan lebih dulu.
    image.rotate(rotation, expand=True).save(buffer, "PNG")
    doc = pymupdf.open()
    size = (595, 842) if rotation in (0, 180) else (842, 595)
    page = doc.new_page(width=size[0], height=size[1])
    page.insert_image(page.rect, stream=buffer.getvalue())
    page.set_rotation(rotation)
    return doc.tobytes()


@unittest.skipUnless(find_tessdata()[0], "data bahasa OCR tidak terpasang")
class Ocr(ToolTestCase):
    def test_text_layer_matches_visible_position(self):
        for rotation in (0, 90, 180, 270):
            source = make_scan(rotation)
            r = self.run_tool("ocr", [("scan.pdf", source)])
            page = self.pdf(r)[0]
            hits = page.search_for("KEUANGAN")
            self.assertTrue(hits, (rotation, page.get_text()))
            rect = (hits[0] * page.rotation_matrix).normalize()
            # Kata ada di bagian atas halaman, mendatar, seperti pada gambar aslinya.
            self.assertLess(rect.y1, 180, (rotation, rect))
            self.assertTrue(150 < rect.x0 < 300, (rotation, rect))
            self.assertGreater(rect.width, rect.height * 3, (rotation, rect))
            # Lapisan teks tidak mengubah tampilan.
            with pymupdf.open("pdf", source) as before:
                self.assertEqual(before[0].get_pixmap().samples, page.get_pixmap().samples)

    def test_text_output(self):
        r = self.run_tool("ocr", [("scan.pdf", make_scan())], output="txt")
        self.assertIn("LAPORAN KEUANGAN", r.data.decode("utf-8"))

    def test_skips_pages_with_text(self):
        r = self.run_tool("ocr", [("a.pdf", make_pdf(1, table=True))], expect=400)
        self.assertIn("sudah punya teks", r.get_json()["error"])

    def test_blank_page_and_unknown_language(self):
        blank = pymupdf.open()
        blank.new_page()
        self.run_tool("ocr", [("a.pdf", blank.tobytes())], expect=400)
        self.run_tool("ocr", [("a.pdf", make_scan())], expect=400, language="xxx")


class OfficeEngine(ToolTestCase):
    def word_file(self):
        buffer = io.BytesIO()
        document = Document()
        document.add_paragraph("Uji mesin")
        document.save(buffer)
        return buffer.getvalue()

    def test_disabled_by_setting(self):
        self.assertIsNone(msoffice.app_for(".docx"))

    @unittest.skipUnless(find_office(), "LibreOffice tidak terpasang")
    def test_falls_back_to_libreoffice(self):
        with mock.patch.object(msoffice, "app_for", return_value="Word"), \
                mock.patch.object(msoffice, "export_pdf", side_effect=msoffice.MsOfficeError("gagal")), \
                self.assertLogs("toolspdf.convert", "WARNING"):
            r = self.run_tool("word-to-pdf", [("a.docx", self.word_file())])
        self.assertIn("LibreOffice", unquote(r.headers["X-Notes"]))

    def test_uses_microsoft_office_when_available(self):
        def fake(source, target):
            target.write_bytes(make_pdf(1))

        with mock.patch.object(msoffice, "app_for", return_value="Word"), \
                mock.patch.object(msoffice, "export_pdf", side_effect=fake):
            r = self.run_tool("word-to-pdf", [("a.docx", self.word_file())])
        self.assertIn("Microsoft Word", unquote(r.headers["X-Notes"]))

    @unittest.skipUnless(os.environ.get("TEST_MSOFFICE") == "1", "setel TEST_MSOFFICE=1")
    def test_real_microsoft_office(self):
        sheet, deck = io.BytesIO(), io.BytesIO()
        book = Workbook()
        book.active["A1"] = "Uji mesin"
        book.save(sheet)
        slides = Presentation()
        slides.slides.add_slide(slides.slide_layouts[0]).shapes.title.text = "Uji mesin"
        slides.save(deck)
        with mock.patch.dict(os.environ, {"OFFICE_ENGINE": "auto"}):
            for tool_id, name, content, app_name in (
                    ("word-to-pdf", "Surat é (1).docx", self.word_file(), "Word"),
                    ("excel-to-pdf", "data.xlsx", sheet.getvalue(), "Excel"),
                    ("ppt-to-pdf", "slide.pptx", deck.getvalue(), "PowerPoint")):
                r = self.run_tool(tool_id, [(name, content)])
                self.assertIn(f"Microsoft {app_name}", unquote(r.headers["X-Notes"]))
                self.assertIn("Uji mesin", self.pdf(r)[0].get_text())


@unittest.skipUnless(find_tessdata()[0], "data bahasa OCR tidak terpasang")
class ConvertScan(ToolTestCase):
    def test_scanned_pdf_becomes_editable_word(self):
        r = self.run_tool("pdf-to-word", [("scan.pdf", make_scan())])
        doc = Document(io.BytesIO(r.data))
        self.assertIn("KEUANGAN", " ".join(p.text for p in doc.paragraphs))


class Server(ToolTestCase):
    def test_pages(self):
        home = self.client.get("/")
        self.assertEqual(home.status_code, 200)
        for spec in TOOLS:
            self.assertIn(spec["id"].encode(), home.data)
        self.assertEqual(self.client.get("/health").status_code, 200)

    def test_clean_urls(self):
        for spec in TOOLS:
            self.assertRegex(spec["slug"], r"^[a-z0-9]+(-[a-z0-9]+)*$")
            page = self.client.get(f"/{spec['slug']}")
            self.assertEqual(page.status_code, 200)
            self.assertIn(f"<title>{spec['name']} | tools-pdf</title>".encode(), page.data)
        self.assertEqual(len({t["slug"] for t in TOOLS}), len(TOOLS))
        for old, new in (("/merge", "/gabung-pdf"), ("/Gabung-PDF", "/gabung-pdf"),
                         ("/gabung-pdf/", "/gabung-pdf")):
            response = self.client.get(old)
            self.assertEqual((response.status_code, response.location), (301, new), old)
        for path in ("/tidak-ada", "/a/b/c"):
            response = self.client.get(path)
            self.assertEqual(response.status_code, 404)
            self.assertIn(b"Halaman tidak ditemukan", response.data)
        self.assertEqual(self.client.get("/static/tidak-ada.js").status_code, 404)
        self.assertEqual(self.client.get("/health").status_code, 200)

    def test_rejects_bad_input(self):
        self.run_tool("compress", [("a.exe", b"MZ")], expect=400)
        self.run_tool("compress", [("a.pdf", b"")], expect=400)
        self.run_tool("compress", [("a.pdf", b"bukan pdf sama sekali")], expect=400)
        self.run_tool("tidak-ada", [("a.pdf", make_pdf(1))], expect=404)

    def test_filename_cannot_escape(self):
        r = self.run_tool("rotate", [("../../jahat é.pdf", make_pdf(1))])
        self.assertEqual(unquote(r.headers["X-Filename"]), "jahat é_diputar.pdf")

    def test_preview(self):
        r = self.client.post("/api/preview", data={"files": (io.BytesIO(make_pdf(2)), "a.pdf")},
                             content_type="multipart/form-data")
        self.assertEqual(r.get_json()["total"], 2)
        self.assertEqual(len(r.get_json()["pages"]), 2)
        first = self.client.post("/api/preview", content_type="multipart/form-data",
                                 data={"files": (io.BytesIO(make_pdf(3)), "a.pdf"), "limit": "1"})
        self.assertEqual(first.get_json()["total"], 3)
        self.assertEqual(len(first.get_json()["pages"]), 1)


if __name__ == "__main__":
    unittest.main()
