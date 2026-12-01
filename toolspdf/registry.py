"""Daftar semua alat: satu-satunya sumber untuk nama, kategori, file yang diterima, dan opsi.

Menambah alat baru cukup dengan menulis fungsinya lalu mendaftarkannya di sini;
tampilan dan endpoint-nya otomatis mengikuti.
"""
from . import convert, edit, ocr, optimize, organize

PDF = [".pdf"]
IMAGES = [".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif", ".tif", ".tiff"]

CATEGORIES = [
    {"id": "organize", "name": "Atur halaman"},
    {"id": "optimize", "name": "Ringankan dan perbaiki"},
    {"id": "to-pdf", "name": "Jadikan PDF"},
    {"id": "from-pdf", "name": "Ubah dari PDF"},
    {"id": "edit", "name": "Tambah ke halaman"},
    {"id": "security", "name": "Keamanan"},
]


def field(name, kind, label, default="", **extra):
    return {"name": name, "type": kind, "label": label, "default": default, **extra}


def choices(*pairs):
    return [{"value": value, "label": label} for value, label in pairs]


def ranges_field(label="Halaman", help_text="Kosongkan untuk semua halaman. Contoh: 1-3, 5"):
    return field("ranges", "text", label, placeholder="1-3, 5", help=help_text)


def tool(id, category, name, summary, action, handler, accept=PDF, multiple=False,
         min_files=1, options=(), pages=None, keywords="", requires=None):
    return {
        # Alamat halaman diturunkan dari nama: "Gabung PDF" menjadi /gabung-pdf.
        "slug": "-".join(name.lower().split()),
        "id": id, "category": category, "name": name, "summary": summary, "action": action,
        "handler": handler, "accept": accept, "multiple": multiple, "minFiles": min_files,
        "options": list(options), "pages": pages, "keywords": keywords, "requires": requires,
    }


TOOLS = [
    # Atur halaman
    tool("merge", "organize", "Gabung PDF", "Satukan beberapa PDF sesuai urutan yang kamu mau.",
         "Gabungkan PDF", organize.merge, multiple=True, min_files=2, keywords="merge satukan"),
    tool("split", "organize", "Pisah PDF", "Pecah satu PDF menjadi beberapa file.",
         "Pisahkan PDF", organize.split, keywords="split potong bagi",
         options=[
             field("mode", "choice", "Cara memisah", "ranges", choices=choices(
                 ("ranges", "Per rentang"), ("every", "Tiap N halaman"), ("each", "Tiap halaman"))),
             field("ranges", "text", "Rentang halaman", placeholder="1-3, 4-8",
                   help="Setiap rentang menjadi satu file.", showIf={"mode": "ranges"}),
             field("every", "number", "Jumlah halaman per file", 2, min=1,
                   showIf={"mode": "every"}),
         ]),
    tool("organize", "organize", "Susun Halaman", "Geser, putar, atau buang halaman lewat pratinjau.",
         "Simpan susunan", organize.organize, pages="arrange", keywords="reorder urutkan organize"),
    tool("extract-pages", "organize", "Ambil Halaman", "Pilih halaman tertentu menjadi PDF baru.",
         "Ambil halaman", organize.extract_pages, pages="select", keywords="extract ekstrak",
         options=[ranges_field("Halaman yang diambil", "Klik pratinjau atau ketik, contoh: 1-3, 5")]),
    tool("remove-pages", "organize", "Hapus Halaman", "Buang halaman yang tidak diperlukan.",
         "Hapus halaman", organize.remove_pages, pages="select", keywords="remove delete",
         options=[ranges_field("Halaman yang dihapus", "Klik pratinjau atau ketik, contoh: 1-3, 5")]),
    tool("rotate", "organize", "Putar PDF", "Betulkan halaman yang miring atau terbalik.",
         "Putar PDF", organize.rotate, keywords="rotate",
         options=[
             field("angle", "choice", "Arah putar", "90", choices=choices(
                 ("90", "Kanan 90°"), ("180", "Balik 180°"), ("270", "Kiri 90°"))),
             ranges_field(),
         ]),

    # Ringankan dan perbaiki
    tool("compress", "optimize", "Kompres PDF", "Perkecil ukuran file supaya mudah dikirim.",
         "Kompres PDF", optimize.compress, keywords="compress kecilkan ukuran size",
         options=[field("level", "choice", "Tingkat kompresi", "medium", choices=choices(
             ("low", "Ringan"), ("medium", "Sedang"), ("high", "Kuat")),
             help="Makin kuat, makin kecil file dan makin turun ketajaman gambar.")]),
    tool("repair", "optimize", "Perbaiki PDF", "Selamatkan isi PDF yang rusak atau gagal dibuka.",
         "Perbaiki PDF", optimize.repair, keywords="repair rusak corrupt"),

    tool("ocr", "optimize", "OCR PDF", "Buat PDF hasil scan bisa dicari dan disalin teksnya.",
         "Jalankan OCR", ocr.ocr_pdf, requires="ocr", keywords="scan pindai teks searchable",
         options=[
             field("language", "choice", "Bahasa dokumen", choices=[]),
             field("output", "choice", "Hasil", "pdf", choices=choices(
                 ("pdf", "PDF bisa dicari"), ("txt", "Teks saja"))),
             field("mode", "choice", "Halaman yang dibaca", "auto", choices=choices(
                 ("auto", "Hanya hasil scan"), ("all", "Semua halaman")),
                 help="Satu halaman butuh beberapa detik."),
             ranges_field(),
         ]),

    # Jadikan PDF
    tool("image-to-pdf", "to-pdf", "Gambar ke PDF", "JPG, PNG, atau foto menjadi satu PDF.",
         "Buat PDF", convert.images_to_pdf, accept=IMAGES, multiple=True,
         keywords="jpg png jpeg foto scan",
         options=[
             field("paper", "choice", "Ukuran kertas", "a4", choices=choices(
                 ("a4", "A4"), ("letter", "Letter"), ("fit", "Ikut gambar"))),
             field("orientation", "choice", "Orientasi", "auto", choices=choices(
                 ("auto", "Otomatis"), ("portrait", "Tegak"), ("landscape", "Mendatar")),
                 showIf={"paper": ["a4", "letter"]}),
             field("margin", "choice", "Margin", "none", choices=choices(
                 ("none", "Tanpa"), ("small", "Kecil"), ("large", "Besar"))),
         ]),
    tool("word-to-pdf", "to-pdf", "Word ke PDF", "Dokumen DOC dan DOCX menjadi PDF.",
         "Ubah ke PDF", convert.office_to_pdf, requires="office", accept=[".doc", ".docx", ".odt", ".rtf"],
         multiple=True, keywords="docx doc"),
    tool("excel-to-pdf", "to-pdf", "Excel ke PDF", "Lembar kerja XLS dan XLSX menjadi PDF.",
         "Ubah ke PDF", convert.office_to_pdf, requires="office", accept=[".xls", ".xlsx", ".ods", ".csv"],
         multiple=True, keywords="xlsx xls spreadsheet"),
    tool("ppt-to-pdf", "to-pdf", "PowerPoint ke PDF", "Presentasi PPT dan PPTX menjadi PDF.",
         "Ubah ke PDF", convert.office_to_pdf, requires="office", accept=[".ppt", ".pptx", ".odp"],
         multiple=True, keywords="pptx ppt slide"),

    # Ubah dari PDF
    tool("pdf-to-image", "from-pdf", "PDF ke Gambar", "Setiap halaman menjadi file JPG atau PNG.",
         "Buat gambar", convert.pdf_to_images, keywords="jpg png jpeg",
         options=[
             field("format", "choice", "Format", "jpg", choices=choices(("jpg", "JPG"), ("png", "PNG"))),
             field("dpi", "choice", "Ketajaman", "150", choices=choices(
                 ("96", "Layar"), ("150", "Bagus"), ("300", "Cetak"))),
             ranges_field(),
         ]),
    tool("pdf-to-word", "from-pdf", "PDF ke Word", "DOCX yang tampilannya sama dengan PDF dan bisa diedit.",
         "Ubah ke Word", convert.pdf_to_word, keywords="docx doc"),
    tool("pdf-to-excel", "from-pdf", "PDF ke Excel", "Teks dan tabel tersusun sesuai posisinya di XLSX.",
         "Ubah ke Excel", convert.pdf_to_excel, keywords="xlsx tabel"),
    tool("pdf-to-ppt", "from-pdf", "PDF ke PowerPoint", "Slide dengan teks dan gambar yang bisa diedit.",
         "Ubah ke PowerPoint", convert.pdf_to_powerpoint, keywords="pptx slide"),
    tool("pdf-to-text", "from-pdf", "PDF ke Teks", "Salin seluruh teks ke file TXT.",
         "Ambil teks", convert.pdf_to_text, keywords="txt text"),

    # Tambah ke halaman
    tool("watermark", "edit", "Watermark", "Cap teks seperti RAHASIA atau DRAFT di halaman.",
         "Pasang watermark", edit.watermark, keywords="cap stempel",
         options=[
             field("text", "text", "Teks watermark", placeholder="RAHASIA", maxlength=80),
             field("position", "choice", "Posisi", "diagonal", choices=choices(
                 ("diagonal", "Diagonal"), ("top", "Atas"), ("center", "Tengah"), ("bottom", "Bawah"))),
             field("color", "choice", "Warna", "gray", choices=choices(
                 ("gray", "Abu"), ("red", "Merah"), ("blue", "Biru"), ("black", "Hitam"))),
             field("opacity", "range", "Kepekatan", 25, min=5, max=100, unit="%"),
             ranges_field(),
         ]),
    tool("page-numbers", "edit", "Nomor Halaman", "Beri nomor di posisi yang kamu pilih.",
         "Tambahkan nomor", edit.page_numbers, keywords="page number penomoran",
         options=[
             field("position", "select", "Posisi", "bottom-center", choices=choices(
                 ("bottom-center", "Bawah tengah"), ("bottom-right", "Bawah kanan"),
                 ("bottom-left", "Bawah kiri"), ("top-center", "Atas tengah"),
                 ("top-right", "Atas kanan"), ("top-left", "Atas kiri"))),
             field("format", "choice", "Format", "n", choices=choices(
                 ("n", "1"), ("n-of-total", "1 / 10"), ("page-n", "Halaman 1"))),
             field("start", "number", "Mulai dari angka", 1, min=0),
             field("size", "number", "Ukuran huruf", 11, min=6, max=36),
             ranges_field(),
         ]),

    # Keamanan
    tool("protect", "security", "Kunci PDF", "Pasang password supaya tidak sembarang dibuka.",
         "Kunci PDF", optimize.protect, keywords="protect password enkripsi encrypt",
         options=[
             field("password", "password", "Password", help="4 sampai 40 karakter."),
             field("confirm", "password", "Ulangi password"),
         ]),
    tool("unlock", "security", "Buka Kunci PDF", "Lepas password dari PDF yang kamu tahu passwordnya.",
         "Buka kunci", optimize.unlock, keywords="unlock password decrypt",
         options=[field("password", "password", "Password file",
                        help="Kosongkan jika file bisa dibuka tapi tidak bisa dicetak atau disalin.")]),
]

TOOLS_BY_ID = {item["id"]: item for item in TOOLS}
TOOLS_BY_SLUG = {item["slug"]: item for item in TOOLS}


def office_ready(item=None):
    """Apakah alat Office (atau salah satunya) punya mesin konversi."""
    items = [item] if item else [t for t in TOOLS if t["requires"] == "office"]
    return any(convert.office_available(t["accept"]) for t in items)


def public_tools():
    """Daftar alat untuk tampilan, dengan pilihan bahasa OCR sesuai yang terpasang."""
    languages = ocr.language_choices()
    result = []
    for item in TOOLS:
        public = {k: v for k, v in item.items() if k != "handler"}
        # Tiap alat Office bisa tersedia sendiri-sendiri, tergantung aplikasi yang terpasang.
        if item["requires"] == "office" and office_ready(item):
            public["requires"] = None
        if item["id"] == "ocr":
            default = languages[0]["value"] if languages else ""
            public["options"] = [
                {**option, "choices": languages, "default": default}
                if option["name"] == "language" else option
                for option in item["options"]
            ]
        result.append(public)
    return result
