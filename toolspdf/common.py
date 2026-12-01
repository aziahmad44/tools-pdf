"""Tipe data dan fungsi bantu yang dipakai semua alat."""
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

import pymupdf


class ToolError(Exception):
    """Kesalahan yang pesannya aman dan berguna untuk ditampilkan ke pengguna."""


@dataclass
class Upload:
    path: Path
    name: str  # nama asli dari pengguna, hanya untuk tampilan dan nama hasil

    @property
    def stem(self) -> str:
        return Path(self.name).stem or "dokumen"


@dataclass
class Result:
    path: Path
    filename: str
    notes: list = field(default_factory=list)


def open_pdf(upload: Upload, allow_encrypted: bool = False) -> pymupdf.Document:
    try:
        doc = pymupdf.open(upload.path, filetype="pdf")
    except Exception as exc:
        raise ToolError(
            f"“{upload.name}” tidak bisa dibuka. File mungkin rusak, coba alat Perbaiki PDF."
        ) from exc
    if doc.needs_pass and not allow_encrypted:
        doc.close()
        raise ToolError(
            f"“{upload.name}” dikunci password. Buka dulu dengan alat Buka Kunci PDF."
        )
    if not doc.needs_pass and doc.page_count == 0:
        doc.close()
        raise ToolError(f"“{upload.name}” tidak punya halaman yang bisa dibaca.")
    return doc


def parse_ranges(text: str, total: int) -> list[list[int]]:
    """Ubah "1-3, 5, 8-" menjadi [[0,1,2],[4],[7,...]] (indeks mulai dari 0).

    Rentang terbalik ("5-3") menghasilkan urutan mundur.
    """
    text = (text or "").strip()
    if not text:
        raise ToolError("Isi nomor halaman dulu, contohnya 1-3, 5.")
    groups = []
    for part in text.replace(";", ",").split(","):
        part = part.strip()
        if not part:
            continue
        pieces = [p.strip() for p in part.split("-")]
        try:
            if len(pieces) == 1:
                start = end = int(pieces[0])
            elif len(pieces) == 2 and any(pieces):
                start = int(pieces[0]) if pieces[0] else 1
                end = int(pieces[1]) if pieces[1] else total
            else:
                raise ValueError
        except ValueError:
            raise ToolError(f"Format halaman “{part}” tidak dikenali. Contoh: 1-3, 5.") from None
        for number in (start, end):
            if not 1 <= number <= total:
                raise ToolError(f"Halaman {number} tidak ada. Dokumen ini punya {total} halaman.")
        step = 1 if end >= start else -1
        groups.append([n - 1 for n in range(start, end + step, step)])
    if not groups:
        raise ToolError("Isi nomor halaman dulu, contohnya 1-3, 5.")
    return groups


def selected_pages(text: str, total: int) -> list[int]:
    """Seperti parse_ranges, tetapi kosong berarti semua halaman."""
    if not (text or "").strip():
        return list(range(total))
    return list(dict.fromkeys(i for group in parse_ranges(text, total) for i in group))


def save_pdf(doc: pymupdf.Document, path: Path, **extra) -> Path:
    doc.save(path, garbage=3, deflate=True, **extra)
    return path


def zip_files(paths: list[Path], target: Path) -> Path:
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in paths:
            archive.write(path, path.name)
    return target


def to_int(value, default: int, low: int, high: int) -> int:
    try:
        number = int(value)
    except (TypeError, ValueError):
        return default
    return max(low, min(high, number))
