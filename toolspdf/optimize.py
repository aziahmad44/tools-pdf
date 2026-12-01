"""Kompres, perbaiki, kunci, dan buka kunci PDF."""
import shutil

import pymupdf

from .common import Result, ToolError, open_pdf, save_pdf

# (dpi di atas ini diturunkan, dpi tujuan, kualitas JPEG)
LEVELS = {
    "low": (220, 200, 85),
    "medium": (165, 140, 70),
    "high": (110, 96, 50),
}


def compress(files, options, workdir):
    upload = files[0]
    threshold, target, quality = LEVELS.get(options.get("level"), LEVELS["medium"])
    path = workdir / "hasil.pdf"
    with open_pdf(upload) as doc:
        doc.rewrite_images(dpi_threshold=threshold, dpi_target=target, quality=quality)
        try:
            doc.subset_fonts()
        except Exception:  # font tertentu tidak bisa dipangkas, hasil tetap valid
            pass
        doc.save(path, garbage=4, deflate=True, clean=True, use_objstms=1)

    notes = []
    if path.stat().st_size >= upload.path.stat().st_size:
        shutil.copyfile(upload.path, path)
        notes.append("File ini sudah ringkas, jadi dikembalikan tanpa perubahan.")
    return Result(path, f"{upload.stem}_kompres.pdf", notes)


def repair(files, options, workdir):
    upload = files[0]
    with open_pdf(upload) as doc:
        was_damaged = doc.is_repaired
        out = pymupdf.open()
        out.insert_pdf(doc)
        if out.page_count == 0:
            raise ToolError("Tidak ada halaman yang bisa diselamatkan dari file ini.")
        pages = out.page_count
        path = save_pdf(out, workdir / "hasil.pdf", clean=True)
        out.close()
    note = (f"Struktur rusak diperbaiki, {pages} halaman diselamatkan." if was_damaged
            else f"Tidak ditemukan kerusakan struktur. File disimpan ulang ({pages} halaman).")
    return Result(path, f"{upload.stem}_diperbaiki.pdf", [note])


def protect(files, options, workdir):
    upload = files[0]
    password = options.get("password") or ""
    if len(password) < 4:
        raise ToolError("Password minimal 4 karakter.")
    if len(password) > 40:
        raise ToolError("Password maksimal 40 karakter.")
    if password != (options.get("confirm") or ""):
        raise ToolError("Ulangi password tidak sama.")
    with open_pdf(upload) as doc:
        path = save_pdf(doc, workdir / "hasil.pdf",
                        encryption=pymupdf.PDF_ENCRYPT_AES_256,
                        user_pw=password, owner_pw=password)
    return Result(path, f"{upload.stem}_terkunci.pdf", ["Dienkripsi dengan AES-256."])


def unlock(files, options, workdir):
    upload = files[0]
    password = options.get("password") or ""
    with open_pdf(upload, allow_encrypted=True) as doc:
        if doc.needs_pass:
            if not doc.authenticate(password):
                raise ToolError("Password salah. Masukkan password yang dipakai membuka file ini.")
        elif not doc.metadata.get("encryption"):
            raise ToolError("File ini tidak dikunci, tidak ada yang perlu dibuka.")
        path = save_pdf(doc, workdir / "hasil.pdf", encryption=pymupdf.PDF_ENCRYPT_NONE)
    return Result(path, f"{upload.stem}_terbuka.pdf", ["Password dan pembatasan sudah dilepas."])
