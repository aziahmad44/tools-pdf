"""Gabung, pisah, susun, hapus, dan putar halaman."""
import json

import pymupdf

from .common import (Result, ToolError, open_pdf, parse_ranges, save_pdf,
                     selected_pages, to_int, zip_files)


def _subset(source, indexes, path):
    out = pymupdf.open()
    for index in indexes:
        out.insert_pdf(source, from_page=index, to_page=index)
    save_pdf(out, path)
    out.close()
    return path


def merge(files, options, workdir):
    out = pymupdf.open()
    for upload in files:
        with open_pdf(upload) as doc:
            out.insert_pdf(doc)
    total = out.page_count
    path = save_pdf(out, workdir / "hasil.pdf")
    out.close()
    return Result(path, "gabungan.pdf", [f"{len(files)} file menjadi {total} halaman."])


def split(files, options, workdir):
    upload = files[0]
    mode = options.get("mode", "ranges")
    with open_pdf(upload) as doc:
        total = doc.page_count
        if mode == "each":
            groups = [[i] for i in range(total)]
        elif mode == "every":
            size = to_int(options.get("every"), 2, 1, total)
            groups = [list(range(i, min(i + size, total))) for i in range(0, total, size)]
        else:
            groups = parse_ranges(options.get("ranges"), total)
        if len(groups) > 500:
            raise ToolError("Hasilnya lebih dari 500 file. Perbesar jumlah halaman per file.")

        parts = []
        for number, group in enumerate(groups, 1):
            first, last = group[0] + 1, group[-1] + 1
            label = f"{first}" if first == last else f"{first}-{last}"
            name = f"{upload.stem[:60]}_{number:03d}_hal-{label}.pdf"
            parts.append(_subset(doc, group, workdir / name))

    if len(parts) == 1:
        return Result(parts[0], parts[0].name, ["1 file PDF dibuat."])
    archive = zip_files(parts, workdir / "pisahan.zip")
    return Result(archive, f"{upload.stem}_pisahan.zip", [f"{len(parts)} file PDF dibuat."])


def extract_pages(files, options, workdir):
    upload = files[0]
    with open_pdf(upload) as doc:
        if not (options.get("ranges") or "").strip():
            raise ToolError("Pilih halaman yang mau diambil.")
        pages = selected_pages(options.get("ranges"), doc.page_count)
        path = _subset(doc, pages, workdir / "hasil.pdf")
    return Result(path, f"{upload.stem}_ekstrak.pdf", [f"{len(pages)} halaman diambil."])


def remove_pages(files, options, workdir):
    upload = files[0]
    with open_pdf(upload) as doc:
        if not (options.get("ranges") or "").strip():
            raise ToolError("Pilih halaman yang mau dihapus.")
        drop = set(selected_pages(options.get("ranges"), doc.page_count))
        keep = [i for i in range(doc.page_count) if i not in drop]
        if not keep:
            raise ToolError("Semua halaman terpilih. Sisakan minimal satu halaman.")
        path = _subset(doc, keep, workdir / "hasil.pdf")
    return Result(path, f"{upload.stem}_dirapikan.pdf",
                  [f"{len(drop)} halaman dihapus, tersisa {len(keep)}."])


def organize(files, options, workdir):
    """options["pages"] = JSON [{"p": indeks_asal, "r": putaran_tambahan}, ...]."""
    upload = files[0]
    try:
        plan = [(int(item["p"]), int(item.get("r", 0)))
                for item in json.loads(options.get("pages") or "[]")]
    except (ValueError, KeyError, TypeError, AttributeError):
        raise ToolError("Susunan halaman tidak terbaca. Muat ulang file lalu coba lagi.") from None
    if not plan:
        raise ToolError("Sisakan minimal satu halaman.")

    with open_pdf(upload) as doc:
        out = pymupdf.open()
        for index, turn in plan:
            if not 0 <= index < doc.page_count or turn % 90:
                raise ToolError("Susunan halaman tidak cocok dengan dokumen ini.")
            out.insert_pdf(doc, from_page=index, to_page=index)
            page = out[-1]
            page.set_rotation((page.rotation + turn) % 360)
        path = save_pdf(out, workdir / "hasil.pdf")
        out.close()
    return Result(path, f"{upload.stem}_disusun.pdf", [f"{len(plan)} halaman tersimpan."])


def rotate(files, options, workdir):
    upload = files[0]
    angle = to_int(options.get("angle"), 90, 90, 270)
    if angle % 90:
        raise ToolError("Sudut putar harus 90, 180, atau 270.")
    with open_pdf(upload) as doc:
        pages = selected_pages(options.get("ranges"), doc.page_count)
        for index in pages:
            page = doc[index]
            page.set_rotation((page.rotation + angle) % 360)
        path = save_pdf(doc, workdir / "hasil.pdf")
    return Result(path, f"{upload.stem}_diputar.pdf", [f"{len(pages)} halaman diputar {angle}°."])
