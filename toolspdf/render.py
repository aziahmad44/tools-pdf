"""Render halaman menjadi gambar dengan batas ukuran yang aman."""
import pymupdf

MAX_RENDER_PIXELS = 40_000_000


def render_page(page, dpi):
    zoom = dpi / 72
    pixels = page.rect.width * page.rect.height * zoom * zoom
    if pixels > MAX_RENDER_PIXELS:
        zoom *= (MAX_RENDER_PIXELS / pixels) ** 0.5
    return page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
