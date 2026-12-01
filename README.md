# tools-pdf

Alat PDF lengkap yang berjalan di server sendiri: Flask, PyMuPDF, dan LibreOffice.

## Alat

| Kategori | Alat |
|---|---|
| Atur halaman | Gabung, Pisah, Susun, Ambil, Hapus, Putar |
| Ringankan dan perbaiki | Kompres, Perbaiki, OCR |
| Jadikan PDF | Gambar, Word, Excel, PowerPoint |
| Ubah dari PDF | Gambar, Word, Excel, PowerPoint, Teks |
| Tambah ke halaman | Watermark, Nomor halaman |
| Keamanan | Kunci, Buka kunci |

## Menjalankan di komputer sendiri

Butuh Python 3.11+ dan [LibreOffice](https://www.libreoffice.org/) (hanya untuk Word/Excel/PowerPoint ke PDF).

```powershell
pip install -r requirements.txt
```

```powershell
python app.py
```

Buka http://127.0.0.1:5000

### Mesin Office ke PDF

Di Windows yang memiliki Microsoft Office, Word, Excel, dan PowerPoint dipakai langsung sehingga
hasilnya sama dengan "Save as PDF". Bila gagal atau tidak ada, dipakai LibreOffice. Dokumen dibuka
hanya-baca dengan makro dimatikan.

Microsoft tidak mendukung otomatisasi Office sebagai layanan server. Pakai cara ini hanya untuk
komputer sendiri; bila aplikasinya dibuka untuk orang lain, setel `OFFICE_ENGINE=libreoffice`.

### Data bahasa OCR

OCR memakai mesin Tesseract yang sudah menyatu di PyMuPDF. Taruh `ind.traineddata` dan
`eng.traineddata` dari [tessdata_fast](https://github.com/tesseract-ocr/tessdata_fast)
di folder `tessdata/`. Instalasi Tesseract di sistem juga terdeteksi otomatis.
Di Docker data bahasa sudah ikut terpasang.

### Alamat halaman

Setiap alat punya alamat sendiri yang diturunkan dari namanya, misalnya `/gabung-pdf`,
`/pdf-ke-word`, atau `/kompres-pdf`.

## Docker

```powershell
docker compose up --build
```

## Pengaturan (variabel lingkungan)

| Nama | Bawaan | Fungsi |
|---|---|---|
| `HOST` | `127.0.0.1` | Alamat yang didengarkan `python app.py` |
| `PORT` | `5000` | Port `python app.py` |
| `MAX_UPLOAD_MB` | `100` | Batas total unggahan |
| `SOFFICE_PATH` | otomatis | Lokasi LibreOffice bila tidak terdeteksi |
| `OFFICE_ENGINE` | `auto` | `libreoffice` mematikan pemakaian Microsoft Office |
| `MSOFFICE_TIMEOUT` | `120` | Batas detik per file untuk Microsoft Office |
| `TESSDATA_PREFIX` | otomatis | Folder data bahasa OCR |
| `MAX_OCR_PAGES` | `100` | Batas halaman sekali OCR |
| `FLASK_DEBUG` | mati | Isi `1` saat mengembangkan |

## Tes

```powershell
python -m unittest discover tests
```

## Menambah alat

1. Tulis fungsi `nama(files, options, workdir) -> Result` di folder `toolspdf/`.
2. Daftarkan di `toolspdf/registry.py` (nama, kategori, format file, opsi).
3. Tambahkan ikonnya di `static/js/icons.js`.

Formulir dan endpoint dibuat otomatis dari daftar tersebut.

## Batasan

- PDF ke Word, PowerPoint, dan Excel menempatkan isi sesuai koordinat aslinya. Teks bisa diedit,
  tetapi tidak mengalir ulang antarbaris seperti dokumen yang diketik dari awal.
- Tampilan paling mirip bila font di PDF juga terpasang di komputer yang membuka hasilnya.
- Gradasi warna dan pemotongan gambar (clipping) belum ditiru.
- Halaman scan di-OCR otomatis saat konversi bila data bahasa tersedia.
- OCR hanya untuk bahasa Indonesia dan Inggris. Hasilnya bergantung pada ketajaman scan,
  dan halaman yang miring tidak diluruskan otomatis.
- Pemrosesan diantrekan per proses server. Tambah worker gunicorn untuk beban lebih tinggi.
- Belum ada login atau pembatasan jumlah permintaan. Sebelum dibuka ke internet publik,
  taruh di belakang reverse proxy dengan HTTPS dan rate limit, dan isolasi container-nya
  karena LibreOffice memproses file dari pengguna.

Netlify tidak dipakai lagi: aplikasi ini butuh server Python.
