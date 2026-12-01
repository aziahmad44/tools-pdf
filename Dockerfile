FROM python:3.13-slim

# LibreOffice untuk konversi Office, data bahasa Tesseract untuk OCR,
# dan font supaya tata letak tidak bergeser.
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
        libreoffice-writer libreoffice-calc libreoffice-impress \
        fonts-dejavu fonts-liberation fonts-crosextra-carlito fonts-crosextra-caladea \
        tesseract-ocr tesseract-ocr-ind tesseract-ocr-eng \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py .
COPY toolspdf ./toolspdf
COPY templates ./templates
COPY static ./static

RUN useradd --create-home toolspdf
USER toolspdf

EXPOSE 5000

CMD ["gunicorn", "--bind", "0.0.0.0:5000", "--workers", "4", "--timeout", "600", "app:app"]
