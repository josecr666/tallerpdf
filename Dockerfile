# TallerPDF: app y servidor de conversiones en un solo contenedor.
FROM python:3.12-slim-trixie

ENV DEBIAN_FRONTEND=noninteractive \
    PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1

# LibreOffice (Office a PDF), Chromium (HTML a PDF), Ghostscript y Tesseract (PDF/A y reparación)
# y fuentes compatibles con Calibri, Cambria, Arial y Times New Roman.
RUN apt-get update \
 && apt-get install -y --no-install-recommends \
      libreoffice-writer-nogui libreoffice-calc-nogui libreoffice-impress-nogui \
      fonts-liberation fonts-crosextra-carlito fonts-crosextra-caladea fonts-dejavu-core \
      chromium ghostscript tesseract-ocr \
 && rm -rf /var/lib/apt/lists/*

RUN useradd --create-home --uid 1000 taller
WORKDIR /app
COPY requirements.txt .
RUN pip install -r requirements.txt
COPY --chown=taller:taller . .

USER taller
ENV HOME=/home/taller \
    PORT=10000
EXPOSE 10000
CMD ["sh", "-c", "exec uvicorn main:app --host 0.0.0.0 --port ${PORT:-10000} --proxy-headers --forwarded-allow-ips '*' --timeout-keep-alive 75"]
