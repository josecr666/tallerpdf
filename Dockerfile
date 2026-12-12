# TallerPDF: app y servidor de conversiones en un solo contenedor.
FROM python:3.12-slim-trixie

ENV DEBIAN_FRONTEND=noninteractive \
    PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    PIP_NO_CACHE_DIR=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1

# LibreOffice (Office a PDF), Chromium (HTML a PDF), Ghostscript y Tesseract (PDF/A y reparación)
# y fuentes compatibles con Calibri, Cambria, Arial y Times New Roman.
# «upgrade» instala los parches de seguridad publicados desde que se hizo la imagen base.
RUN apt-get update \
 && apt-get -y upgrade \
 && apt-get install -y --no-install-recommends \
      libreoffice-writer-nogui libreoffice-calc-nogui libreoffice-impress-nogui \
      fonts-liberation fonts-crosextra-carlito fonts-crosextra-caladea fonts-dejavu-core \
      chromium ghostscript tesseract-ocr util-linux tini \
 && rm -rf /var/lib/apt/lists/*

RUN useradd --create-home --uid 1000 taller
WORKDIR /app
COPY requirements.txt .
RUN pip install -r requirements.txt
# El código pertenece a root: el servicio puede leerlo, pero no modificarlo aunque lo ataquen.
COPY . .
RUN chmod -R a+rX,go-w /app

USER taller
ENV HOME=/home/taller \
    PORT=10000
EXPOSE 10000
# tini como proceso 1: recoge los procesos huérfanos (zombis) que dejan los programas detenidos.
ENTRYPOINT ["/usr/bin/tini", "--"]
# --limit-concurrency corta las avalanchas de conexiones; --no-server-header no anuncia el software.
CMD ["sh", "-c", "exec uvicorn main:app --host 0.0.0.0 --port ${PORT:-10000} --proxy-headers --forwarded-allow-ips '*' --timeout-keep-alive 75 --limit-concurrency 80 --no-server-header"]
