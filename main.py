"""TallerPDF: servidor de conversiones.

Hace las tareas que un navegador no puede hacer solo: Office a PDF (LibreOffice),
PDF a Word con diseño (pdf2docx), PDF a Excel (pdfplumber), PDF a PDF/A (OCRmyPDF),
reparar PDF (pikepdf y Ghostscript) y HTML a PDF (Chromium). También sirve la app
(index.html), así que todo funciona desde una sola dirección.

Los trabajos se procesan de uno en uno en segundo plano y sus archivos se borran
cuando el cliente los descarga o, como tarde, a los TALLERPDF_VIDA_MIN minutos.
"""
from __future__ import annotations

import base64
import ipaddress
import json
import logging
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import unicodedata
import uuid
import zipfile
from pathlib import Path
from urllib.parse import urlparse

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response

AQUI = Path(__file__).resolve().parent
TMP = Path(os.getenv('TALLERPDF_TMP') or tempfile.gettempdir()) / 'tallerpdf'
CLAVE = os.getenv('TALLERPDF_CLAVE', '').strip()
MAX_MB = float(os.getenv('TALLERPDF_MAX_MB', '50'))
VIDA = int(float(os.getenv('TALLERPDF_VIDA_MIN', '30')) * 60)
SIMULTANEOS = max(1, int(os.getenv('TALLERPDF_SIMULTANEOS', '1')))
PERMITIR_LOCAL = os.getenv('TALLERPDF_PERMITIR_LOCAL') == '1'
PDFA_BACKEND = os.getenv('TALLERPDF_PDFA_BACKEND', 'auto')
ORIGENES = [o.strip() for o in os.getenv('TALLERPDF_ORIGENES', '*').split(',') if o.strip()]
VERSION = '1.0.0'

log = logging.getLogger('tallerpdf')
logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s')


def _binario(*nombres: str) -> str | None:
    for n in nombres:
        p = shutil.which(n)
        if p:
            return p
    return None


SOFFICE = os.getenv('TALLERPDF_SOFFICE') or _binario('soffice', 'libreoffice')
CHROME = os.getenv('TALLERPDF_CHROME') or _binario('chromium', 'chromium-browser', 'google-chrome', 'google-chrome-stable')
GS = _binario('gs')

OFFICE_EXT = {
    '.doc', '.docx', '.docm', '.dot', '.dotx', '.odt', '.ott', '.rtf', '.txt', '.wpd',
    '.xls', '.xlsx', '.xlsm', '.xlsb', '.ods', '.csv',
    '.ppt', '.pptx', '.pptm', '.pps', '.ppsx', '.odp', '.odg',
}
HERRAMIENTAS = {
    'office-a-pdf': {'ext': OFFICE_EXT, 'max': 10, 'necesita': [SOFFICE]},
    'pdf-a-word': {'ext': {'.pdf'}, 'max': 1, 'necesita': []},
    'pdf-a-excel': {'ext': {'.pdf'}, 'max': 1, 'necesita': []},
    'pdf-a-pdfa': {'ext': {'.pdf'}, 'max': 1, 'necesita': []},
    'reparar-pdf': {'ext': {'.pdf'}, 'max': 1, 'necesita': []},
    'html-a-pdf': {'ext': set(), 'max': 0, 'necesita': [CHROME]},
}


def disponibles() -> list[str]:
    return [k for k, h in HERRAMIENTAS.items() if all(h['necesita'])]


class ErrorUsuario(Exception):
    """Error que se puede mostrar tal cual a la persona."""


class Trabajo:
    def __init__(self, herramienta: str, opciones: dict, carpeta: Path):
        self.id = carpeta.name
        self.herramienta = herramienta
        self.opciones = opciones
        self.dir = carpeta
        self.entradas: list[tuple[Path, str]] = []
        self.estado = 'en_cola'
        self.mensaje = 'En cola…'
        self.progreso = 0.0
        self.salida: Path | None = None
        self.nombre = ''
        self.info = ''
        self.creado = self.actualizado = time.time()

    def avanzar(self, mensaje: str, progreso: float | None = None):
        self.mensaje = mensaje
        if progreso is not None:
            self.progreso = max(0.0, min(1.0, progreso))
        self.actualizado = time.time()

    def publico(self) -> dict:
        return {
            'id': self.id, 'estado': self.estado, 'mensaje': self.mensaje,
            'progreso': round(self.progreso, 3), 'nombre': self.nombre, 'info': self.info,
            'tamano': self.salida.stat().st_size if self.salida and self.salida.exists() else 0,
        }


TRABAJOS: dict[str, Trabajo] = {}
CANDADO = threading.Lock()
TURNO = threading.Semaphore(SIMULTANEOS)

app = FastAPI(title='TallerPDF', version=VERSION, docs_url=None, redoc_url=None, openapi_url=None)


def _origenes() -> list[str]:
    if not ORIGENES or '*' in ORIGENES:
        return ['*']
    return [o if '://' in o else 'https://' + o for o in ORIGENES]


app.add_middleware(
    CORSMiddleware, allow_origins=_origenes(), allow_methods=['GET', 'POST', 'DELETE', 'OPTIONS'],
    allow_headers=['*'], expose_headers=['Content-Disposition'], max_age=3600,
)


@app.middleware('http')
async def limite_subida(request: Request, call_next):
    if request.method == 'POST' and request.url.path == '/api/trabajos':
        largo = request.headers.get('content-length')
        if largo and largo.isdigit() and int(largo) > MAX_MB * 1024 * 1024 + 2_000_000:
            return JSONResponse({'detail': f'El archivo supera el máximo de {MAX_MB:g} MB.'}, status_code=413)
    return await call_next(request)


def comprobar_clave(request: Request):
    if not CLAVE:
        return
    dada = request.headers.get('x-clave') or request.query_params.get('clave') or ''
    if dada != CLAVE:
        raise HTTPException(status_code=401, detail='clave')


def limpiar_nombre(nombre: str, por_defecto: str = 'archivo') -> str:
    nombre = unicodedata.normalize('NFC', Path(str(nombre)).name).strip()
    nombre = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', '_', nombre)
    return nombre[:120] or por_defecto


def borrar(tid: str):
    with CANDADO:
        t = TRABAJOS.pop(tid, None)
    if t:
        shutil.rmtree(t.dir, ignore_errors=True)


def recolector():
    while True:
        time.sleep(60)
        ahora = time.time()
        for tid, t in list(TRABAJOS.items()):
            if ahora - t.actualizado > VIDA and t.estado in ('listo', 'error'):
                borrar(tid)
            elif ahora - t.creado > VIDA * 3:
                borrar(tid)


@app.on_event('startup')
def arrancar():
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True, exist_ok=True)
    threading.Thread(target=recolector, daemon=True).start()
    log.info('TallerPDF %s listo. Herramientas: %s', VERSION, ', '.join(disponibles()))


# ---------- ayudas para procesos externos ----------

def correr(cmd: list[str], trabajo: Trabajo, timeout: int, linea=None, env: dict | None = None) -> tuple[int, str]:
    """Ejecuta un programa, pasa cada línea de su salida a `linea` y corta al agotar el tiempo."""
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, errors='replace',
                            env={**os.environ, **(env or {})}, cwd=str(trabajo.dir))
    salida: list[str] = []
    cronometro = threading.Timer(timeout, proc.kill)
    cronometro.start()
    try:
        assert proc.stdout is not None
        for l in proc.stdout:
            salida.append(l)
            if len(salida) > 400:
                del salida[:200]
            if linea:
                try:
                    linea(l.rstrip())
                except Exception:  # noqa: BLE001
                    pass
        proc.wait()
    finally:
        cronometro.cancel()
    texto = ''.join(salida)
    if proc.returncode in (-9, 137):
        raise ErrorUsuario('El proceso tardó demasiado y se detuvo. Prueba con un archivo más pequeño.')
    return proc.returncode, texto


def soffice_pdf(trabajo: Trabajo, origen: Path, filtro: str | None = None) -> Path:
    destino = trabajo.dir / 'salida'
    destino.mkdir(exist_ok=True)
    perfil = trabajo.dir / 'perfil-lo'
    conv = 'pdf' if not filtro else f'pdf:{filtro}'
    cmd = [SOFFICE, '--headless', '--invisible', '--norestore', '--nolockcheck', '--nodefault',
           '--nofirststartwizard', f'-env:UserInstallation={perfil.as_uri()}']
    if origen.suffix.lower() == '.csv':
        muestra = origen.read_bytes()[:4096].decode('utf-8', 'replace')
        sep = 59 if muestra.count(';') > muestra.count(',') else 9 if muestra.count('\t') > muestra.count(',') else 44
        cmd.append(f'--infilter=CSV:{sep},34,76,1')
    cmd += ['--convert-to', conv, '--outdir', str(destino), str(origen)]
    codigo, texto = correr(cmd, trabajo, 300, env={'HOME': str(perfil)})
    pdf = destino / (origen.stem + '.pdf')
    if not pdf.exists() or pdf.stat().st_size == 0:
        log.warning('LibreOffice %s: %s', codigo, texto[-800:])
        raise ErrorUsuario(f'No se pudo convertir «{origen.name}». ¿Está dañado o protegido con contraseña?')
    return pdf


def unir_pdfs(pdfs: list[Path], destino: Path):
    import pikepdf
    with pikepdf.new() as nuevo:
        for p in pdfs:
            with pikepdf.open(p) as doc:
                nuevo.pages.extend(doc.pages)
        nuevo.save(destino)


def empaquetar(archivos: list[tuple[Path, str]], destino: Path):
    usados: set[str] = set()
    with zipfile.ZipFile(destino, 'w', zipfile.ZIP_STORED) as z:
        for ruta, nombre in archivos:
            base, ext = os.path.splitext(nombre)
            n, k = nombre, 2
            while n in usados:
                n, k = f'{base}-{k}{ext}', k + 1
            usados.add(n)
            z.write(ruta, n)


def tiene_texto(pdf: Path, paginas: int = 5) -> bool:
    try:
        import pikepdf
        with pikepdf.open(pdf) as doc:
            for pagina in list(doc.pages)[:paginas]:
                fuentes = pagina.resources.get('/Font') if '/Resources' in pagina.obj else None
                if fuentes and len(fuentes.keys()) > 0:
                    return True
    except Exception:  # noqa: BLE001
        return True
    return False


# ---------- herramientas ----------

def office_a_pdf(t: Trabajo):
    n = len(t.entradas)
    pdfs: list[tuple[Path, str]] = []
    for i, (ruta, nombre) in enumerate(t.entradas):
        t.avanzar(f'Convirtiendo «{nombre}» ({i + 1} de {n})…', 0.05 + 0.85 * i / n)
        filtro = None
        if ruta.suffix.lower() in {'.xls', '.xlsx', '.xlsm', '.xlsb', '.ods', '.csv'} and t.opciones.get('una_pagina'):
            filtro = 'calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}'
        pdf = soffice_pdf(t, ruta, filtro)
        final = t.dir / 'salida' / f'r{i}.pdf'
        pdf.rename(final)
        pdfs.append((final, os.path.splitext(nombre)[0] + '.pdf'))
    if n == 1:
        t.salida, t.nombre = pdfs[0]
    elif t.opciones.get('unir'):
        t.avanzar('Uniendo los PDF…', 0.95)
        t.salida, t.nombre = t.dir / 'unidos.pdf', 'documentos_unidos.pdf'
        unir_pdfs([p for p, _ in pdfs], t.salida)
    else:
        t.salida, t.nombre = t.dir / 'pdfs.zip', 'documentos_pdf.zip'
        empaquetar(pdfs, t.salida)
    t.info = f'{n} archivo{"s" if n != 1 else ""} convertido{"s" if n != 1 else ""}'


def pdf_a_word(t: Trabajo):
    ruta, nombre = t.entradas[0]
    destino = t.dir / 'salida.docx'
    escaneado = not tiene_texto(ruta)
    t.avanzar('Analizando el diseño del PDF…', 0.05)

    def linea(l: str):
        m = re.search(r'\((\d+)/(\d+)\)\s*Page', l)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            t.avanzar(f'Convirtiendo la página {a} de {b}…', 0.1 + 0.85 * a / max(b, 1))

    codigo, texto = correr([sys.executable, str(AQUI / 'procesos.py'), 'word', str(ruta), str(destino)], t, 900, linea)
    if codigo != 0 or not destino.exists():
        log.warning('pdf2docx %s: %s', codigo, texto[-1200:])
        raise ErrorUsuario('No se pudo convertir este PDF a Word.')
    t.salida, t.nombre = destino, os.path.splitext(nombre)[0] + '.docx'
    t.info = 'El PDF parece escaneado: usa antes «OCR PDF» para que el texto sea editable.' if escaneado else 'Diseño, imágenes y tablas conservados en lo posible'


def pdf_a_excel(t: Trabajo):
    ruta, nombre = t.entradas[0]
    destino = t.dir / 'salida.xlsx'
    t.avanzar('Buscando tablas…', 0.05)
    datos: dict = {}

    def linea(l: str):
        m = re.match(r'PAGINA (\d+)/(\d+)', l)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            t.avanzar(f'Leyendo la página {a} de {b}…', 0.05 + 0.9 * a / max(b, 1))
        elif l.startswith('{'):
            datos.update(json.loads(l))

    codigo, texto = correr([sys.executable, str(AQUI / 'procesos.py'), 'excel', str(ruta), str(destino)], t, 900, linea)
    if codigo != 0 or not destino.exists():
        log.warning('excel %s: %s', codigo, texto[-1200:])
        raise ErrorUsuario('No se pudieron extraer las tablas de este PDF.')
    t.salida, t.nombre = destino, os.path.splitext(nombre)[0] + '.xlsx'
    n = int(datos.get('tablas', 0))
    t.info = f'{n} tabla{"s" if n != 1 else ""} encontrada{"s" if n != 1 else ""}' if n else 'No se encontraron tablas: se copió el texto línea por línea'


def pdf_a_pdfa(t: Trabajo):
    ruta, nombre = t.entradas[0]
    nivel = str(t.opciones.get('nivel', '2'))
    if nivel not in {'1', '2', '3'}:
        nivel = '2'
    destino = t.dir / 'salida.pdf'
    t.avanzar('Convirtiendo a PDF/A…', 0.1)
    cmd = [sys.executable, '-m', 'ocrmypdf', '--ocr-engine', 'none', '--skip-text', '--output-type', f'pdfa-{nivel}',
           '--pdfa-backend', PDFA_BACKEND, '--jobs', '1', '--optimize', '1', str(ruta), str(destino)]
    if not GS:
        cmd[3:3] = ['--rasterizer', 'pypdfium']
    codigo, texto = correr(cmd, t, 900)
    if codigo == 8:
        raise ErrorUsuario('El PDF está protegido con contraseña. Desbloquéalo primero.')
    if codigo != 0 or not destino.exists():
        log.warning('ocrmypdf %s: %s', codigo, texto[-1500:])
        raise ErrorUsuario('No se pudo convertir este PDF a PDF/A.')
    t.salida, t.nombre = destino, os.path.splitext(nombre)[0] + f'_PDFA-{nivel}b.pdf'
    t.info = f'PDF/A-{nivel}b para archivo a largo plazo'


def reparar_pdf(t: Trabajo):
    import pikepdf
    ruta, nombre = t.entradas[0]
    destino = t.dir / 'salida.pdf'
    t.avanzar('Reconstruyendo la estructura del PDF…', 0.2)
    metodo = ''
    try:
        with pikepdf.open(ruta, attempt_recovery=True) as doc:
            paginas = len(doc.pages)
            if paginas == 0:
                raise ValueError('sin páginas')
            doc.remove_unreferenced_resources()
            doc.save(destino, fix_metadata_version=True)
        metodo = 'qpdf'
    except Exception as e:  # noqa: BLE001
        log.info('pikepdf no pudo: %s', e)
        if not GS:
            raise ErrorUsuario('No se pudo reparar este archivo: está demasiado dañado.')
        t.avanzar('Reescribiendo el PDF con Ghostscript…', 0.5)
        codigo, texto = correr([GS, '-q', '-dNOPAUSE', '-dBATCH', '-dSAFER', '-sDEVICE=pdfwrite',
                                '-dPDFSETTINGS=/default', f'-sOutputFile={destino}', str(ruta)], t, 600)
        if codigo != 0 or not destino.exists() or destino.stat().st_size < 200:
            raise ErrorUsuario('No se pudo reparar este archivo: está demasiado dañado.')
        with pikepdf.open(destino) as doc:
            paginas = len(doc.pages)
        metodo = 'Ghostscript'
    t.salida, t.nombre = destino, os.path.splitext(nombre)[0] + '_reparado.pdf'
    t.info = f'{paginas} página{"s" if paginas != 1 else ""} recuperada{"s" if paginas != 1 else ""} ({metodo})'


PAPEL = {'a4': (8.27, 11.69), 'carta': (8.5, 11.0), 'oficio': (8.5, 13.0), 'legal': (8.5, 14.0)}


def comprobar_url(url: str) -> str:
    url = url.strip()
    if not re.match(r'^https?://', url, re.I):
        url = 'https://' + url
    p = urlparse(url)
    if p.scheme not in ('http', 'https') or not p.hostname:
        raise ErrorUsuario('Escribe una dirección web válida, por ejemplo https://www.ejemplo.com')
    if not PERMITIR_LOCAL:
        try:
            ips = {i[4][0] for i in socket.getaddrinfo(p.hostname, None)}
        except socket.gaierror as e:
            raise ErrorUsuario(f'No se encontró el sitio «{p.hostname}».') from e
        for ip in ips:
            a = ipaddress.ip_address(ip.split('%')[0])
            if a.is_private or a.is_loopback or a.is_link_local or a.is_reserved or a.is_multicast:
                raise ErrorUsuario('Esa dirección no está permitida.')
    return url


class CDP:
    """Cliente mínimo del protocolo de depuración de Chromium."""

    def __init__(self, url_ws: str):
        import websocket
        self.ws = websocket.create_connection(url_ws, timeout=120, suppress_origin=True)
        self.n = 0
        self.eventos: list[dict] = []

    def llamar(self, metodo: str, params: dict | None = None, espera: float = 60):
        self.n += 1
        mid = self.n
        self.ws.send(json.dumps({'id': mid, 'method': metodo, 'params': params or {}}))
        limite = time.time() + espera
        while time.time() < limite:
            self.ws.settimeout(max(0.5, limite - time.time()))
            msg = json.loads(self.ws.recv())
            if msg.get('id') == mid:
                if 'error' in msg:
                    raise RuntimeError(msg['error'].get('message', 'error'))
                return msg.get('result', {})
            self.eventos.append(msg)
        raise TimeoutError(metodo)

    def esperar(self, evento: str, espera: float) -> bool:
        if any(e.get('method') == evento for e in self.eventos):
            return True
        limite = time.time() + espera
        while time.time() < limite:
            self.ws.settimeout(max(0.5, limite - time.time()))
            try:
                msg = json.loads(self.ws.recv())
            except Exception:  # noqa: BLE001
                return False
            if msg.get('method') == evento:
                return True
        return False

    def cerrar(self):
        try:
            self.ws.close()
        except Exception:  # noqa: BLE001
            pass


def html_a_pdf(t: Trabajo):
    import urllib.request
    o = t.opciones
    url = comprobar_url(str(o.get('url', '')))
    ancho, alto = PAPEL.get(str(o.get('papel', 'a4')), PAPEL['a4'])
    with socket.socket() as s:
        s.bind(('127.0.0.1', 0))
        puerto = s.getsockname()[1]
    perfil = t.dir / 'perfil-chrome'
    t.avanzar('Abriendo el navegador del servidor…', 0.05)
    proc = subprocess.Popen([
        CHROME, '--headless=new', '--no-sandbox', '--disable-gpu', '--disable-dev-shm-usage', '--disable-extensions',
        '--no-first-run', '--no-default-browser-check', '--hide-scrollbars', '--mute-audio', '--disable-sync',
        '--disable-background-networking', '--password-store=basic', '--lang=es-CO',
        f'--user-data-dir={perfil}', f'--remote-debugging-port={puerto}', '--remote-allow-origins=*', 'about:blank',
    ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    cdp = None
    try:
        ws_url = None
        limite = time.time() + 90
        while time.time() < limite and not ws_url:
            try:
                with urllib.request.urlopen(f'http://127.0.0.1:{puerto}/json/list', timeout=3) as r:
                    paginas = [p for p in json.load(r) if p.get('type') == 'page']
                    ws_url = paginas[0]['webSocketDebuggerUrl'] if paginas else None
            except Exception:  # noqa: BLE001
                time.sleep(0.5)
        if not ws_url:
            raise ErrorUsuario('El navegador del servidor no arrancó. Inténtalo de nuevo.')
        cdp = CDP(ws_url)
        cdp.llamar('Page.enable')
        if o.get('pantalla', True):
            cdp.llamar('Emulation.setEmulatedMedia', {'media': 'screen'})
        t.avanzar(f'Cargando {urlparse(url).hostname}…', 0.25)
        r = cdp.llamar('Page.navigate', {'url': url}, 90)
        if r.get('errorText'):
            raise ErrorUsuario(f'No se pudo abrir la página ({r["errorText"]}).')
        cdp.esperar('Page.loadEventFired', 90)
        t.avanzar('Esperando a que termine de cargar…', 0.6)
        cdp.llamar('Runtime.evaluate', {'expression': 'new Promise(r=>{let y=0;const s=()=>{window.scrollBy(0,800);y+=800;if(y<document.body.scrollHeight&&y<20000)setTimeout(s,120);else{window.scrollTo(0,0);setTimeout(r,600)}};s()})', 'awaitPromise': True}, 60)
        titulo = cdp.llamar('Runtime.evaluate', {'expression': 'document.title', 'returnByValue': True}).get('result', {}).get('value') or ''
        t.avanzar('Generando el PDF…', 0.8)
        m = float(o.get('margen', 0.4))
        res = cdp.llamar('Page.printToPDF', {
            'paperWidth': ancho, 'paperHeight': alto, 'landscape': bool(o.get('horizontal')),
            'printBackground': True, 'marginTop': m, 'marginBottom': m, 'marginLeft': m, 'marginRight': m,
            'preferCSSPageSize': False,
        }, 180)
        destino = t.dir / 'salida.pdf'
        destino.write_bytes(base64.b64decode(res['data']))
    except ErrorUsuario:
        raise
    except Exception as e:  # noqa: BLE001
        log.warning('html: %s', e)
        raise ErrorUsuario('No se pudo convertir esa página web. Comprueba la dirección o inténtalo más tarde.') from e
    finally:
        if cdp:
            cdp.cerrar()
        proc.kill()
        shutil.rmtree(perfil, ignore_errors=True)
    base = limpiar_nombre(titulo or urlparse(url).hostname or 'pagina', 'pagina')
    base = re.sub(r'\s+', ' ', base).strip()[:80] or 'pagina'
    t.salida, t.nombre = destino, base + '.pdf'
    t.info = urlparse(url).hostname or ''


PROCESOS = {
    'office-a-pdf': office_a_pdf, 'pdf-a-word': pdf_a_word, 'pdf-a-excel': pdf_a_excel,
    'pdf-a-pdfa': pdf_a_pdfa, 'reparar-pdf': reparar_pdf, 'html-a-pdf': html_a_pdf,
}


def ejecutar(t: Trabajo):
    with TURNO:
        t.estado = 'procesando'
        t.avanzar('Procesando…', 0.02)
        inicio = time.time()
        try:
            PROCESOS[t.herramienta](t)
            if not t.salida or not t.salida.exists():
                raise ErrorUsuario('No se generó ningún archivo.')
            t.estado = 'listo'
            t.avanzar('Listo', 1.0)
        except ErrorUsuario as e:
            t.estado = 'error'
            t.avanzar(str(e))
        except Exception as e:  # noqa: BLE001
            log.exception('Fallo en %s', t.herramienta)
            t.estado = 'error'
            t.avanzar(f'Error inesperado del servidor: {e}')
        finally:
            for ruta, _ in t.entradas:
                ruta.unlink(missing_ok=True)
            for carpeta in ('perfil-lo', 'perfil-chrome'):
                shutil.rmtree(t.dir / carpeta, ignore_errors=True)
            log.info('%s %s en %.1f s: %s', t.herramienta, t.estado, time.time() - inicio, t.mensaje)


# ---------- rutas ----------

@app.get('/api/salud')
def salud():
    pendientes = sum(1 for t in TRABAJOS.values() if t.estado in ('en_cola', 'procesando'))
    return {'ok': True, 'version': VERSION, 'herramientas': disponibles(), 'clave': bool(CLAVE), 'max_mb': MAX_MB, 'pendientes': pendientes}


@app.post('/api/trabajos')
async def crear_trabajo(request: Request, herramienta: str = Form(...), opciones: str = Form('{}'),
                        archivos: list[UploadFile] = File(default=[])):
    comprobar_clave(request)
    h = HERRAMIENTAS.get(herramienta)
    if not h:
        raise HTTPException(404, 'Herramienta desconocida.')
    if herramienta not in disponibles():
        raise HTTPException(503, 'Esta herramienta no está instalada en el servidor.')
    try:
        opts = json.loads(opciones or '{}')
        if not isinstance(opts, dict):
            raise ValueError
    except ValueError as e:
        raise HTTPException(400, 'Opciones no válidas.') from e
    archivos = [a for a in archivos if a and a.filename]
    if h['max'] == 0 and archivos:
        raise HTTPException(400, 'Esta herramienta no recibe archivos.')
    if h['max'] and not archivos:
        raise HTTPException(400, 'Falta el archivo.')
    if len(archivos) > h['max']:
        raise HTTPException(400, f'Envía como máximo {h["max"]} archivos a la vez.')
    carpeta = TMP / uuid.uuid4().hex
    carpeta.mkdir(parents=True)
    t = Trabajo(herramienta, opts, carpeta)
    total = 0
    try:
        for i, subida in enumerate(archivos):
            nombre = limpiar_nombre(subida.filename, f'archivo{i}')
            ext = os.path.splitext(nombre)[1].lower()
            if ext not in h['ext']:
                raise HTTPException(400, f'Tipo de archivo no admitido: «{nombre}».')
            ruta = carpeta / f'entrada{i}{ext}'
            with ruta.open('wb') as f:
                while True:
                    trozo = await subida.read(1024 * 1024)
                    if not trozo:
                        break
                    total += len(trozo)
                    if total > MAX_MB * 1024 * 1024:
                        raise HTTPException(413, f'Los archivos superan el máximo de {MAX_MB:g} MB.')
                    f.write(trozo)
            t.entradas.append((ruta, nombre))
    except BaseException:
        shutil.rmtree(carpeta, ignore_errors=True)
        raise
    with CANDADO:
        TRABAJOS[t.id] = t
    threading.Thread(target=ejecutar, args=(t,), daemon=True).start()
    return {'id': t.id}


def _trabajo(tid: str) -> Trabajo:
    t = TRABAJOS.get(tid)
    if not t:
        raise HTTPException(404, 'El trabajo no existe o ya se borró.')
    return t


@app.get('/api/trabajos/{tid}')
def estado_trabajo(tid: str, request: Request):
    comprobar_clave(request)
    return _trabajo(tid).publico()


@app.get('/api/trabajos/{tid}/archivo')
def descargar(tid: str, request: Request):
    comprobar_clave(request)
    t = _trabajo(tid)
    if t.estado != 'listo' or not t.salida:
        raise HTTPException(409, 'El resultado todavía no está listo.')
    t.actualizado = time.time()
    return FileResponse(t.salida, filename=t.nombre, media_type='application/octet-stream')


@app.delete('/api/trabajos/{tid}')
def eliminar(tid: str, request: Request):
    comprobar_clave(request)
    borrar(tid)
    return {'ok': True}


@app.get('/')
@app.get('/index.html')
def inicio():
    pagina = AQUI / 'index.html'
    if not pagina.exists():
        return JSONResponse({'ok': True, 'mensaje': 'Servidor de TallerPDF en marcha.'})
    return FileResponse(pagina, media_type='text/html', headers={'Cache-Control': 'no-cache'})


@app.get('/favicon.ico')
def favicon():
    return Response(status_code=204)
