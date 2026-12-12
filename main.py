"""TallerPDF: servidor de conversiones.

Hace las tareas que un navegador no puede hacer solo: Office a PDF (LibreOffice),
PDF a Word con diseño (pdf2docx), PDF a Excel (pdfplumber), PDF a PDF/A (OCRmyPDF),
reparar PDF (pikepdf y Ghostscript) y HTML a PDF (Chromium). También sirve la app
(index.html), así que todo funciona desde una sola dirección.

Los trabajos se procesan de uno en uno en segundo plano y sus archivos se borran
cuando el cliente los descarga o, como tarde, a los TALLERPDF_VIDA_MIN minutos.

Seguridad (el servidor es público, así que todo lo que llega se trata como hostil):
- Límites por persona (IP real que pone Cloudflare), por minuto, hora y día, y una cola
  total máxima, para que nadie pueda acaparar el servidor gratuito.
- Cada programa externo corre en su propio grupo de procesos, vigilado: se detiene si se
  pasa de tiempo o de memoria, y no puede escribir archivos gigantes.
- Los archivos se validan por su contenido real, no solo por la extensión, y se rechazan
  las «bombas zip».
- LibreOffice no tiene red, no ejecuta macros ni actualiza vínculos externos.
- Chromium sale a internet solo a través de un proxy propio que bloquea direcciones
  internas (SSRF) y puertos raros, y corre sin JIT de JavaScript.
- Cabeceras de seguridad (CSP, HSTS, nosniff…), CORS cerrado a las páginas de TallerPDF
  y mensajes de error que no revelan detalles internos.
"""
from __future__ import annotations

import base64
import collections
import hmac
import ipaddress
import json
import logging
import os
import re
import select
import shutil
import signal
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


def _num(nombre: str, defecto: float) -> float:
    try:
        return float(os.getenv(nombre, defecto))
    except ValueError:
        return defecto


CLAVE = os.getenv('TALLERPDF_CLAVE', '').strip()
MAX_MB = _num('TALLERPDF_MAX_MB', 50)
VIDA = int(_num('TALLERPDF_VIDA_MIN', 30) * 60)
SIMULTANEOS = max(1, int(_num('TALLERPDF_SIMULTANEOS', 1)))
PERMITIR_LOCAL = os.getenv('TALLERPDF_PERMITIR_LOCAL') == '1'   # solo para pruebas en tu propio equipo
PDFA_BACKEND = os.getenv('TALLERPDF_PDFA_BACKEND', 'auto')
ORIGENES = [o.strip() for o in os.getenv(
    'TALLERPDF_ORIGENES', 'https://josecr666.github.io,https://tallerpdf.onrender.com').split(',') if o.strip()]
# Límites contra el abuso (se cambian con variables de entorno en Render).
POR_HORA = int(_num('TALLERPDF_POR_HORA', 30))                   # conversiones por persona y hora
POR_DIA = int(_num('TALLERPDF_POR_DIA', 150))                    # conversiones por persona y día
ACTIVOS_POR_PERSONA = int(_num('TALLERPDF_ACTIVOS_POR_PERSONA', 2))
COLA_MAX = int(_num('TALLERPDF_COLA_MAX', 6))                    # trabajos pendientes en total
PETICIONES_MIN = int(_num('TALLERPDF_PETICIONES_MIN', 240))      # peticiones a la API por persona y minuto
MEMORIA_MB = int(_num('TALLERPDF_MEMORIA_MB', 360))              # memoria máxima de cada programa externo
MEMORIA_CHROME_MB = int(_num('TALLERPDF_MEMORIA_CHROME_MB', 400))  # la de Chromium, que necesita algo más
DISCO_MIN_MB = int(_num('TALLERPDF_DISCO_MIN_MB', 700))          # espacio libre mínimo para aceptar trabajos
ARCHIVO_MAX_MB = int(_num('TALLERPDF_ARCHIVO_MAX_MB', 400))      # archivo más grande que puede escribir un programa
PAGINAS_MAX = {'pdf-a-word': 80, 'pdf-a-excel': 150, 'pdf-a-pdfa': 300}
VERSION = '1.1.0'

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
PRLIMIT = _binario('prlimit')

OFFICE_EXT = {
    '.doc', '.docx', '.docm', '.dot', '.dotx', '.odt', '.ott', '.rtf', '.txt', '.wpd',
    '.xls', '.xlsx', '.xlsm', '.xlsb', '.ods', '.csv',
    '.ppt', '.pptx', '.pptm', '.pps', '.ppsx', '.odp', '.odg',
}
ZIP_EXT = {'.docx', '.docm', '.dotx', '.xlsx', '.xlsm', '.xlsb', '.pptx', '.pptm', '.ppsx',
           '.odt', '.ott', '.ods', '.odp', '.odg'}
OLE_EXT = {'.doc', '.dot', '.xls', '.ppt', '.pps'}
OLE_FIRMA = bytes.fromhex('d0cf11e0a1b11ae1')
HERRAMIENTAS = {
    'office-a-pdf': {'ext': OFFICE_EXT, 'max': 10, 'necesita': [SOFFICE]},
    'pdf-a-word': {'ext': {'.pdf'}, 'max': 1, 'necesita': []},
    'pdf-a-excel': {'ext': {'.pdf'}, 'max': 1, 'necesita': []},
    'pdf-a-pdfa': {'ext': {'.pdf'}, 'max': 1, 'necesita': []},
    'reparar-pdf': {'ext': {'.pdf'}, 'max': 1, 'necesita': []},
    'html-a-pdf': {'ext': set(), 'max': 0, 'necesita': [CHROME]},
}
# Opciones que acepta cada herramienta; cualquier otra se descarta.
OPCIONES = {
    'office-a-pdf': {'unir', 'una_pagina'},
    'pdf-a-pdfa': {'nivel'},
    'html-a-pdf': {'url', 'papel', 'margen', 'horizontal', 'pantalla'},
}


def disponibles() -> list[str]:
    return [k for k, h in HERRAMIENTAS.items() if all(h['necesita'])]


class ErrorUsuario(Exception):
    """Error que se puede mostrar tal cual a la persona."""


class Trabajo:
    def __init__(self, herramienta: str, opciones: dict, carpeta: Path, ip: str = ''):
        self.id = carpeta.name
        self.herramienta = herramienta
        self.opciones = opciones
        self.dir = carpeta
        self.ip = ip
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


# ---------- quién pide y cuánto ----------

def ip_cliente(request: Request) -> str:
    """IP de quien hace la petición.

    En Render, Cloudflare la pone en True-Client-IP y no se puede falsificar. X-Forwarded-For
    sí se puede (Render solo le añade datos), así que no se usa para los límites.
    """
    for cabecera in ('true-client-ip', 'cf-connecting-ip'):
        valor = request.headers.get(cabecera, '').strip()
        if valor:
            try:
                ip = ipaddress.ip_address(valor)
            except ValueError:
                break
            # Una conexión IPv6 de hogar tiene un bloque /64 entero: cuenta como una sola persona.
            return str(ipaddress.ip_network(f'{ip}/64', strict=False)) if ip.version == 6 else str(ip)
    return request.client.host if request.client else 'desconocida'


class Guardia:
    """Cuenta peticiones y conversiones por persona para frenar abusos."""

    def __init__(self):
        self.candado = threading.Lock()
        self.peticiones: dict[str, collections.deque] = {}
        self.trabajos: dict[str, collections.deque] = {}

    def peticion(self, ip: str) -> bool:
        ahora = time.time()
        with self.candado:
            d = self.peticiones.setdefault(ip, collections.deque())
            while d and ahora - d[0] > 60:
                d.popleft()
            if len(d) >= PETICIONES_MIN:
                return False
            d.append(ahora)
            return True

    def rechazo(self, ip: str) -> tuple[int, str] | None:
        """Motivo para no aceptar otro trabajo de esta persona, o None. Se llama con CANDADO tomado."""
        pendientes = [t for t in TRABAJOS.values() if t.estado in ('en_cola', 'procesando')]
        if sum(1 for t in pendientes if t.ip == ip) >= ACTIVOS_POR_PERSONA:
            return 429, 'Ya tienes conversiones en curso en el servidor. Espera a que terminen.'
        if len(pendientes) >= COLA_MAX:
            return 503, 'El servidor está ocupado con otras conversiones. Inténtalo de nuevo en un momento.'
        ahora = time.time()
        with self.candado:
            d = list(self.trabajos.get(ip) or ())
        if sum(1 for x in d if ahora - x <= 3600) >= POR_HORA:
            return 429, f'Llegaste al límite de {POR_HORA} conversiones por hora del servidor gratuito. Inténtalo más tarde.'
        if sum(1 for x in d if ahora - x <= 86400) >= POR_DIA:
            return 429, f'Llegaste al límite de {POR_DIA} conversiones por día del servidor gratuito. Inténtalo mañana.'
        return None

    def anotar(self, ip: str):
        with self.candado:
            self.trabajos.setdefault(ip, collections.deque()).append(time.time())

    def limpiar(self):
        ahora = time.time()
        with self.candado:
            for tabla, ventana in ((self.peticiones, 60), (self.trabajos, 86400)):
                for ip in list(tabla):
                    d = tabla[ip]
                    while d and ahora - d[0] > ventana:
                        d.popleft()
                    if not d:
                        del tabla[ip]


GUARDIA = Guardia()

# La misma política va como <meta> dentro de la página publicada (GitHub Pages no permite cabeceras).
CSP_PAGINA = (
    "default-src 'none'; script-src 'self' 'unsafe-inline' 'wasm-unsafe-eval' https://cdn.jsdelivr.net; "
    "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com; font-src 'self' data: https://fonts.gstatic.com; "
    "img-src 'self' data: blob:; connect-src 'self' data: blob: https://cdn.jsdelivr.net https://tallerpdf.onrender.com; "
    "worker-src 'self' blob:; manifest-src 'self'; base-uri 'none'; form-action 'none'; object-src 'none'; "
    "frame-ancestors 'none'"
)


def poner_cabeceras(r: Response, ruta: str):
    h = r.headers
    h.setdefault('X-Content-Type-Options', 'nosniff')
    h.setdefault('Referrer-Policy', 'no-referrer')
    h.setdefault('Strict-Transport-Security', 'max-age=31536000')
    h.setdefault('Permissions-Policy', 'camera=(), microphone=(), geolocation=(), payment=(), usb=()')
    if ruta.startswith('/api/'):
        h.setdefault('Cache-Control', 'no-store')
    else:
        h['Content-Security-Policy'] = CSP_PAGINA
        h['X-Frame-Options'] = 'DENY'
        h['Cross-Origin-Opener-Policy'] = 'same-origin'


def _json(status: int, detalle: str, **extra) -> JSONResponse:
    return JSONResponse({'detail': detalle, **extra}, status_code=status,
                        headers={'Retry-After': '20'} if status in (429, 503) else None)


@app.middleware('http')
async def guardian(request: Request, call_next):
    ruta = request.url.path
    respuesta = None
    if ruta.startswith('/api/'):
        ip = ip_cliente(request)
        if not GUARDIA.peticion(ip):
            log.warning('Demasiadas peticiones de %s', ip)
            respuesta = _json(429, 'Demasiadas peticiones seguidas. Espera un momento.')
        elif request.method == 'POST' and ruta == '/api/trabajos':
            largo = request.headers.get('content-length', '')
            if not largo.isdigit():
                respuesta = _json(411, 'Falta el tamaño de la subida.')
            elif int(largo) > MAX_MB * 1024 * 1024 + 2_000_000:
                respuesta = _json(413, f'El archivo supera el máximo de {MAX_MB:g} MB.')
            else:
                with CANDADO:
                    motivo = GUARDIA.rechazo(ip)
                if motivo:
                    log.info('Trabajo rechazado (%s) de %s', motivo[0], ip)
                    respuesta = _json(motivo[0], motivo[1], ocupado=motivo[0] == 503)
    if respuesta is None:
        respuesta = await call_next(request)
    poner_cabeceras(respuesta, ruta)
    return respuesta


def _origenes() -> list[str]:
    if not ORIGENES or '*' in ORIGENES:
        return ['*']
    return [o.rstrip('/') if '://' in o else 'https://' + o.rstrip('/') for o in ORIGENES]


# Se añade después del guardián para envolverlo: así también los rechazos llevan cabeceras CORS
# y la página publicada en otro sitio puede leer el motivo.
app.add_middleware(
    CORSMiddleware, allow_origins=_origenes(), allow_methods=['GET', 'POST', 'DELETE'],
    allow_headers=['X-Clave', 'Content-Type'], expose_headers=['Content-Disposition'], max_age=3600,
)


def comprobar_clave(request: Request):
    if CLAVE and not hmac.compare_digest(request.headers.get('x-clave', '').encode(), CLAVE.encode()):
        raise HTTPException(status_code=401, detail='clave')


def limpiar_nombre(nombre: str, por_defecto: str = 'archivo') -> str:
    nombre = unicodedata.normalize('NFC', Path(str(nombre)).name).strip()
    # Quita caracteres invisibles de formato (como el que invierte el texto para disfrazar extensiones).
    nombre = ''.join(c for c in nombre if unicodedata.category(c) != 'Cf')
    nombre = re.sub(r'[\\/:*?"<>|\x00-\x1f\x7f]+', '_', nombre)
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
        GUARDIA.limpiar()


@app.on_event('startup')
def arrancar():
    shutil.rmtree(TMP, ignore_errors=True)
    TMP.mkdir(parents=True, exist_ok=True)
    threading.Thread(target=recolector, daemon=True).start()
    log.info('TallerPDF %s listo. Herramientas: %s', VERSION, ', '.join(disponibles()))
    log.info('Límites: %s/h y %s/día por persona, %s activas por persona, cola %s, %s MB, memoria %s MB por proceso',
             POR_HORA, POR_DIA, ACTIVOS_POR_PERSONA, COLA_MAX, MAX_MB, MEMORIA_MB)


# ---------- validación de lo que se sube ----------

def comprobar_archivo(ruta: Path, ext: str, nombre: str):
    """Comprueba que el contenido corresponde a la extensión. Lanza HTTPException si no."""
    with ruta.open('rb') as f:
        cabeza = f.read(8192)
    falso = HTTPException(400, f'«{nombre}» no es un archivo {ext[1:].upper()} válido.')
    if not cabeza:
        raise HTTPException(400, f'«{nombre}» está vacío.')
    if ext == '.pdf':
        if b'%PDF-' not in cabeza[:1024]:
            raise falso
    elif ext in ZIP_EXT:
        if not cabeza.startswith(b'PK\x03\x04'):
            raise falso
        try:
            with zipfile.ZipFile(ruta) as z:
                partes = z.infolist()
        except (zipfile.BadZipFile, OSError, ValueError) as e:
            raise falso from e
        total = sum(p.file_size for p in partes)
        comprimido = sum(p.compress_size for p in partes) or 1
        if len(partes) > 5000 or total > 400 * 1024 * 1024 or (total > 50 * 1024 * 1024 and total / comprimido > 100):
            raise HTTPException(400, f'«{nombre}» se descomprime en un tamaño desproporcionado y se rechazó por seguridad.')
        nombres = {p.filename for p in partes}
        clave = 'content.xml' if ext.startswith('.od') else '[Content_Types].xml'
        if clave not in nombres:
            raise falso
    elif ext in OLE_EXT:
        if not cabeza.startswith(OLE_FIRMA):
            raise HTTPException(400, f'«{nombre}» no es un archivo {ext[1:].upper()} real (puede ser una página web '
                                     f'renombrada). Ábrelo y guárdalo de nuevo en formato moderno, como .docx o .xlsx.')
    elif ext == '.rtf':
        if not cabeza.lstrip(b'\xef\xbb\xbf \t\r\n').startswith(b'{\\rtf'):
            raise falso
    elif ext in ('.txt', '.csv'):
        if b'\x00' in cabeza and not cabeza.startswith((b'\xff\xfe', b'\xfe\xff')):
            raise falso
    elif ext == '.wpd':
        if not cabeza.startswith(b'\xffWPC'):
            raise falso


def es_utf8(ruta: Path) -> bool:
    datos = ruta.open('rb').read(1024 * 1024)
    try:
        datos.decode('utf-8')
        return True
    except UnicodeDecodeError as e:
        return e.start > len(datos) - 4   # solo se cortó el último carácter


def limpiar_opciones(herramienta: str, opts: dict) -> dict:
    limpias = {}
    for k, v in opts.items():
        if k not in OPCIONES.get(herramienta, ()):
            continue
        if isinstance(v, str):
            limpias[k] = v[:2048]
        elif isinstance(v, (bool, int, float)) and not isinstance(v, complex):
            limpias[k] = v
    return limpias


# ---------- programas externos vigilados ----------

PAGINA_BYTES = os.sysconf('SC_PAGE_SIZE') if hasattr(os, 'sysconf') else 4096


def memoria_grupo(pgid: int) -> int:
    """Memoria real (PSS) de todos los procesos de un grupo, en bytes."""
    total = 0
    for nombre in os.listdir('/proc'):
        if not nombre.isdigit():
            continue
        pid = int(nombre)
        try:
            if os.getpgid(pid) != pgid:
                continue
            try:
                with open(f'/proc/{pid}/smaps_rollup', 'rb') as f:
                    for linea in f:
                        if linea.startswith(b'Pss:'):
                            total += int(linea.split()[1]) * 1024
                            break
            except OSError:
                with open(f'/proc/{pid}/statm', 'rb') as f:
                    total += int(f.read().split()[1]) * PAGINA_BYTES
        except (OSError, ValueError, IndexError):
            continue
    return total


def matar_grupo(pgid: int):
    try:
        os.killpg(pgid, signal.SIGKILL)
    except OSError:
        pass


class Vigilante:
    """Detiene un programa externo, con todos sus hijos, si se pasa de tiempo o de memoria."""

    def __init__(self, proc: subprocess.Popen, segundos: float, memoria_mb: int, pagina: bool = False):
        self.proc = proc
        self.es_pagina = pagina
        self.fin = time.time() + segundos
        self.tope = memoria_mb * 1024 * 1024
        self.motivo: str | None = None
        self.pico = 0
        self.inicio = time.time()
        self._alto = threading.Event()
        threading.Thread(target=self._mirar, daemon=True).start()

    def _mirar(self):
        while not self._alto.wait(0.5):
            if self.proc.poll() is not None:
                return
            memoria = memoria_grupo(self.proc.pid)
            self.pico = max(self.pico, memoria)
            if time.time() > self.fin:
                self.motivo = 'tiempo'
            elif self.tope and memoria > self.tope:
                self.motivo = 'memoria'
            if self.motivo:
                log.warning('Proceso %s detenido por %s', self.proc.pid, self.motivo)
                matar_grupo(self.proc.pid)
                return

    def parar(self):
        self._alto.set()
        matar_grupo(self.proc.pid)   # recoge los hijos que hayan quedado sueltos
        if self.pico:
            log.info('Proceso %s: %.1f s, pico de memoria %d MB', self.proc.pid, time.time() - self.inicio, self.pico // (1024 * 1024))

    def error(self) -> ErrorUsuario | None:
        if self.es_pagina and self.motivo == 'tiempo':
            return ErrorUsuario('La página tardó demasiado en cargar y se detuvo. Prueba con otra dirección.')
        if self.es_pagina and self.motivo == 'memoria':
            return ErrorUsuario('Esta página web es demasiado pesada para el servidor gratuito. Prueba con una página más sencilla.')
        if self.motivo == 'tiempo':
            return ErrorUsuario('La conversión tardó demasiado y se detuvo. Prueba con un archivo más pequeño o con menos páginas.')
        if self.motivo == 'memoria':
            return ErrorUsuario('Este archivo necesita más memoria de la que tiene el servidor gratuito. Prueba con uno más pequeño.')
        return None


def entorno_hijo(extra: dict | None = None) -> dict:
    """Entorno para programas externos, sin las variables de TallerPDF (como la clave)."""
    env = {k: v for k, v in os.environ.items() if not k.startswith('TALLERPDF_')}
    env.update(extra or {})
    return env


def abrir(cmd: list[str], **kw) -> subprocess.Popen:
    if PRLIMIT:
        cmd = [PRLIMIT, f'--fsize={ARCHIVO_MAX_MB * 1024 * 1024}', '--', *cmd]
    return subprocess.Popen(cmd, start_new_session=True, **kw)


def correr(cmd: list[str], trabajo: Trabajo, timeout: int, linea=None, env: dict | None = None,
           memoria_mb: int | None = None) -> tuple[int, str]:
    """Ejecuta un programa vigilado, pasa cada línea de su salida a `linea` y devuelve (código, salida)."""
    proc = abrir(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, text=True,
                 errors='replace', env=entorno_hijo(env), cwd=str(trabajo.dir))
    vigia = Vigilante(proc, timeout, MEMORIA_MB if memoria_mb is None else memoria_mb)
    salida: list[str] = []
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
        vigia.parar()
    error = vigia.error()
    if error:
        raise error
    return proc.returncode, ''.join(salida)


def ultimo_json(texto: str) -> dict:
    for l in reversed(texto.splitlines()):
        l = l.strip()
        if l.startswith('{'):
            try:
                return json.loads(l)
            except ValueError:
                continue
    return {}


# Perfil de LibreOffice sin red, sin macros y sin actualizar vínculos ni campos al abrir.
PERFIL_LO = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Field" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>1</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>1</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>1</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetProxyType" oor:op="fuse"><value>1</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPProxyName" oor:op="fuse"><value>127.0.0.1</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPProxyPort" oor:op="fuse"><value>9</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPSProxyName" oor:op="fuse"><value>127.0.0.1</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetHTTPSProxyPort" oor:op="fuse"><value>9</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetFTPProxyName" oor:op="fuse"><value>127.0.0.1</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetFTPProxyPort" oor:op="fuse"><value>9</value></prop></item>
<item oor:path="/org.openoffice.Inet/Settings"><prop oor:name="ooInetNoProxy" oor:op="fuse"><value></value></prop></item>
</oor:items>
"""
# Todo intento de conexión de LibreOffice va a un puerto cerrado.
SIN_RED = {k: 'http://127.0.0.1:9' for k in ('http_proxy', 'https_proxy', 'ftp_proxy', 'all_proxy',
                                            'HTTP_PROXY', 'HTTPS_PROXY', 'FTP_PROXY', 'ALL_PROXY')}
SIN_RED.update({'no_proxy': '', 'NO_PROXY': ''})


def soffice_pdf(trabajo: Trabajo, origen: Path, filtro: str | None = None) -> Path:
    destino = trabajo.dir / 'salida'
    destino.mkdir(exist_ok=True)
    perfil = trabajo.dir / 'perfil-lo'
    (perfil / 'user').mkdir(parents=True, exist_ok=True)
    (perfil / 'user' / 'registrymodifications.xcu').write_text(PERFIL_LO, encoding='utf-8')
    conv = 'pdf' if not filtro else f'pdf:{filtro}'
    cmd = [SOFFICE, '--headless', '--invisible', '--norestore', '--nolockcheck', '--nodefault',
           '--nofirststartwizard', f'-env:UserInstallation={perfil.as_uri()}']
    ext = origen.suffix.lower()
    if ext == '.csv':
        muestra = origen.read_bytes()[:4096].decode('utf-8', 'replace')
        sep = 59 if muestra.count(';') > muestra.count(',') else 9 if muestra.count('\t') > muestra.count(',') else 44
        cmd.append(f'--infilter=CSV:{sep},34,76,1')
    elif ext == '.txt':
        # Se fuerza la importación como texto: un .txt con HTML dentro no se abre como página web.
        cmd.append(f'--infilter=Text (encoded):{"UTF8" if es_utf8(origen) else "MS_1252"},LF,,')
    cmd += ['--convert-to', conv, '--outdir', str(destino), str(origen)]
    codigo, texto = correr(cmd, trabajo, 180, env={'HOME': str(perfil), **SIN_RED})
    pdf = destino / (origen.stem + '.pdf')
    if not pdf.exists() or pdf.stat().st_size == 0:
        log.warning('LibreOffice %s: %s', codigo, texto[-800:])
        raise ErrorUsuario(f'No se pudo convertir «{origen.name}». ¿Está dañado o protegido con contraseña?')
    return pdf


def revisar_pdf(t: Trabajo, ruta: Path) -> dict:
    """Abre el PDF en un proceso aparte para contar sus páginas antes de lo pesado."""
    codigo, texto = correr([sys.executable, str(AQUI / 'procesos.py'), 'revisar', str(ruta), '-'], t, 60)
    datos = ultimo_json(texto)
    if datos.get('cifrado'):
        raise ErrorUsuario('El PDF está protegido con contraseña. Desbloquéalo primero.')
    if codigo != 0 or 'paginas' not in datos:
        raise ErrorUsuario('No se pudo leer el PDF. ¿Está dañado? Prueba antes con «Reparar PDF».')
    limite = PAGINAS_MAX.get(t.herramienta)
    if limite and datos['paginas'] > limite:
        raise ErrorUsuario(f'Este PDF tiene {datos["paginas"]} páginas y el servidor gratuito acepta hasta {limite} '
                           f'en esta herramienta. Divídelo antes con «Dividir PDF».')
    return datos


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
    t.avanzar('Revisando el PDF…', 0.03)
    escaneado = not revisar_pdf(t, ruta).get('texto', True)
    t.avanzar('Analizando el diseño del PDF…', 0.05)

    def linea(l: str):
        m = re.search(r'\((\d+)/(\d+)\)\s*Page', l)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            t.avanzar(f'Convirtiendo la página {a} de {b}…', 0.1 + 0.85 * a / max(b, 1))

    codigo, texto = correr([sys.executable, str(AQUI / 'procesos.py'), 'word', str(ruta), str(destino)], t, 420, linea)
    if codigo != 0 or not destino.exists():
        log.warning('pdf2docx %s: %s', codigo, texto[-1200:])
        raise ErrorUsuario('No se pudo convertir este PDF a Word.')
    t.salida, t.nombre = destino, os.path.splitext(nombre)[0] + '.docx'
    t.info = 'El PDF parece escaneado: usa antes «OCR PDF» para que el texto sea editable.' if escaneado else 'Diseño, imágenes y tablas conservados en lo posible'


def pdf_a_excel(t: Trabajo):
    ruta, nombre = t.entradas[0]
    destino = t.dir / 'salida.xlsx'
    t.avanzar('Revisando el PDF…', 0.03)
    revisar_pdf(t, ruta)
    t.avanzar('Buscando tablas…', 0.05)
    datos: dict = {}

    def linea(l: str):
        m = re.match(r'PAGINA (\d+)/(\d+)', l)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            t.avanzar(f'Leyendo la página {a} de {b}…', 0.05 + 0.9 * a / max(b, 1))
        elif l.startswith('{'):
            datos.update(json.loads(l))

    codigo, texto = correr([sys.executable, str(AQUI / 'procesos.py'), 'excel', str(ruta), str(destino)], t, 300, linea)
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
    t.avanzar('Revisando el PDF…', 0.05)
    revisar_pdf(t, ruta)
    t.avanzar('Convirtiendo a PDF/A…', 0.1)
    cmd = [sys.executable, '-m', 'ocrmypdf', '--ocr-engine', 'none', '--skip-text', '--output-type', f'pdfa-{nivel}',
           '--pdfa-backend', PDFA_BACKEND, '--jobs', '1', '--optimize', '1', str(ruta), str(destino)]
    if not GS:
        cmd[3:3] = ['--rasterizer', 'pypdfium']
    codigo, texto = correr(cmd, t, 300)
    if codigo == 8:
        raise ErrorUsuario('El PDF está protegido con contraseña. Desbloquéalo primero.')
    if codigo != 0 or not destino.exists():
        log.warning('ocrmypdf %s: %s', codigo, texto[-1500:])
        raise ErrorUsuario('No se pudo convertir este PDF a PDF/A.')
    t.salida, t.nombre = destino, os.path.splitext(nombre)[0] + f'_PDFA-{nivel}b.pdf'
    t.info = f'PDF/A-{nivel}b para archivo a largo plazo'


def reparar_pdf(t: Trabajo):
    ruta, nombre = t.entradas[0]
    destino = t.dir / 'salida.pdf'
    t.avanzar('Reconstruyendo la estructura del PDF…', 0.2)
    codigo, texto = correr([sys.executable, str(AQUI / 'procesos.py'), 'reparar', str(ruta), str(destino)], t, 120)
    datos = ultimo_json(texto)
    if codigo == 0 and destino.exists() and datos.get('paginas'):
        paginas, metodo = datos['paginas'], 'qpdf'
    else:
        log.info('pikepdf no pudo reparar (%s)', codigo)
        destino.unlink(missing_ok=True)
        if not GS:
            raise ErrorUsuario('No se pudo reparar este archivo: está demasiado dañado.')
        t.avanzar('Reescribiendo el PDF con Ghostscript…', 0.5)
        codigo, texto = correr([GS, '-q', '-dNOPAUSE', '-dBATCH', '-dSAFER', '-sDEVICE=pdfwrite',
                                '-dPDFSETTINGS=/default', f'-sOutputFile={destino}', str(ruta)], t, 180)
        if codigo != 0 or not destino.exists() or destino.stat().st_size < 200:
            raise ErrorUsuario('No se pudo reparar este archivo: está demasiado dañado.')
        paginas, metodo = revisar_pdf(t, destino)['paginas'], 'Ghostscript'
    t.salida, t.nombre = destino, os.path.splitext(nombre)[0] + '_reparado.pdf'
    t.info = f'{paginas} página{"s" if paginas != 1 else ""} recuperada{"s" if paginas != 1 else ""} ({metodo})'


PAPEL = {'a4': (8.27, 11.69), 'carta': (8.5, 11.0), 'oficio': (8.5, 13.0), 'legal': (8.5, 14.0)}


def ip_permitida(ip: str, permitir_local: bool = False) -> bool:
    """Solo direcciones públicas de internet: nada de la red interna, del propio equipo ni reservadas."""
    try:
        a = ipaddress.ip_address(ip.split('%')[0])
    except ValueError:
        return False
    if a.version == 6 and a.ipv4_mapped:
        a = a.ipv4_mapped
    if permitir_local and a.is_loopback:
        return True
    return a.is_global and not a.is_multicast


def comprobar_url(url: str) -> str:
    url = url.strip()
    if len(url) > 2048:
        raise ErrorUsuario('La dirección es demasiado larga.')
    if not re.match(r'^https?://', url, re.I):
        url = 'https://' + url
    p = urlparse(url)
    if p.scheme not in ('http', 'https') or not p.hostname or p.username or p.password:
        raise ErrorUsuario('Escribe una dirección web válida, por ejemplo https://www.ejemplo.com')
    try:
        puerto = p.port or (443 if p.scheme == 'https' else 80)
    except ValueError as e:
        raise ErrorUsuario('Escribe una dirección web válida, por ejemplo https://www.ejemplo.com') from e
    if puerto not in (80, 443) and not PERMITIR_LOCAL:
        raise ErrorUsuario('Solo se pueden convertir páginas en los puertos web normales (80 y 443).')
    try:
        ips = {i[4][0] for i in socket.getaddrinfo(p.hostname, puerto, type=socket.SOCK_STREAM)}
    except (socket.gaierror, UnicodeError) as e:
        raise ErrorUsuario(f'No se encontró el sitio «{p.hostname}».') from e
    if not ips or not all(ip_permitida(ip, PERMITIR_LOCAL) for ip in ips):
        raise ErrorUsuario('Esa dirección no está permitida.')
    return url


MARCA_BLOQUEO = b'TALLERPDF-DIRECCION-BLOQUEADA'


class ProxySeguro:
    """Proxy local por el que pasa todo el tráfico de Chromium.

    Solo deja salir a direcciones públicas en los puertos 80 y 443, y se conecta a la IP que
    ya comprobó: así ni una redirección, ni un recurso de la página, ni una respuesta DNS
    cambiante («DNS rebinding») pueden llegar a la red interna o al propio servidor.
    """

    def __init__(self, permitir_local: bool = False):
        self.permitir_local = permitir_local
        self.bloqueados = 0
        self.sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self.sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        self.sock.bind(('127.0.0.1', 0))
        self.sock.listen(64)
        self.puerto = self.sock.getsockname()[1]
        self.activo = True
        threading.Thread(target=self._aceptar, daemon=True).start()

    def cerrar(self):
        self.activo = False
        try:
            self.sock.close()
        except OSError:
            pass

    def _aceptar(self):
        while self.activo:
            try:
                c, _ = self.sock.accept()
            except OSError:
                return
            threading.Thread(target=self._atender, args=(c,), daemon=True).start()

    def destino(self, host: str, puerto: int) -> str | None:
        if puerto not in (80, 443) and not self.permitir_local:
            return None
        try:
            ips = [i[4][0] for i in socket.getaddrinfo(host, puerto, type=socket.SOCK_STREAM)]
        except (OSError, UnicodeError):
            return None
        if not ips or not all(ip_permitida(ip, self.permitir_local) for ip in ips):
            return None
        return ips[0]

    def _rechazar(self, c: socket.socket, que: str):
        self.bloqueados += 1
        log.info('Proxy de Chromium bloqueó %s', que[:200])
        try:
            c.sendall(b'HTTP/1.1 403 Forbidden\r\nContent-Type: text/plain\r\nContent-Length: %d\r\n'
                      b'Connection: close\r\n\r\n%s' % (len(MARCA_BLOQUEO), MARCA_BLOQUEO))
        except OSError:
            pass

    def _atender(self, c: socket.socket):
        s = None
        try:
            c.settimeout(30)
            datos = b''
            while b'\r\n\r\n' not in datos:
                trozo = c.recv(65536)
                if not trozo or len(datos) > 65536:
                    return
                datos += trozo
            cabeza, _, resto = datos.partition(b'\r\n\r\n')
            lineas = cabeza.decode('latin-1').split('\r\n')
            metodo, objetivo, version = lineas[0].split(' ', 2)
            if metodo.upper() == 'CONNECT':
                host, _, puerto_txt = objetivo.rpartition(':')
                host = host.strip('[]')
                ip = self.destino(host, int(puerto_txt)) if puerto_txt.isdigit() else None
                if not ip:
                    return self._rechazar(c, objetivo)
                s = socket.create_connection((ip, int(puerto_txt)), timeout=20)
                c.sendall(b'HTTP/1.1 200 Connection established\r\n\r\n')
                if resto:
                    s.sendall(resto)
            else:
                u = urlparse(objetivo)
                try:
                    puerto = u.port or 80
                except ValueError:
                    return self._rechazar(c, objetivo)
                ip = self.destino(u.hostname, puerto) if u.scheme == 'http' and u.hostname else None
                if not ip:
                    return self._rechazar(c, objetivo)
                ruta = (u.path or '/') + (f'?{u.query}' if u.query else '')
                cabeceras = [l for l in lineas[1:] if l and not l.lower().startswith(
                    ('proxy-connection:', 'proxy-authorization:', 'connection:', 'keep-alive:'))]
                peticion = f'{metodo} {ruta} {version}\r\n' + '\r\n'.join(cabeceras + ['Connection: close']) + '\r\n\r\n'
                s = socket.create_connection((ip, puerto), timeout=20)
                s.sendall(peticion.encode('latin-1') + resto)
            self._tubo(c, s)
        except Exception:  # noqa: BLE001
            pass
        finally:
            for x in (c, s):
                if x:
                    try:
                        x.close()
                    except OSError:
                        pass

    @staticmethod
    def _tubo(a: socket.socket, b: socket.socket):
        a.setblocking(True)
        b.setblocking(True)
        while True:
            listos, _, _ = select.select([a, b], [], [], 60)
            if not listos:
                return
            for x in listos:
                datos = x.recv(65536)
                if not datos:
                    return
                (b if x is a else a).sendall(datos)


class CDP:
    """Cliente mínimo del protocolo de depuración de Chromium."""

    def __init__(self, url_ws: str):
        import websocket
        # Sin cabecera Origin: Chromium solo acepta clientes que no sean páginas web.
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
    try:
        m = min(2.0, max(0.0, float(o.get('margen', 0.4))))
    except (TypeError, ValueError):
        m = 0.4
    with socket.socket() as s:
        s.bind(('127.0.0.1', 0))
        puerto = s.getsockname()[1]
    perfil = t.dir / 'perfil-chrome'
    proxy = ProxySeguro(PERMITIR_LOCAL)
    t.avanzar('Abriendo el navegador del servidor…', 0.05)
    proc = abrir([
        CHROME, '--headless=new', '--no-sandbox', '--disable-gpu', '--disable-dev-shm-usage', '--disable-extensions',
        '--no-first-run', '--no-default-browser-check', '--hide-scrollbars', '--mute-audio', '--disable-sync',
        '--disable-background-networking', '--disable-component-update', '--disable-domain-reliability',
        '--disable-client-side-phishing-detection', '--disable-default-apps', '--no-pings', '--password-store=basic',
        '--lang=es-CO', '--deny-permission-prompts', '--disable-notifications', '--disable-file-system',
        # Todo el tráfico pasa por el proxy que filtra direcciones internas, también el de 127.0.0.1.
        f'--proxy-server=http://127.0.0.1:{proxy.puerto}', '--proxy-bypass-list=<-loopback>',
        '--disable-quic', '--dns-prefetch-disable',
        '--force-webrtc-ip-handling-policy', '--webrtc-ip-handling-policy=disable_non_proxied_udp',
        # Menos superficie de ataque: JavaScript sin compilador JIT, sin WebGL ni 3D.
        '--js-flags=--jitless', '--disable-webgl', '--disable-3d-apis',
        # Un solo proceso: en el plan gratuito (512 MB) Chromium completo no cabe junto al servidor.
        '--single-process', '--no-zygote', '--disable-site-isolation-trials',
        f'--user-data-dir={perfil}', f'--remote-debugging-port={puerto}', 'about:blank',
    ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, stdin=subprocess.DEVNULL, env=entorno_hijo())
    vigia = Vigilante(proc, 150, MEMORIA_CHROME_MB, pagina=True)
    cdp = None
    titulo = ''
    try:
        ws_url = None
        limite = time.time() + 60
        while time.time() < limite and not ws_url and proc.poll() is None:
            try:
                with urllib.request.urlopen(f'http://127.0.0.1:{puerto}/json/list', timeout=3) as r:
                    paginas = [p for p in json.load(r) if p.get('type') == 'page']
                    ws_url = paginas[0]['webSocketDebuggerUrl'] if paginas else None
            except Exception:  # noqa: BLE001
                time.sleep(0.5)
        if not ws_url:
            raise vigia.error() or ErrorUsuario('El navegador del servidor no arrancó. Inténtalo de nuevo.')
        cdp = CDP(ws_url)
        cdp.llamar('Page.enable')
        if o.get('pantalla', True):
            cdp.llamar('Emulation.setEmulatedMedia', {'media': 'screen'})
        t.avanzar(f'Cargando {urlparse(url).hostname}…', 0.25)
        r = cdp.llamar('Page.navigate', {'url': url}, 60)
        if r.get('errorText'):
            raise ErrorUsuario('No se pudo abrir la página. Comprueba la dirección o inténtalo más tarde.')
        cdp.esperar('Page.loadEventFired', 60)
        t.avanzar('Esperando a que termine de cargar…', 0.6)
        cdp.llamar('Runtime.evaluate', {'expression': 'new Promise(r=>{let y=0;const s=()=>{window.scrollBy(0,800);y+=800;if(y<document.body.scrollHeight&&y<20000)setTimeout(s,120);else{window.scrollTo(0,0);setTimeout(r,600)}};s()})', 'awaitPromise': True}, 40)
        marca = MARCA_BLOQUEO.decode()
        if cdp.llamar('Runtime.evaluate', {'expression': f"!!(document.body && document.body.innerText.includes('{marca}'))",
                                           'returnByValue': True}).get('result', {}).get('value'):
            raise ErrorUsuario('Esa página lleva a una dirección no permitida (de una red interna), así que no se convirtió.')
        titulo = cdp.llamar('Runtime.evaluate', {'expression': 'document.title', 'returnByValue': True}).get('result', {}).get('value') or ''
        t.avanzar('Generando el PDF…', 0.8)
        res = cdp.llamar('Page.printToPDF', {
            'paperWidth': ancho, 'paperHeight': alto, 'landscape': bool(o.get('horizontal')),
            'printBackground': True, 'marginTop': m, 'marginBottom': m, 'marginLeft': m, 'marginRight': m,
            'preferCSSPageSize': False, 'pageRanges': '1-60',
        }, 90)
        destino = t.dir / 'salida.pdf'
        destino.write_bytes(base64.b64decode(res['data']))
    except ErrorUsuario:
        raise
    except Exception as e:  # noqa: BLE001
        log.warning('html: %s', e)
        raise vigia.error() or ErrorUsuario('No se pudo convertir esa página web. Comprueba la dirección o inténtalo más tarde.') from e
    finally:
        if cdp:
            cdp.cerrar()
        vigia.parar()
        proxy.cerrar()
        if proxy.bloqueados:
            log.info('html-a-pdf: el proxy bloqueó %s conexiones a direcciones no permitidas', proxy.bloqueados)
        shutil.rmtree(perfil, ignore_errors=True)
    base = limpiar_nombre(str(titulo) or urlparse(url).hostname or 'pagina', 'pagina')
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
        except Exception:  # noqa: BLE001
            log.exception('Fallo en %s', t.herramienta)
            t.estado = 'error'
            t.avanzar('Error inesperado del servidor. Inténtalo de nuevo; si se repite, prueba con otro archivo.')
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
    return {'ok': True, 'version': VERSION, 'herramientas': disponibles(), 'clave': bool(CLAVE), 'max_mb': MAX_MB,
            'pendientes': pendientes}


@app.post('/api/trabajos')
async def crear_trabajo(request: Request, herramienta: str = Form(...), opciones: str = Form('{}'),
                        archivos: list[UploadFile] = File(default=[])):
    comprobar_clave(request)
    ip = ip_cliente(request)
    h = HERRAMIENTAS.get(herramienta)
    if not h:
        raise HTTPException(404, 'Herramienta desconocida.')
    if herramienta not in disponibles():
        raise HTTPException(503, 'Esta herramienta no está instalada en el servidor.')
    try:
        if len(opciones or '') > 8000:
            raise ValueError
        opts = json.loads(opciones or '{}')
        if not isinstance(opts, dict):
            raise ValueError
    except ValueError as e:
        raise HTTPException(400, 'Opciones no válidas.') from e
    opts = limpiar_opciones(herramienta, opts)
    archivos = [a for a in archivos if a and a.filename]
    if h['max'] == 0 and archivos:
        raise HTTPException(400, 'Esta herramienta no recibe archivos.')
    if h['max'] and not archivos:
        raise HTTPException(400, 'Falta el archivo.')
    if len(archivos) > h['max']:
        raise HTTPException(400, f'Envía como máximo {h["max"]} archivos a la vez.')
    TMP.mkdir(parents=True, exist_ok=True)
    if shutil.disk_usage(TMP).free < DISCO_MIN_MB * 1024 * 1024:
        log.warning('Poco espacio libre en disco: se rechaza un trabajo')
        return _json(503, 'El servidor está ocupado con otras conversiones. Inténtalo de nuevo en un momento.', ocupado=True)
    carpeta = TMP / uuid.uuid4().hex
    carpeta.mkdir(parents=True)
    t = Trabajo(herramienta, opts, carpeta, ip)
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
            comprobar_archivo(ruta, ext, nombre)
            t.entradas.append((ruta, nombre))
        with CANDADO:
            motivo = GUARDIA.rechazo(ip)
            if not motivo:
                TRABAJOS[t.id] = t
    except BaseException:
        shutil.rmtree(carpeta, ignore_errors=True)
        raise
    if motivo:
        shutil.rmtree(carpeta, ignore_errors=True)
        return _json(motivo[0], motivo[1], ocupado=motivo[0] == 503)
    GUARDIA.anotar(ip)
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
