"""Trabajo pesado de TallerPDF, ejecutado en un proceso aparte.

Uso: python procesos.py word|excel|revisar|reparar ENTRADA.pdf SALIDA
Se ejecuta fuera del servidor, vigilado, para que un archivo malicioso o un pico de
memoria no lo tumbe: si algo sale mal, solo muere este proceso.
"""
from __future__ import annotations

import json
import logging
import re
import sys
import warnings

warnings.filterwarnings('ignore')


def revisar(origen: str, _destino: str):
    """Cuenta las páginas y mira si hay texto, sin cargar el PDF entero."""
    import pikepdf
    try:
        pdf = pikepdf.open(origen)
    except pikepdf.PasswordError:
        print(json.dumps({'cifrado': True}), flush=True)
        return
    with pdf:
        paginas = len(pdf.pages)
        texto = False
        for i in range(min(5, paginas)):
            pagina = pdf.pages[i]
            fuentes = pagina.resources.get('/Font') if '/Resources' in pagina.obj else None
            if fuentes and len(fuentes.keys()) > 0:
                texto = True
                break
        print(json.dumps({'paginas': paginas, 'texto': texto or paginas == 0}), flush=True)


def reparar(origen: str, destino: str):
    import pikepdf
    with pikepdf.open(origen, attempt_recovery=True) as doc:
        paginas = len(doc.pages)
        if paginas == 0:
            raise SystemExit(3)
        doc.remove_unreferenced_resources()
        doc.save(destino, fix_metadata_version=True)
    print(json.dumps({'paginas': paginas}), flush=True)


def word(origen: str, destino: str):
    logging.basicConfig(level=logging.INFO, format='%(message)s', stream=sys.stdout)
    from pdf2docx import Converter
    conv = Converter(origen)
    try:
        conv.convert(destino, multi_processing=False)
    finally:
        conv.close()


ES_MILES = re.compile(r'^(-?)\$?(\d{1,3}(?:\.\d{3})+)(,\d+)?$')
ES_DECIMAL = re.compile(r'^(-?)\$?(\d+),(\d+)$')
EN_DECIMAL = re.compile(r'^(-?)\$?(\d+)\.(\d{1,2}|\d{4,})$')
ENTERO = re.compile(r'^-?\d{1,8}$')


ILEGALES = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')


def convertir(valor):
    """Convierte a número solo los formatos sin ambigüedad; lo demás queda como texto."""
    if valor is None:
        return None
    texto = re.sub(r'\s+', ' ', ILEGALES.sub('', str(valor))).strip()
    if not texto:
        return None
    t = texto.replace(' ', '')
    if ENTERO.match(t) and not re.match(r'^-?0\d', t):
        return int(t)
    m = ES_MILES.match(t)
    if m:
        return float(m.group(1) + m.group(2).replace('.', '') + (m.group(3) or '').replace(',', '.'))
    m = ES_DECIMAL.match(t)
    if m:
        return float(f'{m.group(1)}{m.group(2)}.{m.group(3)}')
    m = EN_DECIMAL.match(t)
    if m:
        return float(f'{m.group(1)}{m.group(2)}.{m.group(3)}')
    return texto


def nombre_hoja(base: str, usados: set[str]) -> str:
    base = re.sub(r'[\[\]:*?/\\]', ' ', base)[:28].strip() or 'Hoja'
    nombre, k = base, 2
    while nombre.lower() in usados:
        nombre, k = f'{base} {k}', k + 1
    usados.add(nombre.lower())
    return nombre


def depurar(tabla):
    """Quita filas y columnas vacías que deja la detección por texto."""
    filas = [list(f) for f in tabla if any(c not in (None, '') for c in f)]
    if not filas:
        return []
    ancho = max(len(f) for f in filas)
    filas = [f + [None] * (ancho - len(f)) for f in filas]
    usadas = [k for k in range(ancho) if any(f[k] not in (None, '') for f in filas)]
    return [[f[k] for k in usadas] for f in filas]


def corta_palabras(tabla, texto: str) -> bool:
    """True si la tabla parece un párrafo partido en columnas (palabras cortadas entre celdas)."""
    plano = re.sub(r'\s+', ' ', texto or '')
    partidas = 0
    for fila in tabla:
        celdas = [str(c).strip() for c in fila if c not in (None, '')]
        for a, b in zip(celdas, celdas[1:]):
            if a[-1:].isalpha() and b[:1].isalpha():
                fin, ini = a.split()[-1], b.split()[0]
                if fin + ini in plano and f'{fin} {ini}' not in plano:
                    partidas += 1
                    break
    return partidas >= max(1, 0.3 * len(tabla))


def tabla_valida(tabla) -> bool:
    if not tabla or len(tabla) < 2:
        return False
    columnas = max(len(f) for f in tabla)
    if columnas < 2:
        return False
    celdas = [c for f in tabla for c in f]
    llenas = sum(1 for c in celdas if c not in (None, ''))
    return llenas / max(1, len(celdas)) >= 0.5


def excel(origen: str, destino: str):
    import pdfplumber
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    libro = Workbook()
    libro.remove(libro.active)
    usados: set[str] = set()
    tablas_total = 0
    lineas: list[tuple[int, str]] = []
    with pdfplumber.open(origen) as pdf:
        total = len(pdf.pages)
        for i, pagina in enumerate(pdf.pages, 1):
            print(f'PAGINA {i}/{total}', flush=True)
            tablas = [t for t in (depurar(x) for x in pagina.extract_tables()) if tabla_valida(t)]
            if not tablas:
                ajustes = {'vertical_strategy': 'text', 'horizontal_strategy': 'text', 'min_words_vertical': 2, 'min_words_horizontal': 2}
                texto = pagina.extract_text() or ''
                tablas = [t for t in (depurar(x) for x in pagina.extract_tables(ajustes))
                          if tabla_valida(t) and max(len(f) for f in t) >= 3 and not corta_palabras(t, texto)]
            for j, tabla in enumerate(tablas, 1):
                tablas_total += 1
                hoja = libro.create_sheet(nombre_hoja(f'Pág {i}' + (f' ({j})' if len(tablas) > 1 else ''), usados))
                for fila in tabla:
                    hoja.append([convertir(c) for c in fila])
                for celda in hoja[1]:
                    celda.font = Font(bold=True)
                    celda.fill = PatternFill('solid', fgColor='E8EDFF')
                for k, col in enumerate(hoja.columns, 1):
                    largo = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                    hoja.column_dimensions[get_column_letter(k)].width = min(60, max(9, largo + 2))
                    for c in col:
                        c.alignment = Alignment(wrap_text=True, vertical='top')
                hoja.freeze_panes = 'A2'
            if not tablas:
                for linea in (pagina.extract_text() or '').splitlines():
                    if linea.strip():
                        lineas.append((i, linea.strip()))
            pagina.flush_cache()
    if tablas_total == 0:
        hoja = libro.create_sheet('Texto')
        hoja.append(['Página', 'Texto'])
        hoja['A1'].font = hoja['B1'].font = Font(bold=True)
        for i, linea in lineas:
            hoja.append([i, ILEGALES.sub('', linea)])
        hoja.column_dimensions['A'].width = 9
        hoja.column_dimensions['B'].width = 110
    # Inyección de fórmulas: un PDF malicioso podría traer texto como «=HYPERLINK(...)» o
    # «=WEBSERVICE(...)». Todo lo que viene del PDF se guarda como texto, nunca como fórmula.
    for hoja in libro.worksheets:
        for fila in hoja.iter_rows():
            for celda in fila:
                if celda.data_type == 'f':
                    celda.data_type = 's'
    libro.save(destino)
    print(json.dumps({'tablas': tablas_total}), flush=True)


if __name__ == '__main__':
    accion, entrada, salida = sys.argv[1:4]
    {'word': word, 'excel': excel, 'revisar': revisar, 'reparar': reparar}[accion](entrada, salida)
