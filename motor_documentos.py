#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Motor de generación de documentos — Empresa Demo
=======================================================
Funciones puras que generan un .docx o .xlsx a partir de una plantilla y
valores. Portado del "generador_documentos_v3.2.py" original (versión
escritorio Tkinter) para ser usado desde el servidor web.

Requiere: pip install python-docx openpyxl
"""

import os
import shutil
import subprocess
import sys
from datetime import date

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio",
         "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]


def fecha_es(d: date) -> str:
    return f"{d.day} de {MESES[d.month - 1]} del {d.year}"


def _instalar(pkg):
    """Intenta instalar pkg probando distintas variantes según cómo esté
    configurado el Python de la PC (algunos, como el de MSYS2, bloquean el
    pip install "normal" y piden --user o --break-system-packages). Si todo
    falla, junta la salida real de pip para que se pueda diagnosticar sin
    tener que reproducirlo a mano."""
    intentos = [
        [sys.executable, "-m", "pip", "install", pkg],
        [sys.executable, "-m", "pip", "install", "--user", pkg],
        [sys.executable, "-m", "pip", "install", "--break-system-packages", pkg],
        [sys.executable, "-m", "pip", "install", "--break-system-packages", "--user", pkg],
    ]
    salidas = []
    for cmd in intentos:
        try:
            r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
            if r.returncode == 0:
                return
            salidas.append((" ".join(cmd), (r.stderr or r.stdout or "").strip()[-800:]))
        except FileNotFoundError as e:
            salidas.append((" ".join(cmd), f"No se encontró el ejecutable: {e}"))
            break
        except subprocess.TimeoutExpired:
            salidas.append((" ".join(cmd), "Se agotó el tiempo de espera (¿sin conexión a internet?)"))

    detalle = "\n\n".join(f"› {cmd}\n{salida}" for cmd, salida in salidas)
    raise RuntimeError(
        f"\nNo se pudo instalar automáticamente el paquete '{pkg}'.\n"
        f"Esto es lo que respondió pip en cada intento:\n\n{detalle}\n\n"
        f"Con ese mensaje de arriba ya se puede saber qué pasa (falta internet, "
        f"un proxy que bloquea, permisos, etc.). Si no queda claro, corré esto "
        f"a mano en una consola (CMD) parado en esta carpeta y pasá el resultado:\n"
        f"    {sys.executable} -m pip install {pkg}\n"
        f"Si tenés instalado también el Python de python.org (no el de MSYS2), "
        f"probá usar ese en su lugar: suele instalar sin problemas."
    )


try:
    from docx import Document
except ImportError:
    _instalar("python-docx")
    from docx import Document

try:
    import openpyxl
    from openpyxl.styles import Font as XFont, Alignment, Border, Side
except ImportError:
    _instalar("openpyxl")
    import openpyxl
    from openpyxl.styles import Font as XFont, Alignment, Border, Side


# ══════════════════════════════════════════════════════════════════════════
#  DOCX — reemplazo de marcadores preservando el formato de los runs
# ══════════════════════════════════════════════════════════════════════════
def _reemplazar_parrafo(p, buscar: str, valor: str):
    textos = [r.text for r in p.runs]
    texto_completo = "".join(textos)

    if buscar not in texto_completo:
        return

    idx_inicio = texto_completo.find(buscar)
    idx_fin = idx_inicio + len(buscar)

    nuevos_textos = []
    pos = 0
    for run_text in textos:
        run_start = pos
        run_end = pos + len(run_text)

        if run_end <= idx_inicio:
            nuevos_textos.append(run_text)
        elif run_start >= idx_fin:
            nuevos_textos.append(run_text)
        elif run_start <= idx_inicio and run_end >= idx_fin:
            antes = run_text[: idx_inicio - run_start]
            despues = run_text[idx_fin - run_start:]
            nuevos_textos.append(antes + str(valor) + despues)
        elif run_start <= idx_inicio < run_end:
            antes = run_text[: idx_inicio - run_start]
            nuevos_textos.append(antes + str(valor))
        elif run_start < idx_fin <= run_end:
            despues = run_text[idx_fin - run_start:]
            nuevos_textos.append(despues)
        else:
            nuevos_textos.append("")

        pos = run_end

    for run, nuevo_texto in zip(p.runs, nuevos_textos):
        run.text = nuevo_texto


def _reemplazar_doc(doc, buscar: str, valor: str):
    def _proc_parrafos(parrafos):
        for p in parrafos:
            _reemplazar_parrafo(p, buscar, valor)

    def _proc_tablas(tablas):
        for tbl in tablas:
            for row in tbl.rows:
                for cell in row.cells:
                    _proc_parrafos(cell.paragraphs)
                    _proc_tablas(cell.tables)

    _proc_parrafos(doc.paragraphs)
    _proc_tablas(doc.tables)

    for section in doc.sections:
        for hf in (section.header, section.footer,
                   section.even_page_header, section.even_page_footer,
                   section.first_page_header, section.first_page_footer):
            if hf is not None:
                try:
                    _proc_parrafos(hf.paragraphs)
                    _proc_tablas(hf.tables)
                except Exception:
                    pass


def generar_docx(tpl_path, campos_meta, valores, ruta_salida):
    shutil.copy(tpl_path, ruta_salida)
    doc = Document(ruta_salida)
    for c in campos_meta:
        v = valores.get(c["id"], "")
        if c["tipo"] == "fecha":
            if isinstance(v, date):
                v = fecha_es(v)
            elif isinstance(v, str) and v:
                try:
                    partes = v.split("-")
                    if len(partes) == 3:
                        v = fecha_es(date(int(partes[0]), int(partes[1]), int(partes[2])))
                except (ValueError, IndexError):
                    pass
        _reemplazar_doc(doc, c["marcador"], str(v))
    doc.save(ruta_salida)


# ══════════════════════════════════════════════════════════════════════════
#  XLSX — reemplazo de marcadores + filas repetibles de ítems
# ══════════════════════════════════════════════════════════════════════════
def generar_xlsx(tpl_path, meta_tpl, valores, items, ruta_salida):
    shutil.copy(tpl_path, ruta_salida)
    wb = openpyxl.load_workbook(ruta_salida)
    ws = wb.active
    fila_datos = meta_tpl.get("xlsx_fila_datos", 8)
    columnas = meta_tpl.get("xlsx_columnas", [])

    for c in meta_tpl.get("campos", []):
        v = valores.get(c["id"], "")
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None and str(cell.value).strip() == str(c["marcador"]).strip():
                    cell.value = v

    if items and columnas:
        for rng in list(ws.merged_cells.ranges):
            if rng.max_row >= fila_datos:
                ws.unmerge_cells(str(rng))
        for row in ws.iter_rows(min_row=fila_datos, max_row=ws.max_row):
            for cell in row:
                cell.value = None

        fd = XFont(name="Calibri", size=11)
        c_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
        s = Side(style="thin", color="000000")
        brd = Border(left=s, right=s, top=s, bottom=s)

        for i, item in enumerate(items):
            r = fila_datos + i
            ws.row_dimensions[r].height = 18.95
            for col_def in columnas:
                col = col_def["col"]
                tipo_col = col_def["tipo"]
                val = i + 1 if tipo_col == "numero_auto" else item.get(col_def["label"], "")
                celda = ws[f"{col}{r}"]
                celda.value = val
                celda.font = fd
                celda.alignment = c_l if col in ("E", "M") else c_c
                celda.border = brd
    wb.save(ruta_salida)


# ══════════════════════════════════════════════════════════════════════════
#  DETECCIÓN de textos candidatos a marcador (para el admin de plantillas)
# ══════════════════════════════════════════════════════════════════════════
def detectar_textos(ruta):
    textos = []
    if ruta.lower().endswith(".xlsx"):
        wb = openpyxl.load_workbook(ruta)
        ws = wb.active
        vistos = set()
        for row in ws.iter_rows():
            for cell in row:
                t = str(cell.value).strip() if cell.value else ""
                if t and t not in vistos and len(t) > 1 and t != "None":
                    textos.append(t)
                    vistos.add(t)
    else:
        doc = Document(ruta)
        vistos = set()

        def _add(t):
            t = t.strip()
            if t and t not in vistos and len(t) > 1:
                textos.append(t)
                vistos.add(t)

        for p in doc.paragraphs:
            _add("".join(r.text for r in p.runs))
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        _add("".join(r.text for r in p.runs))
    return textos
