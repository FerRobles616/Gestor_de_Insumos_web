#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
================================================================================
 SERVIDOR — Gestor de Insumos (Empresa Demo)
================================================================================
Sistema web para generar documentos (acuses de envío, constancias de bienes,
etc.) desde cualquier PC o celular conectado a la misma red, con:

  - Sucursales precargadas (con encargado y contacto)
  - Insumos (tóners y demás consumibles) administrables
  - Registro de envíos de insumos por sucursal (qué se mandó, cuándo, a quién,
    si ya fue recibido)
  - Administración de plantillas (igual que la versión de escritorio)

No requiere instalar ningún framework web: usa solo la librería estándar de
Python (http.server). Sí necesita `python-docx` y `openpyxl` para generar los
documentos, y `psycopg` si se usa PostgreSQL (se instalan solos la primera vez
si falta alguno).

Uso:
    python servidor_documentos.py
    python servidor_documentos.py --puerto 8090

Después, abrir en el navegador:
    En esta PC        : http://localhost:8090
    Desde la red       : http://<ip-de-esta-pc>:8090
================================================================================
"""

import argparse
import base64
import json
import os
import re
import socket
import sys
import tempfile
import threading
import time
import unicodedata
import uuid
from datetime import datetime, date
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, unquote

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATOS_DIR = os.path.join(BASE_DIR, "datos")
TPL_DIR = os.path.join(BASE_DIR, "plantillas")
STATIC_DIR = os.path.join(BASE_DIR, "static")
GENERADOS_DIR = os.path.join(BASE_DIR, "generados")
COMPROBANTES_DIR = os.path.join(BASE_DIR, "comprobantes")

for d in (DATOS_DIR, TPL_DIR, STATIC_DIR, GENERADOS_DIR, COMPROBANTES_DIR):
    os.makedirs(d, exist_ok=True)

sys.path.insert(0, BASE_DIR)
import motor_documentos as motor  # noqa: E402

__version__ = "4.7"

LOCK = threading.Lock()


# ══════════════════════════════════════════════════════════════════════════
#  Persistencia: SQLite (datos/gestor_insumos.db) o PostgreSQL si existe
#  datos/postgres.json. Ver base_datos.py. La primera vez importa sola los
#  datos anteriores (.json → SQLite → PostgreSQL).
# ══════════════════════════════════════════════════════════════════════════
import base_datos as bd  # noqa: E402

INFO_BD = bd.iniciar(DATOS_DIR)

cargar_plantillas = bd.cargar_plantillas
guardar_plantillas = bd.guardar_plantillas
cargar_sucursales = bd.cargar_sucursales
guardar_sucursales = bd.guardar_sucursales
cargar_insumos = bd.cargar_insumos
guardar_insumos = bd.guardar_insumos
cargar_movimientos = bd.cargar_movimientos
guardar_movimientos = bd.guardar_movimientos
guardar_envios = bd.guardar_envios


def cargar_envios():
    datos = bd.cargar_envios()
    for e in datos:  # registros de versiones anteriores → modelo de tickets
        est = e.get("estado")
        if est == "recibido":
            e["estado"] = "cerrado"
            e.setdefault("fecha_cierre", e.get("fecha_recepcion", ""))
        elif est in (None, "", "enviado", "pendiente"):
            comps = e.get("comprobantes") or []
            e["estado"] = "cerrado" if comps else "abierto"
            if comps:
                e.setdefault("fecha_cierre", str(comps[0].get("subido", ""))[:10])
    return datos


def _siguiente_id_envio(envios):
    """Número de ticket nuevo que NUNCA repite uno anterior, aunque se haya
    eliminado (un papel impreso con ENV-0005 no puede caer en otro ticket)."""
    movs = cargar_movimientos()
    usados = [it.get("id", 0) for it in envios] + [m.get("envio_id") or 0 for m in movs]
    n = max([int(bd.leer_config("ultimo_ticket", 0) or 0)] + usados) + 1
    bd.escribir_config("ultimo_ticket", n)
    return n


def _siguiente_id(lista):
    return (max((it.get("id", 0) for it in lista), default=0) + 1)


# ══════════════════════════════════════════════════════════════════════════
#  Errores HTTP
# ══════════════════════════════════════════════════════════════════════════
class ApiError(Exception):
    def __init__(self, mensaje, codigo=400):
        super().__init__(mensaje)
        self.mensaje = mensaje
        self.codigo = codigo


# ══════════════════════════════════════════════════════════════════════════
#  Endpoints — cada uno recibe (handler, params_ruta, query, body) y
#  devuelve (codigo, dict_o_bytes, content_type)
# ══════════════════════════════════════════════════════════════════════════
def ep_salud(h, rp, q, b):
    return 200, {"ok": True, "version": __version__,
                 "hora": datetime.now().isoformat()}, "application/json"


# ── Plantillas ───────────────────────────────────────────────────────────
def ep_plantillas_listar(h, rp, q, b):
    return 200, cargar_plantillas(), "application/json"


def ep_plantillas_obtener(h, rp, q, b):
    meta = cargar_plantillas()
    nombre = unquote(rp["nombre"])
    if nombre not in meta:
        raise ApiError("Plantilla no encontrada", 404)
    return 200, meta[nombre], "application/json"


def ep_plantillas_guardar(h, rp, q, b):
    nombre = (b.get("nombre") or "").strip()
    nombre_anterior = (b.get("nombre_anterior") or "").strip()
    if not nombre:
        raise ApiError("Falta el nombre de la plantilla")

    with LOCK:
        meta = cargar_plantillas()

        archivo = (b.get("archivo") or "").strip()
        # Subida de archivo nuevo (base64) en el mismo request
        if b.get("archivo_datos"):
            nombre_archivo = b.get("archivo_nombre") or archivo or f"{nombre}.docx"
            nombre_archivo = re.sub(r"[^A-Za-z0-9_\.\-]", "_", nombre_archivo)
            destino = os.path.join(TPL_DIR, nombre_archivo)
            with open(destino, "wb") as f:
                f.write(base64.b64decode(b["archivo_datos"]))
            archivo = nombre_archivo

        if nombre_anterior and nombre_anterior != nombre and nombre_anterior in meta:
            del meta[nombre_anterior]

        existente = meta.get(nombre, {})
        tipo = "xlsx" if archivo.lower().endswith(".xlsx") else "docx"
        entrada = {
            "archivo": archivo or existente.get("archivo", ""),
            "tipo": tipo,
            "campos": b.get("campos", existente.get("campos", [])),
        }
        if b.get("xlsx_columnas"):
            entrada["xlsx_columnas"] = b["xlsx_columnas"]
            try:
                entrada["xlsx_fila_datos"] = int(b.get("xlsx_fila_datos", 8))
            except (TypeError, ValueError):
                entrada["xlsx_fila_datos"] = 8
        if "ultimo_uso" in existente:
            entrada["ultimo_uso"] = existente["ultimo_uso"]

        meta[nombre] = entrada
        guardar_plantillas(meta)
    return 200, {"ok": True, "nombre": nombre}, "application/json"


def ep_plantillas_eliminar(h, rp, q, b):
    nombre = unquote(rp["nombre"])
    with LOCK:
        meta = cargar_plantillas()
        if nombre in meta:
            del meta[nombre]
            guardar_plantillas(meta)
    return 200, {"ok": True}, "application/json"


def ep_plantillas_detectar(h, rp, q, b):
    archivo = (b.get("archivo") or "").strip()
    if not archivo:
        raise ApiError("Falta el nombre del archivo")
    ruta = os.path.join(TPL_DIR, archivo)
    if not os.path.exists(ruta):
        raise ApiError(f"No existe el archivo: {archivo}", 404)
    try:
        textos = motor.detectar_textos(ruta)
    except Exception as e:
        raise ApiError(f"Error al leer el archivo: {e}", 500)
    return 200, {"textos": textos}, "application/json"


# ── Generación de documentos ─────────────────────────────────────────────
def ep_generar(h, rp, q, b):
    nombre_tpl = (b.get("plantilla") or "").strip()
    valores = b.get("valores") or {}
    items = b.get("items") or []

    meta = cargar_plantillas()
    if nombre_tpl not in meta:
        raise ApiError("Plantilla no encontrada", 404)
    meta_tpl = meta[nombre_tpl]

    tpl_path = os.path.join(TPL_DIR, meta_tpl.get("archivo", ""))
    if not meta_tpl.get("archivo") or not os.path.exists(tpl_path):
        raise ApiError(f"Falta el archivo de plantilla en el servidor: {meta_tpl.get('archivo')}", 404)

    tipo = meta_tpl.get("tipo", "docx")
    ext = ".xlsx" if tipo == "xlsx" else ".docx"
    nombre_seguro = re.sub(r"[^A-Za-z0-9_\-]+", "_", nombre_tpl.strip())
    nombre_salida = f"{nombre_seguro}_{date.today().isoformat()}_{uuid.uuid4().hex[:6]}{ext}"
    ruta_salida = os.path.join(GENERADOS_DIR, nombre_salida)
    crear_ticket = b.get("crear_ticket", True) is not False

    ticket = None
    with LOCK:  # el número de ticket se reserva y se guarda sin que otro lo pise
        envios = cargar_envios() if crear_ticket else None
        codigo = None
        if crear_ticket:
            nuevo_id = _siguiente_id_envio(envios)
            codigo = codigo_ticket(nuevo_id)
        try:
            if tipo == "xlsx":
                motor.generar_xlsx(tpl_path, meta_tpl, valores, items, ruta_salida)
            else:
                motor.generar_docx(tpl_path, meta_tpl["campos"], valores, ruta_salida)
            if codigo:
                _estampar_ticket(ruta_salida, tipo, codigo)
        except Exception as e:
            raise ApiError(f"Error al generar el documento: {e}", 500)

        with open(ruta_salida, "rb") as f:
            contenido_doc = f.read()

        if crear_ticket:
            ticket = _datos_ticket(meta_tpl, valores, items)
            archivo_doc = f"env{nuevo_id}_{uuid.uuid4().hex[:10]}{ext}"
            with open(os.path.join(COMPROBANTES_DIR, archivo_doc), "wb") as f:
                f.write(contenido_doc)
            ticket.update({
                "id": nuevo_id,
                "ticket": codigo,
                "origen": "documento",
                "plantilla": nombre_tpl,
                "estado": "abierto",
                "creado": datetime.now().isoformat(timespec="seconds"),
                "_ts": time.time(),
                "comprobantes": [],
                "documento_generado": {
                    "archivo": archivo_doc,
                    "nombre": f"{nombre_seguro}_{codigo}{ext}",
                    "tipo": EXT_PERMITIDAS.get(ext, "application/octet-stream"),
                    "tamano": len(contenido_doc),
                },
            })
            envios.append(ticket)
            _mover_stock_envio(ticket, -1, "salida")   # sale del depósito
            guardar_envios(envios)

    datos_b64 = base64.b64encode(contenido_doc).decode("ascii")
    try:
        os.remove(ruta_salida)
    except OSError:
        pass

    # Guardar último uso (autocompletado la próxima vez)
    with LOCK:
        meta = cargar_plantillas()
        if nombre_tpl in meta:
            ultimo = {}
            for cid, v in valores.items():
                ultimo[cid] = str(v)
            meta[nombre_tpl]["ultimo_uso"] = ultimo
            guardar_plantillas(meta)

    nombre_descarga = f"{nombre_seguro}_{date.today().isoformat()}{('_' + ticket['ticket']) if ticket else ''}{ext}"
    return 200, {"ok": True, "nombre_archivo": nombre_descarga, "datos": datos_b64, "ticket": ticket}, "application/json"


# ══════════════════════════════════════════════════════════════════════════
#  TICKETS de envío: cada documento generado abre uno (ENV-0012). El número
#  se imprime en el documento para que, al escanear el acuse firmado, el
#  comprobante se asocie solo al ticket correcto y lo cierre.
# ══════════════════════════════════════════════════════════════════════════
def codigo_ticket(envio_id):
    return f"ENV-{int(envio_id):04d}"


def _norm(t):
    t = unicodedata.normalize("NFD", str(t or ""))
    return "".join(ch for ch in t if unicodedata.category(ch) != "Mn").upper()


def _clave(t):
    return re.sub(r"[^A-Z0-9]+", "", _norm(t))


def _estampar_ticket(ruta, tipo, codigo):
    texto = f"Ticket N° {codigo}"
    if tipo == "xlsx":
        from openpyxl.styles import Font as XFont, Alignment
        wb = motor.openpyxl.load_workbook(ruta)
        ws = wb.active
        celda = None
        for ref in ("M3", "L3", "K3", "M4"):
            if ws[ref].value in (None, "") and not any(ref in rng for rng in ws.merged_cells.ranges):
                celda = ws[ref]
                break
        if celda is not None:
            celda.value = texto
            celda.font = XFont(name="Calibri", size=12, bold=True)
            celda.alignment = Alignment(horizontal="right", vertical="center")
        ws.oddHeader.right.text = texto  # también en el encabezado de impresión
        wb.save(ruta)
        return

    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    doc = Document(ruta)
    puestos = 0
    vistas = set()  # una celda combinada aparece repetida en cada fila
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if id(cell._tc) in vistas:
                    continue
                vistas.add(id(cell._tc))
                pars = cell.paragraphs
                for i, par in enumerate(pars):
                    if re.match(r"\s*ACUSE\s+DE", _norm(par.text)):
                        destino = pars[i + 1] if i + 1 < len(pars) and not pars[i + 1].text.strip() else None
                        if destino is None:
                            destino = cell.add_paragraph()
                        destino.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        run = destino.add_run(texto)
                        run.bold = True
                        run.font.size = Pt(12)
                        puestos += 1
                        break
    if not puestos:
        # Plantilla sin título "ACUSE DE…": va arriba a la derecha, en el encabezado
        hdr = doc.sections[0].header
        par = hdr.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = par.add_run(texto)
        run.bold = True
        run.font.size = Pt(12)
    doc.save(ruta)


def _items_desde_texto(t):
    """"(1) Toner DR TN1000, (2) Drum" → [{"cantidad": 1, "descripcion": "Toner DR TN1000"}, ...]"""
    t = str(t or "").strip()
    items = []
    for m in re.finditer(r"\(\s*(\d{1,3})\s*\)\s*([^()]+)", t):
        desc = re.sub(r"[\s,;]+(y|e)?\s*$", "", m.group(2).strip(), flags=re.I).strip(" ,;")
        if desc:
            items.append({"cantidad": int(m.group(1)), "descripcion": desc})
    if not items and t:
        m = re.match(r"^(\d{1,3})\s+(.+)$", t)
        items.append({"cantidad": int(m.group(1)), "descripcion": m.group(2)} if m else {"cantidad": 1, "descripcion": t})
    return items


def _fecha_iso(t):
    t = str(t or "").strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}$", t):
        return t
    m = re.search(r"(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{4}|\d{2})(?!\d)", t)
    if m:
        d, mes, a = int(m.group(1)), int(m.group(2)), m.group(3)
        a = 2000 + int(a) if len(a) == 2 else int(a)
        try:
            return date(a, mes, d).isoformat()
        except ValueError:
            pass
    return date.today().isoformat()


def _buscar_sucursal_id(nombre):
    k = _clave(nombre)
    if not k:
        return None
    sucs = cargar_sucursales()
    for s in sucs:
        if _clave(s.get("nombre")) == k:
            return s.get("id")
    for s in sorted(sucs, key=lambda x: -len(_clave(x.get("nombre")))):
        ks = _clave(s.get("nombre"))
        if len(ks) >= 4 and (ks in k or k in ks):
            return s.get("id")
    return None


def _buscar_insumo_id(desc):
    kd = _clave(desc)
    for i in cargar_insumos():
        km, kn = _clave(i.get("modelo")), _clave(i.get("nombre"))
        if (len(km) >= 3 and km in kd) or (len(kn) >= 4 and kn in kd and not km):
            return i.get("id")
    return None


def _datos_ticket(meta_tpl, valores, items):
    """Arma el ticket con lo que se cargó para generar el documento."""
    campos = meta_tpl.get("campos", [])

    def campo(pred):
        for c in campos:
            if pred(c, _norm(c.get("id", "") + " " + c.get("label", ""))):
                v = str(valores.get(c["id"], "")).strip()
                if v:
                    return v
        return ""

    sucursal = campo(lambda c, t: c.get("tipo") == "sucursal") or campo(lambda c, t: "SUCURSAL" in t or "LOCAL" in t)
    fecha = campo(lambda c, t: c.get("tipo") == "fecha")
    responsable = campo(lambda c, t: "RESPONSABLE" in t)
    contenido = campo(lambda c, t: any(k in t for k in ("CONTENIDO", "DESCRIP", "INSUMO", "DETALLE")))
    para = campo(lambda c, t: any(k in t for k in ("DESTINATARIO", "PARA", "RECIBE")))
    area = campo(lambda c, t: "AREA" in t)
    lista = _items_desde_texto(contenido)

    # Plantillas Excel: cada fila de ítems
    def col(item, *claves):
        for k, v in item.items():
            if any(c in _norm(k) for c in claves) and str(v).strip():
                return str(v).strip()
        return ""
    for it in items or []:
        desc = col(it, "DESCRIP", "CONTENIDO", "DETALLE")
        if not desc:
            continue
        lista.extend(_items_desde_texto(desc))
        sucursal = sucursal or col(it, "SUCURSAL", "LOCAL")
        fecha = fecha or col(it, "FECHA")
        responsable = responsable or col(it, "ENTREGA", "RESPONSABLE")
        para = para or col(it, "USO", "RECIBE", "DESTINATARIO")
        area = area or col(it, "AREA")

    for it in lista:
        iid = _buscar_insumo_id(it["descripcion"])
        if iid:
            it["insumo_id"] = iid
    obs = " — ".join(x for x in (f"Para: {para}" if para else "", f"Área: {area}" if area else "") if x)
    return {
        "sucursal_id": _buscar_sucursal_id(sucursal),
        "sucursal_texto": sucursal,
        "insumo_id": lista[0].get("insumo_id") if len(lista) == 1 else None,
        "descripcion": ", ".join(f"({i['cantidad']}) {i['descripcion']}" for i in lista) or "(sin detalle)",
        "cantidad": sum(i["cantidad"] for i in lista) or 1,
        "items": lista,
        "fecha_envio": _fecha_iso(fecha),
        "responsable_envio": responsable,
        "observaciones": obs,
    }


# ── CRUD genérico para listas con id (sucursales / insumos / envíos) ──────
# Campos que solo se manejan con sus endpoints propios (no por PUT/POST genérico)
CAMPOS_PROTEGIDOS = {"id", "comprobantes", "creado", "modificado", "_ts", "ticket", "documento_generado", "stock_descontado"}

def _crud_listar(cargar, filtros=None):
    def ep(h, rp, q, b):
        datos = cargar()
        if filtros:
            for clave, valores_q in q.items():
                if clave in filtros and valores_q:
                    val = valores_q[0]
                    datos = [d for d in datos if str(d.get(clave, "")) == val]
        return 200, datos, "application/json"
    return ep


def _crud_crear(cargar, guardar, campos_requeridos, defaults=None, campos_dedupe=None, ventana_seg=5, nuevo_id=None):
    """campos_dedupe: si se pasa, y el último registro tiene los mismos valores
    en esos campos y se creó hace menos de ventana_seg, no se duplica: se
    devuelve el registro ya existente (protege contra doble clic / reintentos
    de red que mandan el mismo pedido dos veces)."""
    def ep(h, rp, q, b):
        for c in campos_requeridos:
            if not str(b.get(c, "")).strip():
                raise ApiError(f"Falta el campo obligatorio: {c}")
        with LOCK:
            datos = cargar()
            if campos_dedupe and datos:
                ultimo = datos[-1]
                ahora = time.time()
                if (ahora - ultimo.get("_ts", 0)) < ventana_seg and all(
                        str(ultimo.get(c, "")) == str(b.get(c, "")) for c in campos_dedupe):
                    return 200, ultimo, "application/json"
            nuevo = dict(defaults or {})
            nuevo.update({k: v for k, v in b.items() if k not in CAMPOS_PROTEGIDOS})
            nuevo["id"] = (nuevo_id or _siguiente_id)(datos)
            nuevo["creado"] = datetime.now().isoformat(timespec="seconds")
            nuevo["_ts"] = time.time()
            datos.append(nuevo)
            guardar(datos)
        return 200, nuevo, "application/json"
    return ep


def _crud_actualizar(cargar, guardar):
    def ep(h, rp, q, b):
        item_id = int(rp["id"])
        with LOCK:
            datos = cargar()
            for i, item in enumerate(datos):
                if item.get("id") == item_id:
                    item.update({k: v for k, v in b.items() if k not in CAMPOS_PROTEGIDOS})
                    item["id"] = item_id
                    item["modificado"] = datetime.now().isoformat(timespec="seconds")
                    datos[i] = item
                    guardar(datos)
                    return 200, item, "application/json"
        raise ApiError("No encontrado", 404)
    return ep


def _crud_eliminar(cargar, guardar):
    def ep(h, rp, q, b):
        item_id = int(rp["id"])
        with LOCK:
            datos = cargar()
            nuevos = [d for d in datos if d.get("id") != item_id]
            if len(nuevos) == len(datos):
                raise ApiError("No encontrado", 404)
            guardar(nuevos)
        return 200, {"ok": True}, "application/json"
    return ep


# ══════════════════════════════════════════════════════════════════════════
#  Comprobantes de envíos (fotos / PDF / documentos adjuntos a cada envío)
#  Los archivos quedan en la carpeta comprobantes/ y en el envío se guarda la
#  lista: [{id, archivo, nombre, tipo, tamano, subido, texto_ocr}]
# ══════════════════════════════════════════════════════════════════════════
MAX_COMPROBANTE_MB = 20
EXT_PERMITIDAS = {
    ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png",
    ".webp": "image/webp", ".gif": "image/gif", ".bmp": "image/bmp",
    ".pdf": "application/pdf",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".doc": "application/msword", ".xls": "application/vnd.ms-excel",
}
_RE_ARCHIVO_COMP = re.compile(r"^env\d+_[0-9a-f]{10}\.[a-z0-9]{2,5}$")


def _rotacion_valida(v):
    try:
        v = int(v or 0) % 360
    except (TypeError, ValueError):
        return 0
    return v if v in (0, 90, 180, 270) else 0


def _datos_ocr_validos(d):
    """Datos ya interpretados del documento (p. ej. filas de una constancia).
    Se guardan tal cual si son un dict chico; si no, se descartan."""
    if not isinstance(d, dict):
        return None
    try:
        return d if len(json.dumps(d, ensure_ascii=False)) <= 20000 else None
    except (TypeError, ValueError):
        return None


def _buscar_envio(datos, envio_id):
    for item in datos:
        if item.get("id") == envio_id:
            return item
    raise ApiError("Envío no encontrado", 404)


def _borrar_archivo_comprobante(archivo):
    if archivo and _RE_ARCHIVO_COMP.match(archivo):
        try:
            os.remove(os.path.join(COMPROBANTES_DIR, archivo))
        except OSError:
            pass


def ep_comprobantes_subir(h, rp, q, b):
    """Body: {"archivos": [{"nombre", "datos" (base64), "tipo"?, "texto_ocr"?}, ...]}
    (también acepta un solo archivo con esas claves en la raíz)."""
    envio_id = int(rp["id"])
    lista = b.get("archivos")
    if lista is None:
        lista = [b]
    if not isinstance(lista, list) or not lista:
        raise ApiError("No se mandó ningún archivo")

    preparados = []
    for a in lista:
        nombre = os.path.basename(str(a.get("nombre") or "comprobante")).strip() or "comprobante"
        ext = os.path.splitext(nombre)[1].lower()
        if ext not in EXT_PERMITIDAS:
            raise ApiError(f"Tipo de archivo no permitido: {nombre} (se aceptan imágenes, PDF, Word y Excel)")
        try:
            contenido = base64.b64decode(a.get("datos") or "", validate=False)
        except Exception:  # noqa: BLE001
            raise ApiError(f"El archivo {nombre} llegó dañado")
        if not contenido:
            raise ApiError(f"El archivo {nombre} está vacío")
        if len(contenido) > MAX_COMPROBANTE_MB * 1024 * 1024:
            raise ApiError(f"{nombre} supera los {MAX_COMPROBANTE_MB} MB")
        preparados.append((nombre, ext, contenido, str(a.get("texto_ocr") or "")[:20000],
                           _rotacion_valida(a.get("rotacion")), _datos_ocr_validos(a.get("datos_ocr"))))

    with LOCK:
        datos = cargar_envios()
        envio = _buscar_envio(datos, envio_id)
        comps = envio.setdefault("comprobantes", [])
        nuevos = []
        for nombre, ext, contenido, texto, rotacion, datos_ocr in preparados:
            archivo = f"env{envio_id}_{uuid.uuid4().hex[:10]}{ext}"
            with open(os.path.join(COMPROBANTES_DIR, archivo), "wb") as f:
                f.write(contenido)
            comp = {
                "id": _siguiente_id(comps),
                "archivo": archivo,
                "nombre": nombre,
                "tipo": EXT_PERMITIDAS[ext],
                "tamano": len(contenido),
                "subido": datetime.now().isoformat(timespec="seconds"),
                "texto_ocr": texto,
                "rotacion": rotacion,
            }
            if datos_ocr:
                comp["datos_ocr"] = datos_ocr
            comps.append(comp)
            nuevos.append(comp)
        envio["modificado"] = datetime.now().isoformat(timespec="seconds")
        # Cargar el comprobante cierra el ticket (salvo que se pida lo contrario)
        if b.get("cerrar", True) is not False and envio.get("estado") not in ("cerrado", "recibido"):
            envio["estado"] = "cerrado"
            envio["fecha_cierre"] = date.today().isoformat()
        guardar_envios(datos)
    return 200, {"ok": True, "comprobantes": nuevos, "envio": envio}, "application/json"


def ep_comprobante_actualizar(h, rp, q, b):
    """Solo permite guardar el texto leído (OCR) y una nota del comprobante."""
    envio_id, comp_id = int(rp["id"]), int(rp["cid"])
    with LOCK:
        datos = cargar_envios()
        envio = _buscar_envio(datos, envio_id)
        for c in envio.get("comprobantes", []):
            if c.get("id") == comp_id:
                if "texto_ocr" in b:
                    c["texto_ocr"] = str(b.get("texto_ocr") or "")[:20000]
                if "nota" in b:
                    c["nota"] = str(b.get("nota") or "")[:500]
                if "rotacion" in b:
                    c["rotacion"] = _rotacion_valida(b.get("rotacion"))
                if "datos_ocr" in b:
                    d = _datos_ocr_validos(b.get("datos_ocr"))
                    if d:
                        c["datos_ocr"] = d
                    else:
                        c.pop("datos_ocr", None)
                guardar_envios(datos)
                return 200, c, "application/json"
    raise ApiError("Comprobante no encontrado", 404)


def ep_comprobante_eliminar(h, rp, q, b):
    envio_id, comp_id = int(rp["id"]), int(rp["cid"])
    with LOCK:
        datos = cargar_envios()
        envio = _buscar_envio(datos, envio_id)
        comps = envio.get("comprobantes", [])
        quedan = [c for c in comps if c.get("id") != comp_id]
        if len(quedan) == len(comps):
            raise ApiError("Comprobante no encontrado", 404)
        for c in comps:
            if c.get("id") == comp_id:
                _borrar_archivo_comprobante(c.get("archivo"))
        envio["comprobantes"] = quedan
        guardar_envios(datos)
    return 200, {"ok": True}, "application/json"


def ep_envio_eliminar(h, rp, q, b):
    """Igual que el borrado genérico, pero también borra sus comprobantes."""
    envio_id = int(rp["id"])
    with LOCK:
        datos = cargar_envios()
        envio = _buscar_envio(datos, envio_id)
        for c in envio.get("comprobantes", []):
            _borrar_archivo_comprobante(c.get("archivo"))
        _borrar_archivo_comprobante((envio.get("documento_generado") or {}).get("archivo"))
        _mover_stock_envio(envio, +1, "devolucion")   # vuelve al depósito
        guardar_envios([d for d in datos if d.get("id") != envio_id])
    return 200, {"ok": True}, "application/json"


# ══════════════════════════════════════════════════════════════════════════
#  STOCK: cada ticket descuenta lo que se envía (solo los ítems asociados a
#  un insumo de la lista). Si se elimina el ticket, se devuelve. Los ingresos
#  y ajustes se cargan desde Insumos. Todo queda en movimientos_stock.json.
#  (Estas funciones se llaman con LOCK ya tomado.)
# ══════════════════════════════════════════════════════════════════════════
def _num(v, defecto=0):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return defecto


def _lineas_stock(envio):
    """[(insumo_id, cantidad), ...] que mueve un envío."""
    lineas = {}
    items = envio.get("items") or []
    if items:
        for it in items:
            if it.get("insumo_id"):
                lineas[it["insumo_id"]] = lineas.get(it["insumo_id"], 0) + max(_num(it.get("cantidad"), 1), 0)
    elif envio.get("insumo_id"):
        lineas[envio["insumo_id"]] = max(_num(envio.get("cantidad"), 1), 0)
    return [(iid, c) for iid, c in lineas.items() if c > 0]


def _registrar_movimiento(movs, insumo, tipo, delta, envio=None, nota=""):
    mov = {
        "id": _siguiente_id(movs),
        "fecha": datetime.now().isoformat(timespec="seconds"),
        "insumo_id": insumo.get("id"),
        "insumo": (insumo.get("nombre", "") + (" — " + insumo["modelo"] if insumo.get("modelo") else "")).strip(),
        "tipo": tipo,
        "cantidad": delta,
        "stock": _num(insumo.get("stock")),
        "nota": nota,
    }
    if envio:
        mov["envio_id"] = envio.get("id")
        mov["ticket"] = envio.get("ticket") or codigo_ticket(envio.get("id"))
    movs.append(mov)
    return mov


def _mover_stock_envio(envio, signo, tipo):
    """signo -1: descuenta (salida). +1: devuelve (devolución).
    Guarda en el envío lo descontado, para no descontar dos veces."""
    if signo < 0 and envio.get("stock_descontado"):
        return envio["stock_descontado"]
    lineas = _lineas_stock(envio) if signo < 0 else [
        (x.get("insumo_id"), _num(x.get("cantidad"))) for x in (envio.get("stock_descontado") or [])]
    if not lineas:
        return []
    insumos = cargar_insumos()
    movs = cargar_movimientos()
    hechos = []
    for iid, cant in lineas:
        ins = next((i for i in insumos if i.get("id") == iid), None)
        if not ins or cant <= 0:
            continue
        ins["stock"] = _num(ins.get("stock")) + signo * cant
        _registrar_movimiento(movs, ins, tipo, signo * cant, envio)
        hechos.append({"insumo_id": iid, "insumo": ins.get("nombre", ""), "cantidad": cant, "stock": ins["stock"]})
    guardar_insumos(insumos)
    guardar_movimientos(movs)
    if signo < 0:
        envio["stock_descontado"] = hechos
    else:
        envio.pop("stock_descontado", None)
    return hechos


_envio_crear_base = None  # se completa al armar las rutas


def ep_envio_crear(h, rp, q, b):
    codigo, envio, ctype = _envio_crear_base(h, rp, q, b)
    with LOCK:
        datos = cargar_envios()
        for e in datos:
            if e.get("id") == envio.get("id"):
                e.setdefault("ticket", codigo_ticket(e["id"]))
                _mover_stock_envio(e, -1, "salida")
                guardar_envios(datos)
                envio = e
                break
    return codigo, envio, ctype


def ep_insumo_actualizar(h, rp, q, b):
    """Como el genérico, pero si cambia el stock a mano queda un "ajuste"."""
    iid = int(rp["id"])
    with LOCK:
        insumos = cargar_insumos()
        ins = next((i for i in insumos if i.get("id") == iid), None)
        if not ins:
            raise ApiError("No encontrado", 404)
        antes = _num(ins.get("stock"))
        ins.update({k: v for k, v in b.items() if k not in CAMPOS_PROTEGIDOS})
        ins["modificado"] = datetime.now().isoformat(timespec="seconds")
        if "stock" in b and _num(b.get("stock")) != antes:
            ins["stock"] = _num(b.get("stock"))
            movs = cargar_movimientos()
            _registrar_movimiento(movs, ins, "ajuste", ins["stock"] - antes, nota="Editado a mano")
            guardar_movimientos(movs)
        guardar_insumos(insumos)
    return 200, ins, "application/json"


def ep_insumo_movimiento(h, rp, q, b):
    """Body: {"tipo": "ingreso" | "ajuste", "cantidad": n, "nota": ""}.
    ingreso suma n; ajuste deja el stock en n (conteo físico)."""
    iid = int(rp["id"])
    tipo = str(b.get("tipo") or "ingreso")
    if tipo not in ("ingreso", "ajuste"):
        raise ApiError("Tipo de movimiento inválido")
    cant = _num(b.get("cantidad"), None)
    if cant is None or (tipo == "ingreso" and cant <= 0) or cant < 0:
        raise ApiError("Cantidad inválida")
    with LOCK:
        insumos = cargar_insumos()
        ins = next((i for i in insumos if i.get("id") == iid), None)
        if not ins:
            raise ApiError("Insumo no encontrado", 404)
        antes = _num(ins.get("stock"))
        ins["stock"] = antes + cant if tipo == "ingreso" else cant
        movs = cargar_movimientos()
        mov = _registrar_movimiento(movs, ins, tipo, ins["stock"] - antes, nota=str(b.get("nota") or "")[:300])
        guardar_insumos(insumos)
        guardar_movimientos(movs)
    return 200, {"insumo": ins, "movimiento": mov}, "application/json"


def ep_movimientos(h, rp, q, b):
    movs = cargar_movimientos()
    if q.get("insumo_id"):
        movs = [m for m in movs if str(m.get("insumo_id")) == q["insumo_id"][0]]
    movs = sorted(movs, key=lambda m: (m.get("fecha", ""), m.get("id", 0)), reverse=True)
    return 200, movs[:300], "application/json"


def ep_stock_verificar(h, rp, q, b):
    """Antes de generar: qué insumos se van a descontar y si alcanza el stock."""
    meta = cargar_plantillas()
    nombre_tpl = (b.get("plantilla") or "").strip()
    if nombre_tpl not in meta:
        raise ApiError("Plantilla no encontrada", 404)
    t = _datos_ticket(meta[nombre_tpl], b.get("valores") or {}, b.get("items") or [])
    insumos = {i.get("id"): i for i in cargar_insumos()}
    lineas = []
    for iid, cant in _lineas_stock(t):
        ins = insumos.get(iid, {})
        stock = _num(ins.get("stock"))
        lineas.append({"insumo_id": iid, "insumo": ins.get("nombre", ""), "modelo": ins.get("modelo", ""),
                       "cantidad": cant, "stock": stock, "alcanza": stock >= cant})
    sin_insumo = [it["descripcion"] for it in t.get("items", []) if not it.get("insumo_id")]
    return 200, {"lineas": lineas, "sin_insumo": sin_insumo}, "application/json"


# ══════════════════════════════════════════════════════════════════════════
#  Tabla de rutas:  (metodo, patron_regex, funcion)
# ══════════════════════════════════════════════════════════════════════════
RUTAS = [
    ("GET", r"^/api/salud$", ep_salud),

    ("GET", r"^/api/plantillas$", ep_plantillas_listar),
    ("POST", r"^/api/plantillas$", ep_plantillas_guardar),
    ("GET", r"^/api/plantillas/(?P<nombre>[^/]+)$", ep_plantillas_obtener),
    ("DELETE", r"^/api/plantillas/(?P<nombre>[^/]+)$", ep_plantillas_eliminar),
    ("POST", r"^/api/plantillas_detectar$", ep_plantillas_detectar),

    ("POST", r"^/api/generar$", ep_generar),

    ("GET", r"^/api/sucursales$", _crud_listar(cargar_sucursales, filtros={"empresa", "activa"})),
    ("POST", r"^/api/sucursales$", _crud_crear(
        cargar_sucursales, guardar_sucursales, ["nombre"],
        defaults={"empresa": "", "encargado": "", "contacto": "", "activa": True})),
    ("PUT", r"^/api/sucursales/(?P<id>\d+)$", _crud_actualizar(cargar_sucursales, guardar_sucursales)),
    ("DELETE", r"^/api/sucursales/(?P<id>\d+)$", _crud_eliminar(cargar_sucursales, guardar_sucursales)),

    ("GET", r"^/api/insumos$", _crud_listar(cargar_insumos, filtros={"tipo"})),
    ("POST", r"^/api/insumos$", _crud_crear(
        cargar_insumos, guardar_insumos, ["nombre"],
        defaults={"modelo": "", "tipo": "toner", "stock": 0, "stock_minimo": 1, "unidad": "unidad"})),
    ("PUT", r"^/api/insumos/(?P<id>\d+)$", ep_insumo_actualizar),
    ("POST", r"^/api/insumos/(?P<id>\d+)/movimientos$", ep_insumo_movimiento),
    ("GET", r"^/api/movimientos$", ep_movimientos),
    ("POST", r"^/api/stock/verificar$", ep_stock_verificar),
    ("DELETE", r"^/api/insumos/(?P<id>\d+)$", _crud_eliminar(cargar_insumos, guardar_insumos)),

    ("GET", r"^/api/envios$", _crud_listar(cargar_envios, filtros={"sucursal_id", "estado", "insumo_id"})),
    ("POST", r"^/api/envios$", ep_envio_crear),
    ("POST", r"^/api/envios_base$", _crud_crear(
        cargar_envios, guardar_envios, ["sucursal_id", "descripcion"],
        defaults={"estado": "abierto", "fecha_envio": date.today().isoformat(),
                  "cantidad": 1, "responsable_envio": "", "observaciones": ""},
        campos_dedupe=["sucursal_id", "descripcion", "cantidad", "responsable_envio"],
        nuevo_id=_siguiente_id_envio)),
    ("PUT", r"^/api/envios/(?P<id>\d+)$", _crud_actualizar(cargar_envios, guardar_envios)),
    ("DELETE", r"^/api/envios/(?P<id>\d+)$", ep_envio_eliminar),
    ("POST", r"^/api/envios/(?P<id>\d+)/comprobantes$", ep_comprobantes_subir),
    ("PUT", r"^/api/envios/(?P<id>\d+)/comprobantes/(?P<cid>\d+)$", ep_comprobante_actualizar),
    ("DELETE", r"^/api/envios/(?P<id>\d+)/comprobantes/(?P<cid>\d+)$", ep_comprobante_eliminar),
]

_envio_crear_base = next(fn for m, p, fn in RUTAS if p == r"^/api/envios_base$")
RUTAS = [r for r in RUTAS if r[1] != r"^/api/envios_base$"]
RUTAS_COMPILADAS = [(m, re.compile(p), fn) for m, p, fn in RUTAS]

TIPOS_ESTATICOS = {
    ".html": "text/html; charset=utf-8",
    ".js": "text/javascript; charset=utf-8",
    ".mjs": "text/javascript; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".json": "application/json",
    ".wasm": "application/wasm",
    ".gz": "application/octet-stream",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".svg": "image/svg+xml",
    ".woff2": "font/woff2",
    ".txt": "text/plain; charset=utf-8",
    ".md": "text/plain; charset=utf-8",
}


# ══════════════════════════════════════════════════════════════════════════
#  Handler HTTP
# ══════════════════════════════════════════════════════════════════════════
class Handler(BaseHTTPRequestHandler):
    server_version = f"GestorInsumos/{__version__}"

    def log_message(self, fmt, *args):
        sys.stderr.write(f"[{self.log_date_time_string()}] {self.address_string()} — {fmt % args}\n")

    def _cuerpo_json(self):
        largo = int(self.headers.get("Content-Length", 0) or 0)
        if largo == 0:
            return {}
        if largo > 120 * 1024 * 1024:
            raise ApiError("El pedido es demasiado grande (máx. ~80 MB de archivos por vez)", 413)
        crudo = self.rfile.read(largo)
        if not crudo:
            return {}
        try:
            return json.loads(crudo.decode("utf-8"))
        except json.JSONDecodeError:
            raise ApiError("JSON inválido en el cuerpo del pedido")

    def _responder_json(self, codigo, datos):
        cuerpo = json.dumps(datos, ensure_ascii=False).encode("utf-8")
        self.send_response(codigo)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(cuerpo)))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(cuerpo)

    def _responder_archivo(self, ruta, content_type, cache=False, descarga=None):
        try:
            with open(ruta, "rb") as f:
                datos = f.read()
        except OSError:
            self._responder_json(404, {"error": "No encontrado"})
            return
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(datos)))
        if cache:
            # Las librerías de OCR pesan varios MB: que el navegador las guarde
            self.send_header("Cache-Control", "public, max-age=604800")
        if descarga:
            from urllib.parse import quote
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(descarga)}")
        self.end_headers()
        self.wfile.write(datos)

    def _despachar(self, metodo):
        parsed = urlparse(self.path)
        ruta = parsed.path
        query = parse_qs(parsed.query)

        if metodo == "GET" and ruta in ("/", "/index.html"):
            self._responder_archivo(os.path.join(STATIC_DIR, "panel.html"), "text/html; charset=utf-8")
            return

        # Archivo de un comprobante (para verlo o descargarlo)
        if metodo == "GET" and ruta.startswith("/comprobantes/"):
            archivo = unquote(ruta[len("/comprobantes/"):])
            completa = os.path.join(COMPROBANTES_DIR, archivo)
            if not _RE_ARCHIVO_COMP.match(archivo) or not os.path.isfile(completa):
                self._responder_json(404, {"error": "Comprobante no encontrado"})
                return
            ext = os.path.splitext(archivo)[1].lower()
            self._responder_archivo(completa, EXT_PERMITIDAS.get(ext, "application/octet-stream"),
                                    descarga=query.get("nombre", [None])[0] if "descargar" in query else None)
            return

        # Archivos estáticos (librerías de OCR para "Escanear acuse", etc.)
        if metodo == "GET" and ruta.startswith("/static/"):
            relativa = unquote(ruta[len("/static/"):])
            completa = os.path.normpath(os.path.join(STATIC_DIR, relativa))
            if not completa.startswith(os.path.normpath(STATIC_DIR) + os.sep) or not os.path.isfile(completa):
                self._responder_json(404, {"error": "No encontrado"})
                return
            ext = os.path.splitext(completa)[1].lower()
            ctype = TIPOS_ESTATICOS.get(ext, "application/octet-stream")
            self._responder_archivo(completa, ctype, cache=True)
            return

        for m, patron, fn in RUTAS_COMPILADAS:
            if m != metodo:
                continue
            match = patron.match(ruta)
            if match:
                try:
                    body = self._cuerpo_json() if metodo in ("POST", "PUT") else {}
                    codigo, datos, ctype = fn(self, match.groupdict(), query, body)
                    self._responder_json(codigo, datos)
                except ApiError as e:
                    self._responder_json(e.codigo, {"error": e.mensaje})
                except Exception as e:  # noqa: BLE001
                    self._responder_json(500, {"error": f"Error interno: {e}"})
                return

        self._responder_json(404, {"error": "Ruta no encontrada"})

    def do_GET(self):
        self._despachar("GET")

    def do_POST(self):
        self._despachar("POST")

    def do_PUT(self):
        self._despachar("PUT")

    def do_DELETE(self):
        self._despachar("DELETE")

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()


# ══════════════════════════════════════════════════════════════════════════
#  Arranque
# ══════════════════════════════════════════════════════════════════════════
def _ip_local():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        return s.getsockname()[0]
    except OSError:
        return "127.0.0.1"
    finally:
        s.close()


def _servidor_existente(puerto):
    """Devuelve la versión del servidor que ya responde en ese puerto ("" si
    responde algo que no sabemos qué es) o None si el puerto está libre."""
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    s.settimeout(0.7)
    try:
        if s.connect_ex(("127.0.0.1", puerto)) != 0:
            return None
    finally:
        s.close()
    try:
        from urllib.request import urlopen
        with urlopen(f"http://127.0.0.1:{puerto}/api/salud", timeout=2) as r:
            return str(json.loads(r.read().decode("utf-8")).get("version", ""))
    except Exception:  # noqa: BLE001
        return ""


def main():
    ap = argparse.ArgumentParser(description="Servidor del Gestor de Insumos")
    ap.add_argument("--puerto", type=int, default=8090)
    ap.add_argument("--solo-local", action="store_true",
                     help="Si se pasa, el panel solo se ve desde esta PC (no desde la red)")
    args = ap.parse_args()

    host = "127.0.0.1" if args.solo_local else "0.0.0.0"

    # ¿Ya hay otro servidor (quizás una versión vieja) usando este puerto?
    otro = _servidor_existente(args.puerto)
    if otro is not None:
        print("=" * 78)
        print(f"  ⚠  YA HAY UN SERVIDOR CORRIENDO EN EL PUERTO {args.puerto}"
              + (f" (versión {otro})" if otro else ""))
        print("=" * 78)
        print("  Este servidor nuevo (v%s) NO se inició, para no mezclarse con el otro." % __version__)
        print("  Si instalaste el INICIO AUTOMATICO, el servidor ya esta corriendo en segundo")
        print("  plano: no hace falta esta ventana, abri el panel con abrir_panel.bat.")
        print("  (Para reiniciarlo: inicio_automatico\\reiniciar_servidor.bat)")
        print("  Si no, el otro servidor es una ventana que quedo abierta:")
        print("  Cerrá la otra ventana negra del servidor (o la tarea programada que lo")
        print("  abre) y volvé a ejecutar iniciar_servidor.bat.")
        print("  Si no encontrás la ventana: Administrador de tareas > Detalles →")
        print("  finalizá los procesos python.exe / pythonw.exe.")
        print("=" * 78)
        sys.exit(1)

    class Servidor(ThreadingHTTPServer):
        # En Windows SO_REUSEADDR deja que DOS programas usen el mismo puerto
        # a la vez (y los pedidos se reparten al azar): lo desactivamos.
        allow_reuse_address = os.name != "nt"
        daemon_threads = True

    try:
        httpd = Servidor((host, args.puerto), Handler)
    except OSError as e:
        print(f"\n  ERROR: No se pudo usar el puerto {args.puerto}: {e}")
        print("  Probablemente otro programa lo está usando. Cerralo, o iniciá con otro")
        print(f"  puerto:  python servidor_documentos.py --puerto {args.puerto + 1}")
        sys.exit(1)

    print("=" * 78)
    print(f"  Gestor de Insumos — servidor v{__version__}")
    print("=" * 78)
    print(f"  Panel en esta PC   : http://localhost:{args.puerto}")
    if not args.solo_local:
        print(f"  Desde la red       : http://{_ip_local()}:{args.puerto}")
    print(f"  Carpeta de plantillas : {TPL_DIR}")
    print(f"  Base de datos         : {INFO_BD['ruta']}")
    if INFO_BD.get("migrado"):
        print(f"  (Se importaron los datos anteriores; los .json quedaron en {INFO_BD['migrado']})")
    print("  Ctrl+C para detener.")
    print("=" * 78)

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nServidor detenido.")


if __name__ == "__main__":
    main()
