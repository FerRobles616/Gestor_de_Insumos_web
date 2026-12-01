#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Base de datos SQLite del Gestor de Insumos
==========================================
Todo queda en un solo archivo: datos/gestor_insumos.db

Es el motor por defecto. Si existe datos/postgres.json se usa PostgreSQL
(base_datos_pg.py); ver base_datos.py.

Tablas
------
  sucursales         Sucursales con empresa, encargado y contacto
  insumos            Tóners y consumibles, con stock y stock mínimo
  envios             Tickets de envío (ENV-0001…): sucursal, fecha, estado…
  envio_items        Ítems de cada ticket: cantidad, descripción, insumo
  comprobantes       Archivos adjuntos a cada ticket (los archivos en sí
                     siguen en la carpeta comprobantes/)
  movimientos_stock  Historial de salidas, devoluciones, ingresos y ajustes
  plantillas         Configuración de las plantillas Word/Excel
  config             Valores sueltos (p. ej. el último número de ticket)

Se puede abrir con "DB Browser for SQLite" (sqlitebrowser.org) para mirar o
exportar los datos. Mejor hacerlo con el servidor cerrado, o solo para leer.

El resto del programa usa las mismas funciones de siempre
(cargar_envios(), guardar_envios(lista), …): cada guardado se hace en una
transacción, así que si se corta la luz a mitad no queda nada a medias.
Los campos que no tienen columna propia se guardan en la columna "extra"
(JSON), para no perder nunca un dato.
"""

import json
import os
import shutil
import sqlite3
import threading
from datetime import datetime, date

_RUTA = None
_LOCAL = threading.local()

ESQUEMA = """
CREATE TABLE IF NOT EXISTS sucursales (
    id          INTEGER PRIMARY KEY,
    nombre      TEXT NOT NULL,
    empresa     TEXT,
    encargado   TEXT,
    contacto    TEXT,
    activa      INTEGER NOT NULL DEFAULT 1,
    creado      TEXT,
    modificado  TEXT,
    extra       TEXT
);

CREATE TABLE IF NOT EXISTS insumos (
    id            INTEGER PRIMARY KEY,
    nombre        TEXT NOT NULL,
    modelo        TEXT,
    tipo          TEXT,
    stock         INTEGER NOT NULL DEFAULT 0,
    stock_minimo  INTEGER,
    unidad        TEXT,
    creado        TEXT,
    modificado    TEXT,
    extra         TEXT
);

CREATE TABLE IF NOT EXISTS envios (
    id                 INTEGER PRIMARY KEY,
    ticket             TEXT,
    sucursal_id        INTEGER REFERENCES sucursales(id),
    sucursal_texto     TEXT,
    insumo_id          INTEGER REFERENCES insumos(id),
    descripcion        TEXT,
    cantidad           INTEGER,
    fecha_envio        TEXT,
    responsable_envio  TEXT,
    observaciones      TEXT,
    estado             TEXT,
    fecha_cierre       TEXT,
    origen             TEXT,
    plantilla          TEXT,
    documento_generado TEXT,   -- JSON {archivo, nombre, tipo, tamano}
    stock_descontado   TEXT,   -- JSON [{insumo_id, insumo, cantidad, stock}]
    creado             TEXT,
    modificado         TEXT,
    extra              TEXT
);
CREATE INDEX IF NOT EXISTS ix_envios_sucursal ON envios(sucursal_id);
CREATE INDEX IF NOT EXISTS ix_envios_estado   ON envios(estado);
CREATE INDEX IF NOT EXISTS ix_envios_ticket   ON envios(ticket);

CREATE TABLE IF NOT EXISTS envio_items (
    envio_id     INTEGER NOT NULL REFERENCES envios(id),
    orden        INTEGER NOT NULL,
    cantidad     INTEGER,
    descripcion  TEXT,
    insumo_id    INTEGER REFERENCES insumos(id),
    extra        TEXT,
    PRIMARY KEY (envio_id, orden)
);

CREATE TABLE IF NOT EXISTS comprobantes (
    envio_id   INTEGER NOT NULL REFERENCES envios(id),
    id         INTEGER NOT NULL,
    archivo    TEXT,      -- nombre del archivo en la carpeta comprobantes/
    nombre     TEXT,      -- nombre original
    tipo       TEXT,
    tamano     INTEGER,
    subido     TEXT,
    rotacion   INTEGER,
    texto_ocr  TEXT,
    datos_ocr  TEXT,      -- JSON con lo interpretado del documento
    nota       TEXT,
    extra      TEXT,
    PRIMARY KEY (envio_id, id)
);

CREATE TABLE IF NOT EXISTS movimientos_stock (
    id         INTEGER PRIMARY KEY,
    fecha      TEXT,
    insumo_id  INTEGER REFERENCES insumos(id),
    insumo     TEXT,
    tipo       TEXT,      -- salida | devolucion | ingreso | ajuste
    cantidad   INTEGER,
    stock      INTEGER,
    envio_id   INTEGER,
    ticket     TEXT,
    nota       TEXT,
    extra      TEXT
);
CREATE INDEX IF NOT EXISTS ix_mov_insumo ON movimientos_stock(insumo_id);

CREATE TABLE IF NOT EXISTS plantillas (
    nombre   TEXT PRIMARY KEY,
    orden    INTEGER,
    archivo  TEXT,
    tipo     TEXT,
    datos    TEXT         -- JSON completo (campos, columnas, último uso…)
);

CREATE TABLE IF NOT EXISTS config (
    clave  TEXT PRIMARY KEY,
    valor  TEXT
);
"""

# Columnas de cada tabla "simple" (lo demás va a extra)
COLUMNAS = {
    "sucursales": ["id", "nombre", "empresa", "encargado", "contacto", "activa", "creado", "modificado"],
    "insumos": ["id", "nombre", "modelo", "tipo", "stock", "stock_minimo", "unidad", "creado", "modificado"],
    "envios": ["id", "ticket", "sucursal_id", "sucursal_texto", "insumo_id", "descripcion", "cantidad",
               "fecha_envio", "responsable_envio", "observaciones", "estado", "fecha_cierre", "origen",
               "plantilla", "documento_generado", "stock_descontado", "creado", "modificado"],
    "movimientos_stock": ["id", "fecha", "insumo_id", "insumo", "tipo", "cantidad", "stock", "envio_id",
                          "ticket", "nota"],
}
COL_ITEMS = ["cantidad", "descripcion", "insumo_id"]
COL_COMPROBANTES = ["id", "archivo", "nombre", "tipo", "tamano", "subido", "rotacion", "texto_ocr",
                    "datos_ocr", "nota"]
COLS_JSON = {"documento_generado", "stock_descontado", "datos_ocr"}
COLS_BOOL = {"activa"}


# ── conexión ────────────────────────────────────────────────────────────────
def _con():
    """Una conexión por hilo (el servidor atiende varios pedidos a la vez)."""
    c = getattr(_LOCAL, "con", None)
    if c is None:
        c = sqlite3.connect(_RUTA, timeout=30)
        c.row_factory = sqlite3.Row
        c.execute("PRAGMA journal_mode=WAL")   # lecturas y escrituras a la vez
        c.execute("PRAGMA synchronous=NORMAL")
        _LOCAL.con = c
    return c


def _a_sql(col, v):
    if v is None:
        return None
    if col in COLS_JSON:
        return json.dumps(v, ensure_ascii=False)
    if col in COLS_BOOL:
        return 1 if v not in (False, 0, "0", "false", "False", "no", "No") else 0
    if isinstance(v, (dict, list)):
        return json.dumps(v, ensure_ascii=False)
    return v


def _de_sql(col, v):
    if col in COLS_JSON and isinstance(v, str):
        try:
            return json.loads(v)
        except ValueError:
            return v
    if col in COLS_BOOL:
        return bool(v)
    return v


def _extra(d, cols):
    resto = {k: v for k, v in d.items() if k not in cols}
    return json.dumps(resto, ensure_ascii=False) if resto else None


def _fila(row, cols):
    d = {}
    for c in cols:
        v = row[c]
        if v is not None:
            d[c] = _de_sql(c, v)
    if row["extra"]:
        try:
            d.update(json.loads(row["extra"]))
        except ValueError:
            pass
    return d


# ── tablas simples ──────────────────────────────────────────────────────────
def _cargar(tabla):
    cols = COLUMNAS[tabla]
    return [_fila(r, cols) for r in _con().execute(f"SELECT * FROM {tabla} ORDER BY id")]


def _guardar(tabla, lista, con=None):
    cols = COLUMNAS[tabla]
    c = con or _con()
    marcas = ",".join("?" * (len(cols) + 1))
    filas = [[_a_sql(k, d.get(k)) for k in cols] + [_extra(d, cols)] for d in lista]
    with c:  # transacción: o se guarda todo o nada
        c.execute(f"DELETE FROM {tabla}")
        c.executemany(f"INSERT INTO {tabla} ({','.join(cols)},extra) VALUES ({marcas})", filas)


def cargar_sucursales():
    return _cargar("sucursales")


def guardar_sucursales(lista):
    _guardar("sucursales", lista)


def cargar_insumos():
    return _cargar("insumos")


def guardar_insumos(lista):
    _guardar("insumos", lista)


def cargar_movimientos():
    return _cargar("movimientos_stock")


def guardar_movimientos(lista):
    _guardar("movimientos_stock", lista)


# ── envíos (con sus ítems y comprobantes) ───────────────────────────────────
def cargar_envios():
    c = _con()
    envios = _cargar("envios")
    items, comps = {}, {}
    for r in c.execute("SELECT * FROM envio_items ORDER BY envio_id, orden"):
        items.setdefault(r["envio_id"], []).append(_fila(r, COL_ITEMS))
    for r in c.execute("SELECT * FROM comprobantes ORDER BY envio_id, id"):
        comps.setdefault(r["envio_id"], []).append(_fila(r, COL_COMPROBANTES))
    for e in envios:
        if e["id"] in items:
            e["items"] = items[e["id"]]
        e["comprobantes"] = comps.get(e["id"], [])
    return envios


def guardar_envios(lista):
    c = _con()
    cols = COLUMNAS["envios"] + ["items", "comprobantes"]
    with c:
        c.execute("DELETE FROM envio_items")
        c.execute("DELETE FROM comprobantes")
        c.execute("DELETE FROM envios")
        marcas = ",".join("?" * (len(COLUMNAS["envios"]) + 1))
        c.executemany(
            f"INSERT INTO envios ({','.join(COLUMNAS['envios'])},extra) VALUES ({marcas})",
            [[_a_sql(k, e.get(k)) for k in COLUMNAS["envios"]] + [_extra(e, cols)] for e in lista])
        c.executemany(
            "INSERT INTO envio_items (envio_id,orden,cantidad,descripcion,insumo_id,extra) VALUES (?,?,?,?,?,?)",
            [[e["id"], i] + [_a_sql(k, it.get(k)) for k in COL_ITEMS] + [_extra(it, COL_ITEMS)]
             for e in lista for i, it in enumerate(e.get("items") or [])])
        marcas_c = ",".join("?" * (len(COL_COMPROBANTES) + 2))
        c.executemany(
            f"INSERT INTO comprobantes (envio_id,{','.join(COL_COMPROBANTES)},extra) VALUES ({marcas_c})",
            [[e["id"]] + [_a_sql(k, cp.get(k)) for k in COL_COMPROBANTES] + [_extra(cp, COL_COMPROBANTES)]
             for e in lista for cp in (e.get("comprobantes") or [])])


# ── plantillas ──────────────────────────────────────────────────────────────
def cargar_plantillas():
    return {r["nombre"]: json.loads(r["datos"] or "{}")
            for r in _con().execute("SELECT nombre, datos FROM plantillas ORDER BY orden, nombre")}


def guardar_plantillas(m):
    c = _con()
    with c:
        c.execute("DELETE FROM plantillas")
        c.executemany("INSERT INTO plantillas (nombre,orden,archivo,tipo,datos) VALUES (?,?,?,?,?)",
                      [(n, i, d.get("archivo"), d.get("tipo"), json.dumps(d, ensure_ascii=False))
                       for i, (n, d) in enumerate(m.items())])


# ── config ──────────────────────────────────────────────────────────────────
def leer_config(clave, defecto=None):
    r = _con().execute("SELECT valor FROM config WHERE clave=?", (clave,)).fetchone()
    return r["valor"] if r else defecto


def escribir_config(clave, valor):
    c = _con()
    with c:
        c.execute("INSERT INTO config (clave,valor) VALUES (?,?) "
                  "ON CONFLICT(clave) DO UPDATE SET valor=excluded.valor", (clave, str(valor)))


# ── arranque: crear, migrar desde JSON y respaldar ──────────────────────────
ARCHIVOS_JSON = {
    "sucursales": "sucursales.json",
    "insumos": "insumos.json",
    "envios": "envios_toner.json",
    "movimientos": "movimientos_stock.json",
    "plantillas": "plantillas_meta.json",
    "contador": "contador_tickets.json",
}


def _leer_json(ruta, defecto):
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return defecto


def iniciar(datos_dir):
    """Crea la base si no existe. Si encuentra los .json de versiones anteriores,
    los importa una sola vez y los mueve a datos/json_migrados_<fecha>/."""
    global _RUTA
    _RUTA = os.path.join(datos_dir, "gestor_insumos.db")
    nueva = not os.path.exists(_RUTA)
    c = _con()
    c.executescript(ESQUEMA)
    c.commit()

    rutas = {k: os.path.join(datos_dir, v) for k, v in ARCHIVOS_JSON.items()}
    hay_json = [k for k, r in rutas.items() if os.path.exists(r)]
    migrado = None
    if hay_json and leer_config("migrado_desde_json") is None:
        guardar_sucursales(_leer_json(rutas["sucursales"], []))
        guardar_insumos(_leer_json(rutas["insumos"], []))
        guardar_envios(_leer_json(rutas["envios"], []))
        guardar_movimientos(_leer_json(rutas["movimientos"], []))
        guardar_plantillas(_leer_json(rutas["plantillas"], {}))
        cont = _leer_json(rutas["contador"], {})
        if cont.get("ultimo"):
            escribir_config("ultimo_ticket", int(cont["ultimo"]))
        escribir_config("migrado_desde_json", datetime.now().isoformat(timespec="seconds"))
        destino = os.path.join(datos_dir, "json_migrados_" + date.today().isoformat())
        os.makedirs(destino, exist_ok=True)
        for k in hay_json:
            try:
                shutil.move(rutas[k], os.path.join(destino, os.path.basename(rutas[k])))
            except OSError:
                pass
        migrado = destino
    elif nueva:
        escribir_config("migrado_desde_json", "no habia datos anteriores")
    _respaldo_diario(datos_dir)
    return {"ruta": _RUTA, "migrado": migrado, "nueva": nueva}


def _respaldo_diario(datos_dir, conservar=14):
    """Una copia por día en datos/respaldos/ (se guardan las últimas 14)."""
    carpeta = os.path.join(datos_dir, "respaldos")
    os.makedirs(carpeta, exist_ok=True)
    destino = os.path.join(carpeta, f"gestor_insumos_{date.today().isoformat()}.db")
    if not os.path.exists(destino):
        try:
            dst = sqlite3.connect(destino)
            with dst:
                _con().backup(dst)
            dst.close()
        except sqlite3.Error:
            pass
    copias = sorted(f for f in os.listdir(carpeta) if f.startswith("gestor_insumos_") and f.endswith(".db"))
    for viejo in copias[:-conservar]:
        try:
            os.remove(os.path.join(carpeta, viejo))
        except OSError:
            pass


def resumen():
    c = _con()
    return {t: c.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
            for t in ("sucursales", "insumos", "envios", "envio_items", "comprobantes",
                      "movimientos_stock", "plantillas")}
