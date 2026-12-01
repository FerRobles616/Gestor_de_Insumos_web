#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Base de datos PostgreSQL del Gestor de Insumos
==============================================
Mismas funciones que base_datos_sqlite.py (cargar_envios(), guardar_envios(lista),
…), pero contra la base "gestor_insumos" (esquema "insumos") creada con
postgresql/01_esquema.sql. Se activa con datos/postgres.json (ver base_datos.py).

Diferencias con SQLite que conviene saber
-----------------------------------------
* Las columnas tienen tipos reales (date, timestamp, boolean, jsonb) y
  restricciones. Si un valor no entra en su columna (una fecha mal escrita,
  un número con letras, un id de sucursal que ya no existe…), la columna queda
  con un valor válido (o vacía) y el valor original se guarda tal cual en
  "extra", así que el programa lo recupera igual que antes: nunca se pierde.
* Fechas y horas vuelven como texto ISO ("2026-10-14", "2026-10-14T11:04:59")
  y los jsonb como dict/list, igual que con SQLite.
* Sucursales, insumos y envíos se guardan con "upsert": solo se tocan las filas
  que cambiaron y se borran las que ya no están (en SQLite se reescribía toda
  la tabla). Así las claves foráneas funcionan: si se elimina una sucursal,
  sus envíos quedan con sucursal_texto pero sin sucursal_id.
* Respaldo diario con pg_dump en datos/respaldos/ (se guardan los últimos 14).
"""

import glob
import json
import os
import re
import shutil
import subprocess
import threading
from datetime import date, datetime

import psycopg
from psycopg.rows import dict_row
from psycopg.types.json import Jsonb

_CFG = {}
_LIBRES = []                 # conexiones libres para reusar
_LIBRES_LOCK = threading.Lock()
_MAX_LIBRES = 8

T, I, B, D, TS, J = "text", "int", "bool", "date", "timestamp", "json"

TABLAS = {
    "sucursales": {"id": I, "nombre": T, "empresa": T, "encargado": T, "contacto": T, "activa": B,
                   "creado": TS, "modificado": TS},
    "insumos": {"id": I, "nombre": T, "modelo": T, "tipo": T, "stock": I, "stock_minimo": I, "unidad": T,
                "creado": TS, "modificado": TS},
    "envios": {"id": I, "ticket": T, "sucursal_id": I, "sucursal_texto": T, "insumo_id": I, "descripcion": T,
               "cantidad": I, "fecha_envio": D, "responsable_envio": T, "observaciones": T, "estado": T,
               "fecha_cierre": D, "origen": T, "plantilla": T, "documento_generado": J, "stock_descontado": J,
               "creado": TS, "modificado": TS},
    "movimientos_stock": {"id": I, "fecha": TS, "insumo_id": I, "insumo": T, "tipo": T, "cantidad": I,
                          "stock": I, "envio_id": I, "ticket": T, "nota": T},
}
COL_ITEMS = {"cantidad": I, "descripcion": T, "insumo_id": I}
COL_COMPROBANTES = {"id": I, "archivo": T, "nombre": T, "tipo": T, "tamano": I, "subido": TS, "rotacion": I,
                    "texto_ocr": T, "datos_ocr": J, "nota": T}
TIPOS_MOV = ("salida", "devolucion", "ingreso", "ajuste")

# Lo que hay que corregir para que la fila respete las restricciones del esquema.
# Cada función recibe (valor_convertido, registro_original) y devuelve el valor
# que va a la columna; si difiere, el original queda en "extra".
_SIEMPRE = {"nombre": lambda v, d: "" if v is None else v}
ARREGLOS = {
    "sucursales": _SIEMPRE,
    "insumos": {**_SIEMPRE,
                "stock": lambda v, d: 0 if v is None else v,
                "stock_minimo": lambda v, d: v if v is None or v >= 0 else None},
    "envios": {"estado": lambda v, d: v if v in ("abierto", "cerrado") else
               ("cerrado" if v == "recibido" or d.get("comprobantes") else "abierto")},
    "movimientos_stock": {"tipo": lambda v, d: v if v in TIPOS_MOV else "ajuste",
                          "cantidad": lambda v, d: 0 if v is None else v},
}


# ── conexión ────────────────────────────────────────────────────────────────
def configurar(cfg):
    _CFG.clear()
    _CFG.update(cfg)


def _conectar():
    esq = _CFG.get("esquema") or "insumos"
    return psycopg.connect(
        host=_CFG.get("host") or "localhost", port=int(_CFG.get("port") or 5432),
        dbname=_CFG.get("dbname") or "gestor_insumos", user=_CFG.get("user") or "postgres",
        password=_CFG.get("password") or None,      # None → PGPASSWORD / pgpass.conf
        connect_timeout=10, autocommit=True, row_factory=dict_row,
        options=f"-c search_path={esq},public", application_name="gestor_insumos")


def _usar(fn):
    """Ejecuta fn(conexion) con una conexión del pozo. Si la conexión se había
    caído (p. ej. se reinició PostgreSQL), reintenta una vez con una nueva."""
    for intento in (0, 1):
        with _LIBRES_LOCK:
            c = _LIBRES.pop() if _LIBRES else None
        if c is None or c.closed:
            c = _conectar()
        try:
            r = fn(c)
        except psycopg.OperationalError:
            c.close()
            if intento:
                raise
            continue
        except BaseException:
            _devolver(c)
            raise
        _devolver(c)
        return r


def _devolver(c):
    if c.closed or c.info.transaction_status != psycopg.pq.TransactionStatus.IDLE:
        c.close()
        return
    with _LIBRES_LOCK:
        if len(_LIBRES) < _MAX_LIBRES:
            _LIBRES.append(c)
            return
    c.close()


# ── conversión de valores ───────────────────────────────────────────────────
def _json_dumps(o):
    # PostgreSQL no acepta el carácter nulo dentro de jsonb (puede venir del OCR)
    return json.dumps(o, ensure_ascii=False).replace("\\u0000", "")


def _a_pg(tipo, v):
    """Valor de Python → (valor para la columna, exacto). exacto=False quiere
    decir que al leerlo no volvería igual, y entonces se guarda también en extra."""
    if v is None:
        return None, True
    if tipo == J:
        return Jsonb(v, dumps=_json_dumps), True
    if tipo == B:
        return v not in (False, 0, "0", "false", "False", "no", "No"), isinstance(v, bool)
    if tipo == I:
        if isinstance(v, bool):
            return int(v), False
        if isinstance(v, int):
            n = v
        elif isinstance(v, float) and v.is_integer():
            n = int(v)                      # SQLite hacía lo mismo
        elif isinstance(v, str) and re.fullmatch(r"[-+]?\d+", v.strip()):
            n = int(v)
        else:
            return None, False
        return (n, True) if -2 ** 31 <= n < 2 ** 31 else (None, False)
    if tipo == T:
        if isinstance(v, str):
            return v.replace("\x00", ""), True
        if isinstance(v, bool):
            return str(v), False
        if isinstance(v, (int, float)):
            return str(v), True             # SQLite también lo devolvía como texto
        if isinstance(v, (dict, list)):
            return _json_dumps(v), True
        return str(v), False
    if tipo == D:
        if isinstance(v, str):
            try:
                d = date.fromisoformat(v[:10])
            except ValueError:
                return None, False
            return d, d.isoformat() == v
        return None, False
    if tipo == TS:
        if isinstance(v, str):
            try:
                t = datetime.fromisoformat(v)
            except ValueError:
                return None, False
            if t.tzinfo:
                return t.astimezone().replace(tzinfo=None), False
            return t, t.isoformat() == v
        return None, False
    raise ValueError(tipo)


def _de_pg(v):
    if isinstance(v, (datetime, date)):
        return v.isoformat()
    return v


def _a_fila(d, cols, arreglos=None, fks=None):
    """dict del programa → lista de valores (columnas + extra)."""
    extra = {k: v for k, v in d.items() if k not in cols}
    vals = []
    for col, tipo in cols.items():
        crudo = d.get(col)
        v, exacto = _a_pg(tipo, crudo)
        if fks and col in fks and v is not None and v not in fks[col]:
            v, exacto = None, False         # apunta a algo que ya no existe
        if arreglos and col in arreglos:
            nuevo = arreglos[col](v, d)
            if nuevo != v:
                v, exacto = nuevo, False
        if not exacto and col in d:
            extra[col] = crudo
        vals.append(v)
    vals.append(Jsonb(extra, dumps=_json_dumps) if extra else None)
    return vals


def _de_fila(row, cols):
    d = {c: _de_pg(row[c]) for c in cols if row[c] is not None}
    if row.get("extra"):
        d.update(row["extra"])
    return d


# ── escritura genérica ──────────────────────────────────────────────────────
def _ids(c, tabla):
    return {r["id"] for r in c.execute(f"SELECT id FROM {tabla}")}


def _upsert(c, tabla, cols, filas):
    """Inserta/actualiza solo lo que cambió y borra lo que ya no está."""
    nombres = list(cols) + ["extra"]
    resto = [n for n in nombres if n != "id"]
    distinto = (f"({', '.join('t.' + n for n in resto)}) IS DISTINCT FROM "
                f"({', '.join('EXCLUDED.' + n for n in resto)})")
    sql = (f"INSERT INTO {tabla} AS t ({', '.join(nombres)}) VALUES ({', '.join(['%s'] * len(nombres))}) "
           f"ON CONFLICT (id) DO UPDATE SET {', '.join(f'{n} = EXCLUDED.{n}' for n in resto)} "
           f"WHERE {distinto}")
    ids = [f[0] for f in filas if f[0] is not None]
    if ids:
        c.execute(f"DELETE FROM {tabla} WHERE NOT (id = ANY(%s))", (ids,))
    else:
        c.execute(f"DELETE FROM {tabla}")
    if filas:
        c.cursor().executemany(sql, filas)
    _ajustar_secuencia(c, tabla)


def _ajustar_secuencia(c, tabla):
    """Que un INSERT hecho a mano (sin id) no choque con los ids del programa."""
    esq = _CFG.get("esquema") or "insumos"
    c.execute(f"SELECT setval(pg_get_serial_sequence('{esq}.{tabla}', 'id'), "
              f"coalesce(max(id), 0) + 1, false) FROM {tabla}")


def _cargar(tabla):
    cols = TABLAS[tabla]
    sql = f"SELECT {', '.join(cols)}, extra FROM {tabla} ORDER BY id"
    return _usar(lambda c: [_de_fila(r, cols) for r in c.execute(sql)])


def _guardar(tabla, lista, fks=None):
    cols = TABLAS[tabla]

    def hacer(c):
        with c.transaction():   # o se guarda todo o nada
            claves = {col: _ids(c, t) for col, t in (fks or {}).items()}
            filas = [_a_fila(d, cols, ARREGLOS.get(tabla), claves) for d in lista]
            if tabla == "movimientos_stock":   # nada depende de esta tabla
                c.execute("DELETE FROM movimientos_stock")
                nombres = list(cols) + ["extra"]
                c.cursor().executemany(
                    f"INSERT INTO movimientos_stock ({', '.join(nombres)}) "
                    f"VALUES ({', '.join(['%s'] * len(nombres))})",
                    [[f[0], f[1] or datetime.now().replace(microsecond=0)] + f[2:] for f in filas])
                _ajustar_secuencia(c, tabla)
            else:
                _upsert(c, tabla, cols, filas)
    _usar(hacer)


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
    _guardar("movimientos_stock", lista, fks={"insumo_id": "insumos"})


# ── envíos (con sus ítems y comprobantes) ───────────────────────────────────
def cargar_envios():
    def hacer(c):
        cols = TABLAS["envios"]
        envios = [_de_fila(r, cols) for r in
                  c.execute(f"SELECT {', '.join(cols)}, extra FROM envios ORDER BY id")]
        items, comps = {}, {}
        for r in c.execute("SELECT * FROM envio_items ORDER BY envio_id, orden"):
            items.setdefault(r["envio_id"], []).append(_de_fila(r, COL_ITEMS))
        for r in c.execute("SELECT * FROM comprobantes ORDER BY envio_id, id"):
            comps.setdefault(r["envio_id"], []).append(_de_fila(r, COL_COMPROBANTES))
        for e in envios:
            if e["id"] in items:
                e["items"] = items[e["id"]]
            e["comprobantes"] = comps.get(e["id"], [])
        return envios
    return _usar(hacer)


def guardar_envios(lista):
    cols = TABLAS["envios"]

    def hacer(c):
        with c.transaction():
            fks = {"sucursal_id": _ids(c, "sucursales"), "insumo_id": _ids(c, "insumos")}
            filas, tickets = [], set()
            for e in lista:
                cuerpo = {k: v for k, v in e.items() if k not in ("items", "comprobantes")}
                f = _a_fila(cuerpo, cols, ARREGLOS["envios"], fks)
                t = f[1]
                if t is not None and t in tickets:      # ticket repetido: la columna es UNIQUE
                    f[1] = None
                    extra = dict(f[-1].obj) if f[-1] else {}
                    extra["ticket"] = e.get("ticket")
                    f[-1] = Jsonb(extra, dumps=_json_dumps)
                tickets.add(t)
                filas.append(f)
            _upsert(c, "envios", cols, filas)
            c.execute("DELETE FROM envio_items")
            c.execute("DELETE FROM comprobantes")
            n_it = ["envio_id", "orden"] + list(COL_ITEMS) + ["extra"]
            c.cursor().executemany(
                f"INSERT INTO envio_items ({', '.join(n_it)}) VALUES ({', '.join(['%s'] * len(n_it))})",
                [[e["id"], i] + _a_fila(it, COL_ITEMS, fks={"insumo_id": fks["insumo_id"]})
                 for e in lista for i, it in enumerate(e.get("items") or [])])
            n_cp = ["envio_id"] + list(COL_COMPROBANTES) + ["extra"]
            c.cursor().executemany(
                f"INSERT INTO comprobantes ({', '.join(n_cp)}) VALUES ({', '.join(['%s'] * len(n_cp))})",
                [[e["id"]] + _a_fila(cp, COL_COMPROBANTES)
                 for e in lista for cp in (e.get("comprobantes") or [])])
    _usar(hacer)


# ── plantillas ──────────────────────────────────────────────────────────────
def cargar_plantillas():
    return _usar(lambda c: {r["nombre"]: r["datos"] or {} for r in
                            c.execute("SELECT nombre, datos FROM plantillas ORDER BY orden, nombre")})


def guardar_plantillas(m):
    def hacer(c):
        with c.transaction():
            c.execute("DELETE FROM plantillas")
            c.cursor().executemany(
                "INSERT INTO plantillas (nombre, orden, archivo, tipo, datos) VALUES (%s, %s, %s, %s, %s)",
                [(n, i, _a_pg(T, d.get("archivo"))[0],
                  d.get("tipo") if d.get("tipo") in ("docx", "xlsx") else None,
                  Jsonb(d, dumps=_json_dumps))
                 for i, (n, d) in enumerate(m.items())])
    _usar(hacer)


# ── config ──────────────────────────────────────────────────────────────────
def leer_config(clave, defecto=None):
    r = _usar(lambda c: c.execute("SELECT valor FROM config WHERE clave = %s", (clave,)).fetchone())
    return r["valor"] if r else defecto


def escribir_config(clave, valor):
    _usar(lambda c: c.execute(
        "INSERT INTO config (clave, valor) VALUES (%s, %s) "
        "ON CONFLICT (clave) DO UPDATE SET valor = EXCLUDED.valor", (clave, str(valor))))


# ── arranque: esquema, migración desde SQLite y respaldo ────────────────────
AJUSTES = """
-- Respeta el "modificado" que pone el programa; solo lo completa si no cambió
-- (por ejemplo, en un UPDATE hecho a mano desde psql o pgAdmin).
CREATE OR REPLACE FUNCTION tg_modificado() RETURNS trigger LANGUAGE plpgsql AS $$
BEGIN
    IF NEW.modificado IS NOT DISTINCT FROM OLD.modificado THEN
        NEW.modificado := localtimestamp(0);
    END IF;
    RETURN NEW;
END $$;
"""


def _descripcion():
    return (f"PostgreSQL {_CFG.get('dbname') or 'gestor_insumos'} en "
            f"{_CFG.get('host') or 'localhost'}:{_CFG.get('port') or 5432} "
            f"(esquema {_CFG.get('esquema') or 'insumos'})")


def _preparar_esquema(base_dir):
    esq = _CFG.get("esquema") or "insumos"

    def hacer(c):
        existe = c.execute("SELECT to_regclass(%s) AS t", (f"{esq}.envios",)).fetchone()["t"]
        nueva = existe is None
        if nueva:
            ruta = os.path.join(base_dir, "postgresql", "01_esquema.sql")
            if esq != "insumos" or not os.path.exists(ruta):
                raise RuntimeError(f"La base no tiene las tablas del esquema '{esq}'. "
                                   f"Crealas con postgresql/01_esquema.sql.")
            with open(ruta, encoding="utf-8") as f:
                c.execute(f.read())
        c.execute(AJUSTES)
        return nueva
    return _usar(hacer)


def _migrar_desde_sqlite(datos_dir):
    """La primera vez que se usa PostgreSQL copia todo lo que había en SQLite
    (o en los .json de versiones anteriores). Se hace una sola vez."""
    if leer_config("migrado_desde_sqlite") is not None:
        return None
    import base_datos_sqlite as sq
    hay_sqlite = os.path.exists(os.path.join(datos_dir, "gestor_insumos.db"))
    hay_json = any(os.path.exists(os.path.join(datos_dir, f)) for f in sq.ARCHIVOS_JSON.values())
    if not hay_sqlite and not hay_json:
        escribir_config("migrado_desde_sqlite", "no habia datos anteriores")
        return None
    sq.iniciar(datos_dir)     # migra los .json si quedaban y hace su respaldo
    guardar_sucursales(sq.cargar_sucursales())
    guardar_insumos(sq.cargar_insumos())
    guardar_envios(sq.cargar_envios())
    guardar_movimientos(sq.cargar_movimientos())
    guardar_plantillas(sq.cargar_plantillas())
    for r in sq._con().execute("SELECT clave, valor FROM config"):
        escribir_config(r["clave"], r["valor"])
    escribir_config("migrado_desde_sqlite", datetime.now().isoformat(timespec="seconds"))
    return sq.resumen()


def _buscar_pg_dump():
    if _CFG.get("pg_dump"):
        return _CFG["pg_dump"]
    encontrado = shutil.which("pg_dump")
    if encontrado:
        return encontrado
    candidatos = glob.glob(r"C:\Program Files\PostgreSQL\*\bin\pg_dump.exe")
    candidatos.sort(key=lambda p: int(re.search(r"PostgreSQL\\(\d+)", p).group(1)) if re.search(
        r"PostgreSQL\\(\d+)", p) else 0)
    return candidatos[-1] if candidatos else None


def _respaldo_diario(datos_dir, conservar=14):
    """Una copia por día en datos/respaldos/gestor_insumos_pg_<fecha>.backup
    (formato de pg_dump; se restaura con pg_restore). Corre en segundo plano."""
    carpeta = os.path.join(datos_dir, "respaldos")
    os.makedirs(carpeta, exist_ok=True)
    for viejo in glob.glob(os.path.join(carpeta, "gestor_insumos_pg_*.backup.tmp")):
        try:                                   # quedó a medias (se cerró el servidor)
            os.remove(viejo)
        except OSError:
            pass
    destino = os.path.join(carpeta, f"gestor_insumos_pg_{date.today().isoformat()}.backup")
    if os.path.exists(destino):
        return
    exe = _buscar_pg_dump()
    if not exe:
        print("  Aviso: no se encontró pg_dump; no se hizo el respaldo diario de PostgreSQL.")
        return

    def hacer():
        entorno = dict(os.environ)
        if _CFG.get("password"):
            entorno["PGPASSWORD"] = _CFG["password"]
        temporal = destino + ".tmp"
        try:
            r = subprocess.run(
                [exe, "-h", str(_CFG.get("host") or "localhost"), "-p", str(_CFG.get("port") or 5432),
                 "-U", _CFG.get("user") or "postgres", "-d", _CFG.get("dbname") or "gestor_insumos",
                 "-n", _CFG.get("esquema") or "insumos", "-Fc", "-f", temporal],
                env=entorno, capture_output=True, text=True, timeout=600)
            if r.returncode != 0:
                print(f"  Aviso: falló el respaldo con pg_dump: {(r.stderr or '').strip()[-400:]}")
                return
            os.replace(temporal, destino)
        except (OSError, subprocess.SubprocessError) as e:
            print(f"  Aviso: no se pudo hacer el respaldo con pg_dump: {e}")
            return
        finally:
            if os.path.exists(temporal):
                try:
                    os.remove(temporal)
                except OSError:
                    pass
        copias = sorted(f for f in os.listdir(carpeta)
                        if f.startswith("gestor_insumos_pg_") and f.endswith(".backup"))
        for viejo in copias[:-conservar]:
            try:
                os.remove(os.path.join(carpeta, viejo))
            except OSError:
                pass
    threading.Thread(target=hacer, name="respaldo_pg", daemon=True).start()


def iniciar(datos_dir):
    base_dir = os.path.dirname(os.path.abspath(__file__))
    try:
        nueva = _preparar_esquema(base_dir)
    except psycopg.OperationalError as e:
        raise RuntimeError(
            f"\nNo se pudo conectar a {_descripcion()}:\n  {e}\n"
            f"Revisá que el servicio de PostgreSQL esté iniciado y los datos de datos/postgres.json "
            f"(o la variable GESTOR_PG_PASSWORD). Para volver a SQLite, renombrá datos/postgres.json.") from None
    migrado = _migrar_desde_sqlite(datos_dir)
    if migrado:
        print(f"  Se copiaron a PostgreSQL los datos de SQLite: {migrado}")
        print("  (datos/gestor_insumos.db queda como estaba, pero ya no se usa)")
    _respaldo_diario(datos_dir)
    return {"ruta": _descripcion(), "migrado": None, "nueva": nueva, "motor": "postgresql"}


def resumen():
    return _usar(lambda c: {t: c.execute(f"SELECT count(*) AS n FROM {t}").fetchone()["n"]
                            for t in ("sucursales", "insumos", "envios", "envio_items", "comprobantes",
                                      "movimientos_stock", "plantillas")})
