#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Exporta los datos de datos/gestor_insumos.db (SQLite) a 02_datos.sql, listo
para cargar en PostgreSQL después de 01_esquema.sql.

    python postgresql/exportar_datos.py

No necesita librerías extra: lee la base en modo solo lectura (se puede correr
con el servidor prendido) y escribe INSERTs de SQL plano.
"""

import json
import os
import re
import sqlite3

AQUI = os.path.dirname(os.path.abspath(__file__))
BD = os.path.join(AQUI, "..", "datos", "gestor_insumos.db")
SALIDA = os.path.join(AQUI, "02_datos.sql")

RE_FECHA = re.compile(r"^\d{4}-\d{2}-\d{2}")
RE_FECHA_HORA = re.compile(r"^\d{4}-\d{2}-\d{2}([T ]\d{2}:\d{2}(:\d{2}(\.\d+)?)?)?$")


def lit(v):
    """Valor Python → literal SQL."""
    if v is None:
        return "NULL"
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, (int, float)):
        return repr(v)
    return "'" + str(v).replace("'", "''") + "'"


def jsonb(v):
    if v in (None, ""):
        return "NULL"
    if isinstance(v, str):
        try:
            v = json.loads(v)
        except ValueError:
            v = {"valor": v}
    return lit(json.dumps(v, ensure_ascii=False)) + "::jsonb"


def fecha(v):
    v = (v or "").strip() if isinstance(v, str) else v
    return lit(v[:10]) if isinstance(v, str) and RE_FECHA.match(v) else "NULL"


def fecha_hora(v):
    v = (v or "").strip() if isinstance(v, str) else v
    return lit(v) if isinstance(v, str) and RE_FECHA_HORA.match(v) else "NULL"


def estado(e):
    """Misma normalización que cargar_envios() en servidor_documentos.py."""
    est = e["estado"]
    if est in ("abierto", "cerrado"):
        return est
    if est == "recibido":
        return "cerrado"
    return "cerrado" if e["_comps"] else "abierto"


def insert(tabla, cols, filas):
    if not filas:
        return f"-- {tabla}: sin datos\n"
    vals = ",\n".join("  (" + ", ".join(f) + ")" for f in filas)
    return f"INSERT INTO {tabla} ({', '.join(cols)}) VALUES\n{vals};\n"


def main():
    c = sqlite3.connect(f"file:{BD}?mode=ro", uri=True)
    c.row_factory = sqlite3.Row
    q = lambda sql: c.execute(sql).fetchall()  # noqa: E731
    out = ["-- Datos exportados desde gestor_insumos.db",
           "SET search_path TO insumos, public;", "BEGIN;", ""]

    out.append(insert("sucursales",
        ["id", "nombre", "empresa", "encargado", "contacto", "activa", "creado", "modificado", "extra"],
        [[lit(r["id"]), lit(r["nombre"]), lit(r["empresa"]), lit(r["encargado"]), lit(r["contacto"]),
          lit(bool(r["activa"])), fecha_hora(r["creado"]), fecha_hora(r["modificado"]), jsonb(r["extra"])]
         for r in q("SELECT * FROM sucursales ORDER BY id")]))

    out.append(insert("insumos",
        ["id", "nombre", "modelo", "tipo", "stock", "stock_minimo", "unidad", "creado", "modificado", "extra"],
        [[lit(r["id"]), lit(r["nombre"]), lit(r["modelo"]), lit(r["tipo"]), lit(r["stock"] or 0),
          lit(r["stock_minimo"]), lit(r["unidad"]), fecha_hora(r["creado"]), fecha_hora(r["modificado"]),
          jsonb(r["extra"])]
         for r in q("SELECT * FROM insumos ORDER BY id")]))

    con_comps = {r[0] for r in q("SELECT DISTINCT envio_id FROM comprobantes")}
    sucs = {r[0] for r in q("SELECT id FROM sucursales")}
    ins = {r[0] for r in q("SELECT id FROM insumos")}
    filas = []
    for r in q("SELECT * FROM envios ORDER BY id"):
        e = dict(r, _comps=r["id"] in con_comps)
        filas.append([lit(r["id"]), lit(r["ticket"]),
                      lit(r["sucursal_id"] if r["sucursal_id"] in sucs else None), lit(r["sucursal_texto"]),
                      lit(r["insumo_id"] if r["insumo_id"] in ins else None), lit(r["descripcion"]),
                      lit(r["cantidad"]), fecha(r["fecha_envio"]), lit(r["responsable_envio"]),
                      lit(r["observaciones"]), lit(estado(e)), fecha(r["fecha_cierre"]), lit(r["origen"]),
                      lit(r["plantilla"]), jsonb(r["documento_generado"]), jsonb(r["stock_descontado"]),
                      fecha_hora(r["creado"]), fecha_hora(r["modificado"]), jsonb(r["extra"])])
    out.append(insert("envios",
        ["id", "ticket", "sucursal_id", "sucursal_texto", "insumo_id", "descripcion", "cantidad",
         "fecha_envio", "responsable_envio", "observaciones", "estado", "fecha_cierre", "origen",
         "plantilla", "documento_generado", "stock_descontado", "creado", "modificado", "extra"], filas))

    out.append(insert("envio_items", ["envio_id", "orden", "cantidad", "descripcion", "insumo_id", "extra"],
        [[lit(r["envio_id"]), lit(r["orden"]), lit(r["cantidad"]), lit(r["descripcion"]),
          lit(r["insumo_id"] if r["insumo_id"] in ins else None), jsonb(r["extra"])]
         for r in q("SELECT * FROM envio_items ORDER BY envio_id, orden")]))

    out.append(insert("comprobantes",
        ["envio_id", "id", "archivo", "nombre", "tipo", "tamano", "subido", "rotacion", "texto_ocr",
         "datos_ocr", "nota", "extra"],
        [[lit(r["envio_id"]), lit(r["id"]), lit(r["archivo"]), lit(r["nombre"]), lit(r["tipo"]),
          lit(r["tamano"]), fecha_hora(r["subido"]), lit(r["rotacion"]), lit(r["texto_ocr"]),
          jsonb(r["datos_ocr"]), lit(r["nota"]), jsonb(r["extra"])]
         for r in q("SELECT * FROM comprobantes ORDER BY envio_id, id")]))

    out.append(insert("movimientos_stock",
        ["id", "fecha", "insumo_id", "insumo", "tipo", "cantidad", "stock", "envio_id", "ticket", "nota", "extra"],
        [[lit(r["id"]), fecha_hora(r["fecha"]) if fecha_hora(r["fecha"]) != "NULL" else "now()",
          lit(r["insumo_id"] if r["insumo_id"] in ins else None), lit(r["insumo"]), lit(r["tipo"]),
          lit(r["cantidad"] or 0), lit(r["stock"]), lit(r["envio_id"]), lit(r["ticket"]), lit(r["nota"]),
          jsonb(r["extra"])]
         for r in q("SELECT * FROM movimientos_stock ORDER BY id")]))

    out.append(insert("plantillas", ["nombre", "orden", "archivo", "tipo", "datos"],
        [[lit(r["nombre"]), lit(r["orden"]), lit(r["archivo"]), lit(r["tipo"]),
          jsonb(r["datos"] or "{}")]
         for r in q("SELECT * FROM plantillas ORDER BY orden, nombre")]))

    out.append(insert("config", ["clave", "valor"],
        [[lit(r["clave"]), lit(r["valor"])] for r in q("SELECT * FROM config ORDER BY clave")]))

    # Que los próximos id automáticos sigan después de los importados
    out.append("")
    for t in ("sucursales", "insumos", "envios", "movimientos_stock"):
        out.append(f"SELECT setval(pg_get_serial_sequence('insumos.{t}', 'id'), "
                   f"coalesce((SELECT max(id) FROM {t}), 0) + 1, false);")
    out += ["", "COMMIT;", ""]

    with open(SALIDA, "w", encoding="utf-8") as f:
        f.write("\n".join(out))
    print("Generado:", SALIDA)


if __name__ == "__main__":
    main()
