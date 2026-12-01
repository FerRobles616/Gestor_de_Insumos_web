#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Base de datos del Gestor de Insumos
===================================
El resto del programa usa siempre las mismas funciones (cargar_envios(),
guardar_envios(lista), leer_config(), …). Este módulo elige dónde se guardan:

  PostgreSQL  si existe datos/postgres.json (o la variable GESTOR_BD=postgres).
              Ver base_datos_pg.py. La primera vez copia solo los datos que
              había en SQLite.
  SQLite      en cualquier otro caso: datos/gestor_insumos.db
              (ver base_datos_sqlite.py).

datos/postgres.json (copiá postgresql/postgres.ejemplo.json):
    {"host": "localhost", "port": 5432, "dbname": "gestor_insumos",
     "user": "postgres", "password": "…", "esquema": "insumos"}

La contraseña también puede ir en la variable de entorno GESTOR_PG_PASSWORD
(o PGPASSWORD / pgpass.conf) y dejarse fuera del archivo. Las variables
GESTOR_PG_HOST, GESTOR_PG_PORT, GESTOR_PG_DBNAME, GESTOR_PG_USER y
GESTOR_PG_ESQUEMA pisan lo que diga el archivo. GESTOR_BD=sqlite obliga a usar
SQLite aunque exista el archivo.

Si PostgreSQL está configurado pero no responde, el servidor NO arranca (para
no repartir los datos entre dos bases). Para volver a SQLite a propósito,
renombrá datos/postgres.json.
"""

import importlib
import json
import os

_impl = None
CLAVES_PG = ("host", "port", "dbname", "user", "password", "esquema")


def configuracion_pg(datos_dir):
    """dict con la conexión a PostgreSQL, o None si hay que usar SQLite."""
    forzado = (os.environ.get("GESTOR_BD") or "").strip().lower()
    if forzado == "sqlite":
        return None
    ruta = os.path.join(datos_dir, "postgres.json")
    cfg = {}
    if os.path.exists(ruta):
        with open(ruta, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        if cfg.get("activo", True) is False and forzado != "postgres":
            return None
    elif forzado != "postgres":
        return None
    for k in CLAVES_PG:
        v = os.environ.get("GESTOR_PG_" + k.upper())
        if v:
            cfg[k] = v
    return cfg


def _cargar_psycopg():
    try:
        import psycopg  # noqa: F401
    except ImportError:
        from motor_documentos import _instalar
        _instalar("psycopg[binary]")
        importlib.invalidate_caches()
        import psycopg  # noqa: F401


def iniciar(datos_dir):
    global _impl
    cfg = configuracion_pg(datos_dir)
    if cfg is None:
        import base_datos_sqlite as m
    else:
        _cargar_psycopg()
        import base_datos_pg as m
        m.configurar(cfg)
    _impl = m
    return m.iniciar(datos_dir)


def motor():
    return "postgresql" if _impl and _impl.__name__ == "base_datos_pg" else "sqlite"


def cargar_sucursales():
    return _impl.cargar_sucursales()


def guardar_sucursales(lista):
    _impl.guardar_sucursales(lista)


def cargar_insumos():
    return _impl.cargar_insumos()


def guardar_insumos(lista):
    _impl.guardar_insumos(lista)


def cargar_movimientos():
    return _impl.cargar_movimientos()


def guardar_movimientos(lista):
    _impl.guardar_movimientos(lista)


def cargar_envios():
    return _impl.cargar_envios()


def guardar_envios(lista):
    _impl.guardar_envios(lista)


def cargar_plantillas():
    return _impl.cargar_plantillas()


def guardar_plantillas(m):
    _impl.guardar_plantillas(m)


def leer_config(clave, defecto=None):
    return _impl.leer_config(clave, defecto)


def escribir_config(clave, valor):
    _impl.escribir_config(clave, valor)


def resumen():
    return _impl.resumen()
