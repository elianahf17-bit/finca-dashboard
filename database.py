"""
Todo lo relacionado con guardar y leer datos de la base de datos SQLite.

No necesitas instalar ningún programa de base de datos aparte: SQLite
guarda todo en un solo archivo (datos/finca.db) que se crea automáticamente.
"""

import sqlite3
import os
from config import BASE_DE_DATOS, CARPETA_DATOS, CARPETA_SUBIDAS


def conectar():
    """Abre una conexión a la base de datos."""
    os.makedirs(CARPETA_DATOS, exist_ok=True)
    os.makedirs(CARPETA_SUBIDAS, exist_ok=True)
    conexion = sqlite3.connect(BASE_DE_DATOS)
    conexion.row_factory = sqlite3.Row
    return conexion


def inicializar_base_de_datos():
    """Crea las tablas si todavía no existen. Se llama al arrancar la app."""
    conexion = conectar()
    cursor = conexion.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS gastos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            finca_id INTEGER NOT NULL,
            fecha TEXT NOT NULL,
            numero_factura TEXT,
            produccion TEXT,
            categoria TEXT,
            descripcion TEXT,
            monto REAL NOT NULL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS ingresos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            finca_id INTEGER NOT NULL,
            fecha TEXT NOT NULL,
            numero_liquidacion TEXT,
            produccion TEXT,
            concepto TEXT,
            descripcion TEXT,
            monto REAL NOT NULL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS planilla (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            finca_id INTEGER NOT NULL,
            fecha TEXT NOT NULL,
            nombre_empleado TEXT NOT NULL,
            cargo TEXT,
            salario_bruto REAL NOT NULL,
            cargas_sociales REAL DEFAULT 0,
            otros_descuentos REAL DEFAULT 0,
            total_pagado REAL NOT NULL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS subidas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            finca_id INTEGER NOT NULL,
            nombre_archivo TEXT NOT NULL,
            fecha_subida TEXT NOT NULL,
            filas_gastos INTEGER DEFAULT 0,
            filas_ingresos INTEGER DEFAULT 0,
            filas_planilla INTEGER DEFAULT 0
        )
    """)

    # Migración: si la base de datos ya existía de una versión anterior sin la
    # columna "concepto" en ingresos, la agregamos sin borrar nada.
    columnas_ingresos = [fila[1] for fila in cursor.execute("PRAGMA table_info(ingresos)").fetchall()]
    if "concepto" not in columnas_ingresos:
        cursor.execute("ALTER TABLE ingresos ADD COLUMN concepto TEXT")

    conexion.commit()
    conexion.close()


def reemplazar_datos_finca(finca_id, gastos, ingresos, planilla, nombre_archivo):
    """
    Borra los datos anteriores de esa finca y guarda los nuevos.
    Así, cada vez que subes un Excel nuevo, el dashboard queda actualizado
    con la información más reciente (no se van acumulando duplicados).
    """
    conexion = conectar()
    cursor = conexion.cursor()

    cursor.execute("DELETE FROM gastos WHERE finca_id = ?", (finca_id,))
    cursor.execute("DELETE FROM ingresos WHERE finca_id = ?", (finca_id,))
    cursor.execute("DELETE FROM planilla WHERE finca_id = ?", (finca_id,))

    for g in gastos:
        cursor.execute("""
            INSERT INTO gastos (finca_id, fecha, numero_factura, produccion, categoria, descripcion, monto)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (finca_id, g["fecha"], g["numero_factura"], g["produccion"],
              g["categoria"], g["descripcion"], g["monto"]))

    for i in ingresos:
        cursor.execute("""
            INSERT INTO ingresos (finca_id, fecha, numero_liquidacion, produccion, concepto, descripcion, monto)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (finca_id, i["fecha"], i["numero_liquidacion"], i["produccion"], i["concepto"],
              i["descripcion"], i["monto"]))

    for p in planilla:
        cursor.execute("""
            INSERT INTO planilla (finca_id, fecha, nombre_empleado, cargo, salario_bruto, cargas_sociales, otros_descuentos, total_pagado)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (finca_id, p["fecha"], p["nombre_empleado"], p["cargo"], p["salario_bruto"],
              p["cargas_sociales"], p["otros_descuentos"], p["total_pagado"]))

    from datetime import datetime
    cursor.execute("""
        INSERT INTO subidas (finca_id, nombre_archivo, fecha_subida, filas_gastos, filas_ingresos, filas_planilla)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (finca_id, nombre_archivo, datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
          len(gastos), len(ingresos), len(planilla)))

    conexion.commit()
    conexion.close()


def obtener_gastos(finca_id):
    conexion = conectar()
    filas = conexion.execute(
        "SELECT * FROM gastos WHERE finca_id = ? ORDER BY fecha DESC", (finca_id,)
    ).fetchall()
    conexion.close()
    return [dict(f) for f in filas]


def obtener_ingresos(finca_id):
    conexion = conectar()
    filas = conexion.execute(
        "SELECT * FROM ingresos WHERE finca_id = ? ORDER BY fecha DESC", (finca_id,)
    ).fetchall()
    conexion.close()
    return [dict(f) for f in filas]


def obtener_planilla(finca_id):
    conexion = conectar()
    filas = conexion.execute(
        "SELECT * FROM planilla WHERE finca_id = ? ORDER BY fecha DESC", (finca_id,)
    ).fetchall()
    conexion.close()
    return [dict(f) for f in filas]


def obtener_ultima_subida(finca_id):
    conexion = conectar()
    fila = conexion.execute(
        "SELECT * FROM subidas WHERE finca_id = ? ORDER BY id DESC LIMIT 1", (finca_id,)
    ).fetchone()
    conexion.close()
    return dict(fila) if fila else None
