"""
Lee el archivo Excel que sube el usuario y lo convierte en listas de datos
listas para guardar en la base de datos.

El Excel debe tener 3 hojas llamadas exactamente: "Gastos", "Ingresos" y "Planilla".
Usa el botón "Descargar plantilla de Excel" en la aplicación para obtener
un archivo ya listo con las columnas correctas y un par de filas de ejemplo.
"""

import pandas as pd
import openpyxl


class ErrorDeFormato(Exception):
    """Se usa para mostrarle al usuario un mensaje claro si el Excel no tiene el formato esperado."""
    pass


COLUMNAS_GASTOS = ["Fecha", "Numero_Factura", "Produccion", "Categoria", "Descripcion", "Monto"]
COLUMNAS_INGRESOS = ["Fecha", "Numero_Liquidacion", "Produccion", "Concepto", "Descripcion", "Monto"]
COLUMNAS_PLANILLA = ["Fecha", "Nombre_Empleado", "Cargo", "Salario_Bruto", "Cargas_Sociales", "Otros_Descuentos"]


def _validar_columnas(df, columnas_esperadas, nombre_hoja):
    faltantes = [c for c in columnas_esperadas if c not in df.columns]
    if faltantes:
        raise ErrorDeFormato(
            f'A la hoja "{nombre_hoja}" le faltan estas columnas: {", ".join(faltantes)}. '
            f'Descarga la plantilla de Excel para ver el formato correcto.'
        )


def _texto(valor):
    if pd.isna(valor):
        return ""
    return str(valor).strip()


def _numero(valor, campo, fila_num, nombre_hoja):
    if pd.isna(valor) or valor == "":
        return 0.0
    try:
        return float(valor)
    except (ValueError, TypeError):
        raise ErrorDeFormato(
            f'En la hoja "{nombre_hoja}", fila {fila_num}, la columna "{campo}" '
            f'debe ser un número, pero tiene el valor "{valor}".'
        )


def _fecha(valor, fila_num, nombre_hoja):
    if pd.isna(valor):
        raise ErrorDeFormato(
            f'En la hoja "{nombre_hoja}", fila {fila_num}, falta la fecha.'
        )
    fecha_convertida = pd.to_datetime(valor, dayfirst=True, errors="coerce")
    if pd.isna(fecha_convertida):
        raise ErrorDeFormato(
            f'En la hoja "{nombre_hoja}", fila {fila_num}, la fecha "{valor}" no se pudo entender. '
            f'Usa el formato AAAA-MM-DD o selecciona una celda con formato de fecha en Excel.'
        )
    return fecha_convertida.strftime("%Y-%m-%d")


def procesar_archivo_excel(ruta_archivo):
    """
    Lee el Excel y devuelve (gastos, ingresos, planilla): tres listas de diccionarios.
    Lanza ErrorDeFormato con un mensaje claro si algo no cuadra.
    """
    try:
        libro = pd.ExcelFile(ruta_archivo, engine="openpyxl")
    except Exception as error:
        raise ErrorDeFormato(f"No se pudo abrir el archivo como Excel (.xlsx). Detalle: {error}")

    hojas_necesarias = ["Gastos", "Ingresos", "Planilla"]
    faltantes = [h for h in hojas_necesarias if h not in libro.sheet_names]
    if faltantes:
        raise ErrorDeFormato(
            f'Al archivo le faltan estas hojas: {", ".join(faltantes)}. '
            f'El archivo debe tener 3 hojas llamadas exactamente "Gastos", "Ingresos" y "Planilla".'
        )

    # ---------------- Gastos ----------------
    df_gastos = libro.parse("Gastos")
    _validar_columnas(df_gastos, COLUMNAS_GASTOS, "Gastos")
    gastos = []
    for indice, fila in df_gastos.iterrows():
        if fila.isna().all():
            continue
        num_fila = indice + 2  # +2 porque Excel empieza en 1 y la fila 1 es el encabezado
        gastos.append({
            "fecha": _fecha(fila["Fecha"], num_fila, "Gastos"),
            "numero_factura": _texto(fila["Numero_Factura"]),
            "produccion": _texto(fila["Produccion"]),
            "categoria": _texto(fila["Categoria"]),
            "descripcion": _texto(fila["Descripcion"]),
            "monto": _numero(fila["Monto"], "Monto", num_fila, "Gastos"),
        })

    # ---------------- Ingresos ----------------
    df_ingresos = libro.parse("Ingresos")
    _validar_columnas(df_ingresos, COLUMNAS_INGRESOS, "Ingresos")
    ingresos = []
    for indice, fila in df_ingresos.iterrows():
        if fila.isna().all():
            continue
        num_fila = indice + 2
        ingresos.append({
            "fecha": _fecha(fila["Fecha"], num_fila, "Ingresos"),
            "numero_liquidacion": _texto(fila["Numero_Liquidacion"]),
            "produccion": _texto(fila["Produccion"]),
            "concepto": _texto(fila["Concepto"]),
            "descripcion": _texto(fila["Descripcion"]),
            "monto": _numero(fila["Monto"], "Monto", num_fila, "Ingresos"),
        })

    # ---------------- Planilla ----------------
    df_planilla = libro.parse("Planilla")
    _validar_columnas(df_planilla, COLUMNAS_PLANILLA, "Planilla")
    planilla = []
    for indice, fila in df_planilla.iterrows():
        if fila.isna().all():
            continue
        num_fila = indice + 2
        salario_bruto = _numero(fila["Salario_Bruto"], "Salario_Bruto", num_fila, "Planilla")
        cargas_sociales = _numero(fila["Cargas_Sociales"], "Cargas_Sociales", num_fila, "Planilla")
        otros_descuentos = _numero(fila["Otros_Descuentos"], "Otros_Descuentos", num_fila, "Planilla")
        planilla.append({
            "fecha": _fecha(fila["Fecha"], num_fila, "Planilla"),
            "nombre_empleado": _texto(fila["Nombre_Empleado"]),
            "cargo": _texto(fila["Cargo"]),
            "salario_bruto": salario_bruto,
            "cargas_sociales": cargas_sociales,
            "otros_descuentos": otros_descuentos,
            "total_pagado": salario_bruto - cargas_sociales - otros_descuentos,
        })

    if not gastos and not ingresos and not planilla:
        raise ErrorDeFormato("El archivo no tiene ninguna fila de datos en las hojas Gastos, Ingresos o Planilla.")

    return gastos, ingresos, planilla


def generar_plantilla(ruta_destino, producciones, num_funcionarios):
    """Crea un archivo Excel de plantilla con las 3 hojas y filas de ejemplo."""
    libro = openpyxl.Workbook()

    hoja_gastos = libro.active
    hoja_gastos.title = "Gastos"
    hoja_gastos.append(COLUMNAS_GASTOS)
    hoja_gastos.append(["2026-01-15", "F-001", producciones[0], "Alimento", "Concentrado para animales", 150000])
    hoja_gastos.append(["2026-01-20", "F-002", "General", "Mantenimiento", "Reparación de cerca", 45000])

    hoja_ingresos = libro.create_sheet("Ingresos")
    hoja_ingresos.append(COLUMNAS_INGRESOS)
    hoja_ingresos.append(["2026-01-15", "LIQ-001", producciones[0], f"Venta de {producciones[0].lower()}", "Entrega de enero", 800000])
    if "Avícola" in producciones:
        hoja_ingresos.append(["2026-01-20", "LIQ-002", "Avícola", "Venta de pollos", "Venta de pollos de engorde", 650000])
        hoja_ingresos.append(["2026-01-22", "LIQ-003", "Avícola", "Venta de pollinaza", "Venta de pollinaza a otra finca", 60000])
        hoja_ingresos.append(["2026-01-25", "LIQ-004", "Avícola", "Venta de gallina de descarte", "Venta de gallinas ponedoras viejas", 40000])
    if "Ganado de Engorde" in producciones:
        hoja_ingresos.append(["2026-01-27", "LIQ-005", "Ganado de Engorde", "Venta de novillos", "Venta de 2 novillos gordos", 950000])
        hoja_ingresos.append(["2026-01-29", "LIQ-006", "Ganado de Engorde", "Venta de vacas de descarte", "Venta de 1 vaca de descarte", 350000])

    hoja_planilla = libro.create_sheet("Planilla")
    hoja_planilla.append(COLUMNAS_PLANILLA)
    for n in range(1, num_funcionarios + 1):
        hoja_planilla.append([
            "2026-01-31", f"Funcionario {n}", "Peón de finca", 350000, 45000, 0
        ])

    libro.save(ruta_destino)
