import os
from collections import defaultdict
from functools import wraps

from flask import (
    Flask, render_template, request, redirect, url_for,
    session, flash, send_file, abort
)

import config
import database
from excel_processor import procesar_archivo_excel, generar_plantilla, ErrorDeFormato

app = Flask(__name__)
app.secret_key = config.SECRET_KEY

database.inicializar_base_de_datos()


def finca_valida(finca_id):
    return finca_id in config.FINCAS


def requiere_acceso(vista):
    """Decorador: exige que ya se haya ingresado el código de acceso de esa finca."""
    @wraps(vista)
    def envoltura(finca_id, *args, **kwargs):
        if not finca_valida(finca_id):
            abort(404)
        if not session.get(f"acceso_finca_{finca_id}"):
            return redirect(url_for("login", finca_id=finca_id))
        return vista(finca_id, *args, **kwargs)
    return envoltura


@app.route("/")
def inicio():
    return render_template("inicio.html", fincas=config.FINCAS)


@app.route("/finca/<int:finca_id>/login", methods=["GET", "POST"])
def login(finca_id):
    if not finca_valida(finca_id):
        abort(404)

    if request.method == "POST":
        codigo_ingresado = request.form.get("codigo", "").strip()
        codigo_correcto = config.FINCAS[finca_id]["codigo_acceso"]
        if codigo_ingresado == codigo_correcto:
            session[f"acceso_finca_{finca_id}"] = True
            return redirect(url_for("dashboard", finca_id=finca_id))
        flash("Código de acceso incorrecto. Intenta de nuevo.", "error")

    return render_template("login.html", finca_id=finca_id, finca=config.FINCAS[finca_id])


@app.route("/finca/<int:finca_id>/salir")
def salir(finca_id):
    session.pop(f"acceso_finca_{finca_id}", None)
    return redirect(url_for("inicio"))


@app.route("/finca/<int:finca_id>/dashboard")
@requiere_acceso
def dashboard(finca_id):
    finca = config.FINCAS[finca_id]
    gastos = database.obtener_gastos(finca_id)
    ingresos = database.obtener_ingresos(finca_id)
    planilla = database.obtener_planilla(finca_id)
    ultima_subida = database.obtener_ultima_subida(finca_id)

    total_gastos = sum(g["monto"] for g in gastos)
    total_ingresos = sum(i["monto"] for i in ingresos)
    total_planilla = sum(p["total_pagado"] for p in planilla)
    utilidad = total_ingresos - total_gastos - total_planilla

    # Totales por mes para el gráfico de ingresos vs gastos
    por_mes = defaultdict(lambda: {"ingresos": 0.0, "gastos": 0.0, "planilla": 0.0, "cargas_sociales": 0.0})
    for i in ingresos:
        por_mes[i["fecha"][:7]]["ingresos"] += i["monto"]
    for g in gastos:
        por_mes[g["fecha"][:7]]["gastos"] += g["monto"]
    for p in planilla:
        por_mes[p["fecha"][:7]]["planilla"] += p["total_pagado"]
        por_mes[p["fecha"][:7]]["cargas_sociales"] += p["cargas_sociales"]
    meses_ordenados = sorted(por_mes.keys())

    # Totales por línea de producción
    por_produccion = defaultdict(lambda: {"ingresos": 0.0, "gastos": 0.0})
    for i in ingresos:
        clave = i["produccion"] or "Sin clasificar"
        por_produccion[clave]["ingresos"] += i["monto"]
    for g in gastos:
        clave = g["produccion"] or "General"
        por_produccion[clave]["gastos"] += g["monto"]

    datos_grafico_meses = {
        "etiquetas": meses_ordenados,
        "ingresos": [round(por_mes[m]["ingresos"], 2) for m in meses_ordenados],
        "gastos": [round(por_mes[m]["gastos"], 2) for m in meses_ordenados],
        "planilla": [round(por_mes[m]["planilla"], 2) for m in meses_ordenados],
    }
    datos_grafico_produccion = {
        "etiquetas": list(por_produccion.keys()),
        "ingresos": [round(v["ingresos"], 2) for v in por_produccion.values()],
        "gastos": [round(v["gastos"], 2) for v in por_produccion.values()],
    }

    # Gastos agrupados por categoría (combustible, concentrados, reparaciones, etc.)
    # para ver en qué se va más la plata y cuántas veces se repite cada categoría.
    por_categoria = defaultdict(lambda: {"monto": 0.0, "cantidad": 0})
    for g in gastos:
        clave = g["categoria"] or "Sin categoría"
        por_categoria[clave]["monto"] += g["monto"]
        por_categoria[clave]["cantidad"] += 1
    categorias_ordenadas = sorted(
        por_categoria.items(), key=lambda item: item[1]["monto"], reverse=True
    )
    datos_grafico_categorias = {
        "etiquetas": [c for c, _ in categorias_ordenadas],
        "montos": [round(v["monto"], 2) for _, v in categorias_ordenadas],
    }
    tabla_categorias = [
        {
            "categoria": c,
            "monto": v["monto"],
            "cantidad": v["cantidad"],
            "porcentaje": (v["monto"] / total_gastos * 100) if total_gastos else 0,
        }
        for c, v in categorias_ordenadas
    ]

    # Ranking de meses: para ver de un vistazo cuáles meses entró más dinero
    # y en cuáles se gastó más.
    ranking_meses = sorted(
        (
            {
                "mes": m,
                "ingresos": por_mes[m]["ingresos"],
                "gastos": por_mes[m]["gastos"],
                "planilla": por_mes[m]["planilla"],
                "utilidad": por_mes[m]["ingresos"] - por_mes[m]["gastos"] - por_mes[m]["planilla"],
            }
            for m in meses_ordenados
        ),
        key=lambda fila: fila["ingresos"],
        reverse=True,
    )
    mejor_mes = ranking_meses[0] if ranking_meses else None

    # Ingresos por concepto: venta de leche, venta de pollos, venta de pollinaza,
    # venta de novillos, venta de vacas de descarte, etc. — para ver de dónde
    # entra más plata, más allá de solo la línea de producción general.
    por_concepto = defaultdict(lambda: {"monto": 0.0, "cantidad": 0})
    for i in ingresos:
        clave = i["concepto"] or "Sin especificar"
        por_concepto[clave]["monto"] += i["monto"]
        por_concepto[clave]["cantidad"] += 1
    conceptos_ordenados = sorted(
        por_concepto.items(), key=lambda item: item[1]["monto"], reverse=True
    )
    datos_grafico_conceptos = {
        "etiquetas": [c for c, _ in conceptos_ordenados],
        "montos": [round(v["monto"], 2) for _, v in conceptos_ordenados],
    }
    tabla_conceptos = [
        {
            "concepto": c,
            "monto": v["monto"],
            "cantidad": v["cantidad"],
            "porcentaje": (v["monto"] / total_ingresos * 100) if total_ingresos else 0,
        }
        for c, v in conceptos_ordenados
    ]

    # Planilla y cargas sociales por mes (tabla) y por año (para ver el gasto
    # de planilla acumulado del año, no solo mes a mes).
    tabla_planilla_mensual = [
        {
            "mes": m,
            "planilla": por_mes[m]["planilla"],
            "cargas_sociales": por_mes[m]["cargas_sociales"],
        }
        for m in meses_ordenados
    ]
    por_anio = defaultdict(lambda: {"planilla": 0.0, "cargas_sociales": 0.0})
    for p in planilla:
        anio = p["fecha"][:4]
        por_anio[anio]["planilla"] += p["total_pagado"]
        por_anio[anio]["cargas_sociales"] += p["cargas_sociales"]
    tabla_planilla_anual = [
        {"anio": a, "planilla": v["planilla"], "cargas_sociales": v["cargas_sociales"]}
        for a, v in sorted(por_anio.items())
    ]
    total_cargas_sociales = sum(p["cargas_sociales"] for p in planilla)

    # Planilla por funcionario: cuánto se le ha pagado a cada quien en total.
    por_funcionario = defaultdict(lambda: {"cargo": "", "total": 0.0, "cargas_sociales": 0.0, "veces": 0})
    for p in planilla:
        clave = p["nombre_empleado"] or "Sin nombre"
        por_funcionario[clave]["cargo"] = p["cargo"]
        por_funcionario[clave]["total"] += p["total_pagado"]
        por_funcionario[clave]["cargas_sociales"] += p["cargas_sociales"]
        por_funcionario[clave]["veces"] += 1
    tabla_funcionarios = sorted(
        (
            {"nombre": n, "cargo": v["cargo"], "total": v["total"],
             "cargas_sociales": v["cargas_sociales"], "veces": v["veces"]}
            for n, v in por_funcionario.items()
        ),
        key=lambda fila: fila["total"], reverse=True,
    )

    return render_template(
        "dashboard.html",
        finca_id=finca_id,
        finca=finca,
        gastos=gastos[:15],
        ingresos=ingresos[:15],
        planilla=planilla,
        total_gastos=total_gastos,
        total_ingresos=total_ingresos,
        total_planilla=total_planilla,
        utilidad=utilidad,
        ultima_subida=ultima_subida,
        datos_grafico_meses=datos_grafico_meses,
        datos_grafico_produccion=datos_grafico_produccion,
        datos_grafico_categorias=datos_grafico_categorias,
        tabla_categorias=tabla_categorias,
        datos_grafico_conceptos=datos_grafico_conceptos,
        tabla_conceptos=tabla_conceptos,
        ranking_meses=ranking_meses,
        mejor_mes=mejor_mes,
        tabla_planilla_mensual=tabla_planilla_mensual,
        tabla_planilla_anual=tabla_planilla_anual,
        total_cargas_sociales=total_cargas_sociales,
        tabla_funcionarios=tabla_funcionarios,
        hay_datos=bool(gastos or ingresos or planilla),
    )


@app.route("/finca/<int:finca_id>/subir", methods=["GET", "POST"])
@requiere_acceso
def subir_excel(finca_id):
    finca = config.FINCAS[finca_id]

    if request.method == "POST":
        archivo = request.files.get("archivo_excel")
        if not archivo or archivo.filename == "":
            flash("Debes seleccionar un archivo Excel (.xlsx) primero.", "error")
            return redirect(url_for("subir_excel", finca_id=finca_id))

        if not archivo.filename.lower().endswith((".xlsx", ".xlsm")):
            flash("El archivo debe ser un Excel con extensión .xlsx", "error")
            return redirect(url_for("subir_excel", finca_id=finca_id))

        ruta_temporal = os.path.join(config.CARPETA_SUBIDAS, f"finca{finca_id}_{archivo.filename}")
        archivo.save(ruta_temporal)

        try:
            gastos, ingresos, planilla = procesar_archivo_excel(ruta_temporal)
        except ErrorDeFormato as error:
            flash(str(error), "error")
            return redirect(url_for("subir_excel", finca_id=finca_id))

        database.reemplazar_datos_finca(finca_id, gastos, ingresos, planilla, archivo.filename)
        flash(
            f"¡Listo! Se cargaron {len(gastos)} gastos, {len(ingresos)} ingresos "
            f"y {len(planilla)} registros de planilla. El dashboard ya está actualizado.",
            "exito"
        )
        return redirect(url_for("dashboard", finca_id=finca_id))

    return render_template("subir_excel.html", finca_id=finca_id, finca=finca)


@app.route("/finca/<int:finca_id>/plantilla")
@requiere_acceso
def descargar_plantilla(finca_id):
    finca = config.FINCAS[finca_id]
    ruta = os.path.join(config.CARPETA_SUBIDAS, f"plantilla_finca{finca_id}.xlsx")
    generar_plantilla(ruta, finca["producciones"], finca["num_funcionarios"])
    return send_file(ruta, as_attachment=True, download_name=f"plantilla_{finca['nombre']}.xlsx")


if __name__ == "__main__":
    # En tu computadora esto arranca el servidor de pruebas de Flask.
    # En producción (Render, etc.) se usa gunicorn en su lugar (ver Procfile).
    puerto = int(os.environ.get("PORT", 5000))
    modo_debug = os.environ.get("FLASK_DEBUG", "1") == "1"
    app.run(debug=modo_debug, host="0.0.0.0", port=puerto)
