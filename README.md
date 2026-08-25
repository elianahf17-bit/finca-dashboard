# Dashboard de Fincas Ganaderas

Aplicación web hecha con **Flask** (Python) que permite administrar por separado la
información financiera de dos subfincas ganaderas, cada una protegida con su propio
código de acceso.

## ¿Qué hace?

- **Finca 1**: producción de leche, avícola y ganado de engorde · planilla de 5 funcionarios.
- **Finca 2**: producción avícola y ganado de engorde · planilla de 3 funcionarios.
- Cada finca sube su propia información mediante un archivo **Excel** (gastos con fecha
  y número de factura, ingresos con fecha y número de liquidación, y planilla mensual).
- El dashboard (gráficos, totales, utilidad) se **actualiza automáticamente** cada vez
  que se sube un Excel nuevo.
- Cada finca requiere un **código de acceso** distinto para ver su información.

## Tecnologías

Python 3.11+, Flask, pandas, openpyxl, SQLite (base de datos incluida, sin instalar nada
aparte), y [uv](https://docs.astral.sh/uv/) como gestor de dependencias.

## Cómo ejecutarlo en tu computadora

```bash
uv sync
uv run python app.py
```

Luego abre **http://127.0.0.1:5000** en tu navegador.

Los códigos de acceso de ejemplo están en `config.py` (o se pueden definir con las
variables de entorno `CODIGO_FINCA1` y `CODIGO_FINCA2`).

## Estructura del proyecto

```
finca-dashboard/
├── app.py              → rutas de la aplicación
├── config.py             → nombres, producciones y códigos de acceso de cada finca
├── database.py            → acceso a la base de datos SQLite
├── excel_processor.py      → lectura y validación del Excel subido
├── templates/               → páginas HTML (Jinja2)
├── static/style.css          → estilos
├── Procfile                   → comando de arranque para producción (gunicorn)
└── pyproject.toml               → dependencias del proyecto
```

## Despliegue en producción (Render)

El proyecto incluye un `Procfile` listo para desplegarse en [Render](https://render.com)
u otro servicio compatible. Comando de build: `pip install uv && uv sync`.
Comando de arranque: `uv run gunicorn app:app --bind 0.0.0.0:$PORT`.

## Nota académica

Proyecto desarrollado como trabajo de programa de estudio para la administración
financiera de una finca ganadera dividida en dos subfincas.
