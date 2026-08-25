"""
Configuración general de la aplicación.

AQUI puedes cambiar los códigos de acceso de cada finca.
Simplemente edita los valores de "codigo_acceso" más abajo y guarda el archivo.
"""

import os

# Llave secreta que usa Flask para proteger la sesión del navegador.
# Puedes dejarla así para trabajar en tu computadora. En producción (Render, etc.)
# es más seguro definirla como variable de entorno llamada SECRET_KEY, para no
# subirla al repositorio público de GitHub.
SECRET_KEY = os.environ.get("SECRET_KEY", "cambia-esta-clave-por-una-propia-bien-larga-2026")

# Carpeta donde se guarda la base de datos y los archivos Excel subidos.
CARPETA_DATOS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "datos")
CARPETA_SUBIDAS = os.path.join(CARPETA_DATOS, "subidas")
BASE_DE_DATOS = os.path.join(CARPETA_DATOS, "finca.db")

# ---------------------------------------------------------------------------
# DATOS DE CADA FINCA
# ---------------------------------------------------------------------------
# "codigo_acceso" es el código (contraseña) que se pedirá para entrar
# al dashboard de esa finca. Cámbialos por los que tú quieras usar.
# "producciones" es la lista de líneas de producción que maneja esa finca;
# estos nombres son los que aparecerán en los menús y en el Excel.
FINCAS = {
    1: {
        "nombre": "Finca 1",
        "codigo_acceso": os.environ.get("CODIGO_FINCA1", "FINCA1-2026"),
        "producciones": ["Leche", "Avícola", "Ganado de Engorde"],
        "num_funcionarios": 5,
    },
    2: {
        "nombre": "Finca 2",
        "codigo_acceso": os.environ.get("CODIGO_FINCA2", "FINCA2-2026"),
        "producciones": ["Avícola", "Ganado de Engorde"],
        "num_funcionarios": 3,
    },
}
