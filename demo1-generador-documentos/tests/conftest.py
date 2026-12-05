"""
conftest.py
-----------
Configuración compartida por todos los tests (pytest la carga sola).

Protección: los tests trabajan SOLO en carpetas temporales (tmp_path). Esta
revisión toma una "foto" de las carpetas reales del proyecto antes de correr
los tests y la compara al final: si algún test creó, borró o modificó un
archivo en ellas, la ejecución falla e indica cuál.
"""

import pytest

from generador.config import CARPETA_DEMO

CARPETAS_PROTEGIDAS = ["datos", "salida", "datos_ejemplo", "demo_escenario", "pruebas"]


def _foto():
    """{ruta relativa: (tamaño, fecha de modificación)} de todas las carpetas protegidas."""
    foto = {}
    for nombre in CARPETAS_PROTEGIDAS:
        carpeta = CARPETA_DEMO / nombre
        if carpeta.exists():
            for archivo in carpeta.rglob("*"):
                if archivo.is_file():
                    estado = archivo.stat()
                    foto[str(archivo.relative_to(CARPETA_DEMO))] = (estado.st_size,
                                                                     estado.st_mtime_ns)
    return foto


@pytest.fixture(scope="session", autouse=True)
def carpetas_reales_intactas():
    antes = _foto()
    yield
    despues = _foto()
    cambiados = sorted(set(antes.items()) ^ set(despues.items()))
    assert not cambiados, (
        "Un test escribió fuera de las carpetas temporales: "
        + ", ".join(sorted({ruta for ruta, _ in cambiados})))
