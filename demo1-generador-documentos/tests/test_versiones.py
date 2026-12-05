"""
Tests de versiones.py: números, estados del Registro y reglas para aceptar
una versión. Todo con datos simples y fechas fijas (sin archivos).
"""

from datetime import date

import pytest

from generador.versiones import (ACEPTADA_OK, A_REVISION, SIN_CAMBIOS, calcular_registro,
                                 codigo_cotizacion, estado_registro, evaluar_aceptacion,
                                 interpretar_numero, interpretar_version, leer_si_no)

D5, D8, D12, D13, D14 = (date(2026, 12, d) for d in (5, 8, 12, 13, 14))


def cot(version, fecha, vence, estado="pendiente", n=15, respuesta=None):
    return {"n_cotizacion": n, "version": version, "fecha": fecha, "vence": vence,
            "estado": estado, "razon_social": "Cliente", "validez_dias": 7,
            "fecha_respuesta": respuesta}


def v1_v2(estado_v1="pendiente", estado_v2="pendiente"):
    """v1 del 05/12 (vence 12/12) y v2 del 08/12 (vence 15/12)."""
    return [cot(1, D5, D12, estado_v1), cot(2, D8, date(2026, 12, 15), estado_v2)]


# --- Números ---

@pytest.mark.parametrize("n, v, esperado", [(15, 1, "COT-015-v1"), (15, 2, "COT-015-v2"),
                                            (1001, 1, "COT-1001-v1")])
def test_codigo_cotizacion(n, v, esperado):
    assert codigo_cotizacion(n, v) == esperado


@pytest.mark.parametrize("texto, esperado", [
    ("COT-015", 15), ("15", 15), ("cot 15", 15), ("COT-015-v2", 15), (15, 15),
    ("", None), ("hola", None), ("COT-000", None),
])
def test_interpretar_numero(texto, esperado):
    assert interpretar_numero(texto) == esperado


@pytest.mark.parametrize("texto, esperado", [
    ("v2", 2), ("V2", 2), ("2", 2), (2.0, 2), ("COT-015-v3", 3),
    (None, None), ("", None), ("hola", 0), (0, 0), (1.5, 0),
])
def test_interpretar_version(texto, esperado):
    assert interpretar_version(texto) == esperado


@pytest.mark.parametrize("valor, esperado", [("sí", True), ("Si", True), ("TRUE", True),
                                             ("no", False), ("", False), (None, False)])
def test_leer_si_no(valor, esperado):
    assert leer_si_no(valor) is esperado


# --- Estados del Registro ---

def test_vigente_hasta_el_dia_de_vencimiento_inclusive():
    c = cot(1, D5, D12)
    assert estado_registro(c, [c], D12) == "Vigente"
    assert estado_registro(c, [c], D13) == "Vencida"     # se calcula sola con la fecha


def test_al_crear_v2_la_v1_queda_reemplazada():
    versiones = v1_v2()
    assert estado_registro(versiones[0], versiones, D8) == "Reemplazada por v2"
    assert estado_registro(versiones[1], versiones, D8) == "Vigente"


def test_reemplazada_apunta_a_la_version_siguiente():
    versiones = v1_v2() + [cot(3, D13, date(2026, 12, 20))]
    assert estado_registro(versiones[0], versiones, D13) == "Reemplazada por v2"
    assert estado_registro(versiones[1], versiones, D13) == "Reemplazada por v3"


def test_estados_guardados_mandan_sobre_los_calculados():
    versiones = v1_v2("revision_ventas", "aceptada")
    assert estado_registro(versiones[0], versiones, D14) == "Pendiente revisión Ventas"
    assert estado_registro(versiones[1], versiones, D14) == "Aceptada"


def test_registro_tiene_todas_las_columnas():
    versiones = v1_v2()
    filas = calcular_registro(versiones, {(15, 1): 100000, (15, 2): 108000}, D14)
    f1, f2 = filas
    assert (f1.numero, f1.version_texto, f1.total, f1.vence) == ("COT-015", "v1", 100000, D12)
    assert f1.estado == "Reemplazada por v2" and "Venció el 12/12/2026" in f1.observaciones
    assert f2.estado == "Vigente" and f2.observaciones == "Vence en 1 día"


# --- Aceptación ---

def test_aceptar_la_ultima_vigente():
    d = evaluar_aceptacion(v1_v2(), 15, 2, D14)
    assert d.tipo == ACEPTADA_OK and not d.es_alerta
    assert d.cambios == {(15, 2): "aceptada"}


def test_aceptar_reemplazada_y_vencida_va_a_revision_con_alerta():
    d = evaluar_aceptacion(v1_v2(), 15, 1, D14)
    assert d.tipo == A_REVISION and d.es_alerta
    assert d.cambios == {(15, 1): "revision_ventas"}
    assert d.mensaje == ("⚠️ COT-015 v1 fue reemplazada por v2 y venció el 12/12/2026. "
                         "Revisar con Ventas.")


def test_aceptar_la_ultima_pero_vencida_va_a_revision():
    c = cot(1, D5, D12)
    d = evaluar_aceptacion([c], 15, 1, D14)
    assert d.tipo == A_REVISION and "venció el 12/12/2026" in d.mensaje


@pytest.mark.parametrize("permitir, tipo", [(False, A_REVISION), (True, ACEPTADA_OK)])
def test_reemplazada_pero_vigente_depende_de_la_regla(permitir, tipo):
    """El 10/12 la v1 está reemplazada pero vigente: cada ferretería decide."""
    d = evaluar_aceptacion(v1_v2(), 15, 1, date(2026, 12, 10), aceptar_reemplazada_vigente=permitir)
    assert d.tipo == tipo


def test_solo_una_version_aceptada():
    d = evaluar_aceptacion(v1_v2(estado_v2="aceptada"), 15, 1, D8)
    assert d.tipo == SIN_CAMBIOS and d.cambios == {}
    assert "ya tiene aceptada la v2" in d.mensaje


def test_aceptar_resuelve_las_que_estaban_en_revision():
    d = evaluar_aceptacion(v1_v2(estado_v1="revision_ventas"), 15, 2, D14)
    assert d.cambios == {(15, 2): "aceptada", (15, 1): "pendiente"}


@pytest.mark.parametrize("n, v, texto", [(99, 1, "No existe"), (15, 7, "no tiene versión v7")])
def test_cotizacion_o_version_inexistente(n, v, texto):
    d = evaluar_aceptacion(v1_v2(), n, v, D8)
    assert d.tipo == SIN_CAMBIOS and texto in d.mensaje


def test_no_se_acepta_una_rechazada():
    d = evaluar_aceptacion([cot(1, D5, D12, "rechazada")], 15, 1, D8)
    assert d.tipo == SIN_CAMBIOS and "rechazada" in d.mensaje


def test_version_sin_pdf_no_figura_vigente_ni_se_acepta():
    """Una fila escrita en Excel con errores nunca se emitió: no tiene vencimiento."""
    c = cot(1, D5, None)
    assert estado_registro(c, [c], D8) == "Sin emitir"
    d = evaluar_aceptacion([c], 15, 1, D8)
    assert d.tipo == SIN_CAMBIOS and "no se ha emitido" in d.mensaje
