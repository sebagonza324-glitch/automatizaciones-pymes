"""
Tests de la revisión completa de la hoja Inventario: precio vacío, stock
negativo y código repetido. Cada problema debe avisarse con su celda exacta,
aunque ninguna cotización use ese producto.

Se trabaja sobre COPIAS temporales de la planilla de ejemplo.
"""

import shutil
from datetime import date

import pytest
from openpyxl import load_workbook

from generador.config import PLANILLA_EJEMPLO
from generador.inventario import calcular_movimientos
from generador.lectura import leer_planilla
from generador.proceso import ADVERTENCIA, ERROR, procesar_planilla
from generador.validaciones import validar_inventario

HOY = date(2026, 11, 27)


@pytest.fixture
def planilla(tmp_path):
    copia = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, copia)
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", tmp_path / "assets")
    return copia


def fila_de(ruta, codigo):
    """Fila de Excel donde está el código en la hoja Inventario."""
    ws = load_workbook(ruta)["Inventario"]
    return next(f for f in range(2, ws.max_row + 1) if ws.cell(row=f, column=1).value == codigo)


def cambiar_inventario(ruta, codigo, columna, valor):
    """columna: 'D' = precio_unitario_iva, 'E' = stock."""
    wb = load_workbook(ruta)
    wb["Inventario"][f"{columna}{fila_de(ruta, codigo)}"] = valor
    wb.save(ruta)


def advertencias_en(res, celda):
    return [a.mensaje for a in res.avisos if a.nivel == ADVERTENCIA and a.donde == celda]


# --- Sin archivos: validar_inventario() ---

def producto(codigo, precio, stock, fila):
    return {"codigo": codigo, "precio_unitario_iva": precio, "stock": stock, "fila": fila}


def test_inventario_correcto_no_tiene_advertencias():
    assert validar_inventario({"MAR-16": producto("MAR-16", 7990, 10, 2)}) == []


@pytest.mark.parametrize("precio, texto", [
    (None, "no tiene precio"), (float("nan"), "no tiene precio"),
    (0, "precio no válido (0)"), (-100, "precio no válido (-100)"),
    ("caro", "precio no válido (caro)"),
])
def test_precio_vacio_o_invalido(precio, texto):
    [p] = validar_inventario({"ACE-1L": producto("ACE-1L", precio, 10, 6)})
    assert texto in p and p.celda == "Inventario D6" and p.ayuda


def test_stock_cero_es_valido_y_negativo_no():
    assert validar_inventario({"A": producto("A", 990, 0, 2)}) == []
    [p] = validar_inventario({"A": producto("A", 990, -5, 5)})
    assert "stock negativo (-5)" in p and p.celda == "Inventario E5"


# --- (1) Precio vacío, con la planilla completa ---

def test_precio_vacio_se_avisa_con_su_celda(planilla, tmp_path):
    cambiar_inventario(planilla, "SIE-01", "D", None)      # ninguna cotización lo usa
    fila = fila_de(planilla, "SIE-01")
    res = procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    assert advertencias_en(res, f"Inventario D{fila}") == [
        "El producto SIE-01 no tiene precio: no se puede cotizar"]


def test_precio_vacio_en_producto_cotizado_es_error_de_esa_cotizacion(planilla, tmp_path):
    cambiar_inventario(planilla, "PIN-GL", "D", None)      # lo usa la cotización 1002
    res = procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    assert "COT-1002-v1" in res.cotizaciones_con_errores
    assert "COT-1002-v1" not in [c for c, _ in res.pdfs_nuevos]
    assert "COT-1001-v1" in [c for c, _ in res.pdfs_nuevos]   # las demás se generan igual


# --- (2) Stock negativo ---

def test_stock_negativo_se_avisa_con_su_celda(planilla, tmp_path):
    cambiar_inventario(planilla, "NIV-60", "E", -3)
    fila = fila_de(planilla, "NIV-60")
    res = procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    assert advertencias_en(res, f"Inventario E{fila}") == [
        "El producto NIV-60 tiene stock negativo (-3)"]


def test_stock_negativo_no_empeora(planilla, tmp_path):
    """
    La 1001 (aceptada) pide 40 sacos de cemento y el stock es -5: se cuenta
    como 0, así que no se descuenta cemento (no queda más negativo) y faltan
    los 40. Los demás productos de la 1001 sí se descuentan.
    """
    cambiar_inventario(planilla, "CEM-25", "E", -5)
    res = procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    assert res.descontadas == ["COT-1001-v1"]
    assert any(a.nivel == ADVERTENCIA and a.codigo == "COT-1001-v1" and "40 CEM-25" in a.mensaje
               for a in res.avisos)
    p = leer_planilla(planilla)
    assert p.inventario["CEM-25"]["stock"] == -5          # no empeora
    assert next(c for c in p.cotizaciones if c["n_cotizacion"] == 1001)["falta_stock"] == "40 CEM-25"


def test_stock_negativo_en_calcular_movimientos():
    inventario = {"A": {"codigo": "A", "stock": -2}}
    cot = {"n_cotizacion": 1, "estado": "aceptada", "items": [{"codigo": "A", "cantidad": 1}]}
    mov = calcular_movimientos([cot], inventario, HOY)
    assert mov.cambios_stock == {}                        # nada que descontar
    assert mov.faltas == {(1, 1): {"A": 1}}


# --- (3) Código repetido ---

def agregar_repetido(ruta, codigo, precio):
    """Agrega al final del Inventario otra fila con un código que ya existe."""
    wb = load_workbook(ruta)
    ws = wb["Inventario"]
    ws.append([codigo, "Fila repetida a propósito", "unidad", precio, 1])
    wb.save(ruta)
    return ws.max_row


def test_codigo_repetido_se_avisa_con_su_celda(planilla, tmp_path):
    fila = agregar_repetido(planilla, "MAR-16", 1)
    res = procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    assert advertencias_en(res, f"Inventario A{fila}") == [
        "El código MAR-16 está repetido; se usa la primera aparición"]


def test_codigo_repetido_usa_la_primera_fila(planilla):
    agregar_repetido(planilla, "CEM-25", 1)
    p = leer_planilla(planilla)
    assert p.inventario["CEM-25"]["precio_unitario_iva"] == 5490     # el de la primera fila
    assert len(p.inventario) == 30                                   # no se duplica


def test_planilla_de_ejemplo_no_tiene_problemas_de_inventario(planilla):
    assert validar_inventario(leer_planilla(planilla).inventario) == []
