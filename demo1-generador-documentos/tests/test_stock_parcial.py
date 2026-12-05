"""
Tests de "Aceptada – falta stock" y de la reposición.

Caso real: la COT-1004 pide 3 esmeriles (ESM-01) y hay 2. Antes no se
descontaba NADA de la cotización. Ahora:
    - se descuenta lo que hay (ESM-01 queda en 0) y los demás productos completos
    - falta_stock = "1 ESM-01" (columna nueva de Cotizaciones, no sale en el PDF)
    - el Registro la muestra como "Aceptada – falta stock", en naranjo
    - "Registrar reposición" suma lo que llegó y completa lo que faltaba

Las pruebas con archivos usan una COPIA de la planilla de ejemplo en una
carpeta temporal.
"""

import shutil
import sys
from datetime import date, timedelta

import pytest
from openpyxl import load_workbook

from generador.config import PLANILLA_EJEMPLO
from generador.escritura import cambiar_estados
from generador.inventario import (calcular_movimientos, calcular_reposicion, leer_faltantes,
                                  texto_faltantes)
from generador.lectura import leer_planilla
from generador.operaciones import (emitir_cotizacion, faltantes_de, registrar_aceptacion,
                                   registrar_reposicion)
from generador.plantilla import COLORES_ESTADO
from generador.proceso import procesar_planilla
from generador.registro import calcular
from generador.versiones import ACEPTADA, ACEPTADA_FALTA_STOCK

HOY = date(2026, 11, 27)


# ----------------------------------------------------------------------
# Lógica pura (sin archivos)
# ----------------------------------------------------------------------
def cot(n, items, estado="aceptada", aceptada_el=None, descontado=None, falta=""):
    return {"n_cotizacion": n, "version": 1, "estado": estado, "fecha_respuesta": aceptada_el,
            "stock_descontado": descontado, "falta_stock": falta,
            "items": [{"codigo": c, "cantidad": q} for c, q in items]}


def inv(**stock):
    return {codigo.replace("_", "-"): {"codigo": codigo.replace("_", "-"), "stock": s}
            for codigo, s in stock.items()}


def test_texto_faltantes_ida_y_vuelta():
    assert texto_faltantes({"ESM-01": 1, "PVC-110": 2}) == "1 ESM-01; 2 PVC-110"
    assert leer_faltantes("1 ESM-01; 2 PVC-110") == {"ESM-01": 1, "PVC-110": 2}
    assert texto_faltantes({"CAB-1": 2.5}) == "2,5 CAB-1"                     # coma decimal
    assert leer_faltantes(texto_faltantes({"CAB-1": 2.5})) == {"CAB-1": 2.5}   # metros
    assert texto_faltantes({}) == "" and leer_faltantes("") == {} and leer_faltantes(None) == {}


def test_se_reparte_por_fecha_de_aceptacion_no_por_numero():
    """La N° 9 se aceptó ANTES que la N° 2: se lleva el stock primero."""
    cots = [cot(2, [("ESM-01", 2)], aceptada_el=date(2026, 11, 26)),
            cot(9, [("ESM-01", 2)], aceptada_el=date(2026, 11, 25))]
    mov = calcular_movimientos(cots, inv(ESM_01=3), HOY)
    assert mov.faltas == {(9, 1): {}, (2, 1): {"ESM-01": 1}}


def test_misma_fecha_de_aceptacion_gana_el_numero_menor():
    mismo_dia = date(2026, 11, 26)
    cots = [cot(9, [("ESM-01", 2)], aceptada_el=mismo_dia),
            cot(2, [("ESM-01", 2)], aceptada_el=mismo_dia)]
    mov = calcular_movimientos(cots, inv(ESM_01=3), HOY)
    assert mov.faltas == {(2, 1): {}, (9, 1): {"ESM-01": 1}}


def test_devolucion_tras_descuento_parcial_devuelve_solo_lo_descontado():
    """Pidió 3, se descontaron 2 y faltaba 1: al rechazarla vuelven 2, no 3."""
    rechazada = cot(4, [("ESM-01", 3), ("PVC-110", 8)], estado="rechazada",
                    descontado=HOY, falta="1 ESM-01")
    mov = calcular_movimientos([rechazada], inv(ESM_01=0, PVC_110=12), HOY)
    assert mov.cambios_stock == {"ESM-01": 2, "PVC-110": 8}
    assert mov.marcas == {(4, 1): None} and mov.faltas == {(4, 1): {}}


def test_reposicion_completa_y_sobrante_queda_en_stock():
    esperando = cot(4, [("ESM-01", 3)], descontado=HOY, falta="1 ESM-01")
    mov = calcular_reposicion([esperando], inv(ESM_01=0), {"ESM-01": 5}, HOY)
    assert mov.cambios_stock == {"ESM-01": 4}          # +5 que llegaron, -1 que faltaba
    assert mov.faltas == {(4, 1): {}} and mov.completadas == [(4, 1)]


def test_reposicion_parcial_sigue_faltando():
    esperando = cot(4, [("ESM-01", 5)], descontado=HOY, falta="3 ESM-01")
    mov = calcular_reposicion([esperando], inv(ESM_01=0), {"ESM-01": 2}, HOY)
    assert mov.cambios_stock == {"ESM-01": 0}          # las 2 se fueron a la cotización
    assert mov.faltas == {(4, 1): {"ESM-01": 1}} and mov.completadas == []


def test_reposicion_con_0_usa_el_stock_ya_cargado_en_excel():
    """El dueño ya sumó las unidades a mano en el Inventario: con 0 no se cuentan dos veces."""
    esperando = cot(4, [("ESM-01", 3)], descontado=HOY, falta="1 ESM-01")
    mov = calcular_reposicion([esperando], inv(ESM_01=6), {"ESM-01": 0}, HOY)
    assert mov.cambios_stock == {"ESM-01": -1}          # 6 -> 5, no 6 + 0 + ...
    assert mov.completadas == [(4, 1)]


def test_reposicion_va_primero_a_la_aceptada_antes():
    antes = cot(8, [("ESM-01", 2)], aceptada_el=date(2026, 11, 20), descontado=HOY,
                falta="2 ESM-01")
    despues = cot(4, [("ESM-01", 1)], aceptada_el=date(2026, 11, 25), descontado=HOY,
                  falta="1 ESM-01")
    mov = calcular_reposicion([despues, antes], inv(ESM_01=0), {"ESM-01": 2}, HOY)
    assert mov.completadas == [(8, 1)] and (4, 1) not in mov.faltas


def test_reposicion_no_toca_otros_productos():
    esperando = cot(4, [("ESM-01", 3), ("PVC-110", 9)], descontado=HOY,
                    falta="1 ESM-01; 1 PVC-110")
    mov = calcular_reposicion([esperando], inv(ESM_01=0, PVC_110=50), {"ESM-01": 1}, HOY)
    assert "PVC-110" not in mov.cambios_stock
    assert mov.faltas == {(4, 1): {"PVC-110": 1}}


# ----------------------------------------------------------------------
# Con la planilla (copia temporal)
# ----------------------------------------------------------------------
@pytest.fixture
def planilla(tmp_path):
    """Copia de la planilla de ejemplo con todo ya procesado (la 1004 queda Vigente)."""
    copia = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, copia)
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", tmp_path / "assets")
    procesar_planilla(copia, tmp_path / "salida", hoy=HOY)
    return copia


def stock(ruta, codigo):
    return leer_planilla(ruta).inventario[codigo]["stock"]


def cotizacion(ruta, n):
    return next(c for c in leer_planilla(ruta).cotizaciones if c["n_cotizacion"] == n)


def fila_registro(ruta, numero):
    return next(f for f in calcular(leer_planilla(ruta), HOY) if f.numero == numero)


def test_aceptar_cot_1004_con_falta_de_stock(planilla):
    """El caso que reportó el usuario: 3 ESM-01 pedidos, 2 en stock."""
    antes = {c: stock(planilla, c) for c in ("PVC-110", "COD-110", "TEF-12", "LLA-PA", "ESM-01")}
    observaciones = cotizacion(planilla, 1004)["observaciones"]
    assert antes["ESM-01"] == 2

    r = registrar_aceptacion(planilla, 1004, 1, hoy=HOY)

    assert r.decision.mensaje == "✓ COT-1004 v1 quedó Aceptada."
    assert "Stock descontado, falta: 1 ESM-01" in r.mensaje
    # Los otros productos se descuentan completos; ESM-01 queda en 0
    pedidos = {"PVC-110": 8, "COD-110": 12, "TEF-12": 10, "LLA-PA": 3}
    for codigo, cantidad in pedidos.items():
        assert stock(planilla, codigo) == antes[codigo] - cantidad
    assert stock(planilla, "ESM-01") == 0

    c = cotizacion(planilla, 1004)
    assert c["estado"] == "aceptada" and c["stock_descontado"] == HOY
    assert c["falta_stock"] == "1 ESM-01"
    assert c["observaciones"] == observaciones            # lo que sale en el PDF no cambia

    f = fila_registro(planilla, "COT-1004")
    assert f.estado == ACEPTADA_FALTA_STOCK == "Aceptada – falta stock"
    assert f.observaciones.startswith("Falta stock: 1 ESM-01")


def test_color_naranjo_en_la_hoja_registro(planilla):
    registrar_aceptacion(planilla, 1004, 1, hoy=HOY)
    ws = load_workbook(planilla)["Registro"]
    cols = {c.value: c.column for c in ws[1]}
    fila = next(f for f in range(2, ws.max_row + 1)
                if ws.cell(row=f, column=cols["numero"]).value == "COT-1004")
    color = ws.cell(row=fila, column=cols["estado"]).fill.fgColor.rgb
    assert color.endswith(COLORES_ESTADO[ACEPTADA_FALTA_STOCK])
    assert COLORES_ESTADO[ACEPTADA_FALTA_STOCK] != COLORES_ESTADO[ACEPTADA]


def test_aceptar_con_stock_suficiente_sigue_igual(planilla):
    r = registrar_aceptacion(planilla, 1002, 1, hoy=HOY)
    assert "Stock descontado del Inventario." in r.mensaje and "falta" not in r.mensaje
    assert cotizacion(planilla, 1002)["falta_stock"] == ""
    assert fila_registro(planilla, "COT-1002").estado == ACEPTADA


def test_faltantes_de_para_la_ventana(planilla):
    registrar_aceptacion(planilla, 1004, 1, hoy=HOY)
    assert faltantes_de(planilla, 1004, 1) == {"ESM-01": (1, 0)}     # falta 1, stock 0
    assert faltantes_de(planilla, 1002, 1) == {}


def test_registrar_reposicion_completa(planilla):
    registrar_aceptacion(planilla, 1004, 1, hoy=HOY)
    r = registrar_reposicion(planilla, 1004, 1, {"ESM-01": 4}, hoy=HOY)
    assert r.ok and r.completadas == ["COT-1004-v1"]
    assert "Se sumaron al Inventario: 4 ESM-01" in r.mensaje and "quedó completa" in r.mensaje
    assert stock(planilla, "ESM-01") == 3                 # 0 + 4 que llegaron - 1 que faltaba
    assert cotizacion(planilla, 1004)["falta_stock"] == ""
    assert fila_registro(planilla, "COT-1004").estado == ACEPTADA


def test_registrar_reposicion_parcial(planilla):
    """Pide 3 ESM-01 más (en total 5) y hay 2: faltan 3. Llegan 2: sigue faltando 1."""
    cambiar_cantidad_esmeriles(planilla, 5)
    registrar_aceptacion(planilla, 1004, 1, hoy=HOY)
    assert cotizacion(planilla, 1004)["falta_stock"] == "3 ESM-01"
    r = registrar_reposicion(planilla, 1004, 1, {"ESM-01": 2}, hoy=HOY)
    assert r.ok and r.completadas == [] and "sigue con falta de stock: 1 ESM-01" in r.mensaje
    assert fila_registro(planilla, "COT-1004").estado == ACEPTADA_FALTA_STOCK
    assert stock(planilla, "ESM-01") == 0


def test_reposicion_con_0_cuando_ya_se_sumo_en_excel(planilla):
    registrar_aceptacion(planilla, 1004, 1, hoy=HOY)
    poner_stock(planilla, "ESM-01", 10)                   # el dueño sumó 10 a mano en Excel
    r = registrar_reposicion(planilla, 1004, 1, {"ESM-01": 0}, hoy=HOY)
    assert r.ok and "se usó el stock que ya había" in r.mensaje
    assert stock(planilla, "ESM-01") == 9                 # no 19: no se cuenta dos veces


def test_reposicion_beneficia_primero_a_la_aceptada_antes(planilla, tmp_path):
    """La COT-1008 (aceptada el 25/11) y la COT-1004 (el 27/11) esperan ESM-01."""
    nueva = {"n_cotizacion": 1008, "version": 1, "fecha": HOY, "rut_cliente": "76.123.456-0",
             "razon_social": "Otro cliente", "contacto": "", "email": "", "observaciones": "",
             "items": [{"codigo": "ESM-01", "cantidad": 2}]}
    assert emitir_cotizacion(planilla, nueva, tmp_path / "salida", hoy=HOY).ok
    registrar_aceptacion(planilla, 1008, 1, hoy=HOY - timedelta(days=2))   # se lleva las 2
    registrar_aceptacion(planilla, 1004, 1, hoy=HOY)                       # le faltan 3
    assert cotizacion(planilla, 1004)["falta_stock"] == "3 ESM-01"
    assert cotizacion(planilla, 1008)["falta_stock"] == ""

    # Se cambia a mano para simular que a la 1008 también le falta 1
    escribir_falta(planilla, 1008, "1 ESM-01")
    r = registrar_reposicion(planilla, 1004, 1, {"ESM-01": 2}, hoy=HOY)
    assert cotizacion(planilla, 1008)["falta_stock"] == ""           # primero la 1008
    assert cotizacion(planilla, 1004)["falta_stock"] == "2 ESM-01"   # recibe la otra unidad
    assert "COT-1008 v1 (completa)" in r.mensaje


def test_reposicion_rechaza_datos_que_no_corresponden(planilla):
    registrar_aceptacion(planilla, 1004, 1, hoy=HOY)
    assert not registrar_reposicion(planilla, 1004, 1, {"PVC-110": 3}, hoy=HOY).ok
    assert not registrar_reposicion(planilla, 1004, 1, {"ESM-01": -1}, hoy=HOY).ok
    assert not registrar_reposicion(planilla, 1002, 1, {"ESM-01": 1}, hoy=HOY).ok  # no espera
    assert stock(planilla, "ESM-01") == 0                                         # nada cambió


def test_rechazar_despues_devuelve_solo_lo_descontado(planilla, tmp_path):
    registrar_aceptacion(planilla, 1004, 1, hoy=HOY)
    cambiar_estados(planilla, {(1004, 1): "rechazada"})
    res = procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    assert res.devueltas == ["COT-1004-v1"]
    assert stock(planilla, "ESM-01") == 2                 # vuelven las 2 descontadas, no 3
    assert cotizacion(planilla, 1004)["falta_stock"] == ""


def test_procesar_tambien_descuenta_parcial_y_avisa(planilla, tmp_path):
    """Si la 1004 se marca 'aceptada' a mano en Excel, Procesar hace lo mismo y lo avisa."""
    cambiar_estados(planilla, {(1004, 1): "aceptada"})
    res = procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    assert "COT-1004-v1" in res.descontadas
    aviso = next(a for a in res.avisos if a.codigo == "COT-1004-v1" and "falta" in a.mensaje)
    assert aviso.nivel == "advertencia" and "1 ESM-01" in aviso.mensaje
    assert "Registrar reposición" in aviso.ayuda
    assert fila_registro(planilla, "COT-1004").estado == ACEPTADA_FALTA_STOCK
    # En ESTE proceso (no en el siguiente): lo que se muestra y lo que queda en la hoja
    en_pantalla = next(f for f in res.registro if f.numero == "COT-1004")
    assert en_pantalla.estado == ACEPTADA_FALTA_STOCK
    ws = load_workbook(planilla)["Registro"]
    cols = {c.value: c.column - 1 for c in ws[1]}
    en_hoja = next(f for f in ws.iter_rows(min_row=2, values_only=True)
                   if f[cols["numero"]] == "COT-1004")
    assert en_hoja[cols["estado"]] == ACEPTADA_FALTA_STOCK


def test_planilla_sin_columna_falta_stock_se_convierte_con_respaldo(tmp_path):
    copia = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, copia)
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", tmp_path / "assets")
    wb = load_workbook(copia)
    ws = wb["Cotizaciones"]
    col = next(c.column for c in ws[1] if c.value == "falta_stock")
    ws.delete_cols(col)
    wb.save(copia)
    assert leer_planilla(copia).cotizaciones[0]["falta_stock"] == ""   # se lee vacía

    res = procesar_planilla(copia, tmp_path / "salida", hoy=HOY)
    assert res.respaldo and res.respaldo.exists()
    assert "falta_stock" in [c.value for c in load_workbook(copia)["Cotizaciones"][1]]


@pytest.mark.skipif(sys.platform != "win32", reason="el bloqueo simula Windows")
def test_reposicion_con_excel_abierto_no_cambia_nada(planilla):
    from tests.test_excel_abierto import ExcelAbierto
    registrar_aceptacion(planilla, 1004, 1, hoy=HOY)
    with ExcelAbierto(planilla):
        r = registrar_reposicion(planilla, 1004, 1, {"ESM-01": 1}, hoy=HOY)
    assert not r.ok and "abierta en Excel" in r.mensaje
    assert stock(planilla, "ESM-01") == 0
    assert cotizacion(planilla, 1004)["falta_stock"] == "1 ESM-01"


# ----------------------------------------------------------------------
# Ayudantes para modificar la copia como lo haría alguien en Excel
# ----------------------------------------------------------------------
def _editar(ruta, hoja, buscar, columna, valor):
    """Cambia 'columna' en la primera fila de 'hoja' donde buscar(fila, cols) es True."""
    wb = load_workbook(ruta)
    ws = wb[hoja]
    cols = {c.value: c.column for c in ws[1]}
    for f in range(2, ws.max_row + 1):
        if buscar(ws, f, cols):
            ws.cell(row=f, column=cols[columna], value=valor)
            break
    wb.save(ruta)


def poner_stock(ruta, codigo, valor):
    _editar(ruta, "Inventario", lambda ws, f, c: ws.cell(row=f, column=c["codigo"]).value == codigo,
            "stock", valor)


def escribir_falta(ruta, n, texto):
    _editar(ruta, "Cotizaciones",
            lambda ws, f, c: ws.cell(row=f, column=c["n_cotizacion"]).value == n,
            "falta_stock", texto)


def cambiar_cantidad_esmeriles(ruta, cantidad):
    _editar(ruta, "Detalle",
            lambda ws, f, c: (ws.cell(row=f, column=c["n_cotizacion"]).value == 1004
                              and ws.cell(row=f, column=c["codigo"]).value == "ESM-01"),
            "cantidad", cantidad)
