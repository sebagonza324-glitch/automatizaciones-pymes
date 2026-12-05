"""
Tests de operaciones.py y del flujo completo con Excel: emitir, crear una
versión nueva, registrar aceptaciones, hoja Registro, y planillas antiguas.
Todo sobre planillas temporales (nunca se toca la de ejemplo ni la de trabajo).
"""

import shutil
from datetime import date

import pytest
from openpyxl import load_workbook

from generador.config import PLANILLA_EJEMPLO
from generador.lectura import leer_planilla
from generador.operaciones import crear_nueva_version, emitir_cotizacion, registrar_aceptacion
from generador.plantilla import crear_planilla
from generador.proceso import ERROR, procesar_planilla
from herramientas.crear_planilla_ejemplo import EMPRESA, INVENTARIO

D5, D8, D10, D14 = date(2026, 12, 5), date(2026, 12, 8), date(2026, 12, 10), date(2026, 12, 14)


@pytest.fixture
def planilla(tmp_path):
    """Planilla vacía (sin cotizaciones) con el cemento a $5.000."""
    ruta = tmp_path / "cotizaciones.xlsx"
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", tmp_path / "assets")
    inventario = [dict(zip(("codigo", "descripcion", "unidad", "precio_unitario_iva", "stock"), p))
                  for p in INVENTARIO]
    for p in inventario:
        if p["codigo"] == "CEM-25":
            p["precio_unitario_iva"] = 5000
    crear_planilla(ruta, [dict(zip(("campo", "valor", "ayuda"), f)) for f in EMPRESA],
                   inventario, [], [])
    return ruta


def cambiar(ruta, hoja, columna_clave, valor_clave, columna, valor):
    """Cambia una celda buscando la fila por el valor de otra columna."""
    wb = load_workbook(ruta)
    ws = wb[hoja]
    cols = {c.value: c.column for c in ws[1]}
    for fila in range(2, ws.max_row + 1):
        if ws.cell(row=fila, column=cols[columna_clave]).value == valor_clave:
            ws.cell(row=fila, column=cols[columna], value=valor)
    wb.save(ruta)


def emitir_v1(planilla, salida, sacos=20):
    return emitir_cotizacion(planilla, {
        "n_cotizacion": 15, "version": 1, "fecha": D5, "validez_dias": 7,
        "rut_cliente": "76.123.456-0", "razon_social": "Constructora Los Robles SpA",
        "contacto": "", "email": "", "observaciones": "",
        "items": [{"codigo": "CEM-25", "cantidad": sacos}],
    }, salida, hoy=D5)


def registro_por_version(planilla):
    """{'v1': (estado, observaciones), ...} leído de la HOJA Registro del Excel."""
    ws = load_workbook(planilla)["Registro"]
    cols = {c.value: c.column - 1 for c in ws[1]}
    return {f[cols["version"]]: (f[cols["estado"]], f[cols["observaciones"]])
            for f in ws.iter_rows(min_row=2, values_only=True) if f[0]}


# --- Emitir y versionar ---

def test_emitir_congela_precio_vigencia_y_total(planilla, tmp_path):
    res = emitir_v1(planilla, tmp_path / "salida")
    assert res.ok and res.ruta_pdf.name == "cotizacion_COT-015-v1_Constructora_Los_Robles_SpA.pdf"
    c = leer_planilla(planilla).cotizaciones[0]
    assert (c["version"], c["validez_dias"], c["vence"], c["total"]) == (1, 7, date(2026, 12, 12),
                                                                         100000)
    assert c["items"][0]["precio_emitido"] == 5000
    assert registro_por_version(planilla) == {"v1": ("Vigente", "Vence en 7 días")}


def test_la_misma_version_no_se_emite_dos_veces(planilla, tmp_path):
    emitir_v1(planilla, tmp_path / "salida")
    pdf = tmp_path / "salida" / "cotizacion_COT-015-v1_Constructora_Los_Robles_SpA.pdf"
    antes = pdf.read_bytes()
    res = emitir_v1(planilla, tmp_path / "salida", sacos=99)
    assert not res.ok and "ya existe" in res.errores[0]
    assert pdf.read_bytes() == antes                          # el PDF original no se tocó
    assert len(leer_planilla(planilla).cotizaciones) == 1


def test_nueva_version_no_modifica_la_anterior(planilla, tmp_path):
    salida = tmp_path / "salida"
    emitir_v1(planilla, salida)
    pdf_v1 = salida / "cotizacion_COT-015-v1_Constructora_Los_Robles_SpA.pdf"
    antes = pdf_v1.read_bytes()

    cambiar(planilla, "Inventario", "codigo", "CEM-25", "precio_unitario_iva", 5400)
    res = crear_nueva_version(planilla, 15, salida, validez_dias=7, fecha=D8, hoy=D8)
    assert res.ok and res.codigo == "COT-015-v2"

    v1, v2 = leer_planilla(planilla).cotizaciones
    assert (v1["total"], v1["items"][0]["precio_emitido"]) == (100000, 5000)   # intacta
    assert (v2["total"], v2["items"][0]["precio_emitido"]) == (108000, 5400)
    assert pdf_v1.read_bytes() == antes
    assert registro_por_version(planilla)["v1"][0] == "Reemplazada por v2"


def test_nueva_version_con_otros_productos(planilla, tmp_path):
    emitir_v1(planilla, tmp_path / "salida")
    res = crear_nueva_version(planilla, 15, tmp_path / "salida", hoy=D8,
                              items=[{"codigo": "CEM-25", "cantidad": 10},
                                     {"codigo": "MAR-16", "cantidad": 1}])
    assert res.ok
    assert [i["codigo"] for i in leer_planilla(planilla).cotizaciones[1]["items"]] == \
        ["CEM-25", "MAR-16"]


def test_no_se_versiona_una_cotizacion_aceptada(planilla, tmp_path):
    emitir_v1(planilla, tmp_path / "salida")
    registrar_aceptacion(planilla, 15, 1, hoy=D5)
    res = crear_nueva_version(planilla, 15, tmp_path / "salida", hoy=D8)
    assert not res.ok and "ya fue aceptada" in res.errores[0]


# --- Escenario completo (el mismo de herramientas/escenario_demo.py) ---

def test_escenario_linkedin(planilla, tmp_path):
    salida = tmp_path / "salida"
    emitir_v1(planilla, salida)
    cambiar(planilla, "Inventario", "codigo", "CEM-25", "precio_unitario_iva", 5400)
    crear_nueva_version(planilla, 15, salida, validez_dias=7, fecha=D8, hoy=D8)

    r3 = registrar_aceptacion(planilla, 15, 1, hoy=D14)
    assert r3.decision.mensaje == ("⚠️ COT-015 v1 fue reemplazada por v2 y venció el "
                                   "12/12/2026. Revisar con Ventas.")
    assert registro_por_version(planilla)["v1"][0] == "Pendiente revisión Ventas"
    assert leer_planilla(planilla).inventario["CEM-25"]["stock"] == 120      # no se movió

    r4 = registrar_aceptacion(planilla, 15, 2, hoy=D14)
    assert r4.decision.mensaje == "✓ COT-015 v2 quedó Aceptada."
    registro = registro_por_version(planilla)
    assert registro["v2"] == ("Aceptada", "Aceptada por el cliente el 14/12/2026")
    assert registro["v1"][0] == "Reemplazada por v2"
    assert "Revisión resuelta: cliente aceptó v2" in registro["v1"][1]
    assert leer_planilla(planilla).inventario["CEM-25"]["stock"] == 100      # 120 - 20


def test_regla_de_la_ferreteria_en_hoja_empresa(planilla, tmp_path):
    salida = tmp_path / "salida"
    emitir_v1(planilla, salida)
    crear_nueva_version(planilla, 15, salida, validez_dias=7, fecha=D8, hoy=D8)
    cambiar(planilla, "Empresa", "campo", "aceptar_reemplazada_vigente", "valor", "sí")
    res = registrar_aceptacion(planilla, 15, 1, hoy=D10)       # reemplazada pero vigente
    assert res.decision.tipo == "aceptada"
    assert registro_por_version(planilla)["v1"][0] == "Aceptada"


def test_vencida_se_actualiza_sola_al_procesar(planilla, tmp_path):
    emitir_v1(planilla, tmp_path / "salida")
    procesar_planilla(planilla, tmp_path / "salida", hoy=D14)
    assert registro_por_version(planilla)["v1"] == ("Vencida", "Venció el 12/12/2026")


# --- Versiones escritas a mano en Excel ---

def test_procesar_congela_versiones_escritas_a_mano(tmp_path):
    copia = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, copia)
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", tmp_path / "assets")
    procesar_planilla(copia, tmp_path / "salida", hoy=date(2026, 11, 27))
    c = next(c for c in leer_planilla(copia).cotizaciones if c["n_cotizacion"] == 1002)
    assert c["vence"] == date(2026, 12, 6)         # 21/11 + 15 días (hoja Empresa)
    assert c["items"][0]["precio_emitido"] == 14990

    # Sube la pintura: la versión ya emitida conserva su precio y su total
    cambiar(copia, "Inventario", "codigo", "PIN-GL", "precio_unitario_iva", 19990)
    procesar_planilla(copia, tmp_path / "salida", hoy=date(2026, 11, 27))
    despues = next(c for c in leer_planilla(copia).cotizaciones if c["n_cotizacion"] == 1002)
    assert despues["total"] == c["total"]


def test_dos_versiones_aceptadas_a_mano_es_error(planilla, tmp_path):
    emitir_v1(planilla, tmp_path / "salida")
    crear_nueva_version(planilla, 15, tmp_path / "salida", hoy=D8)
    cambiar(planilla, "Cotizaciones", "n_cotizacion", 15, "estado", "aceptada")   # ambas filas
    res = procesar_planilla(planilla, tmp_path / "salida", hoy=D8)
    errores = [a for a in res.avisos if a.nivel == ERROR]
    assert {a.codigo for a in errores} == {"COT-015-v1", "COT-015-v2"}
    assert res.descontadas == []                                   # no se movió stock


def test_numero_y_version_repetidos_se_avisan(tmp_path):
    copia = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, copia)
    wb = load_workbook(copia)
    ws = wb["Cotizaciones"]
    ws.append([c.value for c in ws[3]])            # copia la fila de la 1002
    wb.save(copia)
    p = leer_planilla(copia)
    assert len([c for c in p.cotizaciones if c["n_cotizacion"] == 1002]) == 1
    assert any("COT-1002 v1 está repetida" in a for a in p.advertencias)


# --- Planillas antiguas ---

def test_planilla_antigua_se_actualiza_sin_perder_datos(tmp_path):
    """Una planilla de antes de las versiones: sin columnas nuevas ni hoja Registro."""
    antigua = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, antigua)
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", tmp_path / "assets")
    wb = load_workbook(antigua)
    del wb["Registro"]
    wb["Cotizaciones"].delete_cols(10, 5)
    wb["Detalle"].delete_cols(8, 2)
    ws = wb["Empresa"]
    ws.delete_rows(ws.max_row)                     # fila aceptar_reemplazada_vigente
    wb.save(antigua)

    original = antigua.read_bytes()

    res = procesar_planilla(antigua, tmp_path / "salida", hoy=date(2026, 11, 27))
    assert [c for c, _ in res.pdfs_nuevos] == ["COT-1001-v1", "COT-1002-v1", "COT-1004-v1"]
    wb = load_workbook(antigua)
    assert "Registro" in wb.sheetnames
    assert "version" in [c.value for c in wb["Cotizaciones"][1]]
    assert "precio_emitido" in [c.value for c in wb["Detalle"][1]]
    assert len(res.registro) == 7                  # las 7 cotizaciones del ejemplo, como v1

    # Antes de convertirla se guardó una copia EXACTA del original
    assert res.respaldo.parent == tmp_path / "respaldos"
    assert res.respaldo.read_bytes() == original


def test_respaldo_solo_la_primera_vez(tmp_path):
    """Una planilla ya convertida no genera más respaldos."""
    copia = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, copia)          # el ejemplo ya viene con versiones
    res = procesar_planilla(copia, tmp_path / "salida", hoy=date(2026, 11, 27))
    assert res.respaldo is None
    assert not (tmp_path / "respaldos").exists()


# --- El script del escenario ---

def test_script_del_escenario_usa_su_propia_carpeta(tmp_path, monkeypatch, capsys):
    """Se ejecuta el script completo, redirigido a una carpeta temporal."""
    from herramientas import escenario_demo
    monkeypatch.setattr(escenario_demo, "CARPETA", tmp_path / "demo_escenario")
    monkeypatch.setattr(escenario_demo, "PLANILLA",
                        tmp_path / "demo_escenario" / "escenario_cotizaciones.xlsx")
    escenario_demo.main()
    salida = capsys.readouterr().out
    assert "⚠️ COT-015 v1 fue reemplazada por v2 y venció el 12/12/2026" in salida
    assert "✓ COT-015 v2 quedó Aceptada." in salida
    assert sorted(p.name for p in (tmp_path / "demo_escenario").glob("*.pdf")) == [
        "cotizacion_COT-015-v1_Constructora_Los_Robles_SpA.pdf",
        "cotizacion_COT-015-v2_Constructora_Los_Robles_SpA.pdf"]


# ----------------------------------------------------------------------
# Respaldos en el mismo segundo
# ----------------------------------------------------------------------
def test_respaldos_en_el_mismo_segundo_no_se_reemplazan(tmp_path, monkeypatch):
    """
    Caso real: un respaldo manual y el automático (al agregar columnas nuevas)
    se hicieron en el mismo segundo y el segundo reemplazó al primero.
    """
    from datetime import datetime

    from generador import escritura

    class RelojDetenido(datetime):
        @classmethod
        def now(cls, tz=None):
            return datetime(2026, 12, 5, 16, 46, 49)

    monkeypatch.setattr(escritura, "datetime", RelojDetenido)
    planilla = tmp_path / "cotizaciones.xlsx"

    planilla.write_bytes(b"version 1")
    primero = escritura.crear_respaldo(planilla)
    planilla.write_bytes(b"version 2")
    segundo = escritura.crear_respaldo(planilla)
    tercero = escritura.crear_respaldo(planilla)

    assert primero.name == "cotizaciones_respaldo_2026-12-05_16-46-49.xlsx"
    assert segundo.name == "cotizaciones_respaldo_2026-12-05_16-46-49_2.xlsx"
    assert tercero.name == "cotizaciones_respaldo_2026-12-05_16-46-49_3.xlsx"
    assert primero.read_bytes() == b"version 1"        # el primero no se perdió
    assert segundo.read_bytes() == b"version 2"


def test_respaldo_manual_y_conversion_en_el_mismo_segundo(tmp_path, monkeypatch):
    """Lo que pasó con la planilla real: respaldo manual + procesar una planilla antigua."""
    from datetime import datetime

    from generador import escritura

    class RelojDetenido(datetime):
        @classmethod
        def now(cls, tz=None):
            return datetime(2026, 12, 5, 16, 46, 49)

    monkeypatch.setattr(escritura, "datetime", RelojDetenido)
    copia = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, copia)
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", tmp_path / "assets")
    wb = load_workbook(copia)                      # se vuelve "antigua": sin falta_stock
    ws = wb["Cotizaciones"]
    ws.delete_cols(next(c.column for c in ws[1] if c.value == "falta_stock"))
    wb.save(copia)

    manual = escritura.crear_respaldo(copia)
    res = procesar_planilla(copia, tmp_path / "salida", hoy=date(2026, 11, 27))
    assert res.respaldo != manual
    assert sorted(p.name for p in (tmp_path / "respaldos").iterdir()) == [
        "cotizaciones_respaldo_2026-12-05_16-46-49.xlsx",
        "cotizaciones_respaldo_2026-12-05_16-46-49_2.xlsx"]
