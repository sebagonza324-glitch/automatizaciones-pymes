"""
Tests del bug "PDF generado pero el Registro dice Sin emitir".

Qué pasaba: con la planilla abierta en Excel, "Procesar planilla" generaba
los PDF y DESPUÉS intentaba guardar la vigencia y los precios en el Excel.
Windows no lo dejaba guardar, así que el PDF existía pero la planilla no
tenía su fecha de vencimiento: el Registro seguía en "Sin emitir" y la
cotización no se podía aceptar.

Para simular "Excel abierto" se bloquea el archivo igual que lo hace Excel:
otros programas pueden LEERLO, pero no escribirlo. Solo funciona en Windows.
"""

import shutil
import sys
from datetime import date

import pytest
from openpyxl import load_workbook

from generador.config import PLANILLA_EJEMPLO
from generador.escritura import se_puede_escribir
from generador.inventario import completar_items
from generador.lectura import leer_planilla
from generador.operaciones import emitir_cotizacion, registrar_aceptacion
from generador.pdf import generar_pdf, nombre_archivo
from generador.proceso import ADVERTENCIA, ERROR, procesar_planilla
from generador.registro import calcular
from generador.versiones import SIN_CAMBIOS

HOY = date(2026, 11, 27)     # la 1002 es del 21/11: con 15 días vence el 06/12


# ----------------------------------------------------------------------
# Simular que Excel tiene la planilla abierta
# ----------------------------------------------------------------------
class ExcelAbierto:
    """
    Mientras está activo, el archivo queda abierto con permiso de "solo
    lectura compartida", como lo deja Excel: leer funciona, guardar da
    PermissionError.
    """

    def __init__(self, ruta):
        self.ruta = str(ruta)

    def __enter__(self):
        import ctypes
        from ctypes import wintypes
        self._k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        self._k32.CreateFileW.restype = wintypes.HANDLE
        generic_read, file_share_read, open_existing = 0x80000000, 0x1, 3
        self.handle = self._k32.CreateFileW(self.ruta, generic_read, file_share_read, None,
                                            open_existing, 0, None)
        assert self.handle != wintypes.HANDLE(-1).value, "no se pudo bloquear el archivo"
        return self

    def __exit__(self, *_):
        self._k32.CloseHandle(self.handle)


solo_windows = pytest.mark.skipif(sys.platform != "win32", reason="el bloqueo simula Windows")


@pytest.fixture
def planilla(tmp_path):
    copia = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, copia)
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", tmp_path / "assets")
    return copia


def registro_desde_excel(ruta, hoy=HOY):
    """El Registro como lo ve la pestaña al presionar Actualizar: leído del ARCHIVO."""
    return {f.numero: f for f in calcular(leer_planilla(ruta), hoy)}


# ----------------------------------------------------------------------
# El caso que pidió el usuario
# ----------------------------------------------------------------------
def test_procesar_pasa_de_sin_emitir_a_vigente_y_se_puede_aceptar(planilla, tmp_path):
    # Antes de procesar: la 1002 está escrita en el Excel pero no tiene PDF
    antes = registro_desde_excel(planilla)["COT-1002"]
    assert antes.estado == "Sin emitir" and antes.vence is None
    assert registrar_aceptacion(planilla, 1002, 1, hoy=HOY).decision.tipo == SIN_CAMBIOS

    res = procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    assert "COT-1002-v1" in [c for c, _ in res.pdfs_nuevos]

    # Leído de nuevo DESDE EL ARCHIVO (no del resultado en memoria)
    despues = registro_desde_excel(planilla)["COT-1002"]
    assert despues.estado == "Vigente"
    assert (despues.validez_dias, despues.vence) == (15, date(2026, 12, 6))

    r = registrar_aceptacion(planilla, 1002, 1, hoy=HOY)
    assert r.decision.mensaje == "✓ COT-1002 v1 quedó Aceptada."
    assert registro_desde_excel(planilla)["COT-1002"].estado == "Aceptada"


# ----------------------------------------------------------------------
# Excel abierto: aviso claro y nada a medias
# ----------------------------------------------------------------------
@solo_windows
def test_se_puede_escribir(planilla):
    assert se_puede_escribir(planilla)
    with ExcelAbierto(planilla):
        assert not se_puede_escribir(planilla)
        assert leer_planilla(planilla).cotizaciones      # leer sí se puede


@solo_windows
def test_excel_abierto_no_genera_pdf_y_lo_avisa(planilla, tmp_path):
    salida = tmp_path / "salida"
    original = planilla.read_bytes()
    with ExcelAbierto(planilla):
        res = procesar_planilla(planilla, salida, hoy=HOY)

    assert res.planilla_bloqueada
    assert res.avisos[0].nivel == ERROR and "abierta en Excel" in res.avisos[0].mensaje
    assert res.avisos[0].ayuda                                  # dice cómo resolverlo
    assert res.pdfs_nuevos == [] and list(salida.glob("*.pdf")) == []
    assert res.descontadas == []
    assert planilla.read_bytes() == original                    # no se tocó nada
    # Igual se revisaron los errores de las cotizaciones (sirven para ir corrigiendo)
    assert "COT-1003-v1" in res.cotizaciones_con_errores


@solo_windows
def test_al_cerrar_excel_y_procesar_queda_todo_al_dia(planilla, tmp_path):
    """El caso del bug: primero con Excel abierto, después cerrado."""
    salida = tmp_path / "salida"
    with ExcelAbierto(planilla):
        procesar_planilla(planilla, salida, hoy=HOY)
    res = procesar_planilla(planilla, salida, hoy=HOY)

    assert [c for c, _ in res.pdfs_nuevos] == ["COT-1001-v1", "COT-1002-v1", "COT-1004-v1"]
    registro = registro_desde_excel(planilla)
    assert [registro[n].estado for n in ("COT-1001", "COT-1002", "COT-1004")] == \
        ["Aceptada", "Vigente", "Vigente"]
    assert all(registro[n].vence for n in ("COT-1001", "COT-1002", "COT-1004"))


@solo_windows
def test_aceptacion_con_excel_abierto_no_dice_aceptada(planilla, tmp_path):
    procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    with ExcelAbierto(planilla):
        r = registrar_aceptacion(planilla, 1002, 1, hoy=HOY)
    assert r.decision.tipo == SIN_CAMBIOS                       # no "aceptada"
    assert "No se registró nada" in r.mensaje and "abierta en Excel" in r.mensaje
    assert registro_desde_excel(planilla)["COT-1002"].estado == "Vigente"


@solo_windows
def test_emitir_con_excel_abierto_no_crea_pdf(planilla, tmp_path):
    cot = {"n_cotizacion": 1008, "version": 1, "fecha": HOY, "rut_cliente": "76.123.456-0",
           "razon_social": "Cliente", "contacto": "", "email": "", "observaciones": "",
           "items": [{"codigo": "MAR-16", "cantidad": 1}]}
    with ExcelAbierto(planilla):
        res = emitir_cotizacion(planilla, cot, tmp_path / "salida", hoy=HOY)
    assert not res.ok and "abierta en Excel" in res.errores[0]
    assert not (tmp_path / "salida").exists() or not list((tmp_path / "salida").glob("*.pdf"))


# ----------------------------------------------------------------------
# Reparar planillas que quedaron así con la versión anterior del programa
# ----------------------------------------------------------------------
def test_pdf_que_ya_existia_sin_datos_se_repara_con_aviso(planilla, tmp_path):
    """Estado de la planilla real: el PDF de la 1002 existe, pero el Excel no tiene su vigencia."""
    salida = tmp_path / "salida"
    salida.mkdir()
    p = leer_planilla(planilla)
    cot = next(c for c in p.cotizaciones if c["n_cotizacion"] == 1002)
    generar_pdf(p.empresa, cot, completar_items(cot, p.inventario),
                salida / nombre_archivo(cot), p.ruta_logo())

    res = procesar_planilla(planilla, salida, hoy=HOY)
    assert "COT-1002-v1" in [c for c, _ in res.pdfs_existentes]      # no se sobrescribe
    avisos = [a for a in res.avisos if a.codigo == "COT-1002-v1" and a.nivel == ADVERTENCIA]
    assert any("ya existía" in a.mensaje for a in avisos)
    assert registro_desde_excel(planilla)["COT-1002"].estado == "Vigente"


def test_registro_en_la_hoja_coincide_con_lo_que_se_muestra(planilla, tmp_path):
    """Lo que muestra Procesar (en memoria) debe ser lo mismo que queda guardado."""
    res = procesar_planilla(planilla, tmp_path / "salida", hoy=HOY)
    en_memoria = [(f.numero, f.estado, f.vence) for f in res.registro]
    ws = load_workbook(planilla)["Registro"]
    cols = {c.value: c.column - 1 for c in ws[1]}
    en_hoja = [(f[cols["numero"]], f[cols["estado"]],
                f[cols["vence"]].date() if f[cols["vence"]] else None)
               for f in ws.iter_rows(min_row=2, values_only=True) if f[0]]
    assert en_hoja == en_memoria
    assert en_memoria == [(f.numero, f.estado, f.vence)
                          for f in registro_desde_excel(planilla).values()]
