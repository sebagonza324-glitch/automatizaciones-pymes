"""
Tests de la ventana (app.py): se abre el programa de verdad con una planilla
temporal y se cierra solo, sin que nadie tenga que hacer clic.

Si el equipo no tiene pantalla (por ejemplo, un servidor de CI), se omiten.
"""

import shutil
import sys
import tkinter as tk

import pytest
from openpyxl import load_workbook

import app
from generador.config import PLANILLA_EJEMPLO


@pytest.fixture
def sin_pantalla_se_omite():
    try:
        raiz = tk.Tk()
        raiz.destroy()
    except tk.TclError as e:
        if "display" not in str(e).lower():
            raise        # otro problema de Tcl/Tk: que el test falle, no que se omita
        pytest.skip("No hay pantalla para abrir ventanas")


@pytest.fixture
def planilla_con_precio_vacio(tmp_path):
    """Copia del ejemplo con el precio del cemento (CEM-25) vacío."""
    copia = tmp_path / "cotizaciones.xlsx"
    shutil.copy(PLANILLA_EJEMPLO, copia)
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", tmp_path / "assets")
    wb = load_workbook(copia)
    ws = wb["Inventario"]
    for fila in ws.iter_rows(min_row=2):
        if fila[0].value == "CEM-25":
            fila[3].value = None
    wb.save(copia)
    return copia


def abrir_programa(monkeypatch, ruta):
    """
    Ejecuta app.main() como si se escribiera 'python app.py ruta'. En vez de
    quedarse esperando clics, la ventana se dibuja y se cierra. Retorna la
    ventana y los mensajes de error que se hayan mostrado.
    """
    errores, abiertas = [], []
    monkeypatch.setattr(sys, "argv", ["app.py", str(ruta)])
    monkeypatch.setattr(app, "CARPETA_SALIDA", app.CARPETA_SALIDA)   # main() la cambia
    monkeypatch.setattr(app.messagebox, "showerror", lambda t, m, **k: errores.append(m))

    def mainloop(ventana):
        ventana.update()
        abiertas.append(ventana)
        ventana.destroy()

    monkeypatch.setattr(app.App, "mainloop", mainloop)
    app.main()
    return (abiertas[0] if abiertas else None), errores


def test_abrir_programa_con_precio_vacio_no_se_cae(sin_pantalla_se_omite, monkeypatch,
                                                    planilla_con_precio_vacio):
    ventana, errores = abrir_programa(monkeypatch, planilla_con_precio_vacio)
    assert errores == []
    assert ventana is not None
    opciones = ventana.cotizacion.opciones
    assert not any(o.startswith("CEM-25") for o in opciones)    # sin precio: no se ofrece
    assert len(opciones) == 29                                   # los otros 29 sí


def test_otra_planilla_usa_su_propia_carpeta_de_pdf(sin_pantalla_se_omite, monkeypatch,
                                                     planilla_con_precio_vacio):
    ventana, _ = abrir_programa(monkeypatch, planilla_con_precio_vacio)
    assert app.CARPETA_SALIDA == planilla_con_precio_vacio.parent / "salida"
    assert "[PRUEBA: cotizaciones.xlsx]" in ventana.etiqueta


def test_planilla_que_no_existe_muestra_error(sin_pantalla_se_omite, monkeypatch, tmp_path):
    ventana, errores = abrir_programa(monkeypatch, tmp_path / "no_existe.xlsx")
    assert ventana is None
    assert errores and "no_existe.xlsx" in errores[0]
