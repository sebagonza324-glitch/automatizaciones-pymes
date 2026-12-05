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


# ----------------------------------------------------------------------
# Ventana "Registrar reposición"
# ----------------------------------------------------------------------
def abrir_reposicion(faltantes, escribir=None, registrar=True):
    """
    Abre la ventana de reposición, escribe 'escribir' ({codigo: texto}) y
    presiona Registrar (o Cancelar). Retorna (llegadas, textos de la ventana).
    """
    raiz = tk.Tk()
    raiz.withdraw()
    textos = []

    def actuar():
        ventana = next(w for w in raiz.winfo_children() if isinstance(w, app.VentanaReposicion))
        textos.extend(_textos(ventana))
        for codigo, texto in (escribir or {}).items():
            ventana.entradas[codigo].set(texto)
        if registrar:
            ventana._aceptar()
        else:
            ventana.destroy()

    raiz.after(50, actuar)
    llegadas = app.VentanaReposicion(raiz, "COT-1004 v1", faltantes).llegadas
    raiz.destroy()
    return llegadas, " ".join(textos)


def _textos(widget):
    """Todos los textos de las etiquetas de una ventana."""
    textos = []
    for hijo in widget.winfo_children():
        try:
            textos.append(str(hijo.cget("text")))
        except tk.TclError:
            pass
        textos += _textos(hijo)
    return textos


def test_ventana_reposicion_explica_poner_0_si_ya_se_sumo_en_excel(sin_pantalla_se_omite):
    llegadas, textos = abrir_reposicion({"ESM-01": (1, 0)})
    assert llegadas == {"ESM-01": 1}                     # por defecto propone lo que falta
    assert "falta 1 · stock 0" in textos
    assert "Si ya sumó estas unidades a mano en el Excel" in textos and "escriba 0" in textos
    assert "no las contará dos veces" in textos


def test_ventana_reposicion_lee_decimales_y_cero(sin_pantalla_se_omite):
    llegadas, _ = abrir_reposicion({"CAB-1": (2.5, 0), "ESM-01": (1, 0)},
                                   escribir={"CAB-1": "2,5", "ESM-01": "0"})
    assert llegadas == {"CAB-1": 2.5, "ESM-01": 0}
    assert abrir_reposicion({"ESM-01": (1, 0)}, registrar=False)[0] is None   # Cancelar
