"""
escenario_demo.py
-----------------
Escenario de prueba de versiones y aceptaciones, paso a paso, con datos
100 % ficticios. Muestra cómo queda la hoja Registro después de cada paso.

    1. 05/12: se crea COT-015 v1 con cemento a $5.000, vigente 7 días.
    2. 08/12: el cemento sube a $5.400 y se crea COT-015 v2.
    3. 14/12: el cliente acepta la v1 (ya vencida y reemplazada)
              -> queda "Pendiente revisión Ventas" con una alerta.
    4. 14/12: el cliente acepta la v2 (vigente)
              -> queda "Aceptada" y se descuenta el stock.

Usa su PROPIA carpeta (demo_escenario/, fuera de salida/), así no toca la
planilla de trabajo ni los PDF reales. Las fechas son fijas para que el resultado sea siempre el mismo
(el paso 3 ocurre "después del vencimiento" sin esperar 7 días).

Uso (desde demo1-generador-documentos):
    python -m herramientas.escenario_demo
"""

import shutil
import sys
from datetime import date

from openpyxl import load_workbook

from generador.config import CARPETA_DEMO, PLANILLA_EJEMPLO
from generador.lectura import leer_planilla
from generador.operaciones import (crear_nueva_version, emitir_cotizacion,
                                   registrar_aceptacion)
from generador.plantilla import crear_planilla
from generador.registro import tabla_texto
from herramientas.crear_planilla_ejemplo import EMPRESA, INVENTARIO, _rut

CARPETA = CARPETA_DEMO / "demo_escenario"   # se crea de nuevo en cada ejecución
PLANILLA = CARPETA / "escenario_cotizaciones.xlsx"

N = 15                    # COT-015
CEMENTO = "CEM-25"
SACOS = 20
DIA_1 = date(2026, 12, 5)     # se emite la v1
DIA_2 = date(2026, 12, 8)     # sube el cemento, se emite la v2
DIA_3 = date(2026, 12, 14)    # el cliente responde (la v1 venció el 12/12)


def preparar():
    """Planilla nueva con la empresa y el inventario de ejemplo, cemento a $5.000."""
    if CARPETA.exists():
        shutil.rmtree(CARPETA)     # el escenario se puede repetir desde cero
    CARPETA.mkdir(parents=True)
    shutil.copytree(PLANILLA_EJEMPLO.parent / "assets", CARPETA / "assets")

    inventario = [dict(zip(("codigo", "descripcion", "unidad", "precio_unitario_iva", "stock"), p))
                  for p in INVENTARIO]
    for p in inventario:
        if p["codigo"] == CEMENTO:
            p["precio_unitario_iva"] = 5000
    crear_planilla(PLANILLA,
                   empresa=[dict(zip(("campo", "valor", "ayuda"), f)) for f in EMPRESA],
                   inventario=inventario, cotizaciones=[], detalle=[])


def cambiar_precio(codigo, precio):
    """Lo que haría el dueño en Excel: cambiar el precio en la hoja Inventario."""
    wb = load_workbook(PLANILLA)
    ws = wb["Inventario"]
    for fila in ws.iter_rows(min_row=2):
        if fila[0].value == codigo:
            fila[3].value = precio
    wb.save(PLANILLA)


def mostrar(titulo, registro, mensaje=""):
    print("\n" + "=" * 100)
    print(titulo)
    print("=" * 100)
    if mensaje:
        print(mensaje + "\n")
    print(tabla_texto(registro))


def stock_cemento():
    return leer_planilla(PLANILLA).inventario[CEMENTO]["stock"]


def main():
    sys.stdout.reconfigure(encoding="utf-8")   # tildes y emojis en la consola de Windows
    preparar()

    # --- Paso 1 -------------------------------------------------------
    v1 = emitir_cotizacion(PLANILLA, {
        "n_cotizacion": N, "version": 1, "fecha": DIA_1, "validez_dias": 7,
        "rut_cliente": _rut(76123456), "razon_social": "Constructora Los Robles SpA",
        "contacto": "Ana Pérez", "email": "ana@ejemplo.cl",
        "observaciones": "Despacho incluido en Santiago",
        "items": [{"codigo": CEMENTO, "cantidad": SACOS}],
    }, CARPETA, hoy=DIA_1)
    assert v1.ok, v1.errores
    mostrar(f"PASO 1 · {DIA_1:%d/%m/%Y} · Se crea COT-015 v1 con cemento a $5.000, vigente 7 días",
            v1.registro, f"PDF: {v1.ruta_pdf.name}")

    # --- Paso 2 -------------------------------------------------------
    cambiar_precio(CEMENTO, 5400)
    v2 = crear_nueva_version(PLANILLA, N, CARPETA, validez_dias=7, fecha=DIA_2, hoy=DIA_2)
    assert v2.ok, v2.errores
    mostrar(f"PASO 2 · {DIA_2:%d/%m/%Y} · El cemento sube a $5.400 y se crea COT-015 v2",
            v2.registro, f"PDF: {v2.ruta_pdf.name}\n"
                         f"El PDF de la v1 no se tocó: sigue con $5.000 y su total original.")

    # --- Paso 3 -------------------------------------------------------
    r3 = registrar_aceptacion(PLANILLA, N, 1, hoy=DIA_3)
    mostrar(f"PASO 3 · {DIA_3:%d/%m/%Y} · El cliente acepta la v1 (después de su vencimiento)",
            r3.registro, r3.mensaje + f"\nStock de cemento: {stock_cemento()} sacos (sin cambios)")

    # --- Paso 4 -------------------------------------------------------
    r4 = registrar_aceptacion(PLANILLA, N, 2, hoy=DIA_3)
    mostrar(f"PASO 4 · {DIA_3:%d/%m/%Y} · El cliente acepta la v2 (vigente)",
            r4.registro, r4.mensaje + f"\nStock de cemento: {stock_cemento()} sacos "
                                      f"(se descontaron {SACOS})")

    print(f"\nPlanilla y PDF del escenario en: {CARPETA}")


if __name__ == "__main__":
    main()
