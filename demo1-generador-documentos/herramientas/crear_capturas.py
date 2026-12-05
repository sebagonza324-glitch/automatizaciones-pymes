"""
crear_capturas.py
-----------------
Vuelve a crear las capturas de pantalla de docs/ con la versión actual del
programa:

    docs/formulario.png          pestaña "Nueva cotización" con productos
    docs/procesar.png            pestaña "Procesar planilla" con errores y avisos
    docs/registro.png            pestaña "Registro y aceptaciones" con varios estados
    docs/ejemplo_cotizacion.png  un PDF con versión (COT-2001-v1)

Usa SOLO datos ficticios: la planilla de prueba de la distribuidora
(crear_planilla_prueba.py), creada desde cero en una carpeta temporal.
No toca datos/ (la planilla real), salida/ ni pruebas/.

Las fechas se calculan desde HOY, así los estados del Registro (Vigente,
Vencida, Reemplazada...) salen iguales cualquier día que se ejecute.

Uso (solo Windows, con la pantalla encendida: la ventana aparece unos
segundos y se fotografía):
    python -m herramientas.crear_capturas
"""

import ctypes
import os
import subprocess
import sys
import tempfile
import time
from datetime import date, timedelta
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image, ImageChops, ImageGrab

from generador.config import CARPETA_DEMO

CARPETA_DOCS = CARPETA_DEMO / "docs"
HOY = date.today()
# La planilla de prueba tiene sus fechas pensadas para el 05/12/2026: se
# corren para que "hoy" tenga el mismo significado cualquier día.
DIA_ORIGINAL = date(2026, 12, 5)


# ----------------------------------------------------------------------
# 1. Armar la planilla con varios estados (carpeta temporal)
# ----------------------------------------------------------------------
def crear_planilla(carpeta):
    """Planilla de la distribuidora en 'carpeta', con las fechas corridas a HOY."""
    from herramientas import crear_planilla_prueba as prueba
    prueba.CARPETA = carpeta
    prueba.PLANILLA = carpeta / "planilla_distribuidora.xlsx"
    prueba.main()

    desfase = HOY - DIA_ORIGINAL
    wb = load_workbook(prueba.PLANILLA)
    ws = wb["Cotizaciones"]
    col = next(c.column for c in ws[1] if c.value == "fecha")
    for fila in range(2, ws.max_row + 1):
        celda = ws.cell(row=fila, column=col)
        if celda.value:
            celda.value = celda.value + desfase
    wb.save(prueba.PLANILLA)
    return prueba.PLANILLA


def armar_escenario(ruta, salida):
    """
    Deja la planilla con un estado distinto en cada cotización:
        2001 Aceptada                     (ya venía aceptada)
        2002 v1 Pendiente revisión Ventas (el cliente aceptó la v1 reemplazada)
        2002 v2 Vigente
        2003 Aceptada – falta stock       (el azúcar tiene stock negativo)
        2004 Sin emitir                   (el aceite no tiene precio)
        2005 Rechazada
        2006 Vencida                      (emitida hace 15 días, vigencia 10)
        2007 v1 Reemplazada por v2, v2 Vigente
    Retorna (resultado del primer proceso, mensaje de la aceptación de la 2002 v1).
    """
    from generador.operaciones import crear_nueva_version, emitir_cotizacion, registrar_aceptacion
    from generador.proceso import procesar_planilla

    hace = lambda dias: HOY - timedelta(days=dias)
    emitir_cotizacion(ruta, {
        "n_cotizacion": 2006, "version": 1, "fecha": hace(15), "rut_cliente": "76.444.555-4",
        "razon_social": "Hostal Los Aromos Ltda.", "contacto": "Paula Soto",
        "email": "paula@aromos.example", "observaciones": "",
        "items": [{"codigo": "AGU-6", "cantidad": 8}, {"codigo": "TE-100", "cantidad": 4}],
    }, salida, hoy=hace(15))
    emitir_cotizacion(ruta, {
        "n_cotizacion": 2007, "version": 1, "fecha": hace(6), "rut_cliente": "76.222.333-3",
        "razon_social": "Restaurante El Fogón SpA", "contacto": "Carlos Díaz",
        "email": "carlos@elfogon.example", "observaciones": "",
        "items": [{"codigo": "HAR-1K", "cantidad": 30}, {"codigo": "SAL-1K", "cantidad": 10}],
    }, salida, hoy=hace(6))
    crear_nueva_version(ruta, 2007, salida,
                        items=[{"codigo": "HAR-1K", "cantidad": 40},
                               {"codigo": "SAL-1K", "cantidad": 10}],
                        fecha=hace(1), hoy=hace(1))

    primer_proceso = procesar_planilla(ruta, salida, hoy=HOY)
    registrar_aceptacion(ruta, 2003, 1, hoy=HOY)
    revision = registrar_aceptacion(ruta, 2002, 1, hoy=HOY)
    return primer_proceso, revision.mensaje


# ----------------------------------------------------------------------
# 2. Fotografiar la ventana
# ----------------------------------------------------------------------
def fotografiar(ventana, destino):
    """Guarda en 'destino' la imagen del interior de la ventana (sin la barra de título)."""
    ventana.attributes("-topmost", True)
    ventana.lift()
    ventana.update()
    time.sleep(0.6)            # que Windows termine de dibujar
    ventana.update()
    x, y = ventana.winfo_rootx(), ventana.winfo_rooty()
    imagen = ImageGrab.grab(bbox=(x, y, x + ventana.winfo_width(), y + ventana.winfo_height()),
                            all_screens=True)
    imagen.save(destino)
    print(f"Creado: {destino}")


def capturar_ventana(ruta, salida, primer_proceso, mensaje_revision):
    import app

    ctypes.windll.shcore.SetProcessDpiAwareness(1)   # igual que app.main(): texto nítido
    app.CARPETA_SALIDA = salida
    from generador.lectura import leer_planilla
    ventana = app.App(leer_planilla(ruta))
    ventana.geometry("1200x780+40+40")

    # --- Nueva cotización: cliente conocido y un producto con poco stock ---
    form = ventana.cotizacion
    form.var_rut.set("76.543.210-3")
    form._al_escribir_rut()
    form.var_obs.set("Despacho el lunes en la mañana")
    for codigo, cantidad in (("FID-400", 48), ("ARR-1K", 30), ("TE-100", 12), ("DET-3L", 48)):
        form.var_producto.set(codigo)
        form.var_cantidad.set(str(cantidad))
        form._agregar_producto()
    ventana.pestanas.select(form)
    fotografiar(ventana, CARPETA_DOCS / "formulario.png")

    # --- Procesar planilla: el resultado del primer proceso ---
    ventana.procesar.mostrar(primer_proceso)
    ventana.pestanas.select(ventana.procesar)
    fotografiar(ventana, CARPETA_DOCS / "procesar.png")

    # --- Registro: varios estados y la alerta de la aceptación en revisión ---
    registro = ventana.registro
    registro.actualizar()
    registro.var_numero.set("COT-2002")
    registro._actualizar_versiones()
    registro.var_version.set("v1")
    registro.lbl_resultado.config(text=mensaje_revision, fg=app.NARANJO)
    ventana.pestanas.select(registro)
    fotografiar(ventana, CARPETA_DOCS / "registro.png")

    ventana.destroy()


# ----------------------------------------------------------------------
# 3. PDF -> PNG con el lector de PDF que trae Windows (no hay que instalar nada)
# ----------------------------------------------------------------------
PDF_A_PNG = r"""
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$metodos = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
$operacion = $metodos | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
$accion = $metodos | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
function Esperar($op, [Type]$tipo) {
    $t = $operacion.MakeGenericMethod($tipo).Invoke($null, @($op)); $t.Wait(-1) | Out-Null; $t.Result }
[Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime] | Out-Null
[Windows.Data.Pdf.PdfDocument,Windows.Data.Pdf,ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.InMemoryRandomAccessStream,Windows.Storage.Streams,ContentType=WindowsRuntime] | Out-Null
$archivo = Esperar ([Windows.Storage.StorageFile]::GetFileFromPathAsync($env:PDF_ORIGEN)) ([Windows.Storage.StorageFile])
$doc = Esperar ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($archivo)) ([Windows.Data.Pdf.PdfDocument])
$opciones = New-Object Windows.Data.Pdf.PdfPageRenderOptions
$opciones.DestinationWidth = [uint32]$env:PDF_ANCHO
$flujo = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
$accion.Invoke($null, @($doc.GetPage(0).RenderToStreamAsync($flujo, $opciones))).Wait(-1) | Out-Null
$entrada = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($flujo.GetInputStreamAt(0))
$archivo_png = [System.IO.File]::Create($env:PNG_DESTINO); $entrada.CopyTo($archivo_png); $archivo_png.Close()
"""


def pdf_a_png(pdf, destino, ancho=1000):
    """Primera página del PDF como PNG, sin el espacio en blanco de abajo."""
    entorno = dict(os.environ, PDF_ORIGEN=str(pdf), PNG_DESTINO=str(destino),
                   PDF_ANCHO=str(ancho))
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", PDF_A_PNG],
                   env=entorno, check=True)
    imagen = Image.open(destino).convert("RGB")
    contenido = ImageChops.difference(imagen, Image.new("RGB", imagen.size, "white")).getbbox()
    if contenido:
        margen = 50
        imagen = imagen.crop((0, 0, imagen.width, min(imagen.height, contenido[3] + margen)))
    imagen.save(destino)
    print(f"Creado: {destino}")


# ----------------------------------------------------------------------
def main():
    if sys.platform != "win32":
        sys.exit("Este script usa herramientas de Windows (captura de pantalla y lector de PDF).")
    sys.stdout.reconfigure(encoding="utf-8")
    CARPETA_DOCS.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        # Subcarpeta "pruebas": es lo que muestra la pestaña Procesar ("pruebas\planilla...")
        carpeta = Path(tmp) / "pruebas"
        salida = carpeta / "salida"
        ruta = crear_planilla(carpeta)
        primer_proceso, mensaje_revision = armar_escenario(ruta, salida)
        capturar_ventana(ruta, salida, primer_proceso, mensaje_revision)
        pdf = next(salida.glob("cotizacion_COT-2001-v1_*.pdf"))
        pdf_a_png(pdf, CARPETA_DOCS / "ejemplo_cotizacion.png")


if __name__ == "__main__":
    main()
