"""
escritura.py
------------
Cambios que el programa hace en la planilla Excel:
    - guardar_cotizacion(): agrega una cotización (o una versión nueva) ya
      emitida, con sus precios congelados (la usan el formulario y
      operaciones.py)
    - registrar_emisiones(): congela precio, vigencia y total de versiones
      escritas a mano en Excel, la primera vez que se genera su PDF
    - cambiar_estados(): cambia el estado de versiones (aceptación)
    - aplicar_movimientos(): actualiza el stock del Inventario y las columnas
      stock_descontado y falta_stock de Cotizaciones
    - asegurar_estructura(): agrega columnas/hojas nuevas a planillas antiguas,
      guardando antes una copia de respaldo (carpeta respaldos/)

Se usa openpyxl directamente (y no pandas) porque así se conserva el formato
de la planilla: colores, anchos, formatos de fecha y pesos, fórmulas y listas
desplegables. Las columnas se buscan por su NOMBRE en el encabezado, no por
su posición.

Si el Excel está abierto, Windows no deja guardar y se lanza PermissionError:
quien llama debe avisarle al usuario que lo cierre.
"""

import shutil
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from .inventario import texto_faltantes
from .plantilla import (FMT_FECHA, FMT_PESOS, actualizar_estructura, aplicar_validaciones,
                        escribir_formulas_detalle)
from .versiones import interpretar_version

COLUMNAS_FECHA = {"fecha", "vence", "fecha_respuesta", "stock_descontado"}


def _columnas(ws):
    """{nombre_columna: número_de_columna} según el encabezado (fila 1)."""
    return {c.value: c.column for c in ws[1] if c.value}


def _primera_fila_vacia(ws, columnas):
    """
    Primera fila (desde la 2) donde TODAS las 'columnas' están vacías.
    No se usa ws.append() porque Detalle tiene cientos de filas pre-cargadas
    con fórmulas: append escribiría después de todas ellas.
    """
    fila = 2
    while any(ws.cell(row=fila, column=c).value not in (None, "") for c in columnas):
        fila += 1
    return fila


def _filas_por_clave(ws, cols):
    """
    {(n_cotizacion, version): fila} de la hoja Cotizaciones.
    Versión vacía = 1 (igual que lectura.py). Si hay repetidas, gana la primera.
    """
    filas = {}
    for fila in range(2, ws.max_row + 1):
        n = ws.cell(row=fila, column=cols["n_cotizacion"]).value
        if not isinstance(n, (int, float)):
            continue
        v = interpretar_version(ws.cell(row=fila, column=cols["version"]).value) or 1
        filas.setdefault((int(n), v), fila)
    return filas


def se_puede_escribir(ruta):
    """
    True si el programa puede guardar la planilla. False si está abierta en
    Excel (Excel la bloquea para escritura mientras la tiene abierta).

    Se abre el archivo en modo lectura-escritura SIN cambiar nada y se cierra
    de inmediato: es la misma comprobación que haría Windows al guardar.
    """
    try:
        with open(ruta, "r+b"):
            return True
    except PermissionError:
        return False


def crear_respaldo(ruta):
    """
    Copia la planilla tal como está en el disco a una carpeta 'respaldos'
    junto a ella, con la fecha y hora en el nombre:
        datos/respaldos/cotizaciones_respaldo_2026-12-05_15-30-12.xlsx
    Si ya existe uno con ese nombre (dos respaldos en el mismo segundo), se
    agrega un número: ..._15-30-12_2.xlsx, _3... Un respaldo nunca reemplaza
    a otro.
    Retorna la ruta de la copia.
    """
    ruta = Path(ruta)
    carpeta = ruta.parent / "respaldos"
    carpeta.mkdir(exist_ok=True)
    base = f"{ruta.stem}_respaldo_{datetime.now():%Y-%m-%d_%H-%M-%S}"
    destino = carpeta / f"{base}{ruta.suffix}"
    numero = 2
    while destino.exists():
        destino = carpeta / f"{base}_{numero}{ruta.suffix}"
        numero += 1
    shutil.copy2(ruta, destino)
    return destino


def abrir_planilla(ruta):
    """
    Abre la planilla para escribir en ella. Si es ANTIGUA (sin versiones ni
    hoja Registro), le agrega lo que falta, pero ANTES guarda una copia de
    respaldo del archivo original: si algo sale mal, el dueño no pierde nada.
    Retorna (wb, ruta_respaldo o None).

    Todas las funciones que guardan la planilla pasan por aquí, así que la
    conversión (y su respaldo) ocurre una sola vez, la primera.
    """
    wb = load_workbook(ruta)
    if actualizar_estructura(wb):
        return wb, crear_respaldo(ruta)
    return wb, None


def _abrir(ruta):
    """abrir_planilla() sin el respaldo, para las funciones de este módulo."""
    return abrir_planilla(ruta)[0]


def asegurar_estructura(ruta):
    """
    Agrega a la planilla las columnas y hojas nuevas si le faltan (con
    respaldo previo). Solo guarda si cambió algo.
    Retorna la ruta del respaldo si la convirtió, o None si ya estaba al día.
    """
    wb, respaldo = abrir_planilla(ruta)
    if respaldo:
        wb.save(ruta)
    return respaldo


def siguiente_numero(ruta):
    """Número para la próxima cotización: el mayor existente + 1."""
    wb = load_workbook(ruta, read_only=True)
    try:
        ws = wb["Cotizaciones"]
        encabezado = [c.value for c in next(ws.iter_rows(max_row=1))]
        col = encabezado.index("n_cotizacion")
        numeros = [
            fila[col] for fila in ws.iter_rows(min_row=2, values_only=True)
            if fila and isinstance(fila[col], (int, float))
        ]
    finally:
        wb.close()
    return int(max(numeros)) + 1 if numeros else 1


def guardar_cotizacion(ruta, cotizacion):
    """
    Agrega la cotización (una fila de Cotizaciones) y sus productos a Detalle.

    En Detalle se escribe código, cantidad, versión y precio_emitido (el
    precio con que se generó el PDF). Las fórmulas de Detalle muestran la
    descripción y el precio ACTUAL en Excel, pero el programa usa el emitido.
    """
    wb = _abrir(ruta)

    ws = wb["Cotizaciones"]
    cols = _columnas(ws)
    fila = _primera_fila_vacia(ws, [cols["n_cotizacion"]])
    for nombre, col in cols.items():
        if nombre in cotizacion and nombre != "items":
            celda = ws.cell(row=fila, column=col, value=cotizacion[nombre])
            if nombre in COLUMNAS_FECHA:
                celda.number_format = FMT_FECHA
            elif nombre == "total":
                celda.number_format = FMT_PESOS

    ws = wb["Detalle"]
    cols = _columnas(ws)
    usadas = [cols["n_cotizacion"], cols["codigo"], cols["cantidad"]]
    for item in cotizacion["items"]:
        fila = _primera_fila_vacia(ws, usadas)
        ws.cell(row=fila, column=cols["n_cotizacion"], value=cotizacion["n_cotizacion"])
        ws.cell(row=fila, column=cols["codigo"], value=item["codigo"])
        ws.cell(row=fila, column=cols["cantidad"], value=item["cantidad"])
        ws.cell(row=fila, column=cols["version"], value=cotizacion.get("version") or 1)
        if item.get("precio_emitido") is not None:
            celda = ws.cell(row=fila, column=cols["precio_emitido"], value=item["precio_emitido"])
            celda.number_format = FMT_PESOS
        escribir_formulas_detalle(ws, fila)   # por si la fila está más allá de las pre-cargadas

    aplicar_validaciones(wb)
    wb.save(ruta)


def registrar_emisiones(ruta, emisiones):
    """
    Congela versiones escritas a mano en Excel (al generar su primer PDF).

    emisiones: lista de dicts
        {"clave": (n, version), "validez_dias": 15, "vence": date, "total": 123456,
         "precios": {fila_detalle: precio}}
    """
    if not emisiones:
        return
    wb = _abrir(ruta)

    ws = wb["Cotizaciones"]
    cols = _columnas(ws)
    filas = _filas_por_clave(ws, cols)
    for e in emisiones:
        fila = filas.get(e["clave"])
        if fila is None:
            continue
        ws.cell(row=fila, column=cols["validez_dias"], value=e["validez_dias"])
        ws.cell(row=fila, column=cols["vence"], value=e["vence"]).number_format = FMT_FECHA
        ws.cell(row=fila, column=cols["total"], value=e["total"]).number_format = FMT_PESOS

    ws = wb["Detalle"]
    cols = _columnas(ws)
    for e in emisiones:
        for fila, precio in e["precios"].items():
            celda = ws.cell(row=fila, column=cols["precio_emitido"], value=precio)
            celda.number_format = FMT_PESOS

    aplicar_validaciones(wb)
    wb.save(ruta)


def cambiar_estados(ruta, cambios, fecha_respuesta=None):
    """
    Cambia la columna estado de varias versiones de una sola vez.

    cambios:         {(n, version): "aceptada" | "revision_ventas" | "pendiente" ...}
    fecha_respuesta: {(n, version): date}, cuándo respondió el cliente
    """
    wb = _abrir(ruta)
    ws = wb["Cotizaciones"]
    cols = _columnas(ws)
    filas = _filas_por_clave(ws, cols)
    for clave, estado in cambios.items():
        if clave in filas:
            ws.cell(row=filas[clave], column=cols["estado"], value=estado)
    for clave, fecha in (fecha_respuesta or {}).items():
        if clave in filas:
            celda = ws.cell(row=filas[clave], column=cols["fecha_respuesta"], value=fecha)
            celda.number_format = FMT_FECHA
    aplicar_validaciones(wb)
    wb.save(ruta)


def aplicar_movimientos(ruta, movimientos):
    """
    Aplica un objeto Movimientos (ver inventario.py):
        - suma/resta en la columna stock de Inventario
        - anota o borra la fecha en stock_descontado de Cotizaciones
        - anota lo que falta en falta_stock ("1 ESM-01"), o lo borra
    Todo se guarda de una sola vez: o se aplica todo o nada.
    """
    if not movimientos.hay_cambios():
        return
    wb = _abrir(ruta)

    ws = wb["Inventario"]
    cols = _columnas(ws)
    aplicados = set()   # si un código está repetido, se usa la primera fila (igual que lectura.py)
    for fila in range(2, ws.max_row + 1):
        codigo = str(ws.cell(row=fila, column=cols["codigo"]).value or "").strip().upper()
        if codigo in movimientos.cambios_stock and codigo not in aplicados:
            aplicados.add(codigo)
            celda = ws.cell(row=fila, column=cols["stock"])
            actual = celda.value if isinstance(celda.value, (int, float)) else 0
            celda.value = actual + movimientos.cambios_stock[codigo]

    ws = wb["Cotizaciones"]
    cols = _columnas(ws)
    filas = _filas_por_clave(ws, cols)
    for clave, fecha in movimientos.marcas.items():
        if clave in filas:
            celda = ws.cell(row=filas[clave], column=cols["stock_descontado"])
            celda.value = fecha
            celda.number_format = FMT_FECHA
    for clave, faltantes in movimientos.faltas.items():
        if clave in filas:
            # Se asigna .value: ws.cell(..., value=None) NO borra la celda.
            ws.cell(row=filas[clave], column=cols["falta_stock"]).value = (
                texto_faltantes(faltantes) or None)

    aplicar_validaciones(wb)
    wb.save(ruta)
