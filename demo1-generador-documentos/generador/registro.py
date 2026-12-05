"""
registro.py
-----------
Hoja "Registro": el historial de TODAS las versiones de cotización, con su
estado al día de hoy.

La hoja la escribe solo el programa (encabezado gris) y se arma de nuevo
cada vez a partir de la hoja Cotizaciones: si alguien la edita a mano, el
próximo proceso la deja como corresponde. Así hay un solo lugar con los
datos reales (Cotizaciones) y el Registro nunca queda desactualizado, por
ejemplo una cotización que venció ayer aparece hoy como "Vencida" sin que
nadie la cambie.

Los cálculos de estado están en versiones.py; aquí solo se lee y se escribe.
"""

from datetime import date

from openpyxl.styles import PatternFill

from .calculos import calcular_totales, formato_pesos
from .inventario import completar_items
from .escritura import abrir_planilla
from .plantilla import COLORES_ESTADO, COLUMNAS
from .versiones import calcular_registro, clave, fecha_texto

COLUMNAS_REGISTRO = [c[0] for c in COLUMNAS["Registro"]]


def total_de(cotizacion, inventario):
    """
    Total de una versión. Si ya fue emitida, es el total guardado (con sus
    precios congelados). Si no, se calcula con los precios actuales; si un
    código no existe en el Inventario, retorna None.
    """
    if cotizacion.get("total") is not None:
        return cotizacion["total"]
    try:
        return calcular_totales(completar_items(cotizacion, inventario))["total"]
    except (KeyError, TypeError, ValueError):
        return None


def calcular(planilla, hoy=None):
    """Filas del Registro (lista de FilaRegistro) para una Planilla ya leída."""
    totales = {clave(c): total_de(c, planilla.inventario) for c in planilla.cotizaciones}
    return calcular_registro(planilla.cotizaciones, totales, hoy or date.today())


def _valores(fila):
    """FilaRegistro -> valores en el orden de las columnas de la hoja."""
    return [fila.numero, fila.version_texto, fila.cliente, fila.fecha_emision,
            fila.validez_dias, fila.vence, fila.total, fila.estado, fila.observaciones]


def _normalizar(valor):
    """Para comparar lo que hay en la hoja con lo nuevo (openpyxl lee fechas como datetime)."""
    if hasattr(valor, "date") and callable(valor.date):
        return valor.date()
    return None if valor == "" else valor


def escribir_registro(ruta, filas):
    """
    Reescribe la hoja Registro con 'filas'. Si la hoja ya tiene exactamente
    lo mismo, no guarda (así no hace falta cerrar el Excel si nada cambió).
    Retorna True si guardó.
    """
    wb, respaldo = abrir_planilla(ruta)   # convierte (con respaldo) si es antigua
    ws = wb["Registro"]

    actuales = [[_normalizar(v) for v in fila]
                for fila in ws.iter_rows(min_row=2, max_col=len(COLUMNAS_REGISTRO),
                                         values_only=True)
                if any(v not in (None, "") for v in fila)]
    nuevas = [[_normalizar(v) for v in _valores(f)] for f in filas]
    if actuales == nuevas and respaldo is None:
        return False

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    formatos = {c[0]: c[2] for c in COLUMNAS["Registro"]}
    for f in filas:
        ws.append(_valores(f))
        fila = ws.max_row
        for i, nombre in enumerate(COLUMNAS_REGISTRO, start=1):
            if formatos[nombre]:
                ws.cell(row=fila, column=i).number_format = formatos[nombre]
        color = _color_estado(f.estado)
        if color:
            celda = ws.cell(row=fila, column=COLUMNAS_REGISTRO.index("estado") + 1)
            celda.fill = PatternFill("solid", fgColor=color)
    ws.freeze_panes = "A2"
    wb.save(ruta)
    return True


def _color_estado(estado):
    """'Reemplazada por v2' usa el color de 'Reemplazada'."""
    for nombre, color in COLORES_ESTADO.items():
        if estado.startswith(nombre):
            return color
    return None


def tabla_texto(filas):
    """
    El Registro como tabla de texto, para la consola (generar.py y el
    escenario de prueba).
    """
    encabezado = ["Número", "Versión", "Cliente", "Emisión", "Días", "Vence", "Total",
                  "Estado", "Observaciones"]
    datos = [[f.numero, f.version_texto, f.cliente[:28], fecha_texto(f.fecha_emision),
              str(f.validez_dias or ""), fecha_texto(f.vence),
              formato_pesos(f.total) if f.total is not None else "",
              f.estado, f.observaciones] for f in filas]
    anchos = [max(len(str(x)) for x in col) for col in zip(encabezado, *datos)]
    lineas = [" | ".join(str(x).ljust(a) for x, a in zip(encabezado, anchos)),
              "-+-".join("-" * a for a in anchos)]
    lineas += [" | ".join(str(x).ljust(a) for x, a in zip(fila, anchos)) for fila in datos]
    return "\n".join(lineas)

