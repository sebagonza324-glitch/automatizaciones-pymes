"""
plantilla.py
------------
Estructura de la planilla Excel: hojas, columnas, fórmulas y listas
desplegables. La usan el script que crea la planilla de ejemplo y
escritura.py (para que cada fila nueva tenga sus fórmulas).

Idea clave: las fórmulas son SOLO para que el usuario vea en Excel la
descripción y el precio mientras escribe. El programa nunca las lee:
openpyxl escribe fórmulas pero no las calcula (eso lo hace Excel al abrir
el archivo), así que su valor podría no existir. Python busca todo
directamente en la hoja Inventario.
"""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# "revision_ventas" lo pone el programa cuando el cliente acepta una versión
# reemplazada o vencida (ver versiones.py). También se puede elegir a mano.
ESTADOS = ("pendiente", "aceptada", "rechazada", "revision_ventas")

# Cuántas filas de Detalle se dejan listas con fórmulas y lista desplegable.
# Si se necesitan más, escritura.py agrega las fórmulas a cada fila nueva.
FILAS_DETALLE = 500
# Hasta qué fila de Inventario llega la lista de códigos (deja espacio para crecer).
FILAS_INVENTARIO = 1000

FMT_PESOS = '"$"#,##0'
FMT_FECHA = "DD-MM-YYYY"

AZUL = "1F4E78"
GRIS = "7F7F7F"
FONDO_CALCULADO = PatternFill("solid", fgColor="EDEDED")

# Hoja -> lista de (columna, ancho, formato). El orden define la posición.
# Las columnas de versiones se agregaron AL FINAL para no mover las letras de
# las columnas antiguas: así las planillas que ya existían siguen sirviendo
# (actualizar_estructura() les agrega lo que falte).
COLUMNAS = {
    "Cotizaciones": [
        ("n_cotizacion", 14, None), ("fecha", 12, FMT_FECHA), ("rut_cliente", 14, None),
        ("razon_social", 32, None), ("contacto", 18, None), ("email", 24, None),
        ("observaciones", 30, None), ("estado", 15, None), ("stock_descontado", 17, FMT_FECHA),
        # --- versiones ---
        ("version", 9, None),             # vacío = v1
        ("validez_dias", 13, None),       # vacío = el de la hoja Empresa
        ("vence", 12, FMT_FECHA),         # lo escribe el programa al emitir
        ("total", 13, FMT_PESOS),         # total emitido (con los precios de ese día)
        ("fecha_respuesta", 16, FMT_FECHA),   # cuándo se registró la respuesta del cliente
        # --- stock parcial ---
        ("falta_stock", 18, None),        # "1 ESM-01": aceptada sin stock suficiente
    ],
    "Detalle": [
        ("n_cotizacion", 14, None), ("codigo", 12, None), ("cantidad", 10, None),
        ("descripcion", 38, None), ("unidad", 10, None),
        ("precio_unitario_iva", 19, FMT_PESOS), ("total", 14, FMT_PESOS),
        # --- versiones ---
        ("version", 9, None),                       # vacío = v1
        ("precio_emitido", 15, FMT_PESOS),          # precio congelado al emitir el PDF
    ],
    # Hoja que escribe SOLO el programa: el historial de todas las versiones.
    "Registro": [
        ("numero", 12, None), ("version", 9, None), ("cliente", 32, None),
        ("fecha_emision", 14, FMT_FECHA), ("validez_dias", 13, None), ("vence", 12, FMT_FECHA),
        ("total", 13, FMT_PESOS), ("estado", 26, None), ("observaciones", 60, None),
    ],
    "Inventario": [
        ("codigo", 10, None), ("descripcion", 40, None), ("unidad", 10, None),
        ("precio_unitario_iva", 19, FMT_PESOS), ("stock", 8, None),
    ],
    "Empresa": [("campo", 18, None), ("valor", 52, None), ("ayuda", 62, None)],
}

# Columnas que llena el programa o una fórmula: encabezado gris = "no escribir".
COLUMNAS_AUTOMATICAS = {
    "Cotizaciones": {"stock_descontado", "vence", "total", "fecha_respuesta", "falta_stock"},
    "Detalle": {"descripcion", "unidad", "precio_unitario_iva", "total", "precio_emitido"},
    "Registro": {c[0] for c in COLUMNAS["Registro"]},
}

# Fila de configuración que se agrega a la hoja Empresa (campo, valor, ayuda).
CAMPO_ACEPTAR_REEMPLAZADA = "aceptar_reemplazada_vigente"
FILA_CONFIG_ACEPTAR = (
    CAMPO_ACEPTAR_REEMPLAZADA, "no",
    "Regla de la ferretería: 'sí' = se puede aceptar una versión reemplazada que todavía "
    "está vigente. 'no' = queda 'Pendiente revisión Ventas'.")

# Color del estado en la hoja Registro. Se busca el PRIMER nombre con que
# empieza el estado: "Aceptada – falta stock" debe ir antes que "Aceptada".
COLORES_ESTADO = {
    "Aceptada – falta stock": "F4B183",       # naranjo fuerte: hay que reponer
    "Aceptada": "C6EFCE",                     # verde
    "Pendiente revisión Ventas": "FFD8A8",    # naranjo
    "Vigente": "DDEBF7",                      # azul claro
    "Vencida": "EDEDED",                      # gris
    "Reemplazada": "EDEDED",
    "Rechazada": "F4CCCC",                    # rojo claro
    "Sin emitir": "FFF2CC",                   # amarillo
}


def letra_columna(hoja, columna):
    """letra_columna("Detalle", "cantidad") -> "C". None si la columna no existe."""
    nombres = [c[0] for c in COLUMNAS[hoja]]
    if columna not in nombres:
        return None
    return get_column_letter(nombres.index(columna) + 1)


def formulas_detalle(fila):
    """
    Fórmulas de las columnas D a G de una fila de Detalle.

    Se escriben con los nombres en INGLÉS (VLOOKUP, IFERROR): así se guardan
    dentro del archivo .xlsx, y Excel en español las muestra traducidas
    (BUSCARV, SI.ERROR). Se usa BUSCARV y no BUSCARX porque BUSCARX solo
    existe en Excel 2021/365.
    """
    def buscar(col_inventario, si_no_existe):
        return (f'=IF(B{fila}="","",IFERROR(VLOOKUP(B{fila},Inventario!$A:$E,'
                f'{col_inventario},FALSE),"{si_no_existe}"))')

    return {
        "D": buscar(2, "¡Código no existe!"),   # descripción
        "E": buscar(3, ""),                       # unidad
        "F": buscar(4, ""),                       # precio unitario con IVA
        "G": f'=IF(OR(B{fila}="",C{fila}=""),"",IFERROR(C{fila}*F{fila},""))',  # total
    }


def escribir_formulas_detalle(ws, fila):
    """Pone las fórmulas, el fondo gris y el formato $ en una fila de Detalle."""
    for letra, formula in formulas_detalle(fila).items():
        celda = ws[f"{letra}{fila}"]
        celda.value = formula
        celda.fill = FONDO_CALCULADO
        if letra in ("F", "G"):
            celda.number_format = FMT_PESOS


def aplicar_validaciones(wb):
    """
    (Re)crea las listas desplegables y reglas de Excel. Se llama al crear la
    planilla y cada vez que el programa la guarda, por si se perdieron.

    La lista de códigos apunta a un NOMBRE ("CodigosInventario") y no
    directamente a otra hoja: es la forma más compatible entre versiones
    de Excel y la que openpyxl conserva sin problemas.
    """
    # openpyxl no calcula fórmulas: se le pide a Excel recalcular todo al abrir.
    wb.calculation.fullCalcOnLoad = True

    wb.defined_names["CodigosInventario"] = DefinedName(
        "CodigosInventario", attr_text=f"Inventario!$A$2:$A${FILAS_INVENTARIO}")

    ws = wb["Detalle"]
    ws.data_validations.dataValidation = []
    codigos = DataValidation(
        type="list", formula1="CodigosInventario", allow_blank=True,
        showErrorMessage=True, errorTitle="Código no válido",
        error="Elija un código de la lista (hoja Inventario).")
    cantidad = DataValidation(
        type="decimal", operator="greaterThan", formula1="0", allow_blank=True,
        showErrorMessage=True, errorTitle="Cantidad no válida",
        error="La cantidad debe ser un número mayor que 0.")
    ws.add_data_validation(codigos)
    ws.add_data_validation(cantidad)
    ultima = max(FILAS_DETALLE + 1, ws.max_row)
    codigos.add(f"B2:B{ultima}")
    cantidad.add(f"C2:C{ultima}")

    version_det = _validacion_version()
    ws.add_data_validation(version_det)
    letra = letra_columna("Detalle", "version")
    version_det.add(f"{letra}2:{letra}{ultima}")

    ws = wb["Cotizaciones"]
    ws.data_validations.dataValidation = []
    ultima = max(FILAS_INVENTARIO, ws.max_row)
    estado = DataValidation(
        type="list", formula1='"' + ",".join(ESTADOS) + '"', allow_blank=True,
        showErrorMessage=True, errorTitle="Estado no válido",
        error="El estado debe ser: " + ", ".join(ESTADOS) + ".")
    ws.add_data_validation(estado)
    letra = letra_columna("Cotizaciones", "estado")
    estado.add(f"{letra}2:{letra}{ultima}")
    version_cot = _validacion_version()
    ws.add_data_validation(version_cot)
    letra = letra_columna("Cotizaciones", "version")
    version_cot.add(f"{letra}2:{letra}{ultima}")


def _validacion_version():
    """Regla de Excel: la versión es un número entero mayor que 0 (o vacía = v1)."""
    return DataValidation(
        type="whole", operator="greaterThan", formula1="0", allow_blank=True,
        showErrorMessage=True, errorTitle="Versión no válida",
        error="La versión es un número entero: 1, 2, 3... (vacío = 1).")


def _estilo_encabezado(ws, hoja, i, col, ancho):
    """Encabezado azul (lo escribe el usuario) o gris (lo llena el programa)."""
    celda = ws.cell(row=1, column=i, value=col)
    celda.font = Font(bold=True, color="FFFFFF")
    automatica = col in COLUMNAS_AUTOMATICAS.get(hoja, set())
    celda.fill = PatternFill("solid", fgColor=GRIS if automatica else AZUL)
    celda.alignment = Alignment(horizontal="center")
    ws.column_dimensions[celda.column_letter].width = ancho


def _hoja(wb, nombre, filas, indice=None):
    """Crea una hoja con encabezado con estilo, anchos, formatos y filas de datos."""
    ws = wb.create_sheet(nombre, indice)
    columnas = COLUMNAS[nombre]
    ws.append([c[0] for c in columnas])

    for i, (col, ancho, _fmt) in enumerate(columnas, start=1):
        _estilo_encabezado(ws, nombre, i, col, ancho)

    for fila in filas:
        ws.append([fila.get(c[0]) for c in columnas])
        for i, (_col, _ancho, fmt) in enumerate(columnas, start=1):
            if fmt:
                ws.cell(row=ws.max_row, column=i).number_format = fmt

    ws.freeze_panes = "A2"
    return ws


def crear_planilla(ruta, empresa, inventario, cotizaciones, detalle):
    """
    Crea una planilla nueva con la estructura completa.

    empresa:      lista de dicts {campo, valor, ayuda}
    inventario:   lista de dicts {codigo, descripcion, unidad, precio_unitario_iva, stock}
    cotizaciones: lista de dicts con las columnas de Cotizaciones
    detalle:      lista de dicts {n_cotizacion, codigo, cantidad}
    """
    wb = Workbook()
    wb.remove(wb.active)

    _hoja(wb, "Cotizaciones", cotizaciones)
    _hoja(wb, "Registro", [])     # la llena el programa (registro.py)

    ws_det = _hoja(wb, "Detalle", detalle)
    for fila in range(2, FILAS_DETALLE + 2):
        escribir_formulas_detalle(ws_det, fila)

    _hoja(wb, "Inventario", inventario)

    ws_emp = _hoja(wb, "Empresa", empresa)
    for fila in ws_emp.iter_rows(min_row=2, min_col=3, max_col=3):
        fila[0].font = Font(italic=True, color=GRIS)   # columna "ayuda" en gris
        fila[0].alignment = Alignment(wrap_text=True, vertical="top")

    aplicar_validaciones(wb)
    wb.save(ruta)


def actualizar_estructura(wb):
    """
    Agrega a una planilla ANTIGUA lo que necesita la versión actual del
    programa, sin tocar sus datos:
        - columnas nuevas al final de Cotizaciones y Detalle
        - la hoja Registro
        - la fila 'aceptar_reemplazada_vigente' en Empresa
    Las cotizaciones que ya existían quedan como v1 (versión vacía = 1).
    Retorna True si cambió algo (para guardar solo cuando hace falta).
    """
    cambio = False
    for hoja in ("Cotizaciones", "Detalle"):
        ws = wb[hoja]
        existentes = [c.value for c in ws[1]]
        for col, ancho, _fmt in COLUMNAS[hoja]:
            if col not in existentes:
                existentes.append(col)
                _estilo_encabezado(ws, hoja, len(existentes), col, ancho)
                cambio = True

    if "Registro" not in wb.sheetnames:
        _hoja(wb, "Registro", [], indice=1)
        cambio = True

    ws = wb["Empresa"]
    campos = [ws.cell(row=f, column=1).value for f in range(2, ws.max_row + 1)]
    if CAMPO_ACEPTAR_REEMPLAZADA not in campos:
        ws.append(FILA_CONFIG_ACEPTAR)
        ayuda = ws.cell(row=ws.max_row, column=3)
        ayuda.font = Font(italic=True, color=GRIS)
        ayuda.alignment = Alignment(wrap_text=True, vertical="top")
        cambio = True

    if cambio:
        aplicar_validaciones(wb)
    return cambio
