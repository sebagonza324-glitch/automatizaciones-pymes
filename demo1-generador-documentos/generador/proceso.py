"""
proceso.py
----------
"Procesar planilla": todo lo que antes hacía generar.py, pero SIN imprimir
nada. Retorna un objeto Resultado que después se muestra en la ventana
(app.py) o en la consola (generar.py). Separar la lógica de la pantalla
permite tener dos interfaces con exactamente el mismo comportamiento, y
testear la lógica sin abrir ventanas.

Pasos:
  1. Revisa la hoja Inventario completa (precios vacíos, stock negativo,
     códigos repetidos: advertencias con su celda) y la hoja Empresa. Si a
     Empresa le falta algo obligatorio, se detiene sin generar nada (todos
     los PDF saldrían incompletos).
  2. Valida cada versión de cotización contra el Inventario, y que no haya
     más de una versión aceptada por cotización.
  3. Si la planilla está abierta en Excel, se detiene con un aviso claro.
     Si no, GUARDA primero en el Excel la vigencia, los precios y el total
     de las versiones nuevas, y DESPUÉS genera el PDF de cada versión que no
     lo tenga (así nunca queda un PDF sin sus datos en la planilla).
     Los PDF que ya existen NO se sobrescriben: son lo que se le envió al
     cliente, con los precios de ese día.
  4. Mueve el stock: descuenta las aceptadas y devuelve las que dejaron de estarlo.
  5. Actualiza la hoja Registro (estados al día de hoy: Vigente, Vencida...).
"""

from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from .calculos import calcular_totales
from .config import CARPETA_SALIDA
from .escritura import (aplicar_movimientos, asegurar_estructura, registrar_emisiones,
                        se_puede_escribir)
from .inventario import calcular_movimientos, completar_items
from .lectura import leer_planilla
from .pdf import fecha_vencimiento, generar_pdf, nombre_archivo
from .plantilla import CAMPO_ACEPTAR_REEMPLAZADA, letra_columna
from .registro import calcular, escribir_registro
from .validaciones import validar_cotizacion, validar_empresa, validar_inventario
from .versiones import (ACEPTAR_REEMPLAZADA_VIGENTE_POR_DEFECTO, agrupar_por_numero, clave,
                        codigo_cotizacion, leer_si_no, numero_texto)

ERROR = "error"
ADVERTENCIA = "advertencia"


@dataclass
class Aviso:
    """Una línea del reporte: qué pasa, dónde y cómo corregirlo."""
    nivel: str                  # ERROR o ADVERTENCIA
    mensaje: str
    donde: str = ""             # "Cotizaciones C4", "Detalle B16", "Empresa B3"...
    ayuda: str = ""
    n_cotizacion: int = None
    cliente: str = ""
    version: int = None

    @property
    def codigo(self):
        """'COT-1001-v1', 'COT-1001' si no se sabe la versión, o '' si no es de una cotización."""
        if self.n_cotizacion is None:
            return ""
        if self.version is None:
            return numero_texto(self.n_cotizacion)
        return codigo_cotizacion(self.n_cotizacion, self.version)


@dataclass
class Resultado:
    ruta: Path
    avisos: list = field(default_factory=list)
    pdfs_nuevos: list = field(default_factory=list)        # [("COT-1001-v1", Path)]
    pdfs_existentes: list = field(default_factory=list)    # [("COT-1001-v1", Path)]
    descontadas: list = field(default_factory=list)        # ["COT-1001-v1", ...]
    devueltas: list = field(default_factory=list)
    registro: list = field(default_factory=list)           # filas de la hoja Registro
    respaldo: Path = None              # copia del Excel si se convirtió (planilla antigua)
    empresa_bloqueada: bool = False   # True = la hoja Empresa impidió generar
    planilla_bloqueada: bool = False  # True = el Excel estaba abierto: no se generó ni guardó nada

    @property
    def errores(self):
        return [a for a in self.avisos if a.nivel == ERROR]

    @property
    def advertencias(self):
        return [a for a in self.avisos if a.nivel == ADVERTENCIA]

    @property
    def cotizaciones_con_errores(self):
        """Códigos ('COT-1003-v1') de las versiones que tienen errores."""
        return sorted({a.codigo for a in self.errores if a.n_cotizacion is not None})


def ubicar(problema, cotizacion=None, filas_empresa=None):
    """
    Traduce un Problema a una celda de Excel que el usuario pueda buscar.
        campo "rut_cliente" de la cotización en fila 4   -> "Cotizaciones C4"
        campo "cantidad" de un producto en fila 16       -> "Detalle C16"
        campo "rut" de la hoja Empresa (fila 3)          -> "Empresa B3"
    """
    campo = getattr(problema, "campo", None)
    if getattr(problema, "celda", None):
        return problema.celda

    if filas_empresa is not None:                       # problema de la hoja Empresa
        fila = filas_empresa.get(campo)
        return f"Empresa B{fila}" if fila else f"Empresa (agregar fila '{campo}')"

    item = getattr(problema, "item", None)
    if item is not None:                                # problema de un producto
        letra = letra_columna("Detalle", campo) or "A"
        return f"Detalle {letra}{item['fila']}" if item.get("fila") else "Detalle"

    if campo == "items":
        return "Detalle"
    if cotizacion is not None and cotizacion.get("fila"):
        letra = letra_columna("Cotizaciones", campo) or "A"
        return f"Cotizaciones {letra}{cotizacion['fila']}"
    return ""


def _aviso(nivel, problema, cotizacion=None, filas_empresa=None):
    return Aviso(
        nivel=nivel, mensaje=str(problema),
        donde=ubicar(problema, cotizacion, filas_empresa),
        ayuda=getattr(problema, "ayuda", ""),
        n_cotizacion=cotizacion["n_cotizacion"] if cotizacion else None,
        cliente=(cotizacion.get("razon_social") or "") if cotizacion else "",
        version=(cotizacion.get("version") or 1) if cotizacion else None,
    )


def _aviso_cotizacion(nivel, mensaje, cot, columna, ayuda):
    """Aviso de una versión, ubicado en una columna de su fila en Cotizaciones."""
    return Aviso(nivel, mensaje, donde=f"Cotizaciones {letra_columna('Cotizaciones', columna)}"
                                       f"{cot['fila']}",
                 ayuda=ayuda, n_cotizacion=cot["n_cotizacion"], cliente=cot["razon_social"],
                 version=cot["version"])


def _revisar_versiones(validas, permitir_reemplazada):
    """
    Reglas entre versiones de una misma cotización (lo que se puede romper
    editando el Excel a mano):
      - Más de una versión aceptada -> ERROR en todas (no se mueve stock:
        Ventas debe decidir cuál vale).
      - Aceptada una versión reemplazada sin que la regla lo permita -> ADVERTENCIA.
    Retorna (avisos, claves_bloqueadas).
    """
    avisos, bloqueadas = [], set()
    for n, versiones in agrupar_por_numero(validas).items():
        aceptadas = [c for c in versiones if c["estado"] == "aceptada"]
        if len(aceptadas) > 1:
            lista = ", ".join(f"v{c['version']}" for c in aceptadas)
            for c in aceptadas:
                bloqueadas.add(clave(c))
                avisos.append(_aviso_cotizacion(
                    ERROR, f"{numero_texto(n)} tiene más de una versión aceptada ({lista}); "
                           "no se movió stock", c, "estado",
                    "Solo puede haber una versión aceptada por cotización. Deje 'aceptada' "
                    "solo la que corresponde y cambie las demás a 'pendiente'."))
        elif aceptadas and not permitir_reemplazada:
            c = aceptadas[0]
            if c["version"] < versiones[-1]["version"]:
                avisos.append(_aviso_cotizacion(
                    ADVERTENCIA, f"Está aceptada la v{c['version']}, pero existe la "
                                 f"v{versiones[-1]['version']}", c, "estado",
                    "Para que el programa valide las aceptaciones, use «Registrar aceptación» "
                    "en vez de escribir 'aceptada' a mano. Revise con Ventas."))
    return avisos, bloqueadas


def _necesita_congelar(cot):
    """True si la versión todavía no tiene vigencia, total o precios congelados."""
    return (cot.get("vence") is None or cot.get("total") is None
            or any(i.get("precio_emitido") is None for i in cot["items"]))


def _congelar(cot, inventario, validez_empresa):
    """
    Congela una versión escrita a mano en Excel la primera vez que se emite:
    fija precio (solo los que falten), vigencia y total. Retorna lo que hay
    que escribir en la planilla (ver escritura.registrar_emisiones).
    """
    items = completar_items(cot, inventario)
    precios = {}
    for item, completo in zip(cot["items"], items):
        if item.get("precio_emitido") is None:
            item["precio_emitido"] = completo["precio_unitario_iva"]
            precios[item["fila"]] = completo["precio_unitario_iva"]
    cot["vence"] = fecha_vencimiento(cot, validez_empresa)
    cot["validez_dias"] = cot.get("validez_dias") or (cot["vence"] - cot["fecha"]).days
    cot["total"] = calcular_totales(items)["total"]
    return {"clave": clave(cot), "validez_dias": cot["validez_dias"], "vence": cot["vence"],
            "total": cot["total"], "precios": precios}


MENSAJE_EXCEL_ABIERTO = ("La planilla está abierta en Excel: no se generó ningún PDF ni se "
                         "guardó nada")


def _bloquear_por_excel_abierto(res):
    """Detiene el proceso con un aviso claro (y un indicador para la ventana)."""
    res.planilla_bloqueada = True
    res.avisos.insert(0, Aviso(
        ERROR, MENSAJE_EXCEL_ABIERTO, donde="Planilla",
        ayuda="Cierre el archivo en Excel (guardando sus cambios, si hizo alguno) y vuelva "
              "a procesar. Los errores y advertencias de abajo sí están revisados."))
    res.avisos.sort(key=lambda a: (a.nivel != ERROR, a.n_cotizacion or 0, a.version or 0))
    return res


def procesar_planilla(ruta, carpeta_salida=CARPETA_SALIDA, hoy=None):
    """
    Procesa la planilla completa y retorna un Resultado.
    Lanza ValueError / FileNotFoundError si la planilla no se puede leer
    (falta una hoja o una columna): eso hay que arreglarlo antes de todo.
    'hoy' se puede fijar para los tests (estado Vencida del Registro).
    """
    hoy = hoy or date.today()
    res = Resultado(ruta=Path(ruta))

    # --- 0. Planillas antiguas: agregar columnas de versiones y hoja Registro ---
    try:
        res.respaldo = asegurar_estructura(ruta)   # copia del original si la convierte
    except PermissionError:
        # Mismo indicador que más abajo: la ventana muestra el aviso destacado.
        res.planilla_bloqueada = True
        res.avisos.append(Aviso(
            ERROR, "La planilla necesita columnas nuevas y está abierta en Excel: no se "
                   "generó ningún PDF ni se guardó nada", donde="Planilla",
            ayuda="Cierre el Excel y vuelva a procesar. Se hace una sola vez "
                  "(antes se guarda una copia de respaldo)."))
        return res

    planilla = leer_planilla(ruta)

    # Problemas de filas sueltas detectados al leer (siempre advertencias)
    res.avisos += [_aviso(ADVERTENCIA, p) for p in planilla.advertencias]

    # Revisión completa del Inventario, aunque ningún producto se esté cotizando
    res.avisos += [_aviso(ADVERTENCIA, p) for p in validar_inventario(planilla.inventario)]

    # --- 1. Empresa ---
    errores, advertencias = validar_empresa(planilla.empresa, planilla.carpeta)
    res.avisos += [_aviso(ERROR, p, filas_empresa=planilla.filas_empresa) for p in errores]
    res.avisos += [_aviso(ADVERTENCIA, p, filas_empresa=planilla.filas_empresa)
                   for p in advertencias]
    if errores:
        res.empresa_bloqueada = True
        return res

    # --- 2. Validar cotizaciones ---
    validas = []
    for cot in planilla.cotizaciones:
        errores, advertencias = validar_cotizacion(cot, planilla.inventario)
        res.avisos += [_aviso(ERROR, p, cot) for p in errores]
        res.avisos += [_aviso(ADVERTENCIA, p, cot) for p in advertencias]
        if not errores:
            validas.append(cot)

    permitir = leer_si_no(planilla.empresa.get(CAMPO_ACEPTAR_REEMPLAZADA),
                          ACEPTAR_REEMPLAZADA_VIGENTE_POR_DEFECTO)
    avisos_versiones, bloqueadas = _revisar_versiones(validas, permitir)
    res.avisos += avisos_versiones

    # --- Antes de generar o guardar NADA: ¿se puede escribir en el Excel? ---
    # Si está abierto en Excel, Windows no deja guardar. Antes los PDF se
    # generaban igual y la vigencia no quedaba guardada: el PDF existía pero
    # el Registro decía "Sin emitir". Ahora se detiene todo con un aviso claro.
    if not se_puede_escribir(ruta):
        return _bloquear_por_excel_abierto(res)

    # --- 3. Congelar versiones nuevas y DESPUÉS generar los PDF ---
    # El orden importa: primero se GUARDA en el Excel la vigencia, los precios
    # y el total de cada versión nueva; solo si eso funcionó se generan sus
    # PDF. Así nunca queda un PDF sin sus datos en la planilla.
    carpeta_salida = Path(carpeta_salida)
    carpeta_salida.mkdir(parents=True, exist_ok=True)
    a_emitir = [c for c in validas if c["estado"] != "rechazada"]
    emisiones = []
    for cot in a_emitir:
        if _necesita_congelar(cot):
            emisiones.append(_congelar(cot, planilla.inventario, planilla.empresa["validez_dias"]))
            if (carpeta_salida / nombre_archivo(cot)).exists():
                # Su PDF se generó antes, pero la planilla no alcanzó a guardar sus datos
                # (por ejemplo, porque estaba abierta en Excel con la versión anterior
                # del programa). Se guardan ahora con los precios actuales.
                res.avisos.append(_aviso_cotizacion(
                    ADVERTENCIA, "Su PDF ya existía, pero la vigencia y los precios no "
                                 "estaban guardados en la planilla: se guardaron ahora",
                    cot, "vence",
                    "Abra el PDF y revise que los precios coincidan con los del Inventario "
                    "actual. Si cambiaron, cree una versión nueva de la cotización."))
    try:
        registrar_emisiones(ruta, emisiones)
    except PermissionError:      # alguien abrió el Excel justo durante el proceso
        return _bloquear_por_excel_abierto(res)

    ruta_logo = planilla.ruta_logo()
    for cot in a_emitir:
        codigo = codigo_cotizacion(*clave(cot))
        ruta_pdf = carpeta_salida / nombre_archivo(cot)
        if ruta_pdf.exists():
            res.pdfs_existentes.append((codigo, ruta_pdf))
            continue
        try:
            generar_pdf(planilla.empresa, cot, completar_items(cot, planilla.inventario),
                        ruta_pdf, ruta_logo)
            res.pdfs_nuevos.append((codigo, ruta_pdf))
        except PermissionError:
            res.avisos.append(Aviso(
                ERROR, f"No se pudo guardar {ruta_pdf.name}", donde="Carpeta salida",
                ayuda="El PDF está abierto en otro programa: ciérrelo y vuelva a procesar.",
                n_cotizacion=cot["n_cotizacion"], cliente=cot["razon_social"],
                version=cot["version"]))

    # --- 4. Stock (las versiones con conflicto de aceptación no se tocan) ---
    con_stock = [c for c in validas if clave(c) not in bloqueadas]
    mov = calcular_movimientos(con_stock, planilla.inventario, hoy)
    for k, mensaje in mov.parciales:
        # No es un error: la cotización queda "Aceptada – falta stock" en el Registro.
        cot = next(c for c in con_stock if clave(c) == k)
        res.avisos.append(_aviso_cotizacion(
            ADVERTENCIA, mensaje, cot, "falta_stock",
            "Cuando llegue la mercadería, use «Registrar reposición» en la pestaña "
            "Registro: suma las unidades al Inventario y completa esta cotización."))
    if mov.hay_cambios():
        try:
            aplicar_movimientos(ruta, mov)
            res.descontadas = [codigo_cotizacion(*k) for k in mov.descontadas]
            res.devueltas = [codigo_cotizacion(*k) for k in mov.devueltas]
        except PermissionError:
            res.avisos.append(Aviso(
                ERROR, "No se pudo mover el stock: la planilla está abierta en Excel",
                donde="Planilla", ayuda="Cierre el Excel y vuelva a procesar. "
                                        "No se modificó nada del stock."))

    # --- 5. Registro ---
    # Si se movió stock, la planilla cambió (stock_descontado, falta_stock):
    # se vuelve a leer para que el Registro muestre, por ejemplo,
    # "Aceptada – falta stock" en este mismo proceso y no en el siguiente.
    if res.descontadas or res.devueltas:
        planilla = leer_planilla(ruta)
    res.registro = calcular(planilla, hoy)
    try:
        escribir_registro(ruta, res.registro)
    except PermissionError:
        res.avisos.append(Aviso(
            ADVERTENCIA, "No se actualizó la hoja Registro: la planilla está abierta en Excel",
            donde="Registro", ayuda="Cierre el Excel y vuelva a procesar."))

    # Ordenar: primero errores, después por número de cotización
    res.avisos.sort(key=lambda a: (a.nivel != ERROR, a.n_cotizacion or 0, a.version or 0))
    return res
