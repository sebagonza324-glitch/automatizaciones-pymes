"""
operaciones.py
--------------
Las acciones completas que hace un vendedor, de principio a fin:

    emitir_cotizacion()     cotización nueva -> PDF + fila en Excel + Registro
    crear_nueva_version()   corregir una cotización enviada -> v2, v3...
    registrar_aceptacion()  "el cliente aceptó la COT-015 v1" -> valida y marca
    registrar_reposicion()  llegó mercadería que faltaba -> suma stock y completa
    actualizar_registro()   recalcula la hoja Registro (por ejemplo, vencidas)

Las usan la ventana (app.py) y el escenario de prueba, así ambos hacen
exactamente lo mismo. Ninguna función muestra nada en pantalla: retornan un
resultado con mensajes y quien llama decide cómo mostrarlo.

Todas reciben 'hoy' opcional: en el uso real es la fecha del día; en los
tests y en el escenario de prueba se fija para simular el paso del tiempo.
"""

from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

from .calculos import calcular_totales
from .escritura import (aplicar_movimientos, cambiar_estados, guardar_cotizacion,
                        se_puede_escribir)
from .inventario import (calcular_movimientos, calcular_reposicion, completar_items,
                         leer_faltantes, texto_faltantes)
from .lectura import leer_planilla
from .pdf import generar_pdf, nombre_archivo
from .plantilla import CAMPO_ACEPTAR_REEMPLAZADA
from .registro import calcular, escribir_registro
from .validaciones import Problema, validar_cotizacion, validar_empresa
from .versiones import (ACEPTADA_OK, ACEPTAR_REEMPLAZADA_VIGENTE_POR_DEFECTO, SIN_CAMBIOS,
                        DecisionAceptacion, clave, codigo_cotizacion, evaluar_aceptacion,
                        leer_si_no, nombre_corto, numero_texto)

MENSAJE_EXCEL_ABIERTO = "La planilla está abierta en Excel. Ciérrela y vuelva a intentar."


# ----------------------------------------------------------------------
# Registro
# ----------------------------------------------------------------------
def actualizar_registro(ruta, hoy=None, planilla=None):
    """
    Recalcula la hoja Registro y la guarda si cambió. Retorna sus filas.
    Lanza PermissionError si hay que guardar y el Excel está abierto.
    """
    planilla = planilla or leer_planilla(ruta)
    filas = calcular(planilla, hoy)
    escribir_registro(ruta, filas)
    return filas


# ----------------------------------------------------------------------
# Emitir una cotización (o una versión nueva)
# ----------------------------------------------------------------------
@dataclass
class ResultadoEmision:
    cotizacion: dict
    ruta_pdf: Path = None
    errores: list = field(default_factory=list)       # textos: no se emitió
    advertencias: list = field(default_factory=list)  # textos: se emitió igual
    registro: list = field(default_factory=list)      # filas del Registro después

    @property
    def ok(self):
        return not self.errores

    @property
    def codigo(self):
        c = self.cotizacion
        return codigo_cotizacion(c["n_cotizacion"], c.get("version") or 1) if c else ""


def _congelar(cotizacion, inventario, validez_empresa):
    """
    Fija para siempre lo que el cliente va a ver en el PDF:
      - precio_emitido de cada producto (precio actual del Inventario)
      - validez_dias, vence y total de la versión
    Retorna los productos completos (para el PDF).
    """
    items = completar_items(cotizacion, inventario)
    for item, completo in zip(cotizacion["items"], items):
        item["precio_emitido"] = completo["precio_unitario_iva"]
    dias = cotizacion.get("validez_dias") or int(float(validez_empresa))
    cotizacion["validez_dias"] = int(dias)
    cotizacion["vence"] = cotizacion["fecha"] + timedelta(days=int(dias))
    cotizacion["total"] = calcular_totales(items)["total"]
    return items


def emitir_cotizacion(ruta, cotizacion, carpeta_salida, hoy=None):
    """
    Emite una cotización: valida, congela precios y vigencia, genera el PDF
    y la guarda en el Excel. Si algo falla, no deja nada a medias.

    cotizacion: dict como el que arma el formulario (n_cotizacion, version,
                fecha, datos del cliente, observaciones, validez_dias
                opcional, items [{codigo, cantidad}]).
    """
    hoy = hoy or date.today()
    cot = dict(cotizacion)
    cot["items"] = [dict(i) for i in cotizacion.get("items", [])]
    cot.setdefault("version", 1)
    cot.setdefault("fecha", hoy)
    cot.setdefault("estado", "pendiente")
    res = ResultadoEmision(cot)

    if not se_puede_escribir(ruta):
        res.errores = [MENSAJE_EXCEL_ABIERTO + " No se guardó la cotización ni se creó su PDF."]
        return res

    planilla = leer_planilla(ruta)
    errores_empresa, _ = validar_empresa(planilla.empresa, planilla.carpeta)
    if errores_empresa:
        res.errores = ["La hoja Empresa tiene errores: " + "; ".join(errores_empresa)]
        return res

    errores, advertencias = validar_cotizacion(cot, planilla.inventario)
    res.errores += errores
    res.advertencias += advertencias
    dias = cot.get("validez_dias")
    if dias is not None and (not isinstance(dias, int) or dias <= 0):
        res.errores.append(Problema("La vigencia debe ser un número entero de días mayor que 0"))
    if any(clave(c) == clave(cot) for c in planilla.cotizaciones):
        res.errores.append(Problema(
            f"{nombre_corto(*clave(cot))} ya existe en la planilla. Una cotización enviada no "
            "se sobrescribe: para corregirla, cree una versión nueva."))
    if res.errores:
        return res

    items = _congelar(cot, planilla.inventario, planilla.empresa["validez_dias"])
    carpeta_salida = Path(carpeta_salida)
    carpeta_salida.mkdir(parents=True, exist_ok=True)
    res.ruta_pdf = carpeta_salida / nombre_archivo(cot)
    if res.ruta_pdf.exists():
        res.errores.append(Problema(
            f"Ya existe el archivo {res.ruta_pdf.name} y no se sobrescribe. "
            "Revise la carpeta de salida."))
        return res

    # Primero el PDF y después el Excel. Si el Excel falla (está abierto),
    # se borra el PDF recién creado: así no queda un PDF sin su fila.
    try:
        generar_pdf(planilla.empresa, cot, items, res.ruta_pdf, planilla.ruta_logo())
    except PermissionError:
        res.errores.append(Problema(f"No se pudo crear {res.ruta_pdf.name}: ciérrelo si está "
                                    "abierto y vuelva a intentar."))
        return res
    try:
        guardar_cotizacion(ruta, cot)
    except PermissionError:
        res.ruta_pdf.unlink(missing_ok=True)
        res.errores.append(Problema(MENSAJE_EXCEL_ABIERTO))
        return res

    try:
        res.registro = actualizar_registro(ruta, hoy)
    except PermissionError:
        res.advertencias.append(Problema("No se actualizó la hoja Registro: " +
                                         MENSAJE_EXCEL_ABIERTO))
    return res


def crear_nueva_version(ruta, n, carpeta_salida, items=None, fecha=None, validez_dias=None,
                        observaciones=None, contacto=None, email=None, hoy=None):
    """
    Corrige una cotización ya enviada creando la versión siguiente.

    La versión anterior NO se toca: conserva sus precios, su total, su
    vigencia y su PDF. En el Registro aparecerá como "Reemplazada por vX".

    items:          productos de la versión nueva [{codigo, cantidad}]. Si es
                    None, se copian los de la última versión (sirve cuando
                    solo cambió el precio en el Inventario).
    fecha:          fecha de emisión (por defecto, hoy)
    validez_dias:   vigencia de la versión nueva (por defecto, la de Empresa)
    observaciones, contacto, email:  si son None, se copian de la versión anterior
                    (el RUT y la razón social nunca cambian: es el mismo cliente)
    """
    hoy = hoy or date.today()
    planilla = leer_planilla(ruta)
    versiones = sorted((c for c in planilla.cotizaciones if c["n_cotizacion"] == n), key=clave)
    if not versiones:
        return ResultadoEmision(None, errores=[f"No existe la cotización {numero_texto(n)}."])
    aceptada = next((c for c in versiones if c["estado"] == "aceptada"), None)
    if aceptada:
        return ResultadoEmision(None, errores=[
            f"{nombre_corto(*clave(aceptada))} ya fue aceptada por el cliente: no se puede "
            "crear otra versión. Si hay que cambiar algo, haga una cotización nueva."])

    base = versiones[-1]
    nueva = {
        "n_cotizacion": n,
        "version": base["version"] + 1,
        "fecha": fecha or hoy,
        "rut_cliente": base["rut_cliente"], "razon_social": base["razon_social"],
        "contacto": base["contacto"] if contacto is None else contacto,
        "email": base["email"] if email is None else email,
        "observaciones": base["observaciones"] if observaciones is None else observaciones,
        "estado": "pendiente",
        "items": ([{"codigo": i["codigo"], "cantidad": i["cantidad"]} for i in base["items"]]
                  if items is None else items),
    }
    if validez_dias is not None:
        nueva["validez_dias"] = validez_dias
    return emitir_cotizacion(ruta, nueva, carpeta_salida, hoy)


# ----------------------------------------------------------------------
# Registrar una aceptación
# ----------------------------------------------------------------------
@dataclass
class ResultadoAceptacion:
    decision: DecisionAceptacion
    avisos: list = field(default_factory=list)     # stock, Excel abierto...
    registro: list = field(default_factory=list)

    @property
    def mensaje(self):
        return "\n".join([self.decision.mensaje] + self.avisos)


def registrar_aceptacion(ruta, n, version, hoy=None):
    """
    El cliente aceptó la versión 'version' de la cotización 'n'.

    Valida con versiones.evaluar_aceptacion() (la regla de la ferretería se
    lee de la hoja Empresa, fila 'aceptar_reemplazada_vigente') y guarda:
      - Aceptada: estado 'aceptada' y se descuenta el stock. Si no alcanza,
        se descuenta lo que hay y lo que falta queda en falta_stock.
      - Reemplazada o vencida: estado 'revision_ventas' y una alerta.
    """
    hoy = hoy or date.today()
    if not se_puede_escribir(ruta):
        return ResultadoAceptacion(DecisionAceptacion(
            SIN_CAMBIOS, "⚠️ No se registró nada: " + MENSAJE_EXCEL_ABIERTO))
    planilla = leer_planilla(ruta)
    permitir = leer_si_no(planilla.empresa.get(CAMPO_ACEPTAR_REEMPLAZADA),
                          ACEPTAR_REEMPLAZADA_VIGENTE_POR_DEFECTO)
    decision = evaluar_aceptacion(planilla.cotizaciones, n, version, hoy, permitir)
    res = ResultadoAceptacion(decision)
    if not decision.cambios:
        return res

    try:
        cambiar_estados(ruta, decision.cambios, {(n, version): hoy})
    except PermissionError:
        # Ojo: el tipo pasa a SIN_CAMBIOS. Si se conservara el tipo original, la
        # ventana mostraría "Aceptación registrada" aunque no se guardó nada.
        res.decision = DecisionAceptacion(SIN_CAMBIOS, "⚠️ No se registró nada: " +
                                          MENSAJE_EXCEL_ABIERTO)
        return res

    planilla = leer_planilla(ruta)
    if decision.tipo == ACEPTADA_OK:
        cot = next(c for c in planilla.cotizaciones if clave(c) == (n, version))
        mov = calcular_movimientos([cot], planilla.inventario, hoy)
        try:
            aplicar_movimientos(ruta, mov)
            falta = texto_faltantes(mov.faltas.get((n, version), {}))
            if falta:
                res.avisos.append(
                    f"Stock descontado, falta: {falta}. Se descontó lo disponible (queda en 0). "
                    "Cuando llegue, use «Registrar reposición».")
            elif mov.descontadas:
                res.avisos.append("Stock descontado del Inventario.")
        except PermissionError:
            res.avisos.append("No se descontó el stock: " + MENSAJE_EXCEL_ABIERTO)

    try:
        # Se vuelve a leer: la planilla cambió al descontar el stock (falta_stock).
        res.registro = actualizar_registro(ruta, hoy)
    except PermissionError:
        res.avisos.append("No se actualizó la hoja Registro: " + MENSAJE_EXCEL_ABIERTO)
    return res


# ----------------------------------------------------------------------
# Registrar la llegada de una reposición
# ----------------------------------------------------------------------
@dataclass
class ResultadoReposicion:
    """Lo que pasó al registrar una reposición."""
    ok: bool
    mensaje: str
    completadas: list = field(default_factory=list)   # ["COT-1004-v1", ...] ya sin faltantes
    registro: list = field(default_factory=list)


def faltantes_de(ruta, n, version):
    """
    Lo que le falta a una versión aceptada, con el stock actual de cada
    producto: {codigo: (falta, stock_actual)}. Vacío si no le falta nada.
    Lo usa la ventana de reposición para mostrar los datos.
    """
    planilla = leer_planilla(ruta)
    cot = next((c for c in planilla.cotizaciones if clave(c) == (n, version)), None)
    if cot is None or cot["estado"] != "aceptada":
        return {}
    return {codigo: (falta, planilla.inventario.get(codigo, {}).get("stock"))
            for codigo, falta in leer_faltantes(cot.get("falta_stock")).items()}


def registrar_reposicion(ruta, n, version, llegadas, hoy=None):
    """
    Llegó mercadería para la versión (n, version), que quedó "Aceptada –
    falta stock". 'llegadas' = {codigo: unidades que llegaron}.

    Las unidades se SUMAN al Inventario y se descuenta lo que faltaba. Si
    otra cotización aceptada ANTES también espera ese producto, se completa
    primero (mismo orden que al aceptar). Con 0 unidades se usa el stock que
    ya está en el Inventario: es el caso en que se sumaron a mano en Excel.
    """
    hoy = hoy or date.today()
    nombre = nombre_corto(n, version)
    if not se_puede_escribir(ruta):
        return ResultadoReposicion(False, "⚠️ No se registró nada: " + MENSAJE_EXCEL_ABIERTO)

    planilla = leer_planilla(ruta)
    cot = next((c for c in planilla.cotizaciones if clave(c) == (n, version)), None)
    faltaba = leer_faltantes(cot.get("falta_stock")) if cot else {}
    if cot is None or cot["estado"] != "aceptada" or not faltaba:
        return ResultadoReposicion(False, f"{nombre} no está esperando reposición de stock.")
    for codigo, unidades in llegadas.items():
        if codigo not in faltaba:
            return ResultadoReposicion(False, f"A {nombre} no le falta {codigo}.")
        if not isinstance(unidades, (int, float)) or unidades < 0:
            return ResultadoReposicion(
                False, f"Unidades no válidas para {codigo}: escriba 0 o un número mayor.")

    mov = calcular_reposicion(planilla.cotizaciones, planilla.inventario, llegadas, hoy)
    try:
        aplicar_movimientos(ruta, mov)
    except PermissionError:
        return ResultadoReposicion(False, "⚠️ No se registró nada: " + MENSAJE_EXCEL_ABIERTO)

    # Mensaje: qué llegó, cómo quedó esta cotización y si se completaron otras
    llegaron = texto_faltantes({c: u for c, u in llegadas.items() if u > 0})
    lineas = [f"Se sumaron al Inventario: {llegaron}." if llegaron
              else "No se sumaron unidades: se usó el stock que ya había en el Inventario."]
    if (n, version) in mov.completadas:
        lineas.append(f"✓ {nombre} quedó completa: Aceptada, sin faltantes.")
    else:
        sigue = texto_faltantes(mov.faltas.get((n, version), faltaba))
        lineas.append(f"{nombre} sigue con falta de stock: {sigue}.")
    otras = [k for k in mov.faltas if k != (n, version)]
    if otras:
        # Puede ser una aceptada antes (tiene prioridad) o una posterior (si sobró stock).
        detalles = []
        for k in otras:
            como = "completa" if k in mov.completadas else "aún falta " + texto_faltantes(mov.faltas[k])
            detalles.append(f"{nombre_corto(*k)} ({como})")
        lineas.append("También recibieron unidades (esperaban el mismo producto): "
                      + ", ".join(detalles) + ".")

    res = ResultadoReposicion(True, "\n".join(lineas),
                              completadas=[codigo_cotizacion(*k) for k in mov.completadas])
    try:
        res.registro = actualizar_registro(ruta, hoy)
    except PermissionError:
        res.mensaje += "\nNo se actualizó la hoja Registro: " + MENSAJE_EXCEL_ABIERTO
    return res
