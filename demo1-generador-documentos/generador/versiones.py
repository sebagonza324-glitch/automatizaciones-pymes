"""
versiones.py
------------
Versiones de una cotización, su estado en el Registro y la validación de
una aceptación.

Idea central: una cotización enviada NUNCA se modifica. Si hay que corregir
un precio, una cantidad o un producto, se crea una versión nueva:

    COT-015-v1  ->  (sube el cemento)  ->  COT-015-v2

Cada versión es una fila propia en la hoja Cotizaciones, con su fecha, su
vigencia, sus precios congelados (precio_emitido en Detalle) y su PDF.

Estados que se muestran en la hoja Registro:

    Estado en Excel   Situación                          Estado en el Registro
    ---------------   --------------------------------   -----------------------------
    aceptada          se descontó todo el stock          Aceptada
    aceptada          falta stock (columna falta_stock)  Aceptada – falta stock
    revision_ventas   -                                  Pendiente revisión Ventas
    rechazada         -                                  Rechazada
    pendiente         todavía sin PDF (tiene errores)    Sin emitir
    pendiente         existe una versión más nueva       Reemplazada por vX
    pendiente         hoy es posterior a "vence"         Vencida
    pendiente         ninguna de las anteriores          Vigente

"Vencida" y "Reemplazada" NO se guardan en el Excel: se calculan cada vez
con la fecha de hoy. Así nunca quedan desactualizados.

Este módulo no lee ni escribe Excel: solo calcula. Así se puede testear con
datos simples y fechas fijas.
"""

import re
from dataclasses import dataclass, field
from datetime import date

# Regla de cada ferretería: ¿se puede aceptar una versión que ya fue
# reemplazada por otra, pero que todavía está dentro de su plazo?
# Se configura en la hoja Empresa (fila "aceptar_reemplazada_vigente").
# Este valor se usa solo si esa fila no existe.
ACEPTAR_REEMPLAZADA_VIGENTE_POR_DEFECTO = False

# Estados en el Registro (texto que ve el vendedor)
VIGENTE = "Vigente"
VENCIDA = "Vencida"
ACEPTADA = "Aceptada"
ACEPTADA_FALTA_STOCK = "Aceptada – falta stock"   # se descontó solo lo que había
RECHAZADA = "Rechazada"
REVISION = "Pendiente revisión Ventas"
REEMPLAZADA = "Reemplazada"          # se muestra como "Reemplazada por v2"
SIN_EMITIR = "Sin emitir"            # escrita en Excel, pero sin PDF todavía


# ----------------------------------------------------------------------
# Números y versiones
# ----------------------------------------------------------------------
def numero_texto(n):
    """15 -> 'COT-015'   1001 -> 'COT-1001'."""
    return f"COT-{int(n):03d}"


def codigo_cotizacion(n, version):
    """(15, 2) -> 'COT-015-v2'. Es el identificador que va en el PDF y su archivo."""
    return f"{numero_texto(n)}-v{int(version)}"


def nombre_corto(n, version):
    """(15, 1) -> 'COT-015 v1'. Para mensajes al vendedor."""
    return f"{numero_texto(n)} v{int(version)}"


def clave(cotizacion):
    """Identificador único de una fila de Cotizaciones: (número, versión)."""
    return (cotizacion["n_cotizacion"], cotizacion.get("version") or 1)


def interpretar_numero(texto):
    """
    Lo que escribe el vendedor -> número entero, o None si no se entiende.
        'COT-015' -> 15     '15' -> 15     'cot 15' -> 15    'COT-015-v2' -> 15
    """
    if isinstance(texto, (int, float)) and not isinstance(texto, bool):
        return int(texto) if texto == texto and texto > 0 else None
    texto = str(texto or "").strip().upper()
    texto = re.sub(r"[-\s]*V\d+$", "", texto)          # quita una versión al final
    m = re.fullmatch(r"(?:COT)?[-\s]*0*(\d+)", texto)
    return int(m.group(1)) if m and int(m.group(1)) > 0 else None


def interpretar_version(texto):
    """
    'v2' -> 2    '2' -> 2    2.0 -> 2    'COT-015-v2' -> 2
    Vacío -> None (quien llama decide si eso significa v1). Inválido -> 0.
    """
    if texto is None or (isinstance(texto, float) and texto != texto):   # NaN = celda vacía
        return None
    if isinstance(texto, (int, float)) and not isinstance(texto, bool):
        return int(texto) if float(texto).is_integer() and texto > 0 else 0
    texto = str(texto).strip().upper()
    if not texto:
        return None
    m = re.search(r"V(\d+)$", texto) or re.fullmatch(r"(\d+)", texto)
    return int(m.group(1)) if m and int(m.group(1)) > 0 else 0


def fecha_texto(f):
    """date -> '12/12/2026'. None -> ''."""
    return f.strftime("%d/%m/%Y") if f else ""


def leer_si_no(valor, por_defecto=False):
    """'sí', 'si', 'true', '1', 'verdadero' -> True. 'no', 'false', '0' -> False."""
    texto = str(valor or "").strip().lower()
    if texto in ("sí", "si", "s", "true", "verdadero", "1", "yes"):
        return True
    if texto in ("no", "n", "false", "falso", "0"):
        return False
    return por_defecto


# ----------------------------------------------------------------------
# Registro
# ----------------------------------------------------------------------
@dataclass
class FilaRegistro:
    """Una fila de la hoja Registro (una por versión)."""
    n_cotizacion: int
    version: int
    cliente: str
    fecha_emision: date
    validez_dias: int
    vence: date
    total: int
    estado: str             # VIGENTE, VENCIDA, ... o "Reemplazada por v2"
    observaciones: str = ""

    @property
    def numero(self):
        return numero_texto(self.n_cotizacion)

    @property
    def version_texto(self):
        return f"v{self.version}"


def agrupar_por_numero(cotizaciones):
    """{n_cotizacion: [versiones ordenadas de menor a mayor]}"""
    grupos = {}
    for c in cotizaciones:
        grupos.setdefault(c["n_cotizacion"], []).append(c)
    for versiones in grupos.values():
        versiones.sort(key=lambda c: c.get("version") or 1)
    return grupos


def _siguiente_version(cotizacion, versiones):
    """La versión que reemplazó a esta (la inmediatamente más nueva), o None."""
    v = cotizacion.get("version") or 1
    nuevas = [c.get("version") or 1 for c in versiones if (c.get("version") or 1) > v]
    return min(nuevas) if nuevas else None


def esta_vencida(cotizacion, hoy):
    """Vence el 12/12 = válida TODO el 12/12; vencida desde el 13/12."""
    vence = cotizacion.get("vence")
    return vence is not None and hoy > vence


def situacion(cotizacion, versiones, hoy):
    """
    Situación de una versión SIN mirar si fue aceptada o rechazada:
    (reemplazada_por o None, vencida True/False). La usa el Registro y la
    validación de aceptaciones.
    """
    return _siguiente_version(cotizacion, versiones), esta_vencida(cotizacion, hoy)


def estado_registro(cotizacion, versiones, hoy):
    """Estado que se muestra en el Registro para una versión (ver tabla arriba)."""
    estado = cotizacion.get("estado") or "pendiente"
    if estado == "aceptada":
        return ACEPTADA_FALTA_STOCK if cotizacion.get("falta_stock") else ACEPTADA
    if estado == "revision_ventas":
        return REVISION
    if estado == "rechazada":
        return RECHAZADA
    if cotizacion.get("vence") is None:
        return SIN_EMITIR      # todavía no tiene PDF (por ejemplo, porque tiene errores)
    reemplazada_por, vencida = situacion(cotizacion, versiones, hoy)
    if reemplazada_por:
        return f"{REEMPLAZADA} por v{reemplazada_por}"
    return VENCIDA if vencida else VIGENTE


def _observaciones(cotizacion, versiones, estado, hoy):
    """Texto de ayuda para el vendedor: por qué la versión está en ese estado."""
    v = cotizacion.get("version") or 1
    vence = cotizacion.get("vence")
    respuesta = cotizacion.get("fecha_respuesta")
    aceptada = next((c for c in versiones if c.get("estado") == "aceptada"), None)

    if estado == ACEPTADA:
        return f"Aceptada por el cliente el {fecha_texto(respuesta)}" if respuesta else ""
    if estado == ACEPTADA_FALTA_STOCK:
        # Solo aquí (uso interno): la columna observaciones de Cotizaciones sale en el PDF.
        partes = [f"Falta stock: {cotizacion['falta_stock']}",
                  "use «Registrar reposición» cuando llegue"]
        if respuesta:
            partes.append(f"aceptada el {fecha_texto(respuesta)}")
        return ". ".join(partes[:1]) + " (" + "; ".join(partes[1:]) + ")"
    if estado == REVISION:
        return motivo_revision(cotizacion, versiones, hoy) + " Revisar con Ventas."
    if estado == RECHAZADA:
        return ""
    if estado == SIN_EMITIR:
        return "Aún no tiene PDF: revise sus errores en «Procesar planilla»"

    partes = []
    if aceptada is not None and aceptada is not cotizacion:
        if respuesta:   # el cliente intentó aceptar esta versión y Ventas lo resolvió
            partes.append(f"Revisión resuelta: cliente aceptó v{aceptada.get('version') or 1}")
        else:
            partes.append(f"Cliente aceptó v{aceptada.get('version') or 1}")
    if estado.startswith(REEMPLAZADA) and vence:
        partes.append(f"Venció el {fecha_texto(vence)}" if esta_vencida(cotizacion, hoy)
                      else f"Aún dentro de plazo (hasta el {fecha_texto(vence)})")
    elif estado == VENCIDA and vence:
        partes.append(f"Venció el {fecha_texto(vence)}")
    elif estado == VIGENTE and vence:
        dias = (vence - hoy).days
        partes.append("Vence hoy" if dias == 0 else f"Vence en {dias} día{'s' if dias != 1 else ''}")
    return ". ".join(partes)


def motivo_revision(cotizacion, versiones, hoy):
    """
    Explica por qué una aceptación no se puede aplicar automáticamente:
    'COT-015 v1 fue reemplazada por v2 y venció el 12/12/2026.'
    """
    reemplazada_por, vencida = situacion(cotizacion, versiones, hoy)
    nombre = nombre_corto(*clave(cotizacion))
    vence = fecha_texto(cotizacion.get("vence"))
    if reemplazada_por and vencida:
        return f"{nombre} fue reemplazada por v{reemplazada_por} y venció el {vence}."
    if reemplazada_por:
        return f"{nombre} fue reemplazada por v{reemplazada_por} (aún dentro de plazo)."
    if vencida:
        return f"{nombre} venció el {vence}."
    return f"{nombre} requiere revisión."


def calcular_registro(cotizaciones, totales, hoy=None):
    """
    Arma las filas de la hoja Registro a partir de las cotizaciones leídas.

    totales: {(n, version): total en pesos}. Lo entrega quien llama, porque
             el total de una versión emitida sale de sus precios congelados.
    """
    hoy = hoy or date.today()
    filas = []
    for n, versiones in sorted(agrupar_por_numero(cotizaciones).items()):
        for c in versiones:
            estado = estado_registro(c, versiones, hoy)
            filas.append(FilaRegistro(
                n_cotizacion=n, version=c.get("version") or 1,
                cliente=c.get("razon_social") or "",
                fecha_emision=c.get("fecha"), validez_dias=c.get("validez_dias"),
                vence=c.get("vence"), total=totales.get(clave(c)),
                estado=estado, observaciones=_observaciones(c, versiones, estado, hoy),
            ))
    return filas


# ----------------------------------------------------------------------
# Registrar una aceptación
# ----------------------------------------------------------------------
ACEPTADA_OK = "aceptada"        # se marcó como Aceptada
A_REVISION = "revision"         # quedó Pendiente revisión Ventas (con alerta)
SIN_CAMBIOS = "error"           # no se pudo registrar (no existe, ya hay otra aceptada...)


@dataclass
class DecisionAceptacion:
    """
    Qué hacer cuando el cliente dice "acepto la COT-015 v1".

    tipo:     ACEPTADA_OK, A_REVISION o SIN_CAMBIOS
    mensaje:  texto para mostrarle al vendedor (con ⚠️ si es una alerta)
    cambios:  {(n, version): nuevo estado en Excel}. Vacío si no hay cambios.
    """
    tipo: str
    mensaje: str
    cambios: dict = field(default_factory=dict)

    @property
    def es_alerta(self):
        return self.tipo != ACEPTADA_OK


def evaluar_aceptacion(cotizaciones, n, version, hoy=None,
                       aceptar_reemplazada_vigente=ACEPTAR_REEMPLAZADA_VIGENTE_POR_DEFECTO):
    """
    Decide qué pasa al registrar que el cliente aceptó la versión 'version'
    de la cotización 'n'. No modifica nada: retorna una DecisionAceptacion.

    Reglas:
      - Solo puede haber UNA versión Aceptada por cotización.
      - Versión más reciente y vigente               -> Aceptada.
      - Versión reemplazada o vencida                -> Pendiente revisión Ventas
                                                        y alerta (no se acepta sola).
      - Reemplazada pero vigente, si la ferretería lo permite
        (aceptar_reemplazada_vigente=True)           -> Aceptada.
      - Al aceptar una versión, las otras que estaban en revisión vuelven a
        "pendiente" (el Registro las mostrará como Reemplazadas).
    """
    hoy = hoy or date.today()
    versiones = agrupar_por_numero(cotizaciones).get(n, [])
    nombre = nombre_corto(n, version)
    elegida = next((c for c in versiones if (c.get("version") or 1) == version), None)

    if not versiones:
        return DecisionAceptacion(SIN_CAMBIOS, f"No existe la cotización {numero_texto(n)}.")
    if elegida is None:
        existentes = ", ".join(f"v{c.get('version') or 1}" for c in versiones)
        return DecisionAceptacion(
            SIN_CAMBIOS, f"{numero_texto(n)} no tiene versión v{version}. "
                         f"Versiones existentes: {existentes}.")

    aceptada = next((c for c in versiones if c.get("estado") == "aceptada"), None)
    if aceptada is elegida:
        return DecisionAceptacion(SIN_CAMBIOS, f"{nombre} ya estaba registrada como Aceptada.")
    if aceptada is not None:
        return DecisionAceptacion(
            SIN_CAMBIOS, f"⚠️ {numero_texto(n)} ya tiene aceptada la v{aceptada.get('version') or 1}. "
                         "Solo puede haber una versión aceptada por cotización. Revisar con Ventas.")
    if elegida.get("estado") == "rechazada":
        return DecisionAceptacion(
            SIN_CAMBIOS, f"⚠️ {nombre} está marcada como rechazada. Si el cliente cambió de "
                         "opinión, cambie el estado en la hoja Cotizaciones y revise con Ventas.")
    if elegida.get("vence") is None:
        return DecisionAceptacion(
            SIN_CAMBIOS, f"{nombre} todavía no se ha emitido (no tiene PDF): no se puede "
                         "aceptar. Revise sus errores en «Procesar planilla».")

    reemplazada_por, vencida = situacion(elegida, versiones, hoy)
    se_puede = not vencida and (reemplazada_por is None or aceptar_reemplazada_vigente)

    if not se_puede:
        return DecisionAceptacion(
            A_REVISION, f"⚠️ {motivo_revision(elegida, versiones, hoy)} Revisar con Ventas.",
            cambios={(n, version): "revision_ventas"})

    cambios = {(n, version): "aceptada"}
    for c in versiones:   # las que estaban en revisión quedan resueltas
        if c is not elegida and c.get("estado") == "revision_ventas":
            cambios[clave(c)] = "pendiente"
    mensaje = f"✓ {nombre} quedó Aceptada."
    if reemplazada_por:
        mensaje += (f" Ojo: existe la v{reemplazada_por}, pero la regla de la ferretería "
                    "permite aceptar versiones reemplazadas que siguen vigentes.")
    return DecisionAceptacion(ACEPTADA_OK, mensaje, cambios)
