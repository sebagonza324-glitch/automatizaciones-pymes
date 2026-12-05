"""
inventario.py
-------------
Todo lo que conecta una cotización con el Inventario:

1. completar_items(): agrega descripción, unidad y precio a cada producto
   buscándolos en Inventario (nunca en las fórmulas de la hoja Detalle).
   Si la versión ya fue emitida, se usa su precio CONGELADO (precio_emitido):
   así la v1 conserva $5.000 aunque después el cemento suba a $5.400.

2. calcular_movimientos(): decide qué stock descontar o devolver según el
   estado de cada cotización. Reglas:

     estado      stock_descontado   acción
     ---------   ----------------   ---------------------------------------
     aceptada    vacío              DESCONTAR y anotar la fecha
     aceptada    con fecha          nada (ya se descontó: nunca dos veces)
     otro        con fecha          DEVOLVER y borrar la fecha
     otro        vacío              nada

   Stock insuficiente: se descuenta LO QUE HAY (el producto queda en 0) y
   lo que falta se anota en la columna falta_stock de Cotizaciones, por
   ejemplo "1 ESM-01". El Registro la muestra como "Aceptada – falta stock".
   El inventario nunca queda negativo.

   Si varias cotizaciones aceptadas piden el mismo producto, el stock se
   reparte por FECHA DE ACEPTACIÓN (fecha_respuesta): primero la que se
   aceptó antes. Con la misma fecha, gana el número (y versión) menor.

   Al devolver (una aceptada pasa a rechazada, por ejemplo), se devuelve
   solo lo que de verdad se descontó: lo pedido menos lo que faltaba.

   Cada cotización se identifica por (n_cotizacion, version): solo la
   versión Aceptada descuenta stock.

3. calcular_reposicion(): llegó mercadería de productos que faltaban. Se
   suma al stock y se completa lo que esperan las cotizaciones aceptadas,
   también por fecha de aceptación.

Este módulo no lee ni escribe Excel: solo calcula. escritura.py aplica los
cambios. Así se puede testear sin archivos.
"""

from dataclasses import dataclass, field
from datetime import date

from .versiones import clave


def completar_items(cotizacion, inventario):
    """
    Retorna los productos de la cotización con todos sus datos del Inventario.
    Supone que la cotización ya pasó las validaciones (códigos existen).

    Precio: el congelado de la versión (precio_emitido) si existe; si no
    (versión todavía no emitida), el precio actual del Inventario.
    """
    items = []
    for item in cotizacion["items"]:
        producto = inventario[item["codigo"]]
        congelado = item.get("precio_emitido")
        precio = congelado if _es_numero(congelado) else producto["precio_unitario_iva"]
        items.append({
            "codigo": producto["codigo"],
            "descripcion": producto["descripcion"],
            "unidad": producto["unidad"],
            "cantidad": item["cantidad"],
            "precio_unitario_iva": _entero_si_se_puede(precio),
        })
    return items


def _entero_si_se_puede(valor):
    """5000.0 -> 5000 (Excel devuelve los números como float)."""
    return int(valor) if _es_numero(valor) and float(valor).is_integer() else valor


def _cantidades_por_codigo(cotizacion):
    """Suma las cantidades por código (por si un código aparece en varias filas)."""
    total = {}
    for item in cotizacion["items"]:
        total[item["codigo"]] = total.get(item["codigo"], 0) + item["cantidad"]
    return total


# ----------------------------------------------------------------------
# Faltantes: "1 ESM-01; 2 PVC-110" <-> {"ESM-01": 1, "PVC-110": 2}
# Se separan con punto y coma porque la coma es el decimal: "2,5 CAB-1".
# ----------------------------------------------------------------------
def texto_faltantes(faltantes):
    """{"ESM-01": 1} -> "1 ESM-01". Vacío -> "" (no falta nada)."""
    return "; ".join(f"{_num(cantidad)} {codigo}"
                     for codigo, cantidad in faltantes.items() if cantidad > 0)


def leer_faltantes(texto):
    """
    "1 ESM-01; 2 PVC-110" -> {"ESM-01": 1, "PVC-110": 2}. Lo contrario de
    texto_faltantes(). Lo que no se entiende se ignora (la columna la
    escribe el programa, así que solo pasa si alguien la edita a mano).
    """
    faltantes = {}
    for parte in str(texto or "").split(";"):
        cantidad, _, codigo = parte.strip().partition(" ")
        try:
            numero = float(cantidad.replace(",", "."))
        except ValueError:
            continue
        if codigo.strip() and numero > 0:
            faltantes[codigo.strip().upper()] = int(numero) if numero.is_integer() else numero
    return faltantes


@dataclass
class Movimientos:
    """Resultado de calcular_movimientos() y calcular_reposicion()."""
    cambios_stock: dict = field(default_factory=dict)    # {codigo: +n o -n}
    marcas: dict = field(default_factory=dict)            # {(n, version): fecha o None}
    faltas: dict = field(default_factory=dict)            # {(n, version): {codigo: n}} ({} = nada)
    descontadas: list = field(default_factory=list)       # [(n, version)] descontadas
    devueltas: list = field(default_factory=list)         # [(n, version)] devueltas
    parciales: list = field(default_factory=list)         # [((n, version), mensaje)] falta stock
    completadas: list = field(default_factory=list)       # [(n, version)] reposición completa
    errores: list = field(default_factory=list)           # [((n, version), mensaje)]

    def hay_cambios(self):
        return bool(self.marcas or self.faltas or self.cambios_stock)


def fecha_aceptacion(cotizacion, hoy):
    """
    Cuándo se aceptó: fecha_respuesta (la anota "Registrar aceptación").
    Si se marcó 'aceptada' a mano en Excel no tiene fecha: se usa la del
    descuento, o hoy (el día en que el programa se entera).
    """
    return cotizacion.get("fecha_respuesta") or cotizacion.get("stock_descontado") or hoy


def _orden_aceptacion(hoy):
    """Orden para repartir el stock: fecha de aceptación, y después número y versión."""
    return lambda c: (fecha_aceptacion(c, hoy), clave(c))


class _Stock:
    """Stock disponible que se va actualizando mientras se calculan los movimientos."""

    def __init__(self, inventario, mov):
        self.mov = mov
        self.disponible = {codigo: p.get("stock") for codigo, p in inventario.items()}

    def hay(self, codigo):
        """Unidades disponibles (vacío, texto o negativo cuentan como 0)."""
        actual = self.disponible.get(codigo)
        return max(actual, 0) if _es_numero(actual) else 0

    def mover(self, codigo, cantidad):
        """Suma (cantidad > 0) o resta (cantidad < 0) unidades de un producto."""
        if cantidad == 0:
            return
        self.mov.cambios_stock[codigo] = self.mov.cambios_stock.get(codigo, 0) + cantidad
        actual = self.disponible.get(codigo)
        self.disponible[codigo] = (actual if _es_numero(actual) else 0) + cantidad


def calcular_movimientos(cotizaciones, inventario, hoy=None):
    """
    Calcula los movimientos de stock para cotizaciones YA VALIDADAS.
    'hoy' se puede fijar para los tests.
    """
    hoy = hoy or date.today()
    mov = Movimientos()
    stock = _Stock(inventario, mov)

    # 1) Primero las devoluciones: liberan stock que otras cotizaciones pueden usar.
    #    Se devuelve solo lo descontado: lo pedido menos lo que faltaba.
    for cot in cotizaciones:
        if cot["estado"] != "aceptada" and cot.get("stock_descontado"):
            faltaba = leer_faltantes(cot.get("falta_stock"))
            for codigo, cantidad in _cantidades_por_codigo(cot).items():
                stock.mover(codigo, cantidad - min(faltaba.get(codigo, 0), cantidad))
            mov.marcas[clave(cot)] = None
            if faltaba:
                mov.faltas[clave(cot)] = {}      # ya no espera reposición
            mov.devueltas.append(clave(cot))

    # 2) Después los descuentos, por fecha de aceptación (y número de cotización).
    por_descontar = [c for c in cotizaciones
                     if c["estado"] == "aceptada" and not c.get("stock_descontado")]
    for cot in sorted(por_descontar, key=_orden_aceptacion(hoy)):
        faltantes, sin_registro = {}, []
        for codigo, cantidad in _cantidades_por_codigo(cot).items():
            if not _es_numero(stock.disponible.get(codigo)):
                sin_registro.append(codigo)
            se_lleva = min(cantidad, stock.hay(codigo))
            stock.mover(codigo, -se_lleva)
            if cantidad > se_lleva:
                faltantes[codigo] = cantidad - se_lleva
        mov.marcas[clave(cot)] = hoy
        mov.faltas[clave(cot)] = faltantes
        mov.descontadas.append(clave(cot))
        if faltantes:
            mensaje = ("Aceptada con falta de stock: se descontó lo disponible y falta "
                       + texto_faltantes(faltantes))
            if sin_registro:
                mensaje += (f" ({', '.join(sin_registro)} no tenía stock registrado en "
                            "Inventario; se tomó como 0)")
            mov.parciales.append((clave(cot), mensaje))

    return mov


def calcular_reposicion(cotizaciones, inventario, llegadas, hoy=None):
    """
    Llegó mercadería: 'llegadas' = {codigo: unidades que llegaron}.

    Se suman al stock y con eso se completa lo que falta en las cotizaciones
    aceptadas que esperan esos productos, por fecha de aceptación. Si llega
    0 de un código, se usa el stock que ya hay (por ejemplo, porque las
    unidades ya se sumaron a mano en el Excel).

    Solo se completan los códigos de 'llegadas': el stock de otros
    productos no se toca.
    """
    hoy = hoy or date.today()
    mov = Movimientos()
    stock = _Stock(inventario, mov)
    for codigo, unidades in llegadas.items():
        stock.mover(codigo, unidades)

    esperando = [c for c in cotizaciones if c["estado"] == "aceptada"
                 and c.get("stock_descontado") and leer_faltantes(c.get("falta_stock"))]
    for cot in sorted(esperando, key=_orden_aceptacion(hoy)):
        faltantes = leer_faltantes(cot.get("falta_stock"))
        cambio = False
        for codigo in llegadas:
            if codigo not in faltantes:
                continue
            se_lleva = min(faltantes[codigo], stock.hay(codigo))
            if se_lleva:
                stock.mover(codigo, -se_lleva)
                faltantes[codigo] -= se_lleva
                cambio = True
        if cambio:
            faltantes = {c: n for c, n in faltantes.items() if n > 0}
            mov.faltas[clave(cot)] = faltantes
            if not faltantes:
                mov.completadas.append(clave(cot))
    return mov


def _es_numero(valor):
    """True si es int/float real (descarta None, texto y NaN; NaN != NaN)."""
    return (isinstance(valor, (int, float)) and not isinstance(valor, bool)
            and valor == valor)


def _num(valor):
    return str(int(valor)) if float(valor).is_integer() else str(valor).replace(".", ",")
