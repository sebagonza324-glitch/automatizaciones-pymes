"""
lectura.py
----------
Lee la planilla Excel y la convierte en estructuras simples de Python.

Este es (junto con escritura.py) el ÚNICO módulo que sabe que los datos
vienen de Excel. El resto del programa recibe datos ya limpios.

Hojas:
    - Empresa:       configuración (campo | valor | ayuda)
    - Inventario:    catálogo con precios y stock
    - Cotizaciones:  una fila por VERSIÓN de cotización (datos del cliente,
                     estado, vigencia y total emitido)
    - Detalle:       una fila por producto cotizado. Solo se leen
                     n_cotizacion, version, codigo, cantidad y precio_emitido:
                     las demás columnas son fórmulas para el usuario y el
                     programa NO las usa.

Cada cotización se identifica por (n_cotizacion, version). Una versión vacía
se lee como 1: así las planillas antiguas (sin versiones) siguen funcionando.
"""

from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

from .plantilla import letra_columna
from .validaciones import Problema
from .versiones import interpretar_version, nombre_corto

COLUMNAS_COTIZACIONES = [
    "n_cotizacion", "fecha", "rut_cliente", "razon_social", "contacto",
    "email", "observaciones", "estado", "stock_descontado",
]
# Columnas de versiones: si la planilla es antigua y no las tiene, se leen vacías.
OPCIONALES_COTIZACIONES = ["version", "validez_dias", "vence", "total", "fecha_respuesta",
                           "falta_stock"]
TEXTO_COTIZACIONES = ["rut_cliente", "razon_social", "contacto", "email", "observaciones", "estado",
                      "falta_stock"]

COLUMNAS_DETALLE = ["n_cotizacion", "codigo", "cantidad"]   # lo único que escribe el usuario
OPCIONALES_DETALLE = ["version", "precio_emitido"]
COLUMNAS_INVENTARIO = ["codigo", "descripcion", "unidad", "precio_unitario_iva", "stock"]


@dataclass
class Planilla:
    """Todo lo que se leyó de la planilla."""
    ruta: Path
    empresa: dict                       # {"razon_social": ..., "rut": ..., ...}
    inventario: dict                    # {"CEM-25": {codigo, descripcion, ...}, ...}
    cotizaciones: list                  # dicts con su lista "items" [{codigo, cantidad, fila}]
    advertencias: list = field(default_factory=list)   # problemas de filas sueltas
    filas_empresa: dict = field(default_factory=dict)  # {"rut": 3, ...} fila de cada campo

    @property
    def carpeta(self):
        """Carpeta de la planilla: las rutas de la hoja Empresa son relativas a ella."""
        return self.ruta.parent

    def ruta_logo(self):
        """Ruta del logo si está configurado Y el archivo existe; si no, None."""
        valor = self.empresa.get("logo", "")
        if not valor:
            return None
        ruta = self.carpeta / valor
        return ruta if ruta.is_file() else None


def _leer_hoja(ruta, nombre_hoja, columnas_requeridas, columnas_texto, opcionales=()):
    """
    Lee una hoja, verifica sus columnas y limpia las celdas de texto vacías.
    Las columnas 'opcionales' que no existan se agregan vacías.
    """
    try:
        df = pd.read_excel(ruta, sheet_name=nombre_hoja,
                           dtype={col: str for col in columnas_texto})
    except ValueError as e:
        if "Worksheet named" in str(e):
            raise ValueError(f"La planilla no tiene la hoja '{nombre_hoja}'") from e
        raise

    faltantes = [col for col in columnas_requeridas if col not in df.columns]
    if faltantes:
        raise ValueError(
            f"A la hoja '{nombre_hoja}' le faltan las columnas: {', '.join(faltantes)}"
        )
    for col in opcionales:
        if col not in df.columns:
            df[col] = None

    # Reemplazar NaN por "" SOLO en las columnas de texto y quitar espacios
    # sobrantes. Los números vacíos quedan como NaN para que validaciones.py
    # los detecte.
    for col in columnas_texto:
        df[col] = df[col].fillna("").astype(str).str.strip()
    return df


def _a_fecha(valor):
    """Timestamp de pandas -> date. Vacío -> None."""
    if pd.isna(valor) or valor == "":
        return None
    try:
        return pd.Timestamp(valor).date()
    except (ValueError, TypeError):
        return None


def _a_entero(valor):
    """1001.0 -> 1001. Vacío o texto -> None."""
    try:
        if pd.isna(valor):
            return None
        return int(float(valor))
    except (ValueError, TypeError):
        return None


def _a_numero(valor):
    """5000.0 -> 5000.0. Vacío o texto -> None."""
    try:
        if pd.isna(valor) or valor == "":
            return None
        return float(valor)
    except (ValueError, TypeError):
        return None


def _a_version(valor):
    """Celda de versión -> entero. Vacía = 1. Inválida = 0 (se avisa al leer)."""
    v = interpretar_version(valor)
    return 1 if v is None else v


def _leer_empresa(ruta):
    """
    Hoja Empresa (campo | valor | ayuda) -> (dict {campo: valor}, dict {campo: fila}).
    La fila sirve para decirle al usuario exactamente qué celda corregir.
    """
    df = _leer_hoja(ruta, "Empresa", ["campo", "valor"], ["campo", "valor"])
    valores, filas = {}, {}
    for fila_excel, (campo, valor) in enumerate(zip(df["campo"], df["valor"]), start=2):
        if campo:
            valores[campo] = valor
            filas[campo] = fila_excel
    return valores, filas


def _leer_inventario(ruta, advertencias):
    """Hoja Inventario -> dict {codigo: producto}. El código se guarda en MAYÚSCULAS."""
    df = _leer_hoja(ruta, "Inventario", COLUMNAS_INVENTARIO, ["codigo", "descripcion", "unidad"])
    inventario = {}
    for fila_excel, p in enumerate(df.to_dict("records"), start=2):
        codigo = p["codigo"].upper()
        if not codigo:
            continue
        if codigo in inventario:
            advertencias.append(Problema(
                f"El código {codigo} está repetido; se usa la primera aparición",
                celda=f"Inventario A{fila_excel}",
                ayuda="Cada código debe aparecer una sola vez. Borre o cambie esta fila."))
            continue
        p["codigo"] = codigo
        p["fila"] = fila_excel
        inventario[codigo] = p
    return inventario


def _leer_detalle(ruta, advertencias):
    """
    Hoja Detalle -> dict {(n_cotizacion, version): [ {codigo, cantidad,
    precio_emitido, fila}, ... ]}.

    La hoja trae cientos de filas con fórmulas pre-cargadas pero vacías:
    se descartan las filas donde el usuario no escribió nada.
    """
    df = _leer_hoja(ruta, "Detalle", COLUMNAS_DETALLE, ["codigo"], OPCIONALES_DETALLE)
    items = {}
    for fila_excel, d in enumerate(df.to_dict("records"), start=2):
        n = _a_entero(d["n_cotizacion"])
        tiene_cantidad = not pd.isna(d["cantidad"]) and d["cantidad"] != ""
        if n is None and not d["codigo"] and not tiene_cantidad:
            continue    # fila vacía
        if n is None:
            advertencias.append(Problema(
                "Tiene producto pero no n_cotizacion; se ignora",
                celda=f"Detalle A{fila_excel}",
                ayuda="Escriba el número de la cotización a la que pertenece este producto."))
            continue
        version = _a_version(d["version"])
        if version == 0:
            advertencias.append(Problema(
                f"Versión no válida ({d['version']}); se ignora esta fila",
                celda=f"Detalle {letra_columna('Detalle', 'version')}{fila_excel}",
                ayuda="La versión es un número entero (1, 2, 3...). Vacío significa 1."))
            continue
        items.setdefault((n, version), []).append({
            "codigo": d["codigo"].upper(), "cantidad": d["cantidad"],
            "precio_emitido": _a_numero(d["precio_emitido"]), "fila": fila_excel})
    return items


def leer_planilla(ruta):
    """Lee la planilla completa y retorna un objeto Planilla."""
    ruta = Path(ruta)
    advertencias = []
    empresa, filas_empresa = _leer_empresa(ruta)
    inventario = _leer_inventario(ruta, advertencias)
    items_por_cotizacion = _leer_detalle(ruta, advertencias)

    df_cot = _leer_hoja(ruta, "Cotizaciones", COLUMNAS_COTIZACIONES, TEXTO_COTIZACIONES,
                        OPCIONALES_COTIZACIONES)
    cotizaciones = []
    vistas = {}   # (n, version) -> fila, para detectar números repetidos
    for fila_excel, c in enumerate(df_cot.to_dict("records"), start=2):
        n = _a_entero(c["n_cotizacion"])
        if n is None:
            if c["rut_cliente"] or c["razon_social"]:
                advertencias.append(Problema(
                    "Tiene datos pero no n_cotizacion; se ignora",
                    celda=f"Cotizaciones A{fila_excel}",
                    ayuda="Escriba el número de la cotización."))
            continue
        version = _a_version(c["version"])
        if version == 0:
            advertencias.append(Problema(
                f"Versión no válida ({c['version']}); se ignora esta fila",
                celda=f"Cotizaciones {letra_columna('Cotizaciones', 'version')}{fila_excel}",
                ayuda="La versión es un número entero (1, 2, 3...). Vacío significa 1."))
            continue
        if (n, version) in vistas:
            # Antes esto pasaba en silencio: los productos quedaban en la primera fila.
            advertencias.append(Problema(
                f"{nombre_corto(n, version)} está repetida (ya aparece en la fila "
                f"{vistas[(n, version)]}); se ignora esta fila",
                celda=f"Cotizaciones A{fila_excel}",
                ayuda="Cada número + versión debe aparecer una sola vez. Para corregir una "
                      "cotización ya enviada, cree una versión nueva (version = 2, 3...)."))
            continue
        vistas[(n, version)] = fila_excel

        c["n_cotizacion"] = n
        c["version"] = version
        c["fila"] = fila_excel
        c["fecha"] = _a_fecha(c["fecha"])
        c["stock_descontado"] = _a_fecha(c["stock_descontado"])
        c["vence"] = _a_fecha(c["vence"])
        c["fecha_respuesta"] = _a_fecha(c["fecha_respuesta"])
        c["validez_dias"] = _a_entero(c["validez_dias"])
        c["total"] = _a_entero(c["total"])
        c["estado"] = c["estado"].lower() or "pendiente"   # vacío = pendiente
        c["items"] = items_por_cotizacion.pop((n, version), [])
        cotizaciones.append(c)

    # Productos cuyo n_cotizacion (y versión) no existe en la hoja Cotizaciones
    for (n, version), items in sorted(items_por_cotizacion.items()):
        advertencias.append(Problema(
            f"Hay productos para {nombre_corto(n, version)}, que no existe en Cotizaciones; "
            "se ignoran", celda=f"Detalle A{items[0]['fila']}",
            ayuda="Revise el número y la versión, o agregue la cotización en la hoja "
                  "Cotizaciones."))

    return Planilla(ruta, empresa, inventario, cotizaciones, advertencias, filas_empresa)


# Prueba rápida: python -m generador.lectura   (desde demo1-generador-documentos)
if __name__ == "__main__":
    from .config import PLANILLA_EJEMPLO
    p = leer_planilla(PLANILLA_EJEMPLO)
    print("Empresa:", p.empresa.get("razon_social"), "| logo:", p.ruta_logo())
    print("Inventario:", len(p.inventario), "productos")
    for c in p.cotizaciones:
        print(f"  {nombre_corto(c['n_cotizacion'], c['version'])} | {c['estado']:9} | {c['razon_social']} | "
              f"{[(i['codigo'], i['cantidad']) for i in c['items']]}")
    print("Advertencias:", p.advertencias)
