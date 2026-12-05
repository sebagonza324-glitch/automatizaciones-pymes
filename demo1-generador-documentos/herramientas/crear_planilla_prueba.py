"""
crear_planilla_prueba.py
------------------------
Crea pruebas/planilla_distribuidora.xlsx: una planilla de OTRO rubro (una
distribuidora de alimentos ficticia) con el mismo formato y las mismas hojas
que la planilla real, para probar que el programa la lee bien.

Está separada de datos/ (planilla de trabajo) y de salida/ (PDF reales): la
carpeta pruebas/ no se sube al repositorio y se puede borrar sin problema.

Errores puestos A PROPÓSITO en el Inventario:
    ACE-1L   precio vacío          (la cotización 2004 lo usa)
    ARR-1K   código repetido       (dos filas con precios distintos)
    AZU-1K   stock negativo (-5)   (la cotización 2003 lo usa)

Cotizaciones:
    2001 v1 aceptada   -> descuenta stock
    2002 v1 pendiente  -> OK
    2002 v2 pendiente  -> corrección de la 2002 (otra cantidad): versión escrita a mano
    2003 v1 pendiente  -> pide azúcar, que tiene stock negativo
    2004 v1 pendiente  -> pide aceite, que no tiene precio (error)
    2005 v1 rechazada  -> no hace nada

Uso (desde demo1-generador-documentos):
    python -m herramientas.crear_planilla_prueba
"""

import shutil
from datetime import date

from generador.config import CARPETA_DEMO
from generador.plantilla import FILA_CONFIG_ACEPTAR, crear_planilla
from herramientas.crear_planilla_ejemplo import _rut, crear_logo

CARPETA = CARPETA_DEMO / "pruebas"
PLANILLA = CARPETA / "planilla_distribuidora.xlsx"

EMPRESA = [
    ("razon_social", "Distribuidora Los Andes Ltda. (ficticia)", "Obligatorio."),
    ("rut", _rut(76891234), "Obligatorio. Con puntos y guion."),
    ("giro", "Venta al por mayor de alimentos y abarrotes", "Opcional."),
    ("direccion", "Camino Ejemplo 456, Rancagua", "Obligatorio."),
    ("telefono", "+56 72 234 5678", "Obligatorio."),
    ("email", "pedidos@losandes.example", "Obligatorio."),
    ("sitio_web", "", "Opcional. Vacío: no aparece en el PDF."),
    ("logo", "assets/logo.png", "Opcional. Ruta relativa a la carpeta de esta planilla."),
    ("validez_dias", 10, "Obligatorio. Días de validez de cada cotización."),
    ("condiciones_pago", "Pago a 30 días con orden de compra. Despacho sin costo sobre $150.000.",
     "Obligatorio."),
    FILA_CONFIG_ACEPTAR,
]

INVENTARIO = [
    # codigo, descripcion, unidad, precio con IVA, stock
    ("ARR-1K", "Arroz grado 1 (bolsa 1 kg)", "bolsa", 1590, 300),
    ("ARR-1K", "Arroz grado 2 (bolsa 1 kg)", "bolsa", 1290, 150),     # ERROR: código repetido
    ("FID-400", "Fideos spaghetti 400 g", "paquete", 990, 420),
    ("AZU-1K", "Azúcar granulada 1 kg", "bolsa", 1490, -5),           # ERROR: stock negativo
    ("ACE-1L", "Aceite vegetal 1 L", "botella", None, 180),           # ERROR: precio vacío
    ("HAR-1K", "Harina sin polvos 1 kg", "bolsa", 1190, 260),
    ("SAL-1K", "Sal fina 1 kg", "bolsa", 590, 200),
    ("LEC-1L", "Leche entera 1 L", "caja", 1150, 360),
    ("CAF-170", "Café instantáneo 170 g", "frasco", 5490, 60),
    ("TE-100", "Té negro (caja 100 bolsitas)", "caja", 2990, 80),
    ("ATU-170", "Atún lomitos en agua 170 g", "lata", 1890, 240),
    ("POR-500", "Porotos tórtola 500 g", "bolsa", 1690, 140),
    ("LEN-500", "Lentejas 500 g", "bolsa", 1590, 130),
    ("AVE-500", "Avena instantánea 500 g", "bolsa", 1390, 110),
    ("MER-250", "Mermelada de durazno 250 g", "frasco", 1790, 90),
    ("GAL-6", "Galletas de soda (pack 6)", "pack", 1990, 150),
    ("JUG-1L", "Jugo néctar naranja 1 L", "caja", 1290, 200),
    ("AGU-6", "Agua mineral sin gas 1,5 L (pack 6)", "pack", 4490, 75),
    ("DET-3L", "Detergente líquido 3 L", "botella", 6990, 40),
    ("PAP-4", "Papel higiénico doble hoja (pack 4)", "pack", 2490, 120),
]

COTIZACIONES = [
    # n, versión, fecha, rut, razón social, contacto, email, observaciones, estado
    (2001, 1, date(2026, 11, 28), _rut(76543210), "Minimarket Don Pepe SpA", "José Pérez",
     "jose@donpepe.example", "", "aceptada"),
    (2002, 1, date(2026, 12, 1), _rut(77111222), "Casino Escolar Santa Ana Ltda.", "Marta Rivas",
     "marta@santaana.example", "Entrega lunes en la mañana", "pendiente"),
    (2002, 2, date(2026, 12, 3), _rut(77111222), "Casino Escolar Santa Ana Ltda.", "Marta Rivas",
     "marta@santaana.example", "Corrige cantidades de la v1", "pendiente"),
    (2003, 1, date(2026, 12, 2), _rut(13579246), "Almacén La Esquina (particular)",
     "Rosa Muñoz", "rosa@ejemplo.cl", "Pide azúcar con stock negativo a propósito", "pendiente"),
    (2004, 1, date(2026, 12, 3), _rut(76222333), "Restaurante El Fogón SpA", "Carlos Díaz",
     "carlos@elfogon.example", "Pide aceite sin precio a propósito", "pendiente"),
    (2005, 1, date(2026, 12, 4), _rut(76444555), "Hostal Los Aromos Ltda.", "Paula Soto",
     "paula@aromos.example", "", "rechazada"),
]

DETALLE = [
    # n, versión, código, cantidad
    (2001, 1, "FID-400", 48), (2001, 1, "ATU-170", 24), (2001, 1, "LEC-1L", 36),
    (2002, 1, "ARR-1K", 50), (2002, 1, "POR-500", 30), (2002, 1, "LEN-500", 30),
    (2002, 1, "AVE-500", 20),
    (2002, 2, "ARR-1K", 60), (2002, 2, "POR-500", 25), (2002, 2, "LEN-500", 25),
    (2002, 2, "AVE-500", 20), (2002, 2, "MER-250", 12),
    (2003, 1, "AZU-1K", 10), (2003, 1, "CAF-170", 3), (2003, 1, "GAL-6", 6),
    (2004, 1, "ACE-1L", 12), (2004, 1, "HAR-1K", 20), (2004, 1, "SAL-1K", 10),
    (2005, 1, "AGU-6", 10), (2005, 1, "JUG-1L", 24),
]


def main():
    CARPETA.mkdir(exist_ok=True)
    columnas_cot = ["n_cotizacion", "version", "fecha", "rut_cliente", "razon_social",
                    "contacto", "email", "observaciones", "estado"]
    crear_planilla(
        PLANILLA,
        empresa=[dict(zip(("campo", "valor", "ayuda"), f)) for f in EMPRESA],
        inventario=[dict(zip(("codigo", "descripcion", "unidad", "precio_unitario_iva", "stock"),
                             p)) for p in INVENTARIO],
        cotizaciones=[dict(zip(columnas_cot, c)) for c in COTIZACIONES],
        detalle=[dict(zip(("n_cotizacion", "version", "codigo", "cantidad"), d))
                 for d in DETALLE],
    )
    assets = CARPETA / "assets"
    if assets.exists():
        shutil.rmtree(assets)
    assets.mkdir()
    crear_logo(assets / "logo.png", iniciales="LA", fondo="#2E6B30", borde="#F2C14E")
    print(f"Creado: {PLANILLA}")


if __name__ == "__main__":
    main()
