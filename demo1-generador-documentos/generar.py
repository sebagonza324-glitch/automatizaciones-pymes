"""
generar.py
----------
Versión de CONSOLA de "Procesar planilla" (la versión con ventana está en
app.py, pestaña "Procesar planilla"). Ambas usan generador/proceso.py, así
que hacen exactamente lo mismo; esta solo imprime el resultado como texto.

Sirve para automatizar (por ejemplo, programarla para que corra sola cada
mañana) o para usarla desde la terminal.

Uso:
    python generar.py                       -> usa datos/cotizaciones.xlsx
    python generar.py ruta/a/planilla.xlsx  -> usa otra planilla; sus PDF quedan en
                                               ruta/a/salida (no en la carpeta salida real)
"""

import sys
from pathlib import Path

from generador.config import CARPETA_SALIDA, preparar_planilla
from generador.proceso import procesar_planilla
from generador.registro import tabla_texto


def _titulo(texto):
    print(f"\n{texto}\n" + "-" * len(texto))


def _imprimir_avisos(avisos):
    for a in avisos:
        cotizacion = f"{a.codigo} · " if a.codigo else ""
        print(f"  {cotizacion}[{a.donde}] {a.mensaje}")
        if a.ayuda:
            print(f"      -> {a.ayuda}")


def main():
    sys.stdout.reconfigure(encoding="utf-8")   # tildes y ñ en la consola de Windows

    if len(sys.argv) > 1:
        # Otra planilla (por ejemplo, una de pruebas): sus PDF van a una carpeta
        # "salida" junto a ella, para no mezclarlos con los PDF reales.
        ruta = Path(sys.argv[1]).resolve()
        carpeta_salida = ruta.parent / "salida"
    else:
        ruta = preparar_planilla()
        carpeta_salida = CARPETA_SALIDA
    print(f"Planilla: {ruta}")
    try:
        res = procesar_planilla(ruta, carpeta_salida)
    except (FileNotFoundError, ValueError) as e:
        print(f"\nERROR: no se pudo leer la planilla: {e}")
        return 1

    if res.respaldo:
        print("La planilla se actualizó para usar versiones y Registro.")
        print(f"Copia de respaldo del original: {res.respaldo}")

    if res.planilla_bloqueada:
        _titulo("ERROR: la planilla está abierta en Excel. No se generó ningún PDF ni se "
                "guardó nada")
        print("  Cierre el archivo en Excel y vuelva a ejecutar este programa.")
        _imprimir_avisos([a for a in res.avisos if a.donde != "Planilla"])
        return 1

    if res.empresa_bloqueada:
        _titulo("ERROR en la hoja Empresa: no se generó ningún PDF ni se movió stock")
        _imprimir_avisos(res.avisos)
        return 1

    _titulo("PDF")
    for codigo, ruta_pdf in res.pdfs_nuevos:
        print(f"  [OK] {codigo} -> {ruta_pdf.name}")
    for codigo, _ in res.pdfs_existentes:
        print(f"  [--] {codigo}: ya generada, se mantiene la original")

    if res.descontadas or res.devueltas:
        _titulo("Stock")
        for codigo in res.descontadas:
            print(f"  [-] {codigo} aceptada: stock descontado")
        for codigo in res.devueltas:
            print(f"  [+] {codigo} ya no está aceptada: stock devuelto")

    print(f"\nResumen: {len(res.pdfs_nuevos)} PDF nuevos, "
          f"{len(res.cotizaciones_con_errores)} cotizaciones con errores, "
          f"{len(res.advertencias)} advertencias.")
    if res.errores:
        _titulo("Errores (corrija en la planilla y vuelva a procesar)")
        _imprimir_avisos(res.errores)
    if res.advertencias:
        _titulo("Advertencias (no impiden generar)")
        _imprimir_avisos(res.advertencias)

    if res.registro:
        _titulo("Registro de cotizaciones (hoja Registro)")
        print(tabla_texto(res.registro))

    print(f"\nLos PDF están en: {carpeta_salida}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
