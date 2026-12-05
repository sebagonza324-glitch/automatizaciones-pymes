"""
app.py
------
Programa de cotizaciones con tres pestañas:

  1. "Nueva cotización": formulario para el vendedor.
       - El RUT se valida MIENTRAS se escribe (verde = válido, rojo = inválido).
       - Si el cliente ya cotizó antes, sus datos se completan solos.
       - Los productos se eligen del Inventario (se ve el stock); solo se
         escribe la cantidad.
       - Al guardar: genera el PDF (COT-015-v1) y registra la cotización en
         el Excel como "pendiente", con número correlativo y su vigencia.
       - "Corregir cotización (nueva versión)": carga una cotización enviada
         y guarda la versión siguiente (COT-015-v2) sin tocar la anterior.

  2. "Procesar planilla": lo que hace generar.py, pero con una tabla ordenada
     de errores y advertencias que dice DÓNDE está cada problema (hoja y
     celda) y CÓMO corregirlo.

  3. "Registro y aceptaciones": todas las versiones con su estado al día de
     hoy (Vigente, Vencida, Reemplazada...) y el botón "Registrar aceptación",
     que valida la versión que aceptó el cliente antes de marcarla. Si no
     había stock suficiente queda "Aceptada – falta stock", y el botón
     "Registrar reposición" anota cuando llega la mercadería.

Uso:  python app.py   (o doble clic en Abrir_cotizaciones.bat)
      python app.py pruebas/planilla_distribuidora.xlsx   (abre otra planilla;
      sus PDF quedan en pruebas/salida y no se toca la planilla real)

Se usa tkinter, que viene incluido con Python: no hay que instalar nada y
se puede empaquetar como .exe.
"""

import os
import sys
import tkinter as tk
import traceback
from datetime import date, datetime
from pathlib import Path
from tkinter import messagebox, simpledialog, ttk

from generador.calculos import calcular_totales, formato_cantidad, formato_pesos, total_linea
from generador.config import CARPETA_SALIDA, preparar_planilla
from generador.escritura import asegurar_estructura, se_puede_escribir, siguiente_numero
from generador.inventario import completar_items
from generador.lectura import leer_planilla
from generador.operaciones import (actualizar_registro, crear_nueva_version, emitir_cotizacion,
                                   faltantes_de, registrar_aceptacion, registrar_reposicion)
from generador.pdf import nombre_archivo
from generador.plantilla import CAMPO_ACEPTAR_REEMPLAZADA, COLORES_ESTADO
from generador.proceso import ERROR, procesar_planilla
from generador.registro import calcular as calcular_registro
from generador.validaciones import formatear_rut, rut_es_valido, validar_empresa
from generador.versiones import (A_REVISION, ACEPTADA_OK, ACEPTAR_REEMPLAZADA_VIGENTE_POR_DEFECTO,
                                 clave, codigo_cotizacion, fecha_texto, interpretar_numero,
                                 interpretar_version, leer_si_no, nombre_corto, numero_texto)

VERDE = "#1E7B34"
ROJO = "#B3261E"
NARANJO = "#B45F06"
AZUL = "#1F4E78"
GRIS = "#666666"
SEPARADOR = " — "   # separa código y descripción en la lista de productos


def _es_numero(valor):
    """True si es int/float real: descarta None, texto y NaN (NaN != NaN)."""
    return (isinstance(valor, (int, float)) and not isinstance(valor, bool)
            and valor == valor)


def _abrir(ruta):
    """Abre un archivo o carpeta con el programa predeterminado de Windows."""
    try:
        os.startfile(ruta)
    except OSError as e:
        messagebox.showerror("No se pudo abrir", f"{ruta}\n\n{e}")


# ======================================================================
# Pestaña 1: Nueva cotización
# ======================================================================
class PestanaCotizacion(ttk.Frame):
    """Formulario de cotización. Hereda de ttk.Frame: 'self' ES la pestaña."""

    def __init__(self, master, planilla, al_guardar=None):
        super().__init__(master)
        self.items = []            # productos agregados: [{codigo, cantidad}]
        self.n_cotizacion = None
        # None = cotización nueva. Si se está corrigiendo una existente:
        # {"n": 15, "base": 1, "nueva": 2}
        self.corrigiendo = None
        self.al_guardar = al_guardar   # para que la ventana actualice el Registro
        self._cargar_datos(planilla)
        self._construir()
        self._nueva_cotizacion()

    # ------------------------------------------------------------------
    # Datos
    # ------------------------------------------------------------------
    def _cargar_datos(self, planilla):
        """Prepara el catálogo y los clientes conocidos a partir de la planilla."""
        self.planilla = planilla
        self.empresa = planilla.empresa
        self.inventario = planilla.inventario
        # Solo se ofrecen productos con precio y stock numéricos. Ojo: una celda
        # vacía llega como NaN, que ES un float; por eso se usa _es_numero().
        self.opciones = [
            f"{p['codigo']}{SEPARADOR}{p['descripcion']} "
            f"({formato_pesos(p['precio_unitario_iva'])} · stock {formato_cantidad(p['stock'])})"
            for p in self.inventario.values()
            if _es_numero(p.get("precio_unitario_iva")) and _es_numero(p.get("stock"))
        ]
        # Clientes conocidos, por RUT (queda la cotización más reciente).
        self.clientes = {}
        for c in planilla.cotizaciones:
            rut = formatear_rut(c["rut_cliente"])
            if rut:
                self.clientes[rut] = c

    def recargar(self, planilla):
        """
        Vuelve a leer la planilla (por ejemplo, si alguien cambió precios o
        stock en Excel, o si "Procesar planilla" movió el stock). Conserva los
        productos que el vendedor ya agregó, si siguen existiendo.
        """
        self._cargar_datos(planilla)
        self.combo["values"] = self.opciones
        self.lbl_empresa.config(text=self.empresa.get("razon_social", ""))
        self.lbl_validez.config(text=self._texto_validez())
        self.items = [i for i in self.items if i["codigo"] in self.inventario]
        if not self.items and not self.corrigiendo:
            self.n_cotizacion = siguiente_numero(self.planilla.ruta)
            self._actualizar_numero()
        self._refrescar_tabla()

    # ------------------------------------------------------------------
    # Construcción
    # ------------------------------------------------------------------
    def _construir(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)   # la sección de productos crece con la ventana
        self._construir_encabezado().grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 4))
        self._construir_cliente().grid(row=1, column=0, sticky="ew", padx=14, pady=6)
        self._construir_productos().grid(row=2, column=0, sticky="nsew", padx=14, pady=6)
        self._construir_pie().grid(row=3, column=0, sticky="ew", padx=14, pady=(4, 12))

    def _construir_encabezado(self):
        marco = ttk.Frame(self)
        self.lbl_empresa = ttk.Label(marco, text=self.empresa.get("razon_social", ""),
                                     style="Titulo.TLabel")
        self.lbl_empresa.pack(side="left")
        self.lbl_numero = ttk.Label(marco, font=("Segoe UI", 10))
        self.lbl_numero.pack(side="right")
        return marco

    def _construir_cliente(self):
        marco = ttk.LabelFrame(self, text=" Cliente ", padding=10)
        marco.columnconfigure(1, weight=1)
        marco.columnconfigure(3, weight=1)

        # RUT + mensaje de validación en vivo, en un mismo sub-marco para que
        # el mensaje quede justo al lado del campo.
        ttk.Label(marco, text="RUT *").grid(row=0, column=0, sticky="w")
        fila_rut = ttk.Frame(marco)
        fila_rut.grid(row=0, column=1, columnspan=3, sticky="ew", padx=(6, 0))
        self.var_rut = tk.StringVar()
        self.entrada_rut = ttk.Entry(fila_rut, textvariable=self.var_rut, width=18)
        self.entradas_cliente = [self.entrada_rut]   # se bloquean al corregir una versión
        self.entrada_rut.pack(side="left")
        self.entrada_rut.bind("<KeyRelease>", self._al_escribir_rut)
        self.entrada_rut.bind("<FocusOut>", self._al_salir_rut)
        self.lbl_estado_rut = tk.Label(fila_rut, text="", anchor="w")
        self.lbl_estado_rut.pack(side="left", padx=(10, 0))

        self.var_razon = tk.StringVar()
        self.var_contacto = tk.StringVar()
        self.var_email = tk.StringVar()
        self.var_obs = tk.StringVar()

        def campo(texto, var, fila, col, columnspan=1):
            ttk.Label(marco, text=texto).grid(row=fila, column=col, sticky="w", pady=(8, 0))
            entrada = ttk.Entry(marco, textvariable=var)
            entrada.grid(row=fila, column=col + 1, columnspan=columnspan, sticky="ew",
                         padx=(6, 12), pady=(8, 0))
            return entrada

        # Una versión nueva es para el MISMO cliente: RUT y razón social se bloquean.
        self.entradas_cliente.append(campo("Razón social *", self.var_razon, 1, 0, columnspan=3))
        campo("Contacto", self.var_contacto, 2, 0)
        campo("Email", self.var_email, 2, 2)
        campo("Observaciones", self.var_obs, 3, 0, columnspan=3)
        return marco

    def _construir_productos(self):
        marco = ttk.LabelFrame(self, text=" Productos ", padding=10)
        marco.columnconfigure(0, weight=1)
        marco.rowconfigure(2, weight=1)

        # Fila de ingreso: buscador del Inventario + cantidad + botón
        fila = ttk.Frame(marco)
        fila.grid(row=0, column=0, sticky="ew")
        fila.columnconfigure(1, weight=1)

        ttk.Label(fila, text="Producto").grid(row=0, column=0, sticky="w")
        self.var_producto = tk.StringVar()
        self.combo = ttk.Combobox(fila, textvariable=self.var_producto, values=self.opciones)
        self.combo.grid(row=0, column=1, sticky="ew", padx=6)
        self.combo.bind("<KeyRelease>", self._filtrar_catalogo)
        self.combo.bind("<Return>", lambda e: self.entrada_cantidad.focus_set())

        ttk.Label(fila, text="Cantidad").grid(row=0, column=2, padx=(8, 0))
        self.var_cantidad = tk.StringVar()
        self.entrada_cantidad = ttk.Entry(fila, textvariable=self.var_cantidad, width=8)
        self.entrada_cantidad.grid(row=0, column=3, padx=6)
        self.entrada_cantidad.bind("<Return>", lambda e: self._agregar_producto())

        ttk.Button(fila, text="Agregar", command=self._agregar_producto).grid(row=0, column=4)

        # Mensajes: errores en rojo, advertencias de stock en naranjo
        self.lbl_mensaje = tk.Label(marco, text="", anchor="w")
        self.lbl_mensaje.grid(row=1, column=0, sticky="ew", pady=(4, 2))

        columnas = {
            "codigo": ("Código", 80, "w"),
            "descripcion": ("Descripción", 290, "w"),
            "unidad": ("Unidad", 65, "w"),
            "cantidad": ("Cant.", 55, "e"),
            "stock": ("Stock", 55, "e"),
            "precio": ("Precio unit.", 95, "e"),
            "total": ("Total", 105, "e"),
        }
        self.tabla = ttk.Treeview(marco, columns=list(columnas), show="headings", height=8)
        for clave, (titulo, ancho, alineacion) in columnas.items():
            self.tabla.heading(clave, text=titulo, anchor=alineacion)
            self.tabla.column(clave, width=ancho, anchor=alineacion,
                              stretch=(clave == "descripcion"))
        self.tabla.tag_configure("sin_stock", foreground=NARANJO)
        self.tabla.grid(row=2, column=0, sticky="nsew")
        self.tabla.bind("<Delete>", lambda e: self._quitar_producto())

        barra = ttk.Scrollbar(marco, orient="vertical", command=self.tabla.yview)
        barra.grid(row=2, column=1, sticky="ns")
        self.tabla.configure(yscrollcommand=barra.set)

        abajo = ttk.Frame(marco)
        abajo.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        ttk.Button(abajo, text="Quitar seleccionado", command=self._quitar_producto).pack(side="left")

        # Totales: grilla de 2 columnas (etiqueta | monto), alineadas a la derecha
        totales = ttk.Frame(abajo)
        totales.pack(side="right")
        self.lbl_neto = ttk.Label(totales, anchor="e", width=12)
        self.lbl_iva = ttk.Label(totales, anchor="e", width=12)
        self.lbl_total = ttk.Label(totales, anchor="e", width=12, style="Total.TLabel")
        for fila_t, (texto, lbl) in enumerate((("Subtotal neto", self.lbl_neto),
                                               ("IVA (19%)", self.lbl_iva),
                                               ("TOTAL", self.lbl_total))):
            estilo_etiqueta = "Total.TLabel" if texto == "TOTAL" else "TLabel"
            ttk.Label(totales, text=texto, style=estilo_etiqueta).grid(
                row=fila_t, column=0, sticky="e", padx=(0, 12))
            lbl.grid(row=fila_t, column=1, sticky="e")
        return marco

    def _texto_validez(self):
        return f"días   (hoja Empresa: {self.empresa.get('validez_dias', '')})   ·   * obligatorio"

    def _vigencia_empresa(self):
        try:
            return str(int(float(self.empresa.get("validez_dias", ""))))
        except ValueError:
            return ""

    def _construir_pie(self):
        marco = ttk.Frame(self)
        # Vigencia de ESTA cotización (por defecto, la de la hoja Empresa)
        ttk.Label(marco, text="Vigencia").pack(side="left")
        self.var_vigencia = tk.StringVar(value=self._vigencia_empresa())
        ttk.Spinbox(marco, from_=1, to=365, width=5,
                    textvariable=self.var_vigencia).pack(side="left", padx=6)
        self.lbl_validez = ttk.Label(marco, text=self._texto_validez(), foreground=GRIS)
        self.lbl_validez.pack(side="left")

        self.btn_guardar = ttk.Button(marco, text="Guardar y generar PDF",
                                      style="Principal.TButton", command=self._guardar)
        self.btn_guardar.pack(side="right")
        ttk.Button(marco, text="Limpiar", command=self._limpiar).pack(side="right", padx=8)
        ttk.Button(marco, text="Corregir cotización (nueva versión)…",
                   command=self._preguntar_que_corregir).pack(side="right")
        return marco

    # ------------------------------------------------------------------
    # Cliente: validación del RUT en vivo y autocompletado
    # ------------------------------------------------------------------
    def _al_escribir_rut(self, _evento=None):
        rut = self.var_rut.get().strip()
        if not rut:
            self.lbl_estado_rut.config(text="")
            return

        if not rut_es_valido(rut):
            # Mientras no haya guion, probablemente todavía está escribiendo.
            if "-" not in rut:
                self.lbl_estado_rut.config(text="Escriba el RUT con guion: 12.345.678-9", fg=GRIS)
            else:
                self.lbl_estado_rut.config(text="✗ RUT inválido. Revise los números y el "
                                                "dígito verificador e intente nuevamente.",
                                           fg=ROJO)
            return

        cliente = self.clientes.get(formatear_rut(rut))
        if cliente:
            # Completar solo los campos vacíos, para no borrar lo que ya escribió.
            for var, clave in ((self.var_razon, "razon_social"),
                               (self.var_contacto, "contacto"),
                               (self.var_email, "email")):
                if not var.get().strip():
                    var.set(cliente.get(clave, ""))
            self.lbl_estado_rut.config(text="✓ Cliente registrado: datos completados", fg=VERDE)
        else:
            self.lbl_estado_rut.config(text="✓ RUT válido (cliente nuevo)", fg=VERDE)

    def _al_salir_rut(self, _evento=None):
        """Al salir del campo, dejar el RUT en formato estándar 12.345.678-9."""
        formateado = formatear_rut(self.var_rut.get())
        if formateado:
            self.var_rut.set(formateado)

    # ------------------------------------------------------------------
    # Productos
    # ------------------------------------------------------------------
    def _filtrar_catalogo(self, evento=None):
        """Mientras se escribe, la lista muestra solo lo que coincide."""
        if evento is not None and evento.keysym in ("Up", "Down", "Return", "Escape", "Tab"):
            return
        texto = self.var_producto.get().strip().lower()
        self.combo["values"] = [o for o in self.opciones if texto in o.lower()] or self.opciones

    def _producto_elegido(self):
        """Interpreta lo escrito en el buscador. Retorna el producto o None."""
        texto = self.var_producto.get().strip()
        if not texto:
            return None
        codigo = texto.split(SEPARADOR)[0].strip().upper()
        if codigo in self.inventario:
            return self.inventario[codigo]
        # Si escribió parte del nombre y hay UNA sola coincidencia, usar esa.
        coincidencias = [o for o in self.opciones if texto.lower() in o.lower()]
        if len(coincidencias) == 1:
            return self.inventario[coincidencias[0].split(SEPARADOR)[0].upper()]
        return None

    def _mensaje(self, texto, color=ROJO):
        self.lbl_mensaje.config(text=texto, fg=color)

    def _agregar_producto(self):
        producto = self._producto_elegido()
        if producto is None:
            texto = self.var_producto.get().strip().lower()
            n = sum(texto in o.lower() for o in self.opciones) if texto else 0
            if n > 1:
                self._mensaje(f"Hay {n} productos que coinciden con «{texto}». Elija uno de la lista.")
            else:
                self._mensaje("Elija un producto de la lista "
                              "(puede buscar escribiendo parte del nombre).")
            self._filtrar_catalogo()
            self.combo.focus_set()
            return

        try:
            cantidad = float(self.var_cantidad.get().replace(",", "."))
        except ValueError:
            cantidad = 0
        if cantidad <= 0:
            self._mensaje("La cantidad debe ser un número mayor que 0.")
            self.entrada_cantidad.focus_set()
            return
        if cantidad.is_integer():
            cantidad = int(cantidad)

        # Si el producto ya está en la lista, se suma la cantidad.
        for item in self.items:
            if item["codigo"] == producto["codigo"]:
                item["cantidad"] += cantidad
                total_pedido = item["cantidad"]
                break
        else:
            self.items.append({"codigo": producto["codigo"], "cantidad": cantidad})
            total_pedido = cantidad

        # Advertencia (no error) si se cotiza más que el stock.
        stock = producto["stock"]
        if total_pedido > stock:
            self._mensaje(f"⚠ {producto['codigo']}: se cotizan {formato_cantidad(total_pedido)} "
                          f"y hay {formato_cantidad(stock)} en stock. Se puede cotizar igual.",
                          NARANJO)
        else:
            self._mensaje("")

        self.var_producto.set("")
        self.var_cantidad.set("")
        self.combo["values"] = self.opciones
        self._refrescar_tabla()
        self.combo.focus_set()

    def _quitar_producto(self):
        seleccion = self.tabla.selection()
        if not seleccion:
            return
        codigos = {self.tabla.item(s, "values")[0] for s in seleccion}
        self.items = [i for i in self.items if i["codigo"] not in codigos]
        self._refrescar_tabla()

    def _items_completos(self):
        """Productos con descripción y precio tomados del Inventario."""
        return completar_items({"items": self.items}, self.inventario)

    def _refrescar_tabla(self):
        """Redibuja la tabla y los totales a partir de self.items."""
        self.tabla.delete(*self.tabla.get_children())
        completos = self._items_completos()
        for item in completos:
            stock = self.inventario[item["codigo"]]["stock"]
            self.tabla.insert("", "end", values=(
                item["codigo"], item["descripcion"], item["unidad"],
                formato_cantidad(item["cantidad"]), formato_cantidad(stock),
                formato_pesos(item["precio_unitario_iva"]),
                formato_pesos(total_linea(item)),
            ), tags=("sin_stock",) if item["cantidad"] > stock else ())
        t = calcular_totales(completos)
        self.lbl_neto.config(text=formato_pesos(t["neto"]))
        self.lbl_iva.config(text=formato_pesos(t["iva"]))
        self.lbl_total.config(text=formato_pesos(t["total"]))

    # ------------------------------------------------------------------
    # Guardar
    # ------------------------------------------------------------------
    def _vigencia(self):
        """Días de vigencia escritos en pantalla, o None si no es un entero > 0."""
        try:
            dias = int(self.var_vigencia.get().strip())
        except ValueError:
            return None
        return dias if dias > 0 else None

    def _armar_cotizacion(self):
        """Junta lo que hay en pantalla en el mismo formato que lee lectura.py."""
        return {
            "n_cotizacion": self.n_cotizacion,
            "version": 1,
            "validez_dias": self._vigencia(),
            "fecha": date.today(),
            "rut_cliente": formatear_rut(self.var_rut.get()) or self.var_rut.get().strip(),
            "razon_social": self.var_razon.get().strip(),
            "contacto": self.var_contacto.get().strip(),
            "email": self.var_email.get().strip(),
            "observaciones": self.var_obs.get().strip(),
            "estado": "pendiente",
            "items": [dict(i) for i in self.items],   # solo código y cantidad
        }

    def _guardar(self):
        errores_empresa, _ = validar_empresa(self.empresa, self.planilla.carpeta)
        if errores_empresa:
            messagebox.showwarning(
                "Revise la hoja Empresa",
                "No se pueden generar cotizaciones hasta completar la hoja Empresa:\n\n• "
                + "\n• ".join(errores_empresa)
                + "\n\nVea el detalle en la pestaña «Procesar planilla».")
            return

        if self._vigencia() is None:
            messagebox.showwarning("Revise la vigencia",
                                   "La vigencia debe ser un número entero de días mayor que 0.")
            return

        # Ambas operaciones validan, congelan precios y vigencia, generan el
        # PDF (sin sobrescribir nunca uno existente), guardan en Excel y
        # actualizan la hoja Registro. Si algo falla, no dejan nada a medias.
        if self.corrigiendo:
            res = crear_nueva_version(
                self.planilla.ruta, self.corrigiendo["n"], CARPETA_SALIDA,
                items=[dict(i) for i in self.items], validez_dias=self._vigencia(),
                observaciones=self.var_obs.get().strip(),
                contacto=self.var_contacto.get().strip(), email=self.var_email.get().strip())
        else:
            res = emitir_cotizacion(self.planilla.ruta, self._armar_cotizacion(), CARPETA_SALIDA)
        if not res.ok:
            messagebox.showwarning("Revise la cotización",
                                   "No se guardó. Corrija lo siguiente:\n\n• "
                                   + "\n• ".join(res.errores))
            return

        cot = res.cotizacion
        self.clientes[cot["rut_cliente"]] = cot
        reemplaza = (f"\nLa v{self.corrigiendo['base']} queda como «Reemplazada por "
                     f"v{cot['version']}» en el Registro; su PDF no se modifica."
                     if self.corrigiendo else "")
        aviso = (("\n\nAdvertencias:\n• " + "\n• ".join(res.advertencias))
                 if res.advertencias else "")
        if self.al_guardar:
            self.al_guardar()
        if messagebox.askyesno("Cotización guardada",
                               f"Cotización {res.codigo} guardada como pendiente.\n"
                               f"Válida hasta el {cot['vence']:%d/%m/%Y}.{reemplaza}\n\n"
                               f"PDF: {res.ruta_pdf.name}{aviso}\n\n¿Desea abrir el PDF?"):
            _abrir(res.ruta_pdf)
        self._nueva_cotizacion()

    # ------------------------------------------------------------------
    # Corregir una cotización ya enviada (versión nueva)
    # ------------------------------------------------------------------
    def _preguntar_que_corregir(self):
        texto = simpledialog.askstring(
            "Corregir cotización",
            "¿Qué cotización quiere corregir?\n(por ejemplo COT-015 o 15)", parent=self)
        if texto is None:
            return
        n = interpretar_numero(texto)
        if n is None:
            messagebox.showwarning("Corregir cotización", f"No se entiende el número «{texto}».")
            return
        self.cargar_para_corregir(n)

    def cargar_para_corregir(self, n):
        """
        Carga en el formulario la ÚLTIMA versión de la cotización 'n' para
        crear la siguiente. El cliente queda bloqueado (es el mismo); se pueden
        cambiar productos, cantidades, vigencia y observaciones. Los precios
        son los ACTUALES del Inventario.
        """
        if self.items and not messagebox.askyesno(
                "Corregir cotización", "Hay una cotización sin guardar en el formulario. "
                                       "¿Descartarla?"):
            return
        versiones = sorted((c for c in self.planilla.cotizaciones if c["n_cotizacion"] == n),
                           key=lambda c: c["version"])
        if not versiones:
            messagebox.showwarning("Corregir cotización", f"No existe la cotización "
                                                          f"{numero_texto(n)}.")
            return
        aceptada = next((c for c in versiones if c["estado"] == "aceptada"), None)
        if aceptada:
            messagebox.showwarning(
                "Corregir cotización",
                f"{numero_texto(n)} v{aceptada['version']} ya fue aceptada por el cliente: no "
                "se puede crear otra versión. Si hay que cambiar algo, haga una cotización nueva.")
            return

        base = versiones[-1]
        self._nueva_cotizacion()
        self.corrigiendo = {"n": n, "base": base["version"], "nueva": base["version"] + 1}
        self.n_cotizacion = n
        self.var_rut.set(base["rut_cliente"])
        self.var_razon.set(base["razon_social"])
        self.var_contacto.set(base["contacto"])
        self.var_email.set(base["email"])
        self.var_obs.set(base["observaciones"])
        self.var_vigencia.set(str(base.get("validez_dias") or self._vigencia_empresa()))
        self.items = [{"codigo": i["codigo"], "cantidad": i["cantidad"]}
                      for i in base["items"] if i["codigo"] in self.inventario]
        for entrada in self.entradas_cliente:
            entrada.state(["readonly"])
        self.lbl_estado_rut.config(text="Corrección: el cliente no cambia", fg=GRIS)
        self._actualizar_numero()
        self._refrescar_tabla()
        self._mensaje(f"Corrigiendo {numero_texto(n)} v{base['version']}: cambie productos o "
                      "cantidades. Los precios son los actuales del Inventario.", AZUL)
        self.combo.focus_set()

    def _limpiar(self):
        if self.items and not messagebox.askyesno(
                "Limpiar", "¿Borrar los datos de esta cotización sin guardar?"):
            return
        self._nueva_cotizacion()

    def _actualizar_numero(self):
        if self.corrigiendo:
            c = self.corrigiendo
            self.lbl_numero.config(
                text=f"Nueva versión {codigo_cotizacion(c['n'], c['nueva'])} (corrige la "
                     f"v{c['base']})   ·   {date.today():%d/%m/%Y}", foreground=NARANJO)
            self.btn_guardar.config(text=f"Guardar v{c['nueva']} y generar PDF")
        else:
            self.lbl_numero.config(
                text=f"Cotización {codigo_cotizacion(self.n_cotizacion, 1)}   ·   "
                     f"{date.today():%d/%m/%Y}", foreground="")
            self.btn_guardar.config(text="Guardar y generar PDF")

    def _nueva_cotizacion(self):
        """Deja el formulario en blanco con el siguiente número correlativo."""
        self.corrigiendo = None
        for entrada in self.entradas_cliente:
            entrada.state(["!readonly"])
        self.var_vigencia.set(self._vigencia_empresa())
        self.n_cotizacion = siguiente_numero(self.planilla.ruta)
        self._actualizar_numero()
        for var in (self.var_rut, self.var_razon, self.var_contacto, self.var_email,
                    self.var_obs, self.var_producto, self.var_cantidad):
            var.set("")
        self.lbl_estado_rut.config(text="")
        self._mensaje("")
        self.items = []
        self._refrescar_tabla()
        self.entrada_rut.focus_set()


# ======================================================================
# Pestaña 2: Procesar planilla
# ======================================================================
class PestanaProcesar(ttk.Frame):
    """Procesa la planilla y muestra el resultado ordenado en tablas."""

    def __init__(self, master, ruta_planilla, al_terminar=None):
        super().__init__(master)
        self.ruta = ruta_planilla
        self.al_terminar = al_terminar      # función a llamar después de procesar
        self.avisos_por_fila = {}           # id de fila de la tabla -> Aviso
        self.pdf_por_fila = {}              # id de fila de la tabla -> ruta del PDF
        self._construir()

    def _construir(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(3, weight=3)      # tabla de problemas
        self.rowconfigure(6, weight=1)      # tabla de PDF y stock

        # --- Barra de botones ---
        barra = ttk.Frame(self)
        barra.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 6))
        ttk.Button(barra, text="▶  Procesar planilla", style="Principal.TButton",
                   command=self.procesar).pack(side="left")
        ttk.Button(barra, text="Abrir planilla", command=lambda: _abrir(self.ruta)).pack(
            side="left", padx=(10, 0))
        ttk.Button(barra, text="Abrir carpeta de PDF",
                   command=lambda: _abrir(CARPETA_SALIDA)).pack(side="left", padx=(6, 0))
        # Solo carpeta\archivo: la ruta completa no cabe (está en el botón "Abrir planilla").
        ttk.Label(barra, text=f"Planilla: {self.ruta.parent.name}\\{self.ruta.name}",
                  foreground=GRIS).pack(side="right")

        # --- Tarjetas de resumen ---
        tarjetas = ttk.Frame(self)
        tarjetas.grid(row=1, column=0, sticky="ew", padx=14, pady=4)
        self.tarjetas = {}
        for i, (clave, titulo, color) in enumerate((
                ("pdf", "PDF nuevos", VERDE), ("errores", "Cotizaciones con errores", ROJO),
                ("advertencias", "Advertencias", NARANJO), ("stock", "Movimientos de stock", AZUL))):
            tarjetas.columnconfigure(i, weight=1)
            marco = tk.Frame(tarjetas, bg="white", highlightthickness=1,
                             highlightbackground="#D0D7DE")
            marco.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 8, 0))
            numero = tk.Label(marco, text="–", font=("Segoe UI", 20, "bold"), fg=color, bg="white")
            numero.pack(anchor="w", padx=12, pady=(6, 0))
            tk.Label(marco, text=titulo, fg=GRIS, bg="white").pack(anchor="w", padx=12, pady=(0, 8))
            self.tarjetas[clave] = numero

        # --- Mensaje general ---
        self.lbl_estado = tk.Label(self, text="Presione «Procesar planilla» para generar los PDF "
                                              "nuevos, mover el stock y revisar errores.",
                                   anchor="w", fg=GRIS, font=("Segoe UI", 10))
        self.lbl_estado.grid(row=2, column=0, sticky="ew", padx=14, pady=(6, 2))

        # --- Tabla de problemas ---
        marco = ttk.LabelFrame(self, text=" Errores y advertencias ", padding=8)
        marco.grid(row=3, column=0, sticky="nsew", padx=14, pady=4)
        marco.columnconfigure(0, weight=1)
        marco.rowconfigure(0, weight=1)
        columnas = {
            "tipo": ("Tipo", 95, "w"), "n": ("Cotización", 100, "center"),
            "cliente": ("Cliente", 190, "w"), "donde": ("Dónde", 120, "w"),
            "problema": ("Problema", 420, "w"),
        }
        self.tabla_avisos = ttk.Treeview(marco, columns=list(columnas), show="headings", height=8)
        for clave, (titulo, ancho, alin) in columnas.items():
            self.tabla_avisos.heading(clave, text=titulo, anchor=alin)
            self.tabla_avisos.column(clave, width=ancho, anchor=alin,
                                     stretch=(clave == "problema"))
        self.tabla_avisos.tag_configure(ERROR, foreground=ROJO)
        self.tabla_avisos.tag_configure("advertencia", foreground=NARANJO)
        self.tabla_avisos.grid(row=0, column=0, sticky="nsew")
        self.tabla_avisos.bind("<<TreeviewSelect>>", self._mostrar_detalle)
        barra_y = ttk.Scrollbar(marco, orient="vertical", command=self.tabla_avisos.yview)
        barra_y.grid(row=0, column=1, sticky="ns")
        self.tabla_avisos.configure(yscrollcommand=barra_y.set)

        # --- Detalle del problema seleccionado ---
        self.lbl_detalle = tk.Label(self, text="Seleccione un problema para ver cómo corregirlo.",
                                    anchor="w", justify="left", fg=GRIS, wraplength=900,
                                    bg="#F6F8FA", padx=10, pady=8)
        self.lbl_detalle.grid(row=4, column=0, sticky="ew", padx=14, pady=(2, 6))
        self.bind("<Configure>", lambda e: self.lbl_detalle.config(wraplength=max(300, e.width - 60)))

        # --- Tabla de PDF y stock ---
        ttk.Label(self, text="PDF y stock   (doble clic en un PDF para abrirlo)",
                  foreground=GRIS).grid(row=5, column=0, sticky="w", padx=16)
        marco2 = ttk.Frame(self)
        marco2.grid(row=6, column=0, sticky="nsew", padx=14, pady=(2, 12))
        marco2.columnconfigure(0, weight=1)
        marco2.rowconfigure(0, weight=1)
        self.tabla_hechos = ttk.Treeview(marco2, columns=("que", "n", "detalle"),
                                         show="headings", height=5)
        for clave, titulo, ancho in (("que", "Acción", 150), ("n", "Cotización", 100),
                                     ("detalle", "Detalle", 600)):
            self.tabla_hechos.heading(clave, text=titulo, anchor="w")
            self.tabla_hechos.column(clave, width=ancho, anchor="w", stretch=(clave == "detalle"))
        self.tabla_hechos.tag_configure("nuevo", foreground=VERDE)
        self.tabla_hechos.tag_configure("existente", foreground=GRIS)
        self.tabla_hechos.tag_configure("stock", foreground=AZUL)
        self.tabla_hechos.grid(row=0, column=0, sticky="nsew")
        self.tabla_hechos.bind("<Double-1>", self._abrir_pdf)
        barra_y2 = ttk.Scrollbar(marco2, orient="vertical", command=self.tabla_hechos.yview)
        barra_y2.grid(row=0, column=1, sticky="ns")
        self.tabla_hechos.configure(yscrollcommand=barra_y2.set)

    # ------------------------------------------------------------------
    def procesar(self):
        """Ejecuta proceso.procesar_planilla() y muestra el resultado."""
        self.winfo_toplevel().config(cursor="watch")
        self.update_idletasks()
        try:
            resultado = procesar_planilla(self.ruta, CARPETA_SALIDA)
        except (FileNotFoundError, ValueError) as e:
            messagebox.showerror("No se pudo leer la planilla", str(e))
            return
        finally:
            self.winfo_toplevel().config(cursor="")
        self.mostrar(resultado)
        if resultado.planilla_bloqueada:
            # Además del texto en rojo, una ventana: es un problema que hay que
            # resolver ahora (cerrar el Excel), no un detalle de la tabla.
            messagebox.showwarning(
                "La planilla está abierta en Excel",
                "No se generó ningún PDF ni se guardó nada, porque la planilla está "
                "abierta en Excel y Windows no deja modificarla.\n\n"
                "Cierre el archivo en Excel (guardando sus cambios, si hizo alguno) y "
                "vuelva a presionar «Procesar planilla».")
        if self.al_terminar:
            self.al_terminar(resultado)

    def mostrar(self, res):
        """Llena las tarjetas y las tablas con un Resultado."""
        self.tarjetas["pdf"].config(text=len(res.pdfs_nuevos))
        self.tarjetas["errores"].config(text=len(res.cotizaciones_con_errores)
                                        if not res.empresa_bloqueada else "–")
        self.tarjetas["advertencias"].config(text=len(res.advertencias))
        self.tarjetas["stock"].config(text=len(res.descontadas) + len(res.devueltas))

        hora = datetime.now().strftime("%d-%m-%Y a las %H:%M")
        if res.planilla_bloqueada:
            self.lbl_estado.config(fg=ROJO, text="✗ La planilla está abierta en Excel: no se "
                                                 "generó ningún PDF ni se guardó nada. Ciérrela "
                                                 "y vuelva a procesar.")
        elif res.empresa_bloqueada:
            self.lbl_estado.config(fg=ROJO, text="✗ La hoja Empresa tiene errores: no se generó "
                                                 "ningún PDF ni se movió stock. Corrija lo "
                                                 "indicado abajo y vuelva a procesar.")
        elif res.errores:
            self.lbl_estado.config(fg=ROJO, text=f"Procesado el {hora}. Hay errores: esas "
                                                 "cotizaciones no generaron PDF. Corríjalos en "
                                                 "la planilla y vuelva a procesar.")
        elif res.advertencias:
            self.lbl_estado.config(fg=NARANJO, text=f"✓ Procesado el {hora}, con advertencias "
                                                    "(no impiden generar).")
        else:
            self.lbl_estado.config(fg=VERDE, text=f"✓ Procesado el {hora}. Todo en orden.")

        # Tabla de problemas
        self.tabla_avisos.delete(*self.tabla_avisos.get_children())
        self.avisos_por_fila = {}
        for a in res.avisos:
            tipo = "✗ Error" if a.nivel == ERROR else "⚠ Advertencia"
            cliente = a.cliente or ("Datos de la empresa" if a.donde.startswith("Empresa")
                                    else "Inventario" if a.donde.startswith("Inventario") else "")
            fila = self.tabla_avisos.insert("", "end", tags=(a.nivel,), values=(
                tipo, a.codigo, cliente, a.donde, a.mensaje))
            self.avisos_por_fila[fila] = a
        if not res.avisos:
            self.tabla_avisos.insert("", "end", values=("✓", "", "", "", "Sin problemas"))
        self.lbl_detalle.config(text="Seleccione un problema para ver cómo corregirlo.", fg=GRIS)

        # Tabla de PDF y stock
        self.tabla_hechos.delete(*self.tabla_hechos.get_children())
        self.pdf_por_fila = {}
        for n, ruta in res.pdfs_nuevos:
            fila = self.tabla_hechos.insert("", "end", tags=("nuevo",),
                                            values=("PDF nuevo", n, ruta.name))
            self.pdf_por_fila[fila] = ruta
        for n in res.descontadas:
            self.tabla_hechos.insert("", "end", tags=("stock",),
                                     values=("Stock descontado", n, "Cotización aceptada"))
        for n in res.devueltas:
            self.tabla_hechos.insert("", "end", tags=("stock",),
                                     values=("Stock devuelto", n, "Ya no está aceptada"))
        for n, ruta in res.pdfs_existentes:
            fila = self.tabla_hechos.insert("", "end", tags=("existente",), values=(
                "PDF ya existía", n, f"{ruta.name} (se mantiene el original)"))
            self.pdf_por_fila[fila] = ruta

    def _mostrar_detalle(self, _evento=None):
        seleccion = self.tabla_avisos.selection()
        aviso = self.avisos_por_fila.get(seleccion[0]) if seleccion else None
        if aviso is None:
            return
        partes = [aviso.mensaje]
        if aviso.donde:
            partes.append(f"Dónde: hoja {aviso.donde.replace(' ', ', celda ', 1)}"
                          if " " in aviso.donde and aviso.donde[-1].isdigit()
                          else f"Dónde: {aviso.donde}")
        if aviso.ayuda:
            partes.append(f"Cómo corregir: {aviso.ayuda}")
        color = ROJO if aviso.nivel == ERROR else NARANJO
        self.lbl_detalle.config(text="\n".join(partes), fg=color)

    def _abrir_pdf(self, _evento=None):
        seleccion = self.tabla_hechos.selection()
        ruta = self.pdf_por_fila.get(seleccion[0]) if seleccion else None
        if ruta:
            _abrir(ruta)


# ======================================================================
# Ventana "Registrar reposición"
# ======================================================================
class VentanaReposicion(tk.Toplevel):
    """
    Pregunta cuántas unidades llegaron de cada producto que falta.
    Al cerrar, self.llegadas = {codigo: unidades}, o None si se canceló.
    """

    def __init__(self, master, nombre, faltantes):
        super().__init__(master)
        self.title(f"Registrar reposición · {nombre}")
        self.resizable(False, False)
        self.transient(master.winfo_toplevel())
        self.llegadas = None
        self.entradas = {}

        marco = ttk.Frame(self, padding=14)
        marco.pack(fill="both", expand=True)
        ttk.Label(marco, text=f"Llegó mercadería para {nombre}",
                  style="Titulo.TLabel").grid(row=0, column=0, columnspan=3, sticky="w")

        ttk.Label(marco, text="Producto", foreground=GRIS).grid(row=1, column=0, sticky="w",
                                                                pady=(10, 2))
        ttk.Label(marco, text="Falta / stock actual", foreground=GRIS).grid(row=1, column=1,
                                                                           padx=12)
        ttk.Label(marco, text="Unidades que llegaron", foreground=GRIS).grid(row=1, column=2)
        for i, (codigo, (falta, stock)) in enumerate(faltantes.items(), start=2):
            ttk.Label(marco, text=codigo).grid(row=i, column=0, sticky="w")
            stock_txt = formato_cantidad(stock) if _es_numero(stock) else "sin registrar"
            ttk.Label(marco, text=f"falta {formato_cantidad(falta)} · stock {stock_txt}"
                      ).grid(row=i, column=1, padx=12)
            var = tk.StringVar(value=formato_cantidad(falta))     # por defecto: lo que falta
            ttk.Entry(marco, textvariable=var, width=10, justify="right").grid(row=i, column=2)
            self.entradas[codigo] = var

        fila = len(faltantes) + 2
        # Aviso importante: evitar sumar dos veces las mismas unidades.
        tk.Label(marco, justify="left", anchor="w", wraplength=430, fg=NARANJO, text=(
            "Las unidades que escriba se SUMAN al stock del Inventario. Si ya sumó estas "
            "unidades a mano en el Excel (hoja Inventario), escriba 0: el programa usará el "
            "stock que ya está y no las contará dos veces.")
                 ).grid(row=fila, column=0, columnspan=3, sticky="w", pady=(12, 2))
        ttk.Label(marco, foreground=GRIS, wraplength=430, justify="left", text=(
            "Si otra cotización aceptada antes también espera este producto, se completa "
            "primero (el stock se reparte por fecha de aceptación).")
                  ).grid(row=fila + 1, column=0, columnspan=3, sticky="w")
        self.lbl_error = tk.Label(marco, text="", fg=ROJO, anchor="w")
        self.lbl_error.grid(row=fila + 2, column=0, columnspan=3, sticky="w")

        botones = ttk.Frame(marco)
        botones.grid(row=fila + 3, column=0, columnspan=3, sticky="e", pady=(8, 0))
        ttk.Button(botones, text="Cancelar", command=self.destroy).pack(side="right")
        ttk.Button(botones, text="Registrar", style="Principal.TButton",
                   command=self._aceptar).pack(side="right", padx=8)

        self.bind("<Return>", lambda e: self._aceptar())
        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()
        self.wait_window()

    def _aceptar(self):
        llegadas = {}
        for codigo, var in self.entradas.items():
            # "2,5" y "2.5" valen lo mismo (no se quitan puntos: "2.5" no debe ser 25)
            texto = var.get().strip().replace(",", ".") or "0"
            try:
                unidades = float(texto)
            except ValueError:
                unidades = -1
            if unidades < 0:
                self.lbl_error.config(text=f"{codigo}: escriba 0 o un número mayor.")
                return
            llegadas[codigo] = int(unidades) if unidades.is_integer() else unidades
        self.llegadas = llegadas
        self.destroy()


# ======================================================================
# Pestaña 3: Registro de cotizaciones y aceptaciones
# ======================================================================
def _etiqueta_estado(estado):
    """
    'Reemplazada por v2' -> 'Reemplazada'. Es el nombre de la etiqueta de
    color en la tabla (los mismos colores de la hoja Registro del Excel).
    """
    return next((nombre for nombre in COLORES_ESTADO if estado.startswith(nombre)), "")


class PestanaRegistro(ttk.Frame):
    """
    Historial de todas las versiones con su estado al día de hoy, y el
    formulario para registrar qué versión aceptó el cliente.
    """

    COLUMNAS = {
        "numero": ("Número", 75, "w"), "version": ("Versión", 55, "center"),
        "cliente": ("Cliente", 175, "w"), "emision": ("Emisión", 85, "center"),
        "dias": ("Días", 45, "center"), "vence": ("Vence", 85, "center"),
        "total": ("Total", 85, "e"), "estado": ("Estado", 165, "w"),
        "observaciones": ("Observaciones", 330, "w"),
    }

    def __init__(self, master, ruta_planilla, al_corregir=None, al_cambiar=None):
        super().__init__(master)
        self.ruta = ruta_planilla
        self.al_corregir = al_corregir     # abre la versión en el formulario
        self.al_cambiar = al_cambiar       # avisa a la ventana que cambió el Excel
        self.cotizaciones = {}             # (n, version) -> cotización leída
        self._construir()

    # ------------------------------------------------------------------
    # Construcción
    # ------------------------------------------------------------------
    def _construir(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        arriba = ttk.Frame(self)
        arriba.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 4))
        ttk.Label(arriba, text="Registro de cotizaciones", style="Titulo.TLabel").pack(side="left")
        self.lbl_fecha = ttk.Label(arriba, foreground=GRIS)
        self.lbl_fecha.pack(side="left", padx=12)
        ttk.Button(arriba, text="Actualizar", command=self.actualizar).pack(side="right")
        ttk.Button(arriba, text="Registrar reposición",
                   command=self._reposicion).pack(side="right", padx=(8, 0))
        ttk.Button(arriba, text="Corregir (nueva versión)",
                   command=self._corregir).pack(side="right", padx=8)
        ttk.Button(arriba, text="Abrir PDF", command=self._abrir_pdf).pack(side="right")

        marco = ttk.Frame(self)
        marco.grid(row=1, column=0, sticky="nsew", padx=14, pady=6)
        marco.columnconfigure(0, weight=1)
        marco.rowconfigure(0, weight=1)
        self.tabla = ttk.Treeview(marco, columns=list(self.COLUMNAS), show="headings")
        for clave, (titulo, ancho, alineacion) in self.COLUMNAS.items():
            self.tabla.heading(clave, text=titulo, anchor=alineacion)
            self.tabla.column(clave, width=ancho, anchor=alineacion,
                              stretch=(clave == "observaciones"))
        for nombre, color in COLORES_ESTADO.items():
            self.tabla.tag_configure(nombre, background="#" + color)
        self.tabla.grid(row=0, column=0, sticky="nsew")
        self.tabla.bind("<<TreeviewSelect>>", self._al_seleccionar)
        self.tabla.bind("<Double-1>", lambda e: self._abrir_pdf())
        barra = ttk.Scrollbar(marco, orient="vertical", command=self.tabla.yview)
        barra.grid(row=0, column=1, sticky="ns")
        self.tabla.configure(yscrollcommand=barra.set)
        ttk.Label(marco, text="Doble clic en una fila para abrir su PDF. Los PDF nunca se "
                              "modifican: si una versión fue reemplazada, se ve solo aquí.",
                  foreground=GRIS).grid(row=1, column=0, sticky="w", pady=(4, 0))

        self._construir_aceptacion().grid(row=2, column=0, sticky="ew", padx=14, pady=(4, 12))

    def _construir_aceptacion(self):
        marco = ttk.LabelFrame(self, text=" Registrar aceptación del cliente ", padding=10)
        marco.columnconfigure(5, weight=1)

        ttk.Label(marco, text="Cotización").grid(row=0, column=0, sticky="w")
        self.var_numero = tk.StringVar()
        entrada = ttk.Entry(marco, textvariable=self.var_numero, width=12)
        entrada.grid(row=0, column=1, padx=6)
        entrada.bind("<KeyRelease>", lambda e: self._actualizar_versiones())

        ttk.Label(marco, text="Versión que aceptó").grid(row=0, column=2, padx=(10, 0))
        self.var_version = tk.StringVar()
        self.combo_version = ttk.Combobox(marco, textvariable=self.var_version, width=6)
        self.combo_version.grid(row=0, column=3, padx=6)

        ttk.Button(marco, text="Registrar aceptación", style="Principal.TButton",
                   command=self._registrar).grid(row=0, column=4, padx=(10, 0))

        self.lbl_regla = ttk.Label(marco, foreground=GRIS)
        self.lbl_regla.grid(row=1, column=0, columnspan=6, sticky="w", pady=(8, 0))
        self.lbl_resultado = tk.Label(marco, text="", anchor="w", justify="left",
                                      wraplength=900)
        self.lbl_resultado.grid(row=2, column=0, columnspan=6, sticky="ew", pady=(4, 0))
        return marco

    # ------------------------------------------------------------------
    # Datos
    # ------------------------------------------------------------------
    def actualizar(self):
        """Vuelve a leer la planilla, recalcula los estados y guarda la hoja Registro."""
        try:
            planilla = leer_planilla(self.ruta)
        except Exception as e:
            self.lbl_resultado.config(text=f"No se pudo leer la planilla: {e}", fg=ROJO)
            return
        self.cotizaciones = {clave(c): c for c in planilla.cotizaciones}
        abierta = not se_puede_escribir(self.ruta)
        if not abierta:
            try:
                filas = actualizar_registro(self.ruta, planilla=planilla)
            except PermissionError:      # se abrió en Excel justo ahora
                abierta = True
        if abierta:
            filas = calcular_registro(planilla)    # se muestra igual, sin guardar
            self.lbl_fecha.config(
                foreground=ROJO,
                text=f"⚠ Estados al {date.today():%d/%m/%Y}. La planilla está ABIERTA en Excel: "
                     "no se pueden guardar cambios ni registrar aceptaciones hasta cerrarla.")
        else:
            self.lbl_fecha.config(foreground=GRIS, text=f"Estados al {date.today():%d/%m/%Y}")

        permitir = leer_si_no(planilla.empresa.get(CAMPO_ACEPTAR_REEMPLAZADA),
                              ACEPTAR_REEMPLAZADA_VIGENTE_POR_DEFECTO)
        self.lbl_regla.config(text=(
            "Regla de la ferretería (hoja Empresa, aceptar_reemplazada_vigente = "
            f"{'sí' if permitir else 'no'}): una versión reemplazada que sigue vigente "
            + ("SE PUEDE aceptar." if permitir else "queda «Pendiente revisión Ventas».")
            + " Las vencidas siempre van a revisión."))

        seleccion = self._clave_seleccionada()
        self.tabla.delete(*self.tabla.get_children())
        for f in filas:
            iid = f"{f.n_cotizacion}|{f.version}"
            self.tabla.insert("", "end", iid=iid, tags=(_etiqueta_estado(f.estado),), values=(
                f.numero, f.version_texto, f.cliente, fecha_texto(f.fecha_emision),
                f.validez_dias or "", fecha_texto(f.vence),
                formato_pesos(f.total) if f.total is not None else "",
                f.estado, f.observaciones))
        if seleccion and self.tabla.exists(f"{seleccion[0]}|{seleccion[1]}"):
            self.tabla.selection_set(f"{seleccion[0]}|{seleccion[1]}")
        self._actualizar_versiones()

    def _clave_seleccionada(self):
        """(n, version) de la fila seleccionada, o None."""
        seleccion = self.tabla.selection()
        if not seleccion:
            return None
        n, v = seleccion[0].split("|")
        return int(n), int(v)

    def _al_seleccionar(self, _evento=None):
        k = self._clave_seleccionada()
        if k:
            self.var_numero.set(numero_texto(k[0]))
            self._actualizar_versiones()
            self.var_version.set(f"v{k[1]}")

    def _actualizar_versiones(self):
        """La lista de versiones muestra las que existen para el número escrito."""
        n = interpretar_numero(self.var_numero.get())
        versiones = sorted(v for (num, v) in self.cotizaciones if num == n)
        self.combo_version["values"] = [f"v{v}" for v in versiones]

    # ------------------------------------------------------------------
    # Acciones
    # ------------------------------------------------------------------
    def _registrar(self):
        n = interpretar_numero(self.var_numero.get())
        version = interpretar_version(self.var_version.get())
        if n is None or not version:
            self.lbl_resultado.config(
                text="Escriba la cotización (por ejemplo COT-015) y elija la versión.", fg=ROJO)
            return
        if not messagebox.askyesno(
                "Registrar aceptación",
                f"¿Registrar que el cliente aceptó {nombre_corto(n, version)}?\n\n"
                "Si queda Aceptada, se descontará el stock del Inventario. Si no alcanza, "
                "se descuenta lo disponible y queda «Aceptada – falta stock»."):
            return

        res = registrar_aceptacion(self.ruta, n, version)
        tipo = res.decision.tipo
        color = VERDE if tipo == ACEPTADA_OK else NARANJO if tipo == A_REVISION else ROJO
        self.lbl_resultado.config(text=res.mensaje, fg=color)
        if tipo == ACEPTADA_OK:
            messagebox.showinfo("Aceptación registrada", res.mensaje)
        elif tipo == A_REVISION:
            messagebox.showwarning("Pendiente revisión Ventas", res.mensaje)
        else:
            messagebox.showerror("No se registró", res.mensaje)
        self.actualizar()
        if self.al_cambiar and res.decision.cambios:
            self.al_cambiar()

    def _reposicion(self):
        """Llegó mercadería para una cotización «Aceptada – falta stock»."""
        k = self._clave_seleccionada()
        if not k:
            messagebox.showinfo("Registrar reposición",
                                "Seleccione en la tabla la cotización «Aceptada – falta stock».")
            return
        faltantes = faltantes_de(self.ruta, *k)
        if not faltantes:
            messagebox.showinfo("Registrar reposición",
                                f"{nombre_corto(*k)} no está esperando reposición de stock.")
            return
        llegadas = VentanaReposicion(self, nombre_corto(*k), faltantes).llegadas
        if llegadas is None:          # canceló
            return

        res = registrar_reposicion(self.ruta, k[0], k[1], llegadas)
        self.lbl_resultado.config(text=res.mensaje, fg=VERDE if res.ok else ROJO)
        if res.ok:
            messagebox.showinfo("Reposición registrada", res.mensaje)
        else:
            messagebox.showerror("No se registró", res.mensaje)
        self.actualizar()
        if self.al_cambiar and res.ok:
            self.al_cambiar()

    def _corregir(self):
        k = self._clave_seleccionada()
        if not k:
            messagebox.showinfo("Corregir", "Seleccione en la tabla la cotización a corregir.")
            return
        if self.al_corregir:
            self.al_corregir(k[0])

    def _abrir_pdf(self):
        k = self._clave_seleccionada()
        cot = self.cotizaciones.get(k) if k else None
        if cot is None:
            return
        ruta = CARPETA_SALIDA / nombre_archivo(cot)
        if ruta.exists():
            _abrir(ruta)
        else:
            messagebox.showinfo("Abrir PDF", f"No se encontró {ruta.name} en la carpeta "
                                             "salida. Use «Procesar planilla» para generarlo.")


# ======================================================================
# Ventana principal
# ======================================================================
class App(tk.Tk):
    """Ventana con las tres pestañas."""

    def __init__(self, planilla, etiqueta=""):
        super().__init__()
        self.ruta = planilla.ruta
        self.etiqueta = etiqueta   # por ejemplo "   [PRUEBA: planilla_distribuidora.xlsx]"
        self.title(f"Cotizaciones · {planilla.empresa.get('razon_social', '')}{self.etiqueta}")
        self.minsize(1040, 720)
        self.geometry("1200x780")

        estilo = ttk.Style(self)
        estilo.configure("Titulo.TLabel", font=("Segoe UI", 14, "bold"), foreground=AZUL)
        estilo.configure("Total.TLabel", font=("Segoe UI", 13, "bold"), foreground=AZUL)
        estilo.configure("Principal.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 6))
        estilo.configure("TNotebook.Tab", padding=(16, 6), font=("Segoe UI", 10))

        self.pestanas = ttk.Notebook(self)
        self.pestanas.pack(fill="both", expand=True, padx=6, pady=6)
        self.cotizacion = PestanaCotizacion(self.pestanas, planilla,
                                            al_guardar=self._recargar_formulario)
        self.procesar = PestanaProcesar(self.pestanas, self.ruta, al_terminar=self._al_procesar)
        self.registro = PestanaRegistro(self.pestanas, self.ruta, al_corregir=self._corregir,
                                        al_cambiar=self._recargar_formulario)
        self.pestanas.add(self.cotizacion, text="  Nueva cotización  ")
        self.pestanas.add(self.procesar, text="  Procesar planilla  ")
        self.pestanas.add(self.registro, text="  Registro y aceptaciones  ")

        # Si alguien modificó el Excel (precios, stock), recargar al volver al formulario.
        self._ultima_modificacion = self._fecha_archivo()
        self.pestanas.bind("<<NotebookTabChanged>>", self._al_cambiar_pestana)

        # Si la hoja Empresa tiene errores, se muestra el detalle de inmediato
        # (sin efectos: con Empresa mal, el proceso se detiene antes de generar
        # o mover nada) y se bloquea el formulario hasta corregirla.
        errores, _ = validar_empresa(planilla.empresa, planilla.carpeta)
        if errores:
            self.pestanas.tab(self.cotizacion, state="disabled")
            self.pestanas.select(self.procesar)
            self.after(100, self.procesar.procesar)

    def _fecha_archivo(self):
        try:
            return self.ruta.stat().st_mtime
        except OSError:
            return None

    def _recargar_formulario(self):
        try:
            planilla = leer_planilla(self.ruta)
        except Exception:
            return
        self.cotizacion.recargar(planilla)
        self._ultima_modificacion = self._fecha_archivo()
        errores, _ = validar_empresa(planilla.empresa, planilla.carpeta)
        self.pestanas.tab(self.cotizacion, state="disabled" if errores else "normal")
        self.title(f"Cotizaciones · {planilla.empresa.get('razon_social', '')}{self.etiqueta}")

    def _al_cambiar_pestana(self, _evento=None):
        if self.pestanas.select() == str(self.registro):
            self.registro.actualizar()      # los estados dependen de la fecha de hoy
        elif (self.pestanas.select() == str(self.cotizacion)
                and self._fecha_archivo() != self._ultima_modificacion):
            self._recargar_formulario()

    def _corregir(self, n):
        """Desde el Registro: abre la cotización n en el formulario como versión nueva."""
        self._recargar_formulario()
        if self.pestanas.tab(self.cotizacion, "state") == "disabled":
            messagebox.showwarning("Corregir", "Primero corrija la hoja Empresa.")
            return
        self.pestanas.select(self.cotizacion)
        self.cotizacion.cargar_para_corregir(n)

    def _al_procesar(self, _resultado):
        """Procesar pudo mover stock o corregirse la hoja Empresa: recargar el formulario."""
        self._recargar_formulario()


def main():
    # Texto nítido en pantallas con escalado de Windows (125 %, 150 %...).
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    # python app.py ruta/a/otra_planilla.xlsx -> abre otra planilla (por ejemplo,
    # una de pruebas). Sus PDF van a una carpeta "salida" junto a ella, así no se
    # toca la planilla de trabajo (datos/) ni los PDF reales (salida/).
    global CARPETA_SALIDA
    otra_planilla = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else None
    if otra_planilla is not None and not otra_planilla.is_file():
        raiz = tk.Tk()
        raiz.withdraw()
        messagebox.showerror("No se encontró la planilla", str(otra_planilla))
        raiz.destroy()
        return

    try:
        if otra_planilla:
            ruta = otra_planilla
            CARPETA_SALIDA = ruta.parent / "salida"
        else:
            ruta = preparar_planilla()
        respaldo = asegurar_estructura(ruta)   # planillas antiguas: versiones y Registro
        planilla = leer_planilla(ruta)
    except PermissionError:
        raiz = tk.Tk()
        raiz.withdraw()
        messagebox.showerror("Cierre el Excel",
                             "La planilla necesita columnas nuevas (versiones y Registro) "
                             "y está abierta en Excel.\n\nCiérrela y vuelva a abrir el programa.")
        raiz.destroy()
        return
    except Exception:
        # Sin consola (doble clic), un error solo se vería así.
        raiz = tk.Tk()
        raiz.withdraw()
        messagebox.showerror("No se pudo abrir el programa",
                             "Error al leer la planilla:\n\n" + traceback.format_exc(limit=1))
        raiz.destroy()
        return

    app = App(planilla, f"   [PRUEBA: {ruta.name}]" if otra_planilla else "")
    if respaldo:
        app.after(300, lambda: messagebox.showinfo(
            "Planilla actualizada",
            "La planilla se actualizó para usar versiones de cotización y la hoja Registro."
            f"\n\nAntes se guardó una copia del original en:\n{respaldo}"))
    app.mainloop()


if __name__ == "__main__":
    main()
