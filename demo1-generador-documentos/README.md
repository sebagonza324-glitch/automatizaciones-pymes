# Demo 1 · Generador de cotizaciones (Excel → PDF)

Crea cotizaciones en **PDF listas para enviar o imprimir** a partir de una planilla Excel con el inventario y los datos de la empresa. El vendedor solo ingresa **al cliente y los productos (código + cantidad)**; los precios, las descripciones, el logo y las condiciones salen solos. Cuando una cotización se acepta, **descuenta el stock** automáticamente.

Cada cotización tiene **versiones** (COT-015-v1, COT-015-v2...): si hay que corregir un precio, una cantidad o un producto, se crea una versión nueva y la anterior se conserva intacta. Una hoja **Registro** muestra el estado de cada versión al día de hoy, y al registrar qué versión aceptó el cliente, el programa **valida que siga vigente** antes de aceptarla.

Es un solo programa (doble clic en **`Abrir_cotizaciones.bat`**) con tres pestañas:

| Pestaña | Para qué |
|---|---|
| **Nueva cotización** | El vendedor elige al cliente y los productos; se genera el PDF y la cotización queda registrada en el Excel. También permite **corregir** una cotización enviada creando una versión nueva |
| **Procesar planilla** | Genera los PDF nuevos, mueve el stock y muestra en una tabla **cada error con su hoja, su celda y cómo corregirlo** |
| **Registro y aceptaciones** | Todas las versiones con su estado (Vigente, Vencida, Reemplazada, Aceptada...) y el botón **Registrar aceptación** |

Pensado para pymes que hoy arman cada cotización a mano copiando precios y datos de un lado a otro.

![Pestaña Nueva cotización](docs/formulario.png)

![Pestaña Procesar planilla](docs/procesar.png)

![Pestaña Registro y aceptaciones: cotizaciones vigentes, vencidas, reemplazadas, aceptadas y con falta de stock](docs/registro.png)

![Ejemplo de cotización generada](docs/ejemplo_cotizacion.png)

> Datos 100 % ficticios: las capturas usan la planilla de prueba de "Distribuidora Los Andes Ltda.", que no existe (igual que "Ferretería El Martillo SpA", la del ejemplo). Se vuelven a crear con `python -m herramientas.crear_capturas`.

---

## ¿Qué problema resuelve?

| Antes | Con el generador |
|---|---|
| Copiar a mano los precios y las descripciones de cada producto | Se escribe el código (o se elige de una lista) y el resto sale del Inventario |
| Calcular neto e IVA a mano, con errores de redondeo | Neto, IVA y total siempre cuadran |
| Errores de digitación (RUT, códigos) que se descubren tarde | Se detectan todos juntos, indicando la celda exacta |
| Actualizar el stock a mano después de cada venta | Al marcar una cotización como `aceptada`, el stock se descuenta solo |
| Corregir una cotización ya enviada y perder la original | Cada corrección es una versión nueva con su propio PDF; la anterior conserva sus precios |
| El cliente acepta una cotización vieja, con precios que ya no corren | El programa detecta que está vencida o reemplazada y la deja pendiente de revisión de Ventas |

---

## Uso

Doble clic en **`Abrir_cotizaciones.bat`** (o `python app.py`).

La primera vez se crea `datos/cotizaciones.xlsx` (y `datos/assets/` con el logo) como copia de la planilla de ejemplo. **Esa es la planilla de trabajo**; la de `datos_ejemplo/` nunca se modifica. El botón **Abrir planilla** siempre abre la correcta. La carpeta `datos/` **nunca se sube al repositorio**.

### Pestaña "Nueva cotización"

- **RUT validado mientras se escribe**: verde si es válido, rojo si no lo es.
- **Clientes recordados**: si el RUT ya cotizó antes, se completan nombre, contacto y email.
- **Productos desde el Inventario**: se busca escribiendo parte del código o del nombre y se ve el stock. Si se cotiza más de lo que hay, aparece un aviso en naranjo, pero se puede cotizar igual.
- **Vigencia**: días de validez de esta cotización (por defecto, los de la hoja Empresa).
- **Guardar y generar PDF**: crea el PDF (`cotizacion_COT-016-v1_Cliente.pdf`) y agrega la cotización al Excel como `pendiente`, con número correlativo. El precio, la vigencia y el total quedan **congelados**: no cambian aunque después cambie el Inventario.
- **Corregir cotización (nueva versión)**: se escribe el número (por ejemplo `COT-015`) y el formulario carga su última versión. El cliente queda bloqueado (es el mismo); se pueden cambiar productos, cantidades, vigencia y observaciones, con los precios **actuales**. Al guardar se crea la versión siguiente y la anterior pasa a "Reemplazada por v2" en el Registro. Una cotización ya aceptada no se puede corregir.
- Si alguien cambia precios o stock en el Excel, el formulario se actualiza solo al volver a esta pestaña.

### Pestaña "Procesar planilla"

Botón **▶ Procesar planilla**. Hace, en orden:
1. **Revisa la hoja Empresa.** Si falta un dato obligatorio, se detiene **sin generar nada** (y el formulario queda bloqueado hasta corregirla).
   También **revisa el Inventario completo**, aunque ningún producto se esté cotizando: precios vacíos o no válidos, stock negativo y códigos repetidos aparecen como advertencias con su celda (por ejemplo `Inventario E5`).
2. **Valida cada cotización** contra el Inventario, y que no haya más de una versión aceptada por cotización.
3. **Comprueba que la planilla se pueda guardar.** Si está abierta en Excel, se detiene con un aviso claro y **no genera ningún PDF ni guarda nada**: así nunca queda un PDF enviado sin su vigencia en la planilla.
4. **Congela y genera los PDF nuevos.** Primero guarda en el Excel el precio, la vigencia y el total de cada versión nueva, y **después** crea su PDF. Los PDF que ya existen **no se sobrescriben**, porque son lo que se le envió al cliente con los precios de ese día. Si un PDF existía pero su vigencia no estaba guardada (planillas procesadas con una versión anterior del programa), se completa y se avisa para que se compare con el PDF.
5. **Mueve el stock** según el estado de cada cotización (ver más abajo).
6. **Actualiza la hoja Registro** con el estado de cada versión al día de hoy.
7. **Muestra el resultado**:
   - tarjetas con el resumen (PDF nuevos, cotizaciones con errores, advertencias, movimientos de stock);
   - una tabla de **errores y advertencias** con la cotización (por ejemplo `COT-1003-v1`), el cliente, **dónde** está el problema (por ejemplo `Detalle B16`) y el problema. Al seleccionar una fila se muestra **cómo corregirlo**;
   - una tabla de **PDF y stock**: doble clic en un PDF para abrirlo.

Con la planilla de ejemplo (que trae errores a propósito):

| Tipo | Cotización | Dónde | Problema | Cómo corregir |
|---|---|---|---|---|
| ✗ Error | COT-1003-v1 | Cotizaciones C4 | RUT del cliente inválido: 76.555.444-1 | Revise los números y el dígito verificador |
| ✗ Error | COT-1005-v1 | Detalle | No tiene productos | Agregue filas en Detalle con n_cotizacion 1005 |
| ✗ Error | COT-1006-v1 | Detalle B16 | El código XYZ-99 no existe en Inventario | Elija un código de la lista desplegable |
| ✗ Error | COT-1006-v1 | Detalle C17 | Producto CLA-4: la cantidad debe ser mayor que 0 | Escriba un número mayor que 0 |
| ⚠ Advertencia | COT-1004-v1 | Detalle C15 | Producto ESM-01: se cotizan 3 y hay 2 en stock | Se puede cotizar igual |

### Pestaña "Registro y aceptaciones"

- Una tabla con **todas las versiones** y su estado al día de hoy, con colores (verde = Aceptada, naranjo fuerte = Aceptada – falta stock, naranjo = Pendiente revisión Ventas, azul = Vigente, gris = Vencida o Reemplazada). Doble clic en una fila abre su PDF.
- **Corregir (nueva versión)**: abre la cotización seleccionada en el formulario.
- **Registrar reposición**: para una cotización «Aceptada – falta stock», cuando llega la mercadería. Se escribe cuántas unidades llegaron de cada producto que falta; se **suman** al Inventario y se completa la cotización (ver [Stock](#stock-qué-pasa-según-el-estado)). Si las unidades ya se sumaron a mano en el Excel, se escribe 0 para no contarlas dos veces: la ventana lo recuerda.
- **Registrar aceptación**: se escribe la cotización (`COT-015`) y se elige la versión que aceptó el cliente. El programa la valida (ver [Versiones y registro de estados](#versiones-y-registro-de-estados)) y muestra el resultado; si la versión no se puede aceptar, aparece una alerta como:

  > ⚠️ COT-015 v1 fue reemplazada por v2 y venció el 12/12/2026. Revisar con Ventas.

### Versión de consola (opcional)

`python generar.py` hace exactamente lo mismo que "Procesar planilla", pero imprime el resultado como texto, incluido el Registro. Sirve para automatizarlo, por ejemplo para que corra solo cada mañana.

---

## Versiones y registro de estados

### Versiones

Cada cotización tiene un **número** (`COT-015`) y una **versión** (`v1`, `v2`, `v3`...). Una cotización enviada **nunca se modifica**:

- Corregirla (precio, cantidad o producto) crea una **versión nueva** con su propio PDF (`cotizacion_COT-015-v2_Cliente.pdf`).
- Cada versión conserva para siempre sus precios (columna `precio_emitido` de Detalle), su total, su fecha de emisión y su fecha de vencimiento.
- El PDF muestra `N° COT-015-v2`, la fecha de emisión y `Válida hasta: dd/mm/aaaa`.
- Si existe una versión más nueva, el PDF antiguo **no se toca**: el aviso de que fue reemplazada aparece solo en el Registro.

### Estados

La hoja **Registro** (encabezado gris: la escribe solo el programa) tiene una fila por versión: número, versión, cliente, fecha de emisión, vigencia (días y fecha de vencimiento), total, estado y observaciones. Se arma de nuevo cada vez a partir de la hoja Cotizaciones, así que **siempre está al día**: una cotización que venció ayer aparece hoy como "Vencida" sin que nadie la cambie.

| Estado | Cuándo |
|---|---|
| **Vigente** | Es la última versión y hoy es igual o anterior a su fecha de vencimiento |
| **Vencida** | Hoy es posterior a su fecha de vencimiento (se calcula sola) |
| **Reemplazada por vX** | Existe una versión más nueva (al crear la v2, la v1 pasa a este estado sola) |
| **Aceptada** | El cliente la aceptó y pasó la validación. Solo puede haber una por cotización |
| **Aceptada – falta stock** | Aceptada, pero no había stock de todo: se descontó lo disponible y falta lo que dice Observaciones (por ejemplo `Falta stock: 1 ESM-01`) |
| **Pendiente revisión Ventas** | El cliente aceptó una versión reemplazada o vencida: no se acepta sola |
| Rechazada | El cliente la rechazó (estado que ya existía; devuelve el stock) |
| Sin emitir | Está escrita en el Excel pero todavía no tiene PDF, por ejemplo porque tiene errores |

### Registrar una aceptación

| La versión que aceptó el cliente... | Resultado |
|---|---|
| Es la más reciente y está vigente | **Aceptada** y se descuenta el stock (si no alcanza, **Aceptada – falta stock**) |
| Fue reemplazada o está vencida | **Pendiente revisión Ventas**, con una alerta. No se mueve el stock |
| Fue reemplazada pero sigue vigente | Depende de la regla de cada empresa (abajo) |
| Su cotización ya tiene otra versión aceptada | No se registra: solo puede haber una aceptada |

Cuando después se acepta la versión correcta, las que estaban en revisión vuelven a mostrarse como "Reemplazada", con la observación "Revisión resuelta: cliente aceptó v2".

**Regla de cada empresa:** en la hoja Empresa, la fila `aceptar_reemplazada_vigente` decide si una versión reemplazada que todavía está vigente se puede aceptar (`sí`) o se envía a revisión de Ventas (`no`, el valor por defecto). Las versiones vencidas siempre van a revisión.

### Escenario de prueba

```
python -m herramientas.escenario_demo
```

Ejecuta el caso completo en su propia carpeta (`demo_escenario/`, sin tocar la planilla de trabajo) con fechas fijas, e imprime el Registro después de cada paso:

| Paso | Qué pasa | v1 | v2 |
|---|---|---|---|
| 1 · 05/12 | Se crea COT-015 v1: 20 sacos de cemento a $5.000, vigente 7 días | Vigente · $100.000 | |
| 2 · 08/12 | El cemento sube a $5.400 y se crea la v2 | Reemplazada por v2 · $100.000 | Vigente · $108.000 |
| 3 · 14/12 | El cliente acepta la v1, que venció el 12/12 | **Pendiente revisión Ventas** | Vigente |
| 4 · 14/12 | El cliente acepta la v2 | Reemplazada por v2 (revisión resuelta) | **Aceptada** (stock: 120 → 100) |

En el paso 3 el programa muestra `⚠️ COT-015 v1 fue reemplazada por v2 y venció el 12/12/2026. Revisar con Ventas.` El PDF de la v1 sigue mostrando $5.000: nunca se modifica.

### Planillas creadas antes de las versiones

La primera vez que se abre el programa (o se procesa) con una planilla antigua, se le agregan las columnas nuevas y la hoja Registro, sin perder datos: las cotizaciones existentes pasan a ser v1. **Antes de convertirla se guarda una copia de respaldo** del archivo original en `datos/respaldos/` (por ejemplo `cotizaciones_respaldo_2026-12-05_15-30-12.xlsx`). Si ya existe un respaldo con ese nombre, se agrega un número (`..._15-30-12_2.xlsx`): un respaldo nunca reemplaza a otro.

---

## Cómo llenar la planilla

La planilla tiene 5 hojas. Las columnas con **encabezado azul** las llena el usuario; las de **encabezado gris** las llena una fórmula o el programa, así que no se escriben.

### 1. `Empresa`: se llena una sola vez

| campo | Obligatorio | Ejemplo |
|---|---|---|
| `razon_social` | ✅ | Ferretería El Martillo SpA |
| `rut` | ✅ | 77.654.321-7 (se valida el dígito verificador) |
| `giro` | | Venta al por menor de artículos de ferretería |
| `direccion` | ✅ | Av. Ejemplo 1234, Santiago |
| `telefono` | ✅ | +56 9 1234 5678 |
| `email` | ✅ | ventas@gmail.com |
| `sitio_web` | | www.miferreteria.cl (si está vacío, no aparece) |
| `logo` | | `assets/logo.png`: ruta **relativa a la carpeta de la planilla**. PNG o JPG |
| `validez_dias` | ✅ | 15 |
| `condiciones_pago` | ✅ | 50% al confirmar y 50% contra entrega |
| `aceptar_reemplazada_vigente` | | `no` (por defecto) o `sí`: regla para aceptar versiones reemplazadas que siguen vigentes |

- Si falta un dato obligatorio o está mal, **no se genera ningún PDF** y el reporte dice qué corregir.
- **Logo:** si la celda está vacía, el PDF sale sin logo. Si tiene una ruta pero el archivo no existe, el PDF también sale sin logo y el reporte muestra una advertencia. Basta con copiar el archivo a la carpeta `assets/` para que aparezca.

### 2. `Inventario`: la empresa lo mantiene al día

| codigo | descripcion | unidad | precio_unitario_iva | stock |
|---|---|---|---|---|
| CEM-25 | Cemento saco 25 kg | saco | 5490 | 120 |

- **Los precios van con IVA incluido.** Al cambiar un precio aquí, las cotizaciones y versiones **nuevas** usan el precio nuevo; las ya emitidas conservan el suyo.
- Si un precio está vacío, el producto no aparece en el formulario y una cotización que lo use no genera PDF. Un stock negativo se cuenta como 0 al aceptar: no se descuenta de ese producto (no queda más negativo) y se anota como faltante. Ambos casos, y los códigos repetidos, se avisan con su celda al procesar.
- El código debe ser único. El `stock` lo actualiza el programa al aceptar o rechazar cotizaciones; también se puede corregir a mano. Cuando llega mercadería que espera una cotización aceptada, conviene usar **Registrar reposición**.

### 3. `Cotizaciones`: una fila por versión de cotización

| n_cotizacion | fecha | rut_cliente | razon_social | contacto | email | observaciones | estado ▼ | stock_descontado | version | validez_dias | vence | total | fecha_respuesta | falta_stock |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| 15 | 05-12-2026 | 76.123.456-0 | Constructora Los Robles SpA | Ana Pérez | ana@ejemplo.cl | Despacho incluido | pendiente | | 1 | 7 | *12-12-2026* | *$100.000* | | |

- `estado` tiene una lista desplegable: `pendiente` (el valor si se deja vacío), `aceptada`, `rechazada` o `revision_ventas`. Para aceptar conviene usar el botón **Registrar aceptación**, que valida la versión.
- `version`: vacío significa 1. Una versión nueva es otra fila con el mismo número y `version` 2, 3...
- `validez_dias`: vacío significa el valor de la hoja Empresa.
- `stock_descontado`, `vence`, `total`, `fecha_respuesta` y `falta_stock` **no se escriben a mano**: los llena el programa.
- `observaciones` **sale en el PDF**: por eso el faltante de stock no se anota ahí, sino en `falta_stock` (por ejemplo `1 ESM-01; 2 PVC-110`), que solo se ve en el Registro.

### 4. `Detalle`: los productos de cada cotización

| n_cotizacion ✏️ | codigo ▼ ✏️ | cantidad ✏️ | descripcion | unidad | precio_unitario_iva | total | version ✏️ | precio_emitido |
|---|---|---|---|---|---|---|---|---|
| 1001 | CEM-25 | 40 | *Cemento saco 25 kg* | *saco* | *$5.490* | *$219.600* | | *$5.490* |

- **Solo se escriben las 3 primeras columnas** (y `version`, si el producto es de una versión 2 o posterior). `codigo` tiene una lista desplegable con los códigos del Inventario, y Excel rechaza cantidades de 0 o menos.
- Las columnas grises son **fórmulas** (BUSCARV) que muestran la descripción y el precio mientras se escribe. Si un código no existe, aparece *¡Código no existe!*.
- El programa **no usa esas fórmulas**: vuelve a buscar todo en el Inventario. Así, aunque alguien escriba encima de una fórmula, el PDF sale correcto.
- `precio_emitido` lo escribe el programa al generar el PDF: es el precio **congelado** de esa versión. Las fórmulas muestran el precio actual; el programa usa el emitido.

### 5. `Registro`: la escribe solo el programa

El historial de todas las versiones con su estado al día de hoy (ver [Versiones y registro de estados](#versiones-y-registro-de-estados)). Si alguien la edita, el próximo proceso la deja como corresponde.

### Stock: qué pasa según el estado

| estado | stock_descontado | El programa... |
|---|---|---|
| `aceptada` | vacío | **Descuenta** el stock y anota la fecha. Si no alcanza, descuenta lo que hay y anota el resto en `falta_stock` |
| `aceptada` | con fecha | Nada (ya lo hizo; nunca descuenta dos veces) |
| `pendiente` / `rechazada` | con fecha | **Devuelve** lo que se descontó (sin lo que faltaba) y borra la fecha |
| `pendiente` / `rechazada` | vacío | Nada |

Una **cotización no es una venta**: el stock solo baja cuando el cliente acepta. El inventario nunca queda negativo.

**Si no hay stock suficiente** (por ejemplo, piden 3 ESM-01 y hay 2):
1. Se descuenta lo disponible: ESM-01 queda en 0, y los **demás productos** de la cotización se descuentan completos.
2. Lo que falta queda en `falta_stock` (`1 ESM-01`) y el Registro muestra **Aceptada – falta stock**, en naranjo fuerte, con `Falta stock: 1 ESM-01` en Observaciones.
3. Cuando llega la mercadería, **Registrar reposición** suma las unidades al Inventario y completa lo que falta. Si llega menos, se actualiza lo que falta; si llega más, el resto queda en stock.

**Si varias cotizaciones aceptadas piden el mismo producto**, el stock se reparte por **fecha de aceptación** (la que se aceptó antes, primero). Con la misma fecha, va primero el número menor. Lo mismo vale para la reposición: si otra cotización aceptada antes espera ese producto, se completa primero.

---

## Decisiones de diseño

- **Python no confía en las fórmulas de Excel.** openpyxl escribe fórmulas pero no las calcula (eso lo hace Excel al abrir el archivo), así que su valor puede no existir. Las fórmulas son solo para que el usuario vea los datos; el programa busca todo en `Inventario`.
- **BUSCARV y no BUSCARX.** BUSCARX solo existe en Excel 2021/365; en versiones anteriores la celda muestra `#¿NOMBRE?`.
- **Lista desplegable vinculada a un nombre** (`CodigosInventario`), no directamente a otra hoja: es lo más compatible entre versiones de Excel, y el programa la vuelve a crear cada vez que guarda.
- **Precios con IVA.** `neto = total / 1,19` e `IVA = total − neto`: como el IVA se obtiene **restando**, siempre cuadra. Para redondear se usa `Decimal` ("0,5 sube"), porque el `round()` de Python usa redondeo bancario.
- **Errores y advertencias.** Un error impide generar el PDF; una advertencia (por ejemplo, poco stock) se informa pero no lo impide. Cada cotización lista **todos** sus problemas a la vez.
- **Los PDF no se sobrescriben.** Los precios cambian, pero el PDF enviado es un compromiso con el cliente. Por eso una corrección es una **versión nueva**, no un cambio de la anterior.
- **Precios congelados al emitir.** Antes el precio se leía del Inventario cada vez; ahora cada versión guarda su `precio_emitido`, su vigencia y su total. Así la v1 conserva $5.000 aunque el cemento suba a $5.400.
- **El Registro se calcula, no se escribe a mano.** Los datos reales están en Cotizaciones; el Registro se arma de nuevo con la fecha de hoy. "Vencida" y "Reemplazada" no se guardan, se calculan: nunca quedan desactualizados.
- **Reglas de aceptación sin Excel.** `versiones.py` decide qué pasa con una aceptación usando solo datos y fechas, sin leer archivos: se testea con fechas fijas (por ejemplo, "hoy es 14/12").
- **Columnas nuevas al final.** Las de versiones se agregaron después de las antiguas para no mover sus letras: las planillas que ya existían siguen funcionando y se convierten solas, con respaldo previo.
- **Movimientos de stock idempotentes.** La columna `stock_descontado` permite ejecutar el programa muchas veces sin descontar dos veces.
- **Un módulo por responsabilidad.** `inventario.py` calcula los movimientos **sin tocar archivos** (por eso es fácil de testear) y `escritura.py` los aplica.
- **Lógica separada de la pantalla.** `proceso.py` no imprime ni dibuja nada: retorna un `Resultado`. La pestaña "Procesar planilla" y `generar.py` (consola) lo muestran cada una a su manera, así que se comportan igual y la lógica se testea sin abrir ventanas.
- **Cada problema sabe dónde está.** `lectura.py` recuerda la fila de Excel de cada dato, y cada problema guarda su columna y una sugerencia (`Problema` hereda de `str`, así el resto del código lo sigue tratando como texto). `proceso.py` lo traduce a una celda, por ejemplo `Detalle B16`.

## Estructura del código

```
demo1-generador-documentos/
├── app.py                     ← programa con pestañas (tkinter): formulario, procesar y registro
├── generar.py                 ← versión de consola de "Procesar planilla"
├── Abrir_cotizaciones.bat     ← doble clic para abrir app.py
├── generador/
│   ├── config.py              ← rutas compartidas
│   ├── plantilla.py           ← hojas, columnas, fórmulas BUSCARV y listas desplegables
│   ├── lectura.py             ← Excel → datos de Python (recuerda la fila de cada dato)
│   ├── validaciones.py        ← RUT (módulo 11), hoja Empresa, cotizaciones vs Inventario
│   ├── proceso.py             ← "Procesar planilla" sin pantalla: retorna un Resultado
│   ├── versiones.py           ← números COT-015-v2, estados y reglas de aceptación (sin Excel)
│   ├── registro.py            ← escribe la hoja Registro
│   ├── operaciones.py         ← emitir, crear versión nueva y registrar aceptación
│   ├── inventario.py          ← completar productos y calcular movimientos de stock
│   ├── escritura.py           ← guardar en el Excel (y respaldo antes de convertir)
│   ├── calculos.py            ← neto, IVA, total, formato $1.234.567
│   └── pdf.py                 ← diseño del documento (reportlab)
├── herramientas/
│   ├── crear_planilla_ejemplo.py  ← crea la planilla y el logo de ejemplo
│   ├── escenario_demo.py      ← escenario COT-015 v1 → v2 → aceptaciones
│   ├── crear_planilla_prueba.py   ← planilla de prueba de otro rubro, con errores a propósito
│   └── crear_capturas.py      ← vuelve a crear las capturas de docs/ (con la planilla de prueba)
├── Abrir_prueba.bat           ← abre el programa con la planilla de prueba
├── tests/                     ← 218 tests con pytest (solo usan carpetas temporales)
├── datos_ejemplo/             ← planilla y logo ficticios (no se modifican)
├── datos/                     ← planilla de trabajo y respaldos (no se sube al repo)
├── salida/                    ← PDF generados (no se suben al repo)
├── demo_escenario/            ← resultado del escenario de prueba (no se sube al repo)
└── pruebas/                   ← planilla de prueba y sus PDF (no se sube al repo)
```

## Instalación (desarrollo)

Requiere Python 3.12 o superior.

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
pytest                                       # ejecutar los tests
python -m herramientas.crear_planilla_ejemplo  # regenerar la planilla de ejemplo
python -m herramientas.escenario_demo          # escenario de versiones y aceptaciones
python -m herramientas.crear_planilla_prueba   # planilla de prueba (distribuidora de alimentos)
```

Los tests trabajan solo en carpetas temporales. `tests/conftest.py` compara `datos/`, `salida/`, `datos_ejemplo/` y `demo_escenario/` antes y después de ejecutarlos, y la ejecución falla si algún test escribió en ellas. `tests/test_app.py` abre la ventana de verdad y la cierra sola; por eso `pytest.ini` usa `--capture=sys`, ya que en Windows la captura por defecto impide a Tcl/Tk leer sus archivos.

### Probar con otra planilla

`python -m herramientas.crear_planilla_prueba` crea `pruebas/planilla_distribuidora.xlsx`: una distribuidora de alimentos ficticia, con 20 productos, otros clientes y tres errores a propósito en el Inventario (precio vacío, código repetido y stock negativo). Para abrirla **sin tocar la planilla real**:

- doble clic en `Abrir_prueba.bat`, o
- `python app.py pruebas/planilla_distribuidora.xlsx` (la ventana lo indica con **[PRUEBA: ...]** en el título), o
- `python generar.py pruebas/planilla_distribuidora.xlsx` (versión de consola).

Con otra planilla, los PDF quedan en una carpeta `salida/` junto a ella (aquí, `pruebas/salida/`), no en la carpeta `salida/` real.

## Limitaciones conocidas

- Si se modifica a mano en el Excel el `Detalle` de una versión ya emitida, el programa no lo detecta: lo correcto es crear una versión nueva. Si ya se descontó su stock, la devolución usa las cantidades nuevas.
- Se congela el precio de cada producto, pero no su descripción: si se cambia la descripción en el Inventario y se vuelve a generar un PDF borrado, saldrá con la descripción nueva.
- Los PDF generados antes de las versiones (`cotizacion_1001_...pdf`) se mantienen; al procesar se crean los nuevos (`cotizacion_COT-1001-v1_...pdf`) junto a ellos.
- El programa guarda la planilla con openpyxl: se conservan los formatos, las fórmulas y las listas, pero no gráficos ni imágenes que alguien agregue al Excel.
- Si el Excel está abierto, Windows no deja guardar: el programa lo revisa **antes** de hacer cualquier cambio, lo avisa (ventana de aviso en Procesar y Nueva cotización, franja roja en Registro) y no modifica nada. Hay que cerrar el archivo y repetir la acción.

## Próximos pasos

- [x] Formulario para el vendedor (tkinter)
- [x] Hoja Empresa con logo y condiciones
- [x] Inventario con stock y descuento al aceptar
- [x] Una sola app con pestañas y reporte de errores con hoja, celda y cómo corregir
- [x] Versiones de cotización, hoja Registro y validación de aceptaciones
- [x] Registrar la aceptación de una cotización desde el programa
- [x] Aceptar con stock insuficiente (descuento parcial) y registrar la reposición
- [ ] Registrar un rechazo desde el programa (hoy se cambia en el Excel)
- [ ] Buscar y reimprimir cotizaciones anteriores desde el formulario
- [ ] Empaquetar como `.exe` con PyInstaller (sin instalar Python)

## Tecnologías

Python · tkinter · pandas · openpyxl · reportlab · Pillow · pytest
