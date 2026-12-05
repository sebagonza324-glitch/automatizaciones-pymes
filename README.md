<div align="center">

# Cotizador para pymes: de Excel a PDF, con versiones, aceptaciones y control de stock

**Herramientas simples para que las pequeñas empresas chilenas dejen de escribir los mismos datos dos o tres veces.**

![Python](https://img.shields.io/badge/Python-3.12+-3776AB?logo=python&logoColor=white)
![Tests](https://img.shields.io/badge/tests-218%20pasando-2EA44F?logo=pytest&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-openpyxl%20·%20pandas-217346?logo=microsoftexcel&logoColor=white)
![PDF](https://img.shields.io/badge/PDF-reportlab-B3261E)
![Interfaz](https://img.shields.io/badge/interfaz-tkinter-1F4E78)
![Datos](https://img.shields.io/badge/datos-100%25%20ficticios-lightgrey)

</div>

## En pocas palabras

Un programa para pequeñas empresas que **arma cotizaciones en PDF a partir de una planilla Excel**. El vendedor elige al cliente y los productos; los precios, el IVA y el total se calculan solos, y el documento sale con el logo y las condiciones de la empresa.

Además lleva el control de cada cotización (vigente, vencida, corregida o aceptada) y, cuando el cliente acepta, **descuenta los productos del inventario**. Si falta stock, lo anota para cuando llegue la mercadería.

No hay que cambiar de sistema ni saber programar: funciona con Excel en un computador con Windows y se abre con doble clic.

---

## La idea

Muchas pymes trabajan con **Excel, la facturación del SII y WhatsApp por separado**: copian el mismo cliente, el mismo precio y el mismo producto de un lado a otro. Eso cuesta horas cada semana y provoca errores.

Este repositorio reúne demos de **"pegamento"**: programas pequeños que conectan lo que la empresa **ya usa**, sin obligarla a cambiar de sistema ni a pagar un software grande.

| # | Demo | Qué resuelve | Estado |
|:-:|---|---|:-:|
| 1 | [**Generador de cotizaciones**](demo1-generador-documentos/) | De una planilla Excel a un PDF profesional, con inventario, stock y versiones | Funcional |
| 2 | Conector ventas ↔ inventario | No digitar dos veces una venta | Planificado |
| 3 | Cobranza automática | Recordatorios según vencimiento y cruce con la cartola del banco | Planificado |

---

## Demo 1 · Generador de cotizaciones

> El vendedor solo escribe **quién es el cliente** y **qué productos quiere (código + cantidad)**. Los precios, las descripciones, el logo, el IVA y las condiciones de pago salen solos, y cuando el cliente acepta, **el stock se descuenta automáticamente**. Si hay que corregir una cotización ya enviada, se crea una **versión nueva** y la original se conserva tal cual.

<table>
  <tr>
    <td align="center"><b>Nueva cotización</b></td>
    <td align="center"><b>PDF generado</b></td>
  </tr>
  <tr>
    <td><img src="demo1-generador-documentos/docs/formulario.png" alt="Formulario de cotización" width="480"></td>
    <td><img src="demo1-generador-documentos/docs/ejemplo_cotizacion.png" alt="Cotización en PDF" width="380"></td>
  </tr>
</table>

### Antes y después

| Antes | Con el generador |
|---|---|
| Copiar a mano precio y descripción de cada producto | Se elige el código de una lista y el resto sale del inventario |
| Calcular neto e IVA con calculadora | Neto + IVA = total, **siempre cuadra** |
| Un RUT mal escrito se descubre cuando el cliente reclama | El RUT se valida **mientras se escribe** |
| Actualizar el stock a mano después de cada venta | Al marcar la cotización como `aceptada`, el stock baja solo |
| "¿Por qué no salió esta cotización?" | Un reporte dice **la hoja, la celda y cómo corregirlo** |
| Corregir una cotización enviada y perder la original | Cada corrección es una **versión nueva** (COT-015-v2) con su propio PDF |
| El cliente acepta una cotización vieja, con precios que ya no corren | El programa detecta que está **vencida o reemplazada** y la deja pendiente de revisión de Ventas |

### Funcionalidades

- **Un solo programa, dos pestañas.** Se abre con doble clic y no hace falta saber programar.
- **Validación en vivo.** El RUT chileno se revisa con el algoritmo **módulo 11** mientras se escribe, y los clientes que ya cotizaron se completan solos.
- **Inventario con stock.** Se busca un producto escribiendo parte del nombre ("taladro"). Si se cotiza más de lo que hay, el programa avisa pero no bloquea.
- **PDF profesional.** Incluye logo, datos de la empresa, fecha de validez, condiciones de pago y totales en formato chileno ($1.234.567).
- **Stock automático y seguro.** Se descuenta al aceptar, **nunca dos veces**, se devuelve si la cotización se rechaza después y **nunca queda negativo**.
- **Versiones de cotización.** Corregir una cotización enviada crea COT-015-v2 con su propio PDF; la v1 conserva para siempre sus precios, su total y su fecha de vigencia.
- **Registro de estados.** Una hoja "Registro" muestra cada versión como Vigente, Vencida (se calcula sola con la fecha), Reemplazada por vX, Aceptada o Pendiente revisión Ventas.
- **Aceptaciones validadas.** Al registrar qué versión aceptó el cliente, el programa revisa que sea la más reciente y que siga vigente; si no, muestra una alerta y la deja pendiente para Ventas. Solo puede haber una versión aceptada, y cada empresa decide si acepta versiones reemplazadas que siguen vigentes.
- **Falta de stock sin perder la venta.** Si se acepta una cotización y no alcanza el stock, se descuenta lo que hay y queda «Aceptada – falta stock». Cuando llega la mercadería, se registra la reposición y la cotización se completa.
- **Inventario revisado completo.** Al procesar se avisan los precios vacíos, el stock negativo y los códigos repetidos, con su celda, aunque ningún producto se esté cotizando.
- **Errores que se entienden.** Cada problema dice dónde está (por ejemplo `Detalle B16`) y cómo arreglarlo.
- **Excel amigable.** Tiene listas desplegables de códigos y fórmulas **BUSCARV** que muestran el precio mientras se escribe.

<div align="center">
<img src="demo1-generador-documentos/docs/registro.png" alt="Pestaña Registro y aceptaciones con cotizaciones en distintos estados" width="760">
<br><sub>Pestaña <b>Registro y aceptaciones</b>: cada versión con su estado y su color. El cliente aceptó la COT-2002 v1, que ya fue reemplazada por la v2: el programa no la acepta sola y avisa a Ventas.</sub>
</div>
<br>

<div align="center">
<img src="demo1-generador-documentos/docs/procesar.png" alt="Pestaña Procesar planilla con el reporte de errores" width="760">
<br><sub>Pestaña <b>Procesar planilla</b>: resumen, errores con su celda exacta y PDF generados.</sub>
</div>

### Cómo funciona

```mermaid
flowchart LR
    F["Formulario<br/>Nueva cotización"] -->|guarda| X
    X["Planilla Excel<br/>Empresa · Inventario<br/>Cotizaciones · Detalle"] --> V{"Validaciones"}
    V -->|sin errores| P["PDF de la<br/>cotización"]
    V -->|con errores| R["Reporte:<br/>hoja, celda y<br/>cómo corregir"]
    V -->|estado = aceptada| S["Descuento<br/>de stock"]
    S -->|actualiza| X
    X --> G["Hoja Registro<br/>estados al día de hoy"]
    A["Registrar<br/>aceptación"] -->|valida versión<br/>y vigencia| X
```

La planilla tiene **5 hojas**, y el usuario solo llena lo que le corresponde:

| Hoja | Quién la llena | Qué contiene |
|---|---|---|
| **Empresa** | El dueño, una sola vez | Razón social, RUT, logo, validez, condiciones de pago |
| **Inventario** | La empresa, cuando cambian precios o stock | Código, descripción, precio con IVA, stock |
| **Cotizaciones** | El vendedor (o el formulario) | Una fila por versión: cliente, vigencia y estado |
| **Detalle** | El vendedor (o el formulario) | Solo **código + cantidad**; el precio de cada versión queda congelado al emitirla |
| **Registro** | Solo el programa | Historial de versiones con su estado al día de hoy |

La guía completa para llenar la planilla está en el [README de la demo](demo1-generador-documentos/README.md#cómo-llenar-la-planilla).

---

## Probarlo en 1 minuto

Requiere **Python 3.12 o superior** en Windows.

```powershell
git clone https://github.com/sebagonza324-glitch/automatizaciones-pymes.git
cd automatizaciones-pymes
python -m venv .venv
.venv\Scripts\activate
pip install -r demo1-generador-documentos\requirements.txt

cd demo1-generador-documentos
python app.py
```

Para probarlo:
1. En la pestaña **Procesar planilla**, presiona **▶ Procesar**. Se generan 3 PDF y aparecen los errores que la planilla de ejemplo trae **a propósito**.
2. En **Nueva cotización**, escribe el RUT `76.123.456-0`: el cliente se completa solo. Agrega "taladro" con cantidad 2 y guarda.
3. Presiona **Corregir cotización (nueva versión)**, escribe el número que se acaba de crear, cambia la cantidad y guarda: se crea la v2 y en la pestaña **Registro y aceptaciones** la v1 aparece como "Reemplazada por v2".
4. Para ver el caso completo de versiones y aceptaciones, ejecuta `python -m herramientas.escenario_demo`: crea COT-015 v1, sube el precio del cemento, crea la v2, el cliente acepta la v1 vencida (queda pendiente para Ventas) y luego la v2 (queda aceptada). Muestra el Registro después de cada paso.

---

## Decisiones técnicas destacadas

<details>
<summary><b>¿Por qué el programa no confía en las fórmulas de Excel?</b></summary>
<br>
openpyxl <b>escribe</b> fórmulas, pero no las <b>calcula</b>: eso lo hace Excel al abrir el archivo. Si nadie lo abrió, la celda no tiene valor. Además, un usuario podría escribir encima de una fórmula. Por eso las fórmulas BUSCARV son solo para que la persona <i>vea</i> el precio, y Python siempre busca el dato real en la hoja Inventario.
</details>

<details>
<summary><b>¿Por qué el IVA se calcula restando y no multiplicando?</b></summary>
<br>
Los precios vienen con IVA incluido. Si se calcula <code>neto = total / 1,19</code> y además <code>IVA = neto × 0,19</code>, al redondear cada uno por separado puede faltar o sobrar $1. Calculando <code>IVA = total − neto</code>, la suma <b>siempre</b> da el total. Además, para redondear se usa <code>Decimal</code>, porque el <code>round()</code> de Python usa "redondeo bancario" (<code>round(2.5) == 2</code>).
</details>

<details>
<summary><b>¿Cómo se evita descontar el stock dos veces?</b></summary>
<br>
Cuando el programa descuenta, anota la fecha en la columna <code>stock_descontado</code>. Si esa columna ya tiene fecha, no vuelve a descontar, así que se puede procesar la planilla las veces que se quiera. Si la cotización deja de estar aceptada, devuelve el stock y borra la fecha. Además, las devoluciones se procesan <b>antes</b> que los descuentos, para liberar unidades.
</details>

<details>
<summary><b>¿Por qué no se sobrescriben los PDF ya generados?</b></summary>
<br>
Los precios del inventario cambian, pero el PDF que se le envió al cliente es un <b>compromiso</b> con los precios de ese día. Por eso un PDF existente nunca se reemplaza; para regenerarlo, hay que borrarlo a propósito.
</details>

<details>
<summary><b>¿Cómo se conservan los precios de una versión antigua?</b></summary>
<br>
Antes, el precio se leía del Inventario cada vez que se generaba el PDF. Ahora, al emitir una versión, el programa guarda en la columna <code>precio_emitido</code> el precio usado, junto con la fecha de vencimiento y el total. Si el cemento sube de $5.000 a $5.400, la v1 sigue valiendo $100.000 y la v2 se emite con el precio nuevo. Los estados "Vencida" y "Reemplazada" no se guardan: se calculan cada vez con la fecha de hoy, así que nunca quedan desactualizados.
</details>

<details>
<summary><b>¿Cómo se actualizan las planillas que ya existían?</b></summary>
<br>
Las columnas de versiones se agregaron <b>al final</b> de cada hoja para no mover las letras de las antiguas. Si el programa encuentra una planilla sin ellas, primero guarda una <b>copia de respaldo</b> del archivo original y luego le agrega lo que falta; las cotizaciones existentes pasan a ser v1.
</details>

<details>
<summary><b>¿Cómo sabe cada error en qué celda está?</b></summary>
<br>
Al leer el Excel, cada dato recuerda su número de fila. Cada problema se guarda en una clase <code>Problema</code> que <b>hereda de <code>str</code></b>: se comporta como texto (el resto del código no tuvo que cambiar), pero además guarda la columna y una sugerencia para corregirlo. Después se traduce a una celda, por ejemplo <code>Detalle B16</code>.
</details>

<details>
<summary><b>¿Por qué la lógica está separada de la pantalla?</b></summary>
<br>
<code>proceso.py</code> no imprime ni dibuja nada: devuelve un objeto <code>Resultado</code>. La ventana (<code>app.py</code>) y la versión de consola (<code>generar.py</code>) solo lo muestran. Así ambas se comportan igual, y la lógica se puede testear sin abrir ventanas.
</details>

---

## Estructura

```
automatizaciones-pymes/
└── demo1-generador-documentos/
    ├── app.py                  ← programa con pestañas (formulario, procesar, registro)
    ├── generar.py              ← versión de consola
    ├── generador/
    │   ├── lectura.py          ← Excel → datos de Python
    │   ├── validaciones.py     ← RUT módulo 11, Empresa, cotizaciones
    │   ├── inventario.py       ← completar productos y movimientos de stock
    │   ├── calculos.py         ← neto, IVA, total
    │   ├── pdf.py              ← diseño del documento
    │   ├── proceso.py          ← "Procesar planilla" sin pantalla
    │   ├── versiones.py        ← versiones, estados y reglas de aceptación
    │   ├── registro.py         ← hoja Registro
    │   ├── operaciones.py      ← emitir, nueva versión, registrar aceptación
    │   ├── escritura.py        ← guardar en Excel conservando el formato
    │   └── plantilla.py        ← hojas, fórmulas BUSCARV y listas desplegables
    ├── herramientas/           ← planilla de ejemplo y escenario de prueba
    ├── tests/                  ← 218 tests con pytest
    └── datos_ejemplo/          ← planilla y logo ficticios
```

## Tests

```powershell
cd demo1-generador-documentos
pytest
```

Los **218 tests** cubren: el algoritmo del RUT (incluidos los RUT que terminan en K y entradas inválidas), el redondeo del IVA, la validación de la hoja Empresa, los códigos que no existen, los movimientos de stock (por ejemplo, dos cotizaciones aceptadas compitiendo por las mismas unidades, el descuento parcial cuando falta stock y la reposición), la ubicación exacta de cada error, la generación de PDF con y sin logo, y las versiones: precios congelados, estados con fechas fijas, las reglas de aceptación, el escenario completo, la conversión de planillas antiguas con respaldo, la revisión del Inventario (precio vacío, stock negativo y código repetido, cada uno con su celda), la apertura real de la ventana con un precio vacío, y la planilla abierta en Excel (no se genera ningún PDF a medias y, al cerrarla y procesar, la cotización pasa de Sin emitir a Vigente y se puede aceptar).

Los tests solo usan carpetas temporales: `tests/conftest.py` revisa que no se haya escrito nada en las carpetas reales del proyecto.

---

## Próximos pasos

- [x] Generador de cotizaciones con formulario, inventario y stock
- [x] Versiones de cotización, registro de estados y validación de aceptaciones
- [ ] Empaquetar como `.exe` para usarlo sin instalar Python
- [ ] Reimprimir cotizaciones anteriores y registrar rechazos desde el programa
- [ ] **Demo 2:** conector ventas ↔ inventario
- [ ] **Demo 3:** cobranza automática con recordatorios y cruce con la cartola del banco

---

<div align="center">

Hecho por **Sebastián González**, estudiante de Ingeniería Civil Informática (UNAB, Chile)

<sub>Todos los datos del repositorio son ficticios. "Ferretería El Martillo SpA" no existe.</sub>

</div>
