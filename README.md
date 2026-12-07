# counting-cars

Gestión de albaranes, trabajos, piezas y abonos de un taller mecánico sobre **Google Sheets + Apps Script**.
Los albaranes escaneados (PDF en una carpeta de Drive) y las facturas quincenales del proveedor los lee **Gemini**;
el resto son fórmulas de la hoja. Diseñado para que sea sencillo de entender y fácil de depurar.

## Cómo funciona (las reglas de negocio)

| Pestaña | Qué es |
|---|---|
| **Albaranes** | Una fila por albarán (escaneado o a mano). Suma su precio al *trabajo* sin pagar de esa matrícula, o abre uno nuevo. |
| **Trabajos** | Un trabajo = una reparación de un coche. Nº = último dígito + letras + contador (`7853KCC` → `3KCC-1`). Recambios y beneficio salen por fórmula. Puede haber varios trabajos sin pagar del mismo coche. |
| **Piezas** | Líneas de cada albarán, cada una con un **ID** fijo. El check **Reembolso** resta esa pieza del precio facturable del albarán y del trabajo. **Abonada a mano** (fecha): RM la ha abonado por otra vía. |
| **Abonos** | **Informe**: se rehace solo desde Piezas y Líneas RM, no se edita. Piezas pedidas y abonos de RM (`Abonada` / `Abonada (a mano)` / `Sin abonar` / `Sin solicitar`) desde la fecha `ABONOS_DESDE` de Config (lo pendiente sale siempre), lo más reciente arriba. El nº de albarán es un enlace a su PDF (también en Piezas). |
| **Cuadre RM** | Por quincena: albaranes RM ↔ abonado ↔ factura RM (el año, en B1); y lo pendiente de RM. |
| **Coches** | Matrícula, cliente y coche (se rellena a mano). |
| **Resumen** | Ingresos, recambios y beneficio por mes, gastos fijos y gráficos anuales. |
| **Clientes** | Un cliente por fila: su **Nombre** es el texto de la columna Cliente de Coches (así un cliente tiene varios coches); NIF, dirección… para facturar. Un cliente nuevo escrito en Coches se añade solo. |
| **Ficha cliente** | Se elige el cliente en B1 y salen sus datos, coches, trabajos, presupuestos y facturas (con su PDF) y lo pendiente de cobro. Sólo fórmulas. |
| **Presupuestos**, **Facturas** | Una fila por documento. *Líneas documento* (oculta): las líneas de los dos (concepto, cantidad, precio, dto; importe e IVA son fórmulas). |
| *Facturas RM, Líneas RM* | Datos leídos de las facturas quincenales (una fila por línea) y de los albaranes de abono escaneados. En cada abono, **ID pieza** = la pieza abonada (se pone sola; se corrige a mano, `NO` = de ninguna). |
| *Config, Registro, Diagnóstico* | Ajustes, historial de incidencias y buscador de problemas. |

**Ctrl+Alt+Shift+1** (Mac: ⌘+⌥+⇧+1), en cualquier pestaña de datos, salta a la primera fila libre (a la Matrícula si la tiene). **Ctrl+Alt+Shift+2** = Nuevo presupuesto (con la fila del trabajo seleccionada), **Ctrl+Alt+Shift+3** = Editar líneas del presupuesto seleccionado, **Ctrl+Alt+Shift+4** = Generar PDF (en Presupuestos, Facturas o Líneas documento).

Presupuestos y facturas (menú **Counting Cars**):

1. **Nuevo presupuesto** con una fila de Trabajos seleccionada: líneas con las piezas de sus albaranes **sin** las de Reembolso (precio = PVP de tarifa, o coste + `MARGEN_PIEZAS`) y una de mano de obra (`PRECIO_HORA`). Nº `P-2026-0001`.
2. *Líneas documento* está oculta: se abre al crear el presupuesto o con **Editar líneas del presupuesto** (en Presupuestos), filtrada por ese presupuesto (sus líneas y las filas vacías, para añadir más; una línea nueva sin nº recibe el del presupuesto); arriba, el total sin IVA, el IVA y el total con IVA de las líneas que se ven. Se retocan precios (sin IVA), cantidades o descuentos y **Generar PDF** (desde la misma pestaña, con cualquier celda seleccionada) lo guarda en `Drive/Taller/Presupuestos/<año>`, vuelve a Presupuestos y enseña el PDF en una vista previa (con un enlace para abrirlo en otra pestaña) (se puede regenerar: el PDF anterior va a la papelera). El filtro se pone al final de cada acción (después de escribir), por la regla de los filtros de abajo; la pestaña se vuelve a ocultar al abrir la hoja y al generar el PDF o emitir la factura.
3. **Emitir factura** sobre el presupuesto: nº correlativo sin huecos `F-2026-0001` (con bloqueo), líneas copiadas, totales y datos del cliente guardados como valores, fila en *Facturas*, PDF en `Drive/Taller/Facturas/<año>`, total en la columna Factura del trabajo (sólo si estaba vacía) y filas protegidas (con aviso). Una factura emitida no se regenera ni se renumera: si hay un error, rectificativa.
   PDF: cliente a la izquierda y taller a la derecha, líneas con su IVA y total, y al pie sólo «Pago por transferencia a `TALLER_IBAN`». El presupuesto no lleva título; la factura, «FACTURA». El IVA total es la suma del de cada línea.
4. **Anular factura** (en Facturas; para una emitida por error que no ha llegado al cliente): la fila se queda con su nº y Estado «Anulada» (la numeración no tiene huecos), el PDF va a la papelera, el presupuesto vuelve a «Emitido» sin factura y se vacía la columna Factura del trabajo si tenía ese total. El flujo de n8n que sube las emitidas a Box la quita de Box si sigue en `EMITIDAS/PENDIENTES`.
5. Datos del taller, series y carpetas: claves `TALLER_*`, `SERIE_*`, `CARPETA_FACTURAS` / `CARPETA_PRESUPUESTOS` en Config.

Reglas clave:

- **Precio - abonos (Albaranes) = precio con IVA − piezas con Reembolso ✓ de ese albarán.** No se guarda: es una fórmula. En Trabajos, su suma es «Precio - abono». Un segundo escaneo con **R** manuscrita sólo marca la pieza. Sólo cuenta una R sola junto a la línea: nombres, matrículas o números escritos a mano no son reembolsos.
- Albarán que ya existe **con R** → marca las piezas. **Sin R** → escaneo duplicado: se ignora. La pieza de la R se busca dentro del albarán: por referencia; si no la hay, por importe (entre varias con ese importe, la de referencia más parecida). Si empatan no se marca ninguna y se avisa.
- Albarán con **misma matrícula, fecha e importe** que otro y un solo dígito distinto en el nº → es el mismo con el nº mal leído: se trata como segundo escaneo del que ya estaba.
- Albarán de **dos hojas** (dos PDF): la 2ª completa la fila y «Ver PDF» pasa a tener un enlace por hoja (`Hoja 1 · Hoja 2`). El enlace del nº de albarán abre, en Piezas, la hoja en la que está esa pieza; en Abonos, la 1ª.
- **Factura que se salta líneas de un abono** (bloque partido entre dos hojas): si esas líneas ya estaban guardadas por el albarán de abono escaneado y con ellas el bloque da su importe impreso, pasan a esa factura.
- Si una fila escrita a mano (sin nº de albarán) coincide en matrícula e importe con un albarán escaneado, se **vincula** en vez de duplicarse.
- **Corregir una matrícula en Albaranes** pasa el albarán al trabajo abierto de esa matrícula o a uno nuevo. Si el trabajo viejo se queda vacío, se convierte en el nuevo (no hay trabajo abierto) o se borra; su factura y pagado pasan al trabajo abierto, salvo que este ya tenga factura: entonces se queda con un aviso. **Corregirla en Trabajos** cambia el trabajo entero: nº y matrícula de todos sus albaranes.
- Un trabajo se imputa a su columna **Mes** (se rellena con la fecha del primer albarán y se puede cambiar a mano).
- **Cuadre de Abonos por quincena:** `Recambios RM − Abonado = Total factura` (integridad del escaneo) y `Solicitado = Abonado` (nada pendiente ni abonado sin pedir). Los abonos de RM indican el albarán original, así que se emparejan una vez con su pieza por **nº de albarán + referencia** (o, si no, el importe de una pieza pedida) y queda guardado en Líneas RM. El total abonado sólo cuenta lo que trae RM, no «Abonada a mano».

## Depurar

- **Filtros**: un filtro de pestaña con criterios oculta filas (también las vacías de debajo) y Sheets no guarda las fechas ni las fórmulas que un script escribe en filas ocultas. Por eso el script quita los criterios antes de escribir y los vuelve a poner al terminar (`sinFiltro_`). Si alguna vez desaparecen datos, mirar lo primero si hay un filtro puesto.
- Cada aviso o error queda en **Registro** (función, archivo/fila, mensaje).
- `diagnostico` (desde el editor de Apps Script) lista todos los problemas con enlace a la fila.
- Columnas grises = fórmulas; **Avisos** explica qué falla en esa fila. `repararFormulas` (desde el editor) las restaura.
- El código busca columnas por el **nombre de su cabecera**, nunca por letra.

## Estructura

```
src/            Código de Apps Script (se sube con clasp)
  Logic.js      Lógica pura (matrículas, trabajos, validación de IVA, abonos): probada en Node
  Prompts.js    Prompts y esquemas JSON de Gemini
  Config.js     Pestañas, columnas y valores por defecto
  Formulas.js   Fórmulas de las columnas automáticas
  Setup.js      Prepara la hoja (idempotente) · Triggers.js  Menú y edición manual
  Albaranes.js Facturas.js Abonos.js Resumen.js Diagnostico.js Seed.js ...
tests/          Pruebas (node --test): lógica + flujos completos con un simulador de Apps Script
tools/          probar-gemini.js (probar el prompt con un PDF real), generar-private.py
```

## Puesta en marcha

1. `npm i -g @google/clasp` · `clasp login`
2. Copia `.clasp.json.example` a `.clasp.json` y pon el `scriptId`.
3. Copia `private.example.js` a `src/private.js` (ID de la hoja, IDs de carpetas de Drive, datos iniciales). **No se sube a git.**
4. `clasp push -f`
5. En el editor de Apps Script ejecuta `setup` una vez (pide permisos). Después, `configurarApiKey`, también desde el editor.
6. (Opcional) Para medir el gasto con un proxy LiteLLM: en Config pon `URL_GEMINI` = `https://<servidor-litellm>/gemini` y usa como API key una clave virtual de LiteLLM con acceso al modelo.

## Pruebas

```
npm test                                        # lógica + flujos simulados
GEMINI_API_KEY=... node tools/probar-gemini.js albaran ruta/albaran.pdf
```

## Versiones

`VERSION` (en `src/Config.js`) sigue el formato MAYOR.MENOR.PARCHE y la hoja guarda la suya. Al abrir la hoja o al lanzar una acción del menú, si no coinciden, la hoja se pone al día sola (`src/Version.js`):

- **MAYOR**: cambia dónde están los datos. Se añade su migración en `MIGRACIONES`; cuando ya ha corrido en la hoja real, se borra del código.
- **MENOR**: sólo diseño (formato, colores, fórmulas). Se reaplica el diseño.
- **PARCHE**: arreglo que no toca la hoja.

El diseño respeta lo cambiado a mano: anchos de columna (sólo se ponen al crear la hoja), filtros, filas fijas de más y reglas de color propias. Cada versión se etiqueta en git (`v1.0.0`).

