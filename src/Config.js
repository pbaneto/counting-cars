/**
 * Nombres de pestañas, columnas y valores por defecto. UN solo sitio donde mirar.
 * Regla de oro: el código busca columnas por el NOMBRE de su cabecera (fila 1), nunca por letra.
 * "entradas" = columnas que escribe una persona o el script; el resto son fórmulas (color gris).
 * "casillas" = columnas con casilla de verificación. Como las fórmulas, sólo van en filas con datos: una casilla
 * vale siempre TRUE/FALSE, así que en filas vacías hace que Sheets cuente miles de filas "ocupadas" al leer.
 */
const TZ = 'Europe/Madrid';

/**
 * Versión del código (MAYOR.MENOR.PARCHE). Al cambiar algo, súbela:
 *  - MAYOR: cambia dónde están los datos (columna nueva con datos, claves…): añade su migración en Version.js.
 *  - MENOR: sólo diseño (formato, colores, fórmulas, paneles): la hoja lo reaplica sola.
 *  - PARCHE: arreglo de código que no toca la hoja.
 */
const VERSION = '31.0.1';

const HOJA = {
  ALB: 'Albaranes', TRAB: 'Trabajos', PIEZAS: 'Piezas', ABONOS: 'Abonos', CUADRE: 'Cuadre RM', COCHES: 'Coches', RESUMEN: 'Resumen',
  FACT: 'Facturas RM', LINEAS: 'Líneas RM', CONFIG: 'Config', REG: 'Registro', DIAG: 'Diagnóstico',
  CLIENTES: 'Clientes', FICHA: 'Ficha cliente', PRES: 'Presupuestos', FACTS: 'Facturas', LDOC: 'Líneas documento',
};

const ESQUEMA = {
  'Albaranes': {
    cabeceras: ['Mes', 'Quincena', 'Proveedor', 'Coche', 'Cliente', 'Matrícula', 'Nº trabajo', 'Precio con IVA', 'Precio - abonos',
      'Fecha albarán', 'Nº albarán', 'Ver PDF', 'Avisos', 'Nota escaneo'],
    visibles: 9,  // las primeras n cabeceras; el resto se ocultan (ver ocultarColumnas_)
    entradas: ['Fecha albarán', 'Proveedor', 'Nº albarán', 'Nº trabajo', 'Matrícula', 'Precio con IVA', 'Ver PDF', 'Nota escaneo'],
    filasFormato: 1500,
  },
  'Trabajos': {
    // Mes y Quincena: valores (no fórmulas) para poder cambiarlos a mano; se rellenan con la fecha del primer albarán.
    cabeceras: ['Mes', 'Quincena', 'Coche', 'Cliente', 'Matrícula', 'Recambios', 'Precio - abono', 'Factura', 'Beneficio', 'Pagado',
      'Nº trabajo', 'Recambios facturables RM', 'Recambios facturables Otros', 'Avisos'],
    visibles: 11,
    entradas: ['Nº trabajo', 'Mes', 'Quincena', 'Matrícula', 'Factura', 'Pagado'],
    casillas: ['Pagado'],
    filasFormato: 800,
    filaCabecera: 4,  // filas 1-3: panel "Resumen (según filtro)" encima de la cabecera real
    cabeceraMovil: true,  // puede bajar si se insertan filas entre el panel y la cabecera (ver filaCabecera_)
  },
  'Piezas': {
    // ID: número fijo de cada pieza, lo pone el script (ver idsPiezas_). No cuenta como dato: una fila vaciada a mano que
    // conserve su ID es una fila vacía.
    // Precios: lo que me cuesta la pieza, con el descuento ya aplicado. Precio sin IVA y Precio con IVA son de la línea
    // entera (cantidad incluida). Fecha: hoy al escribir una pieza a mano; la del albarán en las escaneadas (se puede
    // cambiar). Mes y Quincena: las de Fecha (las pone sincronizarPiezas_), para filtrar.
    // Ocultas al final: Origen, Abonada a mano, Precio base (PVP por unidad, sin IVA: el precio cliente por defecto del
    // presupuesto), Dto, Fecha reembolso (la usa Abonos) e ID.
    cabeceras: ['Mes', 'Quincena', 'Fecha', 'Reembolso', 'Matrícula', 'Nº albarán', 'Referencia pieza', 'Descripción', 'Marca', 'Cantidad', 'Precio unitario con IVA',
      'Precio sin IVA', 'Precio con IVA', 'Proveedor', 'Avisos', 'Origen', 'Abonada a mano', 'Precio base', 'Dto', 'Fecha reembolso', 'ID'],
    visibles: 15,
    entradas: ['Mes', 'Quincena', 'Fecha', 'Reembolso', 'Matrícula', 'Nº albarán', 'Referencia pieza', 'Descripción', 'Marca', 'Cantidad', 'Precio unitario con IVA',
      'Precio sin IVA', 'Precio con IVA', 'Proveedor', 'Origen', 'Abonada a mano', 'Precio base', 'Dto', 'Fecha reembolso'],
    casillas: ['Reembolso'],
    filasFormato: 4000,
  },
  'Coches': {
    cabeceras: ['Matrícula', 'Cliente', 'Coche'],
    entradas: ['Matrícula', 'Cliente', 'Coche'],
    filasFormato: 0,
  },
  'Clientes': {
    // Nombre: el mismo texto que la columna Cliente de Coches (así un cliente tiene varios coches). El resto, para facturar.
    cabeceras: ['Nombre', 'Nombre fiscal', 'NIF', 'Teléfono', 'Email', 'Dirección', 'CP', 'Población', 'Notas', 'Coches'],
    entradas: ['Nombre', 'Nombre fiscal', 'NIF', 'Teléfono', 'Email', 'Dirección', 'CP', 'Población', 'Notas'],
    filasFormato: 600,
  },
  'Presupuestos': {
    // Una fila por presupuesto: nº al crearlo (P-2026-0001) y totales por fórmula sobre sus líneas.
    // IDs incluidos (oculta): las piezas y albaranes que ya se han puesto alguna vez en sus líneas. Al reabrirlo sólo se
    // añade lo que no está ahí: una línea borrada a mano no vuelve.
    // Notas: texto libre a mano; si tiene algo, sale en el PDF debajo de los totales.
    // Cliente: el del coche en Coches (fórmula por Matrícula); no se escribe a mano.
    // Mes trabajo: el Mes de su trabajo en Trabajos (fórmula); un presupuesto de diciembre puede ser de un trabajo de noviembre.
    cabeceras: ['Nº', 'Fecha', 'Cliente', 'Matrícula', 'Nº trabajo', 'Mes trabajo', 'Base imponible', 'IVA', 'Total', 'Estado', 'Ver PDF',
      'Factura', 'Avisos', 'Notas', 'Enlace PDF', 'IDs incluidos'],
    visibles: 14,
    entradas: ['Nº', 'Fecha', 'Matrícula', 'Nº trabajo', 'Estado', 'Ver PDF', 'Factura', 'Avisos', 'Notas', 'Enlace PDF', 'IDs incluidos'],
    filasFormato: 0,
  },
  'Facturas': {
    // Nº correlativo al emitirla (F-2026-0001); totales y datos del cliente copiados como valores y PDF en Drive.
    // Estado: vacío, o "Anulada" (la fila y su nº se quedan: la numeración no puede tener huecos).
    cabeceras: ['Nº', 'Fecha', 'Cliente', 'Matrícula', 'Nº trabajo', 'Base imponible', 'IVA', 'Total', 'Ver PDF', 'Presupuesto',
      'Estado', 'Avisos', 'Nombre fiscal', 'NIF', 'Dirección', 'Enlace PDF'],
    visibles: 12,
    entradas: ['Nº', 'Fecha', 'Cliente', 'Matrícula', 'Nº trabajo', 'Base imponible', 'IVA', 'Total', 'Ver PDF', 'Presupuesto', 'Estado', 'Avisos',
      'Nombre fiscal', 'NIF', 'Dirección', 'Enlace PDF'],
    filasFormato: 0,
  },
  'Líneas documento': {
    filaCabecera: 3,  // filas 1-2 vacías (eran los totales del documento abierto, antes de las pestañas de edición)
    // Lo que paga el cliente por unidad es «Precio cliente unitario» (sin IVA): al crear la línea, el PVP de la pieza; se
    // cambia a mano. Precio cliente (+ IVA) y Mi precio (+ IVA): de la línea entera (cantidad incluida); mi precio no sale
    // en el PDF. Oculta: ID pieza (de qué pieza es cada línea). La pestaña entera está oculta: se edita en la de cada documento.
    cabeceras: ['Nº documento', 'Concepto', 'Cantidad', 'Precio cliente unitario', 'Precio cliente', 'Precio cliente + IVA', 'Mi precio', 'Mi precio + IVA', 'ID pieza'],
    visibles: 8,
    entradas: ['Nº documento', 'Concepto', 'Cantidad', 'Precio cliente unitario', 'Mi precio', 'ID pieza'],
    filasFormato: 3000,
  },
  'Facturas RM': {
    cabeceras: ['Nº factura', 'Fecha factura', 'Año', 'Mes', 'Quincena', 'Base imponible', 'IVA', 'Total', 'Estado', 'Ver PDF', 'Procesada el', 'Nº albaranes'],
    entradas: ['Nº factura', 'Fecha factura', 'Año', 'Mes', 'Quincena', 'Base imponible', 'IVA', 'Total', 'Estado', 'Ver PDF', 'Procesada el', 'Nº albaranes'],
    filasFormato: 0,
  },
  'Líneas RM': {
    // Líneas de las facturas RM y de los albaranes de ABONO escaneados (estos, sin Nº factura hasta que llega su factura).
    // En las de abono: "ID pieza" = la pieza abonada (la pone el script; se puede corregir a mano, "NO" = sin pieza) y
    // "Fecha abono" = la del albarán de abono si se escaneó antes, o la de la factura.
    cabeceras: ['Nº factura', 'Nº albarán', 'Fecha albarán', 'Matrícula', 'Tipo', 'Albarán origen', 'Referencia', 'Descripción', 'Cantidad', 'Precio',
      'Descuento', 'Importe sin IVA', 'Conciliación', 'ID pieza', 'Fecha abono'],
    entradas: ['Nº factura', 'Nº albarán', 'Fecha albarán', 'Matrícula', 'Tipo', 'Albarán origen', 'Referencia', 'Descripción', 'Cantidad', 'Precio',
      'Descuento', 'Importe sin IVA', 'ID pieza', 'Fecha abono'],
    filasFormato: 3000,
  },
  'Registro': {
    cabeceras: ['Fecha y hora', 'Nivel', 'Función', 'Referencia', 'Mensaje'],
    entradas: ['Fecha y hora', 'Nivel', 'Función', 'Referencia', 'Mensaje'],
    filasFormato: 0,
  },
  'Config': {
    cabeceras: ['Clave', 'Valor', 'Descripción'],
    entradas: ['Clave', 'Valor', 'Descripción'],
    filasFormato: 0,
  },
};

/** Valores por defecto de la pestaña Config: [clave, valor, descripción] */
const CONFIG_DEFECTO = [
  ['MODELO_GEMINI', 'gemini-3.5-flash-lite', 'Modelo de Gemini que lee albaranes y facturas'],
  ['URL_GEMINI', 'https://generativelanguage.googleapis.com', 'Base de la API de Gemini. Para medir el gasto con LiteLLM: https://<servidor-litellm>/gemini (y su clave virtual como API key)'],
  ['IVA', 0.21, 'IVA aplicado a las piezas (0,21 = 21 %)'],
  ['DIAS_AVISO_REEMBOLSO', 45, 'Avisar en Abonos si una pieza pedida lleva más de estos días sin que RM la abone'],
  ['ABONOS_DESDE', '', 'Abonos sólo enseña lo abonado o pedido desde esta fecha (vacía = todo). Lo pendiente de abonar sale siempre'],
  ['PARALELISMO', 8, 'Nº de PDFs que se envían a Gemini a la vez'],
  ['MAX_ARCHIVOS', 30, 'Máximo de albaranes que se procesan por ejecución (límite de 6 min de Apps Script)'],
  ['CARPETA_ENTRADA', '', 'ID de la carpeta de Drive con los albaranes escaneados'],
  ['CARPETA_PROCESADOS', '', 'ID de la carpeta de Drive donde pasan los albaranes procesados'],
  ['CARPETA_FACTURAS_RM', '', 'ID de la carpeta con las facturas quincenales de RM por procesar'],
  ['CARPETA_FACTURAS_RM_PROCESADAS', '', 'ID de la carpeta de facturas RM ya procesadas'],
  ['CARPETA_ERRORES', '', 'ID de la carpeta de PDFs que no se han podido leer (se crea sola)'],
  ['CARPETA_FACTURAS', '', 'ID de la carpeta Taller/Facturas de Drive (se busca o se crea sola). Dentro, una carpeta por año'],
  ['CARPETA_PRESUPUESTOS', '', 'ID de la carpeta Taller/Presupuestos de Drive (se busca o se crea sola). Dentro, una carpeta por año'],
  ['SERIE_FACTURAS', 'F', 'Serie de las facturas: F → F-2026-0001. Debe ser distinta de la de cualquier factura emitida antes por otro programa'],
  ['SERIE_PRESUPUESTOS', 'P', 'Serie de los presupuestos: P → P-2026-0001'],
  ['PRECIO_HORA', 0, 'Precio sin IVA de la línea de mano de obra que se añade a cada presupuesto (luego se cambia a mano)'],
  ['TALLER_NOMBRE', '', 'Nombre o razón social del taller (sale en los PDF)'],
  ['TALLER_NIF', '', 'NIF del taller'],
  ['TALLER_DIRECCION', '', 'Dirección completa del taller'],
  ['TALLER_TELEFONO', '', 'Teléfono del taller'],
  ['TALLER_EMAIL', '', 'Email del taller'],
  ['TALLER_IBAN', '', 'IBAN para el pago por transferencia (sale al pie de presupuestos y facturas)'],
];

/**
 * Pestaña Abonos: sólo la tabla, un informe que el script rehace entero desde Piezas y Líneas RM (ver Abonos.js).
 * Cabecera en la fila 1 (fija).
 */
const ABONOS = {
  filaCabTabla: 1, filaTabla: 2, maxTabla: 3000,
  cabTabla: ['Fecha abono', 'Descripción pieza', 'Precio sin IVA', 'Precio con IVA', 'Estado', 'Nº albarán', 'Referencia', 'Matrícula',
    'Fecha solicitud', 'Factura RM', 'Nota', 'Días pendiente', 'ID pieza'],  // ID pieza: columna oculta
};

/**
 * Pestaña Cuadre RM: resumen por quincena (filas 4-27; el año, en B1) y, a su derecha, el panel "Pendientes de RM", que
 * no depende de la quincena en que se pidió el reembolso. Todo son fórmulas sobre Abonos, Albaranes y Facturas RM.
 */
const CUADRE = {
  celdaAnio: 'B1', filaCab: 3, filaIni: 4, filas: 24, panelCol: 8,  // H (etiqueta) / I (valor)
  cab: ['Mes', 'Quincena', 'Recambios totales RM', 'Reembolso abonado', 'Total factura RM', 'Diferencia'],
};

const ESTADOS_ABONO = ['Abonada', 'Abonada (a mano)', 'Sin abonar', 'Sin solicitar'];
// Colores de estado, los mismos en todas las pestañas: suaves, legibles con texto negro y comprobados para daltonismo
// (protanopía, deuteranopía y tritanopía: ΔE ≥ 11 entre cualquier pareja). gris = columna que no se edita (calculada o del script): gris azulado, distinto del blanco de un vistazo.
const COLORES = {
  gris: '#d9dee6',
  ok: '#5aa9e6', info: '#94dcd0', resaltado: '#ffe680', aviso: '#ffa040', error: '#e8606a',
  rm: '#5aa9e6', otros: '#94dcd0',  // Proveedor en Albaranes
};

// Columnas de dos estados (Estado de presupuestos y facturas, Pagado): fondo suave y texto del mismo tono, más oscuro.
const ESTILO_ESTADO = {
  hecho: { fondo: '#d4efdc', texto: '#1e7a3c', negrita: true },      // Facturado, Pagado
  pendiente: { fondo: '#fdecc8', texto: '#9a6200', negrita: true },  // Abierto, sin pagar
  anulado: { fondo: '#f9d6d9', texto: '#a3262f', negrita: true },    // Factura anulada
  apagado: { fondo: '#f1f3f4', texto: '#9aa0a6' },                   // fila de una factura anulada o de un presupuesto sin trabajo
};

// Pestañas por grupo: color de la pestaña y, más oscuro, el de sus cabeceras (texto blanco). Azul y naranja se distinguen
// también con daltonismo.
const GRUPOS = {
  taller: { pestana: '#3a86d4', cabecera: '#1e4e8c' },
  rm: { pestana: '#f28c28', cabecera: '#9a4a0b' },
  resumen: { pestana: '#2ba58f', cabecera: '#16675a' },
  sistema: { pestana: '#8a8f98', cabecera: '#3f4650' },
  clientes: { pestana: '#8e6cc7', cabecera: '#523a85' },
};
const GRUPO_HOJA = {
  [HOJA.ALB]: 'taller', [HOJA.TRAB]: 'taller', [HOJA.PIEZAS]: 'taller', [HOJA.COCHES]: 'taller',
  [HOJA.ABONOS]: 'rm', [HOJA.CUADRE]: 'rm', [HOJA.FACT]: 'rm', [HOJA.LINEAS]: 'rm',
  [HOJA.CLIENTES]: 'clientes', [HOJA.FICHA]: 'clientes', [HOJA.PRES]: 'clientes', [HOJA.FACTS]: 'clientes', [HOJA.LDOC]: 'clientes',
  [HOJA.RESUMEN]: 'resumen', [HOJA.CONFIG]: 'sistema', [HOJA.REG]: 'sistema', [HOJA.DIAG]: 'sistema',
};
function grupo_(nombre) { return GRUPOS[GRUPO_HOJA[nombre] || 'sistema']; }
function colorCab_(nombre) { return grupo_(nombre).cabecera; }
