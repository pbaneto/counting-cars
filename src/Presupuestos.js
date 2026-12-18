/**
 * Presupuestos y facturas. Un trabajo = un presupuesto, y sus líneas son sus filas de Piezas (Nº trabajo): las piezas
 * compradas o pedidas de sus albaranes y las líneas escritas en el presupuesto (mano de obra…, Origen «Presupuesto»).
 * No hay copias: el total con IVA (columna Factura de Trabajos) es una fórmula sobre Piezas.
 *  - Abrir presupuesto: pestaña «Presupuesto <nº trabajo>» con sus líneas. Lo que se escribe en ella se guarda al momento
 *    en Piezas (alEditar ▸ guardarPestana_): cerrarla no pierde nada y se pueden tener varias abiertas. Si llega un
 *    albarán del trabajo con la pestaña abierta, se le añaden sus piezas.
 *  - Generar PDF del presupuesto: Drive/Taller/Presupuestos/<año>; nº P-2026-0001 la primera vez, después se rehace el
 *    mismo archivo.
 *  - Emitir factura: nº correlativo sin huecos (F-2026-0001), sus líneas COPIADAS en «Líneas factura» (la única copia:
 *    una factura no cambia), PDF en Drive/Taller/Facturas/<año> (n8n la sube a Box) y filas protegidas con aviso.
 *  - Anular factura: sus líneas se quedan con Estado «Anulada» (la numeración no puede tener huecos), el PDF va a la
 *    papelera (n8n la quita de Box si sigue en PENDIENTES) y el trabajo vuelve a su presupuesto.
 */

const TIPO_DOC = { PRES: 'Presupuesto', FACT: 'Factura' };

// ---------------------------------------------------------------- Menú

/** Menú: abre (o pone al día) la pestaña del presupuesto del trabajo seleccionado. */
function abrirPresupuesto() {
  ejecutar_('abrirPresupuesto', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = trabajoSeleccionado_();
    if (!num) return;
    if (!pedirClienteSiFalta_(num)) return;
    conHojaAlDia_(30, () => abrirPestana_(num));
  });
}

/** Menú: guarda lo de la pestaña (si está abierta) y hace el PDF del presupuesto. */
function generarPdfPresupuesto() {
  ejecutar_('generarPdfPresupuesto', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = trabajoSeleccionado_();
    if (!num) return;
    if (!pedirClienteSiFalta_(num)) return;
    const r = conHojaAlDia_(30, () => pdfPresupuesto_(num));
    toast_(`PDF de ${r.num} (${num}, ${r.total.toFixed(2)} €) guardado en ${r.ruta}.`, '📄 Presupuesto', 8);
    verPdf_(r.url, r.num);
  });
}

/** Menú: emite la factura del trabajo seleccionado (con lo que haya en su pestaña, si está abierta). */
function emitirFactura() {
  ejecutar_('emitirFactura', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = trabajoSeleccionado_();
    if (!num) return;
    if (!pedirClienteSiFalta_(num)) return;
    const pestana = pestanaDe_(num);
    const r = conHojaAlDia_(30, () => emitirFactura_(num));
    cerrarPestana_(num, pestana);
    irATrabajo_(r.filaTrabajo);
    toast_(`Factura ${r.num} emitida (${r.total.toFixed(2)} €). PDF en ${r.ruta}.${r.aviso ? ' ' + r.aviso : ''}`, '✅ Factura', 12);
    verPdf_(r.url, r.num);
  });
}

/** Menú: anula la factura del trabajo seleccionado (o de la fila seleccionada en Líneas factura). */
function anularFactura() {
  ejecutar_('anularFactura', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = facturaSeleccionada_();
    if (!num) return;
    const ui = SpreadsheetApp.getUi();
    if (ui.alert('Anular factura', `¿Anular la factura ${num}? Su PDF irá a la papelera y se quitará de Box, y su trabajo vuelve a su presupuesto.`, ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
    const r = conHojaAlDia_(30, () => anularFactura_(num, true));
    toast_(`Factura ${num} anulada.${r.trabajo ? ` El trabajo ${r.trabajo} vuelve a su presupuesto.` : ''}`, '🚫 Factura anulada', 10);
  });
}

/** Abre la ficha del cliente de la fila seleccionada (Coches, Trabajos, Albaranes o Clientes). */
function verFichaCliente() {
  ejecutar_('verFichaCliente', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const sel = seleccion_();
    let cliente = '';
    const col = { [HOJA.COCHES]: 'Cliente', [HOJA.TRAB]: 'Cliente', [HOJA.ALB]: 'Cliente', [HOJA.CLIENTES]: 'Nombre', [HOJA.LFACT]: 'Cliente' }[sel.hoja];
    if (col) { const t = leerTabla_(sel.hoja), f = t.filas.find(x => x.fila === sel.fila); if (f) cliente = String(f.v[col] || '').trim(); }
    const sh = hoja_(HOJA.FICHA);
    if (cliente) sh.getRange('B1').setValue(cliente);
    sh.activate();
    sh.getRange('B1').activate();
  });
}

/**
 * Como conBloqueo_, pero sólo con la hoja al día con el código (estas acciones leen sus columnas por nombre). También
 * lee Config de entrada: estas acciones leen todo antes de escribir (en Sheets, leer después de escribir
 * espera a que se recalcule la hoja entera, y es lo que más tarda).
 */
function conHojaAlDia_(seg, fn) { return conBloqueo_(seg, () => { exigirHojaAlDia_(); cfg_('IVA'); return fn(); }); }

// ---------------------------------------------------------------- Selección

function seleccion_() {
  try { const sh = ss_().getActiveSheet(), r = sh.getActiveRange(); return { hoja: sh.getName(), fila: r ? r.getRow() : 0, sh }; }
  catch (e) { return { hoja: '', fila: 0, sh: null }; }
}

/** Nº de trabajo de la pestaña de presupuesto abierta o de la fila seleccionada (Trabajos, Albaranes, Piezas, Líneas factura). Si no, lo pregunta. */
function trabajoSeleccionado_() {
  const sel = seleccion_();
  const enPestana = sel.sh ? trabajoDePestana_(sel.sh) : '';
  if (enPestana) return enPestana;
  if ([HOJA.TRAB, HOJA.ALB, HOJA.PIEZAS, HOJA.LFACT].indexOf(sel.hoja) >= 0) {
    const t = leerTabla_(sel.hoja), f = t.filas.find(x => x.fila === sel.fila);
    if (f && String(f.v['Nº trabajo'] || '').trim()) return String(f.v['Nº trabajo']).trim();
  }
  const r = preguntar_('Trabajo', 'Selecciona la fila del trabajo en Trabajos antes de pulsar el menú, o escribe aquí su nº (p. ej. 3KCC-1):');
  return r ? r.toUpperCase() : '';
}

/** Nº de factura de la fila seleccionada en Líneas factura, o la del trabajo seleccionado. */
function facturaSeleccionada_() {
  const sel = seleccion_();
  if (sel.hoja === HOJA.LFACT) {
    const f = leerTabla_(HOJA.LFACT).filas.find(x => x.fila === sel.fila);
    if (f && String(f.v['Nº factura']).trim()) return String(f.v['Nº factura']).trim();
  }
  const num = trabajoSeleccionado_();
  if (!num) return '';
  const ft = leerTabla_(HOJA.TRAB).filas.find(f => mismoTrabajo_(f.v['Nº trabajo'], num));
  const fact = ft ? String(ft.v['Nº factura'] || '').trim() : '';
  if (!fact) throw new Error(`El trabajo ${num} no tiene factura.`);
  return fact;
}

function preguntar_(titulo, texto) {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt(titulo, texto, ui.ButtonSet.OK_CANCEL);
  return r.getSelectedButton() === ui.Button.OK ? String(r.getResponseText()).trim() : '';
}

function irATrabajo_(fila) {
  try {
    const sh = (SpreadsheetApp.getActiveSpreadsheet() || ss_()).getSheetByName(HOJA.TRAB);
    sh.activate();
    if (fila) sh.getRange(fila, 1).activate();
  } catch (e) { /* sin interfaz (editor o pruebas) */ }
}

// ---------------------------------------------------------------- Clientes

/**
 * Si el coche del trabajo no tiene cliente en Coches, lo pregunta y lo apunta allí (en vez de parar con un error).
 * Devuelve false si se cancela.
 */
function pedirClienteSiFalta_(trabajo) {
  const ft = leerTabla_(HOJA.TRAB).filas.find(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo));
  const matricula = ft ? normPlate(ft.v['Matrícula']) : '';
  if (!matricula) return true;
  const coches = leerTabla_(HOJA.COCHES), coche = coches.filas.find(f => normPlate(f.v['Matrícula']) === matricula);
  if (coche && String(coche.v['Cliente'] || '').trim()) return true;
  const nombre = preguntar_('Cliente', `El coche ${matricula} no tiene cliente en la pestaña Coches. ¿De quién es? (nombre del cliente):`);
  if (!nombre) return false;
  conBloqueo_(20, () => {
    if (coche) actualizarFila_(coches, coche.fila, { 'Cliente': nombre });
    else agregarFilas_(coches, [{ 'Matrícula': matricula, 'Cliente': nombre }]);
    sincronizarClientes_(leerTabla_(HOJA.COCHES));
  });
  log_('INFO', 'pedirCliente', HOJA.COCHES, `Cliente de ${matricula}: ${nombre}`);
  return true;
}

/** Añade a Clientes los nombres de Coches que aún no están. Nunca borra ni cambia clientes. Devuelve cuántos añade. */
function sincronizarClientes_(tabCoches) {
  tabCoches = tabCoches || leerTabla_(HOJA.COCHES);
  const tab = leerTabla_(HOJA.CLIENTES);
  const nuevos = clientesNuevos(tabCoches.filas.map(f => f.v['Cliente']), tab.filas.map(f => f.v['Nombre']));
  if (!nuevos.length) return 0;
  agregarFilas_(tab, nuevos.map(n => ({ 'Nombre': n })));
  log_('INFO', 'sincronizarClientes', HOJA.CLIENTES, `${nuevos.length} cliente(s) añadidos desde Coches: ${nuevos.slice(0, 10).join(', ')}${nuevos.length > 10 ? '…' : ''}`);
  return nuevos.length;
}

function datosCliente_(nombre) {
  const t = leerTabla_(HOJA.CLIENTES), f = t.filas.find(x => String(x.v['Nombre']).trim().toLowerCase() === String(nombre).trim().toLowerCase());
  const v = f ? f.v : {};
  const dir = [v['Dirección'], [v['CP'], v['Población']].filter(x => x !== '' && x != null).join(' ')].filter(x => x !== '' && x != null && String(x).trim() !== '').join(', ');
  return { nombre: String(nombre || ''), fiscal: String(v['Nombre fiscal'] || '').trim() || String(nombre || ''), nif: String(v['NIF'] || '').trim(), direccion: dir,
    telefono: String(v['Teléfono'] || ''), email: String(v['Email'] || '') };
}

function cocheDe_(matricula) {
  const plate = normPlate(matricula), f = plate ? leerTabla_(HOJA.COCHES).filas.find(x => normPlate(x.v['Matrícula']) === plate) : null;
  return f ? { cliente: String(f.v['Cliente'] || '').trim(), coche: String(f.v['Coche'] || '').trim() } : { cliente: '', coche: '' };
}

function datosTaller_() {
  return { nombre: String(cfg_('TALLER_NOMBRE') || ''), nif: String(cfg_('TALLER_NIF') || ''), direccion: String(cfg_('TALLER_DIRECCION') || ''),
    telefono: String(cfg_('TALLER_TELEFONO') || ''), email: String(cfg_('TALLER_EMAIL') || ''), iban: String(cfg_('TALLER_IBAN') || '') };
}

// ---------------------------------------------------------------- Un trabajo y sus líneas

/** {tabT, f (su fila de Trabajos), num} del trabajo. Error si no existe. */
function leerTrabajo_(num, tabT) {
  tabT = tabT || leerTabla_(HOJA.TRAB);
  const f = tabT.filas.find(x => mismoTrabajo_(x.v['Nº trabajo'], num));
  if (!f) throw new Error(`No existe el trabajo ${num} en Trabajos.`);
  return { tabT, f, num: String(f.v['Nº trabajo']).trim() };
}

/** Una fila de Piezas como la ve el presupuesto: Concepto y Cantidad cliente, si los tiene; si no, los de la pieza. */
function piezaPresupuesto_(f) {
  const v = f.v, o = (a, b) => (v[a] === '' || v[a] == null ? v[b] : v[a]);
  return { fila: f.fila, id: v['ID'], concepto: o('Concepto cliente', 'Descripción'), cantidad: o('Cantidad cliente', 'Cantidad'), precio: v['Precio cliente unitario'],
    descripcion: v['Descripción'], cantidadPieza: v['Cantidad'],
    origen: String(v['Origen'] || '').trim(), noCobrar: v['No cobrar'] === true, coste: v['Precio sin IVA'], albaran: normAlbaran(v['Nº albarán']),
    en: enPresupuesto({ trabajo: v['Nº trabajo'], reembolso: v['Reembolso'], noCobrar: v['No cobrar'], sustituida: v['Sustituida por'] }) };
}

function piezasDeTrabajo_(tabP, num) { return tabP.filas.filter(f => mismoTrabajo_(f.v['Nº trabajo'], num)).map(piezaPresupuesto_); }

/**
 * Líneas del presupuesto, en el orden en que se enseñan: primero las piezas de los albaranes (en el de Piezas) y luego
 * las escritas en el presupuesto. Cantidad vacía = 1 (como la columna Total cliente).
 */
function lineasDe_(piezas) {
  const en = piezas.filter(p => p.en), escrita = p => (p.origen === ORIGEN.PRESUPUESTO ? 1 : 0);
  return en.slice().sort((a, b) => escrita(a) - escrita(b) || a.fila - b.fila).map(p => ({
    id: p.id, concepto: p.concepto, cantidad: p.cantidad === '' || p.cantidad == null ? 1 : p.cantidad, precioCliente: p.precio,
    coste: p.coste, albaran: p.albaran,
  }));
}

/** Fila nueva de Piezas para una línea escrita en el presupuesto. */
function filaLineaPresupuesto_(t, l, id) {
  const hoy = hoyISO_();
  return { 'Fecha': aFecha_(hoy), 'Mes': mesDe(hoy), 'Quincena': quincenaDe(hoy), 'Matrícula': normPlate(t.f.v['Matrícula']), 'Nº trabajo': t.num, 'Descripción': l.concepto,
    'Cantidad': l.cantidad === '' || l.cantidad == null ? 1 : l.cantidad, 'Precio cliente unitario': l.precio, 'Origen': ORIGEN.PRESUPUESTO, 'ID': id };
}

// ---------------------------------------------------------------- Pestaña de un presupuesto

/*
 * «Presupuesto <nº trabajo>»: arriba, el total sin IVA, el IVA, el total, el trabajo, el cliente y las notas (las notas se
 * escriben ahí: salen en el PDF). Debajo, una fila por línea. Se escriben Concepto, Cantidad y Precio cliente unitario
 * (sin IVA); Mi coste y Albarán son de consulta. La columna ID (oculta) dice de qué fila de Piezas es cada línea.
 */
const COLS_PEST_ = ['Concepto', 'Cantidad', 'Precio cliente unitario', 'Precio cliente', 'Precio cliente + IVA', 'Mi coste', 'Albarán', 'ID'];
const FC_PEST_ = 3;
const PANEL_PEST_ = { trabajo: 'D2', cliente: 'E2', notas: 'F2' };
const ANCHOS_PEST_ = { 'Concepto': 340, 'Cantidad': 90, 'Precio cliente unitario': 190, 'Precio cliente': 130, 'Precio cliente + IVA': 170, 'Mi coste': 100, 'Albarán': 130 };

function nombrePestana_(num) { return `Presupuesto ${num}`; }

/** Nº de trabajo de la pestaña de presupuesto sh, o '' si no lo es. */
function trabajoDePestana_(sh) {
  if (!/^Presupuesto /.test(sh.getName())) return '';
  if (String(sh.getRange(FC_PEST_, 1).getValue()).trim() !== COLS_PEST_[0]) return '';
  return String(sh.getRange(PANEL_PEST_.trabajo).getValue()).trim();
}

function pestanaDe_(num) { return ss_().getSheets().find(sh => mismoTrabajo_(trabajoDePestana_(sh), num)) || null; }

/** Pestañas de presupuesto abiertas: {nº trabajo (mayúsculas): hoja}. */
function pestanasAbiertas_() {
  const out = {};
  ss_().getSheets().forEach(sh => { const n = trabajoDePestana_(sh); if (n) out[n.toUpperCase()] = sh; });
  return out;
}

/**
 * Abre la pestaña del presupuesto del trabajo (o la pone al día si ya estaba abierta). La primera vez que se abre un
 * presupuesto sin líneas escritas a mano ni PDF, se le añade la línea de mano de obra.
 */
function abrirPestana_(num) {
  const t = leerTrabajo_(num);
  if (String(t.f.v['Nº factura'] || '').trim()) throw new Error(`El trabajo ${t.num} ya está facturado en ${t.f.v['Nº factura']}: su PDF está en la columna «Nº factura». Para cambiarlo, anula antes la factura.`);
  const tabP = leerTabla_(HOJA.PIEZAS), tabA = leerTabla_(HOJA.ALB);
  let piezas = piezasDeTrabajo_(tabP, t.num), cambia = false;
  prepararEscritura_([tabP, tabA]);
  if (!piezas.some(p => p.origen === ORIGEN.PRESUPUESTO) && !String(t.f.v['Presupuesto'] || '').trim()) {
    const [id] = reservarIdsPieza_(tabP, 1);
    agregarFilas_(tabP, [filaLineaPresupuesto_(t, { concepto: 'Mano de obra', cantidad: 1, precio: round2(cfgNum_('PRECIO_HORA')) }, id)]);
    cambia = true;
  }
  // Las líneas «sin desglose» de sus albaranes sin piezas (sólo se crean en trabajos con presupuesto).
  if (completarPresupuestos_(tabP, tabA).length || cambia) piezas = piezasDeTrabajo_(leerTabla_(HOJA.PIEZAS), t.num);
  const datos = { lineas: lineasDe_(piezas), cliente: cocheDe_(t.f.v['Matrícula']).cliente, notas: t.f.v['Notas presupuesto'] };
  let sh = pestanaDe_(t.num);
  if (sh) pintarLineas_(sh, datos.lineas);
  else {
    const nombre = nombrePestana_(t.num);
    sh = ss_().insertSheet(nombre, hoja_(HOJA.TRAB).getIndex());
    montarPestana_(sh, t.num, datos);
  }
  sh.activate();
  sh.getRange(FC_PEST_ + 1, COLS_PEST_.indexOf('Precio cliente unitario') + 1).activate();
  return sh;
}

function montarPestana_(sh, num, datos) {
  const l = {};
  COLS_PEST_.forEach((h, i) => { l[h] = colLetra_(i + 1); });
  const fc = FC_PEST_, r = fc + 1, cab = colorCab_(HOJA.TRAB), n = COLS_PEST_.length;
  COLS_PEST_.forEach((h, i) => { if (ANCHOS_PEST_[h]) sh.setColumnWidth(i + 1, ANCHOS_PEST_[h]); });
  sh.setColumnWidth(6, Math.max(ANCHOS_PEST_['Mi coste'], 260));  // F: también las notas del panel
  // Calculadas en la cabecera (ARRAYFORMULA): una línea escrita, pegada o borrada a mano no necesita script.
  const arr = (h, f) => `=ARRAYFORMULA(IF(ROW(${l['Cantidad']}${fc}:${l['Cantidad']})=${fc},"${h}",${f}))`;
  const C = `${l['Cantidad']}${fc}:${l['Cantidad']}`, U = `${l['Precio cliente unitario']}${fc}:${l['Precio cliente unitario']}`;
  const cantidad = `IF(${C}="",1,${C})`;
  const cabecera = COLS_PEST_.map(h => ({
    'Precio cliente': arr(h, `IF(${U}="","",IFERROR(ROUND(${cantidad}*${U},2),""))`),
    'Precio cliente + IVA': arr(h, `IF(${U}="","",IFERROR(ROUND(${cantidad}*${U}*(1+IVA),2),""))`),
  }[h] || h));
  const suma = h => `=ROUND(SUM(${l[h]}${r}:${l[h]}),2)`;
  sh.getRange(1, 1, 2, 6).setValues([['Total sin IVA', 'IVA', 'Total con IVA', 'Nº trabajo', 'Cliente', 'Notas (salen en el PDF)'],
    [loc_(suma('Precio cliente')), loc_('=C2-A2'), loc_(suma('Precio cliente + IVA')), num, datos.cliente || '', datos.notas || '']]);
  sh.getRange(1, 1, 1, 6).setBackground(cab).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(2, 1, 1, 5).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(11);
  sh.getRange(2, 1, 1, 3).setNumberFormat(FMT.euro);
  sh.getRange(2, 4, 1, 2).setNumberFormat(FMT.texto).setBackground(COLORES.gris);
  sh.getRange(PANEL_PEST_.notas).setWrap(true).setVerticalAlignment('top');
  sh.getRange(fc, 1, 1, n).setValues([cabecera.map(x => (x.charAt(0) === '=' ? loc_(x) : x))])
    .setBackground(cab).setFontColor('#ffffff').setFontWeight('bold').setWrap(false);
  const filas = Math.max(datos.lineas.length + 50, 100);
  const c = h => COLS_PEST_.indexOf(h) + 1;
  sh.getRange(r, c('Precio cliente unitario'), filas, c('Mi coste') - c('Precio cliente unitario') + 1).setNumberFormat(FMT.euro);
  sh.getRange(r, c('Precio cliente'), filas, c('Albarán') - c('Precio cliente') + 1).setBackground(COLORES.gris);
  sh.getRange(r, c('Albarán'), filas, 1).setNumberFormat(FMT.texto);
  sh.hideColumns(c('ID'), 1);
  sh.setFrozenRows(fc);
  sh.setTabColor(grupo_(HOJA.TRAB).pestana);
  pintarLineas_(sh, datos.lineas);
}

function valoresPestana_(l) {
  return COLS_PEST_.map(h => ({ 'Concepto': l.concepto, 'Cantidad': l.cantidad, 'Precio cliente unitario': l.precioCliente, 'Mi coste': l.coste,
    'Albarán': l.albaran, 'ID': l.id }[h])).map(v => (v == null ? '' : v));
}

/** Escribe las líneas en la pestaña (sólo las columnas que se escriben y las de consulta) si no son ya las que hay. */
function pintarLineas_(sh, lineas) {
  const r = FC_PEST_ + 1, n = COLS_PEST_.length, ult = Math.max(sh.getLastRow(), r - 1);
  const antes = ult >= r ? sh.getRange(r, 1, ult - r + 1, n).getValues() : [];
  const deseadas = lineas.map(valoresPestana_);
  const cols = ['Concepto', 'Cantidad', 'Precio cliente unitario', 'Mi coste', 'Albarán', 'ID'].map(h => COLS_PEST_.indexOf(h));
  const clave = filas => JSON.stringify(filas.filter(x => cols.some(i => x[i] !== '' && x[i] != null)).map(x => cols.map(i => String(x[i] == null ? '' : x[i]).trim())));
  if (clave(antes) === clave(deseadas)) return false;
  // Las calculadas (Precio cliente, + IVA) son ARRAYFORMULA de la cabecera: sus celdas se dejan vacías.
  const escribir = (desde, hasta, filas) => cols.forEach(i => sh.getRange(desde, i + 1, hasta, 1).setValues(filas.map(x => [x[i]])));
  if (antes.length) cols.forEach(i => sh.getRange(r, i + 1, antes.length, 1).clearContent());
  if (deseadas.length) escribir(r, deseadas.length, deseadas);
  return true;
}

/** Filas de la pestaña con algo escrito: [{fila, id, concepto, cantidad, precio}]. */
function filasDePestana_(sh) {
  const n = sh.getLastRow() - FC_PEST_;
  if (n <= 0) return [];
  const i = h => COLS_PEST_.indexOf(h), vacia = v => v === '' || v == null;
  return sh.getRange(FC_PEST_ + 1, 1, n, COLS_PEST_.length).getValues()
    .map((x, k) => ({ fila: FC_PEST_ + 1 + k, id: x[i('ID')], concepto: x[i('Concepto')], cantidad: x[i('Cantidad')], precio: x[i('Precio cliente unitario')] }))
    .filter(x => !vacia(x.concepto) || !vacia(x.cantidad) || !vacia(x.precio));
}

/**
 * Guarda en Piezas lo escrito en la pestaña sh (ver cambiosPresupuesto): cambios de concepto, cantidad o precio; líneas
 * nuevas (con su ID escrito de vuelta en la pestaña); líneas quitadas (las escritas en el presupuesto se borran; las
 * piezas compradas, «No cobrar»). Y las notas del panel. Lee todo antes de escribir. Devuelve true si ha guardado algo.
 */
function guardarPestana_(sh) {
  const num = trabajoDePestana_(sh);
  if (!num) return false;
  const t = leerTrabajo_(num);
  if (String(t.f.v['Nº factura'] || '').trim()) {
    toast_(`${t.num} ya está facturado en ${t.f.v['Nº factura']}: lo que se cambie aquí no se guarda. Cierra esta pestaña.`, '🔒 Facturado', 10);
    return false;
  }
  const filas = filasDePestana_(sh), notas = String(sh.getRange(PANEL_PEST_.notas).getValue() || '');
  const tabP = leerTabla_(HOJA.PIEZAS);
  const piezas = piezasDeTrabajo_(tabP, t.num), porId = {};
  piezas.forEach(p => { porId[String(p.id).trim()] = p; });
  const plan = cambiosPresupuesto(filas, piezas);
  // La última línea escrita en el presupuesto no se borra, se queda con «No cobrar»: marca que el trabajo tiene
  // presupuesto (si no, al volver a abrirlo se añadiría otra vez la mano de obra).
  const propias = piezas.filter(p => p.origen === ORIGEN.PRESUPUESTO).length;
  if (plan.borrar.length && plan.borrar.length === propias && !plan.nuevas.length) plan.noCobrar.push(plan.borrar.shift());
  const ids = reservarIdsPieza_(tabP, plan.nuevas.length);
  prepararEscritura_([tabP, t.tabT]);
  let hecho = false;
  plan.cambios.forEach(c => {
    const p = porId[String(c.id).trim()], o = cambiosPieza_(p, c);
    if ('precio' in c) o['Precio cliente unitario'] = c.precio;
    if ('noCobrar' in c) o['No cobrar'] = c.noCobrar;
    actualizarFila_(tabP, p.fila, o);
    hecho = true;
  });
  plan.noCobrar.forEach(id => { actualizarFila_(tabP, porId[String(id).trim()].fila, { 'No cobrar': true }); hecho = true; });
  if (plan.nuevas.length) {
    agregarFilas_(tabP, plan.nuevas.map((i, k) => filaLineaPresupuesto_(t, filas[i], ids[k])));
    const cId = COLS_PEST_.indexOf('ID') + 1;
    plan.nuevas.forEach((i, k) => sh.getRange(filas[i].fila, cId).setValue(ids[k]));
    hecho = true;
  }
  if (notas !== String(t.f.v['Notas presupuesto'] || '')) { actualizarFila_(t.tabT, t.f.fila, { 'Notas presupuesto': notas }); hecho = true; }
  borrarFilas_(tabP.sh, plan.borrar.map(id => porId[String(id).trim()].fila));
  if (hecho) {
    const que = [plan.cambios.length && `${plan.cambios.length} cambiada(s)`, plan.nuevas.length && `${plan.nuevas.length} nueva(s)`,
      plan.borrar.length + plan.noCobrar.length && `${plan.borrar.length + plan.noCobrar.length} quitada(s)`].filter(Boolean).join(', ');
    log_('INFO', 'guardarPresupuesto', t.num, que || 'notas');
  }
  return hecho;
}

/**
 * Concepto y cantidad cambiados en el presupuesto. En una línea escrita en el presupuesto son su Descripción y su
 * Cantidad. En una pieza comprada van aparte (Concepto cliente, Cantidad cliente): la descripción y la cantidad compradas
 * sirven para los abonos y el coste. Si se vuelve a escribir lo de la pieza, se vacían.
 */
function cambiosPieza_(p, c) {
  const o = {}, propia = p.origen === ORIGEN.PRESUPUESTO, igual = (a, b) => String(a == null ? '' : a).trim() === String(b == null ? '' : b).trim();
  if ('concepto' in c) { if (propia) o['Descripción'] = c.concepto; else o['Concepto cliente'] = igual(c.concepto, p.descripcion) ? '' : c.concepto; }
  if ('cantidad' in c) { if (propia) o['Cantidad'] = c.cantidad; else o['Cantidad cliente'] = igual(c.cantidad, p.cantidadPieza) ? '' : c.cantidad; }
  return o;
}

/** Pone al día las pestañas abiertas de estos trabajos (p. ej. tras escanear un albarán suyo). Sin pestañas abiertas, no lee nada. */
function refrescarPestanas_(trabajos) {
  const abiertas = pestanasAbiertas_(), nums = [...new Set((trabajos || []).map(x => String(x || '').trim().toUpperCase()).filter(x => abiertas[x]))];
  if (!nums.length) return;
  const tabP = leerTabla_(HOJA.PIEZAS);
  nums.forEach(n => { if (pintarLineas_(abiertas[n], lineasDe_(piezasDeTrabajo_(tabP, n)))) log_('INFO', 'refrescarPresupuesto', n, 'Pestaña puesta al día con Piezas'); });
}

/** Cierra la pestaña de presupuesto (no hay nada que guardar: lo escrito ya está en Piezas). */
function cerrarPestana_(num, pestana) {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || ss_();
  const sh = (pestana && ss.getSheetByName(pestana.getName())) || ss.getSheets().find(x => mismoTrabajo_(trabajoDePestana_(x), num));
  if (!sh) return;
  SpreadsheetApp.flush();
  ss.deleteSheet(sh);
}

/** Un trabajo ha cambiado de nº: su pestaña abierta pasa a llamarse con el nuevo. */
function renombrarPestana_(viejo, nuevo) {
  const sh = pestanaDe_(viejo);
  if (!sh) return;
  sh.getRange(PANEL_PEST_.trabajo).setValue(nuevo);
  if (!ss_().getSheetByName(nombrePestana_(nuevo))) sh.setName(nombrePestana_(nuevo));
}

// ---------------------------------------------------------------- PDF

function htmlYTotales_(tipo, num, fecha, t, lineas, notas, presupuesto) {
  const iva = cfgNum_('IVA'), coche = cocheDe_(t.f.v['Matrícula']), cli = datosCliente_(coche.cliente);
  const tot = totalesDocumento(lineas, iva);
  const html = htmlDocumento({ tipo, num, fecha, presupuesto: presupuesto || '', taller: datosTaller_(), cliente: cli, matricula: normPlate(t.f.v['Matrícula']),
    coche: coche.coche, lineas, totales: tot, ivaPct: iva, notas });
  const nombre = `${num} ${cli.nombre} ${normPlate(t.f.v['Matrícula'])}`.replace(/[^\p{L}\p{N} ._-]/gu, '').replace(/\s+/g, ' ').trim() + '.pdf';
  return { html, tot, cli, nombre, iva };
}

/** Guarda la pestaña (si está abierta) y (re)hace el PDF del presupuesto del trabajo. Devuelve {num, url, ruta, total}. */
function pdfPresupuesto_(numTrabajo) {
  const sh = pestanaDe_(numTrabajo);
  if (sh) guardarPestana_(sh);
  const t = leerTrabajo_(numTrabajo);
  if (String(t.f.v['Nº factura'] || '').trim()) throw new Error(`El trabajo ${t.num} ya está facturado en ${t.f.v['Nº factura']}: su presupuesto ya no cambia.`);
  const lineas = lineasDe_(piezasDeTrabajo_(leerTabla_(HOJA.PIEZAS), t.num));
  if (!lineas.length) throw new Error(`El trabajo ${t.num} no tiene líneas: ábrelo con «Abrir presupuesto» y escríbelas.`);
  const hoy = hoyISO_();
  const num = String(t.f.v['Presupuesto'] || '').trim() || siguientePresupuesto_(t.tabT, hoy);
  const d = htmlYTotales_(TIPO_DOC.PRES, num, hoy, t, lineas, t.f.v['Notas presupuesto']);
  prepararEscritura_([t.tabT]);
  const blob = Utilities.newBlob(d.html, 'text/html', 'doc.html').getAs('application/pdf').setName(d.nombre);
  const anio = hoy.slice(0, 4), ruta = `Taller/Presupuestos/${anio}`;
  const id = sobrescribirPdf_(idDeEnlace_(t.f.v['Enlace presupuesto']), d.nombre, blob, num) ||
    carpetaDocumentos_('CARPETA_PRESUPUESTOS', 'Presupuestos', anio).carpeta.createFile(blob).getId();
  const url = urlPdf_(id);
  actualizarFila_(t.tabT, t.f.fila, { 'Presupuesto': loc_(`=HYPERLINK("${url}","${num}")`), 'Enlace presupuesto': url, 'Factura a mano': '' });
  log_('INFO', 'generarPdfPresupuesto', num, `Presupuesto del trabajo ${t.num}: ${d.tot.total} € (${ruta}/${d.nombre})`);
  return { num, url, ruta, total: d.tot.total };
}

const PROP_ULTIMO_PRES_ = 'ULTIMO_PRESUPUESTO';

/** Nº de presupuesto nuevo: nunca uno ya dado (Trabajos, la pestaña de archivo y el último dado, en las propiedades). */
function siguientePresupuesto_(tabT, hoy) {
  const props = PropertiesService.getScriptProperties();
  const usados = tabT.filas.map(f => f.v['Presupuesto']).concat(columnaArchivo_(ARCHIVO.PRES), [props.getProperty(PROP_ULTIMO_PRES_)]);
  const num = siguienteNumeroDoc(cfg_('SERIE_PRESUPUESTOS') || 'P', hoy.slice(0, 4), usados);
  props.setProperty(PROP_ULTIMO_PRES_, num);
  return num;
}

/** Columna A de una pestaña de archivo (los nº de documento de antes de la 32.0.0), o [] si no existe. */
function columnaArchivo_(nombre) {
  const sh = ss_().getSheetByName(nombre);
  return sh && sh.getLastRow() ? sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]).trim()) : [];
}

/**
 * Regenerar un PDF reemplaza el contenido del que ya había: mismo archivo, mismo enlace (el que tenga el cliente sigue
 * valiendo) y nada a la papelera. Necesita el servicio avanzado Drive (appsscript.json). Devuelve su ID, o '' si no hay
 * PDF anterior que siga en Drive o no se ha podido (entonces se crea uno nuevo y el anterior va a la papelera).
 */
function sobrescribirPdf_(id, nombre, blob, num) {
  if (!id) return '';
  let viejo;
  try { viejo = DriveApp.getFileById(id); } catch (e) { return ''; }
  if (!viejo || viejo.isTrashed()) return '';
  try {
    Drive.Files.update({ name: nombre }, id, blob);
    return id;
  } catch (e) {
    log_('AVISO', 'generarPdf', num, `No se ha podido sobrescribir el PDF anterior (${e.message}): se crea otro y el anterior va a la papelera`);
    try { viejo.setTrashed(true); } catch (e2) { /* ya no está */ }
    return '';
  }
}

/**
 * Carpeta Taller/<Facturas|Presupuestos>/<año>. La de Facturas o Presupuestos se busca (o se crea) la primera vez y su
 * ID se guarda en Config; la del año se crea al hacer falta.
 */
function carpetaDocumentos_(clave, nombre, anio) {
  let id = String(cfg_(clave) || '').trim(), base = null;
  if (id) { try { base = DriveApp.getFolderById(id); } catch (e) { throw new Error(`No puedo abrir la carpeta ${nombre} (ID ${id} en Config, ${clave}). ¿Se ha borrado? Vacía ese valor para que se vuelva a buscar Taller/${nombre}.`); } }
  if (!base) {
    const raiz = DriveApp.getRootFolder();
    let taller = subcarpeta_(raiz, 'Taller');
    if (!taller) { const it = DriveApp.getFoldersByName('Taller'); taller = it.hasNext() ? it.next() : raiz.createFolder('Taller'); }
    base = subcarpeta_(taller, nombre) || taller.createFolder(nombre);
    guardarCfg_(clave, base.getId());
    log_('INFO', 'carpetaDocumentos', clave, `Carpeta Taller/${nombre} (ID ${base.getId()}) guardada en Config`);
  }
  const props = PropertiesService.getScriptProperties(), clAnio = `${clave}_${anio}`;
  let carpeta = null;
  const idAnio = props.getProperty(clAnio);
  if (idAnio) { try { carpeta = DriveApp.getFolderById(idAnio); if (carpeta.isTrashed()) carpeta = null; } catch (e) { carpeta = null; } }
  if (!carpeta) {
    carpeta = subcarpeta_(base, String(anio)) || base.createFolder(String(anio));
    props.setProperty(clAnio, carpeta.getId());
  }
  return { carpeta, ruta: `Taller/${nombre}/${anio}` };
}

function subcarpeta_(padre, nombre) { const it = padre.getFoldersByName(nombre); return it.hasNext() ? it.next() : null; }

// ---------------------------------------------------------------- Facturas

/** Nº de todas las facturas emitidas (también las anuladas y las de antes de la 32.0.0). */
function numerosFactura_(tabLF) { return tabLF.filas.map(f => f.v['Nº factura']).concat(columnaArchivo_(ARCHIVO.FACTS)); }

/**
 * Emite la factura del trabajo: guarda antes su pestaña (si está abierta), copia sus líneas en «Líneas factura» con su
 * importe, hace el PDF y protege las filas. Lee todo antes de escribir. Devuelve {num, total, ruta, url, aviso, filaTrabajo}.
 */
function emitirFactura_(numTrabajo) {
  const sh = pestanaDe_(numTrabajo);
  if (sh) guardarPestana_(sh);
  const t = leerTrabajo_(numTrabajo), tabLF = leerTabla_(HOJA.LFACT);
  const ya = String(t.f.v['Nº factura'] || '').trim();
  if (ya) throw new Error(`El trabajo ${t.num} ya está facturado en ${ya}. Si hay un error y no ha llegado al cliente, anúlala (Anular factura).`);
  const lineas = lineasDe_(piezasDeTrabajo_(leerTabla_(HOJA.PIEZAS), t.num));
  if (!lineas.length) throw new Error(`El trabajo ${t.num} no tiene líneas.`);
  const hoy = hoyISO_(), num = siguienteNumeroDoc(cfg_('SERIE_FACTURAS') || 'F', hoy.slice(0, 4), numerosFactura_(tabLF));
  // Numeración correlativa en el tiempo: ninguna factura puede tener fecha anterior a la última de su serie.
  const ultima = tabLF.filas.map(f => aISO_(f.v['Fecha'])).sort().pop();
  if (ultima && ultima > hoy) throw new Error(`Hay una factura con fecha ${ultima}, posterior a hoy: revisa la fecha del sistema o de esa factura.`);
  const d = htmlYTotales_(TIPO_DOC.FACT, num, hoy, t, lineas, t.f.v['Notas presupuesto'], String(t.f.v['Presupuesto'] || '').trim());
  if (!(d.tot.total > 0)) throw new Error(`El trabajo ${t.num} suma 0 €: revisa su presupuesto antes de facturar.`);
  const taller = datosTaller_();
  prepararEscritura_([tabLF, t.tabT]);

  const blob = Utilities.newBlob(d.html, 'text/html', 'doc.html').getAs('application/pdf').setName(d.nombre);
  const anio = hoy.slice(0, 4), ruta = `Taller/Facturas/${anio}`;
  const url = urlPdf_(carpetaDocumentos_('CARPETA_FACTURAS', 'Facturas', anio).carpeta.createFile(blob).getId());
  const filas = agregarFilas_(tabLF, lineas.map(l => ({ 'Nº factura': num, 'Fecha': aFecha_(hoy), 'Nº trabajo': t.num, 'Matrícula': normPlate(t.f.v['Matrícula']),
    'Cliente': d.cli.nombre, 'Concepto': l.concepto, 'Cantidad': l.cantidad, 'Precio unitario': parseNumber(l.precioCliente), 'Base': baseLinea(l),
    'IVA': ivaLinea(l, d.iva), 'Total': totalLinea(l, d.iva), 'Estado': '', 'Ver PDF': loc_(`=HYPERLINK("${url}","Ver PDF")`), 'ID pieza': l.id })));
  const cambios = { 'Nº factura': loc_(`=HYPERLINK("${url}","${num}")`), 'Enlace factura': url, 'Factura a mano': '' };
  if (t.f.v['Estado'] !== ESTADO.ACEPTADO) cambios['Estado'] = ESTADO.ACEPTADO;
  actualizarFila_(t.tabT, t.f.fila, cambios);
  protegerFilas_(tabLF, filas, `Factura emitida ${num}`);
  const avisos = avisosDocumento({ tipo: TIPO_DOC.FACT, nif: d.cli.nif, direccion: d.cli.direccion, total: d.tot.total }, taller);
  log_('INFO', 'emitirFactura', num, `Factura de ${d.cli.nombre} (trabajo ${t.num}): ${d.tot.total} € (${ruta}/${d.nombre})${avisos.length ? ' | ⚠ ' + avisos.join('; ') : ''}`);
  return { num, total: d.tot.total, ruta, url, aviso: avisos.length ? '⚠ ' + avisos.join('; ') : '', filaTrabajo: t.f.fila };
}

/**
 * Anula una factura: sus líneas se quedan con Estado «Anulada» y, si su trabajo la tiene en «Nº factura», el trabajo
 * vuelve a su presupuesto. papelera: mandar su PDF a la papelera (n8n la quita entonces de Box si sigue en PENDIENTES).
 * Devuelve {trabajo}.
 */
function anularFactura_(num, papelera) {
  const tabLF = leerTabla_(HOJA.LFACT), tabT = leerTabla_(HOJA.TRAB);
  const lineas = tabLF.filas.filter(f => String(f.v['Nº factura']).trim() === num);
  if (!lineas.length) throw new Error(`No hay ninguna línea de la factura ${num} en «${HOJA.LFACT}».`);
  if (lineas.every(f => f.v['Estado'] === ANULADA)) throw new Error(`La factura ${num} ya está anulada.`);
  const ft = tabT.filas.find(f => String(f.v['Nº factura'] || '').trim() === num);
  const url = (ft && ft.v['Enlace factura']) || '';
  prepararEscritura_([tabLF, tabT]);
  if (papelera) {
    const id = idDeEnlace_(url) || idDeEnlace_(tabLF.sh.getRange(lineas[0].fila, tabLF.map['Ver PDF']).getFormula());
    if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { log_('AVISO', 'anularFactura', num, `No se ha podido mandar el PDF a la papelera: ${e.message}`); } }
  }
  bloquesSeguidos_(lineas.map(f => f.fila)).forEach(([fila, n]) => tabLF.sh.getRange(fila, tabLF.map['Estado'], n, 1).setValue(ANULADA));
  lineas.forEach(f => { f.v['Estado'] = ANULADA; });
  if (ft) actualizarFila_(tabT, ft.fila, { 'Nº factura': '', 'Enlace factura': '' });
  log_('INFO', 'anularFactura', num, `Factura anulada${ft ? `; el trabajo ${ft.v['Nº trabajo']} vuelve a su presupuesto` : ''}${papelera ? '' : ' (el PDF se queda donde está)'}`);
  return { trabajo: ft ? String(ft.v['Nº trabajo']).trim() : '' };
}

/** Protección con aviso de unas filas (una por bloque de filas seguidas: cada una cuesta su llamada). */
function protegerFilas_(tab, filas, desc) {
  bloquesSeguidos_(filas).forEach(([fila, n]) => tab.sh.getRange(fila, 1, n, anchoTabla_(tab)).protect().setDescription(desc).setWarningOnly(true));
}

/** [[primera fila, nº de filas]] de filas seguidas, de abajo arriba. */
function bloquesSeguidos_(filas) {
  const out = [];
  filas.slice().sort((a, b) => b - a).forEach(f => {
    const u = out[out.length - 1];
    if (u && u[0] === f + 1) { u[0] = f; u[1]++; } else out.push([f, 1]);
  });
  return out;
}

// ---------------------------------------------------------------- Trabajos que cambian de nº

/** ¿Tiene el trabajo algo que conservar aunque se quede sin albaranes? (presupuesto, factura o líneas escritas). */
function tieneDocumentos_(f, tabP) {
  if (String(f.v['Presupuesto'] || '').trim() || String(f.v['Nº factura'] || '').trim()) return true;
  return (tabP || leerTabla_(HOJA.PIEZAS)).filas.some(p => mismoTrabajo_(p.v['Nº trabajo'], f.v['Nº trabajo']) && p.v['Origen'] === ORIGEN.PRESUPUESTO);
}

/**
 * Un trabajo ha cambiado de nº, o se ha borrado y sus albaranes han pasado a otro: sus líneas escritas en el presupuesto,
 * las de sus facturas y su pestaña abierta pasan a numNuevo (las piezas de sus albaranes siguen solas a su albarán).
 */
function moverDocumentosDeTrabajo_(numViejo, numNuevo, plate) {
  if (!String(numViejo || '').trim() || !String(numNuevo || '').trim() || mismoTrabajo_(numViejo, numNuevo)) return;
  const tabP = leerTabla_(HOJA.PIEZAS), tabLF = leerTabla_(HOJA.LFACT);
  const piezas = tabP.filas.filter(f => mismoTrabajo_(f.v['Nº trabajo'], numViejo) && !normAlbaran(f.v['Nº albarán']));
  const facturas = tabLF.filas.filter(f => mismoTrabajo_(f.v['Nº trabajo'], numViejo));
  piezas.forEach(f => actualizarFila_(tabP, f.fila, Object.assign({ 'Nº trabajo': numNuevo }, plate ? { 'Matrícula': plate } : {})));
  facturas.forEach(f => actualizarFila_(tabLF, f.fila, { 'Nº trabajo': numNuevo }));
  renombrarPestana_(numViejo, numNuevo);
  if (piezas.length || facturas.length) log_('INFO', 'moverDocumentos', numViejo, `Del trabajo ${numViejo} al ${numNuevo}: ${piezas.length} línea(s) del presupuesto y ${facturas.length} de factura`);
}

// ---------------------------------------------------------------- Vista previa del PDF

/**
 * Vista previa del PDF en una ventana dentro de la hoja. Un script no puede abrir una pestaña del navegador por su
 * cuenta (lo bloquea como ventana emergente): para eso está el enlace, que la abre con el clic.
 * La ventana necesita el permiso script.container.ui (los avisos de ui.alert no): quien aún no lo ha autorizado se
 * queda sin vista previa, pero el PDF ya está hecho y no debe salirle un error.
 */
function verPdf_(url, num) {
  const id = idDeEnlace_(url);
  if (!id) return;
  const html = `<style>body{margin:0;font-family:Arial,sans-serif}iframe{width:100%;height:calc(100vh - 44px);border:0}
a{display:inline-block;margin:8px 0;padding:6px 14px;background:#1a73e8;color:#fff;border-radius:4px;text-decoration:none}</style>
<a href="${urlPdf_(id)}" target="_blank">Abrir en pestaña nueva</a>
<iframe src="https://drive.google.com/file/d/${id}/preview"></iframe>`;
  try {
    SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(1000).setHeight(760), `PDF de ${num}`);
  } catch (e) {
    if (!/script\.container\.ui/.test(e.message)) throw e;
    toast_(`PDF de ${num} guardado: ábrelo con el enlace de su nº en Trabajos.`, '📄 PDF', 8);
  }
}
