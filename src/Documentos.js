/**
 * Presupuestos y facturas propios (sin Holded).
 *  - Clientes: una fila por cliente; su Nombre es el que se escribe en la columna Cliente de Coches.
 *  - Presupuestos y facturas: una fila por documento. Líneas documento: sus líneas (Nº documento + concepto, cantidad…).
 *  - Presupuesto: se crea desde una fila de Trabajos (con las piezas de sus albaranes que no se han devuelto + mano de
 *    obra) o de Coches (sólo mano de obra). Se edita en Líneas documento y "Generar PDF" lo guarda en
 *    Drive/Taller/Presupuestos/<año>. Se puede regenerar tantas veces como haga falta.
 *  - Factura: "Emitir factura" sobre un presupuesto. Nº correlativo sin huecos (F-2026-0001) reservado con bloqueo,
 *    copia las líneas, guarda totales y datos del cliente como VALORES, PDF en Drive/Taller/Facturas/<año>, pone el
 *    total en la columna Factura del trabajo (si está vacía) y protege sus filas (aviso al editarlas).
 *    Una factura emitida no se vuelve a generar ni a numerar: para corregirla, factura rectificativa.
 * Nada de esto toca Albaranes, Piezas ni Abonos; de Trabajos sólo la columna Factura, y sólo al emitir.
 */

const TIPO_DOC = { PRES: 'Presupuesto', FACT: 'Factura' };
const ESTADOS_DOC = ['Borrador', 'Enviado', 'Aceptado', 'Rechazado', 'Facturado', 'Emitida'];
const TIPOS_LINEA = ['Pieza', 'Mano de obra', 'Otro'];

// ---------------------------------------------------------------- Menú

/** Menú: presupuesto de la fila seleccionada en Trabajos (o de un coche en Coches). */
function nuevoPresupuesto() {
  ejecutar_('nuevoPresupuesto', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const sel = seleccion_();
    let origen = null;
    if (sel.hoja === HOJA.TRAB) {
      const t = leerTabla_(HOJA.TRAB), f = t.filas.find(x => x.fila === sel.fila);
      if (f) origen = { trabajo: String(f.v['Nº trabajo']).trim() };
    } else if (sel.hoja === HOJA.COCHES) {
      const t = leerTabla_(HOJA.COCHES), f = t.filas.find(x => x.fila === sel.fila);
      if (f) origen = { matricula: normPlate(f.v['Matrícula']) };
    }
    if (!origen) {
      const r = preguntar_('Nuevo presupuesto', 'Selecciona una fila de Trabajos (o de Coches) antes de pulsar el menú, o escribe aquí el nº de trabajo o la matrícula:');
      if (!r) return;
      origen = /-\d+$/.test(r) ? { trabajo: r.toUpperCase() } : { matricula: normPlate(r) };
    }
    const num = conBloqueo_(20, () => { const n = crearPresupuesto_(origen); mostrarLineas_(n); return n; });
    toast_(`${num} creado: estas son sus líneas (sin IVA). Cambia precios, cantidades o añade filas con el nº ${num} y pulsa «Generar PDF». ` +
      'Para ver todas las líneas: menú ▸ Ver todas las líneas.', '📝 Presupuesto', 15);
  });
}

/** Menú: muestra sólo las líneas del documento seleccionado (en «Presupuestos y facturas» o en «Líneas documento»). */
function verLineasDocumento() {
  ejecutar_('verLineasDocumento', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    conBloqueo_(20, () => mostrarLineas_(num));
  });
}

/** Menú: quita el filtro de «Líneas documento» (se ven todas las líneas). */
function verTodasLasLineas() {
  ejecutar_('verTodasLasLineas', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = hoja_(HOJA.LDOC);
    sinFiltro_(sh);  // quita los criterios y no hay nada que restaurar: se ve todo
    _filtros[HOJA.LDOC].criterios = [];
    sh.activate();
  });
}

/** Menú: (re)genera el PDF del documento seleccionado. */
function generarPdf() {
  ejecutar_('generarPdf', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    const r = conBloqueo_(30, () => generarPdfDocumento_(num));
    toast_(`PDF de ${num} guardado en ${r.ruta}.`, '📄 PDF', 8);
  });
}

/** Menú: emite la factura del presupuesto seleccionado. */
function emitirFactura() {
  ejecutar_('emitirFactura', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    const ui = SpreadsheetApp.getUi();
    if (ui.alert('Emitir factura', `Se va a emitir la factura de ${num} con el siguiente número de la serie. Una factura emitida ya no se puede cambiar (sólo rectificar). ¿Seguir?`, ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
    const r = conBloqueo_(30, () => emitirFactura_(num));
    irADocumento_(r.num);
    toast_(`Factura ${r.num} emitida (${r.total.toFixed(2)} €). PDF en ${r.ruta}.${r.aviso ? ' ' + r.aviso : ''}`, '✅ Factura', 12);
  });
}

/** Menú: abre la ficha del cliente de la fila seleccionada (Coches, Trabajos, Clientes o un documento). */
function verFichaCliente() {
  ejecutar_('verFichaCliente', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const sel = seleccion_();
    let cliente = '';
    const col = { [HOJA.COCHES]: 'Cliente', [HOJA.TRAB]: 'Cliente', [HOJA.ALB]: 'Cliente', [HOJA.CLIENTES]: 'Nombre', [HOJA.DOCS]: 'Cliente' }[sel.hoja];
    if (col) { const t = leerTabla_(sel.hoja), f = t.filas.find(x => x.fila === sel.fila); if (f) cliente = String(f.v[col] || '').trim(); }
    const sh = hoja_(HOJA.FICHA);
    if (cliente) sh.getRange('B1').setValue(cliente);
    sh.activate();
    sh.getRange('B1').activate();
  });
}

// ---------------------------------------------------------------- Clientes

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
  const t = leerTabla_(HOJA.CLIENTES), f = t.filas.find(x => String(x.v['Nombre']).trim() === String(nombre).trim());
  const v = f ? f.v : {};
  const dir = [v['Dirección'], [v['CP'], v['Población']].filter(x => x !== '' && x != null).join(' ')].filter(x => x !== '' && x != null && String(x).trim() !== '').join(', ');
  return { nombre: String(nombre || ''), fiscal: String(v['Nombre fiscal'] || '').trim() || String(nombre || ''), nif: String(v['NIF'] || '').trim(), direccion: dir,
    telefono: String(v['Teléfono'] || ''), email: String(v['Email'] || '') };
}

// ---------------------------------------------------------------- Crear presupuesto

/** origen: {trabajo} o {matricula}. Devuelve el nº del presupuesto. */
function crearPresupuesto_(origen) {
  const iva = cfgNum_('IVA');
  let matricula = origen.matricula || '', trabajo = origen.trabajo || '', piezas = [], sinPiezas = [];
  if (trabajo) {
    const tt = leerTabla_(HOJA.TRAB), ft = tt.filas.find(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo));
    if (!ft) throw new Error(`No existe el trabajo ${trabajo} en Trabajos.`);
    trabajo = String(ft.v['Nº trabajo']).trim();
    matricula = normPlate(ft.v['Matrícula']);
    const albs = leerTabla_(HOJA.ALB).filas.filter(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo));
    const tabP = leerTabla_(HOJA.PIEZAS);
    albs.forEach(a => {
      const num = normAlbaran(a.v['Nº albarán']), ps = num ? piezasDeAlbaran_(tabP, num) : [];
      if (ps.length) ps.forEach(p => piezas.push({ id: p.v['ID'], albaran: num, referencia: p.v['Referencia pieza'], descripcion: p.v['Descripción'],
        cantidad: p.v['Cantidad'], precioBase: p.v['Precio base'], costeSinIva: p.v['Precio descontado sin IVA'], reembolso: p.v['Reembolso'] === true }));
      else sinPiezas.push({ albaran: num, proveedor: a.v['Proveedor'], precioConIva: a.v['Precio con IVA'] });
    });
  }
  if (!matricula) throw new Error('Falta la matrícula.');
  const coche = leerTabla_(HOJA.COCHES).filas.find(f => normPlate(f.v['Matrícula']) === matricula);
  const cliente = coche ? String(coche.v['Cliente'] || '').trim() : '';
  if (!cliente) throw new Error(`La matrícula ${matricula} no tiene cliente en la pestaña Coches. Rellénalo allí y vuelve a intentarlo.`);
  sincronizarClientes_();

  const lineas = lineasPresupuesto({ piezas, albaranesSinPiezas: sinPiezas, margen: cfg_('MARGEN_PIEZAS'), precioHora: cfg_('PRECIO_HORA'), iva });
  const docs = leerTabla_(HOJA.DOCS), hoy = hoyISO_();
  const num = siguienteNumeroDoc(cfg_('SERIE_PRESUPUESTOS') || 'P', hoy.slice(0, 4), docs.filas.map(f => f.v['Nº']));
  const fila = docs.libre;
  agregarFilas_(docs, [Object.assign({ 'Tipo': TIPO_DOC.PRES, 'Nº': num, 'Fecha': aFecha_(hoy), 'Cliente': cliente, 'Matrícula': matricula,
    'Nº trabajo': trabajo, 'Estado': 'Borrador' }, formulasTotales_(fila))]);
  escribirLineas_(num, lineas);
  log_('INFO', 'crearPresupuesto', num, `Presupuesto de ${cliente} (${matricula}${trabajo ? ', trabajo ' + trabajo : ''}) con ${lineas.length} líneas`);
  return num;
}

/** Totales de un borrador: fórmulas sobre Líneas documento (se ven al momento al cambiar una línea). */
function formulasTotales_(r) {
  const d = letras_(HOJA.DOCS), l = letras_(HOJA.LDOC), L = `'${HOJA.LDOC}'`;
  const base = `=ROUND(SUMIFS(${L}!$${l['Importe']}:$${l['Importe']},${L}!$${l['Nº documento']}:$${l['Nº documento']},${d['Nº']}${r}),2)`;
  return { 'Base imponible': loc_(base), 'IVA': loc_(`=ROUND(${d['Base imponible']}${r}*IVA,2)`), 'Total': loc_(`=${d['Base imponible']}${r}+${d['IVA']}${r}`) };
}

function escribirLineas_(num, lineas) {
  const tab = leerTabla_(HOJA.LDOC);
  agregarFilas_(tab, lineas.map(l => ({ 'Nº documento': num, 'Tipo': l.tipo, 'Concepto': l.concepto, 'Referencia': l.referencia,
    'Cantidad': l.cantidad, 'Precio': l.precio, 'Dto': l.dto === '' ? '' : fraccionDto(l.dto), 'ID pieza': l.idPieza == null ? '' : l.idPieza })));
}

// ---------------------------------------------------------------- Leer un documento

function leerDocumento_(num) {
  const docs = leerTabla_(HOJA.DOCS), f = docs.filas.find(x => String(x.v['Nº']).trim() === String(num).trim());
  if (!f) throw new Error(`No existe el documento ${num} en «${HOJA.DOCS}».`);
  const tabL = leerTabla_(HOJA.LDOC);
  const lineas = tabL.filas.filter(x => String(x.v['Nº documento']).trim() === f.v['Nº']).map(x => ({ fila: x.fila,
    tipo: x.v['Tipo'], concepto: x.v['Concepto'], referencia: x.v['Referencia'], cantidad: x.v['Cantidad'], precio: x.v['Precio'], dto: x.v['Dto'], idPieza: x.v['ID pieza'] }));
  return { docs, fila: f.fila, v: f.v, tabL, lineas };
}

function datosTaller_() {
  return { nombre: String(cfg_('TALLER_NOMBRE') || ''), nif: String(cfg_('TALLER_NIF') || ''), direccion: String(cfg_('TALLER_DIRECCION') || ''),
    telefono: String(cfg_('TALLER_TELEFONO') || ''), email: String(cfg_('TALLER_EMAIL') || ''), iban: String(cfg_('TALLER_IBAN') || ''), pie: String(cfg_('PIE_DOCUMENTOS') || '') };
}

// ---------------------------------------------------------------- PDF

/** (Re)genera el PDF de un documento. Una factura que ya tiene PDF no se vuelve a generar. Devuelve {url, ruta}. */
function generarPdfDocumento_(num) {
  const d = leerDocumento_(num), v = d.v, iva = cfgNum_('IVA');
  if (v['Tipo'] === TIPO_DOC.FACT && String(v['Enlace PDF'] || '').trim()) throw new Error(`La factura ${num} ya tiene su PDF. Una factura emitida no se regenera: si hay un error, haz una rectificativa.`);
  if (!d.lineas.length) throw new Error(`${num} no tiene líneas en «${HOJA.LDOC}».`);
  const tot = totalesDocumento(d.lineas, iva), taller = datosTaller_();
  const esFact = v['Tipo'] === TIPO_DOC.FACT;
  // Factura: los datos del cliente copiados al emitirla. Presupuesto: los de hoy.
  const cli = esFact ? { nombre: v['Cliente'], fiscal: v['Nombre fiscal'] || v['Cliente'], nif: v['NIF'], direccion: v['Dirección'] } : datosCliente_(v['Cliente']);
  const coche = leerTabla_(HOJA.COCHES).filas.find(f => normPlate(f.v['Matrícula']) === normPlate(v['Matrícula']));
  const fecha = aISO_(v['Fecha']) || hoyISO_();
  const html = htmlDocumento({ tipo: v['Tipo'], num, fecha, presupuesto: esFact ? v['Presupuesto'] : '', taller, cliente: cli, matricula: v['Matrícula'], coche: coche ? coche.v['Coche'] : '',
    lineas: d.lineas, totales: tot, ivaPct: iva, diasValidez: cfgNum_('DIAS_VALIDEZ_PRESUPUESTO') });
  const carpeta = carpetaDocumentos_(esFact ? 'CARPETA_FACTURAS' : 'CARPETA_PRESUPUESTOS', esFact ? 'Facturas' : 'Presupuestos', fecha.slice(0, 4));
  const nombre = `${num} ${cli.nombre} ${v['Matrícula'] || ''}`.replace(/[^\p{L}\p{N} ._-]/gu, '').replace(/\s+/g, ' ').trim() + '.pdf';
  const viejo = idDeEnlace_(v['Enlace PDF']);
  if (viejo) { try { DriveApp.getFileById(viejo).setTrashed(true); } catch (e) { log_('AVISO', 'generarPdf', num, `No se ha podido mandar a la papelera el PDF anterior: ${e.message}`); } }
  const blob = Utilities.newBlob(html, 'text/html', 'doc.html').getAs('application/pdf').setName(nombre);
  const archivo = carpeta.carpeta.createFile(blob), url = urlPdf_(archivo.getId());
  const avisos = avisosDocumento({ tipo: v['Tipo'], nif: cli.nif, direccion: cli.direccion, total: tot.total }, taller);
  const cambios = { 'Enlace PDF': url, 'Ver PDF': loc_(`=HYPERLINK("${url}","Ver PDF")`), 'Avisos': avisos.length ? '⚠ ' + avisos.join('; ') : '' };
  if (!esFact && v['Estado'] === 'Borrador') cambios['Estado'] = 'Enviado';
  actualizarFila_(d.docs, d.fila, cambios);
  log_('INFO', 'generarPdf', num, `PDF guardado en ${carpeta.ruta}/${nombre}`);
  return { url, ruta: carpeta.ruta, nombre, html, totales: tot };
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
  const carpeta = subcarpeta_(base, String(anio)) || base.createFolder(String(anio));
  return { carpeta, ruta: `Taller/${nombre}/${anio}` };
}

function subcarpeta_(padre, nombre) { const it = padre.getFoldersByName(nombre); return it.hasNext() ? it.next() : null; }

// ---------------------------------------------------------------- Emitir factura

/** Emite la factura de un presupuesto (o la reintenta si una factura quedó sin PDF). Devuelve {num, total, ruta, aviso}. */
function emitirFactura_(numPres) {
  const p = leerDocumento_(numPres), v = p.v, iva = cfgNum_('IVA');
  if (v['Tipo'] === TIPO_DOC.FACT) {
    if (String(v['Enlace PDF'] || '').trim()) throw new Error(`${numPres} ya es una factura emitida.`);
    const r = generarPdfDocumento_(numPres);  // factura numerada a la que le faltó el PDF (p. ej. un corte a medias)
    protegerDocumento_(numPres);
    return { num: numPres, total: r.totales.total, ruta: r.ruta, aviso: '' };
  }
  if (String(v['Factura'] || '').trim()) throw new Error(`El presupuesto ${numPres} ya se facturó en ${v['Factura']}.`);
  if (!p.lineas.length) throw new Error(`${numPres} no tiene líneas.`);
  const tot = totalesDocumento(p.lineas, iva);
  if (!(tot.total > 0)) throw new Error(`${numPres} suma 0 €: revisa las líneas antes de facturar.`);
  const hoy = hoyISO_(), cli = datosCliente_(v['Cliente']);
  const num = siguienteNumeroDoc(cfg_('SERIE_FACTURAS') || 'F', hoy.slice(0, 4), p.docs.filas.map(f => f.v['Nº']));
  // Una factura no puede tener fecha anterior a la última de su serie (numeración correlativa en el tiempo).
  const ultima = p.docs.filas.filter(f => f.v['Tipo'] === TIPO_DOC.FACT).map(f => aISO_(f.v['Fecha'])).sort().pop();
  if (ultima && ultima > hoy) throw new Error(`Hay una factura con fecha ${ultima}, posterior a hoy: revisa la fecha del sistema o de esa factura.`);

  agregarFilas_(p.docs, [{ 'Tipo': TIPO_DOC.FACT, 'Nº': num, 'Fecha': aFecha_(hoy), 'Cliente': v['Cliente'], 'Matrícula': v['Matrícula'],
    'Nº trabajo': v['Nº trabajo'], 'Base imponible': tot.base, 'IVA': tot.iva, 'Total': tot.total, 'Estado': 'Emitida', 'Presupuesto': numPres,
    'Nombre fiscal': cli.fiscal, 'NIF': cli.nif, 'Dirección': cli.direccion }]);
  escribirLineas_(num, p.lineas);
  actualizarFila_(p.docs, p.fila, { 'Estado': 'Facturado', 'Factura': num });
  log_('INFO', 'emitirFactura', num, `Factura de ${v['Cliente']} desde ${numPres}: ${tot.total} €`);
  SpreadsheetApp.flush();
  const r = generarPdfDocumento_(num);
  protegerDocumento_(num);
  return { num, total: tot.total, ruta: r.ruta, aviso: ponerFacturaEnTrabajo_(v['Nº trabajo'], num, tot.total) };
}

/** Total de la factura en la columna Factura del trabajo, sólo si está vacía. Devuelve un aviso si no la ha puesto. */
function ponerFacturaEnTrabajo_(trabajo, num, total) {
  if (!String(trabajo || '').trim()) return '';
  const t = leerTabla_(HOJA.TRAB), f = t.filas.find(x => mismoTrabajo_(x.v['Nº trabajo'], trabajo));
  if (!f) return `El trabajo ${trabajo} ya no existe: pon el importe a mano.`;
  const actual = parseNumber(f.v['Factura']);
  if (f.v['Factura'] !== '' && f.v['Factura'] != null) {
    if (Math.abs(actual - total) < 0.005) return '';
    log_('AVISO', 'emitirFactura', num, `El trabajo ${trabajo} ya tenía Factura = ${f.v['Factura']}; no se cambia por ${total}`);
    return `El trabajo ${trabajo} ya tenía otro importe en Factura (${f.v['Factura']}): no se ha cambiado.`;
  }
  actualizarFila_(t, f.fila, { 'Factura': total });
  return '';
}

/** Protección con aviso de la fila de la factura y sus líneas: Sheets avisa antes de dejar cambiarlas. */
function protegerDocumento_(num) {
  const d = leerDocumento_(num);
  const proteger = (sh, fila, ancho) => sh.getRange(fila, 1, 1, ancho).protect().setDescription(`Factura emitida ${num}`).setWarningOnly(true);
  proteger(d.docs.sh, d.fila, anchoTabla_(d.docs));
  d.lineas.forEach(l => proteger(d.tabL.sh, l.fila, anchoTabla_(d.tabL)));
}

// ---------------------------------------------------------------- Ver las líneas de un documento

/**
 * Deja «Líneas documento» filtrada por un documento (sus líneas y las filas vacías, para poder añadir líneas al final)
 * y selecciona su primera línea.
 * Con filtros hay que tener cuidado: Sheets NO guarda fórmulas ni fechas que un script escribe en filas ocultas (ver
 * sinFiltro_). Por eso aquí no se pone el criterio directamente: se apunta como el criterio "a restaurar" y lo pone
 * restaurarFiltros_ al final de la ejecución (ejecutar_), después de un flush y de todas las escrituras. Cualquier
 * escritura posterior (otro presupuesto, una factura, una línea a mano) vuelve a quitar el filtro antes de escribir.
 * El filtro de la pestaña se rehace para que cubra toda la tabla (columnas y filas), por si alguien puso uno más pequeño.
 */
function mostrarLineas_(num) {
  const tab = leerTabla_(HOJA.LDOC), sh = tab.sh, ancho = anchoTabla_(tab), col = tab.map['Nº documento'];
  sinFiltro_(sh);
  const filas = Math.max(sh.getMaxRows(), tab.libre + 100);
  if (filas > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), filas - sh.getMaxRows());
  let f = sh.getFilter();
  if (f) {
    const r = f.getRange();
    if (r.getRow() !== 1 || r.getColumn() !== 1 || r.getNumColumns() < ancho || r.getLastRow() < filas) { f.remove(); f = null; }
  }
  if (!f) sh.getRange(1, 1, filas, ancho).createFilter();
  const c = colLetra_(col), lit = String(num).replace(/"/g, '""');
  const criterio = SpreadsheetApp.newFilterCriteria().whenFormulaSatisfied(loc_(`=OR(TRIM($${c}2)="${lit}",$${c}2="")`)).build();
  _filtros[HOJA.LDOC] = { sh, criterios: [[col, criterio]] };  // lo pone restaurarFiltros_ al terminar (ver arriba)
  const primera = tab.filas.find(x => String(x.v['Nº documento']).trim() === num);
  sh.activate();
  sh.getRange(primera ? primera.fila : tab.libre, tab.map[primera ? 'Precio' : 'Nº documento']).activate();
}

// ---------------------------------------------------------------- Selección

function seleccion_() {
  try { const sh = ss_().getActiveSheet(), r = sh.getActiveRange(); return { hoja: sh.getName(), fila: r ? r.getRow() : 0 }; }
  catch (e) { return { hoja: '', fila: 0 }; }
}

/** Nº del documento de la fila seleccionada (en «Presupuestos y facturas» o en «Líneas documento»); si no, lo pregunta. */
function documentoSeleccionado_() {
  const sel = seleccion_();
  const col = { [HOJA.DOCS]: 'Nº', [HOJA.LDOC]: 'Nº documento' }[sel.hoja];
  if (col) { const t = leerTabla_(sel.hoja), f = t.filas.find(x => x.fila === sel.fila); if (f && String(f.v[col]).trim()) return String(f.v[col]).trim(); }
  return preguntar_('Documento', `Selecciona una fila en «${HOJA.DOCS}» antes de pulsar el menú, o escribe aquí el nº (P-2026-0001):`);
}

function preguntar_(titulo, texto) {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt(titulo, texto, ui.ButtonSet.OK_CANCEL);
  return r.getSelectedButton() === ui.Button.OK ? String(r.getResponseText()).trim() : '';
}

function irADocumento_(num) {
  try {
    const t = leerTabla_(HOJA.DOCS), f = t.filas.find(x => x.v['Nº'] === num);
    if (f) { t.sh.activate(); t.sh.getRange(f.fila, 1).activate(); }
  } catch (e) { /* sin interfaz (editor o pruebas) */ }
}
