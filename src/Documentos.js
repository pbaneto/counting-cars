/**
 * Presupuestos y facturas propios (sin Holded).
 *  - Clientes: una fila por cliente; su Nombre es el que se escribe en la columna Cliente de Coches.
 *  - Presupuestos y Facturas: una fila por documento. Líneas documento: las líneas de los dos (Nº documento + concepto,
 *    cantidad…). Es una pestaña oculta: se abre desde Presupuestos, filtrada por el presupuesto que se edita.
 *  - Presupuesto: se crea desde una fila de Trabajos, con las piezas de sus albaranes que no se han devuelto + mano de
 *    obra. Se edita en Líneas documento y "Generar PDF" lo guarda en
 *    Drive/Taller/Presupuestos/<año>. Se puede regenerar tantas veces como haga falta.
 *  - Factura: "Emitir factura" sobre un presupuesto. Nº correlativo sin huecos (F-2026-0001) reservado con bloqueo,
 *    copia las líneas, guarda totales y datos del cliente como VALORES, PDF en Drive/Taller/Facturas/<año>, pone el
 *    total en la columna Factura del trabajo (si está vacía) y protege sus filas (aviso al editarlas).
 *    Una factura emitida no se vuelve a generar ni a numerar: para corregirla, factura rectificativa.
 *  - Anular factura (emitida por error, sin entregar al cliente): la fila se queda con Estado "Anulada" y su nº no se
 *    reutiliza; el PDF va a la papelera (n8n lo quita entonces de Box, si sigue en PENDIENTES) y el presupuesto vuelve
 *    a estar sin facturar.
 * Nada de esto toca Albaranes, Piezas ni Abonos; de Trabajos sólo la columna Factura, al emitir y al anular.
 */

const TIPO_DOC = { PRES: 'Presupuesto', FACT: 'Factura' };
// Estado de un presupuesto: Borrador → Emitido (al generar el PDF) → Facturado.
const ESTADOS_DOC = ['Borrador', 'Emitido', 'Facturado'];
const ANULADA = 'Anulada';

// ---------------------------------------------------------------- Menú

/** Menú: presupuesto del trabajo de la fila seleccionada en Trabajos. */
function nuevoPresupuesto() {
  ejecutar_('nuevoPresupuesto', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const sel = seleccion_();
    let trabajo = '';
    if (sel.hoja === HOJA.TRAB) {
      const f = leerTabla_(HOJA.TRAB).filas.find(x => x.fila === sel.fila);
      if (f) trabajo = String(f.v['Nº trabajo']).trim();
    }
    if (!trabajo) {
      const r = preguntar_('Nuevo presupuesto', 'Selecciona una fila de Trabajos antes de pulsar el menú, o escribe aquí el nº de trabajo:');
      if (!r) return;
      trabajo = r.toUpperCase();
    }
    if (!pedirClienteSiFalta_(trabajo)) return;
    const num = conHojaAlDia_(20, () => { const n = crearPresupuesto_(trabajo); mostrarLineas_(n); return n; });
    toast_(`${num} creado: estas son sus líneas. Cambia el «Precio cliente unitario» (sin IVA) o añade líneas en las filas vacías de abajo, y al terminar pulsa Counting Cars ▸ Generar PDF (desde aquí mismo).`,
      '📝 Presupuesto', 15);
  });
}

/** Menú: abre «Líneas documento» con sólo las líneas del presupuesto (o factura) seleccionado. */
function verLineasDocumento() {
  ejecutar_('verLineasDocumento', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    conHojaAlDia_(30, () => { sincronizarPresupuesto_(num); mostrarLineas_(num); });
  });
}

/** Menú: (re)genera el PDF del documento seleccionado. */
function generarPdf() {
  ejecutar_('generarPdf', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    const r = conHojaAlDia_(30, () => generarPdfDocumento_(num));
    irADocumento_(num);
    ocultarLineas_();
    toast_(`PDF de ${num} guardado en ${r.ruta}.`, '📄 PDF', 8);
    verPdf_(r.url, num);
  });
}

/** Menú: emite la factura del presupuesto seleccionado. */
function emitirFactura() {
  ejecutar_('emitirFactura', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    const r = conHojaAlDia_(30, () => emitirFactura_(num));
    irADocumento_(r.num);
    ocultarLineas_();
    toast_(`Factura ${r.num} emitida (${r.total.toFixed(2)} €). PDF en ${r.ruta}.${r.aviso ? ' ' + r.aviso : ''}`, '✅ Factura', 12);
    verPdf_(r.url, r.num);
  });
}

/** Abre la ficha del cliente de la fila seleccionada (Coches, Trabajos, Clientes o un documento). */
function verFichaCliente() {
  ejecutar_('verFichaCliente', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const sel = seleccion_();
    let cliente = '';
    const col = { [HOJA.COCHES]: 'Cliente', [HOJA.TRAB]: 'Cliente', [HOJA.ALB]: 'Cliente', [HOJA.CLIENTES]: 'Nombre', [HOJA.PRES]: 'Cliente', [HOJA.FACTS]: 'Cliente' }[sel.hoja];
    if (col) { const t = leerTabla_(sel.hoja), f = t.filas.find(x => x.fila === sel.fila); if (f) cliente = String(f.v[col] || '').trim(); }
    const sh = hoja_(HOJA.FICHA);
    if (cliente) sh.getRange('B1').setValue(cliente);
    sh.activate();
    sh.getRange('B1').activate();
  });
}

/**
 * Si el coche del trabajo no tiene cliente en Coches, lo pregunta y lo apunta allí (en vez de parar con un error).
 * Devuelve false si se cancela. Si el trabajo o su matrícula no existen, sigue: crearPresupuesto_ da el error.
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
  });
  log_('INFO', 'nuevoPresupuesto', HOJA.COCHES, `Cliente de ${matricula}: ${nombre}`);
  return true;
}

/** Como conBloqueo_, pero antes pone la hoja al día con el código (migraciones): estas acciones leen sus columnas por nombre. */
function conHojaAlDia_(seg, fn) { return conBloqueo_(seg, () => { actualizarHoja_(false); return fn(); }); }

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
  const t = leerTabla_(HOJA.CLIENTES), f = t.filas.find(x => String(x.v['Nombre']).trim().toLowerCase() === String(nombre).trim().toLowerCase());
  const v = f ? f.v : {};
  const dir = [v['Dirección'], [v['CP'], v['Población']].filter(x => x !== '' && x != null).join(' ')].filter(x => x !== '' && x != null && String(x).trim() !== '').join(', ');
  return { nombre: String(nombre || ''), fiscal: String(v['Nombre fiscal'] || '').trim() || String(nombre || ''), nif: String(v['NIF'] || '').trim(), direccion: dir,
    telefono: String(v['Teléfono'] || ''), email: String(v['Email'] || '') };
}

// ---------------------------------------------------------------- Crear presupuesto

/**
 * Líneas que le tocan hoy a un trabajo (sus piezas no devueltas, albaranes sin piezas y mano de obra). Antes pone ID a
 * las piezas que no lo tienen (escritas a mano hace un momento): sin ID no se podría saber si ya están en el presupuesto.
 */
function lineasDeTrabajo_(trabajo) {
  const piezas = [], sinPiezas = [], tabAlb = leerTabla_(HOJA.ALB), tabP = leerTabla_(HOJA.PIEZAS);
  asegurarIdsPiezas_(tabP);
  tabAlb.filas.filter(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo)).forEach(a => {
    const num = normAlbaran(a.v['Nº albarán']), ps = num ? piezasDeAlbaran_(tabP, num) : [];
    if (ps.length) ps.forEach(p => piezas.push({ id: p.v['ID'], albaran: num, descripcion: p.v['Descripción'], cantidad: p.v['Cantidad'], precioBase: p.v['Precio base'],
      descuento: p.v['Dto'], costeSinIva: p.v['Precio sin IVA'], reembolso: p.v['Reembolso'] === true }));
    else sinPiezas.push({ albaran: num, proveedor: a.v['Proveedor'], precioConIva: a.v['Precio con IVA'] });
  });
  return lineasPresupuesto({ piezas, albaranesSinPiezas: sinPiezas, precioHora: cfg_('PRECIO_HORA'), iva: cfgNum_('IVA') });
}

function crearPresupuesto_(trabajo) {
  const ft = leerTabla_(HOJA.TRAB).filas.find(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo));
  if (!ft) throw new Error(`No existe el trabajo ${trabajo} en Trabajos.`);
  trabajo = String(ft.v['Nº trabajo']).trim();
  const matricula = normPlate(ft.v['Matrícula']);
  if (!matricula) throw new Error(`El trabajo ${trabajo} no tiene matrícula.`);
  const coche = leerTabla_(HOJA.COCHES).filas.find(f => normPlate(f.v['Matrícula']) === matricula);
  const cliente = coche ? String(coche.v['Cliente'] || '').trim() : '';
  if (!cliente) throw new Error(`La matrícula ${matricula} no tiene cliente en la pestaña Coches. Rellénalo allí y vuelve a intentarlo.`);
  sincronizarClientes_();

  const lineas = lineasDeTrabajo_(trabajo);
  const docs = leerTabla_(HOJA.PRES), hoy = hoyISO_();
  const num = siguienteNumeroDoc(cfg_('SERIE_PRESUPUESTOS') || 'P', hoy.slice(0, 4), docs.filas.map(f => f.v['Nº']));
  const fila = docs.libre;
  agregarFilas_(docs, [Object.assign({ 'Nº': num, 'Fecha': aFecha_(hoy), 'Cliente': cliente, 'Matrícula': matricula,
    'Nº trabajo': trabajo, 'Estado': 'Borrador', 'IDs incluidos': textoDeIds(lineas.map(l => l.id)) }, formulasTotales_(fila))]);
  escribirLineas_(num, lineas);
  log_('INFO', 'crearPresupuesto', num, `Presupuesto de ${cliente} (${matricula}, trabajo ${trabajo}) con ${lineas.length} líneas`);
  return num;
}

/**
 * Totales de un presupuesto: fórmulas sobre Líneas documento (se ven al momento al cambiar una línea). Igual que
 * totalesDocumento: base = Σ cantidad × precio cliente, total = Σ cantidad × (precio cliente + IVA), IVA = la diferencia.
 */
function formulasTotales_(r) {
  const d = letras_(HOJA.PRES), l = letras_(HOJA.LDOC), fc = ESQUEMA['Líneas documento'].filaCabecera + 1;
  const suma = h => `=${sumaLineas_(l, fc, `'${HOJA.LDOC}'!`, `${d['Nº']}${r}`, h)}`;
  return { 'Base imponible': loc_(suma('Precio cliente')), 'IVA': loc_(`=${d['Total']}${r}-${d['Base imponible']}${r}`), 'Total': loc_(suma('Precio cliente + IVA')) };
}

function escribirLineas_(num, lineas) {
  const tab = leerTabla_(HOJA.LDOC);
  agregarFilas_(tab, lineas.map(l => ({ 'Nº documento': num, 'Concepto': l.concepto, 'Cantidad': l.cantidad,
    'Mi precio': l.miPrecio == null ? '' : l.miPrecio, 'Precio cliente unitario': l.precioCliente, 'ID pieza': l.id || '' })));
}

/**
 * Pone las líneas de un presupuesto (no facturado) al día con su trabajo: añade las piezas o albaranes que nunca se han
 * puesto en él (ver lineasPorSincronizar) y quita las de piezas que ya no están (devueltas o borradas). Las demás no se
 * tocan (ni sus precios). Lo puesto se apunta en «IDs incluidos» del presupuesto.
 */
function sincronizarPresupuesto_(num) {
  const d = leerDocumento_(num), trabajo = String(d.v['Nº trabajo'] || '').trim();
  if (d.esFact || d.v['Estado'] === 'Facturado' || !trabajo) return;
  const actuales = lineasDeTrabajo_(trabajo), antes = idsDeTexto(d.v['IDs incluidos']);
  const { nuevas, sobran } = lineasPorSincronizar(d.lineas, actuales, antes);
  const ids = textoDeIds(antes.concat(d.lineas.map(l => l.id), actuales.map(l => l.id)));
  if (ids !== textoDeIds(antes)) actualizarFila_(d.docs, d.fila, { 'IDs incluidos': ids });
  if (!nuevas.length && !sobran.length) return;
  const sh = d.tabL.sh;
  sobran.map(l => l.fila).sort((a, b) => b - a).forEach(f => { sinFiltro_(sh); sh.deleteRow(f); });
  escribirLineas_(num, nuevas);
  const que = [nuevas.length && `${nuevas.length} línea(s) nueva(s): ${nuevas.map(l => l.concepto).join(', ')}`, sobran.length && `${sobran.length} quitada(s): ${sobran.map(l => l.concepto).join(', ')}`];
  log_('INFO', 'verLineasDocumento', num, `Líneas al día con el trabajo ${trabajo}: ${que.filter(Boolean).join('; ')}`);
  toast_(que.filter(Boolean).join('. '), `🔄 ${num}`, 8);
}

// ---------------------------------------------------------------- Leer un documento

/** Presupuesto o factura por su nº: {docs (su tabla), fila, v, esFact, tabL, lineas}. */
function leerDocumento_(num) {
  const clave = String(num).trim();
  let docs = leerTabla_(HOJA.PRES), f = docs.filas.find(x => String(x.v['Nº']).trim() === clave);
  if (!f) { docs = leerTabla_(HOJA.FACTS); f = docs.filas.find(x => String(x.v['Nº']).trim() === clave); }
  if (!f) throw new Error(`No existe el documento ${num} en «${HOJA.PRES}» ni en «${HOJA.FACTS}».`);
  const tabL = leerTabla_(HOJA.LDOC);
  const lineas = tabL.filas.filter(x => String(x.v['Nº documento']).trim() === clave).map(x => ({ fila: x.fila,
    concepto: x.v['Concepto'], cantidad: x.v['Cantidad'], miPrecio: x.v['Mi precio'], precioCliente: x.v['Precio cliente unitario'],
    id: x.v['ID pieza'] }));
  return { docs, fila: f.fila, v: f.v, esFact: docs.nombre === HOJA.FACTS, tabL, lineas };
}

function datosTaller_() {
  return { nombre: String(cfg_('TALLER_NOMBRE') || ''), nif: String(cfg_('TALLER_NIF') || ''), direccion: String(cfg_('TALLER_DIRECCION') || ''),
    telefono: String(cfg_('TALLER_TELEFONO') || ''), email: String(cfg_('TALLER_EMAIL') || ''), iban: String(cfg_('TALLER_IBAN') || '') };
}

// ---------------------------------------------------------------- PDF

/** (Re)genera el PDF de un documento. Una factura que ya tiene PDF no se vuelve a generar. Devuelve {url, ruta}. */
function generarPdfDocumento_(num) {
  const d = leerDocumento_(num), v = d.v, iva = cfgNum_('IVA'), esFact = d.esFact, tipo = esFact ? TIPO_DOC.FACT : TIPO_DOC.PRES;
  if (esFact && String(v['Enlace PDF'] || '').trim()) throw new Error(`La factura ${num} ya tiene su PDF. Una factura emitida no se regenera: si hay un error, haz una rectificativa.`);
  if (!d.lineas.length) throw new Error(`${num} no tiene líneas en «${HOJA.LDOC}».`);
  const tot = totalesDocumento(d.lineas, iva), taller = datosTaller_();
  // Factura: los datos del cliente copiados al emitirla. Presupuesto: los de hoy.
  const cli = esFact ? { nombre: v['Cliente'], fiscal: v['Nombre fiscal'] || v['Cliente'], nif: v['NIF'], direccion: v['Dirección'] } : datosCliente_(v['Cliente']);
  const coche = leerTabla_(HOJA.COCHES).filas.find(f => normPlate(f.v['Matrícula']) === normPlate(v['Matrícula']));
  const fecha = aISO_(v['Fecha']) || hoyISO_();
  const html = htmlDocumento({ tipo, num, fecha, presupuesto: esFact ? v['Presupuesto'] : '', taller, cliente: cli, matricula: v['Matrícula'], coche: coche ? coche.v['Coche'] : '',
    lineas: d.lineas, totales: tot, ivaPct: iva });
  const carpeta = carpetaDocumentos_(esFact ? 'CARPETA_FACTURAS' : 'CARPETA_PRESUPUESTOS', esFact ? 'Facturas' : 'Presupuestos', fecha.slice(0, 4));
  const nombre = `${num} ${cli.nombre} ${v['Matrícula'] || ''}`.replace(/[^\p{L}\p{N} ._-]/gu, '').replace(/\s+/g, ' ').trim() + '.pdf';
  const viejo = idDeEnlace_(v['Enlace PDF']);
  if (viejo) { try { DriveApp.getFileById(viejo).setTrashed(true); } catch (e) { log_('AVISO', 'generarPdf', num, `No se ha podido mandar a la papelera el PDF anterior: ${e.message}`); } }
  const blob = Utilities.newBlob(html, 'text/html', 'doc.html').getAs('application/pdf').setName(nombre);
  const archivo = carpeta.carpeta.createFile(blob), url = urlPdf_(archivo.getId());
  const avisos = avisosDocumento({ tipo, nif: cli.nif, direccion: cli.direccion, total: tot.total }, taller);
  const cambios = { 'Enlace PDF': url, 'Ver PDF': loc_(`=HYPERLINK("${url}","Ver PDF")`), 'Avisos': avisos.length ? '⚠ ' + avisos.join('; ') : '' };
  if (!esFact && v['Estado'] === 'Borrador') cambios['Estado'] = 'Emitido';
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
  if (p.esFact) {
    if (String(v['Enlace PDF'] || '').trim()) throw new Error(`${numPres} ya es una factura emitida.`);
    const r = generarPdfDocumento_(numPres);  // factura numerada a la que le faltó el PDF (p. ej. un corte a medias)
    protegerDocumento_(numPres);
    return { num: numPres, total: r.totales.total, ruta: r.ruta, url: r.url, aviso: '' };
  }
  if (String(v['Factura'] || '').trim()) throw new Error(`El presupuesto ${numPres} ya se facturó en ${v['Factura']}.`);
  if (!p.lineas.length) throw new Error(`${numPres} no tiene líneas.`);
  const tot = totalesDocumento(p.lineas, iva);
  if (!(tot.total > 0)) throw new Error(`${numPres} suma 0 €: revisa las líneas antes de facturar.`);
  const hoy = hoyISO_(), cli = datosCliente_(v['Cliente']), facts = leerTabla_(HOJA.FACTS);
  const num = siguienteNumeroDoc(cfg_('SERIE_FACTURAS') || 'F', hoy.slice(0, 4), facts.filas.map(f => f.v['Nº']));
  // Una factura no puede tener fecha anterior a la última de su serie (numeración correlativa en el tiempo).
  const ultima = facts.filas.map(f => aISO_(f.v['Fecha'])).sort().pop();
  if (ultima && ultima > hoy) throw new Error(`Hay una factura con fecha ${ultima}, posterior a hoy: revisa la fecha del sistema o de esa factura.`);

  agregarFilas_(facts, [{ 'Nº': num, 'Fecha': aFecha_(hoy), 'Cliente': v['Cliente'], 'Matrícula': v['Matrícula'],
    'Nº trabajo': v['Nº trabajo'], 'Base imponible': tot.base, 'IVA': tot.iva, 'Total': tot.total, 'Presupuesto': numPres,
    'Nombre fiscal': cli.fiscal, 'NIF': cli.nif, 'Dirección': cli.direccion }]);
  escribirLineas_(num, p.lineas);
  actualizarFila_(p.docs, p.fila, { 'Estado': 'Facturado', 'Factura': num });
  log_('INFO', 'emitirFactura', num, `Factura de ${v['Cliente']} desde ${numPres}: ${tot.total} €`);
  SpreadsheetApp.flush();
  const r = generarPdfDocumento_(num);
  protegerDocumento_(num);
  return { num, total: tot.total, ruta: r.ruta, url: r.url, aviso: ponerFacturaEnTrabajo_(v['Nº trabajo'], num, tot.total) };
}

/** Menú: anula la factura seleccionada. */
function anularFactura() {
  ejecutar_('anularFactura', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    const ui = SpreadsheetApp.getUi();
    if (ui.alert('Anular factura', `¿Anular la factura ${num}? Su PDF irá a la papelera y se quitará de Box.`, ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
    const r = conHojaAlDia_(30, () => anularFactura_(num));
    irADocumento_(num);
    toast_(`Factura ${num} anulada.${r.presupuesto ? ` El presupuesto ${r.presupuesto} se puede volver a facturar.` : ''}${r.aviso ? ' ' + r.aviso : ''}`, '🚫 Factura anulada', 10);
  });
}

function anularFactura_(num) {
  const d = leerDocumento_(num), v = d.v;
  if (!d.esFact) throw new Error(`${num} no es una factura: selecciona su fila en «${HOJA.FACTS}».`);
  if (v['Estado'] === ANULADA) throw new Error(`La factura ${num} ya está anulada.`);
  const id = idDeEnlace_(v['Enlace PDF']);
  if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { log_('AVISO', 'anularFactura', num, `No se ha podido mandar el PDF a la papelera: ${e.message}`); } }
  actualizarFila_(d.docs, d.fila, { 'Estado': ANULADA, 'Ver PDF': '' });
  let presupuesto = '';
  const pres = leerTabla_(HOJA.PRES), p = pres.filas.find(x => String(x.v['Nº']).trim() === String(v['Presupuesto']).trim() && String(x.v['Factura']).trim() === num);
  if (p) { actualizarFila_(pres, p.fila, { 'Estado': 'Emitido', 'Factura': '' }); presupuesto = p.v['Nº']; }
  const aviso = quitarFacturaDeTrabajo_(v['Nº trabajo'], num, parseNumber(v['Total']));
  log_('INFO', 'anularFactura', num, `Factura anulada${presupuesto ? `; ${presupuesto} vuelve a estar sin facturar` : ''}`);
  return { presupuesto, aviso };
}

/** Vacía la columna Factura del trabajo si tiene el total de la factura anulada. Devuelve un aviso si no la ha tocado. */
function quitarFacturaDeTrabajo_(trabajo, num, total) {
  if (!String(trabajo || '').trim()) return '';
  const t = leerTabla_(HOJA.TRAB), f = t.filas.find(x => mismoTrabajo_(x.v['Nº trabajo'], trabajo));
  if (!f || f.v['Factura'] === '' || f.v['Factura'] == null) return '';
  if (Math.abs(parseNumber(f.v['Factura']) - total) >= 0.005) {
    log_('AVISO', 'anularFactura', num, `El trabajo ${trabajo} tiene Factura = ${f.v['Factura']}, distinto del total ${total}: no se cambia`);
    return `El trabajo ${trabajo} tiene otro importe en Factura (${f.v['Factura']}): no se ha cambiado.`;
  }
  actualizarFila_(t, f.fila, { 'Factura': '' });
  return '';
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
 * Muestra «Líneas documento» con sólo las líneas de un documento a la vista (las de los demás, en filas ocultas; las
 * vacías de debajo se ven, para poder añadir líneas al final) y selecciona su primera línea. Sin filtro: no se quieren
 * los botones de filtro en las cabeceras.
 * Como con los filtros, lo que un script escribe en una fila oculta puede no guardarse (ver sinFiltro_): si en esta
 * ejecución ya se ha escrito en la pestaña, las filas se ocultan al final (restaurarFiltros_).
 */
function mostrarLineas_(num) {
  const tab = leerTabla_(HOJA.LDOC), sh = tab.sh;
  const filas = Math.max(sh.getMaxRows(), tab.libre + 100);
  if (filas > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), filas - sh.getMaxRows());
  const f = sh.getFilter();
  if (f) f.remove();
  PropertiesService.getScriptProperties().setProperty(PROP_DOC_LINEAS_, num);
  sh.getRange(PANEL_DOC_).setValue(num);
  if (_filtros && _filtros[HOJA.LDOC]) _filtros[HOJA.LDOC].documento = num;
  else ocultarLineasDeOtros_(sh, num);
  const primera = tab.filas.find(x => String(x.v['Nº documento']).trim() === num);
  ajustarAnchosLineas_(sh);
  sh.showSheet();
  sh.activate();
  sh.getRange(primera ? primera.fila : tab.libre, tab.map[primera ? 'Precio cliente unitario' : 'Nº documento']).activate();
}

const PROP_DOC_LINEAS_ = 'DOC_EN_LINEAS';

/** Enseña todas las filas de «Líneas documento» y oculta las líneas que no son del documento num (en bloques seguidos). */
function ocultarLineasDeOtros_(sh, num) {
  const fc = ESQUEMA['Líneas documento'].filaCabecera, ultima = sh.getLastRow();
  sh.showRows(fc + 1, sh.getMaxRows() - fc);
  if (ultima <= fc) return;
  const nums = sh.getRange(fc + 1, 1, ultima - fc, 1).getValues().map(r => String(r[0]).trim());
  for (let i = 0; i < nums.length;) {
    if (!nums[i] || nums[i] === num) { i++; continue; }
    let k = i;
    while (k < nums.length && nums[k] && nums[k] !== num) k++;
    sh.hideRows(fc + 1 + i, k - i);
    i = k;
  }
}

/** «Líneas documento» sólo se ve al editar un documento: se oculta al abrir la hoja y al volver a Presupuestos o Facturas. */
function ocultarLineas_(siempre) {
  const sh = ss_().getSheetByName(HOJA.LDOC);
  if (!sh || sh.isSheetHidden()) return;
  if (siempre || ss_().getActiveSheet().getName() !== HOJA.LDOC) sh.hideSheet();
}

/** Nº del documento abierto en «Líneas documento» (el que se está editando), o ''. */
function documentoAbierto_() { return PropertiesService.getScriptProperties().getProperty(PROP_DOC_LINEAS_) || ''; }

/**
 * Línea escrita a mano en «Líneas documento»: si le falta el Nº documento y hay un presupuesto abierto, se le pone el de
 * ese presupuesto (si no, quedaría suelta). Después, sus fórmulas.
 */
function editarLineasDocumento_(r0, n, c0, nc) {
  const tab = leerTabla_(HOJA.LDOC), num = documentoAbierto_();
  const sueltas = tab.filas.filter(f => f.fila >= r0 && f.fila < r0 + n && !String(f.v['Nº documento']).trim());
  if (num && sueltas.length && leerTabla_(HOJA.PRES).filas.some(f => String(f.v['Nº']).trim() === num)) {
    sueltas.forEach(f => { sinFiltroSiOculta_(tab.sh, f.fila); tab.sh.getRange(f.fila, tab.map['Nº documento']).setValue(num); });
  }
  editarConFormulas_(HOJA.LDOC, r0, n, c0, nc);
}

// ---------------------------------------------------------------- Selección

function seleccion_() {
  try { const sh = ss_().getActiveSheet(), r = sh.getActiveRange(); return { hoja: sh.getName(), fila: r ? r.getRow() : 0 }; }
  catch (e) { return { hoja: '', fila: 0 }; }
}

/** Nº del documento de la fila seleccionada (en Presupuestos, Facturas o «Líneas documento»); si no, lo pregunta. */
function documentoSeleccionado_() {
  const sel = seleccion_();
  const col = { [HOJA.PRES]: 'Nº', [HOJA.FACTS]: 'Nº', [HOJA.LDOC]: 'Nº documento' }[sel.hoja];
  const num = col && sel.fila > filaCab_(sel.hoja) ? String(hoja_(sel.hoja).getRange(`${letras_(sel.hoja)[col]}${sel.fila}`).getValue()).trim() : '';
  if (num) return num;
  // En «Líneas documento» vale cualquier celda (una fila vacía, los totales…): el documento es el abierto.
  const filtrado = sel.hoja === HOJA.LDOC ? documentoAbierto_() : '';
  if (filtrado) return filtrado;
  return preguntar_('Documento', `Selecciona una fila en «${HOJA.PRES}» antes de pulsar el menú, o escribe aquí el nº (P-2026-0001):`);
}

function preguntar_(titulo, texto) {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt(titulo, texto, ui.ButtonSet.OK_CANCEL);
  return r.getSelectedButton() === ui.Button.OK ? String(r.getResponseText()).trim() : '';
}

/** Abre la pestaña del documento (Presupuestos o Facturas) con su fila seleccionada. */
function irADocumento_(num) {
  try {
    [HOJA.PRES, HOJA.FACTS].some(h => {
      const t = leerTabla_(h), f = t.filas.find(x => String(x.v['Nº']).trim() === num);
      if (f) { t.sh.activate(); t.sh.getRange(f.fila, 1).activate(); }
      return !!f;
    });
  } catch (e) { /* sin interfaz (editor o pruebas) */ }
}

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
    log_('AVISO', 'verPdf', num, 'Sin permiso para la vista previa: ejecuta probarAcceso desde el editor de Apps Script y acepta los permisos');
    toast_(`PDF de ${num} guardado: ábrelo con «Ver PDF» de su fila.`, '📄 PDF', 8);
  }
}
