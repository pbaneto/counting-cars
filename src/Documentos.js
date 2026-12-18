/**
 * Presupuestos y facturas propios (sin Holded).
 *  - Clientes: una fila por cliente; su Nombre es el que se escribe en la columna Cliente de Coches.
 *  - Presupuestos y Facturas: una fila por documento. Líneas documento (oculta): las líneas de los dos (Nº documento +
 *    concepto, cantidad…). Cada documento se edita en su propia pestaña (ver «Pestaña de edición»).
 *  - Presupuesto: se crea desde una fila de Trabajos, con las piezas de sus albaranes que no se han devuelto + mano de
 *    obra. Se edita en su pestaña y «Guardar y cerrar presupuesto» (menú) guarda las líneas y el PDF en
 *    Drive/Taller/Presupuestos/<año>. Se puede regenerar tantas veces como haga falta.
 *  - Factura: "Emitir factura" sobre un presupuesto. Nº correlativo sin huecos (F-2026-0001) reservado con bloqueo,
 *    copia las líneas, guarda totales y datos del cliente como VALORES, PDF en Drive/Taller/Facturas/<año>, pone el
 *    total en la columna Factura del trabajo (si está vacía) y protege sus filas (aviso al editarlas).
 *    Una factura emitida no se vuelve a generar ni a numerar: para corregirla, factura rectificativa.
 *  - Anular factura (emitida por error, sin entregar al cliente): la fila se queda con Estado "Anulada" y su nº no se
 *    reutiliza; el PDF va a la papelera (n8n lo quita entonces de Box, si sigue en PENDIENTES) y el presupuesto vuelve
 *    a estar Abierto con las líneas de la factura (si ya no existe, se crea otro con ellas).
 *  - Borrar presupuesto (menú, sin facturar): quita su fila, sus líneas, su pestaña y su PDF, y la columna Factura del
 *    trabajo vuelve a lo último que quede emitido. Si se borra la fila a mano, su pestaña se cierra sola (alCambiar) y
 *    sus líneas se quedan en «Líneas documento» (por si se deshace). Un nº de presupuesto no se vuelve a dar nunca.
 * Nada de esto toca Albaranes, Piezas ni Abonos; de Trabajos sólo la columna Factura, al emitir y al anular.
 */

const TIPO_DOC = { PRES: 'Presupuesto', FACT: 'Factura' };
const ABIERTO = 'Abierto', FACTURADO = 'Facturado';
const ESTADOS_DOC = [ABIERTO, FACTURADO];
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
    const abierto = conHojaAlDia_(20, () => presupuestosAbiertos_(trabajo).pop());
    if (abierto) {
      const ui = SpreadsheetApp.getUi();
      const b = ui.alert('Nuevo presupuesto', `El trabajo ${trabajo} ya tiene el presupuesto ${abierto} sin facturar.\n\nSí: abrir ${abierto}\nNo: crear otro presupuesto`, ui.ButtonSet.YES_NO_CANCEL);
      if (b === ui.Button.YES) { conHojaAlDia_(30, () => { cerrarPestanasHuerfanas_(); abrirPestana_(abierto, sincronizarPresupuesto_(abierto)); }); return; }
      if (b !== ui.Button.NO) return;
    }
    const num = conHojaAlDia_(20, () => { cerrarPestanasHuerfanas_(); const d = crearDocPresupuesto_(trabajo); abrirPestana_(d.v['Nº'], d); return d.v['Nº']; });
    toast_(`${num} creado: estas son sus líneas. Cambia el «Precio cliente unitario» (sin IVA) o añade líneas en las filas vacías de abajo, y al terminar usa Counting Cars → Guardar y cerrar presupuesto (Ctrl+Alt+Shift+4).`,
      '📝 Presupuesto', 15);
  });
}

/** Menú: abre la pestaña de edición del presupuesto (o factura) seleccionado. */
function verLineasDocumento() {
  ejecutar_('verLineasDocumento', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    conHojaAlDia_(30, () => {
      if (cerrarPestanasHuerfanas_().indexOf(num) >= 0) throw new Error(`${num} ya no existe (se ha borrado su fila): su pestaña se ha cerrado.`);
      const sh = pestanaDe_(num);
      if (sh) { sh.activate(); return; }
      abrirPestana_(num, sincronizarPresupuesto_(num));
    });
  });
}

/**
 * Menú «Guardar y cerrar presupuesto» (y atajo): guarda sus líneas, (re)genera el PDF, cierra la pestaña y vuelve a
 * Presupuestos.
 */
function generarPdf() {
  ejecutar_('generarPdf', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_(true);
    if (!num) return;
    const pestana = pestanaDe_(num);
    const r = conHojaAlDia_(30, () => {
      if (cerrarPestanasHuerfanas_().indexOf(num) >= 0) return { borrado: true };
      const d = leerDocumento_(num), nuevas = pestana ? lineasDePestana_(pestana) : null;
      if (editable_(d)) return generarPdfDocumento_(num, d, nuevas);
      return { cerrada: true, cambios: !!nuevas && clavesLineas_(nuevas) !== clavesLineas_(d.lineas), pos: { hoja: d.docs.nombre, fila: d.fila } };
    });
    if (r.borrado) {
      irADocumento_('', { hoja: HOJA.PRES, fila: filaCab_(HOJA.PRES) + 1 });
      avisar_(`${num} ya no existe (se ha borrado su fila en «${HOJA.PRES}»): su pestaña se ha cerrado sin guardar.`, 'Presupuesto borrado');
      return;
    }
    cerrarPestana_(num, pestana);
    irADocumento_(num, r.pos);
    if (r.cerrada) {
      if (r.cambios) avisar_(`${num} ya está facturado: sus líneas no se pueden cambiar y los cambios no se han guardado. Si hay un error en la factura, anúlala (si no ha llegado al cliente) o haz una rectificativa.`, 'Sin guardar');
      return;
    }
    toast_(`PDF de ${num} guardado en ${r.ruta}.${r.aviso ? ' ' + r.aviso : ''}`, '📄 PDF', 8);
    verPdf_(r.url, num);
  });
}

/** Menú: emite la factura del presupuesto seleccionado (con las líneas de su pestaña, si está abierta). */
function emitirFactura() {
  ejecutar_('emitirFactura', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    const pestana = pestanaDe_(num);
    const r = conHojaAlDia_(30, () => emitirFactura_(num, pestana ? lineasDePestana_(pestana) : null));
    cerrarPestana_(num, pestana);
    irADocumento_(r.num, r.pos);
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

/**
 * Como conBloqueo_, pero antes pone la hoja al día con el código (migraciones): estas acciones leen sus columnas por
 * nombre. También lee Config de entrada: estas acciones leen todo antes de escribir (en Sheets, leer después de escribir
 * espera a que se recalcule la hoja entera, y es lo que más tarda).
 */
function conHojaAlDia_(seg, fn) { return conBloqueo_(seg, () => { actualizarHoja_(false); cfg_('IVA'); return fn(); }); }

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

function crearPresupuesto_(trabajo) { return crearDocPresupuesto_(trabajo).v['Nº']; }

/** Crea el presupuesto del trabajo y lo devuelve como leerDocumento_ (sin volver a leerlo). */
function crearDocPresupuesto_(trabajo) {
  const ft = leerTabla_(HOJA.TRAB).filas.find(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo));
  if (!ft) throw new Error(`No existe el trabajo ${trabajo} en Trabajos.`);
  trabajo = String(ft.v['Nº trabajo']).trim();
  const matricula = normPlate(ft.v['Matrícula']);
  if (!matricula) throw new Error(`El trabajo ${trabajo} no tiene matrícula.`);
  const cliente = clienteDeCoche_(matricula);
  if (!cliente) throw new Error(`La matrícula ${matricula} no tiene cliente en la pestaña Coches. Rellénalo allí y vuelve a intentarlo.`);
  sincronizarClientes_();

  const lineas = lineasDeTrabajo_(trabajo);
  const docs = leerTabla_(HOJA.PRES), tabL = leerTabla_(HOJA.LDOC), hoy = hoyISO_();
  const num = siguientePresupuesto_(docs, hoy, tabL);
  prepararEscritura_([docs, tabL]);
  const fila = docs.libre, v = { 'Nº': num, 'Fecha': aFecha_(hoy), 'Cliente': cliente, 'Matrícula': matricula,
    'Nº trabajo': trabajo, 'Estado': ABIERTO, 'IDs incluidos': textoDeIds(lineas.map(l => l.id)) };
  agregarFilas_(docs, [Object.assign({}, v, formulasTotales_(fila), { 'Cliente': undefined })]);  // Cliente: su fórmula (el del coche)
  docs.filas[docs.filas.length - 1].v['Cliente'] = cliente;
  escribirLineas_(num, lineas, tabL);
  log_('INFO', 'crearPresupuesto', num, `Presupuesto de ${cliente} (${matricula}, trabajo ${trabajo}) con ${lineas.length} líneas`);
  return { docs, fila, v, esFact: false, tabL, lineas };
}

const PROP_ULTIMO_PRES_ = 'ULTIMO_PRESUPUESTO';

/**
 * Nº del presupuesto nuevo: nunca uno que ya se haya dado, aunque se haya borrado (su PDF puede seguir por ahí). Cuenta
 * los de Presupuestos, los que sólo quedan en «Líneas documento» (fila borrada a mano: si no, heredaría sus líneas) y el
 * último dado, que se guarda en las propiedades del script.
 */
function siguientePresupuesto_(docs, hoy, tabL) {
  const props = PropertiesService.getScriptProperties();
  const usados = docs.filas.map(f => f.v['Nº']).concat(tabL.filas.map(f => f.v['Nº documento']), [props.getProperty(PROP_ULTIMO_PRES_)]);
  const num = siguienteNumeroDoc(cfg_('SERIE_PRESUPUESTOS') || 'P', hoy.slice(0, 4), usados);
  props.setProperty(PROP_ULTIMO_PRES_, num);
  return num;
}

/** Presupuestos sin facturar del trabajo, en el orden de la hoja. */
function presupuestosAbiertos_(trabajo) {
  return leerTabla_(HOJA.PRES).filas.filter(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo) && f.v['Estado'] !== FACTURADO).map(f => String(f.v['Nº']).trim());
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

function objLinea_(num, l) {
  return { 'Nº documento': num, 'Concepto': l.concepto, 'Cantidad': l.cantidad, 'Mi precio': l.miPrecio == null ? '' : l.miPrecio,
    'Precio cliente unitario': l.precioCliente, 'ID pieza': l.id || '' };
}

/** Añade las líneas de un documento al final de «Líneas documento» (tabL: la tabla ya leída). Devuelve sus filas. */
function escribirLineas_(num, lineas, tabL) { return agregarFilas_(tabL, lineas.map(l => objLinea_(num, l))); }

/**
 * Cambia las líneas guardadas del documento d por nuevas sin leer nada: las primeras se escriben encima de las que ya
 * tenía (con sus fórmulas), las que sobran se añaden al final. Las filas viejas que quedan de más NO se borran aquí
 * (correrían los nº de fila de lo que se escriba después): se devuelven para borrarlas al final con borrarFilas_.
 * Deja en d.lineas las nuevas, con su fila.
 */
function reemplazarLineas_(d, nuevas) {
  const tabL = d.tabL, num = String(d.v['Nº']).trim(), viejas = d.lineas.map(l => l.fila).sort((a, b) => a - b);
  const n = Math.min(viejas.length, nuevas.length), formulas = FORMULAS[HOJA.LDOC] || {}, ancho = anchoTabla_(tabL);
  const fila = (l, r) => {
    const o = objLinea_(num, l), arr = new Array(ancho).fill('');
    for (const h in tabL.map) arr[tabL.map[h] - 1] = o[h] !== undefined ? o[h] : formulas[h] ? loc_(formulas[h](r)) : '';
    return arr;
  };
  sinFiltro_(tabL.sh);
  for (let i = 0; i < n;) {
    let j = i + 1;
    while (j < n && viejas[j] === viejas[j - 1] + 1) j++;
    tabL.sh.getRange(viejas[i], 1, j - i, ancho).setValues(nuevas.slice(i, j).map((l, k) => fila(l, viejas[i] + k)));
    i = j;
  }
  const filas = viejas.slice(0, n).concat(escribirLineas_(num, nuevas.slice(n), tabL));
  d.lineas = nuevas.map((l, i) => Object.assign({}, l, { fila: filas[i] }));
  return viejas.slice(n);
}

/**
 * Pone las líneas de un presupuesto (no facturado) al día con su trabajo: añade las piezas o albaranes que nunca se han
 * puesto en él (ver lineasPorSincronizar) y quita las de piezas que ya no están (devueltas o borradas). Las demás no se
 * tocan (ni sus precios). Lo puesto se apunta en «IDs incluidos» del presupuesto. Devuelve el documento, con sus líneas
 * al día en d.lineas.
 */
function sincronizarPresupuesto_(num) {
  const d = leerDocumento_(num), trabajo = String(d.v['Nº trabajo'] || '').trim();
  if (!editable_(d) || !trabajo) return d;
  const actuales = lineasDeTrabajo_(trabajo), antes = idsDeTexto(d.v['IDs incluidos']);
  const { nuevas, sobran } = lineasPorSincronizar(d.lineas, actuales, antes);
  const ids = textoDeIds(antes.concat(d.lineas.map(l => l.id), actuales.map(l => l.id)));
  prepararEscritura_([d.docs, d.tabL]);
  if (ids !== textoDeIds(antes)) actualizarFila_(d.docs, d.fila, { 'IDs incluidos': ids });
  if (!nuevas.length && !sobran.length) return d;
  // Primero se añade (al final) y luego se borra: borrar antes correría la fila libre ya leída.
  const quitar = new Set(sobran.map(l => l.fila));
  const filas = escribirLineas_(num, nuevas, d.tabL);
  borrarFilas_(d.tabL.sh, [...quitar]);
  d.lineas = d.lineas.filter(l => !quitar.has(l.fila)).concat(nuevas.map((l, i) => Object.assign({}, l, { fila: filas[i] })));
  const que = [nuevas.length && `${nuevas.length} línea(s) nueva(s): ${nuevas.map(l => l.concepto).join(', ')}`, sobran.length && `${sobran.length} quitada(s): ${sobran.map(l => l.concepto).join(', ')}`];
  log_('INFO', 'verLineasDocumento', num, `Líneas al día con el trabajo ${trabajo}: ${que.filter(Boolean).join('; ')}`);
  toast_(que.filter(Boolean).join('. '), `🔄 ${num}`, 8);
  return d;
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
  const esFact = docs.nombre === HOJA.FACTS;
  // El cliente de un presupuesto es el de su coche (la celda es una fórmula: se lee de Coches para no esperar a recalcular).
  if (!esFact) f.v['Cliente'] = clienteDeCoche_(f.v['Matrícula']);
  return { docs, fila: f.fila, v: f.v, esFact, tabL, lineas };
}

function clienteDeCoche_(matricula) {
  const plate = normPlate(matricula), coche = plate ? leerTabla_(HOJA.COCHES).filas.find(f => normPlate(f.v['Matrícula']) === plate) : null;
  return coche ? String(coche.v['Cliente'] || '').trim() : '';
}

function datosTaller_() {
  return { nombre: String(cfg_('TALLER_NOMBRE') || ''), nif: String(cfg_('TALLER_NIF') || ''), direccion: String(cfg_('TALLER_DIRECCION') || ''),
    telefono: String(cfg_('TALLER_TELEFONO') || ''), email: String(cfg_('TALLER_EMAIL') || ''), iban: String(cfg_('TALLER_IBAN') || '') };
}

// ---------------------------------------------------------------- PDF

/**
 * (Re)genera el PDF de un documento. Una factura que ya tiene PDF no se vuelve a generar. Pone su total en la columna
 * Factura del trabajo (ver ponerTotalEnTrabajo_). d: el documento ya leído (leerDocumento_), si se tiene. nuevas: las
 * líneas de su pestaña de edición, que se guardan antes (sólo si han cambiado).
 * Devuelve {url, ruta, nombre, html, totales, aviso, pos}.
 */
function generarPdfDocumento_(num, d, nuevas) {
  d = d || leerDocumento_(num);
  const datos = datosPdf_(d);
  let borrar = [];
  if (nuevas && clavesLineas_(nuevas) !== clavesLineas_(d.lineas)) {
    borrar = reemplazarLineas_(d, nuevas);
    log_('INFO', 'guardarPresupuesto', num, `${nuevas.length} línea(s) guardadas desde su pestaña`);
  }
  const r = pdfDocumento_(num, d, datos);
  borrarFilas_(d.tabL.sh, borrar);
  return r;
}

/**
 * Todo lo que hace falta leer de la hoja para el PDF del documento d, antes de escribir nada (en Sheets, cada lectura
 * después de una escritura espera a que se recalcule la hoja). notas: las de la factura que aún no está escrita.
 */
function datosPdf_(d, notas) {
  const v = d.v, esFact = d.esFact;
  // Factura: los datos del cliente copiados al emitirla. Presupuesto: los de hoy.
  const cli = esFact ? { nombre: v['Cliente'], fiscal: v['Nombre fiscal'] || v['Cliente'], nif: v['NIF'], direccion: v['Dirección'] } : datosCliente_(v['Cliente']);
  const coche = leerTabla_(HOJA.COCHES).filas.find(f => normPlate(f.v['Matrícula']) === normPlate(v['Matrícula']));
  // La factura lleva las Notas de su presupuesto.
  if (notas === undefined) notas = esFact ? notasDePresupuesto_(v['Presupuesto']) : v['Notas'];
  const tabT = leerTabla_(HOJA.TRAB);
  prepararEscritura_([d.docs, d.tabL, tabT]);
  return { iva: cfgNum_('IVA'), taller: datosTaller_(), cli, coche: coche ? coche.v['Coche'] : '', notas, tabT };
}

/** PDF del documento d con sus líneas (d.lineas) y los datos ya leídos (datosPdf_): Drive y escrituras, sin leer la hoja. */
function pdfDocumento_(num, d, datos) {
  const crono = cronometro_('generarPdf');
  const v = d.v, esFact = d.esFact, tipo = esFact ? TIPO_DOC.FACT : TIPO_DOC.PRES, { iva, taller, cli } = datos;
  if (esFact && String(v['Enlace PDF'] || '').trim()) throw new Error(`La factura ${num} ya tiene su PDF. Una factura emitida no se regenera: si hay un error, haz una rectificativa.`);
  if (!d.lineas.length) throw new Error(`${num} no tiene líneas en «${HOJA.LDOC}».`);
  const tot = totalesDocumento(d.lineas, iva), fecha = aISO_(v['Fecha']) || hoyISO_();
  const html = htmlDocumento({ tipo, num, fecha, presupuesto: esFact ? v['Presupuesto'] : '', taller, cliente: cli, matricula: v['Matrícula'], coche: datos.coche,
    lineas: d.lineas, totales: tot, ivaPct: iva, notas: datos.notas });
  const nombre = `${num} ${cli.nombre} ${v['Matrícula'] || ''}`.replace(/[^\p{L}\p{N} ._-]/gu, '').replace(/\s+/g, ' ').trim() + '.pdf';
  const blob = Utilities.newBlob(html, 'text/html', 'doc.html').getAs('application/pdf').setName(nombre);
  crono.paso('convertir a PDF');
  const tipoCarpeta = esFact ? 'Facturas' : 'Presupuestos', ruta = `Taller/${tipoCarpeta}/${fecha.slice(0, 4)}`;
  const id = sobrescribirPdf_(idDeEnlace_(v['Enlace PDF']), nombre, blob, num) ||
    carpetaDocumentos_(esFact ? 'CARPETA_FACTURAS' : 'CARPETA_PRESUPUESTOS', tipoCarpeta, fecha.slice(0, 4)).carpeta.createFile(blob).getId();
  const url = urlPdf_(id);
  crono.paso('guardar en Drive');
  const avisos = avisosDocumento({ tipo, nif: cli.nif, direccion: cli.direccion, total: tot.total }, taller);
  const cambios = { 'Enlace PDF': url, 'Ver PDF': loc_(`=HYPERLINK("${url}","Ver PDF")`), 'Avisos': avisos.length ? '⚠ ' + avisos.join('; ') : '' };
  actualizarFila_(d.docs, d.fila, cambios);
  const aviso = esFact || v['Estado'] !== FACTURADO ? ponerTotalEnTrabajo_(v['Nº trabajo'], num, tot.total, datos.tabT) : '';
  crono.paso('apuntar');
  log_('INFO', 'generarPdf', num, `PDF guardado en ${ruta}/${nombre} (${crono.fin()})`);
  return { url, ruta, nombre, html, totales: tot, aviso, pos: { hoja: d.docs.nombre, fila: d.fila } };
}

/**
 * Regenerar un PDF reemplaza el contenido del que ya había: mismo archivo, mismo enlace (el que tenga el cliente sigue
 * valiendo) y nada a la papelera. Necesita el servicio avanzado Drive (appsscript.json). Devuelve su ID, o '' si no hay
 * PDF anterior que siga en Drive o no se ha podido (entonces se crea uno nuevo y el anterior va a la papelera).
 */
function notasDePresupuesto_(numPres) {
  const f = leerTabla_(HOJA.PRES).filas.find(x => String(x.v['Nº']).trim() === String(numPres || '').trim());
  return f ? f.v['Notas'] : '';
}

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
  // El ID de la carpeta del año se guarda: abrirla por ID es una llamada a Drive, buscarla por nombre son dos.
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

// ---------------------------------------------------------------- Emitir factura

/**
 * Emite la factura de un presupuesto (o la reintenta si una factura quedó sin PDF). nuevas: las líneas de la pestaña del
 * presupuesto, si está abierta (se guardan en él y son las que se facturan). Lee todo antes de escribir nada.
 * Devuelve {num, total, ruta, url, aviso, pos}.
 */
function emitirFactura_(numPres, nuevas) {
  const p = leerDocumento_(numPres), v = p.v, iva = cfgNum_('IVA');
  if (p.esFact) {
    if (String(v['Enlace PDF'] || '').trim()) throw new Error(`${numPres} ya es una factura emitida.`);
    const r = generarPdfDocumento_(numPres, p);  // factura numerada a la que le faltó el PDF (p. ej. un corte a medias)
    protegerDocumento_(p);
    return { num: numPres, total: r.totales.total, ruta: r.ruta, url: r.url, aviso: r.aviso, pos: r.pos };
  }
  const facts = leerTabla_(HOJA.FACTS), ya = String(v['Factura'] || '').trim();
  // Sólo cuenta una factura que sigue en Facturas sin anular: si su fila se ha borrado a mano, se puede volver a emitir.
  if (ya && facts.filas.some(f => String(f.v['Nº']).trim() === ya && f.v['Estado'] !== ANULADA)) {
    throw new Error(`El presupuesto ${numPres} ya se facturó en ${ya}. Si fue una prueba, anúlala (Anular factura) o borra su fila en «${HOJA.FACTS}».`);
  }
  const cambian = !!nuevas && clavesLineas_(nuevas) !== clavesLineas_(p.lineas), lineas = cambian ? nuevas : p.lineas;
  if (!lineas.length) throw new Error(`${numPres} no tiene líneas.`);
  const tot = totalesDocumento(lineas, iva);
  if (!(tot.total > 0)) throw new Error(`${numPres} suma 0 €: revisa las líneas antes de facturar.`);
  const hoy = hoyISO_(), cli = datosCliente_(v['Cliente']);
  const num = siguienteNumeroDoc(cfg_('SERIE_FACTURAS') || 'F', hoy.slice(0, 4), facts.filas.map(f => f.v['Nº']));
  // Líneas que quedaron de una factura con este nº cuya fila se borró a mano: se quitan para que no se sumen a la nueva.
  const huerfanas = p.tabL.filas.filter(x => String(x.v['Nº documento']).trim() === num).map(x => x.fila);
  // Una factura no puede tener fecha anterior a la última de su serie (numeración correlativa en el tiempo).
  const ultima = facts.filas.map(f => aISO_(f.v['Fecha'])).sort().pop();
  if (ultima && ultima > hoy) throw new Error(`Hay una factura con fecha ${ultima}, posterior a hoy: revisa la fecha del sistema o de esa factura.`);
  const fv = { 'Nº': num, 'Fecha': aFecha_(hoy), 'Cliente': v['Cliente'], 'Matrícula': v['Matrícula'],
    'Nº trabajo': v['Nº trabajo'], 'Base imponible': tot.base, 'IVA': tot.iva, 'Total': tot.total, 'Presupuesto': numPres,
    'Nombre fiscal': cli.fiscal, 'NIF': cli.nif, 'Dirección': cli.direccion };
  const f = { docs: facts, fila: facts.libre, v: fv, esFact: true, tabL: p.tabL };
  const datos = datosPdf_(f, v['Notas']);
  prepararEscritura_([p.docs]);

  const borrar = cambian ? reemplazarLineas_(p, nuevas) : [];
  agregarFilas_(facts, [Object.assign({}, fv)]);
  const filas = escribirLineas_(num, lineas, p.tabL);
  f.lineas = lineas.map((l, i) => Object.assign({}, l, { fila: filas[i] }));
  actualizarFila_(p.docs, p.fila, { 'Estado': FACTURADO, 'Factura': num });
  log_('INFO', 'emitirFactura', num, `Factura de ${v['Cliente']} desde ${numPres}: ${tot.total} €`);
  const r = pdfDocumento_(num, f, datos);
  protegerDocumento_(f);
  borrarFilas_(p.tabL.sh, borrar.concat(huerfanas));  // al final: borrar filas corre las de debajo (las protecciones se corren con ellas)
  if (huerfanas.length) log_('INFO', 'emitirFactura', num, `${huerfanas.length} línea(s) de una factura ${num} anterior, ya borrada, quitadas`);
  return { num, total: tot.total, ruta: r.ruta, url: r.url, aviso: r.aviso, pos: r.pos };
}

/** Menú: anula la factura seleccionada y la devuelve a su presupuesto, que queda abierto con las líneas de la factura. */
function anularFactura() {
  ejecutar_('anularFactura', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    const ui = SpreadsheetApp.getUi();
    if (ui.alert('Anular factura', `¿Anular la factura ${num}? Su PDF irá a la papelera y se quitará de Box, y su presupuesto se podrá volver a editar.`, ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
    const abiertas = {};
    ss_().getSheets().forEach(sh => { const n = docDePestana_(sh); if (n) abiertas[n] = sh; });
    const r = conHojaAlDia_(30, () => anularFactura_(num));
    // Las pestañas abiertas de la factura y de su presupuesto eran de sólo lectura: se cierran sin guardar.
    [num, r.presupuesto].forEach(n => { if (abiertas[n]) cerrarPestana_(n, abiertas[n]); });
    irADocumento_(r.presupuesto, r.pos);
    toast_(`Factura ${num} anulada. ${r.nuevo ? 'Su presupuesto ya no existía: se ha creado' : 'Vuelve a estar abierto'} el presupuesto ${r.presupuesto}, con las líneas de la factura.${r.aviso ? ' ' + r.aviso : ''}`, '🚫 Factura anulada', 10);
  });
}

/**
 * La factura queda Anulada (fila, nº y líneas se quedan) y su presupuesto vuelve a Abierto con una copia de las líneas
 * de la factura, que son su último estado. Si el presupuesto ya no existe, se crea uno con ellas. Devuelve {presupuesto, nuevo, aviso}.
 */
function anularFactura_(num) {
  const d = leerDocumento_(num), v = d.v;
  if (!d.esFact) throw new Error(`${num} no es una factura: selecciona su fila en «${HOJA.FACTS}».`);
  if (v['Estado'] === ANULADA) throw new Error(`La factura ${num} ya está anulada.`);
  // Todo lo que se lee, antes de escribir nada.
  const lineas = d.lineas.map(l => ({ concepto: l.concepto, cantidad: l.cantidad, miPrecio: l.miPrecio, precioCliente: l.precioCliente, id: l.id }));
  const pres = leerTabla_(HOJA.PRES), p = pres.filas.find(x => String(x.v['Nº']).trim() === String(v['Presupuesto']).trim());
  const tabT = leerTabla_(HOJA.TRAB), total = totalesDocumento(lineas, cfgNum_('IVA')).total;
  prepararEscritura_([d.docs, pres, d.tabL, tabT]);
  const id = idDeEnlace_(v['Enlace PDF']);
  if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { log_('AVISO', 'anularFactura', num, `No se ha podido mandar el PDF a la papelera: ${e.message}`); } }
  actualizarFila_(d.docs, d.fila, { 'Estado': ANULADA, 'Ver PDF': '' });

  let presupuesto, nuevo = !p;
  if (p) {
    presupuesto = String(p.v['Nº']).trim();
    const viejas = d.tabL.filas.filter(x => String(x.v['Nº documento']).trim() === presupuesto).map(x => ({ fila: x.fila }));
    const borrar = reemplazarLineas_({ tabL: d.tabL, v: p.v, lineas: viejas }, lineas);
    actualizarFila_(pres, p.fila, { 'Estado': ABIERTO, 'Factura': '', 'IDs incluidos': textoDeIds(idsDeTexto(p.v['IDs incluidos']).concat(lineas.map(l => l.id))) });
    borrarFilas_(d.tabL.sh, borrar);
  } else {
    const hoy = hoyISO_();
    presupuesto = siguientePresupuesto_(pres, hoy, d.tabL);
    agregarFilas_(pres, [Object.assign({ 'Nº': presupuesto, 'Fecha': aFecha_(hoy), 'Matrícula': v['Matrícula'],
      'Nº trabajo': v['Nº trabajo'], 'Estado': ABIERTO, 'IDs incluidos': textoDeIds(lineas.map(l => l.id)) }, formulasTotales_(pres.libre))]);
    escribirLineas_(presupuesto, lineas, d.tabL);
  }
  const aviso = ponerTotalEnTrabajo_(v['Nº trabajo'], num, total, tabT);
  log_('INFO', 'anularFactura', num, `Factura anulada; ${presupuesto} ${nuevo ? 'creado' : 'vuelve a estar abierto'} con sus ${lineas.length} líneas`);
  return { presupuesto, nuevo, aviso, pos: { hoja: HOJA.PRES, fila: p ? p.fila : pres.filas[pres.filas.length - 1].fila } };
}

// ---------------------------------------------------------------- Borrar presupuesto

/** Menú: borra el presupuesto seleccionado (sin facturar) con todo lo suyo. */
function borrarPresupuesto() {
  ejecutar_('borrarPresupuesto', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const num = documentoSeleccionado_();
    if (!num) return;
    const ui = SpreadsheetApp.getUi();
    if (ui.alert('Borrar presupuesto', `¿Borrar el presupuesto ${num}? Se quitan su fila, sus líneas y su pestaña, y su PDF va a la papelera. Su nº no se vuelve a usar.`, ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
    const pestana = pestanaDe_(num);
    const r = conHojaAlDia_(30, () => borrarPresupuesto_(num));
    cerrarPestana_(num, pestana);
    irADocumento_('', { hoja: HOJA.PRES, fila: Math.max(r.fila - 1, filaCab_(HOJA.PRES) + 1) });
    toast_(`Presupuesto ${num} borrado.${r.aviso ? ' ' + r.aviso : ''}`, '🗑 Presupuesto', 8);
  });
}

/**
 * Borra un presupuesto sin facturar: su fila, sus líneas y su PDF. Si la columna Factura de su trabajo tenía su total,
 * pasa a lo último que quede emitido de ese trabajo (factura no anulada o, si no hay, presupuesto con PDF), o se vacía.
 * Lee todo antes de escribir. Devuelve {fila (la que tenía), aviso}.
 */
function borrarPresupuesto_(num) {
  const d = leerDocumento_(num), v = d.v;
  if (d.esFact) throw new Error(`${num} es una factura: una factura no se borra. Si no ha llegado al cliente, anúlala.`);
  if (!editable_(d)) throw new Error(`${num} ya está facturado${v['Factura'] ? ' en ' + v['Factura'] : ''}: para borrarlo, anula antes la factura.`);
  const trabajo = String(v['Nº trabajo'] || '').trim(), tabT = leerTabla_(HOJA.TRAB), facts = leerTabla_(HOJA.FACTS);
  const ft = trabajo ? tabT.filas.find(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo)) : null;
  const total = totalesDocumento(d.lineas, cfgNum_('IVA')).total, conPdf = !!String(v['Enlace PDF'] || '').trim();
  let factura = null;
  if (ft && conPdf && ft.v['Factura'] === total) {
    const deTrabajo = (t, ok) => t.filas.filter(f => f.fila !== (t === d.docs ? d.fila : -1) && mismoTrabajo_(f.v['Nº trabajo'], trabajo) && ok(f.v));
    const ultimo = deTrabajo(facts, x => x['Estado'] !== ANULADA && String(x['Enlace PDF'] || '').trim()).pop() ||
      deTrabajo(d.docs, x => String(x['Enlace PDF'] || '').trim()).pop();
    factura = ultimo ? ultimo.v['Total'] : '';
  }
  prepararEscritura_([d.docs, d.tabL, tabT]);
  const id = idDeEnlace_(v['Enlace PDF']);
  if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { log_('AVISO', 'borrarPresupuesto', num, `No se ha podido mandar el PDF a la papelera: ${e.message}`); } }
  if (factura !== null) ponerTotalEnTrabajo_(trabajo, num, factura, tabT);
  borrarFilas_(d.tabL.sh, d.lineas.map(l => l.fila));
  borrarFilas_(d.docs.sh, [d.fila]);
  log_('INFO', 'borrarPresupuesto', num, `Presupuesto borrado (trabajo ${trabajo || '—'}, ${d.lineas.length} líneas${id ? ', PDF a la papelera' : ''})`);
  return { fila: d.fila, aviso: trabajo && !ft ? `El trabajo ${trabajo} ya no existía.` : '' };
}

/**
 * Cierra las pestañas de edición de documentos que ya no existen (su fila se ha borrado a mano). Sus líneas se quedan en
 * «Líneas documento»: si se deshace el borrado, el presupuesto vuelve entero. Devuelve los nº de las que ha cerrado.
 */
function cerrarPestanasHuerfanas_() {
  const abiertas = ss_().getSheets().map(sh => ({ sh, num: docDePestana_(sh) })).filter(x => x.num);
  if (!abiertas.length) return [];
  const existen = new Set([HOJA.PRES, HOJA.FACTS].flatMap(h => leerTabla_(h).filas.map(f => String(f.v['Nº']).trim())));
  const huerfanas = abiertas.filter(x => !existen.has(x.num));
  huerfanas.forEach(x => {
    cerrarPestana_(x.num, x.sh);
    log_('INFO', 'cerrarPestanasHuerfanas', x.num, `Pestaña «${x.sh.getName()}» cerrada: el documento ya no existe`);
  });
  return huerfanas.map(x => x.num);
}

/**
 * Presupuestos Facturados cuya factura ya no está en Facturas (su fila se ha borrado a mano): vuelven a Abierto, sin
 * factura. Devuelve sus nº.
 */
function reabrirPresupuestosSinFactura_() {
  const pres = leerTabla_(HOJA.PRES), existen = new Set(leerTabla_(HOJA.FACTS).filas.map(f => String(f.v['Nº']).trim()));
  const sueltos = pres.filas.filter(f => String(f.v['Factura'] || '').trim() && !existen.has(String(f.v['Factura']).trim()));
  sueltos.forEach(f => {
    log_('INFO', 'reabrirPresupuestos', f.v['Nº'], `Su factura ${f.v['Factura']} ya no está en ${HOJA.FACTS}: vuelve a Abierto`);
    actualizarFila_(pres, f.fila, { 'Estado': ABIERTO, 'Factura': '' });
  });
  return sueltos.map(f => String(f.v['Nº']).trim());
}

// ---------------------------------------------------------------- Trabajos que cambian de nº o se borran

function documentosDeTrabajo_(trabajo) {
  return [HOJA.PRES, HOJA.FACTS].reduce((n, h) => n + leerTabla_(h).filas.filter(f => mismoTrabajo_(f.v['Nº trabajo'], trabajo)).length, 0);
}

/**
 * Un trabajo ha cambiado de nº o de matrícula, o se ha borrado y sus albaranes han pasado a otro: sus presupuestos y
 * facturas pasan a numNuevo. Los presupuestos sin facturar cambian también de matrícula (su cliente lo pone la fórmula);
 * de una factura emitida sólo cambia el nº de trabajo (su PDF y sus datos no se tocan).
 */
function moverDocumentosDeTrabajo_(numViejo, numNuevo, plate) {
  if (!String(numViejo || '').trim() || !String(numNuevo || '').trim()) return;
  [HOJA.PRES, HOJA.FACTS].forEach(h => {
    const t = leerTabla_(h);
    t.filas.filter(f => mismoTrabajo_(f.v['Nº trabajo'], numViejo)).forEach(f => {
      const cambios = { 'Nº trabajo': numNuevo };
      if (h === HOJA.PRES && f.v['Estado'] !== FACTURADO && plate) cambios['Matrícula'] = plate;
      if (Object.keys(cambios).every(k => String(f.v[k]) === String(cambios[k]))) return;
      actualizarFila_(t, f.fila, cambios);
      log_('INFO', 'moverDocumentos', f.v['Nº'], `Del trabajo ${numViejo} al ${numNuevo}${cambios['Matrícula'] ? ` (${plate})` : ''}`);
    });
  });
}

/**
 * Columna Factura del trabajo = el total de lo último que se ha emitido para él (PDF de un presupuesto o factura). Se
 * pisa siempre. t: Trabajos ya leída, si se tiene. Devuelve un aviso si el trabajo ya no existe.
 */
function ponerTotalEnTrabajo_(trabajo, num, total, t) {
  if (!String(trabajo || '').trim()) return '';
  t = t || leerTabla_(HOJA.TRAB);
  const f = t.filas.find(x => mismoTrabajo_(x.v['Nº trabajo'], trabajo));
  if (!f) return `El trabajo ${trabajo} ya no existe: su columna Factura no se ha cambiado.`;
  if (f.v['Factura'] === total) return '';
  actualizarFila_(t, f.fila, { 'Factura': total });
  log_('INFO', 'ponerTotalEnTrabajo', num, `Factura del trabajo ${trabajo}: ${f.v['Factura'] === '' ? '—' : f.v['Factura']} → ${total === '' ? '—' : total}`);
  return '';
}

/**
 * Protección con aviso de la fila de la factura y sus líneas: Sheets avisa antes de dejar cambiarlas. Una protección por
 * bloque de líneas seguidas (cada una cuesta su llamada). d: el documento leído.
 */
function protegerDocumento_(d) {
  const desc = `Factura emitida ${String(d.v['Nº']).trim()}`;
  d.docs.sh.getRange(d.fila, 1, 1, anchoTabla_(d.docs)).protect().setDescription(desc).setWarningOnly(true);
  bloquesSeguidos_(d.lineas.map(l => l.fila)).forEach(([fila, n]) => d.tabL.sh.getRange(fila, 1, n, anchoTabla_(d.tabL)).protect().setDescription(desc).setWarningOnly(true));
}

/** [[primera fila, nº de filas]] de filas seguidas, de abajo arriba (para borrar sin mover las que quedan). */
function bloquesSeguidos_(filas) {
  const out = [];
  filas.slice().sort((a, b) => b - a).forEach(f => {
    const u = out[out.length - 1];
    if (u && u[0] === f + 1) { u[0] = f; u[1]++; } else out.push([f, 1]);
  });
  return out;
}

// ---------------------------------------------------------------- Pestaña de edición de un documento

/*
 * Cada documento abierto se edita en su propia pestaña («Presupuesto <matrícula>», justo detrás de Presupuestos), con
 * una COPIA de sus líneas: se pueden tener varios abiertos a la vez. «Líneas documento» (oculta) sigue guardando las
 * líneas de todos; la copia se guarda allí con «Guardar y cerrar presupuesto» del menú (que también rehace el PDF) o al
 * emitir la factura.
 * Las columnas calculadas son ARRAYFORMULA en la cabecera: una línea escrita, pegada o borrada a mano no necesita script.
 */
const COLS_PEST_ = ['Concepto', 'Cantidad', 'Precio cliente unitario', 'Precio cliente', 'Precio cliente + IVA', 'Mi precio', 'Mi precio + IVA', 'ID pieza'];
const FC_PEST_ = 3;
const CELDA_NUM_PEST_ = 'D2';
const ANCHOS_PEST_ = { 'Concepto': 340, 'Cantidad': 90, 'Precio cliente unitario': 210, 'Precio cliente': 140, 'Precio cliente + IVA': 185,
  'Mi precio': 110, 'Mi precio + IVA': 145 };

/** Nº del documento que se edita en la pestaña sh, o '' si no es una pestaña de edición. */
function docDePestana_(sh) {
  if (!/^(Presupuesto|Factura) /.test(sh.getName())) return '';
  if (String(sh.getRange(FC_PEST_, 1).getValue()).trim() !== COLS_PEST_[0]) return '';
  return String(sh.getRange(CELDA_NUM_PEST_).getValue()).trim();
}

function pestanaDe_(num) { return ss_().getSheets().find(sh => docDePestana_(sh) === num) || null; }

/** Abre la pestaña de edición del documento (la crea con sus líneas si no estaba abierta). d: el documento ya leído, si se tiene. */
function abrirPestana_(num, d) {
  d = d || leerDocumento_(num);
  let sh = pestanaDe_(num);
  if (!sh) {
    const base = hoja_(d.docs.nombre), tipo = d.esFact ? TIPO_DOC.FACT : TIPO_DOC.PRES;
    const mat = normPlate(d.v['Matrícula']) || num;
    const nombre = ss_().getSheetByName(`${tipo} ${mat}`) ? `${tipo} ${mat} (${num})` : `${tipo} ${mat}`;
    sh = ss_().insertSheet(nombre, base.getIndex());
    montarPestana_(sh, num, d.lineas);
  }
  sh.activate();
  sh.getRange(FC_PEST_ + 1, COLS_PEST_.indexOf('Precio cliente unitario') + 1).activate();
  if (!editable_(d)) toast_(`${num} ya está facturado: es sólo para consultar, los cambios no se guardan.`, '🔒 Sólo lectura', 10);
  return sh;
}

/** Las líneas de una factura, o de un presupuesto ya facturado, no se cambian. */
function editable_(d) { return !d.esFact && d.v['Estado'] !== FACTURADO; }

function clavesLineas_(lineas) {
  const t = v => String(v == null ? '' : v).trim();
  return JSON.stringify(lineas.map(l => [t(l.concepto), t(l.cantidad), t(l.precioCliente), t(l.miPrecio), t(l.id)]));
}

function montarPestana_(sh, num, lineas) {
  const l = {};
  COLS_PEST_.forEach((h, i) => { l[h] = String.fromCharCode(65 + i); });
  const fc = FC_PEST_, r = fc + 1, cab = colorCab_(HOJA.PRES), n = COLS_PEST_.length;
  // Anchos fijos y antes que el contenido: ajustarlos a lo escrito (autoResize) los cambiaba uno a uno a la vista.
  COLS_PEST_.forEach((h, i) => { if (ANCHOS_PEST_[h]) sh.setColumnWidth(i + 1, ANCHOS_PEST_[h]); });
  // IF(ROW()=cabecera): la fórmula vive en la cabecera, así borrar la primera línea no la borra.
  const arr = (h, f) => `=ARRAYFORMULA(IF(ROW(${l['Cantidad']}${fc}:${l['Cantidad']})=${fc},"${h}",${f}))`;
  const C = `${l['Cantidad']}${fc}:${l['Cantidad']}`, U = `${l['Precio cliente unitario']}${fc}:${l['Precio cliente unitario']}`, M = `${l['Mi precio']}${fc}:${l['Mi precio']}`;
  const cabecera = COLS_PEST_.map(h => ({
    'Precio cliente': arr(h, `IF((${C}="")+(${U}=""),"",IFERROR(ROUND(${C}*${U},2),""))`),
    'Precio cliente + IVA': arr(h, `IF((${C}="")+(${U}=""),"",IFERROR(ROUND(${C}*${U}*(1+IVA),2),""))`),
    'Mi precio + IVA': arr(h, `IF(${M}="","",IFERROR(ROUND(${M}*(1+IVA),2),""))`),
  }[h] || h));
  const suma = h => `=ROUND(SUM(${l[h]}${r}:${l[h]}),2)`;
  sh.getRange(1, 1, 2, 4).setValues([['Total sin IVA', 'IVA', 'Total con IVA', 'Nº documento'],
    [loc_(suma('Precio cliente')), loc_('=C2-A2'), loc_(suma('Precio cliente + IVA')), num]]);
  sh.getRange(1, 1, 1, 4).setBackground(cab).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(2, 1, 1, 4).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(11);
  sh.getRange(2, 1, 1, 3).setNumberFormat(FMT.euro);
  sh.getRange(CELDA_NUM_PEST_).setNumberFormat(FMT.texto);
  sh.getRange(fc, 1, 1, n).setValues([cabecera.map(x => (x.charAt(0) === '=' ? loc_(x) : x))])
    .setBackground(cab).setFontColor('#ffffff').setFontWeight('bold').setWrap(false);
  if (lineas.length) sh.getRange(r, 1, lineas.length, n).setValues(lineas.map(x => COLS_PEST_.map(h => ({
    'Concepto': x.concepto, 'Cantidad': x.cantidad, 'Precio cliente unitario': x.precioCliente, 'Mi precio': x.miPrecio, 'ID pieza': x.id }[h])).map(v => (v == null ? '' : v))));
  const filas = Math.max(lineas.length + 50, 100);
  // Columnas seguidas: de «Precio cliente unitario» a «Mi precio + IVA» en euros; las calculadas y Mi precio, en gris.
  const c = h => COLS_PEST_.indexOf(h) + 1;
  sh.getRange(r, c('Precio cliente unitario'), filas, c('Mi precio + IVA') - c('Precio cliente unitario') + 1).setNumberFormat(FMT.euro);
  sh.getRange(r, c('Precio cliente'), filas, c('Mi precio + IVA') - c('Precio cliente') + 1).setBackground(COLORES.gris);
  sh.hideColumns(COLS_PEST_.indexOf('ID pieza') + 1, 1);
  sh.setFrozenRows(fc);
  sh.setTabColor(grupo_(HOJA.PRES).pestana);
}

/** Líneas escritas en la pestaña (las filas con concepto, cantidad o precio). */
function lineasDePestana_(sh) {
  const n = sh.getLastRow() - FC_PEST_;
  if (n <= 0) return [];
  const i = h => COLS_PEST_.indexOf(h), vacia = v => v === '' || v == null;
  return sh.getRange(FC_PEST_ + 1, 1, n, COLS_PEST_.length).getValues()
    .filter(x => !vacia(x[i('Concepto')]) || !vacia(x[i('Cantidad')]) || !vacia(x[i('Precio cliente unitario')]))
    .map(x => ({ concepto: x[i('Concepto')], cantidad: x[i('Cantidad')], precioCliente: x[i('Precio cliente unitario')], miPrecio: x[i('Mi precio')], id: x[i('ID pieza')] }));
}

/**
 * Cierra la pestaña de edición. pestana: la que se encontró al empezar la acción (luego el diseño puede haber reiniciado
 * _ss y abierto la hoja por ID, y esa copia no ve igual las pestañas de la abierta en pantalla). Se borra en la hoja
 * activa, después de un flush, y se comprueba: si sigue ahí queda apuntado en Registro.
 */
function cerrarPestana_(num, pestana) {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || ss_();
  const sh = (pestana && ss.getSheetByName(pestana.getName())) || ss.getSheets().find(x => docDePestana_(x) === num);
  if (!sh) return;
  const nombre = sh.getName();
  SpreadsheetApp.flush();
  ss.deleteSheet(sh);
  SpreadsheetApp.flush();
  if (ss.getSheetByName(nombre)) log_('AVISO', 'cerrarPestana', num, `La pestaña «${nombre}» no se ha podido cerrar`);
}

/** Nombres de las pestañas de edición que siguen abiertas (sin guardar). */
function pestanasAbiertas_() { return ss_().getSheets().filter(sh => docDePestana_(sh)).map(sh => sh.getName()); }

/** «Líneas documento» es sólo el almacén de las líneas: siempre oculta. */
function ocultarLineas_() {
  const sh = ss_().getSheetByName(HOJA.LDOC);
  if (sh && !sh.isSheetHidden()) sh.hideSheet();
}

// ---------------------------------------------------------------- Selección

function seleccion_() {
  try { const sh = ss_().getActiveSheet(), r = sh.getActiveRange(); return { hoja: sh.getName(), fila: r ? r.getRow() : 0 }; }
  catch (e) { return { hoja: '', fila: 0 }; }
}

/**
 * Nº del documento de la pestaña de edición abierta o de la fila seleccionada en Presupuestos o Facturas; con
 * unicaAbierta, si no, el de la única pestaña de edición abierta. Si no, lo pregunta.
 */
function documentoSeleccionado_(unicaAbierta) {
  const sel = seleccion_();
  const enPestana = sel.hoja ? docDePestana_(hoja_(sel.hoja)) : '';
  if (enPestana) return enPestana;
  const col = { [HOJA.PRES]: 'Nº', [HOJA.FACTS]: 'Nº' }[sel.hoja];
  const num = col && sel.fila > filaCab_(sel.hoja) ? String(hoja_(sel.hoja).getRange(`${letras_(sel.hoja)[col]}${sel.fila}`).getValue()).trim() : '';
  if (num) return num;
  if (unicaAbierta) { const ab = ss_().getSheets().map(docDePestana_).filter(Boolean); if (ab.length === 1) return ab[0]; }
  return preguntar_('Documento', `Selecciona una fila en «${HOJA.PRES}» antes de pulsar el menú, o escribe aquí el nº (P-2026-0001):`);
}

function preguntar_(titulo, texto) {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt(titulo, texto, ui.ButtonSet.OK_CANCEL);
  return r.getSelectedButton() === ui.Button.OK ? String(r.getResponseText()).trim() : '';
}

/** Abre la pestaña del documento (Presupuestos o Facturas) con su fila seleccionada. pos: {hoja, fila}, si se sabe. */
function irADocumento_(num, pos) {
  try {
    // En la hoja abierta en pantalla: activar en la abierta por ID (ss_) no se ve.
    const ss = SpreadsheetApp.getActiveSpreadsheet() || ss_();
    if (!pos) [HOJA.PRES, HOJA.FACTS].some(h => {
      const f = leerTabla_(h).filas.find(x => String(x.v['Nº']).trim() === num);
      if (f) pos = { hoja: h, fila: f.fila };
      return !!f;
    });
    if (!pos) return;
    const sh = ss.getSheetByName(pos.hoja);
    sh.activate();
    sh.getRange(pos.fila, 1).activate();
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
