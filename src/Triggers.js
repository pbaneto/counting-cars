/** Menú y edición manual. `alEditar` es un trigger INSTALABLE (lo crea setup) porque necesita Drive y bloqueos. */

function alAbrir() {
  SpreadsheetApp.getUi().createMenu('Counting Cars')
    .addItem('Procesar albaranes', 'procesarAlbaranes')
    .addItem('Procesar facturas RM', 'procesarFacturasRM')
    .addSeparator()
    .addItem('Nuevo presupuesto   (Ctrl+Alt+Shift+2)', 'nuevoPresupuesto')
    .addItem('Editar líneas del presupuesto   (Ctrl+Alt+Shift+3)', 'verLineasDocumento')
    .addItem('Guardar y cerrar presupuesto   (Ctrl+Alt+Shift+4)', 'generarPdf')
    .addItem('Emitir factura', 'emitirFactura')
    .addItem('Anular factura', 'anularFactura')
    .addItem('Borrar presupuesto', 'borrarPresupuesto')
    .addToUi();
  // Si se ha subido una versión nueva del código, la hoja se pone al día al abrirla (si nadie más está trabajando).
  ejecutar_('alAbrir', () => {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(1000)) return;
    try {
      if (actualizarHoja_(false)) toast_(`Hoja actualizada a la versión ${VERSION}.`);
      ocultarLineas_();
      const abiertas = pestanasAbiertas_();
      if (abiertas.length) toast_(`Sin guardar: ${abiertas.join(', ')}. Al terminar, Counting Cars → Guardar y cerrar presupuesto en cada una.`, '📝 Presupuestos abiertos', 10);
    } finally { lock.releaseLock(); }
  }, true);
}

/**
 * Atajo Ctrl+Alt+Shift+1 (macro de appsscript.json): primera fila libre de la pestaña abierta. En las de datos, la de
 * la tabla (en Matrícula si la tiene); en la de edición de un presupuesto, en Concepto; en cualquier otra, la fila
 * siguiente a la última con algo escrito, en la columna seleccionada.
 */
function irAFilaLibre() {
  ejecutar_('irAFilaLibre', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();  // la abierta en pantalla: activar celdas de una abierta por ID no se ve
    const sh = _ss.getActiveSheet(), esq = ESQUEMA[sh.getName()];
    if (esq && esq.entradas) {
      const t = leerTabla_(sh.getName()), col = ['Matrícula'].concat(esq.cabeceras).find(h => esq.entradas.indexOf(h) >= 0 && t.map[h]);
      t.sh.getRange(t.libre, t.map[col]).activate();
      return;
    }
    const vals = sh.getDataRange().getValues();
    let ultima = vals.length;
    while (ultima > 0 && vals[ultima - 1].every(v => v === '' || v == null)) ultima--;
    const r = sh.getActiveRange(), col = docDePestana_(sh) ? 1 : (r ? r.getColumn() : 1);
    sh.getRange(ultima + 1, col).activate();
  });
}

function alEditar(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet(), nombre = sh.getName();
  if ([HOJA.ALB, HOJA.TRAB, HOJA.PIEZAS, HOJA.COCHES, HOJA.ABONOS, HOJA.LINEAS, HOJA.CLIENTES, HOJA.LDOC, HOJA.PRES].indexOf(nombre) < 0) return;
  ejecutar_('alEditar', () => {
    if (e.source) _ss = e.source;  // la hoja ya viene abierta en el evento: evita abrirla otra vez por ID
    const crono = cronometro_(`alEditar (${nombre})`);
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) { toast_('Counting Cars está ocupado con otro proceso. Repite la edición en un momento.', '⚠'); return; }
    crono.paso('esperar bloqueo');
    try {
      // Código nuevo y hoja sin actualizar (nadie la ha abierto desde clasp push): primero se pone al día. Después, la
      // celda editada puede estar en otra columna: no se procesa la edición, sino las piezas que hayan quedado a medias.
      if (actualizarHoja_(false)) {
        if (nombre === HOJA.PIEZAS) procesarPiezasPendientes_();
        toast_(`Hoja actualizada a la versión ${VERSION}. Si lo que acabas de escribir no se ha completado, vuelve a escribirlo.`, 'Counting Cars', 8);
        return;
      }
      const r0 = e.range.getRow(), n = Math.min(e.range.getNumRows(), 300), c0 = e.range.getColumn(), nc = e.range.getNumColumns();
      if (nombre === HOJA.ALB) editarAlbaranes_(r0, n, c0, nc);
      else if (nombre === HOJA.TRAB) editarTrabajos_(r0, n, c0, nc);
      else if (nombre === HOJA.PIEZAS) editarPiezas_(r0, n, c0, nc);
      else if (nombre === HOJA.ABONOS) editarAbonos_(r0, n, c0);
      else if (nombre === HOJA.LINEAS) editarLineas_(r0, n, c0, nc);
      else if (nombre === HOJA.PRES) editarPresupuestos_(r0, n, c0, nc);
      else if (nombre === HOJA.CLIENTES || nombre === HOJA.LDOC) editarConFormulas_(nombre, r0, n, c0, nc);
      else editarCoches_(r0, n);
      crono.paso(`editar ${nombre}`);
      crono.fin();
    } finally { lock.releaseLock(); }
  }, true);
}

/**
 * Trigger INSTALABLE onChange: insertar o borrar filas no dispara onEdit. En Abonos, el resumen de la derecha (que
 * comparte filas con la tabla) se vuelve a montar si se ha movido y la tabla se rehace. Borrar filas de Piezas o de
 * Líneas RM también cambia Abonos. Los cambios hechos por el propio script no disparan este trigger.
 */
function alCambiar(e) {
  if (!e || ['REMOVE_ROW', 'INSERT_ROW'].indexOf(e.changeType) < 0) return;
  const activa = e.source && e.source.getActiveSheet(), nombre = activa && activa.getName();
  if (nombre === HOJA.ABONOS) {
    ejecutar_('alCambiar', () => {
      if (e.source) _ss = e.source;
      conBloqueo_(20, () => revisarAbonosTrasCambioDeFilas_());
    }, true);
  } else if (ESQUEMA[nombre]) {
    // Filas insertadas o borradas encima de la cabecera: leer la tabla la devuelve a su sitio (ver filaCabecera_).
    ejecutar_('alCambiar', () => {
      if (e.source) _ss = e.source;
      conBloqueo_(20, () => {
        const tab = leerTabla_(nombre);
        if (e.changeType === 'REMOVE_ROW' && (nombre === HOJA.PRES || nombre === HOJA.FACTS)) {
          const cerradas = cerrarPestanasHuerfanas_();
          if (cerradas.length) toast_(`Pestaña de ${cerradas.join(', ')} cerrada: su fila se ha borrado.`, '🗑 Presupuesto borrado', 8);
        }
        if (e.changeType === 'REMOVE_ROW' && nombre === HOJA.FACTS) {
          const reabiertos = reabrirPresupuestosSinFactura_();
          if (reabiertos.length) toast_(`${reabiertos.join(', ')} vuelve a estar Abierto: su factura se ha borrado. Ya se puede volver a emitir.`, '🗑 Factura borrada', 10);
        }
        if (e.changeType === 'REMOVE_ROW' && (nombre === HOJA.PIEZAS || nombre === HOJA.LINEAS)) actualizarInformeAbonos_(nombre === HOJA.PIEZAS ? tab : null);
      });
    }, true);
  }
}

function tocada_(tab, h, c0, nc) { const c = tab.map[h]; return c >= c0 && c < c0 + nc; }

/**
 * Columnas automáticas (grises): si alguien escribe encima, asegurarFila_ vuelve a poner la fórmula; aquí sólo se avisa.
 * (Antes eran protecciones con aviso, pero Sheets lo sacaba también al cambiar anchos, ordenar, etc.)
 */
function avisarColumnaAutomatica_(tab, puestas, c0, nc) {
  const pisadas = puestas.filter(h => tocada_(tab, h, c0, nc));
  if (pisadas.length) toast_(`"${pisadas.join('", "')}" se rellena sola: se ha vuelto a poner su fórmula.`, 'Columna automática', 6);
}

function editarAlbaranes_(r0, n, c0, nc) {
  const tab = leerTabla_(HOJA.ALB), hoy = hoyISO_(), ancho = anchoTabla_(tab);
  // La matrícula y el proveedor de un albarán salen en Abonos (las piezas de "Otros" no se reclaman a RM).
  const tocaAbonos = ['Nº albarán', 'Matrícula', 'Proveedor'].some(h => tocada_(tab, h, c0, nc));
  let trab = null, cochesTab = null;
  // Se carga una sola vez por lote de filas editadas, y sólo si hace falta (alguna fila con matrícula).
  const tabCoches_ = () => cochesTab || (cochesTab = leerTabla_(HOJA.COCHES));
  const coches_ = () => tabCoches_().filas.map(f => ({ plate: normPlate(f.v['Matrícula']), cliente: f.v['Cliente'], coche: f.v['Coche'] }));
  for (let r = Math.max(r0, 2); r < r0 + n; r++) {
    const vals = tab.sh.getRange(r, 1, 1, ancho).getValues()[0];
    const g = h => vals[tab.map[h] - 1];
    const set = (h, v) => { sinFiltro_(tab.sh); tab.sh.getRange(r, tab.map[h]).setValue(v); vals[tab.map[h] - 1] = v; };

    const escrita = normPlate(g('Matrícula'));
    if (String(g('Matrícula')) !== escrita) set('Matrícula', escrita);
    let plate = escrita, ambigua = false;
    if (plate) {
      const res = resolverMatricula(plate, coches_());
      ambigua = res.tipo === 'varias';
      if (res.tipo === 'unica') {
        plate = res.candidatos[0].plate;
        set('Matrícula', plate);
        const detalle = [res.candidatos[0].coche, res.candidatos[0].cliente].filter(Boolean).join(' · ');
        toast_(`"${escrita}" → ${plate}${detalle ? ' (' + detalle + ')' : ''}`, '✓ Matrícula completada', 4);
      } else if (res.tipo === 'varias') {
        const lista = res.candidatos.slice(0, 8).map(c => c.plate).join(', ');
        toast_(`"${escrita}" coincide con ${res.candidatos.length} matrículas: ${lista}${res.candidatos.length > 8 ? '…' : ''}. Escribe más letras o dígitos para acotar.`,
          '🔎 Varias coincidencias', 8);
      }
    }
    const num = normAlbaran(g('Nº albarán'));
    if (String(g('Nº albarán')) !== num) { tab.sh.getRange(r, tab.map['Nº albarán']).setNumberFormat('@'); set('Nº albarán', num); }
    const precio = parseNumber(g('Precio con IVA'));
    const jobVal = String(g('Nº trabajo')).trim().toUpperCase();
    if (filaConDatos_(vals)) avisarColumnaAutomatica_(tab, asegurarFila_(tab, r), c0, nc);

    if (jobVal === 'NUEVO' && !plate) { set('Nº trabajo', ''); toast_('Escribe primero la matrícula para abrir un trabajo nuevo.', '⚠ Falta matrícula'); continue; }
    if (ambigua) continue;  // sin saber aún qué coche es, no se abre ni se cambia ningún trabajo

    const corregida = tocada_(tab, 'Matrícula', c0, nc) && jobVal !== '' && jobVal !== 'NUEVO';
    if (corregida || (plate && precio > 0)) trab = trab || leerTabla_(HOJA.TRAB);
    const actual = corregida ? trab.filas.find(f => mismoTrabajo_(f.v['Nº trabajo'], jobVal)) : null;
    const cambiaTrabajo = corregida && (!plate || plate.length >= MATRICULA_LARGO_MIN_COCHE) && (!actual || normPlate(actual.v['Matrícula']) !== plate);
    if (!cambiaTrabajo && !(plate && precio > 0)) continue;

    if (plate) {
      if (!g('Fecha albarán')) set('Fecha albarán', aFecha_(hoy));
      if (!g('Proveedor')) set('Proveedor', 'RM');
    }

    if (jobVal === '' || jobVal === 'NUEVO' || cambiaTrabajo) {
      const fecha = aISO_(g('Fecha albarán')) || hoy;
      const antigua = actual ? normPlate(actual.v['Matrícula']) : '';
      const num2 = cambiaTrabajo ? reasignarAlbaran_(r, trab, actual, plate, fecha)
        : jobVal === 'NUEVO' ? crearTrabajo_(trab, plate, fecha) : asignarTrabajo_(trab, plate, fecha).num;
      set('Nº trabajo', num2);
      if (cambiaTrabajo) trab = leerTabla_(HOJA.TRAB);
      if (plate) ponerDesplegableTrabajo_(tab, r, trab, plate);
      log_('INFO', 'alEditar', `${HOJA.ALB}!${r}`, plate ? `Trabajo ${num2} asignado a ${plate}` : `Sin matrícula: sale del trabajo ${jobVal}`);
      if (antigua && antigua !== plate) { quitarCocheSinUso_(antigua); cochesTab = null; }
    }
    if (!plate) continue;
    if (anadirCoche_(tabCoches_(), plate)) toast_(`${plate} añadida a la pestaña Coches: rellena allí el cliente y el coche.`, '🚗 Coche nuevo', 8);
    else if (!tabCoches_().filas.some(f => normPlate(f.v['Matrícula']) === plate)) toast_(`La matrícula ${plate} no está en la pestaña Coches.`, '⚠ Matrícula desconocida', 8);
  }
  if (tocaAbonos) { sincronizarPiezas_(); SpreadsheetApp.flush(); actualizarInformeAbonos_(); }
}

function editarTrabajos_(r0, n, c0, nc) {
  const tab = leerTabla_(HOJA.TRAB), hoy = hoyISO_(), ancho = anchoTabla_(tab);
  let coches = null, tocaAbonos = false;
  // El panel "Resumen (según filtro)" vive por encima de la cabecera real: una edición ahí no es una fila de datos.
  for (let r = Math.max(r0, tab.fc + 1); r < r0 + n; r++) {
    const vals = tab.sh.getRange(r, 1, 1, ancho).getValues()[0];
    const g = h => vals[tab.map[h] - 1];
    const set = (h, v) => {
      sinFiltro_(tab.sh); tab.sh.getRange(r, tab.map[h]).setValue(v); vals[tab.map[h] - 1] = v;
      const fila = tab.filas.find(f => f.fila === r);
      if (fila) fila.v[h] = v;
    };
    const plate = normPlate(g('Matrícula'));
    if (String(g('Matrícula')) !== plate) set('Matrícula', plate);
    if (filaConDatos_(vals)) avisarColumnaAutomatica_(tab, asegurarFila_(tab, r), c0, nc);
    if (!plate) continue;
    const numAntes = String(g('Nº trabajo')).trim();
    const otros = () => tab.filas.filter(f => f.fila !== r).map(f => f.v['Nº trabajo']);
    if (numAntes === '') {
      set('Nº trabajo', nextJobNumber(jobPrefix(plate), otros()));
      log_('INFO', 'alEditar', `${HOJA.TRAB}!${r}`, `Trabajo ${g('Nº trabajo')} creado a mano para ${plate}`);
    } else if (tocada_(tab, 'Matrícula', c0, nc) && plate.length >= MATRICULA_LARGO_MIN_COCHE) {
      // Se compara con el prefijo del nº: 5646GCB -> 5546GCB es el mismo prefijo y el trabajo conserva su número.
      if (numAntes.replace(/-\d+$/, '') !== jobPrefix(plate)) {
        set('Nº trabajo', nextJobNumber(jobPrefix(plate), otros()));
        log_('INFO', 'alEditar', `${HOJA.TRAB}!${r}`, `Trabajo ${numAntes} corregido: ahora es ${g('Nº trabajo')} (${plate})`);
      }
      const antes = cambiarCocheDeAlbaranes_(numAntes, g('Nº trabajo'), tab, plate);
      moverDocumentosDeTrabajo_(numAntes, g('Nº trabajo'), plate);
      tocaAbonos = tocaAbonos || antes.length > 0;
      antes.filter(p => p !== plate).forEach(quitarCocheSinUso_);
      coches = null;
    }
    // Mes y Quincena: se rellenan solos con la fecha de hoy sólo si están vacíos (después se pueden cambiar a mano).
    if (g('Mes') === '') set('Mes', mesDe(hoy));
    if (g('Quincena') === '') set('Quincena', quincenaDe(hoy));
    coches = coches || leerTabla_(HOJA.COCHES);
    if (anadirCoche_(coches, plate)) toast_(`${plate} añadida a la pestaña Coches: rellena allí el cliente y el coche.`, '🚗 Coche nuevo', 8);
    else if (!coches.filas.some(f => normPlate(f.v['Matrícula']) === plate)) toast_(`La matrícula ${plate} no está en la pestaña Coches.`, '⚠ Matrícula desconocida', 8);
  }
  if (tocaAbonos) { sincronizarPiezas_(); SpreadsheetApp.flush(); actualizarInformeAbonos_(); }
}

/**
 * Primero TODAS las lecturas, luego todas las escrituras y al final se guarda de una vez: en Sheets, una lectura
 * hecha después de escribir espera a que se recalculen las fórmulas que dependen de Piezas (Albaranes, Trabajos,
 * Resumen, Abonos), y eso costaba más de un segundo por edición.
 * Abonos se rehace siempre: cualquier dato de una pieza (precio, referencia, albarán…) puede salir allí. Si no cambia
 * nada, no se escribe.
 */
function editarPiezas_(r0, n, c0, nc) {
  const crono = cronometro_('editarPiezas_');
  const tab = leerTabla_(HOJA.PIEZAS), hoy = hoyISO_(), ancho = anchoTabla_(tab);
  crono.paso(`leer Piezas (${tab.filas.length} de ${tab.leidas} filas)`);
  const desde = Math.max(r0, 2), hasta = r0 + n;
  if (hasta <= desde) { crono.fin('sólo la cabecera'); return; }
  const formulas = tab.sh.getRange(desde, 1, hasta - desde, ancho).getFormulas();
  const editadas = [];
  for (let r = desde; r < hasta; r++) {
    const leida = tab.valores[r - 1] || [];
    editadas.push({ r, formulas: formulas[r - desde], vals: Array.from({ length: ancho }, (_, i) => (leida[i] === undefined ? '' : leida[i])) });
  }
  crono.paso(`leer fórmulas de ${editadas.length} fila(s)`);
  const paraAbonos = leerParaAbonos_(tab, crono);  // con la tabla de Piezas ya leída; se mantiene al día abajo
  const tabAlb = leerTabla_(HOJA.ALB), alb = datosAlbaranes_(tabAlb);
  crono.paso('leer Albaranes');

  editadas.forEach(({ r, vals, formulas: formulasFila }) => {
    const fila = tab.filas.find(f => f.fila === r);
    const g = h => vals[tab.map[h] - 1];
    const set = (h, v) => { sinFiltro_(tab.sh); tab.sh.getRange(r, tab.map[h]).setValue(v); vals[tab.map[h] - 1] = v; if (fila) fila.v[h] = v; };
    // Pieza comprada fuera de RM: se escriben la matrícula y el precio con IVA, y el albarán se crea solo (albaranDePiezas_).
    const matEscrita = normPlate(tocada_(tab, 'Matrícula', c0, nc) ? g('Matrícula') : '');
    if (filaConDatos_(vals)) avisarColumnaAutomatica_(tab, asegurarFila_(tab, r, formulasFila), c0, nc);
    if (filaConDatos_(vals) && g('Fecha') === '') set('Fecha', aFecha_(hoy));
    const v = {};
    Object.keys(tab.map).forEach(h => { v[h] = g(h); });
    const precios = preciosPieza(v, Object.keys(tab.map).filter(h => tocada_(tab, h, c0, nc)), cfgNum_('IVA'));
    if (precios) {
      if (precios.sin !== parseNumber(g('Precio sin IVA'))) set('Precio sin IVA', precios.sin);
      if (precios.base !== undefined && precios.base !== parseNumber(g('Precio base'))) set('Precio base', precios.base);
    }
    let num = normAlbaran(g('Nº albarán'));
    if (matEscrita && !num) { num = siguienteAlbaranManual_(); set('Nº albarán', num); }
    if (String(g('Nº albarán')) !== num) { tab.sh.getRange(r, tab.map['Nº albarán']).setNumberFormat('@'); set('Nº albarán', num); }
    if (!g('Origen') && (num || g('Descripción') || g('Precio sin IVA') !== '')) set('Origen', 'Manual');
    // Pieza escrita a mano sin albarán todavía: «Otros» por defecto (se puede cambiar a RM).
    if (g('Origen') === 'Manual' && !g('Proveedor') && !alb[num]) set('Proveedor', 'Otros');
    // El proveedor es del albarán: cambiarlo en una pieza lo cambia en su albarán (y en sus otras piezas).
    const prov = String(g('Proveedor') || '').trim();
    if (tocada_(tab, 'Proveedor', c0, nc) && alb[num] && prov && prov !== alb[num].proveedor) {
      sinFiltro_(tabAlb.sh);
      tabAlb.sh.getRange(alb[num].fila, tabAlb.map['Proveedor']).setValue(prov);
      log_('INFO', 'alEditar', `${HOJA.PIEZAS}!${r}`, `Proveedor del albarán ${num}: ${alb[num].proveedor || '—'} → ${prov}`);
      alb[num].proveedor = prov;
    }
    if (matEscrita) { const a = albaranDePiezas_(num, matEscrita, prov); if (a) alb[num] = a; }
    else if (num && tocada_(tab, 'Nº albarán', c0, nc) && !alb[num])
      toast_(`El albarán ${num} no está en Albaranes: escribe también la matrícula de la pieza y se crea solo.`, '⚠ Falta la matrícula', 8);

    if (tocada_(tab, 'Reembolso', c0, nc)) {
      if (g('Reembolso') === true) {
        if (!num) { set('Reembolso', false); toast_('Para pedir un reembolso hay que poner antes el nº de albarán de la pieza.', '⚠ Falta el nº de albarán', 10); return; }
        if (!g('Fecha reembolso')) set('Fecha reembolso', aFecha_(hoy));
      } else set('Fecha reembolso', '');
    }
  });
  crono.paso(`revisar ${editadas.length} fila(s) editada(s)`);
  sincronizarPiezas_(tab, alb);
  crono.paso('matrícula, proveedor y precio con IVA');
  escribirAbonos_(paraAbonos);
  crono.paso('Abonos');
  SpreadsheetApp.flush();
  crono.paso('guardar cambios y recalcular');
  crono.fin();
}

/**
 * Edición a mano en Líneas RM (normalmente, corregir a qué pieza corresponde un abono en "ID pieza"): se comprueba el
 * ID escrito y se rehace Abonos.
 */
function editarLineas_(r0, n, c0, nc) {
  const tab = leerTabla_(HOJA.LINEAS);
  if (r0 + n <= 2) return;
  if (tocada_(tab, 'ID pieza', c0, nc)) {
    const ids = new Set(leerTabla_(HOJA.PIEZAS).filas.map(f => String(f.v['ID'])));
    for (let r = Math.max(r0, 2); r < r0 + n; r++) {
      const c = tab.sh.getRange(r, tab.map['ID pieza']), v = c.getValue(), id = idPiezaDe(v);
      if (id === SIN_PIEZA && v !== SIN_PIEZA) c.setValue(SIN_PIEZA);
      else if (id && id !== SIN_PIEZA && !ids.has(id)) toast_(`No hay ninguna pieza con ID ${id} en Piezas. Escribe el ID de la pieza, o ${SIN_PIEZA} si el abono no es de ninguna.`, '⚠ ID pieza', 10);
    }
  }
  actualizarInformeAbonos_();
}

/** Clientes y Líneas documento: una fila escrita a mano recibe sus fórmulas (Coches; Importe e IVA). */
function editarConFormulas_(nombre, r0, n, c0, nc) {
  const tab = leerTabla_(nombre);
  for (let r = Math.max(r0, tab.fc + 1); r < r0 + n; r++) {
    const f = tab.filas.find(x => x.fila === r);
    if (f) avisarColumnaAutomatica_(tab, asegurarFila_(tab, r), c0, nc);
  }
}

/**
 * Presupuestos: Cliente es una fórmula (el del coche) y la Matrícula no se elige a mano: es la de su trabajo, o la de
 * su factura si ya está facturado.
 */
function editarPresupuestos_(r0, n, c0, nc) {
  const tab = leerTabla_(HOJA.PRES), tocaMat = ['Matrícula', 'Nº trabajo'].some(h => tocada_(tab, h, c0, nc));
  let trab, facts, corregidas = 0;
  for (let r = Math.max(r0, tab.fc + 1); r < r0 + n; r++) {
    const f = tab.filas.find(x => x.fila === r);
    if (!f) continue;
    avisarColumnaAutomatica_(tab, asegurarFila_(tab, r), c0, nc);
    if (!tocaMat) continue;
    let origen;
    if (f.v['Estado'] === FACTURADO) {
      facts = facts || leerTabla_(HOJA.FACTS);
      origen = facts.filas.find(x => String(x.v['Nº']).trim() === String(f.v['Factura']).trim());
    } else {
      trab = trab || leerTabla_(HOJA.TRAB);
      origen = trab.filas.find(x => mismoTrabajo_(x.v['Nº trabajo'], f.v['Nº trabajo']));
    }
    const esperada = origen ? normPlate(origen.v['Matrícula']) : '';
    if (esperada && String(f.v['Matrícula']) !== esperada) { actualizarFila_(tab, r, { 'Matrícula': esperada }); corregidas++; }
  }
  if (corregidas) toast_('La matrícula de un presupuesto es la de su trabajo (o su factura): se ha vuelto a poner.', 'Matrícula', 6);
}

function editarCoches_(r0, n) {
  const tab = leerTabla_(HOJA.COCHES);
  for (let r = Math.max(r0, 2); r < r0 + n; r++) {
    const c = tab.sh.getRange(r, tab.map['Matrícula']), v = c.getValue();
    if (v === '') continue;
    const p = normPlate(v);
    if (String(v) !== p) c.setValue(p);
    if (tab.filas.filter(f => normPlate(f.v['Matrícula']) === p).length > 1) toast_(`La matrícula ${p} está repetida en Coches.`, '⚠ Duplicada', 8);
  }
  // Un cliente escrito en Coches que no está en Clientes se añade allí (para poder poner su NIF y dirección).
  const n2 = sincronizarClientes_(tab);
  if (n2) toast_(`${n2} cliente(s) nuevo(s) añadidos a la pestaña Clientes: rellena allí su NIF y dirección para facturar.`, '👤 Cliente nuevo', 8);
}
