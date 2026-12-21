/** Trabajos: crear y asignar. Un coche puede tener varios trabajos abiertos a la vez. */

/** Un trabajo está cerrado (los albaranes nuevos del coche ya no van a él) si está pagado, facturado o rechazado. */
function listaTrabajos_(tabTrab) {
  return tabTrab.filas.map(f => ({
    num: String(f.v['Nº trabajo']).trim(), plate: normPlate(f.v['Matrícula']), fila: f.fila,
    cerrado: f.v['Pagado'] === true || String(f.v['Nº factura'] || '').trim() !== '' || f.v['Estado'] === ESTADO.RECHAZADO,
  }));
}

/** Crea un trabajo nuevo para la matrícula (nº = último dígito + letras + contador) y devuelve su número. */
function crearTrabajo_(tabTrab, matricula, fechaISO, estado) {
  const num = nextJobNumber(jobPrefix(matricula), tabTrab.filas.map(f => f.v['Nº trabajo']));
  const fecha = fechaISO || hoyISO_();
  agregarFilas_(tabTrab, [{ 'Nº trabajo': num, 'Mes': mesDe(fecha), 'Quincena': quincenaDe(fecha), 'Matrícula': normPlate(matricula), 'Pagado': false,
    'Estado': estado || ESTADO.ACEPTADO }]);
  return num;
}

/**
 * Trabajo abierto más reciente de la matrícula; si no hay, crea uno (en Presupuesto si lo que llega es una solicitud de
 * precio). Devuelve {num, creado}.
 */
function asignarTrabajo_(tabTrab, matricula, fechaISO, tipo) {
  const abierto = pickOpenJob(matricula, listaTrabajos_(tabTrab));
  if (abierto) return { num: abierto.num, creado: false };
  return { num: crearTrabajo_(tabTrab, matricula, fechaISO, tipo === TIPO.SOLICITUD ? ESTADO.PRESUPUESTO : ESTADO.ACEPTADO), creado: true };
}

/**
 * Estado de los trabajos según sus albaranes: un trabajo en Presupuesto (o sin estado) con una compra pasa a Aceptado;
 * sin estado y sólo con solicitudes, Presupuesto; sin estado y nada más, Aceptado. Rechazado no se toca. Una sola
 * lectura de Albaranes; escribe sólo lo que cambia. Devuelve cuántos ha cambiado.
 */
function ponerEstadosTrabajos_(tabTrab, tabAlb) {
  const compra = new Set(), solicitud = new Set();
  tabAlb.filas.forEach(f => {
    const t = String(f.v['Nº trabajo'] || '').trim().toUpperCase();
    if (t) (f.v['Tipo'] === TIPO.SOLICITUD ? solicitud : compra).add(t);
  });
  let n = 0;
  tabTrab.filas.forEach(f => {
    const t = String(f.v['Nº trabajo'] || '').trim().toUpperCase(), e = f.v['Estado'];
    if (!t || e === ESTADO.RECHAZADO || e === ESTADO.ACEPTADO) return;
    const nuevo = compra.has(t) || String(f.v['Nº factura'] || '').trim() ? ESTADO.ACEPTADO : solicitud.has(t) ? ESTADO.PRESUPUESTO : e || ESTADO.ACEPTADO;
    if (nuevo === e) return;
    actualizarFila_(tabTrab, f.fila, { 'Estado': nuevo });
    if (e) log_('INFO', 'estadoTrabajo', t, `${e} → ${nuevo} (ha llegado un albarán de compra)`);
    n++;
  });
  return n;
}

/**
 * Se ha corregido la matrícula de un albarán: decide su trabajo nuevo y recoloca el viejo (ver destinoTrabajoViejo).
 * viejo: su fila en Trabajos, si existe. Devuelve el nº de trabajo del albarán ('' si se ha quedado sin matrícula).
 * Puede borrar filas: después hay que volver a leer Trabajos.
 */
function reasignarAlbaran_(filaAlb, tabTrab, viejo, plate, fechaISO) {
  const abierto = plate ? pickOpenJob(plate, listaTrabajos_(tabTrab)) : null;
  const filaAbierto = abierto && tabTrab.filas.find(f => f.fila === abierto.fila);
  const numViejo = viejo && String(viejo.v['Nº trabajo']).trim();
  const quedan = viejo ? leerTabla_(HOJA.ALB).filas.filter(f => f.fila !== filaAlb && mismoTrabajo_(f.v['Nº trabajo'], numViejo)).length : 0;
  const accion = !viejo ? 'dejar' : destinoTrabajoViejo({
    quedan, conCobro: cobro_(viejo), conDocumentos: !quedan && tieneDocumentos_(viejo),
    hayMatricula: !!plate, hayAbierto: !!abierto, abiertoConFactura: !!abierto && cobro_(filaAbierto),
  });

  if (accion === 'renombrar') {
    const num = nextJobNumber(jobPrefix(plate), tabTrab.filas.map(f => f.v['Nº trabajo']));
    actualizarFila_(tabTrab, viejo.fila, { 'Nº trabajo': num, 'Matrícula': plate });
    log_('INFO', 'alEditar', `${HOJA.TRAB}!${viejo.fila}`, `Trabajo ${numViejo} corregido: ahora es ${num} (${plate})`);
    moverDocumentosDeTrabajo_(numViejo, num, plate);
    return num;
  }
  const num = !plate ? '' : abierto ? abierto.num : crearTrabajo_(tabTrab, plate, fechaISO);
  if (accion === 'mover') {
    const pasa = { 'Factura a mano': viejo.v['Factura a mano'], 'Pagado': viejo.v['Pagado'] === true, 'Estado': viejo.v['Estado'] || ESTADO.ACEPTADO };
    ['Nº factura', 'Enlace factura', 'Presupuesto', 'Enlace presupuesto', 'Notas presupuesto'].forEach(h => {
      if (String(viejo.v[h] || '').trim() && !String(filaAbierto.v[h] || '').trim()) pasa[h] = celdaTrabajo_(tabTrab, viejo.fila, h);
    });
    actualizarFila_(tabTrab, abierto.fila, pasa);
    toast_(`La factura, el presupuesto y el pagado de ${numViejo} han pasado a ${num}. Compruébalos.`, '🔁 Trabajo corregido', 8);
  }
  if (accion === 'mover' || accion === 'borrar') {
    moverDocumentosDeTrabajo_(numViejo, num, plate);
    sinFiltro_(tabTrab.sh);
    tabTrab.sh.deleteRow(viejo.fila);
    log_('INFO', 'alEditar', HOJA.TRAB, `Trabajo ${numViejo} borrado: se ha quedado sin albaranes` + (accion === 'mover' ? ` (factura y pagado pasan a ${num})` : ''));
  } else if (viejo && quedan) {
    toast_(`${numViejo} sigue con ${quedan} albarán(es). Si también son de otra matrícula, corrígelos.`, '🔁 Trabajo corregido', 8);
  } else if (viejo) {
    toast_(`${numViejo} se queda sin albaranes y conserva su factura, pagado o presupuestos: revísalo.`, '⚠ Trabajo sin albaranes', 10);
  }
  return num;
}

/**
 * Se ha corregido la matrícula en Trabajos: el trabajo entero cambia de coche. Sus albaranes pasan a esa matrícula
 * y al nº de trabajo nuevo. Devuelve las matrículas que tenían antes (vacío si no tiene albaranes).
 */
function cambiarCocheDeAlbaranes_(numViejo, numNuevo, tabTrab, plate) {
  const tabAlb = leerTabla_(HOJA.ALB), antes = new Set();
  tabAlb.filas.filter(f => mismoTrabajo_(f.v['Nº trabajo'], numViejo)).forEach(f => {
    antes.add(normPlate(f.v['Matrícula']));
    actualizarFila_(tabAlb, f.fila, { 'Nº trabajo': numNuevo, 'Matrícula': plate });
    ponerDesplegableTrabajo_(tabAlb, f.fila, tabTrab, plate);
  });
  return Array.from(antes);
}

/** Lo que hay en la celda: la fórmula si la tiene (los nº con enlace son =HYPERLINK), si no el valor. */
function celdaTrabajo_(tabTrab, fila, h) { const c = tabTrab.sh.getRange(fila, tabTrab.map[h]); return c.getFormula() || c.getValue(); }

/** ¿Tiene el trabajo un cobro propio que no se puede perder? (factura emitida, importe escrito a mano o pagado). */
function cobro_(f) { return String(f.v['Nº factura'] || '').trim() !== '' || String(f.v['Factura a mano'] == null ? '' : f.v['Factura a mano']) !== '' || f.v['Pagado'] === true; }

function mismoTrabajo_(a, b) { return String(a).trim().toUpperCase() === String(b).trim().toUpperCase(); }

/** Desplegable de la celda "Nº trabajo" con los trabajos de esa matrícula + NUEVO. */
function ponerDesplegableTrabajo_(tabAlb, fila, tabTrab, matricula) {
  const nums = listaTrabajos_(tabTrab).filter(j => j.plate === normPlate(matricula)).map(j => j.num).concat(['NUEVO']);
  const regla = SpreadsheetApp.newDataValidation().requireValueInList(nums, true).setAllowInvalid(true)
    .setHelpText('Elige el trabajo de este coche, o NUEVO para abrir uno nuevo.').build();
  tabAlb.sh.getRange(fila, tabAlb.map['Nº trabajo']).setDataValidation(regla);
}

/**
 * Matrícula que no está en Coches: se añade una fila sólo con la matrícula y el cliente y el coche se rellenan a mano.
 * tabCoches: la tabla de Coches ya leída (se mantiene al día). Devuelve true si la ha añadido; false si ya estaba o si es
 * demasiado corta para ser una matrícula.
 */
function anadirCoche_(tabCoches, matricula) {
  const plate = normPlate(matricula);
  if (plate.length < MATRICULA_LARGO_MIN_COCHE || tabCoches.filas.some(f => normPlate(f.v['Matrícula']) === plate)) return false;
  agregarFilas_(tabCoches, [{ 'Matrícula': plate }]);
  log_('INFO', 'anadirCoche', HOJA.COCHES, `Matrícula ${plate} añadida a Coches: falta rellenar el cliente y el coche`);
  return true;
}

/** Quita de Coches una matrícula errónea: sólo si no tiene cliente ni coche y ningún albarán ni trabajo la usa. */
function quitarCocheSinUso_(matricula) {
  const plate = normPlate(matricula), tab = leerTabla_(HOJA.COCHES);
  const fila = tab.filas.find(f => normPlate(f.v['Matrícula']) === plate);
  if (!fila || fila.v['Cliente'] !== '' || fila.v['Coche'] !== '') return;
  if ([HOJA.ALB, HOJA.TRAB].some(h => leerTabla_(h).filas.some(f => normPlate(f.v['Matrícula']) === plate))) return;
  sinFiltro_(tab.sh);
  tab.sh.deleteRow(fila.fila);
  log_('INFO', 'alEditar', HOJA.COCHES, `Matrícula ${plate} quitada de Coches: estaba sin datos y ya nadie la usa`);
}
