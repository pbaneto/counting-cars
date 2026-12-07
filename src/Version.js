/**
 * Versiones de la hoja. La hoja guarda en qué versión está (propiedad VERSION_HOJA) y el código sabe la suya (VERSION,
 * en Config.js). Al empezar una acción del menú o al abrir la hoja, si no coinciden:
 *  - se ejecutan, en orden y una sola vez, las migraciones de las versiones intermedias (MIGRACIONES);
 *  - si cambia la versión mayor o la menor, se vuelve a aplicar el diseño (aplicarDiseno_);
 *  - se apunta la versión nueva y se deja constancia en Registro.
 * Si coinciden, sólo se lee una propiedad.
 */

const PROP_VERSION_ = 'VERSION_HOJA';
// Diseño empezado y no terminado (p. ej. un error a medias): se repite la próxima vez aunque la versión ya esté apuntada.
const PROP_DISENO_PENDIENTE_ = 'DISENO_PENDIENTE';

/**
 * Migraciones de datos, por versión: { '2.0.0': () => { ... } }. Deben ser idempotentes (si se cortan a medias, se
 * repiten enteras). Antes de escribir en celdas con desplegable, quitarlo: un valor fuera de su lista hace fallar la
 * escritura (oct 2026: la 3.0.0 escribió fórmulas donde había quedado el desplegable de Estado y cortó el diseño). Cuando una ya se ha ejecutado en la hoja real, se borra de aquí en el siguiente cambio: la
 * versión guardada en la hoja impide que vuelva a hacer falta.
 */
const MIGRACIONES = {
  // «Presupuestos y facturas» se separa en Presupuestos y Facturas; Líneas documento gana la columna IVA; los estados
  // de presupuesto quedan en Borrador, Emitido y Facturado; fuera de Config la validez y el pie de los PDF.
  '14.0.0': () => {
    const ss = ss_(), ld = hoja_(HOJA.LDOC), fcL = filaCabecera_(HOJA.LDOC, ld.getDataRange().getValues()).fila;
    const cabL = ld.getRange(fcL, 1, 1, Math.max(ld.getLastColumn(), 1)).getValues()[0].map(x => String(x).trim());
    if (cabL.indexOf('IVA') < 0 && cabL.indexOf('Importe') >= 0) {
      ld.insertColumnBefore(cabL.indexOf('Importe') + 2);
      ld.getRange(fcL, cabL.indexOf('Importe') + 2).setValue('IVA');
      delete _letras[HOJA.LDOC];
    }

    const vieja = ss.getSheetByName('Presupuestos y facturas');
    if (vieja) {
      crearHojasQueFalten_();
      [HOJA.PRES, HOJA.FACTS].forEach(n => { escribirCabeceras_(hoja_(n), ESQUEMA[n].cabeceras); delete _letras[n]; });
      const todo = vieja.getDataRange().getValues(), cab = todo[0].map(x => String(x).trim());
      const pres = leerTabla_(HOJA.PRES), facts = leerTabla_(HOJA.FACTS);
      const ya = new Set(pres.filas.concat(facts.filas).map(f => String(f.v['Nº']).trim()));  // por si se cortó a medias
      const docs = todo.slice(1).map(r => { const v = {}; cab.forEach((h, i) => { if (h) v[h] = r[i]; }); return v; })
        .filter(v => String(v['Nº'] || '').trim() && !ya.has(String(v['Nº']).trim()));
      const verPdf = v => { const url = String(v['Enlace PDF'] || '').trim(); return url ? loc_(`=HYPERLINK("${url}","Ver PDF")`) : ''; };
      const copia = (v, hs) => { const o = {}; hs.forEach(h => { o[h] = v[h] == null ? '' : v[h]; }); return o; };
      const estado = { 'Enviado': 'Emitido', 'Aceptado': 'Emitido', 'Rechazado': 'Emitido' };
      agregarFilas_(pres, docs.filter(v => v['Tipo'] !== TIPO_DOC.FACT).map((v, k) => Object.assign(
        copia(v, ['Nº', 'Fecha', 'Cliente', 'Matrícula', 'Nº trabajo', 'Factura', 'Avisos', 'Enlace PDF']),
        { 'Estado': estado[v['Estado']] || v['Estado'] || 'Borrador', 'Ver PDF': verPdf(v) }, formulasTotales_(pres.libre + k))));
      const fs = docs.filter(v => v['Tipo'] === TIPO_DOC.FACT);
      const filasF = agregarFilas_(facts, fs.map(v => Object.assign(
        copia(v, ['Nº', 'Fecha', 'Cliente', 'Matrícula', 'Nº trabajo', 'Base imponible', 'IVA', 'Total', 'Presupuesto', 'Avisos', 'Nombre fiscal', 'NIF', 'Dirección', 'Enlace PDF']),
        { 'Ver PDF': verPdf(v) })));
      // Las protecciones de las facturas se van con la pestaña vieja; las de sus líneas siguen en Líneas documento.
      filasF.forEach((r, k) => facts.sh.getRange(r, 1, 1, anchoTabla_(facts)).protect().setDescription(`Factura emitida ${fs[k]['Nº']}`).setWarningOnly(true));
      ss.deleteSheet(vieja);
      log_('INFO', 'migración 14.0.0', '', `«Presupuestos y facturas» separada: ${docs.length - filasF.length} presupuestos y ${filasF.length} facturas`);
    }

    const cfg = leerTabla_(HOJA.CONFIG);
    borrarFilas_(cfg.sh, cfg.filas.filter(f => ['DIAS_VALIDEZ_PRESUPUESTO', 'PIE_DOCUMENTOS'].indexOf(String(f.v['Clave']).trim()) >= 0).map(f => f.fila));
    _cfg = null;
  },
};

/** Pone la hoja al día con el código. forzarDiseno: aplicar el diseño aunque la versión no haya cambiado (menú). */
function actualizarHoja_(forzarDiseno) {
  const props = PropertiesService.getScriptProperties();
  const antes = props.getProperty(PROP_VERSION_) || '1.0.0';  // hojas anteriores al sistema de versiones: 1.0.0
  const pendiente = props.getProperty(PROP_DISENO_PENDIENTE_) === '1';
  if (antes === VERSION && !forzarDiseno && !pendiente) return false;
  if (compararVersiones(antes, VERSION) > 0) {
    log_('AVISO', 'actualizarHoja', '', `La hoja está en la versión ${antes}, más nueva que el código (${VERSION}): no se toca`);
    return false;
  }
  Object.keys(MIGRACIONES).filter(v => compararVersiones(v, antes) > 0 && compararVersiones(v, VERSION) <= 0).sort(compararVersiones).forEach(v => {
    MIGRACIONES[v]();
    props.setProperty(PROP_VERSION_, v);
    log_('INFO', 'actualizarHoja', v, `Migración ${v} aplicada`);
  });
  if (forzarDiseno || pendiente || cambiaDiseno(antes, VERSION)) {
    props.setProperty(PROP_DISENO_PENDIENTE_, '1');
    aplicarDiseno_();
    props.deleteProperty(PROP_DISENO_PENDIENTE_);
  }
  if (antes !== VERSION) {
    props.setProperty(PROP_VERSION_, VERSION);
    log_('INFO', 'actualizarHoja', '', `Hoja actualizada de la versión ${antes} a la ${VERSION}`);
  }
  return true;
}

/** Editor de Apps Script: versión del código y de la hoja. */
function verVersion() {
  const hoja = PropertiesService.getScriptProperties().getProperty(PROP_VERSION_) || '1.0.0';
  avisar_(`Versión del código: ${VERSION}\nVersión de la hoja: ${hoja}`, 'Counting Cars');
}
