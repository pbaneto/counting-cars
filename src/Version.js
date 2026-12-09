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
  // La pestaña «Líneas documento» se borró a mano el 09/12/2026 a las 11:46 y se volvió a crear vacía. Sus líneas se
  // recuperan de una copia de las 11:24 (LINEAS_DOC_RECUPERADAS, en private.js, con el formato de antes de la 16.0.0) y
  // se pasan al formato nuevo igual que hizo la 16.0.0: Precio cliente = Precio × (1 − Dto) × (1 + IVA) sin redondear,
  // para que los importes no cambien. Sólo las de documentos que no tengan ya líneas. Después, los totales de
  // Presupuestos (apuntaban a la pestaña borrada) y la protección de las líneas de las facturas emitidas.
  '18.0.0': () => {
    if (typeof LINEAS_DOC_RECUPERADAS === 'undefined') return;
    const tab = leerTabla_(HOJA.LDOC), iva = cfgNum_('IVA'), piezas = {};
    const ya = new Set(tab.filas.map(f => String(f.v['Nº documento']).trim()));
    leerTabla_(HOJA.PIEZAS).filas.forEach(f => { piezas[String(f.v['ID']).trim()] = f.v; });
    const filas = LINEAS_DOC_RECUPERADAS.filter(r => !ya.has(String(r[0]).trim())).map(([num, , concepto, , cantidad, precio, dto, id]) => {
      const p = piezas[String(id).trim()], base = p ? parseNumber(p['Precio base']) : NaN, pr = parseNumber(precio);
      return { 'Nº documento': num, 'Concepto': concepto, 'Cantidad': cantidad, 'Precio original': Number.isFinite(base) ? base : '',
        'Mi descuento': Number.isFinite(base) && p['Descuento aplicado'] !== '' ? fraccionDto(p['Descuento aplicado']) : '',
        'Precio cliente': Number.isFinite(pr) ? pr * (1 - fraccionDto(dto)) * (1 + iva) : '' };
    });
    if (filas.length) agregarFilas_(tab, filas);
    const pres = leerTabla_(HOJA.PRES);
    pres.filas.filter(f => String(f.v['Nº']).trim()).forEach(f => actualizarFila_(pres, f.fila, formulasTotales_(f.fila)));
    SpreadsheetApp.flush();
    leerTabla_(HOJA.FACTS).filas.filter(f => String(f.v['Enlace PDF'] || '').trim() && f.v['Estado'] !== ANULADA)
      .forEach(f => protegerDocumento_(String(f.v['Nº']).trim()));
    log_('INFO', 'actualizarHoja', '18.0.0', `${filas.length} línea(s) de documento recuperadas`);
  },
  // Líneas documento pierde la columna Importe: lo que se cobra es cantidad × precio cliente. Los totales de
  // Presupuestos se calculan ahora con eso y se vuelven a escribir.
  '19.0.0': () => {
    const sh = hoja_(HOJA.LDOC), fc = ESQUEMA['Líneas documento'].filaCabecera;
    const c = sh.getRange(fc, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(x => String(x).trim()).indexOf('Importe');
    if (c >= 0) { sinFiltro_(sh); sh.deleteColumn(c + 1); }
    delete _letras[HOJA.LDOC];
    const pres = leerTabla_(HOJA.PRES);
    pres.filas.filter(f => String(f.v['Nº']).trim()).forEach(f => actualizarFila_(pres, f.fila, formulasTotales_(f.fila)));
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
