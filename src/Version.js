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
  // Líneas documento: fuera Mi descuento, IVA y Total; Precio cliente pasa a ser sin IVA (se divide entre 1 + IVA sin
  // redondear, para que el total con IVA de cada línea siga igual); Mi precio pasa de fórmula a valor; entran
  // Precio cliente + IVA y la columna oculta ID pieza. Los totales de Presupuestos se rehacen.
  '21.0.0': () => {
    const sh = hoja_(HOJA.LDOC), fc = ESQUEMA['Líneas documento'].filaCabecera, iva = cfgNum_('IVA');
    const cab = () => sh.getRange(fc, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(x => String(x).trim());
    if (cab().indexOf('Mi descuento') < 0) return;
    sinFiltro_(sh);
    const n = sh.getLastRow() - fc;
    if (n > 0) {
      const col = h => cab().indexOf(h) + 1;
      const pc = sh.getRange(fc + 1, col('Precio cliente'), n, 1), mio = sh.getRange(fc + 1, col('Mi precio'), n, 1);
      pc.setValues(pc.getValues().map(([v]) => [typeof v === 'number' ? v / (1 + iva) : v]));
      mio.setValues(mio.getValues());
    }
    ['Total', 'IVA', 'Mi descuento'].forEach(h => { const c = cab().indexOf(h); if (c >= 0) sh.deleteColumn(c + 1); });
    const c = cab().indexOf('Precio cliente') + 1;
    sh.getRange(fc, c + 1, 1, 2).setValues([['Precio cliente + IVA', 'ID pieza']]);
    delete _letras[HOJA.LDOC];
    const ld = leerTabla_(HOJA.LDOC), filas = ld.libre - ld.fc - 1;
    if (filas > 0) Object.keys(FORMULAS[HOJA.LDOC]).forEach(h => sh.getRange(ld.fc + 1, ld.map[h], filas, 1).clearContent());
    const pres = leerTabla_(HOJA.PRES);
    pres.filas.filter(x => String(x.v['Nº']).trim()).forEach(x => actualizarFila_(pres, x.fila, formulasTotales_(x.fila)));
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
