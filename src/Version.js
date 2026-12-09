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
  // Líneas documento: fuera Tipo, Referencia, Precio, Dto e ID pieza; entran precio original, mi descuento, mi precio y
  // Precio cliente (con IVA). Precio cliente = Precio × (1 − Dto) × (1 + IVA) sin redondear, para que el importe de las
  // líneas ya hechas no cambie. Precio original y Mi descuento salen de la pieza (ID pieza) si la hay.
  // Los totales de Presupuestos son SUMIFS sobre las columnas Importe e IVA, que se mueven: se vuelven a escribir.
  '16.0.0': () => {
    const sh = hoja_(HOJA.LDOC), fc = ESQUEMA['Líneas documento'].filaCabecera, iva = cfgNum_('IVA');
    sinFiltro_(sh);
    const ancho = Math.max(sh.getLastColumn(), 1), alto = Math.max(sh.getLastRow() - fc + 1, 1);
    const vals = sh.getRange(fc, 1, alto, ancho).getValues(), cab = vals[0].map(x => String(x).trim());
    if (cab.indexOf('Tipo') < 0 || cab.indexOf('Precio cliente') >= 0) return;
    const col = h => cab.indexOf(h), piezas = {};
    leerTabla_(HOJA.PIEZAS).filas.forEach(f => { piezas[String(f.v['ID']).trim()] = f.v; });
    const nuevas = vals.slice(1).filter(r => r.some(x => x !== '')).map(r => {
      const g = h => col(h) >= 0 ? r[col(h)] : '';
      const precio = parseNumber(g('Precio')), p = piezas[String(g('ID pieza')).trim()];
      const base = p ? parseNumber(p['Precio base']) : NaN;
      return [g('Nº documento'), g('Concepto'), g('Cantidad'), Number.isFinite(base) ? base : '', '',
        Number.isFinite(base) && p['Descuento aplicado'] !== '' ? fraccionDto(p['Descuento aplicado']) : '', '', '',
        Number.isFinite(precio) ? precio * (1 - fraccionDto(g('Dto'))) * (1 + iva) : '', '', ''];
    });
    const cabNuevas = ESQUEMA['Líneas documento'].cabeceras, total = Math.max(ancho, cabNuevas.length);
    sh.getRange(fc, 1, alto, total).clearContent().clearDataValidations();
    sh.getRange(fc + 1, 1, alto, total).clearFormat();
    sh.getRange(fc, 1, 1, cabNuevas.length).setValues([cabNuevas]);
    if (nuevas.length) sh.getRange(fc + 1, 1, nuevas.length, cabNuevas.length).setValues(nuevas);
    delete _letras[HOJA.LDOC];
    const pres = leerTabla_(HOJA.PRES);
    pres.filas.filter(f => String(f.v['Nº']).trim()).forEach(f => actualizarFila_(pres, f.fila, formulasTotales_(f.fila)));
    const cfg = leerTabla_(HOJA.CONFIG), margen = cfg.filas.find(f => String(f.v['Clave']).trim() === 'MARGEN_PIEZAS');
    if (margen) cfg.sh.deleteRow(margen.fila);
    _cfg = null;
  },
  // Albaranes pierde la columna Fecha escaneo. Borrar la columna entera mueve con ella las referencias de las fórmulas.
  '17.0.0': () => {
    const sh = hoja_(HOJA.ALB), fc = filaCab_(HOJA.ALB);
    const c = sh.getRange(fc, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(x => String(x).trim()).indexOf('Fecha escaneo');
    if (c < 0) return;
    sinFiltro_(sh);
    sh.deleteColumn(c + 1);
    delete _letras[HOJA.ALB];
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
