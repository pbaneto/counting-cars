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
  // Piezas: «Precio descontado sin/con IVA» pasan a «Precio sin/con IVA»; Precio unitario con IVA, detrás de Cantidad;
  // Precio base, Dto y Fecha reembolso, ocultas al final. Líneas documento: fuera Precio original (+ IVA); Mi precio pasa
  // de por unidad a la línea entera; Nº documento, oculta. Presupuestos: IDs incluidos (lo que ya se ha puesto en cada uno).
  '24.0.0': () => {
    renombrarCabeceras_(HOJA.PIEZAS, { 'Precio descontado sin IVA': 'Precio sin IVA', 'Precio descontado con IVA': 'Precio con IVA' });
    reordenarColumnas_(HOJA.PIEZAS);
    _letras = {};
    lineasDocumento24_();
    reordenarColumnas_(HOJA.LDOC);
    _letras = {};
    presupuestos24_();
    albaranesManuales24_();
  },
};

function renombrarCabeceras_(nombre, cambios) {
  const sh = hoja_(nombre), fc = ESQUEMA[nombre].filaCabecera || 1;
  const cab = sh.getRange(fc, 1, 1, sh.getLastColumn()).getValues()[0];
  cab.forEach((h, i) => { if (cambios[String(h).trim()]) sh.getRange(fc, i + 1).setValue(cambios[String(h).trim()]); });
}

/** Mientras siga «Precio original»: Mi precio × Cantidad (ahora es de la línea) y fuera las dos columnas de precio original. */
function lineasDocumento24_() {
  const sh = hoja_(HOJA.LDOC), fc = ESQUEMA['Líneas documento'].filaCabecera;
  sinFiltro_(sh);
  sh.getRange(1, 1, fc - 1, sh.getMaxColumns()).breakApart().clearContent();  // el panel: aplicarDiseno_ lo rehace
  const cab = sh.getRange(fc, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim());
  if (cab.indexOf('Precio original') < 0) return;
  const n = sh.getLastRow() - fc, cCant = cab.indexOf('Cantidad') + 1, cMio = cab.indexOf('Mi precio') + 1;
  if (n > 0) {
    const cant = sh.getRange(fc + 1, cCant, n, 1).getValues(), rMio = sh.getRange(fc + 1, cMio, n, 1), mio = rMio.getValues();
    rMio.setValues(mio.map((x, i) => {
      const m = parseNumber(x[0]), c = parseNumber(cant[i][0]);
      return [x[0] === '' || !Number.isFinite(m) ? x[0] : round2(m * (c > 0 ? c : 1))];
    }));
  }
  ['Precio original + IVA', 'Precio original'].map(h => cab.indexOf(h) + 1).filter(c => c > 0).sort((a, b) => b - a).forEach(c => sh.deleteColumn(c));
}

/**
 * IDs incluidos de cada presupuesto sin facturar: lo que tiene su trabajo hoy y lo que ya está en sus líneas (los
 * presupuestos de antes no lo apuntaban: así no se vuelve a añadir nada). Y sus totales, con las columnas nuevas.
 */
function presupuestos24_() {
  const sh = hoja_(HOJA.PRES), k = ESQUEMA['Presupuestos'].cabeceras.indexOf('IDs incluidos') + 1;
  if (String(sh.getRange(1, k).getValue()).trim() !== 'IDs incluidos') sh.getRange(1, k).setValue('IDs incluidos');
  const pres = leerTabla_(HOJA.PRES), lineas = leerTabla_(HOJA.LDOC).filas;
  pres.filas.forEach(f => {
    const num = String(f.v['Nº']).trim(), trabajo = String(f.v['Nº trabajo'] || '').trim(), cambios = formulasTotales_(f.fila);
    if (f.v['Estado'] !== 'Facturado' && trabajo && !String(f.v['IDs incluidos'] || '').trim()) {
      const guardados = lineas.filter(x => String(x.v['Nº documento']).trim() === num).map(x => x.v['ID pieza']);
      cambios['IDs incluidos'] = textoDeIds(guardados.concat(lineasDeTrabajo_(trabajo).map(l => l.id)));
    }
    actualizarFila_(pres, f.fila, cambios);
  });
}

/** Precio con IVA de los albaranes creados desde Piezas: la fórmula, con las columnas nuevas de Piezas. */
function albaranesManuales24_() {
  const alb = leerTabla_(HOJA.ALB), c = alb.map['Precio con IVA'];
  alb.filas.forEach(f => {
    const num = normAlbaran(f.v['Nº albarán']);
    if (num.indexOf(PREFIJO_ALBARAN_MANUAL_) === 0 && alb.sh.getRange(f.fila, c).getFormula()) alb.sh.getRange(f.fila, c).setFormula(formulaAlbaranManual_(num));
  });
}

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
