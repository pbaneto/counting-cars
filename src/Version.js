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
  // Piezas: columna Quincena detrás de Mes (la de Fecha). sincronizarPiezas_ la rellena y vacía lo que no sea un dato
  // (casillas o fechas coladas al insertar la columna).
  '27.0.0': () => {
    const sh = hoja_(HOJA.PIEZAS);
    if (String(sh.getRange(1, 2).getValue()).trim() !== 'Quincena') {
      sinFiltro_(sh);
      sh.insertColumnBefore(2);
      sh.getRange(1, 2).setValue('Quincena');
    }
    reordenarColumnas_(HOJA.PIEZAS);
    _letras = {};
    formulasAlbaranesManuales_();
    procesarPiezasPendientes_();
    sincronizarPiezas_();
  },
  // Presupuestos: columna Notas detrás de Avisos (se añade al final y se mueve a su sitio).
  '28.0.0': () => {
    const sh = hoja_(HOJA.PRES), ancho = Math.max(1, sh.getLastColumn());
    const cab = sh.getRange(1, 1, 1, ancho).getValues()[0].map(x => String(x).trim());
    if (cab.indexOf('Notas') < 0) {
      sinFiltro_(sh);
      sh.getRange(1, ancho + 1).setValue('Notas');
    }
    reordenarColumnas_(HOJA.PRES);
    SpreadsheetApp.flush();  // sin esto, el diseño de justo después leía las cabeceras de antes de mover la columna
    _letras = {};
  },
  // Presupuestos: Estado Abierto / Facturado (antes Borrador / Emitido / Facturado). Las pestañas de edición abiertas
  // pierden el botón «Guardar y cerrar» (ahora está en el menú).
  '29.0.0': () => {
    const t = leerTabla_(HOJA.PRES);
    if (t.map['Estado'] && t.sh.getMaxRows() > 1) t.sh.getRange(2, t.map['Estado'], t.sh.getMaxRows() - 1, 1).clearDataValidations();
    t.filas.filter(f => ['Borrador', 'Emitido'].indexOf(String(f.v['Estado']).trim()) >= 0).forEach(f => actualizarFila_(t, f.fila, { 'Estado': ABIERTO }));
    ss_().getSheets().filter(sh => docDePestana_(sh)).forEach(sh => sh.getImages().forEach(img => img.remove()));
  },
};

/** Precio con IVA de los albaranes creados desde Piezas: la fórmula, con las columnas de Piezas de ahora. */
function formulasAlbaranesManuales_() {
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
