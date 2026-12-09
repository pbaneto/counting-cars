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
  // Mes y Fecha de Piezas con FALSE (casilla de Reembolso copiada al insertar las columnas): «No válido» en Fecha.
  '26.0.1': () => sincronizarPiezas_(),
  // Piezas: columna Fecha detrás de Mes (la del albarán en las que ya hay). Y las piezas escritas mientras la hoja estaba
  // sin actualizar (alEditar falló: aún no había columna Mes) se procesan ahora: albarán, precios, ID.
  '26.0.0': () => {
    const sh = hoja_(HOJA.PIEZAS);
    if (String(sh.getRange(1, 2).getValue()).trim() !== 'Fecha') {
      sinFiltro_(sh);
      sh.insertColumnBefore(2);
      sh.getRange(1, 2).setValue('Fecha');
    }
    reordenarColumnas_(HOJA.PIEZAS);
    _letras = {};
    formulasAlbaranesManuales_();
    const tab = leerTabla_(HOJA.PIEZAS), ancho = anchoTabla_(tab);
    tab.filas.filter(f => String(f.v['ID'] == null ? '' : f.v['ID']).trim() === '').forEach(f => editarPiezas_(f.fila, 1, 1, ancho));
    sincronizarPiezas_();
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
