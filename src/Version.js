/**
 * Versiones de la hoja. La hoja guarda en qué versión está (propiedad VERSION_HOJA) y el código sabe la suya (VERSION,
 * en Config.js). Si no coinciden, nada se ejecuta (ni ediciones ni menú) hasta que alguien pulsa Counting Cars ▸ Actualizar
 * hoja (actualizarHoja), que:
 *  - se ejecutan, en orden y una sola vez, las migraciones de las versiones intermedias (MIGRACIONES);
 *  - si cambia la versión mayor o la menor, se vuelve a aplicar el diseño (aplicarDiseno_);
 *  - se apunta la versión nueva y se deja constancia en Registro.
 * Así una migración nunca se dispara a medias de una edición ni compite con otra ejecución.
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
  // Un trabajo = un presupuesto: ver Migracion.js.
  '32.0.0': () => { _informeMigracion = migrar32_(); },
};

/** Lo que una migración quiere enseñar al terminar (actualizarHoja). */
let _informeMigracion = null;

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

function versionHoja_() { return PropertiesService.getScriptProperties().getProperty(PROP_VERSION_) || '1.0.0'; }

function hojaAlDia_() { return versionHoja_() === VERSION && PropertiesService.getScriptProperties().getProperty(PROP_DISENO_PENDIENTE_) !== '1'; }

const MSG_ACTUALIZAR_ = () => `Hay una versión nueva de Counting Cars (${VERSION}; la hoja está en la ${versionHoja_()}). Antes de seguir: menú Counting Cars ▸ Actualizar hoja.`;

/** Las acciones del menú no siguen con la hoja en una versión vieja: sus columnas pueden no ser las que espera el código. */
function exigirHojaAlDia_() { if (!hojaAlDia_()) throw new Error(MSG_ACTUALIZAR_()); }

/** Menú: pone la hoja al día con el código (migraciones y diseño). */
function actualizarHoja() {
  ejecutar_('actualizarHoja', () => {
    _ss = SpreadsheetApp.getActiveSpreadsheet();
    const antes = versionHoja_();
    conBloqueo_(60, () => actualizarHoja_(antes === VERSION));
    if (_informeMigracion) avisar_(`Hoja actualizada de la versión ${antes} a la ${VERSION}.\n\n${_informeMigracion.slice(0, 40).join('\n')}${_informeMigracion.length > 40 ? '\n…' : ''}\n\nTodo está también en Registro.`, 'Counting Cars');
    else toast_(antes === VERSION ? `Diseño y fórmulas de la versión ${VERSION} vueltos a aplicar.` : `Hoja actualizada de la versión ${antes} a la ${VERSION}.`, 'Counting Cars', 10);
  });
}

/** Editor de Apps Script: versión del código y de la hoja. */
function verVersion() {
  const hoja = versionHoja_();
  avisar_(`Versión del código: ${VERSION}\nVersión de la hoja: ${hoja}`, 'Counting Cars');
}
