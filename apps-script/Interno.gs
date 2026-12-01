/**
 * 🔒 SBS · INTERNO (NO COMERCIAL) — la columna "INTERNO" de la hoja SBS (nota interna de la revisión SBS:
 * nacionalidad, PEP, ocupación, etc.). Se ve y se edita desde la ficha SBS del portal, SOLO para quien puede
 * editar SBS (o la administración). Nunca para Comercial (vendedor, jefe, apoyo, gerente).
 * La columna se ubica por su título en la fila 5 ("INTERNO"); si alguien mueve columnas, se sigue encontrando.
 * Cada cambio queda en LOG_WEB. Archivo independiente: se conecta con Code.gs agregando sus funciones a API_PUBLICA.
 */
try {
  ['sbsInternoVer', 'sbsInternoGuardar'].forEach(f => { if (API_PUBLICA.indexOf(f) < 0) API_PUBLICA.push(f); });
  if (SOLO_LECTURA.indexOf('sbsInternoVer') < 0) SOLO_LECTURA.push('sbsInternoVer');
} catch (e) {}

const INT_COMERCIAL = ['VENDEDOR', 'JEFE', 'APOYO', 'GERENTE'];
function intPuede_(u) {
  if (u.rol === 'ADMIN') return true;
  if (INT_COMERCIAL.indexOf(String(u.rol || '').toUpperCase()) >= 0) return false;
  try { return !!puedeArea_(u, 'SBS', 'edit'); } catch (e) { return (u.permisos || []).indexOf('sbs_edit') >= 0; }
}
/** Celda INTERNO del expediente en SBS: { sh, fila, col, titulo }. */
function intCelda_(token, id) {
  id = String(id || '').trim();
  if (!misExpedientes(token).some(x => x.id === id)) throw new Error('No tienes acceso al expediente ' + id + '.');
  const sh = ss_().getSheetByName(HOJA_SBS), lc = sh.getLastColumn(), lr = sh.getLastRow();
  const h5 = sh.getRange(5, 1, 1, lc).getDisplayValues()[0].map(t => String(t).replace(/\s+/g, ' ').trim().toUpperCase());
  const k = h5.lastIndexOf('INTERNO'); if (k < 0) throw new Error('No encontré la columna INTERNO en la hoja SBS.');
  if (lr < 6) throw new Error(id + ' no tiene fila en SBS.');
  const ids = sh.getRange(6, 1, lr - 5, 1).getDisplayValues(), i = ids.findIndex(r => String(r[0]).trim() === id);
  if (i < 0) throw new Error(id + ' no tiene fila en SBS.');
  return { sh: sh, fila: 6 + i, col: k + 1, titulo: 'INTERNO (NO COMERCIAL)' };
}

/** Lee la nota INTERNO del expediente. */
function sbsInternoVer(token, id) {
  const u = sesion_(token); if (!intPuede_(u)) throw new Error('Solo quien revisa SBS puede ver la columna INTERNO.');
  const c = intCelda_(token, id), cel = c.sh.getRange(c.fila, c.col);
  return { id: String(id).trim(), valor: String(cel.getDisplayValue() || ''), fx: !!cel.getFormula(), titulo: c.titulo };
}

/** Guarda la nota INTERNO del expediente (texto libre, máx. 500 caracteres; vacío = borrar). */
function sbsInternoGuardar(token, id, texto) {
  const u = sesion_(token); if (!intPuede_(u)) throw new Error('Solo quien revisa SBS puede editar la columna INTERNO.');
  const nv = String(texto == null ? '' : texto).replace(/\s+/g, ' ').trim().slice(0, 500);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const c = intCelda_(token, id), cel = c.sh.getRange(c.fila, c.col);
    if (cel.getFormula()) throw new Error('La celda INTERNO tiene fórmula: cámbiala en el Sheet.');
    const antes = String(cel.getDisplayValue() || '').trim();
    if (antes === nv) return { cambio: false, valor: nv };
    cel.setValue(/^[=+\-@]/.test(nv) ? "'" + nv : nv);
    intLog_(u, id, 'antes', antes); intLog_(u, id, 'ahora', nv);
    try { tocarDatos_(); } catch (e) {}
    return { cambio: true, valor: nv };
  } finally { lock.releaseLock(); }
}
/** LOG_WEB guarda hasta 300 caracteres por fila (log_): el valor anterior y el nuevo van en filas separadas y,
 *  si alguno es más largo, se reparte en partes numeradas (1/2, 2/2) para que no se pierda nada. */
function intLog_(u, id, etq, txt) {
  const pre = String(id).trim() + ' · ' + etq + ': ', t = String(txt || '') || '(vacío)', max = 300 - pre.length - 8, partes = [];
  for (let i = 0; i < t.length; i += max) partes.push(t.slice(i, i + max));
  partes.forEach((p, i) => log_(u.nombre, 'SBS_INTERNO', pre + (partes.length > 1 ? '(' + (i + 1) + '/' + partes.length + ') ' : '') + p));
}
