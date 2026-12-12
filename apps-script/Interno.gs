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
/** Alerta por correo cada vez que se completa o cambia la nota INTERNO (no al borrarla). */
const INT_ALERTA = ['mvalles@grupomg.pe', 'cjibaja@grupomg.pe'];
const INT_PORTAL = 'https://mg-contratosycobranzas.github.io/revision-expedientes/';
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
    if (nv) intAlerta_(u, String(id).trim(), antes, nv);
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

/** Correo de alerta a INT_ALERTA. Si falla, queda en LOG_WEB y la nota igual se guarda. */
function intAlerta_(u, id, antes, ahora) {
  try {
    const e = t => String(t == null ? '' : t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
    let ref = id; try { if (typeof expRef_ === 'function') ref = expRef_(id) || id; } catch (z) {}
    const cuando = Utilities.formatDate(new Date(), 'America/Lima', 'dd/MM/yyyy HH:mm');
    const asunto = '🔒 Alerta INTERNO SBS · ' + ref;
    const fila = (k, v, est) => '<tr><td style="padding:6px 10px;color:#5A6478;font-size:12px;white-space:nowrap;vertical-align:top">' + k + '</td><td style="padding:6px 10px;font-size:13px;' + (est || '') + '">' + v + '</td></tr>';
    const html = '<div style="font-family:Arial,sans-serif;max-width:560px;border:1px solid #DCE1EA;border-radius:10px;overflow:hidden">'
      + '<div style="background:#0C1A3D;color:#fff;padding:12px 16px;font-size:15px;font-weight:bold">🔒 Nota INTERNO (no comercial) · SBS</div>'
      + '<table style="border-collapse:collapse;width:100%;margin:6px 0">'
      + fila('Expediente', '<b>' + e(ref) + '</b>')
      + fila('Nota', e(ahora), 'background:#FFF7E0;border-left:3px solid #E0A800;font-weight:bold')
      + (antes ? fila('Antes', e(antes), 'color:#8A93A6;text-decoration:line-through') : '')
      + fila('Registró', e(u.nombre) + ' · ' + cuando)
      + '</table><div style="padding:10px 16px 14px"><a href="' + INT_PORTAL + '" style="background:#1F4FD1;color:#fff;text-decoration:none;padding:8px 14px;border-radius:6px;font-size:13px">Abrir el portal</a>'
      + '<p style="color:#8A93A6;font-size:11px;margin:12px 0 0">Solo Contratos y Cobranzas. No reenviar a Comercial.</p></div></div>';
    const texto = 'Nota INTERNO (no comercial) · SBS\n\nExpediente: ' + ref + '\nNota: ' + ahora + (antes ? '\nAntes: ' + antes : '') + '\nRegistró: ' + u.nombre + ' · ' + cuando + '\n\n' + INT_PORTAL + '\nSolo Contratos y Cobranzas. No reenviar a Comercial.';
    MailApp.sendEmail({ to: INT_ALERTA.join(','), subject: asunto, htmlBody: html, body: texto, name: 'Contratos y Cobranzas MG' });
  } catch (err) { try { log_('SISTEMA', 'SBS_INTERNO_CORREO_ERROR', id + ' · ' + err.message); } catch (z) {} }
}
