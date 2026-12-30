/**
 * 🚫 VENTAS ANULADAS — lista para el portal (hoja ANULADOS: fecha, EXP, cliente, proyecto, unidad, motivo, anulado por, estado).
 * Solo lectura; la anulación y la reactivación siguen en Code.gs (anularVenta / reactivarVenta).
 */
try {
  if (API_PUBLICA.indexOf('anuladosLista') < 0) API_PUBLICA.push('anuladosLista');
  if (SOLO_LECTURA.indexOf('anuladosLista') < 0) SOLO_LECTURA.push('anuladosLista');
} catch (e) {}

function anuladosLista(token) {
  const u = sesion_(token);
  if (!(u.permisos.indexOf('revisar') >= 0 || u.permisos.indexOf('accesos') >= 0 || u.rol === 'ADMIN')) throw new Error('Solo Contratos y Cobranzas puede ver las ventas anuladas.');
  const h = ss_().getSheetByName(typeof HOJA_ANU !== 'undefined' ? HOJA_ANU : 'ANULADOS'), n = h ? h.getLastRow() : 0; if (n < 2) return [];
  return h.getRange(2, 1, n - 1, 8).getValues().filter(r => String(r[1]).trim()).map(r => ({
    fecha: r[0] instanceof Date ? Utilities.formatDate(r[0], 'America/Lima', 'dd/MM/yyyy HH:mm') : txt_(r[0]),
    iso: r[0] instanceof Date ? Utilities.formatDate(r[0], 'America/Lima', 'yyyy-MM-dd') : '',
    id: txt_(r[1]), cliente: txt_(r[2]), proyecto: txt_(r[3]), unidad: txt_(r[4]), motivo: txt_(r[5]), por: txt_(r[6]), estado: txt_(r[7]) || 'ANULADO'
  })).reverse();
}
