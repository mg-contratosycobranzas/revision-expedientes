/**
 * 🔗 ENLAZAR FILES CON EL EXP QUE YA ESTÁ EN BASE MAESTRA (extensión de Ruta.gs)
 * Cuando la venta ya se registró en BASE MAESTRA por otro camino (Nueva venta, carga directa), el PR que espera en
 * "Por validar y registrar" NO debe registrarse otra vez (se duplicaría el EXP). Aquí se busca el EXP que corresponde
 * (mismo proyecto + misma unidad + nombre del cliente) y se enlaza: el PR pasa a VALIDADO con ese EXP, sin tocar BASE MAESTRA.
 * Cada enlace queda en RUTA_LOG ("VALIDADO · enlazado a EXP existente") con usuario y hora.
 */
try {
  ['rutaSugerirExp', 'rutaEnlazar'].forEach(f => { if (API_PUBLICA.indexOf(f) < 0) API_PUBLICA.push(f); });
  if (SOLO_LECTURA.indexOf('rutaSugerirExp') < 0) SOLO_LECTURA.push('rutaSugerirExp');
} catch (e) {}

const renU_ = t => norm_(t).replace(/[^A-Z0-9]/g, '');
const renTok_ = t => norm_(t).split(/[^A-Z]+/).filter(w => w.length > 2);
/** EXPs de BASE MAESTRA: { id, proyecto, unidad, cliente, dni, vendedor } */
function renBase_() {
  const h = ss_().getSheetByName('BASE MAESTRA'), n = h ? h.getLastRow() : 0; if (n < 5) return [];
  return h.getRange(5, 1, n - 4, 23).getDisplayValues().filter(r => /^EXP/i.test(String(r[0]).trim()))
    .map(r => ({ id: String(r[0]).trim(), proyecto: txt_(r[4]), unidad: txt_(r[6]), cliente: txt_(r[7]), dni: String(r[8]).replace(/\D/g, ''), vendedor: txt_(r[22]) }));
}
/** Mejor EXP para un PR: mismo proyecto, unidad igual (o que empieza igual: "2107" ~ "2107-51") y nombre parecido; o mismo DNI. */
function renBuscar_(o, base, usados) {
  const up = renU_(o.unidad), tk = renTok_(o.cliente), dni = String(o.dni || '').replace(/\D/g, ''), c = [];
  base.forEach(b => {
    if (usados[b.id]) return;
    const mismoDni = dni && b.dni && dni === b.dni, ub = renU_(b.unidad), mismaUni = up && ub && (ub === up || ub.indexOf(up) === 0 || up.indexOf(ub) === 0);
    const mismoPro = norm_(b.proyecto) === norm_(o.proyecto), comunes = renTok_(b.cliente).filter(w => tk.indexOf(w) >= 0).length;
    let p = 0;
    if (mismoPro && mismaUni) p = 2 + Math.min(comunes, 4);
    else if (mismaUni && comunes >= 2) p = 1 + Math.min(comunes, 4) - 1;   // unidad y nombre coinciden pero el proyecto está escrito distinto
    if (mismoDni) p += 3;
    if (p >= 2) c.push({ b: b, p: p, pro: mismoPro, comunes: comunes });
  });
  c.sort((a, b) => b.p - a.p);
  const m = c[0]; if (!m) return null;
  const seguro = m.pro && m.comunes >= 2 && (!c[1] || c[1].p < m.p);
  return { exp: m.b.id, cliente: m.b.cliente, proyecto: m.b.proyecto, unidad: m.b.unidad, vendedor: m.b.vendedor, seguro: seguro,
    motivo: seguro ? 'Mismo proyecto, unidad y cliente' : !m.pro ? 'Unidad y cliente coinciden, pero el proyecto es distinto: revísalo' : m.comunes < 2 ? 'Misma unidad, pero el nombre no coincide bien: revísalo' : 'Hay más de un EXP parecido: revísalo' };
}
function renUsados_() { const u = {}; rutaFilas_().forEach(x => { const e = String(x.r[RC.exp - 1] || '').trim(); if (e) u[e] = String(x.r[0]); }); return u; }

/** Sugerencias para todos los PR que esperan en Contratos. */
function rutaSugerirExp(token) {
  const u = sesion_(token); rutaPuede_(u, 'revisar');
  const base = renBase_(), usados = renUsados_(), out = {};
  rutaFilas_().map(rutaObj_).filter(o => ['ENTREGADO', 'EN CONTRATOS'].indexOf(o.estado) >= 0).forEach(o => { const s = renBuscar_(o, base, usados); if (s) out[o.pr] = s; });
  return out;
}

/** Enlaza PR → EXP existente. lista = [{ pr, exp }]. No escribe en BASE MAESTRA. */
function rutaEnlazar(token, lista) {
  const u = sesion_(token); rutaPuede_(u, 'revisar');
  lista = (lista || []).filter(x => x && x.pr && x.exp).slice(0, 200); if (!lista.length) throw new Error('No hay nada para enlazar.');
  const base = renBase_(), ids = {}; base.forEach(b => ids[b.id] = b);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  const ok = [], mal = [];
  try {
    const usados = renUsados_(), ahora = new Date();
    lista.forEach(it => {
      const pr = String(it.pr).trim(), exp = String(it.exp).trim().toUpperCase();
      try {
        if (!ids[exp]) throw new Error(exp + ' no está en BASE MAESTRA');
        if (usados[exp] && usados[exp] !== pr) throw new Error(exp + ' ya está enlazado a ' + usados[exp]);
        const x = rutaBuscar_(pr), o = rutaObj_(x);
        if (['ENTREGADO', 'EN CONTRATOS'].indexOf(o.estado) < 0) throw new Error(pr + ' está ' + o.estado);
        const c = { estado: 'VALIDADO', exp: exp, valido: u.nombre, fValido: ahora };
        if (o.estado === 'ENTREGADO') { c.recibioCC = u.nombre; c.fRecibioCC = ahora; rutaLog_(pr, 'EN CONTRATOS', u.nombre, 'Recepción al enlazar'); }
        rutaSet_(x.fila, c); rutaLog_(pr, 'VALIDADO', u.nombre, exp + ' · enlazado a EXP existente (ya estaba en BASE MAESTRA)');
        usados[exp] = pr; ok.push({ pr: pr, exp: exp });
      } catch (e) { mal.push({ pr: pr, error: e.message }); }
    });
  } finally { lock.releaseLock(); }
  log_(u.nombre, 'RUTA_ENLAZA', ok.length + ' enlazados' + (mal.length ? ' · ' + mal.length + ' con error' : '') + ' · ' + ok.map(x => x.pr + '→' + x.exp).join(', ').slice(0, 400));
  return { ok: ok, mal: mal };
}
