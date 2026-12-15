/**
 * 🎉 FELICITACIÓN AUTOMÁTICA CUANDO LA VENTA QUEDA COMPLETA (SBS ✅ y Cierre ✅)
 * Cada 10 minutos mira CONTROL DE REVISIONES: si una venta pasó a COMPLETO, el vendedor recibe un correo de felicitación
 * (si completó varias a la vez, van juntas) con cómo va su cierre, cuánto le falta y cómo va su equipo frente a los demás.
 * Copia: su jefe de ventas (opcional) y las copias que se configuren. Las ventas que ya estaban completas al activarlo no se felicitan.
 * Lo que ya está felicitado se guarda en la hoja oculta FELICITA_HECHAS (un EXP por fila, sin límite). Configuración: FELICITA_CFG, desde el portal.
 * Si está activa, el aviso de revisión (Revisados.gs) no manda además "aprobada" por la misma venta.
 */
try {
  ['felicitaConfig', 'felicitaGuardar', 'felicitaPrueba'].forEach(f => { if (API_PUBLICA.indexOf(f) < 0) API_PUBLICA.push(f); });
  if (SOLO_LECTURA.indexOf('felicitaConfig') < 0) SOLO_LECTURA.push('felicitaConfig');
} catch (e) {}

const FEL_DEF = { activo: false, jefe: true, cc: 'mvalles@grupomg.pe, rmurga@grupomg.pe, msandoval@grupomg.pe, lrosales@grupomg.pe' };
function felCfg_() { let c = {}; try { c = JSON.parse(PropertiesService.getScriptProperties().getProperty('FELICITA_CFG') || '{}'); } catch (e) {} return Object.assign({}, FEL_DEF, c); }
const FEL_HOJA = 'FELICITA_HECHAS';
/** EXP ya felicitados (o que ya estaban completos al activar). null = todavía no se activó nunca (no existe la hoja). */
function felHechas_() {
  const h = ss_().getSheetByName(FEL_HOJA); if (!h) return null;
  const n = h.getLastRow(); return n < 2 ? [] : h.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
}
/** Guarda la lista completa (sin repetidos) en la hoja oculta: no tiene el límite de 9 KB de las propiedades. */
function felGuardaHechas_(l) {
  const ss = ss_(); let h = ss.getSheetByName(FEL_HOJA);
  if (!h) { h = ss.insertSheet(FEL_HOJA); h.getRange(1, 1).setValue('EXP felicitado').setFontWeight('bold'); try { h.hideSheet(); } catch (e) {} }
  const u = [...new Set(l.map(x => String(x).trim()).filter(Boolean))];
  if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 1).clearContent();
  if (u.length) h.getRange(2, 1, u.length, 1).setValues(u.map(x => [x]));
}
const felCompletas_ = B => B.filter(x => norm_(x.estado) === 'COMPLETO').map(x => x.id);

/** Cómo va cada equipo en un cierre: [{ jefe, ok, n, pc }] ordenado por % de completas. */
function felEquipos_(B, mes) {
  const m = {}; B.filter(x => aviMesK_(x.mes) === aviMesK_(mes) && x.jefe && !/vigencia/i.test(x.jefe)).forEach(x => { const j = norm_(x.jefe); (m[j] = m[j] || []).push(x); });
  return Object.keys(m).map(j => { const ok = m[j].filter(x => norm_(x.estado) === 'COMPLETO').length; return { jefe: j, ok: ok, n: m[j].length, pc: Math.round(ok / m[j].length * 100) }; })
    .sort((a, b) => b.pc - a.pc || b.ok - a.ok);
}

/** cuántas ventas más debe completar el equipo para igualar el % del equipo de arriba */
const felK_ = (arriba, mi) => Math.max(1, Math.ceil(arriba.pc / 100 * mi.n - mi.ok));
function felCorreo_(cfgA, v, xs, B) {
  const nom = aviCap_(String(v).split(' ')[0]), mes = xs[0].mes, s = n => n === 1 ? '' : 's';
  const todas = B.filter(y => norm_(y.vendedor) === norm_(v) && aviMesK_(y.mes) === aviMesK_(mes)), ok = todas.filter(y => norm_(y.estado) === 'COMPLETO'), faltan = todas.filter(y => norm_(y.estado) !== 'COMPLETO');
  const eq = felEquipos_(B, mes), jefe = norm_(xs[0].jefe), pos = eq.findIndex(e => e.jefe === jefe), mi = eq[pos];
  const venta = y => '<tr><td style="padding:8px 10px;border-bottom:1px solid #D1FADF;font-family:Arial,sans-serif">🏆 <b>' + aviEsc_(y.cliente) + '</b><br><span style="color:#475467;font-size:13px">' + aviEsc_(aviSub_(y)) + ' · SBS ✅ · Cierre ✅</span></td></tr>';
  const cierre = !faltan.length
    ? '<p style="font-size:16px">🏆 <b>¡Cierre perfecto!</b> Tus ' + ok.length + ' venta' + s(ok.length) + ' de ' + aviEsc_(aviCap_(mes)) + ' están completas. ¡Eres un ejemplo para el equipo! 🌟</p>'
    : '<p>💪 <b>¡Vas muy bien!</b> Ya tienes <b>' + ok.length + ' de ' + todas.length + '</b> ventas completas en ' + aviEsc_(aviCap_(mes)) + '. Te falta' + (faltan.length > 1 ? 'n' : '') + ' <b>' + faltan.length + '</b> para el cierre perfecto:</p>'
      + '<ul style="margin:4px 0 10px 18px;padding:0">' + faltan.slice(0, 8).map(y => '<li>' + aviEsc_(y.cliente) + ' <span style="color:#667085">(' + aviEsc_(aviSub_(y)) + ')</span>' + (y.pend.length ? ' · 🔴 ' + y.pend.length + ' punto' + s(y.pend.length) : '') + '</li>').join('') + (faltan.length > 8 ? '<li>… y ' + (faltan.length - 8) + ' más</li>' : '') + '</ul>';
  const equipo = mi ? '<p style="background:#F2F4F7;border-radius:8px;padding:10px 12px">👨‍💼 <b>Equipo ' + aviEsc_(aviCap_(jefe)) + '</b>: ' + mi.ok + '/' + mi.n + ' completas (' + mi.pc + '%)'
    + (eq.length > 1 ? (pos === 0 ? ' · 🥇 <b>¡Van primeros!</b>' : ' · puesto ' + (pos + 1) + ' de ' + eq.length + ' · les falta' + (felK_(eq[pos - 1], mi) > 1 ? 'n ' : ' ') + felK_(eq[pos - 1], mi) + ' venta' + (felK_(eq[pos - 1], mi) > 1 ? 's' : '') + ' completa' + (felK_(eq[pos - 1], mi) > 1 ? 's' : '') + ' para alcanzar al equipo de arriba 🚀') : '') + '</p>' : '';
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F2937;max-width:720px">'
    + '<table role="presentation" style="width:100%;border-collapse:collapse"><tr><td style="background:#067647;color:#fff;border-radius:12px;padding:16px 18px;font-family:Arial,sans-serif"><div style="font-size:12px;opacity:.85">Contratos y Cobranzas · ' + aviEsc_(aviCap_(mes)) + '</div><div style="font-size:21px;font-weight:bold;margin-top:4px">🎉 ¡Felicitaciones, ' + aviEsc_(nom) + '!</div><div style="font-size:14px;margin-top:2px">' + (xs.length > 1 ? xs.length + ' ventas quedaron completas' : 'Tu venta quedó completa') + ': sin observaciones ✅</div></td></tr></table>'
    + '<p>¡Excelente trabajo! 🙌 Contratos y Cobranzas aprobó ' + (xs.length > 1 ? 'estas ventas' : 'esta venta') + ' en <b>SBS</b> y en <b>Cierre</b>. Cada venta completa suma para ti y para todo tu equipo.</p>'
    + '<table role="presentation" style="width:100%;border-collapse:collapse;background:#ECFDF3;border:1px solid #ABEFC6;border-radius:10px;margin:8px 0 12px">' + xs.map(venta).join('') + '</table>'
    + (todas.length ? aviTarjeta_(v, mes, todas, '👤 ' + String(v).toUpperCase()) : '') + cierre + equipo
    + '<p><a href="' + aviEsc_(cfgA.portal) + '" style="background:#067647;color:#fff;padding:10px 16px;border-radius:8px;text-decoration:none;font-weight:bold;display:inline-block">Ver mis ventas en el portal</a></p>'
    + '<p style="color:#667;font-size:12px">Aviso automático de Contratos y Cobranzas · Grupo MG.</p></div>';
  const asunto = '🎉 ¡Felicitaciones! ' + (xs.length > 1 ? xs.length + ' ventas completas' : 'Venta completa: ' + xs[0].cliente) + ' · ' + aviCap_(v) + (faltan.length ? ' · ' + ok.length + '/' + todas.length + ' en ' + aviCap_(mes) : ' · 🏆 cierre perfecto');
  const texto = '¡Felicitaciones, ' + nom + '! ' + xs.map(y => y.cliente + ' (' + aviSub_(y) + ')').join(', ') + ' quedó completa (SBS y Cierre aprobados).\n'
    + (faltan.length ? 'Tu cierre ' + aviCap_(mes) + ': ' + ok.length + '/' + todas.length + ' completas. Te faltan ' + faltan.length + '.' : '¡Cierre perfecto!') + '\n' + cfgA.portal;
  return { asunto: asunto, html: html, texto: texto };
}
function felArmar_(c, cfgA, nuevas, B, m) {
  const g = {}; nuevas.forEach(x => (g[norm_(x.vendedor || '—')] = g[norm_(x.vendedor || '—')] || []).push(x));
  return Object.keys(g).map(k => { const xs = g[k], v = xs[0].vendedor || '—', jefe = c.jefe ? (m[norm_(xs[0].jefe)] || '') : '';
    return Object.assign({ nombre: v, para: m[norm_(v)] || '', cc: [...new Set(aviMails_(c.cc).concat(jefe ? [jefe] : []).map(y => y.toLowerCase()))], exps: xs.map(y => y.id) }, felCorreo_(cfgA, v, xs, B)); });
}

/** Tarea cada 10 minutos. */
function felicitaTick() {
  const c = felCfg_(); if (!c.activo) return;
  const cache = CacheService.getScriptCache(); if (cache.get('FEL_CORRE')) return; cache.put('FEL_CORRE', '1', 540);
  try {
    const B = aviBase_(new Date()), hechas = felHechas_();
    if (!hechas) { felGuardaHechas_(felCompletas_(B)); return; }   // primera vez: las que ya estaban completas no se felicitan
    const ya = {}; hechas.forEach(id => ya[id] = 1);
    const nuevas = B.filter(x => norm_(x.estado) === 'COMPLETO' && !ya[x.id] && x.vendedor); if (!nuevas.length) return;
    const cfgA = aviCfg_(), m = aviCorreos_(), hoja = aviHoja_(), t0 = Date.now();
    felArmar_(c, cfgA, nuevas, B, m).forEach(e => {
      if (Date.now() - t0 > 240000) return;   // lo que falte sale en la próxima vuelta
      let para = e.para, cc = e.cc.filter(y => y !== String(para).toLowerCase()), res = 'ENVIADO';
      if (!para) { para = cc.join(','); cc = []; }
      try { if (!para) res = 'SIN CORREO'; else if (MailApp.getRemainingDailyQuota() < 1 + cc.length) return; else MailApp.sendEmail(aviNR_({ to: para, cc: cc.join(','), subject: e.asunto, htmlBody: e.html, body: e.texto })); }
      catch (err) { res = 'ERROR: ' + err.message; }
      hoja.getRange(hoja.getLastRow() + 1, 1, 1, AVI_HDR.length).setValues([[new Date(), 'FELICITACION', e.nombre, para, cc.join(', '), e.exps.join(', '), e.asunto, res + (e.para ? '' : ' (vendedor sin correo: solo copias)'), '']]);
      e.exps.forEach(id => hechas.push(id));
    });
    felGuardaHechas_(hechas);
  } finally { cache.remove('FEL_CORRE'); }
}

/* ---------- portal (solo administración) ---------- */
function felicitaConfig(token) {
  const u = sesion_(token); aviAdmin_(u);
  const h = felHechas_();
  return { cfg: felCfg_(), tarea: ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'felicitaTick'), felicitadas: h ? h.length : 0 };
}
function felicitaGuardar(token, d) {
  const u = sesion_(token); aviAdmin_(u); d = d || {};
  const c = { activo: !!d.activo, jefe: !!d.jefe, cc: aviMails_(d.cc).join(', ') };
  PropertiesService.getScriptProperties().setProperty('FELICITA_CFG', JSON.stringify(c));
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'felicitaTick').forEach(t => ScriptApp.deleteTrigger(t));
  if (c.activo) { if (!felHechas_()) felGuardaHechas_(felCompletas_(aviBase_(new Date()))); ScriptApp.newTrigger('felicitaTick').timeBased().everyMinutes(10).create(); }
  log_(u.nombre, 'AVISOS_FELICITA', (c.activo ? 'activada' : 'desactivada') + (c.jefe ? ' · +jefe' : '') + ' · cc ' + (c.cc || '—'));
  return felicitaConfig(token);
}
/** Prueba: arma la felicitación de la última venta completa (o de una en particular) y la envía solo a ti. */
function felicitaPrueba(token, op) {
  const u = sesion_(token); aviAdmin_(u);
  const cf = aviCfg_(), o = op && typeof op === 'object' ? op : { ambos: cf.pruebaAmbos, otro: cf.pruebaOtro };
  const base = aviMails_(u.correo)[0] || aviMails_(cf.copia)[0]; if (!base) throw new Error('Tu usuario no tiene correo en Accesos.');
  const para = [...new Set([base].concat(o.ambos ? aviMails_(o.otro) : []).map(x => x.toLowerCase()))].join(',');
  const B = aviBase_(new Date()), x = B.filter(y => norm_(y.estado) === 'COMPLETO' && y.vendedor).sort((a, b) => aviMesK_(b.mes) - aviMesK_(a.mes) || String(b.id).localeCompare(a.id))[0];
  if (!x) throw new Error('Todavía no hay ventas completas para armar la prueba.');
  const e = felArmar_(felCfg_(), cf, [x], B, aviCorreos_())[0];
  MailApp.sendEmail(aviNR_({ to: para, subject: '[PRUEBA] ' + e.asunto, htmlBody: '<p style="background:#EEF1F7;padding:8px;font-family:Arial;font-size:13px">Prueba: esta felicitación saldría a <b>' + aviEsc_(e.para || '(sin correo: solo copias)') + '</b> con copia a <b>' + aviEsc_(e.cc.join(', ')) + '</b>.</p>' + e.html, body: e.texto }));
  return { para: para, asunto: e.asunto };
}
