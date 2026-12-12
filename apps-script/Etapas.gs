/**
 * 🏁 ALERTAS AL TERMINAR CADA ETAPA DEL CALENDARIO DE REVISIONES (hoja CALENDARIO)
 * Cuando termina una etapa de un cierre (Entrega de files, Revisión, Contratos presenta revisión, Comercial subsana,
 * Comercial presenta subsanados, Verificación, Presentación a gerencia) se envía UN correo a cada público:
 *   👤 cada vendedor con ventas en ese cierre (sus ventas) · 👨‍💼 cada jefe (su equipo) · 🏢 gerente y asistente comercial (todo)
 *   📋 Contratos: administración, asistentes y cumplimiento de Accesos + correos extra (todas las ventas).
 * Cada correo: qué etapa terminó, qué sigue y hasta cuándo, mensaje motivador, tarjeta del cierre, ventas observadas,
 * y 📎 Excel (formato de Exportar del portal) + PDF de observaciones. Usa Resumenes.gs y Avisos.gs.
 * Revisa cada hora (tarea etapasTick). Cada envío queda en AVISOS_CORREO y no se repite.
 * Configuración propia (ETAPAS_CFG): se ve y se guarda desde el portal, 📧 Avisos por correo.
 */
try {
  ['etapasConfig', 'etapasGuardar', 'etapasPrueba'].forEach(f => { if (API_PUBLICA.indexOf(f) < 0) API_PUBLICA.push(f); });
  if (SOLO_LECTURA.indexOf('etapasConfig') < 0) SOLO_LECTURA.push('etapasConfig');
} catch (e) {}

const ETA_DEF = { activo: false, etapas: { E: true, R: true, P: true, S: true, X: true, V: true, G: true }, ven: true, jef: true, ger: true, con: true, extra: 'cjibaja@grupomg.pe' };
const ETA_INFO = {
  E: { n: 'Entrega de files (Comercial)', ven: '¡Gracias por tu esfuerzo en este cierre! 🙌 Si te falta entregar algún file, entrégalo hoy a Contratos y avísanos por correo o WhatsApp: así tu venta entra a revisión sin demoras.', equipo: 'Cerró la entrega de files. Así va cada equipo:' },
  R: { n: 'Revisión de files (Contratos)', ven: 'Contratos ya revisó los files. 🔎 Muy pronto verás tus observaciones en el portal: ¡atento para subsanar rápido!', equipo: 'Contratos terminó de revisar los files. Así va cada equipo:' },
  P: { n: 'Contratos presenta revisión', ven: '¡Ya puedes ver tus observaciones en el portal! 📋 Mientras antes subsanes, antes queda lista tu venta. ¡Tú puedes!', equipo: 'Contratos presentó la revisión. Así quedó cada equipo:' },
  S: { n: 'Comercial subsana', ven: '¡Último empujón! 💪 Si algo te falta, súbelo por el portal y avísanos por correo o WhatsApp antes del cierre de «Comercial presenta subsanados».', equipo: 'Terminaron los días para subsanar. Así va cada equipo:' },
  X: { n: 'Comercial presenta subsanados', ven: 'Se cerró el plazo para presentar subsanados. ⏰ Si algo quedó pendiente, ¡aún se puede regularizar!: súbelo lo antes posible por el portal y pide habilitación desde el expediente.', equipo: 'Venció el plazo para presentar subsanados. Así quedó cada equipo:' },
  V: { n: 'Verificación de subsanaciones', ven: 'Contratos verificó tus subsanaciones. ✅ Si alguna venta sigue observada, ciérrala hoy y deja tu cierre al 100%.', equipo: 'Contratos terminó de verificar las subsanaciones. Así quedó cada equipo:' },
  G: { n: 'Presentación a gerencia', ven: '¡Gracias por tu trabajo en este cierre! 🎉 Cada venta completa suma para ti y para todo el equipo. ¡Vamos con todo por el siguiente! 🚀', equipo: 'Se presentó el resultado del cierre a gerencia. Así cerró cada equipo:' }
};
const ETA_ORDEN = ['E', 'R', 'P', 'S', 'X', 'V', 'G'];
function etaCod_(t) { t = norm_(t); return /FERIADO/.test(t) ? 'F' : /ENTREGA/.test(t) ? 'E' : /REVISION DE FILES/.test(t) ? 'R' : /CONTRATOS PRESENTA/.test(t) ? 'P' : /PRESENTA SUBSANADOS/.test(t) ? 'X' : /SUBSANA/.test(t) && !/VERIFICACION/.test(t) ? 'S' : /VERIFICACION/.test(t) ? 'V' : /GERENCIA/.test(t) ? 'G' : ''; }
function etaCfg_() {
  let c = {}; try { c = JSON.parse(PropertiesService.getScriptProperties().getProperty('ETAPAS_CFG') || '{}'); } catch (e) {}
  const r = Object.assign({}, ETA_DEF, c); r.etapas = Object.assign({}, ETA_DEF.etapas, c.etapas || {}); return r;
}
const etaHm_ = (d, h) => { const p = String(h || '').match(/^(\d{1,2}):(\d{2})/), x = new Date(d.getTime()); if (p) x.setHours(+p[1], +p[2], 0, 0); else x.setHours(23, 59, 0, 0); return x; };
const etaFecha_ = d => Utilities.formatDate(d, 'America/Lima', 'dd/MM/yyyy') + (Utilities.formatDate(d, 'America/Lima', 'HH:mm') !== '23:59' ? ' ' + Utilities.formatDate(d, 'America/Lima', 'h:mm a').toLowerCase() : '');
/** Etapas del calendario por cierre: [{ cierre, cod, ini, fin, hora }] (una por cierre y etapa; fin = último día a la hora límite). */
function etaCalendario_() {
  const h = ss_().getSheetByName('CALENDARIO'), n = h ? h.getLastRow() : 0, m = {}; if (n < 2) return [];
  h.getRange(2, 1, n - 1, 4).getValues().forEach(r => {
    const cod = etaCod_(r[2]); if (!cod || cod === 'F' || !(r[1] instanceof Date) || !String(r[0]).trim()) return;
    const k = norm_(r[0]) + '|' + cod, ini = new Date(r[1]); ini.setHours(0, 0, 0, 0);
    const fin = etaHm_(r[1], r[3] instanceof Date ? Utilities.formatDate(r[3], 'America/Lima', 'HH:mm') : r[3]);
    if (!m[k]) m[k] = { cierre: norm_(r[0]), cod: cod, ini: ini, fin: fin };
    else { if (ini < m[k].ini) m[k].ini = ini; if (fin > m[k].fin) m[k].fin = fin; }
  });
  return Object.keys(m).map(k => m[k]).sort((a, b) => a.fin - b.fin);
}
/** Qué sigue después de la etapa e en el mismo cierre. */
function etaSigue_(cal, e) {
  const s = cal.filter(x => x.cierre === e.cierre && ETA_ORDEN.indexOf(x.cod) > ETA_ORDEN.indexOf(e.cod)).sort((a, b) => ETA_ORDEN.indexOf(a.cod) - ETA_ORDEN.indexOf(b.cod))[0];
  if (!s) return '';
  const ini = Utilities.formatDate(s.ini, 'America/Lima', 'dd/MM'), fin = etaFecha_(s.fin);
  return '➡️ <b>Sigue: ' + aviEsc_(ETA_INFO[s.cod].n) + '</b> · ' + (ini === Utilities.formatDate(s.fin, 'America/Lima', 'dd/MM') ? fin : 'del ' + ini + ' al ' + fin)
    + (s.cod === 'S' || s.cod === 'X' ? (() => { const x = cal.find(y => y.cierre === e.cierre && y.cod === 'X'); return x && s.cod !== 'X' ? '<br>⏰ Comercial presenta subsanados hasta el <b>' + etaFecha_(x.fin) + '</b>' : ''; })() : '');
}

/* ---------- correos ---------- */
const etaCuenta_ = l => { const c = k => l.filter(x => norm_(x.estado) === k).length; return { n: l.length, ok: c('COMPLETO'), obs: c('OBSERVADO'), sub: c('SUBSANADO'), pen: c('PENDIENTE') }; };
function etaCuadro_(L) {
  const m = {}; L.forEach(x => { if (x.jefe && !/vigencia/i.test(x.jefe)) (m[x.jefe] = m[x.jefe] || []).push(x); });
  const t = Object.keys(m).map(j => { const a = m[j], ok = a.filter(x => norm_(x.estado) === 'COMPLETO').length; return { j: j, n: a.length, ok: ok, pc: a.length ? Math.round(ok / a.length * 100) : 0, ps: a.filter(x => x.pend.length).length }; }).sort((a, b) => b.pc - a.pc || b.n - a.n);
  if (!t.length) return '';
  const td = 'padding:7px 8px;border-bottom:1px solid #E3E7EE';
  return (t[0].pc ? '<p style="font-size:15px">🏆 <b>Mejor avance: Equipo ' + aviEsc_(aviCap_(t[0].j)) + '</b> con ' + t[0].pc + '% de ventas completas. ¡Felicitaciones!</p>' : '')
    + '<table style="border-collapse:collapse;width:100%;max-width:620px"><tr style="background:#0C1A3D;color:#fff"><th style="padding:7px 8px;text-align:left">Equipo</th><th style="padding:7px 8px">Avance</th><th style="padding:7px 8px">Completas</th><th style="padding:7px 8px">Por subsanar</th></tr>'
    + t.map(x => '<tr><td style="' + td + '"><b>' + aviEsc_(aviCap_(x.j)) + '</b></td><td style="' + td + ';text-align:center;color:' + (x.pc >= 70 ? '#1E8E3E' : x.pc >= 40 ? '#B54708' : '#B42318') + '"><b>' + x.pc + '%</b></td><td style="' + td + ';text-align:center">' + x.ok + '/' + x.n + '</td><td style="' + td + ';text-align:center">' + (x.ps || '✓') + '</td></tr>').join('') + '</table>';
}
/** Un correo de etapa para un público. L = ventas del cierre que le tocan. */
function etaCorreo_(cfgA, cal, e, pub, nombre, L) {
  const inf = ETA_INFO[e.cod], ob = L.filter(resConObs_), cierre = aviCap_(e.cierre), saludo = pub === 'CON' ? 'equipo de Contratos y Cobranzas' : aviEsc_(aviCap_(String(nombre).split(' ')[0]));
  const tit = { VEN: '👤 ' + String(nombre).toUpperCase(), JEFE: '', GER: '🏢 TODAS LAS VENTAS', CON: '📋 TODAS LAS VENTAS' }[pub];
  const banda = '<table role="presentation" style="width:100%;max-width:760px;border-collapse:collapse;margin:0 0 12px"><tr><td style="background:#0C1A3D;color:#fff;border-radius:10px;padding:14px 16px;font-family:Arial,sans-serif">'
    + '<div style="font-size:12px;opacity:.8">📅 Calendario de revisiones · Cierre ' + aviEsc_(cierre) + '</div><div style="font-size:18px;font-weight:bold;margin-top:4px">🏁 Terminó: ' + aviEsc_(inf.n) + '</div>'
    + '<div style="font-size:13px;margin-top:4px;opacity:.9">' + aviEsc_(etaFecha_(e.fin)) + '</div></td></tr></table>';
  const sig = etaSigue_(cal, e), persona = pub === 'VEN' || pub === 'JEFE', pend = ob.filter(x => x.pend.length);
  const feliz = L.length && !pend.length && ETA_ORDEN.indexOf(e.cod) >= 2 ? '<p style="background:#E9F7EE;border-radius:8px;padding:10px 12px;font-size:15px">🎉 <b>¡Felicitaciones!</b> ' + (pub === 'VEN' ? 'No tienes observaciones pendientes en este cierre.' : pub === 'JEFE' ? 'Tu equipo no tiene observaciones pendientes en este cierre.' : 'No hay observaciones pendientes en este cierre.') + ' ¡Excelente trabajo! 👏</p>' : '';
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F2937;max-width:820px">' + banda
    + '<p>Hola ' + saludo + ',</p><p style="font-size:15px">' + aviEsc_(persona ? inf.ven : inf.equipo.replace(/ Así .*$/, '')) + '</p>'
    + (sig ? '<p style="background:#EEF3FF;border-radius:8px;padding:10px 12px">' + sig + '</p>' : '')
    + feliz + (['P', 'S', 'X', 'V'].indexOf(e.cod) >= 0 && pend.length ? resMotiva_(ob, pub === 'CON' ? 'GER' : pub, cfgA) : '')
    + (L.length ? aviTarjeta_(nombre, e.cierre, L, tit || undefined) : '<p>No hay ventas de este cierre.</p>')
    + (persona ? (ob.length ? '<h3 style="margin:14px 0 6px">' + (pub === 'VEN' ? 'Tus ventas por subsanar' : 'Ventas de tu equipo por subsanar') + ' (' + ob.length + ')</h3>' + resTabla_(ob) : '')
      : '<h3 style="margin:14px 0 6px">' + aviEsc_(inf.equipo.replace(/^.*?\. /, '')) + '</h3>' + etaCuadro_(L))
    + (L.length ? '<p style="color:#475467">📎 Todo el detalle está en los adjuntos: <b>Excel</b> con las ventas del cierre' + (ob.length ? ' y <b>PDF</b> con cada observación' : '') + '.</p>' : '') + resPie_(cfgA);
  const k = etaCuenta_(L);
  const asunto = '🏁 Terminó «' + inf.n + '» · Cierre ' + cierre + ' · ' + (pub === 'VEN' ? aviCap_(nombre) + ' · ' : pub === 'JEFE' ? 'Equipo ' + aviCap_(nombre) + ' · ' : '') + k.ok + '/' + k.n + ' completas' + (ob.length ? ' · ' + ob.filter(x => x.pend.length).length + ' por subsanar' : '');
  const arch = (pub === 'VEN' ? aviCap_(nombre) : pub === 'JEFE' ? 'Equipo ' + aviCap_(nombre) : 'Todas las ventas') + ' - Cierre ' + cierre;
  const adj = () => { if (!L.length) return []; const a = [resExcel_(arch, 'Cierre ' + cierre + ' · ' + arch, L, pub === 'VEN' ? [['Proyecto', 'proyecto']] : pub === 'JEFE' ? [['Vendedor', 'vendedor'], ['Proyecto', 'proyecto']] : [['Jefe de ventas', 'jefe'], ['Vendedor', 'vendedor'], ['Proyecto', 'proyecto']])];
    if (ob.length) try { const pv = resPorVen_(ob); a.push(resPdf_('Observaciones ' + arch, 'Observaciones · ' + arch + ' · tras «' + inf.n + '»', pub === 'VEN' ? [{ ventas: ob }] : Object.keys(pv).sort().map(v => ({ h: '👤 ' + aviEsc_(v) + (pub !== 'JEFE' ? ' <small style="color:#667085">· ' + aviEsc_(pv[v][0].jefe) + '</small>' : '') + ' · ' + pv[v].length, ventas: pv[v] })))); } catch (z) {}
    return a; };
  return { asunto: asunto, html: html, texto: inf.ven + '\n' + (sig ? sig.replace(/<[^>]+>/g, '') + '\n' : '') + resMotivaTxt_(ob) + cfgA.portal, adj: adj, exps: ob.map(x => x.id) };
}
/** Todos los correos de una etapa terminada: [{ pub, nombre, para, ...correo }] */
function etaArmar_(c, cfgA, cal, e, B) {
  const L = B.filter(x => aviMesK_(x.mes) === aviMesK_(e.cierre)), m = aviCorreos_(), out = [];
  const h = ss_().getSheetByName(HOJA_ACCESO), n = h.getLastRow(), acc = n >= 2 ? h.getRange(2, 1, n - 1, 6).getValues().filter(r => norm_(r[5]) === 'SI') : [];
  const porRol = roles => acc.filter(r => roles.indexOf(norm_(r[2])) >= 0).map(r => ({ nombre: txt_(r[0]), correo: aviMails_(r[1])[0] || '' }));
  const add = (pub, nombre, para, l) => out.push(Object.assign({ pub: pub, nombre: nombre, para: para }, etaCorreo_(cfgA, cal, e, pub, nombre, l)));
  if (c.ven) [...new Set(L.map(x => x.vendedor).filter(Boolean))].sort().forEach(v => add('VEN', v, m[norm_(v)] || '', L.filter(x => norm_(x.vendedor) === norm_(v))));
  if (c.jef) [...new Set(L.map(x => x.jefe).filter(j => j && !/vigencia/i.test(j)))].sort().forEach(j => add('JEFE', j, m[norm_(j)] || '', L.filter(x => norm_(x.jefe) === norm_(j))));
  if (c.ger) porRol(['GERENTE', 'ASISTENTE COMERCIAL']).forEach(p => add('GER', p.nombre, p.correo, L));
  if (c.con) { const con = porRol(['ADMIN', 'ASISTENTE', 'CUMPLIMIENTO']).map(p => p.correo).concat(aviMails_(c.extra)).filter(Boolean);
    const u = [...new Set(con.map(x => x.toLowerCase()))]; add('CON', 'Contratos y Cobranzas', u.join(','), L); }
  return out;
}
/** Tarea de cada hora: envía las alertas de las etapas que terminaron en las últimas 36 horas (una vez por persona). */
function etapasTick() {
  const c = etaCfg_(); if (!c.activo) return;
  const t0 = Date.now(), ahora = new Date(), cal = etaCalendario_(), listas = cal.filter(e => c.etapas[e.cod] && e.fin <= ahora && ahora - e.fin < 36 * 36e5);
  if (!listas.length) return;
  const hechos = aviHechos_(), cfgA = aviCfg_(), B = aviBase_(ahora), hoja = aviHoja_();
  for (let i = 0; i < listas.length; i++) {
    const e = listas[i], base = 'ETAPA|' + e.cierre + '|' + e.cod + '|'; if (hechos[base + 'FIN']) continue;
    const l = etaArmar_(c, cfgA, cal, e, B); let corte = false;
    for (let j = 0; j < l.length; j++) {
      const x = l[j], clave = base + x.pub + '|' + norm_(x.nombre); if (hechos[clave]) continue;
      if (Date.now() - t0 > 270000) { corte = true; break; }   // la próxima hora sigue con los que faltan
      let res = 'ENVIADO';
      if (!x.para) res = 'SIN CORREO';
      else try { if (MailApp.getRemainingDailyQuota() < x.para.split(',').length) res = 'SIN CUOTA (límite diario de Gmail)'; else MailApp.sendEmail({ to: x.para, subject: x.asunto, htmlBody: x.html, body: x.texto, attachments: x.adj(), name: 'Contratos y Cobranzas MG' }); }
      catch (err) { res = 'ERROR: ' + err.message; }
      hoja.getRange(hoja.getLastRow() + 1, 1, 1, AVI_HDR.length).setValues([[new Date(), 'ETAPA ' + e.cod + ' · ' + x.pub, x.nombre, x.para, '', x.exps.join(', '), x.asunto, res, res === 'ENVIADO' || res === 'SIN CORREO' ? clave : '']]);
      if (res === 'SIN CORREO') hechos[clave] = 1;
    }
    if (corte) return;
    hoja.getRange(hoja.getLastRow() + 1, 1, 1, AVI_HDR.length).setValues([[new Date(), 'ETAPA ' + e.cod, '', '', '', '', 'Alertas de «' + ETA_INFO[e.cod].n + '» · ' + aviCap_(e.cierre) + ' completas', 'ENVIADO', base + 'FIN']]);
  }
}

/* ---------- portal (solo administración) ---------- */
function etapasConfig(token) {
  const u = sesion_(token); aviAdmin_(u);
  const c = etaCfg_(), ahora = new Date(), cal = etaCalendario_();
  const ult = cal.filter(e => e.fin <= ahora).slice(-1)[0], prox = cal.filter(e => e.fin > ahora)[0];
  const tarea = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'etapasTick');
  const f = e => e ? { etapa: ETA_INFO[e.cod].n, cierre: aviCap_(e.cierre), fin: etaFecha_(e.fin) } : null;
  return { cfg: c, tarea: tarea, ultima: f(ult), proxima: f(prox), nombres: ETA_ORDEN.map(k => [k, ETA_INFO[k].n]) };
}
function etapasGuardar(token, d) {
  const u = sesion_(token); aviAdmin_(u); d = d || {};
  const et = {}; ETA_ORDEN.forEach(k => et[k] = !!(d.etapas && d.etapas[k]));
  const c = { activo: !!d.activo, etapas: et, ven: !!d.ven, jef: !!d.jef, ger: !!d.ger, con: !!d.con, extra: aviMails_(d.extra).join(', ') };
  PropertiesService.getScriptProperties().setProperty('ETAPAS_CFG', JSON.stringify(c));
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'etapasTick').forEach(t => ScriptApp.deleteTrigger(t));
  if (c.activo) ScriptApp.newTrigger('etapasTick').timeBased().everyHours(1).create();
  log_(u.nombre, 'AVISOS_ETAPAS', (c.activo ? 'activadas' : 'desactivadas') + ' · ' + ETA_ORDEN.filter(k => et[k]).join('') + ' · extra ' + (c.extra || '—'));
  return etapasConfig(token);
}
/** Prueba: arma las alertas de la ÚLTIMA etapa terminada (o la indicada) y envía a "para" una muestra de cada público. */
function etapasPrueba(token, cod, op) {
  const u = sesion_(token); aviAdmin_(u);
  const cf = aviCfg_(), o = op && typeof op === 'object' ? op : { ambos: cf.pruebaAmbos, otro: cf.pruebaOtro };
  const base = aviMails_(u.correo)[0] || aviMails_(cf.copia)[0]; if (!base) throw new Error('Tu usuario no tiene correo en Accesos.');
  const para = [...new Set([base].concat(o.ambos ? aviMails_(o.otro) : []).map(x => x.toLowerCase()))].join(',');
  const c = Object.assign(etaCfg_(), { ven: true, jef: true, ger: true, con: true }), ahora = new Date(), cal = etaCalendario_();
  const e = cod ? cal.filter(x => x.cod === cod && x.fin <= ahora).slice(-1)[0] : cal.filter(x => x.fin <= ahora).slice(-1)[0];
  if (!e) throw new Error('Todavía no terminó ninguna etapa' + (cod ? ' de ese tipo' : '') + ' en el calendario.');
  const l = etaArmar_(c, cf, cal, e, aviBase_(ahora)), mues = [];
  ['VEN', 'JEFE', 'GER', 'CON'].forEach(p => { const a = l.filter(x => x.pub === p).sort((x, y) => y.exps.length - x.exps.length)[0]; if (a) mues.push(a); });
  mues.forEach(x => MailApp.sendEmail({ to: para, subject: '[PRUEBA] ' + x.asunto, htmlBody: '<p style="background:#EEF1F7;padding:8px;font-family:Arial;font-size:13px">Prueba (' + ({ VEN: 'vendedor', JEFE: 'jefe de ventas', GER: 'gerencia / asistente comercial', CON: 'Contratos' }[x.pub]) + '): este correo saldría a <b>' + aviEsc_(x.para || '(sin correo: ' + x.nombre + ' no tiene correo en Accesos)') + '</b>. En total esta etapa enviaría ' + l.length + ' correos.</p>' + x.html, body: x.texto, attachments: x.adj(), name: 'Contratos y Cobranzas MG' }));
  return { para: para, etapa: ETA_INFO[e.cod].n + ' · ' + aviCap_(e.cierre), enviados: mues.length, total: l.length };
}
