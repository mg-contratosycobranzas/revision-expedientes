/**
 * 🔍 AVISO AUTOMÁTICO CUANDO SE REVISA UNA VENTA (Cierre y SBS)
 * Cada 5 minutos mira CONTROL DE REVISIONES y detecta las ventas cuyo estado de CIERRE o de SBS pasó a
 * APROBADO u OBSERVADO (o cambió su observación). Cuando la venta lleva unos minutos sin más cambios
 * (para que la revisora termine de escribir), envía UN correo por vendedor, área y cierre con todas sus ventas revisadas:
 *   Para: el vendedor · CC: copias fijas (administración, asistentes, asistente comercial) y, si se activa, su jefe.
 *   ▸ Venta que vuelve a revisarse (después de subsanar): se avisa al momento.
 *   ▸ Primera revisión de Cierre de las ventas de un cierre: espera a «Contratos presenta revisión» del CALENDARIO
 *     y llega junta (todas las ventas del vendedor de ese cierre en un solo correo).
 * Si el vendedor ya tiene todas las ventas de su cierre revisadas, el correo lo dice y adjunta Excel (+ PDF si hay observaciones).
 * Al activarlo por primera vez toma una "foto" del estado actual (hoja REVISION_FOTO, oculta): solo avisa cambios posteriores.
 * Cada envío queda en AVISOS_CORREO. Configuración propia (REVISADOS_CFG) desde el portal, 📧 Avisos por correo.
 */
try {
  ['revisadosConfig', 'revisadosGuardar', 'revisadosPrueba'].forEach(f => { if (API_PUBLICA.indexOf(f) < 0) API_PUBLICA.push(f); });
  if (SOLO_LECTURA.indexOf('revisadosConfig') < 0) SOLO_LECTURA.push('revisadosConfig');
} catch (e) {}

const RVS_DEF = { activo: false, cierre: true, sbs: true, jefe: false, esperaP: true, minutos: 10,
  cc: 'mvalles@grupomg.pe, rmurga@grupomg.pe, msandoval@grupomg.pe, lrosales@grupomg.pe' };
const RVS_HOJA = 'REVISION_FOTO', RVS_HDR = ['EXP', 'Área', 'Firma', 'Estado', 'Pendiente desde', 'Primera revisión', 'Mes'];
const RVS_OK = ['APROBADO', 'OBSERVADO'];
function rvsCfg_() {
  let c = {}; try { c = JSON.parse(PropertiesService.getScriptProperties().getProperty('REVISADOS_CFG') || '{}'); } catch (e) {}
  return Object.assign({}, RVS_DEF, c);
}
function rvsHoja_() {
  const ss = ss_(); let h = ss.getSheetByName(RVS_HOJA);
  if (!h) { h = ss.insertSheet(RVS_HOJA); h.getRange(1, 1, 1, RVS_HDR.length).setValues([RVS_HDR]).setFontWeight('bold'); h.setFrozenRows(1); try { h.hideSheet(); } catch (e) {} }
  return h;
}
function rvsFotoLee_() {
  const h = rvsHoja_(), n = h.getLastRow(), m = {}; if (n < 2) return m;
  h.getRange(2, 1, n - 1, RVS_HDR.length).getValues().forEach(r => { m[r[0] + '|' + r[1]] = { firma: String(r[2]), est: String(r[3]), desde: r[4] instanceof Date ? r[4] : null, primera: r[5] === true || r[5] === 'SI', mes: String(r[6] || '') }; });
  return m;
}
function rvsFotoGuarda_(m) {
  const h = rvsHoja_(), filas = Object.keys(m).sort().map(k => { const p = k.split('|'), x = m[k]; return [p[0], p[1], x.firma, x.est, x.desde || '', x.primera ? 'SI' : '', x.mes || '']; });
  if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, RVS_HDR.length).clearContent();
  if (filas.length) h.getRange(2, 1, filas.length, RVS_HDR.length).setValues(filas);
}
const rvsAreas_ = c => [c.cierre ? 'CIERRE' : '', c.sbs ? 'SBS' : ''].filter(Boolean);
const rvsEst_ = (x, a) => norm_(a === 'SBS' ? x.sbs : x.ctr);
const rvsFirma_ = (x, a) => rvsEst_(x, a) + '|' + norm_(a === 'SBS' ? x.obsSbs : x.obsCtr);
/** Fecha y hora en que termina «Contratos presenta revisión» de ese cierre (o null si no está en el calendario). */
function rvsPresenta_(cal, mes) { const e = cal.filter(y => y.cod === 'P' && aviMesK_(y.cierre) === aviMesK_(mes))[0]; return e ? e.fin : null; }

/** Compara el estado actual con la foto; devuelve la foto nueva y las ventas listas para avisar. */
let RVS_FEL_ = null; const rvsFel_ = () => RVS_FEL_ === null ? (RVS_FEL_ = typeof felCfg_ === 'function' && !!felCfg_().activo) : RVS_FEL_;
function rvsDetecta_(c, B, foto, ahora, cal) {
  const nueva = {}, listas = [], espera = Math.max(1, Number(c.minutos) || 10) * 6e4;
  B.forEach(x => rvsAreas_(c).forEach(a => {
    const k = x.id + '|' + a, est = rvsEst_(x, a), firma = rvsFirma_(x, a), ant = foto[k], rev = RVS_OK.indexOf(est) >= 0;
    let f = ant ? Object.assign({}, ant) : { firma: firma, est: est, desde: null, primera: false, mes: x.mes };
    if (ant && ant.firma !== firma) {
      if (rev) f = { firma: firma, est: est, desde: ahora, primera: ant.desde ? ant.primera : RVS_OK.indexOf(ant.est) < 0, mes: x.mes };
      else f = { firma: firma, est: est, desde: null, primera: false, mes: x.mes };
    }
    if (!ant && rev && Object.keys(foto).length) f = { firma: firma, est: est, desde: ahora, primera: true, mes: x.mes };   // venta nueva ya revisada
    f.mes = x.mes; nueva[k] = f;
    if (!f.desde || !rev || ahora - f.desde < espera) return;
    if (a === 'CIERRE' && f.primera && c.esperaP) { const p = rvsPresenta_(cal, x.mes); if (p && ahora < p) return; }
    // 🎉 si la venta quedó COMPLETA y la felicitación automática está activa, la felicitación reemplaza este aviso
    if (est === 'APROBADO' && norm_(x.estado) === 'COMPLETO' && rvsFel_()) { f.desde = null; f.primera = false; return; }
    listas.push({ k: k, area: a, x: x });
  }));
  return { foto: nueva, listas: listas };
}

/** Un correo por vendedor + área + cierre. */
function rvsArmar_(c, cfgA, listas, B, m) {
  const g = {}, out = [];
  listas.forEach(l => { const k = norm_(l.x.vendedor || '—') + '|' + l.area + '|' + aviMesK_(l.x.mes); (g[k] = g[k] || []).push(l); });
  Object.keys(g).sort().forEach(k => {
    const ls = g[k], a = ls[0].area, v = ls[0].x.vendedor || '—', mes = ls[0].x.mes, xs = ls.map(l => l.x);
    const todas = B.filter(y => norm_(y.vendedor) === norm_(v) && aviMesK_(y.mes) === aviMesK_(mes));
    const completo = todas.length && todas.every(y => RVS_OK.indexOf(rvsEst_(y, a)) >= 0);
    const jefe = c.jefe ? (m[norm_(xs[0].jefe)] || '') : '';
    out.push(Object.assign({ nombre: v, area: a, mes: mes, keys: ls.map(l => l.k), exps: xs.map(y => y.id), para: m[norm_(v)] || '',
      cc: [...new Set(aviMails_(c.cc).concat(jefe ? [jefe] : []).map(y => y.toLowerCase()))] }, rvsCorreo_(cfgA, a, v, mes, xs, todas, completo)));
  });
  return out;
}
function rvsCorreo_(cfgA, a, v, mes, xs, todas, completo) {
  const tit = a === 'SBS' ? 'Revisión SBS' : 'Revisión de Cierre', nom = aviCap_(v), ico = a === 'SBS' ? '🏦' : '🔍';
  const obs = xs.filter(y => rvsEst_(y, a) === 'OBSERVADO'), ok = xs.length - obs.length, s = n => n === 1 ? '' : 's';
  const pts = y => y.pend.filter(p => p.area === a), enRev = y => y.rev.filter(p => p.area === a);
  const tarjeta = y => {
    const o = rvsEst_(y, a) === 'OBSERVADO', p = pts(y), r = enRev(y), col = o ? '#B42318' : '#067647';
    return '<table role="presentation" style="width:100%;border-collapse:collapse;margin:8px 0"><tr><td style="border:1px solid #E4E7EC;border-left:5px solid ' + col + ';border-radius:10px;padding:10px 14px;background:' + (o ? '#FEF3F2' : '#ECFDF3') + ';font-family:Arial,sans-serif">'
      + '<div style="font-weight:bold;font-size:15px">' + (o ? '🔴 ' : '🟢 ') + aviEsc_(y.cliente) + '</div><div style="color:#475467;font-size:13px">' + aviEsc_(aviSub_(y)) + '</div>'
      + '<div style="margin-top:6px;font-weight:bold;color:' + col + '">' + (o ? 'Observada · ' + (p.length || 1) + ' punto' + s(p.length || 1) + ' por subsanar' : '¡Aprobada! 🎉') + '</div>'
      + (o && p.length ? '<ul style="margin:6px 0 0 18px;padding:0">' + p.map(q => '<li>' + aviEsc_(q.punto.replace(/^[-–•\s]+/, '')) + '</li>').join('') + '</ul>' : '')
      + (o && r.length ? '<div style="color:#B54708;font-size:13px;margin-top:4px">🕓 ' + r.length + ' punto' + s(r.length) + ' ya enviado' + s(r.length) + ', en revisión de Contratos</div>' : '')
      + '</td></tr></table>';
  };
  const msg = !obs.length ? '¡Excelente trabajo! 🙌 ' + (xs.length > 1 ? 'Tus ventas revisadas salieron aprobadas.' : 'Tu venta salió aprobada.') + ' ¡Sigue así!'
    : '¡Ya tienes tu revisión! 💪 Revisa lo que falta, subsánalo desde el <a href="' + aviEsc_(cfgA.portal) + '">portal</a> (marca los puntos y adjunta el sustento) y avísanos por <b>correo</b> y/o <b>WhatsApp</b>. ¡Mientras antes, mejor!';
  const lim = obs.map(y => y.lim).filter(Boolean).sort((p, q) => p - q)[0];
  const okT = todas.filter(y => rvsEst_(y, a) === 'APROBADO').length;
  const resumen = '<table role="presentation" style="width:100%;border-collapse:collapse;margin:12px 0"><tr><td style="background:#F8FAFC;border:1px solid #E4E7EC;border-radius:10px;padding:10px 14px;font-family:Arial,sans-serif;font-size:14px">'
    + '📅 <b>Tu cierre ' + aviEsc_(aviCap_(mes)) + '</b> · ' + todas.length + ' venta' + s(todas.length) + ': 🟢 ' + okT + ' aprobada' + s(okT) + ' · 🔴 ' + todas.filter(y => rvsEst_(y, a) === 'OBSERVADO').length + ' observada' + s(todas.filter(y => rvsEst_(y, a) === 'OBSERVADO').length)
    + (completo ? '<br>✅ <b>Ya se revisaron todas tus ventas de este cierre.</b>' + (okT === todas.length ? ' ¡Cierre perfecto! 🏆' : '') + ' 📎 Te adjuntamos el Excel' + (todas.some(resConObs_) ? ' y el PDF de observaciones.' : '.') : '<br>🕓 Faltan revisar ' + (todas.length - todas.filter(y => RVS_OK.indexOf(rvsEst_(y, a)) >= 0).length) + '.')
    + '</td></tr></table>';
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F2937;max-width:720px">'
    + '<table role="presentation" style="width:100%;border-collapse:collapse"><tr><td style="background:#0B1B3F;color:#fff;border-radius:12px;padding:14px 18px;font-family:Arial,sans-serif"><div style="font-size:12px;opacity:.8">' + tit + ' · Cierre ' + aviEsc_(aviCap_(mes)) + '</div><div style="font-size:19px;font-weight:bold;margin-top:4px">' + ico + ' ' + (completo ? 'Revisión de tu cierre lista' : 'Revisamos ' + xs.length + ' de tus ventas') + '</div></td></tr></table>'
    + '<p>Hola ' + aviEsc_(aviCap_(String(v).split(' ')[0])) + ',</p><p>' + msg + '</p>'
    + xs.map(tarjeta).join('')
    + (lim ? '<p style="background:#EEF4FF;border-radius:8px;padding:10px 12px">⏰ <b>Plazo para subsanar:</b> ' + aviEsc_(fmtPlazo_(lim)) + '</p>' : '')
    + resumen
    + '<p><a href="' + aviEsc_(cfgA.portal) + '" style="background:#0B1B3F;color:#fff;padding:10px 16px;border-radius:8px;text-decoration:none;font-weight:bold;display:inline-block">Abrir el Cuadro de Revisiones</a></p>'
    + '<p style="color:#667;font-size:12px">Aviso automático de Contratos y Cobranzas · Grupo MG.</p></div>';
  const asunto = (obs.length ? '📋 ' : '✅ ') + (completo ? (a === 'SBS' ? 'Revisión SBS' : 'Revisión') + ' de todo tu cierre ' + aviCap_(mes) + ' lista' : tit + ' lista') + ' · ' + nom + ' · ' + [ok ? ok + ' aprobada' + s(ok) : '', obs.length ? obs.length + ' por subsanar' : ''].filter(Boolean).join(' · ');
  const texto = 'Hola ' + nom + ',\n' + tit + ' · Cierre ' + aviCap_(mes) + '\n\n' + xs.map(y => (rvsEst_(y, a) === 'OBSERVADO' ? '🔴 ' : '🟢 ') + y.cliente + ' (' + aviSub_(y) + ')' + (pts(y).length ? '\n   - ' + pts(y).map(q => q.punto).join('\n   - ') : '')).join('\n')
    + (lim ? '\n\nPlazo para subsanar: ' + fmtPlazo_(lim) : '') + '\n\n' + cfgA.portal;
  const arch = nom + ' - ' + aviCap_(mes);
  return { asunto: asunto, html: html, texto: texto, completo: completo,
    adj: () => { if (!completo) return []; const r = [resExcel_(arch, 'Ventas de ' + nom + ' · ' + aviCap_(mes), todas, [['Proyecto', 'proyecto']])]; const ob = todas.filter(resConObs_);
      if (ob.length) try { r.push(resPdf_('Observaciones ' + arch, 'Observaciones pendientes · ' + nom, [{ tarjeta: aviTarjeta_(v, mes, todas, '👤 ' + String(v).toUpperCase()), ventas: ob }])); } catch (z) {}
      return r; } };
}

/** Tarea cada 5 minutos. */
function revisadosTick() {
  const c = rvsCfg_(); if (!c.activo) return;
  // candado propio (no el general del motor, para no bloquear lo que se guarda desde el portal)
  const cache = CacheService.getScriptCache(); if (cache.get('RVS_CORRE')) return; cache.put('RVS_CORRE', '1', 360);
  try {
    const t0 = Date.now(), ahora = new Date(), B = aviBase_(ahora), foto = rvsFotoLee_();
    if (!Object.keys(foto).length) { rvsFotoGuarda_(rvsDetecta_(c, B, {}, ahora, []).foto); return; }   // primera vez: solo la foto
    const d = rvsDetecta_(c, B, foto, ahora, etaCalendario_());
    if (d.listas.length) {
      const cfgA = aviCfg_(), m = aviCorreos_(), hoja = aviHoja_(), l = rvsArmar_(c, cfgA, d.listas, B, m);
      for (let i = 0; i < l.length; i++) {
        const e = l[i]; if (Date.now() - t0 > 240000) break;   // los que faltan salen en la próxima vuelta
        let para = e.para, cc = e.cc.filter(y => y !== para), res = 'ENVIADO';
        if (!para) { para = cc.join(','); cc = []; }
        if (!para) res = 'SIN CORREO';
        else try { if (MailApp.getRemainingDailyQuota() < 1 + cc.length) break;   // sin cuota: se reintenta en la próxima vuelta, sin anotar nada
          MailApp.sendEmail(aviNR_({ to: para, cc: cc.join(','), subject: e.asunto, htmlBody: e.html, body: e.texto, attachments: e.adj() })); }
        catch (err) { res = 'ERROR: ' + err.message; }
        hoja.getRange(hoja.getLastRow() + 1, 1, 1, AVI_HDR.length).setValues([[new Date(), 'REVISION ' + e.area, e.nombre, para, cc.join(', '), e.exps.join(', '), e.asunto, res + (e.para ? '' : ' (vendedor sin correo: solo copias)'), '']]);
        e.keys.forEach(   // enviado, sin correo o con error: queda anotado una sola vez y no se reintenta
          k => { d.foto[k].desde = null; d.foto[k].primera = false; });
      }
    }
    rvsFotoGuarda_(d.foto);
  } finally { cache.remove('RVS_CORRE'); }
}

/* ---------- portal (solo administración) ---------- */
function revisadosConfig(token) {
  const u = sesion_(token); aviAdmin_(u);
  const c = rvsCfg_(), tarea = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'revisadosTick');
  const f = rvsFotoLee_(), pend = Object.keys(f).filter(k => f[k].desde).length;
  return { cfg: c, tarea: tarea, foto: Object.keys(f).length, pendientes: pend };
}
function revisadosGuardar(token, d) {
  const u = sesion_(token); aviAdmin_(u); d = d || {};
  const c = { activo: !!d.activo, cierre: !!d.cierre, sbs: !!d.sbs, jefe: !!d.jefe, esperaP: !!d.esperaP, minutos: Math.min(60, Math.max(5, Number(d.minutos) || 10)), cc: aviMails_(d.cc).join(', ') };
  PropertiesService.getScriptProperties().setProperty('REVISADOS_CFG', JSON.stringify(c));
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'revisadosTick').forEach(t => ScriptApp.deleteTrigger(t));
  if (c.activo) {
    if (!Object.keys(rvsFotoLee_()).length) rvsFotoGuarda_(rvsDetecta_(c, aviBase_(new Date()), {}, new Date(), []).foto);   // desde ahora: no avisa lo ya revisado
    ScriptApp.newTrigger('revisadosTick').timeBased().everyMinutes(5).create();
  }
  log_(u.nombre, 'AVISOS_REVISION', (c.activo ? 'activados' : 'desactivados') + ' · ' + rvsAreas_(c).join('+') + ' · cc ' + (c.cc || '—') + (c.jefe ? ' · +jefe' : ''));
  return revisadosConfig(token);
}
/** Prueba: arma el aviso del vendedor con más ventas revisadas del último cierre (Cierre y SBS) y lo envía solo a ti. */
function revisadosPrueba(token, op) {
  const u = sesion_(token); aviAdmin_(u);
  const cf = aviCfg_(), o = op && typeof op === 'object' ? op : { ambos: cf.pruebaAmbos, otro: cf.pruebaOtro };
  const base = aviMails_(u.correo)[0] || aviMails_(cf.copia)[0]; if (!base) throw new Error('Tu usuario no tiene correo en Accesos.');
  const para = [...new Set([base].concat(o.ambos ? aviMails_(o.otro) : []).map(x => x.toLowerCase()))].join(',');
  const c = Object.assign(rvsCfg_(), { cierre: true, sbs: true }), B = aviBase_(new Date()), ci = resCierre_(B), m = aviCorreos_(), env = [];
  ['CIERRE', 'SBS'].forEach(a => {
    const L = B.filter(x => aviMesK_(x.mes) === ci.k && RVS_OK.indexOf(rvsEst_(x, a)) >= 0), pv = resPorVen_(L);
    const v = Object.keys(pv).filter(k => pv[k].some(x => rvsEst_(x, a) === 'OBSERVADO')).sort((p, q) => pv[q].length - pv[p].length)[0] || Object.keys(pv)[0]; if (!v) return;
    const e = rvsArmar_(c, cf, pv[v].slice(0, 3).map(x => ({ k: x.id + '|' + a, area: a, x: x })), B, m)[0];
    MailApp.sendEmail(aviNR_({ to: para, subject: '[PRUEBA] ' + e.asunto, htmlBody: '<p style="background:#EEF1F7;padding:8px;font-family:Arial;font-size:13px">Prueba: este aviso saldría a <b>' + aviEsc_(e.para || '(sin correo: ' + e.nombre + ' no tiene correo en Accesos; iría solo a las copias)') + '</b> con copia a <b>' + aviEsc_(e.cc.join(', ')) + '</b>.</p>' + e.html, body: e.texto, attachments: e.adj() }));
    env.push(a);
  });
  if (!env.length) throw new Error('No hay ventas revisadas en el último cierre para armar la prueba.');
  return { para: para, enviados: env.length, areas: env };
}
