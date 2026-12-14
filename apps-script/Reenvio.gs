/**
 * 📥 REENVIARME LO DE HOY — solo administración, desde 📧 Avisos por correo.
 * Te manda a TI (tu correo de Accesos) una copia de los resúmenes que salieron hoy a vendedores, jefes y gerencia
 * (según la hoja AVISOS_CORREO), con su Excel y PDF. Para cuidar el límite diario de Gmail llegan agrupados:
 * hasta 5 personas por correo. Cada PERSONA se reenvía una sola vez por día: si más tarde salen más resúmenes y vuelves
 * a tocar el botón, solo llegan las personas nuevas (nadie se repite ni se salta). Si se acaba el tiempo, vuelve a tocar el botón.
 * El contenido se arma de nuevo con los datos de este momento.
 */
try { if (API_PUBLICA.indexOf('avisosReenviarHoy') < 0) API_PUBLICA.push('avisosReenviarHoy'); } catch (e) {}

function reeHoy_(dia) {
  const h = aviHoja_(), n = h.getLastRow(), o = { 'RESUMEN VENDEDOR': {}, 'RESUMEN JEFE': {}, 'RESUMEN GERENCIA': {} }; if (n < 2) return o;
  const k = Math.min(n - 1, 1500);
  h.getRange(n - k + 1, 1, k, 8).getValues().forEach(r => {
    if (!(r[0] instanceof Date) || aviDia_(r[0]) !== dia || !/^ENVIADO/.test(String(r[7]))) return;
    const t = String(r[1]).replace(/\s*\(enviado ahora\)\s*$/, '').trim(); if (o[t] && r[2]) o[t][norm_(r[2])] = String(r[3] || '');
  });
  return o;
}

function avisosReenviarHoy(token) {
  const u = sesion_(token); aviAdmin_(u);
  const yo = aviMails_(u.correo)[0]; if (!yo) throw new Error('Tu usuario no tiene correo en Accesos.');
  const c = aviCfg_(), ahora = new Date(), dia = aviDia_(ahora), t0 = Date.now(), hechos = aviHechos_(), h = aviHoja_(), hoy = reeHoy_(dia);
  const r = { para: yo, enviados: 0, personas: 0, yaHoy: 0, faltan: 0, nada: false };
  const B = aviBase_(ahora), m = aviCorreos_(), grupos = [];
  const sel = (l, t, f) => l.filter(e => hoy[t][norm_(f(e))] !== undefined);
  const ven = sel(resVendedores_(c, B, m), 'RESUMEN VENDEDOR', e => e.nombre).map(e => ({ nombre: e.nombre, para: hoy['RESUMEN VENDEDOR'][norm_(e.nombre)], e: e, adj: e.adj }));
  const jef = sel(aviJefes_(c, false), 'RESUMEN JEFE', e => e.vendedor).map(e => ({ nombre: e.vendedor, para: hoy['RESUMEN JEFE'][norm_(e.vendedor)], e: e, adj: () => resAdjJefe_(e.vendedor, e.cierre, e.L, e.ci) }));
  const ger = sel(resGerencia_(c, B), 'RESUMEN GERENCIA', e => e.nombre).map(e => ({ nombre: e.nombre, para: hoy['RESUMEN GERENCIA'][norm_(e.nombre)], e: e, adj: e.adj }));
  if (!ven.length && !jef.length && !ger.length) { r.nada = true; return r; }
  const cla = (k, p) => 'REENVIO|' + k + '|' + norm_(p.nombre).replace(/,/g, ' ') + '|' + dia;   // una clave por persona y día
  [['👤 vendedores', 'VEN', ven], ['👨‍💼 jefes de ventas', 'JEF', jef], ['🏢 gerencia y asistente comercial', 'GER', ger]].forEach(([t, k, l0]) => {
    const l = l0.filter(p => { if (hechos[cla(k, p)]) { r.yaHoy++; return false; } return true; });   // las ya reenviadas hoy no se repiten
    for (let i = 0; i < l.length; i += 5) grupos.push({ t: t, k: k, n: Math.floor(i / 5) + 1, de: Math.ceil(l.length / 5), l: l.slice(i, i + 5) });
  });
  for (let g = 0; g < grupos.length; g++) {
    const G = grupos[g], clave = G.l.map(p => cla(G.k, p)).join(',');
    if (Date.now() - t0 > 200000) { r.faltan++; continue; }
    if (MailApp.getRemainingDailyQuota() < 1) throw new Error('Se acabó el límite diario de correos de Gmail. Intenta mañana.');
    const adj = []; G.l.forEach(p => { try { (p.adj() || []).forEach(a => adj.push(a)); } catch (z) {} });
    const asunto = '📥 Copia de lo enviado hoy a ' + G.t.replace(/^\S+\s/, '') + (G.de > 1 ? ' (' + G.n + ' de ' + G.de + ')' : '') + ' · ' + Utilities.formatDate(ahora, 'America/Lima', 'dd/MM/yyyy');
    const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F2937;max-width:820px"><p style="background:#EEF1F7;padding:10px 12px;border-radius:8px"><b>📥 Copia para ti</b> de los resúmenes que salieron hoy a ' + aviEsc_(G.t) + (G.de > 1 ? ' · grupo ' + G.n + ' de ' + G.de : '') + '. Abajo va cada correo tal como lo recibió la persona; los Excel y PDF están adjuntos.</p>'
      + '<table style="border-collapse:collapse;width:100%;margin-bottom:10px"><tr style="background:#0C1A3D;color:#fff"><th style="padding:6px;text-align:left">Persona</th><th style="padding:6px;text-align:left">Se envió a</th><th style="padding:6px;text-align:left">Asunto</th></tr>'
      + G.l.map(p => '<tr><td style="padding:6px;border:1px solid #D9DEE8"><b>' + aviEsc_(p.nombre) + '</b></td><td style="padding:6px;border:1px solid #D9DEE8">' + aviEsc_(p.para) + '</td><td style="padding:6px;border:1px solid #D9DEE8">' + aviEsc_(p.e.asunto) + '</td></tr>').join('') + '</table>'
      + G.l.map(p => '<div style="border-top:3px solid #0C1A3D;margin:18px 0 6px;padding-top:6px;color:#0C1A3D"><b>✉️ ' + aviEsc_(p.nombre) + '</b> · ' + aviEsc_(p.para) + '</div>' + p.e.html).join('') + '</div>';
    let res = 'ENVIADO';
    try { MailApp.sendEmail(aviNR_({ to: yo, subject: asunto, htmlBody: html, body: 'Copia de lo enviado hoy a ' + G.t + ': ' + G.l.map(p => p.nombre).join(', ') + '. Excel y PDF adjuntos.', attachments: adj })); }
    catch (err) { res = 'ERROR: ' + err.message; }
    h.getRange(h.getLastRow() + 1, 1, 1, AVI_HDR.length).setValues([[new Date(), 'REENVIO A MÍ', G.l.map(p => p.nombre).join(', '), yo, '', '', asunto, res, res === 'ENVIADO' ? clave : '']]);
    if (res !== 'ENVIADO') throw new Error(res);
    r.enviados++; r.personas += G.l.length;
  }
  return r;
}
