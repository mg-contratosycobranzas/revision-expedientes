/**
 * 🚀 ENVIAR AHORA (sin esperar la hora programada) — solo administración, desde 📧 Avisos por correo.
 * Envía a los destinatarios REALES el mismo correo que saldría a la hora programada. Queda anotado en AVISOS_CORREO
 * con la misma clave del día, así la tarea programada de hoy no lo repite. Si ya salió hoy, no se vuelve a enviar.
 *   CONTRATOS    📋 resumen diario por equipo a la copia fija (Excel + PDF)
 *   VENDEDORES   👤 resumen de observaciones a cada vendedor (Excel + PDF)
 *   JEFES        👨‍💼 resumen de su equipo a cada jefe (Excel + PDF)
 *   GERENCIA     🏢 resumen general a gerencia y asistente comercial (Excel + PDF)
 *   RECORDATORIOS ⏰ recordatorios de plazo (vence en 2 días, mañana, hoy, venció ayer) a cada vendedor
 */
try { if (API_PUBLICA.indexOf('avisosEnviarAhora') < 0) API_PUBLICA.push('avisosEnviarAhora'); } catch (e) {}

function avisosEnviarAhora(token, que) {
  const u = sesion_(token); aviAdmin_(u);
  const c = aviCfg_(), ahora = new Date(), dia = aviDia_(ahora), t0 = Date.now(), hechos = aviHechos_(), h = aviHoja_();
  const r = { que: que, enviados: 0, sinCorreo: 0, errores: 0, yaHoy: 0, faltan: 0, total: 0 };
  const manda = (tipo, nombre, para, cc, e, adj, clave) => {
    if (hechos[clave]) { r.yaHoy++; return; }
    if (Date.now() - t0 > 250000) { r.faltan++; return; }   // se acaba el tiempo: vuelve a tocar el botón y sigue con los que faltan
    let res = 'ENVIADO'; cc = [...new Set(cc.map(x => x.toLowerCase()))].filter(x => x !== String(para).toLowerCase());
    if (!para) { para = cc.join(','); cc = []; }
    try { if (!para) res = 'SIN CORREO'; else if (MailApp.getRemainingDailyQuota() < 1 + cc.length) res = 'SIN CUOTA (límite diario de Gmail)';
      else MailApp.sendEmail(aviNR_(Object.assign({ to: para, cc: cc.join(','), subject: e.asunto, htmlBody: e.html, body: e.texto }, adj ? { attachments: adj() } : {}))); }
    catch (err) { res = 'ERROR: ' + err.message; }
    h.getRange(h.getLastRow() + 1, 1, 1, AVI_HDR.length).setValues([[new Date(), tipo + ' (enviado ahora)', nombre || '', para, cc.join(', '), (e.exps || []).join(', '), e.asunto, res, res === 'ENVIADO' ? clave : '']]);
    if (res === 'ENVIADO') { r.enviados++; hechos[clave] = 1; } else if (res === 'SIN CORREO') r.sinCorreo++; else r.errores++;
  };
  if (que === 'CONTRATOS') {
    const fijos = aviMails_(c.copia); if (!fijos.length) throw new Error('Primero escribe la copia fija (tu correo y el de tus asistentes).');
    const e = aviResumen_(aviDatos_(ahora), c, ahora); if (!e) throw new Error('Hoy no hay ventas con puntos por subsanar.');
    r.total = 1; manda('RESUMEN', '', fijos.join(','), [], e, e.adj, 'RESUMEN|' + dia);
  } else if (que === 'VENDEDORES' || que === 'GERENCIA') {
    const B = aviBase_(ahora), l = que === 'VENDEDORES' ? resVendedores_(c, B, aviCorreos_()) : resGerencia_(c, B);
    if (!l.length) throw new Error(que === 'VENDEDORES' ? 'No hay vendedores con observaciones pendientes.' : 'No hay nadie con rol GERENTE o ASISTENTE COMERCIAL con correo en Accesos.');
    r.total = l.length;
    l.forEach(e => { if (!e.para) { r.sinCorreo++; return; }   // sin correo: igual que la tarea programada, no se manda solo a la copia
      manda(e.tipo, e.nombre, e.para, e.cc, e, e.adj, 'RES|' + e.tipo + '|' + norm_(e.nombre) + '|' + dia); });
  } else if (que === 'JEFES') {
    if (hechos['JEFES|' + dia]) { r.yaHoy = 1; return r; }
    const l = aviJefes_(Object.assign({}, c, { jefes: 'DIARIO' }), true);
    r.total = l.length; l.forEach(e => { const k = /^ENVIADO/.test(e.resultado) ? 'enviados' : e.resultado === 'SIN CORREO' ? 'sinCorreo' : 'errores'; r[k]++; });
  } else if (que === 'RECORDATORIOS') {
    const l = aviArmar_(Object.assign({}, c, { resumen: false }), true);   // el resumen de Contratos tiene su propio botón
    r.total = l.length; l.forEach(e => { const k = /^ENVIADO/.test(e.resultado || '') ? 'enviados' : e.resultado === 'SIN CORREO' ? 'sinCorreo' : 'errores'; r[k]++; });
  } else throw new Error('Envío no reconocido.');
  log_(u.nombre, 'AVISOS_ENVIAR_AHORA', que + ' · ' + r.enviados + ' enviados · ' + r.sinCorreo + ' sin correo · ' + r.yaHoy + ' ya enviados hoy' + (r.errores ? ' · ' + r.errores + ' errores' : ''));
  return r;
}
