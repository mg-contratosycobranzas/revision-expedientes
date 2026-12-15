/**
 * 💬 COMENTARIO PARA EL VENDEDOR → CORREO
 * Cuando Contratos (tú o tus asistentes) guarda la revisión con un "Comentario para el vendedor", el portal llama a
 * comentarioAviso después de que se guardó en Google: el comentario sigue quedando en el portal como siempre y además
 * le llega al vendedor por correo, con copia a las copias del aviso de revisión (tú, asistentes, asistente comercial)
 * y a quien escribió (y a su jefe de ventas si está activo «Copia al jefe de ventas» del aviso de revisión). Incluye el estado actual de SBS y Cierre, lo que falta, el plazo y un mensaje motivador.
 * Si el aviso de revisión (Revisados.gs) está activo, se marca esta venta como ya avisada para no duplicar el correo.
 */
try { if (API_PUBLICA.indexOf('comentarioAviso') < 0) API_PUBLICA.push('comentarioAviso'); } catch (e) {}

const COM_CARPETA = 'Comentarios a vendedores - imágenes';
/** Tipos de archivo permitidos en el comentario (imagen, PDF, Word, Excel, CSV). */
const COM_TIPOS = { jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', webp: 'image/webp', gif: 'image/gif', heic: 'image/heic', pdf: 'application/pdf',
  doc: 'application/msword', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', csv: 'text/csv' };
/** Adjuntos opcionales: uno { base64, mime, nombre } o una lista (hasta 5 archivos, 8 MB c/u y 15 MB en total).
 *  Van adjuntos al correo (la primera imagen también dentro del correo) y queda copia privada en Drive. */
function comAdjuntos_(adj, id, ahora, malos) {   // malos: aquí se anotan los archivos rechazados (el correo sale igual con los demás)
  malos = malos || [];
  const l = (Array.isArray(adj) ? adj : adj ? [adj] : []).filter(a => a && a.base64).slice(0, 5); if (!l.length) return [];
  let tot = 0; const sello = Utilities.formatDate(ahora, 'America/Lima', 'yyyy-MM-dd HHmm'), out = [];
  l.forEach((a, k) => { try {
    const ext = (String(a.nombre || '').match(/\.([a-z0-9]+)$/i) || [])[1], e = String(ext || '').toLowerCase(), mime = COM_TIPOS[e] || (/^image\//.test(String(a.mime)) ? String(a.mime) : '');
    if (!mime) throw new Error((a.nombre || 'archivo') + ': tipo no permitido (usa imagen, PDF, Word o Excel)');
    const b = Utilities.base64Decode(String(a.base64));
    if (b.length > 8 * 1024 * 1024) throw new Error((a.nombre || 'archivo') + ': pesa más de 8 MB');
    if (tot + b.length > 15 * 1024 * 1024) throw new Error((a.nombre || 'archivo') + ': los adjuntos pasarían de 15 MB en total');
    tot += b.length;
    const base = String(a.nombre || ('imagen.' + (mime.split('/')[1] === 'jpeg' ? 'jpg' : mime.split('/')[1]))).replace(/[\\/:*?"<>|]+/g, '_').slice(-80);
    out.push(Utilities.newBlob(b, mime, id + ' - ' + sello + (l.length > 1 ? ' (' + (k + 1) + ')' : '') + ' - ' + base));
  } catch (err) { malos.push(err.message); } });
  try { const it = DriveApp.getFoldersByName(COM_CARPETA), f = it.hasNext() ? it.next() : DriveApp.createFolder(COM_CARPETA); out.forEach(b => f.createFile(b.copyBlob())); } catch (e) {}   // copia privada (solo la cuenta de Contratos)
  return out;
}
function comentarioAviso(token, id, texto, img) {
  const u = sesion_(token); puede_(u, 'revisar');
  texto = String(texto || '').trim().slice(0, 2000); id = String(id || '').trim(); const hayAdj = Array.isArray(img) ? img.some(a => a && a.base64) : !!(img && img.base64); if ((!texto && !hayAdj) || !id) return { enviado: false };
  texto = texto.replace(/\s*📎 \(enviado por correo: [^)]*\)$/, '');   // la nota del portal no va al correo: el correo lista los adjuntos que sí salieron
  const sinTexto = !texto || /^📎 Te enviamos por correo: /.test(texto); if (sinTexto) texto = '📎 Te enviamos un archivo sobre tu venta.';
  const cache = CacheService.getScriptCache(), k = 'COM|' + id + '|' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, texto + (hayAdj ? '|' + JSON.stringify((Array.isArray(img) ? img : [img]).map(a => a && a.base64 ? String(a.base64).length : 0)) : '')));
  if (cache.get(k)) return { enviado: false, repetido: true }; cache.put(k, '1', 600);
  const ahora = new Date(), x = aviBase_(ahora).filter(y => y.id === id)[0]; if (!x) throw new Error('No encontré el expediente ' + id + '.');
  const c = aviCfg_(), m = aviCorreos_(), para = m[norm_(x.vendedor)] || '';
  const rc = typeof rvsCfg_ === 'function' ? rvsCfg_() : null, jefe = rc && rc.jefe ? (m[norm_(x.jefe)] || '') : '';   // 👨‍💼 copia al jefe: mismo interruptor del aviso de revisión
  const copias = (rc ? aviMails_(rc.cc) : aviMails_(c.copia)).concat(aviMails_(u.correo)).concat(jefe ? [jefe] : []);
  const cc = [...new Set(copias.map(y => y.toLowerCase()))].filter(y => y !== para.toLowerCase());
  const malos = [], adjs = comAdjuntos_(img, id, ahora, malos);
  if (sinTexto && !adjs.length) return { enviado: false, resultado: 'Ningún archivo se pudo adjuntar', rechazados: malos };   // solo había archivos y todos se rechazaron
  const foto = adjs.find(b => /^image\/(jpeg|png|gif|webp)$/.test(b.getContentType())), e = comCorreo_(c, x, texto, u.nombre, ahora, !!foto, adjs.map(b => b.getName().replace(/^.* - /, '')));
  let to = para, cc2 = cc, res = 'ENVIADO';
  if (!to) { to = cc.join(','); cc2 = []; }
  try { if (!to) res = 'SIN CORREO'; else if (MailApp.getRemainingDailyQuota() < 1 + cc2.length) res = 'SIN CUOTA (límite diario de Gmail)'; else MailApp.sendEmail(aviNR_(Object.assign({ to: to, cc: cc2.join(','), subject: e.asunto, htmlBody: e.html, body: e.texto }, adjs.length ? Object.assign({ attachments: adjs }, foto ? { inlineImages: { comfoto: foto } } : {}) : {}))); }
  catch (err) { res = 'ERROR: ' + err.message; }
  try { aviHoja_().appendRow([new Date(), 'COMENTARIO', x.vendedor || '', to, cc2.join(', '), x.id, e.asunto, res + (para ? '' : ' (vendedor sin correo: solo copias)'), '']); } catch (z) {}
  if (res === 'ENVIADO') comYaAvisado_(x);
  return { enviado: res === 'ENVIADO', resultado: res, para: to, rechazados: malos };
}

/** Para que el aviso de revisión (cada 5 min) no mande otro correo por el mismo cambio. */
function comYaAvisado_(x) {
  try {
    if (typeof rvsFotoLee_ !== 'function' || !rvsCfg_().activo) return;
    const cache = CacheService.getScriptCache(); if (cache.get('RVS_CORRE')) return; cache.put('RVS_CORRE', '1', 60);
    try {
      const f = rvsFotoLee_(); if (!Object.keys(f).length) return;
      ['CIERRE', 'SBS'].forEach(a => { const k = x.id + '|' + a; f[k] = { firma: rvsFirma_(x, a), est: rvsEst_(x, a), desde: null, primera: false, mes: x.mes }; });
      rvsFotoGuarda_(f);
    } finally { cache.remove('RVS_CORRE'); }
  } catch (e) {}
}

function comCorreo_(c, x, texto, quien, ahora, conFoto, nombres) {
  const nom = aviCap_(String(x.vendedor || '').split(' ')[0]) || 'equipo', s = n => n === 1 ? '' : 's';
  const estado = (t, est, area) => {
    const e = norm_(est), p = x.pend.filter(q => q.area === area), r = x.rev.filter(q => q.area === area);
    const col = e === 'APROBADO' ? '#067647' : e === 'OBSERVADO' ? '#B42318' : '#B54708', ico = e === 'APROBADO' ? '🟢' : e === 'OBSERVADO' ? '🔴' : '🟡';
    return '<tr><td style="padding:8px 10px;border:1px solid #E4E7EC;width:110px;font-weight:bold;vertical-align:top">' + t + '</td><td style="padding:8px 10px;border:1px solid #E4E7EC;vertical-align:top"><b style="color:' + col + '">' + ico + ' ' + aviEsc_(aviCap_(est || 'Sin revisar')) + '</b>'
      + (p.length ? '<ul style="margin:6px 0 0 18px;padding:0">' + p.map(q => '<li>' + aviEsc_(q.punto.replace(/^[-–•\s]+/, '')) + '</li>').join('') + '</ul>' : '')
      + (r.length ? '<div style="color:#B54708;font-size:13px;margin-top:4px">🕓 ' + r.length + ' punto' + s(r.length) + ' en revisión de Contratos</div>' : '') + '</td></tr>';
  };
  const n = x.pend.length, lim = x.lim;
  const motiva = n ? (x.dias != null && x.dias < 0 ? '⏰ <b>¡Aún se puede regularizar!</b> El plazo venció, pero subsánalo lo antes posible desde el portal y pide habilitación desde el expediente. ¡Cada venta subsanada te acerca a tu comisión! 💪'
      : '💪 <b>¡Ya casi!</b> Subsana lo que falta desde el portal (marca los puntos y adjunta el sustento) y avísanos por correo y/o WhatsApp. ¡Mientras antes, mejor!')
    : '🎉 <b>¡Tu venta está conforme!</b> Gracias por tu trabajo. ¡Sigue así!';
  const cuando = Utilities.formatDate(ahora, 'America/Lima', 'dd/MM/yyyy HH:mm');
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F2937;max-width:720px">'
    + '<table role="presentation" style="width:100%;border-collapse:collapse"><tr><td style="background:#0B1B3F;color:#fff;border-radius:12px;padding:14px 18px;font-family:Arial,sans-serif"><div style="font-size:12px;opacity:.8">Contratos y Cobranzas · ' + aviEsc_(x.id) + '</div><div style="font-size:19px;font-weight:bold;margin-top:4px">💬 Tienes un mensaje sobre tu venta</div></td></tr></table>'
    + '<p>Hola ' + aviEsc_(nom) + ',</p><p>Revisamos la venta de <b>' + aviEsc_(x.cliente) + '</b> (' + aviEsc_(aviSub_(x)) + ') y te dejamos este mensaje:</p>'
    + '<table role="presentation" style="width:100%;border-collapse:collapse;margin:6px 0 12px"><tr><td style="background:#EEF4FF;border-left:5px solid #175CD3;border-radius:8px;padding:12px 14px;font-family:Arial,sans-serif;font-size:15px;line-height:1.45">' + aviEsc_(texto).replace(/\n/g, '<br>') + (conFoto ? '<div style="margin-top:10px"><img src="cid:comfoto" alt="Imagen adjunta" style="max-width:100%;border-radius:8px;border:1px solid #D0D5DD"></div>' : '') + (nombres && nombres.length ? '<div style="color:#475467;font-size:13px;margin-top:6px">📎 Adjunto' + (nombres.length > 1 ? 's' : '') + ': ' + nombres.map(aviEsc_).join(' · ') + '</div>' : '') + '<div style="color:#475467;font-size:12px;margin-top:8px">— ' + aviEsc_(quien) + ' · ' + cuando + '</div></td></tr></table>'
    + '<p style="margin:12px 0 6px"><b>Así está tu venta ahora:</b></p><table style="border-collapse:collapse;width:100%">' + estado('SBS', x.sbs, 'SBS') + estado('Cierre', x.ctr, 'CIERRE') + '</table>'
    + (lim && n ? '<p style="background:#EEF4FF;border-radius:8px;padding:10px 12px">⏰ <b>Plazo para subsanar:</b> ' + aviEsc_(fmtPlazo_(lim)) + '</p>' : '')
    + '<p>' + motiva + '</p>'
    + '<p><a href="' + aviEsc_(c.portal) + '" style="background:#0B1B3F;color:#fff;padding:10px 16px;border-radius:8px;text-decoration:none;font-weight:bold;display:inline-block">Abrir el Cuadro de Revisiones</a></p>'
    + '<p style="color:#667;font-size:12px">Aviso automático de Contratos y Cobranzas · Grupo MG.</p></div>';
  const asunto = '💬 Mensaje de Contratos · ' + x.cliente + ' · ' + x.id + (n ? ' · ' + n + ' punto' + s(n) + ' por subsanar' : ' · ✅ conforme');
  const textoPlano = 'Hola ' + nom + ',\n\nMensaje sobre ' + x.cliente + ' (' + aviSub_(x) + '):\n"' + texto + '"\n— ' + quien + ' · ' + cuando
    + '\n\nSBS: ' + (x.sbs || 'Sin revisar') + '\nCierre: ' + (x.ctr || 'Sin revisar') + (n ? '\nFalta: ' + x.pend.map(q => q.area + ': ' + q.punto).join(' / ') : '') + (lim && n ? '\nPlazo: ' + fmtPlazo_(lim) : '') + '\n\n' + c.portal;
  return { asunto: asunto, html: html, texto: textoPlano };
}
