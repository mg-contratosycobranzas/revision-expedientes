/**
 * 📋 RESUMEN DIARIO PARA CONTRATOS (la copia fija: tú y tus asistentes), POR EQUIPO DE VENTAS
 * Reemplaza el contenido del "Resumen de plazos de subsanación" (aviResumen_ en Avisos.gs):
 *  · Correo: totales del día, cuadro "Así va cada equipo" y, por equipo, cada vendedor con sus ventas por subsanar.
 *  · 📗 Excel: Resumen por equipo · Resumen por vendedor · Detalle (cada venta con sus observaciones, plazo y situación).
 *  · 📕 PDF fácil de leer: portada con totales y equipos, y una sección por equipo con lo que falta en cada venta.
 * Usa Avisos.gs (datos, tarjetas) y Resumenes.gs (generador xlsx y PDF).
 */
const RCO_SIT = [['VENCIDA', '⚠️ Vencida', '#B42318', '#FEF3F2'], ['HOY', '⏰ Vence hoy', '#B54708', '#FFFAEB'], ['PRONTO', '📅 Vence en 1–2 días', '#1F4E79', '#EFF8FF'], ['A TIEMPO', '🟢 A tiempo', '#067647', '#ECFDF3']];
const rcoSit_ = x => x.dias < 0 ? 0 : x.dias === 0 ? 1 : x.dias <= 2 ? 2 : 3;
const rcoEq_ = x => x.jefe ? String(x.jefe).toUpperCase() : 'SIN JEFE';
const rcoCuenta_ = l => { const k = [0, 0, 0, 0]; l.forEach(x => k[rcoSit_(x)]++); return { n: l.length, k: k, pts: l.reduce((s, x) => s + x.pend.length, 0), rev: l.reduce((s, x) => s + x.rev.length, 0), ven: [...new Set(l.map(x => x.vendedor))].length }; };
const rcoGrupos_ = (l, f) => { const m = {}; l.forEach(x => (m[f(x)] = m[f(x)] || []).push(x)); return m; };
const rcoOrden_ = (m) => Object.keys(m).sort((a, b) => { const p = rcoCuenta_(m[a]), q = rcoCuenta_(m[b]); return q.k[0] - p.k[0] || q.n - p.n || a.localeCompare(b, 'es'); });
const rcoPlazo_ = x => (x.dias < 0 ? 'Venció el ' : 'Hasta el ') + fmtPlazo_(x.lim) + (x.dias < 0 ? ' (hace ' + (-x.dias) + ' día' + (x.dias === -1 ? '' : 's') + ')' : x.dias > 0 ? ' (faltan ' + x.dias + ')' : '');

function rcoArmar_(D, c, ahora) {
  const l = D.slice().sort((a, b) => a.dias - b.dias || String(a.vendedor).localeCompare(b.vendedor)); if (!l.length) return null;
  const T = rcoCuenta_(l), eqs = rcoGrupos_(l, rcoEq_), orden = rcoOrden_(eqs), hoy = Utilities.formatDate(ahora, 'America/Lima', 'dd/MM/yyyy');
  const td = 'padding:7px 8px;border:1px solid #D9DEE8;font-family:Arial,sans-serif;font-size:13px;vertical-align:top', th = 'padding:7px 8px;text-align:left;font-family:Arial,sans-serif;font-size:12px';
  const kpi = (n, t, col, bg) => '<td style="width:25%;padding:4px"><table role="presentation" style="width:100%;border-collapse:collapse"><tr><td style="background:' + bg + ';border-radius:10px;padding:10px;text-align:center;font-family:Arial,sans-serif"><div style="font-size:24px;font-weight:bold;color:' + col + '">' + n + '</div><div style="font-size:12px;color:#344054">' + t + '</div></td></tr></table></td>';
  const kpis = '<table role="presentation" style="width:100%;max-width:820px;border-collapse:collapse;margin:8px 0 4px"><tr>' + RCO_SIT.map((s, i) => kpi(T.k[i], s[1], s[2], s[3])).join('') + '</tr></table>';
  const num = (v, col) => v ? '<b style="color:' + col + '">' + v + '</b>' : '<span style="color:#98A2B3">—</span>';
  const cuadro = '<table style="border-collapse:collapse;width:100%;max-width:820px"><tr style="background:#0C1A3D;color:#fff"><th style="' + th + '">Equipo</th><th style="' + th + '">⚠️ Vencidas</th><th style="' + th + '">⏰ Hoy</th><th style="' + th + '">📅 1–2 días</th><th style="' + th + '">🟢 A tiempo</th><th style="' + th + '">Total</th></tr>'
    + orden.map(e => { const k = rcoCuenta_(eqs[e]); return '<tr><td style="' + td + '"><b>' + aviEsc_(aviCap_(e)) + '</b><br><small style="color:#667085">' + k.ven + ' vendedor' + (k.ven === 1 ? '' : 'es') + ' · 🔴 ' + k.pts + ' puntos' + (k.rev ? ' · 🕓 ' + k.rev + ' en revisión' : '') + '</small></td><td style="' + td + ';text-align:center">' + num(k.k[0], '#B42318') + '</td><td style="' + td + ';text-align:center">' + num(k.k[1], '#B54708') + '</td><td style="' + td + ';text-align:center">' + num(k.k[2], '#1F4E79') + '</td><td style="' + td + ';text-align:center">' + num(k.k[3], '#067647') + '</td><td style="' + td + ';text-align:center"><b>' + k.n + '</b></td></tr>'; }).join('')
    + '<tr style="background:#F2F4F7"><td style="' + td + '"><b>TOTAL</b></td>' + T.k.map((v, i) => '<td style="' + td + ';text-align:center"><b>' + v + '</b></td>').join('') + '<td style="' + td + ';text-align:center"><b>' + T.n + '</b></td></tr></table>';
  const fila = x => { const s = RCO_SIT[rcoSit_(x)]; return '<tr><td style="' + td + '">' + aviEsc_(x.cliente) + '<br><small style="color:#667085">' + aviEsc_(aviSub_(x) + ' · ' + aviCap_(x.mes)) + '</small></td>'
    + '<td style="' + td + ';color:' + s[2] + ';white-space:nowrap"><b>' + s[1] + '</b><br><small>' + aviEsc_(rcoPlazo_(x)) + '</small></td>'
    + '<td style="' + td + '">🔴 ' + x.pend.length + (x.rev.length ? ' · 🕓 ' + x.rev.length : '') + '<br><small style="color:#475467">' + aviEsc_(x.pend.map(p => p.punto).join(' / ').slice(0, 140)) + '</small></td></tr>'; };
  const secciones = orden.map(e => {
    const L = eqs[e], k = rcoCuenta_(L), pv = rcoGrupos_(L, x => x.vendedor || '—');
    return '<table role="presentation" style="width:100%;max-width:820px;border-collapse:collapse;margin:18px 0 6px"><tr><td style="background:#0C1A3D;color:#fff;border-radius:8px;padding:9px 12px;font-family:Arial,sans-serif"><b style="font-size:15px">👨‍💼 Equipo ' + aviEsc_(aviCap_(e)) + '</b> <span style="font-size:12px;opacity:.85">· ' + k.n + ' venta' + (k.n === 1 ? '' : 's') + ' por subsanar' + (k.k[0] ? ' · ⚠️ ' + k.k[0] + ' vencida' + (k.k[0] === 1 ? '' : 's') : '') + '</span></td></tr></table>'
      + rcoOrden_(pv).map(v => '<p style="margin:10px 0 4px;font-family:Arial,sans-serif"><b>👤 ' + aviEsc_(v) + '</b> <span style="color:#667085">· ' + pv[v].length + '</span></p><table style="border-collapse:collapse;width:100%;max-width:820px"><tr style="background:#EEF1F7"><th style="' + th + '">Venta</th><th style="' + th + '">Plazo</th><th style="' + th + '">Qué falta</th></tr>' + pv[v].map(fila).join('') + '</table>').join('');
  }).join('');
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F2937;max-width:820px">'
    + '<table role="presentation" style="width:100%;border-collapse:collapse"><tr><td style="background:#0C1A3D;color:#fff;border-radius:12px;padding:14px 18px;font-family:Arial,sans-serif"><div style="font-size:12px;opacity:.8">Contratos y Cobranzas · Resumen diario</div><div style="font-size:19px;font-weight:bold;margin-top:4px">📋 ' + T.n + ' venta' + (T.n === 1 ? '' : 's') + ' por subsanar · ' + hoy + '</div></td></tr></table>'
    + kpis + '<h3 style="margin:14px 0 6px;color:#0C1A3D">Así va cada equipo</h3>' + cuadro + secciones
    + '<p style="margin-top:14px">📎 Adjuntos: <b>Excel</b> (resumen por equipo, por vendedor y detalle de cada venta) y <b>PDF</b> por equipo, listo para revisar o compartir.</p>'
    + '<p><a href="' + aviEsc_(c.portal) + '">Abrir el Cuadro de Revisiones</a></p><p style="color:#667;font-size:12px">Resumen automático de Contratos y Cobranzas · Grupo MG.</p></div>';
  const texto = 'Resumen diario ' + hoy + ' · ' + T.n + ' ventas por subsanar\nVencidas: ' + T.k[0] + ' · Vencen hoy: ' + T.k[1] + ' · 1–2 días: ' + T.k[2] + ' · A tiempo: ' + T.k[3] + '\n\n'
    + orden.map(e => { const k = rcoCuenta_(eqs[e]); return 'Equipo ' + aviCap_(e) + ': ' + k.n + ' (vencidas ' + k.k[0] + ')'; }).join('\n') + '\n\nExcel y PDF adjuntos.\n' + c.portal;
  const arch = 'Resumen por equipo - ' + Utilities.formatDate(ahora, 'America/Lima', 'dd-MM-yyyy');
  return { asunto: '📋 Resumen diario por equipo · ' + hoy + ' · ' + T.n + ' por subsanar · ' + T.k[0] + ' vencidas · ' + T.k[1] + ' vencen hoy',
    html: html, texto: texto, exps: l.map(x => x.id), adj: () => { const r = [rcoExcel_(arch, l, ahora)]; try { r.push(rcoPdf_(arch, l, ahora)); } catch (z) {} return r; } };
}

/* ---------- 📗 Excel ---------- */
function rcoExcel_(nombre, l, ahora) {
  const H = ['Equipo', 'Vendedores', 'Ventas por subsanar', '⚠️ Vencidas', '⏰ Vencen hoy', '📅 1–2 días', '🟢 A tiempo', '🔴 Puntos por subsanar', '🕓 Puntos en revisión'];
  const fila = (n, L, conVen) => { const k = rcoCuenta_(L); return [n].concat(conVen ? [] : [k.ven]).concat([k.n, k.k[0], k.k[1], k.k[2], k.k[3], k.pts, k.rev]); };
  const eqs = rcoGrupos_(l, rcoEq_), T = rcoCuenta_(l);
  const R1 = [H].concat(rcoOrden_(eqs).map(e => fila(aviCap_(e), eqs[e]))).concat([['TOTAL', T.ven, T.n, T.k[0], T.k[1], T.k[2], T.k[3], T.pts, T.rev]]);
  const R2 = [['Equipo', 'Vendedor'].concat(H.slice(2))];
  rcoOrden_(eqs).forEach(e => { const pv = rcoGrupos_(eqs[e], x => x.vendedor || '—'); rcoOrden_(pv).forEach(v => R2.push([aviCap_(e)].concat(fila(v, pv[v], true)))); });
  const R3 = [['Equipo', 'Vendedor', 'EXP', 'Mes de cierre', 'Cliente', 'Proyecto', 'Unidad', 'Situación', 'Plazo para subsanar', 'Días (– = vencido)', 'Estado SBS', 'Observación SBS', 'Estado Cierre', 'Observación Cierre', 'Puntos por subsanar', 'Qué falta', 'Puntos en revisión', 'Revisor']];
  l.slice().sort((a, b) => rcoEq_(a).localeCompare(rcoEq_(b), 'es') || String(a.vendedor).localeCompare(b.vendedor, 'es') || a.dias - b.dias).forEach(x => R3.push([aviCap_(rcoEq_(x)), x.vendedor, x.id, aviCap_(x.mes), x.cliente, x.proyecto, x.unidad, RCO_SIT[rcoSit_(x)][0], fmtPlazo_(x.lim), x.dias, aviCap_(x.sbs), x.obsSbs, aviCap_(x.ctr), x.obsCtr, x.pend.length, x.pend.map(p => p.area + ': ' + p.punto).join(' / '), x.rev.map(p => p.area + ': ' + p.punto).join(' / '), x.revisor]));
  const SIT = { VENCIDA: 4, HOY: 5, PRONTO: 6, 'A TIEMPO': 7 };
  const tot = (rows) => (i, j, v) => i === 0 ? 1 : i === rows.length - 1 && rows[i][0] === 'TOTAL' ? 10 : typeof v === 'number' ? 8 : 0;
  return avxLibro([
    ['Resumen por equipo', avxHoja(R1, { anchos: [26, 11, 12, 11, 11, 11, 11, 13, 13], filtro: false, estilo: tot(R1) }), false],
    ['Resumen por vendedor', avxHoja(R2, { anchos: [24, 24, 12, 11, 11, 11, 11, 13, 13], estilo: (i, j, v) => i === 0 ? 1 : typeof v === 'number' ? 8 : 0 }), true],
    ['Detalle', avxHoja(R3, { anchos: [20, 20, 14, 14, 30, 16, 9, 12, 20, 10, 12, 40, 12, 40, 10, 50, 30, 16], estilo: (i, j, v) => i === 0 ? 1 : j === 7 && SIT[v] ? SIT[v] : (j === 10 || j === 12) && AVX_EST[String(v).toUpperCase()] ? AVX_EST[String(v).toUpperCase()] : [11, 13, 15, 16].indexOf(j) >= 0 ? 2 : typeof v === 'number' ? 8 : 0 }), true]
  ]).setName(nombre + '.xlsx');
}

/* ---------- 📕 PDF fácil de leer ---------- */
function rcoPdf_(nombre, l, ahora) {
  const T = rcoCuenta_(l), eqs = rcoGrupos_(l, rcoEq_), orden = rcoOrden_(eqs), hoy = Utilities.formatDate(ahora, 'America/Lima', 'dd/MM/yyyy');
  const box = (n, t, col, bg) => '<td style="width:25%;padding:4px"><div style="background:' + bg + ';border-radius:8px;padding:10px;text-align:center"><div style="font-size:22px;font-weight:bold;color:' + col + '">' + n + '</div><div style="font-size:11px">' + t + '</div></div></td>';
  const td = 'padding:5px 6px;border:1px solid #D9DEE8;font-size:11px;vertical-align:top';
  let h = '<html><head><meta charset="utf-8"></head><body style="font-family:Arial,sans-serif;color:#1F2937;font-size:12px">'
    + '<div style="border-bottom:3px solid #0C1A3D;padding-bottom:6px;margin-bottom:10px"><b style="font-size:17px;color:#0C1A3D">Resumen de observaciones por equipo</b><br><span style="color:#667085">Contratos y Cobranzas · Grupo MG · ' + hoy + ' · ' + T.n + ' ventas por subsanar</span></div>'
    + '<table style="width:100%;border-collapse:collapse"><tr>' + RCO_SIT.map((s, i) => box(T.k[i], s[1], s[2], s[3])).join('') + '</tr></table>'
    + '<h3 style="color:#0C1A3D;margin:14px 0 6px">Así va cada equipo</h3><table style="width:100%;border-collapse:collapse"><tr style="background:#0C1A3D;color:#fff"><th style="' + td + ';text-align:left">Equipo</th><th style="' + td + '">Vencidas</th><th style="' + td + '">Hoy</th><th style="' + td + '">1–2 días</th><th style="' + td + '">A tiempo</th><th style="' + td + '">Total</th><th style="' + td + '">Puntos</th></tr>'
    + orden.map(e => { const k = rcoCuenta_(eqs[e]); return '<tr><td style="' + td + '"><b>' + aviEsc_(aviCap_(e)) + '</b></td>' + k.k.map((v, i) => '<td style="' + td + ';text-align:center;color:' + RCO_SIT[i][2] + '">' + (v || '—') + '</td>').join('') + '<td style="' + td + ';text-align:center"><b>' + k.n + '</b></td><td style="' + td + ';text-align:center">' + k.pts + '</td></tr>'; }).join('') + '</table>'
    + '<p style="color:#667085;font-size:10px;margin-top:8px">Cómo leerlo: cada equipo tiene su sección. Dentro, cada vendedor con sus ventas: primero las vencidas. «Qué falta» son los puntos por subsanar; 🕓 son puntos ya enviados que Contratos está revisando.</p>';
  orden.forEach(e => {
    const L = eqs[e], k = rcoCuenta_(L), pv = rcoGrupos_(L, x => x.vendedor || '—');
    h += '<div style="page-break-before:always"></div><div style="background:#0C1A3D;color:#fff;padding:8px 10px;border-radius:6px"><b style="font-size:14px">Equipo ' + aviEsc_(aviCap_(e)) + '</b> · ' + k.n + ' ventas por subsanar · ⚠️ ' + k.k[0] + ' vencidas · ⏰ ' + k.k[1] + ' hoy</div>';
    rcoOrden_(pv).forEach(v => {
      h += '<p style="margin:10px 0 4px"><b>👤 ' + aviEsc_(v) + '</b> · ' + pv[v].length + ' venta' + (pv[v].length === 1 ? '' : 's') + '</p><table style="width:100%;border-collapse:collapse"><tr style="background:#EEF1F7"><th style="' + td + ';text-align:left;width:30%">Venta</th><th style="' + td + ';text-align:left;width:20%">Plazo</th><th style="' + td + ';text-align:left">Qué falta</th></tr>'
        + pv[v].map(x => { const s = RCO_SIT[rcoSit_(x)]; return '<tr style="page-break-inside:avoid"><td style="' + td + '"><b>' + aviEsc_(x.cliente) + '</b><br><span style="color:#667085">' + aviEsc_(aviSub_(x)) + '</span></td><td style="' + td + ';background:' + s[3] + ';color:' + s[2] + '"><b>' + s[1] + '</b><br>' + aviEsc_(rcoPlazo_(x)) + '</td><td style="' + td + '">' + x.pend.map(p => '• <b>' + aviEsc_(p.area) + ':</b> ' + aviEsc_(p.punto)).join('<br>') + (x.rev.length ? '<br><span style="color:#B54708">🕓 En revisión: ' + aviEsc_(x.rev.map(p => p.punto).join(' / ')) + '</span>' : '') + '</td></tr>'; }).join('') + '</table>';
    });
  });
  h += '</body></html>';
  return Utilities.newBlob(h, 'text/html', 'r.html').getAs('application/pdf').setName(nombre + '.pdf');
}
