/**
 * 📎 RESÚMENES CON EXCEL Y PDF (extensión de Avisos.gs)
 *  · 👤 Vendedor: sus ventas con observaciones pendientes · Excel con todas sus ventas · PDF con sus observaciones.
 *  · 👨‍💼 Jefe de ventas (aviJefes_ en Avisos.gs): usa resAdjJefe_ para Excel de todo el equipo + PDF por vendedor.
 *  · 🏢 Gerencia y asistente comercial (Accesos: rol GERENTE o ASISTENTE COMERCIAL): todas las observaciones por jefe y vendedor.
 * El Excel es el mismo formato de "Exportar" del portal (Ventas · Observaciones pendientes · Resumen) y no usa Drive.
 * Frecuencia y copias se configuran en el portal (📧 Avisos por correo). Cada envío queda en AVISOS_CORREO.
 */
/* ---------- generador .xlsx del portal (index.html · xZip / xHoja / xLibro), copiado tal cual para que el Excel
 * del correo sea IGUAL al de "Exportar" del portal. Solo cambia cómo se arman los bytes (Apps Script no tiene TextEncoder ni Blob). */
function avxBytes_(s) { const b = Utilities.newBlob(String(s)).getBytes(), u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b[i] & 255; return u; }
function avxBlob_(partes) {
  let n = 0; partes.forEach(p => n += p.length); const out = new Array(n); let k = 0;
  partes.forEach(p => { for (let i = 0; i < p.length; i++) { const v = p[i]; out[k++] = v > 127 ? v - 256 : v; } });
  return Utilities.newBlob(out, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}
const AVX_CRC=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return b=>{let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=t[(c^b[i])&255]^(c>>>8);return (c^0xFFFFFFFF)>>>0}})();
function avxZip(files){const enc={encode:avxBytes_},parts=[],cen=[];let off=0;
 const u16=v=>[v&255,(v>>>8)&255],u32=v=>[v&255,(v>>>8)&255,(v>>>16)&255,(v>>>24)&255];
 files.forEach(([name,txt])=>{const nb=enc.encode(name),d=enc.encode(txt),crc=AVX_CRC(d);
  const h=new Uint8Array([...u32(0x04034b50),...u16(20),...u16(0x0800),...u16(0),...u16(0),...u16(0x21),...u32(crc),...u32(d.length),...u32(d.length),...u16(nb.length),...u16(0)]);
  parts.push(h,nb,d);cen.push(new Uint8Array([...u32(0x02014b50),...u16(20),...u16(20),...u16(0x0800),...u16(0),...u16(0),...u16(0x21),...u32(crc),...u32(d.length),...u32(d.length),...u16(nb.length),...u16(0),...u16(0),...u16(0),...u16(0),...u32(0),...u32(off)]),nb);off+=h.length+nb.length+d.length});
 const cl=cen.reduce((a,b)=>a+b.length,0);return avxBlob_([...parts,...cen,new Uint8Array([...u32(0x06054b50),...u16(0),...u16(0),...u16(files.length),...u16(files.length),...u32(cl),...u32(off),...u16(0)])])}
const avxEsc=v=>String(v==null?'':v).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const avxCol=n=>{let s='';n++;while(n){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=(n-m-1)/26}return s};
/* estilos: 0 normal · 1 encabezado · 2 texto con ajuste · 3 título · 4 rojo · 5 naranja · 6 amarillo · 7 verde · 8 número · 9 porcentaje · 10 total */
const AVX_EST={OBSERVADO:4,SUBSANADO:5,PENDIENTE:6,COMPLETO:7,APROBADO:7};
function avxHoja(rows,{anchos=[],filtro=true,fijar=1,estilo}={}){const nc=Math.max(...rows.map(r=>r.length));
 const xml=rows.map((r,i)=>`<row r="${i+1}">${r.map((v,j)=>{const ref=avxCol(j)+(i+1),st=estilo?estilo(i,j,v):(i<fijar?1:0);
  if(v===''||v==null)return st?`<c r="${ref}" s="${st}"/>`:'';if(typeof v==='number'&&isFinite(v))return `<c r="${ref}" s="${st}"><v>${v}</v></c>`;
  return `<c r="${ref}" s="${st}" t="inlineStr"><is><t xml:space="preserve">${avxEsc(v)}</t></is></c>`}).join('')}</row>`).join('');
 return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0">${fijar?`<pane ySplit="${fijar}" topLeftCell="A${fijar+1}" activePane="bottomLeft" state="frozen"/>`:''}</sheetView></sheetViews><cols>${Array.from({length:nc},(_,j)=>`<col min="${j+1}" max="${j+1}" width="${anchos[j]||14}" customWidth="1"/>`).join('')}</cols><sheetData>${xml}</sheetData>${filtro&&rows.length>1?`<autoFilter ref="A${fijar}:${avxCol(nc-1)}${rows.length}"/>`:''}</worksheet>`}
function avxLibro(hojas){const n=hojas.length,ns='http://schemas.openxmlformats.org/';
 const fill=c=>`<fill><patternFill patternType="solid"><fgColor rgb="FF${c}"/><bgColor indexed="64"/></patternFill></fill>`;
 const styles=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="${ns}spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="0%"/></numFmts><fonts count="4"><font><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="14"/><color rgb="FF0C1A3D"/><name val="Calibri"/></font><font><b/><sz val="10"/><name val="Calibri"/></font></fonts>
<fills count="9"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fill('0C1A3D')}${fill('FCE4E4')}${fill('FDEBD7')}${fill('FFF6D6')}${fill('E3F4E8')}${fill('EEF1F7')}${fill('FAEEDA')}</fills>
<borders count="2"><border/><border><left style="thin"><color rgb="FFD9DEE8"/></left><right style="thin"><color rgb="FFD9DEE8"/></right><top style="thin"><color rgb="FFD9DEE8"/></top><bottom style="thin"><color rgb="FFD9DEE8"/></bottom></border></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="11"><xf fillId="0" fontId="0" numFmtId="0" borderId="1" applyBorder="1"><alignment vertical="top"/></xf><xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment wrapText="1" vertical="center"/></xf><xf fillId="0" fontId="0" numFmtId="0" borderId="1" applyBorder="1" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf><xf borderId="0" fillId="0" numFmtId="0" fontId="2" applyFont="1"/><xf numFmtId="0" fillId="3" borderId="1" fontId="3" applyFill="1" applyFont="1" applyBorder="1"><alignment vertical="top"/></xf><xf numFmtId="0" fillId="4" borderId="1" fontId="3" applyFill="1" applyFont="1" applyBorder="1"><alignment vertical="top"/></xf><xf numFmtId="0" fillId="5" borderId="1" fontId="3" applyFill="1" applyFont="1" applyBorder="1"><alignment vertical="top"/></xf><xf numFmtId="0" fillId="6" borderId="1" fontId="3" applyFill="1" applyFont="1" applyBorder="1"><alignment vertical="top"/></xf><xf fillId="0" fontId="0" numFmtId="0" borderId="1" applyBorder="1"/><xf fillId="0" fontId="0" numFmtId="164" borderId="1" applyNumberFormat="1" applyBorder="1"/><xf numFmtId="0" fontId="3" fillId="8" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
 return avxZip([['[Content_Types].xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${ns}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${hojas.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
  ['_rels/.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${ns}package/2006/relationships"><Relationship Id="rId1" Type="${ns}officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${ns}spreadsheetml/2006/main" xmlns:r="${ns}officeDocument/2006/relationships"><sheets>${hojas.map((h,i)=>`<sheet name="${avxEsc(h[0])}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets><definedNames>${hojas.map((h,i)=>h[2]?`<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${avxEsc(h[0])}'!${h[2]}</definedName>`:'').join('')}</definedNames></workbook>`],
  ['xl/_rels/workbook.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${ns}package/2006/relationships">${hojas.map((_,i)=>`<Relationship Id="rId${i+1}" Type="${ns}officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rId${n+1}" Type="${ns}officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
  ['xl/styles.xml',styles],...hojas.map((h,i)=>[`xl/worksheets/sheet${i+1}.xml`,h[1]])])}

/* ---------- contenido de los resúmenes ---------- */
const RES_HDR = ['EXP', 'Mes de cierre', 'Cliente', 'Proyecto', 'Unidad', 'Vendedor', 'Jefe de ventas', 'Estado SBS', 'Observación SBS', 'Estado contractual (Cierre)', 'Observación contractual (Cierre)', 'Revisor', 'Estado general', 'Puntos por subsanar', 'Puntos en revisión', 'Plazo para subsanar'];
const RES_ANCHO = [14, 14, 34, 14, 11, 20, 20, 12, 45, 14, 55, 16, 13, 10, 10, 24];
const resFila_ = x => [x.id, aviCap_(x.mes), x.cliente, x.proyecto, x.unidad, x.vendedor, x.jefe, aviCap_(x.sbs), x.obsSbs, aviCap_(x.ctr), x.obsCtr, x.revisor, x.estado,
  x.pend.length || '', x.rev.length || '', x.lim ? fmtPlazo_(x.lim) + (x.dias < 0 ? ' (vencido)' : '') : ''];
const resOrden_ = l => l.slice().sort((a, b) => String(a.id).localeCompare(String(b.id)));
const resConObs_ = x => x.pend.length || x.rev.length;
/** Hoja de ventas, igual al Excel del portal: encabezado azul, estados con color y observaciones con ajuste de texto. */
function resHojaVentas_(l) {
  const filas = [RES_HDR].concat(resOrden_(l).map(resFila_)), est = [7, 9, 12], obs = [8, 10];
  return avxHoja(filas, { anchos: RES_ANCHO, estilo: (i, j, v) => i === 0 ? 1 : est.indexOf(j) >= 0 && AVX_EST[String(v).toUpperCase()] ? AVX_EST[String(v).toUpperCase()] : obs.indexOf(j) >= 0 ? 2 : typeof v === 'number' ? 8 : 0 });
}
/** Hoja Resumen, igual a la del portal: un cuadro por grupo con Total / Observado / Subsanado / Pendiente / Completo / % completo. */
function resHojaResumen_(titulo, l, grupos) {
  const R = [[titulo + ' · ' + l.length + ' ventas']], marc = [];
  grupos.forEach(g => {
    R.push([]); marc.push(R.length); R.push([g[0], 'Total', '🔴 Observado', '🟠 Subsanado', '🟡 Pendiente', '🟢 Completo', '% completo', '📌 Con puntos por subsanar']);
    const m = {}; l.forEach(x => { const n = g[1] === 'mes' ? aviCap_(x.mes || '—') : (x[g[1]] || '—'); (m[n] = m[n] || []).push(x); });
    Object.keys(m).sort((a, b) => m[b].length - m[a].length || a.localeCompare(b, 'es')).forEach(n => {
      const v = m[n], c = e => v.filter(x => norm_(x.estado) === e).length;
      R.push([n, v.length, c('OBSERVADO'), c('SUBSANADO'), c('PENDIENTE'), c('COMPLETO'), v.length ? c('COMPLETO') / v.length : 0, v.filter(x => x.pend.length).length]);
    });
  });
  return avxHoja(R, { anchos: [30, 9, 12, 12, 12, 12, 11, 14], filtro: false, fijar: 0, estilo: (i, j, v) => i === 0 ? 3 : marc.indexOf(i) >= 0 ? 1 : j === 6 && typeof v === 'number' ? 9 : typeof v === 'number' ? 8 : 0 });
}
/** Excel: Ventas (todas las del alcance) · Observaciones pendientes · Resumen. */
function resExcel_(nombre, titulo, todas, grupos) {
  const ob = todas.filter(resConObs_);
  return avxLibro([['Ventas', resHojaVentas_(todas), true], ['Observaciones pendientes', resHojaVentas_(ob), true], ['Resumen', resHojaResumen_(titulo, todas, grupos), false]]).setName(nombre + '.xlsx');
}
/** Bloque de una venta en el PDF: SBS y Cierre lado a lado con la observación completa y el plazo. */
function resVentaPdf_(x) {
  const caja = (t, est, obs) => (est || obs) ? '<td style="width:50%;vertical-align:top;padding:6px 8px;border:1px solid #D9DEE8"><div style="font-size:10px;color:#667085;font-weight:bold">' + t + ' · <span style="color:' + (norm_(est) === 'APROBADO' ? '#1E8E3E' : norm_(est) === 'OBSERVADO' ? '#B42318' : '#B54708') + '">' + aviEsc_(est || 'SIN REVISAR') + '</span></div><div style="font-size:11px;margin-top:3px">' + (aviEsc_(obs) || '—') + '</div></td>'
    : '<td style="width:50%;vertical-align:top;padding:6px 8px;border:1px solid #D9DEE8;font-size:10px;color:#667085;font-weight:bold">' + t + ' · sin observaciones</td>';
  return '<div style="page-break-inside:avoid;margin:0 0 10px"><div style="background:#F4F6FA;padding:6px 8px;border:1px solid #D9DEE8;border-bottom:0"><b>' + aviEsc_(x.cliente) + '</b> <span style="color:#667085;font-size:11px">· ' + aviEsc_(aviSub_(x) + ' · ' + aviCap_(x.mes)) + '</span>'
    + '<span style="float:right;font-size:11px;color:' + (x.dias != null && x.dias <= 0 ? '#B42318' : '#1F2937') + '">' + (x.lim ? 'Plazo: ' + aviEsc_(fmtPlazo_(x.lim)) + (x.dias < 0 ? ' · VENCIDO' : x.dias === 0 ? ' · VENCE HOY' : '') : '') + '</span></div>'
    + '<table style="width:100%;border-collapse:collapse"><tr>' + caja('SBS', x.sbs, x.obsSbs) + caja('CIERRE / CONTRACTUAL', x.ctr, x.obsCtr) + '</tr></table>'
    + (x.rev.length ? '<div style="font-size:10px;color:#B54708;padding:3px 8px;border:1px solid #D9DEE8;border-top:0">🕓 ' + x.rev.length + ' punto(s) ya subsanado(s), en revisión de Contratos</div>' : '') + '</div>';
}
/** PDF de observaciones. bloques = [{ h: título del bloque, nivel: 2|3, tarjeta: html, ventas: [] }] */
function resPdf_(nombre, titulo, bloques) {
  const html = '<html><head><meta charset="utf-8"></head><body style="font-family:Arial,sans-serif;color:#1F2937;font-size:12px">'
    + '<div style="border-bottom:3px solid #0C1A3D;padding-bottom:6px;margin-bottom:10px"><b style="font-size:16px;color:#0C1A3D">' + aviEsc_(titulo) + '</b><br><span style="color:#667085">Contratos y Cobranzas · Grupo MG · ' + Utilities.formatDate(new Date(), 'America/Lima', 'dd/MM/yyyy HH:mm') + '</span></div>'
    + (bloques.length ? bloques.map(b => (b.h ? '<h' + (b.nivel || 3) + ' style="margin:14px 0 6px;color:#0C1A3D' + (b.nivel === 2 ? ';border-bottom:1px solid #D9DEE8;padding-bottom:4px' : '') + '">' + b.h + '</h' + (b.nivel || 3) + '>' : '') + (b.tarjeta || '') + (b.ventas || []).map(resVentaPdf_).join('')).join('') : '<p>🎉 Sin observaciones pendientes.</p>')
    + '</body></html>';
  return Utilities.newBlob(html, 'text/html', 'obs.html').getAs('application/pdf').setName(nombre + '.pdf');
}
/** Excel + PDF; si el PDF falla, igual sale el correo con el Excel (aviNR_ ajusta el texto). */
function resConPdf_(xls, pdf) { const r = [xls]; try { r.push(pdf()); } catch (z) {} return r; }
const resPorVen_ = l => { const m = {}; l.forEach(x => (m[x.vendedor || '—'] = m[x.vendedor || '—'] || []).push(x)); return m; };
const resNota_ = (que) => '<p>📎 Adjuntos: <b>Excel</b> con ' + que + ' (hojas Ventas, Observaciones pendientes y Resumen) y <b>PDF</b> con el detalle de cada observación.</p>';
const resPie_ = c => '<p><a href="' + aviEsc_(c.portal) + '">Abrir el Cuadro de Revisiones</a></p><p style="color:#667;font-size:12px">Resumen automático de Contratos y Cobranzas · Grupo MG.</p></div>';
const resFilaObs_ = x => '<tr><td style="padding:6px;border:1px solid #D9DEE8;vertical-align:top"><b>' + aviEsc_(x.cliente) + '</b><br><small>' + aviEsc_(aviSub_(x) + ' · ' + aviCap_(x.mes)) + '</small></td>'
  + '<td style="padding:6px;border:1px solid #D9DEE8;vertical-align:top">' + (x.pend.length ? '<b style="color:#B42318">🔴 ' + x.pend.length + '</b> ' + aviEsc_(x.pend.map(p => p.punto).join(' / ')) : '') + (x.rev.length ? '<br><span style="color:#B54708">🕓 ' + x.rev.length + ' en revisión</span>' : '') + '</td>'
  + '<td style="padding:6px;border:1px solid #D9DEE8;vertical-align:top;white-space:nowrap;color:' + (x.dias != null && x.dias <= 0 ? '#B42318' : '#1F2937') + '">' + (x.lim ? aviEsc_(fmtPlazo_(x.lim)) + (x.dias < 0 ? '<br><b>vencido</b>' : x.dias === 0 ? '<br><b>vence hoy</b>' : '') : '—') + '</td></tr>';
const resTabla_ = l => '<table style="border-collapse:collapse;width:100%"><tr style="background:#0C1A3D;color:#fff"><th style="padding:6px;text-align:left">Venta</th><th style="padding:6px;text-align:left">Qué falta</th><th style="padding:6px;text-align:left">Plazo</th></tr>' + l.map(resFilaObs_).join('') + '</table>';

/** Cierre más reciente que aparece en la base. */
function resCierre_(B) { const k = Math.max.apply(null, B.map(x => aviMesK_(x.mes)).concat([-1])); return { k: k, mes: (B.find(x => aviMesK_(x.mes) === k) || {}).mes || '' }; }

/** 👤 VENDEDOR: sus ventas con observaciones; Excel con todas sus ventas; PDF con sus observaciones. */
function resVendedores_(c, B, m) {
  const ci = resCierre_(B), fijos = c.venCopia ? aviMails_(c.copia) : [], out = [];
  [...new Set(B.filter(resConObs_).map(x => x.vendedor).filter(Boolean))].sort().forEach(v => {
    const L = B.filter(x => norm_(x.vendedor) === norm_(v)), ob = L.filter(resConObs_), cc = L.filter(x => aviMesK_(x.mes) === ci.k), np = ob.filter(x => x.pend.length).length;
    const nom = aviCap_(v), arch = 'Observaciones ' + nom + ' - ' + Utilities.formatDate(new Date(), 'America/Lima', 'dd-MM-yyyy');
    const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F2937;max-width:820px"><p>Hola ' + aviEsc_(aviCap_(String(v).split(' ')[0])) + ',</p><p>Este es el resumen de tus ventas con observaciones pendientes.</p>'
      + resMotiva_(ob, 'VEN', c) + (cc.length ? aviTarjeta_(v, ci.mes, cc, '👤 ' + String(v).toUpperCase()) : '')
      + '<h3 style="margin:14px 0 6px">Ventas con observaciones (' + ob.length + ')</h3>' + resTabla_(ob)
      + '<p>Entra al portal, marca en cada expediente los puntos que ya subsanaste y adjunta el sustento. Si el plazo venció, pide habilitación desde el expediente.</p>'
      + resNota_('todas tus ventas') + resPie_(c);
    out.push({ tipo: 'RESUMEN VENDEDOR', nombre: v, para: m[norm_(v)] || '', cc: fijos, asunto: '📌 Tus observaciones pendientes · ' + nom + ' · ' + np + ' venta' + (np === 1 ? '' : 's') + ' por subsanar',
      html: html, texto: 'Hola ' + nom + ', tienes ' + ob.length + ' ventas con observaciones. Excel y PDF adjuntos.\n' + resMotivaTxt_(ob) + c.portal, exps: ob.map(x => x.id),
      adj: () => resConPdf_(resExcel_(arch, 'Ventas de ' + nom, L, [['Mes de cierre', 'mes'], ['Proyecto', 'proyecto']]), () => resPdf_(arch, 'Observaciones pendientes · ' + nom, [{ tarjeta: cc.length ? aviTarjeta_(v, ci.mes, cc, '👤 ' + String(v).toUpperCase()) : '', ventas: ob }])) });
  });
  return out;
}
/** Adjuntos del resumen de un jefe (lo usa aviJefes_): Excel con TODAS las ventas del equipo + PDF por vendedor. */
function resAdjJefe_(j, cierre, L, ci) {
  const nom = aviCap_(j), arch = 'Equipo ' + nom + ' - ' + aviCap_(cierre), ob = L.filter(resConObs_), pv = resPorVen_(ob);
  const adj = [resExcel_(arch, 'Ventas del equipo ' + nom, L, [['Vendedor', 'vendedor'], ['Mes de cierre', 'mes'], ['Proyecto', 'proyecto']])];
  try { adj.push(resPdf_('Observaciones ' + arch, 'Observaciones pendientes · Equipo ' + String(j).toUpperCase(), [{ tarjeta: ci.length ? aviTarjeta_(j, cierre, ci) : '' }].concat(Object.keys(pv).sort().map(v => ({ h: '👤 ' + aviEsc_(v) + ' · ' + pv[v].length + ' venta' + (pv[v].length > 1 ? 's' : ''), ventas: pv[v] }))))); } catch (z) {}   // si el PDF falla, el correo sale igual con el Excel
  return adj;
}
/** 🏢 GERENCIA Y ASISTENTE COMERCIAL: todas las observaciones, por jefe y vendedor. Destinatarios: Accesos con rol GERENTE o ASISTENTE COMERCIAL, activos y con correo. */
function resGerencia_(c, B) {
  const ci = resCierre_(B), fijos = c.gerCopia ? aviMails_(c.copia) : [], ob = B.filter(resConObs_), np = ob.filter(x => x.pend.length).length;
  const h = ss_().getSheetByName(HOJA_ACCESO), n = h.getLastRow(), dest = [];
  if (n >= 2) h.getRange(2, 1, n - 1, 6).getValues().forEach(r => { if (['GERENTE', 'ASISTENTE COMERCIAL'].indexOf(norm_(r[2])) >= 0 && norm_(r[5]) === 'SI') dest.push({ nombre: txt_(r[0]), rol: norm_(r[2]), correo: aviMails_(r[1])[0] || '' }); });
  const jefes = [...new Set(B.map(x => x.jefe).filter(j => j && !/vigencia/i.test(j)))].sort(), fecha = Utilities.formatDate(new Date(), 'America/Lima', 'dd-MM-yyyy');
  const tarjetas = jefes.map(j => ({ j: j, ci: B.filter(x => norm_(x.jefe) === norm_(j) && aviMesK_(x.mes) === ci.k), ob: ob.filter(x => norm_(x.jefe) === norm_(j)) })).filter(t => t.ci.length || t.ob.length);
  const cuadro = '<table style="border-collapse:collapse;width:100%;margin-top:6px"><tr style="background:#0C1A3D;color:#fff"><th style="padding:6px;text-align:left">Jefe · vendedor</th><th style="padding:6px">Ventas con obs.</th><th style="padding:6px">🔴 Por subsanar</th><th style="padding:6px">Vencidas</th></tr>'
    + tarjetas.map(t => { const pv = resPorVen_(t.ob); return '<tr style="background:#F4F6FA"><td style="padding:6px;border:1px solid #D9DEE8"><b>' + aviEsc_(String(t.j).toUpperCase()) + '</b></td><td style="padding:6px;border:1px solid #D9DEE8;text-align:center"><b>' + t.ob.length + '</b></td><td style="padding:6px;border:1px solid #D9DEE8;text-align:center"><b>' + t.ob.filter(x => x.pend.length).length + '</b></td><td style="padding:6px;border:1px solid #D9DEE8;text-align:center"><b>' + t.ob.filter(x => x.dias != null && x.dias < 0).length + '</b></td></tr>'
      + Object.keys(pv).sort().map(v => '<tr><td style="padding:4px 6px 4px 18px;border:1px solid #D9DEE8">' + aviEsc_(v) + '</td><td style="padding:4px;border:1px solid #D9DEE8;text-align:center">' + pv[v].length + '</td><td style="padding:4px;border:1px solid #D9DEE8;text-align:center">' + pv[v].filter(x => x.pend.length).length + '</td><td style="padding:4px;border:1px solid #D9DEE8;text-align:center;color:#B42318">' + (pv[v].filter(x => x.dias != null && x.dias < 0).length || '') + '</td></tr>').join(''); }).join('') + '</table>';
  const html = n2 => '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1F2937;max-width:820px"><p>Hola ' + aviEsc_(aviCap_(String(n2).split(' ')[0])) + ',</p><p>Este es el resumen de <b>todas las observaciones pendientes</b> de las ventas: ' + ob.length + ' ventas con observaciones, ' + np + ' con puntos por subsanar.</p>'
    + resMotiva_(ob, 'GER', c) + tarjetas.filter(t => t.ci.length).map(t => aviTarjeta_(t.j, ci.mes, t.ci)).join('')
    + '<h3 style="margin:14px 0 6px">Observaciones por jefe y vendedor</h3>' + cuadro
    + resNota_('todas las ventas') + resPie_(c);
  const arch = 'Observaciones pendientes - ' + fecha;
  const adj = () => resConPdf_(resExcel_('Revisiones de ventas - ' + fecha, 'Todas las ventas', B, [['Jefe de ventas', 'jefe'], ['Vendedor', 'vendedor'], ['Proyecto', 'proyecto'], ['Mes de cierre', 'mes']]),
    () => resPdf_(arch, 'Observaciones pendientes · todas las ventas', [].concat.apply([], tarjetas.map(t => { const pv = resPorVen_(t.ob); return [{ h: '👨‍💼 Equipo ' + aviEsc_(String(t.j).toUpperCase()), nivel: 2, tarjeta: t.ci.length ? aviTarjeta_(t.j, ci.mes, t.ci) : '' }].concat(Object.keys(pv).sort().map(v => ({ h: '👤 ' + aviEsc_(v) + ' · ' + pv[v].length, ventas: pv[v] }))); }))));
  return (dest.length ? dest : [{ nombre: 'Gerencia', rol: 'GERENTE', correo: '' }]).map(d => ({ tipo: 'RESUMEN GERENCIA', nombre: d.nombre, rol: d.rol, para: d.correo, cc: fijos,
    asunto: '🏢 Observaciones pendientes de ventas · ' + np + ' por subsanar · ' + Utilities.formatDate(new Date(), 'America/Lima', 'dd/MM/yyyy'), html: html(d.nombre),
    texto: 'Resumen de observaciones pendientes: ' + ob.length + ' ventas. Excel y PDF adjuntos.\n' + resMotivaTxt_(ob) + c.portal, exps: ob.map(x => x.id), adj: adj }));
}

/** 💪 Mensaje motivador según la urgencia: plazo vencido, por vencer (0 a 2 días) o a tiempo. quien = 'VEN' | 'JEFE' | 'GER'. */
function resMotiva_(ob, quien, c) {
  const l = ob.filter(x => x.pend.length && x.lim), ven = l.filter(x => x.dias < 0), pro = l.filter(x => x.dias >= 0 && x.dias <= 2).sort((a, b) => a.lim - b.lim);
  const s = n => n === 1 ? '' : 's', aviso = 'avísanos por <b>correo</b>' + (aviMails_(c.copia).length ? ' (' + aviEsc_(aviMails_(c.copia).join(', ')) + ')' : '') + ' y/o por <b>WhatsApp</b> para revisarla' + '$' + ' de inmediato';
  const caja = (bg, borde, col, tit, txt) => '<table role="presentation" style="width:100%;max-width:760px;border-collapse:collapse;margin:8px 0 12px"><tr><td style="background:' + bg + ';border-left:5px solid ' + borde + ';border-radius:8px;padding:12px 14px;font-family:Arial,sans-serif"><div style="font-size:15px;font-weight:bold;color:' + col + '">' + tit + '</div><div style="font-size:14px;color:#1F2937;margin-top:4px;line-height:1.45">' + txt + '</div></td></tr></table>';
  const quienV = { VEN: ['Tienes', 'tu', 'tus'], JEFE: ['Tu equipo tiene', 'su', 'sus'], GER: ['Hay', 'su', 'sus'] }[quien] || ['Hay', 'su', 'sus'];
  let h = '';
  if (ven.length) h += caja('#FDECEC', '#B42318', '#B42318', '⏰ ¡Aún se puede regularizar! ' + ven.length + ' venta' + s(ven.length) + ' con el plazo vencido',
    quienV[0] + ' <b>' + ven.length + ' venta' + s(ven.length) + '</b> cuyo plazo para subsanar ya venció. Subsánala' + s(ven.length) + ' <b>lo antes posible</b> desde el <a href="' + aviEsc_(c.portal) + '">portal</a> (marca los puntos y adjunta el sustento) y ' + aviso.replace('$', s(ven.length)) + '. '
    + (quien === 'VEN' ? '¡Cada venta subsanada te acerca a tu comisión! 💪' : quien === 'JEFE' ? 'Acompaña a tu equipo para cerrarlas hoy mismo: ¡cada venta subsanada suma para todo el equipo! 💪' : 'Pidamos a los equipos priorizarlas hoy mismo. 💪'));
  if (pro.length) h += caja('#FFF4E5', '#E07B00', '#B54708', '🔥 ¡Están a un paso! ' + pro.length + ' venta' + s(pro.length) + ' por vencer',
    quienV[0] + ' <b>' + pro.length + ' venta' + s(pro.length) + '</b> que vence' + (pro.length === 1 ? '' : 'n') + ' pronto (la más cercana: <b>' + aviEsc_(fmtPlazo_(pro[0].lim)) + '</b>). Sube las subsanaciones por el <a href="' + aviEsc_(c.portal) + '">portal</a> <b>antes de la fecha</b> y ' + aviso.replace('$', s(pro.length)) + '. ¡Con un pequeño esfuerzo hoy, quedan listas! 🚀');
  if (!h && l.length) h = caja('#E9F7EE', '#1E8E3E', '#1E7B34', '🌟 ¡Vas muy bien! Todo está dentro del plazo',
    'Las observaciones pendientes todavía están a tiempo. Subsánalas con anticipación desde el <a href="' + aviEsc_(c.portal) + '">portal</a> y avísanos por correo y/o WhatsApp cuando estén listas. ¡Sigamos así! 👏');
  return h;
}
const resMotivaTxt_ = (ob) => { const l = ob.filter(x => x.pend.length && x.lim), v = l.filter(x => x.dias < 0).length, p = l.filter(x => x.dias >= 0 && x.dias <= 2).length;
  return (v ? '⏰ ' + v + ' venta(s) con plazo VENCIDO: subsánalas lo antes posible vía portal y avisa por correo y/o WhatsApp.\n' : '') + (p ? '🔥 ' + p + ' venta(s) por vencer: súbelas por el portal antes de la fecha.\n' : '') + (!v && !p && l.length ? '🌟 Todo está dentro del plazo: subsana con anticipación.\n' : ''); };

/* ---------- envío (tarea diaria) ---------- */
/** Inicio de esta ejecución (Apps Script corta a los 6 minutos; antes de los resúmenes ya corrieron los avisos y los de jefes). */
const RES_T0_ = Date.now();
const RES_TOCA = (f, ahora) => f === 'DIARIO' || (f === 'LUNES' && Utilities.formatDate(ahora, 'America/Lima', 'u') === '1');
/** Arma los resúmenes que tocan hoy; si enviar=true los envía (uno por persona y día; si se acaba el tiempo, sigue en 1 minuto). */
function resEnviar_(c, enviar) {
  const ahora = new Date(), dia = aviDia_(ahora), l = [];
  const vV = RES_TOCA(c.vendedores, ahora) || !enviar && c.vendedores !== 'NO', vG = RES_TOCA(c.gerencia, ahora) || !enviar && c.gerencia !== 'NO';
  if (!vV && !vG) return [];
  const B = aviBase_(ahora), m = aviCorreos_();
  if (vV) resVendedores_(c, B, m).forEach(e => l.push(e));
  if (vG) resGerencia_(c, B).forEach(e => l.push(e));
  if (!enviar) return l;
  const hechos = aviHechos_(), h = aviHoja_();
  for (let i = 0; i < l.length; i++) {
    const e = l[i], clave = 'RES|' + e.tipo + '|' + norm_(e.nombre) + '|' + dia; if (hechos[clave]) continue;
    if (Date.now() - RES_T0_ > 270000) { try { ScriptApp.newTrigger('avisosSigue').timeBased().after(60000).create(); } catch (z) {} break; }
    let res = 'ENVIADO';
    if (!e.para) res = 'SIN CORREO';   // sin correo en Accesos: no se manda solo a la copia (serían demasiados correos)
    else try {
      if (MailApp.getRemainingDailyQuota() < 1 + e.cc.length) res = 'SIN CUOTA (límite diario de Gmail)';
      else MailApp.sendEmail(aviNR_({ to: e.para, cc: e.cc.filter(x => x !== e.para).join(','), subject: e.asunto, htmlBody: e.html, body: e.texto, attachments: e.adj() }));
    } catch (err) { res = 'ERROR: ' + err.message; }
    // se anota apenas sale: si la ejecución se corta, lo enviado queda registrado y no se repite
    h.getRange(h.getLastRow() + 1, 1, 1, AVI_HDR.length).setValues([[new Date(), e.tipo, e.nombre, e.para, e.cc.join(', '), e.exps.join(', '), e.asunto, res, clave]]);
  }
  return l;
}
/** Continuación automática si el envío del día no terminó (la crea resEnviar_ y se borra sola). */
function avisosSigue() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'avisosSigue').forEach(t => ScriptApp.deleteTrigger(t));
  resEnviar_(aviCfg_(), true);
}
/** Prueba: arma UN resumen real (el vendedor con más observaciones / la gerencia) y lo envía solo a "para". */
function resPrueba_(tipo, para) {
  const c = aviCfg_(), B = aviBase_(new Date());
  const l = tipo === 'VENDEDOR' ? resVendedores_(c, B, aviCorreos_()).sort((a, b) => b.exps.length - a.exps.length) : resGerencia_(c, B), e = l[0];
  if (!e) throw new Error('No hay observaciones pendientes para armar la prueba.');
  const aviso = '<p style="background:#EEF1F7;padding:8px;font-family:Arial;font-size:13px">Prueba: este resumen saldría a <b>' + aviEsc_(e.para || '(sin correo: ' + e.nombre + ' no tiene correo en Accesos)') + '</b>' + (e.cc.length ? ' con copia a <b>' + aviEsc_(e.cc.join(', ')) + '</b>' : '') + (tipo === 'GERENCIA' && l.length > 1 ? ' (y a ' + aviEsc_(l.slice(1).map(x => x.nombre).join(', ')) + ')' : '') + '.</p>';
  MailApp.sendEmail(aviNR_({ to: para, subject: '[PRUEBA] ' + e.asunto, htmlBody: aviso + e.html, body: e.texto, attachments: e.adj() }));
  return { para: para, asunto: e.asunto };
}
