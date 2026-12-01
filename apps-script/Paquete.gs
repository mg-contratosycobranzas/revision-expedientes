/**
 * ⚡ MODO INSTANTÁNEO — PAQUETE (archivo independiente; se conecta solo con Code.gs).
 *
 * Problema: cada consulta a Google tarda 2–3 s como mínimo, y abrir un expediente hace varias (detalle, ficha,
 * puntos, habilitación) que vuelven a leer las hojas: 15–30 s.
 *
 * Solución: el portal pide UNA vez el "paquete" con todo lo que la persona puede ver (lista, detalle, ficha,
 * puntos y habilitación de cada expediente) y lo guarda en el equipo. Abrir un expediente ya no consulta a Google.
 *
 * Cómo se arma sin duplicar reglas: durante el armado, ss_(), sesion_() y misExpedientes() se reemplazan por
 * versiones "con memoria" (cada hoja se lee UNA sola vez y queda en memoria). Luego se llaman las MISMAS funciones
 * de siempre (detalle, ficha, puntosEstado, habEstado) para cada expediente. Así el resultado es idéntico al
 * de abrir el expediente normal, pero en milisegundos. Al terminar se restauran las funciones originales.
 * Solo se lee: el armado no escribe en ninguna hoja.
 *
 * Vigencia: el paquete lleva la versión de datos (verDatos_). Cualquier guardado desde el portal o edición directa
 * en el Sheet cambia esa versión; el portal lo nota y pide el paquete nuevo en segundo plano.
 * El paquete COMÚN se arma una sola vez por versión (para todos) y cada persona recibe solo lo que puede ver.
 * Ambos quedan 30 minutos en caché; el último paquete común, 6 horas (para seguir desde ahí aunque nadie entre en un rato).
 * Si Google está lento y no alcanza el tiempo, se guarda lo avanzado y la siguiente consulta CONTINÚA desde ahí
 * (los que faltan se abren de la forma normal mientras tanto). ⚡ Se habilita por persona con el permiso "instantaneo".
 */
try {
  if (PERMISOS.indexOf('instantaneo') < 0) PERMISOS.push('instantaneo');   // ⚡ se habilita por persona en Accesos
  ['paquete', 'paqVerificar', 'dnisVisibles'].forEach(f => {
    if (API_PUBLICA.indexOf(f) < 0) API_PUBLICA.push(f);
    if (SOLO_LECTURA.indexOf(f) < 0) SOLO_LECTURA.push(f);
  });
} catch (e) {}

const PAQ_MAX_MS = 60000, PAQ_SEG = 1800, PAQ_SEG_ULT = 21600, PAQ_TROZO = 90000, PAQ_SUPER = '__paquete_comun__', PAQ_FRESCO_MS = 90000, PAQ_FULL_MS = 30 * 60000;
const PAQ_SIGUE_MS = 20000;     // paquete a medias: se continúa 20 s después (no hay que esperar los 90 s)
const PAQ_REPASO_MS = 15000;    // por armado, como máximo 15 s para volver a armar los que tienen más de 30 min (sin cambios)

/* ---------------- memoria de hojas (solo lectura) ---------------- */
function paqProxy_(obj, real) {
  return new Proxy(obj, { get: (t, p) => {
    if (p in t) return t[p];
    const r = typeof real === 'function' ? real() : real, v = r[p];
    return typeof v === 'function' ? v.bind(r) : v;
  } });
}
function paqHoja_(real) {
  const H = { _v: null, _d: null, _f: null, _dv: null, _mr: {}, _lr: null, _lc: null };
  const lr = () => H._lr != null ? H._lr : (H._lr = real.getLastRow()), lc = () => H._lc != null ? H._lc : (H._lc = real.getLastColumn());
  const grid = k => {
    if (H[k]) return H[k];
    const n = Math.max(lr(), 1), m = Math.max(lc(), 1), rg = real.getRange(1, 1, n, m);
    H[k] = k === '_v' ? rg.getValues() : k === '_d' ? rg.getDisplayValues() : k === '_f' ? rg.getFormulas() : rg.getDataValidations();
    return H[k];
  };
  const corte = (k, r, c, nr, nc) => {
    const g = grid(k), vacio = k === '_dv' ? null : '', out = [];
    for (let i = 0; i < nr; i++) {
      const fila = g[r - 1 + i], o = new Array(nc);
      for (let j = 0; j < nc; j++) { const v = fila ? fila[c - 1 + j] : undefined; o[j] = v === undefined ? vacio : v; }
      out.push(o);
    }
    return out;
  };
  const hoja = {
    getName: () => real.getName(), getSheetId: () => real.getSheetId(), getLastRow: lr, getLastColumn: lc,
    getRange: function (a, b, c, d) {
      if (typeof a !== 'number') return real.getRange.apply(real, arguments);   // notación A1: directo a la hoja real
      const r = a, col = b || 1, nr = c || 1, nc = d || 1;
      let rr = null; const realRg = () => rr || (rr = real.getRange(r, col, nr, nc));
      const rng = {
        getValues: () => corte('_v', r, col, nr, nc), getDisplayValues: () => corte('_d', r, col, nr, nc),
        getFormulas: () => corte('_f', r, col, nr, nc), getDataValidations: () => corte('_dv', r, col, nr, nc),
        getValue: () => corte('_v', r, col, 1, 1)[0][0], getDisplayValue: () => corte('_d', r, col, 1, 1)[0][0],
        getFormula: () => corte('_f', r, col, 1, 1)[0][0], getDataValidation: () => corte('_dv', r, col, 1, 1)[0][0],
        getRow: () => r, getColumn: () => col, getNumRows: () => nr, getNumColumns: () => nc, getLastRow: () => r + nr - 1, getLastColumn: () => col + nc - 1,
        getSheet: () => hoja,
        getMergedRanges: () => { const k = r + ',' + col + ',' + nr + ',' + nc; return H._mr[k] || (H._mr[k] = realRg().getMergedRanges()); }
      };
      return paqProxy_(rng, realRg);   // cualquier otra cosa (incluso escribir) va a la hoja real
    }
  };
  return paqProxy_(hoja, real);
}
function paqLibro_(real) {
  const hojas = {};
  const libro = { getSheetByName: n => { if (!(n in hojas)) { const h = real.getSheetByName(n); hojas[n] = h ? paqHoja_(h) : null; } return hojas[n]; }, getId: () => real.getId() };
  return paqProxy_(libro, real);
}

/** Ejecuta fn con ss_ / sesion_ / misExpedientes en memoria y luego deja todo como estaba. */
function paqConMemoria_(fn) {
  const G = (function () { return this; })() || globalThis, orig = { ss_: G.ss_, sesion_: G.sesion_, misExpedientes: G.misExpedientes };
  const libro = paqLibro_(orig.ss_()), ses = {}, exps = {};
  G.ss_ = () => libro;
  G.sesion_ = t => t === PAQ_SUPER ? paqSuper_() : (ses[t] || (ses[t] = orig.sesion_(t)));
  G.misExpedientes = t => JSON.parse(exps[t] || (exps[t] = JSON.stringify(orig.misExpedientes(t))));   // copia nueva cada vez, como hoy
  // si este motor no permite el reemplazo (p. ej. ss_ no es una función global), se arma sin memoria: más lento pero igual de correcto
  let ok = false; try { ok = ss_() === libro; } catch (e) {}
  if (!ok) { G.ss_ = orig.ss_; G.sesion_ = orig.sesion_; G.misExpedientes = orig.misExpedientes; return fn(); }
  try { return fn(); } finally { G.ss_ = orig.ss_; G.sesion_ = orig.sesion_; G.misExpedientes = orig.misExpedientes; }
}

/* ---------------- armado COMÚN (una sola vez por versión de datos, para todos) ----------------
 * Se arma con una sesión interna "Sistema" (rol ADMIN, todos los permisos): así contiene TODOS los expedientes,
 * con las fichas de ambas áreas. Luego a cada persona se le entrega solo lo que puede ver (paqParaUsuario_). */
function paqSuper_() {
  let per = [];
  try { per = conAreas_('ADMIN', permisosDe_('ADMIN', ''), 'Sistema', ''); } catch (e) {}
  if (!per || !per.length) try { per = PERMISOS.slice(); } catch (e) { per = []; }
  ['ver', 'revisar', 'cierre_ver', 'cierre_edit', 'sbs_ver', 'sbs_edit'].forEach(p => { if (per.indexOf(p) < 0) per.push(p); });
  return { fila: 0, nombre: 'Sistema', correo: '', rol: 'ADMIN', ref: '', permisos: per, como: '' };
}
const paqClon_ = o => o == null ? o : JSON.parse(JSON.stringify(o));
const paqObs_ = x => x.estado === 'OBSERVADO' || x.estado === 'SUBSANADO';
/* Huella de cada expediente: todo lo que usan su detalle, su ficha y sus puntos (filas de CONTROL, CIERRE, SBS,
 * BASE MAESTRA, SUBSANACIONES, SUBSANACION_PUNTOS y ANULADOS). Si la huella no cambió, se reutiliza lo ya armado.
 * Huella global: encabezados de CIERRE/SBS, CONTACTOS y ACCESO_WEB (si cambian, se arma todo de nuevo). */
function paqHuellas_() {
  const ss = ss_(), F = {}, md5 = t => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, t));
  const add = (id, r) => { id = String(id || '').trim(); if (/^EXP/i.test(id)) F[id] = (F[id] || '') + '|' + JSON.stringify(r); };
  const filas = (n, f0, colId) => { const h = ss.getSheetByName(n); if (!h) return; const lr = h.getLastRow(), lc = h.getLastColumn(); if (lr < f0 || lc < 1) return;
    h.getRange(f0, 1, lr - f0 + 1, lc).getValues().forEach((r, i) => add(r[colId], [n, f0 + i, r])); };
  filas(HOJA_CONTROL, 5, 0); filas(HOJA_CIERRE, 5, 0); filas(HOJA_SBS, 6, 0); filas(HOJA_BM, 5, 0);
  filas(HOJA_SUB, 2, 1); filas(typeof HOJA_PUN !== 'undefined' ? HOJA_PUN : 'SUBSANACION_PUNTOS', 2, 0); filas(typeof HOJA_ANU !== 'undefined' ? HOJA_ANU : 'ANULADOS', 2, 1);   // ANULADOS: el EXP está en la columna B
  let g = '';
  [[HOJA_CIERRE, 4], [HOJA_SBS, 5]].forEach(([n, k]) => { const h = ss.getSheetByName(n); if (h) g += JSON.stringify(h.getRange(1, 1, k, Math.max(h.getLastColumn(), 1)).getDisplayValues()); });
  ['CONTACTOS', HOJA_ACCESO].forEach(n => { const h = ss.getSheetByName(n); if (h && h.getLastRow() >= 1) g += JSON.stringify(h.getRange(1, 1, h.getLastRow(), Math.min(Math.max(h.getLastColumn(), 1), 6)).getValues()); });
  const H = {}; Object.keys(F).forEach(id => H[id] = md5(F[id]));
  return { porId: H, global: md5(g) };
}
function paqArmarComun_(prev) {
  const t0 = Date.now(), ver = verDatos_(), tk = PAQ_SUPER;
  return paqConMemoria_(() => {
    const lista = paqClon_(misExpedientes(tk)) || [];
    const hu = paqHuellas_(), mismoG = !!(prev && prev.h && prev.det && prev.hg === hu.global);
    const P = { v: ver, t: Date.now(), det: {}, fic: {}, pun: {}, ht: {}, falta: [], ms: 0, n: lista.length, h: hu.porId, hg: hu.global, rehechos: 0 };
    // ¿sirve lo armado antes? misma huella del expediente (y de lo global), sin error y, si está observado, con sus puntos
    const sirve = x => mismoG && prev.det[x.id] && !prev.det[x.id].error && prev.h[x.id] && prev.h[x.id] === hu.porId[x.id] && (!paqObs_(x) || (x.id in (prev.pun || {})));
    const armar = x => {
      const id = x.id; P.rehechos++;
      try { P.det[id] = paqClon_(typeof detalleCompleto_ === 'function' ? detalleCompleto_(tk, id) : detalle(tk, id)); } catch (e) { P.det[id] = { error: String(e.message || e) }; }
      delete P.fic[id]; try { P.fic[id] = paqClon_(ficha(tk, id)); } catch (e) {}
      delete P.pun[id]; if (paqObs_(x) && typeof puntosEstado === 'function') try { P.pun[id] = paqClon_(puntosEstado(tk, id)); } catch (e) {}
      P.ht[id] = Date.now();
    };
    // primero lo que más se abre: observados y en revisión, luego pendientes, luego aprobados (los más nuevos primero)
    const peso = x => x.anulado ? 4 : paqObs_(x) ? 0 : x.estado === 'COMPLETO' ? 2 : 1;
    const orden = lista.map((x, i) => ({ x: x, i: i })).sort((a, b) => peso(a.x) - peso(b.x) || b.i - a.i).map(o => o.x), viejos = [];
    orden.forEach(x => {
      const id = x.id;
      if (sirve(x)) {   // sin cambios: se reutiliza (lo de más de 30 min se repasa después, si alcanza el tiempo)
        P.det[id] = prev.det[id]; if (prev.fic[id]) P.fic[id] = prev.fic[id]; if (id in (prev.pun || {})) P.pun[id] = prev.pun[id];
        P.ht[id] = (prev.ht && prev.ht[id]) || prev.t || 0;
        if (Date.now() - P.ht[id] > PAQ_FULL_MS) viejos.push(x);
        return;
      }
      if (Date.now() - t0 > PAQ_MAX_MS) { P.falta.push(id); return; }   // no alcanzó el tiempo: queda para la siguiente consulta
      armar(x);
    });
    const tR = Date.now();
    viejos.sort((a, b) => P.ht[a.id] - P.ht[b.id]);
    for (let k = 0; k < viejos.length; k++) { if (Date.now() - t0 > PAQ_MAX_MS || Date.now() - tR > PAQ_REPASO_MS) break; armar(viejos[k]); }
    P.ms = Date.now() - t0;
    return P;
  });
}

/* ---------------- caché (en trozos: cada valor de caché admite ~100 KB) ---------------- */
function paqLeer_(clave) {
  const c = CacheService.getScriptCache(), n = Number(c.get(clave + '_n') || 0); if (!n) return null;
  const ks = []; for (let i = 0; i < n; i++) ks.push(clave + '_' + i);
  const m = c.getAll(ks), partes = ks.map(k => m[k]); if (partes.some(p => !p)) return null;
  return partes.join('');
}
function paqGuardar_(clave, txt, seg) {
  const c = CacheService.getScriptCache(), o = {}; let n = 0;
  for (let i = 0; i < txt.length; i += PAQ_TROZO) o[clave + '_' + (n++)] = txt.slice(i, i + PAQ_TROZO);
  if (n > 300) return;   // demasiado grande para la caché: se arma cada vez
  seg = seg || PAQ_SEG;
  try { c.putAll(o, seg); c.put(clave + '_n', String(n), seg); } catch (e) {}
}
const paqGz_ = o => Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(o), 'application/json')).getBytes());
const paqDesGz_ = b => JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b), 'application/x-gzip')).getDataAsString());

/** El paquete común para la versión v. Nunca deja a Google esperando:
 *  - si ya está armado para esa versión → ese;
 *  - si otra consulta lo está armando, o el último se armó hace menos de PAQ_FRESCO_MS (PAQ_SIGUE_MS si quedó a medias) → el último;
 *  - si no → se arma reutilizando todo lo que no cambió (paqArmarComun_ con el anterior) y se guarda aunque quede a medias,
 *    para que la siguiente consulta continúe desde ahí.
 *  forzar: arma siempre (para el control de calidad). Devuelve null si no hay ninguno y otro lo está armando. */
function paqComun_(v, forzar) {
  const c = CacheService.getScriptCache(), flag = 'paqc_armando';
  let gz = forzar ? null : paqLeer_('paqc_' + v);
  if (gz) return paqDesGz_(gz);
  const gl = paqLeer_('paqc_ultimo'), ult = gl ? paqDesGz_(gl) : null;
  const medias = !!(ult && ult.falta && ult.falta.length);
  if (!forzar && ult && (c.get(flag) || Date.now() - ult.t < (medias ? PAQ_SIGUE_MS : PAQ_FRESCO_MS))) return ult;
  if (!forzar && !ult && c.get(flag)) return null;
  c.put(flag, '1', Math.ceil(PAQ_MAX_MS / 1000) + 30);
  try {
    const P = paqArmarComun_(ult);
    const z = paqGz_(P);
    if (!P.falta.length) paqGuardar_('paqc_' + P.v, z);
    paqGuardar_('paqc_ultimo', z, PAQ_SEG_ULT);   // también a medias: la siguiente consulta continúa desde aquí
    return P;
  } finally { c.remove(flag); }
}

/* ---------------- lo que le toca a cada persona ---------------- */
/** Ficha tal como la recibiría esa persona: áreas que no puede ver → oculto; áreas que no puede editar → solo lectura. */
function paqFichaPara_(u, f) {
  if (!f) return f;
  const r = paqClon_(f);
  Object.keys(FICHA_HOJAS).forEach(a => {
    if (!puedeArea_(u, a, 'ver')) { r[a] = { oculto: true }; return; }
    if (r[a] && !r[a].oculto) r[a].soloLectura = !puedeArea_(u, a, 'edit');
  });
  return r;
}
function paqParaUsuario_(token, C) {
  return paqConMemoria_(() => {
    const u = sesion_(token), lista = paqClon_(misExpedientes(token)) || [];
    const revisa = !!(u.permisos && u.permisos.indexOf('revisar') >= 0);
    const P = { v: C.v, t: C.t, rehechos: C.rehechos, lista: lista, det: {}, fic: {}, pun: {}, hab: {}, falta: [], tab: null, cal: null, ms: C.ms, armado: C.t };
    lista.forEach(x => {
      const id = x.id;
      if (!(id in C.det)) { P.falta.push(id); return; }
      P.det[id] = C.det[id];
      if (revisa && C.fic[id]) P.fic[id] = paqFichaPara_(u, C.fic[id]);
      if (paqObs_(x)) {
        if (id in C.pun) P.pun[id] = C.pun[id];
        if (typeof habEstado === 'function') try { P.hab[id] = paqClon_(habEstado(token, id)); } catch (e) {}
      }
    });
    if (typeof puntosTablero === 'function' && lista.some(paqObs_)) try { P.tab = paqClon_(puntosTablero(token)); } catch (e) {}
    try { P.cal = paqClon_(calendario(token)); } catch (e) {}
    return P;
  });
}

/**
 * El portal: paquete(token, versionQueTengo).
 * Si su versión sigue vigente → { igual: true, v } (respuesta inmediata).
 * Si no → { v, gz } con el paquete de esa persona en JSON comprimido (gzip, base64).
 * Solo para la administración o quien tenga el permiso ⚡ "instantaneo" (en "Ver como" rige el permiso de la persona que se ve).
 */
function paquete(token, vCliente) {
  const u = sesion_(token);
  if (u.rol !== 'ADMIN' && (u.permisos || []).indexOf('instantaneo') < 0)
    throw new Error('⚡ El modo instantáneo no está disponible para su usuario. Consulte con Contratos y Cobranzas.');
  const v = verDatos_();
  if (vCliente && String(vCliente) === String(v)) return { igual: true, v: v };
  const C = paqComun_(v);
  if (!C) return { armando: true };                                   // otra consulta lo está armando: el portal vuelve a pedir en un rato
  const vp = C.falta && C.falta.length ? C.v + '~' + C.t : C.v, pend = C.v !== v || vp !== C.v;   // a medias: otra versión → el portal lo vuelve a pedir
  if (vCliente && String(vCliente) === String(vp)) return { igual: true, v: vp, pendiente: pend };
  const per = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, (u.permisos || []).join(',') + '|' + u.rol + '|' + (u.como || ''))).slice(0, 12);
  const clave = 'paq2_' + u.fila + '_' + per + '_' + vp + '_' + C.t;
  let gz = paqLeer_(clave);
  if (!gz) {
    const P = paqParaUsuario_(token, C);
    gz = paqGz_(P);
    if (!P.falta.length) paqGuardar_(clave, gz);
  }
  return { v: vp, gz: gz, pendiente: pend };
}

/**
 * Control de calidad (ADMIN, o ADMIN usando "Ver como"): compara, para n expedientes, lo que entrega el paquete
 * con lo que da abrir el expediente de la forma normal. Debe dar 0 diferencias.
 */
function paqVerificar(token, n) {
  const u = sesion_(token); if (u.rol !== 'ADMIN' && !u.como) throw new Error('Solo la administración.');
  const C = paqComun_(verDatos_());   // el último paquete común (ya no se arma todo de nuevo: tardaba más de 3 minutos)
  if (!C) throw new Error('El paquete se está armando. Intenta de nuevo en un minuto.');
  const P = paqParaUsuario_(token, C);
  const ids = Object.keys(P.det).sort((a, b) => (P.pun[b] ? 1 : 0) - (P.pun[a] ? 1 : 0)).slice(0, Math.max(1, Math.min(Number(n) || 10, 40)));
  const revisa = !!(u.permisos && u.permisos.indexOf('revisar') >= 0), dif = [];
  paqConMemoria_(() => {
    ids.forEach(id => {
      const x = P.lista.find(z => z.id === id) || {};
      const cmp = (tipo, a, b) => { if (JSON.stringify(a) !== JSON.stringify(b)) dif.push({ id: id, tipo: tipo, normal: JSON.stringify(a).slice(0, 300), paquete: JSON.stringify(b).slice(0, 300) }); };
      try { cmp('detalle', paqClon_(typeof detalleCompleto_ === 'function' ? detalleCompleto_(token, id) : detalle(token, id)), P.det[id]); } catch (e) { dif.push({ id: id, tipo: 'detalle', normal: 'ERROR ' + e.message, paquete: '' }); }
      if (revisa) try { cmp('ficha', paqClon_(ficha(token, id)), P.fic[id]); } catch (e) {}
      if (paqObs_(x) && typeof puntosEstado === 'function') try { cmp('puntos', paqClon_(puntosEstado(token, id)), P.pun[id]); } catch (e) {}
    });
  });
  return { revisados: ids.length, diferencias: dif.length, ejemplos: dif.slice(0, 5), usuario: u.nombre, armado: P.ms, faltan: C.falta ? C.falta.length : 0 };
}

/**
 * 🔎 Buscar por DNI: { "EXP-2026-171": "06832717", ... } solo de los expedientes que la persona puede ver.
 * El DNI del titular sale de BASE MAESTRA (columna I). Solo lee.
 */
function dnisVisibles(token) {
  const u = sesion_(token), ids = {}, out = {};
  (misExpedientes(token) || []).forEach(x => ids[x.id] = 1);
  let bm = null;
  if (typeof aviBM_ === 'function') try { bm = aviBM_(); } catch (e) {}
  if (!bm) {
    bm = {};
    ss_().getSheetByName(HOJA_BM).getRange(PRIMERA_FILA, 1, ULTIMA_FILA - PRIMERA_FILA + 1, 9).getDisplayValues()
      .forEach(r => { const id = String(r[0]).trim(); if (id) bm[id] = { dni: String(r[8]).trim() }; });
  }
  Object.keys(ids).forEach(id => { const d = bm[id] && bm[id].dni; if (d) out[id] = d; });
  return out;
}
