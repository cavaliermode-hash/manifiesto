/* Kick Off 2027 · Actualizar desde Excel (solo /staff del .com).
   Lee el Excel de telemarketing en el navegador, muestra los cambios contra lo publicado y, al confirmar,
   vuelve a cifrar los datos y los guarda en el servidor (publicar.php). El Excel no se sube: solo los datos cifrados. */
(function(root){
'use strict';
const N = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
const canonN = s => [...new Set(N(s).split(' ').filter(Boolean))].sort().join(' ');
const vacio = v => v == null || /^(-+|NA|N\/A|NINGUNO|NINGUNA)?$/i.test(String(v).trim());
const tcase = s => String(s || '').toLowerCase().replace(/(^|[\s(\/-])([a-záéíóúñü])/g, (m, a, b) => a + b.toUpperCase()).replace(/\b(De|Del|La|Las|Los|Y)\b/g, w => w.toLowerCase());
const MES = ['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const fcorta = f => { const [, m, d] = String(f || '').split('-'); return f ? `${+d} ${MES[+m - 1]}` : ''; };
const LOCAL_NOTE = {k:'tr', t:'Participante local: solo invitación al evento; no aplica hospedaje.'};

/* ---------- lectura de celdas ---------- */
function val(v){
  if(v == null) return null;
  if(v instanceof Date) return v;
  if(typeof v === 'object'){
    if('result' in v) return val(v.result);
    if(v.richText) return v.richText.map(t => t.text).join('');
    if('text' in v) return v.text;
    if(v.error) return null;
  }
  return v;
}
const p2 = n => String(n).padStart(2, '0');
function fecha(v){ /* -> {f:'YYYY-MM-DD', fix:bool} */
  v = val(v); if(vacio(v)) return null; let y, m, d;
  if(v instanceof Date){ y = v.getUTCFullYear(); m = v.getUTCMonth() + 1; d = v.getUTCDate(); }
  else if(typeof v === 'number'){ const t = new Date(Math.round((v - 25569) * 864e5)); y = t.getUTCFullYear(); m = t.getUTCMonth() + 1; d = t.getUTCDate(); }
  else { const s = String(v).trim(); let k;
    if((k = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) [, y, m, d] = k.map(Number);
    else if((k = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})/))){ d = +k[1]; m = +k[2]; y = +k[3]; if(y < 100) y += 2000; }
    else return null; }
  let fix = false; if(y === 2026 && m === 1){ y = 2027; fix = true; } /* el Excel trae a veces enero 2026 por enero 2027 */
  return {f:`${y}-${p2(m)}-${p2(d)}`, fix};
}
function hora(v){
  v = val(v); if(vacio(v)) return '';
  let min;
  if(v instanceof Date) min = v.getUTCHours() * 60 + v.getUTCMinutes() + (v.getUTCSeconds() >= 30 ? 1 : 0);
  else if(typeof v === 'number') min = Math.round((v % 1) * 1440) % 1440;
  else { const k = String(v).match(/(\d{1,2}):(\d{2})/); if(!k) return ''; min = +k[1] * 60 + +k[2]; }
  min = (min + 1440) % 1440; return `${p2(Math.floor(min / 60))}:${p2(min % 60)}`;
}
const txt = v => { v = val(v); if(v instanceof Date) return isNaN(v) ? '' : v.toISOString().slice(0, 10); return vacio(v) ? '' : String(v).replace(/\s+/g, ' ').trim(); };
const num = v => { v = val(v); if(typeof v === 'number') return Math.round(v * 100) / 100; const s = txt(v).replace(/[$,\s]/g, ''); return s && !isNaN(+s) ? Math.round(+s * 100) / 100 : 0; };

/* ---------- Excel -> filas ----------
   Lector propio del .xlsx (zip + XML) para tomar siempre el valor guardado de cada celda, incluidas las fórmulas. */
const XE = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (m, n) => String.fromCharCode(+n)).replace(/&#x([0-9a-f]+);/gi, (m, n) => String.fromCharCode(parseInt(n, 16))).replace(/&amp;/g, '&');
const colN = a => { let n = 0; for(const ch of a) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
async function hojas(buf){
  const Z = root.JSZip || (typeof require === 'function' ? require('jszip') : null), zip = await Z.loadAsync(buf);
  const rd = async p => { const f = zip.file(p); return f ? f.async('string') : ''; };
  const ss = [], sx = await rd('xl/sharedStrings.xml');
  (sx.match(/<si>[\s\S]*?<\/si>/g) || []).forEach(si => ss.push(XE((si.match(/<t[^>]*>[\s\S]*?<\/t>/g) || []).map(t => t.replace(/<[^>]+>/g, '')).join(''))));
  const wbx = await rd('xl/workbook.xml'), rel = await rd('xl/_rels/workbook.xml.rels'), tg = {};
  (rel.match(/<Relationship [^>]*>/g) || []).forEach(r => { const id = (r.match(/Id="([^"]+)"/) || [])[1], t = (r.match(/Target="([^"]+)"/) || [])[1]; if(id && t) tg[id] = t.replace(/^\/?(xl\/)?/, 'xl/'); });
  const out = [];
  for(const sh of (wbx.match(/<sheet [^>]*>/g) || [])){
    const name = XE((sh.match(/name="([^"]*)"/) || [])[1] || ''), id = (sh.match(/r:id="([^"]+)"/) || [])[1], x = await rd(tg[id] || '');
    const rows = {};
    for(const m of x.matchAll(/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)){
      const [, cl, rn, at, inner] = m; if(!inner) continue; const t = (at.match(/ t="([^"]+)"/) || [])[1] || 'n';
      let v = (inner.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/) || [])[1];
      if(t === 'inlineStr') v = (inner.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || []).map(q => q.replace(/<[^>]+>/g, '')).join('');
      if(v == null) continue; v = XE(v);
      const val = t === 's' ? ss[+v] : t === 'str' || t === 'inlineStr' ? v : t === 'b' ? v === '1' : t === 'e' ? null : (v === '' ? null : +v);
      (rows[rn] = rows[rn] || [])[colN(cl)] = val;
    }
    out.push({name, rows, maxR: Math.max(0, ...Object.keys(rows).map(Number))});
  }
  return out;
}
async function leerExcel(buf){
  const hs = (await hojas(buf)).sort((a, b) => (/concentrado/i.test(b.name) ? 1 : 0) - (/concentrado/i.test(a.name) ? 1 : 0));
  let ws = null, H = -1;
  for(const w of hs){ for(let r = 1; r <= Math.min(w.maxR, 40); r++){ const row = w.rows[r] || []; if(N(txt(row[1])) === 'NO.' && row.some(v => N(txt(v)) === 'ESTATUS')){ ws = w; H = r; break; } } if(ws) break; }
  if(!ws) throw new Error('No encontré la tabla del concentrado (encabezado "No." y "ESTATUS").');
  const cell = (r, c) => (ws.rows[r] || [])[c], nc = Math.max(...[H, H - 1].map(r => (ws.rows[r] || []).length));
  const head = [], lab = [];
  for(let c = 1; c <= nc; c++){ head[c] = N(txt(cell(H, c))); lab[c] = N(txt(cell(H - 1, c))); }
  const col = (re, from) => { for(let c = from || 1; c <= nc; c++) if(re.test(head[c])) return c; return 0; };
  const C = {st: col(/^ESTATUS$/), rol: col(/^ROL$/), n: col(/^NOMBRE$/), tel: col(/^TELEFONO/), mail: col(/^CORREO/),
    hab: col(/^COMPARTIR HABITACION/), est: col(/^ESTACIONAMIENTO$/), com: col(/^COMENTARIOS ADICIONALES/), tras: col(/^TRASLADO DE SU CIUDAD/),
    hs: col(/^HABITACION SENCILLA/), pern: col(/^PERNOCTA/), ext: col(/^EXTENSION/), seg: col(/^SEGUIMIENTO/),
    pnr: col(/^PNR$/), cli: col(/^CLAVE DE AEROLINEA LLEGADA/), clr: col(/^CLAVE DE AEROLINEA REGRESO/),
    tar: col(/^TARIFA$/), iva: col(/^IVA$/), otr: col(/^OTROS/), tot: col(/^TOTAL$/)};
  C.eq = []; for(let c = 1; c <= nc; c++) if(/EQUIPAJE/.test(head[c])) C.eq.push(c);
  const falta = ['st', 'n'].filter(k => !C[k]); if(falta.length) throw new Error('Faltan columnas en el Excel: ' + falta.join(', '));
  /* grupos de vuelo: rótulos "VUELO | CONEXIÓN I / DESTINO IDA / DESTINO REGRESO / CONEXIÓN II" sobre FECHA·VUELO·ORIGEN·DESTINO·SALE·LLEGA */
  const G = {}, ORD = [['CONEXION I', 'c1'], ['DESTINO IDA', 'ida'], ['DESTINO REGRESO', 'reg'], ['CONEXION II', 'c2']];
  for(let c = 1; c <= nc; c++){ const l = lab[c].replace(/^VUELO\s*\|\s*/, ''); const k = ORD.find(([t]) => l === t); if(k && /^FECHA/.test(head[c]) && /^VUELO/.test(head[c + 1])) G[k[1]] = c; }
  if(Object.keys(G).length < 4){ const fs = []; for(let c = 1; c < nc; c++) if(/^FECHA$/.test(head[c]) && /^VUELO/.test(head[c + 1])) fs.push(c); ['c1', 'ida', 'reg', 'c2'].forEach((k, i) => { if(fs[i] && !G[k]) G[k] = fs[i]; }); }
  const filas = [];
  for(let r = H + 1; r <= ws.maxR; r++){
    const g = c => c ? cell(r, c) : null, n = txt(g(C.n));
    if(!n || N(n) === 'NOMBRE' || !(txt(g(1)) || txt(g(C.st)))) continue;
    const legs = {}, fixes = [];
    for(const k of ['c1', 'ida', 'reg', 'c2']){ const c = G[k]; if(!c) continue; const v = txt(g(c + 1)); if(!v) continue;
      const f = fecha(g(c)); if(f && f.fix) fixes.push(k);
      legs[k] = {v: v.toUpperCase().replace(/\s+/g, ' '), f: f ? f.f : '', o: txt(g(c + 2)).toUpperCase(), d: txt(g(c + 3)).toUpperCase(), s: hora(g(c + 4)), l: hora(g(c + 5))}; }
    filas.push({n, nk: N(n), st: txt(g(C.st)).toUpperCase(), rol: txt(g(C.rol)), tel: txt(g(C.tel)), mail: txt(g(C.mail)).toLowerCase(),
      hab: txt(g(C.hab)), est: txt(g(C.est)), com: txt(g(C.com)), tras: txt(g(C.tras)), hs: txt(g(C.hs)), pern: txt(g(C.pern)), ext: txt(g(C.ext)), seg: txt(g(C.seg)),
      eq: C.eq.map(c => txt(g(c))).find(Boolean) || '', legs, fixes,
      cl: txt(g(C.pnr)).toUpperCase(), ci: txt(g(C.cli)).toUpperCase(), cr: txt(g(C.clr)).toUpperCase(),
      tarifa: num(g(C.tar)), iva: num(g(C.iva)), otros: num(g(C.otr)), total: num(g(C.tot))});
  }
  if(!filas.length) throw new Error('El Excel no tiene invitados debajo del encabezado.');
  return filas;
}

/* ---------- comparar y aplicar ---------- */
const LEGN = {c1:'Conexión de ida', ida:'Ida', reg:'Regreso', c2:'Conexión de regreso'};
const legTxt = l => l ? `${l.v.replace(/^AEROMEXICO\s*/, 'AM ')} ${fcorta(l.f)} ${l.o}→${l.d} ${l.s}–${l.l}` : 'sin vuelo';
const legEq = (a, b) => (!a && !b) || (a && b && ['v', 'f', 'o', 'd', 's', 'l'].every(k => String(a[k] || '') === String(b[k] || '')));
const habDe = v => { v = N(v); if(vacio(v)) return ''; if(/NO COMPARTIR|^NADIE$|SOLA|SOLO|INDIVIDUAL|SENCILLA/.test(v)) return 'nocomp'; return 'compartida'; };
const extDe = v => { const s = N(v); if(/NH/.test(s) && /(T2|TERMINAL 2)/.test(s)) return 'Hotel NH Terminal 2 (Aeropuerto CDMX)'; const t = tcase(v); return /^hotel/i.test(t) ? t : 'Hotel ' + t; };
const amt = s => { const m = String(s || '').match(/\$\s?([\d,]+(?:\.\d+)?)/); return m ? +m[1].replace(/,/g, '') : 0; };
const mx = n => '$' + (+n || 0).toLocaleString('es-MX', {minimumFractionDigits: 2, maximumFractionDigits: 2});
const ROL = r => { const s = N(r); return s === 'PROMOTOR' ? 'Promotor' : s === 'AGENTE' ? 'Agente' : tcase(r) || 'Invitado'; };

/* tel = {filas, tel, mail, ...} (Staff) · rep = {rep:{filas}} · kox = fechas de los eventos */
function comparar(xl, tel, rep, kox, evForzado){
  const T = JSON.parse(JSON.stringify(tel)), R = JSON.parse(JSON.stringify(rep));
  const byN = new Map(T.filas.map(x => [N(x.n), x])), repN = new Map(R.rep.filas.map(x => [N(x.n), x]));
  /* evento: el de la mayoría de los invitados del Excel que ya existen */
  const cuenta = {}; xl.forEach(e => { const x = byN.get(e.nk); if(x) (x.ev || []).forEach(k => cuenta[k] = (cuenta[k] || 0) + 1); });
  const ev = evForzado || Object.keys(cuenta).sort((a, b) => cuenta[b] - cuenta[a])[0];
  if(!ev || !kox[ev]) throw new Error('No reconozco a los invitados de este Excel en ningún evento publicado.');
  const E = kox[ev], cambios = [], avisos = [], nuevos = [], coms = []; let fix26 = 0;
  for(const e of xl){
    let x = byN.get(e.nk), y = repN.get(e.nk); const ch = [], nombre = tcase(e.n);
    if(x && !(x.ev || []).includes(ev)){ avisos.push(`${nombre}: aparece en este Excel pero está publicado en otro evento (${(x.ev || []).join(', ')}). No se modificó.`); continue; }
    if(!x){
      const vue = Object.keys(e.legs).length > 0, loc = /LOCAL/.test(N(e.st)), ter = /TERRESTRE/.test(N(e.st));
      x = {n: e.nk, st: e.st, rol: ROL(e.rol), rg: '', zn: '', ev: [ev], c1: null, ida: null, reg: null, c2: null, ci: '', cr: '', cl: '', tipo: loc ? 'local' : ter ? 'terrestre' : 'vuelo', hab: '', obs: '', com: [e.com, e.seg].filter(Boolean).join(' · ')};
      if(loc) Object.assign(x, {loc: 1, est: 0, notas: [LOCAL_NOTE]}); else Object.assign(x, {vu: 1, pe: 1});
      T.filas.push(x); byN.set(e.nk, x);
      if(e.tel){ T.tel = T.tel || {}; T.tel[e.nk] = e.tel.replace(/\D/g, '').slice(-10); }
      if(e.mail){ T.mail = T.mail || {}; T.mail[e.nk] = e.mail; }
      nuevos.push(nombre); avisos.push(`${nombre}: invitado nuevo, se publicó como "${x.tipo === 'local' ? 'local' : x.tipo === 'terrestre' ? 'traslado terrestre' : 'con vuelo'}". Revisa su tipo y su invitación.`);
    }
    if(!y){ y = {n: x.n, st: x.st, rol: x.rol, zn: x.zn || '', tr: '', ep: '', pern: x.tipo === 'vuelo', tras: false, tarifa: 0, iva: 0, otros: 0, total: 0, ev: [ev], tipo: x.tipo}; R.rep.filas.push(y); repN.set(e.nk, y); }
    /* estatus */
    if(e.st && N(e.st) !== N(x.st)){ ch.push(`Estatus: ${x.st || '—'} → ${e.st}`); x.st = e.st; }
    if(e.st) y.st = x.st;
    /* vuelos */
    const L = Object.assign({}, e.legs);
    { const A = L.ida || L.c1, Rg = L.reg; if(A && Rg && Rg.o && A.d && Rg.o !== A.d && Rg.d === A.d){ L.reg = Object.assign({}, Rg, {o: Rg.d, d: Rg.o}); avisos.push(`${nombre}: en el Excel el regreso viene ${Rg.o}→${Rg.d}; se toma ${Rg.d}→${Rg.o}. Corrígelo también en el Excel.`); } }
    for(const k of ['c1', 'ida', 'reg', 'c2']){ const nl = L[k] || null;
      if(!legEq(x[k], nl)){ ch.push(`${LEGN[k]}: ${legTxt(x[k])} → ${legTxt(nl)}`); x[k] = nl ? Object.assign({}, x[k] || {}, nl) : null; } }
    if(e.fixes.length) fix26++;
    { const A = x.ida || x.c1, B = x.reg || x.c2;
      if((A || B) && x.tipo !== 'vuelo'){ ch.push(`Tipo: ${x.tipo || '—'} → vuelo`); x.tipo = 'vuelo'; x.vu = 1; x.pe = 1; delete x.loc; }
    }
    if(!x.ida && !x.c1 && !x.reg && !x.c2 && x.tipo === 'vuelo' && /EMITID/.test(N(x.st))) avisos.push(`${nombre}: está emitido pero no tiene vuelos en el Excel.`);
    /* claves */
    for(const [k, t] of [['cl', 'Clave de reserva (PNR)'], ['ci', 'Clave de aerolínea (llegada)'], ['cr', 'Clave de aerolínea (regreso)']]){ const v = e[k] || ''; if(v !== (x[k] || '')){ ch.push(`${t}: ${x[k] || '—'} → ${v || '—'}`); x[k] = v; } }
    /* montos del boleto (Reporte) */
    for(const [k, t] of [['tarifa', 'Tarifa'], ['iva', 'IVA'], ['otros', 'Otros imp. + TUA'], ['total', 'Total']]){ if(Math.abs((+y[k] || 0) - e[k]) > 0.005){ ch.push(`${t}: ${mx(y[k])} → ${mx(e[k])}`); y[k] = e[k]; } }
    /* habitación */
    if(x.tipo !== 'local' && !x.loc){ const h = habDe(e.hab); if(h && h !== x.hab){ ch.push(`Habitación: ${x.hab === 'nocomp' ? 'sin compartir' : x.hab || '—'} → ${h === 'nocomp' ? 'sin compartir' : h}`); x.hab = h; } }
    { const a = amt(e.hs); if(a && a !== amt(x.hs)){ ch.push(`Habitación sencilla: ${x.hs ? mx(amt(x.hs)) : '—'} → ${mx(a)} por noche`); x.hs = e.hs; }
      else if(!a && x.hs){ ch.push(`Habitación sencilla: ${mx(amt(x.hs))} → sin costo`); delete x.hs; } }
    { const ok = !!amt(e.hs) && /S[IÍ] LA PAGA|LA PAGAR|PAGARA|ACEPTA/.test(N(e.hs + ' ' + e.seg)), pag = ok && /PAGAD[OA]|PAGO RECIBIDO|YA PAGO/.test(N(e.hs + ' ' + e.seg));
      if(ok !== !!x.hsOk){ ch.push(ok ? 'Habitación sencilla: el invitado la confirmó (la paga él)' : 'Habitación sencilla: ya no está confirmada'); if(ok) x.hsOk = 1; else delete x.hsOk; }
      if(pag !== !!x.hsPag){ ch.push(pag ? 'Habitación sencilla: pago recibido' : 'Habitación sencilla: pago pendiente (link de pago)'); if(pag) x.hsPag = 1; else delete x.hsPag; } }
    /* estacionamiento (solo se activa con evidencia en el Excel) */
    if((/ESTACIONAMIENTO/.test(N(e.tras)) || /^S[IÍ]$/.test(N(e.est))) && !x.est){ ch.push('Estacionamiento: incluido'); x.est = 1; }
    /* equipaje documentado (KO Agentes) */
    if(ev === 'agentes'){ const q = /NO REQUIER/.test(N(e.eq)) ? 'no' : /S[IÍ] REQUIER/.test(N(e.eq)) ? 'si' : '';
      if(q && q !== x.eq){ ch.push(`Equipaje documentado: ${q === 'si' ? 'sí requiere maleta' : 'no requiere'}`); x.eq = q; } }
    /* pernocta por ruta y extensión de hotel */
    { const pv = !vacio(e.pern) && !/^NO\b/.test(N(e.pern)), xv = !vacio(e.ext) && !/^NO\b/.test(N(e.ext)), A = x.ida || x.c1, B = x.reg || x.c2;
      const pr = pv && A && A.f && A.f < E.ini ? A.f : undefined, pr2 = (pv || xv) && B && B.f && B.f > E.fin ? B.f : undefined, ext = xv && pr2 ? extDe(e.ext) : undefined;
      if(pr !== x.pr){ ch.push(pr ? `Pernocta por ruta: llega el ${fcorta(pr)} (hospedaje desde esa noche)` : 'Pernocta por ruta de llegada: se quitó'); if(pr) x.pr = pr; else delete x.pr; }
      if(pr2 !== x.pr2){ ch.push(pr2 ? `Pernocta por ruta: regresa el ${fcorta(pr2)} (hospedaje hasta ese día)` : 'Pernocta por ruta de regreso: se quitó'); if(pr2) x.pr2 = pr2; else delete x.pr2; }
      if(ext !== x.ext){ ch.push(ext ? `Hotel de la pernocta de regreso: ${ext}` : 'Hotel de extensión: se quitó'); if(ext) x.ext = ext; else delete x.ext; }
      if(pv || xv) x.pern = e.pern || e.ext; else delete x.pern;
      if(pv && !pr && !pr2) avisos.push(`${nombre}: tiene pernocta en el Excel, pero sus vuelos están dentro de las fechas del evento.`); }
    /* coherencia de estatus y tipo */
    if(/^LOCAL/.test(N(x.st)) && x.tipo !== 'local') avisos.push(`${nombre}: su estatus es "${x.st}" pero está publicado como "${x.tipo}". Revisa si es local.`);
    if(/^TERRESTRE/.test(N(x.st)) && x.tipo !== 'terrestre') avisos.push(`${nombre}: su estatus es "${x.st}" pero está publicado como "${x.tipo}".`);
    y.tipo = x.tipo;
    if(e.com || e.seg) coms.push({n: nombre, t: [e.com, e.seg].filter(Boolean).join(' · ')});
    if(ch.length) cambios.push({n: nombre, ch});
  }
  if(fix26) avisos.unshift(`Las fechas de vuelo de ${fix26} invitado${fix26 === 1 ? '' : 's'} vienen en el Excel con año 2026; se toman como enero de 2027.`);
  /* invitados publicados que ya no vienen en el Excel */
  const enXl = new Set(xl.map(e => e.nk));
  T.filas.filter(x => (x.ev || []).includes(ev) && !enXl.has(N(x.n))).forEach(x => avisos.push(`${tcase(x.n)}: está publicado en este evento pero no aparece en el Excel. No se quitó.`));
  /* categoría de cada fila del Reporte (igual que al publicar desde soporte) */
  const fil = new Map(T.filas.map(x => [N(x.n), x]));
  R.rep.filas.forEach(z => { const r = fil.get(N(z.n)); delete z.cat; if(!r || /CANCEL/i.test(z.st || '')) return;
    const vue = [r.c1, r.ida, r.reg, r.c2].some(Boolean), cta = /por tu cuenta/i.test((r.notas || []).map(n => n.t).join(' '));
    z.cat = r.tipo === 'cuenta' ? 'cuenta' : r.tipo === 'local' ? 'local' : r.tipo === 'vuelo' ? 'vuelo' : r.tipo === 'terrestre' ? (cta ? 'cuenta' : 'terrestre') : r.loc ? 'local' : vue ? 'vuelo' : r.tc && !cta ? 'terrestre' : cta ? 'cuenta' : 'local'; });
  delete R.rep.totXls;
  return {ev, tel: T, rep: R, cambios, avisos, nuevos, coms, n: xl.length};
}

/* ---------- cifrar y publicar ---------- */
async function armar(d, T, R, pw){
  const Cf = root.Cifra || require('./cifra.js'), k = T._k || {};
  if(!k.tel || !k.rep) throw new Error('Falta la configuración de cifrado. Pide a soporte que vuelva a publicar una vez desde su lado.');
  const pub = {};
  for(const r of T.filas){ const c = canonN(r.n), id = await Cf.idDe(c); if(pub[id]) throw new Error('Nombre repetido: ' + r.n); pub[id] = await Cf.cifrar(r, c, 30000); }
  const telPub = Object.assign({}, T); delete telPub._k;
  const n = new Date(Date.now() - 6 * 3600e3).toISOString();
  const out = Object.assign({}, d, {pub, tel: await Cf.cifrar(telPub, k.tel), rep: await Cf.cifrar(R, k.tel), repc: await Cf.cifrar(R, k.rep),
    tel_s: await Cf.cifrar(T, pw), rep_s: await Cf.cifrar(R, pw), actualizado: n.slice(0, 10) + ' ' + n.slice(11, 16), rev: Date.now(), via: 'staff-excel'});
  delete out.enc;
  /* verificación */
  if((await Cf.descifrar(out.tel_s, pw)).filas.length !== T.filas.length) throw new Error('Verificación fallida (Staff).');
  await Cf.descifrar(out.repc, k.rep);
  return out;
}

const api = {leerExcel, comparar, armar, N, canonN};
if(typeof module !== 'undefined' && module.exports){ module.exports = api; return; }

/* ---------- interfaz (navegador) ---------- */
const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]));
const EVN = {promotores: 'KO Promotores', agentes: 'KO Agentes', wsg: 'KO WSG'};
let ST = null;
function css(){
  if(document.getElementById('kxl-css')) return;
  const s = document.createElement('style'); s.id = 'kxl-css';
  s.textContent = `#kxl{position:fixed;inset:0;z-index:9999;background:rgba(12,40,24,.55);display:flex;align-items:flex-start;justify-content:center;overflow:auto;padding:24px 12px}
#kxl .kx{background:#fff;color:#16301F;border-radius:16px;max-width:860px;width:100%;padding:22px 24px 26px;box-shadow:0 20px 60px rgba(0,0,0,.3);font:15px/1.45 inherit}
#kxl .kxb,#kxl .kxb>*{display:block;float:none;width:auto}#kxl .kxs{display:flex!important}#kxl .kxr{display:flex!important}#kxl .kxs>span{display:inline-block}#kxl h3{margin:0 0 4px;font-size:22px;color:#0F5A2E}#kxl .kxm2{color:#5C6B66;font-size:14px;margin:0 0 12px}
#kxl .kxd{border:2px dashed #B9D6C2;border-radius:12px;padding:18px;text-align:center;background:#F4FAF6;margin:10px 0}
#kxl .kxd input{font:inherit;max-width:100%}
#kxl .kxs{display:flex;gap:10px;flex-wrap:wrap;margin:12px 0}#kxl .kxs span{background:#E8F2EB;border-radius:999px;padding:4px 12px;font-weight:600;font-size:13.5px}
#kxl .kxa{background:#FFF7E6;border-left:4px solid #B7791F;border-radius:8px;padding:10px 14px;margin:10px 0;font-size:14px}#kxl .kxa ul{margin:4px 0 0;padding-left:18px}
#kxl .kxo{background:#EAF4EC;border-left:4px solid #1F7A3F;border-radius:8px;padding:10px 14px;margin:10px 0;font-size:14.5px}
#kxl .kxe{background:#FDECEA;border-left:4px solid #B3261E;border-radius:8px;padding:10px 14px;margin:10px 0}
#kxl .kxg{border:1px solid #D9E3DC;border-radius:10px;margin:8px 0;padding:10px 14px}#kxl .kxg b{display:block;margin-bottom:3px}#kxl .kxg ul{margin:0;padding-left:18px;font-size:14px}
#kxl details{margin:10px 0;font-size:14px}#kxl summary{cursor:pointer;font-weight:600;color:#0F5A2E}
#kxl .kxr{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-top:14px}#kxl input[type=password]{font:inherit;padding:9px 12px;border:1.5px solid #D9E3DC;border-radius:10px;min-width:220px}
#kxl button{font:600 15px inherit;border-radius:10px;padding:10px 16px;cursor:pointer;border:1.5px solid #0F5A2E}#kxl .kxp1{background:#0F5A2E;color:#fff}#kxl .kxp2{background:#fff;color:#0F5A2E}
#kxl button:disabled{opacity:.45;cursor:default}#kxl .kxx{float:right;border:0;background:none;font-size:22px;padding:0 4px;color:#5C6B66}`;
  document.head.appendChild(s);
}
const loadXL = () => root.JSZip ? Promise.resolve(root.JSZip) : new Promise((ok, ko) => { const sc = document.createElement('script'); sc.src = 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js'; sc.onload = () => ok(root.JSZip); sc.onerror = () => ko(new Error('No se pudo cargar el lector de Excel. Revisa tu conexión.')); document.head.appendChild(sc); });
async function datosFrescos(){ const r = await fetch('data.json?v=' + Date.now(), {cache: 'no-store'}); if(!r.ok) throw new Error('No se pudieron leer los datos publicados.'); return r.json(); }
function pwSes(){ try{ /* global stfSes */ const s = typeof stfSes === 'function' ? stfSes() : null; return s && s.pw ? s.pw : ''; }catch(e){ return ''; } }
const kox = () => (root.KO && root.KO.KOX) || {};
function pinta(h){ document.querySelector('#kxl .kxb').innerHTML = h; }
function abrir(){
  css(); cerrar();
  const m = document.createElement('div'); m.id = 'kxl'; m.innerHTML = `<div class="kx" role="dialog" aria-modal="true" aria-label="Actualizar desde Excel"><button class="kxx" type="button" aria-label="Cerrar">×</button>
    <h3>Actualizar desde Excel</h3><p class="kxm2">Sube el Excel de telemarketing del evento. Primero verás los cambios; nada se publica hasta que confirmes.</p><div class="kxb"></div></div>`;
  document.body.appendChild(m); m.querySelector('.kxx').onclick = cerrar; m.addEventListener('click', e => { if(e.target === m) cerrar(); });
  paso1();
}
function cerrar(){ const m = document.getElementById('kxl'); if(m) m.remove(); ST = null; }
function paso1(msg){
  pinta(`${msg ? `<div class="kxe">${esc(msg)}</div>` : ''}<div class="kxd"><p style="margin:0 0 8px"><b>Elige el archivo .xlsx</b> (Reporte de Telemarketing KO Promotores o KO Agentes)</p><input type="file" id="kxf" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"></div>
    <p class="kxm2">El archivo se lee en este navegador; no se sube completo. Al publicar solo se guardan los datos cifrados.</p>`);
  document.getElementById('kxf').onchange = async e => { const f = e.target.files[0]; if(!f) return; pinta('<p>Leyendo el Excel…</p>');
    try{ await loadXL(); const xl = await leerExcel(await f.arrayBuffer()); const pw = pwSes(); if(!pw) throw new Error('Vuelve a entrar a Staff con tu contraseña y repite.');
      const d = await datosFrescos(), T = await root.Cifra.descifrar(d.tel_s, pw), R = await root.Cifra.descifrar(d.rep_s, pw);
      const res = comparar(xl, T, R, kox()); ST = {f: f.name, xl, res, act: d.actualizado}; paso2(); }
    catch(err){ paso1(err.message || String(err)); } };
}
function paso2(){
  const r = ST.res;
  const lista = r.cambios.map(c => `<div class="kxg"><b>${esc(c.n)}</b><ul>${c.ch.map(t => `<li>${esc(t)}</li>`).join('')}</ul></div>`).join('');
  pinta(`<div class="kxs"><span>${esc(EVN[r.ev] || r.ev)}</span><span>${r.n} invitados en el Excel</span><span>${r.cambios.length} con cambios</span>${r.nuevos.length ? `<span>${r.nuevos.length} nuevos</span>` : ''}</div>
    ${r.avisos.length ? `<div class="kxa"><b>Revisa antes de publicar</b><ul>${r.avisos.map(a => `<li>${esc(a)}</li>`).join('')}</ul></div>` : ''}
    ${r.cambios.length ? lista : '<div class="kxo">No hay cambios: lo publicado ya coincide con este Excel.</div>'}
    ${r.coms.length ? `<details><summary>Comentarios de seguimiento del Excel (${r.coms.length}) · no se aplican solos</summary><ul>${r.coms.map(c => `<li><b>${esc(c.n)}:</b> ${esc(c.t)}</li>`).join('')}</ul></details>` : ''}
    <div class="kxr"><input type="password" id="kxp" placeholder="Contraseña de Staff" autocomplete="current-password" aria-label="Contraseña de Staff para publicar">
    <button class="kxp1" id="kxgo" ${r.cambios.length ? '' : 'disabled'}>Publicar ${r.cambios.length} cambio${r.cambios.length === 1 ? '' : 's'}</button><button class="kxp2" id="kxotro">Elegir otro Excel</button></div><p class="kxm2" id="kxm" style="margin-top:8px"></p>`);
  document.getElementById('kxotro').onclick = () => paso1();
  document.getElementById('kxgo').onclick = publicar;
}
async function publicar(){
  const pw = (document.getElementById('kxp').value || '').trim().toLowerCase(), m = document.getElementById('kxm'), b = document.getElementById('kxgo');
  if(!pw){ m.textContent = 'Escribe tu contraseña de Staff para publicar.'; return; }
  b.disabled = true; m.textContent = 'Preparando y cifrando los datos…';
  try{
    const d = await datosFrescos();
    if(d.actualizado !== ST.act) throw new Error('Los datos se actualizaron mientras revisabas. Vuelve a subir el Excel para ver los cambios al día.');
    let T, R; try{ T = await root.Cifra.descifrar(d.tel_s, pw); R = await root.Cifra.descifrar(d.rep_s, pw); }catch(e){ throw new Error('Contraseña incorrecta.'); }
    const res = comparar(ST.xl, T, R, kox(), ST.res.ev), out = await armar(d, res.tel, res.rep, pw);
    m.textContent = 'Publicando…';
    const rq = await fetch('publicar.php', {method: 'POST', headers: {'Content-Type': 'application/json', 'X-Key': pw}, body: JSON.stringify(out)});
    const j = await rq.json().catch(() => ({}));
    if(!rq.ok || !j.ok) throw new Error(j.error || ('El servidor no aceptó la publicación (' + rq.status + ').'));
    pinta(`<div class="kxo"><b>Publicado.</b> ${res.cambios.length} invitado${res.cambios.length === 1 ? '' : 's'} con cambios en ${esc(EVN[res.ev] || res.ev)} · ${esc(out.actualizado)}.<br>Los invitados, las invitaciones, Claves y el Reporte ya muestran la información nueva.</div>
      <div class="kxr"><button class="kxp1" id="kxrl">Recargar Staff</button></div>`);
    document.getElementById('kxrl').onclick = () => { try{ sessionStorage.setItem('kxl-ok', '1'); }catch(e){} location.reload(); };
  }catch(err){ b.disabled = false; m.innerHTML = `<span style="color:#B3261E">${esc(err.message || String(err))}</span>`; }
}
root.KOXL = {abrir};
})(typeof window !== 'undefined' ? window : globalThis);
