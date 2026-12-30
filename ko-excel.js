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
const TER_NOTE = {k:'tr', t:'Traslado terrestre: el punto de salida y el horario se le proporcionarán más adelante, al cierre del registro.'};
/* Tipo según el Excel cuando NO trae aeropuerto de salida (no se toma como vuelo): revisa estatus, comentarios, región y ciudad.
   Devuelve 'local', 'terrestre', 'cuenta' o '' (no se puede saber: queda como está y se avisa). */
const tipoSinAer = e => { const T = N([e.st, e.tras, e.com, e.seg].join(' ')), rg = N(e.rg || ''), cd = N(e.cdr || '').replace(/^(NA|N\/A|-)$/, ''), trt = N(e.trt || '');
  /* columna "Traslado terrestre metro conurbado y Sur": SÍ REQUIERO = traslado terrestre (manda sobre los comentarios) */
  if(/^S[IÍ]\b/.test(trt) || /S[IÍ] REQUIERE TRASLADO/.test(N(e.tras || ''))) return 'terrestre';
  if(/^NO\b/.test(trt) && /CONURBADO|^SUR/.test(rg) && !/^LOCAL/.test(N(e.tras || ''))) return 'cuenta'; /* conurbado/sur que NO requiere traslado: llega por su cuenta */
  if(/(LLEGA|LLEGARA|LLEGAN) POR SU CUENTA|NO REQUIERE TRASLADO/.test(T)) return 'cuenta';
  if(/TERRESTRE/.test(T)) return 'terrestre';
  if(/\bVUELO\b/.test(N(e.com || ''))) return '';
  if(/^LOCAL/.test(N(e.tras || '')) || /^LOCAL/.test(N(e.st || '')) || /^LOCAL SOLO/.test(N(e.seg || '')) || /CD ORIGEN CDMX/.test(T) || /METRO CDMX/.test(rg)) return 'local';
  if(/CONURBADO|^SUR/.test(rg) && cd) return 'terrestre';
  return ''; };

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
  else { const t = String(v).trim(), k = t.match(/(\d{1,2})\s*[:.h]\s*(\d{2})/) || t.match(/^(\d{1,2})(\d{2})$/); if(!k || +k[1] > 23 || +k[2] > 59) return ''; min = +k[1] * 60 + +k[2]; }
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
/* Formato de invitados de la plataforma (plantilla_invitados.xlsx): NOMBRE (S) · APELLIDO PATERNO · APELLIDO MATERNO · … · SERVICIO · PERFIL · ESTACIONAMIENTO · COMENTARIOS */
function plantilla(hs){
  for(const w of hs) for(let r = 1; r <= Math.min(w.maxR, 15); r++){ const row = w.rows[r] || [], H = row.map(v => N(txt(v)));
    const c = re => H.findIndex(h => re.test(h || '')); const cn = c(/^NOMBRE/), cap = c(/^APELLIDO PATERNO/);
    if(cn < 0 || cap < 0) continue;
    const cam = c(/^APELLIDO MATERNO/), cm = c(/^CORREO/), ct = c(/^CELULAR|^TELEFONO/), cs = c(/^SERVICIO/), cp = c(/^PERFIL/), ce = c(/^ESTACIONAMIENTO/), cc = c(/^COMENTARIOS/), ctt = c(/^TIPO DE TRASLADO/), cz = c(/^ZONA/);
    const filas = [];
    for(let i = r + 1; i <= w.maxR; i++){ const x = w.rows[i] || [], g = k => k >= 0 ? txt(x[k]) : '';
      const n = [g(cn), g(cap), g(cam)].filter(Boolean).join(' ').replace(/\s+/g, ' ').trim(); if(!n) continue;
      const sv = N(g(cs) + ' ' + g(ctt)), loc = /LOCAL/.test(sv), ter = /TERRESTRE/.test(sv);
      filas.push({n: n.toUpperCase(), nk: N(n), st: 'PENDIENTE POR MANDAR LA INFORMACIÓN', rol: g(cp), tel: g(ct), mail: g(cm).toLowerCase(), hab: '', est: g(ce), com: g(cc), tras: loc ? 'LOCAL' : '', hs: '', pern: '', ext: '', seg: '', amb: '',
        aer: loc || ter ? '' : 'POR DEFINIR', trt: ter ? 'SI REQUIERO' : '', rg: g(cz), cdr: '', eq: '', legs: {}, fixes: [], cl: '', ci: '', cr: '', tarifa: 0, iva: 0, otros: 0, total: 0}); }
    if(filas.length) return filas; throw new Error('El Excel de invitados no tiene nombres debajo del encabezado.'); }
  return null; }
/* Montos por evento: cada reporte (Promotores, Agentes, WSG) lleva los costos de su propio Excel (y.cs[ev]); el total de la persona es la suma */
const CSK = ['tarifa', 'iva', 'otros', 'total'];
const csDe = (y, ev) => { if(y.cs) return y.cs[ev] || {tarifa: 0, iva: 0, otros: 0, total: 0}; return (y.ev || []).length > 1 ? {tarifa: 0, iva: 0, otros: 0, total: 0} : {tarifa: +y.tarifa || 0, iva: +y.iva || 0, otros: +y.otros || 0, total: +y.total || 0}; };
const csPon = (y, ev, v) => { if(!y.cs){ y.cs = {}; if(!((y.ev || []).length > 1) && (+y.total || 0)) y.cs[(y.ev || [ev])[0]] = {tarifa: +y.tarifa || 0, iva: +y.iva || 0, otros: +y.otros || 0, total: +y.total || 0}; }
  y.cs[ev] = {tarifa: +v.tarifa || 0, iva: +v.iva || 0, otros: +v.otros || 0, total: +v.total || 0};
  for(const k of CSK) y[k] = Math.round(Object.values(y.cs).reduce((a, c) => a + (+c[k] || 0), 0) * 100) / 100; };
/* Fechas de nacimiento de la hoja de registro (NOMBRE(S) + APELLIDOS + FECHA DE NACIMIENTO): nombre canónico -> 'AAAA-MM-DD' */
function nacimientos(hs){ const M = {};
  for(const w of hs){ for(let r = 1; r <= Math.min(w.maxR, 10); r++){ const row = w.rows[r] || [], h = row.map(v => N(txt(v)));
      const cf = h.findIndex(v => /^FECHA DE NACIMIENTO/.test(v)); if(cf < 0) continue;
      const cn = h.findIndex(v => /^NOMBRE( ?\(S\))?$/.test(v)), cp = h.findIndex(v => /^APELLIDO PATERNO/.test(v)), cm = h.findIndex(v => /^APELLIDO MATERNO/.test(v)), cc = h.findIndex(v => /^NOMBRE COMPLETO/.test(v));
      for(let i = r + 1; i <= w.maxR; i++){ const q = w.rows[i] || [], v = val(q[cf]); if(vacio(v)) continue;
        let f = null; if(v instanceof Date || typeof v === 'number') f = fecha(v); else { const t = String(v).trim(), k = t.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})/); f = k ? {f: `${k[3]}-${p2(+k[2])}-${p2(+k[1])}`} : fecha(t); }
        if(!f || !/^(19|20)\d\d-/.test(f.f) || f.f.slice(0, 4) >= '2015') continue;
        const nm = cn >= 0 ? [q[cn], q[cp], q[cm]].map(txt).join(' ') : txt(q[cc]).replace(/,/g, ' ');
        if(N(nm).trim()) M[canonN(nm)] = f.f; }
      break; } }
  return M; }
async function leerExcel(buf){
  const hs = (await hojas(buf)).sort((a, b) => (/concentrado/i.test(b.name) ? 1 : 0) - (/concentrado/i.test(a.name) ? 1 : 0));
  let ws = null, H = -1;
  for(const w of hs){ for(let r = 1; r <= Math.min(w.maxR, 40); r++){ const row = w.rows[r] || []; if(N(txt(row[1])) === 'NO.' && row.some(v => N(txt(v)) === 'ESTATUS')){ ws = w; H = r; break; } } if(ws) break; }
  if(!ws){ const P = plantilla(hs); if(P) return P; throw new Error('No encontré la tabla del concentrado (encabezado "No." y "ESTATUS") ni el formato de invitados (NOMBRE (S), APELLIDO PATERNO…).'); }
  const cell = (r, c) => (ws.rows[r] || [])[c], nc = Math.max(...[H, H - 1].map(r => (ws.rows[r] || []).length));
  const head = [], lab = [];
  for(let c = 1; c <= nc; c++){ head[c] = N(txt(cell(H, c))); lab[c] = N(txt(cell(H - 1, c))); }
  const col = (re, from) => { for(let c = from || 1; c <= nc; c++) if(re.test(head[c])) return c; return 0; };
  const C = {st: col(/^ESTATUS$/), rol: col(/^ROL$/), n: col(/^NOMBRE$/), tel: col(/^TELEFONO/), mail: col(/^CORREO/),
    hab: col(/^COMPARTIR HABITACION/), est: col(/^ESTACIONAMIENTO$/), com: col(/^COMENTARIOS ADICIONALES/), tras: col(/^TRASLADO DE SU CIUDAD/), aer: col(/^AEROPUERTO SALIDA/), trt: col(/^TRASLADO TERRESTRE/), rg: col(/^REGION/), cdr: col(/^CIUDAD DONDE RADICAS/),
    svc: col(/^TIPO$/), hs: col(/^HABITACION SENCILLA/), amb: col(/^ASISTE (A )?KO /), pern: col(/^PERNOCTA/), ext: col(/^EXTENSION/), seg: col(/^SEGUIMIENTO/),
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
      svc: C.svc != null ? txt(g(C.svc)) : '', hab: txt(g(C.hab)), est: txt(g(C.est)), com: txt(g(C.com)), tras: txt(g(C.tras)), hs: txt(g(C.hs)), pern: txt(g(C.pern)), ext: txt(g(C.ext)), seg: txt(g(C.seg)), amb: txt(g(C.amb)), aer: C.aer ? txt(g(C.aer)) : null, trt: txt(g(C.trt)), rg: txt(g(C.rg)), cdr: txt(g(C.cdr)),
      eq: C.eq.map(c => txt(g(c))).find(Boolean) || '', legs, fixes,
      cl: txt(g(C.pnr)).toUpperCase(), ci: txt(g(C.cli)).toUpperCase(), cr: txt(g(C.clr)).toUpperCase(),
      tarifa: num(g(C.tar)), iva: num(g(C.iva)), otros: num(g(C.otr)), total: num(g(C.tot))});
  }
  if(!filas.length) throw new Error('El Excel no tiene invitados debajo del encabezado.');
  const FN = nacimientos(hs); filas.forEach(e => { const f = FN[canonN(e.n)]; if(f) e.fn = f; });
  return filas;
}

/* ---------- comparar y aplicar ---------- */
const LEGN = {c1:'Conexión de ida', ida:'Ida', reg:'Regreso', c2:'Conexión de regreso'};
const legTxt = l => l ? `${l.v.replace(/^AEROMEXICO\s*/, 'AM ')} ${fcorta(l.f)} ${l.o}→${l.d} ${l.s}–${l.l}` : 'sin vuelo';
const legEq = (a, b) => (!a && !b) || (a && b && ['v', 'f', 'o', 'd', 's', 'l'].every(k => String(a[k] || '') === String(b[k] || '')));
const habDe = v => { v = N(v); if(vacio(v)) return ''; if(/NO COMPARTIR|^NADIE$|SOLA|SOLO|INDIVIDUAL|SENCILLA/.test(v)) return 'nocomp'; return 'compartida'; };
const extDe = v => { const s = N(v); if(/NH/.test(s) && /(T2|TERMINAL 2)/.test(s)) return 'Hotel NH Terminal 2 (Aeropuerto CDMX)'; const t = tcase(v); return /^hotel/i.test(t) ? t : 'Hotel ' + t; };
const mxn = n => { n = +n || 0; return n ? '$' + n.toLocaleString('es-MX', {minimumFractionDigits: 2, maximumFractionDigits: 2}) : ''; };
const amt = s => { const m = String(s || '').match(/\$\s?([\d,]+(?:\.\d+)?)/); return m ? +m[1].replace(/,/g, '') : 0; };
const mx = n => '$' + (+n || 0).toLocaleString('es-MX', {minimumFractionDigits: 2, maximumFractionDigits: 2});
const ROL = r => { const s = N(r); return s === 'PROMOTOR' ? 'Promotor' : s === 'AGENTE' ? 'Agente' : tcase(r) || 'Invitado'; };

/* tel = {filas, tel, mail, ...} (Staff) · rep = {rep:{filas}} · kox = fechas de los eventos */
function comparar(xl, tel, rep, kox, evForzado){
  const T = JSON.parse(JSON.stringify(tel)), R = JSON.parse(JSON.stringify(rep));
  const byN = new Map(T.filas.map(x => [N(x.n), x])), repN = new Map(R.rep.filas.map(x => [N(x.n), x]));
  /* evento: el de la mayoría de los invitados del Excel que ya existen */
  const cuenta = {}; xl.forEach(e => { const x = byN.get(e.nk); if(x) (x.ev || []).forEach(k => cuenta[k] = (cuenta[k] || 0) + 1); });
  const ev = evForzado || Object.keys(cuenta).sort((a, b) => cuenta[b] - cuenta[a])[0] || (typeof root.KOSEV === 'function' && !Object.keys(cuenta).length ? root.KOSEV() : '');
  /* Excel de un grupo nuevo (nadie existe todavía): se carga en la pestaña de evento que está abierta en Telemarketing */
  if(!ev || !kox[ev]) throw new Error('No reconozco a los invitados de este Excel en ningún evento publicado.');
  const E = kox[ev], cambios = [], avisos = [], nuevos = [], coms = []; let fix26 = 0;
  for(const e of xl){
    let x = byN.get(e.nk), y = repN.get(e.nk); const ch = [], nombre = tcase(e.n);
    if(x && e.fn && x.fn !== e.fn){ ch.push(`Fecha de nacimiento: ${e.fn.split('-').reverse().join('/')}`); x.fn = e.fn; }
    /* columna "Asiste a KO Agentes" / "Asiste KO Promotores-Agentes": SÍ = va a los dos eventos (una sola carta con los dos hoteles) */
    const amb = /^S[IÍ]\b/.test(N(e.amb || '')), otro = ['promotores', 'agentes'].find(k => k !== ev && kox[k]); /* la columna "Asiste a ambos" es entre Promotores y Agentes */
    if(amb && x && !(x.ev || []).includes(ev)){ x.ev = (x.ev || []).concat(ev); if(y) y.ev = (y.ev || []).concat(ev); ch.push(`Asiste también a ${EVN[ev] || ev}`); }
    /* Sin aeropuerto de salida en el Excel = no es vuelo: local (CDMX), traslado terrestre o por su cuenta, según estatus, comentarios y región.
       Solo cambia a quien está publicado "con vuelo" y todavía no tiene vuelos. */
    /* quien ya está como "llega por su cuenta" o local no recibe vuelos desde el Excel (se avisa para corregir el Excel) */
    if(x && (x.tipo === 'cuenta' || x.loc) && Object.keys(e.legs).length && !/^VUELO/.test(N(e.svc || ''))){ avisos.push(`${nombre}: está como ${x.loc ? 'local' : '"llega por su cuenta"'} pero el Excel trae vuelos. No se cargaron; si sí viaja en avión, cambia su tipo en el editor.`); e.legs = {}; }
    const sinAer = e.aer !== null && !/[A-Z]{3}/.test(N(e.aer || '').replace(/^(NA|N\/A)$/, '')) && !Object.keys(e.legs).length;
    const tSA = sinAer ? tipoSinAer(e) : '', cdT = tcase(String(e.cdr || '').replace(/^(NA|N\/A|-)$/i, ''));
    /* Columna "TIPO" del concentrado (N en Promotores): fija el tipo de servicio — VUELO, TRASLADO TERRESTRE, LOCAL o POR SU CUENTA. NA = sin definir (no cambia). */
    const svcT = (t => /^VUELO/.test(t) ? 'vuelo' : /TERRESTRE/.test(t) ? 'terrestre' : /^LOCAL/.test(t) ? 'local' : /CUENTA/.test(t) ? 'cuenta' : '')(N(e.svc || ''));
    if(x && svcT && x.tipo !== svcT && (x.ev || []).includes(ev)){ const antes = {vuelo: 'con vuelo', terrestre: 'traslado terrestre', cuenta: 'llega por su cuenta', local: 'local'}[x.tipo] || x.tipo;
      ch.push(`Tipo: ${antes} → ${{vuelo: 'con vuelo', terrestre: 'traslado terrestre' + (cdT ? ' desde ' + cdT : ''), cuenta: 'llega por su cuenta', local: 'local'}[svcT]} (columna TIPO)`);
      delete x.loc; delete x.vu; delete x.tc; x.notas = (x.notas || []).filter(n => n.k !== 'tr' && n !== LOCAL_NOTE && !(n.k === LOCAL_NOTE.k && n.t === LOCAL_NOTE.t));
      if(svcT === 'vuelo'){ x.tipo = 'vuelo'; x.vu = 1; x.pe = 1; }
      else if(svcT === 'terrestre'){ x.tipo = 'terrestre'; x.pe = 1; x.tc = ''; if(cdT) x.cd = cdT; x.notas.push(TER_NOTE); }
      else if(svcT === 'cuenta'){ x.tipo = 'cuenta'; x.pe = 1; }
      else { x.tipo = 'local'; x.loc = 1; delete x.pe; x.hab = ''; x.notas.push(LOCAL_NOTE); }
      if(y){ y.tipo = svcT; y.cat = svcT; y.pern = svcT === 'vuelo'; y.tras = svcT === 'terrestre'; } }
    const sinVu = x && !svcT && ![x.c1, x.ida, x.reg, x.c2].some(Boolean) && !Object.keys(e.legs).length;
    if(x && (x.ev || []).includes(ev) && !x.loc && sinVu && (x.tipo === 'vuelo' ? (sinAer || /^LOCAL/.test(N(e.tras || '')) || /^LOCAL SOLO/.test(N(e.seg || ''))) : ['terrestre', 'cuenta'].includes(x.tipo))){
      const t2 = (sinAer || x.tipo !== 'vuelo') ? tipoSinAer(e) : (/^LOCAL/.test(N(e.tras || '')) || /^LOCAL SOLO/.test(N(e.seg || '')) ? 'local' : ''), antes = {vuelo: 'con vuelo', terrestre: 'traslado terrestre', cuenta: 'llega por su cuenta'}[x.tipo] || x.tipo;
      if(t2 === 'local'){ ch.push(`Tipo: ${antes} → local`); x.tipo = 'local'; x.loc = 1; delete x.vu; delete x.pe; x.hab = ''; x.notas = (x.notas || []).filter(n => n.k !== 'tr').concat(LOCAL_NOTE); if(y){ y.tipo = 'local'; y.cat = 'local'; y.pern = false; y.tras = false; } }
      else if(t2 === 'terrestre' && x.tipo !== 'terrestre'){ ch.push(`Tipo: ${antes} → traslado terrestre` + (cdT ? ` desde ${cdT}` : '')); x.tipo = 'terrestre'; delete x.vu; x.pe = 1; x.tc = ''; if(cdT) x.cd = cdT; x.notas = (x.notas || []).filter(n => n.k !== 'tr').concat(TER_NOTE); if(y){ y.tipo = 'terrestre'; y.cat = 'terrestre'; y.pern = false; y.tras = true; } }
      else if(t2 === 'cuenta' && x.tipo !== 'cuenta'){ ch.push(`Tipo: ${antes} → llega por su cuenta (hospedaje y estacionamiento)`); x.tipo = 'cuenta'; delete x.vu; delete x.tc; x.pe = 1; x.notas = (x.notas || []).filter(n => n.k !== 'tr');
        if(/APLICA ESTACIONAMIENTO|ESTACIONAMIENTO PARA EL EVENTO/.test(N([e.seg, e.com].join(' ')))) x.est = 1; if(y){ y.tipo = 'cuenta'; y.cat = 'cuenta'; y.tras = false; y.pern = false; } }
      else if(!t2 && x.tipo === 'vuelo' && sinAer) avisos.push(`${nombre}: el Excel no trae aeropuerto de salida ni datos para saber si es local o traslado terrestre (región ${e.rg || '—'}${cdT ? ', ' + cdT : ''}). Sigue "con vuelo"; revisa su tipo.`); }
    if(x && !(x.ev || []).includes(ev)){ avisos.push(`${nombre}: aparece en este Excel pero está publicado en otro evento (${(x.ev || []).join(', ')}). No se modificó.`); continue; }
    if(!x){
      const vue = Object.keys(e.legs).length > 0, loc = !vue && (/LOCAL/.test(N(e.st)) || /^LOCAL/.test(N(e.tras || '')) || /^LOCAL SOLO/.test(N(e.seg || '')) || tSA === 'local'), ter = !vue && !loc && (/TERRESTRE/.test(N(e.st)) || tSA === 'terrestre'), cta = !vue && !loc && !ter && tSA === 'cuenta';
      const tN = svcT || (loc ? 'local' : ter ? 'terrestre' : cta ? 'cuenta' : 'vuelo');
      x = {n: e.nk, st: e.st, rol: ROL(e.rol), rg: e.rg || '', zn: '', ev: [ev], c1: null, ida: null, reg: null, c2: null, ci: '', cr: '', cl: '', tipo: tN, hab: '', obs: '', com: [e.com, e.seg].filter(Boolean).join(' · ')};
      if(/^S/.test(N(e.est || ''))) x.est = 1; if(tN === 'local') Object.assign(x, {loc: 1, notas: [LOCAL_NOTE]}); else if(tN === 'cuenta') Object.assign(x, {pe: 1, notas: []}, cdT ? {cd: cdT} : {}); else if(tN === 'terrestre') Object.assign(x, {pe: 1, tc: '', notas: [TER_NOTE]}, cdT ? {cd: cdT} : {}); else Object.assign(x, {vu: 1, pe: 1});
      if(amb && otro) x.ev.push(otro);
      T.filas.push(x); byN.set(e.nk, x);
      if(e.tel){ T.tel = T.tel || {}; T.tel[e.nk] = e.tel.replace(/\D/g, '').slice(-10); }
      if(e.mail){ T.mail = T.mail || {}; T.mail[e.nk] = e.mail; }
      nuevos.push(nombre); avisos.push(`${nombre}: invitado nuevo, se publicó como "${x.tipo === 'local' ? 'local' : x.tipo === 'terrestre' ? 'traslado terrestre' : x.tipo === 'cuenta' ? 'por su cuenta' : 'con vuelo'}". Revisa su tipo y su invitación.`);
    }
    if(!y){ y = {n: x.n, st: x.st, rol: x.rol, zn: x.zn || '', tr: '', ep: '', pern: x.tipo === 'vuelo', tras: false, tarifa: 0, iva: 0, otros: 0, total: 0, ev: (x.ev || [ev]).slice(), tipo: x.tipo}; R.rep.filas.push(y); repN.set(e.nk, y); }
    /* en qué reportes (Excel) aparece: cada reporte cuenta solo a los invitados de su propio Excel */
    if(!(y.rp || []).includes(ev)) y.rp = (y.rp || []).concat(ev); if(!(x.rp || []).includes(ev)) x.rp = (x.rp || []).concat(ev);
    if(amb && otro && !(x.ev || []).includes(otro)){ x.ev = (x.ev || []).concat(otro); y.ev = (y.ev || []).concat(otro).filter((v, i, a) => a.indexOf(v) === i); ch.push(`Asiste también a ${({promotores: 'KO Promotores', agentes: 'KO Agentes', wsg: 'KO WSG'})[otro] || otro}`); }
    /* estatus */
    /* estatus por evento (x.se[ev]): quien está en varios Excel conserva el estatus de cada reporte */
    { const multi = (x.rp || []).length > 1, cur = multi ? ((x.se || {})[ev] || x.st) : x.st;
      if(e.st && N(e.st) !== N(cur)){ ch.push(`Estatus${multi ? ' (' + ({promotores: 'KO Promotores', agentes: 'KO Agentes', wsg: 'KO WSG'}[ev] || ev) + ')' : ''}: ${cur || '—'} → ${e.st}`); if(!multi) x.st = e.st; }
      if(e.st){ x.se = Object.assign({}, x.se, {[ev]: e.st}); if(y) y.se = Object.assign({}, y.se, {[ev]: e.st}); } }
    if(e.st) y.st = x.st;
    /* vuelos */
    const L = Object.assign({}, e.legs);
    { const A = L.ida || L.c1, Rg = L.reg; if(A && Rg && Rg.o && A.d && Rg.o !== A.d && Rg.d === A.d){ L.reg = Object.assign({}, Rg, {o: Rg.d, d: Rg.o}); avisos.push(`${nombre}: en el Excel el regreso viene ${Rg.o}→${Rg.d}; se toma ${Rg.d}→${Rg.o}. Corrígelo también en el Excel.`); } }
    for(const k of ['c1', 'ida', 'reg', 'c2']){ const nl = L[k] || null;
      if(!legEq(x[k], nl)){ ch.push(`${LEGN[k]}: ${legTxt(x[k])} → ${legTxt(nl)}`); x[k] = nl ? Object.assign({}, x[k] || {}, nl) : null; } }
    if(e.fixes.length) fix26++;
    { const A = x.ida || x.c1, B = x.reg || x.c2;
      if((A || B) && x.tipo !== 'vuelo'){ ch.push(`Tipo: ${x.tipo || '—'} → vuelo`); x.tipo = 'vuelo'; x.vu = 1; x.pe = 1; delete x.loc; if(x.tc != null) delete x.tc; x.notas = (x.notas || []).filter(n => !(n.k === 'tr' && /^Traslado terrestre/.test(n.t || ''))); if(y){ y.tipo = 'vuelo'; y.cat = 'vuelo'; y.pern = true; } }
    }
    if(!x.ida && !x.c1 && !x.reg && !x.c2 && x.tipo === 'vuelo' && /EMITID/.test(N(x.st))) avisos.push(`${nombre}: está emitido pero no tiene vuelos en el Excel.`);
    /* claves */
    for(const [k, t] of [['cl', 'Clave de reserva (PNR)'], ['ci', 'Clave de aerolínea (llegada)'], ['cr', 'Clave de aerolínea (regreso)']]){ const v = e[k] || ''; if(v !== (x[k] || '')){ ch.push(`${t}: ${x[k] || '—'} → ${v || '—'}`); x[k] = v; } }
    /* montos del boleto (Reporte) */
    { const c0 = csDe(y, ev); let dif = false; for(const [k, t] of [['tarifa', 'Tarifa'], ['iva', 'IVA'], ['otros', 'Otros imp. + TUA'], ['total', 'Total']]){ if(Math.abs((+c0[k] || 0) - e[k]) > 0.005){ ch.push(`${t}: ${mx(c0[k])} → ${mx(e[k])}`); dif = true; } } if(dif || !y.cs) csPon(y, ev, e); }
    /* habitación */
    if(x.tipo !== 'local' && !x.loc){ const h = habDe(e.hab); if(h && h !== x.hab){ ch.push(`Habitación: ${x.hab === 'nocomp' ? 'sin compartir' : x.hab || '—'} → ${h === 'nocomp' ? 'sin compartir' : h}`); x.hab = h; } }
    { const a = amt(e.hs); if(a && a !== amt(x.hs)){ ch.push(`Habitación sencilla: ${x.hs ? mx(amt(x.hs)) : '—'} → ${mx(a)} por noche`); x.hs = e.hs; }
      else if(!a && x.hs){ ch.push(`Habitación sencilla: ${mx(amt(x.hs))} → sin costo`); delete x.hs; } }
    { const ok = !!amt(e.hs) && /S[IÍ] LA PAGA|LA PAGAR|PAGARA|ACEPTA/.test(N(e.hs + ' ' + e.seg)), pag = ok && /PAGAD[OA]|PAGO RECIBIDO|YA PAGO/.test(N(e.hs + ' ' + e.seg));
      if(ok !== !!x.hsOk){ ch.push(ok ? 'Habitación sencilla: el invitado la confirmó (la paga él)' : 'Habitación sencilla: ya no está confirmada'); if(ok) x.hsOk = 1; else delete x.hsOk; }
      if(pag !== !!x.hsPag){ ch.push(pag ? 'Habitación sencilla: pago recibido' : 'Habitación sencilla: pago pendiente (link de pago)'); if(pag) x.hsPag = 1; else delete x.hsPag; } }
    /* estacionamiento (solo se activa con evidencia en el Excel) */
    if(((/ESTACIONAMIENTO/.test(N(e.tras)) && !/\bNO\b|SIN ESTACIONAMIENTO/.test(N(e.tras))) || /^S[IÍ]$/.test(N(e.est))) && !x.est){ ch.push('Estacionamiento: incluido'); x.est = 1; }
    /* equipaje documentado (KO Agentes) */
    if(ev === 'agentes'){ const q = /NO REQUIER/.test(N(e.eq)) ? 'no' : /S[IÍ] REQUIER/.test(N(e.eq)) ? 'si' : '';
      if(q && q !== x.eq){ ch.push(`Equipaje documentado: ${q === 'si' ? 'sí requiere maleta' : 'no requiere'}`); x.eq = q; } }
    /* pernocta por ruta y extensión de hotel */
    { const pv = !vacio(e.pern) && !/^NO\b/.test(N(e.pern)), xv = !vacio(e.ext) && !/^NO\b/.test(N(e.ext)), A = x.ida || x.c1, B = x.reg || x.c2;
      const pr = pv && A && A.f && A.f < E.ini ? A.f : undefined, pr2 = (pv || xv) && B && B.f && B.f > E.fin ? B.f : undefined, ext = xv && pr2 && !/^(APLICA|SI|SÍ)\b/.test(N(e.ext)) ? extDe(e.ext) : undefined;
      if(pr !== x.pr){ ch.push(pr ? `Pernocta por ruta: llega el ${fcorta(pr)} (hospedaje desde esa noche)` : 'Pernocta por ruta de llegada: se quitó'); if(pr) x.pr = pr; else delete x.pr; }
      if(pr2 !== x.pr2){ ch.push(pr2 ? `Pernocta por ruta: regresa el ${fcorta(pr2)} (hospedaje hasta ese día)` : 'Pernocta por ruta de regreso: se quitó'); if(pr2) x.pr2 = pr2; else delete x.pr2; }
      if(ext !== x.ext){ ch.push(ext ? `Hotel de la pernocta de regreso: ${ext}` : 'Hotel de extensión: se quitó'); if(ext) x.ext = ext; else delete x.ext; }
      if(pv || xv) x.pern = e.pern || e.ext; else delete x.pern;
      if(pv && !pr && !pr2) avisos.push(`${nombre}: tiene pernocta en el Excel, pero sus vuelos están dentro de las fechas del evento.`); }
    /* coherencia de estatus y tipo */
    if(/^LOCAL/.test(N(x.st)) && x.tipo !== 'local') avisos.push(`${nombre}: su estatus es "${x.st}" pero está publicado como "${x.tipo}". Revisa si es local.`);
    if(/^TERRESTRE/.test(N(x.st)) && x.tipo !== 'terrestre' && !(x.tipo === 'cuenta' && /POR SU CUENTA|NO REQUIERE TRASLADO/.test(N([e.seg, e.com, e.tras].join(' '))))) avisos.push(`${nombre}: su estatus es "${x.st}" pero está publicado como "${x.tipo}".`);
    y.tipo = x.tipo;
    if(e.com || e.seg) coms.push({n: nombre, t: [e.com, e.seg].filter(Boolean).join(' · ')});
    if(ch.length) cambios.push({n: nombre, ch});
  }
  if(fix26) avisos.unshift(`Las fechas de vuelo de ${fix26} invitado${fix26 === 1 ? '' : 's'} vienen en el Excel con año 2026; se toman como enero de 2027.`);
  /* invitados publicados que ya no vienen en el Excel */
  const enXl = new Set(xl.map(e => e.nk));
  T.filas.filter(x => (x.ev || []).includes(ev) && !enXl.has(N(x.n))).forEach(x => avisos.push(`${tcase(x.n)}: está publicado en este evento pero no aparece en el Excel. No se quitó.`));
  catAll(T, R);
  delete R.rep.totXls;
  return {ev, tel: T, rep: R, cambios, avisos, nuevos, coms, n: xl.length};
}

function catAll(T, R){
  /* categoría de cada fila del Reporte (igual que al publicar desde soporte) */
  const fil = new Map(T.filas.map(x => [N(x.n), x]));
  R.rep.filas.forEach(z => { const r = fil.get(N(z.n)); delete z.cat; if(!r || /CANCEL/i.test(z.st || '')) return;
    const vue = [r.c1, r.ida, r.reg, r.c2].some(Boolean), cta = /por tu cuenta/i.test((r.notas || []).map(n => n.t).join(' '));
    z.cat = r.tipo === 'cuenta' ? 'cuenta' : r.tipo === 'local' ? 'local' : r.tipo === 'vuelo' ? 'vuelo' : r.tipo === 'terrestre' ? (cta ? 'cuenta' : 'terrestre') : r.loc ? 'local' : vue ? 'vuelo' : r.tc && !cta ? 'terrestre' : cta ? 'cuenta' : 'local'; });
  delete R.rep.totXls; }

/* ---------- cifrar y publicar ---------- */
async function armar(d, T, R, pw){
  const Cf = root.Cifra || require('./cifra.js'), k = T._k || {};
  if(!k.tel || !k.rep) throw new Error('Falta la configuración de cifrado. Pide a soporte que vuelva a publicar una vez desde su lado.');
  const pub = {};
  for(const r of T.filas){ const c = canonN(r.n), id = await Cf.idDe(c); if(pub[id]) throw new Error('Nombre repetido: ' + r.n); const rp = Object.assign({}, r); delete rp.fn; pub[id] = await Cf.cifrar(rp, c, 30000); }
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

/* ================= Segmentos desde GDS (Sabre / Amadeus) ================= */
const AIRC = {AM: 'AEROMEXICO', Y4: 'VOLARIS', VB: 'VIVA AEROBUS', MX: 'MEXICANA', GV: 'MAGNICHARTERS', YQ: 'TAR', A7: 'CALAFIA', ZV: 'AERUS', UA: 'UNITED', AA: 'AMERICAN AIRLINES', DL: 'DELTA', AS: 'ALASKA', WN: 'SOUTHWEST', B6: 'JETBLUE', NK: 'SPIRIT', F9: 'FRONTIER', AC: 'AIR CANADA', WS: 'WESTJET', CM: 'COPA', AV: 'AVIANCA', LA: 'LATAM', IB: 'IBERIA', UX: 'AIR EUROPA', AF: 'AIR FRANCE', KL: 'KLM', LH: 'LUFTHANSA', BA: 'BRITISH AIRWAYS', TK: 'TURKISH AIRLINES'};
const MESG = {JAN: 1, FEB: 2, MAR: 3, APR: 4, MAY: 5, JUN: 6, JUL: 7, AUG: 8, SEP: 9, OCT: 10, NOV: 11, DEC: 12};
const hGds = t => { const m = String(t).match(/^(\d{1,2}?)(\d{2})([APN])?$/); if(!m) return ''; let h = +m[1] || 0; const mi = +m[2], ap = m[3];
  if(ap === 'P' && h < 12) h += 12; if(ap === 'A' && h === 12) h = 0; if(ap === 'N') h = 12; return h > 23 || mi > 59 ? '' : `${p2(h)}:${p2(mi)}`; };
function leerGds(txt, base){
  const out = [], hoy = new Date();
  for(const raw of String(txt || '').toUpperCase().split(/\r?\n/)){
    const m = raw.match(/^\s*(\d{1,2})\s+([A-Z0-9]{2})\s*(\d{1,4})\s*([A-Z])?\s+(\d{1,2})(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\s+(?:[1-7]\s+|[A-Z]{2}\s+)?\*?([A-Z]{3})\s*([A-Z]{3})\b(?:\s*\*?\s*[A-Z]{2}\d{1,2})?\s+(\d{3,4}[APN]?)\s+(\d{3,4}[APN]?)(\s*[+#]\d?)?/);
    if(!m) continue;
    const mes = MESG[m[6]], y = mes >= 12 && hoy.getMonth() >= 10 ? hoy.getFullYear() : (hoy.getMonth() >= 10 ? hoy.getFullYear() + 1 : hoy.getFullYear());
    out.push({n: +m[1], v: ((AIRC[m[2]] || m[2]) + ' ' + (+m[3])).trim(), f: `${y}-${p2(mes)}-${p2(+m[5])}`, o: m[7], d: m[8], s: hGds(m[9]), l: hGds(m[10]), mas: !!m[11]});
  }
  /* ida: hasta llegar a la ciudad del evento (MEX); lo demás es regreso */
  const dest = base || 'MEX'; let llego = false;
  out.forEach(sg => { sg.dir = llego ? 'reg' : 'ida'; if(sg.d === dest) llego = true; });
  return out;
}

const api = {leerExcel, comparar, armar, N, canonN, leerGds: (t, b) => leerGds(t, b)};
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
    <h3>Actualizar desde Excel</h3><p class="kxm2">Sube el Excel de telemarketing del evento. Primero verás los cambios; nada se guarda hasta que confirmes.</p><div class="kxb"></div></div>`;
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
      const res = comparar(xl, T, R, kox()); ST = {f: f.name, xl, res, act: d.actualizado, rev: d.rev}; paso2(); }
    catch(err){ paso1(err.message || String(err)); } };
}
function paso2(){
  const r = ST.res, man = ST.f === 'Captura manual'; if(man){ const nm = r.nuevos[0] || ''; r.avisos = r.avisos.filter(a => a.startsWith(nm + ':')); } /* captura manual: solo lo de este invitado */
  r.nuevos.forEach(nm => { if(!r.cambios.some(c => c.n === nm)) r.cambios.unshift({n: nm, ch: ['Invitado nuevo']}); }); if(man) r.coms = [];
  const lista = r.cambios.map(c => `<div class="kxg"><b>${esc(c.n)}</b><ul>${c.ch.map(t => `<li>${esc(t)}</li>`).join('')}</ul></div>`).join('');
  pinta(`<div class="kxs"><span>${esc(EVN[r.ev] || r.ev)}</span><span>${man ? 'Captura manual' : `${r.n} invitados en el Excel`}</span><span>${r.cambios.length} con cambios</span>${r.nuevos.length ? `<span>${r.nuevos.length} nuevos</span>` : ''}</div>
    ${r.avisos.length ? `<div class="kxa"><b>Revisa antes de publicar</b><ul>${r.avisos.map(a => `<li>${esc(a)}</li>`).join('')}</ul></div>` : ''}
    ${r.cambios.length ? lista : '<div class="kxo">No hay cambios: lo publicado ya coincide con este Excel.</div>'}
    ${r.coms.length ? `<details><summary>Comentarios de seguimiento del Excel (${r.coms.length}) · no se aplican solos</summary><ul>${r.coms.map(c => `<li><b>${esc(c.n)}:</b> ${esc(c.t)}</li>`).join('')}</ul></details>` : ''}
    <div class="kxr"><button class="kxp1" id="kxgo" ${r.cambios.length ? '' : 'disabled'}>Guardar ${r.cambios.length} cambio${r.cambios.length === 1 ? '' : 's'}</button><button class="kxp2" id="kxotro">${man ? 'Corregir datos' : 'Elegir otro Excel'}</button></div><p class="kxm2" id="kxm" style="margin-top:8px"></p>`);
  document.getElementById('kxotro').onclick = () => man ? nuevo(r.ev) : paso1();
  document.getElementById('kxgo').onclick = publicar;
}
async function publicar(){
  const pw = (pwSes() || '').trim().toLowerCase(), m = document.getElementById('kxm'), b = document.getElementById('kxgo');
  if(!pw){ m.textContent = 'Tu sesión de Staff terminó. Vuelve a entrar con tu contraseña y repite.'; return; }
  b.disabled = true; m.textContent = 'Preparando y cifrando los datos…';
  try{
    const d = await datosFrescos();
    if(d.rev !== ST.rev) throw new Error('Alguien más guardó cambios mientras revisabas. Vuelve a subir el Excel para ver los cambios al día (no se pierde nada de lo que guardó la otra persona).');
    let T, R; try{ T = await root.Cifra.descifrar(d.tel_s, pw); R = await root.Cifra.descifrar(d.rep_s, pw); }catch(e){ throw new Error('Tu sesión de Staff no es válida. Vuelve a entrar con tu contraseña.'); }
    const res = comparar(ST.xl, T, R, kox(), ST.res.ev); if(ST.extra){ const z = res.tel.filas.find(q => N(q.n) === ST.nk); if(z) Object.assign(z, ST.extra); } const out = await armar(d, res.tel, res.rep, pw);
    m.textContent = 'Guardando…';
    const rq = await fetch('publicar.php', {method: 'POST', headers: {'Content-Type': 'application/json', 'X-Key': pw, 'X-Base-Rev': String(d.rev)}, body: JSON.stringify(out)});
    const j = await rq.json().catch(() => ({}));
    if(rq.status === 409) throw new Error('Alguien más guardó cambios en este momento. Vuelve a subir el Excel para ver los cambios al día (no se pierde nada de lo que guardó la otra persona).');
    if(!rq.ok || !j.ok) throw new Error(j.error || ('El servidor no aceptó la publicación (' + rq.status + ').'));
    const nC = new Set([...res.cambios.map(c => c.n), ...res.nuevos]).size; pinta(`<div class="kxo"><b>Guardado.</b> ${nC} invitado${nC === 1 ? '' : 's'} con cambios en ${esc(EVN[res.ev] || res.ev)} · ${esc(out.actualizado)}.<br>Los invitados, las invitaciones, Claves y el Reporte ya muestran la información nueva.</div>
      <div class="kxr"><button class="kxp1" id="kxrl">Recargar Staff</button></div>`);
    document.getElementById('kxrl').onclick = () => { try{ sessionStorage.setItem('kxl-ok', '1'); }catch(e){} location.reload(); };
  }catch(err){ b.disabled = false; m.innerHTML = `<span style="color:#B3261E">${esc(err.message || String(err))}</span>`; }
}

/* ================= Editar invitado (manual) ================= */
/* Aerolíneas comerciales (nacionales e internacionales) + "Otra" para escribirla a mano. Sin aerolínea preseleccionada. */
const AER_G = [['Nacionales', [['AEROMEXICO', 'Aeroméxico'], ['VOLARIS', 'Volaris'], ['VIVA AEROBUS', 'Viva Aerobus'], ['MEXICANA', 'Mexicana de Aviación'], ['MAGNICHARTERS', 'Magnicharters'], ['TAR', 'TAR Aerolíneas'], ['CALAFIA', 'Calafia Airlines'], ['AERUS', 'Aerus']]],
  ['Internacionales', [['AMERICAN AIRLINES', 'American Airlines'], ['UNITED', 'United Airlines'], ['DELTA', 'Delta Air Lines'], ['ALASKA', 'Alaska Airlines'], ['SOUTHWEST', 'Southwest'], ['JETBLUE', 'JetBlue'], ['SPIRIT', 'Spirit'], ['FRONTIER', 'Frontier'], ['AIR CANADA', 'Air Canada'], ['WESTJET', 'WestJet'], ['COPA', 'Copa Airlines'], ['AVIANCA', 'Avianca'], ['LATAM', 'LATAM'], ['IBERIA', 'Iberia'], ['AIR EUROPA', 'Air Europa'], ['AIR FRANCE', 'Air France'], ['KLM', 'KLM'], ['LUFTHANSA', 'Lufthansa'], ['BRITISH AIRWAYS', 'British Airways'], ['TURKISH AIRLINES', 'Turkish Airlines']]]];
const AER = AER_G.flatMap(g => g[1]).concat([['OTRA', 'Otra (escribir a mano)']]);
const STS = () => { try{ /* global REP_ST */ return REP_ST.map(x => x[0]); }catch(e){ return ['PENDIENTE POR MANDAR LA INFORMACIÓN', 'PENDIENTE CONFIRMAR PARTICIPANTE O INVITADO', 'INDIVIDUAL EMITIDO OK', 'LOCAL CONFIRMADO', 'TERRESTRE CONFIRMADO', 'CANCELADO']; } };
const TIPOS = [['vuelo', '✈️ Con vuelo'], ['vueter', '✈️🚐 Vuelo + traslado terrestre'], ['terrestre', '🚐 Traslado terrestre'], ['local', '📍 Local (vive en la ciudad)'], ['cuenta', '🚗 Llega por su cuenta (con hospedaje)']];
let ED = null;
function cssEd(){ css(); if(document.getElementById('kxe-css')) return; const s = document.createElement('style'); s.id = 'kxe-css';
  s.textContent = `#kxl .kx.wide{max-width:1040px}#kxl fieldset{border:1px solid #D9E3DC;border-radius:12px;padding:12px 14px 14px;margin:12px 0}#kxl legend{font-weight:700;color:#0F5A2E;padding:0 6px}
#kxl label.f{display:flex;flex-direction:column;gap:3px;font-size:12.5px;color:#5C6B66;font-weight:600}#kxl label.f input,#kxl label.f select,#kxl label.f textarea{font:15px inherit;color:#16301F;padding:8px 10px;border:1.5px solid #D9E3DC;border-radius:9px;background:#fff;min-width:0}
#kxl label.f textarea{min-height:64px;resize:vertical;font-family:inherit}#kxl label.f select{flex:none!important;height:40px!important;min-height:0!important;max-height:40px!important;padding:6px 10px!important;font-size:15px!important;appearance:auto}#kxl label.f input,#kxl label.f select{height:40px;line-height:normal;box-sizing:border-box;width:100%;margin:0}#kxl fieldset{min-width:0;overflow:hidden}#kxl .seg .tp{flex-wrap:wrap}#kxl .seg .tp label{display:flex;gap:5px;align-items:center;cursor:pointer}#kxl .g{display:grid;gap:10px}#kxl .g2{grid-template-columns:repeat(2,1fr)}#kxl .g3{grid-template-columns:repeat(3,1fr)}#kxl .g4{grid-template-columns:repeat(4,1fr)}
#kxl .seg{border:1px solid #D9E3DC;border-radius:12px;padding:10px 12px;margin:10px 0;display:grid;grid-template-columns:46px 1fr;gap:10px;background:#FBFDFC}
#kxl .seg .num{font:700 20px inherit;color:#0F5A2E;text-align:center;padding-top:22px}#kxl .sgw{min-width:0}#kxl .seg .sg{display:grid;gap:8px;align-items:end}#kxl .sg1{grid-template-columns:140px minmax(0,1.4fr) repeat(4,minmax(0,1fr))}#kxl .sg2{grid-template-columns:minmax(0,1.2fr) minmax(0,1fr) minmax(0,.7fr) auto 42px;margin-top:8px}#kxl .sgb{height:40px;white-space:nowrap}
#kxl .seg .tp{display:flex;gap:10px;align-items:center;font-size:14px;padding-bottom:8px}#kxl .seg .del{background:#E5484D;border:0;color:#fff;padding:0;width:42px;height:40px;display:flex;align-items:center;justify-content:center;border-radius:9px}
#kxl .chips{display:flex;gap:8px;flex-wrap:wrap}#kxl .chips label{border:1.5px solid #D9E3DC;border-radius:999px;padding:7px 12px;cursor:pointer;font-size:14px;display:flex;gap:6px;align-items:center}#kxl .chips input{margin:0}
#kxl .chips label:has(input:checked){border-color:#0F5A2E;background:#E8F2EB;font-weight:600}
#kxl .kxac{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:8px;margin:10px 0 0}#kxl .kxab{display:flex;flex-direction:column;align-items:center;gap:5px;padding:10px 6px;border:1.5px solid #D9E3DC;border-radius:12px;background:#fff;color:#16301F;font-family:inherit;font-size:13px;font-weight:600;cursor:pointer}#kxl .kxab:hover{border-color:#0F5A2E;background:#F4FAF6}#kxl .kxab svg{color:#5C6B66}#kxl .kxab.ok{border-color:#0F5A2E;background:#E8F2EB}#kxl .kxab.ok svg{color:#0F5A2E}
#kxl .hint{font-size:13px;color:#B7791F;font-weight:600;margin:4px 0 0}#kxl .pv{white-space:pre-wrap;background:#F4FAF6;border:1px solid #D9E3DC;border-radius:10px;padding:12px 14px;font-size:13.5px;max-height:420px;overflow:auto}
#kxl .kxt{display:flex;gap:6px;margin-bottom:6px}#kxl .kxt button{font:600 13.5px inherit;padding:7px 12px;border-radius:999px;border:1.5px solid #D9E3DC;background:#fff;color:#16301F}#kxl .kxt button.on{background:#0F5A2E;border-color:#0F5A2E;color:#fff}
#kxsg{position:fixed;inset:0;z-index:10000;background:rgba(12,40,24,.45);display:flex;align-items:flex-start;justify-content:center;padding:60px 12px;overflow:auto}
#kxsg .sgm{background:#fff;border-radius:16px;max-width:760px;width:100%;padding:18px 20px;box-shadow:0 20px 60px rgba(0,0,0,.25)}#kxsg .sgmh{display:flex;justify-content:space-between;align-items:center;margin-bottom:6px}#kxsg .sgmh b{font-size:13px;letter-spacing:.16em;color:#16301F}#kxsg .sgmh span{font-weight:700;color:#5C6B66;letter-spacing:.06em}
#kxsg .sgx{border:0!important;background:transparent;padding:6px!important;color:#5C6B66;line-height:0}#kxsg #sg_t{width:100%;box-sizing:border-box;font:15px/1.5 ui-monospace,Menlo,Consolas,monospace;padding:10px 12px;border:1.5px solid #D9E3DC;border-radius:10px;background:#F7FAF8;resize:vertical;text-transform:uppercase}
#kxsg .sgl{font-size:12px;font-weight:700;letter-spacing:.08em;margin:14px 0 5px}#kxsg .gh{background:#EEF3F0!important;font-size:12px!important;font-weight:700;color:#5C6B66}#kxsg .sgpv{border:1px solid #D9E3DC;border-left:4px solid #0F5A2E;border-radius:10px;padding:10px 14px;font-size:14.5px;line-height:1.6;background:#FBFDFC}
#kxl .seg.sgfl{box-shadow:0 0 0 3px #7CC596;transition:box-shadow .3s}
#kxl .gdsbar{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin:6px 0}
#kxl .gdsbtn{font:600 12px inherit;letter-spacing:.14em;border:1.5px solid #D9E3DC;background:#fff;color:#5C6B66;border-radius:999px;padding:7px 14px}#kxl .gdsbtn b{color:#16301F;letter-spacing:.02em;font-size:14px;margin-left:4px}#kxl .gdsbtn[aria-expanded=true]{border-color:#0F5A2E;background:#E8F2EB}
#kxl .gdsp{border:1px solid #D9E3DC;border-radius:12px;padding:12px 14px;margin:8px 0 10px;background:#fff}#kxl .gdsh{display:flex;justify-content:space-between;align-items:center;margin-bottom:6px}#kxl .gdsh b{font-size:12px;letter-spacing:.14em;color:#5C6B66}
#kxl .gdsn{background:#E8F2EB;color:#0F5A2E;font-weight:700;font-size:12.5px;border-radius:999px;padding:3px 10px}#kxl .gdsn:empty{display:none}
#kxl #e_gdst{width:100%;box-sizing:border-box;min-height:120px;font:14px/1.5 ui-monospace,Menlo,Consolas,monospace;padding:10px 12px;border:1.5px solid #D9E3DC;border-radius:10px;background:#F7FAF8;resize:vertical;text-transform:uppercase}
#kxl .gdst{border:1px solid #D9E3DC;border-radius:10px;overflow:hidden}#kxl .gdst>div{display:grid;grid-template-columns:90px 70px 1.4fr .6fr .6fr .6fr .7fr;gap:8px;padding:8px 12px;font-size:14px;align-items:center}#kxl .gdst>div:nth-child(odd){background:#F4F7F5}
#kxl .gtag{font-size:12px;font-weight:700;border-radius:6px;padding:2px 8px;justify-self:start}#kxl .gtag.ida{background:#0F5A2E;color:#fff}#kxl .gtag.reg{background:#7A4B00;color:#fff}
#kxl .two{display:grid;grid-template-columns:1fr 1fr;gap:14px}#kxl .picker{max-height:340px;overflow:auto;border:1px solid #D9E3DC;border-radius:10px}#kxl .picker button{display:flex;justify-content:space-between;width:100%;border:0;border-bottom:1px solid #EEF3F0;border-radius:0;background:#fff;color:#16301F;font-weight:500;text-align:left}
#kxl .picker button:hover{background:#E8F2EB}#kxl .rutab{display:inline-flex;align-items:center;gap:8px;border:1.5px solid #0F5C36;background:#fff;color:#0F5C36;border-radius:999px;padding:8px 16px;font:inherit;font-weight:700;cursor:pointer}#kxl .rutab .rk{width:16px;height:16px;border-radius:50%;border:2px solid #0F5C36;display:inline-block}#kxl .rutab[aria-pressed=true]{background:#0F5C36;color:#fff}#kxl .rutab[aria-pressed=true] .rk{background:#fff;border-color:#fff;box-shadow:inset 0 0 0 3px #0F5C36}#kxl .picker small{color:#5C6B66}
@media(max-width:820px){#kxl .sg1,#kxl .sg2{grid-template-columns:1fr 1fr}#kxl .sgb{grid-column:1/2}#kxl .sg1 .tp{grid-column:1/-1}#kxl .g3,#kxl .g4{grid-template-columns:1fr 1fr}#kxl .two{grid-template-columns:1fr}#kxl .seg{grid-template-columns:1fr}#kxl .seg .num{padding:0;text-align:left}}`;
  document.head.appendChild(s); }
async function editar(nombre){
  cssEd(); cerrar();
  const m = document.createElement('div'); m.id = 'kxl'; m.innerHTML = `<div class="kx wide" role="dialog" aria-modal="true" aria-label="Editar invitado"><button class="kxx" type="button" aria-label="Cerrar">×</button>
    <h3>Editar invitado</h3><p class="kxm2">Cambia sus datos, revisa la vista previa de su invitación y su confirmación, y guarda. Los cambios quedan al instante en la página, Claves y el Reporte.</p><div class="kxb"><p>Cargando…</p></div></div>`;
  document.body.appendChild(m); m.querySelector('.kxx').onclick = cerrar;
  try{ const pw = pwSes(); if(!pw) throw new Error('Vuelve a entrar a Staff con tu contraseña y repite.');
    const d = await datosFrescos(), T = await root.Cifra.descifrar(d.tel_s, pw), R = await root.Cifra.descifrar(d.rep_s, pw);
    ED = {d, T, R, act: d.actualizado, rev: d.rev}; nombre ? edForm(nombre) : edPick(''); }
  catch(err){ pinta(`<div class="kxe">${esc(err.message || String(err))}</div>`); }
}
/* Agregar invitado manual: mismos campos que el formato de Excel de invitados; pasa por la misma vista previa y reglas que subir el Excel */
async function nuevo(evSel){
  cssEd(); cerrar();
  const m = document.createElement('div'); m.id = 'kxl'; m.innerHTML = `<div class="kx wide" role="dialog" aria-modal="true" aria-label="Agregar invitado"><button class="kxx" type="button" aria-label="Cerrar">×</button>
    <h3>Agregar invitado</h3><p class="kxm2">Los mismos datos del formato de Excel de invitados. Primero verás la vista previa; nada se guarda hasta que confirmes.</p><div class="kxb"><p>Cargando…</p></div></div>`;
  document.body.appendChild(m); m.querySelector('.kxx').onclick = cerrar;
  const evs = Object.keys(EVN), ev0 = evs.includes(evSel) ? evSel : evs[0], F = (id, t, h, sp) => `<label class="f"${sp ? ` style="grid-column:span ${sp}"` : ''}>${t}${h}</label>`, I = (id, ph, ty) => `<input id="${id}" placeholder="${ph || ''}"${ty ? ` type="${ty}"` : ''} autocomplete="off">`;
  pinta(`<div class="kxn" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:10px">
    ${F('', 'Evento', `<select id="kn_ev">${evs.map(k => `<option value="${esc(k)}"${k === ev0 ? ' selected' : ''}>${esc(EVN[k])}</option>`).join('')}</select>`)}
    ${F('', 'Nombre (s)', I('kn_n'))}${F('', 'Apellido paterno', I('kn_ap'))}${F('', 'Apellido materno', I('kn_am'))}
    ${F('', 'Fecha de nacimiento', I('kn_fn', '', 'date'))}${F('', 'Correo electrónico', I('kn_m', '', 'email'))}${F('', 'Celular', I('kn_t', '', 'tel'))}
    ${F('', 'Medio de contacto', `<select id="kn_med"><option value="">—</option><option>WhatsApp</option><option>Llamada</option><option>Correo</option></select>`)}
    ${F('', 'Servicio', `<select id="kn_sv"><option value="VUELO">Vuelo</option><option value="TRASLADO">Traslado</option><option value="LOCAL">Local</option><option value="POR SU CUENTA">Por su cuenta</option></select>`)}
    ${F('', 'Perfil', `<input id="kn_p" value="${ev0 === 'agentes' ? 'Agente' : ev0 === 'promotores' ? 'Promotor' : ''}">`)}${F('', 'Promotoría', I('kn_pro'))}${F('', 'Zona', I('kn_z'))}
    ${F('', 'Tipo de traslado', I('kn_tt'))}${F('', 'Estacionamiento', `<select id="kn_e"><option value="">—</option><option>SI</option><option>NO</option></select>`)}
    ${F('', 'Comentarios', `<input id="kn_c">`, 2)}</div>
    <div id="kn_err" class="kxe" hidden></div><div class="kxr"><button type="button" class="kxp2" id="kn_x">Cancelar</button><button type="button" class="kxp1" id="kn_ok">Ver vista previa</button></div>`);
  const $i = id => document.getElementById(id); $i('kn_n').focus(); $i('kn_x').onclick = cerrar;
  $i('kn_ev').onchange = () => { const v = $i('kn_ev').value, r = $i('kn_p'); if(!r.value || /^(Agente|Promotor)$/.test(r.value)) r.value = v === 'agentes' ? 'Agente' : v === 'promotores' ? 'Promotor' : ''; };
  $i('kn_ok').onclick = async () => { const err = t => { $i('kn_err').hidden = false; $i('kn_err').textContent = t; };
    const n = [$i('kn_n').value, $i('kn_ap').value, $i('kn_am').value].map(v => v.trim()).filter(Boolean).join(' ').replace(/\s+/g, ' ');
    if(!$i('kn_n').value.trim() || !$i('kn_ap').value.trim()) return err('Escribe el nombre y el apellido paterno.');
    const sv = $i('kn_sv').value, loc = sv === 'LOCAL', ter = sv === 'TRASLADO', cta = sv === 'POR SU CUENTA', ev = $i('kn_ev').value;
    const com = [cta && !/por su cuenta/i.test($i('kn_c').value) ? 'Llega por su cuenta; no requiere vuelo ni traslado.' : '', $i('kn_c').value.trim()].filter(Boolean).join(' ');
    const fila = {n: n.toUpperCase(), nk: N(n), st: 'PENDIENTE POR MANDAR LA INFORMACIÓN', rol: $i('kn_p').value.trim(), tel: $i('kn_t').value.replace(/\D/g, ''), mail: $i('kn_m').value.trim().toLowerCase(), hab: '', est: $i('kn_e').value, com,
      tras: loc ? 'LOCAL' : '', hs: '', pern: '', ext: '', seg: '', amb: '', aer: loc || ter || cta ? '' : 'POR DEFINIR', trt: ter ? 'SI REQUIERO' : cta ? 'NO REQUIERO' : '', rg: $i('kn_z').value.trim(), cdr: '', eq: '', legs: {}, fixes: [], cl: '', ci: '', cr: '', tarifa: 0, iva: 0, otros: 0, total: 0};
    KN_EXTRA = Object.fromEntries([['fn', $i('kn_fn').value], ['med', $i('kn_med').value], ['pro', $i('kn_pro').value.trim()], ['tt', $i('kn_tt').value.trim()]].filter(([, v]) => v));
    $i('kn_ok').disabled = true; pinta('<p>Preparando la vista previa…</p>');
    try{ const pw = pwSes(); if(!pw) throw new Error('Vuelve a entrar a Staff con tu contraseña y repite.');
      const d = await datosFrescos(), T = await root.Cifra.descifrar(d.tel_s, pw), R = await root.Cifra.descifrar(d.rep_s, pw);
      if(T.filas.some(x => N(x.n) === fila.nk)) throw new Error(`${n.toUpperCase()} ya está en la lista; búscalo y edítalo.`);
      const res = comparar([fila], T, R, kox(), ev), x = res.tel.filas.find(z => N(z.n) === fila.nk);
      Object.assign(x || {}, KN_EXTRA); ST = {f: 'Captura manual', xl: [fila], res, act: d.actualizado, rev: d.rev, extra: KN_EXTRA, nk: fila.nk}; paso2(); }
    catch(e){ pinta(`<div class="kxe">${esc(e.message || String(e))}</div><div class="kxr"><button type="button" class="kxp2" onclick="KOXL.nuevo('${esc(ev)}')">Volver</button></div>`); } };
}
let KN_EXTRA = {};
function edPick(q, ev){
  const evs = [...new Set(ED.T.filas.flatMap(x => x.ev || []))].sort((a, b) => Object.keys(EVN).indexOf(a) - Object.keys(EVN).indexOf(b));
  ev = evs.includes(ev) ? ev : (ED.ev && evs.includes(ED.ev) ? ED.ev : evs[0]); ED.ev = ev;
  const L = ED.T.filas.filter(x => (x.ev || []).includes(ev) && (!q || N(x.n).includes(N(q)))).sort((a, b) => a.n.localeCompare(b.n, 'es'));
  const tabs = evs.length > 1 ? `<div class="kxs" role="tablist" aria-label="Evento">${evs.map(k => `<button type="button" role="tab" data-ev="${esc(k)}" aria-selected="${k === ev}" class="${k === ev ? 'kxp1' : 'kxp2'}" style="padding:7px 14px">${esc(EVN[k] || k)} <b>${ED.T.filas.filter(x => (x.ev || []).includes(k)).length}</b></button>`).join('')}</div>` : '';
  pinta(`${tabs}<label class="f">Buscar invitado en ${esc(EVN[ev] || ev || '')}<input id="kxq" value="${esc(q)}" placeholder="Nombre o apellido" autocomplete="off"></label><div class="picker" style="margin-top:8px">${L.map(x => `<button type="button" data-n="${esc(x.n)}"><span>${esc(tcase(x.n))}</span><small>${esc(x.rol || '')}${x.tipo ? ' · ' + esc(x.tipo) : ''}</small></button>`).join('') || '<p style="padding:10px">Sin resultados</p>'}</div>`);
  const i = document.getElementById('kxq'); i.focus(); i.setSelectionRange(q.length, q.length); i.oninput = () => edPick(i.value, ev);
  document.querySelectorAll('#kxl [data-ev]').forEach(b => b.onclick = () => edPick('', b.dataset.ev));
  document.querySelectorAll('#kxl .picker [data-n]').forEach(b => b.onclick = () => edForm(b.dataset.n));
}
const vSplit = v => { const s = N(v); const a = AER.filter(([k]) => k !== 'OTRA' && (s === k || s.startsWith(k + ' '))).sort((p, q) => q[0].length - p[0].length)[0]; return a ? {a: a[0], n: s.slice(a[0].length).trim(), o: ''} : {a: s && !/^\d+$/.test(s) ? 'OTRA' : '', n: (s.match(/(\d+)\s*$/) || [])[1] || '', o: s.replace(/\s*\d+\s*$/, '')}; };
function segHTML(sg, i){
  const v = vSplit(sg.v || ''), TR = '<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3" stroke="currentColor" stroke-width="2" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  return `<div class="seg" data-i="${i}"><div class="num">${i + 1}</div><div class="sgw">
    <div class="sg sg1"><div class="tp"><label><input type="radio" name="tp${i}" value="ida" ${sg.dir !== 'reg' ? 'checked' : ''}> Ida</label><label><input type="radio" name="tp${i}" value="reg" ${sg.dir === 'reg' ? 'checked' : ''}> Regreso</label></div>
    <label class="f">Fecha<input type="date" data-k="f" value="${esc(sg.f || '')}" min="2027-01-01" max="2027-12-31"></label>
    <label class="f">Sale (0–24 h)<input data-k="s" value="${esc(sg.s || '')}" inputmode="numeric" maxlength="5"></label>
    <label class="f">Origen<input data-k="o" value="${esc(sg.o || '')}" maxlength="3" style="text-transform:uppercase"></label>
    <label class="f">Llega<input data-k="l" value="${esc(sg.l || '')}" inputmode="numeric" maxlength="5"></label>
    <label class="f">Destino<input data-k="d" value="${esc(sg.d || '')}" maxlength="3" style="text-transform:uppercase"></label></div>
    <div class="sg sg2"><label class="f">Aerolínea<select data-k="a"><option value="" ${v.a ? '' : 'selected'} disabled>Seleccionar aerolínea</option>${AER_G.map(([g, L]) => `<optgroup label="${g}">${L.map(([k, t]) => `<option value="${k}" ${v.a === k ? 'selected' : ''}>${t}</option>`).join('')}</optgroup>`).join('')}<option value="OTRA" ${v.a === 'OTRA' ? 'selected' : ''}>Otra (escribir a mano)</option></select></label>
    <label class="f" data-otra style="${v.a === 'OTRA' ? '' : 'visibility:hidden'}">Nombre de la aerolínea<input data-k="ao" value="${esc(v.o)}"></label>
    <label class="f">Vuelo<input data-k="n" value="${esc(v.n)}" inputmode="numeric"></label>
    <button type="button" class="gdsbtn sgb" data-sgb aria-expanded="false" title="Cargar este segmento desde el GDS">SEGMENTOS <b>GDS</b></button><button type="button" class="del" title="Quitar segmento" aria-label="Quitar segmento">${TR}</button></div></div></div>`;
}
function edForm(nombre, keep){
  const x = keep || JSON.parse(JSON.stringify(ED.T.filas.find(r => r.n === nombre))), y = ED.R.rep.filas.find(r => N(r.n) === N(x.n)) || {};
  if(!keep){ ED.orig = JSON.parse(JSON.stringify(x)); ED.origR = JSON.parse(JSON.stringify(y)); ED.x = x; ED.y = JSON.parse(JSON.stringify(y)); }
  const segs = [['c1', 'ida'], ['ida', 'ida'], ['reg', 'reg'], ['c2', 'reg']].filter(([k]) => x[k]).map(([k, dir]) => Object.assign({dir}, x[k]));
  const ev = (x.ev || [])[0], E = (kox()[ev] || {}), notas = (x.notas || []).filter(n => n.k === 'ko').map(n => n.t).join('\n\n');
  const hsA = amt(x.hs), hsE = x.hsPag ? 'pag' : x.hsOk ? 'ok' : 'opc'; ED.evC = root.KOSEV && (x.ev || []).includes(root.KOSEV()) ? root.KOSEV() : ev; const Y = csDe(ED.y || {}, ED.evC);
  if(!x._ct) x._ct = {tel: ((ED.T.tel || {})[x.n] || ''), mail: ((ED.T.mail || {})[x.n] || '')};
  if(!keep) ED.ct0 = Object.assign({}, x._ct);
  pinta(`<div class="kxs"><span>${esc(tcase(x.n))}</span><span>${esc(EVN[ev] || ev)}</span><span>${esc(x.rol || '')}</span>${x.fn ? `<span title="Fecha de nacimiento">Nac. ${esc(x.fn.split('-').reverse().join('/'))}</span>` : ''}</div>
  <div class="kxac" role="group" aria-label="Itinerario"><button type="button" class="kxab" id="a_env" title="Enviar la invitación con su itinerario por WhatsApp">${ICO.env}<span>Enviar itinerario</span></button><button type="button" class="kxab" id="a_wa" title="Copiar el texto del WhatsApp sin abrir WhatsApp">${ICO.wa}<span>Copiar para WhatsApp</span></button><button type="button" class="kxab" id="a_ml" title="Copiar el correo de invitación con formato">${ICO.ml}<span>Copiar para correo</span></button></div>
  <p class="kxm2" id="a_msg" style="margin:4px 0 0;min-height:18px;font-size:13px"></p>
  <fieldset><legend>Datos de contacto</legend><div class="g g3"><label class="f">Correo electrónico<input id="e_mail" type="email" value="${esc(x._ct.mail)}" autocomplete="off"></label><label class="f">Celular<input id="e_tel" type="tel" value="${esc(x._ct.tel)}" inputmode="numeric" autocomplete="off"></label><label class="f">Fecha de nacimiento<input id="e_fn" type="date" value="${esc(x.fn || '')}"></label></div></fieldset>
  <div class="g g2"><label class="f">Estatus<select id="e_st">${STS().map(t => `<option ${N(t) === N(x.st) ? 'selected' : ''}>${esc(t)}</option>`).join('')}</select></label>
  <div><div class="kxm2" style="margin:0 0 4px;font-size:12.5px;font-weight:600">¿Cómo llega?</div><div class="chips" id="e_tipo">${TIPOS.map(([k, t]) => `<label><input type="radio" name="tipo" value="${k}" ${((x.tipo || 'vuelo') === 'vuelo' && x.vt ? 'vueter' : (x.tipo || 'vuelo')) === k ? 'checked' : ''}>${t}</label>`).join('')}</div></div></div>
  <fieldset data-show="vuelo vueter"><legend>Segmentos de vuelo</legend>
    <div class="g g3"><label class="f">PNR (clave de reserva)<input id="e_cl" value="${esc(x.cl || '')}" style="text-transform:uppercase"></label><label class="f">Clave de aerolínea (llegada)<input id="e_ci" value="${esc(x.ci || '')}" style="text-transform:uppercase"></label><label class="f">Clave de aerolínea (regreso)<input id="e_cr" value="${esc(x.cr || '')}" style="text-transform:uppercase"></label></div>
    <div class="gdsbar"><p class="hint" style="margin:0">La hora va en formato de 0 a 24 h: puedes escribirla con o sin dos puntos (0750 o 07:50). Máximo 2 segmentos de ida y 2 de regreso.</p><button type="button" class="gdsbtn" id="e_gds" aria-expanded="false" hidden>SEGMENTOS <b>GDS</b></button></div>
    <div id="e_gdsp" class="gdsp" hidden><div class="gdsh"><b>SEGMENTOS</b><span id="e_gdsn" class="gdsn"></span></div>
      <textarea id="e_gdst" spellcheck="false" placeholder=" 1  AM 701 N 20JAN 3 HMOMEX DK1  0605 0945  20JAN  E  0 7M8 R\n 2  AM 714 N 21JAN 4 MEXHMO DK1  2135 2335  21JAN  E  0 7M8 R"></textarea>
      <p class="kxm2" style="font-size:13px;margin:6px 0">Pega el itinerario tal como sale de <b>Sabre o Amadeus</b> (se ignoran las líneas de código compartido y <code>SEE RTSVC</code>). Acepta horas con A / P (418P → 16:18) o de 24 horas (1615), estatus como SS1 o HK1, y llegadas al día siguiente (+1 o #).</p>
      <div id="e_gdsv"></div>
      <div class="kxr" style="margin-top:8px"><button type="button" class="kxp1" id="e_gdsok" disabled>Usar estos segmentos</button><button type="button" class="kxp2" id="e_gdsx">Borrar y pegar otra</button></div></div>
    <div id="e_segs">${segs.map(segHTML).join('')}</div>
    <div class="kxr" style="justify-content:flex-end;margin-top:4px"><button type="button" class="kxp2" id="e_add">＋ Agregar segmento</button></div>
    ${(x.ev || []).length > 1 ? `<p class="kxm2" style="margin:10px 0 0;font-size:12.5px"><b>Costos del boleto para el reporte de ${esc(EVN[ED.evC] || ED.evC)}</b> · cada evento lleva los montos de su propio reporte.</p>` : ''}
    <div class="g g4" style="margin-top:10px"><label class="f">Tarifa base<input id="e_tar" value="${Y.tarifa ? mx(Y.tarifa) : ''}" inputmode="decimal" data-mxn></label><label class="f">IVA<input id="e_iva" value="${Y.iva ? mx(Y.iva) : ''}" inputmode="decimal" data-mxn></label><label class="f">Otros imp. + TUA<input id="e_otr" value="${Y.otros ? mx(Y.otros) : ''}" inputmode="decimal" data-mxn></label><label class="f">Total del boleto<input id="e_tot" value="${Y.total ? mx(Y.total) : ''}" readonly style="background:#F4FAF6;font-weight:700"></label></div>
    <div class="g g2" style="margin-top:10px"><div><div class="kxm2" style="margin:0 0 4px;font-size:12.5px;font-weight:600">Equipaje documentado</div><div class="chips">${[['', 'Preguntar al invitado'], ['si', 'Sí, una maleta 25 kg'], ['no', 'No requiere']].map(([k, t]) => `<label><input type="radio" name="eq" value="${k}" ${(x.eq || '') === k ? 'checked' : ''}>${t}</label>`).join('')}</div></div>
</div>
  </fieldset>
  <fieldset data-show="terrestre vueter"><legend>Traslado terrestre</legend><div class="g g2"><label class="f">Ciudad de origen<input id="e_cd" value="${esc(x.cd || '')}"></label><div class="kxm2" style="align-self:end">Si se deja vacía, la invitación le pide confirmar su ciudad de origen.<span class="vtn"><br><b>Vuelo + traslado:</b> aplica de su ciudad al aeropuerto (ida) y del aeropuerto a su ciudad (regreso), con las fechas de sus vuelos.</span></div></div></fieldset>
  <fieldset data-show="local cuenta"><legend>Estacionamiento</legend><div class="chips"><label><input type="radio" name="est" value="1" ${x.est ? 'checked' : ''}>Incluido</label><label><input type="radio" name="est" value="0" ${x.est ? '' : 'checked'}>No aplica</label></div></fieldset>
  <fieldset data-show="vuelo vueter terrestre cuenta"><legend>Hospedaje</legend><div class="g g3">
    <div><div class="kxm2" style="margin:0 0 4px;font-size:12.5px;font-weight:600">Habitación</div><div class="chips"><label><input type="radio" name="hab" value="compartida" ${x.hab !== 'nocomp' ? 'checked' : ''}>Compartida</label><label><input type="radio" name="hab" value="nocomp" ${x.hab === 'nocomp' ? 'checked' : ''}>Prefiere no compartir</label></div></div>
    <label class="f">Costo de habitación sencilla por noche<input id="e_hs" value="${mxn(hsA)}" inputmode="decimal"></label>
    <div><div class="kxm2" style="margin:0 0 4px;font-size:12.5px;font-weight:600">Sencilla</div><div class="chips">${[['opc', 'Opcional'], ['ok', 'Confirmada (pago pendiente)'], ['pag', 'Pagada']].map(([k, t]) => `<label><input type="radio" name="hse" value="${k}" ${hsE === k ? 'checked' : ''}>${t}</label>`).join('')}</div></div></div>
    <div class="ruta" style="margin-top:12px;padding-top:12px;border-top:1px solid #E1E8E3"><div class="kxm2" style="margin:0 0 4px;font-size:12.5px;font-weight:600">Noches fuera de las fechas del evento</div>
      <input type="checkbox" id="e_pern" hidden ${x.pr || x.pr2 ? 'checked' : ''}><button type="button" class="rutab" id="e_ruta" aria-pressed="${x.pr || x.pr2 ? 'true' : 'false'}"><span class="rk"></span>Por ruta</button>
      <p class="kxm2" id="e_rutah" style="margin:6px 0 0;font-size:12.5px"></p>
      <label class="f" id="e_extl" style="margin-top:6px">Hotel de la 3ª noche en adelante (solo KO Agentes; vacío = Hotel NH T2 Aeropuerto)<input id="e_ext" value="${esc(x.ext || '')}"></label></div></fieldset>
  <fieldset><legend>Comentarios</legend><div class="g g2"><label class="f">Observación para el invitado (aparece en su invitación)<textarea id="e_obs">${esc(notas)}</textarea></label>
    <label class="f">Comentario interno (solo Staff)<textarea id="e_com">${esc(x.com || '')}</textarea></label></div></fieldset>
  <div id="e_err"></div>
  <div class="kxr"><button type="button" class="kxp1" id="e_pub">Guardar cambios</button><button type="button" class="kxp2" id="e_prev">Vista previa</button></div>
  <p class="kxm2" id="kxm" style="margin-top:8px">Guarda directo (por ejemplo, un cambio de estatus) o revisa antes la vista previa de su invitación.</p>`);
  const $ = id => document.getElementById(id), box = $('e_segs');
  const showT = () => { const t = (document.querySelector('#kxl [name=tipo]:checked') || {}).value; document.querySelectorAll('#kxl fieldset[data-show]').forEach(f => f.style.display = f.dataset.show.split(' ').includes(t) ? '' : 'none'); document.querySelectorAll('#kxl .vtn').forEach(z => z.style.display = t === 'vueter' ? '' : 'none'); };
  document.querySelectorAll('#kxl [name=tipo]').forEach(r => r.onchange = showT); showT();
  edAcciones(x);
  const tot = () => { const t = num($('e_tar').value) + num($('e_iva').value) + num($('e_otr').value); $('e_tot').value = t ? mx(t) : ''; };
  ['e_tar', 'e_iva', 'e_otr'].forEach(k => { const el = $(k); el.oninput = tot; /* formato MXN: al escribir se ve el número, al salir del campo se ve $6,420.00 */
    el.onfocus = () => { const n = num(el.value); el.value = n ? String(n) : ''; setTimeout(() => el.select(), 0); };
    el.onblur = () => { const n = num(el.value); el.value = n ? mx(n) : ''; tot(); }; });
  $('e_hs').onfocus = e => { const n = num(e.target.value); e.target.value = n ? String(n) : ''; }; $('e_hs').onblur = e => { e.target.value = mxn(num(e.target.value)); };
  const wire = () => box.querySelectorAll('.seg').forEach((sg, i) => { sg.querySelector('.num').textContent = i + 1; sg.querySelector('.del').onclick = () => { sg.remove(); wire(); };
    sg.querySelector('[data-k=a]').onchange = e => sg.querySelector('[data-otra]').style.visibility = e.target.value === 'OTRA' ? 'visible' : 'hidden';
    sg.querySelector('[data-sgb]').onclick = () => sgGds(sg, i);
    sg.querySelectorAll('[data-k=s],[data-k=l]').forEach(t => t.onblur = () => { const k = t.value.replace(/\D/g, ''); if(k.length >= 3 && k.length <= 4){ const h = +k.slice(0, k.length - 2), mm = k.slice(-2); t.value = h <= 23 && +mm <= 59 ? p2(h) + ':' + mm : t.value; } else if(k.length && k.length <= 2 && +k <= 23) t.value = p2(+k) + ':00'; }); });
  const XS = '<svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18" stroke="currentColor" stroke-width="2.2" fill="none" stroke-linecap="round"/></svg>';
  const sgGds = (sg, i) => { const old = $('kxsg'); if(old) old.remove();
    $('kxl').insertAdjacentHTML('beforeend', `<div id="kxsg" role="dialog" aria-modal="true" aria-label="Segmento ${i + 1} desde GDS"><div class="sgm">
      <div class="sgmh"><div><b>SEGMENTO ${i + 1}</b> <span>· GDS</span></div><button type="button" class="sgx" id="sg_x" aria-label="Cerrar">${XS}</button></div>
      <p class="hint" style="margin:0 0 8px">Pega la línea de este segmento tal como sale en Sabre o Amadeus. Si son segmentos casados (con conexión), pega las 2 líneas y se agregan juntas a la ida o al regreso.</p>
      <textarea id="sg_t" spellcheck="false" rows="3" placeholder=" 1  AM 2421 N 17JAN 7 MAMMTY DK1  0700 0815\n 2  AM  905 N 17JAN 7 MTYMEX DK1  0930 1100"></textarea>
      <div id="sg_v"></div>
      <div class="kxr" style="margin-top:12px"><button type="button" class="kxp1" id="sg_ok" disabled>Guardar en segmento ${i + 1}</button><button type="button" class="kxp2" id="sg_c">Cancelar</button></div></div></div>`);
    const t = $('sg_t'); let G = [], err = '';
    const cerrar = () => { const z = $('kxsg'); if(z) z.remove(); const bt = sg.querySelector('[data-sgb]'); if(bt && bt.isConnected) bt.focus(); };
    const vista = () => { G = leerGds(t.value).slice(0, 3); err = '';
      if(!G.length){ $('sg_ok').disabled = true; $('sg_v').innerHTML = t.value.trim() ? '<div class="kxe" style="margin:8px 0 0">No reconocí la línea. Revisa que empiece con el número de segmento (1, 2…).</div>' : ''; return; }
      const dir = G.some(g => g.d === 'MEX') ? 'ida' : G.some(g => g.o === 'MEX') ? 'reg' : (sg.querySelector('.tp input:checked') || {}).value || 'ida';
      G.forEach(g => g.dir = dir); G.sort((a, c) => (a.f + a.s).localeCompare(c.f + c.s));
      const otros = [...box.querySelectorAll('.seg')].filter(z => z !== sg && ((z.querySelector('.tp input:checked') || {}).value || 'ida') === dir).length;
      if(G.length > 2) err = 'Máximo 2 segmentos por trayecto (ida o regreso). Para todo el itinerario usa el botón SEGMENTOS GDS de arriba.';
      else if(otros + G.length > 2) err = `Ya hay ${otros} segmento${otros === 1 ? '' : 's'} de ${dir === 'ida' ? 'ida' : 'regreso'}; con ${G.length === 1 ? 'este' : 'estos'} serían más de 2. Borra el que sobra antes de guardar.`;
      else if(G.length === 2 && G[0].d !== G[1].o) err = `Los segmentos no conectan: el primero llega a ${G[0].d} y el segundo sale de ${G[1].o}.`;
      $('sg_ok').disabled = !!err; $('sg_ok').textContent = G.length === 2 ? `Guardar en segmentos ${i + 1} y ${i + 2}` : `Guardar en segmento ${i + 1}`;
      const aer = g => { const v = vSplit(g.v); return v.a === 'OTRA' ? v.o : g.v; };
      $('sg_v').innerHTML = `${err ? `<div class="kxe" style="margin:8px 0 0">${esc(err)}</div>` : G.length === 2 ? `<div class="kxo" style="margin:8px 0 0">Segmentos casados de ${dir === 'ida' ? 'ida' : 'regreso'}: conexión en <b>${esc(G[0].d)}</b>.</div>` : ''}
        <div class="kxm2 sgl">ASÍ SE GUARDARÁ</div>
        <div class="gdst sgtab"><div class="gh"><span>Tipo</span><span>Fecha</span><span>Vuelo</span><span>Origen</span><span>Destino</span><span>Sale</span><span>Llega</span></div>
        ${G.map(g => `<div><span class="gtag ${dir}">${dir === 'ida' ? 'Ida' : 'Regreso'}</span><span>${esc(fcorta(g.f))}</span><span>${esc(aer(g))}</span><span>${esc(g.o)}</span><span>${esc(g.d)}</span><span>${esc(g.s)}</span><span>${esc(g.l)}${g.mas ? ' <small>+1</small>' : ''}</span></div>`).join('')}</div>
        <div class="kxm2 sgl">ASÍ LO VERÁ EL INVITADO</div>
        <div class="sgpv">✈️ <b>${dir === 'ida' ? 'Vuelo de llegada' : 'Vuelo de regreso'}</b>${G.length === 2 ? ' (con conexión)' : ''}${G.map(g => `<br>${esc(fcorta(g.f))} · ${esc(aer(g))} · Sale de <b>${esc(g.o)}</b> ${esc(g.s)} h → Llega a <b>${esc(g.d)}</b> ${esc(g.l)} h${g.mas ? ' (día siguiente)' : ''}`).join('')}</div>`; };
    t.oninput = vista; t.focus();
    $('sg_x').onclick = cerrar; $('sg_c').onclick = cerrar;
    $('kxsg').onclick = e => { if(e.target.id === 'kxsg') cerrar(); };
    $('kxsg').onkeydown = e => { if(e.key === 'Escape'){ e.stopPropagation(); cerrar(); } };
    $('sg_ok').onclick = () => { if(!G.length || err) return;
      let n = Math.max(-1, ...[...box.querySelectorAll('.seg')].map(z => +z.dataset.i || 0)) + 1;
      const html = G.map((g, j) => segHTML(g, j ? n++ : n++)).join('');
      sg.insertAdjacentHTML('afterend', html); const nuevos = []; let z = sg.nextElementSibling; for(let j = 0; j < G.length; j++){ nuevos.push(z); z = z.nextElementSibling; }
      sg.remove(); wire(); cerrar();
      nuevos.forEach(z => { z.classList.add('sgfl'); setTimeout(() => z.classList.remove('sgfl'), 1600); }); };
    vista(); };
  wire();
  /* Botón "Por ruta": si sus vuelos quedan fuera de las fechas del evento, MetLife cubre esas noches y traslados (pernocta por ruta); si no, la invitación indica que corren por su cuenta */
  const rutaUp = () => { const on = $('e_pern').checked, K = kox(), EV = (x.ev || []).map(k => K[k]).filter(Boolean), ini = EV.map(e => e.ini).sort()[0] || E.ini, fin = EV.map(e => e.fin).sort().pop() || E.fin;
    const F = [...box.querySelectorAll('.seg')].map(sg => ({d: (sg.querySelector(`[name=tp${sg.dataset.i}]:checked`) || {}).value || 'ida', f: (sg.querySelector('[data-k=f]') || {}).value || ''})).filter(z => z.f);
    const antes = F.some(z => z.d === 'ida' && z.f < ini), despues = F.some(z => z.d === 'reg' && z.f > fin), fuera = antes || despues;
    $('e_ruta').setAttribute('aria-pressed', on ? 'true' : 'false'); $('e_extl').style.display = on && despues && (x.ev || []).includes('agentes') ? '' : 'none';
    $('e_rutah').innerHTML = !fuera ? (on ? '<b>Por ruta activado.</b> Sus vuelos están dentro de las fechas del evento, así que no cambia nada en la invitación.' : 'Sus vuelos están dentro de las fechas del evento.')
      : on ? `<b>MetLife cubre</b> las noches y los traslados fuera de las fechas del evento por la ruta de su vuelo (${[antes && 'llega antes', despues && 'regresa después'].filter(Boolean).join(' y ')}). La invitación lo indica como <b>pernocta por ruta</b>.`
      : `Sus vuelos ${[antes && 'llegan antes', despues && 'regresan después'].filter(Boolean).join(' y ')} de las fechas del evento. Sin "Por ruta", la invitación indica que esas noches y traslados <b>corren por su cuenta</b>.`; };
  $('e_ruta').onclick = () => { $('e_pern').checked = !$('e_pern').checked; rutaUp(); };
  box.addEventListener('change', rutaUp); box.addEventListener('input', e => { if(e.target.matches('[data-k=f]')) rutaUp(); }); rutaUp();
  $('e_add').onclick = () => { const n = box.querySelectorAll('.seg').length; const prev = box.querySelectorAll('.seg')[n - 1]; box.insertAdjacentHTML('beforeend', segHTML({dir: n >= 1 ? 'reg' : 'ida', f: '', o: prev ? prev.querySelector('[data-k=d]').value : '', d: prev ? prev.querySelector('[data-k=o]').value : ''}, n)); wire(); };
  { let G = [];
    const vista = () => { G = leerGds($('e_gdst').value); $('e_gdsn').textContent = G.length ? `${G.length} segmento${G.length === 1 ? '' : 's'}` : '';
      $('e_gdsok').disabled = !G.length;
      $('e_gdsv').innerHTML = G.length ? `<div class="kxm2" style="font-size:12px;font-weight:700;letter-spacing:.08em;margin:6px 0 4px">ASÍ SE GUARDARÁ</div><div class="gdst">${G.map(g => `<div><span class="gtag ${g.dir}">${g.dir === 'ida' ? 'Ida' : 'Regreso'}</span><span>${esc(fcorta(g.f))}</span><span>${esc(g.v)}</span><span>${esc(g.o)}</span><span>${esc(g.d)}</span><span>${esc(g.s)}</span><span>${esc(g.l)}${g.mas ? ' <small>+1</small>' : ''}</span></div>`).join('')}</div>`
        : ($('e_gdst').value.trim() ? '<div class="kxe" style="margin:6px 0">No reconocí segmentos. Revisa que cada línea empiece con el número de segmento (1, 2…).</div>' : ''); };
    $('e_gds').onclick = () => { const p = $('e_gdsp'); p.hidden = !p.hidden; $('e_gds').setAttribute('aria-expanded', !p.hidden); if(!p.hidden) $('e_gdst').focus(); };
    $('e_gdst').oninput = vista;
    $('e_gdsx').onclick = () => { $('e_gdst').value = ''; vista(); $('e_gdst').focus(); };
    $('e_gdsok').onclick = () => { const I = G.filter(g => g.dir === 'ida'), Rg = G.filter(g => g.dir === 'reg');
      if(I.length > 2 || Rg.length > 2){ $('e_gdsv').insertAdjacentHTML('beforeend', '<div class="kxe" style="margin:6px 0">Máximo 2 segmentos de ida y 2 de regreso.</div>'); return; }
      box.innerHTML = G.map((g, i) => segHTML(g, i)).join(''); wire(); $('e_gdsp').hidden = true; $('e_gds').setAttribute('aria-expanded', 'false');
      box.insertAdjacentHTML('beforebegin', `<div class="kxo" id="e_gdsmsg" style="margin:8px 0">Se cargaron ${G.length} segmento${G.length === 1 ? '' : 's'} desde el GDS. Revísalos y toca Vista previa.</div>`); setTimeout(() => { const z = $('e_gdsmsg'); if(z) z.remove(); }, 6000); }; }
  $('e_prev').onclick = () => { try{ const nx = edLeer(); edPreview(nx); }catch(err){ $('e_err').innerHTML = `<div class="kxe">${esc(err.message)}</div>`; } };
  /* Guardar directo sin pasar por la vista previa ni por el Excel (p. ej. "Pendiente por mandar" → "Local confirmado") */
  $('e_pub').onclick = () => { $('e_err').innerHTML = ''; try{ const {x, y} = edLeer(), ch = edCambios(ED.orig, x, ED.origR, y);
      if(!ch.length){ $('kxm').innerHTML = '<span style="color:#B3261E">No hay cambios por guardar.</span>'; return; }
      $('kxm').innerHTML = `Cambios: ${ch.map(esc).join(' · ')}`; edPublicar(x, y, ch.length);
    }catch(err){ $('e_err').innerHTML = `<div class="kxe">${esc(err.message)}</div>`; } };
}
/* Botones de itinerario dentro de Editar invitado: los mismos textos que los botones de la lista (información guardada) */
const ICO = {env: '<svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><rect x="6" y="2.5" width="12" height="19" rx="2.5" stroke="currentColor" stroke-width="1.8" fill="none"/><path d="M11 18h2" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>',
  wa: '<svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><path d="M4 5.5A2.5 2.5 0 0 1 6.5 3h11A2.5 2.5 0 0 1 20 5.5v8a2.5 2.5 0 0 1-2.5 2.5H10l-4.5 4v-4H6.5A2.5 2.5 0 0 1 4 13.5z" stroke="currentColor" stroke-width="1.8" fill="none" stroke-linejoin="round"/><path d="M8.5 9.5h7M8.5 12.5h4" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>',
  ml: '<svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><rect x="3" y="5" width="18" height="14" rx="2.5" stroke="currentColor" stroke-width="1.8" fill="none"/><path d="M4 7l8 6 8-6" stroke="currentColor" stroke-width="1.8" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>'};
function edAcciones(x){
  const $ = id => document.getElementById(id), msg = t => { const m = $('a_msg'); if(m) m.innerHTML = t; };
  const fila = () => { try{ /* global DATA */ return DATA.find(r => r.n === x.n && !r.staff) || null; }catch(e){ return null; } };
  const sinFila = () => msg('<span style="color:#B3261E">Guarda primero al invitado y recarga Staff para usar estos botones.</span>');
  const marca = b => { b.classList.add('ok'); setTimeout(() => b.classList.remove('ok'), 1800); };
  const copiaTxt = (t, ok) => { const f = () => { const a = document.createElement('textarea'); a.value = t; document.body.appendChild(a); a.select(); try{ document.execCommand('copy'); ok(); }catch(e){} a.remove(); };
    try{ navigator.clipboard.writeText(t).then(ok, f); }catch(e){ f(); } };
  $('a_env').onclick = () => { const r = fila(); if(!r) return sinFila(); const tel = ($('e_tel').value || '').replace(/\D/g, '').slice(-10);
    if(tel.length !== 10) return msg('<span style="color:#B3261E">Escribe un celular de 10 dígitos para enviar el itinerario.</span>');
    let t = ''; try{ /* global invWa */ t = invWa(r); }catch(e){ return msg('<span style="color:#B3261E">No se pudo armar el texto de la invitación.</span>'); }
    window.open(`https://wa.me/52${tel}?text=${encodeURIComponent(t)}`, '_blank', 'noopener'); marca($('a_env'));
    msg(`Se abrió WhatsApp con la invitación de <b>${esc(tcase(x.n))}</b>.`); };
  $('a_wa').onclick = () => { const r = fila(); if(!r) return sinFila(); let t = '';
    try{ t = root.KO && root.KO.waSeg ? root.KO.waSeg(r) : invWa(r); }catch(e){ return msg('<span style="color:#B3261E">No se pudo armar el texto de WhatsApp.</span>'); }
    copiaTxt(t, () => { marca($('a_wa')); msg(`<b>Texto de WhatsApp copiado</b> (${(t.length + (t.match(/\n/g) || []).length).toLocaleString('es-MX')} caracteres). Pégalo en el chat del invitado.`); }); };
  $('a_ml').onclick = () => { const r = fila(); if(!r) return sinFila(); let asunto = ''; try{ /* global invAsunto */ asunto = invAsunto(r); }catch(e){}
    const ok = () => { marca($('a_ml')); msg(`<b>Correo de invitación copiado con formato.</b> Pégalo en el cuerpo del correo.${asunto ? ` Asunto sugerido: <b>${esc(asunto)}</b>` : ''}`); };
    let plano = ''; try{ /* global invTxt */ plano = invTxt(r); }catch(e){ return msg('<span style="color:#B3261E">No se pudo armar el correo de invitación.</span>'); }
    try{ /* global vueloPropPNG, invHTML */ const html = Promise.resolve().then(() => vueloPropPNG(r)).catch(() => '').then(v => new Blob([invHTML(r, v)], {type: 'text/html'}));
      navigator.clipboard.write([new ClipboardItem({'text/html': html, 'text/plain': new Blob([plano], {type: 'text/plain'})})]).then(ok, () => copiaTxt(plano, ok)); }
    catch(e){ copiaTxt(plano, ok); } };
}
function edLeer(){
  const x = JSON.parse(JSON.stringify(ED.x)), y = JSON.parse(JSON.stringify(ED.y)), $ = id => document.getElementById(id), q = s => document.querySelector('#kxl ' + s);
  const ev = (x.ev || [])[0], E = kox()[ev] || {};
  x.st = $('e_st').value; const tsel = (q('[name=tipo]:checked') || {}).value || 'vuelo', tipo = tsel === 'vueter' ? 'vuelo' : tsel;
  if(tsel === 'vueter') x.vt = 1; else delete x.vt;
  x.tipo = tipo; if(tipo === 'local'){ x.loc = 1; delete x.vu; delete x.pe; } else { delete x.loc; if(tipo === 'vuelo'){ x.vu = 1; x.pe = 1; } }
  if(tipo === 'vuelo'){
    const segs = [...document.querySelectorAll('#kxl .seg')].map((sg, i) => { const g = k => (sg.querySelector(`[data-k=${k}]`) || {}).value || '';
      const dir = (sg.querySelector(`[name=tp${sg.dataset.i}]:checked`) || {}).value || 'ida', a = g('a'), aer = a === 'OTRA' ? N(g('ao')) : a;
      const sgm = {dir, f: g('f'), s: hora(g('s')), l: hora(g('l')), o: N(g('o')), d: N(g('d')), v: (aer + ' ' + g('n').replace(/\D/g, '')).trim()};
      if(!a) throw new Error(`Segmento ${i + 1}: selecciona la aerolínea (o elige "Otra" y escríbela).`); if(a === 'OTRA' && !N(g('ao'))) throw new Error(`Segmento ${i + 1}: escribe el nombre de la aerolínea.`);
      const falta = ['f', 's', 'l', 'o', 'd'].filter(k => !sgm[k]); if(falta.length || !g('n')) throw new Error(`Segmento ${i + 1}: completa fecha, horas, origen, destino y número de vuelo.`);
      if(!/^[A-Z]{3}$/.test(sgm.o) || !/^[A-Z]{3}$/.test(sgm.d)) throw new Error(`Segmento ${i + 1}: origen y destino van con el código de 3 letras del aeropuerto (ej. GDL, MEX).`);
      return sgm; });
    const ord = L => L.sort((a, b) => (a.f + a.s).localeCompare(b.f + b.s)), I = ord(segs.filter(s => s.dir === 'ida')), Rg = ord(segs.filter(s => s.dir === 'reg'));
    if(I.length > 2 || Rg.length > 2) throw new Error('Máximo 2 segmentos de ida y 2 de regreso.');
    const L = s => s ? {v: s.v, f: s.f, o: s.o, d: s.d, s: s.s, l: s.l} : null;
    x.c1 = I.length === 2 ? L(I[0]) : null; x.ida = L(I[I.length - 1]); x.reg = L(Rg[0]); x.c2 = Rg.length === 2 ? L(Rg[1]) : null;
    x.cl = N($('e_cl').value); x.ci = N($('e_ci').value); x.cr = N($('e_cr').value);
    { const t = num($('e_tar').value), i = num($('e_iva').value), o = num($('e_otr').value); csPon(y, ED.evC || (x.ev || [])[0], {tarifa: t, iva: i, otros: o, total: Math.round((t + i + o) * 100) / 100}); }
    const eq = (q('[name=eq]:checked') || {}).value || ''; if(eq) x.eq = eq; else delete x.eq;
    const A = x.ida || x.c1, B = x.reg || x.c2, pv = $('e_pern').checked, ext = $('e_ext').value.trim();
    if(pv && A && A.f < E.ini) x.pr = A.f; else delete x.pr; if(pv && B && B.f > E.fin) x.pr2 = B.f; else delete x.pr2;
    if(pv && x.pr2 && ext) x.ext = ext; else delete x.ext; if(pv) x.pern = x.pern || 'APLICA'; else delete x.pern;
  } else { ['c1', 'ida', 'reg', 'c2'].forEach(k => x[k] = null); }
  if(tipo === 'terrestre' || tsel === 'vueter'){ const cd = $('e_cd').value.trim(); if(cd) x.cd = cd; else delete x.cd; }
  if(tipo === 'local' || tipo === 'cuenta') x.est = (q('[name=est]:checked') || {}).value === '1' ? 1 : 0;
  if(tipo !== 'local'){ x.hab = (q('[name=hab]:checked') || {}).value || 'compartida'; const a = num($('e_hs').value), se = (q('[name=hse]:checked') || {}).value;
    if(a){ x.hs = 'COSTO POR HABITACION SENCILLA ' + mx(a) + (se === 'ok' ? ' - SI LA PAGARA' : se === 'pag' ? ' - PAGADA' : ''); if(se !== 'opc') x.hsOk = 1; else delete x.hsOk; if(se === 'pag') x.hsPag = 1; else delete x.hsPag; }
    else { delete x.hs; delete x.hsOk; delete x.hsPag; } }
  const obs = $('e_obs').value.split(/\n\s*\n/).map(t => t.trim()).filter(Boolean);
  x.notas = (x.notas || []).filter(n => n.k !== 'ko').concat(obs.map(t => ({k: 'ko', t})));
  x.com = $('e_com').value.trim();
  const tel = ($('e_tel').value || '').replace(/\D/g, ''), mail = ($('e_mail').value || '').trim().toLowerCase(), fn = $('e_fn').value;
  if(tel && tel.length < 10) throw new Error('El celular debe tener 10 dígitos.');
  if(mail && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(mail)) throw new Error('Revisa el correo electrónico.');
  x._ct = {tel: tel.slice(-10), mail}; if(fn) x.fn = fn; else delete x.fn;
  y.st = x.st; y.tipo = x.tipo;
  return {x, y};
}
function edCambios(a, b, ya, yb){
  const ch = [], F = {st: 'Estatus', tipo: 'Cómo llega', cl: 'PNR', ci: 'Clave de aerolínea (llegada)', cr: 'Clave de aerolínea (regreso)', cd: 'Ciudad de origen', hab: 'Habitación', eq: 'Equipaje documentado', est: 'Estacionamiento', ext: 'Hotel de la noche extra', com: 'Comentario interno'};
  for(const k of ['c1', 'ida', 'reg', 'c2']) if(!legEq(a[k], b[k])) ch.push(`${LEGN[k]}: ${legTxt(a[k])} → ${legTxt(b[k])}`);
  for(const [k, t] of Object.entries(F)) if(String(a[k] == null ? '' : a[k]) !== String(b[k] == null ? '' : b[k])) ch.push(`${t}: ${a[k] === '' || a[k] == null ? '—' : a[k]} → ${b[k] === '' || b[k] == null ? '—' : b[k]}`);
  const c0 = ED.ct0 || {}, c1 = b._ct || c0;
  if((c0.mail || '') !== (c1.mail || '')) ch.push(`Correo: ${c0.mail || '—'} → ${c1.mail || '—'}`);
  if((c0.tel || '') !== (c1.tel || '')) ch.push(`Celular: ${c0.tel || '—'} → ${c1.tel || '—'}`);
  if((a.fn || '') !== (b.fn || '')) ch.push(`Fecha de nacimiento: ${a.fn ? fcorta(a.fn) : '—'} → ${b.fn ? fcorta(b.fn) : '—'}`);
  if(!!a.vt !== !!b.vt) ch.push(`Traslado terrestre adicional (su ciudad ↔ aeropuerto): ${b.vt ? 'sí aplica' : 'no aplica'}`);
  if((a.pr || '') !== (b.pr || '') || (a.pr2 || '') !== (b.pr2 || '')) ch.push(`Pernocta por ruta: ${b.pr || b.pr2 ? [b.pr && 'llega ' + fcorta(b.pr), b.pr2 && 'regresa ' + fcorta(b.pr2)].filter(Boolean).join(' · ') : 'no aplica'}`);
  if(String(a.hs || '') !== String(b.hs || '') || !!a.hsOk !== !!b.hsOk || !!a.hsPag !== !!b.hsPag) ch.push(`Habitación sencilla: ${b.hs ? mx(amt(b.hs)) + ' por noche · ' + (b.hsPag ? 'pagada' : b.hsOk ? 'confirmada, pago pendiente' : 'opcional') : 'sin costo'}`);
  const na = (a.notas || []).filter(n => n.k === 'ko').map(n => n.t).join('|'), nb = (b.notas || []).filter(n => n.k === 'ko').map(n => n.t).join('|'); if(na !== nb) ch.push('Observación para el invitado actualizada');
  { const ca = csDe(ya || {}, ED.evC), cb = csDe(yb || {}, ED.evC); for(const [k, t] of [['tarifa', 'Tarifa'], ['iva', 'IVA'], ['otros', 'Otros imp. + TUA'], ['total', 'Total']]) if(Math.abs((+ca[k] || 0) - (+cb[k] || 0)) > 0.005) ch.push(`${t}${(ya && (ya.ev || []).length > 1) || (yb && (yb.ev || []).length > 1) ? ' (' + (EVN[ED.evC] || ED.evC) + ')' : ''}: ${mx(ca[k])} → ${mx(cb[k])}`); }
  return ch;
}
function edPreview({x, y}){
  const ch = edCambios(ED.orig, x, ED.origR, y);
  let wa = ''; try{ wa = root.KO.waSeg(x); }catch(e){ wa = '(No se pudo generar la vista previa: ' + e.message + ')'; }
  let cf = ''; try{ cf = root.KO.confTxt ? root.KO.confTxt(x) : ''; }catch(e){ cf = '(No se pudo generar la confirmación: ' + e.message + ')'; }
  const len = wa.length + (wa.match(/\n/g) || []).length;
  pinta(`<div class="kxs"><span>${esc(tcase(x.n))}</span><span>${ch.length} cambio${ch.length === 1 ? '' : 's'}</span></div>
    <div class="two"><div><b>Cambios</b>${ch.length ? `<ul>${ch.map(t => `<li>${esc(t)}</li>`).join('')}</ul>` : '<div class="kxo">No hay cambios.</div>'}</div>
    <div><div class="kxt" role="tablist"><button type="button" class="on" data-pv="inv" role="tab">Invitación (WhatsApp)</button><button type="button" data-pv="conf" role="tab">Confirmación</button></div>
      <div data-pvb="inv"><span class="kxm2" style="font-size:12.5px">${len.toLocaleString('es-MX')} de 2,000 caracteres</span><div class="pv">${esc(wa)}</div></div>
      <div data-pvb="conf" hidden><span class="kxm2" style="font-size:12.5px">Itinerario con claves e información importante, como se copia para el correo de confirmación</span><div class="pv">${esc(cf || 'Sin confirmación disponible.')}</div></div></div></div>
    <div class="kxr"><button class="kxp1" id="e_pub" ${ch.length ? '' : 'disabled'}>Guardar</button><button class="kxp2" id="e_edit">Seguir editando</button></div><p class="kxm2" id="kxm" style="margin-top:8px"></p>`);
  document.querySelectorAll('#kxl .kxt [data-pv]').forEach(b => b.onclick = () => { document.querySelectorAll('#kxl .kxt [data-pv]').forEach(z => z.classList.toggle('on', z === b)); document.querySelectorAll('#kxl [data-pvb]').forEach(z => z.hidden = z.dataset.pvb !== b.dataset.pv); });
  const volver = () => { ED.x = x; ED.y = y; edForm(x.n, x); const xb = document.querySelector('#kxl .kxx'); if(xb){ xb.onclick = cerrar; xb.title = ''; xb.setAttribute('aria-label', 'Cerrar'); } };
  document.getElementById('e_edit').onclick = volver;
  /* En la vista previa, la × regresa a editar al mismo invitado (no cierra) */
  const xb = document.querySelector('#kxl .kxx'); if(xb){ xb.onclick = volver; xb.title = 'Regresar a editar'; xb.setAttribute('aria-label', 'Regresar a editar'); }
  document.getElementById('e_pub').onclick = () => edPublicar(x, y, ch.length);
}
async function edPublicar(x, y, n){
  const pw = (pwSes() || '').trim().toLowerCase(), m = document.getElementById('kxm'), b = document.getElementById('e_pub');
  if(!pw){ m.textContent = 'Tu sesión de Staff terminó. Vuelve a entrar con tu contraseña y repite.'; return; }
  b.disabled = true; m.textContent = 'Guardando…';
  try{
    /* combina: vuelve a leer lo vigente y solo reemplaza a este invitado; si otra persona lo cambió a él mismo, se detiene */
    const igual = (a, b) => JSON.stringify(a) === JSON.stringify(b), CAMPOS = ['st', 'tipo', 'tarifa', 'iva', 'otros', 'total', 'cs', 'rp', 'se'];
    let out;
    for(let intento = 0; ; intento++){
      const d = await datosFrescos();
      let T, R; try{ T = await root.Cifra.descifrar(d.tel_s, pw); R = await root.Cifra.descifrar(d.rep_s, pw); }catch(e){ throw new Error('Tu sesión de Staff no es válida. Vuelve a entrar con tu contraseña.'); }
      let i = T.filas.findIndex(r => r.n === x.n); if(i < 0 && ED.nuevo === x.n){ T.filas.push(JSON.parse(JSON.stringify(ED.orig))); i = T.filas.length - 1; } /* invitado agregado a mano */ if(i < 0) throw new Error('No encontré al invitado.');
      const j = R.rep.filas.findIndex(r => N(r.n) === N(x.n)), yr = j >= 0 ? R.rep.filas[j] : {};
      if(d.rev !== ED.rev && ED.nuevo !== x.n && (!igual(T.filas[i], ED.orig) || CAMPOS.some(k => !igual(yr[k], (ED.origR || {})[k]))))
        throw new Error('Otra persona guardó cambios en este mismo invitado mientras editabas. Cierra y vuelve a abrirlo para ver lo más reciente.');
      const ct = x._ct, xs = Object.assign({}, x); delete xs._ct;
      if(ct){ T.tel = T.tel || {}; T.mail = T.mail || {}; if(ct.tel) T.tel[x.n] = ct.tel; else delete T.tel[x.n]; if(ct.mail) T.mail[x.n] = ct.mail; else delete T.mail[x.n]; }
      T.filas[i] = xs;
      if(j >= 0) Object.assign(R.rep.filas[j], {st: y.st, tipo: y.tipo, tarifa: y.tarifa, iva: y.iva, otros: y.otros, total: y.total}, y.cs ? {cs: y.cs} : {}); else R.rep.filas.push(Object.assign({n: x.n, ev: x.ev, rol: x.rol, rp: [ED.evC || (x.ev || [])[0]]}, y));
      catAll(T, R);
      out = await armar(d, T, R, pw); out.via = 'staff-manual';
      const rq = await fetch('publicar.php', {method: 'POST', headers: {'Content-Type': 'application/json', 'X-Key': pw, 'X-Base-Rev': String(d.rev)}, body: JSON.stringify(out)});
      const j2 = await rq.json().catch(() => ({}));
      if(rq.status === 409 && intento < 4){ m.textContent = 'Alguien más acaba de guardar; combinando tus cambios…'; await new Promise(z => setTimeout(z, 400 + Math.random() * 600)); continue; }
      if(!rq.ok || !j2.ok) throw new Error(j2.error || ('El servidor no aceptó la publicación (' + rq.status + ').'));
      ED.rev = j2.rev; break;
    }
    pinta(`<div class="kxo"><b>Guardado.</b> ${esc(tcase(x.n))}: ${n} cambio${n === 1 ? '' : 's'} · ${esc(out.actualizado)}.</div><div class="kxr"><button class="kxp1" id="kxrl">Recargar Staff</button></div>`);
    document.getElementById('kxrl').textContent = 'Recargar y volver al invitado';
    { const xb = document.querySelector('#kxl .kxx'); if(xb){ xb.onclick = cerrar; xb.title = ''; xb.setAttribute('aria-label', 'Cerrar'); } }
    document.getElementById('kxrl').onclick = () => root.KOVOLVER ? root.KOVOLVER(x.n) : location.reload();
  }catch(err){ b.disabled = false; m.innerHTML = `<span style="color:#B3261E">${esc(err.message || String(err))}</span>`; }
}
root.KOXL = {abrir, editar, nuevo};
})(typeof window !== 'undefined' ? window : globalThis);
