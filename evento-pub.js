/* Página pública de eventos capturados en el Panel: arma la información general y los itinerarios
   cifrados por nombre (cada invitado solo puede abrir el suyo escribiendo su nombre). Requiere cifra.js. */
(function(root){
  const M = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const nrm = t => String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z0-9Ñ ]/g, ' ').replace(/\s+/g, ' ').trim();
  const fRango = (a, b) => { if(!a) return ''; const A = a.split('-').map(Number), B = (b || a).split('-').map(Number);
    return a === (b || a) ? `${A[2]} de ${M[A[1] - 1]}` : A[1] === B[1] && B[2] === A[2] + 1 ? `${A[2]} y ${B[2]} de ${M[A[1] - 1]}` : A[1] === B[1] ? `${A[2]} al ${B[2]} de ${M[A[1] - 1]}` : `${A[2]} de ${M[A[1] - 1]} al ${B[2]} de ${M[B[1] - 1]}`; };
  const CONS = {vuelo: 'Vuelo redondo', hosp: 'Hospedaje en habitación compartida', sencilla: 'Habitación sencilla con costo', tras: 'Traslados aeropuerto – hotel – aeropuerto',
    alim: 'Alimentos según agenda', eq: 'Equipaje documentado', pern: 'Pernocta por ruta', local: 'Invitados locales sin vuelo'};
  /* formas del nombre con las que se puede buscar: completo, nombre + primer apellido, sin el último apellido */
  const variantes = n => { const W = nrm(n).split(' ').filter(Boolean), V = new Set([W.join(' ')]);
    if(W.length >= 3){ V.add(W.slice(0, -1).join(' ')); V.add(W[0] + ' ' + W[W.length - 2]); V.add(W[0] + ' ' + W[1]); }
    if(W.length >= 4){ V.add(W[0] + ' ' + W[2]); V.add(W.slice(0, 3).join(' ')); }
    return [...V].filter(v => v.split(' ').length >= 2); };
  const sha = async t => [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(t)))].map(b => b.toString(16).padStart(2, '0')).join('');
  const clave = (slug, v) => sha('mdv-ev|' + String(slug).toLowerCase() + '|' + nrm(v));
  const tit = t => String(t || '').toLowerCase().replace(/(^|\s)\S/g, c => c.toUpperCase()).replace(/ (De|Del|La|Las|Los|Y) /g, m => m.toLowerCase());
  /* D: datos del evento tal como se guardan en el Panel */
  /* slug: evento principal (las búsquedas se hacen en su página); ev: evento paralelo al que pertenece (opcional) */
  async function armar(D, slug, ev){
    const g = D.gen || {}, fch = fRango(g.ini, g.fin), par = String(g.par || '').trim(), lug = D.lug && D.lug.on && D.lug.n ? {n: D.lug.n, dir: D.lug.dir || ''} : null;
    const sedes = (D.sed || []).filter(x => x.h).map(x => ({g: x.g || par, f: x.f || fch, h: x.h, dir: x.dir || '', ci: x.ci || '', co: x.co || ''}));
    if(!sedes.length && D.sedPend) sedes.push({g: par, f: fch, h: 'Sede y hotel por confirmar', dir: '', ci: '', co: ''}); /* pendiente en el Panel */
    const info = {n: g.n || '', par, cli: g.cli || '', ini: g.ini || '', fin: g.fin || '', fch, sedes, lug,
      con: ((D.con || {}).sel || []).map(k => CONS[k]).filter(Boolean), nota: (D.con || {}).nota || '',
      age: (D.age || []).filter(x => x.f && x.a).sort((a, b) => (a.f + a.h).localeCompare(b.f + b.h)).map(x => ({f: x.f, h: x.h || '', a: x.a, l: x.l || ''}))};
    const G = [];
    for(const x of (D.inv || [])){ if(!x.n || /CANCEL/i.test(x.st || '')) continue;
      const si = Math.max(0, sedes.findIndex(s => s.g && x.r && nrm(s.g) === nrm(x.r)));
      const obj = {n: tit(x.n), r: x.r || '', c: x.c || '', m: x.m || 'vuelo', s: si, ag: x.ag || '', est: /^S/i.test(x.est || '') ? 1 : 0, st: x.st || '', cl: x.cl || '', ...(x.ru ? {ru: 1} : {}), ...(x.ll ? {ll: x.ll} : {}), ...(x.sa ? {sa: x.sa} : {}), ...(ev ? {ev} : {})};
      for(const v of variantes(x.n)) G.push({k: await clave(slug, v), e: await Cifra.cifrar(obj, slug + '|' + nrm(v), 2000)}); }
    G.sort((a, b) => a.k.localeCompare(b.k));
    return {info, g: G};
  }
  async function buscar(pub, slug, nombre){ const v = nrm(nombre); if(v.split(' ').length < 2) return null; const k = await clave(slug, v), x = (pub.g || []).find(z => z.k === k);
    return x ? Cifra.descifrar(x.e, slug + '|' + v) : null; }
  root.EvPub = {armar, buscar, nrm, fRango, tit, M};
})(window);
