/* Tema del .net: misma plataforma que el .com con paleta magenta (color de referencia #E7068C) y tipografía Poppins.
   Solo cambia colores y letra en este dominio; el .com no se toca. Para verlo en otro dominio: ?tema=net
   Los verdes de la página pasan a magenta conservando su claridad; los principales tienen un tono fijo. */
(function(){
  'use strict';
  if(!(/(^|\.)manifiestodevuelos\.net$/i.test(location.hostname) || /[?&]tema=net\b/.test(location.search))) return;
  var FIJO = {'126b30':'E7068C','136c34':'E7068C','0c4f23':'B0046A','0f5a2b':'C9057A','0b4721':'9A045D','0f5a2e':'C9057A',
    '1c6b2e':'C2057A','0b3a1e':'6E0342','0f3d22':'7A0349','16301f':'1E1E1E','55705e':'5A5A5A','3b5446':'4A4A4A','14532d':'7A0349'};
  var NO = {'25d366':1,'128c7e':1,'075e54':1,'1fa855':1,'128c4b':1}; /* verdes de WhatsApp: se quedan */
  var H = 0.905; /* tono magenta */
  var hex = function(n){ n = Math.round(Math.max(0, Math.min(255, n))).toString(16); return n.length < 2 ? '0' + n : n; };
  var conv = function(r, g, b){ /* devuelve [r,g,b] cambiado, o null si no es verde */
    var R = r / 255, G = g / 255, B = b / 255, mx = Math.max(R, G, B), mn = Math.min(R, G, B), l = (mx + mn) / 2, d = mx - mn;
    if(d < 0.02) return null; var s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn), h;
    if(mx === R) h = ((G - B) / d + (G < B ? 6 : 0)) / 6; else if(mx === G) h = ((B - R) / d + 2) / 6; else h = ((R - G) / d + 4) / 6;
    if(h < 0.22 || h > 0.5 || s < 0.10) return null;
    var q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q, f = function(t){ if(t < 0) t += 1; if(t > 1) t -= 1;
      return t < 1/6 ? p + (q - p) * 6 * t : t < 1/2 ? q : t < 2/3 ? p + (q - p) * (2/3 - t) * 6 : p; };
    return [f(H + 1/3) * 255, f(H) * 255, f(H - 1/3) * 255]; };
  var tr = function(t){
    t = t.replace(/#([0-9a-fA-F]{6})\b|#([0-9a-fA-F]{3})\b/g, function(m, a, c){
      var x = (a || c.replace(/(.)/g, '$1$1')).toLowerCase(); if(NO[x]) return m; if(FIJO[x]) return '#' + FIJO[x];
      var v = conv(parseInt(x.slice(0, 2), 16), parseInt(x.slice(2, 4), 16), parseInt(x.slice(4, 6), 16));
      return v ? '#' + hex(v[0]) + hex(v[1]) + hex(v[2]) : m; });
    t = t.replace(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(,[^)]*)?\)/g, function(m, r, g, b, a){
      var v = conv(+r, +g, +b); return v ? (a ? 'rgba(' : 'rgb(') + v.map(Math.round).join(',') + (a || '') + ')' : m; });
    return t.replace(/"Barlow Condensed"/g, '"Poppins"').replace(/"Barlow"/g, '"Poppins"'); };
  var ATR = ['style', 'fill', 'stroke', 'stop-color', 'color', 'bgcolor'];
  /* Hojas de estilo: se cambian solo los VALORES de cada regla (nunca los selectores, p. ej. #acc o #add, que parecen colores) */
  var reglas = function(L){ for(var i = 0; i < L.length; i++){ var r = L[i];
    if(r.style) for(var j = 0; j < r.style.length; j++){ var k = r.style[j], v = r.style.getPropertyValue(k), n = tr(v); if(n !== v) r.style.setProperty(k, n, r.style.getPropertyPriority(k)); }
    if(r.cssRules) reglas(r.cssRules); } };
  var hoja = function(s){ if(s.dataset.tn || !s.sheet) return; try{ reglas(s.sheet.cssRules); s.dataset.tn = '1'; }catch(e){} };
  var elem = function(el){ for(var i = 0; i < ATR.length; i++){ var v = el.getAttribute(ATR[i]); if(v){ var n = tr(v); if(n !== v) el.setAttribute(ATR[i], n); } } };
  var SEL = 'style,[style],[fill],[stroke],[stop-color],[color],[bgcolor]';
  var todo = function(r){ (r || document).querySelectorAll(SEL).forEach(function(el){ if(el.tagName === 'STYLE') hoja(el); else elem(el); }); };
  document.documentElement.classList.add('tema-net');
  var l = document.createElement('link'); l.rel = 'stylesheet'; l.href = 'https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700&display=swap'; document.head.appendChild(l);
  var mc = document.querySelector('meta[name="theme-color"]'); if(mc) mc.content = '#E7068C';
  /* ícono de la pestaña y del celular en magenta */
  document.querySelectorAll('link[rel~="icon"], link[rel="apple-touch-icon"]').forEach(function(k){ var h = k.getAttribute('href') || ''; if(!/-net\.png/.test(h)) k.setAttribute('href', h.replace(/(favicon|apple-touch-icon|icon-192|icon-512)\.png/, '$1-net.png')); });
  todo();
  document.addEventListener('DOMContentLoaded', function(){ todo(); });
  new MutationObserver(function(ms){ ms.forEach(function(m){
    if(m.type === 'attributes'){ if(m.target.nodeType === 1) elem(m.target); return; }
    m.addedNodes.forEach(function(nd){ if(nd.nodeType !== 1) return; if(nd.tagName === 'STYLE') hoja(nd); else { elem(nd); todo(nd); } }); }); })
    .observe(document.documentElement, {childList: true, subtree: true, attributes: true, attributeFilter: ['style', 'fill', 'stroke']});
})();
