/* The OM Codex: its catalogue. Generated from omdb/look.js: edit there. */
(function () {
  var $ = function (s) { return document.querySelector(s); }, all = function (s) { return Array.prototype.slice.call(document.querySelectorAll(s)); };
  var L = all('.cat li'), S = all('.cat section'), B = all('button[data-t]'), q = $('#q'), cnt = $('#cnt'), only = $('#only'), none = $('#none'), more = $('.more');
  var KEY = ['track', 'kind', 'tradition', 'period'], s = {}, hay, busy, t, PER = S.map(function (e) { return e.querySelector('h3').textContent; });
  function fold(v) { return v.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase(); }
  // no quotation marks or stops, but a point inside a number stays: 1.2.15
  function bare(v) { return v.replace(/(\d)\.(?=\d)/g, '$1\u0001').replace(/[\s!-\/:-@[-`{-\u00bf\u2000-\u206f\u3000-\u303f\ufe0f]+/g, ' ').replace(/\u0001/g, '.'); }
  // a short word (om, art) is looked for at the start of a word, a longer one anywhere
  function words() { return bare(fold(s.q || '')).split(' ').filter(Boolean); }
  function load() {
    if (hay || busy) return; busy = 1;
    fetch('search.json').then(function (r) { return r.json(); }).then(function (j) { for (var k in j) j[k] = bare(j[k]); hay = j; show(); }, function () { busy = 0; });
  }
  function show() {
    var w = words(), any = w.length || KEY.some(function (k) { return s[k]; }), n = 0;
    if (w.length && !hay) load();
    L.forEach(function (e) {
      var d = e.dataset, ok = any ? (!s.track || d.t === s.track) && (!s.kind || d.k === s.kind) && (!s.period || d.p === s.period) && (!s.tradition || (' ' + d.r + ' ').indexOf(' ' + s.tradition + ' ') >= 0)
        : s.all || e.classList.contains('w5');
      if (ok && w.length) { var h = hay ? hay[e.id] || '' : bare(fold(e.textContent)); h = ' ' + h; ok = w.every(function (v) { return h.indexOf(v.length < 4 && v < '{' ? ' ' + v : v) >= 0; }); }
      e.hidden = !ok; if (ok) n++;
    });
    S.forEach(function (g) { g.hidden = !g.querySelector('li:not([hidden])'); });
    B.forEach(function (b) { b.classList.toggle('on', b.dataset.t === (s.track || (s.all ? '*' : any ? '-' : ''))); });
    cnt.textContent = n + (any ? (n === 1 ? ' entry' : ' entries') : s.all ? ' entries' : ' essential entries');
    var o = []; if (s.kind) o.push('Kind: ' + s.kind.replace(/-/g, ' ')); if (s.tradition) o.push('Tradition: ' + s.tradition.replace(/-/g, ' ')); if (s.period) o.push(PER[s.period === 'u' ? 7 : +s.period]);
    only.hidden = !o.length; only.textContent = o.join(', ') + '. ';
    if (o.length) { var a = document.createElement('a'); a.href = '#all'; a.textContent = 'Show everything'; only.appendChild(a); }
    none.hidden = n > 0; more.hidden = !!(any || s.all);
  }
  function write() {
    var p = []; if (s.q) p.push('q=' + encodeURIComponent(s.q)); KEY.forEach(function (k) { if (s[k]) p.push(k + '=' + encodeURIComponent(s[k])); });
    history.replaceState(null, '', p.length ? '#' + p.join('&') : s.all ? '#all' : location.pathname + location.search);
  }
  function read(go) {
    var h = location.hash.slice(1); s = {};
    h.split('&').forEach(function (kv) { var i = kv.indexOf('='); if (i > 0) s[kv.slice(0, i)] = decodeURIComponent(kv.slice(i + 1).replace(/\+/g, ' ')); });
    var row = L.filter(function (e) { return e.id === h; })[0];
    if (h === 'all' || h === 'context' || h === 'yin-yang' || row && !row.classList.contains('w5')) s.all = 1;
    q.value = s.q || ''; show();
    var to = h.indexOf('=') > 0 || h === 'all' ? $('#catalogue') : h === 'context' || h === 'yin-yang' ? $('#' + h) : row;
    if (go && to) to.scrollIntoView();
  }
  q.addEventListener('focus', load);
  q.addEventListener('input', function () { clearTimeout(t); t = setTimeout(function () { s.q = q.value.trim(); show(); write(); }, 80); });
  B.forEach(function (b) { b.addEventListener('click', function () { var v = b.dataset.t, k = s.q; s = {}; if (k) s.q = k; if (v === '*') s.all = 1; else if (v) s.track = v; show(); write(); if (b === more) $('#catalogue').scrollIntoView(); }); });
  window.addEventListener('hashchange', function () { read(true); });
  read(true);
  if (location.hash.length > 1 && document.fonts) document.fonts.ready.then(function () { var h = location.hash, e = h.indexOf('=') > 0 || h === '#all' ? $('#catalogue') : document.getElementById(h.slice(1)); if (e) e.scrollIntoView(); });
})();
