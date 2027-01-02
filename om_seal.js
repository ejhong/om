// An om's seal. Each level is a square half the area of the one around it, as its notes are half as long, and so turned an eighth; its
// four corners are its notes, A U M N from the top left, clockwise. Eight levels turn all the way round, and the last leaves room for
// a dot. A corner's petal is colored by its type, in a shade for its voice when asked, the lighter the voice the lighter, and a note
// held back, never heard, drawn open and dashed; its shape is centered on its path home, the middle of its base straight, its left
// corner up the scale, its right up the key, its top up both, and stripes are vibrato
const DYE = {
  day: { paper: '#faf7f2', smad: '#a93620', nndl: '#3d7a68', grat: '#2b5079', meta: '#bd8424', lit: '#f2a93b' },
  night: { paper: '#151311', smad: '#ef7a58', nndl: '#8fcdb4', grat: '#8fb8e6', meta: '#f0c468', lit: '#fff6e4' }
};
const WAY = [[0.5, 0.5, 0.465], [1, 0, 0.93], [0, 1, 0.93], [0, 0, 0.658]];  // straight, scale, key, both: center and radius
const rgb = s => [1, 3, 5].map(i => parseInt(s.slice(i, i + 2), 16)), rgba = (s, a) => `rgba(${rgb(s)},${a})`;
const mix = (a, b, t) => { const y = rgb(b); return '#' + rgb(a).map((v, i) => Math.round(v + (y[i] - v) * t).toString(16).padStart(2, '0')).join(''); };
// A voice's shade of its type's ink, v 0 to 3 light to heavy (sng ydl rap tlk), by OKLab lightness so the steps look even
const VSHADE = { day: [0.18, 0.07, -0.05, -0.16], night: [0.1, -0.05, -0.19, -0.3] };
function voxInk(s, v, night) {
  if (v == null || v < 0) return s;
  const lin = x => (x /= 255) <= 0.04045 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4;
  const gam = x => Math.round(255 * Math.min(1, Math.max(0, x <= 0.0031308 ? 12.92 * x : 1.055 * Math.max(0, x) ** (1 / 2.4) - 0.055)));
  const [r, g, b] = rgb(s).map(lin), cb = Math.cbrt;
  const l = cb(0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * b), m = cb(0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * b), q = cb(0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * b);
  const L = 0.2104542553 * l + 0.793617785 * m - 0.0040720468 * q, L2 = Math.min(0.94, Math.max(0.16, L + VSHADE[night ? 'night' : 'day'][v]));
  const c = 1 - Math.abs(L2 - L) * (L2 <= L ? 0.5 : night ? 0.7 : 1.3), A = c * (1.9779984951 * l - 2.428592205 * m + 0.4505937099 * q), B = c * (0.0259040371 * l + 0.7827717662 * m - 0.808675766 * q);
  const x = (L2 + 0.3963377774 * A + 0.2158037573 * B) ** 3, y = (L2 - 0.1055613458 * A - 0.0638541728 * B) ** 3, z = (L2 - 0.0894841775 * A - 1.291485548 * B) ** 3;
  return '#' + [4.0767416621 * x - 3.3077115913 * y + 0.2309699292 * z, -1.2684380046 * x + 2.6097574011 * y - 0.3413193965 * z, -0.0041960863 * x - 0.7034186147 * y + 1.707614701 * z].map(u => gam(u).toString(16).padStart(2, '0')).join('');
}
// Note k's voice, light to heavy, and whether it's held back, with no breath out and never heard, from the om when it's loaded
const VOX = k => typeof OM === 'undefined' ? {} : { v: OM.voices.indexOf(OM.steps[k].voices[0]), hush: OM.steps[k].breath !== 'e' };

// One petal: c its top, a and b its base's ends, left and right as it stands; k its digit. open 0 to 1, risen from its base; lit 0 to 1;
// ph a vibrato's stripes slid outward, a turn a stripe; night in lines, with the compass's circles, arcs their ink; v its voice's shade;
// hush held back, open and dashed
function petal(g, c, a, b, k, t, { night = false, open = 1, lit = 0, ph = 0, arcs = null, gap = 1.1, v = null, hush = false } = {}) {
  const D = DYE[night ? 'night' : 'day'], ink = voxInk(D[t], v, night), l = Math.hypot(a[0] - c[0], a[1] - c[1]);
  if (l < 0.7) return;
  const e = Math.min(gap / l, 0.12), base = g.globalAlpha, was = g.getTransform(), [x, y, r] = WAY[k >> 1];
  const arc = q => { g.beginPath(); g.arc(x, y, q, 0, 7); };
  const tri = () => { g.beginPath(); g.moveTo(e, e); g.lineTo(1 - e * 2.414, e); g.lineTo(e, 1 - e * 2.414); g.closePath(); };
  g.save();
  g.transform(a[0] - c[0], a[1] - c[1], b[0] - c[0], b[1] - c[1], c[0], c[1]);  // its top at 0, its base's ends at 1
  tri();  // its ground, there before it opens
  if (!night) { const p = mix(D.paper, ink, 0.05 + 0.08 * open); g.fillStyle = lit ? mix(p, D.lit, 0.8 * lit) : p; g.fill(); }
  else if (open < 1) { g.strokeStyle = ink; g.lineWidth = 0.7 / l; g.globalAlpha = base * 0.16 * (1 - open); g.stroke(); g.globalAlpha = base; }
  if (open > 0.01) {
    const q = (1 - open) / 2, n = Math.max(3, Math.min(8, Math.round(r * l / 13)));
    g.transform(1 - q, -q, -q, 1 - q, q, q);
    g.save(); tri(); g.clip(); g.setLineDash(hush ? [3.2 / l, 2.6 / l] : []);
    if (night) {
      const c = lit ? mix(ink, D.lit, 0.7 * lit) : ink;
      g.strokeStyle = c; g.lineWidth = (1.15 + 0.7 * lit) / l;
      if (k & 1) for (let i = 1; i <= n; i++) { const q = (i - 1 + (ph % 1 || 1)) / n; arc(r * q); g.globalAlpha = base * (0.35 + 0.65 * q); g.stroke(); }
      else {  // light, held at its edge
        const f = g.createRadialGradient(x, y, 0, x, y, r);
        f.addColorStop(0, rgba(c, 0.03 + 0.2 * lit)); f.addColorStop(1, rgba(c, 0.24 + 0.4 * lit));
        arc(r); g.fillStyle = hush ? rgba(c, 0.07) : f; g.fill(); g.stroke();
      }
    } else {
      const st = r / (n - 0.25);
      g.strokeStyle = g.fillStyle = ink; g.lineWidth = st / 2;
      if (!(k & 1) && hush) {  // open: a breath of its ink, its edge dashed
        arc(r); g.fillStyle = rgba(ink, 0.12); g.fill(); g.lineWidth = 1.4 / l; g.stroke();
        g.save(); arc(r); g.clip(); tri(); g.lineWidth = 2.8 / l; g.stroke(); g.restore();
      }
      else if (!(k & 1)) { arc(r); g.fill(); }
      else for (let i = ph ? -1 : 0; i < n; i++) {
        const q = st * (i + ph % 1);
        if (q >= st / 4) { arc(Math.min(q, r - st / 4)); g.stroke(); }
        else if (q > -st / 4) { arc(q + st / 4); g.fill(); }
      }
    }
    g.restore();
    if (arcs) { arc(r); g.setTransform(was); g.strokeStyle = arcs(ink); g.lineWidth = 0.7; g.globalAlpha = base * open; g.stroke(); }
  }
  g.restore();
}

// Level d's note k: its petal's three points, in a seal S wide around x, y
function corner(x, y, S, k, d) {
  const s = S * Math.SQRT1_2 ** d, a = Math.PI * (-3 / 4 + k / 2 + d / 4), at = (r, q) => [x + r * Math.cos(q), y + r * Math.sin(q)];
  return [at(s * Math.SQRT1_2, a), at(s / 2, a - Math.PI / 4), at(s / 2, a + Math.PI / 4)];
}
// A seal of levels; opt(k, d) gives a petal's state
function seal(g, x, y, S, lv, o = {}, opt = () => ({})) {
  const ink = {}, arcs = o.night && S > 60 ? c => ink[c] ??= (() => {  // the circles, gone before its edge
    const f = g.createRadialGradient(x, y, 0, x, y, S * 0.56);
    [[0, 0.24], [0.6, 0.2], [1, 0]].forEach(([q, a]) => f.addColorStop(q, rgba(c, a)));
    return f;
  })() : null;
  lv.forEach((l, d) => {
    for (let k = 0; k < 4; k++) { const p = opt(k, d); petal(g, ...corner(x, y, S, k, d), p.k ?? l.c[k], l.t, { arcs, ...o, ...p }); }
  });
}
// A seal not made yet: its squares
function blank(g, x, y, S, n, color) {
  g.strokeStyle = color;
  for (let d = 0; d <= n; d++) {
    const r = S * Math.SQRT1_2 ** (d + 1), a = Math.PI * (1 + d) / 4;
    g.beginPath();
    for (let k = 0; k < 4; k++) g.lineTo(x + r * Math.cos(a + k * Math.PI / 2), y + r * Math.sin(a + k * Math.PI / 2));
    g.closePath(); g.stroke();
  }
}

// Everything drawn so far, as print on cloth: its ink thins with the weave
const cloth = (() => {
  let tile = null;
  const make = (w = 512) => {
    const c = Object.assign(document.createElement('canvas'), { width: w, height: w }), x = c.getContext('2d'), im = x.createImageData(w, w);
    const f = Float32Array.from({ length: w * w }, Math.random);
    for (let j = 0; j < w; j++) for (let i = 0; i < w; i++) {
      const v = (f[j * w + i] + f[j * w + (i + 1) % w] + f[(j + 1) % w * w + i]) / 3;
      im.data[(j * w + i) * 4 + 3] = 127 * Math.max(0, v - 0.42) * (0.5 + 0.25 * Math.sin(i * Math.PI / 2) + 0.25 * Math.sin(j * Math.PI / 2));
    }
    x.putImageData(im, 0, 0);
    return c;
  };
  return g => {
    g.save(); g.setTransform(1, 0, 0, 1, 0, 0); g.globalAlpha = 1; g.globalCompositeOperation = 'destination-out';
    g.fillStyle = g.createPattern(tile ??= make(), 'repeat'); g.fillRect(0, 0, g.canvas.width, g.canvas.height);
    g.restore();
  };
})();

// Loaded as a module on the essay so the ink drawings can use the player's own glyphs.
if (typeof document !== 'undefined') {
  globalThis.omSeal = { seal, DYE, mix, VOX };  // for the essay's slots
  document.dispatchEvent(new Event('omseal'));
  // Let the address define both the picture and the performance.
  for (const cv of document.querySelectorAll('canvas[data-mixed]')) {  // its words, the type once or on each level, as until 12-31
    let t;
    const lv = cv.closest('a').hash.slice(1).split('.').flatMap(w => {
      const m = w.match(/^([a-z]{4})?(?:([0-7]{4})(?:x(\d))?)?$/);
      if (!m) return [];
      t ??= m[1];
      return m[2] ? Array.from({ length: +(m[3] ?? 1) }, () => ({ t, c: Array.from(m[2], Number) })) : [];
    });
    const g = cv.getContext('2d'), w = cv.width / 2;
    g.scale(2, 2);  // two dots to a point, so its dashes are as heavy as the player's
    seal(g, w / 2, w / 2, w - 3, lv, { gap: 1.4 }, k => VOX(k));
  }
  for (const cv of document.querySelectorAll('canvas[data-petal]')) {
    const g = cv.getContext('2d'), w = cv.width, h = cv.height;
    petal(g, [w / 2, 0], [0, h], [w, h], Number(cv.dataset.petal), 'smad', { gap: 0 });
  }
}
