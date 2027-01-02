'use strict';
// The Architecture of OM: the contents, the voice, and the figures. Every red dot is a sound.
const $ = (s, r = document) => r.querySelector(s), $$ = (s, r = document) => [...r.querySelectorAll(s)];
const calm = matchMedia('(prefers-reduced-motion: reduce)').matches;
const clamp = (x, a = 0, b = 1) => Math.max(a, Math.min(b, x)), mix = (a, b, t) => a + (b - a) * t, ss = (x, a, b) => (x = clamp((x - a) / (b - a)), x * x * (3 - 2 * x));
const NS = 'http://www.w3.org/2000/svg';
function el(p, n, a = {}, t) {
  const e = document.createElementNS(NS, n);
  for (const k in a) e.setAttribute(k, a[k]);
  if (t != null) e.textContent = t;
  p.append(e);
  return e;
}

// ---- the bend: semitones from home at place u among the eight sections (1 to 8). It starts on home and falls at once, in the first
// 6% of the A, fastest at the start; then level, up through home, over and home again, a monotone cubic through each section's own
// bend; then the same line turned half around, so the last A falls back onto home
const BEND = [-1.4, 0, .4, 0, 0, -.4, 0, 1.4], RISE = BEND.slice(1).map((v, i) => v - BEND[i]);
const TAN = BEND.map((_, i) => i && i < 7 && RISE[i - 1] * RISE[i] > 0 ? 2 * RISE[i - 1] * RISE[i] / (RISE[i - 1] + RISE[i]) : 0);
const FALL = OM.fall ?? .06;
const bend = u => {
  if (u < .5 + FALL) return BEND[0] * (1 - (1 - clamp((u - .5) / FALL)) ** 2);
  if (u > 8.5 - FALL) return BEND[7] * (1 - clamp((u - 8.5 + FALL) / FALL) ** 2);
  const x = clamp(u - 1, 0, 7), i = Math.min(6, Math.floor(x)), t = x - i;
  return mix(BEND[i], BEND[i + 1], t * t * (3 - 2 * t)) + TAN[i] * t * (1 - t) ** 2 - TAN[i + 1] * t * t * (1 - t);
};
// places from a to b to draw it by, close together in the two falls
const along = (a, b, n) => Array.from({ length: n + 1 }, (_, i) => mix(a, b, i / n)).concat(...Array.from({ length: 17 }, (_, i) => [.5 + FALL * i / 16, 8.5 - FALL * i / 16]).map(p => p.filter(u => u > a && u < b))).sort((p, q) => p - q);
const line = (X, Y, a, b, n = 120) => along(a, b, n).map((u, i) => `${i ? 'L' : 'M'}${X(u).toFixed(2)} ${Y(bend(u)).toFixed(2)}`).join('');
const SEC = 'AUMNNMUA', VOX = 3,  // the first three sections are heard
  KIND = [['Adapt', 'smad'], ['Mind', 'grat'], ['Body', 'nndl'], ['Soul', 'meta']];
// each note's style on the way out, and the OM to open with, its kind and its four notes: the model's own (om_presets.js, oms.js)
const STY = OUT.map(s => ({ tlk: 'talk', ydl: 'yodel', rap: 'rap', sng: 'sing' })[s.voices[0]]), DEF = omRead(OMD)[0], ONE = KIND.findIndex(q => q[1] === DEF.t), BASE = DEF.c;
// the eight notes' signs, the model's own: + is a note as it is, − the same note turned over
const SIGN = OM.steps.map(s => s.label[0] === '-' ? '−' : '+'), PLUS = SIGN.map(c => c === '+');
const PATH = ['straight home', 'up the scale', 'up the key', 'up both'];
const COL = ['#2f6787', '#55784f', '#c08a2a', '#7a4a78'], INK = '#2a2622', RED = '#c0321c', LINE = '#ddd4c6';

// note k's letter in the middle of its place, its sign at its left
function mark(p, k, x, y, st = '') {
  const g = el(p, 'g'), t = el(g, 'text', { x, y, 'text-anchor': 'middle', style: st }, SEC[k]);
  el(g, 'text', { x: x - t.getComputedTextLength() / 2 - parseFloat(getComputedStyle(t).fontSize) * .07, y, 'text-anchor': 'end', style: st }, SIGN[k]);
  return g;
}

// an OM's notes in the order they sound: on the way out each level's note, big to small; on the way back, small to big.
// kind and plan are every level's, or lists, a level each
function notes(kind, plan, depth) {
  const r = [];
  for (let n = 1; n <= 8; n++) {
    const back = n > 4, i = back ? 8 - n : n - 1, ks = [...Array(depth).keys()];
    if (back) ks.reverse();
    const all = 2 - 2 ** (1 - depth);
    let at = 0;
    for (const k of ks) {
      const w = 2 ** -k / all, c = (plan[k]?.length ? plan[k] : plan)[i];
      r.push({ n, k, u: n - .5 + at, w, st: i, way: back ? (c >> 1) ^ 1 : c >> 1, vib: back ? !(c & 1) : !!(c & 1), kind: kind[k] ?? kind });
      at += w;
    }
  }
  return r;
}

// ---- the voice: the project's own synthesized vowels, bent along the curve
const snd = { ctx: null, bufs: {}, now: null };
function ac() {
  if (snd.ctx) return snd.ctx;
  // Use the media volume on phones, just as in the player.
  try { if (navigator.audioSession) navigator.audioSession.type = 'playback'; } catch { /* unsupported */ }
  const c = snd.ctx = new (window.AudioContext || window.webkitAudioContext)(), comp = c.createDynamicsCompressor(), room = c.createConvolver();
  const dry = c.createGain(), wet = c.createGain(), end = c.createGain(), n = Math.ceil(c.sampleRate * 3.4), ir = c.createBuffer(2, n, c.sampleRate);
  for (let h = 0; h < 2; h++) {
    const d = ir.getChannelData(h);
    let lp = 0;
    for (let i = 0; i < n; i++) { const t = i / n; lp += (.62 - .56 * t) * (Math.random() * 2 - 1 - lp); d[i] = lp * Math.exp(-6.4 * t) * Math.min(1, i / 900); }
  }
  room.buffer = ir; dry.gain.value = .8; wet.gain.value = .55; end.gain.value = 2.1; comp.threshold.value = -16; comp.ratio.value = 3;
  snd.in = c.createGain();
  snd.in.connect(dry); snd.in.connect(room); room.connect(wet); dry.connect(comp); wet.connect(comp); comp.connect(end); end.connect(c.destination);
  return c;
}
const load = id => snd.bufs[id] ||= Promise.all([...'AUM'].map(v => fetch(`../om_voice/${id}_${v}.wav`).then(r => {
  if (!r.ok) throw Error('Voice unavailable');
  return r.arrayBuffer();
}).then(b => ac().decodeAudioData(b)))).then(([A, U, M]) => ({ A, U, M })).catch(e => { delete snd.bufs[id]; throw e; });
function hush() {
  const t = snd.now;
  if (!t) return;
  snd.now = null;
  const at = snd.ctx.currentTime;
  t.out.gain.cancelScheduledValues(at); t.out.gain.setValueAtTime(t.out.gain.value, at); t.out.gain.linearRampToValueAtTime(0, at + .18);
  setTimeout(() => t.src.forEach(s => { try { s.stop(); } catch (e) {} }), 260);
  t.done?.();
}
function start(T, on, done) {  // a token for what is sounding: its clock, its frame, its end
  hush();
  const c = ac(), out = c.createGain();
  c.resume(); out.connect(snd.in);
  return snd.now = { c, out, src: [], T, on, done, t0: 0 };
}
function roll(t) {
  const f = () => {
    if (snd.now !== t) return;
    const x = t.c.currentTime - t.t0;
    if (x > t.T) { snd.now = null; t.on(t.T); t.done?.(true); return; }
    if (x >= 0) t.on(x);
    requestAnimationFrame(f);
  };
  f();
}
function strand(t, buf, a, b, rate, gain, off = a) {  // one looping vowel from a to b seconds, its rate and gain by functions of time, picked up at off in its loop
  const R = 160, n = Math.max(3, Math.ceil((b - a) * R)), r = new Float32Array(n), g = new Float32Array(n), s = t.c.createBufferSource(), v = t.c.createGain();
  for (let i = 0; i < n; i++) { const x = a + i / (n - 1) * (b - a); r[i] = rate(x); g[i] = gain(x); }
  s.buffer = buf; s.loop = true; s.connect(v); v.connect(t.out);
  v.gain.value = 0;
  s.playbackRate.setValueCurveAtTime(r, t.t0 + a, b - a); v.gain.setValueCurveAtTime(g, t.t0 + a, b - a);
  s.start(t.t0 + a, off % buf.duration); s.stop(t.t0 + b + .02);
  t.src.push(s);
}
function breath(t, a, d, lv = .026) {  // a breath in, through the nose
  const c = t.c, n = Math.ceil(c.sampleRate * d), b = c.createBuffer(1, n, c.sampleRate), x = b.getChannelData(0), s = c.createBufferSource(), f = c.createBiquadFilter(), g = c.createGain();
  for (let i = 0; i < n; i++) x[i] = (Math.random() * 2 - 1) * Math.sin(Math.PI * (i / n) ** .7) ** 1.6;
  s.buffer = b; f.type = 'bandpass'; f.frequency.value = 1500; f.Q.value = .8; g.gain.value = lv;
  s.connect(f); f.connect(g); g.connect(t.out); s.start(t.t0 + a); t.src.push(s);
}
const shake = (x, at, l) => ss(x, at, at + .14) * ss(at + l - x, 0, .08) * Math.sin(2 * Math.PI * 5.6 * x);  // a vibrato at x seconds, in a note l long from at
async function sing({ kind = 0, plan = [0, 1, 0, 1], depth = 1, T = 8.6, on = () => {}, done }) {
  const t = start(T, x => on(.5 + x / T * 8, x), done), ns = notes(kind, plan, depth), D = T / 8, use = [...new Set(ns.map(n => n.kind))];
  const bs = new Map(await Promise.all(use.map(async k => [k, await load(KIND[k][1])])));
  if (snd.now !== t) return;
  t.t0 = t.c.currentTime + .1;
  const sung = ns.filter(n => n.n <= VOX), runs = [], at = n => (n.u - .5) * D;
  for (const n of sung) {
    const r = runs.at(-1), v = SEC[n.n - 1];
    if (r && r.v === v && r.kind === n.kind) r.ns.push(n); else runs.push({ v, kind: n.kind, ns: [n] });
  }
  const DB = { A: 0, U: -1.5, M: -4 }, end = VOX * D + .5;
  const cur = x => { let q = sung[0]; for (const n of sung) { if (at(n) > x) break; q = n; } return q; };
  const wob = x => { const q = cur(x); return q.vib ? shake(x, at(q), q.w * D) : 0; };
  const rate = x => {
    const q = cur(x), s = Math.max(0, x - at(q)), z = STY[q.st] === 'yodel' ? 110 * Math.exp(-s / .045) * ss(s, 0, .012) : STY[q.st] === 'talk' ? -26 * clamp(s / (q.w * D)) : 0;
    return 2 ** ((100 * bend(.5 + x / T * 8) + 46 * wob(x) + z) / 1200);
  };
  const P = new Float64Array(Math.ceil(end * 500) + 2);  // where the voice is in its loop, so each vowel takes over pulse on pulse
  for (let i = 1; i < P.length; i++) P[i] = P[i - 1] + rate((i - .5) / 500) / 500;
  const pos = x => { const q = Math.max(0, x) * 500, h = Math.min(P.length - 2, Math.floor(q)); return mix(P[h], P[h + 1], q - h); };
  const len = r => r.ns.reduce((x, n) => x + n.w * D, 0), join = (p, q) => Math.min(depth === 1 ? .8 : .09, len(p) * .8, len(q) * .8);
  runs.forEach((r, i) => {
    const a0 = at(r.ns[0]), l = r.ns.at(-1), b0 = at(l) + l.w * D, p = runs[i - 1], n = runs[i + 1], xa = p ? join(p, r) : 0, xb = n ? join(r, n) : 0;
    const a = a0 - xa / 2, b = n ? b0 + xb / 2 : b0 + .3, fi = OM.types[KIND[r.kind][1]][1] === 'fls' ? -4 : 0, bl = (o, z) => o.kind === r.kind ? z : Math.sin(Math.PI / 2 * z);
    strand(t, bs.get(r.kind)[r.v], a, b, rate, x => {
      const q = cur(x), s = Math.max(0, x - at(q));
      let g = 10 ** ((DB[r.v] + fi - 6 + 1.2 * wob(x) + (STY[q.st] === 'rap' ? 3.2 * Math.exp(-s / .08) * ss(s, 0, .015) : 0) - (STY[q.st] === 'talk' ? 2 * clamp(s / (q.w * D)) : 0)) / 20);
      g *= p ? bl(p, ss(x, a, a + xa)) : ss(x, 0, .015);  // at once, so that the moment on home is heard
      return g * (n ? bl(n, ss(b - x, 0, xb)) : ss(b - x, 0, .42));
    }, pos(a));
  });
  breath(t, 4 * D, 4 * D);  // the way back's, one breath
  roll(t);
}
const climb = omClimb;
async function walk(w, on, done) {
  const st = climb(w), ts = [], T = st.reduce((x, s) => (ts.push(x), x + s[1]), 0), t = start(T + .3, x => on(x, ts, st), done), [p, o] = await Promise.all([load('grat'), load('meta')]);  // the modal voices, plain and operatic
  if (snd.now !== t) return;
  t.t0 = t.c.currentTime + .08;
  const up = 5, h = st.findIndex(s => !s[2]), cut = h > 0 ? ts[h] : 0;
  const pitch = x => { let i = ts.findLastIndex(v => v <= x); i = Math.max(0, i); const s = st[i], q = st[i - 1] ?? s, g = s[2] ? .05 : .016; return mix(q[0], s[0], clamp((x - ts[i]) / g)) + up; };
  const kick = x => { const i = Math.max(0, ts.findLastIndex(v => v <= x)), s = st[i], d = x - ts[i]; return s[2] ? .72 + .5 * Math.exp(-d / .09) : s[1] < .2 ? .74 + .3 * Math.exp(-d / .03) : 1; };
  if (cut) strand(t, o.A, 0, cut + .05, x => 2 ** (pitch(x) / 12), x => .62 * kick(x) * ss(x, 0, .05) * ss(cut + .05 - x, 0, .06));
  strand(t, p.A, cut, T + .28, x => 2 ** (pitch(x) / 12), x => .5 * kick(x) * ss(x - cut, 0, .05) * ss(T + .28 - x, 0, .5));
  roll(t);
}
const press = (b, go, on) => b.addEventListener('click', () => { if (b.classList.contains('go')) return hush(); on(() => b.classList.remove('go')); b.classList.add('go'); });

const dot = (p, x, y, label) => { const b = document.createElement('button'); b.className = 'dot'; b.style.left = x; b.style.top = y; b.setAttribute('aria-label', label); p.append(b); return b; };

// ---- contents: the parts, with the one you're in opened
(function () {
  const t = $('#toc'), as = [];
  let top, box;
  $$('main h2, main h3').forEach(h => {
    h.id ||= h.textContent.toLowerCase().replace(/[^a-z]+/g, '-').replace(/^-|-$/g, '');
    const a = document.createElement('a');
    a.href = '#' + h.id; a.textContent = h.id === 'code' ? 'In pseudocode' : h.textContent;
    if (h.tagName === 'H3') box.append(a); else { box = document.createElement('div'); t.append(a, box); top = a; }
    as.push([h, a, top]);
  });
  const go = () => {
    const c = as.findLast(q => q[0].getBoundingClientRect().top < innerHeight * .34);
    as.forEach(([, a, p]) => { a.classList.toggle('on', !!c && (a === c[1] || a === c[2])); if (a === p) a.classList.toggle('open', !!c && a === c[2]); });
  };
  addEventListener('scroll', go, { passive: true }); addEventListener('resize', go); go();
})();

// a link to a place in the essay: the first jump is measured in the stand-in font, so once the page's own is in, go there again, unless the reader has moved
if (location.hash.length > 1 && performance.getEntriesByType('navigation')[0]?.type === 'navigate') {
  const html = document.documentElement, e = document.getElementById(location.hash.slice(1));
  let own = !e;
  const go = () => { if (!own) e.scrollIntoView(); };
  html.style.scrollBehavior = 'auto'; go();
  for (const k of ['wheel', 'touchstart', 'keydown', 'pointerdown']) addEventListener(k, () => own = true, { once: true, passive: true });
  document.fonts.addEventListener('loadingdone', go);
  const end = () => document.fonts.ready.then(() => { go(); setTimeout(() => { go(); own = true; html.style.scrollBehavior = ''; }, 700); });
  if (document.readyState === 'complete') end(); else addEventListener('load', end);
}

// ---- Dawn. The sun and its reflection share the original eight-section bend.
(function () {
  const hero = $('#dawn'), cv = $('canvas', hero), arc = $('.od-arc', hero);
  const hear = $('.od-hear', hero), home = $('#hear', hero), shape = $('.od-show', hero);
  const label = $('.od-label', hero), info = $('[aria-live]', hero), controls = $('.od-control', hero);
  const H = .4, X = u => mix(.055, .965, (u - .5) / 8);
  // at rest the line is the bend alone; the voice leaves it rippled, by its vibrato, made small enough to draw
  const T = 11, SUNG = notes(ONE, BASE, 8).filter(n => n.n <= VOX);
  const sung = u => { const q = u < 3.5 && SUNG.findLast(n => n.u <= u), s = T / 8; return bend(u) + (q && q.vib ? .035 * clamp(W / 1100, .5, 1) * shake((u - .5) * s, (q.u - .5) * s, q.w * s) : 0); };
  const voice = (a, b) => along(a, b, Math.ceil((b - a) * 130)).map((u, i) => `${i ? 'L' : 'M'}${x(u).toFixed(2)} ${y(sung(u)).toFixed(2)}`).join('');
  let W, Q, K, guide, lead, path, sun, ls, U = null;
  let playing = false, visible = true, quiet = false, ran = false, seq = 0, place = 3;
  let seen = true, last = 0;
  // The painting: its shape, where its water begins, and how high its hills stand along the way, in thousandths of its height
  const LAKE = { wide: 1.46789, water: 0.58372, hills: '13141617181919181819171717181919202122232324262830323234404144505152525354566060595960616160606162636060606263676870727373727273'.match(/../g).map(v => v / 1000) };
  const hill = u => { const x = clamp(u) * (LAKE.hills.length - 1), i = Math.min(LAKE.hills.length - 2, Math.floor(x)); return mix(LAKE.hills[i], LAKE.hills[i + 1], x - i); };
  const lake = new Image();
  let V = [0, 1, .55];  // what of it shows: its left edge, its share across, its share up and down
  const gl = cv.getContext('webgl', { antialias: false, alpha: false });
  if (gl) {
    const sh = (t, s) => { const o = gl.createShader(t); gl.shaderSource(o, s); gl.compileShader(o); return o; };
    const P = gl.createProgram();
    gl.attachShader(P, sh(gl.VERTEX_SHADER, 'attribute vec2 p;void main(){gl_Position=vec4(p,0.,1.);}'));
    gl.attachShader(P, sh(gl.FRAGMENT_SHADER, `precision highp float;uniform vec2 R;uniform float T,A,L,X,H,K;uniform vec3 V;uniform sampler2D S,G;
float h1(vec2 p){p=fract(p*vec2(123.34,456.21));p+=dot(p,p+45.32);return fract(p.x*p.y);}
float ns(vec2 p){vec2 i=floor(p),f=fract(p);f=f*f*(3.-2.*f);return mix(mix(h1(i),h1(i+vec2(1,0)),f.x),mix(h1(i+vec2(0,1)),h1(i+vec2(1,1)),f.x),f.y);}
vec3 lit(vec3 a,vec3 b){return 1.-(1.-a)*(1.-clamp(b,0.,1.));}
void main(){
 vec2 p=gl_FragCoord.xy/R;
 float as=R.x/R.y,y=p.y-H,z=clamp(-y/H,0.,1.);
 float day=smoothstep(-1.45,.5,A),rise=smoothstep(-.93,.22,A),high=A*K,dx=(p.x-X)*as;
 vec2 q=vec2(V.x+p.x*V.y,WATER+y*V.z);
 float w=ns(vec2(p.x*as*24./(.35+z*2.),z*84.)+vec2(T*.21,-T*.56))-.5;
 // The water moves a little; the boat keeps still.
 if(y<0.){vec2 e=abs(q-vec2(.336,WATER-.062))/vec2(.1,.055);q+=vec2(.0026,.0012)*w*smoothstep(0.,.1,z)*smoothstep(.8,1.25,max(e.x,e.y));}
 vec3 c=texture2D(S,q).rgb;
 float l=dot(c,vec3(.3,.59,.11)),night=smoothstep(.37,.47,q.x);
 // The dawn side waits in the dark and brightens as the sun climbs.
 c*=mix(mix(vec3(.34,.40,.58),vec3(.95,.91,.90),day),mix(vec3(.74,.78,.88),vec3(1.),day),night);
 // Coral by day; past the turn, pale as a moon.
 float late=smoothstep(.46,.93,X);
 vec3 warm=mix(vec3(1.,.42,.26),vec3(1.,.86,.66),late),sun=mix(vec3(1.,.30,.21),vec3(1.,.92,.78),late);
 float hill=texture2D(G,vec2(q.x,.5)).r*.1/V.z;
 if(y>=0.){
  float r=length(vec2(dx,y-max(high,-.012))*vec2(.8,1.1)),paint=.62+.75*l;  // the brushwork catches the light
  c=lit(c,warm*paint*(exp(-r*6.5)*mix(.04,.36,rise)+exp(-r*19.)*mix(.02,.42,rise)));
  float sky=smoothstep(hill,hill+1.6/R.y,y);
  c*=1.+.4*night*sky*smoothstep(.42,.75,l)*sin(T*1.7+h1(floor(gl_FragCoord.xy/7.))*40.);
  float rr=length(vec2(dx,y-high))+(ns(gl_FragCoord.xy*.13)-.5)*.0018;
  c=mix(c,sun,(1.-smoothstep(.0215-1.3/R.y,.0215+1.3/R.y,rr))*sky);
  c=lit(c,sun*.5*exp(-max(rr-.0215,0.)*46.)*sky*rise);
 }else{
  float dash=smoothstep(-.06,.24,ns(vec2(p.x*as*13.,z*62.-T*.3))-.5+w*.35);
  c=lit(c,warm*exp(-abs(dx)/(.011+.075*z))*exp(-z*2.3)*rise*(.25+.75*dash)*.8);
  float rm=length(vec2(dx+w*.02,-y-high)*vec2(1.,.55));
  c=lit(c,sun*(1.-smoothstep(.016,.027,rm))*dash*smoothstep(-.4,.6,(high-hill)/.0215)*.85);
 }
 // Night comes down over the title, and the near water darkens under the words.
 c*=mix(vec3(1.),vec3(.20,.24,.40),smoothstep(.10,.46,y))*mix(vec3(1.),vec3(.10,.13,.24),smoothstep(.22,.92,z));
 c*=1.+.05*L;
 gl_FragColor=vec4(c+(h1(gl_FragCoord.xy)-.5)/80.,1.);
}`.replaceAll('WATER', (1 - LAKE.water).toFixed(5))));
    gl.linkProgram(P);
    if (gl.getProgramParameter(P, gl.LINK_STATUS)) {
      gl.useProgram(P); gl.bindBuffer(gl.ARRAY_BUFFER, gl.createBuffer());
      gl.bufferData(gl.ARRAY_BUFFER, new Float32Array([-1, -1, 3, -1, -1, 3]), gl.STATIC_DRAW); gl.enableVertexAttribArray(0); gl.vertexAttribPointer(0, 2, gl.FLOAT, false, 0, 0);
      U = n => gl.getUniformLocation(P, n);
      U = Object.fromEntries([...'RTALXHKVSG'].map(n => [n, U(n)]));
      const tex = (unit, f) => { gl.activeTexture(unit); gl.bindTexture(gl.TEXTURE_2D, gl.createTexture()); f(); for (const [k, v] of [['WRAP_S', 'CLAMP_TO_EDGE'], ['WRAP_T', 'CLAMP_TO_EDGE'], ['MIN_FILTER', 'LINEAR'], ['MAG_FILTER', 'LINEAR']]) gl.texParameteri(gl.TEXTURE_2D, gl['TEXTURE_' + k], gl[v]); };
      tex(gl.TEXTURE1, () => gl.texImage2D(gl.TEXTURE_2D, 0, gl.LUMINANCE, LAKE.hills.length, 1, 0, gl.LUMINANCE, gl.UNSIGNED_BYTE, new Uint8Array(LAKE.hills.map(v => Math.round(v * 2550)))));
      gl.uniform1i(U.S, 0); gl.uniform1i(U.G, 1);
      lake.onload = () => { tex(gl.TEXTURE0, () => { gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, true); gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGB, gl.RGB, gl.UNSIGNED_BYTE, lake); }); hero.classList.add('od-lit'); frame(calm ? 0 : performance.now()); };
    }
  }
  // The same moving sun and guide stay usable on devices without WebGL.
  let canvas, g, scale;
  if (!U) {
    canvas = document.createElement('canvas');
    canvas.setAttribute('aria-hidden', 'true');
    cv.replaceWith(canvas);
    g = canvas.getContext('2d');
  }
  const scene=document.createElement('canvas'),sky=scene.getContext('2d');
  function landscape() {
    scene.width = canvas.width; scene.height = canvas.height; sky.setTransform(scale, 0, 0, scale, 0, 0);
    if (!lake.naturalWidth) { lake.onload ||= () => { landscape(); hero.classList.add('od-lit'); frame(calm ? 0 : performance.now()); }; return; }
    const w = lake.naturalWidth, h = lake.naturalHeight;
    sky.drawImage(lake, V[0] * w, (LAKE.water - (1 - H) * V[2]) * h, V[1] * w, V[2] * h, 0, 0, W, Q);
    const dusk = sky.createLinearGradient(0, 0, 0, Q);
    for (const [t, c] of [[0, '#0b1230d0'], [.2, '#0b1230b0'], [.5, '#0b123000'], [.68, '#0b123000'], [.95, '#070b1ae0']]) dusk.addColorStop(t, c);
    sky.fillStyle = dusk; sky.fillRect(0, 0, W, Q);
  }
  function dawn2D(x, y, t) {
    const level = Q*(1-H);
    g.setTransform(scale,0,0,scale,0,0);
    g.drawImage(scene,0,0,W,Q);
    const glow = g.createRadialGradient(x,y,0,x,y,Q*.34);
    glow.addColorStop(0,'#ff9a7acc');glow.addColorStop(.22,'#ff8a6660');glow.addColorStop(1,'#ff8a6600');
    g.fillStyle=glow;g.fillRect(0,0,W,Q);
    g.save();g.beginPath();g.rect(0,0,W,level);g.clip();
    g.beginPath();g.arc(x,y,Q*.0215,0,2*Math.PI);g.fillStyle='#ff5a42';g.fill();g.restore();
    const a=clamp((level+Q*.05-y)/(.08*Q));
    g.fillStyle='#ffb08e';
    for(let i=0;i<210;i++){
      const v=i/210, z=level+v*v*Q*.26;
      g.globalAlpha=a*(1-v)*.72;
      g.fillRect(x+Math.sin(i*143+t*.001)*(7+v*24)-6,z,5+10*Math.sin(i*8+t*.002),.8);
    }
    g.globalAlpha=1;
  }
  const x = u => W * X(u), y = b => Q * (1 - H - b * K);
  function size() {
    W = hero.clientWidth; Q = hero.clientHeight;
    if (!W || !Q) return;
    scale = Math.min(devicePixelRatio || 1, 2, Math.sqrt(1850000 / (W * Q)));
    const across = Math.min(.9, .97 * W / Q / LAKE.wide);
    V = [clamp(.33 - across / 2, 0, 1 - across), across, across * LAKE.wide * Q / W];
    if (!lake.src) lake.src = 'img/lake.webp';
    const out = U ? cv : canvas;
    out.width = Math.round(W * scale); out.height = Math.round(Q * scale);
    if (!U) landscape();
    const hy = Q * (1 - H), baseline = controls.offsetTop - Math.max(14, Q * .035);
    // Fit the complete curve between the invitation and the controls, even on a narrow screen.
    K = Math.min(.13, (baseline - hy - 26) / (Q * 1.4));
    arc.replaceChildren(); arc.setAttribute('viewBox', `0 0 ${W} ${Q}`);
    el(arc, 'line', { x1: 0, x2: W, y1: hy, y2: hy, stroke: '#ffe2b0', 'stroke-opacity': .58 });
    guide = el(arc, 'g', { class: 'od-guide' });
    lead = el(guide, 'path', { fill: 'none', stroke: '#fff1d9', 'stroke-opacity': .95, 'stroke-width': 1.55 });
    el(guide, 'path', { d: line(x, y, 3.55, 8.5), fill: 'none', stroke: '#fff3d9', 'stroke-opacity': .93, 'stroke-width': 1.85, 'stroke-dasharray': '.4 5.1', 'stroke-linecap': 'round' });
    // Eight points of rest on the same curve as the player.
    for (let j = 1; j <= 8; j++) {
      const a = x(j), b = y(bend(j)), r = W > 720 ? 2.85 : 2.05;
      el(guide, 'path', { d: 'M' + (a-r) + ' ' + b + 'a' + r + ' ' + r + ' 0 1 0 ' + (2*r) + ' 0a' + r + ' ' + r + ' 0 1 0 ' + (-2*r) + ' 0', fill: j <= 3 ? '#fff4ce' : '#5a4349', stroke: j <= 3 ? '#bd8850' : '#ffefd3', 'stroke-width': .94 });
    }
    path = el(guide, 'path', { fill: 'none', stroke: '#fff2d0', 'stroke-width': 2.25, 'stroke-linecap': 'round' });
    // The turn begins as the N ends, and the breath in carries it the rest of the way.
    ls = [0, 1, 2, 3].map(i => mark(guide, i, x(i + 1), baseline)).concat(el(guide, 'text', { x: x(4.62), y: baseline }, 'turn inside out, breathe in'));
    const from = x(4.62) + ls[4].getComputedTextLength() + 12, to = x(8.5) - 1, ay = baseline - (W > 720 ? 6.5 : 5);
    if (to - from > 24) el(guide, 'path', { class: 'od-breath', d: `M${from} ${ay}H${to}m-6 -4l6 4l-6 4`, fill: 'none', stroke: '#fff0d2', 'stroke-opacity': .5, 'stroke-width': 1, 'stroke-linecap': 'round', 'stroke-linejoin': 'round' });
    el(guide, 'text', { x: home.offsetLeft + 19, y: hy - 10 }, 'home');
    sun = el(arc, 'circle', { class:'od-bead', r: 4.3, fill: '#fff6e0' });
    render();
  }
  function frame(ms) {
    const u = place, b = playing ? sung(u) : bend(u);
    if (U) {
      gl.viewport(0, 0, cv.width, cv.height);
      gl.uniform2f(U.R, cv.width, cv.height);
      gl.uniform1f(U.T, ms / 1000 % 4000);
      gl.uniform1f(U.A, b);
      gl.uniform1f(U.L, playing && u < 3.5 ? 1 : 0);
      gl.uniform1f(U.X, X(u));
      gl.uniform1f(U.H, H); gl.uniform1f(U.K, K); gl.uniform3f(U.V, ...V);
      gl.drawArrays(gl.TRIANGLES, 0, 3);
    } else dawn2D(x(u), y(b), ms);
    sun.setAttribute('cx', x(u)); sun.setAttribute('cy', y(b));
    sun.setAttribute('opacity', b * K < hill(V[0] + X(u) * V[1]) / V[2] ? .98 : 0);  // a bead on the line while the hills hide the sun
    if (visible) {
      const from = playing ? clamp(u, .5, 3.5) : .5;
      lead.setAttribute('d', from < 3.5 ? line(x, y, from, 3.5) : ''); path.setAttribute('d', from > .5 ? voice(.5, from) : '');
      ls.forEach((e, i) => {
        const active = playing && Math.min(5, Math.floor(u + .5)) === i + 1;
        e.classList.toggle('od-step',active);
        e.setAttribute('fill-opacity', active ? 1 : playing ? .57 : i >= VOX ? .75 : .92);
      });
    }
  }
  function render() {
    guide.style.display = visible ? '' : 'none';
    shape.setAttribute('aria-pressed',String(visible));
    shape.textContent = visible ? 'Hide the shape' : 'Show the shape';
    label.textContent = playing ? (quiet ? 'Stop · silence' : 'Stop') : ran ? 'Listen again' : 'Hear one OM';
    home.setAttribute('aria-label', playing ? 'Stop this OM' : 'Hear an OM');
    hear.classList.toggle('od-playing',playing);
    home.classList.toggle('od-playing',playing);
    frame(calm ? 0 : performance.now());
  }
  size();
  new ResizeObserver(size).observe(hero);
  document.fonts.ready.then(size);
  new IntersectionObserver(e => seen = e[0].isIntersecting).observe(hero);
  if (!calm) (function loop(ms) {
    if (seen && ms - last > 30) { last = ms; frame(ms); }
    requestAnimationFrame(loop);
  })(0);
  shape.onclick = () => { visible = !visible; render(); };
  function finish(complete) {
    playing = quiet = false; place = 3; ran = ran || !!complete;
    info.textContent = complete ? 'OM complete.' : 'Stopped.';
    render();
  }
  function stop() { seq++; hush(); finish(false); }
  home.onclick = hear.onclick = async () => {
    if (playing) { stop(); return; }
    const turn = ++seq;
    playing = true; info.textContent = 'The voice begins.'; render();
    try {
      await ac().resume();
      if (turn !== seq) return;
      await sing({ kind:ONE, plan:BASE, depth:8, T, on:u => {
        if (turn !== seq) return;
        place = clamp(u,.5,8.5);
        if (u >= 3.5 && !quiet) {
          quiet = true; render(); info.textContent = 'The voice has ended. The sun continues in silence.';
        }
        if (calm) frame(0);
      }, done:complete => { if (seq === turn) finish(complete); } });
    } catch (e) {
      if (seq !== turn) return;
      stop(); label.textContent = 'Retry audio'; info.textContent = 'Unable to play. Check the connection and try again.';
    }
  };
  document.addEventListener('visibilitychange', () => { if (document.hidden && playing) stop(); });
})();

// ---- the red points in the paintings: the four voices, each with all eight levels
$$('.paint .dot[data-k]').forEach(b => press(b, 0, off => sing({ kind: +b.dataset.k, plan: BASE, depth: 8, T: 11, done: off })));
// The sun over the jetty goes through one whole OM without a sound: it drops under the water, comes up, over and down, climbs, and drops onto the water's edge, which is home; then it rises to where it was painted.
(function () {
  const f = $('#mist'), s = $('.sun', f), g = $('.glint', f), im = $('img', f), y0 = +f.dataset.y, g0 = +f.dataset.g, w = +f.dataset.w, k = (w - y0) / 1.4, T = 11000;
  let run = 0;
  const set = (b, out = 1) => {
    const up = ss(b, -.16, .12) * out;
    s.style.top = `${(w - b * k) * 100}%`; g.style.top = `${(g0 - w + w + (b - 1.4) * k) * 100}%`;
    s.style.opacity = up; g.style.opacity = up; im.style.filter = `brightness(${mix(.8, 1, ss(b, -1.2, .5)).toFixed(3)}) saturate(${mix(.75, 1, ss(b, -1.2, .5)).toFixed(3)})`;
  };
  s.onclick = () => {
    if (run) { run = 0; set(1.4); s.setAttribute('aria-label', 'Follow a silent OM'); return; }
    hush(); const me = run = performance.now(); s.setAttribute('aria-label', 'Stop the silent OM');
    (function step(t) {
      if (run !== me) return;
      const x = t - me;
      if (x < 900) set(1.4 - .5 * ss(x, 0, 900), 1 - ss(x, 0, 800)); else if (x < 900 + T) set(bend(.5 + (x - 900) / T * 8)); else if (x < 3700 + T) set(1.4 * ss(x, 1300 + T, 3700 + T)); else { run = 0; set(1.4); s.setAttribute('aria-label', 'Follow a silent OM'); return; }
      requestAnimationFrame(step);
    })(me);
  };
})();

// ---- at the end, the first OM again: up to the lake, and the sun
$('[data-again]').onclick = () => $('#again').click();
$('#again').onclick = () => {
  const go = $('#hear');
  ac().resume();
  scrollTo({ top: 0, behavior: calm ? 'auto' : 'smooth' });
  if (!go.classList.contains('od-playing')) setTimeout(() => go.click(), calm ? 60 : 1100);
};

// ---- four kinds
$$('.kinds .dot').forEach(b => press(b, 0, off => sing({ kind: +b.dataset.k, plan: [0, 1, 0, 1], T: 7.6, done: off })));

// ---- four paths home, on one set of lines, lightest to heaviest. The ink is the key, the floor under the voice: it comes up with a climb of the key, and stays down there under the scale
(function () {
  const f = $('#ways .st'), s = $('svg', f), hy = 24, oc = 70, y = v => hy - v * oc / 12, name = ['straight there', 'up the scale', 'up the key', 'up both'];
  // ink wash: the grain of the paper, and an edge that isn't quite straight
  const df = el(s, 'defs'), ft = el(df, 'filter', { id: 'wash', x: '-10%', y: '-10%', width: '120%', height: '120%' }), under = el(s, 'g', { filter: 'url(#wash)' });
  el(ft, 'feTurbulence', { type: 'fractalNoise', baseFrequency: '.05 .09', numOctaves: 4, seed: 11, result: 'n' });
  el(ft, 'feDisplacementMap', { in: 'SourceGraphic', in2: 'n', scale: 6, xChannelSelector: 'R', yChannelSelector: 'G', result: 'd' });
  el(ft, 'feColorMatrix', { in: 'n', values: '0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 1.9 0 0 0 -.06', result: 'g' });
  el(ft, 'feComposite', { in: 'd', in2: 'g', operator: 'in' });
  const fade = (id, a, q) => { const l = el(df, 'linearGradient', { id, gradientUnits: 'userSpaceOnUse', ...a }); q.forEach(([o, c, v]) => el(l, 'stop', { offset: o, 'stop-color': c, 'stop-opacity': v })); };
  [0, -12, -24].forEach((v, i) => {
    el(s, 'line', { x1: 0, x2: 570, y1: y(v), y2: y(v), stroke: v ? LINE : RED, 'stroke-width': v ? 1 : 1.3 });
    const l = document.createElement('span'); l.className = v ? 'ln' : 'ln h'; l.textContent = ['home', 'the C below', 'two Cs below'][i]; l.style.top = `${y(v) / 176 * 100}%`; f.append(l);
  });
  // a floor that doesn't rise: a line, and the wash under it, fading at both ends
  const flat = (w, x0, x1, v, deep, join, soft = .13) => {
    fade('f' + w, { x1: 0, y1: y(v), x2: 0, y2: y(v) + deep }, [[0, INK, .9], [.2, INK, .74], [.5, INK, .32], [.78, INK, .08], [1, INK, 0]]);
    fade('e' + w, { x1: x0, y1: 0, x2: x1, y2: 0 }, [[0, '#fff', 0], [soft, '#fff', 1], [.84, '#fff', 1], [1, '#fff', 0]]);
    el(el(df, 'mask', { id: 'h' + w, maskUnits: 'userSpaceOnUse', x: x0 - 4, y: 0, width: x1 - x0 + 8, height: 260 }), 'rect', { x: x0 - 4, y: 0, width: x1 - x0 + 8, height: 260, fill: `url(#e${w})` });
    el(under, 'path', { d: `M${x0} ${y(v)}H${x1}V${y(v) + deep}H${x0}Z`, fill: `url(#f${w})`, mask: `url(#h${w})` });
    if (v) el(s, 'path', { d: `M${x0 + (join ? 0 : 8)} ${y(v)}H${x1 - 8}`, fill: 'none', stroke: INK, 'stroke-width': 1.5, 'stroke-linecap': 'round' });
  };
  [0, 2, 1, 3].forEach((w, place) => {
    const nm = name[w], st = climb(w), n = st.length, hv = st.filter(q => q[2]).length, a = place * 142.5 + 6, b = place * 142.5 + 114, x = i => n === 1 ? b : mix(a, b, i / (n - 1));
    if (!w) flat(w, b - 70, b + 22, 0, 32, 0, .42);
    if (w === 1) flat(w, a - 14, b + 18, -12, 34);
    if (w === 3) flat(w, x(hv) + 1, b + 20, -12, 30, 1, .45);
    if (hv) {  // a climb of the key is ground to climb
      const e = i => i < hv ? mix(x(i), x(i + 1), .5) : x(i) + (w === 3 ? 4 : 0), gx = x(hv) - x(0), gy = y(st[0][0]) - y(st[hv][0]), g = Math.hypot(gx, gy), mx = x(0) + gx / 2, my = y(st[0][0]) - gy / 2, dp = w === 3 ? 27 : 46;
      let d = '';
      for (let i = 0; i <= hv; i++) d += `V${y(st[i][0]).toFixed(1)}H${e(i).toFixed(1)}`;
      fade('w' + w, { x1: mx - gy / g * 8, y1: my - gx / g * 8, x2: mx + gy / g * dp, y2: my + gx / g * dp }, [[0, INK, .95], [.24, INK, .84], [.5, INK, .4], [.78, INK, .1], [1, INK, 0]]);
      const end = x(hv) + (w === 3 ? 34 : 14); fade('v' + w, { x1: x(0) - 16, y1: 0, x2: end, y2: 0 }, [[0, '#fff', 0], [.13, '#fff', 1], [w === 3 ? .62 : .87, '#fff', 1], [1, '#fff', 0]]);
      el(el(df, 'mask', { id: 'm' + w, maskUnits: 'userSpaceOnUse', x: x(0) - 20, y: 0, width: 160, height: 260 }), 'rect', { x: x(0) - 20, y: 0, width: 160, height: 260, fill: `url(#v${w})` });
      fade('l' + w, { x1: 0, y1: 160, x2: 0, y2: 182 }, [[0, '#fff', 1], [1, '#fff', 0]]);
      el(el(df, 'mask', { id: 'n' + w, maskUnits: 'userSpaceOnUse', x: x(0) - 20, y: 0, width: 160, height: 260 }), 'rect', { x: x(0) - 20, y: 0, width: 160, height: 260, fill: `url(#l${w})` });
      el(el(under, 'g', { mask: `url(#n${w})` }), 'path', { d: `M${x(0) - 16} ${y(st[0][0])}${d}H${end}V${y(st[0][0]) + 70}H${x(0) - 16}Z`, fill: `url(#w${w})`, mask: `url(#m${w})` });
      el(s, 'path', { d: `M${x(0) - 5} ${y(st[0][0])}${d}`, fill: 'none', stroke: INK, 'stroke-width': 1.5, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' });
    }
    if (n - 1 > hv) {
      let d = `M${x(hv)} ${y(st[hv][0])}`;
      for (let i = hv + 1; i < n; i++) { d += `Q${mix(x(i - 1), x(i), .5)} ${y(st[i][0]) - 9} ${x(i)} ${y(st[i][0])}`; el(s, 'circle', { cx: x(i - 1), cy: y(st[i - 1][0]), r: 1.9, fill: INK }); }
      el(s, 'path', { d, fill: 'none', stroke: INK, 'stroke-width': 1.1, 'stroke-linecap': 'round' });
    }
    const p = el(s, 'circle', { r: 6.5, fill: '#e59a35', stroke: '#fff6e2', 'stroke-width': 1.5, opacity: 0 });
    press(dot(f, `${b / 5.7}%`, `${hy / 1.76}%`, `Hear the path home: ${nm}`), 0, off => walk(w, (t, ts) => {
      const i = Math.max(0, ts.findLastIndex(v => v <= t)), q = clamp((t - ts[i]) / Math.min(.09, st[i][1])), j = Math.max(0, i - 1);
      p.setAttribute('opacity', i === n - 1 && q === 1 ? 0 : 1); p.setAttribute('cx', mix(x(j), x(i), i ? q : 1)); p.setAttribute('cy', mix(y(st[j][0]), y(st[i][0]), i ? q : 1));
    }, () => { off(); p.setAttribute('opacity', 0); }));
  });
})();

// ---- the bend, counted by its shape and by ear
(function () {
  const f = $('#bend .st'), s = $('svg', f), q = dot(f, '0', '0', 'Hear the bend'), SOFT = '#685b4c';
  let X, Y, p, was = 0;
  function draw() {
    const W = f.clientWidth, big = W > 620;
    if (!W || W === was) return;
    was = W;
    const hy = big ? 118 : 74, amp = big ? 68 : 42, m = big ? 34 : 14, H = big ? 346 : 240, ly = big ? 256 : 166, r = big ? 6.5 : 4.4, fs = big ? 23 : 17, sm = big ? 17 : 13.5;
    X = u => m + (u - .5) / 8 * (W - 2 * m); Y = v => hy - v * amp;
    s.setAttribute('viewBox', `0 0 ${W} ${H}`); s.style.height = H + 'px'; s.replaceChildren();
    el(s, 'line', { x1: 0, x2: W, y1: hy, y2: hy, stroke: RED, 'stroke-width': 1.3 });
    el(s, 'text', { x: big ? 30 : 22, y: hy - (big ? 11 : 7), 'font-style': 'italic', style: `fill:#a92a17;font-size:${fs}px` }, 'home');
    el(s, 'line', { x1: X(4.5), x2: X(4.5), y1: big ? 14 : 10, y2: H - (big ? 6 : 4), stroke: '#cdbfaa', 'stroke-width': 1, 'stroke-dasharray': '2 5' });
    el(s, 'text', { x: X(4.5) - (big ? 11 : 7), y: big ? 26 : 19, 'text-anchor': 'end', 'font-style': 'italic', style: `fill:${SOFT};font-size:${sm}px` }, 'the turn');
    const br = el(s, 'text', { x: X(4.5) + (big ? 11 : 7), y: big ? 26 : 19, 'font-style': 'italic', style: `fill:${SOFT};font-size:${sm}px` }, 'breathe in'), bx = X(4.5) + (big ? 11 : 7) + br.getComputedTextLength() + 9, by = big ? 21 : 15;
    el(s, 'path', { d: `M${bx} ${by}h${big ? 46 : 22}m-5 -3.5l5 3.5l-5 3.5`, fill: 'none', stroke: SOFT, 'stroke-width': 1, 'stroke-linecap': 'round', 'stroke-linejoin': 'round' });
    el(s, 'path', { d: line(X, Y, .5, 3.5), fill: 'none', stroke: INK, 'stroke-width': big ? 2.4 : 1.9, 'stroke-linecap': 'round' });
    el(s, 'path', { d: line(X, Y, 3.58, 8.5), fill: 'none', stroke: INK, 'stroke-width': big ? 2.1 : 1.7, 'stroke-linecap': 'round', 'stroke-dasharray': big ? '.1 7' : '.1 5' });
    SIGN.forEach((_, i) => {
      el(s, 'circle', { cx: X(i + 1), cy: Y(bend(i + 1)), r, fill: i >= VOX ? '#faf7f2' : INK, stroke: INK, 'stroke-width': big ? 1.9 : 1.5 });
      mark(s, i, X(i + 1), ly, `font-size:${fs}px;fill:${i >= VOX ? '#9c8f7e' : INK}`);
    });
    const span = (a, b, y, t, ink) => {  // from note a to note b
      const x = X(a) - (big ? 14 : 8), z = X(b) + (big ? 14 : 8), d = big ? 5 : 4;
      el(s, 'path', { d: `M${x} ${y - d}V${y}H${z}V${y - d}`, fill: 'none', stroke: ink, 'stroke-width': 1 });
      el(s, 'text', { x: (x + z) / 2, y: y + (big ? 20 : 15), 'text-anchor': 'middle', 'font-style': 'italic', style: `font-size:${sm}px;fill:${ink}` }, t);
    };
    const y1 = ly + (big ? 17 : 13), y2 = y1 + (big ? 42 : 32);
    span(1, 4, y1, 'four out', SOFT); span(5, 8, y1, 'four back', SOFT);
    span(1, 3, y2, 'three you hear', '#a92a17'); span(4, 8, y2, 'five you don’t', SOFT);
    p = el(s, 'circle', { r: big ? 10 : 7.5, fill: '#e59a35', stroke: '#fff6e2', 'stroke-width': 1.5, opacity: 0 });
    q.style.left = (big ? 12 : 9) + 'px'; q.style.top = hy + 'px';
  }
  draw(); new ResizeObserver(draw).observe(f);
  press(q, 0, off => sing({ kind: ONE, plan: [0, 0, 1, 0], T: 9.5, on: u => { p.setAttribute('opacity', 1); p.setAttribute('cx', X(u)); p.setAttribute('cy', Y(bend(u))); }, done: () => { off(); p.setAttribute('opacity', 0); } }));
})();

// ---- the yin-yang order: one OM along the line through both dots
(function () {
  const f = $('#yinyang .st'), s = $('svg', f), q = dot(f, '0', '0', 'Hear one OM go through the yin-yang'), W8 = '#fffdf7', by = ['sing', 'rap', 'yodel', 'talk'];
  let X, p, ls, was = 0;
  function draw() {
    const W = f.clientWidth, big = W > 480;
    if (!W || W === was) return;
    was = W;
    const R = big ? 172 : Math.min(152, W / 2 - 23), c = W / 2, m = 3, H = 2 * (R + m), y = R + m, st = R / 4, fs = st * .44, sm = Math.max(10.4, st * .29), it = 'font-style:italic;';
    X = u => c - R + (u - .5) * st;
    s.setAttribute('viewBox', `0 0 ${W} ${H}`); s.style.height = H + 'px'; s.replaceChildren();
    // ink, a little uneven, as from a brush
    const fl = el(s, 'filter', { id: 'ink', x: '-2%', y: '-2%', width: '104%', height: '104%', 'color-interpolation-filters': 'sRGB' });
    el(fl, 'feTurbulence', { type: 'fractalNoise', baseFrequency: '.012 .05', numOctaves: 5, seed: 5, result: 'n' });
    el(fl, 'feColorMatrix', { in: 'n', values: '0 0 0 0 1  0 0 0 0 .98  0 0 0 0 .94  .36 0 0 0 -.135', result: 'g' });
    el(fl, 'feComposite', { in: 'g', in2: 'SourceGraphic', operator: 'in', result: 'l' });
    const mg = el(fl, 'feMerge'); el(mg, 'feMergeNode', { in: 'SourceGraphic' }); el(mg, 'feMergeNode', { in: 'l' });
    const ink = { fill: INK, filter: 'url(#ink)' };
    // white below and around the left dot, black above and around the right one; the line between them goes over and then under, as the bend does
    el(s, 'circle', { cx: c, cy: y, r: R, fill: W8 });
    el(s, 'path', { d: `M${c - R} ${y}A${R} ${R} 0 0 1 ${c + R} ${y}A${R / 2} ${R / 2} 0 0 1 ${c} ${y}A${R / 2} ${R / 2} 0 0 0 ${c - R} ${y}Z`, ...ink });
    el(s, 'circle', { cx: c - R / 2, cy: y, r: st, ...ink }); el(s, 'circle', { cx: c + R / 2, cy: y, r: st, fill: W8 });
    el(s, 'circle', { cx: c, cy: y, r: R, fill: 'none', stroke: INK, 'stroke-width': 1.5 });
    const on = k => PLUS[k] ? INK : W8;
    el(s, 'path', { d: `M0 ${y}H${c - R}M${c + R} ${y}H${W}`, stroke: INK, 'stroke-width': 1.3 });
    for (let k = 0; k < 8; k++) el(s, 'path', { d: `M${c - R + k * st} ${y}h${st}`, stroke: on(k), 'stroke-width': 1.3 });
    ls = [...SEC].map((ch, k) => {
      const x = X(k + 1), in_ = [0, 1, -1, 0, 0, 1, -1, 0][k] * st * .045, g = el(s, 'g');  // a dot's two stand a little closer, clear of its rim
      el(g, 'circle', { cx: x, cy: y, r: st * .085, fill: k < VOX ? on(k) : PLUS[k] ? W8 : INK, stroke: on(k), 'stroke-width': 1.5 });
      el(g, 'text', { x: x + in_, y: y - st * .26, 'text-anchor': 'middle', style: `font-size:${fs}px;fill:${on(k)}` }, SIGN[k] + '\u200a' + ch);
      el(g, 'text', { x: x + in_, y: y + st * .46, 'text-anchor': 'middle', style: `${it}font-size:${sm}px;fill:${on(k)}` }, by[Math.min(k, 7 - k)]);
      return g;
    });
    el(s, 'text', { x: c - R * .12, y: y + R * .68, 'text-anchor': 'middle', style: `${it}font-size:${fs}px;fill:${INK}` }, 'breath out');
    el(s, 'text', { x: c + R * .12, y: y - R * .62, 'text-anchor': 'middle', style: `${it}font-size:${fs}px;fill:${W8}` }, 'breath in');
    p = el(s, 'circle', { r: big ? 8.5 : 7, fill: '#e59a35', stroke: '#fff6e2', 'stroke-width': 1.5, opacity: 0, cy: y });
    q.style.left = '9px'; q.style.top = y + 'px';
  }
  draw(); new ResizeObserver(draw).observe(f); document.fonts.ready.then(() => { was = 0; draw(); });
  press(q, 0, off => sing({ kind: ONE, plan: BASE, T: 9.5, on: u => { p.setAttribute('opacity', 1); p.setAttribute('cx', X(u)); ls.forEach((g, k) => g.style.opacity = Math.floor(u - .5) === k ? 1 : .45); }, done: () => { off(); p.setAttribute('opacity', 0); ls.forEach(g => g.style.opacity = 1); } }));
})();

// ---- the square: the four paths home at its corners, home in the middle, and one OM down its sides. Every note stands across home from itself, turned over
(function () {
  const f = $('#square .st'), s = $('svg', f), q = dot(f, '0', '0', 'Hear one OM come home from the corners of the square'), W8 = '#fffdf7', SOFT = '#685b4c';
  const by = ['sing', 'rap', 'yodel', 'talk'], coin = [.94, 1.113, 1, 1.273];  // a dime, a nickel, a penny, a quarter
  let at, p, ls, was = 0;
  function draw() {
    const W = f.clientWidth, big = W > 480;
    if (!W || W === was) return;
    was = W;
    const r = big ? 24.5 : 20, h = big ? 124 : Math.min(104, W / 2 - 44), top = big ? 48 : 41, gap = big ? 3 : 2, fs = big ? 19 : 15.8, sm = big ? 12.4 : 10.4, lb = big ? 17 : 14.6, lt = big ? 15 : 12.8, it = 'font-style:italic;';
    const R = k => r * coin[Math.min(k, 7 - k)], c = W / 2, a = top + R(0), u = a + R(0) + R(1) + gap, n = top + R(3), m = n + R(3) + R(2) + gap, side = top + 2.16 * r + gap / 2, y = side + h, H = 2 * y;
    at = [[-h, a - y], [-h, u - y], [-h, y - m], [-h, y - n], [h, n - y], [h, m - y], [h, y - u], [h, y - a]].map(([x, z]) => [c + x, y + z]);
    s.setAttribute('viewBox', `0 0 ${W} ${H}`); s.style.height = H + 'px'; s.replaceChildren();
    const text = (x, y, t, size, fill, anchor = 'middle', g = s) => el(g, 'text', { x, y, 'text-anchor': anchor, style: `${it}font-size:${size}px;fill:${fill}` }, t);
    el(s, 'rect', { x: c - h, y: side, width: 2 * h, height: 2 * h, fill: 'none', stroke: '#cdbfaa', 'stroke-width': 1.2 });
    for (let k = 0; k < 4; k++) el(s, 'path', { d: `M${at[k]}L${at[7 - k]}`, stroke: INK, 'stroke-width': 1.1, opacity: .62 });
    [['straight', -h, top - 9], ['up the key', h, top - 9], ['up the scale', h, H - top + 9 + lb * .68], ['up both', -h, H - top + 9 + lb * .68]].forEach(([t, x, y]) => text(c + x, y, t, lb, '#a92a17'));
    text(c - h, top - 9 - lb * 1.02, 'lightest', lt, SOFT); text(c - h, H - top + 9 + lb * 1.66, 'heaviest', lt, SOFT);
    text(c - h + (big ? 13 : 9), y + sm * .36, 'the way out', lt, SOFT, 'start'); text(c + h - (big ? 13 : 9), y + sm * .36, 'the way back', lt, SOFT, 'end');
    at.forEach(([x, z], k) => el(s, 'circle', { cx: x, cy: z, r: R(k), fill: '#faf7f2' }));  // so that no line shows through a coin that's dimmed
    ls = [...SEC].map((ch, k) => {
      const [x, z] = at[k], g = el(s, 'g'), ink = PLUS[k] ? INK : W8;
      if (!PLUS[k]) {  // it has crossed: an arrowhead where its line comes in
        const d = Math.hypot(c - x, y - z), [ux, uy] = [(c - x) / d, (y - z) / d], e = R(k) + 3.5, l = big ? 7.5 : 6, w = l * .62, X = x + ux * e, Y = z + uy * e;
        el(g, 'path', { d: `M${X + ux * l - uy * w} ${Y + uy * l + ux * w}L${X} ${Y}L${X + ux * l + uy * w} ${Y + uy * l - ux * w}`, fill: 'none', stroke: '#a92a17', 'stroke-width': 1.5, 'stroke-linecap': 'round', 'stroke-linejoin': 'round' });
      }
      el(g, 'circle', { cx: x, cy: z, r: R(k), fill: PLUS[k] ? W8 : INK, stroke: INK, 'stroke-width': 1.4 });
      el(g, 'text', { x, y: z + fs * .1, 'text-anchor': 'middle', style: `font-size:${fs}px;fill:${ink}` }, SIGN[k] + '\u200a' + ch);
      text(x, z + fs * .1 + sm * 1.05, by[Math.min(k, 7 - k)], sm, ink, 'middle', g);
      return g;
    });
    text(c, y - (big ? 25 : 21), 'home', lt, '#a92a17');
    p = el(s, 'circle', { r: big ? 8.5 : 7, fill: '#e59a35', stroke: '#fff6e2', 'stroke-width': 1.5, opacity: 0 });
    q.style.left = c + 'px'; q.style.top = y + 'px'; at.home = [c, y]; at.R = R;
  }
  draw(); new ResizeObserver(draw).observe(f); document.fonts.ready.then(() => { was = 0; draw(); });
  press(q, 0, off => sing({ kind: ONE, plan: BASE, T: 9.5, on: u => {
    const k = clamp(Math.floor(u - .5), 0, 7), t = clamp((u - .5 - k) * 1.25), e = t * t * (3 - 2 * t), [x, z] = at[k], [c, y] = at.home;
    p.setAttribute('opacity', 1); p.setAttribute('cx', mix(x, c, e)); p.setAttribute('cy', mix(z, y, e)); ls.forEach((g, i) => g.style.opacity = i === k ? 1 : .4);
  }, done: () => { off(); p.setAttribute('opacity', 0); ls.forEach(g => g.style.opacity = 1); } }));
})();

// ---- the cloth of 4,096
// a tile for one style's choice: the corner it turns on is its path home, the corners of the square, clockwise from the top left straight, key, scale, both; solid is straight, waves are vibrato
function tile(g, x, y, s, c, ink) {
  const w = [0, 2, 1, 3][c >> 1], vx = x + (w === 1 || w === 2 ? s : 0), vy = y + (w > 1 ? s : 0), a = [0, Math.PI / 2, Math.PI, -Math.PI / 2][w];
  if (c & 1) for (const r of [.96, .66, .36]) { g.beginPath(); g.arc(vx, vy, s * r - s * .07, a, a + Math.PI / 2); g.lineWidth = s * .13; g.strokeStyle = ink; g.stroke(); }
  else { g.beginPath(); g.moveTo(vx, vy); g.arc(vx, vy, s * .97, a, a + Math.PI / 2); g.closePath(); g.fillStyle = ink; g.fill(); }
}
const quad = (g, x, y, s, p, ink) => p.forEach((c, i) => tile(g, x + (i & 1) * s / 2, y + (i >> 1) * s / 2, s / 2, c, ink));
(function () {
  const f = $('#cloth'), [wv, mk] = $$('canvas', f), cap = $('figcaption', f), un = n => [n >> 9 & 7, n >> 6 & 7, n >> 3 & 7, n & 7];
  let C = 128, R = 32, px = 9, over = null, on = null;
  const cell = p => C === 128 ? [p[2] * 16 + (p[1] & 1) * 8 + p[3], p[0] * 4 + (p[1] >> 1)] : [p[2] * 8 + p[3], p[0] * 8 + p[1]];
  const hit = e => {
    const r = wv.getBoundingClientRect(), x = clamp(Math.floor((e.clientX - r.left) / r.width * C), 0, C - 1), y = clamp(Math.floor((e.clientY - r.top) / r.height * R), 0, R - 1);
    return C === 128 ? [y >> 2, (y & 3) << 1 | x >> 3 & 1, x >> 4, x & 7] : [y >> 3, y & 7, x >> 3, x & 7];
  };
  function draw() {
    const w = wv.clientWidth, g = wv.getContext('2d');
    [C, R] = w > 700 ? [128, 32] : [64, 64];
    px = Math.max(8, Math.round(w * Math.min(2.5, devicePixelRatio || 1) / C));
    wv.width = mk.width = px * C; wv.height = mk.height = px * R;
    g.fillStyle = '#f6ead6'; g.fillRect(0, 0, wv.width, wv.height);
    for (let n = 0; n < 4096; n++) { const p = un(n), [x, y] = cell(p); quad(g, x * px, y * px, px, p, '#a92a17'); }
    mark();
  }
  function mark() {
    const g = mk.getContext('2d');
    g.clearRect(0, 0, mk.width, mk.height);
    const put = (p, c, z) => { const [x, y] = cell(p), s = px * z, a = clamp((x + .5) * px - s / 2, 0, mk.width - s), b = clamp((y + .5) * px - s / 2, 0, mk.height - s); g.save(); g.shadowColor = 'rgba(30,20,10,.5)'; g.shadowBlur = px; g.fillStyle = '#fbf4e4'; g.fillRect(a, b, s, s); g.restore(); quad(g, a, b, s, p, c); g.strokeStyle = c; g.lineWidth = Math.max(1.5, px * .1); g.strokeRect(a, b, s, s); };
    if (on) put(on, '#e08a1e', 5);
    if (over) put(over, '#2a241d', 5);
  }
  mk.addEventListener('pointermove', e => { if (e.pointerType === 'mouse') { over = hit(e); mark(); } });
  mk.addEventListener('pointerleave', () => { over = null; mark(); });
  mk.addEventListener('click', e => {
    on = hit(e); over = null; mark();
    cap.textContent = `OM ${(on.reduce((a, c) => a * 8 + c, 0) + 1).toLocaleString('en-US')} of 4,096: ${STY.map((s, i) => `${s} it ${PATH[on[i] >> 1]}${on[i] & 1 ? ' with vibrato' : ''}`).join(', ')}. Then come back the opposite way. `;
    cap.append(Object.assign(document.createElement('a'), { href: `../player.html#${DEF.t}.${on.join('')}`, textContent: 'Open it in the player.' }));
    sing({ kind: ONE, plan: on, T: 8.2, done: () => { on = null; mark(); } });
  });
  let made = 0, rz;
  new IntersectionObserver(([e], o) => { if (e.isIntersecting) { made = 1; o.disconnect(); draw(); } }, { rootMargin: '900px' }).observe(wv);
  addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(() => made && draw(), 160); });
})();

// ---- OMs inside OMs: beads on a breath out and a breath in
$$('#strings canvas').forEach(cv => {
  const d = +cv.dataset.d, plan = [0, 3, 5, 6], b = cv.nextElementSibling, ns = notes(ONE, plan, d);
  function draw(u = 0) {
    const r = Math.min(2.5, devicePixelRatio || 1), W = cv.clientWidth, H = cv.clientHeight, g = cv.getContext('2d'), hy = H * .5, x0 = 22, sw = (W - x0 - 8) / 8, X = v => x0 + (v - .5) * sw, Y = v => hy - v * H * .24, R = Math.min(sw * .32, H * .155);
    if (cv.width !== Math.round(W * r)) { cv.width = Math.round(W * r); cv.height = Math.round(H * r); }
    b.style.left = '9px'; b.style.top = `${hy}px`;
    g.setTransform(r, 0, 0, r, 0, 0); g.clearRect(0, 0, W, H);
    g.strokeStyle = RED; g.lineWidth = 1.2; g.beginPath(); g.moveTo(0, hy); g.lineTo(W, hy); g.stroke();
    g.strokeStyle = '#6b5a45'; g.lineWidth = 1.1; g.beginPath();
    for (const v of along(.5, 8.5, 268)) g.lineTo(X(v), Y(bend(v)));
    g.stroke();
    for (const n of ns) {
      const m = n.u + n.w / 2, x = X(m), y = Y(bend(m)), q = Math.min(R * 1.8 ** -n.k, n.w * sw * .49), c = '#a93620';
      if (u >= n.u && u < n.u + n.w) { const z = q * 2 + 9, h = g.createRadialGradient(x, y, 0, x, y, z); h.addColorStop(0, 'rgba(240,150,40,.95)'); h.addColorStop(1, 'rgba(240,150,40,0)'); g.fillStyle = h; g.beginPath(); g.arc(x, y, z, 0, 7); g.fill(); }
      g.beginPath(); g.arc(x, y, q, 0, 7);
      if (n.n > VOX) { g.fillStyle = '#faf7f2'; g.fill(); g.strokeStyle = c; g.lineWidth = Math.max(1, q * .16); g.stroke(); }
      else { const h = g.createRadialGradient(x - q * .36, y - q * .42, q * .06, x, y, q * 1.05); h.addColorStop(0, '#fff4dc'); h.addColorStop(.28, c); h.addColorStop(1, '#1a120b'); g.fillStyle = h; g.fill(); }
    }
  }
  press(b, 0, off => sing({ kind: ONE, plan, depth: d, T: 8 + 2.4 * (d - 1), on: draw, done: () => { off(); draw(); } }));
  draw(); addEventListener('resize', () => draw());
});

// ---- one OM with seven more inside it, all of one kind (its place is still #mixed: a code in the book points there)
press(dot($('#mixed .st'), '50%', '50%', 'Hear an OM with seven more inside it'), 0, off => { const lv = omRead($('#mixed .st a').hash.slice(1)); sing({ kind: lv.map(l => KIND.findIndex(q => q[1] === l.t)), plan: lv.map(l => l.c), depth: lv.length, T: 16, done: off }); });

// ---- what stays: the breath over time, and under it what you build. That grows from the first moment to the turn; then it holds, or it's gone
(function () {
  const s = $('#stay svg'), X = t => 3 + t * 34.4, t1 = 2.9, t2 = 4.6, t3 = 5.7, UP = .27;  // the turn at t1, the breath in to t2, ordinary breath from t3
  for (const [top, ok] of [[8, 1], [118, 0]]) {
    const y = v => top + 78 - v * 66, built = t => t < t1 ? UP * ss(t, -.5, t1 + .25) ** 1.15 / ss(t1, -.5, t1 + .25) ** 1.15 : ok ? UP : UP * Math.exp(-(((t - t1) / 1.15) ** 1.5));
    const air = t => t < .7 ? ss(t, 0, .7) : t < t1 ? 1 - ss(t, .7, 2.5) : t < t2 ? ss(t, t1, t2) : t < t3 ? mix(1, built(t), ss(t, t2 + .2, t3)) : built(t) + .16 * (1 - Math.cos((t - t3) / 1.02 * 2 * Math.PI));
    const pl = (a, b, f, n = 160) => Array.from({ length: n + 1 }, (_, i) => { const t = mix(a, b, i / n); return `${i ? 'L' : 'M'}${X(t).toFixed(1)} ${y(f(t)).toFixed(1)}`; }).join('');
    el(s, 'path', { d: `${pl(0, 10, built, 240)}L${X(10)} ${y(0)}L${X(0)} ${y(0)}Z`, fill: '#e59a35', 'fill-opacity': .62 });
    el(s, 'line', { x1: 0, x2: 350, y1: y(0), y2: y(0), stroke: '#cdc2b1', 'stroke-width': 1 });
    el(s, 'line', { x1: X(t1), x2: X(t1), y1: y(.86), y2: y(0), stroke: '#8f8171', 'stroke-width': 1, 'stroke-dasharray': '1.5 3.5' });
    el(s, 'text', { x: X(t1), y: y(.92), class: 'c', 'text-anchor': 'middle' }, 'the turn');
    el(s, 'path', { d: pl(0, 10, air, 260), fill: 'none', stroke: INK, 'stroke-width': 1.7, 'stroke-linejoin': 'round' });
    el(s, 'text', { x: X(5.75), y: top + 13 }, ok ? 'It worked' : 'It didn’t');
    el(s, 'text', { x: X(5.75), y: top + 30, class: 'c' }, ok ? 'breathing over what stays' : 'nothing left to ride on');
  }
})();

// ---- the eight slots: whole silent OMs held at once, each a sheet of one kind. Slot 1 is higher and to the right, slot 8 lower and to the left, as they're felt.
// They fill from 1 to 8 as the air (the red dot) goes down. A press undoes one, on a slight breath out, and after a small breath in another OM is built there
(function () {
  const f = $('#held'), cv = $('canvas', f), g = cv.getContext('2d'), HOLD = OMS.slice(0, 8).map(o => o.om.replace('.', '').slice(0, 8)), NEXT = ['smad1357', 'smad2046', 'meta2064', 'nndl3461', 'grat0246', 'meta4620', 'nndl0633', 'grat6402'], TURN = [3, 5, 1, 6, 2, 7, 4, 0];
  const W = 350, H = 432, Q = 154, S = Q - 9, R = Q * Math.SQRT1_2, TILT = .5, X = k => W - 32 - R - 14 * k, Y = k => 66 + 42 * k, MARGIN = '#8b8177', SHEET = {}, font = getComputedStyle(f).fontFamily;
  const slot = Array.from({ length: 8 }, () => ({ w: null, u: 1, out: 0, busy: false })), air = { k: -.35, up: 0 }, jobs = new Set(); let raf = 0, over = -1, nth = 0, tick = 0;
  // one OM, all eight of its levels the same, printed on its own sheet, a shade a letter as in the player; u, how much of it is built, from the big one in
  const print = (w, u) => {
    const { seal, DYE, mix, VOX } = omSeal, z = 3, c = Object.assign(document.createElement('canvas'), { width: Q * z, height: Q * z }), x = c.getContext('2d'), t = w.slice(0, 4), lv = Array.from({ length: 8 }, () => ({ t, c: Array.from(w.slice(4), Number) }));
    x.scale(z, z); x.fillStyle = mix(DYE.day.paper, DYE.day[t], .07); x.fillRect(0, 0, Q, Q); x.strokeStyle = mix(DYE.day.paper, DYE.day[t], .55); x.lineWidth = 1.1; x.strokeRect(.55, .55, Q - 1.1, Q - 1.1);
    seal(x, Q / 2, Q / 2, S, lv, { gap: 1.1 }, (k, d) => ({ ...VOX(k), ...u < 1 && { open: ss(u * 11, d + k * .25, d + k * .25 + 2) } })); return c;
  };
  const sheet = s => s.u < 1 ? print(s.w, s.u) : SHEET[s.w] ||= print(s.w, 1);
  function draw() {
    const r = Math.min(3, devicePixelRatio || 1), w = cv.clientWidth, m = w / W * r, d = Math.SQRT1_2, q = Q / 2; if (cv.width !== Math.round(w * r)) { cv.width = Math.round(w * r); cv.height = Math.round(H * m); }
    g.setTransform(m, 0, 0, m, 0, 0); g.clearRect(0, 0, W, H); g.font = `15px ${font}`; g.textBaseline = 'middle'; g.fillStyle = MARGIN;
    const x = k => X(k) + R + 9, at = Math.max(-.35, air.k); g.textAlign = 'right'; g.fillText('more air', W, Y(0) - 27); g.textAlign = 'left'; g.fillText('less air', x(7) - 5, Y(7) + 27);
    g.strokeStyle = '#d9cbb9'; g.lineWidth = 1; g.beginPath(); g.moveTo(x(-.35) + 12, Y(-.35)); g.lineTo(x(7.35) + 12, Y(7.35)); g.stroke();
    slot.forEach((s, k) => { g.textAlign = 'center'; g.fillStyle = k === over || Math.abs(at - k) < .3 ? RED : MARGIN; g.fillText(k + 1, x(k), Y(k)); });
    g.fillStyle = RED; g.beginPath(); g.arc(x(at) + 12, Y(at) - air.up, 4, 0, 7); g.fill();
    for (let k = 7; k >= 0; k--) {  // turned an eighth and seen from above, at an angle
      const s = slot[k]; g.setTransform(m * d, m * d * TILT, -m * d, m * d * TILT, m * X(k), m * Y(k)); g.globalAlpha = 1;
      g.fillStyle = 'rgba(246,239,228,.72)'; g.fillRect(-q, -q, Q, Q); g.strokeStyle = k === over ? '#a8927a' : '#cdbda8'; g.lineWidth = 1; g.strokeRect(-q + .5, -q + .5, Q - 1, Q - 1);
      if (!s.w) continue;
      g.globalAlpha = (1 - s.out) * Math.min(1, s.u * 5); g.setTransform(m * d, m * d * TILT, -m * d, m * d * TILT, m * X(k), m * (Y(k) - 16 * s.out)); g.save(); g.shadowColor = 'rgba(72,46,20,.3)'; g.shadowBlur = m * 9; g.shadowOffsetY = m * 7; g.fillStyle = '#fff'; g.fillRect(-q, -q, Q, Q); g.restore(); g.drawImage(sheet(s), -q, -q, Q, Q);
    }
    g.globalAlpha = 1;
  }
  const frame = now => { for (const j of jobs) { j.t0 ??= now; const u = clamp((now - j.t0) / j.ms); j.fn(u); if (u === 1) { jobs.delete(j); j.ok(); } } draw(); raf = jobs.size ? requestAnimationFrame(frame) : 0; };
  const run = (ms, fn) => new Promise(ok => { if (calm) { fn(1); draw(); return ok(); } jobs.add({ ms, fn, ok }); raf ||= requestAnimationFrame(frame); }), rest = ms => calm ? 0 : new Promise(r => setTimeout(r, ms));
  const move = (k, ms) => { const a = air.k, n = ++tick; air.up = 0; return run(ms, u => { if (n === tick) air.k = mix(a, k, ss(u, 0, 1)); }); };
  const build = (k, w, ms) => { const s = slot[k]; s.w = w; s.out = s.u = 0; return run(ms, u => { s.u = u; }); };
  const clear = k => { const s = slot[k], n = tick; return run(560, u => { s.out = ss(u, .15, 1); if (n === tick) air.up = -6 * ss(u, 0, .6); }).then(() => { s.w = null; }); };
  const back = () => { const n = tick, a = air.up; return run(260, u => { if (n === tick) air.up = a * (1 - u); }); };
  async function change(k) { const s = slot[k]; if (s.busy || !s.w) return; s.busy = true; await move(k, 420); await clear(k); await back(); await build(k, NEXT[nth++ % NEXT.length], 1100); s.busy = false; }
  async function fill() { for (let k = 0; k < 8; k++) { move(k, 300); const b = build(k, HOLD[k], 900); await rest(330); if (k === 7) await b; } await rest(1500); if (!nth) change(3); }
  const hit = e => { const b = cv.getBoundingClientRect(), x = (e.clientX - b.left) / b.width * W, y = (e.clientY - b.top) / b.height * H; return slot.findIndex((_, k) => Math.abs(x - X(k)) / R + Math.abs(y - Y(k)) / (R * TILT) <= 1); };
  $('.held', f).onclick = e => { const k = e.detail ? hit(e) : TURN[nth % 8]; if (k >= 0) change(k); };
  cv.onpointermove = e => { const k = e.pointerType === 'mouse' ? hit(e) : -1; if (k !== over) { over = k; cv.style.cursor = k < 0 ? 'default' : ''; if (!raf) draw(); } }; cv.onpointerleave = () => { over = -1; if (!raf) draw(); };
  const ready = () => { draw(); new IntersectionObserver((e, o) => { if (e[0].isIntersecting) { o.disconnect(); fill(); } }, { threshold: .55 }).observe(cv); addEventListener('resize', draw); document.fonts?.ready.then(draw); }; globalThis.omSeal ? ready() : document.addEventListener('omseal', ready, { once: true });
})();

// ---- the pseudocode
(function () {
  const c = $('#src code'), e = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
  c.innerHTML = e(c.textContent).replace(/(#.*$)|("""[\s\S]*?"""|"[^"\n]*")|\b(def|for|in|if|elif|else|return|while|not|True|False)\b|\b(NOTES|ROUTE|BASICS|KINDS|STYLES|PATHS|TONES|DEPTH|SLOTS|SOUNDS)\b/gm, (m, a, b, k, n) => a ? `<span class="cm">${a}</span>` : b ? `<span class="st">${b}</span>` : k ? `<span class="kw">${k}</span>` : `<span class="nm">${n}</span>`);
})();
addEventListener('pagehide', hush);
