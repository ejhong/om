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

// ---- the bend: semitones from home at place u among the eight sections (1 to 8): level, up through home, over and home again,
// then the same line turned half around; a monotone cubic through each section's own bend
const BEND = [-1.4, 0, .4, 0, 0, -.4, 0, 1.4], RISE = BEND.slice(1).map((v, i) => v - BEND[i]);
const TAN = BEND.map((_, i) => i && i < 7 && RISE[i - 1] * RISE[i] > 0 ? 2 * RISE[i - 1] * RISE[i] / (RISE[i - 1] + RISE[i]) : 0);
const bend = u => {
  const x = clamp(u - 1, 0, 7), i = Math.min(6, Math.floor(x)), t = x - i;
  return mix(BEND[i], BEND[i + 1], t * t * (3 - 2 * t)) + TAN[i] * t * (1 - t) ** 2 - TAN[i + 1] * t * t * (1 - t);
};
const line = (X, Y, a, b, n = 120) => Array.from({ length: n + 1 }, (_, i) => { const u = mix(a, b, i / n); return `${i ? 'L' : 'M'}${X(u).toFixed(1)} ${Y(bend(u)).toFixed(2)}`; }).join('');
const SEC = 'AUMNNMUA', VOX = 3,  // the first three sections are heard
  KIND = [['Adapt', 'smad'], ['Body', 'nndl'], ['Mind', 'grat'], ['Soul', 'meta']];
const STY = ['talk', 'yodel', 'rap', 'sing'], WAY = ['straight home', 'up the scale', 'up the key', 'up both'];
const COL = ['#2f6787', '#55784f', '#c08a2a', '#7a4a78'], INK = '#2a2622', RED = '#c0321c', LINE = '#ddd4c6';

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
const load = id => snd.bufs[id] ||= Promise.all([...'AUM'].map(v => fetch(`../om_voice/${id}_${v}.wav`).then(r => r.arrayBuffer()).then(b => ac().decodeAudioData(b)))).then(([A, U, M]) => ({ A, U, M }));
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
  const wob = x => { const q = cur(x); return q.vib ? ss(x - at(q), 0, .14) * ss(at(q) + q.w * D - x, 0, .08) * Math.sin(2 * Math.PI * 5.6 * x) : 0; };
  const rate = x => {
    const q = cur(x), s = Math.max(0, x - at(q)), z = q.st === 1 ? 110 * Math.exp(-s / .045) * ss(s, 0, .012) : q.st === 0 ? -26 * clamp(s / (q.w * D)) : 0;
    return 2 ** ((100 * bend(.5 + x / T * 8) + 46 * wob(x) + z) / 1200);
  };
  const P = new Float64Array(Math.ceil(end * 500) + 2);  // where the voice is in its loop, so each vowel takes over pulse on pulse
  for (let i = 1; i < P.length; i++) P[i] = P[i - 1] + rate((i - .5) / 500) / 500;
  const pos = x => { const q = Math.max(0, x) * 500, h = Math.min(P.length - 2, Math.floor(q)); return mix(P[h], P[h + 1], q - h); };
  const len = r => r.ns.reduce((x, n) => x + n.w * D, 0), join = (p, q) => Math.min(depth === 1 ? .8 : .09, len(p) * .8, len(q) * .8);
  runs.forEach((r, i) => {
    const a0 = at(r.ns[0]), l = r.ns.at(-1), b0 = at(l) + l.w * D, p = runs[i - 1], n = runs[i + 1], xa = p ? join(p, r) : 0, xb = n ? join(r, n) : 0;
    const a = a0 - xa / 2, b = n ? b0 + xb / 2 : b0 + .3, fi = r.kind > 1 ? -4 : 0, bl = (o, z) => o.kind === r.kind ? z : Math.sin(Math.PI / 2 * z);
    strand(t, bs.get(r.kind)[r.v], a, b, rate, x => {
      const q = cur(x), s = Math.max(0, x - at(q));
      let g = 10 ** ((DB[r.v] + fi - 6 + 1.2 * wob(x) + (q.st === 2 ? 3.2 * Math.exp(-s / .08) * ss(s, 0, .015) : 0) - (q.st === 0 ? 2 * clamp(s / (q.w * D)) : 0)) / 20);
      g *= p ? bl(p, ss(x, a, a + xa)) : ss(x, 0, .16);
      return g * (n ? bl(n, ss(b - x, 0, xb)) : ss(b - x, 0, .42));
    }, pos(a));
  });
  breath(t, 4 * D, 4 * D);  // the way back's, one breath
  roll(t);
}
const MAJ = [0, 2, 4, 5, 7, 9, 11, 12];
function climb(w) {  // a way home as steps: semitones from home, seconds, whether it's heavy
  const lt = (b, d) => MAJ.slice(0, -1).map(s => [b + s, d, 0]), hv = (b, d) => MAJ.slice(0, -1).map(s => [b + s, d, 1]);
  return [...[[], lt(-12, .085), hv(-12, .27), [...hv(-24, .22), ...lt(-12, .085)]][w], [0, 1.7, 0]];
}
async function walk(w, on, done) {
  const st = climb(w), ts = [], T = st.reduce((x, s) => (ts.push(x), x + s[1]), 0), t = start(T + .3, x => on(x, ts, st), done), [p, o] = await Promise.all([load('smad'), load('nndl')]);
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

// ---- the sunrise: home is the horizon, and the sun is the voice
(function () {
  const hero = $('#dawn .st'), cv = $('canvas', hero), arc = $('svg', hero), gl = cv.getContext('webgl', { antialias: false, alpha: false });
  const H = .4, S = { u: 3, lit: 0, play: 0 }, x0 = .055, x1 = .965, X = u => mix(x0, x1, (u - .5) / 8), K = .2;
  let W = 0, Q = 0, U = null, path = null, sun = null, ls = [];
  if (gl) {
    const sh = (t, s) => { const o = gl.createShader(t); gl.shaderSource(o, s); gl.compileShader(o); return o; };
    const P = gl.createProgram();
    gl.attachShader(P, sh(gl.VERTEX_SHADER, 'attribute vec2 p;void main(){gl_Position=vec4(p,0.,1.);}'));
    gl.attachShader(P, sh(gl.FRAGMENT_SHADER, `precision highp float;uniform vec2 R;uniform float T,A,L,X,H,K;
float h1(vec2 p){p=fract(p*vec2(123.34,456.21));p+=dot(p,p+45.32);return fract(p.x*p.y);}
float h2(vec2 p){return fract(sin(dot(p,vec2(12.9898,78.233)))*43758.5453);}
float ns(vec2 p){vec2 i=floor(p),f=fract(p);f=f*f*(3.-2.*f);return mix(mix(h1(i),h1(i+vec2(1,0)),f.x),mix(h1(i+vec2(0,1)),h1(i+vec2(1,1)),f.x),f.y);}
float fb(vec2 p){float a=.5,s=0.;for(int i=0;i<4;i++){s+=a*ns(p);p=p*2.03+7.1;a*=.5;}return s;}
vec3 sky(vec2 p,float d){float y=max(0.,(p.y-H)/(1.-H));
 vec3 zen=mix(vec3(.030,.045,.120),vec3(.085,.170,.350),d),mid=mix(vec3(.105,.095,.235),vec3(.430,.330,.430),d),hor=mix(vec3(.430,.210,.235),vec3(1.02,.560,.330),d);
 vec3 c=mix(hor,mid,smoothstep(0.,.34,y));c=mix(c,zen,smoothstep(.16,.98,y));
 vec2 q=vec2((p.x-X)*R.x/R.y,p.y-(H+A*K));float r=length(q);float up=smoothstep(-.9,.2,A);
 vec2 g=vec2((p.x-X)*R.x/R.y,p.y-max(H+A*K,H-.015));float gr=length(g*vec2(.62,1.25));
 c+=vec3(1.,.42,.17)*exp(-gr*4.6)*mix(.30,.52,up);c+=vec3(1.,.66,.34)*exp(-gr*13.)*mix(.10,.95,up);
 float cl=fb(vec2(p.x*R.x/R.y*1.7+T*.006,p.y*9.));c=mix(c,c*1.18+vec3(.10,.045,.03)*up,smoothstep(.50,.86,cl)*smoothstep(.62,.10,y)*.75);
 vec2 sp=floor(p*R/2.);float sh=h2(sp),st=step(.9978,sh)*(1.-smoothstep(0.,.5,d))*smoothstep(.22,.8,y);c+=st*(.16+.62*h2(sp+7.))*(.72+.28*sin(T*1.3+sh*9e3))*vec3(.85,.9,1.);
 float disc=smoothstep(.0385,.0362,r);c=mix(c,vec3(3.4,2.75,1.75),disc);return c;}
void main(){vec2 p=gl_FragCoord.xy/R;float d=smoothstep(-1.45,.5,A);vec3 c;
 if(p.y>=H){c=sky(p,d);}else{float z=(H-p.y)/H,k=1./(z*7.+.12);
  float w=(ns(vec2(p.x*k*34.,z*70.+T*.55))-.5)*.5+(ns(vec2(p.x*k*90.-T*.3,z*190.-T*.9))-.5)*.5;
  vec2 m=vec2(p.x+w*.018*(.25+z),2.*H-p.y+w*(.012+.10*z));m.y=max(m.y,H+.001);c=sky(m,d)*mix(.80,.34,smoothstep(0.,.85,z));
  float gx=abs(p.x-X)*R.x/R.y,tr=exp(-gx/(.018+.10*z))*smoothstep(-.75,.12,A);c+=vec3(1.,.58,.27)*tr*(.14+1.05*smoothstep(.06,.40,w+.12*sin(T+z*60.)))*(1.-.55*z);
  c=mix(c,vec3(.028,.036,.085),smoothstep(.35,1.05,z)*.86);}
 float hz=exp(-abs(p.y-H)*70.);c+=vec3(1.,.62,.38)*hz*mix(.07,.22,d);c*=1.+.10*L;
 c=1.-exp(-max(c,0.)*1.12);c+=(h1(gl_FragCoord.xy+fract(T)*61.)-.5)/150.;gl_FragColor=vec4(c,1.);}`));
    gl.linkProgram(P);
    if (gl.getProgramParameter(P, gl.LINK_STATUS)) {
      gl.useProgram(P); gl.bindBuffer(gl.ARRAY_BUFFER, gl.createBuffer());
      gl.bufferData(gl.ARRAY_BUFFER, new Float32Array([-1, -1, 3, -1, -1, 3]), gl.STATIC_DRAW); gl.enableVertexAttribArray(0); gl.vertexAttribPointer(0, 2, gl.FLOAT, false, 0, 0);
      U = n => gl.getUniformLocation(P, n);
      U = Object.fromEntries([...'RTALXHK'].map(n => [n, U(n)]));
    } else { console.warn(gl.getProgramInfoLog(P), gl.getShaderInfoLog(gl.getAttachedShaders(P)[1])); cv.remove(); }
  } else cv.remove();
  function size() {
    W = hero.clientWidth; Q = hero.clientHeight;
    const r = Math.min(devicePixelRatio || 1, 2);
    cv.width = W * r; cv.height = Q * r;
    arc.replaceChildren(); arc.setAttribute('viewBox', `0 0 ${W} ${Q}`);
    const hy = Q * (1 - H), x = u => X(u) * W, y = b => hy - b * K * Q;
    el(arc, 'line', { x1: 0, x2: W, y1: hy, y2: hy, stroke: '#ffe2b0', 'stroke-opacity': .4, 'stroke-width': 1 });
    el(arc, 'path', { d: line(x, y, .5, 3.5), fill: 'none', stroke: '#ffe9c6', 'stroke-opacity': .5, 'stroke-width': 1.3 });
    el(arc, 'path', { d: line(x, y, 3.55, 8.5), fill: 'none', stroke: '#ffe9c6', 'stroke-opacity': .6, 'stroke-width': 1.3, 'stroke-dasharray': '1 6', 'stroke-linecap': 'round' });
    path = el(arc, 'path', { fill: 'none', stroke: '#fff0cf', 'stroke-width': 2.2, 'stroke-linecap': 'round' });
    ls = [...SEC.slice(0, 4), 'breathe in'].map((c, i) => el(arc, 'text', { x: x(i < 4 ? i + 1 : 6.5), y: Q - 13, 'text-anchor': 'middle' }, c));  // the way back no letters, one breath
    sun = el(arc, 'circle', { r: 4, fill: '#fff6e0' });
    const b = $('#hear'); b.style.left = '26px'; b.style.top = `${hy}px`;
    el(arc, 'text', { x: 46, y: hy - 9 }, 'home');
    S.x = x; S.y = y; frame(0);
  }
  let seen = true, last = 0;
  function frame(ms) {
    const u = S.u, b = bend(u);
    if (U) {
      gl.viewport(0, 0, cv.width, cv.height); gl.uniform2f(U.R, cv.width, cv.height); gl.uniform1f(U.T, ms / 1000 % 4000); gl.uniform1f(U.A, b); gl.uniform1f(U.L, S.lit); gl.uniform1f(U.X, X(u)); gl.uniform1f(U.H, H); gl.uniform1f(U.K, K);
      gl.drawArrays(gl.TRIANGLES, 0, 3);
    }
    sun.setAttribute('cx', S.x(u)); sun.setAttribute('cy', S.y(b)); sun.setAttribute('opacity', b < .06 ? .95 : 0);
    path.setAttribute('d', S.play ? line(S.x, S.y, .5, Math.min(u, 3.5), 60) : '');
    ls.forEach((e, i) => e.setAttribute('fill-opacity', S.play && Math.min(5, Math.floor(u + .5)) === i + 1 ? 1 : i >= VOX ? .5 : .78));
  }
  size();
  addEventListener('resize', size);
  if (!calm) (function loop(ms) { if (seen && ms - last > 30) { last = ms; frame(ms); } requestAnimationFrame(loop); })(0);
  new IntersectionObserver(e => seen = e[0].isIntersecting).observe(hero);
  press($('#hear'), 0, off => {
    S.play = 1;
    sing({ kind: 0, plan: [1, 0, 1, 0], T: 11, on: u => { S.u = clamp(u, .5, 8.45); S.lit = u < 3.5 ? 1 : 0; if (calm) frame(0); }, done: () => { off(); S.lit = S.play = 0; S.u = 3; if (calm) frame(0); } });
  });
})();

// ---- four kinds
$$('.kinds .dot').forEach(b => press(b, 0, off => sing({ kind: +b.dataset.k, plan: [0, 1, 0, 1], T: 7.6, done: off })));

// ---- four ways home, on one set of lines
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
  name.forEach((nm, w) => {
    const st = climb(w), n = st.length, hv = st.filter(q => q[2]).length, a = w * 142.5 + 6, b = w * 142.5 + 114, x = i => n === 1 ? b : mix(a, b, i / (n - 1));
    if (hv) {  // the heavy way is ground to climb
      const e = i => i < hv ? mix(x(i), x(i + 1), .5) : x(i) + (w === 3 ? 4 : 0), gx = x(hv) - x(0), gy = y(st[0][0]) - y(st[hv][0]), g = Math.hypot(gx, gy), mx = x(0) + gx / 2, my = y(st[0][0]) - gy / 2, dp = w === 3 ? 27 : 46;
      let d = '';
      for (let i = 0; i <= hv; i++) d += `V${y(st[i][0]).toFixed(1)}H${e(i).toFixed(1)}`;
      fade('w' + w, { x1: mx - gy / g * 8, y1: my - gx / g * 8, x2: mx + gy / g * dp, y2: my + gx / g * dp }, [[0, INK, .95], [.24, INK, .84], [.5, INK, .4], [.78, INK, .1], [1, INK, 0]]);
      fade('v' + w, { x1: x(0) - 16, y1: 0, x2: x(hv) + 14, y2: 0 }, [[0, '#fff', 0], [.13, '#fff', 1], [.87, '#fff', 1], [1, '#fff', 0]]);
      el(el(df, 'mask', { id: 'm' + w, maskUnits: 'userSpaceOnUse', x: x(0) - 20, y: 0, width: 160, height: 260 }), 'rect', { x: x(0) - 20, y: 0, width: 160, height: 260, fill: `url(#v${w})` });
      fade('l' + w, { x1: 0, y1: 160, x2: 0, y2: 182 }, [[0, '#fff', 1], [1, '#fff', 0]]);
      el(el(df, 'mask', { id: 'n' + w, maskUnits: 'userSpaceOnUse', x: x(0) - 20, y: 0, width: 160, height: 260 }), 'rect', { x: x(0) - 20, y: 0, width: 160, height: 260, fill: `url(#l${w})` });
      el(el(under, 'g', { mask: `url(#n${w})` }), 'path', { d: `M${x(0) - 16} ${y(st[0][0])}${d}H${x(hv) + 14}V${y(st[0][0]) + 70}H${x(0) - 16}Z`, fill: `url(#w${w})`, mask: `url(#m${w})` });
      el(s, 'path', { d: `M${x(0) - 5} ${y(st[0][0])}${d}`, fill: 'none', stroke: INK, 'stroke-width': 1.5, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' });
    }
    if (n - 1 > hv) {
      let d = `M${x(hv)} ${y(st[hv][0])}`;
      for (let i = hv + 1; i < n; i++) { d += `Q${mix(x(i - 1), x(i), .5)} ${y(st[i][0]) - 9} ${x(i)} ${y(st[i][0])}`; el(s, 'circle', { cx: x(i - 1), cy: y(st[i - 1][0]), r: 1.9, fill: INK }); }
      el(s, 'path', { d, fill: 'none', stroke: INK, 'stroke-width': 1.1, 'stroke-linecap': 'round' });
    }
    const p = el(s, 'circle', { r: 6.5, fill: '#e59a35', stroke: '#fff6e2', 'stroke-width': 1.5, opacity: 0 });
    press(dot(f, `${b / 5.7}%`, `${hy / 1.76}%`, `Hear the way home: ${nm}`), 0, off => walk(w, (t, ts) => {
      const i = Math.max(0, ts.findLastIndex(v => v <= t)), q = clamp((t - ts[i]) / Math.min(.09, st[i][1])), j = Math.max(0, i - 1);
      p.setAttribute('opacity', i === n - 1 && q === 1 ? 0 : 1); p.setAttribute('cx', mix(x(j), x(i), i ? q : 1)); p.setAttribute('cy', mix(y(st[j][0]), y(st[i][0]), i ? q : 1));
    }, () => { off(); p.setAttribute('opacity', 0); }));
  });
})();

// ---- the bend
(function () {
  const f = $('#bend .st'), s = $('svg', f), hy = 88, X = u => 12 + (u - .4) / 8.2 * 330, Y = v => hy - v * 46;
  el(s, 'line', { x1: 0, x2: 350, y1: hy, y2: hy, stroke: RED, 'stroke-width': 1.3 });
  el(s, 'text', { x: 25, y: hy - 7, 'font-style': 'italic', style: 'fill:#a92a17' }, 'home');
  el(s, 'path', { d: line(X, Y, .1, 3.5), fill: 'none', stroke: INK, 'stroke-width': 1.9, 'stroke-linecap': 'round' });
  el(s, 'path', { d: line(X, Y, 3.58, 8.6), fill: 'none', stroke: INK, 'stroke-width': 1.7, 'stroke-linecap': 'round', 'stroke-dasharray': '.1 5' });
  [...SEC].forEach((c, i) => {
    el(s, 'circle', { cx: X(i + 1), cy: Y(bend(i + 1)), r: 4, fill: i >= VOX ? '#faf7f2' : INK, stroke: INK, 'stroke-width': 1.5 });
    if (i < 4) el(s, 'text', { x: X(i + 1), y: 180, 'text-anchor': 'middle', 'fill-opacity': i >= VOX ? .5 : 1 }, c);
  });
  el(s, 'text', { x: X(6.5), y: 180, 'text-anchor': 'middle', 'fill-opacity': .5 }, 'breathe in');
  const p = el(s, 'circle', { r: 7.5, fill: '#e59a35', stroke: '#fff6e2', 'stroke-width': 1.5, opacity: 0 });
  press(dot(f, `${10 / 3.5}%`, `${hy / 1.86}%`, 'Hear the bend'), 0, off => sing({ kind: 0, plan: [0, 0, 1, 0], T: 9.5, on: u => { p.setAttribute('opacity', 1); p.setAttribute('cx', X(u)); p.setAttribute('cy', Y(bend(u))); }, done: () => { off(); p.setAttribute('opacity', 0); } }));
})();

// ---- the cloth of 4,096
// a tile for one style's choice: which corner it turns on is the way home; solid is straight, waves are vibrato
function tile(g, x, y, s, c, ink) {
  const w = c >> 1, vx = x + (w === 1 || w === 2 ? s : 0), vy = y + (w > 1 ? s : 0), a = [0, Math.PI / 2, Math.PI, -Math.PI / 2][w];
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
    cap.textContent = `OM ${(on.reduce((a, c) => a * 8 + c, 0) + 1).toLocaleString('en-US')} of 4,096: ${STY.map((s, i) => `${s} it ${WAY[on[i] >> 1]}${on[i] & 1 ? ' with vibrato' : ''}`).join(', ')}. Then come back the opposite way. `;
    cap.append(Object.assign(document.createElement('a'), { href: `../om_prj.html#smad${on.join('')}`, textContent: 'Open it in the player.' }));
    sing({ kind: 0, plan: on, T: 8.2, done: () => { on = null; mark(); } });
  });
  let made = 0, rz;
  new IntersectionObserver(([e], o) => { if (e.isIntersecting) { made = 1; o.disconnect(); draw(); } }, { rootMargin: '900px' }).observe(wv);
  addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(() => made && draw(), 160); });
})();

// ---- OMs inside OMs: beads on a breath out and a breath in, a color a style
$$('#strings canvas').forEach(cv => {
  const d = +cv.dataset.d, plan = [0, 3, 5, 6], b = cv.nextElementSibling, ns = notes(0, plan, d);
  function draw(u = 0) {
    const r = Math.min(2.5, devicePixelRatio || 1), W = cv.clientWidth, H = cv.clientHeight, g = cv.getContext('2d'), hy = H * .5, x0 = 22, sw = (W - x0 - 8) / 8, X = v => x0 + (v - .5) * sw, Y = v => hy - v * H * .24, R = Math.min(sw * .32, H * .155);
    if (cv.width !== Math.round(W * r)) { cv.width = Math.round(W * r); cv.height = Math.round(H * r); }
    b.style.left = '9px'; b.style.top = `${hy}px`;
    g.setTransform(r, 0, 0, r, 0, 0); g.clearRect(0, 0, W, H);
    g.strokeStyle = RED; g.lineWidth = 1.2; g.beginPath(); g.moveTo(0, hy); g.lineTo(W, hy); g.stroke();
    g.strokeStyle = '#6b5a45'; g.lineWidth = 1.1; g.beginPath();
    for (let v = .5; v <= 8.5; v += .03) g.lineTo(X(v), Y(bend(v)));
    g.stroke();
    for (const n of ns) {
      const m = n.u + n.w / 2, x = X(m), y = Y(bend(m)), q = Math.min(R * 1.8 ** -n.k, n.w * sw * .49), c = COL[n.st];
      if (u >= n.u && u < n.u + n.w) { const z = q * 2 + 9, h = g.createRadialGradient(x, y, 0, x, y, z); h.addColorStop(0, 'rgba(240,150,40,.95)'); h.addColorStop(1, 'rgba(240,150,40,0)'); g.fillStyle = h; g.beginPath(); g.arc(x, y, z, 0, 7); g.fill(); }
      g.beginPath(); g.arc(x, y, q, 0, 7);
      if (n.n > VOX) { g.fillStyle = '#faf7f2'; g.fill(); g.strokeStyle = c; g.lineWidth = Math.max(1, q * .16); g.stroke(); }
      else { const h = g.createRadialGradient(x - q * .36, y - q * .42, q * .06, x, y, q * 1.05); h.addColorStop(0, '#fff4dc'); h.addColorStop(.28, c); h.addColorStop(1, '#1a120b'); g.fillStyle = h; g.fill(); }
    }
  }
  press(b, 0, off => sing({ kind: 0, plan, depth: d, T: 8 + 2.4 * (d - 1), on: draw, done: () => { off(); draw(); } }));
  draw(); addEventListener('resize', () => draw());
});

// ---- a mixed OM: every kind, straight and then with vibrato, one inside the next
press(dot($('#mixed .st'), '50%', '50%', 'Hear a mixed OM'), 0, off => sing({ kind: [0, 1, 2, 3, 0, 1, 2, 3], plan: [0, 1].flatMap(v => Array(4).fill([6 + v, 6 + v, v, v])), depth: 8, T: 16, done: off }));

// ---- what stays: air in the body over time, when a silent OM works and when it doesn't
(function () {
  const s = $('#stay svg'), X = t => 3 + t * 34.4, t1 = 2.9, t2 = 4.6, t3 = 5.7;  // the way back from t1 to t2, ordinary breath from t3
  for (const [top, ok] of [[8, 1], [118, 0]]) {
    const y = v => top + 78 - v * 66, fl = t => t < t1 ? 0 : t < t2 ? .24 * ss(t, t1, t2) : ok ? .24 : .24 * Math.exp(-(t - t2) / .8);
    const air = t => t < .7 ? ss(t, 0, .7) : t < t1 ? 1 - ss(t, .7, 2.5) : t < t2 ? ss(t, t1, t2) : t < t3 ? mix(1, fl(t), ss(t, t2 + .2, t3)) : fl(t) + .16 * (1 - Math.cos((t - t3) / 1.02 * 2 * Math.PI));
    const pl = (a, b, f, n = 160) => Array.from({ length: n + 1 }, (_, i) => { const t = mix(a, b, i / n); return `${i ? 'L' : 'M'}${X(t).toFixed(1)} ${y(f(t)).toFixed(1)}`; }).join('');
    el(s, 'path', { d: `${pl(t1, 10, fl)}L${X(10)} ${y(0)}L${X(t1)} ${y(0)}Z`, fill: '#e59a35', 'fill-opacity': .62 });
    el(s, 'line', { x1: 0, x2: 350, y1: y(0), y2: y(0), stroke: '#cdc2b1', 'stroke-width': 1 });
    el(s, 'path', { d: pl(0, 10, air, 260), fill: 'none', stroke: INK, 'stroke-width': 1.7, 'stroke-linejoin': 'round' });
    el(s, 'text', { x: X(5.75), y: top + 13 }, ok ? 'It worked' : 'It didn’t');
    el(s, 'text', { x: X(5.75), y: top + 30, class: 'c' }, ok ? 'breathing over what stays' : 'nothing left to ride on');
    if (ok) el(s, 'text', { x: X(1.95), y: top + 10, class: 'c' }, 'the silent OM');
  }
})();

// ---- the pseudocode
(function () {
  const c = $('#src code'), e = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
  c.innerHTML = e(c.textContent).replace(/(#.*$)|("""[\s\S]*?"""|"[^"\n]*")|\b(def|for|in|if|elif|else|return|while|not|True|False)\b|\b(KINDS|STYLES|WAYS|TONES|SOUNDS)\b/gm, (m, a, b, k, n) => a ? `<span class="cm">${a}</span>` : b ? `<span class="st">${b}</span>` : k ? `<span class="kw">${k}</span>` : `<span class="nm">${n}</span>`);
})();
addEventListener('pagehide', hush);
