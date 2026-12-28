'use strict';
// OM Is the Algorithm: the sunrise, the voice, the lamp, and the figures you can play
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

// ---- the bend: semitones from home at place u among the eight sections (1 to 8): level, up through home, over, and settling
const bend = u => {
  const s = 1 / (1 + Math.exp((2.075 - u) / .225)), v = Math.max(0, u - 1.75) / 2.125;
  return -1.4 * (1 - s) + .45 * v * v * Math.exp(2 * (1 - v));
};
const line = (X, Y, a, b, n = 120) => Array.from({ length: n + 1 }, (_, i) => { const u = mix(a, b, i / n); return `${i ? 'L' : 'M'}${X(u).toFixed(1)} ${Y(bend(u)).toFixed(2)}`; }).join('');
const SEC = 'AAUUMMMM', KIND = [['Adapt', 'smad'], ['Body', 'nndl'], ['Mind', 'grat'], ['Soul', 'meta']];
const STY = ['Talk', 'Rap', 'Yodel', 'Sing'], WAY = ['straight home', 'up the scale', 'up the key', 'up both'], TON = ['straight', 'vibrato'];
const COL = ['#2f6787', '#a9432b', '#b9821f', '#7a4a78'];

// an OM's notes in the order they sound: on the way out each level's note, big to small; on the way back, small to big
function notes(kind, plan, depth) {
  const r = [];
  for (let n = 1; n <= 8; n++) {
    const back = n > 4, i = back ? 8 - n : n - 1, c = plan[i], ks = [...Array(depth).keys()];
    if (back) ks.reverse();
    const all = 2 - 2 ** (1 - depth);
    let at = 0;
    for (const k of ks) {
      const w = 2 ** -k / all;
      r.push({ n, k, u: n - .5 + at, w, st: i, way: back ? (c >> 1) ^ 1 : c >> 1, vib: back ? !(c & 1) : !!(c & 1), kind: (kind + k) % 4 });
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
function breath(t, a, d, lv = .026) {  // a small breath in, through the nose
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
  const sung = ns.filter(n => n.n < 8), runs = [], at = n => (n.u - .5) * D;
  for (const n of sung) {
    const r = runs.at(-1), v = SEC[n.n - 1];
    if (r && r.v === v && r.kind === n.kind) r.ns.push(n); else runs.push({ v, kind: n.kind, ns: [n] });
  }
  const DB = { A: 0, U: -1.5, M: -4 }, end = 7 * D + .5;
  const cur = x => { let q = sung[0]; for (const n of sung) { if (at(n) > x) break; q = n; } return q; };
  const wob = x => { const q = cur(x); return q.vib ? ss(x - at(q), 0, .14) * ss(at(q) + q.w * D - x, 0, .08) * Math.sin(2 * Math.PI * 5.6 * x) : 0; };
  const rate = x => {
    const q = cur(x), s = Math.max(0, x - at(q)), z = q.st === 2 ? 110 * Math.exp(-s / .045) * ss(s, 0, .012) : q.st === 0 ? -26 * clamp(s / (q.w * D)) : 0;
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
      let g = 10 ** ((DB[r.v] + fi - 6 + 1.2 * wob(x) + (q.st === 1 ? 3.2 * Math.exp(-s / .08) * ss(s, 0, .015) : 0) - (q.st === 0 ? 2 * clamp(s / (q.w * D)) : 0)) / 20);
      g *= p ? bl(p, ss(x, a, a + xa)) : ss(x, 0, .16);
      return g * (n ? bl(n, ss(b - x, 0, xb)) : ss(b - x, 0, .42));
    }, pos(a));
  });
  breath(t, 7 * D + .16, Math.min(1.2, D));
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

// ---- the sunrise: home is the horizon, and the sun is the voice
(function sky() {
  const hero = $('.hero'), cv = $('#sky'), arc = $('#arc'), gl = cv.getContext('webgl', { antialias: false, alpha: false, powerPreference: 'high-performance' });
  const H = .36, S = { u: .62, lit: 0, play: 0, go: null }, x0 = .07, x1 = .93, X = u => mix(x0, x1, (u - .5) / 8), K = .155;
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
    const r = Math.min(devicePixelRatio || 1, W > 1500 ? 1 : 1.5);
    cv.width = W * r; cv.height = Q * r;
    arc.replaceChildren(); arc.setAttribute('viewBox', `0 0 ${W} ${Q}`);
    const hy = Q * (1 - H), x = u => X(u) * W, y = b => hy - b * K * Q;
    el(arc, 'line', { x1: 0, x2: W, y1: hy, y2: hy, stroke: '#ffe2b0', 'stroke-opacity': .34, 'stroke-width': 1 });
    el(arc, 'path', { d: line(x, y, .5, 7.5), fill: 'none', stroke: '#ffe9c6', 'stroke-opacity': .3, 'stroke-width': 1.4 });
    el(arc, 'path', { d: line(x, y, 7.55, 8.5, 20), fill: 'none', stroke: '#ffe9c6', 'stroke-opacity': .42, 'stroke-width': 1.4, 'stroke-dasharray': '1 7', 'stroke-linecap': 'round' });
    path = el(arc, 'path', { d: line(x, y, .5, 7.5), fill: 'none', stroke: '#fff0cf', 'stroke-width': 2.2, 'stroke-linecap': 'round' });
    path.len = path.getTotalLength(); path.setAttribute('stroke-dasharray', `0 ${path.len}`);
    ls = [...SEC].map((c, i) => el(arc, 'text', { x: x(i + 1), y: Q - Math.max(22, Q * .035), 'text-anchor': 'middle', 'fill-opacity': i === 7 ? .4 : .62 }, c));
    el(arc, 'text', { x: W * x0, y: hy - 10, 'fill-opacity': .62 }, 'home');
    sun = el(arc, 'circle', { r: 4.5, fill: '#fff6e0', cx: x(S.u), cy: y(bend(S.u)) });
    S.x = x; S.y = y;
    if (calm) frame(0);
  }
  let seen = true, last = 0;
  function frame(ms) {
    const u = S.u, b = bend(u);
    if (U) {
      gl.viewport(0, 0, cv.width, cv.height); gl.uniform2f(U.R, cv.width, cv.height); gl.uniform1f(U.T, ms / 1000 % 4000); gl.uniform1f(U.A, b); gl.uniform1f(U.L, S.lit); gl.uniform1f(U.X, X(u)); gl.uniform1f(U.H, H); gl.uniform1f(U.K, K);
      gl.drawArrays(gl.TRIANGLES, 0, 3);
    }
    sun.setAttribute('cx', S.x(u)); sun.setAttribute('cy', S.y(b)); sun.setAttribute('opacity', b < .06 ? .95 : 0);
    path.setAttribute('stroke-dasharray', `${path.len * clamp((u - .5) / 7) * (S.play ? 1 : 0)} ${path.len}`);
    ls.forEach((e, i) => e.setAttribute('fill-opacity', S.play && Math.floor(u + .5) === i + 1 ? 1 : i === 7 ? .4 : .62));
  }
  (function loop(ms) { if (seen && ms - last > 15) { last = ms; frame(ms); } if (!calm) requestAnimationFrame(loop); })(0);
  new IntersectionObserver(e => seen = e[0].isIntersecting).observe(hero);
  addEventListener('resize', size); size();
  const b = $('#hear');
  press(b, 0, off => {
    S.play = 1;
    sing({ kind: 0, plan: [1, 0, 1, 0], T: 11, on: u => { S.u = clamp(u, .5, 8.45); S.lit = u < 7.5 ? 1 : 0; if (calm) frame(0); }, done: ok => { off(); S.lit = 0; $('b', b).textContent = 'Hear it again'; if (!ok) S.play = 0; } });
  });
})();

// ---- the bar: which room you're in, and how far along the bend you've read
(function bar() {
  const b = $('.bar'), r = $('.read'), X = u => 4 + (u - .5) / 8 * 124, Y = v => 9 - v * 12;
  el(r, 'line', { x1: 2, x2: 130, y1: 9, y2: 9, stroke: 'currentColor', 'stroke-opacity': .3 });
  el(r, 'path', { d: line(X, Y, .5, 8.5, 60), fill: 'none', stroke: 'currentColor', 'stroke-opacity': .55, 'stroke-width': 1.3 });
  const d = el(r, 'circle', { r: 3.6, fill: '#e08a2e' }), rooms = [['secret', '#secret'], ['algo', '#algorithm'], ['still', '#silence'], ['ask', '#question'], ['code', '#code']].map(([n, s]) => [n, $(s)]);
  const go = () => {
    const y = scrollY, p = clamp(y / (document.documentElement.scrollHeight - innerHeight)), u = .5 + 8 * p;
    d.setAttribute('cx', X(u)); d.setAttribute('cy', Y(bend(u)));
    b.classList.toggle('past', y > innerHeight * .6);
    let t = '';
    for (const [n, e] of rooms) { const q = e.getBoundingClientRect(), k = n === 'algo' || n === 'still' || n === 'ask' ? innerHeight * .34 : 0; if (q.top + k < 40) t = n; }
    b.dataset.tone = t;
  };
  addEventListener('scroll', go, { passive: true }); addEventListener('resize', go); go();
})();

// ---- the lamp: each old picture is dark until you hold a light to it
$$('.lamp').forEach(l => {
  const i = $('img', l), c = i.cloneNode();
  c.className = 'lit'; c.alt = ''; c.setAttribute('aria-hidden', 'true'); l.append(c);
  let t = 0, own = false;
  const at = e => { const r = l.getBoundingClientRect(); own = true; l.style.setProperty('--x', `${(e.clientX - r.left) / r.width * 100}%`); l.style.setProperty('--y', `${(e.clientY - r.top) / r.height * 100}%`); };
  l.addEventListener('pointermove', at); l.addEventListener('pointerdown', at);
  if (calm) return l.classList.add('on');
  const sway = ms => { if (!t || own || l.classList.contains('on')) return; l.style.setProperty('--x', `${50 + 26 * Math.sin(ms / 1300)}%`); l.style.setProperty('--y', `${48 + 15 * Math.sin(ms / 900 + 1)}%`); requestAnimationFrame(sway); };
  new IntersectionObserver(([e]) => {
    if (e.intersectionRatio > .5 && !t) { t = setTimeout(() => l.classList.add('on'), 2600); requestAnimationFrame(sway); }
    else if (!e.isIntersecting && t && !l.classList.contains('on')) { clearTimeout(t); t = 0; }
  }, { threshold: [0, .5] }).observe(l);
});

// ---- four kinds
$$('#kinds article').forEach(a => {
  const k = +a.dataset.k, b = $('.pl', a);
  a.dataset.v = ['Modal, plain', 'Modal, operatic', 'Falsetto, plain', 'Falsetto, operatic'][k];
  press(b, 0, off => sing({ kind: k, plan: [0, 1, 0, 1], T: 7.6, done: off }));
});

// ---- four ways home
$$('#ways button').forEach(b => {
  const w = +b.dataset.w, s = $('svg', b), st = climb(w), hy = 26, k = 7.6, y = v => hy - v * k, n = st.length, x = i => n === 1 ? 100 : 26 + i / (n - 1) * 148;
  [0, -12, -24].forEach(v => el(s, 'line', { x1: 0, x2: 200, y1: y(v), y2: y(v), stroke: v ? '#ddd5c5' : '#b23a22', 'stroke-width': v ? 1 : 1.6 }));
  if (w === 0) { el(s, 'text', { x: 0, y: hy - 9, 'font-size': 13, 'font-style': 'italic', fill: '#b23a22' }, 'home'); }
  if (w === 0) { el(s, 'text', { x: 0, y: y(-12) - 8, 'font-size': 13, 'font-style': 'italic', fill: '#8a7f70' }, 'the C below'); el(s, 'text', { x: 0, y: y(-24) - 8, 'font-size': 13, 'font-style': 'italic', fill: '#8a7f70' }, 'two Cs below'); }
  const hv = st.filter(q => q[2]).length;
  if (hv) { let d = `M${x(0) - 5} ${y(st[0][0])}`; for (let i = 0; i <= hv; i++) d += `V${y(st[i][0])}` + (i < hv ? `H${mix(x(i), x(i + 1), .5)}` : `H${x(i)}`); el(s, 'path', { d, fill: 'none', stroke: '#26211b', 'stroke-width': w === 3 ? 6 : 8, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' }); }
  if (n - 1 > hv) {
    let d = `M${x(hv)} ${y(st[hv][0])}`;
    for (let i = hv + 1; i < n; i++) { d += `Q${mix(x(i - 1), x(i), .5)} ${y(st[i][0]) - 13} ${x(i)} ${y(st[i][0])}`; el(s, 'circle', { cx: x(i - 1), cy: y(st[i - 1][0]), r: 2.4, fill: '#26211b' }); }
    el(s, 'path', { d, fill: 'none', stroke: '#26211b', 'stroke-width': 1.3, 'stroke-linecap': 'round' });
  }
  el(s, 'circle', { cx: x(n - 1), cy: hy, r: 8, fill: '#b23a22' });
  const dot = el(s, 'circle', { cx: x(0), cy: y(st[0][0]), r: 9, fill: '#f0a23c', stroke: '#fff6e2', 'stroke-width': 2, opacity: 0 });
  press(b, 0, off => walk(w, (t, ts) => {
    const i = Math.max(0, ts.findLastIndex(v => v <= t)), q = clamp((t - ts[i]) / Math.min(.09, st[i][1])), j = Math.max(0, i - 1);
    dot.setAttribute('opacity', 1); dot.setAttribute('cx', mix(x(j), x(i), i ? q : 1)); dot.setAttribute('cy', mix(y(st[j][0]), y(st[i][0]), i ? q : 1));
  }, () => { off(); dot.setAttribute('opacity', 0); }));
});

// ---- the bend
(function () {
  const f = $('#bend'), s = $('svg', f), hy = 132, X = u => 60 + (u - .4) / 8.1 * 900, Y = v => hy - v * 132, C = '#26211b';
  el(s, 'line', { x1: 0, x2: 1000, y1: hy, y2: hy, stroke: '#b23a22', 'stroke-width': 1.8 });
  el(s, 'text', { x: 1000, y: hy + 26, 'text-anchor': 'end', 'font-size': 21, 'font-style': 'italic', fill: '#b23a22' }, 'home');
  el(s, 'path', { d: line(X, Y, .1, 7.45), fill: 'none', stroke: C, 'stroke-width': 3.4, 'stroke-linecap': 'round' });
  el(s, 'path', { d: line(X, Y, 7.52, 8.6, 20), fill: 'none', stroke: C, 'stroke-width': 3, 'stroke-linecap': 'round', 'stroke-dasharray': '.1 9' });
  const lit = el(s, 'path', { d: line(X, Y, .1, 7.45), fill: 'none', stroke: '#e08a2e', 'stroke-width': 3.6, 'stroke-linecap': 'round' }), L = lit.getTotalLength();
  lit.setAttribute('stroke-dasharray', `0 ${L}`);
  [...SEC].forEach((c, i) => {
    const u = i + 1, z = i === 7;
    el(s, 'circle', { cx: X(u), cy: Y(bend(u)), r: 6.5, fill: z ? '#f7f3ea' : C, stroke: C, 'stroke-width': 2.4 });
    el(s, 'text', { x: X(u), y: 392, 'text-anchor': 'middle', 'font-size': 30, fill: C, 'fill-opacity': z ? .45 : 1 }, c);
  });
  [['starts level, below home', X(.1), 354, 'start'], ['passes through home', X(2.62), hy + 34, 'start'], ['curves over, just above it', X(3.9), 48, 'middle'], ['settles back, closer and closer', X(6.1), 62, 'middle'], ['silent', X(8), hy + 60, 'middle']].forEach(([t, x, y, a]) => el(s, 'text', { x, y, 'text-anchor': a, 'font-size': 21, 'font-style': 'italic', fill: '#6b6154' }, t));
  el(s, 'path', { d: `M${X(1) - 14} 410H${X(4) + 14}M${X(5) - 14} 410H${X(8) + 14}`, stroke: '#cfc5b2', 'stroke-width': 1.4 });
  el(s, 'text', { x: X(2.5), y: 434, 'text-anchor': 'middle', 'font-size': 21, 'font-style': 'italic', fill: '#6b6154' }, 'out through the four styles');
  el(s, 'text', { x: X(6.5), y: 434, 'text-anchor': 'middle', 'font-size': 21, 'font-style': 'italic', fill: '#6b6154' }, 'and back');
  const dot = el(s, 'circle', { r: 13, fill: '#f0a23c', stroke: '#fff6e2', 'stroke-width': 3, opacity: 0 });
  press($('.pl', f), 0, off => sing({ kind: 0, plan: [0, 0, 1, 0], T: 9.5, on: u => {
    dot.setAttribute('opacity', 1); dot.setAttribute('cx', X(u)); dot.setAttribute('cy', Y(bend(u)));
    let a = 0, b = L; const x = X(u); for (let i = 0; i < 18; i++) { const m = (a + b) / 2; lit.getPointAtLength(m).x < x ? a = m : b = m; }
    lit.setAttribute('stroke-dasharray', `${a} ${L}`);
  }, done: () => { off(); dot.setAttribute('opacity', 0); lit.setAttribute('stroke-dasharray', `0 ${L}`); } }));
})();

// ---- the cloth of 4,096, and the maker
// a tile for one style's choice: which corner it turns on is the way home; solid is straight, waves are vibrato
function tile(g, x, y, s, c, ink) {
  const w = c >> 1, vx = x + (w === 1 || w === 2 ? s : 0), vy = y + (w > 1 ? s : 0), a = [0, Math.PI / 2, Math.PI, -Math.PI / 2][w];
  if (c & 1) for (const r of [.96, .66, .36]) { g.beginPath(); g.arc(vx, vy, s * r - s * .07, a, a + Math.PI / 2); g.lineWidth = s * .13; g.strokeStyle = ink; g.stroke(); }
  else { g.beginPath(); g.moveTo(vx, vy); g.arc(vx, vy, s * .97, a, a + Math.PI / 2); g.closePath(); g.fillStyle = ink; g.fill(); }
}
const quad = (g, x, y, s, p, ink) => p.forEach((c, i) => tile(g, x + (i & 1) * s / 2, y + (i >> 1) * s / 2, s / 2, c, ink));
(function maker() {
  const S = { kind: 0, plan: [0, 3, 5, 6], depth: 1, over: null, u: 0 }, wv = $('#weave'), mk = $('#mark'), gy = $('#glyph'), ma = $('#mala'), go = $('#go');
  const id = p => p.reduce((a, c) => a * 8 + c, 0), un = n => [n >> 9 & 7, n >> 6 & 7, n >> 3 & 7, n & 7], cell = p => [p[2] * 8 + p[3], p[0] * 8 + p[1]];
  const ks = $('#ks'), sy = $('#sty');
  KIND.forEach(([n], i) => { const b = document.createElement('button'); b.textContent = n; b.style.setProperty('--c', COL[i]); b.onclick = () => { S.kind = i; draw(); }; ks.append(b); });
  STY.forEach((n, i) => {
    const d = document.createElement('div'), h = document.createElement('b'), o = document.createElement('div'), e = document.createElement('em');
    h.textContent = n; o.className = 'op'; d.append(h, o, e); sy.append(d);
    for (let c = 0; c < 8; c++) {
      const b = document.createElement('button'), v = document.createElement('canvas');
      v.width = v.height = 72; tile(v.getContext('2d'), 5, 5, 62, c, '#26211b'); b.append(v); b.setAttribute('aria-label', `${n}: ${WAY[c >> 1]}, ${TON[c & 1]}`);
      b.onclick = () => { S.plan = S.plan.with ? S.plan.with(i, c) : S.plan.map((x, j) => j === i ? c : x); draw(); }; o.append(b);
    }
  });
  function cloth() {
    const N = 64, w = wv.clientWidth, r = Math.min(2.5, devicePixelRatio || 1), px = Math.max(8, Math.round(w * r / N)), g = wv.getContext('2d');
    wv.width = wv.height = mk.width = mk.height = px * N;
    g.fillStyle = '#efe7d6'; g.fillRect(0, 0, px * N, px * N);
    for (let n = 0; n < 4096; n++) { const p = un(n), [x, y] = cell(p); quad(g, x * px, y * px, px, p, '#2a241d'); }
  }
  function mark() {
    const g = mk.getContext('2d'), px = mk.width / 64;
    g.clearRect(0, 0, mk.width, mk.height);
    const put = (p, c, z) => { const [x, y] = cell(p), s = px * z, X = clamp((x + .5) * px - s / 2, 0, mk.width - s), Y = clamp((y + .5) * px - s / 2, 0, mk.height - s); g.save(); g.shadowColor = 'rgba(30,20,10,.45)'; g.shadowBlur = px * .9; g.fillStyle = '#fbf4e4'; g.fillRect(X, Y, s, s); g.restore(); quad(g, X, Y, s, p, c); g.strokeStyle = c; g.lineWidth = Math.max(1.5, px * .1); g.strokeRect(X, Y, s, s); };
    put(S.plan, COL[S.kind], 3.6);
    if (S.over) put(S.over, '#26211b', 5);
  }
  const big = n => n.toLocaleString('en-US');
  function draw() {
    const p = S.over || S.plan, g = gy.getContext('2d');
    g.clearRect(0, 0, 360, 360); quad(g, 10, 10, 340, p, S.over ? '#26211b' : COL[S.kind]);
    $('#num').textContent = `OM ${big(id(p) + 1)}`;
    [...ks.children].forEach((b, i) => b.setAttribute('aria-pressed', i === S.kind));
    [...sy.children].forEach((d, i) => { [...$('.op', d).children].forEach((b, c) => b.setAttribute('aria-pressed', c === p[i])); $('em', d).textContent = `${WAY[p[i] >> 1]}, ${TON[p[i] & 1]}`; });
    const n = 16384n ** BigInt(S.depth), w = ['', '', '268 million', '4.4 trillion', '72 quadrillion', '1.2 sextillion', '19 septillion'][S.depth];
    $('#dn').textContent = `${S.depth} deep`;
    $('#count').innerHTML = S.depth === 1 ? 'One OM, picked from 16,384' : `One OM, picked from ${big(n)} <small>about ${w}</small>`;
    mark(); beads(0);
  }
  function beads(u) {
    const r = Math.min(2, devicePixelRatio || 1), W = ma.clientWidth, H = ma.clientHeight, g = ma.getContext('2d');
    if (ma.width !== Math.round(W * r)) { ma.width = W * r; ma.height = H * r; }
    g.setTransform(r, 0, 0, r, 0, 0); g.clearRect(0, 0, W, H);
    const sw = (W - 24) / 8, hy = H * .34, K = H * .30, X = v => 12 + (v - .5) * sw, Y = b => hy - b * K, R = Math.min(sw * .42, 30, H * .1);
    g.strokeStyle = '#b23a22'; g.globalAlpha = .75; g.lineWidth = 1.2; g.beginPath(); g.moveTo(0, hy); g.lineTo(W, hy); g.stroke(); g.globalAlpha = 1;
    g.strokeStyle = '#6b5a45'; g.lineWidth = 1.3; g.beginPath();
    for (let v = .5; v <= 8.5; v += .03) g.lineTo(X(v), Y(bend(v))); g.stroke();
    for (const n of notes(S.kind, S.plan, S.depth)) {
      const m = n.u + n.w / 2, x = X(m), y = Y(bend(m)), q = Math.max(1.4, Math.min(R * 2 ** -n.k * 1.12, n.w * sw * .49)), on = u >= n.u && u < n.u + n.w, c = COL[n.kind];
      if (on) { const h = g.createRadialGradient(x, y, 0, x, y, q * 2.6 + 10); h.addColorStop(0, 'rgba(255,176,70,.9)'); h.addColorStop(1, 'rgba(255,176,70,0)'); g.fillStyle = h; g.beginPath(); g.arc(x, y, q * 2.6 + 10, 0, 7); g.fill(); }
      g.beginPath(); g.arc(x, y, q, 0, 7);
      if (n.n === 8) { g.fillStyle = '#f7f3ea'; g.fill(); g.strokeStyle = c; g.lineWidth = Math.max(1, q * .12); g.stroke(); }
      else {
        const h = g.createRadialGradient(x - q * .36, y - q * .42, q * .06, x, y, q * 1.05); h.addColorStop(0, '#fff4dc'); h.addColorStop(.26, c); h.addColorStop(1, '#1a120b'); g.fillStyle = h; g.fill();
        if (n.vib && q > 5) { g.save(); g.clip(); g.strokeStyle = 'rgba(255,240,214,.6)'; g.lineWidth = Math.max(.8, q * .08); for (const z of [-.38, 0, .38]) { g.beginPath(); for (let a = -1; a <= 1.01; a += .1) g.lineTo(x + a * q, y + z * q + Math.sin(a * 9) * q * .1); g.stroke(); } g.restore(); }
      }
    }
    g.font = "500 19px 'EB Garamond',serif"; g.textAlign = 'center';
    [...SEC].forEach((c, i) => { g.fillStyle = i === 7 ? 'rgba(38,33,27,.45)' : '#26211b'; g.fillText(c, X(i + 1), H - 8); });
  }
  const hit = e => { const r = wv.getBoundingClientRect(), x = clamp(Math.floor((e.clientX - r.left) / r.width * 64), 0, 63), y = clamp(Math.floor((e.clientY - r.top) / r.height * 64), 0, 63); return [y >> 3, y & 7, x >> 3, x & 7]; };
  mk.addEventListener('pointermove', e => { if (e.pointerType === 'mouse') { S.over = hit(e); draw(); } });
  mk.addEventListener('pointerleave', () => { if (S.over) { S.over = null; draw(); } });
  mk.addEventListener('click', e => { S.plan = hit(e); S.over = null; draw(); if (go.classList.contains('go')) hush(); go.click(); });
  $('#deep').addEventListener('input', e => { S.depth = +e.target.value; if (go.classList.contains('go')) hush(); draw(); });
  press(go, 0, off => sing({ kind: S.kind, plan: S.plan, depth: S.depth, T: 8 + 2.4 * (S.depth - 1), on: u => beads(u), done: () => { off(); beads(0); } }));
  let made = 0;
  new IntersectionObserver(([e], o) => { if (e.isIntersecting && !made) { made = 1; o.disconnect(); cloth(); draw(); } }, { rootMargin: '700px' }).observe(wv);
  let rz; addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(() => { if (made) { cloth(); draw(); } }, 160); });
  document.fonts?.ready.then(() => made && draw());
})();

// ---- the yogi: lean in to each cue
(function () {
  const p = $('#face .pic'), bs = $$('#face button');
  bs.forEach(b => b.addEventListener('click', () => {
    const on = b.getAttribute('aria-pressed') !== 'true', T = 2554 / 2160, y = (+b.dataset.y / 100 * T - (T - 1) * .38) * 100;
    bs.forEach(o => o.setAttribute('aria-pressed', o === b && on));
    p.style.setProperty('--ox', `${b.dataset.x}%`); p.style.setProperty('--oy', `${y}%`); p.style.setProperty('--z', on ? b.dataset.z : 1);
    p.classList.toggle('eye', on && b === bs.at(-1));
  }));
})();

// ---- the ember: breath passes over it, and it stays (or it doesn't)
(function () {
  const f = $('#ember'), c = $('canvas', f), g = c.getContext('2d'), S = { ok: 1, hold: 0, b: .4, e: 1, t: 0, me: 0, seen: 0 };
  $$('.tog button', f).forEach(b => b.onclick = () => { S.ok = +b.dataset.v; S.t = 0; S.e = 1; $$('.tog button', f).forEach(o => o.setAttribute('aria-pressed', o === b)); $$('p[data-v]', f).forEach(q => q.hidden = q.dataset.v !== b.dataset.v); });
  c.addEventListener('pointerdown', () => { S.hold = 1; S.me = performance.now(); }); ['pointerup', 'pointerleave', 'pointercancel'].forEach(e => c.addEventListener(e, () => { if (S.hold) S.me = performance.now(); S.hold = 0; }));
  let last = 0;
  function frame(ms) {
    const dt = Math.min(.05, (ms - last) / 1000); last = ms;
    if (S.seen) {
      const r = Math.min(1.5, devicePixelRatio || 1), W = c.clientWidth, H = c.clientHeight;
      if (c.width !== Math.round(W * r) || c.height !== Math.round(H * r)) { c.width = Math.round(W * r); c.height = Math.round(H * r); }
      S.t += dt;
      const auto = ms - S.me > 5000, cyc = S.t % 9.5, want = auto ? (cyc < 3.8 ? ss(cyc, 0, 3.8) : 1 - ss(cyc, 3.8, 9.3)) : S.hold;
      S.b += (want - S.b) * (1 - Math.exp(-dt * (auto ? 6 : 1.15)));
      if (!S.ok) S.e = Math.max(0, 1 - ss(S.t % 19, 1.5, 7.5)); else S.e += (1 - S.e) * dt * 2;
      g.setTransform(r, 0, 0, r, 0, 0); g.clearRect(0, 0, W, H);
      const x = W / 2, y = H * .46, M = Math.min(W * .47, H * .47);
      g.globalCompositeOperation = 'lighter';
      for (let i = 0; i < 9; i++) {
        const q = M * (.16 + .84 * S.b) * (.26 + i * .092), a = .34 * (1 - i / 9.8);
        g.beginPath();
        for (let k = 0; k <= 160; k++) { const th = k / 160 * 2 * Math.PI, w = 1 + .018 * Math.sin(th * 5 + ms / 1700 + i) + .012 * Math.sin(th * 9 - ms / 1300 + i * 2); g.lineTo(x + Math.cos(th) * q * w, y + Math.sin(th) * q * w); }
        g.strokeStyle = `rgba(172,198,248,${a * 1.35})`; g.lineWidth = 1.4; g.stroke();
      }
      const fl = 1 + .05 * Math.sin(ms / 170) + .04 * Math.sin(ms / 97), R = Math.min(120, M * .42) * fl, h = g.createRadialGradient(x, y, 0, x, y, R);
      h.addColorStop(0, `rgba(255,236,190,${S.e})`); h.addColorStop(.10, `rgba(255,186,96,${.95 * S.e})`); h.addColorStop(.34, `rgba(236,110,40,${.34 * S.e})`); h.addColorStop(1, 'rgba(200,70,20,0)');
      g.fillStyle = h; g.beginPath(); g.arc(x, y, R, 0, 7); g.fill();
      g.globalCompositeOperation = 'source-over';
    }
    if (!calm) requestAnimationFrame(frame);
  }
  new IntersectionObserver(([e]) => { S.seen = e.isIntersecting; if (calm && S.seen) frame(0); }).observe(c);
  frame(0);
})();

// ---- the pseudocode
(function () {
  const c = $('#src code'), t = c.textContent, e = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
  c.innerHTML = e(t).replace(/(#.*$)|("""[\s\S]*?"""|"[^"\n]*")|\b(def|for|in|if|else|return|while|not|True|False)\b|\b(KINDS|STYLES|WAYS|TONES|SOUNDS)\b/gm, (m, a, b, k, n) => a ? `<span class="cm">${a}</span>` : b ? `<span class="st">${b}</span>` : k ? `<span class="kw">${k}</span>` : `<span class="nm">${n}</span>`);
  const b = $('#copy');
  b.onclick = async () => { try { await navigator.clipboard.writeText(t); b.textContent = 'Copied'; } catch (x) { b.textContent = 'Select it to copy'; } setTimeout(() => b.textContent = 'Copy', 1800); };
})();
addEventListener('pagehide', hush);
