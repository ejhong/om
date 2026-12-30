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

// ---- The horizon is home. The light keeps moving after the voice falls quiet.
(function () {
  const host = document.getElementById('om-first-listen');
  const canvas=host.querySelector('canvas'), g=canvas.getContext('2d'), hear=host.querySelector('.od-hear'), shape=host.querySelector('.od-show'), label=host.querySelector('.od-label'), info=host.querySelector('.od-announce');
  let width=0,height=0,scale=1,marker=null,quiet=false,ran=false,playing=false,seq=0;
  const options={shape:false};
  const scene=document.createElement('canvas'),sky=scene.getContext('2d');
  function landscape(){
    const w=width,h=height,H=Math.round(h*.616);
    scene.width=canvas.width;scene.height=canvas.height;sky.setTransform(scale,0,0,scale,0,0);
    let seed=8764;
    const rand=()=>{seed=(1664525*seed+1013904223)>>>0;return seed/4294967296};
    const lin=sky.createLinearGradient(0,0,0,h);
    for(const [t,c] of [[0,'#091329'],[.19,'#172746'],[.34,'#3d4462'],[.46,'#8d6879'],[.54,'#d2917a'],[.615,'#ffd192'],[.62,'#d89572'],[.68,'#986474'],[.78,'#39344d'],[.89,'#12172b'],[1,'#070d18']])lin.addColorStop(t,c);
    sky.fillStyle=lin;sky.fillRect(0,0,w,h);
    for(let i=0;i<w*.82;i++){
      let x=rand()*w,y=rand()*.45*h,r=.15+rand()**5*.92;
      sky.fillStyle='rgba(255,238,207,'+(.95*rand()*(1-y/(h*.45)))+')';sky.beginPath();sky.arc(x,y,r,0,Math.PI*2);sky.fill()
    }
    function lamp(x,y,r,a){
      const l=sky.createRadialGradient(x,y,0,x,y,r);
      l.addColorStop(0,'rgba(255,244,181,'+a+')');l.addColorStop(.3,'rgba(255,179,91,'+a*.6+')');l.addColorStop(1,'rgba(255,146,77,0)');
      sky.fillStyle=l;sky.fillRect(x-r,y-r,2*r,2*r)
    }
    let sx=w*.5,sy=H-h*.044;
    lamp(sx,H,h*.32,.68);lamp(sx,sy,h*.108,.94);
    for(let j=0;j<4;j++) {
      sky.beginPath();sky.moveTo(0,H);let y0=0;
      for(let x=0;x<=w+1;x+=.7){
        const q=x/w,u=Math.abs(2*q-1);
        y0=.937*y0+(rand()-.5)*.95;
        const hills=(.85+.2*Math.cos(25*q+1.4*j)+.1*Math.sin(59*q+3*j)+.05*Math.sin(100*q+j))*(.038+j*.017)*h;
        const y=Math.max(0,(u-0.11*j)*hills+y0*(u+.08)+1.1*(3-j)+3*Math.sin(q*12-j)*u);
        sky.lineTo(x,H-y)
      }
      sky.lineTo(w,H);sky.closePath();
      sky.fillStyle=['#86556655','#65435b83','#34344ca8','#1a233be6'][j];sky.fill()
    }
    sky.fillStyle='#ffe2af';sky.fillRect(0,H,w,.6);
    sky.beginPath();sky.arc(sx,sy,h*.024,0,Math.PI*2);sky.fillStyle='#fff8d6';sky.fill();
    lamp(sx,H+5,h*.148,.52);
    for(let i=0;i<Math.floor(w*21);i++){
      const t=rand()**1.65,x=rand()*w,y=H+1+t*(h-H),l=(.6+rand()**3*22)*(.46+t*1.9);
      sky.fillStyle=rand()>.48?'#211d3540':'#fff2ce36';sky.globalAlpha=(.15+.75*rand())*(1-t);
      sky.fillRect(x,y,l,.29+rand()*t*.8)
    }
    for(let i=0;i<800;i++){
      const v=rand()**2, y=H+1+v*h*.221, l=(.2+rand()**2)*(5+v*19),x=sx+(rand()+rand()+rand()-1.5)*(10+v*48);
      sky.fillStyle=i%2?'#ffe8ac':'#fffbd6';sky.globalAlpha=(1-v)**2*rand()*.9;
      sky.fillRect(x-l/2,y,l,.18+rand()*.83)
    }
    sky.globalAlpha=1;
    const pixels=sky.getImageData(0,0,scene.width,scene.height);
    for(let i=0;i<pixels.data.length;i+=4){
      const d=(rand()+rand()-1)*7;
      for(let k=0;k<3;k++)pixels.data[i+k]+=d;
    }
    sky.putImageData(pixels,0,0);
  }
  function draw(){
    const w=width,h=height,H=Math.round(h*.616);
    if(!w||!h)return;
    g.setTransform(scale,0,0,scale,0,0);
    g.drawImage(scene,0,0,w,h);
    const at=u=>.077*w+.846*w*(u-.5)/8,curve=u=>H-.084*h*bend(u);
    if(options.shape){
      function stroke(a,b,dashes,weight,color){
        g.beginPath();g.setLineDash(dashes);
        for(let i=0;i<=160;i++){const v=mix(a,b,i/160);g.lineTo(at(v),curve(v))}
        g.strokeStyle=color;g.lineWidth=weight;g.lineCap='round';g.stroke();g.setLineDash([])
      }
      g.save();
      g.shadowColor='#191528bc';g.shadowBlur=4;g.shadowOffsetY=1;
      stroke(.5,3.5,[],1.7,'#fff4d8');stroke(3.56,8.5,[.6,5.1],1.75,'#fff4d8');
      g.font='italic 16px Georgia,serif';g.textAlign='center';g.fillStyle='#fff0ce';
      g.fillText('Voice',at(2),h*.788);g.fillText('Silence',at(6),h*.788);
      g.restore()
    }
    if(marker!==null){
      // Catch the light in the water while the note moves across the lake.
      g.save();
      g.fillStyle='#ffedb0';
      for(let i=1;i<=86;i++){
        const v=i/86, phase=i*19+marker*3;
        g.globalAlpha=.62*(1-v)*(.5+.5*Math.sin(phase));
        g.fillRect(w/2+Math.sin(i*37+marker)*v*27-6,H+v*h*.178,5+8*Math.cos(phase),.9)
      }
      g.restore();
      const x=at(marker),y=curve(marker),rad=options.shape?13:24;
      const sheen=g.createRadialGradient(x,y,0,x,y,rad);
      sheen.addColorStop(0,'#ffe7bcd9');sheen.addColorStop(.25,'#ffbe6c88');sheen.addColorStop(1,'#ffd99900');
      g.fillStyle=sheen;g.fillRect(x-rad,y-rad,2*rad,2*rad);
      g.fillStyle='#fff8cf';g.beginPath();g.arc(x,y,options.shape?4:3.7,0,Math.PI*2);g.fill();
      for(let i=0;i<18;i++){const j=i/18;g.globalAlpha=.5*(1-j);g.fillRect(x+Math.cos(i*23+marker)*5-2,y+9+j*33,3+j*6,.95)}
      g.globalAlpha=1
    }
  }
  function layout(){
    if (width===canvas.clientWidth && height===canvas.clientHeight && canvas.width) return;
    width=canvas.clientWidth;height=canvas.clientHeight;scale=Math.min(2,window.devicePixelRatio||1,3200/width);
    if(!width||!height)return;
    canvas.width=width*scale;canvas.height=height*scale;landscape();draw()
  }
  function render(){
    shape.setAttribute('aria-pressed',String(options.shape));
    shape.textContent=options.shape?'Hide the shape':'Show the shape';
    label.textContent=playing?(quiet?'Stop · silence':'Stop'):ran?'Listen again':'Hear one OM';
    hear.classList.toggle('od-playing',playing);draw()
  }
  layout();
  new ResizeObserver(layout).observe(canvas);
  shape.addEventListener('click',()=>{
    options.shape=!options.shape; render();
  });
  function finish(complete){
    playing=false;marker=null;quiet=false;ran=ran||!!complete;
    info.textContent=complete?'OM complete.':'Stopped.';render()
  }
  hear.addEventListener('click',async()=>{
    if(playing){seq++;hush();finish(false);return}
    const turn=++seq;
    playing=true;info.textContent='The voice begins.';render();
    try{
      await ac().resume();
      if(turn!==seq)return;
      await sing({kind:0,plan:[1,0,1,0],depth:8,T:11,on:u=>{
        if(turn!==seq)return;
        marker=calm?null:u;
        if(u>=3.5&&!quiet){quiet=true;render();info.textContent='The voice has ended. The shape continues.'}
        draw()
      },done:complete=>{if(seq===turn)finish(complete)}})
    }catch(e){if(seq!==turn)return;hush();finish(false);label.textContent='Retry audio';info.textContent='Unable to play. Check the connection and try again.'}
  });
  document.addEventListener('visibilitychange',()=>{if(document.hidden&&playing){seq++;hush();finish(false)}});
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
