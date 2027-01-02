'use strict';
// The bag: what the breath out built, turned inside out, upside down and back to front on one breath in.
// It carries the bend's own line, at the bend's own scale. The turn sends every point to the opposite point,
// so the line ends exactly as the bend's way back. Without WebGL, or with motion reduced, the still picture stays.
(function () {
  const f = document.querySelector('#bag .st'), still = f && f.firstElementChild;
  if (!f || matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  const PI = Math.PI, INK = '#2a2622', PAPER = '#faf7f2';
  const clamp = (x, a = 0, b = 1) => Math.max(a, Math.min(b, x)), mix = (a, b, t) => a + (b - a) * t, ss = (x, a, b) => (x = clamp((x - a) / (b - a)), x * x * (3 - 2 * x));

  // ---- the line, as in the bend: semitones from home at place u, 1 to 4 for A U M N
  const BEND = [-1.4, 0, .4, 0], TAN = [0, 1.12 / 1.8, 0, 0], SX = .4024, SY = .46;
  const bend = u => {
    if (u < .7) return BEND[0] * (1 - (1 - clamp((u - .64) / .06)) ** 2);  // it starts on home and falls at once; here, where the bag has room for it
    const x = clamp(u - 1, 0, 3), i = Math.min(2, Math.floor(x)), t = x - i;
    return mix(BEND[i], BEND[i + 1], t * t * (3 - 2 * t)) + TAN[i] * t * (1 - t) ** 2 - TAN[i + 1] * t * t * (1 - t);
  };

  // ---- the bag at rest: rings from its mouth to its back, in units of its radius, seen a little from the mouth's side
  const N = 96, M = 72, NECK = .29, SN = .11, X0 = [], R0 = [], G = new Float32Array(4 * N), THRU = new Float32Array(N), C = Math.cos(.34), S = Math.sin(.34);
  for (let i = 0; i < N; i++) {
    const s = i / (N - 1), t = 1 - s / SN, a = mix(Math.asin(NECK), PI, (s - SN) / (1 - SN));
    X0.push(-1.14 * (t > 0 ? Math.sqrt(1 - NECK * NECK) : Math.cos(a)) - .28 * Math.max(0, t)); R0.push(t > 0 ? NECK + .16 * t ** 1.5 : Math.sin(a));
  }
  for (let k = 0; k < 14; k++) for (let i = 1; i < 30; i++) for (const x of [X0, R0]) x[i] = (x[i - 1] + 2 * x[i] + x[i + 1]) / 4;
  const XN = X0[Math.ceil(SN * (N - 1))], XE = X0[N - 1];
  // each ring's place, radius, twist and gathers, for a turn (0 full, 1 inside out), a fill, a tug at the back and a half twist there, which the mouth resists:
  // the back goes first, narrows through the mouth and fills again on the other side
  function rings(turn, fill, tug, twist) {
    let lo = 9, hi = -9;
    for (let i = 0; i < N; i++) {
      const s = i / (N - 1), p = ss(turn * 2.05 - (1 - s), 0, 1.05), nar = ss(p, .02, .34) * (1 - ss(p, .46, .95)), e = 1 - fill, d = tug * ss(s, .78, 1) ** 2, x = (X0[i] - XN) * Math.cos(PI * p) * mix(1, .86, e);
      const wring = twist * (1 - ss(p, 0, .5)), r = mix(R0[i], Math.min(R0[i], .22 - .05 * s), nar) * mix(1, .4 + .1 * Math.sin(s * 9), e) * (1 - Math.min(.5, d * 1.2) * ss(s, .86, 1)) * (1 - .13 * wring * Math.sin(PI * clamp(s)) ** 2);
      THRU[i] = p;
      G.set([x - d, r, PI * (1 - (1 - p) * (1 - twist * ss(s, .12, .96))), Math.max(ss(1 - r, .16, .95) * mix(1, .5, ss(s, .7, 1) * (1 - nar) * fill), .36 * wring * ss(s, .2, .75))], 4 * i);
      if (s >= SN) { lo = Math.min(lo, x); hi = Math.max(hi, x); }
    }
    const c = (XN + XE) / 2 * Math.cos(PI * turn) - (lo + hi) / 2;  // it stays in the middle; its mouth does the traveling
    for (let i = 0; i < N; i++) G[4 * i] += c;
  }
  // a printed point, s along the bag and h around it: its place in the picture, how far through it is, and which side it's on
  const at = (s, h) => {
    const x = clamp(s) * (N - 1), i = Math.min(N - 2, Math.floor(x)), g = k => mix(G[4 * i + k], G[4 * i + 4 + k], x - i), r = g(1), a = h + g(2), z = r * Math.cos(a);
    return [g(0) * C + z * S, r * Math.sin(a), mix(THRU[i], THRU[i + 1], x - i), z, g(2) / PI];
  };
  const step = (s, h) => { const o = at(s, h), a = at(s + .004, h), b = at(s, h + .02); return [a[0] - o[0], a[1] - o[1], b[0] - o[0], b[1] - o[1], o]; };
  const pin = (x, y) => {  // the point on its near side, at rest, that falls at x, y in the picture
    let a = .12, b = .985, r;
    for (let k = 0; k < 40; k++) {
      const m = (a + b) / 2, q = m * (N - 1), i = Math.min(N - 2, Math.floor(q));
      r = mix(R0[i], R0[i + 1], q - i);
      mix(X0[i], X0[i + 1], q - i) * C + Math.sqrt(Math.max(0, r * r - y * y)) * S < x ? a = m : b = m;
    }
    return [a, Math.asin(clamp(y / r, -1, 1))];
  };
  rings(0, 1, 0, 0);
  const LINE = Array.from({ length: 157 }, (_, i) => { const u = i < 16 ? .64 + .06 * i / 16 : mix(.7, 4.45, (i - 16) / 140); return [...pin((u - 2.5) * SX, bend(u) * SY), u]; });
  const MARK = [...'AUMN'].flatMap((c, i) => [[0, 0], [[.035, .3], [-.13, .13], [0, .15], [.02, .15]][i]].map(([x, y], k) => {
    const p = pin((i - 1.5) * SX + x, BEND[i] * SY + y), [a, b, d, e] = step(...p), q = a * e - b * d;
    return { u: i + 1, c: k && SIGN[i] + c, p, inv: [e / q, -b / q, -d / q, a / q] };
  }));

  // ---- the hand: a right hand, palm up, fingertips at the origin, arm to the left. Each finger's joints, open then closed, and how thick
  const HAND = [
    [[-.86, -.03, .12], [-.66, .02, .31], [-.49, .08, .44], [-.34, .13, .54], [-.86, -.03, .12], [-.58, .07, .24], [-.29, .10, .16], [-.02, .03, .035], [.090, .076, .062, .044]],
    [[-.50, -.09, .16], [-.23, -.05, .22], [-.05, 0, .25], [.10, .05, .26], [-.50, -.09, .16], [-.26, -.14, .17], [-.10, -.08, .085], [-.005, -.015, .025], [.066, .056, .049, .038]],
    [[-.47, -.11, .055], [-.18, -.08, .07], [.01, -.03, .08], [.17, .02, .08], [-.47, -.11, .055], [-.23, -.18, .05], [-.085, -.10, .02], [.005, -.02, .005], [.068, .057, .049, .038]],
    [[-.49, -.105, -.05], [-.21, -.07, -.08], [-.03, -.02, -.11], [.12, .03, -.12], [-.49, -.105, -.05], [-.25, -.165, -.07], [-.095, -.095, -.04], [-.005, -.02, -.015], [.065, .054, .047, .037]],
    [[-.55, -.08, -.15], [-.32, -.04, -.21], [-.17, .01, -.26], [-.05, .05, -.29], [-.55, -.08, -.15], [-.33, -.12, -.17], [-.15, -.075, -.10], [-.03, -.012, -.035], [.057, .048, .042, .033]]];
  const PALM = [[-.99, .05, -.52, .15, .095, .074], [-.99, .01, -.49, .05, .095, .078], [-.99, -.03, -.51, -.05, .095, .075], [-.99, -.06, -.57, -.14, .09, .068], [-1.02, .05, -1.4, .03, .092, .10], [-1.02, -.05, -1.4, -.03, .092, .10], [-1.02, 0, -1.5, 0, .10, .108], [-1.5, 0, -3, 0, .108, .15], [-1.5, 0, -3, 0, .108, .15]];
  const HS = .9, HA = new Float32Array(96), HB = new Float32Array(96);
  function pose(tx, ty, grip, wrist) {  // every part's place in the picture, the far ones first
    const c = Math.cos(wrist), s = Math.sin(wrist), put = ([x, y, z]) => [tx + HS * (x * C + (y * s + z * c) * S), ty + HS * (y * c - z * s), y * s + z * c];
    const cap = (a, b, r, q, t, v) => [[a[0], a[1], b[0], b[1]], [r * HS, q * HS, t, v]], z = put([-.5, -.09, 0])[2];
    const gs = HAND.map(h => { const j = [0, 1, 2, 3].map(i => put(h[i].map((v, k) => mix(v, h[i + 4][k], grip)))); return [j[1][2], [0, 1, 2].map(i => cap(j[i], j[i + 1], h[8][i], h[8][i + 1], i / 3, (i + 1) / 3))]; });
    const P = PALM.map(([x, y, X, Z, r, q], i) => cap(put([x, -.08, y]), put([X, i < 4 ? -.09 : -.11, Z]), r, q, i && !(i % 3) ? 2 : 1, 1));
    for (const k of [2, 1, 0]) gs.push([z - k * 1e-4, P.slice(k * 3, k * 3 + 3)]);  // the arm runs on into the palm
    gs.sort((a, b) => a[0] - b[0]).forEach(([, g], i) => g.forEach(([a, b], k) => { HA.set(a, 12 * i + 4 * k); HB.set(b, 12 * i + 4 * k); }));
  }

  // ---- the light: the film is cool outside and red inside, and darker where it's seen edge-on; the hand is soft shapes in an ink wash
  const cv = document.createElement('canvas'), ov = document.createElement('canvas'), g = ov.getContext('2d');
  let gl, film, hand, W = 0, H = 0, K = 1, D = 1, half = 0;
  function light() {
    gl = cv.getContext('webgl', { antialias: true });
    if (!gl) return;
    const prog = (v, w) => {
      const p = gl.createProgram(), c = {};
      [[gl.VERTEX_SHADER, 'attribute vec2 a;uniform vec4 V;' + v], [gl.FRAGMENT_SHADER, w]].forEach(([t, s]) => { const o = gl.createShader(t); gl.shaderSource(o, 'precision highp float;' + s); gl.compileShader(o); gl.attachShader(p, o); });
      gl.bindAttribLocation(p, 0, 'a'); gl.linkProgram(p);
      return gl.getProgramParameter(p, gl.LINK_STATUS) && (n => n ? c[n] ||= gl.getUniformLocation(p, n) : gl.useProgram(p));
    };
    film = prog(`uniform vec4 G[${N}];varying vec3 n;
vec3 P(float i,float h){vec4 q=G[int(clamp(i,0.,${N - 1}.)+.5)];float t=h-q.z,k=1.+q.w*(.085*cos(13.*t+1.3*sin(2.*t)+i*.035)+.05*cos(7.*t+2.-i*.03));return vec3(q.x,q.y*k*sin(h),q.y*k*cos(h));}
vec3 E(vec3 p){return vec3(p.x*V.x+p.z*V.y,p.y,p.z*V.x-p.x*V.y);}
void main(){n=E(cross(P(a.x+1.,a.y)-P(a.x-1.,a.y),P(a.x,a.y+.05)-P(a.x,a.y-.05)));gl_Position=vec4(E(P(a.x,a.y)).xy*V.zw+vec2(0.,.078),0.,1.);}`,
    `varying vec3 n;uniform float F;
void main(){vec3 k=normalize(n);bool o=k.z>0.;if(!o)k=-k;float e=pow(1.-k.z,2.4);vec3 L=normalize(vec3(-.45,.75,.62));
 float d=.5+.5*dot(k,L),h=max(dot(k,normalize(L+vec3(0.,0.,1.))),0.),s=pow(h,60.)*mix(.12,.7,F);
 vec3 c=o?mix(vec3(.58,.70,.77),vec3(.10,.21,.32),e):mix(vec3(.95,.68,.32),vec3(.66,.31,.06),e);c=c*(.72+.44*d)+.06*pow(h,12.);
 float l=mix(o?mix(.20,.42,F):mix(.17,.62,F),mix(.6,.95,F),e);gl_FragColor=vec4(c*l*(1.-s)+vec3(1.,.99,.97)*s,l*(1.-s)+s);}`);
    hand = prog('varying vec2 p;void main(){p=a;gl_Position=vec4(a*V.zw+vec2(0.,.078),0.,1.);}',
    `varying vec2 p;uniform vec4 A[24];uniform vec4 B[24];uniform vec3 T;
void main(){vec4 o=vec4(0.);vec3 L=normalize(vec3(-.35,.8,.6)),n=vec3(0.);float w=0.,t=0.,f=length(p-T.xy),so=mix(.006,.07,smoothstep(.8,2.2,f));
 for(int i=0;i<8;i++){
  for(int j=0;j<3;j++){vec4 s=A[i*3+j],q=B[i*3+j];vec2 b=s.zw-s.xy,r=p-s.xy;float h=clamp(dot(r,b)/max(dot(b,b),1e-5),0.,1.),R=mix(q.x,q.y,h);
   vec2 v=(r-b*h)/R;float l=length(v),k=exp((1.-l)*R*46.);n+=k*vec3(v,sqrt(max(0.,1.-min(l*l,1.))));t+=k*min(1.,mix(q.z,q.w,h));w+=k;}
  if(B[i*3].z>1.5)continue;
  t/=w;n=normalize(n/w+vec3(0.,0.,1e-3));float a=smoothstep(so,-so,-log(w)/46.)*smoothstep(.02,.3,t),e=pow(1.-n.z,1.5)*smoothstep(.1,.5,t),d=.5+.5*dot(n,L);
  vec3 c=mix(mix(vec3(.17,.13,.12),vec3(.80,.73,.67),pow(d,1.25)),vec3(.13,.10,.10),.62*e);o=vec4(c*a,a)+o*(1.-a);n=vec3(0.);w=0.;t=0.;}
 gl_FragColor=o*T.z*smoothstep(2.6,1.3,f)*smoothstep(-1.75,-1.2,p.x);}`);
    if (!film || !hand) return;
    const va = [], ix = [], quad = (i, j) => { const a = i * (M + 1) + j, b = a + M + 1; ix.push(a, b, a + 1, a + 1, b, b + 1); };
    for (let i = 0; i < N; i++) for (let j = 0; j <= M; j++) va.push(i, (j / M * 2 + .5) * PI);
    for (let i = 0; i < N - 1; i++) for (let j = 0; j < M / 2; j++) quad(i, j);  // the far half, from the mouth in
    half = ix.length;
    for (let i = N - 2; i >= 0; i--) for (let j = M / 2; j < M; j++) quad(i, j);  // then the near half, from the inside out
    const buf = (t, d) => { const b = gl.createBuffer(); gl.bindBuffer(t, b); gl.bufferData(t, d, gl.STATIC_DRAW); return b; };
    film.b = buf(gl.ARRAY_BUFFER, new Float32Array(va)); hand.b = buf(gl.ARRAY_BUFFER, new Float32Array([-2, -.5, 2, -.5, -2, .5, 2, .5])); buf(gl.ELEMENT_ARRAY_BUFFER, new Uint16Array(ix));
    gl.enable(gl.BLEND); gl.blendFunc(gl.ONE, gl.ONE_MINUS_SRC_ALPHA); gl.enableVertexAttribArray(0);
    return true;
  }

  function draw({ turn, fill, tug, twist, reach, grip, ink, drawn, press, inn, show }) {
    if (W !== f.clientWidth) {
      W = f.clientWidth; H = f.clientHeight; K = W / 350; D = Math.min(3, devicePixelRatio || 1);
      [[cv, Math.min(2, D)], [ov, D]].forEach(([c, d]) => { c.width = Math.round(W * d); c.height = Math.round(H * d); });
      gl.viewport(0, 0, cv.width, cv.height);
    }
    const use = p => { p(); gl.bindBuffer(gl.ARRAY_BUFFER, p.b); gl.vertexAttribPointer(0, 2, gl.FLOAT, false, 0, 0); gl.uniform4f(p('V'), C, S, 200 * K / W, 200 * K / H); };
    const side = F => { use(film); gl.uniform4fv(film('G'), G); gl.uniform1f(film('F'), F); gl.drawElements(gl.TRIANGLES, half, gl.UNSIGNED_SHORT, F * half * 2); };
    f.style.opacity = show;
    rings(turn, fill, tug, twist);
    gl.clear(gl.COLOR_BUFFER_BIT);
    side(0);
    if (ink > 0) {
      const [x, y] = at(1, 0), tx = mix(-2.3, x, reach);
      pose(tx, y, grip, .95 + G[4 * N - 2]);  // the wrist turns the back of the film
      use(hand); gl.uniform4fv(hand('A'), HA); gl.uniform4fv(hand('B'), HB); gl.uniform3f(hand('T'), tx, y, ink); gl.drawArrays(gl.TRIANGLE_STRIP, 0, 4);
    }
    side(1);

    // its shadow; then what's printed on it, fainter where the film covers it. The way back makes no sound: past the neck the line is dots, the circles are open and the letters are gone
    const px = 100 * K, X = q => W / 2 + q[0] * px, Y = q => H * .461 - q[1] * px, see = q => mix(.78, 1, ss(q[3], -.12, .12)) * (1 - .5 * ss(q[2], .03, .2) * (1 - ss(q[2], .42, .6)));
    let lo = 9, hi = -9, big = 0, run = 0;
    for (let i = 0; i < N; i++) { const x = G[4 * i], r = G[4 * i + 1]; lo = Math.min(lo, x - r * .4); hi = Math.max(hi, x + r * .4); big = Math.max(big, r); }
    g.setTransform(D, 0, 0, D, 0, 0); g.clearRect(0, 0, W, H);
    g.save(); g.translate(W / 2 + (lo + hi) / 2 * px, H - 25 * K); g.scale((hi - lo) / 2, .1);
    const gr = g.createRadialGradient(0, 0, 0, 0, 0, px);
    [[0, .1 + .1 * big], [.55, .04 + .03 * big], [1, 0]].forEach(([a, b]) => gr.addColorStop(a, `rgba(70,52,36,${b})`));
    g.fillStyle = gr; g.fillRect(-px, -px, 2 * px, 2 * px); g.restore();
    g.strokeStyle = g.fillStyle = INK; g.lineWidth = 1.9 * K;
    for (let i = 0; i < 156 && LINE[i][2] <= drawn; i++) {
      const [s, h, u] = LINE[i], [t, k, v] = LINE[i + 1], a = at(s, h), b = at(t, k), q = u > 3.5 ? 1 : ss(a[2], .42, .6), dx = X(b) - X(a), dy = Y(b) - Y(a), l = 1 + .4 / (Math.hypot(dx, dy) || 1);
      if (q < 1) { g.globalAlpha = see(a) * (1 - q); g.beginPath(); g.moveTo(X(a), Y(a)); g.lineTo(X(a) + dx * l, Y(a) + dy * l); g.stroke(); }
      run += Math.hypot((v - u) * 40.24, (bend(v) - bend(u)) * 46);
      if (run >= 5) { run -= 5; g.globalAlpha = see(a) * q; g.beginPath(); g.arc(X(a), Y(a), .95 * K, 0, 7); g.fill(); }
    }
    const type = (z, i = '') => { g.font = `${i}${z * K}px 'Sorts Mill Goudy','Iowan Old Style',Georgia,serif`; };
    g.textAlign = 'center'; type(16); [['press', press], ['breathe in', inn]].forEach(([w, a]) => { g.globalAlpha = .5 * a; g.fillText(w, W / 2, H - 4 * K); });
    g.textBaseline = 'middle'; type(18, 'italic '); g.lineWidth = 1.5 * K;
    for (const { u, c, p, inv: [i, j, k, l] } of MARK) {
      if (u > drawn) break;
      const [a, b, m, n, q] = step(...p);  // it's printed, so it bends with the film
      g.setTransform(D, 0, 0, D, D * X(q), D * Y(q)); g.transform(a * i + m * j, -(b * i + n * j), -(a * k + m * l), b * k + n * l, 0, 0);
      g.globalAlpha = see(q) * ss(drawn - u, 0, .25) * (c ? (1 - ss(q[2], .06, .4)) * (1 - ss(q[4] - q[2], .3, .62)) : 1); g.fillStyle = c || (u < 4 && q[2] < .5) ? INK : PAPER;
      if (c) g.fillText(c, 0, 0); else { g.beginPath(); g.arc(0, 0, 4 * K, 0, 7); g.fill(); g.stroke(); }
    }
    g.globalAlpha = 1; g.textBaseline = 'alphabetic';
  }

  // ---- one round, in seconds: the breath out fills it, A U M and then N; a hand takes hold of the back; a press turns the hand upside down; then at once the pull, one breath in; a long rest
  const T = 15.2, REST = 13.4;
  const show = f.show = t => {
    const w = clamp((t - 6.45) / 5.1), b = w * w * 1.05 / (w + .05), press = ss(t, 5.3, 6.8), hold = ss(t, 4.6, 5.15), away = ss(t, 11.6, 12.7);
    draw({
      turn: b + .05 * press * (1 - b), fill: mix(.12, 1, ss(t, 0, 3.5)), tug: .05 * ss(t, 4.9, 5.4) * (1 - ss(t, 6.8, 7.8)), twist: press,
      reach: .88 * ss(t, 3.8, 4.9) + .12 * hold - .17 * away, grip: hold * (1 - .7 * away), ink: .84 * ss(t, 3.8, 4.3) * (1 - ss(t, 11.7, 12.7)),
      drawn: t < .4 ? 0 : t < 3.3 ? mix(.7, 3.5, (t - .4) / 2.9) : mix(3.5, 4.45, clamp((t - 3.3) / .6)), press: ss(t, 5.2, 5.6) * (1 - ss(t, 6.45, 6.7)), inn: ss(t, 6.7, 7.1) * (1 - ss(t, 11, 12)), show: ss(t, 0, .5) * (1 - ss(t, T - .6, T))
    });
  };

  // ---- it plays twice when it comes into view and rests inside out; a press holds it, or plays it again
  let t = .5, left = 2, last = 0, on = false, seen = false, held = false;
  const go = () => { if (!on && seen && !held && left > 0) { on = true; last = performance.now(); requestAnimationFrame(tick); } };
  const tick = now => {
    on = false;
    t += clamp((now - last) / 1000, 0, .05); last = now;
    if (t >= T) { t -= T; left--; }
    if (left < 2 && t >= REST) { t = REST; left = 0; }
    show(t);
    if (seen && !held && left > 0) { on = true; requestAnimationFrame(tick); }
  };
  const start = () => {
    if (!light()) return;
    f.replaceChildren(cv, ov); f.tabIndex = 0; f.setAttribute('role', 'button');
    f.setAttribute('aria-label', 'A bag fills on the breath out, with the line of the voice printed on it: A, U, M, N. A hand inside takes hold of the back. A press turns the hand upside down, and at once it draws the back out through the opening, on one breath in. The bag turns inside out and upside down, and the line on it is now the way back. Press to hold it, or to play it again.');
    f.onclick = () => { if (left < 1) { t = 0; left = 1; held = false; } else held = !held; go(); };
    f.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); f.click(); } };
    cv.addEventListener('webglcontextlost', () => { left = 0; f.style.opacity = 1; f.onclick = null; f.replaceChildren(...still ? [still] : []); });
    document.fonts.load("italic 18px 'Sorts Mill Goudy'").finally(() => on || show(t));
    new IntersectionObserver(([e]) => { seen = e.intersectionRatio > .45; go(); }, { threshold: [0, .5] }).observe(f);
    addEventListener('resize', () => on || show(t));
  };
  new IntersectionObserver(([e], o) => { if (e.isIntersecting) { o.disconnect(); start(); } }, { rootMargin: '600px' }).observe(f);
})();
