'use strict';
// One breath draws the yin-yang. A circle, half black and half white, is given a half-turn at its core, less and less toward the rim:
// what it becomes is Lai Zhide's drawing of about 1600. Every edition cut it again: the line is within 1.5% of the radius of this one in the
// print in the row of symbols, within 10% in the book of 1611, and in both the straight line between the halves is still there.
// Each note rolls up a pair of curls where black meets white, and the way back unrolls them, last note first.
// Without WebGL 2 the still picture stays.
(function () {
  const f = document.querySelector('#turn .st'), still = f && f.querySelector('img'), b = f && f.querySelector('.dot');
  if (!f) return;
  const PI = Math.PI, slow = matchMedia('(prefers-reduced-motion: reduce)').matches, T = 11;
  const clamp = (x, a = 0, b = 1) => Math.max(a, Math.min(b, x)), ss = (x, a, b) => (x = clamp((x - a) / (b - a)), x * x * (3 - 2 * x)), sm = (x, a, b) => (x = clamp((x - a) / (b - a)), x * x * x * (x * (6 * x - 15) + 10));
  const cv = document.createElement('canvas'), g = cv.getContext('webgl2', { antialias: false, alpha: true, powerPreference: 'low-power' });
  const sound = (on, done) => sing({ kind: ONE, plan: BASE, depth: 8, T, on, done });
  if (!g) { press(b, 0, off => sound(() => {}, off)); return; }

  const FS = `#version 300 es
precision highp float; uniform float R,A,M,S,C,E,T,L; uniform vec4 N; out vec4 o;
const float PI=3.14159265,R0=.28;
float h(vec2 p){vec3 q=fract(vec3(p.xyx)*.1031);q+=dot(q,q.yzx+33.33);return fract((q.x+q.y)*q.z);}
float n(vec2 p){vec2 i=floor(p),f=fract(p);f=f*f*f*(f*(f*6.-15.)+10.);return mix(mix(h(i),h(i+vec2(1,0)),f.x),mix(h(i+vec2(0,1)),h(i+vec2(1,1)),f.x),f.y);}
float fb(vec2 p){float a=.5,s=0.;mat2 m=mat2(.8,.6,-.6,.8);for(int i=0;i<5;i++){s+=a*n(p);p=m*p*2.03+17.1;a*=.5;}return s;}
float f3(vec2 p){return n(p)*.57+n(p*2.03+11.3)*.29+n(p*4.1+5.7)*.14;}
vec2 curl(vec2 p){const float e=.03;return vec2(f3(p+vec2(0,e))-f3(p-vec2(0,e)),f3(p-vec2(e,0))-f3(p+vec2(e,0)))/(2.*e);}
vec2 rot(vec2 p,float a){float c=cos(a),s=sin(a);return vec2(c*p.x-s*p.y,s*p.x+c*p.y);}
void main(){
  float u=1./(.478*R); vec2 p=(gl_FragCoord.xy-.5*R)*u; float r=length(p); if(r>1.04){o=vec4(0);return;}   // u: one pixel, the circle's radius being 1
  float ph=atan(p.y,p.x),grain=fb(p*140.); vec2 di=p/max(r,1e-5);
  float ro=r+.0032*(fb(di*6.+20.)-.5)*2.+.0012*(n(p*70.)-.5)*2.;                               // the hand's own rim
  const float SP[4]=float[4](.83,.645,.45,.245),RH[4]=float[4](.098,.116,.130,.104),GM[4]=float[4](4.3,4.7,4.9,4.2),wt[4]=float[4](.46,.24,.17,.13);
  float in_=smoothstep(1.,.93,r)*smoothstep(C*.7,C+.10,r),d=0.,e0=0.,edge=0.; vec2 q=p;
  vec2 fine=.0042*vec2(n(p*38.)-.5,n(p*38.+7.)-.5)*2.+.0020*vec2(n(p*130.)-.5,n(p*130.+5.)-.5)*2.;     // ink finds the fibers
  for(int i=0;i<4;i++){                                                                      // the ink in veils: at rest they lie on one another and are one black; stirred, the thinner ones stray further
    float fi=float(i); vec2 z=p; if(M>0.)z+=M*in_*(.010+.014*fi)*curl(p*3.1+vec2(fi*3.7,T*.07));
    for(int k=3;k>=0;k--){float w=N[k];if(w>0.){float rk=1.-SP[k]*(1.-max(C,.10)),an=PI*.5+PI*A*SP[k]+S;vec2 c0=rk*vec2(cos(an),sin(an));   // the last curl is undone first
      for(int j=0;j<2;j++){vec2 cc=j==0?c0:-c0,e=z-cc;float rh=RH[k]*(1.+.11*fi),x=dot(e,e)/(rh*rh);if(x<12.)z=cc+rot(e,GM[k]*w*(1.+.12*fi)*exp(-x)*in_);}}}
    float s=clamp((1.-length(z))/(1.-R0),0.,1.25); vec2 m=rot(z,-(S+PI*A*s));                 // where this ink was before the turn
    float f=-(m+fine).x,gd=f/max(length(vec2(dFdx(f),dFdy(f))),1e-6),soft=1.1+M*(.2+.9*fi);d+=wt[i]*smoothstep(-soft,soft,gd);edge+=wt[i]*exp(-abs(gd)/1.5)*M;if(i==0){q=m;e0=gd;}
  }
  float ink=d,flow=fb(q*5.5+2.),th=mod(ph-S-PI*.5,2.*PI)/PI,silk=fb(vec2(r*64.,th*6.)),hairs=fb(vec2(r*110.,th*8.2));      // the brush's hairs, along the turn
  d=ink*(.955-.10*(1.-smoothstep(.28,.66,flow))-.16*(silk-.5)*A-.05*(grain-.5))+edge*.05+ink*.045*exp(-max(e0,0.)/6.);
  d*=1.-A*A*A*A*(1.-smoothstep(.03,.46,th))*step(th,1.)*smoothstep(.47,.60,hairs)*.90;         // flying white: the brush runs dry at the tail
  d+=(1.-ink)*.030*smoothstep(.50,.78,flow)*A*in_; d*=1.-smoothstep(1.-1.2*u,1.+1.2*u,ro);      // a little stays in the paper
  float ew=.0062*(.60+.90*fb(di*1.7+40.)),hr=smoothstep(.16,.42,fb(di*(34.+(ro-1.)*60.)+60.)+.20); d=max(d,(1.-smoothstep(ew-.9*u,ew+1.1*u,abs(ro-1.)))*hr*.93);
  float co=r+.0026*(fb(di*3.+80.)-.5)*2.; d*=1.-(1.-smoothstep(C-1.2*u,C+1.2*u,co))*step(.002,C);
  float cw=.0052*(.6+.8*n(di*2.+90.)); d=max(d,(1.-smoothstep(cw-.9*u,cw+1.1*u,abs(co-C)))*smoothstep(.02,.12,C)*.92);
  float lw=.0030*(.8+.5*n(p*9.)),ln=(1.-smoothstep(lw-.8*u,lw+.9*u,abs(p.x+.0035*(f3(vec2(p.y*3.,2.))-.5))))*smoothstep(C+.002,C+.01,r)*(1.-smoothstep(.985,.995,r))*L;   // the old line, where the halves met: he left it in
  d=clamp(mix(max(d,ln*.80),d*(1.-ln*.86),smoothstep(.35,.65,d)),0.,1.);
  vec3 w=mix(mix(vec3(.545,.522,.492),vec3(.128,.116,.107),smoothstep(0.,.80,d)),vec3(.060,.054,.050),smoothstep(.78,1.,d)); float a=clamp(d*1.55,0.,1.)*.99;
  float gl=exp(-r*r/.0070)*.42*E*(1.-a); o=vec4(w*a+vec3(.87,.34,.17)*gl,a+gl);
}`;
  let U, P;
  const build = () => {
    const sh = (t, s) => { const x = g.createShader(t); g.shaderSource(x, s); g.compileShader(x); return x; };
    P = g.createProgram(); g.attachShader(P, sh(g.VERTEX_SHADER, '#version 300 es\nin vec2 a;void main(){gl_Position=vec4(a,0.,1.);}')); g.attachShader(P, sh(g.FRAGMENT_SHADER, FS)); g.bindAttribLocation(P, 0, 'a'); g.linkProgram(P);
    if (!g.getProgramParameter(P, g.LINK_STATUS)) return false;
    g.useProgram(P); g.bindBuffer(g.ARRAY_BUFFER, g.createBuffer()); g.bufferData(g.ARRAY_BUFFER, new Float32Array([-1, -1, 3, -1, -1, 3]), g.STATIC_DRAW); g.enableVertexAttribArray(0); g.vertexAttribPointer(0, 2, g.FLOAT, false, 0, 0);
    U = Object.fromEntries(['R', 'A', 'M', 'S', 'C', 'E', 'T', 'L', 'N'].map(k => [k, g.getUniformLocation(P, k)])); return true;
  };
  let made = false, seen = false, x = 0, past = 0, spin = 0, raf = 0;   // x: how far through the OM; past: seconds since it ended; spin: the whole circle's turn, in degrees
  const draw = () => {
    if (!made || g.isContextLost()) return;
    const w = Math.round(cv.clientWidth * Math.min(devicePixelRatio || 1, 2)); if (!w) return;
    if (cv.width !== w) cv.width = cv.height = w;
    const wind = i => ss(x, i / 8 - .015, (i + 1) / 8 + .03) * (1 - ss(x, 1 - (i + 1) / 8 - .05, 1 - i / 8 - .01)), A = .5 * sm(x, 0, .5) + .5 * sm(x, .5, 1);   // the way out, then the way back
    g.viewport(0, 0, w, w); g.uniform1f(U.R, w); g.uniform1f(U.A, A); g.uniform1f(U.M, ss(x, .03, .46) * (1 - ss(x, .54, .97))); g.uniform1f(U.S, 0); g.uniform1f(U.C, .28 * ss(x, .05, .90)); g.uniform1f(U.E, ss(x, .01, .10)); g.uniform1f(U.T, x * T);
    g.uniform1f(U.L, ss(A, .05, .35) * (1 - ss(past, .3, 1.7))); g.uniform4fv(U.N, [0, 1, 2, 3].map(wind)); g.drawArrays(g.TRIANGLES, 0, 3);
  };
  const turnBy = () => { cv.style.transform = spin ? `rotate(${-spin}deg)` : ''; };
  const after = () => {   // for a moment it is his drawing, line and all; then the line goes, and the circle turns for as long as you look at it
    let t0 = performance.now(); cancelAnimationFrame(raf);
    const go = t => { const dt = Math.min(.05, (t - t0) / 1000); t0 = t; past += dt; spin += dt * 16 * ss(past, .8, 4.5); if (past < 1.9) draw(); turnBy(); raf = seen || past < 2 ? requestAnimationFrame(go) : 0; };
    raf = requestAnimationFrame(go);
  };
  const back = ms => new Promise(ok => {   // to the circle it started from
    cancelAnimationFrame(raf); raf = 0; const x0 = x, s0 = ((spin + 180) % 360) - 180, t0 = performance.now(); past = 0;
    if (slow || !x0) { x = 0; spin = 0; turnBy(); draw(); return ok(); }
    const go = t => { const k = ss((t - t0) / ms, 0, 1); x = x0 * (1 - k); spin = s0 * (1 - k); turnBy(); draw(); if (k < 1) raf = requestAnimationFrame(go); else { raf = 0; ok(); } };
    raf = requestAnimationFrame(go);
  });
  const ready = () => { if (made) return; made = build(); if (!made) { cv.remove(); return; } cv.setAttribute('role', 'img'); cv.setAttribute('aria-label', 'A circle of ink, half black and half white, with a straight line between'); still.replaceWith(cv); draw(); };
  press(b, 0, async off => {
    ready(); if (made) { ac().resume(); await back(700); if (!b.classList.contains('go')) return; }
    sound(u => { const v = clamp((u - .5) / 8); if (slow) { const s = v < .5 ? 0 : v < 1 ? .5 : 1; if (s === x) return; x = s; } else x = v; draw(); }, ok => { off(); if (!made) return; if (ok) { x = 1; draw(); cv.setAttribute('aria-label', 'The same circle as a yin-yang: a black and a white band winding around an empty circle'); if (slow) { past = 9; draw(); } else after(); } else back(700); });
  });
  new IntersectionObserver(([e], o) => { if (e.isIntersecting) { o.disconnect(); ready(); } }, { rootMargin: '700px' }).observe(f);
  new IntersectionObserver(([e]) => { seen = e.isIntersecting; if (seen && !raf && !slow && past >= 2) after(); }).observe(f);
  addEventListener('resize', draw);
  cv.addEventListener('webglcontextlost', e => e.preventDefault()); cv.addEventListener('webglcontextrestored', () => { if (build()) draw(); });
})();
