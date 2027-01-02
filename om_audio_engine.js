/**
 * OM Audio Engine - Shared audio synthesis for OM visualization tools
 * Uses om_presets.js for the om (OM) and Tone.js for the optional synth and Tone outputs.
 */

// iPhones play Web Audio through an "ambient" audio session, which the ring/silent switch mutes: on a phone set
// to silent the page plays nothing. A "playback" session plays like any media (Safari 17+; browsers without
// navigator.audioSession are unaffected).
if (navigator.audioSession) {
  try { navigator.audioSession.type = 'playback'; } catch (e) { /* unsupported */ }
}

// OM playback defaults
const OM_DEFAULTS = {
  duration: 6,        // Total duration in seconds at 1x speed
  overlapRatio: 1.0,  // Note overlap for blending effect (was 1.8, reduced for CPU)
  defaultVolume: 24   // Default volume in dB
};

// The page sings an octave under the notes, C3 (fls C4), where the takes are; the panel shows what it sings
const SING = -12;

// Global tuning offset in semitones, around the page's home
let tuningOffset = 0;

// Global master limiter to prevent clipping/clicking
let masterLimiter = null;
function getMasterLimiter() {
  if (!masterLimiter) {
    masterLimiter = new Tone.Limiter(-3).toDestination();
  }
  return masterLimiter;
}

/**
 * Set the global tuning offset
 * @param {number} semitones - Offset in semitones (-12 to +12)
 */
function setTuning(semitones) {
  tuningOffset = semitones;
}

/**
 * Get the current tuning offset
 * @returns {number} Current offset in semitones
 */
function getTuning() {
  return tuningOffset;
}

/**
 * Velocity: a little louder the further a note is bent
 */
function calculateVelocity(note) {
  return Math.max(0.1, Math.min(1, 0.6 + Math.abs(note.trj || 0) * 0.2));
}

/**
 * Play a note with Transport scheduling (for precise timing)
 * @param {Object} note - A note from omNotes
 * @param {number} duration - Duration in seconds
 * @param {number} time - Tone.Transport time
 * @param {number} volumeDb - Volume in dB
 * @returns {Object} synthObj for manual disposal if needed
 */
function playNoteScheduled(note, duration, time, volumeDb = 0) {
  const velocity = calculateVelocity(note);
  if (velocity === 0) return null;  // Skip silent notes
  const synthObj = createSynth(note, volumeDb);
  synthObj.synth.triggerAttackRelease(note.startFrequency, duration, time, velocity);

  // Calculate when the note actually starts relative to now (for timeouts)
  const startDelayMs = Math.max(0, (time - Tone.now()) * 1000);

  // Glide in from the note before, at the note's own scheduled time
  if (note.startFrequency !== note.endFrequency) {
    synthObj.synth.frequency.rampTo(note.endFrequency, duration * 0.8, time + 0.05);
  }

  // Auto-cleanup after note finishes (start delay + duration + small buffer for release)
  const cleanupDelay = startDelayMs + (duration + 0.5) * 1000;
  setTimeout(() => { try { synthObj.dispose(); } catch(e) {} }, cleanupDelay);

  return synthObj;
}

// Formant settings based on analysis of actual OM recordings
const FORMANTS = {
  'A': {  // "aah" - open vowel
    f1: { freq: 500, gain: 6 },
    f2: { freq: 1000, gain: 4 }
  },
  'U': {  // "ooh" - rounded vowel
    f1: { freq: 500, gain: 6 },
    f2: { freq: 1200, gain: -2 }
  },
  'M': {  // "mmm" - nasal hum
    f1: { freq: 300, gain: 4 },
    f2: { freq: 800, gain: -6 }
  }
};

/**
 * The om, from om_presets.js (OM, written by gen_om_presets.py from bmm.py): each step turns every voice's state,
 * a quadrant of c4 and sld or vbr, and the voice sings that state's note, bent by the step's trj.
 */

// A note's Hz: its midi bent by trj, OM.tune semitones a unit, and by the global tuning
function noteHz(midi, trj) {
  return 440 * Math.pow(2, (midi + SING + tuningOffset + OM.tune * trj - 69) / 12);
}

// A note from the om's table (words sng_nrm.mdl.sld.oct+1.key1.scl1, midi, name), sung in step group (+A) bent by trj
function makeNote(n, trj, group, qdr = null) {
  const [voiceType, rest] = n.words.split('_');
  const [mode, register, articulation] = rest.split('.');
  const frequency = noteHz(n.midi, trj), k = OM.steps.findIndex(s => s.label === group), breath = OM.steps[k]?.breath ?? 'e';
  return {
    words: n.words, voiceType, mode, register, articulation, qdr,
    midi: n.midi, noteName: n.note.replace(/-?\d+$/, o => +o + SING / 12), trj, group, section: group.match(/[AUMN]/)?.[0] ?? 'A',
    breath, silent: breath !== 'e',  // e the breath out, sung; i in, the way back, silent; '' stifled, +N and -A
    back: k >= OM.steps.length / 2,  // the way back, nothing built (Eugene 12-29)
    ...(OM.steps[k]?.from != null && { from: OM.steps[k].from }), ...(OM.steps[k]?.to != null && { to: OM.steps[k].to }),  // its
    // fall: the om's line from home at once to trj as it starts, and from trj at once onto home as it ends (Eugene 1-2)
    frequency, startFrequency: frequency, endFrequency: frequency
  };
}

// A note on its graph, a ribbon along the line (Eugene 12-24): sld solid, its outline, vbr woven of strings, each a line of
// points. at(s) is the line's point s along the note, 0 to 1; w its length, h half its height, per a wave's length, ph how far
// the weave has slid, a turn a wave
function ribbon(at, w, h, vbr, per, ph = 0) {
  const wv = Math.max(1, Math.round(w / per)), m = 16 * wv, gap = Math.min(0.6, w * 0.05) / w, ps = [];
  for (let j = 0; j <= m; j++) {
    const s = j / m, q = gap + (1 - 2 * gap) * s, a = at(Math.max(0, q - 1e-3)), b = at(Math.min(1, q + 1e-3));
    const dx = b[0] - a[0], dy = b[1] - a[1], l = Math.hypot(dx, dy) || 1;
    ps.push([...at(q), -dy / l, dx / l, s]);
  }
  const run = k => ps.map(([x, y, nx, ny, s]) => { const o = h * k(s); return [x + nx * o, y + ny * o]; });
  if (!vbr) return [[...run(() => 1), ...run(() => -1).reverse()]];
  const n = w > per ? 3 : 2;
  return Array.from({ length: n }, (_, j) => run(s => Math.sin(2 * Math.PI * (wv * s + j / n) - ph)));
}
const ribbonH = (w, full, h) => Math.max(1.3, h * Math.min(1, w / full) ** 0.6);  // half its height, h from length full up: a nest's
// levels step down with their length, gentler, so the least stay seen

// A sounding vbr's slide: g holds the note and its start; its phase now, 0 at rest. At the voice's vibrato rate, as long as it
// plays, 6 turns at least, whole ones, so it ends as it began
function weave(g, key, playing) {
  const t = performance.now() / 1000 * VOICE.vbr.hz;
  if (key !== g.key || (playing && !g.end)) Object.assign(g, { key, t0: t, end: 6 });
  if (playing) g.end = Math.max(6, Math.ceil(t - g.t0));
  if (t - g.t0 >= g.end) g.end = 0;
  return g.end ? 2 * Math.PI * (t - g.t0) : 0;
}

// The om's bend as one smooth line: a monotone cubic (pchip) through each step's trj at the step's middle note,
// flat where steps repeat a trj and before the first middle and after the last; p is a place among the notes, 0 to n - 1.
// Notes with their own len lie along it by their time: a step's notes, however many, on its one place in the tune.
// A first step with a fall starts the line on its from and drops at once, fastest first, onto its trj in OM.fall of its time;
// a last step with one leaves its trj as late, onto its to, the same turned half around (Eugene 1-2: "it starts descent immediately")
function bendLine(notes) {
  const ks = [], own = notes[0]?.len != null, at = own ? notes.reduce((c, x) => [...c, c[c.length - 1] + x.len], [0]) : null;
  const pl = p => {  // place p by time, still 0 to n - 1
    const i = Math.max(0, Math.min(notes.length - 1, Math.floor(p + 0.5)));
    return (at[i] + (p + 0.5 - i) * notes[i].len) / at[notes.length] * notes.length - 0.5;
  };
  notes.forEach((n, i) => {
    const k = ks[ks.length - 1];
    if (k && k.group === n.group) k.n++;
    else ks.push({ group: n.group, p: i, n: 1, t: n.trj });
  });
  const sp = ks.map(k => own ? [pl(k.p - 0.5), pl(k.p + k.n - 0.5 - 1e-9)] : [k.p - 0.5, k.p + k.n - 0.5]);  // each step's span
  const xs = sp.map(([a, b]) => (a + b) / 2), ys = ks.map(k => k.t), e = xs.length - 1;
  const f0 = ks.length && notes[ks[0].p].from, fe = ks.length && notes[ks[e].p].to, fl = OM.fall || 0;
  const d0 = fl * (sp[0]?.[1] - sp[0]?.[0]), de = fl * (sp[e]?.[1] - sp[e]?.[0]);
  const h = xs.slice(1).map((x, k) => x - xs[k]), d = h.map((w, k) => (ys[k + 1] - ys[k]) / w);
  const m = xs.map((_, k) => k == 0 || k == e || d[k - 1] * d[k] <= 0 ? 0 :
    3 * (h[k - 1] + h[k]) / ((2 * h[k] + h[k - 1]) / d[k - 1] + (h[k] + 2 * h[k - 1]) / d[k]));
  return p => {
    if (own) p = pl(p);
    if (f0 != null && d0 > 0 && p < sp[0][0] + d0) return f0 + (ys[0] - f0) * (1 - (1 - Math.max(0, (p - sp[0][0]) / d0)) ** 2);
    if (fe != null && de > 0 && p > sp[e][1] - de) return ys[e] + (fe - ys[e]) * Math.min(1, (p - sp[e][1] + de) / de) ** 2;
    if (p <= xs[0]) return ys[0];
    if (p >= xs[e]) return ys[e];
    let k = 0;
    while (p > xs[k + 1]) k++;
    const s = (p - xs[k]) / h[k], s2 = s * s, s3 = s2 * s;
    return (2 * s3 - 3 * s2 + 1) * ys[k] + (s3 - 2 * s2 + s) * h[k] * m[k] + (3 * s2 - 2 * s3) * ys[k + 1] + (s3 - s2) * h[k] * m[k + 1];
  };
}

// Each note glides along the bend, from where it starts to where it ends; its own pitch (frequency) stays its step's
function glide(notes) {
  const line = bendLine(notes);
  notes.forEach((n, i) => {
    n.bend = line(i);
    n.startFrequency = noteHz(n.midi, line(i - 0.5));
    n.endFrequency = noteHz(n.midi, line(i + 0.5));
  });
  return notes;
}

// An om's notes in order, each step's voice: its type (smad nndl grat meta) and each voice's pick, {sng: 'uf.sld', ...},
// its base, its row's first, if unpicked; depth deep, each step's note again at half the time, and again, on the one tune (len),
// and on the way back the shortest first, so the om reads the same both ways. Or a list of oms, {type, picks} each, outermost
// first: one inside the last, each its own type and picks
function omNotes(type, picks = {}, depth = 1) {
  const oms = Array.isArray(type) ? type : Array(depth).fill({ type, picks }), n = oms.length, notes = [];
  for (const [k, st] of OM.steps.entries()) {
    for (const v of st.voices) {
      for (let j = 0; j < n; j++) {
        const d = k < OM.steps.length / 2 ? j : n - 1 - j, om = oms[d], s = st.turn[om.picks?.[v] || OM.states[v][0]];
        notes.push(Object.assign(makeNote(OM.notes[om.type][v][s], st.trj, st.label, s.split('.')[0]), { type: om.type }, n > 1 && { len: 2 ** -d, d }));
      }
    }
  }
  return glide(notes);
}

// An om as text, a line a step: +A: sng_nrm.mdl.sld.oct+1.key1.scl1[-0.7]
function omText(type, picks = {}) {
  const lines = {};
  for (const n of omNotes(type, picks)) (lines[n.group] = lines[n.group] || []).push(`${n.words}[${n.trj}]`);
  return Object.entries(lines).map(([g, ns]) => `${g}: ${ns.join(' + ')}`).join('\n');
}

// Text like omText's back into groups of notes, each note found by its words among the om's
function parseOMInput(text) {
  const known = {};
  for (const t in OM.notes) for (const v in OM.notes[t]) for (const s in OM.notes[t][v]) {
    known[OM.notes[t][v][s].words] = { n: OM.notes[t][v][s], qdr: s.split('.')[0] };
  }
  const groups = {};
  for (const line of text.trim().split('\n')) {
    const m = line.match(/^([+-]?\w+):\s*(.+)$/);
    if (!m) continue;
    const notes = [];
    for (const spec of m[2].split(/\s+\+\s+/)) {
      const w = spec.trim().match(/^([\w.+-]+?)(?:\[([-\d.]+)\])?$/);
      if (w && known[w[1]]) notes.push(makeNote(known[w[1]].n, parseFloat(w[2] || 0), m[1], known[w[1]].qdr));
      else if (spec.trim()) console.warn('not an om note:', spec);
    }
    if (notes.length) groups[m[1]] = notes;
  }
  glide(Object.values(groups).flat());
  return groups;
}

/**
 * The voice: a clean note for each type and vowel (om_voice/<type>_<A|U|M>.wav, from om_voice.py), at the page's home
 * (C3, fls C4), flat and looped; another singer's the same in om_voice/<singer>/, at the same home. The om plays each vowel as one sound, bent along its line, its vbr notes with
 * vibrato and each voice's note shaped its way. Without the files the om falls back to the synth.
 */
const VOICE = {
  url: 'om_voice/',                       // the take's voice; a singer's in its own folder under it
  home: { mdl: 48, fls: 60 },          // the files' pitch: om_voice.py's HOME
  vbr: { hz: 5.8, cents: 45, db: 1.5 },  // vibrato: rate, depth each way, and the swell with it
  vowelDb: { A: 0, U: -2, M: -5 },        // the om's arc
  xfade: 0.08,                            // seconds from vowel to vowel
  edges: [0.015, 0.25],                   // the om's onset and release: quick, so the A's instant on home is heard (Eugene 1-2; 0.06 until then)
  room: { sec: 2.2, wet: 0.2 },           // a small room: its fall to -60 dB, and how much of it
  style: {                                // each voice on the clean note: a flick up at its start (cents, s), an
    sng: {},                              // accent (dB, s), a droop (cents) and a sag (dB) over the note
    ydl: { flick: [120, 0.04] },
    rap: { accent: [4, 0.07] },
    tlk: { droop: -30, sag: -3 }
  },
  db: -18.5                               // at the page's top volume (24) its peaks are near -2 dBFS
};
const voiceBytes = {}, voiceDecoded = new WeakMap();
let voiceNodes = [];

// The type's notes by a singer (the take's voice unless named), decoded in ctx (Tone's unless given); rejects if the
// files aren't there
function loadVoice(type, who = 'voice', ctx = Tone.getContext().rawContext) {
  const k = `${who}/${type}`, url = VOICE.url + (who === 'voice' ? '' : who + '/');
  if (!voiceBytes[k]) voiceBytes[k] = Promise.all(['A', 'U', 'M'].map(v => fetch(`${url}${type}_${v}.wav`)
    .then(r => { if (!r.ok) throw new Error(`${r.status} ${r.url}`); return r.arrayBuffer(); })))
    .catch(e => { delete voiceBytes[k]; throw e; });
  let m = voiceDecoded.get(ctx);
  if (!m) voiceDecoded.set(ctx, m = {});
  if (!m[k]) m[k] = voiceBytes[k].then(async bs => {
    const [A, U, M] = await Promise.all(bs.map(b => ctx.decodeAudioData(b.slice(0))));
    return { A, U, M };
  }).catch(e => { delete m[k]; throw e; });
  return m[k];
}

function smooth(a, w) {  // moving average over w points, in place
  const c = Float32Array.from(a), h = w >> 1;
  for (let k = 0; k < a.length; k++) {
    let s = 0, n = 0;
    for (let j = Math.max(0, k - h); j <= Math.min(a.length - 1, k + h); j++) { s += c[j]; n++; }
    a[k] = s / n;
  }
}

// The notes the voice sings, up to the first silent, and their time of dur
function voiced(notes, dur) {
  const k = notes.findIndex(n => n.silent), sum = ns => ns.reduce((x, n) => x + (n.len ?? 1), 0);
  return k < 0 ? [notes, dur] : [notes.slice(0, k), dur * sum(notes.slice(0, k)) / sum(notes)];
}

// Notes sung by the voice into out, from t0 on ctx's clock over dur seconds, bent by bend (a place among the notes
// to trj; the om's line unless given): a source per run of one vowel, crossfaded. Notes with their own len, a share of dur, and
// maybe bufs are one voice held through them all: each source picks its loop up where the last one is in it, pulse on pulse
function scheduleVoice(ctx, out, bufs, notes, dur, t0, bend = bendLine(notes)) {
  [notes, dur] = voiced(notes, dur);
  if (!notes.length) return [];
  const n = notes.length, nd = dur / n, [on, off] = VOICE.edges, own = notes[0].len != null, sum = own && notes.reduce((x, y) => x + y.len, 0);
  const ls = notes.map(x => own ? x.len / sum * dur : nd), ts = ls.map((_, i) => own ? ls.slice(0, i).reduce((x, y) => x + y, 0) : i * nd);
  const xs = ls.map((l, i) => Math.min(VOICE.xfade, l, ls[i - 1] ?? l)), fd = x => own ? x * x : x;  // into each note; in step, the
  // two add up as they are
  const runs = [], nodes = [], lg = r => ts[r.b - 1] + ls[r.b - 1] - ts[r.a];  // a run's length
  let was = null;  // the last source: its start, its place in its loop then, its rates and how many a second
  notes.forEach((nt, i) => {
    const r = runs[runs.length - 1];
    if (r && r.v === nt.section && r.bf === nt.bufs) r.b = i + 1;
    else runs.push({ v: nt.section, bf: nt.bufs, a: i, b: i + 1 });
  });
  if (own) runs.slice(1).forEach((r, i) => xs[r.a] = Math.min(VOICE.xfade, lg(runs[i]), lg(r)));  // however short its notes
  for (const r of runs) {
    const xa = xs[r.a], xb = xs[r.b], ta = r.a ? ts[r.a] - xa / 2 : 0, tb = r.b < n ? ts[r.b] + xb / 2 : dur + off;
    const R = Math.max(200, Math.min(4000, 12 / (tb - ta))), len = Math.ceil((tb - ta) * R) + 1;  // finer for a nest's shortest
    const w = k => Math.round(k * R / 200) | 1;
    const cents = new Float32Array(len), db = new Float32Array(len), vib = new Float32Array(len);
    for (let k = 0; k < len; k++) {
      const t = ta + k / R, i = own ? Math.max(0, ts.findLastIndex(x => x <= t)) : Math.max(0, Math.min(n - 1, Math.floor(t / nd))), nt = notes[i];
      const s = Math.max(0, t - ts[i]), u = Math.min(1, s / ls[i]), st = VOICE.style[nt.voiceType] || {};
      let c = 100 * (SING + tuningOffset + nt.midi - VOICE.home[nt.register] + OM.tune * bend((own ? i + u : t / nd) - 0.5));
      let d = VOICE.vowelDb[r.v] || 0;
      if (st.flick) c += st.flick[0] * Math.exp(-s / st.flick[1]);
      if (st.droop) c += st.droop * u;
      if (st.accent) d += st.accent[0] * (1 - Math.exp(-s / 0.01)) * Math.exp(-s / st.accent[1]);
      if (st.sag) d += st.sag * u;
      cents[k] = c; db[k] = d; vib[k] = nt.articulation === 'vbr' ? 1 : 0;
    }
    smooth(cents, w(3)); smooth(db, w(3)); smooth(vib, w(9));
    const rate = new Float32Array(len), gain = new Float32Array(len);
    for (let k = 0; k < len; k++) {
      const t = ta + k / R, v = vib[k] * Math.sin(2 * Math.PI * VOICE.vbr.hz * t);
      rate[k] = Math.pow(2, (cents[k] + v * VOICE.vbr.cents) / 1200);
      let g = Math.pow(10, (db[k] + v * VOICE.vbr.db) / 20);
      if (r.a) g *= fd(Math.sin(Math.PI / 2 * Math.min(1, (t - ta) / xa)));
      else g *= Math.min(1, t / on);
      if (r.b < n) g *= fd(Math.cos(Math.PI / 2 * Math.min(1, Math.max(0, (t - tb + xb) / xb))));
      else g *= Math.max(0, Math.min(1, 1 - (t - dur) / off));
      gain[k] = g;
    }
    const src = ctx.createBufferSource(), g = ctx.createGain(), T = t0 + ta, D = (len - 1) / R;
    src.buffer = (r.bf ?? bufs)[r.v];
    let at = r.a * 0.37;
    if (own && was) {
      const k = (ta - was.ta) * was.R, h = Math.floor(k), q = was.rate;
      at = was.at + (k - h) * q[h] / was.R;
      for (let j = 0; j < h; j++) at += (q[j] + q[j + 1]) / 2 / was.R;
    }
    was = { ta, at, rate, R };
    src.loop = true;
    src.connect(g);
    g.connect(out);
    src.playbackRate.setValueCurveAtTime(rate, T, D);
    g.gain.setValueCurveAtTime(gain, T, D);
    src.start(T, at % src.buffer.duration);
    src.stop(T + D + 0.02);
    nodes.push({ src, g });
  }
  return nodes;
}

// A small room in ctx: two channels of noise falling to -60 dB over VOICE.room.sec, darker as they fall
function voiceRoom(ctx) {
  const { sec } = VOICE.room, sr = ctx.sampleRate, n = Math.ceil(sec * sr), ir = ctx.createBuffer(2, n, sr);
  for (let c = 0; c < 2; c++) {
    const d = ir.getChannelData(c);
    let lp = 0, e = 0;
    for (let i = 0; i < n; i++) {
      const t = i / sr;
      lp += (0.75 - 0.7 * t / sec) * (Math.random() * 2 - 1 - lp);
      d[i] = lp * Math.exp(-6.9 * t / sec) * Math.min(1, t / 0.012);
      e += d[i] * d[i];
    }
    for (let i = 0; i < n; i++) d[i] /= Math.sqrt(e);
  }
  const cv = ctx.createConvolver();
  cv.normalize = false;
  cv.buffer = ir;
  return cv;
}

let roomIn = null;  // the room's way in, in Tone's context
function voiceOut(volumeDb, room) {  // the voice's way out in Tone's context, at the page's volume, past the synth's limiter
  const ctx = Tone.getContext().rawContext, g = ctx.createGain();
  g.gain.value = Math.pow(10, (volumeDb + VOICE.db) / 20);
  Tone.connect(g, Tone.getDestination());
  if (room) {
    if (!roomIn) {
      const w = ctx.createGain();
      roomIn = voiceRoom(ctx);
      w.gain.value = VOICE.room.wet;
      roomIn.connect(w);
      Tone.connect(w, Tone.getDestination());
    }
    g.connect(roomIn);
  }
  return g;
}

// The notes, each with its own type's voice (bufs), as an om nested in others of any type needs them
async function voices(notes, who = 'voice', ctx = Tone.getContext().rawContext) {
  const bs = {};
  await Promise.all([...new Set(notes.map(n => n.type))].map(async t => bs[t] = await loadVoice(t, who, ctx)));
  return notes.map(n => ({ ...n, bufs: bs[n.type] }));
}

// The om sung by the voice from time (Tone's clock); false if the type's voice isn't loaded
function playOmVoice(bufs, notes, dur, time, volumeDb, room = true) {
  voiceNodes.push(...scheduleVoice(Tone.getContext().rawContext, voiceOut(volumeDb, room), bufs, notes, dur, time));
}

// One note by the voice, at its own trj, now
function playVoiceNote(bufs, note, dur, volumeDb, room = true) {
  stopVoice();
  const ctx = Tone.getContext().rawContext;
  voiceNodes.push(...scheduleVoice(ctx, voiceOut(volumeDb, room), bufs, [note], dur, ctx.currentTime + 0.02, () => note.trj));
}

function stopVoice(fade = 0.05) {
  const now = Tone.getContext().rawContext.currentTime;
  for (const { src, g } of voiceNodes) {
    try {
      g.gain.cancelScheduledValues(now);
      g.gain.setValueAtTime(g.gain.value, now);
      g.gain.linearRampToValueAtTime(0, now + fade);
      src.stop(now + fade + 0.01);
    } catch (e) { /* already stopped */ }
  }
  voiceNodes = [];
}

// The notes sung by a singer offline, over dur seconds, in the room unless not: two Float32Arrays at sr
async function renderVoice(type, notes, dur, sr = 48000, room = true, who = 'voice') {
  const ctx = new OfflineAudioContext(2, Math.ceil((dur + VOICE.edges[1] + (room ? VOICE.room.sec : 0.1)) * sr), sr);
  const bufs = type && await loadVoice(type, who, ctx), out = ctx.createGain();  // no type: each note its own
  if (!type) notes = await voices(notes, who, ctx);
  out.connect(ctx.destination);
  if (room) {
    const cv = voiceRoom(ctx), w = ctx.createGain();
    w.gain.value = VOICE.room.wet;
    out.connect(cv);
    cv.connect(w);
    w.connect(ctx.destination);
  }
  scheduleVoice(ctx, out, bufs, notes, dur, 0.02);
  const b = await ctx.startRendering();
  return [b.getChannelData(0), b.getChannelData(1)];
}

/**
 * Create formant filters for A-U-M vowel character
 */
function createFormantFilters(section) {
  const formant = FORMANTS[section] || FORMANTS['A'];

  const f1 = new Tone.Filter({
    frequency: formant.f1.freq,
    type: 'peaking',
    gain: formant.f1.gain,
    Q: 2
  });

  const f2 = new Tone.Filter({
    frequency: formant.f2.freq,
    type: 'peaking',
    gain: formant.f2.gain,
    Q: 2
  });

  f1.connect(f2);

  return {
    input: f1,
    output: f2,
    dispose: () => {
      f1.dispose();
      f2.dispose();
    }
  };
}

/**
 * Create synth based on voice type, mode, register, and articulation
 */
function createSynth(note, volumeDb = -6) {
  const { voiceType, mode, register, articulation, section } = note;
  const isFalsetto = register === 'fls';
  const isOperatic = mode === 'opr';

  // Mode-based synth parameters - THIS is what makes the big difference
  // Operatic: high modulation = rich harmonics, slow attack = legato phrasing
  // Normal: low modulation = simpler sound, faster attack = speech-like
  const isVbr = articulation === 'vbr';
  const isSld = articulation === 'sld';
  // For sld: kill ALL FM modulation to get clean sound
  // For vbr: minimal FM, let Vibrato effect handle it
  const modEnvSus = isSld ? 0 : 0.05;
  const modIndexMult = isSld ? 0.05 : 1.0;  // nearly zero FM for sld
  const modeParams = isOperatic ? {
    modBoost: 1.1 * modIndexMult,       // Richer harmonics
    harmBoost: 1.0,      // More harmonics
    atkMult: 1.1,        // Slower attack (legato)
    susBoost: 0.1,       // More sustain
    oscType: 'triangle', // Triangle for both modes
    volBoost: 3          // Louder
  } : {
    modBoost: 0.4 * modIndexMult,       // Less modulation
    harmBoost: 0.7,      // Fewer harmonics
    atkMult: 0.5,        // Faster attack (speech-like)
    susBoost: -0.1,      // Less sustain
    oscType: 'triangle', // Original triangle for normal
    volBoost: 0          // No volume adjustment
  };

  // Voice type variations combined with mode
  // modEnvSus controls FM wobble: 0 for sld (clean), low for vbr (Vibrato effect handles it)
  let synth;
  switch (voiceType) {
    case 'sng':
      synth = new Tone.FMSynth({
        harmonicity: (isFalsetto ? 4 : 3) * modeParams.harmBoost,
        modulationIndex: (isFalsetto ? 5 : 10) * modeParams.modBoost,
        oscillator: { type: isFalsetto ? 'triangle' : modeParams.oscType },
        envelope: { attack: 1.2 * modeParams.atkMult, decay: 0.3, sustain: Math.min(0.95, 0.85 + modeParams.susBoost), release: 0.8 },
        modulation: { type: 'sine' },
        modulationEnvelope: { attack: 1.0 * modeParams.atkMult, decay: 0.3, sustain: modEnvSus, release: 0.6 }
      });
      break;
    case 'ydl':
      // ydl: use sine oscillator for sld (clean), triangle for vbr (character)
      synth = new Tone.FMSynth({
        harmonicity: (isFalsetto ? 4 : 3) * modeParams.harmBoost,
        modulationIndex: (isFalsetto ? 4 : 8) * (isSld ? 0.1 : modeParams.modBoost),  // very low FM for sld
        oscillator: { type: isSld ? 'sine' : 'triangle' },  // sine for clean sld
        envelope: { attack: 1.0 * modeParams.atkMult, decay: 0.2, sustain: Math.min(0.95, 0.8 + modeParams.susBoost), release: 0.7 },
        modulation: { type: 'sine' },
        modulationEnvelope: { attack: 0.8 * modeParams.atkMult, decay: 0.2, sustain: modEnvSus, release: 0.5 }
      });
      break;
    case 'tlk':
      synth = new Tone.FMSynth({
        harmonicity: (isFalsetto ? 2.5 : 2) * modeParams.harmBoost,
        modulationIndex: (isFalsetto ? 3 : 6) * modeParams.modBoost,
        oscillator: { type: modeParams.oscType },
        envelope: { attack: 0.9 * modeParams.atkMult, decay: 0.2, sustain: Math.min(0.95, 0.75 + modeParams.susBoost), release: 0.6 },
        modulation: { type: isOperatic ? 'sine' : 'triangle' },
        modulationEnvelope: { attack: 0.7 * modeParams.atkMult, decay: 0.15, sustain: modEnvSus, release: 0.5 }
      });
      break;
    case 'rap':
      synth = new Tone.FMSynth({
        harmonicity: (isFalsetto ? 3 : 2) * modeParams.harmBoost,
        modulationIndex: (isFalsetto ? 2.5 : 5) * modeParams.modBoost,
        oscillator: { type: isFalsetto ? 'triangle' : modeParams.oscType },
        envelope: { attack: 0.8 * modeParams.atkMult, decay: 0.2, sustain: Math.min(0.95, 0.7 + modeParams.susBoost), release: 0.5 },
        modulation: { type: 'sine' },
        modulationEnvelope: { attack: 0.6 * modeParams.atkMult, decay: 0.15, sustain: modEnvSus, release: 0.4 }
      });
      break;
    default:
      synth = new Tone.FMSynth({
        harmonicity: 2 * modeParams.harmBoost,
        modulationIndex: 4 * modeParams.modBoost,
        envelope: { attack: 0.8 * modeParams.atkMult, decay: 0.3, sustain: 0.8, release: 0.6 },
        modulationEnvelope: { sustain: modEnvSus }
      });
  }

  const baseVol = isFalsetto ? volumeDb - 6 : volumeDb;
  const volume = new Tone.Volume(baseVol + modeParams.volBoost);
  let vibrato = null;
  let operaticFilters = [];

  // NOTE: Chorus for ydl was removed - too CPU intensive, caused audio cutout

  // Voice mode filters
  if (isOperatic) {
    // Operatic: boost chest resonance, add singer's formant ring
    operaticFilters.push(new Tone.Filter({ frequency: 261.630, type: 'peaking', gain: 8, Q: 3 }));  // singer's ring
    operaticFilters.push(new Tone.Filter({ frequency: 400, type: 'peaking', gain: 6, Q: 1 }));  // chest warmth
  } else {
    // Normal: thinner, more nasal, speech-like
    operaticFilters.push(new Tone.Filter({ frequency: 300, type: 'highpass', rolloff: -12 }));  // reduce bass
    operaticFilters.push(new Tone.Filter({ frequency: 3000, type: 'highshelf', gain: 4 }));  // add brightness
  }

  // Formant filters for A-U-M vowels
  let formantFilters = null;
  if (section) {
    formantFilters = createFormantFilters(section);
  }

  // Vibrato for vbr articulation
  if (isVbr) {
    vibrato = new Tone.Vibrato({ frequency: 5.5, depth: 0.5 });
  }

  // Chain: synth -> operatic? -> vibrato? -> formants? -> volume -> limiter
  let chain = synth;
  for (const filter of operaticFilters) {
    chain.connect(filter);
    chain = filter;
  }
  if (vibrato) {
    chain.connect(vibrato);
    chain = vibrato;
  }
  if (formantFilters) {
    chain.connect(formantFilters.input);
    chain = formantFilters.output;
  }
  chain.connect(volume);
  volume.connect(getMasterLimiter());

  return {
    synth,
    effects: [volume, vibrato, ...operaticFilters].filter(Boolean),
    formantFilters,
    dispose: () => {
      try {
        synth.dispose();
        volume.dispose();
        if (vibrato) vibrato.dispose();
        operaticFilters.forEach(f => f.dispose());
        if (formantFilters) formantFilters.dispose();
      } catch (e) {
        // Ignore disposal errors
      }
    }
  };
}

/**
 * Play a single note
 */
async function playNote(note, durationSec, volumeDb = -6, onFinish = null) {
  try {
    await Tone.start();

    const synthObj = createSynth(note, volumeDb);
    const { synth } = synthObj;

    synth.triggerAttackRelease(note.startFrequency, durationSec, undefined, calculateVelocity(note));

    // Frequency glide if needed
    if (note.startFrequency !== note.endFrequency) {
      setTimeout(() => {
        try {
          synth.frequency.rampTo(note.endFrequency, durationSec * 0.8);
        } catch (e) {}
      }, 50);
    }

    // Cleanup after note
    const cleanupDelay = durationSec * 1000 + 800;
    setTimeout(() => {
      synthObj.dispose();
      if (onFinish) onFinish();
    }, cleanupDelay);

    return synthObj;
  } catch (e) {
    console.error('Error playing note:', e);
    return null;
  }
}

/**
 * Render OM audio offline to a buffer for glitch-free playback
 * @param {Array} notes - Array of parsed note objects
 * @param {number} totalDuration - Total duration in seconds
 * @param {Object} options - { volumeDb, overlapRatio }
 * @returns {Promise<{player: Tone.Player, buffer: Tone.ToneAudioBuffer}>}
 */
async function renderOMOffline(notes, totalDuration, options = {}) {
  const {
    volumeDb = -6,
    overlapRatio = OM_DEFAULTS.overlapRatio
  } = options;

  if (!notes || notes.length === 0) {
    return null;
  }

  const noteCount = notes.length;
  const noteDuration = totalDuration / noteCount;
  const noteSoundDuration = noteDuration * overlapRatio;

  // Add extra time for release tails
  const renderDuration = totalDuration + 3;

  // Render offline - this happens without real-time constraints
  const buffer = await Tone.Offline(() => {
    // Create a limiter for the offline context
    const limiter = new Tone.Limiter(-3).toDestination();

    // Create all synths and schedule their notes upfront
    for (let i = 0; i < noteCount; i++) {
      const note = notes[i];
      const noteTime = i * noteDuration;

      // Calculate velocity
      const velocity = calculateVelocity(note);
      if (velocity === 0) continue;

      // Create synth for this note
      const synthObj = createSynthForOffline(note, volumeDb, limiter);
      if (!synthObj) continue;

      const { synth } = synthObj;

      // Schedule the note directly with absolute time
      synth.triggerAttackRelease(note.startFrequency, noteSoundDuration, noteTime, velocity);

      // Frequency glide if needed
      if (note.startFrequency !== note.endFrequency) {
        synth.frequency.rampTo(note.endFrequency, noteSoundDuration * 0.8, noteTime + 0.05);
      }
    }
  }, renderDuration);

  // Create a player from the buffer
  const player = new Tone.Player(buffer).toDestination();

  return { player, buffer, duration: totalDuration };
}

/**
 * Create synth for offline rendering (simplified for speed)
 */
function createSynthForOffline(note, volumeDb, destination) {
  const { voiceType, mode, register, articulation, section } = note;
  const isFalsetto = register === 'fls';
  const isVbr = articulation === 'vbr';

  // Simplified synth - just vary harmonicity and modulation index by voice type
  const harmonicity = voiceType === 'sng' ? 3 : voiceType === 'ydl' ? 3 : 2;
  const modIndex = isFalsetto ? 4 : 8;

  const synth = new Tone.FMSynth({
    harmonicity,
    modulationIndex: modIndex,
    oscillator: { type: isFalsetto ? 'triangle' : 'sine' },
    envelope: { attack: 1.0, decay: 0.3, sustain: 0.8, release: 0.8 },
    modulation: { type: 'sine' },
    modulationEnvelope: { attack: 0.8, decay: 0.3, sustain: 0.5, release: 0.5 }
  });

  // Minimal effect chain for speed
  const vol = new Tone.Volume(isFalsetto ? volumeDb - 6 : volumeDb);

  if (isVbr) {
    const vibrato = new Tone.Vibrato({ frequency: 5.5, depth: 0.5 });
    synth.connect(vibrato);
    vibrato.connect(vol);
  } else {
    synth.connect(vol);
  }

  vol.connect(destination);

  return { synth };
}

/**
 * OM Offline Player - plays pre-rendered audio with visualization sync
 */
class OMOfflinePlayer {
  constructor() {
    this.player = null;
    this.buffer = null;
    this.duration = 0;
    this.isPlaying = false;
    this.isRendering = false;
    this.startTime = 0;
    this.pausedAt = 0;
    this.animationFrame = null;
    this.onProgress = null; // Callback: (currentTime, noteIndex) => void
    this.onRenderStart = null;
    this.onRenderComplete = null;
    this.onPlaybackEnd = null;
  }

  /**
   * Pre-render audio for given notes
   */
  async render(notes, totalDuration, options = {}) {
    if (this.isRendering) return;

    this.stop();
    this.isRendering = true;

    if (this.onRenderStart) {
      this.onRenderStart();
    }

    try {
      // Dispose old player
      if (this.player) {
        this.player.dispose();
        this.player = null;
      }

      // Render new audio
      const result = await renderOMOffline(notes, totalDuration, options);

      if (result) {
        this.player = result.player;
        this.buffer = result.buffer;
        this.duration = result.duration;
        this.notes = notes;
        this.noteDuration = totalDuration / notes.length;
      }

      if (this.onRenderComplete) {
        this.onRenderComplete();
      }
    } catch (e) {
      console.error('Render error:', e);
    } finally {
      this.isRendering = false;
    }
  }

  /**
   * Start playback from current position
   */
  async play(fromTime = null) {
    if (!this.player || this.isRendering) return;

    await Tone.start();

    const startOffset = fromTime !== null ? fromTime : this.pausedAt;
    this.startTime = Tone.now() - startOffset;
    this.isPlaying = true;

    // Start player from offset
    this.player.start(Tone.now(), startOffset);

    // Start progress animation
    this._animateProgress();

    // Schedule end
    const remaining = this.duration - startOffset;
    setTimeout(() => {
      if (this.isPlaying) {
        this.finish();
      }
    }, remaining * 1000 + 100);
  }

  /**
   * Pause playback
   */
  pause() {
    if (!this.isPlaying) return;

    this.isPlaying = false;
    this.pausedAt = Tone.now() - this.startTime;

    if (this.player) {
      this.player.stop();
    }

    if (this.animationFrame) {
      cancelAnimationFrame(this.animationFrame);
      this.animationFrame = null;
    }
  }

  /**
   * Stop and reset
   */
  stop() {
    this.isPlaying = false;
    this.pausedAt = 0;

    if (this.player) {
      try { this.player.stop(); } catch(e) {}
    }

    if (this.animationFrame) {
      cancelAnimationFrame(this.animationFrame);
      this.animationFrame = null;
    }
  }

  /**
   * Seek to time position
   */
  seek(time) {
    const wasPlaying = this.isPlaying;
    this.stop();
    this.pausedAt = Math.max(0, Math.min(time, this.duration));

    if (wasPlaying) {
      this.play();
    } else if (this.onProgress) {
      const noteIndex = Math.floor(this.pausedAt / this.noteDuration);
      this.onProgress(this.pausedAt, noteIndex);
    }
  }

  /**
   * Seek to note index
   */
  seekToNote(noteIndex) {
    const time = noteIndex * this.noteDuration;
    this.seek(time);
  }

  /**
   * Get current playback time
   */
  getCurrentTime() {
    if (this.isPlaying) {
      return Tone.now() - this.startTime;
    }
    return this.pausedAt;
  }

  /**
   * Get current note index
   */
  getCurrentNoteIndex() {
    const time = this.getCurrentTime();
    return Math.min(Math.floor(time / this.noteDuration), (this.notes?.length || 1) - 1);
  }

  /**
   * Playback finished
   */
  finish() {
    this.isPlaying = false;
    this.pausedAt = this.duration;

    if (this.player) {
      try { this.player.stop(); } catch(e) {}
    }

    if (this.animationFrame) {
      cancelAnimationFrame(this.animationFrame);
      this.animationFrame = null;
    }

    if (this.onPlaybackEnd) {
      this.onPlaybackEnd();
    }
  }

  /**
   * Animation loop for progress updates
   */
  _animateProgress() {
    if (!this.isPlaying) return;

    const currentTime = this.getCurrentTime();
    const noteIndex = this.getCurrentNoteIndex();

    if (this.onProgress) {
      this.onProgress(currentTime, noteIndex);
    }

    this.animationFrame = requestAnimationFrame(() => this._animateProgress());
  }

  /**
   * Dispose resources
   */
  dispose() {
    this.stop();
    if (this.player) {
      this.player.dispose();
      this.player = null;
    }
  }
}

/**
 * OM Audio Player class for managing playback state
 */
class OMAudioPlayer {
  constructor() {
    this.isPlaying = false;
    this.currentSynth = null;
    this.playbackTimeout = null;
    this.notes = [];
    this.currentIndex = 0;
    this.volumeDb = -6;
    this.onNoteStart = null;
    this.onPlaybackEnd = null;
  }

  setVolume(db) {
    this.volumeDb = db;
  }

  setNotes(notes) {
    this.notes = notes;
    this.currentIndex = 0;
  }

  async start(totalDurationSec = 12) {
    if (this.isPlaying || this.notes.length === 0) return;

    await Tone.start();
    this.isPlaying = true;

    const noteDuration = totalDurationSec / this.notes.length;
    this._playNext(noteDuration);
  }

  _playNext(noteDuration) {
    if (!this.isPlaying || this.currentIndex >= this.notes.length) {
      this._finish();
      return;
    }

    const note = this.notes[this.currentIndex];

    if (this.currentSynth) {
      this.currentSynth.dispose();
    }

    this.currentSynth = createSynth(note, this.volumeDb);
    this.currentSynth.synth.triggerAttackRelease(
      note.frequency,
      Math.max(0.1, noteDuration - 0.05),
      undefined,
      calculateVelocity(note)
    );

    if (this.onNoteStart) {
      this.onNoteStart(note, this.currentIndex);
    }

    this.currentIndex++;
    this.playbackTimeout = setTimeout(() => this._playNext(noteDuration), noteDuration * 1000);
  }

  stop() {
    this.isPlaying = false;

    if (this.playbackTimeout) {
      clearTimeout(this.playbackTimeout);
      this.playbackTimeout = null;
    }

    if (this.currentSynth) {
      this.currentSynth.dispose();
      this.currentSynth = null;
    }
  }

  reset() {
    this.stop();
    this.currentIndex = 0;
  }

  _finish() {
    this.isPlaying = false;
    if (this.currentSynth) {
      this.currentSynth.dispose();
      this.currentSynth = null;
    }
    if (this.onPlaybackEnd) {
      this.onPlaybackEnd();
    }
  }

  seekTo(index) {
    const wasPlaying = this.isPlaying;
    this.stop();
    this.currentIndex = Math.max(0, Math.min(index, this.notes.length));
    return wasPlaying;
  }
}

// Export for use as module or global
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    noteHz,
    makeNote,
    bendLine,
    omNotes,
    omText,
    parseOMInput,
    createSynth,
    createFormantFilters,
    playNote,
    playNoteScheduled,
    calculateVelocity,
    renderOMOffline,
    OMAudioPlayer,
    OMOfflinePlayer,
    FORMANTS,
    OM_DEFAULTS,
    VOICE,
    loadVoice,
    scheduleVoice,
    playOmVoice,
    playVoiceNote,
    stopVoice,
    renderVoice
  };
}
