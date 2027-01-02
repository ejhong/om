// The library, and how an om is written. An om's words are its type, then its levels, outermost first, four digits each, its notes
// A U M N as sung on the way out (the way back is each reversed): a note's path home, 0 straight, 2 up the scale, 4 up the key, 6 up
// both, and 1 more with vibrato. smad.1177x8 is one eight deep. An om keeps to one type; eight slots hold eight, of any types.
// Needs om_presets.js
const OMS = [  // the oms known by name: add one here. First the eight basic ones, as the notes' type lines list them (the notes of
  // 1-1, 60cb321): out smad with vibrato, grat and nndl straight, meta with vibrato, the four that can be done active, eyes open; then
  // back, each in the other tone, the four that want stillness, eyes closed (the four with vibrato first, then back straight, until then)
  { om: 'smad.1177x8', name: 'smad', note: 'adapt, with vibrato' },
  { om: 'grat.0066x8', name: 'grat', note: 'mind' },
  { om: 'nndl.0066x8', name: 'nndl', note: 'body' },
  { om: 'meta.1177x8', name: 'meta', note: 'soul, with vibrato' },
  { om: 'meta.0066x8', name: 'meta', note: 'soul' },
  { om: 'nndl.1177x8', name: 'nndl', note: 'body, with vibrato' },
  { om: 'grat.1177x8', name: 'grat', note: 'mind, with vibrato' },
  { om: 'smad.0066x8', name: 'smad', note: 'adapt' }
];
const OMD = OMS[4].om;  // the om everything opens with: meta straight, the first of the still four (Eugene 1-1: "our one to default to everywhere", "it's deep love - the highest is love"; with vibrato until later that day)
const FOR = {  // what each type is for: an om by one of these names is found
  smad: ['cold', 'heat', 'pain', 'releasing knots'],
  grat: ['creativity', 'intuition', 'strategy', 'reacting'],
  nndl: ['bowel', 'urinary', 'sinuses', 'sex'],
  meta: ['love', 'healing']
};
const DEEP = 8, OUT = OM.steps.slice(0, OM.steps.length / 2);  // an om's full depth, and its steps on the way out

// A note's digit, from its words: key8 4, scl8 2, vbr 1
const digit = w => (/key8/.test(w) ? 4 : 0) + (/scl8/.test(w) ? 2 : 0) + (/\.vbr/.test(w) ? 1 : 0);
// A level's picks, {sng: 'uf.sld', ...}, from its digits
const PICK = OUT.map(({ voices: [v], turn }) => Object.keys(turn).reduce((o, p) => (o[digit(OM.notes.smad[v][turn[p]].words)] = p, o), []));
const omPicks = c => Object.fromEntries(OUT.map(({ voices: [v] }, k) => [v, PICK[k][c[k]]]));

function omSpell(lv) {  // levels, {t: 'smad', c: [6, 6, 0, 0]} each, as words: the type once, then the levels
  const rs = [];
  for (const w of lv.map(l => l.c.join(''))) if (rs.length && rs[rs.length - 1][0] === w) rs[rs.length - 1][1]++; else rs.push([w, 1]);
  return [lv[0].t, ...rs.map(([w, k]) => w + (k > 1 ? `x${k}` : ''))].join('.');
}
function omRead(s) {  // words as levels, null if they aren't an om's; the type on each level, as written until 12-31, reads too,
  const lv = [];      // several types as the first's
  let t;
  for (const w of s.trim().toLowerCase().split(/[\s.,]+/)) {
    const m = w.match(/^([a-z]{4})?(?:([0-7]{4})(?:x(\d))?)?$/);
    if (!m || m[1] && !OM.types[m[1]]) return null;
    t ??= m[1];
    if (!m[2]) { if (!m[1] || lv.length) return null; continue; }  // the type, before the levels
    if (!t) return null;
    for (let k = 0; k < +(m[3] ?? 1); k++) lv.push({ t, c: [...m[2]].map(Number) });
  }
  return lv.length && lv.length <= DEEP ? lv : null;
}
