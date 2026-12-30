// The library, and how an om is written. An om's words are its levels, outermost first, each a type and four digits, its notes A U M N
// as sung on the way out (the way back is each reversed): a note's way home, 0 straight, 2 up the scale, 4 up the key, 6 up both, and
// 1 more with vibrato. smad6600x8 is one word eight deep. Needs om_presets.js
const OMS = [  // the oms known by name: add one here. First each type's plain one, straight, then with vibrato, then those eight in one
  { om: 'smad6600x8', name: 'smad', note: 'adapt' },
  { om: 'nndl6600x8', name: 'nndl', note: 'body' },
  { om: 'grat6600x8', name: 'grat', note: 'mind' },
  { om: 'meta6600x8', name: 'meta', note: 'soul' },
  { om: 'smad7711x8', name: 'smad', note: 'adapt, with vibrato' },
  { om: 'nndl7711x8', name: 'nndl', note: 'body, with vibrato' },
  { om: 'grat7711x8', name: 'grat', note: 'mind, with vibrato' },
  { om: 'meta7711x8', name: 'meta', note: 'soul, with vibrato' },
  { om: 'smad6600.nndl6600.grat6600.meta6600.smad7711.nndl7711.grat7711.meta7711', name: 'mixed', note: 'all four kinds in one, only in silence' }
];
const FOR = {  // what each type is for: an om by one of these names is found
  smad: ['cold', 'heat', 'pain', 'releasing knots'],
  nndl: ['bowel', 'urinary', 'sinuses', 'sex'],
  grat: ['creativity', 'intuition', 'strategy', 'reacting'],
  meta: ['love', 'healing']
};
const DEEP = 8, OUT = OM.steps.slice(0, OM.steps.length / 2);  // an om's full depth, and its steps on the way out

// A note's digit, from its words: key8 4, scl8 2, vbr 1
const digit = w => (/key8/.test(w) ? 4 : 0) + (/scl8/.test(w) ? 2 : 0) + (/\.vbr/.test(w) ? 1 : 0);
// A level's picks, {sng: 'fu.sld', ...}, from its digits
const PICK = OUT.map(({ voices: [v], turn }) => Object.keys(turn).reduce((o, p) => (o[digit(OM.notes.smad[v][turn[p]].words)] = p, o), []));
const omPicks = c => Object.fromEntries(OUT.map(({ voices: [v] }, k) => [v, PICK[k][c[k]]]));

function omSpell(lv) {  // levels, {t: 'smad', c: [6, 6, 0, 0]} each, as words
  const ws = lv.map(l => l.t + l.c.join('')), rs = [];
  for (const w of ws) if (rs.length && rs[rs.length - 1][0] === w) rs[rs.length - 1][1]++; else rs.push([w, 1]);
  return rs.map(([w, k]) => w + (k > 1 ? `x${k}` : '')).join('.');
}
function omRead(s) {  // words as levels, null if they aren't an om's
  const lv = [];
  for (const w of s.trim().toLowerCase().split(/[\s.,]+/)) {
    const m = w.match(/^([a-z]{4})([0-7]{4})(?:x(\d))?$/);
    if (!m || !OM.types[m[1]]) return null;
    for (let k = 0; k < +(m[3] ?? 1); k++) lv.push({ t: m[1], c: [...m[2]].map(Number) });
  }
  return lv.length && lv.length <= DEEP ? lv : null;
}
