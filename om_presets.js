// The OM page's om, written by gen_om_presets.py from bmm.py, which copies the notes' SIDDHI: don't edit by hand
const OM = {
 "tune": 2,
 "voices": ["sng", "ydl", "rap", "tlk"],
 "types": {
  "smad": ["nrm", "mdl"],
  "nndl": ["opr", "mdl"],
  "grat": ["nrm", "fls"],
  "meta": ["opr", "fls"]
 },
 "states": {
  "sng": ["bu.sld", "bu.vbr", "fd.sld", "fd.vbr", "bd.sld", "bd.vbr", "fu.sld", "fu.vbr"],
  "ydl": ["bd.vbr", "bd.sld", "fu.vbr", "fu.sld", "bu.vbr", "bu.sld", "fd.vbr", "fd.sld"],
  "rap": ["fd.vbr", "fd.sld", "bu.vbr", "bu.sld", "fu.vbr", "fu.sld", "bd.vbr", "bd.sld"],
  "tlk": ["fu.sld", "fu.vbr", "bd.sld", "bd.vbr", "fd.sld", "fd.vbr", "bu.sld", "bu.vbr"]
 },
 "steps": [
  {
   "label": "A1",
   "sound": "A",
   "trj": -0.7,
   "voices": ["sng", "rap", "ydl", "tlk"],
   "turn": {"bu.sld": "bu.sld", "bu.vbr": "bu.vbr", "bd.sld": "bd.sld", "bd.vbr": "bd.vbr", "fd.sld": "fd.sld", "fd.vbr": "fd.vbr", "fu.sld": "fu.sld", "fu.vbr": "fu.vbr"}
  },
  {
   "label": "A2",
   "sound": "A",
   "trj": -0.1,
   "voices": ["rap", "sng", "tlk", "ydl"],
   "turn": {"bu.sld": "fd.vbr", "bu.vbr": "fd.sld", "bd.sld": "fu.vbr", "bd.vbr": "fu.sld", "fd.sld": "bu.vbr", "fd.vbr": "bu.sld", "fu.sld": "bd.vbr", "fu.vbr": "bd.sld"}
  },
  {
   "label": "U1",
   "sound": "U",
   "trj": 0.0,
   "voices": ["ydl", "tlk", "sng", "rap"],
   "turn": {"bu.sld": "bd.vbr", "bu.vbr": "bd.sld", "bd.sld": "bu.vbr", "bd.vbr": "bu.sld", "fd.sld": "fu.vbr", "fd.vbr": "fu.sld", "fu.sld": "fd.vbr", "fu.vbr": "fd.sld"}
  },
  {
   "label": "U2",
   "sound": "U",
   "trj": 0.2,
   "voices": ["tlk", "ydl", "rap", "sng"],
   "turn": {"bu.sld": "fu.sld", "bu.vbr": "fu.vbr", "bd.sld": "fd.sld", "bd.vbr": "fd.vbr", "fd.sld": "bd.sld", "fd.vbr": "bd.vbr", "fu.sld": "bu.sld", "fu.vbr": "bu.vbr"}
  },
  {
   "label": "M1",
   "sound": "M",
   "trj": 0.2,
   "voices": ["ydl", "tlk", "sng", "rap"],
   "turn": {"bu.sld": "fu.vbr", "bu.vbr": "fu.sld", "bd.sld": "fd.vbr", "bd.vbr": "fd.sld", "fd.sld": "bd.vbr", "fd.vbr": "bd.sld", "fu.sld": "bu.vbr", "fu.vbr": "bu.sld"}
  },
  {
   "label": "M2",
   "sound": "M",
   "trj": 0.1,
   "voices": ["tlk", "ydl", "rap", "sng"],
   "turn": {"bu.sld": "bd.sld", "bu.vbr": "bd.vbr", "bd.sld": "bu.sld", "bd.vbr": "bu.vbr", "fd.sld": "fu.sld", "fd.vbr": "fu.vbr", "fu.sld": "fd.sld", "fu.vbr": "fd.vbr"}
  },
  {
   "label": "M3",
   "sound": "M",
   "trj": 0.1,
   "voices": ["sng", "rap", "ydl", "tlk"],
   "turn": {"bu.sld": "fd.sld", "bu.vbr": "fd.vbr", "bd.sld": "fu.sld", "bd.vbr": "fu.vbr", "fd.sld": "bu.sld", "fd.vbr": "bu.vbr", "fu.sld": "bd.sld", "fu.vbr": "bd.vbr"}
  },
  {
   "label": "M4",
   "sound": "M",
   "trj": 0.0,
   "voices": ["rap", "sng", "tlk", "ydl"],
   "turn": {"bu.sld": "bu.vbr", "bu.vbr": "bu.sld", "bd.sld": "bd.vbr", "bd.vbr": "bd.sld", "fd.sld": "fd.vbr", "fd.vbr": "fd.sld", "fu.sld": "fu.vbr", "fu.vbr": "fu.sld"}
  }
 ],
 "notes": {
  "smad": {
   "sng": {
    "bu.sld": {"words": "sng_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "sng_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.sld": {"words": "sng_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "sng_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "sng_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "sng_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "sng_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "sng_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "ydl": {
    "bu.sld": {"words": "ydl_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "ydl_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.sld": {"words": "ydl_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "ydl_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "ydl_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "ydl_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "ydl_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "ydl_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "rap": {
    "bu.sld": {"words": "rap_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "rap_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.sld": {"words": "rap_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "rap_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "rap_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "rap_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "rap_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "rap_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "tlk": {
    "bu.sld": {"words": "tlk_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "tlk_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.sld": {"words": "tlk_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "tlk_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "tlk_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "tlk_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "tlk_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "tlk_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   }
  },
  "nndl": {
   "sng": {
    "bu.sld": {"words": "sng_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "sng_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.sld": {"words": "sng_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "sng_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "sng_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "sng_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "sng_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "sng_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "ydl": {
    "bu.sld": {"words": "ydl_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "ydl_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.sld": {"words": "ydl_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "ydl_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "ydl_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "ydl_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "ydl_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "ydl_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "rap": {
    "bu.sld": {"words": "rap_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "rap_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.sld": {"words": "rap_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "rap_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "rap_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "rap_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "rap_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "rap_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "tlk": {
    "bu.sld": {"words": "tlk_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "tlk_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.sld": {"words": "tlk_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "tlk_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "tlk_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "tlk_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "tlk_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "tlk_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   }
  },
  "grat": {
   "sng": {
    "bu.sld": {"words": "sng_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "sng_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.sld": {"words": "sng_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "sng_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "sng_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "sng_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "sng_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "sng_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "ydl": {
    "bu.sld": {"words": "ydl_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "ydl_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.sld": {"words": "ydl_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "ydl_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "ydl_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "ydl_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "ydl_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "ydl_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "rap": {
    "bu.sld": {"words": "rap_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "rap_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.sld": {"words": "rap_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "rap_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "rap_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "rap_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "rap_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "rap_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "tlk": {
    "bu.sld": {"words": "tlk_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "tlk_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.sld": {"words": "tlk_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "tlk_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "tlk_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "tlk_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "tlk_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "tlk_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   }
  },
  "meta": {
   "sng": {
    "bu.sld": {"words": "sng_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "sng_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.sld": {"words": "sng_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "sng_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "sng_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "sng_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "sng_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "sng_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "ydl": {
    "bu.sld": {"words": "ydl_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "ydl_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.sld": {"words": "ydl_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "ydl_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "ydl_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "ydl_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "ydl_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "ydl_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "rap": {
    "bu.sld": {"words": "rap_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "rap_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.sld": {"words": "rap_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "rap_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "rap_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "rap_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "rap_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "rap_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "tlk": {
    "bu.sld": {"words": "tlk_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "tlk_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.sld": {"words": "tlk_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "tlk_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "tlk_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "tlk_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "tlk_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "tlk_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   }
  }
 }
};
