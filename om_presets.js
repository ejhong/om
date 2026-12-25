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
  "sng": ["bd.sld", "bd.vbr", "fu.sld", "fu.vbr", "bu.sld", "bu.vbr", "fd.sld", "fd.vbr"],
  "ydl": ["fu.vbr", "fu.sld", "bd.vbr", "bd.sld", "fd.vbr", "fd.sld", "bu.vbr", "bu.sld"],
  "rap": ["bu.vbr", "bu.sld", "fd.vbr", "fd.sld", "bd.vbr", "bd.sld", "fu.vbr", "fu.sld"],
  "tlk": ["fd.sld", "fd.vbr", "bu.sld", "bu.vbr", "fu.sld", "fu.vbr", "bd.sld", "bd.vbr"]
 },
 "steps": [
  {
   "label": "A1",
   "sound": "A",
   "trj": -0.7,
   "voices": ["tlk"],
   "turn": {"bd.sld": "bd.sld", "bd.vbr": "bd.vbr", "bu.sld": "bu.sld", "bu.vbr": "bu.vbr", "fu.sld": "fu.sld", "fu.vbr": "fu.vbr", "fd.sld": "fd.sld", "fd.vbr": "fd.vbr"}
  },
  {
   "label": "A2",
   "sound": "A",
   "trj": -0.1,
   "voices": ["rap"],
   "turn": {"bd.sld": "fu.vbr", "bd.vbr": "fu.sld", "bu.sld": "fd.vbr", "bu.vbr": "fd.sld", "fu.sld": "bd.vbr", "fu.vbr": "bd.sld", "fd.sld": "bu.vbr", "fd.vbr": "bu.sld"}
  },
  {
   "label": "U1",
   "sound": "U",
   "trj": 0.0,
   "voices": ["ydl"],
   "turn": {"bd.sld": "fu.vbr", "bd.vbr": "fu.sld", "bu.sld": "fd.vbr", "bu.vbr": "fd.sld", "fu.sld": "bd.vbr", "fu.vbr": "bd.sld", "fd.sld": "bu.vbr", "fd.vbr": "bu.sld"}
  },
  {
   "label": "U2",
   "sound": "U",
   "trj": 0.2,
   "voices": ["sng"],
   "turn": {"bd.sld": "bd.sld", "bd.vbr": "bd.vbr", "bu.sld": "bu.sld", "bu.vbr": "bu.vbr", "fu.sld": "fu.sld", "fu.vbr": "fu.vbr", "fd.sld": "fd.sld", "fd.vbr": "fd.vbr"}
  },
  {
   "label": "M1",
   "sound": "M",
   "trj": 0.2,
   "voices": ["sng"],
   "turn": {"bd.sld": "fu.vbr", "bd.vbr": "fu.sld", "bu.sld": "fd.vbr", "bu.vbr": "fd.sld", "fu.sld": "bd.vbr", "fu.vbr": "bd.sld", "fd.sld": "bu.vbr", "fd.vbr": "bu.sld"}
  },
  {
   "label": "M2",
   "sound": "M",
   "trj": 0.1,
   "voices": ["ydl"],
   "turn": {"bd.sld": "bd.sld", "bd.vbr": "bd.vbr", "bu.sld": "bu.sld", "bu.vbr": "bu.vbr", "fu.sld": "fu.sld", "fu.vbr": "fu.vbr", "fd.sld": "fd.sld", "fd.vbr": "fd.vbr"}
  },
  {
   "label": "M3",
   "sound": "M",
   "trj": 0.1,
   "voices": ["rap"],
   "turn": {"bd.sld": "bd.sld", "bd.vbr": "bd.vbr", "bu.sld": "bu.sld", "bu.vbr": "bu.vbr", "fu.sld": "fu.sld", "fu.vbr": "fu.vbr", "fd.sld": "fd.sld", "fd.vbr": "fd.vbr"}
  },
  {
   "label": "M4",
   "sound": "M",
   "trj": 0.0,
   "voices": ["tlk"],
   "turn": {"bd.sld": "fu.vbr", "bd.vbr": "fu.sld", "bu.sld": "fd.vbr", "bu.vbr": "fd.sld", "fu.sld": "bd.vbr", "fu.vbr": "bd.sld", "fd.sld": "bu.vbr", "fd.vbr": "bu.sld"}
  }
 ],
 "notes": {
  "smad": {
   "sng": {
    "bd.sld": {"words": "sng_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "sng_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.sld": {"words": "sng_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "sng_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "sng_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "sng_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "sng_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "sng_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "ydl": {
    "bd.sld": {"words": "ydl_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "ydl_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.sld": {"words": "ydl_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "ydl_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "ydl_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "ydl_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "ydl_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "ydl_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "rap": {
    "bd.sld": {"words": "rap_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "rap_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.sld": {"words": "rap_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "rap_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "rap_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "rap_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "rap_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "rap_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "tlk": {
    "bd.sld": {"words": "tlk_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "tlk_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.sld": {"words": "tlk_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "tlk_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "tlk_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "tlk_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "tlk_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "tlk_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   }
  },
  "nndl": {
   "sng": {
    "bd.sld": {"words": "sng_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "sng_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.sld": {"words": "sng_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "sng_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "sng_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "sng_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "sng_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "sng_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "ydl": {
    "bd.sld": {"words": "ydl_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "ydl_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.sld": {"words": "ydl_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "ydl_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "ydl_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "ydl_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "ydl_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "ydl_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "rap": {
    "bd.sld": {"words": "rap_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "rap_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.sld": {"words": "rap_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "rap_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "rap_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "rap_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "rap_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "rap_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "tlk": {
    "bd.sld": {"words": "tlk_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bd.vbr": {"words": "tlk_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "bu.sld": {"words": "tlk_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "bu.vbr": {"words": "tlk_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "fu.sld": {"words": "tlk_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fu.vbr": {"words": "tlk_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "fd.sld": {"words": "tlk_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "fd.vbr": {"words": "tlk_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   }
  },
  "grat": {
   "sng": {
    "bd.sld": {"words": "sng_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "sng_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.sld": {"words": "sng_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "sng_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "sng_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "sng_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "sng_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "sng_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "ydl": {
    "bd.sld": {"words": "ydl_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "ydl_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.sld": {"words": "ydl_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "ydl_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "ydl_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "ydl_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "ydl_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "ydl_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "rap": {
    "bd.sld": {"words": "rap_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "rap_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.sld": {"words": "rap_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "rap_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "rap_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "rap_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "rap_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "rap_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "tlk": {
    "bd.sld": {"words": "tlk_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "tlk_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.sld": {"words": "tlk_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "tlk_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "tlk_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "tlk_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "tlk_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "tlk_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   }
  },
  "meta": {
   "sng": {
    "bd.sld": {"words": "sng_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "sng_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.sld": {"words": "sng_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "sng_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "sng_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "sng_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "sng_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "sng_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "ydl": {
    "bd.sld": {"words": "ydl_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "ydl_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.sld": {"words": "ydl_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "ydl_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "ydl_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "ydl_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "ydl_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "ydl_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "rap": {
    "bd.sld": {"words": "rap_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "rap_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.sld": {"words": "rap_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "rap_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "rap_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "rap_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "rap_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "rap_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "tlk": {
    "bd.sld": {"words": "tlk_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bd.vbr": {"words": "tlk_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "bu.sld": {"words": "tlk_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "bu.vbr": {"words": "tlk_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "fu.sld": {"words": "tlk_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fu.vbr": {"words": "tlk_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "fd.sld": {"words": "tlk_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "fd.vbr": {"words": "tlk_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   }
  }
 }
};
