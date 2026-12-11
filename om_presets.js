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
 "states": ["ub.sld", "ub.vbr", "uf.sld", "uf.vbr", "db.sld", "db.vbr", "df.sld", "df.vbr"],
 "home": "ub.sld",
 "steps": [
  {
   "label": "A1",
   "sound": "A",
   "trj": -0.7,
   "turn": {"ub.sld": "ub.sld", "ub.vbr": "ub.vbr", "uf.sld": "uf.sld", "uf.vbr": "uf.vbr", "db.sld": "db.sld", "db.vbr": "db.vbr", "df.sld": "df.sld", "df.vbr": "df.vbr"}
  },
  {
   "label": "A2",
   "sound": "A",
   "trj": -0.1,
   "turn": {"ub.sld": "df.vbr", "ub.vbr": "df.sld", "uf.sld": "db.vbr", "uf.vbr": "db.sld", "db.sld": "uf.vbr", "db.vbr": "uf.sld", "df.sld": "ub.vbr", "df.vbr": "ub.sld"}
  },
  {
   "label": "U1",
   "sound": "U",
   "trj": 0.0,
   "turn": {"ub.sld": "db.vbr", "ub.vbr": "db.sld", "uf.sld": "df.vbr", "uf.vbr": "df.sld", "db.sld": "ub.vbr", "db.vbr": "ub.sld", "df.sld": "uf.vbr", "df.vbr": "uf.sld"}
  },
  {
   "label": "U2",
   "sound": "U",
   "trj": 0.2,
   "turn": {"ub.sld": "uf.sld", "ub.vbr": "uf.vbr", "uf.sld": "ub.sld", "uf.vbr": "ub.vbr", "db.sld": "df.sld", "db.vbr": "df.vbr", "df.sld": "db.sld", "df.vbr": "db.vbr"}
  },
  {
   "label": "M1",
   "sound": "M",
   "trj": 0.2,
   "turn": {"ub.sld": "uf.vbr", "ub.vbr": "uf.sld", "uf.sld": "ub.vbr", "uf.vbr": "ub.sld", "db.sld": "df.vbr", "db.vbr": "df.sld", "df.sld": "db.vbr", "df.vbr": "db.sld"}
  },
  {
   "label": "M2",
   "sound": "M",
   "trj": 0.1,
   "turn": {"ub.sld": "db.sld", "ub.vbr": "db.vbr", "uf.sld": "df.sld", "uf.vbr": "df.vbr", "db.sld": "ub.sld", "db.vbr": "ub.vbr", "df.sld": "uf.sld", "df.vbr": "uf.vbr"}
  },
  {
   "label": "M3",
   "sound": "M",
   "trj": 0.1,
   "turn": {"ub.sld": "df.sld", "ub.vbr": "df.vbr", "uf.sld": "db.sld", "uf.vbr": "db.vbr", "db.sld": "uf.sld", "db.vbr": "uf.vbr", "df.sld": "ub.sld", "df.vbr": "ub.vbr"}
  },
  {
   "label": "M4",
   "sound": "M",
   "trj": 0.0,
   "turn": {"ub.sld": "ub.vbr", "ub.vbr": "ub.sld", "uf.sld": "uf.vbr", "uf.vbr": "uf.sld", "db.sld": "db.vbr", "db.vbr": "db.sld", "df.sld": "df.vbr", "df.vbr": "df.sld"}
  }
 ],
 "notes": {
  "smad": {
   "sng": {
    "ub.sld": {"words": "sng_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "sng_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "sng_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "sng_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "db.sld": {"words": "sng_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "sng_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "sng_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "sng_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "ydl": {
    "ub.sld": {"words": "ydl_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "ydl_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "ydl_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "ydl_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "db.sld": {"words": "ydl_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "ydl_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "ydl_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "ydl_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "rap": {
    "ub.sld": {"words": "rap_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "rap_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "rap_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "rap_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "db.sld": {"words": "rap_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "rap_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "rap_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "rap_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "tlk": {
    "ub.sld": {"words": "tlk_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "tlk_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "tlk_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "tlk_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "db.sld": {"words": "tlk_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "tlk_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "tlk_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "tlk_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   }
  },
  "nndl": {
   "sng": {
    "ub.sld": {"words": "sng_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "sng_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "sng_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "sng_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "db.sld": {"words": "sng_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "sng_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "sng_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "sng_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "ydl": {
    "ub.sld": {"words": "ydl_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "ydl_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "ydl_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "ydl_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "db.sld": {"words": "ydl_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "ydl_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "ydl_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "ydl_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "rap": {
    "ub.sld": {"words": "rap_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "rap_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "rap_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "rap_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "db.sld": {"words": "rap_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "rap_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "rap_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "rap_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "tlk": {
    "ub.sld": {"words": "tlk_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "tlk_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "tlk_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "tlk_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "db.sld": {"words": "tlk_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "tlk_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "tlk_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "tlk_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   }
  },
  "grat": {
   "sng": {
    "ub.sld": {"words": "sng_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "sng_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "sng_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "sng_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "db.sld": {"words": "sng_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "sng_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "sng_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "sng_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "ydl": {
    "ub.sld": {"words": "ydl_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "ydl_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "ydl_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "ydl_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "db.sld": {"words": "ydl_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "ydl_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "ydl_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "ydl_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "rap": {
    "ub.sld": {"words": "rap_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "rap_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "rap_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "rap_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "db.sld": {"words": "rap_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "rap_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "rap_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "rap_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "tlk": {
    "ub.sld": {"words": "tlk_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "tlk_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "tlk_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "tlk_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "db.sld": {"words": "tlk_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "tlk_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "tlk_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "tlk_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   }
  },
  "meta": {
   "sng": {
    "ub.sld": {"words": "sng_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "sng_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "sng_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "sng_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "db.sld": {"words": "sng_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "sng_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "sng_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "sng_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "ydl": {
    "ub.sld": {"words": "ydl_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "ydl_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "ydl_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "ydl_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "db.sld": {"words": "ydl_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "ydl_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "ydl_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "ydl_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "rap": {
    "ub.sld": {"words": "rap_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "rap_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "rap_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "rap_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "db.sld": {"words": "rap_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "rap_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "rap_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "rap_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "tlk": {
    "ub.sld": {"words": "tlk_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "tlk_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "tlk_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "tlk_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "db.sld": {"words": "tlk_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "tlk_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "tlk_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "tlk_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   }
  }
 }
};
