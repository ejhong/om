// The OM page's om, written by gen_om_presets.py from bmm.py, which copies the notes' SIDDHI: don't edit by hand
const OM = {
 "tune": 2,
 "fall": 0.06,
 "voices": ["sng", "ydl", "rap", "tlk"],
 "types": {
  "smad": ["nrm", "fls"],
  "grat": ["nrm", "mdl"],
  "nndl": ["opr", "fls"],
  "meta": ["opr", "mdl"]
 },
 "states": {
  "sng": ["ub.vbr", "ub.sld", "df.vbr", "df.sld", "db.vbr", "db.sld", "uf.vbr", "uf.sld"],
  "ydl": ["db.sld", "db.vbr", "uf.sld", "uf.vbr", "ub.sld", "ub.vbr", "df.sld", "df.vbr"],
  "rap": ["df.sld", "df.vbr", "ub.sld", "ub.vbr", "uf.sld", "uf.vbr", "db.sld", "db.vbr"],
  "tlk": ["uf.vbr", "uf.sld", "db.vbr", "db.sld", "df.vbr", "df.sld", "ub.vbr", "ub.sld"]
 },
 "steps": [
  {
   "label": "+A",
   "sound": "A",
   "trj": -0.7,
   "from": 0.0,
   "breath": "e",
   "voices": ["sng"],
   "turn": {"ub.sld": "ub.sld", "ub.vbr": "ub.vbr", "db.sld": "db.sld", "db.vbr": "db.vbr", "df.sld": "df.sld", "df.vbr": "df.vbr", "uf.sld": "uf.sld", "uf.vbr": "uf.vbr"}
  },
  {
   "label": "-U",
   "sound": "U",
   "trj": 0.0,
   "breath": "e",
   "voices": ["rap"],
   "turn": {"ub.sld": "df.vbr", "ub.vbr": "df.sld", "db.sld": "uf.vbr", "db.vbr": "uf.sld", "df.sld": "ub.vbr", "df.vbr": "ub.sld", "uf.sld": "db.vbr", "uf.vbr": "db.sld"}
  },
  {
   "label": "-M",
   "sound": "M",
   "trj": 0.2,
   "breath": "e",
   "voices": ["ydl"],
   "turn": {"ub.sld": "df.vbr", "ub.vbr": "df.sld", "db.sld": "uf.vbr", "db.vbr": "uf.sld", "df.sld": "ub.vbr", "df.vbr": "ub.sld", "uf.sld": "db.vbr", "uf.vbr": "db.sld"}
  },
  {
   "label": "+N",
   "sound": "N",
   "trj": 0.0,
   "breath": "",
   "voices": ["tlk"],
   "turn": {"ub.sld": "ub.sld", "ub.vbr": "ub.vbr", "db.sld": "db.sld", "db.vbr": "db.vbr", "df.sld": "df.sld", "df.vbr": "df.vbr", "uf.sld": "uf.sld", "uf.vbr": "uf.vbr"}
  },
  {
   "label": "-N",
   "sound": "N",
   "trj": 0.0,
   "breath": "i",
   "voices": ["tlk"],
   "turn": {"ub.sld": "df.vbr", "ub.vbr": "df.sld", "db.sld": "uf.vbr", "db.vbr": "uf.sld", "df.sld": "ub.vbr", "df.vbr": "ub.sld", "uf.sld": "db.vbr", "uf.vbr": "db.sld"}
  },
  {
   "label": "+M",
   "sound": "M",
   "trj": -0.2,
   "breath": "i",
   "voices": ["ydl"],
   "turn": {"ub.sld": "ub.sld", "ub.vbr": "ub.vbr", "db.sld": "db.sld", "db.vbr": "db.vbr", "df.sld": "df.sld", "df.vbr": "df.vbr", "uf.sld": "uf.sld", "uf.vbr": "uf.vbr"}
  },
  {
   "label": "+U",
   "sound": "U",
   "trj": 0.0,
   "breath": "i",
   "voices": ["rap"],
   "turn": {"ub.sld": "ub.sld", "ub.vbr": "ub.vbr", "db.sld": "db.sld", "db.vbr": "db.vbr", "df.sld": "df.sld", "df.vbr": "df.vbr", "uf.sld": "uf.sld", "uf.vbr": "uf.vbr"}
  },
  {
   "label": "-A",
   "sound": "A",
   "trj": 0.7,
   "to": 0.0,
   "breath": "",
   "voices": ["sng"],
   "turn": {"ub.sld": "df.vbr", "ub.vbr": "df.sld", "db.sld": "uf.vbr", "db.vbr": "uf.sld", "df.sld": "ub.vbr", "df.vbr": "ub.sld", "uf.sld": "db.vbr", "uf.vbr": "db.sld"}
  }
 ],
 "notes": {
  "smad": {
   "sng": {
    "ub.sld": {"words": "sng_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "sng_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "db.sld": {"words": "sng_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "sng_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "sng_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "sng_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "sng_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "sng_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "ydl": {
    "ub.sld": {"words": "ydl_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "ydl_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "db.sld": {"words": "ydl_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "ydl_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "ydl_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "ydl_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "ydl_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "ydl_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "rap": {
    "ub.sld": {"words": "rap_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "rap_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "db.sld": {"words": "rap_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "rap_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "rap_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "rap_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "rap_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "rap_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "tlk": {
    "ub.sld": {"words": "tlk_nrm.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "tlk_nrm.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "db.sld": {"words": "tlk_nrm.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "tlk_nrm.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "tlk_nrm.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "tlk_nrm.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "tlk_nrm.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "tlk_nrm.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   }
  },
  "grat": {
   "sng": {
    "ub.sld": {"words": "sng_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "sng_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "db.sld": {"words": "sng_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "sng_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "sng_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "sng_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "sng_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "sng_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "ydl": {
    "ub.sld": {"words": "ydl_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "ydl_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "db.sld": {"words": "ydl_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "ydl_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "ydl_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "ydl_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "ydl_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "ydl_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "rap": {
    "ub.sld": {"words": "rap_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "rap_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "db.sld": {"words": "rap_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "rap_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "rap_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "rap_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "rap_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "rap_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "tlk": {
    "ub.sld": {"words": "tlk_nrm.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "tlk_nrm.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "db.sld": {"words": "tlk_nrm.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "tlk_nrm.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "tlk_nrm.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "tlk_nrm.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "tlk_nrm.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "tlk_nrm.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   }
  },
  "nndl": {
   "sng": {
    "ub.sld": {"words": "sng_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "sng_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "db.sld": {"words": "sng_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "sng_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "sng_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "sng_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "sng_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "sng_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "ydl": {
    "ub.sld": {"words": "ydl_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "ydl_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "db.sld": {"words": "ydl_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "ydl_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "ydl_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "ydl_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "ydl_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "ydl_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "rap": {
    "ub.sld": {"words": "rap_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "rap_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "db.sld": {"words": "rap_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "rap_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "rap_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "rap_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "rap_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "rap_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   },
   "tlk": {
    "ub.sld": {"words": "tlk_opr.fls.sld.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "ub.vbr": {"words": "tlk_opr.fls.vbr.oct+1.key1.scl1", "midi": 72, "note": "C5"},
    "db.sld": {"words": "tlk_opr.fls.sld.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "db.vbr": {"words": "tlk_opr.fls.vbr.oct-1.key8.scl1", "midi": 72, "note": "C5"},
    "df.sld": {"words": "tlk_opr.fls.sld.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "df.vbr": {"words": "tlk_opr.fls.vbr.oct-1.key1.scl8", "midi": 72, "note": "C5"},
    "uf.sld": {"words": "tlk_opr.fls.sld.oct-2.key8.scl8", "midi": 72, "note": "C5"},
    "uf.vbr": {"words": "tlk_opr.fls.vbr.oct-2.key8.scl8", "midi": 72, "note": "C5"}
   }
  },
  "meta": {
   "sng": {
    "ub.sld": {"words": "sng_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "sng_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "db.sld": {"words": "sng_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "sng_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "sng_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "sng_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "sng_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "sng_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "ydl": {
    "ub.sld": {"words": "ydl_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "ydl_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "db.sld": {"words": "ydl_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "ydl_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "ydl_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "ydl_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "ydl_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "ydl_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "rap": {
    "ub.sld": {"words": "rap_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "rap_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "db.sld": {"words": "rap_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "rap_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "rap_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "rap_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "rap_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "rap_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   },
   "tlk": {
    "ub.sld": {"words": "tlk_opr.mdl.sld.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "ub.vbr": {"words": "tlk_opr.mdl.vbr.oct+1.key1.scl1", "midi": 60, "note": "C4"},
    "db.sld": {"words": "tlk_opr.mdl.sld.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "db.vbr": {"words": "tlk_opr.mdl.vbr.oct-1.key8.scl1", "midi": 60, "note": "C4"},
    "df.sld": {"words": "tlk_opr.mdl.sld.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "df.vbr": {"words": "tlk_opr.mdl.vbr.oct-1.key1.scl8", "midi": 60, "note": "C4"},
    "uf.sld": {"words": "tlk_opr.mdl.sld.oct-2.key8.scl8", "midi": 60, "note": "C4"},
    "uf.vbr": {"words": "tlk_opr.mdl.vbr.oct-2.key8.scl8", "midi": 60, "note": "C4"}
   }
  }
 },
 "basic": {"smad.act": "vbr", "grat.act": "sld", "nndl.act": "sld", "meta.act": "vbr", "meta.mdn": "sld", "nndl.mdn": "vbr", "grat.mdn": "vbr", "smad.mdn": "sld"}
};
