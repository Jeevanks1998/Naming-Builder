/* Naming engine: builds campaign and ad set names from one row.
   Column definitions, separator and output names come from config/naming.json (see NS.configure).
   Rows store the values people type (e.g. "france"); codes come from the dictionary,
   so a dictionary change rebuilds every draft name automatically. */

var NS = window.NS || {};
window.NS = NS;

/* Called once with the parsed config/naming.json */
NS.configure = function (cfg) {
  NS.CAMPAIGN_COLS = cfg.campaignColumns;
  NS.ADSET_COLS = cfg.adsetColumns;
  NS.ALL_COLS = NS.CAMPAIGN_COLS.concat(NS.ADSET_COLS);
  NS.SEP = cfg.separator;
  NS.OUTPUT = cfg.output;
};

/* type: dict = must exist in the dictionary · label = free label, upper case, _ and spaces -> -
   date = yyyy-mm-dd stored, ddmmyyyy in the name · text = free text, lower case, blank -> na
   raw = free value used as typed (lower case), not checked against the dictionary */

NS.norm = function (s) { return String(s == null ? '' : s).trim().toLowerCase(); };

/* Find a dictionary entry for a typed value: match on label or code,
   global values for everyone, local values only for their entity. */
NS.lookup = function (db, field, value, entity) {
  var v = NS.norm(value);
  if (!v) return null;
  var list = db.dict[field] || [];
  for (var i = 0; i < list.length; i++) {
    var d = list[i];
    if (d.active === false) continue;
    if (d.scope === 'Local' && d.entity !== entity) continue;
    if (NS.norm(d.label) === v || NS.norm(d.code) === v) return d;
  }
  return null;
};

NS.fmtDate = function (iso) {
  if (!iso) return '';
  var m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[3] + m[2] + m[1];
  var d = new Date(iso);
  if (isNaN(d)) return '';
  return ('0' + d.getDate()).slice(-2) + ('0' + (d.getMonth() + 1)).slice(-2) + d.getFullYear();
};

/* One segment of a name: returns {code, ok, msg} */
NS.segment = function (db, col, row, entity) {
  var v = row[col.key];
  switch (col.type) {
    case 'dict': {
      if (!NS.norm(v)) return { code: '', ok: false, msg: 'Missing value' };
      var d = NS.lookup(db, col.dict, v, entity);
      if (!d) return { code: '', ok: false, msg: '“' + v + '” is not in the dictionary' };
      return { code: d.code, ok: true };
    }
    case 'label': {
      if (!NS.norm(v)) return { code: '', ok: false, msg: 'Missing label' };
      return { code: String(v).trim().toUpperCase().replace(/[\s_]+/g, '-'), ok: true };
    }
    case 'date': {
      var f = NS.fmtDate(v);
      return f ? { code: f, ok: true } : { code: '', ok: false, msg: 'Missing date' };
    }
    case 'raw': {
      if (!NS.norm(v)) return { code: '', ok: false, msg: 'Missing value' };
      return { code: NS.norm(v).replace(/\s+/g, '-'), ok: true };
    }
    default: { // text
      return { code: NS.norm(v) ? NS.norm(v).replace(/[\s_]+/g, '-') : 'na', ok: true };
    }
  }
};

NS.buildName = function (db, cols, row, entity) {
  var segs = [], errors = [];
  cols.forEach(function (c) {
    if (c.inName === false) return;
    var s = NS.segment(db, c, row, entity);
    s.col = c; s.value = row[c.key];
    segs.push(s);
    if (!s.ok) errors.push(c.label + ': ' + s.msg);
  });
  return {
    name: errors.length ? '' : segs.map(function (s) { return s.code; }).join(NS.SEP),
    preview: segs.map(function (s) { return s.ok ? s.code : '?'; }).join(NS.SEP),
    segments: segs, errors: errors
  };
};

NS.campaignName = function (db, row, entity) { return NS.buildName(db, NS.CAMPAIGN_COLS, row, entity); };
NS.adsetName = function (db, row, entity) { return NS.buildName(db, NS.ADSET_COLS, row, entity); };

/* Per-column validation used to colour cells (also checks columns not in the name) */
NS.cellCheck = function (db, col, row, entity) {
  if (col.inName === false && col.type === 'dict') {
    if (!NS.norm(row[col.key])) return { ok: false, msg: 'Missing value' };
    return NS.lookup(db, col.dict, row[col.key], entity) ? { ok: true } : { ok: false, msg: 'Not in the dictionary' };
  }
  return NS.segment(db, col, row, entity);
};

NS.rowErrors = function (db, row, entity) {
  var n = 0;
  NS.ALL_COLS.forEach(function (c) { if (!NS.cellCheck(db, c, row, entity).ok) n++; });
  return n;
};
