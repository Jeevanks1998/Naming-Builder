/* Campaign name generator: load the dictionary, upload an entity Excel, build the names, export.
   Nothing is hardcoded: column definitions come from config/naming.json,
   entities and values come from the uploaded dictionary. */
(function () {
  var NS = window.NS;
  var $ = function (id) { return document.getElementById(id); };
  var state = {
    cfg: null,
    entities: [],
    entity: '',
    db: { dict: {} },
    dictName: '',
    raw: [], headers: [], map: {}, fileName: '', hasAdset: false, results: []
  };

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function toast(msg, err) {
    var t = $('toast');
    t.textContent = msg;
    t.className = 'toast' + (err ? ' err' : '');
    t.hidden = false;
    clearTimeout(toast.timer);
    toast.timer = setTimeout(function () { t.hidden = true; }, 3500);
  }

  function hasDictionary() { return Object.keys(state.db.dict).length > 0; }

  /* Match a column header to a naming column (label or key), ignoring case, spaces and symbols */
  function matchHeader(h) {
    var n = NS.norm(h).replace(/[^a-z0-9]/g, '');
    for (var i = 0; i < NS.ALL_COLS.length; i++) {
      var c = NS.ALL_COLS[i];
      if (NS.norm(c.label).replace(/[^a-z0-9]/g, '') === n || NS.norm(c.key) === n) return c;
    }
    return null;
  }

  /* Excel dates and dd/mm/yyyy or ddmmyyyy text become yyyy-mm-dd, which the engine expects */
  function toISO(v) {
    if (v instanceof Date && !isNaN(v)) {
      return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2) + '-' + ('0' + v.getDate()).slice(-2);
    }
    var s = String(v || '').trim(), m;
    if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return m[0];
    if ((m = s.match(/^(\d{1,2})[\/.](\d{1,2})[\/.](\d{4})$/))) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    if ((m = s.match(/^(\d{2})(\d{2})(\d{4})$/))) return m[3] + '-' + m[2] + '-' + m[1];
    return s;
  }

  function readFile(file, done) {
    if (typeof XLSX === 'undefined') { toast('Excel library did not load (js/vendor/xlsx.full.min.js).', true); return; }
    var fr = new FileReader();
    fr.onload = function (e) {
      try {
        var wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: true });
        var ws = wb.Sheets[wb.SheetNames[0]];
        done(XLSX.utils.sheet_to_json(ws, { defval: '', raw: true }));
      } catch (err) {
        toast('Could not read this file: ' + err.message, true);
      }
    };
    fr.readAsArrayBuffer(file);
  }

  function loadSheet(file) {
    if (!state.cfg) { toast('Configuration not loaded yet', true); return; }
    readFile(file, function (data) {
      if (!data.length) { toast('The first sheet has no rows', true); return; }
      var headers = Object.keys(data[0]), map = {}, unknown = [];
      headers.forEach(function (h) {
        var c = matchHeader(h);
        if (c) map[h] = c; else unknown.push(h);
      });
      if (!Object.keys(map).length) { toast('No known column names found.', true); return; }
      state.raw = data;
      state.headers = headers;
      state.map = map;
      state.fileName = file.name;
      var adKeys = NS.ADSET_COLS.map(function (c) { return c.key; });
      state.hasAdset = Object.keys(map).some(function (h) { return adKeys.indexOf(map[h].key) > -1; });
      $('upInfo').textContent = file.name + ' · ' + data.length + ' rows · ' + Object.keys(map).length +
        ' columns matched' + (unknown.length ? ' · ' + unknown.length + ' ignored' : '');
      generate();
    });
  }

  /* Column values for one row, keyed the way the naming engine expects */
  function valuesOf(d) {
    var v = {};
    Object.keys(state.map).forEach(function (h) {
      var c = state.map[h];
      v[c.key] = c.type === 'date' ? toISO(d[h]) : String(d[h]).trim();
    });
    return v;
  }

  function generate() {
    state.results = state.raw.map(function (d, i) {
      var values = valuesOf(d);
      var camp = NS.campaignName(state.db, values, state.entity);
      var ad = state.hasAdset ? NS.adsetName(state.db, values, state.entity) : null;
      var issues = camp.errors.concat(ad ? ad.errors : []);
      return { n: i + 1, camp: camp.name, ad: ad ? ad.name : '', issues: issues };
    });
    render();
  }

  function render() {
    var total = state.results.length;
    var built = state.results.filter(function (r) { return r.camp; }).length;
    var needs = state.results.filter(function (r) { return r.issues.length; }).length;
    var ready = hasDictionary() && !!state.entity && total > 0;
    $('exportBtn').disabled = !ready;

    var msg = '';
    if (!hasDictionary()) msg = 'Load the dictionary first.';
    else if (!state.entity) msg = 'Choose an entity.';
    else if (total) {
      msg = built + ' of ' + total + ' campaign names built' +
        (needs ? ' · ' + needs + (needs > 1 ? ' rows need' : ' row needs') + ' a value' : ' · all rows complete');
    }
    $('summary').textContent = msg;

    if (!total) {
      $('rows').innerHTML = '<tr><td colspan="4" class="muted">Upload an Excel file to see the names.</td></tr>';
      return;
    }
    $('rows').innerHTML = state.results.map(function (r) {
      var camp = r.camp ? '<td class="name">' + esc(r.camp) + '</td>' : '<td class="muted">Waiting for values</td>';
      var ad = !state.hasAdset ? '<td class="muted">—</td>'
        : r.ad ? '<td class="name">' + esc(r.ad) + '</td>' : '<td class="muted">Waiting for values</td>';
      var issues = r.issues.length
        ? '<td class="bad">' + esc(r.issues.slice(0, 3).join('; ')) + (r.issues.length > 3 ? ' …' : '') + '</td>'
        : '<td><span class="pill">Complete</span></td>';
      return '<tr><td>' + r.n + '</td>' + camp + ad + issues + '</tr>';
    }).join('');
  }

  function exportXlsx() {
    var out = state.cfg.output;
    var rows = state.raw.map(function (d, i) {
      var o = {};
      state.headers.forEach(function (h) { o[h] = d[h]; });
      var r = state.results[i];
      o[out.campaign] = r.camp;
      o[out.adset] = state.hasAdset ? r.ad : '';
      o[out.issues] = r.issues.join('; ');
      return o;
    });
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Names');
    var stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, state.entity + '_names_' + stamp + '.xlsx');
  }

  /* Dictionary columns: Field, Label, Code, Scope, Entity, Active.
     Entities are the distinct values in the Entity column. */
  function loadDictionary(file) {
    readFile(file, function (data) {
      var dict = {}, entSet = {}, n = 0, skipped = 0;
      data.forEach(function (d) {
        var field = NS.norm(d.Field || d.field).replace(/\s+/g, '_');
        var label = String(d.Label || d.label || '').trim();
        var code = String(d.Code || d.code || '').trim();
        if (!field || !label || !code) { skipped++; return; }
        var scope = NS.norm(d.Scope || d.scope) === 'local' ? 'Local' : 'Global';
        var entity = String(d.Entity || d.entity || '').trim().toUpperCase();
        if (entity) entSet[entity] = true;
        var active = NS.norm(d.Active || d.active) !== 'no';
        (dict[field] = dict[field] || []).push({ label: label, code: code, scope: scope, entity: entity, active: active });
        n++;
      });
      if (!n) { toast('No dictionary rows found. Columns needed: Field, Label, Code, Scope, Entity, Active.', true); return; }

      state.db.dict = dict;
      state.entities = Object.keys(entSet).sort();
      state.dictName = file.name + ' · ' + n + ' values' + (skipped ? ' · ' + skipped + ' skipped' : '');
      $('dictInfo').textContent = state.dictName;
      populateEntities();
      generate();
      toast('Dictionary loaded');
    });
  }

  function populateEntities() {
    var keep = state.entities.indexOf(state.entity) > -1 ? state.entity : '';
    state.entity = keep;
    var opts = ['<option value="">' + (state.entities.length ? 'Choose an entity' : 'No entities in dictionary') + '</option>'];
    state.entities.forEach(function (e) {
      opts.push('<option value="' + esc(e) + '"' + (e === keep ? ' selected' : '') + '>' + esc(e) + '</option>');
    });
    $('entity').innerHTML = opts.join('');
    $('entity').disabled = !state.entities.length;
  }

  function bindDrop() {
    var drop = $('drop');
    drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('over'); });
    drop.addEventListener('dragleave', function () { drop.classList.remove('over'); });
    drop.addEventListener('drop', function (e) {
      e.preventDefault();
      drop.classList.remove('over');
      if (e.dataTransfer.files[0]) loadSheet(e.dataTransfer.files[0]);
    });
  }

  function applyConfig(cfg) {
    state.cfg = cfg;
    NS.configure(cfg);
    $('thCamp').textContent = cfg.output.campaign;
    $('thAdset').textContent = cfg.output.adset;
    $('thIssues').textContent = cfg.output.issues;
  }

  function init() {
    $('entity').addEventListener('change', function () {
      state.entity = this.value;
      generate();
    });
    $('sheetFile').addEventListener('change', function () {
      if (this.files[0]) loadSheet(this.files[0]);
      this.value = '';
    });
    $('dictFile').addEventListener('change', function () {
      if (this.files[0]) loadDictionary(this.files[0]);
      this.value = '';
    });
    $('exportBtn').addEventListener('click', exportXlsx);
    bindDrop();
    render();

    fetch('config/naming.json')
      .then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })
      .then(applyConfig)
      .catch(function () {
        toast('Could not load config/naming.json. Open the app through a web server, not as a file.', true);
      });
  }

  init();
})();
