(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };
  var E = SheetEngine, W = SheetIO;
  var PAGE = 200;
  var EXCEL = ['xlsx', 'xlsm', 'xlsb', 'xls', 'xltx', 'xltm', 'xlt', 'ods', 'fods'], TEXT = ['csv', 'tsv', 'txt'];

  // side: { file, format, sheets: [{name, rows, headerRow, textInput}], idx, sample }
  var state = { a: null, b: null, cfg: null, out: null, filter: 'breaks', shown: PAGE, problem: '', note: '', step: 'ingest',
    trained: null, model: null, accepted: [], feedback: [], decisions: {}, proposals: null, minScore: 0.6, featOn: null };
  var STEPS = [['ingest', 'Ingest'], ['configure', 'Configure'], ['reconcile', 'Reconcile'], ['train', 'Train'], ['analyze', 'Analyze'], ['predict', 'Predict']];
  var MODEL_KEY = 'recon.model.v1';
  var downloads;

  function el(tag, attrs, kids) {
    var e = document.createElement(tag);
    if (attrs) for (var k in attrs) {
      if (k === 'text') e.textContent = attrs[k];
      else if (k === 'class') e.className = attrs[k];
      else if (k.slice(0, 2) === 'on') e.addEventListener(k.slice(2), attrs[k]);
      else if (attrs[k] !== false && attrs[k] != null) e.setAttribute(k, attrs[k] === true ? '' : attrs[k]);
    }
    (kids || []).forEach(function (c) { if (c != null) e.appendChild(typeof c === 'string' ? document.createTextNode(c) : c); });
    return e;
  }
  function plural(n, w) { return n.toLocaleString() + ' ' + w + (n === 1 ? '' : 's'); }
  function store(k, v) {
    try { if (v === undefined) return JSON.parse(localStorage.getItem(k) || 'null'); localStorage.setItem(k, JSON.stringify(v)); }
    catch (e) { return null; }
  }
  function fmtNum(n) {
    if (typeof n !== 'number' || !isFinite(n)) return '';
    return n.toLocaleString(undefined, { minimumFractionDigits: 0, maximumFractionDigits: 8 });
  }

  // ---------------------------------------------------------------------------
  // sides
  // ---------------------------------------------------------------------------
  function sheetOf(s) { return s.sheets[s.idx]; }
  function sideData(s) {
    var sh = sheetOf(s);
    var width = sh.rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    return {
      name: s.sample ? s.label : (s.sheets.length > 1 || s.sameFile ? sh.name : s.file.replace(/\.[^.]+$/, '')),
      headers: W.namedHeaders(sh.rows[sh.headerRow] || [], width),
      rows: W.dataOnly(sh.rows, sh.headerRow),
      firstDataRow: sh.headerRow + 2,
      textInput: sh.textInput
    };
  }
  function signature() {
    return ['a', 'b'].map(function (k) { return sideData(state[k]).headers.join('|'); }).join('||');
  }

  function loadSample() {
    var s = ReconSample.build(new Date());
    state.a = { file: 'Sample', format: 'sample', sample: true, label: s.a.name, sheets: [{ name: s.a.name, rows: s.a.rows, headerRow: 0 }], idx: 0 };
    state.b = { file: 'Sample', format: 'sample', sample: true, label: s.b.name, sheets: [{ name: s.b.name, rows: s.b.rows, headerRow: 0 }], idx: 0 };
    state.note = '';
    resetPairs();
    remap(true);
  }

  function ext(n) { var m = /\.([^.]+)$/.exec(n || ''); return m ? m[1].toLowerCase() : ''; }

  function readFile(file) {
    var x = ext(file.name);
    if (TEXT.indexOf(x) > -1) {
      return file.arrayBuffer().then(function (buf) {
        var t = new TextDecoder('utf-8').decode(buf);
        if (t.indexOf('\uFFFD') > -1) { try { t = new TextDecoder('windows-1252').decode(buf); } catch (e) { /* keep */ } }
        return [{ name: file.name.replace(/\.[^.]+$/, '').slice(0, 31) || 'Data', rows: W.parseCsv(t).rows, textInput: true }];
      });
    }
    if (EXCEL.indexOf(x) > -1 || !x) {
      if (!window.XLSX) return Promise.reject(new Error('the Excel reader did not load. Check your connection and reload, or save the sheet as CSV'));
      return file.arrayBuffer().then(function (buf) {
        var wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellNF: true });
        var d1904 = !!(wb.Workbook && wb.Workbook.WBProps && wb.Workbook.WBProps.date1904);
        return wb.SheetNames.map(function (n) { return { name: n, rows: W.sheetToRows(XLSX, wb.Sheets[n], d1904), textInput: false }; });
      });
    }
    return Promise.reject(new Error('it is not a spreadsheet. Use .xlsx, .xls, .ods or .csv'));
  }

  function openInto(which, file) {
    state.problem = '';
    renderBanner('Reading ' + file.name + '…');
    readFile(file).then(function (sheets) {
      sheets = sheets.filter(function (s) { return s.rows.some(function (r) { return r.some(function (v) { return v !== '' && v != null; }); }); });
      if (!sheets.length) throw new Error('it has no data');
      sheets.forEach(function (s) { s.headerRow = W.detectHeaderRow(s.rows); });
      var other = which === 'a' ? 'b' : 'a';
      state[which] = { file: file.name, format: ext(file.name), sheets: sheets, idx: 0 };
      state.note = '';
      // A workbook with two or more sheets holds both sides: always use its next sheet for the other side,
      // so a side from an earlier file is never compared with the new one by accident.
      if (sheets.length > 1) {
        state[other] = { file: file.name, format: ext(file.name), sheets: sheets, idx: 1, sameFile: true };
        state[which].sameFile = true;
        state.note = file.name + ' has ' + sheets.length + ' sheets, so Recon put "' + sheets[0].name + '" on side ' + which.toUpperCase() + ' and "' + sheets[1].name + '" on side ' + other.toUpperCase() + '. To compare with a sheet from another file instead, open that file for side ' + other.toUpperCase() + '.';
      } else if (state[other].sample) {
        state.note = 'Side ' + which.toUpperCase() + ' loaded. Now open the file for side ' + other.toUpperCase() + '; until then it still shows sample data.';
      }
      resetPairs();
      remap(false);
    }).catch(function (e) {
      state.problem = 'Could not read "' + file.name + '": ' + (e && e.message || e) + '.';
      render();
    });
  }

  // ---------------------------------------------------------------------------
  // mapping + running
  // ---------------------------------------------------------------------------
  function remap(force) {
    var A = sideData(state.a), B = sideData(state.b);
    var saved = !force && !state.a.sample && !state.b.sample ? store('recon.map.' + signature()) : null;
    state.cfg = saved || Recon.suggestMapping(A, B);
    state.cfgFrom = saved ? 'saved' : 'suggested';
    if (!state.cfg.keys.length && !state.cfg.compares.length) {
      var ha = A.headers, hb = B.headers;
      if (ha.length && hb.length) state.cfg.keys.push({ a: ha[0], b: hb[0] });
    }
    state.filter = 'breaks'; state.shown = PAGE;
    run();
  }

  function run() {
    var A = sideData(state.a), B = sideData(state.b);
    state.A = A; state.B = B;
    state.out = Recon.reconcile(A, B, state.cfg);
    applyAccepted();
    state.proposals = null;
    if (!state.a.sample && !state.b.sample) store('recon.map.' + signature(), state.cfg);
    render();
  }

  // ---------------------------------------------------------------------------
  // rendering
  // ---------------------------------------------------------------------------
  function render() {
    renderSteps(); renderBanner(); renderSources(); renderSetup(); renderResults();
    if (state.step === 'train') renderTrain();
    if (state.step === 'analyze') renderAnalyze();
    if (state.step === 'predict') renderPredict();
  }

  // ---------------------------------------------------------------------------
  // steps
  // ---------------------------------------------------------------------------
  function stepEnabled(id) {
    if (id === 'analyze') return !!state.trained;
    if (id === 'predict') return !!state.model;
    return true;
  }
  function go(id) {
    if (!stepEnabled(id)) return;
    state.step = id;
    try { history.replaceState(null, '', '#' + id); } catch (e) { /* ignore */ }
    render();
    window.scrollTo({ top: 0, behavior: 'auto' });
  }
  function renderSteps() {
    var ol = $('steps'); ol.innerHTML = '';
    STEPS.forEach(function (st, i) {
      ol.appendChild(el('li', {}, [el('button', { type: 'button', 'aria-current': state.step === st[0] ? 'step' : false, disabled: stepEnabled(st[0]) ? false : true,
        title: stepEnabled(st[0]) ? '' : (st[0] === 'analyze' ? 'Train a model first' : 'Train a model first (step 04)'),
        onclick: function () { go(st[0]); } }, [el('span', { class: 'n', text: '0' + (i + 1) }), st[1]])]));
    });
    STEPS.forEach(function (st) { $('step-' + st[0]).hidden = state.step !== st[0]; });
    var idx = STEPS.findIndex(function (x) { return x[0] === state.step; });
    var back = $('backBtn'), next = $('nextBtn');
    back.hidden = idx === 0;
    back.textContent = idx > 0 ? '‹ ' + STEPS[idx - 1][1] : '';
    var nxt = STEPS[idx + 1];
    next.hidden = !nxt;
    if (nxt) {
      next.textContent = 'Next: ' + nxt[1] + ' ›';
      next.disabled = !stepEnabled(nxt[0]);
      next.title = next.disabled ? 'Train a model first' : '';
    }
  }

  function renderBanner(text) {
    var b = $('banner');
    b.innerHTML = '';
    b.hidden = !text && !state.problem && state.step !== 'ingest';
    if (text) { b.className = 'note'; b.textContent = text; return; }
    if (state.problem) { b.className = 'note problem'; b.textContent = state.problem; return; }
    if (state.note) { b.className = 'note sample'; b.textContent = state.note; return; }
    if (state.a.sample && state.b.sample) {
      b.className = 'note sample';
      b.appendChild(el('b', { text: 'Sample data: ' }));
      b.appendChild(document.createTextNode('a month of crypto transactions, internal ledger against custody statement. Some statement rows came without a transaction hash, and there are planted breaks: a short amount, a late settlement, a wrong asset, a missing and an unbooked transaction and a double booking. Open your own files for side A and B, or one workbook that has both sheets.'));
      return;
    }
    b.className = 'note';
    b.textContent = state.cfgFrom === 'saved' ? 'Matching setup restored from the last time you reconciled files with these columns.' : 'Recon suggested how to match these files from their columns and values. Check “How to match” below.';
  }

  function renderSources() {
    ['a', 'b'].forEach(function (k) {
      var s = state[k], box = $(k === 'a' ? 'srcA' : 'srcB');
      var sh = sheetOf(s);
      box.innerHTML = '';
      var data = k === 'a' ? state.A : state.B;
      box.appendChild(el('div', { class: 'head' }, [
        el('span', { class: 'tag', text: 'Side ' + k.toUpperCase() }),
        el('button', { type: 'button', class: 'btn small', text: s.sample ? 'Open file for ' + k.toUpperCase() : 'Open another file', onclick: function () { $(k === 'a' ? 'fileA' : 'fileB').click(); } })
      ]));
      box.appendChild(el('div', { class: 'file', text: s.sample ? s.label + ' (sample)' : s.file }));
      var ctl = el('div', { class: 'ctl' });
      var sel = el('select', { id: 'sheet' + k, 'aria-label': 'Sheet for side ' + k.toUpperCase(), disabled: s.sheets.length < 2 ? true : false });
      s.sheets.forEach(function (x, i) { sel.appendChild(el('option', { value: i, text: x.name })); });
      sel.value = s.idx;
      sel.addEventListener('change', function () { s.idx = +this.value; state.note = ''; remap(false); });
      var hr = el('input', { type: 'number', id: 'hdr' + k, min: '1', value: sh.headerRow + 1, 'aria-label': 'Header row for side ' + k.toUpperCase() });
      hr.addEventListener('change', function () {
        var v = Math.round(+this.value) - 1;
        if (isNaN(v)) return;
        sh.headerRow = Math.max(0, Math.min(sh.rows.length - 1, v));
        remap(false);
      });
      ctl.appendChild(el('label', { class: 'lbl' }, ['Sheet', sel]));
      ctl.appendChild(el('label', { class: 'lbl' }, ['Header row', hr]));
      box.appendChild(ctl);
      var n = data ? data.rows.filter(function (r) { return r.some(function (v) { return v !== '' && v != null; }); }).length : 0;
      box.appendChild(el('div', { class: 'meta', text: plural(n, 'row') + ' · ' + plural(data ? data.headers.length : 0, 'column') }));
    });
  }

  function options(sel, headers, value, allowNone) {
    sel.innerHTML = '';
    if (allowNone) sel.appendChild(el('option', { value: '', text: '(none)' }));
    headers.forEach(function (h) { sel.appendChild(el('option', { value: h, text: h })); });
    sel.value = value || '';
    return sel;
  }

  function renderSetup() {
    var A = state.A, B = state.B, cfg = state.cfg;
    var keys = $('keys'); keys.innerHTML = '';
    cfg.keys.forEach(function (k, i) {
      var sa = options(el('select', { class: 'a', 'aria-label': 'Match column in A' }), A.headers, k.a);
      var sb = options(el('select', { class: 'b', 'aria-label': 'Match column in B' }), B.headers, k.b);
      sa.addEventListener('change', function () { k.a = this.value; run(); });
      sb.addEventListener('change', function () { k.b = this.value; run(); });
      keys.appendChild(el('div', { class: 'pair key' }, [sa, el('span', { class: 'eq', text: '=' }), sb,
        el('button', { type: 'button', class: 'icon-btn', text: '✕', 'aria-label': 'Remove', onclick: function () { cfg.keys.splice(i, 1); run(); } })]));
    });
    if (!cfg.keys.length) keys.appendChild(el('div', { class: 'muted', style: 'font-size:14px', text: 'No ID column: rows are paired when all compared values agree.' }));
    $('keyHint').textContent = cfg.keys.length ? 'IDs are matched ignoring case, spaces and a leading 0x.' : '';

    var cmps = $('compares'); cmps.innerHTML = '';
    cfg.compares.forEach(function (c, i) {
      var sa = options(el('select', { class: 'a', 'aria-label': 'Column in A' }), A.headers, c.a);
      var sb = options(el('select', { class: 'b', 'aria-label': 'Column in B' }), B.headers, c.b);
      var type = el('select', { 'aria-label': 'Compare as' });
      [['number', 'Number'], ['date', 'Date'], ['text', 'Text']].forEach(function (t) { type.appendChild(el('option', { value: t[0], text: t[1] })); });
      type.value = c.type;
      var tol = el('input', { type: 'number', min: '0', step: 'any', value: c.tol || 0, 'aria-label': c.type === 'date' ? 'Tolerance in days' : 'Tolerance', title: c.type === 'date' ? 'Allowed difference in days' : 'Allowed difference', disabled: c.type === 'text' ? true : false });
      var sign = el('select', { 'aria-label': 'Sign convention', title: 'Bank exports often show a payment as −100 where the ledger books +100', disabled: c.type !== 'number' ? true : false });
      [['same', 'Same sign'], ['flip', 'Opposite sign'], ['abs', 'Ignore sign']].forEach(function (t) { sign.appendChild(el('option', { value: t[0], text: t[1] })); });
      sign.value = c.flip ? 'flip' : c.abs ? 'abs' : 'same';
      sa.addEventListener('change', function () { c.a = this.value; run(); });
      sb.addEventListener('change', function () { c.b = this.value; run(); });
      type.addEventListener('change', function () { c.type = this.value; c.tol = this.value === 'date' ? 1 : 0; run(); });
      tol.addEventListener('change', function () { c.tol = Math.max(0, +this.value || 0); run(); });
      sign.addEventListener('change', function () {
        c.flip = this.value === 'flip'; c.abs = this.value === 'abs';
        if (cfg.amount && cfg.amount.a === c.a && cfg.amount.b === c.b) { cfg.amount.flip = c.flip; cfg.amount.abs = c.abs; }
        run();
      });
      cmps.appendChild(el('div', { class: 'pair' }, [sa, el('span', { class: 'eq', text: '=' }), sb, type,
        el('label', { class: 'lbl tol', style: 'display:flex;gap:4px;align-items:center' + (c.type === 'text' ? ';visibility:hidden' : '') }, [c.type === 'date' ? '± days' : '±', tol]),
        c.type === 'number' ? sign : el('span', { 'aria-hidden': 'true' }),
        el('button', { type: 'button', class: 'icon-btn', text: '✕', 'aria-label': 'Remove', onclick: function () { cfg.compares.splice(i, 1); run(); } })]));
    });

    options($('amtA'), A.headers, cfg.amount && cfg.amount.a, true);
    options($('amtB'), B.headers, cfg.amount && cfg.amount.b, true);
    options($('grpA'), A.headers, cfg.group && cfg.group.a, true);
    options($('grpB'), B.headers, cfg.group && cfg.group.b, true);
    $('fallback').checked = !!cfg.fallback;
  }

  var FILTERS = [
    ['breaks', 'All breaks', function (r) { return r.status !== 'matched'; }],
    ['mismatch', 'Value breaks', function (r) { return r.status === 'mismatch'; }],
    ['missing_in_b', 'Missing in B', function (r) { return r.status === 'missing_in_b'; }],
    ['missing_in_a', 'Missing in A', function (r) { return r.status === 'missing_in_a'; }],
    ['duplicate', 'Duplicates', function (r) { return r.status === 'duplicate'; }],
    ['matched_no_key', 'Paired without ID', function (r) { return r.status === 'matched_no_key'; }],
    ['matched_ml', 'Matched by model', function (r) { return r.status === 'matched_ml'; }],
    ['matched', 'Matched', function (r) { return r.status === 'matched'; }]
  ];

  function listFor(f) {
    var out = state.out;
    var all = out.results.concat(out.duplicates);
    var def = FILTERS.filter(function (x) { return x[0] === f; })[0];
    return all.filter(def[2]);
  }

  function renderResults() {
    var out = state.out;
    var pb = $('problems');
    if (out.problems && out.problems.length) {
      pb.hidden = false; pb.textContent = out.problems.join(' ');
      ['tiles', 'totals', 'items', 'filters', 'totFoot'].forEach(function (id) { $(id).innerHTML = ''; });
      return;
    }
    pb.hidden = true;
    var st = out.stats;
    var tiles = $('tiles'); tiles.innerHTML = '';
    [['matched', st.matched + st.matchedNoKey + (st.matchedMl || 0), 'matched' + (st.matchedMl ? ' (' + st.matchedMl + ' by model)' : ''), 'ok'],
     ['mismatch', st.mismatch, 'value breaks', st.mismatch ? 'err' : 'ok'],
     ['missing_in_b', st.missingInB, 'in A, missing in B', st.missingInB ? 'err' : 'ok'],
     ['missing_in_a', st.missingInA, 'in B, missing in A', st.missingInA ? 'err' : 'ok'],
     ['duplicate', st.duplicatesA + st.duplicatesB, 'duplicate IDs', st.duplicatesA + st.duplicatesB ? 'warn' : 'ok']
    ].forEach(function (t) {
      tiles.appendChild(el('button', { type: 'button', class: 'tile ' + t[3], 'aria-pressed': String(state.filter === t[0]),
        onclick: function () { state.filter = t[0]; state.shown = PAGE; renderResults(); } }, [el('b', { text: t[1].toLocaleString() }), el('span', { text: t[2] })]));
    });

    // totals
    var tw = $('totals'); tw.innerHTML = '';
    var foot = $('totFoot');
    if (out.totals && out.totals.length) {
      var t = el('table', { class: 'totals' });
      t.appendChild(el('thead', {}, [el('tr', {}, [el('th', { text: state.cfg.group ? state.cfg.group.a : '' }), el('th', { text: 'A' }), el('th', { text: 'B' }), el('th', { text: 'Difference' })])]));
      var tb = el('tbody');
      out.totals.forEach(function (x) {
        tb.appendChild(el('tr', {}, [el('td', { text: x.group }), el('td', { text: fmtNum(x.a) }), el('td', { text: fmtNum(x.b) }),
          el('td', { class: x.diff === 0 ? 'good' : 'bad', text: x.diff === 0 ? '0 ✓' : (x.diff > 0 ? '+' : '') + fmtNum(x.diff) })]));
      });
      t.appendChild(tb);
      tw.appendChild(t);
      var off = out.totals.filter(function (x) { return x.diff !== 0; }).length;
      foot.textContent = off ? plural(off, 'group') + ' out of balance. The breaks list shows the rows behind each difference.' : 'All groups balance.';
    } else {
      foot.textContent = 'Choose an amount column under “Totals of” to compare totals.';
    }

    // filters
    var fb = $('filters'); fb.innerHTML = '';
    FILTERS.forEach(function (f) {
      var n = listFor(f[0]).length;
      if (!n && f[0] !== 'breaks' && f[0] !== state.filter) return;
      fb.appendChild(el('button', { type: 'button', 'aria-pressed': String(state.filter === f[0]), text: f[1] + ' ' + n.toLocaleString(),
        onclick: function () { state.filter = f[0]; state.shown = PAGE; renderResults(); } }));
    });

    var ul = $('items'); ul.innerHTML = '';
    var items = listFor(state.filter);
    if (!items.length) {
      ul.appendChild(el('li', { class: 'empty', text: state.filter === 'breaks' ? 'No breaks. Both sides agree.' : 'Nothing in this group.' }));
    } else {
      items.slice(0, state.shown).forEach(function (res) { ul.appendChild(item(res)); });
      if (items.length > state.shown) ul.appendChild(el('li', { class: 'more' }, [el('button', { type: 'button', class: 'btn', text: 'Show ' + Math.min(PAGE, items.length - state.shown) + ' more of ' + (items.length - state.shown).toLocaleString(), onclick: function () { state.shown += PAGE; renderResults(); } })]));
    }
    renderDownloads();
  }

  function keyText(res) {
    var k = state.cfg.keys[0];
    if (!k) return '';
    var ia = state.A.headers.indexOf(k.a), ib = state.B.headers.indexOf(k.b);
    var v = res.a && ia >= 0 ? res.a.r[ia] : res.b && ib >= 0 ? res.b.r[ib] : '';
    return E.display(v);
  }

  function item(res) {
    var cls = res.status === 'matched' ? 'ok' : res.status === 'matched_no_key' || res.status === 'matched_ml' || res.status === 'duplicate' ? 'warn' : '';
    var li = el('li', { class: 'item ' + cls });
    var key = keyText(res);
    li.appendChild(el('div', { class: 'line1' }, [
      el('span', { class: 'badge', text: ReconExport.LABEL[res.status] }),
      key ? el('span', { class: 'key', text: key }) : el('span', { class: 'key muted', text: 'no ID' }),
      el('span', { class: 'rows', text: [res.a ? 'A row ' + res.a.row : '', res.b ? 'B row ' + res.b.row : ''].filter(Boolean).join(' · ') })
    ]));
    var why = ReconExport.explain(res);
    if (why && res.status !== 'mismatch') li.appendChild(el('div', { class: 'why', text: why }));
    // side-by-side compare of the compared columns
    var cmps = state.cfg.compares;
    if (cmps.length) {
      var t = el('table');
      t.appendChild(el('tr', {}, [el('th', { text: '' }), el('th', { text: 'A' }), el('th', { text: 'B' }), el('th', { text: '' })]));
      cmps.forEach(function (c) {
        var ia = state.A.headers.indexOf(c.a), ib = state.B.headers.indexOf(c.b);
        var field = c.a === c.b ? c.a : c.a + ' / ' + c.b;
        var d = res.diffs.filter(function (x) { return x.field === field; })[0];
        t.appendChild(el('tr', { class: d ? 'diff' : '' }, [
          el('th', { text: field }),
          el('td', { class: 'a', text: res.a && ia >= 0 ? E.display(res.a.r[ia]) : '—' }),
          el('td', { class: 'b', text: res.b && ib >= 0 ? E.display(res.b.r[ib]) : '—' }),
          el('td', { class: 'd', text: d ? d.note : '' })
        ]));
      });
      li.appendChild(el('div', { class: 'cmp' }, [t]));
    }
    return li;
  }


  // ---------------------------------------------------------------------------
  // match model: pairs the user accepted / rejected
  // ---------------------------------------------------------------------------
  function resetPairs() { state.accepted = []; state.feedback = []; state.decisions = {}; state.proposals = null; state.trained = null; mxRows = null; mxCols = null; }

  function applyAccepted() {
    var out = state.out;
    if (!out || (out.problems && out.problems.length) || !state.accepted.length) { if (out && out.stats) out.stats.matchedMl = 0; return; }
    var n = 0;
    state.accepted.forEach(function (p) {
      var ia = out.results.findIndex(function (r) { return r.status === 'missing_in_b' && r.a.row === p.aRow; });
      var ib = out.results.findIndex(function (r) { return r.status === 'missing_in_a' && r.b.row === p.bRow; });
      if (ia < 0 || ib < 0) return;
      var ra = out.results[ia].a, rb = out.results[ib].b;
      var diffs = [];
      state.cfg.compares.forEach(function (c) {
        var ca = state.A.headers.indexOf(c.a), cb = state.B.headers.indexOf(c.b);
        if (ca < 0 || cb < 0) return;
        var d = Recon.compareField(c, ra.r[ca], rb.r[cb]);
        if (d) { d.field = c.a === c.b ? c.a : c.a + ' / ' + c.b; d.colA = ca; d.colB = cb; diffs.push(d); }
      });
      var res = { status: 'matched_ml', a: ra, b: rb, diffs: diffs, via: 'model', score: p.score };
      out.results.splice(Math.max(ia, ib), 1);
      out.results.splice(Math.min(ia, ib), 1, res);
      n++;
    });
    out.stats.matchedMl = n;
    out.stats.missingInB -= n; out.stats.missingInA -= n;
  }

  function sideLabel(k) {
    var sd = state[k];
    if (sd.sample) return sd.label + ', sample';
    return sd.file + (sd.sheets.length > 1 ? ', sheet “' + sheetOf(sd).name + '”' : '');
  }

  function mlContext() { return ReconML.context(state.A, state.B, state.cfg); }

  function recByRow(side, row) {
    var res = state.out.results.filter(function (r) { return r[side] && r[side].row === row; })[0];
    return res ? res[side] : null;
  }

  function loadStoredModel() {
    var m = store(MODEL_KEY);
    if (m && m.model && m.model.w) { state.model = m.model; state.modelInfo = m.info; }
  }

  function modelInfoText() {
    if (!state.modelInfo) return '';
    var i = state.modelInfo;
    return 'Logistic regression on ' + i.inputs + ' inputs, trained on ' + i.pairs + ' ID-matched pairs' + (i.feedback ? ' and ' + i.feedback + ' of your answers' : '') + '; test AUC ' + fmt2(i.auc) + ', precision ' + pctTxt(i.precision) + ', recall ' + pctTxt(i.recall) + ' (' + new Date(i.at).toLocaleDateString() + ')';
  }
  function fmt2(v) { return isNaN(v) ? '–' : v.toFixed(2); }
  function pctTxt(v) { return isNaN(v) ? '–' : Math.round(v * 100) + ' %'; }

  function feedbackRecs() {
    return state.feedback.map(function (f) { return { a: recByRow('a', f.aRow), b: recByRow('b', f.bRow), label: f.label }; })
      .filter(function (f) { return f.a && f.b; });
  }

  function doTrain() {
    var st = $('trainStatus');
    if (state.out.problems && state.out.problems.length) { st.hidden = false; st.className = 'status bad'; st.textContent = 'Fix the matching setup in step 02 first.'; return; }
    var ctx = mlContext();
    var set = ReconML.trainingSet(ctx, state.out, feedbackRecs(), { augment: $('augment').checked });
    var feats = ReconML.FEATURES.filter(function (f) { return state.featOn ? state.featOn[f.id] !== false : true; }).map(function (f) { return f.id; });
    var t0 = performance.now();
    var res = ReconML.train(ctx, set, { features: feats, testShare: +$('testShare').value });
    if (res.error) { st.hidden = false; st.className = 'status bad'; st.textContent = res.error; return; }
    var ms = Math.round(performance.now() - t0);
    state.trained = res;
    state.model = res.model;
    state.modelInfo = { pairs: res.counts.pairs, feedback: res.counts.feedback, auc: res.test.auc, precision: res.test.precision, recall: res.test.recall,
      inputs: res.model.active.filter(Boolean).length, at: res.model.trainedAt };
    store(MODEL_KEY, { model: state.model, info: state.modelInfo });
    state.proposals = null;
    st.hidden = false; st.className = 'status ok';
    st.textContent = 'Trained in ' + ms + ' ms on ' + res.counts.samples.toLocaleString() + ' examples. The model is saved in this browser, so next month’s files can use it in step 06.';
    render();
  }

  function renderTrain() {
    var ctx = mlContext();
    var nPairs = state.out.results ? state.out.results.filter(function (r) { return r.via === 'key' && (r.status === 'matched' || r.status === 'mismatch'); }).length : 0;
    var left = state.out.results ? state.out.results.filter(function (r) { return r.status === 'missing_in_b' || r.status === 'missing_in_a'; }).length : 0;
    $('trainIntro').textContent = nPairs
      ? 'The model learns what a true pair looks like from the ' + nPairs.toLocaleString() + ' pairs matched by ID in step 03, using only amount, date, asset and text, never the ID. Then it can recognise pairs among the ' + left.toLocaleString() + ' rows that are still unmatched, where no ID links them.'
      : (state.cfg.keys.length
          ? 'No rows share an ID between side A (' + sideLabel('a') + ') and side B (' + sideLabel('b') + '), so there is nothing to learn from. Check in step 01 that both sides are the files you meant, and in step 02 that “Match rows on” names the ID columns.'
          : 'Training needs pairs that share an ID. Choose an ID column under “Match rows on” in step 02.');
    var list = $('featList'); list.innerHTML = '';
    if (!state.featOn) { state.featOn = {}; ReconML.FEATURES.forEach(function (f) { state.featOn[f.id] = true; }); }
    ReconML.FEATURES.forEach(function (f) {
      var av = ctx.available[f.id];
      var cb = el('input', { type: 'checkbox', id: 'f-' + f.id, disabled: av ? false : true });
      cb.checked = av && state.featOn[f.id] !== false;
      cb.addEventListener('change', function () { state.featOn[f.id] = this.checked; });
      list.appendChild(el('label', { class: 'feat' + (av ? '' : ' na'), for: 'f-' + f.id }, [cb, el('span', { text: f.label }), el('small', { text: av ? f.help : 'Not available: ' + (f.id === 'same_group' ? 'no asset/currency column chosen' : f.id === 'days_apart' ? 'no date column compared' : f.id.indexOf('text') === 0 || f.id === 'shared_ref' ? 'no text columns besides the ID' : 'no amount column compared') })]));
    });
    $('trainBtn').disabled = !nPairs;
    var k = $('kpis'); k.innerHTML = '';
    var d = $('dist'); d.innerHTML = ''; $('distLegend').innerHTML = ''; $('distNote').textContent = '';
    var tr = state.trained;
    if (!tr) {
      k.appendChild(el('div', { class: 'kpi', style: 'grid-column:1/-1' }, [el('span', { text: state.model ? 'A model from an earlier session is loaded: ' + modelInfoText() + '. Train again to fit it to these files.' : 'No model yet. Pick the inputs and press Train model.' })]));
      d.appendChild(el('p', { class: 'placeholder', text: 'The chart appears after training.' }));
      return;
    }
    [[fmt2(tr.test.auc), 'AUC on held-back pairs'], [pctTxt(tr.test.precision), 'precision (proposals that are right)'], [pctTxt(tr.test.recall), 'recall (true pairs found)'], [tr.counts.pairs.toLocaleString(), 'ID-matched pairs learned from']].forEach(function (x) {
      k.appendChild(el('div', { class: 'kpi' }, [el('b', { text: x[0] }), el('span', { text: x[1] })]));
    });
    $('distNote').textContent = tr.testScores.length.toLocaleString() + ' examples';
    d.appendChild(histogram(tr.testScores, tr.testLabels));
    var lg = $('distLegend');
    lg.appendChild(el('span', {}, [el('i', { style: 'background:var(--s1)' }), 'True pairs']));
    lg.appendChild(el('span', {}, [el('i', { style: 'background:var(--s2)' }), 'Wrong pairs']));
    lg.appendChild(el('span', { class: 'muted', text: 'Good separation: blue piles up on the right, orange on the left.' }));
  }

  // Histogram of model scores: two series, 10 bins, grouped bars.
  function histogram(scores, labels) {
    var bins = 10, W = 640, H = 220, padL = 40, padB = 34, padT = 10, padR = 10;
    var pos = new Array(bins).fill(0), neg = new Array(bins).fill(0);
    scores.forEach(function (s, i) { var b = Math.min(bins - 1, Math.floor(s * bins)); if (labels[i]) pos[b]++; else neg[b]++; });
    var max = Math.max(1, Math.max.apply(null, pos.concat(neg)));
    var nice = Math.pow(10, Math.floor(Math.log10(max)));
    var top = Math.ceil(max / nice) * nice;
    var ns = 'http://www.w3.org/2000/svg';
    var svg = document.createElementNS(ns, 'svg');
    svg.setAttribute('viewBox', '0 0 ' + W + ' ' + H); svg.setAttribute('class', 'chart'); svg.setAttribute('role', 'img');
    svg.setAttribute('aria-label', 'Histogram of model scores for true and wrong pairs');
    function add(tag, at, text) { var e = document.createElementNS(ns, tag); for (var k in at) e.setAttribute(k, at[k]); if (text != null) e.textContent = text; svg.appendChild(e); return e; }
    var pw = W - padL - padR, ph = H - padT - padB;
    for (var g = 0; g <= 4; g++) {
      var v = top * g / 4, y = padT + ph - ph * g / 4;
      add('line', { x1: padL, x2: W - padR, y1: y, y2: y, class: 'grid' });
      add('text', { x: padL - 6, y: y + 4, 'text-anchor': 'end' }, String(Math.round(v)));
    }
    var bw = pw / bins, gap = 2, barW = (bw - 8) / 2;
    for (var b = 0; b < bins; b++) {
      [[pos[b], 'var(--s1)', 'True pairs'], [neg[b], 'var(--s2)', 'Wrong pairs']].forEach(function (s, j) {
        var h = ph * s[0] / top, x = padL + b * bw + 4 + j * (barW + gap / 2);
        if (s[0] > 0) {
          var r = add('path', { d: roundTop(x, padT + ph - h, barW - gap / 2, h, 4), fill: s[1] });
          r.addEventListener('mousemove', function (e) { tip(e, s[2] + ': ' + s[0] + ' with score ' + (b * 10) + '–' + (b * 10 + 10) + ' %'); });
          r.addEventListener('mouseleave', hideTip);
        }
      });
      add('text', { x: padL + b * bw + bw / 2, y: H - padB + 16, 'text-anchor': 'middle' }, (b * 10) + '–' + (b * 10 + 10));
    }
    add('line', { x1: padL, x2: W - padR, y1: padT + ph, y2: padT + ph, class: 'axis' });
    add('text', { x: padL + pw / 2, y: H - 4, 'text-anchor': 'middle' }, 'Model score (%)');
    return svg;
  }
  function roundTop(x, y, w, h, r) {
    r = Math.min(r, w / 2, h);
    return 'M' + x + ',' + (y + h) + 'V' + (y + r) + 'Q' + x + ',' + y + ' ' + (x + r) + ',' + y + 'H' + (x + w - r) + 'Q' + (x + w) + ',' + y + ' ' + (x + w) + ',' + (y + r) + 'V' + (y + h) + 'Z';
  }
  function tip(e, text) { var t = $('tip'); t.hidden = false; t.textContent = text; t.style.left = (e.clientX + 12) + 'px'; t.style.top = (e.clientY + 12) + 'px'; }
  function hideTip() { $('tip').hidden = true; }

  var mxRows = null, mxCols = null;
  function renderAnalyze() {
    var tr = state.trained;
    if (!tr) return;
    var F = ReconML.FEATURES;
    var activeIdx = F.map(function (f, j) { return j; }).filter(function (j) { return tr.model.active[j]; });
    if (!mxRows) mxRows = {};
    if (!mxCols) mxCols = {};
    // pickers (like "Select responses / Select inputs")
    var sel = $('mxSel'); sel.innerHTML = '';
    function picker(label, items, map) {
      var on = items.filter(function (it) { return map[it.key] !== false; }).length;
      var menu = el('div', { class: 'menu' });
      items.forEach(function (it) {
        var cb = el('input', { type: 'checkbox' }); cb.checked = map[it.key] !== false;
        cb.addEventListener('change', function () { map[it.key] = this.checked; renderAnalyze(); });
        menu.appendChild(el('label', {}, [cb, it.label]));
      });
      return el('details', { class: 'pick' }, [el('summary', { text: label + ' · ' + on }), menu]);
    }
    sel.appendChild(picker('Groups (rows)', tr.matrix.map(function (m) { return { key: m.group, label: m.group }; }), mxRows));
    sel.appendChild(picker('Inputs (columns)', activeIdx.map(function (j) { return { key: F[j].id, label: F[j].label }; }), mxCols));

    var rows = tr.matrix.filter(function (m) { return mxRows[m.group] !== false; });
    var cols = activeIdx.filter(function (j) { return mxCols[F[j].id] !== false; });
    var t = el('table', { class: 'matrix' });
    var hr = el('tr', {}, [el('th', { text: '' })]);
    cols.forEach(function (j) { hr.appendChild(el('th', { text: F[j].label, title: F[j].help })); });
    hr.appendChild(el('th', { text: 'AUC' }));
    t.appendChild(el('thead', {}, [hr]));
    var tb = el('tbody');
    rows.forEach(function (m) {
      var r = el('tr', {}, [el('th', { text: m.group + (m.group === 'All transactions' ? '' : ''), title: m.n + ' true pairs' })]);
      cols.forEach(function (j) {
        var v = m.share[j], step = Math.min(6, Math.floor(v * 7));
        var c = el('td', { class: 'cell', text: Math.round(v * 100) + ' %', style: 'background:var(--seq-' + step + ');color:' + (step >= 4 ? 'var(--seq-ink-hi)' : 'var(--seq-ink-lo)') });
        c.addEventListener('mousemove', function (e) { tip(e, m.group + ' · ' + F[j].label + ': ' + (Math.round(v * 1000) / 10) + ' % of the model’s matching power'); });
        c.addEventListener('mouseleave', hideTip);
        r.appendChild(c);
      });
      r.appendChild(el('td', { class: 'q', text: fmt2(m.auc), title: m.n + ' true pairs in this group' }));
      tb.appendChild(r);
    });
    t.appendChild(tb);
    var mw = $('matrix'); mw.innerHTML = ''; mw.appendChild(t);
    var sc = $('scale'); sc.innerHTML = '';
    var bar = el('span', { class: 'bar' });
    for (var i = 0; i <= 6; i++) bar.appendChild(el('span', { style: 'background:var(--seq-' + i + ')' }));
    sc.appendChild(el('span', { text: '0 %' })); sc.appendChild(bar); sc.appendChild(el('span', { text: '100 %' }));
    sc.appendChild(el('span', { text: '· Each row adds up to 100 %. Inputs at 0 % add nothing the others don’t already tell the model.' }));

    // weights
    var ul = $('weights'); ul.innerHTML = '';
    var maxW = Math.max.apply(null, activeIdx.map(function (j) { return Math.abs(tr.model.w[j]); }).concat([1e-9]));
    activeIdx.forEach(function (j) {
      var w = tr.model.w[j], frac = Math.abs(w) / maxW * 50;
      var bar = el('i', { class: w < 0 ? 'neg' : '', style: w >= 0 ? 'left:50%;width:' + frac + '%' : 'right:50%;width:' + frac + '%' });
      ul.appendChild(el('li', {}, [el('span', { text: F[j].label }), el('span', { class: 'track' }, [bar]), el('span', { class: 'v', text: (w >= 0 ? '+' : '') + w.toFixed(2) })]));
    });

    // confusion
    var c = tr.test, box = $('confusion'); box.innerHTML = '';
    var ct = el('table', { class: 'conf' }, [
      el('tr', {}, [el('th', { text: '' }), el('th', { text: 'Model says pair' }), el('th', { text: 'Model says no' })]),
      el('tr', {}, [el('th', { text: 'True pair' }), el('td', { text: c.tp }), el('td', { text: c.fn })]),
      el('tr', {}, [el('th', { text: 'Wrong pair' }), el('td', { text: c.fp }), el('td', { text: c.tn })])
    ]);
    box.appendChild(el('div', { style: 'overflow-x:auto' }, [ct]));
    box.appendChild(el('p', { class: 'muted', style: 'font-size:13px;margin:0', text: 'Precision ' + pctTxt(c.precision) + ' · recall ' + pctTxt(c.recall) + ' · F1 ' + fmt2(c.f1) + '. In step 06 every proposal still needs your OK, so a wrong proposal costs one click, not a wrong booking.' }));
  }

  function computeProposals() {
    var out = state.out;
    var leftA = out.results.filter(function (r) { return r.status === 'missing_in_b'; }).map(function (r) { return r.a; });
    var leftB = out.results.filter(function (r) { return r.status === 'missing_in_a'; }).map(function (r) { return r.b; });
    state.proposals = ReconML.predict(state.model, mlContext(), leftA, leftB, { minScore: 0.5 });
    state.proposalsBase = { a: leftA.length, b: leftB.length };
  }

  function renderPredict() {
    var box = $('proposals'); box.innerHTML = '';
    if (!state.model) { box.appendChild(el('p', { class: 'placeholder', text: 'Train a model in step 04 first.' })); return; }
    if (state.out.problems && state.out.problems.length) { box.appendChild(el('p', { class: 'placeholder', text: 'Fix the matching setup in step 02 first.' })); return; }
    if (!state.proposals) computeProposals();
    $('predIntro').textContent = 'Model: ' + modelInfoText() + '. It scored every combination of the ' + state.proposalsBase.a + ' unmatched rows in A and ' + state.proposalsBase.b + ' in B and proposes the best one-to-one pairs. Accepted pairs count as matched in the workbook; your answers train the next model.';
    var shown = state.proposals.filter(function (p) { return p.score >= state.minScore; });
    var acc = state.accepted.length, rej = state.feedback.filter(function (f) { return !f.label; }).length;
    $('predSummary').textContent = shown.length + ' proposal' + (shown.length === 1 ? '' : 's') + ' at ' + Math.round(state.minScore * 100) + ' % or more · ' + acc + ' accepted · ' + rej + ' rejected';
    $('retrainBtn').disabled = !state.feedback.length;
    if (!shown.length) { box.appendChild(el('p', { class: 'placeholder', text: state.proposals.length ? 'No proposals at this level. Lower “Show from” to see weaker ones.' : 'Nothing left to pair: every unmatched row was checked and none looks like a counterpart.' })); return; }
    var ctx = mlContext();
    shown.forEach(function (p) {
      var key = p.a.row + '|' + p.b.row, dec = state.decisions[key];
      var row = el('div', { class: 'prop' + (dec === 1 ? ' accepted' : dec === 0 ? ' rejected' : '') });
      var acts = dec == null
        ? el('span', { class: 'acts' }, [
            el('button', { type: 'button', class: 'btn small', text: 'Reject', onclick: function () { decide(p, 0); } }),
            el('button', { type: 'button', class: 'btn small primary', text: 'Accept', onclick: function () { decide(p, 1); } })])
        : el('span', { class: 'acts' }, [el('span', { class: 'state', text: dec ? 'Accepted' : 'Rejected' }), el('button', { type: 'button', class: 'icon-btn', text: 'Undo', onclick: function () { undo(p); } })]);
      row.appendChild(el('div', { class: 'line1' }, [
        el('span', { class: 'score', text: Math.round(p.score * 100) + ' %' }),
        el('span', { class: 'meter' }, [el('i', { style: 'width:' + Math.round(p.score * 100) + '%' })]),
        el('span', { class: 'rows muted', style: 'font-size:13px', text: 'A row ' + p.a.row + ' · B row ' + p.b.row }),
        acts
      ]));
      var t = el('table');
      t.appendChild(el('tr', {}, [el('th', { text: '' }), el('th', { text: 'A' }), el('th', { text: 'B' })]));
      var shownCols = state.cfg.compares.slice();
      shownCols.forEach(function (c) {
        var ia = state.A.headers.indexOf(c.a), ib = state.B.headers.indexOf(c.b);
        t.appendChild(el('tr', {}, [el('th', { text: c.a === c.b ? c.a : c.a + ' / ' + c.b }), el('td', { class: 'a', text: ia >= 0 ? E.display(p.a.r[ia]) : '' }), el('td', { class: 'b', text: ib >= 0 ? E.display(p.b.r[ib]) : '' })]));
      });
      if (ctx.textA.length || ctx.textB.length) {
        t.appendChild(el('tr', {}, [el('th', { text: 'Text' }),
          el('td', { class: 'a', text: ctx.textA.map(function (c) { return E.display(p.a.r[c]); }).filter(Boolean).join(' · ') }),
          el('td', { class: 'b', text: ctx.textB.map(function (c) { return E.display(p.b.r[c]); }).filter(Boolean).join(' · ') })]));
      }
      row.appendChild(el('div', { class: 'cmp' }, [t]));
      row.appendChild(el('div', { class: 'reasons' }, p.why.map(function (w) { return el('span', { class: w.effect >= 0 ? 'pos' : 'neg', text: w.text }); })));
      box.appendChild(row);
    });
  }

  function decide(p, label) {
    var key = p.a.row + '|' + p.b.row;
    state.decisions[key] = label;
    state.feedback.push({ aRow: p.a.row, bRow: p.b.row, label: label });
    if (label) state.accepted.push({ aRow: p.a.row, bRow: p.b.row, score: p.score });
    var keepProps = state.proposals;
    var A = state.A, B = state.B;
    state.out = Recon.reconcile(A, B, state.cfg);
    applyAccepted();
    state.proposals = keepProps;           // keep the list stable while the user works through it
    render();
  }
  function undo(p) {
    var key = p.a.row + '|' + p.b.row;
    delete state.decisions[key];
    state.feedback = state.feedback.filter(function (f) { return !(f.aRow === p.a.row && f.bRow === p.b.row); });
    state.accepted = state.accepted.filter(function (f) { return !(f.aRow === p.a.row && f.bRow === p.b.row); });
    var keep = state.proposals;
    state.out = Recon.reconcile(state.A, state.B, state.cfg);
    applyAccepted();
    state.proposals = keep;
    render();
  }

  // ---------------------------------------------------------------------------
  // downloads
  // ---------------------------------------------------------------------------
  function getDownloads() {
    if (downloads !== undefined) return Promise.resolve(downloads);
    if (!window.claude || typeof window.claude.use !== 'function') { downloads = 'local'; return Promise.resolve(downloads); }
    return window.claude.use('downloads').then(function (d) { downloads = d || null; renderDownloads(); return downloads; }, function () { downloads = null; renderDownloads(); return null; });
  }
  function renderDownloads() {
    var none = downloads === null || !!(state.out.problems && state.out.problems.length);
    $('dlXlsx').disabled = none; $('dlCsv').disabled = none;
    if (downloads === null) $('dlHint').textContent = 'Downloads are not available in this view. Open the page in a browser to save the workbook.';
  }
  function save(name, data, type) {
    return getDownloads().then(function (d) {
      if (!d) return;
      if (d === 'local') {
        var url = URL.createObjectURL(new Blob([data], { type: type }));
        var a = el('a', { href: url, download: name });
        document.body.appendChild(a); a.click(); a.remove();
        setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
        return;
      }
      return d.save({ filename: name, data: new Blob([data], { type: type }) }).catch(function (e) {
        if (e && e.code === 'declined') return;
        $('dlHint').textContent = 'The file could not be saved here (' + (e && e.code || 'error') + ').';
      });
    });
  }
  function baseName() {
    if (state.a.sample && state.b.sample) return 'sample-recon';
    var n = function (s) { return (s.sameFile ? sheetOf(s).name : s.file.replace(/\.[^.]+$/, '')).replace(/[^\w\- ]+/g, '').trim().slice(0, 30) || 'side'; };
    return 'recon-' + n(state.a) + '-vs-' + n(state.b);
  }
  $('dlXlsx').addEventListener('click', function () {
    save(baseName() + '.xlsx', ReconExport.build(state.A, state.B, state.cfg, state.out, { ranAt: new Date(), modelInfo: state.accepted.length ? modelInfoText() : '' }), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  });
  $('dlCsv').addEventListener('click', function () {
    save(baseName() + '-breaks.csv', ReconExport.breaksCsv(state.A, state.B, state.cfg, state.out), 'text/csv;charset=utf-8');
  });

  // ---------------------------------------------------------------------------
  // events
  // ---------------------------------------------------------------------------
  ['a', 'b'].forEach(function (k) {
    $(k === 'a' ? 'fileA' : 'fileB').addEventListener('change', function () { if (this.files[0]) openInto(k, this.files[0]); this.value = ''; });
  });
  $('autoMap').addEventListener('click', function () { state.note = ''; remap(true); });
  $('addKey').addEventListener('click', function () { state.cfg.keys.push({ a: state.A.headers[0], b: state.B.headers[0] }); run(); });
  $('addCmp').addEventListener('click', function () { state.cfg.compares.push({ a: state.A.headers[0], b: state.B.headers[0], type: 'text', tol: 0 }); run(); });
  $('fallback').addEventListener('change', function () { state.cfg.fallback = this.checked; run(); });
  function totalsChanged() {
    var aa = $('amtA').value, ab = $('amtB').value, ga = $('grpA').value, gb = $('grpB').value;
    var match = state.cfg.compares.filter(function (c) { return c.a === aa && c.b === ab; })[0] || {};
    state.cfg.amount = aa && ab ? { a: aa, b: ab, abs: !!match.abs, flip: !!match.flip } : null;
    state.cfg.group = ga && gb ? { a: ga, b: gb } : null;
    run();
  }
  ['amtA', 'amtB', 'grpA', 'grpB'].forEach(function (id) { $(id).addEventListener('change', totalsChanged); });

  // Drop a file: left half of the window → A, right half → B.
  window.addEventListener('dragover', function (e) { e.preventDefault(); });
  window.addEventListener('drop', function (e) {
    e.preventDefault();
    var files = e.dataTransfer && e.dataTransfer.files;
    if (!files || !files.length) return;
    if (files.length >= 2) { openInto('a', files[0]); setTimeout(function () { openInto('b', files[1]); }, 50); return; }
    openInto(e.clientX < window.innerWidth / 2 ? 'a' : 'b', files[0]);
  });

  $('trainBtn').addEventListener('click', doTrain);
  $('retrainBtn').addEventListener('click', function () { go('train'); doTrain(); });
  $('backBtn').addEventListener('click', function () { var i = STEPS.findIndex(function (x) { return x[0] === state.step; }); if (i > 0) go(STEPS[i - 1][0]); });
  $('nextBtn').addEventListener('click', function () { var i = STEPS.findIndex(function (x) { return x[0] === state.step; }); if (i < STEPS.length - 1) go(STEPS[i + 1][0]); });
  $('minScore').addEventListener('input', function () { state.minScore = +this.value / 100; $('minScoreV').textContent = this.value + ' %'; renderPredict(); });
  $('acceptHigh').addEventListener('click', function () {
    if (!state.proposals) return;
    state.proposals.filter(function (p) { return p.score >= 0.9 && state.decisions[p.a.row + '|' + p.b.row] == null; }).forEach(function (p) {
      state.decisions[p.a.row + '|' + p.b.row] = 1;
      state.feedback.push({ aRow: p.a.row, bRow: p.b.row, label: 1 });
      state.accepted.push({ aRow: p.a.row, bRow: p.b.row, score: p.score });
    });
    var keep = state.proposals;
    state.out = Recon.reconcile(state.A, state.B, state.cfg); applyAccepted(); state.proposals = keep;
    render();
  });

  loadStoredModel();
  (function () { var h = (location.hash || '').slice(1); if (h && STEPS.some(function (x) { return x[0] === h; })) state.step = h; })();
  loadSample();
  if (!stepEnabled(state.step)) go('ingest');
  if (window.claude && typeof window.claude.use === 'function') getDownloads(); else downloads = 'local';
})();
