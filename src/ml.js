/**
 * Recon — match model.
 *
 * Learns to recognise "the same transaction on both sides" from the pairs that
 * share an ID, using only signals that do NOT depend on the ID (amount, date,
 * asset, description text). It can then propose pairs for rows that have no ID.
 *
 * Model: L2-regularised logistic regression on standardised features, trained
 * by batch gradient descent with class weights. Small, fast, explainable.
 * Pure JavaScript, no DOM. Needs SheetEngine (toNumber, toDate, display) and Recon.
 */
var ReconML = (function () {
  'use strict';
  var E = typeof SheetEngine !== 'undefined' ? SheetEngine : null;

  var FEATURES = [
    { id: 'amount_gap', label: 'Amount gap', help: 'Relative difference between the amounts (0 = identical)' },
    { id: 'amount_exact', label: 'Exact amount', help: 'Amounts agree within the tolerance' },
    { id: 'days_apart', label: 'Days apart', help: 'Days between booking and settlement (capped at 30)' },
    { id: 'same_group', label: 'Same asset', help: 'Same asset or currency on both sides' },
    { id: 'text_sim', label: 'Text similarity', help: 'How alike the descriptions and other text columns are' },
    { id: 'shared_ref', label: 'Shared reference', help: 'A reference such as WD-1042 appears on both sides' },
    { id: 'same_sign', label: 'Same direction', help: 'Both sides are incoming, or both outgoing' }
  ];

  function blank(v) { return v === null || v === undefined || (typeof v === 'string' && v.trim() === ''); }
  function colIndex(headers, name) {
    if (!name) return -1;
    var k = String(name).trim().toLowerCase();
    for (var i = 0; i < headers.length; i++) if (String(headers[i]).trim().toLowerCase() === k) return i;
    return -1;
  }

  // ---------------------------------------------------------------------------
  // context: which columns play which role
  // ---------------------------------------------------------------------------
  function context(A, B, cfg) {
    var num = (cfg.compares || []).filter(function (c) { return c.type === 'number'; })[0] || (cfg.amount ? { a: cfg.amount.a, b: cfg.amount.b, flip: cfg.amount.flip, abs: cfg.amount.abs, tol: 0 } : null);
    var dt = (cfg.compares || []).filter(function (c) { return c.type === 'date'; })[0];
    var grp = cfg.group || null;
    var ctx = {
      amtA: num ? colIndex(A.headers, num.a) : -1, amtB: num ? colIndex(B.headers, num.b) : -1,
      flip: !!(num && num.flip), abs: !!(num && num.abs), tol: num ? +num.tol || 0 : 0,
      dateA: dt ? colIndex(A.headers, dt.a) : -1, dateB: dt ? colIndex(B.headers, dt.b) : -1,
      grpA: grp ? colIndex(A.headers, grp.a) : -1, grpB: grp ? colIndex(B.headers, grp.b) : -1
    };
    // text columns: everything that is not an ID, amount, date or group column
    var skipA = [ctx.amtA, ctx.dateA, ctx.grpA], skipB = [ctx.amtB, ctx.dateB, ctx.grpB];
    (cfg.keys || []).forEach(function (k) { skipA.push(colIndex(A.headers, k.a)); skipB.push(colIndex(B.headers, k.b)); });
    function textCols(side, skip) {
      var out = [];
      side.headers.forEach(function (h, c) {
        if (skip.indexOf(c) > -1) return;
        var vals = side.rows.slice(0, 300).map(function (r) { return r[c]; }).filter(function (v) { return !blank(v); });
        if (!vals.length) return;
        var texty = vals.filter(function (v) { return typeof v === 'string' && isNaN(E.toNumber(v)) && !E.toDate(v); }).length / vals.length;
        if (texty >= 0.5) out.push(c);
      });
      return out;
    }
    ctx.textA = textCols(A, skipA);
    ctx.textB = textCols(B, skipB);
    ctx.available = {
      amount_gap: ctx.amtA >= 0 && ctx.amtB >= 0, amount_exact: ctx.amtA >= 0 && ctx.amtB >= 0, same_sign: ctx.amtA >= 0 && ctx.amtB >= 0,
      days_apart: ctx.dateA >= 0 && ctx.dateB >= 0, same_group: ctx.grpA >= 0 && ctx.grpB >= 0,
      text_sim: ctx.textA.length > 0 && ctx.textB.length > 0, shared_ref: ctx.textA.length > 0 && ctx.textB.length > 0
    };
    ctx.cache = { a: new Map(), b: new Map() };
    return ctx;
  }

  function rowInfo(ctx, side, rec) {
    var cache = ctx.cache[side];
    var hit = cache.get(rec);
    if (hit) return hit;
    var r = rec.r;
    var ia = side === 'a';
    var n = E.toNumber(r[ia ? ctx.amtA : ctx.amtB]);
    if (!ia && ctx.flip && !isNaN(n)) n = -n;
    if (ctx.abs && !isNaN(n)) n = Math.abs(n);
    var d = E.toDate(r[ia ? ctx.dateA : ctx.dateB]);
    var g = ctx[ia ? 'grpA' : 'grpB'] >= 0 ? E.display(r[ctx[ia ? 'grpA' : 'grpB']]).trim().toUpperCase() : '';
    var text = ctx[ia ? 'textA' : 'textB'].map(function (c) { return E.display(r[c]); }).join(' ').toLowerCase()
      .replace(/ä/g, 'ae').replace(/ö/g, 'oe').replace(/ü/g, 'ue').replace(/ß/g, 'ss');
    var grams = {};
    var t = ' ' + text.replace(/[^a-z0-9]+/g, ' ').trim() + ' ';
    for (var i = 0; i < t.length - 2; i++) grams[t.substr(i, 3)] = true;
    var refs = {};
    (text.match(/[a-z0-9][a-z0-9\-\/_.]{2,}[a-z0-9]/g) || []).forEach(function (tok) { if (/\d/.test(tok) && tok.length >= 4) refs[tok] = true; });
    hit = { n: n, day: d ? Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 86400000 : NaN, g: g, grams: grams, gramCount: Object.keys(grams).length, refs: refs };
    cache.set(rec, hit);
    return hit;
  }

  function features(ctx, ra, rb) {
    var x = rowInfo(ctx, 'a', ra), y = rowInfo(ctx, 'b', rb);
    var f = new Array(FEATURES.length).fill(0);
    if (ctx.available.amount_gap && !isNaN(x.n) && !isNaN(y.n)) {
      var den = Math.max(Math.abs(x.n), Math.abs(y.n), 1e-9);
      f[0] = Math.min(1, Math.abs(x.n - y.n) / den);
      f[1] = Math.abs(x.n - y.n) <= ctx.tol + 1e-9 ? 1 : 0;
      f[6] = (x.n >= 0) === (y.n >= 0) ? 1 : 0;
    } else { f[0] = 1; }
    if (ctx.available.days_apart && !isNaN(x.day) && !isNaN(y.day)) f[2] = Math.min(30, Math.abs(y.day - x.day)) / 30; else f[2] = 1;
    if (ctx.available.same_group) f[3] = x.g && x.g === y.g ? 1 : 0;
    if (ctx.available.text_sim && x.gramCount && y.gramCount) {
      var inter = 0;
      for (var gk in x.grams) if (y.grams[gk]) inter++;
      f[4] = inter / (x.gramCount + y.gramCount - inter);
      for (var rk in x.refs) if (y.refs[rk]) { f[5] = 1; break; }
    }
    return f;
  }

  // ---------------------------------------------------------------------------
  // training data from a reconciliation result
  // ---------------------------------------------------------------------------
  function rngFrom(seed) { var s = seed >>> 0; return function () { s = (s * 1664525 + 1013904223) >>> 0; return s / 4294967296; }; }

  /**
   * Positives: pairs matched by ID (clean matches and value breaks alike: both are the same transaction).
   * Negatives: for each positive, the closest wrong candidates (hard) plus random ones.
   * feedback: [{ a: rec, b: rec, label: 1|0 }] from the Predict step.
   */
  function trainingSet(ctx, out, feedback, opts) {
    opts = opts || {};
    var rand = rngFrom(opts.seed || 7);
    var pos = out.results.filter(function (r) { return (r.status === 'matched' || r.status === 'mismatch') && r.via === 'key'; });
    var bPool = [];
    out.results.forEach(function (r) { if (r.b) bPool.push(r.b); });
    var samples = [];
    pos.forEach(function (p, i) {
      samples.push({ a: p.a, b: p.b, y: 1, unit: i });
      var xa = rowInfo(ctx, 'a', p.a);
      var others = bPool.filter(function (b) { return b !== p.b; });
      var hard = others.map(function (b) {
        var y = rowInfo(ctx, 'b', b);
        var gap = !isNaN(xa.n) && !isNaN(y.n) ? Math.abs(xa.n - y.n) / Math.max(Math.abs(xa.n), Math.abs(y.n), 1e-9) : 1;
        var days = !isNaN(xa.day) && !isNaN(y.day) ? Math.abs(xa.day - y.day) / 30 : 1;
        return { b: b, d: gap + days + (xa.g && xa.g === y.g ? 0 : 0.5) };
      }).sort(function (u, v) { return u.d - v.d; }).slice(0, 4).map(function (o) { return o.b; });
      var chosen = hard.slice();
      for (var k = 0; k < 4 && others.length; k++) {
        var c = others[Math.floor(rand() * others.length)];
        if (chosen.indexOf(c) < 0) chosen.push(c);
      }
      chosen.forEach(function (b) { samples.push({ a: p.a, b: b, y: 0, unit: i }); });
    });
    (feedback || []).forEach(function (f, j) { samples.push({ a: f.a, b: f.b, y: f.label ? 1 : 0, unit: 'fb' + j, feedback: true }); });
    samples.forEach(function (s) {
      s.x = features(ctx, s.a, s.b);
      s.group = rowInfo(ctx, 'a', s.a).g || 'All';
    });
    // Augmentation: pairs that share an ID are usually near-perfect, but the rows
    // left without an ID are the messy ones (fee deducted, settled late, reference
    // missing). Add one varied copy of each real pair so the model learns that a
    // true match can differ a little, instead of learning "exact amount = match".
    if (opts.augment !== false) {
      var extra = [];
      samples.forEach(function (s) {
        if (!s.y || s.feedback) return;
        var x = s.x.slice();
        var kind = rand();
        if (kind < 0.5 && ctx.available.amount_gap) { x[0] = Math.min(1, x[0] + 0.0005 + rand() * 0.015); x[1] = 0; }
        if ((kind >= 0.35 || !ctx.available.amount_gap) && ctx.available.days_apart) x[2] = Math.min(1, x[2] + (1 + Math.floor(rand() * 4)) / 30);
        if (ctx.available.shared_ref && rand() < 0.4) { x[5] = 0; x[4] = x[4] * (0.5 + rand() * 0.4); }
        extra.push({ a: s.a, b: s.b, y: 1, unit: s.unit, x: x, group: s.group, augmented: true });
      });
      samples = samples.concat(extra);
    }
    return { samples: samples, positives: pos.length };
  }

  // ---------------------------------------------------------------------------
  // logistic regression
  // ---------------------------------------------------------------------------
  function sigmoid(z) { return z >= 0 ? 1 / (1 + Math.exp(-z)) : Math.exp(z) / (1 + Math.exp(z)); }

  function fit(X, y, active, opts) {
    var d = X[0].length, n = X.length;
    var mean = new Array(d).fill(0), std = new Array(d).fill(1);
    for (var j = 0; j < d; j++) {
      var m = 0; for (var i = 0; i < n; i++) m += X[i][j]; m /= n;
      var v = 0; for (i = 0; i < n; i++) v += (X[i][j] - m) * (X[i][j] - m); v /= n;
      mean[j] = m; std[j] = Math.sqrt(v) || 1;
    }
    var Z = X.map(function (r) { return r.map(function (v, j) { return active[j] ? (v - mean[j]) / std[j] : 0; }); });
    var npos = y.reduce(function (s, v) { return s + v; }, 0), nneg = n - npos;
    var wPos = npos ? n / (2 * npos) : 1, wNeg = nneg ? n / (2 * nneg) : 1;
    var w = new Array(d).fill(0), b = 0, lr = opts.lr || 0.5, lam = opts.l2 == null ? 0.01 : opts.l2;
    for (var it = 0; it < (opts.iterations || 600); it++) {
      var gw = new Array(d).fill(0), gb = 0;
      for (i = 0; i < n; i++) {
        var z = b; for (j = 0; j < d; j++) z += w[j] * Z[i][j];
        var err = (sigmoid(z) - y[i]) * (y[i] ? wPos : wNeg);
        for (j = 0; j < d; j++) gw[j] += err * Z[i][j];
        gb += err;
      }
      for (j = 0; j < d; j++) w[j] -= lr * (gw[j] / n + lam * w[j]) * (active[j] ? 1 : 0);
      b -= lr * gb / n;
    }
    return { w: w, b: b, mean: mean, std: std, active: active.slice() };
  }

  function score(model, x) {
    var z = model.b;
    for (var j = 0; j < x.length; j++) if (model.active[j]) z += model.w[j] * (x[j] - model.mean[j]) / model.std[j];
    return sigmoid(z);
  }

  /** Per-feature contribution to the log-odds for one pair, for explanations. */
  function contributions(model, x) {
    return x.map(function (v, j) { return model.active[j] ? model.w[j] * (v - model.mean[j]) / model.std[j] : 0; });
  }

  // ---------------------------------------------------------------------------
  // evaluation
  // ---------------------------------------------------------------------------
  function auc(scores, labels) {
    var pairs = scores.map(function (s, i) { return [s, labels[i]]; }).sort(function (p, q) { return p[0] - q[0]; });
    var npos = 0, nneg = 0, rankSum = 0, i = 0;
    while (i < pairs.length) {
      var j = i; while (j + 1 < pairs.length && pairs[j + 1][0] === pairs[i][0]) j++;
      var avgRank = (i + j) / 2 + 1;
      for (var k = i; k <= j; k++) if (pairs[k][1]) { rankSum += avgRank; npos++; } else nneg++;
      i = j + 1;
    }
    if (!npos || !nneg) return NaN;
    return (rankSum - npos * (npos + 1) / 2) / (npos * nneg);
  }

  function confusion(scores, labels, t) {
    var c = { tp: 0, fp: 0, tn: 0, fn: 0 };
    scores.forEach(function (s, i) {
      var p = s >= t;
      if (p && labels[i]) c.tp++; else if (p) c.fp++; else if (labels[i]) c.fn++; else c.tn++;
    });
    c.precision = c.tp + c.fp ? c.tp / (c.tp + c.fp) : NaN;
    c.recall = c.tp + c.fn ? c.tp / (c.tp + c.fn) : NaN;
    c.f1 = c.precision + c.recall ? 2 * c.precision * c.recall / (c.precision + c.recall) : NaN;
    c.accuracy = (c.tp + c.tn) / Math.max(1, scores.length);
    return c;
  }

  /** Permutation importance: AUC lost when one feature is shuffled, as a share of the total loss. */
  function importance(model, samples, rand) {
    var labels = samples.map(function (s) { return s.y; });
    var base = auc(samples.map(function (s) { return score(model, s.x); }), labels);
    var drops = FEATURES.map(function (f, j) {
      if (!model.active[j]) return 0;
      var total = 0, reps = 5;
      for (var rep = 0; rep < reps; rep++) {
        var col = samples.map(function (s) { return s.x[j]; });
        for (var i = col.length - 1; i > 0; i--) { var k = Math.floor(rand() * (i + 1)); var t = col[i]; col[i] = col[k]; col[k] = t; }
        var sc = samples.map(function (s, i2) { var x = s.x.slice(); x[j] = col[i2]; return score(model, x); });
        var a = auc(sc, labels);
        total += isNaN(a) ? 0 : Math.max(0, base - a);
      }
      return total / reps;
    });
    var sum = drops.reduce(function (s, v) { return s + v; }, 0);
    return { auc: base, share: drops.map(function (v) { return sum > 0 ? v / sum : 0; }), raw: drops };
  }

  /**
   * Train and evaluate. Split by transaction (a positive and its negatives stay
   * together) so the test score reflects unseen transactions.
   */
  function train(ctx, set, opts) {
    opts = opts || {};
    var rand = rngFrom(opts.seed || 11);
    var active = FEATURES.map(function (f) { return ctx.available[f.id] && (!opts.features || opts.features.indexOf(f.id) > -1); });
    var units = {};
    set.samples.forEach(function (s) { units[s.unit] = true; });
    var keys = Object.keys(units);
    for (var i = keys.length - 1; i > 0; i--) { var k = Math.floor(rand() * (i + 1)); var t = keys[i]; keys[i] = keys[k]; keys[k] = t; }
    var testShare = opts.testShare == null ? 0.25 : opts.testShare;
    var testUnits = {};
    keys.slice(0, Math.round(keys.length * testShare)).forEach(function (u) { testUnits[u] = true; });
    var trainS = set.samples.filter(function (s) { return !testUnits[s.unit]; });
    // test on real pairs and on varied copies alike: both are what the model will meet
    var testS = set.samples.filter(function (s) { return testUnits[s.unit]; });
    if (trainS.filter(function (s) { return s.y; }).length < 5) return { error: 'Training needs at least 5 pairs that share an ID. Match on an ID column in step 02, or load files where most rows carry one.' };
    if (!active.some(Boolean)) return { error: 'No inputs to learn from. Compare at least an amount or a date column in step 02.' };

    var model = fit(trainS.map(function (s) { return s.x; }), trainS.map(function (s) { return s.y; }), active, opts);
    var threshold = opts.threshold || 0.5;
    function evalOn(S) {
      var sc = S.map(function (s) { return score(model, s.x); }), lb = S.map(function (s) { return s.y; });
      var c = confusion(sc, lb, threshold);
      c.auc = auc(sc, lb); c.n = S.length; c.positives = lb.filter(Boolean).length;
      return { metrics: c, scores: sc, labels: lb };
    }
    var tr = evalOn(trainS), te = evalOn(testS.length ? testS : trainS);

    // importance matrix: overall + per group (asset/currency) with enough pairs
    var evalSet = set.samples;
    var rows = [{ group: 'All transactions', samples: evalSet }];
    var byGroup = {};
    evalSet.forEach(function (s) { if (s.group && s.group !== 'All') (byGroup[s.group] = byGroup[s.group] || []).push(s); });
    Object.keys(byGroup).sort().forEach(function (g) {
      var S = byGroup[g];
      if (S.filter(function (s) { return s.y; }).length >= 4 && S.some(function (s) { return !s.y; })) rows.push({ group: g, samples: S });
    });
    var irand = rngFrom(99);
    var matrix = rows.map(function (r) {
      var imp = importance(model, r.samples, irand);
      return { group: r.group, auc: imp.auc, share: imp.share, n: r.samples.filter(function (s) { return s.y; }).length };
    });

    return {
      model: { w: model.w, b: model.b, mean: model.mean, std: model.std, active: model.active, features: FEATURES.map(function (f) { return f.id; }), threshold: threshold, trainedAt: new Date().toISOString() },
      train: tr.metrics, test: te.metrics, testScores: te.scores, testLabels: te.labels,
      matrix: matrix, counts: { pairs: set.positives, samples: set.samples.length, augmented: set.samples.filter(function (s) { return s.augmented; }).length, trainUnits: keys.length - Object.keys(testUnits).length, testUnits: Object.keys(testUnits).length, feedback: set.samples.filter(function (s) { return s.feedback; }).length }
    };
  }

  // ---------------------------------------------------------------------------
  // predict: propose pairs for the rows left over after reconciliation
  // ---------------------------------------------------------------------------
  function predict(model, ctx, rowsA, rowsB, opts) {
    opts = opts || {};
    var minScore = opts.minScore == null ? 0.5 : opts.minScore;
    var cands = [];
    rowsA.forEach(function (ra) {
      var xa = rowInfo(ctx, 'a', ra);
      rowsB.forEach(function (rb) {
        // cheap pre-filter on large inputs: skip pairs more than 10 days apart when both dates are known
        if (rowsA.length * rowsB.length > 40000) {
          var yb = rowInfo(ctx, 'b', rb);
          if (!isNaN(xa.day) && !isNaN(yb.day) && Math.abs(xa.day - yb.day) > 10) return;
        }
        var x = features(ctx, ra, rb);
        var s = score(model, x);
        if (s >= minScore) cands.push({ a: ra, b: rb, score: s, x: x });
      });
    });
    cands.sort(function (p, q) { return q.score - p.score; });
    var usedA = new Set(), usedB = new Set(), out = [];
    cands.forEach(function (c) {
      if (usedA.has(c.a) || usedB.has(c.b)) return;
      usedA.add(c.a); usedB.add(c.b);
      c.why = explain(model, c.x);
      out.push(c);
    });
    return out;
  }

  function pct(v) { var p = v * 100; return (p >= 1 ? Math.round(p * 10) / 10 : Number(p.toPrecision(2))) + ' %'; }

  /** Up to three plain-language reasons, strongest first. */
  function explain(model, x) {
    var con = contributions(model, x);
    var reasons = [];
    FEATURES.forEach(function (f, j) {
      if (!model.active[j]) return;
      var v = x[j], text;
      if (f.id === 'amount_gap') text = v === 0 ? 'identical amount' : 'amounts differ by ' + pct(v);
      else if (f.id === 'amount_exact') text = v ? 'amount within tolerance' : 'amount outside tolerance';
      else if (f.id === 'days_apart') { var d = Math.round(v * 30); text = d === 0 ? 'same day' : d + ' day' + (d === 1 ? '' : 's') + ' apart'; }
      else if (f.id === 'same_group') text = v ? 'same asset' : 'different asset';
      else if (f.id === 'text_sim') text = 'descriptions ' + Math.round(v * 100) + ' % alike';
      else if (f.id === 'shared_ref') text = v ? 'shared reference in the text' : 'no shared reference';
      else if (f.id === 'same_sign') text = v ? 'same direction' : 'opposite direction';
      reasons.push({ text: text, effect: con[j] });
    });
    return reasons.sort(function (p, q) { return Math.abs(q.effect) - Math.abs(p.effect); }).slice(0, 3);
  }

  return {
    FEATURES: FEATURES, context: context, features: features, trainingSet: trainingSet,
    train: train, score: score, predict: predict, explain: explain, auc: auc, confusion: confusion
  };
})();

if (typeof module !== 'undefined' && module.exports) module.exports = ReconML;
