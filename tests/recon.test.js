// Run with: node tests/recon.test.js [out.xlsx]
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
for (const f of ['vendor/sheet-engine.js', 'vendor/sheet-io.js', 'src/recon.js', 'src/ml.js', 'src/sample.js', 'src/export.js'])
  vm.runInThisContext(fs.readFileSync(path.join(__dirname, '..', f), 'utf8'), { filename: f });

let passed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log('  ok  ' + name); }
  catch (e) { console.error('  FAIL ' + name + '\n       ' + e.message); process.exitCode = 1; }
}
const side = (s) => ({ name: s.name, headers: s.rows[0], rows: s.rows.slice(1), firstDataRow: 2 });

const now = new Date(2026, 10, 30, 12);
const S = ReconSample.build(now);
const A = side(S.a), B = side(S.b);
const T = S.truth;

console.log('Mapping suggestion (sample)');
const cfg = Recon.suggestMapping(A, B);
test('key: Tx hash ↔ Transaction ID', () => assert.deepStrictEqual(cfg.keys, [{ a: 'Tx hash', b: 'Transaction ID' }]));
test('amount: Amount ↔ Quantity, exact for crypto', () => {
  const c = cfg.compares.find(c => c.type === 'number');
  assert.deepStrictEqual([c.a, c.b, c.tol, c.flip], ['Amount', 'Quantity', 0, false]);
});
test('date ±1 day, group Asset ↔ Coin', () => {
  const d = cfg.compares.find(c => c.type === 'date');
  assert.deepStrictEqual([d.a, d.b, d.tol, cfg.group.a, cfg.group.b], ['Booked date', 'Settled at', 1, 'Asset', 'Coin']);
});

console.log('Reconciliation (sample)');
const r = Recon.reconcile(A, B, cfg);
const by = (s) => r.results.filter(x => x.status === s);
test('no setup problems', () => assert.deepStrictEqual(r.problems, []));
test('planted amount, late and asset breaks found', () => {
  const rows = by('mismatch').map(x => x.b.row);
  [T.planted.amountRow, T.planted.lateRow, T.planted.assetRow].forEach(row => assert.ok(rows.includes(row), 'row ' + row + ' not in ' + rows));
});
test('missing transaction found', () => {
  const ka = A.headers.indexOf('Tx hash');
  assert.ok(by('missing_in_b').some(x => Recon.normKey(x.a.r[ka]) === Recon.normKey(T.planted.missingInB)));
});
test('double booking flagged', () => assert.strictEqual(r.stats.duplicatesA, 1));
test('statement rows without ID are left for the model or paired on values', () => {
  const left = by('missing_in_a').length + by('matched_no_key').length;
  assert.ok(left >= T.noIdPairs.length, left + ' < ' + T.noIdPairs.length);
});

console.log('Match model');
const ctx = ReconML.context(A, B, cfg);
test('text columns exclude IDs, amounts, dates and assets', () => {
  assert.deepStrictEqual(ctx.textA.map(i => A.headers[i]), ['Counterparty', 'Reference']);
  assert.deepStrictEqual(ctx.textB.map(i => B.headers[i]), ['Description']);
});
const set = ReconML.trainingSet(ctx, r, []);
test('training pairs come from ID matches only', () => assert.strictEqual(set.positives, r.results.filter(x => x.via === 'key' && (x.status === 'matched' || x.status === 'mismatch')).length));
const trained = ReconML.train(ctx, set, {});
test('trains without error', () => assert.ok(trained.model, trained.error));
test('test AUC ≥ 0.95', () => assert.ok(trained.test.auc >= 0.95, String(trained.test.auc)));
test('test precision and recall ≥ 0.85', () => assert.ok(trained.test.precision >= 0.85 && trained.test.recall >= 0.85, JSON.stringify(trained.test)));
test('importance matrix: overall + one row per asset, shares sum to 100 %', () => {
  assert.deepStrictEqual(trained.matrix.map(m => m.group), ['All transactions', 'BTC', 'ETH', 'USDC']);
  trained.matrix.forEach(m => { const s = m.share.reduce((a, b) => a + b, 0); assert.ok(Math.abs(s - 1) < 1e-9 || s === 0, m.group + ' ' + s); });
});
test('ID column is never an input (no leakage)', () => {
  const ka = A.headers.indexOf('Tx hash'), kb = B.headers.indexOf('Transaction ID');
  assert.ok(!ctx.textA.includes(ka) && !ctx.textB.includes(kb));
});

const leftA = r.results.filter(x => x.status === 'missing_in_b').map(x => x.a);
const leftB = r.results.filter(x => x.status === 'missing_in_a').map(x => x.b);
const props = ReconML.predict(trained.model, ctx, leftA, leftB, { minScore: 0.5 });
const truthSet = new Set(T.noIdPairs.map(p => p.a + '|' + p.b));
const correct = props.filter(p => truthSet.has(p.a.row + '|' + p.b.row)).length;
test('proposals are one-to-one', () => {
  assert.strictEqual(new Set(props.map(p => p.a)).size, props.length);
  assert.strictEqual(new Set(props.map(p => p.b)).size, props.length);
});
test('most proposals are the true hidden pairs (≥ 80 %)', () => assert.ok(props.length && correct / props.length >= 0.8, correct + '/' + props.length));
test('finds most hidden pairs left after value matching', () => {
  const hiddenLeft = T.noIdPairs.filter(p => leftA.some(a => a.row === p.a) && leftB.some(b => b.row === p.b)).length;
  assert.ok(correct >= hiddenLeft * 0.8, correct + ' of ' + hiddenLeft);
});
test('each proposal explains itself', () => assert.ok(props.every(p => p.why.length >= 1 && p.why[0].text)));
test('feedback joins the training set', () => {
  const fb = props.slice(0, 2).map((p, i) => ({ a: p.a, b: p.b, label: i === 0 ? 1 : 0 }));
  const s2 = ReconML.trainingSet(ctx, r, fb);
  assert.strictEqual(s2.samples.filter(s => s.feedback).length, 2);
});
console.log('       model: test AUC ' + trained.test.auc.toFixed(3) + ', precision ' + trained.test.precision.toFixed(2) + ', recall ' + trained.test.recall.toFixed(2) +
  ' · proposals ' + props.length + ', correct ' + correct + ' · importance (all): ' +
  trained.matrix[0].share.map((v, i) => ReconML.FEATURES[i].id + ' ' + Math.round(v * 100) + '%').join(', '));

console.log('Edge cases');
test('bank export with opposite signs → flip suggested', () => {
  const a = side({ name: 'Bank', rows: [['Valuta', 'Betrag', 'Referenz'], ['01.10.2026', '-1.200,00', 'R-1'], ['02.10.2026', '3.500,00', 'R-2'], ['03.10.2026', '-45,90', 'R-3'], ['05.10.2026', '-89,00', 'R-4']] });
  const b = side({ name: 'Ledger', rows: [['Booking date', 'Amount', 'Bank ref'], ['2026-10-01', 1200, 'R-1'], ['2026-10-02', -3500, 'R-2'], ['2026-10-04', 45.9, 'R-3'], ['2026-10-06', 29.99, 'R-5']] });
  const c = Recon.suggestMapping(a, b);
  const res = Recon.reconcile(a, b, c);
  assert.deepStrictEqual([c.compares[0].flip, res.stats.matched, res.stats.mismatch, res.stats.missingInB, res.stats.missingInA], [true, 3, 0, 1, 1]);
});
test('no shared ID → matches on values', () => {
  const a = side({ name: 'A', rows: [['Date', 'Amount'], ['01.11.2026', '100,00'], ['02.11.2026', '50,00']] });
  const b = side({ name: 'B', rows: [['Valuta', 'Betrag'], ['2026-11-02', 50], ['2026-11-01', 100], ['2026-11-03', 7]] });
  const res = Recon.reconcile(a, b, { keys: [], compares: [{ a: 'Date', b: 'Valuta', type: 'date', tol: 0 }, { a: 'Amount', b: 'Betrag', type: 'number', tol: 0.005 }] });
  assert.deepStrictEqual([res.stats.matched, res.stats.missingInA], [2, 1]);
});
test('training without ID pairs explains what is needed', () => {
  const a = side({ name: 'A', rows: [['Date', 'Amount'], ['01.11.2026', 1]] });
  const b = side({ name: 'B', rows: [['Date', 'Amount'], ['01.11.2026', 1]] });
  const c2 = { keys: [], compares: [{ a: 'Amount', b: 'Amount', type: 'number' }] };
  const res = Recon.reconcile(a, b, c2);
  const tr = ReconML.train(ReconML.context(a, b, c2), ReconML.trainingSet(ReconML.context(a, b, c2), res, []), {});
  assert.ok(tr.error && /ID/.test(tr.error));
});
test('unknown column is a setup problem, not a crash', () => {
  const res = Recon.reconcile(A, B, { keys: [{ a: 'Nope', b: 'Transaction ID' }] });
  assert.ok(res.problems[0].includes('Nope'));
});
test('large: 20k vs 20k rows reconcile in under 2 s', () => {
  const ra = [['ID', 'Amt']], rb = [['ID', 'Amt']];
  for (let i = 0; i < 20000; i++) { ra.push(['T' + i, i]); rb.push(['T' + (i + 5), i + 5]); }
  const t0 = Date.now();
  const res = Recon.reconcile(side({ name: 'A', rows: ra }), side({ name: 'B', rows: rb }), { keys: [{ a: 'ID', b: 'ID' }], compares: [{ a: 'Amt', b: 'Amt', type: 'number' }] });
  assert.ok(Date.now() - t0 < 2000 && res.stats.matched === 19995);
});
test('training on 2,000 ID pairs takes under 5 s', () => {
  const big = side({ name: 'A', rows: [['ID', 'Amt', 'Date', 'Text']].concat(Array.from({ length: 2000 }, (_, i) => ['T' + i, 10 + i % 997, new Date(2026, 9, 1 + i % 28), 'Ref R' + i])) });
  const bigB = side({ name: 'B', rows: [['ID', 'Amt', 'Date', 'Text']].concat(Array.from({ length: 2000 }, (_, i) => ['T' + i, 10 + i % 997, new Date(2026, 9, 1 + i % 28), 'Payment R' + i])) });
  const c3 = Recon.suggestMapping(big, bigB);
  const res = Recon.reconcile(big, bigB, c3);
  const t0 = Date.now();
  const cx = ReconML.context(big, bigB, c3);
  const tr = ReconML.train(cx, ReconML.trainingSet(cx, res, []), {});
  const ms = Date.now() - t0;
  assert.ok(tr.model && ms < 5000, ms + ' ms ' + (tr.error || ''));
});

console.log('Workbook export');
{
  const bytes = ReconExport.build(A, B, cfg, r, { ranAt: now });
  test('xlsx is a zip', () => assert.deepStrictEqual(Array.from(bytes.slice(0, 2)), [0x50, 0x4b]));
  const csv = ReconExport.breaksCsv(A, B, cfg, r);
  test('breaks csv lists every non-match', () => assert.strictEqual(csv.trim().split('\r\n').length - 1, r.results.filter(x => x.status !== 'matched').length + r.duplicates.length));
  if (process.argv[2]) { fs.writeFileSync(process.argv[2], bytes); console.log('       wrote ' + process.argv[2]); }
}
console.log('\n' + passed + ' tests passed' + (process.exitCode ? ', some FAILED' : ''));
