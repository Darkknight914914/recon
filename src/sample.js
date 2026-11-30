/**
 * Recon — sample data: an internal crypto ledger against a custody statement.
 *
 * About 160 transactions over a month. Most carry the same transaction hash on
 * both sides; some statement rows arrive without a hash (manual or omnibus
 * bookings), so only their description, amount, date and asset can tie them to
 * the ledger. That is what the match model learns to do.
 *
 * Planted problems are listed in `truth` so tests can check them.
 */
var ReconSample = (function () {
  'use strict';

  function rng(seed) {
    var s = seed >>> 0;
    return function () { s = (s * 1664525 + 1013904223) >>> 0; return s / 4294967296; };
  }

  function build(now) {
    now = now || new Date();
    var rand = rng(20261130);
    var day = function (off) { return new Date(now.getFullYear(), now.getMonth(), now.getDate() + off); };
    var pick = function (arr) { return arr[Math.floor(rand() * arr.length)]; };
    var hash = function (n) {
      var h = '';
      for (var i = 0; i < 16; i++) h += '0123456789abcdef'.charAt(Math.floor(rand() * 16));
      return '0x' + h + String(n).padStart(4, '0');
    };
    var round = function (x, dp) { var f = Math.pow(10, dp); return Math.round(x * f) / f; };

    var COUNTER = ['Kraken', 'Coinbase Prime', 'Bitstamp', 'Client 4471', 'Client 1820', 'Client 9034', 'Treasury', 'Market maker'];
    var ASSETS = [
      { a: 'BTC', min: 0.01, max: 2.5, dp: 6, fee: 0.0002 },
      { a: 'ETH', min: 0.2, max: 40, dp: 4, fee: 0.002 },
      { a: 'USDC', min: 500, max: 60000, dp: 2, fee: 2.5 }
    ];

    var ledger = [['Tx hash', 'Asset', 'Amount', 'Booked date', 'Counterparty', 'Reference']];
    var statement = [['Transaction ID', 'Coin', 'Quantity', 'Settled at', 'Fee', 'Description']];
    var truth = { noIdPairs: [], feeNet: [], planted: {} };

    var N = 160;
    var txs = [];
    for (var i = 0; i < N; i++) {
      var as = ASSETS[i % 3];
      var out = rand() < 0.45;                      // withdrawal (negative) or deposit
      var amt = round(as.min + rand() * (as.max - as.min), as.dp) * (out ? -1 : 1);
      var off = -30 + Math.floor(i * 29 / N);
      var ref = (out ? 'WD-' : 'DP-') + (1000 + i);
      var cp = pick(COUNTER);
      txs.push({ i: i, as: as, amt: amt, off: off, ref: ref, cp: cp, hash: hash(i), out: out });
    }

    txs.forEach(function (t) {
      ledger.push([t.hash, t.as.a, t.amt, day(t.off), t.cp, t.ref]);
      var lag = rand() < 0.75 ? 0 : 1;
      var qty = t.amt;
      var fee = t.out ? t.as.fee : 0;
      var desc = (t.out ? 'Withdrawal to ' : 'Deposit from ') + t.cp + (rand() < 0.85 ? ' ' + t.ref : '');
      var id = t.hash.toUpperCase().replace(/^0X/, '');
      // ~12 % of statement rows come without a hash
      var noId = rand() < 0.12;
      if (noId) {
        id = '';
        // some of these also settle later or net of a fee, so exact value matching misses them
        if (rand() < 0.6) lag = 2 + Math.floor(rand() * 2);
        if (t.out && rand() < 0.5) { qty = round(t.amt + t.as.fee, t.as.dp); truth.feeNet.push(t.i); }
      }
      statement.push([id, t.as.a, qty, day(t.off + lag), fee, desc]);
      if (noId) truth.noIdPairs.push({ a: t.i + 2, b: statement.length });   // spreadsheet row numbers
    });

    // planted breaks on rows that keep their hash
    function withId(from) { for (var k = from; k < statement.length; k++) if (statement[k][0]) return k; return -1; }
    var r1 = withId(12); statement[r1][2] = round(statement[r1][2] - (statement[r1][1] === 'USDC' ? 10 : statement[r1][1] === 'ETH' ? 0.1 : 0.001), 6);
    var r2 = withId(30); statement[r2][3] = new Date(statement[r2][3].getTime() + 4 * 86400000);
    var r3 = withId(50); statement[r3][1] = statement[r3][1] === 'ETH' ? 'WETH' : statement[r3][1] === 'USDC' ? 'USDT' : 'WBTC';
    var r4 = withId(70); var missingTx = statement[r4][0]; statement.splice(r4, 1);
    truth.planted = { amountRow: r1 + 1, lateRow: r2 + 1, assetRow: r3 + 1, missingInB: missingTx };
    // shift recorded no-ID pair rows after the splice
    truth.noIdPairs.forEach(function (p) { if (p.b > r4 + 1) p.b--; });

    // unbooked on the statement, and a double booking in the ledger
    statement.push([hash(900).toUpperCase().replace(/^0X/, ''), 'ETH', 0.9, day(-2), 0, 'Deposit from Client 1820']);
    var dup = ledger[60].slice(); ledger.push(dup);
    truth.planted.duplicateHash = dup[0];

    return {
      a: { name: 'Internal ledger', rows: ledger },
      b: { name: 'Custody statement', rows: statement },
      truth: truth
    };
  }
  return { build: build };
})();

if (typeof module !== 'undefined' && module.exports) module.exports = ReconSample;
