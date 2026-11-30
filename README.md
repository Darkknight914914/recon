# Recon: two-sided reconciliation for Excel and CSV, with a match model

**[Try it live](https://darkknight914914.github.io/recon/)**: opens with sample data, or load your own two files. Files are read in your browser and never uploaded.

![Recon's importance matrix: which inputs drive the match model, overall and per asset](docs/screenshot.png)

Operations and finance teams spend hours putting two exports side by side: the internal ledger against the bank or custody statement, the payout file against what actually settled, one system's export against another's. Recon does that matching and explains every difference.

## What it does

1. **Load side A and side B.** Two files, or one workbook with both sheets. Opens .xlsx, .xlsm, .xlsb, .xls, .ods, .csv and .tsv, including German formats (`1.250,00`, `01.10.2026`, semicolon CSVs) and reports with title rows above the header.
2. **Suggests how to match.** Recon looks at column names *and* values to find:
   - the ID to match on (e.g. `Tx hash` = `Transaction ID`, matched ignoring case, spaces and a leading `0x`)
   - the amount, date and asset/currency columns to compare
   - the sign convention (a bank showing a payment as −1,200 where the ledger books +1,200)
   - the tolerance (exact for crypto amounts, ±0.005 for cents, ±1 day for settlement dates)
3. **Explains every break.**
   - **Value breaks:** same ID, different amount, asset or date, with the difference
   - **Missing in B / missing in A:** booked but not settled, or settled but never booked
   - **Duplicates:** the same ID twice on one side (a double booking)
   - **Paired without ID:** rows without a reference, matched because all compared values agree
4. **Totals per group** (e.g. per asset or currency): A, B and the difference, so you see which balance is off before reading row by row.
5. **Downloads a recon workbook** (.xlsx) with a summary, totals, every break side by side, the matched pairs and both sheets with the break cells colored, or just the breaks as CSV.

Everything is editable: add match columns, change tolerances, switch the sign convention. The setup is remembered for files with the same columns.

## Six steps

`01 Ingest → 02 Configure → 03 Reconcile → 04 Train → 05 Analyze → 06 Predict`

Steps 01–03 are the rule-based reconciliation described above. Steps 04–06 add machine learning for the rows that rules can't pair, typically statement lines that arrive without a transaction ID.

### 04 Train: a match model that learns from your own data

- **Labels come for free.** Every pair matched by ID in step 03 is a known true pair. The closest wrong candidates (similar amount, date and asset) and random others become known non-pairs.
- **The ID is never an input.** The model only sees what is still available when the ID is missing: amount gap, exact amount, days apart, same asset, text similarity of the descriptions, a shared reference (e.g. `WD-1042` in both texts) and direction.
- **Augmentation.** ID-matched pairs are usually near-perfect, while the leftovers are the messy ones (fee deducted, settled late, reference missing). Each real pair gets a varied copy so the model learns that a true match can differ a little. Without this, the model learned one rule ("exact amount = match") and missed fee-netted pairs.
- **Model.** L2-regularised logistic regression with class weights, trained in the browser in about 0.1 s. Simple on purpose: every proposal can be explained.
- **Honest evaluation.** 25 % of transactions are held back (a pair and its wrong candidates stay together), and the page reports AUC, precision and recall on those plus a score histogram.

### 05 Analyze: importance matrix

Like a coefficient-of-prognosis matrix in surrogate modelling: rows are groups (all transactions and each asset/currency), columns are the inputs, each cell is that input's share of the model's matching power (permutation importance, AUC drop when the input is shuffled), and the last column is the AUC per group. Also shows the model weights and the confusion matrix.

### 06 Predict: proposals you accept or reject

The model scores every combination of unmatched rows, proposes the best one-to-one pairs with a probability and the top reasons ("identical amount", "2 days apart", "descriptions 63 % alike"), and waits for your decision. Accepted pairs count as matched in the workbook; accepts and rejects are added to the training data for the next model. The model is kept in the browser, so next month's files can use it straight away.

On the sample month (160 transactions, 19 statement rows without an ID): test AUC 1.00, precision 91 %, recall 100 %, and all 16 proposals above 60 % were the true hidden pairs.

## Run it

- **Online:** the live link above (GitHub Pages).
- **Offline:** download `index.html` and open it in a browser. The Excel reader loads from a CDN the first time; CSV files work fully offline.

## Project layout

| Path | What |
|---|---|
| `src/ml.js` | Match model: pair features, training set with hard negatives and augmentation, logistic regression, AUC/precision/recall, permutation importance, one-to-one proposals with explanations |
| `src/recon.js` | Matching engine: key matching, tolerances, sign conventions, fallback pairing, duplicates, totals, mapping suggestions. Pure JavaScript, no DOM. |
| `src/export.js` | Builds the recon workbook and the breaks CSV |
| `src/app.js`, `src/template.html` | The page |
| `src/sample.js` | Sample ledger and custody statement with planted breaks |
| `vendor/` | Spreadsheet reading (CSV, number and date parsing) and a dependency-free .xlsx writer, copied in so the repo has no build dependencies |
| `tests/recon.test.js` | 28 tests (including model accuracy on hidden pairs), run with `node tests/recon.test.js` |
| `build.py` | Builds `index.html` (one self-contained page) from the sources |

## Status

Prototype, tested on sample crypto ledger/custody data, bank-vs-ledger exports and 20,000-row files (matched in well under a second; the model trains on 2,000 pairs in a few seconds). Built with Claude as a coding partner.

## Ideas for next versions

- Break-cause classifier (timing, fee, FX, duplicate, typo) trained on resolved breaks
- Many-to-one matching (one statement line settling several ledger bookings, e.g. batched withdrawals or fees netted out)
- Fee handling: compare `amount` against `amount − fee`
- Ageing of open items (how long has a break been open?)
- Saved recon templates per counterparty
