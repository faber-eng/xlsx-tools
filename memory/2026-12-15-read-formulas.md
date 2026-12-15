# Read formulas: baseline before the change

**Date:** 2026-12-15 · **Milestone:** 0.22.0 (draft)

**Context:** Step 6b adds the option `formulas` to the readers. Without the option, no output may change, and the speed must stay the same. This note holds the baseline from main at 0.21.1 (7020eb2).

**Baseline:**
- `test/support/read-hashes.json` holds one SHA-256 hash for each read fixture, option set, sheet and output kind (rows and objects). `test/read-hashes.test.ts` computes them again and compares. To make the file again after a wanted change, run the test with `UPDATE_READ_HASHES=1`.
- Speed: `node bench/compare/read.js ours 1000000 <kind>`, 5 runs, median. Node.js 26, Windows 10.

| Input | Seconds (runs) | Median seconds | Peak RSS (MB) |
|---|---|---|---|
| plain, 1,000,000 rows | 7.00, 6.85, 7.32, 7.19, 9.11 | 7.19 | 92 |
| shared strings, 1,000,000 rows | 7.42, 7.42, 7.57, 7.92, 7.47 | 7.47 | 192 |

The run noise on this machine is about 5%. One plain run was an outlier at 9.11 seconds.

**Chunk 3, the `.xlsx` reader:**
- `src/sheet-rows.ts` reads `<f>` only with `formulas: true`. Without the option, `open('f')` does nothing and the scanner does not decode the text.
- Speed with the code, 1,000,000 rows, 5 runs, median, alternate runs of main (da81567) and the branch on one machine:

| Input | Main (seconds) | Branch (seconds) |
|---|---|---|
| plain | 6.89 | 6.85 |
| shared strings | 6.63 | 6.61 |

- A shared master with text is always stored, also when it has no `ref`. A missing or bad `ref` means the last row is 1,048,576. A dependant with text uses its own text.
- The eviction lists hold one entry for each master that changes its last row. When they pass 131,072 entries, the reader builds them again from the live table (at most 65,536 entries).
- `formulas` is not in `ReadOptions`, so `xlsxToCsv`, `xlsxToJson` and `xlsToXlsx` never read formulas. The conversions pass `formulas: false` to the reader.
- The overloads are in this order: `formulas: true` (with `FormulaValue`), `formulas: false`, `formulas: boolean` (with `FormulaValue`), and the old signature. The old signature is last, so `Parameters<typeof readRows>` stays the same. A variable with the type `formulas?: boolean` matches the old signature.

**Chunk 4, the SpreadsheetML reader:**
- With `formulas: true`, a `Cell` with `ss:Formula` gives a `FormulaValue`. The formula is the R1C1 text without the leading `=`, converted to A1 for the real row and column of the cell (`MergeAcross` and `Index` are already applied). The result is the `Data` value, typed as without the option. A cell with no `Data` gives the result `null`. An empty formula gives the plain value.
- `ss:ArrayRange` gives `FormulaValue.array` in A1. A range that is not one or two cells, or that leaves the sheet, fails with `BAD_VALUE`.
- Limits: 32,768 characters for `ss:Formula` (`LIMIT`). The A1 text and a text result count against `maxTextChars` and the row text limit. A SpreadsheetML formula has no shared table, so no other table is added.
- Without the option the handler does not read the two attributes and does not allocate.
- HTML, tab-separated text and `.xls` accept `formulas: true` and give plain values. `test/spreadsheetml-formulas.test.ts` asserts this for all three.
- `test/text-fuzz.test.ts` has a SpreadsheetML formula seed, formula insertions, and a third read of each sheet with `formulas: true`.
