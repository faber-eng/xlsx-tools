# Read formulas

**Date:** 2026-12-15 · **Milestone:** 0.22.0

**Context:** Step 6b adds the option `formulas` to the readers. Without the option, no output may change, and the speed must stay the same. This note holds the decisions, the limits and the numbers. The baseline is from main at 0.21.1 (7020eb2).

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
- Limits: 32,768 characters for `ss:Formula` (`LIMIT`). The A1 text and a text result count against `maxTextChars` and the row text limit. A SpreadsheetML formula has no shared table, so the reader adds no other table.
- Without the option the handler does not read the two attributes and does not allocate.
- HTML, tab-separated text and `.xls` accept `formulas: true` and give plain values. `test/spreadsheetml-formulas.test.ts` asserts this for all three.
- `test/text-fuzz.test.ts` has a SpreadsheetML formula seed, formula insertions, and a third read of each sheet with `formulas: true`.

**Chunk 7, safety and speed proof:**
- Reader fuzz (`test/formula-fuzz.test.ts`, `FORMULA_FUZZ_ITERATIONS`, default 20,000, `FORMULA_FUZZ_SEED`). It changes `<f>` elements of the eight sheets of `formulas.xlsx` (`t`, `si`, `ref`, text, order, huge `si`, many masters, missing masters, overlapping ranges, cuts, byte flips) and `ss:Formula` and `ss:ArrayRange` of `formulas.xml`. The fuzz test reads each file three times (rows with formulas, objects with formulas, rows without). Limits: only `XlsxReadError`, 2,000 ms for each file, 64 MB of heap growth.
- Run of 200,000 mutants (four shards of 50,000, seeds 7919 to 31676): no failure. Slowest file 164 ms. Heap growth after a forced collection at most 16 MB. Outcomes for each 50,000: about 37,000 `BAD_XML`, 19,500 `BAD_VALUE`, 4,600 `LIMIT`, 10 to 18 `UNSUPPORTED`.
- Bug 1: the table kept the text of a master as a slice of the decoded XML chunk. Every chunk with a live master stayed in memory, so the table held about the whole sheet text. 65,536 masters with 207-character two-byte text ran out of memory at 48 MB, below the `LIMIT` of 32 MiB. The reader now copies the text of a master (`registerShared`).
- Bug 2: the rule counted 64 bytes for each group. The measured cost is about 320 bytes (Map entry, entry object, compiled object, `Int32Array`, eviction list). The rule counts 320 now (`compiledFormulaBytes`). The Go port must use the same number.
- Heap tests under `--max-old-space-size=48` (`test/formula-safety.test.ts`, `FORMULA_HEAP_REPORT=1` prints the numbers):

| Case | Peak heap (MB) |
|---|---|
| 65,536 live masters, 18 characters each | 37.6 |
| 2,000 masters of 8,000 characters | 23.5 |
| 65,536 masters, 60 two-byte characters (just under the byte limit) | 43.6 |
| 4,000 rows of 4 formulas of 8,000 characters | 12.5, flat at 8.6 after a collection |
| 200,000 rows with 2 array formulas | 16.8, flat at 8.9 |
| 200 two-byte characters, 65,536 masters | `LIMIT` for bytes, no out of memory |

- Read speed with `formulas: false`, 1,000,000 plain rows, 5 alternate runs of main (7020eb2) and the branch, seconds. Main: 8.38, 6.91, 6.94, 6.66, 6.75 (median 6.91). Branch: 7.04, 6.85, 6.80, 6.79, 6.66 (median 6.80). Peak RSS 79 MB for both. The difference is inside the noise.
- `node bench/compare/read-formulas.js read|write <rows> [plain|shared]`, 1,000,000 rows of 5 formula cells, Node.js 26, Windows 10, 3 runs:

| Operation | Seconds (runs) | Peak RSS (MB) | File (MB) |
|---|---|---|---|
| read, plain formulas, `formulas: true` | 8.08, 7.93, 8.15 | 81 | 55.4 |
| read, shared formulas, `formulas: true` | 7.32, 7.38, 7.44 | 112 | 36.9 |
| write, 1,000,000 rows of `FormulaValue` cells | 12.02, 11.84, 11.97 | 126 | 55.4 |

**Decisions:**
- Types are overloads. `FormulaValue` is in the cell type only with `formulas: true`. `CellValue` does not change.
- The conversions and the command line tool keep results only. There is no `--formulas` flag.
- Array formulas: the reader gives `FormulaValue.array` and the writer writes `t="array"` with the range. The range must contain the cell of the formula and must have at most 1,048,576 cells. The caller writes the other cells of the range.
- The writer writes a shared formula as a plain formula in each cell.
- `.xls`, HTML and tab-separated text accept the option and give plain values.
- Go port: v0.12.0 must use the same limits (65,536 masters, 320 bytes for each master, 32 MiB), the same overload rules and the same text.
