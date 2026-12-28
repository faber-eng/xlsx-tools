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
- Reader fuzz (`test/formula-fuzz.test.ts`, `FORMULA_FUZZ_ITERATIONS`, default 20,000, `FORMULA_FUZZ_SEED`). It changes `<f>` elements of the eight sheets of `formulas.xlsx` (`t`, `si`, `ref`, text, order, huge `si`, many masters, missing masters, overlapping ranges, cuts, byte flips) and `ss:Formula` and `ss:ArrayRange` of `formulas.xml`. The fuzz test reads each file three times (rows with formulas, objects with formulas, rows without). Limits: only `XlsxReadError`, 2,000 ms for each file, 64 MB of heap growth. Since 2026-12-28 this test is in four files, `test/formula-fuzz-1.test.ts` to `test/formula-fuzz-4.test.ts`, with the shared code in `test/support/formula-mutants.ts`. Each file makes all mutants from the same seed and reads each fourth one. Together they read the same 20,000 mutants. The reason: one file used 11 to 12 minutes, and a slow CI runner went past the limit of 30 minutes. The heap limit is now 16 MB for each file, so a leak of the same size for each read still fails. A fuzz run before a release needs all five files, `formula-fuzz.test.ts` and the four parts.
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

**Security review fixes (independent review, Opus):**
- H1, memory amplification. A shared master of 8,190 characters and 4,000 dependants (a 1.7 KB file) used 1.1 GB with the limits of the README. The process stopped with an out of memory error. Cause 1: `shiftFormula` built the text with `+=` and never made it flat. V8 keeps such a string as a tree of pieces. That costs 6.3 heap bytes for each counted character, against 1.09 flat. `ownText` (`(' ' + text).substring(1)`) makes the copy flat. Cause 2: the row queue paused on cells only. One 64 KiB chunk of dependants expanded about 74,000,000 characters before the caller got a row. The queue now also pauses at 4,194,304 characters of text (`MAX_QUEUED_TEXT_CHARS`). The cap is one eighth of the row limit of 33,554,432 characters. It costs 8 MiB of heap at most for two-byte text. A row is never split. One row can pass the cap by up to 33,554,432 characters.
- Measured with `--expose-gc`, 7,192,500 characters kept: 43.3 MB before, 7.4 MB after.
- I1: a shifted formula over 8,192 characters now fails with `LIMIT` in the `.xlsx` reader. No file that Excel saves has one, and the writer would refuse it. The old test "a shifted formula can pass 8,192 characters" now asserts `LIMIT`.
- The test with 65,536 two-byte masters has a peak of 43 to 47 MB on different machines and runs. Linux CI gave 47.0 MB with a copy of each formula. Node 22 on macOS arm64 gave 54.2 MB, because the peak sample also counts garbage that the young generation keeps. Thus this test checks the live heap after each collection: it must stay under 44 MB (38.1 MB on Windows). The child process first ran with a 48 MB old space. It stopped with `Reached heap limit` now and then on Node.js 24 (Linux CI), because the live heap is about 40 MB and the peak is 43 to 47 MB. It now runs with a 64 MB old space (as the over-limit test) and must finish with no out of memory error. The live heap bound of 44 MB is the check for growth. The test with two-byte masters over the byte limit fills the table to 32 MiB before it causes `LIMIT`. Under a 48 MB heap, it stopped with an out of memory error once on Windows CI. It now runs with a 64 MB heap. It still expects exit code 1 and the `LIMIT` message, so a missing cap fails the test.
- I3: not changed. The text of a plain formula stays a part of the parser chunk, as the text of a string value does. A caller that keeps many rows keeps the chunks. A copy of each formula costs about 1.5 MB more heap at the peak of the test with 65,536 masters. That test has little room under 48 MB. The text of a master (the table) and the text of a shifted formula are copies.
- L2: `wantsText` is `inValue || inInlineText || inFormula` after each close, so a `<f>` inside `<t>` or `<v>`, and a `<v>` inside `<f>`, do not drop text.
- L3: the R1C1 converter can grow the text 8 times (`R` at row 1,048,576 gives 15 characters). The comment says 8 and the output is flat.
- M1 and L1: `src/array-areas.ts` holds the rules for the writer and the two readers. The formula must be in the top left cell. A range has 1,048,576 cells at most. A range cannot overlap an open range, and a formula cannot be inside one. Two `Int32Array` tables of 32,768 numbers (a tree over the 16,384 columns that holds the last row that covers each column) hold the state, 256 KiB at most for each sheet. A range always starts in the current row, so one comparison for each column finds an overlap. Plain values inside a range stay allowed, because Excel saves the results of the other cells as values. The writer throws a plain `Error`, as for the other cell errors of the writer. The readers throw `BAD_VALUE`. Excel check (`test/excel/make-array-fixtures.ts`, `check-arrays.ps1`, Excel 16): a valid file with a 3-cell array, a 1-cell array and a 2 by 2 array opens with no error log. A file with an overlap, or with a formula inside a range, does not open (Excel stops). A file with the formula outside the top left cell opens, but Excel moves the array to the range of the `ref`. The meaning changes with no message. The rule stays.
- I2: the README and `SKILL.md` say that a formula from a file you do not trust becomes a live formula when you write it again. They also say how to check it.
- The test "the output never passes the zip limit" compared two zips byte for byte. The zip header holds the time from `Date.now()`, so the test failed when a second changed between the two writes. The test now fixes `Date.now`.
- Fuzz after the fixes: 200,000 mutants in four shards of 50,000 (seeds 7919, 15838, 23757, 31676). No failure. The shards took 14 to 23 minutes each.
- The read speed with `formulas: false`, 1,000,000 plain rows, 5 runs: 6.81, 7.02, 6.67, 6.62, 6.69 seconds (median 6.69, main 6.91). Shared strings: 6.67 seconds. Peak RSS 79 MB and 179 MB.
- Go port: v0.12.0 must apply the same rules (4,194,304 characters of text for each block, `LIMIT` for a shifted formula over 8,192 characters, the array rules).

**Release 0.22.1 (review of the Go port):**
- Medium, CPU: `ArrayAreas` looped over each column of a range for each array formula. A file with `ref="A{r}:XFD{r}"` in each row made the read with `formulas: true` slower (see the numbers below). `ArrayAreas` now uses a segment tree over the 16,384 columns (largest last row in each node, lazy assignment), as the Go port does. The answers are the same. `test/array-areas.test.ts` compares the tree with the old loop on random operations and checks the time ratio (best of 5, bound 6 times plus 50 ms).
- Measured, 131,072 rows with one full-row array formula, best of 3, milliseconds with `formulas: false` and `formulas: true`. `.xlsx` before: 279 and 2,630. `.xlsx` after: 277 and 339. SpreadsheetML before: 361 and 2,782. SpreadsheetML after: 360 and 507.
- Low: the A1 text from `r1c1ToA1` was not checked. `r1c1ToA1(text, row, column, maxOutput)` returns `undefined` when the output passes `maxOutput`, and the SpreadsheetML reader then throws `LIMIT` with the message of the other formula limits. The limit is 32,768 UTF-16 characters, as in Go. Go stops at 98,304 bytes and checks the 32,768 characters at the end. The results are the same.
- Read speed with `formulas: false`, 1,000,000 plain rows, 3 runs: 7.32, 6.68, 6.61 seconds (median 6.68). The hash test does not change.
- Go v0.12 and npm 0.22.1 now agree on both rules.

**Decisions:**
- Types are overloads. `FormulaValue` is in the cell type only with `formulas: true`. `CellValue` does not change.
- The conversions and the command line tool keep results only. There is no `--formulas` flag.
- Array formulas: the reader gives `FormulaValue.array` and the writer writes `t="array"` with the range. The range must contain the cell of the formula and must have at most 1,048,576 cells. The caller writes the other cells of the range.
- The writer writes a shared formula as a plain formula in each cell.
- `.xls`, HTML and tab-separated text accept the option and give plain values.
- Go port: v0.12.0 must use the same limits (65,536 masters, 320 bytes for each master, 32 MiB), the same overload rules and the same text.
