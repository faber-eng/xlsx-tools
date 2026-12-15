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
