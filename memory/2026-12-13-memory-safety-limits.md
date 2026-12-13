# Memory safety: fail at the Excel limits

**Date:** 2026-12-13 · **Milestone:** 0.11.0

**Decision:** Some input is past an Excel limit. It makes memory grow, or it makes a file that Excel cannot open. For this input, the writer stops with an error. This applies to cells after column 16,384, more than 65,490 cell styles and number formats of more than 255 characters. A `colspan` that goes past the last column stops at the last column, because a browser also shows such a table. Cell text stops at 32,767 characters while the HTML reader reads it. The writer runs its calls in order and waits for the output after each 256 rows.

**Why:** An audit before the public comparison found two problems. One `colspan` attribute could stop the process. Many different styles made memory grow until the end. "Memory stays flat" must be true for bad input too, or the README must say where it is not true.

**Impact:**
- The style key cache clears itself at 4 × 65,490 keys. Different CSS text for the same style (for example `red` and `#ff0000`) makes new keys, but not new styles.
- `abort()` uses `finished()` and checks `destroyed`, so it completes for each type of `Writable`.
- The memory that still grows is in the README section "Memory": merged cells, different styles, one call and the width sample. `test/memory-safety.test.ts` checks the fixes.
