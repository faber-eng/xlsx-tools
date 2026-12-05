# Sheet row limit is an error

**Date:** 2026-12-05 · **Milestone:** 0.6.0

**Decision:** Past 1,048,576 rows, the writer throws `SheetRowLimitError`. It does not start a new sheet automatically.

**Why:** An automatic split hides a change in the data shape. The user must decide how to split the data.

**Impact:** `expectedRows` lets the caller fail before the first write. Do not add automatic rollover unless the maintainers ask for it. Since 0.7.0, the caller can split the data with `addSheet` and `remainingRows`.
