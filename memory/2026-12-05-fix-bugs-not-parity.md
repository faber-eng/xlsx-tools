# Fix wrong behavior, do not keep it

**Date:** 2026-12-05 · **Milestone:** 0.6.0

**Decision:** When the old output is clearly wrong (for example black borders from `rgb()` colors), the new version fixes it.

**Why:** The package must work for its users. Parity with a bug has no value.

**Impact:** The golden tests record each fix in `fixedDefects` in `test/support/golden.ts`. `CHANGELOG.md` lists each fix.
