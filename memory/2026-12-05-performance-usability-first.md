# Performance and usability first

**Date:** 2026-12-05 · **Milestone:** 0.6.0

**Decision:** Performance and usability come before all other features. All shapes of table data must work before features such as images.

**Why:** The library exists for large exports from real applications.

**Impact:** Release order: 0.6.0 streaming writer, 0.7.0 multiple sheets, 0.8.0 number and date cells. Code that runs for each row or each cell uses `for` loops, not `map`, `forEach` or `join`. Examples use the same loops.
