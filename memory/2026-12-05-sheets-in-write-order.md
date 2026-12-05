# The writer completes one sheet at a time

**Date:** 2026-12-05 · **Milestone:** 0.7.0

**Decision:** `addSheet` completes the open sheet. The writer cannot go back to an earlier sheet. The tab order comes from `position`, not from the write order. The writer writes `workbook.xml`, the relationships and `[Content_Types].xml` after the last sheet.

**Why:** A zip entry must be complete before the next entry starts. To write two sheets at the same time, the writer must keep one of them in memory or in a temporary file. That breaks flat memory.

**Impact:** A summary sheet comes last in the write order. Use `position: 0` to show it first. Do not add a way to go back to a sheet without a design for disk storage.
