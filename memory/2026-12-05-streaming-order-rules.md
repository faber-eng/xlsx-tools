# Streaming order rules

**Date:** 2026-12-05 · **Milestone:** 0.6.0

**Decision:** The writer holds back the first 1,000 rows to calculate column widths. It keeps merges until the end of the sheet. It keeps open rowspans between batches. Each write waits until the output accepts the data.

**Why:** In the sheet XML, `<cols>` comes before `<sheetData>`, and `<mergeCells>` comes after it. The open rowspan list has a maximum of one entry for each column. The `await` on each write is the backpressure that stops the database read when the output is slow.

**Impact:** A table with a merge on each row uses memory for each merge. `widthSampleRows` sets the held-back rows. The layout test checks that all batch sizes give the same output. See `src/table-layout.ts`, `src/workbook-writer.ts`.
