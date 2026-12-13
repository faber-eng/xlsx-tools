# Fixed column widths and abort errors

**Date:** 2026-12-13 · **Milestone:** 0.9.0

**Decision:** When the caller sets `columnWidths`, the writer writes `<cols>` and starts `<sheetData>` at once. It does not hold back rows. Columns after the last width get the Excel default width. The writer does not calculate them. `abort(error)` destroys a `Writable` output with `error`. Without an error, it uses the error "The export stopped before it was complete".

**Why:** The rms-base-api import error file sets fixed widths, as exceljs did. To calculate some widths, the writer must hold back rows. Fixed widths for all columns, or none, keep the rule simple and the memory flat. An upload to R2 or S3 reads the output through a stream. A stream that ends without an error looks like a complete file. When the writer destroys the stream with the caller's error, the reader knows why the export stopped.

**Impact:** `columnWidths` of `createXlsxWriter` also applies when `addSheet` names the first sheet before the first row, the same as `expectedRows`. `writeRows([{ cells: [] }])` still writes no row. For an empty row, write one empty cell. See `src/workbook-writer.ts`, `src/byte-sink.ts`, `test/column-widths.test.ts`.
