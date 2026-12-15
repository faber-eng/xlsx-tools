# Memory

Decisions for this library, newest first. Read the entry before you change that area.

- [Read formulas](memory/2026-12-15-read-formulas.md) — `formulas: true` gives `FormulaValue { formula, result, array }` for `.xlsx` and SpreadsheetML. Overloads. A bounded table of shared formulas. No flag in the conversions or the CLI. Array formulas: read and write, with the top left cell rule. A shifted formula over 8,192 characters is `LIMIT`. The row queue pauses at 4,194,304 characters of text. The note has the baseline hash test, the speed numbers and the security review fixes.
- [Charts read cells and have no cache](memory/2026-12-15-charts.md) — Column, bar, line and pie charts in a `oneCellAnchor` graphicFrame. A chart only holds a range description. The data sheet is open or complete. No cached values, so Quick Look and Numbers show an empty chart. Strict own range parser. Office palette colors.
- [Pictures are floating anchors with a temporary spool](memory/2026-12-15-images.md) — Floating DrawingML pictures, no picture-in-cell. The writer skips a bad image. A workbook limit throws. HTML decodes only `data:` URIs. No image bytes in memory: SHA-256 dedupe into a temporary file, anchors in a second file, media at the end.
- [The reader opens HTML, SpreadsheetML and tab-separated text with own bounded parsers](memory/2026-12-14-text-workbooks.md) — One sheet for each table. No DOCTYPE, no entity, nothing fetched. A pre-pass records byte ranges. A row queue with a budget of 1,048,576 slots pauses the parser. Types by default for HTML and tab text. `maxCells` limits the cell slots. An unclosed comment, script or quote fails with `BAD_XML`.
- [The .xls reader reads BIFF8 with random access and a sort window](memory/2026-12-14-xls-reader.md) — Sniff the magic bytes. Spool a stream to disk. The FAT in memory up to 8 MiB. Each chain walked one time. 1,024 pending rows at most. BIFF5 and passwords fail with a clear code.
- [Conversion uses own CSV and JSON scanners and safe defaults](memory/2026-12-14-conversion-own-scanners.md) — Limits for each input buffer, end-to-end backpressure, `escapeFormulas` off, `sheetOverflow` `'error'`, the date text format.
- [The reader holds one block of rows and a few limited tables](memory/2026-12-14-reader-memory-limits.md) — Packed shared strings use 50 MB for 1,000,000 strings. An array uses 71 MB. Each table in memory has a limit and an error.
- [Links are HYPERLINK formulas](memory/2026-12-14-formulas-links-lists-objects.md) — A link is a formula in its own cell, so memory stays flat. Lists keep one small entry for each column.
- [Sheet layout options](memory/2026-12-13-sheet-layout-options.md) — `freezeRows`, `autoFilter`, `columns`, `maxRowHeight`. Width-aware row height only with column options.
- [Fixed column widths and abort errors](memory/2026-12-13-fixed-widths-and-abort-errors.md) — `columnWidths` turns off the width sample. `abort` destroys the output with the error.
- [The header declares the cell types](memory/2026-12-05-typed-cells-declared-in-header.md) — `data-type` on a `<th>` sets the column type. Values are text by default.
- [The writer completes one sheet at a time](memory/2026-12-05-sheets-in-write-order.md) — `addSheet` completes the open sheet. `position` sets the tab order.
- [Own writer on fflate](memory/2026-12-05-own-writer-on-fflate.md) — The library writes the `.xlsx` parts itself and puts them into a zip with `fflate`.
- [HTML first, no object style API](memory/2026-12-05-html-first.md) — The input is HTML.
- [Streaming order rules](memory/2026-12-05-streaming-order-rules.md) — The writer holds back the first 1,000 rows to calculate column widths.
- [Sheet row limit is an error](memory/2026-12-05-sheet-row-limit-error.md) — Past 1,048,576 rows, the writer throws `SheetRowLimitError`.
- [Fix wrong behavior, do not keep it](memory/2026-12-05-fix-bugs-not-parity.md) — When the old output is clearly wrong (for example black borders from `rgb()` colors), the new version fixes it.
- [Memory safety: fail at the Excel limits](memory/2026-12-13-memory-safety-limits.md) — Past the column, style or number format limit, the writer stops with an error. It does not let memory grow.
- [Performance and usability first](memory/2026-12-05-performance-usability-first.md) — Performance and usability come before all other features.
- [Compress with the zlib of the runtime](memory/2026-12-13-native-zlib-compression.md) — The sheets use `zlib.deflateRawSync` with a sync flush. It is 2 times faster than the JavaScript compression.
- [Roadmap order: reader before more formats](memory/2026-12-14-roadmap-order.md) — Export gaps, then a streaming reader, conversion and an `.xls` reader. No `.xls` writer and no MCP server.
- [Merged cells have a packed list and a limit](memory/2026-12-14-packed-merges.md) — 12 bytes per merged cell, 1,048,576 per sheet, error past the limit.
- [One inflate limit and dropdown lists from a formula](memory/2026-12-14-inflate-budget-list-formula.md) — `maxUncompressedBytes` counts real bytes for all entries, default no limit. `listFormula` keeps the formula as it is.
