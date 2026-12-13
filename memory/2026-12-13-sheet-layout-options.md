# Sheet layout options

**Date:** 2026-12-13 · **Milestone:** 0.10.0

**Decision:** Each sheet accepts `freezeRows`, `autoFilter`, `columns` (`width`, `wrap`, `verticalAlign`) and `maxRowHeight`. The row height uses the column widths only when the sheet sets `columns` or `columnWidths`. Without these options, the writer keeps the old rule of 30 characters for each line. The CSS properties `white-space` and `vertical-align` set the same values for one cell. The CSS of a cell has priority over its column.

**Why:** The gmp-sustainability export has links of 300 characters in a column with a width of 40. With the old rule, these links made each row very high. The old rule stays the default, so that the output of all earlier exports does not change. The golden tests check this. `freezeRows` is a number and not "freeze the header". With fixed widths, the writer starts the sheet XML at once. At that time, it does not know the number of header rows.

**Impact:**
- `<sheetViews>` comes directly after `<worksheet>`. `<autoFilter>` comes after `</sheetData>` and before `<mergeCells>`. The filter starts at the last header row that `writeHeader` wrote, or at row 1.
- `workbook.xml` gets a `_xlnm._FilterDatabase` defined name for each sheet with a filter. `localSheetId` is the tab position.
- The writer keeps one style index cache for each column with `wrap` or `verticalAlign`, so the style lookup does not make new objects for each cell.
- See `src/workbook-writer.ts`, `test/sheet-layout.test.ts`.
