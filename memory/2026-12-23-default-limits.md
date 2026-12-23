# Default limits against small files with much output

A small file could make much work, because all limits were off. Since 0.29.0 these limits have a default: `maxTextChars` 1 GiB, `maxCells` and `maxHtmlCells` 500,000,000, and `maxOutputBytes` 4 GiB. The largest honest file of the real-file test has 5.7 million cell slots and 95 MB of JSON output. The defaults are a last stop. A server sets lower values.

- The readers count cell slots. A row without a cell counts as one slot, because a 3 KB SpreadsheetML file can make 20 sheets of 1,048,576 blank rows. The writers count the cells that they make, with the padding.
- `maxHtmlCells` counts HTML input only. A limit on `writeRows` and `writeObjects` breaks large exports of trusted data. The name is not `maxCells`, which counts all cells. The Go port uses `MaxHTMLCells`.
- `convert` finds the number of cells from the width and the row count before it opens the output.
- `csvToXlsx` and `jsonToXlsx` keep the padding cells, because they have borders that the user sees.
- `xlsToXlsx` gives the layout a packed row: values and column numbers, no `CellInput`. Thus a packed row cannot hold a span, a formula, a link, a picture or a style.
- The template writer has `maxHtmlCells` for its `writeChunk`, one budget for all areas and sheets. Its other rows have no new limit: the template row bounds the cells of each output row.
