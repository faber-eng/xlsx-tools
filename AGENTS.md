# Instructions for AI agents

This file tells AI coding agents how to work in this repository. To use the library in an application, read [`skills/xlsx-tools/SKILL.md`](skills/xlsx-tools/SKILL.md).

## Commands

```sh
npm install
npm test                 # all tests, about 80 seconds, with the 48 MB memory tests
npm run examples:check   # type check of examples/
npm run build            # compile to dist/
npm run bench -- 100000 writer
node -r ts-node/register/transpile-only bench/chart-memory.ts 1000000 4   # writer with 4 charts; use 0 for no charts
node bench/compare/read.js all   # reader benchmark, needs bench/compare/node_modules
node bench/compare/read-xls.js all   # .xls reader benchmark, needs dist/ and bench/compare/node_modules
node bench/compare/read-text.js all   # HTML and SpreadsheetML reader benchmark, needs dist/ and bench/compare/node_modules
node bench/compare/convert.js all 1000000   # conversion benchmark, needs dist/ and bench/compare/node_modules
```

Run `npm test` and `npm run examples:check` before each commit.

CI (`.github/workflows/ci.yml`) runs on each pull request and each push to `main`. It runs the tests, the examples (`scripts/ci/run-examples.js`) and the command line tool (`scripts/ci/cli-smoke.js`) on Node.js 22, 24 and 26 and on Bun, on Ubuntu, Windows and macOS. A bench job writes the time and the peak memory of 100,000 rows to the job summary. Do a release only after CI passes on `main`. Tests that cannot run on Bun have `skip: isBun` with the reason (see `test/support/runtime.ts`).

## Structure

| File | Function |
|---|---|
| `index.ts` | The public API. The old functions (`convert`, `createStreamProcessor`) use the new writer. |
| `src/xlsx-writer.ts` | `createXlsxWriter`: the async streaming API. |
| `src/workbook-writer.ts` | Writes the sheet XML row by row into a zip (`fflate` headers, `src/native-deflate.ts` compression). |
| `src/style-registry.ts` | Stores each different style one time and writes `styles.xml`. |
| `src/image-header.ts` | `ImageHeaderParser`: reads the type and size of a PNG, JPEG or GIF from its header, in chunks. Never decodes pixels. |
| `src/image-types.ts` | Image option types, `ImageError` and its codes, the defaults of the limits. |
| `src/image-store.ts` | `ImageStore`: streams each image to a temporary file, SHA-256 dedupe, the tables and the limits. |
| `src/image-cells.ts` | Resolves the images of a row before the layout. Skip or throw. HTML `<img>` sources. |
| `src/image-anchor.ts` | Parses a cell reference such as `A1` for `addImage`. |
| `src/drawing-part.ts` | Pixel and EMU math, anchor XML for pictures and charts, the per-sheet anchor spool (it needs no `ImageStore`), the drawing and relationship parts. One ordered relationship list holds images and charts. |
| `src/chart-types.ts` | Chart option types, `ChartError` and its codes, the limits, the Office palette, the strict range parser and `resolveChart`. |
| `src/chart-part.ts` | The `chartN.xml` part: plot types, axes, series. It has no cached values. |
| `src/table-layout.ts` | Puts cells into columns. Keeps open rowspans between batches. |
| `src/html-rows.ts` | Reads `<tr>`, `<td>` and `<th>` with the `htmlparser2` SAX parser. It does not make a DOM. |
| `src/css-style.ts` | Reads the `style` and `class` attributes. |
| `src/html-template.ts` | The `html` template function and `escapeHtml`. |
| `src/byte-sink.ts` | Outputs: file, `Writable`, buffer. |
| `src/xlsx-reader.ts` | The reader API: `readRows`, `readObjects`, `openWorkbook`. Finds the format from the first bytes. Finds the `.xlsx` parts through the relationships. |
| `src/workbook-source.ts` | `openSource` (makes the temporary file for a `Readable`), `detectSource` and `detectFormat`. Finds the format and the text encoding from the first 64 KiB. |
| `src/random-access.ts` | `RandomAccess` with one file handle (`FileRandomAccess`) or a buffer (`BufferRandomAccess`). |
| `src/cfb-reader.ts` | `CompoundFile`: the header, the FAT, the directory and the stream chunks of an `.xls` container. Every table has a limit. |
| `src/biff-records.ts` | The BIFF record reader, the string assembler for CONTINUE records, `decodeRk`. |
| `src/xls-globals.ts` | The `.xls` workbook globals: sheet list, date system, shared strings, styles. |
| `src/xls-sheet-rows.ts` | Turns `.xls` cell records into rows with a sort window of 1,024 rows. |
| `src/xls-reader.ts` | `XlsWorkbookReader`: the `.xls` side of `openWorkbook`. |
| `src/xls-to-xlsx.ts` | `xlsToXlsx`: the values of one `.xls` sheet to a new `.xlsx` file. |
| `src/text-encoding.ts` | Encoding labels, the windows-1252 table, UTF-8 validation, UTF-16 to UTF-8 temporary file. |
| `src/text-file.ts` | Opens a text source: the byte range after the byte order mark, and the temporary UTF-8 file for UTF-16. |
| `src/text-range.ts` | `rangeChunks` reads a byte range in blocks of 64 KiB and counts the bytes against `maxUncompressedBytes`. |
| `src/row-queue.ts` | `RowQueue`: the rows of a block, with a budget of 1,048,576 cell slots and 4,194,304 characters of text. The parser pauses at the budget. Used by the `.xlsx`, SpreadsheetML and HTML readers. |
| `src/spreadsheetml-index.ts` | The SpreadsheetML pre-pass: the byte range of each worksheet, the date system and the date styles. |
| `src/spreadsheetml-rows.ts` | Turns the `Row`, `Cell` and `Data` elements of one worksheet into rows. |
| `src/spreadsheetml-reader.ts` | `SpreadsheetMlWorkbookReader`. |
| `src/html-tokenizer.ts`, `src/html-entities.ts` | The forgiving HTML tokenizer with bounded buffers, and the 143 named references. |
| `src/html-table-rows.ts` | `HtmlTableTracker` (the table rules), `HtmlCellText` and `HtmlTableRows` (rows of one table). |
| `src/html-number-formats.ts` | The `mso-number-format` hints of CSS classes and `style` attributes. |
| `src/html-reader.ts` | `HtmlWorkbookReader`: the pre-pass that finds each `<table>`, and the reader. |
| `src/text-cell-typing.ts` | `typedTextCell`: the type rules for HTML and tab-separated cells. |
| `src/tsv-reader.ts` | `TsvWorkbookReader`: tab-separated text, with the CSV parser. |
| `src/zip-reader.ts` | Reads the zip directory (with Zip64) and streams one entry. Stops an entry that inflates past its declared size. |
| `src/xml-scanner.ts` | The small XML scanner. Keeps only an incomplete token (1,048,576 characters at most). No DTD. 256 levels of nesting. It pauses on request and can skip to an end tag. |
| `src/sheet-rows.ts` | Turns `sheetData` events into rows and cell values. |
| `src/shared-strings.ts` | The packed shared string table with a byte limit. |
| `src/read-styles.ts` | One byte for each cell style: is it a date. |
| `src/array-areas.ts` | The array range rules (top left cell, size, no overlap, no formula inside) for the writer and the readers. One number for each column. |
| `src/formula-references.ts` | The formula tokenizer: finds each A1 reference, shifts a shared formula to its cell, converts R1C1 to A1, counts the bytes of a compiled formula. |
| `src/object-values.ts` | `FormulaValue`, `LinkValue`, `ImageValue` and the helpers `formula`, `link` and `image`. The reader gives a `FormulaValue` with `formulas: true`. |
| `src/read-values.ts` | Date formats, serial numbers, `_xHHHH_` escapes. |
| `src/xlsx-read-error.ts` | `XlsxReadError` and its codes. |
| `cli.ts` | The `xlsx-tools` command: `convert` and `sheets`. Built to `dist/cli.js`. |
| `src/xlsx-to-text.ts` | `xlsxToCsv` and `xlsxToJson`. Row by row, with `TextOutput`. |
| `src/csv-to-xlsx.ts` | `csvToXlsx`. Delimiter detection, typing and the sheet overflow. |
| `src/json-to-xlsx.ts` | `jsonToXlsx`. Uses `writeObjects` and `JsonRecordScanner`. |
| `src/csv-parser.ts` | The pull CSV parser with the field, record and column limits. |
| `src/json-scanner.ts` | The byte scanner that finds each JSON object, with the size and depth limits. |
| `src/text-output.ts` | Text output with a 64 KiB buffer and `drain` waits. Opens the output at the first write. |
| `src/text-source.ts` | Reads a path, a buffer or a stream in pieces of 64 KiB at most. |
| `src/xlsx-target.ts` | The writer for the conversions. Makes it at the first row. Starts a new sheet when `sheetOverflow` is `'newSheet'`. |
| `src/value-text.ts` | Date text, CSV quoting and JSON values. |
| `src/convert-error.ts` | `ConvertError` and its codes. |

## Rules

1. **Memory must stay flat.** This applies to the reader too: it holds one 64 KiB block of rows, and nothing else grows with the rows. Each thing that stays in memory needs a measured size, a hard limit and a clear `XlsxReadError`. Do not keep rows after the writer writes them. Do not add a DOM parser or a library that builds the full workbook in memory. The memory test fails if you do.
2. **Use `for` loops in code that runs for each row or each cell.** Do not use `map`, `forEach` or `join` there.
3. **Write documents and necessary comments in ASD-STE-100 Simplified Technical English.** Short sentences. Active voice. One instruction in each sentence.
4. **Do not add comments that say what the code does.** Add a comment only when the reason is not clear from the code.
5. **Fix wrong behavior.** Do not keep a bug to match an old version. Record the change in `test/support/golden.ts` (`fixedDefects`) and in `CHANGELOG.md`.
6. **Keep the public API compatible.** Do not change the signature of an exported function in a minor version.
7. **Runtime dependencies:** only `fflate` and `htmlparser2`. `htmlparser2` stays on version 10, because version 11 and later need ES modules and Node.js 20.19.

## Tests

- `test/golden/*.json` holds the output of version 0.5.0 for the fixtures in `test/fixtures/tables.ts`. Do not change these files.
- `test/support/read-xlsx.ts` reads an `.xlsx` file back for the tests of the writer.
- `test/support/build-xls.ts` builds `.xls` files (BIFF8 records and a compound file writer) for the tests. `test/fixtures/read/make-xls-fixtures.ps1` makes the Excel fixtures. It needs Excel. The repository has the files `excel*.xls`, `excel*.xlsx` and `sheetjs.xls`.
- `test/support/build-xlsx.ts` builds small `.xlsx` files for the tests of the reader. `test/fixtures/read/` has files from openpyxl, exceljs and SheetJS, and files that a script made by hand (prefixes, stored entries, Zip64, data descriptors).
- `test/xlsx-reader-safety.test.ts` has the bad input tests and the 48 MB memory tests of the reader. `test/xls-reader-safety.test.ts` does the same for `.xls`. `test/xls-parity.test.ts` compares `.xls` with `.xlsx` files that Excel saved.
- `test/text-detect.test.ts`, `html-reader.test.ts`, `spreadsheetml-reader.test.ts`, `tsv-reader.test.ts`, `html-tokenizer.test.ts`, `xml-scanner.test.ts` and `html-entities.test.ts` test the text readers. `text-parity.test.ts` compares SpreadsheetML with the `.xlsx` files that Excel 2016 saved. `text-reader-safety.test.ts` has the hostile files and the 48 MB memory tests. `max-cells.test.ts` tests the `maxCells` limit with a hostile file of each format. `text-fuzz.test.ts` mutates the fixtures with a fixed seed. `TEXT_FUZZ_ITERATIONS` sets the number of mutants (default 1,500). `test/fixtures/read/make-text-fixtures.ps1` needs Excel and makes the files in `test/fixtures/read/text/`. `make-hand-text-fixtures.js` makes the small hand-made files.
- `test/convert-*.test.ts` test the conversions. `convert-memory.test.ts` runs 200,000 rows each way with a 48 MB heap. It also stops the destination for 400 ms. `convert-cli.test.ts` compiles `cli.ts` and runs it, also with a closed reader (EPIPE).
- `test/charts.test.ts` and `test/chart-security.test.ts` test the chart XML, the ranges, the limits and the temporary files. `test/chart-memory.test.ts` writes 1,000,000 rows with 4 charts with a 48 MB heap. `test/excel/make-chart-fixtures.ts` and `test/excel/check-charts.ps1` open every chart type in Excel and check the fix log, `ChartType` and the point count. They need Excel and do not run with `npm test`.
- The layout test splits the same rows into batches of different sizes. The output must be the same for all sizes.

## Decisions

Read [`MEMORY.md`](MEMORY.md) before you change the design.
