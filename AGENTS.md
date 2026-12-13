# Instructions for AI agents

This file tells AI coding agents how to work in this repository. To use the library in an application, read [`skills/xlsx-tools/SKILL.md`](skills/xlsx-tools/SKILL.md).

## Commands

```sh
npm install
npm test                 # all tests, about 30 seconds, with the 48 MB memory test
npm run examples:check   # type check of examples/
npm run build            # compile to dist/
npm run bench -- 100000 writer
node bench/compare/read.js all   # reader benchmark, needs bench/compare/node_modules
```

Run `npm test` and `npm run examples:check` before each commit.

## Structure

| File | Function |
|---|---|
| `index.ts` | The public API. The old functions (`convert`, `createStreamProcessor`) use the new writer. |
| `src/xlsx-writer.ts` | `createXlsxWriter`: the async streaming API. |
| `src/workbook-writer.ts` | Writes the sheet XML row by row into a zip (`fflate` headers, `src/native-deflate.ts` compression). |
| `src/style-registry.ts` | Stores each different style one time and writes `styles.xml`. |
| `src/table-layout.ts` | Puts cells into columns. Keeps open rowspans between batches. |
| `src/html-rows.ts` | Reads `<tr>`, `<td>` and `<th>` with the `htmlparser2` SAX parser. It does not make a DOM. |
| `src/css-style.ts` | Reads the `style` and `class` attributes. |
| `src/html-template.ts` | The `html` template function and `escapeHtml`. |
| `src/byte-sink.ts` | Outputs: file, `Writable`, buffer. |
| `src/xlsx-reader.ts` | The reader API: `readRows`, `readObjects`, `openWorkbook`. Finds the parts through the relationships. Makes the temporary file for a `Readable`. |
| `src/zip-reader.ts` | Reads the zip directory (with Zip64) and streams one entry. Stops an entry that inflates past its declared size. |
| `src/xml-scanner.ts` | The small XML scanner. Keeps only an incomplete token (1,048,576 characters at most). No DTD. |
| `src/sheet-rows.ts` | Turns `sheetData` events into rows and cell values. |
| `src/shared-strings.ts` | The packed shared string table with a byte limit. |
| `src/read-styles.ts` | One byte for each cell style: is it a date. |
| `src/read-values.ts` | Date formats, serial numbers, `_xHHHH_` escapes. |
| `src/xlsx-read-error.ts` | `XlsxReadError` and its codes. |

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
- `test/support/build-xlsx.ts` builds small `.xlsx` files for the tests of the reader. `test/fixtures/read/` has files from openpyxl, exceljs and SheetJS, and files that a script made by hand (prefixes, stored entries, Zip64, data descriptors).
- `test/xlsx-reader-safety.test.ts` has the bad input tests and the 48 MB memory tests of the reader.
- The layout test splits the same rows into batches of different sizes. The output must be the same for all sizes.

## Decisions

Read [`MEMORY.md`](MEMORY.md) before you change the design.
