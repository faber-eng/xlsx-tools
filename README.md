<p align="center"><img src="https://raw.githubusercontent.com/faber-eng/xlsx-tools/main/assets/logo.svg" width="96" alt="xlsx-tools logo"></p>

# @faber-eng/xlsx-tools

Make Excel (`.xlsx`) files from HTML tables in Node.js, and read large `.xlsx` and `.xls` files row by row. The reader also opens the HTML, XML and text files that programs save with an `.xls` name.

Docs: <https://xlsx-tools.faberengineering.tech/docs/>. Roadmap: <https://xlsx-tools.faberengineering.tech/roadmap/>.

- **Use the HTML that you have.** Your table and its CSS styles become the Excel file. `colspan` and `rowspan` become merged cells.
- **Large files, low memory.** The library writes the file in parts. 1,000,000 rows take about 8 seconds. Memory use does not grow with the number of rows.
- **Numbers and dates.** Declare the type in the header. Excel can then calculate with the values.
- **Formulas, links and dropdown lists.** Write `SUM` formulas, clickable links and Excel lists, from HTML or from objects.
- **Read large files.** `for await (const row of readRows(file))` reads 1,000,000 rows with flat memory. It opens `.xlsx` files, Excel 97-2003 `.xls` files, and HTML tables, SpreadsheetML 2003 files and tab-separated text with an `.xls` name. See [Read files](#read-files).
- **Convert files.** `.xlsx` to and from CSV and JSON with streams, `.xls` (and HTML, XML and text with an `.xls` name) to CSV, JSON and `.xlsx`, and the `xlsx-tools` command. See [Convert files](#convert-files).
- **More than one sheet.** Write each sheet in turn. Put the tabs in any order.
- **Pictures and charts.** Put PNG, JPEG and GIF pictures and column, bar, line and pie charts on a sheet, with flat memory. See [Pictures](#pictures) and [Charts](#charts).
- **Send the file anywhere.** Write to a file, to an HTTP response, to Amazon S3, or to any Node.js stream.
- **Small.** Two dependencies: [`fflate`](https://www.npmjs.com/package/fflate) and [`htmlparser2`](https://www.npmjs.com/package/htmlparser2). No browser.

## Install

```sh
npm install @faber-eng/xlsx-tools
bun add @faber-eng/xlsx-tools
pnpm add @faber-eng/xlsx-tools
yarn add @faber-eng/xlsx-tools
```

You need Node.js 22 or later, or Bun.

To run the command line tool with no install:

```sh
npx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
bunx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
pnpm dlx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
yarn dlx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
```

## Start

### A small table

Use `convert` when the full table is in one HTML string.

```ts
import { convert } from '@faber-eng/xlsx-tools'

await convert(`
    <table>
        <tr><th>Name</th><th>Score</th></tr>
        <tr><td>Alice</td><td>95</td></tr>
    </table>`, 'scores.xlsx')
```

### A large table from a database

Use `createXlsxWriter` when the rows come from a database or an API. Send the rows one page at a time.

```ts
import { createXlsxWriter, html } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter('orders.xlsx')
try {
    await writer.writeHeader(html`
        <tr style="background-color:#007bff; color:#ffffff; font-weight:bold">
            <th>Order</th><th>Customer</th><th>Amount</th>
        </tr>`)

    for await (const page of db.orderPages()) {
        let rowsHtml = ''
        for (const order of page) {
            rowsHtml += html`<tr><td>${order.id}</td><td>${order.customer}</td><td>${order.amount}</td></tr>`
        }
        await writer.writeChunk(rowsHtml)
    }

    await writer.end()
} catch (error) {
    await writer.abort(error as Error)
    throw error
}
```

How this code works:

1. `html` escapes each value. A customer name such as `Tom & Jerry` or `<b>` stays as text. It does not break the table.
2. `await writer.writeChunk(...)` waits until the file accepts the rows. Then the loop reads the next page. Pages do not collect in memory.
3. `end()` completes the file.
4. If an error occurs, `abort()` removes the partial file.

## Examples

The [`examples/`](https://github.com/faber-eng/xlsx-tools/tree/main/examples) folder has examples that you can run. Each example reads rows in pages, as from a database.

| Example | What it shows |
|---|---|
| [01-flat-table](https://github.com/faber-eng/xlsx-tools/tree/main/examples/01-flat-table) | A simple table. Colors from the data. Escaping. |
| [02-multi-level-header](https://github.com/faber-eng/xlsx-tools/tree/main/examples/02-multi-level-header) | A header with two levels, made with `colspan` and `rowspan`. |
| [03-grouped-rowspan](https://github.com/faber-eng/xlsx-tools/tree/main/examples/03-grouped-rowspan) | Orders with their lines. One merged cell for each order. |
| [04-large-export](https://github.com/faber-eng/xlsx-tools/tree/main/examples/04-large-export) | 1,000,000 rows. |
| [05-outputs](https://github.com/faber-eng/xlsx-tools/tree/main/examples/05-outputs) | A file, an HTTP response, a buffer, and Amazon S3. |
| [06-multiple-sheets](https://github.com/faber-eng/xlsx-tools/tree/main/examples/06-multiple-sheets) | More than one sheet. Tab order. Split large data into sheets. |
| [07-numbers-and-dates](https://github.com/faber-eng/xlsx-tools/tree/main/examples/07-numbers-and-dates) | Number, date and true/false columns with Excel formats. |
| [10-convert-csv](https://github.com/faber-eng/xlsx-tools/tree/main/examples/10-convert-csv) | Convert between `.xlsx`, CSV and JSON. |
| [11-images](https://github.com/faber-eng/xlsx-tools/tree/main/examples/11-images) | Pictures in cells and a logo on a sheet. |

## Speed and memory

These results come from a Windows 10 laptop with Node.js 26.13 and Bun 1.4.4. The write tests use version 0.23.0, and the read tests use 0.22.1. The reader did not change in 0.23.0. Each row has 5 columns with the default style. Each result is the median of 3 runs. The write and read tests use the same file.

| Rows | Action | Node.js 26 time | Node.js 26 memory (peak) | Bun 1.4 time | Bun 1.4 memory (peak) | File size |
|---|---|---|---|---|---|---|
| 100,000 | Write | 0.9 s | 107 MB | 1.0 s | 65 MB | 3.4 MB |
| 100,000 | Read | 0.9 s | 79 MB | 0.8 s | 64 MB | 3.4 MB |
| 1,000,000 | Write | 7.7 s | 134 MB | 7.4 s | 66 MB | 33 MB |
| 1,000,000 | Read | 6.9 s | 92 MB | 6.2 s | 65 MB | 33 MB |

"Memory (peak)" is the largest memory use of the process during the action. Run `node bench/compare/run.js ours 1000000` to write, and `node bench/compare/read.js ours 1000000 plain` to read.

This library can write and read 1,000,000 rows when Node.js has only 48 MB of memory for JavaScript objects (`--max-old-space-size=48`). Version 0.6.0 started this: the streaming rewrite cut the peak memory for 1,000,000 rows from 3,785 MB to 352 MB.

### Compared with other libraries

The same 5 columns (a number, two texts, an amount and a status) on the same laptop. Each result is the median of 3 runs. This library always writes a style (border and alignment) on each cell. Run `node bench/compare/run.js ours 1000000` or `ours-styled` to repeat a test.

**Without styles.** The other libraries write no styles.

| Rows | Library | Node.js 26 time | Node.js 26 memory (peak) | Bun 1.4 time | Bun 1.4 memory (peak) |
|---|---|---|---|---|---|
| 100,000 | **@faber-eng/xlsx-tools 0.23.0** | **0.9 s** | **107 MB** | **1.0 s** | **65 MB** |
| 100,000 | SheetJS `xlsx` 0.20.3 | 1.7 s | 395 MB | 1.6 s | 373 MB |
| 100,000 | `exceljs` 4.4.0, streaming writer | 1.6 s | 126 MB | 1.4 s | 130 MB |
| 1,000,000 | **@faber-eng/xlsx-tools 0.23.0** | **7.7 s** | **134 MB** | **7.4 s** | **66 MB** |
| 1,000,000 | SheetJS `xlsx` 0.20.3 | 20.9 s | 1,941 MB | 16.1 s | 3,602 MB |
| 1,000,000 | `exceljs` 4.4.0, streaming writer | 7.9 s | 426 MB | 8.1 s | 507 MB |

**With styles.** Each library writes a border, a fill and an alignment on each cell. This library gets `backgroundColor: '#FFFFFF'` on each cell (`ours-styled`).

| Rows | Library | Node.js 26 time | Node.js 26 memory (peak) | Bun 1.4 time | Bun 1.4 memory (peak) |
|---|---|---|---|---|---|
| 100,000 | **@faber-eng/xlsx-tools 0.23.0** | **1.2 s** | **127 MB** | **1.2 s** | **63 MB** |
| 100,000 | `xlsx-js-style` 1.2.0 (SheetJS with styles) | 3.2 s | 374 MB | 2.1 s | 440 MB |
| 100,000 | `exceljs` 4.4.0, streaming writer | 1.7 s | 131 MB | 1.5 s | 135 MB |
| 1,000,000 | **@faber-eng/xlsx-tools 0.23.0** | **9.0 s** | **130 MB** | **10.3 s** | **65 MB** |
| 1,000,000 | `xlsx-js-style` 1.2.0 (SheetJS with styles) | 30.1 s | 2,183 MB | 21.1 s | 3,734 MB |
| 1,000,000 | `exceljs` 4.4.0, streaming writer | 10.7 s | 447 MB | 10.0 s | 569 MB |

The files of this library are 33 MB for 1,000,000 rows. The SheetJS files are 78 MB.

With `--max-old-space-size=64` on Node.js, this library writes 1,000,000 rows in 9.6 s with a peak of 98 MB (one run). SheetJS and `xlsx-js-style` stop with an "out of memory" error. `exceljs` completes with a peak of 400 MB without styles and 429 MB with styles.

Bun runs this library without changes.

Read these results with care:

- Without styles, `exceljs` is almost as fast as this library. The difference is in the memory.
- `exceljs` can do more than this library, for example formulas, images and data validation.
- The data is simple. Your results can be different.

To run the comparison:

```sh
npm run build
cd bench/compare
npm install
node all.js
bun all.js
```

## API

### `createXlsxWriter(output, options?)`

Makes a writer for one `.xlsx` file. Use it for large tables. The file can have more than one sheet.

`output` is one of these:

- A file path, for example `'report.xlsx'`.
- A Node.js `Writable` stream, for example an HTTP response or an S3 upload stream.

The writer opens the output at once. Always call `end()` or `abort()`.

| Option | Default | What it does |
|---|---|---|
| `sheetName` | `"Sheet1"` | The name of the first sheet. Use 1 to 31 characters, without `[ ] : * ? / \`. |
| `columnWidths` | none | The width of each column of the first sheet, in characters, from column A. For example `[8, 40]`. Each width is more than 0 and not more than 255. With this option, the writer does not calculate the widths and does not hold back rows. Columns after the last width get the Excel default width. |
| `columns`, `freezeRows`, `autoFilter`, `maxRowHeight` | none | See [Sheet layout](#sheet-layout). |
| `widthSampleRows` | `1000` | The number of rows that set the column widths, when you do not set `columnWidths`. The writer also stops holding rows at 131,072 cells or at 1,048,576 characters of text. |
| `expectedRows` | none | The number of data rows that you expect in the first sheet. If the rows do not fit in one sheet, the writer stops before it writes data. |
| `maxRows` | `1048576` | The maximum number of rows in each sheet. Use a small number to test the limit. |
| `logger` | none | A function that receives progress messages. The library does not write to the console. |
| `detectNumbers`, `dateTimeZone` | `false`, `"local"` | See [Numbers and dates](#numbers-and-dates). |

| Method | What it does |
|---|---|
| `writeHeader(html)` | Writes the header rows of the open sheet. Call it one time for each sheet, before the data rows. |
| `writeChunk(html)` | Writes data rows. The HTML contains `<tr>` elements. |
| `writeRows(rows)` | Writes data rows as objects: `{ cells: [{ value, type, colspan, rowspan, style }] }`. Use it only if you do not have HTML. |
| `addSheet(name, options?)` | Completes the open sheet and starts a new sheet. See [More than one sheet](#more-than-one-sheet). |
| `end()` | Completes the file. Returns `{ rows, sheets }`. `rows` is the number of rows in all sheets. `sheets` gives the name and the number of rows of each sheet, in tab order. |
| `abort(error?)` | Stops the export. Removes the partial file, or destroys the stream with `error`. The reader of the stream gets the error, not a complete file. |

**Note about streams:** `end()` waits until the reader takes all the data. If the reader stops, for example after an upload fails, `end()` does not resolve. Listen for the upload error and call `abort(error)`.
| `rowCount` | The number of rows in the open sheet, with the header. |
| `remainingRows` | The number of rows that the open sheet can still hold. |

Each write method returns a promise. Always use `await`.

### More than one sheet

`addSheet(name, options?)` completes the open sheet and starts a new sheet.

```ts
const writer = createXlsxWriter('report.xlsx', { sheetName: 'Orders' })
await writer.writeHeader(ordersHeader)
for await (const page of db.orderPages()) {
    await writer.writeChunk(ordersHtml(page))
}

await writer.addSheet('Summary', { position: 0 })
await writer.writeHeader(summaryHeader)
await writer.writeChunk(summaryHtml)

await writer.end()
```

| Option | Default | What it does |
|---|---|---|
| `position` | after the last tab | The tab position, from 0. `0` puts the tab first. |
| `columnWidths`, `columns`, `freezeRows`, `autoFilter`, `maxRowHeight` | none | The layout of this sheet. See [Sheet layout](#sheet-layout). |
| `expectedRows` | none | The number of data rows that you expect in this sheet. If the rows do not fit, the export stops. |

Rules:

- Each sheet has its own header, column widths, merged cells and row limit. All sheets use the same styles.
- Write each sheet completely before you start the next sheet. You cannot go back to an earlier sheet.
- Each sheet name must be different. Upper case and lower case letters count as the same. A name cannot hold a control character, a lone surrogate, U+FFFE or U+FFFF.
- If you call `addSheet` before the first row, it names the first sheet.
- A `rowspan` that is open at `addSheet` stops at the last row of its sheet.
- An error in `addSheet`, for example a name that is already used, stops the export and removes the partial file.

To export more than 1,048,576 rows into one file, start a new sheet before the limit. Use `remainingRows`. See [06-multiple-sheets](https://github.com/faber-eng/xlsx-tools/tree/main/examples/06-multiple-sheets).

### Sheet layout

Use these options in `createXlsxWriter` for the first sheet, and in `addSheet` for a new sheet. If you call `addSheet` before the first row, the first sheet keeps the options of `createXlsxWriter` that `addSheet` does not set.

```ts
const writer = createXlsxWriter(output, {
    freezeRows: 1,
    autoFilter: true,
    maxRowHeight: 120,
    columns: [
        { width: 30, verticalAlign: 'top' },
        { width: 40, wrap: false }
    ]
})
```

| Option | Default | What it does |
|---|---|---|
| `columns` | none | Settings for each column, from column A. `width` is the width in characters, from more than 0 to 255. `wrap: false` keeps the text on one line, and the text does not make the row higher. `verticalAlign` is `top`, `center` or `bottom`. Use `undefined` for a column without settings. |
| `columnWidths` | none | The width of each column, from column A. A `width` in `columns` replaces the same entry. |
| `freezeRows` | `0` | The number of top rows that stay on the screen when you scroll. Use the number of header rows. |
| `autoFilter` | `false` | Adds filter buttons to the last header row. The filter covers all columns and all rows of the sheet. |
| `maxRowHeight` | `409.5` | The maximum row height in points, from 15 to 409.5. |

Row height:

- Without `columns` and `columnWidths`, the row height does not depend on the column width. The writer counts 30 characters for each line.
- With `columns` or `columnWidths`, the writer uses the width of each column. A text of 100 characters in a column with a width of 20 gets 5 lines. Each line break in the text starts a new line. A column without a width uses the Excel default width of 8.43.
- A cell with `wrap: false`, or with the CSS `white-space: nowrap`, has one line.
- The CSS of a cell has priority over the settings of its column.

### `html` and `escapeHtml(value)`

`html` is a template function. Put it before a template string: `` html`<td>${value}</td>` ``.

- It escapes each `${value}`.
- An `html` result in a `${value}` goes in without escaping. An array of `html` results also goes in without escaping.
- Each method that accepts HTML also accepts an `html` result.

`escapeHtml(value)` escapes one value. `null`, `undefined` and `false` give an empty string.

### Functions for small tables

These functions read the full HTML string into memory. Use them for small tables.

| Function | Returns |
|---|---|
| `convert(html, outputPath?, options?)` | The path. If you do not give a path, it returns a `Buffer`. |
| `convertToFile(html, outputPath, options?)` | The path. |
| `convertToBuffer(html, options?)` | A `Buffer`. |
| `convertStream(html, outputPath?, options?)` | The same as `convert`. It also calls your progress functions. |

All `<table>` elements in the HTML go into one sheet.

### `createStreamProcessor(outputPath?, options?)`

This is the API for batches from version 0.4. It continues to work.

```ts
const processor = createStreamProcessor('report.xlsx', { onChunk: (chunk, rows) => {} })
processor.writeHeader(headerHtml)
processor.writeChunk(rowsHtml)
await processor.finalize()
```

- The write methods do not return promises.
- With a file path, the processor writes each batch to the file at once. Memory use stays low.
- Without a file path, `finalize()` returns a `Buffer` with the full file in memory.
- If your data source fails, call `await processor.abort(error)`. It closes the file and removes it.
- For new code, use `createXlsxWriter`.

Options: `chunkSize`, `onChunk(chunkNumber, rows)`, `onComplete(totalRows, outputPath)`, `onError(error)`, `logger(message)`, `detectNumbers`, `dateTimeZone`.

The `options` of `convert`, `convertToFile` and `convertToBuffer` are `detectNumbers` and `dateTimeZone`.

### Other ways to import

```ts
import XlsxTools from '@faber-eng/xlsx-tools'
await XlsxTools.convert(html, 'report.xlsx')
```

## Read files

The reader streams an `.xlsx` file, an `.xls` file, an HTML table file, a SpreadsheetML 2003 file or a tab-separated text file. It gives one row at a time. Memory does not grow with the number of rows.

```ts
import { readRows, readObjects, openWorkbook } from '@faber-eng/xlsx-tools'

for await (const row of readRows('in.xlsx', { sheet: 'Orders' })) {
    row.number   // the Excel row number, from 1
    row.values   // string | number | boolean | Date | null. Index 0 is column A.
}

for await (const order of readObjects('in.xlsx')) {
    console.log(order.Name, order.Amount)   // the keys come from the header row
}

const workbook = await openWorkbook(buffer)
try {
    console.log(workbook.sheets)            // [{ name, index, state }]
    for await (const row of workbook.rows('Orders')) { /* ... */ }
} finally {
    await workbook.close()
}
```

The signatures:

```ts
readRows(source: XlsxSource, options?: ReadRowsOptions): AsyncGenerator<ReadRow>
readObjects(source: XlsxSource, options?: ReadObjectsOptions): AsyncGenerator<ReadObject>
openWorkbook(source: XlsxSource, options?: OpenWorkbookOptions): Promise<XlsxWorkbook>
```

`source` is a file path, a `Buffer`, a `Uint8Array` or a Node.js `Readable`. For a `Readable`, the reader copies the stream to a temporary file in `os.tmpdir()` and reads that file. It removes the file when the loop ends, when you `break`, and when an error occurs. The temporary file uses disk, not memory. It has no size limit, for `.xlsx` and for `.xls`, unless you set `maxSourceBytes`. On a server, set `maxSourceBytes`, `maxUncompressedBytes`, `maxTextChars` and `maxCells` together for files from users, for example `{ maxSourceBytes: 50_000_000, maxUncompressedBytes: 500_000_000, maxTextChars: 200_000_000, maxCells: 200_000_000 }`. Choose values for your largest valid file. An `.xls` file needs this copy, because its tables can be at the end of the file. Use a file path or a `Buffer` when you can.

The reader finds the format from the first bytes of the file, not from its name. A file with the wrong extension works. `workbook.format` is `'xlsx'`, `'xls'`, `'html'`, `'spreadsheetml'` or `'tsv'`. `'xls'` means Excel 97-2003 (BIFF8). See [Read an .xls file](#read-an-xls-file) and [Read HTML tables, SpreadsheetML and tab-separated text](#read-html-tables-spreadsheetml-and-tab-separated-text).

A `break`, a `return` or an error closes the file and all streams. Use `for await`. Do not put all rows into one array, because then memory grows with the file.

### Options

| Option | Default | Meaning |
|---|---|---|
| `sheet` | the first sheet | The sheet name or the sheet index from 0. An unknown sheet causes an error that lists the names. |
| `dates` | `true` | A number with a date format becomes a `Date`. With `false`, you get the serial number. |
| `dateTimeZone` | `'local'` | `'local'` or `'utc'`. The same meaning as in the writer, so write and read give the same `Date`. |
| `blankRows` | `false` | With `true`, rows that are not in the file come as empty rows, so `row.number` has no gaps. |
| `types` | `true` | HTML tables and tab-separated text have no cell types. With `true`, the reader gives numbers, `TRUE` and `FALSE`, and ISO dates, and it uses the Excel hints. With `false`, each cell is text. Other formats ignore it. See [the typing rules](#typing-of-html-and-tab-separated-cells). |
| `maxSharedStringBytes` | 268,435,456 | The limit for the shared string table. See below. |
| `maxSourceBytes` | no limit | The limit for the size of the source in bytes. A `Readable` goes to a temporary file, and the copy stops at the limit with an `XlsxReadError` with the code `LIMIT`. The reader removes the temporary file. A file path and a `Buffer` above the limit also cause `LIMIT`. Set it on a server that reads files from users. |
| `maxTextChars` | no limit | The limit for the total text that the workbook gives out, in UTF-16 code units (the `length` of the strings). The reader adds the length of each text cell, from a shared string or from inline text, each time a row gives it out. It counts across all `rows()` calls of one open workbook. A shared string that many cells use counts for each cell. Past the limit, the reader throws `XlsxReadError` with the code `LIMIT` and a message that names `maxTextChars`. It stops a small file that repeats one long string in many cells. Set it on a server that reads files from users. |
| `maxCells` | no limit | The limit for the cell slots that the workbook gives out. A row has one slot for each column up to its last cell, with the empty cells before it. A cell in column XFD is 16,384 slots. The reader adds the slots of each row each time a row gives it out. It counts across all `rows()` calls of one open workbook, for all formats. Past the limit, the reader throws `XlsxReadError` with the code `LIMIT` and a message that names `maxCells`. It stops a small file that makes many slots. One example is an HTML table with a `rowspan` of 65,534 on 16,384 columns, and then many short rows. Set it on a server that reads files from users. |
| `maxUncompressedBytes` | no limit | The limit for the bytes that the reader inflates from all zip entries together. The reader counts the real bytes, not the sizes in the zip headers. It also refuses at once an entry with a header size above the remaining limit. Set it for files from users, as a guard against zip bombs. For an `.xls` file, it limits the bytes that the reader takes from the file streams. It counts all passes and all sheets of one open workbook. For an HTML, SpreadsheetML or tab-separated file, it limits the bytes that the reader reads from the file. It counts all passes: the pre-pass, the conversion of UTF-16 text and each `rows()` call. `openWorkbook(source, { maxUncompressedBytes })` also takes it. |
| `formulas` | `false` | With `true`, a formula cell is a `FormulaValue` with the formula text and the saved result. See [Read formulas](#read-formulas). |
| `headerRow` | the first row with a value | `readObjects` only. The row number of the header. |

### Values

| In the file | You get |
|---|---|
| Text (shared, inline or formula text) | `string` |
| Number | `number` |
| Number with a date or time format | `Date` (or the number, with `dates: false`) |
| `TRUE` or `FALSE` | `boolean` |
| Error such as `#DIV/0!` | the error text as a `string` |
| Formula | the result that the file saved. With `formulas: true`, a [`FormulaValue`](#read-formulas) with the formula text and the result. |
| Empty cell | `null` |

An `.xls` file gives the same values as the same workbook saved as `.xlsx`. A row has no empty cells at its end. A time without a date gives a `Date` on 1899-12-30. The 1904 date system works. The reader decodes `_x000D_` escapes and the 5 XML names and numeric references. It does not accept a DTD or custom entities.

`readObjects` uses the header row for the keys. An empty header gives the column letter, for example `C`. A duplicate header gives `name_2`, `name_3`. Cells after the last header are not in the object. The reader skips rows before the header and rows with no value.

### Read formulas

By default, a formula cell gives its saved result. With `formulas: true`, `readRows`, `readObjects` and `workbook.rows()` give a `FormulaValue` for each formula cell. Other cells do not change.

```ts
import { readRows, FormulaValue } from '@faber-eng/xlsx-tools'

for await (const row of readRows('in.xlsx', { formulas: true })) {
    for (let column = 0; column < row.values.length; column++) {
        const value = row.values[column]
        if (value instanceof FormulaValue) {
            console.log(row.number, column, value.formula, value.result)
        }
    }
}
```

A `FormulaValue` has these fields:

| Field | Meaning |
|---|---|
| `formula` | The formula text in A1 notation, with no leading `=`, for example `SUM(B2:B9)`. The text is in en-US form: function names in English and `,` between arguments. |
| `result` | The saved result, typed as without the option: `string`, `number`, `boolean`, `Date`, an error text, or `null` when the file has no saved result. |
| `array` | Only for an array formula: the range, for example `C2:C4`. The formula is in one cell of the range. The other cells of the range give plain values. |

The type of the rows follows the option. With `formulas: true`, a cell has the type `CellValue | FormulaValue`. With no option, or with `false`, the type is `CellValue` and does not change. A variable of the type `boolean` gives the wider type.

These formats give formulas:

| Format | Formula text |
|---|---|
| `.xlsx` | Plain, shared and array formulas. The reader makes the text of each shared dependant. A cell of a data table gives its result only. |
| SpreadsheetML 2003 | `ss:Formula` in R1C1 notation. The reader converts it to A1 for the real row and column of the cell. `ss:ArrayRange` gives `array`. |
| `.xls`, HTML, tab-separated text | These formats accept the option and give plain values, as before. |

Rules:

- A shared formula is one master cell and many cells that use its text. The reader moves each relative reference to the row and column of the cell. A reference with `$` does not move. Text in quotes and the name in `INDIRECT("A1")` are text, so they do not move. This is the same as Excel.
- The reader keeps the master of each shared formula until its last row, so memory stays flat. It keeps 65,536 masters and 32 MiB of formula data at most.
- A formula has 8,192 characters at most in `.xlsx` and 32,768 characters in SpreadsheetML (R1C1 text). This also applies to the text of a shared dependant after the shift. The A1 text that the reader makes from R1C1 text has the same limit. The writer cannot write a longer formula, and Excel cannot open one. The formula text counts against `maxTextChars` and against the text limit of one row.
- The reader gives the rows to you in blocks. A block ends at 1,048,576 cells or at 4,194,304 characters of text, whichever comes first. Thus shared formulas that expand to long text cannot fill the memory. A row is never split. One row can hold 33,554,432 characters of text at most.
- An array range must be a cell or a range such as `C2:C4`, with the formula in its top left cell. It must have 1,048,576 cells at most. A range cannot overlap another array range. A formula cannot be inside the range of another array formula. A file that breaks one of these rules causes `BAD_VALUE`, because Excel changes such a file when it opens it.
- A shared formula without a master before it, a bad `ref`, and a bad array range cause `BAD_VALUE`. Past a limit, the reader throws `LIMIT`. The error is an `XlsxReadError`. See [Errors](#errors).
- `readObjects` uses the result of a formula cell in the header row as the key.
- The speed does not change without the option. With the option, 1,000,000 rows of 5 formula cells read in about 8 seconds with 81 MB of memory. With shared formulas it takes about 7.4 seconds with 112 MB.

#### Write the formulas again

`writeRows` and `writeObjects` accept a `FormulaValue` as the value of a cell. The writer writes a live formula with its saved result. A read, then a write of the same values keeps the formulas.

```ts
import { createXlsxWriter, readRows } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter('copy.xlsx')
const batch = []
for await (const row of readRows('in.xlsx', { formulas: true })) {
    const cells = []
    for (let column = 0; column < row.values.length; column++) {
        cells.push({ value: row.values[column] })
    }
    batch.push({ cells })
    if (batch.length === 1000) {
        await writer.writeRows(batch)
        batch.length = 0
    }
}
if (batch.length > 0) await writer.writeRows(batch)
await writer.end()
```

- The writer writes each shared formula as a plain formula in each cell.
- An array formula needs `array`. The writer writes `t="array"` and the range on the cell. The range is a cell or a range such as `C2:C4`. It must be in the sheet and have 1,048,576 cells at most. The formula must be in the top left cell of the range. Write the other cells of the range yourself, with plain values only. The writer refuses a range that overlaps an open array range, and a formula inside an open array range. It keeps one number for each column (64 KiB at most) to check this. A bad range throws an `Error`.
- A cell cannot have a `FormulaValue` and a `formula`. Use one of them.
- A formula that you write has 8,192 characters at most.

#### Formulas from a file you do not trust

A formula that you read from a file and write again is a live formula. Excel runs it when a user opens the new file. A formula such as `WEBSERVICE("https://example.com/?"&A1)` or `HYPERLINK(...)` can send data to a server or open a link. The reader never runs a formula, but the new file can.

Before you write formulas from a file you do not trust, check each one. Read the file with `formulas: true` and look at `value.formula`. Remove the cell when the text has a function that you do not allow. Examples are `WEBSERVICE`, `HYPERLINK`, `CALL`, `REGISTER`, `EXEC` or `DDE`, or an external reference such as `[1]Sheet1!A1` or `'C:\\`. Write `value.result` as a plain value instead of the `FormulaValue` to keep the result and drop the formula. The conversions (`xlsxToCsv`, `xlsxToJson`, `xlsToXlsx`) never read formulas, so they are safe for this.

#### Conversions keep the results

`xlsxToCsv`, `xlsxToJson` and `xlsToXlsx` never read formulas. They write the saved results, as before. The command line tool has no option for formulas.

### Read an .xls file

The reader opens Excel 97-2003 files (BIFF8). These rules apply:

- **Format.** An `.xls` sheet has 65,536 rows and 256 columns at most. A cell in column 257 or higher causes `BAD_XLS`.
- **Not supported.** Excel 5.0 and 95 files (BIFF5), and Excel 2.x to 4.x files, cause `UNSUPPORTED`. Open the file in Excel and save it as `.xlsx`.
- **Passwords.** An `.xls` file with a password, and an `.xlsx` file with a password, cause `ENCRYPTED`. The reader does not decrypt files.
- **HTML, XML and text with an `.xls` name.** Some programs save an HTML table, a SpreadsheetML 2003 file or tab-separated text with an `.xls` name. The reader opens them. See [Read HTML tables, SpreadsheetML and tab-separated text](#read-html-tables-spreadsheetml-and-tab-separated-text).
- **Sheets.** `sheets` lists worksheets, chart sheets and macro sheets in tab order, as for the same workbook in `.xlsx`. `rows()` of a chart sheet or a macro sheet causes `UNSUPPORTED`. A VBA module is not a sheet and is not listed.
- **Row order.** Excel writes the cells of a row together. Other programs can write them in another order. The reader sorts a window of 1,024 rows at most. A cell for a row that the reader already gave causes `UNSUPPORTED`. Open the file in Excel and save it again. Then the reader can read it.
- **Not read.** Formula text, styles, merged cells, rich text runs, phonetic text, charts and macros.

### Read HTML tables, SpreadsheetML and tab-separated text

Many bank and ERP programs, and SAP, save a report with the name `.xls`. The file is not an Excel file. It is an HTML table, an XML file or tab-separated text. The reader finds the real format from the first bytes and reads it with the same functions and the same flat memory. `workbook.format` tells you what it found.

| Format | `workbook.format` | Sheets |
|---|---|---|
| HTML with a `<table>` | `'html'` | One sheet for each `<table>`, named `Table1`, `Table2`, and so on, in the order of the start tags. The state is `'visible'`. |
| SpreadsheetML 2003 (Excel "XML Spreadsheet 2003") | `'spreadsheetml'` | One sheet for each `Worksheet`, with its name and state. |
| Tab-separated text (Excel "Unicode Text" and "Text (Tab delimited)", SAP) | `'tsv'` | One sheet, `Sheet1`. |

**How the reader finds the format.** `PK` is `.xlsx`. The compound file signature is `.xls`. Then the reader looks at the first 4,096 bytes. A first element `Workbook` is SpreadsheetML. A first element such as `html`, `table`, `body`, `div` or `meta` is HTML. Text with `<table` or `<html` in the first 4,096 bytes is HTML. Text with a tab in its first line is tab-separated text. Text with a comma or a semicolon in its first line causes `UNSUPPORTED` with the hint to use `csvToXlsx`. Another XML file causes `UNSUPPORTED`.

**Encodings.** The reader reads UTF-8, UTF-16 (little-endian and big-endian, with or without a byte order mark) and windows-1252. A byte order mark wins over every declaration. Without one, the reader uses the `<meta charset>` of HTML or the `encoding` of the XML declaration. The labels `iso-8859-1`, `latin1` and `us-ascii` mean windows-1252, as in browsers. Another encoding, for example `shift_jis`, and UTF-32 cause `UNSUPPORTED` with the name of the encoding. Without a declaration, XML is UTF-8, and HTML is UTF-8 when the first 65,536 bytes are valid UTF-8, else windows-1252. An invalid UTF-8 byte becomes U+FFFD. A NUL in HTML or tab-separated text becomes U+FFFD. A NUL in SpreadsheetML causes `BAD_XML`.

**HTML rules.**

- The reader is not a browser. It reads `<table>`, `<tr>`, `<td>`, `<th>`, `<thead>`, `<tbody>`, `<tfoot>` and `<caption>`. An unclosed `<td>` or `<tr>` ends at the next one. A `<td>` outside a row makes a row. A table in a table, with no cell between, is a sibling, as in a browser. A table in a cell is its own sheet. The text of the outer cell does not contain the text of the inner table. At most 16 tables are open at one time.
- Text in `<script>`, `<style>`, `<textarea>`, `<title>` and in comments never makes a table or a cell. If the file ends inside a comment, a declaration, a `<script>` or `<style>` element, a `<plaintext>` element or a quoted attribute value, the reader fails with `BAD_XML`. It does not drop the rest of the file in silence. An unclosed `<td>`, `<tr>` or `<table>` at the end of the file is not an error.
- Excel adds a hidden last row to a "Web Page" save, under `<![if supportMisalignedColumns]>`. It is a `<tr>` with `height=0` and `style='display:none'`, and all its cells are empty. The reader does not give this row out. Other hidden rows stay.
- A cell with `colspan` has its value in the first column. The other columns are `null`. A cell with `rowspan` covers the same column in the next rows. `colspan` stops at 1,000 and `rowspan` stops at 65,534. A span past column 16,384 stops at the last column.
- White space and `&nbsp;` in a cell become one space, and the reader removes spaces at the start and the end. `<br>` is a line feed in the same cell. A `<p>`, `<div>` or `<li>` start tag in a cell also starts a new line. A cell with no text is `null`.
- References: the 5 XML names, the 96 Latin-1 names of HTML 4 (`&nbsp;`, `&eacute;`) and 42 more (`&euro;`, `&hellip;`), `&#65;` and `&#x41;`. An unknown name, such as `&lol9;`, stays as text. The reader expands each reference one time. There are no user entities.
- The reader never loads a file. A link, an image, a style sheet, a script and a frame stay unused. The reader uses a `<style>` element for `mso-number-format`. It does not use an external style sheet. The page of an Excel "Web Page" save has frames, and the data is in a file in the folder next to it. The reader fails with `UNSUPPORTED` and names `sheet001.htm`. Open that file. Its cells hold the text that Excel shows, for example `15/03/2021`.

#### Typing of HTML and tab-separated cells

These formats have no cell types, so the reader gives types with these rules, in this order. The first rule that matches wins. With `types: false`, each cell with text is a `string`.

1. `x:str` gives the text (the attribute value, or the cell text when the value is empty). `x:err` gives the error text.
2. `x:bool` gives `true` for `TRUE`, `true` and `1`, and `false` for `FALSE`, `false` and `0`.
3. `x:num` gives a number. A date format (`mso-number-format`) and `dates: true` give a `Date`.
4. The format `@` in `mso-number-format` gives the text. The inline `style` wins over the class, and the class wins over the `td` and `th` rule. The property `vnd.ms-excel.numberformat` works too.
5. `TRUE` and `FALSE` (exactly) give a `boolean`.
6. Plain numbers (`12`, `-0.5`, `1,234.56`) with 11 digits at most give a `number`. These stay text: `007`, `00.5`, `0012345678901234`, a number with 12 or more digits, `1.234,56`, `(1,234.56)`, `Rp 1.000`, `12%` and `1.2346E+12`.
7. `yyyy-mm-dd` and `yyyy-mm-dd hh:mm[:ss[.fff]]` give a `Date` (see `dateTimeZone`). `dd/mm/yyyy` stays text, because it is not clear.
8. Else the text.

**SpreadsheetML rules.** The reader gives the same rows as the same workbook saved as `.xlsx`. The types come from the file: `Number`, `String`, `Boolean`, `DateTime` and `Error`. A `DateTime` is a `Date`, or the serial number with `dates: false`. A `Number` with a date format in its style is a `Date`. The reader follows `ss:Parent` for 16 steps at most. `ss:Index` and `ss:Span` make gaps (`blankRows: true` shows them). `ss:MergeAcross` moves the next cell. A `Cell` with a formula gives its saved value. `Comment` and `PhoneticText` are not read. A DOCTYPE or an entity declaration causes `BAD_XML`.

**Tab-separated text.** The reader uses the rules of CSV with the tab as delimiter and no empty-line skip. A line feed in a quoted field stays in the field. Each line is a row, also an empty one.

**Safety.** The reader never opens any other file and never opens a network connection. It has no DTD and no entity table. A billion laughs file and an XXE file with `file://` or `http://` end with `BAD_XML`. 100,000 nested `<div>` tags, a 50 MB `data:` URI and 1,000,000 tiny cells read with flat memory. The tests and the limits are in [Memory of the reader for text formats](#memory-of-the-reader-for-html-spreadsheetml-and-tab-separated-text). A fuzz test (`test/text-fuzz.test.ts`) mutates the fixtures with a fixed seed. Set `TEXT_FUZZ_ITERATIONS` for a longer run.

### Memory of the reader for HTML, SpreadsheetML and tab-separated text

These readers keep a few small tables and one block of text. Each has a size and a hard limit. A file with a bad value never makes the memory grow past a limit. It ends with an `XlsxReadError`.

| What | Size | Limit |
|---|---|---|
| Head for the format, the encoding and the byte order mark | 64 KiB, at open | fixed (4,096 bytes for the format, 65,536 bytes for UTF-8 detection) |
| Sheet ranges (the start and the end of each table or worksheet) | 16 bytes for each sheet | 4,096 sheets (64 KiB) |
| Sheet names (SpreadsheetML) | the names | 4,096 sheets of 1,024 characters |
| Date styles (SpreadsheetML) | one short text for each style that shows dates | 65,536 styles, with an id of 64 characters at most |
| CSS classes (HTML) | one entry for each class that has a number format | 4,096 classes, 1,048,576 characters of `<style>` text for the file |
| Covered columns of a `rowspan` | 64 KiB, made when the first `rowspan` above 1 comes | fixed |
| One block of input and the tag that is not complete at its end | 64 KiB, and a tag of up to 1 MiB | 1,048,576 characters for a tag with attributes (`<td>`, `<th>`, `<meta>`), 256 characters for a name |
| Text that waits for a reference or a UTF-8 character at the end of a block | 32 characters at most | fixed |
| Text of one cell | the text | 1,048,576 characters |
| One row | the cells of the row | 16,384 cells and 33,554,432 characters of text |
| Row queue | the rows that one block makes, and a pause when the rows hold 1,048,576 cell slots (8 MiB) | 1,048,576 slots |
| Open tables | 16 small flags | 16 levels |
| XML nesting | one counter | 256 levels |
| Attributes of one tag | the attributes | 1,024 (XML) and 256 (HTML) |
| UTF-16 text | a temporary UTF-8 file on disk | the disk, and `maxSourceBytes` |
| Bytes read | one counter | no limit, or `maxUncompressedBytes` |
| Text that the workbook gives out | one counter | no limit, or `maxTextChars` |
| Cell slots that the workbook gives out | one counter | no limit, or `maxCells` |

The pre-pass reads the file one time at open. It finds the sheets and, for SpreadsheetML, the styles. For SpreadsheetML it skips the content of each `Table` with a fast search, so the pass is cheap. `rows()` reads only the bytes of one sheet. Reading all sheets of a SpreadsheetML file reads each byte two times. An HTML file can have nested tables. The nesting has 16 levels at most. So reading all tables reads each byte 17 times at most. A UTF-16 file needs one more pass to make the temporary UTF-8 file.

A row with a value in the last column has 16,384 slots. The time to give out a row follows the number of slots, not the size of the input. The queue pause keeps the memory flat, and a caller that needs a hard cap counts the cells in its loop.

The memory tests read 262,144 rows of HTML and of SpreadsheetML with a 48 MB heap limit, with a fast and with a slow loop. The heap after a garbage collection does not grow from the first sample to the last. Other tests use a 32 MB heap limit. They read 100,000 rows with 10 cells each (1,000,000 tiny cells). They read a 50 MB `data:` URI. They read an unclosed comment, `<script>` and `<style>` of 40 MB. They read 100,000 nested `<div>` tags.

### Speed for HTML, SpreadsheetML and tab-separated text

`bench/compare/read-text.js` makes a file with 1,048,576 rows of 10 cells (text, numbers, a date and a boolean) as SpreadsheetML and as HTML. Then it reads the file with each runner. Each number is the median of 3 runs on Windows 10 with Node.js 26. Run it with `node bench/compare/read-text.js all`. It needs `dist/` and `bench/compare/node_modules`.

1,048,576 rows of 10 cells:

| Format | Runner | Seconds | Peak RSS |
|---|---|---|---|
| SpreadsheetML (596.6 MB file) | `readRows` (this library) | 13.87 s | 101 MB |
| SpreadsheetML (596.6 MB file) | SheetJS `readFile` and SheetJS with `dense: true` | failed | `Cannot create a string longer than 0x1fffffe8 characters` |
| HTML (217.2 MB file) | `readRows` (this library) | 12.61 s | 73 MB |
| HTML (217.2 MB file) | SheetJS `readFile` | failed | `Too many properties to enumerate` |
| HTML (217.2 MB file) | SheetJS with `dense: true` | 29.79 s | 2,283 MB |

262,144 rows of 10 cells, where SheetJS can read the file:

| Format | Runner | Seconds | Peak RSS |
|---|---|---|---|
| SpreadsheetML (148.6 MB file) | `readRows` (this library) | 3.59 s | 73 MB |
| SpreadsheetML (148.6 MB file) | SheetJS `readFile` | 11.43 s | 913 MB |
| SpreadsheetML (148.6 MB file) | SheetJS with `dense: true` | 7.06 s | 753 MB |
| HTML (53.7 MB file) | `readRows` (this library) | 3.27 s | 73 MB |
| HTML (53.7 MB file) | SheetJS `readFile` | 11.30 s | 812 MB |
| HTML (53.7 MB file) | SheetJS with `dense: true` | 7.48 s | 648 MB |

SheetJS reads the whole file into one JavaScript string. V8 does not make a string of more than about 512 MB, so SheetJS cannot read a SpreadsheetML file of 596 MB at all. The peak RSS of `readRows` is the same for 262,144 and for 1,048,576 rows. The pre-pass at open costs 13% of a full read for SpreadsheetML and 26% for HTML (262,144 rows). `exceljs` does not read these formats.

### Errors

All errors are `XlsxReadError`. Its `code` is one of `NOT_ZIP`, `BAD_ZIP`, `BAD_XLS`, `ENCRYPTED`, `MISSING_PART`, `BAD_XML`, `BAD_VALUE`, `LIMIT`, `UNSUPPORTED`, `UNKNOWN_SHEET`, `CLOSED` and `IO`. `BAD_XLS` means a damaged compound file or a damaged BIFF record. A damaged `.xls` file never causes a hang or a crash. These cases cause `BAD_XLS` or `LIMIT`: a chain loop, a sector outside the file, and a size that the file cannot hold. A record that is too long or cut short also causes `BAD_XLS`. A file that is not a workbook causes `NOT_ZIP`. The message names the formats that the reader opens. `UNSUPPORTED` has these causes. The file is an XML file that is not SpreadsheetML. The file is an HTML page with no table. The file is the main page of an Excel web page with frames. The file has UTF-32 text, or an encoding that the reader does not know. The file has comma-separated text. The reader checks the CRC-32 of each part that it reads to the end. A damaged part causes `BAD_ZIP`. If your loop stops early, the reader does not check the rest of the part.

### Memory of the reader

The reader holds one block of 64 KiB of the sheet and the rows of that block. The reader takes the next block when your loop asks for the next row, so a slow loop does not make a queue. These parts stay in memory until the sheet or the file ends. Each has a size and a hard limit. Past a limit, the reader stops with an `XlsxReadError`.

| What | Size | Limit |
|---|---|---|
| Shared strings, until `close()` (for `readRows`: until the loop ends) | 2 bytes for each character and 6 bytes for each string, counted. About 53 bytes for each string of 60 characters, measured | `maxSharedStringBytes`, 256 MiB |
| Cell styles | 1 byte for each style | 1,000,000 styles, 65,536 number formats |
| Zip directory | about 114 bytes for each entry (20,000 entries use 2.3 MB) | 20,000 entries |
| Sheet list and relationships | small | 4,096 sheets, 8,192 relationships |
| One XML token (text, attribute) | kept only when incomplete at the end of a block | 1,048,576 characters |
| One row | the cells of the row | 16,384 cells and 33,554,432 characters of text (64 MiB) |
| Row queue | the rows of one block. The reader pauses the parser when the rows hold 1,048,576 cell slots (8 MiB). A row with a cell in the last column cannot fill the memory | 1,048,576 slots |
| One zip entry | none: inflated in blocks | stops when it inflates past its declared size |

### Memory of the reader for .xls files

An `.xls` file is a compound file. The reader does not load it. It keeps one file handle open and reads the sectors that it needs. These parts stay in memory. Each has a size and a hard limit.

| What | Size | Limit |
|---|---|---|
| Compound file header | 512 bytes | fixed |
| List of FAT sectors | 4 bytes for each FAT sector | 65,536 FAT sectors (256 KiB) |
| FAT | the whole FAT when it is 8 MiB or less (a file of 1 GiB or less with 512-byte sectors). Else one cached sector: 512 or 4,096 bytes | 8 MiB, or one sector |
| Sector list of the Workbook stream | 4 bytes for each sector of the stream | the file size divided by 128 (512-byte sectors) |
| Read buffer | 64 KiB, one for each stream that is open | fixed |
| Visited sectors of one chain | 1 bit for each sector of the file, only while the reader builds one chain | the file size |
| Directory table, only while the file opens | 26 bytes for each entry | 65,536 entries |
| One record | one copy of 8,228 bytes at most, for a record that crosses a block | 8,224 bytes for each record |
| Shared strings | the packed table of `.xlsx` | `maxSharedStringBytes`, 256 MiB |
| Cell styles | 1 byte for each XF record (2 bytes while the reader loads them) | 1,000,000 styles, 65,536 number formats |
| Sheet list | small | 4,096 sheets |
| Row presence | 8 KiB | fixed |
| Sort window | 1,024 rows at most, with 256 cells each | 1,024 rows and 33,554,432 characters of text |
| Nested substreams | one counter | 16 levels |
| Bytes taken from the streams | one counter | `maxUncompressedBytes` |
| Copy of a `Readable` | on disk | no limit, or `maxSourceBytes` |
| Text that the workbook gives out | one counter | no limit, or `maxTextChars` |
| Cell slots that the workbook gives out | one counter | no limit, or `maxCells` |

The reader walks each chain of the compound file one time: the directory, the Workbook stream, the MiniFAT and the mini stream. The work for a whole workbook is linear in the file size. This is true also for a damaged file with a chain that jumps between FAT sectors. A test file of 21.9 MB with such a chain opens in 50 ms.

The memory test reads 262,144 rows (4 sheets of 65,536 rows) with a 48 MB heap limit, with a fast and with a slow loop. With text in the cells, the heap after a garbage collection stays at 7.2 MB from the first sample to the last. With 65,536 shared strings it stays at 9.9 MB.

The packed shared string table is smaller than an array of strings. 1,000,000 different strings of about 60 characters use 50 MB, against 71 MB for an array of JS strings. Strings of 7 characters use 13 MB, against 33 MB. We measured both with `process.memoryUsage()` after a garbage collection. The limit counts 2 bytes for each character, so it is higher than the real use for text with Latin-1 characters only.

A file with many different strings needs memory for them. Set `maxSharedStringBytes` higher only when you have the memory. The tests read 200,000 rows with a 48 MB heap limit, with a fast and with a slow loop. In the slow loop, memory does not grow.

### Speed

`bench/compare/read.js` reads a file with 1,000,000 rows and 5 columns. Each number is the median of 3 runs on Windows 10 with Node.js 26. Run it with `node bench/compare/read.js all`.

Input from our writer (text in the cells, no shared strings):

| Runner | 100,000 rows | Peak RSS | 1,000,000 rows | Peak RSS |
|---|---|---|---|---|
| `readRows` (this library) | 0.86 s | 79 MB | 6.86 s | 92 MB |
| `exceljs` streaming reader | 3.17 s | 189 MB | 22.13 s | 189 MB |
| `exceljs` `readFile` | 3.70 s | 577 MB | 27.10 s | 3,109 MB |
| SheetJS `readFile` and `sheet_to_json` | 3.88 s | 343 MB | 36.59 s | 1,590 MB |

Input from `exceljs` with shared strings. Each row has 2 different strings, so the file has about 2,000,000 different strings:

| Runner | 100,000 rows | Peak RSS | 1,000,000 rows | Peak RSS |
|---|---|---|---|---|
| `readRows` (this library) | 0.84 s | 86 MB | 6.71 s | 186 MB |
| `exceljs` streaming reader | 3.70 s | 268 MB | 19.22 s | 1,019 MB |
| `exceljs` `readFile` | 4.32 s | 605 MB | 23.80 s | 2,774 MB |
| SheetJS `readFile` and `sheet_to_json` | 3.78 s | 361 MB | 28.54 s | 2,131 MB |

Without shared strings, the peak RSS of `readRows` goes from 79 MB to 92 MB for 10 times more rows. The small change is memory that Node.js frees late. The heap after a garbage collection does not grow: the memory test checks this. With shared strings, the table of different strings grows the peak RSS, as the table above shows. That growth stops at the limit `maxSharedStringBytes`.

### Speed for .xls files

`bench/compare/read-xls.js` makes the input with SheetJS (`bookType: 'biff8'`) and reads it with each runner. An `.xls` sheet has 65,536 rows, so the large case has 16 sheets (1,048,576 rows, 161.6 MB). Each number is the median of 3 runs on Windows 10 with Node.js 26. Run it with `node bench/compare/read-xls.js all`. It needs `dist/`.

Text in the cells (LABEL records):

| Runner | 1 sheet, 65,536 rows | Peak RSS | 16 sheets, 1,048,576 rows | Peak RSS |
|---|---|---|---|---|
| `openWorkbook` and `rows` (this library) | 0.22 s | 58 MB | 2.94 s | 100 MB |
| SheetJS `readFile` and `sheet_to_json` | 1.15 s | 352 MB | 16.64 s | 3,569 MB |
| SheetJS with `dense: true` | 0.83 s | 320 MB | 11.62 s | 3,442 MB |

Shared strings (one sheet): this library 0.26 s and 64 MB, SheetJS 2.55 s and 369 MB, SheetJS dense 2.21 s and 331 MB. SheetJS did not finish writing the input for 16 sheets with shared strings in a reasonable time, so there is no number for it. `exceljs` does not read `.xls` files.

## Convert files

Four functions convert between `.xlsx` and CSV or JSON, and a fifth converts an `.xls` file, or any other file that the reader opens, to `.xlsx`. They stream. Memory does not grow with the number of rows, each input buffer has a hard limit, and a slow destination slows the source.

```ts
import { xlsxToCsv, xlsxToJson, csvToXlsx, jsonToXlsx, xlsToXlsx } from '@faber-eng/xlsx-tools'

await xlsxToCsv('orders.xlsx', 'orders.csv', { sheet: 'Orders', bom: true })
await xlsxToJson('orders.xlsx', response, { format: 'ndjson' })
await csvToXlsx(request, 'orders.xlsx', { sheetOverflow: 'newSheet' })
await jsonToXlsx('orders.json', 'orders.xlsx')
await xlsToXlsx('old-orders.xls', 'orders.xlsx')
```

The signatures:

```ts
xlsxToCsv(source: XlsxSource, destination: string | Writable, options?: XlsxToCsvOptions): Promise<{ rows: number, sheet: string }>
xlsxToJson(source: XlsxSource, destination: string | Writable, options?: XlsxToJsonOptions): Promise<{ rows: number, sheet: string }>
csvToXlsx(source: XlsxSource, destination: string | Writable, options?: CsvToXlsxOptions): Promise<XlsxWriteResult>
jsonToXlsx(source: XlsxSource, destination: string | Writable, options?: JsonToXlsxOptions): Promise<XlsxWriteResult>
xlsToXlsx(source: XlsxSource, destination: string | Writable, options?: XlsToXlsxOptions): Promise<XlsxWriteResult>
```

`xlsxToCsv` and `xlsxToJson` also read `.xls` files, HTML tables, SpreadsheetML 2003 files and tab-separated text. The reader finds the format from the first bytes. They take the read option `types`.

`source` is a file path, a `Buffer`, a `Uint8Array` or a `Readable`. `destination` is a file path or a `Writable`. With a `Writable`, the functions wait for `drain` and then end the stream. On an error, they remove the partial file or destroy the stream with the error. The output opens at the first row. A missing or bad input does not replace an existing output file.

### From .xlsx to CSV

Options: all `readRows` options (`sheet`, `dates`, `dateTimeZone`, `blankRows`, `maxSharedStringBytes`, `maxUncompressedBytes`, `maxSourceBytes`, `maxTextChars`, `maxCells`) and these:

| Option | Default | Meaning |
|---|---|---|
| `delimiter` | `,` | One character. It cannot be `"`, CR or LF. |
| `eol` | `'\r\n'` | `'\r\n'` (RFC 4180) or `'\n'`. |
| `bom` | `false` | `true` writes the UTF-8 byte order mark, so that Excel opens the file as UTF-8. |
| `escapeFormulas` | `false` | `true` puts a `'` before a text that starts with `=`, `+`, `-`, `@`, a tab or a CR. |

- A field has quotes when it contains the delimiter, `"`, CR or LF, or has a space at the start or at the end. A `"` becomes `""`.
- A number is the text of `String(number)`. A boolean is `TRUE` or `FALSE`. An empty cell is empty. A date is `YYYY-MM-DD` when the time is 00:00:00.000, and `YYYY-MM-DD HH:MM:SS` when it is not. Milliseconds follow (`.mmm`) only when they are not zero. The time zone is `dateTimeZone` (`'local'` by default). With `dates: false`, a date cell gives its serial number.
- Each row has its own number of fields. The reader gives no trailing empty cells, so a row can have fewer fields than the header. A CSV file allows this. To pad the rows, a function must look ahead, and memory would grow.
- A row that is missing in the file is not written. With `blankRows: true` it is an empty line.
- **Use `escapeFormulas` when people open the CSV in a spreadsheet program and the text comes from users.** A program runs a text such as `=HYPERLINK(...)` as a formula (CSV injection). It changes the text, so it is off by default. Numbers are not changed, so `-5` stays `-5`.

### From .xlsx to JSON

Options: all `readRows` options, and:

| Option | Default | Meaning |
|---|---|---|
| `format` | `'json'` | `'json'` is one array of objects, written as `[\n{...},\n{...}\n]`. `'ndjson'` is one object on each line. |
| `rows` | `'objects'` | `'objects'` uses the header row for the keys. `'arrays'` writes the values of each row as an array. |
| `headerRow` | the first row with a value | The row number of the header row. |

The keys keep the order of the header. A key such as `"2024"` does not move to the front. A date is the same text as in the CSV output. `rows` in the result counts the objects, without the header row.

### From CSV to .xlsx

Options: all writer options (`sheetName`, `columnWidths`, `freezeRows`, `maxRows`, and so on, but not `detectNumbers`) and these:

| Option | Default | Meaning |
|---|---|---|
| `delimiter` | `'auto'` | One character, or `'auto'`. `'auto'` counts `,`, `;`, tab and `\|` outside quotes in the first line (64 KiB at most) and takes the most frequent. With no match, it uses a comma. |
| `encoding` | `'utf8'` | Also `'latin1'` and `'utf16le'`. The parser drops a byte order mark at the start. |
| `header` | `true` | The first record is the header row. It is bold and frozen (`freezeRows: 1`, unless you set `freezeRows`). |
| `types` | `true` | Numbers, dates and `TRUE` and `FALSE` get types. With `false`, all cells are text. |
| `sheetOverflow` | `'error'` | `'error'` throws `SheetRowLimitError` when a sheet is full. `'newSheet'` continues on `Sheet1 (2)`, `Sheet1 (3)` and so on, and repeats the header row. |
| `skipEmptyLines` | `true` | Lines without any character are not rows. `""` is not an empty line. |

- The parser follows RFC 4180: quoted fields, `""`, CR, LF and CRLF line ends, and line ends inside quotes. A character after a closing quote becomes text (`"ab"cd` is `abcd`).
- **Types.** With `types: true`, the writer rules for `detectNumbers` apply: a plain number such as `12`, `-0.5` or `9.99` becomes a number. These stay text, because Excel would change them: `007` (leading zeros), a number with more than 11 digits, `+5`, a number with spaces, `1e5` and `1,234`. A text of the form `YYYY-MM-DD` or `YYYY-MM-DD HH:MM[:SS[.mmm]]` becomes a date, in `dateTimeZone`, when it is a real date from 1900-03-01. Only `TRUE` and `FALSE` become booleans.
- A text that starts with `=` is always text, never a formula.

### From JSON to .xlsx

Options: all writer options (but not `detectNumbers`) and these:

| Option | Default | Meaning |
|---|---|---|
| `format` | `'auto'` | `'array'` (`[{...},{...}]`), `'ndjson'`, or `'auto'`: a first byte `[` means an array. |
| `objectColumns` | the keys of the first object | `writeObjects` columns: `key`, `header`, `type`, `format`, `style`, `list`. |
| `types` | `false` | JSON has its own types, so a string stays text. With `true`, a number in a string becomes a number (`007` stays text), and a column whose first value looks like a date gets the date type. |
| `maxRecordBytes` | 16,777,216 | The most bytes of one object. |
| `extraKeys` | `'error'` | `'error'` or `'ignore'`. What to do with a key that the first object does not have. It has an effect only when you do not set `objectColumns`. |
| `sheetOverflow` | `'error'` | The same as for CSV. |

- The input is UTF-8. A scanner finds each top-level object. `JSON.parse` reads only that object.
- The columns come from the first object, in the order of its text. A later object with a key that the first object does not have causes `ConvertError` with the code `UNKNOWN_KEY` and the object number. Thus no value is lost without a message. When the objects differ, set `objectColumns`, or set `extraKeys: 'ignore'` (CLI: `--extra-keys ignore`).
- A nested object or array becomes JSON text in its cell. A text that starts with `=` is always text.
- The header row is bold and frozen, as for CSV.

### From .xls to .xlsx

`xlsToXlsx` copies the values of one sheet to a new `.xlsx` file. Use it to upgrade old files, and to turn the HTML, XML and text files with an `.xls` name into real `.xlsx` files. It reads every format that `openWorkbook` reads. It takes the read options `sheet`, `dates`, `dateTimeZone`, `types`, `maxSharedStringBytes`, `maxUncompressedBytes`, `maxSourceBytes`, `maxTextChars` and `maxCells`. It takes the options `header`, `sheetOverflow`, `sheetName`, `freezeRows` and the layout options of `csvToXlsx`.

- The function copies text, numbers, true/false and dates. It copies no formulas, styles, merged cells, charts or other sheets. A formula gives its saved result.
- An error value such as `#DIV/0!` becomes text.
- A row that is missing in the source stays missing. The row numbers do not change. The new file has no XML for a missing row or an empty cell, so its size follows the number of cells in the source.
- A date before 1900-03-01, and a time without a date, become text such as `1899-12-30 12:00:00`. The writer cannot store them as a date.
- The new sheet has the name of the source sheet, unless you set `sheetName`. A sheet of an HTML file is `Table1`, `Table2` and so on. A sheet name that `.xlsx` cannot hold causes `BAD_XLS` (for `.xls`) or `BAD_XML` (for SpreadsheetML). Set `sheetName` to fix it.
- The first row is the header row. It is bold and frozen. Set `header: false` to turn this off.
- `sheetOverflow: 'newSheet'` works as in `csvToXlsx`. An `.xls` sheet has 65,536 rows, so a sheet is full only when you set a smaller `maxRows`.

### Errors

The functions throw `ConvertError` for bad CSV or JSON, a bad option or an input limit. `error.code` is one of `BAD_OPTION`, `BAD_CSV`, `BAD_JSON`, `BAD_VALUE`, `FIELD_TOO_LONG`, `TOO_MANY_FIELDS`, `RECORD_TOO_LARGE`, `TOO_DEEP` and `UNKNOWN_KEY`. `error.record` is the number of the CSV record or JSON object. Reading an `.xlsx` file can throw `XlsxReadError`. A full sheet throws `SheetRowLimitError`.

### Memory of the conversions

Each buffer that holds input has a limit:

| What stays in memory | Limit | Error |
|---|---|---|
| A piece of the input | 64 KiB | |
| One CSV field | 32,767 characters | `FIELD_TOO_LONG` (also for an unclosed quote) |
| One CSV record | 16,384 fields, 33,554,432 characters | `TOO_MANY_FIELDS`, `RECORD_TOO_LARGE` |
| The start of a CSV file, for `delimiter: 'auto'` | 64 KiB | The detection uses the 64 KiB that it has |
| One JSON object | 16 MiB (`maxRecordBytes`), 1,048,576 values (each `{`, `[` and `,` outside a string), 64 levels | `RECORD_TOO_LARGE`, `TOO_DEEP` |
| The text that waits for the destination | about 64 KiB, and one row | |
| A batch of rows for the writer | 256 rows | |

The reader and the writer keep their own tables. See [Memory of the reader](#memory-of-the-reader) and [Memory](#memory).

### Speed and memory of the conversions

1,000,000 rows of 5 columns (a number, three texts and a decimal), Node.js 26, Windows 10, one run each, peak RSS of the process. Run `node bench/compare/convert.js all 1000000` to repeat it ([`bench/compare/convert.js`](https://github.com/faber-eng/xlsx-tools/blob/main/bench/compare/convert.js)).

| Conversion | Library | Seconds | Peak RSS (MB) |
|---|---|---|---|
| `.xlsx` to CSV | xlsx-tools | 7.2 | 113 |
| `.xlsx` to CSV | SheetJS (`readFile` and `sheet_to_csv`) | 35.1 | 1,585 |
| CSV to `.xlsx` | xlsx-tools | 7.4 | 127 |
| CSV to `.xlsx` | SheetJS (`readFile` and `writeFile`) | 27.7 | 1,921 |
| `.xlsx` to NDJSON | xlsx-tools | 8.4 | 113 |
| NDJSON to `.xlsx` | xlsx-tools | 8.4 | 117 |

SheetJS finished both runs, with 14 to 15 times more memory. The memory test ([`test/convert-memory.test.ts`](https://github.com/faber-eng/xlsx-tools/blob/main/test/convert-memory.test.ts)) converts 200,000 rows in each of the 4 directions with `--max-old-space-size=48`, with a fast and with a slow destination. The heap after a full garbage collection stays between 6 and 8 MB from the first sample to the last. In the test with a slow destination, the destination stops for 400 ms, and the source produces at most 500 more rows in this time.

## Command line

The package has a command, `xlsx-tools`. It needs Node.js 22 or later, or Bun. It has no other dependency.

```sh
npx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
bunx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
pnpm dlx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
yarn dlx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
xlsx-tools convert orders.csv orders.xlsx
xlsx-tools convert big.xlsx - --to ndjson | head
xlsx-tools convert old.xls new.xlsx
xlsx-tools convert bank-statement.xls bank.csv --sheet Table2
xlsx-tools sheets orders.xlsx
```

- `convert <input> <output>` takes the formats from the extensions: `.xlsx`, `.xls`, `.htm`, `.html`, `.xml`, `.csv`, `.tsv` (the delimiter is a tab), `.json`, `.ndjson` and `.jsonl`. The tool does not take `.txt`, because it is not clear: use `--from xls` for a tab-separated `.txt` file. `-` is standard input or output. Then you must set `--from` or `--to`. You can convert a workbook file (`.xlsx`, `.xls`, HTML, SpreadsheetML or tab-separated text) to CSV or JSON, CSV or JSON to `.xlsx`, and a workbook file to `.xlsx`. The tool finds the format of a workbook file from its first bytes, so `--from xlsx` also works for an `.xls` file. The tool does not write `.xls`, HTML or XML files. CSV to JSON is not supported: convert to `.xlsx` first.
- `sheets <input>` prints one line for each sheet: the index, the name and the state, separated by tabs.
- `--help` and `--version`.

| Option | Meaning |
|---|---|
| `--from <format>`, `--to <format>` | `xlsx`, `xls`, `html`, `xml`, `spreadsheetml`, `csv`, `tsv`, `json` or `ndjson`. They replace the extension. `xls`, `html`, `xml` and `spreadsheetml` all mean a workbook file, and they are for input only. `--to html` and `--to xml` cause a usage error. |
| `--sheet <name or index>` | The sheet to read. A value of only digits is the name of a sheet that has this name, and an index when there is none. For `.xlsx` output from CSV or JSON, it is the name of the sheet. For `.xls` to `.xlsx`, it is the sheet to read, and the new sheet has the same name. |
| `--delimiter <character>` | Also `tab`, `comma`, `semicolon`, `pipe`, and `auto` for CSV input. |
| `--bom`, `--eol <lf\|crlf>`, `--escape-formulas` | CSV output. |
| `--format <json\|ndjson>`, `--arrays`, `--header-row <number>` | JSON output. |
| `--no-header`, `--no-types`, `--encoding <name>` | CSV input. `--no-header` also turns off the header style for a workbook file to `.xlsx`. `--no-types` also gives text cells for HTML and tab-separated input. |
| `--types` | JSON input: type the text. |
| `--extra-keys <error\|ignore>` | JSON input. What to do with a key that the first object does not have. The default is `error`: the command stops with `UNKNOWN_KEY`. `ignore` does not write the key. |
| `--utc`, `--serial-dates` | Dates in UTC. The serial number of a date cell. |
| `--sheet-overflow <error\|new-sheet>` | `.xlsx` output with a full sheet. |
| `--max-uncompressed-bytes <number>` | The limit for the bytes that the reader inflates from an `.xlsx` file, or takes from an `.xls`, HTML, SpreadsheetML or tab-separated file. Use it for files from users. |
| `--max-source-bytes <number>` | The limit for the size of the input, also for standard input. Use it for files from users. |
| `--max-text-chars <number>` | The limit for the total text that the reader gives out, in UTF-16 characters. Use it for files from users. |
| `--max-cells <number>` | The limit for the cell slots that the reader gives out. A row has one slot for each column up to its last cell. Use it for files from users. |

Exit codes: 0 done, 1 conversion error, 2 usage error. The command prints the message and the code to standard error, for example `xlsx-tools: error: ... [BAD_CSV]`. It prints no stack trace. When the reader of standard output closes early (`| head`), the command stops and exits with 0.

## Numbers and dates

By default, each value is text. To make numbers, dates and true/false values that Excel can calculate with, give the type in the header.

```ts
await writer.writeHeader(html`
    <tr>
        <th>Item</th>
        <th data-type="number" data-format="#,##0.00">Amount</th>
        <th data-type="date" data-format="dd mmm yyyy">Date</th>
        <th data-type="boolean">Paid</th>
    </tr>`)
await writer.writeChunk(html`<tr><td>Laptop</td><td>1299.5</td><td>2026-12-05</td><td>yes</td></tr>`)
```

Excel shows `1,299.50` and `05 Dec 2026`. `SUM`, sorting and date filters work on these cells.

| Attribute | On a header cell (`<th>`) | On a body cell (`<td>`) |
|---|---|---|
| `data-type` | Sets the type of all cells in the column. | Sets the type of this cell. It has priority over the column type. |
| `data-format` | Sets the Excel number format of the column. | Sets the number format of this cell. |
| `data-value` | Not used. | The value for Excel. The text in the cell is only for the web page. |

Types:

| Type | Accepted text | Example |
|---|---|---|
| `number` | `1234.5`, `-3`, `1,299.50` | `<td>1,299.50</td>` |
| `date` | `2026-12-05`, or ISO 8601 with a time | `<td>2026-12-05</td>` |
| `datetime` | `2026-12-05 14:30`, `2026-12-05T14:30:00Z` | `<td>2026-12-05T14:30:00Z</td>` |
| `boolean` | `true`, `false`, `yes`, `no`, `1`, `0` | `<td>yes</td>` |
| `text` | All text. Use it for IDs such as `007`. | `<td data-type="text">007</td>` |

Rules:

- **Text that does not match the type stays text.** The export does not fail. For example, `n/a` in a number column stays `n/a`.
- **Use `data-value` for formatted text.** For `$1,299.50`, write `<td data-value="1299.5">$1,299.50</td>`.
- **`1.234,5` stays text.** The library reads only `.` as the decimal mark. Put the plain number in `data-value`.
- **A header row** is a row from `writeHeader`, or a row with only `<th>` cells. Header cells keep their own text. A header row after body rows starts new column types, for example in the second table of one `convert` call.
- **`1,234` is the number 1234.** A `,` is a group separator of three digits.
- **Dates before 1 March 1900 stay text.** Excel shows these dates incorrectly.
- **Formats** are Excel number formats, for example `0.00%`, `#,##0`, `"Rp" #,##0`, `yyyy-mm-dd hh:mm`. In an attribute, write `"` as `&quot;`. A date without a format gets `yyyy-mm-dd`. A date and time without a format gets `yyyy-mm-dd hh:mm:ss`.

Options for `createXlsxWriter`, `convert`, `convertStream` and `createStreamProcessor`:

| Option | Default | What it does |
|---|---|---|
| `detectNumbers` | `false` | Converts plain number text such as `1234.5` in body cells to numbers. Text with a leading zero (`007`) or more than 11 digits, for example a phone number, stays text. |
| `dateTimeZone` | `"local"` | The time zone for a `Date` object, and for date text with an offset such as `Z`. Use `"utc"` to keep UTC times. |

**Note about `html`:** `html` gives an empty string for `false`, `null` and `undefined`. For a boolean column, write `${paid ? 'yes' : 'no'}`.

With `writeRows`, a `number`, `boolean` or `Date` value gives a number, true/false or date cell. Set the format with `style: { numberFormat: '#,##0.00' }`.

## Styles

Put CSS in the `style` attribute of `<td>`, `<th>` or `<tr>`. A style on `<tr>` applies to all cells in the row. A style on a cell has priority over the style on its row.

| CSS property | Values |
|---|---|
| `background-color`, `background` | `#rgb`, `#rrggbb`, `rgb()`, `rgba()`, color names such as `red` |
| `color` | The same values as `background-color` |
| `font-size` | A size in pixels, for example `14px` |
| `font-weight` | `bold`, `normal`, or a number. 600 or more is bold. |
| `text-align` | `left`, `center`, `right` |
| `border` | For example `1px solid #333333` |
| `border-color` | A color |
| `border-style` | `thin`, `medium`, `thick`, `none`, `solid`, `hidden` |
| `white-space` | `nowrap` and `pre` keep the text on one line. `normal`, `pre-wrap`, `pre-line` and `break-spaces` wrap the text. |
| `vertical-align` | `top`, `middle`, `bottom` |

Classes: `text-left`, `text-center`, `text-right`, `bold`, `font-bold`, `font-normal`, `border-none`.

A cell without a style gets the default style. The default style has these values:

- Font: Calibri, size 11.
- Text: centered, on more than one line when necessary.
- Borders: thin.
- Background: none. Excel shows its gridlines. Set `backgroundColor` to fill a cell. The values `none` and `transparent` also give no fill.

The library stores each different style one time. Many cells with the same style do not make the file larger.

## Formulas, links and dropdown lists

### Formulas

Put the formula in `data-formula`, or in `formula` of a raw cell. A leading `=` is optional. The text of the cell is the saved result. It can be empty.

```ts
await writer.writeChunk('<tr><td>10</td><td data-formula="SUM(A2:A2)">10</td></tr>')
await writer.writeRows([{ cells: [{ value: 10 }, { value: null, formula: '=A2*2' }] }])
```

- Excel calculates all formulas when it opens the file. The library adds `fullCalcOnLoad` to the workbook for this. A file without formulas does not change.
- A formula can point to another sheet, for example `Orders!C2`.
- A column type in the header does not change a formula cell. The saved result uses the column type when it can.
- A formula has 8,192 characters at most. This is the Excel limit.
- The library does not calculate formulas. Excel and LibreOffice do.

### Links

Put an `<a href>` in a cell, or set `link` on a raw cell. The text of the cell stays the text.

```ts
await writer.writeChunk('<tr><td><a href="https://example.com/a/1">Open</a></td></tr>')
await writer.writeRows([{ cells: [{ value: 'Open', link: 'https://example.com/a/1' }] }])
await writer.writeRows([{ cells: [{ value: 'Go to the summary', link: '#Summary!A1' }] }])
```

- A link is a `HYPERLINK` formula in its own cell. The writer keeps no link in memory.
- A cell with a link is blue (`#0563C1`) and underlined. A `color` in the style, or `text-decoration: none`, replaces these defaults.
- The writer accepts the schemes `http`, `https`, `mailto`, `ftp` and `file`, and `#` for a cell in the workbook. Other schemes, for example `javascript:`, make no link. The text stays.
- A link has 255 characters at most. This is the Excel limit of `HYPERLINK`. A longer link causes an error.
- A cell cannot have `link` and `formula` together.

### Dropdown lists

Put `data-list` on a header cell, or set `list` on a raw header cell. The list applies to all data rows of the column.

```ts
await writer.writeHeader('<tr><th>ID</th><th data-list="Open,Closed,Pending">Status</th></tr>')
await writer.writeHeader([{ cells: [{ value: 'Status', list: ['Open', 'Closed'] }] }])
```

- The items of a list have 255 characters at most, with the commas. An item cannot contain a comma. A list that breaks a rule causes an error. Use fewer or shorter items.
- For a longer list, put the items on a sheet and set `listFormula` on the raw header cell or on an `ObjectColumn`, for example `listFormula: "'Units'!$A$2:$A$40"`. The writer keeps the formula as it is. It has 8,192 characters at most. A cell cannot have `list` and `listFormula`.
- Excel shows the list for the rows after the header, down to the last row that you write. A sheet with no data row has no list.
- For a template that users fill in, set `listLastRow` on the raw header cell or on an `ObjectColumn`, for example `listLastRow: 1048576`. Then the list goes from the first data row to that row, also when you write no data row. It works with `list` and `listFormula`.

### Objects

`writeObjects` writes one object for each row. The first call of a sheet also writes the header row.

```ts
import { formula, link } from '@faber-eng/xlsx-tools'

await writer.writeObjects(
    [{ id: 1, status: 'Open', total: formula('SUM(A2:A2)', 1), receipt: link('https://example.com/r/1', 'Open') }],
    [
        { key: 'id', header: 'ID', type: 'number' },
        { key: 'status', list: ['Open', 'Closed'] },
        { key: 'total', format: '#,##0.00' }
    ]
)
```

| Column setting | Meaning |
|---|---|
| `key` | The property name in each object. |
| `header` | The header text. The default is `key`. |
| `type`, `format` | The type and the number format of the column, as in the HTML header. |
| `style` | A style for the data cells of the column. |
| `list` | A dropdown list. |

- Without `columns`, the columns are the keys of the first object, in order.
- A value can be a string, a number, a boolean, a `Date`, `null` or `undefined`. A plain object or an array becomes JSON text. Other values become text with `String(value)`.
- Use `formula(text, result?)` for a formula and `link(url, text?)` for a link. Import both from `@faber-eng/xlsx-tools`.
- A plain object such as `{ formula: 'SUM(A1:A9)' }` does not make a formula. It becomes JSON text. Thus data from your users cannot put a formula into the file.
- After `addSheet`, the next `writeObjects` writes a new header.
- `writeObjects` waits for the output after each 256 rows, as `writeRows` does.

## Pictures

The writer puts PNG, JPEG and GIF pictures on a sheet. A picture floats over the cells. The writer anchors it to a cell, so it moves and changes size with the cell.

```ts
import { createXlsxWriter, image } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter('products.xlsx', { tempDir: '/var/tmp' })
await writer.addSheet('Products')
await writer.addImage('logo.png', { cell: 'F1', alt: 'Company logo' })
await writer.writeObjects([
    { name: 'Chair', photo: image('photos/chair.jpg', { height: 60, alt: 'A chair' }) },
    { name: 'Desk', photo: image(deskBytes) }
])
const result = await writer.end()
console.log(result.images, result.skippedImages)
```

### Sources

A source is one of these:

- A `Uint8Array` or `Buffer`.
- A file path.
- A `Readable` or an async iterable of `Uint8Array`.
- A `data:image/png;base64,...` string.

Do not change a `Buffer` after you give it to the writer. The writer knows the `Buffer` object and does not read it again.

### Where to put a picture

- **In a cell.** Use `image(source, options)` as a value in `writeObjects`. For `writeRows`, set `image: { source, width, height, alt }` on a cell. The cell keeps its own value. Use an empty value for a cell that has only a picture.
- **On the sheet.** `await writer.addImage(source, { cell, width, height, offsetX, offsetY, alt })` puts a picture with a fixed size at a cell, for example a logo. The row heights do not change. Call it after `addSheet`.
- **In HTML.** An `<img>` in a `<td>` or `<th>` makes a picture. The writer reads `src`, `width`, `height` and `alt`. It uses the first `<img>` of a cell.

### Size and position

- A size is in CSS pixels at 96 DPI. Without a size, the picture has its natural size. With one size, the other size follows the shape of the image. With both sizes, the picture gets that shape.
- A picture in a cell never becomes bigger. It becomes smaller to fit the width of the cell and the height of the row. It keeps its shape.
- A row gets higher when the picture needs more room. The `maxRowHeight` limit still applies. If the row is too low for the picture, the picture becomes smaller.
- The `textAlign` and `verticalAlign` of the cell set the position of the picture in the cell. The default is the center.
- With `colspan`, the picture can use the width of all the spanned columns. With `rowspan`, only the first row counts.
- With automatic column widths, a picture counts as 7 pixels for each character, up to 50 characters. With fixed widths, the picture becomes smaller to fit.
- The writer ignores the orientation in the EXIF data of a JPEG file.

### HTML images

- The writer decodes only `data:` URIs. Other `src` values go to the function `resolveImage(src)`, if you set it. It returns a source, or nothing to skip the image.
- The writer never opens a file and never uses the network for an HTML `src`. Your `resolveImage` function can do it.
- The writer ignores the MIME type of a `data:` URI. The bytes decide the type.
- The writer calls `resolveImage` one time for each different `src` and remembers the result, also a skip. It remembers `maxImageFiles` values of `src` at most.
- Without `resolveImage`, the writer skips each `<img>` that is not a `data:` URI. The cell text stays. If the cell has no text, the `alt` text becomes the cell text.

```ts
const writer = createXlsxWriter('out.xlsx', {
    resolveImage: src => src.startsWith('/photos/') ? `photos/${src.slice(8)}` : undefined
})
```

### Bad images

- The writer skips a bad image. The cell text stays, and `result.skippedImages` counts the image. An image is bad when it has a wrong header, an unsupported type (WebP, BMP, TIFF, SVG), more bytes than `maxImageBytes`, or a source that fails.
- With `onImageError: 'error'`, a bad image stops the export with an `ImageError`. `error.code` is `BAD_IMAGE`, `UNSUPPORTED_IMAGE`, `IMAGE_TOO_LARGE` or `IMAGE_SOURCE`. An invalid option or size causes a normal `Error`.
- The writer reads only the header of an image. It does not decode the pixels. It checks the signature, the size and the header checksum. A file with a good header and bad pixel data stays in the workbook.

### Limits

| Option | Default | Meaning |
|---|---|---|
| `maxImageBytes` | 16 MiB | The size of one image. The writer checks the length of a `data:` URI before it decodes the URI. |
| `maxImages` | 100,000 | The pictures in the workbook, with the skipped pictures. |
| `maxImageFiles` | 10,000 | The different images in the workbook. |
| `maxImageTotalBytes` | 1 GiB | The bytes of the different images. The maximum is 4,000,000,000. |

A workbook limit always causes an `ImageError`, also when `onImageError` is `'skip'`. The codes are `TOO_MANY_IMAGES`, `TOO_MANY_IMAGE_FILES`, `IMAGE_TOTAL_TOO_LARGE` and `TOO_MANY_ENTRIES`. The reader of this library opens a zip file with 20,000 entries at most. Each different image, each sheet and each sheet with pictures use entries. The writer stops with `TOO_MANY_ENTRIES` before it makes a file that the reader cannot open.

### Memory and temporary files

The writer keeps no image bytes in memory. It writes each different image one time to a temporary file with the mode `0600`. It finds equal images with SHA-256. The anchors of one sheet go to a second temporary file. The writer removes the files when the export ends, stops or fails. `tempDir` sets the folder. The default is the temporary folder of the system. The writer makes no temporary file for a workbook without pictures. The memory test writes 200,000 rows with 20,000 pictures with a heap limit of 48 MB.

A picture adds about 870 bytes of XML to the file before compression. A workbook with a picture in each of 1,000,000 rows takes about 2.9 times as long as the same workbook without pictures. The peak RSS is about 12 MB higher. See `bench/images.ts`.

- The reader opens these files and reads the rows. It ignores the pictures.
- `convert`, `csvToXlsx` and the other conversions write no pictures. `convert` drops an `<img>` in HTML.
- Pictures in cells (the Excel feature "Place in cell") are not supported. Excel 2016 to 2021 cannot show them.

## Charts

The writer puts column, bar, line and pie charts on a sheet. A chart reads the cells of a data sheet. The writer does not copy the data, so a chart uses no extra memory.

```ts
import { createXlsxWriter } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter('report.xlsx', { sheetName: 'Sales' })
await writer.writeObjects(sales, [
    { key: 'month', header: 'Month' },
    { key: 'revenue', header: 'Revenue', type: 'number' },
    { key: 'cost', header: 'Cost', type: 'number' }
])
await writer.addChart({
    type: 'column',
    cell: 'F2',
    categories: 'A',
    series: [{ values: 'B' }, { values: 'C' }],
    title: 'Revenue and cost',
    yAxisTitle: 'Amount'
})
await writer.addSheet('Summary', { position: 0 })
await writer.addChart({
    type: 'pie',
    cell: 'A1',
    dataSheet: 'Sales',
    categories: 'A',
    series: [{ values: 'B' }],
    dataLabels: 'percent'
})
await writer.end()
```

### Options

| Option | Meaning |
|---|---|
| `type` | `'column'`, `'bar'`, `'line'` or `'pie'`. |
| `grouping` | `'clustered'` (default) or `'stacked'`. Only for `column` and `bar`. |
| `cell` | The cell of the top left corner, for example `'F2'`. |
| `width`, `height` | The size in CSS pixels, from 1 to 65,535. The default is 480 by 288. |
| `offsetX`, `offsetY` | The distance from the top left corner of the cell, in pixels. |
| `dataSheet` | The sheet that holds the data. The default is the open sheet. |
| `categories` | The category labels. Use the same forms as `values`. |
| `series` | The series. Each one has `values`, and optional `name` and `color`. |
| `title`, `xAxisTitle`, `yAxisTitle` | Texts of 255 characters at most. `xAxisTitle` is for the category axis. |
| `legend` | `'right'` (default), `'bottom'`, `'top'`, `'left'` or `'none'`. |
| `dataLabels` | `true` or `'value'` shows the values. `'percent'` shows percentages, and is only for `pie`. |
| `numberFormat` | The number format of the value axis. A pie chart uses it for the labels. |
| `gridlines` | Major gridlines of the value axis. The default is `true`. |
| `markers` | Markers on a `line` chart. The default is `true`. |

### Series data

`values` and `categories` take one of these:

- A column letter, for example `'B'`. The chart uses all data rows of the data sheet. The writer sets the last row when the data sheet closes, so you do not need to know the row count.
- A range of one column or one row, for example `'B2:B13'` or `'B3:E3'`. Use capital letters and no sheet name. A range of more than one column and more than one row causes an error.
- `{ key: 'revenue' }`. This is the column of that `writeObjects` key. Call `writeObjects` first. A key means the column where it was first placed. If a later `writeObjects` call on the same sheet places the key in another column, the key is ambiguous and causes `BAD_RANGE`. If a later call puts a different key in a column, both keys are ambiguous. The writer keeps the keys of all finished sheets together up to 1,048,576 units (each key counts its length in UTF-16 units plus 32). Past this limit, a key of a later sheet causes `BAD_RANGE`. Use a column letter then.

The name of a series is the last header cell of its column, when the sheet has header rows. Set `name` to use your own text. A range has no automatic name.

A series gets a color from the Office palette: `4472C4`, `ED7D31`, `A5A5A5`, `FFC000`, `5B9BD5`, `70AD47`, and then the same colors again. Set `color: '#RRGGBB'` to change it. A pie chart has no series color: Excel colors each slice.

### The data sheet

The data sheet must be the open sheet or a sheet that is already complete. The writer cannot point a chart at a sheet that does not exist yet. To make a summary sheet with the charts at the first tab, write the data sheet first. Then call `addSheet('Summary', { position: 0 })` and add the charts with `dataSheet: 'Sales'`.

### No cached values

The file has no cached chart values. Excel, LibreOffice and Google Sheets read the cells and draw the chart. **macOS Quick Look and Numbers show an empty chart**, because they do not read the cells. If your users open the file in one of these programs, do not use charts.

### Errors

A `ChartError` has a `code`. The error stops the export, like other errors of the writer. The writer removes the partial file, and each later call fails. You cannot skip a bad chart and continue.

| Code | Cause |
|---|---|
| `BAD_RANGE` | A range is not a column or a range of one row or one column, or it is outside the sheet. Also a `{ key }` that the data sheet does not have or that the writer did not store (key limit). Also a key in more than one column, or a key that shares its column with a different key. |
| `BAD_SHEET` | `dataSheet` does not exist. |
| `BAD_OPTION` | A wrong value, for example an unknown `type`, a text of more than 255 characters, or a color that is not `#RRGGBB`. |
| `TOO_MANY_SERIES` | More than 255 series, or a pie chart without exactly one series. |
| `TOO_MANY_CHARTS` | More than 64 charts on a sheet, or 4,096 in a workbook. |

### Limits and memory

- A chart is one more zip entry. Each sheet with charts also has a drawing and two relationship parts. The reader of this library opens at most 20,000 entries. `TOO_MANY_CHARTS` stops the writer before that limit, and each new sheet is also checked: `addSheet` throws `WorkbookLimitError` when the file would have more entries.
- A chart and a picture on the same sheet share one drawing.
- Each chart waits in memory as a small description until its sheet closes. The writer writes the chart part at that time. A test with 1,000,000 rows and 4 charts runs with a 48 MB heap. The time and the peak RSS are the same as for the file without charts.
- The reader ignores charts. `readRows` gives the same rows with and without charts.
- This version has no percent stacked, area, scatter or doughnut charts. It has no second axis, axis limits, trend lines, 3D, colors for single points, charts on their own sheet or cached values.

## Merged cells

- `colspan` and `rowspan` become merged cells in Excel.
- All cells in a merged area get the style of the first cell.
- A `rowspan` can continue from one `writeChunk` call to the next. You can split the pages at any row.
- A `rowspan` that goes past the last row stops at the last row.
- `rowspan="0"`, or a value that is not a number, counts as 1.
- A row with more cells than the header makes the table wider.
- A row with no cells is not written. For an empty row, write one empty cell: `{ cells: [{ value: '' }] }`.

## Limits

- **1,048,576 rows in each sheet.** This is the Excel limit for one sheet, with the header. More rows cause a `SheetRowLimitError`. Start a new sheet with `addSheet` before the limit.
- **One sheet at a time.** You cannot go back to a sheet after `addSheet`.
- **`convert` and `createStreamProcessor` write one sheet.** Use `createXlsxWriter` for more sheets.
- **Values are text by default.** Declare the type in the header to get numbers and dates. See [Numbers and dates](#numbers-and-dates).
- **Column widths** come from the first 1,000 rows. Change this number with `widthSampleRows`, or set each width with `columnWidths`. The writer holds these rows in memory. It stops at 131,072 cells or at 1,048,576 characters of text, when this comes before the row limit. The widths then come from the rows that it holds. A sample of this size uses 25 MB at most. The conversions `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx` also pass rows to the writer in groups of 256 rows, 65,536 cells or 1,048,576 characters at most.
- **16,384 columns in each row.** This is the Excel limit. A `colspan` past the last column stops at the last column. A cell that starts after the last column causes an error.
- **Cell text** stops at 32,767 characters. This is the Excel limit for one cell. The library keeps only these characters while it reads the HTML.
- **65,490 different cell styles in each file.** This is the Excel limit. Each different set of color, font, border, alignment and number format is one style. More styles cause an error, because Excel cannot open the file. Do not make a new color for each row.
- **Number formats** have a maximum of 255 characters.
- **1,048,576 merged cells in each sheet.** The writer keeps each merged cell until the end of the sheet, in 12 bytes. 1,000,000 merged cells use about 21 MB. More merged cells cause an error. Start a new sheet with `addSheet`, or use fewer `colspan` and `rowspan` cells.
- **Formulas** have 8,192 characters at most. **Links** have 255 characters at most. **Dropdown lists** have 255 characters at most. See [Formulas, links and dropdown lists](#formulas-links-and-dropdown-lists).
- **Charts** have 255 series, and a sheet has 64 charts. See [Charts](#charts). See [Pictures](#pictures) for the limits of pictures. The reader reads `.xlsx` files, Excel 97-2003 `.xls` files (BIFF8), HTML tables, SpreadsheetML 2003 files and tab-separated text. It does not read older `.xls` files, `.xlsb` files, files with a password, or text in an encoding other than UTF-8, UTF-16 and windows-1252. It gives formula text only with `formulas: true`, for `.xlsx` and SpreadsheetML. The library does not calculate formulas. See [Read files](#read-files) for the limits of the reader.

## Memory

Memory stays flat for any number of rows when you obey these rules:

1. `await` each call. The writer also runs calls in order when you do not use `await`, but then your rows wait in memory.
2. Send rows in pages, for example 1,000 rows for each call. In one call, the writer waits for a slow output after each 256 rows. But all rows of one call, or the HTML of one `writeChunk`, stay in memory until the call is complete.
3. Set `columnWidths` or `columns` for very long text. Without fixed widths, the writer keeps the first 1,000 rows in memory to calculate the widths. It keeps 131,072 cells or 1,048,576 characters of text at most.
4. Keep the number of different styles low. The writer keeps each different style in memory until the end. The limit is 65,490 styles.
5. Call `abort(error)` when something fails. It removes the partial file, or destroys the output stream with the error.

These parts of memory do not grow with the number of rows:

- The compressed output: one buffer of about 100 KB.
- The data for each column.
- The data of each complete sheet.

These parts grow, but they have a hard limit:

- Merged cells, until the end of the sheet. Each uses 12 bytes, with 1,048,576 at most (about 24 MB).
- Different styles, until the end of the file. There are 65,490 at most.

These parts stay small: dropdown lists use one entry for each column. An entry has 255 characters at most, and a sheet has 16,384 columns at most.

Links do not use memory. Each link is a `HYPERLINK` formula in its own cell, and the writer writes it at once.

The tests in [`test/memory-safety.test.ts`](https://github.com/faber-eng/xlsx-tools/blob/main/test/memory-safety.test.ts) check each rule. 5,000 exports in one process, with 1 of each 3 exports stopped by `abort`, keep the same heap size.

## For AI agents

The package contains instructions for AI coding agents:

- [`skills/xlsx-tools/SKILL.md`](https://github.com/faber-eng/xlsx-tools/blob/main/skills/xlsx-tools/SKILL.md): how to use the library in your application. The npm package contains this file.
- [`AGENTS.md`](https://github.com/faber-eng/xlsx-tools/blob/main/AGENTS.md): how to work on this repository.

To use the skill with Claude Code, copy it into your project:

```sh
mkdir -p .claude/skills/xlsx-tools
cp node_modules/@faber-eng/xlsx-tools/skills/xlsx-tools/SKILL.md .claude/skills/xlsx-tools/
```

Other agents can read the same file. It is a Markdown file.

## Roadmap

Today the library writes `.xlsx` files and reads `.xlsx` and `.xls` files and the HTML, XML and text files with an `.xls` name. It also converts them to and from CSV and JSON. The next steps are automatic column width and more input encodings, templates, `.ods` files, and more sheet features, with the same flat memory. Then come a speed pass and the first stable version, 1.0.0. The full plan is in [`ROADMAP.md`](https://github.com/faber-eng/xlsx-tools/blob/main/ROADMAP.md).

```mermaid
flowchart TB
    subgraph p1["Phase 1: generate large Excel files"]
        direction LR
        done["Done<br/>Streaming writer, styles,<br/>sheets, types, Go version"] --> s1["1. Done: export gaps<br/>Formulas, links,<br/>dropdowns, objects"]
    end
    subgraph p2["Phase 2: read, write and convert"]
        direction LR
        s2["2. Done: streaming<br/>.xlsx reader"] --> s3["3. Done: CSV and JSON<br/>conversion, CLI"]
    end
    subgraph p3["Phase 3: sheet processing and generation"]
        direction LR
        s4["4. Done: .xls reader"] --> s4b["4b. Done: HTML and XML<br/>files named .xls"] --> s5["5. Done: images"] --> s6["6. Done: charts"] --> s6b["6b. Done: read formulas"] --> s6c["6c. Column width,<br/>input encodings"] --> s7["7. Fill templates"]
        s7 --> s8["8. Read .ods"] --> s9["9. Protection, comments,<br/>conditional formats, rich text"] --> sp["Speed pass,<br/>API review"] --> s10["1.0.0"]
    end
    p1 --> p2 --> p3

    classDef finished fill:#257de0,stroke:#257de0,color:#ffffff
    classDef planned fill:#ffffff,stroke:#a8a8a8,color:#191919
    class done,s1,s2,s3,s4,s4b,s5,s6,s6b finished
    class s6c,s7,s8,s9,sp,s10 planned
    style p1 fill:#f6f6f6,stroke:#c2c2c2
    style p2 fill:#f6f6f6,stroke:#c2c2c2
    style p3 fill:#f6f6f6,stroke:#c2c2c2
```

Not planned: `.xlsb` and other old formats, writing `.xls`, pivot tables, a formula calculation engine, and the browser.

## Upgrade from 0.21

Reading formulas is new. `readRows`, `readObjects`, `workbook.rows()` and `workbook.objects()` take the option `formulas`. With `formulas: true`, a formula cell of an `.xlsx` or SpreadsheetML sheet is a `FormulaValue`. The package now exports `FormulaValue` as a class, so you can use `instanceof`. It also exports the types `ReadCellValue` and `FormulaReadOptions`. `writeRows` and `writeObjects` accept a `FormulaValue`, with `array` for an array formula. Without the option, the output of the reader does not change, and the speed is the same. `engines` is now `node >=22`.

## Upgrade from 0.20

Charts are new. `XlsxWriter` has `addChart`. The package exports the class `ChartError` and the types `AddChartOptions`, `ChartData`, `ChartErrorCode`, `ChartGrouping`, `ChartLegend`, `ChartSeriesOptions` and `ChartType`. A workbook without charts does not change. The output is byte for byte the same, also for a workbook with pictures. A chart-only workbook has no `images` in its result. The file has no cached chart values, so macOS Quick Look and Numbers show an empty chart.

## Upgrade from 0.19

Pictures are new. `XlsxWriterOptions` has the options `tempDir`, `maxImageBytes`, `maxImages`, `maxImageFiles`, `maxImageTotalBytes`, `onImageError` and `resolveImage`. `CellInput` has `image`. `XlsxWriter` has `addImage`. `XlsxWriteResult` has `images` and `skippedImages` when you gave the writer an image. A workbook without pictures does not change. The output is byte for byte the same. An `<img>` in the HTML of `writeRows`, `writeChunk` and `writeHeader` now makes a picture when its `src` is a `data:` URI or `resolveImage` gives an image. Before, the writer ignored it.

## Upgrade from 0.18

The reader now opens HTML tables, SpreadsheetML 2003 files and tab-separated text with an `.xls` name. Before, these files caused `UNSUPPORTED`. `WorkbookFormat` has three more values: `'html'`, `'spreadsheetml'` and `'tsv'`. If you use a `switch` over it with a `never` check, add the cases. `ReadOptions` has a new option, `types`. The message of the `NOT_ZIP` error changed to `The file is not a workbook. ...`, and comma-separated text now causes `UNSUPPORTED` with a hint for `csvToXlsx`. If you compare the messages, change your code. The XML scanner of the `.xlsx` reader now refuses a lone numeric reference to a surrogate (`&#xD800;`). A high and a low reference together (`&#xD83D;&#xDE00;`) make one character. It also refuses a nesting of more than 256 levels, and an end tag with no start tag. A sheet name of more than 1,024 characters causes `LIMIT`. A relationship attribute of more than 4,096 characters causes `LIMIT`. No real file has these. The `.xlsx` reader now pauses when 1,048,576 cell slots wait in its queue. This fixes a memory problem for rows with a cell in the last column. The new option `maxCells` limits the cell slots. An HTML file that ends inside a comment, a script or a quoted attribute value now fails with `BAD_XML`. Before, the reader dropped the rest of the file. The hidden last row of an Excel "Web Page" save is no longer a row.

## Upgrade from 0.17

The reader now opens `.xls` files, so an `.xls` file no longer causes `ENCRYPTED`. A damaged compound file causes the new code `BAD_XLS`. An HTML or XML file with an `.xls` name causes `UNSUPPORTED`, not `NOT_ZIP`. If you use a `switch` over `XlsxReadErrorCode` with a `never` check, add a case for `BAD_XLS`. `XlsxWorkbook` has a new property, `format`. If you implement this interface yourself, add it.

## Upgrade from 0.16

No changes are necessary. The conversion functions and the `xlsx-tools` command are new.

## Upgrade from 0.13

No changes are necessary. The new features are optional. A file without formulas, links or lists is the same as before.

## Upgrade from 0.12

No changes are necessary. The class has a new name, `XlsxTools`. The old name `TableToXlsx` continues to work.

## Upgrade from 0.11

No changes are necessary. The cells in the files are the same, but the bytes of the files are different. If a test compares the bytes of a file, compare the cells or the sheet XML.

## Upgrade from 0.10

No changes are necessary for most exports. Exports that Excel could not open before now fail with an error:

- A row with a cell after column 16,384.
- More than 65,490 different cell styles.
- A number format with more than 255 characters.

## Upgrade from 0.9

No changes are necessary for most exports. If you use `columnWidths`, the row heights now come from the column widths. Text in a wide column gets fewer lines. Text in a narrow column gets more lines. To stop very high rows, set `maxRowHeight`.

## Upgrade from 0.7

No changes are necessary. Without `data-type`, `data-format` and `detectNumbers`, the output is the same as before.

## Upgrade from 0.6

No changes are necessary. `end()` now also returns `sheets`.

## Upgrade from 0.5

The functions and their arguments are the same. Some output is different, because version 0.6 fixes errors. Read the [changelog](https://github.com/faber-eng/xlsx-tools/blob/main/CHANGELOG.md) for each change and what to do.

## Work on this repository

```sh
npm install
npm test                         # all tests, with the memory test
npm run examples:check           # checks the types in the examples
npm run bench -- 100000 writer   # measures time and memory
npm run build
```

## Words in this document

| Word | Meaning |
|---|---|
| Stream | Data that moves in parts. The library writes each part and then forgets it. |
| `Writable` | A Node.js object that receives a stream, for example a file or an HTTP response. |
| Escape | Change `<`, `>`, `&` and quotes to codes, so that text cannot change the HTML. |
| Page | A group of rows that your code reads from the database in one query. |

## License

MIT. See [LICENSE](https://github.com/faber-eng/xlsx-tools/blob/main/LICENSE).
