# @faber-eng/xlsx-tools

Make Excel (`.xlsx`) files from HTML tables in Node.js, and read large `.xlsx` and `.xls` files row by row.

- **Use the HTML that you have.** Your table and its CSS styles become the Excel file. `colspan` and `rowspan` become merged cells.
- **Large files, low memory.** The library writes the file in parts. 1,000,000 rows take about 8 seconds. Memory use does not grow with the number of rows.
- **Numbers and dates.** Declare the type in the header. Excel can then calculate with the values.
- **Formulas, links and dropdown lists.** Write `SUM` formulas, clickable links and Excel lists, from HTML or from objects.
- **Read large files.** `for await (const row of readRows(file))` reads 1,000,000 rows with flat memory. It opens `.xlsx` files and Excel 97-2003 `.xls` files. See [Read files](#read-files).
- **Convert files.** `.xlsx` to and from CSV and JSON with streams, `.xls` to CSV, JSON and `.xlsx`, and the `xlsx-tools` command. See [Convert files](#convert-files).
- **More than one sheet.** Write each sheet in turn. Put the tabs in any order.
- **Send the file anywhere.** Write to a file, to an HTTP response, to Amazon S3, or to any Node.js stream.
- **Small.** Two dependencies: [`fflate`](https://www.npmjs.com/package/fflate) and [`htmlparser2`](https://www.npmjs.com/package/htmlparser2). No browser.

## Install

```sh
npm install @faber-eng/xlsx-tools
```

You need Node.js 14 or later.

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

## Speed and memory

These results come from a Windows 10 laptop with Node.js 26. Each row has 5 columns with styles.

| Rows | Version | Time | Memory (peak) | File size |
|---|---|---|---|---|
| 100,000 | 0.5.0 | 6 s | 944 MB | 15 MB |
| 100,000 | **0.6.0** | **1.9 s** | **238 MB** | **1.9 MB** |
| 1,000,000 | 0.5.0 | 52 s | 3,785 MB | 157 MB |
| 1,000,000 | **0.6.0** | **15 s** | **352 MB** | **18 MB** |

"Memory (peak)" is the largest memory use of the Node.js process during the export.

Version 0.6.0 can write 1,000,000 rows when Node.js has only 48 MB of memory for JavaScript objects (`--max-old-space-size=48`). With the same limit, version 0.5.0 stops at 100,000 rows with an "out of memory" error.

### Compared with other libraries

The same 5 columns (a number, two texts, an amount and a status) on the same laptop. Each result is the median of 3 runs. This library always writes a style (border, fill and alignment) on each cell.

**Without styles.** The other libraries write no styles.

| Rows | Library | Node.js 26 time | Node.js 26 memory (peak) | Bun 1.4 time | Bun 1.4 memory (peak) |
|---|---|---|---|---|---|
| 100,000 | **@faber-eng/xlsx-tools 0.12.0** | **0.9 s** | **89 MB** | **0.9 s** | **67 MB** |
| 100,000 | SheetJS `xlsx` 0.20.3 | 1.7 s | 395 MB | 1.6 s | 373 MB |
| 100,000 | `exceljs` 4.4.0, streaming writer | 1.6 s | 126 MB | 1.4 s | 130 MB |
| 1,000,000 | **@faber-eng/xlsx-tools 0.12.0** | **7.4 s** | **122 MB** | **7.8 s** | **67 MB** |
| 1,000,000 | SheetJS `xlsx` 0.20.3 | 20.9 s | 1,941 MB | 16.1 s | 3,602 MB |
| 1,000,000 | `exceljs` 4.4.0, streaming writer | 7.9 s | 426 MB | 8.1 s | 507 MB |

**With styles.** Each library writes a border, a fill and an alignment on each cell.

| Rows | Library | Node.js 26 time | Node.js 26 memory (peak) | Bun 1.4 time | Bun 1.4 memory (peak) |
|---|---|---|---|---|---|
| 100,000 | **@faber-eng/xlsx-tools 0.12.0** | **0.9 s** | **89 MB** | **0.9 s** | **67 MB** |
| 100,000 | `xlsx-js-style` 1.2.0 (SheetJS with styles) | 3.2 s | 374 MB | 2.1 s | 440 MB |
| 100,000 | `exceljs` 4.4.0, streaming writer | 1.7 s | 131 MB | 1.5 s | 135 MB |
| 1,000,000 | **@faber-eng/xlsx-tools 0.12.0** | **7.4 s** | **122 MB** | **7.8 s** | **67 MB** |
| 1,000,000 | `xlsx-js-style` 1.2.0 (SheetJS with styles) | 30.1 s | 2,183 MB | 21.1 s | 3,734 MB |
| 1,000,000 | `exceljs` 4.4.0, streaming writer | 10.7 s | 447 MB | 10.0 s | 569 MB |

The files of this library are 33 MB for 1,000,000 rows. The SheetJS files are 78 MB.

With `--max-old-space-size=64` on Node.js, this library writes 1,000,000 rows in 7.8 s with a peak of 113 MB. SheetJS and `xlsx-js-style` stop with an "out of memory" error. `exceljs` completes with a peak of 400 MB without styles and 429 MB with styles.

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
| `widthSampleRows` | `1000` | The number of rows that set the column widths, when you do not set `columnWidths`. |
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
- Each sheet name must be different. Upper case and lower case letters count as the same.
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

- Without `columns` and `columnWidths`, the row height is the same as in 0.9.0. The writer counts 30 characters for each line.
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

The reader streams an `.xlsx` file or an `.xls` file. It gives one row at a time. Memory does not grow with the number of rows.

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

`source` is a file path, a `Buffer`, a `Uint8Array` or a Node.js `Readable`. For a `Readable`, the reader copies the stream to a temporary file in `os.tmpdir()` and reads that file. It removes the file when the loop ends, when you `break`, and when an error occurs. The temporary file uses disk, not memory. It has no size limit, for `.xlsx` and for `.xls`, unless you set `maxSourceBytes`. On a server, set `maxSourceBytes`, `maxUncompressedBytes` and `maxTextChars` together for files from users, for example `{ maxSourceBytes: 50_000_000, maxUncompressedBytes: 500_000_000, maxTextChars: 200_000_000 }`. Choose values for your largest valid file. An `.xls` file needs this copy, because its tables can be at the end of the file. Use a file path or a `Buffer` when you can.

The reader finds the format from the first bytes of the file, not from its name. A file with the wrong extension works. `workbook.format` is `'xlsx'` or `'xls'`. `.xls` means Excel 97-2003 (BIFF8). See [Read an .xls file](#read-an-xls-file).

A `break`, a `return` or an error closes the file and all streams. Use `for await`. Do not put all rows into one array, because then memory grows with the file.

### Options

| Option | Default | Meaning |
|---|---|---|
| `sheet` | the first sheet | The sheet name or the sheet index from 0. An unknown sheet causes an error that lists the names. |
| `dates` | `true` | A number with a date format becomes a `Date`. With `false`, you get the serial number. |
| `dateTimeZone` | `'local'` | `'local'` or `'utc'`. The same meaning as in the writer, so write and read give the same `Date`. |
| `blankRows` | `false` | With `true`, rows that are not in the file come as empty rows, so `row.number` has no gaps. |
| `maxSharedStringBytes` | 268,435,456 | The limit for the shared string table. See below. |
| `maxSourceBytes` | no limit | The limit for the size of the source in bytes. A `Readable` goes to a temporary file, and the copy stops at the limit with an `XlsxReadError` with the code `LIMIT`. The reader removes the temporary file. A file path and a `Buffer` above the limit also cause `LIMIT`. Set it on a server that reads files from users. |
| `maxTextChars` | no limit | The limit for the total text that the workbook gives out, in UTF-16 code units (the `length` of the strings). The reader adds the length of each text cell, from a shared string or from inline text, each time a row gives it out. It counts across all `rows()` calls of one open workbook. A shared string that many cells use counts for each cell. Past the limit, the reader throws `XlsxReadError` with the code `LIMIT` and a message that names `maxTextChars`. It stops a small file that repeats one long string in many cells. Set it on a server that reads files from users. |
| `maxUncompressedBytes` | no limit | The limit for the bytes that the reader inflates from all zip entries together. The reader counts the real bytes, not the sizes in the zip headers. It also refuses at once an entry with a header size above the remaining limit. Set it for files from users, as a guard against zip bombs. For an `.xls` file, it limits the bytes that the reader takes from the file streams. It counts all passes and all sheets of one open workbook. `openWorkbook(source, { maxUncompressedBytes })` also takes it. |
| `headerRow` | the first row with a value | `readObjects` only. The row number of the header. |

### Values

| In the file | You get |
|---|---|
| Text (shared, inline or formula text) | `string` |
| Number | `number` |
| Number with a date or time format | `Date` (or the number, with `dates: false`) |
| `TRUE` or `FALSE` | `boolean` |
| Error such as `#DIV/0!` | the error text as a `string` |
| Formula | the result that the file saved. The reader gives no formula text. |
| Empty cell | `null` |

An `.xls` file gives the same values as the same workbook saved as `.xlsx`. A row has no empty cells at its end. A time without a date gives a `Date` on 1899-12-30. The 1904 date system works. The reader decodes `_x000D_` escapes and the 5 XML names and numeric references. It does not accept a DTD or custom entities.

`readObjects` uses the header row for the keys. An empty header gives the column letter, for example `C`. A duplicate header gives `name_2`, `name_3`. Cells after the last header are not in the object. The reader skips rows before the header and rows with no value.

### Read an .xls file

The reader opens Excel 97-2003 files (BIFF8). These rules apply:

- **Format.** An `.xls` sheet has 65,536 rows and 256 columns at most. A cell in column 257 or higher causes `BAD_XLS`.
- **Not supported.** Excel 5.0 and 95 files (BIFF5), and Excel 2.x to 4.x files, cause `UNSUPPORTED`. Open the file in Excel and save it as `.xlsx`.
- **Passwords.** An `.xls` file with a password, and an `.xlsx` file with a password, cause `ENCRYPTED`. The reader does not decrypt files.
- **HTML and XML with an `.xls` name.** Some programs save an HTML table or a SpreadsheetML 2003 file with an `.xls` name. These are not Excel files. The reader stops with `UNSUPPORTED`, names the real format, and says to save the file as `.xlsx`.
- **Sheets.** `sheets` lists worksheets, chart sheets and macro sheets in tab order, as for the same workbook in `.xlsx`. `rows()` of a chart sheet or a macro sheet causes `UNSUPPORTED`. A VBA module is not a sheet and is not listed.
- **Row order.** Excel writes the cells of a row together. Other programs can write them in another order. The reader sorts a window of 1,024 rows at most. A cell for a row that the reader already gave causes `UNSUPPORTED`. Open the file in Excel and save it again to fix this.
- **Not read.** Formula text, styles, merged cells, rich text runs, phonetic text, charts and macros.

### Errors

All errors are `XlsxReadError`. Its `code` is one of `NOT_ZIP`, `BAD_ZIP`, `BAD_XLS`, `ENCRYPTED`, `MISSING_PART`, `BAD_XML`, `BAD_VALUE`, `LIMIT`, `UNSUPPORTED`, `UNKNOWN_SHEET`, `CLOSED` and `IO`. `BAD_XLS` means a damaged compound file or a damaged BIFF record. A damaged `.xls` file never causes a hang or a crash. These cases cause `BAD_XLS` or `LIMIT`: a chain loop, a sector outside the file, and a size that the file cannot hold. A record that is too long or cut short also causes `BAD_XLS`. A file that is not a workbook causes `NOT_ZIP`. The reader checks the CRC-32 of each part that it reads to the end. A damaged part causes `BAD_ZIP`. If your loop stops early, the reader does not check the rest of the part.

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

The reader walks each chain of the compound file one time: the directory, the Workbook stream, the MiniFAT and the mini stream. The work for a whole workbook is linear in the file size. This is true also for a damaged file with a chain that jumps between FAT sectors. A test file of 21.9 MB with such a chain opens in 50 ms.

The memory test reads 262,144 rows (4 sheets of 65,536 rows) with a 48 MB heap limit, with a fast and with a slow loop. With text in the cells, the heap after a garbage collection stays at 7.2 MB from the first sample to the last. With 65,536 shared strings it stays at 9.9 MB.

The packed shared string table is smaller than an array of strings. 1,000,000 different strings of about 60 characters use 50 MB, against 71 MB for an array of JS strings. Strings of 7 characters use 13 MB, against 33 MB. We measured both with `process.memoryUsage()` after a garbage collection. The limit counts 2 bytes for each character, so it is higher than the real use for text with Latin-1 characters only.

A file with many different strings needs memory for them. Set `maxSharedStringBytes` higher only when you have the memory. The tests read 200,000 rows with a 48 MB heap limit, with a fast and with a slow loop. In the slow loop, memory does not grow.

### Speed

`bench/compare/read.js` reads a file with 1,000,000 rows and 5 columns. Each number is the median of 3 runs on Windows 10 with Node.js 26. Run it with `node bench/compare/read.js all`.

Input from our writer (text in the cells, no shared strings):

| Runner | 100,000 rows | Peak RSS | 1,000,000 rows | Peak RSS |
|---|---|---|---|---|
| `readRows` (this library) | 0.85 s | 70 MB | 7.79 s | 84 MB |
| `exceljs` streaming reader | 3.17 s | 189 MB | 22.13 s | 189 MB |
| `exceljs` `readFile` | 3.70 s | 577 MB | 27.10 s | 3,109 MB |
| SheetJS `readFile` and `sheet_to_json` | 3.88 s | 343 MB | 36.59 s | 1,590 MB |

Input from `exceljs` with shared strings. Each row has 2 different strings, so the file has about 2,000,000 different strings:

| Runner | 100,000 rows | Peak RSS | 1,000,000 rows | Peak RSS |
|---|---|---|---|---|
| `readRows` (this library) | 0.96 s | 77 MB | 7.24 s | 184 MB |
| `exceljs` streaming reader | 3.70 s | 268 MB | 19.22 s | 1,019 MB |
| `exceljs` `readFile` | 4.32 s | 605 MB | 23.80 s | 2,774 MB |
| SheetJS `readFile` and `sheet_to_json` | 3.78 s | 361 MB | 28.54 s | 2,131 MB |

Without shared strings, the peak RSS of `readRows` goes from 70 MB to 84 MB for 10 times more rows. The small change is memory that Node.js frees late. The heap after a garbage collection does not grow: the memory test checks this. With shared strings, the table of different strings grows the peak RSS, as the table above shows. That growth stops at the limit `maxSharedStringBytes`.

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

Four functions convert between `.xlsx` and CSV or JSON, and a fifth converts an `.xls` file to `.xlsx`. They stream. Memory does not grow with the number of rows, each input buffer has a hard limit, and a slow destination slows the source.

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

`xlsxToCsv` and `xlsxToJson` also read `.xls` files. The reader finds the format from the first bytes.

`source` is a file path, a `Buffer`, a `Uint8Array` or a `Readable`. `destination` is a file path or a `Writable`. With a `Writable`, the functions wait for `drain` and then end the stream. On an error, they remove the partial file or destroy the stream with the error. The output opens at the first row. A missing or bad input does not replace an existing output file.

### From .xlsx to CSV

Options: all `readRows` options (`sheet`, `dates`, `dateTimeZone`, `blankRows`, `maxSharedStringBytes`, `maxUncompressedBytes`, `maxSourceBytes`, `maxTextChars`) and these:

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
| `sheetOverflow` | `'error'` | The same as for CSV. |

- The input is UTF-8. A scanner finds each top-level object. `JSON.parse` reads only that object.
- The columns come from the first object, in the order of its text. A later object with a key that the first object does not have causes `ConvertError` with the code `UNKNOWN_KEY` and the object number. Thus no value is lost without a message. When the objects differ, set `objectColumns`, or set `extraKeys: 'ignore'` (CLI: `--extra-keys ignore`).
- A nested object or array becomes JSON text in its cell. A text that starts with `=` is always text.
- The header row is bold and frozen, as for CSV.

### From .xls to .xlsx

`xlsToXlsx` copies the values of one sheet to a new `.xlsx` file. Use it to upgrade old files. It takes the read options `sheet`, `dates`, `dateTimeZone`, `maxSharedStringBytes`, `maxUncompressedBytes`, `maxSourceBytes` and `maxTextChars`. It takes the options `header`, `sheetOverflow`, `sheetName`, `freezeRows` and the layout options of `csvToXlsx`.

- The function copies text, numbers, true/false and dates. It copies no formulas, styles, merged cells, charts or other sheets. A formula gives its saved result.
- An error value such as `#DIV/0!` becomes text.
- A row that is missing in the source stays missing. The row numbers do not change. The new file has no XML for a missing row or an empty cell, so its size follows the number of cells in the source.
- A date before 1900-03-01, and a time without a date, become text such as `1899-12-30 12:00:00`. The writer cannot store them as a date.
- The new sheet has the name of the source sheet, unless you set `sheetName`.
- The first row is the header row. It is bold and frozen. Set `header: false` to turn this off.
- `sheetOverflow: 'newSheet'` works as in `csvToXlsx`. An `.xls` sheet has 65,536 rows, so a sheet is full only when you set a smaller `maxRows`.

### Errors

The functions throw `ConvertError` for bad CSV or JSON, a bad option or an input limit. `error.code` is one of `BAD_OPTION`, `BAD_CSV`, `BAD_JSON`, `BAD_VALUE`, `FIELD_TOO_LONG`, `TOO_MANY_FIELDS`, `RECORD_TOO_LARGE` and `TOO_DEEP`. `error.record` is the number of the CSV record or JSON object. Reading an `.xlsx` file can throw `XlsxReadError`. A full sheet throws `SheetRowLimitError`.

### Memory of the conversions

Each buffer that holds input has a limit:

| What stays in memory | Limit | Error |
|---|---|---|
| A piece of the input | 64 KiB | |
| One CSV field | 32,767 characters | `FIELD_TOO_LONG` (also for an unclosed quote) |
| One CSV record | 16,384 fields, 33,554,432 characters | `TOO_MANY_FIELDS`, `RECORD_TOO_LARGE` |
| The start of a CSV file, for `delimiter: 'auto'` | 64 KiB | The detection uses the 64 KiB that it has |
| One JSON object | 16 MiB (`maxRecordBytes`), 64 levels | `RECORD_TOO_LARGE`, `TOO_DEEP` |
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

The package has a command, `xlsx-tools`. It needs Node.js 18.3 or later. It has no other dependency.

```sh
npx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
xlsx-tools convert orders.csv orders.xlsx
xlsx-tools convert big.xlsx - --to ndjson | head
xlsx-tools convert old.xls new.xlsx
xlsx-tools sheets orders.xlsx
```

- `convert <input> <output>` takes the formats from the extensions: `.xlsx`, `.xls`, `.csv`, `.tsv` (the delimiter is a tab), `.json`, `.ndjson` and `.jsonl`. `-` is standard input or output. Then you must set `--from` or `--to`. You can convert `.xlsx` or `.xls` to CSV or JSON, CSV or JSON to `.xlsx`, and `.xls` to `.xlsx`. The tool finds an `.xlsx` or `.xls` file from its first bytes, so `--from xlsx` also works for an `.xls` file. The tool does not write `.xls` files. CSV to JSON is not supported: convert to `.xlsx` first.
- `sheets <input>` prints one line for each sheet: the index, the name and the state, separated by tabs.
- `--help` and `--version`.

| Option | Meaning |
|---|---|
| `--from <format>`, `--to <format>` | `xlsx`, `xls`, `csv`, `tsv`, `json` or `ndjson`. They replace the extension. `xls` is for input only. |
| `--sheet <name or index>` | The sheet to read. A value of only digits is the name of a sheet that has this name, and an index when there is none. For `.xlsx` output from CSV or JSON, it is the name of the sheet. For `.xls` to `.xlsx`, it is the sheet to read, and the new sheet has the same name. |
| `--delimiter <character>` | Also `tab`, `comma`, `semicolon`, `pipe`, and `auto` for CSV input. |
| `--bom`, `--eol <lf\|crlf>`, `--escape-formulas` | CSV output. |
| `--format <json\|ndjson>`, `--arrays`, `--header-row <number>` | JSON output. |
| `--no-header`, `--no-types`, `--encoding <name>` | CSV input. `--no-header` also turns off the header style for `.xls` to `.xlsx`. |
| `--types` | JSON input: type the text. |
| `--utc`, `--serial-dates` | Dates in UTC. The serial number of a date cell. |
| `--sheet-overflow <error\|new-sheet>` | `.xlsx` output with a full sheet. |
| `--max-uncompressed-bytes <number>` | The limit for the bytes that the reader inflates from an `.xlsx` file, or takes from an `.xls` file. Use it for files from users. |
| `--max-source-bytes <number>` | The limit for the size of the input, also for standard input. Use it for files from users. |
| `--max-text-chars <number>` | The limit for the total text that the reader gives out, in UTF-16 characters. Use it for files from users. |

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
- Background: white.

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
- **Column widths** come from the first 1,000 rows. Change this number with `widthSampleRows`, or set each width with `columnWidths`.
- **16,384 columns in each row.** This is the Excel limit. A `colspan` past the last column stops at the last column. A cell that starts after the last column causes an error.
- **Cell text** stops at 32,767 characters. This is the Excel limit for one cell. The library keeps only these characters while it reads the HTML.
- **65,490 different cell styles in each file.** This is the Excel limit. Each different set of color, font, border, alignment and number format is one style. More styles cause an error, because Excel cannot open the file. Do not make a new color for each row.
- **Number formats** have a maximum of 255 characters.
- **1,048,576 merged cells in each sheet.** The writer keeps each merged cell until the end of the sheet, in 12 bytes. 1,000,000 merged cells use about 21 MB. More merged cells cause an error. Start a new sheet with `addSheet`, or use fewer `colspan` and `rowspan` cells.
- **Formulas** have 8,192 characters at most. **Links** have 255 characters at most. **Dropdown lists** have 255 characters at most. See [Formulas, links and dropdown lists](#formulas-links-and-dropdown-lists).
- **No images or charts.** The reader reads `.xlsx` files and Excel 97-2003 `.xls` files (BIFF8). It does not read older `.xls` files, `.xlsb` files or files with a password. It gives no formula text. The library does not calculate formulas. See [Read files](#read-files) for the limits of the reader.

## Memory

Memory stays flat for any number of rows when you obey these rules:

1. `await` each call. The writer also runs calls in order when you do not use `await`, but then your rows wait in memory.
2. Send rows in pages, for example 1,000 rows for each call. In one call, the writer waits for a slow output after each 256 rows. But all rows of one call, or the HTML of one `writeChunk`, stay in memory until the call is complete.
3. Set `columnWidths` or `columns` for very long text. Without fixed widths, the writer keeps the first 1,000 rows in memory to calculate the widths.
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

Today the library writes `.xlsx` files, reads `.xlsx` and `.xls` files, and converts them to and from CSV and JSON. The next steps add images and charts, with the same flat memory. The full plan is in [`ROADMAP.md`](https://github.com/faber-eng/xlsx-tools/blob/main/ROADMAP.md).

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
        s4["4. Done: .xls reader"] --> s4b["4b. HTML and XML<br/>files named .xls"] --> s5["5. Images"] --> s6["6. Charts"] --> s7["7. Fill templates"]
    end
    p1 --> p2 --> p3

    classDef finished fill:#257de0,stroke:#257de0,color:#ffffff
    classDef planned fill:#ffffff,stroke:#a8a8a8,color:#191919
    class done,s1,s2,s3,s4 finished
    class s4b,s5,s6,s7 planned
    style p1 fill:#f6f6f6,stroke:#c2c2c2
    style p2 fill:#f6f6f6,stroke:#c2c2c2
    style p3 fill:#f6f6f6,stroke:#c2c2c2
```

Not planned: `.xlsb` and other old formats, writing `.xls`, chart types other than bar, line and pie, pivot tables, a formula calculation engine, and the browser.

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
