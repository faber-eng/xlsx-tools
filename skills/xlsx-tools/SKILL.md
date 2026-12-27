---
name: xlsx-tools
description: Export data or HTML tables to styled Excel (.xlsx) files with @faber-eng/xlsx-tools. Use when code makes an .xlsx file from database rows, API data or an HTML table. Use it also for large exports with low memory.
---

# Export Excel files with @faber-eng/xlsx-tools

The library converts HTML table rows to a styled `.xlsx` file. It streams the file, so memory stays flat for any number of rows.

## Choose the API

| Case | Use |
|---|---|
| A small table that is already one HTML string | `convert(html, path)` or `convertToBuffer(html)` |
| Rows from a database or an API, any size | `createXlsxWriter(pathOrWritable)` with `html` |
| Old code that uses `createStreamProcessor` | Keep it. It works. Use `createXlsxWriter` for new code. |

## The pattern for database rows

```ts
import { createXlsxWriter, html } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter(output)
try {
    await writer.writeHeader(html`
        <tr style="background-color:#007bff; color:#ffffff; font-weight:bold">
            <th>ID</th><th>Customer</th><th>Amount</th>
        </tr>`)

    for await (const page of readPages()) {
        let rowsHtml = ''
        for (const row of page) {
            rowsHtml += html`<tr><td>${row.id}</td><td>${row.customer}</td><td>${row.amount}</td></tr>`
        }
        await writer.writeChunk(rowsHtml)
    }

    await writer.end()
} catch (error) {
    await writer.abort(error as Error)
    throw error
}
```

## Rules

1. **Always use `html` for values from data.** It escapes `&`, `<`, `>`, `"` and `'`. Do not put data in a plain template string.
2. **Always `await` each write.** The promise waits for a slow output. Without `await`, the calls run in order, but pages collect in memory. Keep each call to about 1,000 rows. Keep the number of different colors and formats low: more than 65,490 different styles cause an error.
3. **Read one page at a time.** Do not load all rows into one array. Use keyset pagination: `WHERE id > $cursor ORDER BY id LIMIT $n`.
4. **Call `abort(error)` on an error.** An old file at the path does not change. A stream gets the error. The reader of the stream gets the error, so an upload does not keep a partial file.
5. **Use `for` loops and add to one string.** Do not use `page.map(...).join('')`. It makes one more array for each page.
6. **Write the header one time, before the data.**

## Numbers and dates

Values are text by default. Declare the type in the header, so `SUM`, sorting and date filters work:

```ts
await writer.writeHeader(html`<tr>
    <th>Item</th>
    <th data-type="number" data-format="#,##0.00">Amount</th>
    <th data-type="date" data-format="dd mmm yyyy">Date</th>
    <th data-type="boolean">Paid</th>
</tr>`)
```

- Types: `number`, `date`, `datetime`, `boolean`, `text`. The `<th>` type applies to the column. A `<td>` type applies to that cell only.
- Put the raw value in the cell, or in `data-value` when the text has a format: `<td data-value="1299.5">$1,299.50</td>`.
- Dates as ISO 8601 text: `2026-12-05` or `2026-12-05T14:30:00Z`.
- Booleans: `html` gives an empty string for `false`. Write `${paid ? 'yes' : 'no'}`.
- Text that does not match the type stays text. Use `data-type="text"` for IDs with leading zeros.
- In an attribute, write `"` as `&quot;`: `data-format="&quot;Rp&quot; #,##0"`.
- `detectNumbers: true` converts plain number text in body cells without a declared type. Off by default.

## More than one sheet

```ts
await writer.addSheet('Summary', { position: 0 })
await writer.writeHeader(summaryHeaderHtml)
await writer.writeChunk(summaryRowsHtml)
```

- `addSheet` completes the open sheet. You cannot go back to it. Write each sheet completely, then the next.
- `addSheet(name, { state })` takes `'visible'` (default), `'hidden'` or `'veryHidden'`, and `createXlsxWriter` takes `sheetState` for the first sheet. At least one sheet must stay visible, or `end()` throws an `Error`. The reader gives the same values in `sheets[].state`.
- `position: 0` makes the tab first. Write the summary last and calculate its totals while you write the data rows.
- Call `writeHeader` again on each new sheet.
- Sheet names must be different. Upper case and lower case letters count as the same.
- To go past 1,048,576 rows, check `writer.remainingRows` before each page and call `addSheet` when the page does not fit.

## Outputs

- File: `createXlsxWriter('/path/report.xlsx')`.
- HTTP: set `Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet` and `Content-Disposition`, then `createXlsxWriter(response)`. Do not set `Content-Length`. Do all checks before the first write.
- Amazon S3: give a `PassThrough` to `createXlsxWriter`, and the same `PassThrough` as `Body` to `Upload` from `@aws-sdk/lib-storage`. On an error, call `upload.abort()` too.
- `end()` waits until the reader takes all the data. If the upload fails, the reader stops and `end()` does not resolve. Catch the upload error and call `writer.abort(error)`.

## Sheet layout

- `freezeRows: 1` keeps the header on the screen. Use the number of header rows.
- `autoFilter: true` adds filter buttons to the last header row.
- `columns: [{ width: 40, wrap: false, verticalAlign: 'top' }]` sets each column from column A. Use `wrap: false` for long links, so that they do not make the row higher.
- With widths in `columns` or `columnWidths`, the row height comes from the column width and the line breaks. `maxRowHeight: 120` stops very high rows.
- Without fixed widths, the writer calculates each column width from the content. A wide character (Chinese, Japanese, Korean) counts 2. A text with line breaks counts its longest line. A number counts the text of its number format. A cell with a `colspan` of 2 or more does not count. The width is 10 to 50 characters. `maxColumnWidth: 30` sets the largest width. `autoWidth: false` calculates nothing and holds back no rows, so the first rows reach the output at once.
- Use the same options in `addSheet` for a new sheet.
- A `Buffer` holds the full file. Use it only for small files.
- To protect a sheet from changes by accident: `protection: true`, or `protection: { password, allow: { sort: true, autoFilter: true } }`, in `createXlsxWriter`, `addSheet`, `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx`. Unlock cells with `style: { locked: false }`, `columns: [{ locked: false }]` or `data-locked="false"`. It is not security: to protect the content, use `password`. Excel sorts only unlocked cells. No protection of the workbook structure, no protected ranges, no hidden formulas.
- Conditional formats: `conditionalFormats: [{ type: 'cellValue', range: 'C2:C', operator: 'greaterThan', value: 1000, style: { color: '#9c0006' } }]` in the same functions. Types: `cellValue`, `colorScale` (`min`, `mid`, `max`) and `dataBar` (`color`). `C2:C` ends at the last row. Colors are hex only. Never put text from a stranger into `{ formula }`. No icon sets, formula rules or text rules.
- Rich text in a cell: `richText([{ text: 'Pay before ' }, { text: 'Friday', bold: true }])` as a value in `writeRows`, `writeObjects`, `writeHeader` or a template area. For HTML tags such as `<b>`, `<i>`, `<sub>` and `<span style="color:red">`, set `richText: true`. 1,024 runs in a cell at most. No font name in a run. The reader gives the plain text.
- Comments (notes) on a cell: `comment(42, { text: 'Check this value', author: 'Ann', width: 240, height: 120, visible: false })` as a value in `writeRows`, `writeObjects` or `writeHeader`. In HTML: `data-comment`, `data-comment-author`, `data-comment-width`, `data-comment-height`. 65,536 comments in a workbook at most. A template takes no comment. The reader does not read comments.

## Styles

- `style` on `<tr>`, `<th>` and `<td>`. A cell style has priority over the row style.
- CSS: `background-color`, `color`, `font-size` (px), `font-weight`, `text-align`, `border`, `border-color`, `border-style`, `white-space` (`nowrap`), `vertical-align`.
- Classes: `text-left`, `text-center`, `text-right`, `bold`, `font-bold`, `font-normal`, `border-none`.
- Defaults: Calibri 11, centered, wrapped text, thin borders, no fill (Excel shows its gridlines). `background-color: none` or `transparent` also gives no fill.

## Formulas, links, lists and objects

- Formula: `<td data-formula="SUM(B2:B10)">saved result</td>` or `{ value, formula }`. Excel calculates it on load. Maximum 8,192 characters.
- Link: `<a href>` in a cell, or `{ value: 'text', link: 'https://...' }`. It is a `HYPERLINK` formula. Maximum 255 characters. Only http, https, mailto, ftp, file and `#Sheet!A1`. A cell cannot have `link` and `formula`.
- Dropdown list: `<th data-list="Open,Closed">` or `{ value: 'Status', list: ['Open', 'Closed'] }` in a header cell. Maximum 255 characters, no commas in items. For items on a sheet: `listFormula: "'Units'!$A$2:$A$40"` (header cell or `ObjectColumn`). For a template with no data rows, add `listLastRow: 1048576`.
- Objects: `await writer.writeObjects(rows, [{ key, header?, type?, format?, style?, list? }])`. Without columns, the keys of the first object are the columns. The first call of a sheet writes the header.
- Formula and link values in objects: use `formula('SUM(C2:C9)')` and `link(url, 'text')`. Never pass a plain object from user data as a formula: a plain object becomes JSON text.

## Merged cells

- `colspan` and `rowspan` become merged cells.
- A `rowspan` can continue into the next `writeChunk`. Keep the group state (for example the current order ID) outside the page loop.
- You must know the size of a group before its first row. Get it in SQL, for example `COUNT(*) OVER (PARTITION BY order_id)`.
- A sheet has 1,048,576 merged cells at most. Each uses 12 bytes until the sheet ends. Use `addSheet` for more.

## Limits

- Maximum 1,048,576 rows in each sheet, with the header. Past the limit, the writer throws `SheetRowLimitError`. Set `expectedRows` to fail before the first write. Use `addSheet` to continue in a new sheet.
- Column widths come from the first 1,000 rows (`widthSampleRows`), at most 131,072 cells or 1,048,576 characters. To set each width, use `columnWidths: [8, 40]` in `createXlsxWriter` or `addSheet`. The unit is characters, as in Excel.
- A row with no cells is not written. For an empty row, write one empty cell.
- The library writes `.xlsx` files. It reads `.xlsx` files, Excel 97-2003 `.xls` files, `.ods` files (LibreOffice), and the HTML tables, SpreadsheetML 2003 files and tab-separated text that programs save with an `.xls` name. It does not write `.xls` or `.ods` files. It does not calculate formulas: use `data-formula` and Excel calculates them, or calculate totals in the loop or in SQL.

## Read files

```ts
import { readRows, readObjects, openWorkbook, XlsxReadError } from '@faber-eng/xlsx-tools'

for await (const row of readRows('in.xlsx', { sheet: 'Orders' })) {
    row.number   // the Excel row number, from 1
    row.values   // string | number | boolean | Date | null, index 0 is column A
}
for await (const order of readObjects('in.xlsx')) { /* keys from the header row */ }
```

- `source` is a file path, a `Buffer`, a `Uint8Array` or a `Readable`. The reader copies a `Readable` to a temporary file on disk, with no size limit unless you set `maxSourceBytes`. It removes the file at the end, on `break` and on error.
- The reader finds the format from the first bytes, not from the file name. `openWorkbook(source).format` is `'xlsx'`, `'xls'`, `'ods'`, `'html'`, `'spreadsheetml'` or `'tsv'`.
- Use `for await` for a large sheet. `readRows(...).toArray({ maxRows })` and `readObjects(...).toArray({ maxRows })` collect a small sheet in an array. The whole sheet stays in memory. `maxRows` is 100,000 by default, from 1 to 1,048,576. Past it, the reader closes the source and throws `XlsxReadError` with the code `LIMIT`. `workbook.rows()` and `workbook.objects()` have `toArray` too. For a small lookup sheet and a large data sheet, open the workbook one time. Put the small sheet in a `Map` with `toArray()`. Then stream the large sheet.
- `openWorkbook(source)` gives `sheets` (`name`, `index`, `state`, `type`), `rows(sheet?)`, `objects(sheet?)` and `close()`. Call `close()` in `finally`.
- Options: `sheet` (name or index, default the first), `formulas` (default false, see below), `dates` (default true), `dateTimeZone` (`'local'` by default, `'utc'`), `blankRows` (default false), `types` (default true, see below) and `maxSharedStringBytes` (default 256 MiB). `readObjects` also takes `headerRow`.
- Set `maxSourceBytes`, `maxUncompressedBytes`, `maxTextChars` and `maxCells` for files from users. `maxSourceBytes` limits the size of the source. A `Readable` goes to a temporary file, and the copy stops at the limit with `LIMIT`. The default is no limit.
- `maxUncompressedBytes` limits the inflated bytes of all zip entries together. For `.xls` it limits the bytes that the reader takes from the file streams. For HTML, SpreadsheetML and tab-separated files it limits the bytes that the reader reads from the file, in all passes. A UTF-16 or multi-byte HTML or SpreadsheetML source counts its bytes once for the conversion. The later passes count the UTF-8 bytes of the temporary file, which is up to 3 times the source size. For such files, set the limit to 7 times the source size or more. The default is no limit.
- `maxTextChars` limits the total text that the workbook gives out, in UTF-16 code units, across all `rows()` calls. A shared string that many cells use counts for each cell. Past the limit the reader throws `LIMIT`. The default is 1 GiB (1,073,741,824). `Infinity` sets no limit. Example for a server: `{ maxSourceBytes: 50 * 1024 * 1024, maxUncompressedBytes: 500 * 1024 * 1024, maxTextChars: 200 * 1024 * 1024, maxCells: 10_000_000 }`, and `maxOutputBytes: 1024 * 1024 * 1024` for CSV and JSON output.
- `maxCells` limits the cell slots that the workbook gives out, across all `rows()` calls, for all formats. A row has one slot for each column up to its last cell, so one cell in column XFD is 16,384 slots. A row without a cell counts as one slot, so blank rows count too. Past the limit the reader throws `LIMIT`. The default is 500,000,000. `Infinity` sets no limit. The command option is `--max-cells`.
- `maxOutputBytes` (`xlsxToCsv`, `xlsxToJson`) limits the bytes that the function writes. The default is 4 GiB. The command option is `--max-output-bytes`. Each `--max-...` limit option takes `none`.
- `csvToXlsx` and `jsonToXlsx` have `maxCells` too (default 500,000,000). The functions that take HTML, `createXlsxWriter` and the `createWriter` of a template have `maxHtmlCells` (default 500,000,000) for the cells that HTML input makes. These limits count the cells with `colspan`, `rowspan` and padding. `maxHtmlCells` does not count `writeRows` and `writeObjects`. Past a limit the writers throw `WorkbookLimitError` (code `LIMIT`). At the default, `csvToXlsx` and `jsonToXlsx` can use some minutes of CPU time, so set a lower value on a server.
- An HTML file that ends inside a comment, a `<script>` or `<style>` element, a `<plaintext>` element or a quoted attribute value fails with `BAD_XML`.
- A formula cell gives its saved result. For the formula text, see "Read formulas" below.
- A row has no trailing empty cells. `readObjects` skips rows with no value, and names an empty header with the column letter and a duplicate header `name_2`.
- Limits throw `XlsxReadError` (`error.code`). They are 1,048,576 characters for one XML token, 1,000,000 cell styles, 20,000 zip entries and 4,096 sheets. A row has 16,384 cells and 33,554,432 characters of text at most. The shared string table has its own size limit.
- A file with a password: give `{ password }` to `openWorkbook`, `readRows`, `readObjects`, `xlsxToCsv`, `xlsxToJson` or `openTemplate`. `xlsToXlsx` takes `{ sourcePassword }`, and `password` is an error there. It opens encrypted `.xlsx` (AES) and `.xls` (RC4). Without the option the error is `ENCRYPTED`, and a wrong password gives `WRONG_PASSWORD`. The password of the source never goes to the output. Command line: `--password-file <file>` or `XLSX_TOOLS_PASSWORD`, never an argument. `.ods` files with a password do not open.
- To make a file with a password: `createXlsxWriter(path, { password })`. The conversions and `createWriter` of a template take `password`, and `xlsToXlsx` takes `outputPassword`. Check first that the password is there, because `undefined` makes a plain file. A stream gets its first byte only in `end()`. Command line: `--output-password-file <file>` or `XLSX_TOOLS_OUTPUT_PASSWORD`.
- A duration is a number of days, in each file format: a cell with `[h]:mm` and 36 hours gives `1.5`, so hours are the value times 24. A time of day (`h:mm`) and a date give a `Date`. Do not set `dates: false` for durations, because then real dates are numbers too.
- An option with a wrong name is a `TypeError` that lists the right names. Give the options of `openWorkbook` (limits, `password`, `encoding`) to `openWorkbook`, and the options of `rows()` (`dates`, `formulas`, `blankRows`) to `rows()`.
- `.ods` files give the results of formulas, not the formulas. Call `close()` on a workbook from `openWorkbook`, because an `.ods` file with many sheets can use a temporary file.
- `.xls` files are BIFF8 only (Excel 97-2003). A sheet has 65,536 rows and 256 columns at most. A damaged file causes `BAD_XLS`.
- These files cause `UNSUPPORTED`: Excel 5.0 and 95 files, Excel 2.x to 4.x files and UTF-32 text. XML files that are not SpreadsheetML and HTML pages with no table also cause it. Text in `iso-2022-jp`, UTF-32 or any encoding that is not in the next list also causes it. The reader reads UTF-8, UTF-16, Shift_JIS, EUC-JP, GBK, GB18030, Big5 and EUC-KR. It reads all WHATWG single-byte encodings too, for example windows-1250 to windows-1258, ISO-8859-2 to -16 and KOI8-R. For a tab-separated file in one of the legacy encodings, set the `encoding` option (`readRows(path, { encoding: 'shift_jis' })`). The order is: byte order mark, `encoding`, `<meta charset>` or XML declaration, sniff. A byte that cannot be decoded becomes U+FFFD. A label that the reader does not know is a `TypeError`. The command line option is `--encoding <label>`. So does comma-separated text. Tell the user to save the file as `.xlsx`. For comma-separated text, use `csvToXlsx`.
- HTML: each `<table>` is one sheet (`Table1`, `Table2`, ...). A table in a cell is its own sheet. `colspan` and `rowspan` give `null` cells. `<br>` is a line feed in the same cell. White space and `&nbsp;` collapse. An empty cell is `null`. The reader never loads an external file. The main file of an Excel "Web Page" has frames and causes `UNSUPPORTED`. Read `sheet001.htm` in the folder next to it.
- SpreadsheetML: one sheet for each `Worksheet`, with its state. The rows are the same as for the same workbook saved as `.xlsx`. A DOCTYPE or an entity declaration causes `BAD_XML`.
- Tab-separated text: one sheet, `Sheet1`. Comma-separated text does not open.
- Types for HTML and tab-separated text: with `types: true` (the default) the reader gives a number for plain numbers (up to 11 digits, no leading zero). It gives a boolean for `TRUE` and `FALSE` and a `Date` for ISO dates. `007`, `1.234,56`, `12%` and `15/03/2021` stay text. The Excel attributes `x:num`, `x:str`, `x:bool` and `x:err` and the CSS property `mso-number-format` win over these rules. Set `types: false` for all text.
- A chart sheet or a macro sheet is in `sheets`, but `rows()` of it causes `UNSUPPORTED`. Its `type` is `'chartsheet'` or `'other'`. Read only the sheets with `type === 'worksheet'`. Without a `sheet` option, the reader reads the first worksheet. A cell for a row that the reader already gave causes `UNSUPPORTED`. The reader sorts a window of 1,024 rows.

## Read formulas

```ts
import { readRows, FormulaValue } from '@faber-eng/xlsx-tools'

for await (const row of readRows('in.xlsx', { formulas: true })) {
    for (let column = 0; column < row.values.length; column++) {
        const value = row.values[column]
        if (value instanceof FormulaValue) console.log(value.formula, value.result, value.array)
    }
}
```

- With `formulas: true`, a formula cell is a `FormulaValue` with `formula` (A1, no leading `=`), `result` (the saved value, `null` when none) and `array` (the range, for an array formula only). The row type is `CellValue | FormulaValue`. With no option, the type and the output do not change.
- `.xlsx` and SpreadsheetML give formulas. `.xls`, `.ods`, HTML and tab-separated text accept the option and give plain values. A data table cell gives its result.
- The reader makes the text of each shared formula for its own cell. A reference with `$` does not move.
- Limits: 8,192 characters in `.xlsx`, 32,768 in SpreadsheetML (also for the converted A1 text), 65,536 shared masters and 32 MiB of shared data. The text counts against `maxTextChars`. A shared formula with no master, a bad `ref` or a bad array range cause `BAD_VALUE`. A shifted shared formula over 8,192 characters causes `LIMIT`. The reader gives rows in blocks of 4,194,304 characters of text at most. A limit causes `LIMIT`.
- Write back: `writeRows` and `writeObjects` accept a `FormulaValue` and write a live formula with its result. An array formula needs `array`: a cell or a range such as `C2:C4`, with the formula in its top left cell. A range has 1,048,576 cells at most. Ranges cannot overlap, and no formula can be inside a range. Write the other cells of the range yourself, as plain values. A cell cannot have a `FormulaValue` and `formula`.
- A formula that you read and write again is live. Excel runs it when a user opens the new file (`WEBSERVICE`, `HYPERLINK`, external references). For a file you do not trust, check `value.formula` first, or write `value.result` as a plain value.
- `xlsxToCsv`, `xlsxToJson`, `xlsToXlsx` and the command line tool keep only the results.

## Convert files

```ts
import { xlsxToCsv, xlsxToJson, csvToXlsx, jsonToXlsx, xlsToXlsx, ConvertError } from '@faber-eng/xlsx-tools'

await xlsxToCsv('in.xlsx', 'out.csv', { sheet: 'Orders', bom: true })   // returns { rows, sheet }
await xlsxToJson('in.xlsx', response, { format: 'ndjson' })              // or 'json', rows: 'arrays'
await csvToXlsx(request, 'out.xlsx', { sheetOverflow: 'newSheet' })      // returns the writer result
await jsonToXlsx('in.ndjson', 'out.xlsx')
await xlsToXlsx('old.xls', 'new.xlsx')                                   // values of one sheet only. Also for HTML, XML and text with an .xls name
```

- `source` is a file path, a `Buffer`, a `Uint8Array` or a `Readable`. `destination` is a file path or a `Writable`. Give a path or a stream. Do not read the input into one string first.
- The functions stream. Memory stays flat. A slow `Writable` slows the reading. On an error, an old file at the path does not change, and a stream gets the error.
- CSV to `.xlsx`: `delimiter` (`'auto'` by default), `encoding` (a WHATWG label such as `'shift_jis'`, `'gb2312'`, `'euc-kr'`, `'windows-1251'` or `'iso-8859-2'`, or `'utf8'`, `'latin1'` (windows-1252) or `'utf16le'`), `header` (bold and frozen), `types` (numbers, dates, `TRUE` and `FALSE`). Text such as `007`, long digit strings and `+5` stays text, `skipEmptyLines`. A byte order mark wins over `encoding`. A bad label is `BAD_OPTION`. A text that starts with `=` is always text.
- JSON to `.xlsx`: an array of objects or NDJSON (`format: 'auto'`). The columns come from the first object, in text order. A later object with a new key causes `UNKNOWN_KEY`. Use `objectColumns` or `extraKeys: 'ignore'` when the objects differ. `types` is false by default.
- `.xlsx` to CSV: `delimiter`, `eol`, `bom`, `escapeFormulas` (use it when people open the CSV in a spreadsheet program and the text comes from users), and the reader options. Each row has its own number of fields. A date is `YYYY-MM-DD` or `YYYY-MM-DD HH:MM:SS`.
- Limits throw `ConvertError` (`error.code`, `error.record`): 32,767 characters in a CSV field, 16,384 fields in a record, 16 MiB for a JSON object (`maxRecordBytes`), 64 levels of JSON nesting. A full sheet throws `SheetRowLimitError`, or with `sheetOverflow: 'newSheet'` the output continues on `Sheet1 (2)`.
- `.xls` to `.xlsx`: `xlsToXlsx` copies the values of one sheet (`sheet`, `sheetName`, `header`, `sheetOverflow`). It copies no formulas, styles or other sheets. `xlsxToCsv` and `xlsxToJson` also read `.xls` and `.ods` files.
- Command line: `xlsx-tools convert in.xlsx out.csv`, `xlsx-tools convert old.xls new.xlsx`, `xlsx-tools convert big.xlsx - --to ndjson`, `xlsx-tools sheets in.xlsx`. Exit codes: 0 done, 1 conversion error, 2 usage error.

## Write CSV

```ts
import { createCsvWriter } from '@faber-eng/xlsx-tools'

const writer = createCsvWriter('out.csv')                 // or a Writable. Options: delimiter, bom, escapeFormulas, lineEnding, dateTimeZone
await writer.addRow(['ID', 'Name'])
for (const customer of customers) await writer.addRow([customer.id, customer.name])
const { rows, bytes } = await writer.end()
```

- `await` each call. Memory stays flat, and a slow output slows your loop.
- Values: `string`, `number`, `bigint`, `boolean`, `Date`, `null`, `undefined`. The text is the same as in `xlsxToCsv`.
- Defaults: UTF-8 byte order mark, CRLF, comma, `escapeFormulas: true`. A text that starts with `=`, `+`, `-`, `@`, a tab or a CR gets a `'`. Numbers are not changed.
- A row has 16,384 fields at most (`ConvertError` `TOO_MANY_FIELDS`). A bad option is `BAD_OPTION`. After `end()`, `abort()` or an error, each call rejects, and an old file at the path does not change.

## Pictures

```ts
import { createXlsxWriter, image } from '@faber-eng/xlsx-tools'

await writer.addImage('logo.png', { cell: 'F1', alt: 'Logo' })
await writer.writeObjects([{ name: 'Chair', photo: image('chair.jpg', { height: 60 }) }])
```

- PNG, JPEG and GIF. The source is a path, bytes, a `Readable` or a `data:` URI. In HTML, an `<img src="data:...">` in a cell works. Other `src` values need the `resolveImage(src)` option. The writer never opens a file or the network for an HTML `src`.
- The writer skips a bad image and counts it in `result.skippedImages`. `onImageError: 'error'` throws `ImageError`. The limits are `maxImageBytes`, `maxImages`, `maxImageFiles` and `maxImageTotalBytes`. A workbook limit always throws.
- Image bytes go to a temporary file in `tempDir`. Memory stays flat.

## Charts

```ts
await writer.writeObjects(sales, [{ key: 'month', header: 'Month' }, { key: 'revenue', header: 'Revenue', type: 'number' }])
await writer.addChart({ type: 'column', cell: 'F2', categories: 'A', series: [{ values: 'B' }], title: 'Revenue' })
await writer.addSheet('Summary', { position: 0 })
await writer.addChart({ type: 'pie', cell: 'A1', dataSheet: 'Sheet1', categories: 'A', series: [{ values: 'B' }], dataLabels: 'percent' })
```

- Types: `column`, `bar` (each `grouping: 'clustered'` or `'stacked'`), `line` (`markers`) and `pie` (exactly one series, `dataLabels: 'percent'`).
- `values` and `categories` are a column letter (`'B'`, all data rows), a range of one column or one row (`'B2:B13'`, capital letters, no sheet name) or `{ key }` of a `writeObjects` column.
- The data sheet (`dataSheet`, default the open sheet) must be open or already complete. Write the data sheet first, then add the summary sheet with the charts.
- The series name is the header cell. `name` and `color: '#RRGGBB'` replace the defaults.
- The file has no cached values. Excel, LibreOffice and Google Sheets show the chart. macOS Quick Look and Numbers show an empty chart.
- A bad option, range or sheet throws `ChartError` (`BAD_RANGE`, `BAD_SHEET`, `BAD_OPTION`, `TOO_MANY_SERIES`, `TOO_MANY_CHARTS`). The limits are 255 series, 64 charts on a sheet and 4,096 in a workbook. Memory stays flat. The error stops the writer. An old file at the path does not change, and each later call fails. A key is ambiguous when it is in two columns, or when a different key is in its column. Use a column letter then.

## More

- README: https://github.com/faber-eng/xlsx-tools#readme
- Examples: https://github.com/faber-eng/xlsx-tools/tree/main/examples
