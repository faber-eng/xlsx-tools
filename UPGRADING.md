# Upgrade notes

This file tells you what to change when you upgrade. The newest version is first. The full list of changes is in [CHANGELOG.md](https://github.com/faber-eng/xlsx-tools/blob/main/CHANGELOG.md).

## Upgrade from 0.38

**The writer now checks raw cells.** This applies to `writeRows` and `writeHeader` with `{ cells: [...] }`. HTML input does not change.

```js
await writer.writeRows([{ cells: [{ value: 'Name' }, { value: 5 }] }])
```

- A cell must be an object with `value`. `'Name'`, `5` or `null` in place of a cell is a `TypeError`. Before, the text "undefined" was in the file, or the export stopped.
- `{ value: undefined }` and `{}` are empty cells in JavaScript. The TypeScript types did not change. They still ask for a value, so keep `value: row.name ?? null` there.
- A field with a wrong name, such as `{ name: 'A' }`, is a `TypeError` when the cell has no `value`.
- A plain object or an array as the value is JSON text, as in `writeObjects`. For a different text, make it yourself: `{ value: list.join(',') }`.
- `link()` and `image()` are for `writeObjects`. In a raw cell, use the fields `link` and `image`.
- A function or a symbol as the value is a `TypeError`, also in `writeObjects`.

## Upgrade from 0.37

**A duration is now a number of days, not a `Date`.** This applies to a cell with a format such as `[h]:mm`, `[mm]:ss` or `[h]:mm:ss`. 36 hours was the date 1900-01-01 12:00, and now it is `1.5`.

```js
const hours = row.values[2] * 24
```

- If your code uses `getTime()` or `getHours()` on such a cell, use the number.
- If you set `dates: false` only to read durations, you can remove it. Then the real dates of the sheet are `Date` values again.
- A time of day, such as a cell with `h:mm`, is still a `Date`.
- CSV and JSON files get the number also. A conversion to `.xlsx` writes the number without the time format.

**An option with a wrong name is now a `TypeError`.** Before, the library ignored it. An option of a different function is also a wrong name.

If you pass one options object to more than one function, give each function only its own options:

```js
const shared = { dateTimeZone: 'utc' }
await csvToXlsx('in.csv', 'out.xlsx', { ...shared, delimiter: ';' })
await xlsxToCsv('out.xlsx', 'copy.csv', { ...shared, bom: false })
```

- `openWorkbook` and `workbook.rows()` have different options. The limits, `password` and `encoding` belong to `openWorkbook`. `dates`, `types`, `blankRows` and `formulas` belong to `rows()`.
- An option with the value `undefined` is never an error.
- In a chart, the error is a `ChartError` with the code `BAD_OPTION`.
- `readRows`, `readObjects`, `workbook.rows()` and `workbook.objects()` give the error at the first read, as for the other bad options.
- TypeScript finds most of these names when you compile. It does not find them in an object that you make first and pass later.

**`<br>`, `<p>`, `<div>` and `<li>` in a cell of HTML input now start a new line.** The end tags `</p>`, `</div>` and `</li>` also end the line, when more text comes. The HTML reader does the same. A line feed next to a `<br>` in your HTML does not add a second line. To keep the text on one line, use a space in place of the tag.

**Rows with line feeds are higher.** This includes a cell with a line feed in the HTML source. To keep one line in a cell, set `white-space: nowrap` on it. The option `maxRowHeight` limits the height of all rows, also of rows with long text. If a line feed in your HTML source is only for the layout of your code, remove it.

**A date before 1904 in a SpreadsheetML file with the 1904 date system is now a `Date`.** Before, it was a negative number. If your code changes such a number into a date, remove that code. With `dates: false`, you still get the number.

## Upgrade from 0.28

Three limits now have a default, so a very large file that worked before can stop with the code `LIMIT`:

- `maxTextChars`: 1,073,741,824 characters. One example that goes above it is a full sheet (1,048,576 rows) with 20 text columns of 52 characters.
- `maxCells`: 500,000,000 cells. `csvToXlsx` and `jsonToXlsx` have this limit too. The functions that take HTML and the `writeChunk` of a template writer have the same limit with the name `maxHtmlCells`. One example that goes above it is a CSV file with more than 5,000,000 rows and 100 columns.
- `maxOutputBytes`: 4,294,967,296 bytes of CSV or JSON.

If you trust the file, set a higher value, or `Infinity` for no limit. On the command line, use `none`. The text limit and the cell limit count all reads of one open workbook. If you read the same large sheet two times, open the workbook again for the second read. A server that reads files from users sets lower values.

## Upgrade from 0.24

`readRows`, `readObjects`, `workbook.rows()` and `workbook.objects()` now give a `ReadStream`, which has the new method `toArray({ maxRows })`. A `ReadStream` is an `AsyncGenerator`, so your loops do not change. If you implement `XlsxWorkbook` yourself, return a `ReadStream` from `rows()` and `objects()`. To wrap a generator, add a `toArray` method to it.

Date text with `Z` or an offset now gives the UTC date and time in the cell. Before, with `dateTimeZone: 'local'`, the writer changed it to the local time of the computer. If you relied on the local time, convert the text to a `Date` yourself before you write it. `csvToXlsx` and `jsonToXlsx` with `types: true` now make date cells from a date and time with `Z` or an offset. Before, these stayed text. To keep them as text, set `types: false`, or write a text type in the header. The reader with `types: true` does the same for HTML tables and tab-separated text. The `Date` is the UTC date and time of the text, in `dateTimeZone`.

`xlsxToCsv` and `xlsxToJson` now put the name of the worksheet that they read in `sheet` of the result. If a chart sheet comes first, the name was the name of the chart sheet before. A cell style with a `verticalAlign` other than `top`, `center` or `bottom` now throws an `Error`. Check the styles that you build in code. `convert`, `convertToFile`, `convertToBuffer`, `convertStream` and `createStreamProcessor` now use `autoWidth` and `maxColumnWidth`. If you passed these options before, the functions ignored them. Now they take effect.

## Upgrade from 0.23

The writer calculates column widths with new rules. The bytes of the output change for some sheets. These are sheets with wide characters (Chinese, Japanese, Korean, full-width forms, emoji). Other cases are text with line breaks and numbers with a number format. A font size other than 11 and a cell with a `colspan` of 2 or more also change the output. A column can be wider or narrower than in 0.23. A number format such as `#,##0.00` now gets a column that is wide enough, and Excel no longer shows `#####`. A title cell with a `colspan` no longer makes its column wide. To get the old widths, set the widths yourself: `columnWidths` or `columns[].width` write fixed widths, and the writer then calculates nothing. Two new options help: `autoWidth: false` turns the calculation off, and `maxColumnWidth` sets the largest calculated width (50 by default).

`csvToXlsx` with `encoding: 'latin1'` now reads windows-1252, as the reader does. The bytes 0x80 to 0x9F now give the characters that Excel shows (for example the euro sign for 0x80). Before, they gave control characters. The other bytes do not change. For true ISO-8859-1, decode the bytes yourself before you call the function.

A byte order mark now wins over the `encoding` option of `csvToXlsx`. A UTF-8, UTF-16LE or UTF-16BE mark sets the encoding, and the function removes it. Before, `encoding: 'utf8'` (the default) gave broken text for a UTF-16 file with a mark. If you set `encoding` for a file with a mark of another encoding, remove the option or the mark.

`maxUncompressedBytes` counts UTF-16 and multi-byte (Shift_JIS, GBK and so on) HTML and SpreadsheetML files in a new way. The conversion counts the source bytes one time. The pre-pass and each `rows()` call then count the UTF-8 bytes that they read from the temporary file. That file is up to 3 times the source size. A limit of 2 times the source size is not enough for these files. For one open and one full read, the worst case is 7 times. A tab-separated file has no temporary file and counts the source bytes only. UTF-16 files counted this way before.

The reader now knows more encodings. A file in Shift_JIS, EUC-JP, GBK, GB18030, Big5, EUC-KR or a single-byte encoding (for example windows-1250, ISO-8859-2, ISO-8859-15 or KOI8-R) no longer causes `UNSUPPORTED`. If your code catches `UNSUPPORTED` to find such files, change it. The new option `encoding` of the readers, the conversions and the command line sets the encoding. The message of `UNSUPPORTED` for an encoding now lists all the encodings that the reader reads.

## Upgrade from 0.22

A cell without `backgroundColor` now has no fill. Before, the default style filled each cell with white, and Excel did not show its gridlines. Now Excel shows the gridlines. To keep the white fill, set `backgroundColor: '#FFFFFF'` on the cells or in the CSS. `backgroundColor: 'none'` and `backgroundColor: 'transparent'` now give no fill. Before, they gave a black fill.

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
