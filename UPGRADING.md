# Upgrade notes

This file tells you what to change when you upgrade. The newest version is first. The full list of changes is in [CHANGELOG.md](https://github.com/faber-eng/xlsx-tools/blob/main/CHANGELOG.md).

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
