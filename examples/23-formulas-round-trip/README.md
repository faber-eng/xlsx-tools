# 23: Formulas round trip

This example reads a quote template with formulas, changes the inputs and writes a new file. The new file keeps the formulas. A second file has formulas that are not safe. The program keeps only the formulas that are on an allowlist, and replaces the other formulas with their saved results. The program copies the first sheet only.

```sh
npx ts-node examples/23-formulas-round-trip/index.ts
```

Output: `examples/output/23-quote.xlsx` and `examples/output/23-untrusted-copy.xlsx`

Input: `input/template.xlsx` is a quote with line totals, a tax column and a total row. `input/untrusted.xlsx` has these formulas: `WEBSERVICE`, `HYPERLINK`, `IMAGE`, `RTD`, a DDE command, a path on a network share, links to other files and a sheet that the program did not write. It has an empty row and three formulas that are safe. The script `make-input.ts` makes both files with this library.

## What it shows

- **Read formulas.** `readRows(file, { formulas: true })` gives a `FormulaValue` for each formula cell. It has `formula`, `result` and, for an array formula, `array`.
- **Change the inputs.** The program sets new quantities and prices. It then makes a new `FormulaValue` with the new result. The writer does not calculate formulas.
- **Write formulas.** A `FormulaValue` in a cell value writes the formula and its result.
- **Check formulas with an allowlist.** `isAllowed` accepts a formula only when all these rules are true: it has only simple characters (no `|`, `[`, `\`, `'` or `"`). Each function name is in the list `SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `IF`, `AND`, `OR`, `NOT` and `ABS`. Each sheet reference uses the sheet `Quote`, which the program wrote.
- **Empty rows.** `blankRows: true` gives the rows that are missing in the file as empty rows. The row numbers have no gaps, so the references of the formulas stay correct. The writer gets `skipRows` for an empty row.
- **Column names.** `cellName` converts a column index to letters, also after column Z (`AA`, `AB`).
- **Remove a formula.** The program writes `value.result` as a plain value. The file keeps the result and loses the formula.

## Rules

- Check each formula of a file that you do not trust, before you write it again. This example shows an allowlist. It is not a complete defence. Make the list as short as your data allows, and test it with your own files.
- Set limits when you read a file that you do not trust. The program sets `maxSourceBytes`, `maxUncompressedBytes`, `maxCells` and `maxTextChars`. Without limits, a small file can use a large amount of memory.
- The program copies the first sheet only. Other sheets, defined names, styles and merged cells are not copied.
- The conversions `xlsxToCsv`, `xlsxToJson` and `xlsToXlsx` never read formulas, so they are safe for such files.
- A CSV file from data that you do not trust can start a formula in a spreadsheet program. Set `escapeFormulas: true` in `xlsxToCsv`. The default of that option is false.
- The `result` is the value that the last program saved. Excel calculates the formulas again when a person opens the file.

## Check

The files `expected/23-quote.xlsx.json` and `expected/23-untrusted-copy.xlsx.json` have the cell values, with the formulas. Run `npm run examples:verify` to compare them.

Previous: [22-list-sheets](../22-list-sheets/README.md). Next: [24-workbook-to-json](../24-workbook-to-json/README.md)
