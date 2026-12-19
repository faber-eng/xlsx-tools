# 23: Formulas round trip

This example reads a quote template with formulas, changes the inputs and writes a new file. The new file keeps the formulas. A second file has formulas that are not safe. The program replaces these formulas with their saved results.

```sh
npx ts-node examples/23-formulas-round-trip/index.ts
```

Output: `examples/output/23-quote.xlsx` and `examples/output/23-untrusted-copy.xlsx`

Input: `input/template.xlsx` is a quote with line totals, a tax column and a total row. `input/untrusted.xlsx` has formulas such as `WEBSERVICE` and an external reference. The script `make-input.ts` makes both files with this library.

## What it shows

- **Read formulas.** `readRows(file, { formulas: true })` gives a `FormulaValue` for each formula cell. It has `formula`, `result` and, for an array formula, `array`.
- **Change the inputs.** The program sets new quantities and prices. It then makes a new `FormulaValue` with the new result. The writer does not calculate formulas.
- **Write formulas.** A `FormulaValue` in a cell value writes the formula and its result.
- **Check formulas.** `isRisky` finds functions such as `WEBSERVICE` and `HYPERLINK`, and references to other files.
- **Remove a formula.** The program writes `value.result` as a plain value. The file keeps the result and loses the formula.

## Rules

- Check each formula of a file that you do not trust, before you write it again.
- The conversions `xlsxToCsv`, `xlsxToJson` and `xlsToXlsx` never read formulas, so they are safe for such files.
- The `result` is the value that the last program saved. Excel calculates the formulas again when a person opens the file.

## Check

The files `expected/23-quote.xlsx.json` and `expected/23-untrusted-copy.xlsx.json` have the cell values, with the formulas. Run `npm run examples:verify` to compare them.

Previous: [22-list-sheets](../22-list-sheets/README.md). Next: [24-workbook-to-json](../24-workbook-to-json/README.md)
