# 17: Split data across sheets

This example writes 25 orders. A sheet holds 10 data rows at most, so the writer uses three sheets. The sheet limit in this example is small, to show the method.

```sh
npx ts-node examples/17-split-across-sheets/index.ts
```

Output: `examples/output/17-orders.xlsx`

## What it shows

- **A row limit.** `maxRows: 11` sets a small limit. The real limit of Excel is 1,048,576 rows in a sheet. This is also the default.
- **A check at the start.** `expectedRows` makes the writer stop before it writes data when the rows do not fit.
- **Rows that remain.** `writer.remainingRows` tells how many rows the open sheet can still hold. The loop writes that many data rows, less one row for the header.
- **A new sheet.** `addSheet('Orders 2')` closes the sheet and opens the next one. Each sheet has its own header.

## Rules

- Without a split, a full sheet is an error: `SheetRowLimitError`.
- Count the header row in the limit. A sheet with 11 rows holds 10 data rows.
- For CSV and JSON conversions, `sheetOverflow: 'newSheet'` does this work for you.

## Check

The file `expected/17-orders.xlsx.json` has the cell values of the three sheets. Run `npm run examples:verify` to compare them.

Previous: [16-order-form-with-lists](../16-order-form-with-lists/README.md). Next: [18-xlsx-to-buffer](../18-xlsx-to-buffer/README.md)
