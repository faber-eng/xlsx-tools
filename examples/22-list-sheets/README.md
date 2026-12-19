# 22: List the sheets of a workbook

This example lists the sheets of a workbook. It then reads one sheet by name and one sheet by index.

```sh
npx ts-node examples/22-list-sheets/index.ts
```

Output: `examples/output/22-sheets.json`

Input: `input/workbook.xlsx` has three sheets: Orders, Customers and Archive. The sheet Archive is hidden. The script `make-input.ts` makes the file with this library.

## What it shows

- **The list.** `openWorkbook(file)` gives the list of sheets before it reads any row. Each entry has `index`, `name`, `state` and `type`.
- **The state.** `state` is `visible`, `hidden` or `veryHidden`. The reader gives hidden sheets too, so your program can skip them.
- **Read by name.** `workbook.rows('Customers')` reads one sheet.
- **Read by index.** `workbook.rows(2)` reads the third sheet. The first sheet has the index 0.
- **Close.** `workbook.close()` releases the file. Put it in a `finally` block.

## Rules

- Only a sheet with the type `worksheet` has rows. A chart sheet has no rows.
- A name that is not in the file throws an `XlsxReadError` with the code `UNKNOWN_SHEET`.
- Without a `sheet` option, `readRows` reads the first sheet.

## Check

The file `expected/22-sheets.json` has the list and the rows. Run `npm run examples:verify` to compare them.

Previous: [21-convert-old-xls](../21-convert-old-xls/README.md). Next: [23-formulas-round-trip](../23-formulas-round-trip/README.md)
