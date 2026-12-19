# 21: Convert an old .xls file

This example reads a binary `.xls` file (Excel 97 to 2003) and converts it to `.xlsx`.

```sh
npx ts-node examples/21-convert-old-xls/index.ts
```

Output: `examples/output/21-new.xlsx`

Input: `input/old.xls` has one sheet with four rows. Use any `.xls` file in your own program. The script `make-input.ts` made this small file with the test helper of this repository.

## What it shows

- **The format.** `openWorkbook(file)` gives `workbook.format`. For this file, the value is `xls`.
- **Read the old file.** `workbook.rows()` reads an `.xls` file in the same way as an `.xlsx` file. The program opens the file once, for the format and for the rows. Dates come as `Date` values.
- **Convert.** `xlsToXlsx(source, destination)` writes a new `.xlsx` file. It copies one sheet, with the sheet name and the values. The header row gets a bold style.
- **Read the new file.** The rows of the new file have the same values.

## Rules

- A file with a password is not readable. The reader throws an `XlsxReadError` with the code `ENCRYPTED`.
- `xlsToXlsx` copies values only. It does not copy formulas, styles, merged cells, charts or the other sheets. Set `sheet` to choose the sheet.
- Use `dateTimeZone: 'utc'` when the program runs on different computers.

## Check

The file `expected/21-new.xlsx.json` has the cell values of the new file. Run `npm run examples:verify` to compare them.

Previous: [20-read-bank-export](../20-read-bank-export/README.md). Next: [22-list-sheets](../22-list-sheets/README.md)
