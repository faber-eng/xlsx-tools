# 19: Import a spreadsheet as objects

This example reads a stock file and checks each row. It collects the rows in batches for a database insert. A second file has a bad value, and the import stops with the row number.

```sh
npx ts-node examples/19-import-objects/index.ts
```

Output: `examples/output/19-import-result.json`

Input: `input/stock.xlsx` has 20 rows. `input/stock-bad.xlsx` has an empty row 4, and the quantity in row 7 is text. The script `make-input.ts` makes both files with this library.

## What it shows

- **One object for each row.** The program reads the rows with `readRows`. It uses the first row with a value as the keys, and skips empty rows. A cell gives a string, a number, a boolean or a `Date`. `readObjects` does the same, but it does not give the row number.
- **Check each value.** `toRecord` tests the type of each cell. A wrong value throws a `RowError` with `row.number`, the row number in the sheet. The number is correct also when the sheet has empty rows.
- **Batches.** The program collects 8 rows and then inserts them. The memory use stays flat for a big file. The example uses 8 rows to keep the output short. Use 500 or 1000 rows in an application.
- **Dates in UTC.** `dateTimeZone: 'utc'` gives the same date on all computers.

## Rules

- Replace `StockTable.insertBatch` with a transaction on your database.
- Put the whole import in one transaction when the import must be all or nothing. In this example, the rows of earlier batches stay in the table.
- Do not read all rows into one array first.
- For a file from a user, set `maxSourceBytes`, `maxUncompressedBytes`, `maxCells` and `maxTextChars`. The program sets all four.

## Check

The file `expected/19-import-result.json` has the inserted rows and the error message. Run `npm run examples:verify` to compare them.

Previous: [18-xlsx-to-buffer](../18-xlsx-to-buffer/README.md). Next: [20-read-bank-export](../20-read-bank-export/README.md)
