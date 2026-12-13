# 09: Read rows

This example writes a file with 100,000 rows and then reads it back in three ways. Memory use stays flat: it does not increase with the number of rows.

```sh
npx ts-node examples/09-read-rows/index.ts
```

Output: `examples/output/09-read-rows.xlsx`

## What it shows

- `readRows(file, { sheet })` gives one `{ number, values }` object for each row. Column A is `values[0]`.
- `readObjects(file)` uses the first row as the keys.
- `openWorkbook(file)` gives the sheet list. `workbook.rows(sheet)` reads one sheet. Call `close()` when you finish.
- A `break` in the loop closes the file.

## Rules

- Use a `for await` loop. Do not collect all rows in an array, because then memory grows with the file.
- A `Date` value has the same date and time as the cell, in your local time zone. Use `dateTimeZone: 'utc'` for UTC.
- The reader holds the shared strings of the file in memory. A limit of 256 MiB applies. See the README for the option `maxSharedStringBytes`.

Previous: [08-formulas-links-lists](../08-formulas-links-lists/README.md)
