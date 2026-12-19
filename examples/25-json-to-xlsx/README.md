# 25: JSON to .xlsx

This example converts a JSON array and an NDJSON file to `.xlsx` files. It then shows two errors that the conversion reports.

```sh
npx ts-node examples/25-json-to-xlsx/index.ts
```

Output: `examples/output/25-orders.xlsx`, `examples/output/25-events.xlsx` and `examples/output/25-errors.json`

Input: `input/orders.json` is an array of three orders. `input/events.ndjson` has three events. A person wrote both files by hand.

## What it shows

- **Columns.** `objectColumns` sets the header text, the type and the format of each column. The columns follow this list, not the keys of the first object.
- **A key that is missing.** The third order has no `total`. The cell is empty.
- **A key that is not in the columns.** The first order has a `note` key. The list of columns does not have this key, so the conversion ignores it.
- **NDJSON.** `format: 'ndjson'` reads one object on each line.
- **Types from text.** `types: true` makes numbers and dates from text. A time that ends in `Z` becomes a UTC date and time.
- **Extra keys.** Without `objectColumns`, a key that the first object does not have is an error. `extraKeys: 'ignore'` skips it.
- **Errors.** A `ConvertError` has a `code` and the number of the object. The example catches `UNKNOWN_KEY` and `TOO_DEEP`.

## Rules

- The source is a file path, a `Buffer` or a `Readable`. The conversion reads it in pieces.
- Nested objects can have 64 levels at most.
- After an error, no partial output file stays on the disk.

## Check

The files `expected/25-orders.xlsx.json` and `expected/25-events.xlsx.json` have the cell values. The file `expected/25-errors.json` has the errors. Run `npm run examples:verify` to compare them.

Previous: [24-workbook-to-json](../24-workbook-to-json/README.md). Next: [26-stop-export-on-timeout](../26-stop-export-on-timeout/README.md)
