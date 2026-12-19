# 24: Workbook to JSON

This example converts a sheet to JSON and to NDJSON. It then sends the same data from a small HTTP server. The server converts the file for each request.

```sh
npx ts-node examples/24-workbook-to-json/index.ts
```

Output: `examples/output/24-orders.json` and `examples/output/24-orders.ndjson`

Input: `input/orders.xlsx` has a title row, a header row and three orders. The script `make-input.ts` makes the file with this library.

## What it shows

- **Convert to a file.** `xlsxToJson(source, file, options)` writes one object for each row. It writes one row at a time, so memory use stays flat.
- **Two formats.** `format: 'json'` writes an array. `format: 'ndjson'` writes one object on each line.
- **A header that is not in row 1.** `headerRow: 2` uses row 2 for the keys and skips the title row.
- **Dates.** A date becomes text. `dateTimeZone: 'utc'` gives the same text on all computers.
- **Empty cells.** An empty cell becomes `null`.
- **A stream as destination.** The destination can be an HTTP response. The function waits for `drain`, so a slow client slows the reading.

## Rules

- Set the content type before you call the function. Use `application/json` or `application/x-ndjson`.
- Log the error on the server. Check the file and the sheet before you call the function, as `checkSheet` does, because the function destroys the destination stream when it fails. When this check fails before the first byte, send the status 500 and end the response. When the conversion fails after the program sent the headers, call `response.destroy()`, so the client sees an incomplete response and not a valid but short one. The program does this and tests the case with an unknown sheet.
- Set `sheet` to choose a sheet. The default is the first sheet.

## Check

The files `expected/24-orders.json` and `expected/24-orders.ndjson` have the exact bytes of the output. The program also checks that the HTTP responses have the same text as the files. Run `npm run examples:verify` to compare them.

Previous: [23-formulas-round-trip](../23-formulas-round-trip/README.md). Next: [25-json-to-xlsx](../25-json-to-xlsx/README.md)
