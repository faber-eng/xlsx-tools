# 10: Convert CSV and JSON

This example writes a CSV file with 100,000 rows. It converts the file to `.xlsx`, and then back to CSV and to NDJSON, and back to `.xlsx`. Memory use stays flat: it does not increase with the number of rows.

```sh
npx ts-node examples/10-convert-csv/index.ts
```

Output: `examples/output/10-convert-csv.xlsx` and four more files with the prefix `10-`.

## What it shows

- `csvToXlsx(source, destination, options)` reads CSV in pieces of 64 KiB and writes the `.xlsx` file as it reads. The first record is the header: bold and frozen. Numbers and dates get types, and text such as `007` stays text.
- `xlsxToCsv` and `xlsxToJson` write one row at a time. `bom: true` makes Excel open the CSV as UTF-8. `format: 'ndjson'` writes one object on each line.
- `jsonToXlsx` reads an array of objects or NDJSON.
- A `ConvertError` has a `code` and the number of the record where the problem is.

## Rules

- The source is a file path, a `Buffer` or a `Readable`. The destination is a file path or a `Writable`. With a `Writable`, the function waits for `drain`, so a slow destination slows the reading.
- Do not read the whole input into a string first. Give the file path or a stream.
- One CSV field has 32,767 characters at most. A record has 16,384 fields at most.
- For a full sheet, use `sheetOverflow: 'newSheet'`. The default is an error.

Previous: [09-read-rows](../09-read-rows/README.md). Next: [11-images](../11-images/README.md)
