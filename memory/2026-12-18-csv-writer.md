# CSV writer and ISO years 0 to 99

Date: 2026-12-18. Version 0.26.0.

## Decision

- `createCsvWriter(output, options?)` streams rows to a file path or a `Writable`. It opens the output at once, like `createXlsxWriter`. It uses `CsvFieldWriter` of `xlsxToCsv`, so a value has the same text in both.
- `escapeFormulas` is on by default in the writer, because the caller writes data that people open in a spreadsheet program. It is off by default in `xlsxToCsv`, because that function copies a file. The rule and the name are the same in both.
- `bom` is on by default in the writer. The default of `lineEnding` is CRLF. `lineEnding` is the name of the writer. `xlsxToCsv` keeps its name `eol`.
- `NaN` and `Infinity` are the text `NaN` and `Infinity`, as `String(number)` gives. The xlsx writer also writes them as text. An invalid `Date` is an empty field.
- A row has 16,384 fields at most. A longer row is `ConvertError` `TOO_MANY_FIELDS`. A field has no length limit, because the writer never holds more than one row and 64 KiB of text.
- An error stops the writer. It removed the partial file until 0.30.0. Now an old file does not change: see [2026-12-23-keep-output.md](2026-12-23-keep-output.md). Each later call rejects with `The writer is closed`.
- `parseIsoDate` of the reader keeps the exact year of a date before 1900, also of the years 0 to 99. The writer and the conversions keep such a date as text. A time that does not exist, such as `25:00`, stays text. `24:00:00` is the start of the next day (ISO 8601).

## Reason

- `Date.UTC` maps the years 0 to 99 to 1900 to 1999. The reader gave a wrong date for `0050-06-01`. A `Date` can hold these dates, so the reader gives them. Excel cannot, so the writer writes text.

## Go port

- Same defaults, limits and messages. The message of the field limit: `Row N has more than 16384 fields. Excel cannot show more columns.`
- The Go reader must give the same dates as the npm reader.
