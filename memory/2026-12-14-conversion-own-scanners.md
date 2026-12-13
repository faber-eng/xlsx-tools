# Conversion uses own CSV and JSON scanners and safe defaults

**Date:** 2026-12-14 · **Milestone:** 0.17.0

**Context:** Step 3 converts `.xlsx` to and from CSV and JSON. The rules of this library: memory does not grow with the number of rows. Each input buffer has a hard limit and a clear error. A slow destination slows the source.

**Decision:**
- **Own scanners, no new dependency.** The CSV parser (`src/csv-parser.ts`) is a pull parser: `feed` gets 64 KiB of text and `next` gives one record. It keeps only the current field and the current record. The JSON scanner (`src/json-scanner.ts`) works on bytes, finds the end of each top-level object by counting braces outside strings, and runs `JSON.parse` on that object only.
- **Each buffer has a limit.** One CSV field: 32,767 characters (an Excel cell, so an unclosed quote fails here with a clear message). One record: 16,384 fields and 33,554,432 characters, as the reader. The start of a file for delimiter detection: 64 KiB. One JSON object: 16 MiB of bytes (`maxRecordBytes`) and 64 levels. The text that waits for the destination: about 64 KiB. All of these throw `ConvertError` with a `code` and the record number.
- **Backpressure is end to end.** The code pulls the input with `for await`. The output waits for `drain` after 64 KiB (`TextOutput`) or uses the writer, which waits after 256 rows. The memory test stops the destination for 400 ms. It checks that the source makes at most 2,000 more rows.
- **The output opens at the first row.** A missing or bad input does not replace an existing output file.
- **Defaults.** `escapeFormulas` is off: it changes the data, and most users want the data as it is. `sheetOverflow` is `'error'`, as the writer decision for the sheet row limit. `types` is on for CSV and off for JSON, because JSON has its own types. A date is `YYYY-MM-DD`, or `YYYY-MM-DD HH:MM:SS` with `.mmm` only when the milliseconds are not zero, in `dateTimeZone`. The CSV line end is CRLF (RFC 4180). A CSV row has its own number of fields, because a look-ahead for the widest row would need memory.
- **Typing from CSV text** uses the `detectNumbers` rules of the writer (so `007`, more than 11 digits, `+5` and `1e5` stay text). A cell gets a date type only for `YYYY-MM-DD` and `YYYY-MM-DD HH:MM[:SS[.mmm]]`. Only `TRUE` and `FALSE` are booleans. JSON with `types: true` decides the date type for each column from the first object.
- **The keys of JSON output keep the header order.** The code writes the text from the key list, because a JavaScript object moves integer-like keys first. For JSON input, the order of the first object comes from its text, for the same reason. The reader function `keyedRows` gives the header keys one time. `readObjects` uses it too.

**Measured (Node.js 26, Windows 10, 200,000 rows, `--max-old-space-size=48`):** the heap after a full `gc` stays at 6 to 8 MB from the first sample to the last. This is true in all 4 directions, with a fast and a slow destination.

**Why:** A conversion that holds rows has the same problem as the libraries that this one replaces. A read of the whole file to find a delimiter has it too.

**Impact:**
- The Go version must use the same limits, defaults and error codes.
- A change of a limit needs a new test in `test/convert-csv.test.ts` or `test/convert-json.test.ts`.
