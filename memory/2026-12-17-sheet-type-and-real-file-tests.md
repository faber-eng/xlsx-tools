# Sheet type, the first worksheet, and tests with real files

Date: 2026-12-17. Version 0.24.0.

## Decision

- Each item of `sheets` has a `type`: `'worksheet'`, `'chartsheet'` or `'other'`.
- Without a `sheet` option, the reader reads the first worksheet, not the first sheet.
- `rows()` of a chart sheet causes `UNSUPPORTED`.

## Reason

A test with 850 real files found a workbook that starts with a chart sheet. `readRows`, `readObjects` and the conversions failed for this file, but the file has a worksheet with data. A user cannot see the type of a sheet without the new field.

## Other results of the test

- The reader made empty rows from `<xdr:row>` after `</sheetData>`. Fixed.
- The `.xls` reader stopped when the header declared more MiniFAT sectors than the chain has. It now follows the chain, as POI and calamine do.
- A missing shared strings part is now optional, as the styles part is.
- A small file with one shared string of 1 MB in 12,000 cells reads in less than 0.1 s. The output is 12.6 GB of text, and `maxTextChars` stops it. This is not a denial of service.
- The Go port has the same four problems. Fix them in v0.14.0.
- The corpus is not in the repository. It contains exploit samples.
