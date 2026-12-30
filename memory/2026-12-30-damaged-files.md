# Damaged files in the readers

The normal readers do not check the names of end tags. An end tag is all text from `</` to `>`, so the scanner takes `<//f>` as an end tag too. They check the depth one time, at the end of the rows (`</sheetData>` or `</Table>`).

- `markElement` keeps the depth at the start tag. `endMarkedElement` compares it at the end tag. A difference is `BAD_XML`.
- Without this check, a missing or an extra tag could drop a row, and the reader gave no error.
- One flag keeps if a row is open. A row start inside a row, a row end without a start and the end of the rows inside a row are errors. A tag with a wrong name keeps the depth correct, so the depth alone does not find it.
- Known limit: a wrong name of a cell or value tag (`<c>`, `</c>`, `<v>`) loses that value, and the reader gives no error. A check for each cell costs time in each file, so there is none.
- Known limit: a cell between two rows or before the first row has no row. The reader ignores it and gives no error. A valid file cannot have it.
- An `extLst` in a row or in a cell can hold any element, also a `row` of another namespace. The reader skips it to its end tag and counts nested ones.
- The scan stops at the end of the rows. The reader reads the rest only for the CRC-32. A fault after the rows gives no error, because all rows are correct.
- Fixtures with a prefix, a self-closing element and nested elements are in `test/damaged-files.test.ts`.
- Before, the scan stopped only at the end of the block. The result of a fault after the rows then depended on the size of the sheet.
