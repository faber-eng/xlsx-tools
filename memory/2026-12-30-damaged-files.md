# Damaged files in the readers

The normal readers do not check the names of end tags. They check the depth one time, at the end of the rows (`</sheetData>` or `</Table>`).

- `markElement` keeps the depth at the start tag. `endMarkedElement` compares it at the end tag. A difference is `BAD_XML`.
- Without this check, a missing or an extra tag could drop a row, and the reader gave no error.
- One comparison for each sheet costs no time that we can measure. A name check for each tag would.
- Fixtures with a prefix, a self-closing element and nested elements are in `test/damaged-files.test.ts`.
