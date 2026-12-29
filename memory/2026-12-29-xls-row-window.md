# The row window of the .xls reader drops its rows in groups

`XlsSheetRows` keeps up to 1,024 rows to sort them. An index marks the first row of the window. After 1,024 flushed rows, one `splice` removes them together.

**Why:** Before, the reader called `shift()` on three arrays for each row. Usually V8 cuts the start of the array, and that is cheap. But sometimes it moves all elements, for each row. The same export then had two levels of processor time, and the level changed from run to run.

**How to apply:** Do not call `shift()` or `splice(0, 1)` for each row on an array that can have more than some tens of entries. Use an index, and remove the used entries together. Set a used entry to an empty value at once, so its memory is free. A file from Excel has blocks of 32 rows, so its window stays small.
