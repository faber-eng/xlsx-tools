# The reader holds one block of rows and a few limited tables

**Date:** 2026-12-14 · **Milestone:** 0.15.0

**Context:** A reader must not grow with the number of rows. A few things stay in memory for the whole sheet. These are the shared strings (cells point into them), one flag for each cell style, the sheet list and the zip directory.

**Decision:**
- The reader never reads a whole sheet. It inflates the zip entry in blocks of 64 KiB. A small XML scanner keeps only a token that is not complete at the end of a block. A token over 1,048,576 characters is an error. A row has 16,384 cells at most, and 33,554,432 characters of text at most. Without the text limit, 16,384 cells of 1 MiB each make 16 GiB in one row. The Go port found this gap.
- The shared strings are in a packed table. The text is in joined chunks of about 65,536 characters. Each string has a 4 byte offset and a 2 byte chunk number. The limit `maxSharedStringBytes` (default 268,435,456) counts 2 bytes for each character and 6 bytes for each string. Past the limit, the reader throws an `XlsxReadError` that names the option.
- One byte for each `cellXfs` entry says if the style is a date. The limit is 1,000,000 styles and 65,536 custom number formats.
- The zip directory has 20,000 entries at most. A workbook has 4,096 sheets at most and a relationships part has 8,192 relationships at most.
- A zip entry that inflates past its declared size stops with an error. The reader reads the sizes from the central directory, not from the local headers.
- The reader copies a `Readable` source to a temporary file with backpressure. It removes the file at the end, on `break`, and on error. This uses disk, not memory.
- The reader stops at `</sheetData>`. It does not inflate the rest of the sheet part.

**Measured (1,000,000 different strings, Node.js 26, Windows 10, `process.memoryUsage().heapUsed` after `gc`):**

| Store | Strings of about 60 characters | Strings of 7 characters |
|---|---|---|
| An array with one JS string for each entry | 71 MB | 33 MB |
| The packed table (chosen) | 50 MB | 13 MB |

The packed table is 30% smaller for long strings and 2.6 times smaller for short strings. A lookup takes the same time (5,000,000 lookups: 0.60 s packed, 0.77 s array, for long strings). The numbers are lower than the limit, because V8 keeps Latin-1 text in 1 byte for each character. The limit counts 2 bytes, so it holds for any text. 20,000 zip entries use 2.3 MB.

**Why:** The principle for this library is that a measured size, a hard limit and a clear error come with everything that stays in memory. The packed table is smaller, and it makes no extra object for each string.

**Impact:**
- A caller that keeps a long string from a row keeps its 64K-character chunk alive. The chunk is small and the number of chunks has a limit.
- The Go version must use the same limits and error messages.
