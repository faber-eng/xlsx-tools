# The reader opens HTML, SpreadsheetML and tab-separated text with own bounded parsers

**Date:** 2026-12-14 · **Milestone:** 0.19.0

**Context:** Roadmap step 4b. Many bank, ERP and SAP programs save a report with the name `.xls`. The file is an HTML table, a SpreadsheetML 2003 file or tab-separated text. Users send these files to servers. The reader must read them with flat memory and must not trust them: memory bugs in a reader are security bugs.

**Decision:**
- D1 `openWorkbook` reads three more formats: `'html'`, `'spreadsheetml'` and `'tsv'`. The format comes from the bytes, never from the name. `WorkbookFormat` has the new values.
- D2 Encodings are UTF-8, UTF-16 (little-endian and big-endian) and windows-1252. The labels `iso-8859-1`, `latin1` and `us-ascii` mean windows-1252, as in browsers. Another encoding and UTF-32 cause `UNSUPPORTED`. A byte order mark wins over a declaration. HTML without a declaration is UTF-8 when the first 65,536 bytes are valid UTF-8, else windows-1252. XML without a declaration is UTF-8. An invalid UTF-8 byte becomes U+FFFD.
- D3 One sheet for each `<table>` (`Table1`, `Table2`, and so on). A nested table is its own sheet, and the outer cell has only its own text. The owner chose this over one sheet with all tables, because a header table would break `readObjects`.
- D4 HTML and tab-separated cells get types by default, with the rules of the writer option `detectNumbers` and the Excel hints `x:num`, `x:str`, `x:bool`, `x:err` and `mso-number-format`. `types: false` gives text. A leading zero and more than 11 digits stay text, so an account number is safe. `dd/mm/yyyy` stays text, because it is not clear.
- D5 Tab-separated text opens. Comma-separated and semicolon-separated text with an `.xls` name fails with `UNSUPPORTED` and a hint for `csvToXlsx`. A guess would give wrong columns for a file that is not a table.
- D6 `<br>` is a line feed in the same cell. Excel starts a new row for a plain `<br>`, but a report that holds an address in one cell is more usual.
- D7 The HTML reader is an own tokenizer, not an HTML5 tree builder and not `htmlparser2`. `htmlparser2` keeps an unfinished token in an unbounded buffer. An unclosed attribute value grows to the file size. It also decodes the full HTML5 entity table and cannot pause inside a block. The writer keeps `htmlparser2`. The tokenizer keeps at most one tag that has attributes to read (1,048,576 characters). It keeps a tag name (256 characters) and 32 characters of a reference. It skips every other tag, a comment, a declaration, a `<script>`, a `<style>` and a `data:` URI in constant memory.
- D8 No DOCTYPE and no entity in SpreadsheetML: the XML scanner fails with `BAD_XML` at `<!DOCTYPE`, before it reads a declaration. There is no entity table, so a billion laughs file has nothing to expand. In HTML the DOCTYPE ends at its first `>`, a named reference comes from one table of 143 names, and each reference expands one time. No module of the parsers imports `fs`, `http`, `net` or `child_process`, and the reader never opens a link, an image, a style sheet or a frame. A test counts the connections to a local server and the files that the reader opens.
- D9 A pre-pass reads the file one time at open and records the byte range of each sheet. For SpreadsheetML it also records the date system and the date styles, and it skips the content of each `Table` with a fast search. For HTML it records the `<table>` ranges and the number formats of the CSS classes. `rows(k)` reads only the range of sheet `k`. The ranges of SpreadsheetML do not overlap (a `Worksheet` in a `Worksheet` is not a sheet). The ranges of HTML nest 16 levels at most, so reading all tables reads each byte 17 times at most. Tests count the bytes.
- D10 The parsers work on a latin1 view of the bytes, so each character index is a byte offset. The tokenizer decodes text and attribute values (UTF-8 or windows-1252) only when a handler takes them. It holds back an incomplete UTF-8 sequence at the end of a block. UTF-16 HTML and XML go through one pass to a temporary UTF-8 file. Tab-separated text decodes UTF-16 directly, because it needs no offsets.
- D11 `maxUncompressedBytes` counts the bytes that the reader reads from the file, in all passes. `maxSourceBytes` and `maxTextChars` work as before.
- D12 No new error code. `BAD_XML` is for SpreadsheetML that is not valid. `LIMIT` is for a limit. `UNSUPPORTED` is for an encoding, a frame set and comma-separated text. `BAD_VALUE` is for a bad number. `NOT_ZIP` is for a file that is not a workbook.
- D13 Every reader that makes rows has a queue with a budget of 1,048,576 cell slots (`MAX_QUEUED_CELLS`). When the queue is full, the parser pauses inside the block, and `rows()` gives the rows out before it continues. The `.xlsx` reader uses the same queue. It had no such budget (see below).
- D14 The main page of an Excel "Web Page" save has frames and has no data. The reader fails with `UNSUPPORTED` and names `sheet001.htm`. The file `sheet001.htm` has no `x:num` attributes and has the display text of the cells (`15/03/2021`, `1.2346E+12`).
- D15 The row, column and span rules for HTML are the rules of a browser in a small form. `colspan` stops at 1,000 and `rowspan` at 65,534. A `rowspan` costs one array of 16,384 integers for the sheet (`coveredUntil`), not an entry for each row.
- D16 The time to give out a row follows the number of slots: a row with a cell in column 16,384 has 16,384 slots. This is true for all formats, and the queue pause makes it safe for memory. The option `maxCells` (CLI `--max-cells`) is the hard cap. A wrapper around the workbook adds the length of each row that it gives out, across all `rows()` calls, and throws `LIMIT` past the limit. It costs one add for each row, and it costs nothing when you do not set the option. The default is no limit, as for `maxSourceBytes` and `maxTextChars`. A review found a hostile HTML file of 180 KB. It has 17 cells with `rowspan` 65,534 over columns 1 to 16,383, and 20,000 rows of `<tr><td>1`. It makes 328 million slots in 5 s.
- D17 A file can end inside a construct that hides the rest of the file. The constructs are a comment, a declaration, a `<script>` or `<style>` element, a `<plaintext>` element and a quoted attribute value. In this case the reader fails with `BAD_XML`. Before, the reader dropped the rest without a sign, and the memory tests expected one row. An unclosed `<td>`, `<tr>` or `<table>` closes by itself, as in a browser. No new code, as in D12.
- D18 The reader skips the hidden last row that Excel writes under `<![if supportMisalignedColumns]>`: a `<tr>` with `height=0` and `display:none` and only empty cells. A hidden row with data stays.

**Bugs that the work found and fixed:**
- The `.xlsx` reader queued all rows of one block of 64 KiB. A row with one cell in column `XFD` (35 bytes) has 16,384 slots, so one block made about 30 million slots. A test with 20,000 such rows stopped with "out of memory" at a 48 MB heap limit before the fix. Without a limit, a file of 900 KB with 200,000 such rows made a heap of 940 MB (236 MB after a garbage collection). After the fix, the heap stays under the limit. The test is `a sheet of far-right cells keeps the row queue under the cell budget`.
- The HTML cell text builder read the last character of the growing text for each white space. V8 flattens a joined string when you read it, so a cell of 800,000 characters with 400,000 spaces took 54 s (quadratic). The builder now keeps a flag. The same cell takes 18 ms. A review found this one, not the fuzz test, because the cells of the fuzz files are short.
- Two more quadratic traps had a different cause. One was a search for `;` from each `&`. The other was a search for `:` in each declaration of a `style` attribute. Each search is now bounded. Tests with 500,000 ampersands and 1,000,000 semicolons run in less than 150 ms.
- The `.xlsx` reader kept sheet names and relationship attributes without a limit (up to 1 MiB each, for 4,096 sheets and 8,192 relationships). Now a sheet name has 1,024 characters and a relationship attribute has 4,096 characters at most.
- The XML scanner accepted a numeric reference to a surrogate and any depth of nesting. Now it fails with `BAD_XML` and `LIMIT` (256 levels). The first fix refused all surrogate references, and a valid pair (`&#xD83D;&#xDE00;`, written by some programs for an emoji) broke `.xlsx` files. Now a high and a low reference together make one character, and only a lone surrogate fails.
- The depth counter of the XML scanner went below zero for an end tag with no start tag. So 5,000 end tags at the start gave a base of -5,000, and the limit of 256 levels did not work. Now such an end tag fails with `BAD_XML`.
- The skip search of the SpreadsheetML pre-pass ended a `Table` at a `</Table>` inside a quoted attribute value. The row reader did not. Now both read quotes in a start tag in the same way.

**Measured (Node.js 26, Windows 10, median of 3, 1,048,576 rows of 10 cells):**

| Format | Runner | Seconds | Peak RSS (MB) |
|---|---|---|---|
| SpreadsheetML, 596.6 MB | this library | 13.87 | 101 |
| SpreadsheetML, 596.6 MB | SheetJS `readFile` and dense | failed: string over 512 MB | |
| HTML, 217.2 MB | this library | 12.61 | 73 |
| HTML, 217.2 MB | SheetJS `readFile` | failed: too many properties | |
| HTML, 217.2 MB | SheetJS dense | 29.79 | 2,283 |
| SpreadsheetML, 262,144 rows | this library | 3.59 | 73 |
| SpreadsheetML, 262,144 rows | SheetJS `readFile`, dense | 11.43, 7.06 | 913, 753 |
| HTML, 262,144 rows | this library | 3.27 | 73 |
| HTML, 262,144 rows | SheetJS `readFile`, dense | 11.30, 7.48 | 812, 648 |

The pre-pass at open costs 13% of a full read for SpreadsheetML and 26% for HTML (262,144 rows). This is under the limit of 35% that we set before. The tokenizer and the cell text builder are the largest parts of the HTML read. The XML scanner is the largest part of the SpreadsheetML read.

The memory tests read 262,144 rows with a 48 MB heap limit. The heap after a garbage collection stays at the same size from the first sample to the last. Other tests use a 32 MB heap limit. They read 1,000,000 tiny cells in 100,000 rows, a 50 MB `data:` URI, an unclosed comment, `<script>` or `<style>` of 40 MB and 100,000 nested `<div>` tags. The fuzz test ran 50,000 mutants of 23 seed files with a fixed seed in 98 s. All mutants ended with a clean read or an `XlsxReadError`. The largest heap growth was 37 MB. No mutant took 2 s.

**Why:** A hostile file must cost memory and time that follow its size, not its structure. Own parsers with a bounded buffer for each token, one table for references, and a budget for the row queue give this. The pre-pass and the byte ranges keep a file with many sheets linear.

**Impact:**
- The Go port (v0.9.0) must use the same limits, codes and message text, and the same 143 names. It must refuse a surrogate reference in XML (Go made a replacement character before). It must decode invalid UTF-8 with the same count of U+FFFD as `Buffer.toString('utf8')` (the WHATWG maximal subpart). The conformance test must run the fixtures in `test/fixtures/read/text/` with the option sets `{}`, `{ types: false }`, `{ dates: false }`, `{ dateTimeZone: 'utc' }` and `{ blankRows: true }`.
- Go must check `sheetrows.go` for the padding of the `.xlsx` row queue.
- Go must add `MaxCells` with the same message. It must also add these rules. The pair rule for surrogates. The end tag rule. The quote rule in the skip search. The `BAD_XML` error for an unclosed construct in HTML. The spacer row rule.
- A reader of text must not read the last character of a growing string in a loop.
- ROADMAP.md is not updated yet.
