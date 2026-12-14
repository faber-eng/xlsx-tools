# The .xls reader reads BIFF8 with random access and a sort window

**Date:** 2026-12-14 · **Milestone:** 0.18.0

**Context:** Roadmap step 4 adds an `.xls` reader. An `.xls` file is a compound file. Its FAT and directory can be anywhere, often at the end. A reader that loads the file breaks the flat memory rule of the library.

**Decision:**
- D1 The entry point is `openWorkbook`. It finds the format from the first bytes, not from the file name. There is no `readXls`.
- D2 `PK` is `.xlsx`. The compound file magic is `.xls`. Raw BIFF2 to BIFF4 and text that starts with `<` give `UNSUPPORTED`. The message names an HTML table or SpreadsheetML 2003 and says to save as `.xlsx`.
- D3 The reader uses positional reads on one file handle. It keeps the header, the list of FAT sectors (65,536 at most), one FAT sector and one 64 KiB read buffer. The reader drops the directory table (26 bytes for each entry, 65,536 at most) after open.
- D4 A `Readable` goes to a temporary file on disk, with backpressure. The copy has no size limit, as for `.xlsx`.
- D5 BIFF8 only. BIFF5 and older give `UNSUPPORTED`. A password gives `ENCRYPTED`.
- D6 `sheets` lists worksheets, chart sheets and macro sheets in tab order, so indexes match `.xlsx`. `rows()` of a chart or macro sheet gives `UNSUPPORTED`. VBA modules are not listed.
- D7 A sort window holds 1,024 rows at most and 33,554,432 characters of text. A cell for a row that the reader already gave gives `UNSUPPORTED`.
- D8 New error code `BAD_XLS`. Every chain walk uses a visited bitset, so the reader finds each loop exactly.
- D9 `maxUncompressedBytes` is one counter for all bytes that the reader takes from the streams of one open workbook.
- D10 `XlsxWorkbook.format` is `'xlsx'` or `'xls'`.
- D11 `xlsToXlsx` and the command `convert old.xls new.xlsx` copy the values of one sheet. The step is only wiring of reader rows into the writer.

**Measured (Node.js 26, Windows 10, median of 3, SheetJS 0.20.3 written files):**

| Input | Runner | Seconds | Peak RSS (MB) |
|---|---|---|---|
| 1 sheet, 65,536 rows, LABEL text | this library | 0.22 | 58 |
| 1 sheet, 65,536 rows, LABEL text | SheetJS `readFile` | 1.15 | 352 |
| 16 sheets, 1,048,576 rows, LABEL text | this library | 2.94 | 100 |
| 16 sheets, 1,048,576 rows, LABEL text | SheetJS `readFile` | 16.64 | 3,569 |
| 16 sheets, 1,048,576 rows, LABEL text | SheetJS dense | 11.62 | 3,442 |

The memory test reads 262,144 rows with a 48 MB heap. The heap after a garbage collection stays at 7.2 MB (text) and 9.9 MB (65,536 shared strings).

**Why:** Random access keeps memory flat for a format that has no order. The visited bitset costs 1 bit for each sector and finds each loop. A fixed window stops a writer with an odd cell order from growing memory.

**Impact:**
- The per-row text limit cannot be reached in `.xls` (256 cells of 65,535 characters is 16.7 million characters), so the reader has no such check. The reader checks the window total.
- The Go port must use the same limits, codes and message text. Its `date1904` handling must ignore a second `workbookPr` (the npm bug fixed in 0.18.0).
- ROADMAP.md is not updated yet.
