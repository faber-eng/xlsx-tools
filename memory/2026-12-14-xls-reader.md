# The .xls reader reads BIFF8 with random access and a sort window

**Date:** 2026-12-14 · **Milestone:** 0.18.0

**Context:** Roadmap step 4 adds an `.xls` reader. An `.xls` file is a compound file. Its FAT and directory can be anywhere, often at the end. A reader that loads the file breaks the flat memory rule of the library.

**Decision:**
- D1 The entry point is `openWorkbook`. It finds the format from the first bytes, not from the file name. There is no `readXls`.
- D2 `PK` is `.xlsx`. The compound file magic is `.xls`. Raw BIFF2 to BIFF4 and text that starts with `<` give `UNSUPPORTED`. The message names an HTML table or SpreadsheetML 2003 and says to save as `.xlsx`.
- D3 The reader uses positional reads on one file handle. It keeps the header, the list of FAT sectors (65,536 at most), the FAT and one 64 KiB read buffer. The reader drops the directory table (26 bytes for each entry, 65,536 at most) after open.
- D4 A `Readable` goes to a temporary file on disk, with backpressure. The copy has no size limit by default, as for `.xlsx`. The option `maxSourceBytes` (and `--max-source-bytes`) stops the copy with `LIMIT`. A server must set it.
- D5 BIFF8 only. BIFF5 and older give `UNSUPPORTED`. Step 9 added files with a password, see `2026-12-25-passwords.md`.
- D6 `sheets` lists worksheets, chart sheets and macro sheets in tab order, so indexes match `.xlsx`. `rows()` of a chart or macro sheet gives `UNSUPPORTED`. VBA modules are not listed.
- D7 A sort window holds 1,024 rows at most and 33,554,432 characters of text. A cell for a row that the reader already gave gives `UNSUPPORTED`.
- D8 New error code `BAD_XLS`. Every chain walk uses a visited bitset, so the reader finds each loop exactly.
- D9 `maxUncompressedBytes` is one counter for all bytes that the reader takes from the streams of one open workbook.
- D10 `XlsxWorkbook.format` is `'xlsx'` or `'xls'`.
- D12 The reader walks each chain one time. A chain walk builds a `Uint32Array` of sectors, with the visited bitset as the only other table. The array has at most one entry for each sector of the file. The reader keeps the sector list of the Workbook stream. It also keeps the MiniFAT sector list while it reads the mini stream, and the 4 KiB mini stream. A seek to a sheet offset is an array index. The reader never walks a chain from its start for each mini sector, sheet or `rows()` call. A security review found 94.7 s for a 21.9 MB file with a jumping root chain, and a quadratic cost for 4,096 sheets.
- D13 The FAT stays in memory when it is 8 MiB or less (a file of 1 GiB or less with 512-byte sectors). A bigger FAT uses one cached sector, and a chain walk then reads at most one sector for each step. Both are linear. Tests count the reads for both modes. There is no separate step counter. The visited bitset limits each chain to the sector count of the file.
- D14 A damaged chain in the Workbook stream fails at the first read of a sheet, not at the damaged sector. This is stricter than before and costs no rows of a valid file.
- D15 Each sheet has a byte range in the Workbook stream. At open, the reader checks that the sheet offsets are distinct, inside the stream and after the end of the workbook globals. It fails with `BAD_XLS` and names the sheets. The end of a range is the start of the next sheet in offset order, or the end of the stream. A sheet that runs past its end fails with `BAD_XLS`. The ranges do not overlap, so a read of all sheets reads each byte one time at most. This holds also for chart and macro sheets. Before 0.18.1, 4,096 sheets with the same offset made the reader read the same data 4,096 times. The Excel and SheetJS fixtures have distinct offsets in tab order, so they read the same as before.
- D16 `maxTextChars` (and `--max-text-chars`) limits the text that the workbook gives out. It is one counter for all `rows()` calls of one open workbook. It adds the `length` (UTF-16 code units) of each text cell when the reader builds the cell, so it costs one add for each text cell. A shared string that many cells use counts for each cell, because the output grows for each cell. The default is no limit, as for `maxSourceBytes`. A server must set it. `maxUncompressedBytes` counts stream bytes only. It cannot stop 64,000 cells that point to one string of 32,767 characters (2.1 billion characters from 1 MB). The same applies to `.xlsx`.
- D17 When `xlsToXlsx` starts a new sheet, it drops the rest of the gap of skipped rows. The next row goes to the top of the new sheet. Before, the gap counted against each new sheet. A file with a cell in row 1 and a cell in row 65,536 and `maxRows: 2` made about 65,535 sheets.
- D11 `xlsToXlsx` and the command `convert old.xls new.xlsx` copy the values of one sheet. The step is only wiring of reader rows into the writer. A missing row has no XML (`RowInput.skipRows`), and an empty cell has no XML (`RowInput.sparse`), so the output size follows the cells that exist. The first version padded a sheet with one cell in row 65,536 to 65,535 rows of 256 cells (367 MB of XML).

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
- The Go port must apply D15 with the same message text.
- The `maxUncompressedBytes` counter does not count the reads for chain walks. The chain walks are linear in the file size, so a limit on the file size (`maxSourceBytes`) bounds them.
- The per-row text limit cannot be reached in `.xls` (256 cells of 65,535 characters is 16.7 million characters), so the reader has no such check. The reader checks the window total.
- The Go port must use the same limits, codes and message text. Its `date1904` handling must ignore a second `workbookPr` (the npm bug fixed in 0.18.0).
- The Go port must add the same text counter (D16) and the same gap rule (D17), with the same message text.
- ROADMAP.md is not updated yet.
