# Roadmap

The goal: read, write and convert large spreadsheet files with flat memory, in Node.js, Bun and Go.

These are plans, not promises. There are no dates. Each step must pass the same tests as the writer. These are a benchmark against SheetJS and `exceljs`, a memory test with bad input, and the same output in Node.js and Go.

```mermaid
flowchart TB
    subgraph p1["Phase 1: generate large Excel files"]
        direction LR
        done["Done<br/>Streaming writer, styles,<br/>sheets, types, Go version"] --> s1["1. Done: export gaps<br/>Formulas, links,<br/>dropdowns, objects"]
    end
    subgraph p2["Phase 2: read, write and convert"]
        direction LR
        s2["2. Done: streaming<br/>.xlsx reader"] --> s3["3. Done: CSV and JSON<br/>conversion, CLI"]
    end
    subgraph p3["Phase 3: sheet processing and generation"]
        direction LR
        s4["4. Done: .xls reader"] --> s4b["4b. Done: HTML and XML<br/>files named .xls"] --> s5["5. Done: images"] --> s6["6. Done: charts"] --> s6b["6b. Done: read formulas"] --> s6c["6c. Done: column width,<br/>input encodings"] --> s7["7. Done: fill templates"]
        s7 --> s8["8. Done: read .ods"] --> s9a["9. Done: read and write<br/>files with a password"] --> s9b["9. Done: sheet protection"] --> s9c["9. Done: conditional formats"] --> s9d["9. Done: rich text"] --> s9["9. Done: comments"] --> sp["Done: speed pass,<br/>API review"] --> s10["1.0.0"]
    end
    p1 --> p2 --> p3

    classDef finished fill:#257de0,stroke:#257de0,color:#ffffff
    classDef planned fill:#ffffff,stroke:#a8a8a8,color:#191919
    class done,s1,s2,s3,s4,s4b,s5,s6,s6b,s6c,s7,s8,s9a,s9b,s9c,s9d,s9,sp finished
    class s10 planned
    style p1 fill:#f6f6f6,stroke:#c2c2c2
    style p2 fill:#f6f6f6,stroke:#c2c2c2
    style p3 fill:#f6f6f6,stroke:#c2c2c2
```

## Done

- [x] A streaming `.xlsx` writer. 1,000,000 rows in 7.4 s with 122 MB of memory.
- [x] Styles from CSS, merged cells from `colspan` and `rowspan`.
- [x] More than one sheet, numbers and dates, column widths, frozen rows and filters.
- [x] Safe memory use for bad input and for slow outputs.
- [x] A Go version with the same output: [`xlsx-tools-go`](https://github.com/faber-eng/xlsx-tools-go).
- [x] Step 1: formulas, links, dropdown lists and `writeObjects`, in npm 0.14 and Go 0.5. Merged cells have a limit and use 12 bytes each.
- [x] Step 2: a streaming `.xlsx` reader in npm 0.15 and Go 0.6 (`readRows`, `readObjects`, `openWorkbook`). It reads 1,000,000 rows in less than 8 seconds with flat memory. Each table in memory has a hard limit.
- [x] Step 3: conversion between `.xlsx` and CSV or JSON with streams, and the command `xlsx-tools`, in npm 0.17 and Go 0.7. Each input buffer has a hard limit. 1,000,000 rows convert in about 7 seconds in npm and 3 seconds in Go.
- [x] Step 4: a read-only `.xls` reader in npm 0.18 and Go 0.8. The same functions read `.xls` and `.xlsx`. 1,048,576 rows in 16 sheets read in 1.8 seconds in npm and 1.3 seconds in Go. A security review and a fuzz test found problems. Fixes for all of them are in npm 0.18.1 and Go 0.8. The limits `maxSourceBytes` and `maxTextChars` protect servers.
- [x] Step 4b: the reader opens HTML tables, SpreadsheetML 2003 files and tab-separated text that have the name `.xls`, in npm 0.19 and Go 0.9. 1,000,000 HTML rows read in 13 seconds in npm and 6 seconds in Go, with flat memory. No DOCTYPE, no entities and no external files. A security review found problems. Fixes for all of them are in npm 0.19.2 and Go 0.9. The limit `maxCells` protects servers.
- [x] Step 5: images in cells and logos on a sheet, in npm 0.20 and Go 0.10. Image bytes go to a temp file, so memory stays flat. The reader looks only at the PNG, JPEG or GIF header. Two security reviews and fuzz tests found problems. Fixes for all of them are in npm 0.20.1 and Go 0.10.
- [x] Step 6: column, bar, line and pie charts from cell ranges, in npm 0.21. A chart only refers to cells, so memory stays flat. 1,000,000 rows with 4 charts take the same time and memory as the file without charts. The file has no cached values, so macOS Quick Look and Numbers show an empty chart. Go v0.11.0 has the same charts.
- [x] Step 6b: reading formulas, in npm 0.22. The option `formulas: true` gives each formula cell as `{ formula, result }` for `.xlsx` and SpreadsheetML, with shared and array formulas. `writeRows` and `writeObjects` write them back. Without the option, speed and output do not change. The conversions and the command line keep the results only. Go follows.
- [x] Step 6c: column width and input encodings, in npm 0.24. The writer calculates widths with new rules. Wide characters count 2. A text counts its longest line. A number counts the text of its number format. The font size counts. A `colspan` cell gives no width. The options `autoWidth` and `maxColumnWidth` control it, and so do `--no-auto-width` and `--max-column-width` on the command line. The reader and `csvToXlsx` read Shift_JIS, EUC-JP, GBK, GB18030, Big5, EUC-KR and all 28 WHATWG single-byte encodings with own WHATWG decoders. The option `encoding` and the command line option `--encoding` set the encoding. Go follows.
- [x] After step 6c, in npm 0.25: text such as `2026-12-17T10:00:00Z` becomes a UTC date with `types: true`. This applies to the conversions and to the readers for HTML and tab text. `addSheet` gets a sheet state option: `visible`, `hidden` or `veryHidden`.
- [x] Step 7: fill templates. `openTemplate` opens a styled `.xlsx` or `.xltx` file, and the writer puts your rows into the marked rows. The rows below move down, and the formulas, charts, tables, names and merges follow. The library copies every other part as compressed bytes. 1,000,000 rows fill a template with a 48 MB heap and flat memory. A template with macros, active content or a feature that the library cannot move fails with a named error.

## Next steps

- [x] Step 8: read `.ods` files. A streaming reader for OpenDocument spreadsheets, because LibreOffice users save `.ods` files. It gives the results of formulas, not the formulas.
- [x] Step 9, first part: read files that have a password to open, with the option `password`: AES for `.xlsx`, RC4 for `.xls`. The reader decrypts in blocks and writes no decrypted byte to the disk, so memory stays flat. A limit stops a file that asks for too many key rounds.
- [x] Step 9, second part: write `.xlsx` files that need a password to open, with the option `password` (AES-256, SHA-512). Many companies send their reports with one. Memory stays flat, and the temporary files hold encrypted bytes only.
- [x] Step 9, third part: sheet protection with an optional password, allowed actions and unlocked cells, with the option `protection`. It stops an accident. It is not security.
- [x] Step 9, fourth part: conditional formats with the option `conditionalFormats`: cell value rules, color scales and data bars. Ranges can end at the last row of a sheet.
- [x] Step 9, fifth part: rich text in a cell, with `richText()` and, for HTML, the option `richText: true`.
- [x] Step 9, sixth part: comments on cells, with `comment()` and the HTML attribute `data-comment`.
- [x] A speed pass over the JavaScript code.
- [x] A review of the API, in npm 0.38. It has breaking changes. See [UPGRADING.md](https://github.com/faber-eng/xlsx-tools/blob/main/UPGRADING.md).
- [ ] 1.0.0.

## Known limit of the reader

Most Excel files keep all text in one shared list. To read such a file, the reader must keep this list in memory. 1,000,000 strings of 60 characters use about 50 MB. The limit is 256 MiB, and you can change it with `maxSharedStringBytes`. The README shows the memory for each part.

## Not planned

- `.xlsb`, `.numbers`, Lotus and dBASE files. Open an issue if you need one.
- Writing `.xls` files.
- Other chart types, pivot tables, and a formula calculation engine.
- The browser. The library uses `zlib` and the streams of Node.js.
- Changes to all parts of any existing file. Step 7 fills a template, but it does not edit each Excel feature.

To ask for a feature, open an [issue](https://github.com/faber-eng/xlsx-tools/issues).
