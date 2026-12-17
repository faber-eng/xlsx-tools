# Column width rules and own text decoders

**Date:** 2026-12-17 · **Milestone:** 0.24.0

**Context:** Step 6c has two parts. The writer must calculate the right column widths. The reader and `csvToXlsx` must read text in Shift_JIS, EUC-JP, GBK, GB18030, Big5, EUC-KR, windows-1250 and windows-1251.

## Why own decoders

The roadmap said to use `TextDecoder` in npm and `golang.org/x/text` in Go. A probe on 642,048 inputs showed that this gives different text. The probe used all 1-byte inputs and all 2-byte inputs with a lead byte from 0x80 to 0xFF. It used all `8F xx yy` inputs for EUC-JP and 126,000 4-byte inputs for GBK and GB18030. Setup: Node.js 26.13.1 (ICU 78.3), Bun 1.4.4, Go 1.27.4 with `x/text` v0.44.0.

| Decoder | Result |
|---|---|
| Node.js 26 against Bun | 32,808 different outputs |
| Node.js `shift_jis` | Swaps 0x1A, 0x1C and 0x7F. 0x80 gives U+FFFD. |
| Node.js `euc-jp` | 0x80 to 0x8D give C1 controls. `8F F3 A1` gives U+2170. |
| Node.js `euc-kr` | No CP949 (UHC). `81 41` gives "\x81A", the standard says U+AC02. 6,475 more U+FFFD. |
| Node.js `big5` | No HKSCS. `87 40` gives U+F266, the standard says U+43F0. |
| Node.js `gb18030` | Throws `ERR_ENCODING_INVALID_ENCODED_DATA` with `fatal: false` when you feed it one byte at a time (smallest case `81 30 41`). |
| Go `x/text` against Bun | Differences for all 8 target encodings |
| Go `gbk` | `htmlindex.Get("gbk")` does not decode 4-byte sequences (67,394 differences). |
| Go `gb18030` | No GB18030-2022 update. User-defined areas give U+FFFD. |
| Bun 1.4.4 | Matched the WHATWG rules in each case that I checked. |

Node.js 22 and 24 were not tested. Their ICU is older.

Decision: own WHATWG decoders in `src/legacy-decoders.ts`. One generator (`scripts/generate-text-tables.js`) makes the tables from the WHATWG index files and checks a SHA-256 for each source file. The tables are about 86 kB deflated, and the library loads a table on first use. The tables for Go are in `encoding-tables/*.bin`. No new runtime dependency. Node.js, Bun and Go give the same text for the same bytes. The decoders stream, hold at most 3 pending bytes, and write U+FFFD for an invalid byte. The license text is in `THIRD_PARTY_NOTICES.md`.

Labels: all WHATWG labels of the 12 encodings, and the names `utf8`, `utf16le`, `cp932`, `cp936`, `cp949` and `cp950`, because users type them often. One label table serves the reader, the CSV conversion and the command line. `iso-2022-jp`, UTF-32 and the "replacement" labels are not supported.

Order: byte order mark, then the `encoding` option, then the `<meta charset>` or the XML declaration, then the sniff. This is the order of browsers: the transport wins over the `meta` element. In `csvToXlsx` a byte order mark also wins over `encoding`, and `latin1` is windows-1252, as in the reader and in browsers.

## Width rules

Automatic width was already on by default. Step 6c made the widths right. Each rule changes a visible defect and changes the output bytes (AGENTS rule 5).

- A wide character (East Asian Width W or F, Unicode 16.0) counts 2. Before, a column of Japanese text was too narrow. The ranges are in `src/east-asian-width.ts`, with a fast path below U+1100.
- A text counts its longest line.
- A number counts the text that its number format shows. Before, `1234567.5` with `#,##0.00` needed 12 characters and got 11, so Excel showed `#####`. The writer caches the parse of each format. A format of more than 255 characters counts as General, because a long format with `[$` took a long time to parse.
- A font size counts `ceil(length * fontSize / 11)`. Bold does not change the width. The 2 characters of padding cover it. A bold change would also change the bytes of each converted CSV header.
- A cell with a `colspan` of 2 or more does not count, as in Excel AutoFit. Before, a title over four columns made column A wide.
- The width is the longest count plus 2, from 10 to `maxColumnWidth` (50 by default).
- `autoWidth: false` writes `<sheetData>` at once and holds back no rows. `autoWidth: true` with fixed widths writes the fixed widths and calculates the others. Without a value the old rule stays: a sheet with fixed widths calculates nothing.

## Budget counting for transcoded text

`maxUncompressedBytes` counts the real bytes that the reader reads. A UTF-16 or multi-byte HTML or SpreadsheetML source goes through one pass to a temporary UTF-8 file, because the tokenizers need byte offsets. The conversion counts the source bytes one time. The pre-pass and each `rows()` call count the UTF-8 bytes that they read from the file. The file has at most 3 bytes for each input byte, plus 3. UTF-16 files counted this way before 0.24, so the option keeps one meaning for all encodings: the bytes that a pass reads. The cost is that a limit of 2 times the source size is too low for these files. For one open and one full read, the worst case is 7 times the source size. A tab-separated file has no temporary file and counts the source bytes.

The same release also stops a crash on number formats that end with `\`, `_` or `*`. It bounds the width parse. It checks the bounds of the decoder output.

## All single-byte encodings

The reader first knew windows-1250, windows-1251 and windows-1252. A test run of 850 real files found HTML and SpreadsheetML files in ISO-8859-2 and ISO-8859-15, and the reader refused them. The library now reads all 28 WHATWG single-byte encodings, with 145 more labels. It leaves out ISO-8859-1 as a table (it is windows-1252), `iso-2022-jp`, `x-user-defined` and the `replacement` encoding.

Decision: one table of 128 code points for each encoding. The format is the same deflated delta format as for the other tables. The 25 new tables take about 3 kB. One decoder serves all of them. A byte that the index leaves unmapped (for example 0xAA in windows-1253) gives U+FFFD. The loader makes that change one time. ISO-8859-8-I uses the table of ISO-8859-8. All of these encodings keep ASCII in the bytes below 0x80. So the HTML, XML and tab-separated readers use the latin1 view with a table, as for windows-1250 and windows-1251. They make no temporary file. And `maxUncompressedBytes` counts the source bytes. The test checks all 256 bytes of each encoding against the Node.js `TextDecoder`.
