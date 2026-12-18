# No runtime dependencies

Date: 2026-12-18. Version 0.27.0.

## Decision

- The package has no runtime dependencies. `fflate` and `htmlparser2` are gone. `fflate` stays as a `devDependency`, because many tests unzip files with `unzipSync`.
- The HTML input of the writer uses `html-tokenizer.ts` and `html-table-tracker.ts`, the same parser and table rules as the reader. The tokenizer has the encoding `'text'` for a string that is already decoded. The writer sets no tag length limit, because the input is one string in memory and a tag is a slice of it. The limit of 256 attributes and the depth limit of 16 tables stay. A `LIMIT` error of the tokenizer becomes a `WorkbookLimitError`. Input that ends inside a comment, a declaration, a raw text element, a `plaintext` element or a quoted value is an error, as in the reader. The writer does not drop the rest of the input in silence.
- `src/zip-writer.ts` writes the zip. It is a streaming writer with a data descriptor for each entry, so it never goes back in the output. The bytes are the same as the bytes of `fflate` 0.8.3 for the same input and the same clock.
- The first open entry sends its bytes at once. `add` refuses a new entry while an earlier entry is open (an error to the callback). `fflate` queued such an entry in memory without a limit. The workbook writer ends each entry before it adds the next, so it never meets this error. After `terminate()`, the writer ignores later chunks and errors of the entries, so the callback gets one error.
- Zip64: the central directory and the end records use Zip64 when an offset, a size or the entry count does not fit. An entry made with `zip64: true` has a Zip64 extra field in its local header and a 24-byte descriptor. The workbook writer does not use Zip64 yet. It refuses a file or an entry of 0xFFFFFFFF bytes or more (`WorkbookLimitError`), so the files stay pure zip32. `fflate` had no Zip64.
- The CRC-32 is `zlib.crc32` when the runtime has it. The fallback in `src/crc32.ts` reads 8 bytes in each step with 8 tables. It is about 2 times faster than the CRC of `fflate`.

## Why

- A package with no dependencies has no supply chain risk and installs fast. It is also easier for the Go version to follow.
- One HTML parser means one set of limits and one security review.
- Named references: the full WHATWG list (2,231 names, 106 of them legacy names that work without a semicolon). The deflated table has 11,520 bytes (15,668 bytes of source). It loads on the first name that is not `amp`, `lt`, `gt`, `quot` or `apos`. Numeric references work without a semicolon. The reader and the writer use the same code, and it gives the same text as `htmlparser2` for the cases that the tests check. An attribute value follows the HTML 5 rule for a legacy name without a semicolon.
