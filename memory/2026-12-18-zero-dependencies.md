# No runtime dependencies

Date: 2026-12-18. Version 0.27.0.

## Decision

- The package has no runtime dependencies. `fflate` and `htmlparser2` are gone. `fflate` stays as a `devDependency`, because many tests unzip files with `unzipSync`.
- The HTML input of the writer uses `html-tokenizer.ts` and `html-table-tracker.ts`, the same parser and table rules as the reader. The tokenizer has the encoding `'text'` for a string that is already decoded. The writer sets no tag length limit, because the input is one string in memory and a tag is a slice of it. The limit of 256 attributes and the depth limit of 16 tables stay. A `LIMIT` error of the tokenizer becomes a `WorkbookLimitError`.
- `src/zip-writer.ts` writes the zip. It is a streaming writer with a data descriptor for each entry, so it never goes back in the output. The bytes are the same as the bytes of `fflate` 0.8.3 for the same input and the same clock.
- The first open entry sends its bytes at once. An entry that starts while an earlier entry is open waits in memory (this is the behavior of `fflate`). The writer opens one entry at a time, so nothing waits.
- Zip64: the central directory and the end records use Zip64 when an offset, a size or the entry count does not fit. An entry made with `zip64: true` has a Zip64 extra field in its local header and a 24-byte descriptor. The workbook writer does not use Zip64 yet. It keeps the limit of 4 GiB minus 1 for the file and for each entry (`WorkbookLimitError`), as with `fflate`, which had no Zip64.
- The CRC-32 is `zlib.crc32` when the runtime has it. The fallback in `src/crc32.ts` reads 8 bytes in each step with 8 tables. It is about 2 times faster than the CRC of `fflate`.

## Why

- A package with no dependencies has no supply chain risk and installs fast. It is also easier for the Go version to follow.
- One HTML parser means one set of limits and one security review.
