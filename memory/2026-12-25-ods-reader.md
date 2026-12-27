# The .ods reader

Date: 2026-12-25. Version 0.31.0.

The reader opens OpenDocument spreadsheets with the same functions, limits and flat memory as the other formats.

- **The value attributes win over the shown text.** The type is in each cell, so the reader needs no styles. When the attributes give the value, the reader skips the content of the cell and does not check it.
- **Results of formulas only.** OpenFormula has another syntax than Excel. A wrong translation is worse than no formula.
- **A repeat is a number, not a copy.** A repeated row is one entry in the queue, and the copies come one at a time. A repeated date is one `Date` in the queue. Each cell of the caller gets its own `Date`.
- **All sheets are in one part.** Deflate has no seek, so a late sheet costs the inflate of the sheets before it. Past the larger of 64 MiB and 2 times the size of the part, the reader writes the part one time to a temporary file. `close()` removes it.
- **Namespaces decide, not prefixes.** `office:value-type` and `calcext:value-type` can be in the same cell.
- **Plain spaces stay.** The standard makes one space from a run of spaces. LibreOffice writes and reads such a run as it is in a cell with more than one paragraph. The standard rule lost spaces there. Only a run with a tab or a line break follows the standard, because an indented XML file has such runs.
- **The token limit is exact.** The scanner checks each complete token, so the result does not depend on the end of a block. The base scanner does not do this yet. The review before 1.0.0 decides about it.
- **Two old dates differ from LibreOffice on purpose.** LibreOffice gives 1899-12-31 the serial number 1, and we give 0 with `dates: false`. LibreOffice gives 1850-01-01 the number -18260, and we give the text. Excel has no dates before 1900.
- **A duration gives a `Date`, as in `.xlsx`.** This is a poor type for 36 hours. The review before 1.0.0 decides about it.
- **Changed on 2026-12-28 (version 0.38.0): a duration gives the number of days.** The type of a cell is still in the cell, but only its style tells a duration from a time of day. So the reader now reads the cell styles of `content.xml` and `styles.xml` for time cells. A file past the style limits fails only at a read with dates. The section of a format can come before or after the format.

Not tested: a full disk and a read-only temporary folder. A test covers a missing temporary folder.
