# The header declares the cell types

**Date:** 2026-12-05 · **Milestone:** 0.8.0

**Decision:** Values are text by default. A `data-type` and a `data-format` on a header cell set the type and the number format of the column. `detectNumbers` is off by default. Text that does not match the type stays text. The library reads only `.` as the decimal mark, and `,` only as a group separator of three digits.

**Why:** A guess that converts IDs, phone numbers or codes to numbers changes data without a warning. A declared type is clear, and the HTML stays the table that the web page shows. An error for one bad value would stop a large export.

**Impact:** Do not turn on number detection by default. Do not parse local number formats such as `1.234,5`. Tell users to put the raw value in `data-value`.
