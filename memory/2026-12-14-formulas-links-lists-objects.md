# Links are HYPERLINK formulas

**Date:** 2026-12-14 · **Milestone:** 0.14.0

**Decision:** A link is a formula in its own cell: `HYPERLINK("url","text")`. The writer does not write a `<hyperlinks>` element or a relationship part. A dropdown list is a data validation with one entry for each column. A formula turns on `fullCalcOnLoad` in the workbook. `writeObjects` writes objects as rows, with an optional header.

**Why:** A `<hyperlinks>` element must come after `</sheetData>`. The writer would keep up to 65,530 links, with URLs of about 2,000 characters, until the end of the sheet. This is about 130 MB. A formula is part of the row, so memory stays flat. The cost is a limit of 255 characters for the URL, which is the Excel limit of `HYPERLINK`.

**Impact:**
- A link cell has `t="str"` and the text as saved result. A cell cannot have a link and a formula.
- The writer accepts only the schemes http, https, mailto, ftp, file and `#`. Other schemes make no link.
- Kept until the end of a sheet: one entry for each column with a list, 255 characters at most.
- Limits: formula 8,192 characters, link 255, list 255.
