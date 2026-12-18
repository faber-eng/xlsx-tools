# Own writer on fflate

**Date:** 2026-12-05 · **Milestone:** 0.6.0

**Decision:** The library writes the `.xlsx` parts itself and puts them into a zip with `fflate`. The library does not use `xlsx-js-style`, `cheerio` or ExcelJS.

**Why:** `xlsx-js-style` has no new releases since 2022, includes the SheetJS read code with known vulnerabilities, and cannot stream. ExcelJS can stream, but it adds a large dependency for the small part of the format that this library needs. `cheerio` made a DOM for each batch (about 54 MB for 10,000 rows). The `htmlparser2` SAX parser uses about 13 MB.

**Impact:** Runtime dependencies were `fflate` and `htmlparser2`. Version 0.27.0 removed both. See `memory/2026-12-18-zero-dependencies.md`.
