# HTML first, no object style API

**Date:** 2026-12-05 · **Milestone:** 0.6.0

**Decision:** The input is HTML. There is no separate object API for styles. `writeRows` with cell objects stays as a low-level API. The `html` template function escapes database values.

**Why:** The value of this library is that the HTML and CSS that an application already shows become the Excel file. An object style API copies what ExcelJS does already.

**Impact:** New features take HTML attributes first (for example `data-type` in 0.8.0). See `src/html-template.ts`.
