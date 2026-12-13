# Roadmap order: reader before more formats

**Date:** 2026-12-14 · **Milestone:** after 0.12.0

**Decision:** The order is in `ROADMAP.md`. First the export gaps, then a streaming `.xlsx` reader, then conversion, then an `.xls` reader, images, charts (bar, line and pie) and templates. The library reads `.xls` but does not write it. It does not add `.xlsb`, `.numbers` and other old formats until users ask. There is no MCP server.

**Why:** The name `xlsx-tools` promises more than a writer. The weak points of SheetJS are memory, the free version without styles, and an npm package that stays on 0.18.5. Formats that few people use take much work and give few users.

**Impact:**
- Each step gets the same benchmark, memory test and Go conformance test as the writer.
- The public line changes only when a phase is complete. Until the reader ships, say "generate", not "process".
