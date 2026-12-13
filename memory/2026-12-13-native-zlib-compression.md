# Compress with the zlib of the runtime

**Date:** 2026-12-13 · **Milestone:** 0.12.0

**Decision:** The sheets and the other zip parts use `NativeZipDeflate` (`src/native-deflate.ts`). It compresses each chunk with `zlib.deflateRawSync` and `Z_SYNC_FLUSH`, then adds an empty last block. `fflate` still makes the zip headers. The checksum uses `zlib.crc32` when the runtime has it.

**Why:** A profile of 300,000 rows showed 56% of the time in the JavaScript compression of `fflate`. `exceljs` uses the zlib of the runtime, and it was 2 times faster than this library. With native zlib, 1,000,000 rows take 7.4 s, not 14.5 s.

**Impact:**
- Each chunk of 64 KB ends with a sync flush. The files are approximately 3% larger.
- The zip bytes are different from 0.11.0. The XML in the zip parts is the same, so the Go conformance files do not change.
- The library does not run in a browser. This decision makes that a firm rule, because the browser has no `zlib` module.
