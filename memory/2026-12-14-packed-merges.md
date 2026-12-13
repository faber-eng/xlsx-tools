# Merged cells have a packed list and a limit

**Context:** The writer must keep all merged cells of a sheet until the end, because `<mergeCells>` comes after `<sheetData>`. Before, it kept each merged cell as a text string, with no limit. 1,000,000 merged cells used 86 MB.

**Decision:** The writer keeps each merged cell as 3 numbers in a `Uint32Array` (12 bytes). A sheet has 1,048,576 merged cells at most. More merged cells cause an error.

**Result:** 1,000,000 merged cells use 21 MB. The worst case is about 24 MB for each sheet. The XML does not change. The Go version uses the same list and limit.
