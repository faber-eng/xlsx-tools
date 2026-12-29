# Values of raw cells

`src/cell-input.ts` has the checks for `writeRows` and `writeHeader`.

- **No value is an empty cell.** A cell that is not an object, or that has only a wrong field, is a `TypeError`. An empty cell there hides a mistake, and the old text "undefined" lost the value.
- **One text for each value.** `writeRows`, `writeObjects` and `comment()` use `plainValue`. It gives a function or a symbol back, and the table layout refuses it, because only the layout knows the row and the column.
- **The checks are on the slow path.** They run only when `value` is `undefined`, or when it is not a string and not a number. Do not add a check for each cell.
- **A template is different.** A missing value keeps the cell of the template. The template writer replaces it before the layout, so it needs its own call of the check.

A test that looks for a secret in encrypted bytes needs a long part of it: three letters occur by chance in some megabytes. The temporary file must have more than 0 bytes at that moment.

**The CI job "Formula fuzz, Node 22 on windows-latest" is not a required check.** Look at it by hand at each merge.
