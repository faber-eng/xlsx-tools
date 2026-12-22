# Fill templates, step 7

Date: 2026-12-20. Branch `feat/template-v1`.

## Decision

- `openTemplate(source, options?)` gives an `XlsxTemplate`. `createWriter(output, { values })` gives a `TemplateWriter`. The sheet with the areas is streamed. All other parts are copied as compressed bytes, or rewritten with the XML rewriter.
- Rule T: a cell below an area moves down by the number of added rows D. A range end at or below the area row grows by D. A range end at the area row inside the area row does not grow (a running total such as `SUM($D$5:D5)`). Each new row shifts the formulas of the area row.
- Area detection has no heuristic. A key in `values` is a single value. `{{area.key}}` belongs to the area `area`. A plain `{{key}}` that is not in `values` belongs to the area `default`. Plain markers that are not in `values` in more than one row give `BAD_AREA`. The message names the rows and the sheets. `openTemplate` records all markers (16,384 at most). The split into areas and single values is final at `createWriter`. A key can be in many columns of one area row.
- When the markers alone decide the areas, `openTemplate` checks everything. When they depend on `values`, the heavy checks wait for the first write. `BAD_AREA` and `MISSING_VALUE` still come from `createWriter` at once.
- Several areas (at most 64) are filled in the order of the sheets. An earlier area after a later area gives `AREA_ORDER`. An area with no rows keeps one empty template row. Each area shifts everything below. The shifts compose in `RowInsertPlan`. Two areas side by side in the same rows give `BAD_AREA`.
- Hidden names replace the old refusal of count-dependent formulas. The library writes a sheet from the top. A formula that refers to an area that is not complete is written with `_fill_<n>` in place of each changed reference. After all sheets, `workbook.xml` gets `<definedName name="_fill_<n>" hidden="1">'Sheet'!$B$5:$B$104</definedName>`. Equal definitions share one name. Numbers start after the highest `_fill_<n>` of the template. The limit is 65,536 names. A relative reference in the area row to a row below the area would need one name for each row. It gives `UNSUPPORTED_FEATURE` with the fix "use an absolute reference".
- `insertRows` gets a `ReferenceNamer` (the `high` plan treats an unknown area as 1 extra row). A reference whose place differs between the plan with 0 extra rows and the `high` plan is replaced by the name.
- `RowInsertPlan.formulaTooLong` and `threeDHit` stay on after a call. `PlanSet.move` checks and resets them after each `insertRows`, so the error names the right cell. A test covers it.
- Active content (external links, OLE, ActiveX and form controls, connections, query tables) gives `ACTIVE_CONTENT`. `allowActiveContent: true` copies the parts.
- The template code never reads a relationship id attribute. It finds parts through the rels parts with the P0 handlers. The only `get('id')` is the row break `brk id`. So the `getPrefixed` rule needs no change.

## Decisions of the security review

- A shared formula that starts in the area row: the row leaves the output, so the scan records the masters of the area row. `SheetFill` loads them into its table before it drops the row. The cells below the row keep their formulas.
- A conditional format or a validation with a relative reference (row or column) to an area on a later sheet: `UNSUPPORTED_FEATURE`, at `openTemplate`. A hidden name is one absolute reference, but Excel moves a relative reference for each cell of the range. The library writes sheets in order, so it cannot write small elements later without a second pass. A sparkline range is one fixed range, so it keeps its hidden name.
- A hyperlink `location` goes through the same formula move as a formula. The scan marks a sheet as changed when the `location` has a sheet name.
- The unsharing of shared formulas adds text. The sum of the added characters in one sheet may not be more than `maxUncompressedBytes`. The input of one sheet is also under this budget, so the output of a sheet is at most twice the budget. The limit has no floor, so a small budget also stops a small bomb. The scan at open and the fill use the same table, so the error comes at `openTemplate`.
- Active content: the library reads every `*.rels` part. It refuses each relationship with `TargetMode="External"`, except a hyperlink, and each active type. It compares the type in lower case. The content types and the folder names (macro sheets, dialog sheets, web extensions) are in the check.
- Each analysis of the areas uses `withInflateBudget`, so a fill with other value keys does not use the budget of `openTemplate`.
- `prepare` does not analyze the areas when the template has plain `{{key}}` markers next to named areas. A plain marker can be a single value. The check waits for `createWriter`.
- The tag of the area row is split around the value of `r` by the XML rewriter (`tagAround`). It uses the attribute spans of the rewriter, not a pattern, so `r = "5"`, single quotes and prefixed attributes work. A tag without `r` gets it at the end.
- The library drops a range that moves past the last row. The scan records the first rows of the merges and the validations that start below the last used row. Only these can leave the sheet. The writer subtracts them from the `count` of `mergeCells` and `dataValidations`. The library also drops a `dataValidations` element that has no validation left. A range in an extension (`xm:sqref`) or a table that leaves the sheet gives `LIMIT`.
- Formula text over 8,192 characters in a defined name, a chart or a table gives `LIMIT` at open. The check runs before the test for `!`.
- The table names and the display names count when the library picks the number of the first hidden name.
- `writeObjects` reads only own properties of an object, so `{{constructor}}` and `{{__proto__}}` do not read from the prototype.
- `deriveAreas` checks `MAX_AREAS` before it compares the pairs of areas.
- The fuzz test counts the live heap after a forced garbage collection every 10 mutants. The limit is 32 MB. The measured peak is 4.4 MB. A leak makes the number grow, and the timing of the garbage collector does not.
- The count of `dataValidations` is exact, and the writer does not buffer the element. The scan records the first row of each validation that starts below the last used row. Only these can leave the sheet, so the writer knows how many remain before it writes the start tag. We did not test whether Excel ignores a wrong count.
- The library drops `mergeCells`, `dataValidations` and `hyperlinks` when no child remains, and `conditionalFormatting` goes with its rules. The scan keeps the range of each hyperlink (100,000 at most, and past that the element stays). One case stays open: the sheet has no `mergeCells` element, the writer adds merges, and `hyperlinks` is the first element after the data. Then the element stays.

## Numbers

- P1a: 200,000 rows into one area, 48 MB heap: peak 24.4 MB, flat at about 9 MB after a garbage collection.
- P1b: two areas of 100,000 rows with a hidden name above the first area, 48 MB heap: flat, no temporary file.
- Excel oracle (P1a): 21 of 22 fixtures match Excel insert rows. The one difference is move, not stretch, for a picture that is anchored to cells.

## Known limit: the sheet name fold

The library compares sheet names in formulas one UTF-16 unit at a time, with the lower case of each unit. The Greek final sigma `ς` folds to `σ`, because Excel does this too (Excel resolves `ΌΣΟΣ!B6` to a sheet `όσος`, checked in the oracle). A spelling whose lower case is not one unit to one unit does not match another spelling. Example: `i̇stanbul` against `İstanbul`. Excel files use the exact spelling of the sheet name, so this is rare. The result is that such a reference does not move when the sheet has an area. Excel was not tested for this case.

## Later (fuzz phase)

Fuzz these cases:

- unsafe entry names
- an attribute in the plain and the prefixed form together
- empty elements at each place where the library inserts rows or names

## Decisions of review round 1

- Stale results: `SheetFill` drops the `<v>` of each cell that has an `<f>`, and the `t` attribute of the cell when it is `str`, `b`, `e` or `n`. The `<c>` tag is already out when the `<f>` comes. So the rewriter got `holdForChild`. It keeps the start tag back until the next start or end tag. Then `removeHeldAttribute` can change it.
- The base scan records each sheet that has a formula (`formulaSheets`). The writer rewrites such a sheet on every fill, also with 0 or 1 rows, because the placeholder values change the data. A sheet without a formula stays a raw copy.
- A chart reference that names a sheet with an area loses its cache, also when the range does not move. The test is a text search for the folded sheet name in the plain and the quoted form. It can drop a cache that was valid. This costs nothing, because Excel and LibreOffice read the cells.
- Chart data: in `val`, `cat`, `xVal`, `yVal` and `bubbleSize`, a single cell on the row of an insert point counts as the range of that row (`insertRows` option `singleCellGrows`). The name of a series (`tx`), cell formulas and defined names keep the single cell rule. Excel saves a table with one data row as a series of one cell.
- The writer opens the output in `ensureStarted`, after the plan resolved. A rule failure of the plan leaves an existing file untouched. For a `Writable`, a failure before the start still destroys it, as before.
- `template.markers` copies the `{{key}}` cells. `key` is the full text, because this is the key of `values`. `area` is the text before the first dot. Only `createWriter` decides what is a single value.
- `remainingRows` and `rowCount` use the plan as soon as the library knows it. `XlsxTemplate` keeps the resolved plans, so a writer made after `openTemplate` knows the plan at once.
- `UNKNOWN_KEYS` is a new code for an object that has keys and no key of the area. `NO_KEYS` stays for an area without keys. A table area matches an object key to a column exactly first. Then it matches without regard to case, when exactly one spelling of that name is in the area. `KeyLookup` keeps the matched name for each column, so a row costs one property test for each column.
- One fold of sheet names: `foldName` of `formula-references.ts` (one UTF-16 unit at a time). `sheetKey` is the same function.
- `PlanSet.move` compiles a formula again only when an earlier sheet changed the text.

## Tests of review round 1 (findings 3 and 8)

- The memory tests for hostile templates build each template part by part (`test/support/hostile-templates.ts`), so the test process does not hold the template. The child process opens the file with a 48 MB heap.
- 60,000 open shared formula masters use 36.5 MB of live heap, about 475 bytes for each master. The test uses 60,000 and not 65,000, because 65,000 masters leave a margin of only 9 MB. The byte estimate of the table (about 424 bytes for this formula) is close to the real size.
- 19,990 extra parts take 5.7 seconds to copy on Windows, because each raw copy opens its own file stream. The live heap is 23 MB. We did not change this.
- The 1,000,000 row test takes about 7 seconds, so it is always on.
- Examples compare `definedNames` too. A wrong `_fill_<n>` fails the check.

The hostile template tests check the live heap after a forced collection and the exit of the child under `--max-old-space-size=48`. They do not check the peak `heapUsed`: that limit is for the old space only, so the peak also counts the young space. CI had a peak of 53 to 58 MB for the shared formula masters case, with no out-of-memory error.

## Decisions of the low findings

- A cached value before the formula (`<c t="str"><v>old</v><f>B5</f></c>`): the rewriter keeps the cell tag back through the `<v>` start and end tags (`keepHeld`). When the `<f>` comes, it drops the text between the cell tag and the formula (`dropHeld`) and removes the `t` attribute. The rewriter throws `LIMIT` when the kept text is more than 4 MiB.
- `openTemplate` refuses a cell that has its `<v>` before its `<f>` with `BAD_XML` (the cell and the sheet are in the message), with or without a `t` attribute. The schema puts the formula first. The scan only sets a flag for each cell. The rewriter still holds the tag back (`keepHeld`), but a template that opens never needs it.
- A data table cell on a rewritten sheet loses its cached value like other formula cells. The other cells of the data table range have no `<f>`, so they keep their values.
- A chartex part that names the sheet of an area is always `UNSUPPORTED_FEATURE`, also when its range does not move. The library cannot drop the cached values of this part type.
- The scan reads names `_fill_` with up to 15 digits. The writer gives `LIMIT` when a new name would need a number of 1e15 or more.
- `remainingRows` is exact after the first write. Before it, it is `maxRows` when the library does not know the areas.
- A `hyperlinks` element with no remaining child is also dropped when the writer adds a new `mergeCells` element. The rewriter can pause before a tag and drop it.
- An external picture link with a `cid:` target is not active content, because `cid:` cannot reach the network or a file; 7 of 234 real files had it. The message of `ACTIVE_CONTENT` lists each part one time, 10 names at most.
- The `cid:` exception is narrow: the type is exactly the image relationship type, the target starts with `cid:` at character 0 (ASCII case fold), has no control character or backslash and has 1,024 characters at most. The output keeps the relationship as it is.
- A template refuses a zip entry name that is not valid UTF-8 (`BAD_ZIP`), because npm and Go decode bad bytes in a different way, so duplicate-name checks could give different results.
- The rewriter holds a cell tag back until the formula comes. It counts the characters after the held tag, with comments, processing instructions, CDATA, white space and text. More than 4,194,304 characters cause `LIMIT` ("more than 4194304 characters after a held tag"). The check runs at each write and before each element event, so the size of the block does not change the result. A `pauseBefore` hold cannot grow: the scanner refuses a write until `resume`.

## Decision of 0.28.1: the key of a marker

- A key that starts or ends with white space (`\s` of JavaScript, so also the no-break space) is not a marker. The cell stays plain text. The README said this for `{{ date }}` since 0.28.0, but the pattern accepted it.
- `PLACEHOLDER_PATTERN` has a look-ahead and a look-behind for `\s`. Every scan uses this one pattern (the shared strings, the inline strings and the text results), so all places agree.
- A space inside the key is fine. `{{first name}}` is a marker.
- The message for a zip entry name that is not valid UTF-8 shows `substring(0, 80)` of the name, as the Go port does. A cut can split a surrogate pair. `JSON.stringify` then shows the lone half as `\ud83d`.

## Decisions of 0.28.2

- When the fill adds merges and the sheet has no `mergeCells`, the first element after the data gets the new `mergeCells` before it and its own edit as well. Before, the early `return` skipped the edit. The probe was a `conditionalFormatting` that had the old `sqref` and the new formula.
- `XmlTagEdit.pauseBefore` now accepts attribute edits. The rewriter keeps the changed tag and writes it at `resume`. A transform or a replace of the same tag is not allowed.
- `SheetFill` checks the row number (1 to 1,048,576, `BAD_VALUE`), the shared formula index (`BAD_VALUE`) and the cell count of a row (16,384, `LIMIT`). The marker key `row * 16385 + column` needs the last limit.
- Open: a test with a file that Excel saved, with a conditional format below the area. The tests use hand-built XML.

- The hostile test with 60,000 open shared formula masters runs with a 64 MB heap limit, not 48 MB. Its live heap is 36.5 MB (the limit is 42 MB). At 48 MB, the peak before a garbage collection was 45 to 49 MB. Some CI runners stopped with out of memory, in 0.28.1 and 0.28.2 alike.

## Decisions of 0.28.3

- A `{{key}}` cell outside a `<row>` element is `BAD_XML` at open: `<partName> has a cell with a {{key}} text outside a row`. The scan keeps a flag for the open row. A self-closing `<row r="1"/>` and `<row r="1"></row>` close the row, so a cell after them is outside.
- A table `headerRowCount` or `totalsRowCount` that is not a whole number from 0 to 1,048,576 sets `badRowCounts` on the scan. Only the table that the area names gives `NO_AREA` ("has no data row"). A bad table that is not the area does not stop the open.
- The shared formula expansion budget (`maxUncompressedBytes`) is one count for each pass over the sheets: `ExpandedBudget` in `src/shared-formula-table.ts`. The open scan and the second scan of the area sheets each have their own count. Before, each sheet had its own count, so 10 sheets used 10 times the budget. The message did not change: it names the sheet where the count passed the limit. The fill still counts for each sheet, because the open has already checked the same expansion.
- A row without `r` after row 1,048,576 is `BAD_VALUE` in the fill (`The sheet "<name>" has a row with the number "1048577".`). A sheet with an area cannot reach this check, because the plan refuses the row limit first. Only a rewritten sheet without an area reaches it.

## Decisions of 0.28.8

- A key that starts or ends with an invisible character is not a marker, the same as white space. An invisible character next to the first dot has the same rule, because this dot splits the area name from the key. White space next to the dot is allowed, because `{{St. Name}}` is a good single value. The list is fixed in `PLACEHOLDER_PATTERN`: U+00AD, U+061C, U+180E, U+200B to U+200F, U+202A to U+202E, U+2060 to U+206F and U+FEFF. We did not use the Unicode category `Cf`. Its content depends on the Unicode version of Node.js and Go. It also has the tag characters at the end of some flag emoji.
- `TOO_MANY_CELLS` is a new `TemplateError` code. A caller can hit it with normal data, as with `UNKNOWN_KEYS`. A header row and a picture give `UNSUPPORTED_FEATURE`, as in the Go port. The style limit of the deriver gives `XlsxReadError` with `LIMIT`.
- The open does not check the parts that it does not read (themes, `docProps` and others). It does not matter if a relationship names the part. The fill copies the compressed bytes, so the output has the same part as the template. A check would inflate each such part, and it could refuse a template that opens in Excel.
