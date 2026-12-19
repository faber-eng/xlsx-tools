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
