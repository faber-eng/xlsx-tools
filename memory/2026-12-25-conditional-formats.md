# Conditional formats

Date: 2026-12-25. The option `conditionalFormats` adds cell value rules, color scales and data bars to a sheet.

## Decisions

- **The writer copies the rules one time** (`ConditionalFormatPlan`). The sheets of `sheetOverflow` share the copy. So they count one time against the limit of the workbook.
- **The elements come after the data.** So a range such as `C2:C` can end at the last row. Only an open range can be left out.
- **The priority is the place in the list**, also when a rule before it is left out.
- **A sheet without rules has one check.** No row and no cell has a new check, and the output has the same bytes as before.
- **A color that is not hex is an `Error`.** A cell style makes it black.
- **A percentile has 0 to 100.** Excel opens a file with 150, and then paints no cell. Excel paints a percent below 0 or above 100 as usual.

## What Excel does

- It opens a formula of 8,192 characters in a rule and refuses 8,193. It refuses a text value of 256 characters.
- A relative reference in a rule counts from the top left corner of the box around all its ranges.
- It joins two rules that have the same condition and the same style, when their cells touch.
- It reads `_x0041_` as `A`, in a cell and in the formula of a rule. Since 0.34.1 the writer escapes both. See [the escape note](2026-12-25-escaped-text.md).
