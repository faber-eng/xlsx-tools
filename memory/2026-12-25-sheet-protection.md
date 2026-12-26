# Sheet protection

Date: 2026-12-25. The option `protection` protects a sheet, with or without a password.

## Decisions

- **The hash has the round number after the hash.** The key of a file password has it before. A test computes it from the specification, and it also gives the hash that Excel 16 writes for the same salt.
- **The writer keeps the last hash only.** Sheets that follow each other with one password cost one derivation. Passwords that change from sheet to sheet cost one derivation for each change.
- **The password is in a private field** (`SheetProtectionPlan`), so `util.inspect` of a writer does not show it.
- **A sheet without protection has no new check for each cell.** A protected sheet has an entry in `columnOverrides` for all 16,384 columns, and its own function in `columnStyle`. So each of its cells goes there, and no other cell does.
- **`locked` is not in the style key.** A protected sheet makes the unlocked style from the number of the normal style.
- **Templates have no option.** The template owns its protection.

## What Excel does

- It sorts a protected range only when all its cells are unlocked.
- Its object model refuses `AutoFilter` on each protected sheet, also on a sheet that Excel protected with filters allowed. So a script cannot test the filter buttons.
- `selectUnlockedCells="1"` alone gives no selection at all.
- A merged cell with one locked column takes a new value, but Excel does not clear it.
