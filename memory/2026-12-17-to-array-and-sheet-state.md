# toArray, UTC dates and sheet state

Date: 2026-12-17. Version 0.25.0.

## Decision

- There are no `load...` functions. `read...` always streams. `readRows`, `readObjects`, `workbook.rows()` and `workbook.objects()` give a `ReadStream`. It is an async generator with the method `toArray({ maxRows })`.
- `maxRows` is 100,000 by default. It is a whole number from 1 to 1,048,576, else a `TypeError`. Past it, the reader stops, closes the source and throws `XlsxReadError` with the code `LIMIT`.
- Date text with `Z` or an offset gives the UTC clock time. Excel has no time zones. The time zone of the computer has no effect on it.
- The writer takes `state` in `addSheet` and `sheetState` in `createXlsxWriter`. The values are the `SheetState` values of the reader. At least one sheet must stay visible. `end()` checks this.
- When the first tab is not visible, the workbook view has `activeTab` and `firstSheet` of the first visible tab. A workbook with a visible first tab has no `bookViews`, so its bytes do not change.

## Reason

- A user must choose the memory cost. `toArray` shows the cost in its name and has a limit, so a large file cannot fill the memory without a clear error.
- The result of `readRows` stays an async generator, so no old code changes.
- A date with an offset is an instant. Excel stores a clock time. The UTC clock time is the same on each computer.

## Go port

- Same defaults, limits and messages. The message of the limit: `The sheet has more than N rows. Set the maxRows option of toArray() to a higher value, or use for await to read the rows one at a time.`
- The message of a bad `maxRows`: `maxRows must be a whole number from 1 to 1048576`.
- The message of a bad state: `The sheet state must be "visible", "hidden" or "veryHidden". The state is "x".`
- The message of no visible sheet: `At least one sheet must be visible. The workbook has N sheets, and all of them are "hidden" or "veryHidden".`
- The message of a bad cell `verticalAlign`: `Cell style: verticalAlign must be "top", "center" or "bottom"`.
