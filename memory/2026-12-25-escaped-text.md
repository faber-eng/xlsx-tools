# Text of the form `_xHHHH_`

In an `.xlsx` file, Excel reads `_x`, 4 hex digits (upper or lower case) and `_` as one character. `_X`, 3 digits and 5 digits are plain text. Excel reads from left to right: `_x0041_x0042_` is `Ax0042_`. Excel does not open a file with a plain `_x0000_`.

The writer puts `_x005F_` in the place of each underscore that starts such a form, also when 2 forms share an underscore. It does this after it removes the characters that XML cannot hold, because the removal can make a form. It cuts a cell text at 32,767 units before the escape. The limits of Excel count the text after the decode.

We tested each place in Excel. Both cases of hex digits give the same result.

| Place | Excel decodes | The writer |
|---|---|---|
| Cell text (inline) | Yes | Escapes |
| Shared string, and each run of a rich text alone | Yes | Writes none |
| Text result of a formula (`<v>`) | Yes | Escapes |
| Text in quotes in `<f>` | Yes | Escapes. A template formula stays as it is |
| Formula of a conditional format, `val` of a `cfvo` | Yes | Escapes |
| `<formula1>` of a data validation | Yes | Escapes |
| Sheet name, also in formulas and defined names | Yes | Escapes |
| Table name and table column name | Yes | Writes none. The template reads them decoded |
| Header and footer | Yes | Writes none |
| Number format code, also of a chart | Yes | Escapes |
| Series name of a chart (`<c:v>`) | Yes | Escapes |
| Title and axis title of a chart (`<a:t>`) | No | No escape |
| Alternative text of a picture | No | No escape |
| Formula of a chart (`<c:f>`) | No | No escape |

A chart formula names a sheet as Excel shows it, and a cell formula names it as `workbook.xml` has it. So the template fill escapes a chart formula before it compares the sheet names.

The check is one regular expression in `src/xml.ts`, beside the one of `escapeXml`. It costs less than an `indexOf` before a second pass. An output without such a form has the same bytes as before.

Run `test/excel/make-escaped-fixtures.ts` and `check-escaped.ps1` after a change of an escape.
