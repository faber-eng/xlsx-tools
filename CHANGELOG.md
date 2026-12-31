# Changelog

All changes to this package are in this file. The newest version is first.

Each version has these sections when they apply:

- **Added**: new features.
- **Fixed**: errors in earlier versions that this version fixes.
- **Changed**: changes that can make your output different. Each item tells you what to do.
- **Removed**: features or dependencies that the version removes.

## 0.39.1 (2027-01-01)

### Fixed

- **A date that Excel cannot store no longer becomes an empty cell.** A `Date` before 1900-03-01 or after 9999-12-31 is now text such as `1899-06-01`, as the README says. Before, the cell was empty and there was no error. If your data has such dates, for example dates of birth, check the files that you made.
- **A wrong value in a style no longer damages the file.** `textAlign`, `borderStyle` and `fontSize` now give an `Error` for a value that Excel does not know. Before, the writer put the value into the file without a check. If your program takes these values from users, update now.
- `skipRows` skips all its rows after a cell with a rowspan. Before, it stopped at the last row of the rowspan, so the next row could be too high in the sheet. Check your files if you use `skipRows` below a cell with a rowspan.
- A header row after `skipRows` inside a rowspan keeps the column types and formats of the header.
- **A damaged sheet no longer loses a row without an error.** When the start or the end tag of a row is missing or has a wrong name, the reader now gives `BAD_XML`. Before, it could drop the row or give it a wrong number. This applies to `.xlsx` and SpreadsheetML files.
- An `.xlsx` row or cell with an extension list (`extLst`) keeps its values, also when the list has elements with the names of rows or cells.
- A fault in the XML of a sheet after its last row no longer gives an error in a small sheet. A large sheet already gave none. The reader gives all rows in both cases. A wrong CRC-32 still gives `BAD_ZIP`.

## 0.39.0 (2026-12-30)

### Fixed

- A raw cell with `value: undefined` or without `value` is now empty, as with `null`. Before, the file got the text "undefined", also as the result of a formula and as the text of a link. With the type `number`, `date` or `boolean`, the writer stopped with an error that was not clear.
- A `bigint` or an object in a raw cell with the type `number`, `date` or `boolean` no longer stops the export with "text.trim is not a function".
- `writeObjects` writes an empty cell for an object whose `toJSON` gives `undefined`. Before, it wrote "undefined". An object without a prototype becomes JSON text and no longer stops the export.

### Changed

- **A raw cell that is not an object is now a `TypeError`.** Before, `writeRows([{ cells: ['Name', 5] }])` wrote "undefined" and lost the values. Use `{ value: 'Name' }`. A cell without `value` that has a field with a wrong name, such as `{ name: 'A' }`, and a row without `cells` are also a `TypeError`. The error names the row and the column.
- **A plain object or an array as the value of a raw cell is now JSON text**, as in `writeObjects`. Before, it was "[object Object]" or "1,2". To keep the old text, use `String(value)`.
- With `detectNumbers`, an object of a class in a raw header cell stays text, as a string there. Before, a text such as "1.5" became a number.
- **A function, a symbol, `link()` or `image()` as the value of a raw cell is now a `TypeError`.** Before, the file got a useless text. For a link or a picture, use the fields `link` and `image` of the cell. `writeObjects` also refuses a function or a symbol.

These rules apply to `writeRows` and `writeHeader`, and to `writeRows` of a template writer. There, a missing value keeps the cell of the template, as before.

## 0.38.2 (2026-12-29)

### Fixed

- `abort()` on an output stream that was already destroyed could stop the process. The stream sent its error later, and nothing listened. The same could happen with a template writer when the stream failed before the first write.
- `abort()` now ends a call that waits for `resolveImage`, for a picture stream, or for an output stream that closed without an event. Before, the call could wait for ever.
- An error of the `logger` at the end of an export or during the cleanup changes nothing now. Before, `end()` could reject although the new file was in place, or a temporary file could stay.
- When the writer cannot remove its temporary pictures, `end()` rejects before it replaces the old file. The output still gets the error, and the error names the folder.
- `abort(error)` after a good `end()` no longer writes "Export stopped" to the `logger`.
- When `abort()` runs already, a second `abort()` on an output path waits until the temporary file is gone. Before, it returned at once.
- The reader of `.xls` files needs less processor time for a long sheet without row blocks. Before, it could move up to 1,024 rows in memory for each new row. A file from Excel has row blocks, so it is not affected. The rows and the errors stay the same.

### Changed

- **An empty write after `end()` or `abort()` now always gives an error.** Before, two calls did nothing: `writeObjects([])` of `createXlsxWriter` and `addRows([])` of `createCsvWriter`. The other empty writes and each write with rows gave this error before.

## 0.38.1 (2026-12-28)

### Fixed

- A date in the last 8 milliseconds of the year 9999 is now a `Date`. Before, `9999-12-31 23:59:59.999` came back as the number 2958465.9999999884. Databases often use this value for "no end date".
- In a file with the 1904 date system, a cell with a date format and a value after 9999-12-31 now gives the number. Before, it gave a date with a year of 5 digits, such as 10004-01-01. This is the same rule as for the 1900 date system.
- A text of a date after 9999-12-31 23:59:59.999, such as `9999-12-31T24:00:00`, now stays text in each file format. Before, a reader could give a date in the year 10000, or a number. With `dates: false`, a date cell of an `.ods` or SpreadsheetML file still gives its serial number.
- A read stops at once when it goes past a limit, for example `maxCells` or `maxTextChars`. Before, it gave the same error, but it read the rest of the sheet first.

### Changed

- **A damaged file that also goes past a limit can now give `LIMIT`.** Before, it gave `BAD_ZIP`. If your code looks for `BAD_ZIP` to find a damaged file, look for `LIMIT` also. Without a limit error, a damaged part still gives `BAD_ZIP`.

## 0.38.0 (2026-12-28)

### Changed

- **A cell that shows an amount of time, such as 36 hours with the format `[h]:mm`, now gives the number of days.** Before, it gave a date in 1900. 36 hours is `1.5`, and hours are the value times 24. This is the value that Excel keeps. It applies to a number format with `[h]`, `[m]` or `[s]` and no year or day, in each file format. In an `.ods` file, the reader now reads the style of the cell to find this. See [UPGRADING.md](https://github.com/faber-eng/xlsx-tools/blob/main/UPGRADING.md).
- **An option with a wrong name is now an error.** Before, the library ignored it. For example, `jsonToXlsx` with `outputPassword` wrote a file without a password. Now it throws a `TypeError` that names the option and lists the right ones. An old output file does not change. The check also covers the entries of `columns` and `objectColumns`, and the options of `addSheet`, `addImage`, `addChart`, `toArray` and the template functions. See [UPGRADING.md](https://github.com/faber-eng/xlsx-tools/blob/main/UPGRADING.md).
- **`<br>`, `<p>`, `<div>` and `<li>` in a cell now start a new line, in each function that writes a table from HTML.** Before, `one<br>two` gave `onetwo`. See [UPGRADING.md](https://github.com/faber-eng/xlsx-tools/blob/main/UPGRADING.md).
- **A read of an `.ods` file with too many styles now fails with the code `LIMIT`.** The limits are 131,072 cell styles and 65,536 number formats for each part of the file. The names of the styles also have a limit of 4,194,304 characters together. The reader needs the styles to find a duration. With `dates: false`, such a file opens as before.
- **The HTML reader now ends a line at `</p>`, `</div>` and `</li>`.** Before, `<p>a</p>b` in a cell gave `ab`. Now it gives two lines, as in a browser.
- **The row height now counts the lines of a text with line feeds.** Before, a row without fixed column widths had the height of one line, so Excel hid the other lines. This also changes rows that do not come from HTML. A line in such a text now has 1.375 times the font size, so Excel shows the last line completely.
- **A date before 1904 in a SpreadsheetML file with the 1904 date system is now a date.** Before, 1902-05-05 gave the number -606. With `dates: false`, it still gives -606, the serial number of that system.
- **A tag, a text or a comment with more than 1,048,576 characters in an XML part of a workbook always fails with the code `LIMIT`.** Before, it failed with `BAD_XML`, or the reader read it. This depended on where a block of the file ended. If your code looks for `BAD_XML` to find such a file, look for `LIMIT` also.
- More than 65,490 different cell styles now cause a `WorkbookLimitError` with the code `LIMIT`. Before, this was a plain `Error`. The message is the same.
- A value of a conditional format with the wrong type, for example a rich text, now gives an error that lists the allowed types.

## 0.37.0 (2026-12-27)

### Changed

- **The unpacked sheet is smaller.** A text cell has `xml:space="preserve"` only when the text has white space at its start or end, as in the files of Excel. The values in the cells do not change. If a test of yours compares the XML of a sheet, update the expected XML.
- **A program that only writes files starts faster.** It loads about half of the files of the package. The code for `openWorkbook`, `readRows`, `readObjects`, `openTemplate` and the five conversion functions loads at their first call. The code for encrypted output loads at the first export with a password. A server can load this code at its start with `await openTemplate(Buffer.alloc(0)).catch(() => undefined)`, so that the first request does not wait. Some programs lose the access to the package after their start, for example with `chroot`, the permission model of Node.js or an update of the package. Such a program must make the first call before that. See [Load time](README.md#load-time).
- `XlsxTemplate` is now an abstract class in the types. `openTemplate` makes its objects, and `instanceof XlsxTemplate` works as before. Four internal methods are no longer in its type: `prepare`, `planFor`, `assertNotTemplateFile` and `release`.

## 0.36.0 (2026-12-26)

### Added

- **Comments on cells**, the notes of Excel. `comment(value, note)` puts a note on a value in `writeRows`, `writeObjects` and `writeHeader`. A note has a text (plain or `richText`), an author, a box size and `visible`. See [Comments](README.md#comments).
- **Comments from HTML** with the attributes `data-comment`, `data-comment-author`, `data-comment-width` and `data-comment-height`. Before, the writer ignored these attributes. Now a cell with `data-comment` has a comment.
- The types `CommentNote` and `CommentValue`.

A workbook without comments has the same bytes as before.

## 0.35.0 (2026-12-26)

### Added

- **Rich text in a cell.** `richText([...])` makes a cell from parts of a text, each with its own format. It works in `writeRows`, `writeObjects`, `writeHeader` and template areas. A run takes `bold`, `italic`, `underline`, `strike`, `color`, `fontSize` and `verticalAlign`. See [Rich text](README.md#rich-text).
- **Rich text from HTML** with the option `richText: true`. The tags `<b>`, `<i>`, `<u>`, `<s>`, `<sub>`, `<sup>`, `<span>` and their synonyms make the runs. The option is `false` by default. Without it, the output has the same bytes as before.
- The types `RichTextRun` and `RichTextValue`.

## 0.34.1 (2026-12-26)

### Fixed

- **Text of the form `_xHHHH_` keeps its characters.** In an `.xlsx` file, Excel reads `_x`, 4 hex digits and `_` as one character. Older versions did not escape such text. The cell text `a_x0041_b` showed as `aAb`, and `file_x0020_name` showed as `file name`, in Excel and in the reader. With the text `_x0000_`, Excel did not open the file. The writer now puts `_x005F_` in the place of the first underscore of each such form.
- The fix applies to cells, headers, formulas and their text results, links and dropdown lists. It applies to conditional formats, sheet names, number formats and chart series names. It applies to all functions that write them, template fills included. The text of a template stays as it is in the file.
- A file of an older version stays as it is. To fix it, make the file again.
- The reader now reads each run of a rich text alone, as Excel does. Before, a form in 2 runs became one character.
- The reader now gives each sheet name as Excel shows it. `openTemplate` now does this for sheet names, `{{key}}` cells, table names and table column names.

### Changed

- **Remove your own escape.** A program that gave `_x005F_x0041_` to get the text `_x0041_` now gets `_x005F_x0041_`, exactly as given. Remove the escape from that program.
- A sheet name, a table name or a key that holds `_x005F_` in the file now has the shorter name of Excel. Use that name in the options and in `values`.

## 0.34.0 (2026-12-26)

### Added

- **Sheet protection.** The new option `protection` of `createXlsxWriter` and `addSheet` protects a sheet as "Protect Sheet" in Excel does, with an optional password and a list of allowed actions. `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx` take it too. It stops an accident. It is not security. See "Protect a sheet" in the README.
- Unlocked cells: `locked: false` in the style of a cell or in `columns`, and `data-locked="false"` in HTML.
- **Conditional formats.** The new option `conditionalFormats` of `createXlsxWriter` and `addSheet` adds cell value rules, color scales and data bars to a sheet. A range such as `C2:C` ends at the last row of the sheet. `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx` take it too. See "Conditional formats" in the README.

### Changed

- A value of `columns[].locked` that is not `true` or `false` is an `Error`. Older versions ignored the field.

## 0.33.0 (2026-12-26)

### Added

- **Write files with a password.** The option `password` of `createXlsxWriter` makes an `.xlsx` file that needs a password to open (AES with a key of 256 bits and SHA-512). `csvToXlsx`, `jsonToXlsx`, `convert`, `convertToFile`, `convertToBuffer`, `convertStream`, `createStreamProcessor` and `createWriter` of a template take it too. In `xlsToXlsx`, the option has the name `outputPassword`. A stream gets its first byte only in `end()`. See "Write a file with a password" in the README.
- The command line takes the password of an `.xlsx` output from `--output-password-file <file>` or from the variable `XLSX_TOOLS_OUTPUT_PASSWORD`.

### Changed

- The option `password` of a function that writes a file caused a `TypeError` in 0.32.0, and older versions ignored it. Now it protects the file. If your code gives this option by mistake, remove it.
- A value of `password` that is not `undefined` and not a valid password causes a `TypeError`.
- With `XLSX_TOOLS_OUTPUT_PASSWORD` set, a conversion to CSV or JSON now fails. Remove the variable for such a conversion.

## 0.32.0 (2026-12-26)

### Added

- **Read files with a password.** The new option `password` opens encrypted `.xlsx` files (AES) and `.xls` files (RC4). `openWorkbook`, `readRows`, `readObjects`, `xlsxToCsv`, `xlsxToJson` and `openTemplate` take it. In `xlsToXlsx`, the option has the name `sourcePassword`. Memory use stays flat, and the reader writes no decrypted byte to the disk. The output of a conversion or a template fill has no password. See "Read a file with a password" in the README.
- The command line takes the password from `--password-file <file>` or from the variable `XLSX_TOOLS_PASSWORD`. It has no `--password` option, because other users of the computer can see the arguments of a process.
- The error code `WRONG_PASSWORD`.

### Changed

- `XlsxReadError` has the new code `WRONG_PASSWORD`. If your code has a `switch` over all codes, add a case.
- A file that has only a protected structure, and no password to open, caused `ENCRYPTED` before. It now opens.
- The message of `ENCRYPTED` for `.xls` and `.xlsx` files now names the option `password`.
- An option `password` in a function that writes a workbook, for example `csvToXlsx` or `createXlsxWriter`, causes a `TypeError`. The library ignored it before, so JavaScript code could get a file without protection and no error.
- An `.xls` file with XOR obfuscation now causes `UNSUPPORTED` and not `ENCRYPTED`. Save it again in Excel.

### Fixed

- The open of a very large compound file now gives the event loop a turn. Timers and requests of a server do not wait until the open ends.

## 0.31.0 (2026-12-25)

### Added

- **Read `.ods` files.** `openWorkbook`, `readRows`, `readObjects`, the conversions and the command line now read OpenDocument spreadsheets, for example from LibreOffice Calc. Memory use stays flat. The reader gives values and the results of formulas. It does not give the formulas, and it does not open files with a password. See "Read an .ods file" in the README.

### Changed

- `workbook.format` and the type `WorkbookFormat` have the new value `'ods'`. If your code has a `switch` over all formats, add a case.
- An `.ods` file caused an error before. It now opens.
- Two error messages for files that are not a workbook now name `.ods`. The codes did not change.

### Fixed

- A SpreadsheetML file with a date before 1900 gave a wrong value. For example, `0050-06-01` gave a date in 1950. Such a date now stays text, because Excel has no number for it. The dates 1899-12-30 and 1899-12-31 still hold a time only.
- **A new output file costs less processor time.** Since 0.30.0, the library made and caught three errors for each new file. This was a cost for programs that write many small files. A smaller cost stays: small CSV files still need more processor time than in 0.29.1.

## 0.30.2 (2026-12-25)

Update to this version if you open files from users.

### Fixed

- **Security: a small bad file could use hundreds of megabytes of memory and stop the process.** A short text, for example a cell, a sheet name or a style ID, kept a large part of the file in memory. A normal file has many texts in each part, so it does not show this. The reader had this problem for `.xlsx`, SpreadsheetML and HTML files. It was also in the conversions that read these files, and in `openTemplate`. Files in the `.xls` binary format did not have it.
- A template with an element name longer than 1,024 characters now fails with the code `LIMIT`. The same applies to more than 1,048,576 characters of namespace declarations in scope.
- The reader gave a wrong date for a date text with a time that does not exist. For example, `2026-12-05T25:00:00` gave 01:00 on the next day. Such a text now stays text, as in the writer. `24:00:00` gives the start of the next day, now also in SpreadsheetML files.

## 0.30.1 (2026-12-24)

### Fixed

- **Exports to a new path are fast again.** Since 0.30.0, the library waited for the disk one time for each file. It now waits only when an old file exists, because there is nothing to protect without one. In our test with 100 files of 2,000 rows, each new file took approximately 23 ms, and 77 ms in 0.30.0. After a power failure, a new file can be empty or incomplete, as in 0.29.1. An export that replaces an old file keeps the wait and its cost.

## 0.30.0 (2026-12-24)

### Changed

- **A failed export keeps the old output file.** This applies to each function that writes to a path: `createXlsxWriter`, `createCsvWriter`, `createStreamProcessor`, `convert`, `convertToFile`, `convertStream`, the conversions, the templates and the command line. The library makes a temporary file in the same folder and renames it at the end. Before, a failed export or an `abort()` removed the old file. What you must know:
  - **The new file can give more people access than the old file**, because it does not keep access lists. If you limit who can read a report, limit the folder, or pass `fs.createWriteStream(path)`. See "The output file" in the README.
  - An export now fails when the user cannot make a file in the folder. It also fails when a container mounts only the output file. Mount the folder, or pass a stream.
  - On Windows, the end fails when another program has the old file open. Before, the library could overwrite the file in some of these cases.
  - The old and the new file need disk space at the same time. A stopped process can leave a file with the name `.xlsx-tools-<16 hex characters>.tmp`.
  - The output path has no file that grows. A program that watches the size of the file sees nothing until the end.
  - A program that writes many small files is slower, because the library waits for the disk one time for each file. In our test, each file with 2,000 rows took approximately 61 ms, and 20 ms in 0.29.1. This line was not in the first text of this release. See "The output file" in the README.
- `createXlsxWriter` and `createCsvWriter` throw at once when they cannot open the output path, for example when the folder is missing. Before, the first write or `end()` failed. If the call is not in your `try` block, move it there.
- An `abort()` during `end()` now has an effect: the export stops when the file is not complete yet. Else `abort()` waits for the end. Before, `createXlsxWriter` did not do this.
- `createStreamProcessor` can use more processor time when a program writes files one after the other and never waits between them. The largest difference in our measurements was 8%.

### Fixed

- A failed export to a device or a pipe tried to remove the device or the pipe.

## 0.29.1 (2026-12-23)

### Fixed

- **A conversion to its own input file lost data.** With the same file as the input and the output, `csvToXlsx` could give a file with only a part of the rows and no error. `jsonToXlsx`, `xlsToXlsx`, `xlsxToCsv`, `xlsxToJson` and a template fill could remove the input file. All versions with these functions have this problem. Now each function stops with an error before it changes the file.
- An `abort` after `process.chdir()` could remove a file with the same name in the new folder, and leave the partial file in the old folder. The writers, the conversions and the option `tempDir` now keep the folder of the start.
- The command line compared only the text of the two paths. It now also finds a link and a different spelling of the same file.

### Changed

- The same path as input and output is now always an error: `ConvertError` with the code `BAD_OPTION`, or `XlsxReadError` with the code `IO` for a template. Before, this often worked for a small file, and a larger file lost data. If your code does this, write to a new file, then rename it.

## 0.29.0 (2026-12-23)

### Changed

- **Three limits are now on by default.** A small file could make much work, because all limits were off. These limits now stop it with the code `LIMIT`:
  - `maxTextChars`: 1,073,741,824 (1 GiB) in `openWorkbook`, `readRows`, `readObjects`, `xlsxToCsv`, `xlsxToJson` and `xlsToXlsx`.
  - `maxCells`: 500,000,000 in the same functions.
  - `maxOutputBytes`, a new option: 4,294,967,296 (4 GiB) in `xlsxToCsv` and `xlsxToJson`.

  If you read or convert trusted files that are larger, set a higher value, or `Infinity` for no limit. The text limit and the cell limit count all `rows()` calls of one open workbook. A server that reads files from users sets lower values. See "Read files from users" in the README.
- **The writers that take data as text have a cell limit.** `csvToXlsx` and `jsonToXlsx` (`maxCells`) stop at 500,000,000 cells with a `WorkbookLimitError`. `convert`, `convertToFile`, `convertToBuffer`, `convertStream`, `createStreamProcessor` and the HTML input of `createXlsxWriter` and of a template writer (`maxHtmlCells`) do the same. `writeRows` and `writeObjects` do not change.
- `maxCells` counts a row without a cell as one slot. Before, a blank row did not count, so nothing stopped a small file with many sheets of blank rows (`blankRows: true`).
- The command line uses the same defaults. A large conversion that worked before can now stop. Give a higher value, or `none`.
- `convert`, `convertToFile` and `convertStream` calculate the width of the table before they open the output file. After an error in that step, an old file at the path does not change. Before, the function left an empty file.

### Added

- `maxOutputBytes` for `xlsxToCsv` and `xlsxToJson`, and `--max-output-bytes`.
- `maxCells` for `csvToXlsx` and `jsonToXlsx`.
- `maxHtmlCells` for `createXlsxWriter`, the `createWriter` of a template and the functions that take HTML. It counts only the cells that HTML input makes.
- `Infinity` sets no limit for `maxTextChars`, `maxCells`, `maxHtmlCells` and `maxOutputBytes`. Each `--max-...` limit option takes `none`.

### Fixed

- `xlsToXlsx` used much CPU time for a file with cells far to the right. It now makes a cell only for a value. The output does not change.

## 0.28.8 (2026-12-22)

### Changed

- A template key cannot start or end with an invisible character. The first dot of a key such as `{{items.price}}` cannot have one next to it. Before, a `{{date}}` cell with a zero width space before `date` was a marker with a different key, and the fill left the column empty. Now the cell is plain text, the same as `{{ date }}`. The characters are U+00AD, U+061C, U+180E, U+200B to U+200F, U+202A to U+202E, U+2060 to U+206F and U+FEFF. An invisible character at another place in a key does not change. If the library does not find a marker that looks right, type the cell again.
- The template writer gives named errors where it gave a plain `Error`. If your code compares the class or the name of these errors, change it. The messages do not change.
  - A row with more cells than the area has columns: `TemplateError` with the new code `TOO_MANY_CELLS`.
  - A header row, a picture in the rows, or a picture in `values`: `TemplateError` with the code `UNSUPPORTED_FEATURE`.
  - More than 65,490 cell styles, because the fill adds styles for dates: `XlsxReadError` with the code `LIMIT`.
- The README says which parts of a template the library checks. The library copies the other parts as they are.

## 0.28.7 (2026-12-21)

### Fixed

- A template part with XML that a strict parser refuses opened, and the fill copied it into a file that Excel cannot open. Now the open gives `XlsxReadError` with the code `BAD_XML` and a message that names the part and the problem. These parts fail:
  - a reference that is not `&amp;`, `&lt;`, `&gt;`, `&quot;`, `&apos;` or the number of a character that XML allows (`&#1;`, `&#xD83D;&#xDE00;`, `&nbsp;` and a bare `&` fail): `a reference is not valid`.
  - a `<` in an attribute value: `an attribute value has the character <`.
  - the characters `]]>` in text: `text has the characters ]]>`.
  - two hyphens together in a comment, also `--->` at the end: `a comment has two hyphens together`.
  - a processing instruction with a name that is not valid, such as `<?1a?>` or `<?XML?>`: `a processing instruction has a name that is not valid`.
  - an XML declaration that is not at the start of the part, that is not valid, or that names an encoding that is not UTF-8.
  - a namespace declaration that binds a prefix to an empty name, declares the prefix `xmlns`, or uses the names of the `xml` and `xmlns` namespaces: `a namespace declaration is not valid`.
  - two attributes with the same namespace and the same local name: `an element has the same attribute twice`.
  - no white space between two attributes: `attributes are not separated by white space`.
  - a name with a character that is not a name character of XML 1.0, such as `a$b` or `a×b`.
- A part that declares the encoding ISO-8859-1 with only ASCII text opened. Now it fails with `the XML declaration names an encoding that is not UTF-8`.
- A byte order mark that came in two reads was not removed. The open of a template then failed with `text is outside the root element`. This fix also applies to the readers.
- A zip entry with a bad CRC-32 and also a problem in its data gave the error of the data. An example is `BAD_VALUE` for a bad row number. Now a damaged entry gives `BAD_ZIP`, whatever else is wrong in its data. After an error in the data, the library reads the rest of the entry to check it. This applies to the template open and to the readers. A size limit during this read keeps the error of the data.
- The first problem in the file wins. The check of the prefixes and the check of two attributes with the same namespace run at the end of a start tag. The strict XML rules do not apply to the readers. The Go port has the same rules.

## 0.28.6 (2026-12-21)

### Fixed

- A template part with a name such as `q:1b`, `q:-b` or `q:.b` opened. After the colon, the name started with a character that cannot start a name. The fill copied the name into a file that a strict XML parser refuses. Now the open gives `XlsxReadError` with the code `BAD_XML` and the message `<part> is not valid XML: an element or attribute name is not valid`. The part after the colon must start with a letter, `_` or a character above U+007F, the same rule as the Go port. The readers do not change.

## 0.28.5 (2026-12-21)

### Fixed

- A template part with bytes that are not UTF-8, or with a character that XML does not allow (for example U+0000 or U+001F), opened. The library changed the bad bytes to U+FFFD, or copied the character, and the output was wrong or did not read. Now the open gives `XlsxReadError` with the code `BAD_XML`. The message is `<part> is not valid XML: the part has bytes that are not UTF-8` or `<part> is not valid XML: the part has a character that XML does not allow`. If a part has two problems, the first one in the file wins. Tab, line feed and carriage return stay allowed. The readers (`readRows`, `openWorkbook` and the others) do not change.
- A template part opened when a name had more than one colon, or a colon at the start or at the end (`a:b:c`, `:a`, `a:`, `r:id:`, `xmlns:`). The output did not read. Now the open gives `BAD_XML` with the message `<part> is not valid XML: an element or attribute name is not valid`.
- A template part opened when an element or attribute had a prefix with no `xmlns:` declaration in scope (`<q:a/>`). Now the open gives `BAD_XML` with the message `<part> has an element or attribute with a prefix that is not bound`. The prefix `xml` is always bound. A declaration on the same element counts. A prefix that is bound, but not to the main namespace, keeps its message.
- A sheet with a form control or an OLE object gave `BAD_XML` with the message `<part> has a row after the end of the sheet data`. The anchor of the control has an `xdr:row` element. Version 0.28.4 had this error. Now only a `row` element of the main namespace counts as a row. The template gives the right error again. This is `ACTIVE_CONTENT` when the package has active content, for example `ctrlProp` or OLE object parts. Otherwise it is `UNSUPPORTED_FEATURE` for the control or the OLE object.

## 0.28.4 (2026-12-20)

### Fixed

- A template with a part that is not well formed XML opened and filled, and the output did not read. Now the open gives `XlsxReadError` with the code `BAD_XML`. An end tag must name the open element (`</>` fails). A name must be valid (`<0>` fails). A part has one root element. Text cannot be outside the root element. A worksheet without the end of its `sheetData`, or with a `row` after it, also gives `BAD_XML`. The check covers the worksheets, the workbook, the relationships, the content types, the styles, the tables, the drawings and the charts of the template.
- A template that used a prefix for its elements (for example `<x:row>`) filled into a file with elements of mixed form. Now the elements that the fill writes use the prefix of the main namespace that is in scope. This covers the rows, the cells, the added merges, the hidden names and the new styles. A template with a prefix that the main namespace does not use gives `XlsxReadError` with the code `BAD_XML` when you open it.
- An element with the same attribute twice (for example `<row r="2" r="2">`) opened and filled into a file that was not well formed. Now the open gives `XlsxReadError` with the code `BAD_XML`.
- A template part can have 1,024 namespace declarations in one element, and 1,024 in scope together. A part with more gives `XlsxReadError` with the code `LIMIT` when you open it. Before, deeply nested declarations used much time and memory.

## 0.28.3 (2026-12-20)

### Fixed

- A cell with a `{{key}}` text outside a `row` element now gives `XlsxReadError` with the code `BAD_XML` when you open the template. Before, the open passed and the plan gave a different error.
- A row without the `r` attribute after row 1,048,576 now gives `XlsxReadError` with the code `BAD_VALUE`. Before, the row got the number 1,048,577.
- A table can have a `headerRowCount` or a `totalsRowCount` that is negative, is not a whole number, or is more than 1,048,576. When this table is the area, the open now gives `TemplateError` with the code `NO_AREA`. Before, the template opened with a wrong row.
- The limit `maxUncompressedBytes` for the text of shared formulas now counts all sheets of the template together. Before, each sheet had its own count, so a template with many sheets could use many times the limit. The message of the `LIMIT` error now says that the count is for all sheets, and it names the sheet where the count passed the limit.

### Docs

- The README has a new section, "Template fill speed". It compares the template fill with three other libraries on the bench box, and it lists what each fill keeps.

## 0.28.2 (2026-12-20)

### Fixed

- A fill that adds merged cells (`colspan` or `rowspan`) to a sheet with no `mergeCells` element did not move the references of the first element after the data. This is a `conditionalFormatting`, a `dataValidations`, a `hyperlinks`, a `rowBreaks` or a similar element. The range kept the old rows, or the formula moved and the range did not. The output had no error. The library now writes the `mergeCells` element and then moves the references of that element in the same way as without merges.
- A row number in the sheet XML that is not a whole number from 1 to 1,048,576 now gives `XlsxReadError` with the code `BAD_VALUE`. A shared formula index that is not a whole number gives the same error.
- A row with more than 16,384 cells now gives `XlsxReadError` with the code `LIMIT`.
- In `writeRows`, `writeChunk` and `writeObjects`, an empty string `''` now keeps the cell of the template, as the README of 0.28.1 says. Before, it cleared the cell and its formula. `null` and `undefined` keep the cell as before.

## 0.28.1 (2026-12-20)

### Fixed

- A template cell such as `{{ date }}`, `{{date }}` or `{{\u00a0date}}` is no longer a marker. A key that starts or ends with white space leaves the cell as plain text, as the README says. `{{first name}}` stays a marker.
- The message for a zip entry name that is not valid UTF-8 shows the first 80 characters of the name. The Go version does the same.

### Documentation

- The README now says when a failed fill leaves an existing output file. An error that comes while the library builds the plan (`UNSUPPORTED_FEATURE`, `LIMIT`, `NO_AREA` or `BAD_AREA` from the analysis) leaves it untouched. An error after the output opened (`UNKNOWN_KEYS`, `NO_KEYS`, `AREA_ORDER`, the row limit or a write error) removes the output file, also a file that existed before. This replaces the sentence in 0.28.0.
- An empty string `''` keeps the template cell in `writeRows`, as `null` and `undefined` do.
- After `end()` or `abort()`, the write methods and `end()` fail with `CLOSED`. `abort()` after `end()` does nothing.
- For `{{sales.amount}}`, the key of `writeObjects` is `amount`.
- The README lists the defaults and the errors of the `createWriter` options and of the `openTemplate` limits.
- Only a formula on a sheet with an area that refers to a later area needs a hidden name. The library rewrites all other sheets at the end with the final row numbers.

## 0.28.0 (2026-12-20)

### Added

- `openTemplate` fills a template. A template is an `.xlsx` or `.xltx` file with `{{key}}` cells in one row. You write the rows with `writeRows`, `writeObjects` or `writeChunk`. The library keeps the style of the row, repeats its formulas, and moves everything below it. Charts, tables, merges, conditional formats and data validations follow. The memory stays flat. A cell that waits for its formula holds at most 4,194,304 characters of comments, processing instructions, CDATA and text. Past that, the fill fails with `LIMIT`.
- A `{{key}}` cell with a key in the option `values` is a single value. A marker such as `{{sales.amount}}` belongs to the area `sales`. A template can have many areas. Use `writer.area(name)`. Fill the areas in the order of the sheets, or the writer fails with `AREA_ORDER`.
- A formula above an area that refers to the area, for example a grand total, works. The library writes a hidden name (`_fill_1`) and defines it after the last row.
- `TemplateError` has the codes `NO_AREA`, `BAD_AREA`, `NO_KEYS`, `UNKNOWN_KEYS`, `UNSUPPORTED_FEATURE`, `MACROS`, `ACTIVE_CONTENT`, `MISSING_VALUE` and `AREA_ORDER`.
- `writeObjects` ignores a key that no column has. But an object with keys and no key of the area fails with `UNKNOWN_KEYS`. A table area also accepts a key that differs only in upper and lower case, when exactly one column has that name.
- `template.markers` lists each `{{key}}` cell as `{ key, area, sheet, cell }`. Use it when `template.areas` is empty, because the areas depend on `values`.
- The output has no result of a formula. The library removes the stored result of each formula cell and sets the workbook to calculate when it opens. Excel and LibreOffice show the results. A reader that does not calculate gets no value for a formula cell.
- The library opens the output file at the first write, after it checked the areas. A fill that fails a rule of the template leaves an existing file untouched.
- After `template.close()`, an open writer of the template fails with `CLOSED`.
- A template fails with `ACTIVE_CONTENT` when it has external links, OLE objects, form controls, data connections, macro sheets or web extensions. It also fails when it has a relationship to another file. Hyperlinks are the exception. A picture link with a `cid:` target is an exception too, because it cannot reach a file or the network. The option `allowActiveContent` copies the active parts.
- The template limits are: a source of 64 MiB (`maxSourceBytes`) and 256 MiB of inflated bytes in each pass (`maxUncompressedBytes`). A template has 20,000 zip entries, 16,384 markers, 64 areas and 65,536 hidden names at most. A formula has 8,192 characters at most. The shared formula table holds 65,536 masters and 32 MiB at one time. A feature that the library cannot move fails with `UNSUPPORTED_FEATURE`.
- A template with a cell that has its `<v>` value before its `<f>` formula fails with `BAD_XML`. The message names the cell and the sheet. Excel writes the formula first. Save the template again in Excel.
- A template with a zip entry name that is not valid UTF-8 fails with `BAD_ZIP`. The Go version refuses the same names.
- The example `examples/28-fill-template`.

### Fixed

- The reader now uses the plain attribute when an element has the same attribute with and without a prefix, for example `r` and `x:r`. For relationship ids it uses the `r:id` attribute.

## 0.27.2 (2026-12-19)

### Fixed

- The HTML input of the writer now stops reading a chunk when a row passes 16,384 cells. Version 0.27.1 kept its memory small but still read the rest of the chunk before the error. Now the error comes at once. The error and its message are the same.

### Documentation

- The `examples/` folder has 15 new examples (13 to 27). They are the examples of the website. CI runs each one and compares its output with a checked file.

## 0.27.1 (2026-12-19)

### Fixed

- The HTML input of the writer (`createXlsxWriter`, `writeChunk`, `addRows`, `convert`, `convertToFile` and the `html` template) held all the cells of a row in memory until the `</tr>` tag. Only then did it check the limit of 16,384 columns. A row with millions of `<td>` tags used a large amount of memory before the error. Now the writer stops when the 16,385th cell closes. The error and its message are the same as before: `Row N has more than 16384 columns.` A row with exactly 16,384 columns still works. The reader is not changed.

## 0.27.0 (2026-12-19)

### Changed

- The package has no runtime dependencies. It does not use `fflate` and `htmlparser2` any more. The zip writer is new (`src/zip-writer.ts`). It supports Zip64 in the central directory and for entries that ask for it. The workbook writer still refuses a file or an entry of 4 GiB or more, as before. The CRC-32 is faster when the runtime has no `zlib.crc32`.
- New option `backgroundCompression` (default `false`) for `createXlsxWriter`, `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx`, and for `convert` and `convertToFile` with a file path. With `true`, the writer compresses the sheets, the drawings and the pictures in a zlib stream in the thread pool of libuv. It does not compress on the main thread. On Node.js, the delay of the event loop is about 4 times lower with 4 exports at the same time. The p99 is 36 ms, and 158 ms with the default. The option uses more CPU time when the process has 2 or more CPUs. With 2 CPUs, it used 33% to 42% more. With 1 CPU, it costs nothing. On Bun, there is no clear gain. The files are about 6% smaller, because the stream has no sync flush after each chunk. Use it for servers where many exports run in one process. Use it when the delay of the event loop is important. The default compression is the same as in 0.26.0. Each chunk of 64 KiB goes through `deflateRawSync`, and the compressed bytes of each part are the same. `createStreamProcessor` and `convert` to a buffer always use the sync compression.
- `WritableSink.flushed()` no longer hangs when the output emits `drain` before your code calls `flushed()`.
- The HTML input of the writer (`createXlsxWriter`, `writeChunk`, `addRows`, `convert` and the `html` template) now uses the same tokenizer and the same table rules as the HTML reader. The output is the same for well-formed tables. These cases are different:
  - A `td` or `th` that follows an unclosed inline element (`<td><b>a<td>b`) now starts a new cell. Before, the text of both cells joined.
  - A `table` after a closed row of a table (without a cell between them) is now a sibling table, and the writer writes its rows. Before, the writer dropped its rows.
  - A `td` or `th` outside a `tr` now makes a row, also in a fragment that has no `table` tag. Before, the writer dropped the cell.
  - The text of `script`, `style`, `textarea`, `title`, `xmp`, `iframe`, `noembed`, `noframes` and `noscript` elements is not cell text. Before, the text of `textarea`, `title`, `xmp` and the other elements was cell text.
  - Input that ends inside a comment, a declaration, a raw text element (`script`, `style`, `textarea`, `title`, `xmp`, `iframe`, `noembed`, `noframes` or `noscript`), a `plaintext` element or a quoted attribute value is now an error. The message says `ends inside`. Before, the writer gave no error, and rows in the rest of the input could be lost. Close the element or the comment, or remove the cut-off end of the input.
  - A tag with more than 256 attributes, and tables nested more than 16 levels deep, throw a `WorkbookLimitError`. A stray closing `table` tag does not end a fragment.
  - A `<` at the end of the input is text. Before, the writer dropped it.
  - Named and numeric references give the same text as before, also without a semicolon (`&amp`, `&#169`) and in upper case (`&AMP;`, a legacy name of HTML 5).
- The HTML reader decodes more references. It knows the 2,231 names of the WHATWG HTML standard (before: 143 names), so `&le;`, `&ge;`, `&ne;`, `&infin;`, `&alpha;`, `&check;`, `&rArr;` and `&hearts;` are now characters and not text. Names are case sensitive. The 106 legacy names work without a semicolon (`&amp`, `&copy`, `&AMP`). A numeric reference works without a semicolon (`&#169`, `&#x41`). In an attribute value, a legacy name without a semicolon stays as text when a letter, a digit or `=` follows. A file that has the text `&amp` or `&#169` and means it as text now gives `&` or `©`. Write `&amp;amp` for the text `&amp`. The SpreadsheetML reader is the same as before.
- The workbook writer refuses a file or an entry of exactly 0xFFFFFFFF bytes, and the zip writer refuses an entry of that size without Zip64. Before, the check allowed it, and the entry got a Zip64 record in a zip32 file.
- The zip writer refuses a new entry while an earlier entry is open, with an error to the callback. The workbook writer never does this.

## 0.26.0 (2026-12-18)

### Added

- `createCsvWriter(output, options?)`: a streaming CSV writer. `output` is a file path or a `Writable`. The methods are `addRow(values)`, `addRows(rows)`, `end()` and `abort(error?)`. Each call waits for the output, so memory stays flat for any number of rows. `end()` gives `{ rows, bytes }`. After `end()`, after `abort()` and after an error, each call rejects, and the writer removes the partial file or destroys the stream.
- The options of `createCsvWriter` are `delimiter` (`,`), `bom` (`true`), `escapeFormulas` (`true`), `lineEnding` (`'\r\n'`) and `dateTimeZone` (`'local'`). A value has the same text as in `xlsxToCsv`. Quoting follows RFC 4180. A row has 16,384 fields at most (`TOO_MANY_FIELDS`). A bad option is a `ConvertError` with the code `BAD_OPTION`, and a value of another type has the code `BAD_VALUE`.
- The package exports the types `CsvWriter`, `CsvWriterOptions`, `CsvWriteResult` and `CsvValue`.

### Fixed

- The reader gave a wrong date for a date text with a year from 0 to 99, for example `0050-06-01`. `Date.UTC` and the `Date` constructor shift these years to 1900 to 1999, so the reader gave 1950. Now the reader gives the `Date` of the year in the text, as the Go version does. This applies to the text cells of `.xlsx` files and to the HTML and tab-separated files that the reader types, with `dateTimeZone` `'utc'` and `'local'`. The writer and `csvToXlsx` keep a date text before 1900-03-01 as text, as before.

## 0.25.1 (2026-12-18)

### Changed

- Documentation only. The README has new benchmark numbers from one run of version 0.25.0. The run used Docker, 1 CPU, 2 GB of memory, Node.js 26.15.0 and Bun 1.4.5. Each number is the median of 5 runs.
- The npm package has more search keywords. There is no code change.

## 0.25.0 (2026-12-17)

### Added

- `.toArray({ maxRows })` on the result of `readRows` and `readObjects`, and on `workbook.rows()` and `workbook.objects()`. It collects a small sheet in an array: `ReadRow[]` or `ReadObject[]`. The result is still an async generator, so `for await`, `next()` and `[Symbol.asyncIterator]()` work as before. The whole sheet stays in memory. `maxRows` is 100,000 by default and must be a whole number from 1 to 1,048,576, else the call is a `TypeError`. Past the limit, the reader stops at once, closes the source and throws an `XlsxReadError` with the code `LIMIT`. The message tells you to set a higher `maxRows` or to use `for await`. There are no `load...` functions: `read...` always streams.
- The package exports the types `ReadStream` and `ToArrayOptions`. The guide has a new section, "A small lookup sheet and a large data sheet".
- The option `state` of `addSheet` and the option `sheetState` of `createXlsxWriter` (for the first sheet). The values are `'visible'` (default), `'hidden'` and `'veryHidden'`, the same as the `SheetState` type and `sheets[].state` of the reader. At least one sheet must stay visible: if all sheets are hidden, `end()` throws an `Error` and removes the partial file. A value that is not one of the three is an `Error`. When the first tab is not visible, the writer writes `activeTab` and `firstSheet` of the workbook view for the first visible tab. A workbook with only visible sheets is byte for byte the same as before. The new sheets of `sheetOverflow: 'newSheet'` are always visible. The conversions (`csvToXlsx`, `jsonToXlsx`, `xlsToXlsx`) write one visible sheet, so they refuse `sheetState` with `BAD_OPTION`.
- The functions `convert`, `convertToFile`, `convertToBuffer`, `convertStream` and `createStreamProcessor` take the options `autoWidth` and `maxColumnWidth`, as `createXlsxWriter` does. Their option type is now `HtmlConvertOptions` (`CellTypingOptions` with these two options), and `StreamOptions` extends it. The package exports `HtmlConvertOptions`. These functions have no fixed widths, so `autoWidth: true` is the same as no value. A bad value is an error. Before, the functions ignored these options.

### Changed

- The return type of `readRows`, `readObjects`, `workbook.rows()` and `workbook.objects()` is now `ReadStream<T>`, which extends `AsyncGenerator<T, void, undefined>`. Code that uses these functions does not change.
- `csvToXlsx` and `jsonToXlsx` with `types: true` now type a date and time with `Z` or an offset. Before, they kept it as text. The reader with `types: true` now gives a `Date` for such text in an HTML table or in tab-separated text. The `Date` has the UTC date and time of the text. Before, the cell was text. A cell of type `d` in an `.xlsx` file with `Z` or an offset also gives the UTC clock time now. `dateTimeZone` decides the `Date`, as for all other date cells. Before, it gave the exact instant.

### Fixed

- Date text with a `Z` or an offset (for example `2026-12-05T14:30:00Z` or `2026-12-05T14:30:00+02:00`) now gives the UTC date and time in the cell. This is also true when the computer has another time zone. Excel has no time zones, so the cell holds the UTC clock time. Before, the writer converted the instant to the local time of the computer when `dateTimeZone` was `'local'`. The cell then changed with the time zone of the computer. This applies to the type `date` or `datetime` of a column, a cell or a header, and to `types: true` of `csvToXlsx` and `jsonToXlsx`. A text with an invalid offset (for example `+24:00`) now stays text.
- `xlsxToCsv` and `xlsxToJson` now give the name of the sheet that they read in `sheet` of the result. Before, the name was `workbook.sheets[sheet ?? 0].name`. When a chart sheet came first, the rows came from the first worksheet, but the result named the chart sheet.
- A cell style with a `verticalAlign` that is not `top`, `center` or `bottom` is now an `Error` with the message `Cell style: verticalAlign must be "top", "center" or "bottom"`. Before, the writer checked only the `verticalAlign` of a column. A bad value in a cell gave a file that Excel could not open.

## 0.24.0 (2026-12-17)

### Added

- The reader reads HTML, SpreadsheetML and tab-separated text in Shift_JIS, EUC-JP, GBK, GB18030, Big5, EUC-KR and all 28 WHATWG single-byte encodings. Examples are windows-1250, windows-1251, ISO-8859-2, ISO-8859-15 and KOI8-R. It finds the encoding from the `<meta charset>` of an HTML file or from the XML declaration of a SpreadsheetML file. A tab-separated file has no declaration, so use the `encoding` option for it. A byte that the encoding cannot decode gives U+FFFD.
- The option `encoding` for `openWorkbook`, `readRows`, `readObjects`, `xlsxToCsv` and `xlsxToJson`. It takes a WHATWG label, for example `'shift_jis'`, `'sjis'`, `'gb2312'` or `'latin1'`, in any case. The order is: byte order mark, then the `encoding` option, then the `<meta charset>` or the XML declaration, then the sniff of the bytes. The option has no effect on `.xlsx` and `.xls` files. A label that the reader does not know is a `TypeError`.
- The decoders follow the WHATWG Encoding Standard. The library does not use `TextDecoder` for these encodings, because Node.js and Bun give different output. The tables are in `THIRD_PARTY_NOTICES.md` under a BSD 3-Clause License and CC BY 4.0. They add about 86 kB to the package. The 25 single-byte tables that are new add about 3 kB.
- The single-byte encodings are IBM866, ISO-8859-2 to -8 and -8-I, ISO-8859-10, -13, -14, -15 and -16, KOI8-R and KOI8-U. The others are macintosh, windows-874, windows-1250 to windows-1258 and x-mac-cyrillic. They need no temporary file. The reader decodes them from the bytes that it reads. `maxUncompressedBytes` counts the source bytes. A byte that the standard leaves unmapped (for example 0xAA in windows-1253) gives U+FFFD.
- The encoding label table has all WHATWG labels of these encodings (168 labels for the single-byte encodings) and the names `cp932`, `cp936`, `cp949`, `cp950`, `utf8` and `utf16le`.
- The option `autoWidth` for `createXlsxWriter`, `addSheet`, `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx`. With `false`, the writer calculates no column width and holds back no rows, so the first rows reach the output at once. Fixed widths are still written. With `true` and fixed widths, the writer writes the fixed widths and calculates the columns that have no fixed width. Without a value, the behavior does not change.
- The option `maxColumnWidth`, from 1 to 255 characters. It sets the largest calculated width. The default is 50. It does not change fixed widths. If it is less than 10, the minimum width becomes the same value. A value that is not a number from 1 to 255 is an error.
- The command line options `--no-auto-width` and `--max-column-width <n>` for conversions to `.xlsx`.
- The sheets that `sheetOverflow: 'newSheet'` adds keep `autoWidth` and `maxColumnWidth`.
- The option `encoding` of `csvToXlsx` takes the same labels as the reader, for example `'shift_jis'`, `'sjis'`, `'gb2312'`, `'euc-kr'`, `'windows-1251'` or `'iso-8859-2'`, in any case. It also takes the names `cp932`, `cp936`, `cp949` and `cp950`. The tool decodes the multi-byte encodings in a stream, and a character can be split between two blocks of the file. A label that the function does not know is a `ConvertError` with the code `BAD_OPTION`. The message lists the names.
- The command line option `--encoding <label>` takes the same labels. It applies to CSV input and to HTML, SpreadsheetML and tab-separated input. A label that the tool does not know is a usage error with the exit code 2.
- Each item of `sheets` has a `type`: `'worksheet'`, `'chartsheet'` or `'other'`. Only a worksheet has rows. `'other'` is a macro sheet, a dialog sheet or a sheet with no part in the file. Use `type` to skip the sheets that `rows()` cannot read. The package exports the type `SheetType`.
- The command `xlsx-tools sheets` prints the type in a fourth column.

### Fixed

- The `.xlsx` reader no longer gives empty rows for the anchors of form controls and other elements after the sheet data. Before, each `<xdr:row>` element after `</sheetData>` gave one empty row, when it was in the same block of data that the reader read. A file with buttons or check boxes then had too many rows.
- The `.xls` reader now opens a file when its header declares more MiniFAT sectors than the MiniFAT chain has. The reader follows the chain, as POI and calamine do. Before, the reader stopped with `BAD_XLS`. ExcelLibrary writes files of this type. The header count stays a limit: the reader reads no more sectors than the header declares or the file has.
- The `.xlsx` reader now reads a sheet when the workbook has a relationship to a shared strings part, but the part is not in the file. The shared strings part is optional, as the styles part is. Before, `rows()` stopped with `MISSING_PART` for each sheet. Now a cell that uses a shared string causes `BAD_VALUE`, because its text is not in the file.
- An XML file that is only the workbook part (`xl/workbook.xml`) of an `.xlsx` file now causes `UNSUPPORTED`, with a message that tells you to open the `.xlsx` file. Before, the reader read it as SpreadsheetML and stopped with `BAD_XML`, because the root element `workbook` is not `Workbook`.
- Without a `sheet` option, the reader now reads the first worksheet. Before, it read the first sheet. When the first sheet was a chart sheet, `readRows`, `readObjects` and the conversions stopped with `UNSUPPORTED`. A workbook that starts with a worksheet gives the same rows as before.
- The `UNSUPPORTED` message for `rows()` of a chart sheet now says that the sheet is a chart sheet. For other sheets, the message says that the sheet is not a worksheet. Before, each message said that the sheet can be a chart sheet.
- The reader now knows all WHATWG labels of UTF-8, UTF-16 and the single-byte encodings. Before, an HTML or SpreadsheetML file in ISO-8859-2 or ISO-8859-15 and labels such as `iso88591`, `iso_8859-1:1987`, `csunicode`, `unicodefffe` and `unicode11utf8` were `UNSUPPORTED`.
- The `UNSUPPORTED` message for a text encoding now lists all the encodings that the reader reads.
- A character that is wide in East Asian text now counts as 2 characters. These are the characters with the East Asian Width W or F (Unicode 16.0): Chinese, Japanese and Korean characters, full-width forms and most emoji. A surrogate pair counts as one character. Before, the writer counted UTF-16 units, so a column of Japanese text was too narrow.
- A text with line breaks now counts its longest line. Before, it counted the full length.
- A number now counts the text that its number format shows. This covers the integer digits, the group separators, the decimals, `%`, the sign, the quoted text and the date letters. Before, the writer used the longer of the value and the format code. A value such as `1234567.5` with `#,##0.00` got a column that was too narrow, and Excel showed `#####`. A number without a format counts 11 characters at most, like Excel.
- A cell with a font size now counts `ceil(length * fontSize / 11)` characters. Bold text does not change the width.
- The column width is still a whole number of characters, and the minimum and maximum widths do not change.
- `csvToXlsx` now reads a UTF-16 file with a byte order mark correctly when you do not set `encoding`. Before, the default `'utf8'` gave broken text. A UTF-8, UTF-16LE or UTF-16BE byte order mark now wins over the `encoding` option, and the function removes it.
- `csvToXlsx` with `encoding: 'latin1'` now reads windows-1252, as the reader does. Before, it read ISO-8859-1: the byte 0x80 gave U+0080, and now it gives the euro sign. The bytes 0x80 to 0x9F now give the characters that Excel shows. The bytes of the other characters do not change.

### Changed

- `maxUncompressedBytes` for UTF-16 and multi-byte HTML and SpreadsheetML files counts like this: the conversion counts the source bytes one time. The pre-pass and each `rows()` call then count the UTF-8 bytes that they read from the temporary file. That file is up to 3 times the source size, and about 1.5 times for Japanese, Chinese and Korean text. UTF-16 files counted the same way before. A limit of 2 times the source size is not enough for a file of this kind. For one open and one full read, the worst case is 7 times the source size. A tab-separated file has no temporary file and counts the source bytes only.
- The writer now calculates column widths with new rules. The width of a column can be different from 0.23. Each rule fixes a width that was wrong. To keep a width, set `columnWidths` or `columns[].width`.
- A title cell with a `colspan` of 2 or more does not change the width of its column. Before, a title such as `<th colspan="4">Sales Report</th>` made the first column wide. A cell with an image keeps its rule.

## 0.23.1 (2026-12-16)

### Fixed

- Memory use of the column width sample. The writer holds the first 1,000 rows to find the column widths. For wide rows this was too much. A CSV file with 1,000 rows of 16,384 fields could use several GB of memory.
- The writer now stops the sample at 131,072 cells or at 1,048,576 characters of text, or at `widthSampleRows` rows. It stops at the first limit that it reaches. A sample uses 25 MB at most.
- A sheet that stays under these limits is not different. A wider sheet gets its column widths from the rows that the writer holds at the stop.
- `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx` now also send a batch of rows to the writer at 65,536 cells or at 1,048,576 characters. The old batch limit was 256 rows only. A JSON file with 256 objects of 16,384 keys could use several GB of memory. For JSON, the characters are the bytes of the text of each object, so nested values count too.
- `jsonToXlsx` now stops a JSON object that has more than 1,048,576 values with `RECORD_TOO_LARGE`. A value is each `{`, each `[` and each `,` outside a string. Before, one object of 4 MB with many `[]` could use more than 64 MB, and one object of 15 MB with many `{}` used 343 MB. The limit of `maxRecordBytes` does not change. The values of the objects of a batch now also count for the batch limit, at 262,144 values.
- A row with many long text cells is now written in parts of 256 KiB. Before, the writer made the XML of the whole row as one string. One CSV row of 1,000 fields of 32,760 `&` needed 368 MB of heap, and now it needs 72 MB. The file is the same.
- The writer now waits for the output after each 65,536 cells that it writes, and not only after 256 rows. A CSV file where the first row is wide and the other rows are short had 10 MB of output waiting in memory. The writer pads each short row to the widest row, so `csvToXlsx` now counts the widest row for each row of the batch.
- `writeObjects` now builds its rows in groups of 65,536 cells at most, and not always 256 rows.

## 0.23.0 (2026-12-16)

### Changed

- A cell without `backgroundColor` now has no fill. Before, the default style filled each cell with white, and Excel did not show its gridlines. Now Excel shows the gridlines. To keep the white fill, set `backgroundColor: '#FFFFFF'` on the cells or in the CSS.
- `backgroundColor: 'none'` and `backgroundColor: 'transparent'` now give no fill. Before, they gave a black fill.
- README: the write speed tables now show 0.23.0. The table "With styles" now sets a fill on each cell of this library, as the other libraries do (`node bench/compare/run.js ours-styled`). Before, the default white fill did this.

## 0.22.1 (2026-12-16)

### Fixed

- Read speed with `formulas: true` for a file with many wide array formulas. A file with one array formula over a full row (`A1:XFD1`) for each row made the read about 7 times slower than with `formulas: false`. The reader now checks array ranges in time that does not depend on the width of the range. The rules for a valid range do not change. The writer uses the same check.
- A SpreadsheetML formula in R1C1 form can become 8 times longer in A1 form. The A1 text now has the same limit of 32,768 characters as the input. A longer text causes `LIMIT`, and the converter stops as soon as it passes the limit.
- README: the speed tables now show 0.22.1.

## 0.22.0 (2026-12-15)

### Added

- Read formulas. `readRows`, `readObjects`, `workbook.rows()` and `workbook.objects()` take the option `formulas`. With `formulas: true`, a formula cell is a `FormulaValue` with `formula` (A1 text, no leading `=`), `result` (the saved value, or `null`) and `array` (the range of an array formula). See [Read formulas](README.md#read-formulas).
- `.xlsx` gives plain, shared and array formulas. The reader makes the text of each shared dependant for its own cell. A cell of a data table gives its result. SpreadsheetML 2003 gives `ss:Formula`, converted from R1C1 to A1, and `ss:ArrayRange`. `.xls`, HTML and tab-separated text accept the option and give plain values.
- `FormulaValue` is now a class that you can import. The package also exports the types `ReadCellValue` and `FormulaReadOptions`. The read functions have overloads: `FormulaValue` is in the cell type only with `formulas: true`. The type `CellValue` and the old signatures do not change.
- `writeRows` and `writeObjects` accept a `FormulaValue` as a cell value. The writer writes a live formula with its result. With `array`, it writes an array formula (`t="array"` and the range). A read and a write of the same values keep the formulas. A shared formula becomes a plain formula in each cell.
- Limits: 8,192 characters for a formula in `.xlsx`, 32,768 in SpreadsheetML, 65,536 shared masters for each sheet and 32 MiB of shared formula data. The reader counts 320 bytes for each master. Formula text counts against `maxTextChars` and the text limit of one row. A bad shared or array reference causes `BAD_VALUE`. A limit causes `LIMIT`.
- Tests: a hash test of all reader outputs, a fuzz test of the formula readers and heap tests under a 48 MB heap. A parity test compares the formulas with the text that Excel reports for two fixture files.
- The CI runs on Node.js 22, 24 and 26 and on Bun, on Ubuntu, Windows and macOS.

### Fixed

- Security review of the formula readers. A shared formula that expands to long text could use more than 1 GB of memory from a 2 KB file. The process then stopped with an out of memory error. The reader now makes each shifted text flat (1 byte for each character, not 6). The row queue now pauses at 4,194,304 characters of text, and not only at 1,048,576 cells. A shifted formula over 8,192 characters now causes `LIMIT`. The writer cannot write it and Excel cannot open it.
- The writer wrote an array formula that was not in the top left cell of its range. It also wrote overlapping array ranges and formulas inside an array range. Excel cannot open a file with an overlap or a formula inside a range. The writer now throws an `Error` for each of them. The readers (`.xlsx` and SpreadsheetML) apply the same rules and throw `BAD_VALUE`. A file that you read with `formulas: true` no longer fails later when you write it again.
- With `formulas: true`, a `<f>` element inside the text of an inline string or a value ended the capture of the text. The text `ab<f/>cd` gave `ab`. It now gives `abcd`, as without the option.
- The R1C1 converter can make 8 times as many characters as it reads, not 5 times. The comment now says 8, and the output is flat.
- A test of the zip header time was not deterministic.
- On macOS, the command line tool showed `write ENOTCONN` and ended with exit code 1 when the reader closed its output early, for example with `head`. It now ends with exit code 0, as with `EPIPE`.
- The table of shared formulas kept the text of a master as a part of the XML chunk. Each chunk with a live master stayed in memory. The reader now copies the text, and counts 320 bytes for each group.

### Changed

- Without `formulas`, the output of the reader and the speed do not change. 1,000,000 plain rows read in 6.8 seconds, as before.
- The conversions `xlsxToCsv`, `xlsxToJson` and `xlsToXlsx`, and the command line tool, never read formulas. They write the saved results, as before.
- The `engines` field in `package.json` is now `node >=22`. CI runs the full test suite, each example and the command line tool on Bun and on Node.js 22, 24 and 26. These are the Node.js lines in support on 2026-12-15. Older Node.js versions are not tested. If you use an older version, update Node.js.
- A pull request must pass CI before a release.

## 0.21.1 (2026-12-15)

### Fixed

The security review of the Go port found these errors. They were also in 0.21.0.

- Two different keys in one column gave a wrong chart without an error. For example, `writeObjects` with the columns `a` and `b`, then `writeObjects` with the columns `c` and `b`: a chart with `{ key: 'a' }` and a chart with `{ key: 'c' }` both read column A. A chart with a key now throws `BAD_RANGE` when a different key is in the same column of the data sheet. Use a column letter then.
- The limit for the keys of closed sheets counted characters, not memory. 1,048,576 keys of one character over 64 sheets used 17 MB of heap. Each stored key now counts its length plus 32 units, and the same keys use 2 MB. The limit of 1,048,576 units is the same. Past the limit, `addChart` with a `{ key }` of a closed sheet throws `BAD_RANGE`. Use a column letter then.
- A stored key is now a flat copy of the string. A key that is a part of a large string cannot keep that string in memory.

## 0.21.0 (2026-12-15)

### Added

- Charts. `writer.addChart({ type, cell, series, ... })` puts a column, bar, line or pie chart with a fixed size on the open sheet. The chart reads the cells of a data sheet, so it needs no extra memory for the rows. See [Charts](README.md#charts).
- Series data: a column letter (`'B'`, all data rows, resolved when the sheet closes), a range of one column or one row (`'B2:B13'`) or `{ key }` of a `writeObjects` column. The name of a series is its header cell, or `name`.
- Options: `grouping` (`'clustered'` or `'stacked'`), `width`, `height`, `offsetX`, `offsetY`, `dataSheet`, `categories`, `title`, `xAxisTitle`, `yAxisTitle`, `legend`, `dataLabels` (`'percent'` for pie), `numberFormat`, `gridlines`, `markers` and `color` for each series. A series without a color gets the Office palette in order.
- A chart on a summary sheet can read a data sheet that is already complete. Write the data sheet first, then call `addSheet('Summary', { position: 0 })`.
- The class `ChartError` with the codes `BAD_RANGE`, `BAD_SHEET`, `BAD_OPTION`, `TOO_MANY_SERIES` and `TOO_MANY_CHARTS`. A sheet holds 64 charts, a workbook 4,096, and a chart 255 series.
- The writer builds every range from numbers that it parsed. No text of a caller goes into a formula element. The writer quotes and escapes sheet names.
- The file has no cached chart values. Excel, LibreOffice and Google Sheets read the cells. macOS Quick Look and Numbers show an empty chart.
- Pictures and charts of one sheet share one drawing part. A workbook with charts and no pictures makes no temporary file for pictures and has no `images` in its result.
- Example `12-charts`. The script `test/excel/check-charts.ps1` opens each chart type in Excel. It checks that Excel opens the file with no changes, and it checks the chart type and the number of points. It does not run with `npm test`.
- Tests: 1,000,000 rows with 4 charts run with a 48 MB heap and the time and the peak RSS do not change.

### Fixed

- A sheet name could hold a control character, a lone surrogate, U+FFFE or U+FFFF. The XML writer removes these characters. Thus two sheets could get the same name, and Excel could not open the file. Also, a chart could point at the wrong sheet. This error is older than charts. `addSheet`, `startSheet` and the `sheetName` option now refuse such a name with an error.
- The check of the 20,000 entry budget ran only for a workbook with pictures. A workbook with charts and no pictures could get more entries than the reader of this library opens. The writer now checks the budget at each new sheet and throws `WorkbookLimitError` before it writes a file that its own reader refuses.
- The writer kept the full column list of each finished sheet, so memory grew with each sheet. It now keeps only a map from key to column index. The keys of all closed sheets together have a limit of 1,048,576 characters, and each key also counts one more. Past the limit, the writer does not store the keys of more sheets, and `addChart` with such a `{ key }` throws `BAD_RANGE`. Use a column letter then.
- A second `writeObjects` call on one sheet with a different column list could change the column that `{ key }` meant. A key now means the column where it was first placed. If a later call places the same key in another column, `addChart` with that key throws `BAD_RANGE`. Use a column letter then.

### Changed

- A workbook without charts does not change. The output is byte for byte the same as in 0.20.1, also with pictures.

## 0.20.1 (2026-12-15)

### Fixed

The security review of the Go port found these errors. They were also in 0.20.0.

- The reader read an image file path whole when the file system reported a small size. A named pipe, a growing file or a file with a wrong size (size 0) could use unbounded memory before the `maxImageBytes` check. The reader now opens the file one time, reads at most `maxImageBytes` + 1 bytes, and stops at once when the file is bigger than the limit. A test that reads a named pipe of 256 MiB used 514 MiB of memory before this fix and about 1 MiB after it.
- A picture side could be bigger than the DrawingML maximum. A 1 by 65,535 pixel PNG with `addImage` width 65,535 and no height gave a height of 40,908,315,043,125 EMU. The maximum is 27,273,042,316,900 EMU. The writer now limits each side of the requested size to 65,535 pixels before it fits the picture to its cell. Files without such sizes do not change.

## 0.20.0 (2026-12-15)

### Added

- Pictures. The writer puts PNG, JPEG and GIF pictures on a sheet, as floating DrawingML pictures that the writer anchors to a cell. They move and change size with the cell. See [Pictures](README.md#pictures).
- `image(source, { width, height, alt })` for `writeObjects`, and `image: { source, width, height, alt }` on a `writeRows` cell. A source is bytes, a file path, a `Readable`, an async iterable or a `data:` URI. A row gets higher for a tall picture. A picture that is too wide or too high becomes smaller and keeps its shape.
- `writer.addImage(source, { cell, width, height, offsetX, offsetY, alt })` puts a picture with a fixed size on the open sheet, for example a logo. The row heights do not change.
- HTML: an `<img>` in a `<td>` or `<th>` makes a picture. The writer decodes only `data:` URIs. The new option `resolveImage(src)` gives the image for other `src` values. The writer never opens a file and never uses the network for an HTML `src`.
- The options `tempDir`, `maxImageBytes` (16 MiB), `maxImages` (100,000), `maxImageFiles` (10,000), `maxImageTotalBytes` (1 GiB) and `onImageError` (`'skip'` or `'error'`).
- `XlsxWriteResult.images` and `skippedImages`, present when you gave the writer an image.
- The class `ImageError` with the codes `BAD_IMAGE`, `UNSUPPORTED_IMAGE`, `IMAGE_TOO_LARGE`, `IMAGE_SOURCE`, `TOO_MANY_IMAGES`, `TOO_MANY_IMAGE_FILES`, `IMAGE_TOTAL_TOO_LARGE` and `TOO_MANY_ENTRIES`.
- The writer skips a bad single image by default. The cell text stays. With `onImageError: 'error'` it stops the export. A workbook limit always stops the export. The writer stops before it makes a file with more than 20,000 zip entries. The reader of this library refuses such a file.
- The writer reads only the header of an image, with a streaming parser that never decodes pixels. It checks the PNG header checksum and the JPEG frame header. It refuses WebP, BMP, TIFF and SVG with a message that tells what to do.
- The writer keeps no image bytes in memory. It writes each different image one time to a temporary file. The mode is `0600`. The writer removes the file at the end, on abort and on error. It finds equal images with SHA-256. The anchors of a sheet go to a second temporary file. The media parts use deflate level 1. A test writes 200,000 rows with 20,000 pictures with a 48 MB heap.
- Example `11-images`.
- The class `WorkbookLimitError` with the code `LIMIT`. The writer throws it when the file would pass the limits of a zip file without Zip64, and at sheet 4,097.
- The writer fails with a `WorkbookLimitError` before the file passes 4 GiB (4,294,967,295 bytes), and when one zip entry passes this size. The zip library has no Zip64, so a bigger file would have wrong offsets and sizes.
- The writer fails at sheet 4,097 with a `WorkbookLimitError`. The reader of this library refuses more than 4,096 sheets. The writer must not make such a file.

### Fixed

- `abort()` during the read of an image no longer writes to a closed file. The writer cancels the reads first. A read that is still running fails at its next chunk. The writer makes no new temporary folder after the abort. Before, the bytes could go into an unrelated file that reused the file number.
- The anchor file of the last sheet now closes when the output fails during `end()`.
- A skipped image counts toward `maxImages`. `resolveImage` runs one time for each different `src`, also when the writer skips the image. Before, an HTML file of 3 KB with 100 `<img>` could make 100 reads of a big file.
- An anchor cannot be in a column after XFD or a row after 1,048,576. Before, a column that is narrower than 1 pixel gave the column 16,384. An `addImage` offset stays inside the cell.
- The alternative text of an HTML `<img>` is cut to 255 characters, and the cut never splits a surrogate pair. Strings that the HTML parser keeps no longer hold the whole input string in memory when the input is bigger than 64 KiB.

### Changed

- An `<img>` in the HTML of `writeRows`, `writeChunk` and `writeHeader` now makes a picture when its `src` is a `data:` URI or `resolveImage` gives an image. Before, the writer ignored it. A workbook without pictures does not change, byte for byte.
- The conversions (`convert`, `csvToXlsx`, `xlsToXlsx`) write no pictures.

## 0.19.2 (2026-12-14)

### Fixed

- The HTML reader does no work for an empty cell that `maxCells` cannot count. Before, each empty cell filled the row with empty slots up to its column. Then the reader cut them off at the end of the row. The `maxCells` limit did not see this work. Take 2,000 rows of 16 empty cells with `colspan=1000` (539 KB). They took 250 ms. The same file with 20,000 rows (5.5 MB) took 2.2 seconds, and the limit did not stop it. Now an empty cell only moves the column. A row gets empty slots only before a cell with a value, and `maxCells` counts these slots.
- The HTML reader finds the next free column under a `rowspan` in 14 steps. Before, it walked over each covered column, up to 16,384 for each cell. A file of 160 KB with 20,000 rows of `<tr><td>` under 16 cells with `rowspan="65534"` took 1 second before `maxCells` stopped it, and 2.7 seconds without the limit. Now it takes 30 ms. The Go port security review found these bugs.

## 0.19.1 (2026-12-14)

### Fixed

- `readObjects` and `objects()` give suffixes to equal header names in linear time. Before, a header row of 16,384 equal names took 12 seconds, and a small file could keep a server busy. Now it takes less than 0.1 seconds. The keys do not change. The Go port found this bug.

## 0.19.0 (2026-12-14)

### Added

- The reader opens three more formats that programs save with an `.xls` name. They are HTML tables, SpreadsheetML 2003 files (Excel "XML Spreadsheet 2003") and tab-separated text (Excel "Unicode Text", SAP exports). `openWorkbook`, `readRows`, `readObjects`, `xlsxToCsv`, `xlsxToJson`, `xlsToXlsx` and the `xlsx-tools` command read them. The reader finds the format from the first bytes, not from the file name. `XlsxWorkbook.format` and the type `WorkbookFormat` have the new values `'html'`, `'spreadsheetml'` and `'tsv'`. See [Read HTML tables, SpreadsheetML and tab-separated text](README.md#read-html-tables-spreadsheetml-and-tab-separated-text).
- HTML: each `<table>` is one sheet, named `Table1`, `Table2` and so on. A table in a cell is its own sheet. Its text is not in the outer cell. The reader knows `colspan`, `rowspan` and `<br>` (a line break in the same cell). It reads the Excel attributes `x:num`, `x:str`, `x:bool` and `x:err`. It reads the CSS property `mso-number-format` in a `style` attribute and in a `<style>` element. It never loads an external file.
- SpreadsheetML: the reader knows `ss:Index`, `ss:Span`, `ss:MergeAcross`, the date system, the number formats of styles with their `ss:Parent` chain, hidden and very hidden sheets, and rich text. It reads the types `Number`, `String`, `Boolean`, `DateTime` and `Error`. It gives the same rows as the same workbook saved as `.xlsx`. A file with a DOCTYPE or an entity declaration causes `BAD_XML`.
- Encodings: UTF-8, UTF-16 (with or without a byte order mark) and windows-1252. The reader uses the byte order mark, the `<meta charset>` of HTML and the `encoding` of the XML declaration. Another encoding causes `UNSUPPORTED` with the name of the encoding. An invalid UTF-8 byte becomes U+FFFD.
- The read option `types`. HTML tables and tab-separated text have no cell types. The default `true` gives numbers, `TRUE` and `FALSE`, and ISO dates. Text such as `007`, a number with more than 11 digits, `1.234,56` and `12%` stays text. With `types: false` each cell is text. The command option is `--no-types`.
- The command `xlsx-tools` reads `.htm`, `.html` and `.xml` files. `--from` takes `html`, `xml` and `spreadsheetml` as other names for a workbook file. `--to html` and `--to xml` cause a usage error.
- Tab-separated text with an `.xls` name opens. Comma-separated or semicolon-separated text with an `.xls` name causes `UNSUPPORTED`, and the message names `csvToXlsx`.
- `maxUncompressedBytes` limits the bytes that the reader reads from an HTML, SpreadsheetML or tab-separated file. It counts all passes. `maxTextChars` and `maxSourceBytes` work for the new formats.
- New limits make a hostile file safe. The limits are 256 levels of XML nesting, 16 levels of nested HTML tables and 256 attributes on a cell tag. A tag has 1,048,576 characters at most. A file has 65,536 SpreadsheetML styles and 4,096 CSS classes at most. `colspan` stops at 1,000 and `rowspan` stops at 65,534. Each buffer of the new readers has a hard limit. The work is linear in the size of the file. See [Memory of the reader for HTML, SpreadsheetML and tab-separated text](README.md#memory-of-the-reader-for-html-spreadsheetml-and-tab-separated-text).
- New tests. They use a billion laughs file, XXE with `file://` and `http://`, deep nesting, a huge attribute and 1,000,000 tiny cells. They also use unclosed tags, a huge `colspan` and `rowspan`, invalid encodings and NUL bytes. Memory tests use a 48 MB heap. A fuzz test uses a fixed seed. `TEXT_FUZZ_ITERATIONS` sets the number of mutants. Parity tests compare the files that Excel 2016 saved with the same workbook as `.xlsx`.

- The option `maxCells` for `openWorkbook`, `readRows`, `readObjects`, `xlsxToCsv`, `xlsxToJson` and `xlsToXlsx`, and the command option `--max-cells`. It limits the cell slots that the workbook gives out. A row has one slot for each column up to its last cell, with the empty cells before it. The reader counts the slots of each row each time a row gives it out. The count covers all `rows()` calls of one open workbook and all formats. Past the limit, the reader throws `XlsxReadError` with the code `LIMIT`, and the message names `maxCells`. The default is no limit. Set it with `maxSourceBytes`, `maxUncompressedBytes` and `maxTextChars` on a server that reads files from users. Before, an HTML file of 180 KB made 328 million slots (a CSV of 328 MB, 5 s). Its first row had 17 cells with `rowspan="65534"` that covered columns 1 to 16,383, and 20,000 short rows of 9 bytes followed. A far-right `.xlsx` file reaches the same total more slowly. With `maxCells: 10_000_000` the same HTML file stops in 0.2 s.

### Fixed

- The `.xlsx` reader queued all rows of one block of 64 KiB before it gave the first row to your loop. A row with one cell in the last column (`<c r="XFD1">`, about 35 bytes) has 16,384 slots. One block holds about 1,800 such rows. That is about 30 million slots, or about 240 MB, in the queue. A file of 900 KB with 200,000 such rows made a heap of 940 MB (236 MB after a garbage collection). With 20,000 such rows and a 48 MB heap limit, the reader stopped with an "out of memory" error. Now the queue holds 1,048,576 slots at most. The reader pauses its parser until your loop takes the rows. The same file reads with a 48 MB heap. The `.xls` reader has a window of 1,024 rows. It is not affected.
- The `.xlsx` reader kept each sheet name and each relationship attribute without a limit. A part with 4,096 sheets of 1 MiB names used gigabytes. A part with 8,192 relationships of 1 MiB used gigabytes too. Now a sheet name has 1,024 characters at most. A relationship `Id`, `Type` or `Target` has 4,096 characters at most. A longer value causes `LIMIT`. No real file has such values, because Excel limits a sheet name to 31 characters.
- The XML scanner (also for `.xlsx`) now refuses a lone numeric reference to a surrogate (`&#xD800;`) with `BAD_XML`. A high and a low reference together (`&#xD83D;&#xDE00;`, an emoji that some programs write) make one character. A review found that the first version refused the pair and so broke valid `.xlsx` files. It stops at 256 levels of nesting with `LIMIT`. Before, a surrogate reference made a text with a lone surrogate, and the nesting had no limit.
- The XML scanner fails with `BAD_XML` for an end tag with no start tag. Before, many end tags at the start of a file lowered the depth counter below zero, and the limit of 256 levels did not work.
- The SpreadsheetML pre-pass now ignores an end tag inside a quoted attribute value, as the row reader does. Before, a `</Table>` in an attribute made the byte ranges of the sheets wrong, and the two passes read different data.
- An HTML file that ends inside a comment, a declaration, a `<script>` or `<style>` element, a `<plaintext>` element or a quoted attribute value now fails with `BAD_XML`. Before, the reader dropped the rest of the file in silence and gave fewer rows. An unclosed `<td>`, `<tr>` or `<table>` at the end of the file still closes by itself.
- The hidden last row of an Excel "Web Page" save (`<tr height=0 style='display:none'>` under `<![if supportMisalignedColumns]>`, with empty cells) is no longer a row. Before, it was an empty last row, and `readObjects` gave an empty object.

### Changed

- The reader now reads 65,536 bytes from the head of the file to find the format. Before, it read 512 bytes. An `.xlsx` file costs one more read of 64 KiB at open.
- An HTML file with a table, a SpreadsheetML file and a tab-separated file no longer cause `UNSUPPORTED`. The reader reads them. `UNSUPPORTED` stays for these files. An XML file that is not SpreadsheetML. An HTML page with no table. The main page of an Excel web page with frames (the data is in `sheet001.htm` in the folder next to it). UTF-32 text. An encoding that the reader does not know. Comma-separated text.
- The message of the `NOT_ZIP` error is now `The file is not a workbook. The reader opens .xlsx files, .xls files (Excel 97-2003), HTML tables, SpreadsheetML 2003 files and tab-separated text.` The code is the same. If you compare the message, change your code.
- The message for an XML file that is not SpreadsheetML is now `The file is an XML file, but not a SpreadsheetML 2003 workbook.`
- A text file with a comma or a semicolon in its first line now causes `UNSUPPORTED`, with the hint to use `csvToXlsx`. Before, it caused `NOT_ZIP`.
- `WorkbookFormat` has three more values. If you use a `switch` over it with a `never` check, add the cases `'html'`, `'spreadsheetml'` and `'tsv'`.

## 0.18.1 (2026-12-14)

### Added

- The option `maxTextChars` for `openWorkbook`, `readRows`, `readObjects`, `xlsxToCsv`, `xlsxToJson` and `xlsToXlsx`, and the command option `--max-text-chars`. It limits the total text that the workbook gives out. The reader counts the `length` of each text cell each time a row gives it out. A text cell is a shared string or inline text. The unit is the UTF-16 code unit. The count covers all `rows()` calls of one open workbook. A shared string that many cells use counts for each cell. Past the limit, the reader throws `XlsxReadError` with the code `LIMIT`. The default is no limit. Set it with `maxSourceBytes` and `maxUncompressedBytes` on a server that reads files from users. Before, a file of 1 MB had one string of 32,767 characters and 64,000 cells that point to it. The reader gave out 2.1 billion characters. `xlsToXlsx` then spent about 33 s to escape and deflate them. `xlsxToCsv` and `xlsxToJson` wrote an output of gigabytes. The same worked for an `.xlsx` file. `maxUncompressedBytes` did not stop it, because it counts stream bytes only.

### Fixed

- `xlsToXlsx` with `sheetOverflow: 'newSheet'` and a small `maxRows` counted the rows that it skipped for a gap against the capacity of the sheet. A file of 5.6 KB with cells in row 1 and row 65,536 and `maxRows: 2` made about 65,535 empty sheets. Now the gap ends at a sheet break. The next row goes to the top of the new sheet. That file gives 2 sheets.

- The `.xls` reader gave each sheet a start offset but no end. A damaged or hostile file could give many sheets (4,096 at most) the same offset, or offsets that overlap. A server that read all sheets then read the same data again for each sheet. A test file of 8 MB made the reader read 266 MB. Now each sheet has a range. The range ends at the start of the next sheet in offset order, or at the end of the Workbook stream. A read of all sheets reads each byte of the Workbook stream one time at most.
- A damaged file now fails at open with `BAD_XLS` in three cases. Two sheets start at the same byte. A sheet starts outside the Workbook stream. A sheet starts inside the workbook globals. A sheet that runs past the start of the next sheet fails with `BAD_XLS` when you read it. Files that Excel and SheetJS write are not affected, because their offsets are distinct and in order.

## 0.18.0 (2026-12-14)

### Added

- An `.xls` reader for Excel 97-2003 files (BIFF8), with no new dependency. `openWorkbook`, `readRows`, `readObjects`, `xlsxToCsv`, `xlsxToJson` and the `xlsx-tools` command open `.xlsx` and `.xls` files. The reader finds the format from the first bytes, not from the file name, so a file with the wrong extension works. See [Read an .xls file](README.md#read-an-xls-file).
- The reader does not load an `.xls` file. It reads the compound file with one file handle and keeps small tables in memory. Each table has a hard limit and a clear `XlsxReadError`. The limits are 65,536 FAT sectors, 65,536 directory entries, 8,224 bytes for a record, 1,024 pending rows and 16 nested substreams. The limits for strings, styles and sheets are the same as for `.xlsx`. A damaged file causes an error, not a hang or a crash. Examples are a chain loop, a sector outside the file, a record that is cut short and a size that is too large. The memory test reads 262,144 rows with a 48 MB heap, and the heap does not grow.
- The reader walks each chain of the compound file one time. It keeps the FAT in memory when the FAT is 8 MiB or less (a file of 1 GiB or less with 512-byte sectors). It also keeps the sector list of the Workbook stream (4 bytes for each sector). A damaged file cannot make the reader walk a chain again for each sector, for each sheet or for each `rows()` call. The work is linear in the file size. A test file of 21.9 MB with a long, jumping chain took 94.7 s to open in a security review. It now opens in 50 ms.
- The option `maxSourceBytes` for `openWorkbook`, `readRows`, `readObjects`, `xlsxToCsv`, `xlsxToJson` and `xlsToXlsx`, and the command option `--max-source-bytes`. It limits the size of the source. For a `Readable`, the copy to the temporary file stops at the limit, the reader removes the temporary file and throws `XlsxReadError` with the code `LIMIT`. The default is no limit. Set it on a server that reads files from users.
- `RowInput.skipRows` (row numbers to skip, with no XML) and `RowInput.sparse` (write only the cells that have a value, a style or a formula). `xlsToXlsx` uses them.
- `XlsxWorkbook.format` (`'xlsx'` or `'xls'`) and the type `WorkbookFormat`.
- The error code `BAD_XLS`, for a damaged compound file or a damaged BIFF record. A 0.x minor version can add a code. If you use a `switch` over `XlsxReadErrorCode` with a `never` check, add a case for it.
- `xlsToXlsx(source, destination, options?)` and `xlsx-tools convert old.xls new.xlsx`. They copy the values of one sheet to a new `.xlsx` file. They copy no formulas, styles, merged cells or other sheets. A missing row and an empty cell have no XML in the new file. The size of the new file follows the number of cells in the source. A sheet with one cell in row 65,536 gave 65,535 padded rows (367 MB of XML for 256 columns) in a first version.
- The command `xlsx-tools` reads `.xls` files, also from standard input with `--from xls`. It refuses `.xls` output: the library does not write `.xls` files.
- A chart sheet or a macro sheet of an `.xls` file is in `sheets`, as in `.xlsx`. `rows()` of it causes `UNSUPPORTED`.

### Fixed

- The reader lost the 1904 date system when `workbook.xml` had a second `workbookPr` element in its extension list. Excel writes this element (`x15:workbookPr`) in each file that it saves. Dates in a 1904 workbook from Excel were 1,462 days too early. The reader now keeps the first `workbookPr`.
- `xlsToXlsx` threw a plain `Error` when the source sheet name is not valid in an `.xlsx` file, for example an empty name in a damaged `.xls` file. It now throws `XlsxReadError` with the code `BAD_XLS` (`BAD_XML` for an `.xlsx` source). Set `sheetName` to give the new sheet a valid name.

### Changed

- An `.xls` file no longer causes `ENCRYPTED`. The reader opens it. A file with a password still causes `ENCRYPTED`, for `.xls` and for `.xlsx`, with a message that names the format.
- A damaged compound file causes `BAD_XLS`, not `ENCRYPTED`.
- An HTML or XML file with an `.xls` name causes `UNSUPPORTED`. The message names the real format (an HTML table or SpreadsheetML 2003) and says to save it as `.xlsx`. Before, it caused `NOT_ZIP`.
- Excel 5.0, Excel 95 and Excel 2.x to 4.x files cause `UNSUPPORTED` with a message to save them as `.xlsx`.
- The `NOT_ZIP` message says "or an .xls file".
- A stream source for an `.xls` file goes to a temporary file on disk, as for `.xlsx`. The copy has no size limit, unless you set `maxSourceBytes`.
- `close()` removes the temporary file of a stream source also when the close of the file handle fails (`.xls` and `.xlsx`).
- A damaged chain in the Workbook stream causes `BAD_XLS` at the first read of a sheet. It does not wait for the damaged sector.

## 0.17.1 (2026-12-14)

### Fixed

- `xlsxToCsv` puts quotes around a number, a true/false value or a date when its text contains the delimiter. Before, `delimiter: '.'` wrote `1.5."a.b".2`, and the columns moved. Now it writes `"1.5"."a.b".2`. The Go port found this bug.

## 0.17.0 (2026-12-14)

### Added

- Conversion between `.xlsx` and CSV or JSON, with streams: `xlsxToCsv`, `xlsxToJson`, `csvToXlsx` and `jsonToXlsx`. Memory does not grow with the number of rows. Each input buffer has a hard limit with a clear `ConvertError`. A slow destination slows the source. See [Convert files](README.md#convert-files).
- The command `xlsx-tools` (`convert` and `sheets`), with no new dependency. See [Command line](README.md#command-line). It has the option `--max-uncompressed-bytes` for the reader limit.
- `ConvertError` with the codes `BAD_OPTION`, `BAD_CSV`, `BAD_JSON`, `BAD_VALUE`, `FIELD_TOO_LONG`, `TOO_MANY_FIELDS`, `RECORD_TOO_LARGE`, `TOO_DEEP` and `UNKNOWN_KEY`.
- `jsonToXlsx` stops with `UNKNOWN_KEY` when a later object has a key that the first object does not have, so no value is lost without a message. Use `objectColumns` or `extraKeys: 'ignore'` to accept it.
- The option `sheetOverflow: 'newSheet'` for `csvToXlsx` and `jsonToXlsx`. It continues on `Sheet1 (2)`, `Sheet1 (3)` and so on, and repeats the header row.

## 0.16.1 (2026-12-14)

### Added

- `listLastRow` on a header cell and on `ObjectColumn`. It sets the last row of the dropdown range, up to 1,048,576. The range then does not depend on the rows that you write, so a template with only a header row gets its dropdown lists. It works with `list` and `listFormula`.

## 0.16.0 (2026-12-14)

### Added

- Reader option `maxUncompressedBytes`. It is one limit for the bytes that the reader inflates from all zip entries together. It counts the real bytes, not the sizes in the zip headers, because the sender of a file controls those sizes. An entry with a header size above the remaining limit causes an error at once. Past the limit, the reader stops with `XlsxReadError` and the code `LIMIT`. `openWorkbook` takes it as a second argument.
- Writer option `listFormula` on a header cell and on `ObjectColumn`. It makes a dropdown list from a formula, for example `'Units'!$A$2:$A$40`. The writer keeps the formula as it is, with no 255-character limit and no split at commas.

## 0.15.1 (2026-12-14)

### Fixed

- The reader has a limit for the text in one row: 33,554,432 characters (64 MiB). Before, a row of 16,384 cells with 1 MiB each made 16 GiB of text in memory. Past the limit, the reader stops with `XlsxReadError` and the code `LIMIT`.

## 0.15.0 (2026-12-14)

### Added

- A streaming `.xlsx` reader. `readRows(source, options?)` gives one row at a time. `readObjects(source, options?)` uses a header row for the keys. `openWorkbook(source)` gives the sheet list, and `rows()` and `objects()` for each sheet. `source` is a file path, a `Buffer`, a `Uint8Array` or a `Readable`.
- Cell values: text, number, true/false, error text and the saved result of a formula. A number with a date format becomes a `Date`. The 1900 and 1904 date systems work.
- `XlsxReadError` with a `code`, for a file that is not a zip file, an encrypted or `.xls` file, a missing part, bad XML, and each limit.
- Options `dates`, `dateTimeZone`, `blankRows` and `maxSharedStringBytes`.
- Hard limits for everything that stays in memory. These are the shared strings (256 MiB, option), 1,000,000 cell styles, 4,096 sheets and 20,000 zip entries. A token has 1,048,576 characters at most and a row has 16,384 cells at most. See the README.
- The reader checks the CRC-32 of each part that it reads to the end. A damaged part causes an error, not wrong values. The check continues after the sheet data, so a full read of a sheet checks all of the sheet.
- The example `examples/09-read-rows`.

## 0.14.2 (2026-12-14)

### Fixed

- An empty first `writeObjects` call without `columns` stopped all later rows of the sheet. Now the next call with objects sets the columns.

## 0.14.1 (2026-12-14)

### Changed

- Merged cells use 12 bytes each in memory, not a text string. 1,000,000 merged cells use 21 MB, not 86 MB. The XML does not change.
- A sheet has 1,048,576 merged cells at most. More merged cells cause an error. Before, the number had no limit.

## 0.14.0 (2026-12-14)

### Added

- Formulas. Use `data-formula` in HTML or `formula` in `CellInput`. The cell text is the saved result. The workbook asks Excel to calculate on load.
- Links. The `href` of the first `<a>` in a cell, or `link` in `CellInput`, makes a `HYPERLINK` formula in the cell. The writer keeps no link in memory. The cell is blue and underlined. Only the schemes `http`, `https`, `mailto`, `ftp`, `file` and `#` make a link.
- Dropdown lists. Use `data-list` on a header cell or `list` in `CellInput`. The list applies to the data rows of the column.
- `writeObjects(objects, columns?)` on the writer, and the `ObjectColumn` type.
- `formula(text, result?)` and `link(url, text?)` make formula and link cells for `writeObjects`. A plain object becomes JSON text, so data from users cannot make a formula.
- `underline` in `CellStyle`, and `text-decoration` in CSS.
- Limits with errors. A formula has 8,192 characters at most. A link has 255. A dropdown list has 255, and an item has no comma. A cell cannot have a formula and a link.

## 0.13.0 (2026-12-14)

### Changed

- The class has a new name: `XlsxTools`. The old name `TableToXlsx` continues to work, but a later version can remove it. Change `import TableToXlsx from '@faber-eng/xlsx-tools'` to `import XlsxTools from '@faber-eng/xlsx-tools'`.

### Fixed

- The license said "html2excel". Now it says "Faber Engineering". The `author` field in `package.json` was empty.

### Added

- `ROADMAP.md` and a roadmap section in the README.

## 0.12.0 (2026-12-13)

This version writes files 2 times faster.

### Changed

- The writer compresses the sheets with the `zlib` module of Node.js or Bun. It does not use the JavaScript compression of `fflate`. 1,000,000 rows take 7.4 s, not 14.5 s, and the peak memory goes down from 132 MB to 122 MB. The files are approximately 3% larger, and their bytes are different. The cells in the files are the same. If a test compares the bytes of a file, compare the cells or the sheet XML.
- The writer calculates the zip checksum with `zlib.crc32` when the runtime has it (Node.js 20.15, Node.js 22.2 and later, and Bun).
- The writer does not search text for XML characters a second time when the text has no such characters.

### Added

- The comparison in `bench/compare` has a test with styles (`xlsx-js-style` and `exceljs` with styles) and runs on Bun.

## 0.11.0 (2026-12-13)

This version makes the memory use safe for bad input and for slow outputs.

### Added

- `createStreamProcessor` has `abort(error?)`. It closes the output file and removes it.
- A comparison with SheetJS `xlsx` and `exceljs` in `bench/compare`, and the results in the README.

### Fixed

- A very large `colspan`, for example `colspan="1000000000"`, used all memory and stopped the process. Now the cell stops at the last Excel column, 16,384.
- `writeRows` with a large array kept the compressed output of all rows in the output buffer. Now the writer waits for a slow output after each 256 rows.
- Calls without `await` ran at the same time and added listeners to the output. Node.js showed a `MaxListenersExceededWarning`. Now the calls run in order.
- The writer did not remove its listeners from the output after `end()` or `abort()`.
- `abort()` did not complete for an output that does not send a `close` event.
- A very long cell text stayed in memory in full until the writer cut it to 32,767 characters. Now the HTML reader keeps only 32,767 characters.
- The check for the first table tag made a copy of each HTML chunk. Many unclosed `<!--` comments made this check very slow. Now the check reads the chunk without a copy.

### Changed

- **A cell after column 16,384 causes an error.** Before, the writer wrote a file that Excel cannot open.
- **More than 65,490 different cell styles cause an error.** Before, memory grew with each style, and Excel could not open the file.
- **A number format with more than 255 characters causes an error.**

What to do: nothing, unless your export makes a new color or format for each row. Then use a small set of colors.

## 0.10.1 (2026-12-13)

### Fixed

- In a column with `wrap` or `verticalAlign`, the CSS of a cell did not have priority when the CSS had the default value. For example, `white-space: normal` in a column with `wrap: false` gave text on one line. Now the text wraps.

## 0.10.0 (2026-12-13)

This version adds layout options for each sheet. Without the new options, the output is the same as before.

### Added

- `freezeRows` keeps the top rows on the screen when you scroll.
- `autoFilter` adds filter buttons to the last header row. It also adds the hidden `_xlnm._FilterDatabase` name that Excel uses for a filter.
- `columns` sets `width`, `wrap` and `verticalAlign` for each column.
- `maxRowHeight` sets the maximum row height.
- The CSS properties `white-space` and `vertical-align`.
- All options work in `createXlsxWriter` and in `addSheet`.

### Changed

- **With `columnWidths` or `columns`, the row height comes from the width of each column.** Before, the writer counted 30 characters for each line in all columns. Now it counts the characters that fit in the column, and each line break starts a new line. A cell that does not wrap has one line.
  What to do: nothing, unless you use `columnWidths` and want the old heights. Set `maxRowHeight` to stop very high rows.

## 0.9.0 (2026-12-13)

This version adds fixed column widths. You do not have to change your code.

### Added

- The `columnWidths` option sets the width of each column, in characters, from column A. Use it in `createXlsxWriter` for the first sheet, and in `addSheet` for a new sheet. With this option, the writer does not hold back the first rows to calculate the widths.

### Changed

- **`abort(error)` destroys a `Writable` output with `error`.** Before, it destroyed the stream without an error, and a reader got a general "aborted" error. Now the reader gets your error. `abort()` without an error gives the error "The export stopped before it was complete".
  What to do: nothing. If you listen for `error` on the output stream, you now get the error that you gave to `abort`.

## 0.8.0 (2026-12-05)

This version adds number, date and true/false cells. You do not have to change your code. Without the new attributes and options, the output is the same as before.

### Added

- `data-type` on a header cell sets the type of its column: `number`, `date`, `datetime`, `boolean` or `text`. On a body cell, it sets the type of that cell.
- `data-format` sets the Excel number format, for example `#,##0.00` or `dd mmm yyyy`.
- `data-value` gives the value for Excel when the cell text has a format, for example `<td data-value="1299.5">$1,299.50</td>`.
- The `detectNumbers` option converts plain number text in body cells to numbers. It is off by default.
- The `dateTimeZone` option sets the time zone for `Date` objects. The default is `"local"`.
- `writeRows` accepts `boolean` and `Date` values, a `type` for each cell, and `numberFormat` in the style.
- `convert`, `convertToFile` and `convertToBuffer` accept an `options` argument for `detectNumbers` and `dateTimeZone`.
- An example: `examples/07-numbers-and-dates`.

### Changed

- **A row with only `<th>` cells is a header row.** Its `data-type` and `data-format` apply to the columns below it.
  What to do: nothing, unless you put `data-type` on a `<th>` in a body row.

## 0.7.0 (2026-12-05)

This version adds more than one sheet in a file. You do not have to change your code.

### Added

- `addSheet(name, options)`: completes the open sheet and starts a new sheet. Each sheet has its own header, column widths, merged cells and row limit.
- The `position` option of `addSheet` sets the tab position. A sheet that you write last can be the first tab.
- The `expectedRows` option of `addSheet` checks the size of the new sheet.
- `remainingRows`: the number of rows that the open sheet can still hold. Use it to start a new sheet before the limit.
- `end()` now also returns `sheets`: the name and the number of rows of each sheet, in tab order.
- An example: `examples/06-multiple-sheets`.

### Changed

- **`rowCount` and `maxRows` apply to the open sheet.** With one sheet, the values are the same as before.
  What to do: nothing.

## 0.6.0 (2026-12-05)

This version writes the Excel file as a stream. Memory use stays the same for 1,000 rows or 1,000,000 rows. You do not have to change your code.

### Added

- `createXlsxWriter(output, options)`: a new writer for large exports. The output is a file path or a Node.js stream, for example an HTTP response. Each write waits until the output accepts the data. If an error occurs, `abort()` removes the partial file.
- `html`: a template function that escapes values from your data. A name such as `Tom & Jerry` stays as text and does not break the table.
- `escapeHtml(value)`: escapes one value.
- A `style` or `class` on `<tr>` now applies to all cells in the row.
- A `rowspan` can now continue from one batch of rows to the next batch.
- The `expectedRows` option: the writer stops before it writes data if the rows do not fit in one sheet.
- The `logger` option: a function that receives progress messages.
- Examples that read data in pages, as from a database. See `examples/`.
- Instructions for AI coding agents: `AGENTS.md` and `skills/xlsx-tools/SKILL.md`.

### Fixed

- Colors in the form `rgb()` and `rgba()` were black. Now they have the right color.
- The color in a `border` value, for example `2px solid #333333`, was black. Now it has the right color.
- An unknown color or `transparent` made a black cell. Now the cell keeps the default color.
- In tables with more than 10,000 rows, merged cells lost their style, and some merged cells were lost. Now all merged cells are right.
- `rowspan="0"` made a file that Excel reported as damaged. Now it counts as 1.
- A body row with more cells than the header lost its last cells. Now the table becomes wider.
- `convertStream` read only the first table. Now it reads all tables, the same as `convert`.
- Very long text made a row taller than Excel allows. Now a row is a maximum of 409.5 points high.
- Text longer than 32,767 characters made a file that Excel reported as damaged. Now the text stops at 32,767 characters. This is the Excel limit for one cell.
- A font size above 409 made a file that Excel reported as damaged. Now the font size is a maximum of 409.
- The files are smaller. 1,000,000 rows make an 18 MB file. Before, they made a 157 MB file.

### Changed

- **The library does not write to the console.** Before, it wrote progress messages.
  What to do: to see progress, give a function in the `logger` option.
- **Empty `<tr>` rows are not in the file.** An empty row inside a `rowspan` stays.
  What to do: if you need an empty row, put one empty `<td>` in it.
- **A sheet holds a maximum of 1,048,576 rows.** More rows cause a `SheetRowLimitError`. Before, the library did not check this limit.
  What to do: split large data into more than one file.
- **`createXlsxWriter` checks the sheet name.** A name that Excel cannot open causes an error before the writer opens the file.
  What to do: use 1 to 31 characters, without `[ ] : * ? / \`.
- **Errors from `convert` and `convertStream` keep the first error.** The first error is in `error.cause`.
  What to do: nothing. The error message is the same as before.

### Removed

- The dependencies `xlsx-js-style` and `cheerio`. The package now uses only `fflate` and `htmlparser2`.

## 0.5.0 (2026-07-15)

### Changed

- The package has a new name: `@faber-eng/xlsx-tools`. The old name was `@nodewave/table-to-xlsx`.
  What to do: install `@faber-eng/xlsx-tools` and change your imports.

## 0.4.1 (2025-09-02)

### Fixed

- In the stream processor, styles and merged cells in large tables were wrong.

## 0.4.0 (2025-09-02)

### Added

- `createStreamProcessor`: send the rows of a large table in batches.

## 0.3.0 (2025-09-01)

### Added

- Column widths and row heights fit the text.

### Fixed

- Borders of merged cells were wrong.
- Font sizes were wrong.

## 0.2.0 (2025-08-30)

### Added

- Styles from CSS: background color, text color, text alignment, font size, font weight and borders.
- The classes `text-left`, `text-center`, `text-right`, `font-bold` and `font-normal`.
- Color names, for example `red`.

### Removed

- `TitleConfig`. Put titles in the table header.

## 0.1.1 (2025-08-30)

### Added

- The first version: HTML tables to Excel files, with styles and merged cells.
