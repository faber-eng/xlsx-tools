# Shorter text cells and late load (2026-12-27)

## Text cells

- `cellXml` and `prefixedCellXml` write `xml:space="preserve"` only when `needsSpaceAttribute` is true: the text is empty after the escape, or it has white space at its first or last character.
- The check uses the text after the cut to 32,767 units and after the escape. The escape removes characters that XML cannot hold. Example: U+0001, a space, `abc`. Before the escape, the first character is not a space. After it, the first character is a space.
- The white space is a fixed list in `src/xml.ts`. `trim()` in JavaScript and `unicode.IsSpace` in Go have different lists, and both ports must write the same XML.
- A tab or a line break inside the text does not need the attribute. Proof: Excel wrote `test/fixtures/read/text/excel-2003.xlsx` with `<t>line one`, a line break and `line two</t>`, without the attribute. In 151 real files of Excel, 480 texts with a tab or a line break inside are without it, and 1 text has it. In the same files, 3,648 of 3,648 texts with a space, a tab or a line break at an edge have it. A trial that also searched for line breaks cost 12% more instructions for rows with line breaks.
- Rich text, comments and the constant cells of a template keep the attribute. Their number is small.

## Late load

- The load of the package is mostly the lookup and compile time of each file. So the number of files counts, not the work at the start of a file.
- `openOutput` in `src/open-output.ts` loads `encrypted-sink` only for a password, and before a folder or a file exists.
- The writer must not import `zip-reader`, `text-encoding`, `legacy-decoders`, `random-access` or `office-password`. Shared constants are in `workbook-limits.ts` and `password-rules.ts`, and the byte views are in `latin1-view.ts`. `test/late-writer.test.ts` checks this.
- `src/late-api.ts` has the public functions that read, fill and convert. Each one loads its code at the call, before an output exists. The full documentation of these functions is there.
- `XlsxTemplate` is an abstract class in `src/xlsx-template.ts`, so `instanceof` works without the template code. The class in `template-writer.ts` extends it and has the same name.
- `index.ts` must not import a reader file. ESM reads all export names at the import, so a getter for a late export does not help there.
- Measured on the bench box at 1 CPU, 40 rounds, 0.36.0 against this change. The load goes from 153 to 71 ms of processor time. Load and one small export: -45%. Load and the first read: -14%. Load and the first template: no clear change. The longest block of the event loop at the first read is 47 ms (median), and at the first template 65 ms.
- Each late `require` has a literal path, so that a bundler finds the file.
