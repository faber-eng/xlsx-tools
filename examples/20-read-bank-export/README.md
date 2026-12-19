# 20: Read a bank export

Many banks and programs save an `.xls` file that is not a real Excel file. The file can be an HTML table, a SpreadsheetML file or text with tabs. This example reads three such files with the same code.

```sh
npx ts-node examples/20-read-bank-export/index.ts
```

Output: `examples/output/20-bank-export.json`

Input: `input/bank-html.xls`, `input/bank-spreadsheetml.xls` and `input/bank-tab.xls`. Each file has the same three transactions. A person wrote these files by hand.

## What it shows

- **The same call for each format.** `workbook.rows()` finds the format from the bytes. It does not use the name of the file.
- **The format.** `openWorkbook(file)` gives `workbook.format`: `html`, `spreadsheetml` or `tsv`. A real Excel file gives `xls` or `xlsx`.
- **Types.** HTML and text files have no cell types. The reader reads `3,200.00` as the number 3200 and `2026-11-03` as a `Date`.
- **Empty cells.** An empty cell gives `null`.

## Rules

- Set `types: false` to get text for each cell, without number and date detection.
- The reader detects the text encoding. Set `encoding` when the file has no byte order mark or no charset, and the detection is wrong.
- For a file from a user, set the limits `maxSourceBytes`, `maxUncompressedBytes`, `maxCells` and `maxTextChars`. The program sets all four.

## Check

The file `expected/20-bank-export.json` has the format and the rows of each file. Run `npm run examples:verify` to compare them.

Previous: [19-import-objects](../19-import-objects/README.md). Next: [21-convert-old-xls](../21-convert-old-xls/README.md)
