# 04: Large export

This example writes 1,000,000 styled rows. Memory use stays flat: it does not increase with the number of rows.

```sh
npx ts-node examples/04-large-export/index.ts
npx ts-node examples/04-large-export/index.ts 100000
```

The argument is the number of rows. The default is 1,000,000.

Output: `examples/output/04-large-export.xlsx`

The example does not read a JSON file. It makes the rows in pages of 10,000 and does not keep them after it writes them.

## Results

On a Windows 10 laptop with Node.js 26, the writer benchmark (`npm run bench -- <rows> writer`) gives these results:

| Rows | Time | File size | Peak RSS |
|---|---|---|---|
| 100,000 | 1.9 s | 1.9 MB | 238 MB |
| 1,000,000 | 15.2 s | 18.4 MB | 352 MB |

Version 0.5.0 used 944 MB at 100,000 rows and 3.8 GB at 1,000,000 rows.

The writer can complete 1,000,000 rows with a 48 MB JavaScript heap limit (`--max-old-space-size=48`). Peak RSS is larger than the memory that the writer keeps, because Node.js frees memory late. `ts-node` also adds the memory of the TypeScript compiler.

## Options for large exports

- `expectedRows`: the number of rows that you expect. If it is more than the Excel limit, the writer fails before it writes data.
- `logger`: a function that receives progress messages every 100,000 rows.
- `widthSampleRows`: the number of rows for the column widths. The default is 1,000.

## Limits

- One sheet holds a maximum of 1,048,576 rows, with the header rows. A larger export fails with `SheetRowLimitError`. Split the data into more than one file.
- Merged cells stay in memory until the end of the sheet. A table with a merge on each row uses more memory.

Previous: [03-grouped-rowspan](../03-grouped-rowspan/README.md). Next: [05-outputs](../05-outputs/README.md)
