# 06: Multiple sheets

This example writes one file with more than one sheet:

- The transactions go into sheets of 16 rows each: `Transactions 1`, `Transactions 2` and the next sheets.
- A `Summary` sheet has the totals for each status. The example writes this sheet last, but its tab is first.

```sh
npx ts-node examples/06-multiple-sheets/index.ts
```

Output: `examples/output/06-multiple-sheets.xlsx`

## What it shows

- **`addSheet(name)`** completes the open sheet and starts a new sheet. Each sheet has its own header, column widths and merged cells.
- **`addSheet(name, { position: 0 })`** puts the tab first. The tab order does not have to be the write order.
- **`remainingRows`** tells you how many rows the open sheet can still hold. Start a new sheet before it becomes 0.
- **Totals during the export.** The example adds each row to the totals while it writes the row. It does not keep the rows.

## Split large data into sheets

An Excel sheet holds a maximum of 1,048,576 rows. To export more rows into one file, start a new sheet before the limit:

```ts
for await (const page of db.pages()) {
    if (writer.remainingRows < page.length) {
        sheetNumber++
        await writer.addSheet(`Data ${sheetNumber}`)
        await writer.writeHeader(header)
    }
    let rowsHtml = ''
    for (const row of page) rowsHtml += html`<tr><td>${row.id}</td><td>${row.name}</td></tr>`
    await writer.writeChunk(rowsHtml)
}
```

This example sets `maxRows: 16` to show this with a small number of rows. In your application, do not set `maxRows`. The default is the Excel limit.

## Rules

- Write each sheet completely before you start the next sheet. You cannot go back to an earlier sheet.
- Each sheet name must be different. Upper case and lower case letters count as the same.
- A `rowspan` that is open at `addSheet` stops at the last row of its sheet.

Previous: [05-outputs](../05-outputs/README.md). Next: [07-numbers-and-dates](../07-numbers-and-dates/README.md). Back to [all examples](../README.md)
