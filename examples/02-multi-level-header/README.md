# 02: Multi-level header

This example exports sales by branch. The header has a title row and two levels of column names.

```sh
npx ts-node examples/02-multi-level-header/index.ts
```

Output: `examples/output/02-multi-level-header.xlsx`

## The header

```html
<tr><th colspan="7">Sales by branch, 2026 (IDR)</th></tr>
<tr>
    <th rowspan="2">Region</th>
    <th rowspan="2">Branch</th>
    <th colspan="4">Quarterly sales</th>
    <th rowspan="2">Total</th>
</tr>
<tr><th>Q1</th><th>Q2</th><th>Q3</th><th>Q4</th></tr>
```

- `colspan="4"` on "Quarterly sales" merges 4 cells in one row.
- `rowspan="2"` on "Region", "Branch" and "Total" merges 2 cells in one column.
- The title row uses `colspan="7"` to go across all columns.

The writer merges these cells in Excel. Each cell in a merged area gets the style of the first cell, so the borders and the colors stay correct.

## Column widths

The writer calculates the column widths from the first 1,000 rows. Use the `widthSampleRows` option to change this number. A larger number uses more memory.

## An array of fragments

The quarter cells come from a loop. The loop puts each `html` fragment in an array. `html` inserts an array of fragments without escaping:

```ts
const quarterCells: HtmlFragment[] = []
for (const quarter of quarters) quarterCells.push(html`<th>${quarter}</th>`)
await writer.writeHeader(html`<tr>${quarterCells}</tr>`)
```

Previous: [01-flat-table](../01-flat-table/README.md). Next: [03-grouped-rowspan](../03-grouped-rowspan/README.md)
