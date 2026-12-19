# 13: Merged header and groups

This example writes order lines. The sheet has a title row and a header with merged cells. Each order is a group of rows with merged cells.

```sh
npx ts-node examples/13-merged-header-and-groups/index.ts
```

Output: `examples/output/13-orders.xlsx`

## What it shows

- **A title row.** One `<th colspan="6">` makes one merged cell over six columns.
- **A header with two levels.** `rowspan="2"` merges a header cell down. `colspan="3"` merges the group name "Line" over three columns.
- **Groups of rows.** The first line of an order has `rowspan` cells for the order, the customer and the date. The next lines of the order do not repeat these cells.
- **Cell types in the header.** `data-type="number"` and `data-format` set the type and the format of the whole column.

## Rules

- Count the lines of an order before you write its first line. The `rowspan` value is the number of lines.
- A group can continue in the next page. Write the next page with `writeChunk`. Do not repeat the `rowspan` cells.
- The reader gives an empty cell (`null`) for a cell that a merge covers.

## Check

The file `expected/13-orders.xlsx.json` has the cell values of each sheet. Run `npm run examples:verify` to compare them.

Previous: [12-charts](../12-charts/README.md). Next: [14-sales-charts](../14-sales-charts/README.md)
