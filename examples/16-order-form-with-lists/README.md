# 16: Order form with lists

This example writes an order form. The Status column has a dropdown list. The last column has links. The last row has a total with a formula.

```sh
npx ts-node examples/16-order-form-with-lists/index.ts
```

Output: `examples/output/16-order-form.xlsx`

## What it shows

- **A dropdown list.** `list: ['Open', 'Shipped', 'Cancelled']` on a column limits the data rows to these items.
- **Links.** `link(url, text)` makes a cell with a link.
- **A formula.** `formula('SUM(D2:D6)', total)` writes the formula and its result. A program that does not calculate formulas still shows the result.
- **Frozen header and filter.** `freezeRows: 1` keeps the header on the screen. `autoFilter: true` adds filter buttons.
- **Row numbers.** `writer.rowCount` gives the last row, so the formula range is correct.

## Rules

- Items of a list cannot contain commas. For a long list, use `listFormula` with a range on another sheet.
- Use `formula()` only for formulas that your code writes. Do not give text from users to `formula()`.
- Calculate the result of the formula yourself. The writer does not calculate it.

## Check

The file `expected/16-order-form.xlsx.json` has the cell values, with the formulas. Run `npm run examples:verify` to compare them.

Previous: [15-product-catalog-pictures](../15-product-catalog-pictures/README.md). Next: [17-split-across-sheets](../17-split-across-sheets/README.md)
