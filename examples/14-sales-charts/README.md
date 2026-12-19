# 14: Sales charts

This example writes monthly sales by region on one sheet. A summary sheet has a column chart and a pie chart of the same data.

```sh
npx ts-node examples/14-sales-charts/index.ts
```

Output: `examples/output/14-sales-charts.xlsx`

## What it shows

- **Data first.** Write the data sheet with `writeObjects`. A chart reads the cells of the data sheet, so it uses no extra memory.
- **A summary sheet in front.** `addSheet('Summary', { position: 0 })` puts the new sheet in the first tab.
- **A column chart.** `categories: 'A'` uses column A for the labels. Each entry of `series` is one column of numbers.
- **A pie chart.** `categories: 'B1:D1'` and `values: 'B7:D7'` use a row of cells. This chart shows the sales of June.
- **Chart options.** `title`, `yAxisTitle`, `legend`, `numberFormat` and `dataLabels` set the text and the format.

## Rules

- Call `addChart` after the data sheet is complete. The chart cannot use rows that you did not write yet.
- A chart has no saved values. Excel, LibreOffice and Google Sheets read the cells. macOS Quick Look and Numbers show an empty chart.
- A bad range or sheet name throws a `ChartError`.

## Check

The file `expected/14-sales-charts.xlsx.json` has the cell values of each sheet and the number of charts. Run `npm run examples:verify` to compare them.

Previous: [13-merged-header-and-groups](../13-merged-header-and-groups/README.md). Next: [15-product-catalog-pictures](../15-product-catalog-pictures/README.md)
