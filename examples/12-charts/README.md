# 12: Charts

This example exports the sales by branch and adds three charts: a column chart on the data sheet, and a line chart and a pie chart on a summary sheet.

```sh
npx ts-node examples/12-charts/index.ts
```

Output: `examples/output/12-charts.xlsx`

## What it shows

- **A chart on the data sheet.** `await writer.addChart({ type: 'column', cell: 'G2', series: [...] })` puts a chart with a fixed size on the open sheet. The chart reads the cells, so the rows do not use more memory.
- **A column or a key.** `{ values: 'B' }` uses all data rows of column B. `{ values: { key: 'q1' } }` uses the column of that `writeObjects` key. `'B2:B5'` is an explicit range.
- **A summary sheet.** Write the data sheet first. Then call `addSheet('Summary', { position: 0 })` and put the charts on it with `dataSheet: 'Sales'`. The data sheet must be complete or open, so the summary sheet comes second in the code and first in the tabs.
- **Series names.** The name of a series is its header cell, unless you set `name`.

## Limits

The file has no cached chart values. Excel, LibreOffice and Google Sheets read the cells and show the chart. macOS Quick Look and Numbers show an empty chart.

Previous: [11-images](../11-images/README.md)
