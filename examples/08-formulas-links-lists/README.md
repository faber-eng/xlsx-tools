# 08: Formulas, links and dropdown lists

This example exports the transactions with `writeObjects`. It adds a dropdown list, a link in each row and a total formula.

```sh
npx ts-node examples/08-formulas-links-lists/index.ts
```

Output: `examples/output/08-formulas-links-lists.xlsx`

## What it shows

- **Objects as rows.** `writeObjects` writes the header row one time. Then it writes one row for each object.
- **A dropdown list.** `list: ['posted', 'pending', 'failed']` on a column gives each data cell of the column a list in Excel.
- **A link.** `link(url, text)` makes a cell that opens the address. The cell is blue and underlined.
- **A formula.** `formula('SUM(C2:C41)')` makes a cell that Excel calculates when it opens the file. The total row also has no saved result.

## Memory

A link is a `HYPERLINK` formula in its own cell. The writer keeps no link in memory. A dropdown list uses one small entry for each column.

Previous: [07-numbers-and-dates](../07-numbers-and-dates/README.md). Next: [09-read-rows](../09-read-rows/README.md)
