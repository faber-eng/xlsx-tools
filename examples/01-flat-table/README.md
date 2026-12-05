# 01: Flat table

This example exports the transactions table. Each database row becomes one Excel row.

```sh
npx ts-node examples/01-flat-table/index.ts
```

Output: `examples/output/01-flat-table.xlsx`

## What it shows

- **Header style on the row.** The `style` on `<tr>` applies to all header cells.
- **Styles from the data.** A negative amount is red. Each status has a color.
- **Alignment with classes.** `text-left` and `text-right` set the alignment. The default is center.
- **Escaping.** `html` escapes each value, so text from the database cannot break the HTML.

## Supported CSS

| Property | Example |
|---|---|
| `background-color` | `#f5f5f5`, `rgb(245, 245, 245)`, `lightgray` |
| `color` | `#c82333`, `red` |
| `font-size` | `14px` |
| `font-weight` | `bold`, `600` |
| `text-align` | `left`, `center`, `right` |
| `border`, `border-color`, `border-style` | `2px solid #333333` |

Classes: `text-left`, `text-center`, `text-right`, `bold`, `font-bold`, `font-normal`, `border-none`.

## Limitation

All values in this example are text. Excel formulas such as `SUM` do not use them. To get numbers and dates, see [07-numbers-and-dates](../07-numbers-and-dates/README.md).

Next: [02-multi-level-header](../02-multi-level-header/README.md)
