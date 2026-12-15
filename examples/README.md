# Examples

These examples show how to export database data to `.xlsx` files with `@faber-eng/xlsx-tools`.

Each example reads rows in pages, as an application reads rows from a database. Each example then writes the rows to the file one page at a time. Only one page is in memory at a time.

## Run an example

1. Install the dependencies in the repository root:

   ```sh
   npm install
   ```

2. Run an example:

   ```sh
   npx ts-node examples/01-flat-table/index.ts
   ```

3. Open the file in `examples/output/`.

The examples import from `../../index`. In your application, import from `@faber-eng/xlsx-tools`.

## Examples

| Example | What it shows |
|---|---|
| [01-flat-table](01-flat-table/README.md) | A simple table. Header style, cell colors from the data, escaping. |
| [02-multi-level-header](02-multi-level-header/README.md) | Header rows with `colspan` and `rowspan`, and a title row. |
| [03-grouped-rowspan](03-grouped-rowspan/README.md) | Body cells with `rowspan` that continue into the next page. |
| [04-large-export](04-large-export/README.md) | 1,000,000 rows with flat memory use. |
| [05-outputs](05-outputs/README.md) | Output to a file, an HTTP response, a buffer, and Amazon S3. |
| [06-multiple-sheets](06-multiple-sheets/README.md) | More than one sheet. Tab order. Split large data into sheets. |
| [07-numbers-and-dates](07-numbers-and-dates/README.md) | Number, date and true/false columns with Excel formats. |
| [08-formulas-links-lists](08-formulas-links-lists/README.md) | `writeObjects`, formulas, links and dropdown lists. |
| [09-read-rows](09-read-rows/README.md) | Read an `.xlsx` file row by row with flat memory. |
| [10-convert-csv](10-convert-csv/README.md) | Convert between `.xlsx`, CSV and JSON with flat memory. |
| [11-images](11-images/README.md) | Pictures in cells and a logo on a sheet. |
| [12-charts](12-charts/README.md) | Column, line and pie charts, also on a summary sheet. |

## The sample data

The files in [`data/`](data) contain JSON rows. Each row has the shape of a database row.

| File | Rows | Use |
|---|---|---|
| `transactions.json` | 40 | Flat rows: one row for each transaction. |
| `sales-by-region.json` | 9 | Branches in regions, with sales for each quarter. |
| `orders.json` | 23 | Order lines. One order has one or more lines. |

[`shared/fake-db.ts`](shared/fake-db.ts) gives the rows in pages. It works like this SQL query (keyset pagination):

```sql
SELECT * FROM transactions WHERE id > $cursor ORDER BY id LIMIT $pageSize
```

To use your database, replace `keysetPages(...)` with your own query loop. Keep these rules:

- Read one page at a time. Do not collect all rows in one array.
- Sort in SQL. Use a cursor column with an index, for example `id`.
- Write the page, then `await` the writer, then read the next page. This stops the database read when the output is slow.

## The pattern

All examples use the same steps:

```ts
import { createXlsxWriter, html } from '@faber-eng/xlsx-tools'

const writer = createXlsxWriter('report.xlsx')
try {
    await writer.writeHeader(html`<tr><th>ID</th><th>Customer</th></tr>`)

    for await (const page of db.pages()) {
        let rowsHtml = ''
        for (const row of page) {
            rowsHtml += html`<tr><td>${row.id}</td><td>${row.customer}</td></tr>`
        }
        await writer.writeChunk(rowsHtml)
    }

    await writer.end()
} catch (error) {
    await writer.abort(error as Error)
    throw error
}
```

- `html` escapes each value. A customer name such as `Tom & Jerry` or `<b>` stays as text.
- The examples use `for` loops and add to one string. They do not use `map(...).join('')`, because that makes one more array for each page.
- `abort()` removes the partial file when an error occurs.

## Check the examples

```sh
npm run examples:check
```

This command does a type check of all examples.
