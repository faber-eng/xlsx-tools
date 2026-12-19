# 15: Product catalog with pictures

This example writes a product catalog. Each product has a photo in a cell. The sheet has a company logo.

```sh
npx ts-node examples/15-product-catalog-pictures/index.ts
```

Output: `examples/output/15-catalog.xlsx`

## What it shows

- **A picture in a cell.** `image(buffer, { width, alt })` is a value for `writeObjects`. The picture goes in the cell of its column.
- **A logo on the sheet.** `addImage(buffer, { cell: 'F1' })` puts a picture with a fixed size on the sheet. It floats over the cells.
- **Alternative text.** `alt` gives a text for screen readers.
- **Result.** `end()` gives the number of pictures in `result.images`.

## Rules

- The example makes small PNG files in the program. In your application, read the image files from disk or from storage.
- PNG, JPEG and GIF are the formats that the writer accepts. The writer skips a bad image, unless you set `onImageError: 'error'`.
- Each picture adds its bytes to the file. Use small pictures for a long list.

## Check

The file `expected/15-catalog.xlsx.json` has the cell values and the number of pictures. Run `npm run examples:verify` to compare them.

Previous: [14-sales-charts](../14-sales-charts/README.md). Next: [16-order-form-with-lists](../16-order-form-with-lists/README.md)
