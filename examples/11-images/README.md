# 11: Pictures

This example exports the transactions with a status icon in each row and a logo on the sheet.

```sh
npx ts-node examples/11-images/index.ts
```

Output: `examples/output/11-images.xlsx`

## What it shows

- **A picture in a cell.** `image(source, { alt })` in `writeObjects` anchors a picture to the cell. The row gets higher when the picture needs more room. A picture that is wider than the column gets smaller.
- **A logo.** `await writer.addImage(source, { cell: 'G1' })` puts a picture with a fixed size on the sheet. The row heights do not change.
- **One copy of each image.** All rows use the same three icons. The file holds each icon one time.

## Memory

The writer does not keep image bytes in memory. It writes them to a temporary file and removes the file at the end. Use `tempDir` to choose the folder.

Previous: [10-convert-csv](../10-convert-csv/README.md)

Next: [12-charts](../12-charts/README.md)
