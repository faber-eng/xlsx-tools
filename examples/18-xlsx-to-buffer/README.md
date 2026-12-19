# 18: Make an .xlsx file in a buffer

This example makes an `.xlsx` file in memory. It uses the buffer as an e-mail attachment and as the body of an HTTP response.

```sh
npx ts-node examples/18-xlsx-to-buffer/index.ts
```

Output: `examples/output/18-stock.xlsx`

## What it shows

- **A buffer from HTML.** `convertToBuffer(html, options)` gives a `Buffer` with the whole file. No file goes to the disk.
- **Number detection.** `detectNumbers: true` turns text such as `1299.5` into numbers.
- **An e-mail attachment.** The mail object has the buffer as `content`. Most mail libraries accept this shape.
- **A function response.** A serverless function can return the file as a base64 string, with `isBase64Encoded: true`.
- **A read back.** `readRows(buffer)` reads the file again from the buffer.

## Rules

- The whole file stays in memory. Use this method for small files only.
- For a big export, use `createXlsxWriter` with a file path or with a stream. See [05-outputs](../05-outputs/README.md).
- Build the body of the table with `html`. Do not join strings from users by hand.

## Check

The file `expected/18-stock.xlsx.json` has the cell values that `readRows` gives. Run `npm run examples:verify` to compare them.

Previous: [17-split-across-sheets](../17-split-across-sheets/README.md). Next: [19-import-objects](../19-import-objects/README.md)
