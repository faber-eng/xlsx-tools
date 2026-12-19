# 26: Stop an export on timeout

This example stops an export before it ends. A signal tells the program to stop. The program calls `abort()`, and no partial file stays on the disk. The old file stays too.

```sh
npx ts-node examples/26-stop-export-on-timeout/index.ts
```

Output: `examples/output/26-orders.xlsx` and `examples/output/26-stop-export.json`

## What it shows

- **A signal.** The program combines two signals with `AbortSignal.any`: a timeout of 60 seconds and a signal that the program stops by itself.
- **Check between pages.** The writer has no `signal` option. The program calls `signal.throwIfAborted()` before each page of rows.
- **A deterministic stop.** The first export has no stop, and it writes 45 orders. The second export stops after page 2, so the result is always the same. In an application, the timeout or Ctrl+C stops the export.
- **A partial file.** The writer writes to `26-orders.xlsx.part`. `abort(reason)` removes the partial file.
- **A safe replace.** After `end()`, the program renames the `.part` file to the real name. A stopped export never touches the old file.
- **The report.** `26-stop-export.json` has the stop message and tells that no partial file stays. It also tells that the old file still has 46 rows.

## Rules

- Call `abort()` in the `catch` block. Use the reason of the signal as the error, so the log shows why the export stopped.
- For an HTTP response, you can make a signal from the `close` event of the response. Example 27 does not do this. It listens for the `close` event and calls `abort()` directly. See [27-web-frameworks](../27-web-frameworks/README.md).
- For Ctrl+C, call `controller.abort()` in a `SIGINT` handler. Remove the handler after the export.

## Check

The file `expected/26-stop-export.json` has the result of both exports. The file `expected/26-orders.xlsx.json` has the cell values of the file that stays. Run `npm run examples:verify` to compare them.

Previous: [25-json-to-xlsx](../25-json-to-xlsx/README.md). Next: [27-web-frameworks](../27-web-frameworks/README.md)
