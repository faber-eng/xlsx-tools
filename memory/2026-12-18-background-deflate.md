# Background deflate

Date: 2026-12-18. Version 0.27.0.

## Decision

- The background compression is OFF by default. The public option `backgroundCompression` (default `false`) turns it on. It is in `XlsxWriterOptions` and in `HtmlConvertOptions` (`convert` and `convertToFile` with a file path). It sets the internal `backgroundDeflate`. The default is the sync compression of 0.26.0. The compressed bytes of each part are the same. The file differs in one byte for each entry, because the central directory has the data descriptor flag. In sync mode, `queuedBytes` is 0, so `queueFull` is always false.
- Why: on the bench box with 2 CPUs, the zlib stream used 33% to 42% more CPU time than 0.26.0. The wall time was often worse. With 1 CPU there was no extra cost. The p99 delay of the Node.js event loop went from 153 ms to 36 ms with 4 exports. Bun had no gain. The project rule: no CPU cost hidden behind extra cores. See `xlsx-tools-infra/bench/results/2026-12-18-npm-0.27.0-cpu2/summary.md`.
- The rest of this note describes the behavior with `backgroundCompression: true`.
- Earlier text of this decision: `createXlsxWriter` used the stream always. The public option did not exist.

- `createXlsxWriter` and all functions that use it (the conversions, `csvToXlsx`, `jsonToXlsx`, `xlsToXlsx`, and `convert` and `convertToFile` with a file path) compress the sheets, the drawings and the media. Each zip entry has one `zlib.createDeflateRaw` stream, but a media entry of 64 KiB or less uses the sync class. The class is `BackgroundZipDeflate` in `src/native-deflate.ts`. There is no public option. The internal option is `backgroundDeflate` of `WorkbookStreamWriter`.
- `createStreamProcessor` and `convert` to a buffer keep `NativeZipDeflate`, which calls `deflateRawSync` for each chunk. These paths use `SyncFileSink` or `BufferSink` and have no `await` for back pressure.
- Small parts (`styles.xml`, the relationships, the charts, the workbook) always use the sync class. They have a few KB, and each of them is complete when `push` returns, so the zip writer can add the next entry.
- `push` queues the chunk and returns. The entry gives only one chunk to zlib at a time. `queuedBytes` is the number of uncompressed bytes in the queue and in zlib. `idle()` resolves when zlib takes the last queued chunk. `drained(limit)` resolves when `queuedBytes` is at most `limit`. `finished()` resolves after the last compressed byte went to the zip. The writer waits for `finished()` before it adds the next entry. The zip writer refuses a new entry while an earlier entry is open.
- `WorkbookStreamWriter.flushed(limit)` waits until `queuedBytes` of the open sheet entry is at most `limit` (default `MAX_QUEUED_BYTES`, 128 KiB), and then for the output. So back pressure of the output reaches the caller. `flushed(0)` is the same as `idle()`. `writeRows` calls `flushed(0)` at its end, so a failed output rejects the call that wrote the data. The media loop reuses one 64 KiB block, so it waits for `idle()` after each block.
- The XML text that waits in the queue has a bound. These are external buffers, and a test of the heap does not see them. The writer checks `queueFull` (`queuedBytes` above 128 KiB) after each row in `addRows` and calls `flushed()` when it is true. `writeTable` of `index.ts` calls `flushed()` after each row. `completeSheet` writes the merged cells in a loop that waits every 1,024 cells when the queue is full. The bound is 128 KiB plus one emitted row. One row is the unit, because the code that builds a row cannot wait. A row has 16,384 cells at most, and each cell has 32,767 characters at most. So the worst row has about 512 MB of XML, and the same text is already in memory in the rows of the caller.
- A `skipRows` inside an open rowspan writes one empty row for each skipped row. `TableLayout.addRowPaced` writes them one at a time and waits after each one when the queue is full. `addRows` and `writeTable` use it for each row that has `skipRows`. The sync `addRow` stays for `createStreamProcessor`. Without it, 600,000 rows of 100 cells filled the queue with about 130 MB of XML before the first wait. The skip still writes the same bytes, also when the rowspans close inside the skip.
- Two writes are not bounded by 128 KiB. The width sample (1,000 rows by default) ends with one run that writes the XML of all sample rows. `WIDTH_SAMPLE_CHARS` and `WIDTH_SAMPLE_CELLS` limit the sample. The worst case is about 10 MB for each sheet. The rows are in memory at that time. The data validations (one entry for each column, 255 characters at most) go to the queue in one piece. This is the same as 0.26.0.
- A caller that uses `WorkbookStreamWriter` directly with `backgroundDeflate` must check `queueFull` after each row, and must wait for `flushed()` when it is true.
- Parts of more than 256 KiB (`styles.xml` near the style limit) go through the stream path in 64 KiB pieces. The other small parts use the sync class.
- `abort()` stores the reason of the caller (or `The export was aborted`) as the failure of the zip. A failed output also sets that failure. Both then call `terminate()` of each entry. `terminate()` destroys the zlib stream, drops the queue and rejects the waiting promises, so the waiting calls reject with the stored reason. A promise exists only while some code waits, so a failure does not make an unhandled rejection. A zlib error calls the zip callback one time, and the zip writer ends all entries. The writer reports the first failure of the zip callback (a failed output, the 4 GiB limit) before the generic message of a stopped entry.
- The size checks run in `push`, before the chunk goes to the queue. The limit of 0xFFFFFFFF compressed bytes runs in the zip writer when the compressed bytes come.
- The zlib stream uses an output chunk of 64 KiB. With the default of 16 KiB, the CPU time was about 5% higher, because there were 4 times more `data` events and writes.

## The drain race

`WritableSink.flushed()` used a flag that only a call of `flushed()` could clear. When the data comes from a thread (zlib), `drain` can fire before the next call of `flushed()`. The flag then stays true, and `flushed()` waits for a `drain` that already came. The export hangs.

The fix: `flushed()` asks `writable.writableNeedDrain` (Node.js 15.2 and later, and Bun 1.4). When a runtime has no such property, a `drain` listener of the sink clears the flag at once. `flushed()` also rejects when the stream is already destroyed, because `writableNeedDrain` is false for a destroyed stream, and the `error` event comes one tick later.

## Why

- `deflateRawSync` of a chunk of 64 KiB takes about 5 ms and blocks the event loop. A server that runs several exports in one process then answers slowly. A zlib stream does the work in the thread pool of libuv.
- We measured 4 exports in one process on the bench box (Node.js). The p99 of the event loop delay went from 153 ms to 36 ms.
- One stream for each entry has no sync flush after each chunk. The files are about 6% smaller (1,000,000 rows: 35,121,148 bytes before, 32,886,071 bytes now).
- The thread pool is not free. With 1 CPU, the CPU time is the same. With 2 CPUs, it is 33% to 42% higher than the sync version, and the wall time is often not better. This is why the option is off by default.

## The queue limit

- The limit is 128 KiB, two chunks of 64 KiB: one in zlib and one that waits, while the writer builds the next. We tried 64 KiB, 128 KiB, 256 KiB, 512 KiB, 1 MiB, 2 MiB and 4 MiB on a table of 1,000,000 rows. With 128 KiB, the wall time was the lowest and the CPU time was not higher than the sync-flush version. With 256 KiB, the time was the same as the version before the limit. With 512 KiB and more, the export was slower, probably because the chunks left the CPU cache before zlib read them. With 64 KiB, `queueFull` was true after almost each chunk, and the writer waited for each row.
- A limit of 1 MiB or more also means more external memory without a speed gain. Without the limit, a table with 64 cells of 32,767 characters in each row used much more RSS than the sync version. The queue held the XML of whole batches. With the limit, the RSS is not higher than the sync version. The tests `wide cells keep the queue of uncompressed XML bounded` and `a slow output with back pressure stays bounded and finishes` check this.

- A zlib stream keeps native memory until it closes. One stream for each image made 100,000 images use about 3 times more RSS than 0.26.0. A picture of 64 KiB or less is one block, so the sync class compresses it with no stream.

## Do not

- Do not use the stream path in `createStreamProcessor`. It needs sync pushes.
- Do not add a new zip entry before `finished()` of the earlier entry.
- Do not give the entry a buffer that you reuse, unless you wait for `idle()` first.
- Do not call `writeRow` of a `WorkbookStreamWriter` with `backgroundDeflate` in a loop without a check of `queueFull`.

The buffer tests measure growth after a forced collection, from a baseline that they take at the start. Before, the slow output test read `arrayBuffers` without a collection. A Bun run on Linux then showed 322 MB from the garbage of earlier tests (CI runs 50382019835 and 50519673888). The queue limits in that run passed.
