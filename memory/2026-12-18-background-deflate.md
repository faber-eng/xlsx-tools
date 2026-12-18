# Background deflate

Date: 2026-12-18. Version 0.27.0.

## Decision

- `createXlsxWriter` and all functions that use it (the conversions, `csvToXlsx`, `jsonToXlsx`, `xlsToXlsx`, and `convert` and `convertToFile` with a file path) compress the sheets, the drawings and the media. Each zip entry has one `zlib.createDeflateRaw` stream. The class is `BackgroundZipDeflate` in `src/native-deflate.ts`. There is no public option. The internal option is `backgroundDeflate` of `WorkbookStreamWriter`.
- `createStreamProcessor` and `convert` to a buffer keep `NativeZipDeflate`, which calls `deflateRawSync` for each chunk. These paths use `SyncFileSink` or `BufferSink` and have no `await` for back pressure.
- Small parts (`styles.xml`, the relationships, the charts, the workbook) always use the sync class. They have a few KB, and each of them is complete when `push` returns, so the zip writer can add the next entry.
- `push` queues the chunk and returns. The entry gives only one chunk to zlib at a time. `idle()` resolves when zlib takes the last queued chunk. `finished()` resolves after the last compressed byte went to the zip. The writer waits for `finished()` before it adds the next entry. The zip writer refuses a new entry while an earlier entry is open.
- `WorkbookStreamWriter.flushed()` waits for `idle()` of the open sheet entry and then for the output. So back pressure of the output reaches the caller. One call of `writeRows` can queue up to 256 rows or 65,536 cells (pieces of 64 KiB) before it waits. The XML text in memory has the same bound as before. The media loop reuses one 64 KiB block, so it waits for `idle()` after each block.
- `abort()` and a failed output call `terminate()` of each entry. It destroys the zlib stream, drops the queue and rejects the waiting promises. A promise exists only while some code waits, so a failure does not make an unhandled rejection. A zlib error calls the zip callback one time, and the zip writer ends all entries. The writer reports the first failure of the zip callback (a failed output, the 4 GiB limit) before the generic message of a stopped entry.
- The size checks run in `push`, before the chunk goes to the queue. The limit of 0xFFFFFFFF compressed bytes runs in the zip writer when the compressed bytes come.
- The zlib stream uses an output chunk of 64 KiB. With the default of 16 KiB, the CPU time was about 5% higher, because there were 4 times more `data` events and writes.

## The drain race

`WritableSink.flushed()` used a flag that only a call of `flushed()` could clear. When the data comes from a thread (zlib), `drain` can fire before the next call of `flushed()`. The flag then stays true, and `flushed()` waits for a `drain` that already came. The export hangs.

The fix: `flushed()` asks `writable.writableNeedDrain` (Node.js 15.2 and later, and Bun 1.4). When a runtime has no such property, a `drain` listener of the sink clears the flag at once. `flushed()` also rejects when the stream is already destroyed, because `writableNeedDrain` is false for a destroyed stream, and the `error` event comes one tick later.

## Why

- `deflateRawSync` of a chunk of 64 KiB takes about 5 ms and blocks the event loop. A server that runs several exports in one process then answers slowly. A zlib stream does the work in the thread pool of libuv.
- We measured 4 exports of 100,000 rows in one process (Node.js 26). The p99 of the event loop delay went from 21 ms to 5.5 ms.
- One stream for each entry has no sync flush after each chunk. The files are about 6% smaller (1,000,000 rows: 35,121,148 bytes before, 32,886,071 bytes now).
- The thread pool is not free. The CPU time stays the same: 1,000,000 rows, median of 7 runs: 8.31 s before and 8.47 s after (+2%). Pinned to 1 CPU: 7.48 s before and 7.34 s after. The wall time falls by 13% (several CPUs) and by 6% (1 CPU).

## Do not

- Do not use the stream path in `createStreamProcessor`. It needs sync pushes.
- Do not add a new zip entry before `finished()` of the earlier entry.
- Do not give the entry a buffer that you reuse, unless you wait for `idle()` first.
