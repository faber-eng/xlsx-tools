import { mock, test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { spawnSync } from 'child_process'
import { monitorEventLoopDelay } from 'perf_hooks'
import { Transform, Writable } from 'stream'
import { createStreamProcessor, createXlsxWriter, readRows } from '../index'
import { BackgroundZipDeflate, NativeZipDeflate } from '../src/native-deflate'
import { BufferSink, WritableSink } from '../src/byte-sink'
import { openFileOutput } from '../src/file-output'
import { WorkbookStreamWriter } from '../src/workbook-writer'
import { utf8Bytes, ZipWriter } from '../src/zip-writer'
import { isBun } from './support/runtime'

import * as zlibTypes from 'zlib'

// Bun does not apply a replaced function of node:zlib to the library, so the tests replace methods of the deflate classes.
const zlib: typeof zlibTypes = require('zlib')
const MEGABYTE = 1024 * 1024

function findCollector(): (() => void) | undefined {
    if (typeof (globalThis as any).gc === 'function') return (globalThis as any).gc
    if (typeof (globalThis as any).Bun !== 'undefined') return () => (globalThis as any).Bun.gc(true)
    try {
        require('v8').setFlagsFromString('--expose-gc')
        return require('vm').runInNewContext('gc')
    } catch {
        return undefined
    }
}

const collectGarbage = findCollector()

interface QueueWatch {
    largestQueue: number
    largestBuffers: number
    baselineBuffers: number
    calls: number
    entries: BackgroundZipDeflate[]
    stop: () => void
}

// arrayBuffers also counts buffers that are freed but not collected, so the sample follows a forced collection.
// A mock of node:test keeps every argument, so these tests patch the method and restore it themselves.
function watchQueue(): QueueWatch {
    const watch: QueueWatch = { largestQueue: 0, largestBuffers: 0, baselineBuffers: 0, calls: 0, entries: [], stop: () => undefined }
    if (collectGarbage !== undefined) {
        collectGarbage()
        watch.baselineBuffers = process.memoryUsage().arrayBuffers
    }
    const prototype = BackgroundZipDeflate.prototype as any
    const original = prototype.process
    prototype.process = function (this: BackgroundZipDeflate, ...args: unknown[]) {
        original.apply(this, args)
        if (!watch.entries.includes(this)) watch.entries.push(this)
        watch.largestQueue = Math.max(watch.largestQueue, this.queuedBytes)
        if (++watch.calls % 16 === 0 && collectGarbage !== undefined) {
            collectGarbage()
            watch.largestBuffers = Math.max(watch.largestBuffers, process.memoryUsage().arrayBuffers)
        }
    }
    watch.stop = () => { prototype.process = original }
    return watch
}

function bufferGrowth(watch: QueueWatch): number {
    assert.ok(collectGarbage !== undefined, 'no garbage collector to sample after')
    assert.ok(watch.calls >= 16, `only ${watch.calls} queue calls, so no buffer sample`)
    return watch.largestBuffers - watch.baselineBuffers
}

function syncInputSizes(): number[] {
    const sizes: number[] = []
    const original = (NativeZipDeflate.prototype as any).process
    mock.method(NativeZipDeflate.prototype as any, 'process', function (this: NativeZipDeflate, chunk: Uint8Array, ...rest: unknown[]) {
        sizes.push(chunk.length)
        original.call(this, chunk, ...rest)
    })
    return sizes
}

function temporaryFile(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-background-')), name)
}

function sampleRow(index: number) {
    return { cells: [{ value: index }, { value: `Customer ${index}` }, { value: `customer${index}@example.com` }, { value: (index * 13.37) % 10000 }, { value: index % 2 === 0 ? 'paid' : 'open' }] }
}

async function writeSample(output: string | Writable, rows: number, batch = 1000, backgroundCompression = true): Promise<void> {
    const writer = createXlsxWriter(output, { backgroundCompression })
    for (let start = 0; start < rows; start += batch) {
        const rowsOfBatch = []
        for (let index = start; index < Math.min(start + batch, rows); index++) rowsOfBatch.push(sampleRow(index))
        await writer.writeRows(rowsOfBatch)
    }
    await writer.end()
}

async function withinSeconds<T>(seconds: number, work: Promise<T>): Promise<T> {
    let timer: NodeJS.Timeout | undefined
    const limit = new Promise<never>((_resolve, reject) => { timer = setTimeout(() => reject(new Error('timeout: the promise did not settle')), seconds * 1000) })
    try {
        return await Promise.race([work, limit])
    } finally {
        clearTimeout(timer)
    }
}

test('createXlsxWriter compresses the sheet in a zlib stream and not with deflateRawSync', async () => {
    const target = temporaryFile('stream.xlsx')
    const streams = mock.method(BackgroundZipDeflate.prototype as any, 'createStream')
    const syncSizes = syncInputSizes()
    try {
        await writeSample(target, 20000)
    } finally {
        mock.restoreAll()
    }
    assert.equal(streams.mock.callCount(), 1)
    for (const size of syncSizes) assert.ok(size < 16 * 1024, `deflateRawSync got ${size} bytes`)
    let count = 0
    for await (const row of readRows(target)) {
        assert.equal(row.values.length, 5)
        count++
    }
    assert.equal(count, 20000)
})

test('the default createXlsxWriter does not open a zlib stream', async () => {
    const target = temporaryFile('default.xlsx')
    const streams = mock.method(BackgroundZipDeflate.prototype as any, 'createStream')
    try {
        await writeSample(target, 20000, 1000, false)
    } finally {
        mock.restoreAll()
    }
    assert.equal(streams.mock.callCount(), 0)
    let count = 0
    for await (const _row of readRows(target)) count++
    assert.equal(count, 20000)
})

test('backgroundCompression: true opens a zlib stream', async () => {
    const target = temporaryFile('option.xlsx')
    const streams = mock.method(BackgroundZipDeflate.prototype as any, 'createStream')
    try {
        await writeSample(target, 20000, 1000, true)
    } finally {
        mock.restoreAll()
    }
    assert.equal(streams.mock.callCount(), 1)
})

test('createStreamProcessor keeps the sync deflate', async () => {
    const target = temporaryFile('sync.xlsx')
    const streams = mock.method(BackgroundZipDeflate.prototype as any, 'createStream')
    try {
        const processor = createStreamProcessor(target)
        processor.writeHeader('<thead><tr><th>A</th><th>B</th></tr></thead>')
        processor.writeChunk('<tr><td>1</td><td>x</td></tr>'.repeat(5000))
        await processor.finalize()
    } finally {
        mock.restoreAll()
    }
    assert.equal(streams.mock.callCount(), 0)
})

test('the stream path and the sync path write the same cells', async () => {
    const streamFile = temporaryFile('a.xlsx')
    const syncFile = temporaryFile('b.xlsx')
    await writeSample(streamFile, 3000)
    const writer = new WorkbookStreamWriter(openFileOutput(syncFile, { syncWrites: true }), {})
    for (let index = 0; index < 3000; index++) {
        const row = sampleRow(index)
        writer.writeRow(row.cells)
    }
    await writer.finish()
    const first: unknown[] = []
    const second: unknown[] = []
    for await (const row of readRows(streamFile)) first.push(row.values)
    for await (const row of readRows(syncFile)) second.push(row.values)
    assert.equal(first.length, 3000)
    assert.deepEqual(first, second)
    assert.ok(fs.statSync(streamFile).size < fs.statSync(syncFile).size)
})

test('Python zipfile reads the file of the stream path', { skip: spawnSync('python', ['-I', '-c', 'import zipfile']).status !== 0 }, async () => {
    const target = temporaryFile('python.xlsx')
    await writeSample(target, 5000)
    const result = spawnSync('python', ['-I', '-c', 'import sys, zipfile\nz = zipfile.ZipFile(sys.argv[1])\nprint(z.testzip())\nprint(len(z.namelist()))', target], { encoding: 'utf8' })
    assert.equal(result.status, 0, result.stderr)
    const lines = result.stdout.trim().split(/\r?\n/)
    assert.equal(lines[0], 'None')
    assert.ok(Number(lines[1]) >= 5)
})

test('the event loop keeps running while a large sheet is written', async () => {
    const target = temporaryFile('loop.xlsx')
    const syncSizes = syncInputSizes()
    const loop = monitorEventLoopDelay({ resolution: 1 })
    let ticks = 0
    const ticker = setInterval(() => { ticks++ }, 2)
    loop.enable()
    try {
        await writeSample(target, 150000)
    } finally {
        loop.disable()
        clearInterval(ticker)
        mock.restoreAll()
    }
    assert.ok(ticks > 20, `only ${ticks} timer ticks`)
    assert.ok(Math.max(...syncSizes) < 16 * 1024)
    assert.ok(loop.percentile(99) / 1e6 < 250, `p99 ${loop.percentile(99) / 1e6} ms`)
})

test('abort in the middle of an export removes the file, destroys the streams and does not hang', async () => {
    const target = temporaryFile('abort.xlsx')
    const rejections: unknown[] = []
    const onRejection = (reason: unknown) => { rejections.push(reason) }
    process.on('unhandledRejection', onRejection)
    const streams = mock.method(BackgroundZipDeflate.prototype as any, 'createStream')
    try {
        const writer = createXlsxWriter(target, { backgroundCompression: true })
        const rows = []
        for (let index = 0; index < 20000; index++) rows.push(sampleRow(index))
        const pending = writer.writeRows(rows).catch(error => error as Error)
        await new Promise(resolve => setImmediate(resolve))
        await withinSeconds(10, writer.abort(new Error('stop now')))
        const outcome = await withinSeconds(10, pending)
        assert.ok(outcome === undefined || outcome instanceof Error)
        await new Promise(resolve => setTimeout(resolve, 50))
        assert.equal(fs.existsSync(target), false)
        assert.ok(streams.mock.callCount() >= 1)
        for (const call of streams.mock.calls) assert.equal((call.result as zlibTypes.DeflateRaw).destroyed, true)
    } finally {
        mock.restoreAll()
        process.off('unhandledRejection', onRejection)
    }
    assert.deepEqual(rejections, [])
})

test('an error of zlib reaches the zip callback one time and stops the entry', async () => {
    mock.method(BackgroundZipDeflate.prototype as any, 'createStream', () => {
        const stream = new Transform({ transform() { return undefined } })
        stream.write = ((_chunk: unknown, callback?: () => void) => {
            setImmediate(() => stream.emit('error', new Error('injected zlib failure')))
            setImmediate(() => stream.emit('error', new Error('injected zlib failure')))
            void callback
            return true
        }) as typeof stream.write
        return stream
    })
    try {
        const errors: Error[] = []
        const zip = new ZipWriter(error => { if (error) errors.push(error) })
        const entry = new BackgroundZipDeflate('part.xml')
        zip.add(entry)
        entry.push(utf8Bytes('<a>text</a>'.repeat(100)), false)
        await assert.rejects(entry.idle(), /injected zlib failure/)
        await new Promise(resolve => setTimeout(resolve, 20))
        assert.equal(errors.length, 1)
        assert.match(errors[0].message, /injected zlib failure/)
        await assert.rejects(entry.finished(), /injected zlib failure/)
    } finally {
        mock.restoreAll()
    }
})

test('an error of zlib rejects the writer and removes the file', async () => {
    const target = temporaryFile('zlib-error.xlsx')
    const original = (BackgroundZipDeflate.prototype as any).createStream
    mock.method(BackgroundZipDeflate.prototype as any, 'createStream', function (this: BackgroundZipDeflate) {
        const stream = original.call(this) as zlibTypes.DeflateRaw
        const write = stream.write.bind(stream)
        let first = true
        stream.write = ((chunk: unknown, ...rest: unknown[]) => {
            if (first) {
                first = false
                setImmediate(() => stream.destroy(new Error('injected zlib failure')))
            }
            return (write as (...args: unknown[]) => boolean)(chunk, ...rest)
        }) as typeof stream.write
        return stream
    })
    const rejections: unknown[] = []
    const onRejection = (reason: unknown) => { rejections.push(reason) }
    process.on('unhandledRejection', onRejection)
    try {
        await assert.rejects(withinSeconds(20, writeSample(target, 50000)), /injected zlib failure/)
        await new Promise(resolve => setTimeout(resolve, 50))
        assert.equal(fs.existsSync(target), false)
    } finally {
        mock.restoreAll()
        process.off('unhandledRejection', onRejection)
    }
    assert.deepEqual(rejections, [])
})

test('the size limit of an entry stops the stream path before the data is queued', async () => {
    const zip = new ZipWriter(() => {})
    const entry = new BackgroundZipDeflate('limit.xml', 6, 100)
    zip.add(entry)
    entry.push(new Uint8Array(60), false)
    assert.equal(entry.queuedBytes, 60)
    assert.throws(() => entry.push(new Uint8Array(60), false), /is more than 100 bytes/)
    assert.equal(entry.queuedBytes, 60)
    assert.equal(entry.size, 60)
    entry.terminate()
    assert.equal(entry.queuedBytes, 0)
})

test('the size limit of an entry stops the writer before more data is queued', async () => {
    const watch = watchQueue()
    const writer = new WorkbookStreamWriter(new BufferSink(), { backgroundDeflate: true, maxEntryBytes: 100000, widthSampleRows: 1 })
    let error: Error | undefined
    try {
        for (let index = 0; index < 100000 && !error; index++) {
            writer.writeRow([{ value: 'x'.repeat(2000) }])
            if (index % 10 === 0) await writer.flushed()
        }
    } catch (caught) {
        error = caught as Error
    } finally {
        watch.stop()
    }
    assert.match(String(error?.message), /is more than 100000 bytes/)
    assert.equal(watch.entries.length, 1)
    assert.ok(watch.entries[0].size <= 100000)
    assert.ok(watch.entries[0].queuedBytes <= watch.entries[0].size)
    await withinSeconds(10, writer.abort())
})

test('a slow output with back pressure stays bounded and finishes', async () => {
    let largest = 0
    let written = 0
    const slow = new Writable({
        highWaterMark: 4096,
        write(chunk, _encoding, callback) {
            written += chunk.length
            largest = Math.max(largest, slow.writableLength)
            setTimeout(callback, 1)
        }
    })
    const watch = watchQueue()
    const before = process.memoryUsage().heapUsed
    try {
        await withinSeconds(120, writeSample(slow, 60000, 500))
    } finally {
        watch.stop()
    }
    assert.ok(written > 500000)
    assert.ok(largest < 8 * MEGABYTE, `the output queue reached ${largest} bytes`)
    assert.ok(watch.largestQueue <= 512 * 1024, `the queue reached ${watch.largestQueue} bytes`)
    assert.ok(bufferGrowth(watch) < 16 * MEGABYTE, `external buffers grew by ${bufferGrowth(watch)} bytes`)
    assert.ok(process.memoryUsage().heapUsed - before < 64 * MEGABYTE)
})

test('wide cells keep the queue of uncompressed XML bounded', async () => {
    const target = temporaryFile('wide.xlsx')
    const widths: number[] = []
    for (let column = 0; column < 64; column++) widths.push(20)
    const text = 'x'.repeat(32767)
    const watch = watchQueue()
    try {
        const writer = createXlsxWriter(target, { columnWidths: widths, backgroundCompression: true })
        const rows = []
        for (let row = 0; row < 128; row++) {
            const cells = []
            for (let column = 0; column < 64; column++) cells.push({ value: text })
            rows.push({ cells })
        }
        await withinSeconds(120, writer.writeRows(rows))
        await withinSeconds(120, writer.end())
    } finally {
        watch.stop()
    }
    const oneRow = 64 * 32767 + 64 * 40
    assert.ok(watch.largestQueue <= 128 * 1024 + oneRow + 64 * 1024, `the queue reached ${watch.largestQueue} bytes`)
    assert.ok(bufferGrowth(watch) < 32 * MEGABYTE, `external buffers grew by ${bufferGrowth(watch)} bytes`)
})

test('skipRows inside an open rowspan keeps the queue bounded', async () => {
    const target = temporaryFile('skip-rowspan.xlsx')
    const skipped = 20000
    const watch = watchQueue()
    try {
        const widths: number[] = []
        for (let column = 0; column < 100; column++) widths.push(10)
        const writer = createXlsxWriter(target, { columnWidths: widths, backgroundCompression: true })
        await withinSeconds(120, writer.writeRows([
            { cells: [{ value: 'a', rowspan: skipped + 1, colspan: 100, style: { backgroundColor: '#ff0000' } }] },
            { skipRows: skipped, cells: [] }
        ]))
        await withinSeconds(120, writer.end())
    } finally {
        watch.stop()
    }
    assert.ok(watch.largestQueue <= 128 * 1024 + 64 * 1024, `the queue reached ${watch.largestQueue} bytes`)
    assert.ok(bufferGrowth(watch) < 16 * MEGABYTE, `external buffers grew by ${bufferGrowth(watch)} bytes`)
    const rows = await readRows(target).toArray({ maxRows: skipped + 2 })
    assert.equal(rows.length, skipped + 1)
})

test('many merged cells keep the queue bounded in completeSheet', async () => {
    const watch = watchQueue()
    const writer = new WorkbookStreamWriter(new BufferSink(), { backgroundDeflate: true, widthSampleRows: 1 })
    try {
        for (let row = 1; row <= 200; row++) {
            const cells = []
            for (let column = 0; column < 1000; column++) cells.push({ value: 1 })
            writer.writeRow(cells)
            for (let column = 0; column < 1000; column += 2) writer.addMerge(row, column, row, column + 1)
            if (writer.queueFull) await writer.flushed()
        }
        await withinSeconds(60, writer.finish())
    } finally {
        watch.stop()
    }
    assert.ok(watch.largestQueue <= 256 * 1024, `the queue reached ${watch.largestQueue} bytes`)
})

test('abort during end() with a sheet still compressing rejects with the cause of the caller', async () => {
    const target = temporaryFile('abort-cause.xlsx')
    const writer = createXlsxWriter(target, { backgroundCompression: true })
    const rows = []
    for (let index = 0; index < 100000; index++) rows.push(sampleRow(index))
    await writer.writeRows(rows)
    const ending = writer.end().catch(error => error as Error)
    await new Promise(resolve => setImmediate(resolve))
    const cause = new Error('stop in end')
    await withinSeconds(10, writer.abort(cause))
    assert.equal(await withinSeconds(10, ending), cause)
    assert.equal(fs.existsSync(target), false)
})

test('a media entry of zero bytes ends and does not hang', async () => {
    const target = temporaryFile('empty-media.xlsx')
    const writer = new WorkbookStreamWriter(openFileOutput(target, { syncWrites: true }), { backgroundDeflate: true })
    writer.writeRow([{ value: 1 }])
    ;(writer as any).images = {
        count: 1,
        typeOf: () => 'png',
        lengthOf: () => 0,
        readBlock: () => 0,
        dispose: () => undefined,
        cancel: () => undefined
    }
    await withinSeconds(10, writer.completeSheet())
    const types = await withinSeconds(10, (writer as any).writeMedia())
    assert.deepEqual(types, ['png'])
    ;(writer as any).images = undefined
    await withinSeconds(10, writer.abort())
})

test('a large styles part goes through the stream path', async () => {
    const target = temporaryFile('large-styles.xlsx')
    const streams = mock.method(BackgroundZipDeflate.prototype as any, 'createStream')
    const syncSizes = syncInputSizes()
    try {
        const writer = new WorkbookStreamWriter(openFileOutput(target, { syncWrites: true }), { backgroundDeflate: true })
        const styles = (writer as any).styles
        const original = styles.toXml.bind(styles)
        styles.toXml = () => original().replace('</styleSheet>', `<!--${'y'.repeat(600 * 1024)}--></styleSheet>`)
        writer.writeRow([{ value: 'a' }])
        await withinSeconds(20, writer.finish())
    } finally {
        mock.restoreAll()
    }
    assert.equal(streams.mock.callCount(), 2)
    assert.ok(Math.max(...syncSizes) < 256 * 1024)
    let count = 0
    for await (const row of readRows(target)) {
        assert.deepEqual(row.values, ['a'])
        count++
    }
    assert.equal(count, 1)
})

test('flushed resolves when the output drained before flushed was called', async () => {
    const output = new Writable({ highWaterMark: 1, write(_chunk, _encoding, callback) { setImmediate(callback) } })
    const sink = new WritableSink(output)
    sink.write(new Uint8Array(100))
    await new Promise(resolve => output.once('drain', resolve))
    await withinSeconds(2, sink.flushed())
})

test('flushed resolves after an early drain when the stream does not report writableNeedDrain', async () => {
    const output = new Writable({ highWaterMark: 1, write(_chunk, _encoding, callback) { setImmediate(callback) } })
    Object.defineProperty(output, 'writableNeedDrain', { value: undefined })
    const sink = new WritableSink(output)
    sink.write(new Uint8Array(100))
    await new Promise(resolve => output.once('drain', resolve))
    await withinSeconds(2, sink.flushed())
})

test('flushed waits for a drain that comes later', async () => {
    let release: (() => void) | undefined
    const output = new Writable({ highWaterMark: 1, write(_chunk, _encoding, callback) { release = callback } })
    const sink = new WritableSink(output)
    sink.write(new Uint8Array(100))
    let done = false
    const waiting = sink.flushed().then(() => { done = true })
    await new Promise(resolve => setImmediate(resolve))
    assert.equal(done, false)
    release?.()
    await withinSeconds(2, waiting)
})

test('images of one block or less do not open a zlib stream for each image', async () => {
    const target = temporaryFile('images.xlsx')
    const streams = mock.method(BackgroundZipDeflate.prototype as any, 'createStream')
    const picture = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64')
    try {
        const writer = createXlsxWriter(target, { maxImages: 5000, backgroundCompression: true })
        await writer.writeHeader('<tr><th>Id</th><th>Picture</th></tr>')
        for (let start = 0; start < 2000; start += 500) {
            const rows = []
            for (let index = start; index < start + 500; index++) rows.push({ cells: [{ value: index }, { value: '', image: { source: Buffer.concat([picture, Buffer.from([index & 255, index >> 8])]) } }] })
            await writer.writeRows(rows)
        }
        const result = await writer.end()
        assert.equal(result.images, 2000)
    } finally {
        mock.restoreAll()
    }
    assert.ok(streams.mock.callCount() <= 3, `${streams.mock.callCount()} zlib streams for 2000 images`)
})
