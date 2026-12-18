import { mock, test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { spawnSync } from 'child_process'
import { monitorEventLoopDelay } from 'perf_hooks'
import { Transform, Writable } from 'stream'
import { createStreamProcessor, createXlsxWriter, readRows } from '../index'
import { BackgroundZipDeflate } from '../src/native-deflate'
import { BufferSink, SyncFileSink, WritableSink } from '../src/byte-sink'
import { WorkbookStreamWriter } from '../src/workbook-writer'
import { utf8Bytes, ZipWriter } from '../src/zip-writer'
import { isBun } from './support/runtime'

import * as zlibTypes from 'zlib'

// Bun does not apply a replaced function of node:zlib to the library, so the tests that replace zlib functions skip on Bun.
const zlib: typeof zlibTypes = require('zlib')

function temporaryFile(name: string): string {
    return path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-background-')), name)
}

function sampleRow(index: number) {
    return { cells: [{ value: index }, { value: `Customer ${index}` }, { value: `customer${index}@example.com` }, { value: (index * 13.37) % 10000 }, { value: index % 2 === 0 ? 'paid' : 'open' }] }
}

async function writeSample(output: string | Writable, rows: number, batch = 1000): Promise<void> {
    const writer = createXlsxWriter(output)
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

test('createXlsxWriter compresses the sheet in a zlib stream and not with deflateRawSync', { skip: isBun }, async () => {
    const target = temporaryFile('stream.xlsx')
    const syncSizes: number[] = []
    const streams = mock.method(zlib, 'createDeflateRaw')
    const original = zlib.deflateRawSync
    mock.method(zlib, 'deflateRawSync', (input: zlibTypes.InputType, options?: zlibTypes.ZlibOptions) => {
        syncSizes.push((input as Uint8Array).length)
        return original(input, options)
    })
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

test('createStreamProcessor keeps the sync deflate', async () => {
    const target = temporaryFile('sync.xlsx')
    const streams = mock.method(zlib, 'createDeflateRaw')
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
    const writer = new WorkbookStreamWriter(new SyncFileSink(syncFile), {})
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

test('the event loop keeps running while a large sheet is written', { skip: isBun }, async () => {
    const target = temporaryFile('loop.xlsx')
    const original = zlib.deflateRawSync
    let largestSyncInput = 0
    mock.method(zlib, 'deflateRawSync', (input: zlibTypes.InputType, options?: zlibTypes.ZlibOptions) => {
        largestSyncInput = Math.max(largestSyncInput, (input as Uint8Array).length)
        return original(input, options)
    })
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
    assert.ok(largestSyncInput < 16 * 1024)
    assert.ok(loop.percentile(99) / 1e6 < 250, `p99 ${loop.percentile(99) / 1e6} ms`)
})

test('abort in the middle of an export removes the file, destroys the streams and does not hang', { skip: isBun }, async () => {
    const target = temporaryFile('abort.xlsx')
    const rejections: unknown[] = []
    const onRejection = (reason: unknown) => { rejections.push(reason) }
    process.on('unhandledRejection', onRejection)
    const streams = mock.method(zlib, 'createDeflateRaw')
    try {
        const writer = createXlsxWriter(target)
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

test('an error of zlib reaches the zip callback one time and stops the entry', { skip: isBun }, async () => {
    mock.method(zlib, 'createDeflateRaw', () => {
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

test('an error of zlib rejects the writer and removes the file', { skip: isBun }, async () => {
    const target = temporaryFile('zlib-error.xlsx')
    const original = zlib.createDeflateRaw
    mock.method(zlib, 'createDeflateRaw', (options?: zlibTypes.ZlibOptions) => {
        const stream = original(options)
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
    const writer = new WorkbookStreamWriter(new BufferSink(), { backgroundDeflate: true, maxEntryBytes: 50000, widthSampleRows: 1 })
    let error: Error | undefined
    try {
        for (let index = 0; index < 100000 && !error; index++) {
            writer.writeRow([{ value: 'x'.repeat(2000) }])
            if (index % 10 === 0) await writer.flushed()
        }
    } catch (caught) {
        error = caught as Error
    }
    assert.match(String(error?.message), /is more than 50000 bytes/)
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
    const before = process.memoryUsage().heapUsed
    await withinSeconds(120, writeSample(slow, 60000, 500))
    assert.ok(written > 500000)
    assert.ok(largest < 8 * 1024 * 1024, `the output queue reached ${largest} bytes`)
    assert.ok(process.memoryUsage().heapUsed - before < 64 * 1024 * 1024)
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
