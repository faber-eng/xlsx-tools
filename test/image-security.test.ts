import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { spawn } from 'child_process'
import { Writable } from 'stream'
import { strFromU8, unzipSync } from 'fflate'
import { ImageError, ImageSource, WorkbookLimitError, createXlsxWriter } from '../index'
import { openXlsxWriter } from '../src/xlsx-writer'
import { capAltText } from '../src/image-types'
import { buildPng } from './support/build-image'
import { CollectingWritable } from './support/convert-helpers'
import { collectGarbage, isBun } from './support/runtime'

type Options = NonNullable<Parameters<typeof createXlsxWriter>[1]>

const realFs = require('fs') as typeof fs

function tempFolder(): string {
    return fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-image-security-'))
}

function discard(): Writable {
    return new Writable({ write(_chunk, _encoding, callback) { callback() } })
}

function pause(milliseconds: number): Promise<void> {
    return new Promise(resolve => setTimeout(resolve, milliseconds))
}

function asSource(value: unknown): ImageSource {
    return value as ImageSource
}

async function* slowImage(image: Buffer, gate: Promise<void>, tail: Buffer): AsyncGenerator<Buffer> {
    yield image.subarray(0, 40)
    await gate
    yield tail
}

test('abort during an image read: no write goes to a reused descriptor, and the spool is removed', async () => {
    const folder = tempFolder()
    const victim = path.join(folder, 'victim.txt')
    fs.writeFileSync(victim, 'VICTIM FILE CONTENT\n')
    let release!: () => void
    const gate = new Promise<void>(resolve => { release = resolve })
    const writer = createXlsxWriter(path.join(folder, 'out.xlsx'), { tempDir: folder })
    const pending = writer.addImage(asSource(slowImage(buildPng(4, 4), gate, Buffer.alloc(8, 0x58))), { cell: 'A1' }).then(() => 'resolved', () => 'rejected')
    await pause(50)
    await writer.abort()
    const descriptor = fs.openSync(victim, 'r+')
    release()
    assert.equal(await pending, 'rejected')
    fs.closeSync(descriptor)
    assert.equal(fs.readFileSync(victim, 'latin1'), 'VICTIM FILE CONTENT\n')
    assert.deepEqual(fs.readdirSync(folder).sort(), ['victim.txt'])
})

test('abort during an image read: the next image of the batch makes no temporary folder', async () => {
    const folder = tempFolder()
    const spool = path.join(folder, 'spool')
    fs.mkdirSync(spool)
    let release!: () => void
    const gate = new Promise<void>(resolve => { release = resolve })
    const image = buildPng(4, 4)
    const writer = createXlsxWriter(path.join(folder, 'out.xlsx'), { tempDir: spool })
    const rows = [{ cells: [{ value: 'a', image: { source: asSource(slowImage(image, gate, image.subarray(40))) } }, { value: 'c', image: { source: asSource(buildPng(9, 9)) } }] }]
    for (let index = 0; index < 4; index++) rows.push({ cells: [{ value: 'b', image: { source: asSource(buildPng(5 + index, 5)) } }] })
    const pending = writer.writeRows(rows).then(() => 'resolved', () => 'rejected')
    await pause(50)
    await writer.abort()
    release()
    assert.equal(await pending, 'rejected')
    await pause(50)
    assert.deepEqual(fs.readdirSync(spool), [])
})

test('an image after abort throws and makes no file', async () => {
    const folder = tempFolder()
    const writer = createXlsxWriter(discard(), { tempDir: folder })
    await writer.abort()
    await assert.rejects(writer.addImage(buildPng(2, 2), { cell: 'A1' }))
    assert.deepEqual(fs.readdirSync(folder), [])
})

test('an output error during end closes the anchor file and removes the temporary folder', async () => {
    const folder = tempFolder()
    const opened = new Set<number>()
    const open = realFs.openSync
    const close = realFs.closeSync
    realFs.openSync = ((...args: Parameters<typeof fs.openSync>) => {
        const descriptor = open(...args)
        if (String(args[0]).startsWith(folder)) opened.add(descriptor)
        return descriptor
    }) as typeof fs.openSync
    realFs.closeSync = ((descriptor: number) => {
        opened.delete(descriptor)
        return close(descriptor)
    }) as typeof fs.closeSync
    try {
        let armed = false
        const output = new Writable({
            highWaterMark: 1024,
            write(_chunk, _encoding, callback) {
                if (armed) setImmediate(() => callback(new Error('disk full')))
                else setTimeout(callback, 1)
            }
        })
        const writer = createXlsxWriter(output, { tempDir: folder, widthSampleRows: 1 })
        const image = buildPng(4, 4)
        const rows = []
        for (let index = 0; index < 400; index++) rows.push({ cells: [{ value: `r${index}`, image: { source: asSource(image) } }] })
        await writer.writeRows(rows)
        armed = true
        await assert.rejects(writer.end(), /disk full/)
        await writer.abort().catch(() => {})
        await pause(100)
        assert.deepEqual([...opened], [])
        assert.deepEqual(fs.readdirSync(folder), [])
    } finally {
        realFs.openSync = open
        realFs.closeSync = close
    }
})

function htmlRows(count: number, src: string): string {
    let html = ''
    for (let index = 0; index < count; index++) html += `<tr><td><img src="${src}"></td></tr>`
    return html
}

test('resolveImage runs one time for each src, also when the writer skips the image', async () => {
    let calls = 0
    const writer = createXlsxWriter(discard(), { tempDir: tempFolder(), resolveImage: () => { calls++; return Buffer.from('not an image') } })
    await writer.writeChunk(htmlRows(100, 'a.png'))
    const result = await writer.end()
    assert.equal(calls, 1)
    assert.equal(result.images, 0)
    assert.equal(result.skippedImages, 100)
})

test('resolveImage runs one time for each src, also when the image is good', async () => {
    let calls = 0
    const image = buildPng(3, 3)
    const writer = createXlsxWriter(discard(), { tempDir: tempFolder(), resolveImage: () => { calls++; return image } })
    await writer.writeChunk(htmlRows(50, 'a.png'))
    const result = await writer.end()
    assert.equal(calls, 1)
    assert.equal(result.images, 50)
})

test('skipped images count toward maxImages', async () => {
    const writer = createXlsxWriter(discard(), { tempDir: tempFolder(), maxImages: 3, resolveImage: () => null })
    await assert.rejects(writer.writeChunk(htmlRows(10, 'a.png')), (error: unknown) => error instanceof ImageError && error.code === 'TOO_MANY_IMAGES')
})

function limitedOptions(maxZipBytes: number, maxEntryBytes?: number): Options {
    return { maxZipBytes, maxEntryBytes } as unknown as Options
}

async function writeTextRows(writer: ReturnType<typeof createXlsxWriter>, rows: number): Promise<void> {
    for (let start = 0; start < rows; start += 200) {
        const batch = []
        for (let index = 0; index < 200; index++) batch.push({ cells: [{ value: `row ${start + index} ${'x'.repeat(40)}` }] })
        await writer.writeRows(batch)
    }
    await writer.end()
}

test('the output never passes the zip limit: the writer fails with a LIMIT error', async () => {
    const fullSink = new CollectingWritable()
    const sameSink = new CollectingWritable()
    const realNow = Date.now
    Date.now = () => 1700000000000
    try {
        await writeTextRows(createXlsxWriter(fullSink), 4000)
        await writeTextRows(openXlsxWriter(sameSink, limitedOptions(fullSink.bytes.length)), 4000)
    } finally {
        Date.now = realNow
    }
    const full = fullSink.bytes
    assert.deepEqual(sameSink.bytes, full)
    const smaller = new CollectingWritable()
    const writer = openXlsxWriter(smaller, limitedOptions(full.length - 1))
    await assert.rejects(writeTextRows(writer, 4000), (error: unknown) => error instanceof WorkbookLimitError && error.code === 'LIMIT' && /Zip64/.test(error.message))
    assert.ok(smaller.bytes.length < full.length)
})

test('one zip entry is not bigger than the zip limit', async () => {
    const writer = openXlsxWriter(discard(), limitedOptions(1000000, 2000))
    await assert.rejects(async () => {
        await writer.writeRows([{ cells: [{ value: 'x'.repeat(30000) }] }])
        await writer.end()
    }, WorkbookLimitError)
})

test('the writer refuses sheet 4,097, because the reader refuses such a file', async () => {
    const writer = createXlsxWriter(discard())
    let failure: unknown
    try {
        for (let sheet = 0; sheet < 4097; sheet++) {
            if (sheet > 0) await writer.addSheet(`S${sheet}`)
            await writer.writeRows([{ cells: [{ value: sheet }] }])
        }
    } catch (error) {
        failure = error
    }
    assert.ok(failure instanceof WorkbookLimitError)
    assert.match((failure as Error).message, /4096 sheets/)
})

function drawingOf(bytes: Buffer): string {
    return strFromU8(unzipSync(bytes)['xl/drawings/drawing1.xml'])
}

test('an anchor never passes column XFD, also when the last column is narrower than one pixel', async () => {
    const widths = new Array<number>(16384).fill(8.43)
    widths[16383] = 0.01
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, { tempDir: tempFolder(), columnWidths: widths })
    const cells: { value: string | null, image?: { source: ImageSource } }[] = []
    for (let index = 0; index < 16383; index++) cells.push({ value: null })
    cells.push({ value: 'x', image: { source: asSource(buildPng(20, 20)) } })
    await writer.writeRows([{ cells }])
    await writer.addImage(buildPng(20, 20), { cell: 'XFD1048576', offsetX: 65535, offsetY: 65535 })
    await writer.end()
    const xml = drawingOf(sink.bytes)
    const columns = [...xml.matchAll(/<xdr:col>(\d+)<\/xdr:col>/g)].map(match => Number(match[1]))
    assert.ok(columns.length >= 3)
    for (const column of columns) assert.ok(column <= 16383)
    const rows = [...xml.matchAll(/<xdr:row>(\d+)<\/xdr:row>/g)].map(match => Number(match[1]))
    for (const row of rows) assert.ok(row <= 1048575)
    const offsets = [...xml.matchAll(/<xdr:colOff>(\d+)<\/xdr:colOff>/g)].map(match => Number(match[1]))
    for (const offset of offsets) assert.ok(offset <= 1790 * 9525)
})

test('an addImage offset stays inside the cell', async () => {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, { tempDir: tempFolder(), columnWidths: [10] })
    await writer.addImage(buildPng(20, 20), { cell: 'A1', offsetX: 5000, offsetY: 5000 })
    await writer.end()
    const xml = drawingOf(sink.bytes)
    const offsetX = Number(/<xdr:colOff>(\d+)<\/xdr:colOff>/.exec(xml)?.[1])
    const offsetY = Number(/<xdr:rowOff>(\d+)<\/xdr:rowOff>/.exec(xml)?.[1])
    assert.ok(offsetX < 76 * 9525)
    assert.ok(offsetY < 546 * 9525)
})

test('capAltText cuts at 255 characters and never leaves half a surrogate pair', () => {
    assert.equal(capAltText('a'.repeat(255)).length, 255)
    assert.equal(capAltText('a'.repeat(300)).length, 255)
    const cut = capAltText('a'.repeat(254) + '\u{1F600}' + 'b')
    assert.equal(cut.length, 254)
    const last = cut.charCodeAt(cut.length - 1)
    assert.ok(!(last >= 0xD800 && last <= 0xDBFF))
    assert.equal(capAltText('a'.repeat(253) + '\u{1F600}').length, 255)
})

test('HTML alt text is cut to 255 characters in the drawing', async () => {
    const sink = new CollectingWritable()
    const writer = createXlsxWriter(sink, { tempDir: tempFolder() })
    const uri = 'data:image/png;base64,' + buildPng(2, 2).toString('base64')
    await writer.writeChunk(`<tr><td><img src="${uri}" alt="${'a'.repeat(254)}\u{1F600}tail"></td></tr>`)
    await writer.end()
    const description = /descr="([^"]*)"/.exec(drawingOf(sink.bytes))?.[1] ?? ''
    assert.equal(description.length, 254)
})

test('a big HTML chunk does not keep its text alive through slices of the input', async () => {
    const collect = collectGarbage
    const uri = 'data:image/png;base64,' + buildPng(2, 2).toString('base64')
    const writer = createXlsxWriter(discard(), { tempDir: tempFolder() })
    collect()
    const before = process.memoryUsage().heapUsed
    for (let row = 0; row < 24; row++) {
        await writer.writeChunk(`<tr><td>T</td><td><img src="${uri}" alt="${'A'.repeat(2 * 1024 * 1024)}"></td></tr>`)
    }
    collect()
    const grown = process.memoryUsage().heapUsed - before
    await writer.end()
    assert.ok(grown < 24 * 1024 * 1024, `the heap grew by ${grown} bytes`)
})

function bigPngFile(folder: string, bytes: number): string {
    const file = path.join(folder, 'big.png')
    const header = buildPng(2, 2)
    const descriptor = fs.openSync(file, 'w')
    fs.writeSync(descriptor, header)
    fs.ftruncateSync(descriptor, bytes)
    fs.closeSync(descriptor)
    return file
}

test('a file path whose stat size is wrong is still bounded by maxImageBytes', async () => {
    const folder = tempFolder()
    const file = bigPngFile(folder, 96 * 1024 * 1024)
    const stat = realFs.statSync
    const readWhole = realFs.readFileSync
    const readSync = realFs.readSync
    let wholeReads = 0
    let bytesRead = 0
    ;(realFs as { statSync: unknown }).statSync = ((target: fs.PathLike, ...rest: unknown[]) => {
        const real = (stat as (...args: unknown[]) => fs.Stats)(target, ...rest)
        if (target !== file) return real
        return Object.create(real, { size: { value: 0 } })
    }) as typeof fs.statSync
    realFs.readFileSync = ((...args: Parameters<typeof fs.readFileSync>) => {
        if (args[0] === file) wholeReads++
        return (readWhole as (...a: unknown[]) => unknown)(...args)
    }) as typeof fs.readFileSync
    realFs.readSync = ((...args: unknown[]) => {
        const count = (readSync as (...a: unknown[]) => number)(...args)
        bytesRead += count
        return count
    }) as typeof fs.readSync
    try {
        const writer = createXlsxWriter(discard(), { tempDir: folder, maxImageBytes: 1024 * 1024, onImageError: 'error' })
        await writer.addSheet('S')
        await assert.rejects(writer.addImage(file, { cell: 'A1' }), (error: unknown) => error instanceof ImageError && error.code === 'IMAGE_TOO_LARGE')
        writer.abort()
    } finally {
        ;(realFs as { statSync: unknown }).statSync = stat
        realFs.readFileSync = readWhole
        realFs.readSync = readSync
    }
    assert.equal(wholeReads, 0)
    assert.ok(bytesRead < 2 * 1024 * 1024, `the reader read ${bytesRead} bytes`)
})

const PIPE_SERVER = `
const net = require('net')
const header = Buffer.from(process.argv[1], 'base64')
const filler = Buffer.alloc(64 * 1024)
let sent = 0
const server = net.createServer(socket => {
    socket.on('error', () => {})
    socket.on('close', () => console.log('sent ' + sent))
    sent += header.length
    socket.write(header)
    const pump = () => {
        while (sent < 256 * 1024 * 1024) {
            sent += filler.length
            if (!socket.write(filler)) return socket.once('drain', pump)
        }
        socket.end()
    }
    pump()
})
server.listen(process.argv[2], () => console.log('ready'))
`

test('a named pipe is read in blocks and stops at maxImageBytes', { skip: process.platform !== 'win32' }, async () => {
    const pipeName = `\\\\.\\pipe\\xlsx-tools-image-${process.pid}-${Date.now()}`
    const child = spawn(isBun ? 'node' : process.execPath, ['-e', PIPE_SERVER, buildPng(2, 2).toString('base64'), pipeName])
    let output = ''
    child.stdout.on('data', chunk => { output += chunk })
    while (!output.includes('ready')) await pause(10)
    try {
        const writer = createXlsxWriter(discard(), { tempDir: tempFolder(), maxImageBytes: 1024 * 1024, onImageError: 'error' })
        await writer.addSheet('S')
        await assert.rejects(writer.addImage(pipeName, { cell: 'A1' }), (error: unknown) => error instanceof ImageError && error.code === 'IMAGE_TOO_LARGE')
        writer.abort()
        const latest = Date.now() + 30000
        while (!/sent \d+\s/.test(output) && Date.now() < latest) await pause(10)
    } finally {
        child.kill()
    }
    const sent = [...output.matchAll(/sent (\d+)/g)].map(match => Number(match[1]))
    assert.ok(sent.length > 0 && Math.max(...sent) < 64 * 1024 * 1024, `the server sent ${sent.join(', ')} bytes`)
})
