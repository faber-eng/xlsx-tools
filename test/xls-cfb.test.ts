import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { CompoundFile, CfbStream } from '../src/cfb-reader'
import { BufferRandomAccess, FileRandomAccess, RandomAccess } from '../src/random-access'
import { XlsxReadError } from '../src/xlsx-read-error'
import { StreamRegistry } from '../src/zip-reader'
import { buildCfb } from './support/build-xls'

function pattern(length: number): Buffer {
    const data = Buffer.alloc(length)
    for (let index = 0; index < length; index++) data[index] = (index * 31 + (index >> 8)) & 0xff
    return data
}

function registry(): StreamRegistry {
    return { streams: new Set(), closed: false }
}

async function read(file: CompoundFile, stream: CfbStream, offset = 0): Promise<Buffer> {
    const pieces: Buffer[] = []
    for await (const chunk of file.chunks(stream, offset, registry(), undefined)) pieces.push(Buffer.from(chunk))
    return Buffer.concat(pieces)
}

async function open(image: Buffer): Promise<CompoundFile> {
    return CompoundFile.open(new BufferRandomAccess(image))
}

test('a version 3 compound file with 512-byte sectors gives its Workbook stream', async () => {
    const data = pattern(20000)
    const file = await open(buildCfb([{ name: 'Workbook', data }], { version: 3 }))
    assert.equal(file.workbook.size, 20000)
    assert.equal(file.workbook.mini, false)
    assert.deepEqual(await read(file, file.workbook), data)
})

test('a version 4 compound file with 4096-byte sectors gives its Workbook stream', async () => {
    const data = pattern(300000)
    const file = await open(buildCfb([{ name: 'Workbook', data }], { version: 4 }))
    assert.deepEqual(await read(file, file.workbook), data)
})

test('a stream below 4096 bytes is read from the mini stream', async () => {
    const data = pattern(700)
    const image = buildCfb([{ name: 'Other', data: pattern(130) }, { name: 'Workbook', data }], { minimumStreamSize: 0 })
    const file = await open(image)
    assert.equal(file.workbook.mini, true)
    assert.deepEqual(await read(file, file.workbook), data)
    assert.deepEqual(await read(file, file.workbook, 300), data.subarray(300))
})

test('a fragmented chain gives the same bytes as a contiguous chain', async () => {
    const data = pattern(50000)
    const contiguous = await open(buildCfb([{ name: 'Workbook', data }]))
    const fragmented = await open(buildCfb([{ name: 'Workbook', data }], { reverseSectors: true }))
    assert.deepEqual(await read(fragmented, fragmented.workbook), await read(contiguous, contiguous.workbook))
    assert.deepEqual(await read(fragmented, fragmented.workbook, 12345), data.subarray(12345))
})

test('a FAT of more than 109 sectors is found through the DIFAT chain', async () => {
    const data = pattern(7300000)
    const image = buildCfb([{ name: 'Workbook', data }])
    assert.ok(image.readUInt32LE(44) > 109)
    assert.ok(image.readUInt32LE(72) > 0)
    const file = await open(image)
    const result = await read(file, file.workbook)
    assert.equal(result.length, data.length)
    assert.ok(result.equals(data))
})

test('a short last sector is accepted', async () => {
    const data = pattern(5000)
    const full = buildCfb([{ name: 'Workbook', data }])
    const cut = buildCfb([{ name: 'Workbook', data }], { truncateLastSector: true })
    assert.ok(cut.length < full.length)
    const file = await open(cut)
    assert.deepEqual(await read(file, file.workbook), data)
})

test('a Workbook stream in a sub-storage is not used', async () => {
    const image = buildCfb([{ name: 'Workbook', data: pattern(5000), storage: 'Embedded' }])
    await assert.rejects(open(image), (error: XlsxReadError) => error.code === 'MISSING_PART')
})

test('Workbook is used when the file also has a Book stream', async () => {
    const book = pattern(5000)
    const workbook = pattern(6000).reverse()
    const file = await open(buildCfb([{ name: 'Book', data: book }, { name: 'Workbook', data: workbook }]))
    assert.deepEqual(await read(file, file.workbook), workbook)
})

class CountingAccess implements RandomAccess {
    bytesRead = 0
    constructor(private readonly inner: RandomAccess) {}
    get size(): number { return this.inner.size }
    async readInto(target: Buffer, length: number, position: number): Promise<void> {
        this.bytesRead += length
        return this.inner.readInto(target, length, position)
    }
    view(_position: number, _length: number): Buffer | undefined { return undefined }
    close(): Promise<void> { return this.inner.close() }
}

test('a chunk read starts at a stream offset without reading the sectors before it', async () => {
    const data = pattern(1000000)
    const access = new CountingAccess(new BufferRandomAccess(buildCfb([{ name: 'Workbook', data }])))
    const file = await CompoundFile.open(access)
    const opened = access.bytesRead
    const pieces: Buffer[] = []
    for await (const chunk of file.chunks(file.workbook, 900000, registry(), undefined)) pieces.push(Buffer.from(chunk))
    assert.deepEqual(Buffer.concat(pieces), data.subarray(900000))
    assert.ok(access.bytesRead - opened < 130000, `read ${access.bytesRead - opened} bytes`)
})

test('a file source keeps one file handle open and closes it', async () => {
    const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'xlsx-tools-cfb-'))
    const target = path.join(directory, 'one.xls')
    const data = pattern(400000)
    fs.writeFileSync(target, buildCfb([{ name: 'Workbook', data }]))
    const original = fs.promises.open
    let opens = 0
    let closes = 0
    ;(fs.promises as { open: unknown }).open = async (...args: Parameters<typeof original>) => {
        opens++
        const handle = await original(...args)
        const close = handle.close.bind(handle)
        handle.close = async () => {
            closes++
            return close()
        }
        return handle
    }
    try {
        const access = await FileRandomAccess.open(target, fs.statSync(target).size)
        const file = await CompoundFile.open(access)
        assert.deepEqual(await read(file, file.workbook), data)
        assert.deepEqual(await read(file, file.workbook, 100000), data.subarray(100000))
        assert.equal(opens, 1)
        assert.equal(closes, 0)
        await access.close()
        await access.close()
        assert.equal(closes, 1)
        await assert.rejects(read(file, file.workbook), (error: XlsxReadError) => error.code === 'CLOSED')
    } finally {
        ;(fs.promises as { open: unknown }).open = original
        fs.rmSync(directory, { recursive: true, force: true })
    }
})
