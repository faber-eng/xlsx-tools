import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as zlib from 'zlib'
import { strFromU8, unzipSync } from 'fflate'
import { crc32 } from '../src/crc32'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../src/zip-reader'
import { copyRawEntry, RawZipEntry, ZipWriter } from '../src/zip-writer'
import { XlsxReadError } from '../src/xlsx-read-error'

interface RawSpec {
    name: string
    data?: Buffer
    method?: number
    flags?: number
    crc?: number
    size?: number
    compressedSize?: number
    headerOffset?: number
    zip64Offset?: boolean
}

function buildZip(specs: RawSpec[]): Buffer {
    const parts: Buffer[] = []
    const central: Buffer[] = []
    let offset = 0
    for (const spec of specs) {
        const data = spec.data ?? Buffer.from('hello')
        const name = Buffer.from(spec.name)
        const method = spec.method ?? 0
        const local = Buffer.alloc(30)
        local.writeUInt32LE(0x04034b50, 0)
        local.writeUInt16LE(20, 4)
        local.writeUInt16LE(spec.flags ?? 0, 6)
        local.writeUInt16LE(method, 8)
        local.writeUInt32LE(spec.crc ?? crc32(data), 14)
        local.writeUInt32LE(spec.compressedSize ?? data.length, 18)
        local.writeUInt32LE(spec.size ?? data.length, 22)
        local.writeUInt16LE(name.length, 26)
        const start = offset
        parts.push(local, name, data)
        offset += 30 + name.length + data.length
        const record = Buffer.alloc(46)
        record.writeUInt32LE(0x02014b50, 0)
        record.writeUInt16LE(20, 4)
        record.writeUInt16LE(20, 6)
        record.writeUInt16LE(spec.flags ?? 0, 8)
        record.writeUInt16LE(method, 10)
        record.writeUInt32LE(spec.crc ?? crc32(data), 16)
        record.writeUInt32LE(spec.compressedSize ?? data.length, 20)
        record.writeUInt32LE(spec.size ?? data.length, 24)
        record.writeUInt16LE(name.length, 28)
        record.writeUInt32LE(spec.zip64Offset ? 0xffffffff : spec.headerOffset ?? start, 42)
        central.push(record, name)
    }
    const directory = Buffer.concat(central)
    const end = Buffer.alloc(22)
    end.writeUInt32LE(0x06054b50, 0)
    end.writeUInt16LE(specs.length, 8)
    end.writeUInt16LE(specs.length, 10)
    end.writeUInt32LE(directory.length, 12)
    end.writeUInt32LE(offset, 16)
    return Buffer.concat([...parts, directory, end])
}

async function open(bytes: Buffer): Promise<ZipArchive> {
    return ZipArchive.open(new BufferByteSource(bytes))
}

function registry(): StreamRegistry {
    return { streams: new Set(), closed: false }
}

async function refuses(bytes: Buffer, code: string, pattern: RegExp): Promise<void> {
    const archive = await open(bytes)
    await assert.rejects(archive.validateForRawCopy(), (error: unknown) => {
        assert.ok(error instanceof XlsxReadError)
        assert.equal(error.code, code)
        assert.match(error.message, pattern)
        return true
    })
}

test('a good zip passes the raw copy check', async () => {
    const archive = await open(buildZip([{ name: 'a.txt' }, { name: 'b.txt', data: Buffer.from('second') }]))
    await archive.validateForRawCopy()
})

test('validateForRawCopy refuses names that repeat without regard to case', async () => {
    await refuses(buildZip([{ name: 'xl/a.xml' }, { name: 'XL/A.xml' }]), 'BAD_ZIP', /more than one entry/)
})

test('the normal reader still accepts a repeated name', async () => {
    const archive = await open(buildZip([{ name: 'a' }, { name: 'A', data: Buffer.from('other') }]))
    assert.equal(archive.find('a')?.compressedSize, 5)
})

test('validateForRawCopy refuses entries that share bytes', async () => {
    await refuses(buildZip([{ name: 'a' }, { name: 'b', headerOffset: 0 }]), 'BAD_ZIP', /share bytes/)
})

test('validateForRawCopy refuses a total of compressed bytes that is larger than the file', async () => {
    const specs: RawSpec[] = []
    for (let index = 0; index < 4; index++) specs.push({ name: `p${index}`, data: Buffer.alloc(8), headerOffset: 0, compressedSize: 100000 })
    const archive = await open(buildZip(specs))
    await assert.rejects(archive.validateForRawCopy(), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_ZIP')
})

test('validateForRawCopy refuses a method other than 0 and 8', async () => {
    await refuses(buildZip([{ name: 'a', method: 12 }]), 'UNSUPPORTED', /method 12/)
})

test('validateForRawCopy refuses an encrypted entry', async () => {
    await refuses(buildZip([{ name: 'a', flags: 1 }]), 'ENCRYPTED', /encrypted/)
})

test('validateForRawCopy refuses Zip64 values', async () => {
    await refuses(buildZip([{ name: 'a', zip64Offset: true }]), 'UNSUPPORTED', /Zip64/)
})

test('validateForRawCopy accepts entries next to each other', async () => {
    const specs: RawSpec[] = []
    for (let index = 0; index < 50; index++) specs.push({ name: `p${index}`, data: Buffer.alloc(index) })
    await (await open(buildZip(specs))).validateForRawCopy()
})

test('rawChunks yields the compressed bytes in blocks of 64 KiB at most', async () => {
    const plain = Buffer.alloc(900000)
    for (let index = 0; index < plain.length; index++) plain[index] = (index * 2654435761) >>> 24
    const compressed = zlib.deflateRawSync(plain, { level: 0 })
    const archive = await open(buildZip([{ name: 'big', data: compressed, method: 8, crc: crc32(plain), size: plain.length }]))
    const entry = archive.find('big')!
    const blocks: Buffer[] = []
    for await (const block of archive.rawChunks(entry, registry())) {
        assert.ok(block.length <= 65536)
        blocks.push(block)
    }
    assert.ok(blocks.length > 10)
    assert.ok(Buffer.concat(blocks).equals(compressed))
})

test('rawChunks stops when the registry is closed', async () => {
    const archive = await open(buildZip([{ name: 'a' }]))
    const closed: StreamRegistry = { streams: new Set(), closed: true }
    await assert.rejects(async () => {
        for await (const block of archive.rawChunks(archive.find('a')!, closed)) assert.ok(block)
    }, (error: unknown) => error instanceof XlsxReadError && error.code === 'CLOSED')
})

test('copyRawEntry copies stored and deflated entries with the same CRC and sizes', async () => {
    const text = Buffer.from('<root>' + 'x'.repeat(100000) + '</root>')
    const deflated = zlib.deflateRawSync(text)
    const source = buildZip([
        { name: 'stored.txt', data: Buffer.from('plain') },
        { name: 'deflated.xml', data: deflated, method: 8, crc: crc32(text), size: text.length },
        { name: 'empty.txt', data: Buffer.alloc(0) }
    ])
    const archive = await open(source)
    const parts: Uint8Array[] = []
    const zip = new ZipWriter((error, chunk) => {
        if (error) throw error
        parts.push(chunk)
    })
    let flushes = 0
    const names = ['stored.txt', 'deflated.xml', 'empty.txt']
    for (const name of names) {
        const entry = archive.find(name)!
        await copyRawEntry(zip, new RawZipEntry(name, entry.method, entry.crc, entry.size, entry.compressedSize), archive.rawChunks(entry, registry()), async () => { flushes++ })
    }
    zip.end()
    const output = Buffer.concat(parts)
    assert.ok(flushes >= 3)
    const files = unzipSync(new Uint8Array(output))
    assert.equal(strFromU8(files['stored.txt']), 'plain')
    assert.equal(Buffer.from(files['deflated.xml']).equals(text), true)
    assert.equal(files['empty.txt'].length, 0)
    const copy = await open(output)
    for (const name of names) {
        const original = archive.find(name)!
        const copied = copy.find(name)!
        assert.equal(copied.crc, original.crc)
        assert.equal(copied.size, original.size)
        assert.equal(copied.compressedSize, original.compressedSize)
        assert.equal(copied.method, original.method)
    }
})

test('RawZipEntry refuses a wrong compressed size and a bad method', () => {
    const zip = new ZipWriter(() => {})
    const entry = new RawZipEntry('a', 0, 0, 3, 3)
    zip.add(entry)
    assert.throws(() => entry.push(new Uint8Array(2), true), /must have 3/)
    assert.throws(() => new RawZipEntry('b', 12, 0, 0, 0), /method 0 or 8/)
})
