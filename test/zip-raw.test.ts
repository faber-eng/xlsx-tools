import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as zlib from 'zlib'
import { strFromU8, unzipSync } from 'fflate'
import { crc32 } from '../src/crc32'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { BufferByteSource, FileByteSource, StreamRegistry, ZipArchive } from '../src/zip-reader'
import { copyRawEntry, RawZipEntry, ZipWriter } from '../src/zip-writer'
import { XlsxReadError } from '../src/xlsx-read-error'
import { openTemplate } from '../index'
import './support/late-code'
import { simpleTemplate } from './support/build-template'

interface RawSpec {
    name: string
    nameBytes?: Buffer
    data?: Buffer
    method?: number
    flags?: number
    crc?: number
    size?: number
    compressedSize?: number
    headerOffset?: number
    zip64Offset?: boolean
    localExtra?: number
    descriptor?: boolean
}

function localBytes(spec: RawSpec): Buffer {
    const data = spec.data ?? Buffer.from('hello')
    const name = spec.nameBytes ?? Buffer.from(spec.name)
    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0)
    local.writeUInt16LE(20, 4)
    local.writeUInt16LE(spec.flags ?? 0, 6)
    local.writeUInt16LE(spec.method ?? 0, 8)
    if (spec.descriptor !== true) {
        local.writeUInt32LE(spec.crc ?? crc32(data), 14)
        local.writeUInt32LE(spec.compressedSize ?? data.length, 18)
        local.writeUInt32LE(spec.size ?? data.length, 22)
    }
    local.writeUInt16LE(name.length, 26)
    local.writeUInt16LE(spec.localExtra ?? 0, 28)
    return Buffer.concat([local, name, Buffer.alloc(spec.localExtra ?? 0, 7), data])
}

function buildZip(specs: RawSpec[], reverseDirectory = false): Buffer {
    const parts: Buffer[] = []
    const central: Buffer[] = []
    let offset = 0
    for (const spec of specs) {
        const data = spec.data ?? Buffer.from('hello')
        const name = spec.nameBytes ?? Buffer.from(spec.name)
        const method = spec.method ?? 0
        const start = offset
        const bytes = localBytes(spec)
        parts.push(bytes)
        offset += bytes.length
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
    if (reverseDirectory) {
        const pairs: Buffer[][] = []
        for (let index = 0; index < central.length; index += 2) pairs.unshift([central[index], central[index + 1]])
        central.length = 0
        for (const pair of pairs) central.push(pair[0], pair[1])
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
    await archive.validateForRawCopy()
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
    await archive.validateForRawCopy()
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
    await archive.validateForRawCopy()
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

test('local name and extra lengths that differ from the central record give the right data start', async () => {
    const archive = await open(buildZip([{ name: 'a', data: Buffer.from('first'), localExtra: 11 }, { name: 'b', data: Buffer.from('second'), localExtra: 3 }]))
    await archive.validateForRawCopy()
    const chunks: Buffer[] = []
    for await (const block of archive.rawChunks(archive.find('b')!, registry())) chunks.push(block)
    assert.equal(Buffer.concat(chunks).toString(), 'second')
})

test('validateForRawCopy refuses an entry whose header starts inside the data of another entry', async () => {
    const inner = localBytes({ name: 'b', data: Buffer.from('hello') })
    const outer = Buffer.concat([Buffer.alloc(10), inner])
    const headerOffset = 30 + 1 + 10
    await refuses(buildZip([{ name: 'a', data: outer }, { name: 'b', headerOffset }]), 'BAD_ZIP', /share bytes/)
})

test('validateForRawCopy accepts a directory that lists the entries out of order', async () => {
    const specs: RawSpec[] = []
    for (let index = 0; index < 20; index++) specs.push({ name: `p${index}`, data: Buffer.from(`data ${index}`) })
    const archive = await open(buildZip(specs, true))
    await archive.validateForRawCopy()
    const chunks: Buffer[] = []
    for await (const block of archive.rawChunks(archive.find('p3')!, registry())) chunks.push(block)
    assert.equal(Buffer.concat(chunks).toString(), 'data 3')
})

test('an entry with the data descriptor flag and empty local sizes copies by the central sizes', async () => {
    const archive = await open(buildZip([{ name: 'a', flags: 8, descriptor: true, data: Buffer.from('described') }]))
    await archive.validateForRawCopy()
    const chunks: Buffer[] = []
    for await (const block of archive.rawChunks(archive.find('a')!, registry())) chunks.push(block)
    assert.equal(Buffer.concat(chunks).toString(), 'described')
})

test('validateForRawCopy refuses a header offset past the end of the file', async () => {
    await refuses(buildZip([{ name: 'a', headerOffset: 1000000 }]), 'BAD_ZIP', /after the end of the file/)
})

test('validateForRawCopy refuses data that ends past the end of the file', async () => {
    await refuses(buildZip([{ name: 'a', compressedSize: 90, size: 90 }]), 'BAD_ZIP', /larger than the file/)
})

test('validateForRawCopy refuses a stored entry with two different sizes', async () => {
    await refuses(buildZip([{ name: 'a', size: 9 }]), 'BAD_ZIP', /stored/)
})

test('validateForRawCopy refuses a local header with a bad signature', async () => {
    const bytes = buildZip([{ name: 'a' }])
    bytes[2] = 0
    await refuses(bytes, 'BAD_ZIP', /invalid header/)
})

test('copyRawEntry throws the error of the zip when it does not accept the entry', async () => {
    const archive = await open(buildZip([{ name: 'a' }, { name: 'b' }]))
    await archive.validateForRawCopy()
    const zip = new ZipWriter(() => {})
    zip.add(new RawZipEntry('open', 0, 0, 0, 0))
    const entry = archive.find('b')!
    await assert.rejects(
        copyRawEntry(zip, new RawZipEntry('b', entry.method, entry.crc, entry.size, entry.compressedSize), archive.rawChunks(entry, registry()), async () => {}),
        /while the entry "open" is open/
    )
})

test('RawZipEntry throws the named errors of the reader', () => {
    assert.throws(() => new RawZipEntry('b', 12, 0, 0, 0), (error: unknown) => error instanceof XlsxReadError && error.code === 'UNSUPPORTED')
    const entry = new RawZipEntry('a', 0, 0, 3, 3)
    new ZipWriter(() => {}).add(entry)
    assert.throws(() => entry.push(new Uint8Array(2), true), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_ZIP')
})

test('a template with 20,000 entries opens and validates from a file within 2 seconds', async () => {
    const specs: RawSpec[] = []
    for (let index = 0; index < 20000; index++) specs.push({ name: `xl/p${index}.xml`, data: Buffer.from(`part ${index}`) })
    const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'zip-raw-'))
    const file = path.join(directory, 'many.zip')
    fs.writeFileSync(file, buildZip(specs))
    try {
        const started = Date.now()
        const archive = await ZipArchive.open(await FileByteSource.open(file))
        await archive.validateForRawCopy()
        const elapsed = Date.now() - started
        assert.ok(elapsed < 2000, `took ${elapsed} ms`)
        const entry = archive.find('xl/p19999.xml')!
        assert.equal(entry.dataStart! > 0, true)
        const chunks: Buffer[] = []
        for await (const block of archive.rawChunks(entry, registry())) chunks.push(block)
        assert.equal(Buffer.concat(chunks).toString(), 'part 19999')
        assert.equal(archive.entryList().length, 20000)
    } finally {
        fs.rmSync(directory, { recursive: true, force: true })
    }
})

test('rawChunks throws when validateForRawCopy did not finish', async () => {
    const archive = await open(buildZip([{ name: 'a' }]))
    await assert.rejects(async () => {
        for await (const block of archive.rawChunks(archive.find('a')!, registry())) assert.ok(block)
    }, /validateForRawCopy/)
    await archive.validateForRawCopy()
    for await (const block of archive.rawChunks(archive.find('a')!, registry())) assert.ok(block)
})

test('rawChunks throws after a failed validateForRawCopy', async () => {
    const archive = await open(buildZip([{ name: 'a' }, { name: 'A' }]))
    await assert.rejects(archive.validateForRawCopy())
    await assert.rejects(async () => {
        for await (const block of archive.rawChunks(archive.find('a')!, registry())) assert.ok(block)
    }, /validateForRawCopy/)
})

test('validateForRawCopy refuses unsafe entry names', async () => {
    const names = ['../x', 'a/../x', 'a/..', '/x', 'C:\\x', 'C:/x', 'C:x', 'z:file.xml', 'C:xl/a.xml', 'a\\b', 'a\u0000b', 'a\u0001b', 'a\u007fb', 'a//b', '']
    for (const name of names) {
        const archive = await open(buildZip([{ name }, { name: 'ok' }]))
        await assert.rejects(archive.validateForRawCopy(), (error: unknown) => error instanceof XlsxReadError && error.code === 'BAD_ZIP', JSON.stringify(name))
    }
})

test('validateForRawCopy accepts normal names, dots inside names and directory entries', async () => {
    const archive = await open(buildZip([{ name: 'xl/worksheets/sheet1.xml' }, { name: 'xl/' }, { name: 'a..b/c.d' }, { name: '[Content_Types].xml' }]))
    await archive.validateForRawCopy()
})

test('validateForRawCopy refuses an entry name that is not valid UTF-8', async () => {
    const names: Buffer[] = [Buffer.from([0x61, 0xe2, 0x82]), Buffer.from([0x61, 0xff]), Buffer.from([0x64, 0xff, 0xfe, 0x2e, 0x78, 0x6d, 0x6c])]
    for (const nameBytes of names) {
        const bytes = buildZip([{ name: 'x', nameBytes }])
        const archive = await open(bytes)
        assert.ok(archive.find(nameBytes.toString('utf8')))
        await refuses(bytes, 'BAD_ZIP', /^The zip entry name ".*\ufffd.*" is not valid UTF-8\. Save the file again in Excel\.$/)
    }
})

test('the name in the message of a bad name has 80 characters at most, and a cut can split a surrogate pair', async () => {
    const long = 'x'.repeat(100)
    await refuses(buildZip([{ name: 'x', nameBytes: Buffer.concat([Buffer.from(long), Buffer.from([0xff])]) }]), 'BAD_ZIP', new RegExp(`^The zip entry name "x{80}" is not valid UTF-8\\. Save the file again in Excel\\.$`))
    const split = Buffer.concat([Buffer.from('y'.repeat(79)), Buffer.from('\u{1f600}'), Buffer.from([0xff])])
    await refuses(buildZip([{ name: 'x', nameBytes: split }]), 'BAD_ZIP', new RegExp(`^The zip entry name "y{79}\\\\ud83d" is not valid UTF-8\\. Save the file again in Excel\\.$`))
})

test('validateForRawCopy refuses overlong forms, surrogates and code points above U+10FFFF', async () => {
    const names: number[][] = [[0xc0, 0x80], [0xe0, 0x80, 0x80], [0xed, 0xa0, 0x80], [0xf4, 0x90, 0x80, 0x80]]
    for (const tail of names) {
        for (const flags of [0, 0x800]) {
            const nameBytes = Buffer.from([0x61, ...tail])
            await refuses(buildZip([{ name: 'x', nameBytes, flags }]), 'BAD_ZIP', /is not valid UTF-8\. Save the file again in Excel\.$/)
        }
    }
})

test('the exact message for a bad name', async () => {
    await refuses(buildZip([{ name: 'x', nameBytes: Buffer.from([0x61, 0xff]) }]), 'BAD_ZIP', /^The zip entry name "a\ufffd" is not valid UTF-8\. Save the file again in Excel\.$/)
})

test('validateForRawCopy accepts a valid non-ASCII name and a real U+FFFD', async () => {
    await (await open(buildZip([{ name: 'xl/日本.xml' }, { name: 'xl/\ufffd.xml' }]))).validateForRawCopy()
})

test('openTemplate refuses a template with an entry name that is not valid UTF-8', async () => {
    const bytes = Buffer.from(await simpleTemplate())
    const marker = Buffer.from('sheet1.xml')
    let found = 0
    for (let at = bytes.indexOf(marker); at !== -1; at = bytes.indexOf(marker, at + 1)) {
        bytes[at + marker.length - 1] = 0xff
        found++
    }
    assert.ok(found >= 2)
    await assert.rejects(openTemplate(bytes), (error: unknown) => {
        assert.ok(error instanceof XlsxReadError)
        assert.equal(error.code, 'BAD_ZIP')
        assert.match(error.message, /is not valid UTF-8\. Save the file again in Excel\.$/)
        return true
    })
})
