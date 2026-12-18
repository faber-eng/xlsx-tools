import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { strFromU8, unzipSync } from 'fflate'
import * as zlib from 'zlib'
import { crc32, tableCrc32 } from '../src/crc32'
import { NativeZipDeflate } from '../src/native-deflate'
import { BufferByteSource, StreamRegistry, ZipArchive } from '../src/zip-reader'
import {
    dosDateTime, encodeCentralHeader, encodeDataDescriptor, encodeEndRecords, encodeLocalHeader, utf8Bytes, ZipEntryStream, ZipWriter, ZIP32_LIMIT
} from '../src/zip-writer'

const GiB = 1024 * 1024 * 1024

interface Written {
    bytes: Buffer
    errors: Error[]
}

function writeZip(build: (zip: ZipWriter) => void): Written {
    const parts: Uint8Array[] = []
    const errors: Error[] = []
    const zip = new ZipWriter((error, chunk) => {
        if (error) errors.push(error)
        else parts.push(chunk)
    })
    build(zip)
    return { bytes: Buffer.concat(parts), errors }
}

function addStored(zip: ZipWriter, name: string, data: string, zip64 = false): void {
    const entry = new ZipEntryStream(name, zip64)
    zip.add(entry)
    entry.push(utf8Bytes(data), true)
}

function addDeflated(zip: ZipWriter, name: string, data: string): void {
    const entry = new NativeZipDeflate(name)
    zip.add(entry)
    entry.push(utf8Bytes(data), true)
}

async function readWithOwnReader(bytes: Buffer, name: string): Promise<string> {
    const archive = await ZipArchive.open(new BufferByteSource(bytes))
    const entry = archive.find(name)
    assert.ok(entry, `entry ${name}`)
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    const chunks: Buffer[] = []
    for await (const chunk of archive.chunks(entry, registry)) chunks.push(chunk)
    return Buffer.concat(chunks).toString('utf8')
}

test('CRC-32 gives the known values', () => {
    assert.equal(crc32(Buffer.from('123456789')), 0xcbf43926)
    assert.equal(crc32(Buffer.from('The quick brown fox jumps over the lazy dog')), 0x414fa339)
    assert.equal(crc32(new Uint8Array(0)), 0)
    assert.equal(tableCrc32(Buffer.from('123456789')), 0xcbf43926)
    assert.equal(tableCrc32(Buffer.from('The quick brown fox jumps over the lazy dog')), 0x414fa339)
    assert.equal(tableCrc32(new Uint8Array(0)), 0)
})

test('the table CRC-32 equals the runtime CRC-32 for any length, any split and any start value', () => {
    const runtime = (zlib as { crc32?: (data: Uint8Array, value?: number) => number }).crc32
    let seed = 12345
    const bytes = Buffer.alloc(5000)
    for (let index = 0; index < bytes.length; index++) {
        seed = (seed * 1103515245 + 12345) & 0x7fffffff
        bytes[index] = seed >>> 16
    }
    for (const length of [0, 1, 2, 7, 8, 9, 15, 16, 17, 255, 256, 1000, 4990]) {
        for (const start of [0, 1, 3]) {
            const view = bytes.subarray(start, start + length)
            const whole = tableCrc32(view)
            if (runtime) assert.equal(whole, runtime(view))
            const cut = Math.floor(length / 3)
            assert.equal(tableCrc32(view.subarray(cut), tableCrc32(view.subarray(0, cut))), whole)
        }
    }
    if (runtime) assert.equal(tableCrc32(bytes, 0xdeadbeef), runtime(bytes, 0xdeadbeef))
})

test('stored and deflated entries, a UTF-8 name and an empty entry read back with the own reader and with fflate', async () => {
    const big = '<row>cell &amp; text</row>'.repeat(20000)
    const { bytes, errors } = writeZip(zip => {
        addDeflated(zip, 'xl/worksheets/sheet1.xml', big)
        addStored(zip, 'docProps/日本語-ü.txt', 'héllo')
        addStored(zip, 'empty.bin', '')
        addDeflated(zip, 'empty.xml', '')
        zip.end()
    })
    assert.deepEqual(errors, [])
    assert.equal(await readWithOwnReader(bytes, 'xl/worksheets/sheet1.xml'), big)
    assert.equal(await readWithOwnReader(bytes, 'docProps/日本語-ü.txt'), 'héllo')
    assert.equal(await readWithOwnReader(bytes, 'empty.bin'), '')
    assert.equal(await readWithOwnReader(bytes, 'empty.xml'), '')

    const files = unzipSync(bytes)
    assert.deepEqual(Object.keys(files), ['xl/worksheets/sheet1.xml', 'docProps/日本語-ü.txt', 'empty.bin', 'empty.xml'])
    assert.equal(strFromU8(files['xl/worksheets/sheet1.xml']), big)
    assert.equal(strFromU8(files['docProps/日本語-ü.txt']), 'héllo')
    assert.equal(files['empty.bin'].length, 0)
    assert.equal(files['empty.xml'].length, 0)
})

test('the layout: a data descriptor, the UTF-8 flag only for a non-ASCII name, and the offsets of the directory', () => {
    const { bytes } = writeZip(zip => {
        addStored(zip, 'a.txt', 'abc')
        addStored(zip, 'ü.txt', 'defg')
        zip.end()
    })
    assert.equal(bytes.readUInt32LE(0), 0x04034b50)
    assert.equal(bytes.readUInt16LE(4), 20)
    assert.equal(bytes.readUInt16LE(6), 8)
    assert.equal(bytes.readUInt32LE(14), 0, 'the local header has no checksum')
    const descriptor = 30 + 5 + 3
    assert.equal(bytes.readUInt32LE(descriptor), 0x08074b50)
    assert.equal(bytes.readUInt32LE(descriptor + 4), crc32(Buffer.from('abc')))
    assert.equal(bytes.readUInt32LE(descriptor + 8), 3)
    assert.equal(bytes.readUInt32LE(descriptor + 12), 3)
    const second = descriptor + 16
    assert.equal(bytes.readUInt32LE(second), 0x04034b50)
    assert.equal(bytes.readUInt16LE(second + 6), 0x808)

    const end = bytes.length - 22
    assert.equal(bytes.readUInt32LE(end), 0x06054b50)
    assert.equal(bytes.readUInt16LE(end + 10), 2)
    const directory = bytes.readUInt32LE(end + 16)
    assert.equal(bytes.readUInt32LE(directory), 0x02014b50)
    assert.equal(bytes.readUInt32LE(directory + 42), 0)
    assert.equal(bytes.readUInt16LE(directory + 8), 8)
    const secondRecord = directory + 46 + 5
    assert.equal(bytes.readUInt32LE(secondRecord + 42), second)
    assert.equal(bytes.readUInt16LE(secondRecord + 8), 0x808)
    assert.equal(directory + bytes.readUInt32LE(end + 12), end)
})

test('the first entry sends its header and bytes with its first data, and a later entry waits for it', () => {
    const parts: Uint8Array[] = []
    const zip = new ZipWriter((error, chunk) => {
        assert.equal(error, null)
        parts.push(chunk)
    })
    const first = new ZipEntryStream('first.txt')
    const second = new ZipEntryStream('second.txt')
    zip.add(first)
    assert.equal(parts.length, 0, 'the header waits for the first data')
    first.push(utf8Bytes('one'), false)
    assert.equal(parts.length, 2)
    zip.add(second)
    second.push(utf8Bytes('two'), true)
    assert.equal(parts.length, 2, 'the second entry waits')
    first.push(utf8Bytes('-more'), true)
    zip.end()
    const files = unzipSync(Buffer.concat(parts))
    assert.deepEqual(Object.keys(files), ['first.txt', 'second.txt'])
    assert.equal(strFromU8(files['first.txt']), 'one-more')
    assert.equal(strFromU8(files['second.txt']), 'two')
})

test('an entry with the Zip64 flag has a Zip64 local header and a 24 byte descriptor, and it reads back', async () => {
    const { bytes, errors } = writeZip(zip => {
        addStored(zip, 'big.txt', 'zip64 data', true)
        addStored(zip, 'small.txt', 'plain')
        zip.end()
    })
    assert.deepEqual(errors, [])
    assert.equal(bytes.readUInt16LE(4), 45)
    assert.equal(bytes.readUInt32LE(18), ZIP32_LIMIT)
    assert.equal(bytes.readUInt16LE(28), 20)
    assert.equal(bytes.readUInt16LE(30 + 7), 1)
    assert.equal(bytes.readUInt16LE(30 + 7 + 2), 16)
    const descriptor = 30 + 7 + 20 + 10
    assert.equal(bytes.readUInt32LE(descriptor), 0x08074b50)
    assert.equal(bytes.readBigUInt64LE(descriptor + 8), 10n)
    assert.equal(bytes.readBigUInt64LE(descriptor + 16), 10n)
    assert.equal(await readWithOwnReader(bytes, 'big.txt'), 'zip64 data')
    assert.equal(await readWithOwnReader(bytes, 'small.txt'), 'plain')
    const files = unzipSync(bytes)
    assert.equal(strFromU8(files['big.txt']), 'zip64 data')
    assert.equal(strFromU8(files['small.txt']), 'plain')
})

test('65,535 entries or more write the Zip64 end records, and fflate reads them', () => {
    const count = 70000
    const { bytes, errors } = writeZip(zip => {
        for (let index = 0; index < count; index++) addStored(zip, `f${index}`, '')
        zip.end()
    })
    assert.deepEqual(errors, [])
    const end = bytes.length - 22
    assert.equal(bytes.readUInt32LE(end), 0x06054b50)
    assert.equal(bytes.readUInt16LE(end + 10), 0xffff)
    assert.equal(bytes.readUInt32LE(end - 20), 0x07064b50)
    assert.equal(bytes.readUInt32LE(end - 76), 0x06064b50)
    assert.equal(bytes.readBigUInt64LE(end - 76 + 32), BigInt(count))
    assert.equal(Object.keys(unzipSync(bytes)).length, count)
})

test('the central record puts a size or an offset of 4 GiB or more into a Zip64 extra field', () => {
    const record = Buffer.from(encodeCentralHeader({
        name: utf8Bytes('big'), compression: 8, dosTime: 0x12345678, zip64: false,
        crc: 0xdeadbeef, compressedSize: 4.5 * GiB, size: 9 * GiB, offset: 5 * GiB
    }))
    assert.equal(record.readUInt16LE(6), 45)
    assert.equal(record.readUInt32LE(16), 0xdeadbeef)
    assert.equal(record.readUInt32LE(20), ZIP32_LIMIT)
    assert.equal(record.readUInt32LE(24), ZIP32_LIMIT)
    assert.equal(record.readUInt32LE(42), ZIP32_LIMIT)
    assert.equal(record.readUInt16LE(30), 28)
    assert.equal(record.toString('latin1', 46, 49), 'big')
    assert.equal(record.readUInt16LE(49), 1)
    assert.equal(record.readUInt16LE(51), 24)
    assert.equal(record.readBigUInt64LE(53), BigInt(9 * GiB))
    assert.equal(record.readBigUInt64LE(61), BigInt(4.5 * GiB))
    assert.equal(record.readBigUInt64LE(69), BigInt(5 * GiB))

    const onlyOffset = Buffer.from(encodeCentralHeader({
        name: utf8Bytes('x'), compression: 0, dosTime: 0, zip64: false, crc: 1, compressedSize: 10, size: 10, offset: 4 * GiB + 7
    }))
    assert.equal(onlyOffset.readUInt32LE(20), 10)
    assert.equal(onlyOffset.readUInt32LE(42), ZIP32_LIMIT)
    assert.equal(onlyOffset.readUInt16LE(30), 12)
    assert.equal(onlyOffset.readBigUInt64LE(47 + 4), BigInt(4 * GiB + 7))

    const exactLimit = Buffer.from(encodeCentralHeader({
        name: utf8Bytes('x'), compression: 0, dosTime: 0, zip64: false, crc: 1, compressedSize: ZIP32_LIMIT, size: 1, offset: 0
    }))
    assert.equal(exactLimit.readUInt16LE(30), 12, '0xFFFFFFFF is the marker, so it needs the extra field')
})

test('the end records have Zip64 records when the directory is big or far', () => {
    assert.equal(encodeEndRecords(3, 200, 1000).length, 22)

    const records = Buffer.from(encodeEndRecords(70000, 3 * GiB, 5 * GiB))
    assert.equal(records.length, 56 + 20 + 22)
    assert.equal(records.readUInt32LE(0), 0x06064b50)
    assert.equal(records.readBigUInt64LE(4), 44n)
    assert.equal(records.readBigUInt64LE(24), 70000n)
    assert.equal(records.readBigUInt64LE(32), 70000n)
    assert.equal(records.readBigUInt64LE(40), BigInt(3 * GiB))
    assert.equal(records.readBigUInt64LE(48), BigInt(5 * GiB))
    assert.equal(records.readUInt32LE(56), 0x07064b50)
    assert.equal(records.readBigUInt64LE(64), BigInt(8 * GiB))
    assert.equal(records.readUInt32LE(72), 1)
    assert.equal(records.readUInt32LE(76), 0x06054b50)
    assert.equal(records.readUInt16LE(76 + 10), 0xffff)
    assert.equal(records.readUInt32LE(76 + 12), 3 * GiB)
    assert.equal(records.readUInt32LE(76 + 16), ZIP32_LIMIT)
})

test('the descriptor and the local header encoders', () => {
    const wide = Buffer.from(encodeDataDescriptor(7, 6 * GiB, 8 * GiB, true))
    assert.equal(wide.length, 24)
    assert.equal(wide.readBigUInt64LE(8), BigInt(6 * GiB))
    assert.equal(wide.readBigUInt64LE(16), BigInt(8 * GiB))
    assert.equal(encodeDataDescriptor(7, 1, 2, false).length, 16)
    const local = Buffer.from(encodeLocalHeader({ name: utf8Bytes('é'), compression: 8, dosTime: 0, zip64: false }))
    assert.equal(local.length, 32)
    assert.equal(local.readUInt16LE(6), 0x808)
    assert.equal(local.readUInt16LE(8), 8)
})

test('the DOS date of a local time', () => {
    const value = dosDateTime(new Date(2026, 11, 18, 10, 20, 30).getTime())
    assert.equal(value >>> 25, 2026 - 1980)
    assert.equal((value >>> 21) & 15, 12)
    assert.equal((value >>> 16) & 31, 18)
    assert.equal((value >>> 11) & 31, 10)
    assert.equal((value >>> 5) & 63, 20)
    assert.equal((value & 31) * 2, 30)
    assert.equal(dosDateTime(new Date(1970, 0, 1).getTime()) >>> 25, 0)
})

test('an entry of 4 GiB or more is an error without the Zip64 flag', () => {
    const entry = new ZipEntryStream('too-big')
    const zip = new ZipWriter(() => undefined)
    zip.add(entry)
    entry.size = ZIP32_LIMIT - 1
    assert.throws(() => entry.push(new Uint8Array(2)), /Zip64/)
    const wide = new ZipEntryStream('wide', true)
    zip.add(wide)
    wide.size = ZIP32_LIMIT + 5
    wide.push(new Uint8Array(2), false)
    assert.equal(wide.size, ZIP32_LIMIT + 7)
})

test('add and end after end send an error to the callback', () => {
    const { errors } = writeZip(zip => {
        zip.end()
        zip.add(new ZipEntryStream('late.txt'))
        zip.end()
    })
    assert.equal(errors.length, 2)
})
