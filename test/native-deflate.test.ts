import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as zlib from 'zlib'
import { NativeZipDeflate } from '../src/native-deflate'
import { utf8Bytes, ZipWriter } from '../src/zip-writer'

function zipEntry(chunks: Uint8Array[]): { data: Uint8Array[]; entry: NativeZipDeflate } {
    const entry = new NativeZipDeflate('part.xml')
    const data: Uint8Array[] = []
    const zip = new ZipWriter((error, chunk) => {
        if (error) throw error
        data.push(chunk)
    })
    zip.add(entry)
    for (let index = 0; index < chunks.length; index++) entry.push(chunks[index], index === chunks.length - 1)
    zip.end()
    return { data, entry }
}

function deflateBytes(data: Uint8Array[]): Buffer {
    const header = Buffer.from(data[0])
    const nameLength = header.readUInt16LE(26)
    return Buffer.concat(data.slice(1, -2).map(chunk => Buffer.from(chunk))).subarray(0, undefined) as Buffer & { nameLength?: number } && Buffer.concat(data.slice(1, data.length - 2).map(chunk => Buffer.from(chunk)).concat([]))
        .subarray(nameLength * 0)
}

test('the chunks of NativeZipDeflate join into one deflate stream with the correct size and checksum', () => {
    const chunks = [utf8Bytes('<row>a &amp; b</row>'.repeat(5000)), utf8Bytes('ünïcødé 😀'.repeat(300)), new Uint8Array(0)]
    const { data, entry } = zipEntry(chunks)

    const expected = Buffer.concat(chunks)
    assert.deepEqual(zlib.inflateRawSync(deflateBytes(data)), expected)
    assert.equal(entry.size, expected.length)
    const crc32 = (zlib as { crc32?: (data: Uint8Array) => number }).crc32
    if (crc32) assert.equal(entry.crc, crc32(expected))
})

test('an empty NativeZipDeflate entry is a valid deflate stream', () => {
    const { data, entry } = zipEntry([new Uint8Array(0)])

    assert.equal(zlib.inflateRawSync(deflateBytes(data)).length, 0)
    assert.equal(entry.size, 0)
})
