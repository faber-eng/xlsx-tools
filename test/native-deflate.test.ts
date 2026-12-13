import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import * as zlib from 'zlib'
import { Zip, strToU8 } from 'fflate'
import { NativeZipDeflate } from '../src/native-deflate'

function zipEntry(chunks: Uint8Array[]): { data: Uint8Array[]; entry: NativeZipDeflate } {
    const entry = new NativeZipDeflate('part.xml')
    const zip = new Zip(() => undefined)
    zip.add(entry)
    const data: Uint8Array[] = []
    entry.ondata = (error, chunk, final) => {
        if (error) throw error
        data.push(chunk)
        if (final) zip.end()
    }
    for (let index = 0; index < chunks.length; index++) entry.push(chunks[index], index === chunks.length - 1)
    return { data, entry }
}

test('the chunks of NativeZipDeflate join into one deflate stream with the correct size and checksum', () => {
    const chunks = [strToU8('<row>a &amp; b</row>'.repeat(5000)), strToU8('ünïcødé 😀'.repeat(300)), new Uint8Array(0)]
    const { data, entry } = zipEntry(chunks)

    const expected = Buffer.concat(chunks)
    assert.deepEqual(zlib.inflateRawSync(Buffer.concat(data)), expected)
    assert.equal(entry.size, expected.length)
    const crc32 = (zlib as { crc32?: (data: Uint8Array) => number }).crc32
    if (crc32) assert.equal(entry.crc, crc32(expected))
})

test('an empty NativeZipDeflate entry is a valid deflate stream', () => {
    const { data, entry } = zipEntry([new Uint8Array(0)])

    assert.equal(zlib.inflateRawSync(Buffer.concat(data)).length, 0)
    assert.equal(entry.size, 0)
})
