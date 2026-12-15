import { test } from 'node:test'
import * as assert from 'node:assert/strict'
import { ImageHeaderError, ImageHeaderParser, readImageHeader } from '../src/image-header'
import { buildGif, buildJpeg, buildPng, buildPngHeader, jpegFrame, jpegSegment } from './support/build-image'

function expectError(bytes: Uint8Array | number[], code: string, pattern: RegExp): void {
    assert.throws(
        () => readImageHeader(Uint8Array.from(bytes)),
        (error: unknown) => error instanceof ImageHeaderError && error.code === code && pattern.test(error.message),
    )
}

const SOI = [0xff, 0xd8]

test('png: real file and header only', () => {
    assert.deepEqual(readImageHeader(buildPng(7, 5)), { type: 'png', width: 7, height: 5 })
    assert.deepEqual(readImageHeader(buildPngHeader({ width: 65535, height: 1 })), { type: 'png', width: 65535, height: 1 })
})

test('png: accepted and refused bit depth and color type pairs', () => {
    const valid: Record<number, number[]> = { 0: [1, 2, 4, 8, 16], 2: [8, 16], 3: [1, 2, 4, 8], 4: [8, 16], 6: [8, 16] }
    for (let colorType = 0; colorType < 8; colorType++) {
        for (const depth of [0, 1, 2, 3, 4, 8, 12, 16, 32]) {
            const allowed = (valid[colorType] ?? []).includes(depth)
            const bytes = buildPngHeader({ colorType, depth })
            if (allowed) assert.equal(readImageHeader(bytes).width, 3)
            else expectError(bytes, 'BAD_IMAGE', /bit depth/)
        }
    }
})

test('png: interlace, compression, filter, checksum, length, size', () => {
    assert.equal(readImageHeader(buildPngHeader({ interlace: 0 })).type, 'png')
    assert.equal(readImageHeader(buildPngHeader({ interlace: 1 })).type, 'png')
    expectError(buildPngHeader({ interlace: 2 }), 'BAD_IMAGE', /interlace/)
    expectError(buildPngHeader({ compression: 1 }), 'BAD_IMAGE', /compression/)
    expectError(buildPngHeader({ filter: 1 }), 'BAD_IMAGE', /filter/)
    expectError(buildPngHeader({ corruptCrc: true }), 'BAD_IMAGE', /checksum/)
    expectError(buildPngHeader({ ihdrLength: 12 }), 'BAD_IMAGE', /length is not 13/)
    expectError(buildPngHeader({ ihdrLength: 14 }), 'BAD_IMAGE', /length is not 13/)
    expectError(buildPngHeader({ width: 0 }), 'BAD_IMAGE', /width and height/)
    expectError(buildPngHeader({ height: 0 }), 'BAD_IMAGE', /width and height/)
    expectError(buildPngHeader({ width: 65536 }), 'BAD_IMAGE', /width and height/)
    expectError(buildPngHeader({ height: 0x80000000 }), 'BAD_IMAGE', /width and height/)
})

test('png: first chunk must be IHDR and data must be complete', () => {
    const bytes = Buffer.from(buildPngHeader())
    bytes[12] = 0x58
    expectError(bytes, 'BAD_IMAGE', /IHDR/)
    expectError(buildPngHeader().subarray(0, 32), 'BAD_IMAGE', /PNG data ends/)
    expectError(buildPngHeader().subarray(0, 5), 'BAD_IMAGE', /PNG data ends/)
})

test('jpeg: SOF0, SOF1 and SOF2 are accepted', () => {
    for (const marker of [0xc0, 0xc1, 0xc2]) {
        assert.deepEqual(readImageHeader(buildJpeg(300, 200, marker)), { type: 'jpeg', width: 300, height: 200 })
    }
})

test('jpeg: other frame types are unsupported', () => {
    for (const marker of [0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf]) {
        expectError([...SOI, ...jpegFrame(marker, 4, 4)], 'UNSUPPORTED_IMAGE', /JPEG/)
    }
    expectError([...SOI, ...jpegFrame(0xc3, 4, 4)], 'UNSUPPORTED_IMAGE', /Lossless/)
    expectError([...SOI, ...jpegFrame(0xc9, 4, 4)], 'UNSUPPORTED_IMAGE', /Arithmetic/)
    expectError([...SOI, ...jpegFrame(0xc5, 4, 4)], 'UNSUPPORTED_IMAGE', /Hierarchical/)
})

test('jpeg: DHT, DAC and JPG markers are skipped as segments', () => {
    const skipped = [...jpegSegment(0xc4, [0, 1, 2]), ...jpegSegment(0xcc, [1, 2]), ...jpegSegment(0xc8, [])]
    assert.deepEqual(readImageHeader(Uint8Array.from([...SOI, ...skipped, ...jpegFrame(0xc0, 9, 8)])), { type: 'jpeg', width: 9, height: 8 })
})

test('jpeg: fill bytes and application segments before the frame', () => {
    const bytes = [...SOI, 0xff, 0xff, 0xff, ...jpegSegment(0xe1, new Array(1000).fill(0xff)), 0xff, 0xff, ...jpegSegment(0xed, []), ...jpegFrame(0xc0, 12, 34, 1)]
    assert.deepEqual(readImageHeader(Uint8Array.from(bytes)), { type: 'jpeg', width: 12, height: 34 })
})

test('jpeg: invalid markers before the frame', () => {
    expectError([...SOI, 0xff, 0x00], 'BAD_IMAGE', /not valid/)
    expectError([...SOI, 0xff, 0xd0], 'BAD_IMAGE', /not valid/)
    expectError([...SOI, 0xff, 0xd7], 'BAD_IMAGE', /not valid/)
    expectError([...SOI, 0xff, 0x01], 'BAD_IMAGE', /not valid/)
    expectError([...SOI, 0xff, 0xd8], 'BAD_IMAGE', /not valid/)
    expectError([...SOI, 0xff, 0xd9], 'BAD_IMAGE', /before the frame/)
    expectError([...SOI, 0x12], 'BAD_IMAGE', /marker is missing/)
})

test('jpeg: segment length below 2 and SOS before SOF', () => {
    expectError([...SOI, 0xff, 0xe0, 0x00, 0x01], 'BAD_IMAGE', /segment length/)
    expectError([...SOI, 0xff, 0xe0, 0x00, 0x00], 'BAD_IMAGE', /segment length/)
    expectError([...SOI, ...jpegSegment(0xda, [1, 2, 3])], 'BAD_IMAGE', /before the frame/)
})

test('jpeg: truncated data', () => {
    const full = [...SOI, ...jpegSegment(0xe0, [1, 2, 3, 4]), ...jpegFrame(0xc0, 5, 6)]
    for (let length = 2; length < 20; length++) expectError(full.slice(0, length), 'BAD_IMAGE', /JPEG data ends/)
    assert.equal(readImageHeader(Uint8Array.from(full)).width, 5)
})

test('jpeg: frame header fields', () => {
    for (const components of [1, 3, 4]) assert.equal(readImageHeader(Uint8Array.from([...SOI, ...jpegFrame(0xc0, 2, 2, components)])).type, 'jpeg')
    expectError([...SOI, ...jpegFrame(0xc0, 2, 2, 2)], 'BAD_IMAGE', /component count/)
    expectError([...SOI, ...jpegFrame(0xc0, 2, 2, 0)], 'BAD_IMAGE', /component count/)
    expectError([...SOI, ...jpegFrame(0xc0, 2, 2, 5)], 'BAD_IMAGE', /component count/)
    const mismatch = [...SOI, ...jpegFrame(0xc0, 2, 2, 3)]
    mismatch[5] = 18
    expectError(mismatch, 'BAD_IMAGE', /frame header length/)
    assert.equal(readImageHeader(Uint8Array.from([...SOI, ...jpegFrame(0xc0, 2, 2, 3, 8)])).type, 'jpeg')
    assert.equal(readImageHeader(Uint8Array.from([...SOI, ...jpegFrame(0xc1, 2, 2, 3, 12)])).type, 'jpeg')
    for (const precision of [0, 1, 7, 9, 16]) expectError([...SOI, ...jpegFrame(0xc0, 2, 2, 3, precision)], 'BAD_IMAGE', /precision/)
    expectError([...SOI, ...jpegFrame(0xc0, 0, 2)], 'BAD_IMAGE', /at least 1/)
    expectError([...SOI, ...jpegFrame(0xc0, 2, 0)], 'BAD_IMAGE', /at least 1/)
})

test('gif: both versions and sizes', () => {
    assert.deepEqual(readImageHeader(buildGif(300, 258, '87a')), { type: 'gif', width: 300, height: 258 })
    assert.deepEqual(readImageHeader(buildGif(1, 1)), { type: 'gif', width: 1, height: 1 })
    expectError(buildGif(0, 5), 'BAD_IMAGE', /GIF width/)
    expectError(buildGif(5, 0), 'BAD_IMAGE', /GIF width/)
    expectError(buildGif(5, 5).subarray(0, 9), 'BAD_IMAGE', /GIF data ends/)
    expectError(Buffer.from('GIF88a....'), 'BAD_IMAGE', /not recognized/)
})

test('refused and unknown formats', () => {
    const riff = (tag: string) => [...Buffer.from('RIFF'), 1, 2, 3, 4, ...Buffer.from(tag)]
    expectError(riff('WEBP'), 'UNSUPPORTED_IMAGE', /WebP.*PNG/)
    expectError(riff('WAVE'), 'BAD_IMAGE', /not recognized/)
    expectError([...Buffer.from('BM'), 0, 0], 'UNSUPPORTED_IMAGE', /BMP/)
    expectError([0x49, 0x49, 0x2a, 0x00, 8], 'UNSUPPORTED_IMAGE', /TIFF/)
    expectError([0x4d, 0x4d, 0x00, 0x2a, 8], 'UNSUPPORTED_IMAGE', /TIFF/)
    expectError(Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"/>'), 'UNSUPPORTED_IMAGE', /SVG/)
    expectError(Buffer.from('<?xml version="1.0"?><svg/>'), 'UNSUPPORTED_IMAGE', /SVG/)
    expectError(Buffer.from('<html>'), 'BAD_IMAGE', /not recognized/)
    expectError([], 'BAD_IMAGE', /empty/)
    expectError([0x00, 0x01, 0x02], 'BAD_IMAGE', /not recognized/)
    expectError([0x89, 0x50], 'BAD_IMAGE', /PNG data ends/)
    expectError([0xff], 'BAD_IMAGE', /JPEG data ends/)
    expectError([0x47, 0x49], 'BAD_IMAGE', /GIF data ends/)
    expectError([0x49, 0x49], 'BAD_IMAGE', /not recognized/)
})

test('one byte pushes give the same result as one push', () => {
    for (const bytes of [buildPng(9, 4), buildJpeg(640, 480, 0xc2), buildGif(20, 10)]) {
        const parser = new ImageHeaderParser()
        for (let index = 0; index < bytes.length; index++) parser.push(bytes.subarray(index, index + 1))
        assert.deepEqual(parser.finish(), readImageHeader(bytes))
    }
})

test('push after the header is known ignores the bytes, push after an error throws again', () => {
    const parser = new ImageHeaderParser()
    parser.push(buildGif(2, 3))
    parser.push(new Uint8Array(1000))
    assert.deepEqual(parser.finish(), { type: 'gif', width: 2, height: 3 })
    const broken = new ImageHeaderParser()
    assert.throws(() => broken.push(Uint8Array.from([0, 0])), ImageHeaderError)
    assert.throws(() => broken.push(Uint8Array.from([1])), ImageHeaderError)
    assert.throws(() => broken.finish(), ImageHeaderError)
})
