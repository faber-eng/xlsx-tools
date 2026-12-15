import * as zlib from 'zlib'
import { crc32 } from '../../src/crc32'

function u32(value: number): Buffer {
    const bytes = Buffer.alloc(4)
    bytes.writeUInt32BE(value >>> 0)
    return bytes
}

function chunk(type: string, data: Buffer): Buffer {
    const body = Buffer.concat([Buffer.from(type, 'latin1'), data])
    return Buffer.concat([u32(data.length), body, u32(crc32(body))])
}

/** A valid PNG with a solid color. Different colors give different bytes. */
export function colorPng(width: number, height: number, red: number, green = 0, blue = 0): Buffer {
    const header = Buffer.concat([u32(width), u32(height), Buffer.from([8, 2, 0, 0, 0])])
    const rowLength = 1 + width * 3
    const raw = Buffer.alloc(rowLength * height)
    for (let row = 0; row < height; row++) {
        for (let column = 0; column < width; column++) {
            const offset = row * rowLength + 1 + column * 3
            raw[offset] = red
            raw[offset + 1] = green
            raw[offset + 2] = blue
        }
    }
    return Buffer.concat([
        Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
        chunk('IHDR', header),
        chunk('IDAT', zlib.deflateSync(raw)),
        chunk('IEND', Buffer.alloc(0))
    ])
}

/** A valid PNG with pseudo-random pixels, so that it does not compress. The seed makes the bytes. */
export function noisePng(width: number, height: number, seed: number): Buffer {
    let state = (seed * 2654435761 + 1) >>> 0
    const header = Buffer.concat([u32(width), u32(height), Buffer.from([8, 2, 0, 0, 0])])
    const rowLength = 1 + width * 3
    const raw = Buffer.alloc(rowLength * height)
    for (let index = 0; index < raw.length; index++) {
        state ^= state << 13
        state >>>= 0
        state ^= state >>> 17
        state ^= state << 5
        state >>>= 0
        raw[index] = index % rowLength === 0 ? 0 : state & 255
    }
    return Buffer.concat([
        Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
        chunk('IHDR', header),
        chunk('IDAT', zlib.deflateSync(raw, { level: 1 })),
        chunk('IEND', Buffer.alloc(0))
    ])
}
