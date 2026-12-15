import * as zlib from 'zlib'

const CRC_TABLE: number[] = []
for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    CRC_TABLE[n] = c >>> 0
}

function crc32(bytes: Buffer): number {
    let crc = 0xffffffff
    for (let index = 0; index < bytes.length; index++) crc = CRC_TABLE[(crc ^ bytes[index]) & 0xff] ^ (crc >>> 8)
    return (crc ^ 0xffffffff) >>> 0
}

function chunk(type: string, data: Buffer): Buffer {
    const body = Buffer.concat([Buffer.from(type, 'latin1'), data])
    const length = Buffer.alloc(4)
    length.writeUInt32BE(data.length)
    const checksum = Buffer.alloc(4)
    checksum.writeUInt32BE(crc32(body))
    return Buffer.concat([length, body, checksum])
}

/** Makes a PNG with one color. Use real image files in your application. */
export function solidPng(width: number, height: number, red: number, green: number, blue: number): Buffer {
    const header = Buffer.alloc(13)
    header.writeUInt32BE(width, 0)
    header.writeUInt32BE(height, 4)
    header[8] = 8
    header[9] = 2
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
