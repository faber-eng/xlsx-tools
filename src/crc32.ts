import * as zlib from 'zlib'

type Crc32 = (data: Uint8Array, value?: number) => number

const runtimeCrc32 = (zlib as { crc32?: Crc32 }).crc32

let tables: Int32Array | undefined

function buildTables(): Int32Array {
    const built = new Int32Array(8 * 256)
    for (let index = 0; index < 256; index++) {
        let entry = index
        for (let bit = 0; bit < 8; bit++) entry = entry & 1 ? 0xedb88320 ^ (entry >>> 1) : entry >>> 1
        built[index] = entry
    }
    for (let index = 0; index < 256; index++) {
        let entry = built[index]
        for (let slice = 1; slice < 8; slice++) {
            entry = built[entry & 0xff] ^ (entry >>> 8)
            built[slice * 256 + index] = entry
        }
    }
    return built
}

/** CRC-32 with 8 tables: it reads 8 bytes in each step. The runtime has no `zlib.crc32` before Node.js 22.2. */
export function tableCrc32(data: Uint8Array, value = 0): number {
    const table = tables ?? (tables = buildTables())
    let crc = ~value
    let index = 0
    const length = data.length
    const wordEnd = length - 7
    while (index < wordEnd) {
        crc ^= data[index] | (data[index + 1] << 8) | (data[index + 2] << 16) | (data[index + 3] << 24)
        crc = table[1792 + (crc & 0xff)] ^ table[1536 + ((crc >>> 8) & 0xff)] ^ table[1280 + ((crc >>> 16) & 0xff)] ^ table[1024 + (crc >>> 24)] ^
            table[768 + data[index + 4]] ^ table[512 + data[index + 5]] ^ table[256 + data[index + 6]] ^ table[data[index + 7]]
        index += 8
    }
    while (index < length) crc = table[(crc ^ data[index++]) & 0xff] ^ (crc >>> 8)
    return ~crc >>> 0
}

export const crc32: Crc32 = runtimeCrc32 ?? tableCrc32
