import * as zlib from 'zlib'

type Crc32 = (data: Uint8Array, value?: number) => number

const runtimeCrc32 = (zlib as { crc32?: Crc32 }).crc32

let table: Uint32Array | undefined

function tableCrc32(data: Uint8Array, value = 0): number {
    if (!table) {
        table = new Uint32Array(256)
        for (let index = 0; index < 256; index++) {
            let entry = index
            for (let bit = 0; bit < 8; bit++) entry = entry & 1 ? 0xedb88320 ^ (entry >>> 1) : entry >>> 1
            table[index] = entry >>> 0
        }
    }
    let crc = ~value >>> 0
    for (let index = 0; index < data.length; index++) crc = table[(crc ^ data[index]) & 0xff] ^ (crc >>> 8)
    return ~crc >>> 0
}

export const crc32: Crc32 = runtimeCrc32 ?? tableCrc32
