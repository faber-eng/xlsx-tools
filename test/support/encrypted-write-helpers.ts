import { colorPng } from './real-image'
import { buildPng } from './build-image'

/** Bytes that differ in each block of 16, so a segment in the wrong place shows. */
export function gradientBytes(size: number): Buffer {
    const bytes = Buffer.alloc(size)
    for (let index = 0; index < size; index++) bytes[index] = (index * 7 + (index >> 8) + (index >> 16)) & 255
    return bytes
}

/** `large` has more than one block of 64 KiB. */
export function buildImageFixtures(): { small: Buffer, large: Buffer } {
    return { small: colorPng(20, 10, 3), large: buildPng(300, 100) }
}
