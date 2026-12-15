import * as zlib from 'zlib'
import { crc32 } from '../../src/crc32'

export interface PngOptions {
    width?: number
    height?: number
    depth?: number
    colorType?: number
    compression?: number
    filter?: number
    interlace?: number
    ihdrLength?: number
    corruptCrc?: boolean
}

function u32(value: number): number[] {
    return [(value >>> 24) & 0xff, (value >>> 16) & 0xff, (value >>> 8) & 0xff, value & 0xff]
}

function pngChunk(type: string, data: Uint8Array, length = data.length): Buffer {
    const body = Buffer.concat([Buffer.from(type, 'latin1'), data])
    return Buffer.concat([Buffer.from(u32(length)), body, Buffer.from(u32(crc32(body)))])
}

export function buildPngHeader(options: PngOptions = {}): Buffer {
    const data = Buffer.from([
        ...u32(options.width ?? 3),
        ...u32(options.height ?? 2),
        options.depth ?? 8,
        options.colorType ?? 2,
        options.compression ?? 0,
        options.filter ?? 0,
        options.interlace ?? 0,
    ])
    const chunk = pngChunk('IHDR', data, options.ihdrLength)
    if (options.corruptCrc) chunk[chunk.length - 1] ^= 0xff
    return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk])
}

export function buildPng(width: number, height: number): Buffer {
    const rowBytes = 1 + width * 3
    const raw = Buffer.alloc(rowBytes * height, 0x7f)
    for (let row = 0; row < height; row++) raw[row * rowBytes] = 0
    return Buffer.concat([
        buildPngHeader({ width, height }),
        pngChunk('IDAT', zlib.deflateSync(raw, { level: 0 })),
        pngChunk('IEND', Buffer.alloc(0)),
    ])
}

export function jpegSegment(marker: number, payload: number[]): number[] {
    return [0xff, marker, (payload.length + 2) >> 8, (payload.length + 2) & 0xff, ...payload]
}

export function jpegFrame(marker: number, width: number, height: number, components = 3, precision = 8): number[] {
    const payload = [precision, height >> 8, height & 0xff, width >> 8, width & 0xff, components]
    for (let component = 0; component < components; component++) payload.push(component + 1, 0x11, 0)
    return jpegSegment(marker, payload)
}

export function buildJpeg(width: number, height: number, marker = 0xc0): Buffer {
    const app0 = jpegSegment(0xe0, [0x4a, 0x46, 0x49, 0x46, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0])
    const dqt = jpegSegment(0xdb, [0, ...new Array(64).fill(16)])
    const scan = jpegSegment(0xda, [3, 1, 0, 2, 0x11, 3, 0x11, 0, 63, 0])
    return Buffer.from([0xff, 0xd8, ...app0, ...dqt, ...jpegFrame(marker, width, height), ...scan, 0x12, 0x34, 0xff, 0xd9])
}

export function buildGif(width: number, height: number, version = '89a'): Buffer {
    return Buffer.from([
        ...Buffer.from('GIF' + version, 'latin1'),
        width & 0xff,
        width >> 8,
        height & 0xff,
        height >> 8,
        0x80,
        0,
        0,
        0,
        0,
        0,
        255,
        255,
        255,
        0x3b,
    ])
}
