import * as fs from 'fs'
import { Readable } from 'stream'
import { XlsxSource } from './xlsx-reader'

export const READ_CHUNK_BYTES = 65536

/** Yields the bytes of a file path, a buffer or a stream in pieces of 64 KiB at most. It reads the next piece only when the caller asks for it. */
export async function* byteChunks(source: XlsxSource): AsyncGenerator<Buffer, void, undefined> {
    if (typeof source === 'string') {
        yield* fs.createReadStream(source, { highWaterMark: READ_CHUNK_BYTES })
    } else if (source instanceof Uint8Array) {
        const bytes = Buffer.isBuffer(source) ? source : Buffer.from(source.buffer, source.byteOffset, source.byteLength)
        for (let offset = 0; offset < bytes.length; offset += READ_CHUNK_BYTES) {
            yield bytes.subarray(offset, Math.min(offset + READ_CHUNK_BYTES, bytes.length))
        }
    } else if (typeof source === 'object' && source !== null && typeof (source as Readable).pipe === 'function') {
        for await (const chunk of source as Readable) {
            const bytes: Buffer = typeof chunk === 'string' ? Buffer.from(chunk, 'utf8') : chunk
            for (let offset = 0; offset < bytes.length; offset += READ_CHUNK_BYTES) {
                yield bytes.length <= READ_CHUNK_BYTES ? bytes : bytes.subarray(offset, offset + READ_CHUNK_BYTES)
            }
        }
    } else {
        throw new TypeError('The source must be a file path, a Buffer, a Uint8Array or a Readable stream')
    }
}
