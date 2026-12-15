import { FlateError, ZipPassThrough } from 'fflate'
import * as zlib from 'zlib'
import { MAX_ZIP32_BYTES, WorkbookLimitError } from './workbook-limits'

type Crc32 = (data: Uint8Array, value?: number) => number

const runtimeCrc32 = (zlib as { crc32?: Crc32 }).crc32
const DEFLATE_METHOD = 8
const COMPRESSION_LEVEL = 6
const FINAL_EMPTY_BLOCK = new Uint8Array([3, 0])

/**
 * A zip entry that compresses with the zlib of the runtime instead of the JavaScript deflate of fflate.
 * Each chunk ends with a sync flush, so the chunks join into one valid deflate stream.
 */
export class NativeZipDeflate extends ZipPassThrough {
    private checksum = 0

    constructor(filename: string, private readonly level = COMPRESSION_LEVEL, private readonly maxSize = MAX_ZIP32_BYTES) {
        super(filename)
        this.compression = DEFLATE_METHOD
    }

    push(chunk: Uint8Array, final = false): void {
        if (this.size + chunk.length > this.maxSize) {
            throw new WorkbookLimitError(`The zip entry "${this.filename}" is more than ${this.maxSize} bytes. A zip file without Zip64 cannot hold it.`)
        }
        if (!runtimeCrc32) {
            super.push(chunk, final)
            return
        }
        if (!this.ondata) throw new Error('Add the entry to a zip before you push data')
        this.checksum = runtimeCrc32(chunk, this.checksum)
        this.size += chunk.length
        if (final) this.crc = this.checksum
        this.process(chunk as Uint8Array<ArrayBuffer>, final)
    }

    protected process(chunk: Uint8Array<ArrayBuffer>, final: boolean): void {
        try {
            if (chunk.length > 0) {
                const compressed = zlib.deflateRawSync(chunk, { level: this.level, finishFlush: zlib.constants.Z_SYNC_FLUSH })
                this.ondata(null, new Uint8Array(compressed.buffer as ArrayBuffer, compressed.byteOffset, compressed.byteLength), false)
            }
            if (final) this.ondata(null, FINAL_EMPTY_BLOCK, true)
        } catch (error) {
            this.ondata(error as FlateError, new Uint8Array(0), final)
        }
    }
}
