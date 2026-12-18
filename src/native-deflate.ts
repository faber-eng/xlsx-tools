import * as zlib from 'zlib'
import { MAX_ZIP32_BYTES, WorkbookLimitError } from './workbook-limits'
import { ZipEntryStream } from './zip-writer'

const DEFLATE_METHOD = 8
const COMPRESSION_LEVEL = 6
const FINAL_EMPTY_BLOCK = new Uint8Array([3, 0])

/**
 * A zip entry that compresses with the zlib of the runtime.
 * Each chunk ends with a sync flush, so the chunks join into one valid deflate stream.
 */
export class NativeZipDeflate extends ZipEntryStream {
    private readonly maxSize: number

    constructor(filename: string, private readonly level = COMPRESSION_LEVEL, maxSize = MAX_ZIP32_BYTES) {
        super(filename)
        this.maxSize = Math.min(maxSize, MAX_ZIP32_BYTES - 1)
        this.compression = DEFLATE_METHOD
    }

    push(chunk: Uint8Array, final = false): void {
        if (this.size + chunk.length > this.maxSize) {
            throw new WorkbookLimitError(`The zip entry "${this.filename}" is more than ${this.maxSize} bytes. A zip file without Zip64 cannot hold it.`)
        }
        super.push(chunk, final)
    }

    protected process(chunk: Uint8Array, final: boolean): void {
        const ondata = this.ondata!
        try {
            if (chunk.length > 0) {
                const compressed = zlib.deflateRawSync(chunk, { level: this.level, finishFlush: zlib.constants.Z_SYNC_FLUSH })
                ondata(null, new Uint8Array(compressed.buffer as ArrayBuffer, compressed.byteOffset, compressed.byteLength), false)
            }
            if (final) ondata(null, FINAL_EMPTY_BLOCK, true)
        } catch (error) {
            ondata(error as Error, new Uint8Array(0), final)
        }
    }
}
