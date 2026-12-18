import * as zlib from 'zlib'
import { MAX_ZIP32_BYTES, WorkbookLimitError } from './workbook-limits'
import { ZipEntryStream } from './zip-writer'

const DEFLATE_METHOD = 8
const COMPRESSION_LEVEL = 6
const FINAL_EMPTY_BLOCK = new Uint8Array([3, 0])
const OUTPUT_CHUNK_BYTES = 64 * 1024
const NO_BYTES = new Uint8Array(0)
const STOPPED_MESSAGE = 'The export stopped before the zip entry was complete'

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

    get queuedBytes(): number {
        return 0
    }

    idle(): Promise<void> {
        return Promise.resolve()
    }

    drained(_limit: number): Promise<void> {
        return Promise.resolve()
    }

    finished(): Promise<void> {
        return Promise.resolve()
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

interface Waiter {
    needsFinish: boolean
    limit: number | undefined
    resolve: () => void
    reject: (error: Error) => void
}

/**
 * A zip entry that compresses in one zlib stream, off the main thread. `push` queues the chunk and returns at once. Only one
 * chunk is in the stream at a time. `idle()` resolves when the stream has taken all queued chunks, so the caller can wait for
 * back pressure and then reuse the chunk buffer. `drained(limit)` resolves when at most `limit` uncompressed bytes wait in the
 * queue or in the stream, so the caller can build the next chunk while zlib works and still bound the memory. `finished()`
 * resolves after the last byte went to the zip.
 */
export class BackgroundZipDeflate extends ZipEntryStream {
    private readonly maxSize: number
    private stream: zlib.DeflateRaw | undefined
    private queue: { chunk: Uint8Array, final: boolean }[] = []
    private busy = false
    private queued = 0
    private completed = false
    private stopped = false
    private failure: Error | undefined
    private waiters: Waiter[] = []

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

    /** The uncompressed bytes in the queue and in the stream. */
    get queuedBytes(): number {
        return this.queued
    }

    idle(): Promise<void> {
        return this.wait(false, undefined)
    }

    drained(limit: number): Promise<void> {
        return this.wait(false, limit)
    }

    finished(): Promise<void> {
        return this.wait(true, undefined)
    }

    terminate(): void {
        if (this.stopped) return
        this.stopped = true
        this.queue = []
        this.queued = 0
        this.stream?.destroy()
        this.settle()
    }

    protected createStream(): zlib.DeflateRaw {
        return zlib.createDeflateRaw({ level: this.level, chunkSize: OUTPUT_CHUNK_BYTES })
    }

    protected process(chunk: Uint8Array, final: boolean): void {
        if (this.stopped) return
        this.queued += chunk.length
        this.queue.push({ chunk, final })
        this.pump()
    }

    private wait(needsFinish: boolean, limit: number | undefined): Promise<void> {
        if (this.isSettled(needsFinish, limit)) return this.outcome()
        return new Promise((resolve, reject) => { this.waiters.push({ needsFinish, limit, resolve, reject }) })
    }

    private isSettled(needsFinish: boolean, limit: number | undefined): boolean {
        if (this.stopped || this.failure) return true
        if (needsFinish) return this.completed
        if (limit !== undefined) return this.queued <= limit
        return !this.busy && this.queue.length === 0
    }

    private outcome(): Promise<void> {
        if (this.failure) return Promise.reject(this.failure)
        if (this.stopped) return Promise.reject(new Error(STOPPED_MESSAGE))
        return Promise.resolve()
    }

    private settle(): void {
        const waiters = this.waiters
        this.waiters = []
        for (let index = 0; index < waiters.length; index++) {
            const waiter = waiters[index]
            if (!this.isSettled(waiter.needsFinish, waiter.limit)) this.waiters.push(waiter)
            else if (this.failure) waiter.reject(this.failure)
            else if (this.stopped) waiter.reject(new Error(STOPPED_MESSAGE))
            else waiter.resolve()
        }
    }

    private open(): zlib.DeflateRaw {
        if (this.stream) return this.stream
        const stream = this.createStream()
        stream.on('data', (data: Buffer) => {
            if (!this.stopped) this.ondata!(null, new Uint8Array(data.buffer as ArrayBuffer, data.byteOffset, data.byteLength), false)
        })
        stream.on('error', (error: Error) => this.fail(error))
        this.stream = stream
        return stream
    }

    private pump(): void {
        if (this.busy || this.stopped || this.queue.length === 0) return
        const { chunk, final } = this.queue.shift()!
        this.busy = true
        try {
            const stream = this.open()
            if (final) stream.once('end', () => this.complete())
            const taken = (error?: Error | null) => {
                if (error) return this.fail(error)
                if (this.stopped) return
                if (final) stream.end()
                this.queued -= chunk.length
                this.busy = false
                this.pump()
                this.settle()
            }
            if (chunk.length > 0) stream.write(chunk, taken)
            else taken()
        } catch (error) {
            this.fail(error as Error)
        }
    }

    private complete(): void {
        if (this.stopped) return
        this.completed = true
        this.ondata!(null, NO_BYTES, true)
        this.settle()
    }

    private fail(error: Error): void {
        if (this.stopped) return
        this.failure = error
        this.stopped = true
        this.queue = []
        this.queued = 0
        this.stream?.destroy()
        this.settle()
        this.ondata!(error, NO_BYTES, false)
    }
}
