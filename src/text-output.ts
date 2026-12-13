import { Writable } from 'stream'
import { ByteSink, FileStreamSink, WritableSink } from './byte-sink'

export const TEXT_FLUSH_CHARS = 65536

/**
 * Writes text to a file path or a `Writable`. The text waits in one string of about 64 KiB.
 * The caller must `await flush()` after each row when `full` is true: it waits for `drain` when the destination is slow.
 * The destination opens at the first write, so a failed input does not replace an existing output file.
 */
export class TextOutput {
    private sink: ByteSink | undefined
    private pending = ''

    constructor(private readonly destination: string | Writable) {}

    write(text: string): void {
        this.pending += text
    }

    get full(): boolean {
        return this.pending.length >= TEXT_FLUSH_CHARS
    }

    async close(): Promise<void> {
        await this.flush()
        await this.open().close()
    }

    async abort(error?: Error): Promise<void> {
        this.pending = ''
        if (this.sink === undefined && typeof this.destination === 'string') return
        await this.open().abort(error)
    }

    async flush(): Promise<void> {
        if (this.pending.length === 0) return
        const sink = this.open()
        const bytes = Buffer.from(this.pending, 'utf8')
        this.pending = ''
        sink.write(bytes)
        await sink.flushed()
    }

    private open(): ByteSink {
        if (this.sink === undefined) {
            this.sink = typeof this.destination === 'string' ? new FileStreamSink(this.destination) : new WritableSink(this.destination)
        }
        return this.sink
    }
}

export function assertDestination(destination: unknown): asserts destination is string | Writable {
    const isWritable = typeof destination === 'object' && destination !== null && typeof (destination as Writable).write === 'function'
    if (typeof destination !== 'string' && !isWritable) throw new TypeError('The destination must be a file path or a Writable stream')
}
