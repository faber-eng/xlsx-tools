import { Writable, finished } from 'stream'
import type { SpoolCipher } from './spool-cipher'

export interface ByteSink {
    write(chunk: Uint8Array): void
    flushed(): Promise<void>
    close(): Promise<void>
    abort(error?: Error): Promise<void>
    /** Only on a sink that holds no chunk after it wrote it. It waits until all chunks are written, so the caller can use its buffer again. */
    settled?(): Promise<void>
    /** Only on a sink that encrypts. The other temporary files of the same export use it. */
    readonly spoolCipher?: SpoolCipher
    /**
     * Only on a sink for a file path. A second `abort` of the writer then waits for the first one, so the temporary file is gone after each of them.
     * For a stream it must not wait: the stream of the user can wait for `abort` in its own `_destroy`, and the first one waits for the stream.
     */
    readonly isPath?: boolean
}

export class WritableSink implements ByteSink {
    private needsDrain = false
    private failure: Error | undefined
    private closed = false
    private endWait: ((reason: Error) => void) | undefined

    private readonly onError = (error: Error) => { this.failure = error }
    private readonly onClose = () => { this.closed = true }
    private readonly onDrain = () => { this.needsDrain = false }

    constructor(private readonly writable: Writable) {
        writable.on('error', this.onError)
        writable.on('close', this.onClose)
        writable.on('drain', this.onDrain)
    }

    private release(): void {
        this.writable.off('error', this.onError)
        this.writable.off('close', this.onClose)
        this.writable.off('drain', this.onDrain)
    }

    private get waitsForDrain(): boolean {
        const reported = this.writable.writableNeedDrain
        return typeof reported === 'boolean' ? reported : this.needsDrain
    }

    private get unusableReason(): Error | undefined {
        if (this.failure) return this.failure
        if (this.closed) return new Error('The output closed before the export was complete')
        if (this.writable.destroyed) return this.writable.errored ?? new Error('The output closed before the export was complete')
        return undefined
    }

    write(chunk: Uint8Array): void {
        const reason = this.unusableReason
        if (reason) throw reason
        if (!this.writable.write(chunk)) this.needsDrain = true
    }

    flushed(): Promise<void> {
        const reason = this.unusableReason
        if (reason) return Promise.reject(reason)
        if (!this.waitsForDrain) return Promise.resolve()
        return new Promise((resolve, reject) => {
            const cleanUp = () => {
                this.endWait = undefined
                this.writable.off('drain', onDrain)
                this.writable.off('error', onError)
                this.writable.off('close', onClose)
            }
            const onDrain = () => { cleanUp(); this.needsDrain = false; resolve() }
            const onError = (error: Error) => { cleanUp(); reject(error) }
            const onClose = () => { cleanUp(); reject(this.failure ?? new Error('The output closed before the export was complete')) }
            this.endWait = reason => { cleanUp(); reject(reason) }
            this.writable.on('drain', onDrain)
            this.writable.on('error', onError)
            this.writable.on('close', onClose)
        })
    }

    close(): Promise<void> {
        if (this.failure) return Promise.reject(this.failure)
        return new Promise((resolve, reject) => {
            const stopWatching = finished(this.writable, error => {
                stopWatching()
                this.endWait = undefined
                this.release()
                if (error) reject(error)
                else resolve()
            })
            this.endWait = reason => { stopWatching(); this.endWait = undefined; reject(reason) }
            this.writable.end()
        })
    }

    abort(error?: Error): Promise<void> {
        if (this.closed || this.writable.destroyed) {
            if (this.closed) {
                this.release()
            } else {
                // The stream can still send its error. An error event without a listener stops the process.
                this.writable.once('close', () => this.release())
            }
            this.endWait?.(error ?? this.unusableReason ?? new Error('The export stopped before it was complete'))
            return Promise.resolve()
        }
        return new Promise(resolve => {
            const stopWatching = finished(this.writable, () => {
                stopWatching()
                this.release()
                resolve()
            })
            this.writable.destroy(error ?? new Error('The export stopped before it was complete'))
        })
    }
}

export class BufferSink implements ByteSink {
    private chunks: Uint8Array[] = []

    write(chunk: Uint8Array): void {
        this.chunks.push(chunk)
    }

    flushed(): Promise<void> {
        return Promise.resolve()
    }

    close(): Promise<void> {
        return Promise.resolve()
    }

    abort(): Promise<void> {
        this.chunks = []
        return Promise.resolve()
    }

    toBuffer(): Buffer {
        return Buffer.concat(this.chunks)
    }
}
