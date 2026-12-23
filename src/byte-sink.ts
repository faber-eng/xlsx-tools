import * as fs from 'fs'
import { Writable, finished } from 'stream'
import { absolutePath } from './absolute-path'

function removeFileIfPresent(path: string): void {
    try {
        fs.unlinkSync(path)
    } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
    }
}

export interface ByteSink {
    write(chunk: Uint8Array): void
    flushed(): Promise<void>
    close(): Promise<void>
    abort(error?: Error): Promise<void>
}

export class WritableSink implements ByteSink {
    private needsDrain = false
    private failure: Error | undefined
    private closed = false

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
                this.writable.off('drain', onDrain)
                this.writable.off('error', onError)
                this.writable.off('close', onClose)
            }
            const onDrain = () => { cleanUp(); this.needsDrain = false; resolve() }
            const onError = (error: Error) => { cleanUp(); reject(error) }
            const onClose = () => { cleanUp(); reject(this.failure ?? new Error('The output closed before the export was complete')) }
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
                this.release()
                if (error) reject(error)
                else resolve()
            })
            this.writable.end()
        })
    }

    abort(error?: Error): Promise<void> {
        if (this.closed || this.writable.destroyed) {
            this.release()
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

export class FileStreamSink extends WritableSink {
    private readonly path: string

    constructor(path: string) {
        const file = absolutePath(path)
        super(fs.createWriteStream(file))
        this.path = file
    }

    async abort(error?: Error): Promise<void> {
        await super.abort(error)
        removeFileIfPresent(this.path)
    }
}

export class SyncFileSink implements ByteSink {
    private readonly path: string
    private descriptor: number | undefined

    constructor(path: string) {
        this.path = absolutePath(path)
        this.descriptor = fs.openSync(this.path, 'w')
    }

    write(chunk: Uint8Array): void {
        if (this.descriptor === undefined) throw new Error('The output file is closed')
        let offset = 0
        while (offset < chunk.length) {
            offset += fs.writeSync(this.descriptor, chunk, offset, chunk.length - offset)
        }
    }

    flushed(): Promise<void> {
        return Promise.resolve()
    }

    close(): Promise<void> {
        this.closeDescriptor()
        return Promise.resolve()
    }

    abort(): Promise<void> {
        this.closeDescriptor()
        removeFileIfPresent(this.path)
        return Promise.resolve()
    }

    private closeDescriptor(): void {
        if (this.descriptor === undefined) return
        fs.closeSync(this.descriptor)
        this.descriptor = undefined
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
