import * as fs from 'fs'
import { XlsxReadError } from './xlsx-read-error'

export const READ_BLOCK_BYTES = 65536

/** Thrown by `readInto` when the file is shorter than the range. The compound file reader adds the sector. */
export class ShortReadError extends Error {}

export interface RandomAccess {
    readonly size: number
    /** Fills target[0, length) from position. Throws `ShortReadError` when the file is shorter. */
    readInto(target: Buffer, length: number, position: number): Promise<void>
    /** A view without a copy when the source is a Buffer. Otherwise undefined. */
    view(position: number, length: number): Buffer | undefined
    close(): Promise<void>
}

function closedError(): XlsxReadError {
    return new XlsxReadError('CLOSED', 'The workbook is closed')
}

/** One file handle for all reads. `close` waits for the reads in flight and then closes the handle. */
export class FileRandomAccess implements RandomAccess {
    private readonly pending = new Set<Promise<void>>()
    private closing: Promise<void> | undefined

    private constructor(private readonly handle: fs.promises.FileHandle, readonly size: number) {}

    static async open(path: string, size: number): Promise<FileRandomAccess> {
        try {
            return new FileRandomAccess(await fs.promises.open(path, 'r'), size)
        } catch (error) {
            throw new XlsxReadError('IO', `Cannot read ${path}: ${(error as Error).message}`, error)
        }
    }

    async readInto(target: Buffer, length: number, position: number): Promise<void> {
        if (this.closing !== undefined) throw closedError()
        const read = this.fill(target, length, position)
        this.pending.add(read)
        try {
            await read
        } finally {
            this.pending.delete(read)
        }
    }

    view(_position: number, _length: number): Buffer | undefined {
        return undefined
    }

    close(): Promise<void> {
        if (this.closing === undefined) {
            this.closing = (async () => {
                await Promise.allSettled([...this.pending])
                await this.handle.close()
            })()
        }
        return this.closing
    }

    private async fill(target: Buffer, length: number, position: number): Promise<void> {
        let filled = 0
        while (filled < length) {
            const { bytesRead } = await this.handle.read(target, filled, length - filled, position + filled)
            if (bytesRead === 0) throw new ShortReadError()
            filled += bytesRead
        }
    }
}

export class BufferRandomAccess implements RandomAccess {
    readonly size: number
    private closed = false

    constructor(private readonly buffer: Buffer) {
        this.size = buffer.length
    }

    async readInto(target: Buffer, length: number, position: number): Promise<void> {
        if (this.closed) throw closedError()
        if (position + length > this.size) throw new ShortReadError()
        this.buffer.copy(target, 0, position, position + length)
    }

    view(position: number, length: number): Buffer | undefined {
        if (this.closed) throw closedError()
        if (position + length > this.size) throw new ShortReadError()
        return this.buffer.subarray(position, position + length)
    }

    async close(): Promise<void> {
        this.closed = true
    }
}
