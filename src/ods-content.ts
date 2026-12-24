import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { CONTENT_PART } from './ods-index'
import { FileRandomAccess } from './random-access'
import { rangeChunks } from './text-range'
import { removeTemporaryDirectory } from './workbook-source'
import { XlsxReadError } from './xlsx-read-error'
import { StreamRegistry, ZipArchive, ZipEntry } from './zip-reader'

/** Not part of the public API. It is mutable, so that a test can reach the temporary file with a small part. */
export const ODS_SPOOL = { minimumDroppedBytes: 67108864, maximumBytes: 4294967296 }

const TEMP_PREFIX = 'xlsx-tools-ods-'

interface Spool {
    readonly directory: string
    readonly access: FileRandomAccess
}

/**
 * Byte ranges of the inflated `content.xml`. A zip entry has no seek, so a range drops the bytes before it. When the dropped bytes of
 * all calls would pass 2 times the size of the part (64 MiB at least), it inflates the part one time to a temporary file.
 */
export class OdsRanges {
    private readonly archive: ZipArchive
    private dropped = 0
    private spool: Promise<Spool> | undefined

    constructor(archive: ZipArchive, private readonly entry: ZipEntry, private readonly registry: StreamRegistry) {
        this.archive = archive.withInflateBudget(undefined)
    }

    /** The bytes [start, end). The decision and the count are one step, so calls at the same time cannot all read from the zip. */
    blocks(start: number, end: number): AsyncGenerator<Buffer, void, undefined> {
        const allowed = Math.max(2 * this.entry.size, ODS_SPOOL.minimumDroppedBytes)
        if (this.spool === undefined && this.dropped + start <= allowed) {
            this.dropped += start
            return this.fromZip(start, end)
        }
        return this.fromSpool(start, end)
    }

    /** Call it after `registry.closed` is true. A write that runs stops at the next block. */
    async close(): Promise<void> {
        if (this.spool === undefined) return
        let spool: Spool
        try {
            spool = await this.spool
        } catch {
            return
        }
        await spool.access.close()
        await removeTemporaryDirectory(spool.directory)
    }

    private async *fromZip(start: number, end: number): AsyncGenerator<Buffer, void, undefined> {
        let position = 0
        for await (const block of this.archive.chunks(this.entry, this.registry)) {
            const first = Math.max(start - position, 0)
            const last = Math.min(end - position, block.length)
            position += block.length
            if (last > first) yield block.subarray(first, last)
            if (position >= end) return
        }
    }

    private async *fromSpool(start: number, end: number): AsyncGenerator<Buffer, void, undefined> {
        if (this.registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        if (this.entry.size > ODS_SPOOL.maximumBytes) {
            throw new XlsxReadError('LIMIT', `${CONTENT_PART} has ${this.entry.size} bytes. The reader can read many sheets only from a part of ${ODS_SPOOL.maximumBytes} bytes at most.`)
        }
        if (this.spool === undefined) {
            const writing = this.writeSpool()
            this.spool = writing
            writing.catch(() => { this.spool = undefined })
        }
        const { access } = await this.spool
        yield* rangeChunks(access, start, end, undefined, this.registry)
    }

    private async writeSpool(): Promise<Spool> {
        let directory: string | undefined
        try {
            directory = await fs.promises.mkdtemp(path.join(os.tmpdir(), TEMP_PREFIX))
            const file = path.join(directory, CONTENT_PART)
            const handle = await fs.promises.open(file, 'wx', 0o600)
            try {
                for await (const block of this.archive.chunks(this.entry, this.registry)) await writeAll(handle, block)
            } finally {
                await handle.close()
            }
            return { directory, access: await FileRandomAccess.open(file, this.entry.size) }
        } catch (error) {
            if (directory !== undefined) await removeTemporaryDirectory(directory)
            if (error instanceof XlsxReadError) throw error
            throw new XlsxReadError('IO', `Cannot write ${CONTENT_PART} to a temporary file: ${(error as Error).message}`, error)
        }
    }
}

async function writeAll(handle: fs.promises.FileHandle, block: Buffer): Promise<void> {
    let written = 0
    while (written < block.length) written += (await handle.write(block, written, block.length - written)).bytesWritten
}
