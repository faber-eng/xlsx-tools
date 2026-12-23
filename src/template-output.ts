import { ByteSink } from './byte-sink'
import { mentionLeftover } from './file-output'
import { BackgroundZipDeflate, NativeZipDeflate } from './native-deflate'
import { MAX_ZIP32_BYTES } from './workbook-limits'
import { RawZipEntry, ZipWriter, copyRawEntry, utf8Bytes } from './zip-writer'
import { RawReader, StreamRegistry, ZipArchive, ZipEntry } from './zip-reader'

const PENDING_FLUSH_CHARS = 64 * 1024
const MAX_QUEUED_BYTES = 128 * 1024

type DeflateEntry = NativeZipDeflate | BackgroundZipDeflate

/** One zip entry that the template writer compresses. Text goes in, waits for the output after about 64 KiB, and the entry ends with `end`. */
export class EntryOutput {
    private pending = ''

    constructor(private readonly owner: TemplateOutput, private readonly entry: DeflateEntry) {}

    append(text: string): void {
        this.pending += text
    }

    get pendingLength(): number {
        return this.pending.length
    }

    /** Sends the pending text when it is large, or when `force` is true, and waits for the compression and the output. */
    async flush(force = false): Promise<void> {
        if (this.pending.length >= PENDING_FLUSH_CHARS || (force && this.pending.length > 0)) {
            const bytes = utf8Bytes(this.pending)
            this.pending = ''
            this.entry.push(bytes, false)
        }
        await this.owner.settle(this.entry, MAX_QUEUED_BYTES)
    }

    async write(text: string): Promise<void> {
        this.pending += text
        await this.flush(false)
    }

    async writeBytes(bytes: Uint8Array): Promise<void> {
        if (this.pending.length > 0) await this.flush(true)
        this.entry.push(bytes, false)
        await this.owner.settle(this.entry, MAX_QUEUED_BYTES)
    }

    async end(): Promise<void> {
        if (this.pending.length > 0) {
            this.entry.push(utf8Bytes(this.pending), false)
            this.pending = ''
        }
        this.entry.push(new Uint8Array(0), true)
        await this.owner.finishEntry(this.entry)
    }
}

/** The zip file that the template writer makes: raw copies, rewritten parts and the sheet. It waits for the sink after each step. */
export class TemplateOutput {
    private readonly zip: ZipWriter
    private failure: Error | undefined
    private finished = false
    private rawReader: Promise<RawReader> | undefined

    constructor(private readonly sink: ByteSink, private readonly background: boolean) {
        this.zip = new ZipWriter((error, chunk) => {
            if (this.failure !== undefined) return
            if (error) {
                this.failure = error
                return
            }
            try {
                sink.write(chunk)
            } catch (writeError) {
                this.failure = writeError as Error
                this.zip.terminate()
            }
        })
    }

    throwFailure(): void {
        if (this.failure !== undefined) throw this.failure
        if (this.zip.failure !== undefined) throw this.zip.failure
    }

    async settle(entry: DeflateEntry | undefined, limit?: number): Promise<void> {
        this.throwFailure()
        if (entry !== undefined) {
            try {
                await (limit === undefined ? entry.idle() : entry.drained(limit))
            } catch (error) {
                throw this.failure ?? error
            }
        }
        this.throwFailure()
        await this.sink.flushed()
        this.throwFailure()
    }

    async finishEntry(entry: DeflateEntry): Promise<void> {
        this.throwFailure()
        try {
            await entry.finished()
        } catch (error) {
            throw this.failure ?? error
        }
        await this.settle(undefined)
    }

    beginEntry(name: string, large: boolean): EntryOutput {
        const entry: DeflateEntry = large && this.background ? new BackgroundZipDeflate(name, undefined, MAX_ZIP32_BYTES) : new NativeZipDeflate(name, undefined, MAX_ZIP32_BYTES)
        this.zip.add(entry)
        this.throwFailure()
        return new EntryOutput(this, entry)
    }

    async copyRaw(archive: ZipArchive, entry: ZipEntry, registry: StreamRegistry): Promise<void> {
        const raw = new RawZipEntry(entry.name, entry.method, entry.crc, entry.size, entry.compressedSize)
        this.throwFailure()
        this.rawReader ??= archive.source.openReader()
        await copyRawEntry(this.zip, raw, archive.rawChunks(entry, registry, await this.rawReader), () => this.settle(undefined))
        this.throwFailure()
    }

    async finish(): Promise<void> {
        try {
            this.zip.end()
            this.throwFailure()
            await this.closeRawReader()
            await this.sink.close()
        } catch (error) {
            await this.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
            throw error
        }
        this.finished = true
    }

    async abort(error: Error | undefined): Promise<void> {
        if (this.finished) return
        this.finished = true
        this.failure ??= error ?? new Error('The export was aborted')
        this.zip.terminate()
        try {
            await this.sink.abort(error)
        } finally {
            await this.closeRawReader().catch(() => {})
        }
    }

    private async closeRawReader(): Promise<void> {
        const opening = this.rawReader
        this.rawReader = undefined
        if (opening !== undefined) await (await opening).close()
    }
}
