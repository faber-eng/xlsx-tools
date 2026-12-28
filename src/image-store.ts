import { Cipher, createHash, Hash } from 'crypto'
import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable } from 'stream'
import { promisify } from 'util'
import { removeFolder } from './file-output'
import { ImageHeaderError, ImageHeaderParser, ImageInfo, ImageType } from './image-header'
import { ImageError, ImageSource, ResolvedImageOptions } from './image-types'
import { SpoolCipher } from './spool-cipher'

const readAsync = promisify(fs.read)
const BLOCK_SIZE = 64 * 1024
const SMALL_FILE_BYTES = 1024 * 1024
const MAX_CACHED_KEY_LENGTH = 65536
const MAX_CACHED_KEY_TOTAL = 4 * 1024 * 1024
const DATA_URI = /^data:/i
const DATA_URI_HEAD = /^data:([^,]*),/i
const SKIPPED = -1

function decodeDataUri(uri: string, maxImageBytes: number, where: string): Uint8Array {
    const head = DATA_URI_HEAD.exec(uri.length > 512 ? uri.slice(0, 512) : uri)
    if (!head) throw new ImageError('BAD_IMAGE', `${where}: the data URI has no comma`)
    if (!head[1].toLowerCase().endsWith(';base64')) throw new ImageError('BAD_IMAGE', `${where}: the data URI must use base64`)
    const payloadLength = uri.length - head[0].length
    const maxEncodedLength = Math.ceil(maxImageBytes / 3) * 4 + 4
    if (payloadLength > maxEncodedLength) {
        throw new ImageError('IMAGE_TOO_LARGE', `${where}: the data URI is longer than the limit of ${maxImageBytes} bytes (maxImageBytes)`)
    }
    return Buffer.from(uri.slice(head[0].length), 'base64')
}

async function stopSource(source: AsyncIterable<Uint8Array>, chunks: AsyncIterator<Uint8Array>): Promise<void> {
    try {
        if (source instanceof Readable) source.destroy()
        await chunks.return?.()
    } catch {}
}

function isAsyncIterable(value: unknown): value is AsyncIterable<Uint8Array> {
    return typeof value === 'object' && value !== null && typeof (value as AsyncIterable<Uint8Array>)[Symbol.asyncIterator] === 'function'
}

/**
 * Keeps the bytes of the different images of one workbook in one temporary file, and keeps only small tables in memory.
 * An image that is already in the file is not written again.
 */
export class ImageStore {
    skipped = 0
    placements = 0
    attempts = 0
    private directory: string | undefined
    private descriptor: number | undefined
    private end = 0
    private totalBytes = 0
    private readonly offsets: number[] = []
    private readonly lengths: number[] = []
    private readonly types: ImageType[] = []
    private readonly widths: number[] = []
    private readonly heights: number[] = []
    private readonly starts: Buffer[] = []
    private readonly digests = new Map<string, number>()
    private readonly objectCache = new WeakMap<object, number>()
    private readonly stringCache = new Map<string, number>()
    private stringCacheLength = 0
    private readonly htmlSources = new Map<string, number>()
    private htmlSourcesLength = 0
    private stopped = false
    private endWait: (() => void) | undefined

    /** With `cipher`, the temporary file holds encrypted bytes. */
    constructor(readonly options: ResolvedImageOptions, private readonly checkEntries: (mediaCount: number) => void, readonly cipher?: SpoolCipher) {}

    get count(): number {
        return this.offsets.length
    }

    get spoolEnd(): number {
        return this.end
    }

    typeOf(index: number): ImageType {
        return this.types[index]
    }

    widthOf(index: number): number {
        return this.widths[index]
    }

    heightOf(index: number): number {
        return this.heights[index]
    }

    /** Stops all reads. A write that is waiting for a source fails at the next chunk, and nothing opens a file again. */
    cancel(): void {
        this.stopped = true
        this.endWait?.()
    }

    /** Waits for code of the user. The wait also ends when the writer stops, because that code can wait for ever. */
    whileActive<T>(wait: T | PromiseLike<T>): Promise<T> {
        return new Promise<T>((resolve, reject) => {
            this.endWait = () => reject(new Error('The writer is closed'))
            // The handlers come first. The code of the user can stop the writer and then fail, and that error must not stop the process.
            Promise.resolve(wait).then(resolve, reject)
            if (this.stopped) this.endWait()
        }).finally(() => { this.endWait = undefined })
    }

    assertActive(): void {
        if (this.stopped) throw new Error('The writer is closed')
    }

    workDirectory(): string {
        this.assertActive()
        if (this.directory === undefined) {
            this.directory = fs.mkdtempSync(path.join(this.options.tempDir ?? os.tmpdir(), 'xlsx-tools-images-'))
        }
        return this.directory
    }

    countAttempt(): void {
        if (this.attempts >= this.options.maxImages) {
            throw new ImageError('TOO_MANY_IMAGES', `The workbook has more than ${this.options.maxImages} images. This is the maxImages limit.`)
        }
        this.attempts++
    }

    /** The media index of an HTML `src` that `resolveImage` gave before, `SKIPPED` for a skip, or `undefined` for a new `src`. */
    cachedHtmlSource(src: string): number | undefined {
        return this.htmlSources.get(src)
    }

    rememberHtmlSource(src: string, media: number | undefined): void {
        if (src.length > MAX_CACHED_KEY_LENGTH || this.htmlSourcesLength + src.length > MAX_CACHED_KEY_TOTAL) return
        if (this.htmlSources.size >= this.options.maxImageFiles) return
        this.htmlSources.set(src, media ?? SKIPPED)
        this.htmlSourcesLength += src.length
    }

    static isSkipped(cached: number): boolean {
        return cached === SKIPPED
    }

    cached(source: ImageSource): number | undefined {
        if (typeof source === 'string') return this.stringCache.get(source)
        if (source instanceof Uint8Array) return this.objectCache.get(source)
        return undefined
    }

    async resolve(source: ImageSource, where: string): Promise<number> {
        const index = await this.ingestSource(source, where)
        if (typeof source === 'string') {
            if (source.length <= MAX_CACHED_KEY_LENGTH && this.stringCacheLength + source.length <= MAX_CACHED_KEY_TOTAL) {
                this.stringCache.set(source, index)
                this.stringCacheLength += source.length
            }
        } else if (source instanceof Uint8Array) {
            this.objectCache.set(source, index)
        }
        return index
    }

    readBlock(index: number, offset: number, target: Uint8Array): number {
        const wanted = Math.min(target.length, this.lengths[index] - offset)
        if (wanted <= 0 || this.descriptor === undefined) return 0
        const read = fs.readSync(this.descriptor, target, 0, wanted, this.offsets[index] + offset)
        if (this.cipher !== undefined) target.set(this.cipher.cipherAt(this.starts[index], offset).update(target.subarray(0, read)))
        return read
    }

    lengthOf(index: number): number {
        return this.lengths[index]
    }

    openSpool(): number {
        this.assertActive()
        if (this.descriptor === undefined) {
            this.descriptor = fs.openSync(path.join(this.workDirectory(), 'media'), 'wx+', 0o600)
        }
        return this.descriptor
    }

    writeSpool(chunk: Uint8Array, position: number): void {
        this.assertActive()
        const descriptor = this.openSpool()
        let offset = 0
        while (offset < chunk.length) {
            offset += fs.writeSync(descriptor, chunk, offset, chunk.length - offset, position + offset)
        }
    }

    register(digest: string, startPosition: number, length: number, info: ImageInfo, start: Buffer | undefined): number {
        this.assertActive()
        const existing = this.digests.get(digest)
        if (existing !== undefined) return existing
        const options = this.options
        if (this.offsets.length + 1 > options.maxImageFiles) {
            throw new ImageError('TOO_MANY_IMAGE_FILES', `The workbook has more than ${options.maxImageFiles} different images. This is the maxImageFiles limit.`)
        }
        if (this.totalBytes + length > options.maxImageTotalBytes) {
            throw new ImageError('IMAGE_TOTAL_TOO_LARGE', `The different images have more than ${options.maxImageTotalBytes} bytes. This is the maxImageTotalBytes limit.`)
        }
        this.checkEntries(this.offsets.length + 1)
        this.totalBytes += length
        this.offsets.push(startPosition)
        this.lengths.push(length)
        this.types.push(info.type)
        this.widths.push(info.width)
        this.heights.push(info.height)
        if (start !== undefined) this.starts.push(start)
        this.end = startPosition + length
        const index = this.offsets.length - 1
        this.digests.set(digest, index)
        return index
    }

    dispose(): void {
        this.stopped = true
        if (this.descriptor !== undefined) {
            try {
                fs.closeSync(this.descriptor)
            } catch {}
            this.descriptor = undefined
        }
        if (this.directory !== undefined) {
            removeFolder(this.directory)
            this.directory = undefined
        }
    }

    private async ingestSource(source: ImageSource, where: string): Promise<number> {
        const ingest = new Ingest(this, where)
        if (source instanceof Uint8Array) {
            ingest.push(source)
        } else if (typeof source === 'string') {
            if (DATA_URI.test(source)) ingest.push(decodeDataUri(source, this.options.maxImageBytes, where))
            else await this.readFile(source, ingest, where)
        } else if (isAsyncIterable(source)) {
            const chunks = source[Symbol.asyncIterator]()
            let complete = false
            try {
                for (;;) {
                    const { done, value } = await this.whileActive(chunks.next())
                    if (done) break
                    if (!(value instanceof Uint8Array)) throw new ImageError('IMAGE_SOURCE', `${where}: the image stream gave a value that is not bytes`)
                    ingest.push(value)
                }
                complete = true
            } catch (error) {
                this.assertActive()
                if (error instanceof ImageError) throw error
                throw new ImageError('IMAGE_SOURCE', `${where}: the image stream failed: ${(error as Error).message}`, error)
            } finally {
                if (!complete) {
                    const end = stopSource(source, chunks)
                    if (!this.stopped) await end
                }
            }
        } else {
            throw new ImageError('IMAGE_SOURCE', `${where}: the image source must be bytes, a file path, a data URI or a stream`)
        }
        return ingest.finish()
    }

    private async readFile(file: string, ingest: Ingest, where: string): Promise<void> {
        let descriptor: number | undefined
        try {
            descriptor = fs.openSync(file, 'r')
            const stat = fs.fstatSync(descriptor)
            if (stat.size > this.options.maxImageBytes) {
                throw new ImageError('IMAGE_TOO_LARGE', `${where}: the file is ${stat.size} bytes. The limit is ${this.options.maxImageBytes} bytes (maxImageBytes).`)
            }
            if (stat.isFile() && stat.size > 0 && stat.size <= SMALL_FILE_BYTES) {
                const capacity = Math.min(stat.size, this.options.maxImageBytes) + 1
                const small = Buffer.allocUnsafe(capacity)
                let filled = 0
                while (filled < capacity) {
                    const bytesRead = fs.readSync(descriptor, small, filled, capacity - filled, null)
                    if (bytesRead === 0) break
                    filled += bytesRead
                }
                ingest.push(small.subarray(0, filled))
                if (filled < capacity) return
            }
            const block = Buffer.allocUnsafe(BLOCK_SIZE)
            for (;;) {
                const { bytesRead } = await readAsync(descriptor, block, 0, BLOCK_SIZE, null)
                if (bytesRead === 0) break
                ingest.push(block.subarray(0, bytesRead))
            }
        } catch (error) {
            this.assertActive()
            if (error instanceof ImageError) throw error
            throw new ImageError('IMAGE_SOURCE', `${where}: cannot read the image file "${file}": ${(error as Error).message}`, error)
        } finally {
            if (descriptor !== undefined) {
                try {
                    fs.closeSync(descriptor)
                } catch {}
            }
        }
    }
}

class Ingest {
    private readonly hash: Hash = createHash('sha256')
    private readonly parser = new ImageHeaderParser()
    private readonly startPosition: number
    private length = 0
    private readonly start: Buffer | undefined
    private readonly encryption: Cipher | undefined

    constructor(private readonly store: ImageStore, private readonly where: string) {
        store.openSpool()
        this.startPosition = store.spoolEnd
        this.start = store.cipher?.newStart()
        if (this.start !== undefined) this.encryption = store.cipher?.cipherAt(this.start, 0)
    }

    push(chunk: Uint8Array): void {
        if (chunk.length === 0) return
        this.length += chunk.length
        const limit = this.store.options.maxImageBytes
        if (this.length > limit) {
            throw new ImageError('IMAGE_TOO_LARGE', `${this.where}: the image is more than ${limit} bytes. This is the maxImageBytes limit.`)
        }
        this.hash.update(chunk)
        try {
            this.parser.push(chunk)
        } catch (error) {
            throw this.headerError(error)
        }
        const stored = this.encryption === undefined ? chunk : this.encryption.update(chunk)
        this.store.writeSpool(stored, this.startPosition + this.length - chunk.length)
    }

    finish(): number {
        let info: ImageInfo
        try {
            info = this.parser.finish()
        } catch (error) {
            throw this.headerError(error)
        }
        return this.store.register(this.hash.digest('base64'), this.startPosition, this.length, info, this.start)
    }

    private headerError(error: unknown): Error {
        if (error instanceof ImageHeaderError) return new ImageError(error.code, `${this.where}: ${error.message}`, error)
        return error as Error
    }
}
