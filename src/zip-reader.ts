import { crc32 } from './crc32'
import * as fs from 'fs'
import { Readable, pipeline } from 'stream'
import * as zlib from 'zlib'
import { MAX_ZIP_ENTRIES } from './workbook-limits'
import { XlsxReadError } from './xlsx-read-error'

export const INFLATE_CHUNK_BYTES = 65536
const READ_BLOCK_BYTES = 262144
const OVERLAP_INDEX_RANGE = 2 ** Math.ceil(Math.log2(MAX_ZIP_ENTRIES + 1))
const EOCD_SIGNATURE = 0x06054b50
const ZIP64_LOCATOR_SIGNATURE = 0x07064b50
const ZIP64_EOCD_SIGNATURE = 0x06064b50
const CENTRAL_SIGNATURE = 0x02014b50
const LOCAL_SIGNATURE = 0x04034b50
const MAX_EOCD_SEARCH = 22 + 65535
const NOT_ZIP_MESSAGE = 'The file is not a zip file. An .xlsx file is a zip file.'

export interface ZipEntry {
    name: string
    method: number
    compressedSize: number
    size: number
    crc: number
    headerOffset: number
    encrypted: boolean
    zip64?: boolean
    invalidUtf8Name?: boolean
    /** Set by `validateForRawCopy`: the offset of the data, from the local header. */
    dataStart?: number
}

const STRICT_UTF8 = new TextDecoder('utf-8', { fatal: true })

function hasInvalidUtf8(bytes: Uint8Array): boolean {
    try {
        STRICT_UTF8.decode(bytes)
        return false
    } catch {
        return true
    }
}

function isAsciiLetter(code: number): boolean {
    return (code >= 65 && code <= 90) || (code >= 97 && code <= 122)
}

function refuseUnsafeName(name: string): void {
    const length = name.length
    let segmentStart = 0
    for (let index = 0; index <= length; index++) {
        const code = index < length ? name.charCodeAt(index) : 47
        if (code < 32 || code === 127 || code === 92) {
            throw new XlsxReadError('BAD_ZIP', `The zip entry name ${JSON.stringify(name)} has a backslash or a control character. A template cannot have this.`)
        }
        if (code !== 47) continue
        const segmentLength = index - segmentStart
        const isLast = index === length
        if (segmentLength === 0 && !(isLast && index > 0 && segmentStart === index)) {
            throw new XlsxReadError('BAD_ZIP', `The zip entry name ${JSON.stringify(name)} is an absolute name or has an empty part. A template cannot have this.`)
        }
        if (segmentLength === 2 && name.charCodeAt(segmentStart) === 46 && name.charCodeAt(segmentStart + 1) === 46) {
            throw new XlsxReadError('BAD_ZIP', `The zip entry name ${JSON.stringify(name)} has a ".." part. A template cannot have this.`)
        }
        if (segmentStart === 0 && segmentLength >= 2 && name.charCodeAt(1) === 58 && isAsciiLetter(name.charCodeAt(0))) {
            throw new XlsxReadError('BAD_ZIP', `The zip entry name ${JSON.stringify(name)} is an absolute name. A template cannot have this.`)
        }
        segmentStart = index + 1
    }
}

export interface ByteSource {
    readonly size: number
    read(position: number, length: number): Promise<Buffer>
    stream(start: number, endInclusive: number): Readable
    openReader(): Promise<RawReader>
    /** Only a source that holds an open handle or a key has it. */
    close?(): Promise<void>
}

/** Positioned reads on one open file for a raw copy. `read` returns a new buffer that the caller keeps. `close` waits for the read in flight. */
export interface RawReader {
    read(position: number, length: number): Promise<Buffer>
    close(): Promise<void>
}

class FileRawReader implements RawReader {
    private reading: Promise<unknown> = Promise.resolve()
    private closed = false

    constructor(private readonly handle: fs.promises.FileHandle) {}

    read(position: number, length: number): Promise<Buffer> {
        if (this.closed) return Promise.reject(new XlsxReadError('CLOSED', 'The workbook is closed'))
        const result = this.fill(position, length)
        this.reading = result.catch(() => {})
        return result
    }

    private async fill(position: number, length: number): Promise<Buffer> {
        const buffer = Buffer.allocUnsafe(length)
        let filled = 0
        while (filled < length) {
            const { bytesRead } = await this.handle.read(buffer, filled, length - filled, position + filled)
            if (bytesRead === 0) throw new XlsxReadError('BAD_ZIP', 'The file ends before the end of a zip entry')
            filled += bytesRead
        }
        return buffer
    }

    async close(): Promise<void> {
        if (this.closed) return
        this.closed = true
        await this.reading
        await this.handle.close()
    }
}

/** The streams that are open now. The owner sets `closed` and destroys them to stop all reads. */
export interface StreamRegistry {
    streams: Set<Readable>
    closed: boolean
}

export class FileByteSource implements ByteSource {
    private constructor(private readonly path: string, readonly size: number) {}

    static async open(path: string): Promise<FileByteSource> {
        try {
            const stat = await fs.promises.stat(path)
            if (!stat.isFile()) throw new XlsxReadError('IO', `${path} is not a file`)
            return new FileByteSource(path, stat.size)
        } catch (error) {
            if (error instanceof XlsxReadError) throw error
            throw new XlsxReadError('IO', `Cannot read ${path}: ${(error as Error).message}`, error)
        }
    }

    async read(position: number, length: number): Promise<Buffer> {
        const handle = await fs.promises.open(this.path, 'r')
        try {
            const buffer = Buffer.allocUnsafe(length)
            let filled = 0
            while (filled < length) {
                const { bytesRead } = await handle.read(buffer, filled, length - filled, position + filled)
                if (bytesRead === 0) throw new XlsxReadError('BAD_ZIP', 'The file ends before the end of a zip record')
                filled += bytesRead
            }
            return buffer
        } finally {
            await handle.close()
        }
    }

    stream(start: number, endInclusive: number): Readable {
        return fs.createReadStream(this.path, { start, end: endInclusive, highWaterMark: INFLATE_CHUNK_BYTES })
    }

    async openReader(): Promise<RawReader> {
        try {
            return new FileRawReader(await fs.promises.open(this.path, 'r'))
        } catch (error) {
            throw new XlsxReadError('IO', `Cannot read ${this.path}: ${(error as Error).message}`, error)
        }
    }
}

export class BufferByteSource implements ByteSource {
    readonly size: number

    constructor(private readonly buffer: Buffer) {
        this.size = buffer.length
    }

    async read(position: number, length: number): Promise<Buffer> {
        if (position + length > this.size) throw new XlsxReadError('BAD_ZIP', 'The file ends before the end of a zip record')
        return this.buffer.subarray(position, position + length)
    }

    stream(start: number, endInclusive: number): Readable {
        const buffer = this.buffer
        function* slices(): Generator<Buffer> {
            for (let position = start; position <= endInclusive; position += INFLATE_CHUNK_BYTES) {
                yield buffer.subarray(position, Math.min(position + INFLATE_CHUNK_BYTES, endInclusive + 1))
            }
        }
        return Readable.from(slices(), { objectMode: false })
    }

    async openReader(): Promise<RawReader> {
        const read = (position: number, length: number): Promise<Buffer> => this.read(position, length)
        return { read, close: () => Promise.resolve() }
    }
}

function encryptedEntry(entry: ZipEntry): XlsxReadError {
    return new XlsxReadError('ENCRYPTED', `The zip entry ${entry.name} is encrypted. The reader cannot open it, with or without a password.`)
}

function safeNumber(value: bigint, what: string): number {
    if (value > BigInt(Number.MAX_SAFE_INTEGER)) throw new XlsxReadError('BAD_ZIP', `The zip file has an invalid ${what}`)
    return Number(value)
}

interface DirectoryLocation {
    entryCount: number
    size: number
    offset: number
}

async function locateDirectory(source: ByteSource): Promise<DirectoryLocation> {
    const tailLength = Math.min(source.size, MAX_EOCD_SEARCH)
    const tailStart = source.size - tailLength
    const tail = await source.read(tailStart, tailLength)
    for (let index = tail.length - 22; index >= 0; index--) {
        if (tail.readUInt32LE(index) !== EOCD_SIGNATURE) continue
        const commentLength = tail.readUInt16LE(index + 20)
        if (index + 22 + commentLength > tail.length) continue
        let entryCount = tail.readUInt16LE(index + 10)
        let size = tail.readUInt32LE(index + 12)
        let offset = tail.readUInt32LE(index + 16)
        const eocdPosition = tailStart + index
        if (eocdPosition >= 20) {
            const locator = await source.read(eocdPosition - 20, 20)
            if (locator.readUInt32LE(0) === ZIP64_LOCATOR_SIGNATURE) {
                const zip64Position = safeNumber(locator.readBigUInt64LE(8), 'Zip64 offset')
                const record = await source.read(zip64Position, 56)
                if (record.readUInt32LE(0) !== ZIP64_EOCD_SIGNATURE) throw new XlsxReadError('BAD_ZIP', 'The Zip64 end record is not valid')
                entryCount = safeNumber(record.readBigUInt64LE(32), 'Zip64 entry count')
                size = safeNumber(record.readBigUInt64LE(40), 'Zip64 directory size')
                offset = safeNumber(record.readBigUInt64LE(48), 'Zip64 directory offset')
            }
        }
        return { entryCount, size, offset }
    }
    throw new XlsxReadError('NOT_ZIP', NOT_ZIP_MESSAGE)
}

function applyZip64Extra(extra: Buffer, entry: ZipEntry, needsSize: boolean, needsCompressed: boolean, needsOffset: boolean): void {
    let position = 0
    while (position + 4 <= extra.length) {
        const id = extra.readUInt16LE(position)
        const length = extra.readUInt16LE(position + 2)
        const dataStart = position + 4
        if (id === 1) {
            let cursor = dataStart
            const dataEnd = Math.min(dataStart + length, extra.length)
            if (needsSize && cursor + 8 <= dataEnd) {
                entry.size = safeNumber(extra.readBigUInt64LE(cursor), 'Zip64 size')
                cursor += 8
            }
            if (needsCompressed && cursor + 8 <= dataEnd) {
                entry.compressedSize = safeNumber(extra.readBigUInt64LE(cursor), 'Zip64 size')
                cursor += 8
            }
            if (needsOffset && cursor + 8 <= dataEnd) {
                entry.headerOffset = safeNumber(extra.readBigUInt64LE(cursor), 'Zip64 offset')
            }
            return
        }
        position = dataStart + length
    }
}

function closedPromise(stream: Readable): Promise<void> {
    return new Promise(resolve => { stream.once('close', () => resolve()) })
}

export class ZipArchive {
    private inflateBudget: { limit: number, remaining: number } | undefined

    private constructor(readonly source: ByteSource, private readonly entries: Map<string, ZipEntry>) {}

    /** A second view of the same zip directory with its own inflate budget. Writers that fill one template at the same time each use one. */
    withInflateBudget(limit: number | undefined): ZipArchive {
        const view = new ZipArchive(this.source, this.entries)
        view.firstDuplicateName = this.firstDuplicateName
        view.rawCopyValidated = this.rawCopyValidated
        if (limit !== undefined) view.limitInflatedBytes(limit)
        return view
    }

    limitInflatedBytes(limit: number): void {
        this.inflateBudget = { limit, remaining: limit }
    }

    /** Counts bytes that a caller read again from a view without a budget. */
    spendInflatedBytes(bytes: number): void {
        const budget = this.inflateBudget
        if (budget === undefined) return
        budget.remaining -= bytes
        if (budget.remaining < 0) this.budgetExceeded()
    }

    private budgetExceeded(): never {
        throw new XlsxReadError('LIMIT', `The zip entries inflate to more than ${this.inflateBudget!.limit} bytes. This is the maxUncompressedBytes limit.`)
    }

    static async open(source: ByteSource): Promise<ZipArchive> {
        if (source.size < 22) throw new XlsxReadError('NOT_ZIP', NOT_ZIP_MESSAGE)
        const head = await source.read(0, 8)
        if (head[0] !== 0x50 || head[1] !== 0x4b) throw new XlsxReadError('NOT_ZIP', NOT_ZIP_MESSAGE)

        const location = await locateDirectory(source)
        if (location.entryCount > MAX_ZIP_ENTRIES) {
            throw new XlsxReadError('LIMIT', `The zip file has more than ${MAX_ZIP_ENTRIES} entries`)
        }
        if (location.offset + location.size > source.size) throw new XlsxReadError('BAD_ZIP', 'The zip directory is outside the file')

        const entries = new Map<string, ZipEntry>()
        let duplicate: string | undefined
        let buffer = Buffer.alloc(0)
        let offset = 0
        let readPosition = location.offset
        const directoryEnd = location.offset + location.size

        const ensure = async (needed: number): Promise<void> => {
            while (buffer.length - offset < needed) {
                const remaining = directoryEnd - readPosition
                if (remaining <= 0) throw new XlsxReadError('BAD_ZIP', 'The zip directory is not complete')
                const block = await source.read(readPosition, Math.min(READ_BLOCK_BYTES, remaining))
                readPosition += block.length
                buffer = Buffer.concat([buffer.subarray(offset), block])
                offset = 0
            }
        }

        for (let index = 0; index < location.entryCount; index++) {
            await ensure(46)
            if (buffer.readUInt32LE(offset) !== CENTRAL_SIGNATURE) throw new XlsxReadError('BAD_ZIP', 'The zip directory is not valid')
            const nameLength = buffer.readUInt16LE(offset + 28)
            const extraLength = buffer.readUInt16LE(offset + 30)
            const commentLength = buffer.readUInt16LE(offset + 32)
            const recordLength = 46 + nameLength + extraLength + commentLength
            await ensure(recordLength)
            const entry: ZipEntry = {
                name: buffer.toString('utf8', offset + 46, offset + 46 + nameLength),
                method: buffer.readUInt16LE(offset + 10),
                compressedSize: buffer.readUInt32LE(offset + 20),
                size: buffer.readUInt32LE(offset + 24),
                crc: buffer.readUInt32LE(offset + 16),
                headerOffset: buffer.readUInt32LE(offset + 42),
                encrypted: (buffer.readUInt16LE(offset + 8) & 1) !== 0
            }
            if (entry.name.includes('\ufffd') && hasInvalidUtf8(buffer.subarray(offset + 46, offset + 46 + nameLength))) entry.invalidUtf8Name = true
            const needsSize = entry.size === 0xffffffff
            const needsCompressed = entry.compressedSize === 0xffffffff
            const needsOffset = entry.headerOffset === 0xffffffff
            if (needsSize || needsCompressed || needsOffset) entry.zip64 = true
            if (extraLength > 0 && (needsSize || needsCompressed || needsOffset)) {
                const extra = buffer.subarray(offset + 46 + nameLength, offset + 46 + nameLength + extraLength)
                applyZip64Extra(extra, entry, needsSize, needsCompressed, needsOffset)
            }
            offset += recordLength
            if (!entry.name.endsWith('/')) {
                const key = entry.name.toLowerCase()
                if (!entries.has(key)) entries.set(key, entry)
                else if (duplicate === undefined) duplicate = entry.name
            }
        }
        const archive = new ZipArchive(source, entries)
        archive.firstDuplicateName = duplicate
        return archive
    }

    /** The first entry name that repeats an earlier name, without regard to case. The normal reader keeps the first copy. */
    firstDuplicateName: string | undefined

    private rawCopyValidated = false

    /**
     * The checks that only a template needs, because it copies compressed bytes without an inflate. The normal reader does not call this.
     * It refuses a repeated name, Zip64 values, encryption, a method other than 0 and 8, entries that share bytes of the file,
     * and a total of compressed bytes that is larger than the file.
     */
    async validateForRawCopy(): Promise<void> {
        this.rawCopyValidated = false
        if (this.firstDuplicateName !== undefined) {
            throw new XlsxReadError('BAD_ZIP', `The zip file has more than one entry named ${this.firstDuplicateName} (names are not case sensitive). A template cannot have this.`)
        }
        const entries = Array.from(this.entries.values())
        const count = entries.length
        if (count > OVERLAP_INDEX_RANGE) throw new XlsxReadError('LIMIT', `The zip file has more than ${MAX_ZIP_ENTRIES} entries`)
        const sourceSize = this.source.size
        const keys = new Float64Array(count)
        let totalCompressed = 0
        for (let index = 0; index < count; index++) {
            const entry = entries[index]
            if (entry.invalidUtf8Name === true) {
                throw new XlsxReadError('BAD_ZIP', `The zip entry name ${JSON.stringify(entry.name.substring(0, 80))} is not valid UTF-8. Save the file again in Excel.`)
            }
            refuseUnsafeName(entry.name)
            if (entry.encrypted) throw encryptedEntry(entry)
            if (entry.method !== 0 && entry.method !== 8) {
                throw new XlsxReadError('UNSUPPORTED', `The zip entry ${entry.name} uses compression method ${entry.method}. A template can have only methods 0 and 8.`)
            }
            if (entry.zip64 === true) throw new XlsxReadError('UNSUPPORTED', `The zip entry ${entry.name} uses Zip64 values. A template cannot have this.`)
            if (entry.method === 0 && entry.size !== entry.compressedSize) {
                throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} is stored, but its size and its compressed size are not the same`)
            }
            totalCompressed += entry.compressedSize
            if (totalCompressed > sourceSize) {
                throw new XlsxReadError('BAD_ZIP', 'The compressed sizes of the zip entries are larger than the file. The entries share bytes.')
            }
            if (entry.headerOffset + 30 > sourceSize) throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} starts after the end of the file`)
            keys[index] = entry.headerOffset * OVERLAP_INDEX_RANGE + index
        }
        keys.sort()
        let block: Buffer = Buffer.alloc(0)
        let blockStart = 0
        let previousEnd = 0
        for (let position = 0; position < count; position++) {
            const key = keys[position]
            const start = Math.floor(key / OVERLAP_INDEX_RANGE)
            const entry = entries[key - start * OVERLAP_INDEX_RANGE]
            if (start < blockStart || start + 30 > blockStart + block.length) {
                block = await this.source.read(start, Math.min(READ_BLOCK_BYTES, sourceSize - start))
                blockStart = start
            }
            const header = block.subarray(start - blockStart, start - blockStart + 30)
            if (header.readUInt32LE(0) !== LOCAL_SIGNATURE) throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} has an invalid header`)
            const dataStart = start + 30 + header.readUInt16LE(26) + header.readUInt16LE(28)
            const dataEnd = dataStart + entry.compressedSize
            if (dataEnd > sourceSize) throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} is larger than the file`)
            if (start < previousEnd) throw new XlsxReadError('BAD_ZIP', 'Two zip entries share bytes of the file. A template cannot have this.')
            previousEnd = dataEnd
            entry.dataStart = dataStart
        }
        this.rawCopyValidated = true
    }

    /**
     * Yields the compressed bytes of one entry in blocks of 64 KiB at most, as they are in the file. It reads with positioned reads on `shared`, or on a handle that it opens and closes for this call. Each block is a new buffer, because the zip writer and the output keep the blocks until they write them. It does not inflate and does
     * not check the CRC-32. It throws unless `validateForRawCopy` finished first. The bytes are not counted against `maxUncompressedBytes`,
     * because nothing inflates. The total is at most the size of the file.
     */
    async *rawChunks(entry: ZipEntry, registry: StreamRegistry, shared?: RawReader): AsyncGenerator<Buffer, void, undefined> {
        if (!this.rawCopyValidated) throw new Error('rawChunks needs validateForRawCopy to finish first')
        if (entry.encrypted) throw encryptedEntry(entry)
        if (entry.method !== 0 && entry.method !== 8) {
            throw new XlsxReadError('UNSUPPORTED', `The zip entry ${entry.name} uses compression method ${entry.method}. The reader supports only methods 0 and 8.`)
        }
        if (entry.compressedSize === 0) return
        const dataStart = entry.dataStart
        if (dataStart === undefined) throw new Error('rawChunks needs an entry of this archive')
        if (dataStart + entry.compressedSize > this.source.size) throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} is larger than the file`)

        const reader = shared ?? await this.source.openReader()
        try {
            yield* this.rawBlocks(entry, registry, reader, dataStart)
        } finally {
            if (shared === undefined) await reader.close()
        }
    }

    private async *rawBlocks(entry: ZipEntry, registry: StreamRegistry, reader: RawReader, dataStart: number): AsyncGenerator<Buffer, void, undefined> {
        let position = dataStart
        const end = dataStart + entry.compressedSize
        while (position < end) {
            if (registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
            const length = Math.min(INFLATE_CHUNK_BYTES, end - position)
            let chunk: Buffer
            try {
                chunk = await reader.read(position, length)
            } catch (error) {
                if (error instanceof XlsxReadError) throw error
                if (registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed', error)
                throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} cannot be read: ${(error as Error).message}`, error)
            }
            position += length
            yield chunk
        }
        if (registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
    }

    entryList(): ZipEntry[] {
        return Array.from(this.entries.values())
    }

    find(name: string): ZipEntry | undefined {
        return this.entries.get(name.toLowerCase())
    }

    /**
     * Yields the inflated bytes of one entry in blocks of 64 KiB at most. It stops with an
     * error when the entry inflates past its declared size.
     */
    async *chunks(entry: ZipEntry, registry: StreamRegistry): AsyncGenerator<Buffer, void, undefined> {
        if (entry.encrypted) throw encryptedEntry(entry)
        if (entry.method !== 0 && entry.method !== 8) {
            throw new XlsxReadError('UNSUPPORTED', `The zip entry ${entry.name} uses compression method ${entry.method}. The reader supports only methods 0 and 8.`)
        }
        if (entry.compressedSize === 0 && entry.size === 0) return
        const budget = this.inflateBudget
        if (budget !== undefined && entry.size > budget.remaining) this.budgetExceeded()
        const header = await this.source.read(entry.headerOffset, 30)
        if (header.readUInt32LE(0) !== LOCAL_SIGNATURE) throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} has an invalid header`)
        const dataStart = entry.headerOffset + 30 + header.readUInt16LE(26) + header.readUInt16LE(28)
        const dataEnd = dataStart + entry.compressedSize - 1
        if (dataEnd >= this.source.size) throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} is larger than the file`)
        if (registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')

        const raw = this.source.stream(dataStart, dataEnd)
        const closing: Promise<void>[] = [closedPromise(raw)]
        registry.streams.add(raw)
        let output: Readable = raw
        if (entry.method === 8) {
            output = pipeline(raw, zlib.createInflateRaw({ chunkSize: INFLATE_CHUNK_BYTES }), () => {})
            closing.push(closedPromise(output))
            registry.streams.add(output)
        }
        let total = 0
        let checksum = 0
        try {
            for await (const chunk of output as AsyncIterable<Buffer>) {
                total += chunk.length
                checksum = crc32(chunk, checksum)
                if (budget !== undefined) {
                    budget.remaining -= chunk.length
                    if (budget.remaining < 0) this.budgetExceeded()
                }
                if (total > entry.size) {
                    throw new XlsxReadError('LIMIT', `The zip entry ${entry.name} is larger than its declared size of ${entry.size} bytes`)
                }
                yield chunk
            }
            if (registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
            if (total !== entry.size) throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} is smaller than its declared size`)
            if (checksum !== entry.crc) throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} is damaged. Its CRC-32 check failed.`)
        } catch (error) {
            if (error instanceof XlsxReadError) throw error
            if (registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed', error)
            throw new XlsxReadError('BAD_ZIP', `The zip entry ${entry.name} cannot be read: ${(error as Error).message}`, error)
        } finally {
            raw.destroy()
            output.destroy()
            await Promise.all(closing)
            registry.streams.delete(raw)
            registry.streams.delete(output)
        }
    }
}
