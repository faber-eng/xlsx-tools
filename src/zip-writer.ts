import { crc32 } from './crc32'
import { WorkbookLimitError } from './workbook-limits'
import { XlsxReadError } from './xlsx-read-error'

export const ZIP32_LIMIT = 0xFFFFFFFF
export const ZIP_ENTRY_COUNT_LIMIT = 0xFFFF
const UINT32_RANGE = 0x100000000
const FLAG_DATA_DESCRIPTOR = 8
const FLAG_UTF8_NAME = 0x800
const VERSION_DEFAULT = 20
const VERSION_ZIP64 = 45
const LOCAL_SIGNATURE = 0x04034b50
const DESCRIPTOR_SIGNATURE = 0x08074b50
const CENTRAL_SIGNATURE = 0x02014b50
const END_SIGNATURE = 0x06054b50
const ZIP64_END_SIGNATURE = 0x06064b50
const ZIP64_LOCATOR_SIGNATURE = 0x07064b50
const ZIP64_EXTRA_ID = 1
const ENCODER = new TextEncoder()

export function utf8Bytes(text: string): Uint8Array {
    return ENCODER.encode(text)
}

function put16(target: Uint8Array, position: number, value: number): void {
    target[position] = value
    target[position + 1] = value >>> 8
}

function put32(target: Uint8Array, position: number, value: number): void {
    target[position] = value
    target[position + 1] = value >>> 8
    target[position + 2] = value >>> 16
    target[position + 3] = value >>> 24
}

function put64(target: Uint8Array, position: number, value: number): void {
    put32(target, position, value % UINT32_RANGE)
    put32(target, position + 4, Math.floor(value / UINT32_RANGE))
}

/** The DOS date and time of a local time. Years before 1980 and after 2107 become the nearest year that DOS can hold. */
export function dosDateTime(time: number): number {
    const date = new Date(time)
    const year = Math.min(Math.max(date.getFullYear() - 1980, 0), 127)
    return ((year << 25) | ((date.getMonth() + 1) << 21) | (date.getDate() << 16) | (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1)) >>> 0
}

export interface ZipLocalHeaderInput {
    name: Uint8Array
    compression: number
    dosTime: number
    zip64: boolean
}

export interface ZipCentralHeaderInput extends ZipLocalHeaderInput {
    crc: number
    compressedSize: number
    size: number
    offset: number
}

function isUtf8Name(name: Uint8Array): boolean {
    for (let index = 0; index < name.length; index++) {
        if (name[index] > 0x7f) return true
    }
    return false
}

/**
 * The local header of an entry that uses a data descriptor. An entry that is Zip64 from the start has a Zip64 extra field with
 * zero sizes, because a reader finds the width of the descriptor from this field.
 */
export function encodeLocalHeader(input: ZipLocalHeaderInput): Uint8Array {
    const name = input.name
    const extraLength = input.zip64 ? 20 : 0
    const header = new Uint8Array(30 + name.length + extraLength)
    put32(header, 0, LOCAL_SIGNATURE)
    put16(header, 4, input.zip64 ? VERSION_ZIP64 : VERSION_DEFAULT)
    put16(header, 6, FLAG_DATA_DESCRIPTOR | (isUtf8Name(name) ? FLAG_UTF8_NAME : 0))
    put16(header, 8, input.compression)
    put32(header, 10, input.dosTime)
    if (input.zip64) {
        put32(header, 18, ZIP32_LIMIT)
        put32(header, 22, ZIP32_LIMIT)
    }
    put16(header, 26, name.length)
    put16(header, 28, extraLength)
    header.set(name, 30)
    if (input.zip64) {
        const extra = 30 + name.length
        put16(header, extra, ZIP64_EXTRA_ID)
        put16(header, extra + 2, 16)
    }
    return header
}

export function encodeDataDescriptor(crc: number, compressedSize: number, size: number, zip64: boolean): Uint8Array {
    const descriptor = new Uint8Array(zip64 ? 24 : 16)
    put32(descriptor, 0, DESCRIPTOR_SIGNATURE)
    put32(descriptor, 4, crc)
    if (zip64) {
        put64(descriptor, 8, compressedSize)
        put64(descriptor, 16, size)
    } else {
        put32(descriptor, 8, compressedSize)
        put32(descriptor, 12, size)
    }
    return descriptor
}

/**
 * A central directory record. A size or an offset of 0xFFFFFFFF or more goes into a Zip64 extra field, and the field of the
 * record gets 0xFFFFFFFF. The extra field holds only the values that did not fit, in the order size, compressed size, offset.
 */
export function encodeCentralHeader(input: ZipCentralHeaderInput): Uint8Array {
    const name = input.name
    const bigSize = input.size >= ZIP32_LIMIT
    const bigCompressed = input.compressedSize >= ZIP32_LIMIT
    const bigOffset = input.offset >= ZIP32_LIMIT
    const extraValues = (bigSize ? 1 : 0) + (bigCompressed ? 1 : 0) + (bigOffset ? 1 : 0)
    const extraLength = extraValues > 0 ? 4 + 8 * extraValues : 0
    const header = new Uint8Array(46 + name.length + extraLength)
    put32(header, 0, CENTRAL_SIGNATURE)
    put16(header, 4, VERSION_DEFAULT)
    put16(header, 6, extraValues > 0 || input.zip64 ? VERSION_ZIP64 : VERSION_DEFAULT)
    put16(header, 8, FLAG_DATA_DESCRIPTOR | (isUtf8Name(name) ? FLAG_UTF8_NAME : 0))
    put16(header, 10, input.compression)
    put32(header, 12, input.dosTime)
    put32(header, 16, input.crc)
    put32(header, 20, bigCompressed ? ZIP32_LIMIT : input.compressedSize)
    put32(header, 24, bigSize ? ZIP32_LIMIT : input.size)
    put16(header, 28, name.length)
    put16(header, 30, extraLength)
    put32(header, 42, bigOffset ? ZIP32_LIMIT : input.offset)
    header.set(name, 46)
    if (extraLength > 0) {
        let position = 46 + name.length
        put16(header, position, ZIP64_EXTRA_ID)
        put16(header, position + 2, extraLength - 4)
        position += 4
        if (bigSize) {
            put64(header, position, input.size)
            position += 8
        }
        if (bigCompressed) {
            put64(header, position, input.compressedSize)
            position += 8
        }
        if (bigOffset) put64(header, position, input.offset)
    }
    return header
}

/** The end records. Zip64 records come first when a count, the directory size or the directory offset does not fit in the 32-bit and 16-bit fields. */
export function encodeEndRecords(entryCount: number, directorySize: number, directoryOffset: number): Uint8Array {
    const needsZip64 = entryCount >= ZIP_ENTRY_COUNT_LIMIT || directorySize >= ZIP32_LIMIT || directoryOffset >= ZIP32_LIMIT
    const end = new Uint8Array(needsZip64 ? 56 + 20 + 22 : 22)
    let position = 0
    if (needsZip64) {
        put32(end, 0, ZIP64_END_SIGNATURE)
        put64(end, 4, 44)
        put16(end, 12, VERSION_ZIP64)
        put16(end, 14, VERSION_ZIP64)
        put64(end, 24, entryCount)
        put64(end, 32, entryCount)
        put64(end, 40, directorySize)
        put64(end, 48, directoryOffset)
        put32(end, 56, ZIP64_LOCATOR_SIGNATURE)
        put64(end, 64, directoryOffset + directorySize)
        put32(end, 72, 1)
        position = 76
    }
    put32(end, position, END_SIGNATURE)
    put16(end, position + 8, Math.min(entryCount, ZIP_ENTRY_COUNT_LIMIT))
    put16(end, position + 10, Math.min(entryCount, ZIP_ENTRY_COUNT_LIMIT))
    put32(end, position + 12, Math.min(directorySize, ZIP32_LIMIT))
    put32(end, position + 16, Math.min(directoryOffset, ZIP32_LIMIT))
    return end
}

export type ZipChunkHandler = (error: Error | null, chunk: Uint8Array, final: boolean) => void

/**
 * One entry of a zip file. This base class stores the data as it is. A subclass sets `compression` and overrides `process` to
 * give the compressed bytes to `ondata`. `push` takes the bytes of the source file only.
 */
export class ZipEntryStream {
    compression = 0
    size = 0
    crc = 0
    ondata: ZipChunkHandler | undefined
    private checksum = 0

    /** `zip64` writes a Zip64 extra field in the local header, so the entry can hold 4 GiB or more. */
    constructor(readonly filename: string, readonly zip64 = false) {}

    push(chunk: Uint8Array, final = false): void {
        if (!this.ondata) throw new Error('Add the entry to a zip before you push data')
        if (!this.zip64 && this.size + chunk.length >= ZIP32_LIMIT) {
            throw new WorkbookLimitError(`The zip entry "${this.filename}" has ${ZIP32_LIMIT} bytes or more. A zip entry without Zip64 cannot hold it.`)
        }
        this.checksum = crc32(chunk, this.checksum)
        this.size += chunk.length
        this.crc = this.checksum
        this.process(chunk, final)
    }

    protected process(chunk: Uint8Array, final: boolean): void {
        this.ondata!(null, chunk, final)
    }

    terminate?(): void
}

interface EntryRecord {
    entry: ZipEntryStream
    name: Uint8Array
    dosTime: number
    queue: Uint8Array[]
    compressedSize: number
    started: boolean
    done: boolean
    offset: number
}

const STATE_OPEN = 0
const STATE_ENDING = 1
const STATE_FINISHED = 2

/**
 * A streaming zip writer. Each entry has a data descriptor, so the writer never goes back in the output. The header of an entry
 * goes out with its first data, and then its bytes go out at once. `add` refuses a new entry while an earlier entry is open,
 * so the writer never holds the bytes of a later entry in memory.
 * The central directory and the end records go out at `end()`.
 */
export class ZipWriter {
    private readonly records: EntryRecord[] = []
    private state = STATE_OPEN
    private emitted = 0
    private active = 0
    /** The last error that `add` or `end` reported through `ondata`, so a caller that awaits can throw it. */
    failure: Error | undefined

    constructor(private readonly ondata: (error: Error | null, chunk: Uint8Array) => void) {}

    add(entry: ZipEntryStream): void {
        if (this.state !== STATE_OPEN) {
            this.report(new Error('The zip is finished. Add entries before end().'))
            return
        }
        if (this.records.length > 0 && !this.records[this.records.length - 1].done) {
            this.report(new Error(`Cannot add the zip entry "${entry.filename}" while the entry "${this.records[this.records.length - 1].entry.filename}" is open. End the open entry first.`))
            return
        }
        const name = utf8Bytes(entry.filename)
        if (name.length > 0xFFFF) {
            this.report(new Error(`The zip entry name "${entry.filename}" is more than 65,535 bytes.`))
            return
        }
        const record: EntryRecord = { entry, name, dosTime: dosDateTime(Date.now()), queue: [], compressedSize: 0, started: false, done: false, offset: 0 }
        record.queue.push(encodeLocalHeader({ name, compression: entry.compression, dosTime: record.dosTime, zip64: entry.zip64 }))
        this.records.push(record)
        entry.ondata = (error, chunk, final) => this.receive(record, error, chunk, final)
        this.flush()
    }

    end(): void {
        if (this.state !== STATE_OPEN) {
            this.report(new Error('The zip is finished. Call end() one time.'))
            return
        }
        this.state = STATE_ENDING
        this.flush()
    }

    private report(error: Error): void {
        this.failure = error
        this.ondata(error, new Uint8Array(0))
    }

    terminate(): void {
        for (let index = 0; index < this.records.length; index++) this.records[index].entry.terminate?.()
        this.state = STATE_FINISHED
    }

    private receive(record: EntryRecord, error: Error | null, chunk: Uint8Array, final: boolean): void {
        if (this.state === STATE_FINISHED) return
        if (error) {
            this.ondata(error, chunk)
            this.terminate()
            return
        }
        record.compressedSize += chunk.length
        if (!record.entry.zip64 && record.compressedSize >= ZIP32_LIMIT) {
            this.ondata(new WorkbookLimitError(`The compressed zip entry "${record.entry.filename}" has ${ZIP32_LIMIT} bytes or more. A zip entry without Zip64 cannot hold it.`), chunk)
            this.terminate()
            return
        }
        record.queue.push(chunk)
        if (final) {
            record.queue.push(encodeDataDescriptor(record.entry.crc, record.compressedSize, record.entry.size, record.entry.zip64))
            record.done = true
        }
        this.flush()
    }

    private flush(): void {
        const records = this.records
        while (this.active < records.length) {
            const record = records[this.active]
            if (record.done || record.queue.length > 1) {
                if (!record.started) {
                    record.started = true
                    record.offset = this.emitted
                }
                this.emitQueue(record)
            }
            if (!record.done) return
            this.active++
        }
        if (this.state === STATE_ENDING) this.writeDirectory()
    }

    private emitQueue(record: EntryRecord): void {
        const queue = record.queue
        for (let index = 0; index < queue.length; index++) {
            this.emitted += queue[index].length
            this.ondata(null, queue[index])
        }
        record.queue = []
    }

    private writeDirectory(): void {
        this.state = STATE_FINISHED
        const headers: Uint8Array[] = []
        let directorySize = 0
        for (let index = 0; index < this.records.length; index++) {
            const record = this.records[index]
            const header = encodeCentralHeader({
                name: record.name,
                compression: record.entry.compression,
                dosTime: record.dosTime,
                zip64: record.entry.zip64,
                crc: record.entry.crc,
                compressedSize: record.compressedSize,
                size: record.entry.size,
                offset: record.offset
            })
            headers.push(header)
            directorySize += header.length
        }
        const directoryOffset = this.emitted
        const end = encodeEndRecords(this.records.length, directorySize, directoryOffset)
        const output = new Uint8Array(directorySize + end.length)
        let position = 0
        for (let index = 0; index < headers.length; index++) {
            output.set(headers[index], position)
            position += headers[index].length
        }
        output.set(end, position)
        this.emitted += output.length
        this.ondata(null, output)
    }
}

/**
 * An entry whose bytes are already compressed (method 0 or 8). `push` passes the bytes on as they are and does not compute a CRC.
 * The CRC-32 and the size of the uncompressed data come from the source zip. The entry checks the compressed size at the final push.
 */
export class RawZipEntry extends ZipEntryStream {
    private pushed = 0

    constructor(filename: string, method: number, crc: number, size: number, private readonly compressedSize: number) {
        super(filename)
        if (method !== 0 && method !== 8) throw new XlsxReadError('UNSUPPORTED', `The zip entry ${filename} uses compression method ${method}. A raw copy needs method 0 or 8.`)
        this.compression = method
        this.crc = crc
        this.size = size
    }

    push(chunk: Uint8Array, final = false): void {
        if (!this.ondata) throw new Error('Add the entry to a zip before you push data')
        this.pushed += chunk.length
        if (this.pushed > this.compressedSize || (final && this.pushed !== this.compressedSize)) {
            throw new XlsxReadError('BAD_ZIP', `The raw zip entry "${this.filename}" got ${this.pushed} bytes, but it must have ${this.compressedSize}`)
        }
        this.process(chunk, final)
    }
}

/** Adds a raw entry and copies its chunks. It waits for `flushed` after each chunk, so a slow output slows the read. */
export async function copyRawEntry(zip: ZipWriter, entry: RawZipEntry, chunks: AsyncIterable<Uint8Array>, flushed: () => Promise<void>): Promise<void> {
    zip.add(entry)
    if (entry.ondata === undefined) throw zip.failure ?? new Error(`The zip did not accept the entry "${entry.filename}"`)
    for await (const chunk of chunks) {
        entry.push(chunk, false)
        await flushed()
    }
    entry.push(new Uint8Array(0), true)
    await flushed()
}
