import { XlsxReadError } from './xlsx-read-error'

export const BIFF_MAX_RECORD_BYTES = 8224
export const BIFF_MAX_SUBSTREAM_DEPTH = 16

export const REC_BOF = 0x0809
export const REC_EOF = 0x000a
export const REC_CONTINUE = 0x003c
export const REC_FILEPASS = 0x002f
export const REC_DATEMODE = 0x0022
export const REC_BOUNDSHEET = 0x0085
export const REC_FORMAT = 0x041e
export const REC_XF = 0x00e0
export const REC_SST = 0x00fc
export const REC_ROW = 0x0208
export const REC_DBCELL = 0x00d7
export const REC_BLANK = 0x0201
export const REC_MULBLANK = 0x00be
export const REC_LABELSST = 0x00fd
export const REC_LABEL = 0x0204
export const REC_RSTRING = 0x00d6
export const REC_RK = 0x027e
export const REC_MULRK = 0x00bd
export const REC_NUMBER = 0x0203
export const REC_BOOLERR = 0x0205
export const REC_FORMULA = 0x0006
export const REC_STRING = 0x0207
export const REC_SHRFMLA = 0x04bc
export const REC_ARRAY = 0x0221
export const REC_TABLE = 0x0236

const HEADER_BYTES = 4

export interface BiffRecordHandler {
    /** `data` is valid only during this call. */
    record(id: number, data: Buffer, start: number, length: number, streamOffset: number): void
    readonly done: boolean
}

export function shortRecord(id: number, streamOffset: number): XlsxReadError {
    return new XlsxReadError('BAD_XLS',
        `The record 0x${id.toString(16).toUpperCase().padStart(4, '0')} at byte ${streamOffset} of the Workbook stream is too short.`)
}

/**
 * Cuts a stream into BIFF records. A record inside a chunk goes to the handler without a copy. A record
 * that crosses the end of a chunk goes through one carry buffer, which is the only copy.
 */
export class BiffRecordReader {
    private readonly carry = Buffer.allocUnsafe(HEADER_BYTES + BIFF_MAX_RECORD_BYTES)
    private carryLength = 0
    private offset: number

    constructor(private readonly handler: BiffRecordHandler, private readonly streamName: string, firstOffset: number) {
        this.offset = firstOffset
    }

    write(chunk: Buffer): void {
        let position = 0
        const length = chunk.length
        if (this.carryLength > 0) {
            if (this.carryLength < HEADER_BYTES) {
                const take = Math.min(HEADER_BYTES - this.carryLength, length)
                chunk.copy(this.carry, this.carryLength, 0, take)
                this.carryLength += take
                position = take
                if (this.carryLength < HEADER_BYTES) return
            }
            const bodyLength = this.carry.readUInt16LE(2)
            if (bodyLength > BIFF_MAX_RECORD_BYTES) throw this.tooLong()
            const take = Math.min(HEADER_BYTES + bodyLength - this.carryLength, length - position)
            chunk.copy(this.carry, this.carryLength, position, position + take)
            this.carryLength += take
            position += take
            if (this.carryLength < HEADER_BYTES + bodyLength) return
            const id = this.carry.readUInt16LE(0)
            this.carryLength = 0
            this.handler.record(id, this.carry, HEADER_BYTES, bodyLength, this.offset)
            this.offset += HEADER_BYTES + bodyLength
        }
        while (!this.handler.done && position + HEADER_BYTES <= length) {
            const bodyLength = chunk.readUInt16LE(position + 2)
            if (bodyLength > BIFF_MAX_RECORD_BYTES) throw this.tooLong()
            const end = position + HEADER_BYTES + bodyLength
            if (end > length) break
            this.handler.record(chunk.readUInt16LE(position), chunk, position + HEADER_BYTES, bodyLength, this.offset)
            this.offset += HEADER_BYTES + bodyLength
            position = end
        }
        if (!this.handler.done && position < length) {
            chunk.copy(this.carry, 0, position, length)
            this.carryLength = length - position
        }
    }

    end(): void {
        if (this.carryLength > 0 && !this.handler.done) {
            throw new XlsxReadError('BAD_XLS', `The ${this.streamName} stream ends inside a record at byte ${this.offset}.`)
        }
    }

    private tooLong(): XlsxReadError {
        return new XlsxReadError('BAD_XLS',
            `The record at byte ${this.offset} of the ${this.streamName} stream is longer than ${BIFF_MAX_RECORD_BYTES} bytes.`)
    }
}

const rkView = new DataView(new ArrayBuffer(8))

/** Decodes the 32-bit RK number: bit 0 means "divide by 100", bit 1 means a 30-bit integer, else the high bits of a double. */
export function decodeRk(rk: number): number {
    let value: number
    if ((rk & 2) !== 0) {
        value = (rk | 0) >> 2
    } else {
        rkView.setUint32(0, 0, true)
        rkView.setUint32(4, (rk & 0xfffffffc) >>> 0, true)
        value = rkView.getFloat64(0, true)
    }
    return (rk & 1) !== 0 ? value / 100 : value
}

export function errorText(code: number): string {
    switch (code) {
        case 0x00: return '#NULL!'
        case 0x07: return '#DIV/0!'
        case 0x0f: return '#VALUE!'
        case 0x17: return '#REF!'
        case 0x1d: return '#NAME?'
        case 0x24: return '#NUM!'
        case 0x2a: return '#N/A'
        case 0x2b: return '#GETTING_DATA'
        default: return '#N/A'
    }
}

/**
 * Reads an XLUnicodeString that sits inside one record: 2 bytes for the character count, a flag byte,
 * and the characters. Rich text runs and phonetic data after the characters stay unread.
 */
export function readUnicodeString(data: Buffer, start: number, end: number, id: number, streamOffset: number): string {
    if (start + 3 > end) throw shortRecord(id, streamOffset)
    const count = data.readUInt16LE(start)
    const flags = data[start + 2]
    let position = start + 3
    if ((flags & 0x08) !== 0) position += 2
    if ((flags & 0x04) !== 0) position += 4
    const high = (flags & 1) !== 0
    const byteCount = high ? count * 2 : count
    if (position + byteCount > end) throw shortRecord(id, streamOffset)
    return data.toString(high ? 'utf16le' : 'latin1', position, position + byteCount)
}

const STATE_HEADER = 0
const STATE_CHARS = 1
const STATE_SKIP = 2

/**
 * Builds XLUnicodeString values that can cross CONTINUE records: the shared string table (many strings)
 * and the cached text of a formula (one string). The header bytes go to a 9 byte scratch, so a header
 * that crosses a record end works. A character part after a CONTINUE starts with a new flag byte. Rich text
 * runs and phonetic data are skipped as a count, so a huge declared size allocates nothing.
 */
export class UnicodeStringAssembler {
    private state = STATE_HEADER
    private readonly scratch = new Uint8Array(9)
    private scratchLength = 0
    private headerLength = 3
    private remaining = 0
    private high = false
    private skipBytes = 0
    private text = ''

    constructor(private readonly onString: (text: string) => void, private readonly truncatedMessage: string) {}

    begin(data: Buffer, start: number, length: number): void {
        this.state = STATE_HEADER
        this.scratchLength = 0
        this.headerLength = 3
        this.text = ''
        this.feed(data, start, start + length)
    }

    continue(data: Buffer, start: number, length: number): void {
        let position = start
        const end = start + length
        if (this.state === STATE_CHARS && this.remaining > 0 && position < end) {
            this.high = (data[position] & 1) !== 0
            position++
        }
        this.feed(data, position, end)
    }

    end(): void {
        const idle = this.state === STATE_HEADER && this.scratchLength === 0
        if (!idle) throw new XlsxReadError('BAD_XLS', this.truncatedMessage)
    }

    private feed(data: Buffer, start: number, end: number): void {
        let position = start
        for (;;) {
            if (this.state === STATE_HEADER) {
                while (position < end && this.scratchLength < this.headerLength) {
                    this.scratch[this.scratchLength++] = data[position++]
                    if (this.scratchLength === 3) {
                        const flags = this.scratch[2]
                        this.headerLength = 3 + ((flags & 0x08) !== 0 ? 2 : 0) + ((flags & 0x04) !== 0 ? 4 : 0)
                    }
                }
                if (this.scratchLength < this.headerLength) return
                this.startString()
            } else if (this.state === STATE_CHARS) {
                if (this.remaining === 0) {
                    this.finishChars()
                    continue
                }
                if (position >= end) return
                const unit = this.high ? 2 : 1
                const count = Math.min(this.remaining, Math.floor((end - position) / unit))
                if (count === 0) throw new XlsxReadError('BAD_XLS', this.truncatedMessage)
                const piece = data.toString(this.high ? 'utf16le' : 'latin1', position, position + count * unit)
                this.text = this.text.length === 0 ? piece : this.text + piece
                position += count * unit
                this.remaining -= count
            } else {
                if (position >= end) return
                const skip = Math.min(this.skipBytes, end - position)
                this.skipBytes -= skip
                position += skip
                if (this.skipBytes > 0) return
                this.emit()
            }
        }
    }

    private startString(): void {
        const flags = this.scratch[2]
        let offset = 3
        let runs = 0
        let extra = 0
        if ((flags & 0x08) !== 0) {
            runs = this.scratch[offset] | (this.scratch[offset + 1] << 8)
            offset += 2
        }
        if ((flags & 0x04) !== 0) {
            extra = (this.scratch[offset] | (this.scratch[offset + 1] << 8) | (this.scratch[offset + 2] << 16) | (this.scratch[offset + 3] << 24)) >>> 0
        }
        this.remaining = this.scratch[0] | (this.scratch[1] << 8)
        this.high = (flags & 1) !== 0
        this.skipBytes = runs * 4 + extra
        this.text = ''
        this.state = STATE_CHARS
    }

    private finishChars(): void {
        if (this.skipBytes > 0) {
            this.state = STATE_SKIP
        } else {
            this.emit()
        }
    }

    private emit(): void {
        const text = this.text
        this.text = ''
        this.state = STATE_HEADER
        this.scratchLength = 0
        this.headerLength = 3
        this.onString(text)
    }
}
