import * as zlib from 'zlib'

export type SingleByteEncoding =
    | 'windows-1250'
    | 'windows-1251'
    | 'windows-1252'
    | 'ibm866'
    | 'iso-8859-2'
    | 'iso-8859-3'
    | 'iso-8859-4'
    | 'iso-8859-5'
    | 'iso-8859-6'
    | 'iso-8859-7'
    | 'iso-8859-8'
    | 'iso-8859-8-i'
    | 'iso-8859-10'
    | 'iso-8859-13'
    | 'iso-8859-14'
    | 'iso-8859-15'
    | 'iso-8859-16'
    | 'koi8-r'
    | 'koi8-u'
    | 'macintosh'
    | 'windows-874'
    | 'windows-1253'
    | 'windows-1254'
    | 'windows-1255'
    | 'windows-1256'
    | 'windows-1257'
    | 'windows-1258'
    | 'x-mac-cyrillic'

export type LegacyEncoding = 'shift_jis' | 'euc-jp' | 'gb18030' | 'big5' | 'euc-kr' | SingleByteEncoding

const REPLACEMENT = 0xfffd
const MAX_BYTES_PER_INPUT_BYTE = 3
const OUTPUT_SLACK_BYTES = 12

export class Utf8Sink {
    bytes: Uint8Array
    length = 0

    constructor(capacity = 4096) {
        this.bytes = new Uint8Array(capacity)
    }

    reserve(extra: number): void {
        const needed = this.length + extra
        if (needed <= this.bytes.length) return
        const grown = new Uint8Array(Math.max(needed, this.bytes.length * 2))
        grown.set(this.bytes.subarray(0, this.length))
        this.bytes = grown
    }

    reset(): void {
        this.length = 0
    }

    /** `put` moves `length` past the end when a write does not fit, and a typed array drops that write without an error. */
    assertWithinBounds(): void {
        if (this.length > this.bytes.length) throw new Error('The UTF-8 output of a decoder is larger than its reserve.')
    }

    put(codePoint: number): void {
        const bytes = this.bytes
        let at = this.length
        if (codePoint < 0x80) {
            bytes[at++] = codePoint
        } else if (codePoint < 0x800) {
            bytes[at++] = 0xc0 | (codePoint >> 6)
            bytes[at++] = 0x80 | (codePoint & 0x3f)
        } else if (codePoint < 0x10000) {
            bytes[at++] = 0xe0 | (codePoint >> 12)
            bytes[at++] = 0x80 | ((codePoint >> 6) & 0x3f)
            bytes[at++] = 0x80 | (codePoint & 0x3f)
        } else {
            bytes[at++] = 0xf0 | (codePoint >> 18)
            bytes[at++] = 0x80 | ((codePoint >> 12) & 0x3f)
            bytes[at++] = 0x80 | ((codePoint >> 6) & 0x3f)
            bytes[at++] = 0x80 | (codePoint & 0x3f)
        }
        this.length = at
    }

    toString(): string {
        this.assertWithinBounds()
        return Buffer.from(this.bytes.buffer, this.bytes.byteOffset, this.length).toString('utf8')
    }
}

export interface LegacyDecoder {
    decode(bytes: Uint8Array, out: Utf8Sink): void
    finish(out: Utf8Sink): void
}

/** The most UTF-8 bytes that one `decode` call can write for this input, including the bytes that the decoder holds. */
export function maxDecodedBytes(inputLength: number): number {
    return inputLength * MAX_BYTES_PER_INPUT_BYTE + OUTPUT_SLACK_BYTES
}

function readVarint(bytes: Uint8Array, cursor: { at: number }): number {
    let value = 0
    let scale = 1
    while (cursor.at < bytes.length) {
        const byte = bytes[cursor.at++]
        value += (byte & 0x7f) * scale
        if (byte < 0x80) return value
        scale *= 128
    }
    throw new Error('The encoding table is damaged.')
}

function unzigzag(value: number): number {
    return value % 2 === 0 ? value / 2 : -(value + 1) / 2
}

function inflateTable(base64: string): Uint8Array {
    return zlib.inflateRawSync(Buffer.from(base64, 'base64'))
}

/** Pointer to code point. 0 means that the pointer has no code point. */
function readIndex(base64: string): Uint32Array {
    const bytes = inflateTable(base64)
    const cursor = { at: 0 }
    const size = readVarint(bytes, cursor)
    const table = new Uint32Array(size)
    let previous = 0
    for (let pointer = 0; pointer < size; pointer++) {
        const token = readVarint(bytes, cursor)
        if (token === 0) continue
        previous += unzigzag(token - 1)
        table[pointer] = previous
    }
    return table
}

interface RangeTable {
    pointers: Uint32Array
    codePoints: Uint32Array
}

function readRanges(base64: string): RangeTable {
    const bytes = inflateTable(base64)
    const cursor = { at: 0 }
    const count = readVarint(bytes, cursor)
    const pointers = new Uint32Array(count)
    const codePoints = new Uint32Array(count)
    let pointer = 0
    let codePoint = 0
    for (let index = 0; index < count; index++) {
        pointer += readVarint(bytes, cursor)
        codePoint += unzigzag(readVarint(bytes, cursor))
        pointers[index] = pointer
        codePoints[index] = codePoint
    }
    return { pointers, codePoints }
}

let jis0208Table: Uint32Array | undefined
let jis0212Table: Uint32Array | undefined
let gb18030Table: Uint32Array | undefined
let gb18030Ranges: RangeTable | undefined
let big5Table: Uint32Array | undefined
let eucKrTable: Uint32Array | undefined
const singleByteTables = new Map<string, Uint32Array>()

function jis0208(): Uint32Array {
    if (jis0208Table === undefined) jis0208Table = readIndex((require('./encoding-tables/jis0208') as typeof import('./encoding-tables/jis0208')).JIS0208_DEFLATED_BASE64)
    return jis0208Table
}

function jis0212(): Uint32Array {
    if (jis0212Table === undefined) jis0212Table = readIndex((require('./encoding-tables/jis0212') as typeof import('./encoding-tables/jis0212')).JIS0212_DEFLATED_BASE64)
    return jis0212Table
}

function gb18030(): Uint32Array {
    if (gb18030Table === undefined) gb18030Table = readIndex((require('./encoding-tables/gb18030') as typeof import('./encoding-tables/gb18030')).GB18030_DEFLATED_BASE64)
    return gb18030Table
}

function gb18030RangeTable(): RangeTable {
    if (gb18030Ranges === undefined) gb18030Ranges = readRanges((require('./encoding-tables/gb18030-ranges') as typeof import('./encoding-tables/gb18030-ranges')).GB18030_RANGES_DEFLATED_BASE64)
    return gb18030Ranges
}

function big5(): Uint32Array {
    if (big5Table === undefined) big5Table = readIndex((require('./encoding-tables/big5') as typeof import('./encoding-tables/big5')).BIG5_DEFLATED_BASE64)
    return big5Table
}

function eucKr(): Uint32Array {
    if (eucKrTable === undefined) eucKrTable = readIndex((require('./encoding-tables/euc-kr') as typeof import('./encoding-tables/euc-kr')).EUC_KR_DEFLATED_BASE64)
    return eucKrTable
}

const SINGLE_BYTE_LOADERS: { readonly [name: string]: () => string } = {
    'windows-1250': () => (require('./encoding-tables/windows-1250') as typeof import('./encoding-tables/windows-1250')).WINDOWS_1250_DEFLATED_BASE64,
    'windows-1251': () => (require('./encoding-tables/windows-1251') as typeof import('./encoding-tables/windows-1251')).WINDOWS_1251_DEFLATED_BASE64,
    'windows-1252': () => (require('./encoding-tables/windows-1252') as typeof import('./encoding-tables/windows-1252')).WINDOWS_1252_DEFLATED_BASE64,
    'ibm866': () => (require('./encoding-tables/ibm866') as typeof import('./encoding-tables/ibm866')).IBM866_DEFLATED_BASE64,
    'iso-8859-2': () => (require('./encoding-tables/iso-8859-2') as typeof import('./encoding-tables/iso-8859-2')).ISO_8859_2_DEFLATED_BASE64,
    'iso-8859-3': () => (require('./encoding-tables/iso-8859-3') as typeof import('./encoding-tables/iso-8859-3')).ISO_8859_3_DEFLATED_BASE64,
    'iso-8859-4': () => (require('./encoding-tables/iso-8859-4') as typeof import('./encoding-tables/iso-8859-4')).ISO_8859_4_DEFLATED_BASE64,
    'iso-8859-5': () => (require('./encoding-tables/iso-8859-5') as typeof import('./encoding-tables/iso-8859-5')).ISO_8859_5_DEFLATED_BASE64,
    'iso-8859-6': () => (require('./encoding-tables/iso-8859-6') as typeof import('./encoding-tables/iso-8859-6')).ISO_8859_6_DEFLATED_BASE64,
    'iso-8859-7': () => (require('./encoding-tables/iso-8859-7') as typeof import('./encoding-tables/iso-8859-7')).ISO_8859_7_DEFLATED_BASE64,
    'iso-8859-8': () => (require('./encoding-tables/iso-8859-8') as typeof import('./encoding-tables/iso-8859-8')).ISO_8859_8_DEFLATED_BASE64,
    'iso-8859-10': () => (require('./encoding-tables/iso-8859-10') as typeof import('./encoding-tables/iso-8859-10')).ISO_8859_10_DEFLATED_BASE64,
    'iso-8859-13': () => (require('./encoding-tables/iso-8859-13') as typeof import('./encoding-tables/iso-8859-13')).ISO_8859_13_DEFLATED_BASE64,
    'iso-8859-14': () => (require('./encoding-tables/iso-8859-14') as typeof import('./encoding-tables/iso-8859-14')).ISO_8859_14_DEFLATED_BASE64,
    'iso-8859-15': () => (require('./encoding-tables/iso-8859-15') as typeof import('./encoding-tables/iso-8859-15')).ISO_8859_15_DEFLATED_BASE64,
    'iso-8859-16': () => (require('./encoding-tables/iso-8859-16') as typeof import('./encoding-tables/iso-8859-16')).ISO_8859_16_DEFLATED_BASE64,
    'koi8-r': () => (require('./encoding-tables/koi8-r') as typeof import('./encoding-tables/koi8-r')).KOI8_R_DEFLATED_BASE64,
    'koi8-u': () => (require('./encoding-tables/koi8-u') as typeof import('./encoding-tables/koi8-u')).KOI8_U_DEFLATED_BASE64,
    'macintosh': () => (require('./encoding-tables/macintosh') as typeof import('./encoding-tables/macintosh')).MACINTOSH_DEFLATED_BASE64,
    'windows-874': () => (require('./encoding-tables/windows-874') as typeof import('./encoding-tables/windows-874')).WINDOWS_874_DEFLATED_BASE64,
    'windows-1253': () => (require('./encoding-tables/windows-1253') as typeof import('./encoding-tables/windows-1253')).WINDOWS_1253_DEFLATED_BASE64,
    'windows-1254': () => (require('./encoding-tables/windows-1254') as typeof import('./encoding-tables/windows-1254')).WINDOWS_1254_DEFLATED_BASE64,
    'windows-1255': () => (require('./encoding-tables/windows-1255') as typeof import('./encoding-tables/windows-1255')).WINDOWS_1255_DEFLATED_BASE64,
    'windows-1256': () => (require('./encoding-tables/windows-1256') as typeof import('./encoding-tables/windows-1256')).WINDOWS_1256_DEFLATED_BASE64,
    'windows-1257': () => (require('./encoding-tables/windows-1257') as typeof import('./encoding-tables/windows-1257')).WINDOWS_1257_DEFLATED_BASE64,
    'windows-1258': () => (require('./encoding-tables/windows-1258') as typeof import('./encoding-tables/windows-1258')).WINDOWS_1258_DEFLATED_BASE64,
    'x-mac-cyrillic': () => (require('./encoding-tables/x-mac-cyrillic') as typeof import('./encoding-tables/x-mac-cyrillic')).X_MAC_CYRILLIC_DEFLATED_BASE64
}

/** The 128 code points of the bytes 0x80 to 0xFF. A byte that the standard leaves unmapped gives U+FFFD. */
export function singleByteTable(encoding: SingleByteEncoding): Uint32Array {
    const name = encoding === 'iso-8859-8-i' ? 'iso-8859-8' : encoding
    let table = singleByteTables.get(name)
    if (table !== undefined) return table
    table = readIndex(SINGLE_BYTE_LOADERS[name]())
    if (table.length !== 128) throw new Error('The encoding table is damaged.')
    for (let index = 0; index < 128; index++) {
        if (table[index] === 0) table[index] = REPLACEMENT
    }
    singleByteTables.set(name, table)
    return table
}

function lookup(table: Uint32Array, pointer: number): number {
    return pointer >= 0 && pointer < table.length ? table[pointer] : 0
}

class SingleByteDecoder implements LegacyDecoder {
    private readonly table: Uint32Array

    constructor(encoding: SingleByteEncoding) {
        this.table = singleByteTable(encoding)
    }

    decode(bytes: Uint8Array, out: Utf8Sink): void {
        out.reserve(maxDecodedBytes(bytes.length))
        const table = this.table
        for (let index = 0; index < bytes.length; index++) {
            const byte = bytes[index]
            if (byte < 0x80) out.put(byte)
            else out.put(table[byte - 0x80])
        }
    }

    finish(): void {}
}

class ShiftJisDecoder implements LegacyDecoder {
    private readonly table = jis0208()
    private lead = 0

    decode(bytes: Uint8Array, out: Utf8Sink): void {
        out.reserve(maxDecodedBytes(bytes.length))
        const table = this.table
        let lead = this.lead
        for (let index = 0; index < bytes.length; index++) {
            const byte = bytes[index]
            if (lead !== 0) {
                const leading = lead
                lead = 0
                let codePoint = 0
                if ((byte >= 0x40 && byte <= 0x7e) || (byte >= 0x80 && byte <= 0xfc)) {
                    const pointer = (leading - (leading < 0xa0 ? 0x81 : 0xc1)) * 188 + byte - (byte < 0x7f ? 0x40 : 0x41)
                    if (pointer >= 8836 && pointer <= 10715) codePoint = 0xe000 - 8836 + pointer
                    else codePoint = lookup(table, pointer)
                }
                if (codePoint !== 0) {
                    out.put(codePoint)
                    continue
                }
                out.put(REPLACEMENT)
                if (byte < 0x80) out.put(byte)
                continue
            }
            if (byte <= 0x80) out.put(byte)
            else if (byte >= 0xa1 && byte <= 0xdf) out.put(0xff61 - 0xa1 + byte)
            else if ((byte >= 0x81 && byte <= 0x9f) || (byte >= 0xe0 && byte <= 0xfc)) lead = byte
            else out.put(REPLACEMENT)
        }
        this.lead = lead
    }

    finish(out: Utf8Sink): void {
        if (this.lead === 0) return
        this.lead = 0
        out.reserve(OUTPUT_SLACK_BYTES)
        out.put(REPLACEMENT)
    }
}

class EucJpDecoder implements LegacyDecoder {
    private readonly table0208 = jis0208()
    private table0212: Uint32Array | undefined
    private lead = 0
    private useJis0212 = false

    decode(bytes: Uint8Array, out: Utf8Sink): void {
        out.reserve(maxDecodedBytes(bytes.length))
        let lead = this.lead
        let useJis0212 = this.useJis0212
        for (let index = 0; index < bytes.length; index++) {
            const byte = bytes[index]
            if (lead === 0x8e && byte >= 0xa1 && byte <= 0xdf) {
                lead = 0
                out.put(0xff61 - 0xa1 + byte)
                continue
            }
            if (lead === 0x8f && byte >= 0xa1 && byte <= 0xfe) {
                useJis0212 = true
                lead = byte
                continue
            }
            if (lead !== 0) {
                const leading = lead
                lead = 0
                let codePoint = 0
                if (leading >= 0xa1 && leading <= 0xfe && byte >= 0xa1 && byte <= 0xfe) {
                    const pointer = (leading - 0xa1) * 94 + byte - 0xa1
                    if (useJis0212) {
                        if (this.table0212 === undefined) this.table0212 = jis0212()
                        codePoint = lookup(this.table0212, pointer)
                    } else {
                        codePoint = lookup(this.table0208, pointer)
                    }
                }
                useJis0212 = false
                if (codePoint !== 0) {
                    out.put(codePoint)
                    continue
                }
                out.put(REPLACEMENT)
                if (byte < 0x80) out.put(byte)
                continue
            }
            if (byte < 0x80) out.put(byte)
            else if (byte === 0x8e || byte === 0x8f || (byte >= 0xa1 && byte <= 0xfe)) lead = byte
            else out.put(REPLACEMENT)
        }
        this.lead = lead
        this.useJis0212 = useJis0212
    }

    finish(out: Utf8Sink): void {
        if (this.lead === 0) return
        this.lead = 0
        this.useJis0212 = false
        out.reserve(OUTPUT_SLACK_BYTES)
        out.put(REPLACEMENT)
    }
}

class EucKrDecoder implements LegacyDecoder {
    private readonly table = eucKr()
    private lead = 0

    decode(bytes: Uint8Array, out: Utf8Sink): void {
        out.reserve(maxDecodedBytes(bytes.length))
        const table = this.table
        let lead = this.lead
        for (let index = 0; index < bytes.length; index++) {
            const byte = bytes[index]
            if (lead !== 0) {
                const leading = lead
                lead = 0
                const codePoint = byte >= 0x41 && byte <= 0xfe ? lookup(table, (leading - 0x81) * 190 + (byte - 0x41)) : 0
                if (codePoint !== 0) {
                    out.put(codePoint)
                    continue
                }
                out.put(REPLACEMENT)
                if (byte < 0x80) out.put(byte)
                continue
            }
            if (byte < 0x80) out.put(byte)
            else if (byte >= 0x81 && byte <= 0xfe) lead = byte
            else out.put(REPLACEMENT)
        }
        this.lead = lead
    }

    finish(out: Utf8Sink): void {
        if (this.lead === 0) return
        this.lead = 0
        out.reserve(OUTPUT_SLACK_BYTES)
        out.put(REPLACEMENT)
    }
}

class Big5Decoder implements LegacyDecoder {
    private readonly table = big5()
    private lead = 0

    decode(bytes: Uint8Array, out: Utf8Sink): void {
        out.reserve(maxDecodedBytes(bytes.length))
        const table = this.table
        let lead = this.lead
        for (let index = 0; index < bytes.length; index++) {
            const byte = bytes[index]
            if (lead !== 0) {
                const leading = lead
                lead = 0
                let codePoint = 0
                if ((byte >= 0x40 && byte <= 0x7e) || (byte >= 0xa1 && byte <= 0xfe)) {
                    const pointer = (leading - 0x81) * 157 + (byte - (byte < 0x7f ? 0x40 : 0x62))
                    if (pointer === 1133 || pointer === 1135 || pointer === 1164 || pointer === 1166) {
                        out.put(pointer < 1150 ? 0xca : 0xea)
                        out.put(pointer === 1133 || pointer === 1164 ? 0x304 : 0x30c)
                        continue
                    }
                    codePoint = lookup(table, pointer)
                }
                if (codePoint !== 0) {
                    out.put(codePoint)
                    continue
                }
                out.put(REPLACEMENT)
                if (byte < 0x80) out.put(byte)
                continue
            }
            if (byte < 0x80) out.put(byte)
            else if (byte >= 0x81 && byte <= 0xfe) lead = byte
            else out.put(REPLACEMENT)
        }
        this.lead = lead
    }

    finish(out: Utf8Sink): void {
        if (this.lead === 0) return
        this.lead = 0
        out.reserve(OUTPUT_SLACK_BYTES)
        out.put(REPLACEMENT)
    }
}

const GB18030_PENDING_QUEUE = 4
const GB18030_LAST_SPECIAL_POINTER = 39419
const GB18030_FIRST_ASTRAL_POINTER = 189000
const GB18030_LAST_POINTER = 1237575
const GB18030_E7C7_POINTER = 7457

class Gb18030Decoder implements LegacyDecoder {
    private readonly table = gb18030()
    private readonly ranges = gb18030RangeTable()
    private first = 0
    private second = 0
    private third = 0
    private readonly queue = new Uint8Array(GB18030_PENDING_QUEUE)
    private queueHead = 0
    private queueTail = 0

    decode(bytes: Uint8Array, out: Utf8Sink): void {
        out.reserve(maxDecodedBytes(bytes.length))
        for (let index = 0; index < bytes.length; index++) {
            const byte = bytes[index]
            if (this.first === 0 && byte < 0x80) {
                out.put(byte)
                continue
            }
            this.feed(byte, out)
            while (this.queueHead < this.queueTail) this.feed(this.queue[this.queueHead++], out)
            this.queueHead = 0
            this.queueTail = 0
        }
    }

    finish(out: Utf8Sink): void {
        if (this.first === 0 && this.second === 0 && this.third === 0) return
        this.first = 0
        this.second = 0
        this.third = 0
        out.reserve(OUTPUT_SLACK_BYTES)
        out.put(REPLACEMENT)
    }

    private restore(byte: number): void {
        this.queue[this.queueTail++] = byte
    }

    private rangeCodePoint(pointer: number): number {
        if ((pointer > GB18030_LAST_SPECIAL_POINTER && pointer < GB18030_FIRST_ASTRAL_POINTER) || pointer > GB18030_LAST_POINTER) return 0
        if (pointer === GB18030_E7C7_POINTER) return 0xe7c7
        const pointers = this.ranges.pointers
        let low = 0
        let high = pointers.length - 1
        while (low < high) {
            const middle = (low + high + 1) >>> 1
            if (pointers[middle] <= pointer) low = middle
            else high = middle - 1
        }
        return this.ranges.codePoints[low] + pointer - pointers[low]
    }

    private feed(byte: number, out: Utf8Sink): void {
        if (this.third !== 0) {
            const first = this.first
            const second = this.second
            const third = this.third
            this.first = 0
            this.second = 0
            this.third = 0
            if (byte < 0x30 || byte > 0x39) {
                this.restore(second)
                this.restore(third)
                this.restore(byte)
                out.put(REPLACEMENT)
                return
            }
            const codePoint = this.rangeCodePoint((first - 0x81) * 12600 + (second - 0x30) * 1260 + (third - 0x81) * 10 + byte - 0x30)
            out.put(codePoint === 0 ? REPLACEMENT : codePoint)
            return
        }
        if (this.second !== 0) {
            if (byte >= 0x81 && byte <= 0xfe) {
                this.third = byte
                return
            }
            const second = this.second
            this.first = 0
            this.second = 0
            this.restore(second)
            this.restore(byte)
            out.put(REPLACEMENT)
            return
        }
        if (this.first !== 0) {
            if (byte >= 0x30 && byte <= 0x39) {
                this.second = byte
                return
            }
            const leading = this.first
            this.first = 0
            let codePoint = 0
            if ((byte >= 0x40 && byte <= 0x7e) || (byte >= 0x80 && byte <= 0xfe)) {
                codePoint = lookup(this.table, (leading - 0x81) * 190 + (byte - (byte < 0x7f ? 0x40 : 0x41)))
            }
            if (codePoint !== 0) {
                out.put(codePoint)
                return
            }
            if (byte < 0x80) this.restore(byte)
            out.put(REPLACEMENT)
            return
        }
        if (byte < 0x80) out.put(byte)
        else if (byte === 0x80) out.put(0x20ac)
        else if (byte <= 0xfe) this.first = byte
        else out.put(REPLACEMENT)
    }
}

class CheckedDecoder implements LegacyDecoder {
    constructor(private readonly inner: LegacyDecoder) {}

    decode(bytes: Uint8Array, out: Utf8Sink): void {
        this.inner.decode(bytes, out)
        out.assertWithinBounds()
    }

    finish(out: Utf8Sink): void {
        this.inner.finish(out)
        out.assertWithinBounds()
    }
}

export function createLegacyDecoder(encoding: LegacyEncoding): LegacyDecoder {
    return new CheckedDecoder(createInnerDecoder(encoding))
}

function createInnerDecoder(encoding: LegacyEncoding): LegacyDecoder {
    switch (encoding) {
        case 'shift_jis':
            return new ShiftJisDecoder()
        case 'euc-jp':
            return new EucJpDecoder()
        case 'gb18030':
            return new Gb18030Decoder()
        case 'big5':
            return new Big5Decoder()
        case 'euc-kr':
            return new EucKrDecoder()
        default:
            return new SingleByteDecoder(encoding)
    }
}

export function decodeLegacy(encoding: LegacyEncoding, bytes: Uint8Array): string {
    const decoder = createLegacyDecoder(encoding)
    const out = new Utf8Sink(maxDecodedBytes(bytes.length))
    decoder.decode(bytes, out)
    decoder.finish(out)
    return out.toString()
}
