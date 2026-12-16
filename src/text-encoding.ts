import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { StringDecoder } from 'string_decoder'
import { createLegacyDecoder, LegacyDecoder, LegacyEncoding, maxDecodedBytes, singleByteTable, Utf8Sink } from './legacy-decoders'
import { RandomAccess, READ_BLOCK_BYTES } from './random-access'
import { spendTextBudget, TextReadBudget } from './text-range'
import { XlsxReadError } from './xlsx-read-error'

export type TextEncoding =
    | 'utf8'
    | 'utf16le'
    | 'utf16be'
    | 'windows-1252'
    | 'windows-1250'
    | 'windows-1251'
    | 'shift_jis'
    | 'euc-jp'
    | 'gbk'
    | 'gb18030'
    | 'big5'
    | 'euc-kr'

/** The canonical names of the text encodings. Each WHATWG label, and the names `cp932`, `cp936`, `cp949` and `cp950`, maps to one of them. */
export type TextEncodingName =
    | 'utf-8'
    | 'utf-16le'
    | 'utf-16be'
    | 'windows-1252'
    | 'windows-1250'
    | 'windows-1251'
    | 'shift_jis'
    | 'euc-jp'
    | 'gbk'
    | 'gb18030'
    | 'big5'
    | 'euc-kr'

export const TEXT_ENCODING_NAMES: readonly TextEncodingName[] = [
    'utf-8', 'utf-16le', 'utf-16be', 'windows-1252', 'windows-1250', 'windows-1251', 'shift_jis', 'euc-jp', 'gbk', 'gb18030', 'big5', 'euc-kr'
]

export const TEXT_TEMP_PREFIX = 'xlsx-tools-text-'
export const TRANSCODED_FILE_NAME = 'source-utf8'

/** The code points of the bytes 0x80 to 0x9F in windows-1252, as the WHATWG index gives them. */
export const WINDOWS_1252_HIGH: readonly number[] = [
    0x20ac, 0x0081, 0x201a, 0x0192, 0x201e, 0x2026, 0x2020, 0x2021, 0x02c6, 0x2030, 0x0160, 0x2039, 0x0152, 0x008d, 0x017d, 0x008f,
    0x0090, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x02dc, 0x2122, 0x0161, 0x203a, 0x0153, 0x009d, 0x017e, 0x0178
]

const MAX_LABEL_CHARS = 40

/** The WHATWG labels, and the names cp932, cp936, cp949 and cp950 that users type often. */
const LABELS_OF: ReadonlyArray<readonly [TextEncoding, readonly string[]]> = [
    ['utf8', ['unicode-1-1-utf-8', 'unicode11utf8', 'unicode20utf8', 'utf-8', 'utf8', 'x-unicode20utf8']],
    ['utf16le', ['csunicode', 'iso-10646-ucs-2', 'ucs-2', 'unicode', 'unicodefeff', 'utf-16', 'utf-16le', 'utf16le']],
    ['utf16be', ['unicodefffe', 'utf-16be']],
    ['windows-1252', [
        'ansi_x3.4-1968', 'ascii', 'cp1252', 'cp819', 'csisolatin1', 'ibm819', 'iso-8859-1', 'iso-ir-100', 'iso8859-1', 'iso88591',
        'iso_8859-1', 'iso_8859-1:1987', 'l1', 'latin1', 'us-ascii', 'windows-1252', 'x-cp1252'
    ]],
    ['windows-1250', ['cp1250', 'windows-1250', 'x-cp1250']],
    ['windows-1251', ['cp1251', 'windows-1251', 'x-cp1251']],
    ['shift_jis', ['cp932', 'csshiftjis', 'ms932', 'ms_kanji', 'shift-jis', 'shift_jis', 'sjis', 'windows-31j', 'x-sjis']],
    ['euc-jp', ['cseucpkdfmtjapanese', 'euc-jp', 'x-euc-jp']],
    ['gbk', ['chinese', 'cp936', 'csgb2312', 'csiso58gb231280', 'gb2312', 'gb_2312', 'gb_2312-80', 'gbk', 'iso-ir-58', 'x-gbk']],
    ['gb18030', ['gb18030']],
    ['big5', ['big5', 'big5-hkscs', 'cn-big5', 'cp950', 'csbig5', 'x-x-big5']],
    ['euc-kr', [
        'cp949', 'cseuckr', 'csksc56011987', 'euc-kr', 'iso-ir-149', 'korean', 'ks_c_5601-1987', 'ks_c_5601-1989', 'ksc5601', 'ksc_5601', 'windows-949'
    ]]
]

export const TEXT_ENCODING_LABELS: ReadonlyMap<string, TextEncoding> = (() => {
    const map = new Map<string, TextEncoding>()
    for (let group = 0; group < LABELS_OF.length; group++) {
        const encoding = LABELS_OF[group][0]
        const labels = LABELS_OF[group][1]
        for (let index = 0; index < labels.length; index++) map.set(labels[index], encoding)
    }
    return map
})()

export const UNSUPPORTED_ENCODING_HINT = 'The reader reads UTF-8, UTF-16, windows-1250, windows-1251, windows-1252, Shift_JIS, EUC-JP, GBK, GB18030, Big5 and EUC-KR text. Open the file in Excel and save it as .xlsx.'

export function utf32Error(): XlsxReadError {
    return new XlsxReadError('UNSUPPORTED', `The file uses UTF-32 text. ${UNSUPPORTED_ENCODING_HINT}`)
}

export function encodingError(label: string): XlsxReadError {
    let shown = ''
    const length = Math.min(label.length, MAX_LABEL_CHARS)
    for (let index = 0; index < length; index++) {
        const code = label.charCodeAt(index)
        shown += code >= 32 && code <= 126 ? label[index] : '?'
    }
    return new XlsxReadError('UNSUPPORTED', `The file uses the text encoding "${shown}". ${UNSUPPORTED_ENCODING_HINT}`)
}

/** The decoder of an encoding that has no fast path. GBK uses the gb18030 decoder, as the WHATWG standard says. */
export function legacyEncodingOf(encoding: TextEncoding): LegacyEncoding | undefined {
    switch (encoding) {
        case 'windows-1250':
        case 'windows-1251':
        case 'windows-1252':
        case 'shift_jis':
        case 'euc-jp':
        case 'gb18030':
        case 'big5':
        case 'euc-kr':
            return encoding
        case 'gbk':
            return 'gb18030'
        default:
            return undefined
    }
}

export function labelEncoding(label: string): TextEncoding | undefined {
    return TEXT_ENCODING_LABELS.get(label.trim().toLowerCase())
}

/** True when the bytes are valid UTF-8. A sequence that the end of the bytes cuts counts as valid. */
export function isValidUtf8Prefix(bytes: Uint8Array): boolean {
    const length = bytes.length
    let index = 0
    while (index < length) {
        const first = bytes[index]
        if (first < 0x80) {
            index++
            continue
        }
        let extra: number
        let minimum: number
        let value: number
        if (first >= 0xc2 && first <= 0xdf) {
            extra = 1
            minimum = 0x80
            value = first & 0x1f
        } else if (first >= 0xe0 && first <= 0xef) {
            extra = 2
            minimum = 0x800
            value = first & 0x0f
        } else if (first >= 0xf0 && first <= 0xf4) {
            extra = 3
            minimum = 0x10000
            value = first & 0x07
        } else {
            return false
        }
        for (let step = 1; step <= extra; step++) {
            if (index + step >= length) return true
            const next = bytes[index + step]
            if ((next & 0xc0) !== 0x80) return false
            value = (value << 6) | (next & 0x3f)
        }
        if (value < minimum || value > 0x10ffff || (value >= 0xd800 && value <= 0xdfff)) return false
        index += extra + 1
    }
    return true
}

function hasHighControl(view: string): boolean {
    const length = view.length
    for (let index = 0; index < length; index++) {
        const code = view.charCodeAt(index)
        if (code >= 0x80 && code <= 0x9f) return true
    }
    return false
}

const highByte = /[\u0080-\uffff]/

function hasHighByte(view: string): boolean {
    return highByte.test(view)
}

export type EightBitEncoding = 'utf8' | 'windows-1250' | 'windows-1251' | 'windows-1252'

const highHalves = new Map<string, string[]>()

function highHalf(encoding: 'windows-1250' | 'windows-1251'): string[] {
    let half = highHalves.get(encoding)
    if (half === undefined) {
        const table = singleByteTable(encoding)
        half = new Array<string>(128)
        for (let index = 0; index < 128; index++) half[index] = String.fromCharCode(table[index])
        highHalves.set(encoding, half)
    }
    return half
}

export function isSingleByteEncoding(encoding: TextEncoding): encoding is 'windows-1250' | 'windows-1251' | 'windows-1252' {
    return encoding === 'windows-1250' || encoding === 'windows-1251' || encoding === 'windows-1252'
}

export function isMultiByteEncoding(encoding: TextEncoding): boolean {
    return encoding === 'shift_jis' || encoding === 'euc-jp' || encoding === 'gbk' || encoding === 'gb18030' || encoding === 'big5' || encoding === 'euc-kr'
}

/** Turns a latin1 view of bytes (one character for each byte) into the text that the bytes mean. */
export function decodeLatin1View(view: string, encoding: EightBitEncoding): string {
    if (encoding === 'utf8') {
        if (!hasHighByte(view)) return view
        return Buffer.from(view, 'latin1').toString('utf8')
    }
    if (encoding === 'windows-1252') {
        if (!hasHighControl(view)) return view
        let result = ''
        let last = 0
        const length = view.length
        for (let index = 0; index < length; index++) {
            const code = view.charCodeAt(index)
            if (code >= 0x80 && code <= 0x9f) {
                result += view.substring(last, index) + String.fromCharCode(WINDOWS_1252_HIGH[code - 0x80])
                last = index + 1
            }
        }
        return result + view.substring(last)
    }
    if (!hasHighByte(view)) return view
    const half = highHalf(encoding)
    let result = ''
    let last = 0
    const length = view.length
    for (let index = 0; index < length; index++) {
        const code = view.charCodeAt(index)
        if (code >= 0x80) {
            result += view.substring(last, index) + half[code - 0x80]
            last = index + 1
        }
    }
    return result + view.substring(last)
}

/** Swaps each byte pair of a big-endian UTF-16 block. The function keeps an odd last byte for the next call. */
export class Utf16BigEndianSwapper {
    private carry = -1

    swap(block: Buffer): Buffer {
        let source = block
        if (this.carry !== -1) {
            source = Buffer.concat([Buffer.from([this.carry]), block])
            this.carry = -1
        }
        let usable = source.length
        if (usable % 2 === 1) {
            usable--
            this.carry = source[usable]
        }
        const result = Buffer.allocUnsafe(usable)
        for (let index = 0; index < usable; index += 2) {
            result[index] = source[index + 1]
            result[index + 1] = source[index]
        }
        return result
    }

    get pendingByte(): number {
        return this.carry
    }
}

/** Decodes UTF-16 bytes to text. An odd last byte gives U+FFFD. */
export function decodeUtf16(bytes: Buffer, encoding: 'utf16le' | 'utf16be'): string {
    const decoder = new StringDecoder('utf16le')
    if (encoding === 'utf16le') return decoder.write(bytes) + decoder.end()
    const swapper = new Utf16BigEndianSwapper()
    const text = decoder.write(swapper.swap(bytes))
    return swapper.pendingByte === -1 ? text + decoder.end() : text + '�'
}

async function writeAll(output: fs.WriteStream, data: string | Uint8Array): Promise<void> {
    if (typeof data === 'string' ? output.write(data, 'utf8') : output.write(data)) return
    await new Promise<void>((resolve, reject) => {
        const onError = (error: Error): void => reject(error)
        output.once('error', onError)
        output.once('drain', () => {
            output.removeListener('error', onError)
            resolve()
        })
    })
}

function finishFile(output: fs.WriteStream): Promise<void> {
    return new Promise<void>((resolve, reject) => {
        output.once('error', reject)
        output.end(() => resolve())
    })
}

/** Turns the blocks of a source into UTF-8, with state between the blocks. */
export interface BlockTranscoder {
    write(block: Buffer): string | Uint8Array
    end(): string | Uint8Array
}

export class Utf16Transcoder implements BlockTranscoder {
    private readonly decoder = new StringDecoder('utf16le')
    private readonly swapper: Utf16BigEndianSwapper | undefined

    constructor(encoding: 'utf16le' | 'utf16be') {
        if (encoding === 'utf16be') this.swapper = new Utf16BigEndianSwapper()
    }

    write(block: Buffer): string {
        return this.decoder.write(this.swapper === undefined ? block : this.swapper.swap(block))
    }

    end(): string {
        return this.swapper !== undefined && this.swapper.pendingByte !== -1 ? '\ufffd' : this.decoder.end()
    }
}

/** The output is a copy, because the file stream can keep it after the next block. */
export class LegacyTranscoder implements BlockTranscoder {
    private readonly decoder: LegacyDecoder
    private readonly sink = new Utf8Sink(maxDecodedBytes(READ_BLOCK_BYTES))

    constructor(encoding: TextEncoding) {
        this.decoder = createLegacyDecoder(legacyEncodingOf(encoding) as LegacyEncoding)
    }

    write(block: Buffer): Uint8Array {
        this.sink.reset()
        this.decoder.decode(block, this.sink)
        return Buffer.from(this.sink.bytes.subarray(0, this.sink.length))
    }

    end(): Uint8Array {
        this.sink.reset()
        this.decoder.finish(this.sink)
        return Buffer.from(this.sink.bytes.subarray(0, this.sink.length))
    }
}

/** The transcoder of an encoding that the tokenizers cannot read from a latin1 view. Undefined for UTF-8 and the single-byte encodings. */
export function transcoderFor(encoding: TextEncoding): BlockTranscoder | undefined {
    if (encoding === 'utf16le' || encoding === 'utf16be') return new Utf16Transcoder(encoding)
    if (isMultiByteEncoding(encoding)) return new LegacyTranscoder(encoding)
    return undefined
}

/**
 * Copies the bytes [start, end) of a source to a new UTF-8 file in a new temporary directory.
 * The reader needs byte offsets, and in UTF-16 and multi-byte text they are not the offsets of the characters.
 * The file has at most 3 bytes for each input byte, plus 3. The pass counts the input bytes against the budget.
 * Returns the directory. The file in it has the name `TRANSCODED_FILE_NAME`.
 */
export async function transcodeToUtf8File(
    access: RandomAccess, start: number, end: number, transcoder: BlockTranscoder, budget: TextReadBudget | undefined
): Promise<string> {
    const directory = await fs.promises.mkdtemp(path.join(os.tmpdir(), TEXT_TEMP_PREFIX))
    const output = fs.createWriteStream(path.join(directory, TRANSCODED_FILE_NAME))
    output.on('error', () => {})
    try {
        const block = Buffer.allocUnsafe(READ_BLOCK_BYTES)
        let position = start
        while (position < end) {
            const length = Math.min(READ_BLOCK_BYTES, end - position)
            spendTextBudget(budget, length)
            const view = access.view(position, length)
            let bytes: Buffer
            if (view !== undefined) {
                bytes = view
            } else {
                await access.readInto(block, length, position)
                bytes = block.subarray(0, length)
            }
            const converted = transcoder.write(bytes)
            if (converted.length > 0) await writeAll(output, converted)
            position += length
        }
        const tail = transcoder.end()
        if (tail.length > 0) await writeAll(output, tail)
        await finishFile(output)
        return directory
    } catch (error) {
        output.destroy()
        await fs.promises.rm(directory, { recursive: true, force: true, maxRetries: 10, retryDelay: 25 })
        throw error
    }
}
