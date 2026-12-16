import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { StringDecoder } from 'string_decoder'
import type { LegacyEncoding } from './legacy-decoders'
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

export const TEXT_TEMP_PREFIX = 'xlsx-tools-text-'
export const TRANSCODED_FILE_NAME = 'source-utf8'

/** The code points of the bytes 0x80 to 0x9F in windows-1252, as the WHATWG index gives them. */
export const WINDOWS_1252_HIGH: readonly number[] = [
    0x20ac, 0x0081, 0x201a, 0x0192, 0x201e, 0x2026, 0x2020, 0x2021, 0x02c6, 0x2030, 0x0160, 0x2039, 0x0152, 0x008d, 0x017d, 0x008f,
    0x0090, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x02dc, 0x2122, 0x0161, 0x203a, 0x0153, 0x009d, 0x017e, 0x0178
]

const UTF8_LABELS = ['utf-8', 'utf8', 'unicode-1-1-utf-8']
const WINDOWS_1252_LABELS = [
    'windows-1252', 'cp1252', 'x-cp1252', 'iso-8859-1', 'iso8859-1', 'iso_8859-1', 'latin1', 'l1', 'cp819', 'ibm819', 'csisolatin1',
    'us-ascii', 'ascii', 'ansi_x3.4-1968', 'iso-ir-100'
]
const UTF16LE_LABELS = ['utf-16', 'utf-16le', 'utf16le', 'unicode', 'ucs-2']
const UTF16BE_LABELS = ['utf-16be']
const MAX_LABEL_CHARS = 40

export const TEXT_ENCODING_LABELS: ReadonlyMap<string, TextEncoding> = (() => {
    const map = new Map<string, TextEncoding>()
    for (let index = 0; index < UTF8_LABELS.length; index++) map.set(UTF8_LABELS[index], 'utf8')
    for (let index = 0; index < WINDOWS_1252_LABELS.length; index++) map.set(WINDOWS_1252_LABELS[index], 'windows-1252')
    for (let index = 0; index < UTF16LE_LABELS.length; index++) map.set(UTF16LE_LABELS[index], 'utf16le')
    for (let index = 0; index < UTF16BE_LABELS.length; index++) map.set(UTF16BE_LABELS[index], 'utf16be')
    return map
})()

export const UNSUPPORTED_ENCODING_HINT = 'The reader reads UTF-8, UTF-16 and windows-1252 (Latin-1) text. Open the file in Excel and save it as .xlsx.'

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

/** Turns a latin1 view of bytes (one character for each byte) into the text that the bytes mean. */
export function decodeLatin1View(view: string, encoding: 'utf8' | 'windows-1252'): string {
    if (encoding === 'utf8') {
        if (!hasHighByte(view)) return view
        return Buffer.from(view, 'latin1').toString('utf8')
    }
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

async function writeAll(output: fs.WriteStream, data: string): Promise<void> {
    if (output.write(data, 'utf8')) return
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

/**
 * Copies the bytes [start, end) of a UTF-16 source to a new UTF-8 file in a new temporary directory.
 * The reader needs byte offsets, and in UTF-16 text they are not the offsets of the characters.
 * Returns the directory. The file in it has the name `TRANSCODED_FILE_NAME`.
 */
export async function transcodeUtf16ToUtf8File(
    access: RandomAccess, start: number, end: number, encoding: 'utf16le' | 'utf16be', budget: TextReadBudget | undefined
): Promise<string> {
    const directory = await fs.promises.mkdtemp(path.join(os.tmpdir(), TEXT_TEMP_PREFIX))
    const output = fs.createWriteStream(path.join(directory, TRANSCODED_FILE_NAME))
    output.on('error', () => {})
    try {
        const decoder = new StringDecoder('utf16le')
        const swapper = encoding === 'utf16be' ? new Utf16BigEndianSwapper() : undefined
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
            const text = decoder.write(swapper === undefined ? bytes : swapper.swap(bytes))
            if (text.length > 0) await writeAll(output, text)
            position += length
        }
        const tail = swapper !== undefined && swapper.pendingByte !== -1 ? '�' : decoder.end()
        if (tail.length > 0) await writeAll(output, tail)
        await finishFile(output)
        return directory
    } catch (error) {
        output.destroy()
        await fs.promises.rm(directory, { recursive: true, force: true, maxRetries: 10, retryDelay: 25 })
        throw error
    }
}
