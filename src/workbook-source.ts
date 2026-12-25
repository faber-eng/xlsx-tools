import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable, Transform, pipeline } from 'stream'
import type { XlsxSource } from './xlsx-reader'
import { decodeUtf16, encodingError, isValidUtf8Prefix, labelEncoding, TextEncoding, utf32Error } from './text-encoding'
import { XlsxReadError } from './xlsx-read-error'
import { absolutePath } from './absolute-path'

export const TEMP_PREFIX = 'xlsx-tools-read-'
export const DETECT_BYTES = 512
export const TEXT_DETECT_BYTES = 4096
export const ENCODING_SNIFF_BYTES = 65536

export type DetectedFormat = 'xlsx' | 'xls' | 'html' | 'spreadsheetml' | 'tsv'

export interface DetectedSource {
    readonly format: DetectedFormat
    /** Undefined for xlsx and xls. */
    readonly encoding: TextEncoding | undefined
    /** 0, 2 or 3. The readers start after the byte order mark. */
    readonly bomLength: number
}

export interface OpenedSource {
    /** The file path, or the temporary file of a stream. Undefined for a Buffer. */
    readonly path: string | undefined
    /** The bytes of a Buffer or Uint8Array source, without a copy. */
    readonly buffer: Buffer | undefined
    readonly size: number
    readonly temporaryDirectory: string | undefined
    /** The first `min(length, size)` bytes. */
    head(length: number): Promise<Buffer>
    /** Removes the temporary directory of a stream source. */
    dispose(): Promise<void>
}

const COMPOUND_FILE_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const OLD_BIFF_IDS = [0x0009, 0x0209, 0x0409, 0x0809]
const FIX_IT = 'Open the file in Excel and save it as .xlsx.'
const ODS_OFFICE_NAMESPACE = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0'

export const NOT_WORKBOOK_MESSAGE =
    'The file is not a workbook. The reader opens .xlsx files, .xls files (Excel 97-2003), .ods files, HTML tables, SpreadsheetML 2003 files and tab-separated text.'
export const XML_NOT_SPREADSHEETML_MESSAGE =
    'The file is an XML file, but not a SpreadsheetML 2003 workbook. Open the file in a spreadsheet program and save it as .xlsx or .ods.'
export const FLAT_ODS_MESSAGE = 'The file is a flat OpenDocument file (.fods). Open it in LibreOffice and save it as .ods.'
export const XLSX_WORKBOOK_PART_MESSAGE =
    'The file is the workbook part (xl/workbook.xml) of an .xlsx file. It has no cells. Open the .xlsx file that contains it.'
export const CSV_MESSAGE = 'The file is comma-separated or semicolon-separated text, not a workbook. Use csvToXlsx, or the command convert with --from csv.'

export function removeTemporaryDirectory(directory: string): Promise<void> {
    return fs.promises.rm(directory, { recursive: true, force: true, maxRetries: 10, retryDelay: 25 })
}

function isReadable(source: unknown): source is Readable {
    return typeof source === 'object' && source !== null && typeof (source as Readable).pipe === 'function'
}

function sourceLimitError(limit: number): XlsxReadError {
    return new XlsxReadError('LIMIT', `The source is larger than ${limit} bytes. This is the maxSourceBytes limit.`)
}

function sizeLimiter(limit: number): Transform {
    let total = 0
    return new Transform({
        transform(chunk: Buffer, _encoding, callback) {
            total += chunk.length
            if (total > limit) callback(sourceLimitError(limit))
            else callback(null, chunk)
        }
    })
}

function copyToTemporaryFile(readable: Readable, directory: string, limit: number | undefined): Promise<string> {
    const file = path.join(directory, 'source')
    const output = fs.createWriteStream(file)
    return new Promise((resolve, reject) => {
        const done = (error: NodeJS.ErrnoException | null | undefined): void => {
            if (error instanceof XlsxReadError) reject(error)
            else if (error) reject(new XlsxReadError('IO', `Cannot copy the input stream to a temporary file: ${error.message}`, error))
            else resolve(file)
        }
        if (limit === undefined) pipeline(readable, output, done)
        else pipeline(readable, sizeLimiter(limit), output, done)
    })
}

async function statFile(file: string): Promise<number> {
    try {
        const stat = await fs.promises.stat(file)
        if (!stat.isFile()) throw new XlsxReadError('IO', `${file} is not a file`)
        return stat.size
    } catch (error) {
        if (error instanceof XlsxReadError) throw error
        throw new XlsxReadError('IO', `Cannot read ${file}: ${(error as Error).message}`, error)
    }
}

async function readHead(file: string, length: number): Promise<Buffer> {
    let handle: fs.promises.FileHandle | undefined
    try {
        handle = await fs.promises.open(file, 'r')
        const buffer = Buffer.allocUnsafe(length)
        let filled = 0
        while (filled < length) {
            const { bytesRead } = await handle.read(buffer, filled, length - filled, filled)
            if (bytesRead === 0) break
            filled += bytesRead
        }
        return buffer.subarray(0, filled)
    } catch (error) {
        throw new XlsxReadError('IO', `Cannot read ${file}: ${(error as Error).message}`, error)
    } finally {
        if (handle !== undefined) await handle.close()
    }
}

function fileSource(source: string, size: number, temporaryDirectory: string | undefined): OpenedSource {
    const file = absolutePath(source)
    return {
        path: file,
        buffer: undefined,
        size,
        temporaryDirectory,
        head: length => readHead(file, Math.min(length, size)),
        dispose: async () => {
            if (temporaryDirectory !== undefined) await removeTemporaryDirectory(temporaryDirectory)
        }
    }
}

function checkSize(size: number, limit: number | undefined): number {
    if (limit !== undefined && size > limit) throw sourceLimitError(limit)
    return size
}

/**
 * Gives random access to a source. A path or a Buffer needs no copy. A `Readable` cannot seek, and the
 * compound file tables can be anywhere in the file, so the function copies it to a temporary file on
 * disk with backpressure. It never copies a stream to memory. The copy has no size limit unless `maxSourceBytes` is set.
 */
export async function openSource(source: XlsxSource, maxSourceBytes?: number): Promise<OpenedSource> {
    if (typeof source === 'string') return fileSource(source, checkSize(await statFile(source), maxSourceBytes), undefined)
    if (isReadable(source)) {
        const directory = await fs.promises.mkdtemp(path.join(os.tmpdir(), TEMP_PREFIX))
        try {
            const file = await copyToTemporaryFile(source, directory, maxSourceBytes)
            return fileSource(file, await statFile(file), directory)
        } catch (error) {
            await removeTemporaryDirectory(directory)
            throw error
        }
    }
    if (source instanceof Uint8Array) {
        const buffer = Buffer.isBuffer(source) ? source : Buffer.from(source.buffer, source.byteOffset, source.byteLength)
        checkSize(buffer.length, maxSourceBytes)
        return {
            path: undefined,
            buffer,
            size: buffer.length,
            temporaryDirectory: undefined,
            head: async length => buffer.subarray(0, Math.min(length, buffer.length)),
            dispose: async () => {}
        }
    }
    throw new TypeError('The source must be a file path, a Buffer, a Uint8Array or a Readable stream')
}

function startsWithCompoundMagic(head: Buffer): boolean {
    if (head.length < COMPOUND_FILE_MAGIC.length) return false
    for (let index = 0; index < COMPOUND_FILE_MAGIC.length; index++) {
        if (head[index] !== COMPOUND_FILE_MAGIC[index]) return false
    }
    return true
}

function startsWithOldBiff(head: Buffer): boolean {
    if (head.length < 4) return false
    const length = head.readUInt16LE(2)
    return OLD_BIFF_IDS.includes(head.readUInt16LE(0)) && length >= 4 && length <= 20
}

const HTML_ELEMENTS: ReadonlySet<string> = new Set([
    'html', 'head', 'body', 'table', 'meta', 'title', 'style', 'link', 'script', 'div', 'p', 'span', 'font', 'center', 'b', 'br',
    'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'tr', 'td'
])

interface FirstElement {
    name: string
    doctype: string | undefined
}

function isTextSpace(code: number): boolean {
    return code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d || code === 0x0c
}

function firstElement(text: string): FirstElement | undefined {
    let doctype: string | undefined
    let position = 0
    const length = text.length
    for (;;) {
        position = text.indexOf('<', position)
        if (position === -1 || position + 1 >= length) return undefined
        const kind = text.charCodeAt(position + 1)
        if (kind === 63) {
            const end = text.indexOf('?>', position + 2)
            if (end === -1) return undefined
            position = end + 2
        } else if (kind === 33) {
            if (text.startsWith('<!--', position)) {
                const end = text.indexOf('-->', position + 4)
                if (end === -1) return undefined
                position = end + 3
            } else {
                const end = text.indexOf('>', position + 2)
                if (end === -1) return undefined
                if (text.substr(position + 2, 7).toLowerCase() === 'doctype') {
                    doctype = text.substring(position + 9, end).trim().split(/\s+/, 1)[0].toLowerCase()
                }
                position = end + 1
            }
        } else {
            let end = position + 1
            while (end < length) {
                const code = text.charCodeAt(end)
                if (code === 62 || code === 47 || isTextSpace(code)) break
                end++
            }
            if (end >= length) return undefined
            const name = text.substring(position + 1, end)
            const colon = name.indexOf(':')
            return { name: (colon === -1 ? name : name.substring(colon + 1)).toLowerCase(), doctype }
        }
    }
}

function isXlsxWorkbookPart(lowerText: string): boolean {
    return !lowerText.includes('urn:schemas-microsoft-com:office:spreadsheet') &&
        (lowerText.includes('schemas.openxmlformats.org/spreadsheetml/2006/main') || lowerText.includes('purl.oclc.org/ooxml/spreadsheetml/main'))
}

function headText(head: Buffer, encoding: TextEncoding | undefined, bomLength: number): string {
    const bytes = head.subarray(bomLength)
    if (encoding === 'utf16le' || encoding === 'utf16be') return decodeUtf16(bytes, encoding)
    return bytes.toString('latin1')
}

function utf16WithoutBom(head: Buffer): 'utf16le' | 'utf16be' | undefined {
    for (let index = 0; index + 1 < head.length; index += 2) {
        const low = head[index]
        const high = head[index + 1]
        if (low === 0x3c && high === 0) return 'utf16le'
        if (low === 0 && high === 0x3c) return 'utf16be'
        const spaceLittle = high === 0 && isTextSpace(low)
        const spaceBig = low === 0 && isTextSpace(high)
        if (!spaceLittle && !spaceBig) return undefined
    }
    return undefined
}

function declaredEncoding(label: string): TextEncoding {
    const encoding = labelEncoding(label)
    if (encoding === undefined) throw encodingError(label)
    return encoding === 'utf16le' || encoding === 'utf16be' ? 'utf8' : encoding
}

function xmlDeclaredLabel(text: string): string | undefined {
    if (!text.startsWith('<?xml')) return undefined
    const end = text.indexOf('?>')
    const declaration = end === -1 ? text : text.substring(0, end)
    const match = /\sencoding\s*=\s*["']([^"']*)["']/i.exec(declaration)
    return match === null ? undefined : match[1]
}

function metaDeclaredLabel(text: string): string | undefined {
    const tagPattern = /<meta\b[^>]*>/gi
    for (let match = tagPattern.exec(text); match !== null; match = tagPattern.exec(text)) {
        const charset = /charset\s*=\s*["']?\s*([^\s"';>\/]+)/i.exec(match[0])
        if (charset !== null) return charset[1]
    }
    return undefined
}

function sniffedEncoding(head: Buffer, bomLength: number): TextEncoding {
    return isValidUtf8Prefix(head.subarray(bomLength, Math.min(head.length, ENCODING_SNIFF_BYTES))) ? 'utf8' : 'windows-1252'
}

function hasControlCharacters(line: string): boolean {
    for (let index = 0; index < line.length; index++) {
        const code = line.charCodeAt(index)
        if (code < 32 && code !== 9 && code !== 10 && code !== 13) return true
    }
    return false
}

function isUtf32Mark(head: Buffer): boolean {
    if (head.length < 4) return false
    return (head[0] === 0xff && head[1] === 0xfe && head[2] === 0 && head[3] === 0) ||
        (head[0] === 0 && head[1] === 0 && head[2] === 0xfe && head[3] === 0xff)
}

function textSource(head: Buffer, requested: TextEncoding | undefined): DetectedSource {
    if (isUtf32Mark(head)) throw utf32Error()
    let encoding: TextEncoding | undefined
    let bomLength = 0
    if (head.length >= 3 && head[0] === 0xef && head[1] === 0xbb && head[2] === 0xbf) {
        encoding = 'utf8'
        bomLength = 3
    } else if (head.length >= 2 && head[0] === 0xff && head[1] === 0xfe) {
        encoding = 'utf16le'
        bomLength = 2
    } else if (head.length >= 2 && head[0] === 0xfe && head[1] === 0xff) {
        encoding = 'utf16be'
        bomLength = 2
    }
    if (encoding === undefined) encoding = requested ?? utf16WithoutBom(head)
    const hasMark = encoding !== undefined
    const text = headText(head, encoding, bomLength)
    let start = 0
    while (start < text.length && isTextSpace(text.charCodeAt(start))) start++
    const window = text.substring(start, start + TEXT_DETECT_BYTES)
    const lower = window.toLowerCase()
    let format: DetectedFormat | undefined
    if (window.charCodeAt(0) === 0x3c) {
        const element = firstElement(window)
        if (element !== undefined) {
            if (element.name === 'workbook') {
                if (isXlsxWorkbookPart(lower)) throw new XlsxReadError('UNSUPPORTED', XLSX_WORKBOOK_PART_MESSAGE)
                format = 'spreadsheetml'
            }
            else if (element.name === 'document' && lower.includes(ODS_OFFICE_NAMESPACE)) throw new XlsxReadError('UNSUPPORTED', FLAT_ODS_MESSAGE)
            else if (HTML_ELEMENTS.has(element.name) || element.doctype === 'html') format = 'html'
        } else if (lower.includes('urn:schemas-microsoft-com:office:spreadsheet')) {
            format = 'spreadsheetml'
        } else if (lower.includes('<table') || lower.includes('<html')) {
            format = 'html'
        }
        if (format === undefined) throw new XlsxReadError('UNSUPPORTED', XML_NOT_SPREADSHEETML_MESSAGE)
    } else if (lower.includes('<table') || lower.includes('<html')) {
        format = 'html'
    }
    if (format !== undefined) {
        if (!hasMark) {
            const label = format === 'spreadsheetml' ? xmlDeclaredLabel(window) : metaDeclaredLabel(window)
            if (label !== undefined) encoding = declaredEncoding(label)
            else encoding = format === 'spreadsheetml' ? 'utf8' : sniffedEncoding(head, 0)
        }
        return { format, encoding, bomLength }
    }
    const sniffed = text.length > ENCODING_SNIFF_BYTES ? text.substring(0, ENCODING_SNIFF_BYTES) : text
    const lineEnd = sniffed.indexOf('\n')
    const line = lineEnd === -1 ? sniffed : sniffed.substring(0, lineEnd)
    if (line.indexOf('\t') !== -1 && sniffed.indexOf('\u0000') === -1) {
        return { format: 'tsv', encoding: encoding ?? sniffedEncoding(head, 0), bomLength }
    }
    if ((line.indexOf(',') !== -1 || line.indexOf(';') !== -1) && !hasControlCharacters(line)) {
        throw new XlsxReadError('UNSUPPORTED', CSV_MESSAGE)
    }
    throw new XlsxReadError('NOT_ZIP', NOT_WORKBOOK_MESSAGE)
}

/**
 * Finds the file format and the text encoding from the first bytes, not from the file name. `head` is the first
 * min(65,536, size) bytes. `requested` is the encoding that the caller chose. A byte order mark wins over it, and it wins over the
 * declaration in the file and over the sniff. Throws an `XlsxReadError` for each file that the reader cannot open.
 */
export function detectSource(head: Buffer, requested?: TextEncoding): DetectedSource {
    if (head.length >= 2 && head[0] === 0x50 && head[1] === 0x4b) return { format: 'xlsx', encoding: undefined, bomLength: 0 }
    if (startsWithCompoundMagic(head)) return { format: 'xls', encoding: undefined, bomLength: 0 }
    if (startsWithOldBiff(head)) {
        throw new XlsxReadError('UNSUPPORTED',
            `The file is an Excel 2.x, 3.x or 4.x workbook. The reader opens .xlsx files and Excel 97-2003 .xls files (BIFF8). ${FIX_IT}`)
    }
    return textSource(head, requested)
}

/** The format part of `detectSource`. */
export function detectFormat(head: Buffer): DetectedFormat {
    return detectSource(head).format
}
