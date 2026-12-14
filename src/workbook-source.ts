import * as fs from 'fs'
import * as os from 'os'
import * as path from 'path'
import { Readable, Transform, pipeline } from 'stream'
import type { XlsxSource } from './xlsx-reader'
import { XlsxReadError } from './xlsx-read-error'

export const TEMP_PREFIX = 'xlsx-tools-read-'
export const DETECT_BYTES = 512

export type DetectedFormat = 'xlsx' | 'xls'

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

export const NOT_WORKBOOK_MESSAGE = 'The file is not a zip file or an .xls file. An .xlsx file is a zip file.'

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

function fileSource(file: string, size: number, temporaryDirectory: string | undefined): OpenedSource {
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

function textKind(head: Buffer): 'html' | 'spreadsheetml' | 'xml' | undefined {
    let index = 0
    if (head.length >= 3 && head[0] === 0xef && head[1] === 0xbb && head[2] === 0xbf) index = 3
    while (index < head.length && (head[index] === 0x20 || head[index] === 0x09 || head[index] === 0x0a || head[index] === 0x0d)) index++
    if (index >= head.length || head[index] !== 0x3c) return undefined
    const text = head.toString('latin1').toLowerCase()
    if (text.includes('urn:schemas-microsoft-com:office:spreadsheet') || text.includes('<workbook') || text.includes('mso-application')) return 'spreadsheetml'
    if (text.includes('<html') || text.includes('<!doctype html') || text.includes('<table') || text.includes('<body') || text.includes('<head')) return 'html'
    return 'xml'
}

/**
 * Finds the file format from the first bytes, not from the file name. Throws an `XlsxReadError`
 * for each file that is not an .xlsx file and not an Excel 97-2003 .xls file.
 */
export function detectFormat(head: Buffer): DetectedFormat {
    if (head.length >= 2 && head[0] === 0x50 && head[1] === 0x4b) return 'xlsx'
    if (startsWithCompoundMagic(head)) return 'xls'
    if (startsWithOldBiff(head)) {
        throw new XlsxReadError('UNSUPPORTED',
            `The file is an Excel 2.x, 3.x or 4.x workbook. The reader opens .xlsx files and Excel 97-2003 .xls files (BIFF8). ${FIX_IT}`)
    }
    const kind = textKind(head)
    if (kind === 'html') {
        throw new XlsxReadError('UNSUPPORTED', `The file is an HTML table, not an Excel file. Some programs save HTML with an .xls name. ${FIX_IT}`)
    }
    if (kind === 'spreadsheetml') {
        throw new XlsxReadError('UNSUPPORTED', `The file is a SpreadsheetML 2003 file (XML), not an Excel file. Some programs save it with an .xls name. ${FIX_IT}`)
    }
    if (kind === 'xml') {
        throw new XlsxReadError('UNSUPPORTED', `The file is an HTML or XML file, not an Excel file. Some programs save HTML or XML with an .xls name. ${FIX_IT}`)
    }
    throw new XlsxReadError('NOT_ZIP', NOT_WORKBOOK_MESSAGE)
}
