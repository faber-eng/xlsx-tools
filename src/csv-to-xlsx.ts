import { StringDecoder } from 'string_decoder'
import { Writable } from 'stream'
import { mentionLeftover } from './file-output'
import { CellInput, RowInput } from './table-layout'
import { ConvertError } from './convert-error'
import { CsvParser } from './csv-parser'
import { assertDestination } from './text-output'
import { budgetOf } from './limits'
import { createLegacyDecoder, LegacyDecoder, LegacyEncoding, maxDecodedBytes, Utf8Sink } from './legacy-decoders'
import { READ_BLOCK_BYTES } from './random-access'
import {
    isMultiByteEncoding, labelEncoding, legacyEncodingOf, TEXT_ENCODING_NAMES, TextEncoding, TextEncodingName,
    Utf16BigEndianSwapper
} from './text-encoding'
import { decodeLatin1View, EightBitEncoding } from './latin1-view'
import { assertOtherFile } from './same-file'
import { byteChunks } from './text-source'
import { BOLD_HEADER, SheetOverflow, XlsxTarget, assertSheetOverflow } from './xlsx-target'
import { XlsxSource } from './xlsx-reader'
import { BATCH_CELLS, BATCH_CHARS } from './workbook-writer'
import { COUNT_ALL_CELLS, XlsxWriteResult, XlsxWriterOptions } from './xlsx-writer'

export interface CsvToXlsxOptions extends Omit<XlsxWriterOptions, 'detectNumbers' | 'sheetState' | 'maxHtmlCells' | 'richText'> {
    /** One character, or `'auto'`. `'auto'` counts `,`, `;`, tab and `|` outside quotes in the first line (64 KiB at most) and takes the most frequent. The default is `'auto'`. */
    delimiter?: string
    /**
     * The text encoding of the input. The function accepts the WHATWG labels of UTF-8, UTF-16, all the single-byte encodings, Shift_JIS, EUC-JP, GBK,
     * GB18030, Big5 and EUC-KR in any case (for example `'shift_jis'`, `'sjis'`, `'gb2312'`, `'iso-8859-2'`, `'koi8-r'`), the old names `'utf8'`, `'latin1'` and `'utf16le'`,
     * and `'cp932'`, `'cp936'`, `'cp949'` and `'cp950'`. `'latin1'` is windows-1252: the byte 0x80 is the euro sign.
     * A byte order mark of UTF-8, UTF-16LE or UTF-16BE at the start wins over this option, and the function removes it.
     * A byte that the encoding cannot decode gives U+FFFD. The default is `'utf8'`.
     */
    encoding?: TextEncodingName | 'utf8' | 'latin1' | 'utf16le'
    /** The first record is the header row. It is bold and it stays on the screen when you scroll, unless you set `freezeRows`. The default is true. */
    header?: boolean
    /**
     * Writes numbers, dates, date and time values, and `TRUE` and `FALSE` as typed cells. The default is true.
     * A text stays text when Excel can change it: leading zeros (`007`), more than 11 digits, a `+` sign, spaces and `1e5`. A date and time that ends in `Z` or has an offset (`+05:30`) becomes the UTC date and time, because Excel has no time zones.
     * Typing uses the same rules as `detectNumbers` of the writer. `detectNumbers` is not an option here, because `types` sets it.
     * With `false` all cells are text.
     */
    types?: boolean
    /** `'error'` throws `SheetRowLimitError` when a sheet is full. `'newSheet'` continues on `Sheet1 (2)`, `Sheet1 (3)` and so on, and repeats the header row. The default is `'error'`. */
    sheetOverflow?: SheetOverflow
    /** Skips lines without any character. A record with one empty quoted field (`""`) is not an empty line. The default is true. */
    skipEmptyLines?: boolean
    /**
     * A limit for the cells that the function writes, with the header rows and the cells that fill a short record, over all sheets.
     * Past the limit, the function throws a `WorkbookLimitError` with the code `LIMIT`. The default is 500,000,000. `Infinity` sets no limit.
     * The default is a last stop: a server that reads files from users sets a lower value.
     */
    maxCells?: number
}

const ROWS_PER_BATCH = 256
const DETECT_BYTES = 65536
const CANDIDATE_DELIMITERS = [',', ';', '\t', '|']
const QUOTE = 34
const CR = 13
const LF = 10

const dateOnly = /^\d{4}-\d{2}-\d{2}$/
const dateTime = /^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(:\d{2}(\.\d{1,3})?)?(Z|[+-]\d{2}:?\d{2})?$/

function firstLineEnd(text: string): number {
    let inQuotes = false
    for (let index = 0; index < text.length; index++) {
        const code = text.charCodeAt(index)
        if (code === QUOTE) inQuotes = !inQuotes
        else if (!inQuotes && (code === CR || code === LF)) return index
    }
    return -1
}

function detectDelimiter(head: string): string {
    const end = Math.min(head.length, DETECT_BYTES)
    const counts = [0, 0, 0, 0]
    let inQuotes = false
    for (let index = 0; index < end; index++) {
        const code = head.charCodeAt(index)
        if (code === QUOTE) {
            inQuotes = !inQuotes
        } else if (!inQuotes) {
            if (code === CR || code === LF) break
            const candidate = CANDIDATE_DELIMITERS.indexOf(head[index])
            if (candidate !== -1) counts[candidate]++
        }
    }
    let best = 0
    for (let index = 1; index < counts.length; index++) {
        if (counts[index] > counts[best]) best = index
    }
    return counts[best] === 0 ? ',' : CANDIDATE_DELIMITERS[best]
}

function checkDelimiter(delimiter: unknown): string {
    if (delimiter === undefined) return 'auto'
    if (delimiter === 'auto') return delimiter
    if (typeof delimiter !== 'string' || delimiter.length !== 1) throw new ConvertError('BAD_OPTION', 'The delimiter must be one character, or "auto"')
    const code = delimiter.charCodeAt(0)
    if (code === QUOTE || code === CR || code === LF) throw new ConvertError('BAD_OPTION', 'The delimiter cannot be a quote, CR or LF')
    return delimiter
}

function checkEncoding(encoding: unknown): TextEncoding {
    if (encoding === undefined) return 'utf8'
    const resolved = typeof encoding === 'string' ? labelEncoding(encoding) : undefined
    if (resolved === undefined) throw new ConvertError('BAD_OPTION', `The encoding must be one of: ${TEXT_ENCODING_NAMES.join(', ')}`)
    return resolved
}

function bomOf(head: Buffer): { encoding: TextEncoding, length: number } | undefined {
    if (head.length >= 3 && head[0] === 0xef && head[1] === 0xbb && head[2] === 0xbf) return { encoding: 'utf8', length: 3 }
    if (head.length >= 2 && head[0] === 0xff && head[1] === 0xfe) return { encoding: 'utf16le', length: 2 }
    if (head.length >= 2 && head[0] === 0xfe && head[1] === 0xff) return { encoding: 'utf16be', length: 2 }
    return undefined
}

class CsvDecoder {
    private readonly stringDecoder: StringDecoder | undefined
    private readonly swapper: Utf16BigEndianSwapper | undefined
    private readonly legacy: LegacyDecoder | undefined
    private readonly sink: Utf8Sink | undefined

    constructor(private readonly encoding: TextEncoding) {
        if (encoding === 'utf8') this.stringDecoder = new StringDecoder('utf8')
        else if (encoding === 'utf16le' || encoding === 'utf16be') this.stringDecoder = new StringDecoder('utf16le')
        if (encoding === 'utf16be') this.swapper = new Utf16BigEndianSwapper()
        if (isMultiByteEncoding(encoding)) {
            this.legacy = createLegacyDecoder(legacyEncodingOf(encoding) as LegacyEncoding)
            this.sink = new Utf8Sink(maxDecodedBytes(READ_BLOCK_BYTES))
        }
    }

    write(chunk: Buffer): string {
        if (this.legacy !== undefined && this.sink !== undefined) {
            this.sink.reset()
            this.legacy.decode(chunk, this.sink)
            return this.sink.toString()
        }
        if (this.stringDecoder === undefined) return decodeLatin1View(chunk.toString('latin1'), this.encoding as EightBitEncoding)
        return this.stringDecoder.write(this.swapper === undefined ? chunk : this.swapper.swap(chunk))
    }

    end(): string {
        if (this.legacy !== undefined && this.sink !== undefined) {
            this.sink.reset()
            this.legacy.finish(this.sink)
            return this.sink.toString()
        }
        if (this.stringDecoder === undefined) return ''
        return this.swapper !== undefined && this.swapper.pendingByte !== -1 ? '�' : this.stringDecoder.end()
    }
}

/** Chooses the decoder from the first bytes: a byte order mark wins over the option. Returns the bytes after the mark. */
function openDecoder(first: Buffer, fallback: TextEncoding): { decoder: CsvDecoder, bytes: Buffer } {
    const bom = bomOf(first)
    if (bom === undefined) return { decoder: new CsvDecoder(fallback), bytes: first }
    return { decoder: new CsvDecoder(bom.encoding), bytes: first.subarray(bom.length) }
}

/**
 * Reads CSV records from a source and gives each one to `onRecord`. The function waits for the promise that `onRecord` returns.
 * It holds one piece of 64 KiB, the parser state, and, before it knows the delimiter, the start of the file (64 KiB at most).
 */
export async function readCsvRecords(
    source: XlsxSource,
    options: { delimiter: string, encoding: TextEncoding, skipEmptyLines: boolean },
    onRecord: (record: string[]) => Promise<void> | void
): Promise<void> {
    let decoder: CsvDecoder | undefined
    let parser: CsvParser | undefined
    let head = ''
    let sniffed: Buffer[] = []
    let sniffedBytes = 0

    const startParser = (): CsvParser => new CsvParser(
        (options.delimiter === 'auto' ? detectDelimiter(head) : options.delimiter).charCodeAt(0), options.skipEmptyLines)
    const drain = async (text: string): Promise<void> => {
        const active = parser as CsvParser
        active.feed(text)
        for (let record = active.next(); record !== undefined; record = active.next()) {
            const pending = onRecord(record)
            if (pending !== undefined) await pending
        }
    }
    const takeText = async (text: string): Promise<void> => {
        if (parser === undefined) {
            head += text
            if (head.length < DETECT_BYTES && firstLineEnd(head) === -1) return
            parser = startParser()
            text = head
            head = ''
        }
        await drain(text)
    }
    const startDecoding = async (): Promise<CsvDecoder> => {
        const opened = openDecoder(sniffed.length === 1 ? sniffed[0] : Buffer.concat(sniffed), options.encoding)
        sniffed = []
        await takeText(opened.decoder.write(opened.bytes))
        return opened.decoder
    }

    if (options.delimiter !== 'auto') parser = startParser()
    for await (const chunk of byteChunks(source)) {
        if (decoder !== undefined) {
            await takeText(decoder.write(chunk))
            continue
        }
        sniffed.push(chunk)
        sniffedBytes += chunk.length
        if (sniffedBytes >= 3) decoder = await startDecoding()
    }
    if (decoder === undefined) decoder = await startDecoding()
    const rest = decoder.end()
    if (parser === undefined) {
        head += rest
        parser = startParser()
        await drain(head)
    } else {
        await drain(rest)
    }
    const last = parser.finish()
    if (last !== undefined) {
        const pending = onRecord(last)
        if (pending !== undefined) await pending
    }
}

function typedCell(text: string): CellInput {
    if (text.length === 0) return { value: null }
    const first = text.charCodeAt(0)
    if (first === 84 && text === 'TRUE') return { value: true }
    if (first === 70 && text === 'FALSE') return { value: false }
    if (text.length >= 10 && first >= 48 && first <= 57 && text.charCodeAt(4) === 45 && text.charCodeAt(7) === 45) {
        if (dateOnly.test(text)) return { value: text, type: 'date' }
        if (dateTime.test(text)) return { value: text, type: 'datetime' }
    }
    return { value: text }
}

function fieldCharacters(record: string[]): number {
    let characters = 0
    for (let index = 0; index < record.length; index++) characters += record[index].length
    return characters
}

function bodyRow(record: string[], types: boolean): RowInput {
    const cells: CellInput[] = new Array(record.length)
    if (types) {
        for (let index = 0; index < record.length; index++) cells[index] = typedCell(record[index])
    } else {
        for (let index = 0; index < record.length; index++) cells[index] = { value: record[index] }
    }
    return { cells }
}

function headerRow(record: string[]): RowInput {
    const cells: CellInput[] = new Array(record.length)
    for (let index = 0; index < record.length; index++) cells[index] = { value: record[index], style: BOLD_HEADER }
    return { cells }
}

/**
 * Converts CSV to an .xlsx file with a streaming parser. Memory use does not increase with the number of rows.
 * The function reads the next 64 KiB only after the writer accepts the rows: a slow destination slows the reading.
 *
 * One field has 32,767 characters at most (an Excel cell). A record has 16,384 fields at most and 33,554,432 characters of text at most.
 * Past a limit the function throws a `ConvertError`. An unclosed quote reaches the field limit and fails with a clear message.
 * Text that starts with `=` is always text, never a formula.
 * @param source A file path, a `Buffer`, a `Uint8Array` or a `Readable`.
 * @param destination A file path or a `Writable`.
 */
export async function csvToXlsx(source: XlsxSource, destination: string | Writable, options: CsvToXlsxOptions = {}): Promise<XlsxWriteResult> {
    assertDestination(destination)
    const delimiter = checkDelimiter(options.delimiter)
    const encoding = checkEncoding(options.encoding)
    const overflow = assertSheetOverflow(options.sheetOverflow)
    budgetOf(options.maxCells, 'maxCells')
    assertOtherFile(source, destination)
    const hasHeader = options.header !== false
    const types = options.types !== false
    const writerOptions = {
        ...options,
        [COUNT_ALL_CELLS]: true,
        detectNumbers: types,
        freezeRows: options.freezeRows ?? (hasHeader ? 1 : undefined)
    }
    const target = new XlsxTarget(destination, writerOptions, overflow)

    let batch: RowInput[] = []
    let batchCells = 0
    let batchChars = 0
    let widest = 0
    let header: RowInput | undefined
    const flush = async (): Promise<void> => {
        if (batch.length === 0) return
        const rows = batch
        batch = []
        batchCells = 0
        batchChars = 0
        await target.current.writeRows(rows)
    }
    const add = async (record: string[]): Promise<void> => {
        if (target.needsNextSheet(batch.length)) {
            await flush()
            await target.nextSheet(header)
        }
        batch.push(bodyRow(record, types))
        batchCells += widest
        batchChars += fieldCharacters(record)
        if (batch.length >= ROWS_PER_BATCH || batchCells >= BATCH_CELLS || batchChars >= BATCH_CHARS) await flush()
    }
    const onRecord = (record: string[]): Promise<void> | void => {
        if (record.length > widest) widest = record.length
        if (hasHeader && header === undefined) {
            header = headerRow(record)
            return target.current.writeHeader([header])
        }
        const characters = fieldCharacters(record)
        if (batch.length + 1 < ROWS_PER_BATCH && batchCells + widest < BATCH_CELLS && batchChars + characters < BATCH_CHARS && !target.needsNextSheet(batch.length)) {
            batch.push(bodyRow(record, types))
            batchCells += widest
            batchChars += characters
            return undefined
        }
        return add(record)
    }

    try {
        await readCsvRecords(source, { delimiter, encoding, skipEmptyLines: options.skipEmptyLines !== false }, onRecord)
        await flush()
        return await target.end()
    } catch (error) {
        await target.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
        throw error
    }
}
