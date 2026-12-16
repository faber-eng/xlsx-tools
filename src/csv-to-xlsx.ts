import { StringDecoder } from 'string_decoder'
import { Writable } from 'stream'
import { CellInput, RowInput } from './table-layout'
import { ConvertError } from './convert-error'
import { CsvParser } from './csv-parser'
import { assertDestination } from './text-output'
import { byteChunks } from './text-source'
import { BOLD_HEADER, SheetOverflow, XlsxTarget, assertSheetOverflow } from './xlsx-target'
import { XlsxSource } from './xlsx-reader'
import { BATCH_CELLS, BATCH_CHARS } from './workbook-writer'
import { XlsxWriteResult, XlsxWriterOptions } from './xlsx-writer'

export interface CsvToXlsxOptions extends Omit<XlsxWriterOptions, 'detectNumbers'> {
    /** One character, or `'auto'`. `'auto'` counts `,`, `;`, tab and `|` outside quotes in the first line (64 KiB at most) and takes the most frequent. The default is `'auto'`. */
    delimiter?: string
    /** The text encoding of the input: `'utf8'`, `'latin1'` or `'utf16le'`. A byte order mark at the start is removed. The default is `'utf8'`. */
    encoding?: 'utf8' | 'latin1' | 'utf16le'
    /** The first record is the header row. It is bold and it stays on the screen when you scroll, unless you set `freezeRows`. The default is true. */
    header?: boolean
    /**
     * Writes numbers, dates, date and time values, and `TRUE` and `FALSE` as typed cells. The default is true.
     * A text stays text when Excel can change it: leading zeros (`007`), more than 11 digits, a `+` sign, spaces, `1e5`, and a date with an offset.
     * Typing uses the same rules as `detectNumbers` of the writer. `detectNumbers` is not an option here, because `types` sets it.
     * With `false` all cells are text.
     */
    types?: boolean
    /** `'error'` throws `SheetRowLimitError` when a sheet is full. `'newSheet'` continues on `Sheet1 (2)`, `Sheet1 (3)` and so on, and repeats the header row. The default is `'error'`. */
    sheetOverflow?: SheetOverflow
    /** Skips lines without any character. A record with one empty quoted field (`""`) is not an empty line. The default is true. */
    skipEmptyLines?: boolean
}

const ROWS_PER_BATCH = 256
const DETECT_BYTES = 65536
const CANDIDATE_DELIMITERS = [',', ';', '\t', '|']
const QUOTE = 34
const CR = 13
const LF = 10
const BYTE_ORDER_MARK = 0xfeff

const dateOnly = /^\d{4}-\d{2}-\d{2}$/
const dateTime = /^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(:\d{2}(\.\d{1,3})?)?$/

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

function checkEncoding(encoding: unknown): 'utf8' | 'latin1' | 'utf16le' {
    if (encoding === undefined) return 'utf8'
    if (encoding !== 'utf8' && encoding !== 'latin1' && encoding !== 'utf16le') {
        throw new ConvertError('BAD_OPTION', 'The encoding must be "utf8", "latin1" or "utf16le"')
    }
    return encoding
}

/**
 * Reads CSV records from a source and gives each one to `onRecord`. The function waits for the promise that `onRecord` returns.
 * It holds one piece of 64 KiB, the parser state, and, before it knows the delimiter, the start of the file (64 KiB at most).
 */
export async function readCsvRecords(
    source: XlsxSource,
    options: { delimiter: string, encoding: 'utf8' | 'latin1' | 'utf16le', skipEmptyLines: boolean },
    onRecord: (record: string[]) => Promise<void> | void
): Promise<void> {
    const decoder = new StringDecoder(options.encoding)
    let parser: CsvParser | undefined
    let head = ''
    let atStart = true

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

    if (options.delimiter !== 'auto') parser = startParser()
    for await (const chunk of byteChunks(source)) {
        let text = decoder.write(chunk)
        if (atStart && text.length > 0) {
            atStart = false
            if (text.charCodeAt(0) === BYTE_ORDER_MARK) text = text.substring(1)
        }
        if (parser === undefined) {
            head += text
            if (head.length < DETECT_BYTES && firstLineEnd(head) === -1) continue
            parser = startParser()
            text = head
            head = ''
        }
        await drain(text)
    }
    let rest = decoder.end()
    if (atStart && rest.charCodeAt(0) === BYTE_ORDER_MARK) rest = rest.substring(1)
    if (parser === undefined) {
        head += rest
        parser = startParser()
        rest = head
    }
    await drain(rest)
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
    const hasHeader = options.header !== false
    const types = options.types !== false
    const target = new XlsxTarget(destination, {
        ...options,
        detectNumbers: types,
        freezeRows: options.freezeRows ?? (hasHeader ? 1 : undefined)
    }, overflow)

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
        await target.abort(error as Error).catch(() => {})
        throw error
    }
}
