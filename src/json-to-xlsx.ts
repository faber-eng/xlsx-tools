import { Writable } from 'stream'
import { mentionLeftover } from './file-output'
import { ConvertError } from './convert-error'
import { JSON_MAX_RECORD_BYTES, JsonFormat, JsonRecordScanner } from './json-scanner'
import { EXCEL_MAX_COLUMNS, RowInput } from './table-layout'
import { assertDestination } from './text-output'
import { budgetOf } from './limits'
import { assertOtherFile } from './same-file'
import { byteChunks } from './text-source'
import { BOLD_HEADER, SheetOverflow, XlsxTarget, assertSheetOverflow } from './xlsx-target'
import { XlsxSource } from './xlsx-reader'
import { BATCH_CELLS, BATCH_CHARS, BATCH_VALUES } from './workbook-writer'
import { COUNT_ALL_CELLS, ObjectColumn, XlsxWriteResult, XlsxWriterOptions, objectHeaderRow } from './xlsx-writer'

export interface JsonToXlsxOptions extends Omit<XlsxWriterOptions, 'detectNumbers' | 'sheetState' | 'maxHtmlCells' | 'richText'> {
    /** `'array'` is one JSON array of objects. `'ndjson'` is one object on each line. `'auto'` reads the first byte that is not a space: `[` means an array. The default is `'auto'`. */
    format?: 'auto' | 'array' | 'ndjson'
    /**
     * The key, header, type and format of each column (`writeObjects` columns). The default is the keys of the first object, in the order of the text.
     * With this option, keys that are not in a column are not written.
     */
    objectColumns?: readonly ObjectColumn[]
    /**
     * Without `objectColumns`: what to do when a later object has a key that the first object does not have.
     * `'error'` throws `ConvertError` with the code `UNKNOWN_KEY`, so no value is lost without a message. `'ignore'` does not write the key. The default is `'error'`.
     */
    extraKeys?: 'error' | 'ignore'
    /**
     * Types text: a number in a string becomes a number (the `detectNumbers` rules, so `007` stays text), and a column whose first value looks like
     * `YYYY-MM-DD` or `YYYY-MM-DD HH:MM:SS` gets the date type. A time that ends in `Z` or has an offset becomes the UTC date and time. JSON has its own types, so the default is false and a string stays text.
     */
    types?: boolean
    /** The size limit for one object, in bytes of UTF-8. The default is 16,777,216 (16 MiB). */
    maxRecordBytes?: number
    /** `'error'` throws `SheetRowLimitError` when a sheet is full. `'newSheet'` continues on `Sheet1 (2)`, `Sheet1 (3)` and so on, and repeats the header row. The default is `'error'`. */
    sheetOverflow?: SheetOverflow
    /**
     * A limit for the cells that the function writes, with the header rows and the empty cells of a missing key, over all sheets.
     * Past the limit, the function throws a `WorkbookLimitError` with the code `LIMIT`. The default is 500,000,000. `Infinity` sets no limit.
     * The default is a last stop: a server that reads files from users sets a lower value.
     */
    maxCells?: number
}

const ROWS_PER_BATCH = 256
const dateOnly = /^\d{4}-\d{2}-\d{2}$/
const dateTime = /^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(:\d{2}(\.\d{1,3})?)?(Z|[+-]\d{2}:?\d{2})?$/

function checkFormat(format: unknown): JsonFormat | 'auto' {
    if (format === undefined) return 'auto'
    if (format !== 'auto' && format !== 'array' && format !== 'ndjson') {
        throw new ConvertError('BAD_OPTION', 'The format option must be "auto", "array" or "ndjson"')
    }
    return format
}

function checkMaxRecordBytes(value: unknown): number {
    if (value === undefined) return JSON_MAX_RECORD_BYTES
    if (typeof value !== 'number' || !Number.isInteger(value) || value < 2) {
        throw new ConvertError('BAD_OPTION', 'The maxRecordBytes option must be a whole number of 2 or more')
    }
    return value
}

function columnsFromObject(keys: readonly string[], first: Record<string, unknown>, types: boolean): ObjectColumn[] {
    const columns: ObjectColumn[] = new Array(keys.length)
    for (let index = 0; index < keys.length; index++) {
        const column: ObjectColumn = { key: keys[index] }
        const value = first[keys[index]]
        if (types && typeof value === 'string') {
            if (dateOnly.test(value)) column.type = 'date'
            else if (dateTime.test(value)) column.type = 'datetime'
        }
        columns[index] = column
    }
    return columns
}

/**
 * Converts a JSON array of objects, or NDJSON, to an .xlsx file. Memory use does not increase with the number of objects.
 * A scanner finds each top-level object, and `JSON.parse` reads only that object. The function waits for the writer between batches,
 * so a slow destination slows the reading.
 *
 * One object has 16 MiB at most (`maxRecordBytes`) and 64 levels of nesting at most. Past a limit, or for bad JSON,
 * the function throws a `ConvertError` that names the object number. JSON input must be UTF-8.
 * A nested object or array becomes JSON text in its cell. A text that starts with `=` is always text, never a formula.
 * @param source A file path, a `Buffer`, a `Uint8Array` or a `Readable`.
 * @param destination A file path or a `Writable`.
 */
export async function jsonToXlsx(source: XlsxSource, destination: string | Writable, options: JsonToXlsxOptions = {}): Promise<XlsxWriteResult> {
    assertDestination(destination)
    const scanner = new JsonRecordScanner(checkFormat(options.format), checkMaxRecordBytes(options.maxRecordBytes))
    const overflow = assertSheetOverflow(options.sheetOverflow)
    const types = options.types === true
    budgetOf(options.maxCells, 'maxCells')
    assertOtherFile(source, destination)
    const writerOptions = { ...options, [COUNT_ALL_CELLS]: true, detectNumbers: types, freezeRows: options.freezeRows ?? 1 }
    const target = new XlsxTarget(destination, writerOptions, overflow)

    let columns: readonly ObjectColumn[] | undefined
    let knownKeys: Set<string> | undefined
    let recordNumber = 0
    const extraKeys = options.extraKeys ?? 'error'
    if (extraKeys !== 'error' && extraKeys !== 'ignore') throw new ConvertError('BAD_OPTION', `extraKeys must be 'error' or 'ignore'`)
    let header: RowInput | undefined
    let batch: Record<string, unknown>[] = []
    let batchCells = 0
    let batchBytes = 0
    let batchValues = 0
    const flush = async (): Promise<void> => {
        if (batch.length === 0) return
        const objects = batch
        batch = []
        batchCells = 0
        batchBytes = 0
        batchValues = 0
        await target.current.writeObjects(objects, columns)
    }
    const startColumns = (first: Record<string, unknown>): Promise<void> => {
        const given = options.objectColumns
        const active = given !== undefined ? given : columnsFromObject(scanner.firstRecordKeys as string[], first, types)
        if (active.length === 0) throw new ConvertError('BAD_VALUE', 'The first object has no keys. Set the objectColumns option.', 1)
        if (active.length > EXCEL_MAX_COLUMNS) {
            throw new ConvertError('TOO_MANY_FIELDS', `The objects have more than ${EXCEL_MAX_COLUMNS} keys. Excel cannot show more columns.`, 1)
        }
        columns = active
        if (given === undefined && extraKeys === 'error') {
            knownKeys = new Set()
            for (let index = 0; index < active.length; index++) knownKeys.add(active[index].key)
        }
        header = objectHeaderRow(active, BOLD_HEADER)
        return target.current.writeHeader([header])
    }
    const add = async (object: Record<string, unknown>): Promise<void> => {
        recordNumber++
        if (knownKeys !== undefined) {
            for (const key in object) {
                if (!knownKeys.has(key)) {
                    throw new ConvertError('UNKNOWN_KEY', `Object ${recordNumber} has the key "${key}", which the first object does not have. Set objectColumns, or set extraKeys to 'ignore'.`, recordNumber)
                }
            }
        }
        if (target.needsNextSheet(batch.length)) {
            await flush()
            await target.nextSheet(header)
        }
        batch.push(object)
        batchCells += (columns as readonly ObjectColumn[]).length
        batchBytes += scanner.lastRecordBytes
        batchValues += scanner.lastRecordValues
        if (batch.length >= ROWS_PER_BATCH || batchCells >= BATCH_CELLS || batchBytes >= BATCH_CHARS || batchValues >= BATCH_VALUES) await flush()
    }

    try {
        let started = false
        for await (const chunk of byteChunks(source)) {
            scanner.feed(chunk)
            for (let object = scanner.next(); object !== undefined; object = scanner.next()) {
                if (!started) {
                    started = true
                    await startColumns(object)
                }
                await add(object)
            }
        }
        scanner.finish()
        await flush()
        return await target.end()
    } catch (error) {
        await target.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
        throw error
    }
}
