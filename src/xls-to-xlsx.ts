import { Writable } from 'stream'
import { mentionLeftover } from './file-output'
import { checkOutputPassword, checkPassword, passwordNeededError } from './password-rules'
import { CellValue, dateToSerial } from './cell-values'
import { assertDestination } from './text-output'
import { CellInput, EXCEL_MAX_COLUMNS, PACKED_ROW, PackedRowInput, RowInput } from './table-layout'
import { dateText } from './value-text'
import { assertOtherFile } from './same-file'
import { BOLD_HEADER, SheetOverflow, XlsxTarget, assertSheetOverflow } from './xlsx-target'
import { OpenWorkbookOptions, ReadOptions, openWorkbook, resolveSheetIndex } from './xlsx-reader'
import { XlsxSource } from './xlsx-reader'
import { XlsxReadError } from './xlsx-read-error'
import { XlsxWriteResult, XlsxWriterOptions } from './xlsx-writer'
import { BATCH_CELLS, BATCH_CHARS, assertSheetName } from './workbook-writer'

export interface XlsToXlsxOptions extends Omit<XlsxWriterOptions, 'detectNumbers' | 'sheetState' | 'maxHtmlCells' | 'password' | 'richText'>, Omit<ReadOptions, 'blankRows' | 'password'>, Omit<OpenWorkbookOptions, 'password'> {
    /**
     * The password of an encrypted .xlsx or .xls source, 1 to 255 UTF-16 units. A source without encryption opens too, and the function then ignores the password.
     * The new file does not get this password.
     */
    sourcePassword?: string
    /**
     * The password to open the new file, 1 to 255 UTF-16 units. `undefined` makes a file without a password, also when the source
     * has one. A file with a password needs a temporary file in `tempDir`.
     */
    outputPassword?: string
    /** The sheet to read: its name or its zero-based index. The default is the first sheet. */
    sheet?: string | number
    /** The first row is the header row. It is bold and it stays on the screen when you scroll, unless you set `freezeRows`. The default is true. */
    header?: boolean
    /** `'error'` throws `SheetRowLimitError` when a sheet is full. `'newSheet'` continues on a new sheet and repeats the header row. The default is `'error'`. */
    sheetOverflow?: SheetOverflow
}

const ROWS_PER_BATCH = 256

function assertPasswordOptions(options: XlsToXlsxOptions): void {
    if ((options as { password?: unknown }).password !== undefined) {
        throw new TypeError('xlsToXlsx has no option "password". Use "sourcePassword" for the password of the source, and "outputPassword" for the password of the new file.')
    }
    if (options.sourcePassword !== undefined) checkPassword(options.sourcePassword, 'sourcePassword')
    checkOutputPassword(options.outputPassword, 'outputPassword')
}

function namedOption(error: unknown): unknown {
    return error instanceof XlsxReadError && error.message === passwordNeededError().message ? passwordNeededError('sourcePassword') : error
}

function writableValue(value: CellValue, timeZone: 'local' | 'utc'): CellValue {
    return value instanceof Date && dateToSerial(value, timeZone) === undefined ? dateText(value, timeZone) : value
}

function textCharacters(values: readonly CellValue[]): number {
    let characters = 0
    for (let index = 0; index < values.length; index++) {
        const value = values[index]
        if (typeof value === 'string') characters += value.length
    }
    return characters
}

function packedRowOf(values: readonly CellValue[], timeZone: 'local' | 'utc'): PackedRowInput {
    const present: CellValue[] = []
    const columns: number[] = []
    for (let index = 0; index < values.length; index++) {
        const value = values[index]
        if (value === null) continue
        present.push(writableValue(value, timeZone))
        columns.push(index)
    }
    return { cells: [], sparse: true, [PACKED_ROW]: { values: present, columns, width: values.length } }
}

function rowOf(values: readonly CellValue[], timeZone: 'local' | 'utc', header: boolean): RowInput {
    if (!header && values.length <= EXCEL_MAX_COLUMNS && values.includes(null)) return packedRowOf(values, timeZone)
    if (values.length === 0) return { cells: [{ value: null }], sparse: true }
    const cells: CellInput[] = new Array(values.length)
    for (let index = 0; index < values.length; index++) {
        const cell: CellInput = { value: writableValue(values[index], timeZone) }
        if (header && cell.value !== null) cell.style = BOLD_HEADER
        cells[index] = cell
    }
    return { cells, sparse: true }
}

/**
 * Converts one sheet of an .xls file (or any other file that `openWorkbook` reads: .xlsx, .ods, HTML tables, SpreadsheetML 2003, tab-separated text) to a new .xlsx file, row by row. Memory use does not increase with the number of rows.
 * The function copies values only: text, numbers, true/false and dates. It copies no formulas, styles, merged cells, charts or other sheets.
 * A formula gives its saved result. An error value such as `#DIV/0!` becomes text. A row that is missing in the source stays missing, so the row numbers
 * do not change. The new file has no XML for a missing row or for an empty cell, so its size follows the number of cells in the source. A date before 1900-03-01, and a time without a date, become text, because the writer cannot store them as a date.
 * The name of the new sheet is the name of the source sheet, unless you set `sheetName`.
 * The option `sourcePassword` opens an encrypted source. The new file has a password only with the option `outputPassword`.
 * @param source A file path, a `Buffer`, a `Uint8Array` or a `Readable`.
 * @param destination A file path or a `Writable`.
 */
export async function xlsToXlsx(source: XlsxSource, destination: string | Writable, options: XlsToXlsxOptions = {}): Promise<XlsxWriteResult> {
    assertPasswordOptions(options)
    assertDestination(destination)
    assertOtherFile(source, destination)
    const overflow = assertSheetOverflow(options.sheetOverflow)
    const hasHeader = options.header !== false
    const timeZone = options.dateTimeZone ?? 'local'
    const writerOptions: XlsxWriterOptions = { ...options, password: options.outputPassword, detectNumbers: false, freezeRows: options.freezeRows ?? (hasHeader ? 1 : undefined) }
    const target = new XlsxTarget(destination, writerOptions, overflow)
    const workbook = await openWorkbook(source, { ...options, password: options.sourcePassword }).catch(async cause => {
        const error = namedOption(cause)
        await target.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
        throw error
    })
    try {
        const index = resolveSheetIndex(workbook.sheets, options.sheet)
        if (options.sheetName === undefined) {
            try {
                assertSheetName(workbook.sheets[index].name)
            } catch (error) {
                throw new XlsxReadError(workbook.format === 'xls' ? 'BAD_XLS' : 'BAD_XML',
                    `The source sheet name "${workbook.sheets[index].name}" is not valid for an .xlsx file. Set the sheetName option.`, error)
            }
        }
        writerOptions.sheetName = options.sheetName ?? workbook.sheets[index].name
        let batch: RowInput[] = []
        let batchRows = 0
        let batchCells = 0
        let batchChars = 0
        let nextNumber = 1
        let header: RowInput | undefined
        const flush = async (): Promise<void> => {
            if (batch.length === 0) return
            const rows = batch
            batch = []
            batchRows = 0
            batchCells = 0
            batchChars = 0
            await target.current.writeRows(rows)
        }
        const rows = workbook.rows(index, { dates: options.dates, dateTimeZone: options.dateTimeZone, maxSharedStringBytes: options.maxSharedStringBytes, types: options.types, blankRows: false })
        for await (const row of rows) {
            if (hasHeader && header === undefined && row.number === 1) {
                header = rowOf(row.values, timeZone, true)
                await target.current.writeHeader([header])
                nextNumber = 2
                continue
            }
            let gap = row.number - nextNumber
            nextNumber = row.number + 1
            if (target.needsNextSheet(batchRows + gap)) {
                await flush()
                await target.nextSheet(header)
                gap = 0
            }
            const body = rowOf(row.values, timeZone, false)
            if (gap > 0) body.skipRows = gap
            batch.push(body)
            batchRows += gap + 1
            batchCells += row.values.length
            batchChars += textCharacters(row.values)
            if (batch.length >= ROWS_PER_BATCH || batchCells >= BATCH_CELLS || batchChars >= BATCH_CHARS) await flush()
        }
        await flush()
        return await target.end()
    } catch (error) {
        await target.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
        throw error
    } finally {
        await workbook.close()
    }
}
