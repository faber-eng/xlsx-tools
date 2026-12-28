import type { Writable } from 'stream'
import type { CsvToXlsxOptions } from './csv-to-xlsx'
import type { JsonToXlsxOptions } from './json-to-xlsx'
import type { ReadCellValue } from './object-values'
import type { ReadStream } from './read-stream'
import type { OpenTemplateOptions } from './template-open'
import type { XlsToXlsxOptions } from './xls-to-xlsx'
import type { FormulaReadOptions, OpenWorkbookOptions, ReadObject, ReadObjectsOptions, ReadRow, ReadRowsOptions, XlsxSource, XlsxWorkbook } from './xlsx-reader'
import type { XlsxTemplate } from './xlsx-template'
import type { ConvertSummary, XlsxToCsvOptions, XlsxToJsonOptions } from './xlsx-to-text'
import type { XlsxWriteResult } from './xlsx-writer'
import {
    CSV_TO_XLSX_OPTIONS, JSON_TO_XLSX_OPTIONS, OPEN_OPTIONS, TEMPLATE_AREA_OPTIONS, TEMPLATE_OPTIONS, XLSX_TO_CSV_OPTIONS, XLSX_TO_JSON_OPTIONS,
    XLS_TO_XLSX_OPTIONS, assertLayoutOptions, assertObjectColumns, assertOptions
} from './option-names'

// Each function loads its code at the first call, because a program that only writes files does not need it.
// Each path is a literal text, so that a bundler finds the file.

/**
 * Opens an .xlsx file, an Excel 97-2003 .xls file (BIFF8), an OpenDocument spreadsheet (.ods), an HTML table file, a SpreadsheetML 2003 file
 * or a tab-separated text file. An encrypted .xlsx or .xls file opens with the `password` option.
 * The reader finds the format from the first bytes, not from the file name. An HTML file has one sheet for each table.
 * Call `close()` when you finish. It removes the temporary file of a stream source, and the temporary file that an .ods file with many sheets can need.
 */
export async function openWorkbook(source: XlsxSource, options: OpenWorkbookOptions = {}): Promise<XlsxWorkbook> {
    const code = require('./xlsx-reader') as typeof import('./xlsx-reader')
    assertOptions(options, OPEN_OPTIONS, 'openWorkbook')
    return code.openWorkbook(source, options, true)
}

/**
 * Streams the rows of one sheet. The file closes when the loop ends, breaks or fails. With `formulas: true` a formula cell is a `FormulaValue`.
 * Use `.toArray()` on the result to collect the rows in memory.
 */
export function readRows(source: XlsxSource, options: ReadRowsOptions & { formulas: true }): ReadStream<ReadRow<ReadCellValue>>
export function readRows(source: XlsxSource, options: ReadRowsOptions & { formulas: false }): ReadStream<ReadRow>
export function readRows(source: XlsxSource, options: ReadRowsOptions & { formulas: boolean }): ReadStream<ReadRow<ReadCellValue>>
export function readRows(source: XlsxSource, options?: ReadRowsOptions): ReadStream<ReadRow>
export function readRows(source: XlsxSource, options: ReadRowsOptions & FormulaReadOptions = {}): ReadStream<ReadRow<ReadCellValue>> {
    const code = require('./xlsx-reader') as typeof import('./xlsx-reader')
    return code.readRows(source, options)
}

/**
 * Streams the rows of one sheet as objects. The keys come from the header row. With `formulas: true` a formula cell is a `FormulaValue`.
 * Use `.toArray()` on the result to collect the objects in memory.
 */
export function readObjects(source: XlsxSource, options: ReadObjectsOptions & { formulas: true }): ReadStream<ReadObject<ReadCellValue>>
export function readObjects(source: XlsxSource, options: ReadObjectsOptions & { formulas: false }): ReadStream<ReadObject>
export function readObjects(source: XlsxSource, options: ReadObjectsOptions & { formulas: boolean }): ReadStream<ReadObject<ReadCellValue>>
export function readObjects(source: XlsxSource, options?: ReadObjectsOptions): ReadStream<ReadObject>
export function readObjects(source: XlsxSource, options: ReadObjectsOptions & FormulaReadOptions = {}): ReadStream<ReadObject<ReadCellValue>> {
    const code = require('./xlsx-reader') as typeof import('./xlsx-reader')
    return code.readObjects(source, options)
}

/**
 * Opens a template (.xlsx or .xltx) and checks it. It reads and checks everything that it can before an output exists, so a bad
 * template fails here. The area is the row of `{{key}}` cells, a table, or a cell that you name.
 */
export async function openTemplate(source: XlsxSource, options: OpenTemplateOptions = {}): Promise<XlsxTemplate> {
    const code = require('./template-writer') as typeof import('./template-writer')
    assertOptions(options, TEMPLATE_OPTIONS, 'openTemplate')
    assertOptions(options.area, TEMPLATE_AREA_OPTIONS, 'The option area of openTemplate')
    return code.openTemplate(source, options)
}

/**
 * Writes one sheet of an .xlsx file as CSV, row by row. Memory use does not increase with the number of rows,
 * and a slow destination slows the reading: the function waits for `drain` after about 64 KiB of text.
 *
 * Each row has its own number of fields: the reader gives no trailing empty cells, so a row can have fewer fields than the header.
 * A row that is missing in the file is not written, unless `blankRows` is true. Then it is an empty line.
 * A number is written as `String(number)`. A boolean is `TRUE` or `FALSE`. A date is `YYYY-MM-DD` or `YYYY-MM-DD HH:MM:SS`.
 * With `dates: false`, a date cell gives its serial number.
 * @param source A file path, a `Buffer`, a `Uint8Array` or a `Readable`.
 * @param destination A file path or a `Writable`. On an error, an old file at the path does not change, and a stream gets the error.
 */
export async function xlsxToCsv(source: XlsxSource, destination: string | Writable, options: XlsxToCsvOptions = {}): Promise<ConvertSummary> {
    const code = require('./xlsx-to-text') as typeof import('./xlsx-to-text')
    assertOptions(options, XLSX_TO_CSV_OPTIONS, 'xlsxToCsv')
    return code.xlsxToCsv(source, destination, options)
}

/**
 * Writes one sheet of an .xlsx file as JSON, row by row. The memory and backpressure rules are the same as for `xlsxToCsv`.
 *
 * With `format: 'json'` (the default) the output is one array of objects, written as `[\n{...},\n{...}\n]\n`.
 * With `format: 'ndjson'` it is one object on each line. The keys come from the header row and keep its order.
 * A key that is a number, such as `"2024"`, does not move to the front. Each object has all keys, with `null` for an empty cell.
 * A date is the same text as in the CSV output. `rows` in the result counts the objects, without the header row.
 */
export async function xlsxToJson(source: XlsxSource, destination: string | Writable, options: XlsxToJsonOptions = {}): Promise<ConvertSummary> {
    const code = require('./xlsx-to-text') as typeof import('./xlsx-to-text')
    assertOptions(options, XLSX_TO_JSON_OPTIONS, 'xlsxToJson')
    return code.xlsxToJson(source, destination, options)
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
    const code = require('./csv-to-xlsx') as typeof import('./csv-to-xlsx')
    assertLayoutOptions(options, CSV_TO_XLSX_OPTIONS, 'csvToXlsx')
    return code.csvToXlsx(source, destination, options)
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
    const code = require('./json-to-xlsx') as typeof import('./json-to-xlsx')
    assertLayoutOptions(options, JSON_TO_XLSX_OPTIONS, 'jsonToXlsx')
    assertObjectColumns(options.objectColumns, 'objectColumns')
    return code.jsonToXlsx(source, destination, options)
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
    const code = require('./xls-to-xlsx') as typeof import('./xls-to-xlsx')
    if ((options as { password?: unknown }).password !== undefined) {
        throw new TypeError('xlsToXlsx has no option "password". Use "sourcePassword" for the password of the source, and "outputPassword" for the password of the new file.')
    }
    assertLayoutOptions(options, XLS_TO_XLSX_OPTIONS, 'xlsToXlsx')
    return code.xlsToXlsx(source, destination, options)
}
