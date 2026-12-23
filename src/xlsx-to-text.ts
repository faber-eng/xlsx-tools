import { Writable } from 'stream'
import { mentionLeftover } from './file-output'
import { CellValue } from './cell-values'
import { ConvertError } from './convert-error'
import { budgetOf } from './limits'
import { assertOtherFile } from './same-file'
import { TextOutput, assertDestination } from './text-output'
import { CsvFieldWriter, checkedDelimiter, jsonValueText } from './value-text'
import { KeyedRow, OpenWorkbookOptions, ReadOptions, XlsxSource, XlsxWorkbook, keyedRows, openWorkbook, resolveSheetIndex } from './xlsx-reader'

export interface OutputLimitOptions {
    /**
     * A limit for the bytes that the function writes. It counts the bytes before they go to the destination, so the destination never gets more.
     * Past the limit, the function throws an `XlsxReadError` with the code `LIMIT`. The default is 4,294,967,296 (4 GiB). `Infinity` sets no limit.
     * The default is a last stop: a server that reads files from users sets a lower value.
     */
    maxOutputBytes?: number
}

export interface XlsxToCsvOptions extends ReadOptions, OpenWorkbookOptions, OutputLimitOptions {
    /** The sheet name or the zero-based sheet index. The default is the first sheet. */
    sheet?: string | number
    /** One character that separates the fields. It cannot be a quote, CR or LF. The default is a comma. */
    delimiter?: string
    /** The line end. The default is `'\r\n'`, as RFC 4180 says. */
    eol?: '\r\n' | '\n'
    /** Writes the UTF-8 byte order mark first, so that Excel opens the file as UTF-8. The default is false. */
    bom?: boolean
    /**
     * Puts a `'` before a text that starts with `=`, `+`, `-`, `@`, a tab or a CR. Use it when people open the CSV in a spreadsheet
     * program and the text comes from users: it stops CSV injection (a text that the program runs as a formula).
     * It changes the data, so the default is false. Numbers are not changed.
     */
    escapeFormulas?: boolean
}

export interface XlsxToJsonOptions extends ReadOptions, OpenWorkbookOptions, OutputLimitOptions {
    /** The sheet name or the zero-based sheet index. The default is the first sheet. */
    sheet?: string | number
    /** `'json'` writes one array of objects. `'ndjson'` writes one object on each line. The default is `'json'`. */
    format?: 'json' | 'ndjson'
    /** `'objects'` uses the header row for the keys. `'arrays'` writes the values of each row as an array. The default is `'objects'`. */
    rows?: 'objects' | 'arrays'
    /** The row number of the header row, for `rows: 'objects'`. The default is the first row that has a value. */
    headerRow?: number
}

export interface ConvertSummary {
    /** The number of rows that the function wrote. A CSV file counts the header row. A JSON file with objects does not. */
    rows: number
    /** The name of the sheet that the function read. */
    sheet: string
}

function csvFormat(options: XlsxToCsvOptions): { delimiter: string, eol: string } {
    const delimiter = checkedDelimiter(options.delimiter ?? ',')
    const eol = options.eol ?? '\r\n'
    if (eol !== '\r\n' && eol !== '\n') throw new ConvertError('BAD_OPTION', 'The eol option must be "\\r\\n" or "\\n"')
    return { delimiter, eol }
}

function sheetName(workbook: XlsxWorkbook, sheet: string | number | undefined): string {
    return workbook.sheets[resolveSheetIndex(workbook.sheets, sheet)].name
}

async function runConversion(
    source: XlsxSource,
    destination: string | Writable,
    sheet: string | number | undefined,
    openOptions: OpenWorkbookOptions & OutputLimitOptions,
    write: (workbook: XlsxWorkbook, output: TextOutput) => Promise<number>
): Promise<ConvertSummary> {
    assertDestination(destination)
    const budget = budgetOf(openOptions.maxOutputBytes, 'maxOutputBytes')
    assertOtherFile(source, destination)
    const workbook = await openWorkbook(source, openOptions)
    const output = new TextOutput(destination, budget)
    try {
        const rows = await write(workbook, output)
        await output.close()
        return { rows, sheet: sheetName(workbook, sheet) }
    } catch (error) {
        await output.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
        throw error
    } finally {
        await workbook.close()
    }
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
    const format = csvFormat(options)
    const fields = new CsvFieldWriter({
        ...format,
        escapeFormulas: options.escapeFormulas === true,
        timeZone: options.dateTimeZone ?? 'local'
    })
    return runConversion(source, destination, options.sheet, options, async (workbook, output) => {
        if (options.bom === true) output.write('﻿')
        const rows = workbook.rows(options.sheet, { ...options, formulas: false })
        let count = 0
        for await (const row of rows) {
            output.write(fields.row(row.values))
            count++
            if (output.full) await output.flush()
        }
        return count
    })
}

function checkJsonOptions(options: XlsxToJsonOptions): { ndjson: boolean, arrays: boolean } {
    const format = options.format ?? 'json'
    if (format !== 'json' && format !== 'ndjson') throw new ConvertError('BAD_OPTION', 'The format option must be "json" or "ndjson"')
    const rows = options.rows ?? 'objects'
    if (rows !== 'objects' && rows !== 'arrays') throw new ConvertError('BAD_OPTION', 'The rows option must be "objects" or "arrays"')
    return { ndjson: format === 'ndjson', arrays: rows === 'arrays' }
}

function arrayText(values: readonly CellValue[], timeZone: 'local' | 'utc', row: number): string {
    let text = '['
    for (let index = 0; index < values.length; index++) {
        if (index > 0) text += ','
        text += jsonValueText(values[index], timeZone, row)
    }
    return text + ']'
}

class ObjectText {
    private keys: string[] | undefined
    private prefixes: string[] = []

    text(row: KeyedRow, timeZone: 'local' | 'utc', number: number): string {
        if (row.keys !== this.keys) {
            this.keys = row.keys
            this.prefixes = new Array(row.keys.length)
            for (let index = 0; index < row.keys.length; index++) {
                this.prefixes[index] = (index > 0 ? ',' : '') + JSON.stringify(row.keys[index]) + ':'
            }
        }
        let text = '{'
        for (let index = 0; index < row.keys.length; index++) {
            text += this.prefixes[index] + jsonValueText(index < row.values.length ? row.values[index] : null, timeZone, number)
        }
        return text + '}'
    }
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
    const { ndjson, arrays } = checkJsonOptions(options)
    const timeZone = options.dateTimeZone ?? 'local'
    return runConversion(source, destination, options.sheet, options, async (workbook, output) => {
        let count = 0
        const first = ndjson ? '' : '[\n'
        const separator = ndjson ? '' : ',\n'
        const end = ndjson ? '\n' : ''
        if (arrays) {
            for await (const row of workbook.rows(options.sheet, { ...options, formulas: false })) {
                output.write((count === 0 ? first : separator) + arrayText(row.values, timeZone, row.number) + end)
                count++
                if (output.full) await output.flush()
            }
        } else {
            const objects = new ObjectText()
            for await (const row of keyedRows(workbook.rows(options.sheet, { ...options, formulas: false }), options.headerRow)) {
                output.write((count === 0 ? first : separator) + objects.text(row, timeZone, count + 1) + end)
                count++
                if (output.full) await output.flush()
            }
        }
        if (!ndjson) output.write(count === 0 ? '[]\n' : '\n]\n')
        return count
    })
}
