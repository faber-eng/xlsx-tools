import { CellValue, DateTimeZone } from './cell-values'
import { ConvertError } from './convert-error'

function pad(value: number, width: number): string {
    let text = String(value)
    while (text.length < width) text = '0' + text
    return text
}

/**
 * Writes a `Date` as `YYYY-MM-DD`, or `YYYY-MM-DD HH:MM:SS` when the time is not 00:00:00.000.
 * Milliseconds follow only when they are not zero. Returns an empty string for an invalid date.
 */
export function dateText(date: Date, timeZone: DateTimeZone): string {
    if (Number.isNaN(date.getTime())) return ''
    const utc = timeZone === 'utc'
    const year = utc ? date.getUTCFullYear() : date.getFullYear()
    const month = (utc ? date.getUTCMonth() : date.getMonth()) + 1
    const day = utc ? date.getUTCDate() : date.getDate()
    const hours = utc ? date.getUTCHours() : date.getHours()
    const minutes = utc ? date.getUTCMinutes() : date.getMinutes()
    const seconds = utc ? date.getUTCSeconds() : date.getSeconds()
    const milliseconds = utc ? date.getUTCMilliseconds() : date.getMilliseconds()
    let text = `${pad(year, 4)}-${pad(month, 2)}-${pad(day, 2)}`
    if (hours === 0 && minutes === 0 && seconds === 0 && milliseconds === 0) return text
    text += ` ${pad(hours, 2)}:${pad(minutes, 2)}:${pad(seconds, 2)}`
    if (milliseconds !== 0) text += `.${pad(milliseconds, 3)}`
    return text
}

export function jsonValueText(value: CellValue, timeZone: DateTimeZone, row: number): string {
    if (value === null) return 'null'
    if (typeof value === 'string') return JSON.stringify(value)
    if (typeof value === 'number') {
        if (!Number.isFinite(value)) throw new ConvertError('BAD_VALUE', `Row ${row} has a number that JSON cannot hold (${value})`, row)
        return String(value)
    }
    if (typeof value === 'boolean') return value ? 'true' : 'false'
    const text = dateText(value, timeZone)
    return text === '' ? 'null' : JSON.stringify(text)
}

const FORMULA_STARTS = new Set(['=', '+', '-', '@', '\t', '\r'])

const QUOTE = 34
const CR = 13
const LF = 10

export function checkedDelimiter(delimiter: unknown): string {
    if (typeof delimiter !== 'string' || delimiter.length !== 1) {
        throw new ConvertError('BAD_OPTION', 'The delimiter must be one character')
    }
    const code = delimiter.charCodeAt(0)
    if (code === QUOTE || code === CR || code === LF) {
        throw new ConvertError('BAD_OPTION', 'The delimiter cannot be a quote, CR or LF')
    }
    return delimiter
}

export function neutralizeFormula(text: string): string {
    return text.length > 0 && FORMULA_STARTS.has(text[0]) ? `'${text}` : text
}

export interface CsvFormat {
    delimiter: string
    eol: string
    escapeFormulas: boolean
    timeZone: DateTimeZone
}

export class CsvFieldWriter {
    private readonly needsQuotes: RegExp

    constructor(private readonly format: CsvFormat) {
        const delimiter = format.delimiter === '\t' ? '\\t' : format.delimiter.replace(/[\\\]^-]/g, '\\$&')
        this.needsQuotes = new RegExp(`["\\r\\n${delimiter}]|^ | $`)
    }

    private quoted(text: string): string {
        if (text.length === 0 || !this.needsQuotes.test(text)) return text
        return `"${text.replace(/"/g, '""')}"`
    }

    field(value: CellValue | undefined | bigint): string {
        if (value === null || value === undefined) return ''
        if (typeof value === 'string') return this.quoted(this.format.escapeFormulas ? neutralizeFormula(value) : value)
        if (typeof value === 'number') return this.quoted(String(value))
        if (typeof value === 'boolean') return this.quoted(value ? 'TRUE' : 'FALSE')
        if (typeof value === 'bigint') return this.quoted(value.toString())
        if (!(value instanceof Date)) throw new ConvertError('BAD_VALUE', 'A value must be a string, a number, a bigint, a boolean, a Date, null or undefined')
        return this.quoted(dateText(value, this.format.timeZone))
    }

    row(values: readonly (CellValue | undefined | bigint)[]): string {
        if (values.length === 0) return this.format.eol
        let line = ''
        for (let index = 0; index < values.length; index++) {
            if (index > 0) line += this.format.delimiter
            line += this.field(values[index])
        }
        if (values.length === 1 && line.length === 0) line = '""'
        return line + this.format.eol
    }
}
