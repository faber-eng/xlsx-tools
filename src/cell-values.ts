import { RichTextValue } from './rich-text'
import { CellStyle } from './style-registry'
import { dateText } from './value-text'
import { GridCell } from './workbook-writer'

export type CellType = 'text' | 'number' | 'date' | 'datetime' | 'boolean'
export type CellValue = string | number | boolean | Date | null
export type DateTimeZone = 'local' | 'utc'

export interface CellTypingOptions {
    /** Converts plain number text such as "1234.5" in body cells to numbers. The default is false. */
    detectNumbers?: boolean
    /** The time zone that converts a `Date`, or a date text with an offset, to the date and time in the cell. The default is "local". */
    dateTimeZone?: DateTimeZone
}

export interface ColumnFormat {
    type?: CellType
    numberFormat?: string
}

const DEFAULT_DATE_FORMAT = 'yyyy-mm-dd'
const DEFAULT_DATETIME_FORMAT = 'yyyy-mm-dd hh:mm:ss'
const MILLISECONDS_PER_DAY = 86400000
const EXCEL_EPOCH_OFFSET_DAYS = 25569
const FIRST_SAFE_EXCEL_DATE = Date.UTC(1900, 2, 1)
const MAX_EXACT_DIGITS = 15
export const MAX_DETECTED_DIGITS = 11

const plainNumberPattern = /^-?(0|[1-9]\d*)(\.\d+)?$/
const groupedNumberPattern = /^-?[1-9]\d{0,2}(,\d{3})+(\.\d+)?$/
const LAST_EXCEL_DATE = Date.UTC(9999, 11, 31, 23, 59, 59, 999)
const isoDatePattern = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3})\d*)?)?(Z|[+-]\d{2}:?\d{2})?)?$/i

const cellTypes: ReadonlySet<string> = new Set<CellType>(['text', 'number', 'date', 'datetime', 'boolean'])

export function isCellType(value: string | undefined): value is CellType {
    return value !== undefined && cellTypes.has(value)
}

export function digitCount(text: string): number {
    let digits = 0
    for (let index = 0; index < text.length; index++) {
        const code = text.charCodeAt(index)
        if (code >= 48 && code <= 57) digits++
    }
    return digits
}

export function parsePlainNumber(text: string): number | undefined {
    if (!plainNumberPattern.test(text) || digitCount(text) > MAX_EXACT_DIGITS) return undefined
    return Number(text)
}

export function parseNumberText(text: string): number | undefined {
    const trimmed = text.trim()
    if (groupedNumberPattern.test(trimmed)) return parsePlainNumber(trimmed.replace(/,/g, ''))
    return parsePlainNumber(trimmed)
}

export function isoOffsetMinutes(offset: string): number | undefined {
    if (offset === 'Z' || offset === 'z') return 0
    const digits = offset.substring(1).replace(':', '')
    const hours = Number(digits.substring(0, 2))
    const minutes = Number(digits.substring(2))
    if (hours > 23 || minutes > 59) return undefined
    return (offset.charCodeAt(0) === 45 ? -1 : 1) * (hours * 60 + minutes)
}

function serialFromParts(year: number, month: number, day: number, hours: number, minutes: number, seconds: number, milliseconds: number, offsetMinutes = 0): number | undefined {
    if (hours > 23 || minutes > 59 || seconds > 59) return undefined
    const time = Date.UTC(year, month, day, hours, minutes, seconds, milliseconds)
    const date = new Date(time)
    const partsAreValid = date.getUTCFullYear() === year && date.getUTCMonth() === month && date.getUTCDate() === day
    const utcTime = time - offsetMinutes * 60000
    if (Number.isNaN(time) || !partsAreValid || utcTime < FIRST_SAFE_EXCEL_DATE || utcTime > LAST_EXCEL_DATE) return undefined
    return utcTime / MILLISECONDS_PER_DAY + EXCEL_EPOCH_OFFSET_DAYS
}

export function dateToSerial(date: Date, timeZone: DateTimeZone): number | undefined {
    if (Number.isNaN(date.getTime())) return undefined
    if (timeZone === 'utc') {
        return serialFromParts(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate(),
            date.getUTCHours(), date.getUTCMinutes(), date.getUTCSeconds(), date.getUTCMilliseconds())
    }
    return serialFromParts(date.getFullYear(), date.getMonth(), date.getDate(),
        date.getHours(), date.getMinutes(), date.getSeconds(), date.getMilliseconds())
}

export function parseDateText(text: string): number | undefined {
    const trimmed = text.trim()
    const match = isoDatePattern.exec(trimmed)
    if (!match) return undefined
    const [, year, month, day, hours, minutes, seconds, milliseconds, offset] = match
    let offsetMinutes = 0
    if (offset) {
        const parsed = isoOffsetMinutes(offset)
        if (parsed === undefined) return undefined
        offsetMinutes = parsed
    }
    return serialFromParts(Number(year), Number(month) - 1, Number(day),
        Number(hours ?? 0), Number(minutes ?? 0), Number(seconds ?? 0), Number((milliseconds ?? '0').padEnd(3, '0')), offsetMinutes)
}

function parseBooleanText(text: string): boolean | undefined {
    const normalized = text.trim().toLowerCase()
    if (normalized === 'true' || normalized === 'yes' || normalized === '1') return true
    if (normalized === 'false' || normalized === 'no' || normalized === '0') return false
    return undefined
}

function withNumberFormat(style: CellStyle | undefined, numberFormat: string | undefined): CellStyle | undefined {
    if (!numberFormat || style?.numberFormat) return style
    return { ...style, numberFormat }
}

function dateCell(serial: number, style: CellStyle | undefined, type: CellType | undefined, columnFormat: string | undefined): GridCell {
    const showsTime = type === 'datetime' || (type !== 'date' && serial % 1 !== 0)
    const defaultFormat = showsTime ? DEFAULT_DATETIME_FORMAT : DEFAULT_DATE_FORMAT
    return { value: serial, style: withNumberFormat(style, columnFormat ?? defaultFormat) }
}

/** A text that the type of the cell changes to a number, a date or a boolean loses its runs. */
function richTextCell(value: RichTextValue, style: CellStyle | undefined, type: CellType | undefined, column: ColumnFormat | undefined, options: CellTypingOptions): GridCell {
    const cell = toGridCell(value.text, style, type, column, options)
    if (value.runs !== undefined && typeof cell.value === 'string') cell.extra = { runs: value.runs }
    return cell
}

/**
 * Converts one input value to the value that the writer stores.
 * The cell type has priority over the column type. A value that does not parse stays text.
 */
export function toGridCell(
    value: CellValue | RichTextValue,
    style: CellStyle | undefined,
    type: CellType | undefined,
    column: ColumnFormat | undefined,
    options: CellTypingOptions
): GridCell {
    const timeZone = options.dateTimeZone ?? 'local'
    const effectiveType = type ?? column?.type
    const columnFormat = column?.numberFormat

    if (value === null || value === '') return { value: null, style: withNumberFormat(style, columnFormat) }

    if (typeof value === 'object') {
        if (value instanceof Date) {
            const serial = dateToSerial(value, timeZone)
            if (serial === undefined) return { value: dateText(value, timeZone), style }
            return dateCell(serial, style, effectiveType, columnFormat)
        }
        if (value instanceof RichTextValue) return richTextCell(value, style, type, column, options)
    }

    if (typeof value === 'number' || typeof value === 'boolean') {
        if (effectiveType === 'text') return { value: String(value), style }
        return { value, style: withNumberFormat(style, columnFormat) }
    }

    switch (effectiveType) {
        case 'number': {
            const number = parseNumberText(value)
            if (number === undefined) return { value, style }
            return { value: number, style: withNumberFormat(style, columnFormat) }
        }
        case 'date':
        case 'datetime': {
            const serial = parseDateText(value)
            if (serial === undefined) return { value, style }
            return dateCell(serial, style, effectiveType, columnFormat)
        }
        case 'boolean': {
            const flag = parseBooleanText(value)
            if (flag === undefined) return { value, style }
            return { value: flag, style }
        }
        case 'text':
            return { value, style }
    }

    if (options.detectNumbers && digitCount(value) <= MAX_DETECTED_DIGITS) {
        const number = parsePlainNumber(value)
        if (number !== undefined) return { value: number, style: withNumberFormat(style, columnFormat) }
    }
    return { value, style }
}
