import { DateTimeZone, isoOffsetMinutes } from './cell-values'

const MILLISECONDS_PER_DAY = 86400000
const SERIAL_OF_EPOCH_1900 = 25569
const SERIAL_OF_EPOCH_1904 = 24107
export const FIRST_TIME_AFTER_EXCEL = Date.UTC(10000, 0, 1)
const escapePattern = /_x([0-9A-Fa-f]{4})_/g
const isoDatePattern = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3})\d*)?)?(Z|[+-]\d{2}:?\d{2})?)?$/i
const elapsedTimePattern = /^(h+|m+|s+)$/

export function decodeEscapes(text: string): string {
    if (text.indexOf('_x') === -1) return text
    return text.replace(escapePattern, (_match, hex: string) => String.fromCharCode(parseInt(hex, 16)))
}

export function isBuiltinDateFormat(id: number): boolean {
    return (id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58)
}

/**
 * True when a custom number format shows a date or a time. The letters d, m, y, h and s count
 * outside quotes, backslash escapes and brackets. The brackets [h], [m] and [s] count as time.
 */
export function isDateFormatCode(code: string): boolean {
    const length = code.length
    let index = 0
    while (index < length) {
        const character = code.charCodeAt(index)
        if (character === 34) {
            const end = code.indexOf('"', index + 1)
            if (end === -1) return false
            index = end + 1
        } else if (character === 92 || character === 95 || character === 42) {
            index += 2
        } else if (character === 91) {
            const end = code.indexOf(']', index + 1)
            if (end === -1) return false
            if (elapsedTimePattern.test(code.substring(index + 1, end).toLowerCase())) return true
            index = end + 1
        } else {
            const lower = character | 32
            if (lower === 100 || lower === 109 || lower === 121 || lower === 104 || lower === 115) return true
            index++
        }
    }
    return false
}

/**
 * True when a custom number format shows an amount of time, such as `[h]:mm`, and no date. A `y` or a `d` in any section makes it a date format.
 * The reader gives the number of days for it, because a `Date` cannot hold 36 hours.
 */
export function isDurationFormatCode(code: string): boolean {
    const length = code.length
    let elapsed = false
    let index = 0
    while (index < length) {
        const character = code.charCodeAt(index)
        if (character === 34 || character === 91) {
            const end = code.indexOf(character === 34 ? '"' : ']', index + 1)
            if (end === -1) break
            if (character === 91 && elapsedTimePattern.test(code.substring(index + 1, end).toLowerCase())) elapsed = true
            index = end + 1
        } else if (character === 92 || character === 95 || character === 42) {
            index += 2
        } else {
            const lower = character | 32
            if (lower === 100 || lower === 121) return false
            index++
        }
    }
    return elapsed
}

const BUILTIN_DURATION_FORMAT = 46

/** True when the reader gives a `Date` for a number with this built-in format. */
export function readsBuiltinAsDate(id: number): boolean {
    return id !== BUILTIN_DURATION_FORMAT && isBuiltinDateFormat(id)
}

/** True when the reader gives a `Date` for a number with this format. */
export function readsAsDate(code: string): boolean {
    return isDateFormatCode(code) && !isDurationFormatCode(code)
}

export function fromUtcParts(utc: Date, timeZone: DateTimeZone): Date {
    if (timeZone === 'utc') return utc
    const local = new Date(0)
    local.setFullYear(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate())
    local.setHours(utc.getUTCHours(), utc.getUTCMinutes(), utc.getUTCSeconds(), utc.getUTCMilliseconds())
    return local
}

/**
 * Converts a serial number to a `Date`. The result has the same date and time in the chosen time zone
 * as the cell shows. Serial numbers outside the Excel range stay numbers (the function returns undefined).
 */
export function serialToDate(serial: number, date1904: boolean, timeZone: DateTimeZone): Date | undefined {
    return serial >= 0 ? isoSerialToDate(serial, date1904, timeZone) : undefined
}

/** As `serialToDate`, for a serial number from the text of a date. In the 1904 system, a date before 1904 has a negative serial number. */
export function isoSerialToDate(serial: number, date1904: boolean, timeZone: DateTimeZone): Date | undefined {
    let days = serial - (date1904 ? SERIAL_OF_EPOCH_1904 : SERIAL_OF_EPOCH_1900)
    if (!date1904 && serial >= 1 && serial < 61) days += 1
    const time = Math.round(days * MILLISECONDS_PER_DAY)
    if (time >= FIRST_TIME_AFTER_EXCEL) return undefined
    return fromUtcParts(new Date(time), timeZone)
}

export function parseIsoDate(text: string, timeZone: DateTimeZone): Date | undefined {
    const match = isoDatePattern.exec(text.trim())
    if (!match) return undefined
    const [, year, month, day, hours, minutes, seconds, milliseconds, offset] = match
    const offsetMinutes = offset ? isoOffsetMinutes(offset) : 0
    if (offsetMinutes === undefined) return undefined
    const clock = Number(hours ?? 0) * 3600000 + Number(minutes ?? 0) * 60000 + Number(seconds ?? 0) * 1000 + Number((milliseconds ?? '0').padEnd(3, '0'))
    if (Number(minutes ?? 0) > 59 || Number(seconds ?? 0) > 59 || clock > MILLISECONDS_PER_DAY) return undefined
    const wallClock = new Date(0)
    wallClock.setUTCFullYear(Number(year), Number(month) - 1, Number(day))
    if (wallClock.getUTCMonth() !== Number(month) - 1) return undefined
    const time = wallClock.getTime() + clock - offsetMinutes * 60000
    if (time >= FIRST_TIME_AFTER_EXCEL) return undefined
    return fromUtcParts(new Date(time), timeZone)
}

const excelIsoPattern = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3})\d*)?)?)?$/

/**
 * Converts the text of a SpreadsheetML `DateTime` to an Excel serial number. The text has no time zone.
 * The 1900 system has Excel's own calendar: serial 0 is 1899-12-31, and 1900-02-29 exists as serial 60.
 * 1899-12-30 and 1899-12-31 hold a time only. Excel has no serial for another date before 1900, so the result is undefined.
 */
export function excelSerialFromIsoText(text: string, date1904: boolean): number | undefined {
    const match = excelIsoPattern.exec(text.trim())
    if (match === null) return undefined
    const year = Number(match[1])
    const month = Number(match[2])
    const day = Number(match[3])
    const hours = Number(match[4] ?? 0)
    const minutes = Number(match[5] ?? 0)
    const seconds = Number(match[6] ?? 0)
    const milliseconds = Number((match[7] ?? '0').padEnd(3, '0'))
    const clock = hours * 3600 + minutes * 60 + seconds + milliseconds / 1000
    if (month < 1 || month > 12 || day < 1 || minutes > 59 || seconds > 59 || clock > 86400) return undefined
    let days: number
    if (!date1904 && year === 1900 && month === 2 && day === 29) {
        days = 60
    } else {
        const calendar = new Date(0)
        calendar.setUTCFullYear(year, month - 1, day)
        if (calendar.getUTCMonth() !== month - 1) return undefined
        const utc = calendar.getTime()
        if (year < 1900) {
            if (utc < Date.UTC(1899, 11, 30)) return undefined
            days = 0
        } else if (date1904) {
            days = (utc - Date.UTC(1904, 0, 1)) / MILLISECONDS_PER_DAY
        } else {
            days = (utc - Date.UTC(1899, 11, 31)) / MILLISECONDS_PER_DAY
            if (days >= 60) days += 1
        }
    }
    return days + clock / 86400
}
