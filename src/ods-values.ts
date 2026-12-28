import { DateTimeZone, isoOffsetMinutes } from './cell-values'
import { FIRST_TIME_AFTER_EXCEL, fromUtcParts, serialToDate } from './read-values'
import { XlsxReadError } from './xlsx-read-error'
import { columnName } from './xml'

export interface OdsDateOptions {
    dates: boolean
    dateTimeZone: DateTimeZone
}

const MILLISECONDS_PER_DAY = 86400000
const MAX_REPEAT = 2147483647
const EPOCH_DAY_1899_12_30 = -25569
const EPOCH_DAY_1899_12_31 = -25568
const EPOCH_DAY_1900_01_01 = -25567
const unsignedPattern = /^\+?[0-9]+$/
const numberPattern = /^[+-]?([0-9]+(\.[0-9]*)?|\.[0-9]+)([eE][+-]?[0-9]+)?$/
const datePattern = /^([0-9]{4})-([0-9]{2})-([0-9]{2})(T([0-9]{2}):([0-9]{2})(:([0-9]{2})(\.([0-9]+))?)?)?(Z|[+-][0-9]{2}:?[0-9]{2})?$/
const durationPattern = /^(-)?P(?:([0-9]+)D)?(?:T(?:([0-9]+)H)?(?:([0-9]+)M)?(?:([0-9]+)(?:[.,]([0-9]+))?S)?)?$/
const zerosPattern = /^0*$/
const oldErrorTexts: ReadonlySet<string> = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'])

function isXmlSpace(code: number): boolean {
    return code === 32 || code === 9 || code === 10 || code === 13
}

function trimXmlSpaces(text: string): string {
    let start = 0
    let end = text.length
    while (start < end && isXmlSpace(text.charCodeAt(start))) start++
    while (end > start && isXmlSpace(text.charCodeAt(end - 1))) end--
    return start === 0 && end === text.length ? text : text.substring(start, end)
}

function unsignedValue(text: string | undefined): number | undefined {
    if (text === undefined) return undefined
    const trimmed = trimXmlSpaces(text)
    return unsignedPattern.test(trimmed) ? Math.min(Number(trimmed), MAX_REPEAT) : undefined
}

/** The value of a repeat attribute. A missing, bad or zero value gives 1. */
export function odsRepeat(text: string | undefined): number {
    return unsignedValue(text) || 1
}

/** The value of `text:c`. A missing or bad value gives 1. Zero stays zero. */
export function odsSpaceCount(text: string | undefined): number {
    return unsignedValue(text) ?? 1
}

/** The value of `office:value`. `column` starts at 0 and `row` starts at 1. They name the cell in the error. */
export function odsNumber(text: string, column: number, row: number): number {
    const trimmed = trimXmlSpaces(text)
    const number = numberPattern.test(trimmed) ? Number(trimmed) : NaN
    if (!Number.isFinite(number)) {
        const shown = text.length > 40 ? text.substring(0, 40) + '...' : text
        throw new XlsxReadError('BAD_VALUE', `Cell ${columnName(column)}${row} is not valid: "${shown}" is not a number`)
    }
    return number === 0 ? 0 : number
}

/** The value of `office:boolean-value`. */
export function odsBoolean(text: string): boolean {
    const normalized = trimXmlSpaces(text).toLowerCase()
    return normalized === 'true' || normalized === '1'
}

/**
 * True when a formula cell holds an error of LibreOffice before 4.1.
 * The caller makes sure that the cell has a formula and no `calcext:value-type`.
 */
export function isOdsOldError(officeValue: string | undefined, firstParagraph: string): boolean {
    if (officeValue !== undefined && officeValue !== '') {
        const trimmed = trimXmlSpaces(officeValue)
        if (!numberPattern.test(trimmed) || Number(trimmed) !== 0) return false
    }
    return firstParagraph.startsWith('Err:') || oldErrorTexts.has(firstParagraph)
}

function fractionMilliseconds(digits: string | undefined): number {
    if (digits === undefined) return 0
    const cut = Number(digits.substring(0, 3).padEnd(3, '0'))
    return digits.charCodeAt(3) >= 53 ? cut + 1 : cut
}

/** The milliseconds from 1970 of the UTC clock time, or undefined when the date or the time does not exist. */
function dateMilliseconds(text: string): number | undefined {
    const match = datePattern.exec(trimXmlSpaces(text))
    if (match === null) return undefined
    const year = Number(match[1])
    const month = Number(match[2])
    const day = Number(match[3])
    const hours = Number(match[5] ?? 0)
    const minutes = Number(match[6] ?? 0)
    const seconds = Number(match[8] ?? 0)
    const fraction = match[10]
    const offsetMinutes = match[11] === undefined ? 0 : isoOffsetMinutes(match[11])
    if (year < 1 || minutes > 59 || seconds > 59 || offsetMinutes === undefined) return undefined
    const endOfDay = hours === 24 && minutes === 0 && seconds === 0 && (fraction === undefined || zerosPattern.test(fraction))
    if (hours > 23 && !endOfDay) return undefined
    const calendar = new Date(0)
    calendar.setUTCFullYear(year, month - 1, day)
    if (calendar.getUTCMonth() !== month - 1 || calendar.getUTCDate() !== day) return undefined
    const clock = hours * 3600000 + minutes * 60000 + seconds * 1000 + fractionMilliseconds(fraction)
    return calendar.getTime() + clock - offsetMinutes * 60000
}

/**
 * The value of `office:date-value`: a `Date`, or an Excel serial with `dates: false`.
 * A text that gives no value comes back as it is.
 */
export function odsDate(text: string, options: OdsDateOptions): Date | number | string {
    const time = dateMilliseconds(text)
    if (time === undefined) return text
    if (options.dates && time >= FIRST_TIME_AFTER_EXCEL) return text
    if (options.dates) return fromUtcParts(new Date(time), options.dateTimeZone)
    const epochDay = Math.floor(time / MILLISECONDS_PER_DAY)
    const partOfDay = (time - epochDay * MILLISECONDS_PER_DAY) / MILLISECONDS_PER_DAY
    if (epochDay === EPOCH_DAY_1899_12_30 || epochDay === EPOCH_DAY_1899_12_31) return partOfDay
    if (epochDay < EPOCH_DAY_1900_01_01) return text
    const days = epochDay - EPOCH_DAY_1899_12_31
    // Excel counts 1900-02-29, which does not exist.
    return (days >= 60 ? days + 1 : days) + partOfDay
}

/** The whole milliseconds of a duration, or undefined for a text that the reader does not read. */
export function odsDurationMilliseconds(text: string): number | undefined {
    const match = durationPattern.exec(trimXmlSpaces(text))
    if (match === null) return undefined
    const [, sign, days, hours, minutes, seconds, fraction] = match
    if (days === undefined && hours === undefined && minutes === undefined && seconds === undefined) return undefined
    if ((days?.length ?? 0) > 7 || (hours?.length ?? 0) > 9 || (minutes?.length ?? 0) > 9 || (seconds?.length ?? 0) > 9) return undefined
    const total = Number(days ?? 0) * MILLISECONDS_PER_DAY + Number(hours ?? 0) * 3600000 + Number(minutes ?? 0) * 60000
        + Number(seconds ?? 0) * 1000 + fractionMilliseconds(fraction)
    return sign === undefined || total === 0 ? total : -total
}

/**
 * The value of `office:time-value`: a `Date`, or the number of days with `dates: false`, for a cell that shows a duration and outside the Excel range.
 * A text that gives no value comes back as it is.
 */
export function odsDuration(text: string, options: OdsDateOptions, showsDuration = false): Date | number | string {
    const milliseconds = odsDurationMilliseconds(text)
    if (milliseconds === undefined) return text
    const serial = milliseconds / MILLISECONDS_PER_DAY
    if (!options.dates || showsDuration) return serial
    return serialToDate(serial, false, options.dateTimeZone) ?? serial
}
