import { CellValue, DateTimeZone, MAX_DETECTED_DIGITS, digitCount, parseNumberText } from './cell-values'
import { NumberFormatKind } from './html-number-formats'
import { parseIsoDate, serialToDate } from './read-values'

export interface TextCellHints {
    /** The `x:num` attribute. Undefined when absent, an empty text when present without a value. */
    num: string | undefined
    str: string | undefined
    bool: string | undefined
    err: string | undefined
    kind: NumberFormatKind
}

export interface TextTyping {
    types: boolean
    dates: boolean
    dateTimeZone: DateTimeZone
}

const isoDatePattern = /^\d{4}-\d{2}-\d{2}(?:[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d{1,3})?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/

function numberFromHint(value: string, text: string | null): number | undefined {
    const source = value.length > 0 ? value : text === null ? '' : text.replace(/(\d),(?=\d)/g, '$1')
    if (source.trim().length === 0) return undefined
    const number = Number(source)
    return Number.isNaN(number) ? undefined : number
}

/**
 * Gives a cell of an HTML table or of tab-separated text its type. The Excel hints win over the text rules.
 * A number with a leading zero, a number with more than 11 digits and a decimal comma stay text.
 */
export function typedTextCell(text: string | null, hints: TextCellHints | undefined, typing: TextTyping): CellValue {
    if (hints === undefined && (text === null || text.length === 0)) return null
    if (!typing.types) return text
    if (hints !== undefined) {
        if (hints.str !== undefined) return hints.str.length > 0 ? hints.str : text
        if (hints.err !== undefined) return hints.err.length > 0 ? hints.err : text
        if (hints.bool !== undefined) {
            const flag = (hints.bool.length > 0 ? hints.bool : text ?? '').trim().toLowerCase()
            if (flag === 'true' || flag === '1') return true
            if (flag === 'false' || flag === '0') return false
            return text
        }
        if (hints.num !== undefined) {
            const number = numberFromHint(hints.num, text)
            if (number === undefined) return text
            if (hints.kind === NumberFormatKind.Date && typing.dates) {
                const date = serialToDate(number, false, typing.dateTimeZone)
                if (date !== undefined) return date
            }
            return number
        }
        if (hints.kind === NumberFormatKind.Text) return text
    }
    if (text === null || text.length === 0) return null
    if (text === 'TRUE') return true
    if (text === 'FALSE') return false
    const number = parseNumberText(text)
    if (number !== undefined && digitCount(text) <= MAX_DETECTED_DIGITS) return number
    if (typing.dates && isoDatePattern.test(text)) {
        const date = parseIsoDate(text, typing.dateTimeZone)
        if (date !== undefined) return date
    }
    return text
}
