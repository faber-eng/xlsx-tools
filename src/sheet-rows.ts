import { CellValue, DateTimeZone } from './cell-values'
import { DateStyleFlags } from './read-styles'
import { decodeEscapes, parseIsoDate, serialToDate } from './read-values'
import { SharedStringTable } from './shared-strings'
import { XlsxReadError } from './xlsx-read-error'
import { MAX_XML_TOKEN_CHARS, XmlAttributes, XmlHandler } from './xml-scanner'
import { columnName } from './xml'

export const MAX_SHEET_ROWS = 1048576
export const MAX_ROW_CELLS = 16384
export const MAX_ROW_TEXT_CHARS = 32 * 1024 * 1024

export interface TextBudget {
    limit: number
    used: number
}

export function textLimitError(limit: number): XlsxReadError {
    return new XlsxReadError('LIMIT', `The workbook gave more than ${limit} characters of cell text. This is the maxTextChars limit.`)
}

export interface RowConversion {
    text: TextBudget | undefined
    strings: SharedStringTable | undefined
    dateStyles: DateStyleFlags | undefined
    date1904: boolean
    dateTimeZone: DateTimeZone
    blankRows: boolean
}

function parseRowNumber(text: string | undefined): number {
    if (text === undefined) return 0
    const value = Number(text)
    return Number.isInteger(value) ? value : 0
}

/** Returns the zero-based column of a cell reference such as "AB12", or -1 when it has no letters. */
function columnOfReference(reference: string): number {
    let column = 0
    let index = 0
    for (; index < reference.length; index++) {
        const code = reference.charCodeAt(index)
        if (code >= 65 && code <= 90) column = column * 26 + (code - 64)
        else if (code >= 97 && code <= 122) column = column * 26 + (code - 96)
        else break
        if (column > MAX_ROW_CELLS + 1) return MAX_ROW_CELLS
    }
    return index === 0 ? -1 : column - 1
}

/**
 * Builds rows from `sheetData` events. The rows of one input block wait in the queue until the
 * caller drains it, so the queue holds at most the rows of one 64 KiB block. A gap of missing rows
 * is a count, never a list of empty rows.
 */
export class SheetRowsHandler implements XmlHandler {
    wantsText = false
    finished = false
    readonly queueNumbers: number[] = []
    readonly queueValues: CellValue[][] = []
    readonly queueGaps: number[] = []

    private lastRow = 0
    private rowNumber = 0
    private values: CellValue[] = []
    private column = -1
    private cellColumn = 0
    private cellType = ''
    private cellStyle = 0
    private hasValue = false
    private valueText = ''
    private inValue = false
    private inInline = false
    private inInlineText = false
    private inlineText = ''
    private phoneticDepth = 0
    private rowTextChars = 0

    constructor(private readonly conversion: RowConversion) {}

    drain(): void {
        this.queueNumbers.length = 0
        this.queueValues.length = 0
        this.queueGaps.length = 0
    }

    open(name: string, attributes: XmlAttributes): void {
        switch (name) {
            case 'c': this.openCell(attributes); break
            case 'v':
                this.inValue = true
                this.hasValue = true
                this.valueText = ''
                this.wantsText = true
                break
            case 'row': this.openRow(attributes); break
            case 'is': this.inInline = true; this.inlineText = ''; this.hasValue = true; break
            case 't':
                if (this.inInline && this.phoneticDepth === 0) {
                    this.inInlineText = true
                    this.wantsText = true
                }
                break
            case 'rPh': if (this.inInline) this.phoneticDepth++; break
        }
    }

    text(text: string): void {
        if (this.inValue) {
            this.valueText += text
            if (this.valueText.length > MAX_XML_TOKEN_CHARS) this.textTooLong()
        } else if (this.inInlineText) {
            this.inlineText += text
            if (this.inlineText.length > MAX_XML_TOKEN_CHARS) this.textTooLong()
        }
    }

    close(name: string): void {
        switch (name) {
            case 'c': this.closeCell(); break
            case 'v': this.inValue = false; this.wantsText = false; break
            case 'is': this.inInline = false; break
            case 't':
                if (this.inInlineText) {
                    this.inInlineText = false
                    this.wantsText = false
                }
                break
            case 'rPh': if (this.inInline) this.phoneticDepth--; break
            case 'row': this.closeRow(); break
            case 'sheetData': this.finished = true; break
        }
    }

    private textTooLong(): never {
        throw new XlsxReadError('LIMIT', `A cell text is longer than ${MAX_XML_TOKEN_CHARS} characters`)
    }

    private openRow(attributes: XmlAttributes): void {
        const declared = parseRowNumber(attributes.get('r'))
        const number = declared > this.lastRow ? declared : this.lastRow + 1
        if (number > MAX_SHEET_ROWS) {
            throw new XlsxReadError('BAD_VALUE', `The sheet has a row past the Excel limit of ${MAX_SHEET_ROWS} rows`)
        }
        this.rowNumber = number
        this.values = []
        this.column = -1
        this.rowTextChars = 0
    }

    private closeRow(): void {
        const values = this.values
        let length = values.length
        while (length > 0 && values[length - 1] === null) length--
        values.length = length
        this.queueNumbers.push(this.rowNumber)
        this.queueValues.push(values)
        this.queueGaps.push(this.conversion.blankRows ? this.rowNumber - this.lastRow - 1 : 0)
        this.lastRow = this.rowNumber
        this.values = []
    }

    private openCell(attributes: XmlAttributes): void {
        const reference = attributes.get('r')
        let column = reference === undefined ? -1 : columnOfReference(reference)
        if (column === -1) column = this.column + 1
        if (column >= MAX_ROW_CELLS) {
            throw new XlsxReadError('LIMIT', `Row ${this.rowNumber} has more than ${MAX_ROW_CELLS} cells`)
        }
        this.cellColumn = column
        this.column = column
        this.cellType = attributes.get('t') ?? ''
        const style = attributes.get('s')
        this.cellStyle = style === undefined ? 0 : Number(style)
        this.hasValue = false
        this.valueText = ''
        this.inlineText = ''
    }

    private closeCell(): void {
        if (!this.hasValue) return
        const value = this.cellValue()
        if (typeof value === 'string') {
            const budget = this.conversion.text
            if (budget !== undefined) {
                budget.used += value.length
                if (budget.used > budget.limit) throw textLimitError(budget.limit)
            }
            this.rowTextChars += value.length
            if (this.rowTextChars > MAX_ROW_TEXT_CHARS) {
                throw new XlsxReadError('LIMIT', `Row ${this.rowNumber} has more than ${MAX_ROW_TEXT_CHARS} characters of text`)
            }
        }
        const values = this.values
        const column = this.cellColumn
        while (values.length < column) values.push(null)
        if (column === values.length) values.push(value)
        else values[column] = value
    }

    private cellValue(): CellValue {
        const type = this.cellType
        const text = this.valueText
        switch (type) {
            case '':
            case 'n': return this.numberValue(text)
            case 's': {
                const strings = this.conversion.strings
                const index = Number(text)
                const value = strings === undefined || !Number.isInteger(index) || index < 0 ? undefined : strings.get(index)
                if (value === undefined) this.badCell(`it points to the shared string ${text}, which does not exist`)
                return value
            }
            case 'inlineStr': return decodeEscapes(this.inlineText)
            case 'str': return decodeEscapes(text)
            case 'b': return text === '1' || text === 'true'
            case 'e': return text
            case 'd': {
                const date = parseIsoDate(text, this.conversion.dateTimeZone)
                return date === undefined ? text : date
            }
            default: return text
        }
    }

    private numberValue(text: string): CellValue {
        if (text.length === 0) return null
        const number = Number(text)
        if (Number.isNaN(number)) this.badCell(`"${text.length > 40 ? text.substring(0, 40) + '...' : text}" is not a number`)
        const dateStyles = this.conversion.dateStyles
        if (dateStyles !== undefined && dateStyles.isDate(this.cellStyle)) {
            const date = serialToDate(number, this.conversion.date1904, this.conversion.dateTimeZone)
            if (date !== undefined) return date
        }
        return number
    }

    private badCell(reason: string): never {
        throw new XlsxReadError('BAD_VALUE', `Cell ${columnName(this.cellColumn)}${this.rowNumber} is not valid: ${reason}`)
    }
}
