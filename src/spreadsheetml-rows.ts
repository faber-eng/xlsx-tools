import { ArrayAreas, ArrayBounds, arrayRangeProblem, parseArrayBounds } from './array-areas'
import { CellValue, DateTimeZone } from './cell-values'
import { MAX_R1C1_FORMULA_CHARS, checkFormulaLength, formulaTooLong, r1c1RangeToA1, r1c1ToA1 } from './formula-references'
import { FormulaValue, ReadCellValue } from './object-values'
import { excelSerialFromIsoText, isoSerialToDate, serialToDate } from './read-values'
import { appendText, BlockTexts, ownText } from './own-text'
import { RowQueue } from './row-queue'
import { MAX_ROW_CELLS, MAX_ROW_TEXT_CHARS, MAX_SHEET_ROWS, TextBudget, textLimitError } from './sheet-rows'
import type { TimeStyles } from './spreadsheetml-index'
import { XlsxReadError } from './xlsx-read-error'
import { MAX_XML_TOKEN_CHARS, XmlAttributes, XmlHandler, XmlScanner } from './xml-scanner'
import { columnName } from './xml'

export interface SpreadsheetMlConversion {
    text: TextBudget | undefined
    styles: TimeStyles | undefined
    date1904: boolean
    dates: boolean
    dateTimeZone: DateTimeZone
    blankRows: boolean
    formulas?: boolean
}

function integerAttribute(text: string | undefined): number {
    if (text === undefined) return 0
    const value = Number(text)
    return Number.isInteger(value) && value > 0 ? value : 0
}

function isIgnoredElement(name: string): boolean {
    return name === 'Comment' || name === 'PhoneticText' || name === 'NamedCell' || name === 'SmartTags'
}

/**
 * Builds rows from the `Row`, `Cell` and `Data` elements of one worksheet. It stops at the end of `Table`.
 * The queue asks the scanner to pause when it holds 1,048,576 slots.
 */
export class SpreadsheetMlRowsHandler implements XmlHandler {
    wantsText = false
    finished = false
    scanner!: XmlScanner
    private readonly blockTexts = new BlockTexts()
    readonly queue = new RowQueue<ReadCellValue>()

    private lastRow = 0
    private lastQueued = 0
    private rowNumber = 0
    private rowOpen = false
    private rowSpan = 0
    private rowStyle: string | undefined
    private values: ReadCellValue[] = []
    private lastColumn = 0
    private columnAfter = 1
    private rowTextChars = 0
    private readonly arrayAreas = new ArrayAreas()
    private inCell = false
    private cellColumn = 0
    private cellStyle = 'Default'
    private hasData = false
    private dataType: string | undefined
    private dataText = ''
    private dataDepth = 0
    private readonly formulas: boolean
    private cellFormula: string | undefined
    private cellArrayRange: string | undefined
    private ignoreDepth = 0

    constructor(private readonly conversion: SpreadsheetMlConversion) {
        this.formulas = conversion.formulas === true
    }

    get pauseRequested(): boolean {
        return this.queue.pauseRequested
    }

    startBlock(chars: number): void {
        this.blockTexts.startBlock(chars)
    }

    open(name: string, attributes: XmlAttributes): void {
        if (this.finished) return
        if (this.ignoreDepth > 0) {
            this.ignoreDepth++
            return
        }
        if (this.inCell && isIgnoredElement(name)) {
            this.ignoreDepth = 1
            this.wantsText = false
            return
        }
        if (this.dataDepth > 0) {
            this.dataDepth++
            return
        }
        switch (name) {
            case 'Row': this.openRow(attributes); break
            case 'Table': this.scanner.markElement(); break
            case 'Cell': this.openCell(attributes); break
            case 'Data':
                if (this.inCell) {
                    this.dataDepth = 1
                    this.dataType = attributes.get('Type')
                    this.dataText = ''
                    this.wantsText = true
                }
                break
        }
    }

    text(text: string): void {
        if (this.finished || this.dataDepth === 0 || this.ignoreDepth > 0) return
        this.dataText = appendText(this.dataText, text)
        if (this.dataText.length > MAX_XML_TOKEN_CHARS) {
            throw new XlsxReadError('LIMIT', `A cell text is longer than ${MAX_XML_TOKEN_CHARS} characters`)
        }
    }

    close(name: string): void {
        if (this.finished) return
        if (this.ignoreDepth > 0) {
            this.ignoreDepth--
            this.wantsText = this.ignoreDepth === 0 && this.dataDepth > 0
            return
        }
        if (this.dataDepth > 0) {
            this.dataDepth--
            if (this.dataDepth === 0) {
                this.wantsText = false
                this.hasData = true
            }
            return
        }
        switch (name) {
            case 'Cell': this.closeCell(); break
            case 'Row': this.closeRow(); break
            case 'Table':
                this.scanner.endMarkedElement()
                if (this.rowOpen) this.scanner.fail('the rows end inside a row')
                this.finished = true
                this.scanner.stop()
                break
        }
    }

    private openRow(attributes: XmlAttributes): void {
        if (this.rowOpen) this.scanner.fail('a row starts inside a row')
        this.rowOpen = true
        const declared = integerAttribute(attributes.get('Index'))
        const number = declared > this.lastRow ? declared : this.lastRow + 1
        if (number > MAX_SHEET_ROWS) {
            throw new XlsxReadError('BAD_VALUE', `The sheet has a row past the Excel limit of ${MAX_SHEET_ROWS} rows`)
        }
        const span = Number(attributes.get('Span'))
        this.rowNumber = number
        this.rowSpan = Number.isInteger(span) && span > 0 ? span : 0
        if (number + this.rowSpan > MAX_SHEET_ROWS) {
            throw new XlsxReadError('BAD_VALUE', `The sheet has a row past the Excel limit of ${MAX_SHEET_ROWS} rows`)
        }
        this.rowStyle = attributes.get('StyleID')
        this.values = []
        this.lastColumn = 0
        this.columnAfter = 1
        this.rowTextChars = 0
        this.inCell = false
    }

    private closeRow(): void {
        if (!this.rowOpen) this.scanner.fail('a row has no start tag')
        this.rowOpen = false
        const values = this.values
        let length = values.length
        while (length > 0 && values[length - 1] === null) length--
        values.length = length
        this.queue.push(this.rowNumber, values, this.conversion.blankRows ? this.rowNumber - this.lastQueued - 1 : 0, this.rowTextChars)
        this.lastQueued = this.rowNumber
        this.lastRow = this.rowNumber + this.rowSpan
        this.values = []
    }

    private openCell(attributes: XmlAttributes): void {
        const declared = integerAttribute(attributes.get('Index'))
        const column = declared > this.lastColumn ? declared : this.columnAfter
        if (column > MAX_ROW_CELLS) {
            throw new XlsxReadError('LIMIT', `Row ${this.rowNumber} has more than ${MAX_ROW_CELLS} cells`)
        }
        const merge = Math.min(integerAttribute(attributes.get('MergeAcross')), MAX_ROW_CELLS)
        this.lastColumn = column
        this.columnAfter = column + 1 + merge
        this.cellColumn = column - 1
        this.cellStyle = attributes.get('StyleID') ?? this.rowStyle ?? 'Default'
        this.inCell = true
        this.hasData = false
        this.dataType = undefined
        this.dataText = ''
        if (this.formulas) {
            this.cellFormula = attributes.get('Formula')
            this.cellArrayRange = attributes.get('ArrayRange')
        }
    }

    private closeCell(): void {
        this.inCell = false
        if (this.formulas && this.cellFormula !== undefined) {
            const formula = this.formulaText()
            if (formula !== undefined) {
                const result = this.hasData ? this.keptValue() : null
                this.chargeText(formula.length)
                const range = this.arrayRange()
                this.store(new FormulaValue(this.keepText(formula), result, range === undefined ? undefined : this.keepText(range)))
                return
            }
        }
        if (!this.hasData) return
        this.store(this.keptValue())
    }

    private keptValue(): CellValue {
        const value = this.cellValue()
        if (typeof value !== 'string') return value
        this.chargeText(value.length)
        return this.keepText(value)
    }

    private formulaText(): string | undefined {
        let text = this.cellFormula as string
        this.cellFormula = undefined
        if (text.length > 0 && text.charCodeAt(0) === 61) text = text.substring(1)
        if (text.length === 0) return undefined
        if (text.length > MAX_R1C1_FORMULA_CHARS) checkFormulaLength(text, MAX_R1C1_FORMULA_CHARS, this.cellName())
        const converted = r1c1ToA1(text, this.rowNumber, this.cellColumn + 1, MAX_R1C1_FORMULA_CHARS)
        if (converted === undefined) throw formulaTooLong(MAX_R1C1_FORMULA_CHARS, this.cellName())
        return converted
    }

    private arrayRange(): string | undefined {
        const range = this.cellArrayRange
        this.cellArrayRange = undefined
        if (range === undefined) {
            this.checkFormulaPlace()
            return undefined
        }
        const converted = r1c1RangeToA1(range, this.rowNumber, this.cellColumn + 1)
        if (converted === undefined) {
            throw new XlsxReadError('BAD_VALUE', `${this.cellName()} is not valid: it has an array formula with the bad range "${range.length > 40 ? range.substring(0, 40) + '...' : range}"`)
        }
        const bounds = parseArrayBounds(converted) as ArrayBounds
        const problem = arrayRangeProblem(bounds, this.rowNumber - 1, this.cellColumn) ?? this.arrayAreas.claim(bounds)
        if (problem !== undefined) {
            throw new XlsxReadError('BAD_VALUE', `${this.cellName()} is not valid: it has an array formula with the range "${converted}" that ${problem}`)
        }
        return converted
    }

    private checkFormulaPlace(): void {
        const problem = this.arrayAreas.formulaProblem(this.rowNumber - 1, this.cellColumn)
        if (problem !== undefined) throw new XlsxReadError('BAD_VALUE', `${this.cellName()} is not valid: its formula ${problem}`)
    }

    private cellName(): string {
        return `Cell ${columnName(this.cellColumn)}${this.rowNumber}`
    }

    /** Only a value that makes the row longer counts for the block. A hostile file can write to one cell many times. */
    private keepText(text: string): string {
        return this.cellColumn < this.values.length ? ownText(text) : this.blockTexts.keep(text)
    }

    private chargeText(length: number): void {
        const budget = this.conversion.text
        if (budget !== undefined) {
            budget.used += length
            if (budget.used > budget.limit) throw textLimitError(budget)
        }
        this.rowTextChars += length
        if (this.rowTextChars > MAX_ROW_TEXT_CHARS) {
            throw new XlsxReadError('LIMIT', `Row ${this.rowNumber} has more than ${MAX_ROW_TEXT_CHARS} characters of text`)
        }
    }

    private store(value: ReadCellValue): void {
        const values = this.values
        const column = this.cellColumn
        while (values.length < column) values.push(null)
        if (column === values.length) values.push(value)
        else values[column] = value
    }

    private cellValue(): CellValue {
        const text = this.dataText
        switch (this.dataType) {
            case 'Number': return this.numberValue(text)
            case 'Boolean': {
                const normalized = text.trim().toLowerCase()
                return normalized === '1' || normalized === 'true'
            }
            case 'DateTime': return this.dateTimeValue(text)
            default: return text
        }
    }

    private numberValue(text: string): CellValue {
        const trimmed = text.trim()
        const number = trimmed.length === 0 ? NaN : Number(trimmed)
        if (Number.isNaN(number)) {
            const shown = text.length > 40 ? text.substring(0, 40) + '...' : text
            throw new XlsxReadError('BAD_VALUE', `Cell ${columnName(this.cellColumn)}${this.rowNumber} is not valid: "${shown}" is not a number`)
        }
        const conversion = this.conversion
        if (conversion.dates && conversion.styles !== undefined && conversion.styles.dates.has(this.cellStyle)) {
            const date = serialToDate(number, conversion.date1904, conversion.dateTimeZone)
            if (date !== undefined) return date
        }
        return number
    }

    private dateTimeValue(text: string): CellValue {
        const conversion = this.conversion
        const serial = excelSerialFromIsoText(text, conversion.date1904)
        if (serial === undefined) return text
        if (!conversion.dates || conversion.styles?.durations.has(this.cellStyle)) return serial
        return isoSerialToDate(serial, conversion.date1904, conversion.dateTimeZone) ?? text
    }
}
