import { ArrayAreas, arrayRangeProblem, parseArrayBounds } from './array-areas'
import { CellValue, DateTimeZone } from './cell-values'
import { appendText, BlockTexts, ownText } from './own-text'
import { RowQueue } from './row-queue'
import { FormulaValue, ReadCellValue } from './object-values'
import { CompiledFormula, MAX_COLUMN, MAX_FORMULA_CHARS, MAX_ROW, checkFormulaLength, compileFormula, compiledFormulaBytes, shiftFormula } from './formula-references'
import { DateStyleFlags } from './read-styles'
import { decodeEscapes, parseIsoDate, serialToDate } from './read-values'
import { SharedStringTable } from './shared-strings'
import { XlsxReadError } from './xlsx-read-error'
import { Budget, limitMessage } from './limits'
import { MAX_XML_TOKEN_CHARS, XmlAttributes, XmlHandler, XmlScanner } from './xml-scanner'
import { columnName } from './xml'

export const MAX_SHEET_ROWS = 1048576
export const MAX_ROW_CELLS = 16384
export const MAX_ROW_TEXT_CHARS = 32 * 1024 * 1024
export const MAX_SHARED_FORMULAS = 65536
export const MAX_SHARED_FORMULA_BYTES = 33554432

const BULK_PADDING_SLOTS = 64
const EMPTY_SLOTS: null[] = []
for (let slot = 0; slot < MAX_ROW_CELLS; slot++) EMPTY_SLOTS.push(null)

const FORMULA_NONE = 0
const FORMULA_PLAIN = 1
const FORMULA_SHARED = 2
const FORMULA_ARRAY = 3
const MAX_SHARED_INDEX = 2147483647

export type TextBudget = Budget

export function textLimitError(budget: TextBudget): XlsxReadError {
    return new XlsxReadError('LIMIT', limitMessage(`The workbook gave more than ${budget.limit} characters of cell text.`, 'maxTextChars', budget))
}

export interface RowConversion {
    text: TextBudget | undefined
    strings: SharedStringTable | undefined
    dateStyles: DateStyleFlags | undefined
    date1904: boolean
    dateTimeZone: DateTimeZone
    blankRows: boolean
    formulas?: boolean
}

interface SharedFormula {
    row: number
    column: number
    compiled: CompiledFormula
    lastRow: number
    bytes: number
}

/** Returns the last row of an A1 reference or range such as "C2:C4", or -1 when the text is not one. */
function lastRowOfRange(range: string | undefined): number {
    if (range === undefined) return -1
    let index = 0
    let row = -1
    for (let part = 0; part < 2; part++) {
        let column = 0
        let letters = 0
        for (; index < range.length; index++) {
            const code = range.charCodeAt(index)
            if (code >= 65 && code <= 90) column = column * 26 + (code - 64)
            else if (code >= 97 && code <= 122) column = column * 26 + (code - 96)
            else break
            if (++letters > 3) return -1
        }
        let digits = 0
        row = 0
        for (; index < range.length; index++) {
            const code = range.charCodeAt(index)
            if (code < 48 || code > 57) break
            row = row * 10 + (code - 48)
            if (++digits > 7) return -1
        }
        if (letters === 0 || digits === 0 || column > MAX_COLUMN || row < 1 || row > MAX_ROW) return -1
        if (index === range.length) return row
        if (part === 1 || range.charCodeAt(index) !== 58) return -1
        index++
    }
    return -1
}

/** Returns the number in a shared formula index, or -1 when it is not 1 to 10 decimal digits with a value of at most 2,147,483,647. */
function parseSharedIndex(text: string | undefined): number {
    if (text === undefined || text.length === 0 || text.length > 10) return -1
    let value = 0
    for (let index = 0; index < text.length; index++) {
        const code = text.charCodeAt(index)
        if (code < 48 || code > 57) return -1
        value = value * 10 + (code - 48)
    }
    return value > MAX_SHARED_INDEX ? -1 : value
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
 * Builds rows from `sheetData` events. The rows wait in the queue until the caller drains it. The queue
 * asks the scanner to pause when it holds 1,048,576 slots, so far-right cells cannot fill the memory.
 * A gap of missing rows is a count, never a list of empty rows.
 */
export class SheetRowsHandler implements XmlHandler {
    wantsText = false
    finished = false
    scanner!: XmlScanner
    private readonly blockTexts = new BlockTexts()
    readonly queue = new RowQueue<ReadCellValue>()

    private lastRow = 0
    private rowNumber = 0
    private rowOpen = false
    private values: ReadCellValue[] = []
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
    private earlierRuns = ''
    private phoneticDepth = 0
    private rowTextChars = 0
    private readonly formulas: boolean
    private formulaKind = FORMULA_NONE
    private inFormula = false
    private formulaText = ''
    private formulaRef: string | undefined
    private formulaIndex: string | undefined
    private arrayRange: string | undefined
    private shared: Map<number, SharedFormula> | undefined
    private sharedBytes = 0
    private evictions: Map<number, number[]> | undefined
    private evictedUpTo = 0
    private pendingEvictions = 0
    private readonly arrayAreas = new ArrayAreas()

    constructor(private readonly conversion: RowConversion) {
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
        switch (name) {
            case 'c': this.openCell(attributes); break
            case 'v':
                this.inValue = true
                this.hasValue = true
                this.valueText = ''
                this.wantsText = true
                break
            case 'row': this.openRow(attributes); break
            case 'sheetData': this.scanner.markElement(); break
            case 'extLst': this.scanner.skipElement('extLst'); break
            case 'is': this.inInline = true; this.inlineText = ''; this.earlierRuns = ''; this.hasValue = true; break
            case 't':
                if (this.inInline && this.phoneticDepth === 0) {
                    if (this.inlineText !== '') this.endRun()
                    this.inInlineText = true
                    this.wantsText = true
                }
                break
            case 'rPh': if (this.inInline) this.phoneticDepth++; break
            case 'f': if (this.formulas) this.openFormula(attributes); break
        }
    }

    text(text: string): void {
        if (this.inValue) {
            this.valueText = appendText(this.valueText, text)
            if (this.valueText.length > MAX_XML_TOKEN_CHARS) this.textTooLong()
        } else if (this.inInlineText) {
            this.inlineText = appendText(this.inlineText, text)
            if (this.earlierRuns.length + this.inlineText.length > MAX_XML_TOKEN_CHARS) this.textTooLong()
        } else if (this.inFormula) {
            this.formulaText = appendText(this.formulaText, text)
            if (this.formulaText.length > MAX_XML_TOKEN_CHARS) this.textTooLong()
        }
    }

    close(name: string): void {
        if (this.finished) return
        switch (name) {
            case 'c': this.closeCell(); break
            case 'v': this.inValue = false; this.updateWantsText(); break
            case 'is': this.inInline = false; break
            case 't':
                if (this.inInlineText) {
                    this.inInlineText = false
                    this.updateWantsText()
                }
                break
            case 'rPh': if (this.inInline) this.phoneticDepth--; break
            case 'row': this.closeRow(); break
            case 'f':
                if (this.inFormula) {
                    this.inFormula = false
                    this.updateWantsText()
                }
                break
            case 'sheetData':
                this.scanner.endMarkedElement()
                if (this.rowOpen) this.scanner.fail('the rows end inside a row')
                this.finished = true
                this.scanner.stop()
                break
        }
    }

    /** Excel decodes `_xHHHH_` in each run alone. */
    private endRun(): void {
        this.earlierRuns = appendText(this.earlierRuns, decodeEscapes(this.inlineText))
        this.inlineText = ''
    }

    private updateWantsText(): void {
        this.wantsText = this.inValue || this.inInlineText || this.inFormula
    }

    private textTooLong(): never {
        throw new XlsxReadError('LIMIT', `A cell text is longer than ${MAX_XML_TOKEN_CHARS} characters`)
    }

    private openRow(attributes: XmlAttributes): void {
        if (this.rowOpen) this.scanner.fail('a row starts inside a row')
        this.rowOpen = true
        const declared = parseRowNumber(attributes.get('r'))
        const number = declared > this.lastRow ? declared : this.lastRow + 1
        if (number > MAX_SHEET_ROWS) {
            throw new XlsxReadError('BAD_VALUE', `The sheet has a row past the Excel limit of ${MAX_SHEET_ROWS} rows`)
        }
        this.rowNumber = number
        this.values = []
        this.column = -1
        this.rowTextChars = 0
        if (this.formulas) this.evict(number)
    }

    private closeRow(): void {
        if (!this.rowOpen) this.scanner.fail('a row has no start tag')
        this.rowOpen = false
        const values = this.values
        let length = values.length
        while (length > 0 && values[length - 1] === null) length--
        values.length = length
        this.queue.push(this.rowNumber, values, this.conversion.blankRows ? this.rowNumber - this.lastRow - 1 : 0, this.rowTextChars)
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
        this.earlierRuns = ''
        this.formulaKind = FORMULA_NONE
    }

    private closeCell(): void {
        if (this.formulaKind !== FORMULA_NONE) {
            const formula = this.resolveFormula()
            if (formula !== undefined) {
                if (this.arrayRange === undefined) this.checkFormulaPlace()
                const result = this.hasValue ? this.keptValue() : null
                this.chargeText(formula.length)
                this.store(new FormulaValue(this.keepText(formula), result, this.arrayRange === undefined ? undefined : this.keepText(this.arrayRange)))
                return
            }
        }
        if (!this.hasValue) return
        this.store(this.keptValue())
    }

    private keptValue(): CellValue {
        const value = this.cellValue()
        if (typeof value !== 'string') return value
        this.chargeText(value.length)
        return this.cellType === 's' ? value : this.keepText(value)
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
        let values = this.values
        const column = this.cellColumn
        const gap = column - values.length
        // `concat` copies the whole row. Without the second condition, many gaps in one row cost quadratic time.
        if (gap >= BULK_PADDING_SLOTS && gap >= values.length) values = this.values = values.concat(EMPTY_SLOTS.slice(0, gap))
        while (values.length < column) values.push(null)
        if (column === values.length) values.push(value)
        else values[column] = value
    }

    private openFormula(attributes: XmlAttributes): void {
        const type = attributes.get('t')
        if (type === 'dataTable') return
        this.inFormula = true
        this.wantsText = true
        this.formulaText = ''
        this.arrayRange = undefined
        if (type === 'shared') {
            this.formulaKind = FORMULA_SHARED
            this.formulaIndex = attributes.get('si')
            this.formulaRef = attributes.get('ref')
        } else if (type === 'array') {
            this.formulaKind = FORMULA_ARRAY
            this.formulaRef = attributes.get('ref')
        } else {
            this.formulaKind = FORMULA_PLAIN
        }
    }

    /** Returns the formula text of the cell, or undefined when the cell gives its plain result. */
    private resolveFormula(): string | undefined {
        let text = this.formulaText.length === 0 ? '' : decodeEscapes(this.formulaText)
        if (text.length > 0 && text.charCodeAt(0) === 61) text = text.substring(1)
        if (text.length > MAX_FORMULA_CHARS) checkFormulaLength(text, MAX_FORMULA_CHARS, this.cellName())
        this.formulaText = ''
        const kind = this.formulaKind
        if (kind === FORMULA_ARRAY) {
            if (text.length === 0) return undefined
            this.claimArrayRange()
            this.arrayRange = this.formulaRef
            return text
        }
        if (kind === FORMULA_SHARED) {
            const index = parseSharedIndex(this.formulaIndex)
            if (index === -1) this.badCell(`the shared formula index "${this.formulaIndex ?? ''}" is not a number`)
            if (text.length > 0) {
                this.registerShared(index, text)
                return text
            }
            const master = this.shared?.get(index)
            if (master === undefined) this.badCell(`it uses the shared formula ${index}, which has no master cell before it`)
            const shifted = shiftFormula(master.compiled, this.rowNumber - master.row, this.cellColumn - master.column)
            if (shifted.length > MAX_FORMULA_CHARS) checkFormulaLength(shifted, MAX_FORMULA_CHARS, this.cellName())
            return shifted
        }
        return text.length === 0 ? undefined : text
    }

    private claimArrayRange(): void {
        const range = this.formulaRef ?? ''
        const shown = range.length > 40 ? range.substring(0, 40) + '...' : range
        const bounds = parseArrayBounds(range)
        if (bounds === undefined) this.badCell(`it has an array formula with the bad range "${shown}"`)
        const problem = arrayRangeProblem(bounds, this.rowNumber - 1, this.cellColumn) ?? this.arrayAreas.claim(bounds)
        if (problem !== undefined) this.badCell(`it has an array formula with the range "${shown}" that ${problem}`)
    }

    private checkFormulaPlace(): void {
        const problem = this.arrayAreas.formulaProblem(this.rowNumber - 1, this.cellColumn)
        if (problem !== undefined) this.badCell(`its formula ${problem}`)
    }

    private registerShared(index: number, text: string): void {
        const compiled = compileFormula(Buffer.from(text, 'utf16le').toString('utf16le'))
        const bytes = compiledFormulaBytes(compiled)
        let table = this.shared
        if (table === undefined) table = this.shared = new Map()
        const previous = table.get(index)
        if (previous !== undefined) {
            this.sharedBytes -= previous.bytes
            table.delete(index)
        }
        if (table.size >= MAX_SHARED_FORMULAS) {
            throw new XlsxReadError('LIMIT', `The sheet has more than ${MAX_SHARED_FORMULAS.toLocaleString('en-US')} shared formulas at one time`)
        }
        if (this.sharedBytes + bytes > MAX_SHARED_FORMULA_BYTES) {
            throw new XlsxReadError('LIMIT', `The sheet has more than ${MAX_SHARED_FORMULA_BYTES.toLocaleString('en-US')} bytes of shared formulas`)
        }
        const declared = lastRowOfRange(this.formulaRef)
        const lastRow = declared === -1 ? MAX_ROW : Math.max(declared, this.rowNumber)
        table.set(index, { row: this.rowNumber, column: this.cellColumn, compiled, lastRow, bytes })
        this.sharedBytes += bytes
        if (previous !== undefined && previous.lastRow === lastRow) return
        let evictions = this.evictions
        if (evictions === undefined) evictions = this.evictions = new Map()
        const list = evictions.get(lastRow)
        if (list === undefined) evictions.set(lastRow, [index])
        else list.push(index)
        if (++this.pendingEvictions > 2 * MAX_SHARED_FORMULAS) this.compactEvictions(table)
    }

    private compactEvictions(table: Map<number, SharedFormula>): void {
        const evictions = new Map<number, number[]>()
        for (const [index, entry] of table) {
            const list = evictions.get(entry.lastRow)
            if (list === undefined) evictions.set(entry.lastRow, [index])
            else list.push(index)
        }
        this.evictions = evictions
        this.pendingEvictions = table.size
    }

    private evict(row: number): void {
        const evictions = this.evictions
        const table = this.shared
        if (evictions !== undefined && table !== undefined && evictions.size > 0) {
            for (let last = this.evictedUpTo + 1; last < row; last++) {
                const list = evictions.get(last)
                if (list === undefined) continue
                evictions.delete(last)
                this.pendingEvictions -= list.length
                for (let position = 0; position < list.length; position++) {
                    const entry = table.get(list[position])
                    if (entry !== undefined && entry.lastRow === last) {
                        this.sharedBytes -= entry.bytes
                        table.delete(list[position])
                    }
                }
            }
        }
        this.evictedUpTo = row - 1
    }

    private cellName(): string {
        return `Cell ${columnName(this.cellColumn)}${this.rowNumber}`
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
            case 'inlineStr': return appendText(this.earlierRuns, decodeEscapes(this.inlineText))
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
