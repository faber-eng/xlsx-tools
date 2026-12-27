import type { CellValue } from './cell-values'
import { Budget, spendSlots } from './limits'
import { NamespaceAttributes, NamespaceHandler, NamespaceScanner } from './namespace-scanner'
import { CALCEXT_SPACE, OFFICE_SPACE, TABLE_SPACE, TEXT_SPACE } from './ods-spaces'
import { OdsCellText } from './ods-text'
import { isOdsOldError, odsBoolean, odsDate, OdsDateOptions, odsDuration, odsNumber, odsRepeat, odsSpaceCount } from './ods-values'
import { BlockTexts } from './own-text'
import { MAX_QUEUED_CELLS, MAX_QUEUED_TEXT_CHARS } from './row-queue'
import { MAX_ROW_CELLS, MAX_ROW_TEXT_CHARS, MAX_SHEET_ROWS, TextBudget, textLimitError } from './sheet-rows'
import { XlsxReadError } from './xlsx-read-error'
import type { ReadRow } from './xlsx-reader'

const MAX_POSITION = 2147483647

const BEFORE_TABLE = 0
const IN_TABLE = 1
const IN_ROW = 2
const IN_CELL = 3
const IN_PARAGRAPH = 4

export interface OdsConversion extends OdsDateOptions {
    /** The cell styles that show a duration. `undefined` when the file has none, and then the reader does not look at the styles. */
    durationStyles: ReadonlySet<string> | undefined
    blankRows: boolean
}

/** One element of the file with a value. It gives `repeat` rows, and the first one has the number `number`. */
export interface OdsQueuedRow {
    number: number
    /** The empty rows before it that the caller wants. */
    gap: number
    repeat: number
    values: CellValue[]
    /** One `Date` object is in more than one cell. The copy for the caller gets an own object for each cell. */
    sharesDates: boolean
    textChars: number
}

/**
 * Turns the rows of one table into values. An empty repeat only moves a number. A repeated row is one entry in the queue,
 * and `yieldOdsRows` makes the copies one at a time.
 */
export class OdsRowsHandler implements NamespaceHandler {
    wantsText = false
    pauseRequested = false
    scanner!: NamespaceScanner
    /** The offset after the end tag of the table, or -1 before it. */
    tableEnd = -1
    readonly queue: OdsQueuedRow[] = []

    private readonly blockTexts = new BlockTexts()
    private readonly cellText = new OdsCellText()
    private place = BEFORE_TABLE
    private inSkipped = false
    /** The open elements at this place that only hold other elements. */
    private containers = 0
    private tableContainers = 0
    private cellContainers = 0
    private queuedCells = 0
    private queuedChars = 0
    private nextRow = 1
    private lastQueued = 0
    private rowRepeat = 1
    private values: CellValue[] = []
    private column = 1
    private rowChars = 0
    private sharesDates = false
    private cellRepeat = 1
    private oldErrorValue: string | undefined
    private canBeOldError = false
    private columns = 0
    private durationColumns: Uint8Array | undefined
    private rowShowsDuration: boolean | undefined

    constructor(private readonly conversion: OdsConversion) {}

    startBlock(chars: number): void {
        this.blockTexts.startBlock(chars)
    }

    drained(): void {
        this.queue.length = 0
        this.queuedCells = 0
        this.queuedChars = 0
        this.pauseRequested = false
    }

    open(name: string, attributes: NamespaceAttributes): void {
        const space = this.scanner.elementSpace
        switch (this.place) {
            case BEFORE_TABLE:
                this.place = IN_TABLE
                return
            case IN_TABLE:
                if (space !== TABLE_SPACE) this.skip()
                else if (name === 'table-row') this.openRow(attributes)
                else if (name === 'table-row-group' || name === 'table-header-rows' || name === 'table-rows') this.containers++
                else if (this.conversion.durationStyles === undefined) this.skip()
                else if (name === 'table-column-group' || name === 'table-header-columns' || name === 'table-columns') this.containers++
                else {
                    if (name === 'table-column') this.addColumns(attributes)
                    this.skip()
                }
                return
            case IN_ROW:
                if (space === TABLE_SPACE && (name === 'table-cell' || name === 'covered-table-cell')) this.openCell(attributes)
                else this.skip()
                return
            case IN_CELL:
                if (space !== TEXT_SPACE) this.skip()
                else if (name === 'p' || name === 'h') this.openParagraph()
                else if (name === 'list' || name === 'list-item' || name === 'list-header' || name === 'numbered-paragraph' || name === 'section') this.containers++
                else this.skip()
                return
            default:
                this.openInParagraph(space, name, attributes)
        }
    }

    text(text: string): void {
        this.cellText.text(text)
    }

    close(): void {
        if (this.inSkipped) {
            this.inSkipped = false
            this.wantsText = this.place === IN_PARAGRAPH
            return
        }
        if (this.containers > 0 && this.place !== IN_ROW) {
            this.containers--
            return
        }
        switch (this.place) {
            case IN_PARAGRAPH: this.closeParagraph(); break
            case IN_CELL: this.closeCell(); break
            case IN_ROW: this.closeRow(); break
            case IN_TABLE: this.tableEnd = this.scanner.tokenEnd; break
        }
    }

    private skip(): void {
        this.inSkipped = true
        this.wantsText = false
        this.scanner.skipElement()
    }

    private openRow(attributes: NamespaceAttributes): void {
        this.tableContainers = this.containers
        this.containers = 0
        this.place = IN_ROW
        this.rowRepeat = odsRepeat(attributes.getIn(TABLE_SPACE, 'number-rows-repeated'))
        this.values = []
        this.column = 1
        this.rowChars = 0
        this.sharesDates = false
        this.rowShowsDuration = this.showsDuration(attributes.getIn(TABLE_SPACE, 'default-cell-style-name'))
    }

    private showsDuration(style: string | undefined): boolean | undefined {
        return style === undefined ? undefined : this.conversion.durationStyles?.has(style)
    }

    private addColumns(attributes: NamespaceAttributes): void {
        const first = this.columns
        this.columns = Math.min(first + odsRepeat(attributes.getIn(TABLE_SPACE, 'number-columns-repeated')), MAX_ROW_CELLS)
        if (this.showsDuration(attributes.getIn(TABLE_SPACE, 'default-cell-style-name')) !== true) return
        this.durationColumns ??= new Uint8Array(MAX_ROW_CELLS)
        this.durationColumns.fill(1, first, this.columns)
    }

    /** The style of the cell wins, then the style of the row, then the style of the column. */
    private cellShowsDuration(attributes: NamespaceAttributes): boolean {
        if (this.conversion.durationStyles === undefined) return false
        return this.showsDuration(attributes.getIn(TABLE_SPACE, 'style-name')) ?? this.rowShowsDuration ?? this.durationColumns?.[this.column - 1] === 1
    }

    private closeRow(): void {
        this.place = IN_TABLE
        this.containers = this.tableContainers
        const number = this.nextRow
        const values = this.values
        this.nextRow = Math.min(number + this.rowRepeat, MAX_POSITION)
        if (values.length === 0) return
        const gap = this.conversion.blankRows ? number - this.lastQueued - 1 : 0
        this.queue.push({ number, gap, repeat: this.rowRepeat, values, sharesDates: this.sharesDates, textChars: this.rowChars })
        this.lastQueued = this.nextRow - 1
        this.values = []
        this.queuedCells += values.length
        this.queuedChars += this.rowChars
        if (this.queuedCells >= MAX_QUEUED_CELLS || this.queuedChars >= MAX_QUEUED_TEXT_CHARS) this.pauseRequested = true
    }

    private openCell(attributes: NamespaceAttributes): void {
        this.cellRepeat = odsRepeat(attributes.getIn(TABLE_SPACE, 'number-columns-repeated'))
        const value = this.attributeValue(attributes)
        if (value === undefined) {
            this.cellText.reset()
            this.place = IN_CELL
            return
        }
        this.store(value)
        this.skip()
    }

    /** The value that the attributes of a cell give, or `undefined` when the text of the cell decides. */
    private attributeValue(attributes: NamespaceAttributes): CellValue | undefined {
        this.canBeOldError = false
        const shownType = attributes.getIn(CALCEXT_SPACE, 'value-type')
        if (shownType === 'error') return undefined
        switch (attributes.getIn(OFFICE_SPACE, 'value-type')) {
            case 'float':
            case 'currency':
            case 'percentage': {
                const text = attributes.getIn(OFFICE_SPACE, 'value')
                const number = text === undefined || text === '' ? undefined : odsNumber(text, this.column - 1, this.nextRow)
                if (shownType === undefined && (number === undefined || number === 0) && attributes.getIn(TABLE_SPACE, 'formula') !== undefined) {
                    this.canBeOldError = true
                    this.oldErrorValue = text
                    return undefined
                }
                return number
            }
            case 'date': {
                const text = attributes.getIn(OFFICE_SPACE, 'date-value')
                return text === undefined || text === '' ? undefined : odsDate(text, this.conversion)
            }
            case 'time': {
                const text = attributes.getIn(OFFICE_SPACE, 'time-value')
                return text === undefined || text === '' ? undefined : odsDuration(text, this.conversion, this.cellShowsDuration(attributes))
            }
            case 'boolean': {
                const text = attributes.getIn(OFFICE_SPACE, 'boolean-value')
                return text === undefined || text === '' ? undefined : odsBoolean(text)
            }
            case 'string': {
                const text = attributes.getIn(OFFICE_SPACE, 'string-value')
                return text === '' ? undefined : text
            }
            default: return undefined
        }
    }

    private closeCell(): void {
        this.place = IN_ROW
        if (this.canBeOldError) {
            const shown = this.cellText.firstParagraph()
            if (isOdsOldError(this.oldErrorValue, shown)) {
                this.store(shown)
                return
            }
            if (this.oldErrorValue !== undefined && this.oldErrorValue !== '') {
                this.store(0)
                return
            }
        }
        this.store(this.cellText.value())
    }

    private store(value: CellValue): void {
        const repeat = this.cellRepeat
        const first = this.column
        this.column = Math.min(first + repeat, MAX_POSITION)
        if (value === null || value === '') return
        if (this.nextRow + this.rowRepeat - 1 > MAX_SHEET_ROWS) {
            throw new XlsxReadError('BAD_VALUE', `The sheet has a row past the Excel limit of ${MAX_SHEET_ROWS} rows`)
        }
        if (first + repeat - 1 > MAX_ROW_CELLS) throw new XlsxReadError('LIMIT', `Row ${this.nextRow} has more than ${MAX_ROW_CELLS} cells`)
        let kept = value
        if (typeof value === 'string') {
            this.rowChars += value.length * repeat
            if (this.rowChars > MAX_ROW_TEXT_CHARS) {
                throw new XlsxReadError('LIMIT', `Row ${this.nextRow} has more than ${MAX_ROW_TEXT_CHARS} characters of text`)
            }
            kept = this.blockTexts.keep(value)
        }
        const values = this.values
        while (values.length < first - 1) values.push(null)
        for (let copy = 0; copy < repeat; copy++) values.push(kept)
        if (repeat > 1 && kept instanceof Date) this.sharesDates = true
    }

    private openParagraph(): void {
        this.cellContainers = this.containers
        this.containers = 0
        this.place = IN_PARAGRAPH
        this.wantsText = true
        this.cellText.beginParagraph()
    }

    private closeParagraph(): void {
        this.cellText.endParagraph()
        this.wantsText = false
        this.containers = this.cellContainers
        this.place = IN_CELL
    }

    private openInParagraph(space: number, name: string, attributes: NamespaceAttributes): void {
        if (space !== TEXT_SPACE) {
            this.skip()
            return
        }
        switch (name) {
            case 's': this.cellText.spaces(odsSpaceCount(attributes.getIn(TEXT_SPACE, 'c'))); this.skip(); break
            case 'tab': this.cellText.tab(); this.skip(); break
            case 'line-break': this.cellText.lineBreak(); this.skip(); break
            case 'note':
            case 'ruby-text':
            case 'script': this.skip(); break
            default: this.containers++
        }
    }
}

/** A caller can change a `Date`, so two cells never share one. */
function copyOfRow(values: CellValue[]): CellValue[] {
    const copy: CellValue[] = []
    for (let index = 0; index < values.length; index++) {
        const value = values[index]
        copy.push(value instanceof Date ? new Date(value.getTime()) : value)
    }
    return copy
}

/** Gives the queued rows. Each row counts against the budgets when the caller gets it, first its cells and then its text. */
export async function* yieldOdsRows(queue: readonly OdsQueuedRow[], cells: Budget | undefined, text: TextBudget | undefined): AsyncGenerator<ReadRow, void, undefined> {
    for (let position = 0; position < queue.length; position++) {
        const { number, gap, repeat, values, sharesDates, textChars } = queue[position]
        for (let missing = number - gap; missing < number; missing++) {
            if (cells !== undefined) spendSlots(cells, 0)
            yield { number: missing, values: [] }
        }
        for (let copy = 0; copy < repeat; copy++) {
            if (cells !== undefined) spendSlots(cells, values.length)
            if (text !== undefined && textChars > 0) {
                text.used += textChars
                if (text.used > text.limit) throw textLimitError(text)
            }
            yield { number: number + copy, values: copy === repeat - 1 && !sharesDates ? values : copyOfRow(values) }
        }
    }
}
