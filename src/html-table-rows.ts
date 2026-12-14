import { CellValue, DateTimeZone } from './cell-values'
import { HtmlAttributes, HtmlTokenHandler } from './html-tokenizer'
import { HtmlClassFormats, inlineFormatKind, NumberFormatKind } from './html-number-formats'
import { RowQueue } from './row-queue'
import { MAX_ROW_CELLS, MAX_ROW_TEXT_CHARS, MAX_SHEET_ROWS, TextBudget, textLimitError } from './sheet-rows'
import { TextCellHints, typedTextCell, TextTyping } from './text-cell-typing'
import { XlsxReadError } from './xlsx-read-error'
import { MAX_XML_TOKEN_CHARS } from './xml-scanner'

export const MAX_HTML_TABLE_DEPTH = 16
export const MAX_HTML_COLSPAN = 1000
export const MAX_HTML_ROWSPAN = 65534

export interface HtmlTableListener {
    tableOpen(depth: number, offset: number): void
    tableClose(depth: number, endOffset: number): void
    rowOpen(depth: number): void
    rowClose(depth: number): void
    /** `name` is td, th or caption. */
    cellOpen(depth: number, name: string, attributes: HtmlAttributes | undefined): void
    cellClose(depth: number): void
}

/**
 * The table rules of a browser, in a small form: a table in a table without a cell is a sibling, a `td` outside a row makes
 * a row, an unclosed `td` or `tr` ends at the next one. At most 16 tables are open at one time.
 */
export class HtmlTableTracker {
    depth = 0
    private readonly cellOpen = new Uint8Array(MAX_HTML_TABLE_DEPTH + 2)
    private readonly rowOpen = new Uint8Array(MAX_HTML_TABLE_DEPTH + 2)

    constructor(private readonly listener: HtmlTableListener) {}

    startTag(name: string, attributes: HtmlAttributes | undefined, offset: number): void {
        switch (name) {
            case 'table':
                if (this.depth > 0 && this.cellOpen[this.depth] === 0) this.closeTable(offset)
                if (this.depth >= MAX_HTML_TABLE_DEPTH) {
                    throw new XlsxReadError('LIMIT', `The HTML tables are nested more than ${MAX_HTML_TABLE_DEPTH} levels deep.`)
                }
                this.depth++
                this.cellOpen[this.depth] = 0
                this.rowOpen[this.depth] = 0
                this.listener.tableOpen(this.depth, offset)
                break
            case 'tr':
                if (this.depth === 0) return
                this.closeRow()
                this.openRow()
                break
            case 'td':
            case 'th':
                if (this.depth === 0) return
                this.closeCell()
                if (this.rowOpen[this.depth] === 0) this.openRow()
                this.cellOpen[this.depth] = 1
                this.listener.cellOpen(this.depth, name, attributes)
                break
            case 'caption':
                if (this.depth === 0) return
                this.closeCell()
                this.cellOpen[this.depth] = 1
                this.listener.cellOpen(this.depth, name, attributes)
                break
            case 'thead':
            case 'tbody':
            case 'tfoot':
                if (this.depth > 0) this.closeRow()
                break
        }
    }

    endTag(name: string, _offset: number, endOffset: number): void {
        if (this.depth === 0) return
        switch (name) {
            case 'table': this.closeTable(endOffset); break
            case 'td':
            case 'th':
            case 'caption': this.closeCell(); break
            case 'tr':
            case 'thead':
            case 'tbody':
            case 'tfoot': this.closeRow(); break
        }
    }

    /** Closes everything that is open at the end of the file or of a range. */
    finish(endOffset: number): void {
        while (this.depth > 0) this.closeTable(endOffset)
    }

    private openRow(): void {
        this.rowOpen[this.depth] = 1
        this.listener.rowOpen(this.depth)
    }

    private closeCell(): void {
        if (this.cellOpen[this.depth] === 0) return
        this.cellOpen[this.depth] = 0
        this.listener.cellClose(this.depth)
    }

    private closeRow(): void {
        this.closeCell()
        if (this.rowOpen[this.depth] === 0) return
        this.rowOpen[this.depth] = 0
        this.listener.rowClose(this.depth)
    }

    private closeTable(endOffset: number): void {
        this.closeRow()
        this.listener.tableClose(this.depth, endOffset)
        this.depth--
    }
}

function isCollapsedSpace(code: number): boolean {
    return code === 32 || code === 9 || code === 10 || code === 13 || code === 12 || code === 0xa0
}

function isCleanPiece(piece: string): boolean {
    const length = piece.length
    if (length === 0) return false
    let previousSpace = true
    for (let index = 0; index < length; index++) {
        const code = piece.charCodeAt(index)
        if (code > 32) {
            if (code === 0xa0) return false
            previousSpace = false
        } else if (code === 32 && !previousSpace) {
            previousSpace = true
        } else {
            return false
        }
    }
    return !previousSpace
}

/**
 * Builds the text of one cell from pieces. White space collapses, a line break is one line feed, and the size has a limit.
 * It never reads a character of the growing text: that would flatten the string again and again and make the work quadratic.
 */
export class HtmlCellText {
    private out = ''
    private pendingSpace = false
    private endsWithLineFeed = false

    get hasText(): boolean {
        return this.out.length > 0
    }

    reset(): void {
        this.out = ''
        this.pendingSpace = false
        this.endsWithLineFeed = false
    }

    append(piece: string): void {
        if (this.out.length === 0 && isCleanPiece(piece)) {
            this.out = piece
            this.endsWithLineFeed = false
            if (piece.length > MAX_XML_TOKEN_CHARS) this.tooLong()
            return
        }
        const length = piece.length
        let index = 0
        while (index < length) {
            if (isCollapsedSpace(piece.charCodeAt(index))) {
                if (this.out.length > 0 && !this.endsWithLineFeed) this.pendingSpace = true
                index++
                continue
            }
            let end = index + 1
            while (end < length && !isCollapsedSpace(piece.charCodeAt(end))) end++
            if (this.pendingSpace) {
                this.out += ' '
                this.pendingSpace = false
            }
            this.out += piece.substring(index, end)
            this.endsWithLineFeed = false
            index = end
        }
        if (this.out.length > MAX_XML_TOKEN_CHARS) this.tooLong()
    }

    private tooLong(): never {
        throw new XlsxReadError('LIMIT', `A cell text is longer than ${MAX_XML_TOKEN_CHARS} characters`)
    }

    lineBreak(always: boolean): void {
        if (this.out.length === 0) return
        if (!always && this.endsWithLineFeed) return
        this.pendingSpace = false
        this.out += '\n'
        this.endsWithLineFeed = true
    }

    /** The text without a line feed at the end. Null when the cell has no text. */
    finish(): string | null {
        let end = this.out.length
        while (end > 0 && this.out.charCodeAt(end - 1) === 10) end--
        return end === 0 ? null : end === this.out.length ? this.out : this.out.substring(0, end)
    }
}

export interface HtmlConversion {
    text: TextBudget | undefined
    typing: TextTyping
    formats: HtmlClassFormats
}

/** The row that Excel writes under `<![if supportMisalignedColumns]>` to fix the column widths. It is hidden and has no height. */
function isExcelSpacerRow(attributes: HtmlAttributes | undefined): boolean {
    if (attributes === undefined || attributes.get('height') !== '0') return false
    const style = attributes.get('style')
    return style !== undefined && style.replace(/\s+/g, '').toLowerCase().indexOf('display:none') !== -1
}

function spanOf(text: string | undefined, maximum: number): number {
    if (text === undefined) return 1
    const value = parseInt(text, 10)
    if (!(value >= 1)) return 1
    return value > maximum ? maximum : value
}

/**
 * The last row that each column is covered to by a `rowspan`, in a tree of minimums. `firstFree` finds the next free column in
 * 14 steps, so a row with an empty cell does not walk over 16,384 covered columns.
 */
class CoveredColumns {
    private readonly tree = new Int32Array(2 * MAX_ROW_CELLS)

    firstFree(start: number, row: number): number {
        if (start >= MAX_ROW_CELLS) return MAX_ROW_CELLS
        const tree = this.tree
        let node = start + MAX_ROW_CELLS
        while (tree[node] >= row) {
            while ((node & 1) === 1) node >>= 1
            if (node === 0) return MAX_ROW_CELLS
            node++
        }
        while (node < MAX_ROW_CELLS) {
            node <<= 1
            if (tree[node] >= row) node++
        }
        return node - MAX_ROW_CELLS
    }

    cover(start: number, end: number, lastRow: number): void {
        const tree = this.tree
        tree.fill(lastRow, start + MAX_ROW_CELLS, end + MAX_ROW_CELLS)
        let low = (start + MAX_ROW_CELLS) >> 1
        let high = (end - 1 + MAX_ROW_CELLS) >> 1
        while (low >= 1) {
            for (let node = low; node <= high; node++) {
                const left = tree[2 * node]
                const right = tree[2 * node + 1]
                tree[node] = left < right ? left : right
            }
            low >>= 1
            high >>= 1
        }
    }
}

/**
 * Builds the rows of the first table of a range. A nested table gives no rows and no text to the outer cell. Each `tr` is the next row.
 * The queue asks the tokenizer to pause when it holds 1,048,576 slots.
 */
export class HtmlTableRows implements HtmlTokenHandler, HtmlTableListener {
    wantsText = false
    readonly queue = new RowQueue()
    readonly tracker = new HtmlTableTracker(this)

    private rowNumber = 0
    private values: CellValue[] = []
    private column = 0
    private rowTextChars = 0
    private coveredUntil: CoveredColumns | undefined
    private inCell = false
    private cellIsCaption = false
    private cellColumnSpan = 1
    private cellRowSpan = 1
    private cellHints: TextCellHints | undefined
    private nextRowIsSpacer = false
    private rowIsSpacer = false
    private readonly cellText = new HtmlCellText()

    constructor(private readonly conversion: HtmlConversion) {}

    get pauseRequested(): boolean {
        return this.queue.pauseRequested
    }

    startTag(name: string, attributes: HtmlAttributes | undefined, offset: number): void {
        if (name === 'tr' && this.tracker.depth === 1) this.nextRowIsSpacer = isExcelSpacerRow(attributes)
        this.tracker.startTag(name, attributes, offset)
        if (this.inCell && this.tracker.depth === 1 && !this.cellIsCaption) {
            if (name === 'br') this.cellText.lineBreak(true)
            else if (name === 'p' || name === 'div' || name === 'li') this.cellText.lineBreak(false)
        }
    }

    endTag(name: string, offset: number, endOffset: number): void {
        this.tracker.endTag(name, offset, endOffset)
    }

    text(text: string): void {
        this.cellText.append(text)
    }

    styleText(_text: string): void {}

    finish(endOffset: number): void {
        this.tracker.finish(endOffset)
    }

    tableOpen(depth: number, _offset: number): void {
        if (depth > 1) this.wantsText = false
    }

    tableClose(depth: number, _endOffset: number): void {
        if (depth === 2) this.wantsText = this.inCell && !this.cellIsCaption
    }

    rowOpen(depth: number): void {
        if (depth !== 1) return
        this.rowNumber++
        if (this.rowNumber > MAX_SHEET_ROWS) {
            throw new XlsxReadError('BAD_VALUE', `The sheet has a row past the Excel limit of ${MAX_SHEET_ROWS} rows`)
        }
        this.values = []
        this.column = 0
        this.rowTextChars = 0
        this.rowIsSpacer = this.nextRowIsSpacer
        this.nextRowIsSpacer = false
    }

    rowClose(depth: number): void {
        if (depth !== 1) return
        const values = this.values
        let length = values.length
        while (length > 0 && values[length - 1] === null) length--
        values.length = length
        if (this.rowIsSpacer && length === 0) {
            this.rowNumber--
            this.values = []
            return
        }
        this.queue.push(this.rowNumber, values, 0)
        this.values = []
    }

    cellOpen(depth: number, name: string, attributes: HtmlAttributes | undefined): void {
        if (depth !== 1) return
        this.inCell = true
        this.cellIsCaption = name === 'caption'
        this.cellText.reset()
        this.wantsText = !this.cellIsCaption
        if (this.cellIsCaption || attributes === undefined) return
        this.cellColumnSpan = spanOf(attributes.get('colspan'), MAX_HTML_COLSPAN)
        this.cellRowSpan = spanOf(attributes.get('rowspan'), MAX_HTML_ROWSPAN)
        this.cellHints = this.hintsOf(attributes, name === 'th' ? 'th' : 'td')
    }

    cellClose(depth: number): void {
        if (depth !== 1) return
        this.inCell = false
        this.wantsText = false
        if (this.cellIsCaption) return
        this.placeCell()
    }

    private hintsOf(attributes: HtmlAttributes, element: 'td' | 'th'): TextCellHints | undefined {
        const num = attributes.get('x:num')
        const str = attributes.get('x:str')
        const bool = attributes.get('x:bool')
        const err = attributes.get('x:err')
        let kind: NumberFormatKind = NumberFormatKind.None
        const style = attributes.get('style')
        if (style !== undefined) kind = inlineFormatKind(style)
        if (kind === NumberFormatKind.None) kind = this.conversion.formats.kindOf(attributes.get('class'), element)
        if (num === undefined && str === undefined && bool === undefined && err === undefined && kind === NumberFormatKind.None) return undefined
        return { num, str, bool, err, kind }
    }

    private placeCell(): void {
        const covered = this.coveredUntil
        let column = this.column
        if (covered !== undefined) column = covered.firstFree(column, this.rowNumber)
        if (column >= MAX_ROW_CELLS) {
            throw new XlsxReadError('LIMIT', `Row ${this.rowNumber} has more than ${MAX_ROW_CELLS} cells`)
        }
        const value = typedTextCell(this.cellText.finish(), this.cellHints, this.conversion.typing)
        this.cellHints = undefined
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
        if (value !== null) {
            const values = this.values
            while (values.length < column) values.push(null)
            values.push(value)
        }
        const end = Math.min(column + this.cellColumnSpan, MAX_ROW_CELLS)
        if (this.cellRowSpan > 1) {
            if (covered === undefined) this.coveredUntil = new CoveredColumns()
            ;(this.coveredUntil as CoveredColumns).cover(column, end, this.rowNumber + this.cellRowSpan - 1)
        }
        this.column = end
        this.cellColumnSpan = 1
        this.cellRowSpan = 1
    }
}

export function newTyping(types: boolean, dates: boolean, dateTimeZone: DateTimeZone): TextTyping {
    return { types, dates, dateTimeZone }
}
