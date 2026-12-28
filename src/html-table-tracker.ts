import { HtmlAttributes } from './html-tokenizer'
import { XlsxReadError } from './xlsx-read-error'

export const MAX_HTML_TABLE_DEPTH = 16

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

/** The start tag and the end tag of these elements end the line. */
export function isLineBlock(name: string): boolean {
    return name === 'p' || name === 'div' || name === 'li'
}
