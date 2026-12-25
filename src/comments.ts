import { CellValue } from './cell-values'
import { columnPixels } from './drawing-part'
import { FormulaValue, ImageValue, LinkValue, plainValue } from './object-values'
import { ownText } from './own-text'
import { RichTextValue, cellRunFont, runsXml, splitsPair } from './rich-text'
import { SpoolCipher } from './spool-cipher'
import { SpooledText } from './spooled-text'
import { EXCEL_MAX_COLUMNS, MAX_SHEET_ROWS, WorkbookLimitError } from './workbook-limits'
import { cellReference, escapeExcelText } from './xml'

export const MAX_COMMENTS = 65536
export const MAX_COMMENT_UNITS = 67108864
export const MAX_COMMENT_TEXT_LENGTH = 32767
export const MAX_AUTHOR_LENGTH = 255
export const MAX_AUTHORS_PER_SHEET = 1024
export const MIN_COMMENT_SIDE = 20
export const MAX_COMMENT_SIDE = 1000
const DEFAULT_COMMENT_WIDTH = 160
const DEFAULT_COMMENT_HEIGHT = 80

const NOTE_KEYS = ['text', 'author', 'width', 'height', 'visible']
const SHAPES_PER_BLOCK = 1024
/** Each row of the writer has 20 pixels or more, so a box of 1,000 pixels ends within 51 rows. */
const DEFAULT_ROW_PIXELS = 20
const TOP_OFFSET = 2
const SIDE_OFFSET = 15
export const FIRST_TAIL_ROW = MAX_SHEET_ROWS - 64
const QUEUE_FIELDS = 6

const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const commentsStart = `${xmlDeclaration}<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors>`
const commentsEnd = '</commentList></comments>'
const vmlStart = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">'
    + '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="'
const vmlShapeType = '"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
    + '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
const vmlEnd = '</xml>'

/** The settings of the note of a cell. The size is in CSS pixels, from 20 to 1,000. The default is 160 × 80. */
export interface CommentNote {
    text: string | RichTextValue
    /** 255 UTF-16 units at most. */
    author?: string
    width?: number
    height?: number
    /** `true` shows the note all the time. The default is `false`. */
    visible?: boolean
}

export type CommentedValue = CellValue | FormulaValue | LinkValue | RichTextValue

export interface ResolvedNote {
    text: string
    runs: Uint32Array | undefined
    author: string
    width: number
    height: number
    visible: boolean
}

/** A cell value with a note. Make it with `comment()`. */
export class CommentValue {
    /** @internal `note` is `undefined` for an empty text. */
    constructor(readonly value: CommentedValue, readonly note: ResolvedNote | undefined) {}
}

function cut(text: string, length: number): string {
    if (text.length <= length) return text
    return text.slice(0, splitsPair(text, length) ? length - 1 : length)
}

function side(value: unknown, name: string, fallback: number): number {
    if (value === undefined) return fallback
    if (typeof value !== 'number' || !(value >= MIN_COMMENT_SIDE && value <= MAX_COMMENT_SIDE)) {
        throw new Error(`The comment ${name} must be a number from ${MIN_COMMENT_SIDE} to ${MAX_COMMENT_SIDE}`)
    }
    return Math.floor(value)
}

export function resolveNote(note: unknown): ResolvedNote | undefined {
    const given = typeof note === 'string' || note instanceof RichTextValue ? { text: note } : note
    if (typeof given !== 'object' || given === null || Array.isArray(given)) throw new Error('The note of comment() must be a text or an object with a text')
    for (const key of Object.keys(given)) {
        if (!NOTE_KEYS.includes(key)) throw new Error(`A comment has no setting "${key.slice(0, 64)}". It has ${NOTE_KEYS.join(', ')}.`)
    }
    const { text, author, width, height, visible } = given as Record<string, unknown>
    if (typeof text !== 'string' && !(text instanceof RichTextValue)) throw new Error('The comment text must be a string or a value of richText()')
    if (author !== undefined && typeof author !== 'string') throw new Error('The comment author must be a string')
    if (visible !== undefined && typeof visible !== 'boolean') throw new Error('The comment visible must be true or false')
    const resolved = {
        text: typeof text === 'string' ? cut(text, MAX_COMMENT_TEXT_LENGTH) : (text as RichTextValue).text,
        runs: typeof text === 'string' ? undefined : (text as RichTextValue).runs,
        author: cut((author ?? '') as string, MAX_AUTHOR_LENGTH),
        width: side(width, 'width', DEFAULT_COMMENT_WIDTH),
        height: side(height, 'height', DEFAULT_COMMENT_HEIGHT),
        visible: visible === true
    }
    return resolved.text === '' ? undefined : resolved
}

/**
 * Puts a note, as Excel shows it, on a value, for `writeRows`, `writeObjects` and `writeHeader`. A template takes no note.
 * The call copies the note, so a later change of it has no effect. An empty text makes no note.
 * @throws Error For an image or a comment as the value, and for a wrong note.
 */
export function comment(value: CommentedValue | bigint | undefined, note: string | RichTextValue | CommentNote): CommentValue {
    if (value instanceof CommentValue || (value as unknown) instanceof ImageValue) {
        throw new Error('comment() takes no image and no comment as its value. Use a text, number, date, formula(), link() or richText().')
    }
    const kept = value instanceof FormulaValue || value instanceof LinkValue ? value : plainValue(value)
    return new CommentValue(kept, resolveNote(note))
}

function findColumn(edges: Int32Array, x: number): number {
    let low = 0
    let high = EXCEL_MAX_COLUMNS - 1
    while (low < high) {
        const middle = (low + high + 1) >> 1
        if (edgeOf(edges, middle) <= x) low = middle
        else high = middle - 1
    }
    return low
}

/** The left edge of a column in pixels. The table ends at the last column with a width, and the columns after it have the default width. */
function edgeOf(edges: Int32Array, column: number): number {
    const last = edges.length - 1
    return column <= last ? edges[column] : edges[last] + (column - last) * columnPixels(undefined)
}

function columnEdges(widths: readonly (number | undefined)[]): Int32Array {
    const edges = new Int32Array(Math.min(widths.length, EXCEL_MAX_COLUMNS) + 1)
    for (let column = 1; column < edges.length; column++) edges[column] = edges[column - 1] + columnPixels(widths[column - 1])
    return edges
}

/**
 * The comments of one sheet. The text of a comment goes to the spool at once. Its box waits in a queue of numbers until the
 * written rows cover its height, because the anchor needs the heights of those rows.
 */
export class CommentSheet {
    count = 0
    private emitted = 0
    private readonly authors = new Map<string, number>()
    private readonly list: SpooledText
    private readonly shapes: SpooledText
    private queue = new Int32Array(0)
    private queued = 0
    private lowestEnd = Infinity
    /** The pixel position of the top of `nextRow`, from the row of the first comment in the queue. */
    private top = 0
    private nextRow = 0
    private edges: Int32Array | undefined
    private tailHeights: Uint16Array | undefined

    constructor(directory: () => string, readonly number: number, private readonly firstShapeBlock: number, cipher?: SpoolCipher) {
        this.list = new SpooledText(directory, `comments-${number}.tmp`, cipher)
        this.shapes = new SpooledText(directory, `shapes-${number}.tmp`, cipher)
    }

    /** The first block of shape numbers that the next sheet can use. */
    get nextShapeBlock(): number {
        if (this.count === 0) return this.firstShapeBlock
        return Math.floor((this.firstShapeBlock * SHAPES_PER_BLOCK + this.count) / SHAPES_PER_BLOCK) + 1
    }

    add(note: ResolvedNote, row: number, column: number, widths: readonly (number | undefined)[]): void {
        const authorId = this.authorId(note.author)
        const text = note.runs === undefined
            ? `<t xml:space="preserve">${escapeExcelText(note.text)}</t>`
            : runsXml(note.text, note.runs, cellRunFont(undefined), '', true)
        this.list.add(`<comment ref="${cellReference(row, column)}" authorId="${authorId}"><text>${text}</text></comment>`)
        this.count++
        this.edges ??= columnEdges(widths)
        if (this.queued === 0) {
            this.top = 0
            this.nextRow = row
        }
        const end = this.top + (row - this.nextRow) * DEFAULT_ROW_PIXELS + TOP_OFFSET + note.height
        this.push(row, end, column, note)
    }

    /** The writer calls this after each row that it writes, with the height of the row in pixels. */
    row(row: number, pixels: number): void {
        if (row >= FIRST_TAIL_ROW) {
            this.tailHeights ??= new Uint16Array(MAX_SHEET_ROWS - FIRST_TAIL_ROW)
            this.tailHeights[row - FIRST_TAIL_ROW] = pixels
        }
        if (this.queued === 0) return
        if (row > this.nextRow) this.advance(row - this.nextRow, DEFAULT_ROW_PIXELS)
        this.advance(1, pixels)
    }

    finish(): void {
        if (this.queued === 0) return
        this.advance(MAX_SHEET_ROWS - this.nextRow, DEFAULT_ROW_PIXELS)
        const queue = this.queue
        for (let index = 0; index < this.queued; index += QUEUE_FIELDS) this.emitInLastRows(queue, index)
        this.queued = 0
    }

    commentsPieces(): Generator<Uint8Array> {
        let authors = ''
        for (const author of this.authors.keys()) authors += `<author>${escapeExcelText(author)}</author>`
        return this.list.pieces(`${commentsStart}${authors}</authors><commentList>`, commentsEnd)
    }

    vmlPieces(): Generator<Uint8Array> {
        let blocks = String(this.firstShapeBlock)
        for (let block = this.firstShapeBlock + 1; block < this.nextShapeBlock; block++) blocks += `,${block}`
        return this.shapes.pieces(vmlStart + blocks + vmlShapeType, vmlEnd)
    }

    close(): void {
        this.list.close()
        this.shapes.close()
        this.queue = new Int32Array(0)
        this.queued = 0
    }

    private authorId(author: string): number {
        const known = this.authors.get(author)
        if (known !== undefined) return known
        const id = this.authors.size
        if (id >= MAX_AUTHORS_PER_SHEET) throw new WorkbookLimitError(`A sheet can have ${MAX_AUTHORS_PER_SHEET} different comment authors at most.`)
        this.authors.set(ownText(author), id)
        return id
    }

    private push(row: number, end: number, column: number, note: ResolvedNote): void {
        if (this.queued === this.queue.length) {
            const larger = new Int32Array(Math.max(QUEUE_FIELDS * 16, this.queue.length * 2))
            larger.set(this.queue)
            this.queue = larger
        }
        const queue = this.queue
        queue[this.queued] = row
        queue[this.queued + 1] = end
        queue[this.queued + 2] = column
        queue[this.queued + 3] = note.width
        queue[this.queued + 4] = note.height
        queue[this.queued + 5] = note.visible ? 1 : 0
        this.queued += QUEUE_FIELDS
        this.lowestEnd = Math.min(this.lowestEnd, end)
    }

    /** `rows` rows of the same height follow. Each box that ends in one of them leaves the queue. */
    private advance(rows: number, pixels: number): void {
        const limit = this.top + rows * pixels
        if (this.lowestEnd < limit) {
            const queue = this.queue
            let kept = 0
            let lowest = Infinity
            for (let index = 0; index < this.queued; index += QUEUE_FIELDS) {
                const end = queue[index + 1]
                if (end < limit) {
                    const below = Math.floor((end - this.top) / pixels)
                    this.emit(queue, index, queue[index], TOP_OFFSET, this.nextRow + below, end - this.top - below * pixels)
                    continue
                }
                queue.copyWithin(kept, index, index + QUEUE_FIELDS)
                kept += QUEUE_FIELDS
                lowest = Math.min(lowest, end)
            }
            this.queued = kept
            this.lowestEnd = lowest
        }
        this.top = limit
        this.nextRow += rows
    }

    private rowPixelsAt(row: number): number {
        const height = row >= FIRST_TAIL_ROW ? this.tailHeights?.[row - FIRST_TAIL_ROW] : undefined
        return height === undefined || height === 0 ? DEFAULT_ROW_PIXELS : height
    }

    /** Excel does not open a file with an anchor below the last row, so this box moves up to end at the bottom of the sheet. */
    private emitInLastRows(queue: Int32Array, index: number): void {
        const bottomRow = MAX_SHEET_ROWS - 1
        let remaining = queue[index + 4]
        let topRow = bottomRow
        while (this.rowPixelsAt(topRow) < remaining) {
            remaining -= this.rowPixelsAt(topRow)
            topRow--
        }
        this.emit(queue, index, topRow, this.rowPixelsAt(topRow) - remaining, bottomRow, this.rowPixelsAt(bottomRow))
    }

    private emit(queue: Int32Array, index: number, topRow: number, topOffset: number, bottomRow: number, bottomOffset: number): void {
        const edges = this.edges as Int32Array
        const row = queue[index]
        const column = queue[index + 2]
        const width = queue[index + 3]
        let left = edgeOf(edges, column + 1) + SIDE_OFFSET
        if (left + width > edgeOf(edges, EXCEL_MAX_COLUMNS)) left = Math.max(0, edgeOf(edges, column) - SIDE_OFFSET - width)
        const leftColumn = findColumn(edges, left)
        const rightColumn = findColumn(edges, left + width)
        const visible = queue[index + 5] === 1
        this.emitted++
        const id = this.firstShapeBlock * SHAPES_PER_BLOCK + this.emitted
        this.shapes.add(`<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;visibility:${visible ? 'visible' : 'hidden'}" fillcolor="#ffffe1" o:insetmode="auto">`
            + '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>'
            + '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox>'
            + '<x:ClientData ObjectType="Note"><x:SizeWithCells/>'
            + `<x:Anchor>${leftColumn}, ${left - edgeOf(edges, leftColumn)}, ${topRow}, ${topOffset}, `
            + `${rightColumn}, ${left + width - edgeOf(edges, rightColumn)}, ${bottomRow}, ${bottomOffset}</x:Anchor>`
            + `<x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${column}</x:Column>${visible ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`)
    }
}
