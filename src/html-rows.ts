import { isCellType } from './cell-values'
import { CommentValue, MAX_COMMENT_SIDE, MIN_COMMENT_SIDE, resolveNote } from './comments'
import { parseCellStyle } from './css-style'
import { CellFormats, HtmlRichText, INLINE_TAGS } from './html-runs'
import { HtmlTableTracker, HtmlTableListener, isLineBlock } from './html-table-tracker'
import { HtmlAttributes, HtmlTokenHandler, HtmlTokenizer } from './html-tokenizer'
import { HtmlInput } from './html-template'
import { HtmlImageSource, ImageSource, MAX_IMAGE_SIDE, capAltText } from './image-types'
import { RichTextValue } from './rich-text'
import { CellStyle } from './style-registry'
import { CellInput, EXCEL_MAX_COLUMNS, RowInput } from './table-layout'
import { WorkbookLimitError } from './workbook-limits'
import { MAX_CELL_TEXT_LENGTH } from './workbook-writer'
import { XlsxReadError } from './xlsx-read-error'

interface CellDraft {
    text: string
    /** The white space at the end of the text. It is not in `text` yet, because a line break of a tag removes it. */
    space: string
    afterBreak: boolean
    attributes: HtmlAttributes
    link?: string
    image?: Record<string, string>
    formats?: CellFormats
}

interface RowDraft {
    cells: CellInput[]
    style?: CellStyle
    onlyHeaderCells: boolean
    overflowed: boolean
}

export interface ParsedHtmlTables {
    rows: RowInput[]
    tableCount: number
}

const LARGE_HTML_LENGTH = 64 * 1024
const MIN_SLICED_LENGTH = 13

/**
 * V8 makes a string slice that points into the whole input string. A kept slice would hold a large input in memory.
 * The writer holds up to 1,000 rows while it measures the columns, so strings that it keeps get their own memory.
 */
function detach(text: string, large: boolean): string {
    if (!large || text.length < MIN_SLICED_LENGTH) return text
    return Buffer.from(text, 'utf16le').toString('utf16le')
}

function detachStyle(style: CellStyle | undefined, large: boolean): CellStyle | undefined {
    if (!large || style === undefined) return style
    const copy = { ...style }
    if (copy.backgroundColor !== undefined) copy.backgroundColor = detach(copy.backgroundColor, true)
    if (copy.color !== undefined) copy.color = detach(copy.color, true)
    if (copy.borderColor !== undefined) copy.borderColor = detach(copy.borderColor, true)
    if (copy.numberFormat !== undefined) copy.numberFormat = detach(copy.numberFormat, true)
    return copy
}

function inheritStyle(rowStyle: CellStyle | undefined, cellStyle: CellStyle | undefined): CellStyle | undefined {
    if (!rowStyle) return cellStyle
    if (!cellStyle) return rowStyle
    return { ...rowStyle, ...cellStyle }
}

function withNumberFormat(style: CellStyle | undefined, numberFormat: string | undefined): CellStyle | undefined {
    if (numberFormat === undefined || numberFormat.trim() === '') return style
    return { ...style, numberFormat }
}

function firstTableTagName(html: string): string | undefined {
    const pattern = /<!--|<(table|thead|tbody|tfoot|tr|td|th)[\s>]/gi
    let match: RegExpExecArray | null
    while ((match = pattern.exec(html)) !== null) {
        if (match[1] !== undefined) return match[1].toLowerCase()
        const commentEnd = html.indexOf('-->', match.index + 4)
        if (commentEnd === -1) return undefined
        pattern.lastIndex = commentEnd + 3
    }
    return undefined
}

function isBreakSpace(code: number): boolean {
    return code === 32 || code === 10 || code === 13 || code === 9
}

function withoutStartSpace(text: string): string {
    let start = 0
    while (start < text.length && isBreakSpace(text.charCodeAt(start))) start++
    return start === 0 ? text : text.slice(start)
}

function appendCellText(cell: CellDraft, text: string): void {
    const start = cell.text.length + cell.space.length
    if (start >= MAX_CELL_TEXT_LENGTH) return
    let added = cell.text === '' ? text.trimStart() : cell.afterBreak ? withoutStartSpace(text) : text
    if (added === '') return
    if (added.length > MAX_CELL_TEXT_LENGTH - start) added = added.slice(0, MAX_CELL_TEXT_LENGTH - start)
    cell.afterBreak = false
    cell.formats?.mark(start)
    let end = added.length
    while (end > 0 && isBreakSpace(added.charCodeAt(end - 1))) end--
    if (end === 0) {
        cell.space += added
        return
    }
    cell.text += cell.space + (end === added.length ? added : added.slice(0, end))
    cell.space = end === added.length ? '' : added.slice(end)
}

/** `<br>` always starts a new line. A block tag does not, directly after another line break. */
function breakLine(cell: CellDraft, always: boolean): void {
    if (cell.text === '' || cell.text.length + cell.space.length >= MAX_CELL_TEXT_LENGTH) return
    if (cell.space !== '') {
        cell.space = ''
        cell.formats?.cut(cell.text.length)
    }
    if (cell.afterBreak && !always) return
    cell.text += '\n'
    cell.afterBreak = true
}

function imageSide(text: string | undefined): number | undefined {
    if (text === undefined) return undefined
    const match = /^\s*(\d{1,5})(?:px)?\s*$/i.exec(text)
    if (!match) return undefined
    const side = parseInt(match[1], 10)
    return side >= 1 && side <= MAX_IMAGE_SIDE ? side : undefined
}

/** A size that is not good gives the default size, because one wrong attribute of a page must not stop the export. */
function commentSide(text: string | undefined, onBadSize: (() => void) | undefined): number | undefined {
    if (text === undefined) return undefined
    const side = imageSide(text)
    if (side !== undefined && side >= MIN_COMMENT_SIDE && side <= MAX_COMMENT_SIDE) return side
    onBadSize?.()
    return undefined
}

function commentedValue(value: string | RichTextValue, text: string, attributes: HtmlAttributes, large: boolean, onBadSize: (() => void) | undefined): CommentValue {
    const note = resolveNote({
        text: detach(text, large),
        author: detach(attributes.get('data-comment-author') ?? '', large),
        width: commentSide(attributes.get('data-comment-width'), onBadSize),
        height: commentSide(attributes.get('data-comment-height'), onBadSize)
    })
    return new CommentValue(value, note)
}

function parseStyle(attributes: HtmlAttributes, readsLocked: boolean): CellStyle | undefined {
    const style = parseCellStyle(attributes.get('style'), attributes.get('class'))
    if (!readsLocked) return style
    const locked = attributes.get('data-locked')?.trim().toLowerCase()
    if (locked !== 'false' && locked !== 'true') return style
    return { ...style, locked: locked === 'true' }
}

/** A cell whose value comes from an attribute, or that is a link or a formula, has no runs. */
function cellTextValue(draft: CellDraft, large: boolean): string | RichTextValue {
    const attributes = draft.attributes
    const given = attributes.get('data-value')
    const text = detach(given ?? draft.text.trim(), large)
    if (draft.formats === undefined || given !== undefined || draft.link !== undefined) return text
    if (attributes.get('data-type') !== undefined || attributes.get('data-formula') !== undefined) return text
    const runs = draft.formats.runs(text)
    return runs === undefined ? text : new RichTextValue(text, runs)
}

function toCellInput(draft: CellDraft, rowStyle: CellStyle | undefined, large: boolean, readsLocked: boolean, onBadSize?: () => void): CellInput {
    const attributes = draft.attributes
    const type = attributes.get('data-type')?.trim().toLowerCase()
    const cellStyle = inheritStyle(rowStyle, parseStyle(attributes, readsLocked))
    const input: CellInput = {
        value: cellTextValue(draft, large),
        colspan: parseInt(attributes.get('colspan') ?? '1'),
        rowspan: parseInt(attributes.get('rowspan') ?? '1'),
        style: detachStyle(withNumberFormat(cellStyle, attributes.get('data-format')), large)
    }
    if (isCellType(type)) input.type = type
    const note = attributes.get('data-comment')
    if (note !== undefined) input.value = commentedValue(input.value as string | RichTextValue, note, attributes, large, onBadSize)
    const formula = attributes.get('data-formula')
    if (formula !== undefined) input.formula = detach(formula, large)
    if (draft.link !== undefined) input.link = detach(draft.link, large)
    const image = draft.image
    if (image !== undefined) {
        const alt = image.alt === undefined ? undefined : detach(capAltText(image.alt), large)
        input.image = { source: new HtmlImageSource(detach(image.src, large)) as unknown as ImageSource, width: imageSide(image.width), height: imageSide(image.height), alt }
    }
    const list = attributes.get('data-list')
    if (list !== undefined) {
        const items = list.split(',')
        for (let index = 0; index < items.length; index++) items[index] = detach(items[index].trim(), large)
        input.list = items
    }
    return input
}

/** The writer gets the whole input as one string. A tag is a slice of it, so a tag limit would protect no memory. */
const NO_TAG_LIMIT = Number.MAX_SAFE_INTEGER
const ROW_TAGS: ReadonlySet<string> = new Set(['tr', 'td', 'th', 'a', 'img'])
const RICH_TEXT_TAGS: ReadonlySet<string> = new Set([...ROW_TAGS, ...INLINE_TAGS])

function imageAttributes(attributes: HtmlAttributes): Record<string, string> {
    const image: Record<string, string> = { src: attributes.get('src') as string }
    const alt = attributes.get('alt')
    if (alt !== undefined) image.alt = alt
    const width = attributes.get('width')
    if (width !== undefined) image.width = width
    const height = attributes.get('height')
    if (height !== undefined) image.height = height
    return image
}

export class HtmlRowsBuilder implements HtmlTokenHandler, HtmlTableListener {
    wantsText = false
    readonly pauseRequested = false
    readonly tracker = new HtmlTableTracker(this)
    tableCount = 0
    countTables = true
    fragment = false

    private row: RowDraft | undefined
    private cell: CellDraft | undefined
    private inCaption = false
    private rowAttributes: HtmlAttributes | undefined

    constructor(
        private readonly large: boolean, private readonly emit: (row: RowInput) => void, private readonly readsLocked = false,
        private readonly richText?: HtmlRichText, private readonly onBadCommentSize?: () => void
    ) {}

    startTag(name: string, attributes: HtmlAttributes | undefined, offset: number): void {
        if (name === 'tr') this.rowAttributes = attributes
        this.tracker.startTag(name, attributes, offset)
        this.rowAttributes = undefined
        if (name === 'table' && this.tracker.depth === 1) this.fragment = false
        const cell = this.cell
        if (cell !== undefined && this.richText !== undefined && INLINE_TAGS.includes(name)) {
            cell.formats ??= new CellFormats(this.richText)
            cell.formats.openTag(name, attributes?.get('style'))
        }
        if (cell === undefined || this.tracker.depth !== 1) return
        if (name === 'br') breakLine(cell, true)
        else if (isLineBlock(name)) breakLine(cell, false)
        if (attributes === undefined) return
        if (name === 'a') {
            const href = attributes.get('href')
            if (cell.link === undefined && href !== undefined) cell.link = href
        } else if (name === 'img') {
            const source = attributes.get('src')
            if (cell.image === undefined && source !== undefined && source.trim() !== '') cell.image = imageAttributes(attributes)
        }
    }

    endTag(name: string, offset: number, endOffset: number): void {
        if (name === 'table' && this.fragment && this.tracker.depth === 1) return
        this.cell?.formats?.closeTag(name)
        if (this.cell !== undefined && this.tracker.depth === 1 && isLineBlock(name)) breakLine(this.cell, false)
        this.tracker.endTag(name, offset, endOffset)
    }

    text(text: string): void {
        if (this.cell !== undefined) appendCellText(this.cell, text)
    }

    styleText(_text: string): void {}

    tableOpen(depth: number, _offset: number): void {
        if (depth === 1 && this.countTables) this.tableCount++
    }

    tableClose(_depth: number, _endOffset: number): void {}

    rowOpen(depth: number): void {
        if (depth !== 1) return
        const attributes = this.rowAttributes
        this.row = { cells: [], style: attributes === undefined ? undefined : parseStyle(attributes, this.readsLocked), onlyHeaderCells: true, overflowed: false }
    }

    rowClose(depth: number): void {
        const row = this.row
        if (depth !== 1 || row === undefined) return
        this.row = undefined
        if (row.overflowed) return
        this.emit({ cells: row.cells, header: row.onlyHeaderCells && row.cells.length > 0 })
    }

    cellOpen(depth: number, name: string, attributes: HtmlAttributes | undefined): void {
        if (depth !== 1) return
        this.inCaption = name === 'caption'
        if (this.inCaption || attributes === undefined || this.row === undefined || this.row.overflowed) return
        if (name === 'td') this.row.onlyHeaderCells = false
        this.cell = { text: '', space: '', afterBreak: false, attributes }
        this.wantsText = true
    }

    cellClose(depth: number): void {
        if (depth !== 1) return
        this.wantsText = false
        this.inCaption = false
        const cell = this.cell
        this.cell = undefined
        const row = this.row
        if (cell === undefined || row === undefined || row.overflowed) return
        row.cells.push(toCellInput(cell, row.style, this.large, this.readsLocked, this.onBadCommentSize))
        if (row.cells.length <= EXCEL_MAX_COLUMNS) return
        row.overflowed = true
        const cells = row.cells
        row.cells = []
        this.emit({ cells, header: row.onlyHeaderCells })
        throw ROW_OVERFLOW
    }
}

const ROW_OVERFLOW = Symbol('row overflow')

function writerError(error: unknown): unknown {
    if (!(error instanceof XlsxReadError)) return error
    if (error.code === 'LIMIT') return new WorkbookLimitError(error.message)
    return new Error(error.message, { cause: error })
}

/** With `readsLocked`, the attribute `data-locked` sets the lock of a cell. Only a protected sheet needs it. */
export function parseHtmlTables(
    input: HtmlInput, onRow?: (row: RowInput) => void, readsLocked = false, richText?: HtmlRichText, onBadCommentSize?: () => void
): ParsedHtmlTables {
    const html = String(input)
    const rows: RowInput[] = []
    const emit = onRow ?? (row => { rows.push(row) })
    const builder = new HtmlRowsBuilder(html.length > LARGE_HTML_LENGTH, emit, readsLocked, richText, onBadCommentSize)
    const firstTag = firstTableTagName(html)
    try {
        if (firstTag !== undefined && firstTag !== 'table') {
            builder.countTables = false
            builder.tracker.startTag('table', undefined, 0)
            builder.countTables = true
            builder.fragment = true
        }
        const tokenizer = new HtmlTokenizer(builder, 'text', richText === undefined ? ROW_TAGS : RICH_TEXT_TAGS, 0, NO_TAG_LIMIT)
        tokenizer.write(html)
        tokenizer.end()
        builder.tracker.finish(html.length)
    } catch (error) {
        if (error !== ROW_OVERFLOW) throw writerError(error)
    }
    return { rows, tableCount: builder.tableCount }
}

export function parseHtmlRows(input: HtmlInput, readsLocked = false, richText?: HtmlRichText, onBadCommentSize?: () => void): RowInput[] {
    return parseHtmlTables(input, undefined, readsLocked, richText, onBadCommentSize).rows
}
