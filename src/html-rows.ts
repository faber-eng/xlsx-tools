import { Parser } from 'htmlparser2'
import { isCellType } from './cell-values'
import { parseCellStyle } from './css-style'
import { HtmlInput } from './html-template'
import { HtmlImageSource, ImageSource, MAX_IMAGE_SIDE } from './image-types'
import { CellStyle } from './style-registry'
import { CellInput, RowInput } from './table-layout'
import { MAX_CELL_TEXT_LENGTH } from './workbook-writer'

interface CellDraft {
    text: string
    attributes: Record<string, string>
    link?: string
    image?: Record<string, string>
}

interface RowDraft {
    cells: CellInput[]
    style?: CellStyle
    onlyHeaderCells: boolean
}

export interface ParsedHtmlTables {
    rows: RowInput[]
    tableCount: number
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

function appendCellText(current: string, text: string): string {
    if (current.length >= MAX_CELL_TEXT_LENGTH) return current
    const added = current === '' ? text.trimStart() : text
    return current + added.slice(0, MAX_CELL_TEXT_LENGTH - current.length)
}

function imageSide(text: string | undefined): number | undefined {
    if (text === undefined) return undefined
    const match = /^\s*(\d{1,5})(?:px)?\s*$/i.exec(text)
    if (!match) return undefined
    const side = parseInt(match[1], 10)
    return side >= 1 && side <= MAX_IMAGE_SIDE ? side : undefined
}

function toCellInput(draft: CellDraft, rowStyle: CellStyle | undefined): CellInput {
    const attributes = draft.attributes
    const type = attributes['data-type']?.trim().toLowerCase()
    const cellStyle = inheritStyle(rowStyle, parseCellStyle(attributes.style, attributes.class))
    const input: CellInput = {
        value: attributes['data-value'] ?? draft.text.trim(),
        colspan: parseInt(attributes.colspan ?? '1'),
        rowspan: parseInt(attributes.rowspan ?? '1'),
        style: withNumberFormat(cellStyle, attributes['data-format'])
    }
    if (isCellType(type)) input.type = type
    const formula = attributes['data-formula']
    if (formula !== undefined) input.formula = formula
    if (draft.link !== undefined) input.link = draft.link
    const image = draft.image
    if (image !== undefined) {
        input.image = { source: new HtmlImageSource(image.src) as unknown as ImageSource, width: imageSide(image.width), height: imageSide(image.height), alt: image.alt }
    }
    const list = attributes['data-list']
    if (list !== undefined) {
        const items = list.split(',')
        for (let index = 0; index < items.length; index++) items[index] = items[index].trim()
        input.list = items
    }
    return input
}

export function parseHtmlTables(input: HtmlInput, onRow?: (row: RowInput) => void): ParsedHtmlTables {
    const html = String(input)
    const rows: RowInput[] = []
    const emit = onRow ?? (row => { rows.push(row) })
    const firstTag = firstTableTagName(html)
    const isFragment = firstTag !== undefined && firstTag !== 'table'
    let tableDepth = isFragment ? 1 : 0
    let tableCount = 0
    let row: RowDraft | undefined
    let cell: CellDraft | undefined
    let cellTableDepth = 0

    const parser = new Parser({
        onopentag(name, attributes) {
            if (name === 'table') {
                tableDepth++
                if (tableDepth === 1) tableCount++
                return
            }
            if (name === 'a' && cell && tableDepth === cellTableDepth) {
                if (cell.link === undefined && attributes.href !== undefined) cell.link = attributes.href
                return
            }
            if (name === 'img' && cell && tableDepth === cellTableDepth) {
                if (cell.image === undefined && attributes.src !== undefined && attributes.src.trim() !== '') cell.image = attributes
                return
            }
            if (tableDepth !== 1 || cell) return
            if (name === 'tr') {
                row = { cells: [], style: parseCellStyle(attributes.style, attributes.class), onlyHeaderCells: true }
            } else if ((name === 'td' || name === 'th') && row) {
                cell = { text: '', attributes }
                if (name === 'td') row.onlyHeaderCells = false
                cellTableDepth = tableDepth
            }
        },
        ontext(text) {
            if (cell) cell.text = appendCellText(cell.text, text)
        },
        onclosetag(name) {
            if (name === 'table') {
                tableDepth--
                return
            }
            if ((name === 'td' || name === 'th') && cell && tableDepth === cellTableDepth) {
                row?.cells.push(toCellInput(cell, row.style))
                cell = undefined
            } else if (name === 'tr' && row && !cell && tableDepth === 1) {
                emit({ cells: row.cells, header: row.onlyHeaderCells && row.cells.length > 0 })
                row = undefined
            }
        }
    }, { decodeEntities: true, lowerCaseTags: true, lowerCaseAttributeNames: true })

    parser.write(html)
    parser.end()
    return { rows, tableCount }
}

export function parseHtmlRows(input: HtmlInput): RowInput[] {
    return parseHtmlTables(input).rows
}
