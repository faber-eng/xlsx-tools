import { Parser } from 'htmlparser2'
import { parseCellStyle } from './css-style'
import { HtmlInput } from './html-template'
import { CellStyle } from './style-registry'
import { CellInput, RowInput } from './table-layout'

interface CellDraft {
    text: string
    attributes: Record<string, string>
}

interface RowDraft {
    cells: CellInput[]
    style?: CellStyle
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

function toCellInput(draft: CellDraft, rowStyle: CellStyle | undefined): CellInput {
    return {
        value: draft.text.trim(),
        colspan: parseInt(draft.attributes.colspan ?? '1'),
        rowspan: parseInt(draft.attributes.rowspan ?? '1'),
        style: inheritStyle(rowStyle, parseCellStyle(draft.attributes.style, draft.attributes.class))
    }
}

export function parseHtmlTables(input: HtmlInput, onRow?: (row: RowInput) => void): ParsedHtmlTables {
    const html = String(input)
    const rows: RowInput[] = []
    const emit = onRow ?? (row => { rows.push(row) })
    const firstTableTag = /<(table|thead|tbody|tfoot|tr|td|th)[\s>]/i.exec(html.replace(/<!--[\s\S]*?-->/g, ''))
    const isFragment = firstTableTag !== null && firstTableTag[1].toLowerCase() !== 'table'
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
            if (tableDepth !== 1 || cell) return
            if (name === 'tr') {
                row = { cells: [], style: parseCellStyle(attributes.style, attributes.class) }
            } else if ((name === 'td' || name === 'th') && row) {
                cell = { text: '', attributes }
                cellTableDepth = tableDepth
            }
        },
        ontext(text) {
            if (cell) cell.text += text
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
                emit({ cells: row.cells })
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
