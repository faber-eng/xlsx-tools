import { EXCEL_MAX_ROWS } from './workbook-writer'

const MAX_COLUMNS = 16384
const CELL_REFERENCE = /^([A-Za-z]{1,3})([1-9][0-9]{0,6})$/

export interface CellPosition {
    column: number
    row: number
}

export function parseCellReference(reference: string): CellPosition {
    const match = typeof reference === 'string' ? CELL_REFERENCE.exec(reference) : null
    if (!match) throw new Error(`The image cell "${reference}" is not a cell reference such as A1`)
    let column = 0
    const letters = match[1].toUpperCase()
    for (let index = 0; index < letters.length; index++) column = column * 26 + letters.charCodeAt(index) - 64
    const row = parseInt(match[2], 10)
    if (column > MAX_COLUMNS || row > EXCEL_MAX_ROWS) throw new Error(`The image cell "${reference}" is outside the sheet. The last cell is XFD${EXCEL_MAX_ROWS}.`)
    return { column: column - 1, row: row - 1 }
}
