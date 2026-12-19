import { MAX_COLUMN, MAX_FORMULA_CHARS, MAX_ROW, RowInsertPlan, compileFormula, insertRows } from './formula-references'
import { XlsxReadError } from './xlsx-read-error'
import { columnName } from './xml'

export interface RangeBounds {
    firstColumn: number
    firstRow: number
    lastColumn: number
    lastRow: number
}

const CELL_OR_RANGE = /^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})(?::\$?([A-Za-z]{1,3})\$?([0-9]{1,7}))?$/

function columnNumber(letters: string): number {
    let column = 0
    for (let index = 0; index < letters.length; index++) column = column * 26 + (letters.charCodeAt(index) & 31)
    return column
}

/** Reads `A1` or `A1:C5`, with or without `$`. Whole column and whole row ranges give `undefined`, as does text that is not a reference. */
export function parseRangeText(text: string): RangeBounds | undefined {
    const match = CELL_OR_RANGE.exec(text)
    if (match === null) return undefined
    const firstColumn = columnNumber(match[1])
    const firstRow = Number(match[2])
    const lastColumn = match[3] === undefined ? firstColumn : columnNumber(match[3])
    const lastRow = match[4] === undefined ? firstRow : Number(match[4])
    if (firstColumn < 1 || lastColumn < 1 || firstColumn > MAX_COLUMN || lastColumn > MAX_COLUMN) return undefined
    if (firstRow < 1 || lastRow < 1 || firstRow > MAX_ROW || lastRow > MAX_ROW) return undefined
    return {
        firstColumn: Math.min(firstColumn, lastColumn),
        firstRow: Math.min(firstRow, lastRow),
        lastColumn: Math.max(firstColumn, lastColumn),
        lastRow: Math.max(firstRow, lastRow)
    }
}

export function formatRange(bounds: RangeBounds): string {
    const first = `${columnName(bounds.firstColumn - 1)}${bounds.firstRow}`
    if (bounds.firstColumn === bounds.lastColumn && bounds.firstRow === bounds.lastRow) return first
    return `${first}:${columnName(bounds.lastColumn - 1)}${bounds.lastRow}`
}

/** The new row of a cell below an insert point. A cell on the row of the point stays. */
export function movedRow(row: number, plan: RowInsertPlan): number {
    return row + plan.cumulative[plan.countBefore(row)]
}

/** Moves the rows of a range: the start follows the cell rule, and the end grows with the points at or above it. A range past the last row is cut. */
export function movedBounds(bounds: RangeBounds, plan: RowInsertPlan): RangeBounds | undefined {
    const firstRow = bounds.firstRow + plan.cumulative[plan.countBefore(bounds.firstRow)]
    const lastRow = bounds.lastRow === MAX_ROW ? MAX_ROW : bounds.lastRow + plan.cumulative[plan.countThrough(bounds.lastRow)]
    if (firstRow > MAX_ROW) return undefined
    return { firstColumn: bounds.firstColumn, firstRow, lastColumn: bounds.lastColumn, lastRow: Math.min(lastRow, MAX_ROW) }
}

/** Moves a list of ranges separated by spaces, as in `sqref`. A single cell on the row of a point grows to the new rows. A part that is not a plain range stays. */
export function moveRangeList(text: string, plan: RowInsertPlan): string {
    if (plan.rows.length === 0) return text
    const parts = text.split(/\s+/)
    let output = ''
    for (let index = 0; index < parts.length; index++) {
        const part = parts[index]
        if (part === '') continue
        const bounds = parseRangeText(part)
        const moved = bounds === undefined ? undefined : movedBounds(bounds, plan)
        if (bounds !== undefined && moved === undefined) continue
        output += (output === '' ? '' : ' ') + (moved === undefined ? part : formatRange(moved))
    }
    return output
}


/** Applies rule T to the references of one formula text. */
export function movedFormula(text: string, plan: RowInsertPlan, ownerIsTarget: boolean, insidePoint = -1): string {
    if (plan.rows.length === 0 || text.length === 0) return text
    plan.formulaTooLong = false
    const moved = insertRows(compileFormula(text, true), plan, ownerIsTarget, insidePoint)
    if (plan.formulaTooLong) throw new XlsxReadError('LIMIT', `A formula is longer than ${MAX_FORMULA_CHARS} characters after the rows moved`)
    return moved
}

/** The column (from 1) and row (from 1) of a cell reference such as `B12`, or -1 in both when the text is not one. */
export const cellPosition = { column: -1, row: -1 }

export function parseCellPosition(text: string): boolean {
    let index = 0
    let column = 0
    const length = text.length
    while (index < length) {
        const code = text.charCodeAt(index)
        if (code >= 65 && code <= 90) column = column * 26 + code - 64
        else if (code >= 97 && code <= 122) column = column * 26 + code - 96
        else break
        index++
    }
    if (index === 0 || index > 3 || index === length) return fail()
    let row = 0
    const digitsStart = index
    while (index < length) {
        const code = text.charCodeAt(index)
        if (code < 48 || code > 57) return fail()
        row = row * 10 + code - 48
        index++
    }
    if (index - digitsStart > 7 || row < 1 || row > MAX_ROW || column > MAX_COLUMN) return fail()
    cellPosition.column = column
    cellPosition.row = row
    return true
}

function fail(): boolean {
    cellPosition.column = -1
    cellPosition.row = -1
    return false
}
