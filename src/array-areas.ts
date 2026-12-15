const ARRAY_RANGE = /^([A-Za-z]{1,3})([1-9][0-9]{0,6})(?::([A-Za-z]{1,3})([1-9][0-9]{0,6}))?$/
const MAX_SHEET_COLUMNS = 16384
const MAX_SHEET_ROWS = 1048576
export const MAX_ARRAY_CELLS = 1048576

/** The corners of an array range. All numbers count from 0. */
export interface ArrayBounds {
    firstColumn: number
    firstRow: number
    lastColumn: number
    lastRow: number
}

function columnNumber(letters: string): number {
    let column = 0
    for (let index = 0; index < letters.length; index++) column = column * 26 + (letters.charCodeAt(index) & 31)
    return column
}

/** Reads a cell or a range such as `C2:C4` in A1 notation, in upper or lower case. Returns `undefined` when the text is not one. */
export function parseArrayBounds(range: string): ArrayBounds | undefined {
    const match = typeof range === 'string' ? ARRAY_RANGE.exec(range) : null
    if (match === null) return undefined
    const firstColumn = columnNumber(match[1]) - 1
    const firstRow = parseInt(match[2], 10) - 1
    return {
        firstColumn,
        firstRow,
        lastColumn: match[3] === undefined ? firstColumn : columnNumber(match[3]) - 1,
        lastRow: match[4] === undefined ? firstRow : parseInt(match[4], 10) - 1
    }
}

/**
 * Returns the reason why Excel would not accept the array range of the formula in the cell at `row` and `column` (from 0),
 * or `undefined` when the range is valid. Excel needs the formula in the top left cell of the range.
 */
export function arrayRangeProblem(bounds: ArrayBounds, row: number, column: number): string | undefined {
    if (bounds.firstColumn >= MAX_SHEET_COLUMNS || bounds.lastColumn >= MAX_SHEET_COLUMNS || bounds.firstRow >= MAX_SHEET_ROWS || bounds.lastRow >= MAX_SHEET_ROWS) {
        return `is outside the sheet. The last cell is XFD${MAX_SHEET_ROWS}.`
    }
    if (bounds.lastColumn < bounds.firstColumn || bounds.lastRow < bounds.firstRow) return 'must go from the top left cell to the bottom right cell'
    if (bounds.firstRow !== row || bounds.firstColumn !== column) return 'must start at the cell of the formula. Excel needs the formula in the top left cell of the range.'
    if ((bounds.lastColumn - bounds.firstColumn + 1) * (bounds.lastRow - bounds.firstRow + 1) > MAX_ARRAY_CELLS) return `has more than ${MAX_ARRAY_CELLS} cells`
    return undefined
}

/**
 * The array ranges of one sheet that reach the current row, for the rows in ascending order. One number for each column
 * holds the last row of the range that covers it, so the memory is 64 KiB at most. A range always starts in the current row,
 * because the formula is in its top left cell.
 */
export class ArrayAreas {
    private lastRows: Int32Array | undefined

    /** Returns the reason why a formula in this cell is not valid, or `undefined`. A formula inside the range of another array makes Excel repair the file. */
    formulaProblem(row: number, column: number): string | undefined {
        const lastRows = this.lastRows
        if (lastRows === undefined || column >= MAX_SHEET_COLUMNS || lastRows[column] <= row) return undefined
        return 'is inside the range of an array formula. Only the top left cell of an array range can have a formula.'
    }

    /** Adds a range that `arrayRangeProblem` accepted. Returns the reason why it is not valid when it overlaps an open range. */
    claim(bounds: ArrayBounds): string | undefined {
        let lastRows = this.lastRows
        if (lastRows === undefined) lastRows = this.lastRows = new Int32Array(MAX_SHEET_COLUMNS)
        const row = bounds.firstRow
        for (let column = bounds.firstColumn; column <= bounds.lastColumn; column++) {
            if (lastRows[column] > row) return 'overlaps the range of another array formula'
        }
        const end = bounds.lastRow + 1
        for (let column = bounds.firstColumn; column <= bounds.lastColumn; column++) lastRows[column] = end
        return undefined
    }
}
