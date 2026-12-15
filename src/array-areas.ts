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
 * The array ranges of one sheet that reach the current row, for the rows in ascending order. A segment tree over the columns
 * holds the last row of the range that covers each column (the largest value in each node, with a lazy assignment). A check
 * and a claim cost O(log columns) for each range, so a row of 16,384 columns in one range is no slower than a range of one
 * cell. The memory is 256 KiB at most for each sheet.
 */
export class ArrayAreas {
    private highest: Int32Array | undefined
    private pending: Int32Array | undefined

    /** Returns the reason why a formula in this cell is not valid, or `undefined`. A formula inside the range of another array makes Excel repair the file. */
    formulaProblem(row: number, column: number): string | undefined {
        const highest = this.highest
        if (highest === undefined || column >= MAX_SHEET_COLUMNS || highest[1] <= row) return undefined
        if (this.pointValue(column) <= row) return undefined
        return 'is inside the range of an array formula. Only the top left cell of an array range can have a formula.'
    }

    /** Adds a range that `arrayRangeProblem` accepted. Returns the reason why it is not valid when it overlaps an open range. */
    claim(bounds: ArrayBounds): string | undefined {
        if (this.highest === undefined) {
            this.highest = new Int32Array(2 * MAX_SHEET_COLUMNS)
            this.pending = new Int32Array(2 * MAX_SHEET_COLUMNS)
        }
        if (this.rangeMax(1, 0, MAX_SHEET_COLUMNS - 1, bounds.firstColumn, bounds.lastColumn) > bounds.firstRow) return 'overlaps the range of another array formula'
        this.assign(1, 0, MAX_SHEET_COLUMNS - 1, bounds.firstColumn, bounds.lastColumn, bounds.lastRow + 1)
        return undefined
    }

    private pointValue(column: number): number {
        let node = 1
        let low = 0
        let high = MAX_SHEET_COLUMNS - 1
        while (low < high) {
            this.push(node)
            const middle = (low + high) >> 1
            if (column <= middle) {
                node *= 2
                high = middle
            } else {
                node = node * 2 + 1
                low = middle + 1
            }
        }
        return (this.highest as Int32Array)[node]
    }

    private push(node: number): void {
        const pending = this.pending as Int32Array
        const value = pending[node]
        if (value === 0) return
        const highest = this.highest as Int32Array
        highest[node * 2] = value
        highest[node * 2 + 1] = value
        pending[node * 2] = value
        pending[node * 2 + 1] = value
        pending[node] = 0
    }

    private rangeMax(node: number, low: number, high: number, from: number, to: number): number {
        const highest = this.highest as Int32Array
        if (from <= low && high <= to) return highest[node]
        this.push(node)
        const middle = (low + high) >> 1
        let result = 0
        if (from <= middle) result = this.rangeMax(node * 2, low, middle, from, to)
        if (to > middle) {
            const right = this.rangeMax(node * 2 + 1, middle + 1, high, from, to)
            if (right > result) result = right
        }
        return result
    }

    private assign(node: number, low: number, high: number, from: number, to: number, value: number): void {
        const highest = this.highest as Int32Array
        if (from <= low && high <= to) {
            highest[node] = value
            ;(this.pending as Int32Array)[node] = value
            return
        }
        this.push(node)
        const middle = (low + high) >> 1
        if (from <= middle) this.assign(node * 2, low, middle, from, to, value)
        if (to > middle) this.assign(node * 2 + 1, middle + 1, high, from, to, value)
        const left = highest[node * 2]
        const right = highest[node * 2 + 1]
        highest[node] = left > right ? left : right
    }
}
