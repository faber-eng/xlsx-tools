import { cellReference } from './xml'

export const MAX_MERGES_PER_SHEET = 1048576

const COLUMN_BITS = 14
const COLUMN_MASK = (1 << COLUMN_BITS) - 1
const VALUES_PER_MERGE = 3
const INITIAL_CAPACITY = 256

/**
 * Keeps the merged cells of one sheet in 12 bytes each, because the XML must list them after the last row.
 */
export class MergeList {
    private values = new Uint32Array(INITIAL_CAPACITY * VALUES_PER_MERGE)
    private count = 0

    get length(): number {
        return this.count
    }

    add(firstRow: number, firstColumn: number, lastRow: number, lastColumn: number): void {
        if (this.count >= MAX_MERGES_PER_SHEET) {
            throw new Error(`The sheet has more than ${MAX_MERGES_PER_SHEET} merged cells. Use fewer colspan and rowspan cells, or start a new sheet with addSheet.`)
        }
        if (this.count * VALUES_PER_MERGE === this.values.length) {
            const larger = new Uint32Array(this.values.length * 2)
            larger.set(this.values)
            this.values = larger
        }
        const offset = this.count * VALUES_PER_MERGE
        this.values[offset] = firstRow
        this.values[offset + 1] = lastRow
        this.values[offset + 2] = (firstColumn << COLUMN_BITS) | lastColumn
        this.count++
    }

    reference(index: number): string {
        const offset = index * VALUES_PER_MERGE
        const columns = this.values[offset + 2]
        const firstColumn = columns >>> COLUMN_BITS
        const lastColumn = columns & COLUMN_MASK
        return `${cellReference(this.values[offset], firstColumn)}:${cellReference(this.values[offset + 1], lastColumn)}`
    }
}
