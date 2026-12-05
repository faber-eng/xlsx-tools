import { CellStyle } from './style-registry'
import { GridCell } from './workbook-writer'

export interface CellInput {
    value: string | number | null
    colspan?: number
    rowspan?: number
    style?: CellStyle
}

export interface RowInput {
    cells: CellInput[]
}

export interface LayoutTarget {
    writeRow(cells: GridCell[]): void
    addMerge(firstRow: number, firstColumn: number, lastRow: number, lastColumn: number): void
}

interface OpenRowspan {
    firstRow: number
    firstColumn: number
    columnCount: number
    rowsLeft: number
    style?: CellStyle
}

function spanSize(value: number | undefined): number {
    return value !== undefined && Number.isFinite(value) && value >= 1 ? Math.floor(value) : 1
}

export class TableLayout {
    private readonly openRowspans: OpenRowspan[] = []
    private nextRow = 0
    private width: number

    constructor(private readonly target: LayoutTarget, minimumColumnCount = 0) {
        this.width = minimumColumnCount
    }

    get rowCount(): number {
        return this.nextRow
    }

    get columnCount(): number {
        return this.width
    }

    get hasOpenRowspans(): boolean {
        return this.openRowspans.length > 0
    }

    addRow(row: RowInput): void {
        if (row.cells.length === 0 && !this.hasOpenRowspans) return
        const rowIndex = this.nextRow
        const cells: (GridCell | undefined)[] = []

        for (const span of this.openRowspans) {
            for (let offset = 0; offset < span.columnCount; offset++) {
                cells[span.firstColumn + offset] = { value: '', style: span.style }
            }
        }

        let column = 0
        for (const input of row.cells) {
            while (cells[column] !== undefined) column++

            let columnSpan = 1
            const requestedColumns = spanSize(input.colspan)
            while (columnSpan < requestedColumns && cells[column + columnSpan] === undefined) columnSpan++

            cells[column] = { value: input.value, style: input.style }
            for (let offset = 1; offset < columnSpan; offset++) {
                cells[column + offset] = { value: '', style: input.style }
            }

            const rowSpan = spanSize(input.rowspan)
            if (rowSpan > 1) {
                this.openRowspans.push({
                    firstRow: rowIndex,
                    firstColumn: column,
                    columnCount: columnSpan,
                    rowsLeft: rowSpan,
                    style: input.style
                })
            } else if (columnSpan > 1) {
                this.target.addMerge(rowIndex, column, rowIndex, column + columnSpan - 1)
            }

            column += columnSpan
        }

        this.width = Math.max(this.width, cells.length)
        const filledCells: GridCell[] = Array.from({ length: this.width }, (_, index) => cells[index] ?? { value: '' })

        this.target.writeRow(filledCells)
        this.nextRow++
        this.closeFinishedRowspans()
    }

    finish(): void {
        const lastRow = this.nextRow - 1
        for (const span of this.openRowspans.splice(0)) {
            this.mergeRowspan(span, lastRow)
        }
    }

    private closeFinishedRowspans(): void {
        for (let index = this.openRowspans.length - 1; index >= 0; index--) {
            const span = this.openRowspans[index]
            span.rowsLeft--
            if (span.rowsLeft > 0) continue
            this.openRowspans.splice(index, 1)
            this.mergeRowspan(span, this.nextRow - 1)
        }
    }

    private mergeRowspan(span: OpenRowspan, lastRow: number): void {
        const lastColumn = span.firstColumn + span.columnCount - 1
        if (lastRow > span.firstRow || lastColumn > span.firstColumn) {
            this.target.addMerge(span.firstRow, span.firstColumn, lastRow, lastColumn)
        }
    }
}
