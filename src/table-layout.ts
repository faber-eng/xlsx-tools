import { CellType, CellTypingOptions, CellValue, ColumnFormat, toGridCell } from './cell-values'
import { CellStyle } from './style-registry'
import { GridCell } from './workbook-writer'

export interface CellInput {
    value: CellValue
    /** The type of the value. In a header row, the type applies to the column. */
    type?: CellType
    colspan?: number
    rowspan?: number
    style?: CellStyle
}

export interface RowInput {
    cells: CellInput[]
    /** A header row sets the type and the number format of its columns. Its own values stay as they are. */
    header?: boolean
}

export interface TableLayoutOptions extends CellTypingOptions {
    minimumColumnCount?: number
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

export const EXCEL_MAX_COLUMNS = 16384

function spanSize(value: number | undefined): number {
    return value !== undefined && Number.isFinite(value) && value >= 1 ? Math.floor(value) : 1
}

export function asHeaderRows(rows: RowInput[]): RowInput[] {
    const headerRows: RowInput[] = new Array(rows.length)
    for (let index = 0; index < rows.length; index++) headerRows[index] = { ...rows[index], header: true }
    return headerRows
}

export class TableLayout {
    private readonly openRowspans: OpenRowspan[] = []
    private columnFormats: (ColumnFormat | undefined)[] = []
    private bodyRowWritten = false
    private nextRow = 0
    private width: number

    constructor(private readonly target: LayoutTarget, private readonly options: TableLayoutOptions = {}) {
        this.width = options.minimumColumnCount ?? 0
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
        if (row.header && this.bodyRowWritten) this.columnFormats = []
        this.bodyRowWritten = row.header !== true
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
            if (column >= EXCEL_MAX_COLUMNS) {
                throw new Error(`Row ${rowIndex + 1} has more than ${EXCEL_MAX_COLUMNS} columns. Excel cannot show more columns.`)
            }

            let columnSpan = 1
            const requestedColumns = Math.min(spanSize(input.colspan), EXCEL_MAX_COLUMNS - column)
            while (columnSpan < requestedColumns && cells[column + columnSpan] === undefined) columnSpan++

            const cell = row.header ? this.headerCell(input, column, columnSpan) : this.bodyCell(input, column)
            cells[column] = cell
            for (let offset = 1; offset < columnSpan; offset++) {
                cells[column + offset] = { value: '', style: cell.style }
            }

            const rowSpan = spanSize(input.rowspan)
            if (rowSpan > 1) {
                this.openRowspans.push({
                    firstRow: rowIndex,
                    firstColumn: column,
                    columnCount: columnSpan,
                    rowsLeft: rowSpan,
                    style: cell.style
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

    private headerCell(input: CellInput, column: number, columnSpan: number): GridCell {
        const numberFormat = input.style?.numberFormat
        if (input.type || numberFormat) {
            for (let offset = 0; offset < columnSpan; offset++) {
                this.columnFormats[column + offset] = { type: input.type, numberFormat }
            }
        }
        const style = numberFormat ? { ...input.style, numberFormat: undefined } : input.style
        const type = typeof input.value === 'string' ? 'text' : undefined
        return toGridCell(input.value, style, type, undefined, this.options)
    }

    private bodyCell(input: CellInput, column: number): GridCell {
        return toGridCell(input.value, input.style, input.type, this.columnFormats[column], this.options)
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
