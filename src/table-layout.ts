import { CellType, CellTypingOptions, CellValue, ColumnFormat, toGridCell } from './cell-values'
import { assertCellWithoutValue, headerValueType, otherCellValue } from './cell-input'
import { ArrayAreas, ArrayBounds, parseArrayBounds } from './array-areas'
import { isErrorResult, linkFormula, linkStyle, listFormula, normalizeArrayRange, normalizeFormula, safeLink } from './cell-features'
import { ResolvedImageCell } from './image-cells'
import { CellImage } from './image-types'
import { CommentValue, ResolvedNote } from './comments'
import { Budget, cellLimitError } from './limits'
import { FormulaValue, LinkValue } from './object-values'
import { RichTextValue } from './rich-text'
import { CellStyle } from './style-registry'
import { EXCEL_MAX_COLUMNS } from './workbook-limits'
import { EXCEL_MAX_ROWS, GridCell } from './workbook-writer'

export interface CellInput {
    /**
     * A `FormulaValue` from the reader or from `formula()` writes a live formula with its result. Use it without `formula`.
     * A value from `richText()` writes a text with parts that have their own format.
     * A value from `comment()` writes a value with a note.
     * `null` and `undefined` make an empty cell. A plain object or an array becomes JSON text.
     */
    value: CellValue | FormulaValue | RichTextValue | CommentValue
    /** The type of the value. In a header row, the type applies to the column. */
    type?: CellType
    colspan?: number
    rowspan?: number
    style?: CellStyle
    /** An Excel formula, with or without the leading `=`. `value` is the saved result. */
    formula?: string
    /** A link target: http, https, mailto, ftp, file, or `#Sheet2!A1` for a cell. The writer saves it as a `HYPERLINK` formula. */
    link?: string
    /** In a header cell: the items of a dropdown list for the data rows of the column. */
    list?: string[]
    /** In a header cell: a formula for the dropdown list items, for example `'Units'!$A$2:$A$9`. The writer keeps it as it is. */
    listFormula?: string
    /** In a header cell with `list` or `listFormula`: the last row of the dropdown range, up to 1,048,576. The range then does not depend on the rows that you write. */
    listLastRow?: number
    /** A picture over the cell. The picture floats over the sheet. The cell keeps its value. Only `createXlsxWriter` writes pictures. */
    image?: CellImage
}

export interface RowInput {
    cells: CellInput[]
    /** A header row sets the type and the number format of its columns. Its own values stay as they are. */
    header?: boolean
    /** The number of row numbers to skip before this row. The writer writes no XML for them, so the file stays small. */
    skipRows?: number
    /** Writes only the cells that have a value, a style or a formula. The writer does not fill the row to the table width. */
    sparse?: boolean
}

export const PACKED_ROW = Symbol('packedRow')

export interface PackedColumns {
    columns: number[]
    width: number
}

export interface PackedRow extends PackedColumns {
    values: CellValue[]
}

/**
 * A sparse body row that holds only the values of its cells. The types keep spans, formulas, links, images, styles and header rows out of it:
 * it has no `CellInput`.
 */
export interface PackedRowInput extends RowInput {
    cells: never[]
    header?: never
    [PACKED_ROW]?: PackedRow
}

export interface TableLayoutOptions extends CellTypingOptions {
    minimumColumnCount?: number
}

export interface LayoutTarget {
    writeRow(cells: GridCell[]): void
    writePackedRow?(cells: GridCell[], packed: PackedColumns): void
    skipRows(count: number): void
    addMerge(firstRow: number, firstColumn: number, lastRow: number, lastColumn: number): void
}

interface OpenRowspan {
    firstRow: number
    firstColumn: number
    columnCount: number
    rowsLeft: number
    style?: CellStyle
}

export { EXCEL_MAX_COLUMNS }

function spanSize(value: number | undefined): number {
    return value !== undefined && Number.isFinite(value) && value >= 1 ? Math.floor(value) : 1
}

export function asHeaderRows(rows: RowInput[]): RowInput[] {
    const headerRows: RowInput[] = new Array(rows.length)
    for (let index = 0; index < rows.length; index++) headerRows[index] = { ...rows[index], header: true }
    return headerRows
}

function assertRoom(budget: Budget, cells: number): void {
    if (budget.used + cells > budget.limit) throw cellLimitError(budget)
}

const OMITTED = { omitted: true } as const

function isEmptyCell(cell: GridCell): boolean {
    return (cell.value === null || cell.value === '') && cell.style === undefined && cell.formula === undefined && cell.image === undefined && cell.extra === undefined
}

function sparseCells(cells: (GridCell | undefined)[]): GridCell[] {
    const result: GridCell[] = new Array(cells.length)
    for (let index = 0; index < cells.length; index++) {
        const cell = cells[index]
        result[index] = cell === undefined || isEmptyCell(cell) ? { value: null, extra: OMITTED } : cell
    }
    return result
}

export class TableLayout {
    private readonly openRowspans: OpenRowspan[] = []
    private columnFormats: (ColumnFormat | undefined)[] = []
    private bodyRowWritten = false
    private nextRow = 0
    private readonly arrayAreas = new ArrayAreas()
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

    /** With a `budget`, the layout counts the cells of each row and stops before it builds cells past the limit. */
    addRow(row: RowInput, budget?: Budget): void {
        if (row.skipRows !== undefined && row.skipRows > 0) this.skipRows(row.skipRows, budget)
        if (row.cells.length === 0) {
            const packed = (row as PackedRowInput)[PACKED_ROW]
            if (packed !== undefined) {
                this.addPackedRow(packed)
                return
            }
            if (!this.hasOpenRowspans) return
        }
        if (budget !== undefined) assertRoom(budget, this.width)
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

            if (input?.value === undefined) assertCellWithoutValue(input, rowIndex, column)
            let columnSpan = 1
            const requestedColumns = Math.min(spanSize(input.colspan), EXCEL_MAX_COLUMNS - column)
            while (columnSpan < requestedColumns && cells[column + columnSpan] === undefined) columnSpan++
            if (columnSpan > 1 && budget !== undefined) assertRoom(budget, column + columnSpan)

            let given = input
            let note: ResolvedNote | undefined
            if (input.value instanceof CommentValue) {
                note = input.value.note
                given = this.unpackComment(input, input.value, rowIndex)
            }
            const formulaValue = given.value instanceof FormulaValue ? given.value : undefined
            const resolved = formulaValue === undefined ? given : this.unpackFormula(given, formulaValue, rowIndex)
            const cell = row.header ? this.headerCell(resolved, rowIndex, column, columnSpan) : this.bodyCell(resolved, rowIndex, column, formulaValue)
            if (formulaValue !== undefined) this.markFormula(cell, formulaValue, column)
            if (cell.formula !== undefined) this.placeFormula(cell, rowIndex, column)
            if (note !== undefined) cell.extra = { ...cell.extra, comment: note }
            const placed = (input as ResolvedImageCell).resolvedImage
            if (placed !== undefined) {
                cell.image = placed
                cell.imageColumns = columnSpan
            }
            if (columnSpan > 1) cell.spanColumns = columnSpan
            cells[column] = cell
            for (let offset = 1; offset < columnSpan; offset++) {
                const filler: GridCell = { value: '', style: cell.style }
                if (cell.listFormula !== undefined) {
                    filler.listFormula = cell.listFormula
                    filler.listLastRow = cell.listLastRow
                }
                cells[column + offset] = filler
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
        if (budget !== undefined) assertRoom(budget, this.width)
        const filledCells = row.sparse === true ? sparseCells(cells) : Array.from({ length: this.width }, (_, index) => cells[index] ?? { value: '' })

        if (budget !== undefined) budget.used += this.width
        this.target.writeRow(filledCells)
        this.nextRow++
        this.closeFinishedRowspans()
    }

    private addPackedRow(packed: PackedRow): void {
        if (this.hasOpenRowspans) throw new Error('A packed row cannot be inside a rowspan')
        if (this.target.writePackedRow === undefined) throw new Error('This target takes no packed row')
        this.bodyRowWritten = true
        const cells: GridCell[] = []
        const columns: number[] = []
        for (let index = 0; index < packed.values.length; index++) {
            const column = packed.columns[index]
            const cell = toGridCell(packed.values[index], undefined, undefined, this.columnFormats[column], this.options)
            if (isEmptyCell(cell)) continue
            cells.push(cell)
            columns.push(column)
        }
        this.width = Math.max(this.width, packed.width)
        this.target.writePackedRow(cells, { columns, width: packed.width })
        this.nextRow++
    }

    /**
     * Same output as `addRow`. While rowspans are open, a skip writes one row for each skipped row, so this waits for
     * `pace` after each of them. `pace` returns a promise when the writer must wait.
     */
    async addRowPaced(row: RowInput, pace: () => Promise<void> | undefined, budget?: Budget): Promise<void> {
        const count = row.skipRows
        if (count === undefined || count <= 0 || !this.hasOpenRowspans) {
            this.addRow(row, budget)
            return
        }
        let left = count
        while (left > 0 && this.hasOpenRowspans) {
            this.addSkippedRow(budget)
            left--
            const wait = pace()
            if (wait !== undefined) await wait
        }
        this.addRow({ ...row, skipRows: left }, budget)
    }

    /** A skipped row is no body row, so a header row after it keeps the column formats. */
    private addSkippedRow(budget: Budget | undefined): void {
        const bodyRowWritten = this.bodyRowWritten
        this.addRow({ cells: [] }, budget)
        this.bodyRowWritten = bodyRowWritten
    }

    private skipRows(count: number, budget: Budget | undefined): void {
        let left = count
        while (left > 0 && this.hasOpenRowspans) {
            this.addSkippedRow(budget)
            left--
        }
        if (left === 0) return
        this.target.skipRows(left)
        this.nextRow += left
    }

    finish(): void {
        const lastRow = this.nextRow - 1
        for (const span of this.openRowspans.splice(0)) {
            this.mergeRowspan(span, lastRow)
        }
    }

    private unpackComment(input: CellInput, commented: CommentValue, rowIndex: number): CellInput {
        const value = commented.value
        if (!(value instanceof LinkValue)) return { ...input, value }
        if (input.link !== undefined) throw new Error(`The cell in row ${rowIndex + 1} has a link value and a link. Use one of them.`)
        return { ...input, value: value.text, link: value.url }
    }

    private unpackFormula(input: CellInput, formulaValue: FormulaValue, rowIndex: number): CellInput {
        if (input.formula !== undefined) throw new Error(`The cell in row ${rowIndex + 1} has a formula value and a formula. Use one of them.`)
        return { ...input, value: formulaValue.result, formula: formulaValue.formula }
    }

    private placeFormula(cell: GridCell, rowIndex: number, column: number): void {
        const range = cell.arrayRange
        const where = `The formula in row ${rowIndex + 1}, column ${column + 1}`
        if (range === undefined) {
            const problem = this.arrayAreas.formulaProblem(rowIndex, column)
            if (problem !== undefined) throw new Error(`${where} ${problem}`)
            return
        }
        const problem = this.arrayAreas.claim(parseArrayBounds(range) as ArrayBounds)
        if (problem !== undefined) throw new Error(`The array range "${range}" in row ${rowIndex + 1} ${problem}`)
    }

    private markFormula(cell: GridCell, formulaValue: FormulaValue, column: number): void {
        if (cell.formula === undefined) return
        if (formulaValue.array !== undefined) cell.arrayRange = normalizeArrayRange(formulaValue.array, this.nextRow, column)
        if (isErrorResult(cell.value)) cell.errorResult = true
    }

    private headerCell(input: CellInput, rowIndex: number, column: number, columnSpan: number): GridCell {
        const numberFormat = input.style?.numberFormat
        if (input.type || numberFormat) {
            for (let offset = 0; offset < columnSpan; offset++) {
                this.columnFormats[column + offset] = { type: input.type, numberFormat }
            }
        }
        const style = numberFormat ? { ...input.style, numberFormat: undefined } : input.style
        const value = this.cellValue(input, rowIndex, column)
        const cell = this.withFeatures(toGridCell(value, style, headerValueType(value), undefined, this.options), input, rowIndex)
        if (input.list !== undefined && input.listFormula !== undefined) {
            throw new Error(`The header cell in row ${rowIndex + 1}, column ${column + 1} has list and listFormula. Use one of them.`)
        }
        if (input.list !== undefined) {
            const formula = listFormula(input.list, rowIndex + 1, column + 1)
            if (formula !== undefined) cell.listFormula = formula
        }
        if (input.listFormula !== undefined) {
            const formula = normalizeFormula(input.listFormula, rowIndex + 1)
            if (formula !== undefined) cell.listFormula = formula
        }
        if (input.listLastRow !== undefined) {
            const lastRow = input.listLastRow
            if (!Number.isInteger(lastRow) || lastRow < rowIndex + 2 || lastRow > EXCEL_MAX_ROWS) {
                throw new Error(`listLastRow in row ${rowIndex + 1}, column ${column + 1} must be a whole number from ${rowIndex + 2} to ${EXCEL_MAX_ROWS}`)
            }
            if (cell.listFormula !== undefined) cell.listLastRow = lastRow
        }
        return cell
    }

    private bodyCell(input: CellInput, rowIndex: number, column: number, formulaValue?: FormulaValue): GridCell {
        const type = formulaValue !== undefined && typeof formulaValue.result === 'string' ? 'text' : input.type
        const cell = toGridCell(this.cellValue(input, rowIndex, column), input.style, type, this.columnFormats[column], this.options)
        return this.withFeatures(cell, input, rowIndex)
    }

    private cellValue(input: CellInput, rowIndex: number, column: number): CellValue | RichTextValue {
        const value = input.value
        return typeof value === 'string' || typeof value === 'number' ? value : otherCellValue(value, rowIndex, column)
    }

    private withFeatures(cell: GridCell, input: CellInput, rowIndex: number): GridCell {
        const hasFormula = input.formula !== undefined && input.formula.trim().replace(/^=/, '') !== ''
        const target = input.link === undefined ? undefined : safeLink(input.link)
        if (hasFormula && target !== undefined) {
            throw new Error(`The cell in row ${rowIndex + 1} has a formula and a link. Use one of them.`)
        }
        if (hasFormula) {
            cell.formula = normalizeFormula(input.formula as string, rowIndex + 1)
            if (cell.extra !== undefined) cell.extra = undefined
        } else if (target !== undefined) {
            const given = input.value instanceof RichTextValue ? input.value.text : input.value
            const shown = typeof given === 'string' ? given : cell.value
            const text = shown === null || shown === '' ? target : String(shown)
            return { value: text, style: linkStyle(cell.style), formula: linkFormula(target, text, rowIndex + 1) }
        }
        return cell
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
