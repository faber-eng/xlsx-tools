import { CompiledFormula, MAX_FORMULA_CHARS, MAX_ROW, compileFormula, compiledFormulaBytes, shiftFormula } from './formula-references'
import { parseRangeText } from './template-refs'
import { MAX_SHARED_FORMULAS, MAX_SHARED_FORMULA_BYTES } from './sheet-rows'
import { ownText } from './own-text'
import { XlsxReadError } from './xlsx-read-error'

interface Master {
    row: number
    column: number
    compiled: CompiledFormula
    lastRow: number
    bytes: number
}

/** The expanded characters that one pass over the sheets has used. */
export interface ExpandedBudget {
    used: number
}

/**
 * The masters of the shared formulas of one sheet, so that a cell that only has `si` can get its own formula text.
 * It follows the limits of the reader: 65,536 masters and 32 MiB at one time. A master leaves the table after the last row of its `ref`.
 */
export class SharedFormulaTable {
    private readonly masters = new Map<number, Master>()
    private readonly evictions = new Map<number, number[]>()
    private bytes = 0
    private evictedUpTo = 0
    private readonly expanded: ExpandedBudget

    constructor(private readonly maxExpandedChars = Infinity, private readonly sheetName = '', budget?: ExpandedBudget) {
        this.expanded = budget ?? { used: 0 }
    }

    register(index: number, row: number, column: number, text: string, ref: string | undefined): void {
        const compiled = compileFormula(ownText(text))
        const bytes = compiledFormulaBytes(compiled)
        const previous = this.masters.get(index)
        if (previous !== undefined) {
            this.bytes -= previous.bytes
            this.masters.delete(index)
        }
        if (this.masters.size >= MAX_SHARED_FORMULAS) {
            throw new XlsxReadError('LIMIT', `The sheet has more than ${MAX_SHARED_FORMULAS.toLocaleString('en-US')} shared formulas at one time`)
        }
        if (this.bytes + bytes > MAX_SHARED_FORMULA_BYTES) {
            throw new XlsxReadError('LIMIT', `The sheet has more than ${MAX_SHARED_FORMULA_BYTES.toLocaleString('en-US')} bytes of shared formulas`)
        }
        const bounds = ref === undefined ? undefined : parseRangeText(ref)
        const lastRow = bounds === undefined ? MAX_ROW : Math.max(bounds.lastRow, row)
        this.masters.set(index, { row, column, compiled, lastRow, bytes })
        this.bytes += bytes
        const list = this.evictions.get(lastRow)
        if (list === undefined) this.evictions.set(lastRow, [index])
        else list.push(index)
    }

    /** The formula text of the cell at `row` and `column`, or `undefined` when no master has this index. */
    expand(index: number, row: number, column: number): string | undefined {
        const master = this.masters.get(index)
        if (master === undefined) return undefined
        const text = shiftFormula(master.compiled, row - master.row, column - master.column)
        this.expanded.used += text.length
        if (this.expanded.used > this.maxExpandedChars) {
            throw new XlsxReadError('LIMIT',
                `The shared formulas of the sheets expand to more than ${this.maxExpandedChars.toLocaleString('en-US')} characters. The count passed the limit in the sheet "${this.sheetName}". This is the maxUncompressedBytes limit for the text that the library adds when it gives each cell its own formula.`)
        }
        if (text.length > MAX_FORMULA_CHARS) {
            throw new XlsxReadError('LIMIT', `A shared formula is longer than ${MAX_FORMULA_CHARS} characters at row ${row}`)
        }
        return text
    }

    /** Tells the table that the sheet is now at `row`. Masters whose range ended before it leave. */
    advance(row: number): void {
        for (let last = this.evictedUpTo + 1; last < row; last++) {
            const list = this.evictions.get(last)
            if (list === undefined) continue
            this.evictions.delete(last)
            for (let position = 0; position < list.length; position++) {
                const entry = this.masters.get(list[position])
                if (entry !== undefined && entry.lastRow === last) {
                    this.bytes -= entry.bytes
                    this.masters.delete(list[position])
                }
            }
        }
        if (row - 1 > this.evictedUpTo) this.evictedUpTo = row - 1
    }
}
