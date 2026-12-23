import { CellValue } from './cell-values'
import { Budget, spendSlots } from './limits'
import type { ReadCellValue } from './object-values'
import type { ReadRow } from './xlsx-reader'

export const MAX_QUEUED_CELLS = 1048576
export const MAX_QUEUED_TEXT_CHARS = 4194304

/**
 * The rows that a handler made from one block, waiting for the caller. The handler sets `pauseRequested` when the rows hold
 * `MAX_QUEUED_CELLS` slots or `MAX_QUEUED_TEXT_CHARS` characters of text, so the queue does not grow with the column numbers of the
 * cells or with shared formulas that expand to long text. A row is never split, so one row can pass the text cap by up to
 * `MAX_ROW_TEXT_CHARS`. A gap of missing rows is a count.
 */
export class RowQueue<V extends ReadCellValue = CellValue> {
    readonly numbers: number[] = []
    readonly values: V[][] = []
    readonly gaps: number[] = []
    cells = 0
    textChars = 0
    pauseRequested = false

    push(number: number, values: V[], gap: number, textChars = 0): void {
        this.numbers.push(number)
        this.values.push(values)
        this.gaps.push(gap)
        this.cells += values.length
        this.textChars += textChars
        if (this.cells >= MAX_QUEUED_CELLS || this.textChars >= MAX_QUEUED_TEXT_CHARS) this.pauseRequested = true
    }

    drain(): void {
        this.numbers.length = 0
        this.values.length = 0
        this.gaps.length = 0
        this.cells = 0
        this.textChars = 0
        this.pauseRequested = false
    }
}

export async function* yieldQueued<V extends ReadCellValue = CellValue>(queue: RowQueue<V>, cellBudget: Budget | undefined): AsyncGenerator<ReadRow<V>, void, undefined> {
    const count = queue.numbers.length
    if (count === 0) return
    let previous = queue.numbers[0] - queue.gaps[0] - 1
    for (let position = 0; position < count; position++) {
        const number = queue.numbers[position]
        if (queue.gaps[position] > 0) {
            for (let missing = previous + 1; missing < number; missing++) {
                if (cellBudget !== undefined) spendSlots(cellBudget, 0)
                yield { number: missing, values: [] }
            }
        }
        const values = queue.values[position]
        if (cellBudget !== undefined) spendSlots(cellBudget, values.length)
        yield { number, values }
        previous = number
    }
}
