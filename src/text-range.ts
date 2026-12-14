import { RandomAccess, READ_BLOCK_BYTES } from './random-access'
import { XlsxReadError } from './xlsx-read-error'
import type { StreamRegistry } from './zip-reader'

export interface TextReadBudget {
    readonly limit: number
    remaining: number
}

export function textBudgetError(limit: number): XlsxReadError {
    return new XlsxReadError('LIMIT', `The reader read more than ${limit} bytes from the file. This is the maxUncompressedBytes limit.`)
}

export function spendTextBudget(budget: TextReadBudget | undefined, bytes: number): void {
    if (budget === undefined) return
    budget.remaining -= bytes
    if (budget.remaining < 0) throw textBudgetError(budget.limit)
}

/**
 * Reads the bytes [start, end) in blocks of 64 KiB. A Buffer source gives views without a copy. A file source reuses one buffer,
 * so the caller must convert a block before it asks for the next one. Each block counts against the budget before the function gives it out.
 */
export async function* rangeChunks(
    access: RandomAccess, start: number, end: number, budget: TextReadBudget | undefined, registry: StreamRegistry
): AsyncGenerator<Buffer, void, undefined> {
    const block = access.view(0, 0) === undefined ? Buffer.allocUnsafe(READ_BLOCK_BYTES) : undefined
    let position = start
    while (position < end) {
        if (registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        const length = Math.min(READ_BLOCK_BYTES, end - position)
        spendTextBudget(budget, length)
        if (block === undefined) {
            yield access.view(position, length) as Buffer
        } else {
            await access.readInto(block, length, position)
            yield block.subarray(0, length)
        }
        position += length
    }
}
