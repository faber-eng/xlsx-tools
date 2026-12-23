import { WorkbookLimitError } from './workbook-limits'
import { XlsxReadError } from './xlsx-read-error'

/** Not part of the public API. It is one mutable object, so that a test can run the default path with low values. */
export const DEFAULT_LIMITS = {
    maxTextChars: 1073741824,
    maxCells: 500000000,
    maxHtmlCells: 500000000,
    maxOutputBytes: 4294967296
}

export type LimitName = keyof typeof DEFAULT_LIMITS

const UNITS: Record<LimitName, string> = { maxTextChars: 'characters', maxCells: 'cells', maxHtmlCells: 'cells', maxOutputBytes: 'bytes' }

export interface Budget {
    name: LimitName
    limit: number
    used: number
    isDefault: boolean
}

/** Gives `undefined` for `Infinity`, so that a caller without a limit counts nothing. */
export function budgetOf(value: unknown, name: LimitName): Budget | undefined {
    if (value !== undefined && (typeof value !== 'number' || !(value >= 0))) throw new TypeError(`${name} must be a number of ${UNITS[name]}, 0 or more`)
    const limit = (value ?? DEFAULT_LIMITS[name]) as number
    return limit === Infinity ? undefined : { name, limit, used: 0, isDefault: value === undefined }
}

export function limitMessage(sentence: string, name: LimitName, budget: Budget): string {
    if (!budget.isDefault) return `${sentence} This is the ${name} limit.`
    return `${sentence} This is the default of ${name}. Set a higher value, or Infinity for no limit.`
}

/**
 * Counts the slots of a row at the moment the reader gives it out, so a row that waits in the queue does not count.
 * A row without a cell counts as one slot. Else a small file with many sheets of blank rows has no limit.
 */
export function spendSlots(budget: Budget, slots: number): void {
    budget.used += slots === 0 ? 1 : slots
    if (budget.used > budget.limit) throw new XlsxReadError('LIMIT', limitMessage(`The workbook gave more than ${budget.limit} cell slots.`, 'maxCells', budget))
}

export function cellLimitError(budget: Budget): WorkbookLimitError {
    return new WorkbookLimitError(limitMessage(`The workbook would have more than ${budget.limit} cells.`, budget.name, budget))
}
