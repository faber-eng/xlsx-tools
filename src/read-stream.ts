import { TO_ARRAY_OPTIONS, assertOptions } from './option-names'
import { MAX_SHEET_ROWS } from './workbook-limits'
import { XlsxReadError } from './xlsx-read-error'

export const DEFAULT_TO_ARRAY_MAX_ROWS = 100000

export interface ToArrayOptions {
    /** The most rows that `toArray` collects. The default is 100,000. A positive integer, 1,048,576 at most. */
    maxRows?: number
}

/** The rows of one sheet. Use `for await` to stream them, or `toArray()` to collect them in memory. */
export interface ReadStream<T> extends AsyncGenerator<T, void, undefined> {
    /**
     * Collects the rows in an array. The whole result stays in memory, so use it for small sheets. Past `maxRows` rows,
     * the reader stops, closes the source and throws an `XlsxReadError` with the code `LIMIT`.
     */
    toArray(options?: ToArrayOptions): Promise<T[]>
}

function validateMaxRows(options: ToArrayOptions | undefined): number {
    assertOptions(options, TO_ARRAY_OPTIONS, 'toArray')
    const maxRows = options?.maxRows
    if (maxRows === undefined) return DEFAULT_TO_ARRAY_MAX_ROWS
    if (typeof maxRows !== 'number' || !Number.isInteger(maxRows) || maxRows < 1 || maxRows > MAX_SHEET_ROWS) {
        throw new TypeError(`maxRows must be a whole number from 1 to ${MAX_SHEET_ROWS}`)
    }
    return maxRows
}

export function readStream<T>(generator: AsyncGenerator<T, void, undefined>): ReadStream<T> {
    const toArray = async (options?: ToArrayOptions): Promise<T[]> => {
        let maxRows: number
        try {
            maxRows = validateMaxRows(options)
        } catch (error) {
            await generator.return(undefined)
            throw error
        }
        const result: T[] = []
        try {
            for await (const item of generator) {
                if (result.length >= maxRows) {
                    throw new XlsxReadError('LIMIT', `The sheet has more than ${maxRows} rows. Set the maxRows option of toArray() to a higher value, or use for await to read the rows one at a time.`)
                }
                result.push(item)
            }
        } finally {
            await generator.return(undefined)
        }
        return result
    }
    Object.defineProperty(generator, 'toArray', { value: toArray, enumerable: false, writable: true, configurable: true })
    return generator as ReadStream<T>
}
