import type { CellType, CellValue } from './cell-values'
import { ImageValue, LinkValue, plainValue } from './object-values'
import { RichTextValue } from './rich-text'
import type { CellInput, RowInput } from './table-layout'

const CELL_FORM = 'Use the form { value: ... }.'
const CELL_FIELDS: Readonly<Record<keyof Required<CellInput> | 'resolvedImage', true>> = {
    value: true, type: true, colspan: true, rowspan: true, style: true, formula: true, link: true, list: true, listFormula: true, listLastRow: true,
    image: true, resolvedImage: true
}

function describe(value: unknown): string {
    if (value === null) return 'null'
    if (value === undefined) return 'undefined'
    if (Array.isArray(value)) return 'an array'
    if (value instanceof Date) return 'a Date'
    return typeof value === 'object' ? 'an object of a different kind' : `a ${typeof value}`
}

/** Refuses a row without a `cells` array. */
export function assertRow(row: RowInput, rowNumber: number): void {
    if (Array.isArray((row as RowInput | null | undefined)?.cells)) return
    throw new TypeError(`Row ${rowNumber} has no cells array. Use the form { cells: [{ value: ... }] }.`)
}

/** Refuses a cell that gives no value because its form is wrong. A cell with only known fields is an empty cell. */
export function assertCellWithoutValue(input: unknown, rowIndex: number, column: number): void {
    const where = `The cell in row ${rowIndex + 1}, column ${column + 1}`
    if (typeof input !== 'object' || input === null || Array.isArray(input)) throw new TypeError(`${where} is ${describe(input)}. ${CELL_FORM}`)
    if ('value' in input) return
    const names = Object.keys(input)
    for (const name of names) {
        if (!Object.prototype.hasOwnProperty.call(CELL_FIELDS, name)) throw new TypeError(`${where} has no value, and "${name}" is not a field of a cell. ${CELL_FORM}`)
    }
    const prototype = Object.getPrototypeOf(input)
    if (names.length === 0 && prototype !== Object.prototype && prototype !== null) throw new TypeError(`${where} is ${describe(input)}. ${CELL_FORM}`)
}

/** Gives the value to store for a value that is not a string and not a number. */
export function otherCellValue(value: unknown, rowIndex: number, column: number): CellValue | RichTextValue {
    if (value === null || value === undefined) return null
    if (typeof value === 'boolean' || value instanceof Date || value instanceof RichTextValue) return value
    const where = `The value of the cell in row ${rowIndex + 1}, column ${column + 1}`
    if (typeof value === 'function' || typeof value === 'symbol') throw new TypeError(`${where} is a ${typeof value}. Use a text, a number, a boolean, a Date or null.`)
    if (value instanceof LinkValue) throw new TypeError(`${where} is a link() value. Use the field link of the cell: { value: text, link: url }.`)
    if (value instanceof ImageValue) throw new TypeError(`${where} is an image() value. Use the field image of the cell: { value: null, image: { source } }.`)
    return plainValue(value)
}

/** The text of a header cell stays text. A number or a boolean stays what it is. */
export function headerValueType(value: unknown): CellType | undefined {
    return typeof value === 'number' || typeof value === 'boolean' ? undefined : 'text'
}
