import { CellValue } from './cell-values'
import { CellImage, ImageSource } from './image-types'
import { IMAGE_VALUE_OPTIONS, assertOptions } from './option-names'
import { RichTextValue } from './rich-text'

/**
 * A formula cell. The reader gives it with `formulas: true`, and `writeObjects` and `writeRows` write it as a live formula.
 * `formula` has no leading `=`. `result` is the saved value. `array` is the range of an array formula, for example `C2:C4`.
 */
export class FormulaValue {
    constructor(readonly formula: string, readonly result: CellValue = null, readonly array?: string) {}
}

/** A cell value that the reader gives with `formulas: true`. */
export type ReadCellValue = CellValue | FormulaValue

export class LinkValue {
    constructor(readonly url: string, readonly text: CellValue = null) {}
}

/** Makes a formula cell for `writeObjects`. `result` is the optional saved result. */
export function formula(text: string, result?: CellValue): FormulaValue {
    return new FormulaValue(text, result ?? null)
}

/** Makes a link cell for `writeObjects`. */
export function link(url: string, text?: CellValue): LinkValue {
    return new LinkValue(url, text ?? null)
}

export class ImageValue {
    constructor(readonly image: CellImage) {}
}

/** Makes a picture cell for `writeObjects`. The size is in CSS pixels. See `CellImage`. */
export function image(source: ImageSource, options: { width?: number, height?: number, alt?: string } = {}): ImageValue {
    assertOptions(options, IMAGE_VALUE_OPTIONS, 'image')
    return new ImageValue({ source, ...options })
}

/** Gives a function or a symbol back as it is. The table layout refuses it, because it knows the row and the column. */
export function plainValue(value: unknown): CellValue {
    if (value === null || value === undefined) return null
    if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean' || value instanceof Date) return value
    if (typeof value === 'bigint') return value.toString()
    if (typeof value !== 'object') return value as unknown as CellValue
    const prototype = Object.getPrototypeOf(value)
    if (!Array.isArray(value) && prototype !== Object.prototype && prototype !== null) {
        return value instanceof RichTextValue ? value as unknown as CellValue : String(value)
    }
    return JSON.stringify(value) ?? null
}
