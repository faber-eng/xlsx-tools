import { CellValue } from './cell-values'
import { CellImage, ImageSource } from './image-types'

export class FormulaValue {
    constructor(readonly formula: string, readonly result: CellValue = null) {}
}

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
    return new ImageValue({ source, ...options })
}
