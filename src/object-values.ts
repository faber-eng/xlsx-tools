import { CellValue } from './cell-values'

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
