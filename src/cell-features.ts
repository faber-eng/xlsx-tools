import { CellStyle } from './style-registry'

export const MAX_FORMULA_LENGTH = 8192
export const MAX_LINK_LENGTH = 255
export const MAX_LIST_LENGTH = 255
export const LINK_COLOR = '0563C1'

const ALLOWED_SCHEMES: ReadonlySet<string> = new Set(['http', 'https', 'mailto', 'ftp', 'file'])
const SCHEME_PATTERN = /^([^/?#]*):/

export function normalizeFormula(formula: string, row: number): string | undefined {
    const text = String(formula).trim().replace(/^=/, '')
    if (text === '') return undefined
    assertFormulaLength(text, row)
    return text
}

const ARRAY_RANGE = /^([A-Za-z]{1,3})([1-9][0-9]{0,6})(?::([A-Za-z]{1,3})([1-9][0-9]{0,6}))?$/
const MAX_SHEET_COLUMNS = 16384
const MAX_SHEET_ROWS = 1048576
export const MAX_ARRAY_CELLS = 1048576
const ERROR_RESULTS: ReadonlySet<string> = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!'])

export function isErrorResult(value: unknown): boolean {
    return typeof value === 'string' && ERROR_RESULTS.has(value)
}

function columnNumber(letters: string): number {
    let column = 0
    const upper = letters.toUpperCase()
    for (let index = 0; index < upper.length; index++) column = column * 26 + upper.charCodeAt(index) - 64
    return column
}

/** Checks the range of an array formula and returns it in upper case. `row` and `column` count from 0 and name the cell that holds the formula. */
export function normalizeArrayRange(range: string, row: number, column: number): string {
    const match = typeof range === 'string' ? ARRAY_RANGE.exec(range) : null
    if (!match) throw new Error(`The array range "${range}" in row ${row + 1} is not a cell or a range such as C2:C4`)
    const firstColumn = columnNumber(match[1]) - 1
    const firstRow = parseInt(match[2], 10) - 1
    const lastColumn = match[3] === undefined ? firstColumn : columnNumber(match[3]) - 1
    const lastRow = match[4] === undefined ? firstRow : parseInt(match[4], 10) - 1
    if (firstColumn >= MAX_SHEET_COLUMNS || lastColumn >= MAX_SHEET_COLUMNS || firstRow >= MAX_SHEET_ROWS || lastRow >= MAX_SHEET_ROWS) {
        throw new Error(`The array range "${range}" in row ${row + 1} is outside the sheet. The last cell is XFD${MAX_SHEET_ROWS}.`)
    }
    if (lastColumn < firstColumn || lastRow < firstRow) throw new Error(`The array range "${range}" in row ${row + 1} must go from the top left cell to the bottom right cell`)
    if (row < firstRow || row > lastRow || column < firstColumn || column > lastColumn) {
        throw new Error(`The array range "${range}" does not contain its formula cell in row ${row + 1}`)
    }
    if ((lastColumn - firstColumn + 1) * (lastRow - firstRow + 1) > MAX_ARRAY_CELLS) {
        throw new Error(`The array range "${range}" in row ${row + 1} has more than ${MAX_ARRAY_CELLS} cells`)
    }
    return range.toUpperCase()
}

export function assertFormulaLength(formula: string, row: number): void {
    if (formula.length > MAX_FORMULA_LENGTH) {
        throw new Error(`Formula in row ${row} has more than ${MAX_FORMULA_LENGTH} characters. Excel cannot open it.`)
    }
}

export function safeLink(link: string): string | undefined {
    const target = String(link).trim()
    if (target === '' || target === '#') return undefined
    if (target.startsWith('#')) return target
    const scheme = SCHEME_PATTERN.exec(target)
    if (scheme && !ALLOWED_SCHEMES.has(scheme[1].toLowerCase())) return undefined
    return target
}

function quoted(text: string): string {
    return `"${text.replace(/"/g, '""')}"`
}

export function linkFormula(target: string, text: string, row: number): string {
    if (target.length > MAX_LINK_LENGTH) {
        throw new Error(`The link in row ${row} has more than ${MAX_LINK_LENGTH} characters. Excel cannot use it. Use a shorter link.`)
    }
    const formula = `HYPERLINK(${quoted(target)},${quoted(text)})`
    assertFormulaLength(formula, row)
    return formula
}

export function linkStyle(style: CellStyle | undefined): CellStyle {
    return { ...style, color: style?.color ?? LINK_COLOR, underline: style?.underline ?? true }
}

export function listFormula(items: readonly string[], row: number, column: number): string | undefined {
    let joined = ''
    for (let index = 0; index < items.length; index++) {
        const item = String(items[index])
        if (item === '') continue
        if (item.includes(',')) {
            throw new Error(`A dropdown list item in row ${row}, column ${column} contains a comma. Use items without commas.`)
        }
        joined += (joined === '' ? '' : ',') + item.replace(/"/g, '""')
    }
    if (joined === '') return undefined
    if (joined.length > MAX_LIST_LENGTH) {
        throw new Error(`The dropdown list in row ${row}, column ${column} has more than ${MAX_LIST_LENGTH} characters. Excel cannot open it. Use fewer or shorter items.`)
    }
    return `"${joined}"`
}
