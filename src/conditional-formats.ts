import { dateToSerial, DateTimeZone } from './cell-values'
import { ownText } from './own-text'
import { toArgb } from './style-registry'
import { EXCEL_MAX_COLUMNS, MAX_SHEET_ROWS } from './workbook-limits'
import { columnName, escapeExcelText, escapeXml } from './xml'

export type ConditionalOperator =
    'lessThan' | 'lessThanOrEqual' | 'equal' | 'notEqual' | 'greaterThanOrEqual' | 'greaterThan' | 'between' | 'notBetween'

/** A number, a text, a boolean, a `Date` or a formula. The text of a formula can start with `=`. */
export type ConditionalValue = number | string | boolean | Date | { formula: string }

/** The format of the cells that match a rule. Give one setting or more. The colors are hex text such as `#9c0006`. */
export interface ConditionalStyle {
    color?: string
    backgroundColor?: string
    fontWeight?: 'normal' | 'bold'
    italic?: boolean
    underline?: boolean
    strike?: boolean
}

export interface CellValueFormat {
    type: 'cellValue'
    /** `C2:E50`, or `C2:C` for the rows from C2 to the last row of the sheet. A list gives the rule more than one range. */
    range: string | readonly string[]
    operator: ConditionalOperator
    value: ConditionalValue
    /** The second value of `between` and `notBetween`. */
    value2?: ConditionalValue
    style: ConditionalStyle
    /** `true` stops the rules after this one for a cell that matches. */
    stopIfTrue?: boolean
}

export interface ColorScalePoint {
    /** The default is `min` for the first point and `max` for the last point. The middle point needs a type. */
    type?: 'num' | 'percent' | 'percentile' | 'formula' | 'min' | 'max'
    /** A number or a `Date` for `num`, a number for `percent`, a number from 0 to 100 for `percentile`, `{ formula }` for `formula`. */
    value?: number | Date | { formula: string }
    color: string
}

export interface ColorScaleFormat {
    type: 'colorScale'
    range: string | readonly string[]
    min: ColorScalePoint
    mid?: ColorScalePoint
    max: ColorScalePoint
}

export interface DataBarFormat {
    type: 'dataBar'
    range: string | readonly string[]
    color: string
}

/** One rule of `conditionalFormats`. The first rule of a list is the strongest. */
export type ConditionalFormat = CellValueFormat | ColorScaleFormat | DataBarFormat

export const MAX_FORMATS_PER_SHEET = 1000
export const MAX_FORMATS_PER_WORKBOOK = 10000
const MAX_RANGES = 64
const MAX_FORMULA_LENGTH = 8192
const MAX_TEXT_LENGTH = 255
const MAX_SHEET_TEXT_LENGTH = 1048576
// Excel does not open a file with a number outside this range in a cell value rule. A cell and a color scale can have it.
const NUMBER_LIMIT = 1e308
const SMALLEST_NUMBER = 2.2250738585072014e-308

const TYPES = ['cellValue', 'colorScale', 'dataBar']
const OPERATORS = ['lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'between', 'notBetween']
const CELL_VALUE_KEYS = ['type', 'range', 'operator', 'value', 'value2', 'style', 'stopIfTrue']
const COLOR_SCALE_KEYS = ['type', 'range', 'min', 'mid', 'max']
const DATA_BAR_KEYS = ['type', 'range', 'color']
const POINT_KEYS = ['type', 'value', 'color']
const POINT_NAMES = ['min', 'mid', 'max'] as const
const POINT_TYPES = ['num', 'percent', 'percentile', 'formula', 'min', 'max']
const STYLE_KEYS = ['color', 'backgroundColor', 'fontWeight', 'italic', 'underline', 'strike']

const RANGE = /^([A-Za-z]{1,3})([1-9][0-9]{0,6}):([A-Za-z]{1,3})([1-9][0-9]{0,6})?$/
const COLOR = /^#?([0-9a-f]{3}|[0-9a-f]{6}|[0-9a-f]{8})$/i

interface Range {
    firstRow: number
    start: string
    endColumn: string
    /** `undefined` for a range that ends at the last row of the sheet. */
    lastRow: number | undefined
}

interface Point {
    type: string
    value: string | undefined
    color: string
}

export interface PlannedFormat {
    ranges: Range[]
    /** The `<dxf>` element of a `cellValue` rule. */
    dxf: string | undefined
    type: string
    operator: string
    stopIfTrue: boolean
    formulas: string[]
    points: Point[]
}

/** The checked and copied `conditionalFormats` of a sheet. */
export class ConditionalFormatPlan {
    constructor(readonly formats: readonly PlannedFormat[]) {}
}

interface Context {
    name: string
    timeZone: DateTimeZone
    addText(length: number): void
}

function isSettings(value: unknown): value is Record<string, unknown> {
    return typeof value === 'object' && value !== null && !Array.isArray(value) && !(value instanceof Date)
}

function list(names: readonly string[]): string {
    return names.map(name => `"${name}"`).join(', ')
}

function assertKeys(settings: Record<string, unknown>, keys: readonly string[], context: Context, subject: string): void {
    for (const key of Object.keys(settings)) {
        if (!keys.includes(key)) throw new Error(`${context.name}: ${subject} has no setting "${key.slice(0, 64)}". It has ${list(keys)}.`)
    }
}

function colorOf(value: unknown, context: Context, subject: string): string {
    if (typeof value !== 'string' || !COLOR.test(value.trim())) {
        throw new Error(`${context.name}: ${subject} must be a hex color such as "#ff0000"`)
    }
    return toArgb(value) as string
}

function columnOf(letters: string): number {
    let column = 0
    const upper = letters.toUpperCase()
    for (let index = 0; index < upper.length; index++) column = column * 26 + upper.charCodeAt(index) - 64
    return column - 1
}

function rangeOf(value: unknown, context: Context): Range {
    const match = typeof value === 'string' ? RANGE.exec(value) : null
    if (match !== null) {
        const firstColumn = columnOf(match[1])
        const endColumn = columnOf(match[3])
        const firstRow = Number(match[2])
        const lastRow = match[4] === undefined ? undefined : Number(match[4])
        if (
            firstColumn <= endColumn && endColumn < EXCEL_MAX_COLUMNS &&
            firstRow <= (lastRow ?? MAX_SHEET_ROWS) && (lastRow ?? firstRow) <= MAX_SHEET_ROWS
        ) {
            return { firstRow, start: `${columnName(firstColumn)}${firstRow}`, endColumn: columnName(endColumn), lastRow }
        }
    }
    const given = typeof value === 'string' ? ` "${value.slice(0, 64)}"` : ''
    throw new Error(`${context.name}: the range${given} is not valid. Use a range such as "C2:E50", or "C2:C" for all rows from C2.`)
}

function rangesOf(value: unknown, context: Context): Range[] {
    if (!Array.isArray(value)) return [rangeOf(value, context)]
    const length = value.length
    if (length === 0 || length > MAX_RANGES) throw new Error(`${context.name}: range must have 1 to ${MAX_RANGES} ranges`)
    const ranges: Range[] = new Array(length)
    for (let index = 0; index < length; index++) ranges[index] = rangeOf(value[index], context)
    return ranges
}

function formulaOf(value: unknown, context: Context, subject: string): string {
    if (typeof value !== 'string') throw new Error(`${context.name}: ${subject}.formula must be a text`)
    const formula = value.trim().replace(/^=/, '')
    if (formula.length > MAX_FORMULA_LENGTH) {
        throw new Error(`${context.name}: ${subject}.formula has more than ${MAX_FORMULA_LENGTH} characters`)
    }
    if (escapeXml(formula).trim() === '') throw new Error(`${context.name}: ${subject}.formula is empty`)
    context.addText(formula.length)
    return ownText(formula)
}

function numberOf(value: unknown, context: Context, subject: string): string {
    if (value instanceof Date) {
        const serial = dateToSerial(value, context.timeZone)
        if (serial === undefined) throw new Error(`${context.name}: ${subject} must be a date from 1900-03-01 to 9999-12-31`)
        return String(serial)
    }
    if (typeof value !== 'number' || !Number.isFinite(value)) throw new Error(`${context.name}: ${subject} must be a finite number`)
    return String(value)
}

function operandOf(value: unknown, context: Context, subject: string): string {
    if (typeof value === 'number' || value instanceof Date) {
        const text = numberOf(value, context, subject)
        const size = Math.abs(Number(text))
        if (size >= NUMBER_LIMIT || (size > 0 && size < SMALLEST_NUMBER)) {
            throw new Error(`${context.name}: ${subject} is outside the number range of Excel. Use 0, or a size from ${SMALLEST_NUMBER} to less than 1e308.`)
        }
        return text
    }
    if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
    if (typeof value === 'string') {
        if (value.length > MAX_TEXT_LENGTH) throw new Error(`${context.name}: the text of ${subject} has more than ${MAX_TEXT_LENGTH} characters`)
        context.addText(value.length)
        return ownText(`"${value.replace(/"/g, '""')}"`)
    }
    if (isSettings(value) && 'formula' in value) {
        assertKeys(value, ['formula'], context, subject)
        return formulaOf(value.formula, context, subject)
    }
    throw new Error(`${context.name}: ${subject} must be a number, a text, a boolean, a Date or { formula }`)
}

function flagXml(value: unknown, key: string, element: string, off: string, context: Context): string {
    if (value === undefined) return ''
    if (typeof value !== 'boolean') throw new Error(`${context.name}: style.${key} must be true or false`)
    return value ? `<${element}/>` : `<${element} val="${off}"/>`
}

function dxfOf(style: unknown, context: Context): string {
    if (!isSettings(style)) throw new Error(`${context.name}: style must be an object with one of ${list(STYLE_KEYS)}`)
    assertKeys(style, STYLE_KEYS, context, 'style')
    const { color, backgroundColor, fontWeight, italic, strike, underline } = style
    let font = ''
    if (fontWeight !== undefined) {
        if (fontWeight !== 'bold' && fontWeight !== 'normal') throw new Error(`${context.name}: style.fontWeight must be "normal" or "bold"`)
        font += fontWeight === 'bold' ? '<b/>' : '<b val="0"/>'
    }
    font += flagXml(italic, 'italic', 'i', '0', context)
    font += flagXml(strike, 'strike', 'strike', '0', context)
    font += flagXml(underline, 'underline', 'u', 'none', context)
    if (color !== undefined) font += `<color rgb="${colorOf(color, context, 'style.color')}"/>`
    const fill = backgroundColor === undefined
        ? ''
        : `<fill><patternFill><bgColor rgb="${colorOf(backgroundColor, context, 'style.backgroundColor')}"/></patternFill></fill>`
    if (font === '' && fill === '') throw new Error(`${context.name}: style needs one of ${list(STYLE_KEYS)}`)
    return ownText(`<dxf>${font === '' ? '' : `<font>${font}</font>`}${fill}</dxf>`)
}

function pointOf(value: unknown, name: typeof POINT_NAMES[number], context: Context): Point {
    if (!isSettings(value)) throw new Error(`${context.name}: ${name} must be an object with a color`)
    assertKeys(value, POINT_KEYS, context, name)
    const { type: givenType, value: given, color: givenColor } = value
    const type = givenType ?? (name === 'mid' ? undefined : name)
    const allowed = POINT_TYPES.filter(known => known === name || (known !== 'min' && known !== 'max'))
    if (typeof type !== 'string' || !allowed.includes(type)) throw new Error(`${context.name}: ${name}.type must be one of ${list(allowed)}`)
    const color = colorOf(givenColor, context, `${name}.color`)
    const subject = `${name}.value`
    if (type === 'min' || type === 'max') {
        if (given !== undefined) throw new Error(`${context.name}: the type "${type}" has no value. Remove ${subject}.`)
        return { type, value: undefined, color }
    }
    if (type === 'formula') {
        if (!isSettings(given) || !('formula' in given)) throw new Error(`${context.name}: ${subject} must be { formula }`)
        assertKeys(given, ['formula'], context, subject)
        return { type, value: formulaOf(given.formula, context, subject), color }
    }
    if (type === 'percent' && given instanceof Date) throw new Error(`${context.name}: ${subject} must be a finite number`)
    // Excel opens a file with a percentile outside this range, and it then paints no cell.
    if (type === 'percentile' && !(typeof given === 'number' && given >= 0 && given <= 100)) {
        throw new Error(`${context.name}: ${subject} must be a number from 0 to 100`)
    }
    return { type, value: numberOf(given, context, subject), color }
}

function formatOf(value: unknown, context: Context): PlannedFormat {
    if (!isSettings(value)) throw new Error(`${context.name} must be an object`)
    const type = value.type
    if (typeof type !== 'string' || !TYPES.includes(type)) throw new Error(`${context.name}: type must be one of ${list(TYPES)}`)
    const format: PlannedFormat = { ranges: [], dxf: undefined, type, operator: '', stopIfTrue: false, formulas: [], points: [] }
    if (type === 'cellValue') {
        assertKeys(value, CELL_VALUE_KEYS, context, 'a "cellValue" rule')
        const { range, operator, value: first, value2, style, stopIfTrue } = value
        if (typeof operator !== 'string' || !OPERATORS.includes(operator)) {
            throw new Error(`${context.name}: operator must be one of ${list(OPERATORS)}`)
        }
        format.operator = OPERATORS[OPERATORS.indexOf(operator)]
        format.ranges = rangesOf(range, context)
        format.formulas.push(operandOf(first, context, 'value'))
        if (operator === 'between' || operator === 'notBetween') format.formulas.push(operandOf(value2, context, 'value2'))
        else if (value2 !== undefined) throw new Error(`${context.name}: only "between" and "notBetween" have value2`)
        format.dxf = dxfOf(style, context)
        if (stopIfTrue !== undefined && typeof stopIfTrue !== 'boolean') throw new Error(`${context.name}: stopIfTrue must be true or false`)
        format.stopIfTrue = stopIfTrue === true
    } else if (type === 'colorScale') {
        assertKeys(value, COLOR_SCALE_KEYS, context, 'a "colorScale" rule')
        format.ranges = rangesOf(value.range, context)
        for (const name of POINT_NAMES) {
            const point = value[name]
            if (name !== 'mid' || point !== undefined) format.points.push(pointOf(point, name, context))
        }
    } else {
        assertKeys(value, DATA_BAR_KEYS, context, 'a "dataBar" rule')
        format.ranges = rangesOf(value.range, context)
        format.points.push({ type: 'min', value: undefined, color: colorOf(value.color, context, 'color') }, { type: 'max', value: undefined, color: '' })
    }
    return format
}

/**
 * Checks and copies the option `conditionalFormats`, so that a later change by the caller has no effect. A plan passes as it is,
 * so that the sheets of one export share it. `undefined` means that the option is not there: an empty list gives an empty plan.
 */
export function conditionalFormatPlan(value: unknown, timeZone: DateTimeZone | undefined, sheet: string): ConditionalFormatPlan | undefined {
    if (value === undefined) return undefined
    if (value instanceof ConditionalFormatPlan) return value
    if (!Array.isArray(value)) throw new Error('conditionalFormats must be an array')
    const length = value.length
    if (length > MAX_FORMATS_PER_SHEET) throw new Error(`A sheet can have ${MAX_FORMATS_PER_SHEET} conditional formats at most.`)
    let textLength = 0
    const context: Context = {
        name: '',
        timeZone: timeZone ?? 'local',
        addText(added) {
            textLength += added
            if (textLength > MAX_SHEET_TEXT_LENGTH) {
                throw new Error(`${context.name}: ${sheet} has more than ${MAX_SHEET_TEXT_LENGTH} characters in the formulas and texts of its conditional formats`)
            }
        }
    }
    const formats: PlannedFormat[] = new Array(length)
    for (let index = 0; index < length; index++) {
        context.name = `Conditional format ${index + 1}`
        formats[index] = formatOf(value[index], context)
    }
    return new ConditionalFormatPlan(formats)
}

function sequenceOfRanges(ranges: readonly Range[], lastRow: number): string {
    let sequence = ''
    for (let index = 0; index < ranges.length; index++) {
        const range = ranges[index]
        const end = range.lastRow ?? lastRow
        if (range.firstRow > end) continue
        sequence += `${sequence === '' ? '' : ' '}${range.start}:${range.endColumn}${end}`
    }
    return sequence
}

function pointsXml(points: readonly Point[]): string {
    let values = ''
    let colors = ''
    for (let index = 0; index < points.length; index++) {
        const { type, value, color } = points[index]
        values += value === undefined ? `<cfvo type="${type}"/>` : `<cfvo type="${type}" val="${escapeExcelText(value)}"/>`
        if (color !== '') colors += `<color rgb="${color}"/>`
    }
    return values + colors
}

/** The `<conditionalFormatting>` element of one rule, or `''` when all its ranges start below `lastRow`. */
export function conditionalFormatXml(format: PlannedFormat, priority: number, lastRow: number, dxfId: (dxf: string) => number): string {
    const sequence = sequenceOfRanges(format.ranges, lastRow)
    if (sequence === '') return ''
    let rule: string
    if (format.dxf !== undefined) {
        let formulas = ''
        for (let index = 0; index < format.formulas.length; index++) formulas += `<formula>${escapeExcelText(format.formulas[index])}</formula>`
        const stop = format.stopIfTrue ? ' stopIfTrue="1"' : ''
        rule = `<cfRule type="cellIs" dxfId="${dxfId(format.dxf)}" priority="${priority}"${stop} operator="${format.operator}">${formulas}</cfRule>`
    } else {
        rule = `<cfRule type="${format.type}" priority="${priority}"><${format.type}>${pointsXml(format.points)}</${format.type}></cfRule>`
    }
    return `<conditionalFormatting sqref="${sequence}">${rule}</conditionalFormatting>`
}
