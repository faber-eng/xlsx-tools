import { CellStyle, DEFAULT_FONT_NAME, DEFAULT_FONT_SIZE, toArgb } from './style-registry'
import { escapeExcelText, escapeXml } from './xml'

export const MAX_RUNS_PER_CELL = 1024
export const MAX_RUN_TEXT_LENGTH = 32767
export const MIN_RUN_FONT_SIZE = 1
export const MAX_RUN_FONT_SIZE = 409
/** The numbers of one run in a list of runs: start, format bits, ARGB color and size in hundredths of a point. */
export const RUN_FIELDS = 4

const BOLD = 1
const ITALIC = 2
const UNDERLINE = 4
const STRIKE = 8
const SUPERSCRIPT = 16
const SUBSCRIPT = 32
const NOT_BOLD = 64
const NOT_ITALIC = 128
const NOT_UNDERLINE = 256
const NOT_STRIKE = 512
const COLORED = 1024

const RUN_KEYS = ['text', 'bold', 'italic', 'underline', 'strike', 'color', 'fontSize', 'verticalAlign']
const FLAG_KEYS = ['bold', 'italic', 'underline', 'strike']
const COLOR = /^#?([0-9a-f]{3}|[0-9a-f]{6}|[0-9a-f]{8})$/i

/** One part of a text with its own format. A setting that you do not give comes from the style of the cell. */
export interface RichTextRun {
    text: string
    bold?: boolean
    italic?: boolean
    underline?: boolean
    strike?: boolean
    /** Hex text such as `#c00000`. */
    color?: string
    /** From 1 to 409 points. */
    fontSize?: number
    verticalAlign?: 'superscript' | 'subscript'
}

export type RunProperties = Omit<RichTextRun, 'text'>

export interface RunFormat {
    bits: number
    color: number
    size: number
}

export const PLAIN_FORMAT: RunFormat = { bits: 0, color: 0, size: 0 }

/** A cell text with parts that have their own format. Make it with `richText()`. */
export class RichTextValue {
    /** @internal `runs` is `undefined` when no part has a format. */
    constructor(readonly text: string, readonly runs: Uint32Array | undefined) {}
}

/** The height of a row needs the runs only after a run with a font size exists. */
export const runSizes = { used: false }

function flag(value: boolean | undefined, set: number, cleared: number): number {
    if (value === undefined) return 0
    return value ? set : cleared
}

export function runFormat(properties: RunProperties): RunFormat {
    let bits = flag(properties.bold, BOLD, NOT_BOLD)
        | flag(properties.italic, ITALIC, NOT_ITALIC)
        | flag(properties.underline, UNDERLINE, NOT_UNDERLINE)
        | flag(properties.strike, STRIKE, NOT_STRIKE)
    if (properties.verticalAlign !== undefined) bits |= properties.verticalAlign === 'superscript' ? SUPERSCRIPT : SUBSCRIPT
    let color = 0
    if (properties.color !== undefined) {
        bits |= COLORED
        color = parseInt(toArgb(properties.color) as string, 16)
    }
    const size = properties.fontSize === undefined ? 0 : Math.round(properties.fontSize * 100)
    return { bits, color, size }
}

function isPlain(fields: ArrayLike<number>, index: number): boolean {
    return fields[index + 1] === 0 && fields[index + 3] === 0
}

function hasFormat(fields: ArrayLike<number>, index: number, format: RunFormat): boolean {
    return fields[index + 1] === format.bits && fields[index + 2] === format.color && fields[index + 3] === format.size
}

export function splitsPair(text: string, position: number): boolean {
    const before = text.charCodeAt(position - 1)
    const after = text.charCodeAt(position)
    return before >= 0xd800 && before <= 0xdbff && after >= 0xdc00 && after <= 0xdfff
}

/** Collects the runs of one cell as numbers, so that no run keeps a piece of the input. */
export class RunList {
    private readonly fields: number[] = []
    private full = false

    /** The text from `start` has this format. It gives `false` one time, when the cell has no room for one more run. */
    add(start: number, format: RunFormat): boolean {
        if (this.full) return true
        const fields = this.fields
        if (fields.length === 0 && start > 0) fields.push(0, 0, 0, 0)
        const last = fields.length - RUN_FIELDS
        if (last >= 0 && hasFormat(fields, last, format)) return true
        if (fields.length < MAX_RUNS_PER_CELL * RUN_FIELDS) {
            fields.push(start, format.bits, format.color, format.size)
            return true
        }
        this.full = true
        if (hasFormat(fields, last - RUN_FIELDS, PLAIN_FORMAT)) fields.length = last
        else fields.fill(0, last + 1)
        return false
    }

    /** The text lost its characters from `length`. A full list keeps its last run, because it takes no new one. */
    cut(length: number): void {
        const fields = this.fields
        if (this.full) {
            for (let index = fields.length - RUN_FIELDS; index > 0 && fields[index] > length; index -= RUN_FIELDS) fields[index] = length
            return
        }
        while (fields.length > RUN_FIELDS && fields[fields.length - RUN_FIELDS] >= length) fields.length -= RUN_FIELDS
    }

    /** The runs for the final text, or `undefined` when no part of it has a format. A run border does not cut a surrogate pair. */
    finish(text: string): Uint32Array | undefined {
        const fields = this.fields
        for (let index = RUN_FIELDS; index < fields.length; index += RUN_FIELDS) {
            if (splitsPair(text, fields[index])) fields[index]++
        }
        let length = 0
        let formatted = false
        for (let index = 0; index < fields.length; index += RUN_FIELDS) {
            const start = fields[index]
            const end = index + RUN_FIELDS < fields.length ? fields[index + RUN_FIELDS] : text.length
            if (start >= text.length || start >= end) continue
            const format = { bits: fields[index + 1], color: fields[index + 2], size: fields[index + 3] }
            if (length > 0 && hasFormat(fields, length - RUN_FIELDS, format)) continue
            fields[length] = start
            fields[length + 1] = format.bits
            fields[length + 2] = format.color
            fields[length + 3] = format.size
            length += RUN_FIELDS
            if (format.bits !== 0 || format.size !== 0) formatted = true
            if (format.size !== 0) runSizes.used = true
        }
        if (!formatted) return undefined
        fields.length = length
        return Uint32Array.from(fields)
    }
}

function assertRun(run: unknown, number: number): asserts run is RichTextRun {
    const name = `Run ${number} of richText`
    if (typeof run !== 'object' || run === null || Array.isArray(run)) throw new Error(`${name} must be an object with a text`)
    for (const key of Object.keys(run)) {
        if (!RUN_KEYS.includes(key)) throw new Error(`${name} has no setting "${key.slice(0, 64)}". It has ${RUN_KEYS.join(', ')}.`)
    }
    const settings = run as Record<string, unknown>
    const { text, color, fontSize, verticalAlign } = settings
    if (typeof text !== 'string') throw new Error(`${name} has no text. text must be a string.`)
    for (const key of FLAG_KEYS) {
        if (settings[key] !== undefined && typeof settings[key] !== 'boolean') throw new Error(`${name}: ${key} must be true or false`)
    }
    if (color !== undefined && (typeof color !== 'string' || !COLOR.test(color.trim()))) {
        throw new Error(`${name}: color must be a hex color such as "#ff0000"`)
    }
    if (fontSize !== undefined && (typeof fontSize !== 'number' || !(fontSize >= MIN_RUN_FONT_SIZE && fontSize <= MAX_RUN_FONT_SIZE))) {
        throw new Error(`${name}: fontSize must be a number from ${MIN_RUN_FONT_SIZE} to ${MAX_RUN_FONT_SIZE}`)
    }
    if (verticalAlign !== undefined && verticalAlign !== 'superscript' && verticalAlign !== 'subscript') {
        throw new Error(`${name}: verticalAlign must be "superscript" or "subscript"`)
    }
}

/**
 * Makes a cell text with parts that have their own format, for `writeRows`, `writeObjects`, `writeHeader` and template areas.
 * The call copies the runs, so a later change of them has no effect. The writer cuts the whole text at 32,767 UTF-16 units.
 * @throws Error For a value that is not a list, more than 1,024 runs or a wrong run.
 */
export function richText(runs: readonly RichTextRun[]): RichTextValue {
    if (!Array.isArray(runs)) throw new Error('richText takes a list of runs')
    if (runs.length > MAX_RUNS_PER_CELL) throw new Error(`richText takes ${MAX_RUNS_PER_CELL} runs at most. The list has ${runs.length} runs.`)
    const list = new RunList()
    let text = ''
    for (let index = 0; index < runs.length; index++) {
        const run: unknown = runs[index]
        assertRun(run, index + 1)
        const piece = run.text
        if (piece === '' || text.length > MAX_RUN_TEXT_LENGTH) continue
        list.add(text.length, runFormat(run))
        text += piece.slice(0, MAX_RUN_TEXT_LENGTH + 1 - text.length)
    }
    if (text.length > MAX_RUN_TEXT_LENGTH) text = text.slice(0, splitsPair(text, MAX_RUN_TEXT_LENGTH) ? MAX_RUN_TEXT_LENGTH - 1 : MAX_RUN_TEXT_LENGTH)
    return new RichTextValue(text, list.finish(text))
}

export function assertRichTextOption(value: unknown): void {
    if (value !== undefined && typeof value !== 'boolean') throw new Error('richText must be true or false')
}

/** The font of a cell, which each run with a format carries. Excel gives such a run nothing from the cell. */
export interface RunFont {
    bold: boolean
    italic: boolean
    strike: boolean
    /** The attributes of `<u>`, or `undefined` for no underline. */
    underline?: string
    verticalAlign?: string
    size: string
    /** The attributes of `<color>`. */
    color?: string
    name: string
    /** The `family`, `charset` and `scheme` elements, as name and value. */
    rest: [string, string][]
}

export function cellRunFont(style: CellStyle | undefined): RunFont {
    const color = toArgb(style?.color)
    return {
        bold: style?.fontWeight === 'bold',
        italic: false,
        strike: false,
        underline: style?.underline ? '' : undefined,
        size: String(style?.fontSize ?? DEFAULT_FONT_SIZE),
        color: color === undefined ? undefined : ` rgb="${color}"`,
        name: DEFAULT_FONT_NAME,
        rest: []
    }
}

function isOn(bits: number, set: number, cleared: number, inherited: boolean): boolean {
    return (bits & set) !== 0 || (inherited && (bits & cleared) === 0)
}

/** Excel needs this order of the elements. It is not the order of the schema. */
function runPropertiesXml(font: RunFont, bits: number, color: number, size: number, prefix: string): string {
    let xml = `<${prefix}rPr>`
    if (isOn(bits, BOLD, NOT_BOLD, font.bold)) xml += `<${prefix}b/>`
    if (isOn(bits, ITALIC, NOT_ITALIC, font.italic)) xml += `<${prefix}i/>`
    if (isOn(bits, STRIKE, NOT_STRIKE, font.strike)) xml += `<${prefix}strike/>`
    if (isOn(bits, UNDERLINE, NOT_UNDERLINE, font.underline !== undefined)) xml += `<${prefix}u${font.underline ?? ''}/>`
    const verticalAlign = (bits & SUPERSCRIPT) !== 0 ? 'superscript' : (bits & SUBSCRIPT) !== 0 ? 'subscript' : font.verticalAlign
    if (verticalAlign !== undefined) xml += `<${prefix}vertAlign val="${escapeXml(verticalAlign)}"/>`
    xml += `<${prefix}sz val="${size === 0 ? escapeXml(font.size) : size / 100}"/>`
    const fontColor = (bits & COLORED) !== 0 ? ` rgb="${color.toString(16).padStart(8, '0').toUpperCase()}"` : font.color
    if (fontColor !== undefined) xml += `<${prefix}color${fontColor}/>`
    xml += `<${prefix}rFont val="${escapeXml(font.name)}"/>`
    for (let index = 0; index < font.rest.length; index++) xml += `<${prefix}${font.rest[index][0]} val="${escapeXml(font.rest[index][1])}"/>`
    return `${xml}</${prefix}rPr>`
}

/** The content of a text with runs. With `plainRuns`, each run without a format has no `rPr`, not only the first one. */
export function runsXml(text: string, runs: Uint32Array, font: RunFont, prefix: string, plainRuns: boolean): string {
    const textStart = `<${prefix}t xml:space="preserve">`
    const textEnd = `</${prefix}t>`
    let content = ''
    for (let index = 0; index < runs.length; index += RUN_FIELDS) {
        const end = index + RUN_FIELDS < runs.length ? runs[index + RUN_FIELDS] : text.length
        const escaped = escapeExcelText(text.slice(runs[index], end))
        if (escaped === '') continue
        // Excel gives the cell font only to a first run without `rPr`. A later one gets the default font of the workbook.
        const properties = (plainRuns || content === '') && isPlain(runs, index) ? '' : runPropertiesXml(font, runs[index + 1], runs[index + 2], runs[index + 3], prefix)
        content += `<${prefix}r>${properties}${textStart}${escaped}${textEnd}</${prefix}r>`
    }
    return content === '' ? textStart + textEnd : content
}

/** The `<c>` element of a cell with runs. `prefix` is the namespace prefix of the sheet with its colon, or an empty text. */
export function richCellXml(reference: string, styleIndex: number, text: string, runs: Uint32Array, font: RunFont, prefix = ''): string {
    return `<${prefix}c r="${reference}" s="${styleIndex}" t="inlineStr"><${prefix}is>${runsXml(text, runs, font, prefix, false)}</${prefix}is></${prefix}c>`
}

export function largestRunSize(runs: Uint32Array): number {
    let largest = 0
    for (let index = 3; index < runs.length; index += RUN_FIELDS) largest = Math.max(largest, runs[index])
    return largest / 100
}
