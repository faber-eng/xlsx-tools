import { WorkbookLimitError } from './workbook-limits'
import { escapeExcelText, escapeXml } from './xml'

export type BorderStyle = 'thin' | 'medium' | 'thick' | 'none'
export type VerticalAlign = 'top' | 'center' | 'bottom'
export const VERTICAL_ALIGNS: readonly string[] = ['top', 'center', 'bottom']
const TEXT_ALIGNS: readonly string[] = ['left', 'center', 'right', 'justify', 'fill', 'general', 'centerContinuous', 'distributed']
const BORDER_STYLES: readonly string[] = [
    'none', 'thin', 'medium', 'thick', 'hair', 'dotted', 'dashed', 'double', 'dashDot', 'dashDotDot',
    'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot'
]
const MIN_FONT_SIZE = 1
const MAX_FONT_SIZE = 409

export interface CellStyle {
    /** The fill color, for example `#FFFF00`. With no value, `none` or `transparent`, the cell has no fill and Excel shows its gridlines. */
    backgroundColor?: string
    textAlign?: 'left' | 'center' | 'right'
    fontSize?: number
    fontWeight?: 'normal' | 'bold'
    color?: string
    borderColor?: string
    borderStyle?: BorderStyle
    /** An Excel number format, for example `#,##0.00` or `yyyy-mm-dd`. */
    numberFormat?: string
    /** `false` keeps the text on one line. The default is `true`. */
    wrapText?: boolean
    /** The vertical position of the text in the cell. The default is `center`. */
    verticalAlign?: VerticalAlign
    /** Underlines the text. A cell with a link is underlined by default. */
    underline?: boolean
    /** `false` lets a person change the cell on a sheet with `protection`. The default is `true`. Without protection it has no effect. */
    locked?: boolean
}

export const DEFAULT_FONT_SIZE = 11
export const DEFAULT_FONT_NAME = 'Calibri'
const NO_FILL = '<fill><patternFill patternType="none"/></fill>'

const emptyBorder = '<border><left/><right/><top/><bottom/><diagonal/></border>'
const FIRST_CUSTOM_NUMBER_FORMAT_ID = 164

export function toArgb(color: string | undefined): string | undefined {
    if (!color) return undefined
    const hex = color.trim().replace(/^#/, '')
    if (/^[0-9a-f]{3}$/i.test(hex)) return 'FF' + hex.split('').map(digit => digit + digit).join('').toUpperCase()
    if (/^[0-9a-f]{6}$/i.test(hex)) return 'FF' + hex.toUpperCase()
    if (/^[0-9a-f]{8}$/i.test(hex)) return hex.toUpperCase()
    return 'FF000000'
}

export const EXCEL_MAX_CELL_STYLES = 65490
export const EXCEL_MAX_NUMBER_FORMAT_LENGTH = 255
const MAX_CACHED_STYLE_KEYS = 4 * EXCEL_MAX_CELL_STYLES

class InternedList {
    private readonly items: string[] = []
    private readonly indexByItem = new Map<string, number>()

    constructor(initialItems: string[]) {
        initialItems.forEach(item => this.indexOf(item))
    }

    indexOf(item: string): number {
        const existing = this.indexByItem.get(item)
        if (existing !== undefined) return existing
        this.items.push(item)
        this.indexByItem.set(item, this.items.length - 1)
        return this.items.length - 1
    }

    get size(): number {
        return this.items.length
    }

    at(index: number): string {
        return this.items[index]
    }

    has(item: string): boolean {
        return this.indexByItem.has(item)
    }

    join(): string {
        return this.items.join('')
    }
}

function isGiven<T>(value: T | undefined): value is T {
    return value !== undefined && value !== null && (value as unknown) !== ''
}

function assertStyle(style: CellStyle): void {
    if (style.verticalAlign !== undefined && !VERTICAL_ALIGNS.includes(style.verticalAlign)) {
        throw new Error('Cell style: verticalAlign must be "top", "center" or "bottom"')
    }
    if (isGiven(style.textAlign) && !TEXT_ALIGNS.includes(style.textAlign)) {
        throw new Error(`Cell style: textAlign must be one of ${TEXT_ALIGNS.join(', ')}`)
    }
    if (isGiven(style.borderStyle) && !BORDER_STYLES.includes(style.borderStyle)) {
        throw new Error(`Cell style: borderStyle must be one of ${BORDER_STYLES.join(', ')}`)
    }
    if (isGiven(style.fontSize)) {
        const size = Number(style.fontSize)
        if (!(size >= MIN_FONT_SIZE && size <= MAX_FONT_SIZE)) {
            throw new Error(`Cell style: fontSize must be a number from ${MIN_FONT_SIZE} to ${MAX_FONT_SIZE}`)
        }
    }
}

function fontXml(style: CellStyle | undefined): string {
    const bold = style?.fontWeight === 'bold' ? '<b/>' : ''
    const underline = style?.underline ? '<u/>' : ''
    const size = isGiven(style?.fontSize) ? Number(style.fontSize) : DEFAULT_FONT_SIZE
    const color = toArgb(style?.color)
    const colorXml = color ? `<color rgb="${color}"/>` : ''
    return `<font>${bold}${underline}<sz val="${size}"/>${colorXml}<name val="${DEFAULT_FONT_NAME}"/></font>`
}

function fillXml(style: CellStyle | undefined): string {
    const background = style?.backgroundColor?.trim().toLowerCase()
    if (!background || background === 'none' || background === 'transparent') return NO_FILL
    const color = toArgb(style?.backgroundColor)
    return `<fill><patternFill patternType="solid"><fgColor rgb="${color}"/></patternFill></fill>`
}

function borderXml(style: CellStyle | undefined): string {
    if (style?.borderStyle === 'none') return emptyBorder
    const lineStyle = style?.borderStyle || 'thin'
    const color = toArgb(style?.borderColor)
    const colorXml = color ? `<color rgb="${color}"/>` : ''
    const side = (name: string) => `<${name} style="${lineStyle}">${colorXml}</${name}>`
    return `<border>${side('left')}${side('right')}${side('top')}${side('bottom')}<diagonal/></border>`
}

function styleKey(style: CellStyle | undefined): string {
    if (!style) return ''
    return [
        style.backgroundColor, style.textAlign, style.fontSize, style.fontWeight,
        style.color, style.borderColor, style.borderStyle, style.numberFormat, style.wrapText, style.verticalAlign, style.underline
    ].map(value => value ?? '').join('|')
}

export class StyleRegistry {
    private readonly fonts = new InternedList([`<font><sz val="${DEFAULT_FONT_SIZE}"/><name val="${DEFAULT_FONT_NAME}"/></font>`])
    private readonly fills = new InternedList([
        NO_FILL,
        '<fill><patternFill patternType="gray125"/></fill>'
    ])
    private readonly borders = new InternedList([emptyBorder])
    private readonly cellFormats = new InternedList(['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'])
    private readonly indexByStyleKey = new Map<string, number>()
    private readonly numberFormatIds = new Map<string, number>()
    private readonly unlockedIndexes = new Map<number, number>()
    private differentialFormats: InternedList | undefined

    get size(): number {
        return this.cellFormats.size
    }

    indexOf(style: CellStyle | undefined): number {
        const key = styleKey(style)
        const cached = this.indexByStyleKey.get(key)
        if (cached !== undefined) return cached

        if (style) assertStyle(style)
        const fontId = this.fonts.indexOf(fontXml(style))
        const fillId = this.fills.indexOf(fillXml(style))
        const borderId = this.borders.indexOf(borderXml(style))
        const horizontal = escapeXml(style?.textAlign || 'center')
        const vertical = escapeXml(style?.verticalAlign ?? 'center')
        const wrapText = style?.wrapText === false ? '0' : '1'
        const numberFormatId = this.numberFormatId(style?.numberFormat)
        const applyNumberFormat = numberFormatId === 0 ? '' : ' applyNumberFormat="1"'
        const cellFormat = `<xf numFmtId="${numberFormatId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"`
            + ` applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"${applyNumberFormat}>`
            + `<alignment horizontal="${horizontal}" vertical="${vertical}" wrapText="${wrapText}"/></xf>`
        const index = this.add(cellFormat)
        if (this.indexByStyleKey.size >= MAX_CACHED_STYLE_KEYS) this.indexByStyleKey.clear()
        this.indexByStyleKey.set(key, index)
        return index
    }

    /** The same style with an unlocked cell. `index` is a number that `indexOf` gave. */
    unlockedIndexOf(index: number): number {
        const cached = this.unlockedIndexes.get(index)
        if (cached !== undefined) return cached
        const unlocked = this.add(this.cellFormats.at(index)
            .replace('><alignment', ' applyProtection="1"><alignment')
            .replace('</xf>', '<protection locked="0"/></xf>'))
        this.unlockedIndexes.set(index, unlocked)
        return unlocked
    }

    /** The number of a `<dxf>` element, which a conditional format uses. Equal elements share one number. */
    dxfIndexOf(dxf: string): number {
        this.differentialFormats ??= new InternedList([])
        return this.differentialFormats.indexOf(dxf)
    }

    private differentialFormatsXml(): string {
        const formats = this.differentialFormats
        return formats === undefined ? '' : `<dxfs count="${formats.size}">${formats.join()}</dxfs>`
    }

    private add(cellFormat: string): number {
        if (this.cellFormats.size >= EXCEL_MAX_CELL_STYLES && !this.cellFormats.has(cellFormat)) {
            throw new WorkbookLimitError(`The workbook has more than ${EXCEL_MAX_CELL_STYLES} different cell styles. Excel cannot open it. Use fewer different colors, fonts, borders, alignments or number formats.`)
        }
        return this.cellFormats.indexOf(cellFormat)
    }

    private numberFormatId(numberFormat: string | undefined): number {
        if (!numberFormat || numberFormat.toLowerCase() === 'general') return 0
        if (numberFormat.length > EXCEL_MAX_NUMBER_FORMAT_LENGTH) {
            throw new Error(`The number format "${numberFormat.slice(0, 40)}..." is longer than ${EXCEL_MAX_NUMBER_FORMAT_LENGTH} characters. Excel cannot use it.`)
        }
        const existing = this.numberFormatIds.get(numberFormat)
        if (existing !== undefined) return existing
        const id = FIRST_CUSTOM_NUMBER_FORMAT_ID + this.numberFormatIds.size
        this.numberFormatIds.set(numberFormat, id)
        return id
    }

    private numberFormatsXml(): string {
        if (this.numberFormatIds.size === 0) return ''
        let xml = `<numFmts count="${this.numberFormatIds.size}">`
        for (const [formatCode, id] of this.numberFormatIds) {
            xml += `<numFmt numFmtId="${id}" formatCode="${escapeExcelText(formatCode)}"/>`
        }
        return xml + '</numFmts>'
    }

    toXml(): string {
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + this.numberFormatsXml()
            + `<fonts count="${this.fonts.size}">${this.fonts.join()}</fonts>`
            + `<fills count="${this.fills.size}">${this.fills.join()}</fills>`
            + `<borders count="${this.borders.size}">${this.borders.join()}</borders>`
            + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            + `<cellXfs count="${this.cellFormats.size}">${this.cellFormats.join()}</cellXfs>`
            + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            + this.differentialFormatsXml()
            + '</styleSheet>'
    }
}
