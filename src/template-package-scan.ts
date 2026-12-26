import { preferDamage } from './entry-damage'
import { StrictUtf8Decoder } from './strict-utf8'
import { MAX_ROW } from './formula-references'
import { appendText, ownText } from './own-text'
import { DateStyleFlags, MAX_CUSTOM_NUMBER_FORMATS } from './read-styles'
import type { RunFont } from './rich-text'
import { decodeEscapes, isBuiltinDateFormat, isDateFormatCode } from './read-values'
import { MAX_NAME_FORMULA_CHARS, MAX_PLACEHOLDER_STRINGS, MAX_RAW_XF_CHARS, MAX_TEMPLATE_CELLXFS, PLACEHOLDER_PATTERN, RawXf } from './template-plan'
import { TemplateError } from './template-error'
import { parseCellPosition, cellPosition } from './template-refs'
import { PlanSet, mentionsSheet } from './template-plan-set'
import { escapeForms } from './xml'
import { StreamRegistry, ZipArchive } from './zip-reader'
import { MAX_XML_TOKEN_CHARS, XmlAttributes, XmlHandler, XmlScanner } from './xml-scanner'
import { XlsxReadError } from './xlsx-read-error'

export const MAX_CONTENT_TYPE_OVERRIDES = 40000
// A key has 259 characters at most, and the file can hold each one as `_xHHHH_`.
const MAX_SI_TEXT_CHARS = 7 * 260

/** Reads the parts that are not worksheets. */
export async function scanPart(archive: ZipArchive, name: string, registry: StreamRegistry, handler: XmlHandler, required = true): Promise<boolean> {
    const entry = archive.find(name)
    if (entry === undefined) {
        if (required) throw new XlsxReadError('MISSING_PART', `The part ${name} is not in the file`)
        return false
    }
    const scanner = new XmlScanner(handler, entry.name, { strict: true })
    const decoder = new StrictUtf8Decoder(entry.name)
    const chunks = archive.chunks(entry, registry)
    try {
        for (;;) {
            const next = await chunks.next()
            if (next.done === true) break
            scanner.write(decoder.write(next.value))
            decoder.throwIfProblem()
        }
        decoder.end()
        decoder.throwIfProblem()
        scanner.end()
    } catch (error) {
        await preferDamage(chunks, error)
    } finally {
        await chunks.return(undefined)
    }
    return true
}

/** Reads a part that the fill can rewrite, only to check that it is well formed. */
export class WellFormedScan implements XmlHandler {
    wantsText = false
    open(_name: string): void {}
    text(_text: string): void {}
    close(_name: string): void {}
}

/** Reads a part of the main namespace that the fill writes into, to check that the elements that the fill adds can use a prefix of the main namespace. */
export class MainNamespaceScan implements XmlHandler {
    wantsText = false
    private scanner: XmlScanner | undefined
    private checked = false

    attach(scanner: XmlScanner): void {
        this.scanner = scanner
    }

    open(_name: string): void {
        if (this.checked) return
        this.checked = true
        const scanner = this.scanner as XmlScanner
        scanner.mainPrefix(scanner.tagName)
    }

    text(_text: string): void {}
    close(_name: string): void {}
}

export class ContentTypesScan implements XmlHandler {
    wantsText = false
    readonly overrides = new Map<string, string>()

    open(name: string, attributes: XmlAttributes): void {
        if (name !== 'Override') return
        if (this.overrides.size >= MAX_CONTENT_TYPE_OVERRIDES) throw new XlsxReadError('LIMIT', `[Content_Types].xml has more than ${MAX_CONTENT_TYPE_OVERRIDES} overrides`)
        const part = attributes.get('PartName') ?? ''
        const type = attributes.get('ContentType') ?? ''
        this.overrides.set(ownText((part.startsWith('/') ? part.substring(1) : part).toLowerCase()), ownText(type))
    }

    text(_text: string): void {}
    close(_name: string): void {}
}

/** Finds the shared strings that hold only a `{{key}}` text. A very long text cannot be one. */
export class PlaceholderScan implements XmlHandler {
    wantsText = false
    readonly found = new Map<number, string>()
    private index = -1
    private buffer = ''
    private earlierRuns = ''
    private tooLong = false
    private inItem = false
    private phonetic = 0

    open(name: string): void {
        if (name === 'si') {
            this.index++
            this.inItem = true
            this.buffer = ''
            this.earlierRuns = ''
            this.tooLong = false
            this.phonetic = 0
        } else if (name === 'rPh') {
            this.phonetic++
        } else if (name === 't' && this.inItem && this.phonetic === 0) {
            if (this.buffer !== '') {
                this.earlierRuns = appendText(this.earlierRuns, decodeEscapes(this.buffer))
                this.buffer = ''
            }
            this.wantsText = true
        }
    }

    text(text: string): void {
        if (this.tooLong) return
        this.buffer = appendText(this.buffer, text)
        if (this.earlierRuns.length + this.buffer.length > MAX_SI_TEXT_CHARS) {
            this.tooLong = true
            this.buffer = ''
            this.earlierRuns = ''
        }
    }

    close(name: string): void {
        if (name === 't') {
            this.wantsText = false
        } else if (name === 'rPh') {
            this.phonetic--
        } else if (name === 'si') {
            this.inItem = false
            if (this.tooLong) return
            const text = appendText(this.earlierRuns, decodeEscapes(this.buffer))
            if (text.length < 5) return
            const match = PLACEHOLDER_PATTERN.exec(text)
            if (match === null) return
            if (this.found.size >= MAX_PLACEHOLDER_STRINGS) throw new XlsxReadError('LIMIT', `The shared strings have more than ${MAX_PLACEHOLDER_STRINGS} {{key}} texts`)
            this.found.set(this.index, ownText(match[1]))
        }
    }
}

const MAX_TEMPLATE_FONTS = 4096
const MAX_FONT_VALUE_CHARS = 64
const COLOR_ATTRIBUTES: ReadonlySet<string> = new Set(['auto', 'indexed', 'rgb', 'theme', 'tint'])

function fontValue(value: string): string {
    return ownText(value.slice(0, MAX_FONT_VALUE_CHARS))
}

function isOnValue(value: string | undefined): boolean {
    return value !== '0' && value !== 'false' && value !== 'off'
}

/** Reads one child of a `<font>`, for the runs of rich text in an area cell. */
function readFontElement(font: RunFont, name: string, attributes: XmlAttributes): void {
    const value = attributes.get('val')
    switch (name) {
        case 'b': font.bold = isOnValue(value); break
        case 'i': font.italic = isOnValue(value); break
        case 'strike': font.strike = isOnValue(value); break
        case 'u': if (value !== 'none') font.underline = value === undefined ? '' : ` val="${escapeAttribute(fontValue(value))}"`; break
        case 'vertAlign': if (value !== undefined && value !== 'baseline') font.verticalAlign = fontValue(value); break
        case 'sz': if (value !== undefined) font.size = fontValue(value); break
        case 'name': if (value !== undefined) font.name = fontValue(value); break
        case 'family':
        case 'charset':
        case 'scheme':
            if (value !== undefined && font.rest.length < 3) font.rest.push([ownText(name), fontValue(value)])
            break
        case 'color': {
            let color = ''
            for (let index = 0; index < attributes.count; index++) {
                if (COLOR_ATTRIBUTES.has(attributes.names[index])) color += ` ${attributes.names[index]}="${escapeAttribute(fontValue(attributes.values[index]))}"`
            }
            if (color !== '') font.color = ownText(color)
        }
    }
}

export class StylesScan implements XmlHandler {
    wantsText = false
    readonly dates = new DateStyleFlags()
    readonly rawXf = new Map<number, RawXf>()
    readonly fonts: RunFont[] = []
    private inFonts = false
    private font: RunFont | undefined
    maxNumberFormatId = 163
    hasNumberFormats = false
    cellXfCount = 0
    private readonly customFormats = new Map<number, boolean>()
    private inFormats = false
    private inCellXfs = false
    private current: RawXf | undefined
    private rawChars = 0

    constructor(private readonly wanted: ReadonlySet<number>) {}

    open(name: string, attributes: XmlAttributes): void {
        if (name === 'numFmts') {
            this.inFormats = true
            this.hasNumberFormats = true
        } else if (name === 'numFmt' && this.inFormats) {
            if (this.customFormats.size >= MAX_CUSTOM_NUMBER_FORMATS) throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_CUSTOM_NUMBER_FORMATS} number formats`)
            const id = Number(attributes.get('numFmtId'))
            this.customFormats.set(id, isDateFormatCode(attributes.get('formatCode') ?? ''))
            if (id > this.maxNumberFormatId) this.maxNumberFormatId = id
        } else if (name === 'fonts') {
            this.inFonts = true
        } else if (this.inFonts && name === 'font') {
            this.font = this.fonts.length < MAX_TEMPLATE_FONTS ? { bold: false, italic: false, strike: false, size: '11', name: 'Calibri', rest: [] } : undefined
            if (this.font !== undefined) this.fonts.push(this.font)
        } else if (this.inFonts && this.font !== undefined) {
            readFontElement(this.font, name, attributes)
        } else if (name === 'cellXfs') {
            this.inCellXfs = true
        } else if (this.inCellXfs && name === 'xf') {
            const index = this.cellXfCount++
            if (this.cellXfCount > MAX_TEMPLATE_CELLXFS) throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_TEMPLATE_CELLXFS} cell styles`)
            const id = Number(attributes.get('numFmtId') ?? 0)
            const custom = this.customFormats.get(id)
            this.dates.add(custom === undefined ? isBuiltinDateFormat(id) : custom)
            if (this.wanted.has(index)) {
                const attributeList: [string, string][] = []
                for (let position = 0; position < attributes.count; position++) attributeList.push([ownText(attributes.names[position]), ownText(attributes.values[position])])
                this.current = { attributes: attributeList, children: '' }
                this.rawChars += 64
                this.rawXf.set(index, this.current)
            } else {
                this.current = undefined
            }
        } else if (this.inCellXfs && this.current !== undefined && (name === 'alignment' || name === 'protection')) {
            let element = `<${name}`
            for (let position = 0; position < attributes.count; position++) element += ` ${attributes.names[position]}="${escapeAttribute(attributes.values[position])}"`
            element += '/>'
            this.current.children += ownText(element)
            this.rawChars += element.length
        }
        if (this.rawChars > MAX_RAW_XF_CHARS) throw new XlsxReadError('LIMIT', `The cell styles of the area row have more than ${MAX_RAW_XF_CHARS} characters`)
    }

    text(_text: string): void {}

    close(name: string): void {
        if (name === 'numFmts') this.inFormats = false
        else if (name === 'cellXfs') this.inCellXfs = false
        else if (name === 'fonts') this.inFonts = false
        else if (name === 'font') this.font = undefined
    }
}

function escapeAttribute(value: string): string {
    return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')
}

function tableRowCount(value: string | undefined, fallback: number): number {
    if (value === undefined) return fallback
    const number = Number(value)
    return Number.isInteger(number) && number >= 0 && number <= MAX_ROW ? number : -1
}

export class TableScan implements XmlHandler {
    wantsText = false
    name = ''
    displayName = ''
    ref = ''
    headerRowCount = 1
    totalsRowCount = 0
    badRowCounts = false
    tableType = ''
    readonly columns: string[] = []

    open(name: string, attributes: XmlAttributes): void {
        if (name === 'table') {
            this.name = ownText(decodeEscapes(attributes.get('name') ?? ''))
            this.displayName = ownText(decodeEscapes(attributes.get('displayName') ?? attributes.get('name') ?? ''))
            this.ref = ownText(attributes.get('ref') ?? '')
            this.headerRowCount = tableRowCount(attributes.get('headerRowCount'), 1)
            this.totalsRowCount = tableRowCount(attributes.get('totalsRowCount'), 0)
            this.badRowCounts = this.headerRowCount < 0 || this.totalsRowCount < 0
            this.tableType = ownText(attributes.get('tableType') ?? '')
        } else if (name === 'tableColumn') {
            if (this.columns.length >= 16384) throw new XlsxReadError('LIMIT', 'A table has more than 16384 columns')
            this.columns.push(ownText(decodeEscapes(attributes.get('name') ?? '')))
        }
    }

    text(_text: string): void {}
    close(_name: string): void {}
}

/** Reads the text of the elements with the given local names as formulas and checks them against an insert of rows. `owner` is the sheet of the part, or -1. */
export class FormulaTextScan implements XmlHandler {
    wantsText = false
    affected = false
    mentions = false
    private buffer = ''
    private active = false

    constructor(
        private readonly names: ReadonlySet<string>, private readonly plans: PlanSet, private readonly owner: number, private readonly where: string,
        private readonly sheetKeys: readonly string[] = [], private readonly isChart = false
    ) {}

    open(name: string): void {
        if (!this.names.has(name)) return
        this.active = true
        this.buffer = ''
        this.wantsText = true
    }

    text(text: string): void {
        this.buffer = appendText(this.buffer, text)
        if (this.buffer.length > MAX_XML_TOKEN_CHARS) throw new XlsxReadError('LIMIT', 'A formula text is too long')
    }

    close(name: string): void {
        if (!this.active || !this.names.has(name)) return
        this.active = false
        this.wantsText = false
        const text = this.isChart ? escapeForms(this.buffer) : this.buffer
        this.buffer = ''
        if (text.length > MAX_NAME_FORMULA_CHARS) throw new XlsxReadError('LIMIT', `A formula in ${this.where} is longer than ${MAX_NAME_FORMULA_CHARS} characters`)
        if (text.length === 0 || (text.indexOf('!') === -1 && this.owner < 0)) return
        if (!this.mentions && mentionsSheet(text, this.sheetKeys)) this.mentions = true
        if (this.plans.move(text, this.owner, `part ${this.where}`) !== text) this.affected = true
    }
}

/** Finds the largest number of the names `_fill_<n>` in a workbook. Table names share the name space of the defined names, so the caller also gives these to `observe`. */
export class HiddenNameScan implements XmlHandler {
    wantsText = false
    largest = 0

    open(name: string, attributes: XmlAttributes): void {
        if (name !== 'definedName') return
        this.observe(attributes.get('name') ?? '')
    }

    observe(name: string): void {
        const match = /^_fill_(\d{1,15})$/i.exec(name)
        if (match !== null) this.largest = Math.max(this.largest, Number(match[1]))
    }

    text(_text: string): void {}
    close(_name: string): void {}
}

/** Reads one attribute of the elements with one local name. */
export class AttributeScan implements XmlHandler {
    wantsText = false

    constructor(private readonly element: string, private readonly attribute: string, private readonly onValue: (value: string) => void) {}

    open(name: string, attributes: XmlAttributes): void {
        if (name !== this.element) return
        const value = attributes.get(this.attribute)
        if (value !== undefined) this.onValue(value)
    }

    text(_text: string): void {}
    close(_name: string): void {}
}

export function refuseCommentsBelow(part: string, reference: string, areaRow: number, sheetName: string): void {
    if (!parseCellPosition(reference)) return
    if (cellPosition.row >= areaRow) {
        throw new TemplateError('UNSUPPORTED_FEATURE',
            `The sheet "${sheetName}" has a comment in ${reference}, at or below the area row ${areaRow} (${part}). The library cannot move comments. Fix: remove the comment, or move it above the area.`)
    }
}
