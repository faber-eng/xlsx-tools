import { XlsxReadError } from './xlsx-read-error'
import { isBuiltinDateFormat, isDateFormatCode } from './read-values'
import { XmlAttributes, XmlHandler } from './xml-scanner'

export const MAX_STYLE_ENTRIES = 1000000
export const MAX_CUSTOM_NUMBER_FORMATS = 65536

/** One byte for each `cellXfs` entry: 1 when the style shows a date or a time. */
export class DateStyleFlags {
    flags = new Uint8Array(256)
    count = 0

    isDate(styleIndex: number): boolean {
        return styleIndex < this.count && this.flags[styleIndex] === 1
    }

    add(isDate: boolean): void {
        if (this.count >= MAX_STYLE_ENTRIES) {
            throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_STYLE_ENTRIES} cell styles`)
        }
        if (this.count === this.flags.length) {
            const larger = new Uint8Array(this.flags.length * 2)
            larger.set(this.flags)
            this.flags = larger
        }
        this.flags[this.count++] = isDate ? 1 : 0
    }
}

export class StylesHandler implements XmlHandler {
    wantsText = false
    readonly dateStyles = new DateStyleFlags()
    private readonly customFormats = new Map<number, boolean>()
    private inFormats = false
    private inCellXfs = false

    open(name: string, attributes: XmlAttributes): void {
        if (name === 'numFmts') {
            this.inFormats = true
        } else if (name === 'numFmt') {
            if (!this.inFormats) return
            if (this.customFormats.size >= MAX_CUSTOM_NUMBER_FORMATS) {
                throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_CUSTOM_NUMBER_FORMATS} number formats`)
            }
            const id = Number(attributes.get('numFmtId'))
            this.customFormats.set(id, isDateFormatCode(attributes.get('formatCode') ?? ''))
        } else if (name === 'cellXfs') {
            this.inCellXfs = true
        } else if (name === 'xf' && this.inCellXfs) {
            const id = Number(attributes.get('numFmtId') ?? 0)
            const custom = this.customFormats.get(id)
            this.dateStyles.add(custom === undefined ? isBuiltinDateFormat(id) : custom)
        }
    }

    text(_text: string): void {}

    close(name: string): void {
        if (name === 'numFmts') this.inFormats = false
        else if (name === 'cellXfs') this.inCellXfs = false
    }
}
