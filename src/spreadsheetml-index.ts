import { ownText } from './own-text'
import { isDurationFormatCode, readsAsDate } from './read-values'
import { XlsxReadError } from './xlsx-read-error'
import { XmlAttributes, XmlHandler, XmlScanner } from './xml-scanner'
import { MAX_SHEET_NAME_CHARS } from './xlsx-reader'
import type { SheetState } from './xlsx-reader'

export const MAX_SPREADSHEETML_STYLES = 65536
export const MAX_STYLE_PARENT_DEPTH = 16
export const MAX_STYLE_ID_CHARS = 64
export const MAX_SPREADSHEETML_SHEETS = 4096

const DATE_FORMAT_NAMES: ReadonlySet<string> = new Set([
    'General Date', 'Long Date', 'Medium Date', 'Short Date', 'Long Time', 'Medium Time', 'Short Time'
])
const PLAIN_FORMAT_NAMES: ReadonlySet<string> = new Set([
    'General', 'General Number', 'Fixed', 'Standard', 'Percent', 'Scientific', 'Currency', 'Euro Currency', 'Yes/No', 'True/False', 'On/Off', '@'
])

interface StyleEntry {
    parent: string | undefined
    kind: 'date' | 'duration' | 'plain' | undefined
}

/** The names of the styles that show dates, and of the styles that show an amount of time. */
export interface TimeStyles {
    dates: ReadonlySet<string>
    durations: ReadonlySet<string>
}

/** True for a date format, false for another format. Named formats follow the SpreadsheetML names. */
export function isDateFormatName(format: string): boolean {
    if (DATE_FORMAT_NAMES.has(format)) return true
    if (PLAIN_FORMAT_NAMES.has(format)) return false
    return readsAsDate(format)
}

/**
 * The pre-pass over a SpreadsheetML file. It reads the whole file once and keeps the byte range of each worksheet,
 * the date system and the styles that show dates. It skips the content of each `Table`, so the pass is cheap.
 */
export class SpreadsheetMlIndexHandler implements XmlHandler {
    wantsText = false
    scanner: XmlScanner | undefined
    date1904 = false
    readonly names: string[] = []
    readonly states: SheetState[] = []
    starts: Float64Array = new Float64Array(16)
    ends: Float64Array = new Float64Array(16)

    private readonly styles = new Map<string, StyleEntry>()
    private resolvedStyles: TimeStyles | undefined
    private sawRoot = false
    private inStyles = false
    private inExcelWorkbook = false
    private inDate1904 = false
    private styleId: string | undefined
    private worksheetDepth = 0
    private inWorksheetOptions = false
    private inVisible = false
    private visibleText = ''

    get timeStyles(): TimeStyles {
        if (this.resolvedStyles === undefined) this.resolvedStyles = this.resolveStyles()
        return this.resolvedStyles
    }

    open(name: string, attributes: XmlAttributes): void {
        if (!this.sawRoot) {
            this.sawRoot = true
            if (name !== 'Workbook') {
                throw new XlsxReadError('BAD_XML', `The file is not valid SpreadsheetML: the root element is "${name}", not "Workbook".`)
            }
            return
        }
        if (this.worksheetDepth > 0) {
            this.openInWorksheet(name)
            return
        }
        switch (name) {
            case 'Worksheet': this.openWorksheet(attributes); break
            case 'Styles': this.inStyles = true; break
            case 'ExcelWorkbook': this.inExcelWorkbook = true; break
            case 'Date1904':
                if (this.inExcelWorkbook) {
                    this.date1904 = true
                    this.inDate1904 = true
                    this.wantsText = true
                }
                break
            case 'Style': if (this.inStyles) this.openStyle(attributes); break
            case 'NumberFormat': if (this.styleId !== undefined) this.setFormat(attributes.get('Format')); break
        }
    }

    text(text: string): void {
        if (this.inDate1904) {
            const value = text.trim().toLowerCase()
            if (value === 'false' || value === '0') this.date1904 = false
        } else if (this.inVisible && this.visibleText.length < 32) {
            this.visibleText += text
        }
    }

    close(name: string): void {
        if (this.worksheetDepth > 0) {
            this.closeInWorksheet(name)
            return
        }
        switch (name) {
            case 'Styles': this.inStyles = false; break
            case 'ExcelWorkbook': this.inExcelWorkbook = false; break
            case 'Date1904': this.inDate1904 = false; this.wantsText = false; break
            case 'Style': this.styleId = undefined; break
        }
    }

    private openWorksheet(attributes: XmlAttributes): void {
        const scanner = this.scanner as XmlScanner
        this.worksheetDepth = 1
        const count = this.names.length
        if (count >= MAX_SPREADSHEETML_SHEETS) {
            throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_SPREADSHEETML_SHEETS} sheets`)
        }
        const name = attributes.get('Name') ?? `Sheet${count + 1}`
        if (name.length > MAX_SHEET_NAME_CHARS) {
            throw new XlsxReadError('LIMIT', `A sheet name is longer than ${MAX_SHEET_NAME_CHARS} characters`)
        }
        this.names.push(ownText(name))
        this.states.push('visible')
        if (count >= this.starts.length) {
            this.starts = grown(this.starts)
            this.ends = grown(this.ends)
        }
        this.starts[count] = scanner.tokenStart
        this.ends[count] = scanner.tokenEnd
    }

    private openInWorksheet(name: string): void {
        this.worksheetDepth++
        if (name === 'Table') {
            ;(this.scanner as XmlScanner).skipToClose('Table')
        } else if (name === 'WorksheetOptions') {
            this.inWorksheetOptions = true
        } else if (name === 'Visible' && this.inWorksheetOptions) {
            this.inVisible = true
            this.visibleText = ''
            this.wantsText = true
        }
    }

    private closeInWorksheet(name: string): void {
        if (name === 'WorksheetOptions') {
            this.inWorksheetOptions = false
        } else if (name === 'Visible' && this.inVisible) {
            this.inVisible = false
            this.wantsText = false
            const value = this.visibleText.trim()
            this.states[this.states.length - 1] = value === 'SheetHidden' ? 'hidden' : value === 'SheetVeryHidden' ? 'veryHidden' : 'visible'
        }
        this.worksheetDepth--
        if (this.worksheetDepth === 0) this.ends[this.names.length - 1] = (this.scanner as XmlScanner).tokenEnd
    }

    private openStyle(attributes: XmlAttributes): void {
        const declared = attributes.get('ID')
        if (declared === undefined || declared.length > MAX_STYLE_ID_CHARS) return
        const id = ownText(declared)
        const parent = attributes.get('Parent')
        if (this.styles.size >= MAX_SPREADSHEETML_STYLES && !this.styles.has(id)) {
            throw new XlsxReadError('LIMIT', `The SpreadsheetML file has more than ${MAX_SPREADSHEETML_STYLES} styles.`)
        }
        this.styles.set(id, { parent: parent !== undefined && parent.length <= MAX_STYLE_ID_CHARS ? ownText(parent) : undefined, kind: undefined })
        this.styleId = id
    }

    private setFormat(format: string | undefined): void {
        if (format === undefined) return
        const entry = this.styles.get(this.styleId as string)
        if (entry !== undefined) entry.kind = isDateFormatName(format) ? 'date' : isDurationFormatCode(format) ? 'duration' : 'plain'
    }

    private resolveStyles(): TimeStyles {
        const styles = { dates: new Set<string>(), durations: new Set<string>() }
        for (const [id, entry] of this.styles) {
            let current: StyleEntry | undefined = entry
            for (let step = 0; step <= MAX_STYLE_PARENT_DEPTH && current !== undefined; step++) {
                if (current.kind !== undefined) {
                    if (current.kind === 'date') styles.dates.add(id)
                    else if (current.kind === 'duration') styles.durations.add(id)
                    break
                }
                current = current.parent === undefined ? undefined : this.styles.get(current.parent)
            }
        }
        this.styles.clear()
        return styles
    }
}

function grown(source: Float64Array): Float64Array {
    const result = new Float64Array(source.length * 2)
    result.set(source)
    return result
}
