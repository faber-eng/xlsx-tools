import { ExpandedBudget } from './shared-formula-table'
import { MAX_FORMULA_CHARS, MAX_ROW, checkFormulaLength } from './formula-references'
import { SharedFormulaTable } from './shared-formula-table'
import { MAX_PLACEHOLDER_STRINGS, MAX_TEMPLATE_ROW_CHARS, MarkerCell, PLACEHOLDER_PATTERN, SharedMasterCell } from './template-plan'
import { appendText, ownText } from './own-text'
import { TemplateError } from './template-error'
import { cellPosition, parseCellPosition, parseRangeText } from './template-refs'
import { MAX_XML_TOKEN_CHARS, XmlAttributes, XmlHandler, XmlScanner } from './xml-scanner'
import { XlsxReadError } from './xlsx-read-error'
import { decodeEscapes } from './read-values'
import { columnName, escapeForms } from './xml'

export interface RawTemplateCell {
    column: number
    style: number
    type: string
    value: string
    inlineText: string
    formula: string | undefined
    formulaType: string | undefined
    formulaRef: string | undefined
    marker: string | undefined
}

export interface SheetScanOptions {
    partName: string
    sheetName: string
    sheetIndex: number
    /** The shared string index of each `{{key}}` text, with its key. */
    placeholders: ReadonlyMap<number, string> | undefined
    markerBudget: { used: number }
    /** Applies the rows of all areas to a formula that has a sheet name. It returns true when the formula changes. It refuses a 3-D reference. */
    check: ((text: string, where: string, rule: boolean) => boolean) | undefined
    /** The most characters that the unsharing of shared formulas may add to this sheet. */
    maxExpandedChars: number
    /** Counts the expanded characters of all sheets of one pass. Without it, each sheet has its own count. */
    expandedBudget?: ExpandedBudget
    /** The area rows of this sheet in ascending order. Set only for the scan of a sheet that has areas and needs the template rows. */
    areaRows: number[] | undefined
}

/** What the scan reads for one area row. */
export interface AreaRowScan {
    seen: boolean
    /** The last row element before the area row, or 0. */
    previousRow: number
    /** The number of row elements below the area row. */
    rowsBelow: number
    cells: RawTemplateCell[]
    sharedMasters: SharedMasterCell[]
    chars: number
    merges: { first: number, last: number }[]
}

export interface SheetScanResult {
    markers: MarkerCell[]
    crossSheetFormula: boolean
    hasFormula: boolean
    affected: boolean
    lastRow: number
    mergeCount: number
    farMerges: number[]
    farValidations: number[]
    hyperlinkCount: number
    hyperlinkRanges: number[] | undefined
    areas: AreaRowScan[]
}

const MAX_TRACKED_HYPERLINKS = 100000
const KEY_CELL_TYPES = new Set(['s', 'inlineStr', 'str'])

export function describeCell(sheetName: string, row: number, column: number): string {
    return `cell ${columnName(column - 1)}${row} on the sheet "${sheetName}"`
}

function refuseFeature(sheetName: string, what: string, fix: string): never {
    throw new TemplateError('UNSUPPORTED_FEATURE', `The sheet "${sheetName}" has ${what}. The library cannot move it when it adds rows. ${fix}`)
}

/**
 * Reads one worksheet part for `openTemplate`. It finds the cells that hold only a `{{key}}` text, checks the formulas against an insert of
 * rows, and (for the target sheet) reads the template row, the merges and the features that the library refuses.
 */
export class WorksheetScan implements XmlHandler {
    wantsText = false
    readonly result: SheetScanResult = {
        markers: [],
        crossSheetFormula: false,
        hasFormula: false,
        affected: false,
        lastRow: 0,
        mergeCount: 0,
        farMerges: [],
        farValidations: [],
        hyperlinkCount: 0,
        hyperlinkRanges: [],
        areas: []
    }
    private readonly shared: SharedFormulaTable
    private readonly detail: boolean
    private readonly areaRows: number[]
    private nextArea = 0
    private current = -1
    private rowsSeen = 0
    private lastSeen = 0
    private inSheetData = false
    private sheetDataClosed = false
    private inInline = false
    private inRow = false
    private phonetic = 0
    private inCell = false
    private row = 0
    private column = 0
    private textTarget = ''
    private buffer = ''
    private cellStyle = 0
    private cellType = ''
    private value = ''
    private inlineText = ''
    private shownText = ''
    private formula: string | undefined
    private formulaType: string | undefined
    private formulaRef: string | undefined
    private formulaIndex = -1
    private hasFormula = false
    private valueSeen = false
    private inSparkline = false
    private ruleRange = ''
    private scanner: XmlScanner | undefined
    private cellTag = ''

    attach(scanner: XmlScanner): void {
        this.scanner = scanner
    }

    /** The fill writes elements next to this element. It needs a prefix that is bound to the main namespace here, so the open checks it. */
    private checkPrefix(): void {
        const scanner = this.scanner as XmlScanner
        scanner.mainPrefix(scanner.tagName)
    }

    constructor(private readonly options: SheetScanOptions) {
        this.shared = new SharedFormulaTable(options.maxExpandedChars, options.sheetName, options.expandedBudget)
        this.areaRows = options.areaRows ?? []
        this.detail = options.areaRows !== undefined
        for (let index = 0; index < this.areaRows.length; index++) {
            this.result.areas.push({ seen: false, previousRow: 0, rowsBelow: 0, cells: [], sharedMasters: [], chars: 0, merges: [] })
        }
    }

    open(name: string, attributes: XmlAttributes): void {
        if (!this.inSheetData) {
            this.openOutsideData(name, attributes)
            return
        }
        switch (name) {
            case 'row': this.inRow = true; this.openRow(attributes); break
            case 'c': this.openCell(attributes); break
            case 'v':
                if (this.inCell) {
                    this.valueSeen = true
                    this.startText('v')
                }
                break
            case 'is': this.inInline = true; break
            case 'rPh': this.phonetic++; break
            case 't':
                if (this.inInline && this.phonetic === 0) this.startText('is')
                break
            case 'f':
                if (this.inCell) this.openFormula(attributes)
                break
        }
    }

    text(text: string): void {
        this.buffer = appendText(this.buffer, text)
        if (this.buffer.length > MAX_XML_TOKEN_CHARS) throw new XlsxReadError('LIMIT', `An element of ${this.options.partName} has more than ${MAX_XML_TOKEN_CHARS} characters of text`)
    }

    close(name: string): void {
        if (this.inSheetData) {
            switch (name) {
                case 'sheetData': this.inSheetData = false; this.sheetDataClosed = true; this.finishRows(); break
                case 'row': this.inRow = false; break
                case 'c': this.closeCell(); break
                case 'v': this.endText('v'); break
                case 't': this.endText('is'); break
                case 'f': this.endText('f'); break
                case 'is': this.inInline = false; break
                case 'rPh': this.phonetic--; break
            }
            return
        }
        switch (name) {
            case 'f': case 'formula': case 'formula1': case 'formula2': this.endTail(); break
            case 'sqref': this.endSparkline(); break
            case 'sparkline': this.inSparkline = false; break
        }
    }

    /** The reader needs the end of `sheetData` and refuses a sheet that has none. */
    assertComplete(): void {
        if (!this.sheetDataClosed) throw new XlsxReadError('BAD_XML', `${this.options.partName} ends before the end of the sheet data`)
    }

    private startText(target: string): void {
        this.textTarget = target
        this.buffer = ''
        this.wantsText = true
    }

    private takeText(target: string): string | undefined {
        if (this.textTarget !== target) return undefined
        this.textTarget = ''
        this.wantsText = false
        const text = this.buffer
        this.buffer = ''
        return text
    }

    private openOutsideData(name: string, attributes: XmlAttributes): void {
        const options = this.options
        switch (name) {
            case 'worksheet': this.checkPrefix(); break
            case 'sheetData': this.inSheetData = true; this.checkPrefix(); break
            case 'mergeCells': this.checkPrefix(); break
            case 'row':
                if (this.sheetDataClosed && (this.scanner as XmlScanner).inMainNamespace) throw new XlsxReadError('BAD_XML', `${options.partName} has a row after the end of the sheet data`)
                break
            case 'mergeCell': this.readMerge(attributes.get('ref')); break
            case 'dataValidation':
                this.ruleRange = ` (range ${attributes.get('sqref') ?? ''})`
                if (this.detail) this.readValidation(attributes.get('sqref'))
                break
            case 'sparkline': this.inSparkline = true; break
            case 'conditionalFormatting': this.ruleRange = ` (range ${attributes.get('sqref') ?? ''})`; break
            case 'hyperlink':
                this.readHyperlink(attributes.get('location'))
                if (this.detail) this.readHyperlinkRange(attributes.get('ref'))
                break
            case 'sqref':
                if (this.inSparkline && this.detail) this.startText('sparkline')
                break
            case 'f': case 'formula': case 'formula1': case 'formula2':
                this.startText('tail')
                break
            case 'oleObjects': case 'controls':
                if (this.detail) refuseFeature(options.sheetName, `an object (${name}) such as an OLE object or a form control`, 'Remove it, or put it on another sheet.')
                break
            case 'scenarios': case 'dataConsolidate':
                if (this.detail) refuseFeature(options.sheetName, `a ${name} element`, 'Remove it, or put the area on another sheet.')
                break
        }
    }

    private readHyperlinkRange(ref: string | undefined): void {
        this.result.hyperlinkCount++
        const ranges = this.result.hyperlinkRanges
        if (ranges === undefined) return
        const bounds = ref === undefined ? undefined : parseRangeText(ref)
        if (bounds === undefined) return
        if (ranges.length >= MAX_TRACKED_HYPERLINKS * 2) {
            this.result.hyperlinkRanges = undefined
            return
        }
        ranges.push(bounds.firstRow, bounds.lastRow)
    }

    private readHyperlink(location: string | undefined): void {
        if (location === undefined || location.indexOf('!') === -1 || location.length > MAX_FORMULA_CHARS) return
        this.result.crossSheetFormula = true
        this.checkFormula(location, `hyperlink on the sheet "${this.options.sheetName}"`, false)
    }

    private readMerge(ref: string | undefined): void {
        this.result.mergeCount++
        if (ref === undefined || !this.detail) return
        const bounds = parseRangeText(ref)
        if (bounds === undefined) return
        if (bounds.firstRow > this.lowestFreeRow()) {
            this.result.farMerges.push(bounds.firstRow)
            return
        }
        const rows = this.areaRows
        let low = 0
        let high = rows.length
        while (low < high) {
            const middle = (low + high) >>> 1
            if (rows[middle] < bounds.firstRow) low = middle + 1
            else high = middle
        }
        if (low >= rows.length || rows[low] > bounds.lastRow) return
        if (bounds.firstRow === bounds.lastRow) {
            this.result.areas[low].merges.push({ first: bounds.firstColumn, last: bounds.lastColumn })
            return
        }
        throw new TemplateError('BAD_AREA',
            `The merged cells ${ref} on the sheet "${this.options.sheetName}" cross the area row ${rows[low]}. The library cannot repeat a merge over several rows. Fix: unmerge these cells, or merge cells inside one row only.`)
    }

    /** The last row that the template uses, or the last area row. A range that starts below it can leave the sheet when rows move down. */
    private lowestFreeRow(): number {
        const rows = this.areaRows
        return Math.max(this.result.lastRow, rows.length === 0 ? 0 : rows[rows.length - 1])
    }

    private readValidation(sqref: string | undefined): void {
        if (sqref === undefined) return
        const parts = sqref.split(/\s+/)
        let lowest = Infinity
        for (let index = 0; index < parts.length; index++) {
            if (parts[index] === '') continue
            const bounds = parseRangeText(parts[index])
            if (bounds === undefined) return
            lowest = Math.min(lowest, bounds.firstRow)
        }
        if (lowest > this.lowestFreeRow() && lowest !== Infinity) this.result.farValidations.push(lowest)
    }

    private openRow(attributes: XmlAttributes): void {
        const given = attributes.get('r')
        let row = this.result.lastRow + 1
        if (given !== undefined) {
            row = Number(given)
            if (!Number.isInteger(row) || row < 1 || row > MAX_ROW) throw new XlsxReadError('BAD_VALUE', `${this.options.partName} has a row with the number "${given}"`)
        }
        this.row = row
        this.column = 0
        if (row > this.result.lastRow) this.result.lastRow = row
        this.current = -1
        const rows = this.areaRows
        while (this.nextArea < rows.length && rows[this.nextArea] <= row) {
            const data = this.result.areas[this.nextArea]
            data.previousRow = this.lastSeen
            data.rowsBelow = this.rowsSeen
            if (rows[this.nextArea] === row) {
                data.seen = true
                this.checkPrefix()
                data.rowsBelow++
                this.current = this.nextArea
            }
            this.nextArea++
        }
        this.lastSeen = row
        this.rowsSeen++
        this.shared.advance(row)
    }

    private finishRows(): void {
        const rows = this.areaRows
        while (this.nextArea < rows.length) {
            const data = this.result.areas[this.nextArea]
            data.previousRow = this.lastSeen
            data.rowsBelow = this.rowsSeen
            this.nextArea++
        }
        for (let index = 0; index < rows.length; index++) this.result.areas[index].rowsBelow = this.rowsSeen - this.result.areas[index].rowsBelow
    }

    private openCell(attributes: XmlAttributes): void {
        const reference = attributes.get('r')
        if (reference !== undefined && parseCellPosition(reference)) this.column = cellPosition.column
        else this.column++
        this.inCell = true
        this.cellTag = (this.scanner as XmlScanner).tagName
        this.cellStyle = Number(attributes.get('s') ?? 0) || 0
        this.cellType = attributes.get('t') ?? ''
        this.value = ''
        this.inlineText = ''
        this.shownText = ''
        this.hasFormula = false
        this.valueSeen = false
        this.formula = undefined
        this.formulaType = undefined
        this.formulaRef = undefined
        this.formulaIndex = -1
        if (this.current >= 0 && (attributes.get('vm') !== undefined || attributes.get('cm') !== undefined)) {
            throw new TemplateError('UNSUPPORTED_FEATURE',
                `The ${describeCell(this.options.sheetName, this.row, this.column)} has a rich value or a dynamic array (the attribute vm or cm). The library cannot repeat it. Fix: remove the value from the area row.`)
        }
    }

    private openFormula(attributes: XmlAttributes): void {
        if (this.valueSeen) {
            throw new XlsxReadError('BAD_XML',
                `Cell ${columnName(this.column - 1)}${this.row} on the sheet "${this.options.sheetName}" has its value before its formula. Excel writes the formula first. Save the template again in Excel.`)
        }
        this.hasFormula = true
        this.result.hasFormula = true
        this.formulaType = attributes.get('t')
        this.formulaRef = attributes.get('ref')
        const index = attributes.get('si')
        this.formulaIndex = index === undefined ? -1 : Number(index)
        if (this.formulaType === 'dataTable' && this.detail) {
            throw new TemplateError('UNSUPPORTED_FEATURE',
                `The ${describeCell(this.options.sheetName, this.row, this.column)} is a data table (what-if analysis). The library cannot move it. Fix: remove the data table from the sheet of the area.`)
        }
        this.startText('f')
    }

    private endText(target: string): void {
        const text = this.takeText(target)
        if (text === undefined) return
        if (target === 'v') this.value = text
        else if (target === 'is') {
            this.inlineText = appendText(this.inlineText, text)
            this.shownText = appendText(this.shownText, decodeEscapes(text))
        }
        else this.formula = text
    }

    private endTail(): void {
        const text = this.takeText('tail')
        if (text !== undefined && text.indexOf('!') !== -1) {
            this.result.crossSheetFormula = true
            this.checkFormula(text, `${this.inSparkline ? 'sparkline' : 'rule or validation'} on the sheet "${this.options.sheetName}"${this.inSparkline ? '' : this.ruleRange}`, !this.inSparkline)
        }
    }

    private endSparkline(): void {
        const text = this.takeText('sparkline')
        if (text === undefined) return
        const areaRow = this.areaRows[0]
        const parts = text.split(/\s+/)
        for (let index = 0; index < parts.length; index++) {
            const bounds = parseRangeText(parts[index])
            if (bounds !== undefined && bounds.lastRow >= areaRow) {
                refuseFeature(this.options.sheetName, `a sparkline in ${parts[index]}, at or below the area row ${areaRow}`, 'Move the sparkline above the area, or remove it.')
            }
        }
    }

    private closeCell(): void {
        if (!this.inCell) return
        this.inCell = false
        const options = this.options
        const row = this.row
        const column = this.column
        let text: string | undefined
        if (this.hasFormula) {
            text = this.resolveFormula()
            if (text !== undefined) this.checkFormulaOfCell(text, row, column)
        }
        const marker = this.markerOf()
        // Excel decodes each run of a text alone, so the joined runs can hold a form that no run holds.
        if (decodeEscapes(this.inlineText) !== this.shownText) this.inlineText = escapeForms(this.shownText)
        if (marker !== undefined) {
            (this.scanner as XmlScanner).mainPrefix(this.cellTag)
            if (!this.inRow) throw new XlsxReadError('BAD_XML', `${options.partName} has a cell with a {{key}} text outside a row`)
            if (++options.markerBudget.used > MAX_PLACEHOLDER_STRINGS) {
                throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_PLACEHOLDER_STRINGS} cells with a {{key}} text`)
            }
            this.result.markers.push({ sheetIndex: options.sheetIndex, row, column, key: ownText(marker), style: this.cellStyle })
        }
        if (this.current >= 0) {
            const data = this.result.areas[this.current]
            data.chars += (text?.length ?? 0) + this.value.length + this.inlineText.length + (marker?.length ?? 0)
            if (data.chars > MAX_TEMPLATE_ROW_CHARS) {
                throw new XlsxReadError('LIMIT', `The area row has more than ${MAX_TEMPLATE_ROW_CHARS} characters of formulas, constants and keys`)
            }
            if (this.formulaType === 'shared' && this.formulaIndex >= 0 && text !== undefined && this.formula !== undefined && this.formula.replace(/^=/, '').length > 0) {
                data.sharedMasters.push({ index: this.formulaIndex, column, text: ownText(this.formula.replace(/^=/, '')), ref: ownOptional(this.formulaRef) })
            }
            data.cells.push({
                column,
                style: this.cellStyle,
                type: ownText(this.cellType),
                value: ownText(this.value),
                inlineText: ownText(this.inlineText),
                formula: ownOptional(text),
                formulaType: ownOptional(this.formulaType),
                formulaRef: ownOptional(this.formulaRef),
                marker: ownOptional(marker)
            })
        }
    }

    private markerOf(): string | undefined {
        const type = this.cellType
        if (this.hasFormula || !KEY_CELL_TYPES.has(type)) return undefined
        if (type === 's') {
            const placeholders = this.options.placeholders
            if (placeholders === undefined || this.value === '') return undefined
            return placeholders.get(Number(this.value))
        }
        const match = PLACEHOLDER_PATTERN.exec(type === 'inlineStr' ? this.shownText : decodeEscapes(this.value))
        return match === null ? undefined : match[1]
    }

    private resolveFormula(): string | undefined {
        let text = this.formula ?? ''
        if (text.length > MAX_FORMULA_CHARS) checkFormulaLength(text, MAX_FORMULA_CHARS, describeCell(this.options.sheetName, this.row, this.column))
        if (text.charCodeAt(0) === 61) text = text.substring(1)
        if (this.formulaType === 'shared') {
            if (this.formulaIndex < 0) return undefined
            if (text.length > 0) {
                this.shared.register(this.formulaIndex, this.row, this.column, text, this.formulaRef)
                return text
            }
            return this.shared.expand(this.formulaIndex, this.row, this.column)
        }
        return text.length === 0 ? undefined : text
    }

    private checkFormulaOfCell(text: string, row: number, column: number): void {
        if (text.indexOf('!') === -1) return
        this.result.crossSheetFormula = true
        this.checkFormula(text, describeCell(this.options.sheetName, row, column), false)
    }

    private checkFormula(text: string, where: string, rule: boolean): void {
        const check = this.options.check
        if (check === undefined) return
        if (check(text, where, rule)) this.result.affected = true
    }
}

function ownOptional(text: string | undefined): string | undefined {
    return text === undefined ? undefined : ownText(text)
}
