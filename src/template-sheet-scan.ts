import { MAX_FORMULA_CHARS, MAX_ROW, RowInsertPlan, checkFormulaLength } from './formula-references'
import { SharedFormulaTable } from './shared-formula-table'
import { MAX_PLACEHOLDER_STRINGS, MAX_TEMPLATE_ROW_CHARS, MarkerCell, PLACEHOLDER_PATTERN } from './template-plan'
import { TemplateError } from './template-error'
import { cellPosition, movedFormula, parseCellPosition, parseRangeText } from './template-refs'
import { MAX_XML_TOKEN_CHARS, XmlAttributes, XmlHandler } from './xml-scanner'
import { XlsxReadError } from './xlsx-read-error'
import { columnName } from './xml'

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
    /** The shared string index of each `{{key}}` text, with its key. */
    placeholders: ReadonlyMap<number, string> | undefined
    markerBudget: { used: number }
    /** The plan with one extra row at the area row. Set for every scan that checks formulas. */
    hypothetical: RowInsertPlan | undefined
    isTarget: boolean
    /** M, the area row. Set only for the scan of the target sheet that reads the template row. */
    areaRow: number | undefined
}

export interface SheetScanResult {
    markers: MarkerCell[]
    crossSheetFormula: boolean
    affected: boolean
    lastRow: number
    rowElementsBelow: number
    previousRow: number
    templateCells: RawTemplateCell[]
    templateRowSeen: boolean
    templateRowChars: number
    mergeCount: number
    templateMerges: { first: number, last: number }[]
}

const KEY_CELL_TYPES = new Set(['s', 'inlineStr', 'str'])

export function describeCell(sheetName: string, row: number, column: number): string {
    return `cell ${columnName(column - 1)}${row} on the sheet "${sheetName}"`
}

/**
 * The place where a formula that depends on the number of rows of the area is refused. A formula above the area, or in the area row,
 * has references that move with the row count, and the writer must write it before it knows that count.
 */
export function refuseCountDependentFormula(location: string, where: 'above the area' | 'in the area row'): never {
    if (where === 'above the area') {
        throw new TemplateError('UNSUPPORTED_FEATURE',
            `The ${location} has a formula that refers to the rows of the area or to rows below it, and the formula is above the area. The library writes it before it knows how many rows you write. ` +
            'Fix: use a whole column such as SUM(D:D), a table reference such as SUM(Sales[Amount]), or move the formula below the area.')
    }
    throw new TemplateError('UNSUPPORTED_FEATURE',
        `The ${location} has a formula in the area row that refers to a row below the area. The library writes the rows before it knows how many rows you write. ` +
        'Fix: use a whole column such as SUM(D:D), or refer to the area row and the rows above it only.')
}

function refuseFeature(sheetName: string, what: string, fix: string): never {
    throw new TemplateError('UNSUPPORTED_FEATURE', `The sheet "${sheetName}" has ${what}. The library cannot move it when it adds rows. ${fix}`)
}

export function refuseThreeD(location: string): never {
    throw new TemplateError('UNSUPPORTED_FEATURE',
        `The ${location} has a 3-D reference (such as Sheet1:Sheet3!A1) that includes the sheet of the area. The library cannot move it when it adds rows. Fix: use one reference for each sheet.`)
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
        affected: false,
        lastRow: 0,
        rowElementsBelow: 0,
        previousRow: 0,
        templateCells: [],
        templateRowSeen: false,
        templateRowChars: 0,
        mergeCount: 0,
        templateMerges: []
    }
    private readonly shared = new SharedFormulaTable()
    private readonly detail: boolean
    private inSheetData = false
    private inInline = false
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
    private formula: string | undefined
    private formulaType: string | undefined
    private formulaRef: string | undefined
    private formulaIndex = -1
    private hasFormula = false
    private inSparkline = false

    constructor(private readonly options: SheetScanOptions) {
        this.detail = options.isTarget && options.areaRow !== undefined
    }

    open(name: string, attributes: XmlAttributes): void {
        if (!this.inSheetData) {
            this.openOutsideData(name, attributes)
            return
        }
        switch (name) {
            case 'row': this.openRow(attributes); break
            case 'c': this.openCell(attributes); break
            case 'v':
                if (this.inCell) this.startText('v')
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
        this.buffer += text
        if (this.buffer.length > MAX_XML_TOKEN_CHARS) throw new XlsxReadError('LIMIT', `An element of ${this.options.partName} has more than ${MAX_XML_TOKEN_CHARS} characters of text`)
    }

    close(name: string): void {
        if (this.inSheetData) {
            switch (name) {
                case 'sheetData': this.inSheetData = false; break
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
            case 'sheetData': this.inSheetData = true; break
            case 'mergeCell': this.readMerge(attributes.get('ref')); break
            case 'sparkline': this.inSparkline = true; break
            case 'sqref':
                if (this.inSparkline && this.detail) this.startText('sparkline')
                break
            case 'f': case 'formula': case 'formula1': case 'formula2':
                if (options.hypothetical !== undefined) this.startText('tail')
                break
            case 'oleObjects': case 'controls':
                if (this.detail) refuseFeature(options.sheetName, `an object (${name}) such as an OLE object or a form control`, 'Remove it, or put it on another sheet.')
                break
            case 'scenarios': case 'dataConsolidate':
                if (this.detail) refuseFeature(options.sheetName, `a ${name} element`, 'Remove it, or put the area on another sheet.')
                break
        }
    }

    private readMerge(ref: string | undefined): void {
        this.result.mergeCount++
        const areaRow = this.options.areaRow
        if (ref === undefined || areaRow === undefined || !this.detail) return
        const bounds = parseRangeText(ref)
        if (bounds === undefined || bounds.lastRow < areaRow || bounds.firstRow > areaRow) return
        if (bounds.firstRow === bounds.lastRow) {
            this.result.templateMerges.push({ first: bounds.firstColumn, last: bounds.lastColumn })
            return
        }
        throw new TemplateError('BAD_AREA',
            `The merged cells ${ref} on the sheet "${this.options.sheetName}" cross the area row ${areaRow}. The library cannot repeat a merge over several rows. Fix: unmerge these cells, or merge cells inside one row only.`)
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
        const areaRow = this.options.areaRow
        if (this.detail && areaRow !== undefined) {
            if (row > areaRow) this.result.rowElementsBelow++
            else if (row === areaRow) this.result.templateRowSeen = true
            if (row < areaRow && row > this.result.previousRow) this.result.previousRow = row
        }
        this.shared.advance(row)
    }

    private openCell(attributes: XmlAttributes): void {
        const reference = attributes.get('r')
        if (reference !== undefined && parseCellPosition(reference)) this.column = cellPosition.column
        else this.column++
        this.inCell = true
        this.cellStyle = Number(attributes.get('s') ?? 0) || 0
        this.cellType = attributes.get('t') ?? ''
        this.value = ''
        this.inlineText = ''
        this.hasFormula = false
        this.formula = undefined
        this.formulaType = undefined
        this.formulaRef = undefined
        this.formulaIndex = -1
        if (this.detail && this.row === this.options.areaRow && (attributes.get('vm') !== undefined || attributes.get('cm') !== undefined)) {
            throw new TemplateError('UNSUPPORTED_FEATURE',
                `The ${describeCell(this.options.sheetName, this.row, this.column)} has a rich value or a dynamic array (the attribute vm or cm). The library cannot repeat it. Fix: remove the value from the area row.`)
        }
    }

    private openFormula(attributes: XmlAttributes): void {
        this.hasFormula = true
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
        else if (target === 'is') this.inlineText += text
        else this.formula = text
    }

    private endTail(): void {
        const text = this.takeText('tail')
        if (text !== undefined && text.length > 0) this.checkFormula(text, `sheet "${this.options.sheetName}" (a rule, a validation or a sparkline)`, 'tail')
    }

    private endSparkline(): void {
        const text = this.takeText('sparkline')
        if (text === undefined) return
        const areaRow = this.options.areaRow as number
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
        if (marker !== undefined) {
            if (++options.markerBudget.used > MAX_PLACEHOLDER_STRINGS) {
                throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_PLACEHOLDER_STRINGS} cells with a {{key}} text`)
            }
            this.result.markers.push({ row, column, key: marker, style: this.cellStyle })
        }
        if (this.detail && row === options.areaRow) {
            this.result.templateRowChars += (text?.length ?? 0) + this.value.length + this.inlineText.length + (marker?.length ?? 0)
            if (this.result.templateRowChars > MAX_TEMPLATE_ROW_CHARS) {
                throw new XlsxReadError('LIMIT', `The area row has more than ${MAX_TEMPLATE_ROW_CHARS} characters of formulas, constants and keys`)
            }
            this.result.templateCells.push({
                column,
                style: this.cellStyle,
                type: this.cellType,
                value: this.value,
                inlineText: this.inlineText,
                formula: text,
                formulaType: this.formulaType,
                formulaRef: this.formulaRef,
                marker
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
        const match = PLACEHOLDER_PATTERN.exec(type === 'inlineStr' ? this.inlineText : this.value)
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
        const crossSheet = text.indexOf('!') !== -1
        if (crossSheet) this.result.crossSheetFormula = true
        const areaRow = this.options.areaRow
        const where = describeCell(this.options.sheetName, row, column)
        if (this.detail && areaRow !== undefined) {
            if (row < areaRow) this.checkFormula(text, where, 'head')
            else if (row === areaRow) this.checkFormula(text, where, 'template')
            else if (crossSheet) this.checkFormula(text, where, 'tail')
            return
        }
        if (crossSheet) this.checkFormula(text, where, 'other')
    }

    private checkFormula(text: string, where: string, kind: 'head' | 'template' | 'tail' | 'other'): void {
        const plan = this.options.hypothetical
        if (plan === undefined) return
        plan.threeDHit = false
        const moved = movedFormula(text, plan, this.options.isTarget, kind === 'template' ? 0 : -1)
        if (plan.threeDHit) refuseThreeD(where)
        if (moved === text) return
        if (kind === 'head') refuseCountDependentFormula(where, 'above the area')
        if (kind === 'template') refuseCountDependentFormula(where, 'in the area row')
        this.result.affected = true
    }
}
