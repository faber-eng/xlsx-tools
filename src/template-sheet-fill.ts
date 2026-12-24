import { StrictUtf8Decoder } from './strict-utf8'
import { MAX_COLUMN, MAX_FORMULA_CHARS, MAX_ROW, RowInsertPlan, checkFormulaLength } from './formula-references'
import { ownText } from './own-text'
import { SharedFormulaTable } from './shared-formula-table'
import { MarkerCell, SharedMasterCell } from './template-plan'
import { TemplateError } from './template-error'
import { cellPosition, formatRange, movedBounds, movedRow, moveRangeList, parseCellPosition, parseRangeText } from './template-refs'
import { StreamRegistry, ZipArchive, ZipEntry } from './zip-reader'
import { XlsxReadError } from './xlsx-read-error'
import { XML_OUTPUT_BUFFER_CHARS, XmlRewriteHandler, XmlRewriter, XmlTagEdit, prefixElements } from './xml-rewriter'
import { XmlAttributes } from './xml-scanner'
import { columnName } from './xml'

const TAIL_AFTER_MERGES = new Set([
    'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
    'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls',
    'webPublishItems', 'tableParts', 'extLst'
])
const RANGE_ATTRIBUTE_ELEMENTS = new Map<string, string>([
    ['autoFilter', 'ref'], ['sortState', 'ref'], ['sortCondition', 'ref'], ['conditionalFormatting', 'sqref'], ['dataValidation', 'sqref'],
    ['ignoredError', 'sqref'], ['protectedRange', 'sqref']
])
const CACHED_VALUE_TYPES = new Set(['str', 'b', 'e', 'n'])
const FORMULA_ELEMENTS = new Set(['f', 'formula', 'formula1', 'formula2'])

export type WriteText = (text: string) => Promise<void>

export interface SheetFillArea {
    /** M, the row of the area in the template. */
    row: number
    /** True when the sheet XML has a `<row>` element for the area row. */
    exists: boolean
    /** The last row number before the area row that has an element, or 0. Used when the area row has no element. */
    previousRow: number
    /** The shared formulas that start in the area row. The row leaves the output, so the cells below need these masters. */
    sharedMasters: SharedMasterCell[]
}

/** The start tag of a row, split around the row number. */
export interface RowTagParts {
    prefix: string
    suffix: string
    /** The name of the row element with its prefix, for the end tag. */
    name: string
    /** The prefix that the elements inside the row need to be in the main namespace. */
    childPrefix: string
}

export interface SheetFillOptions {
    sheetName: string
    /** The areas of this sheet in row order. The list is empty for a sheet that only has `{{key}}` values. */
    areas: SheetFillArea[]
    /** The plan of this sheet. It must hold the extra rows of every area that the handler passed. */
    getPlan: () => RowInsertPlan | undefined
    /** Applies the rows of all areas to the formula of one cell or element of this sheet. */
    moveFormula: (text: string, where: string, rule?: boolean) => string
    /** The most characters that the unsharing of shared formulas may add to this sheet. */
    maxExpandedChars: number
    /** The first rows of the merges and of the validations that lie below the last row of the template. Only they can leave the sheet when rows move down. */
    farMerges: number[]
    farValidations: number[]
    /** The number of hyperlinks, and the first and last row of each one that has a plain range. `undefined` when the list was too long to keep. */
    hyperlinkCount: number
    hyperlinkRanges: number[] | undefined
    /** The `{{key}}` cells of this sheet that need a value, by `row * 16385 + column` of the template. */
    markers: Map<number, MarkerCell> | undefined
    markerXml: (marker: MarkerCell, row: number) => string
    /** The number of `<mergeCell>` elements of the template and how many of them lie in the area rows. */
    mergeCount: number
    templateMergeCount: number
    /** The merges that the writer adds: the area row merges for each new row, and the merges of `colspan` and `rowspan`. */
    addedMergeCount: () => number
    writeAddedMerges: (emit: WriteText) => Promise<void>
}

/**
 * The handler that rewrites one worksheet after the area is filled. In the target sheet it pauses at the area row, so the writer can put
 * its rows there. It moves the rows below, applies rule T to formulas and ranges, and puts the values into `{{key}}` cells.
 * Every shared formula becomes a plain formula, because rule T can change the cells of a group in different ways.
 */
export class SheetFill implements XmlRewriteHandler {
    wantsText = false
    rewriter: XmlRewriter | undefined
    private readonly reachedTags: RowTagParts[] = []
    private nextArea = 0
    private action: ((emit: WriteText) => Promise<void>) | undefined
    private inSheetData = false
    private afterData = false
    private inRowBreaks = false
    private mergeCellsSeen = false
    private ruleRange = ''
    private row = 0
    private rowShift = 0
    private movedRows = false
    private cellColumn = 0
    private inFormulaCell = false
    private cellHeld = false
    private readonly shared: SharedFormulaTable
    private lastRow = 0
    private inSparkline = false

    constructor(private readonly options: SheetFillOptions) {
        this.shared = new SharedFormulaTable(options.maxExpandedChars, options.sheetName)
    }

    /** The start tag of the area row (a plain row tag when the row has no element) of the next area that the handler reached, or `undefined`. */
    consumeAreaReached(): RowTagParts | undefined {
        return this.reachedTags.shift()
    }

    takeAction(): ((emit: WriteText) => Promise<void>) | undefined {
        const action = this.action
        this.action = undefined
        return action
    }

    private pause(): void {
        if (this.rewriter !== undefined) this.rewriter.events.pauseRequested = true
    }

    private missingRowTag(): RowTagParts {
        const prefix = (this.rewriter as XmlRewriter).mainPrefix()
        const name = prefix === '' ? 'row' : `${prefix}:row`
        return { prefix: `<${name} r="`, suffix: '">', name, childPrefix: prefix }
    }

    private reachArea(tag: RowTagParts): void {
        this.nextArea++
        this.reachedTags.push(tag)
        this.pause()
    }

    private reachMissingAreas(afterRow: number): void {
        const areas = this.options.areas
        while (this.nextArea < areas.length && !areas[this.nextArea].exists && areas[this.nextArea].previousRow === afterRow) this.reachArea(this.missingRowTag())
    }

    private get isAreaSheet(): boolean {
        return this.options.areas.length > 0
    }

    open(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void {
        if (this.inSheetData) {
            switch (name) {
                case 'row': this.cellHeld = false; this.openRow(attributes, edit); return
                case 'c': this.openCell(attributes, edit); return
                case 'f': this.openCellFormula(attributes, edit); return
                case 'v':
                    if (this.inFormulaCell) edit.drop()
                    else if (this.cellHeld) edit.keepHeld()
                    return
            }
            this.cellHeld = false
            return
        }
        if (name === 'sheetData') {
            this.inSheetData = true
            const areas = this.options.areas
            if (this.nextArea < areas.length && !areas[this.nextArea].exists && areas[this.nextArea].previousRow === 0) {
                if (edit.rawTag().endsWith('/>')) {
                    throw new TemplateError('NO_AREA', `The sheet "${this.options.sheetName}" has no rows. Add a cell to the area row, so the library finds the place for the rows.`)
                }
                this.reachMissingAreas(0)
            }
            return
        }
        if (this.isAreaSheet && name === 'dimension') {
            edit.drop()
            return
        }
        this.openOutside(name, attributes, edit)
    }

    close(name: string, _edit: XmlTagEdit): void {
        if (this.inSheetData) {
            if (name === 'v' && this.cellHeld) _edit.keepHeld()
            else if (name !== 'v') this.cellHeld = false
            if (name === 'row') {
                this.closeRow()
            } else if (name === 'sheetData') {
                this.inSheetData = false
                this.afterData = true
                if (this.nextArea < this.options.areas.length) throw new TemplateError('NO_AREA', `The library did not find the area row in the sheet "${this.options.sheetName}". The template changed after it was opened.`)
            }
            return
        }
        if (name === 'sparkline') this.inSparkline = false
        if (name === 'rowBreaks') this.inRowBreaks = false
        else if (name === 'worksheet' && this.needsNewMergeCells()) this.insertMergeCells(_edit)
    }

    private openRow(attributes: XmlAttributes, edit: XmlTagEdit): void {
        const options = this.options
        const given = attributes.get('r')
        let row = this.lastRow + 1
        if (given !== undefined) {
            row = Number(given)
            if (!Number.isInteger(row) || row < 1 || row > MAX_ROW) throw new XlsxReadError('BAD_VALUE', `The sheet "${options.sheetName}" has a row with the number "${given}".`)
        } else if (row > MAX_ROW) {
            throw new XlsxReadError('BAD_VALUE', `The sheet "${options.sheetName}" has a row with the number "${row}".`)
        }
        this.lastRow = row
        this.row = row
        this.cellColumn = 0
        this.shared.advance(row)
        this.rowShift = 0
        const areas = options.areas
        if (areas.length === 0) return
        const next = areas[this.nextArea]
        if (next !== undefined && next.exists && row === next.row) {
            const parts: RowTagParts = { ...edit.tagAround('r'), name: ownText((this.rewriter as XmlRewriter).tagName), childPrefix: ownText((this.rewriter as XmlRewriter).mainPrefix()) }
            if (parts.suffix.endsWith('/>')) parts.suffix = parts.suffix.substring(0, parts.suffix.length - 2) + '>'
            edit.drop()
            for (let index = 0; index < next.sharedMasters.length; index++) {
                const master = next.sharedMasters[index]
                this.shared.register(master.index, row, master.column, master.text, master.ref)
            }
            this.reachArea(parts)
            this.reachMissingAreas(row)
            return
        }
        if (next !== undefined && row > next.row) {
            throw new TemplateError('NO_AREA', `The library did not find the area row in the sheet "${options.sheetName}". The template changed after it was opened.`)
        }
        if (row > areas[0].row) {
            const plan = this.plan()
            const shift = plan.cumulative[plan.countBefore(row)]
            this.rowShift = shift
            this.movedRows = this.movedRows || shift !== 0
            if (shift !== 0 || given === undefined) edit.setAttribute('r', String(row + shift))
        }
    }

    private closeRow(): void {
        if (this.isAreaSheet) this.reachMissingAreas(this.row)
    }

    private plan(): RowInsertPlan {
        return this.options.getPlan() as RowInsertPlan
    }

    private openCell(attributes: XmlAttributes, edit: XmlTagEdit): void {
        const reference = attributes.get('r')
        if (reference !== undefined && parseCellPosition(reference)) this.cellColumn = cellPosition.column
        else this.cellColumn++
        if (this.cellColumn > MAX_COLUMN) throw new XlsxReadError('LIMIT', `Row ${this.row} of the sheet "${this.options.sheetName}" has more than ${MAX_COLUMN} cells`)
        this.inFormulaCell = false
        this.cellHeld = false
        const markers = this.options.markers
        if (markers !== undefined) {
            const marker = markers.get(this.row * 16385 + this.cellColumn)
            if (marker !== undefined) {
                edit.insertBefore(this.options.markerXml(marker, this.row + this.rowShift))
                edit.drop()
                return
            }
        }
        if (this.rowShift !== 0 && reference !== undefined) edit.setAttribute('r', `${columnName(this.cellColumn - 1)}${this.row + this.rowShift}`)
        if (CACHED_VALUE_TYPES.has(attributes.get('t') ?? '')) {
            edit.holdForChild()
            this.cellHeld = true
        }
    }

    private openCellFormula(attributes: XmlAttributes, edit: XmlTagEdit): void {
        const type = attributes.get('t')
        this.inFormulaCell = true
        this.cellHeld = false
        edit.removeHeldAttribute('t')
        edit.dropHeld()
        if (type === 'dataTable') return
        const row = this.row
        const column = this.cellColumn
        const index = type === 'shared' ? Number(attributes.get('si') ?? -1) : -1
        if (type === 'shared' && (!Number.isInteger(index) || index < -1)) throw new XlsxReadError('BAD_VALUE', `The sheet "${this.options.sheetName}" has a shared formula with the index "${attributes.get('si')}".`)
        const ref = attributes.get('ref')
        if (type === 'shared') {
            edit.removeAttribute('t')
            edit.removeAttribute('si')
            edit.removeAttribute('ref')
        } else if (type === 'array' && ref !== undefined && this.rowShift !== 0) {
            edit.setAttribute('ref', moveRangeList(ref, this.plan()))
        }
        edit.transformContent(text => this.cellFormulaText(text, type === 'shared', index, ref, row, column), MAX_FORMULA_CHARS + 1)
    }

    private cellFormulaText(raw: string, isShared: boolean, index: number, ref: string | undefined, row: number, column: number): string {
        let text = raw.charCodeAt(0) === 61 ? raw.substring(1) : raw
        if (isShared) {
            if (text.length > 0) this.shared.register(index, row, column, text, ref)
            else text = this.shared.expand(index, row, column) ?? ''
        }
        if (text.length > MAX_FORMULA_CHARS) checkFormulaLength(text, MAX_FORMULA_CHARS, `Cell ${columnName(column - 1)}${row}`)
        return this.options.moveFormula(text, `cell ${columnName(column - 1)}${row} on the sheet "${this.options.sheetName}"`)
    }

    private openOutside(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void {
        const options = this.options
        if (name === 'sparkline') this.inSparkline = true
        if (FORMULA_ELEMENTS.has(name)) {
            const rule = !this.inSparkline
            edit.transformContent(text => text.length === 0 ? text : options.moveFormula(text, `rule or validation on the sheet "${options.sheetName}"${this.ruleRange}`, rule), MAX_FORMULA_CHARS + 1)
            return
        }
        if (name === 'hyperlinks' && this.isAreaSheet && this.afterData && this.allHyperlinksGone()) {
            if (this.needsNewMergeCells()) this.insertMergeCells(edit)
            edit.drop()
            return
        }
        if (name === 'hyperlink') {
            this.openHyperlink(attributes, edit)
            return
        }
        if (name === 'conditionalFormatting' || name === 'dataValidation') this.ruleRange = ` (range ${attributes.get('sqref') ?? ''})`
        if (!this.isAreaSheet || !this.afterData) return
        if (TAIL_AFTER_MERGES.has(name) && this.needsNewMergeCells()) this.insertMergeCells(edit)
        const plan = this.plan()
        const rangeAttribute = RANGE_ATTRIBUTE_ELEMENTS.get(name)
        if (rangeAttribute !== undefined) {
            const value = attributes.get(rangeAttribute)
            if (value === undefined) return
            const moved = moveRangeList(value, plan)
            if (moved === '') edit.drop()
            else if (moved !== value) edit.setAttribute(rangeAttribute, moved)
            return
        }
        switch (name) {
            case 'mergeCells': this.openMergeCells(edit); break
            case 'mergeCell': this.openMergeCell(attributes.get('ref'), edit); break
            case 'dataValidations': this.openValidations(attributes, edit); break
            case 'rowBreaks': this.inRowBreaks = true; break
            case 'brk':
                if (this.inRowBreaks) {
                    const id = Number(attributes.get('id'))
                    if (Number.isInteger(id) && id >= 1) edit.setAttribute('id', String(movedRow(id, plan)))
                }
                break
            case 'cellWatch': {
                const reference = attributes.get('r')
                if (reference !== undefined && parseCellPosition(reference)) edit.setAttribute('r', `${columnName(cellPosition.column - 1)}${movedRow(cellPosition.row, plan)}`)
                break
            }
            case 'sqref':
                edit.transformContent(text => this.movedExtensionRange(text, plan), MAX_FORMULA_CHARS * 4)
                break
        }
    }

    private needsNewMergeCells(): boolean {
        return !this.mergeCellsSeen && this.options.mergeCount === 0 && this.options.addedMergeCount() > 0
    }

    private insertMergeCells(edit: XmlTagEdit): void {
        this.mergeCellsSeen = true
        const count = this.options.addedMergeCount()
        const options = this.options
        edit.pauseBefore()
        const prefix = (this.rewriter as XmlRewriter).mainPrefix()
        this.action = async emit => {
            const write: WriteText = text => emit(prefixElements(text, prefix))
            await write(`<mergeCells count="${count}">`)
            await options.writeAddedMerges(write)
            await write('</mergeCells>')
        }
    }

    private openMergeCells(edit: XmlTagEdit): void {
        this.mergeCellsSeen = true
        const options = this.options
        const kept = options.mergeCount - options.templateMergeCount
        const count = kept - this.droppedBelow(options.farMerges) + options.addedMergeCount()
        if (count === 0) {
            edit.drop()
            return
        }
        edit.setAttribute('count', String(count))
        if (edit.rawTag().endsWith('/>') && options.addedMergeCount() > 0) {
            throw new TemplateError('UNSUPPORTED_FEATURE', `The sheet "${options.sheetName}" has an empty mergeCells element. The library cannot add merges to it.`)
        }
        const prefix = (this.rewriter as XmlRewriter).mainPrefix()
        this.action = emit => options.writeAddedMerges(text => emit(prefixElements(text, prefix)))
        this.pause()
    }

    private openMergeCell(ref: string | undefined, edit: XmlTagEdit): void {
        if (ref === undefined) return
        const bounds = parseRangeText(ref)
        if (bounds === undefined) return
        if (bounds.firstRow === bounds.lastRow && this.isAreaRow(bounds.firstRow)) {
            edit.drop()
            return
        }
        const moved = movedBounds(bounds, this.plan())
        if (moved === undefined) edit.drop()
        else edit.setAttribute('ref', formatRange(moved))
    }

    private openHyperlink(attributes: XmlAttributes, edit: XmlTagEdit): void {
        const ref = attributes.get('ref')
        if (this.isAreaSheet && this.afterData && ref !== undefined) {
            const bounds = parseRangeText(ref)
            if (bounds !== undefined) {
                if (this.touchesAreaRow(bounds.firstRow, bounds.lastRow)) {
                    edit.drop()
                    return
                }
                const moved = movedBounds(bounds, this.plan())
                if (moved === undefined) {
                    edit.drop()
                    return
                }
                edit.setAttribute('ref', formatRange(moved))
            }
        }
        const location = attributes.get('location')
        if (location === undefined || location.length === 0 || location.length > MAX_FORMULA_CHARS) return
        const movedLocation = this.options.moveFormula(location, `hyperlink on the sheet "${this.options.sheetName}"`)
        if (movedLocation !== location) edit.setAttribute('location', movedLocation)
    }

    private allHyperlinksGone(): boolean {
        const ranges = this.options.hyperlinkRanges
        if (ranges === undefined) return false
        const plan = this.plan()
        let gone = 0
        for (let index = 0; index < ranges.length; index += 2) {
            const first = ranges[index]
            if (this.touchesAreaRow(first, ranges[index + 1]) || first + plan.cumulative[plan.countBefore(first)] > MAX_ROW) gone++
        }
        return gone === this.options.hyperlinkCount
    }

    private openValidations(attributes: XmlAttributes, edit: XmlTagEdit): void {
        const dropped = this.droppedBelow(this.options.farValidations)
        const count = Number(attributes.get('count'))
        if (dropped === 0 || !Number.isInteger(count) || count < dropped) return
        if (count === dropped) edit.drop()
        else edit.setAttribute('count', String(count - dropped))
    }

    private droppedBelow(firstRows: readonly number[]): number {
        if (firstRows.length === 0) return 0
        const plan = this.plan()
        let dropped = 0
        for (let index = 0; index < firstRows.length; index++) {
            if (firstRows[index] + plan.cumulative[plan.countBefore(firstRows[index])] > MAX_ROW) dropped++
        }
        return dropped
    }

    private movedExtensionRange(text: string, plan: RowInsertPlan): string {
        const moved = moveRangeList(text, plan)
        if (moved === '') {
            throw new XlsxReadError('LIMIT', `The range "${text}" in an extension of the sheet "${this.options.sheetName}" lies below the last row after the rows move. Fix: move the range up in the template.`)
        }
        return moved
    }

    private isAreaRow(row: number): boolean {
        return this.touchesAreaRow(row, row)
    }

    private touchesAreaRow(first: number, last: number): boolean {
        const areas = this.options.areas
        for (let index = 0; index < areas.length; index++) {
            if (areas[index].row >= first && areas[index].row <= last) return true
        }
        return false
    }

    get hasMovedRows(): boolean {
        return this.movedRows
    }
}

/** Where the rewritten text of a sheet goes. */
export interface TextOutput {
    write(text: string): Promise<void>
}

/**
 * Drives the rewrite of the target sheet. `advance` runs until the handler reaches the area (then it returns `'area'`) or until the
 * end of the part (`'done'`). It waits for the output after each block of about 64 KiB, so a slow output slows the read.
 */
export class SheetRun {
    private readonly rewriter: XmlRewriter
    private readonly decoder: StrictUtf8Decoder
    private readonly iterator: AsyncGenerator<Buffer, void, undefined>
    private finished = false
    /** The start tag of the area row that the last `advance` reached. */
    rowTag: RowTagParts = { prefix: '<row r="', suffix: '">', name: 'row', childPrefix: '' }

    constructor(archive: ZipArchive, entry: ZipEntry, registry: StreamRegistry, private readonly handler: SheetFill, private readonly out: TextOutput) {
        this.decoder = new StrictUtf8Decoder(entry.name)
        this.rewriter = new XmlRewriter(handler, entry.name, undefined, true)
        handler.rewriter = this.rewriter
        this.iterator = archive.chunks(entry, registry)
    }

    async advance(): Promise<'area' | 'done'> {
        const rewriter = this.rewriter
        for (;;) {
            if (rewriter.paused) {
                await this.flush(true)
                const tag = this.handler.consumeAreaReached()
                if (tag !== undefined) {
                    this.rowTag = tag
                    return 'area'
                }
                const action = this.handler.takeAction()
                if (action !== undefined) await action(text => this.out.write(text))
                rewriter.resume()
                continue
            }
            if (this.finished) return 'done'
            this.decoder.throwIfProblem()
            const next = await this.iterator.next()
            if (next.done === true) break
            rewriter.write(this.decoder.write(next.value))
            await this.flush(false)
        }
        this.decoder.end()
        this.decoder.throwIfProblem()
        rewriter.end()
        this.finished = true
        await this.flush(true)
        return 'done'
    }

    async close(): Promise<void> {
        await this.iterator.return(undefined)
    }

    private async flush(force: boolean): Promise<void> {
        const length = this.rewriter.outputLength
        if (length >= XML_OUTPUT_BUFFER_CHARS || (force && length > 0)) await this.out.write(this.rewriter.takeOutput())
    }
}
