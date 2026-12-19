import { StringDecoder } from 'string_decoder'
import { MAX_FORMULA_CHARS, RowInsertPlan, checkFormulaLength } from './formula-references'
import { SharedFormulaTable } from './shared-formula-table'
import { MarkerCell } from './template-plan'
import { TemplateError } from './template-error'
import { cellPosition, formatRange, movedBounds, movedFormula, movedRow, moveRangeList, parseCellPosition, parseRangeText } from './template-refs'
import { refuseThreeD } from './template-sheet-scan'
import { StreamRegistry, ZipArchive, ZipEntry } from './zip-reader'
import { XML_OUTPUT_BUFFER_CHARS, XmlRewriteHandler, XmlRewriter, XmlTagEdit } from './xml-rewriter'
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
const FORMULA_ELEMENTS = new Set(['f', 'formula', 'formula1', 'formula2'])

export type WriteText = (text: string) => Promise<void>

export interface SheetFillOptions {
    isTarget: boolean
    sheetName: string
    /** M, the row of the area. */
    areaRow: number | undefined
    /** True when the sheet XML has a `<row>` element for the area row. */
    areaRowExists: boolean
    /** The last row number before the area row that has an element, or 0. Used when the area row has no element. */
    previousRow: number
    /** The final plan. It is read only after the area is complete. */
    getPlan: () => RowInsertPlan
    /** The `{{key}}` cells of this sheet that need a value, by `row * 16384 + column` of the template. */
    markers: Map<number, MarkerCell> | undefined
    markerXml: (marker: MarkerCell, row: number) => string
    /** The number of `<mergeCell>` elements of the template and how many of them lie in the area row. */
    mergeCount: number
    templateMerges: { first: number, last: number }[]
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
    rowTag = ''
    private areaReached = false
    private areaDone: boolean
    private action: ((emit: WriteText) => Promise<void>) | undefined
    private inSheetData = false
    private afterData = false
    private inRowBreaks = false
    private mergeCellsSeen = false
    private row = 0
    private rowShift = 0
    private movedRows = false
    private cellColumn = 0
    private readonly shared = new SharedFormulaTable()
    private lastRow = 0

    constructor(private readonly options: SheetFillOptions) {
        this.areaDone = !(options.isTarget && options.areaRow !== undefined)
    }

    consumeAreaReached(): boolean {
        const reached = this.areaReached
        this.areaReached = false
        return reached
    }

    takeAction(): ((emit: WriteText) => Promise<void>) | undefined {
        const action = this.action
        this.action = undefined
        return action
    }

    private pause(): void {
        if (this.rewriter !== undefined) this.rewriter.events.pauseRequested = true
    }

    private reachArea(): void {
        this.areaDone = true
        this.areaReached = true
        this.pause()
    }

    open(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void {
        if (this.inSheetData) {
            switch (name) {
                case 'row': this.openRow(attributes, edit); return
                case 'c': this.openCell(attributes, edit); return
                case 'f': this.openCellFormula(attributes, edit); return
            }
            return
        }
        if (name === 'sheetData') {
            this.inSheetData = true
            if (!this.areaDone && !this.options.areaRowExists && this.options.previousRow === 0) {
                if (edit.rawTag().endsWith('/>')) {
                    throw new TemplateError('NO_AREA', `The sheet "${this.options.sheetName}" has no rows. Add a cell to the area row, so the library finds the place for the rows.`)
                }
                this.reachArea()
            }
            return
        }
        if (this.options.isTarget && name === 'dimension') {
            edit.drop()
            return
        }
        this.openOutside(name, attributes, edit)
    }

    close(name: string, _edit: XmlTagEdit): void {
        if (this.inSheetData) {
            if (name === 'row') {
                this.closeRow()
            } else if (name === 'sheetData') {
                this.inSheetData = false
                this.afterData = true
                if (!this.areaDone) throw new TemplateError('NO_AREA', `The library did not find the area row in the sheet "${this.options.sheetName}". The template changed after it was opened.`)
            }
            return
        }
        if (name === 'rowBreaks') this.inRowBreaks = false
        else if (name === 'worksheet' && this.needsNewMergeCells()) this.insertMergeCells(_edit)
    }

    private openRow(attributes: XmlAttributes, edit: XmlTagEdit): void {
        const options = this.options
        const given = attributes.get('r')
        let row = this.lastRow + 1
        if (given !== undefined) row = Number(given)
        this.lastRow = row
        this.row = row
        this.cellColumn = 0
        this.shared.advance(row)
        this.rowShift = 0
        if (!options.isTarget || options.areaRow === undefined) return
        if (!this.areaDone && row === options.areaRow) {
            this.rowTag = edit.rawTag()
            edit.drop()
            this.reachArea()
            return
        }
        if (row > options.areaRow) {
            if (!this.areaDone) throw new TemplateError('NO_AREA', `The library did not find the area row in the sheet "${options.sheetName}". The template changed after it was opened.`)
            const shift = this.plan().cumulative[this.plan().countBefore(row)]
            this.rowShift = shift
            this.movedRows = shift !== 0
            if (shift !== 0 || given === undefined) edit.setAttribute('r', String(row + shift))
        }
    }

    private closeRow(): void {
        const options = this.options
        if (!this.areaDone && !options.areaRowExists && this.row === options.previousRow) this.reachArea()
    }

    private plan(): RowInsertPlan {
        return this.options.getPlan()
    }

    private openCell(attributes: XmlAttributes, edit: XmlTagEdit): void {
        const reference = attributes.get('r')
        if (reference !== undefined && parseCellPosition(reference)) this.cellColumn = cellPosition.column
        else this.cellColumn++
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
    }

    private openCellFormula(attributes: XmlAttributes, edit: XmlTagEdit): void {
        const type = attributes.get('t')
        if (type === 'dataTable') return
        const row = this.row
        const column = this.cellColumn
        const index = type === 'shared' ? Number(attributes.get('si') ?? -1) : -1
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
        const options = this.options
        if (options.isTarget && options.areaRow !== undefined && row < options.areaRow) return text
        return this.moveFormula(text, `cell ${columnName(column - 1)}${row} on the sheet "${options.sheetName}"`)
    }

    private moveFormula(text: string, where: string): string {
        const plan = this.plan()
        plan.threeDHit = false
        const moved = movedFormula(text, plan, this.options.isTarget)
        if (plan.threeDHit) refuseThreeD(where)
        if (moved.length > MAX_FORMULA_CHARS) checkFormulaLength(moved, MAX_FORMULA_CHARS, where)
        return moved
    }

    private openOutside(name: string, attributes: XmlAttributes, edit: XmlTagEdit): void {
        const options = this.options
        if (FORMULA_ELEMENTS.has(name)) {
            edit.transformContent(text => text.length === 0 ? text : this.moveFormula(text, `sheet "${options.sheetName}"`), MAX_FORMULA_CHARS + 1)
            return
        }
        if (!options.isTarget || !this.afterData) return
        if (TAIL_AFTER_MERGES.has(name) && this.needsNewMergeCells()) {
            this.insertMergeCells(edit)
            return
        }
        const plan = this.plan()
        const areaRow = options.areaRow as number
        const rangeAttribute = RANGE_ATTRIBUTE_ELEMENTS.get(name)
        if (rangeAttribute !== undefined) {
            const value = attributes.get(rangeAttribute)
            if (value !== undefined) edit.setAttribute(rangeAttribute, moveRangeList(value, plan))
            return
        }
        switch (name) {
            case 'mergeCells': this.openMergeCells(edit); break
            case 'mergeCell': this.openMergeCell(attributes.get('ref'), edit); break
            case 'hyperlink': this.openHyperlink(attributes.get('ref'), edit, areaRow); break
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
                edit.transformContent(text => moveRangeList(text, plan), MAX_FORMULA_CHARS * 4)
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
        this.action = async emit => {
            await emit(`<mergeCells count="${count}">`)
            await options.writeAddedMerges(emit)
            await emit('</mergeCells>')
        }
    }

    private openMergeCells(edit: XmlTagEdit): void {
        this.mergeCellsSeen = true
        const options = this.options
        const kept = options.mergeCount - options.templateMerges.length
        const count = kept + options.addedMergeCount()
        edit.setAttribute('count', String(count))
        if (edit.rawTag().endsWith('/>') && options.addedMergeCount() > 0) {
            throw new TemplateError('UNSUPPORTED_FEATURE', `The sheet "${options.sheetName}" has an empty mergeCells element. The library cannot add merges to it.`)
        }
        this.action = options.writeAddedMerges
        this.pause()
    }

    private openMergeCell(ref: string | undefined, edit: XmlTagEdit): void {
        if (ref === undefined) return
        const bounds = parseRangeText(ref)
        if (bounds === undefined) return
        const areaRow = this.options.areaRow as number
        if (bounds.firstRow === bounds.lastRow && bounds.firstRow === areaRow) {
            edit.drop()
            return
        }
        const moved = movedBounds(bounds, this.plan())
        if (moved === undefined) edit.drop()
        else edit.setAttribute('ref', formatRange(moved))
    }

    private openHyperlink(ref: string | undefined, edit: XmlTagEdit, areaRow: number): void {
        if (ref === undefined) return
        const bounds = parseRangeText(ref)
        if (bounds === undefined) return
        if (bounds.firstRow <= areaRow && bounds.lastRow >= areaRow) {
            edit.drop()
            return
        }
        const moved = movedBounds(bounds, this.plan())
        if (moved === undefined) edit.drop()
        else edit.setAttribute('ref', formatRange(moved))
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
    private readonly decoder = new StringDecoder('utf8')
    private readonly iterator: AsyncGenerator<Buffer, void, undefined>
    private finished = false

    constructor(archive: ZipArchive, entry: ZipEntry, registry: StreamRegistry, private readonly handler: SheetFill, private readonly out: TextOutput) {
        this.rewriter = new XmlRewriter(handler, entry.name)
        handler.rewriter = this.rewriter
        this.iterator = archive.chunks(entry, registry)
    }

    async advance(): Promise<'area' | 'done'> {
        const rewriter = this.rewriter
        for (;;) {
            if (rewriter.paused) {
                await this.flush(true)
                if (this.handler.consumeAreaReached()) return 'area'
                const action = this.handler.takeAction()
                if (action !== undefined) await action(text => this.out.write(text))
                rewriter.resume()
                continue
            }
            if (this.finished) return 'done'
            const next = await this.iterator.next()
            if (next.done === true) break
            rewriter.write(this.decoder.write(next.value))
            await this.flush(false)
        }
        const rest = this.decoder.end()
        if (rest.length > 0) {
            rewriter.write(rest)
            if (rewriter.paused) return this.advance()
        }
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

/** Splits the start tag of the template row around its row number, so that `prefix + row + suffix` is the tag of a new row. */
export function rowTagParts(rowTag: string): { prefix: string, suffix: string } {
    const match = /(\sr=)(["'])\d+\2/.exec(rowTag)
    let prefix: string
    let suffix: string
    if (match === null) {
        const name = /^<[^\s>/]+/.exec(rowTag)
        const start = name === null ? '<row' : name[0]
        prefix = `${start} r="`
        suffix = '"' + rowTag.substring(start.length)
    } else {
        prefix = `${rowTag.substring(0, match.index)}${match[1]}"`
        suffix = '"' + rowTag.substring(match.index + match[0].length)
    }
    if (suffix.endsWith('/>')) suffix = suffix.substring(0, suffix.length - 2) + '>'
    return { prefix, suffix }
}
