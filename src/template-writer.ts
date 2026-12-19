import { Writable } from 'stream'
import { ByteSink, FileStreamSink, WritableSink } from './byte-sink'
import { CellTypingOptions } from './cell-values'
import { RowInsertPlan, shiftFormula } from './formula-references'
import { parseHtmlRows } from './html-rows'
import { HtmlInput } from './html-template'
import { MergeList, MAX_MERGES_PER_SHEET } from './merge-list'
import { ImageValue } from './object-values'
import { TemplateError } from './template-error'
import { OpenTemplateOptions, buildTemplatePlan, threeDRule } from './template-open'
import { EntryOutput, TemplateOutput } from './template-output'
import { derivedXfXml, chartFix, contentTypesFix, drawingFix, stylesFix, tableFix, workbookFix, workbookRelationshipsFix } from './template-parts'
import { MAX_TEMPLATE_CELLXFS, DEFAULT_MAX_SOURCE_BYTES, TemplateAreaPlan, TemplatePlan, TemplateRowCell } from './template-plan'
import { SheetFill, SheetRun, rowTagParts } from './template-sheet-fill'
import { CellInput, RowInput, TableLayout } from './table-layout'
import { WorkbookLimitError } from './workbook-limits'
import { EXCEL_MAX_ROWS, GridCell, SheetRowLimitError, cellXml } from './workbook-writer'
import { OpenedSource, openSource } from './workbook-source'
import { XlsxSource } from './xlsx-reader'
import { objectCell } from './xlsx-writer'
import { XlsxReadError } from './xlsx-read-error'
import { StreamRegistry, ZipEntry } from './zip-reader'
import { rewriteXml } from './xml-rewriter'
import { columnName } from './xml'

const KEEP = '\u0001keep\u0001'
const DATE_FORMAT = 'yyyy-mm-dd'
const DATETIME_FORMAT = 'yyyy-mm-dd hh:mm:ss'
const ROWS_BETWEEN_FLUSHES = 256
const BATCH_CELLS = 65536
const MERGE_PIECE_CHARS = 65536

export interface TemplateWriterOptions extends CellTypingOptions {
    /** The values of the `{{key}}` cells that are not in the area, by key. */
    values?: Record<string, unknown>
    /** Compress the target sheet in a zlib stream, off the main thread. The default is `false`. */
    backgroundCompression?: boolean
    /** The most rows in the target sheet. The default and the maximum is 1,048,576. */
    maxRows?: number
    /** A function that receives progress messages. */
    logger?: (message: string) => void
}

export interface TemplateAreaInfo {
    sheet: string
    row: number
    firstColumn: number
    lastColumn: number
    keys: string[]
}

export interface TemplateWriteResult {
    /** The number of rows that you wrote in the area. */
    rows: number
    sheet: string
    firstRow: number
    lastRow: number
    /** The number of rows below the area that moved down. */
    movedRows: number
}

/** Writes rows into the area of a template and completes the file. */
export interface TemplateWriter {
    writeRows(rows: RowInput[]): Promise<void>
    writeObjects(objects: readonly Record<string, unknown>[]): Promise<void>
    writeChunk(html: HtmlInput): Promise<void>
    end(): Promise<TemplateWriteResult>
    abort(error?: Error): Promise<void>
    /** The number of rows in the target sheet up to the last row that you wrote. */
    readonly rowCount: number
    /** The number of rows that the target sheet can still hold. */
    readonly remainingRows: number
}

class StyleDeriver {
    private readonly indexes = new Map<string, number>()
    private readonly formatIds = new Map<string, number>()
    readonly xfs: string[] = []
    readonly formats: { id: number, code: string }[] = []

    constructor(private readonly plan: TemplatePlan) {}

    derive(base: number, formatCode: string): number {
        const styles = this.plan.styles
        if (styles === undefined) return base
        const key = `${base}|${formatCode}`
        const known = this.indexes.get(key)
        if (known !== undefined) return known
        const raw = styles.rawXf.get(base)
        if (raw === undefined) return base
        if (styles.cellXfCount + this.xfs.length >= MAX_TEMPLATE_CELLXFS) {
            throw new Error(`The workbook has more than ${MAX_TEMPLATE_CELLXFS} different cell styles. Excel cannot open it. Use fewer different date columns in the template.`)
        }
        let formatId = this.formatIds.get(formatCode)
        if (formatId === undefined) {
            formatId = styles.maxNumberFormatId + 1 + this.formats.length
            this.formatIds.set(formatCode, formatId)
            this.formats.push({ id: formatId, code: formatCode })
        }
        this.xfs.push(derivedXfXml(raw, formatId))
        const index = styles.cellXfCount + this.xfs.length - 1
        this.indexes.set(key, index)
        return index
    }

    styleFor(base: number, cell: GridCell): number {
        const format = cell.style?.numberFormat
        if ((format !== DATE_FORMAT && format !== DATETIME_FORMAT) || typeof cell.value !== 'number') return base
        const styles = this.plan.styles
        if (styles === undefined || styles.dates.isDate(base)) return base
        return this.derive(base, format)
    }
}

function isKeep(cell: GridCell | undefined): boolean {
    return cell === undefined || (cell.formula === undefined && (cell.value === '' || cell.value === KEEP))
}

/** The rows of one area. Each area keeps its own layout, merges and row count, so that several areas can share one writer. */
class AreaFill {
    readonly layout: TableLayout
    readonly merges = new MergeList()
    private readonly prefix: string
    private readonly suffix: string
    private readonly columnKeys: (string | undefined)[]
    private emitted = 0
    private readonly width: number

    constructor(
        readonly plan: TemplateAreaPlan, private readonly owner: FillWriter, rowTag: string
    ) {
        this.width = plan.lastColumn - plan.firstColumn + 1
        const parts = rowTagParts(rowTag)
        this.prefix = parts.prefix
        this.suffix = parts.suffix
        this.columnKeys = new Array(this.width)
        for (const [key, slots] of plan.keySlots) {
            for (let index = 0; index < slots.length; index++) {
                const cell = plan.cells[slots[index]]
                if (cell.column >= plan.firstColumn && cell.column <= plan.lastColumn) this.columnKeys[cell.column - plan.firstColumn] = key
            }
        }
        const self = this
        this.layout = new TableLayout({
            writeRow(cells) { self.emitRow(cells) },
            skipRows(count) { self.owner.assertCanWrite(self.layout.rowCount + count) },
            addMerge(firstRow, firstColumn, lastRow, lastColumn) {
                self.merges.add(self.plan.row - 1 + firstRow, self.plan.firstColumn - 1 + firstColumn, self.plan.row - 1 + lastRow, self.plan.firstColumn - 1 + lastColumn)
            }
        }, owner.typing)
    }

    get rowCount(): number {
        return this.layout.rowCount
    }

    get extraRows(): number {
        return Math.max(this.layout.rowCount, 1) - 1
    }

    private emitRow(cells: GridCell[]): void {
        if (cells.length > this.width) {
            throw new Error(`The row has ${cells.length} cells, but the area has ${this.width} columns (${columnName(this.plan.firstColumn - 1)} to ${columnName(this.plan.lastColumn - 1)}).`)
        }
        const index = this.layout.rowCount
        this.owner.assertCanWrite(index + 1)
        this.owner.appendRow(this.buildRow(index, cells))
    }

    emitEmptyRow(): void {
        this.owner.appendRow(this.buildRow(0, []))
        this.emitted++
    }

    private buildRow(index: number, cells: GridCell[]): string {
        const plan = this.plan
        const rowNumber = plan.row + index
        let xml = this.prefix + rowNumber + this.suffix
        const templateCells = plan.cells
        for (let position = 0; position < templateCells.length; position++) {
            const template = templateCells[position]
            const reference = columnName(template.column - 1) + rowNumber
            const given = template.column >= plan.firstColumn && template.column <= plan.lastColumn ? cells[template.column - plan.firstColumn] : undefined
            if (isKeep(given)) xml += this.templateCellXml(template, reference, index)
            else xml += cellXml(reference, this.owner.styles.styleFor(template.style, given as GridCell), given as GridCell)
        }
        return xml + '</row>'
    }

    private templateCellXml(template: TemplateRowCell, reference: string, index: number): string {
        switch (template.kind) {
            case 'formula': {
                const text = shiftFormula(template.formula!, index, 0)
                const cell: GridCell = { value: null, formula: text }
                if (template.arrayCell === true) cell.arrayRange = reference
                return cellXml(reference, template.style, cell)
            }
            case 'constant':
                return `<c r="${reference}" s="${template.style}"${template.attributes}>${template.body}</c>`
            default:
                return `<c r="${reference}" s="${template.style}"/>`
        }
    }

    private prepare(row: RowInput): RowInput {
        if (row.header === true) {
            throw new Error('A template has no header rows to write. The header is in the template. Remove the header row or th cells.')
        }
        const cells = row.cells
        let copy: CellInput[] | undefined
        for (let index = 0; index < cells.length; index++) {
            const cell = cells[index]
            if (cell.image !== undefined || cell.value instanceof ImageValue) throw new Error('Pictures in the rows of a template are not supported yet.')
            if ((cell.value === null || cell.value === undefined) && cell.formula === undefined && cell.link === undefined) {
                if (copy === undefined) copy = cells.slice()
                copy[index] = { ...cell, value: KEEP, type: 'text' }
            }
        }
        return copy === undefined ? row : { ...row, cells: copy }
    }

    async addRows(rows: readonly RowInput[]): Promise<void> {
        const owner = this.owner
        let sinceFlush = 0
        for (let index = 0; index < rows.length; index++) {
            this.layout.addRow(this.prepare(rows[index]))
            if (++sinceFlush === ROWS_BETWEEN_FLUSHES || owner.pendingLength >= BATCH_CELLS) {
                sinceFlush = 0
                await owner.flushRows()
            }
        }
        owner.checkMerges()
        await owner.flushRows()
    }

    async addObjects(objects: readonly Record<string, unknown>[]): Promise<void> {
        if (!this.plan.hasKeys) {
            throw new TemplateError('NO_KEYS', 'The area has no keys, so writeObjects cannot find the columns. Fix: put {{key}} in the cells of the area row, name a table, or use writeRows.')
        }
        const keys = this.columnKeys
        const batch = Math.max(1, Math.min(ROWS_BETWEEN_FLUSHES, Math.floor(BATCH_CELLS / Math.max(1, this.width))))
        for (let start = 0; start < objects.length; start += batch) {
            const end = Math.min(start + batch, objects.length)
            const rows: RowInput[] = new Array(end - start)
            for (let index = start; index < end; index++) {
                const object = objects[index]
                const cells: CellInput[] = new Array(this.width)
                for (let column = 0; column < this.width; column++) {
                    const key = keys[column]
                    const value = key === undefined ? undefined : object[key]
                    cells[column] = value === undefined || value === null ? { value: null } : objectCell(value, { key: key as string })
                }
                rows[index - start] = { cells }
            }
            await this.addRows(rows)
        }
    }

    finish(): void {
        this.layout.finish()
        if (this.layout.rowCount === 0 && this.emitted === 0) this.emitEmptyRow()
    }
}

type State = 'open' | 'ended' | 'aborted'

class FillWriter implements TemplateWriter {
    readonly typing: CellTypingOptions
    readonly styles: StyleDeriver
    private readonly output: TemplateOutput
    private readonly archive
    private readonly registry: StreamRegistry = { streams: new Set(), closed: false }
    private readonly areas: AreaFill[] = []
    private readonly maxRows: number
    private readonly log: (message: string) => void
    private readonly values: Record<string, unknown>
    private queue: Promise<unknown> = Promise.resolve()
    private state: State = 'open'
    private started = false
    private run: SheetRun | undefined
    private sheetOut: EntryOutput | undefined
    private finalPlan: RowInsertPlan | undefined
    private nextProgress = 100000

    constructor(private readonly template: XlsxTemplate, private readonly plan: TemplatePlan, sink: ByteSink, private readonly options: TemplateWriterOptions) {
        this.typing = { detectNumbers: options.detectNumbers, dateTimeZone: options.dateTimeZone }
        this.styles = new StyleDeriver(plan)
        this.archive = plan.archive.withInflateBudget(plan.maxUncompressedBytes)
        this.output = new TemplateOutput(sink, options.backgroundCompression === true)
        this.maxRows = Math.min(options.maxRows ?? EXCEL_MAX_ROWS, EXCEL_MAX_ROWS)
        this.log = options.logger ?? (() => {})
        this.values = options.values ?? {}
    }

    get area(): AreaFill {
        return this.areas[0]
    }

    get rowCount(): number {
        const plan = this.plan.area
        return plan.row - 1 + (this.areas[0]?.rowCount ?? 0)
    }

    get remainingRows(): number {
        return this.maxRows - this.rowCount - (this.plan.area.lastRow - this.plan.area.row)
    }

    get pendingLength(): number {
        return this.sheetOut?.pendingLength ?? 0
    }

    assertCanWrite(areaRows: number): void {
        const area = this.plan.area
        const total = area.row - 1 + areaRows + (area.lastRow - area.row)
        if (total > this.maxRows) throw new SheetRowLimitError(this.maxRows, total)
    }

    appendRow(xml: string): void {
        this.sheetOut!.append(xml)
    }

    async flushRows(): Promise<void> {
        const rows = this.areas[0].rowCount
        if (rows >= this.nextProgress) {
            this.log(`Rows written: ${rows}`)
            this.nextProgress += 100000
        }
        await this.sheetOut!.flush(false)
    }

    checkMerges(): void {
        const area = this.areas[0]
        const total = this.mergeTotal(area.extraRows)
        if (total > MAX_MERGES_PER_SHEET) {
            throw new WorkbookLimitError(`The sheet would have ${total} merged cells. The limit is ${MAX_MERGES_PER_SHEET}. Use fewer merges in the area row and in the rows that you write.`)
        }
    }

    private mergeTotal(extra: number): number {
        const area = this.plan.area
        return area.mergeCount - area.merges.length + (extra + 1) * area.merges.length + this.areas[0].merges.length
    }

    writeRows(rows: RowInput[]): Promise<void> {
        return this.guard(async () => {
            await this.start()
            await this.area.addRows(rows)
        })
    }

    writeObjects(objects: readonly Record<string, unknown>[]): Promise<void> {
        return this.guard(async () => {
            await this.start()
            await this.area.addObjects(objects)
        })
    }

    writeChunk(html: HtmlInput): Promise<void> {
        return this.guard(async () => {
            await this.start()
            await this.area.addRows(parseHtmlRows(html))
        })
    }

    end(): Promise<TemplateWriteResult> {
        return this.guard(async () => {
            await this.start()
            const area = this.area
            area.finish()
            const extra = area.extraRows
            const target = this.plan.area
            this.assertCanWrite(Math.max(area.rowCount, 1))
            this.checkMerges()
            const finalPlan = new RowInsertPlan([{ row: target.row, extra }], target.sheetName)
            finalPlan.threeDIncludesTarget = threeDRule(this.plan.sheets, target.sheetName)
            this.finalPlan = finalPlan
            const state = await this.run!.advance()
            if (state !== 'done') throw new TemplateError('NO_AREA', `The sheet "${target.sheetName}" has a second area row. The template changed after it was opened.`)
            await this.sheetOut!.end()
            await this.writeDeferredParts(extra)
            await this.output.finish()
            this.state = 'ended'
            this.template.release(this)
            this.log(`Template filled: ${area.rowCount} rows`)
            return { rows: area.rowCount, sheet: target.sheetName, firstRow: target.row, lastRow: target.row + extra, movedRows: extra > 0 ? target.rowElementsBelow : 0 }
        })
    }

    async abort(error?: Error): Promise<void> {
        if (this.state !== 'open') return
        this.state = 'aborted'
        if (error) this.log(`Fill stopped: ${error.message}`)
        this.registry.closed = true
        for (const stream of Array.from(this.registry.streams)) stream.destroy()
        this.template.release(this)
        await this.output.abort(error)
        if (this.run !== undefined) await this.run.close().catch(() => {})
    }

    private guard<T>(operation: () => Promise<T>): Promise<T> {
        const result = this.queue.then(async () => {
            if (this.state !== 'open') throw new Error('The writer is closed')
            try {
                return await operation()
            } catch (error) {
                await this.abort(error as Error).catch(() => {})
                throw error
            }
        })
        this.queue = result.catch(() => {})
        return result
    }

    private deferredNames(): Set<string> {
        const plan = this.plan
        const names = new Set<string>([plan.contentTypesPart, plan.workbookPart, plan.workbookRelationshipsPart, plan.area.sheetPart])
        if (plan.styles !== undefined) names.add(plan.styles.part)
        if (plan.calcChainPart !== undefined) names.add(plan.calcChainPart)
        for (const part of plan.otherSheetParts.values()) names.add(part)
        for (const sheetIndex of plan.markerSheets.keys()) {
            const part = plan.sheets[sheetIndex].part
            if (part !== undefined) names.add(part)
        }
        for (const key of plan.candidateParts.keys()) {
            const entry = this.archive.find(key)
            if (entry !== undefined) names.add(entry.name)
        }
        const lower = new Set<string>()
        for (const name of names) lower.add(name.toLowerCase())
        return lower
    }

    private async start(): Promise<void> {
        if (this.started) return
        this.started = true
        const plan = this.plan
        const deferred = this.deferredNames()
        const entries = this.archive.entryList()
        for (let index = 0; index < entries.length; index++) {
            if (deferred.has(entries[index].name.toLowerCase())) continue
            await this.output.copyRaw(this.archive, entries[index], this.registry)
        }
        const sheetEntry = this.archive.find(plan.area.sheetPart) as ZipEntry
        this.sheetOut = this.output.beginEntry(sheetEntry.name, true)
        const handler = new SheetFill(this.fillOptions(plan.area.sheetIndex, true))
        this.run = new SheetRun(this.archive, sheetEntry, this.registry, handler, { write: text => this.sheetOut!.write(text) })
        const state = await this.run.advance()
        if (state !== 'area') throw new TemplateError('NO_AREA', `The library did not find the area row in the sheet "${plan.area.sheetName}". The template changed after it was opened.`)
        this.areas.push(new AreaFill(plan.area, this, handler.rowTag === '' ? '<row r="1">' : handler.rowTag))
        await this.sheetOut.flush(true)
    }

    private fillOptions(sheetIndex: number, isTarget: boolean): ConstructorParameters<typeof SheetFill>[0] {
        const plan = this.plan
        const area = plan.area
        const markers = plan.markerSheets.get(sheetIndex)
        let markerMap: Map<number, import('./template-plan').MarkerCell> | undefined
        if (markers !== undefined) {
            markerMap = new Map()
            for (let index = 0; index < markers.length; index++) markerMap.set(markers[index].row * 16385 + markers[index].column, markers[index])
        }
        return {
            isTarget,
            sheetName: plan.sheets[sheetIndex].name,
            areaRow: isTarget ? area.row : undefined,
            areaRowExists: area.rowExists,
            previousRow: area.previousRow,
            getPlan: () => this.finalPlan as RowInsertPlan,
            markers: markerMap,
            markerXml: (marker, row) => this.markerXml(marker.key, marker.style, marker.column, row),
            mergeCount: isTarget ? area.mergeCount : 0,
            templateMerges: isTarget ? area.merges : [],
            addedMergeCount: () => (isTarget ? (this.areas[0].extraRows + 1) * area.merges.length + this.areas[0].merges.length : 0),
            writeAddedMerges: emit => this.writeAddedMerges(emit)
        }
    }

    private markerXml(key: string, style: number, column: number, row: number): string {
        const value = this.values[key]
        let captured: GridCell = { value: null }
        const layout = new TableLayout({ writeRow(cells) { captured = cells[0] }, skipRows() {}, addMerge() {} }, this.typing)
        const input: CellInput = value === null || value === undefined ? { value: null } : objectCell(value, { key })
        if (value instanceof ImageValue || input.image !== undefined) throw new Error('Pictures in the cells of a template are not supported yet.')
        layout.addRow({ cells: [input] })
        return cellXml(`${columnName(column - 1)}${row}`, this.styles.styleFor(style, captured), captured)
    }

    private async writeAddedMerges(emit: (text: string) => Promise<void>): Promise<void> {
        const area = this.plan.area
        const extra = this.areas[0].extraRows
        let piece = ''
        for (let k = 0; k <= extra; k++) {
            const row = area.row + k
            for (let index = 0; index < area.merges.length; index++) {
                const merge = area.merges[index]
                piece += `<mergeCell ref="${columnName(merge.first - 1)}${row}:${columnName(merge.last - 1)}${row}"/>`
            }
            if (piece.length >= MERGE_PIECE_CHARS) {
                await emit(piece)
                piece = ''
            }
        }
        const user = this.areas[0].merges
        for (let index = 0; index < user.length; index++) {
            piece += `<mergeCell ref="${user.reference(index)}"/>`
            if (piece.length >= MERGE_PIECE_CHARS) {
                await emit(piece)
                piece = ''
            }
        }
        if (piece.length > 0) await emit(piece)
    }

    private async writeDeferredParts(extra: number): Promise<void> {
        const plan = this.plan
        const final = this.finalPlan as RowInsertPlan
        const rewrite = async (name: string, handler: Parameters<typeof rewriteXml>[1]): Promise<void> => {
            const entry = this.archive.find(name)
            if (entry === undefined) return
            const out = this.output.beginEntry(entry.name, false)
            const chunks = this.archive.chunks(entry, this.registry)
            try {
                await rewriteXml(chunks, handler, entry.name, bytes => out.writeBytes(bytes))
            } finally {
                await chunks.return(undefined)
            }
            await out.end()
        }
        const copy = async (name: string): Promise<void> => {
            const entry = this.archive.find(name)
            if (entry !== undefined) await this.output.copyRaw(this.archive, entry, this.registry)
        }
        await rewrite(plan.contentTypesPart, contentTypesFix(plan))
        await rewrite(plan.workbookRelationshipsPart, workbookRelationshipsFix())
        await rewrite(plan.workbookPart, workbookFix(final, plan.workbookPart))
        if (plan.styles !== undefined) {
            if (this.styles.xfs.length > 0) await rewrite(plan.styles.part, stylesFix(this.styles.formats, this.styles.xfs, plan.styles.hasNumberFormats))
            else await copy(plan.styles.part)
        }
        const forced = new Set<string>()
        for (const sheetIndex of plan.markerSheets.keys()) {
            const part = plan.sheets[sheetIndex].part
            if (part !== undefined && sheetIndex !== plan.area.sheetIndex) forced.add(part.toLowerCase())
        }
        for (const [key, kind] of plan.candidateParts) {
            const entry = this.archive.find(key)
            if (entry === undefined) continue
            const name = entry.name
            const isForced = forced.delete(key)
            if (extra === 0 && !isForced) {
                await copy(name)
                continue
            }
            if (kind === 'table') await rewrite(name, tableFix(final, plan.targetTables.includes(name), name))
            else if (kind === 'chart') await rewrite(name, chartFix(final, name))
            else if (kind === 'drawing') await rewrite(name, drawingFix(final, plan.area.row))
            else await this.rewriteSheet(name, rewrite)
        }
        for (const key of forced) {
            const entry = this.archive.find(key)
            if (entry !== undefined) await this.rewriteSheet(entry.name, rewrite)
        }
    }

    private async rewriteSheet(name: string, rewrite: (name: string, handler: Parameters<typeof rewriteXml>[1]) => Promise<void>): Promise<void> {
        let index = -1
        for (let position = 0; position < this.plan.sheets.length; position++) {
            const part = this.plan.sheets[position].part
            if (part !== undefined && part.toLowerCase() === name.toLowerCase()) index = position
        }
        await rewrite(name, new SheetFill(this.fillOptions(index, false)))
    }
}

/** A template that was read and checked. One template can make many files. Call `close` when you finish. */
export class XlsxTemplate {
    private readonly writers = new Set<FillWriter>()
    private closed = false

    constructor(private readonly plan: TemplatePlan, private readonly opened: OpenedSource, private readonly registry: StreamRegistry) {}

    get area(): TemplateAreaInfo {
        const area = this.plan.area
        return { sheet: area.sheetName, row: area.row, firstColumn: area.firstColumn, lastColumn: area.lastColumn, keys: area.keys.slice() }
    }

    createWriter(output: string | Writable, options: TemplateWriterOptions = {}): TemplateWriter {
        if (this.closed) throw new XlsxReadError('CLOSED', 'The template is closed')
        const maxRows = options.maxRows
        if (maxRows !== undefined && (!Number.isInteger(maxRows) || maxRows < 1)) throw new TypeError('maxRows must be a whole number of 1 or more')
        const values = options.values ?? {}
        for (const key of this.plan.markerKeys) {
            if (!Object.prototype.hasOwnProperty.call(values, key) || values[key] === undefined) {
                throw new TemplateError('MISSING_VALUE',
                    `The template has a {{${key}}} cell outside the area, and createWriter got no value for it. Fix: pass { values: { ${key}: ... } } to createWriter, or remove the cell from the template.`)
            }
        }
        const sink = typeof output === 'string' ? new FileStreamSink(output) : new WritableSink(output)
        const writer = new FillWriter(this, this.plan, sink, options)
        this.writers.add(writer)
        return writer
    }

    release(writer: FillWriter): void {
        this.writers.delete(writer)
    }

    /** Stops the writers that are open (they fail with `CLOSED`), and removes the temporary copy of a stream source. */
    async close(): Promise<void> {
        if (this.closed) return
        this.closed = true
        const error = new XlsxReadError('CLOSED', 'The template is closed')
        for (const writer of Array.from(this.writers)) await writer.abort(error).catch(() => {})
        this.registry.closed = true
        for (const stream of Array.from(this.registry.streams)) stream.destroy()
        await this.opened.dispose()
    }
}

/**
 * Opens a template (.xlsx or .xltx) and checks it. It reads and checks everything that it can before an output exists, so a bad
 * template fails here. The area is the row of `{{key}}` cells, a table, or a cell that you name.
 */
export async function openTemplate(source: XlsxSource, options: OpenTemplateOptions = {}): Promise<XlsxTemplate> {
    for (const name of ['maxSourceBytes', 'maxUncompressedBytes'] as const) {
        const value = options[name]
        if (value !== undefined && (!Number.isFinite(value) || value < 0)) throw new TypeError(`${name} must be a number of bytes, 0 or more`)
    }
    const opened = await openSource(source, options.maxSourceBytes ?? DEFAULT_MAX_SOURCE_BYTES)
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    try {
        const plan = await buildTemplatePlan(opened, options, registry)
        return new XlsxTemplate(plan, opened, registry)
    } catch (error) {
        registry.closed = true
        await opened.dispose()
        throw error
    }
}
