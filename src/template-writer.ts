import { Writable } from 'stream'
import { ByteSink, WritableSink } from './byte-sink'
import { mentionLeftover, openFileOutput } from './file-output'
import { CellTypingOptions } from './cell-values'
import { CompiledFormula, compileFormula, shiftFormula } from './formula-references'
import { parseHtmlRows } from './html-rows'
import { HtmlRichText, htmlRichText } from './html-runs'
import { HtmlInput } from './html-template'
import { Budget, budgetOf } from './limits'
import { MergeList, MAX_MERGES_PER_SHEET } from './merge-list'
import { ImageValue } from './object-values'
import { CommentValue } from './comments'
import { RichTextValue, RunFont, assertRichTextOption, cellRunFont, richCellXml } from './rich-text'
import { TemplateError } from './template-error'
import { OpenTemplateOptions, analyzeAreas, splitAreaKey, areaSignature, buildTemplateBase, checkActiveContent, deriveAreas, singleMarkers } from './template-open'
import { HiddenNames, PlanArea, PlanSet, sheetMentionKeys } from './template-plan-set'
import { EntryOutput, TemplateOutput } from './template-output'
import { derivedXfXml, chartFix, contentTypesFix, drawingFix, stylesFix, tableFix, workbookFix, workbookRelationshipsFix } from './template-parts'
import { AreaChoice, AreaSheetPlan, DEFAULT_AREA_NAME, DEFAULT_MAX_UNCOMPRESSED_BYTES, MAX_TEMPLATE_CELLXFS, DEFAULT_MAX_SOURCE_BYTES, MarkerCell, TemplateAreaPlan, TemplateBase, TemplatePlan, TemplateRowCell } from './template-plan'
import { RowTagParts, SheetFill, SheetFillArea, SheetFillOptions, SheetRun } from './template-sheet-fill'
import { CellInput, RowInput, TableLayout } from './table-layout'
import { WorkbookLimitError } from './workbook-limits'
import { CellTags, EXCEL_MAX_ROWS, GridCell, SheetRowLimitError, cellTags, cellXml, prefixedCellXml } from './workbook-writer'
import { absolutePath } from './absolute-path'
import { isSameFile } from './same-file'
import { OpenedSource, openSource } from './workbook-source'
import { openOutput } from './open-output'
import { TEMPLATE_WRITER_OPTIONS, assertOptions } from './option-names'
import { checkOutputPassword, checkPassword } from './password-rules'
import { XlsxSource } from './xlsx-reader'
import { assertCellWithoutValue, assertRow } from './cell-input'
import { objectCell } from './xlsx-writer'
import { XlsxReadError } from './xlsx-read-error'
import { XlsxTemplate as PublicTemplate } from './xlsx-template'
import { StreamRegistry, ZipArchive, ZipEntry } from './zip-reader'
import { prefixElements, rewriteXml } from './xml-rewriter'
import { columnName, escapeXml } from './xml'

const KEEP = '\u0001keep\u0001'
const DATE_FORMAT = 'yyyy-mm-dd'
const DATETIME_FORMAT = 'yyyy-mm-dd hh:mm:ss'
const MAX_LISTED_KEYS = 10
const MAX_LISTED_AREA_KEYS = 20
const ROWS_BETWEEN_FLUSHES = 256
const BATCH_CELLS = 65536
const MERGE_PIECE_CHARS = 65536
const MAX_CACHED_PLANS = 8

export interface TemplateWriterOptions extends CellTypingOptions {
    /** The values of the `{{key}}` cells that are not in the area, by key. */
    values?: Record<string, unknown>
    /** Compress the target sheet in a zlib stream, off the main thread. The default is `false`. */
    backgroundCompression?: boolean
    /** The most rows in the target sheet. The default and the maximum is 1,048,576. */
    maxRows?: number
    /**
     * A limit for the cells that the writer makes from HTML input (`writeChunk`), with the cells that `colspan`, `rowspan` and the
     * padding add, over all areas and sheets. It does not count the rows of `writeRows` and `writeObjects`.
     * Past the limit, the writer throws a `WorkbookLimitError` with the code `LIMIT`, and an existing output file does not change. The default is 500,000,000. `Infinity` sets no limit.
     */
    maxHtmlCells?: number
    /**
     * `true`: inline tags such as `<b>` and `<span style="color:red">` in a cell of HTML input give parts of the text their own format.
     * The default is `false`.
     */
    richText?: boolean
    /** A function that receives progress messages. */
    logger?: (message: string) => void
    /**
     * The password to open the new file, 1 to 255 UTF-16 units. `undefined` makes a file without a password, also when the template
     * has one. A file with a password needs a temporary file in the temporary folder of the system.
     */
    password?: string
}

export interface TemplateAreaInfo {
    /** The area name. A plain `{{key}}` row is the area `default`. */
    name: string
    sheet: string
    row: number
    firstColumn: number
    lastColumn: number
    keys: string[]
}

/** A `{{key}}` cell of the template. The list of markers never depends on the values. */
export interface TemplateMarkerInfo {
    /** The text between the braces, for example `customer` or `items.price`. This is the key to give in `values`. */
    key: string
    /** The part of the key before the first dot (for `items.price`, `items`), or `null` for a key without a dot. Only `createWriter` decides whether the cell is a single value or a cell of an area. */
    area: string | null
    sheet: string
    /** The cell in A1 style, for example `B2`. */
    cell: string
}

export interface TemplateAreaResult {
    name: string
    sheet: string
    /** The number of rows that you wrote in the area. */
    rows: number
    /** The first and the last row of the area in the file. */
    firstRow: number
    lastRow: number
}

export interface TemplateWriteResult {
    /** The number of rows that you wrote in the first area. */
    rows: number
    sheet: string
    firstRow: number
    lastRow: number
    /** The number of rows below the areas that moved down. */
    movedRows: number
    /** The result of each area, in the order of the sheets. */
    areas: TemplateAreaResult[]
}

/** The writer of one area of a template that has several areas. Fill the areas in the order of the sheets. */
export interface TemplateAreaWriter {
    writeRows(rows: RowInput[]): Promise<void>
    writeObjects(objects: readonly Record<string, unknown>[]): Promise<void>
    writeChunk(html: HtmlInput): Promise<void>
}

/** Writes rows into the area of a template and completes the file. */
export interface TemplateWriter {
    /** The writer of the area with this name. It throws `NO_AREA` for an unknown name. */
    area(name: string): TemplateAreaWriter
    /** The names of the areas, in the order of the sheets. */
    readonly areaNames: string[]
    /** Writes to the only area. A template with more than one area throws `BAD_AREA`: use `area(name)`. */
    writeRows(rows: RowInput[]): Promise<void>
    writeObjects(objects: readonly Record<string, unknown>[]): Promise<void>
    writeChunk(html: HtmlInput): Promise<void>
    end(): Promise<TemplateWriteResult>
    abort(error?: Error): Promise<void>
    /** The number of rows in the target sheet up to the last row that you wrote. */
    readonly rowCount: number
    /** The number of rows that the target sheet can still hold. It is exact after the first write. Before that, it is `maxRows` when the areas are not known yet. */
    readonly remainingRows: number
}

class StyleDeriver {
    private readonly indexes = new Map<string, number>()
    private readonly formatIds = new Map<string, number>()
    readonly xfs: string[] = []
    readonly formats: { id: number, code: string }[] = []

    private readonly runFonts = new Map<number, RunFont>()

    constructor(private readonly plan: TemplatePlan) {}

    /** The font of a cell style of the template. */
    runFont(style: number): RunFont {
        let font = this.runFonts.get(style)
        if (font === undefined) {
            const styles = this.plan.styles
            const attributes = styles?.rawXf.get(style)?.attributes
            let fontId = 0
            for (let index = 0; attributes !== undefined && index < attributes.length; index++) {
                if (attributes[index][0] === 'fontId') fontId = Number(attributes[index][1])
            }
            font = styles?.fonts[fontId] ?? cellRunFont(undefined)
            this.runFonts.set(style, font)
        }
        return font
    }

    derive(base: number, formatCode: string): number {
        const styles = this.plan.styles
        if (styles === undefined) return base
        const key = `${base}|${formatCode}`
        const known = this.indexes.get(key)
        if (known !== undefined) return known
        const raw = styles.rawXf.get(base)
        if (raw === undefined) return base
        if (styles.cellXfCount + this.xfs.length >= MAX_TEMPLATE_CELLXFS) {
            throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_TEMPLATE_CELLXFS} different cell styles. Excel cannot open it. Use fewer different date columns in the template.`)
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

/** A plain `{{key}}` row next to named areas can be a single value. The values of `createWriter` decide it, so the check waits for them. */
function hasPlainAreaNextToNamedAreas(choices: readonly AreaChoice[]): boolean {
    let plain = false
    let named = false
    for (let index = 0; index < choices.length; index++) {
        if (choices[index].kind !== 'markers') continue
        if (choices[index].name === DEFAULT_AREA_NAME) plain = true
        else named = true
    }
    return plain && named
}

/**
 * Finds the property of a row object for each column key. An exact name comes first. A table area also accepts a name that differs only in case
 * when one column of the area has that name. The lookup remembers the name that matched, so a row costs one property test for each column.
 */
class KeyLookup {
    private readonly unique: boolean[]
    private readonly remembered: (string | undefined)[]

    constructor(keys: readonly (string | undefined)[], private readonly caseFree: boolean, width: number) {
        this.unique = new Array(width).fill(false)
        this.remembered = new Array(width)
        if (!caseFree) return
        const spellings = new Map<string, Set<string>>()
        for (let column = 0; column < width; column++) {
            const key = keys[column]
            if (key === undefined) continue
            const lower = key.toLowerCase()
            const set = spellings.get(lower)
            if (set === undefined) spellings.set(lower, new Set([key]))
            else set.add(key)
        }
        for (let column = 0; column < width; column++) {
            const key = keys[column]
            if (key !== undefined) this.unique[column] = (spellings.get(key.toLowerCase()) as Set<string>).size === 1
        }
    }

    sourceKey(object: Record<string, unknown>, key: string, column: number): string | undefined {
        if (Object.prototype.hasOwnProperty.call(object, key)) return key
        if (!this.caseFree || !this.unique[column]) return undefined
        const last = this.remembered[column]
        if (last !== undefined && Object.prototype.hasOwnProperty.call(object, last)) return last
        const lower = key.toLowerCase()
        const names = Object.keys(object)
        for (let index = 0; index < names.length; index++) {
            if (names[index].toLowerCase() === lower) {
                this.remembered[column] = names[index]
                return names[index]
            }
        }
        return undefined
    }
}

/** The rows of one area. Each area keeps its own layout, merges and row count, so that several areas can share one writer. */
class AreaFill {
    readonly layout: TableLayout
    readonly merges = new MergeList()
    private readonly prefix: string
    private readonly suffix: string
    private readonly rowName: string
    private readonly tags: CellTags
    private readonly prefixed: boolean
    private readonly runPrefix: string
    private readonly bodies: (string | undefined)[]
    private readonly columnKeys: (string | undefined)[]
    private readonly keyLookup: KeyLookup
    private readonly formulas: (CompiledFormula | undefined)[]
    private readonly width: number
    readonly rowOffset: number
    private emitted = 0
    finished = false

    constructor(
        readonly plan: TemplateAreaPlan, readonly index: number, private readonly owner: FillWriter, rowTag: RowTagParts
    ) {
        this.width = plan.lastColumn - plan.firstColumn + 1
        this.rowOffset = owner.planSet.offsetOf(index)
        this.prefix = rowTag.prefix
        this.suffix = rowTag.suffix
        this.rowName = rowTag.name
        this.tags = cellTags(rowTag.childPrefix)
        this.prefixed = rowTag.childPrefix !== ''
        this.runPrefix = this.prefixed ? `${rowTag.childPrefix}:` : ''
        this.bodies = plan.cells.map(cell => cell.body === undefined ? undefined : prefixElements(cell.body, rowTag.childPrefix))
        this.columnKeys = new Array(this.width)
        for (const [key, slots] of plan.keySlots) {
            for (let position = 0; position < slots.length; position++) {
                const cell = plan.cells[slots[position]]
                if (cell.column >= plan.firstColumn && cell.column <= plan.lastColumn) this.columnKeys[cell.column - plan.firstColumn] = key
            }
        }
        this.keyLookup = new KeyLookup(this.columnKeys, plan.kind === 'table', this.width)
        this.formulas = new Array(plan.cells.length)
        for (let position = 0; position < plan.cells.length; position++) {
            const cell = plan.cells[position]
            if (cell.kind !== 'formula') continue
            const where = `cell ${columnName(cell.column - 1)}${plan.row} on the sheet "${plan.sheetName}"`
            const moved = owner.planSet.move((cell.formula as CompiledFormula).text, plan.sheetIndex, where, index, true)
            this.formulas[position] = moved === (cell.formula as CompiledFormula).text ? cell.formula : compileFormula(moved)
        }
        const self = this
        this.layout = new TableLayout({
            writeRow(cells) { self.emitRow(cells) },
            skipRows(count) { self.owner.assertCanWrite(self.index, self.layout.rowCount + count) },
            addMerge(firstRow, firstColumn, lastRow, lastColumn) {
                const base = self.plan.row - 1 + self.rowOffset
                self.merges.add(base + firstRow, self.plan.firstColumn - 1 + firstColumn, base + lastRow, self.plan.firstColumn - 1 + lastColumn)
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
            throw new TemplateError('TOO_MANY_CELLS', `The row has ${cells.length} cells, but the area has ${this.width} columns (${columnName(this.plan.firstColumn - 1)} to ${columnName(this.plan.lastColumn - 1)}).`)
        }
        const index = this.layout.rowCount
        this.owner.assertCanWrite(this.index, index + 1)
        this.owner.appendRow(this.buildRow(index, cells))
    }

    private emitEmptyRow(): void {
        this.owner.appendRow(this.buildRow(0, []))
        this.emitted++
    }

    private buildRow(index: number, cells: GridCell[]): string {
        const plan = this.plan
        const rowNumber = plan.row + this.rowOffset + index
        let xml = ''
        const templateCells = plan.cells
        for (let position = 0; position < templateCells.length; position++) {
            const template = templateCells[position]
            const reference = columnName(template.column - 1) + rowNumber
            const given = template.column >= plan.firstColumn && template.column <= plan.lastColumn ? cells[template.column - plan.firstColumn] : undefined
            if (isKeep(given)) xml += this.templateCellXml(template, position, reference, index)
            else xml += this.cellXml(reference, template.style, given as GridCell)
        }
        return `${this.prefix}${rowNumber}${this.suffix}${xml}</${this.rowName}>`
    }

    private cellXml(reference: string, templateStyle: number, cell: GridCell): string {
        const styles = this.owner.styles
        const style = styles.styleFor(templateStyle, cell)
        const runs = cell.extra?.runs
        if (runs !== undefined) return richCellXml(reference, style, cell.value as string, runs, styles.runFont(templateStyle), this.runPrefix)
        return this.prefixed ? prefixedCellXml(reference, style, cell, this.tags) : cellXml(reference, style, cell)
    }

    private templateCellXml(template: TemplateRowCell, position: number, reference: string, index: number): string {
        switch (template.kind) {
            case 'formula': {
                const text = shiftFormula(this.formulas[position] as CompiledFormula, index, 0)
                const array = template.arrayCell === true ? ` t="array" ref="${reference}"` : ''
                return `${this.tags.c} r="${reference}" s="${template.style}">${this.tags.f}${array}>${escapeXml(text)}${this.tags.fEnd}${this.tags.cEnd}`
            }
            case 'constant':
                return `${this.tags.c} r="${reference}" s="${template.style}"${template.attributes}>${this.bodies[position]}${this.tags.cEnd}`
            default:
                return `${this.tags.c} r="${reference}" s="${template.style}"/>`
        }
    }

    private prepare(row: RowInput): RowInput {
        const rowIndex = this.layout.rowCount
        assertRow(row, rowIndex + 1)
        if (row.header === true) {
            throw new TemplateError('UNSUPPORTED_FEATURE', 'A template has no header rows to write. The header is in the template. Remove the header row or th cells.')
        }
        const cells = row.cells
        let copy: CellInput[] | undefined
        for (let index = 0; index < cells.length; index++) {
            const cell = cells[index]
            if (cell?.value === undefined) assertCellWithoutValue(cell, rowIndex, index)
            if (cell.image !== undefined || cell.value instanceof ImageValue) throw new TemplateError('UNSUPPORTED_FEATURE', 'Pictures in the rows of a template are not supported yet.')
            if (cell.value instanceof CommentValue) throw new TemplateError('UNSUPPORTED_FEATURE', 'Comments in the rows of a template are not supported yet.')
            const empty = cell.value === null || cell.value === undefined || cell.value === '' || (cell.value instanceof RichTextValue && cell.value.text === '')
            if (empty && cell.formula === undefined && cell.link === undefined) {
                if (copy === undefined) copy = cells.slice()
                copy[index] = { ...cell, value: KEEP, type: 'text' }
            }
        }
        return copy === undefined ? row : { ...row, cells: copy }
    }

    async addRows(rows: readonly RowInput[], budget?: Budget): Promise<void> {
        const owner = this.owner
        let sinceFlush = 0
        for (let index = 0; index < rows.length; index++) {
            this.layout.addRow(this.prepare(rows[index]), budget)
            if (++sinceFlush === ROWS_BETWEEN_FLUSHES || owner.pendingLength >= BATCH_CELLS) {
                sinceFlush = 0
                await owner.flushRows()
            }
        }
        owner.checkMerges(this.plan.sheetIndex)
        await owner.flushRows()
    }

    async addObjects(objects: readonly Record<string, unknown>[]): Promise<void> {
        if (!this.plan.hasKeys) {
            throw new TemplateError('NO_KEYS', 'The area has no keys, so writeObjects cannot find the columns. Fix: put {{key}} in the cells of the area row, name a table, or use writeRows.')
        }
        const keys = this.columnKeys
        const lookup = this.keyLookup
        const batch = Math.max(1, Math.min(ROWS_BETWEEN_FLUSHES, Math.floor(BATCH_CELLS / Math.max(1, this.width))))
        for (let start = 0; start < objects.length; start += batch) {
            const end = Math.min(start + batch, objects.length)
            const rows: RowInput[] = new Array(end - start)
            for (let index = start; index < end; index++) {
                const object = objects[index]
                const cells: CellInput[] = new Array(this.width)
                let matched = false
                for (let column = 0; column < this.width; column++) {
                    const key = keys[column]
                    const source = key === undefined ? undefined : lookup.sourceKey(object, key, column)
                    if (source !== undefined) matched = true
                    const value = source === undefined ? undefined : object[source]
                    cells[column] = value === undefined || value === null ? { value: null } : objectCell(value, { key: key as string })
                }
                if (!matched) this.checkKnownKeys(object)
                rows[index - start] = { cells }
            }
            await this.addRows(rows)
        }
    }

    private checkKnownKeys(object: Record<string, unknown>): void {
        const objectKeys = Object.keys(object)
        if (objectKeys.length === 0) return
        const shown = objectKeys.slice(0, MAX_LISTED_KEYS).join(', ')
        const areaKeys = this.plan.keys.slice(0, MAX_LISTED_AREA_KEYS).join(', ')
        throw new TemplateError('UNKNOWN_KEYS',
            `The object has the keys ${shown}${objectKeys.length > MAX_LISTED_KEYS ? ` and ${objectKeys.length - MAX_LISTED_KEYS} more` : ''}, and none of them is a key of the area "${this.plan.name}". ` +
            `The keys of the area are ${areaKeys}${this.plan.keys.length > MAX_LISTED_AREA_KEYS ? ` and ${this.plan.keys.length - MAX_LISTED_AREA_KEYS} more` : ''}. ` +
            'Fix: use the key names of the area' + (this.plan.kind === 'table' ? ' (a table area also accepts a name that differs only in upper and lower case, when one column has it)' : '') + '.')
    }

    finish(): void {
        this.layout.finish()
        if (this.layout.rowCount === 0 && this.emitted === 0) this.emitEmptyRow()
        this.finished = true
    }
}

type State = 'open' | 'ended' | 'aborted'

class AreaHandle implements TemplateAreaWriter {
    constructor(private readonly owner: FillWriter, private readonly index: number) {}

    writeRows(rows: RowInput[]): Promise<void> {
        return this.owner.writeToArea(this.index, fill => fill.addRows(rows))
    }

    writeObjects(objects: readonly Record<string, unknown>[]): Promise<void> {
        return this.owner.writeToArea(this.index, fill => fill.addObjects(objects))
    }

    writeChunk(html: HtmlInput): Promise<void> {
        return this.owner.writeToArea(this.index, fill => fill.addRows(this.owner.htmlRows(html), this.owner.htmlBudget))
    }
}

class FillWriter implements TemplateWriter {
    readonly typing: CellTypingOptions
    styles!: StyleDeriver
    planSet!: PlanSet
    private plan!: TemplatePlan
    private startedOutput: TemplateOutput | undefined
    private knownPlan: TemplatePlan | undefined
    private closeReason: Error | undefined
    private readonly htmlRichText: HtmlRichText | undefined
    private archive!: ZipArchive
    private readonly registry: StreamRegistry = { streams: new Set(), closed: false }
    private fills: (AreaFill | undefined)[] = []
    private handles: AreaHandle[] = []
    private current = -1
    private readonly maxRows: number
    private readonly log: (message: string) => void
    /** It listens from the start, because the stream can fail before the first write. */
    private readonly streamSink: WritableSink | undefined
    private readonly values: Record<string, unknown>
    private queue: Promise<unknown> = Promise.resolve()
    private state: State = 'open'
    private started = false
    private stopping: Promise<void> | undefined
    private run: SheetRun | undefined
    private openSheet = -1
    private sheetOut: EntryOutput | undefined
    private nextProgress = 100000
    private written = 0

    constructor(
        private readonly template: XlsxTemplate, private readonly planPromise: Promise<TemplatePlan>, private readonly names: string[], private readonly target: string | Writable,
        private readonly options: TemplateWriterOptions, resolvedPlan: TemplatePlan | undefined, readonly htmlBudget: Budget | undefined,
        private readonly openSink: (open: () => ByteSink) => ByteSink
    ) {
        this.knownPlan = resolvedPlan
        this.typing = { detectNumbers: options.detectNumbers, dateTimeZone: options.dateTimeZone }
        this.maxRows = Math.min(options.maxRows ?? EXCEL_MAX_ROWS, EXCEL_MAX_ROWS)
        this.log = options.logger ?? (() => {})
        this.streamSink = typeof target === 'string' ? undefined : new WritableSink(target)
        this.htmlRichText = htmlRichText(options.richText, this.log)
        this.values = options.values ?? {}
        this.planPromise.then(plan => { this.knownPlan = plan }, () => {})
        for (let index = 0; index < names.length; index++) this.handles.push(new AreaHandle(this, index))
    }

    get rowCount(): number {
        const plan = this.plan ?? this.knownPlan
        if (plan === undefined) return 0
        const index = Math.max(this.current, 0)
        const fill = this.fills[index]
        return plan.areas[index].row - 1 + (fill === undefined ? 0 : fill.rowOffset + fill.rowCount)
    }

    get remainingRows(): number {
        const plan = this.plan ?? this.knownPlan
        if (plan === undefined) return this.maxRows
        const index = Math.max(this.current, 0)
        const area = plan.areas[index]
        const sheet = this.areaSheetOf(area.sheetIndex, plan)
        return this.maxRows - this.rowCount - (sheet.lastRow - area.row)
    }

    private get output(): TemplateOutput {
        return this.startedOutput as TemplateOutput
    }

    get pendingLength(): number {
        return this.sheetOut?.pendingLength ?? 0
    }

    private areaSheetOf(sheetIndex: number, plan: TemplatePlan = this.plan): AreaSheetPlan {
        for (let index = 0; index < plan.areaSheets.length; index++) if (plan.areaSheets[index].sheetIndex === sheetIndex) return plan.areaSheets[index]
        throw new Error('The sheet has no area')
    }

    assertCanWrite(areaIndex: number, areaRows: number): void {
        const area = this.plan.areas[areaIndex]
        const sheet = this.areaSheetOf(area.sheetIndex)
        const total = sheet.lastRow + this.planSet.extraRowsOnSheet(area.sheetIndex) + Math.max(areaRows, 1) - 1
        if (total > this.maxRows) throw new SheetRowLimitError(this.maxRows, total)
    }

    appendRow(xml: string): void {
        this.written++
        this.sheetOut!.append(xml)
    }

    async flushRows(): Promise<void> {
        if (this.written >= this.nextProgress) {
            this.log(`Rows written: ${this.written}`)
            this.nextProgress += 100000
        }
        await this.sheetOut!.flush(false)
    }

    checkMerges(sheetIndex: number): void {
        const total = this.mergeTotal(this.areaSheetOf(sheetIndex))
        if (total > MAX_MERGES_PER_SHEET) {
            throw new WorkbookLimitError(`The sheet would have ${total} merged cells. The limit is ${MAX_MERGES_PER_SHEET}. Use fewer merges in the area row and in the rows that you write.`)
        }
    }

    private mergeTotal(sheet: AreaSheetPlan): number {
        let total = sheet.mergeCount
        for (let position = 0; position < sheet.areas.length; position++) {
            const index = sheet.areas[position]
            const area = this.plan.areas[index]
            const fill = this.fills[index]
            total += (fill === undefined ? 0 : fill.extraRows) * area.merges.length + (fill === undefined ? 0 : fill.merges.length)
        }
        return total
    }

    private addedMerges(sheet: AreaSheetPlan): number {
        let total = 0
        for (let position = 0; position < sheet.areas.length; position++) {
            const index = sheet.areas[position]
            const fill = this.fills[index]
            if (fill === undefined) continue
            total += (fill.extraRows + 1) * this.plan.areas[index].merges.length + fill.merges.length
        }
        return total
    }

    private requireSingleArea(): number {
        const areas = this.plan.areas
        if (areas.length !== 1) {
            const names: string[] = []
            for (let index = 0; index < areas.length; index++) names.push(areas[index].name)
            throw new TemplateError('BAD_AREA', `The template has ${areas.length} areas (${names.join(', ')}). Fix: use writer.area(name).writeRows(...), writeObjects or writeChunk.`)
        }
        return 0
    }

    area(name: string): TemplateAreaWriter {
        for (let index = 0; index < this.names.length; index++) {
            if (this.names[index] === name) return this.handles[index]
        }
        throw new TemplateError('NO_AREA', `The template has no area named "${name}". The areas are: ${this.names.join(', ')}.`)
    }

    get areaNames(): string[] {
        return this.names.slice()
    }

    htmlRows(html: HtmlInput): RowInput[] {
        return parseHtmlRows(html, false, this.htmlRichText)
    }

    writeToArea(index: number, operation: (fill: AreaFill) => Promise<void>): Promise<void> {
        return this.guard(async () => {
            await this.activate(index)
            await operation(this.fills[index] as AreaFill)
        })
    }

    writeRows(rows: RowInput[]): Promise<void> {
        return this.guard(async () => {
            await this.ensureStarted()
            const index = this.requireSingleArea()
            await this.activate(index)
            await (this.fills[index] as AreaFill).addRows(rows)
        })
    }

    writeObjects(objects: readonly Record<string, unknown>[]): Promise<void> {
        return this.guard(async () => {
            await this.ensureStarted()
            const index = this.requireSingleArea()
            await this.activate(index)
            await (this.fills[index] as AreaFill).addObjects(objects)
        })
    }

    writeChunk(html: HtmlInput): Promise<void> {
        return this.guard(async () => {
            await this.ensureStarted()
            const index = this.requireSingleArea()
            await this.activate(index)
            await (this.fills[index] as AreaFill).addRows(this.htmlRows(html), this.htmlBudget)
        })
    }

    end(): Promise<TemplateWriteResult> {
        return this.guard(async () => {
            await this.ensureStarted()
            const plan = this.plan
            await this.activate(plan.areas.length - 1)
            this.finishArea(this.current)
            await this.completeSheet()
            await this.writeDeferredParts()
            await this.output.finish()
            this.state = 'ended'
            this.template.release(this)
            const result = this.result()
            this.logAfterResult(`Template filled: ${result.rows} rows`)
            return result
        })
    }

    private result(): TemplateWriteResult {
        const plan = this.plan
        const areas: TemplateAreaResult[] = []
        for (let index = 0; index < plan.areas.length; index++) {
            const area = plan.areas[index]
            const fill = this.fills[index] as AreaFill
            const firstRow = area.row + fill.rowOffset
            areas.push({ name: area.name, sheet: area.sheetName, rows: fill.rowCount, firstRow, lastRow: firstRow + fill.extraRows })
        }
        let movedRows = 0
        for (let position = 0; position < plan.areaSheets.length; position++) {
            const sheet = plan.areaSheets[position]
            for (let item = 0; item < sheet.areas.length; item++) {
                const fill = this.fills[sheet.areas[item]] as AreaFill
                if (fill.extraRows === 0) continue
                let laterRows = 0
                for (let later = item + 1; later < sheet.areas.length; later++) if (plan.areas[sheet.areas[later]].rowExists) laterRows++
                movedRows += Math.max(0, plan.areas[sheet.areas[item]].rowsBelow - laterRows)
                break
            }
        }
        const first = areas[0]
        return { rows: first.rows, sheet: first.sheet, firstRow: first.firstRow, lastRow: first.lastRow, movedRows, areas }
    }

    abort(error?: Error): Promise<void> {
        if (this.stopping !== undefined) return this.stopping
        const stopped = this.stop(error)
        if (typeof this.target === 'string') this.stopping = stopped.catch(() => {})
        return stopped
    }

    private async stop(error?: Error): Promise<void> {
        if (this.state !== 'open') return
        this.state = 'aborted'
        this.closeReason = error
        if (error) this.logAfterResult(`Fill stopped: ${error.message}`)
        this.registry.closed = true
        for (const stream of Array.from(this.registry.streams)) stream.destroy()
        this.template.release(this)
        if (this.startedOutput !== undefined) await this.startedOutput.abort(error)
        else await this.streamSink?.abort(error)
        if (this.run !== undefined) await this.run.close().catch(() => {})
    }

    /** The result is already certain here, so an error of the logger changes nothing. */
    private logAfterResult(message: string): void {
        try {
            this.log(message)
        } catch {}
    }

    private closedError(): Error {
        const reason = this.closeReason
        if (reason instanceof XlsxReadError && reason.code === 'CLOSED') return reason
        return new XlsxReadError('CLOSED', reason === undefined ? 'The writer is closed' : `The writer is closed: ${reason.message}`, reason)
    }

    private guard<T>(operation: () => Promise<T>): Promise<T> {
        const result = this.queue.then(async () => {
            if (this.state !== 'open') throw this.closedError()
            try {
                return await operation()
            } catch (error) {
                await this.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
                throw error
            }
        })
        this.queue = result.catch(() => {})
        return result
    }

    private deferredNames(): Set<string> {
        const plan = this.plan
        const names = new Set<string>([plan.contentTypesPart, plan.workbookPart, plan.workbookRelationshipsPart])
        for (let index = 0; index < plan.areaSheets.length; index++) names.add(plan.areaSheets[index].part)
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

    private async ensureStarted(): Promise<void> {
        if (this.started) return
        this.started = true
        const plan = await this.planPromise
        if (this.state !== 'open') throw this.closedError()
        this.plan = plan
        this.template.assertNotTemplateFile(this.target)
        const target = this.target
        const sink = this.openSink(() => typeof target === 'string' ? openFileOutput(target) : this.streamSink as WritableSink)
        this.startedOutput = new TemplateOutput(sink, this.options.backgroundCompression === true)
        this.styles = new StyleDeriver(plan)
        this.archive = plan.archive.withInflateBudget(plan.maxUncompressedBytes)
        const references: PlanArea[] = []
        for (let index = 0; index < plan.areas.length; index++) references.push({ sheetIndex: plan.areas[index].sheetIndex, row: plan.areas[index].row })
        this.planSet = new PlanSet(references, plan.sheets, new HiddenNames(plan.firstHiddenName))
        const deferred = this.deferredNames()
        const entries = this.archive.entryList()
        for (let index = 0; index < entries.length; index++) {
            if (deferred.has(entries[index].name.toLowerCase())) continue
            await this.output.copyRaw(this.archive, entries[index], this.registry)
        }
    }

    /** Makes the area the open one. It completes the areas before it (an area without rows gets one empty template row), in sheet order. */
    private async activate(index: number): Promise<void> {
        await this.ensureStarted()
        if (index < this.current) {
            const plan = this.plan
            throw new TemplateError('AREA_ORDER',
                `The area "${plan.areas[index].name}" comes before the area "${plan.areas[this.current].name}", and you already wrote to the later area. ` +
                'Fix: fill the areas in the order of the sheets (the tab order, then from the top to the bottom of each sheet).')
        }
        if (index === this.current) return
        if (this.current >= 0) this.finishArea(this.current)
        for (let next = this.current + 1; next <= index; next++) {
            await this.openArea(next)
            this.current = next
            if (next < index) this.finishArea(next)
        }
    }

    private async openArea(index: number): Promise<void> {
        const plan = this.plan
        const area = plan.areas[index]
        if (this.run === undefined || this.openSheet !== area.sheetIndex) {
            await this.completeSheet()
            const entry = this.archive.find(area.sheetPart) as ZipEntry
            this.sheetOut = this.output.beginEntry(entry.name, true)
            const handler = new SheetFill(this.fillOptions(area.sheetIndex))
            this.run = new SheetRun(this.archive, entry, this.registry, handler, { write: text => this.sheetOut!.write(text) })
            this.openSheet = area.sheetIndex
        }
        const state = await this.run.advance()
        if (state !== 'area') throw new TemplateError('NO_AREA', `The library did not find the area row ${area.row} in the sheet "${area.sheetName}". The template changed after it was opened.`)
        this.fills[index] = new AreaFill(area, index, this, this.run.rowTag)
        await this.sheetOut!.flush(true)
    }

    private finishArea(index: number): void {
        const fill = this.fills[index] as AreaFill
        if (fill.finished) return
        fill.finish()
        const area = this.plan.areas[index]
        this.assertCanWrite(index, Math.max(fill.rowCount, 1))
        this.checkMerges(area.sheetIndex)
        this.planSet.setExtra(index, fill.extraRows)
    }

    private async completeSheet(): Promise<void> {
        if (this.run === undefined) return
        const state = await this.run.advance()
        if (state !== 'done') throw new TemplateError('NO_AREA', 'The sheet has a second area row. The template changed after it was opened.')
        await this.sheetOut!.end()
        this.run = undefined
        this.sheetOut = undefined
        this.openSheet = -1
    }

    private fillOptions(sheetIndex: number): SheetFillOptions {
        const plan = this.plan
        const areaSheet = plan.areaSheets.find(sheet => sheet.sheetIndex === sheetIndex)
        const markers = plan.markerSheets.get(sheetIndex)
        let markerMap: Map<number, MarkerCell> | undefined
        if (markers !== undefined) {
            markerMap = new Map()
            for (let index = 0; index < markers.length; index++) markerMap.set(markers[index].row * 16385 + markers[index].column, markers[index])
        }
        const areas: SheetFillArea[] = []
        let templateMergeCount = 0
        for (let position = 0; areaSheet !== undefined && position < areaSheet.areas.length; position++) {
            const area = plan.areas[areaSheet.areas[position]]
            areas.push({ row: area.row, exists: area.rowExists, previousRow: area.previousRow, sharedMasters: area.sharedMasters })
            templateMergeCount += area.merges.length
        }
        return {
            sheetName: plan.sheets[sheetIndex].shownName,
            areas,
            getPlan: () => this.planSet.planOf(sheetIndex),
            moveFormula: (text, where, rule) => this.planSet.move(text, sheetIndex, where, -1, false, rule === true),
            maxExpandedChars: plan.maxUncompressedBytes ?? DEFAULT_MAX_UNCOMPRESSED_BYTES,
            farMerges: areaSheet === undefined ? [] : areaSheet.farMerges,
            farValidations: areaSheet === undefined ? [] : areaSheet.farValidations,
            hyperlinkCount: areaSheet === undefined ? 0 : areaSheet.hyperlinkCount,
            hyperlinkRanges: areaSheet === undefined ? [] : areaSheet.hyperlinkRanges,
            markers: markerMap,
            markerXml: (marker, row) => this.markerXml(marker.key, marker.style, marker.column, row),
            mergeCount: areaSheet === undefined ? 0 : areaSheet.mergeCount,
            templateMergeCount,
            addedMergeCount: () => (areaSheet === undefined ? 0 : this.addedMerges(areaSheet)),
            writeAddedMerges: emit => this.writeAddedMerges(areaSheet, emit)
        }
    }

    private markerXml(key: string, style: number, column: number, row: number): string {
        const value = Object.prototype.hasOwnProperty.call(this.values, key) ? this.values[key] : undefined
        let captured: GridCell = { value: null }
        const layout = new TableLayout({ writeRow(cells) { captured = cells[0] }, skipRows() {}, addMerge() {} }, this.typing)
        if (typeof value === 'function' || typeof value === 'symbol') throw new TypeError(`The value of the key "${key}" is a ${typeof value}. Use a text, a number, a boolean, a Date or null.`)
        if (value instanceof CommentValue) throw new TemplateError('UNSUPPORTED_FEATURE', 'Comments in the cells of a template are not supported yet.')
        const input: CellInput = value === null || value === undefined ? { value: null } : objectCell(value, { key })
        if (value instanceof ImageValue || input.image !== undefined) throw new TemplateError('UNSUPPORTED_FEATURE', 'Pictures in the cells of a template are not supported yet.')
        layout.addRow({ cells: [input] })
        return cellXml(`${columnName(column - 1)}${row}`, this.styles.styleFor(style, captured), captured)
    }

    private async writeAddedMerges(sheet: AreaSheetPlan | undefined, emit: (text: string) => Promise<void>): Promise<void> {
        if (sheet === undefined) return
        let piece = ''
        for (let position = 0; position < sheet.areas.length; position++) {
            const index = sheet.areas[position]
            const area = this.plan.areas[index]
            const fill = this.fills[index] as AreaFill
            for (let k = 0; k <= fill.extraRows; k++) {
                const row = area.row + fill.rowOffset + k
                for (let item = 0; item < area.merges.length; item++) {
                    const merge = area.merges[item]
                    piece += `<mergeCell ref="${columnName(merge.first - 1)}${row}:${columnName(merge.last - 1)}${row}"/>`
                }
                if (piece.length >= MERGE_PIECE_CHARS) {
                    await emit(piece)
                    piece = ''
                }
            }
            const user = fill.merges
            for (let item = 0; item < user.length; item++) {
                piece += `<mergeCell ref="${user.reference(item)}"/>`
                if (piece.length >= MERGE_PIECE_CHARS) {
                    await emit(piece)
                    piece = ''
                }
            }
        }
        if (piece.length > 0) await emit(piece)
    }

    private async writeDeferredParts(): Promise<void> {
        const plan = this.plan
        const set = this.planSet
        let anyExtra = false
        for (let index = 0; index < plan.areas.length; index++) if ((this.fills[index] as AreaFill).extraRows > 0) anyExtra = true
        const rewrite = async (name: string, handler: Parameters<typeof rewriteXml>[1]): Promise<void> => {
            const entry = this.archive.find(name)
            if (entry === undefined) return
            const out = this.output.beginEntry(entry.name, false)
            const chunks = this.archive.chunks(entry, this.registry)
            try {
                await rewriteXml(chunks, handler, entry.name, bytes => out.writeBytes(bytes), undefined, true)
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
        await rewrite(plan.workbookPart, workbookFix(set, plan.workbookPart))
        if (plan.styles !== undefined) {
            if (this.styles.xfs.length > 0) await rewrite(plan.styles.part, stylesFix(this.styles.formats, this.styles.xfs, plan.styles.hasNumberFormats))
            else await copy(plan.styles.part)
        }
        const areaSheetKeys = sheetMentionKeys(plan.areaSheets.map(sheet => sheet.name))
        const forced = new Set<string>()
        for (const sheetIndex of plan.markerSheets.keys()) {
            const part = plan.sheets[sheetIndex].part
            if (part !== undefined && !plan.areaSheets.some(sheet => sheet.sheetIndex === sheetIndex)) forced.add(part.toLowerCase())
        }
        for (const [key, kind] of plan.candidateParts) {
            const entry = this.archive.find(key)
            if (entry === undefined) continue
            const name = entry.name
            const isForced = forced.delete(key)
            if (!anyExtra && !isForced && kind !== 'sheet' && kind !== 'chart') {
                await copy(name)
                continue
            }
            if (kind === 'table') await rewrite(name, tableFix(set, plan.partOwners.get(key) ?? -1, name))
            else if (kind === 'chart') await rewrite(name, chartFix(set, name, areaSheetKeys))
            else if (kind === 'drawing') await rewrite(name, drawingFix(set, plan.partOwners.get(key) as number))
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
        await rewrite(name, new SheetFill(this.fillOptions(index)))
    }
}

export class XlsxTemplate extends PublicTemplate {
    private readonly writers = new Set<FillWriter>()
    private readonly plans = new Map<string, Promise<TemplatePlan>>()
    private defaultPlan: TemplatePlan | undefined
    private readonly resolved = new Map<string, TemplatePlan>()
    private closed = false

    constructor(private readonly base: TemplateBase, private readonly opened: OpenedSource, private readonly registry: StreamRegistry) {
        super()
    }

    /** Analyzes the template for the default areas (the `{{key}}` cells without values). It does nothing when the areas depend on the values of `createWriter`. */
    async prepare(): Promise<void> {
        let choices: AreaChoice[]
        try {
            choices = deriveAreas(this.base, undefined)
        } catch (error) {
            if (error instanceof TemplateError && error.code === 'BAD_AREA') return
            throw error
        }
        if (hasPlainAreaNextToNamedAreas(choices)) return
        this.defaultPlan = await this.planFor(choices)
    }

    get areas(): TemplateAreaInfo[] {
        const plan = this.defaultPlan
        if (plan === undefined) return []
        return plan.areas.map(area => ({ name: area.name, sheet: area.sheetName, row: area.row, firstColumn: area.firstColumn, lastColumn: area.lastColumn, keys: area.keys.slice() }))
    }

    get markers(): TemplateMarkerInfo[] {
        const list: TemplateMarkerInfo[] = []
        const markers = this.base.markers
        for (let index = 0; index < markers.length; index++) {
            const marker = markers[index]
            const split = splitAreaKey(marker.key)
            list.push({ key: marker.key, area: split === undefined ? null : split.name, sheet: this.base.sheets[marker.sheetIndex].shownName, cell: `${columnName(marker.column - 1)}${marker.row}` })
        }
        return list
    }

    get area(): TemplateAreaInfo | undefined {
        return this.areas[0]
    }

    planFor(choices: AreaChoice[]): Promise<TemplatePlan> {
        const signature = areaSignature(choices)
        let promise = this.plans.get(signature)
        if (promise === undefined) {
            if (this.plans.size >= MAX_CACHED_PLANS) {
                const oldest = this.plans.keys().next().value as string
                this.plans.delete(oldest)
                this.resolved.delete(oldest)
            }
            promise = analyzeAreas(this.base, choices)
            this.plans.set(signature, promise)
            promise.then(plan => { if (this.plans.get(signature) === promise) this.resolved.set(signature, plan) }, () => this.plans.delete(signature))
        }
        return promise
    }

    createWriter(output: string | Writable, options: TemplateWriterOptions = {}): TemplateWriter {
        if (this.closed) throw new XlsxReadError('CLOSED', 'The template is closed')
        assertOptions(options, TEMPLATE_WRITER_OPTIONS, 'createWriter')
        const maxRows = options.maxRows
        if (maxRows !== undefined && (!Number.isInteger(maxRows) || maxRows < 1)) throw new TypeError('maxRows must be a whole number of 1 or more')
        const htmlBudget = budgetOf(options.maxHtmlCells, 'maxHtmlCells')
        const { password, ...kept } = options
        checkOutputPassword(password)
        assertRichTextOption(options.richText)
        const target = typeof output === 'string' ? absolutePath(output) : output
        this.assertNotTemplateFile(target)
        const values = options.values ?? {}
        const choices = deriveAreas(this.base, values)
        const singles = singleMarkers(this.base, choices)
        for (let index = 0; index < singles.length; index++) {
            const key = singles[index].key
            if (!Object.prototype.hasOwnProperty.call(values, key) || values[key] === undefined) {
                throw new TemplateError('MISSING_VALUE',
                    `The template has a {{${key}}} cell outside the area, and createWriter got no value for it. Fix: pass { values: { ${key}: ... } } to createWriter, or remove the cell from the template.`)
            }
            if (values[key] instanceof CommentValue) {
                throw new TemplateError('UNSUPPORTED_FEATURE', `The value of {{${key}}} has a comment. Comments in a template are not supported yet. Fix: give a plain value.`)
            }
            if (values[key] instanceof RichTextValue) {
                throw new TemplateError('UNSUPPORTED_FEATURE', `The value of {{${key}}} is rich text. Rich text in a cell outside the area is not supported yet. Fix: give a plain value.`)
            }
        }
        const planPromise = this.planFor(choices)
        const writer = new FillWriter(this, planPromise, choices.map(choice => choice.name), target, kept, this.resolved.get(areaSignature(choices)), htmlBudget, open => openOutput(open, password))
        this.writers.add(writer)
        return writer
    }

    assertNotTemplateFile(output: string | Writable): void {
        if (typeof output !== 'string' || this.opened.path === undefined || !isSameFile(this.opened.path, output)) return
        throw new XlsxReadError('IO', `The output is the template file: ${output}. Use another output file.`)
    }

    release(writer: FillWriter): void {
        this.writers.delete(writer)
    }

    async close(): Promise<void> {
        if (this.closed) return
        this.closed = true
        const error = new XlsxReadError('CLOSED', 'The template is closed')
        for (const writer of Array.from(this.writers)) await writer.abort(error).catch(() => {})
        this.registry.closed = true
        for (const stream of Array.from(this.registry.streams)) stream.destroy()
        await this.base.archive.source.close?.()
        await this.opened.dispose()
    }
}

export async function openTemplate(source: XlsxSource, options: OpenTemplateOptions = {}): Promise<XlsxTemplate> {
    for (const name of ['maxSourceBytes', 'maxUncompressedBytes'] as const) {
        const value = options[name]
        if (value !== undefined && (!Number.isFinite(value) || value < 0)) throw new TypeError(`${name} must be a number of bytes, 0 or more`)
    }
    if (options.password !== undefined) checkPassword(options.password)
    const opened = await openSource(source, options.maxSourceBytes ?? DEFAULT_MAX_SOURCE_BYTES)
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    let base: TemplateBase | undefined
    try {
        base = await buildTemplateBase(opened, options, registry)
        if (options.allowActiveContent !== true) await checkActiveContent(base)
        const template = new XlsxTemplate(base, opened, registry)
        await template.prepare()
        return template
    } catch (error) {
        registry.closed = true
        await base?.archive.source.close?.()
        await opened.dispose()
        throw error
    }
}
