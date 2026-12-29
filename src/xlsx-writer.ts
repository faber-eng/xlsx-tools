import { mentionLeftover, openFileOutput } from './file-output'
import { assertRow } from './cell-input'
import { FormulaValue, ImageValue, LinkValue, plainValue } from './object-values'
import { CommentValue, MAX_COMMENT_SIDE, MIN_COMMENT_SIDE } from './comments'
import { Writable } from 'stream'
import { ByteSink, WritableSink } from './byte-sink'
import { openOutput } from './open-output'
import { ADD_IMAGE_OPTIONS, SHEET_OPTIONS, WRITER_OPTIONS, assertLayoutOptions, assertObjectColumns, assertOptions } from './option-names'
import { checkOutputPassword } from './password-rules'
import { parseHtmlRows } from './html-rows'
import { HtmlRichText, htmlRichText } from './html-runs'
import { HtmlFragment, HtmlInput } from './html-template'
import { CellType, CellTypingOptions, CellValue } from './cell-values'
import { requestedSize } from './drawing-part'
import { imageSide, resolveMedia, resolveRowImages, rowHasImage } from './image-cells'
import { ImageOptions, ImageSource, resolveImageOptions } from './image-types'
import { parseCellReference } from './image-anchor'
import { Budget, budgetOf } from './limits'
import { AddChartOptions, ChartError, resolveChart } from './chart-types'
import { ConditionalFormat, conditionalFormatPlan } from './conditional-formats'
import { RichTextValue, assertRichTextOption } from './rich-text'
import { SheetProtection, protectionPlan } from './sheet-protection'
import { CellStyle } from './style-registry'
import { CellInput, RowInput, TableLayout, asHeaderRows } from './table-layout'
import {
    BATCH_CELLS, ColumnOptions, EXCEL_MAX_ROWS, SheetLayoutOptions, SheetRowLimitError, SheetSummary, WorkbookStreamWriter, assertSheetLayout, assertSheetName, assertSheetState
} from './workbook-writer'
import type { SheetState } from './xlsx-reader'

export type { ColumnOptions }

export interface SheetLayout {
    /**
     * The width of each column, in characters, from column A. Each width is more than 0 and not more than 255.
     * With fixed widths, the writer does not calculate the widths and does not hold back rows. Columns without a width get the Excel default width.
     */
    columnWidths?: readonly number[]
    /** Settings for each column, from column A: `width`, `wrap` and `verticalAlign`. A `width` here replaces the same entry of `columnWidths`. */
    columns?: readonly (ColumnOptions | undefined)[]
    /** The number of top rows that stay on the screen when you scroll. */
    freezeRows?: number
    /** Adds filter buttons to the last header row, over all columns and rows of the sheet. */
    autoFilter?: boolean
    /** The maximum row height in points, from 15 to 409.5. The default is 409.5. */
    maxRowHeight?: number
    /**
     * Without a value, the writer calculates the width of each column, unless the sheet has fixed widths.
     * `false`: the writer calculates no width and holds back no rows. Fixed widths are still written.
     * `true` with fixed widths: the writer writes the fixed widths and calculates the columns that have no fixed width.
     */
    autoWidth?: boolean
    /** The largest calculated width, in characters, from 1 to 255. The default is 50. Fixed widths do not change. */
    maxColumnWidth?: number
    /**
     * Protects the sheet against changes, as "Protect Sheet" in Excel does. `true` protects without a password. `false` and
     * `undefined` do not protect. Unlock cells with `style: { locked: false }`, `columns` or `data-locked="false"`.
     *
     * Sheet protection is not security. It stops an accident. Each person can remove it, and each program can read the cells.
     * To protect the content, use `password`.
     */
    protection?: boolean | SheetProtection
    /**
     * Rules that change how cells look by their value: `cellValue`, `colorScale` and `dataBar`. The first rule is the strongest.
     * The writer copies the list, so a later change has no effect. It does not parse a `formula`: do not give it text from a stranger.
     */
    conditionalFormats?: readonly ConditionalFormat[]
}

/** Set by `csvToXlsx` and `jsonToXlsx`: the writer then counts the cells of all rows against `maxCells`, not the HTML cells against `maxHtmlCells`. */
export const COUNT_ALL_CELLS = Symbol('countAllCells')

export interface XlsxWriterOptions extends CellTypingOptions, SheetLayout, ImageOptions {
    /**
     * The password to open the file, 1 to 255 UTF-16 units (AES-256, SHA-512). `undefined` makes a file without a password, so check
     * first that a password from a variable is there. A file with a password gets its first byte only in `end()`, and it needs a
     * temporary file in `tempDir`. A lost password cannot be found again.
     */
    password?: string
    /**
     * `true`: inline tags such as `<b>` and `<span style="color:red">` in a cell of HTML input give parts of the text their own format.
     * The default is `false`. `richText()` works without it.
     */
    richText?: boolean
    /** The name of the sheet. The default is "Sheet1". */
    sheetName?: string
    /**
     * The state of the first sheet: `'visible'`, `'hidden'` or `'veryHidden'`. The default is `'visible'`.
     * A hidden sheet shows in the Excel menu "Unhide". A very hidden sheet shows only in the VBA editor.
     * At least one sheet must stay visible. If you use `addSheet` before the first row, `addSheet` names the first sheet, and its `state` has priority.
     */
    sheetState?: SheetState
    /** The number of rows that the writer uses to calculate the column widths. The default is 1000. */
    widthSampleRows?: number
    /** The number of data rows that you expect. If this number is more than the sheet limit, the writer fails before it writes data. */
    expectedRows?: number
    /** The maximum number of rows in each sheet. The default and the maximum is 1,048,576. Use a smaller value to test the limit. */
    maxRows?: number
    /**
     * A limit for the cells that the writer makes from HTML input (`writeHeader` with HTML and `writeChunk`), with the cells that
     * `colspan`, `rowspan` and the padding add, over all sheets. It does not count the rows of `writeRows` and `writeObjects`.
     * Past the limit, the writer throws a `WorkbookLimitError` with the code `LIMIT`, and an old file at the path does not change. The default is 500,000,000. `Infinity` sets no limit.
     */
    maxHtmlCells?: number
    /** A function that receives progress messages. The writer does not write to the console. */
    logger?: (message: string) => void
    /** Compress the sheets in a zlib stream in the thread pool, so the event loop stays free. The default is `false`: the writer compresses on the main thread. It uses more CPU time when the process has 2 or more CPUs. */
    backgroundCompression?: boolean
}

export interface XlsxWriteResult {
    /** The number of rows in all sheets, with the header rows. */
    rows: number
    /** Each sheet in tab order, with its number of rows. */
    sheets: SheetSummary[]
    /** The number of pictures in the file. Present only when you gave the writer an image. */
    images?: number
    /** The number of images that the writer skipped, for example a bad image or an `<img>` that `resolveImage` did not give. Present only when you gave the writer an image. */
    skippedImages?: number
}

/** Options for `addImage`. */
export interface AddImageOptions {
    /** The cell of the top left corner, for example `A1`. */
    cell: string
    /** The width in CSS pixels. Without width and height, the picture has its natural size. */
    width?: number
    /** The height in CSS pixels. */
    height?: number
    /** The distance from the left edge of the cell, in CSS pixels. The default is 0. The writer keeps the picture inside the cell: a bigger value becomes the width of the cell. */
    offsetX?: number
    /** The distance from the top edge of the cell, in CSS pixels. The default is 0. The writer keeps the picture inside the cell: a bigger value becomes the height of the cell. */
    offsetY?: number
    /** The alternative text of the picture. The writer cuts it to 255 characters. */
    alt?: string
}

export interface AddSheetOptions extends SheetLayout {
    /** The state of the sheet: `'visible'`, `'hidden'` or `'veryHidden'`. The default is `'visible'`. At least one sheet must stay visible, or `end()` throws an `Error`. */
    state?: SheetState
    /** The tab position, from 0. The default is after the last tab. */
    position?: number
    /** The number of data rows that you expect in this sheet. If this number is more than the sheet limit, the export stops. */
    expectedRows?: number
}

/** One column of `writeObjects`. */
export interface ObjectColumn {
    /** The property name in each object. */
    key: string
    /** The header text. The default is `key`. */
    header?: string
    /** The type of the column. */
    type?: CellType
    /** The Excel number format of the column. */
    format?: string
    /** The style of the data cells in this column. */
    style?: CellStyle
    /** The items of a dropdown list for the data rows. Items cannot contain commas. The items have 255 characters at most. */
    list?: string[]
    /** A formula for the dropdown list items, for example `'Units'!$A$2:$A$9`. */
    listFormula?: string
    /** The last row of the dropdown range, up to 1,048,576. */
    listLastRow?: number
}

const LAYOUT_KEYS = ['columnWidths', 'columns', 'freezeRows', 'autoFilter', 'maxRowHeight', 'autoWidth', 'maxColumnWidth', 'protection', 'conditionalFormats'] as const

/** The options that the writer keeps. They have no password in a field that `util.inspect` shows. */
type KeptOptions = Omit<XlsxWriterOptions, 'protection' | 'password' | 'conditionalFormats'> & Pick<SheetLayoutOptions, 'protection' | 'conditionalFormats'>

function sheetLayout(options: SheetLayoutOptions, fallback: SheetLayoutOptions | undefined): SheetLayoutOptions {
    const layout: SheetLayoutOptions = {}
    for (const key of LAYOUT_KEYS) {
        const value = options[key] ?? fallback?.[key]
        if (value !== undefined) (layout as Record<string, unknown>)[key] = value
    }
    return layout
}

/**
 * A writer that makes one .xlsx file from rows that you send in batches.
 * Memory use does not increase with the number of rows.
 */
export interface XlsxWriter {
    /** Writes the header rows of the open sheet. Call this one time for each sheet, before the data rows. */
    writeHeader(header: HtmlInput | RowInput[]): Promise<void>
    /** Writes data rows. The promise resolves when the output accepts the data. */
    writeRows(rows: RowInput[]): Promise<void>
    /**
     * Writes one object for each row. Without `columns`, the columns are the keys of the first object.
     * Before the first row of a sheet, this also writes the header row.
     * Use `formula()` and `link()` for formula and link cells. A plain object becomes JSON text, so data from users cannot make a formula.
     */
    writeObjects(objects: readonly Record<string, unknown>[], columns?: readonly ObjectColumn[]): Promise<void>
    /**
     * Puts a picture with a fixed size on the open sheet, for example a logo. The picture floats over the cells, and the row heights do not change.
     * Call it after `addSheet`. Without an open sheet, the writer opens the default sheet.
     * A bad image is skipped, or throws an `ImageError` with `onImageError: 'error'`.
     */
    addImage(source: ImageSource, options: AddImageOptions): Promise<void>
    /**
     * Puts a chart with a fixed size on the open sheet. The chart reads the cells of the data sheet, so it needs no extra memory for the rows.
     * The data sheet is the open sheet or a sheet that is already complete. To put a chart on a summary sheet, write the data sheet first and then call `addSheet`.
     * The file has no cached chart values: Excel, LibreOffice and Google Sheets read the cells. macOS Quick Look and Numbers show an empty chart.
     * @throws ChartError For a bad option, range or sheet, and at the limits of series and charts. The error stops the export.
     */
    addChart(options: AddChartOptions): Promise<void>
    /** Writes data rows from an HTML fragment that contains `<tr>` elements. */
    writeChunk(html: HtmlInput): Promise<void>
    /**
     * Completes the open sheet and starts a new sheet. The new sheet has its own header, column widths and row limit.
     * Before the first row, this names the first sheet.
     */
    addSheet(name: string, options?: AddSheetOptions): Promise<void>
    /** Completes the file. Call this one time, after the last row. */
    end(): Promise<XlsxWriteResult>
    /** Stops the export. An old file at the path does not change. An output stream is destroyed with `error`, so that the reader gets an error and not a complete file. */
    abort(error?: Error): Promise<void>
    /** The number of rows in the open sheet, with the header rows. */
    readonly rowCount: number
    /** The number of rows that the open sheet can still hold. */
    readonly remainingRows: number
}

export function assertExpectedRows(expectedRows: number | undefined, maxRows: number): void {
    if (expectedRows !== undefined && expectedRows > maxRows) {
        throw new SheetRowLimitError(maxRows, expectedRows)
    }
}

const ROWS_BETWEEN_FLUSHES = 256

function pixelOffset(value: number | undefined, name: string): number {
    if (value === undefined) return 0
    if (!Number.isInteger(value) || value < 0 || value > 65535) throw new Error(`${name} must be a whole number from 0 to 65535`)
    return value
}

export function objectCell(value: unknown, column: ObjectColumn): CellInput {
    const input: CellInput = { value: null, style: column.style }
    if (value instanceof FormulaValue) {
        input.value = value
    } else if (value instanceof ImageValue) {
        input.image = value.image
    } else if (value instanceof LinkValue) {
        input.link = value.url
        input.value = value.text
    } else if (value instanceof CommentValue) {
        input.value = value
    } else {
        input.value = plainValue(value)
    }
    return input
}

export function objectHeaderRow(columns: readonly ObjectColumn[], headerStyle?: CellStyle): RowInput {
    const cells: CellInput[] = new Array(columns.length)
    for (let index = 0; index < columns.length; index++) {
        const column = columns[index]
        const cell: CellInput = { value: column.header ?? column.key }
        if (column.type !== undefined) cell.type = column.type
        if (headerStyle !== undefined || column.format !== undefined) {
            cell.style = column.format === undefined ? headerStyle : { ...headerStyle, numberFormat: column.format }
        }
        if (column.list !== undefined) cell.list = column.list
        if (column.listFormula !== undefined) cell.listFormula = column.listFormula
        if (column.listLastRow !== undefined) cell.listLastRow = column.listLastRow
        cells[index] = cell
    }
    return { cells, header: true }
}

function columnsFromKeys(objects: readonly Record<string, unknown>[]): ObjectColumn[] {
    const columns: ObjectColumn[] = []
    const keys = Object.keys(objects[0])
    for (let index = 0; index < keys.length; index++) columns.push({ key: keys[index] })
    return columns
}

export const MAX_STORED_KEY_UNITS = 1048576
const STORED_KEY_OVERHEAD_UNITS = 32
const AMBIGUOUS_COLUMN = -1

interface SheetKeys {
    readonly columns: Map<string, number>
    readonly keyOfColumn: Map<number, string>
    incomplete: boolean
}

function newSheetKeys(): SheetKeys {
    return { columns: new Map(), keyOfColumn: new Map(), incomplete: false }
}

function flatCopy(key: string): string {
    return JSON.parse(JSON.stringify(key)) as string
}

function shortKey(key: string): string {
    return key.length > 64 ? key.slice(0, 64) + '...' : key
}

class StreamingXlsxWriter implements XlsxWriter {
    private queue: Promise<unknown> = Promise.resolve()
    private readonly writer: WorkbookStreamWriter
    private layout: TableLayout
    private readonly log: (message: string) => void
    private headerWritten = false
    private objectColumns: readonly ObjectColumn[] | undefined
    private dataWritten = false
    private closed = false
    private ended = false
    private stopping: Promise<void> | undefined
    private expectedRows: number | undefined
    private nextProgressRow = 100000
    private openKeys: SheetKeys = newSheetKeys()
    private recordedColumns: readonly ObjectColumn[] | undefined
    private readonly closedKeys = new Map<string, SheetKeys>()
    private storedKeyUnits = 0
    private readonly htmlBudget: Budget | undefined
    private readonly rowBudget: Budget | undefined
    private readonly htmlRichText: HtmlRichText | undefined
    private badCommentSizeReported = false

    constructor(private readonly sink: ByteSink, private readonly options: KeptOptions, private readonly maxRows: number, budget: Budget | undefined) {
        this.htmlBudget = budget
        if (budget?.name === 'maxCells') this.rowBudget = budget
        this.writer = new WorkbookStreamWriter(sink, { ...options, maxRows, backgroundDeflate: options.backgroundCompression === true })
        this.layout = new TableLayout(this.writer, options)
        this.log = options.logger ?? (() => {})
        this.htmlRichText = htmlRichText(options.richText, this.log)
        this.expectedRows = options.expectedRows
    }

    get rowCount(): number {
        return this.writer.rowCount
    }

    get remainingRows(): number {
        return this.writer.remainingRows
    }

    async writeHeader(header: HtmlInput | RowInput[]): Promise<void> {
        if (this.headerWritten) throw new Error('The header is already written')
        if (this.dataWritten) throw new Error('Write the header before the data rows')
        this.headerWritten = true
        await this.guard(async () => {
            const isHtml = typeof header === 'string' || header instanceof HtmlFragment
            const rows = asHeaderRows(isHtml ? this.parseHtml(header) : header)
            assertExpectedRows(this.expectedRows === undefined ? undefined : this.expectedRows + rows.length, this.maxRows)
            await this.addRows(rows, isHtml ? this.htmlBudget : this.rowBudget)
            this.writer.markHeaderRows()
        })
    }

    async writeRows(rows: RowInput[]): Promise<void> {
        this.dataWritten = true
        await this.guard(() => this.addRows(rows))
    }

    async writeObjects(objects: readonly Record<string, unknown>[], columns?: readonly ObjectColumn[]): Promise<void> {
        await this.guard(async () => {
            if (columns) {
                if (columns !== this.objectColumns) assertObjectColumns(columns, 'writeObjects')
                this.objectColumns = columns
            }
            if (!this.objectColumns && objects.length > 0) this.objectColumns = columnsFromKeys(objects)
            const active = this.objectColumns
            if (!active || active.length === 0) return
            this.recordKeys(active)
            if (!this.headerWritten && !this.dataWritten) {
                this.headerWritten = true
                const rows = [objectHeaderRow(active)]
                assertExpectedRows(this.expectedRows === undefined ? undefined : this.expectedRows + rows.length, this.maxRows)
                await this.addRows(rows)
                this.writer.markHeaderRows()
            }
            this.dataWritten = true
            for (let start = 0; start < objects.length;) {
                const end = Math.min(start + Math.max(1, Math.min(ROWS_BETWEEN_FLUSHES, Math.floor(BATCH_CELLS / active.length))), objects.length)
                const rows: RowInput[] = new Array(end - start)
                for (let index = start; index < end; index++) {
                    const object = objects[index]
                    const cells: CellInput[] = new Array(active.length)
                    for (let columnIndex = 0; columnIndex < active.length; columnIndex++) {
                        cells[columnIndex] = objectCell(object[active[columnIndex].key], active[columnIndex])
                    }
                    rows[index - start] = { cells }
                }
                await this.addRows(rows)
                start = end
            }
        })
    }

    async writeChunk(html: HtmlInput): Promise<void> {
        this.dataWritten = true
        await this.guard(() => this.addRows(this.parseHtml(html), this.htmlBudget))
    }

    private parseHtml(html: HtmlInput): RowInput[] {
        return parseHtmlRows(html, this.writer.protectsSheet, this.htmlRichText, () => {
            if (this.badCommentSizeReported) return
            this.badCommentSizeReported = true
            this.log(`A comment size must be from ${MIN_COMMENT_SIDE} to ${MAX_COMMENT_SIDE} pixels. The writer uses the default size.`)
        })
    }

    async addImage(source: ImageSource, options: AddImageOptions): Promise<void> {
        await this.guard(async () => {
            if (this.closed) throw new Error('The writer is closed')
            assertOptions(options, ADD_IMAGE_OPTIONS, 'addImage')
            const position = parseCellReference(options.cell)
            const width = imageSide(options.width, 'width')
            const height = imageSide(options.height, 'height')
            const offsetX = pixelOffset(options.offsetX, 'offsetX')
            const offsetY = pixelOffset(options.offsetY, 'offsetY')
            const store = this.writer.imageStore
            const media = await resolveMedia(source, store, `Image at ${options.cell}`)
            if (media === undefined) return
            const size = requestedSize(store.widthOf(media), store.heightOf(media), width, height)
            this.writer.placeImage(media, size, options.alt, position.column, position.row, offsetX, offsetY)
        })
    }

    async addChart(options: AddChartOptions): Promise<void> {
        await this.guard(async () => {
            if (this.closed) throw new Error('The writer is closed')
            const dataSheet = this.writer.dataSheetName(typeof options === 'object' && options !== null ? options.dataSheet : undefined)
            const chart = resolveChart(options, key => this.keyColumn(dataSheet, key))
            this.writer.placeChart(chart, dataSheet)
        })
    }

    private recordKeys(columns: readonly ObjectColumn[]): void {
        if (columns === this.recordedColumns) return
        this.recordedColumns = columns
        const stored = this.openKeys
        for (let index = 0; index < columns.length; index++) {
            const key = columns[index].key
            const placed = stored.columns.get(key)
            const holder = stored.keyOfColumn.get(index)
            const conflict = holder !== undefined && holder !== key
            if (conflict) stored.columns.set(holder, AMBIGUOUS_COLUMN)
            if (placed !== undefined && placed !== index) stored.columns.set(key, AMBIGUOUS_COLUMN)
            if (placed !== undefined && holder !== undefined) continue
            const cost = key.length + STORED_KEY_OVERHEAD_UNITS
            if (this.storedKeyUnits + cost > MAX_STORED_KEY_UNITS) {
                stored.incomplete = true
                continue
            }
            this.storedKeyUnits += cost
            const copy = flatCopy(key)
            if (placed === undefined) stored.columns.set(copy, conflict ? AMBIGUOUS_COLUMN : index)
            if (holder === undefined) stored.keyOfColumn.set(index, copy)
        }
    }

    private keyColumn(sheetName: string, key: string): number | undefined {
        const stored = sheetName === this.writer.openSheetName ? this.openKeys : this.closedKeys.get(sheetName)
        if (stored === undefined) return undefined
        const column = stored.columns.get(key)
        if (column === AMBIGUOUS_COLUMN) {
            throw new ChartError('BAD_RANGE', `The key "${shortKey(key)}" is in more than one column of the data sheet, because writeObjects got different column lists. Use a column letter such as "B".`)
        }
        if (column === undefined && stored.incomplete) {
            throw new ChartError('BAD_RANGE', `The writer does not store the key "${shortKey(key)}" of this sheet. The keys of all sheets together are limited to ${MAX_STORED_KEY_UNITS} characters. Use a column letter such as "B".`)
        }
        return column
    }

    async addSheet(name: string, options: AddSheetOptions = {}): Promise<void> {
        await this.guard(async () => {
            if (this.closed) throw new Error('The writer is closed')
            assertExpectedRows(options.expectedRows, this.maxRows)
            assertSheetState(options.state)
            if ((options as { password?: unknown }).password !== undefined) throw new TypeError('The password belongs to the workbook. Give it to createXlsxWriter. To protect this sheet from changes, use protection.password.')
            assertLayoutOptions(options, SHEET_OPTIONS, 'addSheet')
            const protection = protectionPlan(options.protection) ?? (options.protection as false | undefined)
            const conditionalFormats = conditionalFormatPlan(options.conditionalFormats, this.options.dateTimeZone, `the sheet "${name}"`)
            const finishedName = this.writer.openSheetName
            if (finishedName !== undefined && (this.openKeys.columns.size > 0 || this.openKeys.incomplete)) this.closedKeys.set(finishedName, this.openKeys)
            const namesFirstSheet = this.writer.totalRowCount === 0 && this.writer.sheetCount === 0
            this.layout.finish()
            await this.writer.completeSheet()
            const layout = sheetLayout({ ...options, protection, conditionalFormats }, namesFirstSheet ? this.options : undefined)
            this.writer.startSheet(name, { ...layout, position: options.position, state: options.state ?? (namesFirstSheet ? this.options.sheetState : undefined) })
            this.layout = new TableLayout(this.writer, this.options)
            this.headerWritten = false
            this.dataWritten = false
            this.objectColumns = undefined
            this.openKeys = newSheetKeys()
            this.recordedColumns = undefined
            this.expectedRows = namesFirstSheet ? options.expectedRows ?? this.expectedRows : options.expectedRows
            this.log(`Sheet started: ${name}`)
            await this.writer.flushed()
        })
    }

    async end(): Promise<XlsxWriteResult> {
        return this.guard(async () => {
            this.layout.finish()
            this.closed = true
            const result = await this.writer.finish()
            this.ended = true
            const sheetWord = result.sheets.length === 1 ? 'sheet' : 'sheets'
            this.logAfterResult(`Export complete: ${result.rows} rows in ${result.sheets.length} ${sheetWord}`)
            return result
        })
    }

    abort(error?: Error): Promise<void> {
        if (this.stopping !== undefined) return this.stopping
        const stopped = this.stop(error)
        if (this.sink.isPath) this.stopping = stopped.catch(() => {})
        return stopped
    }

    private async stop(error?: Error): Promise<void> {
        this.closed = true
        if (error && !this.ended) this.logAfterResult(`Export stopped: ${error.message}`)
        await this.writer.abort(error)
    }

    /** The result is already certain here, so an error of the logger changes nothing. */
    private logAfterResult(message: string): void {
        try {
            this.log(message)
        } catch {}
    }

    private async addRows(rows: RowInput[], budget = this.rowBudget): Promise<void> {
        if (this.closed) throw new Error('The writer is closed')
        let rowsSinceFlush = 0
        let cellsAtFlush = this.writer.emittedCells
        for (const row of rows) {
            assertRow(row, this.writer.rowCount + 1)
            if (rowHasImage(row)) {
                if (this.closed) throw new Error('The writer is closed')
                await this.addPaced(await resolveRowImages(row, this.writer.imageStore, this.writer.rowCount + 1), budget)
            } else if (row.skipRows !== undefined) {
                await this.addPaced(row, budget)
            } else {
                this.layout.addRow(row, budget)
            }
            if (++rowsSinceFlush === ROWS_BETWEEN_FLUSHES || this.writer.emittedCells - cellsAtFlush >= BATCH_CELLS || this.writer.queueFull) {
                rowsSinceFlush = 0
                cellsAtFlush = this.writer.emittedCells
                await this.writer.flushed()
            }
        }
        if (this.writer.totalRowCount >= this.nextProgressRow) {
            this.log(`Rows written: ${this.writer.totalRowCount}`)
            this.nextProgressRow += 100000
        }
        await this.writer.flushed(0)
    }

    private addPaced(row: RowInput, budget: Budget | undefined): Promise<void> {
        return this.layout.addRowPaced(row, () => this.writer.queueFull ? this.writer.flushed() : undefined, budget)
    }

    private guard<T>(operation: () => Promise<T>): Promise<T> {
        const result = this.queue.then(() => this.runGuarded(operation))
        this.queue = result.catch(() => {})
        return result
    }

    private async runGuarded<T>(operation: () => Promise<T>): Promise<T> {
        if (this.closed) throw new Error('The writer is closed')
        try {
            return await operation()
        } catch (error) {
            await this.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
            throw error
        }
    }
}

/**
 * Makes a writer that streams an .xlsx file with one or more sheets to a file path or to a Node.js `Writable`.
 *
 * `output` is a file path or a `Writable`, for example an HTTP response or an S3 upload stream.
 * The writer opens the output at once. An old file at a path stays until `end()` completes. Always call `end()` or `abort()`.
 * With `options.password`, the file needs that password to open.
 * @throws SheetRowLimitError If `options.expectedRows` is more than the sheet limit. The writer does not write data in this case.
 *
 * @example
 * const writer = createXlsxWriter('report.xlsx')
 * await writer.writeHeader('<tr><th>ID</th><th>Name</th></tr>')
 * for await (const batch of batches) await writer.writeRows(batch)
 * await writer.end()
 */
export function createXlsxWriter(output: string | Writable, options: XlsxWriterOptions = {}): XlsxWriter {
    assertLayoutOptions(options, WRITER_OPTIONS, 'createXlsxWriter')
    return openXlsxWriter(output, options)
}

/** `createXlsxWriter` without the check of the names, for the conversions: their options have more names. */
export function openXlsxWriter(output: string | Writable, options: XlsxWriterOptions): XlsxWriter {
    const maxRows = Math.min(options.maxRows ?? EXCEL_MAX_ROWS, EXCEL_MAX_ROWS)
    assertExpectedRows(options.expectedRows, maxRows)
    if (options.sheetName !== undefined) assertSheetName(options.sheetName)
    assertSheetState(options.sheetState)
    assertSheetLayout(options)
    resolveImageOptions(options)
    assertRichTextOption(options.richText)
    const { password, protection, conditionalFormats, ...kept } = options
    checkOutputPassword(password)
    const sheet = options.sheetName === undefined ? 'the first sheet' : `the sheet "${options.sheetName}"`
    const formatPlan = conditionalFormatPlan(conditionalFormats, options.dateTimeZone, sheet)
    const { [COUNT_ALL_CELLS]: countAll, maxCells } = options as { [COUNT_ALL_CELLS]?: boolean, maxCells?: number }
    const budget = countAll ? budgetOf(maxCells, 'maxCells') : budgetOf(options.maxHtmlCells, 'maxHtmlCells')
    const sink = openOutput(() => typeof output === 'string' ? openFileOutput(output) : new WritableSink(output), password, options.tempDir)
    return new StreamingXlsxWriter(sink, { ...kept, protection: protectionPlan(protection), conditionalFormats: formatPlan }, maxRows, budget)
}
