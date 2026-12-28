import { absolutePath } from './src/absolute-path'
import { BufferSink } from './src/byte-sink'
import { openOutput } from './src/open-output'
import { HTML_OPTIONS, HTML_STREAM_OPTIONS, assertOptions } from './src/option-names'
import { checkOutputPassword } from './src/password-rules'
import { mentionLeftover, openFileOutput } from './src/file-output'
import { parseHtmlRows, parseHtmlTables } from './src/html-rows'
import { HtmlRichText, htmlRichText } from './src/html-runs'
import { assertRichTextOption } from './src/rich-text'
import { HtmlInput } from './src/html-template'
import { Budget, budgetOf, cellLimitError } from './src/limits'
import { WorkbookLimitError } from './src/workbook-limits'
import { CellStyle } from './src/style-registry'
import { LayoutTarget, RowInput, TableLayout, asHeaderRows } from './src/table-layout'
import { CellTypingOptions } from './src/cell-values'
import { WorkbookStreamWriter, assertSheetLayout } from './src/workbook-writer'

export { createXlsxWriter } from './src/xlsx-writer'
export { formula, image, link } from './src/object-values'
export { comment } from './src/comments'
export type { CommentNote, CommentValue } from './src/comments'
export { richText } from './src/rich-text'
export type { RichTextRun, RichTextValue } from './src/rich-text'
export { FormulaValue } from './src/object-values'
export type { ImageValue, LinkValue, ReadCellValue } from './src/object-values'
export { ImageError } from './src/image-types'
export { ChartError } from './src/chart-types'
export type { AddChartOptions, ChartData, ChartErrorCode, ChartGrouping, ChartLegend, ChartSeriesOptions, ChartType } from './src/chart-types'
export type { CellImage, ImageErrorCode, ImageOptions, ImageSource } from './src/image-types'
export { HtmlFragment, escapeHtml, html } from './src/html-template'
export type { HtmlInput } from './src/html-template'
export type { AddImageOptions, AddSheetOptions, ColumnOptions, ObjectColumn, SheetLayout, XlsxWriter, XlsxWriterOptions, XlsxWriteResult } from './src/xlsx-writer'
export type { SheetSummary } from './src/workbook-writer'
export type { ProtectionAction, SheetProtection } from './src/sheet-protection'
export type { CellValueFormat, ColorScaleFormat, ColorScalePoint, ConditionalFormat, ConditionalOperator, ConditionalStyle, ConditionalValue, DataBarFormat } from './src/conditional-formats'
export { EXCEL_MAX_ROWS, SheetRowLimitError } from './src/workbook-writer'
export { WorkbookLimitError } from './src/workbook-limits'
export type { CellInput, RowInput } from './src/table-layout'
export type { BorderStyle, CellStyle, VerticalAlign } from './src/style-registry'
export { csvToXlsx, jsonToXlsx, openTemplate, openWorkbook, readObjects, readRows, xlsToXlsx, xlsxToCsv, xlsxToJson } from './src/late-api'
export type { ReadStream, ToArrayOptions } from './src/read-stream'
export type { FormulaReadOptions, OpenWorkbookOptions, ReadObject, ReadObjectsOptions, ReadOptions, ReadRow, ReadRowsOptions, SheetInfo, SheetState, SheetType, WorkbookFormat, XlsxSource, XlsxWorkbook } from './src/xlsx-reader'
export { XlsxReadError } from './src/xlsx-read-error'
export { XlsxTemplate } from './src/xlsx-template'
export type { TemplateAreaInfo, TemplateAreaResult, TemplateAreaWriter, TemplateMarkerInfo, TemplateWriteResult, TemplateWriter, TemplateWriterOptions } from './src/template-writer'
export type { OpenTemplateOptions, TemplateAreaOption } from './src/template-open'
export { TemplateError } from './src/template-error'
export type { TemplateErrorCode } from './src/template-error'
export { ConvertError } from './src/convert-error'
export type { ConvertErrorCode } from './src/convert-error'
export type { ConvertSummary, XlsxToCsvOptions, XlsxToJsonOptions } from './src/xlsx-to-text'
export { createCsvWriter } from './src/csv-writer'
export type { CsvValue, CsvWriter, CsvWriteResult, CsvWriterOptions } from './src/csv-writer'
export type { CsvToXlsxOptions } from './src/csv-to-xlsx'
export type { TextEncodingName } from './src/text-encoding'
export type { JsonToXlsxOptions } from './src/json-to-xlsx'
export type { XlsToXlsxOptions } from './src/xls-to-xlsx'
export type { SheetOverflow } from './src/xlsx-target'
export type { XlsxReadErrorCode } from './src/xlsx-read-error'
export type { CellType, CellTypingOptions, CellValue, DateTimeZone } from './src/cell-values'

export interface TableCell {
    content: string
    colspan: number
    rowspan: number
    isHeader: boolean
    styles?: CellStyle
}

export interface TableRow {
    cells: TableCell[]
}

export interface TableData {
    rows: TableRow[]
    maxCols: number
}

/** Options of `convert`, `convertToFile` and `convertToBuffer`. */
export interface HtmlConvertOptions extends CellTypingOptions {
    /**
     * Without a value, the writer calculates the width of each column. `false`: the writer calculates no width and holds back no rows.
     * The functions for small tables have no fixed widths, so `true` is the same as no value.
     */
    autoWidth?: boolean
    /** The largest calculated width, in characters, from 1 to 255. The default is 50. */
    maxColumnWidth?: number
    /** Compress in a zlib stream in the thread pool, so the event loop stays free. The default is `false`. Only `convert` and `convertToFile` with a file path use it. It uses more CPU time when the process has 2 or more CPUs. */
    backgroundCompression?: boolean
    /**
     * `true`: inline tags such as `<b>` and `<span style="color:red">` in a cell give parts of the text their own format.
     * The default is `false`.
     */
    richText?: boolean
    /**
     * A limit for the cells of the sheet, with the cells that `colspan`, `rowspan` and the padding add.
     * Past the limit, the function stops with a `WorkbookLimitError` with the code `LIMIT`. `convert`, `convertToFile`, `convertToBuffer`
     * and `convertStream` stop before they open the output file. The default is 500,000,000. `Infinity` sets no limit.
     * The default is a last stop: a server that reads HTML from users sets a lower value.
     */
    maxHtmlCells?: number
    /**
     * The password to open the file, 1 to 255 UTF-16 units (AES-256, SHA-512). `undefined` makes a file without a password.
     * A file with a password needs a temporary file in the temporary folder of the system.
     */
    password?: string
}

export interface StreamOptions extends HtmlConvertOptions {
    /** The number of rows between two `onChunk` calls. The default is 1000. */
    chunkSize?: number
    onChunk?: (chunkNumber: number, processedRows: number) => void
    onComplete?: (totalRows: number, outputPath?: string) => void
    onError?: (error: Error) => void
    /** A function that receives progress messages. The library does not write to the console. */
    logger?: (message: string) => void
}

export interface TableStreamProcessor {
    writeHeader: (headerHtml: HtmlInput) => void
    writeRow: (rowHtml: HtmlInput) => void
    writeChunk: (htmlChunk: HtmlInput) => void
    finalize: () => Promise<string | Buffer>
    /** Stops the export, and an existing output file does not change. Call it when your data source fails. */
    abort: (error?: Error) => Promise<void>
    getProcessedRows: () => number
}

const measuringTarget: LayoutTarget = { writeRow: () => {}, skipRows: () => {}, addMerge: () => {} }

/** The sheet gets the width of its widest row in each row, so this finds the number of cells before the output opens. */
function tableWidth(rows: RowInput[], budget: Budget | undefined): number {
    const layout = new TableLayout(measuringTarget)
    const measured = budget === undefined ? undefined : { ...budget }
    for (const row of rows) layout.addRow(row, measured)
    if (budget !== undefined && layout.rowCount * layout.columnCount > budget.limit) throw cellLimitError(budget)
    return layout.columnCount
}

async function writeTable(
    rows: RowInput[],
    outputPath: string | undefined,
    typingOptions: HtmlConvertOptions,
    budget: Budget | undefined,
    onRow?: (rowCount: number) => void
): Promise<string | Buffer> {
    const minimumColumnCount = tableWidth(rows, budget)
    assertSheetLayout(widthOptions(typingOptions))
    const bufferSink = outputPath ? undefined : new BufferSink()
    const sink = openOutput(() => bufferSink ?? openFileOutput(outputPath as string), typingOptions.password)
    const writer = new WorkbookStreamWriter(sink, { ...widthOptions(typingOptions), backgroundDeflate: bufferSink === undefined && typingOptions.backgroundCompression === true })
    const layout = new TableLayout(writer, { ...typingOptions, minimumColumnCount })
    try {
        for (const row of rows) {
            if (row.skipRows !== undefined) await layout.addRowPaced(row, () => writer.queueFull ? writer.flushed() : undefined)
            else layout.addRow(row)
            onRow?.(writer.rowCount)
            await writer.flushed()
        }
        layout.finish()
        await writer.finish()
    } catch (error) {
        await writer.abort().catch(cleanUpError => mentionLeftover(error, cleanUpError))
        throw error
    }
    return bufferSink ? bufferSink.toBuffer() : outputPath as string
}

function widthOptions(options: HtmlConvertOptions): { autoWidth?: boolean, maxColumnWidth?: number } {
    return { autoWidth: options.autoWidth, maxColumnWidth: options.maxColumnWidth }
}

const DEFAULT_CHUNK_SIZE = 1000

function chunkSizeOf(options: StreamOptions): number {
    const chunkSize = options.chunkSize ?? DEFAULT_CHUNK_SIZE
    return chunkSize >= 1 ? chunkSize : DEFAULT_CHUNK_SIZE
}

function readTableRows(html: HtmlInput, richText: HtmlRichText | undefined): RowInput[] {
    const { rows, tableCount } = parseHtmlTables(html, undefined, false, richText)
    if (tableCount === 0) throw new Error('No table found in HTML')
    return rows
}

/** `code` lets a caller of the convert functions find a limit without a look at `cause`. */
function conversionError(prefix: string, error: unknown): Error {
    const wrapped = new Error(`${prefix}: ${error}`, { cause: error })
    return error instanceof WorkbookLimitError ? Object.assign(wrapped, { code: error.code }) : wrapped
}

export default class XlsxTools {
    /**
     * Converts the tables in an HTML string to an .xlsx file.
     * Without `outputPath`, the function returns a buffer that contains the file.
     */
    static async convert(html: HtmlInput, outputPath?: string, options: HtmlConvertOptions = {}): Promise<string | Buffer> {
        assertOptions(options, HTML_OPTIONS, 'convert')
        const budget = budgetOf(options.maxHtmlCells, 'maxHtmlCells')
        checkOutputPassword(options.password)
        assertRichTextOption(options.richText)
        try {
            return await writeTable(readTableRows(html, htmlRichText(options.richText)), outputPath, options, budget)
        } catch (error) {
            throw conversionError('Failed to convert HTML to Excel', error)
        }
    }

    /**
     * Converts the tables in an HTML string to an .xlsx file on disk.
     */
    static async convertToFile(html: HtmlInput, outputPath: string, options: HtmlConvertOptions = {}): Promise<string> {
        assertOptions(options, HTML_OPTIONS, 'convertToFile')
        return this.convert(html, outputPath, options) as Promise<string>
    }

    /**
     * Converts the tables in an HTML string to an .xlsx file in memory.
     */
    static async convertToBuffer(html: HtmlInput, options: HtmlConvertOptions = {}): Promise<Buffer> {
        assertOptions(options, HTML_OPTIONS, 'convertToBuffer')
        return this.convert(html, undefined, options) as Promise<Buffer>
    }

    /**
     * Converts the tables in an HTML string to an .xlsx file, and reports the progress.
     * The full HTML string stays in memory. For large exports, use `createXlsxWriter`.
     */
    static async convertStream(html: HtmlInput, outputPath?: string, options: StreamOptions = {}): Promise<string | Buffer> {
        assertOptions(options, HTML_STREAM_OPTIONS, 'convertStream')
        const chunkSize = chunkSizeOf(options)
        const budget = budgetOf(options.maxHtmlCells, 'maxHtmlCells')
        checkOutputPassword(options.password)
        assertRichTextOption(options.richText)
        let chunkNumber = 0
        let totalRows = 0
        try {
            const result = await writeTable(readTableRows(html, htmlRichText(options.richText, options.logger)), outputPath, options, budget, rowCount => {
                totalRows = rowCount
                if (rowCount % chunkSize === 0) options.onChunk?.(++chunkNumber, rowCount)
            })
            options.onComplete?.(totalRows, typeof result === 'string' ? result : undefined)
            return result
        } catch (error) {
            options.onError?.(error as Error)
            throw conversionError('Failed to convert HTML to Excel with streaming', error)
        }
    }

    /**
     * Makes a processor that receives HTML rows in batches. The calls are synchronous.
     * With an output path, the processor writes each row to disk at once, and memory use stays flat.
     * Without an output path, `finalize` returns a buffer, and the full file stays in memory.
     * For an async API with backpressure, use `createXlsxWriter`.
     */
    static createStreamProcessor(outputPath?: string, options: StreamOptions = {}): TableStreamProcessor {
        assertOptions(options, HTML_STREAM_OPTIONS, 'createStreamProcessor')
        const chunkSize = chunkSizeOf(options)
        const log = options.logger ?? (() => {})
        const budget = budgetOf(options.maxHtmlCells, 'maxHtmlCells')
        const outputFile = outputPath ? absolutePath(outputPath) : undefined
        let password = options.password
        checkOutputPassword(password)
        assertRichTextOption(options.richText)
        const richText = htmlRichText(options.richText, log)
        let session: { writer: WorkbookStreamWriter, layout: TableLayout, bufferSink?: BufferSink } | undefined
        let dataRows = 0
        let chunkNumber = 0

        const fail = (error: unknown): never => {
            session?.writer.abort().catch(() => {})
            options.onError?.(error as Error)
            throw error
        }

        const activeSession = () => {
            if (!session) throw new Error('Header must be processed before writing rows')
            return session
        }

        const addRows = (html: HtmlInput): number => {
            const { layout } = activeSession()
            const rows = parseHtmlRows(html, false, richText)
            for (const row of rows) layout.addRow(row, budget)
            dataRows += rows.length
            return rows.length
        }

        return {
            writeHeader: (headerHtml: HtmlInput) => {
                if (session) throw new Error('Header already processed')
                try {
                    assertSheetLayout(widthOptions(options))
                    const bufferSink = outputFile ? undefined : new BufferSink()
                    const sink = openOutput(() => bufferSink ?? openFileOutput(outputFile as string, { syncWrites: true }), password)
                    password = undefined
                    const writer = new WorkbookStreamWriter(sink, widthOptions(options))
                    session = { writer, layout: new TableLayout(writer, options), bufferSink }
                    const rows = asHeaderRows(parseHtmlRows(headerHtml, false, richText))
                    for (const row of rows) session.layout.addRow(row, budget)
                    log(`Header rows: ${rows.length}`)
                } catch (error) {
                    fail(error)
                }
            },
            writeRow: (rowHtml: HtmlInput) => {
                try {
                    const before = dataRows
                    addRows(rowHtml)
                    if (Math.floor(dataRows / chunkSize) > Math.floor(before / chunkSize)) {
                        options.onChunk?.(++chunkNumber, dataRows)
                    }
                } catch (error) {
                    fail(error)
                }
            },
            writeChunk: (htmlChunk: HtmlInput) => {
                try {
                    addRows(htmlChunk)
                    options.onChunk?.(++chunkNumber, dataRows)
                } catch (error) {
                    fail(error)
                }
            },
            finalize: async () => {
                if (!session) throw new Error('No header data processed')
                const { writer, layout, bufferSink } = session
                try {
                    layout.finish()
                    const { rows } = await writer.finish()
                    log(`Export complete: ${rows} rows`)
                    options.onComplete?.(rows, outputPath)
                    return bufferSink ? bufferSink.toBuffer() : outputPath as string
                } catch (error) {
                    return fail(error)
                }
            },
            abort: async (error?: Error) => {
                const current = session
                if (!current) return
                if (error) log(`Export stopped: ${error.message}`)
                await current.writer.abort(error)
            },
            getProcessedRows: () => dataRows
        }
    }
}

export const convert = XlsxTools.convert.bind(XlsxTools)
export const convertToFile = XlsxTools.convertToFile.bind(XlsxTools)
export const convertToBuffer = XlsxTools.convertToBuffer.bind(XlsxTools)
export const convertStream = XlsxTools.convertStream.bind(XlsxTools)
export const createStreamProcessor = XlsxTools.createStreamProcessor.bind(XlsxTools)

/** @deprecated Use `XlsxTools`. This old name stays so that existing code continues to work. */
export const TableToXlsx = XlsxTools

export { XlsxTools }
