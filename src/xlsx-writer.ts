import { Writable } from 'stream'
import { ByteSink, FileStreamSink, WritableSink } from './byte-sink'
import { parseHtmlRows } from './html-rows'
import { HtmlFragment, HtmlInput } from './html-template'
import { RowInput, TableLayout } from './table-layout'
import { EXCEL_MAX_ROWS, SheetRowLimitError, WorkbookStreamWriter, assertSheetName } from './workbook-writer'

export interface XlsxWriterOptions {
    /** The name of the sheet. The default is "Sheet1". */
    sheetName?: string
    /** The number of rows that the writer uses to calculate the column widths. The default is 1000. */
    widthSampleRows?: number
    /** The number of data rows that you expect. If this number is more than the sheet limit, the writer fails before it writes data. */
    expectedRows?: number
    /** The maximum number of rows in the sheet. The default and the maximum is 1,048,576. Use a smaller value to test the limit. */
    maxRows?: number
    /** A function that receives progress messages. The writer does not write to the console. */
    logger?: (message: string) => void
}

export interface XlsxWriteResult {
    /** The number of rows in the sheet, with the header rows. */
    rows: number
}

/**
 * A writer that makes one .xlsx file from rows that you send in batches.
 * Memory use does not increase with the number of rows.
 */
export interface XlsxWriter {
    /** Writes the header rows. Call this one time, before the data rows. */
    writeHeader(header: HtmlInput | RowInput[]): Promise<void>
    /** Writes data rows. The promise resolves when the output accepts the data. */
    writeRows(rows: RowInput[]): Promise<void>
    /** Writes data rows from an HTML fragment that contains `<tr>` elements. */
    writeChunk(html: HtmlInput): Promise<void>
    /** Completes the file. Call this one time, after the last row. */
    end(): Promise<XlsxWriteResult>
    /** Stops the export. Removes the partial file, or closes the output stream. */
    abort(error?: Error): Promise<void>
    /** The number of rows in the sheet now, with the header rows. */
    readonly rowCount: number
}

export function assertExpectedRows(expectedRows: number | undefined, maxRows: number): void {
    if (expectedRows !== undefined && expectedRows > maxRows) {
        throw new SheetRowLimitError(maxRows, expectedRows)
    }
}

class StreamingXlsxWriter implements XlsxWriter {
    private readonly writer: WorkbookStreamWriter
    private readonly layout: TableLayout
    private readonly log: (message: string) => void
    private headerWritten = false
    private dataWritten = false
    private closed = false
    private nextProgressRow = 100000

    constructor(sink: ByteSink, private readonly options: XlsxWriterOptions, private readonly maxRows: number) {
        this.writer = new WorkbookStreamWriter(sink, { ...options, maxRows })
        this.layout = new TableLayout(this.writer)
        this.log = options.logger ?? (() => {})
    }

    get rowCount(): number {
        return this.writer.rowCount
    }

    async writeHeader(header: HtmlInput | RowInput[]): Promise<void> {
        if (this.headerWritten) throw new Error('The header is already written')
        if (this.dataWritten) throw new Error('Write the header before the data rows')
        this.headerWritten = true
        await this.guard(async () => {
            const rows = typeof header === 'string' || header instanceof HtmlFragment ? parseHtmlRows(header) : header
            assertExpectedRows(this.options.expectedRows === undefined ? undefined : this.options.expectedRows + rows.length, this.maxRows)
            await this.addRows(rows)
        })
    }

    async writeRows(rows: RowInput[]): Promise<void> {
        this.dataWritten = true
        await this.guard(() => this.addRows(rows))
    }

    async writeChunk(html: HtmlInput): Promise<void> {
        this.dataWritten = true
        await this.guard(() => this.addRows(parseHtmlRows(html)))
    }

    async end(): Promise<XlsxWriteResult> {
        return this.guard(async () => {
            this.layout.finish()
            this.closed = true
            const result = await this.writer.finish()
            this.log(`Export complete: ${result.rows} rows`)
            return result
        })
    }

    async abort(error?: Error): Promise<void> {
        this.closed = true
        if (error) this.log(`Export stopped: ${error.message}`)
        await this.writer.abort()
    }

    private async addRows(rows: RowInput[]): Promise<void> {
        if (this.closed) throw new Error('The writer is closed')
        for (const row of rows) this.layout.addRow(row)
        if (this.writer.rowCount >= this.nextProgressRow) {
            this.log(`Rows written: ${this.writer.rowCount}`)
            this.nextProgressRow += 100000
        }
        await this.writer.flushed()
    }

    private async guard<T>(operation: () => Promise<T>): Promise<T> {
        try {
            return await operation()
        } catch (error) {
            await this.abort(error as Error).catch(() => {})
            throw error
        }
    }
}

/**
 * Makes a writer that streams an .xlsx file to a file path or to a Node.js `Writable`.
 *
 * `output` is a file path or a `Writable`, for example an HTTP response or an S3 upload stream.
 * The writer opens the output at once. Always call `end()` or `abort()`.
 * @throws SheetRowLimitError If `options.expectedRows` is more than the sheet limit. The writer does not write data in this case.
 *
 * @example
 * const writer = createXlsxWriter('report.xlsx')
 * await writer.writeHeader('<tr><th>ID</th><th>Name</th></tr>')
 * for await (const batch of batches) await writer.writeRows(batch)
 * await writer.end()
 */
export function createXlsxWriter(output: string | Writable, options: XlsxWriterOptions = {}): XlsxWriter {
    const maxRows = Math.min(options.maxRows ?? EXCEL_MAX_ROWS, EXCEL_MAX_ROWS)
    assertExpectedRows(options.expectedRows, maxRows)
    if (options.sheetName !== undefined) assertSheetName(options.sheetName)
    const sink = typeof output === 'string' ? new FileStreamSink(output) : new WritableSink(output)
    return new StreamingXlsxWriter(sink, options, maxRows)
}
