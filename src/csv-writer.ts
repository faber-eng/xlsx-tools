import { Writable } from 'stream'
import { mentionLeftover, openFileOutput } from './file-output'
import { DateTimeZone } from './cell-values'
import { ByteSink, WritableSink } from './byte-sink'
import { ConvertError } from './convert-error'
import { CSV_WRITER_OPTIONS, assertOptions } from './option-names'
import { assertDestination, TEXT_FLUSH_CHARS } from './text-output'
import { CsvFieldWriter, checkedDelimiter } from './value-text'

const MAX_CSV_FIELDS = 16384
const BYTE_ORDER_MARK = '\uFEFF'

export type CsvValue = string | number | bigint | boolean | Date | null | undefined

export interface CsvWriterOptions {
    /** One character that separates the fields. It cannot be a quote, CR or LF. The default is a comma. */
    delimiter?: string
    /** Writes the UTF-8 byte order mark first, so that Excel opens the file as UTF-8. The default is true. */
    bom?: boolean
    /**
     * Puts a `'` before a text that starts with `=`, `+`, `-`, `@`, a tab or a CR (CSV injection guard).
     * Numbers, bigints, booleans and dates are not changed. The default is true.
     */
    escapeFormulas?: boolean
    /** The line end. The default is `'\r\n'`, as RFC 4180 says. */
    lineEnding?: '\r\n' | '\n'
    /** The time zone that gives the date and the time of a `Date`. The default is `'local'`. */
    dateTimeZone?: DateTimeZone
}

export interface CsvWriteResult {
    /** The number of rows that the writer wrote. */
    rows: number
    /** The number of bytes that the writer sent to the output, with the byte order mark. */
    bytes: number
}

/**
 * A writer that makes one CSV file from rows that you send one by one or in batches.
 * Memory use does not increase with the number of rows.
 */
export interface CsvWriter {
    /** Writes one row. The promise resolves when the output accepts the data. Await it before you send the next row. */
    addRow(values: readonly CsvValue[]): Promise<void>
    /** Writes the rows of a batch, in order. The promise resolves when the output accepts the data. */
    addRows(rows: readonly (readonly CsvValue[])[]): Promise<void>
    /** Completes the file. Call this one time, after the last row. */
    end(): Promise<CsvWriteResult>
    /** Stops the export. An old file at the path does not change. An output stream is destroyed with `error`, so that the reader gets an error and not a complete file. */
    abort(error?: Error): Promise<void>
    /** The number of rows that the writer wrote so far. */
    readonly rowCount: number
}

function checkedLineEnding(lineEnding: unknown): '\r\n' | '\n' {
    if (lineEnding === undefined) return '\r\n'
    if (lineEnding !== '\r\n' && lineEnding !== '\n') throw new ConvertError('BAD_OPTION', 'The lineEnding option must be "\\r\\n" or "\\n"')
    return lineEnding
}

function checkedFlag(value: unknown, name: string): boolean {
    if (value === undefined) return true
    if (typeof value !== 'boolean') throw new ConvertError('BAD_OPTION', `The ${name} option must be true or false`)
    return value
}

function checkedTimeZone(value: unknown): DateTimeZone {
    if (value === undefined) return 'local'
    if (value !== 'local' && value !== 'utc') throw new ConvertError('BAD_OPTION', 'The dateTimeZone option must be "local" or "utc"')
    return value
}

class StreamingCsvWriter implements CsvWriter {
    private queue: Promise<unknown> = Promise.resolve()
    private pending: string
    private rows = 0
    private bytes = 0
    private closed = false
    private finished = false
    private stopping: Promise<void> | undefined

    constructor(
        private readonly sink: ByteSink,
        private readonly fields: CsvFieldWriter,
        bom: boolean
    ) {
        this.pending = bom ? BYTE_ORDER_MARK : ''
    }

    get rowCount(): number {
        return this.rows
    }

    addRow(values: readonly CsvValue[]): Promise<void> {
        return this.guard(() => this.append(values))
    }

    addRows(rows: readonly (readonly CsvValue[])[]): Promise<void> {
        return this.guard(async () => {
            for (let index = 0; index < rows.length; index++) await this.append(rows[index])
        })
    }

    end(): Promise<CsvWriteResult> {
        return this.guard(async () => {
            this.closed = true
            this.send()
            await this.sink.flushed()
            await this.sink.close()
            this.finished = true
            return { rows: this.rows, bytes: this.bytes }
        })
    }

    abort(error?: Error): Promise<void> {
        if (this.stopping !== undefined) return this.stopping
        const stopped = this.stop(error)
        if (this.sink.isPath) this.stopping = stopped.catch(() => {})
        return stopped
    }

    private async stop(error?: Error): Promise<void> {
        if (this.finished) return
        this.closed = true
        this.finished = true
        this.pending = ''
        await this.sink.abort(error)
    }

    private assertOpen(): void {
        if (this.closed) throw new Error('The writer is closed')
    }

    private async append(values: readonly CsvValue[]): Promise<void> {
        this.assertOpen()
        if (!Array.isArray(values)) throw new TypeError('A row must be an array of values')
        if (values.length > MAX_CSV_FIELDS) {
            throw new ConvertError('TOO_MANY_FIELDS', `Row ${this.rows + 1} has more than ${MAX_CSV_FIELDS} fields. Excel cannot show more columns.`, this.rows + 1)
        }
        try {
            this.pending += this.fields.row(values)
        } catch (error) {
            if (error instanceof ConvertError && error.code === 'BAD_VALUE') throw new ConvertError('BAD_VALUE', `Row ${this.rows + 1}: ${error.message}`, this.rows + 1)
            throw error
        }
        this.rows++
        if (this.pending.length >= TEXT_FLUSH_CHARS) this.send()
        await this.sink.flushed()
    }

    private send(): void {
        if (this.pending.length === 0) return
        const bytes = Buffer.from(this.pending, 'utf8')
        this.pending = ''
        this.bytes += bytes.length
        this.sink.write(bytes)
    }

    private guard<T>(operation: () => Promise<T>): Promise<T> {
        const result = this.queue.then(() => this.runGuarded(operation))
        this.queue = result.catch(() => {})
        return result
    }

    private async runGuarded<T>(operation: () => Promise<T>): Promise<T> {
        this.assertOpen()
        try {
            return await operation()
        } catch (error) {
            if (!this.finished) await this.abort(error as Error).catch(cleanUpError => mentionLeftover(error, cleanUpError))
            throw error
        }
    }
}

/**
 * Makes a writer that streams a CSV file to a file path or to a Node.js `Writable`.
 *
 * `output` is a file path or a `Writable`, for example an HTTP response. The writer opens the output at once. An old file at a path stays until `end()` completes.
 * Always call `end()` or `abort()`. After `end()`, after `abort()` and after an error, each call rejects with an error.
 *
 * A value has the same text as in `xlsxToCsv`: a number is `String(number)` (`NaN` and `Infinity` too), a boolean is `TRUE` or `FALSE`,
 * a date is `YYYY-MM-DD` or `YYYY-MM-DD HH:MM:SS`, and `null` and `undefined` are empty fields.
 * A field gets quotes when it contains the delimiter, a quote, CR or LF, or when it starts or ends with a space.
 * @throws ConvertError With `BAD_OPTION` for a bad option, `TOO_MANY_FIELDS` for a row with more than 16,384 fields, `BAD_VALUE` for a value of another type.
 *
 * @example
 * const writer = createCsvWriter('report.csv')
 * await writer.addRow(['ID', 'Name'])
 * for (const customer of customers) await writer.addRow([customer.id, customer.name])
 * await writer.end()
 */
export function createCsvWriter(output: string | Writable, options: CsvWriterOptions = {}): CsvWriter {
    assertDestination(output)
    assertOptions(options, CSV_WRITER_OPTIONS, 'createCsvWriter')
    const delimiter = checkedDelimiter(options.delimiter ?? ',')
    const eol = checkedLineEnding(options.lineEnding)
    const bom = checkedFlag(options.bom, 'bom')
    const escapeFormulas = checkedFlag(options.escapeFormulas, 'escapeFormulas')
    const timeZone = checkedTimeZone(options.dateTimeZone)
    const sink = typeof output === 'string' ? openFileOutput(output) : new WritableSink(output)
    return new StreamingCsvWriter(sink, new CsvFieldWriter({ delimiter, eol, escapeFormulas, timeZone }), bom)
}
