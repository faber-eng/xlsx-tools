import { HtmlClassFormats } from './html-number-formats'
import { HtmlConversion, HtmlTableRows, newTyping } from './html-table-rows'
import { HtmlTableListener, HtmlTableTracker } from './html-table-tracker'
import { HtmlAttributes, HtmlTokenHandler, HtmlTokenizer } from './html-tokenizer'
import { yieldQueued } from './row-queue'
import { MAX_SHEETS } from './xlsx-reader'
import { Budget } from './limits'
import { TextBudget } from './sheet-rows'
import { eightBit, openTextFile, TextFile } from './text-file'
import { rangeChunks, TextReadBudget } from './text-range'
import type { DetectedSource, OpenedSource } from './workbook-source'
import { XlsxReadError } from './xlsx-read-error'
import { ReadObject, ReadOptions, ReadRow, SheetInfo, RawWorkbook, keyedRows, objectOf, resolveSheetIndex, validateReadOptions } from './xlsx-reader'
import type { StreamRegistry } from './zip-reader'

export const FRAMES_MESSAGE =
    'The file is the main page of an Excel web page with frames. The data is in the files of the folder next to it, for example sheet001.htm. Open the file in Excel and save it as .xlsx.'
export const NO_TABLE_MESSAGE = 'The file is an HTML page with no table. The reader reads the <table> elements of an HTML file.'

const INDEX_TAGS: ReadonlySet<string> = new Set(['meta', 'frameset'])
const ROW_TAGS: ReadonlySet<string> = new Set(['td', 'th', 'tr'])

/** The pre-pass over an HTML file. It keeps the byte range of each table and the number formats of the CSS classes. */
class HtmlIndexHandler implements HtmlTokenHandler, HtmlTableListener {
    wantsText = false
    readonly pauseRequested = false
    readonly formats = new HtmlClassFormats()
    framesetSeen = false
    starts: Float64Array = new Float64Array(16)
    ends: Float64Array = new Float64Array(16)
    count = 0
    readonly tracker = new HtmlTableTracker(this)
    private readonly stack: number[] = []

    startTag(name: string, attributes: HtmlAttributes | undefined, offset: number): void {
        if (name === 'frameset') this.framesetSeen = true
        else if (name === 'meta' && attributes !== undefined) {
            const meta = attributes.get('name')
            if (meta !== undefined && meta.trim().toLowerCase() === 'excel workbook frameset') this.framesetSeen = true
        }
        this.tracker.startTag(name, attributes, offset)
    }

    endTag(name: string, offset: number, endOffset: number): void {
        this.tracker.endTag(name, offset, endOffset)
    }

    text(_text: string): void {}

    styleText(text: string): void {
        this.formats.addStyleText(text)
    }

    tableOpen(_depth: number, offset: number): void {
        if (this.count >= MAX_SHEETS) throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_SHEETS} sheets`)
        if (this.count >= this.starts.length) {
            this.starts = grown(this.starts)
            this.ends = grown(this.ends)
        }
        this.starts[this.count] = offset
        this.stack.push(this.count)
        this.count++
    }

    tableClose(_depth: number, endOffset: number): void {
        const index = this.stack.pop() as number
        this.ends[index] = endOffset
    }

    rowOpen(_depth: number): void {}
    rowClose(_depth: number): void {}
    cellOpen(_depth: number, _name: string, _attributes: HtmlAttributes | undefined): void {}
    cellClose(_depth: number): void {}
}

function grown(source: Float64Array): Float64Array {
    const result = new Float64Array(source.length * 2)
    result.set(source)
    return result
}

/** Reads the `<table>` elements of an HTML file. Each table is one sheet. A pre-pass finds the byte range of each table. */
export class HtmlWorkbookReader implements RawWorkbook {
    cellBudget: Budget | undefined
    readonly format = 'html' as const
    readonly sheets: readonly SheetInfo[]
    private readonly registry: StreamRegistry = { streams: new Set(), closed: false }
    private closing: Promise<void> | undefined

    private constructor(
        private readonly file: TextFile,
        private readonly starts: Float64Array,
        private readonly ends: Float64Array,
        private readonly formats: HtmlClassFormats,
        private readonly budget: TextReadBudget | undefined,
        private readonly text: TextBudget | undefined,
        count: number
    ) {
        const sheets: SheetInfo[] = []
        for (let index = 0; index < count; index++) sheets.push({ name: `Table${index + 1}`, index, state: 'visible', type: 'worksheet' })
        this.sheets = sheets
    }

    static async open(opened: OpenedSource, detected: DetectedSource, limit: number | undefined, text: TextBudget | undefined): Promise<HtmlWorkbookReader> {
        const budget: TextReadBudget | undefined = limit === undefined ? undefined : { limit, remaining: limit }
        const file = await openTextFile(opened, detected, budget)
        try {
            const index = new HtmlIndexHandler()
            const tokenizer = new HtmlTokenizer(index, eightBit(file), INDEX_TAGS, file.start)
            const registry: StreamRegistry = { streams: new Set(), closed: false }
            for await (const block of rangeChunks(file.access, file.start, file.end, budget, registry)) {
                tokenizer.write(block.toString('latin1'))
                if (tokenizer.paused) tokenizer.resume()
            }
            tokenizer.end()
            index.tracker.finish(file.end)
            if (index.count === 0) {
                throw new XlsxReadError('UNSUPPORTED', index.framesetSeen ? FRAMES_MESSAGE : NO_TABLE_MESSAGE)
            }
            return new HtmlWorkbookReader(file, index.starts, index.ends, index.formats, budget, text, index.count)
        } catch (error) {
            await file.close()
            throw error
        }
    }

    async *rows(sheet?: string | number, options: ReadOptions = {}): AsyncGenerator<ReadRow, void, undefined> {
        if (this.registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        validateReadOptions(options)
        const position = resolveSheetIndex(this.sheets, sheet)
        const conversion: HtmlConversion = {
            text: this.text,
            typing: newTyping(options.types !== false, options.dates !== false, options.dateTimeZone ?? 'local'),
            formats: this.formats
        }
        const handler = new HtmlTableRows(conversion)
        const start = this.starts[position]
        const end = this.ends[position]
        const tokenizer = new HtmlTokenizer(handler, eightBit(this.file), ROW_TAGS, start)
        const chunks = rangeChunks(this.file.access, start, end, this.budget, this.registry)
        try {
            for await (const block of chunks) {
                tokenizer.write(block.toString('latin1'))
                for (;;) {
                    yield* yieldQueued(handler.queue, this.cellBudget)
                    handler.queue.drain()
                    if (!tokenizer.paused) break
                    tokenizer.resume()
                }
            }
            tokenizer.end()
            handler.finish(end)
            yield* yieldQueued(handler.queue, this.cellBudget)
            handler.queue.drain()
        } finally {
            await chunks.return(undefined)
        }
    }

    async *objects(sheet?: string | number, options: ReadOptions & { headerRow?: number } = {}): AsyncGenerator<ReadObject, void, undefined> {
        const keyed = keyedRows(this.rows(sheet, options), options.headerRow)
        try {
            for await (const row of keyed) yield objectOf(row.keys, row.values)
        } finally {
            await keyed.return(undefined)
        }
    }

    close(): Promise<void> {
        if (this.closing === undefined) {
            this.registry.closed = true
            this.closing = this.file.close()
        }
        return this.closing
    }
}
