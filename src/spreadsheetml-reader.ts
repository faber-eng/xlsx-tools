import { ReadCellValue } from './object-values'
import { RowQueue, yieldQueued } from './row-queue'
import { SpreadsheetMlIndexHandler } from './spreadsheetml-index'
import { SpreadsheetMlConversion, SpreadsheetMlRowsHandler } from './spreadsheetml-rows'
import { Budget } from './limits'
import { TextBudget } from './sheet-rows'
import { eightBit, openTextFile, TextFile } from './text-file'
import { decodeLatin1View } from './latin1-view'
import { rangeChunks, TextReadBudget } from './text-range'
import type { DetectedSource, OpenedSource } from './workbook-source'
import { XlsxReadError } from './xlsx-read-error'
import {
    FormulaReadOptions, ReadObject, ReadOptions, ReadRow, SheetInfo, RawWorkbook, keyedRows, objectOf, resolveSheetIndex, validateReadOptions
} from './xlsx-reader'
import { XmlScanner } from './xml-scanner'
import type { StreamRegistry } from './zip-reader'

const PART_NAME = 'The file'

export function assertNoNul(view: string): void {
    if (view.indexOf('\u0000') !== -1) throw new XlsxReadError('BAD_XML', `${PART_NAME} is not valid XML: it has a NUL character.`)
}

export async function* settleQueue(scanner: XmlScanner, queue: RowQueue<ReadCellValue>, cellBudget: Budget | undefined): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined> {
    for (;;) {
        yield* yieldQueued(queue, cellBudget)
        queue.drain()
        if (!scanner.paused) return
        scanner.resume()
    }
}

/** Reads a SpreadsheetML 2003 file (Excel "XML Spreadsheet 2003"). It never loads the file: a pre-pass finds the byte range of each sheet. */
export class SpreadsheetMlWorkbookReader implements RawWorkbook {
    cellBudget: Budget | undefined
    readonly format = 'spreadsheetml' as const
    readonly sheets: readonly SheetInfo[]
    private readonly registry: StreamRegistry = { streams: new Set(), closed: false }
    private closing: Promise<void> | undefined

    private constructor(
        private readonly file: TextFile,
        private readonly index: SpreadsheetMlIndexHandler,
        private readonly budget: TextReadBudget | undefined,
        private readonly text: TextBudget | undefined
    ) {
        const sheets: SheetInfo[] = []
        for (let position = 0; position < index.names.length; position++) {
            sheets.push({ name: index.names[position], index: position, state: index.states[position], type: 'worksheet' })
        }
        this.sheets = sheets
    }

    static async open(opened: OpenedSource, detected: DetectedSource, limit: number | undefined, text: TextBudget | undefined): Promise<SpreadsheetMlWorkbookReader> {
        const budget: TextReadBudget | undefined = limit === undefined ? undefined : { limit, remaining: limit }
        const file = await openTextFile(opened, detected, budget)
        try {
            const index = new SpreadsheetMlIndexHandler()
            const scanner = new XmlScanner(index, PART_NAME, { rawDecoder: view => decodeLatin1View(view, eightBit(file)), baseOffset: file.start })
            index.scanner = scanner
            const registry: StreamRegistry = { streams: new Set(), closed: false }
            for await (const block of rangeChunks(file.access, file.start, file.end, budget, registry)) {
                const view = block.toString('latin1')
                assertNoNul(view)
                scanner.write(view)
            }
            scanner.end()
            return new SpreadsheetMlWorkbookReader(file, index, budget, text)
        } catch (error) {
            await file.close()
            throw error
        }
    }

    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: true }): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: false }): AsyncGenerator<ReadRow, void, undefined>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: boolean }): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined>
    rows(sheet?: string | number, options?: ReadOptions): AsyncGenerator<ReadRow, void, undefined>
    async *rows(sheet?: string | number, options: ReadOptions & FormulaReadOptions = {}): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined> {
        if (this.registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        validateReadOptions(options)
        const position = resolveSheetIndex(this.sheets, sheet)
        const conversion: SpreadsheetMlConversion = {
            text: this.text,
            styles: options.dates === false ? undefined : this.index.timeStyles,
            date1904: this.index.date1904,
            dates: options.dates !== false,
            dateTimeZone: options.dateTimeZone ?? 'local',
            blankRows: options.blankRows === true,
            formulas: options.formulas === true
        }
        const handler = new SpreadsheetMlRowsHandler(conversion)
        const file = this.file
        const scanner = new XmlScanner(handler, PART_NAME, {
            rawDecoder: view => decodeLatin1View(view, eightBit(file)),
            baseOffset: this.index.starts[position]
        })
        handler.scanner = scanner
        const chunks = rangeChunks(file.access, this.index.starts[position], this.index.ends[position], this.budget, this.registry)
        try {
            for await (const block of chunks) {
                const view = block.toString('latin1')
                assertNoNul(view)
                scanner.write(view)
                yield* settleQueue(scanner, handler.queue, this.cellBudget)
                if (handler.finished) return
            }
            scanner.end()
        } finally {
            await chunks.return(undefined)
        }
    }

    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: true }): AsyncGenerator<ReadObject<ReadCellValue>, void, undefined>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: false }): AsyncGenerator<ReadObject, void, undefined>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: boolean }): AsyncGenerator<ReadObject<ReadCellValue>, void, undefined>
    objects(sheet?: string | number, options?: ReadOptions & { headerRow?: number }): AsyncGenerator<ReadObject, void, undefined>
    async *objects(sheet?: string | number, options: ReadOptions & { headerRow?: number } & FormulaReadOptions = {}): AsyncGenerator<ReadObject<ReadCellValue>, void, undefined> {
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
