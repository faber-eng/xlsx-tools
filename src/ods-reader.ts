import { ReadCellValue } from './object-values'
import { Budget } from './limits'
import { NamespaceScanner } from './namespace-scanner'
import { OdsRanges } from './ods-content'
import { CONTENT_PART } from './ods-index'
import { decodeOdsText, OdsContent, odsView, readOdsDurationStyles, readOdsIndex } from './ods-package'
import { OdsRowsHandler, yieldOdsRows } from './ods-rows'
import { ODS_NAMESPACES } from './ods-spaces'
import type { TextBudget } from './sheet-rows'
import { removeTemporaryDirectory } from './workbook-source'
import { XlsxReadError } from './xlsx-read-error'
import { FormulaReadOptions, keyedRows, objectOf, RawWorkbook, ReadObject, ReadOptions, ReadRow, resolveSheetIndex, SheetInfo, validateReadOptions } from './xlsx-reader'
import type { StreamRegistry, ZipArchive, ZipEntry } from './zip-reader'

/** Reads an OpenDocument spreadsheet (`.ods`). It never loads the file: a pre-pass finds the byte range of each sheet in `content.xml`. */
export class OdsWorkbookReader implements RawWorkbook {
    cellBudget: Budget | undefined
    readonly format = 'ods' as const
    readonly sheets: readonly SheetInfo[]
    private readonly ranges: OdsRanges
    private closing: Promise<void> | undefined
    private durationStyles: Promise<ReadonlySet<string> | undefined> | undefined

    private constructor(
        private readonly archive: ZipArchive,
        private readonly content: OdsContent,
        private readonly registry: StreamRegistry,
        private readonly temporaryDirectory: string | undefined,
        private readonly text: TextBudget | undefined
    ) {
        const sheets: SheetInfo[] = []
        for (let index = 0; index < content.sheets.length; index++) {
            const { name, state } = content.sheets[index]
            sheets.push({ name, index, state, type: 'worksheet' })
        }
        this.sheets = sheets
        this.ranges = new OdsRanges(archive, content.entry, registry)
    }

    static async open(archive: ZipArchive, entry: ZipEntry, registry: StreamRegistry, temporaryDirectory: string | undefined, text: TextBudget | undefined): Promise<OdsWorkbookReader> {
        return new OdsWorkbookReader(archive, await readOdsIndex(archive, entry, registry), registry, temporaryDirectory, text)
    }

    /** `formulas: true` gives the results of the formulas, as for `.xls` files. */
    async *rows(sheet?: string | number, options: ReadOptions & FormulaReadOptions = {}): AsyncGenerator<ReadRow, void, undefined> {
        if (this.registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        validateReadOptions(options)
        const { start, end } = this.content.sheets[resolveSheetIndex(this.sheets, sheet)]
        const dates = options.dates !== false
        if (dates && this.durationStyles === undefined) this.durationStyles = readOdsDurationStyles(this.archive, this.registry, this.content.styles)
        const handler = new OdsRowsHandler({
            dates,
            durationStyles: dates ? await this.durationStyles : undefined,
            dateTimeZone: options.dateTimeZone ?? 'local',
            blankRows: options.blankRows === true
        })
        const scanner = new NamespaceScanner(handler, CONTENT_PART, {
            namespaces: ODS_NAMESPACES, rawDecoder: decodeOdsText, baseOffset: start, scope: this.content.scope
        })
        handler.scanner = scanner
        const blocks = this.ranges.blocks(start, end)
        try {
            for await (const block of blocks) {
                this.archive.spendInflatedBytes(block.length)
                scanner.write(odsView(block))
                for (;;) {
                    if (handler.queue.length > 0) yield* yieldOdsRows(handler.queue, this.cellBudget, this.text)
                    handler.drained()
                    if (!scanner.paused) break
                    scanner.resume()
                }
            }
            scanner.end()
            if (handler.tableEnd !== end) throw new XlsxReadError('BAD_XML', `${CONTENT_PART} is not valid XML: a table does not end where the sheet ends`)
        } finally {
            await blocks.return(undefined)
        }
    }

    async *objects(sheet?: string | number, options: ReadOptions & { headerRow?: number } & FormulaReadOptions = {}): AsyncGenerator<ReadObject, void, undefined> {
        const keyed = keyedRows<ReadCellValue>(this.rows(sheet, options), options.headerRow)
        try {
            for await (const row of keyed) yield objectOf(row.keys, row.values) as ReadObject
        } finally {
            await keyed.return(undefined)
        }
    }

    close(): Promise<void> {
        if (this.closing === undefined) this.closing = this.closeAll()
        return this.closing
    }

    private async closeAll(): Promise<void> {
        this.registry.closed = true
        const open: Promise<void>[] = []
        for (const stream of this.registry.streams) {
            if (!(stream.destroyed && stream.closed)) open.push(new Promise(resolve => { stream.once('close', () => resolve()) }))
            stream.destroy()
        }
        await Promise.all(open)
        try {
            await this.ranges.close()
        } finally {
            if (this.temporaryDirectory !== undefined) await removeTemporaryDirectory(this.temporaryDirectory)
        }
    }
}
