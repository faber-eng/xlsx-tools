import { BiffRecordReader } from './biff-records'
import { CompoundFile, ReadBudget, budgetError } from './cfb-reader'
import { CellValue } from './cell-values'
import { BufferRandomAccess, FileRandomAccess, RandomAccess } from './random-access'
import { Budget, spendSlots } from './limits'
import { RowConversion, TextBudget } from './sheet-rows'
import { OpenedSource } from './workbook-source'
import {
    XlsGlobals, XlsGlobalsData, SHEET_KIND_WORKSHEET, loadXlsGlobalsData, readXlsGlobals, workbookChunks
} from './xls-globals'
import { XlsSheetRows } from './xls-sheet-rows'
import {
    ReadObject, ReadOptions, ReadRow, SheetInfo, RawWorkbook, keyedRows, notWorksheetError, objectOf, resolveSheetIndex, validateReadOptions
} from './xlsx-reader'
import { XlsxReadError } from './xlsx-read-error'
import { StreamRegistry } from './zip-reader'

export async function openAccess(opened: OpenedSource): Promise<RandomAccess> {
    if (opened.buffer !== undefined) return new BufferRandomAccess(opened.buffer)
    return FileRandomAccess.open(opened.path as string, opened.size)
}

/** Reads an Excel 97-2003 .xls file (BIFF8) with random access to the compound file. It never loads the file. */
export class XlsWorkbookReader implements RawWorkbook {
    cellBudget: Budget | undefined
    readonly format = 'xls' as const
    private data: Promise<XlsGlobalsData> | undefined
    private closing: Promise<void> | undefined

    private constructor(
        private readonly opened: OpenedSource,
        private readonly access: RandomAccess,
        private readonly file: CompoundFile,
        private readonly globals: XlsGlobals,
        private readonly budget: ReadBudget | undefined,
        private readonly registry: StreamRegistry,
        private readonly text: TextBudget | undefined
    ) {
        this.sheets = globals.sheets
    }

    readonly sheets: readonly SheetInfo[]

    /** It owns `access` after it returns. When it throws, the caller closes `access`. */
    static async open(
        opened: OpenedSource, access: RandomAccess, file: CompoundFile, limit: number | undefined, text: TextBudget | undefined,
        password: string | undefined
    ): Promise<XlsWorkbookReader> {
        const budget: ReadBudget | undefined = limit === undefined ? undefined : { limit, remaining: limit }
        if (budget !== undefined && file.workbook.size > budget.remaining) throw budgetError(budget)
        const registry: StreamRegistry = { streams: new Set(), closed: false }
        const globals = await readXlsGlobals(file, registry, budget, password)
        return new XlsWorkbookReader(opened, access, file, globals, budget, registry, text)
    }

    private loadData(limit: number): Promise<XlsGlobalsData> {
        if (this.data === undefined) {
            this.data = loadXlsGlobalsData(this.file, this.globals, limit, this.registry, this.budget)
            this.data.catch(() => { this.data = undefined })
        }
        return this.data
    }

    async *rows(sheet?: string | number, options: ReadOptions = {}): AsyncGenerator<ReadRow, void, undefined> {
        if (this.registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        const limit = validateReadOptions(options)
        const index = resolveSheetIndex(this.sheets, sheet)
        const name = this.sheets[index].name
        if (this.globals.sheetKinds[index] !== SHEET_KIND_WORKSHEET) throw notWorksheetError(this.sheets[index])
        const data = await this.loadData(limit)
        if (data.strings !== undefined && data.strings.exceeds(limit)) {
            throw new XlsxReadError('LIMIT',
                `The shared string table uses ${data.strings.bytes} bytes, more than the limit of ${limit} bytes. Set the maxSharedStringBytes option to a higher value.`)
        }
        const conversion: RowConversion = {
            text: this.text,
            strings: data.strings,
            dateStyles: options.dates === false ? undefined : data.dateStyles,
            date1904: this.globals.date1904,
            dateTimeZone: options.dateTimeZone ?? 'local',
            blankRows: options.blankRows === true
        }
        const offset = this.globals.sheetOffsets[index]
        const stream = this.file.workbook
        const end = this.globals.sheetEnds[index]
        const handler = new XlsSheetRows(conversion, name)
        const reader = new BiffRecordReader(handler, stream.name, offset)
        const chunks = workbookChunks(this.file, offset, this.registry, this.budget, this.globals.encryption, end)
        try {
            for await (const chunk of chunks) {
                reader.write(chunk)
                const count = handler.queueNumbers.length
                if (count > 0) {
                    let previous = handler.queueNumbers[0] - handler.queueGaps[0] - 1
                    for (let position = 0; position < count; position++) {
                        const number = handler.queueNumbers[position]
                        const gap = handler.queueGaps[position]
                        if (gap > 0) {
                            for (let missing = previous + 1; missing < number; missing++) {
                                if (this.cellBudget !== undefined) spendSlots(this.cellBudget, 0)
                                yield { number: missing, values: [] as CellValue[] }
                            }
                        }
                        const values = handler.queueValues[position]
                        if (this.cellBudget !== undefined) spendSlots(this.cellBudget, values.length)
                        yield { number, values }
                        previous = number
                    }
                    handler.drain()
                }
                if (handler.done) return
            }
            if (end < stream.size) {
                throw new XlsxReadError('BAD_XLS', `The sheet "${name}" runs past byte ${end}, where the next sheet starts.`)
            }
            reader.end()
            throw new XlsxReadError('BAD_XLS', `The sheet "${name}" ends before its EOF record.`)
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
            this.globals.encryption?.keys.clear()
            this.closing = (async () => {
                try {
                    await this.access.close()
                } finally {
                    this.data = undefined
                    await this.opened.dispose()
                }
            })()
        }
        return this.closing
    }
}
