import { StringDecoder } from 'string_decoder'
import { CellValue } from './cell-values'
import { ConvertError } from './convert-error'
import { CsvParser } from './csv-parser'
import { Budget, spendSlots } from './limits'
import { MAX_ROW_TEXT_CHARS, MAX_SHEET_ROWS, TextBudget, textLimitError } from './sheet-rows'
import { typedTextCell, TextTyping } from './text-cell-typing'
import { createLegacyDecoder, LegacyDecoder, LegacyEncoding, maxDecodedBytes, Utf8Sink } from './legacy-decoders'
import { decodeLatin1View, EightBitEncoding } from './latin1-view'
import { isMultiByteEncoding, legacyEncodingOf, TextEncoding, Utf16BigEndianSwapper } from './text-encoding'
import { openTextFile, TextFile } from './text-file'
import { READ_BLOCK_BYTES } from './random-access'
import { rangeChunks, TextReadBudget } from './text-range'
import type { DetectedSource, OpenedSource } from './workbook-source'
import { XlsxReadError } from './xlsx-read-error'
import { ReadObject, ReadOptions, ReadRow, SheetInfo, RawWorkbook, keyedRows, objectOf, resolveSheetIndex, validateReadOptions } from './xlsx-reader'
import type { StreamRegistry } from './zip-reader'

const TAB = 9

function readError(error: ConvertError): XlsxReadError {
    const limit = error.code === 'FIELD_TOO_LONG' || error.code === 'TOO_MANY_FIELDS' || error.code === 'RECORD_TOO_LARGE'
    return new XlsxReadError(limit ? 'LIMIT' : 'BAD_VALUE', error.message, error)
}

class BlockDecoder {
    private readonly decoder: StringDecoder | undefined
    private readonly swapper: Utf16BigEndianSwapper | undefined
    private readonly legacy: LegacyDecoder | undefined
    private readonly sink: Utf8Sink | undefined

    constructor(private readonly encoding: TextEncoding) {
        if (encoding === 'utf8') this.decoder = new StringDecoder('utf8')
        else if (encoding === 'utf16le' || encoding === 'utf16be') this.decoder = new StringDecoder('utf16le')
        if (encoding === 'utf16be') this.swapper = new Utf16BigEndianSwapper()
        if (isMultiByteEncoding(encoding)) {
            this.legacy = createLegacyDecoder(legacyEncodingOf(encoding) as LegacyEncoding)
            this.sink = new Utf8Sink(maxDecodedBytes(READ_BLOCK_BYTES))
        }
    }

    decode(block: Buffer): string {
        let text: string
        if (this.legacy !== undefined && this.sink !== undefined) {
            this.sink.reset()
            this.legacy.decode(block, this.sink)
            text = this.sink.toString()
        } else if (this.decoder === undefined) {
            text = decodeLatin1View(block.toString('latin1'), this.encoding as EightBitEncoding)
        } else {
            text = this.decoder.write(this.swapper === undefined ? block : this.swapper.swap(block))
        }
        return text.indexOf('\u0000') === -1 ? text : text.replace(/\u0000/g, '\ufffd')
    }

    end(): string {
        let tail: string
        if (this.legacy !== undefined && this.sink !== undefined) {
            this.sink.reset()
            this.legacy.finish(this.sink)
            tail = this.sink.toString()
        } else if (this.decoder === undefined) {
            return ''
        } else {
            tail = this.swapper !== undefined && this.swapper.pendingByte !== -1 ? '\ufffd' : this.decoder.end()
        }
        return tail.indexOf('\u0000') === -1 ? tail : tail.replace(/\u0000/g, '\ufffd')
    }
}

/** Reads tab-separated text, for example Excel "Unicode Text" or an SAP export, with the name .xls. There is one sheet. */
export class TsvWorkbookReader implements RawWorkbook {
    cellBudget: Budget | undefined
    readonly format = 'tsv' as const
    readonly sheets: readonly SheetInfo[] = [{ name: 'Sheet1', index: 0, state: 'visible', type: 'worksheet' }]
    private readonly registry: StreamRegistry = { streams: new Set(), closed: false }
    private closing: Promise<void> | undefined

    private constructor(
        private readonly file: TextFile,
        private readonly encoding: TextEncoding,
        private readonly budget: TextReadBudget | undefined,
        private readonly text: TextBudget | undefined
    ) {}

    static async open(opened: OpenedSource, detected: DetectedSource, limit: number | undefined, text: TextBudget | undefined): Promise<TsvWorkbookReader> {
        const budget: TextReadBudget | undefined = limit === undefined ? undefined : { limit, remaining: limit }
        const file = await openTextFile(opened, detected, budget, true)
        return new TsvWorkbookReader(file, file.encoding, budget, text)
    }

    async *rows(sheet?: string | number, options: ReadOptions = {}): AsyncGenerator<ReadRow, void, undefined> {
        if (this.registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        validateReadOptions(options)
        resolveSheetIndex(this.sheets, sheet)
        const typing: TextTyping = { types: options.types !== false, dates: options.dates !== false, dateTimeZone: options.dateTimeZone ?? 'local' }
        const parser = new CsvParser(TAB, false)
        const decoder = new BlockDecoder(this.encoding)
        const chunks = rangeChunks(this.file.access, this.file.start, this.file.end, this.budget, this.registry)
        let number = 0
        try {
            for await (const block of chunks) {
                parser.feed(decoder.decode(block))
                for (;;) {
                    const record = this.next(parser)
                    if (record === undefined) break
                    yield this.row(++number, record, typing)
                }
            }
            parser.feed(decoder.end())
            for (;;) {
                const record = this.next(parser)
                if (record === undefined) break
                yield this.row(++number, record, typing)
            }
            const last = this.finish(parser)
            if (last !== undefined) yield this.row(++number, last, typing)
        } finally {
            await chunks.return(undefined)
        }
    }

    private next(parser: CsvParser): string[] | undefined {
        try {
            return parser.next()
        } catch (error) {
            if (error instanceof ConvertError) throw readError(error)
            throw error
        }
    }

    private finish(parser: CsvParser): string[] | undefined {
        try {
            return parser.finish()
        } catch (error) {
            if (error instanceof ConvertError) throw readError(error)
            throw error
        }
    }

    private row(number: number, fields: string[], typing: TextTyping): ReadRow {
        if (number > MAX_SHEET_ROWS) {
            throw new XlsxReadError('BAD_VALUE', `The sheet has a row past the Excel limit of ${MAX_SHEET_ROWS} rows`)
        }
        let length = fields.length
        while (length > 0 && fields[length - 1].length === 0) length--
        const values: CellValue[] = new Array(length)
        let rowTextChars = 0
        for (let index = 0; index < length; index++) {
            const field = fields[index]
            const value = typedTextCell(field.length === 0 ? null : field, undefined, typing)
            if (typeof value === 'string') {
                const budget = this.text
                if (budget !== undefined) {
                    budget.used += value.length
                    if (budget.used > budget.limit) throw textLimitError(budget)
                }
                rowTextChars += value.length
                if (rowTextChars > MAX_ROW_TEXT_CHARS) {
                    throw new XlsxReadError('LIMIT', `Row ${number} has more than ${MAX_ROW_TEXT_CHARS} characters of text`)
                }
            }
            values[index] = value
        }
        if (this.cellBudget !== undefined) spendSlots(this.cellBudget, length)
        return { number, values }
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
