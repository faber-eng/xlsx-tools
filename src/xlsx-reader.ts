import { Readable } from 'stream'
import { StringDecoder } from 'string_decoder'
import { CellValue, DateTimeZone } from './cell-values'
import { preferDamage } from './entry-damage'
import { FormulaValue, ReadCellValue } from './object-values'
import { StylesHandler } from './read-styles'
import { DEFAULT_MAX_SHARED_STRING_BYTES, SharedStringsHandler, SharedStringTable } from './shared-strings'
import { ownText } from './own-text'
import { decodeEscapes } from './read-values'
import { RowQueue, yieldQueued } from './row-queue'
import { RowConversion, SheetRowsHandler, TextBudget } from './sheet-rows'
import { labelEncoding, TextEncoding } from './text-encoding'
import { detectSource, ENCODING_SNIFF_BYTES, OpenedSource, openSource, removeTemporaryDirectory } from './workbook-source'
import { TsvWorkbookReader } from './tsv-reader'
import { HtmlWorkbookReader } from './html-reader'
import { SpreadsheetMlWorkbookReader } from './spreadsheetml-reader'
import { openAccess, XlsWorkbookReader } from './xls-reader'
import { CompoundFile } from './cfb-reader'
import type { EncryptedSource } from './encrypted-source'
import { checkPassword } from './password-rules'
import { Budget, budgetOf } from './limits'
import { XlsxReadError } from './xlsx-read-error'
import { MAX_SHEETS } from './workbook-limits'
import { ReadStream, readStream } from './read-stream'
import { XmlAttributes, XmlHandler, XmlScanner } from './xml-scanner'
import { columnName } from './xml'
import { BufferByteSource, ByteSource, FileByteSource, StreamRegistry, ZipArchive, ZipEntry } from './zip-reader'

export { MAX_SHEETS }
export const MAX_RELATIONSHIPS = 8192
const MAX_LISTED_SHEET_NAMES = 50
export const MAX_SHEET_NAME_CHARS = 1024
export const MAX_RELATIONSHIP_ATTRIBUTE_CHARS = 4096

export type WorkbookFormat = 'xlsx' | 'xls' | 'ods' | 'html' | 'spreadsheetml' | 'tsv'

export type SheetState = 'visible' | 'hidden' | 'veryHidden'

/** Only a `'worksheet'` has rows. `'other'` is a macro sheet, a dialog sheet, or a sheet with no part in the file. */
export type SheetType = 'worksheet' | 'chartsheet' | 'other'

export interface SheetInfo {
    name: string
    index: number
    state: SheetState
    type: SheetType
}

export interface ReadOptions {
    /** A number with a date format becomes a `Date`. The default is true. With false the cell gives the serial number. */
    dates?: boolean
    /** The time zone for a `Date`. The default is "local", the same as the writer option, so write and read give the same `Date`. */
    dateTimeZone?: DateTimeZone
    /** Yields rows that are missing in the file as empty rows, so `row.number` has no gaps. The default is false. */
    blankRows?: boolean
    /**
     * HTML tables and tab-separated text have no cell types. With true, the reader gives numbers, TRUE and FALSE, and ISO dates by the rules
     * in the README, and uses the Excel hints x:num, x:str and mso-number-format. With false, each cell is text. Other formats ignore it. The default is true.
     */
    types?: boolean
    /** The memory limit for the shared string table, in bytes. The default is 268,435,456 (256 MiB). */
    maxSharedStringBytes?: number
}

/** Options for opening a workbook. */
export interface OpenWorkbookOptions {
    /**
     * The password of an encrypted .xlsx or .xls file, 1 to 255 UTF-16 units. A file without encryption opens too, and the reader then ignores the password.
     * The password does not prove who made the file: a person who can replace the file can put a file without encryption in its place.
     * The reader writes no decrypted data to the disk.
     */
    password?: string
    /**
     * A limit for the bytes that the reader inflates from all zip entries together. It counts the real bytes, not the sizes in the zip headers.
     * For an HTML, SpreadsheetML or tab-separated file it counts the bytes that the reader reads, in all passes. For a UTF-16 or multi-byte source (not tab-separated), the conversion counts the source bytes once. Each later pass counts the UTF-8 bytes that it reads from the temporary file. Use it for files from users. The default is no limit.
     */
    maxUncompressedBytes?: number
    /**
     * A limit for the size of the source in bytes. A `Readable` source goes to a temporary file on disk, and the copy stops with
     * an `XlsxReadError` with the code `LIMIT` when it passes the limit. The limit applies to a file path and a `Buffer` too.
     * The default is no limit. Set it on a server that reads files from users.
     */
    maxSourceBytes?: number
    /**
     * A limit for the total text that the workbook gives out, counted in UTF-16 code units (the `length` of the JavaScript strings).
     * It counts each text cell, from a shared string or from inline text, each time a row gives it out, across all `rows()` calls of the workbook.
     * Text from a shared string that many cells use counts once for each cell. Past the limit, the reader throws an `XlsxReadError` with the code `LIMIT`.
     * The default is 1,073,741,824 (1 GiB). `Infinity` sets no limit. The default is a last stop: a server that reads files from users sets a lower value.
     */
    maxTextChars?: number
    /**
     * A limit for the cell slots that the workbook gives out. A row hands out one slot for each column up to its last cell,
     * including the empty cells before it, so one cell in column XFD is 16,384 slots. A row without a cell counts as one slot. The reader counts the slots of each row each time
     * a row gives it out, across all `rows()` calls of the workbook, for all formats. Past the limit, the reader throws an `XlsxReadError`
     * with the code `LIMIT`. The default is 500,000,000. `Infinity` sets no limit. The default is a last stop: a server that reads files from users sets a lower value.
     */
    maxCells?: number
    /**
     * The text encoding of an HTML, SpreadsheetML or tab-separated file. It has no effect on .xlsx, .xls and .ods files.
     * The reader accepts the WHATWG labels of UTF-8, UTF-16, all the single-byte encodings, Shift_JIS, EUC-JP, GBK, GB18030, Big5 and EUC-KR
     * (for example `'shift_jis'`, `'sjis'`, `'gb2312'`, `'latin1'`, `'iso-8859-2'`, `'koi8-r'`), in any case. A byte order mark in the file wins over this option.
     * This option wins over the `<meta charset>` of an HTML file, the XML declaration of a SpreadsheetML file and the sniff of the bytes.
     * Without it, the reader uses that order. A byte that the encoding cannot decode gives U+FFFD. A label that the reader does not know throws a `TypeError`.
     */
    encoding?: string
}

/** Options of the rows of one sheet. They are not part of `ReadOptions`, so the conversions never read formulas. */
export interface FormulaReadOptions {
    /**
     * With true, a formula cell of an .xlsx sheet gives a `FormulaValue` with the formula text (no leading `=`), the saved result, and for an array formula the range.
     * A cell of a data table gives its result. Other formats ignore the option. The default is false.
     * A shared formula can make a cell text 5 times longer than the master text. All formula text counts against `maxTextChars`.
     */
    formulas?: boolean
}

export interface ReadRowsOptions extends ReadOptions, OpenWorkbookOptions {
    /** The sheet name or the zero-based sheet index. The default is the first sheet. */
    sheet?: string | number
}

export interface ReadObjectsOptions extends ReadRowsOptions {
    /** The row number of the header row. The default is the first row that has a value. */
    headerRow?: number
}

export interface ReadRow<V extends ReadCellValue = CellValue> {
    /** The row number in Excel, from 1. */
    number: number
    /** The cell values. Index 0 is column A. A row has no trailing empty cells. */
    values: V[]
}

export type ReadObject<V extends ReadCellValue = CellValue> = Record<string, V | null>

export type XlsxSource = string | Buffer | Uint8Array | Readable

/** The reader side of a workbook. The public `XlsxWorkbook` wraps it, so each stream has `toArray`. */
export interface RawWorkbook {
    cellBudget: Budget | undefined
    /** The file format that the reader found from the first bytes of the file. */
    readonly format: WorkbookFormat
    readonly sheets: readonly SheetInfo[]
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: true }): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: false }): AsyncGenerator<ReadRow, void, undefined>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: boolean }): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined>
    rows(sheet?: string | number, options?: ReadOptions): AsyncGenerator<ReadRow, void, undefined>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: true }): AsyncGenerator<ReadObject<ReadCellValue>, void, undefined>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: false }): AsyncGenerator<ReadObject, void, undefined>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: boolean }): AsyncGenerator<ReadObject<ReadCellValue>, void, undefined>
    objects(sheet?: string | number, options?: ReadOptions & { headerRow?: number }): AsyncGenerator<ReadObject, void, undefined>
    close(): Promise<void>
}

export interface XlsxWorkbook {
    /** The file format that the reader found from the first bytes of the file. */
    readonly format: WorkbookFormat
    readonly sheets: readonly SheetInfo[]
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: true }): ReadStream<ReadRow<ReadCellValue>>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: false }): ReadStream<ReadRow>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: boolean }): ReadStream<ReadRow<ReadCellValue>>
    rows(sheet?: string | number, options?: ReadOptions): ReadStream<ReadRow>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: true }): ReadStream<ReadObject<ReadCellValue>>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: false }): ReadStream<ReadObject>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: boolean }): ReadStream<ReadObject<ReadCellValue>>
    objects(sheet?: string | number, options?: ReadOptions & { headerRow?: number }): ReadStream<ReadObject>
    close(): Promise<void>
}

export interface Relationship {
    type: string
    target: string
    external: boolean
}

export class WorkbookHandler implements XmlHandler {
    wantsText = false
    date1904 = false
    readonly sheets: { name: string, state: SheetState, relationshipId: string }[] = []

    open(name: string, attributes: XmlAttributes): void {
        if (name === 'sheet') {
            if (this.sheets.length >= MAX_SHEETS) throw new XlsxReadError('LIMIT', `The workbook has more than ${MAX_SHEETS} sheets`)
            const state = attributes.get('state')
            const name = attributes.get('name') ?? ''
            if (name.length > MAX_SHEET_NAME_CHARS) throw new XlsxReadError('LIMIT', `A sheet name is longer than ${MAX_SHEET_NAME_CHARS} characters`)
            this.sheets.push({
                name: ownText(name),
                state: state === 'hidden' || state === 'veryHidden' ? state : 'visible',
                relationshipId: ownText(attributes.getPrefixed('id') ?? '')
            })
        } else if (name === 'workbookPr') {
            const value = attributes.get('date1904')
            if (value !== undefined) this.date1904 = value === '1' || value === 'true'
        }
    }

    text(_text: string): void {}
    close(_name: string): void {}
}

export class RelationshipsHandler implements XmlHandler {
    wantsText = false
    readonly relationships = new Map<string, Relationship>()

    open(name: string, attributes: XmlAttributes): void {
        if (name !== 'Relationship') return
        if (this.relationships.size >= MAX_RELATIONSHIPS) {
            throw new XlsxReadError('LIMIT', `A relationships part has more than ${MAX_RELATIONSHIPS} relationships`)
        }
        const id = attributes.get('Id') ?? ''
        const type = attributes.get('Type') ?? ''
        const target = attributes.get('Target') ?? ''
        if (id.length > MAX_RELATIONSHIP_ATTRIBUTE_CHARS || type.length > MAX_RELATIONSHIP_ATTRIBUTE_CHARS || target.length > MAX_RELATIONSHIP_ATTRIBUTE_CHARS) {
            throw new XlsxReadError('LIMIT', `A relationship has an attribute longer than ${MAX_RELATIONSHIP_ATTRIBUTE_CHARS} characters`)
        }
        this.relationships.set(ownText(id), { type: ownText(type), target: ownText(target), external: attributes.get('TargetMode') === 'External' })
    }

    text(_text: string): void {}
    close(_name: string): void {}
}

export function resolveTarget(baseDirectory: string, target: string): string {
    const parts: string[] = target.startsWith('/') ? [] : baseDirectory.length > 0 ? baseDirectory.split('/') : []
    const segments = target.split('/')
    for (let index = 0; index < segments.length; index++) {
        const segment = segments[index]
        if (segment === '' || segment === '.') continue
        if (segment === '..') parts.pop()
        else parts.push(segment)
    }
    return parts.join('/')
}

export function directoryOf(part: string): string {
    const slash = part.lastIndexOf('/')
    return slash === -1 ? '' : part.substring(0, slash)
}

export function relationshipsPartOf(part: string): string {
    const slash = part.lastIndexOf('/')
    return `${part.substring(0, slash + 1)}_rels/${part.substring(slash + 1)}.rels`
}

export function sheetTypeOf(relationshipType: string): SheetType {
    if (relationshipType.endsWith('/worksheet')) return 'worksheet'
    if (relationshipType.endsWith('/chartsheet')) return 'chartsheet'
    return 'other'
}

export function notWorksheetError(sheet: SheetInfo): XlsxReadError {
    return new XlsxReadError('UNSUPPORTED', sheet.type === 'chartsheet'
        ? `The sheet "${sheet.name}" is a chart sheet. It has no rows.`
        : `The sheet "${sheet.name}" is not a worksheet. It is a macro sheet, a dialog sheet or a sheet with no part in the file.`)
}

export function resolveSheetIndex(sheets: readonly SheetInfo[], sheet: string | number | undefined): number {
    if (sheets.length === 0) throw new XlsxReadError('UNKNOWN_SHEET', 'The workbook has no sheets')
    if (sheet === undefined) {
        for (let index = 0; index < sheets.length; index++) {
            if (sheets[index].type === 'worksheet') return index
        }
        return 0
    }
    if (typeof sheet === 'number') {
        if (Number.isInteger(sheet) && sheet >= 0 && sheet < sheets.length) return sheet
        throw new XlsxReadError('UNKNOWN_SHEET', `The sheet index ${sheet} does not exist. The workbook has ${sheets.length} sheets, index 0 to ${sheets.length - 1}.`)
    }
    for (let index = 0; index < sheets.length; index++) {
        if (sheets[index].name === sheet) return index
    }
    let names = ''
    const listed = Math.min(sheets.length, MAX_LISTED_SHEET_NAMES)
    for (let index = 0; index < listed; index++) names += (index > 0 ? ', ' : '') + `"${sheets[index].name}"`
    if (sheets.length > listed) names += `, and ${sheets.length - listed} more`
    throw new XlsxReadError('UNKNOWN_SHEET', `The sheet "${sheet}" does not exist. The sheets are: ${names}.`)
}

export function validateReadOptions(options: ReadOptions): number {
    const limit = options.maxSharedStringBytes ?? DEFAULT_MAX_SHARED_STRING_BYTES
    if (!Number.isFinite(limit) || limit < 0) throw new TypeError('maxSharedStringBytes must be a number of bytes, 0 or more')
    if (options.dateTimeZone !== undefined && options.dateTimeZone !== 'local' && options.dateTimeZone !== 'utc') {
        throw new TypeError('dateTimeZone must be "local" or "utc"')
    }
    const formulas = (options as FormulaReadOptions).formulas
    if (formulas !== undefined && typeof formulas !== 'boolean') throw new TypeError('formulas must be true or false')
    return limit
}

class WorkbookReader implements RawWorkbook {
    cellBudget: Budget | undefined
    readonly format = 'xlsx' as const
    private readonly registry: StreamRegistry = { streams: new Set(), closed: false }
    private sharedStrings: Promise<SharedStringTable | undefined> | undefined
    private styles: Promise<StylesHandler | undefined> | undefined

    private constructor(
        private readonly archive: ZipArchive,
        readonly sheets: readonly SheetInfo[],
        private readonly sheetParts: readonly (string | undefined)[],
        private readonly sharedStringsPart: string | undefined,
        private readonly stylesPart: string | undefined,
        private readonly date1904: boolean,
        private readonly temporaryDirectory: string | undefined,
        private readonly text: TextBudget | undefined
    ) {}

    static async load(archive: ZipArchive, temporaryDirectory: string | undefined, text: TextBudget | undefined): Promise<WorkbookReader> {
        const registry: StreamRegistry = { streams: new Set(), closed: false }
        const rootRelationships = await parseRelationships(archive, registry, '_rels/.rels', false)
        let workbookPart: string | undefined
        for (const relationship of rootRelationships.values()) {
            if (relationship.type.endsWith('/officeDocument') && !relationship.external) {
                workbookPart = resolveTarget('', relationship.target)
                break
            }
        }
        if (workbookPart === undefined) {
            throw new XlsxReadError('MISSING_PART', 'The zip file is not an .xlsx file. It has no workbook relationship.')
        }
        const workbookEntry = archive.find(workbookPart)
        if (!workbookEntry) throw new XlsxReadError('MISSING_PART', `The workbook part ${workbookPart} is not in the file`)
        const workbookHandler = new WorkbookHandler()
        await scanEntry(archive, workbookEntry, registry, workbookHandler)

        const baseDirectory = directoryOf(workbookPart)
        const relationships = await parseRelationships(archive, registry, relationshipsPartOf(workbookPart), true)
        const sheets: SheetInfo[] = []
        const sheetParts: (string | undefined)[] = []
        for (let index = 0; index < workbookHandler.sheets.length; index++) {
            const sheet = workbookHandler.sheets[index]
            const relationship = relationships.get(sheet.relationshipId)
            const type = relationship === undefined || relationship.external ? 'other' : sheetTypeOf(relationship.type)
            sheets.push({ name: ownText(decodeEscapes(sheet.name)), index, state: sheet.state, type })
            sheetParts.push(relationship !== undefined && type === 'worksheet' ? resolveTarget(baseDirectory, relationship.target) : undefined)
        }
        let sharedStringsPart: string | undefined
        let stylesPart: string | undefined
        for (const relationship of relationships.values()) {
            if (relationship.external) continue
            if (relationship.type.endsWith('/sharedStrings') && sharedStringsPart === undefined) {
                sharedStringsPart = resolveTarget(baseDirectory, relationship.target)
            } else if (relationship.type.endsWith('/styles') && stylesPart === undefined) {
                stylesPart = resolveTarget(baseDirectory, relationship.target)
            }
        }
        return new WorkbookReader(archive, sheets, sheetParts, sharedStringsPart, stylesPart, workbookHandler.date1904, temporaryDirectory, text)
    }

    private loadSharedStrings(limit: number): Promise<SharedStringTable | undefined> {
        if (this.sharedStrings === undefined) {
            this.sharedStrings = (async () => {
                if (this.sharedStringsPart === undefined) return undefined
                const entry = this.archive.find(this.sharedStringsPart)
                if (!entry) return undefined
                const table = new SharedStringTable(limit)
                await scanEntry(this.archive, entry, this.registry, new SharedStringsHandler(table))
                table.finish()
                return table
            })()
            this.sharedStrings.catch(() => { this.sharedStrings = undefined })
        }
        return this.sharedStrings
    }

    private loadStyles(): Promise<StylesHandler | undefined> {
        if (this.styles === undefined) {
            this.styles = (async () => {
                if (this.stylesPart === undefined) return undefined
                const entry = this.archive.find(this.stylesPart)
                if (!entry) return undefined
                const handler = new StylesHandler()
                await scanEntry(this.archive, entry, this.registry, handler)
                return handler
            })()
            this.styles.catch(() => { this.styles = undefined })
        }
        return this.styles
    }

    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: true }): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: false }): AsyncGenerator<ReadRow, void, undefined>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: boolean }): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined>
    rows(sheet?: string | number, options?: ReadOptions): AsyncGenerator<ReadRow, void, undefined>
    async *rows(sheet?: string | number, options: ReadOptions & FormulaReadOptions = {}): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined> {
        if (this.registry.closed) throw new XlsxReadError('CLOSED', 'The workbook is closed')
        const limit = validateReadOptions(options)
        const index = resolveSheetIndex(this.sheets, sheet)
        const part = this.sheetParts[index]
        if (part === undefined) throw notWorksheetError(this.sheets[index])
        const entry = this.archive.find(part)
        if (!entry) throw new XlsxReadError('MISSING_PART', `The sheet part ${part} is not in the file`)

        const strings = await this.loadSharedStrings(limit)
        if (strings !== undefined && strings.exceeds(limit)) {
            throw new XlsxReadError('LIMIT',
                `The shared string table uses ${strings.bytes} bytes, more than the limit of ${limit} bytes. Set the maxSharedStringBytes option to a higher value.`)
        }
        const styles = options.dates === false ? undefined : await this.loadStyles()
        const conversion: RowConversion = {
            text: this.text,
            strings,
            dateStyles: styles?.dateStyles,
            date1904: this.date1904,
            dateTimeZone: options.dateTimeZone ?? 'local',
            blankRows: options.blankRows === true,
            formulas: options.formulas === true
        }
        const handler = new SheetRowsHandler(conversion)
        const scanner = new XmlScanner(handler, part)
        const decoder = new StringDecoder('utf8')
        const chunks = this.archive.chunks(entry, this.registry)
        try {
            for (;;) {
                const next = await chunks.next()
                if (next.done === true) break
                if (handler.finished) continue
                scanner.write(decoder.write(next.value))
                yield* settle(scanner, handler.queue, this.cellBudget)
            }
            if (handler.finished) return
            scanner.write(decoder.end())
            yield* settle(scanner, handler.queue, this.cellBudget)
            if (handler.finished) return
            scanner.end()
            if (!handler.finished) throw new XlsxReadError('BAD_XML', `${part} ends before the end of the sheet data`)
        } catch (error) {
            await preferDamage(chunks, error)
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

    async close(): Promise<void> {
        if (this.registry.closed) return
        this.registry.closed = true
        const sourceClosed = this.archive.source.close?.()
        const open: Promise<void>[] = []
        for (const stream of this.registry.streams) {
            open.push(new Promise(resolve => {
                if (stream.destroyed && stream.closed) resolve()
                else stream.once('close', () => resolve())
            }))
            stream.destroy()
        }
        try {
            await Promise.all([...open, sourceClosed])
        } finally {
            this.sharedStrings = undefined
            this.styles = undefined
            if (this.temporaryDirectory !== undefined) await removeTemporaryDirectory(this.temporaryDirectory)
        }
    }
}

async function* settle(scanner: XmlScanner, queue: RowQueue<ReadCellValue>, cellBudget: Budget | undefined): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined> {
    for (;;) {
        yield* yieldQueued(queue, cellBudget)
        queue.drain()
        if (!scanner.paused) return
        scanner.resume()
    }
}

export interface KeyedRow<V extends ReadCellValue = CellValue> {
    keys: string[]
    values: V[]
}

/**
 * Takes the header row from `rows` and yields each next row that has a value with the keys of the header.
 * `keys` is the same array for all rows. The conversion to JSON uses it to keep the order of the keys.
 */
export async function* keyedRows<V extends ReadCellValue = CellValue>(rows: AsyncGenerator<ReadRow<V>, void, undefined>, headerRow?: number): AsyncGenerator<KeyedRow<V>, void, undefined> {
    if (headerRow !== undefined && (!Number.isInteger(headerRow) || headerRow < 1)) {
        throw new TypeError('headerRow must be a row number of 1 or more')
    }
    let keys: string[] | undefined
    try {
        for await (const row of rows) {
            if (keys === undefined) {
                if (headerRow === undefined ? !hasValue(row.values) : row.number < headerRow) continue
                if (headerRow !== undefined && (row.number > headerRow || !hasValue(row.values))) {
                    throw new XlsxReadError('BAD_VALUE', `The header row ${headerRow} is empty`)
                }
                keys = headerKeys(row.values)
                continue
            }
            if (!hasValue(row.values)) continue
            yield { keys, values: row.values }
        }
    } finally {
        await rows.return(undefined)
    }
}

function hasValue(values: ReadCellValue[]): boolean {
    for (let index = 0; index < values.length; index++) {
        if (values[index] !== null) return true
    }
    return false
}

function headerText(value: ReadCellValue): string {
    if (value instanceof FormulaValue) return headerText(value.result)
    if (value === null) return ''
    if (value instanceof Date) return Number.isNaN(value.getTime()) ? '' : value.toISOString()
    return String(value)
}

function headerKeys(values: ReadCellValue[]): string[] {
    const keys: string[] = []
    const used = new Set<string>()
    const nextSuffix = new Map<string, number>()
    for (let index = 0; index < values.length; index++) {
        let key = ownText(headerText(values[index]))
        if (key === '') key = columnName(index)
        if (used.has(key)) {
            const base = key
            let suffix = nextSuffix.get(base) ?? 2
            while (used.has(`${base}_${suffix}`)) suffix++
            nextSuffix.set(base, suffix + 1)
            key = `${base}_${suffix}`
        }
        used.add(key)
        keys.push(key)
    }
    return keys
}

export function objectOf<V extends ReadCellValue = CellValue>(keys: string[], values: V[]): ReadObject<V> {
    const object: ReadObject<V> = {}
    for (let index = 0; index < keys.length; index++) {
        const value = index < values.length ? values[index] : null
        if (keys[index] === '__proto__') {
            Object.defineProperty(object, '__proto__', { value, enumerable: true, writable: true, configurable: true })
        } else {
            object[keys[index]] = value
        }
    }
    return object
}

export async function scanEntry(archive: ZipArchive, entry: ZipEntry, registry: StreamRegistry, handler: XmlHandler): Promise<void> {
    const scanner = new XmlScanner(handler, entry.name)
    const decoder = new StringDecoder('utf8')
    const chunks = archive.chunks(entry, registry)
    try {
        for (;;) {
            const next = await chunks.next()
            if (next.done === true) break
            scanner.write(decoder.write(next.value))
        }
        scanner.write(decoder.end())
        scanner.end()
    } catch (error) {
        await preferDamage(chunks, error)
    } finally {
        await chunks.return(undefined)
    }
}

async function parseRelationships(archive: ZipArchive, registry: StreamRegistry, part: string, required: boolean): Promise<Map<string, Relationship>> {
    const entry = archive.find(part)
    if (!entry) {
        if (required) throw new XlsxReadError('MISSING_PART', `The part ${part} is not in the file`)
        throw new XlsxReadError('MISSING_PART', 'The zip file is not an .xlsx file. It has no _rels/.rels part.')
    }
    const handler = new RelationshipsHandler()
    await scanEntry(archive, entry, registry, handler)
    return handler.relationships
}

/**
 * Opens an .xlsx file, an Excel 97-2003 .xls file (BIFF8), an OpenDocument spreadsheet (.ods), an HTML table file, a SpreadsheetML 2003 file
 * or a tab-separated text file. An encrypted .xlsx or .xls file opens with the `password` option.
 * The reader finds the format from the first bytes, not from the file name. An HTML file has one sheet for each table.
 * Call `close()` when you finish. It removes the temporary file of a stream source, and the temporary file that an .ods file with many sheets can need.
 */
export async function openWorkbook(source: XlsxSource, options: OpenWorkbookOptions = {}): Promise<XlsxWorkbook> {
    const budget = options.maxUncompressedBytes
    if (budget !== undefined && (!Number.isFinite(budget) || budget < 0)) throw new TypeError('maxUncompressedBytes must be a number of bytes, 0 or more')
    const maxSourceBytes = options.maxSourceBytes
    if (maxSourceBytes !== undefined && (!Number.isFinite(maxSourceBytes) || maxSourceBytes < 0)) throw new TypeError('maxSourceBytes must be a number of bytes, 0 or more')
    const password = options.password
    if (password !== undefined) checkPassword(password)
    const text = budgetOf(options.maxTextChars, 'maxTextChars')
    const cells = budgetOf(options.maxCells, 'maxCells')
    let requested: TextEncoding | undefined
    if (options.encoding !== undefined) {
        requested = typeof options.encoding === 'string' ? labelEncoding(options.encoding) : undefined
        if (requested === undefined) throw new TypeError('encoding must be a supported text encoding label')
    }
    const opened = await openSource(source, maxSourceBytes)
    try {
        const workbook = await openFormat(opened, budget, text, requested, password)
        workbook.cellBudget = cells
        return new StreamingWorkbook(workbook)
    } catch (error) {
        await opened.dispose()
        throw error
    }
}

async function openFormat(
    opened: OpenedSource, budget: number | undefined, text: TextBudget | undefined, requested: TextEncoding | undefined, password: string | undefined
): Promise<RawWorkbook> {
    const detected = detectSource(await opened.head(ENCODING_SNIFF_BYTES), requested)
    switch (detected.format) {
        case 'xls': return await openCompoundFile(opened, budget, text, password)
        case 'spreadsheetml': return await SpreadsheetMlWorkbookReader.open(opened, detected, budget, text)
        case 'html': return await HtmlWorkbookReader.open(opened, detected, budget, text)
        case 'tsv': return await TsvWorkbookReader.open(opened, detected, budget, text)
    }
    const byteSource = opened.buffer !== undefined ? new BufferByteSource(opened.buffer) : await FileByteSource.open(opened.path as string)
    return await openZip(byteSource, budget, opened.temporaryDirectory, text)
}

/** A compound file is an .xls file or an encrypted package. */
async function openCompoundFile(opened: OpenedSource, budget: number | undefined, text: TextBudget | undefined, password: string | undefined): Promise<RawWorkbook> {
    const access = await openAccess(opened)
    let source: EncryptedSource | undefined
    try {
        const file = await CompoundFile.open(access)
        if (file.encryption === undefined) return await XlsWorkbookReader.open(opened, access, file, budget, text, password)
        const encrypted = await import('./encrypted-source')
        source = await encrypted.EncryptedSource.open(access, file, password)
        return await openZip(source, budget, opened.temporaryDirectory, text, true)
    } catch (error) {
        await (source ?? access).close()
        throw error
    }
}

async function openZip(
    byteSource: ByteSource, budget: number | undefined, temporaryDirectory: string | undefined, text: TextBudget | undefined, encrypted = false
): Promise<RawWorkbook> {
    const archive = await ZipArchive.open(byteSource)
    if (budget !== undefined) archive.limitInflatedBytes(budget)
    const registry: StreamRegistry = { streams: new Set(), closed: false }
    if (archive.find('mimetype') !== undefined || archive.find('content.xml') !== undefined) {
        // Loaded at the first use, so that a program without .ods files does not pay for this code.
        const { findOdsContent } = await import('./ods-package')
        const odsContent = await findOdsContent(archive, registry)
        if (odsContent !== undefined) {
            if (encrypted) throw new XlsxReadError('UNSUPPORTED', 'The encrypted file holds an .ods file. The reader opens only .xlsx files with a password.')
            const { OdsWorkbookReader } = await import('./ods-reader')
            return await OdsWorkbookReader.open(archive, odsContent, registry, temporaryDirectory, text)
        }
    }
    return await WorkbookReader.load(archive, temporaryDirectory, text)
}

class StreamingWorkbook implements XlsxWorkbook {
    constructor(private readonly inner: RawWorkbook) {}

    get format(): WorkbookFormat {
        return this.inner.format
    }

    get sheets(): readonly SheetInfo[] {
        return this.inner.sheets
    }

    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: true }): ReadStream<ReadRow<ReadCellValue>>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: false }): ReadStream<ReadRow>
    rows(sheet: string | number | undefined, options: ReadOptions & { formulas: boolean }): ReadStream<ReadRow<ReadCellValue>>
    rows(sheet?: string | number, options?: ReadOptions): ReadStream<ReadRow>
    rows(sheet?: string | number, options?: ReadOptions & FormulaReadOptions): ReadStream<ReadRow<ReadCellValue>> {
        return readStream(this.inner.rows(sheet, options))
    }

    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: true }): ReadStream<ReadObject<ReadCellValue>>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: false }): ReadStream<ReadObject>
    objects(sheet: string | number | undefined, options: ReadOptions & { headerRow?: number, formulas: boolean }): ReadStream<ReadObject<ReadCellValue>>
    objects(sheet?: string | number, options?: ReadOptions & { headerRow?: number }): ReadStream<ReadObject>
    objects(sheet?: string | number, options?: ReadOptions & { headerRow?: number } & FormulaReadOptions): ReadStream<ReadObject<ReadCellValue>> {
        return readStream(this.inner.objects(sheet, options))
    }

    close(): Promise<void> {
        return this.inner.close()
    }
}

/**
 * Streams the rows of one sheet. The file closes when the loop ends, breaks or fails. With `formulas: true` a formula cell is a `FormulaValue`.
 * Use `.toArray()` on the result to collect the rows in memory.
 */
export function readRows(source: XlsxSource, options: ReadRowsOptions & { formulas: true }): ReadStream<ReadRow<ReadCellValue>>
export function readRows(source: XlsxSource, options: ReadRowsOptions & { formulas: false }): ReadStream<ReadRow>
export function readRows(source: XlsxSource, options: ReadRowsOptions & { formulas: boolean }): ReadStream<ReadRow<ReadCellValue>>
export function readRows(source: XlsxSource, options?: ReadRowsOptions): ReadStream<ReadRow>
export function readRows(source: XlsxSource, options: ReadRowsOptions & FormulaReadOptions = {}): ReadStream<ReadRow<ReadCellValue>> {
    return readStream(streamRows(source, options))
}

async function* streamRows(source: XlsxSource, options: ReadRowsOptions & FormulaReadOptions): AsyncGenerator<ReadRow<ReadCellValue>, void, undefined> {
    const workbook = await openWorkbook(source, options)
    try {
        yield* workbook.rows(options.sheet, options)
    } finally {
        await workbook.close()
    }
}

/**
 * Streams the rows of one sheet as objects. The keys come from the header row. With `formulas: true` a formula cell is a `FormulaValue`.
 * Use `.toArray()` on the result to collect the objects in memory.
 */
export function readObjects(source: XlsxSource, options: ReadObjectsOptions & { formulas: true }): ReadStream<ReadObject<ReadCellValue>>
export function readObjects(source: XlsxSource, options: ReadObjectsOptions & { formulas: false }): ReadStream<ReadObject>
export function readObjects(source: XlsxSource, options: ReadObjectsOptions & { formulas: boolean }): ReadStream<ReadObject<ReadCellValue>>
export function readObjects(source: XlsxSource, options?: ReadObjectsOptions): ReadStream<ReadObject>
export function readObjects(source: XlsxSource, options: ReadObjectsOptions & FormulaReadOptions = {}): ReadStream<ReadObject<ReadCellValue>> {
    return readStream(streamObjects(source, options))
}

async function* streamObjects(source: XlsxSource, options: ReadObjectsOptions & FormulaReadOptions): AsyncGenerator<ReadObject<ReadCellValue>, void, undefined> {
    const workbook = await openWorkbook(source, options)
    try {
        yield* workbook.objects(options.sheet, options)
    } finally {
        await workbook.close()
    }
}
